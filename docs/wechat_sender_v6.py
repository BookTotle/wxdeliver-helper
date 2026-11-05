"""
ToB触达宝 v6.0 — 主脚本（由 v5.0 衍生，v5.0 原文件未改动）
功能：读 Excel → 按客户名匹配资料 →（可选）AI 生成个性化话术 → pyautogui 自动操作 PC 微信 4.x 发送
特性：随机延迟、每日限量、断点续发、发送日志、dry-run 测试模式、DeepSeek 文案生成 + 自动降级

适配方案：pyautogui + win32gui + 剪贴板（纯键盘/鼠标自动化）
  - 不依赖 UIA / pyweixin（微信 4.1.10+ 加强了 UIA 检测，UIA 不可用）
  - 用 Ctrl+F 搜索好友 → 剪贴板粘贴 → Enter 打开聊天 → 发消息/文件
  - 发文字：剪贴板粘贴 + Enter
  - 发文件：DROPFILES 格式复制到剪贴板 + Ctrl+V + Enter

用法：
  python wechat_sender.py              # 正常发送（有痛点的客户自动用 AI 话术）
  python wechat_sender.py --dry-run    # 测试模式（不实际发送，只验证 Excel 和匹配）
  python wechat_sender.py --mock-ai    # AI 联调模式（只打印生成的话术，不碰微信）
  python wechat_sender.py --limit 3    # 只发前 3 个（测试用）

前提：
  - PC 微信 4.x 已登录且窗口可见（不要最小化）
  - 运行期间不要操作鼠标键盘（脚本会自动操控）
  - 使用 AI 功能需配置 DEEPSEEK_API_KEY（环境变量或下方配置区）

v6.0 新增（只加「可验证」，不改发送能力与风控参数）：
  python wechat_sender_v6.py --verify-only   # 只搜索、不发送，输出人工核对清单与截图
  python wechat_sender_v6.py --report        # 离线日报，汇总 send_log_v6 下的日志
  python wechat_sender_v6.py --allow-fuzzy   # 显式放行模糊词命中（默认关闭）
  - 微信 4.x 不暴露界面文字，脚本读不回当前聊天对象是谁；
    因此「仅模糊词命中」默认不自动发送，避免发错人。
  - 日志写到 send_log_v6/，与 v5 的 send_log/ 分开，避免列混写。
"""
import argparse
import csv
import hashlib
import json
import os
import random
import re
import struct
import sys
import time
from datetime import datetime

import pandas as pd
import pyautogui
import win32clipboard
import win32con
import win32gui
import win32process

# requests 只用于 AI 文案生成。做成可选导入：
# 没装 requests 的老用户依然可以正常用原有的发送功能，AI 功能自动跳过。
try:
    import requests
except ImportError:
    requests = None


# ==================== 配置区（按需修改） ====================

# 基础目录（兼容 exe 和脚本两种模式）
# PyInstaller --onefile 模式下 sys.executable 指向临时解压目录，
# 必须用 sys.argv[0] 获取 EXE 实际所在目录
if getattr(sys, 'frozen', False):
    _BASE_DIR = os.path.dirname(os.path.abspath(sys.argv[0]))
else:
    _BASE_DIR = os.path.dirname(os.path.abspath(__file__))

EXCEL_FILE = os.path.join(os.getcwd(), "客户资料模板.xlsx")  # Excel 模板文件路径
MATERIALS_DIR = os.path.join(os.getcwd(), "materials")         # 资料文件存放目录
LOG_DIR = os.path.join(os.getcwd(), "send_log")                # 发送日志目录
DAILY_LIMIT = 80                          # 每天最多发多少人
MIN_DELAY = 8                             # 两条消息之间最小暂停秒数
MAX_DELAY = 25                            # 两条消息之间最大暂停秒数
BATCH_SIZE = 20                           # 每发多少人歇一次
BATCH_REST_MIN = 120                      # 批次间最少休息秒数（2分钟）
BATCH_REST_MAX = 300                      # 批次间最多休息秒数（5分钟）

# ---- v6.0 新增：预检与结构化日志（原有风控参数一个都不改）----
LOG_DIR_V6 = os.path.join(os.getcwd(), "send_log_v6")      # 与 v5 的 send_log/ 分开，避免列混写
VERIFY_SHOTS_DIR = os.path.join(os.getcwd(), "verify_shots")
VERIFY_REPORT_FILE = os.path.join(os.getcwd(), "verify_report.csv")
AUTO_SEND_FUZZY = False   # 仅模糊词命中时是否允许自动发消息；默认关闭，需显式 --allow-fuzzy

# 搜索/发送操作的等待时间
SEARCH_WAIT = 1.5                         # 搜索后等待结果的时间
SEND_WAIT = 0.8                           # 粘贴消息后等待的时间
FILE_PASTE_WAIT = 2.5                     # 粘贴文件后等待的时间（文件较大需更多时间）

# 文件路径识别正则
FILE_PATH_PATTERN = re.compile(
    r'((?:materials/|materials\\)[^\n]+?\.(?:pdf|xlsx|docx|pptx|png|jpg|jpeg|gif|bmp|zip|rar|txt|csv)'
    r'|[A-Za-z]:\\[^\n]+?\.(?:pdf|xlsx|docx|pptx|png|jpg|jpeg|gif|bmp|zip|rar|txt|csv))',
    re.IGNORECASE
)


# ==================== AI 文案生成配置（DeepSeek） ====================

AI_ENABLED = True                          # AI 总开关。False = 全部走 Excel 默认文案
AI_CACHE_ENABLED = True                    # 缓存生成结果，同一客户同一痛点不重复花钱

# ★★★ 在这里填你的 DeepSeek API Key（sk- 开头） ★★★
DEEPSEEK_API_KEY = ""
# 更推荐的做法：不写进代码，改用环境变量（优先级高于上面的常量）
#   Windows 临时生效： set DEEPSEEK_API_KEY=sk-xxxx
#   Windows 永久生效： setx DEEPSEEK_API_KEY "sk-xxxx"
if os.environ.get("DEEPSEEK_API_KEY"):
    DEEPSEEK_API_KEY = os.environ["DEEPSEEK_API_KEY"].strip()

DEEPSEEK_API_URL = "https://api.deepseek.com/chat/completions"
DEEPSEEK_MODEL = "deepseek-v4-flash"       # 2026-07-24 起 deepseek-chat 已弃用，改用 v4 系列
AI_TIMEOUT = 15                            # 单次请求超时（秒）——不能太长，否则拖慢 RPA 节奏
AI_MAX_ATTEMPTS = 2                        # 失败重试总次数（含首次），2 = 最多调 2 次
AI_FAIL_STREAK_LIMIT = 3                   # 连续失败 N 个客户后熔断，避免每个客户都白等 30 秒
AI_MAX_CHARS = 100                         # 话术硬上限字数（超出自动裁剪）
AI_TEMPERATURE = 1.0                       # 0~2，越高越发散。销售话术要多样性，建议 0.9~1.2
AI_MAX_TOKENS = 300                        # 100 字中文约 150~200 token，留足余量
AI_CACHE_FILE = os.path.join(os.getcwd(), "ai_cache.json")   # 话术缓存文件

# 痛点列在 Excel 中的候选列名（按顺序匹配第一个存在的）
PAIN_COL_NAMES = ["客户痛点/关注点", "客户痛点", "关注点"]
PAIN_COL = "客户痛点/关注点"                # 统一后的内部列名


# ==================== 剪贴板工具 ====================


def set_clipboard_text(text):
    """将文字放入剪贴板"""
    win32clipboard.OpenClipboard()
    win32clipboard.EmptyClipboard()
    win32clipboard.SetClipboardData(win32clipboard.CF_UNICODETEXT, text)
    win32clipboard.CloseClipboard()


def get_clipboard_text():
    """读取剪贴板文字"""
    try:
        win32clipboard.OpenClipboard()
        data = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
        win32clipboard.CloseClipboard()
        return data
    except Exception:
        return ''


def set_clipboard_file(filepath):
    """将文件放入剪贴板（DROPFILES 格式，用于 Ctrl+V 发文件）"""
    filepath = os.path.abspath(filepath)
    # DROPFILES 结构: offset(4) + pt(8) + fNC(4) + fWide(4) = 20 字节头
    # fWide=1 表示 Unicode 文件路径
    offset = 20
    fWide = 1
    file_bytes = filepath.encode('utf-16-le') + b'\x00\x00' + b'\x00\x00'
    header = struct.pack('IiiII', offset, 0, 0, 0, fWide)
    dropfiles = header + file_bytes

    win32clipboard.OpenClipboard()
    win32clipboard.EmptyClipboard()
    win32clipboard.SetClipboardData(win32clipboard.CF_HDROP, dropfiles)
    win32clipboard.CloseClipboard()


# ==================== 模糊搜索关键词提取 ====================

# 常见中国城市名（用于从公司名中去除城市前缀）
_CITY_NAMES = frozenset([
    '北京', '上海', '广州', '深圳', '杭州', '成都', '武汉', '南京',
    '天津', '重庆', '苏州', '西安', '长沙', '大连', '青岛', '厦门',
    '宁波', '福州', '合肥', '郑州', '东莞', '沈阳', '昆明', '济南',
    '哈尔滨', '长春', '太原', '石家庄', '南宁', '贵阳', '海口',
    '兰州', '银川', '西宁', '拉萨', '乌鲁木齐', '呼和浩特',
    '无锡', '常州', '徐州', '温州', '绍兴', '嘉兴', '金华',
    '珠海', '佛山', '惠州', '中山', '江门', '汕头',
])

# 公司名常见后缀（按长度降序排列，优先匹配最长后缀）
_COMPANY_SUFFIXES = [
    '有限责任公司', '股份有限公司', '集团有限公司',
    '有限公司', '集团公司', '股份公司',
    '有限', '集团', '股份', '公司',
]


def _is_city(name):
    """判断是否为城市名"""
    return name in _CITY_NAMES


# 常见地名/商名单字后缀（微信备注中常省略）
_PLACE_SUFFIXES = frozenset('口路街巷店厂园区楼门村城场湾')


def _trim_place_suffix(text):
    """去除地名/商名的单字后缀，重复去除直到不再变化。
    
    如 "街道口" → "街道"（去掉"口"）
       "解放路店" → "解放"（先后去掉"店"和"路"）
       "光谷" → "光谷"（"谷"不在后缀集中，保留）
    """
    while len(text) >= 3 and text[-1] in _PLACE_SUFFIXES:
        text = text[:-1]
    return text


def _strip_company_suffix(text):
    """去除公司名后缀，返回核心名称。"""
    for suffix in _COMPANY_SUFFIXES:
        if text.endswith(suffix) and len(text) > len(suffix):
            return text[:-len(suffix)]
    return text


def _strip_city_prefix(text):
    """去除公司名中的城市前缀。"""
    for i in range(2, 5):  # 尝试2-4字城市名
        prefix = text[:i]
        if _is_city(prefix) and len(text) > i:
            return text[i:]
    # 也试试匹配"市"结尾的，如"武汉市"、"深圳市"
    if len(text) >= 3 and text[2] == '市' and _is_city(text[:2]):
        return text[3:]
    return text






def generate_best_search_query(company, name):
    """
    生成微信搜索查询词。
    
    规则（最简有效）：
    1. 从公司名提取模糊公司名——去城市前缀 + 去公司后缀
       (如 "武汉光谷" → "光谷", "上海华为技术有限公司" → "华为技术")
    2. 取客户名称的第一个字（通常是姓氏）
       (如 "东一" → "东", "张三" → "张")
    3. 组合搜索："模糊公司名 客户首字"
       (如 "光谷 东")
    
    如果只有一方有数据，则直接用该方的最佳关键词。
    
    返回 (query_string, debug_info)
    """
    company = str(company).strip() if company else ''
    name = str(name).strip() if name else ''
    
    # 过滤无效值
    if company.lower() in ('nan', 'none', '') :
        company = ''
    if name.lower() in ('nan', 'none', ''):
        name = ''
    
    # 双方都为空
    if not company and not name:
        return '', {'query': '', 'reason': '公司名和客户名为空'}
    
    # --- 只有客户名 ---
    if not company:
        first_char = name[0] if name else ''
        return first_char, {
            'query': first_char,
            'source': 'name_only',
            'company': '',
            'name': name,
            'company_fuzzy': '',
            'name_first': first_char,
        }
    
    # --- 只有公司名 ---
    if not name:
        fuzzy_company = _strip_city_prefix(_trim_place_suffix(_strip_company_suffix(company)))
        if not fuzzy_company or fuzzy_company == company:
            fuzzy_company = company
        return fuzzy_company, {
            'query': fuzzy_company,
            'source': 'company_only',
            'company': company,
            'name': '',
            'company_fuzzy': fuzzy_company,
            'name_first': '',
        }
    
    # --- 双方都有：模糊公司名 + 客户首字 ---
    fuzzy_company = _strip_city_prefix(_trim_place_suffix(_strip_company_suffix(company)))
    if not fuzzy_company:
        fuzzy_company = company
    
    name_first = name[0]  # 客户名称第一个字
    
    query = f"{fuzzy_company} {name_first}"
    
    return query, {
        'query': query,
        'source': 'fuzzy_company+name_first',
        'company': company,
        'name': name,
        'company_fuzzy': fuzzy_company,
        'name_first': name_first,
    }


# ==================== 微信窗口操作 ====================


def find_wechat_window():
    """查找微信窗口句柄"""
    # 微信 4.x 窗口类名是 Qt51514QWindowIcon，标题是 "微信"
    hwnd = win32gui.FindWindow('Qt51514QWindowIcon', '微信')
    if not hwnd:
        hwnd = win32gui.FindWindow('Qt51514QWindowIcon', 'Weixin')
    return hwnd


def activate_wechat():
    """激活微信窗口到前台（处理最小化、后台等状态）"""
    hwnd = find_wechat_window()
    if not hwnd:
        return False, 0

    # ① 检查是否最小化，先强制恢复
    if win32gui.IsIconic(hwnd):
        # 最小化状态：先 SW_SHOW 再 SW_RESTORE，逐步恢复
        win32gui.ShowWindow(hwnd, win32con.SW_SHOW)
        time.sleep(0.3)
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        time.sleep(1.0)  # 等窗口恢复完成（微信窗口恢复较慢）
    else:
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        time.sleep(0.3)

    # ② 验证窗口位置不在 -32000（最小化标志）
    rect = win32gui.GetWindowRect(hwnd)
    if rect[0] <= -30000 or rect[1] <= -30000:
        # 恢复失败，尝试 SW_MAXIMIZE → SW_RESTORE 的二次恢复
        print("  [警告] 微信窗口恢复失败，尝试二次恢复...")
        win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
        time.sleep(0.5)
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        time.sleep(1.0)
        rect = win32gui.GetWindowRect(hwnd)
        if rect[0] <= -30000 or rect[1] <= -30000:
            print("  [错误] 无法恢复微信窗口（可能被系统锁定），请手动恢复微信窗口后重试")
            return False, hwnd

    # ③ 用 AttachThreadInput 绕过前台窗口限制
    foreground_hwnd = win32gui.GetForegroundWindow()
    foreground_tid = win32process.GetWindowThreadProcessId(foreground_hwnd)[0]
    target_tid = win32process.GetWindowThreadProcessId(hwnd)[0]

    if foreground_tid != target_tid:
        win32process.AttachThreadInput(target_tid, foreground_tid, True)
        win32gui.SetForegroundWindow(hwnd)
        win32process.AttachThreadInput(target_tid, foreground_tid, False)
    else:
        win32gui.SetForegroundWindow(hwnd)

    time.sleep(0.5)

    # ④ 如果 SetForegroundWindow 失败，用点击激活（使用已验证的正常坐标）
    fg = win32gui.GetForegroundWindow()
    if fg != hwnd:
        rect = win32gui.GetWindowRect(hwnd)
        # 确保坐标在屏幕范围内（不在 -32000 最小化区域）
        if rect[0] > -30000 and rect[1] > -30000:
            center_x = (rect[0] + rect[2]) // 2
            center_y = (rect[1] + rect[3]) // 2
            pyautogui.click(center_x, center_y)
            time.sleep(0.5)
            fg = win32gui.GetForegroundWindow()
        else:
            print("  [错误] 微信窗口坐标异常，无法点击激活")
            return False, hwnd

    return fg == hwnd, hwnd


def ensure_wechat_foreground(hwnd=None):
    """确保微信窗口在前台，如果不是则重新激活。
    返回 (是否在前台, hwnd)
    """
    if not hwnd:
        hwnd = find_wechat_window()
    if not hwnd:
        return False, 0

    # 检查当前前台窗口
    fg = win32gui.GetForegroundWindow()
    if fg == hwnd:
        return True, hwnd

    # 不在前台，重新激活
    ok, hwnd = activate_wechat()
    if not ok:
        print("  [警告] 微信窗口失去焦点，无法重新激活")
    return ok, hwnd


def click_chat_input(hwnd=None):
    """点击微信聊天输入区域（窗口底部居中）以聚焦输入框。
    微信 4.x 的输入框大约在窗口高度的 80% 位置。
    """
    if not hwnd:
        hwnd = find_wechat_window()
    if not hwnd:
        return False

    rect = win32gui.GetWindowRect(hwnd)
    if rect[0] <= -30000 or rect[1] <= -30000:
        return False

    # 输入框大约在窗口底部 15% 区域，居中偏右
    width = rect[2] - rect[0]
    height = rect[3] - rect[1]
    input_x = rect[0] + int(width * 0.55)
    input_y = rect[1] + int(height * 0.85)

    pyautogui.click(input_x, input_y)
    time.sleep(0.3)
    return True


# v6.0：记录本次搜索实际用的方式（精确名称 / 模糊搜索）。
# 微信 4.x 不暴露界面文字，无法读回当前聊天对象是谁；
# 用这个标记决定是否允许自动发送，而不是假装能自动核对身份。
_LAST_SEARCH = {"mode": "", "query": ""}


def search_friend(name, company=""):
    """在微信中搜索好友并打开聊天窗口。
    
    搜索优先级（两步走）：
    ① 先用 Excel 里的【客户微信名称】精确搜索
    ② 搜不到 → 再用模糊搜索（提取公司核心词+客户首字）
    
    返回 (True, False) 表示搜索成功并打开了聊天，
    返回 (False, True) 表示好友不存在，
    返回 (False, False) 表示窗口或系统异常。
    """
    _LAST_SEARCH.update(mode="", query="")

    # 生成模糊搜索词（备用的）
    fuzzy_query, debug = generate_best_search_query(company, name)
    exact_query = str(name).strip() if name else ''

    if not exact_query and not fuzzy_query:
        print(f"\n  [警告] 搜索词为空")
        return False, False

    # 先确保微信在前台
    ok, hwnd = ensure_wechat_foreground()
    if not ok:
        print("\n  [警告] 搜索前微信窗口不在前台")
        return False, False

    # 确定搜索顺序：①精确名 ②模糊词
    queries_to_try = []
    if exact_query:
        queries_to_try.append((exact_query, '精确名称'))
    if fuzzy_query and fuzzy_query != exact_query:
        queries_to_try.append((fuzzy_query, '模糊搜索'))

    rect = win32gui.GetWindowRect(hwnd)
    width = rect[2] - rect[0]
    height = rect[3] - rect[1]
    contact_list_x = rect[0] + int(width * 0.1)
    contact_list_y = rect[1] + int(height * 0.3)

    # 验证函数：粘贴 ✓ → Ctrl+A+C → 检查
    def verify_chat():
        old = get_clipboard_text()
        set_clipboard_text("\u2713")
        click_chat_input(hwnd)
        time.sleep(0.3)
        pyautogui.hotkey('ctrl', 'v')
        time.sleep(0.2)
        pyautogui.hotkey('ctrl', 'a')
        time.sleep(0.15)
        pyautogui.hotkey('ctrl', 'c')
        time.sleep(0.2)
        copied = get_clipboard_text()
        pyautogui.hotkey('ctrl', 'z')
        time.sleep(0.15)
        set_clipboard_text(old)
        return "\u2713" in copied

    # ① 精确搜索 → 直接验证，搜到就发
    if exact_query:
        pyautogui.click(contact_list_x, contact_list_y)
        time.sleep(0.3)
        pyautogui.hotkey('ctrl', 'f')
        time.sleep(0.8)
        set_clipboard_text(exact_query)
        pyautogui.hotkey('ctrl', 'v')
        time.sleep(SEARCH_WAIT)
        pyautogui.press('enter')
        time.sleep(1.5)
        if verify_chat():
            _LAST_SEARCH.update(mode="精确名称", query=exact_query)
            return True, False

    # ② 精确没搜到 → 退回主界面 → 模糊搜索
    if fuzzy_query and fuzzy_query != exact_query:
        pyautogui.hotkey('ctrl', 'alt', 'w')
        time.sleep(0.5)
        pyautogui.click(contact_list_x, contact_list_y)
        time.sleep(0.3)
        pyautogui.hotkey('ctrl', 'f')
        time.sleep(0.8)
        set_clipboard_text(fuzzy_query)
        pyautogui.hotkey('ctrl', 'v')
        time.sleep(SEARCH_WAIT)
        pyautogui.press('enter')
        time.sleep(1.5)
        if verify_chat():
            _LAST_SEARCH.update(mode="模糊搜索", query=fuzzy_query)
            return True, False

    # 都没搜到，回到主界面搜下一个
    pyautogui.hotkey('ctrl', 'alt', 'w')
    time.sleep(0.5)
    pyautogui.click(contact_list_x, contact_list_y)
    time.sleep(0.3)

    print(f"\n    [跳过] 未找到该好友")
    return False, True


def send_text_message(text):
    """在当前打开的聊天中发送文字消息。
    发送后等待短暂时间让微信渲染消息。"""
    set_clipboard_text(text)
    pyautogui.hotkey('ctrl', 'v')
    time.sleep(SEND_WAIT)
    pyautogui.press('enter')
    time.sleep(0.3)


def send_file_message(filepath):
    """在当前打开的聊天中发送文件"""
    fpath = os.path.abspath(filepath)
    if not os.path.exists(fpath):
        return False

    set_clipboard_file(fpath)
    time.sleep(0.3)
    pyautogui.hotkey('ctrl', 'v')
    time.sleep(FILE_PASTE_WAIT)
    pyautogui.press('enter')
    time.sleep(0.5)
    return True


# ==================== 发送结果检测 ====================


def check_send_failed(hwnd):
    """检测消息是否发送失败（对方已删除/开启好友验证）。
    
    原理：发送消息后，如果对方删除了你，微信会在聊天底部显示灰色系统提示：
    「请先发送朋友验证请求，对方验证通过后，才能聊天。」
    三击选中该提示文字 → Ctrl+C 复制 → 检测关键词。
    返回 True 表示检测到被删除。"""
    try:
        rect = win32gui.GetWindowRect(hwnd)
        if rect[0] <= -30000:
            return False

        width = rect[2] - rect[0]
        height = rect[3] - rect[1]

        # 保存原剪贴板
        old_clipboard = get_clipboard_text()

        # 系统提示在聊天底部（最新消息下方），三击选中
        # 位置：横向居中（50%），纵向底部偏上（65%-75%）
        click_x = rect[0] + int(width * 0.50)
        click_y = rect[1] + int(height * 0.70)

        # 三击选中该行文字
        pyautogui.click(click_x, click_y)
        pyautogui.click(click_x, click_y)
        pyautogui.click(click_x, click_y)
        time.sleep(0.2)

        # Ctrl+C 复制选中的文字
        pyautogui.hotkey('ctrl', 'c')
        time.sleep(0.3)

        copied = get_clipboard_text()

        # 恢复剪贴板
        set_clipboard_text(old_clipboard)

        # 检测关键词
        if '朋友验证' in copied or '验证请求' in copied or '对方验证通过' in copied:
            return True

        return False
    except Exception:
        return False


# ==================== 日志 & 工具函数 ====================


def ensure_dir(path):
    os.makedirs(path, exist_ok=True)


def get_log_path():
    """获取今天的发送日志文件路径"""
    ensure_dir(LOG_DIR)
    today = datetime.now().strftime("%Y-%m-%d")
    return os.path.join(LOG_DIR, f"{today}.csv")


def load_sent_set():
    """读取今天已成功发送的客户名集合（用于断点续发）"""
    log_path = get_log_path()
    sent = set()
    if os.path.exists(log_path):
        try:
            df = pd.read_csv(log_path, encoding="utf-8-sig")
            if "客户名称" in df.columns and "状态" in df.columns:
                sent = set(df[df["状态"] == "成功"]["客户名称"].tolist())
        except Exception:
            pass
    return sent


def log_result(name, tags, rule_matched, status, note=""):
    """追加一条发送记录到今日日志"""
    log_path = get_log_path()
    file_exists = os.path.exists(log_path)
    with open(log_path, "a", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        if not file_exists:
            writer.writerow(["时间", "客户名称", "标签", "匹配资料", "状态", "备注"])
        writer.writerow([
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            name,
            tags,
            rule_matched,
            status,
            note,
        ])


# ==================== v6.0：结构化日志 / 日报 / 预检 ====================

V6_LOG_COLUMNS = [
    "时间", "客户名称", "公司", "搜索词", "搜索方式", "匹配资料",
    "状态", "失败原因", "AI来源", "耗时秒", "备注",
]


def get_v6_log_path():
    ensure_dir(LOG_DIR_V6)
    today = datetime.now().strftime("%Y-%m-%d")
    return os.path.join(LOG_DIR_V6, f"{today}.csv")


def log_result_v6(record):
    """写一条结构化记录。缺的字段补空，列顺序固定，便于汇总复算。"""
    path = get_v6_log_path()
    file_exists = os.path.exists(path)
    with open(path, "a", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=V6_LOG_COLUMNS, extrasaction="ignore")
        if not file_exists:
            writer.writeheader()
        writer.writerow({k: record.get(k, "") for k in V6_LOG_COLUMNS})


def load_sent_set_v6():
    """断点续发：读 v6 日志里今天已成功的客户。与 v5 日志分开。"""
    path = get_v6_log_path()
    if not os.path.exists(path):
        return set()
    try:
        df = pd.read_csv(path, encoding="utf-8-sig")
        if "客户名称" in df.columns and "状态" in df.columns:
            return set(df[df["状态"] == "成功"]["客户名称"].tolist())
    except Exception:
        pass
    return set()


def run_report():
    """纯离线日报：汇总 send_log_v6 下所有 CSV，不碰微信、不联网、不做估算。"""
    import glob
    files = sorted(glob.glob(os.path.join(LOG_DIR_V6, "*.csv")))
    if not files:
        print(f"  没有找到日志文件（目录：{LOG_DIR_V6}）。")
        return
    frames = []
    for p in files:
        try:
            frames.append(pd.read_csv(p, encoding="utf-8-sig"))
        except Exception as e:
            print(f"  [警告] 读取失败 {os.path.basename(p)}: {e}")
    if not frames:
        print("  没有可读的日志记录。")
        return
    df = pd.concat(frames, ignore_index=True)
    total = len(df)
    print("\n" + "=" * 56)
    print("  ToB触达宝 v6.0 — 发送日报（数据来自本地日志，未做任何估算）")
    print("=" * 56)
    print(f"  记录总数: {total}    日志文件: {len(files)} 个")

    def show(title, col):
        if col not in df.columns:
            return
        print(f"\n  {title}:")
        vc = df[col].fillna("(空)").astype(str).value_counts()
        for k, v in vc.items():
            print(f"    {k:<24} {v:>5} 条  ({v / total * 100:.1f}%)")

    show("状态分布", "状态")
    show("搜索方式", "搜索方式")
    show("AI 话术来源", "AI来源")
    show("失败/跳过原因", "失败原因")
    if "耗时秒" in df.columns:
        nums = pd.to_numeric(df["耗时秒"], errors="coerce").dropna()
        if len(nums):
            print(f"\n  单客户耗时(秒): 平均 {nums.mean():.1f} / 中位 {nums.median():.1f} / 最长 {nums.max():.1f}  (n={len(nums)})")
    if "状态" in df.columns:
        ok = int((df["状态"] == "成功").sum())
        print(f"\n  成功 {ok} / {total} = {ok / total * 100:.1f}%")
    print("=" * 56 + "\n")


def run_verify_only(customer_list):
    """只搜索、不发送：逐个打开聊天并截图，输出「人工核对清单」。

    微信 4.x 不暴露界面文字，脚本无法可靠读回当前聊天对象的名字。
    这里不猜测、不判定身份，只把「搜到了什么 + 当时的画面」交给人确认。
    """
    ensure_dir(VERIFY_SHOTS_DIR)
    rows = []
    print("\n  预检模式：只搜索，不发送任何消息。\n")
    for i, (search_name, company, mapped_name, mats, pain_point) in enumerate(customer_list, 1):
        exact = str(search_name).strip()
        fuzzy, debug = generate_best_search_query(company, search_name)
        _LAST_SEARCH.update(mode="", query="")
        t0 = time.time()
        try:
            ok, not_found = search_friend(search_name, company)
        except Exception as e:
            ok, not_found = False, False
            print(f"  [{i}] {search_name} 搜索异常: {e}")
        elapsed = round(time.time() - t0, 1)

        shot = ""
        if ok:
            try:
                safe = re.sub(r'[\\/:*?"<>|]', "_", str(search_name))[:40]
                shot = os.path.join(VERIFY_SHOTS_DIR, f"{i:03d}_{safe}.png")
                pyautogui.screenshot().save(shot)
            except Exception as e:
                shot = f"截图失败:{e}"

        mode = _LAST_SEARCH.get("mode", "")
        result = "打开聊天" if ok else ("未找到" if not_found else "异常")
        risk = "低（精确名）" if mode == "精确名称" else ("高（仅模糊词）" if mode == "模糊搜索" else "—")
        rows.append({
            "序号": i, "客户名称": search_name, "公司": company,
            "精确名": exact, "模糊词": fuzzy, "搜索策略": debug.get("source", ""),
            "实际命中方式": mode or "无", "结果": result, "风险": risk,
            "截图": shot, "耗时秒": elapsed, "人工确认": "", "备注": "",
        })
        print(f"  [{i}] {search_name} -> {result} / {mode or '无'} / {risk}")

    fields = ["序号", "客户名称", "公司", "精确名", "模糊词", "搜索策略",
              "实际命中方式", "结果", "风险", "截图", "耗时秒", "人工确认", "备注"]
    with open(VERIFY_REPORT_FILE, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)
    print(f"\n  预检清单: {VERIFY_REPORT_FILE}")
    print(f"  截图目录: {VERIFY_SHOTS_DIR}（含客户聊天画面，仅本地保存，不要外传或入库）")
    print("  核对方法：打开截图确认是不是目标客户，在「人工确认」列填 是/否。")
    print("  只有确认过的人，才建议在发送时加 --allow-fuzzy 或改用精确名。\n")


# ==================== Excel 读取 ====================


def load_excel(excel_path):
    """
    加载 Excel 资料规则。
      Sheet「资料规则」: 列 = [公司名称, 客户微信名称, 微信名映射, 资料类型, 资料内容, 客户痛点/关注点]
    支持新旧两种列名结构（向后兼容）。
    搜索好友时使用「客户微信名称」（模糊搜索），
    {name} 替换时使用「微信名映射」（若留空则回退为客户微信名称）。
    「客户痛点/关注点」为 v5.0 新增的可选列，留空则不走 AI。
    """
    if not os.path.exists(excel_path):
        print(f"错误：找不到 Excel 文件 {excel_path}")
        sys.exit(1)

    try:
        rules = pd.read_excel(excel_path, sheet_name="资料规则")
    except Exception as e:
        print(f"错误：读取 Excel 失败 - {e}")
        print("请确认 Excel 文件未被其他程序占用，且包含「资料规则」Sheet。")
        sys.exit(1)

    # 列名检测：支持新旧两种结构
    # 新结构: 公司名称 | 客户微信名称 | 微信名映射 | 资料类型 | 资料内容 | 客户痛点/关注点
    # 旧结构: 客户名称（微信昵称/备注） | 微信名映射 | 资料类型 | 资料内容
    col_map = {
        "search": ["客户微信名称", "客户名称（微信昵称/备注）", "客户名称"],
        "mapped": ["微信名映射"],
        "type":   ["资料类型"],
        "content":["资料内容"],
        "company":["公司名称"],
        "pain":   PAIN_COL_NAMES,
    }

    def find_col(alternatives):
        for alt in alternatives:
            if alt in rules.columns:
                return alt
        return None

    search_col = find_col(col_map["search"])
    mapped_col = find_col(col_map["mapped"])
    type_col   = find_col(col_map["type"])
    content_col = find_col(col_map["content"])
    company_col = find_col(col_map["company"])
    pain_col    = find_col(col_map["pain"])

    if not search_col:
        print(f"错误：Excel「资料规则」Sheet 缺少「客户微信名称」列。")
        print(f"当前列名: {list(rules.columns)}")
        sys.exit(1)

    # 删除搜索名为空的行
    rules = rules.dropna(subset=[search_col])
    if rules.empty:
        print("错误：Excel「资料规则」中没有有效的客户数据（客户微信名称列为空）。")
        sys.exit(1)

    # 清洗数据
    rules[search_col] = rules[search_col].astype(str).str.strip()
    if type_col:
        rules[type_col] = rules[type_col].astype(str).str.strip()
    if content_col:
        rules[content_col] = rules[content_col].astype(str).str.strip()

    # 统一列名（后续代码用统一名称访问）
    rename_map = {}
    if search_col != "客户微信名称":
        rename_map[search_col] = "客户微信名称"
    if mapped_col and mapped_col != "微信名映射":
        rename_map[mapped_col] = "微信名映射"
    if type_col and type_col != "资料类型":
        rename_map[type_col] = "资料类型"
    if content_col and content_col != "资料内容":
        rename_map[content_col] = "资料内容"
    if company_col and company_col != "公司名称":
        rename_map[company_col] = "公司名称"
    if pain_col and pain_col != PAIN_COL:
        rename_map[pain_col] = PAIN_COL
    if rename_map:
        rules.rename(columns=rename_map, inplace=True)

    # 确保所有必需列都存在
    for col in ["客户微信名称", "资料类型", "资料内容"]:
        if col not in rules.columns:
            rules[col] = ""

    # 痛点列：缺失就补空列，保证后续 group 取值不会 KeyError
    if PAIN_COL not in rules.columns:
        rules[PAIN_COL] = ""
        if pain_col is None:
            print(f"  [提示] Excel 没有「{PAIN_COL}」列，AI 生成功能将不会触发。")
            print(f"        需要 AI 话术的话，请加一列表头「{PAIN_COL}」并填入客户关注点。")
    # 统一清洗：NaN / None / 空白 → 空字符串
    rules[PAIN_COL] = (
        rules[PAIN_COL]
        .astype(str)
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
        .replace({"nan": "", "None": "", "NaN": ""})
    )

    # 处理微信名映射列（兼容 Excel 公式）
    if "微信名映射" in rules.columns:
        try:
            import openpyxl
            wb_data = openpyxl.load_workbook(excel_path, data_only=True)
            ws_data = wb_data["资料规则"]
            header_row = [c.value for c in ws_data[1]]
            if "微信名映射" in header_row:
                col_idx = header_row.index("微信名映射") + 1
                for row_idx in range(2, ws_data.max_row + 1):
                    cv = ws_data.cell(row=row_idx, column=col_idx).value
                    if cv is not None and not (isinstance(cv, str) and cv.startswith('=')):
                        rules.loc[row_idx - 2, "微信名映射"] = str(cv).strip()
        except Exception:
            pass

        rules["微信名映射"] = rules["微信名映射"].astype(str).str.strip()
        rules["微信名映射"] = rules["微信名映射"].replace('nan', '')
        formula_mask = rules["微信名映射"].str.startswith('=')
        if formula_mask.any():
            print(f"  [提示] 微信名映射列有 {formula_mask.sum()} 个公式无缓存值，已回退为客户微信名称。")
            rules.loc[formula_mask, "微信名映射"] = ""
    else:
        rules["微信名映射"] = ""

    # 确保公司名称列存在
    if "公司名称" not in rules.columns:
        rules["公司名称"] = ""

    # 自动填充微信名映射：如果为空或等于客户微信名称，则自动生成为姓氏+总
    if "微信名映射" in rules.columns and "客户微信名称" in rules.columns:
        for idx in rules.index:
            current = str(rules.at[idx, "微信名映射"]).strip()
            name_val = str(rules.at[idx, "客户微信名称"]).strip()
            if not current or current in ('nan', '', name_val):
                auto_name = auto_generate_mapped_name(name_val)
                if auto_name:
                    rules.at[idx, "微信名映射"] = auto_name

    return rules


def auto_generate_mapped_name(name):
    """根据客户微信名称自动生成微信名映射（姓氏+总）。
    
    规则：
    - 去除特殊符号（非中文、非字母、非数字）
    - 取第一个中文字作为姓氏
    - 加"总"后缀
    示例：东一→东总  张经理→张总  刘二经理→刘总  A_bf张三→张总
    """
    import re
    name = str(name).strip()
    if not name or name.lower() in ('nan', 'none', ''):
        return ''
    cleaned = re.sub(r'[^\u4e00-\u9fff\w]', '', name)
    if not cleaned:
        return ''
    for ch in cleaned:
        if '\u4e00' <= ch <= '\u9fff':
            return ch + '总'
    return cleaned[0] + '总'


def parse_materials(types_str, content_str, customer_name, mapped_name=None):
    """解析资料类型和内容，返回 [(类型, 内容), ...]。"""
    if mapped_name is None:
        mapped_name = customer_name
    types = [t.strip() for t in types_str.split(",") if t.strip() and t.strip() != "nan"]

    if len(types) <= 1:
        mtype = types[0] if types else "文字"
        return [(mtype, content_str.replace("{name}", mapped_name) if mtype == "文字" else content_str)]

    # 多类型：用正则拆分文件路径和文字
    materials = []
    file_matches = FILE_PATH_PATTERN.findall(content_str)
    remaining_text = content_str
    for fm in file_matches:
        remaining_text = remaining_text.replace(fm, "").strip("，,。 .\n\r\t")

    for mtype in types:
        mtype = mtype.strip()
        if mtype == "文字" and remaining_text:
            text = remaining_text.replace("{name}", mapped_name)
            materials.append(("文字", text))
        elif mtype in ("文件", "图片") and file_matches:
            for fm in file_matches:
                materials.append((mtype, fm))

    if not materials:
        materials.append((types[0], content_str.replace("{name}", mapped_name)))

    return materials


def get_materials_for_customer(rules_df, customer_name, tags):
    """根据客户名查出该发的所有资料。"""
    name_col = "客户微信名称"
    mapped_col = "微信名映射"
    matched = rules_df[rules_df[name_col] == customer_name]

    materials = []
    for _, row in matched.iterrows():
        mapped_name = row.get(mapped_col, "")
        if not mapped_name or mapped_name == 'nan' or str(mapped_name).startswith('='):
            mapped_name = customer_name  # 没有映射则回退到搜索名
        parsed = parse_materials(row["资料类型"], row["资料内容"], customer_name, mapped_name)
        materials.extend(parsed)

    return materials


# ==================== AI 文案生成（DeepSeek） ====================
#
# 设计原则：AI 是「锦上添花」，不是「必经环节」。
# 任何异常（没 key / 超时 / 限流 / 余额不足 / 返回空 / 返回格式异常）都必须
# 安静地降级回 Excel 默认文案，绝不允许打断 RPA 主流程。
#
# 三层保护：
#   ① 单客户层：请求超时 + 有限重试 → 失败返回 None → 调用方用默认文案
#   ② 全局层  ：连续失败达阈值 → 熔断，本次运行内不再调用 API（省时间、省额度）
#   ③ 致命层  ：401/402/403（Key 错、欠费）→ 立即熔断，不再做无意义的重复请求

_AI_STATE = {
    "disabled": False,      # 是否已熔断
    "fail_streak": 0,       # 连续失败次数
    "ok_count": 0,          # 成功次数
    "fail_count": 0,        # 失败次数
    "cache_hit": 0,         # 缓存命中次数
}

_AI_CACHE = None            # 懒加载的话术缓存 {md5: 话术}


class _AiFatalError(Exception):
    """不可恢复的 API 错误（Key 无效 / 欠费），触发本次运行内熔断。"""


def _mask_key(key):
    """日志里只显示 Key 的首尾，避免泄露。"""
    if not key:
        return "(未配置)"
    if len(key) <= 10:
        return key[:3] + "***"
    return f"{key[:6]}...{key[-4:]}"


def _build_ai_prompt(company, name, pain_point):
    """拼 Prompt。company 为空时自动退化为只称呼客户，避免出现「未知公司」这种怪句子。"""
    name = str(name or "").strip() or "对方"
    pain_point = str(pain_point or "").strip()
    company = str(company or "").strip()
    target = f"【{company}】的【{name}】" if company else f"【{name}】"
    return (
        f"你是一个资深 To B 销售，现在要给{target}发微信。"
        f"他的关注点是【{pain_point}】。"
        f"请写一段不超过100字的跟进话术，语气自然，像真人聊天，顺便引出我们要发的资料。不要有机器味。"
    )


# system 提示词只约束「输出格式」，不改变业务意图：
# 模型经常自作主张加标题、加引号、加换行、甚至编造一段 materials/xxx.pdf 路径，
# 而微信输入框里的换行会导致粘贴后格式错乱，必须在这里一次性管住。
AI_SYSTEM_PROMPT = (
    "你是一名一线 To B 销售，直接输出能粘贴进微信发送的话术正文。"
    "硬性要求："
    "1) 只输出话术本身，不要任何解释、标题、序号、前缀或后缀；"
    "2) 全文必须是一段话，不允许出现换行；"
    "3) 不允许使用 Markdown 语法（不要 **、#、- 等符号）；"
    "4) 不允许编造具体数字、案例、客户名、价格或文件路径；"
    "5) 不超过100字，口语化，像人打字而不是写公文。"
)


def _clean_ai_text(text):
    """清洗模型返回的话术。返回空串表示这条不可用。"""
    if not text:
        return ""
    t = str(text).strip()
    # 去掉模型爱加的包裹引号
    t = t.strip('"\'“”‘’「」『』《》【】 \t\r\n')
    # 去 Markdown 标记
    t = t.replace("**", "").replace("__", "").replace("`", "")
    # 折行压成单行（★关键：微信输入框里的换行会让整条消息的排版错乱）
    t = re.sub(r"\s*\n+\s*", " ", t)
    t = re.sub(r"[ \t]{2,}", " ", t).strip()
    # 模型可能臆造资料路径，清掉，避免误导客户或触发文件解析
    if FILE_PATH_PATTERN.search(t):
        t = FILE_PATH_PATTERN.sub("", t).strip("，, ")
    t = re.sub(r"materials[\\/][^\s，,。]*", "", t).strip()
    # 删掉路径后会留下连续空格，再压一次（只去空格和悬空逗号，句号是正常结尾要保留）
    t = re.sub(r"[ \t]{2,}", " ", t).strip(" ，,")
    # 超长裁剪：优先在最后一个句末标点处断开，避免留下半句话
    if len(t) > AI_MAX_CHARS:
        cut = t[:AI_MAX_CHARS]
        idx = max(cut.rfind("。"), cut.rfind("！"), cut.rfind("？"),
                  cut.rfind("!"), cut.rfind("?"))
        if idx >= int(AI_MAX_CHARS * 0.6):
            t = cut[:idx + 1]
        else:
            # 留一个字给句号，保证总长度不超限
            t = cut[:AI_MAX_CHARS - 1].rstrip("，,、；; ：:") + "。"
    return t.strip()


def generate_ai_message(company, name, pain_point):
    """调用 DeepSeek 生成个性化跟进话术。

    参数：
        company     公司名称（可为空）
        name        对客户的称呼，建议传「微信名映射」列（如「张总」）
        pain_point  客户痛点/关注点

    返回：
        成功 → 话术字符串（已清洗、单行、≤ AI_MAX_CHARS 字）
        失败 → None（调用方自动降级为 Excel 默认话术，RPA 流程不中断）
    """
    # ---- 前置检查：任何一项不满足都直接降级，不发请求 ----
    if not AI_ENABLED:
        return None
    if _AI_STATE["disabled"]:
        return None
    if requests is None:
        print("    [AI] 未安装 requests 库，降级为默认话术（pip install requests）")
        _AI_STATE["disabled"] = True
        return None
    if not DEEPSEEK_API_KEY:
        print("    [AI] 未配置 DEEPSEEK_API_KEY，降级为默认话术")
        _AI_STATE["disabled"] = True
        return None
    if not str(pain_point or "").strip():
        return None

    payload = {
        "model": DEEPSEEK_MODEL,
        "messages": [
            {"role": "system", "content": AI_SYSTEM_PROMPT},
            {"role": "user", "content": _build_ai_prompt(company, name, pain_point)},
        ],
        "temperature": AI_TEMPERATURE,
        "max_tokens": AI_MAX_TOKENS,
        "stream": False,
    }
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {DEEPSEEK_API_KEY}",
    }

    last_err = "未知错误"
    for attempt in range(1, AI_MAX_ATTEMPTS + 1):
        t0 = time.time()
        try:
            resp = requests.post(
                DEEPSEEK_API_URL,
                headers=headers,
                json=payload,
                timeout=(5, AI_TIMEOUT),   # (连接超时, 读取超时)
            )
            elapsed = time.time() - t0

            if resp.status_code == 200:
                # 解析容错：DeepSeek 走 OpenAI 兼容格式，正常是 choices[0].message.content
                try:
                    data = resp.json()
                    raw = (data.get("choices") or [{}])[0].get("message", {}).get("content", "")
                except (ValueError, AttributeError, IndexError, TypeError) as e:
                    last_err = f"响应解析失败：{type(e).__name__}（返回内容不是预期的 JSON 结构）"
                    raw = None

                if raw is not None:
                    text = _clean_ai_text(raw)
                    if len(text) < 8:
                        last_err = f"返回内容不可用（清洗后仅 {len(text)} 字）"
                    else:
                        _AI_STATE["fail_streak"] = 0
                        _AI_STATE["ok_count"] += 1
                        print(f"    [AI] 生成成功 {elapsed:.1f}s / {len(text)}字")
                        return text

            elif resp.status_code in (401, 403):
                raise _AiFatalError(f"鉴权失败（HTTP {resp.status_code}），请检查 DEEPSEEK_API_KEY 是否正确")
            elif resp.status_code == 402:
                raise _AiFatalError("账户余额不足（HTTP 402），请先充值")
            elif resp.status_code == 429:
                last_err = "触发限流（HTTP 429）"
                time.sleep(3 * attempt)          # 退避后再试
            elif 500 <= resp.status_code < 600:
                last_err = f"服务端错误（HTTP {resp.status_code}）"
                time.sleep(2 * attempt)
            else:
                last_err = f"HTTP {resp.status_code}：{resp.text[:120]}"

        except _AiFatalError as e:
            # 致命错误：本次运行内彻底关闭 AI，后面的客户不再浪费时间去试
            print(f"    [AI] 致命错误：{e}")
            print(f"    [AI] 本次运行内已关闭 AI 生成，后续全部使用 Excel 默认话术")
            _AI_STATE["disabled"] = True
            _AI_STATE["fail_count"] += 1
            return None
        except requests.exceptions.Timeout:
            last_err = f"请求超时（>{AI_TIMEOUT}s）"
        except requests.exceptions.SSLError as e:
            last_err = f"SSL 证书错误：{e}"
        except requests.exceptions.ConnectionError:
            last_err = "网络连接失败（检查网络 / 代理 / 防火墙）"
        except Exception as e:
            # 兜底：任何未预料的异常都不允许穿透到 RPA 主流程
            last_err = f"{type(e).__name__}: {e}"

        print(f"    [AI] 第 {attempt}/{AI_MAX_ATTEMPTS} 次失败：{last_err}")

    # ---- 本次客户彻底失败 → 累计熔断计数 ----
    _AI_STATE["fail_streak"] += 1
    _AI_STATE["fail_count"] += 1
    if _AI_STATE["fail_streak"] >= AI_FAIL_STREAK_LIMIT:
        _AI_STATE["disabled"] = True
        print(f"    [AI] 连续失败 {_AI_STATE['fail_streak']} 次，本次运行内关闭 AI 生成，全部降级为默认话术")
    return None


# ---------- 话术缓存（省钱 + 断点续发时话术一致） ----------


def _ai_cache_key(company, name, pain_point):
    raw = f"{DEEPSEEK_MODEL}|{company}|{name}|{pain_point}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()


def _ai_cache_load():
    global _AI_CACHE
    if _AI_CACHE is not None:
        return _AI_CACHE
    _AI_CACHE = {}
    if AI_CACHE_ENABLED and os.path.exists(AI_CACHE_FILE):
        try:
            with open(AI_CACHE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                _AI_CACHE = data
        except Exception:
            _AI_CACHE = {}      # 缓存损坏不影响主流程，直接当空缓存
    return _AI_CACHE


def _ai_cache_put(key, text):
    cache = _ai_cache_load()
    cache[key] = text
    if not AI_CACHE_ENABLED:
        return
    try:
        with open(AI_CACHE_FILE, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False, indent=1)
    except Exception:
        pass                # 写缓存失败无所谓，下次重新生成即可


def generate_ai_message_cached(company, name, pain_point):
    """带本地缓存的包装。返回 (话术 or None, 来源)。

    来源取值：'cache' 命中缓存 / 'api' 新调用 / 'fallback' 失败降级
    """
    key = _ai_cache_key(company, name, pain_point)
    cache = _ai_cache_load()
    if key in cache and cache[key]:
        _AI_STATE["cache_hit"] += 1
        return cache[key], "cache"

    text = generate_ai_message(company, name, pain_point)
    if text:
        _ai_cache_put(key, text)
        return text, "api"
    return None, "fallback"


def apply_ai_message(materials, ai_text):
    """把 AI 话术写进待发列表（返回新列表，不改原对象）。

    规则：
      - 已有「文字」条目 → 用 AI 话术替换第一条文字（若配了多条文字，其余保留）
      - 只有文件/图片   → 在开头插入一条 AI 文字，先说话、再发资料
    这样「文字+文件」「纯文件」「纯文字」三种资料类型都能正确挂上话术。
    """
    if not ai_text:
        return materials
    result, replaced = [], False
    for mtype, content in materials:
        if mtype == "文字" and not replaced:
            result.append(("文字", ai_text))
            replaced = True
        else:
            result.append((mtype, content))
    if not replaced:
        result.insert(0, ("文字", ai_text))
    return result


def run_mock_ai(customer_list):
    """--mock-ai：只调 API 打印话术，不碰微信、不发任何消息。"""
    print("\n" + "=" * 52)
    print("  MOCK-AI 联调模式：只生成并打印话术，不会发送任何消息")
    print("=" * 52)
    print(f"  API  : {DEEPSEEK_API_URL}")
    print(f"  模型 : {DEEPSEEK_MODEL}")
    print(f"  Key  : {_mask_key(DEEPSEEK_API_KEY)}")
    print(f"  超时 : 连接 5s / 读取 {AI_TIMEOUT}s，最多尝试 {AI_MAX_ATTEMPTS} 次")

    if not DEEPSEEK_API_KEY:
        print("\n  [失败] 未配置 API Key，两种设置方式任选其一：")
        print("     ① 环境变量（推荐）：setx DEEPSEEK_API_KEY \"sk-xxxx\"  然后重开终端")
        print("     ② 改脚本：把配置区的 DEEPSEEK_API_KEY = \"sk-xxxx\" 填上")
        return
    if requests is None:
        print("\n  [失败] 未安装 requests，请先执行：pip install requests")
        return

    targets = [c for c in customer_list if c[4]]
    no_pain = len(customer_list) - len(targets)
    print(f"\n  客户总数: {len(customer_list)} | 有痛点(触发AI): {len(targets)} | 无痛点(用默认文案): {no_pain}")

    if not targets:
        print("\n  没有任何客户填写「客户痛点/关注点」，不会调用 AI。")
        print("  请在该列填一句关注点再测，例如：图纸版本混乱 / 研发进度不可视 / BOM 对不上")
        return

    ok = fail = 0
    t_start = time.time()
    for i, (search_name, company, mapped_name, mats, pain_point) in enumerate(targets, 1):
        print(f"\n  ── [{i}/{len(targets)}] {search_name} | 公司={company or '(空)'} | 称呼={mapped_name}")
        print(f"     痛点: {pain_point}")
        default_text = next((c for t, c in mats if t == "文字"), "")
        if default_text:
            brief = default_text[:50] + ("..." if len(default_text) > 50 else "")
            print(f"     默认话术: {brief}")

        t0 = time.time()
        text, source = generate_ai_message_cached(company, mapped_name, pain_point)
        cost = time.time() - t0

        if text:
            ok += 1
            print(f"     [OK] 来源={source} 耗时={cost:.1f}s 字数={len(text)}")
            print(f"      >>> {text}")
            types = [t for t, _ in apply_ai_message(mats, text)]
            print(f"     发送顺序: {' → '.join(types)}")
        else:
            fail += 1
            print(f"     [降级] 生成失败（{cost:.1f}s），正式运行将使用 Excel 默认话术")

    print("\n" + "=" * 52)
    print(f"  MOCK-AI 完成：成功 {ok} | 降级 {fail} | 总耗时 {time.time() - t_start:.1f}s")
    if _AI_STATE["disabled"]:
        print("  [注意] AI 已熔断，正式运行会全程使用默认话术。请检查 Key / 余额 / 网络。")
    if AI_CACHE_ENABLED:
        print(f"  话术缓存: {AI_CACHE_FILE}（删掉即可强制重新生成）")
    print("=" * 52)


# ==================== 发送核心 ====================


def get_base_dir():
    """获取程序所在目录（兼容 PyInstaller exe 和 Python 脚本两种模式）
    优先使用当前工作目录（用户可见的文件都在项目根目录）。"""
    if getattr(sys, 'frozen', False):
        # PyInstaller exe 模式：用 sys.argv[0] 获取 EXE 实际路径（非临时解压目录）
        return os.path.dirname(os.path.abspath(sys.argv[0]))
    else:
        # Python 脚本模式：使用当前工作目录（用户双击 bat 时 cd 到了项目根目录）
        return os.getcwd()


def resolve_path(content):
    """如果是相对路径，转为绝对路径"""
    if os.path.isabs(content):
        return content
    return os.path.join(get_base_dir(), content)


def send_to_customer(name, materials, company="", dry_run=False):
    """
    向一个客户发送所有资料（使用 pyautogui 自动化）。
    流程：搜索好友（智能模糊搜索：自动提取公司+客户核心关键词）→ 打开聊天 → 逐条发消息/文件。
    每条发送前都会验证微信窗口仍在前台，防止焦点丢失。
    返回状态: "成功" / "已删除" / "不存在" / "跳过" / "失败"
    """
    # ★ 无论 dry_run 与否，都生成并展示模糊搜索策略 ★
    query, debug = generate_best_search_query(company, name)
    query_display = f"[搜索词: {query}]" if query else "[搜索词: (空)]"
    strategy_display = f"策略:{debug.get('source','?')}"
    fuzzy_company = debug.get('company_fuzzy', '')
    name_first = debug.get('name_first', '')
    fuzzy_str = f" 模糊公司名=[{fuzzy_company}]" if fuzzy_company else ""
    first_str = f" 客户首字=[{name_first}]" if name_first else ""

    if dry_run:
        company_info = f" ({company})" if company else ""
        print(f"  [DRY-RUN] 将向 [{name}]{company_info} 发送 {len(materials)} 条资料:")
        # 显示模糊搜索策略
        print(f"    → {query_display} {strategy_display}{fuzzy_str}{first_str}")
        for mtype, content in materials:
            if mtype == "文字":
                print(f"    文字: {content[:40]}...")
            else:
                fpath = resolve_path(content)
                exists = os.path.exists(fpath)
                print(f"    {mtype}: {content} ({'存在' if exists else '不存在!!'})")
        return "成功"

    # 激活微信窗口
    ok, hwnd = activate_wechat()
    if not ok:
        print(f"  [异常] 无法激活微信窗口")
        return "失败"

    # 搜索好友并打开聊天（使用智能模糊搜索：自动提取核心关键词）
    try:
        ok, not_found = search_friend(name, company)
        if not ok:
            if not_found:
                return "不存在"
            print(f"\n  [异常] 搜索好友时微信窗口丢失焦点")
            return "失败"
    except Exception as e:
        print(f"\n  [异常] 搜索好友失败: {e}")
        return "失败"

    # v6.0：微信 4.x 读不回聊天对象的名字，无法自动核对身份。
    # 凡是「只靠模糊词命中」的一律不自动发送，避免发错人。
    # 需要放行时显式加 --allow-fuzzy（建议先跑 --verify-only 人工看截图）。
    if _LAST_SEARCH.get("mode") == "模糊搜索" and not AUTO_SEND_FUZZY:
        print("  [跳过] 仅模糊词命中，无法确认聊天对象；请先 --verify-only 人工确认")
        return "需人工确认"

    # ★ 搜索完成后，再次确认微信在前台 ★
    ok, hwnd = ensure_wechat_foreground(hwnd)
    if not ok:
        print(f"  [异常] 搜索后微信窗口失去焦点")
        return "失败"

    # 逐条发送资料
    all_ok = True
    contact_deleted = False
    for mtype, content in materials:
        try:
            # ★ 每条发送前确认微信仍在前台 ★
            ok, hwnd = ensure_wechat_foreground(hwnd)
            if not ok:
                print(f"  [异常] 发送 {mtype} 时微信窗口失去焦点，跳过")
                all_ok = False
                continue

            # 点击输入框确保焦点在聊天输入区
            click_chat_input(hwnd)
            time.sleep(0.3)

            if mtype == "文字":
                text = content.replace("{name}", name)
                send_text_message(text)
                # 发送后等待系统提示出现（被删除时会出现"朋友验证"提示）
                time.sleep(2.5)
                if check_send_failed(hwnd):
                    print(f"  [已删除] 对方已删除好友或开启好友验证")
                    contact_deleted = True
                    all_ok = False
                    break  # 不再继续发后续消息
                time.sleep(random.uniform(0.5, 1.5))
            elif mtype in ("文件", "图片"):
                fpath = resolve_path(content)
                if not os.path.exists(fpath):
                    print(f"  [警告] 文件不存在: {fpath}")
                    all_ok = False
                    continue
                ok = send_file_message(fpath)
                if not ok:
                    all_ok = False
                # 文件发送后也检测
                time.sleep(2.5)
                if check_send_failed(hwnd):
                    print(f"  [已删除] 对方已删除好友或开启好友验证")
                    contact_deleted = True
                    all_ok = False
                    break
                time.sleep(random.uniform(1, 2))
        except Exception as e:
            print(f"  [异常] 发送失败: {e}")
            all_ok = False

    if contact_deleted:
        return "已删除"
    if all_ok:
        return "成功"
    else:
        return "失败"


# ==================== 环境检查 ====================


def check_environment(dry_run=False, need_wechat=None):
    """运行前环境检查。

    dry_run     : 测试模式（跳过微信相关检查）
    need_wechat : 是否需要微信窗口。None = 由 dry_run 决定；
                  --mock-ai 模式要显式传 False（不碰微信，但也不是 dry_run）
    """
    if need_wechat is None:
        need_wechat = not dry_run
    issues = []

    try:
        import pandas
        import openpyxl
    except ImportError as e:
        issues.append(f"缺少 Python 包: {e}")

    if requests is None:
        issues.append("缺少 Python 包: requests（AI 文案生成需要，pip install requests）")
    elif need_wechat and not DEEPSEEK_API_KEY:
        print("  [提示] 未配置 DEEPSEEK_API_KEY，AI 生成不可用，将全部使用 Excel 默认话术。")

    if need_wechat:
        try:
            import pyautogui
            import win32clipboard
            import win32gui
        except ImportError as e:
            issues.append(f"缺少 Python 包: {e}")

        # 检查微信窗口
        hwnd = find_wechat_window()
        if not hwnd:
            issues.append("未找到微信窗口，请确保 PC 微信已登录且窗口可见")

    if not os.path.exists(EXCEL_FILE):
        issues.append(f"找不到 Excel 文件: {EXCEL_FILE}")

    if not os.path.isdir(MATERIALS_DIR):
        issues.append(f"找不到资料目录: {MATERIALS_DIR}")

    return issues


def check_files_exist(materials):
    """检查所有文件路径是否存在"""
    missing = []
    for mtype, content in materials:
        if mtype in ("文件", "图片"):
            fpath = resolve_path(content)
            if not os.path.exists(fpath):
                missing.append((mtype, content, fpath))
    return missing


# ==================== Excel 模板生成（内置） ====================


def generate_excel_template():
    """生成 Excel 模板（内置功能，exe 模式也可用）
    模板文件生成到当前工作目录（让用户容易找到）。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    output_path = os.path.join(os.getcwd(), "客户资料模板.xlsx")

    def make_header_style():
        font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
        fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        border = Border(left=Side(style="thin"), right=Side(style="thin"),
                        top=Side(style="thin"), bottom=Side(style="thin"))
        return font, fill, align, border

    def make_cell_style():
        font = Font(name="微软雅黑", size=10)
        align = Alignment(vertical="center", wrap_text=True)
        border = Border(left=Side(style="thin"), right=Side(style="thin"),
                        top=Side(style="thin"), bottom=Side(style="thin"))
        return font, None, align, border

    def apply_style(ws, row, col, header=False):
        font, fill, align, border = make_header_style() if header else make_cell_style()
        cell = ws.cell(row=row, column=col)
        cell.font = font
        cell.alignment = align
        cell.border = border
        if header and fill:
            cell.fill = fill

    wb = Workbook()
    # 删除 Workbook() 默认创建的空白 Sheet
    default_sheet = wb.active
    wb.remove(default_sheet)

    # Sheet1: 资料规则（主数据源）
    ws2 = wb.create_sheet("资料规则")
    headers2 = ["公司名称", "客户微信名称", "微信名映射", "资料类型", "资料内容", PAIN_COL]
    for c, h in enumerate(headers2, 1):
        ws2.cell(row=1, column=c, value=h)
        apply_style(ws2, 1, c, header=True)
    rule_demo = [
        ["武汉光谷", "东一", "东总", "文字,文件", "尊敬的{name}，感谢您长期以来的支持！ materials/天禄光海报.jpg", "图纸版本混乱，研发进度不可视"],
        ["深圳腾讯", "张经理", "张总", "文字", "{name}您好，这是我们近期的产品更新，欢迎了解。", "BOM 与设计数据对不上，改一个料号要动好几个系统"],
        ["杭州阿里巴巴", "王总", "王总", "文字,文件", "{name}您好，这里有最新的行业报告，供您参考 materials/report.pdf", ""],
    ]
    for r, row_data in enumerate(rule_demo, 2):
        for c, val in enumerate(row_data, 1):
            ws2.cell(row=r, column=c, value=val)
            apply_style(ws2, r, c)
    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 18
    ws2.column_dimensions["C"].width = 16
    ws2.column_dimensions["D"].width = 12
    ws2.column_dimensions["E"].width = 60
    ws2.column_dimensions["F"].width = 40

    # Sheet2: 使用说明
    ws3 = wb.create_sheet("使用说明")
    instructions = [
        "ToB触达宝 v6.0 - 使用说明（pyautogui / 微信 4.x / AI 话术）", "",
        "【资料规则 Sheet】（主数据源，每行一条规则）",
        "  - 公司名称：客户所在公司（用于模糊搜索辅助 + AI 话术里的公司称呼）",
        "  - 客户微信名称：在微信中搜索的姓名（智能模糊搜索）",
        "  - 微信名映射：{name} 替换时使用的微信显示名（留空则自动生成为姓氏+总）",
        "  - 资料类型：文字 / 文件 / 图片 / 文字,文件（混合）",
        "  - 资料内容：文字中 {name} 自动替换为「微信名映射」列的值；文件路径如 materials/xxx.pdf",
        "  - 客户痛点/关注点：★v5.0 新增，可留空★ 填了就走 AI 生成话术，留空就用上面的默认文字", "",
        "【AI 话术生成 v5.0】",
        "  1) 该列有内容 → 调 DeepSeek 按「公司 + 称呼 + 痛点」生成一段不超过100字的跟进话术",
        "  2) 生成的话术会替换「资料内容」里的那段文字；若资料类型只有文件，则在文件前补一条文字",
        "  3) API 超时/报错/没配 Key → 自动退回 Excel 默认文案，发送流程不会中断",
        "  4) 先跑 python wechat_sender.py --mock-ai 联调，确认话术满意再正式发",
        "  5) 生成结果缓存在 ai_cache.json，同一客户不会重复调用（改痛点或删缓存才会重新生成）", "",
        "【智能模糊搜索 v4.1】",
        "  脚本自动从「公司名称」和「客户微信名称」中提取最简关键词进行搜索：",
        "  - 公司名 → 去城市名 + 去公司后缀（武汉光谷→光谷）",
        "  - 客户名 → 取第一个字（东一→东）",
        "  - 搜索词如「光谷 东」，微信备注为「光谷公司 东经理」也能匹配", "",
        "【运行说明】",
        "  1. 双击 微信批量发送工具.exe → 自动生成此模板",
        "  2. 打开 PC 微信 4.x 并登录（窗口不要最小化）",
        "  3. 编辑本表「资料规则」Sheet，填入客户微信名称和资料",
        "  4. python wechat_sender.py --mock-ai  先看 AI 话术是否符合口味",
        "  5. python wechat_sender.py --dry-run   测试匹配（不发消息）",
        "  6. python wechat_sender.py             正式发送", "",
        "【注意】运行期间不要操作鼠标键盘；微信窗口不要最小化；每天最多 80 人",
    ]
    for r, line in enumerate(instructions, 1):
        cell = ws3.cell(row=r, column=1, value=line)
        cell.font = Font(name="微软雅黑", size=14, bold=True) if r == 1 else Font(name="微软雅黑", size=10)
    ws3.column_dimensions["A"].width = 80

    wb.save(output_path)
    print(f"模板已生成: {output_path}")
    print("请编辑 Excel 填入你的客户和资料，然后运行 --dry-run 测试")


# ==================== 主流程 ====================


def main():
    global AUTO_SEND_FUZZY
    parser = argparse.ArgumentParser(description="ToB触达宝 v6.0（pyautogui / 微信 4.x / AI 话术）")
    parser.add_argument("--dry-run", action="store_true", help="测试模式：不实际发送，只验证 Excel 和匹配")
    parser.add_argument("--mock-ai", action="store_true",
                        help="AI 联调模式：只打印大模型生成的话术，不操作微信、不发消息")
    parser.add_argument("--limit", type=int, default=0, help="只发前 N 个客户（测试用，0=不限制）")
    parser.add_argument("--generate-template", action="store_true", help="生成 Excel 模板文件")
    parser.add_argument("--verify-only", action="store_true",
                        help="预检：只搜索不发送，输出人工核对清单与截图")
    parser.add_argument("--report", action="store_true",
                        help="离线日报：汇总 send_log_v6 下的日志，不碰微信")
    parser.add_argument("--allow-fuzzy", action="store_true",
                        help="允许模糊词命中时自动发送（默认关闭，需先人工确认）")
    args = parser.parse_args()

    if args.allow_fuzzy:
        AUTO_SEND_FUZZY = True
    if args.report:
        run_report()
        return

    # 生成模板模式
    if args.generate_template:
        generate_excel_template()
        return

    print("=" * 50)
    print("  ToB触达宝 v6.0 (pyautogui / 微信 4.x / AI 话术)")
    print("=" * 50)

    if args.dry_run:
        print("  ** 测试模式（DRY-RUN）— 不会实际发送消息 **")
    if args.mock_ai:
        print("  ** AI 联调模式（MOCK-AI）— 只打印 AI 话术，不操作微信 **")

    # 安全提示
    if not args.dry_run and not args.mock_ai:
        print("\n  ⚠️ 运行期间脚本会自动操控鼠标键盘，请不要手动操作！")
        print("  ⚠️ Ctrl+C 可随时中断，下次运行自动跳过已发送的客户。")

    # 0. 环境检查
    print("\n[0/4] 环境检查...")
    issues = check_environment(dry_run=args.dry_run, need_wechat=not (args.dry_run or args.mock_ai))
    if issues:
        print("  发现问题:")
        for issue in issues:
            print(f"    - {issue}")
        sys.exit(1)
    print("  环境检查通过")

    # 1. 加载数据
    print("\n[1/4] 加载 Excel 资料规则...")
    rules = load_excel(EXCEL_FILE)
    print(f"  资料规则数: {len(rules)}")

    # 按客户微信名称分组（同一客户可能有多种资料）
    rules_grouped = rules.groupby("客户微信名称", sort=False)
    # [(search_name, company_name, mapped_name, materials, pain_point), ...]
    customer_list = []
    skip_no_match = []
    all_missing_files = []

    for search_name, group in rules_grouped:
        # 取该组的微信名映射（统一用第一条）
        mapped_name = group["微信名映射"].iloc[0]
        if not mapped_name or mapped_name == 'nan' or str(mapped_name).startswith('='):
            mapped_name = search_name

        # 收集该公司名（仅展示用）
        company_name = group.get("公司名称", pd.Series([""])).iloc[0]
        if pd.isna(company_name):
            company_name = ""

        # 收集痛点：同一客户有多行时，取第一行非空的（避免被空行覆盖）
        pain_point = ""
        if PAIN_COL in group.columns:
            for v in group[PAIN_COL].tolist():
                s = str(v).strip()
                if s and s not in ("nan", "None"):
                    pain_point = s
                    break

        # 解析所有资料
        mats = []
        for _, row in group.iterrows():
            parsed = parse_materials(row["资料类型"], row["资料内容"], search_name, mapped_name)
            mats.extend(parsed)

        if not mats:
            skip_no_match.append(search_name)
            continue

        # 检查文件
        missing = check_files_exist(mats)
        if missing:
            for mtype, content, fpath in missing:
                all_missing_files.append((search_name, mtype, content, fpath))

        customer_list.append((search_name, company_name, mapped_name, mats, pain_point))

    print(f"  待发送客户: {len(customer_list)} 人")
    pain_count = sum(1 for c in customer_list if c[4])
    if pain_count:
        print(f"  其中 {pain_count} 人有「{PAIN_COL}」→ 将走 AI 生成话术")
    else:
        print(f"  没有客户填写「{PAIN_COL}」→ 本次全部使用 Excel 默认文案")
    if skip_no_match:
        print(f"  无匹配资料: {len(skip_no_match)} 人")
    if all_missing_files:
        print(f"\n  [警告] 以下文件不存在:")
        for name, mtype, content, fpath in all_missing_files:
            print(f"    [{name}] {mtype}: {content}")
            print(f"      实际路径: {fpath}")

    if args.limit > 0:
        customer_list = customer_list[:args.limit]
        print(f"  限制模式: 只处理前 {args.limit} 个客户")

    # 2. AI 联调模式：只打印话术，到此结束（不碰微信）
    if args.mock_ai:
        run_mock_ai(customer_list)
        return

    if args.verify_only:
        run_verify_only(customer_list)
        return

    if args.dry_run:
        print("\n[DRY-RUN] 资料匹配预览:")
        for search_name, company, mapped_name, mats, pain_point in customer_list:
            # 生成并展示模糊搜索策略
            query, debug = generate_best_search_query(company, search_name)
            query_display = f"[{query}]" if query else "[空]"
            strategy = debug.get('source', '?')
            fuzzy_company = debug.get('company_fuzzy', '')
            name_first = debug.get('name_first', '')
            fuzzy_str = f" 模糊公司名=[{fuzzy_company}]" if fuzzy_company else ""
            first_str = f" 客户首字=[{name_first}]" if name_first else ""

            print(f"\n  [{search_name}] 公司={company} | 映射名={mapped_name} | 资料={len(mats)}条")
            print(f"    →  微信搜索词: {query_display} (策略:{strategy}){fuzzy_str}{first_str}")
            # DRY-RUN 不调 API（不花钱），只提示会不会走 AI
            if pain_point:
                print(f"    痛点: {pain_point}")
                print(f"    AI : 会调用大模型生成话术，替换下方「文字」条目（失败则用原文）")
            else:
                print(f"    AI : 未填痛点，使用默认文案")
            for mtype, content in mats:
                if mtype == "文字":
                    print(f"    文字: {content[:50]}{'...' if len(content) > 50 else ''}")
                else:
                    fpath = resolve_path(content)
                    status = "存在" if os.path.exists(fpath) else "不存在!!"
                    print(f"    {mtype}: {content} ({status})")
        print(f"\n[DRY-RUN] 完成！共 {len(customer_list)} 人待发送。")
        return

    # 3. 检查今日已发 + 验证微信
    print("\n[3/4] 检查发送记录...")
    sent_set = load_sent_set_v6()
    print(f"  今日已成功发送: {len(sent_set)} 人")
    if len(sent_set) >= DAILY_LIMIT:
        print(f"  已达到每日限额 {DAILY_LIMIT}，今天不发了。")
        return

    remaining_slots = DAILY_LIMIT - len(sent_set)
    print(f"  今日剩余额度: {remaining_slots} 人")

    # 验证微信窗口
    hwnd = find_wechat_window()
    if not hwnd:
        print("\n  ❌ 未找到微信窗口！")
        print("  请确保 PC 微信已登录且窗口可见（不要最小化）")
        sys.exit(1)

    # 检查窗口是否最小化，如果是先尝试恢复
    if win32gui.IsIconic(hwnd):
        print("  微信窗口当前最小化，正在恢复...")
        win32gui.ShowWindow(hwnd, win32con.SW_SHOW)
        time.sleep(0.3)
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        time.sleep(1.0)

    rect = win32gui.GetWindowRect(hwnd)
    print(f"  微信窗口: hwnd={hwnd}, 位置=({rect[0]}, {rect[1]})-({rect[2]}, {rect[3]})")

    # 如果恢复后仍在 -32000，警告并退出
    if rect[0] <= -30000 or rect[1] <= -30000:
        print("\n  ❌ 微信窗口处于最小化状态，无法自动恢复！")
        print("  请手动恢复微信窗口（点击任务栏微信图标），然后重新运行脚本。")
        sys.exit(1)

    # 验证窗口可见面积（太小的窗口可能是隐藏/折叠状态）
    width = rect[2] - rect[0]
    height = rect[3] - rect[1]
    if width < 200 or height < 200:
        print(f"\n  ⚠️ 微信窗口尺寸过小 ({width}x{height})，可能不是正常状态")
        print("  请确保微信窗口是正常大小（不是折叠/隐藏），然后重新运行。")

    # 4. 开始发送
    print("\n[4/4] 开始发送...\n")
    success_count = len(sent_set)
    skip_count = 0
    fail_count = 0
    sent_this_session = 0

    deleted_count = 0

    # 禁用 pyautogui 安全暂停（避免发送中误触发）
    pyautogui.PAUSE = 0.1

    for search_name, company_name, mapped_name, mats, pain_point in customer_list:
        t_customer_start = time.time()
        # 已发过，跳过
        if search_name in sent_set:
            continue

        # 检查限额
        if success_count >= DAILY_LIMIT:
            print(f"\n已达到每日限额 {DAILY_LIMIT}，停止发送。")
            break

        # ★★ AI 个性化话术（在搜索好友之前做，不占用微信窗口焦点时间）★★
        #    有痛点才调用；任何失败都自动降级为 Excel 默认文案，主流程不中断。
        ai_note = ""
        if pain_point:
            ai_text, ai_source = generate_ai_message_cached(company_name, mapped_name, pain_point)
            if ai_text:
                mats = apply_ai_message(mats, ai_text)
                ai_note = f"AI话术[{ai_source}]:{ai_text}"
            else:
                ai_note = "AI降级:使用Excel默认文案"

        # 资料描述
        rule_desc = ", ".join([f"{t}:{c[:20]}" for t, c in mats])
        company_info = f" ({company_name})" if company_name else ""
        print(f"  [{search_name}]{company_info} 映射名={mapped_name} | 资料={len(mats)}条 ", end="", flush=True)

        # 在微信中搜索并发送（搜索用客户微信名称+公司名称模糊搜索，{name} 用映射名）
        status = send_to_customer(search_name, mats, company_name, dry_run=False)
        print(f"-> {status}")

        # v6.0 结构化日志：字段可复算；不写话术全文，避免客户信息散落在日志里
        ai_src_for_log = ""
        if ai_note.startswith("AI话术["):
            ai_src_for_log = ai_note.split("]", 1)[0].replace("AI话术[", "")
        elif ai_note.startswith("AI降级"):
            ai_src_for_log = "降级"
        reason_map = {
            "已删除": "对方已删除好友或开启好友验证",
            "不存在": "未找到该好友",
            "跳过": "未找到该好友",
            "需人工确认": "仅模糊词命中，需人工核对",
            "失败": "发送异常",
        }
        final_status = "成功" if status == "成功" else ("跳过" if status in ("需人工确认", "跳过") else "失败")
        log_result_v6({
            "时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "客户名称": search_name, "公司": company_name,
            "搜索词": _LAST_SEARCH.get("query", ""),
            "搜索方式": _LAST_SEARCH.get("mode", ""),
            "匹配资料": rule_desc, "状态": final_status,
            "失败原因": "" if status == "成功" else reason_map.get(status, "未知"),
            "AI来源": ai_src_for_log,
            "耗时秒": round(time.time() - t_customer_start, 1),
            "备注": "AI话术已生成" if ai_src_for_log and ai_src_for_log != "降级" else "",
        })

        if status == "成功":
            success_count += 1
            sent_this_session += 1
        elif status == "已删除":
            deleted_count += 1
        elif status in ("不存在", "跳过", "需人工确认"):
            skip_count += 1
        else:
            fail_count += 1

        # 随机延迟
        delay = random.uniform(MIN_DELAY, MAX_DELAY)
        print(f"    等待 {delay:.0f} 秒...")
        time.sleep(delay)

        # 批次休息
        if sent_this_session > 0 and sent_this_session % BATCH_SIZE == 0:
            rest = random.uniform(BATCH_REST_MIN, BATCH_REST_MAX)
            print(f"\n  已发 {sent_this_session} 人，休息 {rest/60:.1f} 分钟...\n")
            time.sleep(rest)

    # 统计
    print("\n" + "=" * 50)
    print(f"  发送完毕！")
    print(f"  本次成功: {sent_this_session} | 已删除: {deleted_count} | 跳过: {skip_count} | 失败: {fail_count}")
    print(f"  今日累计: {success_count}/{DAILY_LIMIT}")
    if _AI_STATE["ok_count"] or _AI_STATE["fail_count"] or _AI_STATE["cache_hit"]:
        print(f"  AI 话术: 新生成 {_AI_STATE['ok_count']} | 缓存命中 {_AI_STATE['cache_hit']} | 降级 {_AI_STATE['fail_count']}")
        if _AI_STATE["disabled"]:
            print(f"  [注意] AI 中途熔断，部分客户使用了默认文案")
    print(f"  日志: {get_v6_log_path()}")
    print("=" * 50)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        pass  # sys.exit() is expected
    except KeyboardInterrupt:
        print("\n\n用户中断，退出。")
    except Exception as e:
        print(f"\n❌ 程序异常退出: {e}")
        import traceback
        traceback.print_exc()
        print("\n请截图此错误信息并反馈。")
        try:
            input("\n按 Enter 键退出...")
        except:
            pass
