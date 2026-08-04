"""
微信批量发送工具 v4.0 — 主脚本
功能：读 Excel → 按客户名匹配资料 → pyautogui 自动操作 PC 微信 4.x 发送
特性：随机延迟、每日限量、断点续发、发送日志、dry-run 测试模式

适配方案：pyautogui + win32gui + 剪贴板（纯键盘/鼠标自动化）
  - 不依赖 UIA / pyweixin（微信 4.1.10+ 加强了 UIA 检测，UIA 不可用）
  - 用 Ctrl+F 搜索好友 → 剪贴板粘贴 → Enter 打开聊天 → 发消息/文件
  - 发文字：剪贴板粘贴 + Enter
  - 发文件：DROPFILES 格式复制到剪贴板 + Ctrl+V + Enter

用法：
  python wechat_sender.py             # 正常发送
  python wechat_sender.py --dry-run   # 测试模式（不实际发送，只验证 Excel 和匹配）
  python wechat_sender.py --limit 3   # 只发前 3 个（测试用）

前提：
  - PC 微信 4.x 已登录且窗口可见（不要最小化）
  - 运行期间不要操作鼠标键盘（脚本会自动操控）
"""
import argparse
import csv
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


def search_friend(name, company=""):
    """在微信中搜索好友并打开聊天窗口。
    
    搜索优先级（两步走）：
    ① 先用 Excel 里的【客户微信名称】精确搜索
    ② 搜不到 → 再用模糊搜索（提取公司核心词+客户首字）
    
    返回 (True, False) 表示搜索成功并打开了聊天，
    返回 (False, True) 表示好友不存在，
    返回 (False, False) 表示窗口或系统异常。
    """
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


# ==================== Excel 读取 ====================


def load_excel(excel_path):
    """
    加载 Excel 资料规则。
      Sheet「资料规则」: 列 = [公司名称, 客户微信名称, 微信名映射, 资料类型, 资料内容]
    支持新旧两种列名结构（向后兼容）。
    搜索好友时使用「客户微信名称」（模糊搜索），
    {name} 替换时使用「微信名映射」（若留空则回退为客户微信名称）。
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
    # 新结构: 公司名称 | 客户微信名称 | 微信名映射 | 资料类型 | 资料内容
    # 旧结构: 客户名称（微信昵称/备注） | 微信名映射 | 资料类型 | 资料内容
    col_map = {
        "search": ["客户微信名称", "客户名称（微信昵称/备注）", "客户名称"],
        "mapped": ["微信名映射"],
        "type":   ["资料类型"],
        "content":["资料内容"],
        "company":["公司名称"],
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
    if rename_map:
        rules.rename(columns=rename_map, inplace=True)

    # 确保所有必需列都存在
    for col in ["客户微信名称", "资料类型", "资料内容"]:
        if col not in rules.columns:
            rules[col] = ""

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


def check_environment(dry_run=False):
    """运行前环境检查"""
    issues = []

    try:
        import pandas
        import openpyxl
    except ImportError as e:
        issues.append(f"缺少 Python 包: {e}")

    if not dry_run:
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
    headers2 = ["公司名称", "客户微信名称", "微信名映射", "资料类型", "资料内容"]
    for c, h in enumerate(headers2, 1):
        ws2.cell(row=1, column=c, value=h)
        apply_style(ws2, 1, c, header=True)
    rule_demo = [
        ["武汉光谷", "东一", "东总", "文字,文件", "尊敬的{name}，感谢您长期以来的支持！ materials/天禄光海报.jpg"],
        ["深圳腾讯", "张经理", "张总", "文字", "{name}您好，这是我们近期的产品更新，欢迎了解。"],
        ["杭州阿里巴巴", "王总", "王总", "文字,文件", "{name}您好，这里有最新的行业报告，供您参考 materials/report.pdf"],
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

    # Sheet2: 使用说明
    ws3 = wb.create_sheet("使用说明")
    instructions = [
        "微信批量发送工具 v4.1 - 使用说明（pyautogui / 微信 4.x）", "",
        "【资料规则 Sheet】（主数据源，每行一条规则）",
        "  - 公司名称：客户所在公司（用于模糊搜索辅助）",
        "  - 客户微信名称：在微信中搜索的姓名（智能模糊搜索）",
        "  - 微信名映射：{name} 替换时使用的微信显示名（留空则自动生成为姓氏+总）",
        "  - 资料类型：文字 / 文件 / 图片 / 文字,文件（混合）",
        "  - 资料内容：文字中 {name} 自动替换为「微信名映射」列的值；文件路径如 materials/xxx.pdf", "",
        "【智能模糊搜索 v4.1】",
        "  脚本自动从「公司名称」和「客户微信名称」中提取最简关键词进行搜索：",
        "  - 公司名 → 去城市名 + 去公司后缀（武汉光谷→光谷）",
        "  - 客户名 → 取第一个字（东一→东）",
        "  - 搜索词如「光谷 东」，微信备注为「光谷公司 东经理」也能匹配", "",
        "【运行说明】",
        "  1. 双击 微信批量发送工具.exe → 自动生成此模板",
        "  2. 打开 PC 微信 4.x 并登录（窗口不要最小化）",
        "  3. 编辑本表「资料规则」Sheet，填入客户微信名称和资料",
        "  4. 双击 exe 开始发送（或先 --dry-run 测试匹配）", "",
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
    parser = argparse.ArgumentParser(description="微信批量发送工具 v4.0（pyautogui / 微信 4.x）")
    parser.add_argument("--dry-run", action="store_true", help="测试模式：不实际发送，只验证 Excel 和匹配")
    parser.add_argument("--limit", type=int, default=0, help="只发前 N 个客户（测试用，0=不限制）")
    parser.add_argument("--generate-template", action="store_true", help="生成 Excel 模板文件")
    args = parser.parse_args()

    # 生成模板模式
    if args.generate_template:
        generate_excel_template()
        return

    print("=" * 50)
    print("  微信批量发送工具 v4.0 (pyautogui / 微信 4.x)")
    print("=" * 50)

    if args.dry_run:
        print("  ** 测试模式（DRY-RUN）— 不会实际发送消息 **")

    # 安全提示
    if not args.dry_run:
        print("\n  ⚠️ 运行期间脚本会自动操控鼠标键盘，请不要手动操作！")
        print("  ⚠️ Ctrl+C 可随时中断，下次运行自动跳过已发送的客户。")

    # 0. 环境检查
    print("\n[0/4] 环境检查...")
    issues = check_environment(dry_run=args.dry_run)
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
    customer_list = []  # [(search_name, company_name, mapped_name, materials, missing_files), ...]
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

        customer_list.append((search_name, company_name, mapped_name, mats))

    print(f"  待发送客户: {len(customer_list)} 人")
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

    if args.dry_run:
        print("\n[DRY-RUN] 资料匹配预览:")
        for search_name, company, mapped_name, mats in customer_list:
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
    sent_set = load_sent_set()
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

    for search_name, company_name, mapped_name, mats in customer_list:
        # 已发过，跳过
        if search_name in sent_set:
            continue

        # 检查限额
        if success_count >= DAILY_LIMIT:
            print(f"\n已达到每日限额 {DAILY_LIMIT}，停止发送。")
            break

        # 资料描述
        rule_desc = ", ".join([f"{t}:{c[:20]}" for t, c in mats])
        company_info = f" ({company_name})" if company_name else ""
        print(f"  [{search_name}]{company_info} 映射名={mapped_name} | 资料={len(mats)}条 ", end="", flush=True)

        # 在微信中搜索并发送（搜索用客户微信名称+公司名称模糊搜索，{name} 用映射名）
        status = send_to_customer(search_name, mats, company_name, dry_run=False)
        print(f"-> {status}")

        if status == "成功":
            log_result(search_name, company_name, rule_desc, "成功")
            success_count += 1
            sent_this_session += 1
        elif status == "已删除":
            log_result(search_name, company_name, rule_desc, "失败", "已删除")
            deleted_count += 1
        elif status == "不存在":
            log_result(search_name, company_name, rule_desc, "失败", "不存在")
            skip_count += 1
        elif status == "跳过":
            log_result(search_name, company_name, rule_desc, "跳过", "未找到该好友")
            skip_count += 1
        else:
            log_result(search_name, company_name, rule_desc, "失败", "发送异常")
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
    print(f"  日志: {get_log_path()}")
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
