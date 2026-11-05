"""
ToB触达宝 v6.0 — 离线回归测试

不装微信、不装 pyautogui / pywin32 也能跑：用桩件顶替界面依赖，
只验证「可验证」这一层的逻辑，绝不向任何真实客户发消息。

运行：
    D:/Python/python.exe docs/test_v6_offline.py
"""
import contextlib
import csv
import io
import os
import sys
import tempfile
import types

# ---------------------------------------------------------------- 桩件
def _module(name, **attrs):
    m = types.ModuleType(name)
    for k, v in attrs.items():
        setattr(m, k, v)
    sys.modules[name] = m
    return m


_pag = _module("pyautogui", PAUSE=0.1)
_pag.click = lambda *a, **k: None
_pag.hotkey = lambda *a, **k: None
_pag.press = lambda *a, **k: None
_pag.write = lambda *a, **k: None
_pag.screenshot = lambda: None
_pag.size = lambda: (1920, 1080)
_pag.FAILSAFE = False

_clip = _module("win32clipboard", CF_UNICODETEXT=13, CF_HDROP=15)
_clip.OpenClipboard = lambda: None
_clip.EmptyClipboard = lambda: None
_clip.SetClipboardData = lambda *a, **k: None
_clip.GetClipboardData = lambda *a, **k: ""
_clip.CloseClipboard = lambda: None

_con = _module("win32con", SW_SHOW=5, SW_RESTORE=9)

_gui = _module("win32gui")
_gui.FindWindow = lambda *a, **k: 1
_gui.EnumWindows = lambda *a, **k: None
_gui.GetWindowText = lambda *a, **k: "微信"
_gui.GetClassName = lambda *a, **k: "Qt51514QWindowIcon"
_gui.IsWindowVisible = lambda *a, **k: True
_gui.GetForegroundWindow = lambda: 1
_gui.GetWindowRect = lambda *a, **k: (0, 0, 1000, 800)
_gui.SetForegroundWindow = lambda *a, **k: None
_gui.ShowWindow = lambda *a, **k: None
_gui.IsIconic = lambda *a, **k: False

_module("win32process")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wechat_sender_v6 as v6  # noqa: E402

# ---------------------------------------------------------------- 测试框架
PASS, FAIL = [], []


def check(name, cond, detail=""):
    if cond:
        PASS.append(name)
        print(f"  PASS  {name}")
    else:
        FAIL.append(name)
        print(f"  FAIL  {name}  {detail}")


def section(title):
    print(f"\n--- {title} ---")


# ---------------------------------------------------------------- 1 结构化日志
section("1. 结构化日志与断点续发")
with tempfile.TemporaryDirectory() as tmp:
    v6.LOG_DIR_V6 = os.path.join(tmp, "send_log_v6")
    v6.log_result_v6({"客户名称": "张三", "状态": "成功", "搜索方式": "精确名称", "耗时秒": 3.2})
    v6.log_result_v6({"客户名称": "李四", "状态": "跳过", "失败原因": "仅模糊词命中，需人工核对",
                      "搜索方式": "模糊搜索", "耗时秒": 1.1})
    v6.log_result_v6({"客户名称": "王五", "状态": "成功", "AI来源": "api", "耗时秒": 5.0})
    p = v6.get_v6_log_path()
    with open(p, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    check("日志表头固定且完整", list(rows[0].keys()) == v6.V6_LOG_COLUMNS,
          str(list(rows[0].keys())))
    check("写入 3 条记录", len(rows) == 3, str(len(rows)))
    check("缺字段自动补空", rows[0]["失败原因"] == "" and rows[0]["AI来源"] == "")
    check("断点续发只取成功的", v6.load_sent_set_v6() == {"张三", "王五"},
          str(v6.load_sent_set_v6()))
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        v6.run_report()
    out = buf.getvalue()
    check("日报含状态分布", "状态分布" in out)
    check("日报含搜索方式", "搜索方式" in out)
    check("日报含 AI 来源", "AI 话术来源" in out)
    check("日报成功率可复算", "成功 2 / 3 = 66.7%" in out, out[-300:])
    check("日报声明未做估算", "未做任何估算" in out)
    # v5 日志与 v6 日志互不干扰
    check("v5 日志函数仍存在", callable(v6.log_result) and callable(v6.load_sent_set))

# ---------------------------------------------------------------- 2 发送前身份核对
section("2. 仅模糊词命中不自动发送")
calls = {"text": 0, "file": 0}
v6.activate_wechat = lambda: (True, 1)
v6.ensure_wechat_foreground = lambda hwnd=None: (True, 1)
v6.click_chat_input = lambda hwnd=None: True
v6.check_send_failed = lambda hwnd: False
v6.send_text_message = lambda text: calls.__setitem__("text", calls["text"] + 1)
v6.send_file_message = lambda path: True
v6.resolve_path = lambda p: p


def _fake_search(name, company=""):
    return True, False


v6.search_friend = _fake_search

v6.AUTO_SEND_FUZZY = False
v6._LAST_SEARCH.update(mode="模糊搜索", query="光谷 东")
r1 = v6.send_to_customer("东一", [("文字", "您好")], "武汉光谷")
check("模糊命中 → 返回需人工确认", r1 == "需人工确认", str(r1))
check("模糊命中 → 一条消息都没发", calls["text"] == 0 and calls["file"] == 0, str(calls))

v6._LAST_SEARCH.update(mode="精确名称", query="东一")
r2 = v6.send_to_customer("东一", [("文字", "您好")], "武汉光谷")
check("精确命中 → 正常发送", r2 == "成功", str(r2))
check("精确命中 → 确实调用了发送", calls["text"] == 1, str(calls))

v6.AUTO_SEND_FUZZY = True
v6._LAST_SEARCH.update(mode="模糊搜索", query="光谷 东")
r3 = v6.send_to_customer("东一", [("文字", "您好")], "武汉光谷")
check("显式放行后模糊命中可发送", r3 == "成功", str(r3))
v6.AUTO_SEND_FUZZY = False

# ---------------------------------------------------------------- 3 搜索方式标记
section("3. 搜索方式标记（精确 / 模糊）")
real_search = None
src_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "wechat_sender.py")
v5_text = open(src_path, encoding="utf-8").read()
check("v5.0 原文件不含 v6 新参数", "--verify-only" not in v5_text and "_LAST_SEARCH" not in v5_text)
check("v6 保留原有风控参数",
      all(s in open(os.path.join(os.path.dirname(src_path), "wechat_sender_v6.py"),
                    encoding="utf-8").read()
          for s in ("DAILY_LIMIT = 80", "MIN_DELAY = 8", "MAX_DELAY = 25", "BATCH_SIZE = 20")))

# ---------------------------------------------------------------- 4 预检清单
section("4. --verify-only 只搜索、不发送")
with tempfile.TemporaryDirectory() as tmp:
    v6.VERIFY_SHOTS_DIR = os.path.join(tmp, "verify_shots")
    v6.VERIFY_REPORT_FILE = os.path.join(tmp, "verify_report.csv")

    class _Shot:
        def save(self, path):
            with open(path, "wb") as f:
                f.write(b"fake-png")

    _pag.screenshot = lambda: _Shot()
    sent_spy = {"n": 0}
    v6.send_text_message = lambda text: sent_spy.__setitem__("n", sent_spy["n"] + 1)

    def _search_set_mode(name, company=""):
        v6._LAST_SEARCH.update(mode="模糊搜索" if name == "东一" else "精确名称",
                               query=name)
        return True, False

    v6.search_friend = _search_set_mode
    customers = [
        ("东一", "武汉光谷", "东经理", [("文字", "资料")], "图纸版本混乱"),
        ("张三", "", "张总", [("文字", "资料")], ""),
    ]
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        v6.run_verify_only(customers)
    with open(v6.VERIFY_REPORT_FILE, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    check("预检清单 2 行", len(rows) == 2, str(len(rows)))
    check("清单含人工确认空列", "人工确认" in rows[0] and rows[0]["人工确认"] == "")
    check("模糊命中被标为高风险", rows[0]["风险"].startswith("高"), rows[0]["风险"])
    check("精确命中被标为低风险", rows[1]["风险"].startswith("低"), rows[1]["风险"])
    check("每个命中都留了截图", all(r["截图"].endswith(".png") for r in rows))
    check("预检没有发任何消息", sent_spy["n"] == 0, str(sent_spy))
    check("截图确实落盘", len(os.listdir(v6.VERIFY_SHOTS_DIR)) == 2)

# ---------------------------------------------------------------- 汇总
print("\n" + "=" * 56)
print(f"  通过 {len(PASS)} 项 / 失败 {len(FAIL)} 项")
if FAIL:
    for n in FAIL:
        print(f"    - {n}")
    sys.exit(1)
print("  全部通过（全程未连接微信、未发送任何真实消息）")
print("=" * 56)
