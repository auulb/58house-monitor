# -*- coding: utf-8 -*-
"""
GetCity.py —— 生成「有效城市地图」ConfigRightCity.json

读取 city_map.json 里的全部城市，用与 run.py 完全相同的筛选条件：
    总价 8 万以下 / 精装修 / 普通住宅 / 面积降序 / 只取第一页
逐城检查是否有搜索结果，只保留有结果的城市。

输出 ConfigRightCity.json，可供 run.py / GetMultiCity.py 直接使用：
    cities / city_map / details / stats / zero_cities / failed_cities

要点：
    * 沿用你现有 Chrome 的 cookie，不另开浏览器实例、不切 profile
    * 锁定窗口句柄（HWND），标题变化 / 多标签 / 多窗口都不会打错地方
    * 单线程 / 每城一次页面请求 / 失败不重试 / 遇验证立即停
    * 回传失败时只重发本地脚本，绝不重新加载页面
"""
import json
import os
import random
import subprocess
import threading
import time
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

BASE = os.path.dirname(os.path.abspath(__file__))
PS1 = os.path.join(BASE, "tools", "computer_use.ps1")
POWERSHELL = os.path.join(
    os.environ.get("SystemRoot", r"C:\Windows"),
    "System32", "WindowsPowerShell", "v1.0", "powershell.exe",
)
CONFIG_PATH = os.path.join(BASE, "config.json")
CITY_MAP_PATH = os.path.join(BASE, "city_map.json")

RECEIVER_TITLE = "WB_GETCITY"
RECEIVER_PORT = 8766

_received = []
_lock = threading.Lock()


class Receiver(BaseHTTPRequestHandler):
    def do_GET(self):
        qs = parse_qs(urlparse(self.path).query)
        data = qs.get("data", [""])[0]
        if data:
            with _lock:
                _received.append(data)
        page = (
            "<!doctype html><html><head><title>%s</title></head>"
            "<body>ok</body></html>" % RECEIVER_TITLE
        )
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.end_headers()
        self.wfile.write(page.encode("utf-8"))

    def log_message(self, *args):
        pass


def start_receiver(port):
    srv = ThreadingHTTPServer(("127.0.0.1", port), Receiver)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv


# ---------------- 桌面控制（常驻进程，无黑窗口） ----------------
_client = None


def _get_client():
    global _client
    if _client is None:
        import cu_client
        _client = cu_client.get_client(os.path.dirname(PS1), POWERSHELL)
    return _client


def close_client():
    global _client
    if _client is not None:
        try:
            _client.close()
        except Exception:
            pass
        _client = None


def cu(op, payload=None):
    return _get_client().call(op, payload or {})


def press(*keys):
    return cu("key", {"keys": list(keys)})


def type_text(text):
    return cu("type", {"text": text})


def paste_text(text):
    """长文本（URL / 地址栏脚本）用剪贴板粘贴，避免 SendInput 丢字符。"""
    try:
        cu("setclip", {"text": text})
    except RuntimeError:
        return type_text(text)
    return press("ctrl+v")


def type_slow(text, chunk=25, gap_ms=0):
    """分块键入长文本：一次塞太多按键会被系统丢弃，长脚本会缺字符。"""
    return cu("type", {"text": text, "slow": True, "chunk": chunk, "gapMs": gap_ms})


def send_js(js):
    """在地址栏执行一段 JS——全程键盘键入，绝不使用粘贴。

    Chrome 对「粘贴进地址栏的 javascript:」有硬限制：提交时会被拦截
    （变成搜索或重载页面），这是防 paste-jacking 的机制。
    只粘贴前缀、分段粘贴都会被拦，所以这里整段键入，
    再用分块发送保证长脚本不丢字符。
    """
    js = (js or "").strip()
    if not js:
        return None
    try:
        activate_collector()             # 焦点必须在采集窗口，否则按键会打偏
    except RuntimeError:
        pass
    press("ctrl+l")                      # 选中地址栏全部内容
    time.sleep(0.25)
    type_slow(js)                        # 分块键入整段脚本
    time.sleep(0.25)
    return press("enter")


CHROME_CANDIDATES = [
    os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"),
                 "Google", "Chrome", "Application", "chrome.exe"),
    os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
                 "Google", "Chrome", "Application", "chrome.exe"),
    os.path.join(os.environ.get("LOCALAPPDATA", ""),
                 "Google", "Chrome", "Application", "chrome.exe"),
]


def launch_chrome(wait=5):
    """Chrome 没打开时用默认用户目录拉起（登录状态 / cookie 不变）。"""
    for path in CHROME_CANDIDATES:
        if path and os.path.exists(path):
            try:
                subprocess.Popen([path, "about:blank"], creationflags=0x08000000)
                time.sleep(wait)
                return True
            except Exception:
                continue
    return False


def list_chrome_windows():
    """枚举顶层窗口，挑出可见且有标题的 Chrome 窗口。"""
    try:
        data = cu("windows", {})
    except RuntimeError:
        return []
    out = []
    for w in data.get("windows") or []:
        cls = str(w.get("cls") or "")
        title = str(w.get("title") or "")
        proc = str(w.get("proc") or "").lower()
        if "Chrome_WidgetWin_1" not in cls:
            continue
        # WorkBuddy / VS Code 等 Electron 应用的窗口类名同样是 Chrome_WidgetWin_1，
        # 只看类名会认错窗口并把按键打到别处，所以按进程名再筛一遍。
        if proc and proc not in ("chrome", "chrome.exe"):
            continue
        if str(w.get("visible")) not in ("True", "true", "1"):
            continue
        if not title.strip():
            continue
        out.append(w)
    return out


def pick_window():
    """优先挑已经打开 58 页面的窗口，其次任意 Chrome 窗口。"""
    wins = list_chrome_windows()
    for w in wins:
        if "58" in str(w.get("title") or ""):
            return int(w["hwnd"])
    if wins:
        return int(wins[0]["hwnd"])
    return 0


def activate_hwnd(hwnd):
    """把窗口切到前台；必须真的到了前台才算成功，否则按键会打偏到别的窗口。"""
    for _ in range(3):
        try:
            res = cu("activatehwnd", {"hwnd": int(hwnd)})
        except RuntimeError:
            return False
        if res.get("foreground", True):
            return True
        time.sleep(0.2)
    return False


_HWND = 0


def current_hwnd():
    """锁定一个窗口句柄并复用；窗口被关掉时自动重挑。"""
    global _HWND
    if _HWND and activate_hwnd(_HWND):
        return _HWND
    hwnd = pick_window()
    if not hwnd:
        if launch_chrome():
            time.sleep(2)
            hwnd = pick_window()
    if not hwnd:
        raise RuntimeError("没有找到 Chrome 窗口，请先打开 Chrome 再运行。")
    _HWND = hwnd
    return hwnd


def activate_collector(title_hint=None):
    """所有操作锁定同一个窗口句柄。"""
    global _HWND
    if _HWND and activate_hwnd(_HWND):
        return _HWND
    _HWND = 0
    return current_hwnd()


def init_browser(port, title):
    """选定采集窗口并打开本机回传页（确认通道），返回窗口句柄。"""
    global _HWND
    _HWND = 0
    hwnd = current_hwnd()
    activate_hwnd(hwnd)
    press("ctrl+l")
    time.sleep(0.25)
    activate_hwnd(hwnd)
    paste_text("http://127.0.0.1:%d/?init=1" % port)
    press("enter")
    time.sleep(1.5)
    return hwnd


def rand_sleep(lo, hi):
    time.sleep(random.uniform(lo, hi))


def safe_timing(gc, timing, key, default, floor):
    """读取间隔配置并强制安全下限，防止误改造成高频请求。"""
    val = gc.get(key, timing.get(key, default))
    try:
        val = float(val)
    except Exception:
        val = float(default)
    return max(val, float(floor))


def build_filtered_url(base_url, filters):
    host = urlparse(base_url).netloc
    path = "/ershoufang/" + str(filters.get("path", "")).strip("/") + "/"
    query = str(filters.get("price_query", "")).strip().lstrip("?")
    return "https://" + host + path + ("?" + query if query else "")


def check_captcha(cfg):
    anti = cfg.get("anti_crawl", {})
    if not anti.get("stop_on_captcha", True):
        return
    title = cu("info").get("foregroundWindow", {}).get("title", "")
    for kw in anti.get("captcha_keywords", ["验证", "验证码", "安全验证", "访问频繁"]):
        if kw in title:
            raise RuntimeError("检测到可能的验证/风控页面（%s），已立即停止。请人工处理后重试。" % kw)


def page_is_target(keywords=("58同城", "58.com", "anjuke")):
    """判断前台页是否仍停在 58 的结果页（而不是本机回传页）。"""
    try:
        title = cu("info").get("foregroundWindow", {}).get("title", "") or ""
    except Exception:
        return False
    if "WB_" in title:
        return False
    lowered = title.lower()
    return any(k.lower() in lowered for k in keywords)


def make_check_js(label, port):
    """只统计列表页第一页的条数，不进任何详情页。

    页面是异步渲染的，这里在页面内轮询最多约 10 秒等 __NUXT__ 就绪，
    轮询完全在本地进行，不会向 58 多发请求。
    """
    lbl = json.dumps(label, ensure_ascii=False)
    send = (
        'location.href="http://127.0.0.1:%d/?data="+encodeURIComponent('
        '"@@CHECK@@"+%s+"@@"+n+"@@"+t+"@@"+wy)'
    ) % (port, lbl)
    return (
        "javascript:(function(){var tries=0;function go(){var n=-1,t=0,wy=0;try{"
        "var d=window.__NUXT__.data[0].list;"
        "n=d.list.length;t=d.total||0;"
        "d.list.forEach(function(x){var y=x.info.property.attribute.house_age;"
        "if(y&&/^\\d+$/.test(String(y).trim()))wy++;});"
        "}catch(e){}"
        "if(n<0&&tries<12){tries++;setTimeout(go,800);return;}"
        + send +
        "};go()})()"
    )


def wait_for_result(label, timeout):
    """返回 (条数, total, 有年份条数)；None 表示未回传；-1 表示页面未就绪。"""
    prefix = "@@CHECK@@" + label + "@@"
    deadline = time.time() + timeout
    while time.time() < deadline:
        with _lock:
            for i, item in enumerate(_received):
                if item.startswith(prefix):
                    _received.pop(i)
                    parts = item[len(prefix):].split("@@")
                    try:
                        n = int(parts[0])
                        t = int(parts[1]) if len(parts) > 1 else 0
                        wy = int(parts[2]) if len(parts) > 2 else 0
                        return n, t, wy
                    except Exception:
                        return -1, 0, 0
        time.sleep(0.4)
    return None


def check_one(label, url, cfg, port, title_hint, load_min, load_max, recv_timeout):
    """每城只发一次页面请求；脚本没被地址栏接收时只重发本地脚本。"""
    activate_collector(title_hint)
    press("ctrl+l")
    time.sleep(0.25)
    activate_collector(title_hint)
    paste_text(url)
    press("enter")
    rand_sleep(load_min, load_max)
    check_captcha(cfg)

    js = make_check_js(label, port)
    result = None
    for attempt in range(3):
        activate_collector(title_hint)
        send_js(js)
        result = wait_for_result(label, 45 if attempt == 0 else 40)
        if result is not None:
            if result[0] >= 0:
                return result
            if attempt < 2:
                continue
            return result
        # 页面若仍停在 58，说明脚本没被接收，重发不产生新请求
        if attempt < 2 and page_is_target():
            continue
        return None
    return result


def write_json(path, payload):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def main():
    global RECEIVER_TITLE, RECEIVER_PORT

    cfg = json.load(open(CONFIG_PATH, encoding="utf-8"))
    city_map = json.load(open(CITY_MAP_PATH, encoding="utf-8"))
    gc = cfg.get("get_city", {})
    timing = cfg.get("timing", {})
    anti = cfg.get("anti_crawl", {})

    RECEIVER_TITLE = str(gc.get("window_title", "WB_GETCITY"))
    RECEIVER_PORT = int(gc.get("receiver_port", 8766))
    out_name = str(gc.get("output", "ConfigRightCity.json"))
    out_path = os.path.join(BASE, out_name)
    limit = int(gc.get("city_limit", 0) or 0)

    load_min = safe_timing(gc, timing, "page_load_min_sec", 6, 5)
    load_max = safe_timing(gc, timing, "page_load_max_sec", 10, load_min + 1)
    between_min = safe_timing(gc, timing, "between_cities_min_sec", 8, 6)
    between_max = safe_timing(gc, timing, "between_cities_max_sec", 15, between_min + 1)
    recv_timeout = max(float(timing.get("receive_timeout_sec", 30)), 15)
    pause_n = max(int(gc.get("long_pause_every_n_cities",
                            anti.get("long_pause_every_n_cities", 10))), 1)
    pause_sec = max(float(gc.get("long_pause_sec", anti.get("long_pause_sec", 45))), 20)

    filters = cfg.get("filters", {})
    filter_desc = filters.get("desc") or "总价8万以下 / 精装修 / 普通住宅 / 面积降序"

    items = list(city_map.items())
    if limit > 0:
        items = items[:limit]

    print("待检查城市：%d｜单线程｜每城一次请求｜失败不重试" % len(items))
    print("筛选条件：%s" % filter_desc)
    print("通道：端口 %d / 窗口标题 %s（不影响 run.py）" % (RECEIVER_PORT, RECEIVER_TITLE))
    print("反爬：页面等待 %.0f~%.0f 秒，城间间隔 %.0f~%.0f 秒，每 %d 城长休 %.0f 秒"
          % (load_min, load_max, between_min, between_max, pause_n, pause_sec))

    try:
        server = start_receiver(RECEIVER_PORT)
    except OSError:
        print("端口 %d 已被占用。请关闭占用程序，或修改 config.json 里 get_city.receiver_port。"
              % RECEIVER_PORT)
        return

    status = "complete"
    kept, zero, failed = [], [], []
    details = []
    total_listings = total_with_year = 0

    try:
        hwnd_hint = init_browser(RECEIVER_PORT, RECEIVER_TITLE)
        for idx, (name, info) in enumerate(items, 1):
            base_url = info.get("url", "")
            if not base_url:
                failed.append(name)
                continue
            target = build_filtered_url(base_url, filters)
            print("[%d/%d] %s" % (idx, len(items), name))
            try:
                result = check_one(name, target, cfg, RECEIVER_PORT, hwnd_hint,
                                   load_min, load_max, recv_timeout)
            except RuntimeError as e:
                print("  [停止] %s" % e)
                status = "stopped_by_captcha"
                break
            hwnd_hint = 0

            if result is None or result[0] < 0:
                failed.append(name)
                print("  失败：未取回数据，不重试")
                continue

            n, t, wy = result
            mx = max(int(n), int(t))
            details.append({
                "city": name,
                "url": base_url,
                "province": info.get("province", ""),
                "count": max(int(n), 0),
                "total": max(int(t), 0),
                "with_year": max(int(wy), 0),
            })
            if mx > 0:
                kept.append(name)
                print("  保留：total=%d / 首页=%d / 有年份=%d" % (t, n, wy))
            else:
                zero.append(name)
                print("  剔除：0 条")

            if pause_n > 0 and idx % pause_n == 0:
                print("  长休息 %d 秒，降低对方服务器压力" % pause_sec)
                time.sleep(pause_sec)
            else:
                rand_sleep(between_min, between_max)

            if idx % 15 == 0:
                write_json(out_path, {
                    "status": "running",
                    "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "filter": filters,
                    "cities": kept,
                    "city_map": {k: city_map[k] for k in kept if k in city_map},
                    "details": details,
                    "zero_cities": zero,
                    "failed_cities": failed,
                })
                print("  进度已写入 %s" % out_name)
    finally:
        server.shutdown()
        close_client()

    for d in details:
        total_listings += d["total"] if d["total"] else d["count"]
        total_with_year += d["with_year"]

    payload = {
        "status": status,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "filter": filters,
        "stats": {
            "checked": len(kept) + len(zero) + len(failed),
            "with_results": len(kept),
            "zero": len(zero),
            "failed": len(failed),
            "total_listings": total_listings,
            "total_with_year": total_with_year,
        },
        "cities": kept,
        "city_map": {k: city_map[k] for k in kept if k in city_map},
        "details": details,
        "zero_cities": zero,
        "failed_cities": failed,
    }
    write_json(out_path, payload)

    print("\n完成汇总")
    print("  状态：%s" % status)
    print("  已检查：%d" % payload["stats"]["checked"])
    print("  有结果城市：%d" % len(kept))
    print("  0 条城市：%d" % len(zero))
    print("  失败城市：%d" % len(failed))
    print("  合计房源（total 之和）：%d" % total_listings)
    if failed:
        print("  失败清单：" + "、".join(failed[:20]))
    print("  输出文件：%s" % out_path)


if __name__ == "__main__":
    main()
