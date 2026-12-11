# -*- coding: utf-8 -*-
"""
58 同城二手房批量采集器（零 AI 调用 / 可双击启动）
启动前：修改 config.json 里的 cities 数组。
"""
import json
import os
import random
import re
import subprocess
import sys
import threading
import time
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError as _e:
    # 无控制台（打包为 exe）时 sys.stderr 可能不存在，不能直接 print
    try:
        sys.stderr.write("缺少 openpyxl（%s）\n" % _e)
    except Exception:
        pass
    raise SystemExit(1)

BASE = os.path.dirname(os.path.abspath(__file__))
PS1 = os.path.join(BASE, "tools", "computer_use.ps1")
POWERSHELL = os.path.join(
    os.environ.get("SystemRoot", r"C:\Windows"),
    "System32", "WindowsPowerShell", "v1.0", "powershell.exe",
)
CONFIG_PATH = os.path.join(BASE, "config.json")
CITY_MAP_PATH = os.path.join(BASE, "city_map.json")

_received = []
_lock = threading.Lock()


class Receiver(BaseHTTPRequestHandler):
    def do_GET(self):
        qs = parse_qs(urlparse(self.path).query)
        data = qs.get("data", [""])[0]
        if data:
            with _lock:
                _received.append(data)
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.end_headers()
        self.wfile.write(
            b"<!doctype html><html><head><title>WB_COLLECTOR</title></head>"
            b"<body>ok</body></html>"
        )

    def log_message(self, *args):
        pass


def start_receiver(port):
    srv = ThreadingHTTPServer(("127.0.0.1", port), Receiver)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv


_client = None


def _get_client():
    """常驻桌面控制进程（首次调用时按最终 PS1 路径创建）。"""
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


def activate(title):
    return cu("activate", {"title": title})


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
        raise RuntimeError("没有找到 Chrome 窗口，请先打开 Chrome 再点击运行。")
    _HWND = hwnd
    return hwnd


def activate_collector(title_hint=None):
    """所有操作锁定同一个窗口句柄：标题变化、多标签、多窗口都不会打错地方。"""
    global _HWND
    if _HWND and activate_hwnd(_HWND):
        return _HWND
    _HWND = 0
    return current_hwnd()


CHROME_CANDIDATES = [
    os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"),
                 "Google", "Chrome", "Application", "chrome.exe"),
    os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
                 "Google", "Chrome", "Application", "chrome.exe"),
    os.path.join(os.environ.get("LOCALAPPDATA", ""),
                 "Google", "Chrome", "Application", "chrome.exe"),
]


def launch_chrome(wait=5):
    """Chrome 没打开时自动拉起，避免第一次点击就失败。"""
    for path in CHROME_CANDIDATES:
        if path and os.path.exists(path):
            try:
                subprocess.Popen([path, "about:blank"],
                                 creationflags=0x08000000)
                time.sleep(wait)
                return True
            except Exception:
                continue
    return False


def init_browser(port):
    """选定采集窗口（沿用你现有 Chrome 的 cookie）并打开本机回传页。"""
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


def rand_sleep(lo, hi):
    time.sleep(random.uniform(lo, hi))


def resolve_city(entry, city_map, reverse_map):
    entry = str(entry).strip()
    if not entry:
        return None
    if "|" in entry:
        label, url = [x.strip() for x in entry.split("|", 1)]
        province = reverse_map.get(urlparse(url).netloc, "")
        return label, url, province
    if entry.lower().startswith("http"):
        host = urlparse(entry).netloc
        return entry, entry, reverse_map.get(host, "")
    info = city_map.get(entry)
    if not info:
        print("  [跳过] 城市映射中找不到：%s（可在 cities 里直接写完整URL）" % entry)
        return None
    return entry, info["url"], info.get("province", "")


def build_filtered_url(base_url, filters):
    host = urlparse(base_url).netloc
    path = "/ershoufang/" + str(filters.get("path", "")).strip("/") + "/"
    query = str(filters.get("price_query", "")).strip().lstrip("?")
    return "https://" + host + path + ("?" + query if query else "")


def make_extract_js(label, port, page_no=1):
    """一次地址栏 JS 同时回传本页房源 + 翻页信息，不增加对 58 的请求。

    列表页是异步渲染的，这里在页面内轮询最多约 10 秒等 __NUXT__ 就绪。
    """
    lbl = json.dumps(label, ensure_ascii=False)
    send = (
        'location.href="http://127.0.0.1:%d/?data="+encodeURIComponent('
        "'@@PAGE@@'+%s+'@@'+%d+'@@'+JSON.stringify(ROWSET))"
    ) % (port, lbl, page_no)
    return (
        "javascript:(function(){var tries=0;function go(){"
        "var ROWSET={r:null,n:0,t:0,nx:'',lp:0};try{"
        "var d=window.__NUXT__.data[0].list;"
        "ROWSET.n=d.list.length;ROWSET.t=parseInt(d.total)||0;"
        "ROWSET.r=d.list.map(function(x){var p=x.info.property,a=p.attribute,"
        "c=x.info.community,b=x.info.broker;return{"
        "f:p.title,price:a.price,unit:a.avg_price,area:a.area_num,"
        "room:a.room_num,hall:a.hall_num,toilet:a.toilet_num,"
        "orient:a.orient,floor:a.floor_level,year:a.house_age,"
        "broker:b.name,company:b.company_name,community:c.name,"
        "address:c.address,url:p.pc_url.split('?')[0]};});"
        "var e=document.querySelector('a.next[href]');if(e)ROWSET.nx=e.href;"
        "var z=document.querySelector('.page-item.last a');"
        "if(z)ROWSET.lp=parseInt(z.innerText)||0;"
        "}catch(err){}"
        "if(ROWSET.r===null&&tries<12){tries++;setTimeout(go,800);return;}"
        + send +
        "};go()})()"
    )


def wait_for_page(label, page_no, timeout):
    """返回 {r, n, t, nx, lp}；None 表示未回传。"""
    prefix = "@@PAGE@@" + label + "@@" + str(page_no) + "@@"
    for _ in range(3):
        deadline = time.time() + timeout / 3.0
        while time.time() < deadline:
            with _lock:
                for i, item in enumerate(_received):
                    if item.startswith(prefix):
                        _received.pop(i)
                        try:
                            obj = json.loads(item[len(prefix):])
                            return obj if isinstance(obj, dict) else {"r": []}
                        except Exception:
                            return {"r": []}
            time.sleep(0.4)
    return None


def check_captcha(cfg):
    anti = cfg.get("anti_crawl", {})
    if not anti.get("stop_on_captcha", True):
        return
    title = cu("info").get("foregroundWindow", {}).get("title", "")
    for kw in anti.get("captcha_keywords", ["验证", "验证码", "安全验证", "访问频繁"]):
        if kw in title:
            raise RuntimeError("检测到可能的验证/风控页面（%s），已停止。请人工处理后重试。" % kw)


def page_is_target(keywords=("58同城", "58.com", "anjuke")):
    """判断 Chrome 前台页是否仍停在 58 的结果页（而不是本机回传页）。"""
    try:
        title = cu("info").get("foregroundWindow", {}).get("title", "") or ""
    except Exception:
        return False
    if "WB_" in title:
        return False
    lowered = title.lower()
    return any(k.lower() in lowered for k in keywords)


def collect_one(label, url, cfg, port, title_hint, page_no=1):
    """打开一页筛选结果并回传数据；每页只请求一次，不进详情页。"""
    timing = cfg.get("timing", {})
    activate_collector(title_hint)
    press("ctrl+l")
    time.sleep(0.25)
    activate_collector(title_hint)
    paste_text(url)
    press("enter")
    rand_sleep(timing.get("page_load_min_sec", 5), timing.get("page_load_max_sec", 9))
    check_captcha(cfg)

    js = make_extract_js(label, port, page_no)
    payload = None
    for attempt in range(3):
        activate_collector(title_hint)
        send_js(js)
        payload = wait_for_page(label, page_no, 45 if attempt == 0 else 40)
        if payload is not None:
            if payload.get("r") is not None:
                return payload
            if attempt < 2:
                continue
            return payload
        # 页面若仍停在 58，说明脚本没被地址栏接收，重发不产生新请求
        if attempt < 2 and page_is_target():
            continue
        return None
    return payload


def make_rows(records, label, province, skip_no_year, seen):
    rows = []
    if not isinstance(records, list):
        return rows
    for item in records:
        if not isinstance(item, dict):
            continue
        year = str(item.get("year") or "").strip()
        if skip_no_year and (not year or not year.isdigit()):
            continue
        url = str(item.get("url") or "").strip()
        if not url or url in seen:
            continue
        seen.add(url)
        price = str(item.get("price") or "").strip()
        unit = str(item.get("unit") or "").strip()
        area = str(item.get("area") or "").strip()
        room = item.get("room") or ""
        hall = item.get("hall") or ""
        toilet = item.get("toilet") or ""
        layout = "%s室%s厅%s卫" % (room, hall, toilet) if room else ""
        rows.append([
            label, province, item.get("f") or "",
            price + "万" if price else "",
            unit + "元/㎡" if unit else "",
            area, layout, item.get("orient") or "",
            item.get("floor") or "", year,
            item.get("broker") or "", item.get("company") or "",
            item.get("community") or "", item.get("address") or "", url,
        ])
    return rows


def write_excel(rows, path):
    headers = ["城市", "省份", "标题", "总价", "单价", "面积(㎡)", "室厅卫",
               "朝向", "楼层信息", "建造年份", "中介姓名", "中介公司",
               "小区名称", "房源地址", "房源网址"]
    wb = Workbook()
    ws = wb.active
    ws.title = "房源数据"
    ws.append(headers)
    for row in rows:
        ws.append(row)

    fill = PatternFill("solid", fgColor="D32F2F")
    font = Font(color="FFFFFF", bold=True)
    for c in ws[1]:
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center")

    widths = [12, 12, 50, 10, 12, 12, 12, 10, 20, 12, 12, 24, 22, 26, 58]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for r in range(2, ws.max_row + 1):
        cell = ws.cell(row=r, column=15)
        if cell.value:
            cell.hyperlink = cell.value
            cell.font = Font(color="0563C1", underline="single")
        for c in range(1, 16):
            ws.cell(row=r, column=c).alignment = Alignment(
                vertical="center", wrap_text=(c in (3, 14))
            )
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:O%d" % ws.max_row
    wb.save(path)


def main():
    cfg = json.load(open(CONFIG_PATH, encoding="utf-8"))
    city_map = json.load(open(CITY_MAP_PATH, encoding="utf-8"))

    # 城市地图优先级：ConfigMultiPageCity（>50条，翻页用）> ConfigRightCity（有结果）> config.cities
    map_source = "config.json"
    multi_path = os.path.join(BASE, "ConfigMultiPageCity.json")
    right_path = os.path.join(BASE, "ConfigRightCity.json")
    use_multi = bool(cfg.get("use_multi_city", False))
    use_right = bool(cfg.get("use_right_city", False))
    if not cfg.get("cities"):
        use_right = True
    if use_multi and os.path.exists(multi_path):
        multi = json.load(open(multi_path, encoding="utf-8"))
        if multi.get("cities"):
            cfg["cities"] = multi["cities"]
            if multi.get("city_map"):
                city_map = multi["city_map"]
            map_source = "ConfigMultiPageCity.json"
            print("已启用翻页城市地图：%d 城（结果 > %s 条，%s 生成）" %
                  (len(cfg["cities"]), multi.get("threshold", "50"),
                   multi.get("generated_at", "未知时间")))
        else:
            print("提示：ConfigMultiPageCity.json 里没有城市，请先运行 GetMultiCity.py。")
    elif use_right and os.path.exists(right_path):
        right = json.load(open(right_path, encoding="utf-8"))
        if right.get("cities"):
            cfg["cities"] = right["cities"]
            if right.get("city_map"):
                city_map = right["city_map"]
            map_source = "ConfigRightCity.json"
            print("已启用有效城市地图：%d 城（%s 生成）" %
                  (len(cfg["cities"]), right.get("generated_at", "未知时间")))
        else:
            print("提示：ConfigRightCity.json 里没有有效城市，请改用 config.json 的 cities。")
    elif use_right:
        print("提示：未找到 ConfigRightCity.json，请先运行 GetCity.py；本次按 config.json 的 cities 执行。")

    reverse_map = {urlparse(v["url"]).netloc: v.get("province", "") for v in city_map.values()}
    port = int(cfg.get("receiver_port", 8765))
    server = start_receiver(port)
    our_title = init_browser(port)

    anti = cfg.get("anti_crawl", {})
    timing = cfg.get("timing", {})
    filters = cfg.get("filters", {})
    out_cfg = cfg.get("output", {})
    skip_no_year = bool(out_cfg.get("skip_no_year", True))
    max_retry = int(anti.get("max_retries_per_city", 0))
    backoff = int(anti.get("retry_backoff_sec", 60))
    pause_n = int(anti.get("long_pause_every_n_cities", 20))
    pause_sec = int(anti.get("long_pause_sec", 20))

    pag = cfg.get("pagination", {})
    pag_enabled = bool(pag.get("enabled", True))
    max_pages = max(int(pag.get("max_pages_per_city", 10)), 1)
    page_min = max(float(pag.get("between_pages_min_sec", 4)), 2.0)
    page_max = max(float(pag.get("between_pages_max_sec", 8)), page_min + 1.0)
    req_pause_n = max(int(pag.get("long_pause_every_requests", 20)), 1)
    req_pause_sec = max(float(pag.get("long_pause_sec", 20)), 10.0)
    stop_no_new = bool(pag.get("stop_when_no_new", True))

    entries = cfg.get("cities", [])
    print("城市数：%d｜单线程｜失败不狂刷｜翻页：%s（每城最多 %d 页）" %
          (len(entries), "开" if pag_enabled else "关", max_pages if pag_enabled else 1))

    all_rows = []
    seen = set()
    ok = zero = failed = skipped = 0
    failed_cities = []
    page_requests = 0
    paged_cities = 0

    try:
        for idx, entry in enumerate(entries, 1):
            resolved = resolve_city(entry, city_map, reverse_map)
            if not resolved:
                skipped += 1
                continue
            label, base_url, province = resolved
            target = build_filtered_url(base_url, filters)
            print("[%d/%d] %s" % (idx, len(entries), label))

            page_no = 1
            page_url = target
            city_raw = city_new = city_pages = 0
            city_failed = False

            while True:
                payload = None
                for attempt in range(max_retry + 1):
                    try:
                        payload = collect_one(label, page_url, cfg, port,
                                              our_title, page_no)
                    except RuntimeError as e:
                        print("  [停止] %s" % e)
                        return
                    our_title = "WB_COLLECTOR"
                    if payload is not None:
                        break
                    if attempt < max_retry:
                        wait = backoff * (attempt + 1)
                        print("  未回传，%d 秒后再试（仅此一次）" % wait)
                        time.sleep(wait)

                if payload is None:
                    city_failed = True
                    break

                records = payload.get("r")
                if records is None:
                    print("  第%d页：页面未就绪，未取回数据（不重试）" % page_no)
                    city_failed = True
                    break
                if not isinstance(records, list):
                    records = []
                before = len(seen)
                new_rows = make_rows(records, label, province, skip_no_year, seen)
                raw_new = len(seen) - before
                all_rows.extend(new_rows)
                city_raw += len(records)
                city_new += len(new_rows)
                city_pages += 1
                page_requests += 1
                total_hint = payload.get("t") or 0
                last_hint = payload.get("lp") or 0
                print("  第%d页：%d 条原始 / %d 条入表%s" % (
                    page_no, len(records), len(new_rows),
                    "（total=%s，末页=%s）" % (total_hint, last_hint)
                    if page_no == 1 else ""))

                nxt = str(payload.get("nx") or "").strip()
                if not pag_enabled or not nxt or page_no >= max_pages:
                    break
                try:
                    host = urlparse(nxt).netloc
                except Exception:
                    host = ""
                if not nxt.startswith("https://") or not (
                        host.endswith("58.com") or host.endswith("anjuke.com")):
                    print("  [停止翻页] 下一页链接异常：%s" % nxt[:80])
                    break
                if stop_no_new and raw_new == 0:
                    print("  [停止翻页] 本页无新增房源，避免重复请求")
                    break

                page_no += 1
                page_url = nxt
                if req_pause_n > 0 and page_requests % req_pause_n == 0:
                    print("  长休息 %d 秒，降低对方服务器压力" % req_pause_sec)
                    time.sleep(req_pause_sec)
                else:
                    rand_sleep(page_min, page_max)

            if city_failed:
                failed += 1
                failed_cities.append(label)
                print("  失败：未取回数据，不重试")
                continue

            if city_pages > 1:
                paged_cities += 1
            if city_raw == 0:
                zero += 1
                print("  完成：0 条（共 %d 页）" % city_pages)
            else:
                ok += 1
                print("  完成：共 %d 页 / %d 条原始 / %d 条入表" %
                      (city_pages, city_raw, city_new))

            if pause_n > 0 and idx % pause_n == 0:
                print("  长休息 %d 秒，降低对方服务器压力" % pause_sec)
                time.sleep(pause_sec)
            else:
                rand_sleep(timing.get("between_cities_min_sec", 4),
                           timing.get("between_cities_max_sec", 8))
    finally:
        time.sleep(2)
        server.shutdown()

    date = datetime.now().strftime("%Y%m%d")
    name = str(out_cfg.get("filename_pattern", "58同城_二手房采集_{date}.xlsx")).replace("{date}", date)
    out_path = os.path.join(BASE, name)
    write_excel(all_rows, out_path)

    print("\n完成汇总")
    print("  城市地图：%s" % map_source)
    print("  有数据城市：%d" % ok)
    print("  0 条城市：%d" % zero)
    print("  失败城市：%d" % failed)
    print("  跳过城市：%d" % skipped)
    print("  发生翻页的城市：%d" % paged_cities)
    print("  页面请求总数：%d" % page_requests)
    print("  有效房源（已去重）：%d" % len(all_rows))
    if failed_cities:
        print("  失败清单：" + "、".join(failed_cities))
    print("  输出文件：" + out_path)

    json.dump(
        {"date": date, "ok": ok, "zero": zero, "failed": failed,
         "skipped": skipped, "rows": len(all_rows),
         "map_source": map_source, "pagination_enabled": pag_enabled,
         "paged_cities": paged_cities, "page_requests": page_requests,
         "failed_cities": failed_cities, "output": out_path},
        open(os.path.join(BASE, "last_run.json"), "w", encoding="utf-8"),
        ensure_ascii=False, indent=2,
    )


if __name__ == "__main__":
    main()
