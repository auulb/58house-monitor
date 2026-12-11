# -*- coding: utf-8 -*-
"""采集引擎：复用已验证的 GetCity.py / run.py 通道，写入 SQLite。"""
import json
import os
import sys
import time
from datetime import datetime

BASE = os.path.dirname(os.path.abspath(__file__))
PARENT = os.path.dirname(BASE)
FROZEN = getattr(sys, "frozen", False)
if FROZEN:
    # 只读资源打包进 exe；Excel 等产出写到 exe 所在目录
    RES_ROOT = os.path.join(sys._MEIPASS, "res")
    DATA_DIR = os.path.dirname(sys.executable)
else:
    RES_ROOT = PARENT
    DATA_DIR = BASE
sys.path.insert(0, PARENT)
sys.path.insert(0, BASE)
sys.path.insert(0, RES_ROOT)

import GetCity as G  # noqa: E402
import run as R  # noqa: E402
from store import Store  # noqa: E402

if FROZEN:
    _bundled_ps1 = os.path.join(RES_ROOT, "tools", "computer_use.ps1")
    G.PS1 = _bundled_ps1
    R.PS1 = _bundled_ps1

CITY_MAP_PATH = os.path.join(RES_ROOT, "city_map.json")

# 与网站筛选控件对应的编码（j=装修 / z=物业 / ra=排序）
DECOR_OPTIONS = {
    "不限": "", "毛坯": "j1", "简单装修": "j2",
    "精装修": "j4", "豪华装修": "j5",
}
PROPERTY_OPTIONS = {
    "不限": "", "普通住宅": "z1", "公寓": "z2", "别墅": "z3",
}
SORT_OPTIONS = {
    "默认排序": "", "面积降序": "ra2", "价格降序": "ra4",
}
PRICE_OPTIONS = {
    "不限": "", "5万以下": "0_5", "8万以下": "0_8", "10万以下": "0_10",
    "20万以下": "0_20", "30万以下": "0_30", "50万以下": "0_50",
    "100万以下": "0_100", "自定义": "__custom__",
}
DEFAULT_UI_FILTER = {
    "price": "8万以下",
    "price_min": "",
    "price_max": "",
    "decor": "精装修",
    "property": "普通住宅",
    "sort": "面积降序",
    "use_custom_path": False,
    "custom_path": "",
}


def build_filter(ui):
    """把界面选择转换成 run.py 可用的 filters 字典。"""
    if ui.get("use_custom_path") and str(ui.get("custom_path") or "").strip():
        path = str(ui["custom_path"]).strip().strip("/")
    else:
        path = "".join([
            DECOR_OPTIONS.get(ui.get("decor", ""), ""),
            PROPERTY_OPTIONS.get(ui.get("property", ""), ""),
            SORT_OPTIONS.get(ui.get("sort", ""), ""),
        ])

    price_key = ui.get("price", "8万以下")
    if price_key == "自定义":
        lo = str(ui.get("price_min") or "").strip()
        hi = str(ui.get("price_max") or "").strip()
        rng = ((lo or "0") + "_" + hi) if hi else ""
    else:
        rng = PRICE_OPTIONS.get(price_key, "")

    query = ("prices=%s&isPricesCustom=1" % rng) if rng else ""
    desc = "总价%s / %s / %s / %s" % (
        price_key, ui.get("decor", "不限"), ui.get("property", "不限"),
        ui.get("sort", "默认排序"),
    )
    return {"path": path, "price_query": query, "desc": desc}


def build_runtime_cfg(app_cfg, ui_filter):
    """合并软件配置与界面筛选，生成采集模块用的 cfg。"""
    cfg = json.loads(json.dumps(app_cfg))  # 深拷贝
    cfg["filters"] = build_filter(ui_filter)
    return cfg


def _progress(prog, idx, total, name, extra=""):
    try:
        prog(idx, total, name, extra)
    except Exception:
        pass


def close_clients():
    """退出或任务结束时释放常驻桌面控制进程。"""
    for mod in (G, R):
        try:
            mod.close_client()
        except Exception:
            pass


def _cooldown(log, stopped, seconds):
    """启动前的冷却等待：被风控后先等一会儿再请求，可随时停止。"""
    try:
        sec = float(seconds or 0)
    except Exception:
        sec = 0.0
    if sec <= 0:
        return True
    log("启动冷却：先等待 %d 秒再访问 58（降低风控风险）" % int(sec))
    end = time.time() + sec
    while time.time() < end:
        if stopped():
            log("冷却期间收到停止指令，已取消本次运行。")
            return False
        time.sleep(1)
    return True


def scan_cities(log, prog, stopped, cfg, store):
    """按钮①：逐城检查第一页，写入城市表（有结果 / 需翻页）。"""
    gc = cfg.get("get_city", {})
    timing = cfg.get("timing", {})
    anti = cfg.get("anti_crawl", {})
    port = int(gc.get("receiver_port", 8766))
    title = str(gc.get("window_title", "WB_GETCITY"))
    threshold = int(gc.get("paging_threshold", 50))
    page_size = int(gc.get("page_size", 60))
    G.RECEIVER_PORT = port
    G.RECEIVER_TITLE = title

    load_min = G.safe_timing(gc, timing, "page_load_min_sec", 4, 3)
    load_max = G.safe_timing(gc, timing, "page_load_max_sec", 7, load_min + 1)
    between_min = G.safe_timing(gc, timing, "between_cities_min_sec", 3, 2)
    between_max = G.safe_timing(gc, timing, "between_cities_max_sec", 6, between_min + 1)
    recv_timeout = max(float(timing.get("receive_timeout_sec", 60)), 15)
    pause_n = max(int(gc.get("long_pause_every_n_cities",
                            anti.get("long_pause_every_n_cities", 15))), 1)
    pause_sec = max(float(gc.get("long_pause_sec",
                                 anti.get("long_pause_sec", 25))), 15)

    city_map = json.load(open(CITY_MAP_PATH, encoding="utf-8"))
    items = list(city_map.items())
    limit = int(gc.get("city_limit", 0) or 0)
    if limit > 0:
        items = items[:limit]

    log("筛选条件：%s" % cfg["filters"]["desc"])
    log("扫描城市：%d｜单线程｜每城一次请求｜失败不重试" % len(items))
    log("翻页阈值：搜索结果 > %d 条｜每页约 %d 条" % (threshold, page_size))
    log("节奏：页面等待 %.0f~%.0f 秒，城间间隔 %.0f~%.0f 秒，每 %d 城长休 %.0f 秒" %
        (load_min, load_max, between_min, between_max, pause_n, pause_sec))
    if not _cooldown(log, stopped, anti.get("startup_cooldown_sec", 0)):
        return {"scanned": 0, "with_results": 0, "paging": 0,
                "zero": 0, "failed": 0, "stopped": True}

    server = G.start_receiver(port)
    our_title = G.init_browser(port, title)
    started = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    stats = {"scanned": 0, "with_results": 0, "paging": 0,
             "zero": 0, "failed": 0, "stopped": False}

    try:
        for idx, (name, info) in enumerate(items, 1):
            if stopped():
                stats["stopped"] = True
                log("收到停止指令，已保存已完成的数据。")
                break
            base_url = info.get("url", "")
            if not base_url:
                stats["failed"] += 1
                _progress(prog, idx, len(items), name, "无URL")
                continue
            target = G.build_filtered_url(base_url, cfg["filters"])
            try:
                result = G.check_one(name, target, cfg, port, our_title,
                                     load_min, load_max, recv_timeout)
            except RuntimeError as e:
                log("[停止] %s" % e)
                stats["stopped"] = True
                break
            our_title = title

            if result is None or result[0] < 0:
                stats["failed"] += 1
                _progress(prog, idx, len(items), name, "失败")
            else:
                n, t, wy = result
                mx = max(int(n), int(t))
                has = 1 if mx > 0 else 0
                need = 1 if mx > threshold else 0
                pages = max(1, (mx + page_size - 1) // page_size)
                store.upsert_city(name, info.get("province", ""), base_url,
                                  has, need, mx, pages)
                stats["scanned"] += 1
                if has:
                    stats["with_results"] += 1
                else:
                    stats["zero"] += 1
                if need:
                    stats["paging"] += 1
                _progress(prog, idx, len(items), name,
                          "total=%d 有结果=%s 需翻页=%s" % (mx, has, need))

            if pause_n > 0 and idx % pause_n == 0:
                log("长休息 %d 秒，降低对方服务器压力" % pause_sec)
                time.sleep(pause_sec)
            else:
                G.rand_sleep(between_min, between_max)
    finally:
        server.shutdown()

    store.add_run("scan", started, stats)
    log("扫描完成：有结果 %d 城，需翻页 %d 城，0 条 %d 城，失败 %d 城" %
        (stats["with_results"], stats["paging"], stats["zero"], stats["failed"]))
    return stats


def _tail_from_record(rec):
    """转成 Excel 的第 3~15 列；跳过没有建造年份的房源。"""
    year = str(rec.get("year") or "").strip()
    if not year.isdigit():
        return None
    price = str(rec.get("price") or "").strip()
    unit = str(rec.get("unit") or "").strip()
    area = str(rec.get("area") or "").strip()
    room = rec.get("room") or ""
    hall = rec.get("hall") or ""
    toilet = rec.get("toilet") or ""
    layout = "%s室%s厅%s卫" % (room, hall, toilet) if room else ""
    url = str(rec.get("url") or "").strip()
    if not url:
        return None
    return [
        rec.get("f") or "",
        price + "万" if price else "",
        unit + "元/㎡" if unit else "",
        area, layout, rec.get("orient") or "", rec.get("floor") or "",
        year,
        rec.get("broker") or "", rec.get("company") or "",
        rec.get("community") or "", rec.get("address") or "", url,
    ]


def _resolve_entries(entries, city_map):
    """把用户输入的城市解析成 [{city,url,province}]：保序、去重、跳过未知。"""
    reverse = {}
    for name, info in city_map.items():
        url = str(info.get("url") or "")
        if not url:
            continue
        host = R.urlparse(url).netloc
        if host:
            reverse.setdefault(host, (name, info.get("province", "")))

    out, seen, unknown = [], set(), []
    for raw in entries:
        e = str(raw or "").strip()
        if not e:
            continue
        if "|" in e:
            label, url = [x.strip() for x in e.split("|", 1)]
        elif e.lower().startswith("http"):
            label, url = "", e
        else:
            info = city_map.get(e)
            if not info or not info.get("url"):
                unknown.append(e)
                continue
            label, url = e, info["url"]

        host = R.urlparse(url).netloc
        if not host:
            unknown.append(e)
            continue
        province = ""
        if not label or label not in city_map:
            # 完整 URL：用子域名反查官方城市名，查不到就退回子域名
            hit = reverse.get(host)
            if hit:
                label = label or hit[0]
                province = hit[1]
            else:
                label = label or host.split(".")[0]
        else:
            province = city_map[label].get("province", "")

        key = host
        if key in seen:
            continue
        seen.add(key)
        out.append({"city": label, "url": "https://%s/ershoufang/" % host,
                    "province": province})
    return out, unknown


def _monitor_loop(log, prog, stopped, cfg, store, cities,
                  out_prefix, kind, export_cities=None):
    """按钮②/③共用的翻页采集循环：每页一次请求、按网址去重、完成后导出。"""
    port = int(cfg.get("receiver_port", 8765))
    pag = cfg.get("pagination", {})
    timing = cfg.get("timing", {})
    paging_on = bool(pag.get("enabled", True))
    max_pages = max(int(pag.get("max_pages_per_city", 10)), 1) if paging_on else 1
    page_min = max(float(pag.get("between_pages_min_sec", 4)), 2.0)
    page_max = max(float(pag.get("between_pages_max_sec", 8)), page_min + 1.0)
    req_pause_n = max(int(pag.get("long_pause_every_requests", 20)), 1)
    req_pause_sec = max(float(pag.get("long_pause_sec", 20)), 10.0)
    # 本页全部是已采集过的房源时也继续翻页；只有整页没有任何房源才停。
    stop_no_new = bool(pag.get("stop_when_no_new", False))
    between_min = max(float(timing.get("between_cities_min_sec", 4)), 2.0)
    between_max = max(float(timing.get("between_cities_max_sec", 8)), between_min + 1.0)

    log("筛选条件：%s" % cfg["filters"]["desc"])
    log("监控城市：%d｜每城最多 %d 页｜页间 %.0f~%.0f 秒" %
        (len(cities), max_pages, page_min, page_max))
    log("反爬：单线程 / 每页一次请求 / 失败不重试 / 遇验证立即停")
    if not _cooldown(log, stopped, cfg.get("anti_crawl", {}).get("startup_cooldown_sec", 0)):
        return {"cities": len(cities), "pages": 0, "new": 0, "duplicate": 0,
                "failed": 0, "output": "", "stopped": True}

    server = R.start_receiver(port)
    our_title = R.init_browser(port)
    started = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    stats = {"cities": len(cities), "pages": 0, "new": 0,
             "duplicate": 0, "failed": 0, "stopped": False, "output": ""}

    try:
        for idx, city in enumerate(cities, 1):
            if stopped():
                stats["stopped"] = True
                log("收到停止指令，已保存数据库，随后导出 Excel。")
                break
            label = city["city"]
            page_url = R.build_filtered_url(city["url"], cfg["filters"])
            page_no = 1
            city_new = 0
            while True:
                if stopped():
                    stats["stopped"] = True
                    break
                payload = R.collect_one(label, page_url, cfg, port, our_title, page_no)
                our_title = "WB_COLLECTOR"
                if payload is None:
                    stats["failed"] += 1
                    log("  %s 第%d页：未取回数据，不重试" % (label, page_no))
                    break
                recs = payload.get("r")
                if recs is None:
                    stats["failed"] += 1
                    log("  %s 第%d页：页面未就绪，未取回数据（不重试）" % (label, page_no))
                    break
                if not isinstance(recs, list):
                    recs = []
                if not recs:
                    log("  %s 第%d页：本页没有房源，翻页结束" % (label, page_no))
                    break

                fresh = 0
                for rec in recs:
                    if not isinstance(rec, dict):
                        continue
                    tail = _tail_from_record(rec)
                    if tail is None:
                        continue
                    if store.add_listing(rec, label, city.get("province", ""), tail):
                        fresh += 1
                stats["new"] += fresh
                stats["duplicate"] += len(recs) - fresh
                city_new += fresh
                stats["pages"] += 1
                if fresh:
                    log("  %s 第%d页：%d 条 / 新增 %d 条" %
                        (label, page_no, len(recs), fresh))
                else:
                    log("  %s 第%d页：%d 条全部已采集过，继续翻页" %
                        (label, page_no, len(recs)))

                nxt = str(payload.get("nx") or "").strip()
                if not nxt:
                    break
                if page_no >= max_pages:
                    log("  [翻页上限] 已达每城 %d 页上限" % max_pages)
                    break
                try:
                    host = R.urlparse(nxt).netloc
                except Exception:
                    host = ""
                if not nxt.startswith("https://") or not (
                        host.endswith("58.com") or host.endswith("anjuke.com")):
                    log("  [停止翻页] 下一页链接异常")
                    break
                if nxt == page_url:
                    log("  [停止翻页] 下一页地址与本页相同")
                    break
                if stop_no_new and fresh == 0:
                    log("  [停止翻页] 本页无新增房源（配置 stop_when_no_new=true）")
                    break
                page_no += 1
                page_url = nxt
                if req_pause_n > 0 and stats["pages"] % req_pause_n == 0:
                    log("  长休息 %d 秒，降低对方服务器压力" % req_pause_sec)
                    time.sleep(req_pause_sec)
                else:
                    time.sleep(__import__("random").uniform(page_min, page_max))

            log("[%d/%d] %s 完成：新增 %d 条" % (idx, len(cities), label, city_new))
            _progress(prog, idx, len(cities), label, "新增 %d 条" % city_new)
            if idx < len(cities):
                time.sleep(__import__("random").uniform(between_min, between_max))
    finally:
        server.shutdown()

    rows = store.rows_for_cities(export_cities) if export_cities else store.all_rows()
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_name = "%s_%s.xlsx" % (out_prefix, stamp)
    out_path = os.path.join(DATA_DIR, out_name)
    R.write_excel(rows, out_path)
    stats["output"] = out_path
    store.add_run(kind, started, stats)
    log("监控完成：%d 页请求 / 新增 %d 条 / 重复 %d 条" %
        (stats["pages"], stats["new"], stats["duplicate"]))
    log("Excel 已生成：%s（%d 行）" % (out_name, len(rows)))
    return stats


def monitor_cities(log, prog, stopped, cfg, store):
    """按钮②：对数据库里「需翻页」的城市采集并去重入库，完成后导出 Excel。"""
    cities = store.monitor_cities()
    if not cities:
        log("数据库里没有「需翻页」城市。请先运行按钮①扫描城市。")
        return {"cities": 0, "new": 0, "duplicate": 0, "output": ""}
    return _monitor_loop(log, prog, stopped, cfg, store, cities,
                         "58同城_监控总房源", "monitor")


def monitor_custom_cities(log, prog, stopped, cfg, store, entries):
    """按钮③：可指定城市（不填就等于按钮②），采集入库并导出 Excel。

    - 未指定城市：直接用数据库里全部「需翻页」城市，导出整库快照（与按钮②完全一致）
    - 指定城市：按用户列表采集，导出只含这些城市的 Excel
    """
    if not entries:
        cities = store.monitor_cities()
        if not cities:
            log("未指定城市，且数据库里没有「需翻页」城市。请先运行按钮①扫描城市，"
                "或在城市列表里直接填写城市名。")
            return {"cities": 0, "new": 0, "duplicate": 0, "output": ""}
        log("未指定城市：使用数据库里全部「需翻页」城市（%d 个），与按钮②相同。" % len(cities))
        return _monitor_loop(log, prog, stopped, cfg, store, cities,
                             "58同城_监控总房源", "monitor")

    city_map = json.load(open(CITY_MAP_PATH, encoding="utf-8"))
    cities, unknown = _resolve_entries(entries, city_map)
    if unknown:
        log("以下城市在映射中找不到，已跳过：%s" % "、".join(unknown))
    if not cities:
        log("没有可用城市。请检查城市名写法，或写成「城市|完整URL」。")
        return {"cities": 0, "new": 0, "duplicate": 0, "output": ""}
    log("指定城市：%s" % "、".join(c["city"] for c in cities))
    return _monitor_loop(log, prog, stopped, cfg, store, cities,
                         "58同城_指定城市监控", "monitor_custom",
                         export_cities=[c["city"] for c in cities])
