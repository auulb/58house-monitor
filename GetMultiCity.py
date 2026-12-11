# -*- coding: utf-8 -*-
"""
GetMultiCity.py —— 功能 2.5：生成「多结果城市地图」ConfigMultiPageCity.json

用途：把 ConfigRightCity.json 里搜索结果 > 50 条的城市筛出来，
      作为 run.py 翻页采集（功能 3）的城市地图。

筛选条件与 run.py / GetCity.py 完全一致：
    总价 8 万以下 / 精装修 / 普通住宅 / 面积降序 / 第一页

两种数据源（由 config.json 的 get_multi_city.source 决定）：
    1) right_city（默认，推荐）：直接读 ConfigRightCity.json，零网络请求；
    2) city_map：重新扫描 city_map.json，每城仅一次请求，复用 GetCity 的
       桌面回传通道与反爬规则（独立端口 8767 / 窗口标题 WB_MULTICITY）。

输出 ConfigMultiPageCity.json：
    cities    : 城市名数组
    city_map  : 城市 -> {url, province}，可直接给 run.py 使用
    details   : 每城的 count / total / with_year / estimated_pages
    stats     : 统计信息

零 AI 调用，纯本地脚本。
"""
import json
import os
import sys
import time
from datetime import datetime

BASE = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE, "config.json")
RIGHT_PATH = os.path.join(BASE, "ConfigRightCity.json")
CITY_MAP_PATH = os.path.join(BASE, "city_map.json")

sys.path.insert(0, BASE)
import GetCity as G  # noqa: E402  复用桌面控制、回传与反爬机制


def load_json(path, default=None):
    if not os.path.exists(path):
        return default
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print("读取失败 %s：%s" % (os.path.basename(path), e))
        return default


def keep_item(city, url, province, count, total, with_year, threshold, page_size):
    try:
        count = int(count or 0)
    except Exception:
        count = 0
    try:
        total = int(total or 0)
    except Exception:
        total = 0
    try:
        with_year = int(with_year or 0)
    except Exception:
        with_year = 0
    # 用户口径：搜索结果大于 50 条。取 total 与首页条数的较大值判断，
    # 避免个别城市 total 字段缺失时漏掉。
    if max(count, total) <= threshold:
        return None
    return {
        "city": city,
        "url": url,
        "province": province or "",
        "count": count,
        "total": total,
        "with_year": with_year,
        "estimated_pages": max(1, (total + page_size - 1) // page_size),
    }


def from_right_city(threshold, page_size):
    """零请求：从已有 ConfigRightCity.json 筛选。"""
    right = load_json(RIGHT_PATH, {})
    details = right.get("details") or []
    if not details:
        print("提示：ConfigRightCity.json 里没有 details，请先运行 GetCity.py，")
        print("      或把 get_multi_city.source 改为 city_map 重新扫描。")
    kept, dropped = [], []
    for x in details:
        item = keep_item(
            x.get("city", ""), x.get("url", ""), x.get("province", ""),
            x.get("count", 0), x.get("total", 0), x.get("with_year", 0),
            threshold, page_size,
        )
        if item:
            kept.append(item)
        else:
            dropped.append(x.get("city", ""))
    return kept, dropped, os.path.basename(RIGHT_PATH)


def from_city_map(cfg, threshold, page_size, limit):
    """重新扫描 city_map.json；复用 GetCity 的单线程回传通道，不重试。"""
    gc = cfg.get("get_multi_city", {})
    timing = cfg.get("timing", {})
    port = int(gc.get("receiver_port", 8767))
    title = str(gc.get("window_title", "WB_MULTICITY"))
    G.RECEIVER_PORT = port
    G.RECEIVER_TITLE = title

    load_min = G.safe_timing(gc, timing, "page_load_min_sec", 4, 3)
    load_max = G.safe_timing(gc, timing, "page_load_max_sec", 7, load_min + 1)
    between_min = G.safe_timing(gc, timing, "between_cities_min_sec", 3, 2)
    between_max = G.safe_timing(gc, timing, "between_cities_max_sec", 6, between_min + 1)
    recv_timeout = max(float(timing.get("receive_timeout_sec", 30)), 15)

    city_map = load_json(CITY_MAP_PATH, {}) or {}
    items = list(city_map.items())
    if limit > 0:
        items = items[:limit]
    print("重新扫描城市：%d｜单线程｜每城一次请求｜失败不重试" % len(items))

    try:
        server = G.start_receiver(port)
    except OSError:
        print("端口 %d 已被占用。请修改 config.json 里 get_multi_city.receiver_port。" % port)
        sys.exit(1)

    our_title = G.init_browser(port, title)
    filters = cfg.get("filters", {})
    kept, dropped = [], []
    status = "complete"
    try:
        for idx, (name, info) in enumerate(items, 1):
            base_url = info.get("url", "")
            if not base_url:
                dropped.append(name)
                continue
            target = G.build_filtered_url(base_url, filters)
            print("[%d/%d] %s" % (idx, len(items), name))
            try:
                result = G.check_one(name, target, cfg, port, our_title,
                                     load_min, load_max, recv_timeout)
            except RuntimeError as e:
                print("  [停止] %s" % e)
                status = "stopped_by_captcha"
                break
            our_title = title

            if result is None or result[0] < 0:
                dropped.append(name)
                print("  失败：未取回数据，不重试")
                continue
            n, t, wy = result
            item = keep_item(name, base_url, info.get("province", ""),
                             n, t, wy, threshold, page_size)
            if item:
                kept.append(item)
                print("  保留：total=%d / 首页=%d / 约 %d 页" %
                      (item["total"], item["count"], item["estimated_pages"]))
            else:
                dropped.append(name)
                print("  剔除：total=%d" % t)
            G.rand_sleep(between_min, between_max)
    finally:
        server.shutdown()
    return kept, dropped, "city_map.json", status


def main():
    cfg = load_json(CONFIG_PATH, {}) or {}
    gc = cfg.get("get_multi_city", {})
    threshold = int(gc.get("threshold", 50))
    page_size = int(gc.get("page_size", 60))
    limit = int(gc.get("city_limit", 0) or 0)
    source = str(gc.get("source", "right_city")).lower()
    out_name = str(gc.get("output", "ConfigMultiPageCity.json"))
    out_path = os.path.join(BASE, out_name)

    print("=" * 56)
    print("GetMultiCity：筛选搜索结果 > %d 条的城市（为翻页准备）" % threshold)
    print("筛选条件：总价8万以下 / 精装修 / 普通住宅 / 面积降序 / 第一页")
    print("=" * 56)

    if source == "city_map" or gc.get("rescan"):
        kept, dropped, src_desc, status = from_city_map(cfg, threshold, page_size, limit)
    else:
        kept, dropped, src_desc = from_right_city(threshold, page_size)
        status = "complete"

    payload = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "date": datetime.now().strftime("%Y%m%d"),
        "status": status,
        "source": src_desc,
        "threshold": threshold,
        "page_size": page_size,
        "filter": {
            "path": cfg.get("filters", {}).get("path", "j4z1ra2"),
            "price_query": cfg.get("filters", {}).get(
                "price_query", "prices=0_8&isPricesCustom=1"),
            "desc": "总价8万以下 / 精装修 / 普通住宅 / 面积降序 / 第一页",
        },
        "stats": {
            "kept": len(kept),
            "dropped": len(dropped),
            "total_listings": sum(x["total"] for x in kept),
            "estimated_pages": sum(x["estimated_pages"] for x in kept),
        },
        "cities": [x["city"] for x in kept],
        "city_map": {
            x["city"]: {"url": x["url"], "province": x["province"]} for x in kept
        },
        "details": kept,
        "dropped_cities": dropped,
    }
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    print("\n完成汇总")
    print("  数据源：%s" % src_desc)
    print("  阈值：搜索结果 > %d 条" % threshold)
    print("  保留城市：%d" % len(kept))
    print("  剔除城市：%d" % len(dropped))
    print("  预计总页数：%d" % payload["stats"]["estimated_pages"])
    print("  输出文件：%s" % out_path)
    print("  run.py 用法：把 config.json 的 use_multi_city 改为 true，")
    print("               即按这些城市执行翻页采集。")


if __name__ == "__main__":
    main()
