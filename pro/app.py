# -*- coding: utf-8 -*-
"""58同城房源监控系统 —— 两个运行按钮 + SQLite 去重 + 每日定时。"""
import copy
import json
import os
import queue
import re
import sys
import threading
import time
import traceback
from datetime import datetime

import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox

BASE = os.path.dirname(os.path.abspath(__file__))
PARENT = os.path.dirname(BASE)
sys.path.insert(0, BASE)
sys.path.insert(0, PARENT)

import engine  # noqa: E402
import dbview  # noqa: E402
from store import Store  # noqa: E402

if getattr(sys, "frozen", False):
    DATA_DIR = os.path.dirname(sys.executable)
    RES_DIR = os.path.join(sys._MEIPASS, "res")
else:
    DATA_DIR = BASE
    RES_DIR = PARENT
APP_CFG_PATH = os.path.join(DATA_DIR, "app_config.json")
BASE_CFG_PATH = os.path.join(RES_DIR, "config.json")

DEFAULT_APP_CFG = {
    "ui_filter": dict(engine.DEFAULT_UI_FILTER),
    "paging_threshold": 50,
    "scan_limit": 0,
    "startup_cooldown_sec": 0,
    "schedule": {
        "scan": {"enabled": False, "time": "09:00"},
        "monitor": {"enabled": False, "time": "10:00"},
    },
    # 错过补跑窗口（分钟）：软件在设定时刻被占用/未启动时，在这个窗口内仍会补跑一次
    "sched_grace_minutes": 120,
    # 每个定时任务最近一次真正执行的日期（YYYYMMDD），持久化避免重启后重复执行
    "sched_last": {},
    # 按钮③「指定城市监控」上次输入与筛选条件
    "custom_job": {"cities_text": "", "ui": dict(engine.DEFAULT_UI_FILTER)},
}


def parse_hm(text):
    """把用户输入的时间规整成 HH:MM；非法返回 None。

    支持 09:00 / 9:00 / 09：00（全角）/ 0900 / 900 这些写法——
    旧版只认严格的 "HH:MM"，写 "9:00" 会永远不触发且没有任何提示。
    """
    t = str(text or "").strip().replace("：", ":").replace("．", ":").replace(".", ":")
    if not t:
        return None
    if ":" in t:
        parts = t.split(":")
        if len(parts) != 2:
            return None
        a, b = parts[0].strip(), parts[1].strip()
    else:
        digits = "".join(ch for ch in t if ch.isdigit())
        if len(digits) == 3:
            digits = "0" + digits
        if len(digits) != 4:
            return None
        a, b = digits[:2], digits[2:]
    if not a.isdigit() or not b.isdigit():
        return None
    h, m = int(a), int(b)
    if 0 <= h <= 23 and 0 <= m <= 59:
        return "%02d:%02d" % (h, m)
    return None


def load_json(path, default):
    if not os.path.exists(path):
        return copy.deepcopy(default)
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            merged = copy.deepcopy(default)
            merged.update(data)
            return merged
    except Exception:
        pass
    return copy.deepcopy(default)


class App:
    def __init__(self, root):
        self.root = root
        self.app_cfg = load_json(APP_CFG_PATH, DEFAULT_APP_CFG)
        self.base_cfg = load_json(BASE_CFG_PATH, {})
        self.store = Store()
        self.q = queue.Queue()
        self.busy = False
        self.stop_flag = threading.Event()
        # 定时任务状态：已执行日期（持久化）、等待中的任务、非法时间告警去重、上次提示时间
        self.sched_last = dict(self.app_cfg.get("sched_last") or {})
        self.sched_pending = set()
        self.sched_warned = {}
        self.sched_notice_ts = {}
        self.scan_btn = None
        self.monitor_btn = None
        self.custom_btn = None

        root.title("58同城房源监控系统 · 商业版")
        root.geometry("1040x915")
        root.minsize(940, 640)

        self._build_ui()
        self._load_ui_from_cfg()
        self._refresh_db_stats()
        self._log("软件已就绪。筛选条件可随时修改，保存后生效。")
        self._log("反爬策略：单线程 / 每城每页仅一次请求 / 随机间隔 / 失败不重试 / 遇验证立即停。")
        root.after(180, self._pump)
        threading.Thread(target=self._scheduler_loop, daemon=True).start()

    # ---------------- UI ----------------
    def _build_ui(self):
        root = self.root
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        # 上半部分放进可滚动画布：高 DPI / 小屏时内容不会被窗口下边缘切掉，
        # 日志固定在底部始终可见。
        body = ttk.Frame(root)
        body.pack(fill="both", expand=True)
        self._canvas = tk.Canvas(body, highlightthickness=0, borderwidth=0)
        vsb = ttk.Scrollbar(body, orient="vertical", command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self._canvas.pack(side="left", fill="both", expand=True)
        host = ttk.Frame(self._canvas)
        self._canvas_win = self._canvas.create_window((0, 0), window=host, anchor="nw")
        host.bind("<Configure>",
                  lambda e: self._canvas.configure(scrollregion=self._canvas.bbox("all")))
        self._canvas.bind("<Configure>",
                          lambda e: self._canvas.itemconfigure(self._canvas_win, width=e.width))
        # 只有鼠标在画布上时接管滚轮，避免影响日志框滚动
        self._canvas.bind("<Enter>", lambda e: self._canvas.bind_all("<MouseWheel>", self._on_wheel))
        self._canvas.bind("<Leave>", lambda e: self._canvas.unbind_all("<MouseWheel>"))

        head = ttk.Frame(host, padding=(12, 8))
        head.pack(fill="x")
        ttk.Label(head, text="58同城房源监控系统",
                  font=("Microsoft YaHei", 16, "bold")).pack(anchor="w")
        ttk.Label(head, text="内置 SQLite 去重数据库 · 双按钮运行 · 每日定时 · 严格反爬",
                  foreground="#666666").pack(anchor="w", pady=(2, 0))

        # 筛选条件
        f = ttk.LabelFrame(host, text="筛选条件（与网站设置一致）", padding=10)
        f.pack(fill="x", padx=12, pady=6)

        row1 = ttk.Frame(f); row1.pack(fill="x", pady=3)
        ttk.Label(row1, text="总价：", width=8).pack(side="left")
        self.price_var = tk.StringVar()
        self.price_cb = ttk.Combobox(row1, textvariable=self.price_var, width=13,
                                     values=list(engine.PRICE_OPTIONS.keys()), state="readonly")
        self.price_cb.pack(side="left", padx=(0, 10))
        ttk.Label(row1, text="自定义区间：").pack(side="left")
        self.price_min = ttk.Entry(row1, width=6)
        self.price_max = ttk.Entry(row1, width=6)
        self.price_min.pack(side="left"); ttk.Label(row1, text=" ~ ").pack(side="left")
        self.price_max.pack(side="left"); ttk.Label(row1, text="万").pack(side="left", padx=(0, 14))

        ttk.Label(row1, text="翻页阈值 > ").pack(side="left")
        self.threshold_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.threshold_var, width=6).pack(side="left")
        ttk.Label(row1, text=" 条").pack(side="left")
        ttk.Button(row1, text="保存筛选设置", command=self._save_settings).pack(side="left", padx=12)

        row2 = ttk.Frame(f); row2.pack(fill="x", pady=3)
        for label, attr, values, width in [
            ("装修类型：", "decor_var", list(engine.DECOR_OPTIONS.keys()), 13),
            ("物业类型：", "property_var", list(engine.PROPERTY_OPTIONS.keys()), 13),
            ("排序方式：", "sort_var", list(engine.SORT_OPTIONS.keys()), 13),
        ]:
            ttk.Label(row2, text=label).pack(side="left")
            var = tk.StringVar()
            setattr(self, attr, var)
            ttk.Combobox(row2, textvariable=var, width=width,
                         values=values, state="readonly").pack(side="left", padx=(0, 12))

        row3 = ttk.Frame(f); row3.pack(fill="x", pady=3)
        self.custom_path_var = tk.BooleanVar()
        ttk.Checkbutton(row3, text="高级：直接填写筛选路径代码（覆盖上面的选择）",
                        variable=self.custom_path_var).pack(side="left")
        self.custom_path = ttk.Entry(row3, width=22)
        self.custom_path.pack(side="left", padx=(8, 0))
        ttk.Label(row3, text="例如 j4z1ra2，留空表示不限",
                  foreground="#888888").pack(side="left", padx=8)

        row5 = ttk.Frame(f); row5.pack(fill="x", pady=3)
        ttk.Label(row5, text="本次最多扫描城市数：").pack(side="left")
        self.scan_limit_var = tk.StringVar()
        ttk.Entry(row5, textvariable=self.scan_limit_var, width=6).pack(side="left")
        ttk.Label(row5, text="（0=全部）",
                  foreground="#888888").pack(side="left")
        ttk.Label(row5, text="   启动前冷却(秒)：").pack(side="left")
        self.cooldown_var = tk.StringVar()
        ttk.Entry(row5, textvariable=self.cooldown_var, width=6).pack(side="left")
        ttk.Label(row5, text="（建议 300 以上）",
                  foreground="#888888").pack(side="left")
        self.filter_desc = ttk.Label(row5, text="", foreground="#0a6b3d")
        self.filter_desc.pack(side="left", padx=8)

        # 两个运行按钮
        runf = ttk.LabelFrame(host, text="运行", padding=10)
        runf.pack(fill="x", padx=12, pady=6)
        self.scan_btn = ttk.Button(runf, text="① 扫描城市（生成有结果 / 需翻页列表）",
                                   command=self._toggle_scan)
        self.scan_btn.pack(fill="x", pady=4)
        self.monitor_btn = ttk.Button(runf, text="② 监控房源（翻页采集 · 去重入库 · 导出 Excel）",
                                      command=self._toggle_monitor)
        self.monitor_btn.pack(fill="x", pady=4)

        # ---- 按钮③：指定城市监控（自定义城市 + 自定义筛选） ----
        cf = ttk.LabelFrame(runf, text="③ 指定城市监控（自定义城市 + 自定义筛选）", padding=10)
        cf.pack(fill="x", pady=(8, 4))

        hdr = ttk.Frame(cf); hdr.pack(fill="x")
        ttk.Label(hdr, text="城市列表（每行一个，或用逗号 / 顿号 / 空格分隔；留空 = 数据库里全部「需翻页」城市）",
                  foreground="#555555").pack(side="left")

        self.custom_cities = tk.Text(cf, height=2, wrap="word", font=("Consolas", 9))
        self.custom_cities.pack(fill="x", pady=(2, 2))

        cf2 = ttk.Frame(cf); cf2.pack(fill="x", pady=(6, 0))
        ttk.Label(cf2, text="总价：").pack(side="left")
        self.c3_price = tk.StringVar()
        ttk.Combobox(cf2, textvariable=self.c3_price, width=10, state="readonly",
                     values=list(engine.PRICE_OPTIONS.keys())).pack(side="left", padx=(0, 6))
        ttk.Label(cf2, text="自定义区间：").pack(side="left")
        self.c3_min = ttk.Entry(cf2, width=6); self.c3_min.pack(side="left")
        ttk.Label(cf2, text="~").pack(side="left")
        self.c3_max = ttk.Entry(cf2, width=6); self.c3_max.pack(side="left")
        ttk.Label(cf2, text="万").pack(side="left", padx=(0, 10))

        for label, attr, values in [
            ("装修：", "c3_decor", list(engine.DECOR_OPTIONS.keys())),
            ("物业：", "c3_property", list(engine.PROPERTY_OPTIONS.keys())),
            ("排序：", "c3_sort", list(engine.SORT_OPTIONS.keys())),
        ]:
            ttk.Label(cf2, text=label).pack(side="left")
            var = tk.StringVar()
            setattr(self, attr, var)
            ttk.Combobox(cf2, textvariable=var, width=10, state="readonly",
                         values=values).pack(side="left", padx=(0, 10))

        self.custom_btn = ttk.Button(runf, text="③ 监控指定城市（翻页采集 · 去重入库 · 导出 Excel）",
                                     command=self._toggle_custom)
        self.custom_btn.pack(fill="x", pady=(2, 4))

        self.progress = ttk.Progressbar(runf, mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(8, 2))
        self.status_var = tk.StringVar(value="空闲")
        ttk.Label(runf, textvariable=self.status_var).pack(anchor="w")

        # 数据库概览 + 定时
        side = ttk.Frame(host)
        side.pack(fill="x", padx=12, pady=6)
        dbf = ttk.LabelFrame(side, text="数据库概览", padding=10)
        dbf.pack(side="left", fill="both", expand=True, padx=(0, 6))
        self.db_var = tk.StringVar(value="")
        ttk.Label(dbf, textvariable=self.db_var, justify="left",
                  font=("Consolas", 10)).pack(anchor="w")
        self.view_db_btn = ttk.Button(dbf, text="查看数据库（只读）",
                                      command=self._open_db_viewer)
        self.view_db_btn.pack(anchor="w", pady=(6, 0))

        sf = ttk.LabelFrame(side, text="每日定时任务（软件需保持运行）", padding=10)
        sf.pack(side="left", fill="both", expand=True, padx=(6, 0))
        self.scan_sched_var = tk.BooleanVar()
        self.monitor_sched_var = tk.BooleanVar()
        self.scan_time = tk.StringVar()
        self.monitor_time = tk.StringVar()
        r1 = ttk.Frame(sf); r1.pack(fill="x", pady=2)
        ttk.Checkbutton(r1, text="每天扫描城市", variable=self.scan_sched_var,
                        command=self._on_sched_change).pack(side="left")
        self.scan_time_entry = ttk.Entry(r1, textvariable=self.scan_time, width=8)
        self.scan_time_entry.pack(side="left", padx=8)
        r2 = ttk.Frame(sf); r2.pack(fill="x", pady=2)
        ttk.Checkbutton(r2, text="每天监控房源", variable=self.monitor_sched_var,
                        command=self._on_sched_change).pack(side="left")
        self.monitor_time_entry = ttk.Entry(r2, textvariable=self.monitor_time, width=8)
        self.monitor_time_entry.pack(side="left", padx=8)
        for entry in (self.scan_time_entry, self.monitor_time_entry):
            entry.bind("<FocusOut>", lambda e: self._on_sched_change())
            entry.bind("<Return>", lambda e: self._on_sched_change())
        ttk.Label(sf, text="24小时制，如 09:30；勾选/改时间后立即生效",
                  foreground="#888888").pack(anchor="w", pady=(4, 0))

        # 日志
        logf = ttk.LabelFrame(root, text="运行日志", padding=6)
        logf.pack(fill="x", expand=False, padx=12, pady=(4, 10))
        self.logbox = scrolledtext.ScrolledText(logf, height=7, wrap="word",
                                                font=("Consolas", 9))
        self.logbox.pack(fill="both", expand=True)
        self.logbox.configure(state="disabled")

    def _load_ui_from_cfg(self):
        ui = self.app_cfg.get("ui_filter", {})
        self.price_var.set(ui.get("price", "8万以下"))
        self.price_min.delete(0, "end"); self.price_min.insert(0, ui.get("price_min", ""))
        self.price_max.delete(0, "end"); self.price_max.insert(0, ui.get("price_max", ""))
        self.decor_var.set(ui.get("decor", "精装修"))
        self.property_var.set(ui.get("property", "普通住宅"))
        self.sort_var.set(ui.get("sort", "面积降序"))
        self.custom_path_var.set(bool(ui.get("use_custom_path", False)))
        self.custom_path.delete(0, "end")
        self.custom_path.insert(0, ui.get("custom_path", ""))
        self.threshold_var.set(str(self.app_cfg.get("paging_threshold", 50)))
        self.scan_limit_var.set(str(self.app_cfg.get("scan_limit", 0)))
        self.cooldown_var.set(str(self.app_cfg.get("startup_cooldown_sec", 0)))
        sched = self.app_cfg.get("schedule", {})
        self.scan_sched_var.set(bool(sched.get("scan", {}).get("enabled", False)))
        self.scan_time.set(sched.get("scan", {}).get("time", "09:00"))
        self.monitor_sched_var.set(bool(sched.get("monitor", {}).get("enabled", False)))
        self.monitor_time.set(sched.get("monitor", {}).get("time", "10:00"))
        # 按钮③上次的城市与筛选
        cj = self.app_cfg.get("custom_job", {}) or {}
        cj_ui = cj.get("ui", {}) or {}
        self.custom_cities.delete("1.0", "end")
        self.custom_cities.insert("1.0", str(cj.get("cities_text") or ""))
        self.c3_price.set(cj_ui.get("price", "8万以下"))
        self.c3_min.delete(0, "end"); self.c3_min.insert(0, cj_ui.get("price_min", ""))
        self.c3_max.delete(0, "end"); self.c3_max.insert(0, cj_ui.get("price_max", ""))
        self.c3_decor.set(cj_ui.get("decor", "精装修"))
        self.c3_property.set(cj_ui.get("property", "普通住宅"))
        self.c3_sort.set(cj_ui.get("sort", "面积降序"))
        self._update_filter_desc()

    def _collect_ui(self):
        ui = {
            "price": self.price_var.get(),
            "price_min": self.price_min.get().strip(),
            "price_max": self.price_max.get().strip(),
            "decor": self.decor_var.get(),
            "property": self.property_var.get(),
            "sort": self.sort_var.get(),
            "use_custom_path": bool(self.custom_path_var.get()),
            "custom_path": self.custom_path.get().strip(),
        }
        try:
            threshold = max(1, int(self.threshold_var.get().strip()))
        except Exception:
            threshold = 50
        return ui, threshold

    def _update_filter_desc(self):
        ui, threshold = self._collect_ui()
        self.filter_desc.config(text=engine.build_filter(ui)["desc"] +
                                "｜翻页阈值 >%d" % threshold)

    def _save_settings(self):
        ui, threshold = self._collect_ui()
        try:
            scan_limit = max(0, int(str(self.scan_limit_var.get()).strip() or 0))
        except Exception:
            scan_limit = 0
        try:
            cooldown = max(0, int(str(self.cooldown_var.get()).strip() or 0))
        except Exception:
            cooldown = 0
        # 定时时间：保存前就校验并规整，避免「9:00」这类写法默默不触发
        sched = {}
        for kind, var, tvar, label in (
            ("scan", self.scan_sched_var, self.scan_time, "扫描城市"),
            ("monitor", self.monitor_sched_var, self.monitor_time, "监控房源"),
        ):
            raw = str(tvar.get()).strip()
            norm = parse_hm(raw)
            if var.get() and not norm:
                messagebox.showwarning(
                    "时间格式不对",
                    "「%s」的定时时间「%s」无法识别。\n请填 24 小时制，例如 09:30。" % (label, raw))
                return
            if norm:
                tvar.set(norm)
            sched[kind] = {"enabled": bool(var.get()), "time": norm or raw}
        old_sched = self.app_cfg.get("schedule", {}) or {}
        for kind in ("scan", "monitor"):
            if str((old_sched.get(kind) or {}).get("time") or "") != sched[kind]["time"]:
                self.sched_last.pop(kind, None)
        self.app_cfg["ui_filter"] = ui
        self.app_cfg["paging_threshold"] = threshold
        self.app_cfg["scan_limit"] = scan_limit
        self.app_cfg["startup_cooldown_sec"] = cooldown
        self.app_cfg["schedule"] = sched
        self.app_cfg["sched_last"] = dict(self.sched_last)
        # 按钮③的城市与筛选一并记住，下次打开还在
        self.app_cfg["custom_job"] = {
            "cities_text": self.custom_cities.get("1.0", "end").strip(),
            "ui": self._collect_custom_ui(),
        }
        with open(APP_CFG_PATH, "w", encoding="utf-8") as f:
            json.dump(self.app_cfg, f, ensure_ascii=False, indent=2)
        self._update_filter_desc()
        self._log("设置已保存：%s｜本次上限 %d 城｜冷却 %d 秒" %
                  (engine.build_filter(ui)["desc"], scan_limit, cooldown))
        self._log("定时任务：扫描 %s（%s）｜监控 %s（%s）｜错过 %d 分钟内会补跑" % (
            "开" if sched["scan"]["enabled"] else "关", sched["scan"]["time"],
            "开" if sched["monitor"]["enabled"] else "关", sched["monitor"]["time"],
            int(self.app_cfg.get("sched_grace_minutes", 120))))
        messagebox.showinfo("已保存", "筛选条件、翻页阈值、扫描上限、冷却和定时任务已保存。")

    def _runtime_cfg(self, ui=None):
        if ui is None:
            ui, threshold = self._collect_ui()
        else:
            _, threshold = self._collect_ui()
        cfg = copy.deepcopy(self.base_cfg) if self.base_cfg else {
            "filters": {}, "timing": {}, "get_city": {}, "pagination": {},
            "anti_crawl": {}, "receiver_port": 8765,
        }
        cfg = engine.build_runtime_cfg(cfg, ui)
        cfg.setdefault("get_city", {})["paging_threshold"] = threshold
        try:
            cfg["get_city"]["city_limit"] = max(0, int(self.app_cfg.get("scan_limit", 0)))
        except Exception:
            cfg["get_city"]["city_limit"] = 0
        try:
            cfg.setdefault("anti_crawl", {})["startup_cooldown_sec"] = max(
                0, int(self.app_cfg.get("startup_cooldown_sec", 0)))
        except Exception:
            pass
        return cfg

    # ---------------- 日志与消息 ----------------
    def _log(self, text):
        stamp = datetime.now().strftime("%H:%M:%S")
        self.q.put(("log", "[%s] %s" % (stamp, text)))

    def _pump(self):
        try:
            while True:
                msg = self.q.get_nowait()
                kind = msg[0]
                if kind == "log":
                    self.logbox.configure(state="normal")
                    self.logbox.insert("end", msg[1] + "\n")
                    self.logbox.see("end")
                    self.logbox.configure(state="disabled")
                elif kind == "progress":
                    _, idx, total, name, extra = msg
                    pct = int(idx * 100 / max(total, 1))
                    self.progress["value"] = pct
                    self.status_var.set("进度 %d/%d · %s %s" % (idx, total, name, extra))
                elif kind == "dbstats":
                    self._refresh_db_stats()
                elif kind == "done":
                    self._job_done(msg[1], msg[2])
                elif kind == "autostart":
                    _, kind_name, today, hhmm = msg
                    self.sched_pending.discard(kind_name)
                    if self.busy:
                        continue
                    self.sched_last[kind_name] = today
                    self._save_sched_state()
                    label = "扫描城市" if kind_name == "scan" else "监控房源"
                    self._log("定时触发：%s（设定 %s）开始执行。" % (label, hhmm))
                    if kind_name == "scan":
                        try:
                            limit = int(self.app_cfg.get("scan_limit", 0) or 0)
                        except Exception:
                            limit = 0
                        if limit == 0:
                            self._log("注意：定时扫描为全量城市（约 4 小时），如需减负请把「本次最多扫描城市数」设为具体值。")
                        self._start_job("scan")
                    else:
                        self._start_job("monitor")
        except queue.Empty:
            pass
        self.root.after(180, self._pump)

    def _on_wheel(self, event):
        try:
            self._canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        except Exception:
            pass

    def _refresh_db_stats(self):
        c = self.store.city_stats()
        l = self.store.listing_stats()
        self.db_var.set(
            "总城市 %d｜有结果 %d｜需翻页 %d\n房源总数 %d｜最近入库 %s" %
            (c["total"], c["with_results"], c["paging"], l["total"],
             l["last_seen"] or "—")
        )

    def _open_db_viewer(self):
        """打开只读数据库查看器；已开着就前置并刷新，不重复开窗。"""
        win = getattr(self, "db_viewer", None)
        try:
            if win is not None and win.winfo_exists():
                win.deiconify()
                win.lift()
                win.focus_force()
                win._refresh_all()
                return
        except Exception:
            self.db_viewer = None
        try:
            self.db_viewer = dbview.DbViewer(self.root, self.store.path, self._log)
            self._log("已打开数据库查看器（只读）：%s" % self.store.path)
        except Exception as e:
            self._log("打开数据库查看器失败：%s" % e)
            messagebox.showerror("打开失败", "无法打开数据库查看器：\n%s" % e)

    # ---------------- 运行控制 ----------------
    def _custom_city_entries(self):
        """把城市文本框拆成列表；支持逗号 / 顿号 / 分号 / 空格 / 换行分隔。"""
        text = self.custom_cities.get("1.0", "end") if self.custom_cities else ""
        parts = re.split(r"[,，;；、\s]+", str(text))
        return [p.strip() for p in parts if p.strip()]

    def _collect_custom_ui(self):
        return {
            "price": self.c3_price.get(),
            "price_min": self.c3_min.get().strip(),
            "price_max": self.c3_max.get().strip(),
            "decor": self.c3_decor.get(),
            "property": self.c3_property.get(),
            "sort": self.c3_sort.get(),
            "use_custom_path": False,
            "custom_path": "",
        }

    def _toggle_scan(self):
        if self.busy:
            self.stop_flag.set()
            self._log("已请求停止（当前页/城完成后生效）。")
            return
        self._start_job("scan")

    def _toggle_monitor(self):
        if self.busy:
            self.stop_flag.set()
            self._log("已请求停止（当前页/城完成后生效）。")
            return
        self._start_job("monitor")

    def _toggle_custom(self):
        if self.busy:
            self.stop_flag.set()
            self._log("已请求停止（当前页/城完成后生效）。")
            return
        self._start_job("custom")

    def _start_job(self, kind):
        if self.busy:
            return
        entries = []
        if kind == "custom":
            entries = self._custom_city_entries()
            if entries:
                self._log("按钮③：指定城市 %d 个｜%s" % (len(entries), "、".join(entries[:10]) +
                                                          ("…" if len(entries) > 10 else "")))
            else:
                self._log("按钮③：未指定城市，按数据库里全部「需翻页」城市执行（与按钮②一致）。")
            cfg = self._runtime_cfg(self._collect_custom_ui())
        else:
            cfg = self._runtime_cfg()

        self.busy = True
        self.stop_flag.clear()
        self.progress["value"] = 0
        if kind == "scan":
            self.scan_btn.config(text="停止扫描")
            self.monitor_btn.config(state="disabled")
            self.custom_btn.config(state="disabled")
        elif kind == "monitor":
            self.monitor_btn.config(text="停止监控")
            self.scan_btn.config(state="disabled")
            self.custom_btn.config(state="disabled")
        else:
            self.custom_btn.config(text="停止指定城市监控")
            self.scan_btn.config(state="disabled")
            self.monitor_btn.config(state="disabled")
        t = threading.Thread(target=self._run_job, args=(kind, cfg, entries), daemon=True)
        t.start()

    def _run_job(self, kind, cfg, entries=None):
        try:
            if kind == "scan":
                stats = engine.scan_cities(
                    self._log,
                    lambda i, n, name, extra: self.q.put(("progress", i, n, name, extra)),
                    self.stop_flag.is_set, cfg, self.store,
                )
            elif kind == "custom":
                stats = engine.monitor_custom_cities(
                    self._log,
                    lambda i, n, name, extra: self.q.put(("progress", i, n, name, extra)),
                    self.stop_flag.is_set, cfg, self.store, entries or [],
                )
            else:
                stats = engine.monitor_cities(
                    self._log,
                    lambda i, n, name, extra: self.q.put(("progress", i, n, name, extra)),
                    self.stop_flag.is_set, cfg, self.store,
                )
            self.q.put(("done", kind, stats))
        except Exception as e:
            self._log("运行异常：%s" % e)
            self._log(traceback.format_exc()[-600:])
            self.q.put(("done", kind, {"error": str(e)}))

    def _job_done(self, kind, stats):
        self.busy = False
        self.scan_btn.config(state="normal", text="① 扫描城市（生成有结果 / 需翻页列表）")
        self.monitor_btn.config(state="normal", text="② 监控房源（翻页采集 · 去重入库 · 导出 Excel）")
        self.custom_btn.config(state="normal", text="③ 监控指定城市（翻页采集 · 去重入库 · 导出 Excel）")
        self.status_var.set("空闲")
        self._refresh_db_stats()
        if stats.get("error"):
            self._log("任务失败：%s" % stats["error"])

    # ---------------- 定时 ----------------
    def _on_sched_change(self):
        """勾选框 / 时间一改就立即写入配置并生效，不用再点「保存筛选设置」。"""
        now = datetime.now()
        today = now.strftime("%Y%m%d")
        try:
            grace = max(0, int(self.app_cfg.get("sched_grace_minutes", 120)))
        except Exception:
            grace = 120
        old = self.app_cfg.get("schedule", {}) or {}
        sched, notes = {}, []
        for kind, var, tvar, label, default in (
            ("scan", self.scan_sched_var, self.scan_time, "扫描城市", "09:00"),
            ("monitor", self.monitor_sched_var, self.monitor_time, "监控房源", "10:00"),
        ):
            enabled = bool(var.get())
            raw = str(tvar.get()).strip()
            norm = parse_hm(raw)
            if not norm:
                if enabled:
                    fallback = parse_hm((old.get(kind) or {}).get("time")) or default
                    tvar.set(fallback)
                    norm = fallback
                    notes.append("%s 时间「%s」无法识别，已回退为 %s" % (label, raw, fallback))
                else:
                    norm = raw or default
            else:
                tvar.set(norm)
            # 改了时间就当作新计划：清掉「今天已跑过」标记，否则新时间今天不会响
            if norm != str((old.get(kind) or {}).get("time") or ""):
                self.sched_last.pop(kind, None)
            sched[kind] = {"enabled": enabled, "time": norm}

            if not enabled:
                notes.append("%s 已关闭" % label)
                continue
            h, m = [int(x) for x in norm.split(":")]
            due = now.replace(hour=h, minute=m, second=0, microsecond=0)
            if self.sched_last.get(kind) == today:
                notes.append("%s 今天已执行过，下次 %s" % (label, norm))
            elif due <= now and (now - due).total_seconds() / 60.0 <= grace:
                notes.append("%s 已到点，20 秒内会补跑一次" % label)
            elif due <= now:
                notes.append("%s 今天 %s 已过，明天 %s 执行" % (label, norm, norm))
            else:
                notes.append("%s 今天 %s 执行" % (label, norm))

        self.app_cfg["schedule"] = sched
        self._save_sched_state()
        self._log("定时任务已更新（立即生效）：" + "｜".join(notes))

    def _save_sched_state(self):
        """把「今天已执行」写进配置，重启软件不会重复跑同一个定时。"""
        try:
            self.app_cfg["sched_last"] = dict(self.sched_last)
            with open(APP_CFG_PATH, "w", encoding="utf-8") as f:
                json.dump(self.app_cfg, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _sched_note(self, kind, key, text, every=60):
        """同一类提示最多每分钟说一次，避免日志刷屏。"""
        now = time.time()
        if now - self.sched_notice_ts.get((kind, key), 0) < every:
            return
        self.sched_notice_ts[(kind, key)] = now
        self._log(text)

    def _scheduler_loop(self):
        while True:
            try:
                self._sched_tick()
            except Exception:
                pass
            time.sleep(20)

    def _sched_tick(self):
        """检查一次定时任务（独立成方法，便于离线验证逻辑）。"""
        now = datetime.now()
        today = now.strftime("%Y%m%d")
        sched = self.app_cfg.get("schedule", {})
        try:
            grace = max(0, int(self.app_cfg.get("sched_grace_minutes", 120)))
        except Exception:
            grace = 120

        for kind in ("scan", "monitor"):
            item = sched.get(kind, {}) or {}
            if not item.get("enabled"):
                continue
            label = "扫描城市" if kind == "scan" else "监控房源"
            raw = str(item.get("time", "")).strip()
            hhmm = parse_hm(raw)
            if not hhmm:
                if self.sched_warned.get(kind) != raw:
                    self.sched_warned[kind] = raw
                    self._log("定时设置无效：%s 的时间「%s」无法识别（示例 09:30 / 9:00 / 0900），已跳过。"
                              % (label, raw))
                continue
            if self.sched_last.get(kind) == today:
                continue          # 今天已经跑过（含重启前跑过的）
            if kind in self.sched_pending:
                continue          # 已经排进队列，等界面线程接手

            h, m = [int(x) for x in hhmm.split(":")]
            due = now.replace(hour=h, minute=m, second=0, microsecond=0)
            late = (now - due).total_seconds() / 60.0
            if late < 0:
                continue          # 还没到点
            if late > grace:
                self.sched_last[kind] = today
                self._save_sched_state()
                self._log("定时 %s（%s）已错过 %.0f 分钟，超出补跑窗口 %d 分钟，今天不再执行。"
                          % (label, hhmm, late, grace))
                continue
            if self.busy:
                self._sched_note(kind, "busy",
                                 "定时 %s（%s）已到点，但当前有任务在跑；结束后在 %d 分钟窗口内自动补跑。"
                                 % (label, hhmm, grace))
                continue
            self.sched_pending.add(kind)
            self.q.put(("autostart", kind, today, hhmm))


def main():
    # 打包成无控制台 exe 时 sys.stdout / sys.stderr 为 None，
    # 任何 print 都会抛 AttributeError 直接把界面线程打挂，这里兜住。
    if sys.stdout is None:
        try:
            sys.stdout = open(os.devnull, "w", encoding="utf-8")
        except Exception:
            pass
    if sys.stderr is None:
        try:
            sys.stderr = open(os.path.join(DATA_DIR, "runtime.log"), "a", encoding="utf-8")
        except Exception:
            try:
                sys.stderr = open(os.devnull, "w", encoding="utf-8")
            except Exception:
                pass
    try:
        root = tk.Tk()
        App(root)
        root.mainloop()
    except Exception:
        with open(os.path.join(DATA_DIR, "error.log"), "w", encoding="utf-8") as f:
            f.write(traceback.format_exc())
        raise
    finally:
        try:
            engine.close_clients()
        except Exception:
            pass


if __name__ == "__main__":
    main()
