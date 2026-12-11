# -*- coding: utf-8 -*-
"""只读数据库查看器：城市 / 房源 / 运行记录。

设计原则：
- 严格只读：使用独立连接并置 PRAGMA query_only=1，任何写操作都会被 SQLite 拒绝；
- 不缓存全量数据，分页查询，房源几千条也不卡；
- 房源/城市的网址字段点一下就用**系统默认浏览器**打开（Chrome / Edge 均可）。
"""
import datetime
import json
import os
import queue
import sqlite3
import subprocess
import threading
import tkinter as tk
from tkinter import ttk

PAGE_SIZE = 200

# listings.data 里存的 13 个字段（对应 Excel 第 3~15 列）
TAIL_FIELDS = ["title", "price", "unit", "area", "layout", "orient", "floor",
               "year", "broker", "company", "community", "address", "url"]

CITY_COLS = [
    ("city", "城市", 110), ("province", "省份", 90),
    ("has", "有结果", 70), ("need", "需翻页", 70),
    ("total", "结果总数", 90), ("pages", "预计页数", 80),
    ("updated", "更新时间", 150), ("url", "城市网址（点击打开）", 400),
]

LISTING_COLS = [
    ("city", "城市", 80), ("title", "标题", 280),
    ("price", "总价", 70), ("unit", "单价", 100), ("area", "面积(㎡)", 80),
    ("layout", "室厅卫", 90), ("orient", "朝向", 70), ("floor", "楼层", 110),
    ("year", "建造年份", 80), ("broker", "中介姓名", 90),
    ("company", "中介公司", 150), ("community", "小区名称", 140),
    ("address", "房源地址", 200), ("url", "房源网址（点击用浏览器打开）", 320),
    ("first", "首次发现", 140), ("last", "最近发现", 140),
]

RUN_COLS = [
    ("id", "编号", 60), ("kind", "类型", 100),
    ("started", "开始时间", 150), ("finished", "结束时间", 150),
    ("stats", "统计", 620),
]

RUN_KIND_LABELS = {"scan": "① 扫描城市", "monitor": "② 监控房源",
                   "monitor_custom": "③ 指定城市监控"}

RUN_STAT_LABELS = [
    ("cities", "城市"), ("pages", "页数"), ("new", "新增"), ("duplicate", "重复"),
    ("failed", "失败"), ("stopped", "已停止"), ("scanned", "扫描城市"),
    ("with_results", "有结果"), ("paging", "需翻页"), ("zero", "0 条"),
    ("output", "导出"),
]

CHROME_CANDIDATES = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    os.path.expandvars(r"%LocalAppData%\Google\Chrome\Application\chrome.exe"),
    os.path.expandvars(r"%ProgramFiles%\Google\Chrome\Application\chrome.exe"),
]

# 默认浏览器打开失败时的兜底候选（Chrome / Edge 均可）
FALLBACK_BROWSERS = CHROME_CANDIDATES + [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]


def find_chrome():
    for p in CHROME_CANDIDATES:
        try:
            if p and os.path.exists(p):
                return p
        except Exception:
            continue
    return ""


def open_external(url, log=None):
    """用系统默认浏览器打开链接（Chrome / Edge / 其他都可以）。

    优先交给 Windows 默认浏览器；万一失败，再按常见浏览器可执行文件兜底。
    """
    url = str(url or "").strip()
    if not url:
        return False

    # 1) 系统默认浏览器（推荐：用户装什么用什么）
    try:
        os.startfile(url)  # noqa: S606 - Windows shell 打开 URL
        if log:
            log("已在默认浏览器打开：%s" % url)
        return True
    except Exception:
        pass

    # 2) webbrowser 模块兜底
    try:
        import webbrowser
        if webbrowser.open(url):
            if log:
                log("已在浏览器打开：%s" % url)
            return True
    except Exception:
        pass

    # 3) 直接调常见浏览器
    for exe in FALLBACK_BROWSERS:
        try:
            if exe and os.path.exists(exe):
                subprocess.Popen([exe, url], creationflags=0x08000000,
                                 stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                if log:
                    log("已用 %s 打开：%s" % (os.path.basename(exe), url))
                return True
        except Exception:
            continue

    if log:
        log("打开链接失败：%s" % url)
    return False


def _fmt_run_stats(raw):
    try:
        d = json.loads(raw or "{}")
    except Exception:
        return str(raw or "")
    if not isinstance(d, dict):
        return str(raw or "")
    parts = []
    for key, label in RUN_STAT_LABELS:
        if key in d and d[key] not in ("", None):
            val = d[key]
            if key == "output":
                val = os.path.basename(str(val))
            parts.append("%s %s" % (label, val))
    for key, val in d.items():
        if key in dict(RUN_STAT_LABELS):
            continue
        parts.append("%s %s" % (key, val))
    return "｜".join(parts)


def _stamp():
    return datetime.datetime.now().strftime("%Y%m%d_%H%M%S")


def _unique_path(folder, prefix):
    """名字 + 时间戳；同一秒内重复导出时自动加 _2/_3，不覆盖已有文件。"""
    base = "%s_%s" % (prefix, _stamp())
    path = os.path.join(folder, base + ".xlsx")
    n = 2
    while os.path.exists(path):
        path = os.path.join(folder, "%s_%d.xlsx" % (base, n))
        n += 1
    return path


def _write_sheet(path, sheet_title, headers, rows, widths, url_index=None, wrap_cols=()):
    """按 Excel 规范写出：表头居中着色、冻结表头、开启筛选、网址可点击、列宽适配。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    ws.append(headers)
    for row in rows:
        ws.append(row)

    fill = PatternFill("solid", fgColor="D32F2F")
    font = Font(color="FFFFFF", bold=True)
    for c in ws[1]:
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center")

    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ncol = len(headers)
    for r in range(2, ws.max_row + 1):
        if url_index is not None:
            cell = ws.cell(row=r, column=url_index + 1)
            if cell.value:
                cell.hyperlink = cell.value
                cell.font = Font(color="0563C1", underline="single")
        for c in range(1, ncol + 1):
            ws.cell(row=r, column=c).alignment = Alignment(
                vertical="center", wrap_text=(c - 1) in wrap_cols
            )
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(ncol), max(2, ws.max_row))
    wb.save(path)



class DbViewer(tk.Toplevel):
    """只读数据库窗口。"""

    def __init__(self, master, db_path, logger=None):
        tk.Toplevel.__init__(self, master)
        self.db_path = db_path
        self.logger = logger or (lambda m: None)
        self.title("数据库查看（只读） · 58同城房源监控系统")
        self.geometry("1320x760")
        self.minsize(1100, 620)
        self.conn = self._open_ro()

        self.status_var = tk.StringVar(value="只读模式：任何编辑都不会写回数据库。")
        self._ui_q = queue.Queue()   # 后台导出线程 → 主线程的唯一通道

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=10, pady=(10, 4))
        self.tab_city = ttk.Frame(nb, padding=8)
        self.tab_list = ttk.Frame(nb, padding=8)
        self.tab_run = ttk.Frame(nb, padding=8)
        nb.add(self.tab_city, text="城市")
        nb.add(self.tab_list, text="房源")
        nb.add(self.tab_run, text="运行记录")
        self.nb = nb

        self._build_city_tab()
        self._build_listing_tab()
        self._build_run_tab()

        bar = ttk.Frame(self, padding=(10, 2, 10, 8))
        bar.pack(fill="x")
        ttk.Label(bar, textvariable=self.status_var, foreground="#0a6b3d").pack(side="left")
        ttk.Button(bar, text="关闭", command=self._on_close).pack(side="right")

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._refresh_all()
        self._poll_ui()

    # ---------- 连接 ----------
    def _open_ro(self):
        conn = sqlite3.connect(self.db_path, check_same_thread=False)
        conn.row_factory = sqlite3.Row
        try:
            conn.execute("PRAGMA query_only=1")   # 只读闸门：写操作直接报错
        except Exception:
            pass
        return conn

    def _on_close(self):
        try:
            self.conn.close()
        except Exception:
            pass
        self.destroy()

    def _q(self, sql, params=()):
        try:
            return self.conn.execute(sql, params).fetchall()
        except Exception as e:
            self.status_var.set("查询失败：%s" % e)
            return []

    def _one(self, sql, params=(), default=0):
        rows = self._q(sql, params)
        if not rows:
            return default
        try:
            val = rows[0][0]
            return default if val is None else val
        except Exception:
            return default

    # ---------- 通用表格 ----------
    def _make_tree(self, parent, cols, height=18):
        wrap = ttk.Frame(parent)
        wrap.pack(fill="both", expand=True)
        tree = ttk.Treeview(wrap, columns=[c[0] for c in cols],
                            show="headings", height=height, selectmode="browse")
        for key, title, width in cols:
            tree.heading(key, text=title)
            tree.column(key, width=width, minwidth=60, anchor="w", stretch=False)
        ys = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        xs = ttk.Scrollbar(wrap, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)
        return tree

    # ---------- 城市 ----------
    def _build_city_tab(self):
        bar = ttk.Frame(self.tab_city)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Label(bar, text="筛选：").pack(side="left")
        self.city_mode = tk.StringVar(value="全部")
        ttk.Combobox(bar, textvariable=self.city_mode, width=10, state="readonly",
                     values=["全部", "仅有结果", "仅需翻页"]).pack(side="left", padx=(0, 10))
        self.city_kw = tk.StringVar()
        e = ttk.Entry(bar, textvariable=self.city_kw, width=22)
        e.pack(side="left")
        e.bind("<Return>", lambda _e: self._load_cities(reset=True))
        ttk.Label(bar, text=" 城市名关键字").pack(side="left")
        ttk.Button(bar, text="查询", command=lambda: self._load_cities(reset=True)).pack(side="left", padx=8)
        ttk.Button(bar, text="刷新", command=self._refresh_all).pack(side="left")
        ttk.Button(bar, text="导出 Excel", command=self._export_cities).pack(side="left", padx=(8, 0))
        ttk.Label(bar, text="双击行 / 点击网址列 = 打开 58 城市页",
                  foreground="#888888").pack(side="left", padx=12)

        self.city_tree = self._make_tree(self.tab_city, CITY_COLS, height=20)
        self.city_tree.bind("<Button-1>", lambda e: self._maybe_open(e, self.city_tree, 7))
        self.city_tree.bind("<Double-1>", lambda e: self._open_row_url(self.city_tree, 7))

        p = ttk.Frame(self.tab_city); p.pack(fill="x", pady=(6, 0))
        self.city_page = 0
        self.city_prev = ttk.Button(p, text="上一页", command=lambda: self._load_cities(-1))
        self.city_next = ttk.Button(p, text="下一页", command=lambda: self._load_cities(1))
        self.city_prev.pack(side="left")
        self.city_next.pack(side="left", padx=6)
        self.city_info = ttk.Label(p, text="")
        self.city_info.pack(side="left", padx=10)

    def _city_where(self):
        cond, params = [], []
        mode = self.city_mode.get()
        if mode == "仅有结果":
            cond.append("has_results=1")
        elif mode == "仅需翻页":
            cond.append("need_paging=1")
        kw = self.city_kw.get().strip()
        if kw:
            cond.append("(city LIKE ? OR province LIKE ?)")
            params += ["%" + kw + "%", "%" + kw + "%"]
        return ("WHERE " + " AND ".join(cond)) if cond else "", params

    def _load_cities(self, page_delta=0, reset=False):
        if reset:
            self.city_page = 0
        else:
            self.city_page = max(0, self.city_page + page_delta)
        where, params = self._city_where()
        total = int(self._one("SELECT COUNT(*) FROM cities " + where, params, 0))
        pages = max(1, (total + PAGE_SIZE - 1) // PAGE_SIZE)
        if self.city_page >= pages:
            self.city_page = pages - 1
        rows = self._q(
            "SELECT city,province,has_results,need_paging,total,pages,updated_at,url "
            "FROM cities " + where + " ORDER BY need_paging DESC, total DESC, city "
            "LIMIT ? OFFSET ?", params + [PAGE_SIZE, self.city_page * PAGE_SIZE])
        tree = self.city_tree
        tree.delete(*tree.get_children())
        for r in rows:
            tree.insert("", "end", values=(
                r["city"] or "", r["province"] or "",
                "是" if r["has_results"] else "否", "是" if r["need_paging"] else "否",
                r["total"] or 0, r["pages"] or 0, r["updated_at"] or "", r["url"] or ""))
        self.city_info.config(text="第 %d/%d 页 · 共 %d 个城市" % (self.city_page + 1, pages, total))
        self.status_var.set("城市表：共 %d 条（只读）" % total)

    # ---------- 房源 ----------
    def _build_listing_tab(self):
        bar = ttk.Frame(self.tab_list)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Label(bar, text="城市：").pack(side="left")
        self.list_city = tk.StringVar(value="全部城市")
        self.list_city_cb = ttk.Combobox(bar, textvariable=self.list_city, width=14, state="readonly")
        self.list_city_cb.pack(side="left", padx=(0, 10))
        ttk.Label(bar, text="关键字：").pack(side="left")
        self.list_kw = tk.StringVar()
        e = ttk.Entry(bar, textvariable=self.list_kw, width=24)
        e.pack(side="left")
        e.bind("<Return>", lambda _e: self._load_listings(reset=True))
        ttk.Label(bar, text=" 标题/小区/地址/中介").pack(side="left")
        ttk.Button(bar, text="查询", command=lambda: self._load_listings(reset=True)).pack(side="left", padx=8)
        ttk.Button(bar, text="刷新", command=self._refresh_all).pack(side="left")
        self.export_list_btn = ttk.Button(bar, text="导出 Excel", command=self._export_listings)
        self.export_list_btn.pack(side="left", padx=(8, 0))
        ttk.Label(bar, text="点击「房源网址」列 = 用默认浏览器打开",
                  foreground="#888888").pack(side="left", padx=12)

        self.list_tree = self._make_tree(self.tab_list, LISTING_COLS, height=18)
        self.list_tree.bind("<Button-1>", lambda e: self._maybe_open(e, self.list_tree, 13))
        self.list_tree.bind("<Double-1>", lambda e: self._open_row_url(self.list_tree, 13))
        self.list_tree.bind("<Motion>", self._hover_link)

        p = ttk.Frame(self.tab_list); p.pack(fill="x", pady=(6, 0))
        self.list_page = 0
        ttk.Button(p, text="上一页", command=lambda: self._load_listings(-1)).pack(side="left")
        ttk.Button(p, text="下一页", command=lambda: self._load_listings(1)).pack(side="left", padx=6)
        self.list_info = ttk.Label(p, text="")
        self.list_info.pack(side="left", padx=10)

    def _list_where(self):
        cond, params = [], []
        city = self.list_city.get()
        if city and city != "全部城市":
            cond.append("city=?")
            params.append(city)
        kw = self.list_kw.get().strip()
        if kw:
            cond.append("(city LIKE ? OR data LIKE ?)")
            params += ["%" + kw + "%", "%" + kw + "%"]
        return ("WHERE " + " AND ".join(cond)) if cond else "", params

    def _load_listings(self, page_delta=0, reset=False):
        if reset:
            self.list_page = 0
        else:
            self.list_page = max(0, self.list_page + page_delta)
        where, params = self._list_where()
        total = int(self._one("SELECT COUNT(*) FROM listings " + where, params, 0))
        pages = max(1, (total + PAGE_SIZE - 1) // PAGE_SIZE)
        if self.list_page >= pages:
            self.list_page = pages - 1
        rows = self._q(
            "SELECT city,province,data,first_seen,last_seen,url FROM listings " + where +
            " ORDER BY city, url LIMIT ? OFFSET ?", params + [PAGE_SIZE, self.list_page * PAGE_SIZE])
        tree = self.list_tree
        tree.delete(*tree.get_children())
        for r in rows:
            try:
                tail = json.loads(r["data"] or "[]")
            except Exception:
                tail = []
            if not isinstance(tail, list) or len(tail) < 13:
                tail = [""] * 13
            vals = [r["city"] or ""] + [str(x or "") for x in tail[:13]] + \
                   [r["first_seen"] or "", r["last_seen"] or ""]
            tree.insert("", "end", values=vals)
        self.list_info.config(text="第 %d/%d 页 · 共 %d 条房源" % (self.list_page + 1, pages, total))
        self.status_var.set("房源表：共 %d 条（只读，按城市+网址排序）" % total)

    # ---------- 运行记录 ----------
    def _build_run_tab(self):
        bar = ttk.Frame(self.tab_run)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Button(bar, text="刷新", command=self._refresh_all).pack(side="left")
        ttk.Button(bar, text="导出 Excel", command=self._export_runs).pack(side="left", padx=(8, 0))
        ttk.Label(bar, text="每次运行按钮①/②（含定时自动运行）都会在这里留一条记录",
                  foreground="#888888").pack(side="left", padx=12)
        self.run_tree = self._make_tree(self.tab_run, RUN_COLS, height=20)
        p = ttk.Frame(self.tab_run); p.pack(fill="x", pady=(6, 0))
        self.run_info = ttk.Label(p, text="")
        self.run_info.pack(side="left")

    def _load_runs(self):
        rows = self._q("SELECT * FROM runs ORDER BY id DESC LIMIT 300")
        tree = self.run_tree
        tree.delete(*tree.get_children())
        for r in rows:
            kind = RUN_KIND_LABELS.get(r["kind"], r["kind"] or "")
            tree.insert("", "end", values=(r["id"], kind, r["started_at"] or "",
                                           r["finished_at"] or "", _fmt_run_stats(r["stats"])))
        self.run_info.config(text="共 %d 条运行记录（最多显示最近 300 条）" % len(rows))

    # ---------- 交互 ----------
    def _cell_is_link(self, tree, event, link_col):
        if tree.identify_region(event.x, event.y) != "cell":
            return False
        return tree.identify_column(event.x) == "#%d" % (link_col + 1)

    def _maybe_open(self, event, tree, link_col):
        if not self._cell_is_link(tree, event, link_col):
            return
        iid = tree.identify_row(event.y)
        if not iid:
            return
        vals = tree.item(iid, "values")
        if not vals or link_col >= len(vals):
            return
        url = str(vals[link_col]).strip()
        if url:
            open_external(url, self.status_var.set)

    def _open_row_url(self, tree, link_col):
        sel = tree.selection()
        if not sel:
            return
        vals = tree.item(sel[0], "values")
        if vals and link_col < len(vals):
            url = str(vals[link_col]).strip()
            if url:
                open_external(url, self.status_var.set)

    def _hover_link(self, event):
        try:
            if self._cell_is_link(self.list_tree, event, 13):
                self.list_tree.configure(cursor="hand2")
            else:
                self.list_tree.configure(cursor="")
        except Exception:
            pass

    # ---------- 导出 Excel ----------
    def _out_dir(self):
        folder = os.path.dirname(os.path.abspath(self.db_path))
        return folder if os.path.isdir(folder) else os.getcwd()

    def _export_async(self, prefix, sheet_title, headers, rows, widths,
                      url_index=None, wrap_cols=()):
        """把当前筛选条件下的**全部页**数据导出为 Excel（后台线程，界面不卡）。"""
        if not rows:
            self.status_var.set("当前筛选条件没有数据，未导出。")
            return
        folder = self._out_dir()
        try:
            path = _unique_path(folder, prefix)
        except Exception as e:
            self.status_var.set("导出失败：%s" % e)
            return
        self.status_var.set("正在导出 %d 条到 %s …" % (len(rows), os.path.basename(path)))

        def work():
            try:
                _write_sheet(path, sheet_title, headers, rows, widths,
                             url_index=url_index, wrap_cols=wrap_cols)
                msg = "已导出 %d 条 → %s" % (len(rows), path)
            except PermissionError:
                msg = "导出失败：文件被占用或无写入权限（%s）" % path
            except Exception as e:
                msg = "导出失败：%s" % e
            self._ui_q.put(msg)      # 交给主线程更新界面，线程不直接碰 Tk

        threading.Thread(target=work, daemon=True).start()

    def _poll_ui(self):
        """主线程定时取导出结果，保证所有 Tk 操作都在主线程执行。"""
        try:
            while True:
                msg = self._ui_q.get_nowait()
                self._export_done(msg)
        except queue.Empty:
            pass
        except Exception:
            pass
        try:
            if self.winfo_exists():
                self.after(200, self._poll_ui)
        except Exception:
            pass

    def _export_done(self, msg):
        self.status_var.set(msg)
        self.logger(msg)

    def _export_cities(self):
        where, params = self._city_where()
        data = self._q(
            "SELECT city,province,has_results,need_paging,total,pages,updated_at,url "
            "FROM cities " + where + " ORDER BY need_paging DESC, total DESC, city", params)
        rows = [[r["city"] or "", r["province"] or "",
                 "是" if r["has_results"] else "否", "是" if r["need_paging"] else "否",
                 r["total"] or 0, r["pages"] or 0, r["updated_at"] or "", r["url"] or ""]
                for r in data]
        self._export_async(
            "58同城_城市列表", "城市列表",
            ["城市", "省份", "有结果", "需翻页", "结果总数", "预计页数", "更新时间", "城市网址"],
            rows, [14, 14, 10, 10, 12, 12, 20, 62], url_index=7)

    def _export_listings(self):
        where, params = self._list_where()
        data = self._q(
            "SELECT city,province,data,first_seen,last_seen,url FROM listings " + where +
            " ORDER BY city, url", params)
        rows = []
        for r in data:
            try:
                tail = json.loads(r["data"] or "[]")
            except Exception:
                tail = []
            if not isinstance(tail, list) or len(tail) < 13:
                tail = [""] * 13
            rows.append(
                [r["city"] or "", r["province"] or ""] +
                [str(x or "") for x in tail[:13]] +
                [r["first_seen"] or "", r["last_seen"] or ""])
        self._export_async(
            "58同城_房源数据", "房源数据",
            ["城市", "省份", "标题", "总价", "单价", "面积(㎡)", "室厅卫",
             "朝向", "楼层信息", "建造年份", "中介姓名", "中介公司",
             "小区名称", "房源地址", "房源网址", "首次发现", "最近发现"],
            rows, [12, 12, 50, 10, 12, 12, 12, 10, 20, 12, 12, 24, 22, 26, 58, 20, 20],
            url_index=14, wrap_cols=(2, 13))

    def _export_runs(self):
        data = self._q("SELECT * FROM runs ORDER BY id DESC")
        rows = []
        for r in data:
            kind = RUN_KIND_LABELS.get(r["kind"], r["kind"] or "")
            rows.append([r["id"], kind, r["started_at"] or "",
                         r["finished_at"] or "", _fmt_run_stats(r["stats"])])
        self._export_async(
            "58同城_运行记录", "运行记录",
            ["编号", "类型", "开始时间", "结束时间", "统计"],
            rows, [8, 16, 20, 20, 100], wrap_cols=(4,))

    # ---------- 刷新 ----------
    def _refresh_all(self):
        cities = [r[0] for r in self._q(
            "SELECT DISTINCT city FROM listings WHERE city<>'' ORDER BY city")]
        self.list_city_cb.config(values=["全部城市"] + cities)
        if self.list_city.get() not in (["全部城市"] + cities):
            self.list_city.set("全部城市")
        self._load_cities(reset=True)
        self._load_listings(reset=True)
        self._load_runs()
        self.nb.tab(0, text="城市 (%d)" % int(self._one("SELECT COUNT(*) FROM cities", (), 0)))
        self.nb.tab(1, text="房源 (%d)" % int(self._one("SELECT COUNT(*) FROM listings", (), 0)))
        self.nb.tab(2, text="运行记录 (%d)" % int(self._one("SELECT COUNT(*) FROM runs", (), 0)))
