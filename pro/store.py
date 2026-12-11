# -*- coding: utf-8 -*-
"""便携 SQLite 存储层：城市列表 + 房源去重 + 运行记录。"""
import json
import os
import sqlite3
import sys
import threading
from datetime import datetime

BASE = os.path.dirname(os.path.abspath(__file__))
# 打包成 exe 后，数据库放在 exe 所在目录（可写、持久），不随临时解压目录消失
DATA_DIR = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else BASE
DB_PATH = os.path.join(DATA_DIR, "house_monitor.db")


class Store:
    def __init__(self, path=DB_PATH):
        self.path = path
        self.lock = threading.RLock()
        self.conn = sqlite3.connect(path, check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        try:
            self.conn.execute("PRAGMA journal_mode=WAL")
        except Exception:
            pass
        self._create()

    def _create(self):
        with self.lock:
            c = self.conn.cursor()
            c.execute("""
                CREATE TABLE IF NOT EXISTS cities (
                    city        TEXT PRIMARY KEY,
                    province    TEXT DEFAULT '',
                    url         TEXT DEFAULT '',
                    has_results INTEGER DEFAULT 0,
                    need_paging INTEGER DEFAULT 0,
                    total       INTEGER DEFAULT 0,
                    pages       INTEGER DEFAULT 1,
                    updated_at  TEXT DEFAULT ''
                )
            """)
            c.execute("""
                CREATE TABLE IF NOT EXISTS listings (
                    url        TEXT PRIMARY KEY,
                    city       TEXT DEFAULT '',
                    province   TEXT DEFAULT '',
                    data       TEXT DEFAULT '',
                    first_seen TEXT DEFAULT '',
                    last_seen  TEXT DEFAULT ''
                )
            """)
            c.execute("CREATE INDEX IF NOT EXISTS idx_listings_city ON listings(city)")
            c.execute("""
                CREATE TABLE IF NOT EXISTS runs (
                    id          INTEGER PRIMARY KEY AUTOINCREMENT,
                    kind        TEXT DEFAULT '',
                    started_at  TEXT DEFAULT '',
                    finished_at TEXT DEFAULT '',
                    stats       TEXT DEFAULT ''
                )
            """)
            self.conn.commit()

    # ---------- 城市 ----------
    def upsert_city(self, city, province, url, has_results, need_paging, total, pages):
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self.lock:
            self.conn.execute("""
                INSERT INTO cities(city,province,url,has_results,need_paging,total,pages,updated_at)
                VALUES(?,?,?,?,?,?,?,?)
                ON CONFLICT(city) DO UPDATE SET
                    province=excluded.province,
                    url=excluded.url,
                    has_results=excluded.has_results,
                    need_paging=excluded.need_paging,
                    total=excluded.total,
                    pages=excluded.pages,
                    updated_at=excluded.updated_at
            """, (city, province or "", url or "", int(has_results),
                  int(need_paging), int(total), int(pages), now))
            self.conn.commit()

    def monitor_cities(self):
        with self.lock:
            rows = self.conn.execute(
                "SELECT city,province,url,total,pages FROM cities "
                "WHERE need_paging=1 ORDER BY total DESC, city"
            ).fetchall()
        return [dict(r) for r in rows]

    def city_stats(self):
        with self.lock:
            r = self.conn.execute("""
                SELECT COUNT(*) AS total,
                       SUM(has_results) AS with_results,
                       SUM(need_paging) AS paging,
                       SUM(total) AS listings
                FROM cities
            """).fetchone()
        return {
            "total": r["total"] or 0,
            "with_results": r["with_results"] or 0,
            "paging": r["paging"] or 0,
            "listings": r["listings"] or 0,
        }

    # ---------- 房源 ----------
    def add_listing(self, record, city, province, row_values):
        """按房源网址去重。返回 True 表示新增，False 表示已存在。"""
        url = str(record.get("url") or "").strip()
        if not url:
            return False
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self.lock:
            exists = self.conn.execute(
                "SELECT 1 FROM listings WHERE url=?", (url,)
            ).fetchone()
            if exists:
                self.conn.execute(
                    "UPDATE listings SET last_seen=?, city=?, province=?, data=? WHERE url=?",
                    (now, city, province, json.dumps(row_values, ensure_ascii=False), url),
                )
                self.conn.commit()
                return False
            self.conn.execute(
                "INSERT INTO listings(url,city,province,data,first_seen,last_seen) "
                "VALUES(?,?,?,?,?,?)",
                (url, city, province, json.dumps(row_values, ensure_ascii=False), now, now),
            )
            self.conn.commit()
            return True

    def listing_stats(self):
        with self.lock:
            r = self.conn.execute("""
                SELECT COUNT(*) AS total, COUNT(DISTINCT city) AS cities,
                       MAX(last_seen) AS last_seen
                FROM listings
            """).fetchone()
        return {
            "total": r["total"] or 0,
            "cities": r["cities"] or 0,
            "last_seen": r["last_seen"] or "",
        }

    def all_rows(self):
        """还原为 Excel 的 15 列结构。"""
        rows = []
        with self.lock:
            items = self.conn.execute(
                "SELECT city,province,data FROM listings ORDER BY city, url"
            ).fetchall()
        for it in items:
            try:
                tail = json.loads(it["data"])
            except Exception:
                continue
            if isinstance(tail, list) and len(tail) == 13:
                rows.append([it["city"], it["province"]] + tail)
        return rows

    def rows_for_cities(self, cities):
        """只取指定城市的房源（按钮③导出用），同样还原成 15 列。"""
        names = [str(c) for c in dict.fromkeys(cities or []) if str(c).strip()]
        if not names:
            return []
        marks = ",".join("?" * len(names))
        rows = []
        with self.lock:
            items = self.conn.execute(
                "SELECT city,province,data FROM listings WHERE city IN (%s) "
                "ORDER BY city, url" % marks, names
            ).fetchall()
        for it in items:
            try:
                tail = json.loads(it["data"])
            except Exception:
                continue
            if isinstance(tail, list) and len(tail) == 13:
                rows.append([it["city"], it["province"]] + tail)
        return rows

    # ---------- 运行记录 ----------
    def add_run(self, kind, started_at, stats):
        with self.lock:
            self.conn.execute(
                "INSERT INTO runs(kind,started_at,finished_at,stats) VALUES(?,?,?,?)",
                (kind, started_at, datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                 json.dumps(stats, ensure_ascii=False)),
            )
            self.conn.commit()

    def recent_runs(self, limit=10):
        with self.lock:
            rows = self.conn.execute(
                "SELECT * FROM runs ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
        return [dict(r) for r in rows]

    def close(self):
        with self.lock:
            try:
                self.conn.close()
            except Exception:
                pass
