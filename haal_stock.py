# -*- coding: utf-8 -*-
"""
Haal Perfumes - stock control (کنترل موجودی عطر حال)

* stock per perfume in grams: oil (اویل) and diluted/edged perfume (ادج‌شده)
* edging: oil + alcohol (default 1:1) -> edged
* suppliers, tags (with an order multiplier), notes, purchase-price history
* daily sales import (site order PDF, shop Excel) -> automatic deduction, undoable
* Excel stock import / filtered Excel export with order suggestions and price trends
* the data file can live in a shared folder so several computers can use it
"""
import os
import sys
import re
import json
import math
import uuid
import sqlite3
import hashlib
import datetime
import shutil
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, filedialog, messagebox

import haal_labels as L          # shared look & feel + the site order-PDF parser

APP_NAME = "HaalStock"
APP_TITLE = "کنترل موجودی عطر حال"
VERSION = "3.6"
P = L.P
_DIGITS = L._DIGITS


# --------------------------------------------------------------------------- paths & local settings
IS_MAC = sys.platform == "darwin"


def local_dir():
    if L.IS_WIN:
        base = os.environ.get("APPDATA")
    elif IS_MAC:
        base = os.path.join(os.path.expanduser("~"), "Library", "Application Support")
    else:
        base = os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(base or os.path.expanduser("~"), APP_NAME)
    os.makedirs(d, exist_ok=True)
    return d


LOCAL_CFG = os.path.join(local_dir(), "local.json")   # only "where is the data file" lives here


def load_local():
    try:
        with open(LOCAL_CFG, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_local(d):
    with open(LOCAL_CFG, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=2)


def default_db_path():          # data file of version 1.0 (single sqlite file); migrated automatically
    return os.path.join(local_dir(), "haal_stock.db")


def default_data_dir():
    return os.path.join(local_dir(), "data")


def pc_id(local):
    """stable id of this computer (journal file name)"""
    if not local.get("pc_id"):
        base = re.sub(r"[^A-Za-z0-9]+", "", computer_name())[:20] or "pc"
        local["pc_id"] = "%s-%s" % (base, uuid.uuid4().hex[:6])
        save_local(local)
    return local["pc_id"]


# --------------------------------------------------------------------------- dates (Jalali)
def g2j(gy, gm, gd):
    g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    gy2 = gy + 1 if gm > 2 else gy
    days = 355666 + 365 * gy + (gy2 + 3) // 4 - (gy2 + 99) // 100 + (gy2 + 399) // 400 + gd + g_d_m[gm - 1]
    jy = -1595 + 33 * (days // 12053)
    days %= 12053
    jy += 4 * (days // 1461)
    days %= 1461
    if days > 365:
        jy += (days - 1) // 365
        days = (days - 1) % 365
    if days < 186:
        jm, jd = 1 + days // 31, 1 + days % 31
    else:
        jm, jd = 7 + (days - 186) // 30, 1 + (days - 186) % 30
    return jy, jm, jd


def j2g(jy, jm, jd):
    jy += 1595
    days = -355668 + 365 * jy + (jy // 33) * 8 + ((jy % 33) + 3) // 4 + jd + (
        (jm - 1) * 31 if jm < 7 else (jm - 7) * 30 + 186)
    gy = 400 * (days // 146097)
    days %= 146097
    if days > 36524:
        days -= 1
        gy += 100 * (days // 36524)
        days %= 36524
        if days >= 365:
            days += 1
    gy += 4 * (days // 1461)
    days %= 1461
    if days > 365:
        gy += (days - 1) // 365
        days = (days - 1) % 365
    gd = days + 1
    leap = (gy % 4 == 0 and gy % 100 != 0) or gy % 400 == 0
    for gm, n in enumerate([31, 29 if leap else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31], 1):
        if gd <= n:
            return gy, gm, gd
        gd -= n
    return gy, 12, 31


def now_iso():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def jdate(iso, with_time=False):
    """'2026-12-01 14:20:00' -> '1405/09/10' (optionally with time)."""
    if not iso:
        return ""
    try:
        d = datetime.datetime.strptime(iso[:19], "%Y-%m-%d %H:%M:%S" if len(iso) >= 19 else "%Y-%m-%d")
    except ValueError:
        try:
            d = datetime.datetime.strptime(iso[:10], "%Y-%m-%d")
        except ValueError:
            return iso
    y, m, dd = g2j(d.year, d.month, d.day)
    s = "%04d/%02d/%02d" % (y, m, dd)
    return s + (" %02d:%02d" % (d.hour, d.minute) if with_time else "")


def parse_jdate(s):
    """'1405/09/10' (or Gregorian 2026-12-01) -> ISO date string, None if not a date."""
    s = (s or "").strip().translate(_DIGITS)
    m = re.match(r"^(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})$", s)
    if not m:
        return None
    y, mo, d = map(int, m.groups())
    if y < 1700:
        y, mo, d = j2g(y, mo, d)
    try:
        return datetime.date(y, mo, d).strftime("%Y-%m-%d") + " 12:00:00"
    except ValueError:
        return None


def today_j():
    t = datetime.date.today()
    return "%04d/%02d/%02d" % g2j(t.year, t.month, t.day)


# --------------------------------------------------------------------------- numbers
def num(s, default=None):
    if s is None:
        return default
    if isinstance(s, (int, float)):
        return float(s)
    s = str(s).translate(_DIGITS).replace(",", "").replace("٬", "").replace("،", "").strip()
    if not s:
        return default
    try:
        return float(s)
    except ValueError:
        return default


def fmt_g(x):
    if x is None:
        return ""
    x = round(float(x), 1)
    return ("{:,.0f}" if abs(x - round(x)) < 0.05 else "{:,.1f}").format(x)


def fmt_short_money(x):
    x = float(x or 0)
    if abs(x) >= 1e9:
        return "%s میلیارد" % ("{:,.1f}".format(x / 1e9).rstrip("0").rstrip("."))
    if abs(x) >= 1e6:
        return "%s میلیون" % ("{:,.1f}".format(x / 1e6).rstrip("0").rstrip("."))
    return "{:,.0f}".format(x)


def fmt_money(x):
    return "" if x is None else "{:,.0f}".format(float(x))


def norm_code(s):
    return re.sub(r"\s+", "", str(s or "").translate(_DIGITS)).upper().rstrip(".0") if s is not None else ""


def clean_code(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", "", str(v).translate(_DIGITS)).upper()


_CODE_TOKEN = re.compile(r"^\s*(?:کد\s*[:：]?\s*)?([0-9]+|[A-Za-z]{0,3}[0-9]+)(?=\s*(?:$|[—–\-|:(،,]|\s))")


def typed_code(text):
    """the perfume code at the start of what was typed / written in a cell: «275», «۲۷۵», 275.0,
    «275 — Dior Sauvage», «کد 275», «275-30». Never a part of a longer number (275 ≠ 1275)."""
    if text is None:
        return ""
    if isinstance(text, (int, float)):
        return clean_code(text)
    m = _CODE_TOKEN.match(str(text).translate(_DIGITS).replace("\u200c", " "))
    return clean_code(m.group(1)) if m else ""


def search_hit(t, r, notes=True):
    """list filter: a number typed is a code (exact or starting with it — 275 shows 275, 2750…, not 1275)
    or a number inside the name; anything else is searched in code, brand, name (and notes)"""
    code = L.norm_search(str(r["code"]))
    if t.isdigit():
        return code.startswith(t) or t in L.norm_search("%s %s" % (r["brand"] or "", r["name"] or ""))
    return t in L.norm_search("%s %s %s %s" % (r["code"], r["brand"] or "", r["name"] or "",
                                               (r.get("notes") or "") if notes else ""))


class LabelMap(dict):
    """label -> value, and .get() also accepts a bare code typed instead of the full label
    («275» finds «275 — …», never «1275 — …»)."""

    def get(self, key, default=None):
        if key in self:
            return dict.__getitem__(self, key)
        c = typed_code(key)
        if not c:
            return default
        for lb in self:
            head = str(lb).split(" — ")[0].strip()
            if clean_code(head) == c:
                return dict.__getitem__(self, lb)
        return default

    def label_for(self, key):
        if key in self:
            return key
        c = typed_code(key)
        for lb in self:
            if c and clean_code(str(lb).split(" — ")[0].strip()) == c:
                return lb
        return None


# --------------------------------------------------------------------------- database
SCHEMA = """
CREATE TABLE IF NOT EXISTS perfumes(code TEXT PRIMARY KEY, name TEXT, brand TEXT, supplier_id TEXT,
    oil REAL DEFAULT 0, edged REAL DEFAULT 0, density REAL, alcohol_ratio REAL, body80 REAL, body150 REAL,
    target REAL, notes TEXT DEFAULT '', active INTEGER DEFAULT 1,
    r_10 REAL DEFAULT 0, r_30 REAL DEFAULT 0, r_50 REAL DEFAULT 0, r_100 REAL DEFAULT 0, r_b80 REAL DEFAULT 0,
    r_b150 REAL DEFAULT 0, site_id TEXT);
CREATE TABLE IF NOT EXISTS suppliers(id TEXT PRIMARY KEY, name TEXT UNIQUE, contact TEXT,
    phone TEXT, other TEXT, address TEXT, lead_days TEXT, min_order TEXT, notes TEXT);
CREATE TABLE IF NOT EXISTS tags(id TEXT PRIMARY KEY, name TEXT UNIQUE, color TEXT,
    multiplier REAL DEFAULT 1, notes TEXT, rule_field TEXT, rule_op TEXT, rule_value REAL);
CREATE TABLE IF NOT EXISTS perfume_tags(code TEXT, tag_id TEXT, PRIMARY KEY(code, tag_id));
CREATE TABLE IF NOT EXISTS prices(id TEXT PRIMARY KEY, code TEXT, supplier_id TEXT,
    price REAL, date TEXT, note TEXT);
CREATE TABLE IF NOT EXISTS batches(id TEXT PRIMARY KEY, ts TEXT, kind TEXT, file_name TEXT, file_hash TEXT,
    rows INTEGER, undone INTEGER DEFAULT 0, note TEXT, computer TEXT, content_sig TEXT, sale_from TEXT, sale_to TEXT);
CREATE TABLE IF NOT EXISTS movements(id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, batch TEXT, kind TEXT,
    code TEXT, oil REAL DEFAULT 0, edged REAL DEFAULT 0, qty REAL, volume TEXT, ref TEXT, note TEXT,
    undone INTEGER DEFAULT 0, sale_key TEXT, channel TEXT, ready REAL DEFAULT 0, rsize TEXT);
CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS materials(id TEXT PRIMARY KEY, name TEXT UNIQUE, unit TEXT DEFAULT 'عدد', stock REAL DEFAULT 0,
    low REAL, supplier_id TEXT, notes TEXT, is_alcohol INTEGER DEFAULT 0, active INTEGER DEFAULT 1,
    use_10 REAL, use_30 REAL, use_50 REAL, use_100 REAL, use_b80 REAL, use_b150 REAL);
CREATE TABLE IF NOT EXISTS mat_moves(id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, batch TEXT, mat_id TEXT,
    qty REAL, note TEXT);
CREATE TABLE IF NOT EXISTS orders(id TEXT PRIMARY KEY, ts TEXT, supplier_id TEXT, status TEXT DEFAULT 'open',
    note TEXT, received_ts TEXT);
CREATE TABLE IF NOT EXISTS order_lines(id TEXT PRIMARY KEY, order_id TEXT, item TEXT, qty REAL, price REAL,
    received REAL DEFAULT 0);
CREATE INDEX IF NOT EXISTS ix_matmove_batch ON mat_moves(batch);
CREATE TABLE IF NOT EXISTS draft_lines(item TEXT PRIMARY KEY, qty REAL DEFAULT 0, supplier_id TEXT, note TEXT, added TEXT);
CREATE TABLE IF NOT EXISTS skipped_rows(id INTEGER PRIMARY KEY AUTOINCREMENT, batch TEXT, file TEXT, line INTEGER,
    code TEXT, volume TEXT, qty REAL, reason TEXT, name TEXT);
CREATE INDEX IF NOT EXISTS ix_mov_batch ON movements(batch);
CREATE INDEX IF NOT EXISTS ix_mov_code ON movements(code);
CREATE INDEX IF NOT EXISTS ix_mov_key ON movements(sale_key);
CREATE INDEX IF NOT EXISTS ix_price_code ON prices(code);
CREATE TABLE IF NOT EXISTS users(id TEXT PRIMARY KEY, name TEXT UNIQUE, salt TEXT, pw_hash TEXT, role TEXT,
    perms TEXT, active INTEGER DEFAULT 1, created TEXT, full_name TEXT, last_login TEXT);
CREATE TABLE IF NOT EXISTS files(id TEXT PRIMARY KEY, ts TEXT, user TEXT, kind TEXT, name TEXT, stored TEXT,
    size INTEGER, rows INTEGER, batches TEXT, hash TEXT, note TEXT);
"""

DEFAULT_SETTINGS = {
    "density": 1.0,          # g per ml of edged perfume
    "alcohol_ratio": 1.0,    # grams of alcohol per gram of oil (100 g oil -> 200 g edged)
    "body80": 22.0,          # grams of edged perfume in an 80 ml body cologne
    "body150": 40.0,         # grams of edged perfume in a 150 ml body cologne
    "target": 500.0,         # order up to this much (grams, counted as edged) per perfume
    "low": 150.0,            # "low stock" line (grams of edged perfume)
    "round_to": 10.0,        # round suggested oil orders up to this many grams
    "price_unit": "تومان / گرم",
    # sales-based ordering
    "method": "sales",       # "sales" = from real sales speed, "target" = fixed target per perfume
    "velocity_days": 60.0,   # sales of the last N days give the daily usage
    "lead_days": 14.0,       # default delivery time of a supplier (days)
    "cover_days": 30.0,      # after an order arrives, stock should last this many more days
    "alert_days": 14.0,      # warn when a selling perfume has fewer days of stock than this
    # edge suggestions
    "edge_trigger": 100.0,   # suggest edging when edged stock is below this (g) and oil exists
    "edge_target": 250.0,    # ... up to this much edged stock (g)
    "keep_backups": 30.0,
    "manual_channels": "هدیه، نمایشگاه، همکار، اینستاگرام، تلفنی، سایر",
}

KIND_NAMES = {"sale_site": "فروش سایت", "sale_shop": "فروش حضوری", "return": "برگشت از فروش",
              "edge": "ادج کردن", "purchase": "خرید اویل", "adjust": "اصلاح موجودی", "import": "ورود اکسل",
              "edged_in": "ورود عطر ادج‌شده", "receive": "ورود کالا", "count": "انبارگردانی",
              "edge_plan": "ادج گروهی", "material": "مواد اولیه", "sale_manual": "فروش دستی",
              "pack": "بسته‌بندی آماده", "ready_adj": "اصلاح آماده‌ها", "new_perfume": "عطر جدید",
              "tester": "پر کردن تستر فروشگاه"}


def _log_entry(r):
    return {"t": r.get("t", 0), "ts": r.get("ts", ""), "user": r.get("user") or r.get("who") or "",
            "who": r.get("who") or "", "pc": r.get("pc", ""), "desc": r.get("desc") or describe_ops(r.get("ops", [])),
            "n": len(r.get("ops", []))}


_TABLE_FA = {"perfumes": "عطرها", "suppliers": "ساپلایرها", "tags": "تگ‌ها", "perfume_tags": "تگ عطرها",
             "prices": "قیمت‌ها", "batches": "ثبت‌ها", "movements": "گردش موجودی", "settings": "تنظیمات"}


def describe_ops(ops):
    """fallback description for records written without one (version 1.0-1.3)"""
    tabs = []
    for sql, _ in ops or []:
        m = re.search(r"(?:INTO|UPDATE|FROM)\s+(\w+)", sql, re.I)
        if m:
            t = _TABLE_FA.get(m.group(1), m.group(1))
            if t not in tabs:
                tabs.append(t)
    return "تغییر در " + "، ".join(tabs[:4]) if tabs else "تغییر"


def new_id():
    return uuid.uuid4().hex[:16]


TABLES = ("settings", "suppliers", "tags", "perfumes", "perfume_tags", "prices", "batches", "movements",
          "materials", "mat_moves", "orders", "order_lines", "skipped_rows", "draft_lines", "users", "files")


def journal_files(folder):
    try:
        names = os.listdir(folder)
    except OSError:
        return []
    # journal-<computer>.jsonl  (Drive conflict copies like "journal-x (1).jsonl" are read too; duplicates are skipped)
    return sorted(os.path.join(folder, n) for n in names if n.startswith("journal-") and ".jsonl" in n)


def rec_key(r):
    """identity of one saved change. Version 3.6 records carry a random id; for older ones (pc, seq, t) is used,
    so a Drive conflict copy (same line twice) is still read once, but two different changes that got the same
    seq number (the program open twice on one computer) are both kept."""
    rid = r.get("id")
    if rid:
        return rid
    return (r.get("pc"), r.get("seq"), r.get("t"))


class SaveError(Exception):
    """a change could not be written to the shared folder (nothing was saved)"""


class FolderMissing(Exception):
    """the data folder is not reachable (e.g. Google Drive is not running)"""


class DB:
    """
    Sync-friendly storage for a Google Drive (or any shared) folder.

    Every computer writes ONLY its own file  <folder>/journal-<computer>.jsonl  (one line per saved change),
    so Drive never has two computers editing the same file. On start, and whenever another computer's file
    changes, all journals are replayed in time order into an in-memory database.
    """

    def __init__(self, folder, pc_id, user=""):
        self.user = user or computer_name()
        self.folder = folder
        self.path = folder
        os.makedirs(folder, exist_ok=True)
        self.pc = pc_id
        self.own = os.path.join(folder, "journal-%s.jsonl" % pc_id)
        self.seq = 0
        self.last_write = None
        self.settings = dict(DEFAULT_SETTINGS)
        self.reload()

    # ---- replay
    def _signature(self, others_only=False):
        sig = {}
        for f in journal_files(self.folder):
            if others_only and os.path.normcase(f) == os.path.normcase(self.own):
                continue
            try:
                st = os.stat(f)
                sig[f] = (st.st_size, int(st.st_mtime))
            except OSError:
                pass
        return sig

    def reload(self):
        if not os.path.isdir(self.folder):
            # never replace the data with an empty view just because the folder went away
            raise FolderMissing(self.folder)
        # the signature is taken BEFORE reading: if Drive changes a file while we read it, the next check sees
        # a difference and reads again (taking it after could hide a half-read file for good)
        sig_before = self._signature(True)
        con = sqlite3.connect(":memory:", isolation_level=None)
        con.row_factory = sqlite3.Row
        con.executescript(SCHEMA)
        recs, seen, bad, unread = [], set(), 0, 0
        for f in journal_files(self.folder):
            try:
                with open(f, "r", encoding="utf-8") as fh:
                    lines = fh.read().splitlines()
            except OSError:
                unread += 1           # locked by Drive at this moment: read again on the next check
                continue
            for ln in lines:
                if not ln.strip():
                    continue
                try:
                    r = json.loads(ln)
                except ValueError:
                    bad += 1           # a line still being synced by Drive: picked up on the next reload
                    continue
                key = rec_key(r)
                if key in seen:
                    continue
                seen.add(key)
                recs.append(r)
                if r.get("pc") == self.pc:
                    self.seq = max(self.seq, int(r.get("seq") or 0))
        recs.sort(key=lambda r: (r.get("t", 0), r.get("pc", ""), r.get("seq", 0)))
        self.log = [_log_entry(r) for r in recs]
        self.loaded_at = datetime.datetime.now()
        self.errors = 0
        for r in recs:
            for sql, args in r.get("ops", []):
                try:
                    con.execute(sql, args)
                except sqlite3.DatabaseError:
                    self.errors += 1   # e.g. the same supplier name made on two computers at once
        self.con = con
        self.recs = recs
        self.records = len(recs)
        self.partial = bad + unread
        # a half-synced or locked file: forget the signature so the next check (≤ 30 s) reads everything again
        self.sig = sig_before if not self.partial else {}
        self.seen = seen
        self.settings = dict(DEFAULT_SETTINGS)
        self.load_settings()

    def changed_elsewhere(self):
        if not os.path.isdir(self.folder):
            return False
        return self._signature(True) != self.sig

    # ---- basics
    def q(self, sql, args=()):
        return self.con.execute(sql, args).fetchall()

    def one(self, sql, args=()):
        return self.con.execute(sql, args).fetchone()

    def tx(self, desc=""):
        return _Tx(self, desc)

    def _append(self, ops, desc=""):
        self.seq += 1
        rec = {"id": uuid.uuid4().hex, "pc": self.pc, "seq": self.seq, "t": datetime.datetime.now().timestamp(), "ts": now_iso(),
               "who": computer_name(), "user": self.user, "desc": desc or describe_ops(ops), "ops": ops}
        line = json.dumps(rec, ensure_ascii=False, separators=(",", ":")) + "\n"
        with open(self.own, "a", encoding="utf-8") as f:
            f.write(line)
            f.flush()
            os.fsync(f.fileno())
        self.last_write = datetime.datetime.now()
        self.log.append(_log_entry(rec))
        self.seen.add(rec_key(rec))
        try:
            self.sig_own = os.path.getsize(self.own)
        except OSError:
            pass

    def load_settings(self):
        for r in self.q("SELECT key, value FROM settings"):
            k, v = r["key"], r["value"]
            if k in DEFAULT_SETTINGS and isinstance(DEFAULT_SETTINGS[k], float):
                self.settings[k] = num(v, DEFAULT_SETTINGS[k])
            else:
                self.settings[k] = v

    def save_settings(self, d):
        with self.tx("تغییر تنظیمات: " + "، ".join("%s=%s" % (k, v) for k, v in d.items())) as con:
            for k, v in d.items():
                con.execute("INSERT OR REPLACE INTO settings(key, value) VALUES(?, ?)", (k, str(v)))
        self.load_settings()

    def is_empty(self):
        return not journal_files(self.folder)

    # ---- copy everything from another sqlite database (old single-file data, or the current data)
    def snapshot_from(self, src_con):
        with self.tx("انتقال همه‌ی داده به این پوشه") as con:
            for t in TABLES:
                try:
                    rows = src_con.execute("SELECT * FROM %s" % t).fetchall()
                except sqlite3.DatabaseError:
                    continue
                for r in rows:
                    keys = r.keys()
                    vals = [r[k] for k in keys]
                    if t in ("suppliers", "tags", "prices", "materials", "orders", "order_lines"):
                        vals = [str(v) if k == "id" and v is not None else v for k, v in zip(keys, vals)]
                    vals = [str(v) if k in ("supplier_id", "tag_id", "mat_id", "order_id") and v is not None else v for k, v in zip(keys, vals)]
                    con.execute("INSERT OR REPLACE INTO %s(%s) VALUES(%s)" % (t, ",".join(keys), ",".join("?" * len(keys))),
                                vals)
        self.load_settings()

    # ---- per-perfume parameters (own value or the default)
    def par(self, p, key):
        v = p[key] if key in p.keys() else None
        return float(v) if v not in (None, "") else float(self.settings[key])

    def potential(self, p):
        """grams of edged perfume if all oil were edged now (ready-packed bottles included)"""
        return (p["edged"] or 0) + (p["oil"] or 0) * (1 + self.par(p, "alcohol_ratio")) + self.ready_grams(p)

    def ready_grams(self, p):
        """grams of perfume inside the ready-packed bottles of one perfume"""
        keys = p.keys() if hasattr(p, "keys") else ()
        g = 0.0
        for k, vol, body in READY_SIZES:
            n = p["r_" + k] if ("r_" + k) in keys else 0
            if n:
                g += float(n) * self.usage(p, vol, body)
        return g

    def usage(self, p, volume, body):
        """grams of edged perfume used by one bottle"""
        if body or volume in (80, 150):
            return self.par(p, "body80" if volume == 80 else "body150")
        return float(volume) * self.par(p, "density")

    # ---- seed
    def seed_auto_tags(self):
        if self.settings.get("auto_tags_seeded"):
            return
        with self.tx("ساخت تگ‌های خودکار نمونه") as con:
            for name, color, field, op, val in (("رو به اتمام", "#B3261E", "potential", "<", 150.0),
                                                ("موجودی زیاد", "#2E7D46", "potential", ">", 1000.0)):
                con.execute("INSERT OR IGNORE INTO tags(id, name, color, multiplier, notes, rule_field, rule_op, rule_value) "
                            "VALUES(?,?,?,?,?,?,?,?)", (new_id(), name, color, 1.0, "تگ خودکار (نمونه)", field, op, val))
            con.execute("INSERT OR REPLACE INTO settings(key, value) VALUES('auto_tags_seeded', '1')")
        self.load_settings()

    def seed_materials(self):
        if self.settings.get("materials_seeded"):
            return
        with self.tx("ساخت کالای «الکل» در مواد اولیه") as con:
            con.execute("INSERT OR IGNORE INTO materials(id, name, unit, stock, is_alcohol, active, notes) VALUES(?,?,?,?,?,?,?)",
                        (new_id(), "الکل", "گرم", 0, 1, 1, "موقع ادج خودکار کم می‌شود"))
            con.execute("INSERT OR REPLACE INTO settings(key, value) VALUES('materials_seeded', '1')")
        self.load_settings()

    def seed_from_labels(self):
        if self.one("SELECT COUNT(*) c FROM perfumes")["c"]:
            return 0
        data = L.perfume_data() if hasattr(L, "perfume_data") else {}
        with self.tx("اضافه شدن %d عطر از لیست برنامه‌ی لیبل" % len(data)) as con:
            for code, d in data.items():
                con.execute("INSERT OR IGNORE INTO perfumes(code, name, brand) VALUES(?,?,?)",
                            (str(code), d.get("name", ""), d.get("brand", "")))
            for name, color, mult, note in (("پرفروش", "#2E7D46", 1.5, "بیشتر از بقیه سفارش داده شود"),
                                             ("متریال گران", "#B3261E", 0.7, "مواد اولیه گران؛ محتاط‌تر سفارش شود"),
                                             ("کم‌فروش", "#8C8178", 0.5, "")):
                con.execute("INSERT OR IGNORE INTO tags(id, name, color, multiplier, notes) VALUES(?,?,?,?,?)",
                            (new_id(), name, color, mult, note))
        return len(data)


_UPD_PERF = re.compile(r"^\s*UPDATE\s+perfumes\s+SET\s+(.*?)\s+WHERE\s+code\s*=\s*\?\s*$", re.I | re.S)
_INS_PERF = re.compile(r"^\s*INSERT\s+(?:OR\s+\w+\s+)?INTO\s+perfumes\s*\(([^)]*)\)\s*VALUES\s*\(([^)]*)\)\s*$", re.I | re.S)


def _perfume_fields(sql, args):
    """(code, {column: value}) for the simple perfume INSERT / UPDATE statements of the journal, else None"""
    m = _UPD_PERF.match(sql)
    if m:
        cols = [c.strip() for c in m.group(1).split(",")]
        if not all(re.fullmatch(r"\w+\s*=\s*\?", c) for c in cols) or len(args) != len(cols) + 1:
            return None
        return str(args[-1]), {c.split("=")[0].strip(): v for c, v in zip(cols, args)}
    m = _INS_PERF.match(sql)
    if m:
        cols = [c.strip() for c in m.group(1).split(",")]
        if m.group(2).count("?") != len(cols) or len(args) != len(cols) or "code" not in cols:
            return None
        d = dict(zip(cols, args))
        return str(d["code"]), d
    return None


def repair_import_names(db):
    """
    Up to version 3.5 the «قیمت خرید» and «انبارگردانی» Excel files had «brand + name» in their name column and
    reading them back renamed the perfume to it (Dior SAVAGE -> «Dior SAVAGE», shown as «Dior Dior SAVAGE»).
    Puts back the name a perfume had before such an import, unless the name was changed again by hand since.
    """
    names, brands, bad = {}, {}, {}
    for r in getattr(db, "recs", ()):
        is_import = (r.get("desc") or "").startswith("ورود اکسل موجودی")
        for op in r.get("ops", []):
            try:
                pf = _perfume_fields(op[0], op[1])
            except Exception:
                pf = None
            if not pf:
                continue
            code, d = pf
            if "name" in d:
                new, old = d["name"] or "", names.get(code)
                br = (d["brand"] if "brand" in d else brands.get(code)) or ""
                if is_import and old and br and new == ("%s %s" % (br, old)).strip() and new != old:
                    bad[code] = (new, bad[code][1] if code in bad else old)
                elif new != old:
                    bad.pop(code, None)        # renamed by hand afterwards: keep that
                names[code] = new
            if "brand" in d:
                brands[code] = d["brand"] or ""
    fix = []
    for code, (wrong, good) in bad.items():
        cur = db.one("SELECT name FROM perfumes WHERE code=?", (code,))
        if cur and (cur["name"] or "") == wrong:
            fix.append((good, code))
    if fix:
        with db.tx("درست کردن اسم %d عطر (اسم عوض‌شده با فایل اکسل قیمت/انبارگردانی)" % len(fix)) as con:
            for good, code in fix:
                con.execute("UPDATE perfumes SET name=? WHERE code=?", (good, code))
    return len(fix)


class _Tx:
    """BEGIN ... COMMIT on the in-memory database; the writes are also appended to this computer's journal."""

    def __init__(self, db, desc=""):
        self.db = db
        self.desc = desc
        self.ops = []

    def __enter__(self):
        self.db.con.execute("BEGIN")
        return self

    def execute(self, sql, args=()):
        cur = self.db.con.execute(sql, args)
        if not sql.lstrip().upper().startswith("SELECT"):
            self.ops.append([sql, list(args)])
        return cur

    def executemany(self, sql, seq):
        for a in seq:
            self.execute(sql, a)

    def __exit__(self, et, ev, tb):
        if et is None:
            try:
                if self.ops:
                    if not os.path.isdir(self.db.folder):
                        raise FolderMissing(self.db.folder)
                    self.db._append(self.ops, self.desc)
            except Exception as e:
                self.db.con.execute("ROLLBACK")
                raise SaveError(str(e))
            self.db.con.execute("COMMIT")
        else:
            self.db.con.execute("ROLLBACK")
        return False


# --------------------------------------------------------------------------- domain helpers
RULE_FIELDS = (("edged", "موجودی ادج‌شده"), ("oil", "موجودی اویل"), ("potential", "کل اگر ادج شود"),
               ("price", "آخرین قیمت خرید"), ("sales", "فروش دوره‌ی اخیر (گرم)"),
               ("days", "روز تا اتمام"))
RULE_FIELD_NAME = dict(RULE_FIELDS)
RULE_FIELD_CODE = {v: k for k, v in RULE_FIELDS}
RULE_OPS = (("<", "کمتر از"), (">", "بیشتر از"))
RULE_OP_NAME = dict(RULE_OPS)
RULE_OP_CODE = {v: k for k, v in RULE_OPS}
MANUAL_RULE = "دستی (بدون قانون)"


def is_auto(t):
    return bool(t["rule_field"]) and t["rule_value"] is not None


def rule_text(t):
    if not is_auto(t):
        return "دستی"
    unit = {"price": "", "days": " روز"}.get(t["rule_field"], " گرم")
    val = fmt_money(t["rule_value"]) if t["rule_field"] == "price" else fmt_g(t["rule_value"])
    return "%s %s %s%s" % (RULE_FIELD_NAME.get(t["rule_field"], t["rule_field"]),
                           RULE_OP_NAME.get(t["rule_op"], "بیشتر از"), val, unit)


def rule_match(t, values):
    v = values.get(t["rule_field"])
    if v is None:
        return False
    return v < t["rule_value"] if t["rule_op"] == "<" else v > t["rule_value"]


def sales_stats(db):
    """grams of edged perfume sold per perfume in the last N days (sales minus returns), and the span used"""
    n = max(7.0, float(db.settings.get("velocity_days") or 60))
    since = (datetime.datetime.now() - datetime.timedelta(days=n)).strftime("%Y-%m-%d %H:%M:%S")
    first = db.one("SELECT MIN(m.ts) t FROM movements m JOIN batches b ON b.id=m.batch "
                   "WHERE b.undone=0 AND COALESCE(m.undone,0)=0 AND m.kind IN ('sale_site','sale_shop','sale_manual')")
    span = n
    if first and first["t"]:
        try:
            age = (datetime.datetime.now() - datetime.datetime.strptime(first["t"][:19], "%Y-%m-%d %H:%M:%S")).days + 1
            span = max(7.0, min(n, float(age)))
        except ValueError:
            pass
    grams, bottles = {}, {}
    for r in db.q("SELECT m.code, SUM(-m.edged) g, SUM(CASE WHEN m.kind='return' THEN -m.qty ELSE m.qty END) q "
                  "FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 "
                  "AND COALESCE(m.undone,0)=0 AND m.kind IN ('sale_site','sale_shop','sale_manual','return') "
                  "AND m.ts >= ? GROUP BY m.code", (since,)):
        grams[r["code"]] = r["g"] or 0
        bottles[r["code"]] = r["q"] or 0
    # sales taken from ready-packed bottles move no grams; count their perfume too
    perf = None
    for r in db.q("SELECT m.code, m.qty, m.volume, m.rsize, m.kind FROM movements m JOIN batches b ON b.id=m.batch "
                  "WHERE b.undone=0 AND COALESCE(m.undone,0)=0 AND COALESCE(m.ready,0)<>0 "
                  "AND m.kind IN ('sale_site','sale_shop','sale_manual','return') AND m.ts >= ?", (since,)):
        if perf is None:
            perf = {p["code"]: p for p in db.q("SELECT * FROM perfumes")}
        p = perf.get(r["code"])
        sz = {k: (v, b) for k, v, b in READY_SIZES}.get(r["rsize"])
        if p is None or sz is None:
            continue
        g = db.usage(p, sz[0], sz[1]) * (r["qty"] or 0) * (-1 if r["kind"] == "return" else 1)
        grams[r["code"]] = grams.get(r["code"], 0) + g
    return grams, bottles, span, first is not None and first["t"] is not None


def on_order(db):
    """open purchase orders: item -> quantity still to arrive"""
    out = {}
    for r in db.q("SELECT l.item, SUM(MAX(l.qty - COALESCE(l.received,0), 0)) q FROM order_lines l "
                  "JOIN orders o ON o.id=l.order_id WHERE o.status='open' GROUP BY l.item"):
        out[r["item"]] = r["q"] or 0
    return out


def perfume_rows(db, include_inactive=True):
    """All perfumes with supplier name, tags, last prices and computed numbers."""
    sup = {r["id"]: r for r in db.q("SELECT * FROM suppliers")}
    tags = {r["id"]: r for r in db.q("SELECT * FROM tags")}
    auto = sorted([t for t in tags.values() if is_auto(t)], key=lambda t: t["name"])
    ptags = {}
    for r in db.q("SELECT code, tag_id FROM perfume_tags"):
        if r["tag_id"] in tags and not is_auto(tags[r["tag_id"]]):
            ptags.setdefault(r["code"], []).append(tags[r["tag_id"]])
    prices = {}
    for r in db.q("SELECT * FROM prices ORDER BY date, id"):
        prices.setdefault(r["code"], []).append(r)
    sold, bottles, span, have_sales = sales_stats(db)
    # shop testers are real daily use too (for days-left and ordering), but not «sales»
    since_t = (datetime.datetime.now() - datetime.timedelta(days=span)).strftime("%Y-%m-%d %H:%M:%S")
    tester_g = {r["code"]: r["g"] or 0 for r in db.q(
        "SELECT m.code, SUM(-m.edged) g FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 "
        "AND COALESCE(m.undone,0)=0 AND m.kind='tester' AND m.ts >= ? GROUP BY m.code", (since_t,))}
    ordered = on_order(db)
    st = db.settings
    method = st.get("method") or "sales"
    step = st["round_to"] or 1
    out = []
    for p in db.q("SELECT * FROM perfumes" + ("" if include_inactive else " WHERE active=1")):
        d = dict(p)
        d["active"] = p["active"] is None or int(p["active"]) == 1
        d["supplier"] = sup[p["supplier_id"]]["name"] if p["supplier_id"] in sup else ""
        d["supplier_row"] = sup.get(p["supplier_id"])
        d["prices"] = prices.get(p["code"], [])
        d["potential"] = db.potential(p)
        d["ratio"] = db.par(p, "alcohol_ratio")
        d["sold"] = sold.get(p["code"], 0.0)
        d["bottles"] = bottles.get(p["code"], 0)
        d["daily"] = max(0.0, d["sold"] + tester_g.get(p["code"], 0.0)) / span
        d["days_left"] = (max(0.0, d["potential"]) / d["daily"]) if d["daily"] > 0 else None
        d["on_order"] = ordered.get(p["code"], 0.0)
        last = d["prices"][-1]["price"] if d["prices"] else None
        d["value"] = ((p["oil"] or 0) + max(0.0, p["edged"] or 0) / (1 + d["ratio"])) * last if last else 0.0
        vals = {"edged": p["edged"] or 0, "oil": p["oil"] or 0, "potential": d["potential"], "price": last,
                "sales": d["sold"], "days": d["days_left"]}
        d["tags"] = [t for t in auto if rule_match(t, vals)] + sorted(ptags.get(p["code"], []), key=lambda t: t["name"])
        mult = max([t["multiplier"] or 1 for t in d["tags"]] or [1.0])
        d["mult"] = mult
        lead = num(d["supplier_row"]["lead_days"]) if d["supplier_row"] and d["supplier_row"]["lead_days"] else None
        d["lead"] = lead if lead is not None else float(st.get("lead_days") or 14)
        have_own_target = p["target"] not in (None, "")
        if not d["active"]:
            target = 0.0
        elif method == "sales" and not have_own_target:
            target = d["daily"] * (d["lead"] + float(st.get("cover_days") or 30)) * mult
        else:
            target = db.par(p, "target") * mult
        d["target_eff"] = target
        need = target - d["potential"] - d["on_order"] * (1 + d["ratio"])
        d["suggest"] = 0 if need <= 0 else math.ceil(need / (1 + d["ratio"]) / step) * step
        d["span"] = span
        out.append(d)
    return out


def material_rows(db):
    sup = {r["id"]: r["name"] for r in db.q("SELECT id, name FROM suppliers")}
    prices = {}
    for r in db.q("SELECT * FROM prices WHERE code LIKE 'M:%' ORDER BY date, id"):
        prices.setdefault(r["code"][2:], []).append(r)
    ordered = on_order(db)
    out = []
    for m in db.q("SELECT * FROM materials ORDER BY name"):
        d = dict(m)
        d["supplier"] = sup.get(m["supplier_id"], "")
        d["prices"] = prices.get(m["id"], [])
        d["on_order"] = ordered.get("M:" + m["id"], 0.0)
        d["is_low"] = m["low"] is not None and (m["stock"] or 0) < m["low"]
        out.append(d)
    return out


SIZE_KEYS = (("10", "۱۰ میل"), ("30", "۳۰ میل"), ("50", "۵۰ میل"), ("100", "۱۰۰ میل"),
             ("b80", "بادی ۸۰"), ("b150", "بادی ۱۵۰"))
READY_SIZES = (("10", 10, False), ("30", 30, False), ("50", 50, False), ("100", 100, False),
               ("b80", 80, True), ("b150", 150, True))
SIZE_NAME = dict(SIZE_KEYS)


def ready_counts(p):
    """{'30': 2, '10': 3} — ready-packed bottles of one perfume row"""
    keys = p.keys() if hasattr(p, "keys") else ()
    out = {}
    for k, _, _ in READY_SIZES:
        n = p["r_" + k] if ("r_" + k) in keys else 0
        if n:
            out[k] = n
    return out


SIZE_SHORT = {"10": "۱۰م", "30": "۳۰م", "50": "۵۰م", "100": "۱۰۰م", "b80": "بادی۸۰", "b150": "بادی۱۵۰"}


def ready_text(p, short=False):
    """'۳۰ میل ×۲ · ۱۰ میل ×۳'  (short: '۳۰م×۲  ۱۰م×۳')"""
    rc = ready_counts(p)
    if not rc:
        return ""
    if short:
        return "  ".join("%s×%s" % (SIZE_SHORT[k], fmt_g(n)) for k, n in rc.items())
    return " · ".join("%s ×%s" % (SIZE_NAME[k], fmt_g(n)) for k, n in rc.items())


def ready_key_ok(k):
    return k in {x for x, _, _ in READY_SIZES}


def size_key(volume, body):
    if body or volume in (80, 150):
        return "b150" if volume == 150 else "b80"
    return {10: "10", 30: "30", 50: "50", 100: "100"}.get(volume)


def code_key(code):
    m = re.match(r"\d+", str(code))
    return (int(m.group()) if m else 10 ** 9, str(code))


def price_trend(prices, n=4):
    """'1405/06/01: 1,200 → 1405/08/20: 1,500 (+25%)'"""
    if not prices:
        return ""
    ps = prices[-n:]
    s = " → ".join("%s: %s" % (jdate(p["date"]), fmt_money(p["price"])) for p in ps)
    if len(prices) > 1 and prices[-2]["price"]:
        ch = (prices[-1]["price"] - prices[-2]["price"]) / prices[-2]["price"] * 100
        s += "  (%+.0f%%)" % ch
    return s


def file_hash(path):
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def computer_name():
    import platform
    n = os.environ.get("COMPUTERNAME") or platform.node() or os.environ.get("HOSTNAME") or ""
    return re.sub(r"\.local$", "", n)


# --------------------------------------------------------------------------- reading files
def read_table(path):
    """rows (lists) of the first sheet of an xlsx/xls/csv file"""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        return [list(r) for r in ws.iter_rows(values_only=True)]
    if ext == ".xls":
        import xlrd
        sh = xlrd.open_workbook(path).sheet_by_index(0)
        return [sh.row_values(i) for i in range(sh.nrows)]
    import csv
    with open(path, "r", encoding="utf-8-sig") as f:
        return [r for r in csv.reader(f)]


def find_header(rows, must):
    """index of the first row containing all words in `must` and a {header: col} map"""
    for i, r in enumerate(rows[:30]):
        cells = [str(c or "").strip() for c in r]
        if all(any(m == c or m in c for c in cells) for m in must):
            return i, {c: j for j, c in enumerate(cells) if c}
    return None, {}


def col(hmap, *names):
    for n in names:
        if n in hmap:
            return hmap[n]
    for n in names:
        for h, j in hmap.items():
            if n in h:
                return j
    return None


def _sale_type(typ):
    """+1 sale, -1 return, 0 not a stock movement (pro-forma, order, cancelled …)"""
    t = (typ or "").replace("‌", " ").strip()
    if not t:
        return 1
    if any(w in t for w in ("پیش", "سفارش", "لغو", "ابطال", "باطل", "حذف", "پیشنهاد")):
        return 0
    if "برگشت" in t or "مرجوع" in t:
        return -1
    if "فروش" in t or "فاکتور" in t:
        return 1
    return 0


NON_PERFUME = re.compile(r"دیفیوزر|خوشبو\s*کننده|ریفیل|عطر\s*خودرو|بسته\s*تستر|کیف\s*پول|جعبه|ساک|کارت\s*هدیه|"
                         r"wallet|topup|diffuser|refill", re.I)


def _norm_en(t):
    t = (t or "").lower()
    t = re.sub(r"body\s*splash|body\s*cologne|eau de parfum|eau de toilette|parfum|edp|edt", " ", t)
    return re.sub(r"[^a-z0-9]+", "", t)


def match_by_name(name, perfumes):
    """the perfume whose (brand +) name appears in the English part of a sales item name; None if unsure"""
    parts = re.findall(r"[A-Za-z][A-Za-z0-9'’&.\- ]{2,}", name or "")
    en = _norm_en(" ".join(parts))
    en_tail = re.sub(r"(10|30|50|100)$", "", en)
    if len(en) < 4:
        return None
    best, score, tie = None, 0, False
    for p in perfumes:
        n = _norm_en(p.get("name"))
        if len(n) < 3:
            continue
        b = _norm_en(p.get("brand"))
        sc = 0
        if b and (b + n) in en:
            sc = 100 + len(n)
        elif n in en or n == en_tail:
            sc = len(n) + (20 if b and b[:5] in en else 0)
        if sc > score:
            best, score, tie = p, sc, False
        elif sc and sc == score and p is not best:
            tie = True
    if not best or tie or score < 5:
        return None
    return best


def name_key(name):
    return re.sub(r"\s+", " ", (name or "").replace("\u200c", " ")).strip().lower()


def parse_shop_sales(path):
    """Shop (حضوری) export: rows with type, invoice number, code like '541-50', quantity, Jalali date."""
    rows = read_table(path)
    hi, h = find_header(rows, ["کد", "تعداد"])
    if hi is None:
        raise ValueError("ستون‌های «کد» و «تعداد» در فایل پیدا نشد.")
    c_code, c_qty = col(h, "کد"), col(h, "تعداد")
    c_type, c_name, c_date, c_no = col(h, "نوع"), col(h, "کالا"), col(h, "تاریخ"), col(h, "شماره")
    c_id, c_cust, c_state = col(h, "شناسه"), col(h, "مشتری"), col(h, "وضعیت")
    out, seen = [], {}
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        if not r or c_code is None or c_code >= len(r):
            continue
        g = lambda c: (r[c] if c is not None and c < len(r) else None)
        raw = str(g(c_code) or "").strip()
        if not raw:
            continue
        typ = str(g(c_type) or "").strip() if c_type is not None else "فروش"
        state = str(g(c_state) or "").strip()
        qty = num(g(c_qty), None) if c_qty is not None else 1.0
        code, vol, body_pref = raw, None, None
        name = str(g(c_name) or "")
        rawd = raw.translate(_DIGITS)
        mb = re.match(r"^\s*(BS|B)\s*[-_]?\s*([0-9]+)\s*$", rawd, re.I)
        m = re.match(r"^\s*([0-9A-Za-z]+)\s*[-_/]\s*([0-9]+)\s*$", rawd)
        if mb:
            # «B491» = big body cologne (150), «BS397» = small body cologne (80)
            code, body_pref = clean_code(mb.group(2)), True
            vol = 80 if mb.group(1).upper() == "BS" else 150
        elif m:
            code, vol = clean_code(m.group(1)), int(m.group(2))
        elif re.search(r"[\u0600-\u06FF]", rawd) and not re.fullmatch(r"[0-9\s]+", rawd):
            code = ""           # a text placeholder (e.g. «هزینه ارسال …46») — find the perfume by its name
        else:
            code = clean_code(raw)
        name_vol = None
        mv = re.search(r"([0-9]+)\s*(?:میلی|میل|ml)", name.translate(_DIGITS), re.I)
        if mv:
            name_vol = int(mv.group(1))
        elif not code:
            mt = re.search(r"[A-Za-z]\s*(10|30|50|100)\s*$", name.translate(_DIGITS))
            if mt:
                name_vol = int(mt.group(1))
        if vol is None:
            vol = name_vol
        body = body_pref or "بادی" in name or "body" in name.lower() or "اسپلش" in name
        sign = _sale_type(typ)
        if NON_PERFUME.search(name):
            sign, typ = 0, "کالای غیر عطر"
        if state and any(w in state for w in ("لغو", "ابطال", "باطل", "حذف")):
            sign = 0
        date_iso = parse_jdate(str(g(c_date) or "")) if c_date is not None else None
        inv = str(g(c_no) or "").strip()
        base = "shop|%s|%s|%s|%s|%s|%s" % (str(g(c_id) or "").strip(), inv, raw, qty, (date_iso or "")[:10], sign)
        seen[base] = seen.get(base, 0) + 1
        out.append(dict(line=i, code=code, raw=raw, volume=vol, name_vol=name_vol, qty=qty, body=body, sign=sign,
                        kind_text=typ + ((" / " + state) if state else ""), name=name, ref=inv,
                        customer=str(g(c_cust) or "").strip(), date=date_iso, key="%s#%d" % (base, seen[base])))
    return out


def parse_site_sales(path):
    items, n = L.parse_order_pdf(path)
    out = []
    for i, it in enumerate(items, 1):
        out.append(dict(line=it.get("row", i), code=clean_code(it["code"]), raw=str(it["code"]), volume=it.get("volume"),
                        name_vol=None, qty=float(it.get("qty") or 1), body=bool(it.get("body")), sign=1,
                        kind_text="فروش سایت", name=it.get("english") or it.get("text", "")[:60], ref="", customer="",
                        date=None, key=None))
    return out, n


def content_sig(rows):
    """order-independent fingerprint of a sales file's content (for files without invoice numbers)"""
    items = sorted("%s|%s|%s|%s" % (r["code"], r["volume"], r["qty"], int(bool(r["body"]))) for r in rows)
    return hashlib.sha1("\n".join(items).encode("utf-8")).hexdigest()


# --------------------------------------------------------------------------- Google Drive sync status
_DRIVE_PROC = {"t": None, "v": None}


def drive_app_running(force=False):
    """True/False if we can tell whether Google Drive for desktop is running, None if unknown."""
    now = datetime.datetime.now()
    if not force and _DRIVE_PROC["t"] and (now - _DRIVE_PROC["t"]).seconds < 25:
        return _DRIVE_PROC["v"]
    v = None
    try:
        import subprocess
        if L.IS_WIN:
            out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq GoogleDriveFS.exe", "/NH"], capture_output=True,
                                 text=True, timeout=8, creationflags=0x08000000).stdout
            v = "googledrivefs.exe" in out.lower()
        elif IS_MAC:
            v = subprocess.run(["pgrep", "-f", "Google Drive"], capture_output=True, timeout=8).returncode == 0
    except Exception:
        v = None
    _DRIVE_PROC.update(t=now, v=v)
    return v


def in_google_drive(folder):
    f = os.path.abspath(folder or "")
    low = f.lower().replace("\\", "/")
    if any(k in low for k in ("google drive", "googledrive", "/my drive", "/cloudstorage/google", "drivefs",
                              "shared drives", "shortcut-targets-by-id")):
        return True
    if L.IS_WIN:
        try:
            import ctypes
            root = os.path.splitdrive(f)[0] + "\\"
            buf = ctypes.create_unicode_buffer(261)
            if ctypes.windll.kernel32.GetVolumeInformationW(root, buf, 261, None, None, None, None, 0):
                return "google" in buf.value.lower()
        except Exception:
            pass
    return False


def computers(db):
    """latest activity per computer, from everybody's journal records"""
    by = {}
    for e in db.log:
        d = by.setdefault(e["pc"], {"pc": e["pc"], "user": e["user"], "who": e["who"], "n": 0, "t": 0, "ts": ""})
        d["n"] += 1
        if e["t"] >= d["t"]:
            d.update(t=e["t"], ts=e["ts"], user=e["user"] or d["user"], who=e["who"] or d["who"])
    for f in journal_files(db.folder):
        n = os.path.basename(f)
        pc = n[len("journal-"):].split(".jsonl")[0].split(" (")[0]
        if pc not in by:
            by[pc] = {"pc": pc, "user": "", "who": "", "n": 0, "t": 0, "ts": ""}
    return sorted(by.values(), key=lambda d: -d["t"])


def sync_state(db, force=False):
    now = datetime.datetime.now()
    t = now.strftime("%H:%M:%S")
    st = {"checked": t, "reachable": False, "drive": False, "app": None}
    try:
        st["reachable"] = os.path.isdir(db.folder) and os.access(db.folder, os.W_OK)
    except OSError:
        pass
    st["drive"] = in_google_drive(db.folder)
    st["app"] = drive_app_running(force) if st["drive"] else None
    recent = db.last_write and (now - db.last_write).total_seconds() < 45
    st["offline"] = _NET["ok"] is False
    if st["offline"] and st["reachable"]:
        c, fg, txt = "#B3261E", P["err"], "اینترنت وصل نیست؛ کارها ذخیره و بعداً همگام می‌شوند"
    elif not st["reachable"]:
        c, fg, txt = "#B3261E", P["err"], "پوشه‌ی داده در دسترس نیست — تغییرات ذخیره نمی‌شود"
    elif not st["drive"]:
        c, fg, txt = "#8C8178", P["muted"], "فقط روی همین کامپیوتر (پوشه در Google Drive نیست)"
    elif st["app"] is False:
        c, fg, txt = "#B3261E", P["err"], "Google Drive باز نیست — همگام نمی‌شود"
    elif db.partial:
        c, fg, txt = "#E0A100", P["amb"], "در حال دریافت تغییرات از Google Drive…"
    elif recent:
        c, fg, txt = "#E0A100", P["amb"], "در حال ارسال تغییرات به Google Drive…"
    else:
        c, fg, txt = "#2E7D46", P["ok"], "همگام با Google Drive"
    st.update(color=c, fg=fg, text="%s   ·   %d کامپیوتر   ·   آخرین بررسی %s" % (
        txt, max(1, len(computers(db))), db.loaded_at.strftime("%H:%M:%S") if getattr(db, "loaded_at", None) else t),
        status=txt)
    return st


# --------------------------------------------------------------------------- coloured tag chips
def _hex_rgb(c, default=(184, 115, 51)):
    try:
        c = (c or "").strip().lstrip("#")
        if len(c) == 3:
            c = "".join(ch * 2 for ch in c)
        return tuple(int(c[i:i + 2], 16) for i in (0, 2, 4))
    except (ValueError, TypeError):
        return default


def tag_color(t):
    c = (t["color"] if t else "") or ""
    return "#%02X%02X%02X" % _hex_rgb(c)


class ChipRenderer:
    """
    Draws tag names as coloured rounded chips into a PNG (for the Treeview's image column).
    Persian text is shaped with HarfBuzz and the glyph outlines are filled with Pillow, so it
    looks right on Windows and macOS without any system text-layout support.
    """
    SS = 4   # supersampling

    def __init__(self, height=22):
        import uharfbuzz as hb
        from fontTools.ttLib import TTFont
        from PIL import Image, ImageDraw, ImageChops  # noqa: F401
        fdir = os.path.join(L.resource_dir(), "fonts")
        path = next((os.path.join(fdir, n) for n in ("Vazirmatn-Bold.ttf", "Vazirmatn-Regular.ttf")
                     if os.path.exists(os.path.join(fdir, n))), None)
        if not path:
            raise RuntimeError("font not found")
        with open(path, "rb") as f:
            data = f.read()
        self.hb = hb
        self.face = hb.Face(data)
        self.font = hb.Font(self.face)
        self.tt = TTFont(path)
        self.gs = self.tt.getGlyphSet()
        self.upem = self.tt["head"].unitsPerEm
        self.names = self.tt.getGlyphOrder()
        self.h = height
        self.cache = {}

    def _text(self, text, px, rgb):
        """RGBA image of `text`, glyph em-size `px` (final pixels)."""
        from PIL import Image, ImageDraw, ImageChops
        from fontTools.pens.basePen import BasePen
        SS = self.SS
        # simple bidi: Latin/digit runs inside Persian text keep their own order; runs are laid out right-to-left
        runs = [m.group(0) for m in re.finditer(r"[A-Za-z0-9][A-Za-z0-9.,%+\-_/&()]*(?:\s+[A-Za-z0-9][A-Za-z0-9.,%+\-_/&()]*)*|[^A-Za-z0-9]+", text)]
        if any("\u0600" <= ch <= "\u06FF" for ch in text):
            runs = runs[::-1]
        glyphs = []
        for run in runs:
            buf = self.hb.Buffer()
            buf.add_str(run)
            buf.guess_segment_properties()
            if re.match(r"[A-Za-z0-9]", run):
                buf.direction = "ltr"
            self.hb.shape(self.font, buf, {})
            glyphs += list(zip(buf.glyph_infos, buf.glyph_positions))
        sc = px * SS / self.upem
        contours = []

        class Pen(BasePen):
            def __init__(pen, gs, dx):
                super().__init__(gs)
                pen.dx = dx
                pen.cur = []

            def _pt(pen, p):
                return ((p[0] + pen.dx) * sc, p[1] * sc)

            def _moveTo(pen, p):
                pen.cur = [pen._pt(p)]

            def _lineTo(pen, p):
                pen.cur.append(pen._pt(p))

            def _curveToOne(pen, p1, p2, p3):
                p0 = pen._getCurrentPoint()
                for i in range(1, 9):
                    t = i / 8.0
                    mt = 1 - t
                    x = mt ** 3 * p0[0] + 3 * mt * mt * t * p1[0] + 3 * mt * t * t * p2[0] + t ** 3 * p3[0]
                    y = mt ** 3 * p0[1] + 3 * mt * mt * t * p1[1] + 3 * mt * t * t * p2[1] + t ** 3 * p3[1]
                    pen.cur.append(pen._pt((x, y)))

            def _qCurveToOne(pen, p1, p2):
                p0 = pen._getCurrentPoint()
                for i in range(1, 7):
                    t = i / 6.0
                    mt = 1 - t
                    x = mt * mt * p0[0] + 2 * mt * t * p1[0] + t * t * p2[0]
                    y = mt * mt * p0[1] + 2 * mt * t * p1[1] + t * t * p2[1]
                    pen.cur.append(pen._pt((x, y)))

            def _closePath(pen):
                if len(pen.cur) > 2:
                    contours.append(pen.cur)
                pen.cur = []

            _endPath = _closePath

        x = 0
        for info, pos in glyphs:
            name = self.names[info.codepoint]
            pen = Pen(self.gs, x + pos.x_offset)
            if pos.y_offset:
                pen.dx = x + pos.x_offset
            self.gs[name].draw(pen)
            x += pos.x_advance
        width = max(1, int(x * sc) + SS)
        asc, desc = 1.05 * px * SS, 0.45 * px * SS
        H = int(asc + desc) + SS
        mask = Image.new("1", (width, H), 0)
        for c in contours:
            tmp = Image.new("1", (width, H), 0)
            ImageDraw.Draw(tmp).polygon([(px_, asc - py_) for px_, py_ in c], fill=1)
            mask = ImageChops.logical_xor(mask, tmp)
        alpha = mask.convert("L").resize((max(1, width // SS), max(1, H // SS)), Image.LANCZOS)
        img = Image.new("RGBA", alpha.size, rgb + (0,))
        img.putalpha(alpha)
        return img

    def chip(self, name, color):
        from PIL import Image, ImageDraw
        key = (name, color)
        if key in self.cache:
            return self.cache[key]
        rgb = _hex_rgb(color)
        lum = 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]
        fg = (255, 255, 255) if lum < 165 else (62, 62, 62)
        txt = self._text(name, int(self.h * 0.62), fg)
        padx = int(self.h * 0.45)
        w, h = txt.width + 2 * padx, self.h
        SS = self.SS
        big = Image.new("RGBA", (w * SS, h * SS), (0, 0, 0, 0))
        ImageDraw.Draw(big).rounded_rectangle((0, 0, w * SS - 1, h * SS - 1), radius=h * SS // 2, fill=rgb + (255,))
        img = big.resize((w, h), Image.LANCZOS)
        img.alpha_composite(txt, (padx, max(0, (h - txt.height) // 2 + 1)))
        self.cache[key] = img
        return img

    def strip(self, tags, max_w=None, gap=4):
        """one PNG (bytes) with chips right-to-left; None if no tags"""
        from PIL import Image
        import io
        if not tags:
            return None
        chips = [self.chip(t["name"], tag_color(t)) for t in tags]
        w = sum(c.width for c in chips) + gap * (len(chips) - 1)
        out = Image.new("RGBA", (max(1, w), self.h), (0, 0, 0, 0))
        x = w
        for c in chips:                       # first tag on the right
            x -= c.width
            out.alpha_composite(c, (x, 0))
            x -= gap
        b = io.BytesIO()
        out.save(b, "PNG")
        return b.getvalue()


# =========================================================================== GUI
def bigger_fonts(root, F, step=1):
    """the whole app one (or more) point bigger: easier to read for long work"""
    step = int(step or 0)
    if not step:
        return F
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont", "TkCaptionFont"):
        try:
            f = tkfont.nametofont(name)
            f.configure(size=int(f.cget("size")) + step)
        except tk.TclError:
            pass
    return {k: (v[0], v[1] + step) + tuple(v[2:]) for k, v in F.items()}


# --------------------------------------------------------------------------- look (version 3.6)
ZEBRA = "#FBF7F2"            # every second table row
SELECT_BG = "#F2DFC9"        # selected table row


def _chevron_png(w, h, color, lw):
    import io
    from PIL import Image, ImageDraw
    k = 4
    im = Image.new("RGBA", (w * k, h * k), (0, 0, 0, 0))
    cx, cy, a = w * k / 2, h * k / 2, w * k * 0.22
    ImageDraw.Draw(im).line([(cx - a, cy - a / 2), (cx, cy + a / 2), (cx + a, cy - a / 2)], fill=color,
                            width=max(1, int(lw * k)), joint="curve")
    im = im.resize((w, h), Image.LANCZOS)
    b = io.BytesIO()
    im.save(b, "PNG")
    return b.getvalue()


def _round_png(w, h, r, fill, border, bw=1.0):
    """PNG bytes of a rounded rectangle (drawn 4× larger and scaled down: smooth corners)"""
    import io
    from PIL import Image, ImageDraw
    k = 4
    im = Image.new("RGBA", (w * k, h * k), (0, 0, 0, 0))
    ImageDraw.Draw(im).rounded_rectangle((0, 0, w * k - 1, h * k - 1), r * k, fill=fill, outline=border,
                                         width=max(1, int(round(bw * k))))
    im = im.resize((w, h), Image.LANCZOS)
    b = io.BytesIO()
    im.save(b, "PNG")
    return b.getvalue()


class ZebraTree(ttk.Treeview):
    """Treeview with soft alternating rows (only rows without their own background colour)"""

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self._bg_tags = set()
        try:
            super().tag_configure("_z", background=ZEBRA)
        except tk.TclError:
            pass

    def tag_configure(self, tagname, option=None, **kw):
        if kw.get("background"):
            self._bg_tags.add(tagname)
        return super().tag_configure(tagname, option, **kw)

    def insert(self, parent, index, iid=None, **kw):
        if parent == "" and index == "end":
            try:
                n = len(self.get_children(""))
            except tk.TclError:
                n = 0
            tags = kw.get("tags", ())
            tags = (tags,) if isinstance(tags, str) else tuple(tags or ())
            if n % 2 and not (set(tags) & self._bg_tags):
                kw["tags"] = tags + ("_z",)
        return super().insert(parent, index, iid=iid, **kw)


def modern_theme(app, F):
    """version 3.6 look: rounded buttons and inputs, calmer tables. Falls back silently to the old look."""
    st = ttk.Style(app)
    W, C = P["white"], P["copper"]
    # framed boxes keep their soft border when they get the keyboard focus (was a black frame)
    for cls in ("Frame", "Canvas", "Label"):
        app.option_add("*%s.highlightColor" % cls, P["beige"])
    st.map("Treeview", background=[("selected", SELECT_BG)], foreground=[("selected", P["brown"])])
    st.configure("Treeview.Heading", background="#F4E9DD", foreground=P["brown"], padding=(8, 8), borderwidth=0,
                 relief="flat", lightcolor="#F4E9DD", darkcolor="#EADBCB")
    st.map("Treeview.Heading", background=[("active", "#EEDDCB")])
    st.configure("TNotebook.Tab", padding=(20, 9))
    st.configure("Muted.TLabel", foreground=P["muted"])
    ttk.Treeview = ZebraTree
    try:
        scale = max(1.0, app.winfo_fpixels("1i") / 96.0)
    except tk.TclError:
        scale = 1.0
    r = int(round(7 * scale))
    sz = 4 * r
    imgs = app._theme_imgs = {}

    def img(name, fill, border, bw=1.0):
        imgs[name] = tk.PhotoImage(master=app, data=_round_png(sz, sz, r, fill, border, bw * scale))
        return imgs[name]

    try:
        b = r + 2
        st.element_create("HS.Button.border", "image", img("b", W, "#E2D3C3"),
                          ("disabled", img("b_d", "#FBF8F5", "#EEE6DD")),
                          ("pressed", img("b_p", P["cream"], P["copper_soft"])),
                          ("active", img("b_a", "#FCF6EF", P["copper_soft"])),
                          border=b, padding=3, sticky="nsew")
        st.element_create("HS.Accent.border", "image", img("a", C, C),
                          ("disabled", img("a_d", P["copper_soft"], P["copper_soft"])),
                          ("pressed", img("a_p", P["copper_dark"], P["copper_dark"])),
                          ("active", img("a_a", P["copper_hover"], P["copper_hover"])),
                          border=b, padding=3, sticky="nsew")
        st.element_create("HS.Field.border", "image", img("f", W, "#E2D3C3"),
                          ("disabled", img("f_d", "#FAF6F1", "#EEE6DD")),
                          ("focus", img("f_f", W, C, 1.6)),
                          ("readonly", "active", img("f_a", "#FDFAF6", P["copper_soft"])),
                          border=b, padding=3, sticky="nsew")
        # slim scrollbars with a round thumb and no arrow buttons
        tw = int(round(10 * scale))
        th = tw * 3
        imgs["th"] = tk.PhotoImage(master=app, data=_round_png(tw, th, tw // 2 - 1, "#DCC9B5", "#DCC9B5"))
        imgs["th_a"] = tk.PhotoImage(master=app, data=_round_png(tw, th, tw // 2 - 1, P["copper_soft"], P["copper_soft"]))
        imgs["tw"] = tk.PhotoImage(master=app, data=_round_png(th, tw, tw // 2 - 1, "#DCC9B5", "#DCC9B5"))
        imgs["tw_a"] = tk.PhotoImage(master=app, data=_round_png(th, tw, tw // 2 - 1, P["copper_soft"], P["copper_soft"]))
        st.element_create("HS.vthumb", "image", imgs["th"], ("active", imgs["th_a"]), ("pressed", imgs["th_a"]),
                          border=(0, tw // 2, 0, tw // 2), sticky="ns", padding=0)
        st.element_create("HS.hthumb", "image", imgs["tw"], ("active", imgs["tw_a"]), ("pressed", imgs["tw_a"]),
                          border=(tw // 2, 0, tw // 2, 0), sticky="ew", padding=0)
        st.layout("Vertical.TScrollbar", [("Vertical.Scrollbar.trough", {"sticky": "ns", "children": [
            ("HS.vthumb", {"expand": 1, "sticky": "ns"})]})])
        st.layout("Horizontal.TScrollbar", [("Horizontal.Scrollbar.trough", {"sticky": "ew", "children": [
            ("HS.hthumb", {"expand": 1, "sticky": "ew"})]})])
        for o in ("Vertical", "Horizontal"):
            st.configure("%s.TScrollbar" % o, troughcolor=W, background=W, bordercolor=W, lightcolor=W, darkcolor=W,
                         width=tw + 6, arrowsize=0, gripcount=0)
            st.map("%s.TScrollbar" % o, background=[])
        aw = int(round(22 * scale))
        imgs["chev"] = tk.PhotoImage(master=app, data=_chevron_png(aw, aw, C, 1.7 * scale))
        imgs["chev_d"] = tk.PhotoImage(master=app, data=_chevron_png(aw, aw, P["beige"], 1.7 * scale))
        st.element_create("HS.Combo.arrow", "image", imgs["chev"], ("disabled", imgs["chev_d"]), sticky="", padding=0)
        inner = [("Button.padding", {"sticky": "nsew", "children": [("Button.label", {"sticky": "nsew"})]})]
        st.layout("TButton", [("HS.Button.border", {"sticky": "nsew", "children": inner})])
        st.layout("Accent.TButton", [("HS.Accent.border", {"sticky": "nsew", "children": inner})])
        st.layout("TEntry", [("HS.Field.border", {"sticky": "nsew", "children": [
            ("Entry.padding", {"sticky": "nsew", "children": [("Entry.textarea", {"sticky": "nsew"})]})]})])
        st.layout("TCombobox", [("HS.Field.border", {"sticky": "nsew", "children": [
            ("HS.Combo.arrow", {"side": "right", "sticky": "ns"}),
            ("Combobox.padding", {"sticky": "nsew", "children": [("Combobox.textarea", {"sticky": "nsew"})]})]})])
        # the corner colour comes from «background»: no state may paint it (hover/press colours are in the images)
        for sty in ("TButton", "Accent.TButton", "TEntry", "TCombobox"):
            st.map(sty, background=[], lightcolor=[], darkcolor=[], bordercolor=[])
            st.configure(sty, background=W)
        st.map("TCombobox", fieldbackground=[("readonly", W)], selectbackground=[("readonly", "focus", P["cream"]), ("readonly", W)],
               selectforeground=[("readonly", P["brown"])])
        st.configure("TButton", padding=(14, 6), relief="flat", borderwidth=0)
        st.configure("Small.TButton", padding=(10, 3))
        st.configure("Accent.TButton", padding=(18, 6))
        st.configure("Big.Accent.TButton", padding=(36, 11))
        st.configure("TEntry", padding=(8, 4))
        st.configure("TCombobox", padding=(8, 4))
    except tk.TclError:
        return            # old look stays
    # the round corners must show the colour of whatever the widget sits on
    made = {}

    def parent_bg(w):
        par = w.master
        try:
            return par.cget("background") if not isinstance(par, ttk.Widget) else \
                (st.lookup(par.cget("style") or par.winfo_class(), "background") or W)
        except tk.TclError:
            return W

    def on_map(e):
        w = e.widget
        if getattr(w, "_hs_bg", None) is not None or not isinstance(w, ttk.Widget):
            return
        try:
            base = w.cget("style") or w.winfo_class()
            bg = parent_bg(w)
            if not bg or not str(bg).startswith("#"):
                bg = app.winfo_rgb(bg) and "#%02x%02x%02x" % tuple(v // 256 for v in app.winfo_rgb(bg))
            w._hs_bg = bg
            name = "c%s.%s" % (bg.lstrip("#").upper(), base)
            if name not in made:
                st.configure(name, background=bg)
                st.map(name, background=[])
                made[name] = True
            w.configure(style=name)
        except (tk.TclError, AttributeError, TypeError):
            pass

    for cls in ("TButton", "TEntry", "TCombobox"):
        app.bind_class(cls, "<Map>", on_map, add="+")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()
        self.local = load_local()
        self.F = bigger_fonts(self, L.setup_fonts(self), self.local.get("font_step", 1))
        L.apply_theme(self, self.F)
        modern_theme(self, self.F)
        ttk.Style(self).configure("Treeview", rowheight=32 + 3 * int(self.local.get("font_step", 1)))
        try:
            self.tk.call("tk", "scaling", self.winfo_fpixels("1i") / 72.0)
        except tk.TclError:
            pass
        L.set_window_icon(self)
        self.title("%s  —  نسخه %s" % (APP_TITLE, VERSION))
        self.db = None
        self.rows = []
        self.user = None
        self.open_db(self.local.get("data_dir") or default_data_dir(), first=True)
        self.set_user(login_flow(self))
        self.build()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry("%dx%d+10+10" % (min(1380, sw - 20), min(860, sh - 80)))
        if L.IS_WIN and (sw < 1400 or sh < 900):
            try:
                self.state("zoomed")
            except tk.TclError:
                pass
        self.minsize(1100, 640)
        self.deiconify()
        self.refresh()
        self.bind("<FocusIn>", self.on_focus)
        self._last_refresh = datetime.datetime.now()
        self.after(30000, self.sync_tick)
        self.after(200, self.update_sync_status)

    # ---------------------------------------------------------------- data file
    def open_db(self, folder, first=False):
        local_default = os.path.normcase(os.path.abspath(folder)) == os.path.normcase(os.path.abspath(default_data_dir()))
        while first and not local_default and not os.path.isdir(folder):
            # e.g. Google Drive is not running yet: G:\ does not exist. Never fall back to an empty local folder.
            if not messagebox.askretrycancel(
                    APP_TITLE, "پوشه‌ی داده در دسترس نیست:\n%s\n\nبرنامه‌ی Google Drive را باز کنید، چند ثانیه صبر کنید "
                               "و «Retry» را بزنید.\n(Cancel = بستن برنامه)" % folder):
                self.destroy()
                sys.exit(0)
        try:
            db = DB(folder, pc_id(self.local), self.user_name())
        except Exception as e:
            messagebox.showerror(APP_TITLE, "باز کردن پوشه‌ی داده ممکن نشد:\n%s\n\n%s" % (folder, e))
            if not first:
                return False
            self.destroy()
            sys.exit(1)
        self.db = db
        self.local["data_dir"] = folder
        save_local(self.local)
        # data of version 1.0 (one sqlite file on this computer) -> carried over once
        old = self.local.get("db_path") or default_db_path()
        if db.is_empty() and os.path.exists(old) and not self.local.get("migrated"):
            try:
                src = sqlite3.connect(old)
                src.row_factory = sqlite3.Row
                if src.execute("SELECT COUNT(*) FROM perfumes").fetchone()[0]:
                    db.snapshot_from(src)
                src.close()
            except Exception:
                pass
            self.local["migrated"] = True
            save_local(self.local)
        n = db.seed_from_labels()
        db.seed_auto_tags()
        db.seed_materials()
        try:
            repair_import_names(db)
        except Exception:
            pass
        daily_backup(db)
        if in_google_drive(folder) or not local_default:
            try:
                os.makedirs(inbox_dir(db), exist_ok=True)
            except OSError:
                pass
        if n:
            messagebox.showinfo(APP_TITLE, "%d عطر از لیست برنامه‌ی لیبل اضافه شد.\n"
                                           "موجودی‌ها صفر است؛ از «ورود اکسل موجودی» یا ویرایش هر عطر وارد کنید." % n)
        return True

    def report_callback_exception(self, exc, val, tb):
        if isinstance(val, (SaveError, FolderMissing)):
            try:
                self.update_sync_status(force=True)
            except Exception:
                pass
            messagebox.showerror(APP_TITLE, "این کار ذخیره نشد.\n\nپوشه‌ی داده در Google Drive در دسترس نیست "
                                            "(برنامه‌ی Google Drive باز نیست یا قطع شده).\n"
                                            "Google Drive را باز کنید و همین کار را دوباره انجام دهید.")
            return
        super().report_callback_exception(exc, val, tb)

    def user_name(self):
        if getattr(self, "user", None) is not None:
            return display_name(self.user)
        return (self.local.get("user_name") or "").strip() or computer_name()

    def set_user(self, u, remember=None):
        self.user = u
        if self.db is not None:
            self.db.user = self.user_name()
        if hasattr(self, "side"):
            self.build_sidebar()
            self.stock.rebuild_for_user()
            self.refresh()

    def logout(self):
        self.show_section("home")
        self.withdraw()
        self.user = None
        self.set_user(login_flow(self))
        self.deiconify()
        self.show_section("home")

    def user_menu(self, e=None):
        m = tk.Menu(self, tearoff=0, font=self.F["base"])
        m.add_command(label="تغییر رمز من", command=lambda: PasswordDialog(self))
        if self.can("users"):
            m.add_command(label="کاربران و دسترسی‌ها", command=lambda: self.nav("users"))
        m.add_separator()
        m.add_command(label="ذخیره‌ی تغییرات این کامپیوتر در فایل (بدون اینترنت)", command=lambda: TransferDialog(self))
        if is_admin(self.user):
            m.add_command(label="اعمال فایل تغییرات کامپیوتر دیگر…", command=lambda: import_transfer(self))
            m.add_command(label="بررسی نسخه‌ی جدید برنامه", command=lambda: self.update_bar.check(quiet=False))
        m.add_separator()
        m.add_command(label="خروج / عوض کردن کاربر", command=self.logout)
        w = self.user_lbl
        m.tk_popup(w.winfo_rootx(), w.winfo_rooty() + w.winfo_height())

    def ask_user_name(self):
        from tkinter import simpledialog
        n = simpledialog.askstring(APP_TITLE, "اسم شما روی این کامپیوتر\n(در «گزارش فعالیت» کنار هر کار نوشته می‌شود):",
                                   initialvalue=computer_name(), parent=self)
        self.local["user_name"] = (n or "").strip() or computer_name()
        save_local(self.local)
        self.db.user = self.local["user_name"]
        self.refresh()

    def on_net_state(self):
        off = _NET["ok"] is False
        if off and not self.local.get("offline_since"):
            self.local["offline_since"] = now_iso()
            save_local(self.local)
        elif not off and self.local.get("offline_since"):
            self.local.pop("offline_since", None)
            save_local(self.local)
            self.toast("✓ اینترنت وصل شد؛ تغییرات با Google Drive همگام می‌شوند")
        if off:
            if not self.off_badge.winfo_manager():
                self.off_badge.pack(side="right", padx=(8, 0))
                self.off_btn.pack(side="right", padx=(6, 0))
        else:
            self.off_badge.pack_forget()
            self.off_btn.pack_forget()
        self.update_sync_status()

    def sync_tick(self):
        """every 30 s: if another computer's journal changed (Drive synced something), reload"""
        check_internet_bg(self)
        if (datetime.datetime.now() - getattr(self, "_upd_checked", datetime.datetime.now())).total_seconds() > 6 * 3600:
            self._upd_checked = datetime.datetime.now()
            self.update_bar.check()
        try:
            if self.db.changed_elsewhere() and not self.grab_current():
                self.db.reload()
                self.refresh()
        except Exception:
            pass
        self.update_sync_status()
        try:
            if datetime.date.today() != getattr(self, "_backup_day", None):
                self._backup_day = datetime.date.today()
                daily_backup(self.db)
            if not self.grab_current():
                self.update_alerts(self.alert_rows(), material_rows(self.db))
        except Exception:
            pass
        self.after(30000, self.sync_tick)

    def sync_now(self):
        self.sync_lbl.configure(text="در حال همگام‌سازی…", fg=P["amb"])
        self.sync_dot.configure(fg="#E0A100")
        self.update_idletasks()
        try:
            self.db.reload()
        except FolderMissing:
            self.update_sync_status(force=True)
            messagebox.showwarning(APP_TITLE, "پوشه‌ی داده در دسترس نیست. برنامه‌ی Google Drive را باز کنید و دوباره "
                                              "«همگام‌سازی» را بزنید.\n(اطلاعاتی که روی صفحه است همان آخرین داده‌ی "
                                              "خوانده‌شده است.)", parent=self)
            return
        except Exception as e:
            messagebox.showerror(APP_TITLE, "خواندن داده ممکن نشد:\n%s" % e, parent=self)
        self.refresh()
        self.update_sync_status(force=True)

    def update_sync_status(self, force=False):
        st = sync_state(self.db, force)
        self.sync_state = st
        self.sync_dot.configure(fg=st["color"])
        self.sync_lbl.configure(text=st["text"], fg=st["fg"])

    def on_focus(self, e):
        # another computer may have changed the shared data: refresh when coming back to the window
        if e.widget is self and (datetime.datetime.now() - self._last_refresh).seconds > 5:
            try:
                if self.db.changed_elsewhere():
                    self.db.reload()
            except Exception:
                pass
            self.refresh()

    # ---------------------------------------------------------------- layout
    def menu_button(self, parent, text, items):
        mb = ttk.Menubutton(parent, text=text, direction="below")
        m = tk.Menu(mb, tearoff=0, font=self.F["base"])
        for it in items:
            if it is None:
                m.add_separator()
            else:
                m.add_command(label=it[0], command=it[1])
        mb["menu"] = m
        return mb

    # ================================================================ layout (v3: sidebar + pages)
    NAV = (
        (None, "امروز", "home", None),
        (None, "موجودی عطرها", "stock", "view_stock"),
        ("فروش", "ثبت فروش روزانه", "sales", "sales"),
        ("فروش", "فروش دستی", "manual", "manual"),
        ("ادج", "ثبت ادج و پیشنهادها", "edge", "edge"),
        ("خرید", "ورود کالا", "receive", "receive"),
        ("خرید", "سفارش به ساپلایر", "planner", "orders"),
        ("خرید", "سفارش‌های در راه", "orders", "orders"),
        ("انبار", "عطرهای آماده", "ready", "ready"),
        ("انبار", "تستر فروشگاه", "testers", "testers"),
        ("انبار", "انبارگردانی", "count", "count"),
        ("انبار", "ورود و خروج داده (اکسل)", "data", None),
        ("انبار", "مواد اولیه و ملزومات", "materials", "materials"),
        ("گزارش‌ها", "گزارش‌دهی", "report", None),
        ("گزارش‌ها", "گزارش فعالیت کاربران", "activity", "activity"),
        ("گزارش‌ها", "تاریخچه‌ی ثبت‌ها", "history", "undo"),
        ("گزارش‌ها", "فایل‌های واردشده", "files", "files"),
        ("مدیریت", "عطر جدید", "newperf", "new_perfume"),
        ("مدیریت", "تگ‌ها", "tags", "manage"),
        ("مدیریت", "ساپلایرها", "suppliers", "manage"),
        ("مدیریت", "کاربران و دسترسی‌ها", "users", "users"),
        ("مدیریت", "تنظیمات", "settings", "settings"),
    )

    def build(self):
        W = P["white"]
        self.pages = {}
        self.current = None
        self.current_key = None
        # ---- header
        top = tk.Frame(self, bg=W)
        top.pack(fill="x")
        inner = tk.Frame(top, bg=W, padx=18, pady=8)
        inner.pack(fill="x")
        self.logo = L.logo_image(self)
        if self.logo:
            tk.Label(inner, image=self.logo, bg=W).pack(side="right")
            tk.Frame(inner, bg=P["beige"], width=1, height=40).pack(side="right", padx=14)
        tb = tk.Frame(inner, bg=W)
        tb.pack(side="right")
        tk.Label(tb, text="کنترل موجودی", font=self.F["title"], fg=P["brown"], bg=W).pack(anchor="e")
        sf = tk.Frame(tb, bg=W)
        sf.pack(anchor="e", pady=(4, 0))
        PB = P["cream2"]
        pill = tk.Frame(sf, bg=PB, highlightbackground="#EFE3D6", highlightthickness=1, cursor="hand2")
        pill.pack(side="right", padx=(0, 8))
        self.sync_dot = tk.Label(pill, text="●", font=(self.F["base"][0], 12), fg=P["muted"], bg=PB, cursor="hand2")
        self.sync_dot.pack(side="right", padx=(0, 8))
        self.sync_lbl = tk.Label(pill, text="", font=self.F["small"], fg=P["muted"], bg=PB, cursor="hand2", pady=3)
        self.sync_lbl.pack(side="right", padx=(10, 4))
        pill.bind("<Button-1>", lambda e: SyncWindow(self))
        for w in (self.sync_dot, self.sync_lbl):
            w.bind("<Button-1>", lambda e: SyncWindow(self))
        ttk.Button(sf, text="⟳ همگام‌سازی", style="Small.TButton", command=self.sync_now).pack(side="right")
        self.off_badge = tk.Label(sf, text=" ⚠ آفلاین ", bg="#B3261E", fg="white", font=self.F["bold"], cursor="hand2")
        self.off_badge.bind("<Button-1>", lambda e: SyncWindow(self))
        self.off_btn = ttk.Button(sf, text="تغییرات در فایل", style="Small.TButton",
                                  command=lambda: TransferDialog(self))
        # user box (left)
        ub = tk.Frame(inner, bg=W)
        ub.pack(side="left")
        self.user_lbl = tk.Label(ub, text="", font=self.F["base"], fg=P["brown"], bg=W, cursor="hand2")
        self.user_lbl.pack(side="right")
        self.user_lbl.bind("<Button-1>", self.user_menu)
        self.logout_btn = ttk.Button(ub, text="خروج", style="Small.TButton", command=self.logout)
        tk.Frame(self, bg=P["copper"], height=2).pack(fill="x")

        # ---- body: sidebar (right) + content
        body = tk.Frame(self, bg=P["app"])
        body.pack(fill="both", expand=True)
        SW = SIDEBAR_W
        sc = tk.Canvas(body, bg=SIDEBAR_BG, width=SW, highlightthickness=0, bd=0)
        sc.pack(side="right", fill="y")
        self.side = tk.Frame(sc, bg=SIDEBAR_BG)
        win = sc.create_window(0, 0, window=self.side, anchor="nw", width=SW)
        self.side.bind("<Configure>", lambda e: sc.configure(scrollregion=(0, 0, SW, max(e.height, sc.winfo_height()))))
        sc.bind("<Configure>", lambda e: (sc.itemconfigure(win, height=max(self.side.winfo_reqheight(), e.height)),
                                          sc.configure(scrollregion=(0, 0, SW, max(self.side.winfo_reqheight(), e.height)))))

        def wheel(e):
            if self.side.winfo_reqheight() > sc.winfo_height():
                sc.yview_scroll(-1 if (getattr(e, "delta", 0) > 0 or e.num == 4) else 1, "units")
        for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            sc.bind(ev, wheel)
        self._side_wheel = wheel
        self.side_canvas = sc
        if self.local.get("side_hidden"):
            sc.pack_forget()
        self.content = tk.Frame(body, bg=P["app"])
        self.content.pack(side="right", fill="both", expand=True)
        th = tk.Frame(self.content, bg=P["app"])
        th.pack(fill="x", padx=18, pady=(10, 0))
        self.page_title = tk.Label(th, text="", font=self.F["title"], fg=P["brown"], bg=P["app"])
        self.menu_btn = tk.Label(th, text="☰", bg=P["app"], fg=P["brown"], font=self.F["title"], cursor="hand2")
        self.menu_btn.pack(side="right", padx=(0, 10))
        self.menu_btn.bind("<Button-1>", lambda e: self.toggle_side())
        Tooltip(self.menu_btn, "نمایش / پنهان کردن منوی کناری (برای صفحه‌ی کوچک)")
        self.page_title.pack(side="right")
        self.back_btn = ttk.Button(th, text="✕ بستن", style="Small.TButton", command=self.close_page)
        # global search (title row, left)
        gs = tk.Frame(th, bg=P["app"])
        gs.pack(side="left")
        self.gsearch = tk.StringVar()
        self.gs_entry = ttk.Entry(gs, textvariable=self.gsearch, width=36, justify="right")
        self.gs_entry.pack(side="right", padx=6)
        tk.Label(gs, text="🔍 جستجوی همه‌جا (Ctrl+K):", bg=P["app"], fg=P["muted"], font=self.F["small"]).pack(side="right")
        Suggest(self.gs_entry, self.gsearch, self.palette_labels, self.palette_pick, width=520, max_items=14)
        self.bind_all("<Control-k>", lambda e: (self.gs_entry.focus_set(), self.gs_entry.select_range(0, "end")))
        self.bind_all("<Control-K>", lambda e: (self.gs_entry.focus_set(), self.gs_entry.select_range(0, "end")))
        self.area = tk.Frame(self.content, bg=P["app"])
        self.area.pack(fill="both", expand=True)
        # toast (bottom of content)
        self.toast_bar = tk.Frame(self.content, bg="#2F2A26")
        self.toast_lbl = tk.Label(self.toast_bar, text="", bg="#2F2A26", fg="white", font=self.F["base"], padx=12, pady=7)
        self.toast_lbl.pack(side="right")
        self.toast_undo = tk.Label(self.toast_bar, text="لغو", bg="#2F2A26", fg="#F2B880", font=self.F["head"],
                                   cursor="hand2", padx=12)
        self._toast_job = None
        self.update_bar = UpdateBar(self)
        self.after(4000, self.update_bar.check)
        self._upd_checked = datetime.datetime.now()
        self.after(1500, lambda: check_internet_bg(self))
        self.build_sidebar()
        # persistent sections
        self.home = HomeSection(self, self.area)
        self.stock = StockSection(self, self.area)
        self.show_section("home")

    # ---------------------------------------------------------------- permissions
    def can(self, perm):
        return can(self.db, getattr(self, "user", None), perm)

    # ---------------------------------------------------------------- sidebar & navigation
    def build_sidebar(self):
        for w in self.side.winfo_children():
            w.destroy()
        self.nav_items = {}
        F = self.F
        tk.Frame(self.side, bg=SIDEBAR_BG, height=10).pack(fill="x")
        group = None
        simple = self.local.get("simple_mode")
        for grp, label, key, perm in self.NAV:
            if not self.can_key(key):
                continue
            if simple and key not in SIMPLE_KEYS:
                continue
            if grp and grp != group:
                gl = tk.Label(self.side, text=grp, bg=SIDEBAR_BG, fg=SIDEBAR_GROUP, font=F["small"], anchor="e")
                gl.pack(fill="x", padx=20, pady=(12, 2))
                for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                    gl.bind(ev, self._side_wheel)
            group = grp
            row = tk.Frame(self.side, bg=SIDEBAR_BG, cursor="hand2")
            row.pack(fill="x", padx=(8, 0), pady=1)
            bar = tk.Frame(row, bg=SIDEBAR_BG, width=4)
            bar.pack(side="right", fill="y")
            it = tk.Label(row, text=label, bg=SIDEBAR_BG, fg=SIDEBAR_TEXT, font=F["base"], anchor="e",
                          padx=14, pady=5, cursor="hand2")
            it.pack(side="right", fill="x", expand=True)
            it._row, it._bar = row, bar

            def paint(w, k, hover=False):
                sel = k == self.current_key
                bg = SIDEBAR_SEL if sel else (SIDEBAR_HOVER if hover else SIDEBAR_BG)
                for x in (w, w._row):
                    x.configure(bg=bg)
                w._bar.configure(bg=P["copper"] if sel else bg)
            it._paint = paint
            for x in (row, it):
                x.bind("<Button-1>", lambda e, k=key: self.nav(k))
                for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                    x.bind(ev, self._side_wheel)
                x.bind("<Enter>", lambda e, w=it, k=key: w._paint(w, k, True))
                x.bind("<Leave>", lambda e, w=it, k=key: w._paint(w, k, False))
            self.nav_items[key] = it
        if not (self.user is not None and set(user_perms(self.user)) <= set(dict((k, p) for k, _, p in ROLES)["staff"]) | {"view_stock"}):
            sm = tk.Label(self.side, text=("» حالت کامل (همه‌ی بخش‌ها)" if simple else "» حالت ساده (فقط کارهای روزانه)"),
                          bg=SIDEBAR_BG, fg=SIDEBAR_GROUP, font=F["small"], cursor="hand2", anchor="e")
            sm.pack(side="bottom", fill="x", padx=16, pady=(0, 10))
            sm.bind("<Button-1>", lambda e: self.toggle_simple())
        self.badge = tk.Label(self.side, text="", bg=SIDEBAR_BG, fg="#F2B880", font=F["small"])
        self.badge.pack(side="bottom", pady=10)
        self.mark_nav()

    def toggle_side(self):
        sc = self.side_canvas
        if sc.winfo_ismapped():
            sc.pack_forget()
            self.local["side_hidden"] = True
        else:
            sc.pack(side="right", fill="y", before=self.content)
            self.local["side_hidden"] = False
        save_local(self.local)

    def toggle_simple(self):
        self.local["simple_mode"] = not self.local.get("simple_mode")
        save_local(self.local)
        self.build_sidebar()
        self.refresh()

    def mark_nav(self):
        for k, w in getattr(self, "nav_items", {}).items():
            sel = k == self.current_key
            w.configure(font=self.F["bold"] if sel else self.F["base"], fg="white" if sel else SIDEBAR_TEXT)
            w._paint(w, k)

    OPENERS = {
        "sales": lambda app: SalesStartPage(app), "manual": lambda app: ManualSaleWindow(app),
        "edge": lambda app: EdgeEntryWindow(app), "receive": lambda app: ReceiveWindow(app),
        "planner": lambda app: OrderPlanner(app), "orders": lambda app: OrdersWindow(app),
        "count": lambda app: CountWindow(app), "materials": lambda app: MaterialsWindow(app),
        "report": lambda app: ReportsPage(app), "data": lambda app: DataCenterPage(app), "activity": lambda app: ActivityWindow(app),
        "history": lambda app: HistoryWindow(app), "tags": lambda app: TagsWindow(app),
        "suppliers": lambda app: SuppliersWindow(app), "users": lambda app: UsersPage(app),
        "settings": lambda app: SettingsDialog(app), "bulk": lambda app: BulkExcelPage(app),
        "ready": lambda app: ReadyPage(app), "files": lambda app: FilesPage(app),
        "testers": lambda app: TesterPage(app),
        "newperf": lambda app: NewPerfumesPage(app),
    }

    def can_key(self, key):
        perm = {k: p for _, _, k, p in self.NAV}.get(key)
        if perm and not self.can(perm):
            return False
        if key == "suppliers" and not self.can("view_suppliers"):
            return False
        return True

    def nav(self, key):
        if not self.can_key(key):
            return self.toast("دسترسی به این بخش را ندارید")
        if key in ("home", "stock"):
            return self.show_section(key)
        if key == "import_stock":
            return self.import_stock() if self.can("count") else self.toast("دسترسی به این بخش را ندارید")
        if key == "users" and not self.can("users"):
            return self.toast("فقط مدیر کل")
        self.OPENERS[key](self)

    def hide_all(self):
        for w in (self.home, self.stock):
            w.pack_forget()
        if self.current is not None:
            cur, self.current = self.current, None
            try:
                tk.Frame.destroy(cur)
            except tk.TclError:
                pass

    def show_section(self, key):
        self.hide_all()
        sec = self.home if key == "home" else self.stock
        sec.pack(fill="both", expand=True)
        self.current_key = key
        self.page_title.configure(text="امروز" if key == "home" else "موجودی عطرها")
        self.back_btn.pack_forget()
        self.mark_nav()
        if key == "home":
            self.home.update_view()

    def show_page(self, page):
        """called by Page.__init__: put a page in the content area"""
        if self.current is None:
            self.return_to = self.current_key if self.current_key in ("home", "stock") else "home"
        self.hide_all()
        self.current = page
        page.pack(fill="both", expand=True)
        self.current_key = getattr(page, "KEY", None) or PAGE_KEYS.get(type(page).__name__)
        self.back_btn.pack(side="left", padx=(0, 10))
        self.mark_nav()

    def close_page(self, page=None):
        page = page or self.current
        if page is not None and page is self.current:
            self.show_section(getattr(self, "return_to", None) or "stock")
        elif page is not None:
            try:
                tk.Frame.destroy(page)
            except tk.TclError:
                pass

    def goto_perfume(self, code):
        self.show_section("stock")
        self.stock.select(code)

    # ---------------------------------------------------------------- command palette (global search)
    ACTIONS = (("ثبت فروش روزانه", "sales"), ("فروش دستی", "manual"), ("ثبت ادج", "edge"), ("ورود کالا", "receive"),
               ("سفارش به ساپلایر", "planner"), ("سفارش‌های در راه", "orders"), ("انبارگردانی", "count"),
               ("مواد اولیه", "materials"), ("گزارش فروش", "report"), ("گزارش فعالیت", "activity"),
               ("تاریخچه‌ی ثبت‌ها", "history"), ("تگ‌ها", "tags"), ("ساپلایرها", "suppliers"), ("تنظیمات", "settings"),
               ("کاربران", "users"), ("امروز", "home"), ("موجودی", "stock"), ("ورود اکسل موجودی", "import_stock"),
               ("ورود و خروج داده با اکسل", "data"), ("ادج گروهی با اکسل", "data"), ("گزارش‌دهی و خروجی PDF", "report"), ("عطرهای آماده", "ready"),
               ("بسته‌بندی عطر آماده", "ready"), ("فایل‌های واردشده", "files"), ("عطر جدید", "newperf"),
               ("تعریف عطر جدید", "newperf"), ("عطرهای جدید سایت", "newperf"), ("تستر فروشگاه", "testers"),
               ("پر کردن تستر", "testers"), ("هزینه‌ی تسترها", "testers"))

    def palette_labels(self):
        perms = {k: p for _, _, k, p in self.NAV}
        acts = ["⟵ %s" % n for n, k in self.ACTIONS if self.can_key(k)]
        return acts + [item_label(r) for r in sorted(self.rows, key=lambda r: code_key(r["code"]))]

    def palette_pick(self, label):
        self.gsearch.set("")
        if label.startswith("⟵ "):
            name = label[2:]
            key = dict(self.ACTIONS).get(name)
            if key:
                self.nav(key)
            return
        self.goto_perfume(label.split(" — ")[0])

    # ---------------------------------------------------------------- toast with undo
    def toast(self, text, undo_batch=None, seconds=9, action=None):
        if self._toast_job:
            self.after_cancel(self._toast_job)
        self.toast_lbl.configure(text=text)
        self.toast_undo.pack_forget()
        if undo_batch and self.can("undo"):
            self.toast_undo.configure(text="لغو")
            self.toast_undo.pack(side="left")
            self.toast_undo.bind("<Button-1>", lambda e, b=undo_batch: self.undo_from_toast(b))
        elif action:
            self.toast_undo.configure(text=action[0])
            self.toast_undo.pack(side="left")
            self.toast_undo.bind("<Button-1>", lambda e, f=action[1]: (self.toast_bar.pack_forget(), f()))
        self.toast_bar.pack(side="bottom", fill="x", before=self.area)
        self._toast_job = self.after(seconds * 1000, self.toast_bar.pack_forget)

    def undo_from_toast(self, bid):
        self.toast_bar.pack_forget()
        ok = [undo_batch(self, b, confirm=False) for b in (bid if isinstance(bid, (list, tuple)) else [bid])]
        if any(ok):
            self.toast("✓ لغو شد")

    def last_batch(self):
        return getattr(self, "_last_batch", None)

    # ---------------------------------------------------------------- stock table helpers (kept for compatibility)
    def __getattr__(self, name):
        # attributes of the stock section (tv, rows filters …) are reachable as app.<name>
        if name in ("tv", "f_text", "f_sup", "f_tag", "f_cond", "f_val", "f_val_e", "f_unit", "f_sup_cb", "f_tag_cb",
                    "cols", "chips", "chip_imgs", "sort_col", "sort_rev", "foot_lbl", "CONDS", "search_entry", "sort_by",
                    "clear_filters"):
            st = self.__dict__.get("stock")
            if st is not None:
                return getattr(st, name)
        raise AttributeError(name)

    def context_menu(self, e):
        return self.stock.context_menu(e)

    def toggle_active(self):
        rows = self.selected(one=False)
        if not rows:
            return
        to = 0 if rows[0]["active"] else 1
        with self.db.tx("%s کردن %d عطر: %s" % ("فعال" if to else "غیرفعال", len(rows),
                                               "، ".join(r["code"] for r in rows[:15]))) as con:
            for r in rows:
                con.execute("UPDATE perfumes SET active=? WHERE code=?", (to, r["code"]))
        self.refresh()
        self.toast("✓ %d عطر %s شد" % (len(rows), "فعال" if to else "غیرفعال"))

    def on_cond(self, fill=True):
        return self.stock.on_cond(fill)

    # ---------------------------------------------------------------- data -> screen
    def refresh(self):
        try:
            self.rows = perfume_rows(self.db)
        except sqlite3.OperationalError as e:
            messagebox.showerror(APP_TITLE, "خواندن داده ممکن نشد:\n%s" % e)
            return
        self._last_refresh = datetime.datetime.now()
        self.user_lbl.configure(text="👤 %s%s  ▾" % (self.db.user, "  (مدیر کل)" if is_admin(self.user) else ""))
        self.logout_btn.pack(side="right", padx=(0, 8))
        self.stock.refresh()
        if self.home.winfo_ismapped():
            self.home.update_view()
        n = len(self.alert_rows()) + len(inbox_new_files(self)) + (1 if duplicate_sales(self.db) else 0)
        self.badge.configure(text=("● %d مورد در «امروز»" % n) if n else "")
        if self.current is not None and hasattr(self.current, "on_app_refresh"):
            try:
                self.current.on_app_refresh()
            except Exception:
                pass

    def alert_rows(self):
        d = float(self.db.settings.get("alert_days") or 14)
        return [r for r in self.rows if r["active"] and r["days_left"] is not None and r["days_left"] < d]

    def show_alerts(self):
        self.show_section("stock")
        self.stock.set_view("low")

    def update_alerts(self, alert=None, mats=None):
        if self.home.winfo_ismapped():
            self.home.update_view()

    def filtered(self):
        return self.stock.filtered()

    def fill(self):
        return self.stock.fill()

    def selected(self, one=True):
        s = list(self.tv.selection())
        if not s:
            messagebox.showinfo(APP_TITLE, "اول یک عطر را در جدول انتخاب کنید.", parent=self)
            return None
        rows = {r["code"]: r for r in self.rows}
        if one:
            return rows.get(s[0])
        return [rows[c] for c in s if c in rows]

    def edit_selected(self):
        r = self.selected()
        if r:
            PerfumeDialog(self, r["code"])

    def perfume_page(self, code):
        PerfumeDialog(self, code)

    # ---------------------------------------------------------------- stock actions
    def new_batch(self, con, kind, rows=0, file_name="", fhash="", note=""):
        bid = uuid.uuid4().hex[:12]
        con.execute("INSERT INTO batches(id, ts, kind, file_name, file_hash, rows, note, computer) VALUES(?,?,?,?,?,?,?,?)",
                    (bid, now_iso(), kind, file_name, fhash, rows, note, computer_name()))
        self._last_batch = bid
        return bid

    def move(self, con, batch, kind, code, oil=0.0, edged=0.0, qty=None, volume="", ref="", note="",
             ts=None, sale_key=None, channel=None, ready=0.0, rsize=None):
        con.execute("UPDATE perfumes SET oil = COALESCE(oil,0) + ?, edged = COALESCE(edged,0) + ? WHERE code=?",
                    (oil, edged, code))
        if ready and rsize and ready_key_ok(rsize):
            con.execute("UPDATE perfumes SET r_{0} = COALESCE(r_{0},0) + ? WHERE code=?".format(rsize), (ready, code))
        con.execute("INSERT INTO movements(ts, batch, kind, code, oil, edged, qty, volume, ref, note, sale_key, channel, "
                    "ready, rsize) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (ts or now_iso(), batch, kind, code, oil, edged, qty, str(volume or ""), ref, note, sale_key, channel,
                     ready or 0, rsize if ready else None))

    def do_edge(self):
        r = self.selected()
        if r:
            EdgeEntryWindow(self, prefill=r["code"])

    def do_purchase(self):
        r = self.selected()
        if r:
            ReceiveWindow(self, prefill=r["code"])

    def do_adjust(self):
        r = self.selected()
        if r:
            self.goto_perfume(r["code"])
            self.stock.panel.focus_stock()

    def open_settings(self):
        SettingsDialog(self)

    # ---------------------------------------------------------------- imports / exports
    def import_sales(self):
        paths = filedialog.askopenfilenames(parent=self, title="فایل فروش روزانه (PDF سایت یا اکسل فروش حضوری)",
                                            filetypes=[("فروش", "*.pdf *.xlsx *.xls *.csv"), ("همه", "*.*")])
        if paths:
            SalesImportWindow(self, list(paths))

    def import_stock(self):
        p = filedialog.askopenfilename(parent=self, title="اکسل موجودی",
                                       filetypes=[("Excel", "*.xlsx *.xls *.csv"), ("همه", "*.*")])
        if p:
            StockImportWindow(self, p)

    def export_excel(self, rows=None, path=None):
        if not self.can("export"):
            return self.toast("دسترسی به خروجی اکسل را ندارید")
        rows = rows if rows is not None else self.filtered()
        if not rows:
            messagebox.showinfo(APP_TITLE, "لیست خالی است.", parent=self)
            return
        if path is None:
            path = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                                initialfile="موجودی-%s.xlsx" % today_j().replace("/", "-"),
                                                filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            write_export(self.db, rows, path, self.filter_desc(),
                         show=[k for k, p in (("prices", "prices"), ("totals", "view_totals"), ("suppliers", "view_suppliers"))
                               if self.can(p)])
        except Exception as e:
            messagebox.showerror(APP_TITLE, "ذخیره‌ی اکسل ممکن نشد:\n%s" % e, parent=self)
            return
        if messagebox.askyesno(APP_TITLE, "ذخیره شد:\n%s\n\nباز شود؟" % path, parent=self):
            L.open_path(path)

    def filter_desc(self):
        parts = []
        if self.f_text.get().strip():
            parts.append("جستجو: " + self.f_text.get().strip())
        if self.f_sup.get() != "همه":
            parts.append("ساپلایر: " + self.f_sup.get())
        if self.f_tag.get() != "همه":
            parts.append("تگ: " + self.f_tag.get())
        if self.f_cond.get() != "همه":
            c = self.f_cond.get()
            parts.append(c + ((" " + self.f_val.get() + " گرم") if "کمتر" in c else ""))
        return "  ·  ".join(parts) or "بدون فیلتر (همه‌ی عطرها)"


# =========================================================================== v3 UI: pages, sections, side panel
SIDEBAR_BG = "#33251B"
SIDEBAR_HOVER = "#41311F"
SIDEBAR_SEL = "#4A3626"       # selected item (with a copper bar on its edge)
SIDEBAR_GROUP = "#A08670"
SIDEBAR_TEXT = "#EFE4D8"
SIDEBAR_W = 216
PAGE_KEYS = {"SalesStartPage": "sales", "SalesImportWindow": "sales", "ManualSaleWindow": "manual",
             "EdgeEntryWindow": "edge", "EdgePlanWindow": "edge", "ReceiveWindow": "receive", "OrderPlanner": "planner",
             "OrdersWindow": "orders", "CountWindow": "count", "MaterialsWindow": "materials",
             "SalesReportWindow": "report", "ActivityWindow": "activity", "HistoryWindow": "history",
             "TagsWindow": "tags", "SuppliersWindow": "suppliers", "UsersPage": "users", "SettingsDialog": "settings",
             "BulkExcelPage": "data", "DataCenterPage": "data", "ReportsPage": "report", "ReadyPage": "ready", "FilesPage": "files", "TesterPage": "testers", "NewPerfumesPage": "newperf"}


class Page(tk.Frame):
    """
    A screen shown inside the main window (instead of a separate window).
    Offers the few Toplevel methods the old windows used, as harmless no-ops.
    """

    def __init__(self, app, *a, **k):
        root = app._root()
        super().__init__(root.area, bg=P["app"])
        self._app_root = root
        self._title = ""
        root.show_page(self)
        self.bind("<Configure>", self._rewrap, add="+")

    def _rewrap(self, e=None):
        """long help texts follow the page width (small screens, side bar open or closed)"""
        if e is not None and e.widget is not self:
            return
        w = self.winfo_width() - 140
        if w < 200:
            return
        stack = list(self.winfo_children())
        while stack:
            x = stack.pop()
            stack.extend(x.winfo_children())
            if isinstance(x, (ttk.Label, tk.Label)):
                try:
                    orig = getattr(x, "_wrap0", None)
                    if orig is None:
                        orig = int(str(x.cget("wraplength")) or 0)
                        x._wrap0 = orig
                    if orig:
                        x.configure(wraplength=min(orig, w))
                except (tk.TclError, ValueError):
                    pass

    # Toplevel-compatible API
    def title(self, t=None):
        if t is None:
            return self._title
        self._title = t
        try:
            self._app_root.page_title.configure(text=t)
        except tk.TclError:
            pass

    def transient(self, *a, **k):
        pass

    def geometry(self, *a, **k):
        pass

    def minsize(self, *a, **k):
        pass

    def grab_set(self):
        pass

    def grab_release(self):
        pass

    def protocol(self, *a, **k):
        pass

    def attributes(self, *a, **k):
        pass

    def destroy(self):
        root = self._app_root
        if root.current is self:
            root.current = None
            tk.Frame.destroy(self)
            try:
                root.show_section(getattr(root, "return_to", None) or "stock")
            except tk.TclError:
                pass        # the whole app is closing
        else:
            tk.Frame.destroy(self)


class PageDialog(Page):
    """settings-style page with the same helpers as Dialog"""

    def __init__(self, app, title, width=None):
        super().__init__(app)
        self.app = app
        self.db = app.db
        self.title(title)
        outer = tk.Frame(self, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        outer.pack(fill="both", expand=True, padx=18, pady=12)
        self._outer = outer
        self.body = ttk.Frame(outer, padding=16)
        self.body.pack(fill="both", expand=True)
        self.body.columnconfigure(0, weight=1)
        self.r = 0

    def row(self, *a, **k):
        return Dialog.row(self, *a, **k)

    def entry(self, *a, **k):
        return Dialog.entry(self, *a, **k)

    def err(self, msg):
        messagebox.showwarning(self.title(), msg, parent=self)

    def buttons(self, ok_text, ok_cmd):
        bb = ttk.Frame(self._outer, padding=(16, 0, 16, 16))
        bb.pack(fill="x")
        ttk.Button(bb, text=ok_text, style="Accent.TButton", command=ok_cmd).pack(side="right")
        ttk.Button(bb, text="انصراف", command=self.destroy).pack(side="right", padx=8)
        return bb

    def place(self):
        pass


def undo_batch(app, bid, confirm=True):
    """reverse everything a batch did (stock, materials, prices, orders); True if done"""
    db = app.db
    b = db.one("SELECT * FROM batches WHERE id=?", (bid,))
    if not b or b["undone"]:
        return False
    if confirm and not messagebox.askyesno(APP_TITLE, "«%s» (%s) لغو شود؟\nموجودی همه‌ی عطرهای آن برمی‌گردد." % (
            KIND_NAMES.get(b["kind"], b["kind"]), jdate(b["ts"], True))):
        return False
    with db.tx("لغو ثبت «%s» (%s) %s" % (KIND_NAMES.get(b["kind"], b["kind"]), jdate(b["ts"], True),
                                       b["file_name"] or b["note"] or "")) as con:
        for m in con.execute("SELECT * FROM movements WHERE batch=? AND COALESCE(undone,0)=0", (b["id"],)).fetchall():
            con.execute("UPDATE perfumes SET oil=COALESCE(oil,0)-?, edged=COALESCE(edged,0)-? WHERE code=?",
                        (m["oil"] or 0, m["edged"] or 0, m["code"]))
            undo_ready(con, m)
        for mm in con.execute("SELECT * FROM mat_moves WHERE batch=?", (b["id"],)).fetchall():
            con.execute("UPDATE materials SET stock=COALESCE(stock,0)-? WHERE id=?", (mm["qty"] or 0, mm["mat_id"]))
        if b["kind"] in ("import", "receive"):
            con.execute("DELETE FROM prices WHERE note=?", ("batch:" + b["id"],))
        if b["kind"] == "receive" and (b["note"] or "").startswith("order:"):
            oid = b["note"][6:]
            con.execute("UPDATE order_lines SET received=0 WHERE order_id=?", (oid,))
            con.execute("UPDATE orders SET status='open', received_ts=NULL WHERE id=?", (oid,))
        con.execute("UPDATE batches SET undone=1 WHERE id=?", (b["id"],))
    app.refresh()
    return True


def undo_ready(con, m):
    """reverse the ready-bottle part of one movement"""
    if m["ready"] and m["rsize"] and ready_key_ok(m["rsize"]):
        con.execute("UPDATE perfumes SET r_{0}=COALESCE(r_{0},0)-? WHERE code=?".format(m["rsize"]), (m["ready"], m["code"]))


def fmt_weight(g):
    g = float(g or 0)
    if abs(g) >= 10000:
        return "%s کیلو" % ("{:,.1f}".format(g / 1000).rstrip("0").rstrip("."))
    return "%s گرم" % fmt_g(g)


class Tooltip:
    """small hover help for a widget (or a Treeview heading via heading_tips)"""

    def __init__(self, widget, text=None, heading_tips=None):
        self.w, self.text, self.heads, self.tip, self.job = widget, text, heading_tips, None, None
        widget.bind("<Enter>", self.sched, add="+")
        widget.bind("<Leave>", self.hide, add="+")
        widget.bind("<Motion>", self.motion, add="+")
        widget.bind("<ButtonPress>", self.hide, add="+")

    def current_text(self, e):
        if self.heads is None:
            return self.text
        try:
            if self.w.identify_region(e.x, e.y) != "heading":
                return None
            cid = self.w.identify_column(e.x)
            if cid == "#0":
                return self.heads.get("#0")
            return self.heads.get(self.w["columns"][int(cid[1:]) - 1]) if cid else None
        except (tk.TclError, ValueError, IndexError):
            return None

    def sched(self, e):
        self.hide()
        txt = self.current_text(e)
        if txt:
            self.job = self.w.after(600, lambda: self.show(txt, e.x_root, e.y_root))

    def motion(self, e):
        if self.heads is not None:
            txt = self.current_text(e)
            if (txt or None) != getattr(self, "_last", None):
                self._last = txt
                self.sched(e)

    def show(self, txt, x, y):
        self.tip = tk.Toplevel(self.w)
        self.tip.overrideredirect(True)
        tk.Label(self.tip, text=txt, bg="#2F2A26", fg="white", justify="right", wraplength=320, padx=8, pady=5,
                 font=getattr(self.w._root(), "F", {}).get("small")).pack()
        self.tip.geometry("+%d+%d" % (x - 160, y + 18))

    def hide(self, e=None):
        if self.job:
            self.w.after_cancel(self.job)
            self.job = None
        if self.tip:
            self.tip.destroy()
            self.tip = None


# --------------------------------------------------------------------------- HOME
class HomeSection(tk.Frame):
    """«امروز»: what needs doing today, today's sales, setup checklist"""

    def __init__(self, app, parent):
        super().__init__(parent, bg=P["app"])
        self.app = app
        self.inner = tk.Frame(self, bg=P["app"])
        self.inner.pack(fill="both", expand=True, padx=18, pady=10)

    def card(self, parent, title, body, color, buttons=(), col=0, row=0):
        c = tk.Frame(parent, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        c.grid(row=row, column=col, sticky="nsew", padx=6, pady=6)
        tk.Frame(c, bg=color, width=5).pack(side="right", fill="y")
        b = tk.Frame(c, bg=P["white"])
        b.pack(side="right", fill="both", expand=True, padx=14, pady=10)
        tk.Label(b, text=title, bg=P["white"], fg=P["brown"], font=self.app.F["head"], anchor="e", justify="right",
                 wraplength=420).pack(fill="x")
        if body:
            tk.Label(b, text=body, bg=P["white"], fg=P["muted"], font=self.app.F["small"], anchor="e", justify="right",
                     wraplength=420).pack(fill="x", pady=(2, 0))
        bf = tk.Frame(b, bg=P["white"])
        bf.pack(anchor="w", pady=(8, 0))
        for i, (txt, cmd) in enumerate(buttons):
            ttk.Button(bf, text=txt, style="Accent.TButton" if i == 0 else "TButton", command=cmd).pack(side="left", padx=(0, 6))
        return c

    def update_view(self):
        app = self.app
        for w in self.inner.winfo_children():
            w.destroy()
        F = app.F
        hour = datetime.datetime.now().hour
        hi = "صبح بخیر" if hour < 12 else ("عصر بخیر" if hour < 18 else "شب بخیر")
        tk.Label(self.inner, text="%s %s — %s" % (hi, app.db.user, today_j()), bg=P["app"], fg=P["brown"],
                 font=F["head"]).pack(anchor="e")
        grid = tk.Frame(self.inner, bg=P["app"])
        grid.pack(fill="both", expand=True, pady=(8, 0))
        grid.columnconfigure(0, weight=1)
        grid.columnconfigure(1, weight=1)
        cards = []
        # tasks
        setup = setup_steps(app)
        if not all(done for _, done, _, _ in setup):
            cards.append(("راه‌اندازی برنامه (%d از %d انجام شده)" % (sum(1 for s in setup if s[1]), len(setup)),
                          "\n".join(("✓ " if d else "○ ") + t for t, d, _, _ in setup),
                          P["copper"], [(lbl, cmd) for t, d, lbl, cmd in setup if not d][:2]))
        dups = duplicate_sales(app.db)
        if dups:
            cards.append(("⚠ %d ردیف فروش دو بار ثبت شده" % len(dups), "معمولاً وقتی یک فایل روی دو کامپیوتر هم‌زمان ثبت شود.",
                          "#B3261E", [("رفع", lambda: fix_duplicates(app))]))
        files = inbox_new_files(app)
        if files and app.can("sales"):
            cards.append(("%d فایل فروش جدید" % len(files), "، ".join(os.path.basename(f) for f in files[:3]),
                          "#1F6FB2", [("ثبت فروش", lambda: SalesImportWindow(app, files, inbox=True))]))
        edge = edge_candidates(app)
        if edge and app.can("edge"):
            cards.append(("%d عطر ادج لازم دارند" % len(edge), "ادج‌شده‌شان کم است ولی اویل دارند: " +
                          "، ".join(c["row"]["code"] for c in edge[:10]) + (" …" if len(edge) > 10 else ""),
                          "#E07B00", [("ثبت ادج", lambda: EdgeEntryWindow(app, suggestions=True))]))
        low = sorted(app.alert_rows(), key=lambda r: r["days_left"])
        if low:
            cards.append(("%d عطر کمتر از %s روز موجودی دارند" % (len(low), fmt_g(app.db.settings["alert_days"])),
                          "، ".join("%s (%d روز)" % (r["code"], r["days_left"]) for r in low[:8]) + (" …" if len(low) > 8 else ""),
                          "#B3261E", [("سفارش به ساپلایر", lambda: OrderPlanner(app)) if app.can("orders") else
                                      ("نمایش", app.show_alerts), ("نمایش در جدول", app.show_alerts)]))
        orders = app.db.q("SELECT o.*, s.name sname, s.lead_days FROM orders o LEFT JOIN suppliers s ON s.id=o.supplier_id "
                          "WHERE o.status='open' ORDER BY o.ts")
        if orders and app.can("orders"):
            txt = []
            for o in orders[:5]:
                try:
                    age = (datetime.datetime.now() - datetime.datetime.strptime(o["ts"][:19], "%Y-%m-%d %H:%M:%S")).days
                except ValueError:
                    age = 0
                txt.append("%s — %d روز پیش" % (o["sname"] or "بدون ساپلایر", age))
            cards.append(("%d سفارش در راه" % len(orders), "\n".join(txt), "#7B3FA0",
                          [("دریافت شد / مشاهده", lambda: OrdersWindow(app))]))
        mats = [m for m in material_rows(app.db) if m["active"] and m["is_low"]]
        if mats and app.can("materials"):
            cards.append(("%d قلم از مواد اولیه کم است" % len(mats), "، ".join(m["name"] for m in mats[:6]), "#C9A227",
                          [("مواد اولیه", lambda: MaterialsWindow(app))]))
        # today's sales
        a = datetime.date.today().strftime("%Y-%m-%d") + " 00:00:00"
        sold = app.db.q("SELECT m.code, m.kind, m.qty, m.edged FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 "
                        "AND COALESCE(m.undone,0)=0 AND m.ts>=? AND m.kind IN ('sale_site','sale_shop','sale_manual','return')", (a,))
        g = sum(-(x["edged"] or 0) for x in sold)
        bt = sum((x["qty"] or 0) * (-1 if x["kind"] == "return" else 1) for x in sold)
        top = {}
        for x in sold:
            top[x["code"]] = top.get(x["code"], 0) + (x["qty"] or 0) * (-1 if x["kind"] == "return" else 1)
        names = {r["code"]: ("%s %s" % (r["brand"] or "", r["name"] or "")).strip() for r in app.rows}
        best = sorted(top.items(), key=lambda kv: -kv[1])[:5]
        cards.append((("فروش امروز: %s شیشه · %s" % (fmt_g(bt), fmt_weight(g)) if app.can("view_totals") else
                       "فروش امروز ثبت شده") if sold else "امروز هنوز فروشی ثبت نشده",
                      "\n".join("%s × %s" % (names.get(c, c), fmt_g(q)) for c, q in best) if best else "",
                      "#2E7D46", [("ریز فروش امروز", lambda: SalesReportWindow(app))] if app.can("reports") else []))
        if not any(c[2] in ("#B3261E", "#E07B00", "#1F6FB2") for c in cards):
            cards.insert(0, ("✓ کار فوری‌ای نیست", "همه‌چیز مرتب است.", "#2E7D46", []))
        for i, (t, b, col, btns) in enumerate(cards):
            self.card(grid, t, b, col, btns, col=1 - i % 2, row=i // 2)
        # quick actions
        qa = tk.Frame(self.inner, bg=P["app"])
        qa.pack(fill="x", pady=(10, 0))
        for txt, key in (("⬇ ثبت فروش روزانه", "sales"), ("فروش دستی", "manual"), ("ثبت ادج", "edge"),
                         ("ورود کالا", "receive"), ("سفارش به ساپلایر", "planner")):
            perm = {k: p for _, _, k, p in App.NAV}.get(key)
            if perm and not app.can(perm):
                continue
            ttk.Button(qa, text=txt, command=lambda k=key: app.nav(k)).pack(side="right", padx=(0, 8))


def setup_steps(app):
    """first-run checklist: (text, done, button label, command)"""
    db = app.db
    rows = app.rows
    has_stock = any((r["oil"] or 0) or (r["edged"] or 0) for r in rows)
    has_sup = bool(db.one("SELECT 1 FROM suppliers LIMIT 1"))
    has_mat = bool(db.one("SELECT 1 FROM materials WHERE use_10 OR use_30 OR use_50 OR use_100 OR use_b80 OR use_b150 LIMIT 1"))
    in_drive = in_google_drive(db.folder)
    has_sales = bool(db.one("SELECT 1 FROM batches WHERE kind IN ('sale_site','sale_shop','sale_manual') LIMIT 1"))
    if app.local.get("setup_hidden"):
        return [("", True, "", None)]
    return [
        ("پوشه‌ی داده در Google Drive", in_drive, "انتخاب پوشه", lambda: app.nav("settings")),
        ("تعریف ساپلایرها", has_sup, "ساپلایرها", lambda: app.nav("suppliers")),
        ("ورود موجودی عطرها (اکسل یا انبارگردانی)", has_stock, "ورود اکسل موجودی", app.import_stock),
        ("مواد اولیه و مصرف هر سایز (والف، توق…)", has_mat, "مواد اولیه", lambda: app.nav("materials")),
        ("اولین ثبت فروش", has_sales, "ثبت فروش", lambda: app.nav("sales")),
    ]


# --------------------------------------------------------------------------- STOCK
class StockSection(tk.Frame):
    VIEWS = (("all", "همه"), ("order", "نیاز به سفارش"), ("edge", "نیاز به ادج"), ("low", "رو به اتمام"),
             ("neg", "موجودی منفی"), ("transit", "در راه"), ("off", "غیرفعال‌ها"))
    VIEW_COND = {"all": "همه", "order": "نیاز به سفارش دارد", "edge": "نیاز به ادج", "low": "کمتر از N روز موجودی",
                 "neg": "موجودی منفی", "transit": "در راه (سفارش باز)", "off": "غیرفعال‌ها"}
    DEFAULT_COLS = ("code", "name", "edged", "ready", "oil", "days", "suggest", "tags")
    HEAD_TIPS = {"code": "کد عطر", "name": "برند و اسم عطر", "supplier": "ساپلایر همیشگی این عطر",
                 "#0": "تگ‌های دستی و خودکار عطر", "tags": "تگ‌های دستی و خودکار عطر",
                 "oil": "اویل خام (ادج‌نشده) به گرم", "edged": "عطر آماده (اویل + الکل) به گرم؛ فروش از این کم می‌شود",
                 "potential": "کل موجودی به گرم عطر: ادج‌شده + عطر داخل شیشه‌های آماده + اویل × (۱ + نسبت الکل)",
                 "ready": "شیشه‌های آماده‌ی بسته‌بندی‌شده (جزو موجودی حساب می‌شوند)",
                 "daily": "میانگین گرم ادج‌شده که هر روز فروش می‌رود (از فروش‌های ثبت‌شده‌ی دوره‌ی اخیر)",
                 "days": "با همین سرعت فروش، کل موجودی چند روز دیگر تمام می‌شود",
                 "on_order": "اویلی که سفارش داده شده و هنوز نرسیده (گرم)",
                 "suggest": "اویلی که برنامه پیشنهاد می‌کند سفارش بدهید (گرم)",
                 "price": "آخرین قیمت خرید اویل (به ازای هر گرم) و تغییرش نسبت به قبلی"}

    def __init__(self, app, parent):
        super().__init__(parent, bg=P["app"])
        self.app = app
        W = P["white"]
        # quick views
        vb = tk.Frame(self, bg=P["app"])
        vb.pack(fill="x", padx=18, pady=(8, 0))
        tk.Label(vb, text="نما:", bg=P["app"], fg=P["muted"], font=app.F["small"]).pack(side="right", padx=(0, 6))
        self.view_btns = {}
        for k, lbl in self.VIEWS:
            b = tk.Label(vb, text=lbl, bg=P["white"], fg=P["brown"], font=app.F["base"], padx=12, pady=4, cursor="hand2",
                         highlightbackground=P["beige"], highlightthickness=1)
            b.pack(side="right", padx=3)
            b.bind("<Button-1>", lambda e, k=k: self.set_view(k))
            self.view_btns[k] = b
        self.menu_cols = ttk.Menubutton(vb, text="ستون‌ها", direction="below")
        self.menu_cols.pack(side="left")
        self.btn_export = ttk.Button(vb, text="خروجی اکسل", command=app.export_excel)
        self.btn_import = ttk.Button(vb, text="ورود و خروج داده…", command=lambda: DataCenterPage(app))
        self.btn_tmpl = ttk.Button(vb, text="گزارش‌ها…", command=lambda: ReportsPage(app))
        self.btn_new = ttk.Button(vb, text="+ عطر جدید", command=lambda: NewPerfumeDialog(app))
        self.vb = vb
        # filters
        fc = tk.Frame(self, bg=W, highlightbackground=P["beige"], highlightthickness=1)
        fc.pack(fill="x", padx=18, pady=(8, 0))
        fi = ttk.Frame(fc, padding=(10, 6))
        fi.pack(fill="x")
        ttk.Label(fi, text="جستجو:").pack(side="right")
        self.f_text = tk.StringVar()
        e = ttk.Entry(fi, textvariable=self.f_text, width=14, justify="right")
        e.pack(side="right", padx=(4, 12))
        e.bind("<KeyRelease>", lambda ev: self.fill())
        self.search_entry = e
        self.f_sup_lbl = ttk.Label(fi, text="ساپلایر:")
        self.f_sup_lbl.pack(side="right")
        self.f_sup = tk.StringVar(value="همه")
        self.f_sup_cb = ttk.Combobox(fi, textvariable=self.f_sup, state="readonly", width=11, justify="right")
        self.f_sup_cb.pack(side="right", padx=(4, 12))
        self.f_sup_cb.bind("<<ComboboxSelected>>", lambda ev: self.fill())
        ttk.Label(fi, text="تگ:").pack(side="right")
        self.f_tag = tk.StringVar(value="همه")
        self.f_tag_cb = ttk.Combobox(fi, textvariable=self.f_tag, state="readonly", width=10, justify="right")
        self.f_tag_cb.pack(side="right", padx=(4, 12))
        self.f_tag_cb.bind("<<ComboboxSelected>>", lambda ev: self.fill())
        ttk.Label(fi, text="شرط:").pack(side="right")
        self.CONDS = ["همه", "نیاز به سفارش دارد", "کمتر از N روز موجودی", "نیاز به ادج", "ادج‌شده کمتر از",
                      "کل (اگر اویل ادج شود) کمتر از", "اویل کمتر از", "در راه (سفارش باز)", "بدون فروش در دوره",
                      "بدون ساپلایر", "موجودی منفی", "غیرفعال‌ها"]
        self.f_cond = tk.StringVar(value="همه")
        cb = ttk.Combobox(fi, textvariable=self.f_cond, state="readonly", width=20, justify="right", values=self.CONDS)
        cb.pack(side="right", padx=4)
        self.f_cond_cb = cb
        cb.bind("<<ComboboxSelected>>", lambda ev: self.on_cond())
        self.f_val = tk.StringVar(value="150")
        self.f_val_e = ttk.Entry(fi, textvariable=self.f_val, width=6, justify="center")
        self.f_val_e.pack(side="right", padx=4)
        self.f_val_e.bind("<KeyRelease>", lambda e_: self.fill())
        self.f_unit = ttk.Label(fi, text="گرم")
        self.f_unit.pack(side="right")
        ttk.Button(fi, text="✕ فیلترها", style="Small.TButton", command=self.clear_filters).pack(side="left")
        # table + side panel
        body = tk.Frame(self, bg=P["app"])
        body.pack(fill="both", expand=True, padx=18, pady=(8, 0))
        self.panel = PerfumePanel(app, body)
        self.panel.pack(side="left", fill="y", padx=(0, 10))
        card = tk.Frame(body, bg=W, highlightbackground=P["beige"], highlightthickness=1)
        card.pack(side="left", fill="both", expand=True)
        ci = ttk.Frame(card, padding=6)
        ci.pack(fill="both", expand=True)
        cols = ("price", "suggest", "on_order", "days", "daily", "potential", "oil", "ready", "edged", "tags", "supplier",
                "name", "code")
        self.HEADS = {"code": "کد", "name": "عطر", "supplier": "ساپلایر", "tags": "تگ‌ها", "oil": "اویل",
                      "edged": "ادج‌شده", "potential": "کل موجودی", "daily": "مصرف روزانه", "days": "روز تا اتمام",
                      "on_order": "در راه", "suggest": "پیشنهاد سفارش", "price": "آخرین قیمت", "ready": "آماده"}
        widths = {"code": 54, "name": 170, "supplier": 90, "tags": 130, "oil": 70, "edged": 76, "potential": 90,
                  "daily": 80, "days": 80, "on_order": 62, "suggest": 92, "price": 110, "ready": 120}
        try:
            self.chips = ChipRenderer(height=20)
        except Exception:
            self.chips = None
        self.chip_imgs = {}
        if self.chips:
            cols = tuple(c for c in cols if c != "tags")
        self.cols = cols
        self.tv = ttk.Treeview(ci, columns=cols, show=("tree headings" if self.chips else "headings"), selectmode="extended")
        if self.chips:
            self.tv.heading("#0", text="تگ‌ها", command=lambda: self.sort_by("tags"))
            self.tv.column("#0", width=130, minwidth=80, stretch=True, anchor="e")
        for c in cols:
            self.tv.heading(c, text=self.HEADS[c], command=lambda c=c: self.sort_by(c))
            self.tv.column(c, width=widths[c], minwidth=50, anchor="e" if c in ("name", "supplier", "tags") else "center",
                           stretch=c in ("name",))
        sb = ttk.Scrollbar(ci, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        self.tv.pack(side="left", fill="both", expand=True)
        self.tv.tag_configure("neg", background=P["err_bg"], foreground=P["err"])
        self.tv.tag_configure("off", foreground="#A89E94")
        self.tv.bind("<<TreeviewSelect>>", lambda e: self.panel.show(self.sel_code()))
        self.tv.bind("<Double-1>", lambda e: app.edit_selected())
        self.tv.bind("<Return>", lambda e: app.edit_selected())
        self.tv.bind("<Button-3>", self.context_menu)
        self.tv.bind("<Button-2>", self.context_menu)
        Tooltip(self.tv, heading_tips=self.HEAD_TIPS)
        app.bind("<Control-f>", lambda e: (self.search_entry.focus_set(), self.search_entry.select_range(0, "end")))
        app.bind("<F5>", lambda e: app.sync_now())
        self.sort_col, self.sort_rev = "code", False
        foot = tk.Frame(self, bg=P["app"])
        foot.pack(fill="x", padx=18, pady=5)
        self.foot_lbl = tk.Label(foot, text="", bg=P["app"], fg=P["brown"], font=app.F["base"])
        self.foot_lbl.pack(side="right")
        tk.Label(foot, text="راست‌کلیک روی عطر: کارها   ·   موس روی عنوان ستون‌ها: توضیح   ·   Ctrl+F جستجو",
                 bg=P["app"], fg=P["muted"], font=app.F["small"]).pack(side="left")
        self.rebuild_for_user(fill=False)
        self.on_cond(fill=False)
        self.mark_view("all")

    # ---- shortcuts to app data
    @property
    def rows(self):
        return self.app.rows

    @property
    def db(self):
        return self.app.db

    def sel_code(self):
        s = self.tv.selection()
        return s[0] if s else None

    def select(self, code):
        if not self.tv.exists(code):
            self.clear_filters()
        if self.tv.exists(code):
            self.tv.selection_set(code)
            self.tv.focus(code)
            self.tv.see(code)
            self.panel.show(code)

    # ---- columns
    def hidden_cols(self):
        h = set()
        if not self.app.can("prices"):
            h.add("price")
        if not self.app.can("view_suppliers"):
            h.add("supplier")
        return h

    def visible_cols(self):
        want = self.app.local.get("columns") or list(self.DEFAULT_COLS)
        if "ready" not in want and not self.app.local.get("ready_col_seen"):
            want = list(want) + ["ready"]          # new column of 3.2: shown once by default
        hid = self.hidden_cols()
        return [c for c in self.cols if c in want and c not in hid]

    def rebuild_for_user(self, fill=True):
        """show only what the logged-in user may see"""
        app = self.app
        for b in (self.btn_export, self.btn_import, self.btn_tmpl, self.btn_new):
            b.pack_forget()
        if app.can("new_perfume"):
            self.btn_new.pack(side="left", padx=6)
        if app.can("export"):
            self.btn_export.pack(side="left", padx=(0, 6))
        if app.can("count"):
            self.btn_import.pack(side="left")
            self.btn_tmpl.pack(side="left", padx=6)
        if app.can("view_suppliers"):
            if not self.f_sup_cb.winfo_manager():
                self.f_sup_lbl.pack(side="right", after=self.search_entry)
                self.f_sup_cb.pack(side="right", padx=(4, 12), after=self.f_sup_lbl)
        else:
            self.f_sup.set("همه")
            self.f_sup_lbl.pack_forget()
            self.f_sup_cb.pack_forget()
        conds = [c for c in self.CONDS if app.can("view_suppliers") or "ساپلایر" not in c]
        self.f_cond_cb.configure(values=conds)
        self.build_cols_menu()
        if fill:
            self.fill()

    def build_cols_menu(self):
        m = tk.Menu(self.menu_cols, tearoff=0, font=self.app.F["base"])
        self.col_vars = {}
        cur = set(self.visible_cols())
        hid = self.hidden_cols()
        for c in reversed(self.cols):
            if c in hid:
                continue
            v = tk.BooleanVar(value=c in cur)
            self.col_vars[c] = v
            m.add_checkbutton(label=self.HEADS[c], variable=v, command=self.apply_cols)
        m.add_separator()
        m.add_command(label="پیش‌فرض", command=lambda: (self.app.local.pop("columns", None), save_local(self.app.local),
                                                        self.build_cols_menu(), self.apply_cols(save=False)))
        self.menu_cols["menu"] = m
        self.apply_cols(save=False)

    def apply_cols(self, save=True):
        if save:
            self.app.local["columns"] = [c for c, v in self.col_vars.items() if v.get()] + (["tags"] if self.chips else [])
            self.app.local["ready_col_seen"] = True
            save_local(self.app.local)
        vis = self.visible_cols()
        self.tv["displaycolumns"] = vis or ["code", "name"]
        if self.chips:
            self.tv["show"] = "tree headings" if "tags" in (self.app.local.get("columns") or self.DEFAULT_COLS) else "headings"

    # ---- views
    def mark_view(self, key):
        for k, b in self.view_btns.items():
            on = k == key
            b.configure(bg=P["copper"] if on else P["white"], fg="white" if on else P["brown"])

    def set_view(self, key):
        self.f_cond.set(self.VIEW_COND[key])
        if key == "low":
            self.f_val.set(fmt_g(self.db.settings.get("alert_days") or 14).replace(",", ""))
        if key == "order":
            self.sort_col, self.sort_rev = "suggest", True
        elif key == "low":
            self.sort_col, self.sort_rev = "days", False
        else:
            self.sort_col, self.sort_rev = "code", False
        self.mark_view(key)
        self.on_cond()

    def on_cond(self, fill=True):
        c = self.f_cond.get()
        needs = "کمتر از" in c
        self.f_val_e.configure(state="normal" if needs else "disabled")
        self.f_unit.configure(text="روز" if "روز" in c else "گرم")
        if "روز" in c and (num(self.f_val.get()) or 0) > 365:
            self.f_val.set("14")
        k = {v: k for k, v in self.VIEW_COND.items()}.get(c)
        self.mark_view(k)
        if fill:
            self.fill()

    def refresh(self):
        sups = ["همه", "بدون ساپلایر"] + [r["name"] for r in self.db.q("SELECT name FROM suppliers ORDER BY name")]
        self.f_sup_cb.configure(values=sups)
        tags = ["همه", "بدون تگ"] + [r["name"] for r in self.db.q("SELECT name FROM tags ORDER BY name")]
        self.f_tag_cb.configure(values=tags)
        self.chip_imgs = {}
        self.fill()
        self.panel.show(self.panel.code)

    def context_menu(self, e):
        iid = self.tv.identify_row(e.y)
        if not iid:
            return
        if iid not in self.tv.selection():
            self.tv.selection_set(iid)
        app = self.app
        r = {x["code"]: x for x in self.rows}.get(iid)
        m = tk.Menu(self, tearoff=0, font=app.F["base"])
        if app.can("edge"):
            m.add_command(label="ثبت ادج", command=app.do_edge)
        if app.can("receive"):
            m.add_command(label="ورود کالا (خرید اویل)", command=app.do_purchase)
        if app.can("manual"):
            m.add_command(label="فروش دستی", command=lambda: ManualSaleWindow(app, prefill=iid))
        if app.can("orders"):
            m.add_command(label="افزودن به سبد سفارش", command=lambda: add_to_basket(app, [x["code"] for x in app.selected(one=False) or []]))
        if app.can("count"):
            m.add_command(label="تغییر دستی موجودی", command=app.do_adjust)
        m.add_command(label="جزئیات کامل / قیمت‌ها / تاریخچه", command=app.edit_selected)
        if app.can("manage"):
            m.add_separator()
            m.add_command(label=("غیرفعال کردن" if r and r["active"] else "فعال کردن"), command=app.toggle_active)
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()

    def clear_filters(self):
        self.f_text.set("")
        self.f_sup.set("همه")
        self.f_tag.set("همه")
        self.f_cond.set("همه")
        self.on_cond()

    def filtered(self):
        t = L.norm_search(self.f_text.get()) if self.f_text.get().strip() else ""
        sup, tag, cond = self.f_sup.get(), self.f_tag.get(), self.f_cond.get()
        val = num(self.f_val.get(), 0) or 0
        edge_set = {c["row"]["code"] for c in edge_candidates(self.app)} if cond == "نیاز به ادج" else set()
        out = []
        for r in self.rows:
            if cond == "غیرفعال‌ها":
                if r["active"]:
                    continue
            elif not r["active"]:
                continue
            if t and not search_hit(t, r):
                continue
            if sup == "بدون ساپلایر" and r["supplier"]:
                continue
            if sup not in ("همه", "بدون ساپلایر") and r["supplier"] != sup:
                continue
            tn = [x["name"] for x in r["tags"]]
            if tag == "بدون تگ" and tn:
                continue
            if tag not in ("همه", "بدون تگ") and tag not in tn:
                continue
            e, o, p = r["edged"] or 0, r["oil"] or 0, r["potential"]
            if cond == "ادج‌شده کمتر از" and not e < val:
                continue
            if cond == "کل (اگر اویل ادج شود) کمتر از" and not p < val:
                continue
            if cond == "اویل کمتر از" and not o < val:
                continue
            if cond == "نیاز به سفارش دارد" and not r["suggest"] > 0:
                continue
            if cond == "کمتر از N روز موجودی" and not (r["days_left"] is not None and r["days_left"] < val):
                continue
            if cond == "نیاز به ادج" and r["code"] not in edge_set:
                continue
            if cond == "در راه (سفارش باز)" and not r["on_order"] > 0:
                continue
            if cond == "بدون فروش در دوره" and r["sold"] > 0:
                continue
            if cond == "بدون ساپلایر" and r["supplier"]:
                continue
            if cond == "موجودی منفی" and not (e < 0 or o < 0):
                continue
            out.append(r)
        big = 10 ** 9
        key = {"code": lambda r: code_key(r["code"]), "name": lambda r: (r["brand"] or "", r["name"] or ""),
               "supplier": lambda r: r["supplier"], "tags": lambda r: ",".join(x["name"] for x in r["tags"]),
               "oil": lambda r: r["oil"] or 0, "edged": lambda r: r["edged"] or 0,
               "potential": lambda r: r["potential"], "suggest": lambda r: r["suggest"],
               "ready": lambda r: sum(ready_counts(r).values()),
               "daily": lambda r: r["daily"], "on_order": lambda r: r["on_order"],
               "days": lambda r: r["days_left"] if r["days_left"] is not None else big,
               "price": lambda r: r["prices"][-1]["price"] if r["prices"] else -1}[self.sort_col]
        out.sort(key=key, reverse=self.sort_rev)
        return out

    def chip_image(self, tags):
        key = tuple((t["name"], tag_color(t)) for t in tags)
        if not key:
            return None
        img = self.chip_imgs.get(key)
        if img is None:
            try:
                import base64
                data = self.chips.strip(tags)
                img = tk.PhotoImage(master=self, data=base64.b64encode(data).decode("ascii"))
            except Exception:
                img = ""
            self.chip_imgs[key] = img
        return img or None

    def sort_by(self, c):
        self.sort_rev = (not self.sort_rev) if self.sort_col == c else c in (
            "suggest", "potential", "oil", "edged", "daily", "on_order")
        self.sort_col = c
        self.fill()

    def fill(self):
        sel = set(self.tv.selection())
        self.tv.delete(*self.tv.get_children())
        rows = self.filtered()
        for r in rows:
            e, o, p = r["edged"] or 0, r["oil"] or 0, r["potential"]
            tag = "off" if not r["active"] else ("neg" if (e < 0 or o < 0) else "")
            pr = r["prices"][-1] if r["prices"] else None
            ptxt = ""
            if pr:
                ptxt = fmt_money(pr["price"])
                if len(r["prices"]) > 1 and r["prices"][-2]["price"]:
                    ch = (pr["price"] - r["prices"][-2]["price"]) / r["prices"][-2]["price"] * 100
                    ptxt += "  (%s%.0f%%)" % ("▲" if ch > 0 else ("▼" if ch < 0 else ""), abs(ch))
            v = {"code": r["code"], "name": ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(),
                 "supplier": r["supplier"], "tags": "، ".join(x["name"] for x in r["tags"]),
                 "oil": fmt_g(o), "edged": fmt_g(e), "potential": fmt_g(p),
                 "daily": fmt_g(r["daily"]) if r["daily"] else "—",
                 "days": ("%d" % r["days_left"]) if r["days_left"] is not None else "—",
                 "on_order": fmt_g(r["on_order"]) if r["on_order"] else "",
                 "suggest": fmt_g(r["suggest"]) if r["suggest"] else "—", "price": ptxt,
                 "ready": ready_text(r, short=True)}
            kw = {}
            if self.chips:
                img = self.chip_image(r["tags"])
                if img is not None:
                    kw["image"] = img
            self.tv.insert("", "end", iid=r["code"], tags=(tag,), values=[v[c] for c in self.cols], **kw)
        for s in sel:
            if self.tv.exists(s):
                self.tv.selection_add(s)
        if self.app.can("view_totals"):
            fe = sum(r["edged"] or 0 for r in rows)
            fo = sum(r["oil"] or 0 for r in rows)
            fr = sum(self.db.ready_grams(r) for r in rows)
            nb = sum(sum(ready_counts(r).values()) for r in rows)
            fs = sum(r["suggest"] for r in rows)
            self.foot_lbl.configure(text="%d عطر   |   ادج‌شده: %s   |   آماده: %s شیشه (%s)   |   اویل: %s   |   پیشنهاد سفارش: %s اویل" % (
                len(rows), fmt_weight(fe), fmt_g(nb), fmt_weight(fr), fmt_weight(fo), fmt_weight(fs)))
        else:
            self.foot_lbl.configure(text="%d عطر" % len(rows))



# --------------------------------------------------------------------------- users & permissions
# permission key, label, group, short help (shown as a tooltip in «کاربران و دسترسی‌ها»)
PERM_DEFS = (
    ("view_stock", "جدول موجودی عطرها", "see", "لیست عطرها و موجودی هر عطر (گرم اویل، ادج‌شده و آماده‌ها)"),
    ("view_totals", "جمع کل‌ها", "see", "جمع کل اویل و عطرها، جمع آماده‌ها، جمع فروش و گرم‌ها در پایین جدول‌ها و گزارش‌ها"),
    ("prices", "قیمت‌ها و مبلغ‌ها", "see", "قیمت خرید، مبلغ سفارش‌ها، ارزش انبار و نمودار قیمت"),
    ("view_suppliers", "ساپلایرها", "see", "اسم و تلفن ساپلایر هر عطر"),
    ("export", "خروجی اکسل از لیست کامل", "see", "گرفتن فایل اکسل از کل جدول موجودی"),
    ("reports", "گزارش‌ها", "see", "بخش «گزارش‌دهی»: فروش، مصرف، موجودی در تاریخ، پیش‌بینی و… با خروجی اکسل و PDF"),
    ("activity", "گزارش فعالیت کاربران", "see", "چه کسی چه کاری کرده"),
    ("files", "فایل‌های واردشده", "see", "لیست فایل‌هایی که به برنامه داده شده و باز کردن دوباره‌شان"),
    ("sales", "ثبت فروش روزانه", "do", "ورود PDF سایت و اکسل فروش حضوری"),
    ("manual", "فروش دستی", "do", "فروش خارج از سایت"),
    ("edge", "ثبت ادج", "do", "اویل → عطر ادج‌شده"),
    ("ready", "عطرهای آماده", "do", "بسته‌بندی عطر آماده و اصلاح تعداد آماده‌ها"),
    ("testers", "تستر فروشگاه", "do", "پر کردن تستر ویترین از عطر ادج‌شده و دیدن مصرف تسترها"),
    ("receive", "ورود کالا", "do", "رسیدن اویل، عطر و مواد اولیه"),
    ("orders", "سفارش به ساپلایر", "do", "سبد سفارش و سفارش‌های در راه"),
    ("count", "انبارگردانی و اصلاح موجودی", "do", "تغییر دستی موجودی و ورود اکسل موجودی"),
    ("bulk", "ورود و خروج انبار با اکسل", "do", "در «ورود و خروج داده»: ثبت گروهی ادج، ورود، خروج و فروش با یک فایل اکسل"),
    ("materials", "مواد اولیه و ملزومات", "do", "شیشه، جعبه، الکل و…"),
    ("new_perfume", "تعریف عطر جدید", "do", "اضافه کردن عطر تازه (دستی یا از سایت)"),
    ("manage", "ویرایش عطر، تگ‌ها و ساپلایرها", "do", "تغییر اسم، تگ و ساپلایر عطرها و تعریف تگ و ساپلایر"),
    ("undo", "لغو ثبت‌ها", "do", "برگرداندن یک ثبت (فروش، ادج، ورود…)"),
    ("settings", "تنظیمات", "do", "عددهای پیش‌فرض، پوشه‌ی داده و…"),
)
PERMS = tuple((k, lbl) for k, lbl, _, _ in PERM_DEFS)
ALL_PERMS = tuple(k for k, _ in PERMS) + ("users",)      # «users» belongs only to the general manager
SECRET_PERMS = ("view_totals", "prices", "view_suppliers", "export")
ROLES = (("admin", "مدیر کل", ALL_PERMS),
         ("manager", "مسئول انبار", ("view_stock", "view_suppliers", "reports", "files", "sales", "manual", "edge", "ready", "testers",
                                     "receive", "orders", "count", "bulk", "materials", "new_perfume", "manage", "undo")),
         ("staff", "کارمند", ("view_stock", "sales", "manual", "edge", "ready", "testers", "receive", "count")),
         ("viewer", "فقط مشاهده", ("view_stock", "reports")))
ROLE_NAMES = {k: n for k, n, _ in ROLES}
ROLE_NAMES["custom"] = "کاربر"
SIMPLE_KEYS = ("home", "stock", "sales", "manual", "edge", "ready", "testers", "receive", "planner")
# version 3.0/3.1 stored permission lists without the keys added in 3.2 -> carry the old meaning over
_PERM_IMPLIED = {"count": ("bulk",), "reports": ("activity",), "manage": ("new_perfume", "view_suppliers"),
                 "undo": ("files",), "edge": ("ready", "testers"), "orders": ("view_suppliers",)}
_PERMS_32 = {"view_totals", "view_suppliers", "export", "activity", "files", "ready", "bulk", "new_perfume"}


def users_exist(db):
    try:
        return bool(db.one("SELECT 1 FROM users WHERE COALESCE(active,1)=1 LIMIT 1"))
    except sqlite3.DatabaseError:
        return False


def is_admin(user):
    return user is not None and (user["role"] or "") == "admin"


def user_perms(user):
    if user is None:
        return set(ALL_PERMS)
    if is_admin(user):
        return set(ALL_PERMS)
    try:
        lst = json.loads(user["perms"]) if user["perms"] else None
    except (ValueError, TypeError):
        lst = None
    if lst is None:
        lst = list(dict((k, p) for k, _, p in ROLES).get(user["role"] or "staff", ()))
        if user["role"] == "manager":
            # 3.0/3.1 «مسئول انبار» could see prices; from 3.2 only the general manager does
            pass
        return set(lst) - {"users"}
    have = set(lst)
    if not (have & _PERMS_32):
        for k, extra in _PERM_IMPLIED.items():
            if k in have:
                have.update(extra)
    return have - {"users"}


def can(db, user, perm):
    """before the first user exists the app shows only the «create general manager» window"""
    if user is None:
        return not users_exist(db) if db is not None else True
    return perm in user_perms(user)


def hash_pw(pw, salt):
    return hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), bytes.fromhex(salt), 120000).hex()


def check_pw(user, pw):
    return bool(user and user["salt"] and hash_pw(pw, user["salt"]) == user["pw_hash"])


def display_name(user):
    if user is None:
        return ""
    try:
        fn = user["full_name"]
    except (IndexError, KeyError):
        fn = None
    return (fn or "").strip() or user["name"]


def find_user(db, username):
    """case- and digit-insensitive username lookup (Persian/Arabic digits, surrounding spaces)"""
    want = L.norm_search(username or "").strip().lower()
    if not want:
        return None
    for u in db.q("SELECT * FROM users"):
        if L.norm_search(u["name"] or "").strip().lower() == want:
            return u
    return None


class LoginDialog(tk.Toplevel):
    """username + password (version 3.2: no «remember me»; every start asks for the password)"""

    def __init__(self, app, first=False):
        super().__init__(app)
        self.app, self.result, self.first = app, None, first
        self.fails, self.locked_until = 0, None
        self.title(("تعریف مدیر کل" if first else "ورود") + " — %s" % APP_TITLE)
        self.configure(bg=P["white"])
        self.resizable(False, False)
        f = ttk.Frame(self, padding=24)
        f.pack(fill="both", expand=True)
        logo = getattr(app, "logo", None) or L.logo_image(self)
        self._logo = logo
        r = 0
        if logo:
            tk.Label(f, image=logo, bg=P["white"]).grid(row=r, column=0, columnspan=2, pady=(0, 10))
            r += 1
        ttk.Label(f, text="ساخت حساب «مدیر کل»" if first else "ورود به کنترل موجودی", font=app.F["title"]).grid(
            row=r, column=0, columnspan=2, pady=(0, 6))
        r += 1
        if first:
            ttk.Label(f, text="هنوز هیچ کاربری تعریف نشده. اول حساب مدیر کل (خودتان) را بسازید.\n"
                              "از این به بعد فقط کسانی وارد می‌شوند که مدیر کل برایشان نام کاربری و رمز بسازد.",
                      style="Muted.TLabel", justify="right", wraplength=360).grid(row=r, column=0, columnspan=2, pady=(0, 8))
            r += 1
        self.v = {}
        fields = [("user", "نام کاربری:", "", "")]
        if first:
            fields.append(("full", "اسم نمایشی:", "", ""))
        fields.append(("pw", "رمز عبور:", "", "•"))
        if first:
            fields.append(("pw2", "تکرار رمز:", "", "•"))
        self.ents = {}
        names = [] if first else [u["name"] for u in app.db.q("SELECT name FROM users WHERE COALESCE(active,1)=1 "
                                                              "ORDER BY CASE role WHEN 'admin' THEN 0 ELSE 1 END, name")]
        for key, lbl, val, show in fields:
            ttk.Label(f, text=lbl).grid(row=r, column=1, sticky="e", pady=4)
            sv = tk.StringVar(value=val)
            if key == "user" and names:
                e = ttk.Combobox(f, textvariable=sv, width=24, justify="center", values=names)
            else:
                e = ttk.Entry(f, textvariable=sv, width=26, justify="center", show=show)
            e.grid(row=r, column=0, pady=4)
            self.v[key] = sv
            self.ents[key] = e
            r += 1
        if not first and app.local.get("last_login") in names:
            self.v["user"].set(app.local.get("last_login"))
        elif not first and len(names) == 1:
            self.v["user"].set(names[0])
        self.msg = ttk.Label(f, text="", foreground=P["err"], wraplength=360, justify="right")
        self.msg.grid(row=r, column=0, columnspan=2, pady=(6, 0))
        r += 1
        bb = ttk.Frame(f)
        bb.grid(row=r, column=0, columnspan=2, pady=(10, 0), sticky="ew")
        ttk.Button(bb, text="ساخت و ورود" if first else "ورود", style="Accent.TButton", command=self.ok).pack(side="right")
        ttk.Button(bb, text="بستن برنامه", command=self.cancel).pack(side="left")
        self.bind("<Return>", lambda e: self.ok())
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry("+%d+%d" % ((sw - self.winfo_reqwidth()) // 2, (sh - self.winfo_reqheight()) // 3))
        (self.ents["pw"] if (not first and self.v["user"].get()) else self.ents["user"]).focus_set()
        self.grab_set()

    def ok(self):
        if self.first:
            return self.create_admin()
        now = datetime.datetime.now()
        if self.locked_until and now < self.locked_until:
            return self.msg.configure(text="چند بار رمز اشتباه وارد شد. %d ثانیه صبر کنید." % (self.locked_until - now).seconds)
        u = find_user(self.app.db, self.v["user"].get())
        if not u or not check_pw(u, self.v["pw"].get()):
            self.fails += 1
            self.v["pw"].set("")
            if self.fails >= 5:
                self.locked_until = now + datetime.timedelta(seconds=30)
                self.fails = 0
                return self.msg.configure(text="۵ بار اشتباه. ۳۰ ثانیه صبر کنید.")
            return self.msg.configure(text="نام کاربری یا رمز درست نیست.")
        if not (u["active"] is None or u["active"]):
            return self.msg.configure(text="این حساب غیرفعال شده است. با مدیر کل تماس بگیرید.")
        self.result = u
        self.destroy()

    def create_admin(self):
        db = self.app.db
        name = self.v["user"].get().strip()
        pw, pw2 = self.v["pw"].get(), self.v["pw2"].get()
        if not name:
            return self.msg.configure(text="نام کاربری را بنویسید.")
        if len(pw) < 4:
            return self.msg.configure(text="رمز حداقل ۴ حرف باشد.")
        if pw != pw2:
            return self.msg.configure(text="رمز و تکرارش یکی نیستند.")
        if users_exist(db):          # created meanwhile on another computer
            return self.msg.configure(text="روی کامپیوتر دیگری مدیر کل ساخته شده. برنامه را ببندید و دوباره باز کنید.")
        salt = os.urandom(16).hex()
        uid = new_id()
        with db.tx("ساخت حساب مدیر کل %s" % name) as con:
            con.execute("INSERT INTO users(id, name, salt, pw_hash, role, perms, active, created, full_name) "
                        "VALUES(?,?,?,?,?,?,?,?,?)", (uid, name, salt, hash_pw(pw, salt), "admin", None, 1, now_iso(),
                                                      self.v["full"].get().strip() or name))
        self.result = db.one("SELECT * FROM users WHERE id=?", (uid,))
        self.destroy()

    def cancel(self):
        self.result = None
        self.destroy()


def find_data_folders(limit=6):
    """folders that hold this app's data (journal-*.jsonl) inside Google Drive, searched a few levels deep"""
    roots = []
    if L.IS_WIN:
        import string
        for d in string.ascii_uppercase[3:]:
            r = "%s:\\" % d
            if os.path.isdir(r) and in_google_drive(r):
                roots.append(r)
    home = os.path.expanduser("~")
    cs = os.path.join(home, "Library", "CloudStorage")
    if os.path.isdir(cs):
        roots += [os.path.join(cs, n) for n in os.listdir(cs) if n.lower().startswith("googledrive")]
    for n in ("Google Drive", "My Drive", "GoogleDrive"):
        if os.path.isdir(os.path.join(home, n)):
            roots.append(os.path.join(home, n))
    found = []
    t0 = datetime.datetime.now()

    def walk(p, depth):
        if len(found) >= limit or depth > 4 or (datetime.datetime.now() - t0).total_seconds() > 20:
            return
        try:
            names = os.listdir(p)
        except OSError:
            return
        if any(n.startswith("journal-") and ".jsonl" in n for n in names):
            found.append(p)
            return
        for n in names:
            if n.startswith(".") or n.startswith("$"):
                continue
            q = os.path.join(p, n)
            if os.path.isdir(q):
                walk(q, depth + 1)
    for r in roots:
        walk(r, 0)
    return found


class FirstRunDialog(tk.Toplevel):
    """no user in the opened data folder: first connect the shared Google Drive data, only then make a manager"""

    def __init__(self, app):
        super().__init__(app)
        self.app, self.result = app, None
        self.title("راه‌اندازی — %s" % APP_TITLE)
        self.configure(bg=P["white"])
        self.resizable(False, False)
        f = ttk.Frame(self, padding=24)
        f.pack(fill="both", expand=True)
        logo = getattr(app, "logo", None) or L.logo_image(self)
        self._logo = logo
        if logo:
            tk.Label(f, image=logo, bg=P["white"]).pack(pady=(0, 10))
        ttk.Label(f, text="اتصال به داده‌ی برنامه", font=app.F["title"]).pack()
        ttk.Label(f, text="در پوشه‌ی داده‌ی این کامپیوتر هنوز هیچ کاربری نیست.\n"
                          "اگر برنامه روی کامپیوتر دیگری هم استفاده می‌شود، اول Google Drive را روی این کامپیوتر وصل کنید "
                          "و پوشه‌ی داده‌ی برنامه را انتخاب کنید؛ بعد با نام کاربری‌ای که مدیر کل ساخته وارد شوید.",
                  style="Muted.TLabel", wraplength=440, justify="right").pack(pady=(6, 10))
        self.st = ttk.Label(f, text="در حال جستجوی پوشه‌ی داده در Google Drive…", wraplength=440, justify="right")
        self.st.pack(anchor="e")
        self.found_f = ttk.Frame(f)
        self.found_f.pack(fill="x", pady=(6, 0))
        bb = ttk.Frame(f)
        bb.pack(fill="x", pady=(12, 0))
        ttk.Button(bb, text="انتخاب پوشه‌ی داده در Google Drive…", style="Accent.TButton", command=self.pick).pack(fill="x")
        ttk.Button(bb, text="⟳ جستجوی دوباره (بعد از وصل شدن Google Drive)", command=self.search).pack(fill="x", pady=4)
        ttk.Separator(f).pack(fill="x", pady=10)
        ttk.Button(f, text="این اولین کامپیوتر است — ساخت حساب مدیر کل", command=self.fresh).pack(fill="x")
        ttk.Button(f, text="بستن برنامه", command=self.cancel).pack(fill="x", pady=(4, 0))
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry("+%d+%d" % ((sw - self.winfo_reqwidth()) // 2, max(20, (sh - self.winfo_reqheight()) // 3)))
        self.grab_set()
        self.after(200, self.search)

    def search(self):
        self.st.configure(text="در حال جستجوی پوشه‌ی داده در Google Drive…")
        for w in self.found_f.winfo_children():
            w.destroy()

        def done(found, err):
            if not self.winfo_exists():
                return
            found = [p for p in (found or []) if os.path.normcase(os.path.abspath(p)) !=
                     os.path.normcase(os.path.abspath(self.app.db.folder))]
            if not found:
                self.st.configure(text="پوشه‌ی داده پیدا نشد. Google Drive را باز و وارد حساب کنید، چند دقیقه صبر کنید تا "
                                       "پوشه‌ها بیایند و «جستجوی دوباره» را بزنید؛ یا خودتان پوشه را انتخاب کنید.")
                return
            self.st.configure(text="پوشه‌ی داده پیدا شد:")
            for p in found:
                ttk.Button(self.found_f, text="✓ وصل شدن به:  %s" % p, command=lambda p=p: self.use(p)).pack(fill="x", pady=2)
        run_bg(self, find_data_folders, done)

    def pick(self):
        d = filedialog.askdirectory(parent=self, title="پوشه‌ی داده‌ی برنامه در Google Drive")
        if d:
            self.use(d)

    def use(self, d):
        if not journal_files(d):
            return messagebox.showwarning(self.title(), "در این پوشه داده‌ی برنامه نیست (فایل‌های journal-…).\n"
                                                        "پوشه‌ای را انتخاب کنید که روی کامپیوتر اصلی در تنظیمات برنامه "
                                                        "انتخاب شده.", parent=self)
        if not self.app.open_db(d):
            return
        if not users_exist(self.app.db):
            return messagebox.showinfo(self.title(), "به داده وصل شد ولی در آن هم هنوز کاربری تعریف نشده.\n"
                                                     "«ساخت حساب مدیر کل» را بزنید.", parent=self)
        self.result = "connected"
        self.destroy()

    def fresh(self):
        if not messagebox.askyesno(self.title(), "مطمئنید این اولین کامپیوتر است و داده‌ی برنامه روی کامپیوتر دیگری نیست؟\n\n"
                                                 "اگر روی کامپیوتر دیگری کاربر ساخته‌اید، اول Google Drive را وصل کنید و "
                                                 "پوشه‌ی داده را انتخاب کنید.", parent=self):
            return
        self.result = "fresh"
        self.destroy()

    def cancel(self):
        self.result = None
        self.destroy()


RESET_FILE = "بازنشانی-رمز.txt"


def reset_flow(app):
    """a file «بازنشانی-رمز.txt» in the data folder lets whoever can reach the folder set a new admin password"""
    db = app.db
    names = [n for n in os.listdir(db.folder) if n.lower().startswith("بازنشانی-رمز") or n.lower().startswith("reset")]
    if not names or not users_exist(db):
        return
    rec = (db.settings.get("recovery") or "").strip()
    if rec:
        try:
            with open(os.path.join(db.folder, names[0]), "r", encoding="utf-8-sig") as fh:
                given = fh.read().strip()
            salt, h = rec.split(":", 1)
            if not given or hash_pw(given, salt) != h:
                return          # wrong or missing code: behave as if there were no file
        except (OSError, ValueError):
            return
    admins = [u for u in db.q("SELECT * FROM users WHERE role='admin' ORDER BY name")] or \
        [u for u in db.q("SELECT * FROM users ORDER BY name")]
    from tkinter import simpledialog
    lst = "\n".join("%d) %s%s" % (i, u["name"], "" if (u["active"] is None or u["active"]) else " (غیرفعال)")
                    for i, u in enumerate(admins, 1))
    pick = simpledialog.askstring(APP_TITLE, "فایل «%s» در پوشه‌ی داده پیدا شد.\nرمز تازه برای کدام کاربر؟ شماره را بنویسید:\n\n%s"
                                  % (names[0], lst), parent=app)
    try:
        u = admins[int((pick or "").translate(_DIGITS).strip()) - 1]
    except (ValueError, IndexError):
        return
    pw = simpledialog.askstring(APP_TITLE, "رمز تازه برای «%s» (حداقل ۴ حرف):" % u["name"], show="•", parent=app)
    if not pw or len(pw) < 4:
        return messagebox.showwarning(APP_TITLE, "رمز عوض نشد (حداقل ۴ حرف).", parent=app)
    salt = os.urandom(16).hex()
    with db.tx("بازنشانی رمز %s با فایل بازنشانی" % u["name"]) as con:
        con.execute("UPDATE users SET salt=?, pw_hash=?, active=1, role='admin', perms=NULL WHERE id=?",
                    (salt, hash_pw(pw, salt), u["id"]))
    for n in names:
        try:
            os.remove(os.path.join(db.folder, n))
        except OSError:
            pass
    messagebox.showinfo(APP_TITLE, "رمز «%s» عوض شد. حالا با همین نام کاربری و رمز تازه وارد شوید." % u["name"], parent=app)
    app.local["last_login"] = u["name"]


def login_flow(app):
    """asks for username + password (or, the very first time, makes the general manager); exits on close"""
    db = app.db
    try:
        reset_flow(app)
    except Exception as e:
        messagebox.showerror(APP_TITLE, "بازنشانی رمز ممکن نشد:\n%s" % e, parent=app)
    if not users_exist(db):
        fr = FirstRunDialog(app)
        app.wait_window(fr)
        if not fr.result:
            app.destroy()
            sys.exit(0)
        db = app.db
    d = LoginDialog(app, first=not users_exist(db))
    app.wait_window(d)
    if not d.result:
        app.destroy()
        sys.exit(0)
    u = d.result
    app.local["last_login"] = u["name"]
    app.local.pop("remember", None)
    save_local(app.local)
    try:
        with db.tx("ورود %s" % display_name(u)) as con:
            con.execute("UPDATE users SET last_login=? WHERE id=?", (now_iso(), u["id"]))
    except Exception:
        pass
    return db.one("SELECT * FROM users WHERE id=?", (u["id"],)) or u


class UsersPage(Page):
    """only the general manager (مدیر کل) opens this page"""
    KEY = "users"

    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("کاربران و دسترسی‌ها")
        F = app.F
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        ttk.Label(m, text="فقط مدیر کل کاربر می‌سازد. هر کاربر با نام کاربری و رمزی که شما می‌سازید وارد می‌شود و فقط بخش‌هایی را "
                          "می‌بیند که برایش تیک بزنید. قیمت‌ها، جمع کل‌ها، ساپلایرها و خروجی اکسل کامل به‌طور پیش‌فرض فقط برای "
                          "مدیر کل است.",
                  style="App.TLabel", foreground=P["muted"], wraplength=1000, justify="right").pack(anchor="e")
        body = ttk.Frame(m, style="App.TFrame")
        body.pack(fill="both", expand=True, pady=(8, 0))
        left = tk.Frame(body, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        left.pack(side="left", fill="both", expand=True)
        self.tv = ttk.Treeview(left, columns=("last", "st", "role", "full", "name"), show="headings", height=8)
        for c, h, w in (("name", "نام کاربری", 120), ("full", "اسم", 130), ("role", "نقش", 110), ("st", "وضعیت", 70),
                        ("last", "آخرین ورود", 130)):
            self.tv.heading(c, text=h)
            self.tv.column(c, width=w, anchor="e" if c in ("name", "full") else "center")
        self.tv.pack(fill="both", expand=True, padx=6, pady=6)
        self.tv.bind("<<TreeviewSelect>>", lambda e: self.load())
        form = tk.Frame(body, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        form.pack(side="right", fill="y", padx=(10, 0))
        f = ttk.Frame(form, padding=12)
        f.pack(fill="both", expand=True)
        self.v_name, self.v_full, self.v_pw = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.v_admin = tk.BooleanVar(value=False)
        self.v_active = tk.BooleanVar(value=True)
        self.v_tpl = tk.StringVar()
        r = 0
        for lbl, w in (("نام کاربری (برای ورود):", ttk.Entry(f, textvariable=self.v_name, width=24, justify="center")),
                       ("اسم نمایشی:", ttk.Entry(f, textvariable=self.v_full, width=24, justify="right")),
                       ("رمز (خالی = بدون تغییر):", ttk.Entry(f, textvariable=self.v_pw, width=24, show="•", justify="center"))):
            ttk.Label(f, text=lbl).grid(row=r, column=1, sticky="e", pady=3)
            w.grid(row=r, column=0, sticky="ew", pady=3)
            r += 1
        ttk.Checkbutton(f, text="مدیر کل (به همه‌چیز دسترسی دارد و کاربر می‌سازد)", variable=self.v_admin,
                        command=self.admin_changed).grid(row=r, column=0, columnspan=2, sticky="e", pady=(4, 0))
        r += 1
        ttk.Checkbutton(f, text="فعال (غیرفعال = نمی‌تواند وارد شود)", variable=self.v_active).grid(
            row=r, column=0, columnspan=2, sticky="e")
        r += 1
        tf = ttk.Frame(f)
        tf.grid(row=r, column=0, columnspan=2, sticky="e", pady=(8, 2))
        ttk.Label(tf, text="پر کردن سریع تیک‌ها با الگوی:").pack(side="right")
        self.tpl_cb = ttk.Combobox(tf, textvariable=self.v_tpl, state="readonly", width=14, justify="right",
                                   values=[n for k, n, _ in ROLES if k != "admin"])
        self.tpl_cb.pack(side="right", padx=4)
        self.tpl_cb.bind("<<ComboboxSelected>>", lambda e: self.apply_template())
        r += 1
        self.pv = {}
        for grp, title in (("see", "چه چیزهایی را ببیند"), ("do", "چه کارهایی بکند")):
            lf = ttk.LabelFrame(f, text=" %s " % title, padding=6)
            lf.grid(row=r, column=0, columnspan=2, sticky="ew", pady=(4, 0))
            r += 1
            items = [d for d in PERM_DEFS if d[2] == grp]
            for i, (k, lbl, _, tip) in enumerate(items):
                v = tk.BooleanVar()
                self.pv[k] = v
                cb = ttk.Checkbutton(lf, text=lbl + (" 🔒" if k in SECRET_PERMS else ""), variable=v)
                cb.grid(row=i // 2, column=1 - i % 2, sticky="e", padx=4)
                Tooltip(cb, tip)
                v.cb = cb
        ttk.Label(f, text="🔒 = اطلاعات محرمانه؛ پیشنهاد می‌شود فقط برای مدیر کل باشد.", style="Muted.TLabel").grid(
            row=r, column=0, columnspan=2, sticky="e", pady=(4, 0))
        r += 1
        bb = ttk.Frame(f)
        bb.grid(row=r, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        ttk.Button(bb, text="ذخیره", style="Accent.TButton", command=self.save).pack(side="right")
        ttk.Button(bb, text="کاربر جدید", command=self.new).pack(side="right", padx=6)
        ttk.Button(bb, text="حذف", command=self.delete).pack(side="left")
        r += 1
        rb = ttk.Frame(f)
        rb.grid(row=r, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        ttk.Button(rb, text="کد بازیابی…", style="Small.TButton", command=self.set_recovery).pack(side="left")
        self.rec_lbl = ttk.Label(rb, text="", style="Muted.TLabel")
        self.rec_lbl.pack(side="right")
        self.show_recovery()
        self.sel = None
        self.fill()
        self.new()

    def show_recovery(self):
        ok = bool((self.db.settings.get("recovery") or "").strip())
        self.rec_lbl.configure(text="کد بازیابی مدیر کل: تنظیم شده ✓" if ok else "⚠ کد بازیابی مدیر کل تنظیم نشده",
                               foreground=P["ok"] if ok else P["amb"])

    def set_recovery(self):
        from tkinter import simpledialog
        a = simpledialog.askstring(self.title(), "کد بازیابی (حداقل ۶ حرف؛ جایی امن یادداشتش کنید):", show="•", parent=self)
        if not a:
            return
        if len(a.strip()) < 6:
            return messagebox.showwarning(self.title(), "حداقل ۶ حرف.", parent=self)
        b = simpledialog.askstring(self.title(), "تکرار کد بازیابی:", show="•", parent=self)
        if (b or "").strip() != a.strip():
            return messagebox.showwarning(self.title(), "دو بار یکی نبود؛ ذخیره نشد.", parent=self)
        salt = os.urandom(16).hex()
        with self.db.tx("تنظیم کد بازیابی مدیر کل") as con:
            con.execute("INSERT OR REPLACE INTO settings(key, value) VALUES('recovery', ?)", ("%s:%s" % (salt, hash_pw(a.strip(), salt)),))
        self.db.load_settings()
        self.show_recovery()
        self.app.toast("✓ کد بازیابی ذخیره شد")

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        for u in self.db.q("SELECT * FROM users ORDER BY CASE role WHEN 'admin' THEN 0 ELSE 1 END, name"):
            self.tv.insert("", "end", iid=u["id"], values=(
                jdate(u["last_login"], True) if u["last_login"] else "—",
                "فعال" if (u["active"] is None or u["active"]) else "غیرفعال",
                "مدیر کل" if is_admin(u) else "کاربر (%d دسترسی)" % len(user_perms(u)), display_name(u), u["name"]))

    def admin_changed(self):
        adm = self.v_admin.get()
        for k, v in self.pv.items():
            if adm:
                v.set(True)
            v.cb.configure(state="disabled" if adm else "normal")
        self.tpl_cb.configure(state="disabled" if adm else "readonly")

    def apply_template(self):
        have = {n: p for k, n, p in ROLES}.get(self.v_tpl.get(), ())
        for k, v in self.pv.items():
            v.set(k in have)

    def new(self):
        self.sel = None
        self.tv.selection_remove(*self.tv.selection())
        for v in (self.v_name, self.v_full, self.v_pw):
            v.set("")
        self.v_admin.set(False)
        self.v_active.set(True)
        self.v_tpl.set(ROLE_NAMES["staff"])
        self.apply_template()
        self.admin_changed()

    def load(self):
        s = self.tv.selection()
        if not s:
            return
        u = self.db.one("SELECT * FROM users WHERE id=?", (s[0],))
        self.sel = u
        self.v_name.set(u["name"])
        self.v_full.set(u["full_name"] or "")
        self.v_pw.set("")
        self.v_admin.set(is_admin(u))
        self.v_active.set(u["active"] is None or bool(u["active"]))
        self.v_tpl.set("")
        have = user_perms(u)
        for k, v in self.pv.items():
            v.set(k in have)
        self.admin_changed()

    def admins_after(self, uid, admin, active):
        n = 0
        known = False
        for u in self.db.q("SELECT * FROM users"):
            if u["id"] == uid:
                known = True
                n += 1 if (admin and active) else 0
            else:
                n += 1 if (is_admin(u) and (u["active"] is None or u["active"])) else 0
        if not known:
            n += 1 if (admin and active) else 0
        return n

    def save(self):
        name = self.v_name.get().strip()
        if not name:
            return messagebox.showwarning(self.title(), "نام کاربری را بنویسید.", parent=self)
        dup = find_user(self.db, name)
        if dup and (not self.sel or dup["id"] != self.sel["id"]):
            return messagebox.showwarning(self.title(), "کاربری با این نام کاربری هست.", parent=self)
        pw = self.v_pw.get()
        if not self.sel and len(pw) < 4:
            return messagebox.showwarning(self.title(), "برای کاربر جدید رمزی با حداقل ۴ حرف بگذارید.", parent=self)
        if pw and len(pw) < 4:
            return messagebox.showwarning(self.title(), "رمز حداقل ۴ حرف باشد.", parent=self)
        admin = self.v_admin.get()
        perms = None if admin else [k for k, v in self.pv.items() if v.get()]
        if not admin and not perms:
            return messagebox.showwarning(self.title(), "حداقل یک دسترسی تیک بزنید.", parent=self)
        uid = self.sel["id"] if self.sel else new_id()
        if self.admins_after(uid, admin, self.v_active.get()) == 0:
            return messagebox.showwarning(self.title(), "حداقل یک مدیر کل فعال باید بماند.", parent=self)
        secret = [dict(PERMS)[k] for k in (perms or []) if k in SECRET_PERMS]
        if secret and not messagebox.askyesno(self.title(), "این کاربر این اطلاعات محرمانه را هم می‌بیند:\n%s\n\nمطمئنید؟"
                                              % "، ".join(secret), parent=self):
            return
        role = "admin" if admin else "custom"
        full = self.v_full.get().strip()
        with self.db.tx(("ویرایش کاربر %s" if self.sel else "کاربر جدید %s") % name) as con:
            if not self.sel:
                salt = os.urandom(16).hex()
                con.execute("INSERT INTO users(id, name, salt, pw_hash, role, perms, active, created, full_name) "
                            "VALUES(?,?,?,?,?,?,?,?,?)",
                            (uid, name, salt, hash_pw(pw, salt), role, json.dumps(perms) if perms is not None else None,
                             1 if self.v_active.get() else 0, now_iso(), full))
            else:
                con.execute("UPDATE users SET name=?, role=?, perms=?, active=?, full_name=? WHERE id=?",
                            (name, role, json.dumps(perms) if perms is not None else None,
                             1 if self.v_active.get() else 0, full, uid))
                if pw:
                    salt = os.urandom(16).hex()
                    con.execute("UPDATE users SET salt=?, pw_hash=? WHERE id=?", (salt, hash_pw(pw, salt), uid))
        app = self.app
        if app.user is not None and app.user["id"] == uid:
            app.set_user(self.db.one("SELECT * FROM users WHERE id=?", (uid,)))
        self.fill()
        self.tv.selection_set(uid)
        app.toast("✓ کاربر «%s» ذخیره شد" % name)

    def delete(self):
        if not self.sel:
            return
        u = self.sel
        if self.app.user is not None and self.app.user["id"] == u["id"]:
            return messagebox.showwarning(self.title(), "کاربری که با آن وارد شده‌اید حذف نمی‌شود.", parent=self)
        if self.admins_after(u["id"], False, False) == 0:
            return messagebox.showwarning(self.title(), "این تنها مدیر کل است و حذف نمی‌شود.", parent=self)
        if not messagebox.askyesno(self.title(), "کاربر «%s» حذف شود؟\n(بهتر است به‌جای حذف، «غیرفعال» کنید تا "
                                                 "اسمش در گزارش‌ها بماند.)" % u["name"], parent=self):
            return
        with self.db.tx("حذف کاربر %s" % u["name"]) as con:
            con.execute("DELETE FROM users WHERE id=?", (u["id"],))
        self.fill()
        self.new()


# --------------------------------------------------------------------------- perfume side panel
class PerfumePanel(tk.Frame):
    """right-hand summary of the selected perfume, with its actions and a quick stock edit"""

    def __init__(self, app, parent):
        super().__init__(parent, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1, width=320)
        self.pack_propagate(False)
        self.app, self.code = app, None
        F = app.F
        self.head = tk.Label(self, text="", bg=P["white"], fg=P["brown"], font=F["big"], anchor="e", justify="right",
                             wraplength=270)
        self.head.pack(fill="x", padx=12, pady=(10, 0))
        self.sub = tk.Label(self, text="", bg=P["white"], fg=P["muted"], font=F["small"], anchor="e", justify="right",
                            wraplength=270)
        self.sub.pack(fill="x", padx=12)
        self.grid_f = tk.Frame(self, bg=P["white"])
        self.grid_f.pack(fill="x", padx=8, pady=(6, 0))
        self.vals = {}
        for i, (k, lbl) in enumerate((("edged", "ادج‌شده"), ("oil", "اویل"), ("ready", "آماده (شیشه)"),
                                      ("potential", "کل موجودی"), ("days", "روز تا اتمام"), ("daily", "مصرف روزانه"),
                                      ("on_order", "در راه"), ("suggest", "پیشنهاد سفارش"), ("price", "آخرین قیمت"))):
            c = tk.Frame(self.grid_f, bg=P["cream"] if "cream" in P else P["app"])
            c.grid(row=i // 2, column=1 - i % 2, sticky="nsew", padx=2, pady=2)
            self.grid_f.columnconfigure(1 - i % 2, weight=1, uniform="pc")
            tk.Label(c, text=lbl, bg=c["bg"], fg=P["muted"], font=F["small"]).pack(anchor="e", padx=6, pady=(2, 0))
            v = tk.Label(c, text="", bg=c["bg"], fg=P["copper"], font=F["bold"])
            v.pack(anchor="e", padx=6, pady=(0, 2))
            self.vals[k] = (c, v)
        # quick stock edit
        self.box = tk.Frame(self, bg=P["white"])
        self.box.pack(fill="x", padx=10, pady=(8, 0))
        self.btns = tk.Frame(self, bg=P["white"])
        self.btns.pack(fill="x", padx=10, pady=(8, 0))
        self.e_ed, self.e_oil = tk.StringVar(), tk.StringVar()
        tk.Label(self.box, text="ادج‌شده", bg=P["white"], font=F["small"]).pack(side="right")
        self.ent_ed = ttk.Entry(self.box, textvariable=self.e_ed, width=5, justify="center")
        self.ent_ed.pack(side="right", padx=2)
        tk.Label(self.box, text="اویل", bg=P["white"], font=F["small"]).pack(side="right", padx=(4, 0))
        ttk.Entry(self.box, textvariable=self.e_oil, width=5, justify="center").pack(side="right", padx=2)
        b = ttk.Button(self.box, text="ثبت", style="Small.TButton", command=self.save_stock)
        b.pack(side="left")
        Tooltip(b, "عدد واقعی موجودی را بنویسید و «ثبت» بزنید؛ اختلاف در تاریخچه ثبت می‌شود و قابل لغو است.")
        self.ent_ed.bind("<Return>", lambda e: self.save_stock())
        self.empty = tk.Label(self, text="یک عطر را در جدول انتخاب کنید\nتا خلاصه و کارهایش اینجا بیاید.",
                              bg=P["white"], fg=P["muted"], font=F["base"], justify="center")
        self._shown = None
        self.show(None)

    def row(self):
        return {r["code"]: r for r in self.app.rows}.get(self.code)

    def show(self, code):
        self.code = code
        r = self.row()
        parts = (self.head, self.sub, self.grid_f, self.btns, self.box)
        if not r:
            for w in parts:
                w.pack_forget()
            self.empty.pack(expand=True)
            return
        self.empty.pack_forget()
        if not self.head.winfo_ismapped():
            self.head.pack(fill="x", padx=12, pady=(10, 0))
            self.sub.pack(fill="x", padx=12)
            self.grid_f.pack(fill="x", padx=8, pady=(6, 0))
            if self.app.can("count"):
                self.box.pack(fill="x", padx=10, pady=(8, 0))
            self.btns.pack(fill="x", padx=10, pady=(8, 0))
        app = self.app
        self.head.configure(text="%s  ·  %s" % (r["code"], ("%s %s" % (r["brand"] or "", r["name"] or "")).strip()))
        self.sub.configure(text="  ".join(x for x in (
            ("ساپلایر: " + r["supplier"]) if r.get("supplier") and app.can("view_suppliers") else "",
            ("تگ‌ها: " + "، ".join(t["name"] for t in r["tags"])) if r["tags"] else "",
            "" if r["active"] else "(غیرفعال)") if x))
        def put(k, txt, bad=False):
            c, v = self.vals[k]
            v.configure(text=txt, fg=P["err"] if bad else P["copper"])
        put("edged", fmt_weight(r["edged"] or 0), (r["edged"] or 0) < 0)
        put("oil", fmt_weight(r["oil"] or 0), (r["oil"] or 0) < 0)
        put("potential", fmt_weight(r["potential"] or 0), (r["potential"] or 0) < 0)
        put("ready", ready_text(r, short=True) or "—")
        put("days", ("%d روز" % r["days_left"]) if r["days_left"] is not None else "—",
            r["days_left"] is not None and r["days_left"] < float(app.db.settings.get("alert_days") or 14))
        put("daily", ("%s گرم" % fmt_g(r["daily"])) if r["daily"] else "—")
        put("on_order", fmt_weight(r["on_order"]) if r["on_order"] else "—")
        put("suggest", fmt_weight(r["suggest"]) if r["suggest"] else "—")
        if app.can("prices"):
            lp = app.db.one("SELECT price FROM prices WHERE code=? ORDER BY date DESC, id DESC LIMIT 1", (r["code"],))
            put("price", fmt_money(lp["price"]) if lp and lp["price"] else "—")
            self.vals["price"][0].grid()
        else:
            self.vals["price"][0].grid_remove()
        for w in self.btns.winfo_children():
            w.destroy()
        acts = []
        if app.can("edge"):
            acts.append(("ثبت ادج", lambda: EdgeEntryWindow(app, prefill=r["code"])))
        if app.can("receive"):
            acts.append(("ورود کالا", lambda: ReceiveWindow(app, prefill=r["code"])))
        if app.can("manual"):
            acts.append(("فروش دستی", lambda: ManualSaleWindow(app, prefill=r["code"])))
        if app.can("orders"):
            acts.append(("+ سبد", lambda: add_to_basket(app, [r["code"]])))
        if app.can("ready"):
            acts.append(("آماده‌ها…", lambda: ReadyDialog(app, r["code"])))
        if app.can("testers"):
            acts.append(("پر کردن تستر", lambda: TesterPage(app, prefill=r["code"])))
        acts.append(("جزئیات…", lambda: PerfumeDialog(app, r["code"])))
        for i, (t, cmd) in enumerate(acts):
            ttk.Button(self.btns, text=t, style="Small.TButton", command=cmd).grid(row=i // 3, column=2 - i % 3, sticky="ew",
                                                                                 padx=1, pady=1)
            self.btns.columnconfigure(2 - i % 3, weight=1, uniform="pb")
        now = (r["code"], r["oil"] or 0, r["edged"] or 0)
        if now != self._shown:
            self._shown = now
            self.e_oil.set(fmt_g(now[1]).replace(",", ""))
            self.e_ed.set(fmt_g(now[2]).replace(",", ""))

    def focus_stock(self):
        if self.box.winfo_ismapped():
            self.ent_ed.focus_set()
            self.ent_ed.select_range(0, "end")

    def save_stock(self):
        r = self.row()
        if not r:
            return
        o, e = num(self.e_oil.get()), num(self.e_ed.get())
        if o is None or e is None:
            return messagebox.showwarning(APP_TITLE, "موجودی را به گرم وارد کنید.", parent=self)
        do, de = o - (r["oil"] or 0), e - (r["edged"] or 0)
        if abs(do) < 1e-9 and abs(de) < 1e-9:
            return
        app = self.app
        with app.db.tx("اصلاح موجودی %s: اویل از %s به %s، ادج‌شده از %s به %s" % (
                r["code"], fmt_g(r["oil"] or 0), fmt_g(o), fmt_g(r["edged"] or 0), fmt_g(e))) as con:
            b = app.new_batch(con, "adjust", 1, note=r["code"])
            app.move(con, b, "adjust", r["code"], oil=do, edged=de, note="اصلاح دستی")
        app.refresh()
        app.toast("✓ موجودی %s اصلاح شد" % r["code"], app.last_batch())


def add_to_basket(app, codes):
    rows = {r["code"]: r for r in app.rows}
    codes = [c for c in codes if c in rows]
    if not codes:
        return
    with app.db.tx("سبد سفارش: افزودن " + "، ".join(codes[:15])) as con:
        for c in codes:
            q = rows[c]["suggest"] or None
            if con.execute("SELECT 1 FROM draft_lines WHERE item=?", (c,)).fetchone():
                if q:
                    con.execute("UPDATE draft_lines SET qty=? WHERE item=?", (q, c))
            else:
                con.execute("INSERT INTO draft_lines(item, qty, supplier_id, note, added) VALUES(?,?,?,?,?)",
                            (c, q or 0, None, "", now_iso()))
    app.toast("✓ %s به سبد سفارش اضافه شد" % ("، ".join(codes[:5]) + (" …" if len(codes) > 5 else "")),
              action=("باز کردن سبد", lambda: OrderPlanner(app)))


# --------------------------------------------------------------------------- sales: start page (inbox + files + drag & drop)
class SalesStartPage(Page):
    KEY = "sales"

    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("ثبت فروش روزانه")
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        F = app.F
        # inbox card
        c1 = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        c1.pack(fill="x")
        i1 = tk.Frame(c1, bg=P["white"])
        i1.pack(fill="x", padx=14, pady=10)
        self.files = inbox_new_files(app)
        tk.Label(i1, text=("۱) فایل‌های جدید پوشه‌ی «فروش-ورودی»: %d فایل" % len(self.files)) if self.files else
                 "۱) پوشه‌ی «فروش-ورودی» فایل جدیدی ندارد", bg=P["white"], fg=P["brown"], font=F["head"]).pack(anchor="e")
        tk.Label(i1, text="برنامه‌ی لیبل، PDF هر سفارش چاپ‌شده را خودش اینجا می‌گذارد. فایل‌های ثبت‌شده دوباره نشان داده نمی‌شوند.",
                 bg=P["white"], fg=P["muted"], font=F["small"]).pack(anchor="e")
        self.fv = {}
        lf = tk.Frame(i1, bg=P["white"])
        lf.pack(fill="x", pady=(6, 0))
        for p in self.files[:14]:
            v = tk.BooleanVar(value=True)
            self.fv[p] = v
            ttk.Checkbutton(lf, text=os.path.basename(p), variable=v).pack(anchor="e")
        if len(self.files) > 14:
            tk.Label(lf, text="… و %d فایل دیگر (همه ثبت می‌شوند)" % (len(self.files) - 14), bg=P["white"],
                     fg=P["muted"], font=F["small"]).pack(anchor="e")
        bb = tk.Frame(i1, bg=P["white"])
        bb.pack(anchor="w", pady=(6, 0))
        if self.files:
            ttk.Button(bb, text="ثبت فایل‌های انتخاب‌شده", style="Accent.TButton", command=self.go_inbox).pack(side="left")
        ttk.Button(bb, text="باز کردن پوشه", command=lambda: (os.makedirs(inbox_dir(self.db), exist_ok=True),
                                                             L.open_path(inbox_dir(self.db)))).pack(side="left", padx=6)
        # files / drop zone
        c2 = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        c2.pack(fill="x", pady=(10, 0))
        self.drop = tk.Label(c2, text="۲) فایل فروش سایت (PDF) یا اکسل فروش حضوری را\nاینجا بکشید و رها کنید\n\nیا",
                             bg=P["app"], fg=P["brown"], font=F["head"], justify="center", relief="groove", bd=2)
        self.drop.pack(fill="x", padx=14, pady=(12, 6), ipady=40)
        ttk.Button(c2, text="انتخاب فایل از کامپیوتر…", style="Accent.TButton", command=self.pick).pack(pady=(0, 14))
        if not enable_dnd(app, self.drop, self.dropped):
            self.drop.configure(text="۲) فایل فروش سایت (PDF) یا اکسل فروش حضوری")
        # other
        c3 = ttk.Frame(m, style="App.TFrame")
        c3.pack(fill="x", pady=(10, 0))
        if app.can("manual"):
            ttk.Button(c3, text="فروش دستی (خارج از سایت)", command=lambda: ManualSaleWindow(app)).pack(side="right")
        if app.can("reports"):
            ttk.Button(c3, text="ریز فروش امروز", command=lambda: SalesReportWindow(app)).pack(side="right", padx=6)
        if app.can("undo"):
            ttk.Button(c3, text="تاریخچه / لغو ثبت‌ها", command=lambda: HistoryWindow(app)).pack(side="right")
        ttk.Button(c3, text="جدول تبدیل کدها", command=lambda: CodeMapWindow(app)).pack(side="left")

    def go_inbox(self):
        sel = [p for p in self.files if self.fv.get(p) is None or self.fv[p].get()]
        if sel:
            SalesImportWindow(self.app, sel, inbox=True)

    def pick(self):
        paths = filedialog.askopenfilenames(parent=self, title="فایل فروش روزانه (PDF سایت یا اکسل فروش حضوری)",
                                            filetypes=[("فروش", "*.pdf *.xlsx *.xls *.csv"), ("همه", "*.*")])
        if paths:
            SalesImportWindow(self.app, list(paths))

    def dropped(self, paths):
        ok = [p for p in paths if p.lower().endswith((".pdf", ".xlsx", ".xls", ".csv"))]
        if not ok:
            return messagebox.showwarning(self.title(), "فقط PDF سایت یا اکسل/CSV فروش حضوری.", parent=self)
        SalesImportWindow(self.app, ok)


def enable_dnd(app, widget, callback):
    """drag & drop of files from Explorer/Finder (tkinterdnd2); silently off if it is not available"""
    try:
        if not getattr(app, "_dnd_ready", False):
            from tkinterdnd2 import TkinterDnD
            TkinterDnD._require(app)
            app._dnd_ready = True
        from tkinterdnd2 import DND_FILES
        widget.tk.call("tkdnd::drop_target", "register", widget._w, (DND_FILES,))

        def on_drop(data):
            try:
                paths = list(widget.tk.splitlist(data))
            except tk.TclError:
                paths = [data]
            widget.after(10, lambda: callback(paths))
            return "copy"
        cmd = widget._register(on_drop)
        widget.tk.call("bind", widget._w, "<<Drop>>", cmd + " %D")
        widget.tk.call("bind", widget._w, "<<DropEnter>>", widget._register(lambda *a: (widget.configure(bg=P["beige"]), "copy")[1]))
        widget.tk.call("bind", widget._w, "<<DropLeave>>", widget._register(lambda *a: (widget.configure(bg=P["app"]), "copy")[1]))
        return True
    except Exception:
        return False


# --------------------------------------------------------------------------- bulk in/out with one Excel sheet
BULK_OPS = (("edge", "ادج", "edge", "گرم اویلی که ادج شد"),
            ("oil_in", "ورود اویل", "receive", "گرم؛ قیمت و ساپلایر اختیاری"),
            ("edged_in", "ورود ادج‌شده", "receive", "گرم عطر آماده"),
            ("mat_in", "ورود ماده اولیه", "receive", "اسم ماده در ستون «کد / کالا»؛ مقدار به واحد خود ماده"),
            ("oil_out", "خروج اویل", "count", "گرم (ضایعات، مصرف، انتقال…)؛ دلیل را در «توضیح» بنویسید"),
            ("edged_out", "خروج ادج‌شده", "count", "گرم"),
            ("mat_out", "خروج ماده اولیه", "count", "به واحد خود ماده"),
            ("sale", "فروش", "manual", "تعداد شیشه؛ ستون «حجم» لازم است"),
            ("return", "برگشت از فروش", "manual", "تعداد شیشه؛ ستون «حجم» لازم است"))
BULK_NAME = {k: n for k, n, _, _ in BULK_OPS}
BULK_PERM = {k: p for k, _, p, _ in BULK_OPS}
BULK_HEAD = ["کد / کالا", "اسم (فقط برای خواندن)", "عملیات", "مقدار", "حجم (برای فروش)", "قیمت واحد", "ساپلایر", "توضیح"]


def bulk_op(text):
    """free text in the «عملیات» column -> op key"""
    t = re.sub(r"[\s‌_\-]+", "", str(text or "")).replace("ي", "ی").replace("ك", "ک")
    if not t:
        return None
    if "برگشت" in t or "مرجوع" in t:
        return "return"
    if "فروش" in t:
        return "sale"
    mat = "ماده" in t or "ملزوم" in t
    if any(w in t for w in ("ورود", "خرید", "اضافه")):
        return "mat_in" if mat else ("edged_in" if ("ادج" in t or "آماده" in t) else "oil_in")
    if any(w in t for w in ("خروج", "ضایعات", "مصرف", "کسر", "کم")):
        return "mat_out" if mat else ("edged_out" if ("ادج" in t or "آماده" in t) else "oil_out")
    if "ادج" in t:
        return "edge"
    return None


def parse_volume(text):
    """«30», «۳۰ میل», «بادی 80», «Body 150» -> (volume, body) or None"""
    t = str(text or "").strip()
    if not t:
        return None
    v = num(re.sub(r"[^\d۰-۹٠-٩.]", "", t.translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789"))))
    if not v:
        return None
    v = int(v)
    body = "بادی" in t or "body" in t.lower() or v in (80, 150)
    if body and v not in (80, 150):
        return None
    if not body and v not in (10, 30, 50, 100):
        return None
    return v, body


def write_bulk_template(app, path, all_perfumes=False, op_default=""):
    import openpyxl
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ورود و خروج"
    ws.sheet_view.rightToLeft = True
    ws.append(BULK_HEAD)
    if all_perfumes:
        for r in sorted([x for x in app.rows if x["active"]], key=lambda r: code_key(r["code"])):
            ws.append([int(r["code"]) if str(r["code"]).isdigit() else r["code"],
                       ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), op_default or None])
    else:
        ws.append([24, "(نمونه)", "ادج", 200])
        ws.append([24, "(نمونه)", "ورود اویل", 500, None, 1500, "اسم ساپلایر"])
        ws.append(["والف ۵۰", "(نمونه)", "ورود ماده اولیه", 300])
        ws.append([24, "(نمونه)", "فروش", 2, "۳۰ میل", None, None, "نمایشگاه"])
        ws.append([24, "(نمونه)", "خروج اویل", 15, None, None, None, "ضایعات"])
    n = max(ws.max_row, 2000)
    dv = DataValidation(type="list", formula1='"%s"' % ",".join(n for _, n, _, _ in BULK_OPS), allow_blank=True)
    dv2 = DataValidation(type="list", formula1='"۱۰ میل,۳۰ میل,۵۰ میل,۱۰۰ میل,بادی ۸۰,بادی ۱۵۰"', allow_blank=True)
    ws.add_data_validation(dv)
    ws.add_data_validation(dv2)
    dv.add("C2:C%d" % n)
    dv2.add("E2:E%d" % n)
    _xl_style(ws, 1, len(BULK_HEAD), [12, 34, 18, 10, 16, 12, 16, 24])
    ws.freeze_panes = "A2"
    wi = wb.create_sheet("راهنما")
    wi.sheet_view.rightToLeft = True
    wi.append(["عملیات", "ستون «مقدار»"])
    for _, name, _, help_ in BULK_OPS:
        wi.append([name, help_])
    wi.append([])
    for line in ("هر ردیف یک کار است. ردیفی که «مقدار» آن خالی یا صفر باشد نادیده گرفته می‌شود.",
                 "اگر «عملیات» خالی باشد، عملیاتی که موقع ورود در برنامه انتخاب می‌کنید به کار می‌رود.",
                 "ستون «اسم» فقط برای راحتی خواندن است؛ برنامه از «کد / کالا» استفاده می‌کند.",
                 "قبل از ثبت، برنامه همه‌ی ردیف‌ها و موجودی قبل و بعد را نشان می‌دهد؛ ردیف‌های اشتباه ثبت نمی‌شوند.",
                 "بعد از ثبت، همه‌ی فایل با یک «لغو» برمی‌گردد (یا از «تاریخچه‌ی ثبت‌ها»)."):
        wi.append([line])
    wi.column_dimensions["A"].width = 22
    wi.column_dimensions["B"].width = 90
    wb.save(path)


def parse_bulk(app, path, default_op=None):
    """Excel -> (lines, errors). Each line: op, code / mat, qty, vol, price, supplier, note, row(line no.)"""
    rows = read_table(path)
    hi, h = find_header(rows, ["مقدار"])
    if hi is None:
        raise ValueError("ستون «مقدار» پیدا نشد. از «فرمت اکسل» برنامه استفاده کنید.")
    ci = col(h, "کد / کالا", "کد عطر", "کد", "کالا")
    co, cq, cv = col(h, "عملیات", "نوع"), col(h, "مقدار", "اویل (گرم)", "اویل"), col(h, "حجم")
    cp, cs, cn = col(h, "قیمت"), col(h, "ساپلایر"), col(h, "توضیح")
    if ci is None:
        raise ValueError("ستون «کد / کالا» پیدا نشد.")
    perf = {r["code"]: r for r in app.rows}
    mats = {L.norm_search(m["name"]): m for m in material_rows(app.db)}
    lines, errors = [], []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        g = lambda c: (r[c] if c is not None and c < len(r) else None)
        raw_item, q = g(ci), num(g(cq))
        if raw_item in (None, "") or not q:
            continue
        op_txt = g(co)
        op = bulk_op(op_txt) if op_txt not in (None, "") else default_op
        ln = {"row": i, "op": op, "qty": q, "price": num(g(cp)), "supplier": str(g(cs) or "").strip(),
              "note": str(g(cn) or "").strip(), "err": None, "code": None, "mat": None, "vol": None}
        if not op:
            ln["err"] = "عملیات «%s» شناخته نشد" % (op_txt or "")
        elif q < 0:
            ln["err"] = "مقدار منفی است؛ برای کم کردن از «خروج…» استفاده کنید"
        elif not app.can(BULK_PERM[op]):
            ln["err"] = "اجازه‌ی «%s» را ندارید" % BULK_NAME[op]
        elif op in ("mat_in", "mat_out"):
            m = mats.get(L.norm_search(str(raw_item).replace("ماده:", "")))
            if m:
                ln["mat"] = m
            else:
                ln["err"] = "ماده‌ی «%s» در «مواد اولیه» تعریف نشده" % raw_item
        else:
            code = typed_code(raw_item) or clean_code(raw_item)
            if code not in perf:
                ln["err"] = "کد «%s» در برنامه نیست" % raw_item
            else:
                ln["code"] = code
                if op in ("sale", "return"):
                    ln["vol"] = parse_volume(g(cv))
                    if not ln["vol"]:
                        ln["err"] = "حجم «%s» درست نیست (۱۰/۳۰/۵۰/۱۰۰ میل یا بادی ۸۰/۱۵۰)" % (g(cv) or "")
                    elif q != int(q):
                        ln["err"] = "تعداد شیشه باید عدد صحیح باشد"
        (errors if ln["err"] else lines).append(ln)
    return lines, errors


def bulk_effects(app, lines):
    """grams of oil/edged per perfume and units per material each line causes"""
    db = app.db
    perf = {r["code"]: r for r in app.rows}
    mats_active = [m for m in material_rows(db) if m["active"]]
    alc = [a for a in [alcohol_material(db)] if a]
    for ln in lines:
        op, q = ln["op"], ln["qty"]
        d = {"oil": 0.0, "edged": 0.0, "mats": {}}
        if op == "edge":
            r = perf[ln["code"]]
            d["oil"], d["edged"] = -q, q * (1 + r["ratio"])
            if alc:
                d["mats"][alc[0]["id"]] = -q * r["ratio"]
        elif op == "oil_in":
            d["oil"] = q
        elif op == "edged_in":
            d["edged"] = q
        elif op == "oil_out":
            d["oil"] = -q
        elif op == "edged_out":
            d["edged"] = -q
        elif op == "mat_in":
            d["mats"][ln["mat"]["id"]] = q
        elif op == "mat_out":
            d["mats"][ln["mat"]["id"]] = -q
        else:
            sign = -1 if op == "return" else 1
            vol, body = ln["vol"]
            d["edged"] = -db.usage(perf[ln["code"]], vol, body) * q * sign
            k = size_key(vol, body)
            for m in mats_active:
                u = m["use_" + k] if k else None
                if u:
                    d["mats"][m["id"]] = -u * q * sign
        ln["fx"] = d
    return lines


class BulkExcelPage(Page):
    """one Excel sheet for many ins and outs at once: edging, receiving, outs/waste, sales, materials"""
    KEY = "data"

    def __init__(self, app, default_op=None, path=None):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("ورود و خروج انبار با اکسل")
        self.lines, self.errors, self.path = [], [], None
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        c1 = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        if not path:
            c1.pack(fill="x")
        i1 = tk.Frame(c1, bg=P["white"])
        i1.pack(fill="x", padx=14, pady=10)
        tk.Label(i1, text="۱) فرمت اکسل را بگیرید و پر کنید", bg=P["white"], fg=P["brown"], font=app.F["head"]).pack(anchor="e")
        tk.Label(i1, text="هر ردیف: کد عطر (یا اسم ماده)، عملیات (ادج، ورود اویل، ورود ادج‌شده، ورود/خروج ماده اولیه، "
                          "خروج اویل/ادج‌شده، فروش، برگشت از فروش) و مقدار. توضیح هر ستون در برگه‌ی «راهنما»ی فایل هست.",
                 bg=P["white"], fg=P["muted"], font=app.F["small"], wraplength=1000, justify="right").pack(anchor="e")
        bb = tk.Frame(i1, bg=P["white"])
        bb.pack(anchor="e", pady=(8, 0))
        ttk.Button(bb, text="فرمت خالی (با نمونه)", command=lambda: self.template(False)).pack(side="right")
        ttk.Button(bb, text="فرمت با همه‌ی عطرها", command=lambda: self.template(True)).pack(side="right", padx=6)
        tk.Label(bb, text="عملیات پیش‌فرض ستون خالی:", bg=P["white"], fg=P["brown"], font=app.F["small"]).pack(side="right", padx=(16, 4))
        self.op = tk.StringVar(value=BULK_NAME.get(default_op, "ادج"))
        ttk.Combobox(bb, textvariable=self.op, values=[n for _, n, _, _ in BULK_OPS], state="readonly", width=16,
                     justify="right").pack(side="right")
        c2 = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        c2.pack(fill="both", expand=True, pady=(10, 0))
        i2 = tk.Frame(c2, bg=P["white"])
        i2.pack(fill="both", expand=True, padx=14, pady=10)
        hb = tk.Frame(i2, bg=P["white"])
        hb.pack(fill="x")
        tk.Label(hb, text="بررسی فایل" if path else "۲) فایل پرشده را وارد کنید و بررسی کنید", bg=P["white"], fg=P["brown"],
                 font=app.F["head"]).pack(side="right")
        ttk.Button(hb, text="انتخاب فایل اکسل…", style="Accent.TButton", command=self.pick).pack(side="left")
        self.drop = tk.Label(i2, text="یا فایل را اینجا بکشید و رها کنید", bg=P["app"], fg=P["muted"], font=app.F["small"],
                             relief="groove", bd=1)
        if enable_dnd(app, self.drop, lambda ps: self.load(ps[0])):
            self.drop.pack(fill="x", pady=(6, 0), ipady=6)
        self.info = tk.Label(i2, text="", bg=P["white"], fg=P["brown"], font=app.F["base"], justify="right", anchor="e")
        self.info.pack(fill="x", pady=(6, 0))
        self.tv = _card_tree(i2, (("note", "توضیح / خطا", 260), ("after", "بعد", 90), ("before", "قبل", 90),
                                  ("what", "موجودی", 80), ("qty", "مقدار", 80), ("op", "عملیات", 120),
                                  ("name", "عطر / کالا", 230), ("row", "ردیف", 50)), None, height=14,
                             anchors={"name": "e", "note": "e", "op": "e"}, stretch=("name", "note"))
        self.tv.tag_configure("err", background=P["err_bg"], foreground=P["err"])
        self.tv.tag_configure("neg", foreground=P["err"])
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(10, 0), side="bottom", before=c2)
        self.ok_btn = ttk.Button(bar, text="ثبت همه", style="Accent.TButton", command=self.apply, state="disabled")
        self.ok_btn.pack(side="left")
        ttk.Button(bar, text="انصراف", command=self.destroy).pack(side="left", padx=8)
        ttk.Button(bar, text="دوباره خواندن فایل", command=lambda: self.path and self.load(self.path)).pack(side="left")
        if path:
            self.after(50, lambda: self.load(path))

    def default_op(self):
        return {n: k for k, n, _, _ in BULK_OPS}.get(self.op.get())

    def template(self, full):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="ورود-خروج-گروهی-%s.xlsx" % today_j().replace("/", "-"),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        try:
            tpl_bulk(self.app, p, full)
        except Exception as e:
            return messagebox.showerror(self.title(), "ساخت فایل ممکن نشد:\n%s" % e, parent=self)
        L.open_path(p)

    def pick(self):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx *.xls *.csv"), ("همه", "*.*")])
        if p:
            self.load(p)

    def load(self, path):
        self.path = path
        try:
            self.lines, self.errors = parse_bulk(self.app, path, self.default_op())
        except Exception as e:
            self.lines, self.errors = [], []
            self.fill()
            return messagebox.showerror(self.title(), "خواندن فایل ممکن نشد:\n%s" % e, parent=self)
        bulk_effects(self.app, self.lines)
        self.fill()

    def fill(self):
        tv = self.tv
        tv.delete(*tv.get_children())
        perf = {r["code"]: r for r in self.app.rows}
        mats = {m["id"]: m for m in material_rows(self.db)}
        run = {}
        neg = set()

        def name_of(ln):
            if ln.get("mat"):
                return "ماده: " + ln["mat"]["name"]
            r = perf.get(ln["code"])
            return "%s — %s" % (ln["code"], ("%s %s" % (r["brand"] or "", r["name"] or "")).strip()) if r else ln["code"]
        for ln in self.lines:
            fx = ln["fx"]
            parts = []
            if ln["code"]:
                for k, lbl in (("oil", "اویل"), ("edged", "ادج‌شده")):
                    if fx[k]:
                        key = (ln["code"], k)
                        b = run.get(key, perf[ln["code"]][k] or 0)
                        run[key] = b + fx[k]
                        parts.append((lbl, b, run[key]))
            for mid, dq in fx["mats"].items():
                if ln["op"] in ("mat_in", "mat_out"):
                    key = ("M", mid)
                    b = run.get(key, mats[mid]["stock"] or 0)
                    run[key] = b + dq
                    parts.append(("واحد", b, run[key]))
                else:
                    run[("M", mid)] = run.get(("M", mid), mats[mid]["stock"] or 0) + dq
            vol = (" · " + vol_text(*ln["vol"])) if ln.get("vol") else ""
            for j, (lbl, b, a) in enumerate(parts or [("", None, None)]):
                bad = a is not None and a < -1e-9
                if bad:
                    neg.add(name_of(ln))
                tv.insert("", "end", tags=("neg",) if bad else (), values=(
                    (ln["note"] if j == 0 else ""), fmt_g(a) if a is not None else "", fmt_g(b) if b is not None else "", lbl,
                    (fmt_g(ln["qty"]) + vol) if j == 0 else "", BULK_NAME[ln["op"]] if j == 0 else "",
                    name_of(ln) if j == 0 else "", ln["row"] if j == 0 else ""))
        for ln in self.errors:
            tv.insert("", 0, tags=("err",), values=("✕ " + ln["err"], "", "", "", fmt_g(ln["qty"]),
                                                    BULK_NAME.get(ln["op"], "؟"), "", ln["row"]))
        cnt = {}
        for ln in self.lines:
            cnt[ln["op"]] = cnt.get(ln["op"], 0) + 1
        txt = ""
        if self.path:
            txt = "%s — %d ردیف آماده: %s" % (os.path.basename(self.path), len(self.lines),
                                             "، ".join("%s %d" % (BULK_NAME[k], n) for k, n in cnt.items()) or "هیچ")
            if self.errors:
                txt += "\n✕ %d ردیف خطا دارد و ثبت نمی‌شود (بالای جدول، قرمز). فایل را درست کنید و «دوباره خواندن فایل» را بزنید." % len(self.errors)
            if neg:
                txt += "\n⚠ موجودی %d قلم منفی می‌شود (قرمز)." % len(neg)
        self.info.configure(text=txt, fg=P["err"] if self.errors else P["brown"])
        self.neg = neg
        self.ok_btn.configure(state="normal" if self.lines else "disabled",
                              text=("ثبت %d ردیف" % len(self.lines)) if self.lines else "ثبت همه")

    def apply(self):
        if not self.lines:
            return
        if self.errors and not messagebox.askyesno(self.title(), "%d ردیف خطا دارد و ثبت نمی‌شود.\nبقیه (%d ردیف) ثبت شوند؟" % (
                len(self.errors), len(self.lines)), parent=self):
            return
        if self.neg and not messagebox.askyesno(self.title(), "موجودی این‌ها منفی می‌شود:\n%s\n\nباز هم ثبت شود؟" % "\n".join(
                sorted(self.neg)[:15]), parent=self):
            return
        app, db = self.app, self.db
        perf = {r["code"]: r for r in app.rows}
        fam = {"edge": "edge", "oil_in": "receive", "edged_in": "receive", "mat_in": "receive",
               "oil_out": "adjust", "edged_out": "adjust", "mat_out": "adjust", "sale": "sale_manual", "return": "sale_manual"}
        fname = os.path.basename(self.path or "")
        groups = {}
        for ln in self.lines:
            groups.setdefault(fam[ln["op"]], []).append(ln)
        bids = []
        kept = stash_file(db, self.path) if self.path else None
        with db.tx("ورود و خروج گروهی از اکسل «%s»: %s" % (fname, "، ".join(
                "%s %d" % (KIND_NAMES.get(k, k), len(v)) for k, v in groups.items()))) as con:
            for kind, lns in groups.items():
                b = app.new_batch(con, kind, len(lns), file_name=fname, note="اکسل گروهی")
                bids.append(b)
                for ln in lns:
                    op, q, note = ln["op"], ln["qty"], ln["note"]
                    if op == "edge":
                        r = perf[ln["code"]]
                        app.move(con, b, "edge", ln["code"], oil=-q, edged=q * (1 + r["ratio"]),
                                 note=("اکسل گروهی — نسبت الکل %s %s" % (r["ratio"], note)).strip())
                        edge_alcohol(db, con, b, q, r["ratio"], "الکل ادج %s" % ln["code"])
                    elif op in ("oil_in", "edged_in"):
                        sid = supplier_id(con, ln["supplier"]) if ln["supplier"] else None
                        if op == "oil_in":
                            app.move(con, b, "purchase", ln["code"], oil=q, note=("اکسل گروهی " + note).strip())
                        else:
                            app.move(con, b, "edged_in", ln["code"], edged=q, note=("اکسل گروهی " + note).strip())
                        if sid and not perf[ln["code"]].get("supplier_id"):
                            con.execute("UPDATE perfumes SET supplier_id=? WHERE code=?", (sid, ln["code"]))
                        if ln["price"] and app.can("prices"):
                            con.execute("INSERT INTO prices(id, code, supplier_id, price, date, note) VALUES(?,?,?,?,?,?)",
                                        (new_id(), ln["code"], sid, ln["price"], now_iso(), "batch:" + b))
                    elif op == "mat_in":
                        sid = supplier_id(con, ln["supplier"]) if ln["supplier"] else None
                        mat_move(con, b, ln["mat"]["id"], q, ("اکسل گروهی " + note).strip())
                        if ln["price"] and app.can("prices"):
                            con.execute("INSERT INTO prices(id, code, supplier_id, price, date, note) VALUES(?,?,?,?,?,?)",
                                        (new_id(), "M:" + ln["mat"]["id"], sid, ln["price"], now_iso(), "batch:" + b))
                    elif op in ("oil_out", "edged_out"):
                        app.move(con, b, "adjust", ln["code"], oil=-q if op == "oil_out" else 0.0,
                                 edged=-q if op == "edged_out" else 0.0, note=("خروج گروهی — " + (note or "بدون توضیح")))
                    elif op == "mat_out":
                        mat_move(con, b, ln["mat"]["id"], -q, "خروج گروهی — " + (note or "بدون توضیح"))
                    else:
                        vol, body = ln["vol"]
                        chan = note or "اکسل گروهی"
                        app.move(con, b, op if op == "return" else "sale_manual", ln["code"], edged=ln["fx"]["edged"], qty=int(q),
                                 volume=vol_store(vol, body), note=chan, channel="manual:" + chan)
                        for mid, dq in ln["fx"]["mats"].items():
                            mat_move(con, b, mid, dq, "فروش (اکسل گروهی)")
            if kept:
                record_file(con, kept, "bulk", len(self.lines), bids, db.user)
        n = len(self.lines)
        self.destroy()
        app.refresh()
        app.toast("✓ %d ردیف از اکسل ثبت شد" % n, bids)


# --------------------------------------------------------------------------- Excel export
STOCK_HEAD = ["کد عطر", "اسم عطر", "برند", "ساپلایر", "قیمت خرید جدید", "موجودی اویل (گرم)",
              "موجودی ادج‌شده (گرم)", "تگ‌ها", "توضیحات", "چگالی (گرم بر میل)", "نسبت الکل به اویل",
              "بادی ۸۰ (گرم)", "بادی ۱۵۰ (گرم)", "هدف سفارش (گرم)"] + ["شیشه آماده %s" % n for _, n in
                                                                       (("10", "۱۰ میل"), ("30", "۳۰ میل"), ("50", "۵۰ میل"),
                                                                        ("100", "۱۰۰ میل"), ("b80", "بادی ۸۰"),
                                                                        ("b150", "بادی ۱۵۰"))]


def _xl_style(ws, head_row, ncols, widths):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    fill = PatternFill("solid", fgColor="B87333")
    thin = Side(style="thin", color="E3D8CC")
    for j in range(1, ncols + 1):
        c = ws.cell(head_row, j)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(bottom=thin)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, j).column_letter].width = w
    ws.sheet_view.rightToLeft = True
    ws.freeze_panes = ws.cell(head_row + 1, 1)


def write_export(db, rows, path, desc, show=("prices", "totals", "suppliers")):
    """stock list for Excel; `show` limits what a non-admin user gets (no prices / totals / suppliers)"""
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    show = set(show)
    money, totals, sups_ok = "prices" in show, "totals" in show, "suppliers" in show
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "لیست سفارش و موجودی"
    ws.append(["موجودی عطر حال — %s — %s" % (today_j(), desc)])
    ws["A1"].font = Font(bold=True, size=12, color="54371C")
    # (header, width, value(row), number format, sum?, needs)
    cols = [("کد", 8, lambda r: int(r["code"]) if str(r["code"]).isdigit() else r["code"], None, False, None),
            ("برند", 16, lambda r: r["brand"] or "", None, False, None),
            ("عطر", 26, lambda r: r["name"] or "", None, False, None),
            ("ساپلایر", 16, lambda r: r["supplier"], None, False, "suppliers"),
            ("تلفن ساپلایر", 14, lambda r: ((r.get("supplier_row") or {}) and r["supplier_row"]["phone"]) or "", None, False,
             "suppliers"),
            ("تگ‌ها", 18, lambda r: "، ".join(t["name"] for t in r["tags"]), None, False, None),
            ("توضیحات", 26, lambda r: r["notes"] or "", None, False, None),
            ("اویل (g)", 11, lambda r: round(r["oil"] or 0, 1), "#,##0.##", True, None),
            ("ادج‌شده (g)", 12, lambda r: round(r["edged"] or 0, 1), "#,##0.##", True, None),
            ("آماده (شیشه)", 22, lambda r: ready_text(r, short=True), None, False, None),
            ("آماده (g)", 11, lambda r: round(db.ready_grams(r), 1) or None, "#,##0.##", True, None),
            ("کل موجودی (g)", 14, lambda r: round(r["potential"], 1), "#,##0.##", True, None),
            ("هدف (g)", 10, lambda r: round(r["target_eff"], 1), "#,##0.##", False, None),
            ("پیشنهاد سفارش اویل (g)", 14, lambda r: r["suggest"], "#,##0.##", True, None),
            ("آخرین قیمت خرید", 14, lambda r: r["prices"][-1]["price"] if r["prices"] else None, "#,##0.##", False, "prices"),
            ("تاریخ آخرین قیمت", 13, lambda r: jdate(r["prices"][-1]["date"]) if r["prices"] else "", None, False, "prices"),
            ("قیمت قبلی", 12, lambda r: r["prices"][-2]["price"] if len(r["prices"]) > 1 else None, "#,##0.##", False, "prices"),
            ("تغییر قیمت", 10, lambda r: ((r["prices"][-1]["price"] - r["prices"][-2]["price"]) / r["prices"][-2]["price"])
             if len(r["prices"]) > 1 and r["prices"][-2]["price"] else None, "+0%;-0%;0%", False, "prices"),
            ("روند قیمت", 60, lambda r: price_trend(r["prices"], 6), None, False, "prices")]
    cols = [c for c in cols if c[5] is None or c[5] in show]
    ws.append([c[0] for c in cols])
    red = PatternFill("solid", fgColor="FBE9E6")
    amb = PatternFill("solid", fgColor="FFF1D6")
    low = db.settings["low"]
    for r in rows:
        ws.append([c[2](r) for c in cols])
        i = ws.max_row
        for j, c in enumerate(cols, start=1):
            if c[3]:
                ws.cell(i, j).number_format = c[3]
        fill = red if r["potential"] < low else (amb if (r["edged"] or 0) < low else None)
        if fill:
            for j in range(1, len(cols) + 1):
                ws.cell(i, j).fill = fill
    n = ws.max_row
    if totals:
        ws.append([])
        tot = ["جمع"] + [""] * (len(cols) - 1)
        for j, c in enumerate(cols, start=1):
            if c[4]:
                L_ = ws.cell(2, j).column_letter
                tot[j - 1] = "=SUM(%s3:%s%d)" % (L_, L_, n)
        ws.append(tot)
        for j in range(1, len(cols) + 1):
            ws.cell(ws.max_row, j).font = Font(bold=True)
            ws.cell(ws.max_row, j).number_format = "#,##0.##"
    _xl_style(ws, 2, len(cols), [c[1] for c in cols])
    ws.auto_filter.ref = "A2:%s%d" % (ws.cell(2, len(cols)).column_letter, n)

    # per supplier: what to order
    ws2 = wb.create_sheet("سفارش به تفکیک ساپلایر" if sups_ok else "پیشنهاد سفارش")
    ws2.append((["ساپلایر", "تلفن / تماس"] if sups_ok else []) + ["کد", "عطر", "پیشنهاد سفارش اویل (g)"] +
               (["آخرین قیمت", "مبلغ تقریبی"] if money else []))
    by = {}
    for r in rows:
        if r["suggest"] > 0:
            by.setdefault((r["supplier"] or "— بدون ساپلایر —") if sups_ok else "", []).append(r)
    for s_ in sorted(by):
        tot = 0
        for r in sorted(by[s_], key=lambda r: code_key(r["code"])):
            last = r["prices"][-1]["price"] if r["prices"] else None
            sup = r.get("supplier_row")
            amount = last * r["suggest"] if last else None
            tot += amount or 0
            ws2.append(([s_, ((sup["phone"] or "") + " " + (sup["contact"] or "")).strip() if sup else ""] if sups_ok else []) +
                       [r["code"], ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), r["suggest"]] +
                       ([last, amount] if money else []))
        if totals:
            ws2.append((["جمع " + s_, ""] if sups_ok else []) + ["", "جمع" if not sups_ok else "",
                                                                  sum(r["suggest"] for r in by[s_])] +
                       (["", tot or None] if money else []))
            for c in ws2[ws2.max_row]:
                c.font = Font(bold=True)
        ws2.append([])
    nc = ws2.max_column
    for row in ws2.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, (int, float)):
                c.number_format = "#,##0"
    _xl_style(ws2, 1, nc, ([20, 22] if sups_ok else []) + [8, 34, 18] + ([14, 16] if money else []))

    if money:
        ws3 = wb.create_sheet("تاریخچه‌ی قیمت")
        ws3.append(["کد", "عطر", "تاریخ", "ساپلایر", "قیمت (%s)" % db.settings["price_unit"], "تغییر نسبت به قبلی", "توضیح"])
        sups = {r["id"]: r["name"] for r in db.q("SELECT id, name FROM suppliers")} if sups_ok else {}
        for r in rows:
            prev = None
            for p in r["prices"]:
                ch = (p["price"] - prev) / prev if prev else None
                ws3.append([r["code"], ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), jdate(p["date"]),
                            sups.get(p["supplier_id"], ""), p["price"], ch, p["note"] or ""])
                ws3.cell(ws3.max_row, 5).number_format = "#,##0"
                ws3.cell(ws3.max_row, 6).number_format = "+0%;-0%;0%"
                prev = p["price"]
        _xl_style(ws3, 1, 7, [8, 34, 12, 16, 16, 16, 30])

    ws4 = wb.create_sheet("خلاصه")
    ws4.sheet_view.rightToLeft = True
    items = [("تاریخ", today_j()), ("فیلتر", desc), ("تعداد عطر", len(rows))]
    if totals:
        items += [("مجموع ادج‌شده (g)", round(sum(r["edged"] or 0 for r in rows), 1)),
                  ("مجموع آماده‌ها (شیشه)", sum(sum(ready_counts(r).values()) for r in rows)),
                  ("مجموع آماده‌ها (g)", round(sum(db.ready_grams(r) for r in rows), 1)),
                  ("مجموع اویل (g)", round(sum(r["oil"] or 0 for r in rows), 1)),
                  ("کل موجودی اگر همه‌ی اویل‌ها ادج شوند (g)", round(sum(r["potential"] for r in rows), 1)),
                  ("مجموع پیشنهاد سفارش اویل (g)", sum(r["suggest"] for r in rows))]
    if money:
        items.append(("ارزش تقریبی انبار (با آخرین قیمت‌ها)", round(sum(r["value"] for r in rows))))
    items += [("هدف پیش‌فرض (g)", db.settings["target"]), ("حد کم (g)", db.settings["low"])]
    for k, v in items:
        ws4.append([k, v])
        ws4.cell(ws4.max_row, 1).font = Font(bold=True)
    ws4.column_dimensions["A"].width = 38
    ws4.column_dimensions["B"].width = 50
    wb.save(path)


def write_stock_template(db, path, rows):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "موجودی"
    ws.append(STOCK_HEAD)
    for r in sorted(rows, key=lambda r: code_key(r["code"])):
        ws.append([int(r["code"]) if str(r["code"]).isdigit() else r["code"], r["name"] or "", r["brand"] or "",
                   r["supplier"], None, round(r["oil"] or 0, 1), round(r["edged"] or 0, 1),
                   "، ".join(t["name"] for t in r["tags"] if not is_auto(t)), r["notes"] or "", r["density"], r["alcohol_ratio"],
                   r["body80"], r["body150"], r["target"]] + [r.get("r_" + k) or None for k, _, _ in READY_SIZES])
    _xl_style(ws, 1, len(STOCK_HEAD), [9, 28, 16, 16, 14, 16, 18, 20, 30, 14, 14, 12, 12, 14] + [12] * 6)
    wi = wb.create_sheet("راهنما")
    wi.sheet_view.rightToLeft = True
    for line in (
            "این فایل را پر کنید و از «ورود اکسل موجودی» به برنامه بدهید.",
            "فقط «کد عطر» اجباری است؛ هر ستونی که خالی بماند، مقدار فعلی برنامه دست نمی‌خورد.",
            "موجودی‌ها به گرم است و جایگزین موجودی فعلی می‌شود (برای شمارش انبار).",
            "قیمت خرید جدید: اگر با آخرین قیمت فرق داشته باشد، به تاریخچه‌ی قیمت اضافه می‌شود (قیمت‌های قبلی حذف نمی‌شوند).",
            "ساپلایر: اسم ساپلایر؛ اگر در برنامه نباشد ساخته می‌شود.",
            "تگ‌ها: با کاما جدا کنید، مثلاً «پرفروش، متریال گران». تگ‌های تازه ساخته می‌شوند.",
            "چگالی، نسبت الکل، گرم بادی‌ها و هدف سفارش: اگر خالی باشد از پیش‌فرض تنظیمات استفاده می‌شود.",
            "کد عطری که در برنامه نیست، به‌عنوان عطر جدید اضافه می‌شود.",
            "شیشه آماده: تعداد شیشه‌های بسته‌بندی‌شده‌ی هر حجم؛ جایگزین تعداد فعلی می‌شود (خالی = دست نمی‌خورد)."):
        wi.append([line])
    wi.column_dimensions["A"].width = 120
    wb.save(path)


# =========================================================================== dialogs
class Dialog(tk.Toplevel):
    def __init__(self, app, title, width=None):
        super().__init__(app)
        self.app = app
        self.db = app.db
        self.title(title)
        self.configure(bg=P["white"])
        self.transient(app)
        self.body = ttk.Frame(self, padding=16)
        self.body.pack(fill="both", expand=True)
        self.body.columnconfigure(0, weight=1)
        self.r = 0
        self.bind("<Escape>", lambda e: self.destroy())

    def row(self, label, widget, hint=None):
        ttk.Label(self.body, text=label).grid(row=self.r, column=1, sticky="ne", padx=(10, 0), pady=4)
        widget.grid(row=self.r, column=0, sticky="ew", pady=4)
        self.r += 1
        if hint:
            ttk.Label(self.body, text=hint, style="Muted.TLabel").grid(row=self.r, column=0, sticky="e")
            self.r += 1
        return widget

    def entry(self, value="", width=30, justify="right"):
        v = tk.StringVar(value="" if value is None else str(value))
        e = ttk.Entry(self.body, textvariable=v, width=width, justify=justify)
        e.var = v
        return e

    def buttons(self, ok_text, ok_cmd):
        bb = ttk.Frame(self, padding=(16, 0, 16, 16))
        bb.pack(fill="x")
        ttk.Button(bb, text=ok_text, style="Accent.TButton", command=ok_cmd).pack(side="right")
        ttk.Button(bb, text="انصراف", command=self.destroy).pack(side="right", padx=8)
        self.bind("<Return>", lambda e: ok_cmd())
        return bb

    def place(self):
        self.update_idletasks()
        self.geometry("+%d+%d" % (self.app.winfo_rootx() + 160, self.app.winfo_rooty() + 70))
        self.grab_set()

    def err(self, msg):
        messagebox.showwarning(self.title(), msg, parent=self)


def ask_grams(dlg, entry, label, allow_neg=False):
    v = num(entry.var.get())
    if v is None or (v < 0 and not allow_neg):
        dlg.err("%s را درست وارد کنید (عدد به گرم)." % label)
        return None
    return v


class PasswordDialog(Dialog):
    """change one's own password"""

    def __init__(self, app):
        super().__init__(app, "تغییر رمز من")
        self.e_old = self.row("رمز فعلی:", self.entry("", 24, "center"))
        self.e_new = self.row("رمز جدید:", self.entry("", 24, "center"))
        self.e_new2 = self.row("تکرار رمز جدید:", self.entry("", 24, "center"))
        for e in (self.e_old, self.e_new, self.e_new2):
            e.configure(show="•")
        self.buttons("ذخیره", self.ok)
        self.place()
        self.e_old.focus_set()

    def ok(self):
        u = self.db.one("SELECT * FROM users WHERE id=?", (self.app.user["id"],))
        if not check_pw(u, self.e_old.var.get()):
            return self.err("رمز فعلی درست نیست.")
        pw = self.e_new.var.get()
        if len(pw) < 4:
            return self.err("رمز حداقل ۴ حرف باشد.")
        if pw != self.e_new2.var.get():
            return self.err("رمز جدید و تکرارش یکی نیستند.")
        salt = os.urandom(16).hex()
        with self.db.tx("تغییر رمز %s" % display_name(u)) as con:
            con.execute("UPDATE users SET salt=?, pw_hash=? WHERE id=?", (salt, hash_pw(pw, salt), u["id"]))
        self.app.user = self.db.one("SELECT * FROM users WHERE id=?", (u["id"],))
        self.destroy()
        self.app.toast("✓ رمز شما عوض شد")


class EdgeDialog(Dialog):
    def __init__(self, app, r):
        super().__init__(app, "ادج کردن — %s" % r["code"])
        self.p = r
        ttk.Label(self.body, text="%s  %s %s" % (r["code"], r["brand"] or "", r["name"] or ""), style="CardTitle.TLabel").grid(
            row=self.r, column=0, columnspan=2, sticky="e", pady=(0, 8))
        self.r += 1
        ttk.Label(self.body, text="موجودی فعلی: اویل %s g   ·   ادج‌شده %s g" % (fmt_g(r["oil"]), fmt_g(r["edged"]))).grid(
            row=self.r, column=0, columnspan=2, sticky="e")
        self.r += 1
        self.oil = self.row("مقدار اویل برای ادج (گرم):", self.entry(fmt_g(max(r["oil"] or 0, 0)).replace(",", ""), 12, "center"))
        self.ratio = self.row("نسبت الکل به اویل:", self.entry(r["ratio"], 12, "center"),
                              "۱ یعنی هر ۱۰۰ گرم اویل + ۱۰۰ گرم الکل = ۲۰۰ گرم ادج‌شده")
        self.res = ttk.Label(self.body, text="", foreground=P["copper"])
        self.res.grid(row=self.r, column=0, columnspan=2, sticky="e", pady=(6, 0))
        self.r += 1
        for e in (self.oil, self.ratio):
            e.var.trace_add("write", lambda *a: self.calc())
        self.calc()
        self.buttons("ثبت ادج", self.ok)
        self.place()
        self.oil.focus_set()
        self.oil.select_range(0, "end")

    def calc(self):
        o, k = num(self.oil.var.get(), 0), num(self.ratio.var.get(), 1)
        self.res.configure(text="از اویل کم می‌شود: %s g   →   به ادج‌شده اضافه می‌شود: %s g" % (fmt_g(o), fmt_g(o * (1 + k))))

    def ok(self):
        o = ask_grams(self, self.oil, "مقدار اویل")
        k = num(self.ratio.var.get())
        if o is None:
            return
        if k is None or k < 0:
            return self.err("نسبت الکل را درست وارد کنید.")
        if o > (self.p["oil"] or 0) + 1e-6 and not messagebox.askyesno(
                self.title(), "این مقدار از موجودی اویل بیشتر است و اویل منفی می‌شود. ثبت شود؟", parent=self):
            return
        with self.db.tx("ادج کردن %s: %s گرم اویل مصرف شد و %s گرم ادج‌شده اضافه شد" % (self.p["code"], fmt_g(o), fmt_g(o * (1 + k)))) as con:
            b = self.app.new_batch(con, "edge", 1, note=self.p["code"])
            self.app.move(con, b, "edge", self.p["code"], oil=-o, edged=o * (1 + k), note="نسبت الکل %s" % k)
            edge_alcohol(self.db, con, b, o, k, "الکل ادج %s" % self.p["code"])
        self.destroy()
        self.app.refresh()


class PurchaseDialog(Dialog):
    def __init__(self, app, r):
        super().__init__(app, "ثبت خرید اویل — %s" % r["code"])
        self.p = r
        ttk.Label(self.body, text="%s  %s %s" % (r["code"], r["brand"] or "", r["name"] or ""), style="CardTitle.TLabel").grid(
            row=self.r, column=0, columnspan=2, sticky="e", pady=(0, 8))
        self.r += 1
        self.kind = tk.StringVar(value="oil")
        kf = ttk.Frame(self.body)
        ttk.Radiobutton(kf, text="اویل", value="oil", variable=self.kind).pack(side="right")
        ttk.Radiobutton(kf, text="عطر ادج‌شده (آماده)", value="edged", variable=self.kind).pack(side="right", padx=12)
        self.row("چه چیزی رسید:", kf)
        self.g = self.row("مقدار (گرم):", self.entry("", 12, "center"))
        sups = [s["name"] for s in self.db.q("SELECT name FROM suppliers ORDER BY name")]
        self.sup = tk.StringVar(value=r["supplier"])
        self.row("ساپلایر:", ttk.Combobox(self.body, textvariable=self.sup, values=sups, justify="right", width=28))
        self.price = self.row("قیمت خرید (%s):" % self.db.settings["price_unit"], self.entry("", 16, "center"),
                              "اختیاری؛ اگر وارد شود به تاریخچه‌ی قیمت این عطر اضافه می‌شود")
        self.date = self.row("تاریخ:", self.entry(today_j(), 14, "center"))
        self.note = self.row("توضیح:", self.entry("", 30))
        self.buttons("ثبت خرید", self.ok)
        self.place()
        self.g.focus_set()

    def ok(self):
        g = ask_grams(self, self.g, "مقدار")
        if g is None:
            return
        price = num(self.price.var.get())
        dt = parse_jdate(self.date.var.get()) or now_iso()
        what = "اویل" if self.kind.get() == "oil" else "عطر ادج‌شده"
        with self.db.tx("خرید %s %s: %s گرم%s%s" % (what, self.p["code"], fmt_g(g),
                                                    (" از " + self.sup.get().strip()) if self.sup.get().strip() else "",
                                                    (" — قیمت " + fmt_money(price)) if price else "")) as con:
            sid = supplier_id(con, self.sup.get().strip())
            if sid and not self.p["supplier_id"]:
                con.execute("UPDATE perfumes SET supplier_id=? WHERE code=?", (sid, self.p["code"]))
            b = self.app.new_batch(con, "purchase", 1, note=self.p["code"])
            if self.kind.get() == "oil":
                self.app.move(con, b, "purchase", self.p["code"], oil=g, note=self.note.var.get())
            else:
                self.app.move(con, b, "edged_in", self.p["code"], edged=g, note=self.note.var.get())
            if price:
                con.execute("INSERT INTO prices(id, code, supplier_id, price, date, note) VALUES(?,?,?,?,?,?)",
                            (new_id(), self.p["code"], sid, price, dt, "خرید %s گرم" % fmt_g(g)))
        self.destroy()
        self.app.refresh()


def supplier_id(con, name):
    name = (name or "").strip()
    if not name:
        return None
    r = con.execute("SELECT id FROM suppliers WHERE name=?", (name,)).fetchone()
    if r:
        return r[0]
    con.execute("INSERT INTO suppliers(id, name) VALUES(?, ?)", (new_id(), name))
    return con.execute("SELECT id FROM suppliers WHERE name=?", (name,)).fetchone()[0]


def tag_id(con, name):
    name = (name or "").strip()
    if not name:
        return None
    r = con.execute("SELECT id FROM tags WHERE name=?", (name,)).fetchone()
    if r:
        return r[0]
    con.execute("INSERT INTO tags(id, name, color, multiplier) VALUES(?, ?, ?, 1)", (new_id(), name, P["copper"]))
    return con.execute("SELECT id FROM tags WHERE name=?", (name,)).fetchone()[0]


class AdjustDialog(Dialog):
    def __init__(self, app, r):
        super().__init__(app, "اصلاح موجودی — %s" % r["code"])
        self.p = r
        ttk.Label(self.body, text="%s  %s %s" % (r["code"], r["brand"] or "", r["name"] or ""), style="CardTitle.TLabel").grid(
            row=self.r, column=0, columnspan=2, sticky="e", pady=(0, 8))
        self.r += 1
        self.oil = self.row("موجودی واقعی اویل (گرم):", self.entry(round(r["oil"] or 0, 1), 12, "center"))
        self.ed = self.row("موجودی واقعی ادج‌شده (گرم):", self.entry(round(r["edged"] or 0, 1), 12, "center"),
                           "مقدار شمارش‌شده را بنویسید؛ اختلاف در تاریخچه ثبت می‌شود")
        self.note = self.row("دلیل:", self.entry("شمارش انبار", 30))
        self.buttons("ثبت", self.ok)
        self.place()

    def ok(self):
        o = ask_grams(self, self.oil, "اویل", True)
        e = ask_grams(self, self.ed, "ادج‌شده", True)
        if o is None or e is None:
            return
        do, de = o - (self.p["oil"] or 0), e - (self.p["edged"] or 0)
        if abs(do) < 1e-9 and abs(de) < 1e-9:
            return self.destroy()
        with self.db.tx("اصلاح موجودی %s: اویل از %s به %s، ادج‌شده از %s به %s (%s)" % (
                self.p["code"], fmt_g(self.p["oil"] or 0), fmt_g(o), fmt_g(self.p["edged"] or 0), fmt_g(e),
                self.note.var.get())) as con:
            b = self.app.new_batch(con, "adjust", 1, note=self.p["code"])
            self.app.move(con, b, "adjust", self.p["code"], oil=do, edged=de, note=self.note.var.get())
        self.destroy()
        self.app.refresh()


class PerfumeDialog(Dialog):
    def __init__(self, app, code):
        super().__init__(app, "عطر" + (" — %s" % code if code else " جدید"))
        self.code = code
        p = self.db.one("SELECT * FROM perfumes WHERE code=?", (code,)) if code else None
        self.p = p
        nb = ttk.Notebook(self.body)
        nb.grid(row=0, column=0, columnspan=2, sticky="nsew")
        self.body.rowconfigure(0, weight=1)
        self.nb = nb
        # --- tab 0: stock & actions (existing perfumes)
        if code:
            self.build_summary(nb)
        # --- tab 1: details
        t1 = ttk.Frame(nb, padding=12)
        nb.add(t1, text="مشخصات")
        t1.columnconfigure(0, weight=1)
        self._t, self._r = t1, 0

        def row(label, w, hint=None):
            ttk.Label(t1, text=label).grid(row=self._r, column=1, sticky="ne", padx=(10, 0), pady=4)
            w.grid(row=self._r, column=0, sticky="ew", pady=4)
            self._r += 1
            if hint:
                ttk.Label(t1, text=hint, style="Muted.TLabel").grid(row=self._r, column=0, sticky="e")
                self._r += 1
            return w

        def ent(v, width=34, j="right"):
            sv = tk.StringVar(value="" if v is None else str(v))
            e = ttk.Entry(t1, textvariable=sv, width=width, justify=j)
            e.var = sv
            return e
        g = lambda k: (p[k] if p else None)
        self.e_code = row("کد عطر:", ent(code or "", 12, "center"))
        if code:
            self.e_code.configure(state="disabled")
        self.e_name = row("اسم عطر:", ent(g("name")))
        self.e_brand = row("برند:", ent(g("brand")))
        self.active = tk.BooleanVar(value=(g("active") is None or int(g("active")) == 1) if p else True)
        row("", ttk.Checkbutton(t1, text="فعال (عطر غیرفعال در سفارش و هشدارها حساب نمی‌شود)", variable=self.active))
        sups = [""] + [s["name"] for s in self.db.q("SELECT name FROM suppliers ORDER BY name")]
        cur = self.db.one("SELECT name FROM suppliers WHERE id=?", (g("supplier_id"),)) if g("supplier_id") else None
        self.sup = tk.StringVar(value=cur["name"] if cur else "")
        if app.can("view_suppliers"):
            row("ساپلایر:", ttk.Combobox(t1, textvariable=self.sup, values=sups, state="readonly", justify="right", width=32),
                "ساپلایر جدید را از پنجره‌ی «ساپلایرها» تعریف کنید")
        tf = ttk.Frame(t1)
        self.tag_vars = {}
        have = {r["tag_id"] for r in self.db.q("SELECT tag_id FROM perfume_tags WHERE code=?", (code,))} if code else set()
        st = ttk.Style(self)
        manual = [t for t in self.db.q("SELECT * FROM tags ORDER BY name") if not is_auto(t)]
        for i, t in enumerate(manual):
            v = tk.BooleanVar(value=t["id"] in have)
            self.tag_vars[t["id"]] = v
            sname = "T%s.TCheckbutton" % t["id"]
            st.configure(sname, foreground=tag_color(t))
            ttk.Checkbutton(tf, text="%s (×%s)" % (t["name"], fmt_g(t["multiplier"] or 1)), variable=v,
                            style=sname).grid(row=i // 3, column=2 - i % 3, sticky="e", padx=6)
        row("تگ‌های دستی:", tf)
        cur_auto = [t for t in ({r["code"]: r for r in app.rows}.get(code) or {}).get("tags", []) if is_auto(t)]
        af = ttk.Frame(t1)
        if cur_auto:
            for t in cur_auto:
                tk.Label(af, text=" %s " % t["name"], bg=tag_color(t), fg="white", font=app.F["small"]).pack(side="right", padx=2)
        else:
            ttk.Label(af, text="—", style="Muted.TLabel").pack(side="right")
        row("تگ‌های خودکار:", af, "خودکار طبق قانون هر تگ (از پنجره‌ی «تگ‌ها» تنظیم می‌شود)")
        self.notes = tk.Text(t1, height=2, width=40, font=app.F["base"], wrap="word", relief="solid", bd=1,
                             highlightthickness=0)
        self.notes.tag_configure("r", justify="right")
        self.notes.insert("1.0", g("notes") or "", "r")
        row("توضیحات:", self.notes)
        s = self.db.settings
        pf = ttk.LabelFrame(t1, text=" مقادیر مخصوص این عطر (خالی = پیش‌فرض) ", padding=8)
        pf.grid(row=self._r, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        self._r += 1
        self.params = {}
        for i, (k, lbl) in enumerate((("density", "چگالی (گرم بر میل) — پیش‌فرض %s" % fmt_g(s["density"])),
                                      ("alcohol_ratio", "نسبت الکل به اویل — پیش‌فرض %s" % fmt_g(s["alcohol_ratio"])),
                                      ("body80", "بادی ۸۰ میل (گرم) — پیش‌فرض %s" % fmt_g(s["body80"])),
                                      ("body150", "بادی ۱۵۰ میل (گرم) — پیش‌فرض %s" % fmt_g(s["body150"])),
                                      ("target", "هدف سفارش (گرم) — پیش‌فرض %s" % fmt_g(s["target"])))):
            sv = tk.StringVar(value="" if g(k) is None else fmt_g(g(k)).replace(",", ""))
            ttk.Entry(pf, textvariable=sv, width=10, justify="center").grid(row=i, column=0, sticky="w", pady=2)
            ttk.Label(pf, text=lbl).grid(row=i, column=1, sticky="e", padx=(10, 0))
            self.params[k] = sv
        if not code:
            self.e_oil = row("موجودی اولیه اویل (گرم):", ent("0", 12, "center"))
            self.e_ed = row("موجودی اولیه ادج‌شده (گرم):", ent("0", 12, "center"))
        # --- tab 2: prices
        t2 = ttk.Frame(nb, padding=12)
        if app.can("prices"):
            nb.add(t2, text="قیمت‌های خرید")
        self.ptv = ttk.Treeview(t2, columns=("note", "sup", "price", "date"), show="headings", height=8)
        for c, h, w in (("date", "تاریخ", 100), ("price", "قیمت", 120), ("sup", "ساپلایر", 130), ("note", "توضیح", 200)):
            self.ptv.heading(c, text=h)
            self.ptv.column(c, width=w, anchor="center" if c != "note" else "e")
        self.ptv.pack(fill="both", expand=True)
        pa = ttk.Frame(t2)
        pa.pack(fill="x", pady=(8, 0))
        self.np_price, self.np_date = tk.StringVar(), tk.StringVar(value=today_j())
        ttk.Label(pa, text="قیمت جدید:").pack(side="right")
        ttk.Entry(pa, textvariable=self.np_price, width=14, justify="center").pack(side="right", padx=4)
        ttk.Label(pa, text="تاریخ:").pack(side="right", padx=(8, 0))
        ttk.Entry(pa, textvariable=self.np_date, width=12, justify="center").pack(side="right", padx=4)
        ttk.Button(pa, text="افزودن", command=self.add_price).pack(side="right", padx=6)
        ttk.Button(pa, text="حذف قیمت انتخاب‌شده", command=self.del_price).pack(side="left")
        ttk.Label(t2, text="واحد قیمت: %s" % s["price_unit"], style="Muted.TLabel").pack(anchor="e", pady=(6, 0))
        self.chart = tk.Canvas(t2, height=130, bg=P["white"], highlightthickness=1, highlightbackground=P["beige"])
        self.chart.pack(fill="x", pady=(6, 0))
        self.chart.bind("<Configure>", lambda e: self.draw_chart())
        # --- tab 3: movements
        t3 = ttk.Frame(nb, padding=12)
        nb.add(t3, text="گردش موجودی")
        mtv = ttk.Treeview(t3, columns=("note", "ready", "edged", "oil", "qty", "kind", "ts"), show="headings", height=8)
        for c, h, w in (("ts", "زمان", 120), ("kind", "نوع", 110), ("qty", "تعداد/حجم", 80), ("oil", "اویل", 80),
                        ("edged", "ادج‌شده", 80), ("ready", "آماده", 90), ("note", "توضیح", 220)):
            mtv.heading(c, text=h)
            mtv.column(c, width=w, anchor="center" if c != "note" else "e")
        mtv.pack(fill="both", expand=True)
        if code:
            for m in self.db.q("SELECT m.*, b.undone FROM movements m LEFT JOIN batches b ON b.id=m.batch "
                               "WHERE m.code=? ORDER BY m.id DESC LIMIT 300", (code,)):
                mtv.insert("", "end", values=(
                    ("(لغو شده) " if m["undone"] else "") + (m["note"] or m["ref"] or ""),
                    ("%s%s × %s" % ("+" if m["ready"] > 0 else "−", fmt_g(abs(m["ready"])), SIZE_NAME.get(m["rsize"], m["rsize"])))
                    if m["ready"] else "",
                    fmt_g(m["edged"]) if m["edged"] else "", fmt_g(m["oil"]) if m["oil"] else "",
                    ("%s × %s" % (m["qty"], m["volume"])) if m["qty"] else "", KIND_NAMES.get(m["kind"], m["kind"]),
                    jdate(m["ts"], True)))
        self.load_prices()
        if app.can("manage") or not code:
            self.buttons("ذخیره", self.ok)
        else:
            bb = ttk.Frame(self, padding=(16, 0, 16, 16))
            bb.pack(fill="x")
            ttk.Button(bb, text="بستن", command=self.destroy).pack(side="right")
        self.place()

    # ------------------------------------------------------------ stock & actions tab
    def row_now(self):
        return {r["code"]: r for r in self.app.rows}.get(self.code)

    def build_summary(self, nb):
        t0 = ttk.Frame(nb, padding=12)
        nb.add(t0, text="موجودی و کارها")
        F = self.app.F
        cards = ttk.Frame(t0)
        cards.pack(fill="x")
        self.sv = {}
        for i, (k, lbl) in enumerate((("oil", "اویل"), ("edged", "ادج‌شده"), ("ready", "آماده"),
                                      ("potential", "کل موجودی"), ("on_order", "در راه"), ("daily", "مصرف روزانه"),
                                      ("days", "روز تا اتمام"), ("sold", "فروش دوره‌ی اخیر"), ("suggest", "پیشنهاد سفارش"))):
            c = tk.Frame(cards, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
            c.grid(row=i // 4, column=3 - i % 4, sticky="nsew", padx=3, pady=3)
            cards.columnconfigure(3 - i % 4, weight=1)
            tk.Label(c, text=lbl, bg=P["white"], fg=P["muted"], font=F["small"]).pack(anchor="e", padx=10, pady=(6, 0))
            v = tk.Label(c, text="", bg=P["white"], fg=P["copper"], font=F["head"])
            v.pack(anchor="e", padx=10, pady=(0, 6))
            self.sv[k] = v
        self.tags_lbl = ttk.Label(t0, text="", style="Muted.TLabel")
        self.tags_lbl.pack(anchor="e", pady=(4, 0))
        box = ttk.LabelFrame(t0, text=" تغییر دستی موجودی ", padding=10)
        if self.app.can("count"):
            box.pack(fill="x", pady=(10, 0))
        self.e_oil_now, self.e_ed_now, self.e_reason = tk.StringVar(), tk.StringVar(), tk.StringVar(value="اصلاح دستی")
        ttk.Label(box, text="اویل (گرم):").grid(row=0, column=5, sticky="e")
        ttk.Entry(box, textvariable=self.e_oil_now, width=10, justify="center").grid(row=0, column=4, padx=(4, 14))
        ttk.Label(box, text="ادج‌شده (گرم):").grid(row=0, column=3, sticky="e")
        ttk.Entry(box, textvariable=self.e_ed_now, width=10, justify="center").grid(row=0, column=2, padx=(4, 14))
        ttk.Label(box, text="دلیل:").grid(row=0, column=1, sticky="e")
        ttk.Entry(box, textvariable=self.e_reason, width=18, justify="right").grid(row=0, column=0, padx=4)
        ttk.Button(box, text="ثبت موجودی جدید", style="Accent.TButton", command=self.save_stock).grid(
            row=1, column=0, columnspan=6, sticky="w", pady=(8, 0))
        ttk.Label(box, text="عدد واقعی را بنویسید؛ اختلاف در تاریخچه ثبت می‌شود و قابل لغو است.",
                  style="Muted.TLabel").grid(row=1, column=1, columnspan=5, sticky="e", pady=(8, 0))
        act = ttk.LabelFrame(t0, text=" کارها برای همین عطر ", padding=10)
        act.pack(fill="x", pady=(10, 0))
        btns = (("ادج کردن…", self.do_edge), ("ورود کالا (خرید اویل)…", self.do_receive), ("فروش دستی…", self.do_sale),
                ("افزودن به سبد سفارش", self.do_basket), ("گزارش فروش…", lambda: SalesReportWindow(self.app)),
                ("گردش موجودی", lambda: self.nb.select(len(self.nb.tabs()) - 1)),
                ("قیمت‌ها", lambda: self.nb.select(len(self.nb.tabs()) - 2)),
                ("فعال / غیرفعال", self.do_toggle))
        for i, (txt, cmd) in enumerate(btns):
            ttk.Button(act, text=txt, command=cmd).grid(row=i // 4, column=3 - i % 4, sticky="ew", padx=3, pady=3)
            act.columnconfigure(3 - i % 4, weight=1)
        self._shown_stock = None
        self.bind("<FocusIn>", lambda e: self.update_summary())
        self.update_summary()

    def update_summary(self):
        if not hasattr(self, "sv"):
            return
        r = self.row_now()
        if not r:
            return
        u = lambda v: ("%s گرم" % fmt_g(v)) if v else "—"
        self.sv["oil"].configure(text=u(r["oil"] or 0) if r["oil"] else "0", fg=P["err"] if (r["oil"] or 0) < 0 else P["copper"])
        self.sv["edged"].configure(text=u(r["edged"] or 0) if r["edged"] else "0", fg=P["err"] if (r["edged"] or 0) < 0 else P["copper"])
        self.sv["potential"].configure(text=u(r["potential"]))
        self.sv["ready"].configure(text=ready_text(r, short=True) or "—")
        self.sv["on_order"].configure(text=u(r["on_order"]))
        self.sv["daily"].configure(text=("%s گرم" % fmt_g(r["daily"])) if r["daily"] else "—")
        self.sv["days"].configure(text=("%d روز" % r["days_left"]) if r["days_left"] is not None else "—")
        self.sv["sold"].configure(text=("%s گرم / %s شیشه" % (fmt_g(r["sold"]), fmt_g(r["bottles"]))) if r["sold"] else "—")
        self.sv["suggest"].configure(text=("%s گرم اویل" % fmt_g(r["suggest"])) if r["suggest"] else "—")
        self.tags_lbl.configure(text=("تگ‌ها: " + "، ".join(t["name"] for t in r["tags"])) if r["tags"] else "",)
        now = (r["oil"] or 0, r["edged"] or 0)
        if now != self._shown_stock:       # only when the stock really changed, never while the user is typing
            self._shown_stock = now
            self.e_oil_now.set(fmt_g(now[0]).replace(",", ""))
            self.e_ed_now.set(fmt_g(now[1]).replace(",", ""))
        self.title("عطر — %s  %s %s%s" % (r["code"], r["brand"] or "", r["name"] or "", "" if r["active"] else "  (غیرفعال)"))

    def save_stock(self):
        r = self.row_now()
        o, e = num(self.e_oil_now.get()), num(self.e_ed_now.get())
        if o is None or e is None:
            return self.err("موجودی را به گرم وارد کنید.")
        do, de = o - (r["oil"] or 0), e - (r["edged"] or 0)
        if abs(do) < 1e-9 and abs(de) < 1e-9:
            return
        with self.db.tx("اصلاح موجودی %s: اویل از %s به %s، ادج‌شده از %s به %s (%s)" % (
                r["code"], fmt_g(r["oil"] or 0), fmt_g(o), fmt_g(r["edged"] or 0), fmt_g(e), self.e_reason.get())) as con:
            b = self.app.new_batch(con, "adjust", 1, note=r["code"])
            self.app.move(con, b, "adjust", r["code"], oil=do, edged=de, note=self.e_reason.get())
        self.app.refresh()
        self.update_summary()

    def do_edge(self):
        code = self.code
        self.destroy()
        EdgeEntryWindow(self.app, prefill=code)

    def do_receive(self):
        code = self.code
        self.destroy()
        ReceiveWindow(self.app, prefill=code)

    def do_sale(self):
        code = self.code
        self.destroy()
        ManualSaleWindow(self.app, prefill=code)

    def do_basket(self):
        add_to_basket(self.app, [self.code])

    def do_toggle(self):
        r = self.row_now()
        to = 0 if r["active"] else 1
        with self.db.tx("%s کردن عطر %s" % ("فعال" if to else "غیرفعال", r["code"])) as con:
            con.execute("UPDATE perfumes SET active=? WHERE code=?", (to, r["code"]))
        self.active.set(bool(to))
        self.app.refresh()
        self.update_summary()

    def place(self):
        # not modal: from here the user opens the other windows (edge, receive, sale, basket)
        self.update_idletasks()
        self.geometry("+%d+%d" % (self.app.winfo_rootx() + 160, self.app.winfo_rooty() + 50))

    def load_prices(self):
        self.ptv.delete(*self.ptv.get_children())
        if not self.code:
            return
        sups = {r["id"]: r["name"] for r in self.db.q("SELECT id, name FROM suppliers")}
        prev = None
        for p in self.db.q("SELECT * FROM prices WHERE code=? ORDER BY date, id", (self.code,)):
            ch = ""
            if prev:
                ch = "  (%+.0f%%)" % ((p["price"] - prev) / prev * 100)
            self.ptv.insert("", 0, iid=str(p["id"]), values=(p["note"] or "", sups.get(p["supplier_id"], ""),
                                                            fmt_money(p["price"]) + ch, jdate(p["date"])))
            prev = p["price"]
        self.draw_chart()

    def draw_chart(self):
        c = getattr(self, "chart", None)
        if c is None or not self.code:
            return
        c.delete("all")
        ps = [p for p in self.db.q("SELECT price, date FROM prices WHERE code=? ORDER BY date, id", (self.code,)) if p["price"]]
        w, h = max(c.winfo_width(), 300), max(c.winfo_height(), 100)
        if len(ps) < 2:
            c.create_text(w / 2, h / 2, text="برای نمودار حداقل دو قیمت لازم است", fill=P["muted"], font=self.app.F["small"])
            return
        lo, hi = min(p["price"] for p in ps), max(p["price"] for p in ps)
        if hi == lo:
            hi, lo = hi * 1.05 + 1, lo * 0.95
        pl, pr_, pt, pb = 70, 20, 16, 26
        pts = []
        for i, p in enumerate(ps):
            x = pl + (w - pl - pr_) * i / (len(ps) - 1)
            y = pt + (h - pt - pb) * (1 - (p["price"] - lo) / (hi - lo))
            pts.append((x, y, p))
        for v in (lo, hi):
            y = pt + (h - pt - pb) * (1 - (v - lo) / (hi - lo))
            c.create_line(pl, y, w - pr_, y, fill="#EFE7DE")
            c.create_text(pl - 6, y, text=fmt_money(v), anchor="e", fill=P["muted"], font=self.app.F["small"])
        c.create_line(*[v for x, y, _ in pts for v in (x, y)], fill=P["copper"], width=2)
        for i, (x, y, p) in enumerate(pts):
            c.create_oval(x - 3, y - 3, x + 3, y + 3, fill=P["copper"], outline="")
            if i in (0, len(pts) - 1) or len(pts) <= 6:
                c.create_text(x, h - 12, text=jdate(p["date"]), fill=P["muted"], font=self.app.F["small"])

    def add_price(self):
        if not self.code:
            return self.err("اول عطر را ذخیره کنید.")
        pr = num(self.np_price.get())
        if not pr:
            return self.err("قیمت را وارد کنید.")
        dt = parse_jdate(self.np_date.get()) or now_iso()
        sid = None
        with self.db.tx("قیمت جدید %s: %s" % (self.code, fmt_money(pr))) as con:
            sid = supplier_id(con, self.sup.get())
            con.execute("INSERT INTO prices(id, code, supplier_id, price, date, note) VALUES(?,?,?,?,?,?)",
                        (new_id(), self.code, sid, pr, dt, ""))
        self.np_price.set("")
        self.load_prices()
        self.app.refresh()

    def del_price(self):
        s = self.ptv.selection()
        if s and messagebox.askyesno(self.title(), "قیمت انتخاب‌شده حذف شود؟", parent=self):
            with self.db.tx("حذف یک قیمت از %s" % self.code) as con:
                con.execute("DELETE FROM prices WHERE id=?", (s[0],))
            self.load_prices()
            self.app.refresh()

    def ok(self):
        code = self.code or clean_code(self.e_code.var.get())
        if not code:
            return self.err("کد عطر را وارد کنید.")
        if not self.code and self.db.one("SELECT 1 FROM perfumes WHERE code=?", (code,)):
            return self.err("عطری با این کد وجود دارد.")
        vals = {}
        for k, sv in self.params.items():
            t = sv.get().strip()
            if t == "":
                vals[k] = None
            else:
                v = num(t)
                if v is None or v < 0:
                    return self.err("مقدار «%s» درست نیست." % k)
                vals[k] = v
        with self.db.tx(("ویرایش عطر %s" if self.code else "عطر جدید %s") % code) as con:
            sid = supplier_id(con, self.sup.get()) if self.sup.get() else None
            if not self.code:
                con.execute("INSERT INTO perfumes(code) VALUES(?)", (code,))
            con.execute("UPDATE perfumes SET name=?, brand=?, supplier_id=?, notes=?, density=?, alcohol_ratio=?, "
                        "body80=?, body150=?, target=?, active=? WHERE code=?",
                        (self.e_name.var.get().strip(), self.e_brand.var.get().strip(), sid,
                         self.notes.get("1.0", "end").strip(), vals["density"], vals["alcohol_ratio"],
                         vals["body80"], vals["body150"], vals["target"], 1 if self.active.get() else 0, code))
            con.execute("DELETE FROM perfume_tags WHERE code=?", (code,))
            for tid, v in self.tag_vars.items():
                if v.get():
                    con.execute("INSERT INTO perfume_tags(code, tag_id) VALUES(?,?)", (code, tid))
            if not self.code:
                o, e = num(self.e_oil.var.get(), 0), num(self.e_ed.var.get(), 0)
                if o or e:
                    b = self.app.new_batch(con, "adjust", 1, note=code)
                    self.app.move(con, b, "adjust", code, oil=o, edged=e, note="موجودی اولیه")
        self.destroy()
        self.app.refresh()


class SettingsDialog(PageDialog):
    METHODS = (("sales", "بر اساس سرعت فروش (پیشنهادی)"), ("target", "هدف ثابت برای همه‌ی عطرها"))

    def __init__(self, app):
        super().__init__(app, "تنظیمات")
        s = self.db.settings
        nb = ttk.Notebook(self.body)
        nb.grid(row=0, column=0, columnspan=2, sticky="nsew")
        root_body = self.body
        self.f = {}

        def tab(title):
            t = ttk.Frame(nb, padding=14)
            t.columnconfigure(0, weight=1)
            nb.add(t, text=title)
            self.body, self.r = t, 0
            return t

        def field(k, lbl, hint=None, width=14):
            val = s.get(k, DEFAULT_SETTINGS.get(k))
            txt = fmt_g(val).replace(",", "") if isinstance(DEFAULT_SETTINGS.get(k), float) else str(val or "")
            self.f[k] = self.row(lbl, self.entry(txt, width, "center"), hint)

        tab("سفارش و هشدار")
        self.method = tk.StringVar(value=dict(self.METHODS).get(s.get("method") or "sales", self.METHODS[0][1]))
        self.row("روش پیشنهاد سفارش:", ttk.Combobox(self.body, textvariable=self.method, state="readonly", width=32,
                                                   justify="right", values=[n for _, n in self.METHODS]),
                 "سرعت فروش: مصرف روزانه × (زمان تحویل + روزهای ذخیره). عطرِ بدون فروش پیشنهاد نمی‌گیرد.")
        field("velocity_days", "مصرف روزانه از فروش چند روز اخیر:")
        field("lead_days", "زمان تحویل ساپلایر (روز، پیش‌فرض):", "برای هر ساپلایر جدا هم در پنجره‌ی ساپلایرها قابل تعیین است")
        field("cover_days", "بعد از رسیدن سفارش، چند روز کافی باشد:")
        field("alert_days", "هشدار «رو به اتمام» وقتی کمتر از … روز موجودی:")
        field("target", "هدف ثابت هر عطر (گرم):", "در روش «هدف ثابت»، یا برای عطری که هدف مخصوص دارد")
        field("round_to", "گرد کردن پیشنهاد سفارش به (گرم):")
        tab("ادج و مصرف")
        field("density", "چگالی (گرم در هر میل):", "۱ یعنی ۵۰ میل = ۵۰ گرم")
        field("alcohol_ratio", "نسبت الکل به اویل:", "۱ یعنی ۱۰۰ گرم اویل + ۱۰۰ گرم الکل = ۲۰۰ گرم ادج‌شده")
        field("body80", "بادی کلون ۸۰ میل (گرم ادج‌شده):")
        field("body150", "بادی کلون ۱۵۰ میل (گرم ادج‌شده):")
        field("edge_trigger", "پیشنهاد ادج وقتی ادج‌شده کمتر از (گرم):")
        field("edge_target", "ادج تا رسیدن به (گرم):")
        field("low", "حد «موجودی کم» برای تگ‌ها و فیلترها (گرم):")
        field("price_unit", "واحد قیمت:", None, 18)
        field("manual_channels", "کانال‌های فروش دستی:", "با «،» جدا کنید؛ مثلاً هدیه، نمایشگاه، همکار", 40)
        ttk.Button(self.body, text="کدهای یادگرفته‌شده و نادیده‌ها در ثبت فروش…",
                   command=lambda: CodeMapWindow(self.app)).grid(row=self.r, column=0, sticky="e", pady=(8, 0))
        self.r += 1
        tab("این کامپیوتر و Google Drive")
        self.uname = self.row("نام کاربر این کامپیوتر:", self.entry(self.app.db.user, 24),
                              "در «گزارش فعالیت» کنار کارهای این کامپیوتر نوشته می‌شود")
        df = ttk.Frame(self.body)
        self.path = tk.StringVar(value=self.db.folder)
        ttk.Entry(df, textvariable=self.path, width=50, state="readonly").pack(side="right", fill="x", expand=True)
        self.row("پوشه‌ی داده:", df, "این کامپیوتر: %s" % self.db.pc)
        bf = ttk.Frame(self.body)
        ttk.Button(bf, text="انتخاب پوشه‌ی Google Drive…", command=self.choose_folder).pack(side="right")
        ttk.Button(bf, text="پشتیبان‌گیری…", command=self.backup).pack(side="right", padx=8)
        self.row("", bf)
        field("keep_backups", "تعداد پشتیبان‌های خودکار روزانه که نگه داشته شود:",
              "هر روز یک نسخه‌ی کامل در پوشه‌ی backups داخل پوشه‌ی داده ذخیره می‌شود")
        ib = ttk.Frame(self.body)
        ttk.Button(ib, text="باز کردن پوشه‌ی فروش", command=lambda: (os.makedirs(inbox_dir(self.db), exist_ok=True),
                                                                   L.open_path(inbox_dir(self.db)))).pack(side="right")
        self.row("پوشه‌ی فروش:", ib, "فایل‌های فروش (PDF سایت / اکسل حضوری) را اینجا بیندازید تا برنامه پیشنهاد ثبت بدهد")
        self.body, self.r = root_body, 1
        self.buttons("ذخیره", self.ok)
        self.place()

    def ok(self):
        d = {}
        for k, e in self.f.items():
            if k in ("price_unit", "manual_channels"):
                d[k] = e.var.get().strip() or DEFAULT_SETTINGS[k]
                continue
            v = num(e.var.get())
            if v is None or v < 0:
                return self.err("مقدار «%s» درست نیست." % k)
            d[k] = v
        d["method"] = {n: k for k, n in self.METHODS}.get(self.method.get(), "sales")
        un = self.uname.var.get().strip()
        if un and un != self.app.db.user:
            self.app.local["user_name"] = un
            save_local(self.app.local)
            self.app.db.user = un
        changed = {k: v for k, v in d.items() if str(self.db.settings.get(k)) != str(v) and
                   not (isinstance(v, float) and num(self.db.settings.get(k)) == v)}
        if changed:
            self.db.save_settings(changed)
        self.destroy()
        self.app.refresh()

    def choose_folder(self):
        d = filedialog.askdirectory(parent=self, title="پوشه‌ی داده در Google Drive (روی همه‌ی کامپیوترها همین پوشه)")
        if not d or os.path.normcase(os.path.abspath(d)) == os.path.normcase(os.path.abspath(self.db.folder)):
            return
        if journal_files(d):
            if not messagebox.askyesno(self.title(), "این پوشه داده‌ی برنامه را دارد (از کامپیوتر دیگر).\n"
                                                     "به همین داده وصل شود؟\n\n"
                                                     "داده‌ی فعلی این کامپیوتر به آن اضافه نمی‌شود.", parent=self):
                return
            if self.app.open_db(d):
                self.destroy()
                self.app.refresh()
            return
        if not messagebox.askyesno(self.title(), "داده‌ی فعلی به این پوشه منتقل شود؟\n%s\n\n"
                                                 "بعد روی کامپیوترهای دیگر هم همین پوشه را انتخاب کنید." % d, parent=self):
            return
        cur = self.db.con
        try:
            new = DB(d, self.db.pc, self.db.user)
            new.snapshot_from(cur)
        except Exception as e:
            return self.err("انتقال ممکن نشد:\n%s" % e)
        if self.app.open_db(d):
            messagebox.showinfo(self.title(), "داده منتقل شد.\nروی کامپیوترهای دیگر: تنظیمات ← «انتخاب پوشه‌ی Google Drive» "
                                              "← همین پوشه.", parent=self)
            self.destroy()
            self.app.refresh()

    def backup(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".db",
                                         initialfile="haal_stock-backup-%s.db" % today_j().replace("/", "-"))
        if not p:
            return
        try:
            dst = sqlite3.connect(p)
            self.db.con.backup(dst)
            dst.close()
            messagebox.showinfo(self.title(), "پشتیبان ذخیره شد.", parent=self)
        except Exception as e:
            self.err(str(e))


# --------------------------------------------------------------------------- suppliers & tags
class ListEditor(Page):
    """left: list, right: form"""
    FIELDS = ()
    TABLE = ""
    TITLE = ""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.db = app.db
        self.title(self.TITLE)
        self.configure(bg=P["app"])
        self.transient(app)
        main = ttk.Frame(self, padding=14, style="App.TFrame")
        main.pack(fill="both", expand=True)
        left = tk.Frame(main, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        left.pack(side="left", fill="both", expand=True)
        cols = self.LIST_COLS
        self.tv = ttk.Treeview(left, columns=[c for c, _, _ in cols], show="headings", height=8)
        for c, h, w in cols:
            self.tv.heading(c, text=h)
            self.tv.column(c, width=w, anchor="e" if c == "name" else "center")
        self.tv.pack(fill="both", expand=True, padx=6, pady=6)
        self.tv.bind("<<TreeviewSelect>>", lambda e: self.load())
        right = tk.Frame(main, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        right.pack(side="right", fill="y", padx=(12, 0))
        self.form = ttk.Frame(right, padding=12)
        self.form.pack(fill="both")
        self.vars = {}
        for i, (k, lbl) in enumerate(self.FIELDS):
            ttk.Label(self.form, text=lbl).grid(row=i, column=1, sticky="e", padx=(8, 0), pady=4)
            v = tk.StringVar()
            ttk.Entry(self.form, textvariable=v, width=30, justify="right").grid(row=i, column=0, pady=4)
            self.vars[k] = v
        bf = ttk.Frame(self.form)
        bf.grid(row=len(self.FIELDS) + 1, column=0, columnspan=2, pady=(12, 0), sticky="e")
        ttk.Button(bf, text="ذخیره", style="Accent.TButton", command=self.save).pack(side="right")
        ttk.Button(bf, text="جدید", command=self.new).pack(side="right", padx=8)
        ttk.Button(bf, text="حذف", command=self.delete).pack(side="right")
        self.extra(right)
        self.cur = None
        self.reload()
        self.geometry("+%d+%d" % (app.winfo_rootx() + 120, app.winfo_rooty() + 60))

    def extra(self, parent):
        pass

    def reload(self):
        self.tv.delete(*self.tv.get_children())
        for r in self.rows():
            self.tv.insert("", "end", iid=str(r["id"]), values=self.list_values(r))

    def new(self):
        self.cur = None
        self.tv.selection_remove(*self.tv.selection())
        for v in self.vars.values():
            v.set("")
        self.defaults()

    def defaults(self):
        pass

    def load(self):
        s = self.tv.selection()
        if not s:
            return
        r = self.db.one("SELECT * FROM %s WHERE id=?" % self.TABLE, (s[0],))
        self.cur = r["id"]
        keys = r.keys()
        for k, v in self.vars.items():
            if k not in keys:
                continue
            x = r[k]
            v.set("" if x is None else (fmt_g(x).replace(",", "") if isinstance(x, float) else str(x)))

    def save(self):
        d = {k: v.get().strip() for k, v in self.vars.items()}
        if not d.get("name"):
            return messagebox.showwarning(self.TITLE, "اسم را وارد کنید.", parent=self)
        d = self.clean(d)
        if d is None:
            return
        try:
            with self.db.tx("%s %s «%s»" % ("ویرایش" if self.cur else "ساخت", self.KIND, d.get("name", ""))) as con:
                if self.cur:
                    con.execute("UPDATE %s SET %s WHERE id=?" % (self.TABLE, ", ".join("%s=?" % k for k in d)),
                                list(d.values()) + [self.cur])
                else:
                    d["id"] = new_id()
                    con.execute("INSERT INTO %s(%s) VALUES(%s)" % (self.TABLE, ", ".join(d), ", ".join("?" * len(d))),
                                list(d.values()))
        except sqlite3.IntegrityError:
            return messagebox.showwarning(self.TITLE, "این اسم قبلاً ثبت شده است.", parent=self)
        self.reload()
        self.app.refresh()
        self.new()

    def clean(self, d):
        return d


class SuppliersWindow(ListEditor):
    TABLE, TITLE, KIND = "suppliers", "ساپلایرها", "ساپلایر"
    FIELDS = (("name", "اسم:"), ("contact", "شخص رابط:"), ("phone", "تلفن:"), ("other", "تلگرام / ایمیل / سایت:"),
              ("address", "آدرس:"), ("lead_days", "زمان تحویل (روز):"), ("min_order", "حداقل سفارش:"), ("notes", "توضیحات:"))
    LIST_COLS = (("n", "تعداد عطر", 80), ("phone", "تلفن", 120), ("name", "ساپلایر", 180))

    def rows(self):
        return self.db.q("SELECT s.*, (SELECT COUNT(*) FROM perfumes p WHERE p.supplier_id=s.id) n "
                         "FROM suppliers s ORDER BY name")

    def list_values(self, r):
        return (r["n"], r["phone"] or "", r["name"])

    def delete(self):
        if not self.cur:
            return
        n = self.db.one("SELECT COUNT(*) c FROM perfumes WHERE supplier_id=?", (self.cur,))["c"]
        if not messagebox.askyesno(self.TITLE, "ساپلایر حذف شود؟%s" % (
                "\n(%d عطر بدون ساپلایر می‌شوند)" % n if n else ""), parent=self):
            return
        with self.db.tx("حذف ساپلایر «%s»" % self.vars["name"].get()) as con:
            con.execute("UPDATE perfumes SET supplier_id=NULL WHERE supplier_id=?", (self.cur,))
            con.execute("DELETE FROM suppliers WHERE id=?", (self.cur,))
        self.reload()
        self.app.refresh()
        self.new()

    def extra(self, parent):
        f = ttk.Frame(parent, padding=(12, 0, 12, 12))
        f.pack(fill="x")
        ttk.Separator(f).pack(fill="x", pady=8)
        ttk.Label(f, text="ساپلایر انتخاب‌شده را به عطرهای انتخاب‌شده در جدول اصلی بده:", style="Muted.TLabel").pack(anchor="e")
        ttk.Button(f, text="اختصاص به عطرهای انتخاب‌شده", command=self.assign).pack(anchor="e", pady=4)

    def assign(self):
        if not self.cur:
            return messagebox.showinfo(self.TITLE, "اول یک ساپلایر را از لیست انتخاب کنید.", parent=self)
        codes = list(self.app.tv.selection())
        if not codes:
            return messagebox.showinfo(self.TITLE, "در جدول اصلی چند عطر را انتخاب کنید (Ctrl یا Shift + کلیک).",
                                       parent=self)
        with self.db.tx("ساپلایر «%s» برای %d عطر: %s" % (self.vars["name"].get(), len(codes), "، ".join(codes[:15]))) as con:
            con.executemany("UPDATE perfumes SET supplier_id=? WHERE code=?", [(self.cur, c) for c in codes])
        self.reload()
        self.app.refresh()
        self.app.toast("✓ به %d عطر اختصاص داده شد" % len(codes))


class TagsWindow(ListEditor):
    TABLE, TITLE, KIND = "tags", "تگ‌ها", "تگ"
    FIELDS = (("name", "اسم تگ:"), ("multiplier", "ضریب سفارش:"), ("notes", "توضیح:"))
    LIST_COLS = (("n", "تعداد عطر", 70), ("rule", "قانون", 210), ("mult", "ضریب", 55), ("name", "تگ", 150))

    def rows(self):
        counts = {}
        for r in self.app.rows:
            for t in r["tags"]:
                counts[t["id"]] = counts.get(t["id"], 0) + 1
        out = []
        for t in self.db.q("SELECT * FROM tags ORDER BY name"):
            d = dict(t)
            d["n"] = counts.get(t["id"], 0)
            out.append(d)
        return out

    def list_values(self, r):
        return (r["n"], rule_text(r), fmt_g(r["multiplier"] or 1), r["name"])

    def reload(self):
        self.tv.delete(*self.tv.get_children())
        for r in self.rows():
            tg = "c%s" % r["id"]
            self.tv.tag_configure(tg, foreground=tag_color(r))
            self.tv.insert("", "end", iid=str(r["id"]), values=self.list_values(r), tags=(tg,))

    def extra(self, parent):
        # colour
        cf = ttk.Frame(self.form)
        cf.grid(row=len(self.FIELDS), column=0, sticky="ew", pady=4)
        ttk.Label(self.form, text="رنگ:").grid(row=len(self.FIELDS), column=1, sticky="e", padx=(8, 0))
        self.vars["color"] = tk.StringVar(value=P["copper"])
        self.swatch = tk.Label(cf, width=4, bg=P["copper"], relief="solid", bd=1)
        self.swatch.pack(side="right")
        ttk.Button(cf, text="انتخاب رنگ…", command=self.pick_color).pack(side="right", padx=6)
        for i, c in enumerate(("#B3261E", "#E07B00", "#C9A227", "#2E7D46", "#1F6FB2", "#7B3FA0", "#B87333", "#54371C")):
            b = tk.Label(cf, bg=c, width=2, cursor="hand2", relief="flat")
            b.pack(side="left", padx=1)
            b.bind("<Button-1>", lambda e, c=c: self.set_color(c))
        self.vars["color"].trace_add("write", lambda *a: self._sw())

        # automatic rule
        f = ttk.LabelFrame(parent, text=" تگ خودکار ", padding=10)
        f.pack(fill="x", padx=12, pady=(0, 8))
        self.vars["rule_field"] = tk.StringVar(value=MANUAL_RULE)
        self.vars["rule_op"] = tk.StringVar(value=RULE_OP_NAME[">"])
        self.vars["rule_value"] = tk.StringVar()
        r1 = ttk.Frame(f)
        r1.pack(fill="x")
        ttk.Label(r1, text="اگر").pack(side="right")
        self.cb_field = ttk.Combobox(r1, textvariable=self.vars["rule_field"], state="readonly", width=17, justify="right",
                                     values=[MANUAL_RULE] + [n for _, n in RULE_FIELDS])
        self.cb_field.pack(side="right", padx=4)
        self.cb_op = ttk.Combobox(r1, textvariable=self.vars["rule_op"], state="readonly", width=8, justify="right",
                                  values=[n for _, n in RULE_OPS])
        self.cb_op.pack(side="right", padx=4)
        self.e_val = ttk.Entry(r1, textvariable=self.vars["rule_value"], width=10, justify="center")
        self.e_val.pack(side="right", padx=4)
        self.unit = ttk.Label(r1, text="گرم")
        self.unit.pack(side="right")
        self.vars["rule_field"].trace_add("write", lambda *a: self._rule_state())
        ttk.Label(f, text="با انتخاب قانون، عطرها خودکار وارد این تگ می‌شوند یا از آن بیرون می‌آیند\n"
                         "(مثلاً «کل اگر ادج شود کمتر از 150» یا «آخرین قیمت خرید بیشتر از 5,000»).\n"
                         "«دستی» یعنی خودتان تگ را به عطرها می‌دهید.",
                  style="Muted.TLabel", justify="right").pack(anchor="e", pady=(6, 0))

        g = ttk.Frame(parent, padding=(12, 0, 12, 12))
        g.pack(fill="x")
        ttk.Label(g, text="ضریب سفارش: پیشنهاد سفارش عطرهای این تگ در این عدد ضرب می‌شود\n"
                          "(مثلاً پرفروش 1.5 = پنجاه درصد بیشتر، متریال گران 0.7 = کمتر).\n"
                          "اگر عطری چند تگ داشته باشد، بزرگ‌ترین ضریب حساب می‌شود.",
                  style="Muted.TLabel", justify="right").pack(anchor="e")
        ttk.Separator(g).pack(fill="x", pady=8)
        b = ttk.Frame(g)
        b.pack(anchor="e")
        self.btn_add = ttk.Button(b, text="افزودن به عطرهای انتخاب‌شده", command=lambda: self.assign(True))
        self.btn_add.pack(side="right")
        self.btn_rm = ttk.Button(b, text="برداشتن از آن‌ها", command=lambda: self.assign(False))
        self.btn_rm.pack(side="right", padx=6)
        self._rule_state()

    def pick_color(self):
        from tkinter import colorchooser
        c = colorchooser.askcolor(color=self.vars["color"].get() or P["copper"], parent=self, title="رنگ تگ")
        if c and c[1]:
            self.set_color(c[1])

    def set_color(self, c):
        self.vars["color"].set(c.upper())

    def _sw(self):
        try:
            self.swatch.configure(bg=tag_color({"color": self.vars["color"].get()}))
        except tk.TclError:
            pass

    def _rule_state(self):
        manual = self.vars["rule_field"].get() in ("", MANUAL_RULE)
        st = "disabled" if manual else "normal"
        self.cb_op.configure(state="disabled" if manual else "readonly")
        self.e_val.configure(state=st)
        price = RULE_FIELD_CODE.get(self.vars["rule_field"].get()) == "price"
        self.unit.configure(text=self.db.settings.get("price_unit", "") if price else "گرم")
        for w in (self.btn_add, self.btn_rm):
            w.configure(state="normal" if manual else "disabled")

    def defaults(self):
        self.vars["multiplier"].set("1")
        self.vars["color"].set(P["copper"])
        self.vars["rule_field"].set(MANUAL_RULE)
        self.vars["rule_op"].set(RULE_OP_NAME[">"])
        self.vars["rule_value"].set("")

    def load(self):
        super().load()
        r = self.db.one("SELECT * FROM tags WHERE id=?", (self.cur,)) if self.cur else None
        if not r:
            return
        self.vars["color"].set(tag_color(r))
        self.vars["rule_field"].set(RULE_FIELD_NAME.get(r["rule_field"], MANUAL_RULE) if is_auto(r) else MANUAL_RULE)
        self.vars["rule_op"].set(RULE_OP_NAME.get(r["rule_op"] or ">", RULE_OP_NAME[">"]))
        v = r["rule_value"]
        self.vars["rule_value"].set("" if v is None else (fmt_g(v).replace(",", "")))

    def clean(self, d):
        m = num(d.get("multiplier"), 1)
        if m is None or m < 0:
            messagebox.showwarning(self.TITLE, "ضریب را درست وارد کنید (مثلاً 1.5).", parent=self)
            return None
        d["multiplier"] = m
        d["color"] = tag_color({"color": d.get("color")})
        field = RULE_FIELD_CODE.get(d.get("rule_field"))
        if field:
            v = num(d.get("rule_value"))
            if v is None:
                messagebox.showwarning(self.TITLE, "برای تگ خودکار، عدد قانون را وارد کنید.", parent=self)
                return None
            d["rule_field"], d["rule_op"], d["rule_value"] = field, RULE_OP_CODE.get(d.get("rule_op"), ">"), v
        else:
            d["rule_field"], d["rule_op"], d["rule_value"] = None, None, None
        return d

    def delete(self):
        if self.cur and messagebox.askyesno(self.TITLE, "تگ حذف شود؟ (از همه‌ی عطرها برداشته می‌شود)", parent=self):
            with self.db.tx("حذف تگ «%s»" % self.vars["name"].get()) as con:
                con.execute("DELETE FROM perfume_tags WHERE tag_id=?", (self.cur,))
                con.execute("DELETE FROM tags WHERE id=?", (self.cur,))
            self.app.refresh()
            self.reload()
            self.new()

    def save(self):
        super().save()
        self.reload()          # counts of automatic tags need the refreshed rows

    def assign(self, add):
        if not self.cur:
            return messagebox.showinfo(self.TITLE, "اول یک تگ را از لیست انتخاب کنید.", parent=self)
        codes = list(self.app.tv.selection())
        if not codes:
            return messagebox.showinfo(self.TITLE, "در جدول اصلی چند عطر را انتخاب کنید.", parent=self)
        with self.db.tx("%s تگ «%s» %s %d عطر: %s" % ("افزودن" if add else "برداشتن", self.vars["name"].get(),
                                                      "به" if add else "از", len(codes), "، ".join(codes[:15]))) as con:
            for c in codes:
                if add:
                    con.execute("INSERT OR IGNORE INTO perfume_tags(code, tag_id) VALUES(?,?)", (c, self.cur))
                else:
                    con.execute("DELETE FROM perfume_tags WHERE code=? AND tag_id=?", (c, self.cur))
        self.app.refresh()
        self.reload()


# --------------------------------------------------------------------------- sync status / activity log
class SyncWindow(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("وضعیت همگام‌سازی")
        self.configure(bg=P["app"])
        self.transient(app)
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        self.head = tk.Label(m, text="", bg=P["app"], font=app.F["head"], justify="right", anchor="e")
        self.head.pack(fill="x")
        self.info = tk.Label(m, text="", bg=P["app"], fg=P["muted"], font=app.F["small"], justify="right", anchor="e")
        self.info.pack(fill="x", pady=(2, 8))
        card = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        card.pack(fill="both", expand=True)
        self.tv = ttk.Treeview(card, columns=("n", "last", "who", "user"), show="headings", height=8)
        for c, h, w in (("user", "کاربر", 160), ("who", "کامپیوتر", 160), ("last", "آخرین کار ثبت‌شده", 160),
                        ("n", "تعداد ثبت", 90)):
            self.tv.heading(c, text=h)
            self.tv.column(c, width=w, anchor="e" if c in ("user", "who") else "center")
        self.tv.pack(fill="both", expand=True, padx=6, pady=6)
        self.tv.tag_configure("me", background=P["cream2"])
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(10, 0))
        ttk.Button(bar, text="⟳ همگام‌سازی", style="Accent.TButton", command=self.sync).pack(side="right")
        ttk.Button(bar, text="گزارش فعالیت", command=lambda: ActivityWindow(app)).pack(side="right", padx=8)
        ttk.Button(bar, text="بستن", command=self.destroy).pack(side="left")
        tr = ttk.LabelFrame(m, text=" وقتی اینترنت نیست: انتقال دستی تغییرات ", padding=8)
        tr.pack(fill="x", pady=(10, 0))
        trb = ttk.Frame(tr)
        trb.pack(anchor="e")
        ttk.Button(trb, text="ذخیره‌ی تغییرات این کامپیوتر در فایل…", command=lambda: TransferDialog(app)).pack(side="right")
        b2 = ttk.Button(trb, text="اعمال فایل تغییرات کامپیوتر دیگر…", command=lambda: (import_transfer(app), self.fill()))
        b2.pack(side="right", padx=8)
        if not is_admin(app.user):
            b2.configure(state="disabled")
        tk.Label(tr, text="روی کامپیوتر بدون اینترنت فایل را بسازید، به کامپیوتری که اینترنت دارد ببرید و آنجا «اعمال» را بزنید "
                          "(فقط مدیر کل). وقتی اینترنت آن کامپیوتر هم برگشت، چیزی دو بار حساب نمی‌شود.",
                 bg=P["white"], fg=P["muted"], font=app.F["small"], justify="right", wraplength=520).pack(anchor="e", pady=(6, 0))
        tk.Label(m, text="هر کامپیوتر کارهایش را در فایل خودش داخل پوشه‌ی Google Drive می‌نویسد. «آخرین کار ثبت‌شده»\n"
                         "یعنی آخرین تغییری که از آن کامپیوتر به این کامپیوتر رسیده است. اگر روی کامپیوتر دیگری کاری\n"
                         "کرده‌اید و اینجا نیامده، روی آن کامپیوتر Google Drive را چک کنید (باید باز و وصل باشد).",
                 bg=P["app"], fg=P["muted"], font=app.F["small"], justify="right").pack(anchor="e", pady=(10, 0))
        self.fill()
        self.geometry("+%d+%d" % (app.winfo_rootx() + 200, app.winfo_rooty() + 90))

    def sync(self):
        self.app.sync_now()
        self.fill()

    def fill(self):
        st = getattr(self.app, "sync_state", None) or sync_state(self.app.db)
        self.head.configure(text="● " + st["status"], fg=st["color"])
        app_txt = {True: "باز است", False: "باز نیست", None: "نامشخص"}[st["app"]]
        self.info.configure(text="پوشه: %s\nدر Google Drive: %s   ·   برنامه‌ی Google Drive: %s   ·   آخرین بررسی: %s" % (
            self.app.db.folder, "بله" if st["drive"] else "خیر", app_txt if st["drive"] else "—", st["checked"]))
        self.tv.delete(*self.tv.get_children())
        for c in computers(self.app.db):
            me = c["pc"] == self.app.db.pc
            self.tv.insert("", "end", tags=("me",) if me else (), values=(
                c["n"], jdate(c["ts"], True) if c["ts"] else "—", (c["who"] or c["pc"]) + ("  (این کامپیوتر)" if me else ""),
                (self.app.db.user if me else c["user"]) or "—"))


class ActivityWindow(Page):
    """everything every computer has done (from all journals in the shared folder)"""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("گزارش فعالیت کاربران")
        self.configure(bg=P["app"])
        self.transient(app)
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        fb = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        fb.pack(fill="x")
        fi = ttk.Frame(fb, padding=(10, 8))
        fi.pack(fill="x")
        ttk.Label(fi, text="کاربر:").pack(side="right")
        self.f_user = tk.StringVar(value="همه")
        self.cb_user = ttk.Combobox(fi, textvariable=self.f_user, state="readonly", width=18, justify="right")
        self.cb_user.pack(side="right", padx=(4, 14))
        self.cb_user.bind("<<ComboboxSelected>>", lambda e: self.fill())
        ttk.Label(fi, text="جستجو:").pack(side="right")
        self.f_text = tk.StringVar()
        e = ttk.Entry(fi, textvariable=self.f_text, width=26, justify="right")
        e.pack(side="right", padx=(4, 14))
        e.bind("<KeyRelease>", lambda ev: self.fill())
        ttk.Label(fi, text="از تاریخ:").pack(side="right")
        self.f_from = tk.StringVar()
        e2 = ttk.Entry(fi, textvariable=self.f_from, width=11, justify="center")
        e2.pack(side="right", padx=(4, 14))
        e2.bind("<KeyRelease>", lambda ev: self.fill())
        ttk.Button(fi, text="خروجی اکسل", command=self.export).pack(side="left")
        ttk.Button(fi, text="⟳", width=3, command=self.sync).pack(side="left", padx=6)
        card = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        card.pack(fill="both", expand=True, pady=(10, 0))
        self.tv = ttk.Treeview(card, columns=("desc", "who", "user", "ts"), show="headings", height=8)
        for c, h, w in (("ts", "زمان", 130), ("user", "کاربر", 120), ("who", "کامپیوتر", 120), ("desc", "کار انجام‌شده", 620)):
            self.tv.heading(c, text=h)
            self.tv.column(c, width=w, anchor="e" if c in ("desc", "user", "who") else "center", stretch=c == "desc")
        sb = ttk.Scrollbar(card, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        self.tv.pack(fill="both", expand=True, padx=6, pady=6)
        self.count = ttk.Label(m, text="", style="App.TLabel")
        self.count.pack(anchor="e", pady=(6, 0))
        self.fill()
        fit_geometry(self, 1080, 660, 60, 40)

    def sync(self):
        self.app.sync_now()
        self.fill()

    def entries(self):
        users = sorted({e["user"] for e in self.app.db.log if e["user"]})
        self.cb_user.configure(values=["همه"] + users)
        u, t = self.f_user.get(), L.norm_search(self.f_text.get()) if self.f_text.get().strip() else ""
        since = parse_jdate(self.f_from.get()) if self.f_from.get().strip() else None
        out = []
        for e in reversed(self.app.db.log):
            if u != "همه" and e["user"] != u:
                continue
            if since and e["ts"][:10] < since[:10]:
                continue
            if t and t not in L.norm_search("%s %s %s" % (e["desc"], e["user"], e["who"])):
                continue
            out.append(e)
        return out

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        rows = self.entries()
        for e in rows[:3000]:
            self.tv.insert("", "end", values=(e["desc"], e["who"], e["user"], jdate(e["ts"], True)))
        self.count.configure(text="%d مورد%s" % (len(rows), "  (۳۰۰۰ مورد آخر نمایش داده شده)" if len(rows) > 3000 else ""))

    def export(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="گزارش-فعالیت-%s.xlsx" % today_j().replace("/", "-"),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "گزارش فعالیت"
        ws.append(["زمان", "کاربر", "کامپیوتر", "کار انجام‌شده"])
        for e in self.entries():
            ws.append([jdate(e["ts"], True), e["user"], e["who"], e["desc"]])
        _xl_style(ws, 1, 4, [18, 18, 18, 100])
        try:
            wb.save(p)
        except Exception as ex:
            return messagebox.showerror(self.title(), str(ex), parent=self)
        L.open_path(p)


# --------------------------------------------------------------------------- history
class HistoryWindow(Page):
    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.db = app.db
        self.title("تاریخچه‌ی ثبت‌ها")
        self.configure(bg=P["app"])
        self.transient(app)
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        top = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        top.pack(fill="both", expand=True)
        self.btv = ttk.Treeview(top, columns=("pc", "st", "rows", "file", "kind", "ts"), show="headings", height=8)
        for c, h, w in (("ts", "زمان", 130), ("kind", "نوع", 120), ("file", "فایل / عطر", 300), ("rows", "ردیف", 60),
                        ("st", "وضعیت", 90), ("pc", "کامپیوتر", 110)):
            self.btv.heading(c, text=h)
            self.btv.column(c, width=w, anchor="e" if c == "file" else "center")
        self.btv.pack(fill="both", expand=True, padx=6, pady=6)
        self.btv.bind("<<TreeviewSelect>>", lambda e: self.show_moves())
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=8)
        ttk.Button(bar, text="لغو این ثبت (برگرداندن موجودی)", command=self.undo).pack(side="right")
        ttk.Button(bar, text="لغو فقط ردیف انتخاب‌شده (جدول پایین)", command=self.undo_row).pack(side="left")
        ttk.Button(bar, text="خلاصه / چاپ این ثبت", command=lambda: self.btv.selection() and
                   SaleSummaryWindow(self.app, [self.btv.selection()[0]], "جزئیات ثبت")).pack(side="left", padx=8)
        ttk.Label(bar, text="با لغو، همه‌ی تغییرات موجودی آن ثبت برعکس می‌شود.", style="App.TLabel",
                  foreground=P["muted"]).pack(side="right", padx=10)
        bot = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        bot.pack(fill="both", expand=True)
        self.mtv = ttk.Treeview(bot, columns=("note", "edged", "oil", "qty", "name", "code"), show="headings", height=8)
        for c, h, w in (("code", "کد", 70), ("name", "عطر", 220), ("qty", "تعداد × حجم", 100), ("oil", "اویل", 90),
                        ("edged", "ادج‌شده", 90), ("note", "توضیح", 260)):
            self.mtv.heading(c, text=h)
            self.mtv.column(c, width=w, anchor="e" if c in ("name", "note") else "center")
        self.mtv.pack(fill="both", expand=True, padx=6, pady=6)
        self.load()
        fit_geometry(self, 1050, 700, 60, 40)

    def load(self):
        self.btv.delete(*self.btv.get_children())
        for b in self.db.q("SELECT * FROM batches ORDER BY ts DESC LIMIT 500"):
            self.btv.insert("", "end", iid=b["id"], values=(b["computer"] or "", "لغو شده" if b["undone"] else "✓",
                                                            b["rows"] or "", b["file_name"] or b["note"] or "",
                                                            KIND_NAMES.get(b["kind"], b["kind"]), jdate(b["ts"], True)))

    def show_moves(self):
        self.mtv.delete(*self.mtv.get_children())
        s = self.btv.selection()
        if not s:
            return
        names = {r["code"]: ("%s %s" % (r["brand"] or "", r["name"] or "")).strip()
                 for r in self.db.q("SELECT code, brand, name FROM perfumes")}
        self.mtv.tag_configure("undone", foreground="#A89E94")
        self.mtv.tag_configure("skip", foreground=P["err"])
        for m in self.db.q("SELECT * FROM movements WHERE batch=? ORDER BY id", (s[0],)):
            self.mtv.insert("", "end", iid="m%d" % m["id"], tags=("undone",) if m["undone"] else (), values=(
                ("(لغو شده) " if m["undone"] else "") + (m["note"] or m["ref"] or ""),
                fmt_g(m["edged"]) if m["edged"] else "", fmt_g(m["oil"]) if m["oil"] else "",
                ("%s × %s" % (fmt_g(m["qty"]), m["volume"])) if m["qty"] else "", names.get(m["code"], ""), m["code"]))
        for k in self.db.q("SELECT * FROM skipped_rows WHERE batch=? ORDER BY id", (s[0],)):
            self.mtv.insert("", "end", tags=("skip",), values=("ثبت نشد: %s" % (k["reason"] or ""), "", "",
                                                               ("%s × %s" % (fmt_g(k["qty"]), k["volume"])) if k["qty"] else "",
                                                               (k["name"] or "")[:60], k["code"] or ""))
        mats = {r["id"]: (r["name"], r["unit"] or "") for r in self.db.q("SELECT id, name, unit FROM materials")}
        for m in self.db.q("SELECT * FROM mat_moves WHERE batch=? ORDER BY id", (s[0],)):
            nm, un = mats.get(m["mat_id"], ("?", ""))
            self.mtv.insert("", "end", values=(m["note"] or "", "", "", "%s %s" % (fmt_g(m["qty"]), un), "ماده: " + nm, ""))

    def undo_row(self):
        s = self.mtv.selection()
        if not s or not s[0].startswith("m"):
            return messagebox.showinfo(self.title(), "یک ردیف از جدول پایین را انتخاب کنید.", parent=self)
        if undo_movement(self.app, int(s[0][1:])):
            self.show_moves()

    def undo(self):
        s = self.btv.selection()
        if not s:
            return
        b = self.db.one("SELECT * FROM batches WHERE id=?", (s[0],))
        if b["undone"]:
            return messagebox.showinfo(self.title(), "این ثبت قبلاً لغو شده است.", parent=self)
        if not messagebox.askyesno(self.title(), "«%s» (%s) لغو شود؟\nموجودی همه‌ی عطرهای آن برمی‌گردد." % (
                KIND_NAMES.get(b["kind"], b["kind"]), jdate(b["ts"], True)), parent=self):
            return
        with self.db.tx("لغو ثبت «%s» (%s) %s" % (KIND_NAMES.get(b["kind"], b["kind"]), jdate(b["ts"], True),
                                                  b["file_name"] or b["note"] or "")) as con:
            for m in con.execute("SELECT * FROM movements WHERE batch=? AND COALESCE(undone,0)=0", (b["id"],)).fetchall():
                con.execute("UPDATE perfumes SET oil=COALESCE(oil,0)-?, edged=COALESCE(edged,0)-? WHERE code=?",
                            (m["oil"] or 0, m["edged"] or 0, m["code"]))
            for mm in con.execute("SELECT * FROM mat_moves WHERE batch=?", (b["id"],)).fetchall():
                con.execute("UPDATE materials SET stock=COALESCE(stock,0)-? WHERE id=?", (mm["qty"] or 0, mm["mat_id"]))
            if b["kind"] in ("import", "receive"):
                con.execute("DELETE FROM prices WHERE note=?", ("batch:" + b["id"],))
            if b["kind"] == "receive" and (b["note"] or "").startswith("order:"):
                oid = b["note"][6:]
                con.execute("UPDATE order_lines SET received=0 WHERE order_id=?", (oid,))
                con.execute("UPDATE orders SET status='open', received_ts=NULL WHERE id=?", (oid,))
            con.execute("UPDATE batches SET undone=1 WHERE id=?", (b["id"],))
        self.load()
        self.app.refresh()


# --------------------------------------------------------------------------- daily sales (v2)
SALE_CATS = (("ok", "کم می‌شود"), ("return", "برگشت (اضافه می‌شود)"), ("dup", "تکراری"), ("unknown", "شناخته نشد"),
             ("novol", "حجم نامشخص"), ("tester", "تستر"), ("notsale", "فروش نیست"), ("zero", "تعداد صفر"),
             ("ignored", "نادیده (همیشه)"), ("off", "دستی کنار گذاشته شد"))
SALE_CAT = dict(SALE_CATS)
PROBLEM_CATS = ("dup", "unknown", "novol", "zero")


def _json_setting(db, key, default):
    try:
        v = json.loads(db.settings.get(key) or "")
        return v if isinstance(v, type(default)) else default
    except (ValueError, TypeError):
        return default


def existing_sale_keys(db):
    return {r["sale_key"] for r in db.q("SELECT m.sale_key FROM movements m JOIN batches b ON b.id=m.batch "
                                         "WHERE b.undone=0 AND COALESCE(m.undone,0)=0 AND m.sale_key IS NOT NULL")}


def vol_text(volume, body):
    if not volume:
        return ""
    return ("بادی %s" % int(volume)) if body or volume in (80, 150) else ("%s میل" % int(volume))


def vol_store(volume, body):
    return ("Body %s" % int(volume)) if body or volume in (80, 150) else "%sml" % int(volume)


class SalesImportWindow(Page):
    def __init__(self, app, paths, inbox=False):
        super().__init__(app)
        self.app, self.db, self.inbox = app, app.db, inbox
        self.title("ثبت فروش روزانه")
        self.configure(bg=P["app"])
        self.transient(app)
        self.files, problems = [], []
        self.code_map = _json_setting(self.db, "code_map", {})
        self.name_map = _json_setting(self.db, "name_map", {})
        self.ignore_codes = set(_json_setting(self.db, "ignore_codes", []))
        self.existing = existing_sale_keys(self.db)
        self.perf = {r["code"]: r for r in app.rows}
        for p in paths:
            try:
                kind = "sale_site" if p.lower().endswith(".pdf") else "sale_shop"
                if kind == "sale_site":
                    rows, n = parse_site_sales(p)
                else:
                    rows, n = parse_shop_sales(p), None
            except Exception as e:
                problems.append("%s: %s" % (os.path.basename(p), e))
                continue
            h = file_hash(p)
            warn = []
            prev = self.db.one("SELECT ts FROM batches WHERE file_hash=? AND undone=0", (h,))
            if prev:
                warn.append("⚠ همین فایل در %s ثبت شده است" % jdate(prev["ts"], True))
            if kind == "sale_site" and n is not None and n != len(rows):
                warn.append("⚠ در PDF %d بارکد دیده شد ولی %d ردیف خوانده شد — فایل را چک کنید" % (n, len(rows)))
            if kind == "sale_site" and not rows:
                warn.append("⚠ هیچ ردیفی خوانده نشد (شاید PDF متن ندارد و عکس است)")
            sig = content_sig(rows) if rows else None
            similar = None
            if sig and kind == "sale_site":
                since = (datetime.datetime.now() - datetime.timedelta(days=10)).strftime("%Y-%m-%d %H:%M:%S")
                similar = self.db.one("SELECT ts, file_name FROM batches WHERE content_sig=? AND undone=0 AND ts>=?",
                                      (sig, since))
                if similar and not prev:
                    warn.append("⚠ محتوای این فایل دقیقاً مثل «%s» است که %s ثبت شده — احتمالاً تکراری است"
                                % (similar["file_name"], jdate(similar["ts"], True)))
            f = dict(path=p, kind=kind, hash=h, rows=rows, dup=bool(prev or similar), warn=warn, sig=sig)
            for r in rows:
                r["file"] = f
                r["manual_off"] = False
                r["orig_code"] = r["code"]
            self.files.append(f)
        self.problems = problems
        self.build()
        self.classify()
        self.auto_view()
        fit_geometry(self, 1180, 720, 40, 10)
        self.grab_set()

    def auto_view(self):
        """nothing to check -> say so in big letters; otherwise start with only the rows that need a look"""
        rows = list(self.all_rows())
        need = [r for _, r in rows if r["cat"] in PROBLEM_CATS or r["warn"] or r.get("can_ready")]
        fw = [w for f in self.files for w in f["warn"]] + self.problems
        if not rows:
            return
        if not need and not fw:
            n = sum(1 for _, r in rows if r["include"])
            tk.Label(self.summary.master, text="✓ همه‌ی %d ردیف شناخته شد و مشکلی نیست — فقط «ثبت و کم کردن از موجودی» را بزنید." % n,
                     bg="#E3F1E6", fg="#2E7D46", font=self.app.F["head"], padx=12, pady=8).pack(fill="x", pady=(6, 0),
                                                                                         before=self.summary)
        elif need:
            self.view.set("فقط هشدارها")
            self.fill()

    # ------------------------------------------------------------ rows
    def all_rows(self):
        for f in self.files:
            for r in f["rows"]:
                yield f, r

    def default_ts(self):
        return parse_jdate(self.date.get()) or now_iso()

    def classify(self):
        seen = set()
        for f, r in self.all_rows():
            raw = r["raw"]
            r["code"] = r.get("code_override") or self.code_map.get(raw, self.code_map.get(r["orig_code"], r["orig_code"]))
            pr = self.perf.get(r["code"])
            r["warn"] = []
            if not pr and r["sign"] != 0 and not r.get("code_override"):
                nk = name_key(r.get("name"))
                c2 = self.name_map.get(nk) if nk else None
                if c2 and c2 in self.perf:
                    r["code"], pr = c2, self.perf[c2]
                else:
                    pm = match_by_name(r.get("name"), self.perf.values())
                    if pm:
                        r["code"], pr = pm["code"], pm
                        r["warn"].append("با اسم کالا به «%s» (کد %s) وصل شد — اگر اشتباه است دوبار کلیک کنید"
                                         % (pm["name"], pm["code"]))
            r["perfume"] = pr
            r.pop("grams", None)
            cat = "ok"
            if raw in self.ignore_codes or r["code"] in self.ignore_codes:
                cat = "ignored"
            elif r["sign"] == 0:
                cat = "notsale"
            elif not r["qty"] or r["qty"] <= 0:
                cat = "zero"
            elif not pr:
                cat = "unknown"
            elif not r["volume"]:
                cat = "novol"
            elif r["volume"] < 10 and not r["body"]:
                cat = "tester"
            elif f["dup"] or (r["key"] and r["key"] in self.existing):
                cat = "dup"
            elif r["key"] and r["key"] in seen:
                cat = "dup"
            elif r["sign"] < 0:
                cat = "return"
            if r["key"]:
                seen.add(r["key"])
            if r.get("force") and cat in ("dup", "ok", "return"):
                cat = "return" if r["sign"] < 0 else "ok"
            if r["manual_off"] and cat in ("ok", "return"):
                cat = "off"
            r["cat"] = cat
            r["include"] = cat in ("ok", "return")
            r["rkey"] = size_key(r["volume"], r["body"]) if pr and r["volume"] else None
            r["can_ready"] = bool(r["include"] and r["sign"] > 0 and r["rkey"] and pr and
                                  (pr.get("r_" + r["rkey"]) or 0) > 0)
            if not r["can_ready"]:
                r["use_ready"] = False
            if pr and r["volume"]:
                r["grams"] = self.db.usage(pr, r["volume"], r["body"]) * r["qty"] * (r["sign"] or 1)
                if r["name_vol"] and r["name_vol"] != r["volume"] and not r["body"]:
                    r["warn"].append("حجم در کد %s است ولی در اسم کالا %s" % (r["volume"], r["name_vol"]))
                if not pr["active"]:
                    r["warn"].append("عطر غیرفعال است")
                if not size_key(r["volume"], r["body"]) and cat in ("ok", "return"):
                    r["warn"].append("سایز غیرمعمول؛ مواد اولیه کم نمی‌شود")
            if r["date"]:
                try:
                    d = datetime.datetime.strptime(r["date"][:10], "%Y-%m-%d").date()
                    age = (datetime.date.today() - d).days
                    if age > 31:
                        r["warn"].append("تاریخ قدیمی (%d روز پیش)" % age)
                    elif age < 0:
                        r["warn"].append("تاریخ آینده!")
                except ValueError:
                    pass
            if cat == "dup":
                r["status"] = "قبلاً ثبت شده" if (r["key"] in self.existing or f["dup"]) else "تکراری در همین فایل‌ها"
            elif cat == "notsale":
                r["status"] = "نوع «%s» — حساب نمی‌شود" % r["kind_text"]
            elif cat == "unknown":
                r["status"] = "کد «%s» شناخته نشد — دوبار کلیک: وصل کردن به عطر" % r["raw"]
            elif cat == "novol":
                r["status"] = "حجم مشخص نیست — دوبار کلیک: تعیین حجم"
            else:
                r["status"] = SALE_CAT[cat]
        # ready bottles: never use more than there are
        left = {}
        for f, r in self.all_rows():
            if r.get("use_ready"):
                k = (r["code"], r["rkey"])
                have = left.get(k, r["perfume"].get("r_" + r["rkey"]) or 0)
                if have >= r["qty"]:
                    left[k] = have - r["qty"]
                else:
                    r["use_ready"] = False
                    r["warn"].append("به اندازه‌ی کافی شیشه‌ی آماده نیست")
            if r.get("use_ready"):
                r["grams"] = 0.0
        self.fill()

    def toggle_ready(self, r, on=None):
        if not r.get("can_ready"):
            return
        r["use_ready"] = (not r.get("use_ready")) if on is None else on
        self.classify()

    def all_ready(self, on):
        for f, r in self.all_rows():
            if r.get("can_ready"):
                r["use_ready"] = on
        self.classify()

    def on_click(self, e):
        if self.tv.identify_region(e.x, e.y) != "cell":
            return
        cid = self.tv.identify_column(e.x)
        try:
            name = self.tv["displaycolumns"][int(cid[1:]) - 1] if self.tv["displaycolumns"] not in ("#all", ("#all",)) \
                else self.tv["columns"][int(cid[1:]) - 1]
        except (ValueError, IndexError):
            return
        iid = self.tv.identify_row(e.y)
        if name == "rd" and iid:
            self.toggle_ready(self.row_at(iid)[1])
            return "break"

    # ------------------------------------------------------------ UI
    def build(self):
        m = ttk.Frame(self, padding=12, style="App.TFrame")
        m.pack(fill="both", expand=True)
        info = []
        for f in self.files:
            info.append("%s — %s — %d ردیف" % (os.path.basename(f["path"]), KIND_NAMES[f["kind"]], len(f["rows"])))
        ttk.Label(m, text="\n".join(info) or "فایلی خوانده نشد", style="App.TLabel", justify="right").pack(anchor="e")
        warns = [w for f in self.files for w in f["warn"]] + ["خطا: " + x for x in self.problems]
        if warns:
            tk.Label(m, text="\n".join(warns), bg=P["err_bg"], fg=P["err"], font=self.app.F["base"], justify="right",
                     padx=10, pady=6).pack(fill="x", pady=(6, 0))
        top = ttk.Frame(m, style="App.TFrame")
        top.pack(fill="x", pady=(8, 0))
        ttk.Label(top, text="تاریخ فروش برای ردیف‌های بدون تاریخ (PDF سایت):", style="App.TLabel").pack(side="right")
        self.date = tk.StringVar(value=today_j())
        de = ttk.Entry(top, textvariable=self.date, width=11, justify="center")
        de.pack(side="right", padx=6)
        de.bind("<FocusOut>", lambda e: self.fill())
        ttk.Label(top, text="نمایش:", style="App.TLabel").pack(side="left")
        self.view = tk.StringVar(value="همه")
        cb = ttk.Combobox(top, textvariable=self.view, state="readonly", width=16, justify="right",
                          values=["همه", "فقط کم‌شونده‌ها", "فقط مشکل‌دارها", "فقط هشدارها"])
        cb.pack(side="left", padx=6)
        cb.bind("<<ComboboxSelected>>", lambda e: self.fill())
        self.summary = tk.Frame(m, bg=P["app"])
        self.summary.pack(fill="x", pady=(8, 0))
        self.ready_bar = tk.Frame(m, bg=P["amb_bg"])
        self.ready_lbl = tk.Label(self.ready_bar, text="", bg=P["amb_bg"], fg=P["amb"], font=self.app.F["base"],
                                  justify="right", padx=10, pady=5, wraplength=820)
        self.ready_lbl.pack(side="right")
        ttk.Button(self.ready_bar, text="هیچ‌کدام از آماده", style="Small.TButton",
                   command=lambda: self.all_ready(False)).pack(side="left", padx=4, pady=4)
        ttk.Button(self.ready_bar, text="همه از آماده‌ها", style="Small.TButton",
                   command=lambda: self.all_ready(True)).pack(side="left", padx=4, pady=4)
        cols = (("warn", "هشدار", 190), ("status", "وضعیت", 210), ("after", "ادج‌شده بعد", 85), ("grams", "کسر (گرم)", 75),
                ("rd", "آماده؟", 105), ("date", "تاریخ", 85), ("qty", "تعداد", 50), ("vol", "حجم", 70),
                ("name", "کالا", 230), ("code", "کد", 60), ("inc", "✓", 34))
        self.tv = _card_tree(m, cols, None, height=8, anchors={"name": "e", "status": "e", "warn": "e"}, stretch=("name",))
        self.tv.tag_configure("rdy", background="#EAF2FB")
        self.tv.bind("<Button-1>", self.on_click, add="+")
        self.tv.tag_configure("off", foreground="#A89E94")
        self.tv.tag_configure("bad", background=P["err_bg"])
        self.tv.tag_configure("warn", background=P["amb_bg"])
        self.tv.tag_configure("neg", foreground=P["err"])
        self.tv.bind("<Double-1>", self.on_double)
        self.tv.bind("<Button-3>", self.on_menu)
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(8, 0))
        ttk.Button(bar, text="ثبت و کم کردن از موجودی", style="Accent.TButton", command=self.apply).pack(side="left")
        ttk.Button(bar, text="انصراف", command=self.destroy).pack(side="left", padx=8)
        if self.inbox:
            ttk.Button(bar, text="این فایل‌ها ثبت نشوند", command=self.ignore_files).pack(side="left")
        ttk.Button(bar, text="لیست مشکل‌دارها (اکسل)", command=self.export_problems).pack(side="right")
        self.mat_lbl = ttk.Label(m, text="", style="App.TLabel", foreground=P["copper"])
        self.mat_lbl.pack(anchor="e", pady=(4, 0))
        ttk.Label(m, text="دوبار کلیک: ردیف شناخته‌نشده را به عطر وصل کنید / حجم را تعیین کنید / حساب شود یا نشود.   "
                          "راست‌کلیک: گزینه‌های بیشتر (مثلاً «همیشه نادیده بگیر» برای کیف و جعبه‌ی هدیه).",
                  style="App.TLabel", foreground=P["muted"]).pack(anchor="e", pady=(2, 0))

    def visible(self, r):
        v = self.view.get()
        if v == "فقط کم‌شونده‌ها":
            return r["include"]
        if v == "فقط مشکل‌دارها":
            return r["cat"] in PROBLEM_CATS
        if v == "فقط هشدارها":
            return bool(r["warn"]) or r["cat"] in PROBLEM_CATS or bool(r.get("can_ready"))
        return True

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        after, counts = {}, {}
        n, g = 0, 0.0
        dts = []
        for i, (f, r) in enumerate(self.all_rows()):
            counts[r["cat"]] = counts.get(r["cat"], 0) + 1
            pr = r["perfume"]
            aft = ""
            if r["include"]:
                cur = after.get(r["code"], pr["edged"] or 0) - r["grams"]
                after[r["code"]] = cur
                aft = fmt_g(cur)
                n += 1
                g += r["grams"]
                dts.append((r["date"] or self.default_ts())[:10])
            if not self.visible(r):
                continue
            tags = []
            if not r["include"]:
                tags.append("bad" if r["cat"] in PROBLEM_CATS else "off")
            elif r["warn"]:
                tags.append("warn")
            if aft and float(aft.replace(",", "")) < 0:
                tags.append("neg")
            if r.get("can_ready") and not tags:
                tags.append("rdy")
            rd = ""
            if r.get("use_ready"):
                rd = "✓ از آماده"
            elif r.get("can_ready"):
                rd = "☐ آماده: %s" % fmt_g(pr.get("r_" + r["rkey"]) or 0)
            name = ("%s %s" % (pr["brand"] or "", pr["name"] or "")).strip() if pr else r["name"]
            if pr and r["raw"] != r["code"] and "-" not in r["raw"]:
                name += "  (از «%s»)" % r["raw"]
            self.tv.insert("", "end", iid=str(i), tags=tuple(tags), values=(
                "، ".join(r["warn"]), r["status"], aft,
                ("آماده ×%s" % fmt_g(r["qty"])) if r.get("use_ready") else (fmt_g(r.get("grams")) if r["include"] else ""), rd,
                jdate(r["date"]) if r["date"] else "(%s)" % self.date.get(), fmt_g(r["qty"]) if r["qty"] else "0",
                vol_text(r["volume"], r["body"]), name[:70], r["code"], "✓" if r["include"] else ""))
        for w in self.summary.winfo_children():
            w.destroy()
        nr = sum(1 for _, r in self.all_rows() if r.get("use_ready"))
        tk.Label(self.summary, text="%d ردیف کم می‌شود (%s گرم%s)" % (n, fmt_g(g), "، %d ردیف از آماده‌ها" % nr if nr else ""),
                 bg=P["ok_bg"], fg=P["ok"], font=self.app.F["base"], padx=8, pady=3).pack(side="right", padx=(0, 6))
        nc = sum(1 for _, r in self.all_rows() if r.get("can_ready"))
        if nc:
            self.ready_lbl.configure(text="%d ردیف از عطرهایی است که شیشه‌ی آماده‌ی همان حجم را دارند (آبی). اگر از آماده فروخته "
                                          "شده، روی ستون «آماده؟» همان ردیف کلیک کنید تا از آماده‌ها کم شود؛ وگرنه از "
                                          "عطر ادج‌شده کم می‌شود." % nc)
            if not self.ready_bar.winfo_manager():
                self.ready_bar.pack(fill="x", pady=(6, 0), before=self.summary)
        elif self.ready_bar.winfo_manager():
            self.ready_bar.pack_forget()
        for cat, lbl in SALE_CATS:
            if cat in ("ok",) or not counts.get(cat):
                continue
            bad = cat in PROBLEM_CATS
            tk.Label(self.summary, text="%s: %d" % (lbl, counts[cat]), bg=P["err_bg"] if bad else P["cream2"],
                     fg=P["err"] if bad else P["brown"], font=self.app.F["base"], padx=8, pady=3).pack(side="right", padx=(0, 6))
        nw = sum(1 for _, r in self.all_rows() if r["warn"])
        if nw:
            tk.Label(self.summary, text="هشدار: %d" % nw, bg=P["amb_bg"], fg=P["amb"], font=self.app.F["base"],
                     padx=8, pady=3).pack(side="right", padx=(0, 6))
        if dts:
            a, b = min(dts), max(dts)
            tk.Label(self.summary, text="تاریخ فروش: %s" % (jdate(a) if a == b else "%s تا %s" % (jdate(a), jdate(b))),
                     bg=P["app"], fg=P["muted"], font=self.app.F["small"]).pack(side="left")
        use = self.material_use()
        names = {mm["id"]: (mm["name"], mm["unit"] or "") for mm in material_rows(self.db)}
        self.mat_lbl.configure(text=("مواد اولیه که کم می‌شود: " + "، ".join(
            "%s %s %s" % (names[k][0], fmt_g(-v), names[k][1]) for k, v in use.items() if v and k in names)) if use else "")

    def row_at(self, iid):
        return list(self.all_rows())[int(iid)]

    def on_double(self, e):
        iid = self.tv.identify_row(e.y)
        if not iid:
            return
        f, r = self.row_at(iid)
        if r["cat"] in ("unknown", "novol"):
            return RowFixDialog(self, r)
        if r["cat"] in ("ok", "return", "off"):
            r["manual_off"] = not r["manual_off"]
        elif r["cat"] == "dup":
            if messagebox.askyesno(self.title(), "این ردیف تکراری تشخیص داده شده. مطمئنید باز هم کم شود؟", parent=self):
                r["force"] = True
        self.classify()

    def on_menu(self, e):
        iid = self.tv.identify_row(e.y)
        if not iid:
            return
        self.tv.selection_set(iid)
        f, r = self.row_at(iid)
        mn = tk.Menu(self, tearoff=0, font=self.app.F["base"])
        mn.add_command(label="وصل کردن به عطر / تعیین حجم…", command=lambda: RowFixDialog(self, r))
        if r["cat"] == "unknown" and self.app.can("new_perfume"):
            mn.add_command(label="تعریف عطر جدید با کد «%s»…" % r["orig_code"], command=lambda: self.define_new(r))
        mn.add_command(label="همیشه نادیده بگیر (کد «%s»)" % r["raw"], command=lambda: self.ignore_code(r))
        if r["cat"] in ("ok", "return", "off"):
            mn.add_command(label="حساب شود / نشود", command=lambda: (r.__setitem__("manual_off", not r["manual_off"]), self.classify()))
        try:
            mn.tk_popup(e.x_root, e.y_root)
        finally:
            mn.grab_release()

    def define_new(self, r):
        def done(code):
            self.perf = {x["code"]: x for x in self.app.rows}
            self.classify()
        NewPerfumeDialog(self.app, code=clean_code(r["orig_code"]), on_done=done)

    def ignore_code(self, r):
        if not messagebox.askyesno(self.title(), "کد «%s» (%s) از این به بعد همیشه نادیده گرفته شود؟\n"
                                                 "(برای کالاهایی که عطر نیستند، مثل کیف یا جعبه‌ی هدیه)" % (r["raw"], r["name"][:40]),
                                   parent=self):
            return
        self.ignore_codes.add(r["raw"])
        self.db.save_settings({"ignore_codes": json.dumps(sorted(self.ignore_codes), ensure_ascii=False)})
        self.classify()

    def learn_map(self, raw, code, name=None):
        if raw and re.fullmatch(r"[0-9A-Za-z\-_/ ]+", raw.translate(_DIGITS)):
            self.code_map[raw] = code
        nk = name_key(name)
        if nk:
            self.name_map[nk] = code
        self.db.save_settings({"code_map": json.dumps(self.code_map, ensure_ascii=False),
                               "name_map": json.dumps(self.name_map, ensure_ascii=False)})

    def material_use(self, rows=None):
        mats = [mm for mm in material_rows(self.db) if mm["active"]]
        out = {}
        for f, r in (rows if rows is not None else [(f, r) for f, r in self.all_rows() if r["include"]]):
            k = size_key(r["volume"], r["body"])
            if not k or r.get("use_ready"):
                continue        # a ready bottle already used its valve/box/bottle when it was packed
            for mm in mats:
                u = mm["use_" + k]
                if u:
                    out[mm["id"]] = out.get(mm["id"], 0.0) - u * r["qty"] * (r["sign"] or 1)
        return out

    def ignore_files(self):
        ign = set(_json_setting(self.db, "inbox_ignored", []))
        ign |= {f["hash"] for f in self.files}
        self.db.save_settings({"inbox_ignored": json.dumps(sorted(ign))})
        self.destroy()
        self.app.refresh()

    def export_problems(self):
        rows = [r for _, r in self.all_rows() if not r["include"] or r["warn"]]
        if not rows:
            return messagebox.showinfo(self.title(), "ردیف مشکل‌دار یا هشداری نیست.", parent=self)
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="ردیف‌های-مشکل‌دار-%s.xlsx" % today_j().replace("/", "-"),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["فایل", "ردیف فایل", "کد", "کالا", "حجم", "تعداد", "فاکتور", "مشتری", "وضعیت", "هشدار"])
        for r in rows:
            ws.append([os.path.basename(r["file"]["path"]), r["line"], r["raw"], r["name"], r["volume"], r["qty"], r["ref"],
                       r["customer"], r["status"], "، ".join(r["warn"])])
        _xl_style(ws, 1, 10, [22, 9, 10, 46, 7, 7, 10, 18, 34, 34])
        wb.save(p)
        L.open_path(p)

    def apply(self):
        rows = [(f, r) for f, r in self.all_rows() if r["include"]]
        if not rows:
            return messagebox.showinfo(self.title(), "ردیفی برای ثبت نیست.", parent=self)
        bad = sum(1 for _, r in self.all_rows() if r["cat"] in ("unknown", "novol"))
        if bad and not messagebox.askyesno(self.title(), "%d ردیف شناخته نشده و کم نمی‌شود (در تاریخچه می‌ماند).\nادامه بدهیم؟" % bad,
                                           parent=self):
            return
        dflt = self.default_ts()
        batches = []
        kept = {f["path"]: stash_file(self.db, f["path"]) for f in self.files}
        with self.db.tx("ثبت فروش: %s — %d ردیف، %s گرم" % (
                "، ".join(os.path.basename(f["path"]) for f in self.files), len(rows),
                fmt_g(sum(r["grams"] for _, r in rows)))) as con:
            for f in self.files:
                fr = [r for r in f["rows"] if r["include"]]
                if not fr and not f["rows"]:
                    continue
                dts = [(r["date"] or dflt)[:10] for r in fr] or [dflt[:10]]
                b = self.app.new_batch(con, f["kind"], len(fr), os.path.basename(f["path"]), f["hash"])
                con.execute("UPDATE batches SET content_sig=?, sale_from=?, sale_to=? WHERE id=?",
                            (f["sig"], min(dts), max(dts), b))
                batches.append(b)
                record_file(con, kept[f["path"]], f["kind"], len(fr), [b], self.db.user)
                channel = "site" if f["kind"] == "sale_site" else "shop"
                for r in fr:
                    kind = "return" if r["sign"] < 0 else f["kind"]
                    note = ("فاکتور %s — %s" % (r["ref"], r["customer"])).strip(" —") if r["ref"] or r["customer"] else \
                        os.path.basename(f["path"])
                    rdy = r.get("use_ready")
                    self.app.move(con, b, kind, r["code"], edged=0.0 if rdy else -r["grams"], qty=r["qty"],
                                  volume=vol_store(r["volume"], r["body"]), ref=r["ref"],
                                  note=note + (" — از آماده‌ها" if rdy else ""), ts=r["date"] or dflt, sale_key=r["key"],
                                  channel=channel, ready=-r["qty"] if rdy else 0.0, rsize=r["rkey"] if rdy else None)
                for mid, q in self.material_use([(f, r) for r in fr]).items():
                    if q:
                        mat_move(con, b, mid, q, "فروش %s" % os.path.basename(f["path"]))
                for r in f["rows"]:
                    if not r["include"]:
                        con.execute("INSERT INTO skipped_rows(batch, file, line, code, volume, qty, reason, name) "
                                    "VALUES(?,?,?,?,?,?,?,?)", (b, os.path.basename(f["path"]), r["line"], r["raw"],
                                                               vol_text(r["volume"], r["body"]), r["qty"], r["status"], r["name"][:120]))
        self.destroy()
        self.app.refresh()
        SaleSummaryWindow(self.app, batches)


class RowFixDialog(Dialog):
    """connect an unrecognised sales row to a perfume and/or give it a size"""

    def __init__(self, win, r):
        super().__init__(win.app, "اصلاح ردیف فروش")
        self.win, self.rw = win, r
        ttk.Label(self.body, text="کالا در فایل: %s\nکد در فایل: %s" % (r["name"][:80], r["raw"]), justify="right").grid(
            row=self.r, column=0, columnspan=2, sticky="e", pady=(0, 8))
        self.r += 1
        rows = sorted(win.app.rows, key=lambda x: code_key(x["code"]))
        self.labels = [item_label(x) for x in rows]
        self.by_label = LabelMap((item_label(x), x["code"]) for x in rows)
        self.item = tk.StringVar(value=item_label(r["perfume"]) if r["perfume"] else "")
        self.cb = ttk.Combobox(self.body, textvariable=self.item, values=self.labels[:300], width=46, justify="right")
        Suggest(self.cb, self.item, lambda: self.labels, width=480)
        self.row("عطر (کد یا اسم را تایپ کنید):", self.cb)
        self.vol = tk.StringVar(value=vol_text(r["volume"], r["body"]))
        self.row("حجم:", ttk.Combobox(self.body, textvariable=self.vol, width=14, justify="right",
                                       values=["۱۰ میل", "۳۰ میل", "۵۰ میل", "۱۰۰ میل", "بادی 80", "بادی 150"]))
        self.learn = tk.BooleanVar(value=True)
        ttk.Checkbutton(self.body, text="یاد بگیر: این کالا از این به بعد همیشه همین عطر باشد",
                        variable=self.learn).grid(row=self.r, column=0, columnspan=2, sticky="e")
        self.r += 1
        bb = self.buttons("اعمال", self.ok)
        ttk.Button(bb, text="همیشه نادیده بگیر", command=self.ignore).pack(side="left")
        self.place()
        self.cb.focus_set()

    def filt(self, e):
        if e.keysym in ("Up", "Down", "Return", "Escape"):
            return
        t = L.norm_search(self.item.get())
        self.cb.configure(values=Suggest.rank(self.labels, self.item.get(), 300) if t else self.labels[:300])

    def ok(self):
        code = self.by_label.get(self.item.get())
        if not code:
            return self.err("عطر را از لیست انتخاب کنید.")
        v = self.vol.get().translate(_DIGITS)
        m = re.search(r"(\d+)", v)
        if not m:
            return self.err("حجم را انتخاب کنید.")
        r = self.rw
        if code != r["orig_code"]:
            if self.learn.get():
                self.win.learn_map(r["raw"], code, r.get("name"))
                r.pop("code_override", None)
            else:
                r["code_override"] = code
        r["volume"] = int(m.group(1))
        r["body"] = "بادی" in v
        self.destroy()
        self.win.classify()

    def ignore(self):
        self.destroy()
        self.win.ignore_code(self.rw)


class SaleSummaryWindow(tk.Toplevel):
    """after a sales import / manual sale: exactly what was deducted and what was skipped (for double-checking)"""

    def __init__(self, app, batch_ids, title="خلاصه‌ی ثبت فروش"):
        super().__init__(app)
        self.app, self.db, self.batches = app, app.db, batch_ids
        self.title(title)
        self.configure(bg=P["app"])
        self.transient(app)
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        ph = ",".join("?" * len(batch_ids)) or "''"
        names = {r["code"]: ("%s %s" % (r["brand"] or "", r["name"] or "")).strip() for r in app.rows}
        self.mv = self.db.q("SELECT * FROM movements WHERE batch IN (%s) ORDER BY code" % ph, tuple(batch_ids))
        self.sk = self.db.q("SELECT * FROM skipped_rows WHERE batch IN (%s) ORDER BY id" % ph, tuple(batch_ids))
        grams = sum(-(x["edged"] or 0) for x in self.mv)
        bottles = sum((x["qty"] or 0) * (-1 if x["kind"] == "return" else 1) for x in self.mv)
        tk.Label(m, text="✓ %d ردیف ثبت شد   ·   %s شیشه   ·   %s گرم از ادج‌شده کم شد   ·   %d ردیف ثبت نشد" % (
            len(self.mv), fmt_g(bottles), fmt_g(grams), len(self.sk)), bg=P["ok_bg"], fg=P["ok"], font=self.app.F["head"],
            padx=10, pady=6).pack(fill="x")
        nb = ttk.Notebook(m)
        nb.pack(fill="both", expand=True, pady=(10, 0))
        t1 = ttk.Frame(nb, padding=6)
        nb.add(t1, text="کم شد (%d)" % len(self.mv))
        tv = _card_tree(t1, (("note", "فاکتور / توضیح", 200), ("edged", "گرم", 70), ("qty", "تعداد", 55), ("vol", "حجم", 70),
                             ("date", "تاریخ فروش", 90), ("name", "عطر", 260), ("code", "کد", 60)), None,
                        anchors={"name": "e", "note": "e"}, stretch=("name",))
        for x in self.mv:
            v = str(x["volume"] or "")
            mm = re.search(r"(\d+)", v)
            tv.insert("", "end", values=(x["note"] or "", fmt_g(-(x["edged"] or 0)),
                                         ("%s%s" % ("-" if x["kind"] == "return" else "", fmt_g(x["qty"]))),
                                         vol_text(int(mm.group(1)) if mm else None, "Body" in v), jdate(x["ts"]),
                                         names.get(x["code"], ""), x["code"]))
        t2 = ttk.Frame(nb, padding=6)
        nb.add(t2, text="ثبت نشد (%d)" % len(self.sk))
        tv2 = _card_tree(t2, (("reason", "دلیل", 300), ("qty", "تعداد", 55), ("vol", "حجم", 70), ("name", "کالا", 300),
                              ("code", "کد", 70), ("line", "ردیف فایل", 70)), None, anchors={"name": "e", "reason": "e"},
                         stretch=("name",))
        for x in self.sk:
            tv2.insert("", "end", values=(x["reason"] or "", fmt_g(x["qty"]) if x["qty"] else "", x["volume"] or "",
                                          (x["name"] or "")[:80], x["code"] or "", x["line"] or ""))
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(10, 0))
        ttk.Button(bar, text="بستن", command=self.destroy).pack(side="left")
        ttk.Button(bar, text="اکسل / چاپ برای تطبیق", command=self.export).pack(side="left", padx=8)
        edge = edge_candidates(app)
        if edge:
            ttk.Button(bar, text="پیشنهاد ادج (%d عطر)" % len(edge), style="Accent.TButton",
                       command=lambda: (self.destroy(), EdgePlanWindow(app))).pack(side="right")
        neg = [r for r in app.rows if r["active"] and (r["edged"] or 0) < 0]
        if neg:
            ttk.Label(bar, text="⚠ ادج‌شده‌ی %d عطر منفی است" % len(neg), style="App.TLabel",
                      foreground=P["err"]).pack(side="right", padx=10)
        fit_geometry(self, 1000, 620, 80, 40)

    def export(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="ثبت-فروش-%s.xlsx" % today_j().replace("/", "-"), filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        names = {r["code"]: ("%s %s" % (r["brand"] or "", r["name"] or "")).strip() for r in self.app.rows}
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "کم شد"
        ws.append(["✓", "تاریخ فروش", "کد", "عطر", "حجم", "تعداد", "گرم", "فاکتور / توضیح"])
        for x in self.mv:
            ws.append(["☐", jdate(x["ts"]), x["code"], names.get(x["code"], ""), x["volume"],
                       (-1 if x["kind"] == "return" else 1) * (x["qty"] or 0), round(-(x["edged"] or 0), 1), x["note"]])
        _xl_style(ws, 1, 8, [4, 12, 8, 36, 10, 7, 8, 30])
        ws.print_options.gridLines = True
        ws2 = wb.create_sheet("ثبت نشد")
        ws2.append(["فایل", "ردیف فایل", "کد", "کالا", "حجم", "تعداد", "دلیل"])
        for x in self.sk:
            ws2.append([x["file"], x["line"], x["code"], x["name"], x["volume"], x["qty"], x["reason"]])
        _xl_style(ws2, 1, 7, [22, 9, 10, 46, 9, 7, 40])
        wb.save(p)
        L.open_path(p)


# --------------------------------------------------------------------------- manual sale (gift, exhibition, colleague …)
class CodeMapWindow(tk.Toplevel):
    """codes the sales import learned (file code -> perfume) and codes it always ignores"""

    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("کدهای یادگرفته‌شده در ثبت فروش")
        self.configure(bg=P["app"])
        self.transient(app)
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        self.tv = _card_tree(m, (("to", "وصل به عطر", 300), ("kind", "نوع", 120), ("raw", "کد در فایل فروش", 140)), None,
                             anchors={"to": "e"}, stretch=("to",))
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(8, 0))
        ttk.Button(bar, text="حذف انتخاب‌شده", command=self.remove).pack(side="right")
        ttk.Button(bar, text="بستن", command=self.destroy).pack(side="left")
        self.fill()
        fit_geometry(self, 640, 420, 200, 100)

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        names = {r["code"]: item_label(r) for r in self.app.rows}
        for raw, code in sorted(_json_setting(self.db, "code_map", {}).items()):
            self.tv.insert("", "end", iid="m|" + raw, values=(names.get(code, code), "وصل به عطر", raw))
        for raw in sorted(_json_setting(self.db, "ignore_codes", [])):
            self.tv.insert("", "end", iid="i|" + raw, values=("—", "همیشه نادیده", raw))

    def remove(self):
        cm, ig = _json_setting(self.db, "code_map", {}), set(_json_setting(self.db, "ignore_codes", []))
        for iid in self.tv.selection():
            t, raw = iid.split("|", 1)
            if t == "m":
                cm.pop(raw, None)
            else:
                ig.discard(raw)
        self.db.save_settings({"code_map": json.dumps(cm, ensure_ascii=False),
                               "ignore_codes": json.dumps(sorted(ig), ensure_ascii=False)})
        self.fill()


class ManualSaleWindow(Page):
    SIZES = ["۱۰ میل", "۳۰ میل", "۵۰ میل", "۱۰۰ میل", "بادی 80", "بادی 150"]

    def __init__(self, app, prefill=None):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("ثبت فروش دستی (خارج از سایت و فروش حضوری)")
        self.configure(bg=P["app"])
        self.transient(app)
        self.lines = []
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        top = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        top.pack(fill="x")
        f = ttk.Frame(top, padding=10)
        f.pack(fill="x")
        rows = sorted([r for r in app.rows], key=lambda x: code_key(x["code"]))
        self.labels = [item_label(x) for x in rows]
        self.by_label = LabelMap((item_label(x), x["code"]) for x in rows)
        ttk.Label(f, text="عطر:").grid(row=0, column=7, sticky="e")
        self.item = tk.StringVar()
        self.cb = ttk.Combobox(f, textvariable=self.item, values=self.labels[:300], width=40, justify="right")
        self.cb.grid(row=0, column=6, padx=4)
        Suggest(self.cb, self.item, lambda: self.labels, lambda lb: (self.item.set(lb), self.qe.focus_set(),
                                                                     self.qe.select_range(0, "end")), width=480)
        ttk.Label(f, text="حجم:").grid(row=0, column=5, sticky="e")
        self.size = tk.StringVar(value="۵۰ میل")
        ttk.Combobox(f, textvariable=self.size, values=self.SIZES, width=10, justify="right").grid(row=0, column=4, padx=4)
        ttk.Label(f, text="تعداد:").grid(row=0, column=3, sticky="e")
        self.qty = tk.StringVar(value="1")
        qe = self.qe = ttk.Entry(f, textvariable=self.qty, width=5, justify="center")
        qe.grid(row=0, column=2, padx=4)
        qe.bind("<Return>", lambda e: self.add())
        self.ret = tk.BooleanVar()
        ttk.Checkbutton(f, text="برگشتی", variable=self.ret).grid(row=0, column=1, padx=4)
        ttk.Button(f, text="+ افزودن", style="Accent.TButton", command=self.add).grid(row=0, column=0, rowspan=2, padx=(8, 0))
        ttk.Label(f, text="کانال / دلیل:").grid(row=1, column=7, sticky="e", pady=(6, 0))
        chans = [c.strip() for c in re.split(r"[،,]", self.db.settings.get("manual_channels") or "") if c.strip()]
        self.chan = tk.StringVar(value=chans[0] if chans else "سایر")
        ttk.Combobox(f, textvariable=self.chan, values=chans, width=18, justify="right").grid(row=1, column=6, sticky="e", padx=4, pady=(6, 0))
        ttk.Label(f, text="تاریخ:").grid(row=1, column=5, sticky="e", pady=(6, 0))
        self.date = tk.StringVar(value=today_j())
        ttk.Entry(f, textvariable=self.date, width=11, justify="center").grid(row=1, column=4, padx=4, pady=(6, 0))
        ttk.Label(f, text="توضیح:").grid(row=1, column=3, sticky="e", pady=(6, 0))
        self.note = tk.StringVar()
        ttk.Entry(f, textvariable=self.note, width=22, justify="right").grid(row=1, column=1, columnspan=2, padx=4, pady=(6, 0))
        ttk.Label(m, text="مثل فروش عادی از عطر ادج‌شده و مواد اولیه کم می‌شود (اگر شیشه‌ی آماده باشد، می‌پرسد) و در گزارش "
                          "فروش هم حساب می‌شود. کانال جدید را می‌توانید تایپ کنید.", style="App.TLabel", foreground=P["muted"]).pack(anchor="e", pady=(6, 0))
        self.tv = _card_tree(m, (("note", "توضیح", 160), ("date", "تاریخ", 90), ("chan", "کانال", 110), ("qty", "تعداد", 60),
                                 ("vol", "حجم", 80), ("name", "عطر", 300)), None, anchors={"name": "e", "note": "e"},
                             stretch=("name",))
        self.tv.bind("<Delete>", lambda e: self.remove())
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(10, 0))
        ttk.Button(bar, text="ثبت و کم کردن از موجودی", style="Accent.TButton", command=self.apply).pack(side="left")
        ttk.Button(bar, text="انصراف", command=self.destroy).pack(side="left", padx=8)
        ttk.Button(bar, text="حذف ردیف", command=self.remove).pack(side="right")
        ttk.Button(bar, text="فروش گروهی از اکسل…", command=lambda: DataCenterPage(app, "ops", op="فروش")).pack(side="right", padx=8)
        fit_geometry(self, 1000, 560, 60, 40)
        self.cb.focus_set()
        r = {x["code"]: x for x in app.rows}.get(prefill) if prefill else None
        if r and item_label(r) in self.by_label:
            self.item.set(item_label(r))
            self.qe.focus_set()

    def filt(self, e):
        if e.keysym in ("Up", "Down", "Return", "Escape"):
            return
        t = L.norm_search(self.item.get())
        self.cb.configure(values=Suggest.rank(self.labels, self.item.get(), 300) if t else self.labels[:300])

    def add(self):
        code = self.by_label.get(self.item.get())
        if not code:
            return messagebox.showwarning(self.title(), "عطر را از لیست انتخاب کنید (کد یا اسم را تایپ کنید).", parent=self)
        sz = self.size.get().translate(_DIGITS)
        mm = re.search(r"(\d+)", sz)
        q = num(self.qty.get())
        if not mm or not q or q <= 0:
            return messagebox.showwarning(self.title(), "حجم و تعداد را درست وارد کنید.", parent=self)
        d = parse_jdate(self.date.get())
        if not d:
            return messagebox.showwarning(self.title(), "تاریخ درست نیست (مثلاً %s)." % today_j(), parent=self)
        vol, body = int(mm.group(1)), "بادی" in sz
        rk = size_key(vol, body)
        use_ready = False
        if not self.ret.get() and rk:
            p = {r["code"]: r for r in self.app.rows}.get(code) or {}
            have = (p.get("r_" + rk) or 0) - sum(ln["qty"] for ln in self.lines
                                                 if ln.get("ready") and ln["code"] == code and ln.get("rkey") == rk)
            if have > 0:
                ans = messagebox.askyesnocancel(
                    self.title(), "از %s، %s شیشه‌ی آماده‌ی %s داریم.\n\nاین فروش از شیشه‌های آماده بوده؟\n\n"
                                  "بله = از آماده‌ها کم شود\nنه = از عطر ادج‌شده کم شود" % (code, fmt_g(have), SIZE_NAME[rk]),
                    parent=self)
                if ans is None:
                    return
                if ans and q > have:
                    return messagebox.showwarning(self.title(), "فقط %s شیشه‌ی آماده هست." % fmt_g(have), parent=self)
                use_ready = bool(ans)
        self.lines.append(dict(code=code, label=self.item.get(), volume=vol, body=body, qty=q, ready=use_ready, rkey=rk,
                               ret=self.ret.get(), chan=self.chan.get().strip() or "سایر", date=d, note=self.note.get().strip()))
        self.item.set("")
        self.qty.set("1")
        self.ret.set(False)
        self.fill()
        self.cb.focus_set()

    def remove(self):
        for iid in sorted(self.tv.selection(), key=int, reverse=True):
            del self.lines[int(iid)]
        self.fill()

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        for i, ln in enumerate(self.lines):
            self.tv.insert("", "end", iid=str(i), values=((("از آماده‌ها — " if ln.get("ready") else "") + ln["note"]).strip(" —"),
                                                          jdate(ln["date"]), ln["chan"],
                                                          ("-" if ln["ret"] else "") + fmt_g(ln["qty"]),
                                                          vol_text(ln["volume"], ln["body"]), ln["label"]))

    def apply(self):
        if not self.lines:
            return messagebox.showinfo(self.title(), "لیست خالی است.", parent=self)
        perf = {r["code"]: r for r in self.app.rows}
        mats = [mm for mm in material_rows(self.db) if mm["active"]]
        with self.db.tx("فروش دستی: " + "، ".join("%s %s ×%s (%s)" % (ln["code"], vol_text(ln["volume"], ln["body"]),
                                                                      fmt_g(ln["qty"]), ln["chan"]) for ln in self.lines[:12])) as con:
            b = self.app.new_batch(con, "sale_manual", len(self.lines), note="فروش دستی")
            use = {}
            for ln in self.lines:
                sign = -1 if ln["ret"] else 1
                g = self.db.usage(perf[ln["code"]], ln["volume"], ln["body"]) * ln["qty"] * sign
                rdy = ln.get("ready")
                self.app.move(con, b, "return" if ln["ret"] else "sale_manual", ln["code"], edged=0.0 if rdy else -g,
                              qty=ln["qty"], volume=vol_store(ln["volume"], ln["body"]),
                              note=("%s — %s%s" % (ln["chan"], ln["note"], " — از آماده‌ها" if rdy else "")).strip(" —"),
                              ts=ln["date"], channel="manual:" + ln["chan"], ready=-ln["qty"] if rdy else 0.0,
                              rsize=ln["rkey"] if rdy else None)
                if rdy:
                    continue
                k = size_key(ln["volume"], ln["body"])
                for mm in mats:
                    u = mm["use_" + k] if k else None
                    if u:
                        use[mm["id"]] = use.get(mm["id"], 0.0) - u * ln["qty"] * sign
            for mid, q in use.items():
                mat_move(con, b, mid, q, "فروش دستی")
        self.destroy()
        self.app.refresh()
        SaleSummaryWindow(self.app, [b], "خلاصه‌ی فروش دستی")


# --------------------------------------------------------------------------- undo a single row of a batch
def undo_movement(app, mid):
    db = app.db
    m = db.one("SELECT m.*, b.undone bu FROM movements m JOIN batches b ON b.id=m.batch WHERE m.id=?", (mid,))
    if not m or m["undone"] or m["bu"]:
        return False
    names = {r["code"]: ("%s %s" % (r["brand"] or "", r["name"] or "")).strip() for r in app.rows}
    if not messagebox.askyesno(APP_TITLE, "فقط این ردیف لغو شود؟\n\n%s — %s\n%s\nادج‌شده %s، اویل %s" % (
            m["code"], names.get(m["code"], ""), (m["note"] or ""), fmt_g(-(m["edged"] or 0)) if m["edged"] else "0",
            fmt_g(-(m["oil"] or 0)) if m["oil"] else "0")):
        return False
    with db.tx("لغو یک ردیف: %s %s (%s)" % (m["code"], m["volume"] or "", KIND_NAMES.get(m["kind"], m["kind"]))) as con:
        con.execute("UPDATE perfumes SET oil=COALESCE(oil,0)-?, edged=COALESCE(edged,0)-? WHERE code=?",
                    (m["oil"] or 0, m["edged"] or 0, m["code"]))
        undo_ready(con, m)
        con.execute("UPDATE movements SET undone=1 WHERE id=?", (mid,))
        if m["kind"] in ("sale_site", "sale_shop", "sale_manual", "return") and not m["ready"]:
            v = str(m["volume"] or "")
            mm = re.search(r"(\d+)", v)
            k = size_key(int(mm.group(1)) if mm else None, "Body" in v)
            sign = -1 if m["kind"] == "return" else 1
            for mat in material_rows(db):
                u = mat["use_" + k] if k else None
                if u:
                    mat_move(con, m["batch"], mat["id"], u * (m["qty"] or 0) * sign, "لغو ردیف %s" % m["code"])
        if m["kind"] == "edge":
            a = alcohol_material(db)
            if a:
                ratio = (m["edged"] or 0) / -(m["oil"] or 1) - 1 if m["oil"] else 0
                if ratio > 0:
                    mat_move(con, m["batch"], a["id"], -(m["oil"] or 0) * ratio, "لغو ادج %s" % m["code"])
    app.refresh()
    return True


def duplicate_sales(db):
    """sale keys that are active more than once (e.g. the same file imported on two computers at the same time)"""
    return db.q("SELECT m.sale_key, COUNT(*) n, MAX(m.id) last_id FROM movements m JOIN batches b ON b.id=m.batch "
                "WHERE b.undone=0 AND COALESCE(m.undone,0)=0 AND m.sale_key IS NOT NULL "
                "GROUP BY m.sale_key HAVING COUNT(*) > 1")


def fix_duplicates(app):
    d = duplicate_sales(app.db)
    if not d:
        return
    if not messagebox.askyesno(APP_TITLE, "%d ردیف فروش دو بار ثبت شده (معمولاً وقتی یک فایل روی دو کامپیوتر هم‌زمان ثبت شود).\n"
                                          "نسخه‌ی اضافه‌ی این ردیف‌ها لغو شود؟" % len(d)):
        return
    with app.db.tx("لغو %d ردیف فروش تکراری" % len(d)) as con:
        for x in d:
            ids = [r["id"] for r in con.execute("SELECT m.id FROM movements m JOIN batches b ON b.id=m.batch WHERE m.sale_key=? "
                                                "AND b.undone=0 AND COALESCE(m.undone,0)=0 ORDER BY m.id", (x["sale_key"],)).fetchall()]
            for mid in ids[1:]:
                m = con.execute("SELECT * FROM movements WHERE id=?", (mid,)).fetchone()
                con.execute("UPDATE perfumes SET oil=COALESCE(oil,0)-?, edged=COALESCE(edged,0)-? WHERE code=?",
                            (m["oil"] or 0, m["edged"] or 0, m["code"]))
                undo_ready(con, m)
                con.execute("UPDATE movements SET undone=1 WHERE id=?", (mid,))
                if m["ready"]:
                    continue
                v = str(m["volume"] or "")
                mm = re.search(r"(\d+)", v)
                k = size_key(int(mm.group(1)) if mm else None, "Body" in v)
                sign = -1 if m["kind"] == "return" else 1
                for mat in material_rows(app.db):
                    u = mat["use_" + k] if k else None
                    if u:
                        mat_move(con, m["batch"], mat["id"], u * (m["qty"] or 0) * sign, "لغو تکراری %s" % m["code"])
    app.refresh()


# --------------------------------------------------------------------------- stock Excel import
class StockImportWindow(tk.Toplevel):
    # in these files the name column is only there to read (brand + name); it must never rename a perfume
    NAME_READ_ONLY = ("prices", "count")

    def __init__(self, app, path, kind="stock"):
        super().__init__(app)
        self.app = app
        self.db = app.db
        self.path = path
        self.kind = kind
        self.title("ورود اکسل موجودی")
        self.configure(bg=P["app"])
        self.transient(app)
        try:
            self.items, self.warn = self.parse(path)
        except Exception as e:
            self.destroy()
            messagebox.showerror(APP_TITLE, "خواندن فایل ممکن نشد:\n%s" % e)
            return
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        new = sum(1 for it in self.items if it["new"])
        ch_stock = sum(1 for it in self.items if it["d_oil"] or it["d_edged"])
        ch_price = sum(1 for it in self.items if it["price"] is not None)
        ttk.Label(m, text="%s\n%d ردیف · %d عطر جدید · %d تغییر موجودی · %d قیمت جدید" % (
            os.path.basename(path), len(self.items), new, ch_stock, ch_price), style="App.TLabel",
                  justify="right").pack(anchor="e")
        if self.warn:
            ttk.Label(m, text="\n".join(self.warn[:8]), style="App.TLabel", foreground=P["err"], justify="right").pack(anchor="e")
        card = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        card.pack(fill="both", expand=True, pady=10)
        cols = ("other", "price", "edged", "oil", "name", "code")
        tv = ttk.Treeview(card, columns=cols, show="headings", height=8)
        for c, h, w in (("code", "کد", 70), ("name", "عطر", 220), ("oil", "اویل: قبل → بعد", 150),
                        ("edged", "ادج‌شده: قبل → بعد", 160), ("price", "قیمت جدید", 110), ("other", "سایر تغییرات", 260)):
            tv.heading(c, text=h)
            tv.column(c, width=w, anchor="e" if c in ("name", "other") else "center")
        sb = ttk.Scrollbar(card, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        tv.pack(fill="both", expand=True, padx=6, pady=6)
        tv.tag_configure("new", background=P["ok_bg"])
        for it in self.items:
            ba = lambda a, b: ("%s → %s" % (fmt_g(a), fmt_g(b))) if b is not None and abs((b or 0) - (a or 0)) > 1e-9 else ""
            tv.insert("", "end", tags=("new",) if it["new"] else (), values=(
                "، ".join(it["other"]), fmt_money(it["price"]) if it["price"] is not None else "",
                ba(it["cur_edged"], it["edged"]), ba(it["cur_oil"], it["oil"]), it["name"], it["code"]))
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x")
        ttk.Button(bar, text="ثبت در برنامه", style="Accent.TButton", command=self.apply).pack(side="left")
        ttk.Button(bar, text="انصراف", command=self.destroy).pack(side="left", padx=8)
        ttk.Label(bar, text="سبز: عطر جدید. موجودی‌های فایل جایگزین موجودی فعلی می‌شوند؛ ستون‌های خالی دست نمی‌خورند.",
                  style="App.TLabel", foreground=P["muted"]).pack(side="right")
        fit_geometry(self, 1100, 680, 50, 20)
        self.grab_set()

    def parse(self, path):
        rows = read_table(path)
        hi, h = find_header(rows, ["کد"])
        if hi is None:
            raise ValueError("ستون «کد عطر» پیدا نشد.")
        h_plain = {k: v for k, v in h.items() if "آماده" not in str(k)}
        c = lambda *n: col(h_plain, *n)
        RC = {}
        for hk, j in h.items():
            t = str(hk).translate(_DIGITS)
            if "آماده" not in t:
                continue
            m_ = re.search(r"(\d+)", t)
            if m_:
                v_ = int(m_.group(1))
                k_ = size_key(v_, "بادی" in t or "body" in t.lower())
                if k_:
                    RC[k_] = j
        C = dict(code=c("کد عطر", "کد"), name=c("اسم عطر", "نام عطر", "اسم"), brand=c("برند"), sup=c("ساپلایر", "تامین"),
                 price=c("قیمت خرید جدید", "قیمت"), oil=c("موجودی اویل", "اویل"), edged=c("موجودی ادج", "ادج"),
                 tags=c("تگ"), notes=c("توضیحات", "توضیح"), density=c("چگالی"), ratio=c("نسبت الکل"),
                 b80=c("بادی ۸۰", "بادی 80"), b150=c("بادی ۱۵۰", "بادی 150"), target=c("هدف"))
        cur = {r["code"]: r for r in self.db.q("SELECT * FROM perfumes")}
        last_price = {}
        for p in self.db.q("SELECT code, price FROM prices ORDER BY date, id"):
            last_price[p["code"]] = p["price"]
        sups = {r["id"]: r["name"] for r in self.db.q("SELECT id, name FROM suppliers")}
        alltags = {t["id"]: t for t in self.db.q("SELECT * FROM tags")}
        auto_names = {t["name"] for t in alltags.values() if is_auto(t)}
        manual_of = {}
        for x in self.db.q("SELECT code, tag_id FROM perfume_tags"):
            t = alltags.get(x["tag_id"])
            if t and not is_auto(t):
                manual_of.setdefault(x["code"], []).append(t["name"])
        items, warn, seen = [], [], set()
        for i, r in enumerate(rows[hi + 1:], start=hi + 2):
            get = lambda k: (r[C[k]] if C[k] is not None and C[k] < len(r) else None)
            code = typed_code(get("code")) or clean_code(get("code"))
            if not code:
                continue
            if code in seen:
                warn.append("ردیف %d: کد %s تکراری است (فقط اولی ثبت می‌شود)" % (i, code))
                continue
            seen.add(code)
            p = cur.get(code)
            txt = lambda k: (str(get(k)).strip() if get(k) not in (None, "") else None)
            it = dict(line=i, code=code, new=p is None, name=txt("name") or (p["name"] if p else ""), other=[],
                      cur_oil=p["oil"] if p else 0, cur_edged=p["edged"] if p else 0)
            for k in ("oil", "edged"):
                v = get(k)
                it[k] = num(v) if v not in (None, "") else None
                if v not in (None, "") and it[k] is None:
                    warn.append("ردیف %d: مقدار «%s» عدد نیست" % (i, v))
            it["d_oil"] = it["oil"] is not None and abs(it["oil"] - (it["cur_oil"] or 0)) > 1e-9
            it["d_edged"] = it["edged"] is not None and abs(it["edged"] - (it["cur_edged"] or 0)) > 1e-9
            pr = num(get("price")) if get("price") not in (None, "") else None
            it["price"] = pr if pr and pr != last_price.get(code) and self.app.can("prices") else None
            it["brand"], it["sup"], it["tags"], it["notes"] = txt("brand"), txt("sup"), txt("tags"), txt("notes")
            if p is not None and self.kind in self.NAME_READ_ONLY:
                it["name"], it["brand"] = p["name"] or "", None
            it["set_name"] = bool(p is not None and it["name"] and it["name"] != (p["name"] or ""))
            it["set_brand"] = bool(p is not None and it["brand"] and it["brand"] != (p["brand"] or ""))
            if it["sup"] and (not p or sups.get(p["supplier_id"]) != it["sup"]):
                it["other"].append("ساپلایر: " + it["sup"])
            if it["tags"]:
                names = [x.strip() for x in re.split(r"[،,;|]", it["tags"]) if x.strip() and x.strip() not in auto_names]
                have = sorted(manual_of.get(code, []))
                it["tags"] = "، ".join(names) if names else None
                if names and sorted(names) != have:
                    it["other"].append("تگ: " + it["tags"])
                elif names:
                    it["tags"] = None
            if it["notes"] and (not p or (p["notes"] or "") != it["notes"]):
                it["other"].append("توضیحات")
            it["params"] = {}
            for k, dbk in (("density", "density"), ("ratio", "alcohol_ratio"), ("b80", "body80"), ("b150", "body150"),
                           ("target", "target")):
                v = num(get(k)) if get(k) not in (None, "") else None
                if v is not None and (not p or p[dbk] != v):
                    it["params"][dbk] = v
                    it["other"].append({"density": "چگالی", "alcohol_ratio": "نسبت الکل", "body80": "بادی ۸۰",
                                        "body150": "بادی ۱۵۰", "target": "هدف"}[dbk] + " " + fmt_g(v))
            it["ready"] = {}
            for k_, j in RC.items():
                v = r[j] if j < len(r) else None
                if v in (None, ""):
                    continue
                n_ = num(v)
                if n_ is None or n_ < 0 or n_ != int(n_):
                    warn.append("ردیف %d: تعداد آماده «%s» عدد صحیح نیست" % (i, v))
                    continue
                cur_n = int((p["r_" + k_] or 0) if p else 0)
                if int(n_) != cur_n:
                    it["ready"][k_] = int(n_) - cur_n
                    it["other"].append("آماده %s: %d → %d" % (SIZE_NAME[k_], cur_n, int(n_)))
            if it["new"]:
                it["other"].insert(0, "عطر جدید")
            if it["set_name"]:
                it["other"].append("اسم: " + it["name"])
            if it["set_brand"]:
                it["other"].append("برند: " + it["brand"])
            if it["new"] or it["d_oil"] or it["d_edged"] or it["price"] is not None or it["other"]:
                items.append(it)
        return items, warn

    def apply(self):
        if not self.items:
            self.destroy()
            return messagebox.showinfo(APP_TITLE, "تغییری در فایل نسبت به برنامه نبود.")
        kept = stash_file(self.db, self.path)
        with self.db.tx("ورود اکسل موجودی: %s — %d ردیف" % (os.path.basename(self.path), len(self.items))) as con:
            b = self.app.new_batch(con, "import", len(self.items), os.path.basename(self.path), file_hash(self.path))
            record_file(con, kept, "import", len(self.items), [b], self.db.user)
            for it in self.items:
                code = it["code"]
                if it["new"]:
                    con.execute("INSERT INTO perfumes(code, name, brand) VALUES(?,?,?)", (code, it["name"], it["brand"] or ""))
                else:
                    if it["set_name"]:
                        con.execute("UPDATE perfumes SET name=? WHERE code=?", (it["name"], code))
                    if it["set_brand"]:
                        con.execute("UPDATE perfumes SET brand=? WHERE code=?", (it["brand"], code))
                sid = None
                if it["sup"]:
                    sid = supplier_id(con, it["sup"])
                    con.execute("UPDATE perfumes SET supplier_id=? WHERE code=?", (sid, code))
                if it["notes"] is not None:
                    con.execute("UPDATE perfumes SET notes=? WHERE code=?", (it["notes"], code))
                for k, v in it["params"].items():
                    con.execute("UPDATE perfumes SET %s=? WHERE code=?" % k, (v, code))
                if it["tags"]:
                    con.execute("DELETE FROM perfume_tags WHERE code=?", (code,))
                    for t in re.split(r"[،,;|]", it["tags"]):
                        tid = tag_id(con, t)
                        if tid:
                            con.execute("INSERT OR IGNORE INTO perfume_tags(code, tag_id) VALUES(?,?)", (code, tid))
                do = (it["oil"] - (it["cur_oil"] or 0)) if it["d_oil"] else 0.0
                de = (it["edged"] - (it["cur_edged"] or 0)) if it["d_edged"] else 0.0
                if do or de:
                    self.app.move(con, b, "import", code, oil=do, edged=de, note="اکسل موجودی ردیف %d" % it["line"])
                for k_, dn in it.get("ready", {}).items():
                    self.app.move(con, b, "import", code, qty=abs(dn), volume=SIZE_NAME[k_], ready=dn, rsize=k_,
                                  note="اکسل موجودی ردیف %d — آماده‌ها" % it["line"])
                if it["price"] is not None:
                    if sid is None:
                        r = con.execute("SELECT supplier_id FROM perfumes WHERE code=?", (code,)).fetchone()
                        sid = r[0] if r else None
                    con.execute("INSERT INTO prices(id, code, supplier_id, price, date, note) VALUES(?,?,?,?,?,?)",
                                (new_id(), code, sid, it["price"], now_iso(), "batch:" + b))
        self.destroy()
        self.app.refresh()
        self.app.toast("✓ %d ردیف ثبت شد" % len(self.items), self.app.last_batch())


# =========================================================================== version 2 tools
def inbox_dir(db):
    return os.path.join(db.folder, "فروش-ورودی")


_INBOX_CACHE = {}


def inbox_new_files(app):
    """sales files dropped into <data folder>/فروش-ورودی that were neither imported nor ignored"""
    d = inbox_dir(app.db)
    try:
        names = os.listdir(d)
    except OSError:
        return []
    done = {r["file_hash"] for r in app.db.q("SELECT file_hash FROM batches WHERE undone=0 AND file_hash IS NOT NULL")}
    try:
        ignored = set(json.loads(app.db.settings.get("inbox_ignored") or "[]"))
    except ValueError:
        ignored = set()
    out = []
    for n in sorted(names):
        if not n.lower().endswith((".pdf", ".xlsx", ".xls", ".csv")) or n.startswith(("~", ".")):
            continue
        p = os.path.join(d, n)
        try:
            st = os.stat(p)
        except OSError:
            continue
        c = _INBOX_CACHE.get(p)
        if not c or c[0] != st.st_size or c[1] != int(st.st_mtime):
            try:
                c = (st.st_size, int(st.st_mtime), file_hash(p))
            except OSError:
                continue
            _INBOX_CACHE[p] = c
        if c[2] not in done and c[2] not in ignored:
            out.append(p)
    return out


def edge_candidates(app):
    """perfumes with little edged stock but oil on hand -> how much oil to edge"""
    st = app.db.settings
    trig, target, step = float(st.get("edge_trigger") or 100), float(st.get("edge_target") or 250), 1.0
    out = []
    for r in app.rows:
        if not r["active"]:
            continue
        e, o = r["edged"] or 0, r["oil"] or 0
        goal = max(target, r["daily"] * 7)
        if e < trig and o > 0:
            amount = min(o, math.ceil(max(0.0, goal - e) / (1 + r["ratio"]) / step) * step)
            if amount > 0:
                out.append({"row": r, "oil": amount, "after": e + amount * (1 + r["ratio"])})
    return out


def alcohol_material(db):
    return db.one("SELECT * FROM materials WHERE is_alcohol=1 AND active=1 ORDER BY name LIMIT 1")


def mat_move(con, batch, mat_id, qty, note=""):
    con.execute("UPDATE materials SET stock=COALESCE(stock,0)+? WHERE id=?", (qty, mat_id))
    con.execute("INSERT INTO mat_moves(ts, batch, mat_id, qty, note) VALUES(?,?,?,?,?)", (now_iso(), batch, mat_id, qty, note))


def edge_alcohol(db, con, batch, oil, ratio, note=""):
    a = alcohol_material(db)
    if a and oil * ratio:
        mat_move(con, batch, a["id"], -oil * ratio, note or "الکل برای ادج")


class Suggest:
    """
    Type-ahead suggestions under an Entry/Combobox: the list opens by itself while typing,
    Up/Down move, Enter (or click) picks, Esc closes. No mouse needed.
    get_labels() -> list of strings; pick(label) is called with the chosen label.
    """
    _n = 0

    def __init__(self, entry, var, get_labels, pick=None, max_items=12, width=None):
        self.e, self.var, self.get, self.pick_cb, self.max, self.width = entry, var, get_labels, pick, max_items, width
        self.top = self.lb = None
        self.items = []
        Suggest._n += 1
        tag = "Suggest%d" % Suggest._n
        entry.bindtags((tag,) + entry.bindtags())
        entry.bind_class(tag, "<KeyRelease>", self.on_key)
        entry.bind_class(tag, "<Down>", lambda e: self.move(1))
        entry.bind_class(tag, "<Up>", lambda e: self.move(-1))
        entry.bind_class(tag, "<Return>", self.on_enter)
        entry.bind_class(tag, "<KP_Enter>", self.on_enter)
        entry.bind_class(tag, "<Escape>", lambda e: self.hide() if self.top else None)
        entry.bind_class(tag, "<FocusOut>", lambda e: entry.after(200, self._maybe_hide))
        entry.bind_class(tag, "<Destroy>", lambda e: self.hide())

    @staticmethod
    def rank(labels, text, limit):
        t = L.norm_search(text)
        if not t:
            return []
        exact, starts, word, other = [], [], [], []
        digits = t.isdigit()
        for lb in labels:
            parts = str(lb).split(" — ", 1)
            head = L.norm_search(parts[0].split(":")[-1])
            rest = L.norm_search(parts[1]) if len(parts) > 1 else ""
            n = L.norm_search(lb)
            if head == t:
                exact.append(lb)
            elif head.startswith(t):
                starts.append(lb)
            elif digits:
                # «275» is a code: never «1275»; but a number inside the name («Purpose 50», «540») is fine
                if t in rest:
                    other.append(lb)
                continue
            elif t not in n:
                continue
            elif n.startswith(t) or (" " + t) in str(lb).lower():
                word.append(lb)
            else:
                other.append(lb)
            if len(exact) + len(starts) + len(word) >= limit * 3:
                break
        return (exact + starts + word + other)[:limit]

    def on_key(self, e):
        if e.keysym in ("Up", "Down", "Return", "KP_Enter", "Escape", "Tab", "Shift_L", "Shift_R",
                        "Control_L", "Control_R", "Alt_L", "Alt_R"):
            return
        self.items = self.rank(self.get(), self.var.get(), self.max)
        if not self.items:
            return self.hide()
        self.show()

    def show(self):
        if not self.top:
            self.top = tk.Toplevel(self.e)
            self.top.overrideredirect(True)
            try:
                self.top.attributes("-topmost", True)
            except tk.TclError:
                pass
            fr = tk.Frame(self.top, bg=P["copper"], bd=0)
            fr.pack(fill="both", expand=True)
            self.lb = tk.Listbox(fr, font=getattr(self.e._root(), "F", {}).get("base"), activestyle="none", bd=0, highlightthickness=0,
                justify="right", selectbackground=P["copper"], selectforeground="white", exportselection=False)
            self.lb.pack(fill="both", expand=True, padx=1, pady=1)
            self.lb.bind("<ButtonRelease-1>", lambda e: self.choose(self.lb.nearest(e.y)))
        self.lb.delete(0, "end")
        for it in self.items:
            self.lb.insert("end", it)
        self.lb.selection_clear(0, "end")
        self.lb.selection_set(0)
        self.lb.configure(height=min(len(self.items), self.max))
        self.e.update_idletasks()
        w = self.width or max(self.e.winfo_width(), 380)
        x = self.e.winfo_rootx() + self.e.winfo_width() - w
        y = self.e.winfo_rooty() + self.e.winfo_height()
        self.top.geometry("%dx%d+%d+%d" % (w, self.lb.winfo_reqheight() + 2, max(0, x), y))
        self.top.deiconify()
        self.top.lift()

    def move(self, d):
        if not self.top:
            if d > 0:
                self.items = self.rank(self.get(), self.var.get(), self.max)
                if self.items:
                    self.show()
            return "break"
        cur = self.lb.curselection()
        i = (cur[0] if cur else -1) + d
        i = max(0, min(i, self.lb.size() - 1))
        self.lb.selection_clear(0, "end")
        self.lb.selection_set(i)
        self.lb.see(i)
        return "break"

    def on_enter(self, e):
        if self.top and self.lb.size():
            cur = self.lb.curselection()
            self.choose(cur[0] if cur else 0)
            return "break"
        return None

    def choose(self, i):
        if i is None or i < 0 or i >= len(self.items):
            return
        lb = self.items[i]
        self.hide()
        if self.pick_cb:
            self.pick_cb(lb)
        else:
            self.var.set(lb)
            self.e.icursor("end")

    def _maybe_hide(self):
        try:
            f = self.e.focus_get()
        except (KeyError, tk.TclError):
            f = None
        if f is not self.e and (not self.lb or f is not self.lb):
            self.hide()

    def hide(self):
        if self.top:
            try:
                self.top.destroy()
            except tk.TclError:
                pass
        self.top = self.lb = None


class TreeEditMixin:
    """double-click a numeric cell of a Treeview to edit it in place"""

    def make_editable(self, tv, editable_cols, on_commit):
        self._ed = None

        def start(e):
            iid, colid = tv.identify_row(e.y), tv.identify_column(e.x)
            if not iid or not colid or colid == "#0":
                return
            cname = tv["columns"][int(colid[1:]) - 1]
            if cname not in editable_cols:
                return
            x, y, w, h = tv.bbox(iid, colid)
            if self._ed:
                self._ed.destroy()
            var = tk.StringVar(value=str(tv.set(iid, cname)).replace(",", "").replace("—", ""))
            ent = ttk.Entry(tv, textvariable=var, justify="center")
            ent.place(x=x, y=y, width=w, height=h)
            ent.focus_set()
            ent.select_range(0, "end")
            self._ed = ent

            def done(ev=None, move=0):
                if not ent.winfo_exists():
                    return
                v = num(var.get())
                ent.destroy()
                self._ed = None
                if v is not None:
                    on_commit(iid, cname, v)
                if move:
                    nxt = tv.next(iid) if move > 0 else tv.prev(iid)
                    if nxt:
                        tv.selection_set(nxt)
                        tv.see(nxt)
                        bx = tv.bbox(nxt, colid)
                        if bx:
                            ev2 = type("E", (), {"x": bx[0] + 2, "y": bx[1] + 2})
                            start(ev2)

            ent.bind("<Return>", lambda ev: done(move=1))
            ent.bind("<Down>", lambda ev: done(move=1))
            ent.bind("<Up>", lambda ev: done(move=-1))
            ent.bind("<Tab>", lambda ev: done(move=1))
            ent.bind("<Escape>", lambda ev: (ent.destroy(), setattr(self, "_ed", None)))
            ent.bind("<FocusOut>", lambda ev: done())

        tv.bind("<Double-1>", start)

        def on_return(e):
            iid = tv.focus() or (tv.selection()[0] if tv.selection() else "")
            if not iid:
                return
            colid = "#%d" % (list(tv["columns"]).index(editable_cols[0]) + 1)
            bx = tv.bbox(iid, colid)
            if bx:
                start(type("E", (), {"x": bx[0] + 2, "y": bx[1] + 2}))

        tv.bind("<Return>", on_return)


def _win(app, title, size):
    w = tk.Toplevel(app)
    w.title(title)
    w.configure(bg=P["app"])
    w.transient(app)
    w.geometry("%s+%d+%d" % (size, app.winfo_rootx() + 50, app.winfo_rooty() + 30))
    m = ttk.Frame(w, padding=14, style="App.TFrame")
    m.pack(fill="both", expand=True)
    return w, m


def fit_geometry(win, w, h, dx=50, dy=20):
    """size a window to (w, h) but never larger than the screen, so bottom buttons stay visible"""
    app = win.master
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    w, h = min(w, sw - 40), min(h, sh - 110)
    x = max(0, min(app.winfo_rootx() + dx, sw - w - 10))
    y = max(0, min(app.winfo_rooty() + dy, sh - h - 70))
    win.geometry("%dx%d+%d+%d" % (w, h, x, y))
    win.minsize(min(w, 760), min(h, 420))


def _card_tree(parent, cols, heads, height=16, anchors=None, stretch=()):
    height = min(height, 8)     # the window size decides the real height (Treeview expands)
    card = tk.Frame(parent, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
    card.pack(fill="both", expand=True, pady=(10, 0))
    tv = ttk.Treeview(card, columns=[c for c, _, _ in cols], show="headings", height=height)
    for c, h, w in cols:
        tv.heading(c, text=h)
        tv.column(c, width=w, anchor=(anchors or {}).get(c, "center"), stretch=c in stretch)
    sb = ttk.Scrollbar(card, orient="vertical", command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    sb.pack(side="left", fill="y")
    tv.pack(fill="both", expand=True, padx=6, pady=6)
    return tv


def item_label(r):
    return "%s — %s" % (r["code"], ("%s %s" % (r["brand"] or "", r["name"] or "")).strip())


# --------------------------------------------------------------------------- materials
class MaterialsWindow(ListEditor):
    TABLE, TITLE, KIND = "materials", "مواد اولیه و ملزومات", "ماده"
    FIELDS = (("name", "اسم (مثلاً والف ۵۰، توق، شیشه ۳۰):"), ("unit", "واحد (عدد / گرم):"), ("low", "حد هشدار کمبود:"),
              ("notes", "توضیح:"))
    LIST_COLS = (("order", "در راه", 60), ("use", "مصرف در هر فروش", 180), ("stock", "موجودی", 90), ("name", "کالا", 170))

    def rows(self):
        return material_rows(self.db)

    def list_values(self, r):
        use = "، ".join("%s: %s" % (lbl, fmt_g(r["use_" + k])) for k, lbl in SIZE_KEYS if r["use_" + k])
        if r["is_alcohol"]:
            use = "الکل ادج" + ("، " + use if use else "")
        return (fmt_g(r["on_order"]) if r["on_order"] else "", use or "—",
                "%s %s" % (fmt_g(r["stock"] or 0), r["unit"] or ""), r["name"])

    def reload(self):
        self.tv.delete(*self.tv.get_children())
        self.tv.tag_configure("low", foreground=P["err"])
        self.tv.tag_configure("off", foreground="#A89E94")
        for r in self.rows():
            tg = "off" if not r["active"] else ("low" if r["is_low"] else "")
            self.tv.insert("", "end", iid=str(r["id"]), values=self.list_values(r), tags=(tg,))

    def extra(self, parent):
        sups = [""] + [x["name"] for x in self.db.q("SELECT name FROM suppliers ORDER BY name")]
        r0 = len(self.FIELDS)
        ttk.Label(self.form, text="ساپلایر:").grid(row=r0, column=1, sticky="e", padx=(8, 0))
        self.vars["supplier"] = tk.StringVar()
        ttk.Combobox(self.form, textvariable=self.vars["supplier"], values=sups, state="readonly", width=28,
                     justify="right").grid(row=r0, column=0, pady=4)
        f = ttk.LabelFrame(parent, text=" مصرف خودکار در هر فروش (برای هر شیشه) ", padding=10)
        f.pack(fill="x", padx=12, pady=(0, 8))
        for i, (k, lbl) in enumerate(SIZE_KEYS):
            self.vars["use_" + k] = tk.StringVar()
            ttk.Entry(f, textvariable=self.vars["use_" + k], width=6, justify="center").grid(row=i // 3, column=(2 - i % 3) * 2, padx=4, pady=3)
            ttk.Label(f, text=lbl + ":").grid(row=i // 3, column=(2 - i % 3) * 2 + 1, sticky="e")
        self.vars["is_alcohol"] = tk.StringVar(value="0")
        self.alc = tk.BooleanVar()
        ttk.Checkbutton(f, text="این کالا الکل است (موقع ادج به اندازه‌ی اویل × نسبت الکل، بر حسب گرم کم شود)",
                        variable=self.alc, command=lambda: self.vars["is_alcohol"].set("1" if self.alc.get() else "0")).grid(
            row=2, column=0, columnspan=6, sticky="e", pady=(6, 0))
        self.vars["active"] = tk.StringVar(value="1")
        self.act = tk.BooleanVar(value=True)
        ttk.Checkbutton(f, text="فعال", variable=self.act,
                        command=lambda: self.vars["active"].set("1" if self.act.get() else "0")).grid(row=3, column=0, columnspan=6, sticky="e")
        ttk.Label(f, text="مثال: والف ۵۰ → در «۵۰ میل» عدد 1. جعبه‌ای که برای همه‌ی سایزهاست → در همه‌ی سایزها 1.",
                  style="Muted.TLabel").grid(row=4, column=0, columnspan=6, sticky="e", pady=(6, 0))
        g = ttk.Frame(parent, padding=(12, 0, 12, 12))
        g.pack(fill="x")
        ttk.Button(g, text="اصلاح موجودی این کالا…", command=self.adjust).pack(side="right")
        ttk.Button(g, text="ورود کالا (خرید)", command=lambda: ReceiveWindow(self.app)).pack(side="right", padx=6)
        ttk.Label(g, text="موجودی را از «ورود کالا» اضافه کنید؛ با هر فروش و ادج خودکار کم می‌شود.",
                  style="Muted.TLabel").pack(side="right", padx=6)

    def defaults(self):
        self.vars["unit"].set("عدد")
        self.vars["is_alcohol"].set("0")
        self.alc.set(False)
        self.vars["active"].set("1")
        self.act.set(True)
        self.vars["supplier"].set("")

    def load(self):
        super().load()
        r = self.db.one("SELECT m.*, s.name sname FROM materials m LEFT JOIN suppliers s ON s.id=m.supplier_id WHERE m.id=?",
                        (self.cur,)) if self.cur else None
        if r:
            self.vars["supplier"].set(r["sname"] or "")
            for k, _ in SIZE_KEYS:
                v = r["use_" + k]
                self.vars["use_" + k].set("" if v is None else fmt_g(v).replace(",", ""))
            self.alc.set(bool(r["is_alcohol"]))
            self.act.set(r["active"] is None or int(r["active"]) == 1)
            for k in ("is_alcohol", "active"):
                self.vars[k].set("1" if (r[k] if r[k] is not None else (1 if k == "active" else 0)) else "0")

    def clean(self, d):
        out = {"name": d["name"], "unit": d.get("unit") or "عدد", "notes": d.get("notes", "")}
        out["low"] = num(d.get("low"))
        for k, _ in SIZE_KEYS:
            out["use_" + k] = num(d.get("use_" + k))
        out["is_alcohol"] = 1 if d.get("is_alcohol") == "1" else 0
        out["active"] = 0 if d.get("active") == "0" else 1
        sname = d.get("supplier")
        r = self.db.one("SELECT id FROM suppliers WHERE name=?", (sname,)) if sname else None
        out["supplier_id"] = r["id"] if r else None
        if out["is_alcohol"] and out["unit"] not in ("گرم", "g"):
            out["unit"] = "گرم"
        return out

    def save(self):
        super().save()
        self.reload()

    def delete(self):
        if self.cur and messagebox.askyesno(self.TITLE, "این کالا حذف شود؟ (بهتر است به‌جای حذف، «فعال» را بردارید)",
                                            parent=self):
            with self.db.tx("حذف کالای «%s»" % self.vars["name"].get()) as con:
                con.execute("DELETE FROM materials WHERE id=?", (self.cur,))
            self.reload()
            self.app.refresh()
            self.new()

    def adjust(self):
        if not self.cur:
            return messagebox.showinfo(self.TITLE, "اول یک کالا را انتخاب کنید.", parent=self)
        from tkinter import simpledialog
        r = self.db.one("SELECT * FROM materials WHERE id=?", (self.cur,))
        v = simpledialog.askfloat(self.TITLE, "موجودی واقعی «%s» (%s):" % (r["name"], r["unit"] or ""),
                                  initialvalue=r["stock"] or 0, parent=self)
        if v is None or abs(v - (r["stock"] or 0)) < 1e-9:
            return
        with self.db.tx("اصلاح موجودی «%s»: از %s به %s" % (r["name"], fmt_g(r["stock"] or 0), fmt_g(v))) as con:
            b = self.app.new_batch(con, "material", 1, note=r["name"])
            mat_move(con, b, r["id"], v - (r["stock"] or 0), "اصلاح موجودی")
        self.reload()
        self.app.refresh()


# --------------------------------------------------------------------------- goods receipt (oil, edged, materials)
class ReceiveWindow(Page):
    """enter everything that arrived (oils, ready perfume, valves, caps, bottles, alcohol…) and add it in one go"""

    def __init__(self, app, lines=None, order_id=None, prefill=None):
        super().__init__(app)
        self.app, self.db, self.order_id = app, app.db, order_id
        self.title("ورود کالا — اویل‌ها و مواد اولیه")
        self.configure(bg=P["app"])
        self.transient(app)
        self.lines = []
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        self.build_items()
        top = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        top.pack(fill="x")
        f = ttk.Frame(top, padding=10)
        f.pack(fill="x")
        ttk.Label(f, text="کالا (کد یا اسم را تایپ کنید):").grid(row=0, column=5, sticky="e")
        self.item = tk.StringVar()
        self.cb = ttk.Combobox(f, textvariable=self.item, width=42, justify="right", values=self.labels[:400])
        self.cb.grid(row=0, column=4, padx=4)
        self.cb.bind("<<ComboboxSelected>>", lambda e: self.on_item())
        Suggest(self.cb, self.item, lambda: self.labels, self.pick_item, width=520)
        ttk.Label(f, text="مقدار:").grid(row=0, column=3, sticky="e")
        self.qty = tk.StringVar()
        self.qty_e = ttk.Entry(f, textvariable=self.qty, width=9, justify="center")
        self.qty_e.grid(row=0, column=2, padx=4)
        self.unit = ttk.Label(f, text="", width=6)
        self.unit.grid(row=0, column=1)
        self.show_price, self.show_sup = app.can("prices"), app.can("view_suppliers")
        self.price = tk.StringVar()
        if self.show_price:
            ttk.Label(f, text="قیمت واحد:").grid(row=1, column=5, sticky="e", pady=(6, 0))
            ttk.Entry(f, textvariable=self.price, width=14, justify="center").grid(row=1, column=4, sticky="e", padx=4,
                                                                                   pady=(6, 0))
        self.sup = tk.StringVar()
        if self.show_sup:
            ttk.Label(f, text="ساپلایر:").grid(row=1, column=3, sticky="e", pady=(6, 0))
            ttk.Combobox(f, textvariable=self.sup, width=16, justify="right",
                         values=[x["name"] for x in self.db.q("SELECT name FROM suppliers ORDER BY name")]).grid(
                row=1, column=2, sticky="w", padx=4, pady=(6, 0))
        ttk.Button(f, text="+ افزودن به لیست", style="Accent.TButton", command=self.add).grid(row=0, column=0, rowspan=2, padx=(10, 0))
        for w in (self.qty_e,):
            w.bind("<Return>", lambda e: self.add())
        ttk.Label(m, text="برای عطرها: «(اویل)» یعنی اویل خام، «(ادج‌شده)» یعنی عطر آماده. قیمت اویل به ازای هر گرم است.",
                  style="App.TLabel", foreground=P["muted"]).pack(anchor="e", pady=(6, 0))
        self.tv = _card_tree(m, (("sup", "ساپلایر", 120), ("price", "قیمت واحد", 110), ("qty", "مقدار", 90),
                                 ("item", "کالا", 380)), None, height=14, anchors={"item": "e", "sup": "e"}, stretch=("item",))
        self.tv["displaycolumns"] = [c for c in ("sup", "price", "qty", "item")
                                     if (c != "sup" or self.show_sup) and (c != "price" or self.show_price)]
        self.tv.bind("<Delete>", lambda e: self.remove())
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(10, 0))
        ttk.Button(bar, text="ثبت و اضافه کردن به موجودی", style="Accent.TButton", command=self.apply).pack(side="left")
        ttk.Button(bar, text="انصراف", command=self.destroy).pack(side="left", padx=8)
        ttk.Button(bar, text="حذف ردیف", command=self.remove).pack(side="right")
        ttk.Button(bar, text="از فایل اکسل…", command=self.from_excel).pack(side="right", padx=8)
        ttk.Button(bar, text="فرمت اکسل ورود کالا", command=self.template).pack(side="right")
        ttk.Button(bar, text="ورود و خروج گروهی (اکسل)…", command=lambda: DataCenterPage(app, "receive")).pack(
            side="right", padx=8)
        self.sum = ttk.Label(m, text="", style="App.TLabel")
        self.sum.pack(anchor="e", pady=(6, 0))
        for ln in lines or []:
            self.lines.append(ln)
        self.fill()
        fit_geometry(self, 980, 640, 60, 30)
        self.cb.focus_set()
        r = {x["code"]: x for x in app.rows}.get(prefill) if prefill else None
        if r and "%s (اویل)" % item_label(r) in self.items:
            self.pick_item("%s (اویل)" % item_label(r))

    def build_items(self):
        self.items = LabelMap()
        labels = []
        for r in sorted(self.app.rows, key=lambda r: code_key(r["code"])):
            for kind, sfx in (("oil", "(اویل)"), ("edged", "(ادج‌شده)")):
                lb = "%s %s" % (item_label(r), sfx)
                self.items[lb] = {"type": kind, "code": r["code"], "unit": "گرم", "row": r}
                labels.append(lb)
        mats = []
        for mm in material_rows(self.db):
            if mm["active"]:
                lb = "ماده: %s" % mm["name"]
                self.items[lb] = {"type": "mat", "id": mm["id"], "unit": mm["unit"] or "", "row": mm}
                mats.append(lb)
        self.labels = mats + labels

    def pick_item(self, lb):
        self.item.set(lb)
        self.on_item()
        self.qty_e.focus_set()

    def on_item(self):
        it = self.items.get(self.item.get())
        self.unit.configure(text=it["unit"] if it else "")
        if it:
            r = it["row"]
            if not self.sup.get() and self.show_sup:
                sname = r.get("supplier") if isinstance(r, dict) else ""
                self.sup.set(sname or "")
            if not self.price.get() and r.get("prices") and self.show_price:
                self.price.set(fmt_money(r["prices"][-1]["price"]).replace(",", ""))

    def resolve(self, text, kind_hint=""):
        """free text from Excel -> item"""
        t = str(text or "").strip()
        if t in self.items:
            return self.items[t]
        code = (typed_code(t) or clean_code(t.split("—")[0].split(" ")[0])) if t else ""
        rows = {r["code"]: r for r in self.app.rows}
        if code in rows:
            k = "edged" if ("ادج" in kind_hint or "آماده" in kind_hint) else "oil"
            return {"type": k, "code": code, "unit": "گرم", "row": rows[code]}
        nt = L.norm_search(t.replace("ماده:", ""))
        for mm in material_rows(self.db):
            if L.norm_search(mm["name"]) == nt:
                return {"type": "mat", "id": mm["id"], "unit": mm["unit"] or "", "row": mm}
        return None

    def add(self):
        it = self.items.get(self.item.get())
        if not it:
            return messagebox.showwarning(self.title(), "کالا را از لیست انتخاب کنید (کد یا اسم را تایپ کنید).", parent=self)
        q = num(self.qty.get())
        if not q:
            return messagebox.showwarning(self.title(), "مقدار را وارد کنید.", parent=self)
        self.lines.append({"item": it, "label": self.item.get(), "qty": q, "price": num(self.price.get()),
                           "supplier": self.sup.get().strip()})
        self.item.set("")
        self.qty.set("")
        self.price.set("")
        self.fill()
        self.cb.focus_set()

    def remove(self):
        for iid in sorted(self.tv.selection(), key=int, reverse=True):
            del self.lines[int(iid)]
        self.fill()

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        tot = 0.0
        for i, ln in enumerate(self.lines):
            self.tv.insert("", "end", iid=str(i), values=(ln["supplier"], fmt_money(ln["price"]) if ln["price"] else "",
                                                          "%s %s" % (fmt_g(ln["qty"]), ln["item"]["unit"]), ln["label"]))
            tot += (ln["price"] or 0) * ln["qty"]
        self.sum.configure(text=("%d ردیف   ·   مبلغ تقریبی: %s" % (len(self.lines), fmt_money(tot))) if self.show_price
                           else "%d ردیف" % len(self.lines))

    def template(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx", initialfile="فرمت-ورود-کالا.xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        tpl_receive(self.app, p, False)
        L.open_path(p)

    def from_excel(self):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx *.xls *.csv")])
        if p:
            self.load_excel(p)

    def load_excel(self, p):
        try:
            rows = read_table(p)
        except Exception as e:
            return messagebox.showerror(self.title(), "خواندن فایل ممکن نشد:\n%s" % e, parent=self)
        hi, h = find_header(rows, ["مقدار"])
        if hi is None:
            return messagebox.showerror(self.title(), "ستون «مقدار» پیدا نشد. از «فرمت اکسل ورود کالا» استفاده کنید.", parent=self)
        self.src_files = getattr(self, "src_files", []) + [p]
        ci, ck, cq, cp, cs = col(h, "کد یا اسم کالا", "کالا", "کد"), col(h, "نوع"), col(h, "مقدار"), col(h, "قیمت"), col(h, "ساپلایر")
        bad = []
        for i, r in enumerate(rows[hi + 1:], start=hi + 2):
            g = lambda c: (r[c] if c is not None and c < len(r) else None)
            if g(ci) in (None, "") or num(g(cq)) in (None, 0):
                continue
            kind = str(g(ck) or "")
            it = self.resolve(g(ci), kind)
            if not it:
                bad.append("ردیف %d: «%s» پیدا نشد" % (i, g(ci)))
                continue
            lbl = ("ماده: %s" % it["row"]["name"]) if it["type"] == "mat" else "%s %s" % (
                item_label(it["row"]), "(ادج‌شده)" if it["type"] == "edged" else "(اویل)")
            self.lines.append({"item": it, "label": lbl, "qty": num(g(cq)), "price": num(g(cp)) if self.show_price else None,
                               "supplier": str(g(cs) or "").strip() if self.show_sup else ""})
        self.fill()
        if bad:
            messagebox.showwarning(self.title(), "این ردیف‌ها اضافه نشدند:\n" + "\n".join(bad[:15]) +
                                   "\n\nاگر کالای جدید است، اول در «مواد اولیه و ملزومات» تعریفش کنید.", parent=self)

    def apply(self):
        if not self.lines:
            return messagebox.showinfo(self.title(), "لیست خالی است.", parent=self)
        desc = "ورود کالا: " + "، ".join("%s %s %s" % (ln["label"].split(" — ")[0], fmt_g(ln["qty"]), ln["item"]["unit"])
                                         for ln in self.lines[:12]) + (" …" if len(self.lines) > 12 else "")
        kept = [stash_file(self.db, p) for p in getattr(self, "src_files", [])]
        with self.db.tx(desc) as con:
            b = self.app.new_batch(con, "receive", len(self.lines), note=("order:" + self.order_id) if self.order_id else "")
            for k in kept:
                record_file(con, k, "receive", len(self.lines), [b], self.db.user)
            for ln in self.lines:
                it = ln["item"]
                sid = supplier_id(con, ln["supplier"]) if ln["supplier"] else None
                if it["type"] in ("oil", "edged"):
                    if it["type"] == "oil":
                        self.app.move(con, b, "purchase", it["code"], oil=ln["qty"], note="ورود کالا")
                    else:
                        self.app.move(con, b, "edged_in", it["code"], edged=ln["qty"], note="ورود کالا")
                    if sid and not it["row"].get("supplier_id"):
                        con.execute("UPDATE perfumes SET supplier_id=? WHERE code=?", (sid, it["code"]))
                    if ln["price"]:
                        con.execute("INSERT INTO prices(id, code, supplier_id, price, date, note) VALUES(?,?,?,?,?,?)",
                                    (new_id(), it["code"], sid, ln["price"], now_iso(), "batch:" + b))
                    item_key = it["code"]
                else:
                    mat_move(con, b, it["id"], ln["qty"], "ورود کالا")
                    if sid and not it["row"].get("supplier_id"):
                        con.execute("UPDATE materials SET supplier_id=? WHERE id=?", (sid, it["id"]))
                    if ln["price"]:
                        con.execute("INSERT INTO prices(id, code, supplier_id, price, date, note) VALUES(?,?,?,?,?,?)",
                                    (new_id(), "M:" + it["id"], sid, ln["price"], now_iso(), "batch:" + b))
                    item_key = "M:" + it["id"]
                if self.order_id:
                    con.execute("UPDATE order_lines SET received=COALESCE(received,0)+? WHERE order_id=? AND item=?",
                                (ln["qty"], self.order_id, item_key))
            if self.order_id:
                con.execute("UPDATE orders SET status='received', received_ts=? WHERE id=?", (now_iso(), self.order_id))
        n = len(self.lines)
        self.destroy()
        self.app.refresh()
        self.app.toast("✓ %d ردیف به موجودی اضافه شد" % n, self.app.last_batch())


# --------------------------------------------------------------------------- purchase orders
class OrdersWindow(Page):
    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("سفارش‌های خرید")
        self.configure(bg=P["app"])
        self.transient(app)
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x")
        ttk.Button(bar, text="+ سفارش جدید (سبد سفارش)", style="Accent.TButton",
                   command=lambda: (self.destroy(), OrderPlanner(app))).pack(side="right")
        self.show_all = tk.BooleanVar(value=False)
        ttk.Checkbutton(bar, text="نمایش سفارش‌های بسته", variable=self.show_all, command=self.load).pack(side="left")
        ttk.Label(m, text="سفارش‌هایی که ثبت شده‌اند و هنوز نرسیده‌اند. وقتی جنس رسید «دریافت شد» را بزنید. "
                          "مقدارهای در راه دوباره پیشنهاد نمی‌شوند.",
                  style="App.TLabel", foreground=P["muted"]).pack(anchor="e", pady=(6, 0))
        self.otv = _card_tree(m, (("status", "وضعیت", 90), ("total", "مبلغ تقریبی", 120), ("grams", "مقدار", 110),
                                  ("n", "ردیف", 60), ("sup", "ساپلایر", 160), ("ts", "تاریخ", 130)), None, height=7,
                              anchors={"sup": "e"})
        self.otv.bind("<<TreeviewSelect>>", lambda e: self.show_lines())
        ob = ttk.Frame(m, style="App.TFrame")
        ob.pack(fill="x", pady=(8, 0))
        ttk.Button(ob, text="دریافت شد (ورود کالا)…", style="Accent.TButton", command=self.receive).pack(side="right")
        ttk.Button(ob, text="کپی متن سفارش", command=self.copy_text).pack(side="right", padx=8)
        ttk.Button(ob, text="خروجی اکسل", command=self.export).pack(side="right")
        ttk.Button(ob, text="لغو سفارش", command=self.cancel).pack(side="left")
        ttk.Button(ob, text="حذف ردیف", command=self.del_line).pack(side="left", padx=8)
        self.ltv = _card_tree(m, (("price", "قیمت واحد", 110), ("recv", "رسیده", 80), ("qty", "مقدار", 90),
                                  ("item", "کالا", 380)), None, height=10, anchors={"item": "e"}, stretch=("item",))
        ed = TreeEditMixin()
        money = app.can("prices")
        ed.make_editable(self.ltv, ("qty", "price") if money else ("qty",), self.edit_line)
        if not money:
            self.otv["displaycolumns"] = ("status", "grams", "n", "sup", "ts")
            self.ltv["displaycolumns"] = ("recv", "qty", "item")
        ttk.Label(m, text="دوبار کلیک روی «مقدار» یا «قیمت» برای تغییر.", style="App.TLabel",
                  foreground=P["muted"]).pack(anchor="e", pady=(4, 0))
        self.load()
        fit_geometry(self, 980, 700, 60, 20)

    def item_name(self, item):
        if item.startswith("M:"):
            r = self.db.one("SELECT name, unit FROM materials WHERE id=?", (item[2:],))
            return ("ماده: %s" % r["name"], r["unit"] or "") if r else (item, "")
        r = self.db.one("SELECT code, brand, name FROM perfumes WHERE code=?", (item,))
        return ((item_label(r) + " (اویل)") if r else item, "گرم")

    def load(self):
        sel = self.otv.selection()
        self.otv.delete(*self.otv.get_children())
        q = "SELECT o.*, s.name sname FROM orders o LEFT JOIN suppliers s ON s.id=o.supplier_id"
        if not self.show_all.get():
            q += " WHERE o.status='open'"
        for o in self.db.q(q + " ORDER BY o.ts DESC"):
            ls = self.db.q("SELECT * FROM order_lines WHERE order_id=?", (o["id"],))
            tot = sum((x["qty"] or 0) * (x["price"] or 0) for x in ls)
            g = sum(x["qty"] or 0 for x in ls if not x["item"].startswith("M:"))
            st = {"open": "باز (در راه)", "received": "رسیده", "cancelled": "لغو شده"}.get(o["status"], o["status"])
            self.otv.insert("", "end", iid=o["id"], values=(st, fmt_money(tot) if tot else "", ("%s گرم" % fmt_g(g)) if g else "",
                                                            len(ls), o["sname"] or "— بدون ساپلایر —", jdate(o["ts"], True)))
        if sel and self.otv.exists(sel[0]):
            self.otv.selection_set(sel[0])
        elif self.otv.get_children():
            self.otv.selection_set(self.otv.get_children()[0])
        self.show_lines()

    def cur(self):
        s = self.otv.selection()
        return s[0] if s else None

    def show_lines(self):
        self.ltv.delete(*self.ltv.get_children())
        o = self.cur()
        if not o:
            return
        for x in self.db.q("SELECT * FROM order_lines WHERE order_id=? ORDER BY item", (o,)):
            name, unit = self.item_name(x["item"])
            self.ltv.insert("", "end", iid=x["id"], values=(fmt_money(x["price"]) if x["price"] else "",
                                                           fmt_g(x["received"] or 0), fmt_g(x["qty"]), name))

    def create(self):
        rows = [r for r in self.app.filtered() if r["suggest"] > 0]
        if not rows:
            return messagebox.showinfo(self.title(), "در لیست فعلی جدول اصلی عطری با پیشنهاد سفارش نیست.", parent=self)
        by = {}
        for r in rows:
            by.setdefault(r["supplier_id"] or "", []).append(r)
        mats = [mm for mm in material_rows(self.db) if mm["active"] and mm["is_low"] and not mm["on_order"]]
        add_m = mats and messagebox.askyesno(self.title(), "%d قلم از مواد اولیه هم کم است (%s).\nبه سفارش‌ها اضافه شوند؟" % (
            len(mats), "، ".join(x["name"] for x in mats[:5])), parent=self)
        if add_m:
            for mm in mats:
                by.setdefault(mm["supplier_id"] or "", []).append(mm)
        with self.db.tx("ساخت %d سفارش خرید (%d قلم)" % (len(by), sum(len(v) for v in by.values()))) as con:
            for sid, items in by.items():
                oid = new_id()
                con.execute("INSERT INTO orders(id, ts, supplier_id, status) VALUES(?,?,?, 'open')", (oid, now_iso(), sid or None))
                for r in items:
                    if "code" in r:
                        item, qty = r["code"], r["suggest"]
                    else:
                        item, qty = "M:" + r["id"], max(0.0, (r["low"] or 0) * 2 - (r["stock"] or 0)) or (r["low"] or 1)
                    price = r["prices"][-1]["price"] if r["prices"] else None
                    con.execute("INSERT INTO order_lines(id, order_id, item, qty, price) VALUES(?,?,?,?,?)",
                                (new_id(), oid, item, qty, price))
        self.app.refresh()
        self.load()
        self.app.toast("✓ %d سفارش ساخته شد (برای هر ساپلایر یکی)" % len(by))

    def edit_line(self, iid, cname, v):
        with self.db.tx("تغییر سفارش: %s = %s" % ("مقدار" if cname == "qty" else "قیمت", fmt_g(v))) as con:
            con.execute("UPDATE order_lines SET %s=? WHERE id=?" % ("qty" if cname == "qty" else "price"), (v, iid))
        self.load()
        self.app.refresh()

    def del_line(self):
        s = self.ltv.selection()
        if s and messagebox.askyesno(self.title(), "ردیف انتخاب‌شده از سفارش حذف شود؟", parent=self):
            with self.db.tx("حذف ردیف از سفارش") as con:
                for iid in s:
                    con.execute("DELETE FROM order_lines WHERE id=?", (iid,))
            self.load()
            self.app.refresh()

    def cancel(self):
        o = self.cur()
        if o and messagebox.askyesno(self.title(), "این سفارش لغو شود؟", parent=self):
            with self.db.tx("لغو سفارش خرید") as con:
                con.execute("UPDATE orders SET status='cancelled' WHERE id=?", (o,))
            self.load()
            self.app.refresh()

    def order_lines(self, o):
        out = []
        for x in self.db.q("SELECT * FROM order_lines WHERE order_id=? ORDER BY item", (o,)):
            name, unit = self.item_name(x["item"])
            out.append((x, name, unit))
        return out

    def copy_text(self):
        o = self.cur()
        if not o:
            return
        od = self.db.one("SELECT o.*, s.name sname FROM orders o LEFT JOIN suppliers s ON s.id=o.supplier_id WHERE o.id=?", (o,))
        lines = ["سلام، سفارش عطر حال — %s" % jdate(od["ts"]), ""]
        for x, name, unit in self.order_lines(o):
            lines.append("• %s : %s %s" % (name.replace(" (اویل)", ""), fmt_g(x["qty"]), unit))
        lines += ["", "ممنون"]
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))
        self.app.toast("✓ متن سفارش کپی شد؛ در تلگرام / واتساپ Paste کنید")

    def export(self):
        o = self.cur()
        if not o:
            return
        od = self.db.one("SELECT o.*, s.name sname FROM orders o LEFT JOIN suppliers s ON s.id=o.supplier_id WHERE o.id=?", (o,))
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="سفارش-%s-%s.xlsx" % (od["sname"] or "بدون-ساپلایر", jdate(od["ts"]).replace("/", "-")),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "سفارش"
        money = self.app.can("prices")
        ws.append(["کالا", "مقدار", "واحد", "قیمت واحد", "مبلغ"] if money else ["کالا", "مقدار", "واحد"])
        for x, name, unit in self.order_lines(o):
            ws.append([name, x["qty"], unit, x["price"], (x["qty"] or 0) * (x["price"] or 0) if x["price"] else None]
                      if money else [name, x["qty"], unit])
        _xl_style(ws, 1, 5, [46, 12, 10, 14, 16])
        wb.save(p)
        L.open_path(p)

    def receive(self):
        o = self.cur()
        if not o:
            return
        od = self.db.one("SELECT o.*, s.name sname FROM orders o LEFT JOIN suppliers s ON s.id=o.supplier_id WHERE o.id=?", (o,))
        if od["status"] != "open":
            return messagebox.showinfo(self.title(), "این سفارش باز نیست.", parent=self)
        rw = ReceiveWindow(self.app, order_id=o)
        for x, name, unit in self.order_lines(o):
            left = (x["qty"] or 0) - (x["received"] or 0)
            if left <= 0:
                continue
            it = rw.resolve(x["item"][2:] if x["item"].startswith("M:") else x["item"])
            if x["item"].startswith("M:"):
                mm = self.db.one("SELECT * FROM materials WHERE id=?", (x["item"][2:],))
                if not mm:
                    continue
                it = rw.items.get("ماده: %s" % mm["name"])
            if it:
                rw.lines.append({"item": it, "label": name, "qty": left, "price": x["price"], "supplier": od["sname"] or ""})
        rw.fill()
        ttk.Label(rw, text="مقدارها را با چیزی که واقعاً رسیده چک کنید (حذف ردیف یا ردیف جدید)، بعد «ثبت».",
                  foreground=P["copper"]).pack(anchor="e", padx=14)
        self.destroy()


# --------------------------------------------------------------------------- quick edge entry
class EdgeEntryWindow(Page):
    """type a perfume code and the grams of oil that were edged; repeat; save all at once"""

    def __init__(self, app, prefill=None, suggestions=False):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("ثبت ادج")
        self.configure(bg=P["app"])
        self.transient(app)
        self.lines = []
        self.perf = {r["code"]: r for r in app.rows}
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        top = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        top.pack(fill="x")
        f = ttk.Frame(top, padding=10)
        f.pack(fill="x")
        ttk.Label(f, text="کد عطر:").pack(side="right")
        self.code = tk.StringVar()
        self.ce = ttk.Entry(f, textvariable=self.code, width=8, justify="center", font=app.F["head"])
        self.ce.pack(side="right", padx=(4, 10))
        ttk.Label(f, text="اویل ادج‌شده (گرم):").pack(side="right")
        self.oil = tk.StringVar()
        self.oe = ttk.Entry(f, textvariable=self.oil, width=8, justify="center", font=app.F["head"])
        self.oe.pack(side="right", padx=(4, 10))
        ttk.Button(f, text="+ افزودن (Enter)", style="Accent.TButton", command=self.add).pack(side="right", padx=6)
        self.info = ttk.Label(f, text="", foreground=P["copper"])
        self.info.pack(side="right", padx=10)
        self.code.trace_add("write", lambda *a: self.show_info())
        self.oil.trace_add("write", lambda *a: self.show_info())
        self.ce.bind("<Return>", lambda e: self.oe.focus_set())
        self.oe.bind("<Return>", lambda e: self.add())
        labels = [item_label(r) for r in sorted(app.rows, key=lambda r: code_key(r["code"])) if r["active"]]
        Suggest(self.ce, self.code, lambda: labels,
                lambda lb: (self.code.set(lb.split(" — ")[0]), self.oe.focus_set()), width=420)
        ttk.Label(m, text="کد را بنویسید ← Enter ← گرم اویل ← Enter (ردیف اضافه می‌شود و دوباره کد). آخر کار «ثبت همه». "
                          "الکل به اندازه‌ی اویل × نسبت الکل اضافه می‌شود و از موجودی الکل هم کم می‌شود.",
                  style="App.TLabel", foreground=P["muted"], wraplength=900, justify="right").pack(anchor="e", pady=(6, 0))
        self.tv = _card_tree(m, (("alc", "الکل", 70), ("ed_after", "ادج‌شده بعد", 100), ("ed_now", "ادج‌شده الان", 100),
                                 ("oil_after", "اویل بعد", 85), ("oil_now", "اویل الان", 85), ("oil", "اویل ادج‌شده", 95),
                                 ("name", "عطر", 260), ("code", "کد", 60)), None, anchors={"name": "e"}, stretch=("name",))
        self.tv.tag_configure("neg", background=P["err_bg"])
        ed = TreeEditMixin()
        ed.make_editable(self.tv, ("oil",), self.edit)
        self.tv.bind("<Delete>", lambda e: self.remove())
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(10, 0))
        ttk.Button(bar, text="ثبت همه", style="Accent.TButton", command=self.apply).pack(side="left")
        ttk.Button(bar, text="انصراف", command=self.destroy).pack(side="left", padx=8)
        ttk.Button(bar, text="لیست برای کارگاه (اکسل)", command=self.export).pack(side="left", padx=8)
        ttk.Button(bar, text="ادج گروهی از اکسل…", command=lambda: DataCenterPage(app, "ops", op="ادج")).pack(side="left")
        ttk.Button(bar, text="حذف ردیف", command=self.remove).pack(side="right")
        n = len(edge_candidates(app))
        self.sug_btn = ttk.Button(bar, text="+ پیشنهادهای برنامه (%d عطر)" % n, command=self.add_suggestions)
        if n:
            self.sug_btn.pack(side="right", padx=8)
        self.sum = ttk.Label(bar, text="", style="App.TLabel")
        self.sum.pack(side="right", padx=12)
        fit_geometry(self, 1000, 560, 60, 40)
        self.ce.focus_set()
        if suggestions:
            self.add_suggestions()
        if prefill and prefill in self.perf:
            self.code.set(prefill)
            self.oe.focus_set()

    def add_suggestions(self):
        """perfumes whose edged stock is low but that have oil; amounts editable (double-click the grams)"""
        have = {ln["code"] for ln in self.lines}
        for c in edge_candidates(self.app):
            code = c["row"]["code"]
            if code not in have and c["oil"] > 0:
                self.lines.append({"code": code, "oil": c["oil"]})
        self.fill()

    def export(self):
        if not self.lines:
            return
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="لیست-ادج-%s.xlsx" % today_j().replace("/", "-"), filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "لیست ادج"
        ws.append(["لیست ادج — %s" % today_j()])
        ws.append(["✓", "کد", "عطر", "عملیات", "مقدار (اویل، گرم)", "الکل (گرم)", "جمع (گرم)"])
        for ln in sorted(self.lines, key=lambda ln: code_key(ln["code"])):
            r = self.perf[ln["code"]]
            ws.append(["☐", r["code"], ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), "ادج", ln["oil"],
                       round(ln["oil"] * r["ratio"], 1), round(ln["oil"] * (1 + r["ratio"]), 1)])
        _xl_style(ws, 2, 7, [5, 8, 40, 10, 16, 12, 12])
        ws.append([])
        ws.append(["", "", "کارگاه: اگر مقدار دیگری ادج شد عدد «مقدار» را عوض کنید؛ بعد این فایل را از «ادج گروهی از اکسل» وارد کنید."])
        ws.print_options.gridLines = True
        wb.save(p)
        L.open_path(p)

    def pending(self, code):
        return sum(ln["oil"] for ln in self.lines if ln["code"] == code)

    def show_info(self):
        r = self.perf.get(clean_code(self.code.get()))
        if not r:
            self.info.configure(text="کد پیدا نشد" if self.code.get().strip() else "", foreground=P["err"])
            return
        o = num(self.oil.get(), 0) or 0
        have = (r["oil"] or 0) - self.pending(r["code"])
        self.info.configure(text="%s  ·  اویل: %s گرم%s" % (
            ("%s %s" % (r["brand"] or "", r["name"] or "")).strip()[:40], fmt_g(have),
            ("  ·  ادج‌شده +%s گرم" % fmt_g(o * (1 + r["ratio"]))) if o else ""),
            foreground=P["err"] if o > have + 1e-9 else P["copper"])

    def add(self):
        code = clean_code(self.code.get())
        r = self.perf.get(code)
        if not r:
            self.ce.focus_set()
            return messagebox.showwarning(self.title(), "کد «%s» پیدا نشد." % self.code.get(), parent=self)
        o = num(self.oil.get())
        if not o or o <= 0:
            self.oe.focus_set()
            return
        self.lines.append({"code": code, "oil": o})
        self.code.set("")
        self.oil.set("")
        self.fill()
        self.ce.focus_set()

    def edit(self, iid, cname, v):
        self.lines[int(iid)]["oil"] = max(0.0, v)
        self.fill()

    def remove(self):
        for iid in sorted(self.tv.selection(), key=int, reverse=True):
            del self.lines[int(iid)]
        self.fill()

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        used = {}
        tot_o = tot_e = 0.0
        for i, ln in enumerate(self.lines):
            r = self.perf[ln["code"]]
            before_o = (r["oil"] or 0) - used.get(ln["code"], 0.0)
            before_e = (r["edged"] or 0) + used.get(ln["code"], 0.0) * (1 + r["ratio"])
            used[ln["code"]] = used.get(ln["code"], 0.0) + ln["oil"]
            add = ln["oil"] * (1 + r["ratio"])
            self.tv.insert("", "end", iid=str(i), tags=("neg",) if before_o - ln["oil"] < -1e-9 else (), values=(
                fmt_g(ln["oil"] * r["ratio"]), fmt_g(before_e + add), fmt_g(before_e), fmt_g(before_o - ln["oil"]),
                fmt_g(before_o), fmt_g(ln["oil"]), ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), ln["code"]))
            tot_o += ln["oil"]
            tot_e += add
        self.sum.configure(text="%d ردیف   ·   اویل: %s گرم   ·   ادج‌شده: +%s گرم" % (len(self.lines), fmt_g(tot_o), fmt_g(tot_e)))

    def apply(self):
        if not self.lines:
            return messagebox.showinfo(self.title(), "لیست خالی است.", parent=self)
        neg = [ln["code"] for ln in self.lines if (self.perf[ln["code"]]["oil"] or 0) - self.pending(ln["code"]) < -1e-9]
        if neg and not messagebox.askyesno(self.title(), "اویل این عطرها منفی می‌شود: %s\nباز هم ثبت شود؟" % "، ".join(sorted(set(neg))),
                                           parent=self):
            return
        with self.db.tx("ثبت ادج: " + "، ".join("%s (%s گرم)" % (ln["code"], fmt_g(ln["oil"])) for ln in self.lines[:15])) as con:
            b = self.app.new_batch(con, "edge", len(self.lines), note="ثبت ادج")
            for ln in self.lines:
                r = self.perf[ln["code"]]
                self.app.move(con, b, "edge", ln["code"], oil=-ln["oil"], edged=ln["oil"] * (1 + r["ratio"]),
                              note="نسبت الکل %s" % r["ratio"])
                edge_alcohol(self.db, con, b, ln["oil"], r["ratio"], "الکل ادج %s" % ln["code"])
        n = len(self.lines)
        self.destroy()
        self.app.refresh()
        self.app.toast("✓ ادج %d عطر ثبت شد" % n, self.app.last_batch())


# --------------------------------------------------------------------------- order planner (basket -> per-supplier orders)
class OrderPlanner(Page):
    """
    The order basket: add perfumes (or materials) by hand, by tags/filters, or from the app's suggestions;
    set quantities (one by one or for many at once); see what total stock will be after the order;
    everything is grouped by supplier; export one file / text per supplier; turn it into tracked orders.
    The basket is saved (shared through Google Drive) until it is ordered.
    """

    COLS = (("amount", "مبلغ", 90), ("price", "قیمت", 70), ("days", "کافی برای (روز)", 85), ("after", "کل بعد از سفارش", 105),
            ("qty", "مقدار سفارش", 90), ("sugg", "پیشنهاد برنامه", 85), ("daily", "مصرف روزانه", 75),
            ("now", "کل الان", 70), ("edged", "ادج‌شده", 65), ("name", "ساپلایر / عطر / کالا", 220), ("code", "کد", 50))

    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("سفارش به ساپلایرها")
        self.configure(bg=P["app"])
        self.transient(app)
        m = ttk.Frame(self, padding=12, style="App.TFrame")
        m.pack(fill="both", expand=True)
        # --- add bar
        top = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        top.pack(fill="x")
        f = ttk.Frame(top, padding=8)
        f.pack(fill="x")
        ttk.Label(f, text="افزودن:").pack(side="right")
        self.item = tk.StringVar()
        self.cb = ttk.Combobox(f, textvariable=self.item, width=38, justify="right")
        self.cb.pack(side="right", padx=4)
        self.cb.bind("<Return>", lambda e: self.qe.focus_set())
        Suggest(self.cb, self.item, lambda: self.labels, lambda lb: (self.item.set(lb), self.qe.focus_set()), width=480)
        ttk.Label(f, text="مقدار:").pack(side="right")
        self.qty = tk.StringVar()
        self.qe = ttk.Entry(f, textvariable=self.qty, width=7, justify="center")
        self.qe.pack(side="right", padx=4)
        self.qe.bind("<Return>", lambda e: self.add_one())
        ttk.Button(f, text="+", width=3, style="Accent.TButton", command=self.add_one).pack(side="right", padx=(0, 12))
        ttk.Separator(f, orient="vertical").pack(side="right", fill="y", padx=6)
        ttk.Button(f, text="انتخاب با تگ / فیلتر…", command=lambda: OrderPicker(self)).pack(side="right", padx=4)
        ttk.Button(f, text="افزودن پیشنهادهای برنامه", command=self.add_suggestions).pack(side="right", padx=4)
        ttk.Button(f, text="مواد اولیه‌ی کم", command=self.add_low_materials).pack(side="right", padx=4)
        ttk.Button(f, text="سفارش‌های در راه", command=lambda: OrdersWindow(app)).pack(side="left")
        # --- table
        self.tv = _card_tree(m, (), None)
        self.tv.configure(columns=[c for c, _, _ in self.COLS], show="tree headings", selectmode="extended")
        self.tv.heading("#0", text="")
        self.tv.column("#0", width=34, minwidth=34, stretch=False, anchor="e")
        for c, h, w in self.COLS:
            self.tv.heading(c, text=h)
            self.tv.column(c, width=w, anchor="e" if c == "name" else "center", stretch=c == "name")
        self.tv.tag_configure("sup", background=P["cream2"], font=app.F["head"])
        self.tv.tag_configure("zero", foreground="#A89E94")
        self.tv.tag_configure("short", foreground=P["err"])
        if not app.can("prices"):
            self.tv["displaycolumns"] = [c for c, _, _ in self.COLS if c not in ("amount", "price")]
        ed = TreeEditMixin()
        ed.make_editable(self.tv, ("qty",), self.edit_qty)
        self.tv.bind("<Button-3>", self.menu)
        self.tv.bind("<Delete>", lambda e: self.remove())
        # --- bottom
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(8, 0))
        ttk.Label(bar, text="مقدار برای انتخاب‌شده‌ها:", style="App.TLabel").pack(side="right")
        self.bulk = tk.StringVar(value="500")
        ttk.Entry(bar, textvariable=self.bulk, width=7, justify="center").pack(side="right", padx=4)
        ttk.Button(bar, text="اعمال", command=self.apply_bulk).pack(side="right")
        ttk.Button(bar, text="= پیشنهاد برنامه", command=self.apply_suggest).pack(side="right", padx=4)
        ttk.Button(bar, text="تغییر ساپلایر…", command=self.change_supplier).pack(side="right", padx=(12, 4))
        ttk.Button(bar, text="حذف از سبد", command=self.remove).pack(side="right", padx=4)
        bar2 = ttk.Frame(m, style="App.TFrame")
        bar2.pack(fill="x", pady=(8, 0))
        ttk.Button(bar2, text="ثبت سفارش‌ها (در راه)", style="Accent.TButton", command=self.place_orders).pack(side="left")
        ttk.Button(bar2, text="خروجی اکسل (هر ساپلایر جدا)", command=self.export).pack(side="left", padx=8)
        ttk.Button(bar2, text="کپی متن برای ساپلایر انتخاب‌شده", command=self.copy_text).pack(side="left")
        ttk.Button(bar2, text="خالی کردن سبد", command=self.clear).pack(side="left", padx=8)
        self.sum = ttk.Label(bar2, text="", style="App.TLabel")
        self.sum.pack(side="right")
        ttk.Label(m, text="دوبار کلیک روی «مقدار سفارش» برای تغییر (Enter ردیف بعد). چند ردیف را با Ctrl/Shift انتخاب کنید و "
                          "مقدار یا ساپلایر را یکجا عوض کنید. «کل بعد از سفارش» = ادج‌شده + (اویل + سفارش) × (۱ + نسبت الکل). "
                          "سبد ذخیره می‌ماند تا سفارش را ثبت کنید.", style="App.TLabel", foreground=P["muted"],
                  wraplength=1100, justify="right").pack(anchor="e", pady=(4, 0))
        self.build_items()
        self.fill()
        fit_geometry(self, 1280, 740, 20, 10)

    # ------------------------------------------------------------ data
    def build_items(self):
        self.perf = {r["code"]: r for r in self.app.rows}
        self.mats = {m_["id"]: m_ for m_ in material_rows(self.db)}
        self.items = LabelMap()
        for r in sorted(self.app.rows, key=lambda r: code_key(r["code"])):
            if r["active"]:
                self.items[item_label(r)] = r["code"]
        for mm in self.mats.values():
            if mm["active"]:
                self.items["ماده: %s" % mm["name"]] = "M:" + mm["id"]
        self.labels = list(self.items)
        self.cb.configure(values=self.labels[:300])
        self.sups = {r["id"]: r for r in self.db.q("SELECT * FROM suppliers")}

    def lines(self):
        return self.db.q("SELECT * FROM draft_lines ORDER BY added, item")

    def info(self, ln):
        """computed numbers for a basket line"""
        it, q = ln["item"], ln["qty"] or 0
        if it.startswith("M:"):
            mm = self.mats.get(it[2:])
            if not mm:
                return None
            price = mm["prices"][-1]["price"] if mm["prices"] else None
            return dict(code="", name="ماده: %s" % mm["name"], unit=mm["unit"] or "", edged=None, now=mm["stock"] or 0,
                        daily=None, sugg=None, after=(mm["stock"] or 0) + q + (mm["on_order"] or 0), days=None, price=price,
                        amount=price * q if price and q else None, sup=ln["supplier_id"] or mm["supplier_id"] or "")
        r = self.perf.get(it)
        if not r:
            return None
        k = 1 + r["ratio"]
        after = (r["edged"] or 0) + ((r["oil"] or 0) + r["on_order"] + q) * k
        price = r["prices"][-1]["price"] if r["prices"] else None
        return dict(code=r["code"], name=("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), unit="گرم",
                    edged=r["edged"] or 0, now=r["potential"] + r["on_order"] * k, daily=r["daily"], sugg=r["suggest"],
                    after=after, days=(after / r["daily"]) if r["daily"] > 0 else None, price=price,
                    amount=price * q if price and q else None, sup=ln["supplier_id"] or r["supplier_id"] or "")

    def grouped(self):
        self.sups = {r["id"]: r for r in self.db.q("SELECT * FROM suppliers")}
        g = {}
        for ln in self.lines():
            inf = self.info(ln)
            if inf:
                g.setdefault(inf["sup"], []).append((ln, inf))
        return sorted(g.items(), key=lambda kv: (kv[0] == "", self.sup_name(kv[0])))

    def sup_name(self, sid):
        return self.sups[sid]["name"] if sid in self.sups else "— بدون ساپلایر —"

    # ------------------------------------------------------------ table
    def fill(self):
        open_state = {iid: self.tv.item(iid, "open") for iid in self.tv.get_children()}
        sel = self.tv.selection()
        self.tv.delete(*self.tv.get_children())
        n = tot_q = tot_amt = 0.0
        groups = self.grouped()
        for sid, rows in groups:
            sq = sum(ln["qty"] or 0 for ln, inf in rows if inf["unit"] == "گرم")
            samt = sum(inf["amount"] or 0 for _, inf in rows)
            pid = "s:" + (sid or "-")
            self.tv.insert("", "end", iid=pid, open=open_state.get(pid, True), tags=("sup",),
                           values=(fmt_money(samt) if samt else "", "", "", "", ("%s گرم" % fmt_g(sq)) if sq else "", "", "", "",
                                   "", "%s   (%d قلم)" % (self.sup_name(sid), len(rows)), ""))
            for ln, inf in sorted(rows, key=lambda x: code_key(x[1]["code"] or "zz")):
                q = ln["qty"] or 0
                tags = ("zero",) if not q else (("short",) if inf["days"] is not None and inf["days"] < 14 else ())
                self.tv.insert(pid, "end", iid=ln["item"], tags=tags, values=(
                    fmt_money(inf["amount"]) if inf["amount"] else "", fmt_money(inf["price"]) if inf["price"] else "",
                    ("%d" % inf["days"]) if inf["days"] is not None else "—", fmt_g(inf["after"]),
                    ("%s %s" % (fmt_g(q), "" if inf["unit"] == "گرم" else inf["unit"])).strip() if q else "—",
                    fmt_g(inf["sugg"]) if inf["sugg"] else "—", fmt_g(inf["daily"]) if inf["daily"] else "—",
                    fmt_g(inf["now"]), fmt_g(inf["edged"]) if inf["edged"] is not None else "", inf["name"], inf["code"]))
                n += 1
                tot_q += q if inf["unit"] == "گرم" else 0
                tot_amt += inf["amount"] or 0
        for s in sel:
            if self.tv.exists(s):
                self.tv.selection_add(s)
        self.sum.configure(text="%d قلم   ·   %d ساپلایر   ·   %s گرم اویل" % (n, len(groups), fmt_g(tot_q)) +
                           ("   ·   مبلغ تقریبی %s" % fmt_money(tot_amt) if self.app.can("prices") else ""))

    def selected_items(self):
        out = []
        for iid in self.tv.selection():
            if iid.startswith("s:"):
                out += list(self.tv.get_children(iid))
            else:
                out.append(iid)
        return list(dict.fromkeys(out))

    # ------------------------------------------------------------ add
    def filt(self, e):
        if e.keysym in ("Up", "Down", "Return", "Escape"):
            return
        t = L.norm_search(self.item.get())
        self.cb.configure(values=Suggest.rank(self.labels, self.item.get(), 300) if t else self.labels[:300])

    def add_items(self, pairs, desc):
        """pairs: [(item, qty or None)]; existing lines keep their quantity unless a new one is given"""
        have = {ln["item"]: ln for ln in self.lines()}
        with self.db.tx(desc) as con:
            for it, q in pairs:
                if it in have:
                    if q is not None:
                        con.execute("UPDATE draft_lines SET qty=? WHERE item=?", (q, it))
                else:
                    con.execute("INSERT INTO draft_lines(item, qty, supplier_id, note, added) VALUES(?,?,?,?,?)",
                                (it, q or 0, None, "", now_iso()))
        self.fill()

    def add_one(self):
        lb = self.item.get()
        it = self.items.get(lb)
        if not it:
            c = typed_code(lb)
            it = c if c in self.perf else None
        if not it:
            return messagebox.showwarning(self.title(), "از لیست انتخاب کنید (کد یا اسم را تایپ کنید).", parent=self)
        q = num(self.qty.get())
        self.add_items([(it, q)], "سبد سفارش: افزودن %s" % lb[:40])
        self.item.set("")
        self.qty.set("")
        self.cb.focus_set()

    def add_suggestions(self):
        rows = [r for r in self.app.rows if r["active"] and r["suggest"] > 0]
        if not rows:
            return messagebox.showinfo(self.title(), "برنامه الان برای هیچ عطری پیشنهاد سفارش ندارد.", parent=self)
        self.add_items([(r["code"], r["suggest"]) for r in rows], "سبد سفارش: %d پیشنهاد برنامه" % len(rows))

    def add_low_materials(self):
        mats = [mm for mm in self.mats.values() if mm["active"] and mm["is_low"]]
        if not mats:
            return messagebox.showinfo(self.title(), "ماده‌ی اولیه‌ی کم نیست.", parent=self)
        self.add_items([("M:" + mm["id"], max(0.0, (mm["low"] or 0) * 2 - (mm["stock"] or 0)) or None) for mm in mats],
                       "سبد سفارش: %d ماده‌ی اولیه‌ی کم" % len(mats))

    # ------------------------------------------------------------ edit
    def edit_qty(self, iid, cname, v):
        if iid.startswith("s:"):
            return
        with self.db.tx("سبد سفارش: مقدار %s = %s" % (iid, fmt_g(v))) as con:
            con.execute("UPDATE draft_lines SET qty=? WHERE item=?", (max(0.0, v), iid))
        self.fill()

    def apply_bulk(self):
        its = self.selected_items()
        v = num(self.bulk.get())
        if not its or v is None:
            return messagebox.showinfo(self.title(), "چند ردیف (یا یک ساپلایر) را انتخاب کنید و مقدار را بنویسید.", parent=self)
        with self.db.tx("سبد سفارش: مقدار %s برای %d قلم" % (fmt_g(v), len(its))) as con:
            for it in its:
                con.execute("UPDATE draft_lines SET qty=? WHERE item=?", (max(0.0, v), it))
        self.fill()

    def apply_suggest(self):
        its = self.selected_items()
        if not its:
            return
        with self.db.tx("سبد سفارش: مقدار = پیشنهاد برنامه برای %d قلم" % len(its)) as con:
            for it in its:
                r = self.perf.get(it)
                if r:
                    con.execute("UPDATE draft_lines SET qty=? WHERE item=?", (r["suggest"] or 0, it))
        self.fill()

    def change_supplier(self, its=None):
        its = its or self.selected_items()
        if not its:
            return messagebox.showinfo(self.title(), "اول ردیف‌ها را انتخاب کنید.", parent=self)
        d = Dialog(self.app, "تغییر ساپلایر")
        names = sorted(x["name"] for x in self.sups.values())
        v = tk.StringVar()
        d.row("ساپلایر:", ttk.Combobox(d.body, textvariable=v, values=names, width=28, justify="right"),
              "اسم جدید بنویسید تا ساپلایر جدید ساخته شود")
        keep = tk.BooleanVar(value=True)
        ttk.Checkbutton(d.body, text="ساپلایر همیشگی این عطرها هم همین شود", variable=keep).grid(row=d.r, column=0, columnspan=2, sticky="e")
        d.r += 1

        def ok():
            name = v.get().strip()
            if not name:
                return d.err("ساپلایر را انتخاب کنید.")
            with self.db.tx("سبد سفارش: ساپلایر «%s» برای %d قلم" % (name, len(its))) as con:
                sid = supplier_id(con, name)
                for it in its:
                    con.execute("UPDATE draft_lines SET supplier_id=? WHERE item=?", (sid, it))
                    if keep.get():
                        if it.startswith("M:"):
                            con.execute("UPDATE materials SET supplier_id=? WHERE id=?", (sid, it[2:]))
                        else:
                            con.execute("UPDATE perfumes SET supplier_id=? WHERE code=?", (sid, it))
            d.destroy()
            self.app.refresh()
            self.build_items()
            self.fill()
        d.buttons("اعمال", ok)
        d.place()

    def remove(self):
        its = self.selected_items()
        if not its:
            return
        with self.db.tx("سبد سفارش: حذف %d قلم" % len(its)) as con:
            for it in its:
                con.execute("DELETE FROM draft_lines WHERE item=?", (it,))
        self.fill()

    def clear(self):
        if self.lines() and messagebox.askyesno(self.title(), "سبد سفارش خالی شود؟", parent=self):
            with self.db.tx("خالی کردن سبد سفارش") as con:
                con.execute("DELETE FROM draft_lines")
            self.fill()

    def menu(self, e):
        iid = self.tv.identify_row(e.y)
        if not iid:
            return
        if iid not in self.tv.selection():
            self.tv.selection_set(iid)
        mn = tk.Menu(self, tearoff=0, font=self.app.F["base"])
        mn.add_command(label="مقدار = پیشنهاد برنامه", command=self.apply_suggest)
        mn.add_command(label="مقدار = %s" % self.bulk.get(), command=self.apply_bulk)
        mn.add_command(label="تغییر ساپلایر…", command=self.change_supplier)
        mn.add_separator()
        mn.add_command(label="حذف از سبد", command=self.remove)
        try:
            mn.tk_popup(e.x_root, e.y_root)
        finally:
            mn.grab_release()

    # ------------------------------------------------------------ output
    def supplier_of_selection(self):
        s = self.tv.selection()
        if not s:
            return None
        iid = s[0]
        if not iid.startswith("s:"):
            iid = self.tv.parent(iid)
        return iid[2:] if iid[2:] != "-" else ""

    def copy_text(self):
        sid = self.supplier_of_selection()
        if sid is None:
            return messagebox.showinfo(self.title(), "یک ساپلایر (یا یکی از ردیف‌هایش) را انتخاب کنید.", parent=self)
        rows = dict(self.grouped()).get(sid, [])
        rows = [(ln, inf) for ln, inf in rows if ln["qty"]]
        if not rows:
            return messagebox.showinfo(self.title(), "برای این ساپلایر مقداری وارد نشده است.", parent=self)
        out = ["سلام، سفارش عطر حال — %s" % today_j(), ""]
        for ln, inf in sorted(rows, key=lambda x: code_key(x[1]["code"] or "zz")):
            out.append("• %s%s : %s %s" % (inf["name"], (" (کد %s)" % inf["code"]) if inf["code"] else "", fmt_g(ln["qty"]),
                                           inf["unit"]))
        out += ["", "ممنون"]
        self.clipboard_clear()
        self.clipboard_append("\n".join(out))
        self.app.toast("✓ متن سفارش «%s» کپی شد (%d قلم)؛ در تلگرام / واتساپ Paste کنید" % (
            self.sup_name(sid), len(rows)))

    def export(self):
        groups = [(sid, [(ln, inf) for ln, inf in rows if ln["qty"]]) for sid, rows in self.grouped()]
        groups = [(sid, rows) for sid, rows in groups if rows]
        if not groups:
            return messagebox.showinfo(self.title(), "هیچ ردیفی مقدار سفارش ندارد.", parent=self)
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="سفارش-ساپلایرها-%s.xlsx" % today_j().replace("/", "-"),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        from openpyxl.styles import Font
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "خلاصه"
        ws.append(["سفارش به ساپلایرها — %s" % today_j()])
        ws["A1"].font = Font(bold=True, size=12)
        ws.append(["ساپلایر", "تلفن / تماس", "تعداد قلم", "جمع اویل (گرم)", "مبلغ تقریبی"])
        if not self.app.can("prices"):
            groups = [(sid, [(ln, dict(inf, price=None, amount=None)) for ln, inf in rows]) for sid, rows in groups]
        for sid, rows in groups:
            sp = self.sups.get(sid)
            ws.append([self.sup_name(sid), ((sp["phone"] or "") + " " + (sp["contact"] or "")).strip() if sp else "", len(rows),
                       sum(ln["qty"] or 0 for ln, inf in rows if inf["unit"] == "گرم"), sum(inf["amount"] or 0 for _, inf in rows) or None])
        _xl_style(ws, 2, 5, [24, 24, 10, 16, 16])
        head = ["کد", "عطر / کالا", "مقدار سفارش", "واحد", "قیمت", "مبلغ", "ادج‌شده الان", "کل الان", "کل بعد از سفارش",
                "مصرف روزانه", "کافی برای (روز)"]
        for sid, rows in groups:
            title = re.sub(r"[\\/*?:\[\]]", "", self.sup_name(sid))[:28] or "ساپلایر"
            w = wb.create_sheet(title)
            w.append(["سفارش برای: %s — %s" % (self.sup_name(sid), today_j())])
            w["A1"].font = Font(bold=True, size=12)
            w.append(head)
            for ln, inf in sorted(rows, key=lambda x: code_key(x[1]["code"] or "zz")):
                w.append([inf["code"], inf["name"], ln["qty"] or 0, inf["unit"], inf["price"], inf["amount"],
                          round(inf["edged"], 1) if inf["edged"] is not None else None, round(inf["now"], 1),
                          round(inf["after"], 1), round(inf["daily"], 1) if inf["daily"] else None,
                          int(inf["days"]) if inf["days"] is not None else None])
            n = w.max_row
            w.append(["", "جمع", "=SUM(C3:C%d)" % n, "", "", "=SUM(F3:F%d)" % n])
            _xl_style(w, 2, len(head), [8, 34, 12, 7, 11, 13, 12, 11, 15, 11, 13])
            w.print_options.gridLines = True
        wb.save(p)
        L.open_path(p)

    def place_orders(self):
        groups = [(sid, [(ln, inf) for ln, inf in rows if ln["qty"]]) for sid, rows in self.grouped()]
        groups = [(sid, rows) for sid, rows in groups if rows]
        if not groups:
            return messagebox.showinfo(self.title(), "هیچ ردیفی مقدار ندارد.", parent=self)
        zero = sum(1 for _, rows in self.grouped() for ln, _ in rows if not ln["qty"])
        if not messagebox.askyesno(self.title(), "%d سفارش ثبت شود (%s)؟\nبعد از ثبت، این مقدارها «در راه» حساب می‌شوند و از سبد "
                                                 "برداشته می‌شوند.%s" % (len(groups), "، ".join(self.sup_name(s) for s, _ in groups),
                                                                         ("\n(%d ردیف بدون مقدار در سبد می‌ماند)" % zero) if zero else ""),
                                   parent=self):
            return
        with self.db.tx("ثبت %d سفارش خرید از سبد: %s" % (len(groups), "، ".join(self.sup_name(s) for s, _ in groups))) as con:
            for sid, rows in groups:
                oid = new_id()
                con.execute("INSERT INTO orders(id, ts, supplier_id, status) VALUES(?,?,?, 'open')", (oid, now_iso(), sid or None))
                for ln, inf in rows:
                    con.execute("INSERT INTO order_lines(id, order_id, item, qty, price) VALUES(?,?,?,?,?)",
                                (new_id(), oid, ln["item"], ln["qty"], inf["price"]))
                    con.execute("DELETE FROM draft_lines WHERE item=?", (ln["item"],))
        self.app.refresh()
        self.build_items()
        self.fill()
        if messagebox.askyesno(self.title(), "سفارش‌ها ثبت شدند و «در راه» هستند.\nپنجره‌ی «سفارش‌های در راه» باز شود؟", parent=self):
            OrdersWindow(self.app)


class OrderPicker(tk.Toplevel):
    """choose perfumes for the basket by tags / supplier / condition, with check boxes"""

    def __init__(self, planner):
        super().__init__(planner)
        self.pl, self.app, self.db = planner, planner.app, planner.db
        self.title("انتخاب عطرها برای سفارش")
        self.configure(bg=P["app"])
        self.transient(planner)
        m = ttk.Frame(self, padding=12, style="App.TFrame")
        m.pack(fill="both", expand=True)
        tf = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        tf.pack(fill="x")
        ti = ttk.Frame(tf, padding=8)
        ti.pack(fill="x")
        ttk.Label(ti, text="تگ‌ها (هر کدام که تیک بخورد):").grid(row=0, column=9, sticky="ne")
        self.tagv = {}
        tags = self.db.q("SELECT * FROM tags ORDER BY name")
        st = ttk.Style(self)
        for i, t in enumerate(tags):
            v = tk.BooleanVar()
            self.tagv[t["name"]] = v
            sn = "P%s.TCheckbutton" % t["id"]
            st.configure(sn, foreground=tag_color(t))
            ttk.Checkbutton(ti, text=t["name"], variable=v, style=sn, command=self.fill).grid(row=i // 4, column=8 - i % 4, sticky="e", padx=6)
        r2 = ttk.Frame(m, style="App.TFrame")
        r2.pack(fill="x", pady=(8, 0))
        ttk.Label(r2, text="ساپلایر:", style="App.TLabel").pack(side="right")
        self.sup = tk.StringVar(value="همه")
        cb = ttk.Combobox(r2, textvariable=self.sup, state="readonly", width=14, justify="right",
                          values=["همه", "بدون ساپلایر"] + [x["name"] for x in self.db.q("SELECT name FROM suppliers ORDER BY name")])
        cb.pack(side="right", padx=(4, 12))
        cb.bind("<<ComboboxSelected>>", lambda e: self.fill())
        ttk.Label(r2, text="شرط:", style="App.TLabel").pack(side="right")
        self.cond = tk.StringVar(value="همه")
        cb2 = ttk.Combobox(r2, textvariable=self.cond, state="readonly", width=22, justify="right",
                           values=["همه", "پیشنهاد سفارش دارد", "کمتر از N روز موجودی", "کل کمتر از N گرم", "فروش داشته"])
        cb2.pack(side="right", padx=4)
        cb2.bind("<<ComboboxSelected>>", lambda e: self.fill())
        self.n = tk.StringVar(value="30")
        ne = ttk.Entry(r2, textvariable=self.n, width=6, justify="center")
        ne.pack(side="right", padx=4)
        ne.bind("<KeyRelease>", lambda e: self.fill())
        ttk.Label(r2, text="جستجو:", style="App.TLabel").pack(side="right", padx=(12, 0))
        self.q = tk.StringVar()
        qe = ttk.Entry(r2, textvariable=self.q, width=16, justify="right")
        qe.pack(side="right", padx=4)
        qe.bind("<KeyRelease>", lambda e: self.fill())
        self.tv = _card_tree(m, (("sugg", "پیشنهاد", 80), ("days", "روز تا اتمام", 85), ("now", "کل الان", 80), ("sup", "ساپلایر", 110),
                                 ("tags", "تگ‌ها", 170), ("name", "عطر", 240), ("code", "کد", 56), ("on", "✓", 34)), None,
                             anchors={"name": "e", "tags": "e", "sup": "e"}, stretch=("name",))
        self.tv.bind("<Double-1>", lambda e: self.toggle(self.tv.identify_row(e.y)))
        self.tv.bind("<space>", lambda e: [self.toggle(i, refill=False) for i in self.tv.selection()] and self.fill())
        self.checked = set()
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(8, 0))
        ttk.Button(bar, text="انتخاب همه‌ی لیست", command=lambda: self.all(True)).pack(side="right")
        ttk.Button(bar, text="هیچ‌کدام", command=lambda: self.all(False)).pack(side="right", padx=6)
        ttk.Label(bar, text="مقدار:", style="App.TLabel").pack(side="right", padx=(16, 0))
        self.qmode = tk.StringVar(value="پیشنهاد برنامه")
        ttk.Combobox(bar, textvariable=self.qmode, values=["پیشنهاد برنامه", "خالی (بعداً)", "مقدار ثابت:"], state="readonly",
                     width=14, justify="right").pack(side="right", padx=4)
        self.fixed = tk.StringVar(value="500")
        ttk.Entry(bar, textvariable=self.fixed, width=6, justify="center").pack(side="right")
        ttk.Button(bar, text="افزودن به سبد", style="Accent.TButton", command=self.add).pack(side="left")
        self.cnt = ttk.Label(bar, text="", style="App.TLabel")
        self.cnt.pack(side="left", padx=10)
        self.fill()
        fit_geometry(self, 1050, 640, 80, 40)

    def rows(self):
        want = {n for n, v in self.tagv.items() if v.get()}
        t = L.norm_search(self.q.get()) if self.q.get().strip() else ""
        c, n = self.cond.get(), num(self.n.get(), 0) or 0
        out = []
        for r in sorted(self.app.rows, key=lambda r: code_key(r["code"])):
            if not r["active"]:
                continue
            if want and not want & {x["name"] for x in r["tags"]}:
                continue
            s = self.sup.get()
            if s == "بدون ساپلایر" and r["supplier"]:
                continue
            if s not in ("همه", "بدون ساپلایر") and r["supplier"] != s:
                continue
            if t and not search_hit(t, r, notes=False):
                continue
            if c == "پیشنهاد سفارش دارد" and not r["suggest"] > 0:
                continue
            if c == "کمتر از N روز موجودی" and not (r["days_left"] is not None and r["days_left"] < n):
                continue
            if c == "کل کمتر از N گرم" and not r["potential"] < n:
                continue
            if c == "فروش داشته" and not r["sold"] > 0:
                continue
            out.append(r)
        return out

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        rows = self.rows()
        for r in rows:
            self.tv.insert("", "end", iid=r["code"], values=(fmt_g(r["suggest"]) if r["suggest"] else "—",
                                                             ("%d" % r["days_left"]) if r["days_left"] is not None else "—",
                                                             fmt_g(r["potential"]), r["supplier"], "، ".join(x["name"] for x in r["tags"]),
                                                             ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), r["code"],
                                                             "✓" if r["code"] in self.checked else ""))
        self.cnt.configure(text="%d عطر در لیست · %d انتخاب شده" % (len(rows), len(self.checked)))

    def toggle(self, iid, refill=True):
        if not iid:
            return
        self.checked.symmetric_difference_update({iid})
        if refill:
            self.fill()

    def all(self, on):
        codes = {r["code"] for r in self.rows()}
        if on:
            self.checked |= codes
        else:
            self.checked -= codes
        self.fill()

    def add(self):
        if not self.checked:
            return messagebox.showinfo(self.title(), "عطرها را تیک بزنید (دوبار کلیک یا «انتخاب همه‌ی لیست»).", parent=self)
        mode = self.qmode.get()
        perf = {r["code"]: r for r in self.app.rows}
        pairs = []
        for c in sorted(self.checked, key=code_key):
            if mode == "پیشنهاد برنامه":
                q = perf[c]["suggest"] or None
            elif mode.startswith("مقدار ثابت"):
                q = num(self.fixed.get())
            else:
                q = None
            pairs.append((c, q))
        self.pl.add_items(pairs, "سبد سفارش: %d عطر از انتخاب با تگ/فیلتر" % len(pairs))
        self.destroy()


# --------------------------------------------------------------------------- edge plan
class EdgePlanWindow(Page):
    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("پیشنهاد ادج")
        self.configure(bg=P["app"])
        self.transient(app)
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        st = self.db.settings
        ttk.Label(m, text="عطرهایی که ادج‌شده‌شان کمتر از %s گرم است و اویل دارند. مقدار پیشنهادی آن‌ها را تا حدود %s گرم "
                          "(یا یک هفته فروش) می‌رساند. اعداد از «تنظیمات» قابل تغییرند." % (fmt_g(st["edge_trigger"]), fmt_g(st["edge_target"])),
                  style="App.TLabel", wraplength=900, justify="right").pack(anchor="e")
        self.cands = {c["row"]["code"]: c for c in edge_candidates(app)}
        for c in self.cands.values():
            c["on"] = True
        self.tv = _card_tree(m, (("alc", "الکل", 80), ("after", "ادج‌شده بعد", 100), ("oil", "اویل برای ادج", 110),
                                 ("have", "اویل موجود", 90), ("edged", "ادج‌شده فعلی", 100), ("name", "عطر", 280),
                                 ("code", "کد", 60), ("on", "✓", 40)), None, height=18, anchors={"name": "e"}, stretch=("name",))
        ed = TreeEditMixin()
        ed.make_editable(self.tv, ("oil",), self.edit)
        self.tv.bind("<space>", lambda e: self.toggle())
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(10, 0))
        ttk.Button(bar, text="ادج انتخاب‌شده‌ها", style="Accent.TButton", command=self.apply).pack(side="left")
        ttk.Button(bar, text="لیست برای کارگاه (اکسل / چاپ)", command=self.export).pack(side="left", padx=8)
        ttk.Button(bar, text="انتخاب / حذف (Space)", command=self.toggle).pack(side="right")
        self.sum = ttk.Label(m, text="", style="App.TLabel")
        self.sum.pack(anchor="e", pady=(6, 0))
        self.fill()
        fit_geometry(self, 1000, 640, 60, 30)

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        n, g = 0, 0.0
        for code in sorted(self.cands, key=code_key):
            c = self.cands[code]
            r = c["row"]
            after = (r["edged"] or 0) + c["oil"] * (1 + r["ratio"])
            self.tv.insert("", "end", iid=code, values=(fmt_g(c["oil"] * r["ratio"]), fmt_g(after), fmt_g(c["oil"]),
                                                        fmt_g(r["oil"]), fmt_g(r["edged"]),
                                                        ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), code,
                                                        "✓" if c["on"] else ""))
            if c["on"]:
                n += 1
                g += c["oil"]
        a = alcohol_material(self.db)
        self.sum.configure(text="%d عطر انتخاب شده   ·   اویل: %s گرم   ·   الکل لازم: حدود %s گرم%s" % (
            n, fmt_g(g), fmt_g(sum(c["oil"] * c["row"]["ratio"] for c in self.cands.values() if c["on"])),
            "" if a else "   (برای کم شدن خودکار الکل، آن را در «مواد اولیه» تعریف و تیک «الکل» را بزنید)"))

    def toggle(self):
        for iid in self.tv.selection():
            self.cands[iid]["on"] = not self.cands[iid]["on"]
        sel = self.tv.selection()
        self.fill()
        for s in sel:
            self.tv.selection_add(s)

    def edit(self, iid, cname, v):
        r = self.cands[iid]["row"]
        self.cands[iid]["oil"] = max(0.0, min(v, max(r["oil"] or 0, 0)))
        self.fill()

    def chosen(self):
        return [c for c in self.cands.values() if c["on"] and c["oil"] > 0]

    def apply(self):
        ch = self.chosen()
        if not ch:
            return
        if not messagebox.askyesno(self.title(), "%d عطر ادج شود؟" % len(ch), parent=self):
            return
        with self.db.tx("ادج گروهی %d عطر: %s" % (len(ch), "، ".join("%s (%s گرم)" % (c["row"]["code"], fmt_g(c["oil"])) for c in ch[:15]))) as con:
            b = self.app.new_batch(con, "edge_plan", len(ch), note="ادج گروهی")
            for c in ch:
                r = c["row"]
                self.app.move(con, b, "edge", r["code"], oil=-c["oil"], edged=c["oil"] * (1 + r["ratio"]),
                              note="ادج گروهی، نسبت الکل %s" % r["ratio"])
                edge_alcohol(self.db, con, b, c["oil"], r["ratio"], "الکل ادج %s" % r["code"])
        self.destroy()
        self.app.refresh()
        self.app.toast("✓ %d عطر ادج شد" % len(ch), self.app.last_batch())

    def export(self):
        ch = self.chosen()
        if not ch:
            return
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="لیست-ادج-%s.xlsx" % today_j().replace("/", "-"), filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "لیست ادج"
        ws.append(["لیست ادج — %s" % today_j()])
        ws.append(["✓", "کد", "عطر", "اویل (گرم)", "الکل (گرم)", "جمع (گرم)"])
        for c in sorted(ch, key=lambda c: code_key(c["row"]["code"])):
            r = c["row"]
            ws.append(["☐", r["code"], ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), c["oil"],
                       round(c["oil"] * r["ratio"], 1), round(c["oil"] * (1 + r["ratio"]), 1)])
        _xl_style(ws, 2, 6, [5, 8, 40, 12, 12, 12])
        ws.page_setup.orientation = "portrait"
        ws.print_options.gridLines = True
        wb.save(p)
        L.open_path(p)


# --------------------------------------------------------------------------- stock count
class CountWindow(Page):
    """quick stock-taking: type the counted grams row by row, save everything as one adjustment"""

    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("انبارگردانی")
        self.configure(bg=P["app"])
        self.transient(app)
        self.counted = {}       # code -> {"oil": v, "edged": v}
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        fb = ttk.Frame(m, style="App.TFrame")
        fb.pack(fill="x")
        ttk.Label(fb, text="جستجو:", style="App.TLabel").pack(side="right")
        self.f = tk.StringVar()
        e = ttk.Entry(fb, textvariable=self.f, width=22, justify="right")
        e.pack(side="right", padx=(4, 12))
        e.bind("<KeyRelease>", lambda ev: self.fill())
        ttk.Label(fb, text="ساپلایر:", style="App.TLabel").pack(side="right")
        self.fs = tk.StringVar(value="همه")
        cb = ttk.Combobox(fb, textvariable=self.fs, state="readonly", width=14, justify="right",
                          values=["همه"] + [x["name"] for x in self.db.q("SELECT name FROM suppliers ORDER BY name")])
        cb.pack(side="right", padx=(4, 12))
        cb.bind("<<ComboboxSelected>>", lambda ev: self.fill())
        self.only = tk.BooleanVar()
        ttk.Checkbutton(fb, text="فقط شمارش‌شده‌ها", variable=self.only, command=self.fill).pack(side="right")
        ttk.Label(m, text="دوبار کلیک روی ستون «شمارش» (یا Enter) و عدد را بنویسید؛ Enter می‌رود ردیف بعد. "
                          "خالی = شمرده نشده (تغییری نمی‌کند).", style="App.TLabel", foreground=P["muted"]).pack(anchor="e", pady=(6, 0))
        self.tv = _card_tree(m, (("dedged", "اختلاف", 70), ("cedged", "ادج‌شده: شمارش", 120), ("edged", "ادج‌شده: برنامه", 110),
                                 ("doil", "اختلاف", 70), ("coil", "اویل: شمارش", 110), ("oil", "اویل: برنامه", 100),
                                 ("name", "عطر", 260), ("code", "کد", 60)), None, height=20, anchors={"name": "e"}, stretch=("name",))
        self.tv.tag_configure("done", background=P["ok_bg"])
        ed = TreeEditMixin()
        ed.make_editable(self.tv, ("coil", "cedged"), self.edit)
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(10, 0))
        ttk.Button(bar, text="ثبت انبارگردانی", style="Accent.TButton", command=self.apply).pack(side="left")
        ttk.Button(bar, text="برگه‌ی شمارش (اکسل)", command=self.sheet).pack(side="left", padx=8)
        ttk.Button(bar, text="انبارگردانی با اکسل…", command=lambda: DataCenterPage(app, "count")).pack(side="left")
        self.sum = ttk.Label(bar, text="", style="App.TLabel")
        self.sum.pack(side="right")
        self.fill()
        fit_geometry(self, 1050, 700, 40, 20)

    def rows(self):
        t = L.norm_search(self.f.get()) if self.f.get().strip() else ""
        out = []
        for r in sorted(self.app.rows, key=lambda r: code_key(r["code"])):
            if not r["active"]:
                continue
            if self.fs.get() != "همه" and r["supplier"] != self.fs.get():
                continue
            if t and not search_hit(t, r, notes=False):
                continue
            if self.only.get() and r["code"] not in self.counted:
                continue
            out.append(r)
        return out

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        for r in self.rows():
            c = self.counted.get(r["code"], {})
            co, ce = c.get("oil"), c.get("edged")
            do = (co - (r["oil"] or 0)) if co is not None else None
            de = (ce - (r["edged"] or 0)) if ce is not None else None
            self.tv.insert("", "end", iid=r["code"], tags=("done",) if c else (), values=(
                ("%+.0f" % de) if de else "", fmt_g(ce) if ce is not None else "", fmt_g(r["edged"]),
                ("%+.0f" % do) if do else "", fmt_g(co) if co is not None else "", fmt_g(r["oil"]),
                ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), r["code"]))
        ch = sum(1 for c, v in self.counted.items() if v)
        self.sum.configure(text="%d عطر شمرده شده" % ch)

    def edit(self, iid, cname, v):
        self.counted.setdefault(iid, {})["oil" if cname == "coil" else "edged"] = v
        sel = iid
        self.fill()
        if self.tv.exists(sel):
            self.tv.selection_set(sel)

    def apply(self):
        rows = {r["code"]: r for r in self.app.rows}
        ch = []
        for code, c in self.counted.items():
            r = rows.get(code)
            if not r:
                continue
            do = (c["oil"] - (r["oil"] or 0)) if "oil" in c else 0.0
            de = (c["edged"] - (r["edged"] or 0)) if "edged" in c else 0.0
            if abs(do) > 1e-9 or abs(de) > 1e-9:
                ch.append((code, do, de))
        if not ch:
            return messagebox.showinfo(self.title(), "اختلافی با برنامه نیست.", parent=self)
        if not messagebox.askyesno(self.title(), "موجودی %d عطر طبق شمارش اصلاح شود؟" % len(ch), parent=self):
            return
        with self.db.tx("انبارگردانی: %d عطر — %s" % (len(ch), "، ".join("%s (اویل %+.0f، ادج %+.0f)" % x for x in ch[:12]))) as con:
            b = self.app.new_batch(con, "count", len(ch), note="انبارگردانی")
            for code, do, de in ch:
                self.app.move(con, b, "adjust", code, oil=do, edged=de, note="انبارگردانی")
        self.destroy()
        self.app.refresh()
        self.app.toast("✓ انبارگردانی ثبت شد (%d عطر)" % len(ch), self.app.last_batch())

    def sheet(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="برگه-شمارش-%s.xlsx" % today_j().replace("/", "-"), filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "شمارش"
        ws.append(["کد", "عطر", "ساپلایر", "اویل (برنامه)", "اویل (شمارش)", "ادج‌شده (برنامه)", "ادج‌شده (شمارش)"])
        for r in self.rows():
            ws.append([r["code"], ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), r["supplier"],
                       round(r["oil"] or 0, 1), None, round(r["edged"] or 0, 1), None])
        _xl_style(ws, 1, 7, [8, 36, 14, 13, 13, 15, 15])
        ws.print_options.gridLines = True
        wb.save(p)
        L.open_path(p)


# --------------------------------------------------------------------------- sales report
class SalesReportWindow(Page):
    CHANNELS = ["همه", "سایت", "حضوری", "دستی"]

    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("گزارش فروش")
        self.configure(bg=P["app"])
        self.transient(app)
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        fb = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        fb.pack(fill="x")
        fi = ttk.Frame(fb, padding=(10, 8))
        fi.pack(fill="x")
        ttk.Label(fi, text="از:").pack(side="right")
        self.d0 = tk.StringVar(value=today_j())
        ttk.Entry(fi, textvariable=self.d0, width=11, justify="center").pack(side="right", padx=(4, 10))
        ttk.Label(fi, text="تا:").pack(side="right")
        self.d1 = tk.StringVar(value=today_j())
        ttk.Entry(fi, textvariable=self.d1, width=11, justify="center").pack(side="right", padx=(4, 10))
        ttk.Label(fi, text="کانال:").pack(side="right")
        self.ch = tk.StringVar(value="همه")
        cb = ttk.Combobox(fi, textvariable=self.ch, state="readonly", width=8, values=self.CHANNELS, justify="right")
        cb.pack(side="right", padx=(4, 10))
        cb.bind("<<ComboboxSelected>>", lambda e: self.fill())
        for d, lbl in ((0, "امروز"), (1, "دیروز"), (7, "۷ روز"), (30, "۳۰ روز"), (90, "۹۰ روز")):
            ttk.Button(fi, text=lbl, style="Small.TButton", command=lambda d=d: self.preset(d)).pack(side="right", padx=2)
        ttk.Button(fi, text="نمایش", style="Accent.TButton", command=self.fill).pack(side="left")
        ttk.Button(fi, text="خروجی اکسل / چاپ", command=self.export).pack(side="left", padx=8)
        nb = ttk.Notebook(m)
        nb.pack(fill="both", expand=True, pady=(10, 0))
        t1 = ttk.Frame(nb, padding=4)
        nb.add(t1, text="جمع هر عطر")
        cols = [("grams", "گرم", 80), ("bottles", "تعداد کل", 75)] + [("s" + k, lbl, 64) for k, lbl in reversed(SIZE_KEYS)] + \
               [("name", "عطر", 230), ("code", "کد", 56), ("rank", "#", 36)]
        self.tv = _card_tree(t1, cols, None, anchors={"name": "e"}, stretch=("name",))
        t2 = ttk.Frame(nb, padding=4)
        nb.add(t2, text="ریز فروش‌ها (برای تطبیق با فاکتورها)")
        self.dtv = _card_tree(t2, (("note", "فاکتور / مشتری / توضیح", 220), ("grams", "گرم", 65), ("qty", "تعداد", 55),
                                   ("vol", "حجم", 70), ("name", "عطر", 230), ("code", "کد", 56), ("chan", "کانال", 90),
                                   ("date", "تاریخ", 85)), None, anchors={"name": "e", "note": "e", "chan": "e"}, stretch=("name",))
        self.dtv.tag_configure("ret", foreground=P["err"])
        self.sum = ttk.Label(m, text="", style="App.TLabel")
        self.sum.pack(anchor="e", pady=(6, 0))
        self.fill()
        fit_geometry(self, 1150, 700, 30, 20)

    def preset(self, d):
        t = datetime.date.today()
        if d == 0:
            a = b = t
        elif d == 1:
            a = b = t - datetime.timedelta(days=1)
        else:
            a, b = t - datetime.timedelta(days=d), t
        self.d0.set("%04d/%02d/%02d" % g2j(a.year, a.month, a.day))
        self.d1.set("%04d/%02d/%02d" % g2j(b.year, b.month, b.day))
        self.fill()

    @staticmethod
    def channel_of(m):
        c = m["channel"] or {"sale_site": "site", "sale_shop": "shop", "sale_manual": "manual"}.get(m["bkind"], "")
        if c == "site":
            return "سایت"
        if c == "shop":
            return "حضوری"
        if c.startswith("manual"):
            return "دستی" + ((": " + c.split(":", 1)[1]) if ":" in c else "")
        return "—"

    def lines(self):
        a = (parse_jdate(self.d0.get()) or "2000-01-01 00:00:00")[:10] + " 00:00:00"
        b = (parse_jdate(self.d1.get()) or "2100-01-01 00:00:00")[:10] + " 23:59:59"
        names = {r["code"]: ("%s %s" % (r["brand"] or "", r["name"] or "")).strip() for r in self.app.rows}
        perf = {r["code"]: r for r in self.app.rows}
        out = []
        for m in self.db.q("SELECT m.*, b.kind bkind FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 "
                           "AND COALESCE(m.undone,0)=0 AND m.ts BETWEEN ? AND ? "
                           "AND m.kind IN ('sale_site','sale_shop','sale_manual','return') ORDER BY m.ts, m.id", (a, b)):
            ch = self.channel_of(m)
            want = self.ch.get()
            if want != "همه" and not ch.startswith(want):
                continue
            v = str(m["volume"] or "")
            mm = re.search(r"(\d+)", v)
            vol = int(mm.group(1)) if mm else None
            body = "Body" in v or "بادی" in v
            sign = -1 if m["kind"] == "return" else 1
            g = -(m["edged"] or 0)
            if m["ready"] and m["code"] in perf and vol:
                g = self.db.usage(perf[m["code"]], vol, body) * sign * (m["qty"] or 0)
            out.append(dict(m=m, ch=ch, name=names.get(m["code"], ""), vol=vol,
                            body=body, sign=sign, qty=sign * (m["qty"] or 0), grams=g, key=size_key(vol, body)))
        return out

    def data(self, lines=None):
        agg = {}
        for x in lines if lines is not None else self.lines():
            c = x["m"]["code"]
            d = agg.setdefault(c, {"code": c, "name": x["name"], "grams": 0.0, "bottles": 0.0,
                                   **{"s" + k: 0.0 for k, _ in SIZE_KEYS}})
            d["grams"] += x["grams"]
            d["bottles"] += x["qty"]
            if x["key"]:
                d["s" + x["key"]] += x["qty"]
        return sorted(agg.values(), key=lambda d: -d["grams"])

    def fill(self):
        ls = self.lines()
        rows = self.data(ls)
        self.tv.delete(*self.tv.get_children())
        for i, d in enumerate(rows, 1):
            self.tv.insert("", "end", values=[fmt_g(d["grams"]), fmt_g(d["bottles"])] +
                           [fmt_g(d["s" + k]) if d["s" + k] else "" for k, _ in reversed(SIZE_KEYS)] + [d["name"], d["code"], i])
        self.dtv.delete(*self.dtv.get_children())
        for x in ls:
            m = x["m"]
            self.dtv.insert("", "end", tags=("ret",) if x["sign"] < 0 else (), values=(
                m["note"] or m["ref"] or "", fmt_g(x["grams"]), fmt_g(x["qty"]), vol_text(x["vol"], x["body"]),
                x["name"] + ("  (از آماده‌ها)" if m["ready"] else ""),
                m["code"], ("برگشت — " if x["sign"] < 0 else "") + x["ch"], jdate(m["ts"])))
        tot = {k: sum(d["s" + k] for d in rows) for k, _ in SIZE_KEYS}
        if not self.app.can("view_totals"):
            return self.sum.configure(text="%d عطر   ·   %d ردیف" % (len(rows), len(ls)))
        self.sum.configure(text="%d عطر   ·   %d ردیف   ·   %s گرم   ·   %s شیشه (%s)" % (
            len(rows), len(ls), fmt_g(sum(d["grams"] for d in rows)), fmt_g(sum(d["bottles"] for d in rows)),
            "، ".join("%s: %s" % (lbl, fmt_g(tot[k])) for k, lbl in SIZE_KEYS if tot[k])))

    def export(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="گزارش-فروش-%s-تا-%s.xlsx" % (self.d0.get().replace("/", "-"), self.d1.get().replace("/", "-")),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        ls = self.lines()
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "جمع هر عطر"
        ws.append(["گزارش فروش از %s تا %s — کانال: %s" % (self.d0.get(), self.d1.get(), self.ch.get())])
        ws.append(["رتبه", "کد", "عطر"] + [lbl for _, lbl in SIZE_KEYS] + ["تعداد کل", "گرم"])
        for i, d in enumerate(self.data(ls), 1):
            ws.append([i, d["code"], d["name"]] + [d["s" + k] or None for k, _ in SIZE_KEYS] + [d["bottles"], round(d["grams"], 1)])
        _xl_style(ws, 2, 3 + len(SIZE_KEYS) + 2, [6, 8, 36] + [9] * len(SIZE_KEYS) + [10, 10])
        ws2 = wb.create_sheet("ریز فروش‌ها")
        ws2.append(["✓", "تاریخ", "کانال", "کد", "عطر", "حجم", "تعداد", "گرم", "فاکتور / مشتری / توضیح"])
        for x in ls:
            m = x["m"]
            ws2.append(["☐", jdate(m["ts"]), ("برگشت — " if x["sign"] < 0 else "") + x["ch"], m["code"], x["name"],
                        vol_text(x["vol"], x["body"]), x["qty"], round(x["grams"], 1), m["note"] or m["ref"] or ""])
        _xl_style(ws2, 1, 9, [4, 11, 16, 8, 34, 10, 7, 8, 32])
        ws2.print_options.gridLines = True
        wb.save(p)
        L.open_path(p)


# --------------------------------------------------------------------------- new perfumes (3.2)
SITE_URL = "https://haalperfumes.com"


def _http_json(url, timeout=25):
    import urllib.request
    import ssl
    req = urllib.request.Request(url, headers={
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
                      "Chrome/124.0 Safari/537.36 HaalStock/" + VERSION,
        "Accept": "application/json"})
    try:
        ctx = ssl.create_default_context()
    except Exception:
        ctx = None
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ctx) as r:
            return json.loads(r.read().decode("utf-8"))
    except Exception as e:
        if "CERTIFICATE" in str(e).upper() and ctx is not None:      # old Windows without the root certificate
            with urllib.request.urlopen(req, timeout=timeout, context=ssl._create_unverified_context()) as r:
                return json.loads(r.read().decode("utf-8"))
        raise


def split_brand(english, brands):
    """'BDK Parfums Velvet Tonka' -> ('BDK Parfums', 'Velvet Tonka') using brands we already know"""
    t = re.sub(r"\s+", " ", english or "").strip()
    low = t.lower()
    best = ""
    for b in brands:
        b2 = (b or "").strip()
        if b2 and low.startswith(b2.lower() + " ") and len(b2) > len(best):
            best = b2
    if best:
        return best, t[len(best):].strip(" -–")
    return "", t


def site_product_info(p, brands):
    import html as _html
    name = _html.unescape(p.get("name") or "")
    eng = name.split("|")[-1].strip() if "|" in name else name
    fa = name.split("|")[0].replace("عطر ادکلن", "").strip() if "|" in name else ""
    brand, pname = split_brand(eng, brands)
    return {"code": clean_code(_html.unescape(p.get("sku") or "")), "brand": brand, "name": pname or eng, "fa": fa,
            "site_id": str(p.get("id") or ""), "url": p.get("permalink") or ""}


def known_brands(db):
    b = {r["brand"] for r in db.q("SELECT DISTINCT brand FROM perfumes") if r["brand"]}
    try:
        b |= {d.get("brand") for d in L.perfume_data().values() if d.get("brand")}
    except Exception:
        pass
    return b


def lookup_perfume(db, code, online=True):
    """name/brand for a code: the bundled label list first, then the website; None if nothing found"""
    code = clean_code(code)
    d = (L.perfume_data() or {}).get(code)
    if d and (d.get("name") or d.get("brand")):
        return {"code": code, "brand": d.get("brand") or "", "name": d.get("name") or "", "src": "لیست برنامه‌ی لیبل"}
    if not online:
        return None
    js = _http_json("%s/wp-json/wc/store/v1/products?sku=%s" % (SITE_URL, code))
    if js:
        info = site_product_info(js[0], known_brands(db))
        info["src"] = "سایت"
        return info
    return None


def run_bg(widget, work, done):
    """run work() in a thread, then done(result, error) in the Tk thread"""
    import threading
    box = {}

    def th():
        try:
            box["r"] = work()
        except Exception as e:
            box["e"] = e
    t = threading.Thread(target=th, daemon=True)
    t.start()

    def poll():
        if t.is_alive():
            widget.after(150, poll)
        else:
            done(box.get("r"), box.get("e"))
    widget.after(150, poll)


def add_perfumes(app, items, note="عطر جدید"):
    """items: dict(code, name, brand, supplier?, oil?, edged?, site_id?) -> inserted codes"""
    db = app.db
    have = {r["code"] for r in db.q("SELECT code FROM perfumes")}
    items = [it for it in items if it["code"] and it["code"] not in have]
    if not items:
        return []
    with db.tx("%s: %s" % (note, "، ".join("%s %s" % (it["code"], it["name"]) for it in items[:15]) +
                           (" …" if len(items) > 15 else ""))) as con:
        b = None
        for it in items:
            sid = supplier_id(con, it["supplier"]) if it.get("supplier") else None
            con.execute("INSERT INTO perfumes(code, name, brand, supplier_id, active, site_id) VALUES(?,?,?,?,1,?)",
                        (it["code"], it["name"], it.get("brand") or "", sid, it.get("site_id") or None))
            o, e = it.get("oil") or 0, it.get("edged") or 0
            if o or e:
                if b is None:
                    b = app.new_batch(con, "adjust", len(items), note="موجودی اولیه‌ی عطر جدید")
                app.move(con, b, "adjust", it["code"], oil=o, edged=e, note="موجودی اولیه")
    app.refresh()
    return [it["code"] for it in items]


class NewPerfumeDialog(Dialog):
    """define one new perfume; the code fills name/brand from the label list or the website"""

    def __init__(self, app, code="", name="", brand="", on_done=None):
        super().__init__(app, "تعریف عطر جدید")
        self.on_done = on_done
        self.e_code = self.row("کد عطر:", self.entry(code, 12, "center"))
        lf = ttk.Frame(self.body)
        self.find_btn = ttk.Button(lf, text="🔍 پیدا کردن اسم از روی کد", command=self.find)
        self.find_btn.pack(side="right")
        self.find_lbl = ttk.Label(lf, text="", style="Muted.TLabel")
        self.find_lbl.pack(side="right", padx=8)
        self.row("", lf)
        self.e_brand = self.row("برند:", self.entry(brand, 34))
        self.e_name = self.row("اسم عطر:", self.entry(name, 34))
        self.sup = tk.StringVar()
        if app.can("view_suppliers"):
            self.row("ساپلایر:", ttk.Combobox(self.body, textvariable=self.sup, justify="right", width=32,
                                              values=[""] + [s["name"] for s in self.db.q("SELECT name FROM suppliers ORDER BY name")]))
        self.e_oil = self.row("موجودی اولیه اویل (گرم):", self.entry("", 10, "center"))
        self.e_ed = self.row("موجودی اولیه ادج‌شده (گرم):", self.entry("", 10, "center"),
                             "خالی = صفر. شیشه‌های آماده را بعداً از «عطرهای آماده» وارد کنید.")
        self.site_id = None
        self.buttons("افزودن عطر", self.ok)
        self.e_code.bind("<FocusOut>", lambda e: self.find(auto=True))
        self.e_code.bind("<Return>", lambda e: (self.find(), "break")[1])
        self.place()
        (self.e_name if code else self.e_code).focus_set()
        if code and not name:
            self.find(auto=True)

    def find(self, auto=False):
        code = clean_code(self.e_code.var.get())
        if not code:
            return
        if self.db.one("SELECT 1 FROM perfumes WHERE code=?", (code,)):
            return self.find_lbl.configure(text="⚠ عطری با کد %s در برنامه هست" % code, foreground=P["err"])
        if auto and (self.e_name.var.get().strip() or self.e_brand.var.get().strip()):
            return
        local = lookup_perfume(self.db, code, online=False)
        if local:
            return self.fill(local)
        self.find_lbl.configure(text="در حال جستجو در سایت…", foreground=P["muted"])
        self.find_btn.configure(state="disabled")

        def done(info, err):
            if not self.winfo_exists():
                return
            self.find_btn.configure(state="normal")
            if err:
                self.find_lbl.configure(text="اتصال به سایت ممکن نشد؛ اسم را دستی بنویسید.", foreground=P["amb"])
            elif not info:
                self.find_lbl.configure(text="در سایت محصولی با شناسه‌ی %s نیست؛ اسم را دستی بنویسید." % code,
                                        foreground=P["amb"])
            else:
                self.fill(info)
        run_bg(self, lambda: lookup_perfume(self.db, code), done)

    def fill(self, info):
        if not self.e_brand.var.get().strip():
            self.e_brand.var.set(info.get("brand") or "")
        if not self.e_name.var.get().strip():
            self.e_name.var.set(info.get("name") or "")
        self.site_id = info.get("site_id")
        self.find_lbl.configure(text="✓ از %s پیدا شد" % info.get("src", ""), foreground=P["ok"])

    def ok(self):
        code = clean_code(self.e_code.var.get())
        if not code:
            return self.err("کد عطر را وارد کنید.")
        if self.db.one("SELECT 1 FROM perfumes WHERE code=?", (code,)):
            return self.err("عطری با این کد وجود دارد.")
        name = self.e_name.var.get().strip()
        if not name:
            return self.err("اسم عطر را بنویسید (یا «پیدا کردن اسم از روی کد» را بزنید).")
        o, e = num(self.e_oil.var.get(), 0), num(self.e_ed.var.get(), 0)
        if o is None or e is None or o < 0 or e < 0:
            return self.err("موجودی اولیه را به گرم وارد کنید.")
        add_perfumes(self.app, [dict(code=code, name=name, brand=self.e_brand.var.get().strip(), supplier=self.sup.get().strip(),
                                     oil=o, edged=e, site_id=self.site_id)])
        self.destroy()
        self.app.toast("✓ عطر %s اضافه شد" % code, action=("نمایش", lambda: self.app.goto_perfume(code)))
        if self.on_done:
            self.on_done(code)


class NewPerfumesPage(Page):
    """every way to add perfumes: by hand, from the website, from unknown codes in sales, from Excel"""
    KEY = "newperf"

    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("تعریف عطر جدید")
        F = app.F
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        # ---- ways
        ways = tk.Frame(m, bg=P["app"])
        ways.pack(fill="x")
        for i, (t, b, btn, cmd) in enumerate((
                ("یک عطر", "کد را بنویسید؛ اسم و برند از لیست برنامه‌ی لیبل یا از سایت پر می‌شود.", "+ عطر جدید",
                 lambda: NewPerfumeDialog(app, on_done=lambda c: self.refresh_lists())),
                ("از سایت", "محصولاتی که در سایت هستند ولی در برنامه نیستند را پیدا می‌کند تا با یک کلیک اضافه شوند.",
                 "بررسی سایت", self.check_site),
                ("از اکسل", "کد عطرهای تازه (با موجودی) را در «فرمت اکسل موجودی» بنویسید؛ کدهای تازه عطر جدید می‌شوند.",
                 "ورود اکسل موجودی", app.import_stock))):
            c = tk.Frame(ways, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
            c.grid(row=0, column=2 - i, sticky="nsew", padx=4)
            ways.columnconfigure(2 - i, weight=1, uniform="w")
            tk.Label(c, text=t, bg=P["white"], fg=P["brown"], font=F["head"], anchor="e").pack(fill="x", padx=12, pady=(10, 0))
            tk.Label(c, text=b, bg=P["white"], fg=P["muted"], font=F["small"], anchor="e", justify="right",
                     wraplength=300).pack(fill="x", padx=12)
            st = "Accent.TButton" if i == 0 else "TButton"
            bt = ttk.Button(c, text=btn, style=st, command=cmd)
            if i == 2 and not app.can("count"):
                bt.configure(state="disabled")
            bt.pack(anchor="w", padx=12, pady=10)
        # ---- website list
        hb = ttk.Frame(m, style="App.TFrame")
        hb.pack(fill="x", pady=(12, 0))
        ttk.Label(hb, text="محصولات سایت که در برنامه نیستند", style="App.TLabel", font=F["head"]).pack(side="right")
        self.site_lbl = ttk.Label(hb, text="(برای دیدن، «بررسی سایت» را بزنید)", style="App.TLabel", foreground=P["muted"])
        self.site_lbl.pack(side="right", padx=10)
        ttk.Button(hb, text="افزودن تیک‌خورده‌ها", style="Accent.TButton", command=self.add_site).pack(side="left")
        ttk.Button(hb, text="همه / هیچ", command=self.toggle_all).pack(side="left", padx=6)
        self.stv = _card_tree(m, (("url", "صفحه در سایت", 260), ("fa", "اسم فارسی", 200), ("name", "اسم", 220),
                                  ("brand", "برند", 150), ("code", "کد", 70), ("ck", "✓", 34)), None,
                              anchors={"name": "e", "brand": "e", "fa": "e", "url": "w"}, stretch=("name",))
        self.stv.bind("<Button-1>", self.site_click, add="+")
        self.stv.bind("<Double-1>", lambda e: self.site_one())
        # ---- unknown codes in sales
        hb2 = ttk.Frame(m, style="App.TFrame")
        hb2.pack(fill="x", pady=(12, 0))
        ttk.Label(hb2, text="کدهای ناشناخته در فایل‌های فروش", style="App.TLabel", font=F["head"]).pack(side="right")
        ttk.Label(hb2, text="فروش‌هایی که به خاطر نبودن عطر در برنامه کم نشده‌اند. دوبار کلیک = تعریف همان عطر.",
                  style="App.TLabel", foreground=P["muted"]).pack(side="right", padx=10)
        self.utv = _card_tree(m, (("last", "آخرین بار", 110), ("n", "تعداد ردیف", 80), ("name", "اسم در فایل فروش", 420),
                                  ("code", "کد", 80)), None, anchors={"name": "e"}, stretch=("name",))
        self.utv.bind("<Double-1>", lambda e: self.define_unknown())
        self.site_items = {}
        self.checked = set()
        self.refresh_lists()

    def on_app_refresh(self):
        self.refresh_lists()

    # ---- unknown codes
    def refresh_lists(self):
        have = {r["code"] for r in self.db.q("SELECT code FROM perfumes")}
        agg = {}
        for r in self.db.q("SELECT s.code, s.name, b.ts FROM skipped_rows s JOIN batches b ON b.id=s.batch "
                           "WHERE b.undone=0 AND s.reason LIKE 'کد «%'"):
            c = clean_code(r["code"])
            if not c or c in have or not re.match(r"^\d+$", c):
                continue
            d = agg.setdefault(c, {"n": 0, "name": r["name"] or "", "last": r["ts"]})
            d["n"] += 1
            d["last"] = max(d["last"] or "", r["ts"] or "")
        self.utv.delete(*self.utv.get_children())
        for c, d in sorted(agg.items(), key=lambda kv: code_key(kv[0])):
            self.utv.insert("", "end", iid=c, values=(jdate(d["last"]), d["n"], d["name"][:90], c))
        self.unknown = agg
        if self.site_items:
            for c in list(self.site_items):
                if c in have:
                    self.site_items.pop(c)
                    self.checked.discard(c)
            self.fill_site()

    def define_unknown(self):
        s = self.utv.selection()
        if not s:
            return
        c = s[0]
        NewPerfumeDialog(self.app, code=c, on_done=lambda code: self.refresh_lists())

    # ---- website
    def check_site(self):
        self.site_lbl.configure(text="در حال خواندن لیست محصولات سایت… (چند ثانیه)", foreground=P["muted"])
        brands = known_brands(self.db)

        def work():
            out, page = [], 1
            while page <= 40:
                js = _http_json("%s/wp-json/wc/store/v1/products?per_page=100&page=%d" % (SITE_URL, page))
                if not js:
                    break
                out.extend(site_product_info(p, brands) for p in js)
                if len(js) < 100:
                    break
                page += 1
            return out

        def done(items, err):
            if not self.winfo_exists():
                return
            if err:
                return self.site_lbl.configure(text="اتصال به سایت ممکن نشد (%s). اینترنت را چک کنید." % str(err)[:60],
                                               foreground=P["err"])
            have = {r["code"] for r in self.db.q("SELECT code FROM perfumes")}
            self.site_items = {it["code"]: it for it in items
                               if it["code"] and it["code"] not in have and re.match(r"^\d+$", it["code"])}
            self.checked = set(self.site_items)
            self.site_lbl.configure(text="%d محصول در سایت؛ %d تا در برنامه نیستند" % (len(items), len(self.site_items)),
                                    foreground=P["brown"])
            self.fill_site()
        run_bg(self, work, done)

    def fill_site(self):
        self.stv.delete(*self.stv.get_children())
        for c, it in sorted(self.site_items.items(), key=lambda kv: code_key(kv[0])):
            self.stv.insert("", "end", iid=c, values=(it["url"].replace(SITE_URL, ""), it["fa"], it["name"], it["brand"], c,
                                                      "✓" if c in self.checked else ""))

    def site_click(self, e):
        if self.stv.identify_region(e.x, e.y) != "cell":
            return
        iid = self.stv.identify_row(e.y)
        if iid and self.stv.identify_column(e.x) == "#%d" % len(self.stv["columns"]):
            self.checked ^= {iid}
            self.stv.set(iid, "ck", "✓" if iid in self.checked else "")
            return "break"

    def toggle_all(self):
        self.checked = set() if self.checked else set(self.site_items)
        self.fill_site()

    def site_one(self):
        s = self.stv.selection()
        if s:
            it = self.site_items[s[0]]
            NewPerfumeDialog(self.app, code=it["code"], name=it["name"], brand=it["brand"],
                             on_done=lambda c: self.refresh_lists())

    def add_site(self):
        items = [self.site_items[c] for c in sorted(self.checked, key=code_key) if c in self.site_items]
        if not items:
            return messagebox.showinfo(self.title(), "اول «بررسی سایت» را بزنید و عطرها را تیک بزنید.", parent=self)
        if not messagebox.askyesno(self.title(), "%d عطر با موجودی صفر اضافه شود؟\n(اسم‌ها را بعداً از «جزئیات» هر عطر "
                                                 "می‌شود اصلاح کرد.)" % len(items), parent=self):
            return
        done = add_perfumes(self.app, [dict(code=it["code"], name=it["name"], brand=it["brand"], site_id=it["site_id"])
                                       for it in items], note="عطرهای جدید از سایت")
        self.refresh_lists()
        self.app.toast("✓ %d عطر جدید اضافه شد" % len(done))


# --------------------------------------------------------------------------- internet state (3.3)
_NET = {"ok": None, "t": None, "busy": False}


def internet_ok(timeout=4):
    """True if Google (Drive) or another big host answers on 443"""
    import socket
    for host in ("www.googleapis.com", "drive.google.com", "www.google.com", "1.1.1.1"):
        try:
            with socket.create_connection((host, 443), timeout=timeout):
                return True
        except OSError:
            continue
    return False


def check_internet_bg(app):
    """refresh _NET in a thread (never blocks the window)"""
    if _NET["busy"]:
        return
    _NET["busy"] = True

    def done(ok, err):
        _NET.update(ok=bool(ok) if err is None else False, t=datetime.datetime.now(), busy=False)
        try:
            app.on_net_state()
        except Exception:
            pass
    run_bg(app, internet_ok, done)


# --------------------------------------------------------------------------- manual transfer of changes (3.3)
TRANSFER_EXT = ".haalsync"


def own_records(db, since_t=0.0):
    out = []
    try:
        with open(db.own, "r", encoding="utf-8") as fh:
            for ln in fh:
                if not ln.strip():
                    continue
                try:
                    r = json.loads(ln)
                except ValueError:
                    continue
                if (r.get("t") or 0) >= since_t:
                    out.append(r)
    except OSError:
        pass
    return out


def write_transfer(db, path, since_t, user):
    import gzip
    recs = own_records(db, since_t)
    data = {"app": "HaalStock", "kind": "changes", "version": VERSION, "pc": db.pc, "computer": computer_name(),
            "user": user, "made": now_iso(), "since": since_t, "records": recs}
    with gzip.open(path, "wt", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, separators=(",", ":"))
    return len(recs)


_SQL_OK = re.compile(r"^\s*(INSERT|UPDATE|DELETE)\b", re.I)


def read_transfer(db, path):
    """-> (data, new records, already known count); raises ValueError for a wrong file"""
    import gzip
    try:
        with gzip.open(path, "rt", encoding="utf-8") as fh:
            data = json.load(fh)
    except (OSError, ValueError):
        raise ValueError("این فایل، فایل تغییرات برنامه‌ی موجودی نیست یا خراب است.")
    if data.get("app") != "HaalStock" or data.get("kind") != "changes" or not isinstance(data.get("records"), list):
        raise ValueError("این فایل، فایل تغییرات برنامه‌ی موجودی نیست.")
    tables = set(TABLES)
    new, known = [], 0
    for r in data["records"]:
        if not isinstance(r, dict) or not r.get("pc") or not r.get("seq") or not isinstance(r.get("ops"), list):
            raise ValueError("ساختار فایل درست نیست.")
        for op in r["ops"]:
            sql = op[0] if isinstance(op, list) and op else ""
            m = re.search(r"(?:INTO|UPDATE|FROM)\s+(\w+)", sql, re.I)
            if not _SQL_OK.match(sql) or not m or m.group(1) not in tables:
                raise ValueError("فایل دستور ناشناخته دارد و اعمال نمی‌شود.")
        if rec_key(r) in db.seen:
            known += 1
        else:
            new.append(r)
    return data, new, known


def apply_transfer(db, data, new):
    """write the new records as an extra journal of that computer; replay ignores them once the real one syncs"""
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    name = "journal-%s (انتقال دستی %s).jsonl" % (data["pc"], stamp)
    with open(os.path.join(db.folder, name), "w", encoding="utf-8") as fh:
        for r in new:
            fh.write(json.dumps(r, ensure_ascii=False, separators=(",", ":")) + "\n")
        fh.flush()
        os.fsync(fh.fileno())
    db.reload()
    return name


class TransferDialog(Dialog):
    """save this computer's changes into one file (to carry to a computer that has internet)"""

    def __init__(self, app):
        super().__init__(app, "ذخیره‌ی تغییرات در فایل")
        off = app.local.get("offline_since")
        ttk.Label(self.body, text="کارهایی که روی این کامپیوتر ثبت شده در یک فایل ذخیره می‌شود. فایل را (با فلش، پیام‌رسان…) "
                                  "به کامپیوتری که اینترنت دارد ببرید و آنجا «اعمال فایل تغییرات» را بزنید.\n"
                                  "اگر بعداً اینترنت همین کامپیوتر هم وصل شود، هیچ تغییری دو بار حساب نمی‌شود.",
                  style="Muted.TLabel", wraplength=520, justify="right").grid(row=0, column=0, columnspan=2, sticky="e")
        self.r = 1
        self.v = tk.StringVar(value="off" if off else "day")
        opts = []
        if off:
            opts.append(("off", "از وقتی اینترنت قطع شد (%s)" % jdate(off, True)))
        opts += [("day", "۲۴ ساعت گذشته"), ("week", "۷ روز گذشته"), ("all", "همه‌ی کارهای این کامپیوتر")]
        f = ttk.Frame(self.body)
        for k, t in opts:
            ttk.Radiobutton(f, text=t, value=k, variable=self.v).pack(anchor="e")
        self.row("کدام کارها:", f)
        self.buttons("ذخیره‌ی فایل…", self.ok)
        self.place()

    def ok(self):
        now = datetime.datetime.now()
        k = self.v.get()
        if k == "off":
            try:
                since = datetime.datetime.strptime(self.app.local["offline_since"][:19], "%Y-%m-%d %H:%M:%S")
                since -= datetime.timedelta(hours=1)
            except (KeyError, ValueError):
                since = now - datetime.timedelta(days=1)
            st = since.timestamp()
        elif k == "day":
            st = (now - datetime.timedelta(days=1)).timestamp()
        elif k == "week":
            st = (now - datetime.timedelta(days=7)).timestamp()
        else:
            st = 0.0
        n = len(own_records(self.db, st))
        if not n:
            return self.err("در این بازه کاری روی این کامپیوتر ثبت نشده.")
        p = filedialog.asksaveasfilename(parent=self, defaultextension=TRANSFER_EXT,
                                         initialfile="تغییرات-%s-%s%s" % (computer_name(), now.strftime("%Y%m%d-%H%M"),
                                                                          TRANSFER_EXT),
                                         filetypes=[("تغییرات برنامه‌ی موجودی", "*" + TRANSFER_EXT)])
        if not p:
            return
        n = write_transfer(self.db, p, st, self.app.user_name())
        self.destroy()
        messagebox.showinfo(APP_TITLE, "%d تغییر در این فایل ذخیره شد:\n%s\n\nحالا فایل را به کامپیوتر دیگر ببرید و آنجا از "
                                       "«همگام‌سازی» ← «اعمال فایل تغییرات» بدهید." % (n, p), parent=self.app)


def import_transfer(app):
    if not is_admin(app.user):
        return messagebox.showwarning(APP_TITLE, "اعمال فایل تغییرات فقط با حساب مدیر کل ممکن است.", parent=app)
    p = filedialog.askopenfilename(parent=app, title="فایل تغییرات",
                                   filetypes=[("تغییرات برنامه‌ی موجودی", "*" + TRANSFER_EXT), ("همه", "*.*")])
    if not p:
        return
    try:
        data, new, known = read_transfer(app.db, p)
    except ValueError as e:
        return messagebox.showerror(APP_TITLE, str(e), parent=app)
    if data.get("pc") == app.db.pc:
        return messagebox.showinfo(APP_TITLE, "این فایل از همین کامپیوتر ذخیره شده؛ لازم نیست اینجا اعمال شود.", parent=app)
    if not new:
        return messagebox.showinfo(APP_TITLE, "همه‌ی %d تغییر این فایل قبلاً به این برنامه رسیده؛ چیز تازه‌ای ندارد." % known,
                                   parent=app)
    ts = sorted(r.get("ts") or "" for r in new)
    desc = "\n".join("• %s — %s" % (jdate(r.get("ts"), True), r.get("desc") or "") for r in new[:12])
    if not messagebox.askyesno(APP_TITLE, "از کامپیوتر «%s» (کاربر %s):\n%d تغییر تازه، از %s تا %s%s\n\n%s%s\n\nاعمال شود؟" % (
            data.get("computer") or data["pc"], data.get("user") or "—", len(new), jdate(ts[0], True), jdate(ts[-1], True),
            ("  (%d تای دیگر قبلاً رسیده بود)" % known) if known else "", desc, "\n…" if len(new) > 12 else ""), parent=app):
        return
    try:
        apply_transfer(app.db, data, new)
    except OSError as e:
        return messagebox.showerror(APP_TITLE, "نوشتن در پوشه‌ی داده ممکن نشد:\n%s" % e, parent=app)
    app.refresh()
    app.toast("✓ %d تغییر از «%s» اعمال شد" % (len(new), data.get("computer") or data["pc"]))


# --------------------------------------------------------------------------- update from GitHub (3.3)
GITHUB_REPO = "aminbayat1383-hash/haal-stock"


def version_tuple(v):
    return tuple(int(x) for x in re.findall(r"\d+", str(v or ""))[:4]) or (0,)


def latest_release():
    js = _http_json("https://api.github.com/repos/%s/releases/latest" % GITHUB_REPO, timeout=20)
    return {"version": (js.get("tag_name") or "").lstrip("vV"), "notes": js.get("body") or "",
            "url": js.get("html_url") or "", "assets": {a["name"]: a["browser_download_url"] for a in js.get("assets", [])}}


def my_asset_name():
    if L.IS_WIN:
        return "HaalStock-Windows.zip"
    if IS_MAC:
        import platform
        return "HaalStock-Mac-AppleSilicon.zip" if platform.machine() == "arm64" else "HaalStock-Mac-Intel.zip"
    return None


def download(url, dst, progress=None):
    import urllib.request
    req = urllib.request.Request(url, headers={"User-Agent": "HaalStock/" + VERSION})
    with urllib.request.urlopen(req, timeout=60) as r, open(dst, "wb") as out:
        total = int(r.headers.get("Content-Length") or 0)
        got = 0
        while True:
            chunk = r.read(1 << 16)
            if not chunk:
                break
            out.write(chunk)
            got += len(chunk)
            if progress:
                progress(got, total)
    return dst


def prepare_update(rel, progress=None):
    """download + unpack the new version; returns a callable that swaps the program and restarts it"""
    import tempfile
    import zipfile
    import subprocess
    name = my_asset_name()
    url = rel["assets"].get(name or "")
    if not url:
        raise RuntimeError("فایل نسخه‌ی جدید برای این سیستم در GitHub نیست.")
    tmp = tempfile.mkdtemp(prefix="haalstock-update-")
    z = download(url, os.path.join(tmp, name), progress)
    pid = os.getpid()
    if L.IS_WIN:
        with zipfile.ZipFile(z) as zf:
            exe = [n for n in zf.namelist() if n.lower().endswith(".exe")]
            if not exe:
                raise RuntimeError("داخل فایل دانلودشده برنامه‌ای نبود.")
            new = zf.extract(exe[0], tmp)
        target = sys.executable
        if not os.access(os.path.dirname(target), os.W_OK):
            raise RuntimeError("برنامه در پوشه‌ای است که اجازه‌ی نوشتن ندارد:\n%s\nبرنامه را به Desktop یا Documents "
                               "منتقل کنید یا نسخه‌ی جدید را دستی از GitHub بگیرید." % os.path.dirname(target))
        ps = os.path.join(tmp, "update.ps1")
        q = lambda s: "'" + s.replace("'", "''") + "'"
        with open(ps, "w", encoding="utf-8-sig") as fh:
            fh.write("$p = %d\n$new = %s\n$target = %s\n" % (pid, q(new), q(target)))
            fh.write("while (Get-Process -Id $p -ErrorAction SilentlyContinue) { Start-Sleep -Milliseconds 400 }\n"
                     "Start-Sleep -Milliseconds 800\n"
                     "$ok = $false\n"
                     "for ($i = 0; $i -lt 30; $i++) { try { Copy-Item -LiteralPath $new -Destination $target -Force "
                     "-ErrorAction Stop; $ok = $true; break } catch { Start-Sleep -Seconds 1 } }\n"
                     "if ($ok) { Start-Process -FilePath $target } else { Start-Process -FilePath $new }\n")

        def go():
            subprocess.Popen(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File", ps],
                             creationflags=0x08000000 | 0x00000200, close_fds=True)
        return go
    if IS_MAC:
        subprocess.run(["ditto", "-x", "-k", z, tmp], check=True)
        apps = [n for n in os.listdir(tmp) if n.endswith(".app")]
        if not apps:
            raise RuntimeError("داخل فایل دانلودشده برنامه‌ای نبود.")
        new = os.path.join(tmp, apps[0])
        app_path = os.path.abspath(os.path.join(os.path.dirname(sys.executable), "..", ".."))
        if not app_path.endswith(".app"):
            raise RuntimeError("مسیر برنامه پیدا نشد.")
        sh = os.path.join(tmp, "update.sh")
        with open(sh, "w", encoding="utf-8") as fh:
            fh.write('#!/bin/sh\nwhile kill -0 %d 2>/dev/null; do sleep 0.5; done\nsleep 1\n'
                     'APP="%s"\nNEW="%s"\n'
                     'rm -rf "$APP.old"\n'
                     'if mv "$APP" "$APP.old" && ditto "$NEW" "$APP"; then rm -rf "$APP.old"; '
                     'else rm -rf "$APP"; mv "$APP.old" "$APP"; fi\n'
                     'xattr -dr com.apple.quarantine "$APP" 2>/dev/null\nopen "$APP"\n' % (pid, app_path, new))

        def go():
            subprocess.Popen(["/bin/sh", sh], start_new_session=True, close_fds=True)
        return go
    raise RuntimeError("نصب خودکار فقط در نسخه‌ی ساخته‌شده‌ی ویندوز و مک کار می‌کند.")


class UpdateBar(tk.Frame):
    """«نسخه‌ی تازه آماده است» above the page; only the general manager installs"""

    def __init__(self, app):
        super().__init__(app.content, bg="#EAF2FB")
        self.app, self.rel = app, None
        self.lbl = tk.Label(self, text="", bg="#EAF2FB", fg="#1F4E79", font=app.F["base"], padx=12, pady=6)
        self.lbl.pack(side="right")
        self.btns = tk.Frame(self, bg="#EAF2FB")
        self.btns.pack(side="left", padx=6)

    def check(self, quiet=True):
        if not getattr(sys, "frozen", False) and quiet:
            return          # running from source: nothing to install
        def done(rel, err):
            if err or not rel:
                if not quiet:
                    messagebox.showwarning(APP_TITLE, "بررسی نسخه‌ی جدید ممکن نشد (اینترنت / GitHub).", parent=self.app)
                return
            if version_tuple(rel["version"]) > version_tuple(VERSION):
                self.show(rel)
            elif not quiet:
                messagebox.showinfo(APP_TITLE, "برنامه به‌روز است (نسخه‌ی %s)." % VERSION, parent=self.app)
        run_bg(self.app, latest_release, done)

    def show(self, rel):
        self.rel = rel
        for w in self.btns.winfo_children():
            w.destroy()
        admin = is_admin(self.app.user)
        self.lbl.configure(text="🎁 نسخه‌ی %s برنامه آماده است (نسخه‌ی شما %s)%s" % (
            rel["version"], VERSION, "" if admin else " — مدیر کل باید نصبش کند"))
        ttk.Button(self.btns, text="✕", style="Small.TButton", command=self.pack_forget).pack(side="left")
        ttk.Button(self.btns, text="تغییرات", style="Small.TButton", command=self.notes).pack(side="left", padx=4)
        if admin:
            ttk.Button(self.btns, text="نصب", style="Accent.TButton", command=self.install).pack(side="left", padx=4)
        if not self.winfo_manager():
            self.pack(fill="x", before=self.app.area)

    def notes(self):
        w = tk.Toplevel(self.app)
        w.title("تغییرات نسخه‌ی %s" % self.rel["version"])
        w.configure(bg=P["white"])
        t = tk.Text(w, width=90, height=28, font=self.app.F["base"], wrap="word", relief="flat", padx=12, pady=10)
        t.tag_configure("r", justify="right")
        t.insert("1.0", re.sub(r"\*\*|`", "", self.rel["notes"] or "—"), "r")
        t.configure(state="disabled")
        t.pack(fill="both", expand=True)
        ttk.Button(w, text="بستن", command=w.destroy).pack(pady=8)

    def install(self):
        if not is_admin(self.app.user):
            return
        if not messagebox.askyesno(APP_TITLE, "نسخه‌ی %s دانلود و نصب شود؟\nبعد از دانلود برنامه بسته و دوباره باز می‌شود. "
                                              "داده‌ها (در Google Drive) دست نمی‌خورند." % self.rel["version"], parent=self.app):
            return
        for w in self.btns.winfo_children():
            w.configure(state="disabled")
        self.lbl.configure(text="در حال دانلود نسخه‌ی %s…" % self.rel["version"])
        st = {"txt": ""}

        def prog(got, total):
            st["txt"] = ("در حال دانلود نسخه‌ی %s… %d%%" % (self.rel["version"], got * 100 // total)) if total else \
                "در حال دانلود… %.1f MB" % (got / 1048576.0)

        def tick():
            if st.get("done"):
                return
            if st["txt"]:
                self.lbl.configure(text=st["txt"])
            self.after(300, tick)
        tick()

        def done(go, err):
            st["done"] = True
            if err:
                self.lbl.configure(text="نصب ممکن نشد")
                for w in self.btns.winfo_children():
                    w.configure(state="normal")
                messagebox.showerror(APP_TITLE, "نصب نسخه‌ی جدید ممکن نشد:\n%s\n\nمی‌توانید از صفحه‌ی GitHub دستی دانلود کنید."
                                     % err, parent=self.app)
                L.open_path(self.rel["url"]) if self.rel.get("url") else None
                return
            go()
            self.app.destroy()
            os._exit(0)
        run_bg(self, lambda: prepare_update(self.rel, prog), done)


# --------------------------------------------------------------------------- uploaded files (3.2)
FILES_DIR = "فایل‌های-واردشده"
FILE_KINDS = {"sale_site": "فروش سایت (PDF)", "sale_shop": "فروش حضوری (اکسل)", "import": "اکسل موجودی",
              "bulk": "ورود و خروج با اکسل", "receive": "ورود کالا (اکسل)", "edge": "ادج از اکسل"}


def files_dir(db):
    return os.path.join(db.folder, FILES_DIR)


def stash_file(db, path):
    """copy an imported file into the shared data folder; returns dict for record_file (stored path may be '')"""
    info = {"name": os.path.basename(path), "stored": "", "size": None, "hash": ""}
    try:
        info["size"] = os.path.getsize(path)
        info["hash"] = file_hash(path)
    except OSError:
        return info
    try:
        sub = datetime.date.today().strftime("%Y-%m")
        d = os.path.join(files_dir(db), sub)
        os.makedirs(d, exist_ok=True)
        dst_name = "%s_%s" % (uuid.uuid4().hex[:6], info["name"])
        src_real = os.path.normcase(os.path.realpath(path))
        if src_real.startswith(os.path.normcase(os.path.realpath(files_dir(db)))):
            info["stored"] = os.path.relpath(path, files_dir(db))       # re-import of a kept copy
        else:
            shutil.copy2(path, os.path.join(d, dst_name))
            info["stored"] = os.path.join(sub, dst_name)
    except OSError:
        pass
    return info


def record_file(con, info, kind, rows, batches, user, note=""):
    con.execute("INSERT INTO files(id, ts, user, kind, name, stored, size, rows, batches, hash, note) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                (new_id(), now_iso(), user, kind, info["name"], info["stored"], info["size"], rows,
                 ",".join(b for b in batches if b), info["hash"], note))


class FilesPage(Page):
    """every file given to the app (sales PDFs/Excels, stock Excel, bulk Excel…) with a copy to open again"""
    KEY = "files"

    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("فایل‌های واردشده")
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        ttk.Label(m, text="هر فایلی که به برنامه داده می‌شود (فروش سایت، فروش حضوری، اکسل موجودی، ورود و خروج با اکسل، ورود کالا) "
                          "اینجا می‌ماند. یک نسخه از خود فایل هم در پوشه‌ی داده (Google Drive) نگه داشته می‌شود تا هر وقت "
                          "خواستید دوباره بازش کنید. فایل‌های ثبت‌شده‌ی قبل از نسخه‌ی ۳.۲ فقط اسمشان هست.",
                  style="App.TLabel", foreground=P["muted"], wraplength=1000, justify="right").pack(anchor="e")
        fb = ttk.Frame(m, style="App.TFrame")
        fb.pack(fill="x", pady=(8, 0))
        ttk.Label(fb, text="جستجو:", style="App.TLabel").pack(side="right")
        self.q = tk.StringVar()
        e = ttk.Entry(fb, textvariable=self.q, width=22, justify="right")
        e.pack(side="right", padx=(4, 12))
        e.bind("<KeyRelease>", lambda ev: self.fill())
        ttk.Label(fb, text="نوع:", style="App.TLabel").pack(side="right")
        self.kind = tk.StringVar(value="همه")
        cb = ttk.Combobox(fb, textvariable=self.kind, state="readonly", width=20, justify="right",
                          values=["همه"] + list(dict.fromkeys(FILE_KINDS.values())))
        cb.pack(side="right", padx=4)
        cb.bind("<<ComboboxSelected>>", lambda ev: self.fill())
        ttk.Button(fb, text="باز کردن پوشه‌ی فایل‌ها", command=self.open_dir).pack(side="left")
        self.tv = _card_tree(m, (("st", "وضعیت", 120), ("user", "کاربر", 110), ("rows", "ردیف", 60), ("size", "حجم فایل", 80),
                                 ("name", "اسم فایل", 330), ("kind", "نوع", 150), ("ts", "زمان", 130)), None,
                             anchors={"name": "e", "kind": "e", "user": "e", "st": "e"}, stretch=("name",))
        self.tv.tag_configure("undone", foreground="#A89E94")
        self.tv.tag_configure("nocopy", foreground=P["muted"])
        self.tv.bind("<Double-1>", lambda e: self.open_file())
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(8, 0))
        ttk.Button(bar, text="باز کردن فایل", style="Accent.TButton", command=self.open_file).pack(side="right")
        ttk.Button(bar, text="ذخیره‌ی یک نسخه…", command=self.save_copy).pack(side="right", padx=8)
        if app.can("undo"):
            ttk.Button(bar, text="لغو ثبتِ این فایل", command=self.undo).pack(side="left")
        self.sum = ttk.Label(m, text="", style="App.TLabel")
        self.sum.pack(anchor="e", pady=(4, 0))
        self.fill()

    def on_app_refresh(self):
        self.fill()

    def items(self):
        undone = {b["id"]: b["undone"] for b in self.db.q("SELECT id, undone FROM batches")}
        out, seen = [], set()
        for f in self.db.q("SELECT * FROM files ORDER BY ts DESC"):
            bs = [b for b in (f["batches"] or "").split(",") if b]
            seen.update(bs)
            st = "لغو شده" if bs and all(undone.get(b) for b in bs) else "ثبت شده"
            out.append(dict(id=f["id"], ts=f["ts"], kind=FILE_KINDS.get(f["kind"], f["kind"]), name=f["name"],
                            stored=f["stored"], size=f["size"], rows=f["rows"], user=f["user"] or "", st=st, batches=bs,
                            undone=st == "لغو شده"))
        # before 3.2: only the batch remembers the file name
        for b in self.db.q("SELECT * FROM batches WHERE COALESCE(file_name,'')<>'' ORDER BY ts DESC"):
            if b["id"] in seen:
                continue
            kind = "bulk" if (b["note"] or "") == "اکسل گروهی" else b["kind"]
            out.append(dict(id="b:" + b["id"], ts=b["ts"], kind=FILE_KINDS.get(kind, KIND_NAMES.get(kind, kind)),
                            name=b["file_name"], stored="", size=None, rows=b["rows"], user=b["computer"] or "",
                            st="لغو شده" if b["undone"] else "ثبت شده (بدون نسخه)", batches=[b["id"]], undone=bool(b["undone"])))
        out.sort(key=lambda x: x["ts"] or "", reverse=True)
        return out

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        t = L.norm_search(self.q.get()) if self.q.get().strip() else ""
        k = self.kind.get()
        self._items = {}
        n = 0
        for it in self.items():
            if k != "همه" and it["kind"] != k:
                continue
            if t and t not in L.norm_search("%s %s %s" % (it["name"], it["user"], it["kind"])):
                continue
            self._items[it["id"]] = it
            tags = ("undone",) if it["undone"] else (("nocopy",) if not it["stored"] else ())
            sz = it["size"]
            self.tv.insert("", "end", iid=it["id"], tags=tags, values=(
                it["st"], it["user"], fmt_g(it["rows"]) if it["rows"] else "",
                ("%.0f KB" % (sz / 1024.0)) if sz else "", it["name"], it["kind"], jdate(it["ts"], True)))
            n += 1
        self.sum.configure(text="%d فایل" % n)

    def cur(self):
        s = self.tv.selection()
        return self._items.get(s[0]) if s else None

    def path_of(self, it):
        if not it or not it["stored"]:
            return None
        p = os.path.join(files_dir(self.db), it["stored"])
        return p if os.path.exists(p) else None

    def open_file(self):
        it = self.cur()
        if not it:
            return
        p = self.path_of(it)
        if not p:
            return messagebox.showinfo(self.title(), "از این فایل نسخه‌ای نگه داشته نشده (قبل از نسخه‌ی ۳.۲ ثبت شده) "
                                                     "یا هنوز روی این کامپیوتر از Google Drive نرسیده.", parent=self)
        L.open_path(p)

    def save_copy(self):
        it = self.cur()
        p = self.path_of(it)
        if not p:
            return self.open_file()
        dst = filedialog.asksaveasfilename(parent=self, initialfile=it["name"])
        if dst:
            shutil.copy2(p, dst)
            self.app.toast("✓ ذخیره شد")

    def undo(self):
        it = self.cur()
        if not it:
            return
        bs = [b for b in it["batches"] if not self.db.one("SELECT undone FROM batches WHERE id=?", (b,))["undone"]] \
            if it["batches"] else []
        if not bs:
            return messagebox.showinfo(self.title(), "ثبت این فایل قبلاً لغو شده.", parent=self)
        if not messagebox.askyesno(self.title(), "همه‌ی تغییرات فایل «%s» برگردانده شود؟" % it["name"], parent=self):
            return
        for b in bs:
            undo_batch(self.app, b, confirm=False)
        self.fill()
        self.app.toast("✓ ثبت فایل لغو شد")

    def open_dir(self):
        os.makedirs(files_dir(self.db), exist_ok=True)
        L.open_path(files_dir(self.db))


# --------------------------------------------------------------------------- shop testers (3.4)
JMONTHS = ("فروردین", "اردیبهشت", "خرداد", "تیر", "مرداد", "شهریور", "مهر", "آبان", "آذر", "دی", "بهمن", "اسفند")


def jmonth_label(key):
    """'1405/09' -> 'آذر ۱۴۰۵'"""
    try:
        y, m = key.split("/")
        return "%s %s" % (JMONTHS[int(m) - 1], y)
    except (ValueError, IndexError):
        return key


def price_at(prices, ts):
    """price valid at a moment: the last one on/before ts, else the first later one"""
    if not prices:
        return None
    before = [p for p in prices if (p["date"] or "") <= (ts or "")]
    p = before[-1] if before else prices[0]
    return p["price"]


def tester_cost(db, prow, grams, ts, alc_prices=None):
    """cost of `grams` edged perfume: oil share × oil price (+ alcohol share × alcohol price if known)"""
    ratio = db.par(prow, "alcohol_ratio")
    oil_g = grams / (1 + ratio)
    op = price_at(prow.get("prices") or [], ts)
    if op is None:
        return None
    cost = oil_g * op
    if alc_prices:
        ap = price_at(alc_prices, ts)
        if ap:
            cost += (grams - oil_g) * ap
    return cost


def tester_rows(app):
    """all shop-tester refills (not undone) with perfume row and cost"""
    db = app.db
    perf = {r["code"]: r for r in app.rows}
    alc = alcohol_material(db)
    alc_prices = [p for p in db.q("SELECT * FROM prices WHERE code=? ORDER BY date, id", ("M:" + alc["id"],))] if alc else []
    out = []
    for m in db.q("SELECT m.*, b.undone bu FROM movements m JOIN batches b ON b.id=m.batch WHERE m.kind='tester' "
                  "AND b.undone=0 AND COALESCE(m.undone,0)=0 ORDER BY m.ts DESC, m.id DESC"):
        p = perf.get(m["code"])
        g = -(m["edged"] or 0)
        out.append(dict(m=m, code=m["code"], p=p, grams=g, ml=m["qty"], month=jdate(m["ts"])[:7],
                        cost=tester_cost(db, p, g, m["ts"], alc_prices) if p else None))
    return out


class TesterPage(Page):
    """refilling the shop testers (sprayed by customers) from edged perfume, and what they cost per month"""
    KEY = "testers"

    def __init__(self, app, prefill=None):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("تستر فروشگاه")
        self.lines = []
        self.money, self.totals = app.can("prices"), app.can("view_totals")
        F = app.F
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        ttk.Label(m, text="هر بار که تستر ویترین یک عطر را از عطر ادج‌شده پر می‌کنید اینجا ثبت کنید. همان مقدار از ادج‌شده کم "
                          "می‌شود و پایین صفحه مصرف و هزینه‌ی تسترها ماه‌به‌ماه حساب می‌شود.",
                  style="App.TLabel", foreground=P["muted"], wraplength=1000, justify="right").pack(anchor="e")
        top = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        top.pack(fill="x", pady=(8, 0))
        f = ttk.Frame(top, padding=10)
        f.pack(fill="x")
        rows = sorted(app.rows, key=lambda x: code_key(x["code"]))
        self.labels = [item_label(x) for x in rows]
        self.by_label = LabelMap((item_label(x), x["code"]) for x in rows)
        ttk.Label(f, text="عطر:").grid(row=0, column=7, sticky="e")
        self.item = tk.StringVar()
        self.cb = ttk.Combobox(f, textvariable=self.item, values=self.labels[:300], width=36, justify="right")
        self.cb.grid(row=0, column=6, padx=4)
        self.cb.bind("<<ComboboxSelected>>", lambda e: self.on_item())
        Suggest(self.cb, self.item, lambda: self.labels, self.pick, width=480)
        ttk.Label(f, text="مقدار:").grid(row=0, column=5, sticky="e")
        self.qty = tk.StringVar()
        self.qe = ttk.Entry(f, textvariable=self.qty, width=7, justify="center")
        self.qe.grid(row=0, column=4, padx=4)
        self.qe.bind("<Return>", lambda e: self.add())
        self.unit = tk.StringVar(value="میل")
        ttk.Combobox(f, textvariable=self.unit, values=["میل", "گرم"], width=5, state="readonly",
                     justify="center").grid(row=0, column=3, padx=4)
        ttk.Label(f, text="تاریخ:").grid(row=1, column=7, sticky="e", pady=(6, 0))
        self.date = tk.StringVar(value=today_j())
        ttk.Entry(f, textvariable=self.date, width=11, justify="center").grid(row=1, column=6, sticky="e", padx=4, pady=(6, 0))
        ttk.Label(f, text="توضیح:").grid(row=1, column=5, sticky="e", pady=(6, 0))
        self.note = tk.StringVar()
        ttk.Entry(f, textvariable=self.note, width=24, justify="right").grid(row=1, column=2, columnspan=3, sticky="ew",
                                                                           padx=4, pady=(6, 0))
        ttk.Button(f, text="+ افزودن", style="Accent.TButton", command=self.add).grid(row=0, column=0, rowspan=2, padx=(8, 0))
        self.hint = ttk.Label(f, text="", style="Muted.TLabel")
        self.hint.grid(row=2, column=2, columnspan=6, sticky="e", pady=(4, 0))
        self.ltv = _card_tree(m, (("note", "توضیح", 200), ("cost", "هزینه", 110), ("g", "گرم", 70), ("ml", "میل", 70),
                                  ("date", "تاریخ", 90), ("name", "عطر", 300)), None,
                              anchors={"name": "e", "note": "e"}, stretch=("name",))
        if not self.money:
            self.ltv["displaycolumns"] = ("note", "g", "ml", "date", "name")
        self.ltv.bind("<Delete>", lambda e: self.remove())
        self.ltv.master.pack_configure(expand=False)
        self.ltv.configure(height=3)
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(6, 0))
        self.ok_btn = ttk.Button(bar, text="ثبت لیست", style="Accent.TButton", command=self.apply)
        self.ok_btn.pack(side="left")
        ttk.Button(bar, text="حذف ردیف", command=self.remove).pack(side="left", padx=8)
        # ---- report
        hb = ttk.Frame(m, style="App.TFrame")
        hb.pack(fill="x", pady=(12, 0))
        ttk.Label(hb, text="مصرف تسترها", style="App.TLabel", font=F["head"]).pack(side="right")
        ttk.Label(hb, text="ماه:", style="App.TLabel").pack(side="right", padx=(16, 4))
        self.month = tk.StringVar()
        self.mcb = ttk.Combobox(hb, textvariable=self.month, state="readonly", width=16, justify="right")
        self.mcb.pack(side="right")
        self.mcb.bind("<<ComboboxSelected>>", lambda e: self.fill())
        if app.can("export"):
            ttk.Button(hb, text="خروجی اکسل", command=self.export).pack(side="left")
        nb = ttk.Notebook(m)
        nb.pack(fill="both", expand=True, pady=(6, 0))
        t1 = ttk.Frame(nb, padding=4)
        nb.add(t1, text="جمع هر عطر")
        self.stv = _card_tree(t1, (("cost", "هزینه", 120), ("g", "گرم", 80), ("ml", "میل", 80), ("n", "دفعات پر کردن", 100),
                                   ("name", "عطر", 300), ("code", "کد", 60)), None, anchors={"name": "e"}, stretch=("name",))
        t2 = ttk.Frame(nb, padding=4)
        nb.add(t2, text="ریز پر کردن‌ها")
        self.dtv = _card_tree(t2, (("note", "توضیح", 220), ("cost", "هزینه", 110), ("g", "گرم", 70),
                                   ("name", "عطر", 280), ("code", "کد", 60), ("date", "تاریخ", 90)), None,
                              anchors={"name": "e", "note": "e"}, stretch=("name",))
        if not self.money:
            self.stv["displaycolumns"] = ("g", "ml", "n", "name", "code")
            self.dtv["displaycolumns"] = ("note", "g", "name", "code", "date")
        self.sum = ttk.Label(m, text="", style="App.TLabel")
        self.sum.pack(anchor="e", pady=(4, 0))
        self.fill_lines()
        self.fill_months()
        self.fill()
        r = {x["code"]: x for x in app.rows}.get(prefill) if prefill else None
        if r:
            self.pick(item_label(r))
        else:
            self.cb.focus_set()

    def on_app_refresh(self):
        self.fill_months()
        self.fill()

    # ---- entry
    def pick(self, lb):
        self.item.set(lb)
        self.on_item()
        self.qe.focus_set()
        self.qe.select_range(0, "end")

    def on_item(self):
        code = self.by_label.get(self.item.get())
        if not code:
            return self.hint.configure(text="")
        last = self.db.one("SELECT m.qty, m.edged, m.ts FROM movements m JOIN batches b ON b.id=m.batch WHERE m.kind='tester' "
                           "AND m.code=? AND b.undone=0 AND COALESCE(m.undone,0)=0 ORDER BY m.ts DESC LIMIT 1", (code,))
        p = {x["code"]: x for x in self.app.rows}.get(code)
        txt = "ادج‌شده‌ی الان: %s" % fmt_weight((p or {}).get("edged") or 0)
        if last:
            txt += "   ·   آخرین پر کردن: %s، %s میل" % (jdate(last["ts"]), fmt_g(last["qty"] or 0))
            if not self.qty.get():
                self.qty.set(fmt_g(last["qty"] or 0).replace(",", ""))
                self.unit.set("میل")
        self.hint.configure(text=txt)

    def add(self):
        code = self.by_label.get(self.item.get())
        if not code:
            return messagebox.showwarning(self.title(), "عطر را از لیست انتخاب کنید (کد یا اسم را تایپ کنید).", parent=self)
        q = num(self.qty.get())
        if not q or q <= 0:
            return messagebox.showwarning(self.title(), "مقدار را وارد کنید.", parent=self)
        d = parse_jdate(self.date.get())
        if not d:
            return messagebox.showwarning(self.title(), "تاریخ درست نیست (مثلاً %s)." % today_j(), parent=self)
        p = {x["code"]: x for x in self.app.rows}[code]
        dens = self.db.par(p, "density")
        ml, g = (q, q * dens) if self.unit.get() == "میل" else (q / dens if dens else q, q)
        self.lines.append(dict(code=code, label=self.item.get(), ml=ml, g=g, ts=d, note=self.note.get().strip(),
                               cost=tester_cost(self.db, p, g, d)))
        self.item.set("")
        self.qty.set("")
        self.note.set("")
        self.hint.configure(text="")
        self.fill_lines()
        self.cb.focus_set()

    def remove(self):
        for iid in sorted(self.ltv.selection(), key=int, reverse=True):
            del self.lines[int(iid)]
        self.fill_lines()

    def fill_lines(self):
        self.ltv.delete(*self.ltv.get_children())
        for i, ln in enumerate(self.lines):
            self.ltv.insert("", "end", iid=str(i), values=(ln["note"], fmt_money(ln["cost"]) if ln["cost"] else "—",
                                                           fmt_g(ln["g"]), fmt_g(ln["ml"]), jdate(ln["ts"]), ln["label"]))
        self.ok_btn.configure(state="normal" if self.lines else "disabled",
                              text=("ثبت %d ردیف" % len(self.lines)) if self.lines else "ثبت لیست")

    def apply(self):
        if not self.lines:
            return
        perf = {r["code"]: r for r in self.app.rows}
        need = {}
        for ln in self.lines:
            need[ln["code"]] = need.get(ln["code"], 0) + ln["g"]
        neg = ["%s (ادج‌شده %s، لازم %s)" % (c, fmt_g(perf[c]["edged"] or 0), fmt_g(g)) for c, g in need.items()
               if g > (perf[c]["edged"] or 0) + 1e-6]
        if neg and not messagebox.askyesno(self.title(), "ادج‌شده‌ی این‌ها منفی می‌شود:\n%s\n\nباز هم ثبت شود؟"
                                           % "\n".join(neg[:15]), parent=self):
            return
        with self.db.tx("پر کردن تستر فروشگاه: " + "، ".join("%s %s میل" % (ln["code"], fmt_g(ln["ml"]))
                                                             for ln in self.lines[:15])) as con:
            b = self.app.new_batch(con, "tester", len(self.lines), note="تستر فروشگاه")
            for ln in self.lines:
                self.app.move(con, b, "tester", ln["code"], edged=-ln["g"], qty=round(ln["ml"], 2), volume="تستر فروشگاه",
                              note=("پر کردن تستر فروشگاه" + (" — " + ln["note"] if ln["note"] else "")), ts=ln["ts"])
        n = len(self.lines)
        self.lines = []
        self.fill_lines()
        self.app.refresh()
        self.fill_months()
        self.fill()
        self.app.toast("✓ %d تستر پر شد (از ادج‌شده کم شد)" % n, self.app.last_batch())

    # ---- report
    def fill_months(self):
        rows = tester_rows(self.app)
        keys = sorted({r["month"] for r in rows if r["month"]}, reverse=True)
        cur = jdate(now_iso())[:7]
        if cur not in keys:
            keys.insert(0, cur)
        self.month_keys = keys
        vals = [jmonth_label(k) for k in keys] + ["همه‌ی ماه‌ها"]
        self.mcb.configure(values=vals)
        if self.month.get() not in vals:
            self.month.set(vals[0])
        self._rows = rows

    def selected_rows(self):
        lbl = self.month.get()
        if lbl == "همه‌ی ماه‌ها":
            return self._rows
        key = {jmonth_label(k): k for k in self.month_keys}.get(lbl)
        return [r for r in self._rows if r["month"] == key]

    def fill(self):
        rows = self.selected_rows()
        agg = {}
        for r in rows:
            d = agg.setdefault(r["code"], {"code": r["code"], "p": r["p"], "n": 0, "g": 0.0, "ml": 0.0, "cost": 0.0, "nocost": False})
            d["n"] += 1
            d["g"] += r["grams"]
            d["ml"] += r["ml"] or 0
            if r["cost"] is None:
                d["nocost"] = True
            else:
                d["cost"] += r["cost"]
        self.stv.delete(*self.stv.get_children())
        for d in sorted(agg.values(), key=lambda d: -d["g"]):
            p = d["p"]
            self.stv.insert("", "end", values=(fmt_money(d["cost"]) + (" +؟" if d["nocost"] and d["cost"] else "") if d["cost"]
                                               else "بدون قیمت", fmt_g(d["g"]), fmt_g(d["ml"]), d["n"],
                                               ("%s %s" % (p["brand"] or "", p["name"] or "")).strip() if p else "", d["code"]))
        self.dtv.delete(*self.dtv.get_children())
        for r in rows:
            m = r["m"]
            p = r["p"]
            self.dtv.insert("", "end", values=(m["note"] or "", fmt_money(r["cost"]) if r["cost"] else "—",
                                               fmt_g(r["grams"]), ("%s %s" % (p["brand"] or "", p["name"] or "")).strip() if p else "",
                                               r["code"], jdate(m["ts"])))
        parts = ["%d عطر" % len(agg), "%d بار پر کردن" % len(rows)]
        if self.totals:
            parts.append("%s میل" % fmt_g(sum(d["ml"] for d in agg.values())))
        if self.money:
            tot = sum(d["cost"] for d in agg.values())
            miss = sum(1 for d in agg.values() if d["nocost"])
            parts.append("هزینه‌ی تسترها: %s" % fmt_money(tot) + (" (%d عطر قیمت خرید ندارد)" % miss if miss else ""))
        self.sum.configure(text="   ·   ".join(parts) + "   —   " + self.month.get())

    def export(self):
        rows = self.selected_rows()
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="تستر-فروشگاه-%s.xlsx" % self.month.get().replace(" ", "-"),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "جمع هر عطر"
        ws.append(["تستر فروشگاه — %s" % self.month.get()])
        ws.append(["کد", "عطر", "دفعات", "میل", "گرم"] + (["هزینه"] if self.money else []))
        agg = {}
        for r in rows:
            d = agg.setdefault(r["code"], [r["code"], ("%s %s" % (r["p"]["brand"] or "", r["p"]["name"] or "")).strip()
                                           if r["p"] else "", 0, 0.0, 0.0, 0.0])
            d[2] += 1
            d[3] += r["ml"] or 0
            d[4] += r["grams"]
            d[5] += r["cost"] or 0
        for d in sorted(agg.values(), key=lambda d: -d[4]):
            ws.append(d[:5] + ([round(d[5])] if self.money else []))
        if self.totals or self.money:
            n = ws.max_row
            ws.append(["", "جمع", "=SUM(C3:C%d)" % n, "=SUM(D3:D%d)" % n, "=SUM(E3:E%d)" % n] +
                      (["=SUM(F3:F%d)" % n] if self.money else []))
        _xl_style(ws, 2, 6 if self.money else 5, [8, 36, 10, 10, 10, 14])
        ws2 = wb.create_sheet("ریز")
        ws2.append(["تاریخ", "کد", "عطر", "میل", "گرم"] + (["هزینه"] if self.money else []) + ["توضیح"])
        for r in rows:
            ws2.append([jdate(r["m"]["ts"]), r["code"], ("%s %s" % (r["p"]["brand"] or "", r["p"]["name"] or "")).strip()
                        if r["p"] else "", r["ml"], round(r["grams"], 1)] + ([round(r["cost"]) if r["cost"] else None]
                                                                              if self.money else []) + [r["m"]["note"] or ""])
        _xl_style(ws2, 1, 7 if self.money else 6, [11, 8, 34, 8, 8, 12, 30])
        wb.save(p)
        L.open_path(p)


# --------------------------------------------------------------------------- ready-packed bottles (3.2)
READY_OPS = (("pack", "بسته‌بندی (از ادج‌شده کم شود)"),
             ("in", "ورود آماده (از ادج‌شده کم نشود)"),
             ("out", "خروج آماده (خراب، هدیه، نمونه…)"),
             ("unpack", "باز کردن و برگرداندن به ادج‌شده"))
READY_OP_NAME = dict(READY_OPS)


def ready_effects(app, code, rk, n, op):
    """(edged grams, ready count, {material: qty}) of one ready-bottle operation"""
    p = {r["code"]: r for r in app.rows}.get(code)
    sz = {k: (v, b) for k, v, b in READY_SIZES}[rk]
    g = app.db.usage(p, sz[0], sz[1]) * n if p else 0.0
    mats = {}
    if op == "pack":
        for mm in material_rows(app.db):
            u = mm["use_" + rk] if mm["active"] else None
            if u:
                mats[mm["id"]] = -u * n
        return -g, n, mats
    if op == "unpack":
        return g, -n, mats
    if op == "in":
        return 0.0, n, mats
    return 0.0, -n, mats


def apply_ready_lines(app, lines, desc_extra=""):
    """lines: dict(code, rk, n, op, note) -> one batch per family (pack / ready_adj); returns batch ids"""
    if not lines:
        return []
    groups = {}
    for ln in lines:
        groups.setdefault("pack" if ln["op"] in ("pack", "unpack") else "ready_adj", []).append(ln)
    bids = []
    with app.db.tx("عطرهای آماده: " + "، ".join("%s %s %s×%s" % (READY_OP_NAME[ln["op"]].split(" (")[0], ln["code"],
                                                                     SIZE_NAME[ln["rk"]], fmt_g(ln["n"]))
                                                 for ln in lines[:12]) + desc_extra) as con:
        for kind, lns in groups.items():
            b = app.new_batch(con, kind, len(lns), note="عطرهای آماده")
            bids.append(b)
            for ln in lns:
                de, dr, mats = ready_effects(app, ln["code"], ln["rk"], ln["n"], ln["op"])
                app.move(con, b, kind, ln["code"], edged=de, qty=ln["n"], volume=SIZE_NAME[ln["rk"]],
                         note=(READY_OP_NAME[ln["op"]].split(" (")[0] + (" — " + ln["note"] if ln.get("note") else "")),
                         ready=dr, rsize=ln["rk"])
                for mid, q in mats.items():
                    mat_move(con, b, mid, q, "بسته‌بندی آماده %s" % ln["code"])
    app.refresh()
    return bids


class ReadyDialog(Dialog):
    """ready bottles of one perfume: pack from edged perfume, or correct the counts"""

    def __init__(self, app, code):
        p = {r["code"]: r for r in app.rows}.get(code)
        super().__init__(app, "عطر آماده — %s" % item_label(p))
        self.code, self.p = code, p
        F = app.F
        ttk.Label(self.body, text="شیشه‌های آماده‌ی بسته‌بندی‌شده جزو موجودی این عطر حساب می‌شوند.\n"
                                  "«بسته‌بندی»: از عطر ادج‌شده (و مواد اولیه‌ی آن حجم) کم و به آماده‌ها اضافه می‌شود.\n"
                                  "«شمارش»: تعداد واقعی را بنویسید؛ فقط تعداد آماده‌ها عوض می‌شود.",
                  style="Muted.TLabel", justify="right").grid(row=0, column=0, columnspan=2, sticky="e")
        g = ttk.Frame(self.body)
        g.grid(row=1, column=0, columnspan=2, sticky="e", pady=(10, 0))
        heads = ("حجم", "الان", "بسته‌بندی کن (تعداد)", "شمارش: تعداد واقعی")
        for j, h in enumerate(heads):
            ttk.Label(g, text=h, font=F["bold"]).grid(row=0, column=3 - j, padx=8, sticky="e")
        self.v_pack, self.v_count = {}, {}
        for i, (k, vol, body) in enumerate(READY_SIZES, start=1):
            have = p.get("r_" + k) or 0
            ttk.Label(g, text=SIZE_NAME[k]).grid(row=i, column=3, padx=8, sticky="e", pady=2)
            ttk.Label(g, text=fmt_g(have) if have else "—", foreground=P["copper"]).grid(row=i, column=2, padx=8)
            self.v_pack[k] = tk.StringVar()
            ttk.Entry(g, textvariable=self.v_pack[k], width=7, justify="center").grid(row=i, column=1, padx=8)
            self.v_count[k] = tk.StringVar(value=fmt_g(have).replace(",", ""))
            ttk.Entry(g, textvariable=self.v_count[k], width=7, justify="center").grid(row=i, column=0, padx=8)
        self.info = ttk.Label(self.body, text="ادج‌شده‌ی الان: %s" % fmt_weight(p["edged"] or 0), style="Muted.TLabel")
        self.info.grid(row=2, column=0, columnspan=2, sticky="e", pady=(8, 0))
        self.r = 3
        self.note = self.row("توضیح (اختیاری):", self.entry("", 30))
        bb = ttk.Frame(self, padding=(16, 0, 16, 16))
        bb.pack(fill="x")
        ttk.Button(bb, text="ثبت بسته‌بندی", style="Accent.TButton", command=self.do_pack).pack(side="right")
        ttk.Button(bb, text="ثبت شمارش", command=self.do_count).pack(side="right", padx=8)
        ttk.Button(bb, text="بستن", command=self.destroy).pack(side="left")
        self.place()

    def do_pack(self):
        lines = []
        need = 0.0
        for k, v in self.v_pack.items():
            n = num(v.get())
            if n is None:
                continue
            if n < 0 or n != int(n):
                return self.err("تعداد بسته‌بندی باید عدد صحیح مثبت باشد.")
            if n:
                lines.append(dict(code=self.code, rk=k, n=int(n), op="pack", note=self.note.var.get().strip()))
                need += -ready_effects(self.app, self.code, k, int(n), "pack")[0]
        if not lines:
            return self.err("جلوی حجم‌هایی که بسته‌بندی شده، تعداد بنویسید.")
        if need > (self.p["edged"] or 0) + 1e-6 and not messagebox.askyesno(
                self.title(), "برای این بسته‌بندی %s عطر ادج‌شده لازم است ولی %s هست؛ ادج‌شده منفی می‌شود.\nباز هم ثبت شود؟"
                % (fmt_weight(need), fmt_weight(self.p["edged"] or 0)), parent=self):
            return
        bids = apply_ready_lines(self.app, lines)
        self.destroy()
        self.app.toast("✓ بسته‌بندی %s ثبت شد" % self.code, bids)

    def do_count(self):
        lines = []
        for k, v in self.v_count.items():
            n = num(v.get())
            if n is None:
                continue
            if n < 0 or n != int(n):
                return self.err("تعداد آماده‌ها باید عدد صحیح (صفر یا بیشتر) باشد.")
            d = int(n) - int(self.p.get("r_" + k) or 0)
            if d:
                lines.append(dict(code=self.code, rk=k, n=abs(d), op="in" if d > 0 else "out",
                                  note=("شمارش: " + self.note.var.get().strip()).strip(": ")))
        if not lines:
            return self.err("تعدادی عوض نشده.")
        bids = apply_ready_lines(self.app, lines)
        self.destroy()
        self.app.toast("✓ تعداد آماده‌های %s اصلاح شد" % self.code, bids)


class ReadyPage(Page):
    """all ready-packed bottles in one place, and packing / entering many at once"""
    KEY = "ready"

    def __init__(self, app):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("عطرهای آماده (بسته‌بندی‌شده)")
        self.lines = []
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        F = app.F
        ttk.Label(m, text="شیشه‌های آماده جزو موجودی هر عطر حساب می‌شوند (در «کل موجودی»، روز تا اتمام و پیشنهاد سفارش). "
                          "در ثبت فروش، برای عطری که آماده دارد می‌پرسد از آماده فروخته شده یا نه.",
                  style="App.TLabel", foreground=P["muted"], wraplength=1000, justify="right").pack(anchor="e")
        # ---- entry
        top = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        top.pack(fill="x", pady=(8, 0))
        f = ttk.Frame(top, padding=10)
        f.pack(fill="x")
        rows = sorted(app.rows, key=lambda x: code_key(x["code"]))
        self.labels = [item_label(x) for x in rows]
        self.by_label = LabelMap((item_label(x), x["code"]) for x in rows)
        ttk.Label(f, text="عطر:").grid(row=0, column=7, sticky="e")
        self.item = tk.StringVar()
        self.cb = ttk.Combobox(f, textvariable=self.item, values=self.labels[:300], width=36, justify="right")
        self.cb.grid(row=0, column=6, padx=4)
        Suggest(self.cb, self.item, lambda: self.labels, lambda lb: (self.item.set(lb), self.qe.focus_set()), width=480)
        ttk.Label(f, text="حجم:").grid(row=0, column=5, sticky="e")
        self.size = tk.StringVar(value=SIZE_NAME["30"])
        ttk.Combobox(f, textvariable=self.size, values=[n for _, n in SIZE_KEYS], width=9, state="readonly",
                     justify="right").grid(row=0, column=4, padx=4)
        ttk.Label(f, text="تعداد:").grid(row=0, column=3, sticky="e")
        self.qty = tk.StringVar(value="1")
        self.qe = ttk.Entry(f, textvariable=self.qty, width=5, justify="center")
        self.qe.grid(row=0, column=2, padx=4)
        self.qe.bind("<Return>", lambda e: self.add())
        ttk.Label(f, text="کار:").grid(row=1, column=7, sticky="e", pady=(6, 0))
        self.op = tk.StringVar(value=READY_OPS[0][1])
        ttk.Combobox(f, textvariable=self.op, values=[n for _, n in READY_OPS], width=36, state="readonly",
                     justify="right").grid(row=1, column=6, padx=4, pady=(6, 0))
        ttk.Label(f, text="توضیح:").grid(row=1, column=5, sticky="e", pady=(6, 0))
        self.note = tk.StringVar()
        ttk.Entry(f, textvariable=self.note, width=24, justify="right").grid(row=1, column=2, columnspan=3, sticky="ew",
                                                                           padx=4, pady=(6, 0))
        ttk.Button(f, text="+ افزودن", style="Accent.TButton", command=self.add).grid(row=0, column=0, rowspan=2, padx=(8, 0))
        self.ltv = _card_tree(m, (("note", "توضیح", 180), ("eff", "اثر روی موجودی", 230), ("n", "تعداد", 60),
                                  ("size", "حجم", 80), ("op", "کار", 200), ("name", "عطر", 260)), None,
                              anchors={"name": "e", "note": "e", "op": "e", "eff": "e"}, stretch=("name",))
        self.ltv.bind("<Delete>", lambda e: self.remove())
        self.ltv.master.pack_configure(expand=False)
        self.ltv.configure(height=4)
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=(6, 0))
        self.ok_btn = ttk.Button(bar, text="ثبت لیست", style="Accent.TButton", command=self.apply)
        self.ok_btn.pack(side="left")
        ttk.Button(bar, text="حذف ردیف", command=self.remove).pack(side="left", padx=8)
        # ---- current ready stock
        hb = ttk.Frame(m, style="App.TFrame")
        hb.pack(fill="x", pady=(12, 0))
        ttk.Label(hb, text="آماده‌های الان", style="App.TLabel", font=F["head"]).pack(side="right")
        self.f_text = tk.StringVar()
        e = ttk.Entry(hb, textvariable=self.f_text, width=16, justify="right")
        e.pack(side="right", padx=(14, 4))
        e.bind("<KeyRelease>", lambda ev: self.fill())
        ttk.Label(hb, text="🔍", style="App.TLabel").pack(side="right")
        self.only = tk.BooleanVar(value=True)
        ttk.Checkbutton(hb, text="فقط عطرهایی که آماده دارند", variable=self.only, command=self.fill).pack(side="right", padx=10)
        if app.can("export"):
            ttk.Button(hb, text="خروجی اکسل", command=self.export).pack(side="left")
        cols = [("total", "جمع شیشه", 80)] + [("s" + k, n, 70) for k, n in reversed(SIZE_KEYS)] + \
               [("edged", "ادج‌شده", 85), ("name", "عطر", 260), ("code", "کد", 60)]
        self.tv = _card_tree(m, cols, None, anchors={"name": "e"}, stretch=("name",))
        self.tv.bind("<Double-1>", lambda e: self.open_sel())
        self.sum = ttk.Label(m, text="", style="App.TLabel")
        self.sum.pack(anchor="e", pady=(4, 0))
        ttk.Label(m, text="دوبار کلیک روی یک عطر: بسته‌بندی یا شمارش آماده‌های همان عطر.", style="App.TLabel",
                  foreground=P["muted"]).pack(anchor="e")
        self.fill_lines()
        self.fill()
        self.cb.focus_set()

    def on_app_refresh(self):
        self.fill()

    def add(self):
        code = self.by_label.get(self.item.get())
        if not code:
            return messagebox.showwarning(self.title(), "عطر را از لیست انتخاب کنید (کد یا اسم را تایپ کنید).", parent=self)
        rk = {n: k for k, n in SIZE_KEYS}.get(self.size.get())
        n = num(self.qty.get())
        if not rk or not n or n <= 0 or n != int(n):
            return messagebox.showwarning(self.title(), "حجم و تعداد (عدد صحیح) را درست وارد کنید.", parent=self)
        op = {n_: k for k, n_ in READY_OPS}[self.op.get()]
        self.lines.append(dict(code=code, rk=rk, n=int(n), op=op, note=self.note.get().strip(), label=self.item.get()))
        self.item.set("")
        self.qty.set("1")
        self.fill_lines()
        self.cb.focus_set()

    def remove(self):
        for iid in sorted(self.ltv.selection(), key=int, reverse=True):
            del self.lines[int(iid)]
        self.fill_lines()

    def fill_lines(self):
        self.ltv.delete(*self.ltv.get_children())
        for i, ln in enumerate(self.lines):
            de, dr, mats = ready_effects(self.app, ln["code"], ln["rk"], ln["n"], ln["op"])
            eff = "آماده %s%s" % ("+" if dr > 0 else "−", fmt_g(abs(dr)))
            if de:
                eff += "، ادج‌شده %s%s گرم" % ("+" if de > 0 else "−", fmt_g(abs(de)))
            self.ltv.insert("", "end", iid=str(i), values=(ln["note"], eff, fmt_g(ln["n"]), SIZE_NAME[ln["rk"]],
                                                           READY_OP_NAME[ln["op"]].split(" (")[0], ln["label"]))
        self.ok_btn.configure(state="normal" if self.lines else "disabled",
                              text=("ثبت %d ردیف" % len(self.lines)) if self.lines else "ثبت لیست")

    def apply(self):
        if not self.lines:
            return
        perf = {r["code"]: r for r in self.app.rows}
        left = {}
        for ln in self.lines:
            k = (ln["code"], ln["rk"])
            left.setdefault(k, perf[ln["code"]].get("r_" + ln["rk"]) or 0)
            left[k] += ready_effects(self.app, ln["code"], ln["rk"], ln["n"], ln["op"])[1]
        neg = ["%s %s" % (c, SIZE_NAME[k]) for (c, k), v in left.items() if v < 0]
        if neg and not messagebox.askyesno(self.title(), "تعداد آماده‌ی این‌ها منفی می‌شود:\n%s\n\nباز هم ثبت شود؟"
                                           % "\n".join(neg[:15]), parent=self):
            return
        bids = apply_ready_lines(self.app, self.lines)
        n = len(self.lines)
        self.lines = []
        self.fill_lines()
        self.fill()
        self.app.toast("✓ %d ردیف آماده ثبت شد" % n, bids)

    def rows(self):
        t = L.norm_search(self.f_text.get()) if self.f_text.get().strip() else ""
        out = []
        for r in sorted(self.app.rows, key=lambda x: code_key(x["code"])):
            rc = ready_counts(r)
            if self.only.get() and not rc:
                continue
            if t and not search_hit(t, r, notes=False):
                continue
            out.append((r, rc))
        return out

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        tot = {k: 0 for k, _ in SIZE_KEYS}
        rows = self.rows()
        for r, rc in rows:
            for k, v in rc.items():
                tot[k] += v
            self.tv.insert("", "end", iid=r["code"], values=[fmt_g(sum(rc.values())) if rc else ""] +
                           [fmt_g(rc[k]) if rc.get(k) else "" for k, _ in reversed(SIZE_KEYS)] +
                           [fmt_g(r["edged"] or 0), ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), r["code"]])
        if self.app.can("view_totals"):
            self.sum.configure(text="%d عطر   ·   %s شیشه‌ی آماده   (%s)" % (
                len(rows), fmt_g(sum(tot.values())), "، ".join("%s: %s" % (n, fmt_g(tot[k])) for k, n in SIZE_KEYS if tot[k])))
        else:
            self.sum.configure(text="%d عطر" % len(rows))

    def open_sel(self):
        s = self.tv.selection()
        if s:
            ReadyDialog(self.app, s[0])

    def export(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="عطرهای-آماده-%s.xlsx" % today_j().replace("/", "-"),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "عطرهای آماده"
        ws.append(["کد", "عطر"] + [n for _, n in SIZE_KEYS] + ["جمع شیشه"])
        for r, rc in self.rows():
            ws.append([int(r["code"]) if str(r["code"]).isdigit() else r["code"],
                       ("%s %s" % (r["brand"] or "", r["name"] or "")).strip()] +
                      [rc.get(k) or None for k, _ in SIZE_KEYS] + [sum(rc.values()) or None])
        _xl_style(ws, 1, 3 + len(SIZE_KEYS), [8, 36] + [10] * len(SIZE_KEYS) + [10])
        wb.save(p)
        L.open_path(p)


# --------------------------------------------------------------------------- automatic daily backup
# =========================================================================== reports (3.5)
def _rc(key, label, kind="text", w=1.0, need=None, on=True, total=False):
    """report column. kind: text, code, num (count), g (grams), money, pct, date, days"""
    return dict(key=key, label=label, kind=kind, w=w, need=need, on=on, total=total)


SALES_GROUPS = ("عطر", "حجم", "روز", "ماه", "کانال", "برند", "ساپلایر", "تگ")


def _iso_range(p):
    a = (parse_jdate(p.get("d0") or "") or "2000-01-01 00:00:00")[:10] + " 00:00:00"
    b = (parse_jdate(p.get("d1") or "") or "2100-01-01 00:00:00")[:10] + " 23:59:59"
    return a, b


def _perf_map(app):
    return {r["code"]: r for r in app.rows}


def _pname(r):
    return ("%s %s" % (r["brand"] or "", r["name"] or "")).strip() if r else ""


def _channel_of(m, bkind):
    c = m["channel"] or {"sale_site": "site", "sale_shop": "shop", "sale_manual": "manual"}.get(bkind, "")
    if c == "site":
        return "سایت"
    if c == "shop":
        return "حضوری"
    if c.startswith("manual"):
        return "دستی" + ((": " + c.split(":", 1)[1]) if ":" in c else "")
    return "—"


def report_sale_lines(app, p):
    """every sale / return line in the period (after the channel and kind filters)"""
    db = app.db
    a, b = _iso_range(p)
    perf = _perf_map(app)
    want = p.get("channel") or "همه"
    kind = p.get("kind") or "همه"
    out = []
    for m in db.q("SELECT m.*, b.kind bkind FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 "
                  "AND COALESCE(m.undone,0)=0 AND m.ts BETWEEN ? AND ? "
                  "AND m.kind IN ('sale_site','sale_shop','sale_manual','return') ORDER BY m.ts, m.id", (a, b)):
        ch = _channel_of(m, m["bkind"])
        if want != "همه" and not ch.startswith(want):
            continue
        sign = -1 if m["kind"] == "return" else 1
        if kind == "فقط فروش" and sign < 0 or kind == "فقط برگشت" and sign > 0:
            continue
        v = str(m["volume"] or "")
        mm = re.search(r"(\d+)", v.translate(_DIGITS))
        vol = int(mm.group(1)) if mm else None
        body = "body" in v.lower() or "بادی" in v
        g = -(m["edged"] or 0)
        pr = perf.get(m["code"])
        if m["ready"] and pr and vol:
            g = db.usage(pr, vol, body) * sign * (m["qty"] or 0)
        out.append(dict(m=m, code=m["code"], p=pr, ch=ch, vol=vol, body=body, sign=sign, qty=sign * (m["qty"] or 0),
                        grams=g, key=size_key(vol, body), ts=m["ts"]))
    return out


def _row_filter(app, p):
    """supplier / tag / search filter for rows that belong to one perfume"""
    sup, tag = p.get("supplier") or "همه", p.get("tag") or "همه"
    t = L.norm_search(p.get("search") or "") if (p.get("search") or "").strip() else ""
    perf = _perf_map(app)

    def ok(code):
        r = perf.get(code)
        if r is None:
            return not (sup != "همه" or tag != "همه" or t)
        if sup != "همه" and (r["supplier"] or "بدون ساپلایر") != sup:
            return False
        if tag != "همه" and tag not in [x["name"] for x in r["tags"]]:
            return False
        if t and not search_hit(t, r, notes=False):
            return False
        return True
    return ok


def _perf_cols(sup=True):
    cols = [_rc("code", "کد", "code", 0.6), _rc("name", "عطر", "text", 2.6)]
    if sup:
        cols.append(_rc("supplier", "ساپلایر", "text", 1.0, need="view_suppliers", on=False))
    return cols


def _perf_vals(r, code):
    return dict(code=code, name=_pname(r) if r else "", supplier=(r["supplier"] if r else "") or "",
                brand=(r["brand"] if r else "") or "")


# ---- sales
def rep_sales(app, p):
    grp = p.get("group") or "عطر"
    ok = _row_filter(app, p)
    perf = _perf_map(app)
    lines = [x for x in report_sale_lines(app, p) if ok(x["code"])]
    agg = {}

    def keys_of(x):
        if grp == "عطر":
            return [x["code"]]
        if grp == "حجم":
            return [vol_text(x["vol"], x["body"]) or "نامشخص"]
        if grp == "روز":
            return [jdate(x["ts"])]
        if grp == "ماه":
            return [jdate(x["ts"])[:7]]
        if grp == "کانال":
            return [x["ch"]]
        if grp == "برند":
            return [((x["p"]["brand"] if x["p"] else "") or "بدون برند").strip()]
        if grp == "ساپلایر":
            return [(x["p"]["supplier"] if x["p"] else "") or "بدون ساپلایر"]
        if grp == "تگ":
            return [t["name"] for t in (x["p"]["tags"] if x["p"] else [])] or ["بدون تگ"]
        return ["—"]

    for x in lines:
        for k in keys_of(x):
            d = agg.get(k)
            if d is None:
                d = agg[k] = dict(key=k, bottles=0.0, returns=0.0, grams=0.0, perfumes=set(),
                                  **{"s" + sk: 0.0 for sk, _ in SIZE_KEYS})
            d["grams"] += x["grams"]
            d["perfumes"].add(x["code"])
            if x["sign"] < 0:
                d["returns"] += -x["qty"]
            d["bottles"] += x["qty"]
            if x["key"]:
                d["s" + x["key"]] += x["qty"]
    if grp == "عطر" and p.get("zero"):
        for r in app.rows:
            if r["active"] and r["code"] not in agg and ok(r["code"]):
                agg[r["code"]] = dict(key=r["code"], bottles=0.0, returns=0.0, grams=0.0, perfumes=set(),
                                      **{"s" + sk: 0.0 for sk, _ in SIZE_KEYS})
    tot_g = sum(d["grams"] for d in agg.values()) or 0
    rows = []
    for d in agg.values():
        row = dict(bottles=d["bottles"], returns=d["returns"], grams=d["grams"], nperf=len(d["perfumes"]),
                   pct=(100.0 * d["grams"] / tot_g) if tot_g else 0.0, **{"s" + sk: d["s" + sk] for sk, _ in SIZE_KEYS})
        if grp == "عطر":
            row.update(_perf_vals(perf.get(d["key"]), d["key"]))
            row["brand"] = (perf[d["key"]]["brand"] if d["key"] in perf else "") or ""
        else:
            row["group"] = jmonth_label(d["key"]) if grp == "ماه" else d["key"]
            row["_sort"] = d["key"]
        rows.append(row)
    if grp in ("روز", "ماه"):
        rows.sort(key=lambda r: r["_sort"])
    else:
        rows.sort(key=lambda r: -r["grams"])
    for i, r in enumerate(rows, 1):
        r["rank"] = i
    if grp == "عطر":
        cols = [_rc("rank", "رتبه", "num", 0.45)] + _perf_cols() + [_rc("brand", "برند", "text", 1.0, on=False)]
    else:
        cols = [_rc("rank", "ردیف", "num", 0.45, on=grp not in ("روز", "ماه")), _rc("group", grp, "text", 1.8),
                _rc("nperf", "تعداد عطر", "num", 0.7)]
    cols += [_rc("s" + k, lbl, "num", 0.6, total=True) for k, lbl in SIZE_KEYS]
    cols += [_rc("bottles", "تعداد کل", "num", 0.7, total=True), _rc("returns", "برگشتی", "num", 0.6, total=True, on=False),
             _rc("grams", "گرم", "g", 0.8, total=True), _rc("pct", "سهم از کل", "pct", 0.7)]
    return cols, rows, "%d ردیف فروش/برگشت در بازه" % len(lines)


def rep_sales_detail(app, p):
    ok = _row_filter(app, p)
    rows = []
    for x in report_sale_lines(app, p):
        if not ok(x["code"]):
            continue
        m = x["m"]
        rows.append(dict(date=m["ts"], ch=("برگشت — " if x["sign"] < 0 else "") + x["ch"], code=x["code"],
                         name=_pname(x["p"]) + ("  (از آماده‌ها)" if m["ready"] else ""), size=vol_text(x["vol"], x["body"]),
                         qty=x["qty"], grams=x["grams"], note=m["note"] or m["ref"] or "",
                         supplier=(x["p"]["supplier"] if x["p"] else "") or ""))
    cols = [_rc("date", "تاریخ", "date", 0.8), _rc("ch", "کانال", "text", 1.0), _rc("code", "کد", "code", 0.55),
            _rc("name", "عطر", "text", 2.4), _rc("supplier", "ساپلایر", "text", 1.0, need="view_suppliers", on=False),
            _rc("size", "حجم", "text", 0.7), _rc("qty", "تعداد", "num", 0.5, total=True),
            _rc("grams", "گرم", "g", 0.6, total=True), _rc("note", "فاکتور / مشتری / توضیح", "text", 1.8)]
    return cols, rows, ""


# ---- consumption
def rep_consumption(app, p):
    db = app.db
    a, b = _iso_range(p)
    ok = _row_filter(app, p)
    perf = _perf_map(app)
    agg = {}
    for m in db.q("SELECT m.code, m.kind, m.oil, m.edged, m.ready, m.qty, m.volume, m.rsize FROM movements m "
                  "JOIN batches b ON b.id=m.batch WHERE b.undone=0 AND COALESCE(m.undone,0)=0 AND m.ts BETWEEN ? AND ?",
                  (a, b)):
        if not ok(m["code"]):
            continue
        d = agg.setdefault(m["code"], dict(sale=0.0, tester=0.0, pack=0.0, waste_oil=0.0, waste_edged=0.0, edge_oil=0.0,
                                           edge_out=0.0, alcohol=0.0, oil_in=0.0, edged_in=0.0))
        k, oil, ed = m["kind"], m["oil"] or 0, m["edged"] or 0
        if k in ("sale_site", "sale_shop", "sale_manual", "return"):
            d["sale"] += -ed
        elif k == "tester":
            d["tester"] += -ed
        elif k in ("pack",):
            d["pack"] += -ed
        elif k == "edge":
            d["edge_oil"] += -oil
            d["edge_out"] += ed
            d["alcohol"] += ed + oil
        elif k == "purchase":
            d["oil_in"] += oil
        elif k == "edged_in":
            d["edged_in"] += ed
        elif k in ("adjust", "count", "import", "ready_adj"):
            d["waste_oil"] += -oil
            d["waste_edged"] += -ed
    rows = []
    for code, d in agg.items():
        r = perf.get(code)
        row = _perf_vals(r, code)
        row.update(d)
        row["used"] = d["sale"] + d["tester"] + d["pack"]
        if any(abs(v) > 1e-9 for v in d.values()):
            rows.append(row)
    rows.sort(key=lambda r: -r["used"])
    cols = _perf_cols() + [
        _rc("sale", "فروش (گرم ادج‌شده)", "g", 0.9, total=True), _rc("tester", "تستر فروشگاه", "g", 0.8, total=True),
        _rc("pack", "بسته‌بندی آماده", "g", 0.8, total=True), _rc("used", "جمع مصرف", "g", 0.8, total=True),
        _rc("edge_oil", "اویل ادج‌شده", "g", 0.8, total=True), _rc("alcohol", "الکل ادج", "g", 0.7, total=True, on=False),
        _rc("edge_out", "ادج‌شده‌ی تولیدی", "g", 0.8, total=True, on=False),
        _rc("oil_in", "ورود اویل", "g", 0.7, total=True, on=False), _rc("edged_in", "ورود ادج‌شده", "g", 0.7, total=True, on=False),
        _rc("waste_edged", "کسری/ضایعات ادج‌شده", "g", 0.9, total=True), _rc("waste_oil", "کسری/ضایعات اویل", "g", 0.8, total=True)]
    return cols, rows, "همه‌ی عددها به گرم است؛ «کسری/ضایعات» مثبت یعنی با اصلاح دستی یا انبارگردانی کم شده، منفی یعنی اضافه شده"


def rep_materials(app, p):
    db = app.db
    a, b = _iso_range(p)
    agg = {}
    for m in db.q("SELECT mm.mat_id, mm.qty, b.kind FROM mat_moves mm JOIN batches b ON b.id=mm.batch "
                  "WHERE b.undone=0 AND mm.ts BETWEEN ? AND ?", (a, b)):
        d = agg.setdefault(m["mat_id"], dict(inn=0.0, out=0.0, sale=0.0))
        q = m["qty"] or 0
        if q > 0:
            d["inn"] += q
        else:
            d["out"] += -q
            if (m["kind"] or "").startswith("sale") or m["kind"] in ("pack",):
                d["sale"] += -q
    rows = []
    for mm in material_rows(db):
        d = agg.get(mm["id"], dict(inn=0.0, out=0.0, sale=0.0))
        if not mm["active"] and not d["inn"] and not d["out"]:
            continue
        rows.append(dict(name=mm["name"], unit=mm["unit"] or "", inn=d["inn"], out=d["out"], sale=d["sale"],
                         stock=mm["stock"] or 0, low=mm["low"], status="کم" if (mm["low"] and (mm["stock"] or 0) < mm["low"]) else ""))
    rows.sort(key=lambda r: -r["out"])
    cols = [_rc("name", "ماده / ملزوم", "text", 2.0), _rc("unit", "واحد", "text", 0.6), _rc("inn", "ورود در بازه", "num", 0.8),
            _rc("out", "مصرف در بازه", "num", 0.8), _rc("sale", "مصرف فروش و بسته‌بندی", "num", 1.0, on=False),
            _rc("stock", "موجودی الان", "num", 0.8), _rc("low", "حد کم", "num", 0.6, on=False), _rc("status", "وضعیت", "text", 0.5)]
    return cols, rows, ""


# ---- stock
def rep_stock_at(app, p):
    db = app.db
    at = (parse_jdate(p.get("d1") or "") or now_iso())[:10] + " 23:59:59"
    ok = _row_filter(app, p)
    after = {}
    for m in db.q("SELECT m.code, m.oil, m.edged, m.ready, m.rsize FROM movements m JOIN batches b ON b.id=m.batch "
                  "WHERE b.undone=0 AND COALESCE(m.undone,0)=0 AND m.ts > ?", (at,)):
        d = after.setdefault(m["code"], {"oil": 0.0, "edged": 0.0, "r": {}})
        d["oil"] += m["oil"] or 0
        d["edged"] += m["edged"] or 0
        if m["ready"] and m["rsize"]:
            d["r"][m["rsize"]] = d["r"].get(m["rsize"], 0) + m["ready"]
    rows = []
    for r in sorted(app.rows, key=lambda r: code_key(r["code"])):
        if not ok(r["code"]) or (not r["active"] and not p.get("zero")):
            continue
        d = after.get(r["code"], {"oil": 0.0, "edged": 0.0, "r": {}})
        oil = (r["oil"] or 0) - d["oil"]
        ed = (r["edged"] or 0) - d["edged"]
        ready_n, ready_g = 0.0, 0.0
        for k, vol, body in READY_SIZES:
            n = (r.get("r_" + k) or 0) - d["r"].get(k, 0)
            ready_n += n
            ready_g += db.usage(r, vol, body) * n
        ratio = r["ratio"]
        pot = ed + oil * (1 + ratio) + ready_g
        if abs(pot) < 1e-9 and abs(oil) < 1e-9 and not p.get("zero"):
            continue
        row = _perf_vals(r, r["code"])
        row.update(oil=oil, edged=ed, ready_n=ready_n, ready_g=ready_g, potential=pot)
        rows.append(row)
    cols = _perf_cols() + [_rc("oil", "اویل (گرم)", "g", 0.8, total=True), _rc("edged", "ادج‌شده (گرم)", "g", 0.8, total=True),
                           _rc("ready_n", "شیشه‌ی آماده", "num", 0.7, total=True),
                           _rc("ready_g", "گرم داخل آماده‌ها", "g", 0.8, total=True, on=False),
                           _rc("potential", "کل اگر همه ادج شود", "g", 1.0, total=True)]
    return cols, rows, "موجودی آخر روز %s" % jdate(at)


def rep_forecast(app, p):
    ok = _row_filter(app, p)
    lim = num(p.get("days"))
    today = datetime.date.today()
    rows = []
    for r in app.rows:
        if not r["active"] or not ok(r["code"]):
            continue
        dl = r["days_left"]
        if dl is None and not p.get("zero"):
            continue
        if lim and (dl is None or dl > lim):
            continue
        row = _perf_vals(r, r["code"])
        end = None
        if dl is not None:
            e = today + datetime.timedelta(days=int(dl))
            end = e.strftime("%Y-%m-%d")
        row.update(potential=r["potential"], daily=r["daily"], days=dl, end=end, on_order=r["on_order"] * (1 + r["ratio"]),
                   lead=r["lead"], suggest=r["suggest"])
        rows.append(row)
    rows.sort(key=lambda x: (x["days"] is None, x["days"] or 0))
    cols = _perf_cols() + [_rc("potential", "موجودی کل (گرم)", "g", 0.9), _rc("daily", "مصرف روزانه", "g", 0.8),
                           _rc("days", "روز باقی‌مانده", "days", 0.8), _rc("end", "تمام می‌شود حدود", "date", 0.9),
                           _rc("on_order", "در راه (گرم)", "g", 0.7), _rc("lead", "زمان رسیدن سفارش (روز)", "days", 0.9, on=False),
                           _rc("suggest", "پیشنهاد خرید اویل", "g", 0.9, on=False)]
    return cols, rows, "مصرف روزانه از فروش و تستر %d روز اخیر حساب شده" % int(app.rows[0]["span"]) if app.rows else ""


def rep_purchase(app, p):
    ok = _row_filter(app, p)
    cover = num(p.get("cover"))
    step = app.db.settings.get("round_to") or 1
    rows = []
    for r in app.rows:
        if not r["active"] or not ok(r["code"]):
            continue
        sug = r["suggest"]
        if cover:
            target = r["daily"] * (r["lead"] + cover) * r["mult"]
            need = target - r["potential"] - r["on_order"] * (1 + r["ratio"])
            sug = 0 if need <= 0 else math.ceil(need / (1 + r["ratio"]) / step) * step
        if not sug:
            continue
        last = r["prices"][-1]["price"] if r["prices"] else None
        row = _perf_vals(r, r["code"])
        row.update(potential=r["potential"], daily=r["daily"], days=r["days_left"], on_order=r["on_order"],
                   suggest=sug, price=last, cost=(last * sug) if last else None)
        rows.append(row)
    rows.sort(key=lambda x: ((x["supplier"] or "ی"), code_key(x["code"])))
    cols = [_rc("supplier", "ساپلایر", "text", 1.0, need="view_suppliers")] + _perf_cols(False) + [
        _rc("potential", "موجودی کل", "g", 0.8), _rc("daily", "مصرف روزانه", "g", 0.7), _rc("days", "روز باقی‌مانده", "days", 0.7),
        _rc("on_order", "اویل در راه", "g", 0.7, on=False), _rc("suggest", "خرید اویل (گرم)", "g", 0.8, total=True),
        _rc("price", "آخرین قیمت", "money", 0.8, need="prices"), _rc("cost", "مبلغ تقریبی", "money", 0.9, need="prices", total=True)]
    note = ("پوشش %s روز بعد از رسیدن سفارش" % fmt_g(cover)) if cover else "طبق تنظیمات سفارش برنامه"
    return cols, rows, note


def rep_receipts(app, p):
    db = app.db
    a, b = _iso_range(p)
    ok = _row_filter(app, p)
    perf = _perf_map(app)
    sups = {s["id"]: s["name"] for s in db.q("SELECT id, name FROM suppliers")}
    pr = {}
    for x in db.q("SELECT * FROM prices WHERE note LIKE 'batch:%'"):
        pr[(x["note"][6:], x["code"])] = x
    rows = []
    for m in db.q("SELECT m.* FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 AND COALESCE(m.undone,0)=0 "
                  "AND m.kind IN ('purchase','edged_in') AND m.ts BETWEEN ? AND ? ORDER BY m.ts", (a, b)):
        if not ok(m["code"]):
            continue
        q = (m["oil"] or 0) if m["kind"] == "purchase" else (m["edged"] or 0)
        x = pr.get((m["batch"], m["code"]))
        price = x["price"] if x else None
        r = perf.get(m["code"])
        rows.append(dict(date=m["ts"], code=m["code"], name=_pname(r), type="اویل" if m["kind"] == "purchase" else "ادج‌شده",
                         qty=q, unit="گرم", supplier=(sups.get(x["supplier_id"]) if x else None) or (r["supplier"] if r else "") or "",
                         price=price, cost=(price * q) if price else None))
    if (p.get("search") or "").strip() == "" and (p.get("tag") or "همه") == "همه":
        mats = {mm["id"]: mm for mm in material_rows(db)}
        for m in db.q("SELECT mm.* FROM mat_moves mm JOIN batches b ON b.id=mm.batch WHERE b.undone=0 AND b.kind='receive' "
                      "AND mm.qty > 0 AND mm.ts BETWEEN ? AND ? ORDER BY mm.ts", (a, b)):
            mt = mats.get(m["mat_id"])
            x = pr.get((m["batch"], "M:" + m["mat_id"]))
            sname = (sups.get(x["supplier_id"]) if x else None) or ""
            if (p.get("supplier") or "همه") != "همه" and sname != p.get("supplier"):
                continue
            price = x["price"] if x else None
            rows.append(dict(date=m["ts"], code="", name=mt["name"] if mt else m["mat_id"], type="ماده / ملزوم", qty=m["qty"],
                             unit=(mt["unit"] if mt else "") or "", supplier=sname, price=price, cost=(price * m["qty"]) if price else None))
    rows.sort(key=lambda r: r["date"])
    cols = [_rc("date", "تاریخ", "date", 0.8), _rc("code", "کد", "code", 0.55), _rc("name", "کالا", "text", 2.2),
            _rc("type", "نوع", "text", 0.8), _rc("qty", "مقدار", "g", 0.7), _rc("unit", "واحد", "text", 0.5),
            _rc("supplier", "ساپلایر", "text", 1.0, need="view_suppliers"), _rc("price", "قیمت واحد", "money", 0.8, need="prices"),
            _rc("cost", "مبلغ", "money", 0.9, need="prices", total=True)]
    return cols, rows, ""


def rep_prices(app, p):
    db = app.db
    a, b = _iso_range(p)
    ok = _row_filter(app, p)
    sups = {s["id"]: s["name"] for s in db.q("SELECT id, name FROM suppliers")}
    rows = []
    for r in app.rows:
        if not ok(r["code"]) or not r["prices"]:
            continue
        inside = [x for x in r["prices"] if a <= (x["date"] or "") <= b]
        if not inside:
            continue
        before = [x for x in r["prices"] if (x["date"] or "") < a]
        old = before[-1]["price"] if before else inside[0]["price"]
        new = inside[-1]["price"]
        row = _perf_vals(r, r["code"])
        row.update(old=old, new=new, change=(100.0 * (new - old) / old) if old else None, n=len(inside),
                   date=inside[-1]["date"], psup=sups.get(inside[-1]["supplier_id"]) or row["supplier"])
        rows.append(row)
    rows.sort(key=lambda x: -(x["change"] or 0))
    cols = _perf_cols(False) + [_rc("psup", "ساپلایر", "text", 1.0, need="view_suppliers"),
                                _rc("old", "قیمت قبلی", "money", 0.8), _rc("new", "قیمت تازه", "money", 0.8),
                                _rc("change", "تغییر", "pct", 0.6), _rc("n", "دفعات ثبت", "num", 0.6, on=False),
                                _rc("date", "آخرین ثبت", "date", 0.8)]
    return cols, rows, "قیمت قبلی = آخرین قیمت پیش از شروع بازه"


def rep_stale(app, p):
    db = app.db
    days = num(p.get("days")) or 60
    since = (datetime.datetime.now() - datetime.timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
    ok = _row_filter(app, p)
    last = {r["code"]: r["t"] for r in db.q(
        "SELECT m.code, MAX(m.ts) t FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 AND COALESCE(m.undone,0)=0 "
        "AND m.kind IN ('sale_site','sale_shop','sale_manual') GROUP BY m.code")}
    rows = []
    now = datetime.datetime.now()
    for r in app.rows:
        if not r["active"] or not ok(r["code"]) or r["potential"] <= 0:
            continue
        t = last.get(r["code"])
        if t and t >= since:
            continue
        ago = None
        if t:
            try:
                ago = (now - datetime.datetime.strptime(t[:19], "%Y-%m-%d %H:%M:%S")).days
            except ValueError:
                ago = None
        row = _perf_vals(r, r["code"])
        row.update(potential=r["potential"], oil=r["oil"] or 0, edged=r["edged"] or 0, last=t, ago=ago, value=r["value"])
        rows.append(row)
    rows.sort(key=lambda x: -(x["value"] or 0))
    cols = _perf_cols() + [_rc("oil", "اویل", "g", 0.7, on=False), _rc("edged", "ادج‌شده", "g", 0.7, on=False),
                           _rc("potential", "موجودی کل", "g", 0.8, total=True), _rc("last", "آخرین فروش", "date", 0.8),
                           _rc("ago", "روز از آخرین فروش", "days", 0.8), _rc("value", "ارزش موجودی", "money", 0.9, need="prices", total=True)]
    return cols, rows, "عطرهای فعال با موجودی که %s روز اخیر فروش نداشته‌اند" % fmt_g(days)


def rep_value(app, p):
    db = app.db
    ok = _row_filter(app, p)
    rows = []
    for r in app.rows:
        if not ok(r["code"]) or (not r["active"] and not p.get("zero")):
            continue
        ratio = r["ratio"]
        ready_g = db.ready_grams(r)
        oil_eq = (r["oil"] or 0) + (max(0.0, r["edged"] or 0) + ready_g) / (1 + ratio)
        last = r["prices"][-1]["price"] if r["prices"] else None
        if oil_eq <= 1e-9 and not p.get("zero"):
            continue
        row = _perf_vals(r, r["code"])
        row.update(oil=r["oil"] or 0, edged=r["edged"] or 0, ready_g=ready_g, oil_eq=oil_eq, price=last,
                   value=(oil_eq * last) if last else None, noprice="بدون قیمت" if not last and oil_eq > 0 else "")
        rows.append(row)
    rows.sort(key=lambda x: -(x["value"] or 0))
    cols = _perf_cols() + [_rc("oil", "اویل", "g", 0.7, total=True), _rc("edged", "ادج‌شده", "g", 0.7, total=True),
                           _rc("ready_g", "داخل آماده‌ها", "g", 0.7, total=True, on=False),
                           _rc("oil_eq", "معادل اویل", "g", 0.8, total=True), _rc("price", "آخرین قیمت", "money", 0.8),
                           _rc("value", "ارزش", "money", 1.0, total=True), _rc("noprice", "", "text", 0.6)]
    return cols, rows, "ارزش = معادل اویل × آخرین قیمت خرید (سهم الکل حساب نشده)"


def rep_cogs(app, p):
    db = app.db
    ok = _row_filter(app, p)
    agg = {}
    alc = alcohol_material(db)
    alc_prices = [x for x in db.q("SELECT * FROM prices WHERE code=? ORDER BY date, id", ("M:" + alc["id"],))] if alc else []
    for x in report_sale_lines(app, p):
        if not ok(x["code"]) or not x["p"]:
            continue
        d = agg.setdefault(x["code"], dict(qty=0.0, grams=0.0, oil_cost=0.0, alc_cost=0.0, missing=0))
        d["qty"] += x["qty"]
        d["grams"] += x["grams"]
        ratio = db.par(x["p"], "alcohol_ratio")
        oil_g = x["grams"] / (1 + ratio)
        op = price_at(x["p"]["prices"], x["ts"])
        if op is None:
            d["missing"] += 1
        else:
            d["oil_cost"] += oil_g * op
        ap = price_at(alc_prices, x["ts"]) if alc_prices else None
        if ap:
            d["alc_cost"] += (x["grams"] - oil_g) * ap
    perf = _perf_map(app)
    rows = []
    for code, d in agg.items():
        row = _perf_vals(perf.get(code), code)
        row.update(d)
        row["cost"] = d["oil_cost"] + d["alc_cost"]
        row["note"] = ("%d ردیف بدون قیمت" % d["missing"]) if d["missing"] else ""
        rows.append(row)
    rows.sort(key=lambda r: -r["cost"])
    cols = _perf_cols() + [_rc("qty", "تعداد شیشه", "num", 0.7, total=True), _rc("grams", "گرم", "g", 0.7, total=True),
                           _rc("oil_cost", "بهای اویل", "money", 0.9, total=True), _rc("alc_cost", "بهای الکل", "money", 0.8, total=True),
                           _rc("cost", "بهای تمام‌شده", "money", 1.0, total=True), _rc("note", "توضیح", "text", 0.9)]
    return cols, rows, "قیمت هر فروش = قیمت خرید اویل در همان تاریخ (شیشه و جعبه حساب نشده)"


def rep_testers(app, p):
    a, b = _iso_range(p)
    ok = _row_filter(app, p)
    agg = {}
    for t in tester_rows(app):
        if not (a <= (t["m"]["ts"] or "") <= b) or not ok(t["code"]):
            continue
        d = agg.setdefault(t["code"], dict(n=0, ml=0.0, grams=0.0, cost=0.0, last=None))
        d["n"] += 1
        d["ml"] += t["ml"] or 0
        d["grams"] += t["grams"]
        d["cost"] += t["cost"] or 0
        d["last"] = max(d["last"] or "", t["m"]["ts"])
    perf = _perf_map(app)
    rows = []
    for code, d in agg.items():
        row = _perf_vals(perf.get(code), code)
        row.update(d)
        rows.append(row)
    rows.sort(key=lambda r: -r["grams"])
    cols = _perf_cols() + [_rc("n", "دفعات پر کردن", "num", 0.7, total=True), _rc("ml", "میل", "g", 0.6, total=True),
                           _rc("grams", "گرم", "g", 0.6, total=True), _rc("cost", "هزینه", "money", 0.9, need="prices", total=True),
                           _rc("last", "آخرین پر کردن", "date", 0.8)]
    return cols, rows, ""


def rep_ready(app, p):
    db = app.db
    a, b = _iso_range(p)
    ok = _row_filter(app, p)
    packed, sold = {}, {}
    for m in db.q("SELECT m.code, m.kind, m.ready, m.qty FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 "
                  "AND COALESCE(m.undone,0)=0 AND COALESCE(m.ready,0)<>0 AND m.ts BETWEEN ? AND ?", (a, b)):
        if m["kind"] == "pack" and m["ready"] > 0:
            packed[m["code"]] = packed.get(m["code"], 0) + m["ready"]
        elif m["kind"] in ("sale_site", "sale_shop", "sale_manual"):
            sold[m["code"]] = sold.get(m["code"], 0) + abs(m["ready"])
    rows = []
    for r in sorted(app.rows, key=lambda r: code_key(r["code"])):
        if not ok(r["code"]):
            continue
        cnt = {k: r.get("r_" + k) or 0 for k, _, _ in READY_SIZES}
        total = sum(cnt.values())
        if not total and not packed.get(r["code"]) and not sold.get(r["code"]):
            continue
        row = _perf_vals(r, r["code"])
        row.update({"r" + k: v for k, v in cnt.items()})
        row.update(total=total, grams=db.ready_grams(r), packed=packed.get(r["code"], 0), sold=sold.get(r["code"], 0))
        rows.append(row)
    cols = _perf_cols() + [_rc("r" + k, lbl, "num", 0.55, total=True) for k, lbl in SIZE_KEYS] + [
        _rc("total", "جمع شیشه", "num", 0.6, total=True), _rc("grams", "گرم داخل آماده‌ها", "g", 0.8, total=True, on=False),
        _rc("packed", "بسته‌بندی در بازه", "num", 0.8, total=True), _rc("sold", "فروش از آماده در بازه", "num", 0.9, total=True)]
    return cols, rows, "تعداد شیشه‌ها مال الان است؛ دو ستون آخر مال بازه‌ی انتخابی"


def rep_edges(app, p):
    db = app.db
    a, b = _iso_range(p)
    ok = _row_filter(app, p)
    perf = _perf_map(app)
    rows = []
    for m in db.q("SELECT m.* FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 AND COALESCE(m.undone,0)=0 "
                  "AND m.kind='edge' AND m.ts BETWEEN ? AND ? ORDER BY m.ts", (a, b)):
        if not ok(m["code"]):
            continue
        rows.append(dict(date=m["ts"], code=m["code"], name=_pname(perf.get(m["code"])), oil=-(m["oil"] or 0),
                         edged=m["edged"] or 0, alcohol=(m["edged"] or 0) + (m["oil"] or 0), note=m["note"] or ""))
    cols = [_rc("date", "تاریخ", "date", 0.8), _rc("code", "کد", "code", 0.55), _rc("name", "عطر", "text", 2.4),
            _rc("oil", "اویل مصرفی", "g", 0.8, total=True), _rc("alcohol", "الکل", "g", 0.7, total=True),
            _rc("edged", "ادج‌شده‌ی تولیدی", "g", 0.9, total=True), _rc("note", "توضیح", "text", 1.6, on=False)]
    return cols, rows, ""


def rep_adjust(app, p):
    db = app.db
    a, b = _iso_range(p)
    ok = _row_filter(app, p)
    perf = _perf_map(app)
    rows = []
    for m in db.q("SELECT m.*, b.kind bkind, b.computer comp FROM movements m JOIN batches b ON b.id=m.batch WHERE b.undone=0 "
                  "AND COALESCE(m.undone,0)=0 AND m.kind IN ('adjust','count','import','ready_adj') AND m.ts BETWEEN ? AND ? "
                  "ORDER BY m.ts", (a, b)):
        if not ok(m["code"]):
            continue
        rows.append(dict(date=m["ts"], kind=KIND_NAMES.get(m["bkind"], m["bkind"] or ""), comp=m["comp"] or "",
                         code=m["code"], name=_pname(perf.get(m["code"])), oil=m["oil"] or 0, edged=m["edged"] or 0,
                         ready=m["ready"] or 0, note=m["note"] or ""))
    cols = [_rc("date", "تاریخ", "date", 0.8), _rc("kind", "نوع", "text", 0.9), _rc("comp", "کامپیوتر", "text", 0.8, on=False),
            _rc("code", "کد", "code", 0.55), _rc("name", "عطر", "text", 2.0), _rc("oil", "تغییر اویل", "g", 0.7, total=True),
            _rc("edged", "تغییر ادج‌شده", "g", 0.8, total=True), _rc("ready", "تغییر آماده", "num", 0.7, on=False),
            _rc("note", "توضیح", "text", 1.8)]
    return cols, rows, "مثبت = اضافه شده، منفی = کم شده"


def rep_activity(app, p):
    a, b = _iso_range(p)
    u = p.get("user") or "همه"
    t = L.norm_search(p.get("search") or "") if (p.get("search") or "").strip() else ""
    rows = []
    for e in reversed(app.db.log):
        if not (a <= (e["ts"] or "") <= b):
            continue
        if u != "همه" and e["user"] != u:
            continue
        if t and t not in L.norm_search("%s %s %s" % (e["desc"], e["user"], e["who"])):
            continue
        rows.append(dict(date=e["ts"], user=e["user"] or "", who=e["who"] or e["pc"] or "", desc=e["desc"] or ""))
    cols = [_rc("date", "زمان", "datetime", 0.9), _rc("user", "کاربر", "text", 0.9), _rc("who", "کامپیوتر", "text", 0.9),
            _rc("desc", "کار انجام‌شده", "text", 4.0)]
    return cols, rows, ""


def rep_files(app, p):
    a, b = _iso_range(p)
    rows = []
    for f in app.db.q("SELECT * FROM files WHERE ts BETWEEN ? AND ? ORDER BY ts", (a, b)):
        rows.append(dict(date=f["ts"], user=f["user"] or "", kind=KIND_NAMES.get(f["kind"], f["kind"] or ""), name=f["name"] or "",
                         rows=f["rows"], note=f["note"] or ""))
    cols = [_rc("date", "زمان", "datetime", 0.9), _rc("user", "کاربر", "text", 0.8), _rc("kind", "نوع", "text", 0.9),
            _rc("name", "فایل", "text", 2.4), _rc("rows", "ردیف", "num", 0.5, total=True), _rc("note", "توضیح", "text", 1.4)]
    return cols, rows, ""


def rep_skipped(app, p):
    a, b = _iso_range(p)
    rows = []
    for s in app.db.q("SELECT s.*, b.ts bts FROM skipped_rows s JOIN batches b ON b.id=s.batch WHERE b.undone=0 "
                      "AND b.ts BETWEEN ? AND ? ORDER BY b.ts, s.line", (a, b)):
        rows.append(dict(date=s["bts"], file=s["file"] or "", line=s["line"], code=s["code"] or "", name=s["name"] or "",
                         vol=s["volume"] or "", qty=s["qty"], reason=s["reason"] or ""))
    cols = [_rc("date", "تاریخ ثبت", "date", 0.8), _rc("file", "فایل", "text", 1.4), _rc("line", "ردیف فایل", "num", 0.5),
            _rc("code", "کد در فایل", "text", 0.8), _rc("name", "کالا", "text", 2.0), _rc("vol", "حجم", "text", 0.6),
            _rc("qty", "تعداد", "num", 0.5), _rc("reason", "چرا کم نشد", "text", 1.6)]
    return cols, rows, "ردیف‌هایی از فایل‌های فروش که از موجودی کم نشدند"


# key, group, title, description, permissions (all needed), parameters, function
REPORTS = (
    ("sales", "فروش", "فروش (گروه‌بندی دلخواه)", "جمع فروش به تفکیک عطر، حجم، روز، ماه، کانال، برند، ساپلایر یا تگ؛ "
     "با «فقط N تای اول» پرفروش‌ها و با مرتب‌سازی معکوس کم‌فروش‌ها را ببینید.",
     ("reports",), ("dates", "channel", "group", "filters", "zero", "top"), rep_sales),
    ("sales_detail", "فروش", "ریز فروش‌ها و برگشتی‌ها", "تک‌تک ردیف‌های فروش و برگشت (برای تطبیق با فاکتورها).",
     ("reports",), ("dates", "channel", "kind", "filters"), rep_sales_detail),
    ("consumption", "مصرف", "مصرف عطر (گرم)", "گرم ادج‌شده‌ای که در بازه برای فروش، تستر و بسته‌بندی مصرف شده، "
     "اویلی که ادج شده و کسری‌های اصلاح موجودی.", ("reports",), ("dates", "filters"), rep_consumption),
    ("materials", "مصرف", "مواد اولیه و ملزومات", "ورود و مصرف شیشه، جعبه، والو، الکل و… در بازه و موجودی الان.",
     ("reports",), ("dates",), rep_materials),
    ("stock_at", "موجودی", "موجودی در یک تاریخ", "موجودی هر عطر در آخر روز «تا تاریخ» (مثلاً آخر ماه قبل).",
     ("view_stock",), ("date_at", "filters", "zero"), rep_stock_at),
    ("forecast", "موجودی", "پیش‌بینی تمام شدن", "با سرعت فروش، هر عطر حدوداً کی تمام می‌شود. «فقط تا N روز» را بگذارید.",
     ("view_stock",), ("days", "filters", "zero"), rep_forecast),
    ("ready", "موجودی", "شیشه‌های آماده", "تعداد شیشه‌های آماده‌ی هر حجم، بسته‌بندی و فروش از آماده‌ها در بازه.",
     ("view_stock",), ("dates", "filters"), rep_ready),
    ("stale", "موجودی", "عطرهای راکد", "عطرهای دارای موجودی که N روز اخیر فروش نداشته‌اند.",
     ("view_stock",), ("days", "filters"), rep_stale),
    ("purchase", "خرید", "سفارش خرید پیشنهادی", "به تفکیک ساپلایر: چقدر اویل بخرید و مبلغ تقریبی. «پوشش N روز» را "
     "بگذارید یا خالی بماند تا طبق تنظیمات حساب شود.", ("orders",), ("cover", "filters"), rep_purchase),
    ("receipts", "خرید", "ورود کالا و خریدها", "همه‌ی ورودهای اویل، عطر ادج‌شده و مواد اولیه با قیمت و ساپلایر.",
     ("receive",), ("dates", "filters"), rep_receipts),
    ("prices", "خرید", "تغییرات قیمت خرید", "قیمت قبلی و تازه‌ی هر عطری که در بازه قیمتش ثبت شده.",
     ("prices",), ("dates", "filters"), rep_prices),
    ("value", "مالی", "ارزش انبار", "ارزش موجودی هر عطر با آخرین قیمت خرید.", ("prices", "view_totals"),
     ("filters", "zero"), rep_value),
    ("cogs", "مالی", "بهای تمام‌شده‌ی فروش", "هزینه‌ی اویل (و الکل) عطرهایی که در بازه فروخته شده.",
     ("prices", "view_totals"), ("dates", "channel", "filters"), rep_cogs),
    ("testers", "مصرف", "تستر فروشگاه", "دفعات و مقدار پر کردن تستر ویترین هر عطر و هزینه‌اش.",
     ("testers",), ("dates", "filters"), rep_testers),
    ("edges", "عملیات", "ادج‌ها", "هر ادج: اویل مصرفی، الکل و عطر ادج‌شده‌ی تولیدی.", ("reports",), ("dates", "filters"), rep_edges),
    ("adjust", "عملیات", "اصلاحات دستی و انبارگردانی", "هر تغییر دستی موجودی، انبارگردانی و ورود اکسل موجودی.",
     ("reports",), ("dates", "filters"), rep_adjust),
    ("activity", "عملیات", "فعالیت کاربران", "چه کسی، کی، از کدام کامپیوتر چه کاری کرده.", ("activity",),
     ("dates", "user", "search"), rep_activity),
    ("files", "عملیات", "فایل‌های واردشده", "فایل‌هایی که به برنامه داده شده.", ("files",), ("dates",), rep_files),
    ("skipped", "عملیات", "ردیف‌های کم‌نشده‌ی فایل‌های فروش", "ردیف‌هایی از فایل‌های فروش که شناخته نشدند یا کنار گذاشته شدند.",
     ("sales",), ("dates",), rep_skipped),
)
REPORT_BY_KEY = {r[0]: r for r in REPORTS}


def report_allowed(app, rep):
    return all(app.can(x) for x in rep[4])


def report_cols_for(app, cols):
    return [c for c in cols if not c["need"] or app.can(c["need"])]


def report_cell(c, v):
    """display text of one cell"""
    if v is None or v == "":
        return ""
    k = c["kind"]
    if k in ("num", "g") and c.get("total") and isinstance(v, (int, float)) and abs(v) < 1e-9:
        return ""
    if k in ("g", "num", "days"):
        try:
            return fmt_g(v)
        except (TypeError, ValueError):
            return str(v)
    if k == "money":
        return fmt_money(v)
    if k == "pct":
        return "%s%%" % ("{:,.1f}".format(float(v)))
    if k == "date":
        return jdate(str(v))
    if k == "datetime":
        return jdate(str(v), True)
    return str(v)


def report_sort_val(c, v):
    if c["kind"] in ("g", "num", "days", "money", "pct"):
        try:
            return (0, float(v))
        except (TypeError, ValueError):
            return (1, 0.0)
    if c["kind"] == "code":
        return (0,) + tuple(code_key(str(v or "")))
    return (0, str(v or ""))


def run_report(app, key, params):
    """(columns, rows, note) — permissions applied"""
    rep = REPORT_BY_KEY[key]
    cols, rows, note = rep[6](app, params)
    cols = report_cols_for(app, cols)
    return cols, rows, note


def report_totals(app, cols, rows):
    if not app.can("view_totals") or not rows:
        return None
    out = {}
    for c in cols:
        if c["total"]:
            out[c["key"]] = sum(float(r.get(c["key"]) or 0) for r in rows)
    return out or None


def report_desc(params, rep):
    """human description of the chosen filters"""
    parts = []
    ps = rep[5]
    if "dates" in ps:
        parts.append("از %s تا %s" % (params.get("d0") or "…", params.get("d1") or "…"))
    if "date_at" in ps:
        parts.append("در تاریخ %s" % (params.get("d1") or today_j()))
    for k, lbl in (("channel", "کانال"), ("group", "گروه‌بندی"), ("kind", "نوع"), ("supplier", "ساپلایر"), ("tag", "تگ"),
                   ("user", "کاربر")):
        v = params.get(k)
        if v and v != "همه" and (k != "group" or "group" in ps):
            parts.append("%s: %s" % (lbl, v))
    if (params.get("search") or "").strip():
        parts.append("جستجو: " + params["search"].strip())
    if params.get("days") and ("days" in ps):
        parts.append("%s روز" % params["days"])
    if params.get("cover") and "cover" in ps:
        parts.append("پوشش %s روز" % params["cover"])
    if params.get("top"):
        parts.append("فقط %s ردیف اول" % params["top"])
    return "  ·  ".join(parts)


def write_report_excel(path, title, desc_lines, cols, rows, totals):
    import openpyxl
    from openpyxl.styles import Font as XFont, PatternFill, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title[:28].replace("/", "-")
    ws.sheet_view.rightToLeft = True
    ws.append([title])
    ws["A1"].font = XFont(bold=True, size=14, color="4A3426")
    for d in desc_lines:
        if d:
            ws.append([d])
            ws.cell(ws.max_row, 1).font = XFont(size=9, color="8C8178")
    ws.append([])
    head = ws.max_row + 1
    ws.append([c["label"] for c in cols])
    fmt = {"g": "#,##0.#", "num": "#,##0.#", "days": "#,##0", "money": "#,##0", "pct": "0.0\"%\""}
    for r in rows:
        vals = []
        for c in cols:
            v = r.get(c["key"])
            if c["kind"] in ("date", "datetime"):
                v = report_cell(c, v)
            elif c["kind"] == "code" and str(v or "").isdigit():
                v = int(v)
            elif c["kind"] in fmt and v not in (None, ""):
                try:
                    v = float(v)
                except (TypeError, ValueError):
                    pass
            vals.append(v)
        ws.append(vals)
    last = ws.max_row
    if totals:
        ws.append([("جمع" if i == 0 else totals.get(c["key"])) for i, c in enumerate(cols)])
        for j in range(1, len(cols) + 1):
            cell = ws.cell(ws.max_row, j)
            cell.font = XFont(bold=True)
            cell.fill = PatternFill("solid", fgColor="F3E6D6")
    for j, c in enumerate(cols, 1):
        if c["kind"] in fmt:
            for i in range(head + 1, ws.max_row + 1):
                ws.cell(i, j).number_format = fmt[c["kind"]]
                ws.cell(i, j).alignment = Alignment(horizontal="center")
    _xl_style(ws, head, len(cols), [max(8, int(c["w"] * 12)) for c in cols])
    ws.freeze_panes = ws.cell(head + 1, 1)
    if rows:
        ws.auto_filter.ref = "A%d:%s%d" % (head, openpyxl.utils.get_column_letter(len(cols)), last)
    ws.print_options.gridLines = True
    ws.page_setup.orientation = "landscape" if len(cols) > 7 else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0
    wb.save(path)


def write_report_pdf(path, title, desc_lines, cols, rows, totals, user_name=""):
    import haal_pdf
    pcols = [dict(label=c["label"], kind="num" if c["kind"] not in ("text",) else "text", weight=c["w"]) for c in cols]
    prow = [[report_cell(c, r.get(c["key"])) for c in cols] for r in rows]
    ptot = None
    if totals:
        ptot = [("جمع" if i == 0 else report_cell(c, totals.get(c["key"])) if c["key"] in totals else "")
                for i, c in enumerate(cols)]
    foot = "کنترل موجودی عطر حال — %s%s" % (jdate(now_iso(), True), ("  ·  " + user_name) if user_name else "")
    return haal_pdf.table_pdf(path, haal_pdf.font_paths(L.resource_dir()), title, desc_lines, pcols, prow, ptot, foot)


def jalali_preset(name):
    """(from, to) Jalali strings for a preset"""
    t = datetime.date.today()
    jy, jm, jd = g2j(t.year, t.month, t.day)
    fmt = lambda d: "%04d/%02d/%02d" % g2j(d.year, d.month, d.day)
    if name == "امروز":
        return fmt(t), fmt(t)
    if name == "دیروز":
        y = t - datetime.timedelta(days=1)
        return fmt(y), fmt(y)
    if name in ("۷ روز", "۳۰ روز", "۹۰ روز"):
        n = {"۷ روز": 6, "۳۰ روز": 29, "۹۰ روز": 89}[name]
        return fmt(t - datetime.timedelta(days=n)), fmt(t)
    if name == "این ماه":
        return "%04d/%02d/01" % (jy, jm), fmt(t)
    if name == "ماه قبل":
        py, pm = (jy, jm - 1) if jm > 1 else (jy - 1, 12)
        start = datetime.date(*j2g(py, pm, 1))
        end = datetime.date(*j2g(jy, jm, 1)) - datetime.timedelta(days=1)
        return fmt(start), fmt(end)
    if name == "امسال":
        return "%04d/01/01" % jy, fmt(t)
    return fmt(t), fmt(t)


DATE_PRESETS = ("امروز", "دیروز", "۷ روز", "۳۰ روز", "این ماه", "ماه قبل", "امسال")


class ReportColumnsDialog(Dialog):
    """choose which columns a report shows and in which order"""

    def __init__(self, page, cols, chosen):
        super().__init__(page.app, "ستون‌های گزارش")
        self.page, self.cols = page, cols
        by = {c["key"]: c for c in cols}
        order = [k for k in chosen if k in by] + [c["key"] for c in cols if c["key"] not in chosen]
        self.vars = {}
        ttk.Label(self.body, text="تیک = نمایش. با «بالا / پایین» ترتیب ستون‌ها را عوض کنید (اولی سمت راست).",
                  justify="right").grid(row=self.r, column=0, columnspan=2, sticky="e", pady=(0, 6))
        self.r += 1
        fr = ttk.Frame(self.body)
        fr.grid(row=self.r, column=0, columnspan=2, sticky="nsew")
        self.r += 1
        self.lb = tk.Listbox(fr, height=min(18, len(order)), justify="right", activestyle="none", exportselection=False,
                             font=page.app.F["base"], selectbackground=P["copper"])
        self.lb.pack(side="right", fill="both", expand=True)
        self.order = order
        self.on = {k: (k in chosen) for k in order}
        bb = ttk.Frame(fr)
        bb.pack(side="left", padx=(0, 8))
        ttk.Button(bb, text="نمایش / پنهان", command=self.toggle).pack(fill="x")
        ttk.Button(bb, text="▲ بالا", command=lambda: self.move(-1)).pack(fill="x", pady=4)
        ttk.Button(bb, text="▼ پایین", command=lambda: self.move(1)).pack(fill="x")
        ttk.Button(bb, text="همه", command=lambda: self.all(True)).pack(fill="x", pady=(12, 4))
        ttk.Button(bb, text="پیش‌فرض", command=self.default).pack(fill="x")
        self.lb.bind("<Double-Button-1>", lambda e: self.toggle())
        self.lb.bind("<space>", lambda e: self.toggle())
        self.by = by
        self.draw()
        self.buttons("اعمال", self.ok)
        self.place()

    def draw(self, sel=None):
        self.lb.delete(0, "end")
        for k in self.order:
            self.lb.insert("end", ("☑  " if self.on[k] else "☐  ") + (self.by[k]["label"] or "(بدون عنوان)"))
        if sel is not None:
            self.lb.selection_set(sel)
            self.lb.see(sel)

    def cur(self):
        s = self.lb.curselection()
        return s[0] if s else None

    def toggle(self):
        i = self.cur()
        if i is None:
            return
        k = self.order[i]
        self.on[k] = not self.on[k]
        self.draw(i)

    def move(self, d):
        i = self.cur()
        if i is None or not (0 <= i + d < len(self.order)):
            return
        self.order[i], self.order[i + d] = self.order[i + d], self.order[i]
        self.draw(i + d)

    def all(self, v):
        for k in self.on:
            self.on[k] = v
        self.draw()

    def default(self):
        self.order = [c["key"] for c in self.cols]
        self.on = {c["key"]: c["on"] for c in self.cols}
        self.draw()

    def ok(self):
        keys = [k for k in self.order if self.on[k]]
        if not keys:
            return self.err("دست‌کم یک ستون را انتخاب کنید.")
        self.destroy()
        self.page.set_columns(keys)


class ReportsPage(Page):
    """every report in one place: choose, filter, pick columns, sort, then Excel or PDF"""
    KEY = "report"

    def __init__(self, app, key=None, saved=None):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("گزارش‌دهی")
        self.key = None
        self.cols, self.rows, self.note, self.shown = [], [], "", []
        self.sort = (None, False)
        self.params = {}
        m = ttk.Frame(self, padding=12, style="App.TFrame")
        m.pack(fill="both", expand=True)
        # ---- list of reports (right)
        side = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1, width=270)
        side.pack(side="right", fill="y")
        side.pack_propagate(False)
        tk.Label(side, text="گزارش‌ها", bg=P["white"], fg=P["brown"], font=app.F["head"]).pack(anchor="e", padx=10, pady=(8, 2))
        self.ltv = ttk.Treeview(side, show="tree", selectmode="browse")
        self.ltv.column("#0", anchor="e", width=250)
        self.ltv.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.ltv.bind("<<TreeviewSelect>>", self.on_pick)
        sb = tk.Frame(side, bg=P["white"])
        sb.pack(fill="x", padx=6, pady=(0, 8))
        ttk.Button(sb, text="حذف گزارش من", style="Small.TButton", command=self.delete_saved).pack(side="left")
        # ---- main
        main = ttk.Frame(m, style="App.TFrame")
        main.pack(side="right", fill="both", expand=True, padx=(0, 10))
        head = tk.Frame(main, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        head.pack(fill="x")
        hi = tk.Frame(head, bg=P["white"])
        hi.pack(fill="x", padx=12, pady=8)
        self.h_title = tk.Label(hi, text="", bg=P["white"], fg=P["brown"], font=app.F["head"])
        self.h_title.pack(anchor="e")
        self.h_desc = tk.Label(hi, text="", bg=P["white"], fg=P["muted"], font=app.F["small"], wraplength=680, justify="right")
        self.h_desc.pack(anchor="e")
        self.pf = tk.Frame(hi, bg=P["white"])
        self.pf.pack(fill="x", pady=(8, 0))
        bar = tk.Frame(hi, bg=P["white"])
        bar.pack(fill="x", pady=(8, 0))
        ttk.Button(bar, text="نمایش", style="Accent.TButton", command=self.run).pack(side="right")
        ttk.Button(bar, text="ستون‌ها…", command=self.choose_columns).pack(side="right", padx=6)
        ttk.Button(bar, text="ذخیره در «گزارش‌های من»…", command=self.save_mine).pack(side="right")
        ttk.Button(bar, text="خروجی PDF", command=lambda: self.export("pdf")).pack(side="left")
        ttk.Button(bar, text="خروجی اکسل", command=lambda: self.export("xlsx")).pack(side="left", padx=6)
        card = tk.Frame(main, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        card.pack(fill="both", expand=True, pady=(10, 0))
        self.tv = ttk.Treeview(card, show="headings", height=8)
        ys = ttk.Scrollbar(card, orient="vertical", command=self.tv.yview)
        xs = ttk.Scrollbar(card, orient="horizontal", command=self.tv.xview)
        self.tv.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="left", fill="y")
        xs.pack(side="bottom", fill="x")
        self.tv.pack(fill="both", expand=True, padx=6, pady=6)
        self.tv.tag_configure("tot", background=P["beige"], font=app.F["bold"])
        self.sum = ttk.Label(main, text="", style="App.TLabel")
        self.sum.pack(anchor="e", pady=(6, 0))
        self.fill_list()
        if saved:
            self.load_saved(saved)
        else:
            k = key or (self.app.local.get("last_report") if self.app.local.get("last_report") in REPORT_BY_KEY else None)
            first = next((r[0] for r in REPORTS if report_allowed(app, r)), None)
            k = k if k and report_allowed(app, REPORT_BY_KEY[k]) else first
            if k:
                self.select(k)
            else:
                self.h_title.configure(text="دسترسی به هیچ گزارشی ندارید")

    # ---- list
    def saved_reports(self):
        return _json_setting(self.db, "saved_reports", [])

    def fill_list(self):
        tv = self.ltv
        tv.delete(*tv.get_children())
        mine = [s for s in self.saved_reports() if s.get("key") in REPORT_BY_KEY and report_allowed(self.app, REPORT_BY_KEY[s["key"]])]
        if mine:
            g = tv.insert("", "end", iid="g:mine", text="★ گزارش‌های من", open=True)
            for i, s in enumerate(mine):
                tv.insert(g, "end", iid="s:%d" % i, text=s["name"])
        groups = {}
        for r in REPORTS:
            if not report_allowed(self.app, r):
                continue
            if r[1] not in groups:
                groups[r[1]] = tv.insert("", "end", iid="g:" + r[1], text=r[1], open=True)
            tv.insert(groups[r[1]], "end", iid="r:" + r[0], text=r[2])
        self._mine = mine

    def on_pick(self, e=None):
        sel = self.ltv.selection()
        if not sel:
            return
        iid = sel[0]
        if iid.startswith("r:") and iid[2:] != self.key:
            self.open_report(iid[2:])
        elif iid.startswith("s:"):
            self.load_saved(self._mine[int(iid[2:])])

    def select(self, key):
        if self.ltv.exists("r:" + key):
            self.ltv.selection_set("r:" + key)
            self.ltv.see("r:" + key)
        self.open_report(key)

    def open_report(self, key, params=None, cols=None, sort=None):
        rep = REPORT_BY_KEY[key]
        self.key = key
        self.app.local["last_report"] = key
        save_local(self.app.local)
        self.h_title.configure(text=rep[2])
        self.h_desc.configure(text=rep[3])
        keep = ("d0", "d1", "supplier", "tag", "channel")
        self.params = {k: v for k, v in self.params.items() if k in keep}
        if params:
            self.params.update(params)
        self.build_params(rep)
        self.forced_cols = cols
        self.sort = tuple(sort) if sort else (None, False)
        self.run()

    # ---- parameters
    def build_params(self, rep):
        for w in self.pf.winfo_children():
            w.destroy()
        ps = rep[5]
        W = P["white"]
        self.vars = {}
        F = self.app.F
        state = {"row": None, "n": 0}

        def slot():
            """a place for one «label + field»; three per line"""
            if state["row"] is None or state["n"] >= 3:
                state["row"] = tk.Frame(self.pf, bg=W)
                state["row"].pack(fill="x", pady=(4, 0))
                state["n"] = 0
            state["n"] += 1
            f = tk.Frame(state["row"], bg=W)
            f.pack(side="right", padx=(0, 18))
            return f

        def lbl(parent, t):
            tk.Label(parent, text=t, bg=W, fg=P["brown"], font=F["small"]).pack(side="right", padx=(0, 4))

        def combo(key, text, values, width=12, default="همه"):
            f = slot()
            lbl(f, text)
            v = tk.StringVar(value=self.params.get(key) if self.params.get(key) in values else default)
            cb = ttk.Combobox(f, textvariable=v, values=values, state="readonly", width=width, justify="right")
            cb.pack(side="right")
            cb.bind("<<ComboboxSelected>>", lambda e: self.run())
            self.vars[key] = v

        def entry(parent, key, width=8, default=""):
            v = tk.StringVar(value=self.params.get(key) or default)
            e = ttk.Entry(parent, textvariable=v, width=width, justify="center")
            e.pack(side="right")
            e.bind("<Return>", lambda ev: self.run())
            self.vars[key] = v
            return e

        def field(key, text, width=6, default=""):
            f = slot()
            lbl(f, text)
            entry(f, key, width, default)

        if "dates" in ps or "date_at" in ps:
            dr = tk.Frame(self.pf, bg=W)
            dr.pack(fill="x")
            pr = tk.Frame(self.pf, bg=W)
            pr.pack(fill="x", pady=(4, 0))
            if "dates" in ps:
                d0, d1 = jalali_preset("این ماه")
                lbl(dr, "از")
                entry(dr, "d0", 11, d0)
                tk.Label(dr, text="", bg=W, width=1).pack(side="right")
                lbl(dr, "تا")
                entry(dr, "d1", 11, d1)
                presets = DATE_PRESETS
            else:
                lbl(dr, "موجودی در آخر روز")
                entry(dr, "d1", 11, self.params.get("d1") or today_j())
                presets = ("امروز", "ماه قبل")
            for name in presets:
                t = "آخر ماه قبل" if ("date_at" in ps and name == "ماه قبل") else name
                ttk.Button(pr, text=t, style="Small.TButton",
                           command=lambda n=name: self.preset(n, only_end="date_at" in ps)).pack(side="right", padx=(0, 3))
        if "group" in ps:
            combo("group", "گروه‌بندی بر اساس", list(SALES_GROUPS), 10, "عطر")
        if "channel" in ps:
            combo("channel", "کانال", ["همه", "سایت", "حضوری", "دستی"], 8)
        if "kind" in ps:
            combo("kind", "نوع", ["همه", "فقط فروش", "فقط برگشت"], 10)
        if "filters" in ps:
            if self.app.can("view_suppliers"):
                combo("supplier", "ساپلایر", ["همه"] + sorted({r["supplier"] or "بدون ساپلایر" for r in self.app.rows}), 12)
            combo("tag", "تگ", ["همه"] + sorted({t["name"] for r in self.app.rows for t in r["tags"]}), 12)
        if "filters" in ps or "search" in ps:
            field("search", "جستجو (کد یا اسم)", 16)
        if "user" in ps:
            combo("user", "کاربر", ["همه"] + sorted({e["user"] for e in self.db.log if e["user"]}), 14)
        if "days" in ps:
            field("days", "فقط تا چند روز" if self.key == "forecast" else "بدون فروش در چند روز اخیر", 5,
                  "30" if self.key == "forecast" else "60")
        if "cover" in ps:
            field("cover", "پوشش چند روز (خالی = تنظیمات)", 5)
        if "top" in ps:
            field("top", "فقط چند ردیف اول (خالی = همه)", 5)
        if "zero" in ps:
            f = slot()
            v = tk.BooleanVar(value=bool(self.params.get("zero")))
            txt = {"sales": "عطرهای بدون فروش هم بیایند", "forecast": "بدون فروش‌ها هم بیایند"}.get(
                self.key, "موجودی صفرها و غیرفعال‌ها هم بیایند")
            ttk.Checkbutton(f, text=txt, variable=v, command=self.run).pack(side="right")
            self.vars["zero"] = v

    def preset(self, name, only_end=False):
        a, b = jalali_preset(name)
        if only_end:
            self.vars["d1"].set(b)
        else:
            self.vars["d0"].set(a)
            self.vars["d1"].set(b)
        self.run()

    def read_params(self):
        for k, v in self.vars.items():
            self.params[k] = v.get()
        return self.params

    # ---- run & show
    def run(self):
        if not self.key:
            return
        p = self.read_params()
        for k in ("d0", "d1"):
            if k in self.vars and p.get(k) and not parse_jdate(p[k]):
                return messagebox.showwarning(self.title(), "تاریخ «%s» درست نیست (مثلاً %s)." % (p[k], today_j()), parent=self)
        try:
            cols, rows, note = run_report(self.app, self.key, p)
        except Exception as e:
            return messagebox.showerror(self.title(), "ساخت گزارش ممکن نشد:\n%s" % e, parent=self)
        self.all_cols, self.rows, self.note = cols, rows, note
        chosen = self.forced_cols or self.app.local.get("report_cols", {}).get(self.key)
        by = {c["key"]: c for c in cols}
        keys = [k for k in (chosen or []) if k in by] or [c["key"] for c in cols if c["on"]]
        self.cols = [by[k] for k in keys]
        self.draw()

    def set_columns(self, keys):
        self.forced_cols = None
        d = self.app.local.setdefault("report_cols", {})
        d[self.key] = keys
        save_local(self.app.local)
        by = {c["key"]: c for c in self.all_cols}
        self.cols = [by[k] for k in keys if k in by]
        self.draw()

    def choose_columns(self):
        if self.key:
            ReportColumnsDialog(self, self.all_cols, [c["key"] for c in self.cols])

    def shown_rows(self):
        rows = list(self.rows)
        k, rev = self.sort
        if k:
            c = next((c for c in self.all_cols if c["key"] == k), None)
            if c:
                rows.sort(key=lambda r: report_sort_val(c, r.get(k)), reverse=rev)
        top = num(self.params.get("top"))
        if top and top > 0:
            rows = rows[:int(top)]
        return rows

    def draw(self):
        tv = self.tv
        tv.delete(*tv.get_children())
        cols = self.cols
        ids = ["c%d" % i for i in range(len(cols))]
        tv.configure(columns=ids, displaycolumns=list(reversed(ids)))
        k, rev = self.sort
        for cid, c in zip(ids, cols):
            arrow = (" ▼" if rev else " ▲") if c["key"] == k else ""
            tv.heading(cid, text=c["label"] + arrow, command=lambda key=c["key"]: self.sort_by(key))
            tv.column(cid, width=max(60, int(c["w"] * 95)), anchor="e" if c["kind"] == "text" else "center",
                      stretch=c["kind"] == "text")
        rows = self.shown_rows()
        self.shown = rows
        for r in rows[:5000]:
            tv.insert("", "end", values=[report_cell(c, r.get(c["key"])) for c in cols])
        tot = report_totals(self.app, cols, rows)
        if tot:
            tv.insert("", "end", tags=("tot",), values=[("جمع" if i == 0 else report_cell(c, tot.get(c["key"])) if c["key"] in tot else "")
                                                        for i, c in enumerate(cols)])
        txt = "%d ردیف" % len(rows)
        if len(rows) > 5000:
            txt += " (۵۰۰۰ ردیف اول نمایش داده شده؛ خروجی همه را دارد)"
        if self.note:
            txt += "   ·   " + self.note
        self.sum.configure(text=txt)

    def sort_by(self, key):
        k, rev = self.sort
        self.sort = (key, not rev if k == key else (next((c["kind"] for c in self.cols if c["key"] == key), "") not in ("text", "code", "date", "datetime")))
        self.draw()

    # ---- export
    def export(self, kind):
        if not self.key:
            return
        rep = REPORT_BY_KEY[self.key]
        title = rep[2]
        desc = report_desc(self.params, rep)
        fname = "%s-%s.%s" % (re.sub(r"[\\/:*?\"<>|()«»]", "", title).replace(" ", "-"), today_j().replace("/", "-"), kind)
        p = filedialog.asksaveasfilename(parent=self, defaultextension="." + kind, initialfile=fname,
                                         filetypes=[("PDF", "*.pdf")] if kind == "pdf" else [("Excel", "*.xlsx")])
        if not p:
            return
        rows = self.shown_rows()
        tot = report_totals(self.app, self.cols, rows)
        lines = [desc, self.note]
        try:
            if kind == "pdf":
                write_report_pdf(p, title, lines, self.cols, rows, tot, display_name(self.app.user))
            else:
                write_report_excel(p, title, lines + ["ساخته‌شده: %s%s" % (jdate(now_iso(), True), ("  ·  " + display_name(self.app.user))
                                                                            if self.app.user is not None else "")],
                                   self.cols, rows, tot)
        except Exception as e:
            return messagebox.showerror(self.title(), "ساخت فایل ممکن نشد:\n%s" % e, parent=self)
        L.open_path(p)

    # ---- saved reports («گزارش‌های من», shared by every computer)
    def save_mine(self):
        if not self.key:
            return
        from tkinter import simpledialog
        rep = REPORT_BY_KEY[self.key]
        name = simpledialog.askstring(self.title(), "اسم این گزارش (با همین فیلترها، ستون‌ها و ترتیب):",
                                      initialvalue=rep[2], parent=self)
        if not name or not name.strip():
            return
        p = dict(self.read_params())
        p.pop("d0", None)
        p.pop("d1", None)
        lst = [s for s in self.saved_reports() if s.get("name") != name.strip()]
        lst.append(dict(name=name.strip(), key=self.key, params=p, cols=[c["key"] for c in self.cols], sort=list(self.sort),
                        by=display_name(self.app.user) if self.app.user is not None else ""))
        self.db.save_settings({"saved_reports": json.dumps(lst, ensure_ascii=False)})
        self.fill_list()
        self.app.toast("✓ «%s» در «گزارش‌های من» ذخیره شد (بازه‌ی تاریخ هر بار از نو انتخاب می‌شود)" % name.strip())

    def load_saved(self, s):
        self.params = dict(s.get("params") or {})
        if self.ltv.exists("r:" + s["key"]):
            self.ltv.selection_set(())
        self.open_report(s["key"], self.params, s.get("cols"), s.get("sort"))
        self.h_title.configure(text="★ %s" % s["name"])

    def delete_saved(self):
        sel = self.ltv.selection()
        if not sel or not sel[0].startswith("s:"):
            return messagebox.showinfo(self.title(), "یکی از «گزارش‌های من» را انتخاب کنید.", parent=self)
        s = self._mine[int(sel[0][2:])]
        if not messagebox.askyesno(self.title(), "«%s» حذف شود؟" % s["name"], parent=self):
            return
        lst = [x for x in self.saved_reports() if x.get("name") != s["name"]]
        self.db.save_settings({"saved_reports": json.dumps(lst, ensure_ascii=False)})
        self.fill_list()


# =========================================================================== data import / export centre (3.5)
def write_data_template(path, title, head, widths, rows=(), help_cols=(), examples=(), notes=(), lists=None):
    """
    One consistent Excel format for every group import:
      sheet 1 = the sheet the program reads (header + optional prefilled rows only — no samples to delete),
      «راهنما» = what each column means, «نمونه» = a filled-in example.
    lists: {column index (0-based): [allowed values]} -> drop-down lists in sheet 1.
    """
    import openpyxl
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.styles import Font as XFont, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title[:28]
    ws.sheet_view.rightToLeft = True
    ws.append(head)
    for r in rows:
        ws.append(list(r))
    n = max(ws.max_row + 300, 1500)
    for ci, values in (lists or {}).items():
        dv = DataValidation(type="list", formula1='"%s"' % ",".join(values), allow_blank=True)
        dv.error = "از لیست انتخاب کنید"
        ws.add_data_validation(dv)
        col_l = get_column_letter(ci + 1)
        dv.add("%s2:%s%d" % (col_l, col_l, n))
    _xl_style(ws, 1, len(head), widths)
    ws.freeze_panes = "A2"
    for j, (h, req, _) in enumerate(help_cols, 1):
        if req and j <= len(head):
            ws.cell(1, j).font = XFont(bold=True, color="FFFFFF")
            ws.cell(1, j).fill = PatternFill("solid", fgColor="8A4F1D")
    wi = wb.create_sheet("راهنما")
    wi.sheet_view.rightToLeft = True
    wi.append(["ستون", "اجباری", "توضیح"])
    for h, req, note in help_cols:
        wi.append([h, "بله" if req else "", note])
    wi.append([])
    for line in tuple(notes) + (
            "برنامه فقط برگه‌ی اول («%s») را می‌خواند؛ این برگه و «نمونه» فقط برای راهنمایی است." % ws.title,
            "کد عطر را فقط عدد بنویسید (مثلاً 275). برنامه دقیقاً همان کد را می‌گیرد: 275 هیچ‌وقت 1275 یا 2750 نمی‌شود. "
            "«275 — اسم عطر» هم درست خوانده می‌شود.",
            "ستون «اسم» فقط برای راحتی خواندن شماست و برنامه از آن استفاده نمی‌کند.",
            "ردیف‌های خالی نادیده گرفته می‌شوند. قبل از ثبت، برنامه همه‌ی ردیف‌ها را نشان می‌دهد و ردیف‌های غلط را قرمز می‌کند.",
            "بعد از ثبت، کل فایل با یک «لغو» برمی‌گردد (از پیام پایین صفحه یا «تاریخچه‌ی ثبت‌ها»)."):
        wi.append([line])
        wi.cell(wi.max_row, 1).alignment = Alignment(wrap_text=True)
    _xl_style(wi, 1, 3, [26, 9, 90])
    if examples:
        we = wb.create_sheet("نمونه")
        we.sheet_view.rightToLeft = True
        we.append(head)
        for r in examples:
            we.append(list(r))
        _xl_style(we, 1, len(head), widths)
    wb.save(path)


def _perf_list(app, active=True):
    return sorted([r for r in app.rows if r["active"] or not active], key=lambda r: code_key(r["code"]))


def _code_cell(c):
    return int(c) if str(c).isdigit() else c


def tpl_bulk(app, path, full):
    head = BULK_HEAD
    rows = [[_code_cell(r["code"]), _pname(r)] for r in _perf_list(app)] if full else []
    write_data_template(
        path, "ورود و خروج", head, [12, 34, 18, 10, 16, 12, 16, 24], rows,
        help_cols=[("کد / کالا", True, "کد عطر (فقط عدد)، یا اسم ماده‌ی اولیه دقیقاً مثل «مواد اولیه و ملزومات»")] +
                  [("اسم (فقط برای خواندن)", False, "برنامه از آن استفاده نمی‌کند")] +
                  [("عملیات", False, "از لیست انتخاب کنید: " + "، ".join("%s (%s)" % (n, h) for _, n, _, h in BULK_OPS) +
                    ". اگر خالی بماند، عملیاتی که موقع ورود انتخاب می‌کنید به کار می‌رود.")] +
                  [("مقدار", True, "گرم برای اویل و ادج‌شده؛ تعداد شیشه برای فروش؛ واحد خود ماده برای مواد اولیه. "
                                   "ردیفی که مقدار ندارد نادیده گرفته می‌شود.")] +
                  [("حجم (برای فروش)", False, "فقط برای فروش و برگشت: ۱۰/۳۰/۵۰/۱۰۰ میل یا بادی ۸۰/۱۵۰")] +
                  [("قیمت واحد", False, "برای ورود اویل یا ماده (به ازای هر گرم / واحد)")] +
                  [("ساپلایر", False, "اسم ساپلایر برای ورودها")] + [("توضیح", False, "دلیل خروج، کانال فروش و…")],
        examples=[[24, "اورتو پاریسی مگامار", "ادج", 200], [24, "", "ورود اویل", 500, None, 1500, "afrand"],
                  ["والف ۵۰", "", "ورود ماده اولیه", 300], [275, "", "فروش", 2, "۳۰ میل", None, None, "نمایشگاه"],
                  [1275, "", "خروج ادج‌شده", 15, None, None, None, "ضایعات"]],
        lists={2: [n for _, n, _, _ in BULK_OPS], 4: ["۱۰ میل", "۳۰ میل", "۵۰ میل", "۱۰۰ میل", "بادی ۸۰", "بادی ۱۵۰"]})


RECEIVE_HEAD = ["کد یا اسم کالا", "اسم (فقط برای خواندن)", "نوع (اویل / ادج‌شده / ماده)", "مقدار", "قیمت واحد", "ساپلایر"]


def tpl_receive(app, path, full):
    rows = [[_code_cell(r["code"]), _pname(r), "اویل"] for r in _perf_list(app)] if full else []
    write_data_template(
        path, "ورود کالا", RECEIVE_HEAD, [14, 34, 22, 10, 12, 16], rows,
        help_cols=[("کد یا اسم کالا", True, "کد عطر (فقط عدد) یا اسم ماده‌ی اولیه"), ("اسم (فقط برای خواندن)", False, ""),
                   ("نوع (اویل / ادج‌شده / ماده)", False, "خالی = اویل"), ("مقدار", True, "گرم برای عطر، واحد خود ماده برای مواد"),
                   ("قیمت واحد", False, "قیمت خرید هر گرم / واحد"), ("ساپلایر", False, "")],
        examples=[[24, "اورتو پاریسی مگامار", "اویل", 250, 1500, "afrand"], [275, "", "ادج‌شده", 100], ["والف ۵۰", "", "ماده", 500, 4000]],
        lists={2: ["اویل", "ادج‌شده", "ماده"]})


def tpl_stock(app, path, full):
    write_stock_template(app.db, path, app.rows)


COUNT_HEAD = ["کد عطر", "اسم عطر", "موجودی اویل (گرم)", "موجودی ادج‌شده (گرم)"] + ["شیشه آماده %s" % n for _, n in SIZE_KEYS]


def tpl_count(app, path, full):
    rows = [[_code_cell(r["code"]), _pname(r), round(r["oil"] or 0, 1), round(r["edged"] or 0, 1)] +
            [r.get("r_" + k) or None for k, _, _ in READY_SIZES] for r in _perf_list(app)]
    write_data_template(
        path, "انبارگردانی", COUNT_HEAD, [9, 34, 16, 18] + [12] * 6, rows,
        help_cols=[("کد عطر", True, ""), ("اسم عطر", False, "برای خواندن")] +
                  [("موجودی اویل (گرم)", False, "عدد شمرده‌شده؛ موجودی فعلی برنامه پیش‌فرض نوشته شده. فقط عددهایی را که شمردید عوض کنید.")] +
                  [("موجودی ادج‌شده (گرم)", False, "مثل بالا")] + [("شیشه آماده …", False, "تعداد شیشه‌ی آماده‌ی هر حجم")],
        notes=("عددهای این فایل جایگزین موجودی برنامه می‌شوند (فقط هر جا که با برنامه فرق دارد).",))


def tpl_prices(app, path, full):
    head = ["کد عطر", "اسم عطر", "ساپلایر", "آخرین قیمت ثبت‌شده (برای مقایسه)", "قیمت خرید جدید"]
    rows = [[_code_cell(r["code"]), _pname(r), r["supplier"] or "", r["prices"][-1]["price"] if r["prices"] else None, None]
            for r in _perf_list(app)]
    write_data_template(
        path, "قیمت خرید", head, [9, 34, 16, 22, 16], rows,
        help_cols=[("کد عطر", True, ""), ("اسم عطر", False, ""), ("ساپلایر", False, "اگر عوض شده، اسم تازه را بنویسید"),
                   ("آخرین قیمت ثبت‌شده", False, "فقط برای مقایسه؛ خوانده نمی‌شود"),
                   ("قیمت خرید جدید", True, "قیمت هر گرم اویل. خالی = بدون تغییر. قیمت‌های قبلی در تاریخچه می‌مانند.")])


def tpl_newperf(app, path, full):
    head = ["کد عطر", "اسم عطر", "برند", "ساپلایر", "تگ‌ها", "توضیحات", "موجودی اویل (گرم)", "موجودی ادج‌شده (گرم)"]
    write_data_template(
        path, "عطر جدید", head, [9, 30, 18, 16, 20, 30, 16, 18], [],
        help_cols=[("کد عطر", True, "کد تازه (اگر کد در برنامه باشد، همان عطر به‌روز می‌شود)"), ("اسم عطر", True, ""),
                   ("برند", False, ""), ("ساپلایر", False, "اگر در برنامه نباشد ساخته می‌شود"),
                   ("تگ‌ها", False, "با کاما جدا کنید"), ("توضیحات", False, ""), ("موجودی اویل (گرم)", False, ""),
                   ("موجودی ادج‌شده (گرم)", False, "")],
        examples=[[1700, "Bal d'Afrique", "Byredo", "afrand", "پرفروش", "", 300, 0]])


READY_HEAD = ["کد عطر", "اسم (فقط برای خواندن)", "حجم", "تعداد", "کار", "توضیح"]
READY_SHORT = (("pack", "بسته‌بندی"), ("in", "ورود آماده"), ("out", "خروج آماده"), ("unpack", "باز کردن"))


def tpl_ready(app, path, full):
    rows = [[_code_cell(r["code"]), _pname(r)] for r in _perf_list(app)] if full else []
    write_data_template(
        path, "عطرهای آماده", READY_HEAD, [9, 34, 12, 8, 14, 26], rows,
        help_cols=[("کد عطر", True, ""), ("اسم", False, ""), ("حجم", True, "۱۰/۳۰/۵۰/۱۰۰ میل یا بادی ۸۰/۱۵۰"),
                   ("تعداد", True, "تعداد شیشه (عدد صحیح)"),
                   ("کار", False, "بسته‌بندی (از ادج‌شده کم شود)، ورود آماده (کم نشود)، خروج آماده (خراب، هدیه…)، "
                                  "باز کردن (برگشت به ادج‌شده). خالی = بسته‌بندی"), ("توضیح", False, "")],
        examples=[[275, "", "۳۰ میل", 4, "بسته‌بندی"], [24, "", "۱۰ میل", 10, "بسته‌بندی"]],
        lists={2: [n for _, n in SIZE_KEYS], 4: [n for _, n in READY_SHORT]})


TESTER_HEAD = ["کد عطر", "اسم (فقط برای خواندن)", "مقدار", "واحد", "تاریخ", "توضیح"]


def tpl_testers(app, path, full):
    rows = [[_code_cell(r["code"]), _pname(r)] for r in _perf_list(app)] if full else []
    write_data_template(
        path, "تستر فروشگاه", TESTER_HEAD, [9, 34, 10, 8, 12, 26], rows,
        help_cols=[("کد عطر", True, ""), ("اسم", False, ""), ("مقدار", True, "مقداری که در تستر ریخته شد"),
                   ("واحد", False, "میل یا گرم (خالی = میل)"), ("تاریخ", False, "مثلاً %s (خالی = امروز)" % today_j()), ("توضیح", False, "")],
        examples=[[275, "", 15, "میل", today_j()]], lists={3: ["میل", "گرم"]})


def parse_ready_excel(app, path):
    rows = read_table(path)
    hi, h = find_header(rows, ["کد", "تعداد"])
    if hi is None:
        raise ValueError("ستون‌های «کد عطر» و «تعداد» پیدا نشد. از فرمت «عطرهای آماده» استفاده کنید.")
    cc, cv, cn, co, cnote = col(h, "کد عطر", "کد"), col(h, "حجم"), col(h, "تعداد"), col(h, "کار", "عملیات"), col(h, "توضیح")
    perf = _perf_map(app)
    lines, bad = [], []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        g = lambda c: (r[c] if c is not None and c < len(r) else None)
        n = num(g(cn))
        if g(cc) in (None, "") or not n:
            continue
        code = typed_code(g(cc)) or clean_code(g(cc))
        if code not in perf:
            bad.append("ردیف %d: کد «%s» در برنامه نیست" % (i, g(cc)))
            continue
        v = parse_volume(g(cv))
        if not v:
            bad.append("ردیف %d: حجم «%s» درست نیست" % (i, g(cv) or ""))
            continue
        if n <= 0 or n != int(n):
            bad.append("ردیف %d: تعداد باید عدد صحیح مثبت باشد" % i)
            continue
        t = str(g(co) or "")
        op = "unpack" if "باز" in t else ("in" if "ورود" in t else ("out" if ("خروج" in t or "خراب" in t) else "pack"))
        lines.append(dict(code=code, rk=size_key(*v), n=int(n), op=op, note=str(g(cnote) or "").strip(),
                          label=item_label(perf[code])))
    return lines, bad


def parse_tester_excel(app, path):
    rows = read_table(path)
    hi, h = find_header(rows, ["کد", "مقدار"])
    if hi is None:
        raise ValueError("ستون‌های «کد عطر» و «مقدار» پیدا نشد. از فرمت «تستر فروشگاه» استفاده کنید.")
    cc, cq, cu, cd, cnote = col(h, "کد عطر", "کد"), col(h, "مقدار"), col(h, "واحد"), col(h, "تاریخ"), col(h, "توضیح")
    perf = _perf_map(app)
    db = app.db
    lines, bad = [], []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        g = lambda c: (r[c] if c is not None and c < len(r) else None)
        q = num(g(cq))
        if g(cc) in (None, "") or not q:
            continue
        code = typed_code(g(cc)) or clean_code(g(cc))
        p = perf.get(code)
        if not p:
            bad.append("ردیف %d: کد «%s» در برنامه نیست" % (i, g(cc)))
            continue
        dv = g(cd)
        if isinstance(dv, datetime.datetime):
            d = dv.strftime("%Y-%m-%d") + " 12:00:00"
        else:
            d = parse_jdate(str(dv)) if dv not in (None, "") else now_iso()
        if not d:
            bad.append("ردیف %d: تاریخ «%s» درست نیست" % (i, dv))
            continue
        dens = db.par(p, "density")
        gram = "گرم" in str(g(cu) or "")
        ml, gr = (q / dens if dens else q, q) if gram else (q, q * dens)
        lines.append(dict(code=code, label=item_label(p), ml=ml, g=gr, ts=d, note=str(g(cnote) or "").strip(),
                          cost=tester_cost(db, p, gr, d)))
    return lines, bad


def export_all_data(app, path):
    """every table in one Excel file (a readable backup, for the general manager)"""
    import openpyxl
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for t, title in (("perfumes", "عطرها"), ("movements", "حرکت‌ها"), ("batches", "ثبت‌ها"), ("prices", "قیمت‌ها"),
                     ("suppliers", "ساپلایرها"), ("tags", "تگ‌ها"), ("perfume_tags", "تگ عطرها"), ("materials", "مواد"),
                     ("mat_moves", "حرکت مواد"), ("orders", "سفارش‌ها"), ("order_lines", "اقلام سفارش"), ("files", "فایل‌ها")):
        try:
            rs = app.db.q("SELECT * FROM %s" % t)
        except Exception:
            continue
        ws = wb.create_sheet(title)
        ws.sheet_view.rightToLeft = True
        if rs:
            keys = list(rs[0].keys())
            ws.append(keys)
            for r in rs:
                ws.append([r[k] for k in keys])
            _xl_style(ws, 1, len(keys), [14] * len(keys))
    wb.save(path)


# key, group, title, permission, what it does, templates [(button, fn, full)], import kind, file types
DATA_TYPES = (
    ("ops", "ورود گروهی", "ورود و خروج انبار", "bulk",
     "ادج، ورود اویل و عطر ادج‌شده، خروج و ضایعات، ورود و خروج مواد اولیه، فروش و برگشت دستی — همه در یک فایل.",
     (("فرمت خالی", tpl_bulk, False), ("فرمت با همه‌ی عطرها", tpl_bulk, True)), "bulk", "excel"),
    ("receive", "ورود گروهی", "ورود کالا (خرید)", "receive",
     "رسیدن اویل، عطر ادج‌شده و مواد اولیه با قیمت و ساپلایر.",
     (("فرمت خالی", tpl_receive, False), ("فرمت با همه‌ی عطرها", tpl_receive, True)), "receive", "excel"),
    ("sales", "ورود گروهی", "فروش روزانه (سایت و حضوری)", "sales",
     "همان فایل‌هایی که سایت و نرم‌افزار حسابداری می‌دهند: PDF «لیست تجمیعی انبارداری» سایت و اکسل «جزییات فروش» حضوری. "
     "فرمت جدا لازم ندارد؛ چند فایل را با هم انتخاب کنید.", (), "sales", "sales"),
    ("ready", "ورود گروهی", "عطرهای آماده (بسته‌بندی)", "ready",
     "بسته‌بندی گروهی شیشه‌های آماده یا اصلاح تعدادشان.",
     (("فرمت خالی", tpl_ready, False), ("فرمت با همه‌ی عطرها", tpl_ready, True)), "ready", "excel"),
    ("testers", "ورود گروهی", "پر کردن تستر فروشگاه", "testers",
     "چند تستر ویترین را یک‌جا ثبت کنید (از عطر ادج‌شده کم می‌شود).",
     (("فرمت خالی", tpl_testers, False), ("فرمت با همه‌ی عطرها", tpl_testers, True)), "testers", "excel"),
    ("count", "ورود گروهی", "انبارگردانی (شمارش)", "count",
     "فرمت با موجودی فعلی همه‌ی عطرها پر شده؛ فقط عددهایی را که شمردید عوض کنید.",
     (("فرمت با موجودی فعلی", tpl_count, True),), "stock", "excel"),
    ("prices", "ورود گروهی", "قیمت خرید اویل", "prices",
     "قیمت‌های تازه‌ی خرید را یک‌جا وارد کنید؛ قیمت‌های قبلی در تاریخچه می‌مانند.",
     (("فرمت با همه‌ی عطرها", tpl_prices, True),), "stock", "excel"),
    ("newperf", "ورود گروهی", "تعریف عطر جدید (گروهی)", "new_perfume",
     "چند عطر تازه را با کد، اسم، برند، ساپلایر و تگ یک‌جا اضافه کنید.",
     (("فرمت خالی", tpl_newperf, False),), "stock", "excel"),
    ("stock", "ورود گروهی", "مشخصات کامل عطرها", "count",
     "همه‌ی ستون‌ها: موجودی، ساپلایر، تگ، توضیح، چگالی، نسبت الکل، گرم بادی‌ها، هدف سفارش و آماده‌ها.",
     (("فرمت با اطلاعات فعلی", tpl_stock, True),), "stock", "excel"),
    ("exp_stock", "خروجی", "لیست موجودی (اکسل)", "export",
     "همه‌ی عطرها با موجودی، فروش، روز تا اتمام و… (ستون‌های قیمت و ساپلایر فقط برای کسی که اجازه دارد).", (), "exp_stock", None),
    ("exp_reports", "خروجی", "گزارش‌ها (اکسل و PDF)", "reports",
     "فروش، مصرف، موجودی در تاریخ، پیش‌بینی، سفارش پیشنهادی، ارزش انبار و… با فیلتر و ستون‌های دلخواه.", (), "reports", None),
    ("exp_all", "خروجی", "پشتیبان کامل داده‌ها (اکسل)", "users",
     "همه‌ی جدول‌های برنامه در یک فایل اکسل (فقط مدیر کل).", (), "exp_all", None),
)
DATA_BY_KEY = {d[0]: d for d in DATA_TYPES}
DATA_HELP = {
    "ops": [("کد / کالا", "اجباری", "کد عطر یا اسم ماده"), ("عملیات", "", "از لیست؛ خالی = عملیات پیش‌فرض"),
            ("مقدار", "اجباری", "گرم / تعداد شیشه / واحد ماده"), ("حجم", "", "فقط فروش و برگشت"),
            ("قیمت واحد، ساپلایر، توضیح", "", "اختیاری")],
    "receive": [("کد یا اسم کالا", "اجباری", ""), ("نوع", "", "اویل / ادج‌شده / ماده؛ خالی = اویل"), ("مقدار", "اجباری", ""),
                ("قیمت واحد، ساپلایر", "", "اختیاری")],
    "sales": [("PDF سایت", "", "هر ردیف: بارکد = کد عطر، حجم، تعداد (بارکد با رقم فارسی هم خوانده می‌شود)"),
              ("اکسل حضوری", "", "ستون‌های «کد» (مثل 541-50 یا B491 / BS397 برای بادی) و «تعداد»"),
              ("کالای ناشناخته", "", "در صفحه‌ی بعد با دوبار کلیک وصلش کنید؛ برنامه یاد می‌گیرد")],
    "ready": [("کد عطر", "اجباری", ""), ("حجم", "اجباری", ""), ("تعداد", "اجباری", ""), ("کار", "", "خالی = بسته‌بندی")],
    "testers": [("کد عطر", "اجباری", ""), ("مقدار", "اجباری", ""), ("واحد", "", "میل / گرم"), ("تاریخ", "", "خالی = امروز")],
    "count": [("کد عطر", "اجباری", ""), ("موجودی اویل / ادج‌شده (گرم)", "", "جایگزین موجودی برنامه"),
              ("شیشه آماده‌ها", "", "تعداد هر حجم")],
    "prices": [("کد عطر", "اجباری", ""), ("قیمت خرید جدید", "اجباری", "خالی = بدون تغییر"), ("ساپلایر", "", "")],
    "newperf": [("کد عطر", "اجباری", ""), ("اسم عطر", "اجباری", ""), ("برند، ساپلایر، تگ‌ها، توضیحات، موجودی", "", "اختیاری")],
    "stock": [("کد عطر", "اجباری", ""), ("بقیه‌ی ستون‌ها", "", "خالی = دست نمی‌خورد")],
}


def data_type_allowed(app, d):
    return is_admin(app.user) if d[3] == "users" else app.can(d[3])


class DataCenterPage(Page):
    """one page for every Excel/PDF import and export: pick what, get its format, give the file back"""
    KEY = "data"

    def __init__(self, app, key=None, op=None):
        super().__init__(app)
        self.app, self.db = app, app.db
        self.title("ورود و خروج داده")
        self.key = None
        self.op_default = op or "ادج"
        m = ttk.Frame(self, padding=12, style="App.TFrame")
        m.pack(fill="both", expand=True)
        F = app.F
        side = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1, width=290)
        side.pack(side="right", fill="y")
        side.pack_propagate(False)
        tk.Label(side, text="چه چیزی؟", bg=P["white"], fg=P["brown"], font=F["head"]).pack(anchor="e", padx=10, pady=(8, 2))
        self.ltv = ttk.Treeview(side, show="tree", selectmode="browse")
        self.ltv.column("#0", anchor="e", width=270)
        self.ltv.pack(fill="both", expand=True, padx=6, pady=(0, 8))
        self.ltv.bind("<<TreeviewSelect>>", self.on_pick)
        groups = {}
        first = None
        for d in DATA_TYPES:
            if not data_type_allowed(app, d):
                continue
            if d[1] not in groups:
                groups[d[1]] = self.ltv.insert("", "end", iid="g:" + d[1], text=d[1], open=True)
            self.ltv.insert(groups[d[1]], "end", iid=d[0], text=d[2])
            first = first or d[0]
        self.main = tk.Frame(m, bg=P["app"])
        self.main.pack(side="right", fill="both", expand=True, padx=(0, 10))
        k = key if key in DATA_BY_KEY and self.ltv.exists(key) else (
            app.local.get("last_data") if app.local.get("last_data") and self.ltv.exists(app.local.get("last_data")) else first)
        if k:
            self.ltv.selection_set(k)
            self.ltv.see(k)
            self.show(k)
        else:
            tk.Label(self.main, text="دسترسی به ورود یا خروج داده را ندارید.", bg=P["app"], fg=P["muted"],
                     font=F["head"]).pack(pady=40)

    def on_pick(self, e=None):
        sel = self.ltv.selection()
        if sel and not sel[0].startswith("g:") and sel[0] != self.key:
            self.show(sel[0])

    def card(self, title, num_=None):
        c = tk.Frame(self.main, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        c.pack(fill="x", pady=(0, 10))
        i = tk.Frame(c, bg=P["white"])
        i.pack(fill="x", padx=14, pady=10)
        tk.Label(i, text=("%s) %s" % (num_, title)) if num_ else title, bg=P["white"], fg=P["brown"],
                 font=self.app.F["head"]).pack(anchor="e")
        return i

    def show(self, key):
        d = DATA_BY_KEY[key]
        self.key = key
        self.app.local["last_data"] = key
        save_local(self.app.local)
        for w in self.main.winfo_children():
            w.destroy()
        F, W = self.app.F, P["white"]
        top = self.card(d[2])
        tk.Label(top, text=d[4], bg=W, fg=P["muted"], font=F["base"], wraplength=640, justify="right").pack(anchor="e")
        kind = d[6]
        if d[1] == "خروجی":
            bb = tk.Frame(top, bg=W)
            bb.pack(anchor="e", pady=(10, 0))
            ttk.Button(bb, text={"exp_stock": "ساخت فایل اکسل…", "reports": "رفتن به «گزارش‌دهی»",
                                 "exp_all": "ساخت فایل پشتیبان…"}[kind], style="Accent.TButton",
                       command=lambda: self.do_export(kind)).pack(side="right")
            return
        n = 1
        if d[5]:
            c1 = self.card("فرمت را بگیرید و پر کنید", n)
            n += 1
            bb = tk.Frame(c1, bg=W)
            bb.pack(anchor="e", pady=(6, 0))
            for lbl, fn, full in d[5]:
                ttk.Button(bb, text=lbl + "…", command=lambda fn=fn, full=full, lbl=lbl: self.template(fn, full, lbl)).pack(side="right", padx=(0, 6))
            tk.Label(c1, text="برنامه فقط برگه‌ی اول فایل را می‌خواند؛ توضیح ستون‌ها در برگه‌ی «راهنما» و یک نمونه‌ی پرشده در "
                              "برگه‌ی «نمونه» است. کد عطر را فقط عدد بنویسید (مثلاً 275): دقیقاً همان کد گرفته می‌شود و با "
                              "1275 یا 2750 قاطی نمی‌شود.",
                     bg=W, fg=P["muted"], font=F["small"], wraplength=640, justify="right").pack(anchor="e", pady=(6, 0))
        c3 = self.card("فایل را بدهید و بررسی کنید", n)
        bb = tk.Frame(c3, bg=W)
        bb.pack(fill="x", pady=(6, 0))
        ttk.Button(bb, text="انتخاب فایل…", style="Accent.TButton", command=self.pick).pack(side="right")
        if kind == "bulk":
            tk.Label(bb, text="عملیات ردیف‌های بدون «عملیات»:", bg=W, fg=P["brown"], font=F["small"]).pack(side="right", padx=(16, 4))
            self.op = tk.StringVar(value=self.op_default)
            ttk.Combobox(bb, textvariable=self.op, values=[nm for _, nm, _, _ in BULK_OPS], state="readonly", width=16,
                         justify="right").pack(side="right")
        drop = tk.Label(c3, text="یا فایل را اینجا بکشید و رها کنید", bg=P["app"], fg=P["muted"], font=F["small"],
                        relief="groove", bd=1)
        if enable_dnd(self.app, drop, lambda ps: self.load(ps)):
            drop.pack(fill="x", pady=(8, 0), ipady=8)
        tk.Label(c3, text="صفحه‌ی بعد همه‌ی ردیف‌ها، موجودی قبل و بعد و ردیف‌های غلط (قرمز) را نشان می‌دهد؛ "
                          "تا «ثبت» را نزنید چیزی عوض نمی‌شود.", bg=W, fg=P["muted"], font=F["small"],
                 wraplength=640, justify="right").pack(anchor="e", pady=(6, 0))
        help_ = DATA_HELP.get(key, [])
        if help_:
            c2 = tk.Frame(self.main, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
            c2.pack(fill="both", expand=True)
            tk.Label(c2, text="ستون‌ها" if d[5] else "فایل‌ها چه شکلی‌اند", bg=W, fg=P["brown"], font=F["head"]).pack(anchor="e", padx=14, pady=(8, 0))
            tv = ttk.Treeview(c2, columns=("note", "req", "col"), show="headings", height=len(help_))
            for c, h, w in (("col", "ستون", 190), ("req", "", 60), ("note", "توضیح", 380)):
                tv.heading(c, text=h)
                tv.column(c, width=w, anchor="e" if c != "req" else "center", stretch=c == "note")
            for a_, b_, c_ in help_:
                tv.insert("", "end", values=(c_, b_, a_))
            tv.pack(fill="both", expand=True, padx=10, pady=(4, 10))

    def template(self, fn, full, lbl):
        d = DATA_BY_KEY[self.key]
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         initialfile="فرمت-%s-%s.xlsx" % (re.sub(r"[\\/:*?\"<>|()]", "", d[2]).replace(" ", "-"),
                                                                          today_j().replace("/", "-")),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        try:
            fn(self.app, p, full)
        except Exception as e:
            return messagebox.showerror(self.title(), "ساخت فایل ممکن نشد:\n%s" % e, parent=self)
        L.open_path(p)

    def pick(self):
        d = DATA_BY_KEY[self.key]
        if d[7] == "sales":
            ps = filedialog.askopenfilenames(parent=self, title="فایل‌های فروش (PDF سایت یا اکسل حضوری)",
                                             filetypes=[("فروش", "*.pdf *.xlsx *.xls *.csv"), ("همه", "*.*")])
            if ps:
                self.load(list(ps))
            return
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx *.xls *.csv"), ("همه", "*.*")])
        if p:
            self.load([p])

    def load(self, paths):
        if not paths:
            return
        d = DATA_BY_KEY[self.key]
        kind, app = d[6], self.app
        p = paths[0]
        if kind == "sales":
            return SalesImportWindow(app, list(paths))
        if kind == "bulk":
            op = {nm: k for k, nm, _, _ in BULK_OPS}.get(self.op.get())
            return BulkExcelPage(app, default_op=op, path=p)
        if kind == "receive":
            w = ReceiveWindow(app)
            return w.load_excel(p)
        if kind == "stock":
            return StockImportWindow(app, p, self.key)
        if kind in ("ready", "testers"):
            try:
                lines, bad = (parse_ready_excel if kind == "ready" else parse_tester_excel)(app, p)
            except Exception as e:
                return messagebox.showerror(self.title(), "خواندن فایل ممکن نشد:\n%s" % e, parent=self)
            pg = ReadyPage(app) if kind == "ready" else TesterPage(app)
            pg.lines.extend(lines)
            pg.src_files = [p]
            pg.fill_lines()
            if bad:
                messagebox.showwarning(pg.title(), "%d ردیف به لیست آمد (هنوز ثبت نشده). این ردیف‌ها نیامدند:\n%s" % (
                    len(lines), "\n".join(bad[:20])), parent=pg)
            else:
                app.toast("%d ردیف از فایل آمد؛ بررسی کنید و «ثبت» را بزنید" % len(lines))
            return

    def do_export(self, kind):
        app = self.app
        if kind == "reports":
            return ReportsPage(app)
        if kind == "exp_stock":
            return app.export_excel(rows=app.rows)
        if kind == "exp_all":
            p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                             initialfile="پشتیبان-داده-%s.xlsx" % today_j().replace("/", "-"),
                                             filetypes=[("Excel", "*.xlsx")])
            if not p:
                return
            try:
                export_all_data(app, p)
            except Exception as e:
                return messagebox.showerror(self.title(), "ساخت فایل ممکن نشد:\n%s" % e, parent=self)
            L.open_path(p)


def daily_backup(db):
    """one full copy per day in <data folder>/backups (whichever computer is first), keep the newest N"""
    try:
        d = os.path.join(db.folder, "backups")
        os.makedirs(d, exist_ok=True)
        t = datetime.date.today()
        name = "backup-%04d-%02d-%02d.db" % g2j(t.year, t.month, t.day)
        p = os.path.join(d, name)
        if not os.path.exists(p):
            tmp = p + ".tmp-" + db.pc
            dst = sqlite3.connect(tmp)
            db.con.backup(dst)
            dst.close()
            if not os.path.exists(p):
                os.replace(tmp, p)
            else:
                os.remove(tmp)
        keep = int(db.settings.get("keep_backups") or 30)
        files = sorted(n for n in os.listdir(d) if n.startswith("backup-") and n.endswith(".db"))
        for n in files[:-keep] if keep > 0 else []:
            try:
                os.remove(os.path.join(d, n))
            except OSError:
                pass
    except Exception:
        pass


# --------------------------------------------------------------------------- template button in the main window
def add_template_button(app):
    def do():
        p = filedialog.asksaveasfilename(parent=app, defaultextension=".xlsx",
                                         initialfile="فرمت-موجودی-%s.xlsx" % today_j().replace("/", "-"),
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        try:
            write_stock_template(app.db, p, app.rows)
        except Exception as e:
            return messagebox.showerror(APP_TITLE, str(e))
        if messagebox.askyesno(APP_TITLE, "فایل با موجودی فعلی همه‌ی عطرها ساخته شد:\n%s\nباز شود؟" % p):
            L.open_path(p)
    return do


def main():
    if L.IS_WIN:
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    L.load_private_fonts()
    if IS_MAC:
        load_mac_fonts()
    if not single_instance():
        r = tk.Tk()
        r.withdraw()
        messagebox.showinfo(APP_TITLE, "برنامه‌ی کنترل موجودی همین الان روی این کامپیوتر باز است.\n\n"
                                       "همان پنجره را از نوار پایین صفحه باز کنید. (اگر برنامه دو بار باز باشد، "
                                       "تغییرات یکی از آن‌ها ممکن است به کامپیوترهای دیگر نرسد.)")
        r.destroy()
        sys.exit(0)
    app = App()
    app.mainloop()


_INSTANCE = {}


def single_instance(port=47391):
    """True if this is the only copy of the program running on this computer (a local port works as the lock;
    it is freed automatically when the program closes or crashes)"""
    import socket
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        if L.IS_WIN and hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            s.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        s.bind(("127.0.0.1", port))
        s.listen(1)
    except OSError:
        s.close()
        return False
    except Exception:
        return True          # never block the program because of an unexpected network setup
    _INSTANCE["sock"] = s
    return True


def load_mac_fonts():
    """Register the bundled Vazirmatn fonts for this process on macOS (CoreText)."""
    try:
        import ctypes
        import ctypes.util
        cf = ctypes.cdll.LoadLibrary(ctypes.util.find_library("CoreFoundation"))
        ct = ctypes.cdll.LoadLibrary(ctypes.util.find_library("CoreText"))
        cf.CFURLCreateFromFileSystemRepresentation.restype = ctypes.c_void_p
        cf.CFURLCreateFromFileSystemRepresentation.argtypes = [ctypes.c_void_p, ctypes.c_char_p, ctypes.c_long, ctypes.c_bool]
        ct.CTFontManagerRegisterFontsForURL.restype = ctypes.c_bool
        ct.CTFontManagerRegisterFontsForURL.argtypes = [ctypes.c_void_p, ctypes.c_uint32, ctypes.c_void_p]
        fdir = os.path.join(L.resource_dir(), "fonts")
        for n in os.listdir(fdir):
            if n.lower().endswith(".ttf") and n.lower().startswith("vazir"):
                b = os.path.join(fdir, n).encode("utf-8")
                url = cf.CFURLCreateFromFileSystemRepresentation(None, b, len(b), False)
                if url:
                    ct.CTFontManagerRegisterFontsForURL(url, 1, None)   # 1 = kCTFontManagerScopeProcess
    except Exception:
        pass


def selftest():
    import tempfile
    d = tempfile.mkdtemp()
    db = DB(d, "selftest")
    n = db.seed_from_labels()
    rows = perfume_rows(db)
    db2 = DB(d, "other")
    try:
        png = ChipRenderer(20).strip([{"name": "رو به اتمام", "color": "#B3261E"}, {"name": "VIP", "color": "#2E7D46"}])
        chips_ok = bool(png) and len(png) > 300
    except Exception as e:
        print("chips error", e)
        chips_ok = False
    db.seed_materials()
    mats = material_rows(db)
    code = rows[0]["code"]
    with db.tx("selftest ready") as con:
        con.execute("UPDATE perfumes SET r_30=2 WHERE code=?", (code,))
    p = db.one("SELECT * FROM perfumes WHERE code=?", (code,))
    ready_ok = abs(db.ready_grams(p) - 60 * db.settings["density"]) < 1e-6 and ready_counts(p) == {"30": 2}
    perms_ok = "prices" not in user_perms({"role": "manager", "perms": None}) and \
        "users" in user_perms({"role": "admin", "perms": None})
    try:
        import haal_pdf
        tmpf = os.path.join(d, "selftest.pdf")
        haal_pdf.table_pdf(tmpf, haal_pdf.font_paths(L.resource_dir()), "گزارش آزمایشی", ["از 1405/09/01 تا ۱۴۰۵/۰۹/۱۸"],
                           [dict(label="کد", kind="num", weight=1), dict(label="عطر", kind="text", weight=3)],
                           [["275", "Dior Sauvage — دیور ساواج"]], ["", "جمع"])
        pdf_ok = os.path.getsize(tmpf) > 2000
    except Exception as e:
        print("pdf error", e)
        pdf_ok = False
    code_ok = typed_code("275 — Dior") == "275" and typed_code("۲۷۵") == "275" and \
        LabelMap([("1275 — a", "1275"), ("275 — b", "275")]).get("275") == "275"
    # two copies of the program on one computer (same seq twice): both changes must survive the reload
    d3 = tempfile.mkdtemp()
    x1, x2 = DB(d3, "pcx"), DB(d3, "pcx")
    with x1.tx("a") as con:
        con.execute("INSERT INTO settings(key, value) VALUES('a', '1')")
    with x2.tx("b") as con:
        con.execute("INSERT INTO settings(key, value) VALUES('b', '1')")
    sync_ok = DB(d3, "pcy").one("SELECT COUNT(*) c FROM settings WHERE key IN ('a','b')")["c"] == 2
    print("ready", ready_ok, "perms", perms_ok, "pdf", pdf_ok, "codes", code_ok, "sync", sync_ok)
    ok = n > 900 and len(rows) == n and db2.one("SELECT COUNT(*) c FROM perfumes")["c"] == n and chips_ok and \
        any(m["is_alcohol"] for m in mats) and ready_ok and perms_ok and pdf_ok and code_ok and sync_ok
    print("selftest", "OK" if ok else "FAIL", n, len(rows))
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        selftest()
    main()
