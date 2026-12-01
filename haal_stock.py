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
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import haal_labels as L          # shared look & feel + the site order-PDF parser

APP_NAME = "HaalStock"
APP_TITLE = "کنترل موجودی عطر حال"
VERSION = "1.5"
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


# --------------------------------------------------------------------------- database
SCHEMA = """
CREATE TABLE IF NOT EXISTS perfumes(code TEXT PRIMARY KEY, name TEXT, brand TEXT, supplier_id TEXT,
    oil REAL DEFAULT 0, edged REAL DEFAULT 0, density REAL, alcohol_ratio REAL, body80 REAL, body150 REAL,
    target REAL, notes TEXT DEFAULT '', active INTEGER DEFAULT 1);
CREATE TABLE IF NOT EXISTS suppliers(id TEXT PRIMARY KEY, name TEXT UNIQUE, contact TEXT,
    phone TEXT, other TEXT, address TEXT, lead_days TEXT, min_order TEXT, notes TEXT);
CREATE TABLE IF NOT EXISTS tags(id TEXT PRIMARY KEY, name TEXT UNIQUE, color TEXT,
    multiplier REAL DEFAULT 1, notes TEXT, rule_field TEXT, rule_op TEXT, rule_value REAL);
CREATE TABLE IF NOT EXISTS perfume_tags(code TEXT, tag_id TEXT, PRIMARY KEY(code, tag_id));
CREATE TABLE IF NOT EXISTS prices(id TEXT PRIMARY KEY, code TEXT, supplier_id TEXT,
    price REAL, date TEXT, note TEXT);
CREATE TABLE IF NOT EXISTS batches(id TEXT PRIMARY KEY, ts TEXT, kind TEXT, file_name TEXT, file_hash TEXT,
    rows INTEGER, undone INTEGER DEFAULT 0, note TEXT, computer TEXT);
CREATE TABLE IF NOT EXISTS movements(id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, batch TEXT, kind TEXT,
    code TEXT, oil REAL DEFAULT 0, edged REAL DEFAULT 0, qty INTEGER, volume TEXT, ref TEXT, note TEXT);
CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
CREATE INDEX IF NOT EXISTS ix_mov_batch ON movements(batch);
CREATE INDEX IF NOT EXISTS ix_mov_code ON movements(code);
CREATE INDEX IF NOT EXISTS ix_price_code ON prices(code);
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
}

KIND_NAMES = {"sale_site": "فروش سایت", "sale_shop": "فروش حضوری", "return": "برگشت از فروش",
              "edge": "ادج کردن", "purchase": "خرید اویل", "adjust": "اصلاح موجودی", "import": "ورود اکسل",
              "edged_in": "ورود عطر ادج‌شده"}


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


TABLES = ("settings", "suppliers", "tags", "perfumes", "perfume_tags", "prices", "batches", "movements")


def journal_files(folder):
    try:
        names = os.listdir(folder)
    except OSError:
        return []
    # journal-<computer>.jsonl  (Drive conflict copies like "journal-x (1).jsonl" are read too; duplicates are skipped)
    return sorted(os.path.join(folder, n) for n in names if n.startswith("journal-") and ".jsonl" in n)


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
        con = sqlite3.connect(":memory:", isolation_level=None)
        con.row_factory = sqlite3.Row
        con.executescript(SCHEMA)
        recs, seen, bad = [], set(), 0
        for f in journal_files(self.folder):
            try:
                with open(f, "r", encoding="utf-8") as fh:
                    lines = fh.read().splitlines()
            except OSError:
                continue
            for ln in lines:
                if not ln.strip():
                    continue
                try:
                    r = json.loads(ln)
                except ValueError:
                    bad += 1           # a line still being synced by Drive: picked up on the next reload
                    continue
                key = (r.get("pc"), r.get("seq"))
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
        self.records = len(recs)
        self.partial = bad
        self.sig = self._signature(True)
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
        rec = {"pc": self.pc, "seq": self.seq, "t": datetime.datetime.now().timestamp(), "ts": now_iso(),
               "who": computer_name(), "user": self.user, "desc": desc or describe_ops(ops), "ops": ops}
        line = json.dumps(rec, ensure_ascii=False, separators=(",", ":")) + "\n"
        with open(self.own, "a", encoding="utf-8") as f:
            f.write(line)
            f.flush()
            os.fsync(f.fileno())
        self.last_write = datetime.datetime.now()
        self.log.append(_log_entry(rec))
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
                    if t in ("suppliers", "tags", "prices"):
                        vals = [str(v) if k == "id" and v is not None else v for k, v in zip(keys, vals)]
                    vals = [str(v) if k in ("supplier_id", "tag_id") and v is not None else v for k, v in zip(keys, vals)]
                    con.execute("INSERT OR REPLACE INTO %s(%s) VALUES(%s)" % (t, ",".join(keys), ",".join("?" * len(keys))),
                                vals)
        self.load_settings()

    # ---- per-perfume parameters (own value or the default)
    def par(self, p, key):
        v = p[key] if key in p.keys() else None
        return float(v) if v not in (None, "") else float(self.settings[key])

    def potential(self, p):
        """grams of edged perfume if all oil were edged now"""
        return (p["edged"] or 0) + (p["oil"] or 0) * (1 + self.par(p, "alcohol_ratio"))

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
               ("price", "آخرین قیمت خرید"))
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
    unit = "" if t["rule_field"] == "price" else " گرم"
    val = fmt_money(t["rule_value"]) if t["rule_field"] == "price" else fmt_g(t["rule_value"])
    return "%s %s %s%s" % (RULE_FIELD_NAME.get(t["rule_field"], t["rule_field"]),
                           RULE_OP_NAME.get(t["rule_op"], "بیشتر از"), val, unit)


def rule_match(t, values):
    v = values.get(t["rule_field"])
    if v is None:
        return False
    return v < t["rule_value"] if t["rule_op"] == "<" else v > t["rule_value"]


def perfume_rows(db):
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
    out = []
    for p in db.q("SELECT * FROM perfumes WHERE active=1"):
        d = dict(p)
        d["supplier"] = sup[p["supplier_id"]]["name"] if p["supplier_id"] in sup else ""
        d["supplier_row"] = sup.get(p["supplier_id"])
        d["prices"] = prices.get(p["code"], [])
        d["potential"] = db.potential(p)
        vals = {"edged": p["edged"] or 0, "oil": p["oil"] or 0, "potential": d["potential"],
                "price": d["prices"][-1]["price"] if d["prices"] else None}
        d["tags"] = [t for t in auto if rule_match(t, vals)] + sorted(ptags.get(p["code"], []), key=lambda t: t["name"])
        d["ratio"] = db.par(p, "alcohol_ratio")
        mult = max([t["multiplier"] or 1 for t in d["tags"]] or [1.0])
        d["mult"] = mult
        target = db.par(p, "target") * mult
        need = target - d["potential"]
        step = db.settings["round_to"] or 1
        d["suggest"] = 0 if need <= 0 else math.ceil(need / (1 + d["ratio"]) / step) * step
        d["target_eff"] = target
        out.append(d)
    return out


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


def parse_shop_sales(path):
    """Shop (حضوری) export: rows with type, code like '541-50', quantity."""
    rows = read_table(path)
    hi, h = find_header(rows, ["کد", "تعداد"])
    if hi is None:
        raise ValueError("ستون‌های «کد» و «تعداد» در فایل پیدا نشد.")
    c_code, c_qty = col(h, "کد"), col(h, "تعداد")
    c_type, c_name, c_date, c_no = col(h, "نوع"), col(h, "کالا"), col(h, "تاریخ"), col(h, "شماره")
    out = []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        if not r or c_code is None or c_code >= len(r):
            continue
        raw = str(r[c_code] or "").strip()
        if not raw:
            continue
        typ = str(r[c_type] or "").strip() if c_type is not None else "فروش"
        qty = num(r[c_qty], 1) if c_qty is not None else 1
        code, vol = raw, None
        m = re.match(r"^\s*([0-9۰-۹A-Za-z]+)\s*[-_/]\s*([0-9۰-۹]+)\s*$", raw)
        if m:
            code, vol = clean_code(m.group(1)), int(m.group(2).translate(_DIGITS))
        else:
            code = clean_code(raw)
        name = str(r[c_name] or "") if c_name is not None else ""
        if vol is None:
            mv = re.search(r"([0-9۰-۹]+)\s*میل", name)
            vol = int(mv.group(1).translate(_DIGITS)) if mv else None
        body = "بادی" in name or "body" in name.lower()
        sign = -1 if "برگشت" in typ or "مرجوع" in typ else (1 if ("فروش" in typ or not typ) else 0)
        out.append(dict(line=i, code=code, volume=vol, qty=int(qty or 1), body=body, sign=sign, kind_text=typ,
                        name=name, ref=str(r[c_no] or "") if c_no is not None else "",
                        date=str(r[c_date] or "") if c_date is not None else ""))
    return out


def parse_site_sales(path):
    items, _ = L.parse_order_pdf(path)
    out = []
    for i, it in enumerate(items, 1):
        out.append(dict(line=it.get("row", i), code=clean_code(it["code"]), volume=it.get("volume"),
                        qty=int(it.get("qty") or 1), body=bool(it.get("body")), sign=1, kind_text="فروش سایت",
                        name=it.get("english") or it.get("text", "")[:60], ref="", date=""))
    return out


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
    if not st["reachable"]:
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
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()
        self.F = L.setup_fonts(self)
        L.apply_theme(self, self.F)
        try:
            self.tk.call("tk", "scaling", self.winfo_fpixels("1i") / 72.0)
        except tk.TclError:
            pass
        L.set_window_icon(self)
        self.title("%s  —  نسخه %s" % (APP_TITLE, VERSION))
        self.local = load_local()
        self.db = None
        self.rows = []
        self.open_db(self.local.get("data_dir") or default_data_dir(), first=True)
        self.build()
        self.geometry("1360x820")
        self.minsize(1100, 640)
        self.deiconify()
        self.refresh()
        self.bind("<FocusIn>", self.on_focus)
        self._last_refresh = datetime.datetime.now()
        self.after(30000, self.sync_tick)
        self.after(200, self.update_sync_status)
        if not self.local.get("user_name"):
            self.after(400, self.ask_user_name)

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
        return (self.local.get("user_name") or "").strip() or computer_name()

    def ask_user_name(self):
        from tkinter import simpledialog
        n = simpledialog.askstring(APP_TITLE, "اسم شما روی این کامپیوتر\n(در «گزارش فعالیت» کنار هر کار نوشته می‌شود):",
                                   initialvalue=computer_name(), parent=self)
        self.local["user_name"] = (n or "").strip() or computer_name()
        save_local(self.local)
        self.db.user = self.local["user_name"]
        self.refresh()

    def sync_tick(self):
        """every 30 s: if another computer's journal changed (Drive synced something), reload"""
        try:
            if self.db.changed_elsewhere() and not self.grab_current():
                self.db.reload()
                self.refresh()
        except Exception:
            pass
        self.update_sync_status()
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
    def build(self):
        W = P["white"]
        top = tk.Frame(self, bg=W)
        top.pack(fill="x")
        inner = tk.Frame(top, bg=W, padx=22, pady=12)
        inner.pack(fill="x")
        self.logo = L.logo_image(self)
        if self.logo:
            tk.Label(inner, image=self.logo, bg=W).pack(side="right")
            tk.Frame(inner, bg=P["beige"], width=1, height=44).pack(side="right", padx=18)
        tb = tk.Frame(inner, bg=W)
        tb.pack(side="right")
        tk.Label(tb, text="کنترل موجودی", font=self.F["title"], fg=P["brown"], bg=W).pack(anchor="e")
        self.db_lbl = tk.Label(tb, text="", font=self.F["small"], fg=P["muted"], bg=W)
        self.db_lbl.pack(anchor="e")
        sf = tk.Frame(tb, bg=W)
        sf.pack(anchor="e", pady=(2, 0))
        self.sync_dot = tk.Label(sf, text="●", font=(self.F["base"][0], 13), fg=P["muted"], bg=W, cursor="hand2")
        self.sync_dot.pack(side="right")
        self.sync_lbl = tk.Label(sf, text="", font=self.F["small"], fg=P["muted"], bg=W, cursor="hand2")
        self.sync_lbl.pack(side="right", padx=(4, 10))
        for w in (self.sync_dot, self.sync_lbl):
            w.bind("<Button-1>", lambda e: SyncWindow(self))
        ttk.Button(sf, text="⟳ همگام‌سازی", style="Small.TButton", command=self.sync_now).pack(side="right")
        for txt, cmd in (("⚙  تنظیمات", self.open_settings), ("☷  گزارش فعالیت", lambda: ActivityWindow(self)),
                         ("⏱  تاریخچه", lambda: HistoryWindow(self)),
                         ("#  تگ‌ها", lambda: TagsWindow(self)), ("☰  ساپلایرها", lambda: SuppliersWindow(self))):
            ttk.Button(inner, text=txt, command=cmd).pack(side="left", padx=(0, 8))
        tk.Frame(self, bg=P["copper"], height=2).pack(fill="x")

        # summary cards
        sumf = ttk.Frame(self, padding=(16, 12, 16, 0), style="App.TFrame")
        sumf.pack(fill="x")
        self.cards = {}
        for key, title in (("edged", "عطر ادج‌شده (همه)"), ("oil", "اویل (همه)"),
                           ("potential", "اگر همه‌ی اویل‌ها ادج شوند"), ("low", "عطرهای زیر حد کم")):
            c = tk.Frame(sumf, bg=W, highlightbackground=P["beige"], highlightthickness=1)
            c.pack(side="right", fill="x", expand=True, padx=(0 if key == "edged" else 10, 0))
            tk.Label(c, text=title, font=self.F["small"], fg=P["muted"], bg=W).pack(anchor="e", padx=14, pady=(10, 0))
            v = tk.Label(c, text="—", font=self.F["num"], fg=P["copper"], bg=W)
            v.pack(anchor="e", padx=14)
            s = tk.Label(c, text="", font=self.F["small"], fg=P["muted"], bg=W)
            s.pack(anchor="e", padx=14, pady=(0, 10))
            self.cards[key] = (v, s)

        # actions
        act = ttk.Frame(self, padding=(16, 12, 16, 0), style="App.TFrame")
        act.pack(fill="x")
        ttk.Button(act, text="⬇  ثبت فروش روزانه", style="Accent.TButton", command=self.import_sales).pack(side="right")
        ttk.Button(act, text="ورود اکسل موجودی", command=self.import_stock).pack(side="right", padx=8)
        ttk.Button(act, text="خروجی اکسل (طبق فیلتر)", command=self.export_excel).pack(side="right")
        ttk.Button(act, text="فرمت اکسل موجودی", command=lambda: add_template_button(self)()).pack(side="right", padx=8)
        ttk.Separator(act, orient="vertical").pack(side="right", fill="y", padx=12)
        ttk.Button(act, text="ادج کردن", command=self.do_edge).pack(side="right")
        ttk.Button(act, text="ثبت خرید اویل", command=self.do_purchase).pack(side="right", padx=8)
        ttk.Button(act, text="اصلاح موجودی", command=self.do_adjust).pack(side="right")
        ttk.Button(act, text="ویرایش عطر", command=self.edit_selected).pack(side="right", padx=8)
        ttk.Button(act, text="+ عطر جدید", command=lambda: PerfumeDialog(self, None)).pack(side="right")
        ttk.Button(act, text="↻", width=3, command=self.refresh).pack(side="left")

        # filters
        fc = tk.Frame(self, bg=W, highlightbackground=P["beige"], highlightthickness=1)
        fc.pack(fill="x", padx=16, pady=(12, 0))
        fi = ttk.Frame(fc, padding=(10, 8))
        fi.pack(fill="x")
        ttk.Label(fi, text="جستجو:").pack(side="right")
        self.f_text = tk.StringVar()
        e = ttk.Entry(fi, textvariable=self.f_text, width=22, justify="right")
        e.pack(side="right", padx=(4, 14))
        e.bind("<KeyRelease>", lambda ev: self.fill())
        ttk.Label(fi, text="ساپلایر:").pack(side="right")
        self.f_sup = tk.StringVar(value="همه")
        self.f_sup_cb = ttk.Combobox(fi, textvariable=self.f_sup, state="readonly", width=16, justify="right")
        self.f_sup_cb.pack(side="right", padx=(4, 14))
        self.f_sup_cb.bind("<<ComboboxSelected>>", lambda ev: self.fill())
        ttk.Label(fi, text="تگ:").pack(side="right")
        self.f_tag = tk.StringVar(value="همه")
        self.f_tag_cb = ttk.Combobox(fi, textvariable=self.f_tag, state="readonly", width=14, justify="right")
        self.f_tag_cb.pack(side="right", padx=(4, 14))
        self.f_tag_cb.bind("<<ComboboxSelected>>", lambda ev: self.fill())
        ttk.Label(fi, text="شرط:").pack(side="right")
        self.CONDS = ["همه", "ادج‌شده کمتر از", "کل (اگر اویل ادج شود) کمتر از", "اویل کمتر از",
                      "نیاز به سفارش دارد", "بدون ساپلایر", "موجودی منفی"]
        self.f_cond = tk.StringVar(value="همه")
        cb = ttk.Combobox(fi, textvariable=self.f_cond, state="readonly", width=24, justify="right", values=self.CONDS)
        cb.pack(side="right", padx=4)
        cb.bind("<<ComboboxSelected>>", lambda ev: self.fill())
        self.f_val = tk.StringVar(value="150")
        ev = ttk.Entry(fi, textvariable=self.f_val, width=7, justify="center")
        ev.pack(side="right", padx=4)
        ev.bind("<KeyRelease>", lambda e_: self.fill())
        ttk.Label(fi, text="گرم").pack(side="right")
        ttk.Button(fi, text="پاک کردن فیلترها", command=self.clear_filters).pack(side="left")

        # table
        body = ttk.Frame(self, padding=(16, 10, 16, 0), style="App.TFrame")
        body.pack(fill="both", expand=True)
        card = tk.Frame(body, bg=W, highlightbackground=P["beige"], highlightthickness=1)
        card.pack(fill="both", expand=True)
        ci = ttk.Frame(card, padding=6)
        ci.pack(fill="both", expand=True)
        cols = ("suggest", "price", "potential", "edged", "oil", "tags", "supplier", "name", "code")
        heads = {"code": "کد", "name": "عطر", "supplier": "ساپلایر", "tags": "تگ‌ها", "oil": "اویل (g)",
                 "edged": "ادج‌شده (g)", "potential": "کل اگر ادج شود (g)", "price": "آخرین قیمت خرید",
                 "suggest": "پیشنهاد سفارش اویل (g)"}
        widths = {"code": 70, "name": 250, "supplier": 120, "tags": 150, "oil": 90, "edged": 100,
                  "potential": 130, "price": 150, "suggest": 150}
        try:
            self.chips = ChipRenderer(height=20)
        except Exception:
            self.chips = None
        self.chip_imgs = {}
        if self.chips:
            cols = tuple(c for c in cols if c != "tags")
        self.tv = ttk.Treeview(ci, columns=cols, show=("tree headings" if self.chips else "headings"),
                               selectmode="extended")
        if self.chips:
            self.tv.heading("#0", text="تگ‌ها", command=lambda: self.sort_by("tags"))
            self.tv.column("#0", width=260, minwidth=120, stretch=True, anchor="e")
        for c in cols:
            self.tv.heading(c, text=heads[c], command=lambda c=c: self.sort_by(c))
            self.tv.column(c, width=widths[c], anchor="e" if c in ("name", "supplier", "tags") else "center",
                           stretch=c in ("name", "tags"))
        sb = ttk.Scrollbar(ci, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        self.tv.pack(side="left", fill="both", expand=True)
        self.tv.tag_configure("low", background=P["err_bg"])
        self.tv.tag_configure("warn", background=P["amb_bg"])
        self.tv.tag_configure("neg", background=P["err_bg"], foreground=P["err"])
        self.tv.bind("<Double-1>", lambda e: self.edit_selected())
        self.sort_col, self.sort_rev = "code", False
        foot = ttk.Frame(self, padding=(16, 6), style="App.TFrame")
        foot.pack(fill="x")
        self.foot_lbl = ttk.Label(foot, text="", style="App.TLabel")
        self.foot_lbl.pack(side="right")
        ttk.Label(foot, text="قرمز: کل (حتی با ادج همه‌ی اویل) زیر حد کم   ·   زرد: ادج‌شده زیر حد کم ولی اویل هست",
                  style="App.TLabel", foreground=P["muted"]).pack(side="left")

    # ---------------------------------------------------------------- data -> screen
    def refresh(self):
        try:
            self.rows = perfume_rows(self.db)
        except sqlite3.OperationalError as e:
            messagebox.showerror(APP_TITLE, "خواندن داده ممکن نشد:\n%s" % e)
            return
        self._last_refresh = datetime.datetime.now()
        self.chip_imgs = {}
        sups = ["همه", "بدون ساپلایر"] + [r["name"] for r in self.db.q("SELECT name FROM suppliers ORDER BY name")]
        self.f_sup_cb.configure(values=sups)
        tags = ["همه", "بدون تگ"] + [r["name"] for r in self.db.q("SELECT name FROM tags ORDER BY name")]
        self.f_tag_cb.configure(values=tags)
        self.db_lbl.configure(text="کاربر: %s   ·   پوشه‌ی داده: %s" % (self.db.user, self.db.folder))
        low = self.db.settings["low"]
        te = sum(r["edged"] or 0 for r in self.rows)
        to = sum(r["oil"] or 0 for r in self.rows)
        tp = sum(r["potential"] for r in self.rows)
        nlow = sum(1 for r in self.rows if r["potential"] < low)
        self.cards["edged"][0].configure(text=fmt_g(te) + " g")
        self.cards["oil"][0].configure(text=fmt_g(to) + " g")
        self.cards["potential"][0].configure(text=fmt_g(tp) + " g")
        self.cards["low"][0].configure(text=str(nlow))
        self.cards["edged"][1].configure(text="%d عطر" % sum(1 for r in self.rows if (r["edged"] or 0) > 0))
        self.cards["oil"][1].configure(text="%d عطر" % sum(1 for r in self.rows if (r["oil"] or 0) > 0))
        self.cards["potential"][1].configure(text="ادج‌شده + اویل × (۱ + نسبت الکل)")
        self.cards["low"][1].configure(text="کل کمتر از %s گرم" % fmt_g(low))
        self.fill()

    def clear_filters(self):
        self.f_text.set("")
        self.f_sup.set("همه")
        self.f_tag.set("همه")
        self.f_cond.set("همه")
        self.fill()

    def filtered(self):
        t = L.norm_search(self.f_text.get()) if self.f_text.get().strip() else ""
        sup, tag, cond = self.f_sup.get(), self.f_tag.get(), self.f_cond.get()
        val = num(self.f_val.get(), 0) or 0
        out = []
        for r in self.rows:
            if t and t not in L.norm_search("%s %s %s %s" % (r["code"], r["brand"] or "", r["name"] or "", r["notes"] or "")):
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
            if cond == "بدون ساپلایر" and r["supplier"]:
                continue
            if cond == "موجودی منفی" and not (e < 0 or o < 0):
                continue
            out.append(r)
        key = {"code": lambda r: code_key(r["code"]), "name": lambda r: (r["brand"] or "", r["name"] or ""),
               "supplier": lambda r: r["supplier"], "tags": lambda r: ",".join(x["name"] for x in r["tags"]),
               "oil": lambda r: r["oil"] or 0, "edged": lambda r: r["edged"] or 0,
               "potential": lambda r: r["potential"], "suggest": lambda r: r["suggest"],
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
        self.sort_rev = (not self.sort_rev) if self.sort_col == c else c in ("suggest", "potential", "oil", "edged")
        self.sort_col = c
        self.fill()

    def fill(self):
        sel = set(self.tv.selection())
        self.tv.delete(*self.tv.get_children())
        low = self.db.settings["low"]
        rows = self.filtered()
        for r in rows:
            e, o, p = r["edged"] or 0, r["oil"] or 0, r["potential"]
            tag = "neg" if (e < 0 or o < 0) else ("low" if p < low else ("warn" if e < low else ""))
            pr = r["prices"][-1] if r["prices"] else None
            ptxt = ""
            if pr:
                ptxt = fmt_money(pr["price"])
                if len(r["prices"]) > 1 and r["prices"][-2]["price"]:
                    ch = (pr["price"] - r["prices"][-2]["price"]) / r["prices"][-2]["price"] * 100
                    ptxt += "  (%s%.0f%%)" % ("▲" if ch > 0 else ("▼" if ch < 0 else ""), abs(ch))
            vals = [fmt_g(r["suggest"]) if r["suggest"] else "—", ptxt, fmt_g(p), fmt_g(e), fmt_g(o),
                    "، ".join(x["name"] for x in r["tags"]), r["supplier"],
                    ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), r["code"]]
            kw = {}
            if self.chips:
                del vals[5]
                img = self.chip_image(r["tags"])
                if img is not None:
                    kw["image"] = img
            self.tv.insert("", "end", iid=r["code"], tags=(tag,), values=vals, **kw)
        for s in sel:
            if self.tv.exists(s):
                self.tv.selection_add(s)
        fe = sum(r["edged"] or 0 for r in rows)
        fo = sum(r["oil"] or 0 for r in rows)
        fp = sum(r["potential"] for r in rows)
        fs = sum(r["suggest"] for r in rows)
        self.foot_lbl.configure(text="%d عطر در لیست   ·   ادج‌شده %s g   ·   اویل %s g   ·   کل اگر ادج شود %s g"
                                     "   ·   مجموع پیشنهاد سفارش %s g اویل" % (len(rows), fmt_g(fe), fmt_g(fo),
                                                                              fmt_g(fp), fmt_g(fs)))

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

    # ---------------------------------------------------------------- stock actions
    def new_batch(self, con, kind, rows=0, file_name="", fhash="", note=""):
        bid = uuid.uuid4().hex[:12]
        con.execute("INSERT INTO batches(id, ts, kind, file_name, file_hash, rows, note, computer) VALUES(?,?,?,?,?,?,?,?)",
                    (bid, now_iso(), kind, file_name, fhash, rows, note, computer_name()))
        return bid

    def move(self, con, batch, kind, code, oil=0.0, edged=0.0, qty=None, volume="", ref="", note=""):
        con.execute("UPDATE perfumes SET oil = COALESCE(oil,0) + ?, edged = COALESCE(edged,0) + ? WHERE code=?",
                    (oil, edged, code))
        con.execute("INSERT INTO movements(ts, batch, kind, code, oil, edged, qty, volume, ref, note) "
                    "VALUES(?,?,?,?,?,?,?,?,?,?)", (now_iso(), batch, kind, code, oil, edged, qty, str(volume or ""),
                                                   ref, note))

    def do_edge(self):
        r = self.selected()
        if r:
            EdgeDialog(self, r)

    def do_purchase(self):
        r = self.selected()
        if r:
            PurchaseDialog(self, r)

    def do_adjust(self):
        r = self.selected()
        if r:
            AdjustDialog(self, r)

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
            write_export(self.db, rows, path, self.filter_desc())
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


# --------------------------------------------------------------------------- Excel export
STOCK_HEAD = ["کد عطر", "اسم عطر", "برند", "ساپلایر", "قیمت خرید جدید", "موجودی اویل (گرم)",
              "موجودی ادج‌شده (گرم)", "تگ‌ها", "توضیحات", "چگالی (گرم بر میل)", "نسبت الکل به اویل",
              "بادی ۸۰ (گرم)", "بادی ۱۵۰ (گرم)", "هدف سفارش (گرم)"]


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


def write_export(db, rows, path, desc):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "لیست سفارش و موجودی"
    ws.append(["موجودی عطر حال — %s — %s" % (today_j(), desc)])
    ws["A1"].font = Font(bold=True, size=12, color="54371C")
    head = ["کد", "برند", "عطر", "ساپلایر", "تلفن ساپلایر", "تگ‌ها", "توضیحات", "اویل (g)", "ادج‌شده (g)",
            "کل اگر ادج شود (g)", "هدف (g)", "پیشنهاد سفارش اویل (g)", "آخرین قیمت خرید", "تاریخ آخرین قیمت",
            "قیمت قبلی", "تغییر قیمت", "روند قیمت"]
    ws.append(head)
    red = PatternFill("solid", fgColor="FBE9E6")
    amb = PatternFill("solid", fgColor="FFF1D6")
    low = db.settings["low"]
    for r in rows:
        pr = r["prices"]
        last = pr[-1] if pr else None
        prev = pr[-2] if len(pr) > 1 else None
        ch = None
        if last and prev and prev["price"]:
            ch = (last["price"] - prev["price"]) / prev["price"]
        sup = r.get("supplier_row")
        ws.append([int(r["code"]) if str(r["code"]).isdigit() else r["code"], r["brand"] or "", r["name"] or "",
                   r["supplier"], (sup["phone"] if sup else "") or "", "، ".join(t["name"] for t in r["tags"]),
                   r["notes"] or "", round(r["oil"] or 0, 1), round(r["edged"] or 0, 1), round(r["potential"], 1),
                   round(r["target_eff"], 1), r["suggest"], last["price"] if last else None,
                   jdate(last["date"]) if last else "", prev["price"] if prev else None, ch, price_trend(pr, 6)])
        i = ws.max_row
        ws.cell(i, 16).number_format = "+0%;-0%;0%"
        for j in (8, 9, 10, 11, 12, 13, 15):
            ws.cell(i, j).number_format = "#,##0.##"
        if r["potential"] < low:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = red
        elif (r["edged"] or 0) < low:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = amb
    n = ws.max_row
    ws.append([])
    ws.append(["جمع", "", "", "", "", "", "", "=SUM(H3:H%d)" % n, "=SUM(I3:I%d)" % n, "=SUM(J3:J%d)" % n, "",
               "=SUM(L3:L%d)" % n])
    for j in range(1, 13):
        ws.cell(ws.max_row, j).font = Font(bold=True)
        ws.cell(ws.max_row, j).number_format = "#,##0.##"
    _xl_style(ws, 2, len(head), [8, 16, 26, 16, 14, 18, 26, 11, 12, 14, 10, 14, 14, 13, 12, 10, 60])
    ws.auto_filter.ref = "A2:%s%d" % (ws.cell(2, len(head)).column_letter, n)

    # per supplier: what to order
    ws2 = wb.create_sheet("سفارش به تفکیک ساپلایر")
    ws2.append(["ساپلایر", "تلفن / تماس", "کد", "عطر", "پیشنهاد سفارش اویل (g)", "آخرین قیمت", "مبلغ تقریبی"])
    by = {}
    for r in rows:
        if r["suggest"] > 0:
            by.setdefault(r["supplier"] or "— بدون ساپلایر —", []).append(r)
    for s in sorted(by):
        tot = 0
        for r in sorted(by[s], key=lambda r: code_key(r["code"])):
            last = r["prices"][-1]["price"] if r["prices"] else None
            sup = r.get("supplier_row")
            amount = last * r["suggest"] if last else None
            tot += amount or 0
            ws2.append([s, ((sup["phone"] or "") + " " + (sup["contact"] or "")).strip() if sup else "", r["code"],
                        ("%s %s" % (r["brand"] or "", r["name"] or "")).strip(), r["suggest"], last, amount])
        ws2.append(["جمع " + s, "", "", "", sum(r["suggest"] for r in by[s]), "", tot or None])
        for j in range(1, 8):
            ws2.cell(ws2.max_row, j).font = Font(bold=True)
        ws2.append([])
    for row in ws2.iter_rows(min_row=2):
        for c in row[4:7]:
            c.number_format = "#,##0"
    _xl_style(ws2, 1, 7, [20, 22, 8, 34, 18, 14, 16])

    # price history
    ws3 = wb.create_sheet("تاریخچه‌ی قیمت")
    ws3.append(["کد", "عطر", "تاریخ", "ساپلایر", "قیمت (%s)" % db.settings["price_unit"], "تغییر نسبت به قبلی", "توضیح"])
    sups = {r["id"]: r["name"] for r in db.q("SELECT id, name FROM suppliers")}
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
    for k, v in (("تاریخ", today_j()), ("فیلتر", desc), ("تعداد عطر", len(rows)),
                 ("مجموع ادج‌شده (g)", round(sum(r["edged"] or 0 for r in rows), 1)),
                 ("مجموع اویل (g)", round(sum(r["oil"] or 0 for r in rows), 1)),
                 ("کل اگر همه‌ی اویل‌ها ادج شوند (g)", round(sum(r["potential"] for r in rows), 1)),
                 ("مجموع پیشنهاد سفارش اویل (g)", sum(r["suggest"] for r in rows)),
                 ("هدف پیش‌فرض (g)", db.settings["target"]), ("حد کم (g)", db.settings["low"])):
        ws4.append([k, v])
        ws4.cell(ws4.max_row, 1).font = Font(bold=True)
    ws4.column_dimensions["A"].width = 34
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
                   r["body80"], r["body150"], r["target"]])
    _xl_style(ws, 1, len(STOCK_HEAD), [9, 28, 16, 16, 14, 16, 18, 20, 30, 14, 14, 12, 12, 14])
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
            "کد عطری که در برنامه نیست، به‌عنوان عطر جدید اضافه می‌شود."):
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
        sups = [""] + [s["name"] for s in self.db.q("SELECT name FROM suppliers ORDER BY name")]
        cur = self.db.one("SELECT name FROM suppliers WHERE id=?", (g("supplier_id"),)) if g("supplier_id") else None
        self.sup = tk.StringVar(value=cur["name"] if cur else "")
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
        nb.add(t2, text="قیمت‌های خرید")
        self.ptv = ttk.Treeview(t2, columns=("note", "sup", "price", "date"), show="headings", height=10)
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
        # --- tab 3: movements
        t3 = ttk.Frame(nb, padding=12)
        nb.add(t3, text="گردش موجودی")
        mtv = ttk.Treeview(t3, columns=("note", "edged", "oil", "qty", "kind", "ts"), show="headings", height=12)
        for c, h, w in (("ts", "زمان", 120), ("kind", "نوع", 110), ("qty", "تعداد/حجم", 80), ("oil", "اویل", 80),
                        ("edged", "ادج‌شده", 80), ("note", "توضیح", 220)):
            mtv.heading(c, text=h)
            mtv.column(c, width=w, anchor="center" if c != "note" else "e")
        mtv.pack(fill="both", expand=True)
        if code:
            for m in self.db.q("SELECT m.*, b.undone FROM movements m LEFT JOIN batches b ON b.id=m.batch "
                               "WHERE m.code=? ORDER BY m.id DESC LIMIT 300", (code,)):
                mtv.insert("", "end", values=(
                    ("(لغو شده) " if m["undone"] else "") + (m["note"] or m["ref"] or ""),
                    fmt_g(m["edged"]) if m["edged"] else "", fmt_g(m["oil"]) if m["oil"] else "",
                    ("%s × %s" % (m["qty"], m["volume"])) if m["qty"] else "", KIND_NAMES.get(m["kind"], m["kind"]),
                    jdate(m["ts"], True)))
        self.load_prices()
        self.buttons("ذخیره", self.ok)
        self.place()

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
                        "body80=?, body150=?, target=? WHERE code=?",
                        (self.e_name.var.get().strip(), self.e_brand.var.get().strip(), sid,
                         self.notes.get("1.0", "end").strip(), vals["density"], vals["alcohol_ratio"],
                         vals["body80"], vals["body150"], vals["target"], code))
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


class SettingsDialog(Dialog):
    def __init__(self, app):
        super().__init__(app, "تنظیمات")
        s = self.db.settings
        ttk.Label(self.body, text="پیش‌فرض‌ها (برای هر عطر جداگانه هم قابل تغییرند)", style="Head.TLabel").grid(
            row=self.r, column=0, columnspan=2, sticky="e", pady=(0, 6))
        self.r += 1
        self.f = {}
        for k, lbl, hint in (
                ("density", "چگالی (گرم در هر میل):", "هر میل عطر چند گرم است؛ ۱ یعنی ۵۰ میل = ۵۰ گرم"),
                ("alcohol_ratio", "نسبت الکل به اویل:", "۱ یعنی ۱۰۰ گرم اویل → ۲۰۰ گرم ادج‌شده"),
                ("body80", "بادی کلون ۸۰ میل (گرم ادج‌شده):", None),
                ("body150", "بادی کلون ۱۵۰ میل (گرم ادج‌شده):", None),
                ("target", "هدف سفارش هر عطر (گرم):", "پیشنهاد سفارش = (هدف × ضریب تگ − کل اگر ادج شود) ÷ (۱ + نسبت الکل)"),
                ("low", "حد «موجودی کم» (گرم):", "در جدول قرمز/زرد می‌شوند"),
                ("round_to", "گرد کردن پیشنهاد سفارش به:", "مثلاً ۱۰ یعنی 137 → 140 گرم"),
                ("price_unit", "واحد قیمت:", None)):
            self.f[k] = self.row(lbl, self.entry(fmt_g(s[k]).replace(",", "") if k != "price_unit" else s[k], 16,
                                                 "center"), hint)
        ttk.Separator(self.body).grid(row=self.r, column=0, columnspan=2, sticky="ew", pady=10)
        self.r += 1
        self.uname = self.row("نام کاربر این کامپیوتر:", self.entry(self.app.db.user, 24),
                              "در «گزارش فعالیت» کنار کارهای این کامپیوتر نوشته می‌شود")
        ttk.Label(self.body, text="پوشه‌ی داده — برای چند کامپیوتر: یک پوشه در Google Drive", style="Head.TLabel").grid(
            row=self.r, column=0, columnspan=2, sticky="e")
        self.r += 1
        df = ttk.Frame(self.body)
        self.path = tk.StringVar(value=self.db.folder)
        ttk.Entry(df, textvariable=self.path, width=55, state="readonly").pack(side="right", fill="x", expand=True)
        self.row("پوشه:", df, "این کامپیوتر: %s" % self.db.pc)
        bf = ttk.Frame(self.body)
        ttk.Button(bf, text="انتخاب پوشه‌ی Google Drive…", command=self.choose_folder).pack(side="right")
        ttk.Button(bf, text="پشتیبان‌گیری…", command=self.backup).pack(side="right", padx=8)
        self.row("", bf)
        self.buttons("ذخیره", self.ok)
        self.place()

    def ok(self):
        d = {}
        for k, e in self.f.items():
            if k == "price_unit":
                d[k] = e.var.get().strip() or DEFAULT_SETTINGS[k]
                continue
            v = num(e.var.get())
            if v is None or v < 0:
                return self.err("مقدار «%s» درست نیست." % k)
            d[k] = v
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
class ListEditor(tk.Toplevel):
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
        self.tv = ttk.Treeview(left, columns=[c for c, _, _ in cols], show="headings", height=16)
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
        for k, v in self.vars.items():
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
              ("address", "آدرس:"), ("lead_days", "زمان تحویل:"), ("min_order", "حداقل سفارش:"), ("notes", "توضیحات:"))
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
        messagebox.showinfo(self.TITLE, "به %d عطر اختصاص داده شد." % len(codes), parent=self)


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


class ActivityWindow(tk.Toplevel):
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
        self.tv = ttk.Treeview(card, columns=("desc", "who", "user", "ts"), show="headings", height=20)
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
        self.geometry("1080x660+%d+%d" % (app.winfo_rootx() + 60, app.winfo_rooty() + 40))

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
class HistoryWindow(tk.Toplevel):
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
        self.btv = ttk.Treeview(top, columns=("pc", "st", "rows", "file", "kind", "ts"), show="headings", height=12)
        for c, h, w in (("ts", "زمان", 130), ("kind", "نوع", 120), ("file", "فایل / عطر", 300), ("rows", "ردیف", 60),
                        ("st", "وضعیت", 90), ("pc", "کامپیوتر", 110)):
            self.btv.heading(c, text=h)
            self.btv.column(c, width=w, anchor="e" if c == "file" else "center")
        self.btv.pack(fill="both", expand=True, padx=6, pady=6)
        self.btv.bind("<<TreeviewSelect>>", lambda e: self.show_moves())
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x", pady=8)
        ttk.Button(bar, text="لغو این ثبت (برگرداندن موجودی)", command=self.undo).pack(side="right")
        ttk.Label(bar, text="با لغو، همه‌ی تغییرات موجودی آن ثبت برعکس می‌شود.", style="App.TLabel",
                  foreground=P["muted"]).pack(side="right", padx=10)
        bot = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        bot.pack(fill="both", expand=True)
        self.mtv = ttk.Treeview(bot, columns=("note", "edged", "oil", "qty", "name", "code"), show="headings", height=10)
        for c, h, w in (("code", "کد", 70), ("name", "عطر", 220), ("qty", "تعداد × حجم", 100), ("oil", "اویل", 90),
                        ("edged", "ادج‌شده", 90), ("note", "توضیح", 260)):
            self.mtv.heading(c, text=h)
            self.mtv.column(c, width=w, anchor="e" if c in ("name", "note") else "center")
        self.mtv.pack(fill="both", expand=True, padx=6, pady=6)
        self.load()
        self.geometry("1050x700+%d+%d" % (app.winfo_rootx() + 60, app.winfo_rooty() + 40))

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
        for m in self.db.q("SELECT * FROM movements WHERE batch=? ORDER BY id", (s[0],)):
            self.mtv.insert("", "end", values=(m["note"] or m["ref"] or "", fmt_g(m["edged"]) if m["edged"] else "",
                                               fmt_g(m["oil"]) if m["oil"] else "",
                                               ("%s × %s" % (m["qty"], m["volume"])) if m["qty"] else "",
                                               names.get(m["code"], ""), m["code"]))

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
            for m in con.execute("SELECT * FROM movements WHERE batch=?", (b["id"],)).fetchall():
                con.execute("UPDATE perfumes SET oil=COALESCE(oil,0)-?, edged=COALESCE(edged,0)-? WHERE code=?",
                            (m["oil"] or 0, m["edged"] or 0, m["code"]))
            if b["kind"] == "import":
                con.execute("DELETE FROM prices WHERE note=?", ("batch:" + b["id"],))
            con.execute("UPDATE batches SET undone=1 WHERE id=?", (b["id"],))
        self.load()
        self.app.refresh()


# --------------------------------------------------------------------------- daily sales
class SalesImportWindow(tk.Toplevel):
    def __init__(self, app, paths):
        super().__init__(app)
        self.app = app
        self.db = app.db
        self.title("ثبت فروش روزانه")
        self.configure(bg=P["app"])
        self.transient(app)
        self.files = []          # (path, kind, hash, rows)
        problems = []
        perf = {r["code"]: r for r in app.rows}
        for p in paths:
            try:
                kind = "sale_site" if p.lower().endswith(".pdf") else "sale_shop"
                rows = parse_site_sales(p) if kind == "sale_site" else parse_shop_sales(p)
            except Exception as e:
                problems.append("%s: %s" % (os.path.basename(p), e))
                continue
            h = file_hash(p)
            prev = self.db.one("SELECT ts FROM batches WHERE file_hash=? AND undone=0", (h,))
            for r in rows:
                pr = perf.get(r["code"])
                r["perfume"] = pr
                r["include"] = True
                r["status"] = ""
                if r["sign"] == 0:
                    r["include"], r["status"] = False, "نوع «%s» — حساب نمی‌شود" % r["kind_text"]
                elif not pr:
                    r["include"], r["status"] = False, "کد در لیست عطرها نیست"
                elif not r["volume"]:
                    r["include"], r["status"] = False, "حجم مشخص نیست"
                elif r["volume"] in (3, 5) or (r["volume"] < 10 and not r["body"]):
                    r["include"], r["status"] = False, "تستر — حساب نمی‌شود"
                else:
                    r["grams"] = self.db.usage(pr, r["volume"], r["body"]) * r["qty"] * r["sign"]
            self.files.append(dict(path=p, kind=kind, hash=h, rows=rows, dup=prev["ts"] if prev else None))
        m = ttk.Frame(self, padding=14, style="App.TFrame")
        m.pack(fill="both", expand=True)
        info = []
        for f in self.files:
            info.append("%s — %s — %d ردیف%s" % (os.path.basename(f["path"]), KIND_NAMES[f["kind"]], len(f["rows"]),
                                                 ("   ⚠ این فایل در %s ثبت شده است!" % jdate(f["dup"], True)) if f["dup"] else ""))
        info += ["خطا: " + x for x in problems]
        ttk.Label(m, text="\n".join(info) or "فایلی خوانده نشد", style="App.TLabel", justify="right").pack(anchor="e")
        card = tk.Frame(m, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        card.pack(fill="both", expand=True, pady=10)
        cols = ("status", "after", "grams", "qty", "vol", "name", "code", "inc")
        self.tv = ttk.Treeview(card, columns=cols, show="headings", height=18)
        for c, h, w in (("inc", "کم شود", 60), ("code", "کد", 60), ("name", "عطر", 230), ("vol", "حجم", 70),
                        ("qty", "تعداد", 55), ("grams", "کسر (g)", 80), ("after", "ادج‌شده بعد از کسر", 130),
                        ("status", "توضیح", 240)):
            self.tv.heading(c, text=h)
            self.tv.column(c, width=w, anchor="e" if c in ("name", "status") else "center")
        sb = ttk.Scrollbar(card, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        self.tv.pack(fill="both", expand=True, padx=6, pady=6)
        self.tv.tag_configure("off", foreground=P["muted"])
        self.tv.tag_configure("neg", background=P["err_bg"])
        self.tv.tag_configure("low", background=P["amb_bg"])
        self.tv.bind("<Double-1>", self.toggle)
        bar = ttk.Frame(m, style="App.TFrame")
        bar.pack(fill="x")
        self.sum_lbl = ttk.Label(bar, text="", style="App.TLabel")
        self.sum_lbl.pack(side="right")
        ttk.Button(bar, text="ثبت و کم کردن از موجودی", style="Accent.TButton", command=self.apply).pack(side="left")
        ttk.Button(bar, text="انصراف", command=self.destroy).pack(side="left", padx=8)
        ttk.Label(m, text="دوبار کلیک روی هر ردیف: حساب شود / نشود.   قرمز: موجودی ادج‌شده منفی می‌شود.",
                  style="App.TLabel", foreground=P["muted"]).pack(anchor="e", pady=(6, 0))
        self.fill()
        self.geometry("1100x680+%d+%d" % (app.winfo_rootx() + 50, app.winfo_rooty() + 20))
        self.grab_set()

    def all_rows(self):
        for f in self.files:
            for r in f["rows"]:
                yield f, r

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        after = {}
        n, g = 0, 0.0
        low = self.db.settings["low"]
        for i, (f, r) in enumerate(self.all_rows()):
            pr = r["perfume"]
            tag = "off"
            aft = ""
            if r["include"] and pr:
                cur = after.get(r["code"], pr["edged"] or 0)
                cur -= r["grams"]
                after[r["code"]] = cur
                aft = fmt_g(cur)
                tag = "neg" if cur < 0 else ("low" if cur < low else "")
                n += 1
                g += r["grams"]
            name = ("%s %s" % (pr["brand"] or "", pr["name"] or "")).strip() if pr else r["name"]
            vol = ("بادی %s" % r["volume"]) if r["body"] or r["volume"] in (80, 150) else (
                "%s میل" % r["volume"] if r["volume"] else "")
            self.tv.insert("", "end", iid=str(i), tags=(tag,), values=(
                r["status"] + ((" — " if r["status"] else "") + "برگشت (اضافه می‌شود)" if r["sign"] < 0 else ""),
                aft, fmt_g(r.get("grams")) if r["include"] else "", r["qty"], vol, name, r["code"],
                "✓" if r["include"] else "—"))
        self.sum_lbl.configure(text="%d ردیف حساب می‌شود   ·   مجموع کسر از ادج‌شده: %s گرم" % (n, fmt_g(g)))

    def toggle(self, e):
        iid = self.tv.identify_row(e.y)
        if not iid:
            return
        f, r = list(self.all_rows())[int(iid)]
        if not r["perfume"] or not r["volume"]:
            return
        r["include"] = not r["include"]
        if r["include"] and "grams" not in r:
            r["grams"] = self.db.usage(r["perfume"], r["volume"], r["body"]) * r["qty"] * (r["sign"] or 1)
        self.fill()

    def apply(self):
        rows = [(f, r) for f, r in self.all_rows() if r["include"]]
        if not rows:
            return messagebox.showinfo(self.title(), "ردیفی برای ثبت نیست.", parent=self)
        if any(f["dup"] for f in self.files) and not messagebox.askyesno(
                self.title(), "بعضی از این فایل‌ها قبلاً ثبت شده‌اند. دوباره کم شود؟", parent=self):
            return
        with self.db.tx("ثبت فروش: %s — %d ردیف، %s گرم" % (
                "، ".join(os.path.basename(f["path"]) for f in self.files), len(rows),
                fmt_g(sum(r["grams"] for _, r in rows)))) as con:
            for f in self.files:
                fr = [r for r in f["rows"] if r["include"]]
                if not fr:
                    continue
                b = self.app.new_batch(con, f["kind"], len(fr), os.path.basename(f["path"]), f["hash"])
                for r in fr:
                    kind = "return" if r["sign"] < 0 else f["kind"]
                    vol = ("Body %s" % r["volume"]) if r["body"] or r["volume"] in (80, 150) else "%sml" % r["volume"]
                    self.app.move(con, b, kind, r["code"], edged=-r["grams"], qty=r["qty"], volume=vol,
                                  ref=r.get("ref", ""), note="%s ردیف %s" % (os.path.basename(f["path"]), r["line"]))
        self.destroy()
        self.app.refresh()
        neg = [r for r in self.app.rows if (r["edged"] or 0) < 0]
        messagebox.showinfo(APP_TITLE, "فروش ثبت شد و از موجودی کم شد (%d ردیف).%s\n"
                                       "اگر اشتباه بود، از «تاریخچه» لغوش کنید." % (
                                           len(rows), ("\n⚠ موجودی ادج‌شده‌ی %d عطر منفی است." % len(neg)) if neg else ""))


# --------------------------------------------------------------------------- stock Excel import
class StockImportWindow(tk.Toplevel):
    def __init__(self, app, path):
        super().__init__(app)
        self.app = app
        self.db = app.db
        self.path = path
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
        tv = ttk.Treeview(card, columns=cols, show="headings", height=18)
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
        self.geometry("1100x680+%d+%d" % (app.winfo_rootx() + 50, app.winfo_rooty() + 20))
        self.grab_set()

    def parse(self, path):
        rows = read_table(path)
        hi, h = find_header(rows, ["کد"])
        if hi is None:
            raise ValueError("ستون «کد عطر» پیدا نشد.")
        c = lambda *n: col(h, *n)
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
            code = clean_code(get("code"))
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
            it["price"] = pr if pr and pr != last_price.get(code) else None
            it["brand"], it["sup"], it["tags"], it["notes"] = txt("brand"), txt("sup"), txt("tags"), txt("notes")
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
            if it["new"]:
                it["other"].insert(0, "عطر جدید")
            if it["new"] or it["d_oil"] or it["d_edged"] or it["price"] is not None or it["other"] or \
                    (it["name"] and p and it["name"] != (p["name"] or "")) or (it["brand"] and p and it["brand"] != (p["brand"] or "")):
                items.append(it)
        return items, warn

    def apply(self):
        if not self.items:
            self.destroy()
            return messagebox.showinfo(APP_TITLE, "تغییری در فایل نسبت به برنامه نبود.")
        with self.db.tx("ورود اکسل موجودی: %s — %d ردیف" % (os.path.basename(self.path), len(self.items))) as con:
            b = self.app.new_batch(con, "import", len(self.items), os.path.basename(self.path), file_hash(self.path))
            for it in self.items:
                code = it["code"]
                if it["new"]:
                    con.execute("INSERT INTO perfumes(code, name, brand) VALUES(?,?,?)", (code, it["name"], it["brand"] or ""))
                else:
                    if it["name"]:
                        con.execute("UPDATE perfumes SET name=? WHERE code=?", (it["name"], code))
                    if it["brand"]:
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
                if it["price"] is not None:
                    if sid is None:
                        r = con.execute("SELECT supplier_id FROM perfumes WHERE code=?", (code,)).fetchone()
                        sid = r[0] if r else None
                    con.execute("INSERT INTO prices(id, code, supplier_id, price, date, note) VALUES(?,?,?,?,?,?)",
                                (new_id(), code, sid, it["price"], now_iso(), "batch:" + b))
        self.destroy()
        self.app.refresh()
        messagebox.showinfo(APP_TITLE, "%d ردیف ثبت شد. (قابل لغو از «تاریخچه»)" % len(self.items))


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
    app = App()
    app.mainloop()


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
    ok = n > 900 and len(rows) == n and db2.one("SELECT COUNT(*) c FROM perfumes")["c"] == n and chips_ok
    print("selftest", "OK" if ok else "FAIL", n, len(rows))
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        selftest()
    main()
