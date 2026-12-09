# -*- coding: utf-8 -*-
"""
چاپ لیبل عطر حال  —  Haal Perfume Label Printer
Prints pre-made PDF labels to the right printer with the right scaling,
using SumatraPDF's command-line printing.  Everything is configurable.
"""
import os
import sys
import re
import json
import csv
import copy
import time
import queue
import shutil
import datetime
import threading
import subprocess
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, filedialog, messagebox

APP_NAME = "HaalLabelPrinter"
APP_TITLE = "چاپ لیبل عطر حال"
VERSION = "1.1"
IS_WIN = sys.platform.startswith("win")
NO_WINDOW = 0x08000000 if IS_WIN else 0  # CREATE_NO_WINDOW


# --------------------------------------------------------------------------- paths
def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def config_dir():
    if IS_WIN:
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
    else:
        base = os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(base, APP_NAME)
    os.makedirs(d, exist_ok=True)
    return d


CONFIG_PATH = os.path.join(config_dir(), "config.json")
LOG_PATH = os.path.join(config_dir(), "print_log.csv")

# --------------------------------------------------------------------------- defaults
SCALES = [
    ("noscale", "Default (اندازه واقعی)"),
    ("fit", "Fit to printable area"),
    ("shrink", "Shrink (فقط اگر بزرگ‌تر بود)"),
]
ORIENTS = [
    ("", "خودکار"),
    ("portrait", "عمودی (Portrait)"),
    ("landscape", "افقی (Landscape)"),
]
ROTATIONS = [
    (0, "بدون چرخش"),
    (90, "۹۰ درجه به راست (ساعتگرد)"),
    (270, "۹۰ درجه به چپ (پادساعتگرد)"),
    (180, "۱۸۰ درجه (وارونه)"),
]


def _t(id_, name, folder, scale, seal, shortcut):
    return {"id": id_, "name": name, "folder": folder, "printer": "",
            "scale": scale, "orientation": "", "extra": "",
            "shortcut": shortcut, "needs_seal": seal}


DEFAULT_TYPES = [
    _t("10", "عطر ۱۰ میل", "10", "fit", True, "10"),
    _t("30", "عطر ۳۰ میل", "30", "noscale", True, "30"),
    _t("50", "عطر ۵۰ میل", "50", "fit", True, "50"),
    _t("100", "عطر ۱۰۰ میل", "100", "fit", True, "100"),
    _t("B80", "بادی کلون ۸۰ میل", "B80", "fit", False, "80"),
    _t("B150", "بادی کلون ۱۵۰ میل", "B150", "fit", False, "150"),
    _t("T", "تستر", "T", "noscale", False, ""),
    _t("SEAL", "لیبل شفاف پلمپ", "SEAL", "fit", False, ""),
]

DEFAULT_CONFIG = {
    "labels_root": "",
    "sumatra_path": "",
    "dry_run": False,
    "clear_after_print": True,
    "confirm_before_print": False,
    "tester_type": "T",
    "seal_type": "SEAL",
    "label_types": DEFAULT_TYPES,
    "perfume_names": {},
    "file_choices": {},
    "persian_font": "",          # Morabba (مربع) font file for Persian names on custom labels
    "custom_dir": "",            # where custom-name labels are saved
    "custom_seal_kind": "SEAL2", # SEAL2 = landscape seal, SEAL = 10/30/50 strip, SEALC = classic
    "perfume_info": {},          # notes/family the user edited for custom labels: code -> dict
    "stock_inbox": "",           # sales folder of the stock app (HaalStock); "" = find it automatically
    "send_to_stock": True,       # after a group print, put the order PDF there so stock is deducted
}
TYPE_FIELDS = {"id": "", "name": "", "folder": "", "printer": "", "scale": "fit",
               "orientation": "", "rotation": 0, "extra": "", "shortcut": "", "needs_seal": False}


def normalize_config(cfg):
    out = copy.deepcopy(DEFAULT_CONFIG)
    if isinstance(cfg, dict):
        for k in out:
            if k in cfg:
                out[k] = cfg[k]
    types = []
    for t in out.get("label_types") or []:
        if not isinstance(t, dict):
            continue
        nt = dict(TYPE_FIELDS)
        nt.update({k: t[k] for k in TYPE_FIELDS if k in t})
        if nt["id"] and nt["name"]:
            types.append(nt)
    out["label_types"] = types
    for k in ("perfume_names", "file_choices", "perfume_info"):
        if not isinstance(out.get(k), dict):
            out[k] = {}
    return out


def load_config():
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            cfg = normalize_config(json.load(f))
    except Exception:
        cfg = normalize_config(None)
    if not cfg["labels_root"]:
        guess = os.path.join(app_dir(), "Labels")
        if os.path.isdir(guess):
            cfg["labels_root"] = guess
    return cfg


def save_config(cfg):
    tmp = CONFIG_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    os.replace(tmp, CONFIG_PATH)


# --------------------------------------------------------------------------- codes & files
_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")


def normalize_code(s):
    """Persian/Arabic digits -> Latin, strip spaces, upper-case."""
    return re.sub(r"\s+", "", (s or "").translate(_DIGITS)).upper()


def stem_key(stem):
    """File-name stem for matching: Latin digits, upper-case, single spaces (spaces are kept
    so that '133 2.pdf' is never mistaken for code 1332)."""
    return re.sub(r"\s+", " ", (stem or "").translate(_DIGITS).replace("\u200c", " ")).strip().upper()


def leading_code(stem):
    code, _ = parse_label_name(stem)
    if code:
        return code
    m = re.match(r"[A-Z0-9]+", normalize_code(stem))
    return m.group(0) if m else ""


def code_prefix_match(stem, code):
    """True if a normalized file stem starts with this code as a whole code
    ("245 - Name", "245Name" for numeric codes) but not "2450"."""
    if not stem.startswith(code) or len(stem) == len(code):
        return False
    nxt = stem[len(code)]
    if code.isdigit():
        return not nxt.isdigit()
    return not nxt.isalnum()


def parse_label_name(stem):
    """Split a label file name into (code, perfume name). Handles '245 Name', '245-Name',
    '245 - 245 Name', '91chance'. Returns (None, cleaned) when the name has no code."""
    s = stem.translate(_DIGITS).replace("\u200c", " ")
    s = re.sub(r"\s+", " ", s).strip()
    m = re.match(r"^[\s\-_.]*(\d+)(?:[\s\-_.]+\1(?!\d))?[\s\-_.]*(.*)$", s)
    if not m:
        return None, s
    name = re.sub(r"\s+", " ", m.group(2)).strip(" -_.")
    name = re.sub(r"^[\u064B-\u065F\u0670]+", "", name).strip()
    return m.group(1), name


def _strip_version(name):
    """'Imagination 2' / 'MEGAMARE - 2' / 'Aventus (2)' -> base name (single-digit copy markers only)."""
    return re.sub(r"(?:^|[\s\-_]+)\(?[1-9]\)?$", "", name).strip(" -_.")


def _similar_names(names):
    import difflib
    keys = [re.sub(r"[^a-z0-9\u0600-\u06ff]", "", _strip_version(n).lower()) for n in names]
    keys = [k for k in keys if k]
    for a in keys:
        for b in keys:
            if a in b or b in a:
                continue
            if difflib.SequenceMatcher(None, a, b).ratio() < 0.6:
                return False
    return True


def standard_label_name(code, name):
    return ("%s - %s.pdf" % (code, name)) if name else ("%s.pdf" % code)


def code_sort_key(code):
    return (0, int(code), "") if code.isdigit() else (1, 0, code)


def cell_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def read_table(path, sheet=None, limit=50000):
    """Read a spreadsheet. Returns (sheet_names, current_sheet, rows as lists of str)."""
    ext = os.path.splitext(path)[1].lower()
    rows = []
    if ext in (".xlsx", ".xlsm", ".xltx"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        names = wb.sheetnames
        sheet = sheet if sheet in names else names[0]
        for r in wb[sheet].iter_rows(values_only=True):
            rows.append([cell_str(v) for v in r])
            if len(rows) >= limit:
                break
        wb.close()
    elif ext == ".xls":
        import xlrd
        wb = xlrd.open_workbook(path)
        names = wb.sheet_names()
        sheet = sheet if sheet in names else names[0]
        ws = wb.sheet_by_name(sheet)
        for i in range(min(ws.nrows, limit)):
            rows.append([cell_str(v) for v in ws.row_values(i)])
    else:
        data = open(path, "rb").read()
        for enc in ("utf-8-sig", "cp1256", "latin-1"):
            try:
                text = data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        try:
            dialect = csv.Sniffer().sniff(text[:4000], delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = [[c.strip() for c in r] for r in csv.reader(text.splitlines(), dialect)][:limit]
        names, sheet = ["CSV"], "CSV"
    while rows and not any(rows[-1]):
        rows.pop()
    return names, sheet, rows


def guess_columns(rows):
    """Guess (has_header, code_col, name_col)."""
    width = max((len(r) for r in rows[:200]), default=0)
    if not width:
        return True, 0, 0
    head = [normalize_code(c).lower() if i < len(rows[0]) else "" for i, c in
            enumerate(rows[0] + [""] * width)][:width] if rows else []
    raw_head = (rows[0] + [""] * width)[:width] if rows else []
    code_col = next((i for i, h in enumerate(raw_head) if "کد" in h or "code" in h.lower()), None)
    name_col = next((i for i, h in enumerate(raw_head) if i != code_col and
                     ("نام" in h or "اسم" in h or "name" in h.lower() or "عطر" in h)), None)
    has_header = code_col is not None or name_col is not None
    data = rows[1:201] if has_header else rows[:200]

    def score(i, digits):
        vals = [r[i] for r in data if i < len(r) and r[i]]
        if not vals:
            return 0
        hits = sum(1 for v in vals if bool(re.fullmatch(r"[0-9]+", normalize_code(v))) == digits)
        return hits / len(vals)
    if code_col is None:
        code_col = max(range(width), key=lambda i: score(i, True))
    if name_col is None:
        others = [i for i in range(width) if i != code_col]
        name_col = max(others, key=lambda i: score(i, False)) if others else code_col
    if not has_header and rows:
        # first row looks like a header if its code cell isn't a code
        has_header = not re.fullmatch(r"[A-Z0-9]+", normalize_code(rows[0][code_col] if code_col < len(rows[0]) else ""))
    return has_header, code_col, name_col


def is_abs_folder(folder):
    return bool(folder) and (os.path.isabs(folder) or bool(re.match(r"^[A-Za-z]:[\\/]", folder))
                             or folder.startswith("\\\\"))


def type_folder(cfg, t):
    """A label type's folder: either any full path, or a sub-folder of the main labels folder."""
    folder = (t.get("folder") or "").strip()
    if not folder:
        return ""
    if is_abs_folder(folder):
        return folder
    root = cfg.get("labels_root") or ""
    return os.path.join(root, folder) if root else ""


_SCAN_CACHE = {}


def scan_folder(path, max_age=20.0):
    """Return list of (normalized_stem, full_path) for PDFs, or None if folder missing.
    Cached: a folder is read again only when it changed (or after max_age seconds)."""
    if not path:
        return None
    try:
        mtime = os.stat(path).st_mtime
    except OSError:
        _SCAN_CACHE.pop(path, None)
        return None
    hit = _SCAN_CACHE.get(path)
    now = time.time()
    if hit and hit[0] == mtime and now - hit[1] < max_age:
        return hit[2]
    items = []
    try:
        with os.scandir(path) as it:
            for e in it:
                stem, ext = os.path.splitext(e.name)
                if ext.lower() == ".pdf" and e.is_file():
                    items.append((stem_key(stem), e.path))
    except OSError:
        return None
    _SCAN_CACHE[path] = (mtime, now, items)
    return items


def build_index(cfg):
    return {t["id"]: scan_folder(type_folder(cfg, t)) for t in cfg["label_types"]}


def find_candidates(items, code):
    """All files in a folder that belong to this code (245.pdf, 245 - Name.pdf, …).
    Returns None if the folder is missing."""
    if items is None:
        return None
    return [p for s, p in items if s == code or code_prefix_match(s, code)]


def find_in_items(items, code):
    """Single-file lookup used by tools; returns (path, error)."""
    c = find_candidates(items, code)
    if c is None:
        return None, "پوشه پیدا نشد"
    if not c:
        return None, "فایل نیست"
    return c[0], None if len(c) == 1 else "چند فایل"


# --------------------------------------------------------------------------- plan
class Job:
    def __init__(self, t, code, copies, path, origin):
        self.type_id = t["id"]
        self.type_name = t["name"]
        self.code = code
        self.copies = copies
        self.path = path
        self.printer = t["printer"]
        self.scale = t["scale"]
        self.orientation = t["orientation"]
        try:
            self.rotation = int(t.get("rotation") or 0) % 360
        except (TypeError, ValueError):
            self.rotation = 0
        self.extra = t["extra"]
        self.origin = origin
        self.status = ""

    def settings_string(self):
        parts = [self.scale or "noscale"]
        if self.orientation:
            parts.append(self.orientation)
        if self.copies > 1:
            parts.append("%dx" % self.copies)
        for p in re.split(r"[,،]", self.extra or ""):
            p = p.strip()
            if p:
                parts.append(p)
        return ",".join(parts)


def choice_key(type_id, code):
    return "%s|%s" % (type_id, code)


def build_plan(cfg, rows, testers, index=None, choices=None):
    """rows: list of (code_raw, type_id, qty_raw); testers: list of raw codes.
    choices: {type_id|code: file name} picked by the user when several files match.
    Returns (jobs, errors, row_states, tester_states, ambiguous, missing).
    A label whose file is missing does not block the others: it is listed in `missing`."""
    if index is None:
        index = build_index(cfg)
    choices = choices or {}
    types = {t["id"]: t for t in cfg["label_types"]}
    seal = types.get(cfg.get("seal_type"))
    tester = types.get(cfg.get("tester_type"))
    jobs, errors, row_states, tester_states, ambiguous, missing = [], [], [], [], [], []

    def need_printer(t):
        if not t["printer"] and not cfg.get("dry_run"):
            msg = "برای «%s» پرینتر تعیین نشده (تنظیمات)" % t["name"]
            if msg not in errors:
                errors.append(msg)

    def lookup(t, code, where):
        items = index.get(t["id"])
        chosen = choices.get(choice_key(t["id"], code))
        if chosen and items:                  # a file picked by hand (may have any name)
            for _, p in items:
                if os.path.basename(p) == chosen:
                    return p, None
        cands = find_candidates(items, code)
        if cands is None:
            return None, "پوشه پیدا نشد"
        if not cands:
            return None, "فایل نیست"
        if len(cands) == 1:
            return cands[0], None
        if not any(a["type_id"] == t["id"] and a["code"] == code for a in ambiguous):
            ambiguous.append(dict(type_id=t["id"], type_name=t["name"], code=code,
                                  candidates=sorted(cands), where=where))
        return None, "AMB"

    for i, (code_raw, type_id, qty_raw) in enumerate(rows, 1):
        code = normalize_code(code_raw)
        if not code and not type_id:
            row_states.append(("", ""))
            continue
        if not code:                      # only a size chosen so far: nothing to print yet
            row_states.append(("", ""))
            continue
        if not type_id or type_id not in types:
            row_states.append(("err", "نوع؟"))
            errors.append("ردیف %d (کد %s): نوع لیبل انتخاب نشده" % (i, code))
            continue
        try:
            qty = int(normalize_code(str(qty_raw)) or "1")
            if qty < 1:
                raise ValueError
        except ValueError:
            row_states.append(("err", "تعداد؟"))
            errors.append("ردیف %d (کد %s): تعداد نامعتبر" % (i, code))
            continue
        t = types[type_id]
        path, err = lookup(t, code, ("row", i))
        amb = err == "AMB"
        main_missing = bool(err) and not amb
        if main_missing:
            missing.append(dict(type_id=t["id"], type_name=t["name"], code=code, reason=err,
                                where="ردیف %d" % i, at=("row", i)))
        spath, seal_missing = None, False
        if t.get("needs_seal"):
            if not seal:
                row_states.append(("err", "پلمپ؟"))
                errors.append("نوع لیبل پلمپ در تنظیمات تعیین نشده")
                continue
            spath, serr = lookup(seal, code, ("row", i))
            if serr == "AMB":
                amb = True
            elif serr:
                seal_missing = True
                missing.append(dict(type_id=seal["id"], type_name=seal["name"], code=code, reason=serr,
                                    where="ردیف %d" % i, at=("row", i)))
        if amb:
            row_states.append(("amb", "چند فایل — انتخاب"))
            continue
        row_jobs = []
        if path:
            need_printer(t)
            row_jobs.append(Job(t, code, qty, path, "ردیف %d" % i))
        if spath:
            need_printer(seal)
            row_jobs.append(Job(seal, code, qty, spath, "ردیف %d" % i))
        jobs.extend(row_jobs)
        if main_missing and (seal_missing or not t.get("needs_seal")):
            row_states.append(("err", "فایل نیست — جستجو"))
        elif main_missing:
            row_states.append(("warn", "لیبل نیست — جستجو"))
        elif seal_missing:
            row_states.append(("warn", "پلمپ پیدا نشد — جستجو"))
        else:
            row_states.append(("ok", "✓ + پلمپ" if len(row_jobs) > 1 else "✓"))

    for k, raw in enumerate(testers):
        code = normalize_code(raw)
        if not tester:
            tester_states.append("err")
            errors.append("نوع لیبل تستر در تنظیمات تعیین نشده")
            continue
        path, err = lookup(tester, code, ("tester", k))
        if err == "AMB":
            tester_states.append("amb")
            continue
        if err:
            tester_states.append("err")
            missing.append(dict(type_id=tester["id"], type_name=tester["name"], code=code, reason=err,
                                where="تستر", at=("tester", k)))
            continue
        need_printer(tester)
        tester_states.append("ok")
        jobs.append(Job(tester, code, 1, path, "تستر"))
    return jobs, errors, row_states, tester_states, ambiguous, missing


# --------------------------------------------------------------------------- smart search
_FA_MAP = {"ا": "a", "آ": "a", "أ": "a", "إ": "a", "ب": "b", "پ": "p", "ت": "t", "ث": "s", "ج": "j",
           "چ": "ch", "ح": "h", "خ": "kh", "د": "d", "ذ": "z", "ر": "r", "ز": "z", "ژ": "zh", "س": "s",
           "ش": "sh", "ص": "s", "ض": "z", "ط": "t", "ظ": "z", "ع": "", "غ": "gh", "ف": "f", "ق": "gh",
           "ک": "k", "ك": "k", "گ": "g", "ل": "l", "م": "m", "ن": "n", "ه": "h", "ة": "h", "ی": "y",
           "ي": "y", "ئ": "y", "ء": "", "ؤ": "v"}


def _fa_to_latin(s):
    out = []
    for i, ch in enumerate(s):
        if ch == "و":   # 'v' at a word start or next to alef, otherwise a vowel (o/u)
            prev = s[i - 1] if i else " "
            nxt = s[i + 1] if i + 1 < len(s) else " "
            out.append("v" if prev in " ا" or nxt == "ا" or not prev.strip() else "u")
        else:
            out.append(_FA_MAP.get(ch, ch))
    return "".join(out)


def norm_search(s):
    import unicodedata
    s = (s or "").translate(_DIGITS).lower()
    s = s.replace("ي", "ی").replace("ك", "ک").replace("ة", "ه").replace("أ", "ا").replace("إ", "ا")
    s = "".join(ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch))
    return re.sub(r"[^0-9a-z؀-ۿ]", "", s)


def skeleton(s):
    """Sound-alike key: Persian is transliterated, vowels dropped, similar consonants merged
    ('sauvage' and 'ساواژ' -> 'svj', 'baccarat rouge' and 'بکارات رژ' -> 'bkrtrj')."""
    import unicodedata
    s = _fa_to_latin((s or "").lower())
    s = "".join(ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch))
    s = re.sub(r"[^a-z]", "", s)
    for a, b in (("ph", "f"), ("th", "t"), ("sh", "s"), ("ch", "s"), ("zh", "j"), ("kh", "k"),
                 ("gh", "k"), ("ck", "k"), ("qu", "k"), ("x", "ks")):
        s = s.replace(a, b)
    s = s.translate(str.maketrans("cqgwz", "kkjvs"))
    s = re.sub(r"(?<=.)[aeiouyh]", "", s)          # keep a first vowel, drop the others
    s = re.sub(r"^[aeiouyh]", "", s) if len(s) > 2 else s
    return re.sub(r"(.)\1+", r"\1", s)


def is_search_text(s):
    return bool(re.search(r"[A-Za-zء-يپ-ۓ]", (s or "").translate(_DIGITS)))


def short_type_name(name):
    for a, b in (("بادی کلون", "بادی"), ("لیبل شفاف ", ""), ("لیبل ", ""), ("عطر ", ""), (" میل", "")):
        name = name.replace(a, b)
    return name.strip()


class NameEntry:
    __slots__ = ("code", "name", "key", "words", "skel", "wskel", "avail", "nfiles")

    def __init__(self, code, name, avail, nfiles):
        self.code, self.name, self.avail, self.nfiles = code, name, avail, nfiles
        self.key = norm_search(name)
        self.words = [w for w in (norm_search(x) for x in re.split(r"[\s\-_/&.,]+", name)) if w]
        self.skel = skeleton(name)
        self.wskel = [skeleton(w) for w in re.split(r"[\s\-_/&.,]+", name) if w]


class FileEntry(NameEntry):
    """One label file of one label type (used when the label type is chosen first)."""
    __slots__ = ("path",)

    def __init__(self, code, search_text, display, path):
        NameEntry.__init__(self, code, search_text, [os.path.basename(path)], 1)
        self.name = display
        self.path = path


def build_type_lists(cfg, index, names_by_code):
    """{type_id: [FileEntry]} — every coded file in each label type's folder."""
    out = {}
    for t in cfg["label_types"]:
        lst = []
        for _, path in index.get(t["id"]) or []:
            code, name = parse_label_name(os.path.basename(path)[:-4])
            if not code:
                continue
            clean = re.sub(r"(?i)\b(polomp|plomp|polmp|tester|smal+|small)\b|پلمپ|تستر", " ", name or "")
            clean = re.sub(r"\s+", " ", clean).strip(" -_.")
            imported = names_by_code.get(code, "")
            text = (clean + " " + imported).strip() if imported and norm_search(imported) not in norm_search(clean) else clean
            lst.append(FileEntry(code, text or imported, imported or clean, path))
        out[t["id"]] = lst
    return out


def build_name_list(cfg, index):
    """One entry per perfume code, from the imported names and the label file names,
    with the label types that have a file for it."""
    seen, avail, nfiles = {}, {}, {}
    for t in cfg["label_types"]:
        short = short_type_name(t["name"])
        for _, path in index.get(t["id"]) or []:
            code, name = parse_label_name(os.path.basename(path)[:-4])
            if not code:
                continue
            a = avail.setdefault(code, [])
            if short not in a:
                a.append(short)
            nfiles[code] = nfiles.get(code, 0) + 1
            if name and not name.isdigit():
                name = re.sub(r"(?i)\b(polomp|plomp|polmp|tester|smal+|small)\b|پلمپ|تستر", " ", name)
                name = re.sub(r"\s+", " ", _strip_version(name.strip(" -_.")) or name).strip(" -_.")
                if len(name) > len(seen.get(code, "")):
                    seen[code] = name
    for code, name in (cfg.get("perfume_names") or {}).items():
        if name:
            seen[normalize_code(code)] = name
    codes = set(seen) | set(avail)
    return [NameEntry(c, seen.get(c, ""), avail.get(c, []), nfiles.get(c, 0)) for c in codes]


def search_names(entries, query, limit=25, with_scores=False):
    """Ranked results for a code or a (possibly misspelled, possibly Persian) name.
    Returns list of NameEntry."""
    import difflib
    qraw = (query or "").strip()
    if not qraw:
        return []
    qdigits = normalize_code(qraw)
    if re.fullmatch(r"[0-9]+", qdigits):                      # code search
        out = [(0 if e.code == qdigits else 1, len(e.code), code_sort_key(e.code), e)
               for e in entries if e.code.startswith(qdigits)]
        out.sort(key=lambda x: x[:3])
        if with_scores:
            return [(float(x[0]), x[3]) for x in out[:limit]]
        return [x[3] for x in out[:limit]]
    q = norm_search(qraw)
    if len(q) < 2:
        return []
    qwords = [w for w in (norm_search(x) for x in qraw.split()) if w]
    qskel = skeleton(qraw)
    qwskel = [skeleton(x) for x in qraw.split() if skeleton(x)]
    sm = difflib.SequenceMatcher(autojunk=False)
    sm.set_seq2(q)
    sk = difflib.SequenceMatcher(autojunk=False)
    sk.set_seq2(qskel)
    scored = []
    for e in entries:
        if not e.key:
            continue
        if e.key == q:
            sc = 0.0
        elif e.key.startswith(q):
            sc = 1.0
        elif any(w.startswith(q) for w in e.words):
            sc = 2.0
        elif q in e.key:
            sc = 3.0
        elif len(qwords) > 1 and all(any(w.startswith(qw) for w in e.words) for qw in qwords):
            sc = 3.5
        elif len(qskel) >= 3 and (e.skel.startswith(qskel) or any(w.startswith(qskel) for w in e.wskel)):
            sc = 4.0
        elif len(qwskel) > 1 and all(any(w.startswith(x) for w in e.wskel) for x in qwskel):
            sc = 4.5
        else:
            if len(q) < 3:
                continue
            best = 0.0
            for cand in [e.key[:len(q) + 2]] + e.words:            # typo-tolerant
                sm.set_seq1(cand)
                if sm.real_quick_ratio() >= 0.7 and sm.quick_ratio() >= 0.7:
                    best = max(best, sm.ratio())
            if qskel and len(qskel) >= 3:                           # sound-alike (Persian/Latin)
                for cand in [e.skel[:len(qskel) + 1]] + e.wskel:
                    sk.set_seq1(cand)
                    if sk.real_quick_ratio() >= 0.75 and sk.quick_ratio() >= 0.75:
                        best = max(best, sk.ratio() - 0.03)
            if best < 0.74:
                continue
            sc = 5.0 + (1.0 - best) * 4
        scored.append((sc, -len(e.avail), len(e.name), code_sort_key(e.code), e))
    scored.sort(key=lambda x: x[:4])
    if scored and scored[0][0] < 5:          # good matches exist: drop weak fuzzy noise
        scored = [x for x in scored if x[0] <= 5.6]
    if with_scores:
        return [(x[0], x[4]) for x in scored[:limit]]
    return [x[4] for x in scored[:limit]]


# --------------------------------------------------------------------------- printing
def find_sumatra(cfg):
    p = cfg.get("sumatra_path") or ""
    if p and os.path.isfile(p):
        return p
    cands = []
    ad = app_dir()
    try:
        for n in sorted(os.listdir(ad)):
            if n.lower().startswith("sumatrapdf") and n.lower().endswith(".exe"):
                cands.append(os.path.join(ad, n))
    except OSError:
        pass
    for base in (os.environ.get("LOCALAPPDATA"), os.environ.get("ProgramFiles"),
                 os.environ.get("ProgramFiles(x86)")):
        if base:
            cands.append(os.path.join(base, "SumatraPDF", "SumatraPDF.exe"))
    for c in cands:
        if os.path.isfile(c):
            return c
    return None


def list_printers():
    names = []
    try:
        if IS_WIN:
            ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8;"
                  "Get-Printer | Select-Object -ExpandProperty Name")
            r = subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                               capture_output=True, timeout=20, creationflags=NO_WINDOW)
            names = [l.strip() for l in r.stdout.decode("utf-8", "ignore").splitlines() if l.strip()]
            if not names:
                r = subprocess.run(["wmic", "printer", "get", "name"], capture_output=True,
                                   timeout=20, creationflags=NO_WINDOW)
                lines = r.stdout.decode("utf-8", "ignore").splitlines()[1:]
                names = [l.strip() for l in lines if l.strip()]
        else:
            r = subprocess.run(["lpstat", "-a"], capture_output=True, timeout=10)
            names = [l.split()[0] for l in r.stdout.decode().splitlines() if l.strip()]
    except Exception:
        pass
    return names


_ROT_DIR = os.path.join(os.environ.get("TEMP") or os.environ.get("TMPDIR") or "/tmp", APP_NAME + "_rotated")


def rotated_copy(path, angle):
    """A copy of the PDF with every page turned by `angle` degrees clockwise (cached)."""
    from pypdf import PdfReader, PdfWriter
    import hashlib
    st = os.stat(path)
    key = hashlib.md5(("%s|%s|%s|%d" % (path, st.st_mtime, st.st_size, angle)).encode("utf-8")).hexdigest()
    os.makedirs(_ROT_DIR, exist_ok=True)
    out = os.path.join(_ROT_DIR, "%s_%d.pdf" % (key, angle))
    if not os.path.exists(out):
        reader = PdfReader(path)
        writer = PdfWriter()
        for page in reader.pages:
            page.rotate(angle)
            writer.add_page(page)
        tmp = out + ".tmp"
        with open(tmp, "wb") as f:
            writer.write(f)
        os.replace(tmp, out)
    return out


def print_job(sumatra, job, dry_run):
    path = job.path
    if getattr(job, "rotation", 0):
        try:
            path = rotated_copy(job.path, job.rotation)
        except Exception as e:
            return False, "چرخاندن فایل ممکن نشد: %s" % e
    cmd = [sumatra or "SumatraPDF.exe", "-print-to", job.printer or "(dry-run)",
           "-print-settings", job.settings_string(), "-silent", path]
    if dry_run:
        time.sleep(0.25)
        return True, "حالت تست: " + " ".join('"%s"' % c if " " in c else c for c in cmd)
    try:
        r = subprocess.run(cmd, capture_output=True, timeout=180, creationflags=NO_WINDOW)
    except subprocess.TimeoutExpired:
        return False, "زمان چاپ تمام شد (پرینتر پاسخ نداد)"
    except OSError as e:
        return False, "اجرای SumatraPDF ممکن نشد: %s" % e
    if r.returncode != 0:
        msg = (r.stderr or r.stdout or b"").decode("utf-8", "ignore").strip()
        return False, "خطای چاپ (کد %s) %s" % (r.returncode, msg)
    return True, ""


RECENT_PATH = os.path.join(config_dir(), "recent_orders.json")
RECENT_MAX = 5


def load_recent():
    try:
        with open(RECENT_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else []
    except Exception:
        return []


def save_recent_order(order):
    lst = [order] + load_recent()
    try:
        with open(RECENT_PATH, "w", encoding="utf-8") as f:
            json.dump(lst[:RECENT_MAX], f, ensure_ascii=False, indent=1)
    except OSError:
        pass


def write_log(job, ok, msg):
    new = not os.path.exists(LOG_PATH)
    try:
        with open(LOG_PATH, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            if new:
                w.writerow(["time", "label_type", "code", "copies", "printer", "file", "ok", "message"])
            w.writerow([datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), job.type_name,
                        job.code, job.copies, job.printer, job.path, "1" if ok else "0", msg])
    except OSError:
        pass


def open_path(path):
    try:
        if IS_WIN:
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror(APP_TITLE, "باز کردن ممکن نشد:\n%s" % e)


# =========================================================================== GUI
# Haal Perfumes palette (from haalperfumes.com) — copper #B87333 is the brand accent
P = {
    "copper": "#B87333", "copper_dark": "#9A5E27", "copper_hover": "#A7672D", "copper_soft": "#D9B08A",
    "brown": "#54371C", "brown2": "#66513D", "text": "#3E3E3E", "muted": "#8C8178",
    "beige": "#E3D8CC", "cream": "#F7EADB", "cream2": "#FBF6F0", "app": "#F6F1EB", "white": "#FFFFFF",
    "ok": "#2E7D46", "ok_bg": "#E8F4EA", "err": "#B3261E", "err_bg": "#FBE9E6",
    "amb": "#8A5A00", "amb_bg": "#FFF1D6",
}
COL_OK = P["ok"]
COL_ERR = P["err"]
COL_MUTED = P["muted"]
BG_OK = P["ok_bg"]
BG_ERR = P["err_bg"]


def resource_dir():
    return getattr(sys, "_MEIPASS", None) or app_dir()


def load_private_fonts():
    """Register the bundled Vazirmatn font for this process only (Windows)."""
    if not IS_WIN:
        return
    try:
        import ctypes
        fdir = os.path.join(resource_dir(), "fonts")
        for n in os.listdir(fdir):
            if n.lower().endswith(".ttf"):
                ctypes.windll.gdi32.AddFontResourceExW(os.path.join(fdir, n), 0x10, 0)
    except Exception:
        pass


def setup_fonts(root):
    fams = set(tkfont.families(root))
    base = next((f for f in ("Vazirmatn", "Vazir", "Tahoma", "Segoe UI", "DejaVu Sans")
                 if f in fams), "TkDefaultFont")
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont", "TkCaptionFont"):
        try:
            tkfont.nametofont(name).configure(family=base, size=10)
        except tk.TclError:
            pass
    return {"base": (base, 10), "bold": (base, 10, "bold"), "big": (base, 13, "bold"),
            "head": (base, 11, "bold"), "title": (base, 15, "bold"), "small": (base, 9),
            "num": (base, 20, "bold"), "code": (base, 11, "bold")}


def apply_theme(root, F):
    st = ttk.Style(root)
    try:
        st.theme_use("clam")
    except tk.TclError:
        pass
    W = P["white"]
    root.configure(bg=P["app"])
    st.configure(".", background=W, foreground=P["text"], font=F["base"], bordercolor=P["beige"],
                 lightcolor=W, darkcolor=P["beige"], troughcolor=P["cream2"], focuscolor=P["copper"],
                 selectbackground=P["copper"], selectforeground=W, fieldbackground=W,
                 insertcolor=P["brown"], arrowcolor=P["copper"])
    st.configure("App.TFrame", background=P["app"])
    st.configure("TFrame", background=W)
    st.configure("TLabel", background=W, foreground=P["text"])
    st.configure("App.TLabel", background=P["app"])
    st.configure("Muted.TLabel", foreground=P["muted"], font=F["small"])
    st.configure("Head.TLabel", foreground=P["brown2"], font=F["bold"])
    st.configure("CardTitle.TLabel", foreground=P["brown"], font=F["head"])
    st.configure("Name.TLabel", foreground=P["brown2"])
    st.configure("Num.TLabel", foreground=P["copper"], font=F["num"])
    # inputs
    for w in ("TEntry", "TCombobox", "TSpinbox"):
        st.configure(w, padding=(6, 4), fieldbackground=W, background=W, bordercolor=P["beige"],
                     lightcolor=P["beige"], darkcolor=P["beige"], arrowsize=14)
        st.map(w, bordercolor=[("focus", P["copper"])], lightcolor=[("focus", P["copper"])],
               darkcolor=[("focus", P["copper"])])
    st.map("TCombobox", fieldbackground=[("readonly", W)], background=[("active", P["cream2"])],
           selectbackground=[("readonly", "focus", P["cream"]), ("readonly", W)],
           selectforeground=[("readonly", P["brown"])])
    st.configure("Code.TEntry", foreground=P["brown"])
    root.option_add("*TCombobox*Listbox.background", W)
    root.option_add("*TCombobox*Listbox.foreground", P["text"])
    root.option_add("*TCombobox*Listbox.selectBackground", P["copper"])
    root.option_add("*TCombobox*Listbox.selectForeground", W)
    root.option_add("*TCombobox*Listbox.font", F["base"])
    # buttons
    st.configure("TButton", padding=(12, 6), background=W, foreground=P["brown"], bordercolor=P["beige"],
                 lightcolor=W, darkcolor=W, relief="solid", borderwidth=1, focusthickness=0)
    st.configure("Small.TButton", padding=(8, 5))
    st.map("TButton", background=[("disabled", W), ("pressed", P["cream"]), ("active", P["cream2"])],
           bordercolor=[("active", P["copper_soft"])], foreground=[("disabled", P["beige"])])
    st.configure("Accent.TButton", background=P["copper"], foreground=W, bordercolor=P["copper"],
                 lightcolor=P["copper"], darkcolor=P["copper"], font=F["bold"], padding=(16, 7))
    st.map("Accent.TButton",
           background=[("disabled", P["copper_soft"]), ("pressed", P["copper_dark"]), ("active", P["copper_hover"])],
           bordercolor=[("disabled", P["copper_soft"]), ("active", P["copper_hover"])],
           lightcolor=[("active", P["copper_hover"])], darkcolor=[("active", P["copper_hover"])],
           foreground=[("disabled", W)])
    st.configure("Big.Accent.TButton", font=F["big"], padding=(34, 11))
    # tables
    st.configure("Treeview", background=W, fieldbackground=W, foreground=P["text"], rowheight=30,
                 bordercolor=P["beige"], borderwidth=0)
    st.map("Treeview", background=[("selected", P["cream"])], foreground=[("selected", P["brown"])])
    st.configure("Treeview.Heading", background=P["cream"], foreground=P["brown"], font=F["bold"],
                 relief="flat", bordercolor=P["beige"], lightcolor=P["cream"], darkcolor=P["beige"], padding=(6, 6))
    st.map("Treeview.Heading", background=[("active", P["beige"])])
    # notebook
    st.configure("TNotebook", background=P["app"], bordercolor=P["beige"], tabmargins=(0, 6, 0, 0))
    st.configure("TNotebook.Tab", background=P["cream2"], foreground=P["brown2"], padding=(18, 8),
                 bordercolor=P["beige"], lightcolor=P["cream2"], font=F["bold"])
    st.map("TNotebook.Tab", background=[("selected", W)], foreground=[("selected", P["copper"])],
           lightcolor=[("selected", P["copper"])])
    # misc
    st.configure("Copper.Horizontal.TProgressbar", troughcolor=P["cream"], background=P["copper"],
                 bordercolor=P["cream"], lightcolor=P["copper"], darkcolor=P["copper"], thickness=8)
    for o in ("Vertical", "Horizontal"):
        st.configure("%s.TScrollbar" % o, background=P["cream"], troughcolor=W, bordercolor=W,
                     arrowcolor=P["copper"], lightcolor=P["cream"], darkcolor=P["cream"], gripcount=0)
        st.map("%s.TScrollbar" % o, background=[("active", P["beige"])])
    for w in ("TCheckbutton", "TRadiobutton"):
        st.configure(w, background=W, foreground=P["text"], indicatorbackground=W,
                     indicatorforeground=W, upperbordercolor=P["copper_soft"], lowerbordercolor=P["copper_soft"])
        st.map(w, indicatorbackground=[("selected", P["copper"]), ("active", P["cream"])],
               background=[("active", W)])
    st.configure("TSeparator", background=P["beige"])
    st.configure("TLabelframe", background=W, bordercolor=P["beige"], lightcolor=W, darkcolor=P["beige"])
    st.configure("TLabelframe.Label", background=W, foreground=P["copper"], font=F["bold"])


def logo_image(root):
    try:
        import haal_assets as A
        scale = root.winfo_fpixels("1i") / 96.0
        data = A.LOGO_2X if scale >= 1.75 else (A.LOGO_15X if scale >= 1.25 else A.LOGO_1X)
        return tk.PhotoImage(master=root, data=data)
    except Exception:
        return None


def set_window_icon(win):
    try:
        import haal_assets as A
        img = tk.PhotoImage(master=win, data=A.ICON_PNG)
        win.iconphoto(True, img)
        win._icon_ref = img
    except Exception:
        pass


def make_card(parent, title, bg=None):
    """White card with a thin beige border and a copper marker before the title (RTL)."""
    outer = tk.Frame(parent, bg=P["white"], highlightbackground=P["beige"], highlightcolor=P["beige"],
                     highlightthickness=1, bd=0)
    head = ttk.Frame(outer, padding=(16, 12, 16, 6))
    head.pack(fill="x")
    tk.Frame(head, bg=P["copper"], width=4, height=20).pack(side="right", padx=(8, 0))
    ttk.Label(head, text=title, style="CardTitle.TLabel").pack(side="right")
    body = ttk.Frame(outer, padding=(16, 2, 16, 14))
    body.pack(fill="both", expand=True)
    return outer, head, body


class ScrollFrame(ttk.Frame):
    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0, bg=P["white"])
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(
            scrollregion=self.canvas.bbox("all")))
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="ne")
        self.canvas.bind("<Configure>", self._on_canvas)
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.vsb.pack(side="left", fill="y")
        self.canvas.pack(side="right", fill="both", expand=True)
        for w in (self.canvas, self.inner):
            w.bind("<Enter>", lambda e: self._bind_wheel(True))
            w.bind("<Leave>", lambda e: self._bind_wheel(False))

    def _on_canvas(self, e):
        self.canvas.coords(self._win, e.width, 0)
        self.canvas.itemconfigure(self._win, width=e.width)

    def _bind_wheel(self, on):
        if on:
            self.canvas.bind_all("<MouseWheel>", self._wheel)
            self.canvas.bind_all("<Button-4>", lambda e: self.canvas.yview_scroll(-2, "units"))
            self.canvas.bind_all("<Button-5>", lambda e: self.canvas.yview_scroll(2, "units"))
        else:
            self.canvas.unbind_all("<MouseWheel>")
            self.canvas.unbind_all("<Button-4>")
            self.canvas.unbind_all("<Button-5>")

    def _wheel(self, e):
        self.canvas.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")

    def scroll_to_widget(self, w):
        self.update_idletasks()
        try:
            y = w.winfo_y()
            h = max(self.inner.winfo_height(), 1)
            top, bottom = self.canvas.yview()
            if not (top * h <= y <= bottom * h - w.winfo_height()):
                self.canvas.yview_moveto(max(0, (y - 40) / h))
        except tk.TclError:
            pass


class OrderRow:
    def __init__(self, app):
        self.app = app
        p = app.rows_frame.inner
        F = app.fonts
        self.code_var = tk.StringVar()
        self.type_var = tk.StringVar()
        self.qty_var = tk.StringVar(value="1")
        self.num = tk.Label(p, width=3, anchor="center", fg=P["copper_soft"], bg=P["white"], font=F["bold"])
        self.code = ttk.Entry(p, textvariable=self.code_var, width=16, justify="center",
                              style="Code.TEntry", font=F["code"])
        self.name = ttk.Label(p, width=20, anchor="e", style="Name.TLabel")
        self.type = ttk.Combobox(p, textvariable=self.type_var, state="readonly", width=17,
                                 justify="right")
        self.qty = ttk.Spinbox(p, from_=1, to=999, textvariable=self.qty_var, width=4,
                               justify="center")
        self.status = tk.Label(p, width=13, anchor="center", font=F["small"], bg=P["white"], padx=6, pady=3)
        self.status.bind("<Button-1>", lambda e: app.resolve_row(self))
        self.delete = tk.Label(p, text="✕", fg=P["beige"], bg=P["white"], font=F["bold"], cursor="hand2", padx=6)
        self.delete.bind("<Button-1>", lambda e: app.remove_row(self))
        self.delete.bind("<Enter>", lambda e: self.delete.configure(fg=P["err"]))
        self.delete.bind("<Leave>", lambda e: self.delete.configure(fg=P["beige"]))
        for v in (self.code_var, self.type_var, self.qty_var):
            v.trace_add("write", lambda *a: app.on_form_change(self))
        self.code.bind("<Return>", lambda e: app.after_code_enter(self))
        self.code.bind("<KP_Enter>", lambda e: app.after_code_enter(self))
        app.attach_search(self.code, lambda e, r=self: app.pick_entry_for_row(r, e),
                          get_type=lambda r=self: app.type_id_by_name.get(r.type_var.get()))
        self.type.bind("<KeyPress>", lambda e: app.type_key(self, e))
        self.type.bind("<FocusIn>", lambda e: setattr(app, "_kbuf", ""), add="+")
        for ev in ("<Return>", "<KP_Enter>"):
            self.type.bind(ev, lambda e: app.after_type_enter(self))
            self.qty.bind(ev, lambda e: app.focus_next_row(self))
        self.type.bind("<<ComboboxSelected>>", lambda e: app.after_type_enter(self))

    def widgets(self):
        # visual order left -> right (RTL form): ✕ | status | qty | name | code | type | #
        return [self.delete, self.status, self.qty, self.name, self.code, self.type, self.num]

    def grid(self, r):
        self.num.configure(text=str(r))
        for c, w in enumerate(self.widgets()):
            w.grid(row=r, column=c, padx=4, pady=3, sticky="ew")

    def destroy(self):
        for w in self.widgets():
            w.destroy()

    def values(self):
        code = self.code_var.get()
        if is_search_text(code):
            return ("", "", self.qty_var.get())
        return (code, self.app.type_id_by_name.get(self.type_var.get(), ""), self.qty_var.get())

    def is_empty(self):
        return not self.code_var.get().strip()

    def clear(self):
        self.code_var.set("")
        self.type_var.set("")
        self.qty_var.set("1")


class App(tk.Tk):
    START_ROWS = 8

    def __init__(self):
        super().__init__()
        self.cfg = load_config()
        self.fonts = setup_fonts(self)
        apply_theme(self, self.fonts)
        set_window_icon(self)
        self.title("%s  —  نسخه %s" % (APP_TITLE, VERSION))
        sh = self.winfo_screenheight()
        self.geometry("1220x%d" % max(560, min(760, sh - 90)))
        self.minsize(1000, 540)
        self.rows = []
        self.testers = []
        self.jobs = []
        self.errors = []
        self.printing = False
        self.q = queue.Queue()
        self._refresh_after = None
        self._kbuf, self._ktime = "", 0.0
        self.session_choices = {}
        self.ambiguous = []
        self.missing = []
        self.names = []
        self._names_sig = None
        self.popup = None
        self._search_after = None
        self._pop_res = []
        self._build_ui()
        self.apply_config()
        for _ in range(self.START_ROWS):
            self.add_row()
        self.refresh_now()
        self.after(100, self._poll)
        self.bind_all("<F9>", lambda e: self.start_print())
        self.after(300, lambda: self.rows[0].type.focus_force())
        if not self.cfg["labels_root"]:
            self.after(400, self._first_run)

    # ---------------------------------------------------------------- ui
    def _build_ui(self):
        F = self.fonts
        W = P["white"]
        # ---- header
        hdr = tk.Frame(self, bg=W)
        hdr.pack(fill="x")
        inner = tk.Frame(hdr, bg=W)
        inner.pack(fill="x", padx=22, pady=10)
        self.logo = logo_image(self)
        if self.logo:
            tk.Label(inner, image=self.logo, bg=W).pack(side="right")
            tk.Frame(inner, bg=P["beige"], width=1, height=44).pack(side="right", padx=18)
        tb = tk.Frame(inner, bg=W)
        tb.pack(side="right")
        tk.Label(tb, text="سامانه‌ی چاپ لیبل", font=F["title"], fg=P["brown"], bg=W).pack(anchor="e")
        tk.Label(tb, text="کد عطرها را وارد کنید؛ هر لیبل خودش سراغ پرینتر درست می‌رود",
                 font=F["small"], fg=P["muted"], bg=W).pack(anchor="e")
        ttk.Button(inner, text="⚙  تنظیمات", command=self.open_settings).pack(side="left")
        ttk.Button(inner, text="↺  سفارش‌های اخیر", command=lambda: RecentOrdersDialog(self)).pack(side="left", padx=8)
        ttk.Button(inner, text="▤  چاپ گروهی از PDF", command=self.open_batch).pack(side="left")
        ttk.Button(inner, text="✎  لیبل با نام دلخواه", command=self.open_custom).pack(side="left", padx=8)
        self.mode_lbl = tk.Label(inner, text="", font=F["small"], bg=W)
        self.mode_lbl.pack(side="left", padx=12)
        tk.Frame(self, bg=P["copper"], height=2).pack(fill="x")

        # ---- footer (packed before body so it always stays visible)
        foot = tk.Frame(self, bg=W, highlightbackground=P["beige"], highlightthickness=1)
        foot.pack(side="bottom", fill="x")
        fi = ttk.Frame(foot, padding=(22, 12))
        fi.pack(fill="x")
        self.print_btn = ttk.Button(fi, text="تأیید و چاپ   ·   F9", style="Big.Accent.TButton",
                                    command=self.start_print, cursor="hand2")
        self.print_btn.pack(side="right")
        ttk.Button(fi, text="پاک کردن فرم", command=self.clear_form).pack(side="right", padx=12)
        self.progress = ttk.Progressbar(fi, mode="determinate", length=240,
                                        style="Copper.Horizontal.TProgressbar")
        self.progress.pack(side="left")
        self.status_lbl = ttk.Label(fi, text="", anchor="w")
        self.status_lbl.pack(side="left", padx=12, fill="x", expand=True)

        # ---- body
        body = ttk.Frame(self, style="App.TFrame", padding=(18, 16, 18, 16))
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=4, uniform="b")
        body.columnconfigure(1, weight=6, uniform="b")
        body.rowconfigure(0, weight=1)

        right = ttk.Frame(body, style="App.TFrame")
        right.grid(row=0, column=1, sticky="nsew", padx=(10, 0))
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        # orders card
        oc, ohead, ob = make_card(right, "سفارش‌ها")
        oc.grid(row=0, column=0, sticky="nsew")
        ttk.Button(ohead, text="+  ردیف جدید", command=lambda: self.add_row(focus=True)).pack(side="left")
        ob.rowconfigure(0, weight=1)
        ob.columnconfigure(0, weight=1)
        self.rows_frame = ScrollFrame(ob)
        self.rows_frame.grid(row=0, column=0, sticky="nsew")
        heads = ["", "وضعیت", "تعداد", "نام عطر", "کد یا اسم عطر", "نوع لیبل", "#"]
        for c, h in enumerate(heads):
            tk.Label(self.rows_frame.inner, text=h, font=F["bold"], fg=P["brown2"], bg=P["cream2"],
                     pady=6).grid(row=0, column=c, padx=0, pady=(0, 6), sticky="ew")
        self.rows_frame.inner.columnconfigure(3, weight=1)
        ttk.Label(ob, text="اول حجم را تایپ کنید (مثلاً ۳۰) و اینتر؛ بعد کد یا اسم عطر را بزنید — فقط در فایل‌های همان حجم جستجو می‌شود.",
                  style="Muted.TLabel").grid(row=1, column=0, sticky="e", pady=(8, 0))

        # testers card
        tc, thead, tb2 = make_card(right, "تسترها")
        tc.grid(row=1, column=0, sticky="ew", pady=(14, 0))
        self.tester_count = ttk.Label(thead, text="", style="Muted.TLabel")
        self.tester_count.pack(side="right", padx=12)
        ttk.Button(thead, text="پاک کردن تسترها", command=self.clear_testers).pack(side="left")
        line = ttk.Frame(tb2)
        line.pack(fill="x")
        ttk.Label(line, text="کد تستر").pack(side="right")
        self.tester_var = tk.StringVar()
        self.tester_entry = ttk.Entry(line, textvariable=self.tester_var, width=24, justify="center",
                                      font=F["code"], style="Code.TEntry")
        self.tester_entry.pack(side="right", padx=8)
        self.tester_entry.bind("<Return>", lambda e: self.add_testers())
        self.tester_entry.bind("<KP_Enter>", lambda e: self.add_testers())
        self.attach_search(self.tester_entry, self.pick_tester, last_token=True,
                           get_type=lambda: self.cfg.get("tester_type"))
        ttk.Button(line, text="افزودن", command=self.add_testers).pack(side="right")
        ttk.Label(line, text="کد یا اسم عطر؛ چند کد را می‌شود با فاصله زد: 77 89 102",
                  style="Muted.TLabel").pack(side="left")
        self.chips = tk.Text(tb2, height=3, wrap="char", relief="flat", cursor="arrow",
                             background=W, borderwidth=0, highlightthickness=0)
        self.chips.pack(fill="x", pady=(10, 0))
        self.chips.configure(state="disabled")

        # queue card
        qc, qhead, qb = make_card(body, "صف چاپ")
        qc.grid(row=0, column=0, sticky="nsew")
        qb.rowconfigure(0, weight=1)
        qb.columnconfigure(0, weight=1)
        cols = ("status", "copies", "file", "label")
        self.tree = ttk.Treeview(qb, columns=cols, show="headings", selectmode="none")
        for c, h, w, a in (("status", "وضعیت", 74, "center"), ("copies", "تعداد", 44, "center"),
                           ("file", "فایل انتخاب‌شده", 190, "e"), ("label", "لیبل", 110, "e")):
            self.tree.heading(c, text=h, anchor=a)
            self.tree.column(c, width=w, anchor=a, stretch=(c in ("file", "label")))
        self.tree.bind("<Double-1>", self.change_job_file)
        self.tree.tag_configure("odd", background=P["cream2"])
        self.tree.tag_configure("seal", foreground=P["copper"])
        self.tree.tag_configure("done", background=BG_OK)
        self.tree.tag_configure("fail", background=BG_ERR)
        ysb = ttk.Scrollbar(qb, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        sumf = ttk.Frame(qb)
        sumf.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        self.total_lbl = ttk.Label(sumf, text="0", style="Num.TLabel")
        self.total_lbl.pack(side="right")
        ttk.Label(sumf, text="لیبل در صف", style="Head.TLabel").pack(side="right", padx=8)
        ttk.Label(qb, text="برای عوض کردن فایل یک لیبل، رویش دوبار کلیک کنید.", style="Muted.TLabel").grid(
            row=3, column=0, columnspan=2, sticky="e", pady=(4, 0))
        self.summary = ttk.Label(sumf, text="", style="Muted.TLabel", anchor="w", justify="left", wraplength=260)
        self.summary.pack(side="left", fill="x", expand=True)
        self.err_lbl = tk.Label(qb, text="", fg=COL_ERR, bg=W, anchor="e", justify="right",
                                wraplength=420, font=F["small"])
        self.err_lbl.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(6, 0))

    def apply_config(self):
        cfg = self.cfg
        self.order_types = [t for t in cfg["label_types"] if t["id"] != cfg.get("tester_type")]
        self.type_id_by_name = {t["name"]: t["id"] for t in cfg["label_types"]}
        names = [t["name"] for t in self.order_types]
        for r in self.rows:
            r.type.configure(values=names)
            if r.type_var.get() and r.type_var.get() not in self.type_id_by_name:
                r.type_var.set("")
        if cfg.get("dry_run"):
            self.mode_lbl.configure(text="  حالت تست — چاپ واقعی انجام نمی‌شود  ", fg=P["err"], bg=P["err_bg"])
        else:
            self.mode_lbl.configure(text="", bg=P["white"])
        self.refresh_now()

    def _first_run(self):
        messagebox.showinfo(APP_TITLE, "به برنامه خوش آمدید!\n\nاول در تنظیمات، پوشه‌ی لیبل‌ها و "
                                       "پرینتر هر نوع لیبل را مشخص کنید.")
        self.open_settings(tab=2)

    # ---------------------------------------------------------------- rows
    def add_row(self, focus=False):
        r = OrderRow(self)
        r.type.configure(values=[t["name"] for t in getattr(self, "order_types", [])])
        self.rows.append(r)
        r.grid(len(self.rows))
        if focus:
            r.type.focus_set()
            self.rows_frame.scroll_to_widget(r.type)
        return r

    def remove_row(self, row):
        if len(self.rows) <= 1:
            row.clear()
            return
        self.rows.remove(row)
        row.destroy()
        for i, r in enumerate(self.rows, 1):
            r.grid(i)
        self.schedule_refresh()

    def on_form_change(self, row):
        if row is self.rows[-1] and not row.is_empty():
            self.add_row()
        self.schedule_refresh()

    def after_type_enter(self, row):
        if row.type_var.get():
            row.code.focus_set()
            row.code.icursor("end")
        return "break"

    def after_code_enter(self, row):
        self._cancel_search()
        if self.popup_pick(row.code):
            return "break"
        if is_search_text(row.code_var.get()):
            self._run_search(row.code, lambda e, r=row: self.pick_entry_for_row(r, e), False,
                             lambda: self.type_id_by_name.get(row.type_var.get()))
            return "break"
        if not row.code_var.get().strip():
            return "break"
        if not row.type_var.get():
            row.type.focus_set()
        else:
            self.focus_next_row(row)
        return "break"

    def focus_next_row(self, row):
        """Go to the next row's size field; an empty next row starts with the same size."""
        i = self.rows.index(row)
        nxt = self.rows[i + 1] if i + 1 < len(self.rows) else self.add_row()
        if nxt.is_empty() and row.type_var.get():
            nxt.type_var.set(row.type_var.get())
        nxt.type.focus_set()
        self._kbuf = ""
        self.rows_frame.scroll_to_widget(nxt.type)
        return "break"

    def type_key(self, row, e):
        if e.keysym in ("BackSpace", "Delete"):
            row.type_var.set("")
            return "break"
        ch = (e.char or "").translate(_DIGITS)
        if not ch or not ch.isalnum():
            return None
        now = time.time()
        if now - self._ktime > 1.0 or getattr(self, "_kwidget", None) is not row:
            self._kbuf = ""
        self._kwidget = row
        self._kbuf += ch.upper()
        self._ktime = now
        seal_id = self.cfg.get("seal_type")
        cands = [(t, (t.get("shortcut") or ("00" if t["id"] == seal_id else "")).upper()) for t in self.order_types]
        match = next((t for t, s in cands if s and s == self._kbuf), None) or \
            next((t for t, s in cands if s and s.startswith(self._kbuf)), None)
        if match:
            row.type_var.set(match["name"])
        return "break"

    # ---------------------------------------------------------------- testers
    def add_testers(self):
        self._cancel_search()
        if self.popup_pick(self.tester_entry):
            return "break"
        raw = self.tester_var.get()
        if is_search_text(raw):
            return "break"
        codes = [normalize_code(c) for c in re.split(r"[\s,،+]+", raw.translate(_DIGITS)) if c.strip()]
        if codes:
            self.testers.extend(codes)
            self.tester_var.set("")
            self.schedule_refresh(0)
        return "break"

    def remove_tester(self, idx):
        if 0 <= idx < len(self.testers):
            del self.testers[idx]
            self.schedule_refresh(0)

    def clear_testers(self):
        self.testers = []
        self.schedule_refresh(0)

    def draw_chips(self, states):
        names = getattr(self, "name_by_code", {})
        F = self.fonts
        self.chips.configure(state="normal")
        self.chips.delete("1.0", "end")
        for i, code in enumerate(self.testers):
            st = states[i] if i < len(states) else "err"
            ok = st == "ok"
            nm = names.get(code, "")
            if len(nm) > 22:
                nm = nm[:21] + "…"
            bg = P["cream"] if ok else (P["amb_bg"] if st == "amb" else BG_ERR)
            fg = P["brown"] if ok else (P["amb"] if st == "amb" else COL_ERR)
            b = tk.Label(self.chips, text=("%s  ·  %s    ✕" % (code, nm)) if nm else "%s    ✕" % code,
                         bg=bg, fg=fg, font=F["bold"], padx=12, pady=4, cursor="hand2")
            if st == "amb":
                b.configure(text=b.cget("text").replace("✕", "انتخاب فایل"))
                b.bind("<Button-1>", lambda e, c=code: self.resolve_items(
                    [a for a in self.ambiguous if a["where"][0] == "tester" and a["code"] == c]))
            else:
                b.bind("<Button-1>", lambda e, i=i: self.remove_tester(i))
            b.bind("<Enter>", lambda e, b=b: b.configure(bg=P["beige"] if ok else "#F6D5D0"))
            b.bind("<Leave>", lambda e, b=b, bg=bg: b.configure(bg=bg))
            self.chips.window_create("end", window=b, padx=4, pady=3)
        self.chips.configure(state="disabled")
        n = len(self.testers)
        self.tester_count.configure(text=("%d تستر" % n) if n else "هنوز تستری اضافه نشده")

    # ---------------------------------------------------------------- refresh / plan
    def schedule_refresh(self, delay=250):
        if self._refresh_after:
            self.after_cancel(self._refresh_after)
        self._refresh_after = self.after(delay, self.refresh_now)

    def refresh_now(self):
        self._refresh_after = None
        if self.printing:
            return
        rows = [r.values() for r in self.rows]
        index = build_index(self.cfg)
        sig = tuple(len(v or []) for v in index.values()) + (len(self.cfg.get("perfume_names", {})),)
        if sig != self._names_sig:
            self.names = build_name_list(self.cfg, index)
            self.name_by_code = {e.code: e.name for e in self.names if e.name}
            self.type_lists = build_type_lists(self.cfg, index, self.cfg.get("perfume_names") or {})
            self._names_sig = sig
        choices = dict(self.cfg.get("file_choices", {}))
        choices.update(self.session_choices)
        self.jobs, self.errors, rstates, tstates, self.ambiguous, self.missing = build_plan(
            self.cfg, rows, self.testers, index, choices)
        names = self.name_by_code
        colors = {"ok": (COL_OK, BG_OK), "err": (COL_ERR, BG_ERR), "amb": (P["amb"], P["amb_bg"]),
                  "warn": (P["amb"], P["amb_bg"])}
        for r, (state, msg) in zip(self.rows, rstates):
            if is_search_text(r.code_var.get()):
                state, msg = "search", "جستجو…"
            fg, bg = colors.get(state, (P["muted"], P["white"]))
            r.status.configure(text=msg, fg=fg, bg=bg, cursor="hand2" if state in ("amb", "warn", "err") else "")
            r.name.configure(text=names.get(normalize_code(r.code_var.get()), ""))
        self.draw_chips(tstates)
        self.tree.delete(*self.tree.get_children())
        seal_id = self.cfg.get("seal_type")
        per_printer = {}
        total = 0
        for k, j in enumerate(self.jobs):
            nm = names.get(j.code, "")
            if len(nm) > 16:
                nm = nm[:15] + "…"
            tags = ["odd"] if k % 2 else []
            if j.type_id == seal_id:
                tags.append("seal")
            j.item = self.tree.insert("", "end", values=(
                "", j.copies, os.path.basename(j.path), "%s   %s" % (j.code, short_type_name(j.type_name))),
                tags=tags)
            per_printer[j.printer or "—"] = per_printer.get(j.printer or "—", 0) + j.copies
            total += j.copies
        self.total_lbl.configure(text=str(total))
        self.summary.configure(text="\n".join("%s:  %d" % (p, n) for p, n in per_printer.items())
                               if total else "صف چاپ خالی است.")
        if self.ambiguous:
            self.summary.configure(text=self.summary.cget("text") +
                                   "\n⚠ %d مورد چند فایل دارد — موقع چاپ می‌پرسد" % len(self.ambiguous))
        lines = ["• " + e for e in self.errors]
        lines += ["⚠ بدون فایل: %s — %s %s  (برای جستجوی دستی روی وضعیت ردیف کلیک کنید)"
                  % (m["where"], m["code"], m["type_name"]) for m in self.missing]
        if lines:
            shown = lines[:7]
            more = len(lines) - len(shown)
            self.err_lbl.configure(text="\n".join(shown) + ("\n… و %d مورد دیگر" % more if more > 0 else ""),
                                   fg=COL_ERR if self.errors else P["amb"])
        else:
            self.err_lbl.configure(text="")

    def clear_form(self):
        if self.printing:
            return
        for r in self.rows[:]:
            r.destroy()
        self.rows = []
        for _ in range(self.START_ROWS):
            self.add_row()
        self.testers = []
        self.progress["value"] = 0
        self.refresh_now()
        self.rows[0].type.focus_set()

    # ---------------------------------------------------------------- printing
    def start_print(self):
        if self.printing:
            return
        self.search_hide()
        self.refresh_now()
        if self.ambiguous:
            if not self.resolve_items(list(self.ambiguous)):
                return
            self.refresh_now()
            if self.ambiguous:
                return
        if self.errors:
            messagebox.showerror(APP_TITLE, "قبل از چاپ این موارد را درست کنید:\n\n" +
                                 "\n".join("• " + e for e in self.errors[:15]))
            return
        if self.missing:
            lst = "\n".join("• %s %s  (%s)" % (m["code"], m["type_name"], m["where"]) for m in self.missing[:15])
            more = len(self.missing) - 15
            if more > 0:
                lst += "\n… و %d مورد دیگر" % more
            if not self.jobs:
                messagebox.showerror(APP_TITLE, "برای این لیبل‌ها فایلی پیدا نشد و چیز دیگری برای چاپ نیست:\n\n" + lst)
                return
            if not messagebox.askyesno(APP_TITLE, "برای این لیبل‌ها فایل پیدا نشد:\n\n%s\n\n"
                                       "بقیه‌ی لیبل‌ها (%d عدد) چاپ شوند و این‌ها رد شوند؟"
                                       % (lst, sum(j.copies for j in self.jobs))):
                return
        if not self.jobs:
            messagebox.showinfo(APP_TITLE, "چیزی برای چاپ وجود ندارد.")
            return
        dry = bool(self.cfg.get("dry_run"))
        sumatra = find_sumatra(self.cfg)
        if not sumatra and not dry:
            messagebox.showerror(APP_TITLE, "برنامه‌ی SumatraPDF پیدا نشد.\n"
                                            "در تنظیمات ← عمومی، مسیر آن را مشخص کنید.")
            return
        total = sum(j.copies for j in self.jobs)
        if self.cfg.get("confirm_before_print") and not messagebox.askyesno(
                APP_TITLE, "%d لیبل چاپ شود؟" % total):
            return
        self.printing = True
        self.print_btn.state(["disabled"])
        self.progress.configure(maximum=len(self.jobs), value=0)
        self.status_lbl.configure(text="در حال چاپ…", foreground=P["brown2"])
        jobs = list(self.jobs)
        self._printing_form = {
            "rows": [list(r.values()) for r in self.rows if r.values()[0]],
            "testers": list(self.testers),
        }
        threading.Thread(target=self._worker, args=(jobs, sumatra, dry), daemon=True).start()

    def _worker(self, jobs, sumatra, dry):
        for i, j in enumerate(jobs):
            self.q.put(("start", i))
            ok, msg = print_job(sumatra, j, dry)
            write_log(j, ok, msg)
            self.q.put(("job", i, ok, msg))
        self.q.put(("done", jobs))

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "start":
                    j = self.jobs[m[1]]
                    self.tree.set(j.item, "status", "در حال چاپ…")
                    self.tree.see(j.item)
                elif m[0] == "job":
                    _, i, ok, msg = m
                    j = self.jobs[i]
                    j.status, j.msg = ("ok" if ok else "fail"), msg
                    self.tree.set(j.item, "status", "✓ چاپ شد" if ok else "✗ خطا")
                    self.tree.item(j.item, tags=("done",) if ok else ("fail",))
                    self.progress["value"] = i + 1
                elif m[0] == "done":
                    self._finish(m[1])
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _finish(self, jobs):
        self.printing = False
        self.print_btn.state(["!disabled"])
        fails = [j for j in jobs if j.status != "ok"]
        total = sum(j.copies for j in jobs if j.status == "ok")
        if total:
            names = getattr(self, "name_by_code", {})
            form = getattr(self, "_printing_form", {"rows": [], "testers": []})
            save_recent_order({
                "time": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
                "rows": form["rows"], "testers": form["testers"],
                "choices": {choice_key(j.type_id, j.code): os.path.basename(j.path) for j in jobs},
                "labels": [{"code": j.code, "type_id": j.type_id, "type_name": j.type_name, "copies": j.copies,
                            "file": os.path.basename(j.path), "name": names.get(j.code, ""),
                            "ok": j.status == "ok"} for j in jobs],
            })
        if fails:
            self.status_lbl.configure(text="%d لیبل چاپ شد، %d مورد خطا" % (total, len(fails)), foreground=COL_ERR)
            messagebox.showerror(APP_TITLE, "این موارد چاپ نشدند:\n\n" + "\n".join(
                "• %s %s → %s\n   %s" % (j.code, j.type_name, j.printer, j.msg) for j in fails[:10]))
        else:
            stamp = datetime.datetime.now().strftime("%H:%M")
            self.status_lbl.configure(text="✓  %d لیبل با موفقیت به پرینترها فرستاده شد  (%s)" % (total, stamp),
                                      foreground=COL_OK)
            if self.cfg.get("clear_after_print"):
                self.after(1500, self.clear_form)

    # ---------------------------------------------------------------- recent orders
    def load_order(self, order, then_print=False):
        if self.printing:
            return
        self.search_hide()
        for r in self.rows[:]:
            r.destroy()
        self.rows = []
        name_by_id = {t["id"]: t["name"] for t in self.cfg["label_types"]}
        rows = order.get("rows", [])
        for _ in range(max(self.START_ROWS, len(rows) + 1)):
            self.add_row()
        for r, (code, tid, qty) in zip(self.rows, rows):
            r.type_var.set(name_by_id.get(tid, ""))
            r.code_var.set(code)
            r.qty_var.set(str(qty or 1))
        self.testers = list(order.get("testers", []))
        self.session_choices.update(order.get("choices", {}))
        self.progress["value"] = 0
        self.refresh_now()
        if then_print:
            self.after(100, self.start_print)

    # ---------------------------------------------------------------- several files for one code
    def resolve_items(self, items):
        """Ask the user to pick a file for each ambiguous (type, code). False if cancelled."""
        for a in items:
            d = PickFileDialog(self, a, self.name_by_code.get(a["code"], ""))
            if d.result is None:
                return False
            path, remember = d.result
            key = choice_key(a["type_id"], a["code"])
            name = os.path.basename(path)
            if remember:
                self.cfg.setdefault("file_choices", {})[key] = name
                try:
                    save_config(self.cfg)
                except OSError:
                    pass
            else:
                self.session_choices[key] = name
        self.refresh_now()
        return True

    def resolve_row(self, row):
        try:
            i = self.rows.index(row) + 1
        except ValueError:
            return
        items = [a for a in self.ambiguous if a["where"] == ("row", i)]
        if items:
            self.resolve_items(items)
            return
        for m in [m for m in self.missing if m.get("at") == ("row", i)]:
            if not self.search_file_for(m["type_id"], m["code"]):
                break

    def search_file_for(self, type_id, code, current=None):
        """Let the user find the file for (label type, code) by hand. True if one was chosen."""
        d = FileSearchDialog(self, type_id, code, current)
        if d.result is None:
            return False
        path, remember = d.result
        key = choice_key(type_id, code)
        if remember:
            self.cfg.setdefault("file_choices", {})[key] = os.path.basename(path)
            try:
                save_config(self.cfg)
            except OSError:
                pass
        else:
            self.session_choices[key] = os.path.basename(path)
        self.refresh_now()
        return True

    def change_job_file(self, event):
        if self.printing:
            return
        iid = self.tree.identify_row(event.y)
        j = next((j for j in self.jobs if getattr(j, "item", None) == iid), None)
        if j:
            self.search_file_for(j.type_id, j.code, j.path)

    # ---------------------------------------------------------------- smart search popup
    def attach_search(self, entry, on_pick, last_token=False, get_type=None):
        def key(e):
            if e.keysym in ("Up", "Down", "Return", "KP_Enter", "Escape", "Tab", "ISO_Left_Tab"):
                return
            if self._search_after:
                self.after_cancel(self._search_after)
            self._search_after = self.after(90, lambda: self._run_search(entry, on_pick, last_token, get_type))
        entry.bind("<KeyRelease>", key, add="+")
        entry.bind("<Down>", lambda e: self.search_move(entry, 1))
        entry.bind("<Up>", lambda e: self.search_move(entry, -1))
        entry.bind("<Escape>", lambda e: self.search_hide(), add="+")
        entry.bind("<FocusOut>", lambda e: self.after(200, self._hide_if_lost), add="+")

    def _cancel_search(self):
        if self._search_after:
            self.after_cancel(self._search_after)
            self._search_after = None

    def _run_search(self, entry, on_pick, last_token, get_type=None):
        self._search_after = None
        try:
            text = entry.get()
            if self.focus_get() is not entry:     # the user already moved on
                return
        except (tk.TclError, KeyError):
            return
        if last_token:
            parts = re.split(r"[\s,،+]+", text.strip()) if text.strip() else []
            if parts and not is_search_text(text):
                text = parts[-1]
        if not text.strip():
            self.search_hide()
            return
        self.search_show(entry, text, on_pick, get_type() if get_type else None)

    def _hide_if_lost(self):
        try:
            f = self.focus_get()
        except (KeyError, tk.TclError):
            f = None
        pe = getattr(self, "_pop_entry", None)
        if self.popup is None or f is pe:
            return
        if f is not None and str(f).startswith(str(self.popup)) and pe is not None:
            pe.focus_set()          # the dropdown took the focus: give it back to the field
            return
        self.search_hide()

    def _build_popup(self):
        F = self.fonts
        w = tk.Toplevel(self)
        w.overrideredirect(True)
        w.configure(bg=P["copper"])
        st = ttk.Style(self)
        st.configure("Pop.Treeview", rowheight=30, background=P["white"], fieldbackground=P["white"],
                     borderwidth=0, font=F["base"])
        st.map("Pop.Treeview", background=[("selected", P["copper"])], foreground=[("selected", P["white"])])
        inner = tk.Frame(w, bg=P["white"])
        inner.pack(fill="both", expand=True, padx=1, pady=1)
        self.pop_head = tk.Label(inner, text="", bg=P["cream"], fg=P["brown2"], font=F["small"], anchor="e",
                                 padx=10, pady=3)
        self.pop_head.pack(fill="x")
        tv = ttk.Treeview(inner, columns=("avail", "name", "code"), show="", selectmode="browse",
                          style="Pop.Treeview", height=8)
        tv.column("avail", width=170, anchor="w", stretch=False)
        tv.column("name", width=260, anchor="e")
        tv.column("code", width=64, anchor="center", stretch=False)
        tv.tag_configure("odd", background=P["cream2"])
        tv.pack(fill="both", expand=True)
        tv.bind("<ButtonRelease-1>", lambda e: self._popup_click(e))
        self.popup, self.pop_tv = w, tv
        w.withdraw()

    def search_show(self, entry, text, on_pick, type_id=None):
        tname = ""
        if type_id and type_id in getattr(self, "type_lists", {}):
            pool = self.type_lists[type_id]
            tname = next((t["name"] for t in self.cfg["label_types"] if t["id"] == type_id), "")
        else:
            pool = self.names
        res = search_names(pool, text)
        if not res:
            self.search_hide()
            return
        if self.popup is None:
            self._build_popup()
        is_code = not is_search_text(text)
        self._pop_entry, self._pop_cb, self._pop_res = entry, on_pick, res
        tv = self.pop_tv
        tv.delete(*tv.get_children())
        for i, e in enumerate(res):
            tv.insert("", "end", iid=str(i), values=("  " + "، ".join(e.avail), e.name or "—", e.code),
                      tags=("odd",) if i % 2 else ())
        tv.configure(height=min(len(res), 9))
        # name search: best match pre-selected (Enter takes it); code search: nothing selected,
        # so Enter keeps exactly the code that was typed unless an arrow key picked another
        where = ("در «%s»  —  " % tname) if tname else "در همه‌ی لیبل‌ها  —  "
        if is_code:
            tv.selection_set(())
            self.pop_head.configure(text=where + "%d مورد؛ برای انتخاب از فلش بالا/پایین استفاده کنید" % len(res))
        else:
            tv.selection_set("0")
            tv.see("0")
            self.pop_head.configure(text=where + "%d نتیجه برای «%s»؛ اینتر = اولی" % (len(res), text.strip()))
        self.popup.update_idletasks()
        pw = self.popup.winfo_reqwidth()
        x = entry.winfo_rootx() + entry.winfo_width() - pw
        y = entry.winfo_rooty() + entry.winfo_height() + 2
        sh = self.winfo_screenheight()
        if y + self.popup.winfo_reqheight() > sh - 40:
            y = entry.winfo_rooty() - self.popup.winfo_reqheight() - 2
        self.popup.geometry("+%d+%d" % (max(0, x), max(0, y)))
        self.popup.deiconify()
        self.popup.lift()
        try:
            f = self.focus_get()
        except (KeyError, tk.TclError):
            f = None
        if f is not None and str(f).startswith(str(self.popup)):
            entry.focus_set()

    def search_hide(self):
        if self.popup is not None:
            self.popup.withdraw()
        self._pop_res = []

    def search_move(self, entry, d):
        if not getattr(self, "_pop_res", None) or entry is not self._pop_entry:
            return None
        tv = self.pop_tv
        cur = tv.selection()
        i = (int(cur[0]) if cur else -1) + d
        i = max(0, min(len(self._pop_res) - 1, i))
        tv.selection_set(str(i))
        tv.see(str(i))
        return "break"

    def _popup_click(self, e):
        iid = self.pop_tv.identify_row(e.y)
        if iid:
            self.pop_tv.selection_set(iid)
            self.popup_pick(self._pop_entry)
        return "break"

    def popup_pick(self, entry):
        """Use the highlighted result. False if nothing is highlighted (Enter then works as usual)."""
        if not getattr(self, "_pop_res", None) or entry is not self._pop_entry:
            return False
        cur = self.pop_tv.selection()
        if not cur:
            self.search_hide()
            return False
        item = self._pop_res[int(cur[0])]
        cb = self._pop_cb
        self.search_hide()
        cb(item)
        return True

    def pick_entry_for_row(self, row, item):
        tid = self.type_id_by_name.get(row.type_var.get())
        if tid and getattr(item, "path", None):     # a specific file was chosen: use exactly that one
            self.session_choices[choice_key(tid, item.code)] = os.path.basename(item.path)
        row.code_var.set(item.code)
        if not row.type_var.get():
            row.type.focus_set()
        else:
            self.focus_next_row(row)

    def pick_tester(self, item):
        code = item.code
        tid = self.cfg.get("tester_type")
        if getattr(item, "path", None):
            self.session_choices[choice_key(tid, code)] = os.path.basename(item.path)
        text = self.tester_var.get()
        if not is_search_text(text):        # keep the other codes typed before the last one
            parts = [p for p in re.split(r"[\s,،+]+", text.strip()) if p][:-1]
            self.testers.extend(normalize_code(p) for p in parts)
        self.testers.append(code)
        self.tester_var.set("")
        self.tester_entry.focus_set()
        self.schedule_refresh(0)

    def open_custom(self):
        if self.printing:
            return
        self.search_hide()
        CustomLabelWindow(self)

    def open_batch(self):
        if self.printing:
            return
        self.search_hide()
        self.refresh_now()
        BatchWindow(self)

    # ---------------------------------------------------------------- settings
    def open_settings(self, tab=0):
        if self.printing:
            return
        SettingsWindow(self, tab)


# =========================================================================== settings
def stock_inbox_path(cfg):
    """sales folder of the stock app: from settings, or from HaalStock's own config on this computer"""
    p = (cfg.get("stock_inbox") or "").strip()
    if p:
        return p
    try:
        base = os.environ.get("APPDATA") if IS_WIN else (
            os.path.join(os.path.expanduser("~"), "Library", "Application Support") if sys.platform == "darwin"
            else os.path.join(os.path.expanduser("~"), ".config"))
        with open(os.path.join(base, "HaalStock", "local.json"), "r", encoding="utf-8") as f:
            d = json.load(f).get("data_dir")
        if d and os.path.isdir(d):
            return os.path.join(d, "فروش-ورودی")
    except Exception:
        pass
    return ""


def send_to_stock(cfg, paths):
    """copy printed order PDFs to the stock app's sales folder; returns the folder or "" """
    if not cfg.get("send_to_stock", True):
        return ""
    d = stock_inbox_path(cfg)
    if not d:
        return ""
    try:
        os.makedirs(d, exist_ok=True)
        for p in paths:
            dst = os.path.join(d, os.path.basename(p))
            if os.path.exists(dst) and os.path.getsize(dst) == os.path.getsize(p):
                continue
            if os.path.exists(dst):
                stem, ext = os.path.splitext(dst)
                dst = "%s-%s%s" % (stem, datetime.datetime.now().strftime("%H%M%S"), ext)
            with open(p, "rb") as fi, open(dst + ".part", "wb") as fo:
                shutil.copyfileobj(fi, fo)
            os.replace(dst + ".part", dst)
        return d
    except Exception:
        return ""


class SettingsWindow(tk.Toplevel):
    def __init__(self, app, tab=0, work=None):
        super().__init__(app)
        self.app = app
        self.work = copy.deepcopy(work if work is not None else app.cfg)
        self.title("تنظیمات")
        self.configure(bg=P["app"])
        self.geometry("1100x%d" % max(520, min(680, self.winfo_screenheight() - 110)))
        self.minsize(900, 560)
        self.transient(app)
        self.printers = list_printers()
        fonts = app.fonts
        self.fonts = fonts

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=10, pady=(10, 4))
        self.nb = nb
        self.tab_types = ttk.Frame(nb, padding=10)
        self.tab_files = ttk.Frame(nb, padding=10)
        self.tab_general = ttk.Frame(nb, padding=10)
        nb.add(self.tab_types, text="  لیبل‌ها و پرینترها  ")
        nb.add(self.tab_files, text="  فایل‌های عطر  ")
        nb.add(self.tab_general, text="  عمومی  ")
        self._build_types()
        self._build_files()
        self._build_general()
        self.refresh_files()
        nb.select(tab)
        nb.bind("<<NotebookTabChanged>>", lambda e: self.refresh_files()
                if nb.index("current") == 1 else None)

        bb = ttk.Frame(self, padding=(12, 6, 12, 12), style="App.TFrame")
        bb.pack(fill="x")
        ttk.Button(bb, text="ذخیره‌ی تنظیمات", style="Accent.TButton", command=self.save).pack(side="right")
        ttk.Button(bb, text="انصراف", command=self.destroy).pack(side="right", padx=8)
        self.grab_set()

    # ------------------------------------------------------------ helpers
    def types(self):
        return self.work["label_types"]

    def type_by_id(self, tid):
        return next((t for t in self.types() if t["id"] == tid), None)

    def type_by_name(self, name):
        return next((t for t in self.types() if t["name"] == name), None)

    # ------------------------------------------------------------ tab: types
    def _build_types(self):
        f = self.tab_types
        f.columnconfigure(0, weight=1)
        f.rowconfigure(1, weight=1)
        ttk.Label(f, text="هر نوع لیبل پوشه، پرینتر و تنظیمات چاپ مخصوص خودش را دارد. "
                          "برای ویرایش روی هر ردیف دوبار کلیک کنید.",
                  foreground=COL_MUTED).grid(row=0, column=0, sticky="e", pady=(0, 6))
        cols = ("seal", "short", "orient", "scale", "printer", "folder", "name")
        self.ttree = ttk.Treeview(f, columns=cols, show="headings", selectmode="browse")
        for c, h, w in (("seal", "پلمپ می‌خواهد", 95), ("short", "میانبر", 60),
                        ("orient", "جهت", 110), ("scale", "مقیاس", 170),
                        ("printer", "پرینتر", 170), ("folder", "پوشه", 190), ("name", "نام لیبل", 150)):
            self.ttree.heading(c, text=h, anchor="center")
            self.ttree.column(c, width=w, anchor="center" if c not in ("printer", "name", "folder") else "e")
        self.ttree.grid(row=1, column=0, sticky="nsew")
        self.ttree.bind("<Double-1>", lambda e: self.edit_type())
        btns = ttk.Frame(f)
        btns.grid(row=2, column=0, sticky="ew", pady=8)
        for txt, cmd in (("افزودن نوع لیبل", self.add_type), ("ویرایش", self.edit_type),
                         ("حذف", self.delete_type), ("▲ بالا", lambda: self.move_type(-1)),
                         ("▼ پایین", lambda: self.move_type(1)),
                         ("چاپ تست", self.test_print)):
            ttk.Button(btns, text=txt, command=cmd, style="Small.TButton").pack(side="right", padx=3)

        roles = ttk.LabelFrame(f, text=" نقش‌های ویژه ", padding=8, labelanchor="ne")
        roles.grid(row=3, column=0, sticky="ew")
        ttk.Label(roles, text="ردیف «تسترها» در صفحه‌ی اصلی از این نوع لیبل چاپ می‌کند:").grid(
            row=0, column=1, sticky="e")
        self.tester_role = ttk.Combobox(roles, state="readonly", width=26, justify="right")
        self.tester_role.grid(row=0, column=0, sticky="w", padx=6, pady=2)
        ttk.Label(roles, text="لیبل شفاف پلمپ (برای انواعی که «پلمپ می‌خواهد») از این نوع است:").grid(
            row=1, column=1, sticky="e")
        self.seal_role = ttk.Combobox(roles, state="readonly", width=26, justify="right")
        self.seal_role.grid(row=1, column=0, sticky="w", padx=6, pady=2)
        roles.columnconfigure(1, weight=1)
        self.tester_role.bind("<<ComboboxSelected>>", lambda e: self._set_role("tester_type", self.tester_role))
        self.seal_role.bind("<<ComboboxSelected>>", lambda e: self._set_role("seal_type", self.seal_role))
        self.refresh_types()

    def _set_role(self, key, combo):
        t = self.type_by_name(combo.get())
        self.work[key] = t["id"] if t else ""

    def refresh_types(self, select=None):
        sel = select or (self.ttree.selection()[0] if self.ttree.selection() else None)
        self.ttree.delete(*self.ttree.get_children())
        scale_names = dict(SCALES)
        orient_names = dict(ORIENTS)
        for t in self.types():
            self.ttree.insert("", "end", iid=t["id"], values=(
                "✓" if t["needs_seal"] else "—", t["shortcut"],
                orient_names.get(t["orientation"], t["orientation"]) +
                ("" if not int(t.get("rotation") or 0) else "  +  ↻%d°" % int(t["rotation"])
                 if int(t["rotation"]) != 270 else "  +  ↺90°"),
                scale_names.get(t["scale"], t["scale"]),
                t["printer"] or "⚠ تعیین نشده", t["folder"], t["name"]))
        if sel and self.ttree.exists(sel):
            self.ttree.selection_set(sel)
        names = [""] + [t["name"] for t in self.types()]
        for combo, key in ((self.tester_role, "tester_type"), (self.seal_role, "seal_type")):
            combo.configure(values=names)
            t = self.type_by_id(self.work.get(key))
            combo.set(t["name"] if t else "")

    def selected_type(self):
        s = self.ttree.selection()
        return self.type_by_id(s[0]) if s else None

    def add_type(self):
        TypeDialog(self, None)

    def edit_type(self):
        t = self.selected_type()
        if not t:
            messagebox.showinfo("تنظیمات", "یک نوع لیبل را انتخاب کنید.", parent=self)
            return
        TypeDialog(self, t)

    def delete_type(self):
        t = self.selected_type()
        if not t:
            return
        if not messagebox.askyesno("تنظیمات", "نوع لیبل «%s» حذف شود؟\n(فایل‌های داخل پوشه‌اش حذف نمی‌شوند)"
                                   % t["name"], parent=self):
            return
        self.types().remove(t)
        for key in ("tester_type", "seal_type"):
            if self.work.get(key) == t["id"]:
                self.work[key] = ""
        self.refresh_types()

    def move_type(self, d):
        t = self.selected_type()
        if not t:
            return
        lst = self.types()
        i = lst.index(t)
        j = i + d
        if 0 <= j < len(lst):
            lst[i], lst[j] = lst[j], lst[i]
            self.refresh_types(select=t["id"])

    def test_print(self):
        t = self.selected_type()
        if not t:
            messagebox.showinfo("چاپ تست", "یک نوع لیبل را انتخاب کنید.", parent=self)
            return
        if not t["printer"]:
            messagebox.showerror("چاپ تست", "برای این نوع لیبل پرینتر تعیین نشده.", parent=self)
            return
        folder = type_folder(self.work, t)
        path = filedialog.askopenfilename(parent=self, title="یک فایل PDF برای چاپ تست انتخاب کنید",
                                          initialdir=folder if os.path.isdir(folder) else None,
                                          filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        sumatra = find_sumatra(self.work)
        if not sumatra:
            messagebox.showerror("چاپ تست", "SumatraPDF پیدا نشد (تب عمومی).", parent=self)
            return
        job = Job(t, "TEST", 1, path, "test")
        self.config(cursor="watch")
        self.update()
        ok, msg = print_job(sumatra, job, False)
        self.config(cursor="")
        if ok:
            messagebox.showinfo("چاپ تست", "به پرینتر «%s» با تنظیم «%s» فرستاده شد."
                                % (t["printer"], job.settings_string()), parent=self)
        else:
            messagebox.showerror("چاپ تست", msg, parent=self)

    # ------------------------------------------------------------ tab: files
    def _build_files(self):
        f = self.tab_files
        f.columnconfigure(0, weight=1)
        f.rowconfigure(2, weight=1)
        top = ttk.Frame(f)
        top.grid(row=0, column=0, sticky="ew")
        for txt, cmd in (("مرتب‌سازی نام فایل‌ها…", lambda: RenameDialog(self)),
                         ("نام عطرها از اکسل…", self.import_names),
                         ("➕ افزودن فایل لیبل", self.add_file),
                         ("➕ افزودن چند فایل یکجا", self.add_files_bulk),
                         ("ویرایش نام عطر", self.edit_name),
                         ("باز کردن فایل", self.open_selected_file),
                         ("حذف فایل", self.delete_file),
                         ("باز کردن پوشه", self.open_folder),
                         ("⟳", self.refresh_files)):
            ttk.Button(top, text=txt, command=cmd, style="Small.TButton").pack(side="right", padx=2)
        line = ttk.Frame(f)
        line.grid(row=1, column=0, sticky="ew", pady=6)
        ttk.Label(line, text="کلیک: انتخاب خانه  •  دوبار کلیک: باز کردن / افزودن فایل  •  دوبار کلیک روی نام: ویرایش",
                  foreground=COL_MUTED).pack(side="right")
        self.search_var = tk.StringVar()
        ttk.Entry(line, textvariable=self.search_var, width=18, justify="center").pack(side="left", padx=4)
        ttk.Label(line, text="جستجو (کد یا نام):").pack(side="left")
        self.search_var.trace_add("write", lambda *a: self.refresh_files())
        wrap = ttk.Frame(f)
        wrap.grid(row=2, column=0, sticky="nsew")
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)
        self.ftree = ttk.Treeview(wrap, show="headings", selectmode="browse")
        self.ftree.grid(row=0, column=0, sticky="nsew")
        ys = ttk.Scrollbar(wrap, orient="vertical", command=self.ftree.yview)
        xs = ttk.Scrollbar(wrap, orient="horizontal", command=self.ftree.xview)
        self.ftree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        self.ftree.tag_configure("missing", foreground=COL_MUTED)
        self.ftree.bind("<ButtonRelease-1>", self._file_click)
        self.ftree.bind("<Double-1>", self._file_double)
        self.sel_lbl = ttk.Label(f, text="", font=self.fonts["bold"])
        self.sel_lbl.grid(row=3, column=0, sticky="e", pady=(6, 0))
        self.sel_cell = (None, None)
        self.file_map = {}

    def refresh_files(self):
        if not hasattr(self, "ftree"):
            return
        types = list(self.types())
        cols = ["t_" + t["id"] for t in reversed(types)] + ["name", "code"]
        self.ftree.configure(columns=cols)
        for t in types:
            c = "t_" + t["id"]
            self.ftree.heading(c, text=t["name"], anchor="center")
            self.ftree.column(c, width=82, anchor="center", stretch=False)
        self.ftree.heading("name", text="نام عطر", anchor="e")
        self.ftree.column("name", width=170, anchor="e", stretch=True)
        self.ftree.heading("code", text="کد", anchor="center")
        self.ftree.column("code", width=70, anchor="center", stretch=False)
        self.ftree.delete(*self.ftree.get_children())
        self.file_map = {}
        codes = set(normalize_code(c) for c in self.work.get("perfume_names", {}))
        missing = []
        for t in types:
            items = scan_folder(type_folder(self.work, t))
            if items is None:
                missing.append(t["name"])
                items = []
            for stem, path in items:
                code = leading_code(stem)
                if code:
                    codes.add(code)
                    self.file_map.setdefault((code, t["id"]), path)
        q = normalize_code(self.search_var.get())
        names = {normalize_code(k): v for k, v in self.work.get("perfume_names", {}).items()}
        n = 0
        for code in sorted(codes, key=code_sort_key):
            name = names.get(code, "")
            if q and q not in code and q not in normalize_code(name):
                continue
            vals = ["✓" if (code, t["id"]) in self.file_map else "—" for t in reversed(types)]
            self.ftree.insert("", "end", iid=code, values=vals + [name, code])
            n += 1
        if missing:
            self.sel_lbl.configure(text="%d عطر   —   ⚠ پوشه پیدا نشد برای: %s" % (n, "، ".join(missing)),
                                   foreground=COL_ERR)
        else:
            self.sel_lbl.configure(text="%d عطر" % n, foreground=COL_MUTED)
        self.after_idle(lambda: self.ftree.xview_moveto(1.0))

    def _cell_at(self, event):
        row = self.ftree.identify_row(event.y)
        col = self.ftree.identify_column(event.x)
        if not row or not col:
            return None, None
        cols = self.ftree["columns"]
        try:
            cid = cols[int(col[1:]) - 1]
        except (ValueError, IndexError):
            return row, None
        return row, cid

    def _file_click(self, event):
        code, cid = self._cell_at(event)
        if not code:
            return
        tid = cid[2:] if cid and cid.startswith("t_") else None
        self.sel_cell = (code, tid)
        t = self.type_by_id(tid) if tid else None
        if t:
            has = (code, tid) in self.file_map
            self.sel_lbl.configure(text="انتخاب: کد %s  —  %s  (%s)" % (
                code, t["name"], "فایل دارد" if has else "فایل ندارد"),
                foreground=COL_OK if has else COL_ERR)
        else:
            self.sel_lbl.configure(text="انتخاب: کد %s" % code, foreground=COL_MUTED)

    def _file_double(self, event):
        code, cid = self._cell_at(event)
        if not code:
            return
        if cid in ("name", "code"):
            self.sel_cell = (code, None)
            self.edit_name()
            return
        tid = cid[2:] if cid and cid.startswith("t_") else None
        self.sel_cell = (code, tid)
        if (code, tid) in self.file_map:
            open_path(self.file_map[(code, tid)])
        else:
            FileDialog(self, code=code, type_id=tid)

    def add_file(self):
        code, tid = self.sel_cell
        FileDialog(self, code=code, type_id=tid)

    def copy_label(self, src, code, t, overwrite=None):
        """Copy src to <root>/<folder>/<code>.pdf. Returns True if copied."""
        folder = type_folder(self.work, t)
        if not folder:
            raise OSError("پوشه‌ی «%s» مشخص نیست (تب لیبل‌ها و پرینترها یا پوشه‌ی اصلی در تب عمومی)" % t["name"])
        os.makedirs(folder, exist_ok=True)
        existing = [p for s, p in (scan_folder(folder) or [])
                    if s == code or code_prefix_match(s, code)]
        dst = os.path.join(folder, code + ".pdf")
        if os.path.abspath(src) == os.path.abspath(dst):
            return True
        if existing:
            if overwrite is None:
                overwrite = messagebox.askyesno(
                    "فایل‌ها", "برای کد %s در «%s» فایل وجود دارد:\n%s\n\nجایگزین شود؟"
                    % (code, t["name"], "\n".join(os.path.basename(p) for p in existing)), parent=self)
            if not overwrite:
                return False
            for p in existing:
                try:
                    os.remove(p)
                except OSError:
                    pass
        shutil.copy2(src, dst)
        return True

    def set_name(self, code, name):
        names = self.work.setdefault("perfume_names", {})
        code = normalize_code(code)
        if name.strip():
            names[code] = name.strip()
        else:
            names.pop(code, None)
        # names are saved immediately, like the files themselves
        self.app.cfg["perfume_names"] = copy.deepcopy(names)
        save_config(self.app.cfg)
        self.app.refresh_now()

    def add_files_bulk(self):
        BulkDialog(self)

    def import_names(self):
        ExcelImportDialog(self)

    def edit_name(self):
        code = self.sel_cell[0] or (self.ftree.selection()[0] if self.ftree.selection() else None)
        if not code:
            messagebox.showinfo("نام عطر", "یک عطر را انتخاب کنید.", parent=self)
            return
        cur = self.work.get("perfume_names", {}).get(code, "")
        d = SimpleEntryDialog(self, "نام عطر", "نام عطر کد %s:" % code, cur)
        if d.result is not None:
            self.set_name(code, d.result)
            self.refresh_files()

    def _selected_file(self):
        code, tid = self.sel_cell
        if not code or not tid:
            messagebox.showinfo("فایل‌ها", "روی خانه‌ی مورد نظر در جدول کلیک کنید (ستون نوع لیبل).", parent=self)
            return None
        path = self.file_map.get((code, tid))
        if not path:
            messagebox.showinfo("فایل‌ها", "این خانه فایلی ندارد.", parent=self)
        return path

    def open_selected_file(self):
        p = self._selected_file()
        if p:
            open_path(p)

    def delete_file(self):
        p = self._selected_file()
        if p and messagebox.askyesno("حذف فایل", "این فایل حذف شود؟\n%s" % p, parent=self):
            try:
                os.remove(p)
            except OSError as e:
                messagebox.showerror("حذف فایل", str(e), parent=self)
            self.refresh_files()
            self.app.refresh_now()

    def open_folder(self):
        tid = self.sel_cell[1]
        t = self.type_by_id(tid) if tid else None
        path = type_folder(self.work, t) if t else self.work.get("labels_root", "")
        if not path:
            messagebox.showinfo("پوشه", "روی یک خانه از ستون نوع لیبل کلیک کنید، یا پوشه‌ی اصلی را در تب عمومی تعیین کنید.",
                                parent=self)
            return
        if not os.path.isdir(path):
            os.makedirs(path, exist_ok=True)
        open_path(path)

    # ------------------------------------------------------------ tab: general
    def _build_general(self):
        f = self.tab_general
        f.columnconfigure(1, weight=1)
        r = 0
        ttk.Label(f, text="پوشه‌ی اصلی لیبل‌ها:", style="Head.TLabel").grid(row=r, column=2, sticky="e", pady=6)
        self.root_var = tk.StringVar(value=self.work.get("labels_root", ""))
        ttk.Entry(f, textvariable=self.root_var).grid(row=r, column=1, sticky="ew", padx=6)
        ttk.Button(f, text="انتخاب…", command=self.pick_root).grid(row=r, column=0, sticky="w")
        r += 1
        ttk.Label(f, text="داخل این پوشه، برای هر نوع لیبل یک زیرپوشه هست و اسم هر فایل کد عطر است "
                          "(مثلاً 30\\245.pdf). اسم‌هایی مثل «245 - Baccarat.pdf» هم پیدا می‌شوند. "
                          "هر نوع لیبل را می‌توانید به هر پوشه‌ی دیگری هم وصل کنید (تب لیبل‌ها و پرینترها).",
                  foreground=COL_MUTED, wraplength=760, justify="right").grid(row=r, column=1, columnspan=2, sticky="e")
        r += 1
        ttk.Button(f, text="ساخت زیرپوشه‌های همه‌ی انواع لیبل", command=self.make_folders).grid(
            row=r, column=1, columnspan=2, sticky="e", pady=(4, 14))
        r += 1
        ttk.Label(f, text="برنامه‌ی SumatraPDF:", style="Head.TLabel").grid(row=r, column=2, sticky="e", pady=6)
        self.sum_var = tk.StringVar(value=self.work.get("sumatra_path", ""))
        ttk.Entry(f, textvariable=self.sum_var).grid(row=r, column=1, sticky="ew", padx=6)
        ttk.Button(f, text="انتخاب…", command=self.pick_sumatra).grid(row=r, column=0, sticky="w")
        r += 1
        self.sum_status = ttk.Label(f, text="", wraplength=760, justify="right")
        self.sum_status.grid(row=r, column=1, columnspan=2, sticky="e")
        self.sum_var.trace_add("write", lambda *a: self._check_sumatra())
        self._check_sumatra()
        r += 1
        ttk.Separator(f).grid(row=r, column=0, columnspan=3, sticky="ew", pady=12)
        r += 1
        self.dry_var = tk.BooleanVar(value=self.work.get("dry_run", False))
        self.clear_var = tk.BooleanVar(value=self.work.get("clear_after_print", True))
        self.confirm_var = tk.BooleanVar(value=self.work.get("confirm_before_print", False))
        for var, txt in ((self.dry_var, "حالت تست: هیچ چیزی واقعاً چاپ نشود (برای امتحان برنامه)"),
                         (self.clear_var, "بعد از چاپ موفق، فرم خودکار پاک شود"),
                         (self.confirm_var, "قبل از چاپ سؤال تأیید پرسیده شود")):
            ttk.Checkbutton(f, text=txt, variable=var).grid(row=r, column=1, columnspan=2, sticky="e", pady=2)
            r += 1
        ttk.Separator(f).grid(row=r, column=0, columnspan=3, sticky="ew", pady=12)
        r += 1
        ttk.Label(f, text="پوشه‌ی فروش برنامه‌ی موجودی:", style="Head.TLabel").grid(row=r, column=2, sticky="e", pady=6)
        self.inbox_var = tk.StringVar(value=self.work.get("stock_inbox", ""))
        ttk.Entry(f, textvariable=self.inbox_var).grid(row=r, column=1, sticky="ew", padx=6)
        ttk.Button(f, text="انتخاب…", command=lambda: self.inbox_var.set(
            filedialog.askdirectory(parent=self) or self.inbox_var.get())).grid(row=r, column=0, sticky="w")
        r += 1
        self.send_var = tk.BooleanVar(value=self.work.get("send_to_stock", True))
        auto = stock_inbox_path(dict(self.work, stock_inbox=""))
        ttk.Checkbutton(f, text="بعد از چاپ گروهی، فایل سفارش برای کم شدن از موجودی به برنامه‌ی موجودی فرستاده شود"
                        + (("  (خالی = خودکار: %s)" % auto) if auto else ""), variable=self.send_var).grid(
            row=r, column=1, columnspan=2, sticky="e", pady=2)
        r += 1
        ttk.Separator(f).grid(row=r, column=0, columnspan=3, sticky="ew", pady=12)
        r += 1
        bf = ttk.Frame(f)
        bf.grid(row=r, column=0, columnspan=3, sticky="e")
        ttk.Button(bf, text="پشتیبان‌گیری از تنظیمات…", command=self.export_cfg).pack(side="right", padx=3)
        ttk.Button(bf, text="بازیابی تنظیمات از فایل…", command=self.import_cfg).pack(side="right", padx=3)
        ttk.Button(bf, text="بازگشت به تنظیمات اولیه", command=self.reset_cfg).pack(side="right", padx=3)
        ttk.Button(bf, text="فراموش کردن فایل‌های انتخاب‌شده", command=self.clear_choices).pack(side="right", padx=3)
        ttk.Button(bf, text="باز کردن گزارش چاپ‌ها", command=lambda: open_path(LOG_PATH)
                   if os.path.exists(LOG_PATH) else None).pack(side="right", padx=3)
        r += 1
        ttk.Label(f, text="محل ذخیره‌ی تنظیمات: %s" % CONFIG_PATH, foreground=COL_MUTED,
                  font=self.fonts["small"]).grid(row=r, column=0, columnspan=3, sticky="e", pady=(16, 0))

    def _sync_general(self):
        self.work["labels_root"] = self.root_var.get().strip()
        self.work["sumatra_path"] = self.sum_var.get().strip()
        self.work["dry_run"] = bool(self.dry_var.get())
        self.work["clear_after_print"] = bool(self.clear_var.get())
        self.work["confirm_before_print"] = bool(self.confirm_var.get())
        self.work["stock_inbox"] = self.inbox_var.get().strip()
        self.work["send_to_stock"] = bool(self.send_var.get())

    def _check_sumatra(self):
        tmp = dict(self.work)
        tmp["sumatra_path"] = self.sum_var.get().strip()
        p = find_sumatra(tmp)
        if p:
            self.sum_status.configure(text="✓ پیدا شد: %s" % p, foreground=COL_OK)
        else:
            self.sum_status.configure(text="✗ پیدا نشد. SumatraPDF را نصب کنید یا فایل exe آن را کنار همین "
                                           "برنامه بگذارید، یا با «انتخاب…» مسیرش را بدهید.",
                                      foreground=COL_ERR)

    def pick_root(self):
        p = filedialog.askdirectory(parent=self, title="پوشه‌ی اصلی لیبل‌ها")
        if p:
            self.root_var.set(os.path.normpath(p))
            self._sync_general()
            self.refresh_files()

    def pick_sumatra(self):
        p = filedialog.askopenfilename(parent=self, title="SumatraPDF.exe",
                                       filetypes=[("Program", "*.exe"), ("All", "*.*")])
        if p:
            self.sum_var.set(os.path.normpath(p))

    def make_folders(self):
        self._sync_general()
        root = self.work["labels_root"]
        if not root:
            messagebox.showerror("پوشه‌ها", "اول پوشه‌ی اصلی را انتخاب کنید.", parent=self)
            return
        made = []
        for t in self.types():
            p = type_folder(self.work, t)
            if p and not os.path.isdir(p):
                os.makedirs(p, exist_ok=True)
                made.append(t["folder"])
        messagebox.showinfo("پوشه‌ها", ("ساخته شد: " + "، ".join(made)) if made else
                            "همه‌ی زیرپوشه‌ها از قبل وجود داشتند.", parent=self)

    def clear_choices(self):
        n = len(self.work.get("file_choices", {}))
        if n and messagebox.askyesno("انتخاب‌ها", "%d انتخاب ذخیره‌شده (برای کدهایی که چند فایل داشتند) پاک شود؟\n"
                                     "دفعه‌ی بعد دوباره می‌پرسد." % n, parent=self):
            self.work["file_choices"] = {}
            self.app.cfg["file_choices"] = {}
            self.app.session_choices = {}
            save_config(self.app.cfg)
            self.app.refresh_now()
        elif not n:
            messagebox.showinfo("انتخاب‌ها", "انتخاب ذخیره‌شده‌ای وجود ندارد.", parent=self)

    def export_cfg(self):
        self._sync_general()
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".json",
                                         initialfile="haal-labels-settings.json",
                                         filetypes=[("JSON", "*.json")])
        if p:
            with open(p, "w", encoding="utf-8") as fh:
                json.dump(self.work, fh, ensure_ascii=False, indent=2)
            messagebox.showinfo("پشتیبان", "ذخیره شد.", parent=self)

    def import_cfg(self):
        p = filedialog.askopenfilename(parent=self, filetypes=[("JSON", "*.json")])
        if not p:
            return
        try:
            with open(p, "r", encoding="utf-8") as fh:
                raw = json.load(fh)
            new = normalize_config(raw)
        except Exception as e:
            messagebox.showerror("بازیابی", "فایل معتبر نیست:\n%s" % e, parent=self)
            return
        # keep things the imported file doesn't contain (perfume names, printers already chosen)
        if not raw.get("perfume_names"):
            new["perfume_names"] = self.work.get("perfume_names", {})
        old_printers = {t["id"]: t["printer"] for t in self.types()}
        for t in new["label_types"]:
            if not t["printer"] and old_printers.get(t["id"]):
                t["printer"] = old_printers[t["id"]]
        if not new.get("sumatra_path"):
            new["sumatra_path"] = self.work.get("sumatra_path", "")
        self._reopen(new)

    def reset_cfg(self):
        if messagebox.askyesno("تنظیمات اولیه", "همه‌ی تنظیمات (به جز نام عطرها و پوشه‌ی اصلی) "
                                               "به حالت اولیه برگردد؟", parent=self):
            self._sync_general()
            new = normalize_config(None)
            new["labels_root"] = self.work["labels_root"]
            new["perfume_names"] = self.work.get("perfume_names", {})
            self._reopen(new)

    def _reopen(self, new):
        tab = self.nb.index("current")
        self.destroy()
        SettingsWindow(self.app, tab, work=new)

    # ------------------------------------------------------------ save
    def save(self):
        self._sync_general()
        names = [t["name"] for t in self.types()]
        if len(set(names)) != len(names):
            messagebox.showerror("تنظیمات", "نام انواع لیبل نباید تکراری باشد.", parent=self)
            return
        try:
            save_config(self.work)
        except OSError as e:
            messagebox.showerror("تنظیمات", "ذخیره ممکن نشد:\n%s" % e, parent=self)
            return
        self.app.cfg = normalize_config(self.work)
        self.app.apply_config()
        self.destroy()


class _Dialog(tk.Toplevel):
    def __init__(self, parent, title):
        super().__init__(parent)
        self.parent = parent
        self.title(title)
        self.configure(bg=P["white"])
        self.transient(parent)
        self.resizable(False, False)
        self.body = ttk.Frame(self, padding=14)
        self.body.pack(fill="both", expand=True)
        self.body.columnconfigure(0, weight=1)
        self.result = None

    def buttons(self, ok_text="تأیید"):
        bb = ttk.Frame(self, padding=(14, 0, 14, 14))
        bb.pack(fill="x")
        ttk.Button(bb, text=ok_text, style="Accent.TButton", command=self.ok).pack(side="right")
        ttk.Button(bb, text="انصراف", command=self.destroy).pack(side="right", padx=8)
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self.ok())

    def row(self, r, label, widget):
        ttk.Label(self.body, text=label).grid(row=r, column=1, sticky="e", padx=(8, 0), pady=4)
        widget.grid(row=r, column=0, sticky="ew", pady=4)

    def show(self):
        self.update_idletasks()
        px, py = self.parent.winfo_rootx(), self.parent.winfo_rooty()
        self.geometry("+%d+%d" % (px + 120, py + 80))
        self.grab_set()
        self.wait_window()

    def ok(self):
        self.destroy()


class SimpleEntryDialog(_Dialog):
    def __init__(self, parent, title, label, value=""):
        super().__init__(parent, title)
        self.var = tk.StringVar(value=value)
        e = ttk.Entry(self.body, textvariable=self.var, width=36, justify="right")
        self.row(0, label, e)
        self.buttons()
        e.focus_set()
        self.show()

    def ok(self):
        self.result = self.var.get()
        self.destroy()


class TypeDialog(_Dialog):
    def __init__(self, sw, t):
        super().__init__(sw, "نوع لیبل" if t else "نوع لیبل جدید")
        self.sw, self.t = sw, t
        d = t or dict(TYPE_FIELDS)
        self.v = {k: tk.StringVar(value=d.get(k, "")) for k in ("name", "folder", "printer", "extra", "shortcut")}
        self.seal = tk.BooleanVar(value=bool(d.get("needs_seal")))
        self.scale = ttk.Combobox(self.body, state="readonly", width=34, values=[n for _, n in SCALES],
                                  justify="right")
        self.scale.set(dict(SCALES).get(d.get("scale") or "fit", SCALES[1][1]))
        self.orient = ttk.Combobox(self.body, state="readonly", width=34, values=[n for _, n in ORIENTS],
                                   justify="right")
        self.orient.set(dict(ORIENTS).get(d.get("orientation") or "", ORIENTS[0][1]))
        pr = ttk.Frame(self.body)
        self.printer = ttk.Combobox(pr, textvariable=self.v["printer"], width=30, values=sw.printers)
        self.printer.pack(side="left", fill="x", expand=True)
        ttk.Button(pr, text="⟳", width=3, command=self._reload_printers).pack(side="left", padx=(4, 0))
        e_name = ttk.Entry(self.body, textvariable=self.v["name"], width=36, justify="right")
        self.row(0, "نام لیبل:", e_name)
        ff = ttk.Frame(self.body)
        ttk.Entry(ff, textvariable=self.v["folder"], width=28).pack(side="left", fill="x", expand=True)
        ttk.Button(ff, text="انتخاب پوشه…", command=self._pick_folder).pack(side="left", padx=(4, 0))
        self.row(1, "پوشه‌ی فایل‌ها:", ff)
        self.row(2, "پرینتر:", pr)
        self.row(3, "مقیاس چاپ:", self.scale)
        self.row(4, "جهت چاپ:", self.orient)
        self.rot = ttk.Combobox(self.body, state="readonly", width=34, values=[n for _, n in ROTATIONS],
                                justify="right")
        try:
            cur_rot = int(d.get("rotation") or 0) % 360
        except (TypeError, ValueError):
            cur_rot = 0
        self.rot.set(dict(ROTATIONS).get(cur_rot, ROTATIONS[0][1]))
        self.row(5, "چرخش لیبل:", self.rot)
        self.row(6, "کلید میانبر تایپ:", ttk.Entry(self.body, textvariable=self.v["shortcut"], width=36))
        self.row(7, "تنظیمات اضافه‌ی چاپ:", ttk.Entry(self.body, textvariable=self.v["extra"], width=36))
        ttk.Checkbutton(self.body, text="با این لیبل، لیبل شفاف پلمپ هم چاپ شود", variable=self.seal).grid(
            row=8, column=0, columnspan=2, sticky="e", pady=6)
        ttk.Label(self.body, text="پوشه: هر پوشه‌ای را با «انتخاب پوشه…» بدهید؛ یا فقط اسم یک زیرپوشه از پوشه‌ی اصلی (مثلاً 50).\n"
                                  "کلید میانبر: عددی که در ستون «نوع لیبل» تایپ می‌کنید تا این نوع انتخاب شود (مثلاً 30).\n"
                                  "چرخش لیبل: اگر لیبل برعکس یا کج چاپ می‌شود، جهت چرخش را عوض کنید و «چاپ تست» بگیرید.\n"
                                  "تنظیمات اضافه (پیشرفته): گزینه‌های SumatraPDF با کاما، مثل  paper=A4  یا  bin=2",
                  foreground=COL_MUTED, font=sw.fonts["small"], justify="right").grid(
            row=9, column=0, columnspan=2, sticky="e")
        self.buttons("ذخیره")
        e_name.focus_set()
        self.show()

    def _pick_folder(self):
        cur = type_folder(self.sw.work, {"folder": self.v["folder"].get()})
        p = filedialog.askdirectory(parent=self, title="پوشه‌ی فایل‌های این لیبل",
                                    initialdir=cur if cur and os.path.isdir(cur) else None)
        if not p:
            return
        p = os.path.normpath(p)
        root = self.sw.work.get("labels_root") or ""
        if root:
            try:
                rel = os.path.relpath(p, os.path.normpath(root))
                if not rel.startswith("..") and not os.path.isabs(rel) and rel != ".":
                    p = rel
            except ValueError:
                pass
        self.v["folder"].set(p)

    def _reload_printers(self):
        self.sw.printers = list_printers()
        self.printer.configure(values=self.sw.printers)

    def ok(self):
        name = self.v["name"].get().strip()
        folder = self.v["folder"].get().strip()
        if not is_abs_folder(folder):
            folder = folder.strip("\\/")
        if not name or not folder:
            messagebox.showerror("نوع لیبل", "نام و پوشه لازم است.", parent=self)
            return
        if re.search(r'[<>"|?*]', folder) or (":" in folder and not is_abs_folder(folder)):
            messagebox.showerror("نوع لیبل", "نام پوشه کاراکتر غیرمجاز دارد.", parent=self)
            return
        other = self.sw.type_by_name(name)
        if other and other is not self.t:
            messagebox.showerror("نوع لیبل", "این نام قبلاً استفاده شده.", parent=self)
            return
        rev_s = {n: k for k, n in SCALES}
        rev_o = {n: k for k, n in ORIENTS}
        t = self.t
        if t is None:
            base = re.sub(r"[^A-Za-z0-9]", "", os.path.basename(folder.rstrip("\\/"))) or "L"
            tid, i = base, 2
            while self.sw.type_by_id(tid):
                tid, i = "%s_%d" % (base, i), i + 1
            t = dict(TYPE_FIELDS, id=tid)
            self.sw.types().append(t)
        t.update(name=name, folder=folder, printer=self.v["printer"].get().strip(),
                 scale=rev_s.get(self.scale.get(), "fit"), orientation=rev_o.get(self.orient.get(), ""),
                 rotation={n: k for k, n in ROTATIONS}.get(self.rot.get(), 0),
                 extra=self.v["extra"].get().strip(), shortcut=normalize_code(self.v["shortcut"].get()),
                 needs_seal=bool(self.seal.get()))
        self.sw.refresh_types(select=t["id"])
        self.destroy()


class FileDialog(_Dialog):
    def __init__(self, sw, code=None, type_id=None):
        super().__init__(sw, "افزودن فایل لیبل")
        self.sw = sw
        self.code = tk.StringVar(value=code or "")
        self.name = tk.StringVar(value=sw.work.get("perfume_names", {}).get(code or "", ""))
        self.path = tk.StringVar()
        self.type = ttk.Combobox(self.body, state="readonly", width=34, justify="right",
                                 values=[t["name"] for t in sw.types()])
        t = sw.type_by_id(type_id) if type_id else None
        if t:
            self.type.set(t["name"])
        e_code = ttk.Entry(self.body, textvariable=self.code, width=36, justify="center")
        self.row(0, "کد عطر:", e_code)
        self.row(1, "نام عطر (اختیاری):", ttk.Entry(self.body, textvariable=self.name, width=36, justify="right"))
        self.row(2, "نوع لیبل:", self.type)
        pf = ttk.Frame(self.body)
        ttk.Entry(pf, textvariable=self.path, width=28).pack(side="left", fill="x", expand=True)
        ttk.Button(pf, text="انتخاب PDF…", command=self.pick).pack(side="left", padx=(4, 0))
        self.row(3, "فایل:", pf)
        self.code.trace_add("write", lambda *a: self._fill_name())
        self.buttons("افزودن")
        e_code.focus_set()
        self.show()

    def _fill_name(self):
        n = self.sw.work.get("perfume_names", {}).get(normalize_code(self.code.get()))
        if n and not self.name.get():
            self.name.set(n)

    def pick(self):
        p = filedialog.askopenfilename(parent=self, filetypes=[("PDF", "*.pdf")])
        if p:
            self.path.set(os.path.normpath(p))
            if not self.code.get().strip():
                self.code.set(leading_code(os.path.splitext(os.path.basename(p))[0]))

    def ok(self):
        code = normalize_code(self.code.get())
        t = self.sw.type_by_name(self.type.get())
        src = self.path.get().strip()
        if not code or not re.fullmatch(r"[A-Z0-9]+", code):
            messagebox.showerror("افزودن فایل", "کد عطر معتبر نیست (فقط عدد/حروف انگلیسی).", parent=self)
            return
        if not t:
            messagebox.showerror("افزودن فایل", "نوع لیبل را انتخاب کنید.", parent=self)
            return
        if not src or not os.path.isfile(src):
            messagebox.showerror("افزودن فایل", "فایل PDF را انتخاب کنید.", parent=self)
            return
        try:
            copied = self.sw.copy_label(src, code, t)
        except OSError as e:
            messagebox.showerror("افزودن فایل", "کپی ممکن نشد:\n%s" % e, parent=self)
            return
        if not copied:
            return
        if self.name.get().strip():
            self.sw.set_name(code, self.name.get())
        self.sw.refresh_files()
        self.sw.app.refresh_now()
        self.destroy()


class BulkDialog(_Dialog):
    def __init__(self, sw):
        super().__init__(sw, "افزودن چند فایل یکجا")
        self.sw = sw
        self.files = []
        self.type = ttk.Combobox(self.body, state="readonly", width=34, justify="right",
                                 values=[t["name"] for t in sw.types()])
        self.row(0, "نوع لیبل:", self.type)
        ttk.Button(self.body, text="انتخاب فایل‌های PDF…", command=self.pick).grid(
            row=1, column=0, columnspan=2, sticky="e", pady=4)
        self.lst = tk.Listbox(self.body, height=12, width=60, justify="right")
        self.lst.grid(row=2, column=0, columnspan=2, sticky="ew")
        ttk.Label(self.body, text="کد هر عطر از ابتدای اسم فایل برداشته می‌شود (مثلاً «245 Baccarat.pdf» ← 245).",
                  foreground=COL_MUTED, font=sw.fonts["small"]).grid(row=3, column=0, columnspan=2, sticky="e", pady=4)
        self.buttons("افزودن همه")
        self.show()

    def pick(self):
        ps = filedialog.askopenfilenames(parent=self, filetypes=[("PDF", "*.pdf")])
        if ps:
            self.files = []
            self.lst.delete(0, "end")
            for p in ps:
                code = leading_code(os.path.splitext(os.path.basename(p))[0])
                self.files.append((code, p))
                self.lst.insert("end", "%s   ←   %s" % (code or "⚠ بدون کد", os.path.basename(p)))

    def ok(self):
        t = self.sw.type_by_name(self.type.get())
        if not t:
            messagebox.showerror("افزودن", "نوع لیبل را انتخاب کنید.", parent=self)
            return
        good = [(c, p) for c, p in self.files if c]
        if not good:
            messagebox.showerror("افزودن", "فایلی با کد معتبر انتخاب نشده.", parent=self)
            return
        folder = type_folder(self.sw.work, t)
        items = scan_folder(folder) or []
        clash = [c for c, _ in good if find_in_items(items, c)[0]]
        overwrite = False
        if clash:
            ans = messagebox.askyesnocancel(
                "افزودن", "برای این کدها از قبل فایل هست: %s\n\nجایگزین شوند؟\n"
                          "(بله = جایگزین، خیر = از آن‌ها رد شو)" % "، ".join(clash[:20]), parent=self)
            if ans is None:
                return
            overwrite = ans
        n = 0
        for c, p in good:
            try:
                if self.sw.copy_label(p, c, t, overwrite=overwrite):
                    n += 1
            except OSError:
                pass
        messagebox.showinfo("افزودن", "%d فایل اضافه شد." % n, parent=self)
        self.sw.refresh_files()
        self.sw.app.refresh_now()
        self.destroy()


class ExcelImportDialog(_Dialog):
    """Import perfume code -> name pairs from an Excel / CSV file."""

    def __init__(self, sw):
        super().__init__(sw, "وارد کردن نام عطرها از اکسل")
        self.sw = sw
        self.rows = []
        self.path = tk.StringVar()
        self.header = tk.BooleanVar(value=True)
        self.mode = tk.StringVar(value="merge")
        pf = ttk.Frame(self.body)
        ttk.Entry(pf, textvariable=self.path, width=40).pack(side="left", fill="x", expand=True)
        ttk.Button(pf, text="انتخاب فایل…", command=self.pick).pack(side="left", padx=(4, 0))
        self.row(0, "فایل اکسل:", pf)
        self.sheet = ttk.Combobox(self.body, state="readonly", width=40, justify="right")
        self.sheet.bind("<<ComboboxSelected>>", lambda e: self.load(self.sheet.get()))
        self.row(1, "شیت:", self.sheet)
        self.code_col = ttk.Combobox(self.body, state="readonly", width=40, justify="right")
        self.name_col = ttk.Combobox(self.body, state="readonly", width=40, justify="right")
        for c in (self.code_col, self.name_col):
            c.bind("<<ComboboxSelected>>", lambda e: self.preview())
        self.row(2, "ستون کد عطر:", self.code_col)
        self.row(3, "ستون نام عطر:", self.name_col)
        ttk.Checkbutton(self.body, text="ردیف اول عنوان ستون‌هاست (وارد نشود)", variable=self.header,
                        command=self.preview).grid(row=4, column=0, columnspan=2, sticky="e", pady=2)
        mf = ttk.Frame(self.body)
        ttk.Radiobutton(mf, text="اضافه شود و نام‌های موجود به‌روز شوند", value="merge",
                        variable=self.mode).pack(anchor="e")
        ttk.Radiobutton(mf, text="کل لیست قبلی پاک و با این فایل جایگزین شود", value="replace",
                        variable=self.mode).pack(anchor="e")
        self.row(5, "روش:", mf)
        ttk.Label(self.body, text="پیش‌نمایش:", style="Head.TLabel").grid(row=6, column=1, sticky="ne", pady=(8, 0))
        self.lst = tk.Listbox(self.body, height=10, width=56, justify="right")
        self.lst.grid(row=6, column=0, sticky="ew", pady=(8, 0))
        self.info = ttk.Label(self.body, text="یک فایل xlsx ،xls یا csv انتخاب کنید که یک ستون کد و یک ستون نام عطر دارد.",
                              foreground=COL_MUTED, font=sw.fonts["small"])
        self.info.grid(row=7, column=0, columnspan=2, sticky="e", pady=4)
        self.buttons("وارد کردن")
        self.after(100, self.pick)
        self.show()

    def pick(self):
        p = filedialog.askopenfilename(parent=self, title="فایل اکسل نام عطرها",
                                       filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.xls *.csv"), ("All", "*.*")])
        if p:
            self.path.set(os.path.normpath(p))
            self.load(None)

    def load(self, sheet):
        try:
            names, cur, rows = read_table(self.path.get(), sheet)
        except Exception as e:
            messagebox.showerror("اکسل", "خواندن فایل ممکن نشد:\n%s" % e, parent=self)
            return
        self.rows = rows
        self.sheet.configure(values=names)
        self.sheet.set(cur)
        width = max((len(r) for r in rows[:200]), default=0)
        head = rows[0] if rows else []
        self.col_names = ["ستون %s%s" % (col_letter(i), ("  —  " + head[i]) if i < len(head) and head[i] else "")
                          for i in range(width)]
        self.code_col.configure(values=self.col_names)
        self.name_col.configure(values=self.col_names)
        if not rows:
            self.info.configure(text="این شیت خالی است.", foreground=COL_ERR)
            self.lst.delete(0, "end")
            return
        has_h, cc, nc = guess_columns(rows)
        self.header.set(has_h)
        self.code_col.current(cc)
        self.name_col.current(nc)
        self.preview()

    def pairs(self):
        cc, nc = self.code_col.current(), self.name_col.current()
        if cc < 0 or nc < 0:
            return [], 0
        out, bad = [], 0
        for r in (self.rows[1:] if self.header.get() else self.rows):
            code = normalize_code(r[cc] if cc < len(r) else "")
            name = (r[nc] if nc < len(r) else "").strip()
            if not code and not name:
                continue
            if not re.fullmatch(r"[A-Z0-9]+", code) or not name:
                bad += 1
                continue
            out.append((code, name))
        return out, bad

    def preview(self):
        pairs, bad = self.pairs()
        self.lst.delete(0, "end")
        for code, name in pairs[:200]:
            self.lst.insert("end", "%s   ←   %s" % (name, code))
        msg = "%d عطر پیدا شد" % len(pairs)
        if bad:
            msg += "  —  %d ردیف بدون کد یا نام معتبر نادیده گرفته می‌شود" % bad
        self.info.configure(text=msg, foreground=COL_OK if pairs else COL_ERR)

    def ok(self):
        pairs, _ = self.pairs()
        if not pairs:
            messagebox.showerror("اکسل", "هیچ کد و نامی برای وارد کردن پیدا نشد. ستون‌ها را بررسی کنید.", parent=self)
            return
        names = {} if self.mode.get() == "replace" else dict(self.sw.work.get("perfume_names", {}))
        if self.mode.get() == "replace" and not messagebox.askyesno(
                "اکسل", "لیست فعلی نام‌ها کامل پاک و با %d نام جدید جایگزین شود؟" % len(pairs), parent=self):
            return
        for code, name in pairs:
            names[code] = name
        self.sw.work["perfume_names"] = names
        self.sw.app.cfg["perfume_names"] = copy.deepcopy(names)
        save_config(self.sw.app.cfg)
        self.sw.app.refresh_now()
        self.sw.refresh_files()
        messagebox.showinfo("اکسل", "%d نام عطر وارد شد." % len(pairs), parent=self)
        self.destroy()


class RecentOrdersDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.orders = load_recent()
        self.title("سفارش‌های اخیر")
        self.configure(bg=P["white"])
        self.geometry("880x560")
        self.transient(app)
        F = app.fonts
        top = ttk.Frame(self, padding=(14, 12, 14, 4))
        top.pack(fill="x")
        ttk.Label(top, text="%d سفارش آخری که چاپ شده‌اند" % RECENT_MAX, style="CardTitle.TLabel").pack(anchor="e")
        ttk.Label(top, text="یک سفارش را انتخاب کنید؛ می‌توانید همان را دوباره چاپ کنید یا به فرم برگردانید تا "
                            "تغییرش دهید.", style="Muted.TLabel").pack(anchor="e")
        body = ttk.Frame(self, padding=(14, 6))
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)
        self.otree = ttk.Treeview(body, columns=("summary", "count", "time"), show="headings", height=5,
                                  selectmode="browse")
        for c, h, w, st in (("summary", "سفارش", 520, True), ("count", "تعداد لیبل", 90, False),
                            ("time", "زمان", 140, False)):
            self.otree.heading(c, text=h, anchor="e")
            self.otree.column(c, width=w, anchor="e" if c != "count" else "center", stretch=st)
        self.otree.grid(row=0, column=0, sticky="ew")
        self.otree.bind("<<TreeviewSelect>>", lambda e: self.show_detail())
        self.otree.bind("<Double-1>", lambda e: self.reprint())
        self.dtree = ttk.Treeview(body, columns=("state", "file", "copies", "label"), show="headings",
                                  selectmode="none")
        for c, h, w in (("state", "", 50), ("file", "فایل", 300), ("copies", "تعداد", 60), ("label", "لیبل", 300)):
            self.dtree.heading(c, text=h, anchor="e")
            self.dtree.column(c, width=w, anchor="e" if c != "copies" else "center", stretch=c in ("file", "label"))
        self.dtree.tag_configure("fail", foreground=COL_ERR)
        self.dtree.grid(row=1, column=0, sticky="nsew", pady=(10, 0))
        for i, o in enumerate(self.orders):
            labels = o.get("labels", [])
            parts = []
            for r in o.get("rows", []):
                tname = next((t["name"] for t in app.cfg["label_types"] if t["id"] == r[1]), r[1])
                parts.append("%s %s%s" % (r[0], short_type_name(tname), (" ×%s" % r[2]) if str(r[2]) not in ("", "1") else ""))
            if o.get("testers"):
                parts.append("تستر " + " ".join(o["testers"]))
            self.otree.insert("", "end", iid=str(i), values=("،  ".join(parts),
                              sum(l.get("copies", 1) for l in labels if l.get("ok", True)), o.get("time", "")))
        bb = ttk.Frame(self, padding=(14, 8, 14, 14))
        bb.pack(fill="x")
        ttk.Button(bb, text="چاپ دوباره", style="Accent.TButton", command=self.reprint).pack(side="right")
        ttk.Button(bb, text="بارگذاری در فرم (برای ویرایش)", command=self.load).pack(side="right", padx=8)
        ttk.Button(bb, text="بستن", command=self.destroy).pack(side="left")
        if self.orders:
            self.otree.selection_set("0")
        else:
            ttk.Label(body, text="هنوز سفارشی چاپ نشده است.", style="Head.TLabel").grid(row=0, column=0)
        self.grab_set()

    def selected(self):
        s = self.otree.selection()
        return self.orders[int(s[0])] if s else None

    def show_detail(self):
        o = self.selected()
        self.dtree.delete(*self.dtree.get_children())
        if not o:
            return
        for l in o.get("labels", []):
            nm = (" (%s)" % l["name"]) if l.get("name") else ""
            self.dtree.insert("", "end", values=("✓" if l.get("ok", True) else "✗", l.get("file", ""),
                                                 l.get("copies", 1), "%s  %s%s" % (l["code"], l["type_name"], nm)),
                              tags=() if l.get("ok", True) else ("fail",))

    def reprint(self):
        o = self.selected()
        if not o:
            return
        if not messagebox.askyesno("چاپ دوباره", "سفارش %s دوباره چاپ شود؟\n(فرم فعلی با این سفارش جایگزین می‌شود)"
                                   % o.get("time", ""), parent=self):
            return
        self.destroy()
        self.app.load_order(o, then_print=True)

    def load(self):
        o = self.selected()
        if o:
            self.destroy()
            self.app.load_order(o)


class FileSearchDialog(tk.Toplevel):
    """Search a label type's folder by name or code and pick one file by hand."""

    def __init__(self, app, type_id, code, current=None):
        super().__init__(app)
        self.app, self.result = app, None
        t = next((t for t in app.cfg["label_types"] if t["id"] == type_id), {"name": type_id})
        self.pool = getattr(app, "type_lists", {}).get(type_id, [])
        self.title("انتخاب دستی فایل")
        self.configure(bg=P["white"])
        self.transient(app)
        F = app.fonts
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(2, weight=1)
        name = app.name_by_code.get(code, "")
        ttk.Label(body, text="فایل «%s» برای کد %s%s" % (t["name"], code, ("  (%s)" % name) if name else ""),
                  style="CardTitle.TLabel").grid(row=0, column=0, columnspan=2, sticky="e")
        if current:
            ttk.Label(body, text="فایل فعلی: " + os.path.basename(current), style="Muted.TLabel").grid(
                row=0, column=0, sticky="w")
        line = ttk.Frame(body)
        line.grid(row=1, column=0, columnspan=2, sticky="ew", pady=8)
        ttk.Label(line, text="جستجو (اسم یا کد):").pack(side="right")
        self.q = tk.StringVar(value=name or code)
        e = ttk.Entry(line, textvariable=self.q, width=40, justify="right", font=F["code"])
        e.pack(side="right", padx=8, fill="x", expand=True)
        self.tv = ttk.Treeview(body, columns=("file", "code"), show="headings", selectmode="browse", height=12)
        self.tv.heading("file", text="فایل", anchor="e")
        self.tv.heading("code", text="کد", anchor="center")
        self.tv.column("file", width=480, anchor="e")
        self.tv.column("code", width=70, anchor="center", stretch=False)
        self.tv.grid(row=2, column=0, sticky="nsew")
        ys = ttk.Scrollbar(body, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=ys.set)
        ys.grid(row=2, column=1, sticky="ns")
        self.tv.bind("<Double-1>", lambda ev: self.ok())
        self.remember = tk.BooleanVar(value=True)
        bl = ttk.Frame(body)
        bl.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        ttk.Checkbutton(bl, text="برای این کد همیشه همین فایل استفاده شود", variable=self.remember).pack(side="right")
        ttk.Button(bl, text="باز کردن فایل برای دیدن", style="Small.TButton", command=self.preview).pack(side="left")
        self.info = ttk.Label(body, text="", style="Muted.TLabel")
        self.info.grid(row=4, column=0, columnspan=2, sticky="e")
        bb = ttk.Frame(self, padding=(14, 0, 14, 14))
        bb.pack(fill="x")
        ttk.Button(bb, text="استفاده از این فایل", style="Accent.TButton", command=self.ok).pack(side="right")
        ttk.Button(bb, text="انصراف", command=self.destroy).pack(side="right", padx=8)
        self._after = None
        self.q.trace_add("write", lambda *a: self._schedule())
        e.bind("<Down>", lambda ev: self._move(1))
        e.bind("<Up>", lambda ev: self._move(-1))
        e.bind("<Return>", lambda ev: self.ok())
        self.bind("<Escape>", lambda ev: self.destroy())
        self.fill()
        self.geometry("+%d+%d" % (app.winfo_rootx() + 160, app.winfo_rooty() + 90))
        e.focus_set()
        e.select_range(0, "end")
        self.grab_set()
        self.wait_window()

    def _schedule(self):
        if self._after:
            self.after_cancel(self._after)
        self._after = self.after(120, self.fill)

    def fill(self):
        self._after = None
        q = self.q.get().strip()
        scored = search_names(self.pool, q, limit=60, with_scores=True) if q else []
        self.res = [e for _, e in scored]
        sure = bool(scored) and scored[0][0] < 5
        self.tv.delete(*self.tv.get_children())
        for i, e in enumerate(self.res):
            self.tv.insert("", "end", iid=str(i), values=(os.path.basename(e.path), e.code))
        if sure:
            self.tv.selection_set("0")
            self.info.configure(text="%d فایل پیدا شد" % len(self.res), foreground=P["muted"])
        elif self.res:
            self.info.configure(text="فایل مطمئنی پیدا نشد؛ این‌ها فقط شبیه‌اند — با دقت انتخاب کنید یا اسم دیگری بزنید.",
                                foreground=P["amb"])
        else:
            self.info.configure(text="چیزی پیدا نشد؛ بخشی از اسم یا کد را امتحان کنید.", foreground=P["amb"])

    def _move(self, d):
        cur = self.tv.selection()
        i = max(0, min(len(self.res) - 1, (int(cur[0]) if cur else -1) + d))
        if self.res:
            self.tv.selection_set(str(i))
            self.tv.see(str(i))
        return "break"

    def preview(self):
        cur = self.tv.selection()
        if cur:
            open_path(self.res[int(cur[0])].path)

    def ok(self):
        cur = self.tv.selection()
        if not cur:
            return
        self.result = (self.res[int(cur[0])].path, bool(self.remember.get()))
        self.destroy()


class PickFileDialog(_Dialog):
    """Several label files match one code: the user picks the right one."""

    def __init__(self, app, amb, perfume_name=""):
        super().__init__(app, "انتخاب فایل لیبل")
        self.amb = amb
        self.cands = amb["candidates"]
        F = app.fonts
        title = "برای کد %s%s در «%s» چند فایل پیدا شد. کدام چاپ شود؟" % (
            amb["code"], (" (%s)" % perfume_name) if perfume_name else "", amb["type_name"])
        ttk.Label(self.body, text=title, style="Head.TLabel", wraplength=520, justify="right").grid(
            row=0, column=0, columnspan=2, sticky="e", pady=(0, 8))
        self.lb = tk.Listbox(self.body, height=min(10, max(3, len(self.cands))), width=64, font=F["base"],
                             justify="right", activestyle="none", selectbackground=P["copper"],
                             selectforeground=P["white"], relief="solid", borderwidth=1,
                             highlightthickness=0)
        for c in self.cands:
            try:
                when = datetime.datetime.fromtimestamp(os.path.getmtime(c)).strftime("%Y-%m-%d")
            except OSError:
                when = ""
            self.lb.insert("end", "%s      (%s)" % (os.path.basename(c), when))
        newest = max(range(len(self.cands)), key=lambda i: os.path.getmtime(self.cands[i])
                     if os.path.exists(self.cands[i]) else 0)
        self.lb.selection_set(newest)
        self.lb.grid(row=1, column=0, columnspan=2, sticky="ew")
        self.lb.bind("<Double-1>", lambda e: self.ok())
        self.remember = tk.BooleanVar(value=True)
        ttk.Checkbutton(self.body, text="این انتخاب یادم بماند (دفعه‌ی بعد نپرسد)", variable=self.remember).grid(
            row=2, column=0, columnspan=2, sticky="e", pady=(8, 0))
        ttk.Button(self.body, text="باز کردن فایل برای دیدن", style="Small.TButton",
                   command=self.preview).grid(row=2, column=0, sticky="w", pady=(8, 0))
        ttk.Label(self.body, text="نکته: با «مرتب‌سازی نام فایل‌ها» در تنظیمات می‌توانید تکراری‌ها را مرتب کنید.",
                  style="Muted.TLabel").grid(row=3, column=0, columnspan=2, sticky="e", pady=(6, 0))
        self.buttons("چاپ همین فایل")
        self.lb.focus_set()
        self.show()

    def preview(self):
        sel = self.lb.curselection()
        if sel:
            open_path(self.cands[sel[0]])

    def ok(self):
        sel = self.lb.curselection()
        if not sel:
            return
        self.result = (self.cands[sel[0]], bool(self.remember.get()))
        self.destroy()


# --------------------------------------------------------------------------- file-name tidy-up
DUP_FOLDER = "_تکراری"
RENAME_LOG_DIR = os.path.join(config_dir(), "rename_logs")


def plan_folder_renames(folder, keepers=None):
    """Build a rename plan for one folder. keepers: {code: filename to keep} for duplicate codes.
    Returns list of dict(folder, old, new, kind, code, mtime); kind is one of
    ok / rename / keep / move (duplicate moved to _تکراری) / nocode / conflict."""
    keepers = keepers or {}
    try:
        names = [n for n in os.listdir(folder)
                 if n.lower().endswith(".pdf") and os.path.isfile(os.path.join(folder, n))]
    except OSError:
        return []
    groups, rows = {}, []
    for n in names:
        code, name = parse_label_name(n[:-4])
        mtime = 0
        try:
            mtime = os.path.getmtime(os.path.join(folder, n))
        except OSError:
            pass
        if not code:
            rows.append(dict(folder=folder, old=n, new="", kind="nocode", code="", mtime=mtime))
            continue
        groups.setdefault(code, []).append((n, name, mtime))
    taken = {n.lower() for n in names}
    for code, items in groups.items():
        dup = len(items) > 1
        if not dup:
            keep = items[0][0]
        else:
            keep = keepers.get(code)
            if keep not in [i[0] for i in items]:
                if not _similar_names([i[1] for i in items]):
                    # different perfumes share this code: a person has to decide
                    for n, name, mtime in items:
                        rows.append(dict(folder=folder, old=n, new="", kind="dupconflict", code=code,
                                         mtime=mtime, dup=True))
                    continue
                keep = max(items, key=lambda i: i[2])[0]      # newest file by default
            # use a clean name: drop "2"/"(2)" copy markers; borrow a real name if the kept file has none
            bases = [_strip_version(i[1]) for i in items]
            best = max(bases, key=len) if bases else ""
        for n, name, mtime in items:
            if dup and n == keep:
                name = _strip_version(name) or best
            if n != keep:
                rows.append(dict(folder=folder, old=n, new=os.path.join(DUP_FOLDER, n), kind="move",
                                 code=code, mtime=mtime))
                continue
            new = standard_label_name(code, name)
            if new == n:
                kind = "ok" if len(items) == 1 else "keep"
            elif new.lower() in taken and new.lower() != n.lower() and \
                    new.lower() not in {i[0].lower() for i in items}:
                kind = "conflict"
            else:
                kind = "rename" if len(items) == 1 else "keep"
            rows.append(dict(folder=folder, old=n, new=new if new != n else "", kind=kind, code=code,
                             mtime=mtime, dup=dup))
    rows.sort(key=lambda r: (code_sort_key(r["code"]) if r["code"] else (2, 0, r["old"]), r["old"]))
    return rows


def apply_renames(rows):
    """Perform renames/moves. Returns (done list of (old_path, new_path), errors)."""
    done, errors = [], []
    for r in sorted(rows, key=lambda r: r["kind"] != "move"):   # move duplicates away first
        if r["kind"] not in ("rename", "keep", "move") or not r["new"]:
            continue
        src = os.path.join(r["folder"], r["old"])
        dst = os.path.join(r["folder"], r["new"])
        try:
            if r["kind"] == "move":
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                if os.path.exists(dst):
                    base, ext = os.path.splitext(dst)
                    i = 2
                    while os.path.exists("%s (%d)%s" % (base, i, ext)):
                        i += 1
                    dst = "%s (%d)%s" % (base, i, ext)
            elif os.path.exists(dst) and os.path.normcase(os.path.abspath(dst)) != os.path.normcase(os.path.abspath(src)):
                raise OSError("فایلی با نام جدید از قبل وجود دارد")
            os.rename(src, dst)
            done.append((src, dst))
        except OSError as e:
            errors.append("%s: %s" % (r["old"], e))
    if done:
        os.makedirs(RENAME_LOG_DIR, exist_ok=True)
        path = os.path.join(RENAME_LOG_DIR, datetime.datetime.now().strftime("rename_%Y%m%d_%H%M%S.csv"))
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["old_path", "new_path"])
            w.writerows(done)
    return done, errors


def last_rename_log():
    try:
        logs = sorted(n for n in os.listdir(RENAME_LOG_DIR) if n.endswith(".csv") and not n.endswith("_undone.csv"))
    except OSError:
        return None
    return os.path.join(RENAME_LOG_DIR, logs[-1]) if logs else None


def undo_renames(log_path):
    with open(log_path, newline="", encoding="utf-8-sig") as f:
        pairs = list(csv.reader(f))[1:]
    ok, errors = 0, []
    for old, new in reversed(pairs):
        try:
            if os.path.exists(old):
                raise OSError("فایل اصلی دوباره ساخته شده")
            os.rename(new, old)
            ok += 1
        except OSError as e:
            errors.append("%s: %s" % (os.path.basename(new), e))
    os.replace(log_path, log_path[:-4] + "_undone.csv")
    return ok, errors


class RenameDialog(tk.Toplevel):
    KIND_TEXT = {"ok": "درست است", "rename": "تغییر نام", "keep": "تکراری — نگه داشته می‌شود",
                 "move": "تکراری — به پوشه‌ی _تکراری", "nocode": "بدون کد — دستی اصلاح شود",
                 "conflict": "نام جدید تکراری است — دستی",
                 "dupconflict": "کد مشترک بین عطرهای مختلف — انتخاب کنید"}

    def __init__(self, sw):
        super().__init__(sw)
        self.sw = sw
        self.title("مرتب‌سازی نام فایل‌ها")
        self.configure(bg=P["white"])
        self.geometry("1080x%d" % max(500, min(660, self.winfo_screenheight() - 110)))
        self.transient(sw)
        self.keepers = {}
        self.rows = []
        self.move_dups = tk.BooleanVar(value=True)
        self.filter = tk.StringVar(value="همه‌ی موارد نیازمند تغییر")
        top = ttk.Frame(self, padding=(14, 12, 14, 6))
        top.pack(fill="x")
        ttk.Label(top, text="همه‌ی فایل‌ها به شکل استاندارد «کد - نام عطر.pdf» درمی‌آیند؛ مثلاً «245 - Sadonaso.pdf». "
                            "فایلی حذف نمی‌شود.", style="Head.TLabel").pack(anchor="e")
        ttk.Label(top, text="اگر برای یک کد چند فایل هست، جدیدترین نگه داشته می‌شود و بقیه به زیرپوشه‌ی «_تکراری» "
                            "می‌روند. برای انتخاب فایل دیگر، روی آن دوبار کلیک کنید.", style="Muted.TLabel").pack(anchor="e")
        bar = ttk.Frame(self, padding=(14, 4))
        bar.pack(fill="x")
        ttk.Label(bar, text="نمایش:").pack(side="right")
        cb = ttk.Combobox(bar, textvariable=self.filter, state="readonly", width=28, justify="right",
                          values=["همه‌ی موارد نیازمند تغییر", "فقط تکراری‌ها", "فقط بدون کد", "همه‌ی فایل‌ها"])
        cb.pack(side="right", padx=6)
        cb.bind("<<ComboboxSelected>>", lambda e: self.fill())
        ttk.Checkbutton(bar, text="تکراری‌ها به زیرپوشه‌ی _تکراری منتقل شوند", variable=self.move_dups,
                        command=self.fill).pack(side="right", padx=16)
        ttk.Button(bar, text="بازگرداندن آخرین تغییر نام", command=self.undo, style="Small.TButton").pack(side="left")
        wrap = ttk.Frame(self, padding=(14, 4))
        wrap.pack(fill="both", expand=True)
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)
        cols = ("kind", "new", "old", "label")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="browse")
        for c, h, w in (("kind", "اقدام", 270), ("new", "نام جدید", 290), ("old", "نام فعلی", 290),
                        ("label", "نوع لیبل", 110)):
            self.tree.heading(c, text=h, anchor="e")
            self.tree.column(c, width=w, anchor="e", stretch=c in ("new", "old"))
        for k, bg, fg in (("rename", P["white"], P["text"]), ("keep", P["cream"], P["brown"]),
                          ("move", P["cream2"], P["muted"]), ("nocode", BG_ERR, COL_ERR),
                          ("conflict", BG_ERR, COL_ERR), ("dupconflict", BG_ERR, COL_ERR),
                          ("ok", P["white"], P["muted"])):
            self.tree.tag_configure(k, background=bg, foreground=fg)
        ys = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ys.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<Double-1>", self.choose_keeper)
        bottom = ttk.Frame(self, padding=(14, 8, 14, 14))
        bottom.pack(fill="x")
        self.apply_btn = ttk.Button(bottom, text="اعمال تغییرات", style="Accent.TButton", command=self.apply)
        self.apply_btn.pack(side="right")
        ttk.Button(bottom, text="بستن", command=self.destroy).pack(side="right", padx=8)
        self.summary = ttk.Label(bottom, text="", style="Muted.TLabel")
        self.summary.pack(side="left")
        self.scan()
        self.grab_set()

    def folders(self):
        seen, out = set(), []
        for t in self.sw.types():
            f = type_folder(self.sw.work, t)
            key = os.path.normcase(os.path.abspath(f)) if f else ""
            if f and os.path.isdir(f) and key not in seen:
                seen.add(key)
                out.append((t["name"], f))
        return out

    def scan(self):
        self.rows = []
        for tname, folder in self.folders():
            for r in plan_folder_renames(folder, self.keepers.get(folder)):
                r["label"] = tname
                self.rows.append(r)
        self.fill()

    def effective(self, r):
        if not self.move_dups.get() and (r["kind"] == "move" or r.get("dup")):
            return "skip"
        return r["kind"]

    def fill(self):
        self.tree.delete(*self.tree.get_children())
        f = self.filter.get()
        counts = {}
        for i, r in enumerate(self.rows):
            k = self.effective(r)
            counts[k] = counts.get(k, 0) + 1
            if f == "فقط تکراری‌ها" and r["kind"] not in ("keep", "move", "dupconflict"):
                continue
            if f == "فقط بدون کد" and k != "nocode":
                continue
            if f == "همه‌ی موارد نیازمند تغییر" and k in ("ok", "skip"):
                continue
            text = "تکراری — بدون تغییر" if k == "skip" else self.KIND_TEXT.get(k, k)
            self.tree.insert("", "end", iid=str(i), values=(text, r["new"], r["old"], r["label"]),
                             tags=(k if k != "skip" else "ok",))
        self.counts = counts
        self.summary.configure(text="تغییر نام: %d   |   تکراری منتقل‌شونده: %d   |   بدون کد: %d   |   درست: %d" % (
            counts.get("rename", 0) + counts.get("keep", 0), counts.get("move", 0),
            counts.get("nocode", 0) + counts.get("conflict", 0), counts.get("ok", 0)) +
            ("   |   کد مشترک بین دو عطر: %d" % counts.get("dupconflict", 0) if counts.get("dupconflict") else ""))

    def choose_keeper(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        r = self.rows[int(iid)]
        if r["kind"] not in ("move", "keep", "dupconflict"):
            return
        self.keepers.setdefault(r["folder"], {})[r["code"]] = r["old"]
        self.scan()

    def apply(self):
        todo = [r for r in self.rows if self.effective(r) in ("rename", "keep", "move") and r["new"]]
        if not todo:
            messagebox.showinfo("مرتب‌سازی", "تغییری لازم نیست.", parent=self)
            return
        if not messagebox.askyesno("مرتب‌سازی", "%d فایل تغییر نام داده یا جابه‌جا می‌شود.\n"
                                   "(بعداً با «بازگرداندن آخرین تغییر نام» قابل برگشت است)\n\nادامه می‌دهید؟"
                                   % len(todo), parent=self):
            return
        self.config(cursor="watch")
        self.update()
        done, errors = apply_renames(todo)
        self.config(cursor="")
        msg = "%d فایل اصلاح شد." % len(done)
        if errors:
            msg += "\n\n%d خطا:\n%s" % (len(errors), "\n".join(errors[:12]))
        messagebox.showinfo("مرتب‌سازی", msg, parent=self)
        self.keepers = {}
        self.scan()
        self.sw.refresh_files()
        self.sw.app.refresh_now()

    def undo(self):
        log = last_rename_log()
        if not log:
            messagebox.showinfo("بازگرداندن", "تغییر نامی برای برگرداندن پیدا نشد.", parent=self)
            return
        if not messagebox.askyesno("بازگرداندن", "آخرین مرتب‌سازی (%s) برگردانده شود؟" % os.path.basename(log),
                                   parent=self):
            return
        ok, errors = undo_renames(log)
        msg = "%d فایل به نام قبلی برگشت." % ok
        if errors:
            msg += "\n\n%d خطا:\n%s" % (len(errors), "\n".join(errors[:12]))
        messagebox.showinfo("بازگرداندن", msg, parent=self)
        self.scan()
        self.sw.refresh_files()
        self.sw.app.refresh_now()


# --------------------------------------------------------------------------- batch printing from the site's order PDF
def parse_order_pdf(path):
    """Read the site's order export. Returns (items, barcode_count). Each item:
    code, qty, volume, body, english, text (product line).
    Rows are read from pypdf's layout text (one table row after another, Persian digits allowed);
    the older plain-text reading is the fallback."""
    from pypdf import PdfReader
    reader = PdfReader(path)
    items = _layout_items(reader)
    n = sum(1 for _ in _barcodes(reader))
    if items and len(items) >= n:
        return items, n
    old, n2 = _plain_items(reader)
    return (items if len(items) >= len(old) else old), max(n, n2)


def _barcodes(reader):
    import unicodedata
    for pg in reader.pages:
        t = unicodedata.normalize("NFKC", pg.extract_text() or "")
        for _ in re.finditer("بارکد", t):
            yield 1


def _layout_items(reader):
    import unicodedata
    out = []
    for pg in reader.pages:
        try:
            t = pg.extract_text(extraction_mode="layout") or ""
        except Exception:
            continue
        t = unicodedata.normalize("NFKC", t).replace("\u200c", " ").translate(_DIGITS)
        chunk = []
        for line in t.splitlines():
            m = re.search(r"([0-9]+)\s*:\s*(?:دکراب|بارکد)|(?:بارکد|دکراب)\s*:\s*([0-9]+)", line)
            if not m:
                if line.strip():
                    chunk.append(line)
                continue
            code = m.group(1) or m.group(2)
            rest = line[:m.start()] + " " + line[m.end():]
            if rest.strip():
                chunk.append(rest)
            body_txt = "\n".join(chunk)
            chunk = []
            # the quantity is the first number on the row's first line (left column)
            qty = 1
            for l in body_txt.splitlines():
                mq = re.match(r"\s*([0-9]+)\s{2,}\S", l)
                if mq:
                    qty = int(mq.group(1))
                    break
            v = (re.search(r"-\s*([0-9]+)\s*-\s*ml\b", body_txt, re.I) or
                 re.search(r"body[\s-]*(?:splash|cologne)[\s-]*([0-9]+)", body_txt, re.I) or
                 re.search(r"(?<![0-9])([0-9]{2,3})\s*ml\b", body_txt, re.I) or
                 re.search(r"\bml\s*([0-9]{2,3})(?![0-9])", body_txt, re.I))
            body = bool(re.search(r"body|splash|بادی|یداب|کلون|نولک", body_txt, re.I))
            eng = re.search(r"\|\s*([^|\n]*?)\s*-\s*(?:[0-9]+\s*-\s*ml|body[\s-]*(?:splash|cologne))", body_txt, re.I)
            if not eng:
                eng = re.search(r"\|\s*([^|\n]+?)\s*\|", body_txt)
            if not eng:
                eng = re.search(r"([A-Za-z][A-Za-z0-9 '’&.\-]+[A-Za-z0-9])", body_txt)
            english = re.sub(r"\s+[0-9]+\s*$", "", eng.group(1).strip()) if eng else ""
            out.append(dict(code=code, qty=qty, volume=int(v.group(1)) if v else None, english=english,
                            text=english, body=body))
    return out


def _plain_items(reader):
    import unicodedata
    text = "\n".join((pg.extract_text() or "") for pg in reader.pages)
    text = unicodedata.normalize("NFKC", text).replace("\u200c", " ")
    items, pos = [], 0
    for m in re.finditer(r"([0-9]+)\s*:?\s*بارکد\s*:?\s*([0-9]+)?", text):
        chunk = text[pos:m.start()]
        pos = m.end()
        vol = re.search(r"([0-9]+)\s*-\s*ml", chunk, re.I) or re.search(r"ml\s*([0-9]+)", chunk, re.I)
        eng = (re.search(r"\|\s*([^|\n]*?)\s*-\s*[0-9]+\s*-\s*ml", chunk, re.I) or
               re.search(r"\|\s*([^|\n]*?)\s*-\s*body[\s-]*(?:splash|cologne)", chunk, re.I))
        lines = [l.strip() for l in chunk.strip().splitlines() if l.strip()]
        if lines and re.fullmatch(r"[0-9۰-۹٠-٩]+", lines[0]):
            lines = lines[1:]
        items.append(dict(code=m.group(1), qty=int(m.group(2) or 1),
                          volume=int(vol.group(1)) if vol else None,
                          english=eng.group(1).strip() if eng else "",
                          text=re.sub(r"\s+", " ", " ".join(lines)).strip(),
                          body=bool(re.search(r"بادی|body|splash", chunk, re.I))))
    if any(it["volume"] is None for it in items):
        for it, (code, vol, body) in zip_by_code(items, _layout_volumes(reader)):
            if it["volume"] is None and vol:
                it["volume"] = vol
            it["body"] = it["body"] or body
    return items, text.count("بارکد")


def _layout_volumes(reader):
    """[(code, volume, body)] for each order row, from pypdf's layout-mode text."""
    import unicodedata
    out = []
    for pg in reader.pages:
        try:
            t = pg.extract_text(extraction_mode="layout") or ""
        except Exception:
            continue
        t = unicodedata.normalize("NFKC", t).replace("‌", " ").translate(_DIGITS)
        pos = 0
        # in layout mode the Persian word comes out reversed: "333 :دکراب" (= بارکد: 333)
        for m in re.finditer(r"([0-9]+)\s*:\s*(?:دکراب|بارکد)", t):
            chunk = t[pos:m.start()]
            pos = m.end()
            v = (re.search(r"([0-9]+)\s*-\s*ml\b", chunk, re.I) or
                 re.search(r"(?<![0-9])([0-9]{2,3})\s*ml\b", chunk, re.I) or
                 re.search(r"\bml\s*([0-9]{2,3})(?![0-9])", chunk, re.I))
            body = bool(re.search(r"body|splash|بادی|یداب|کلون|نولک", chunk, re.I))
            out.append((m.group(1), int(v.group(1)) if v else None, body))
    return out


def zip_by_code(items, rows):
    """Pair parsed items with layout rows: same position if the codes agree, else first unused row
    with the same code."""
    used = set()
    for i, it in enumerate(items):
        if i < len(rows) and rows[i][0] == it["code"] and i not in used:
            used.add(i)
            yield it, rows[i]
            continue
        for j, r in enumerate(rows):
            if j not in used and r[0] == it["code"]:
                used.add(j)
                yield it, r
                break


def type_for_volume(cfg, volume, body):
    """Pick the label type for a product volume (and body cologne or not)."""
    if not volume:
        return None
    skip = {cfg.get("seal_type"), cfg.get("tester_type")}
    best = None
    for t in cfg["label_types"]:
        if t["id"] in skip:
            continue
        nums = re.findall(r"[0-9]+", (t["name"] + " " + t["id"]).translate(_DIGITS))
        if str(volume) not in nums:
            continue
        is_body = bool(re.search(r"بادی|body|B\d", t["name"] + " " + t["id"], re.I))
        if is_body == body:
            return t
        best = best or t
    return best if not body else None


def name_check(product_names, path, imported=""):
    """Does the label file look like the ordered product? True / False / None (cannot tell)."""
    import difflib
    _, fname = parse_label_name(os.path.basename(path)[:-4]) if path else (None, "")
    # the label file's own name is what matters; the imported name only if the file has none
    own = fname if fname and not fname.isdigit() else ""
    cands = [own] if own else ([imported] if imported and not imported.isdigit() else [])
    if not cands:
        return None
    prod_keys = [norm_search(n) for n in product_names if n]
    prod_skel = [skeleton(n) for n in product_names if n]
    for c in cands:
        words = [norm_search(w) for w in re.split(r"[\s\-_/&.,']+", c)]
        words = [w for w in words if len(w) >= 3 and not w.isdigit()]
        if any(w in k for w in words for k in prod_keys):
            return True
        wsk = [skeleton(w) for w in re.split(r"[\s\-_/&.,']+", c) if len(skeleton(w)) >= 3]
        if any(w in k for w in wsk for k in prod_skel):
            return True
        ck = norm_search(c)
        for k in prod_keys:
            if ck and k and difflib.SequenceMatcher(None, ck, k).ratio() >= 0.6:
                return True
    return False



# --------------------------------------------------------------------------- custom-name labels
CUSTOM_KINDS = (("10", "10"), ("30", "30"), ("50", "50"), ("100", "100"), ("B80", "B80"), ("B150", "B150"))
FAMILY_CHOICES = ["CITRUS", "AROMATIC", "WATER", "GREEN", "FRUITY", "FLORAL", "SOFT FLORAL", "FLORAL ORIENTAL",
                  "SOFT ORIENTAL", "ORIENTAL", "WOODY ORIENTAL", "WOODS", "MOSSY WOODS", "DRY WOODS"]
SEAL_KINDS = (("SEAL2", "پلمپ افقی (جدید)"), ("SEAL", "پلمپ سه‌تایی ۱۰/۳۰/۵۰"), ("SEALC", "پلمپ کلاسیک"))
_PERFUME_DATA = None


def perfume_data():
    """code -> {name, brand, family, top, heart, base} (bundled list of all perfumes)."""
    global _PERFUME_DATA
    if _PERFUME_DATA is None:
        try:
            with open(os.path.join(resource_dir(), "perfumes.json"), "r", encoding="utf-8") as f:
                _PERFUME_DATA = json.load(f)
        except Exception:
            _PERFUME_DATA = {}
    return _PERFUME_DATA


def is_persian(text):
    return any("؀" <= ch <= "ۿ" for ch in text or "")


def custom_kind_for_type(t):
    tid = str(t.get("id", ""))
    for k, tk_id in CUSTOM_KINDS:
        if tid == tk_id:
            return k
    n = (t.get("name") or "").translate(_DIGITS)
    body = "بادی" in n
    for v in ("150", "100", "80", "50", "30", "10"):
        if v in n:
            return {"80": "B80", "150": "B150"}.get(v, v) if body or v in ("80", "150") else v
    return None


def safe_filename(s):
    return re.sub(r'[<>:"/\\|?*]', "", s).strip().rstrip(".") or "label"


class CustomLabelWindow(tk.Toplevel):
    """Make (and print) a label with the customer's own name instead of the perfume name."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.cfg = app.cfg
        self.title("لیبل با نام دلخواه")
        self.configure(bg=P["app"])
        self.transient(app)
        self.resizable(False, False)
        self.busy = False
        self.matches = []
        F = app.fonts
        head = tk.Frame(self, bg=P["white"])
        head.pack(fill="x")
        hi = ttk.Frame(head, padding=(16, 12))
        hi.pack(fill="x")
        ttk.Label(hi, text="لیبل با نام دلخواه مشتری", style="CardTitle.TLabel").pack(side="right")
        tk.Frame(self, bg=P["copper"], height=2).pack(fill="x")
        b = ttk.Frame(self, padding=16)
        b.pack(fill="both", expand=True)
        b.columnconfigure(0, weight=1)
        r = 0

        def row(label, widget, **kw):
            nonlocal r
            ttk.Label(b, text=label).grid(row=r, column=1, sticky="ne", padx=(10, 0), pady=5)
            widget.grid(row=r, column=0, sticky="ew", pady=5, **kw)
            r += 1

        # size
        self.types = [t for t in self.cfg["label_types"] if custom_kind_for_type(t)
                      and t["id"] not in (self.cfg.get("seal_type"), self.cfg.get("tester_type"))]
        self.size_var = tk.StringVar(value=self.types[0]["name"] if self.types else "")
        self.size_cb = ttk.Combobox(b, textvariable=self.size_var, state="readonly", width=34, justify="right",
                                    values=[t["name"] for t in self.types])
        self.size_cb.bind("<<ComboboxSelected>>", lambda e: self.on_size())
        row("حجم:", self.size_cb)
        # perfume
        pf = ttk.Frame(b)
        self.q_var = tk.StringVar()
        self.q_entry = ttk.Entry(pf, textvariable=self.q_var, justify="right", width=36)
        self.q_entry.pack(fill="x")
        self.q_entry.bind("<KeyRelease>", lambda e: self.search())
        self.q_entry.bind("<Return>", lambda e: self.pick_match(0))
        self.q_entry.bind("<Down>", lambda e: (self.lb.focus_set(), self.lb.selection_set(0)) if self.matches else None)
        self.lb = tk.Listbox(pf, height=5, font=F["base"], justify="right", activestyle="none",
                             bg=P["white"], fg=P["text"], selectbackground=P["copper"], highlightthickness=1,
                             highlightcolor=P["beige"], highlightbackground=P["beige"], relief="flat")
        self.lb.pack(fill="x", pady=(4, 0))
        self.lb.bind("<Double-1>", lambda e: self.pick_match())
        self.lb.bind("<Return>", lambda e: self.pick_match())
        self.sel_lbl = ttk.Label(pf, text="عطری انتخاب نشده", style="Muted.TLabel")
        self.sel_lbl.pack(anchor="e", pady=(4, 0))
        row("عطر (کد یا اسم):", pf)
        self.code = ""
        # name
        nf = ttk.Frame(b)
        self.name_var = tk.StringVar()
        self.name_entry = ttk.Entry(nf, textvariable=self.name_var, justify="right", width=36, font=F["bold"])
        self.name_entry.pack(fill="x")
        self.name_var.trace_add("write", lambda *a: self.on_name())
        self.font_lbl = ttk.Label(nf, text="", style="Muted.TLabel")
        self.font_lbl.pack(anchor="e", pady=(4, 0))
        row("اسم روی لیبل:", nf)
        # perfume info (prefilled, editable)
        info = ttk.LabelFrame(b, text=" اطلاعات عطر روی لیبل (قابل ویرایش) ", padding=10)
        info.grid(row=r, column=0, columnspan=2, sticky="ew", pady=(8, 4))
        r += 1
        info.columnconfigure(0, weight=1)
        self.fam_var = tk.StringVar()
        self.top_var, self.heart_var, self.base_var = tk.StringVar(), tk.StringVar(), tk.StringVar()
        for i, (lbl, w) in enumerate((
                ("خانواده (چرخ):", ttk.Combobox(info, textvariable=self.fam_var, values=FAMILY_CHOICES, width=30)),
                ("Top Notes:", ttk.Entry(info, textvariable=self.top_var, width=44)),
                ("Heart Notes:", ttk.Entry(info, textvariable=self.heart_var, width=44)),
                ("Base Notes:", ttk.Entry(info, textvariable=self.base_var, width=44)))):
            ttk.Label(info, text=lbl).grid(row=i, column=1, sticky="e", padx=(8, 0), pady=3)
            w.grid(row=i, column=0, sticky="ew", pady=3)
        self.info_hint = ttk.Label(info, text="نوت‌ها روی لیبل ۳۰، ۵۰ و ۱۰۰ میل چاپ می‌شوند؛ خانواده روی چرخ همه‌ی لیبل‌ها.",
                                   style="Muted.TLabel")
        self.info_hint.grid(row=4, column=0, columnspan=2, sticky="e", pady=(4, 0))
        # copies + seal
        of = ttk.Frame(b)
        self.copies = tk.IntVar(value=1)
        ttk.Spinbox(of, from_=1, to=50, textvariable=self.copies, width=5, justify="center").pack(side="right")
        ttk.Label(of, text="  عدد").pack(side="right")
        self.seal_var = tk.BooleanVar(value=True)
        self.seal_chk = ttk.Checkbutton(of, text="لیبل پلمپ هم ساخته و چاپ شود", variable=self.seal_var)
        self.seal_chk.pack(side="right", padx=(24, 0))
        self.seal_kind = tk.StringVar(value=dict(SEAL_KINDS).get(self.cfg.get("custom_seal_kind") or "SEAL2",
                                                                    SEAL_KINDS[0][1]))
        ttk.Combobox(of, textvariable=self.seal_kind, state="readonly", width=22, justify="right",
                     values=[v for _, v in SEAL_KINDS]).pack(side="right", padx=(10, 0))
        row("تعداد:", of)
        # buttons
        foot = tk.Frame(self, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        foot.pack(fill="x", side="bottom")
        fi = ttk.Frame(foot, padding=(16, 10))
        fi.pack(fill="x")
        ttk.Button(fi, text="ساخت و چاپ", style="Big.Accent.TButton", command=lambda: self.make(True)).pack(side="right")
        ttk.Button(fi, text="فقط ساخت و نمایش PDF", command=lambda: self.make(False)).pack(side="right", padx=8)
        ttk.Button(fi, text="پوشه‌ی خروجی", command=self.open_dir).pack(side="right")
        ttk.Button(fi, text="فونت فارسی…", command=lambda: self.ask_font(force=True)).pack(side="left")
        self.status = ttk.Label(fi, text="", style="Muted.TLabel")
        self.status.pack(side="left", padx=12)
        self.bind("<Escape>", lambda e: self.destroy())
        self.on_size()
        self.on_name()
        self.update_idletasks()
        self.geometry("+%d+%d" % (app.winfo_rootx() + 80, app.winfo_rooty() + 40))
        self.q_entry.focus_set()

    # ---------------------------------------------------------------- helpers
    def cur_type(self):
        for t in self.types:
            if t["name"] == self.size_var.get():
                return t
        return None

    def on_size(self):
        t = self.cur_type()
        body = bool(t) and custom_kind_for_type(t) in ("B80", "B150")
        self.seal_var.set(not body)          # body colognes have no seal

    def on_name(self):
        n = self.name_var.get().strip()
        if not n:
            self.font_lbl.configure(text="به فارسی یا انگلیسی")
        elif is_persian(n):
            f = self.cfg.get("persian_font")
            ok = f and os.path.exists(f)
            self.font_lbl.configure(text="فارسی — فونت مربع" + ("" if ok else " (فایل فونت هنوز انتخاب نشده)"))
        else:
            self.font_lbl.configure(text="انگلیسی — فونت Josefin Sans (مثل بقیه‌ی لیبل‌ها)")

    def search(self):
        q = self.q_var.get().strip()
        self.lb.delete(0, "end")
        self.matches = []
        if not q:
            return
        data = perfume_data()
        names = dict(self.cfg.get("perfume_names") or {})
        allc = dict((c, d.get("name", "")) for c, d in data.items())
        for c, n in names.items():
            allc.setdefault(c, n)
        qc = normalize_code(q)
        nq = norm_search(q) if "norm_search" in globals() else q.lower()
        exact, starts, inside = [], [], []
        for c, n in allc.items():
            brand = (data.get(c) or {}).get("brand", "")
            hay = norm_search("%s %s" % (brand, n)) if "norm_search" in globals() else ("%s %s" % (brand, n)).lower()
            if c == qc:
                exact.append(c)
            elif c.startswith(qc) and qc.isdigit():
                starts.append(c)
            elif nq and nq in hay:
                inside.append(c)
        key = lambda c: (int(c) if c.isdigit() else 10 ** 9, c)
        self.matches = (sorted(exact, key=key) + sorted(starts, key=key) + sorted(inside, key=key))[:30]
        for c in self.matches:
            d = data.get(c) or {}
            self.lb.insert("end", "%s  —  %s %s" % (c, d.get("brand", ""), allc.get(c, "")))

    def pick_match(self, idx=None):
        if idx is None:
            sel = self.lb.curselection()
            idx = sel[0] if sel else 0
        if not self.matches or idx >= len(self.matches):
            q = normalize_code(self.q_var.get())
            if not q:
                return
            self.set_perfume(q)
            return
        self.set_perfume(self.matches[idx])
        self.name_entry.focus_set()

    def set_perfume(self, code):
        self.code = code
        d = dict(perfume_data().get(code) or {})
        d.update(self.cfg.get("perfume_info", {}).get(code) or {})
        name = d.get("name") or (self.cfg.get("perfume_names") or {}).get(code, "")
        self.sel_lbl.configure(text="انتخاب شد: %s  %s %s" % (code, d.get("brand", ""), name) +
                               ("" if d.get("family") else "   (اطلاعات نوت این عطر موجود نیست؛ دستی وارد کنید)"),
                               foreground=P["ok"] if d.get("family") else P["amb"])
        self.fam_var.set(d.get("family", ""))
        self.top_var.set(d.get("top", ""))
        self.heart_var.set(d.get("heart", ""))
        self.base_var.set(d.get("base", ""))

    def ask_font(self, force=False):
        f = self.cfg.get("persian_font")
        if f and os.path.exists(f) and not force:
            return f
        p = filedialog.askopenfilename(parent=self, title="فایل فونت مربع (Morabba) را انتخاب کنید",
                                       filetypes=[("Font", "*.ttf *.otf"), ("All", "*.*")])
        if not p:
            return None
        try:
            d = os.path.join(config_dir(), "fonts")
            os.makedirs(d, exist_ok=True)
            dst = os.path.join(d, os.path.basename(p))
            if os.path.abspath(p) != os.path.abspath(dst):
                shutil.copyfile(p, dst)
            self.cfg["persian_font"] = dst
            save_config(self.cfg)
        except Exception as e:
            messagebox.showerror("فونت فارسی", "کپی فونت ممکن نشد:\n%s" % e, parent=self)
            return None
        self.on_name()
        return self.cfg["persian_font"]

    def out_dir(self):
        d = self.cfg.get("custom_dir") or os.path.join(os.path.expanduser("~"), "Documents", "HaalLabelPrinter",
                                                       "Custom labels")
        os.makedirs(d, exist_ok=True)
        return d

    def open_dir(self):
        try:
            os.startfile(self.out_dir())
        except Exception as e:
            messagebox.showerror("پوشه", str(e), parent=self)

    # ---------------------------------------------------------------- make / print
    def make(self, do_print):
        if self.busy:
            return
        t = self.cur_type()
        name = re.sub(r"\s+", " ", self.name_var.get()).strip()
        if not self.code and self.q_var.get().strip():
            self.pick_match(0)
        code = self.code
        if not t:
            return messagebox.showwarning("لیبل دلخواه", "حجم را انتخاب کنید.", parent=self)
        if not code:
            return messagebox.showwarning("لیبل دلخواه", "عطر را انتخاب کنید (کد یا اسم).", parent=self)
        if not name:
            return messagebox.showwarning("لیبل دلخواه", "اسمی که روی لیبل بیاید را بنویسید.", parent=self)
        kind = custom_kind_for_type(t)
        fam = self.fam_var.get().strip()
        notes = dict(top=self.top_var.get().strip(), heart=self.heart_var.get().strip(), base=self.base_var.get().strip())
        if not fam:
            if not messagebox.askyesno("لیبل دلخواه", "خانواده‌ی عطر (چرخ) خالی است. با «FLORAL» ساخته شود؟", parent=self):
                return
            fam = "FLORAL"
        if kind in ("30", "50", "100") and not any(notes.values()):
            if not messagebox.askyesno("لیبل دلخواه", "نوت‌های عطر خالی است. لیبل بدون نوت ساخته شود؟", parent=self):
                return
        if is_persian(name) and not self.ask_font():
            return
        # remember edits for next time
        base = perfume_data().get(code) or {}
        mine = {k: v for k, v in dict(family=fam, **notes).items() if v != base.get(k, "")}
        if mine:
            self.cfg.setdefault("perfume_info", {}).setdefault(code, {}).update(mine)
        seal_kind = dict((v, k) for k, v in SEAL_KINDS).get(self.seal_kind.get(), "SEAL2")
        self.cfg["custom_seal_kind"] = seal_kind
        save_config(self.cfg)
        with_seal = self.seal_var.get()
        seal_t = next((x for x in self.cfg["label_types"] if x["id"] == self.cfg.get("seal_type")), None)
        d = self.out_dir()
        stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
        size_tag = {"B80": "Body80", "B150": "Body150"}.get(kind, kind + "ml")
        base_name = safe_filename("%s - %s - %s" % (code, name, size_tag))
        main_path = os.path.join(d, "%s - %s.pdf" % (base_name, stamp))
        seal_path = os.path.join(d, "%s - Seal - %s.pdf" % (safe_filename("%s - %s" % (code, name)), stamp))
        try:
            import haal_labelgen as LG
            LG.set_persian_font(self.cfg.get("persian_font") or None)
            LG.make_label(kind, main_path, code, name, fam, notes=notes)
            if with_seal:
                LG.make_label(seal_kind, seal_path, code, name,
                              seal_volume=("10 ml", "30 ml", "50 ml") if seal_kind == "SEAL" else None)
        except Exception as e:
            messagebox.showerror("لیبل دلخواه", "ساخت لیبل ممکن نشد:\n%s" % e, parent=self)
            return
        files = [main_path] + ([seal_path] if with_seal else [])
        if not do_print:
            for p in files:
                try:
                    os.startfile(p)
                except Exception:
                    pass
            self.status.configure(text="ساخته شد: " + "، ".join(os.path.basename(p) for p in files), foreground=P["ok"])
            return
        sumatra = find_sumatra(self.cfg)
        dry = self.cfg.get("dry_run")
        if not sumatra and not dry:
            messagebox.showerror("لیبل دلخواه", "SumatraPDF پیدا نشد (تنظیمات ← عمومی).", parent=self)
            return
        n = max(1, int(self.copies.get() or 1))
        jobs = [Job(t, code, n, main_path, "custom")]
        if with_seal:
            if seal_t:
                jobs.append(Job(seal_t, code, n, seal_path, "custom"))
            else:
                messagebox.showwarning("لیبل دلخواه", "نوع لیبل پلمپ در تنظیمات تعریف نشده؛ پلمپ فقط ساخته شد.",
                                       parent=self)
        missing = [j.type_name for j in jobs if not j.printer and not dry]
        if missing:
            messagebox.showerror("لیبل دلخواه", "برای این نوع لیبل پرینتر انتخاب نشده:\n" + "، ".join(missing), parent=self)
            return
        self.busy = True
        self.status.configure(text="در حال چاپ…", foreground=P["brown2"])

        q = queue.Queue()

        def work():
            res = []
            for j in jobs:
                ok, msg = print_job(sumatra, j, dry)
                write_log(j, ok, msg)
                res.append((j, ok, msg))
            q.put(res)

        def poll():                      # tk may only be touched from the main thread
            try:
                res = q.get_nowait()
            except queue.Empty:
                self.after(100, poll)
                return
            self.done(res)
        threading.Thread(target=work, daemon=True).start()
        self.after(100, poll)

    def done(self, res):
        self.busy = False
        bad = [(j, m) for j, ok, m in res if not ok]
        if bad:
            self.status.configure(text="خطا در چاپ", foreground=P["err"])
            messagebox.showerror("لیبل دلخواه", "\n".join("%s: %s" % (j.type_name, m) for j, m in bad), parent=self)
        else:
            self.status.configure(text=("حالت تست — " if self.cfg.get("dry_run") else "") +
                                  "چاپ شد: " + " + ".join(j.type_name for j, ok, m in res), foreground=P["ok"])


class BatchWindow(tk.Toplevel):
    """Print all labels of a site order export (PDF) in order, then show a report."""
    COLS = ("print", "state", "seal", "file", "qty", "type", "code", "product", "row")

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.items = []
        self.sources = []
        self.printing = False
        self.q = queue.Queue()
        self.title("چاپ گروهی از فایل سفارش")
        self.configure(bg=P["app"])
        sh = self.winfo_screenheight()
        self.geometry("1240x%d" % max(560, min(720, sh - 100)))
        self.transient(app)
        F = app.fonts
        head = tk.Frame(self, bg=P["white"])
        head.pack(fill="x")
        hi = ttk.Frame(head, padding=(16, 12))
        hi.pack(fill="x")
        ttk.Label(hi, text="چاپ گروهی از فایل سفارش سایت", style="CardTitle.TLabel").pack(side="right")
        ttk.Button(hi, text="انتخاب فایل PDF سفارش…", style="Accent.TButton", command=self.pick).pack(side="left")
        self.src_lbl = ttk.Label(hi, text="", style="Muted.TLabel")
        self.src_lbl.pack(side="left", padx=12)
        tk.Frame(self, bg=P["copper"], height=2).pack(fill="x")
        body = ttk.Frame(self, padding=(16, 12), style="App.TFrame")
        body.pack(fill="both", expand=True)
        # ---- what to print: which sizes (rows) and which parts (bottle label / seal)
        fcard = tk.Frame(body, bg=P["white"], highlightbackground=P["beige"], highlightcolor=P["beige"],
                         highlightthickness=1)
        fcard.pack(fill="x", pady=(0, 10))
        fi0 = ttk.Frame(fcard, padding=(10, 8))
        fi0.pack(fill="x")
        ttk.Label(fi0, text="چه چیزی چاپ شود:").pack(side="right")
        self.part_label = tk.BooleanVar(value=True)
        self.part_seal = tk.BooleanVar(value=True)
        ttk.Checkbutton(fi0, text="لیبل بطری", variable=self.part_label, command=self.fill).pack(side="right", padx=(12, 4))
        ttk.Checkbutton(fi0, text="لیبل پلمپ", variable=self.part_seal, command=self.fill).pack(side="right", padx=4)
        ttk.Separator(fi0, orient="vertical").pack(side="right", fill="y", padx=12)
        ttk.Label(fi0, text="حجم‌ها:").pack(side="right")
        self.type_box = ttk.Frame(fi0)
        self.type_box.pack(side="right", padx=4)
        self.type_vars = {}
        ttk.Button(fi0, text="همه", command=self.filter_all).pack(side="left")
        ttk.Button(fi0, text="فقط پلمپ", command=self.filter_seal_only).pack(side="left", padx=6)
        card = tk.Frame(body, bg=P["white"], highlightbackground=P["beige"], highlightcolor=P["beige"],
                        highlightthickness=1)
        card.pack(fill="both", expand=True)
        ci = ttk.Frame(card, padding=10)
        ci.pack(fill="both", expand=True)
        ci.rowconfigure(0, weight=1)
        ci.columnconfigure(0, weight=1)
        self.tv = ttk.Treeview(ci, columns=self.COLS, show="headings", selectmode="browse")
        for c, h, w, st in (("print", "چاپ", 46, False), ("state", "وضعیت", 240, False),
                            ("seal", "فایل پلمپ", 160, True), ("file", "فایل لیبل", 180, True),
                            ("qty", "تعداد", 46, False), ("type", "نوع لیبل", 110, False),
                            ("code", "کد", 56, False), ("product", "محصول در سفارش", 260, True),
                            ("row", "#", 36, False)):
            self.tv.heading(c, text=h, anchor="center" if c in ("print", "qty", "code", "row") else "e")
            self.tv.column(c, width=w, stretch=st, anchor="center" if c in ("print", "qty", "code", "row") else "e")
        for tag, bg, fg in (("ok", P["white"], P["text"]), ("warn", P["amb_bg"], P["amb"]),
                            ("bad", BG_ERR, COL_ERR), ("off", P["cream2"], P["muted"]),
                            ("done", BG_OK, COL_OK), ("fail", BG_ERR, COL_ERR)):
            self.tv.tag_configure(tag, background=bg, foreground=fg)
        ys = ttk.Scrollbar(ci, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=ys.set)
        self.tv.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        self.tv.bind("<Double-1>", self.on_double)
        ttk.Label(ci, text="دوبار کلیک روی «فایل لیبل» یا «فایل پلمپ»: انتخاب/جستجوی دستی فایل  •  "
                           "دوبار کلیک روی بقیه‌ی ستون‌ها: روشن/خاموش کردن چاپ آن ردیف",
                  style="Muted.TLabel").grid(row=1, column=0, columnspan=2, sticky="e", pady=(8, 0))
        foot = tk.Frame(self, bg=P["white"], highlightbackground=P["beige"], highlightthickness=1)
        foot.pack(fill="x", side="bottom")
        fi = ttk.Frame(foot, padding=(16, 10))
        fi.pack(fill="x")
        self.print_btn = ttk.Button(fi, text="چاپ همه", style="Big.Accent.TButton", command=self.start)
        self.print_btn.pack(side="right")
        ttk.Button(fi, text="بستن", command=self.close).pack(side="right", padx=10)
        self.progress = ttk.Progressbar(fi, mode="determinate", length=220, style="Copper.Horizontal.TProgressbar")
        self.progress.pack(side="left")
        self.sum_lbl = ttk.Label(fi, text="یک فایل PDF سفارش انتخاب کنید.", anchor="w")
        self.sum_lbl.pack(side="left", padx=12, fill="x", expand=True)
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.after(100, self._poll)
        self.after(200, self.pick)
        self.after(50, self.build_type_filters)

    # ------------------------------------------------------------ load
    def pick(self):
        if self.printing:
            return
        paths = filedialog.askopenfilenames(parent=self, title="فایل PDF سفارش‌ها",
                                            filetypes=[("PDF", "*.pdf")])
        if not paths:
            return
        items, warn = [], []
        for pth in paths:
            try:
                its, n = parse_order_pdf(pth)
            except Exception as e:
                messagebox.showerror("چاپ گروهی", "خواندن فایل ممکن نشد:\n%s\n\n%s" % (os.path.basename(pth), e),
                                     parent=self)
                continue
            if not its:
                warn.append("%s: هیچ ردیفی با بارکد پیدا نشد (شاید فایل متن ندارد و عکس است)." % os.path.basename(pth))
            elif n != len(its):
                warn.append("%s: %d بارکد دیده شد ولی %d ردیف خوانده شد." % (os.path.basename(pth), n, len(its)))
            for it in its:
                it["source"] = os.path.basename(pth)
            items.extend(its)
        self.sources = list(paths)
        self.src_lbl.configure(text="، ".join(os.path.basename(x) for x in paths))
        for i, it in enumerate(items, 1):
            it["row"] = i
            it["include"] = True
            it["status"] = ""
        self.items = items
        self.evaluate(first=True)
        self.build_type_filters()
        if warn:
            messagebox.showwarning("چاپ گروهی", "\n".join(warn), parent=self)

    def evaluate(self, first=False):
        """Find label + seal files for every item and decide its state."""
        app, cfg = self.app, self.app.cfg
        index = build_index(cfg)
        types = {t["id"]: t for t in cfg["label_types"]}
        seal = types.get(cfg.get("seal_type"))
        choices = dict(cfg.get("file_choices", {}))
        choices.update(app.session_choices)
        names = getattr(app, "name_by_code", {})
        for it in self.items:
            t = type_for_volume(cfg, it["volume"], it["body"])
            it["type"] = t
            it["main"] = it["seal"] = None
            it["amb"] = []
            it["problems"] = []
            if not it["volume"]:
                it["state"], it["level"] = "محصول بدون حجم/لیبل — دستی", "bad"
                it["problems"].append("حجم در سفارش پیدا نشد (شاید محصول دیگری مثل خوشبوکننده است)")
                if first:
                    it["include"] = False
                continue
            if not t:
                it["state"], it["level"] = "نوع لیبل برای %s میل%s تعریف نشده" % (
                    it["volume"], " بادی" if it["body"] else ""), "bad"
                it["problems"].append("برای این حجم نوع لیبلی در تنظیمات نیست")
                if first:
                    it["include"] = False
                continue
            jobs, errors, rs, ts, amb, missing = build_plan(cfg, [(it["code"], t["id"], it["qty"])], [], index, choices)
            for j in jobs:
                if seal and j.type_id == seal["id"] and t["id"] != seal["id"]:
                    it["seal"] = j
                else:
                    it["main"] = j
            it["amb"] = amb
            if amb and seal and t.get("needs_seal") and not it["seal"] and \
                    not any(a["type_id"] == seal["id"] for a in amb):
                sj = build_plan(cfg, [(it["code"], seal["id"], it["qty"])], [], index, choices)[0]
                it["seal"] = sj[0] if sj else None
            for m in missing:
                it["problems"].append("%s: فایل پیدا نشد" % m["type_name"])
            for a in amb:
                it["problems"].append("%s: چند فایل — باید انتخاب شود" % a["type_name"])
            # does the chosen label file look like the ordered perfume?
            chk = None
            if it["main"]:
                chk = name_check([it["english"], it["text"]], it["main"].path,
                                 (cfg.get("perfume_names") or {}).get(it["code"], ""))
                if chk is False:
                    it["problems"].append("اسم فایل لیبل با اسم محصول سفارش نمی‌خواند")
            it["name_ok"] = chk
            if not it["main"] and not amb:
                it["state"], it["level"] = "✗ لیبل پیدا نشد", "bad"
            elif amb:
                it["state"], it["level"] = "⚠ چند فایل — موقع چاپ می‌پرسد", "warn"
            elif chk is False:
                it["state"], it["level"] = "⚠ اسم نمی‌خواند — بررسی کنید", "warn"
                if first:
                    it["include"] = False
            elif t.get("needs_seal") and not it["seal"]:
                it["state"], it["level"] = "⚠ پلمپ پیدا نشد", "warn"
            else:
                it["state"] = "✓ آماده" if chk else "✓ آماده (اسم فایل برای کنترل نیست)"
                it["level"] = "ok"
        self.fill()

    # ------------------------------------------------------------ filters
    def build_type_filters(self):
        for w in self.type_box.winfo_children():
            w.destroy()
        old = {k: v.get() for k, v in self.type_vars.items()}
        self.type_vars = {}
        order = [t["id"] for t in self.app.cfg["label_types"]]
        present = {}
        for it in self.items:
            t = it.get("type")
            if t:
                present.setdefault(t["id"], [t, 0])[1] += it["qty"]
        # always offer every bottle size (not only those in this order), so 100 ml etc. are always there
        skip = {self.app.cfg.get("seal_type"), self.app.cfg.get("tester_type")}
        for t in self.app.cfg["label_types"]:
            if t["id"] not in skip:
                present.setdefault(t["id"], [t, 0])
        for tid in sorted(present, key=lambda x: order.index(x) if x in order else 999):
            t, n = present[tid]
            v = tk.BooleanVar(value=old.get(tid, True))
            self.type_vars[tid] = v
            ttk.Checkbutton(self.type_box, text="%s (%d)" % (short_type_name(t["name"]), n), variable=v,
                            command=self.fill).pack(side="right", padx=4)
        self.fill()

    def filter_all(self):
        for v in self.type_vars.values():
            v.set(True)
        self.part_label.set(True)
        self.part_seal.set(True)
        self.fill()

    def filter_seal_only(self):
        for v in self.type_vars.values():
            v.set(True)
        self.part_label.set(False)
        self.part_seal.set(True)
        self.fill()

    def row_on(self, it):
        """Row passes the size filter (rows without a type are never printed anyway)."""
        t = it.get("type")
        return bool(t) and self.type_vars.get(t["id"], tk.BooleanVar(value=True)).get()

    def parts_of(self, it):
        """The jobs of this row that the filters let through."""
        if not (it["include"] and self.row_on(it)):
            return []
        out = []
        if self.part_label.get() and it.get("main"):
            out.append(it["main"])
        if self.part_seal.get() and it.get("seal"):
            out.append(it["seal"])
        return out

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        n_lab = 0
        for it in self.items:
            t = it.get("type")
            filtered = it["include"] and t and not self.parts_of(it) and (it.get("main") or it.get("seal"))
            lvl = it.get("level", "ok") if it["include"] and not filtered else "off"
            if it.get("status") in ("done", "fail"):
                lvl = it["status"]
            self.tv.insert("", "end", iid=str(it["row"]), tags=(lvl,), values=(
                ("☑" if not filtered else "⊘") if it["include"] else "☐",
                it.get("status_text") or ("طبق فیلتر چاپ نمی‌شود" if filtered else it.get("state", "")),
                os.path.basename(it["seal"].path) if it.get("seal") else (
                    "—" if not (t and t.get("needs_seal")) else
                    ("چند فایل…" if any(a["type_id"] == self.app.cfg.get("seal_type") for a in it.get("amb", [])) else "✗ پیدا نشد")),
                os.path.basename(it["main"].path) if it.get("main") else (
                    "چند فایل…" if t and any(a["type_id"] == t["id"] for a in it.get("amb", [])) else "✗ پیدا نشد"),
                it["qty"], short_type_name(t["name"]) if t else (str(it["volume"] or "?")),
                it["code"], it["english"] or it["text"][:60], it["row"]))
            n_lab += len(self.parts_of(it)) * it["qty"]
        n_on = sum(1 for it in self.items if self.parts_of(it))
        n_bad = sum(1 for it in self.items if it.get("level") != "ok" or not it["include"])
        self.sum_lbl.configure(text="%d ردیف  |  %d ردیف برای چاپ (%d لیبل)  |  %d ردیف نیاز به توجه" % (
            len(self.items), n_on, n_lab, n_bad))
        self.print_btn.configure(text="چاپ همه (%d لیبل)" % n_lab if n_lab else "چاپ همه")

    # ------------------------------------------------------------ edit
    def on_double(self, e):
        if self.printing:
            return
        iid = self.tv.identify_row(e.y)
        col = self.tv.identify_column(e.x)
        if not iid:
            return
        it = self.items[int(iid) - 1]
        try:
            cname = self.COLS[int(col[1:]) - 1]
        except (ValueError, IndexError):
            cname = ""
        t = it.get("type")
        if cname in ("file", "seal") and t:
            tid = t["id"] if cname == "file" else self.app.cfg.get("seal_type")
            cur = it["main"].path if cname == "file" and it.get("main") else (
                it["seal"].path if cname == "seal" and it.get("seal") else None)
            if self.app.search_file_for(tid, it["code"], cur):
                it["include"] = True
                self.evaluate()
                if it.get("level") == "warn" and "اسم نمی‌خواند" in it.get("state", ""):
                    it["include"] = True       # chosen by hand: trust the operator
                    it["state"], it["level"] = "✓ آماده (انتخاب دستی)", "ok"
                    self.fill()
            return
        it["include"] = not it["include"]
        self.fill()

    # ------------------------------------------------------------ print
    def start(self):
        if self.printing or not self.items:
            return
        cfg = self.app.cfg
        # several files for one code: ask now
        amb = [a for it in self.items if it["include"] for a in it.get("amb", [])]
        if amb:
            if not self.app.resolve_items(amb):
                return
            self.evaluate()
        flagged = [it for it in self.items if it["include"] and it.get("level") == "warn"
                   and "اسم نمی‌خواند" in it.get("state", "")]
        for it in flagged:
            if not messagebox.askyesno("بررسی", "ردیف %d: «%s»\nفایل لیبل: %s\n\nاسم فایل با اسم محصول نمی‌خواند. "
                                       "همین چاپ شود؟\n(خیر = در گزارش برای انجام دستی می‌آید)" % (
                                           it["row"], it["english"] or it["text"], os.path.basename(it["main"].path)),
                                       parent=self):
                it["include"] = False
        jobs = []
        def code_key(it):                       # print in perfume-code order, not order-row order
            m = re.match(r"\d+", str(it["code"]).translate(_DIGITS))
            return (int(m.group()) if m else 10 ** 9, str(it["code"]), it["row"])
        for it in sorted(self.items, key=code_key):
            for j in self.parts_of(it):
                if j:
                    j.copies = it["qty"]
                    j.row = it["row"]
                    jobs.append(j)
        if not jobs:
            messagebox.showinfo("چاپ گروهی", "لیبلی برای چاپ انتخاب نشده.", parent=self)
            return
        missing_printer = sorted({j.type_name for j in jobs if not j.printer}) if not cfg.get("dry_run") else []
        if missing_printer:
            messagebox.showerror("چاپ گروهی", "برای این لیبل‌ها پرینتر تعیین نشده:\n" + "، ".join(missing_printer),
                                 parent=self)
            return
        sumatra = find_sumatra(cfg)
        if not sumatra and not cfg.get("dry_run"):
            messagebox.showerror("چاپ گروهی", "SumatraPDF پیدا نشد (تنظیمات ← عمومی).", parent=self)
            return
        total = sum(j.copies for j in jobs)
        if not messagebox.askyesno("چاپ گروهی", "%d لیبل از %d ردیف به ترتیب کد عطر (از کوچک به بزرگ) چاپ شود؟%s" % (
                total, sum(1 for it in self.items if self.parts_of(it)), self.filter_text()), parent=self):
            return
        for it in self.items:
            it["status"], it["status_text"], it["errors"] = "", "", []
        self.printing = True
        self.print_btn.state(["disabled"])
        self.progress.configure(maximum=len(jobs), value=0)
        self.jobs = jobs
        threading.Thread(target=self._worker, args=(jobs, sumatra, bool(cfg.get("dry_run"))), daemon=True).start()

    def filter_text(self):
        parts = []
        off = [short_type_name(t["name"]) for it in self.items for t in [it.get("type")]
               if t and not self.row_on(it)]
        if off:
            parts.append("بدون: " + "، ".join(sorted(set(off))))
        if not self.part_label.get():
            parts.append("فقط پلمپ")
        elif not self.part_seal.get():
            parts.append("بدون پلمپ")
        return ("\n(" + " — ".join(parts) + ")") if parts else ""

    def _worker(self, jobs, sumatra, dry):
        for i, j in enumerate(jobs):
            ok, msg = print_job(sumatra, j, dry)
            write_log(j, ok, msg)
            self.q.put(("job", i, ok, msg))
        self.q.put(("done",))

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "job":
                    _, i, ok, msg = m
                    j = self.jobs[i]
                    j.status, j.msg = ("ok" if ok else "fail"), msg
                    it = self.items[j.row - 1]
                    if not ok:
                        it["errors"].append("%s: خطای چاپ — %s" % (j.type_name, msg))
                    it["status"] = "fail" if it["errors"] else "done"
                    it["status_text"] = "✗ خطای چاپ" if it["errors"] else "✓ چاپ شد"
                    self.progress["value"] = i + 1
                    self.fill()
                    self.tv.see(str(j.row))
                elif m[0] == "done":
                    self.printing = False
                    self.print_btn.state(["!disabled"])
                    rep = ReportWindow(self, self.build_report())
                    if any(j.status == "ok" for j in self.jobs) and getattr(self, "sources", None):
                        d = send_to_stock(self.app.cfg, self.sources)
                        if d:
                            try:
                                ttk.Label(rep, text="✓ فایل سفارش برای کم شدن از موجودی به برنامه‌ی موجودی فرستاده شد "
                                                    "(در برنامه‌ی موجودی «ثبت فروش» را بزنید).",
                                          foreground=COL_OK).pack(anchor="e", padx=14, pady=(0, 10))
                            except Exception:
                                pass
        except queue.Empty:
            pass
        try:
            self.after(150, self._poll)
        except tk.TclError:
            pass

    # ------------------------------------------------------------ report
    def build_report(self):
        now = datetime.datetime.now().strftime("%Y-%m-%d  %H:%M")
        printed, manual, skipped = [], [], []
        n_labels = 0
        for it in self.items:
            t = it.get("type")
            tname = short_type_name(t["name"]) if t else ("%s میل" % it["volume"] if it["volume"] else "؟")
            head = "ردیف %-3d | کد %-5s | %-8s | ×%d | %s" % (it["row"], it["code"], tname, it["qty"],
                                                           it["english"] or it["text"][:70])
            reasons = []
            ok_jobs = [j for j in (it.get("main"), it.get("seal")) if j and getattr(j, "status", "") == "ok"]
            if t and not self.row_on(it):
                skipped.append(head + "\n        طبق فیلتر حجم چاپ نشد")
                continue
            if not it["include"]:
                reasons = it["problems"] or ["کنار گذاشته شد (توسط کاربر)"]
            else:
                reasons = list(it.get("errors", []))
                if self.part_label.get() and not it.get("main"):
                    reasons.append("لیبل %s چاپ نشد (فایل پیدا نشد)" % (t["name"] if t else ""))
                if self.part_seal.get() and t and t.get("needs_seal") and not it.get("seal"):
                    reasons.append("لیبل شفاف پلمپ چاپ نشد (فایل پیدا نشد)")
            n_labels += sum(j.copies for j in ok_jobs)
            files = " + ".join(os.path.basename(j.path) for j in ok_jobs)
            if reasons:
                manual.append(head + ("\n        چاپ‌شده: " + files if files else "") +
                              "\n        انجام دستی: " + " / ".join(reasons))
            else:
                printed.append(head + "\n        " + files)
        lines = ["گزارش چاپ گروهی — عطر حال", "تاریخ: " + now,
                 "فایل سفارش: " + "، ".join(os.path.basename(x) for x in self.sources),
                 "ردیف‌ها: %d   |   لیبل‌های فرستاده‌شده به پرینتر: %d" % (len(self.items), n_labels),
                 ("حالت تست بود — چیزی واقعاً چاپ نشد." if self.app.cfg.get("dry_run") else ""),
                 ("فیلتر: " + self.filter_text().strip().strip("()") if self.filter_text() else ""), ""]
        if not manual:
            lines.append("✓ همه‌ی لیبل‌ها به درستی به پرینتر فرستاده شدند.")
        else:
            lines.append("همه‌ی لیبل‌ها به درستی به پرینتر فرستاده شدند، بجز این %d ردیف که باید دستی انجام شوند:" % len(manual))
            lines.append("")
            lines += manual
        lines += ["", "—" * 40, "چاپ‌شده (%d ردیف):" % len(printed), ""] + printed
        if skipped:
            lines += ["", "—" * 40, "طبق فیلتر چاپ نشد (%d ردیف):" % len(skipped), ""] + skipped
        return "\n".join(l for l in lines if l is not None)

    def close(self):
        if self.printing and not messagebox.askyesno("چاپ گروهی", "چاپ در حال انجام است. پنجره بسته شود؟", parent=self):
            return
        self.destroy()


class ReportWindow(tk.Toplevel):
    def __init__(self, bw, text):
        super().__init__(bw)
        self.bw, self.text = bw, text
        self.title("گزارش چاپ گروهی")
        self.configure(bg=P["white"])
        self.geometry("900x600")
        self.transient(bw)
        F = bw.app.fonts
        top = ttk.Frame(self, padding=(14, 12, 14, 4))
        top.pack(fill="x")
        ttk.Label(top, text="گزارش چاپ (هنوز ذخیره نشده)", style="CardTitle.TLabel").pack(side="right")
        box = ttk.Frame(self, padding=(14, 4))
        box.pack(fill="both", expand=True)
        t = tk.Text(box, wrap="word", font=F["base"], relief="solid", borderwidth=1, padx=12, pady=10,
                    background=P["white"], foreground=P["text"])
        ys = ttk.Scrollbar(box, orient="vertical", command=t.yview)
        t.configure(yscrollcommand=ys.set)
        t.tag_configure("rtl", justify="right")
        t.insert("1.0", text, "rtl")
        t.configure(state="disabled")
        t.pack(side="right", fill="both", expand=True)
        ys.pack(side="left", fill="y")
        bb = ttk.Frame(self, padding=(14, 8, 14, 14))
        bb.pack(fill="x")
        ttk.Button(bb, text="ذخیره‌ی گزارش…", style="Accent.TButton", command=self.save).pack(side="right")
        ttk.Button(bb, text="کپی متن", command=self.copy).pack(side="right", padx=8)
        ttk.Button(bb, text="بستن", command=self.destroy).pack(side="left")

    def copy(self):
        self.clipboard_clear()
        self.clipboard_append(self.text)

    def save(self):
        src = self.bw.sources[0] if self.bw.sources else ""
        name = "گزارش چاپ %s.txt" % datetime.datetime.now().strftime("%Y-%m-%d %H-%M")
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".txt", initialfile=name,
                                         initialdir=os.path.dirname(src) if src else None,
                                         filetypes=[("Text", "*.txt")])
        if p:
            with open(p, "w", encoding="utf-8-sig", newline="\r\n" if IS_WIN else "\n") as f:
                f.write(self.text)
            messagebox.showinfo("گزارش", "ذخیره شد:\n" + p, parent=self)


# =========================================================================== main
def selftest(out):
    """Hidden check that the bundled label generator works in the packaged exe."""
    import haal_labelgen as LG
    os.makedirs(out, exist_ok=True)
    LG.set_persian_font(os.path.join(resource_dir(), "fonts", "Vazirmatn-Bold.ttf"))
    d = perfume_data().get("43") or {}
    notes = dict(top=d.get("top", ""), heart=d.get("heart", ""), base=d.get("base", ""))
    for k in ("50", "B150", "SEAL2"):
        LG.make_label(k, os.path.join(out, "self-%s-fa.pdf" % k), 43, "سارا محمدی", d.get("family", ""), notes=notes)
        LG.make_label(k, os.path.join(out, "self-%s-en.pdf" % k), 43, "For Sara", d.get("family", ""), notes=notes)
    with open(os.path.join(out, "selftest.txt"), "w", encoding="utf-8") as f:
        f.write("ok %d perfumes\n" % len(perfume_data()))


def main():
    if len(sys.argv) > 2 and sys.argv[1] == "--selftest":
        try:
            selftest(sys.argv[2])
        except Exception:
            import traceback
            with open(os.path.join(sys.argv[2], "selftest.txt"), "w", encoding="utf-8") as f:
                f.write(traceback.format_exc())
        return
    if IS_WIN:
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    load_private_fonts()
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
