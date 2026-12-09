"""
Small vector-PDF writer for Haal Stock reports (no extra packages: HarfBuzz + fontTools only).

Persian text is shaped with HarfBuzz; every glyph is written once as a PDF form object made of its
outline, and placed wherever it is used. So the PDF looks the same on every computer and printer,
needs no installed font, and stays sharp at any zoom.
"""
import os
import re
import zlib
import datetime

A4 = (595.28, 841.89)
_RTL = re.compile(r"[֐-ࣿיִ-﷿ﹰ-﻿]")
# a left-to-right run: Latin letters / digits (Latin or Persian) and what is written between them
_LC = "A-Za-z0-9\u06F0-\u06F9\u0660-\u0669"
_LTR_RUN = re.compile("[" + _LC + "]"
                      "(?:[" + _LC + ".,:%+\\-_/&'\u2019#\u00d7\u00b0]"
                      "|\\s(?=[" + _LC + "])"
                      "|\\s?\\([" + _LC + ".,:%+\\-_/&'\u2019 ]*\\))*")


def _hex(c):
    c = c.lstrip("#")
    return tuple(int(c[i:i + 2], 16) / 255.0 for i in (0, 2, 4))


class Font:
    def __init__(self, path):
        import uharfbuzz as hb
        from fontTools.ttLib import TTFont
        with open(path, "rb") as f:
            data = f.read()
        self.hb = hb
        self.face = hb.Face(data)
        self.font = hb.Font(self.face)
        self.tt = TTFont(path)
        self.gs = self.tt.getGlyphSet()
        self.upem = self.tt["head"].unitsPerEm
        self.names = self.tt.getGlyphOrder()
        self.cache = {}

    def _shape_run(self, run, rtl):
        if not run:
            return []
        buf = self.hb.Buffer()
        buf.add_str(run)
        buf.guess_segment_properties()
        buf.direction = "rtl" if rtl else "ltr"
        self.hb.shape(self.font, buf, {})
        return [(i.codepoint, p.x_advance, p.x_offset, p.y_offset)
                for i, p in zip(buf.glyph_infos or [], buf.glyph_positions or [])]

    def shape(self, text):
        """glyphs in visual (left-to-right) order: [(gid, advance, x_off, y_off)] in font units"""
        key = text
        if key in self.cache:
            return self.cache[key]
        text = text.replace("‌", "‌")
        if not _RTL.search(text):
            out = self._shape_run(text, False)
        else:
            runs, pos = [], 0
            for m in _LTR_RUN.finditer(text):
                if m.start() > pos:
                    runs.append((text[pos:m.start()], True))
                runs.append((m.group(0), False))
                pos = m.end()
            if pos < len(text):
                runs.append((text[pos:], True))
            out = []
            for run, rtl in reversed(runs):
                out += self._shape_run(run, rtl)
        self.cache[key] = out
        return out

    def width(self, text, size):
        return sum(g[1] for g in self.shape(text)) * size / self.upem

    def outline(self, gid):
        """PDF path operators of a glyph, in font units"""
        from fontTools.pens.basePen import BasePen
        ops = []

        class Pen(BasePen):
            def _moveTo(self, p):
                ops.append("%.0f %.0f m" % p)

            def _lineTo(self, p):
                ops.append("%.0f %.0f l" % p)

            def _curveToOne(self, p1, p2, p3):
                ops.append("%.1f %.1f %.1f %.1f %.1f %.1f c" % (p1 + p2 + p3))

            def _qCurveToOne(self, p1, p2):
                p0 = self._getCurrentPoint()
                c1 = (p0[0] + 2.0 / 3 * (p1[0] - p0[0]), p0[1] + 2.0 / 3 * (p1[1] - p0[1]))
                c2 = (p2[0] + 2.0 / 3 * (p1[0] - p2[0]), p2[1] + 2.0 / 3 * (p1[1] - p2[1]))
                ops.append("%.1f %.1f %.1f %.1f %.1f %.1f c" % (c1 + c2 + p2))

            def _closePath(self):
                ops.append("h")

            def _endPath(self):
                ops.append("h")

        self.gs[self.names[gid]].draw(Pen(self.gs))
        return " ".join(ops) + (" f" if ops else "")


class PDF:
    def __init__(self, fonts, size=A4):
        """fonts: {"R": path, "B": path}"""
        self.fonts = {k: Font(p) for k, p in fonts.items()}
        self.W, self.H = size
        self.pages = []
        self.cur = None
        self.glyph_obj = {}      # (font key, gid) -> xobject name

    # ---- pages
    def new_page(self, size=None):
        if size:
            self.W, self.H = size
        self.cur = {"ops": [], "size": (self.W, self.H)}
        self.pages.append(self.cur)

    def _op(self, s):
        self.cur["ops"].append(s)

    # ---- drawing (y from the top of the page, like a screen)
    def rect(self, x, y, w, h, fill=None, stroke=None, lw=0.5):
        Y = self.H - y - h
        parts = ["q"]
        if fill:
            parts.append("%.3f %.3f %.3f rg" % _hex(fill))
        if stroke:
            parts.append("%.3f %.3f %.3f RG %.2f w" % (_hex(stroke) + (lw,)))
        parts.append("%.2f %.2f %.2f %.2f re" % (x, Y, w, h))
        parts.append("B" if fill and stroke else ("f" if fill else "S"))
        parts.append("Q")
        self._op(" ".join(parts))

    def line(self, x1, y1, x2, y2, color="#000000", lw=0.5):
        self._op("q %.3f %.3f %.3f RG %.2f w %.2f %.2f m %.2f %.2f l S Q" % (
            _hex(color) + (lw, x1, self.H - y1, x2, self.H - y2)))

    def text_width(self, s, size, font="R"):
        return self.fonts[font].width(str(s), size)

    def text(self, x, y, s, size=10, font="R", color="#222222", align="right"):
        """x is the right edge for align='right', the left edge for 'left', the centre for 'center';
        y is the baseline, measured from the top of the page"""
        s = str(s)
        if not s:
            return
        f = self.fonts[font]
        glyphs = f.shape(s)
        sc = size / f.upem
        w = sum(g[1] for g in glyphs) * sc
        x0 = x - w if align == "right" else (x - w / 2 if align == "center" else x)
        ops = ["q %.3f %.3f %.3f rg" % _hex(color)]
        pen = x0
        for gid, adv, xo, yo in glyphs:
            name = self.glyph_obj.get((font, gid))
            if name is None:
                name = "G%d" % len(self.glyph_obj)
                self.glyph_obj[(font, gid)] = name
            ops.append("q %.5f 0 0 %.5f %.2f %.2f cm /%s Do Q" % (sc, sc, pen + xo * sc, self.H - y + yo * sc, name))
            pen += adv * sc
        ops.append("Q")
        self._op(" ".join(ops))

    def fit_text(self, s, width, size, font="R", min_size=None):
        """(text, size) that fits `width`: first a smaller size (down to min_size), then cut with «…»"""
        s = str(s)
        min_size = min_size or size * 0.78
        w = self.text_width(s, size, font)
        if w <= width:
            return s, size
        sz = max(min_size, size * width / w)
        if self.text_width(s, sz, font) <= width:
            return s, sz
        t = s
        while t and self.text_width(t + "…", sz, font) > width:
            t = t[:-1]
        return (t.rstrip() + "…") if t else "", sz

    # ---- output
    def save(self, path):
        objs = []

        def add(body):
            objs.append(body)
            return len(objs)

        def stream(data, extra=""):
            comp = zlib.compress(data)
            return b"<< /Length %d /Filter /FlateDecode %s>>\nstream\n" % (len(comp), extra.encode()) + comp + b"\nendstream"

        catalog = add(None)
        pages_id = add(None)
        # glyph forms
        xo = {}
        for (fk, gid), name in self.glyph_obj.items():
            f = self.fonts[fk]
            body = f.outline(gid).encode("ascii")
            xo[name] = add(stream(body, "/Type /XObject /Subtype /Form /BBox [-2000 -2000 4000 4000] "))
        xo_dict = "<< " + " ".join("/%s %d 0 R" % (n, i) for n, i in xo.items()) + " >>"
        res = add(("<< /XObject %s /ProcSet [/PDF] >>" % xo_dict).encode())
        kids = []
        for pg in self.pages:
            c = add(stream("\n".join(pg["ops"]).encode("ascii")))
            w, h = pg["size"]
            kids.append(add(("<< /Type /Page /Parent %d 0 R /MediaBox [0 0 %.2f %.2f] /Resources %d 0 R /Contents %d 0 R >>"
                             % (pages_id, w, h, res, c)).encode()))
        objs[pages_id - 1] = ("<< /Type /Pages /Kids [%s] /Count %d >>" % (" ".join("%d 0 R" % k for k in kids),
                                                                          len(kids))).encode()
        objs[catalog - 1] = ("<< /Type /Catalog /Pages %d 0 R /ViewerPreferences << /Direction /R2L >> >>" % pages_id).encode()
        out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offs = []
        for i, body in enumerate(objs, 1):
            offs.append(len(out))
            out += b"%d 0 obj\n" % i + body + b"\nendobj\n"
        xref = len(out)
        out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1)
        for o in offs:
            out += b"%010d 00000 n \n" % o
        out += b"trailer\n<< /Size %d /Root %d 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objs) + 1, catalog, xref)
        with open(path, "wb") as f:
            f.write(out)


# ---------------------------------------------------------------------------------------------- report table
COPPER, BROWN, BEIGE, CREAM, MUTED, LINE = "#B87333", "#4A3426", "#F3E6D6", "#FBF6EF", "#8C8178", "#E2D3C1"


def table_pdf(path, fonts, title, subtitle_lines, columns, rows, totals=None, footer_note="", brand="HAAL PERFUMES"):
    """
    columns: [dict(label, kind ('text'|'num'), weight)] — the first column is on the right.
    rows: list of lists of display strings (same order as columns); totals: one list or None.
    """
    n = len(columns)
    total_w = sum(c.get("weight", 1) for c in columns)
    size = (A4[1], A4[0]) if (n > 7 or total_w > 9) else A4
    pdf = PDF(fonts, size)
    W, H = size
    mx, top, bottom = 28, 30, 34
    tw = W - 2 * mx
    widths = [tw * c.get("weight", 1) / total_w for c in columns]
    fs = 8.6 if n <= 8 else (7.8 if n <= 11 else 7.0)
    rh = fs * 2.05
    hh = rh * 1.25
    pages = []

    def header(first):
        pdf.new_page(size)
        pages.append(pdf.cur)
        y = top
        pdf.text(mx, y + 10, brand, 9, "B", COPPER, "left")
        if first:
            pdf.text(W - mx, y + 12, title, 15, "B", BROWN, "right")
            y += 22
            for ln in subtitle_lines:
                if ln:
                    t, sz = pdf.fit_text(ln, tw, 8.6)
                    pdf.text(W - mx, y + 6, t, sz, "R", MUTED, "right")
                    y += 12
            y += 6
        else:
            t, sz = pdf.fit_text(title, tw - 120, 10)
            pdf.text(W - mx, y + 10, t, sz, "B", BROWN, "right")
            y += 18
        # column heads
        x = W - mx
        pdf.rect(mx, y, tw, hh, fill=COPPER)
        for c, w in zip(columns, widths):
            t, sz = pdf.fit_text(c["label"], w - 6, fs, "B")
            pdf.text(x - w / 2, y + hh / 2 + sz * 0.36, t, sz, "B", "#FFFFFF", "center")
            x -= w
        return y + hh

    def draw_row(y, vals, shade, bold=False):
        if shade:
            pdf.rect(mx, y, tw, rh, fill=shade)
        x = W - mx
        fk = "B" if bold else "R"
        for c, w, v in zip(columns, widths, vals):
            v = "" if v is None else str(v)
            if v:
                t, sz = pdf.fit_text(v, w - 7, fs, fk)
                base = y + rh / 2 + sz * 0.36
                if c.get("kind") == "num":
                    pdf.text(x - w / 2, base, t, sz, fk, "#222222", "center")
                else:
                    pdf.text(x - 4, base, t, sz, fk, "#222222", "right")
            x -= w
        pdf.line(mx, y + rh, W - mx, y + rh, LINE, 0.4)

    y = header(True)
    for i, r in enumerate(rows):
        if y + rh > H - bottom - (rh if totals and i == len(rows) - 1 else 0):
            y = header(False)
        draw_row(y, r, CREAM if i % 2 else None)
        y += rh
    if not rows:
        pdf.text(W / 2, y + 24, "موردی پیدا نشد", 10, "R", MUTED, "center")
    if totals:
        if y + rh > H - bottom:
            y = header(False)
        draw_row(y, totals, BEIGE, bold=True)
        y += rh
    n_pages = len(pages)
    for i, pg in enumerate(pages, 1):
        pdf.cur = pg
        pdf.text(W / 2, H - 16, "صفحه %d از %d" % (i, n_pages), 7.5, "R", MUTED, "center")
        pdf.text(W - mx, H - 16, footer_note, 7.5, "R", MUTED, "right")
    pdf.save(path)
    return n_pages


def font_paths(resource_dir):
    fdir = os.path.join(resource_dir, "fonts")
    reg = os.path.join(fdir, "Vazirmatn-Regular.ttf")
    bold = os.path.join(fdir, "Vazirmatn-Bold.ttf")
    return {"R": reg if os.path.exists(reg) else bold, "B": bold if os.path.exists(bold) else reg}
