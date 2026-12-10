"""PDF export for the Nawabganj dashboard (Village Detail tab) - needs: pip install reportlab
(optional, for correct Hindi letter joining:  pip install uharfbuzz)

build_pdf(...) returns (pdf_bytes, note).  note is None or a short warning about fonts.
Fonts: Windows' Nirmala UI / Mangal is used when found (Latin + Hindi). To force a font,
put regular.ttf and bold.ttf in a "fonts" folder next to this file.
"""
from __future__ import annotations

import io
import math
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Flowable, KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

INK = colors.HexColor("#0F1B2D")
MUTED = colors.HexColor("#5B6778")
LINE = colors.HexColor("#D9E0E8")
ACCENT = colors.HexColor("#C2570C")
BLUE = colors.HexColor("#1F4E79")
SOFT = colors.HexColor("#F4F7FA")
SOFT_ACCENT = colors.HexColor("#FCEBDD")
TRACK = colors.HexColor("#E8EDF3")
PALETTE = [colors.HexColor(c) for c in ("#C2570C", "#1F4E79", "#0E7C66", "#7C3AED", "#B45309", "#0369A1")]
MARGIN = 11 * mm

# ------------------------------------------------------------------
# Fonts
# ------------------------------------------------------------------
FONT, FONT_B, _UNICODE = "Helvetica", "Helvetica-Bold", False
HINDI_OK = False

try:
    import uharfbuzz  # noqa: F401
    SHAPING_OK = hasattr(TTFont, "shapable")
except Exception:  # noqa: BLE001
    SHAPING_OK = False


def _has_hindi(font_name):
    try:
        glyphs = pdfmetrics.getFont(font_name).face.charToGlyph
        return 0x0905 in glyphs and 0x41 in glyphs
    except Exception:  # noqa: BLE001
        return False


def _register(reg, bold):
    try:
        is_ttc = reg.suffix.lower() == ".ttc"
        pdfmetrics.registerFont(TTFont("UI", str(reg), **({"subfontIndex": 0} if is_ttc else {})))
        if bold.exists():
            pdfmetrics.registerFont(TTFont("UI-Bold", str(bold), **({"subfontIndex": 0} if bold.suffix.lower() == ".ttc" else {})))
        else:
            pdfmetrics.registerFont(TTFont("UI-Bold", str(reg), **({"subfontIndex": 0} if is_ttc else {})))
        return True
    except Exception:  # noqa: BLE001
        return False


def _setup_fonts():
    global FONT, FONT_B, _UNICODE, HINDI_OK
    here = Path(__file__).resolve().parent / "fonts"
    win = Path(r"C:\Windows\Fonts")
    ff = Path("/usr/share/fonts/truetype/freefont")
    pairs = [
        (here / "regular.ttf", here / "bold.ttf"),
        (here / "NotoSansDevanagari-Regular.ttf", here / "NotoSansDevanagari-Bold.ttf"),
        (win / "Nirmala.ttf", win / "NirmalaB.ttf"),
        (win / "Nirmala.ttc", win / "NirmalaB.ttc"),
        (win / "mangal.ttf", win / "mangalb.ttf"),
        (win / "Kokila.ttf", win / "Kokilab.ttf"),
        (win / "Aparaj.ttf", win / "Aparajb.ttf"),
        (Path("/usr/share/fonts/truetype/noto/NotoSansDevanagari-Regular.ttf"),
         Path("/usr/share/fonts/truetype/noto/NotoSansDevanagari-Bold.ttf")),
        (ff / "FreeSans.ttf", ff / "FreeSansBold.ttf"),
        (win / "segoeui.ttf", win / "segoeuib.ttf"),
        (win / "arial.ttf", win / "arialbd.ttf"),
        (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"), Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
    ]
    first_ok = None
    for reg, bold in pairs:
        if not reg.exists() or not _register(reg, bold):
            continue
        if _has_hindi("UI"):
            FONT, FONT_B, _UNICODE, HINDI_OK = "UI", "UI-Bold", True, True
            return
        if first_ok is None:
            first_ok = (reg, bold)
    if first_ok and _register(*first_ok):
        FONT, FONT_B, _UNICODE = "UI", "UI-Bold", True


_setup_fonts()


def _styles(k=1.0):
    def ps(name, **kw):
        kw.setdefault("fontName", FONT)
        kw.setdefault("textColor", INK)
        kw.setdefault("shaping", 1)  # joins Hindi letters/matras (needs uharfbuzz; ignored if missing)
        kw["fontSize"] = kw["fontSize"] * k
        kw["leading"] = kw["leading"] * k
        return ParagraphStyle(name, **kw)

    return {
        "title": ps("title", fontName=FONT_B, fontSize=15, leading=18, textColor=colors.white),
        "subtitle": ps("subtitle", fontSize=8.5, leading=11, textColor=colors.HexColor("#B8C4D4")),
        "sec": ps("sec", fontName=FONT_B, fontSize=7.8, leading=10, textColor=BLUE),
        "cell": ps("cell", fontSize=7.2, leading=10.2),
        "cellr": ps("cellr", fontSize=7.2, leading=10.2, alignment=TA_RIGHT),
        "cellb": ps("cellb", fontName=FONT_B, fontSize=7.2, leading=10.2),
        "cellbr": ps("cellbr", fontName=FONT_B, fontSize=7.2, leading=10.2, alignment=TA_RIGHT),
        "key": ps("key", fontSize=7.2, leading=10.2, textColor=MUTED),
        "val": ps("val", fontName=FONT_B, fontSize=7.4, leading=10.4, alignment=TA_RIGHT),
        "th": ps("th", fontName=FONT_B, fontSize=6.8, leading=8.2, textColor=MUTED),
        "thr": ps("thr", fontName=FONT_B, fontSize=6.8, leading=8.2, textColor=MUTED, alignment=TA_RIGHT),
        "tv": ps("tv", fontName=FONT_B, fontSize=13, leading=15),
        "tl": ps("tl", fontSize=6.8, leading=8.2, textColor=MUTED),
        "remark": ps("remark", fontSize=8, leading=12, spaceBefore=2),
        "muted": ps("muted", fontSize=7.4, leading=9, textColor=MUTED),
    }


K = 1.0
ST = _styles(K)


def _use_scale(k):
    global K, ST
    K = k
    ST = _styles(k)


# ------------------------------------------------------------------
# Building blocks
# ------------------------------------------------------------------
def clean(v, default="-"):
    if v is None:
        return default
    try:
        if pd.isna(v):
            return default
    except (TypeError, ValueError):
        pass
    s = str(v).strip()
    if s.lower() in ("", "nan", "none", "nat", "<na>", "not available"):
        return default
    if not _UNICODE:
        s = s.encode("latin-1", "replace").decode("latin-1")
    return s


def num(x):
    try:
        if x is None or pd.isna(x):
            return "-"
        return f"{int(x):,}"
    except Exception:  # noqa: BLE001
        return clean(x)


def para(v, style="cell", default="-"):
    return Paragraph(escape(clean(v, default)), ST[style])


def na(text="Data not entered"):
    return Paragraph(escape(text), ST["muted"])


def section(title, width):
    t = Table([[Paragraph(escape(clean(title, "").upper()), ST["sec"])]], colWidths=[width])
    t.setStyle(TableStyle([
        ("LINEBELOW", (0, 0), (-1, -1), 1.2, ACCENT),
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 7 * K), ("BOTTOMPADDING", (0, 0), (-1, -1), 2 * K),
    ]))
    return t


def header(title, subtitle, width):
    rows = [[Paragraph(escape(clean(title, "")), ST["title"])]]
    if clean(subtitle, ""):
        rows.append([Paragraph(escape(clean(subtitle, "")), ST["subtitle"])])
    t = Table(rows, colWidths=[width])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), INK),
        ("LINEBELOW", (0, -1), (-1, -1), 3, ACCENT),
        ("LEFTPADDING", (0, 0), (-1, -1), 10), ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, 0), 8 * K), ("BOTTOMPADDING", (0, -1), (-1, -1), 8 * K),
        ("TOPPADDING", (0, 1), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -2), 1),
    ]))
    return t


def tiles(items, width):
    n = len(items)
    cells = [[[Paragraph(escape(clean(v, "-")), ST["tv"]), Paragraph(escape(clean(l, "")), ST["tl"])] for l, v in items]]
    t = Table(cells, colWidths=[width / n] * n)
    style = [
        ("BOX", (0, 0), (-1, -1), 0.6, LINE), ("INNERGRID", (0, 0), (-1, -1), 0.6, LINE),
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
        ("LEFTPADDING", (0, 0), (-1, -1), 7 * K), ("TOPPADDING", (0, 0), (-1, -1), 5 * K), ("BOTTOMPADDING", (0, 0), (-1, -1), 5 * K),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]
    for i in range(n):
        style.append(("LINEABOVE", (i, 0), (i, 0), 2.4, PALETTE[i % len(PALETTE)]))
    t.setStyle(TableStyle(style))
    return t


def kv_table(pairs, width, key_share=0.42):
    if not pairs:
        return na()
    kw = width * key_share
    t = Table([[para(k, "key"), para(v, "val")] for k, v in pairs], colWidths=[kw, width - kw])
    t.setStyle(TableStyle([
        ("LINEBELOW", (0, 0), (-1, -2), 0.4, LINE),
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 2.2 * K), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2 * K),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    return t


def grid_table(head, rows, widths, right_cols=(), total=False, repeat=True, pad=1.8):
    def cell(v, col, bold=False):
        if isinstance(v, Flowable):
            return v
        style = ("cellb" if bold else "cell") if col not in right_cols else ("cellbr" if bold else "cellr")
        return para(v, style)

    data = [[para(h, "thr" if i in right_cols else "th", "") for i, h in enumerate(head)]]
    for ri, r in enumerate(rows):
        last = total and ri == len(rows) - 1
        data.append([cell(v, ci, last) for ci, v in enumerate(r)])
    t = Table(data, colWidths=widths, repeatRows=1 if repeat else 0)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), TRACK),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, SOFT]),
        ("LINEBELOW", (0, 0), (-1, -1), 0.3, LINE),
        ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), pad * K), ("BOTTOMPADDING", (0, 0), (-1, -1), pad * K),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]
    if total and rows:
        style += [("LINEABOVE", (0, -1), (-1, -1), 1, INK), ("BACKGROUND", (0, -1), (-1, -1), SOFT_ACCENT)]
    t.setStyle(TableStyle(style))
    return t


def block_table(head, rows, widths, n_blocks, per_block, total_w, right_cols=(), gap=4 * mm):
    """Split a long table into side-by-side blocks so it uses fewer pages."""
    if not rows:
        return na()
    per_block = max(1, per_block)
    cw = total_w / n_blocks
    scale = (cw - gap) / float(sum(widths))
    widths = [w * scale for w in widths]
    chunks = [rows[i:i + per_block] for i in range(0, len(rows), per_block)]
    outer = []
    for i in range(0, len(chunks), n_blocks):
        group = [grid_table(head, c, widths, right_cols, pad=0.9) for c in chunks[i:i + n_blocks]]
        group += [""] * (n_blocks - len(group))
        outer.append(group)
    t = Table(outer, colWidths=[cw] * n_blocks)
    t.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return t


def two_col(left, right, col_w, gap=6 * mm):
    t = Table([[left, "", right]], colWidths=[col_w, gap, col_w])
    t.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    return t


class Bars(Flowable):
    """Horizontal bar chart: label, bar, value."""

    def __init__(self, items, width, limit=10, label_share=0.30):
        super().__init__()
        self.items = [(clean(l, "-"), float(v)) for l, v in list(items)[:limit]]
        self.width = width
        self.k = K
        self.row_h = 11.5 * K
        self.label_w = width * label_share
        self.height = self.row_h * len(self.items)

    def wrap(self, aw, ah):
        return self.width, self.height

    def _fit(self, text, size, max_w):
        if pdfmetrics.stringWidth(text, FONT, size) <= max_w:
            return text
        while text and pdfmetrics.stringWidth(text + "..", FONT, size) > max_w:
            text = text[:-1]
        return text + ".."

    def draw(self):
        c, k = self.canv, self.k
        peak = max([v for _, v in self.items] + [1.0])
        val_w = 38 * k
        bar_w = self.width - self.label_w - val_w - 4
        for i, (label, v) in enumerate(self.items):
            y = self.height - (i + 1) * self.row_h + 2.5 * k
            c.setFillColor(INK)
            c.setFont(FONT, 7.2 * k)
            c.drawString(0, y + 0.8 * k, self._fit(label, 7.2 * k, self.label_w - 5))
            c.setFillColor(TRACK)
            c.roundRect(self.label_w, y, bar_w, 6 * k, 3 * k, stroke=0, fill=1)
            c.setFillColor(ACCENT if i == 0 else BLUE)
            c.roundRect(self.label_w, y, max(bar_w * v / peak, 2), 6 * k, 3 * k, stroke=0, fill=1)
            c.setFillColor(INK)
            c.setFont(FONT_B, 7.2 * k)
            c.drawRightString(self.width, y + 0.8 * k, f"{int(round(v)):,}")


def bars(items, width, **kw):
    items = [(l, v) for l, v in items]
    return Bars(items, width, **kw) if items else na()


# ------------------------------------------------------------------
# Document plumbing
# ------------------------------------------------------------------
def _footer(canvas, doc):
    canvas.saveState()
    w, _ = doc.pagesize
    canvas.setStrokeColor(LINE)
    canvas.line(doc.leftMargin, 10 * mm, w - doc.rightMargin, 10 * mm)
    canvas.setFont(FONT, 6.5)
    canvas.setFillColor(MUTED)
    canvas.drawString(doc.leftMargin, 6.8 * mm,
                      f"Nawabganj Vidhan Sabha 121 - Data Dashboard   |   Generated {datetime.now():%d-%m-%Y %H:%M}")
    canvas.drawRightString(w - doc.rightMargin, 6.8 * mm, f"Page {doc.page}")
    canvas.restoreState()


def _build_once(make_story, title):
    last_error = None
    for dense in (True, False):  # side-by-side first, stacked if a block is too tall
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=MARGIN, rightMargin=MARGIN,
                                topMargin=MARGIN, bottomMargin=14 * mm, title=title,
                                author="Nawabganj Vidhan Sabha Dashboard")
        try:
            doc.build(make_story(dense, A4[0] - 2 * MARGIN), onFirstPage=_footer, onLaterPages=_footer)
            return buf.getvalue(), doc.page
        except Exception as exc:  # noqa: BLE001
            last_error = exc
    raise last_error


def _build(make_story, title, scales=()):
    """Normal size first, then the largest font scale that does not add pages."""
    _use_scale(1.0)
    best, pages0 = _build_once(make_story, title)
    try:
        for k in scales:
            _use_scale(k)
            try:
                data, pages = _build_once(make_story, title)
            except Exception:  # noqa: BLE001
                continue
            if pages <= pages0:
                return data
        return best
    finally:
        _use_scale(1.0)


# ------------------------------------------------------------------
# Gram Panchayat / village report
# ------------------------------------------------------------------
def build_pdf(gp_name, block, village_names, B, E, C, P, ground, parties):
    """Return (pdf_bytes, note)."""
    male, female, total = (int(B[c].sum()) for c in ["male_voters", "female_voters", "total_voters"])
    sd = ground.get("survey_date")
    sd = sd.strftime("%d-%m-%Y") if sd is not None and pd.notna(sd) else "-"
    ctot = max(float(C["voters"].sum()), 1.0) if not C.empty else 1.0

    def story(dense, W):
        gap = 6 * mm
        cw = (W - gap) / 2 if dense else W
        s = [header(gp_name, f"Block: {block}   |   Nawabganj Vidhan Sabha 121   |   {len(village_names)} villages", W),
             Spacer(1, 5),
             tiles([("Villages", len(village_names)), ("Booths", len(B)), ("Total voters", f"{total:,}"),
                    ("Male", f"{male:,}"), ("Female", f"{female:,}"), ("Influential persons", len(P))], W),
             Spacer(1, 2)]

        # left: basic + ground report ; right: election + religion
        left = [section("Basic information", cw),
                kv_table([("Block", block), ("Gram Panchayat", gp_name), ("Villages", len(village_names))], cw),
                section("Ground report", cw),
                kv_table([("Present situation", ground.get("present_situation")),
                          ("SC voter inclination", ground.get("sc_toward")),
                          ("Behavior", ground.get("behavior")),
                          ("Survey executive", ground.get("executive")),
                          ("Survey date", sd)], cw, 0.45),
                section("Main problem", cw), para(ground.get("problem"), "remark"),
                section("Remark", cw), para(ground.get("remark"), "remark")]

        right = [section("Election 2022 - votes by party", cw)]
        if E.empty:
            right.append(na())
        else:
            tv = E[parties].sum().sort_values(ascending=False)
            right += [bars([(p, int(v)) for p, v in tv.items()], cw),
                      kv_table([("Total votes", f"{int(tv.sum()):,}"), ("Most votes", tv.index[0]),
                                ("Booths with result", f"{len(E)} / {len(B)}")], cw)]
        right.append(section("Religion (voters)", cw))
        if C.empty:
            right.append(na())
        else:
            rt = C.groupby("religion")["voters"].sum().sort_values(ascending=False)
            right.append(bars([(r, int(v)) for r, v in rt.items()], cw, limit=6))

        s += [two_col(left, right, cw, gap)] if dense else left + right

        # villages (3 blocks side by side)
        s.append(section(f"Villages in this Gram Panchayat ({len(village_names)})", W))
        vrows = [[str(i), n] for i, n in enumerate(village_names, 1)]
        s.append(block_table(["#", "Village"], vrows, [8, 40], 3, min(math.ceil(len(vrows) / 3), 40), W))

        # booths
        s.append(section(f"Booth details ({len(B)} booths)", W))
        if B.empty:
            s.append(na())
        else:
            rows = [[r.Village, r.booth_id, num(r.booth_no_old), num(r.booth_no_new), num(r.male_voters),
                     num(r.female_voters), num(r.total_voters), r.booth_condition] for r in B.itertuples()]
            rows.append(["Total", "", "", "", f"{male:,}", f"{female:,}", f"{total:,}", ""])
            widths = [W * x for x in (0.20, 0.14, 0.07, 0.07, 0.10, 0.10, 0.10, 0.22)]
            s.append(grid_table(["Village", "Booth ID", "Old", "New", "Male", "Female", "Total", "Condition"],
                                rows, widths, right_cols=(2, 3, 4, 5, 6), total=True))

        # election by booth
        s.append(section("Election 2022 - booth-wise votes", W))
        if E.empty:
            s.append(na())
        else:
            rows = [[r["Village"], r["booth_id"], *[num(r[p]) for p in parties], r[parties].astype(float).idxmax()]
                    for _, r in E.iterrows()]
            tv = E[parties].sum()
            rows.append(["Total", "", *[f"{int(tv[p]):,}" for p in parties], tv.idxmax()])
            widths = [W * x for x in (0.22, 0.16, *([0.10] * len(parties)), 0.22 - 0.0)]
            widths[-1] = W - sum(widths[:-1])
            s.append(grid_table(["Village", "Booth ID", *parties, "Winner"], rows, widths,
                                right_cols=tuple(range(2, 2 + len(parties))), total=True))

        # caste
        s.append(section("Caste / community", W))
        if C.empty:
            s.append(na())
        else:
            d = (C.groupby(["caste_name", "religion"], as_index=False)["voters"].sum()
                 .sort_values("voters", ascending=False))
            rows = [[str(i), r.caste_name, r.religion, f"{int(r.voters):,}", f"{r.voters / ctot * 100:.1f}%"]
                    for i, r in enumerate(d.itertuples(), 1)]
            s.append(block_table(["#", "Caste", "Religion", "Voters", "Share"], rows, [8, 34, 16, 16, 14],
                                 2, min(math.ceil(len(rows) / 2), 40), W, right_cols=(3, 4)))

        # persons
        s.append(section(f"Influential persons ({len(P)})", W))
        if P.empty:
            s.append(na())
        else:
            rows = [[str(i), r.Village, r.name, r.role, r.mobile, r.party, r.caste, r.like]
                    for i, r in enumerate(P.itertuples(), 1)]
            widths = [W * x for x in (0.04, 0.14, 0.20, 0.14, 0.12, 0.12, 0.12, 0.12)]
            s.append(grid_table(["#", "Village", "Name", "Role", "Mobile", "Party", "Caste", "Like"], rows, widths))
        return s

    data = _build(story, f"{gp_name} - report", (1.2, 1.1))

    note = None
    if not HINDI_OK:
        note = ("Devanagari font nahi mila - PDF me Hindi text '?' dikhega. "
                "'fonts' folder me regular.ttf / bold.ttf (Hindi font) rakhein.")
    elif not SHAPING_OK:
        note = "Hindi matras theek se jodne ke liye: pip install -U reportlab uharfbuzz"
    return data, note