#!/usr/bin/env python3
"""Shared native OOXML drawing, table, unified typography, and theme helpers."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from lxml import etree
from PIL import ImageFont
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

PX_TO_EMU = 9525  # 1280px x 720px = 12,192,000 x 6,858,000 EMU
CANVAS_W_PX = 1280
CANVAS_H_PX = 720
CONTENT_X = 64
CONTENT_Y = 105
CONTENT_W = 1152
CONTENT_BOTTOM = 670

CJK_FONT_CANDIDATES = (
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "C:/Windows/Fonts/msyh.ttc",
)
MONO_FONT_CANDIDATES = (
    "/System/Library/Fonts/Menlo.ttc",
    "/System/Library/Fonts/SFNSMono.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
    "C:/Windows/Fonts/consola.ttf",
)


def find_font_file(candidates: tuple[str, ...]) -> str | None:
    """Return the first existing font file path from candidate locations."""
    for path in candidates:
        if Path(path).is_file():
            return path
    return None


def hex_to_rgb(val: str | None, default: tuple[int, int, int] = (30, 41, 59)) -> tuple[int, int, int]:
    """Convert a 6-digit hex color string to an `(r, g, b)` tuple."""
    if not val or len(val) < 6:
        return default
    try:
        return int(val[0:2], 16), int(val[2:4], 16), int(val[4:6], 16)
    except ValueError:
        return default


class FontCache:
    """Lazy cross-platform Pillow font cache for CJK and monospace faces."""

    def __init__(self) -> None:
        self.cjk_path = find_font_file(CJK_FONT_CANDIDATES)
        self.mono_path = find_font_file(MONO_FONT_CANDIDATES) or self.cjk_path
        self._cache: dict[tuple[bool, bool, int], ImageFont.FreeTypeFont | ImageFont.ImageFont] = {}

    def get(self, size_px: int, *, mono: bool = False, bold: bool = False):
        sz = max(8, int(round(size_px)))
        key = (mono, bold, sz)
        if key in self._cache:
            return self._cache[key]
        path = self.mono_path if mono else self.cjk_path
        if path:
            # macOS .ttc packs Regular at index 0 and Bold/W6 at index 1 (Menlo) or 2 (Hiragino Sans GB).
            indices = ((1, 0) if mono else (2, 1, 0)) if bold else (0,)
            for idx in indices:
                try:
                    font = ImageFont.truetype(path, sz, index=idx)
                    self._cache[key] = font
                    return font
                except Exception:
                    continue
            try:
                font = ImageFont.truetype(path, sz)
                self._cache[key] = font
                return font
            except Exception:
                pass
        font = ImageFont.load_default()
        self._cache[key] = font
        return font


def wrap_text_lines(draw, text: str, font, max_w: float) -> list[str]:
    """Wrap `text` into display lines whose rendered width stays within `max_w`."""
    if max_w <= 10:
        return [text]
    lines: list[str] = []
    for raw_line in text.split("\n"):
        if not raw_line:
            lines.append("")
            continue
        cur = ""
        for ch in raw_line:
            cand = cur + ch
            if cur and draw.textlength(cand, font=font) > max_w:
                lines.append(cur)
                cur = ch
            else:
                cur = cand
        if cur:
            lines.append(cur)
    return lines or [""]


def px(val: float) -> int:
    """Convert 1280x720 canvas pixels to OOXML EMUs."""
    return int(round(val * PX_TO_EMU))


def emu_to_px(val: int | float) -> float:
    return float(val) / PX_TO_EMU


@dataclass(frozen=True)
class ThemePalette:
    name: str
    font_regular: str
    font_bold: str
    font_mono: str
    canvas_bg: str = "FFFFFF"
    header_bg: str = "F3F5F8"
    primary: str = "327BFA"
    navy: str = "1E3A8A"
    ink: str = "1E293B"
    muted: str = "64748B"
    border: str = "D6E2F5"
    tones: dict[str, tuple[str, str, str]] = None  # fill, border, accent

    def tone(self, key: str | None) -> tuple[str, str, str]:
        table = self.tones or DEFAULT_TONES
        return table.get(key or "blue", table["blue"])


DEFAULT_TONES: dict[str, tuple[str, str, str]] = {
    "blue": ("F4F7FC", "CBDDF9", "2563EB"),
    "navy": ("EFF4FF", "BFD3FA", "1E3A8A"),
    "green": ("F0FAF5", "B8E6CF", "15803D"),
    "amber": ("FFF8F0", "F6D7B0", "C2571A"),
    "slate": ("F8FAFC", "DCE3EE", "475569"),
}

THEMES: dict[str, ThemePalette] = {
    "academic-blue": ThemePalette(
        name="academic-blue",
        font_regular="Microsoft YaHei",
        font_bold="Microsoft YaHei",
        font_mono="Consolas",
        primary="2563EB",
        navy="1E3A8A",
        tones=DEFAULT_TONES,
    ),
    "academic-slate": ThemePalette(
        name="academic-slate",
        font_regular="Microsoft YaHei",
        font_bold="Microsoft YaHei",
        font_mono="Consolas",
        primary="0F766E",
        navy="1E293B",
        border="CBD5E1",
        tones={
            **DEFAULT_TONES,
            "blue": ("F0FDFA", "99F6E4", "0F766E"),
            "navy": ("F1F5F9", "CBD5E1", "1E293B"),
        },
    ),
}


def set_run_font(
    run,
    font_regular: str,
    font_bold: str | None = None,
    *,
    size_pt: float = 14.0,
    bold: bool = False,
    color_hex: str = "1E293B",
    lang: str = "zh-CN",
) -> None:
    """Bind latin, ea, and cs typefaces identically so CJK runs never silently drift."""
    face = font_bold if (bold and font_bold) else font_regular
    run.font.name = face
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color_hex)

    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", lang)
    rPr.set("altLang", "en-US")
    for slot in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(slot))
        if el is None:
            el = etree.SubElement(rPr, qn(slot))
        el.set("typeface", face)


def set_shape_fill(shape, hex_color: str | None) -> None:
    if hex_color is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(hex_color)


def set_shape_line(shape, hex_color: str | None, width_pt: float = 1.0, dashed: bool = False) -> None:
    if hex_color is None or width_pt <= 0:
        shape.line.fill.background()
        return
    shape.line.color.rgb = RGBColor.from_string(hex_color)
    shape.line.width = Pt(width_pt)
    if dashed:
        spPr = shape._element.spPr
        ln = spPr.find(qn("a:ln"))
        if ln is not None:
            dash = ln.find(qn("a:prstDash"))
            if dash is None:
                dash = etree.SubElement(ln, qn("a:prstDash"))
            dash.set("val", "dash")


def add_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: str | None = "FFFFFF",
    line: str | None = None,
    line_pt: float = 1.0,
    dashed: bool = False,
    radius: float | None = 0.04,
):
    """Add a clean rectangle or subtle rounded rectangle."""
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius is not None else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, px(x), px(y), px(w), px(h))
    if radius is not None and len(shp.adjustments) > 0:
        shp.adjustments[0] = radius
    set_shape_fill(shp, fill)
    set_shape_line(shp, line, width_pt=line_pt, dashed=dashed)
    shp.shadow.inherit = False
    return shp


def add_oval(slide, x: float, y: float, d: float, *, fill: str, line: str | None = None, line_pt: float = 1.0):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, px(x), px(y), px(d), px(d))
    set_shape_fill(shp, fill)
    set_shape_line(shp, line, width_pt=line_pt)
    shp.shadow.inherit = False
    return shp


def add_text_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    lines: list[dict] | str,
    theme: ThemePalette,
    *,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margin_x: float = 4.0,
    margin_y: float = 2.0,
    line_spacing: float = 1.22,
):
    """Add a multi-paragraph styled textbox using unified theme typography."""
    tb = slide.shapes.add_textbox(px(x), px(y), px(w), px(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = px(margin_x)
    tf.margin_right = px(margin_x)
    tf.margin_top = px(margin_y)
    tf.margin_bottom = px(margin_y)

    items = [{"text": lines}] if isinstance(lines, str) else lines
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = item.get("align", align)
        p.space_before = Pt(item.get("space_before", 0 if idx == 0 else 4))
        p.space_after = Pt(item.get("space_after", 0))
        p.line_spacing = item.get("line_spacing", line_spacing)
        runs_spec = item.get("runs") or [{
            "text": item.get("text", ""),
            "size": item.get("size", 14.0),
            "bold": item.get("bold", False),
            "color": item.get("color", theme.ink),
            "mono": item.get("mono", False),
        }]
        for rspec in runs_spec:
            r = p.add_run()
            r.text = str(rspec.get("text", ""))
            mono = rspec.get("mono", False)
            f_reg = theme.font_mono if mono else theme.font_regular
            f_bld = theme.font_mono if mono else theme.font_bold
            set_run_font(
                r,
                f_reg,
                f_bld,
                size_pt=float(rspec.get("size", 14.0)),
                bold=bool(rspec.get("bold", False)),
                color_hex=str(rspec.get("color", theme.ink)),
            )
    return tb


def add_pill(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    theme: ThemePalette,
    *,
    fill: str,
    text_color: str,
    size_pt: float = 12.0,
    bold: bool = True,
):
    pill = add_box(slide, x, y, w, h, fill=fill, line=None, radius=0.5)
    tf = pill.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = px(6)
    tf.margin_right = px(6)
    tf.margin_top = 0
    tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    set_run_font(r, theme.font_regular, theme.font_bold, size_pt=size_pt, bold=bold, color_hex=text_color)
    return pill


def add_takeaway_banner(slide, text: str, theme: ThemePalette) -> None:
    if not text:
        return
    add_box(slide, CONTENT_X, CONTENT_Y, CONTENT_W, 44, fill="EEF4FF", line=None, radius=0.06)
    add_box(slide, CONTENT_X, CONTENT_Y, 6, 44, fill=theme.navy, line=None, radius=None)
    add_text_box(
        slide,
        CONTENT_X + 18,
        CONTENT_Y + 4,
        CONTENT_W - 28,
        36,
        [{"text": text, "size": 15.0, "bold": True, "color": theme.navy}],
        theme,
        anchor=MSO_ANCHOR.MIDDLE,
    )


def add_arrow_connector(slide, x1: float, y1: float, x2: float, y2: float, color_hex: str, width_pt: float = 1.75):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, px(x1), px(y1), px(x2), px(y2))
    conn.line.color.rgb = RGBColor.from_string(color_hex)
    conn.line.width = Pt(width_pt)
    ln = conn.line._get_or_add_ln()
    tail = ln.find(qn("a:tailEnd"))
    if tail is None:
        tail = etree.SubElement(ln, qn("a:tailEnd"))
    tail.set("type", "triangle")
    tail.set("w", "med")
    tail.set("len", "med")
    return conn


def _style_cell_xml(cell, fill_hex: str, border_bottom_hex: str | None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
    tcPr.set("anchor", "ctr")
    sf = etree.SubElement(tcPr, qn("a:solidFill"))
    clr = etree.SubElement(sf, qn("a:srgbClr"))
    clr.set("val", fill_hex)

    for border_tag in ("a:lnL", "a:lnR", "a:lnT"):
        ln = etree.SubElement(tcPr, qn(border_tag))
        etree.SubElement(ln, qn("a:noFill"))
    lnB = etree.SubElement(tcPr, qn("a:lnB"))
    if border_bottom_hex:
        lnB.set("w", "9525")
        bsf = etree.SubElement(lnB, qn("a:solidFill"))
        bclr = etree.SubElement(bsf, qn("a:srgbClr"))
        bclr.set("val", border_bottom_hex)
    else:
        etree.SubElement(lnB, qn("a:noFill"))


def add_styled_table(
    slide,
    headers: list[str],
    rows: list[list[str]],
    x: float,
    y: float,
    w: float,
    h: float,
    theme: ThemePalette,
    *,
    col_weights: list[float] | None = None,
    highlight_rows: list[int] | None = None,
    font_size: float = 12.5,
):
    """Create a genuine editable PowerPoint <a:tbl> with clean flat borders and unified fonts."""
    n_rows = 1 + len(rows)
    n_cols = len(headers)
    frame = slide.shapes.add_table(n_rows, n_cols, px(x), px(y), px(w), px(h))
    tbl = frame.table
    tbl.first_row = True
    tbl.horz_banding = True

    # Strip PowerPoint built-in table style ID so explicit cell fills render predictably everywhere.
    tblPr = tbl._tbl.find(qn("a:tblPr"))
    if tblPr is not None:
        style_id = tblPr.find(qn("a:tableStyleId"))
        if style_id is not None:
            tblPr.remove(style_id)

    weights = col_weights if (col_weights and len(col_weights) == n_cols) else [1.0] * n_cols
    w_sum = sum(weights) or 1.0
    for ci, wt in enumerate(weights):
        tbl.columns[ci].width = px(w * (wt / w_sum))

    row_h_px = max(32.0, h / max(1, n_rows))
    for ri in range(n_rows):
        tbl.rows[ri].height = px(row_h_px)

    hl_set = set(highlight_rows or ())
    all_rows = [headers, *rows]
    for ri, row_vals in enumerate(all_rows):
        is_hdr = ri == 0
        is_hl = (ri - 1) in hl_set
        bg = theme.primary if is_hdr else ("ECFDF5" if is_hl else ("FFFFFF" if ri % 2 == 1 else "F8FAFC"))
        fg = "FFFFFF" if is_hdr else ("15803D" if is_hl else theme.ink)
        border_b = None if is_hdr else ("A7F3D0" if is_hl else "E2E8F0")

        for ci in range(n_cols):
            cell = tbl.cell(ri, ci)
            _style_cell_xml(cell, bg, border_b)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = px(10)
            cell.margin_right = px(10)
            cell.margin_top = px(5)
            cell.margin_bottom = px(5)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if is_hdr else PP_ALIGN.LEFT
            p.space_before = 0
            p.space_after = 0
            p.line_spacing = 1.15
            r = p.add_run()
            r.text = str(row_vals[ci]) if ci < len(row_vals) else ""
            set_run_font(
                r,
                theme.font_regular,
                theme.font_bold,
                size_pt=font_size,
                bold=(is_hdr or is_hl or ci == 0),
                color_hex=fg,
            )
    return frame
