#!/usr/bin/env python3
"""Shared native OOXML drawing, inline rich-text markup, layout components, and typography helpers."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
from typing import Any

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
CONTENT_X = 56
CONTENT_Y = 102
CONTENT_W = 1168
CONTENT_BOTTOM = 674

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS = {"a": NS_A, "p": NS_P}

RICH_TOKEN_RE = re.compile(r"(\*\*[^*\n]+?\*\*|!![^!\n]+?!!|`[^`\n]+?`)")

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
    clean = val.lstrip("#")
    if len(clean) < 6:
        return default
    try:
        return int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16)
    except ValueError:
        return default


class FontCache:
    """Lazy cross-platform Pillow font cache for CJK and monospace faces."""

    def __init__(self) -> None:
        self.cjk_path = find_font_file(CJK_FONT_CANDIDATES)
        self.mono_path = find_font_file(MONO_FONT_CANDIDATES) or self.cjk_path
        self._cache: dict[tuple[bool, bool, int], ImageFont.FreeTypeFont | ImageFont.ImageFont] = {}

    def get(self, size_px: int | float, *, mono: bool = False, bold: bool = False):
        sz = max(8, int(round(size_px)))
        key = (mono, bold, sz)
        if key in self._cache:
            return self._cache[key]
        path = self.mono_path if mono else self.cjk_path
        if path:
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
    navy: str = "0339A6"
    primary: str = "1D4ED8"
    border_blue: str = "2E5BB8"
    crimson: str = "C00000"
    amber: str = "B45309"
    green: str = "15803D"
    teal: str = "0F766E"
    rose: str = "D95B72"
    ink: str = "1E293B"
    muted: str = "475569"
    panel_bg: str = "F5F8FD"
    lane_bg: str = "F3F5F8"
    border: str = "CBD5E1"
    tones: dict[str, tuple[str, str, str]] = None  # fill, border, accent

    def tone(self, key: str | None) -> tuple[str, str, str]:
        table = self.tones or DEFAULT_TONES
        return table.get(key or "navy", table["navy"])


DEFAULT_TONES: dict[str, tuple[str, str, str]] = {
    "navy": ("F5F8FD", "2E5BB8", "0339A6"),
    "blue": ("F7FAFF", "60A5FA", "1D4ED8"),
    "green": ("F4FBF7", "6EE7B7", "15803D"),
    "teal": ("F2FBF9", "5EEAD4", "0F766E"),
    "amber": ("FFFBEB", "FCD34D", "B45309"),
    "rose": ("FFF5F7", "F4A4B4", "D95B72"),
    "crimson": ("FEF2F2", "FCA5A5", "C00000"),
    "slate": ("F8FAFC", "CBD5E1", "475569"),
    "dark": ("3B3838", "3B3838", "FFFFFF"),
}

THEMES: dict[str, ThemePalette] = {
    "academic-blue": ThemePalette(
        name="academic-blue",
        font_regular="Microsoft YaHei",
        font_bold="Microsoft YaHei",
        font_mono="Consolas",
        navy="0339A6",
        primary="1D4ED8",
        border_blue="2E5BB8",
        crimson="C00000",
        tones=DEFAULT_TONES,
    ),
    "academic-slate": ThemePalette(
        name="academic-slate",
        font_regular="Microsoft YaHei",
        font_bold="Microsoft YaHei",
        font_mono="Consolas",
        navy="0F4C5C",
        primary="0F766E",
        border_blue="2A6F7D",
        crimson="B91C1C",
        border="CBD5E1",
        tones={
            **DEFAULT_TONES,
            "navy": ("F2F8F9", "2A6F7D", "0F4C5C"),
            "blue": ("F0FDFA", "5EEAD4", "0F766E"),
        },
    ),
}


def clear_shape_effects(shape) -> None:
    """Remove default theme drop-shadows and <p:style> overrides for razor-sharp rendering."""
    el = shape._element
    for st in el.findall("p:style", NS):
        el.remove(st)
    spPr = el.find("p:spPr", NS)
    if spPr is not None:
        for ef in spPr.findall("a:effectLst", NS):
            spPr.remove(ef)
    for rPr in el.findall(".//a:rPr", NS):
        for ef in rPr.findall("a:effectLst", NS):
            rPr.remove(ef)
    try:
        shape.shadow.inherit = False
    except Exception:
        pass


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
    clean_hex = color_hex.lstrip("#")
    face = font_bold if (bold and font_bold) else font_regular
    run.font.name = face
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(clean_hex)

    rPr = run._r.get_or_add_rPr()
    rPr.set("b", "1" if bold else "0")
    rPr.set("lang", lang)
    rPr.set("altLang", "en-US")
    for slot in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(slot))
        if el is None:
            el = etree.SubElement(rPr, qn(slot))
        el.set("typeface", face)


def _set_def_rpr(parent, face: str, *, size_pt: float, bold: bool, color_hex: str) -> None:
    for old in parent.findall("a:defRPr", NS):
        parent.remove(old)
    defRPr = etree.SubElement(parent, f"{{{NS_A}}}defRPr")
    defRPr.set("sz", str(int(round(size_pt * 100))))
    defRPr.set("b", "1" if bold else "0")
    defRPr.set("lang", "zh-CN")
    defRPr.set("altLang", "en-US")
    sf = etree.SubElement(defRPr, f"{{{NS_A}}}solidFill")
    clr = etree.SubElement(sf, f"{{{NS_A}}}srgbClr")
    clr.set("val", color_hex.lstrip("#"))
    for tag in ("latin", "ea", "cs"):
        el = etree.SubElement(defRPr, f"{{{NS_A}}}{tag}")
        el.set("typeface", face)


def parse_rich_runs(
    spec: Any,
    default_size: float,
    theme: ThemePalette,
    *,
    color: str | None = None,
    bold: bool = False,
) -> list[dict[str, Any]]:
    """Parse `**navy**`, `!!crimson!!`, and `` `mono` `` markers or explicit run tuples/dicts."""
    base_color = (color or theme.ink).lstrip("#")
    on_dark = base_color.upper() == "FFFFFF"

    if isinstance(spec, list):
        out: list[dict[str, Any]] = []
        for item in spec:
            if isinstance(item, tuple):
                txt = str(item[0])
                sz = float(item[1]) if len(item) > 1 and item[1] is not None else default_size
                bld = bool(item[2]) if len(item) > 2 else bold
                clr = str(item[3]).lstrip("#") if len(item) > 3 and item[3] else base_color
                mono = bool(item[4]) if len(item) > 4 else False
                out.append({"text": txt, "size": sz, "bold": bld, "color": clr, "mono": mono})
            elif isinstance(item, dict):
                out.append({
                    "text": str(item.get("text", "")),
                    "size": float(item.get("size", default_size)),
                    "bold": bool(item.get("bold", bold)),
                    "color": str(item.get("color", base_color)).lstrip("#"),
                    "mono": bool(item.get("mono", False)),
                })
            else:
                out.extend(parse_rich_runs(str(item), default_size, theme, color=base_color, bold=bold))
        return out or [{"text": "", "size": default_size, "bold": bold, "color": base_color, "mono": False}]

    raw = str(spec or "")
    runs: list[dict[str, Any]] = []
    pos = 0
    for m in RICH_TOKEN_RE.finditer(raw):
        if m.start() > pos:
            runs.append({"text": raw[pos:m.start()], "size": default_size, "bold": bold, "color": base_color, "mono": False})
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            runs.append({
                "text": tok[2:-2],
                "size": default_size,
                "bold": True,
                "color": "FFFFFF" if on_dark else theme.navy,
                "mono": False,
            })
        elif tok.startswith("!!") and tok.endswith("!!"):
            runs.append({
                "text": tok[2:-2],
                "size": default_size,
                "bold": True,
                "color": "FEF08A" if on_dark else theme.crimson,
                "mono": False,
            })
        elif tok.startswith("`") and tok.endswith("`"):
            runs.append({
                "text": tok[1:-1],
                "size": default_size,
                "bold": bold,
                "color": "E2E8F0" if on_dark else "0F172A",
                "mono": True,
            })
        pos = m.end()
    if pos < len(raw):
        runs.append({"text": raw[pos:], "size": default_size, "bold": bold, "color": base_color, "mono": False})
    return runs or [{"text": "", "size": default_size, "bold": bold, "color": base_color, "mono": False}]


def _normalize_paragraphs(
    content: Any,
    *,
    default_size: float,
    theme: ThemePalette,
    default_color: str | None = None,
    default_bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    line_spacing: float = 1.18,
) -> list[dict[str, Any]]:
    base_color = (default_color or theme.ink).lstrip("#")
    if isinstance(content, str):
        raw_items = content.split("\n") if "\n" in content else [content]
    elif isinstance(content, list):
        if content and all(isinstance(el, tuple) and len(el) >= 2 and isinstance(el[1], (int, float)) for el in content):
            # Single paragraph written directly as list of run tuples
            raw_items = [{"runs": content}]
        else:
            raw_items = content
    else:
        raw_items = [str(content or "")]

    paras: list[dict[str, Any]] = []
    for idx, item in enumerate(raw_items):
        if isinstance(item, dict):
            p_size = float(item.get("size", default_size))
            p_color = str(item.get("color", base_color)).lstrip("#")
            p_bold = bool(item.get("bold", default_bold))
            p_src = item.get("runs") if "runs" in item else item.get("text", "")
            runs = parse_rich_runs(p_src, p_size, theme, color=p_color, bold=p_bold)
            paras.append({
                "runs": runs,
                "align": item.get("align", align),
                "line_spacing": float(item.get("line_spacing", line_spacing)),
                "space_before": float(item.get("space_before", 0.0 if idx == 0 else 2.5)),
                "space_after": float(item.get("space_after", 0.0)),
            })
        elif isinstance(item, tuple) and len(item) >= 2 and isinstance(item[1], (int, float)):
            runs = parse_rich_runs([item], default_size, theme, color=base_color, bold=default_bold)
            paras.append({
                "runs": runs,
                "align": align,
                "line_spacing": line_spacing,
                "space_before": 0.0 if idx == 0 else 2.5,
                "space_after": 0.0,
            })
        else:
            runs = parse_rich_runs(item, default_size, theme, color=base_color, bold=default_bold)
            paras.append({
                "runs": runs,
                "align": align,
                "line_spacing": line_spacing,
                "space_before": 0.0 if idx == 0 else 2.5,
                "space_after": 0.0,
            })
    return paras or [{
        "runs": [{"text": "", "size": default_size, "bold": default_bold, "color": base_color, "mono": False}],
        "align": align,
        "line_spacing": line_spacing,
        "space_before": 0.0,
        "space_after": 0.0,
    }]


def populate_text_frame(
    tf,
    content: Any,
    theme: ThemePalette,
    *,
    size_pt: float = 12.5,
    color: str | None = None,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margin_x: float = 6.0,
    margin_y: float = 3.0,
    line_spacing: float = 1.18,
    word_wrap: bool = True,
) -> None:
    """Populate `tf` cleanly with rich-text paragraphs, `<a:noAutofit/>`, and bound fonts."""
    tf.clear()
    tf.word_wrap = word_wrap
    tf.vertical_anchor = anchor
    tf.margin_left = px(margin_x)
    tf.margin_right = px(margin_x)
    tf.margin_top = px(margin_y)
    tf.margin_bottom = px(margin_y)

    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    if bodyPr is not None:
        bodyPr.set("wrap", "square" if word_wrap else "none")
        for tag in ("a:spAutoFit", "a:normAutofit"):
            for el in bodyPr.findall(qn(tag)):
                bodyPr.remove(el)
        if bodyPr.find(qn("a:noAutofit")) is None:
            etree.SubElement(bodyPr, qn("a:noAutofit"))

    paras = _normalize_paragraphs(
        content,
        default_size=size_pt,
        theme=theme,
        default_color=color,
        default_bold=bold,
        align=align,
        line_spacing=line_spacing,
    )
    for idx, pspec in enumerate(paras):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = pspec["align"]
        p.line_spacing = pspec["line_spacing"]
        p.space_before = Pt(pspec["space_before"])
        p.space_after = Pt(pspec["space_after"])

        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn("a:buNone")) is None:
            etree.SubElement(pPr, qn("a:buNone"))
        r0 = pspec["runs"][0]
        _set_def_rpr(
            pPr,
            theme.font_bold if (r0["bold"] and not r0["mono"]) else (theme.font_mono if r0["mono"] else theme.font_regular),
            size_pt=r0["size"],
            bold=r0["bold"],
            color_hex=r0["color"],
        )
        for rspec in pspec["runs"]:
            r = p.add_run()
            r.text = rspec["text"]
            mono = bool(rspec.get("mono", False))
            f_reg = theme.font_mono if mono else theme.font_regular
            f_bld = theme.font_mono if mono else theme.font_bold
            set_run_font(
                r,
                f_reg,
                f_bld,
                size_pt=float(rspec["size"]),
                bold=bool(rspec["bold"]),
                color_hex=str(rspec["color"]),
            )


def set_shape_fill(shape, hex_color: str | None) -> None:
    if hex_color is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(hex_color.lstrip("#"))


def set_shape_line(shape, hex_color: str | None, width_pt: float = 1.0, dashed: bool = False) -> None:
    if hex_color is None or width_pt <= 0:
        shape.line.fill.background()
        return
    shape.line.color.rgb = RGBColor.from_string(hex_color.lstrip("#"))
    shape.line.width = Pt(width_pt)
    spPr = shape._element.spPr
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        for old in ln.findall(qn("a:prstDash")):
            ln.remove(old)
        dash = etree.SubElement(ln, qn("a:prstDash"))
        dash.set("val", "dash" if dashed else "solid")


def add_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: str | None = "FFFFFF",
    line: str | None = None,
    line_pt: float = 1.2,
    dashed: bool = False,
    radius: float | None = 0.04,
    shape_type=None,
):
    """Add a shadow-free rectangle, rounded rectangle, or arbitrary `MSO_SHAPE`."""
    st = shape_type if shape_type is not None else (MSO_SHAPE.ROUNDED_RECTANGLE if radius is not None else MSO_SHAPE.RECTANGLE)
    shp = slide.shapes.add_shape(st, px(x), px(y), px(w), px(h))
    if st == MSO_SHAPE.ROUNDED_RECTANGLE and radius is not None and len(shp.adjustments) > 0:
        shp.adjustments[0] = radius
    set_shape_fill(shp, fill)
    set_shape_line(shp, line, width_pt=line_pt, dashed=dashed)
    clear_shape_effects(shp)
    return shp


def add_rich_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    content: Any,
    theme: ThemePalette,
    *,
    fill: str | None = "FFFFFF",
    line: str | None = "CBD5E1",
    line_pt: float = 1.2,
    dashed: bool = False,
    radius: float | None = 0.05,
    shape_type=None,
    size_pt: float = 12.0,
    color: str | None = None,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.CENTER,
    anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    margin_x: float = 8.0,
    margin_y: float = 4.0,
    line_spacing: float = 1.16,
    word_wrap: bool = True,
):
    """Add a styled box carrying inline rich-text paragraphs directly in its frame."""
    shp = add_box(
        slide, x, y, w, h,
        fill=fill, line=line, line_pt=line_pt, dashed=dashed, radius=radius, shape_type=shape_type,
    )
    populate_text_frame(
        shp.text_frame,
        content,
        theme,
        size_pt=size_pt,
        color=color,
        bold=bold,
        align=align,
        anchor=anchor,
        margin_x=margin_x,
        margin_y=margin_y,
        line_spacing=line_spacing,
        word_wrap=word_wrap,
    )
    return shp


def add_text_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    content: Any,
    theme: ThemePalette,
    *,
    size_pt: float = 12.5,
    color: str | None = None,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margin_x: float = 4.0,
    margin_y: float = 2.0,
    line_spacing: float = 1.2,
    word_wrap: bool = True,
):
    """Add a borderless multi-paragraph rich textbox with unified typography."""
    tb = slide.shapes.add_textbox(px(x), px(y), px(w), px(h))
    clear_shape_effects(tb)
    populate_text_frame(
        tb.text_frame,
        content,
        theme,
        size_pt=size_pt,
        color=color,
        bold=bold,
        align=align,
        anchor=anchor,
        margin_x=margin_x,
        margin_y=margin_y,
        line_spacing=line_spacing,
        word_wrap=word_wrap,
    )
    return tb


def add_pill(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: Any,
    theme: ThemePalette,
    *,
    fill: str,
    text_color: str = "FFFFFF",
    line: str | None = None,
    line_pt: float = 1.0,
    size_pt: float = 11.5,
    bold: bool = True,
):
    return add_rich_box(
        slide,
        x,
        y,
        w,
        h,
        text,
        theme,
        fill=fill,
        line=line,
        line_pt=line_pt,
        radius=0.48,
        size_pt=size_pt,
        color=text_color,
        bold=bold,
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
        margin_x=6.0,
        margin_y=1.0,
        line_spacing=1.05,
        word_wrap=False,
    )


def add_takeaway_banner(
    slide,
    text: Any,
    theme: ThemePalette,
    *,
    x: float = CONTENT_X,
    y: float = CONTENT_Y,
    w: float = CONTENT_W,
    h: float = 40.0,
    size_pt: float = 13.5,
) -> None:
    if not text:
        return
    add_box(slide, x, y, w, h, fill="EEF4FF", line="D6E2F5", line_pt=1.0, radius=0.08)
    add_box(slide, x, y, 6, h, fill=theme.navy, line=None, radius=None)
    add_text_box(
        slide,
        x + 14,
        y + 2,
        w - 22,
        h - 4,
        text,
        theme,
        size_pt=size_pt,
        color=theme.ink,
        bold=True,
        align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.MIDDLE,
        margin_x=4.0,
        margin_y=1.0,
        word_wrap=True,
    )


def add_header_card(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    title: str,
    theme: ThemePalette,
    *,
    tone: str = "navy",
    header_fill: str | None = None,
    header_text_color: str = "FFFFFF",
    body_fill: str = "F6F9FE",
    border_color: str | None = None,
    border_pt: float = 1.25,
    dashed: bool = False,
    header_h: float = 34.0,
    crown: bool = False,
    crown_ratio: float = 0.78,
    title_size: float = 13.5,
    pad: float = 10.0,
) -> tuple[Any, Any, tuple[float, float, float, float]]:
    """Draw a container card with a solid colored header bar and return `(outer, header, body_rect)`."""
    _, t_bdr, t_acc = theme.tone(tone)
    hdr_hex = (header_fill or t_acc).lstrip("#")
    bdr_hex = (border_color or t_bdr).lstrip("#")

    if crown:
        crown_overlap = round(header_h * 0.45)
        outer = add_box(
            slide, x, y + crown_overlap, w, h - crown_overlap,
            fill=body_fill, line=bdr_hex, line_pt=border_pt, dashed=dashed, radius=0.05,
        )
        hdr_w = round(w * crown_ratio)
        hdr_x = x + (w - hdr_w) / 2.0
        hdr = add_rich_box(
            slide, hdr_x, y, hdr_w, header_h,
            title, theme,
            fill=hdr_hex, line=None, radius=0.22,
            size_pt=title_size, color=header_text_color, bold=True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
            margin_x=8.0, margin_y=1.0, word_wrap=False,
        )
        body_y = y + header_h + 6.0
        body_rect = (x + pad, body_y, w - 2.0 * pad, y + h - pad - body_y)
        return outer, hdr, body_rect

    outer_r = min(0.03, 6.0 / max(1.0, min(w, h)))
    outer = add_box(
        slide, x, y, w, h,
        fill=body_fill, line=bdr_hex, line_pt=border_pt, dashed=dashed, radius=outer_r,
    )
    hdr = add_rich_box(
        slide, x, y, w, header_h,
        title, theme,
        fill=hdr_hex, line=None, shape_type=MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
        size_pt=title_size, color=header_text_color, bold=True,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        margin_x=8.0, margin_y=1.0, word_wrap=False,
    )
    if len(hdr.adjustments) > 0:
        hdr.adjustments[0] = min(0.22, 6.0 / max(1.0, header_h))
    if len(hdr.adjustments) > 1:
        hdr.adjustments[1] = 0.0
    body_y = y + header_h + pad
    body_rect = (x + pad, body_y, w - 2.0 * pad, h - header_h - 2.0 * pad)
    return outer, hdr, body_rect


def add_stacked_steps(
    slide,
    rect: tuple[float, float, float, float],
    steps: list[Any],
    theme: ThemePalette,
    *,
    gap: float = 8.0,
    fill: str = "FFFFFF",
    border: str = "CBD5E1",
    border_pt: float = 1.0,
    dashed: bool = False,
    radius: float = 0.07,
    title_size: float = 12.2,
    desc_size: float = 11.0,
    align: PP_ALIGN = PP_ALIGN.CENTER,
    pad_x: float = 10.0,
    pad_y: float = 4.0,
) -> list[Any]:
    """Stack snug sub-cards evenly inside `rect = (x, y, w, h)` with rich primary/secondary lines."""
    rx, ry, rw, rh = rect
    n = max(1, len(steps))
    item_h = (rh - gap * (n - 1)) / n
    created: list[Any] = []
    for idx, step in enumerate(steps):
        sy = ry + idx * (item_h + gap)
        s_fill, s_bdr, s_acc = fill, border, theme.navy
        if isinstance(step, dict):
            if step.get("tone"):
                s_fill, s_bdr, s_acc = theme.tone(step["tone"])
            s_fill = str(step.get("fill") or s_fill)
            s_bdr = str(step.get("border") or s_bdr)
            title = step.get("title") or step.get("heading") or ""
            desc = step.get("desc") or step.get("text") or step.get("body") or ""
            t_col = str(step.get("title_color") or theme.ink)
            d_col = str(step.get("desc_color") or (s_acc if step.get("highlight") else theme.muted))
            d_bold = bool(step.get("desc_bold", False) or step.get("highlight", False))
        elif isinstance(step, (tuple, list)):
            title = str(step[0])
            desc = step[1] if len(step) > 1 else ""
            t_col = theme.ink
            d_col = theme.muted
            d_bold = False
        else:
            title = str(step)
            desc = ""
            t_col = theme.ink
            d_col = theme.muted
            d_bold = False

        paras: list[dict[str, Any]] = []
        if title:
            paras.append({"text": title, "size": title_size, "bold": True, "color": t_col, "line_spacing": 1.12, "space_before": 0.0})
        if desc:
            paras.append({"text": desc, "size": desc_size, "bold": d_bold, "color": d_col, "line_spacing": 1.15, "space_before": 2.5 if title else 0.0})

        shp = add_rich_box(
            slide,
            rx,
            sy,
            rw,
            item_h,
            paras,
            theme,
            fill=s_fill,
            line=s_bdr,
            line_pt=border_pt,
            dashed=dashed,
            radius=radius,
            align=align,
            anchor=MSO_ANCHOR.MIDDLE,
            margin_x=pad_x,
            margin_y=pad_y,
            line_spacing=1.14,
        )
        created.append(shp)
    return created


def add_kpi_strip(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    kpis: list[dict[str, Any]],
    theme: ThemePalette,
    *,
    gap: float = 14.0,
    val_size: float = 22.0,
    lbl_size: float = 11.5,
) -> list[Any]:
    """Render 2..5 compact KPI metric cards with colored left accent strips and rich text."""
    n = max(1, len(kpis))
    cw = (w - gap * (n - 1)) / n
    out: list[Any] = []
    for idx, kpi in enumerate(kpis):
        kx = x + idx * (cw + gap)
        t_fill, t_bdr, t_acc = theme.tone(kpi.get("tone"))
        card_fill = str(kpi.get("fill") or t_fill)
        box = add_box(slide, kx, y, cw, h, fill=card_fill, line=t_bdr, line_pt=1.0, radius=0.08)
        bar = add_box(slide, kx, y + 8, 5, h - 16, fill=t_acc, line=None, radius=None)
        paras: list[dict[str, Any]] = [
            {"text": str(kpi.get("value", "")), "size": val_size, "bold": True, "color": t_acc, "align": PP_ALIGN.CENTER, "line_spacing": 1.05, "space_before": 0.0},
            {"text": str(kpi.get("label", "")), "size": lbl_size, "bold": True, "color": theme.ink, "align": PP_ALIGN.CENTER, "line_spacing": 1.12, "space_before": 3.0},
        ]
        if kpi.get("sub"):
            paras.append({"text": str(kpi["sub"]), "size": max(9.5, lbl_size - 1.5), "bold": False, "color": theme.muted, "align": PP_ALIGN.CENTER, "line_spacing": 1.1, "space_before": 1.5})
        tb = add_text_box(
            slide, kx + 10, y + 4, cw - 16, h - 8,
            paras, theme,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margin_x=4.0, margin_y=2.0,
        )
        out.extend([box, bar, tb])
    return out


def add_block_arrow(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    direction: str = "right",
    fill: str = "93B4E8",
    line: str | None = None,
):
    """Draw a clean solid block directional arrow (`right`, `left`, `up`, `down`)."""
    shape_map = {
        "right": MSO_SHAPE.RIGHT_ARROW,
        "left": MSO_SHAPE.LEFT_ARROW,
        "up": MSO_SHAPE.UP_ARROW,
        "down": MSO_SHAPE.DOWN_ARROW,
    }
    return add_box(slide, x, y, w, h, fill=fill, line=line, radius=None, shape_type=shape_map.get(direction, MSO_SHAPE.RIGHT_ARROW))


def add_orth_arrow(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    *,
    color: str = "475569",
    width_pt: float = 1.75,
    dashed: bool = False,
    arrow_end: bool = True,
    arrow_w: str = "med",
    arrow_len: str = "med",
):
    """Add a horizontal or vertical connector with clean `<a:headEnd>` / `<a:tailEnd>` orientation."""
    min_x, max_x = min(x1, x2), max(x1, x2)
    min_y, max_y = min(y1, y2), max(y1, y2)
    cxn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, px(min_x), px(min_y), px(max_x), px(max_y))
    spPr = cxn._element.find("p:spPr", NS)
    xfrm = spPr.find("a:xfrm", NS)
    if xfrm is not None:
        for attr in ("flipH", "flipV"):
            xfrm.attrib.pop(attr, None)
    for old_ln in spPr.findall("a:ln", NS):
        spPr.remove(old_ln)

    ln = etree.SubElement(spPr, f"{{{NS_A}}}ln")
    ln.set("w", str(int(round(width_pt * 12700))))
    sf = etree.SubElement(ln, f"{{{NS_A}}}solidFill")
    clr = etree.SubElement(sf, f"{{{NS_A}}}srgbClr")
    clr.set("val", color.lstrip("#"))
    pd = etree.SubElement(ln, f"{{{NS_A}}}prstDash")
    pd.set("val", "dash" if dashed else "solid")

    if arrow_end:
        pointing_positive = (x2 > x1) or (y2 > y1)
        end_tag = "tailEnd" if pointing_positive else "headEnd"
        ae = etree.SubElement(ln, f"{{{NS_A}}}{end_tag}")
        ae.set("type", "triangle")
        ae.set("w", arrow_w)
        ae.set("len", arrow_len)

    clear_shape_effects(cxn)
    return cxn


def add_feedback_loop(
    slide,
    x_from: float,
    y_from: float,
    x_to: float,
    y_to: float,
    y_rail: float,
    label: Any,
    theme: ThemePalette,
    *,
    color: str | None = None,
    width_pt: float = 1.75,
    dashed: bool = True,
    label_w: float | None = None,
    label_h: float = 24.0,
    size_pt: float = 11.0,
    badge_text: str | None = None,
) -> list[Any]:
    """Draw a 3-segment orthogonal return loop underneath/above stages with a crisp centered label."""
    col = (color or theme.amber).lstrip("#")
    s1 = add_orth_arrow(slide, x_from, y_from, x_from, y_rail, color=col, width_pt=width_pt, dashed=dashed, arrow_end=False)
    s2 = add_orth_arrow(slide, x_from, y_rail, x_to, y_rail, color=col, width_pt=width_pt, dashed=dashed, arrow_end=False)
    s3 = add_orth_arrow(slide, x_to, y_rail, x_to, y_to, color=col, width_pt=width_pt, dashed=dashed, arrow_end=True)
    items = [s1, s2, s3]

    if label:
        span = abs(x_from - x_to)
        lw = label_w if label_w is not None else max(160.0, min(span - 24.0, 620.0))
        lx = min(x_from, x_to) + (span - lw) / 2.0
        ly = y_rail - label_h / 2.0
        lbl = add_rich_box(
            slide, lx, ly, lw, label_h,
            label, theme,
            fill="FFFFFF", line=col, line_pt=0.9, dashed=False, radius=0.45,
            size_pt=size_pt, color=col, bold=True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
            margin_x=8.0, margin_y=1.0, word_wrap=False,
        )
        items.append(lbl)

    if badge_text:
        bdg = add_rich_box(
            slide, x_from - 10, min(y_from, y_rail) + abs(y_rail - y_from) / 2.0 - 10, 20, 20,
            badge_text, theme,
            fill="DC2626" if badge_text in {"×", "!"} else theme.green,
            line=None, shape_type=MSO_SHAPE.OVAL,
            size_pt=10.5, color="FFFFFF", bold=True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
            margin_x=0.0, margin_y=0.0, word_wrap=False,
        )
        items.append(bdg)
    return items


def add_swimlane(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    title: Any,
    theme: ThemePalette,
    *,
    fill: str = "F3F5F8",
    border: str = "D0D5DD",
    title_size: float = 13.0,
    pad: float = 12.0,
) -> tuple[float, float, float, float]:
    """Draw a labeled swimlane container and return its inner usable `(ix, iy, iw, ih)` box."""
    add_box(slide, x, y, w, h, fill=fill, line=border, line_pt=1.0, radius=0.04)
    hdr_h = 26.0
    add_text_box(
        slide, x + pad, y + 6, w - 2.0 * pad, hdr_h,
        title, theme,
        size_pt=title_size, color=theme.navy, bold=True,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
        margin_x=2.0, margin_y=0.0, word_wrap=False,
    )
    iy = y + 6 + hdr_h + 4
    return (x + pad, iy, w - 2.0 * pad, y + h - pad - iy)


def add_chevron_bar(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    items: list[Any],
    theme: ThemePalette,
    *,
    gap: float = 8.0,
    active_index: int | str | None = None,
    size_pt: float = 12.5,
) -> list[Any]:
    """Draw horizontal interlocking chevron stages across `(x, y, w, h)`."""
    n = max(1, len(items))
    cw = (w - gap * (n - 1)) / n
    out: list[Any] = []
    for idx, item in enumerate(items):
        cx = x + idx * (cw + gap)
        if isinstance(item, dict):
            label = item.get("label") or item.get("title") or ""
            is_act = bool(item.get("active", active_index == "all" or active_index == idx))
        else:
            label = str(item)
            is_act = active_index == "all" or active_index == idx
        st = MSO_SHAPE.PENTAGON if idx == 0 else MSO_SHAPE.CHEVRON
        fill_c = theme.navy if is_act else "FFFFFF"
        txt_c = "FFFFFF" if is_act else theme.navy
        shp = add_rich_box(
            slide, cx, y, cw, h,
            label, theme,
            fill=fill_c, line=theme.navy, line_pt=1.5, shape_type=st,
            size_pt=size_pt, color=txt_c, bold=True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
            margin_x=16.0, margin_y=2.0, word_wrap=True,
        )
        if len(shp.adjustments) > 0:
            shp.adjustments[0] = min(0.22, 16.0 / max(1.0, cw))
        out.append(shp)
    return out


def add_bottom_bar(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    content: Any,
    theme: ThemePalette,
    *,
    fill: str = "F5F8FD",
    border: str = "BFD3FA",
    size_pt: float = 12.5,
):
    """Add a full-width centered executive metric/takeaway bar along the bottom of a slide."""
    return add_rich_box(
        slide,
        x,
        y,
        w,
        h,
        content,
        theme,
        fill=fill,
        line=border,
        line_pt=1.1,
        radius=0.14,
        size_pt=size_pt,
        color=theme.ink,
        bold=False,
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
        margin_x=12.0,
        margin_y=2.0,
        line_spacing=1.08,
        word_wrap=True,
    )


def _style_cell_xml(cell, fill_hex: str, border_hex: str = "CBD5E1") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
    tcPr.set("anchor", "ctr")
    sf = etree.SubElement(tcPr, qn("a:solidFill"))
    clr = etree.SubElement(sf, qn("a:srgbClr"))
    clr.set("val", fill_hex.lstrip("#"))

    for border_tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        ln = etree.SubElement(tcPr, qn(border_tag))
        ln.set("w", "9525")
        bsf = etree.SubElement(ln, qn("a:solidFill"))
        bclr = etree.SubElement(bsf, qn("a:srgbClr"))
        bclr.set("val", border_hex.lstrip("#"))


def add_styled_table(
    slide,
    headers: list[str],
    rows: list[list[Any]],
    x: float,
    y: float,
    w: float,
    h: float,
    theme: ThemePalette,
    *,
    col_weights: list[float] | None = None,
    col_aligns: list[PP_ALIGN] | None = None,
    highlight_rows: list[int] | None = None,
    highlight_cols: dict[int, str] | set[int] | None = None,
    font_size: float = 11.5,
    header_size: float | None = None,
    header_fill: str | None = None,
    grid_border: str = "CBD5E1",
):
    """Create an editable `<a:tbl>` with 4-side borders, rich-text cells, and highlighted columns/rows."""
    n_rows = 1 + len(rows)
    n_cols = len(headers)
    frame = slide.shapes.add_table(n_rows, n_cols, px(x), px(y), px(w), px(h))
    tbl = frame.table
    tbl.first_row = True
    tbl.horz_banding = True

    tblPr = tbl._tbl.find(qn("a:tblPr"))
    if tblPr is not None:
        style_id = tblPr.find(qn("a:tableStyleId"))
        if style_id is not None:
            tblPr.remove(style_id)

    weights = col_weights if (col_weights and len(col_weights) == n_cols) else [1.0] * n_cols
    w_sum = sum(weights) or 1.0
    for ci, wt in enumerate(weights):
        tbl.columns[ci].width = px(w * (wt / w_sum))

    row_h_px = max(28.0, h / max(1, n_rows))
    for ri in range(n_rows):
        tbl.rows[ri].height = px(row_h_px)

    hl_rows = set(highlight_rows or ())
    hl_cols_map: dict[int, str] = {}
    if isinstance(highlight_cols, dict):
        hl_cols_map = {int(k): str(v) for k, v in highlight_cols.items()}
    elif isinstance(highlight_cols, (set, list, tuple)):
        hl_cols_map = {int(k): "navy" for k in highlight_cols}

    hdr_bg = (header_fill or theme.navy).lstrip("#")
    hdr_sz = float(header_size or (font_size + 0.5))
    all_rows = [headers, *rows]

    for ri, row_vals in enumerate(all_rows):
        is_hdr = ri == 0
        is_hl_row = (ri - 1) in hl_rows
        for ci in range(n_cols):
            cell = tbl.cell(ri, ci)
            val = row_vals[ci] if ci < len(row_vals) else ""
            if is_hdr:
                c_tone = hl_cols_map.get(ci)
                if c_tone and c_tone in {"crimson", "rose"}:
                    _, _, acc = theme.tone(c_tone)
                    bg, fg = acc, "FFFFFF"
                else:
                    bg, fg = hdr_bg, "FFFFFF"
                cell_bdr = "1E3A8A"
            else:
                if ci in hl_cols_map:
                    t_fill, t_bdr, t_acc = theme.tone(hl_cols_map[ci])
                    bg = t_fill
                    fg = t_acc
                    cell_bdr = grid_border
                elif is_hl_row:
                    bg = "ECFDF5"
                    fg = "15803D"
                    cell_bdr = "A7F3D0"
                else:
                    bg = "FFFFFF" if ri % 2 == 1 else "F5F8FD"
                    fg = theme.ink
                    cell_bdr = grid_border

            _style_cell_xml(cell, bg, cell_bdr)
            c_align = PP_ALIGN.CENTER if is_hdr else (
                col_aligns[ci] if (col_aligns and ci < len(col_aligns))
                else (PP_ALIGN.CENTER if ci in hl_cols_map else PP_ALIGN.LEFT)
            )
            populate_text_frame(
                cell.text_frame,
                val if isinstance(val, (list, dict)) else str(val),
                theme,
                size_pt=hdr_sz if is_hdr else font_size,
                color=fg,
                bold=(is_hdr or is_hl_row or ci == 0 or ci in hl_cols_map),
                align=c_align,
                anchor=MSO_ANCHOR.MIDDLE,
                margin_x=8.0,
                margin_y=3.0,
                line_spacing=1.12,
                word_wrap=True,
            )
    return frame
