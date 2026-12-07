#!/usr/bin/env python3
"""Code-driven DeckBuilder and SlideCanvas for editable native .pptx and synchronized speaker scripts."""
from __future__ import annotations

from copy import deepcopy
import io
from pathlib import Path
import sys
from typing import Any
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from inspect_template import EMU_PER_PX, inspect_template  # noqa: E402
from ooxml_helpers import (  # noqa: E402
    CANVAS_H_PX,
    CANVAS_W_PX,
    CONTENT_BOTTOM,
    CONTENT_W,
    CONTENT_X,
    CONTENT_Y,
    THEMES,
    ThemePalette,
    add_block_arrow,
    add_bottom_bar,
    add_box,
    add_chevron_bar,
    add_feedback_loop,
    add_header_card,
    add_kpi_strip,
    add_orth_arrow,
    add_pill,
    add_rich_box,
    add_stacked_steps,
    add_styled_table,
    add_swimlane,
    add_takeaway_banner,
    add_text_box,
    px,
    set_run_font,
)
from render_figures import add_figure  # noqa: E402

MAX_EMBEDDED_FONT_PART_BYTES = 1_000_000


def _shape_has_visible_chrome(shp) -> bool:
    """Return True if a shape carries text, visible fill, or visible stroke."""
    if shp.has_text_frame and any(p.text.strip() for p in shp.text_frame.paragraphs):
        return True
    spPr = shp._element.find(qn("p:spPr"))
    if spPr is None:
        return False
    has_fill = any(spPr.find(qn(t)) is not None for t in ("a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill"))
    ln = spPr.find(qn("a:ln"))
    has_line = ln is not None and ln.find(qn("a:noFill")) is None and any(ln.find(qn(t)) is not None for t in ("a:solidFill", "a:gradFill"))
    if not has_fill and not has_line:
        st = shp._element.find(qn("p:style"))
        if st is not None:
            fref = st.find(qn("a:fillRef"))
            lref = st.find(qn("a:lnRef"))
            has_fill = fref is not None and fref.get("idx", "0") != "0"
            has_line = lref is not None and lref.get("idx", "0") != "0"
    return has_fill or has_line


def _strip_placeholder_tag(shp_el) -> None:
    """Remove `<p:ph>` from cloned/kept shape elements so PowerPoint never shows ghost prompts."""
    nvPr = shp_el.find("p:nvSpPr/p:nvPr", shp_el.nsmap)
    if nvPr is not None:
        for ph in list(nvPr.findall(qn("p:ph"))):
            nvPr.remove(ph)


def _update_shape_text_preserve_style(shape, new_text: str, font_reg: str, font_bold: str) -> None:
    """Replace text inside an existing template shape while unifying latin/ea/cs typefaces."""
    if not shape.has_text_frame:
        return
    tf = shape.text_frame
    p = tf.paragraphs[0]
    size_pt = 14.0
    bold = False
    color_hex = "1E293B"
    if p.runs:
        r0 = p.runs[0]
        if r0.font.size is not None:
            size_pt = r0.font.size.pt
        bold = bool(r0.font.bold)
        try:
            if r0.font.color and r0.font.color.rgb:
                color_hex = str(r0.font.color.rgb)
        except Exception:
            pass
    for extra_p in list(tf._txBody.findall(qn("a:p")))[1:]:
        tf._txBody.remove(extra_p)
    for child in list(p._p):
        if child.tag in (qn("a:r"), qn("a:br"), qn("a:fld")):
            p._p.remove(child)
    run = p.add_run()
    run.text = new_text
    set_run_font(run, font_reg, font_bold, size_pt=size_pt, bold=bold, color_hex=color_hex)


def _unify_slide_run_fonts(slide, font_reg: str, font_bold: str) -> None:
    """Ensure existing template runs keep identical latin/ea/cs font declarations."""
    for shp in slide.shapes:
        if not shp.has_text_frame:
            continue
        for p in shp.text_frame.paragraphs:
            for r in p.runs:
                rPr = r._r.get_or_add_rPr()
                is_bold = rPr.get("b") == "1"
                lat = rPr.find(qn("a:latin"))
                lat_face = lat.get("typeface") if lat is not None else None
                face = lat_face if (lat_face and not lat_face.startswith("+")) else (font_bold if is_bold else font_reg)
                for slot in ("a:latin", "a:ea", "a:cs"):
                    el = rPr.find(qn(slot))
                    if el is None:
                        el = etree.SubElement(rPr, qn(slot))
                    el.set("typeface", face)


def _sanitize_slide_placeholders(slide) -> None:
    """Strip `<p:ph>` tags from any empty placeholders on kept template slides."""
    for shp in list(slide.shapes):
        el = shp._element
        nvPr = el.find("p:nvSpPr/p:nvPr", el.nsmap)
        if nvPr is not None and nvPr.find(qn("p:ph")) is not None:
            txt = "".join((t.text or "") for t in el.findall(".//a:t", el.nsmap)).strip()
            if not txt:
                _strip_placeholder_tag(el)


def _next_shape_id(slide) -> int:
    used = {1}
    for el in slide.shapes._spTree.iter(qn("p:cNvPr")):
        try:
            used.add(int(el.get("id", "0")))
        except ValueError:
            pass
    return max(used) + 1


def _populate_template_cover(slide, *, title: str, subtitle: str, author: str, date: str, info: dict) -> None:
    text_shapes = sorted(
        [s for s in slide.shapes if s.has_text_frame and any(p.text.strip() for p in s.text_frame.paragraphs)],
        key=lambda s: s.top,
    )
    byline = " | ".join(part for part in (author, date) if part)
    for shp, val in zip(text_shapes, [title, subtitle, byline]):
        if val:
            _update_shape_text_preserve_style(shp, val, info["font_regular"], info["font_bold"])
    _sanitize_slide_placeholders(slide)
    _unify_slide_run_fonts(slide, info["font_regular"], info["font_bold"])


def _populate_template_toc(slide, items: list[str], info: dict) -> None:
    if not items:
        return
    num_shapes = sorted(
        [s for s in slide.shapes if s.has_text_frame and any(p.text.strip().isdigit() for p in s.text_frame.paragraphs)],
        key=lambda s: s.top,
    )
    lbl_shapes = sorted(
        [s for s in slide.shapes if s.has_text_frame and s not in num_shapes and any(p.text.strip() for p in s.text_frame.paragraphs)],
        key=lambda s: s.top,
    )
    for i, (ns, ls) in enumerate(zip(num_shapes, lbl_shapes)):
        if i < len(items):
            _update_shape_text_preserve_style(ns, f"{i + 1:02d}", info["font_regular"], info["font_bold"])
            _update_shape_text_preserve_style(ls, items[i], info["font_regular"], info["font_bold"])
        else:
            ns._element.getparent().remove(ns._element)
            ls._element.getparent().remove(ls._element)
    _sanitize_slide_placeholders(slide)
    _unify_slide_run_fonts(slide, info["font_regular"], info["font_bold"])


def _populate_template_closing(slide, *, title: str, info: dict) -> None:
    text_shapes = sorted(
        [s for s in slide.shapes if s.has_text_frame and any(p.text.strip() for p in s.text_frame.paragraphs)],
        key=lambda s: s.top,
    )
    if text_shapes and title:
        _update_shape_text_preserve_style(text_shapes[0], title, info["font_regular"], info["font_bold"])
    _sanitize_slide_placeholders(slide)
    _unify_slide_run_fonts(slide, info["font_regular"], info["font_bold"])


def _clone_chrome_onto_slide(src_slide, dst_slide, *, title: str, short_title: str, page_num: int, info: dict) -> None:
    """Clone clean header/footer chrome from template content slide onto a blank content slide."""
    for existing in list(dst_slide.shapes):
        existing._element.getparent().remove(existing._element)
    h_max = info["header_y_max_px"]
    f_min = info["footer_y_min_px"]
    next_id = _next_shape_id(dst_slide)
    spTree = dst_slide.shapes._spTree

    logo_left_px: float | None = None
    for s in src_slide.shapes:
        if s.shape_type == MSO_SHAPE_TYPE.PICTURE:
            sx, sy = s.left / EMU_PER_PX, s.top / EMU_PER_PX
            sw, sh = s.width / EMU_PER_PX, s.height / EMU_PER_PX
            if sy < h_max and sx > 850 and sw < 420 and sh < 110:
                logo_left_px = sx if logo_left_px is None else min(logo_left_px, sx)

    header_text_candidates = [
        s for s in src_slide.shapes
        if s.has_text_frame and round(s.top / EMU_PER_PX) < h_max and any(p.text.strip() for p in s.text_frame.paragraphs)
    ]
    title_shape_id = max(header_text_candidates, key=lambda s: s.width).shape_id if header_text_candidates else None

    for shp in src_slide.shapes:
        top_px = round(shp.top / EMU_PER_PX)
        if top_px >= h_max and top_px < f_min:
            continue
        if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
            dst_slide.shapes.add_picture(io.BytesIO(shp.image.blob), shp.left, shp.top, shp.width, shp.height)
            continue
        if shp._element.tag.split("}")[-1] != "sp" or not _shape_has_visible_chrome(shp):
            continue

        cloned = deepcopy(shp._element)
        cNvPr = cloned.find(".//p:cNvPr", cloned.nsmap)
        if cNvPr is not None:
            cNvPr.set("id", str(next_id))
            next_id += 1
        _strip_placeholder_tag(cloned)
        spTree.append(cloned)
        added_shape = dst_slide.shapes[-1]
        if shp.shape_id == title_shape_id:
            if logo_left_px is not None:
                title_left_px = added_shape.left / EMU_PER_PX
                max_w_px = max(240.0, logo_left_px - title_left_px - 14.0)
                if added_shape.width / EMU_PER_PX > max_w_px:
                    added_shape.width = px(max_w_px)
            _update_shape_text_preserve_style(added_shape, title, info["font_regular"], info["font_bold"])
        elif top_px >= f_min and shp.has_text_frame and any(p.text.strip() for p in shp.text_frame.paragraphs):
            _update_shape_text_preserve_style(added_shape, f"{short_title}　{page_num:02d}", info["font_regular"], info["font_bold"])

    _unify_slide_run_fonts(dst_slide, info["font_regular"], info["font_bold"])


def _render_standalone_cover(slide, *, title: str, subtitle: str, author: str, date: str, theme: ThemePalette) -> None:
    add_box(slide, 0, 0, CANVAS_W_PX, CANVAS_H_PX, fill=theme.navy, line=None, radius=None)
    add_box(slide, 0, 0, 18, CANVAS_H_PX, fill=theme.primary, line=None, radius=None)
    add_box(slide, 92, 164, 96, 6, fill="93C5FD", line=None, radius=None)
    add_text_box(slide, 92, 192, 1080, 128, title, theme, size_pt=33.0, bold=True, color="FFFFFF", line_spacing=1.2)
    if subtitle:
        add_text_box(slide, 92, 336, 1020, 64, subtitle, theme, size_pt=18.5, bold=False, color="DBEAFE", line_spacing=1.25)
    byline = "  |  ".join(p for p in (author, date) if p)
    if byline:
        add_text_box(slide, 92, 560, 820, 40, byline, theme, size_pt=14.0, color="CBD5E1", anchor=MSO_ANCHOR.MIDDLE)


def _render_standalone_toc(slide, items: list[str], *, title: str, theme: ThemePalette) -> None:
    add_box(slide, 0, 0, 380, CANVAS_H_PX, fill=theme.navy, line=None, radius=None)
    add_box(slide, 380, 0, 8, CANVAS_H_PX, fill=theme.primary, line=None, radius=None)
    add_text_box(slide, 56, 286, 270, 100, title, theme, size_pt=30.0, bold=True, color="FFFFFF", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    items = items or ["工作汇报"]
    n = len(items)
    top_y = 92.0
    slot_h = min(84.0, (560.0 - 12.0 * max(0, n - 1)) / max(1, n))
    gap = 12.0
    start_y = top_y + max(0.0, (560.0 - (n * slot_h + (n - 1) * gap)) / 2.0)
    for idx, item in enumerate(items):
        ry = start_y + idx * (slot_h + gap)
        add_rich_box(
            slide, 444, ry, 72, slot_h, f"{idx + 1:02d}", theme,
            fill="EFF4FF", line="BFD3FA", line_pt=1.0, radius=0.14,
            size_pt=20.0, bold=True, color=theme.navy, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )
        add_rich_box(
            slide, 532, ry, 676, slot_h, item, theme,
            fill="F8FAFC", line="CBD5E1", line_pt=1.0, radius=0.06,
            size_pt=16.0, bold=True, color=theme.ink, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
            margin_x=16.0,
        )


def _render_standalone_closing(slide, *, title: str, subtitle: str, theme: ThemePalette) -> None:
    add_box(slide, 0, 0, CANVAS_W_PX, CANVAS_H_PX, fill=theme.navy, line=None, radius=None)
    add_box(slide, 0, 0, 18, CANVAS_H_PX, fill=theme.primary, line=None, radius=None)
    add_text_box(slide, 100, 260, 1080, 96, title or "THANKS", theme, size_pt=42.0, bold=True, color="FFFFFF", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    if subtitle:
        add_text_box(slide, 100, 368, 1080, 48, subtitle, theme, size_pt=18.0, color="DBEAFE", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _render_standalone_chrome(slide, *, title: str, short_title: str, page_num: int, theme: ThemePalette) -> None:
    add_box(slide, 0, 0, CANVAS_W_PX, 88, fill=theme.header_bg, line=None, radius=None)
    add_box(slide, 0, 88, CANVAS_W_PX, 2, fill="DCE4F2", line=None, radius=None)
    add_box(slide, 28, 22, 8, 44, fill=theme.navy, line=None, radius=None)
    add_text_box(
        slide, 48, 16, 1180, 56, title, theme,
        size_pt=22.0, bold=True, color=theme.navy,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margin_x=4.0, word_wrap=False,
    )
    add_box(slide, 0, 682, CANVAS_W_PX, 38, fill="FFFFFF", line=None, radius=None)
    add_box(slide, 56, 682, 1168, 1, fill="E2E8F0", line=None, radius=None)
    add_text_box(
        slide, 900, 686, 324, 28, f"{short_title}　{page_num:02d}", theme,
        size_pt=10.5, color=theme.muted, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, word_wrap=False,
    )


def _slim_embedded_fonts(pptx_path: Path) -> int:
    """Remove oversized >1MB embedded .fntdata blobs cleanly while keeping declared font faces."""
    removed_bytes = 0
    with zipfile.ZipFile(pptx_path, "r") as zin:
        oversized = {
            info.filename for info in zin.infolist()
            if info.filename.startswith("ppt/fonts/") and info.file_size > MAX_EMBEDDED_FONT_PART_BYTES
        }
        if not oversized:
            return 0

        rels_xml = etree.fromstring(zin.read("ppt/_rels/presentation.xml.rels"))
        drop_rids: set[str] = set()
        for rel in list(rels_xml):
            target = rel.get("Target", "").lstrip("/")
            full_target = target if target.startswith("ppt/") else f"ppt/{target}"
            if full_target in oversized:
                drop_rids.add(rel.get("Id", ""))
                rels_xml.remove(rel)

        pres_xml = etree.fromstring(zin.read("ppt/presentation.xml"))
        emb_lst = pres_xml.find(qn("p:embeddedFontLst"))
        if emb_lst is not None:
            for emb in list(emb_lst):
                refs = [el.get(qn("r:id")) for el in emb if el.get(qn("r:id"))]
                if any(rid in drop_rids for rid in refs):
                    emb_lst.remove(emb)
            if len(emb_lst) == 0:
                pres_xml.remove(emb_lst)

        ct_xml = etree.fromstring(zin.read("[Content_Types].xml"))
        for ov in list(ct_xml):
            part = ov.get("PartName", "").lstrip("/")
            if part in oversized:
                ct_xml.remove(ov)

        tmp_out = pptx_path.with_suffix(".slim.pptx")
        with zipfile.ZipFile(tmp_out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename in oversized:
                    removed_bytes += info.file_size
                    continue
                if info.filename == "ppt/_rels/presentation.xml.rels":
                    data = etree.tostring(rels_xml, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif info.filename == "ppt/presentation.xml":
                    data = etree.tostring(pres_xml, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif info.filename == "[Content_Types].xml":
                    data = etree.tostring(ct_xml, xml_declaration=True, encoding="UTF-8", standalone=True)
                else:
                    data = zin.read(info.filename)
                zout.writestr(info, data)
    tmp_out.replace(pptx_path)
    return removed_bytes


class SlideCanvas:
    """Per-slide fluent helper exposing OOXML layout primitives and canonical content bounds."""

    def __init__(
        self,
        slide,
        theme: ThemePalette,
        *,
        title: str,
        page_num: int,
        has_takeaway: bool,
        base_dir: Path | None = None,
        body_x: float = CONTENT_X,
        body_w: float = CONTENT_W,
        body_bottom: float = CONTENT_BOTTOM,
    ) -> None:
        self.slide = slide
        self.theme = theme
        self.title = title
        self.page_num = page_num
        self.base_dir = base_dir
        self.body_x = float(body_x)
        self.body_w = float(body_w)
        self.body_top = float(CONTENT_Y + 50.0 if has_takeaway else CONTENT_Y)
        self.body_bottom = float(body_bottom)
        self.body_h = self.body_bottom - self.body_top

    def box(self, x: float, y: float, w: float, h: float, **kwargs):
        return add_box(self.slide, x, y, w, h, **kwargs)

    def rich_box(self, x: float, y: float, w: float, h: float, content: Any, **kwargs):
        return add_rich_box(self.slide, x, y, w, h, content, self.theme, **kwargs)

    def text(self, x: float, y: float, w: float, h: float, content: Any, **kwargs):
        return add_text_box(self.slide, x, y, w, h, content, self.theme, **kwargs)

    def pill(self, x: float, y: float, w: float, h: float, text: Any, **kwargs):
        return add_pill(self.slide, x, y, w, h, text, self.theme, **kwargs)

    def header_card(self, x: float, y: float, w: float, h: float, title: str, **kwargs):
        return add_header_card(self.slide, x, y, w, h, title, self.theme, **kwargs)

    def stacked_steps(self, rect: tuple[float, float, float, float], steps: list[Any], **kwargs):
        return add_stacked_steps(self.slide, rect, steps, self.theme, **kwargs)

    def kpi_strip(self, x: float, y: float, w: float, h: float, kpis: list[dict[str, Any]], **kwargs):
        return add_kpi_strip(self.slide, x, y, w, h, kpis, self.theme, **kwargs)

    def block_arrow(self, x: float, y: float, w: float, h: float, **kwargs):
        return add_block_arrow(self.slide, x, y, w, h, **kwargs)

    def orth_arrow(self, x1: float, y1: float, x2: float, y2: float, **kwargs):
        return add_orth_arrow(self.slide, x1, y1, x2, y2, **kwargs)

    def feedback_loop(self, x_from: float, y_from: float, x_to: float, y_to: float, y_rail: float, label: Any, **kwargs):
        return add_feedback_loop(self.slide, x_from, y_from, x_to, y_to, y_rail, label, self.theme, **kwargs)

    def swimlane(self, x: float, y: float, w: float, h: float, title: Any, **kwargs):
        return add_swimlane(self.slide, x, y, w, h, title, self.theme, **kwargs)

    def chevron_bar(self, x: float, y: float, w: float, h: float, items: list[Any], **kwargs):
        return add_chevron_bar(self.slide, x, y, w, h, items, self.theme, **kwargs)

    def bottom_bar(self, x: float, y: float, w: float, h: float, content: Any, **kwargs):
        return add_bottom_bar(self.slide, x, y, w, h, content, self.theme, **kwargs)

    def table(self, headers: list[str], rows: list[list[Any]], x: float, y: float, w: float, h: float, **kwargs):
        return add_styled_table(self.slide, headers, rows, x, y, w, h, self.theme, **kwargs)

    def figure(self, fig: dict[str, Any], x: float, y: float, w: float, h: float):
        return add_figure(self.slide, fig, x, y, w, h, self.theme, base_dir=self.base_dir)


class DeckBuilder:
    """High-level builder managing template chrome cloning, fonts, free-form slides, and speaker notes."""

    def __init__(
        self,
        title: str,
        subtitle: str = "",
        author: str = "",
        date: str = "",
        short_title: str = "",
        *,
        template_path: Path | str | None = None,
        theme: str = "academic-blue",
        glossary: dict[str, str] | None = None,
        base_dir: Path | str | None = None,
    ) -> None:
        self.title = title
        self.subtitle = subtitle
        self.author = author
        self.date = date
        self.short_title = short_title or title
        self.template_path = Path(template_path) if template_path else None
        self.glossary = dict(glossary or {})
        self.base_dir = Path(base_dir) if base_dir else None
        self.qa: list[tuple[str, str]] = []
        self.sources: list[str] = []
        self._records: list[dict[str, Any]] = []

        if self.template_path is not None:
            self.info = inspect_template(self.template_path)
            self.prs = Presentation(str(self.template_path))
            base = THEMES.get(theme, THEMES["academic-blue"])
            self.theme = ThemePalette(
                name=f"template:{self.template_path.stem}",
                font_regular=self.info["font_regular"],
                font_bold=self.info["font_bold"],
                font_mono=base.font_mono,
                canvas_bg=base.canvas_bg,
                header_bg=base.header_bg,
                navy=base.navy,
                primary=base.primary,
                border_blue=base.border_blue,
                crimson=base.crimson,
                amber=base.amber,
                green=base.green,
                teal=base.teal,
                rose=base.rose,
                ink=base.ink,
                muted=base.muted,
                panel_bg=base.panel_bg,
                lane_bg=base.lane_bg,
                border=base.border,
                tones=base.tones,
            )
            self._orig_sldIds = list(self.prs.slides._sldIdLst)
            self._kept_indices: set[int] = set()
            self._desired_sldIds: list[Any] = []
        else:
            self.info = None
            self.theme = THEMES.get(theme, THEMES["academic-blue"])
            self.prs = Presentation()
            self.prs.slide_width = px(CANVAS_W_PX)
            self.prs.slide_height = px(CANVAS_H_PX)
            self._orig_sldIds = []
            self._kept_indices = set()
            self._desired_sldIds = []

    def _register_slide(self, slide, sldId, *, title: str, notes: str) -> None:
        slide.notes_slide.notes_text_frame.text = str(notes or "")
        if self.template_path is not None:
            self._desired_sldIds.append(sldId)
        self._records.append({"title": title, "notes": str(notes or "")})

    def add_cover(
        self,
        *,
        title: str | None = None,
        subtitle: str | None = None,
        author: str | None = None,
        date: str | None = None,
        notes: str = "",
    ):
        t = title or self.title
        st = subtitle if subtitle is not None else self.subtitle
        au = author if author is not None else self.author
        dt = date if date is not None else self.date
        if self.info is not None and self.info["cover_index"] not in self._kept_indices:
            idx = self.info["cover_index"]
            self._kept_indices.add(idx)
            slide = self.prs.slides[idx]
            _populate_template_cover(slide, title=t, subtitle=st, author=au, date=dt, info=self.info)
            sldId = self._orig_sldIds[idx]
        else:
            layout = self.prs.slides[self.info["content_index"]].slide_layout if self.info else self.prs.slide_layouts[6]
            slide = self.prs.slides.add_slide(layout)
            _render_standalone_cover(slide, title=t, subtitle=st, author=au, date=dt, theme=self.theme)
            sldId = self.prs.slides._sldIdLst[-1]
        self._register_slide(slide, sldId, title=t, notes=notes)
        return slide

    def add_toc(self, items: list[str], *, title: str = "汇报目录", notes: str = ""):
        if self.info is not None and self.info["toc_index"] is not None and self.info["toc_index"] not in self._kept_indices:
            idx = self.info["toc_index"]
            self._kept_indices.add(idx)
            slide = self.prs.slides[idx]
            _populate_template_toc(slide, items, self.info)
            sldId = self._orig_sldIds[idx]
        else:
            layout = self.prs.slides[self.info["content_index"]].slide_layout if self.info else self.prs.slide_layouts[6]
            slide = self.prs.slides.add_slide(layout)
            _render_standalone_toc(slide, items, title=title, theme=self.theme)
            sldId = self.prs.slides._sldIdLst[-1]
        self._register_slide(slide, sldId, title=title, notes=notes)
        return slide

    def add_content_slide(self, title: str, *, takeaway: str | None = None, notes: str = "") -> SlideCanvas:
        page_num = len(self._records) + 1
        if self.info is not None:
            src_slide = self.prs.slides[self.info["content_index"]]
            slide = self.prs.slides.add_slide(src_slide.slide_layout)
            _clone_chrome_onto_slide(
                src_slide, slide,
                title=title, short_title=self.short_title, page_num=page_num, info=self.info,
            )
            sldId = self.prs.slides._sldIdLst[-1]
            footer_top = float(self.info.get("footer_y_min_px") or (CONTENT_BOTTOM + 4))
            body_bottom = min(CONTENT_BOTTOM, footer_top - 4.0)
        else:
            slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
            _render_standalone_chrome(slide, title=title, short_title=self.short_title, page_num=page_num, theme=self.theme)
            sldId = self.prs.slides._sldIdLst[-1]
            body_bottom = float(CONTENT_BOTTOM)

        if takeaway:
            add_takeaway_banner(slide, takeaway, self.theme, x=CONTENT_X, y=CONTENT_Y, w=CONTENT_W, h=40.0)
        self._register_slide(slide, sldId, title=title, notes=notes)
        return SlideCanvas(
            slide,
            self.theme,
            title=title,
            page_num=page_num,
            has_takeaway=bool(takeaway),
            base_dir=self.base_dir,
            body_x=CONTENT_X,
            body_w=CONTENT_W,
            body_bottom=body_bottom,
        )

    def add_closing(self, *, title: str = "THANKS", subtitle: str = "", notes: str = ""):
        if self.info is not None and self.info["closing_index"] is not None and self.info["closing_index"] not in self._kept_indices:
            idx = self.info["closing_index"]
            self._kept_indices.add(idx)
            slide = self.prs.slides[idx]
            _populate_template_closing(slide, title=title, info=self.info)
            sldId = self._orig_sldIds[idx]
        else:
            layout = self.prs.slides[self.info["content_index"]].slide_layout if self.info else self.prs.slide_layouts[6]
            slide = self.prs.slides.add_slide(layout)
            _render_standalone_closing(slide, title=title, subtitle=subtitle, theme=self.theme)
            sldId = self.prs.slides._sldIdLst[-1]
        self._register_slide(slide, sldId, title=title, notes=notes)
        return slide

    def add_qa(self, question: str, answer: str) -> None:
        self.qa.append((question, answer))

    def add_source(self, source: str) -> None:
        self.sources.append(source)

    def build_speaker_notes_md(self, out_pptx_name: str) -> str:
        lines = [
            f"# {self.short_title}讲稿",
            "",
            f"对应同目录下的 `{out_pptx_name}`，共 {len(self._records)} 页，标题、数字与口径与幻灯片保持同源。",
            "",
        ]
        for idx, rec in enumerate(self._records, 1):
            lines.extend([f"## 第 {idx} 页 · {rec['title']}", "", rec["notes"].strip(), ""])
        if self.glossary:
            lines.extend(["---", "", "## 术语口径对照", "", "| 内部标识 | 汇报统一表述 |", "|---|---|"])
            for term, plain in self.glossary.items():
                lines.append(f"| `{term}` | {plain} |")
            lines.append("")
        if self.qa:
            lines.extend(["---", "", "## 备用：可能被问到的问题", ""])
            for q, a in self.qa:
                lines.extend([f"**{q}**", a.strip(), ""])
        if self.sources:
            lines.extend(["---", "", "## 数字出处", ""])
            for src in self.sources:
                lines.append(f"- {src}")
            lines.append("")
        return "\n".join(lines)

    def save(self, out_pptx: Path | str, *, notes_out: Path | str | None = None, slim_fonts: bool = True) -> dict[str, Any]:
        out_path = Path(out_pptx)
        if self.template_path is not None:
            for orig_idx, sldId in enumerate(self._orig_sldIds):
                if orig_idx not in self._kept_indices:
                    self.prs.part.drop_rel(sldId.rId)
                    self.prs.slides._sldIdLst.remove(sldId)
            for sldId in self._desired_sldIds:
                self.prs.slides._sldIdLst.remove(sldId)
                self.prs.slides._sldIdLst.append(sldId)

        out_path.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(out_path))
        removed_font_bytes = _slim_embedded_fonts(out_path) if slim_fonts else 0

        notes_path_str: str | None = None
        if notes_out is not None:
            npath = Path(notes_out)
            npath.parent.mkdir(parents=True, exist_ok=True)
            npath.write_text(self.build_speaker_notes_md(out_path.name), encoding="utf-8")
            notes_path_str = str(npath)

        return {
            "pptx": str(out_path),
            "bytes": out_path.stat().st_size,
            "slides": len(self._records),
            "font_regular": self.theme.font_regular,
            "font_bold": self.theme.font_bold,
            "slimmed_font_bytes": removed_font_bytes,
            "notes_out": notes_path_str,
        }
