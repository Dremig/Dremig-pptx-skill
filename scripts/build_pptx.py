#!/usr/bin/env python3
"""Compile validated deck_spec.json into a native editable .pptx and synchronized speaker script."""
from __future__ import annotations

import argparse
from copy import deepcopy
import io
import json
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from inspect_template import EMU_PER_PX, inspect_template  # noqa: E402
from layouts import CONTENT_RENDERERS, render_closing, render_cover, render_standalone_chrome, render_toc  # noqa: E402
from lint_spec import lint_spec  # noqa: E402
from ooxml_helpers import (  # noqa: E402
    CANVAS_H_PX,
    CANVAS_W_PX,
    THEMES,
    ThemePalette,
    px,
    set_run_font,
)

MAX_EMBEDDED_FONT_PART_BYTES = 1_000_000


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
    # Keep first paragraph only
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
                ea = rPr.find(qn("a:ea"))
                lat_face = lat.get("typeface") if lat is not None else None
                face = lat_face if (lat_face and not lat_face.startswith("+")) else (font_bold if is_bold else font_reg)
                for slot in ("a:latin", "a:ea", "a:cs"):
                    el = rPr.find(qn(slot))
                    if el is None:
                        el = etree.SubElement(rPr, qn(slot))
                    el.set("typeface", face)


def _next_shape_id(slide) -> int:
    used = {1}
    for el in slide.shapes._spTree.iter(qn("p:cNvPr")):
        try:
            used.add(int(el.get("id", "0")))
        except ValueError:
            pass
    return max(used) + 1


def _populate_template_cover(slide, spec: dict, meta: dict, info: dict) -> None:
    text_shapes = sorted(
        [s for s in slide.shapes if s.has_text_frame and any(p.text.strip() for p in s.text_frame.paragraphs)],
        key=lambda s: s.top,
    )
    title = str(spec.get("title") or meta.get("title") or "")
    subtitle = str(spec.get("subtitle") or meta.get("subtitle") or "")
    byline = " | ".join(part for part in (spec.get("author") or meta.get("author"), spec.get("date") or meta.get("date")) if part)
    replacements = [title, subtitle, byline]
    for shp, val in zip(text_shapes, replacements):
        if val:
            _update_shape_text_preserve_style(shp, val, info["font_regular"], info["font_bold"])
    _unify_slide_run_fonts(slide, info["font_regular"], info["font_bold"])


def _populate_template_toc(slide, spec: dict, info: dict) -> None:
    items = [str(x) for x in (spec.get("items") or ())]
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
    pairs = list(zip(num_shapes, lbl_shapes))
    for i, (ns, ls) in enumerate(pairs):
        if i < len(items):
            _update_shape_text_preserve_style(ns, f"{i + 1:02d}", info["font_regular"], info["font_bold"])
            _update_shape_text_preserve_style(ls, items[i], info["font_regular"], info["font_bold"])
        else:
            ns._element.getparent().remove(ns._element)
            ls._element.getparent().remove(ls._element)
    _unify_slide_run_fonts(slide, info["font_regular"], info["font_bold"])


def _populate_template_closing(slide, spec: dict, info: dict) -> None:
    text_shapes = sorted(
        [s for s in slide.shapes if s.has_text_frame and any(p.text.strip() for p in s.text_frame.paragraphs)],
        key=lambda s: s.top,
    )
    if text_shapes and spec.get("title"):
        _update_shape_text_preserve_style(text_shapes[0], str(spec["title"]), info["font_regular"], info["font_bold"])
    _unify_slide_run_fonts(slide, info["font_regular"], info["font_bold"])


def _clone_chrome_onto_slide(src_slide, dst_slide, *, title: str, short_title: str, page_num: int, info: dict) -> None:
    """Clone only header/footer chrome shapes cleanly onto a new template-layout slide."""
    for existing in list(dst_slide.shapes):
        existing._element.getparent().remove(existing._element)
    h_max = info["header_y_max_px"]
    f_min = info["footer_y_min_px"]
    next_id = _next_shape_id(dst_slide)
    spTree = dst_slide.shapes._spTree

    # Identify largest header textbox as title slot
    header_text_candidates = [
        s for s in src_slide.shapes
        if s.has_text_frame and round(s.top / EMU_PER_PX) < h_max and any(p.text.strip() for p in s.text_frame.paragraphs)
    ]
    title_shape_id = max(header_text_candidates, key=lambda s: s.width).shape_id if header_text_candidates else None

    for shp in src_slide.shapes:
        top_px = round(shp.top / EMU_PER_PX)
        in_chrome = top_px < h_max or top_px >= f_min
        if not in_chrome:
            continue
        if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
            dst_slide.shapes.add_picture(io.BytesIO(shp.image.blob), shp.left, shp.top, shp.width, shp.height)
            continue
        el_name = shp._element.tag.split("}")[-1]
        if el_name != "sp":
            continue
        cloned = deepcopy(shp._element)
        cNvPr = cloned.find(".//p:cNvPr", cloned.nsmap)
        if cNvPr is not None:
            cNvPr.set("id", str(next_id))
            next_id += 1
        spTree.append(cloned)
        added_shape = dst_slide.shapes[-1]
        if shp.shape_id == title_shape_id:
            _update_shape_text_preserve_style(added_shape, title, info["font_regular"], info["font_bold"])
        elif top_px >= f_min and shp.has_text_frame and any(p.text.strip() for p in shp.text_frame.paragraphs):
            _update_shape_text_preserve_style(added_shape, f"{short_title}　{page_num:02d}", info["font_regular"], info["font_bold"])
    _unify_slide_run_fonts(dst_slide, info["font_regular"], info["font_bold"])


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


def build_speaker_notes_md(spec: dict, out_pptx_name: str) -> str:
    """Generate matching Markdown speaker notes from the exact same verified deck_spec."""
    meta = spec["meta"]
    slides = spec["slides"]
    lines = [
        f"# {meta.get('short_title') or meta['title']}讲稿",
        "",
        f"对应同目录下的 `{out_pptx_name}`，共 {len(slides)} 页，标题、数字与正文与 PPT 严格同源。",
        "",
    ]
    for idx, slide in enumerate(slides, 1):
        lines.append(f"## 第 {idx} 页 · {slide.get('title', '')}")
        lines.append("")
        lines.append(str(slide.get("notes") or "").strip())
        lines.append("")
    glossary = meta.get("glossary")
    if isinstance(glossary, dict) and glossary:
        lines.extend([
            "---",
            "",
            "## 术语口径对照",
            "",
            "| 内部标识 | 汇报统一表述 |",
            "|---|---|",
        ])
        for term, plain in glossary.items():
            lines.append(f"| `{term}` | {plain} |")
        lines.append("")
    if spec.get("qa"):
        lines.extend(["---", "", "## 备用：可能被问到的问题", ""])
        for item in spec["qa"]:
            lines.append(f"**{item.get('question', '')}**")
            lines.append(str(item.get("answer", "")).strip())
            lines.append("")
    if spec.get("sources"):
        lines.extend(["---", "", "## 数字出处", ""])
        for src in spec["sources"]:
            lines.append(f"- {src}")
        lines.append("")
    return "\n".join(lines)


def _render_content_slide(layout: str, slide, s_spec: dict, theme: ThemePalette, base_dir: Path | None) -> None:
    if layout in {"case_walkthrough", "column_attribution"}:
        CONTENT_RENDERERS[layout](slide, s_spec, theme, base_dir=base_dir)
    else:
        CONTENT_RENDERERS[layout](slide, s_spec, theme)


def build_deck(
    spec: dict,
    out_pptx: Path,
    *,
    template_path: Path | None = None,
    theme_name: str = "academic-blue",
    slim_fonts: bool = True,
    notes_out: Path | None = None,
    base_dir: Path | None = None,
) -> dict:
    """Render `spec` into native `.pptx` and optional speaker notes `.md`."""
    meta = spec["meta"]
    slides_spec = spec["slides"]
    short_title = str(meta.get("short_title") or meta["title"])

    if template_path is not None:
        info = inspect_template(template_path)
        prs = Presentation(str(template_path))
        base = THEMES.get(theme_name, THEMES["academic-blue"])
        theme = ThemePalette(
            name=f"template:{template_path.stem}",
            font_regular=info["font_regular"],
            font_bold=info["font_bold"],
            font_mono=base.font_mono,
            canvas_bg=base.canvas_bg,
            header_bg=base.header_bg,
            primary=base.primary,
            navy=base.navy,
            ink=base.ink,
            muted=base.muted,
            border=base.border,
            tones=base.tones,
        )

        orig_sldIds = list(prs.slides._sldIdLst)
        kept_indices: set[int] = set()
        desired_sldIds = []

        for page_num, s_spec in enumerate(slides_spec, 1):
            layout = s_spec["layout"]
            if layout == "cover" and info["cover_index"] not in kept_indices:
                idx = info["cover_index"]
                kept_indices.add(idx)
                slide = prs.slides[idx]
                _populate_template_cover(slide, s_spec, meta, info)
                sldId = orig_sldIds[idx]
            elif layout == "toc" and info["toc_index"] is not None and info["toc_index"] not in kept_indices:
                idx = info["toc_index"]
                kept_indices.add(idx)
                slide = prs.slides[idx]
                _populate_template_toc(slide, s_spec, info)
                sldId = orig_sldIds[idx]
            elif layout == "closing" and info["closing_index"] is not None and info["closing_index"] not in kept_indices:
                idx = info["closing_index"]
                kept_indices.add(idx)
                slide = prs.slides[idx]
                _populate_template_closing(slide, s_spec, info)
                sldId = orig_sldIds[idx]
            elif layout in CONTENT_RENDERERS:
                src_content_slide = prs.slides[info["content_index"]]
                slide = prs.slides.add_slide(src_content_slide.slide_layout)
                _clone_chrome_onto_slide(
                    src_content_slide,
                    slide,
                    title=str(s_spec.get("title") or ""),
                    short_title=short_title,
                    page_num=page_num,
                    info=info,
                )
                _render_content_slide(layout, slide, s_spec, theme, base_dir)
                sldId = prs.slides._sldIdLst[-1]
            else:
                blank_layout = prs.slides[info["content_index"]].slide_layout
                slide = prs.slides.add_slide(blank_layout)
                if layout == "cover":
                    render_cover(slide, s_spec, meta, theme)
                elif layout == "toc":
                    render_toc(slide, s_spec, meta, theme)
                else:
                    render_closing(slide, s_spec, meta, theme)
                sldId = prs.slides._sldIdLst[-1]

            slide.notes_slide.notes_text_frame.text = str(s_spec.get("notes") or "")
            desired_sldIds.append(sldId)

        # Drop all unkept original template slides cleanly so no orphaned parts/notes serialize.
        for orig_idx, sldId in enumerate(orig_sldIds):
            if orig_idx not in kept_indices:
                prs.part.drop_rel(sldId.rId)
                prs.slides._sldIdLst.remove(sldId)

        for sldId in desired_sldIds:
            prs.slides._sldIdLst.remove(sldId)
            prs.slides._sldIdLst.append(sldId)
    else:
        theme = THEMES.get(theme_name, THEMES["academic-blue"])
        prs = Presentation()
        prs.slide_width = px(CANVAS_W_PX)
        prs.slide_height = px(CANVAS_H_PX)
        blank = prs.slide_layouts[6]

        for page_num, s_spec in enumerate(slides_spec, 1):
            slide = prs.slides.add_slide(blank)
            layout = s_spec["layout"]
            if layout == "cover":
                render_cover(slide, s_spec, meta, theme)
            elif layout == "toc":
                render_toc(slide, s_spec, meta, theme)
            elif layout == "closing":
                render_closing(slide, s_spec, meta, theme)
            else:
                render_standalone_chrome(
                    slide,
                    title=str(s_spec.get("title") or ""),
                    short_title=short_title,
                    page_num=page_num,
                    theme=theme,
                )
                _render_content_slide(layout, slide, s_spec, theme, base_dir)
            slide.notes_slide.notes_text_frame.text = str(s_spec.get("notes") or "")

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    removed_font_bytes = _slim_embedded_fonts(out_pptx) if slim_fonts else 0

    if notes_out is not None:
        notes_out.parent.mkdir(parents=True, exist_ok=True)
        notes_out.write_text(build_speaker_notes_md(spec, out_pptx.name), encoding="utf-8")

    return {
        "pptx": str(out_pptx),
        "bytes": out_pptx.stat().st_size,
        "slides": len(slides_spec),
        "font_regular": theme.font_regular,
        "font_bold": theme.font_bold,
        "slimmed_font_bytes": removed_font_bytes,
        "notes_out": str(notes_out) if notes_out else None,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build native .pptx from linted deck_spec.json.")
    parser.add_argument("spec", type=Path, help="Path to deck_spec.json")
    parser.add_argument("-o", "--output", type=Path, required=True, help="Output .pptx path")
    parser.add_argument("--template", type=Path, default=None, help="Optional reference .pptx template")
    parser.add_argument("--theme", choices=sorted(THEMES), default="academic-blue", help="Standalone theme")
    parser.add_argument("--notes-out", type=Path, default=None, help="Optional synchronized speaker notes Markdown path")
    parser.add_argument("--no-slim-fonts", action="store_true", help="Keep oversized embedded .fntdata blobs")
    parser.add_argument("--skip-lint", action="store_true", help="Skip Gate 2 spec lint")
    args = parser.parse_args(argv)

    spec = json.loads(args.spec.read_text(encoding="utf-8"))
    if not args.skip_lint:
        report = lint_spec(spec)
        if not report["ok"]:
            print(f"[ERROR] Gate 2 lint failed with {len(report['errors'])} violation(s):", file=sys.stderr)
            for err in report["errors"]:
                print(f"  - {err}", file=sys.stderr)
            return 1

    res = build_deck(
        spec,
        args.output,
        template_path=args.template,
        theme_name=args.theme,
        slim_fonts=not args.no_slim_fonts,
        notes_out=args.notes_out,
        base_dir=args.spec.resolve().parent,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
