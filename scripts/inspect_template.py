#!/usr/bin/env python3
"""Inspect an existing .pptx template for layout roles, dominant fonts, chrome bounds, and font bloat."""
from __future__ import annotations

import argparse
import json
import sys
import zipfile
from collections import Counter
from pathlib import Path
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

EMU_PER_PX = 9525


def _text_of(shape) -> str:
    if not shape.has_text_frame:
        return ""
    return " ".join(p.text.strip() for p in shape.text_frame.paragraphs if p.text.strip())


def inspect_template(pptx_path: Path) -> dict:
    """Analyze slide dimensions, fonts, cover/toc/content/closing indices, and embedded font sizes."""
    prs = Presentation(str(pptx_path))
    w_px = round(prs.slide_width / EMU_PER_PX)
    h_px = round(prs.slide_height / EMU_PER_PX)

    latin_counts: Counter[str] = Counter()
    ea_counts: Counter[str] = Counter()
    bold_counts: Counter[str] = Counter()
    slide_roles: list[dict] = []

    for idx, slide in enumerate(prs.slides):
        texts = []
        pic_count = 0
        for shp in slide.shapes:
            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pic_count += 1
            t = _text_of(shp)
            if t:
                texts.append((round(shp.top / EMU_PER_PX), t))
            if shp.has_text_frame:
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        rPr = r._r.find(qn("a:rPr"))
                        if rPr is None:
                            continue
                        is_bold = rPr.get("b") == "1"
                        lat = rPr.find(qn("a:latin"))
                        ea = rPr.find(qn("a:ea"))
                        if lat is not None and lat.get("typeface") and not lat.get("typeface").startswith("+"):
                            if is_bold:
                                bold_counts[lat.get("typeface")] += 1
                            else:
                                latin_counts[lat.get("typeface")] += 1
                        if ea is not None and ea.get("typeface") and not ea.get("typeface").startswith("+"):
                            ea_counts[ea.get("typeface")] += 1
        joined = " ".join(t for _, t in texts)
        slide_roles.append({
            "index": idx,
            "pictures": pic_count,
            "chars": len(joined),
            "preview": joined[:70],
        })

    cover_idx = 0
    closing_idx = len(prs.slides) - 1 if len(prs.slides) > 1 else None
    toc_idx = None
    if len(prs.slides) >= 3:
        s1_text = slide_roles[1]["preview"]
        if "01" in s1_text and "02" in s1_text:
            toc_idx = 1

    content_idx = 2 if toc_idx == 1 and len(prs.slides) > 2 else (1 if len(prs.slides) > 1 else 0)
    # Detect header and footer bounds from content_idx
    header_y_max_px = 98
    footer_y_min_px = 678
    if prs.slides:
        cslide = prs.slides[content_idx]
        low_ys = [round((s.top + s.height) / EMU_PER_PX) for s in cslide.shapes if round(s.top / EMU_PER_PX) < 40 and round(s.height / EMU_PER_PX) < 120]
        if low_ys:
            header_y_max_px = min(115, max(low_ys) + 4)

    font_regular = (latin_counts.most_common(1) or ea_counts.most_common(1) or [("Microsoft YaHei", 1)])[0][0]
    font_bold = (bold_counts.most_common(1) or [(font_regular, 1)])[0][0]

    embedded_fonts: list[dict] = []
    total_font_bytes = 0
    with zipfile.ZipFile(pptx_path) as zf:
        for info in zf.infolist():
            if info.filename.startswith("ppt/fonts/") and not info.filename.endswith("/"):
                embedded_fonts.append({"part": info.filename, "bytes": info.file_size})
                total_font_bytes += info.file_size

    return {
        "path": str(pptx_path),
        "file_bytes": pptx_path.stat().st_size,
        "canvas_px": [w_px, h_px],
        "slide_count": len(prs.slides),
        "cover_index": cover_idx,
        "toc_index": toc_idx,
        "content_index": content_idx,
        "closing_index": closing_idx,
        "header_y_max_px": header_y_max_px,
        "footer_y_min_px": footer_y_min_px,
        "font_regular": font_regular,
        "font_bold": font_bold,
        "latin_faces": dict(latin_counts.most_common(6)),
        "ea_faces": dict(ea_counts.most_common(6)),
        "embedded_font_bytes": total_font_bytes,
        "embedded_fonts": embedded_fonts,
        "slides": slide_roles,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Inspect a reference .pptx template.")
    parser.add_argument("template", type=Path, help="Path to template .pptx")
    parser.add_argument("--json", action="store_true", help="Print JSON summary")
    args = parser.parse_args(argv)
    if not args.template.is_file():
        print(f"[ERROR] Template not found: {args.template}", file=sys.stderr)
        return 1
    info = inspect_template(args.template)
    if args.json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
    else:
        print(f"Template: {info['path']} ({info['file_bytes'] / (1024*1024):.2f} MB)")
        print(f"Canvas:   {info['canvas_px'][0]}x{info['canvas_px'][1]} px | Slides: {info['slide_count']}")
        print(f"Roles:    cover={info['cover_index']} toc={info['toc_index']} content={info['content_index']} closing={info['closing_index']}")
        print(f"Fonts:    regular={info['font_regular']!r} bold={info['font_bold']!r}")
        print(f"Embedded: {len(info['embedded_fonts'])} font parts totaling {info['embedded_font_bytes'] / (1024*1024):.2f} MB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
