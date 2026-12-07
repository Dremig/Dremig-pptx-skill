#!/usr/bin/env python3
"""Extract strictly projector-visible slide content (excluding speaker notes) for blind audience review."""
from __future__ import annotations

import argparse
import posixpath
import sys
import zipfile
from pathlib import Path
from lxml import etree

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
EMU_PER_PX = 9525.0


def _ordered_slide_parts(zf: zipfile.ZipFile) -> list[str]:
    names = set(zf.namelist())
    if "ppt/presentation.xml" in names and "ppt/_rels/presentation.xml.rels" in names:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        rid_to_target = {}
        for rel in pres_rels.findall("rel:Relationship", NS):
            if rel.get("TargetMode") == "External":
                continue
            raw = rel.get("Target", "")
            rid_to_target[rel.get("Id", "")] = raw.lstrip("/") if raw.startswith("/") else posixpath.normpath(f"ppt/{raw}").lstrip("/")
        ordered = [
            rid_to_target[s.get(f"{{{NS['r']}}}id", "")]
            for s in pres.findall("p:sldIdLst/p:sldId", NS)
            if rid_to_target.get(s.get(f"{{{NS['r']}}}id", "")) in names
        ]
        if ordered:
            return ordered
    return sorted(
        (n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")),
        key=lambda s: int(s.rsplit("slide", 1)[1].split(".", 1)[0]),
    )


def _box_px(xfrm) -> tuple[float, float, float, float]:
    if xfrm is None:
        return (0.0, 0.0, 0.0, 0.0)
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return (0.0, 0.0, 0.0, 0.0)
    return (
        int(off.get("x", "0")) / EMU_PER_PX,
        int(off.get("y", "0")) / EMU_PER_PX,
        int(ext.get("cx", "0")) / EMU_PER_PX,
        int(ext.get("cy", "0")) / EMU_PER_PX,
    )


def _txbody_lines(txBody) -> list[str]:
    if txBody is None:
        return []
    out: list[str] = []
    for p in txBody.findall("a:p", NS):
        txt = "".join((t.text or "") for t in p.findall(".//a:t", NS)).strip()
        if txt:
            out.append(txt)
    return out


def _collect_slide_items(container, ox: float = 0.0, oy: float = 0.0, sx: float = 1.0, sy: float = 1.0) -> list[tuple[float, float, str]]:
    items: list[tuple[float, float, str]] = []
    for node in list(container):
        tag = node.tag.split("}")[-1]
        if tag == "sp":
            spPr = node.find("p:spPr", NS)
            x, y, _, _ = _box_px(spPr.find("a:xfrm", NS) if spPr is not None else None)
            lines = _txbody_lines(node.find("p:txBody", NS))
            if lines:
                items.append((oy + y * sy, ox + x * sx, " | ".join(lines)))
        elif tag == "pic":
            spPr = node.find("p:spPr", NS)
            x, y, w, h = _box_px(spPr.find("a:xfrm", NS) if spPr is not None else None)
            px_x, px_y, px_w, px_h = ox + x * sx, oy + y * sy, w * sx, h * sy
            is_bg = px_w >= 1150 and px_h >= 650
            is_logo = px_y < 105 and px_x > 850 and px_w < 400 and px_h < 105
            if not is_bg and not is_logo and px_w > 60 and px_h > 40:
                items.append((px_y, px_x, f"[EMBEDDED_FIGURE {px_w:.0f}x{px_h:.0f}px @ ({px_x:.0f},{px_y:.0f}) — 见对应页 PNG]"))
        elif tag == "graphicFrame":
            x, y, _, _ = _box_px(node.find("p:xfrm", NS))
            tbl = node.find(".//a:tbl", NS)
            if tbl is None:
                continue
            rows_md: list[str] = []
            for ri, tr in enumerate(tbl.findall("a:tr", NS)):
                cells = [" / ".join(_txbody_lines(tc.find("a:txBody", NS))) for tc in tr.findall("a:tc", NS)]
                rows_md.append("| " + " | ".join(cells) + " |")
                if ri == 0:
                    rows_md.append("|" + "|".join(["---"] * len(cells)) + "|")
            if rows_md:
                items.append((oy + y * sy, ox + x * sx, "\n".join(rows_md)))
        elif tag == "grpSp":
            grpSpPr = node.find("p:grpSpPr", NS)
            xf = grpSpPr.find("a:xfrm", NS) if grpSpPr is not None else None
            box = _box_px(xf)
            chOff = xf.find("a:chOff", NS) if xf is not None else None
            chExt = xf.find("a:chExt", NS) if xf is not None else None
            if xf is not None and chOff is not None and chExt is not None and int(chExt.get("cx", "0")) and int(chExt.get("cy", "0")):
                cx0, cy0 = int(chOff.get("x", "0")) / EMU_PER_PX, int(chOff.get("y", "0")) / EMU_PER_PX
                cw0, ch0 = int(chExt.get("cx")) / EMU_PER_PX, int(chExt.get("cy")) / EMU_PER_PX
                nsx, nsy = sx * (box[2] / cw0), sy * (box[3] / ch0)
                items.extend(_collect_slide_items(node, ox + box[0] * sx - cx0 * nsx, oy + box[1] * sy - cy0 * nsy, nsx, nsy))
            else:
                items.extend(_collect_slide_items(node, ox, oy, sx, sy))
    return items


def _read_slides_text(pptx_path: Path) -> list[list[str]]:
    with zipfile.ZipFile(pptx_path, "r") as zf:
        slide_parts = _ordered_slide_parts(zf)
        slides_out: list[list[str]] = []
        for sp in slide_parts:
            sroot = etree.fromstring(zf.read(sp))
            spTree = sroot.find("p:cSld/p:spTree", NS)
            raw_items = _collect_slide_items(spTree) if spTree is not None else []
            raw_items.sort(key=lambda it: (round(it[0] / 8.0), round(it[1] / 12.0)))
            slides_out.append([txt for _, _, txt in raw_items])
        return slides_out


def extract_audience_view(pptx_path: Path, prev_pptx_path: Path | None = None) -> str:
    """Build a projector-only Markdown packet (speaker notes stripped) for zero-context review."""
    slides = _read_slides_text(pptx_path)
    lines = [
        f"# 盲听观众可见视图（仅投影画面，不含演讲备注）",
        "",
        f"源文件：`{pptx_path.name}`（共 {len(slides)} 页）。",
        "",
    ]
    for idx, blocks in enumerate(slides, 1):
        lines.append(f"## Slide {idx}")
        lines.append("")
        for blk in blocks:
            if "\n" in blk:
                lines.append(blk)
            else:
                lines.append(f"- {blk}")
        lines.append("")

    if prev_pptx_path is not None and prev_pptx_path.is_file():
        prev_slides = _read_slides_text(prev_pptx_path)
        tail = prev_slides[-4:-1] if len(prev_slides) >= 4 else prev_slides[:-1]
        lines.extend([
            "---",
            "",
            f"## 上期汇报末尾页可见原文（`{prev_pptx_path.name}`，供连续性核对）",
            "",
        ])
        start_num = max(1, len(prev_slides) - len(tail))
        for offset, blocks in enumerate(tail):
            lines.append(f"### 上期 Slide {start_num + offset}")
            lines.append("")
            for blk in blocks:
                lines.append(blk if "\n" in blk else f"- {blk}")
            lines.append("")

    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Extract slide-visible text and figure slots (without notes) for blind audience review.")
    parser.add_argument("pptx", type=Path, help="Compiled target .pptx")
    parser.add_argument("-o", "--output", type=Path, default=None, help="Output Markdown path (prints to stdout if omitted)")
    parser.add_argument("--prev-pptx", type=Path, default=None, help="Optional previous meeting .pptx for continuity cross-check")
    args = parser.parse_args(argv)

    md = extract_audience_view(args.pptx, args.prev_pptx)
    if args.output is not None:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(md, encoding="utf-8")
    else:
        print(md)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
