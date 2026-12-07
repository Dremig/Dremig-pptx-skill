#!/usr/bin/env python3
"""Slide preview renderer (LibreOffice PDF+PNG or Pillow fallback) and 2D OOXML geometry/fill auditor."""
from __future__ import annotations

import argparse
import io
import json
import math
import posixpath
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from ooxml_helpers import (  # noqa: E402
    CJK_FONT_CANDIDATES,
    MONO_FONT_CANDIDATES,
    FontCache as _FontCache,
    hex_to_rgb as _hex_to_rgb,
)

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

EMU_PER_PX = 9525.0
CANVAS_W = 1280
CANVAS_H = 720
ARROW_OR_CHEVRON_GEOMS = {"rightArrow", "leftArrow", "upArrow", "downArrow", "chevron", "homePlate"}


def _find_libreoffice_tools() -> tuple[str | None, str | None]:
    soffice = shutil.which("soffice")
    if not soffice and Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").is_file():
        soffice = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    pdftoppm = shutil.which("pdftoppm")
    return soffice, pdftoppm


def _extract_fill(el, default_none: bool = True) -> tuple[int, int, int] | None:
    if el is None:
        return None if default_none else (255, 255, 255)
    if el.find("a:noFill", NS) is not None:
        return None
    sf = el.find("a:solidFill", NS)
    if sf is not None:
        rgb = sf.find("a:srgbClr", NS)
        if rgb is not None:
            return _hex_to_rgb(rgb.get("val"))
        sch = sf.find("a:schemeClr", NS)
        if sch is not None:
            return {
                "bg1": (255, 255, 255),
                "lt1": (255, 255, 255),
                "tx1": (30, 41, 59),
                "accent1": (29, 78, 216),
            }.get(sch.get("val"), (242, 244, 248))
    gf = el.find("a:gradFill", NS)
    if gf is not None:
        gs = gf.findall("a:gsLst/a:gs", NS)
        if gs:
            rgb = gs[0].find("a:srgbClr", NS)
            if rgb is not None:
                return _hex_to_rgb(rgb.get("val"))
            return (242, 242, 242)
    return None if default_none else (255, 255, 255)


def _extract_line(spPr) -> tuple[tuple[int, int, int] | None, float, bool]:
    if spPr is None:
        return None, 0.0, False
    ln = spPr.find("a:ln", NS)
    if ln is None or ln.find("a:noFill", NS) is not None:
        return None, 0.0, False
    color = _extract_fill(ln, default_none=True)
    if color is None:
        return None, 0.0, False
    w_emu = int(ln.get("w", "12700"))
    w_px = max(1.0, w_emu / EMU_PER_PX)
    prst_dash = ln.find("a:prstDash", NS)
    dashed = prst_dash is not None and prst_dash.get("val", "solid") != "solid"
    return color, w_px, dashed


def _xfrm_box(xfrm) -> tuple[float, float, float, float] | None:
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return (
        int(off.get("x", "0")) / EMU_PER_PX,
        int(off.get("y", "0")) / EMU_PER_PX,
        int(ext.get("cx", "0")) / EMU_PER_PX,
        int(ext.get("cy", "0")) / EMU_PER_PX,
    )


def _measure_and_prepare_txBody(
    draw: ImageDraw.ImageDraw,
    txBody,
    box: tuple[float, float, float, float],
    fonts: _FontCache,
    default_color=(30, 41, 59),
    *,
    slide_w: float = CANVAS_W,
    header_y_max: float = 105.0,
    overflows: list[dict] | None = None,
    header_pic_min_x: float | None = None,
    has_box_bounds: bool = False,
) -> tuple[float, float, float, float, float, list[tuple[str, float, float, list[list[tuple[str, object, tuple[int, int, int], float]]]]]]:
    """Measure wrapped rich-run paragraphs inside `txBody` and detect horizontal/vertical overflow."""
    if txBody is None:
        return 0.0, 0.0, 0.0, 0.0, 0.0, []
    x, y, w, h = box
    bodyPr = txBody.find("a:bodyPr", NS)
    anchor = bodyPr.get("anchor", "t") if bodyPr is not None else "t"
    wrap_attr = bodyPr.get("wrap", "square") if bodyPr is not None else "square"
    ml = int(bodyPr.get("lIns", "38100")) / EMU_PER_PX if bodyPr is not None else 4.0
    mr = int(bodyPr.get("rIns", "38100")) / EMU_PER_PX if bodyPr is not None else 4.0
    mt = int(bodyPr.get("tIns", "19050")) / EMU_PER_PX if bodyPr is not None else 2.0
    mb = int(bodyPr.get("bIns", "19050")) / EMU_PER_PX if bodyPr is not None else 2.0
    avail_w = max(8.0, w - ml - mr)

    rendered_paras = []
    total_h = 0.0
    first_text = ""

    for p in txBody.findall("a:p", NS):
        pPr = p.find("a:pPr", NS)
        algn = pPr.get("algn", "l") if pPr is not None else "l"
        spc_bef = 0.0
        line_mult = 1.22
        if pPr is not None:
            sb = pPr.find("a:spcBef/a:spcPts", NS)
            if sb is not None:
                spc_bef = (int(sb.get("val", "0")) / 100.0) * (96.0 / 72.0)
            lnSpc = pPr.find("a:lnSpc/a:spcPct", NS)
            if lnSpc is not None:
                try:
                    line_mult = max(1.0, int(lnSpc.get("val", "122000")) / 100000.0)
                except ValueError:
                    pass

        runs = p.findall("a:r", NS)
        run_tokens: list[tuple[str, object, tuple[int, int, int], float]] = []
        para_raw = ""
        for r in runs:
            t_el = r.find("a:t", NS)
            txt = t_el.text or "" if t_el is not None else ""
            if not txt:
                continue
            para_raw += txt
            rPr = r.find("a:rPr", NS)
            sz_pt = int(rPr.get("sz", "1400")) / 100.0 if rPr is not None and rPr.get("sz") else 14.0
            size_px = sz_pt * (96.0 / 72.0)
            lat = rPr.find("a:latin", NS) if rPr is not None else None
            face = (lat.get("typeface") or "") if lat is not None else ""
            mono = any(m in face.lower() for m in ("consolas", "menlo", "mono"))
            is_bold = rPr.get("b") == "1" if rPr is not None else False
            col = _extract_fill(rPr, default_none=True) or default_color
            font = fonts.get(int(round(size_px)), mono=mono, bold=is_bold)
            run_tokens.append((txt, font, col, size_px))

        if not para_raw.strip():
            continue
        if not first_text:
            first_text = para_raw.strip()

        max_sz_px = max((tok[3] for tok in run_tokens), default=14.0)
        line_h = max(12.0, max_sz_px * line_mult)

        # Split runs onto wrapped visual lines while tracking per-run styling
        wrapped_lines: list[list[tuple[str, object, tuple[int, int, int], float]]] = [[]]
        cur_w = 0.0
        for txt, font, col, sz_px in run_tokens:
            for seg_idx, raw_seg in enumerate(txt.split("\n")):
                if seg_idx > 0:
                    wrapped_lines.append([])
                    cur_w = 0.0
                for ch in raw_seg:
                    cw = draw.textlength(ch, font=font)
                    if wrap_attr != "none" and cur_w > 0 and cur_w + cw > avail_w:
                        wrapped_lines.append([])
                        cur_w = 0.0
                    cur_line = wrapped_lines[-1]
                    if cur_line and cur_line[-1][1] is font and cur_line[-1][2] == col:
                        prev_t, prev_f, prev_c, prev_s = cur_line[-1]
                        cur_line[-1] = (prev_t + ch, prev_f, prev_c, prev_s)
                    else:
                        cur_line.append((ch, font, col, sz_px))
                    cur_w += cw

        p_h = spc_bef + len(wrapped_lines) * line_h
        total_h += p_h
        rendered_paras.append((algn, spc_bef, line_h, wrapped_lines))

    if rendered_paras and overflows is not None:
        avail_h = max(0.0, h - mt - mb)
        if wrap_attr != "none" and total_h > avail_h + 4.0:
            overflows.append({
                "kind": "vertical_box_overflow",
                "box_px": [round(x, 1), round(y, 1), round(w, 1), round(h, 1)],
                "rendered_h_px": round(total_h, 1),
                "avail_h_px": round(avail_h, 1),
                "text": first_text[:36],
            })

        right_limit = (header_pic_min_x - 8.0) if (header_pic_min_x is not None and y < header_y_max) else (slide_w - 10.0)
        if wrap_attr == "none":
            reported_horiz = False
            for algn, _, _, wrapped_lines in rendered_paras:
                for line_segs in wrapped_lines:
                    tw = sum(draw.textlength(seg[0], font=seg[1]) for seg in line_segs)
                    line_txt = "".join(seg[0] for seg in line_segs)
                    if algn == "ctr":
                        tx = x + ml + (avail_w - tw) / 2.0
                    elif algn == "r":
                        tx = x + w - mr - tw
                    else:
                        tx = x + ml
                    hits_slide_edge = tx + tw > right_limit
                    hits_box_bounds = (has_box_bounds or w < slide_w * 0.85) and (tw > avail_w + 6.0)
                    if not reported_horiz and (hits_slide_edge or hits_box_bounds):
                        overflows.append({
                            "kind": "horizontal_nowrap_overflow",
                            "box_px": [round(x, 1), round(y, 1), round(w, 1), round(h, 1)],
                            "text_w_px": round(tw, 1),
                            "avail_w_px": round(avail_w, 1),
                            "right_edge_px": round(tx + tw, 1),
                            "limit_px": round(right_limit, 1),
                            "text": line_txt[:36],
                        })
                        reported_horiz = True

    return total_h, ml, mr, mt, mb, rendered_paras


def _draw_txBody(
    draw: ImageDraw.ImageDraw,
    txBody,
    box: tuple[float, float, float, float],
    fonts: _FontCache,
    default_color=(30, 41, 59),
    *,
    slide_w: float = CANVAS_W,
    header_y_max: float = 105.0,
    overflows: list[dict] | None = None,
    header_pic_min_x: float | None = None,
    has_box_bounds: bool = False,
) -> float:
    total_h, ml, mr, mt, mb, rendered_paras = _measure_and_prepare_txBody(
        draw,
        txBody,
        box,
        fonts,
        default_color=default_color,
        slide_w=slide_w,
        header_y_max=header_y_max,
        overflows=overflows,
        header_pic_min_x=header_pic_min_x,
        has_box_bounds=has_box_bounds,
    )
    if not rendered_paras or txBody is None:
        return total_h

    x, y, w, h = box
    bodyPr = txBody.find("a:bodyPr", NS)
    anchor = bodyPr.get("anchor", "t") if bodyPr is not None else "t"
    avail_w = max(8.0, w - ml - mr)

    if anchor == "ctr":
        cur_y = y + mt + max(0.0, (h - mt - mb - total_h) / 2.0)
    elif anchor == "b":
        cur_y = y + h - mb - total_h
    else:
        cur_y = y + mt

    for algn, spc_bef, line_h, wrapped_lines in rendered_paras:
        cur_y += spc_bef
        for line_segs in wrapped_lines:
            if cur_y > y + h - 2:
                break
            tw = sum(draw.textlength(seg[0], font=seg[1]) for seg in line_segs)
            if algn == "ctr":
                tx = x + ml + (avail_w - tw) / 2.0
            elif algn == "r":
                tx = x + w - mr - tw
            else:
                tx = x + ml
            rx = tx
            for seg_txt, seg_font, seg_col, _ in line_segs:
                draw.text((rx, cur_y), seg_txt, fill=seg_col, font=seg_font)
                rx += draw.textlength(seg_txt, font=seg_font)
            cur_y += line_h

    return total_h


def _draw_dashed_rect(draw: ImageDraw.ImageDraw, x0: float, y0: float, x1: float, y1: float, color, width: int) -> None:
    for sx, sy, ex, ey in ((x0, y0, x1, y0), (x1, y0, x1, y1), (x1, y1, x0, y1), (x0, y1, x0, y0)):
        length = math.hypot(ex - sx, ey - sy)
        if length < 1:
            continue
        dx, dy = (ex - sx) / length, (ey - sy) / length
        pos = 0.0
        while pos < length:
            seg_end = min(length, pos + 7.0)
            draw.line((sx + dx * pos, sy + dy * pos, sx + dx * seg_end, sy + dy * seg_end), fill=color, width=width)
            pos += 12.0


def _draw_polygon_shape(draw: ImageDraw.ImageDraw, geom: str, x: float, y: float, w: float, h: float, fill, line_col, line_w: float) -> bool:
    lw = max(1, int(round(line_w)))
    if geom == "rightArrow":
        sx = x + w * 0.56
        pts = [(x, y + h * 0.28), (sx, y + h * 0.28), (sx, y), (x + w, y + h * 0.5), (sx, y + h), (sx, y + h * 0.72), (x, y + h * 0.72)]
    elif geom == "leftArrow":
        sx = x + w * 0.44
        pts = [(x + w, y + h * 0.28), (sx, y + h * 0.28), (sx, y), (x, y + h * 0.5), (sx, y + h), (sx, y + h * 0.72), (x + w, y + h * 0.72)]
    elif geom == "downArrow":
        sy = y + h * 0.56
        pts = [(x + w * 0.28, y), (x + w * 0.72, y), (x + w * 0.72, sy), (x + w, sy), (x + w * 0.5, y + h), (x, sy), (x + w * 0.28, sy)]
    elif geom == "upArrow":
        sy = y + h * 0.44
        pts = [(x + w * 0.5, y), (x + w, sy), (x + w * 0.72, sy), (x + w * 0.72, y + h), (x + w * 0.28, y + h), (x + w * 0.28, sy), (x, sy)]
    elif geom in {"chevron", "homePlate"}:
        tip = min(18.0, w * 0.16)
        if geom == "homePlate":
            pts = [(x, y), (x + w - tip, y), (x + w, y + h * 0.5), (x + w - tip, y + h), (x, y + h)]
        else:
            pts = [(x, y), (x + w - tip, y), (x + w, y + h * 0.5), (x + w - tip, y + h), (x, y + h), (x + tip, y + h * 0.5)]
    else:
        return False
    draw.polygon(pts, fill=fill, outline=line_col, width=lw)
    return True


def _render_and_audit_tree(
    img: Image.Image,
    draw: ImageDraw.ImageDraw,
    container,
    rels_map: dict[str, str],
    zf: zipfile.ZipFile,
    fonts: _FontCache,
    ox: float = 0.0,
    oy: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
    *,
    slide_w: float = CANVAS_W,
    header_y_max: float = 105.0,
    footer_y_min: float = 674.0,
    overflows: list[dict] | None = None,
    header_pic_min_x: float | None = None,
    audit_boxes: list[dict] | None = None,
    paint: bool = True,
) -> None:
    """Walk `spTree` cleanly, optionally painting onto `img` and always collecting geometry audit items."""
    for node in list(container):
        tag = node.tag.split("}")[-1]
        if tag == "pic":
            spPr = node.find("p:spPr", NS)
            box = _xfrm_box(spPr.find("a:xfrm", NS) if spPr is not None else None)
            blip = node.find(".//a:blip", NS)
            if box:
                x, y, w, h = ox + box[0] * sx, oy + box[1] * sy, box[2] * sx, box[3] * sy
                if audit_boxes is not None and y >= header_y_max - 4 and y + h <= footer_y_min + 6:
                    audit_boxes.append({
                        "kind": "pic",
                        "box": (x, y, w, h),
                        "text_h": 0.0,
                        "avail_h": h,
                        "is_text_overlay": False,
                        "is_connector_or_arrow": False,
                        "text_preview": "[picture]",
                    })
                if paint and blip is not None:
                    rid = blip.get(f"{{{NS['r']}}}embed")
                    target = rels_map.get(rid or "")
                    if target and target in zf.namelist():
                        pw, ph = max(1, int(round(w))), max(1, int(round(h)))
                        try:
                            pic = Image.open(io.BytesIO(zf.read(target))).convert("RGBA").resize((pw, ph), Image.Resampling.LANCZOS)
                            img.paste(pic, (int(round(x)), int(round(y))), pic)
                        except Exception:
                            pass
        elif tag == "sp":
            spPr = node.find("p:spPr", NS)
            box = _xfrm_box(spPr.find("a:xfrm", NS) if spPr is not None else None)
            if not box:
                continue
            x, y, w, h = ox + box[0] * sx, oy + box[1] * sy, box[2] * sx, box[3] * sy
            fill = _extract_fill(spPr, default_none=True)
            line_col, line_w, dashed = _extract_line(spPr)
            prst = spPr.find("a:prstGeom", NS)
            geom = prst.get("prst", "rect") if prst is not None else "rect"

            if paint and (fill is not None or line_col is not None):
                if not _draw_polygon_shape(draw, geom, x, y, w, h, fill, None if dashed else line_col, line_w):
                    if geom == "ellipse":
                        draw.ellipse((x, y, x + w, y + h), fill=fill, outline=None if dashed else line_col, width=int(round(line_w)))
                    elif geom in {"roundRect", "round2SameRect"}:
                        rad = max(4.0, min(w, h) * 0.10)
                        draw.rounded_rectangle((x, y, x + w, y + h), radius=rad, fill=fill, outline=None if dashed else line_col, width=int(round(line_w)))
                    else:
                        draw.rectangle((x, y, x + w, y + h), fill=fill, outline=None if dashed else line_col, width=int(round(line_w)))
                if dashed and line_col is not None:
                    _draw_dashed_rect(draw, x, y, x + w, y + h, line_col, max(1, int(round(line_w))))

            txBody = node.find("p:txBody", NS)
            has_bounds = fill is not None or line_col is not None
            if paint:
                text_h = _draw_txBody(
                    draw, txBody, (x, y, w, h), fonts,
                    slide_w=slide_w, header_y_max=header_y_max,
                    overflows=overflows, header_pic_min_x=header_pic_min_x, has_box_bounds=has_bounds,
                )
            else:
                text_h, _, _, _, _, _ = _measure_and_prepare_txBody(
                    draw, txBody, (x, y, w, h), fonts,
                    slide_w=slide_w, header_y_max=header_y_max,
                    overflows=overflows, header_pic_min_x=header_pic_min_x, has_box_bounds=has_bounds,
                )

            if audit_boxes is not None and y >= header_y_max - 4 and y + h <= footer_y_min + 6 and min(w, h) > 10.0:
                bodyPr = txBody.find("a:bodyPr", NS) if txBody is not None else None
                mt = int(bodyPr.get("tIns", "19050")) / EMU_PER_PX if bodyPr is not None else 2.0
                mb = int(bodyPr.get("bIns", "19050")) / EMU_PER_PX if bodyPr is not None else 2.0
                txt_preview = "".join((t.text or "") for t in (txBody.findall(".//a:t", NS) if txBody is not None else ())).strip()[:30]
                audit_boxes.append({
                    "kind": "sp",
                    "geom": geom,
                    "box": (x, y, w, h),
                    "text_h": text_h,
                    "avail_h": max(1.0, h - mt - mb),
                    "is_text_overlay": (fill is None and line_col is None),
                    "is_connector_or_arrow": (geom in ARROW_OR_CHEVRON_GEOMS),
                    "has_box": has_bounds,
                    "text_preview": txt_preview,
                })
        elif tag == "cxnSp":
            spPr = node.find("p:spPr", NS)
            xfrm = spPr.find("a:xfrm", NS) if spPr is not None else None
            box = _xfrm_box(xfrm)
            if not box or not paint:
                continue
            col, lw, dashed = _extract_line(spPr)
            col = col or (71, 85, 105)
            x1, y1 = ox + box[0] * sx, oy + box[1] * sy
            x2, y2 = x1 + box[2] * sx, y1 + box[3] * sy
            if dashed:
                length = max(1.0, math.hypot(x2 - x1, y2 - y1))
                dx, dy = (x2 - x1) / length, (y2 - y1) / length
                pos = 0.0
                while pos < length:
                    draw.line((x1 + dx * pos, y1 + dy * pos, x1 + dx * min(length, pos + 7.0), y1 + dy * min(length, pos + 7.0)), fill=col, width=max(2, int(round(lw))))
                    pos += 12.0
            else:
                draw.line((x1, y1, x2, y2), fill=col, width=max(2, int(round(lw))))
            ln = spPr.find("a:ln", NS) if spPr is not None else None
            tail = ln.find("a:tailEnd", NS) if ln is not None else None
            head_e = ln.find("a:headEnd", NS) if ln is not None else None
            tip_pts = None
            head = 8.0
            if tail is not None and tail.get("type") == "triangle":
                ang = math.atan2(y2 - y1, x2 - x1)
                tip_pts = [(x2, y2), (x2 - head * math.cos(ang - 0.45), y2 - head * math.sin(ang - 0.45)), (x2 - head * math.cos(ang + 0.45), y2 - head * math.sin(ang + 0.45))]
            elif head_e is not None and head_e.get("type") == "triangle":
                ang = math.atan2(y1 - y2, x1 - x2)
                tip_pts = [(x1, y1), (x1 - head * math.cos(ang - 0.45), y1 - head * math.sin(ang - 0.45)), (x1 - head * math.cos(ang + 0.45), y1 - head * math.sin(ang + 0.45))]
            if tip_pts:
                draw.polygon(tip_pts, fill=col)
        elif tag == "graphicFrame":
            box = _xfrm_box(node.find("p:xfrm", NS))
            tbl = node.find(".//a:tbl", NS)
            if not box or tbl is None:
                continue
            tx0, ty0, tw, th = ox + box[0] * sx, oy + box[1] * sy, box[2] * sx, box[3] * sy
            col_ws = [int(c.get("w", "0")) / EMU_PER_PX * sx for c in tbl.findall("a:tblGrid/a:gridCol", NS)]
            cur_y = ty0
            for tr in tbl.findall("a:tr", NS):
                rh = int(tr.get("h", "0")) / EMU_PER_PX * sy
                cur_x = tx0
                for ci, tc in enumerate(tr.findall("a:tc", NS)):
                    cw = col_ws[ci] if ci < len(col_ws) else 100.0
                    tcPr = tc.find("a:tcPr", NS)
                    if paint:
                        c_fill = _extract_fill(tcPr, default_none=False)
                        draw.rectangle((cur_x, cur_y, cur_x + cw, cur_y + rh), fill=c_fill)
                        for b_tag, seg in (
                            ("a:lnL", (cur_x, cur_y, cur_x, cur_y + rh)),
                            ("a:lnR", (cur_x + cw, cur_y, cur_x + cw, cur_y + rh)),
                            ("a:lnT", (cur_x, cur_y, cur_x + cw, cur_y)),
                            ("a:lnB", (cur_x, cur_y + rh, cur_x + cw, cur_y + rh)),
                        ):
                            ln_el = tcPr.find(b_tag, NS) if tcPr is not None else None
                            if ln_el is not None and ln_el.find("a:noFill", NS) is None:
                                bcol = _extract_fill(ln_el, default_none=True) or (203, 213, 225)
                                draw.line(seg, fill=bcol, width=1)
                        _draw_txBody(draw, tc.find("a:txBody", NS), (cur_x, cur_y, cw, rh), fonts, slide_w=slide_w, header_y_max=header_y_max, overflows=overflows, has_box_bounds=True)
                    else:
                        _measure_and_prepare_txBody(draw, tc.find("a:txBody", NS), (cur_x, cur_y, cw, rh), fonts, slide_w=slide_w, header_y_max=header_y_max, overflows=overflows, has_box_bounds=True)
                    cur_x += cw
                cur_y += rh
            if audit_boxes is not None and ty0 >= header_y_max - 4 and ty0 + th <= footer_y_min + 6:
                audit_boxes.append({
                    "kind": "tbl",
                    "box": (tx0, ty0, tw, max(th, cur_y - ty0)),
                    "text_h": 0.0,
                    "avail_h": th,
                    "is_text_overlay": False,
                    "is_connector_or_arrow": False,
                    "text_preview": "[table]",
                })
        elif tag == "grpSp":
            grpSpPr = node.find("p:grpSpPr", NS)
            xf = grpSpPr.find("a:xfrm", NS) if grpSpPr is not None else None
            box = _xfrm_box(xf)
            if box and xf is not None:
                chOff = xf.find("a:chOff", NS)
                chExt = xf.find("a:chExt", NS)
                if chOff is not None and chExt is not None and int(chExt.get("cx", "0")) and int(chExt.get("cy", "0")):
                    cx0 = int(chOff.get("x", "0")) / EMU_PER_PX
                    cy0 = int(chOff.get("y", "0")) / EMU_PER_PX
                    cw0 = int(chExt.get("cx")) / EMU_PER_PX
                    ch0 = int(chExt.get("cy")) / EMU_PER_PX
                    nsx = sx * (box[2] / cw0)
                    nsy = sy * (box[3] / ch0)
                    nox = ox + box[0] * sx - cx0 * nsx
                    noy = oy + box[1] * sy - cy0 * nsy
                    _render_and_audit_tree(
                        img, draw, node, rels_map, zf, fonts, nox, noy, nsx, nsy,
                        slide_w=slide_w, header_y_max=header_y_max, footer_y_min=footer_y_min,
                        overflows=overflows, header_pic_min_x=header_pic_min_x, audit_boxes=audit_boxes, paint=paint,
                    )
                    continue
            _render_and_audit_tree(
                img, draw, node, rels_map, zf, fonts, ox, oy, sx, sy,
                slide_w=slide_w, header_y_max=header_y_max, footer_y_min=footer_y_min,
                overflows=overflows, header_pic_min_x=header_pic_min_x, audit_boxes=audit_boxes, paint=paint,
            )


def _check_overlaps_and_underfilled(audit_boxes: list[dict]) -> tuple[list[dict], list[dict]]:
    overlaps: list[dict] = []
    underfilled: list[dict] = []

    for i, a in enumerate(audit_boxes):
        ax, ay, aw, ah = a["box"]
        area_a = max(1.0, aw * ah)

        # Underfilled check: tall bordered/filled standalone card with sparse vertical text fill
        if (
            a.get("kind") == "sp"
            and a.get("has_box")
            and not a.get("is_connector_or_arrow")
            and ah >= 160.0
            and aw >= 120.0
            and a.get("text_h", 0.0) > 0.0
        ):
            # Ignore container boxes that visually enclose other inner shapes/tables/pictures
            encloses_child = any(
                j != i
                and (
                    min(ax + aw, b["box"][0] + b["box"][2]) - max(ax, b["box"][0]) > 0
                    and min(ay + ah, b["box"][1] + b["box"][3]) - max(ay, b["box"][1]) > 0
                    and (
                        (min(ax + aw, b["box"][0] + b["box"][2]) - max(ax, b["box"][0]))
                        * (min(ay + ah, b["box"][1] + b["box"][3]) - max(ay, b["box"][1]))
                        >= 0.70 * max(1.0, b["box"][2] * b["box"][3])
                    )
                    and b["box"][2] * b["box"][3] < area_a
                )
                for j, b in enumerate(audit_boxes)
            )
            if not encloses_child:
                v_fill = a["text_h"] / max(1.0, a["avail_h"])
                if v_fill < 0.36:
                    underfilled.append({
                        "kind": "underfilled_box",
                        "box_px": [round(ax, 1), round(ay, 1), round(aw, 1), round(ah, 1)],
                        "vertical_fill_ratio": round(v_fill, 3),
                        "text": a.get("text_preview", ""),
                    })

        if a.get("is_text_overlay") or a.get("is_connector_or_arrow"):
            continue
        for j in range(i + 1, len(audit_boxes)):
            b = audit_boxes[j]
            if b.get("is_text_overlay") or b.get("is_connector_or_arrow"):
                continue
            bx, by, bw, bh = b["box"]
            ix = min(ax + aw, bx + bw) - max(ax, bx)
            iy = min(ay + ah, by + bh) - max(ay, by)
            if ix <= 0 or iy <= 0:
                continue
            inter = ix * iy
            area_b = max(1.0, bw * bh)
            min_area = min(area_a, area_b)
            frac = inter / min_area
            if frac <= 0.15 or frac >= 0.85:
                continue
            # Allow header_card(crown=True) overlapping the top border of its outer container
            smaller, larger = (a["box"], b["box"]) if area_a < area_b else (b["box"], a["box"])
            sx, sy, sw, sh = smaller
            lx, ly, lw, lh = larger
            is_crown = sh <= 48.0 and abs((sy + sh / 2.0) - ly) < sh * 0.78 and sx >= lx - 8.0 and (sx + sw) <= (lx + lw + 8.0)
            if is_crown:
                continue
            overlaps.append({
                "kind": "shape_overlap",
                "overlap_fraction": round(frac, 3),
                "a_box_px": [round(ax, 1), round(ay, 1), round(aw, 1), round(ah, 1)],
                "b_box_px": [round(bx, 1), round(by, 1), round(bw, 1), round(bh, 1)],
                "a_text": a.get("text_preview", "")[:24],
                "b_text": b.get("text_preview", "")[:24],
            })

    return overlaps, underfilled


def _measure_whitespace_ratio(img: Image.Image) -> float:
    """Measure fraction of content-zone pixels (64,105)-(1216,670) that are light background."""
    norm = img.convert("RGB")
    if norm.size != (CANVAS_W, CANVAS_H):
        norm = norm.resize((CANVAS_W, CANVAS_H), Image.Resampling.BILINEAR)
    raw = norm.crop((64, 105, 1216, 670)).tobytes()
    total = (len(raw) // 3) or 1
    clean = sum(
        1
        for i in range(0, len(raw), 3)
        if min(raw[i], raw[i + 1], raw[i + 2]) >= 234
        and (max(raw[i], raw[i + 1], raw[i + 2]) - min(raw[i], raw[i + 1], raw[i + 2])) <= 24
    )
    return round(clean / total, 4)


def _header_logo_left_x(spTree, header_y_max: float) -> float | None:
    """Detect top-right logo pictures (excluding full-slide background images) to bound header titles."""
    xs: list[float] = []
    for node in list(spTree):
        if node.tag.split("}")[-1] != "pic":
            continue
        spPr = node.find("p:spPr", NS)
        box = _xfrm_box(spPr.find("a:xfrm", NS) if spPr is not None else None)
        if box and box[1] < header_y_max and box[0] > 850 and box[2] < 420 and box[3] < 110:
            xs.append(box[0])
    return min(xs) if xs else None


def _render_via_libreoffice(pptx_path: Path, expected_count: int, soffice_bin: str, pdftoppm_bin: str) -> list[Image.Image]:
    """Render `.pptx` -> PDF -> PNGs inside an auto-cleaned TemporaryDirectory via LibreOffice."""
    with tempfile.TemporaryDirectory(prefix="dremig_lo_") as tmp:
        tmp_path = Path(tmp)
        prof_dir = tmp_path / "profile"
        ufonts = prof_dir / "user" / "fonts"
        pdf_dir = tmp_path / "pdf"
        ufonts.mkdir(parents=True)
        pdf_dir.mkdir()

        extra_fonts = (
            "/System/Library/Fonts/STHeiti Medium.ttc",
            "/System/Library/Fonts/Supplemental/Songti.ttc",
            "/Library/Fonts/Arial Unicode.ttf",
        )
        for cand in (*CJK_FONT_CANDIDATES, *MONO_FONT_CANDIDATES, *extra_fonts):
            cp = Path(cand)
            if cp.is_file() and not (ufonts / cp.name).exists():
                try:
                    (ufonts / cp.name).symlink_to(cp)
                except OSError:
                    pass

        res = subprocess.run(
            [
                soffice_bin,
                "--headless",
                "--norestore",
                f"-env:UserInstallation={prof_dir.as_uri()}",
                "--convert-to",
                "pdf",
                "--outdir",
                str(pdf_dir),
                str(pptx_path.resolve()),
            ],
            capture_output=True,
            text=True,
            timeout=90,
        )
        if res.returncode != 0:
            raise RuntimeError(f"soffice failed ({res.returncode}): {res.stderr.strip() or res.stdout.strip()}")

        pdfs = sorted(pdf_dir.glob("*.pdf"))
        if not pdfs:
            raise RuntimeError("soffice succeeded without producing a PDF file")

        png_prefix = tmp_path / "slide"
        res_png = subprocess.run(
            [pdftoppm_bin, "-png", "-r", "150", str(pdfs[0]), str(png_prefix)],
            capture_output=True,
            text=True,
            timeout=60,
        )
        if res_png.returncode != 0:
            raise RuntimeError(f"pdftoppm failed ({res_png.returncode}): {res_png.stderr.strip()}")

        pages = sorted(
            tmp_path.glob("slide-*.png"),
            key=lambda p: int(p.stem.rsplit("-", 1)[1]),
        )
        if not pages or (expected_count and len(pages) != expected_count):
            raise RuntimeError(f"rendered {len(pages)} PNG page(s), expected {expected_count}")

        images: list[Image.Image] = []
        for p in pages:
            with Image.open(p) as im:
                rgb = im.convert("RGB")
                if rgb.width > 1600:
                    th = int(round(1600 * rgb.height / rgb.width))
                    rgb = rgb.resize((1600, th), Image.Resampling.LANCZOS)
                images.append(rgb.copy())
        return images


def render_pptx_previews(
    pptx_path: Path,
    out_dir: Path,
    *,
    engine: str = "auto",
    allow_underfilled: bool = False,
) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    fonts = _FontCache()
    slides_report: list[dict] = []
    thumbs: list[tuple[str, float, bool, int, Image.Image]] = []

    soffice_bin, pdftoppm_bin = _find_libreoffice_tools()
    if engine == "libreoffice" and (not soffice_bin or not pdftoppm_bin):
        raise RuntimeError("engine='libreoffice' requested but `soffice` and/or `pdftoppm` not found")

    use_lo = (engine in ("auto", "libreoffice")) and bool(soffice_bin and pdftoppm_bin)

    total_overflows = 0
    total_overlaps = 0
    total_underfilled = 0

    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        slide_w, slide_h = float(CANVAS_W), float(CANVAS_H)
        if "ppt/presentation.xml" in names:
            pres = etree.fromstring(zf.read("ppt/presentation.xml"))
            sld_sz = pres.find("p:sldSz", NS)
            if sld_sz is not None:
                slide_w = int(sld_sz.get("cx", str(int(CANVAS_W * EMU_PER_PX)))) / EMU_PER_PX
                slide_h = int(sld_sz.get("cy", str(int(CANVAS_H * EMU_PER_PX)))) / EMU_PER_PX
        else:
            pres = None

        if pres is not None and "ppt/_rels/presentation.xml.rels" in names:
            pres_rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
            rid_to_target = {}
            for rel in pres_rels.findall("rel:Relationship", NS):
                if rel.get("TargetMode") == "External":
                    continue
                raw_tgt = rel.get("Target", "")
                resolved = raw_tgt.lstrip("/") if raw_tgt.startswith("/") else posixpath.normpath(f"ppt/{raw_tgt}").lstrip("/")
                rid_to_target[rel.get("Id", "")] = resolved
            slide_parts = [
                rid_to_target[sld.get(f"{{{NS['r']}}}id", "")]
                for sld in pres.findall("p:sldIdLst/p:sldId", NS)
                if rid_to_target.get(sld.get(f"{{{NS['r']}}}id", "")) in names
            ]
        else:
            slide_parts = sorted(
                (n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")),
                key=lambda s: int(s.rsplit("slide", 1)[1].split(".", 1)[0]),
            )

        lo_images: list[Image.Image] | None = None
        actual_engine = "pillow"
        if use_lo:
            try:
                lo_images = _render_via_libreoffice(pptx_path, len(slide_parts), soffice_bin, pdftoppm_bin)  # type: ignore[arg-type]
                actual_engine = "libreoffice"
            except Exception:
                if engine == "libreoffice":
                    raise
                lo_images = None

        header_y_max = slide_h * 0.146
        footer_y_min = slide_h * 0.936

        for idx, sp in enumerate(slide_parts, 1):
            rels_name = f"ppt/slides/_rels/{Path(sp).name}.rels"
            rels_map: dict[str, str] = {}
            if rels_name in names:
                rroot = etree.fromstring(zf.read(rels_name))
                for rel in rroot.findall("rel:Relationship", NS):
                    if rel.get("TargetMode") == "External":
                        continue
                    target = posixpath.normpath(f"ppt/slides/{rel.get('Target', '')}").lstrip("/")
                    rels_map[rel.get("Id", "")] = target

            sroot = etree.fromstring(zf.read(sp))
            bg_col = _extract_fill(sroot.find("p:cSld/p:bg/p:bgPr", NS), default_none=True) or (255, 255, 255)
            spTree = sroot.find("p:cSld/p:spTree", NS)

            texts = [t.text.strip() for t in sroot.findall(".//a:t", NS) if t.text and t.text.strip()]
            title = texts[0] if texts else f"Slide {idx}"
            is_struct = idx == 1 or idx == len(slide_parts) or ("01" in texts[:3] and "02" in texts[:6])

            canvas_img = Image.new("RGB", (int(round(slide_w)), int(round(slide_h))), bg_col)
            draw = ImageDraw.Draw(canvas_img)
            slide_overflows: list[dict] = []
            audit_boxes: list[dict] = []
            if spTree is not None:
                logo_x = _header_logo_left_x(spTree, header_y_max)
                _render_and_audit_tree(
                    canvas_img,
                    draw,
                    spTree,
                    rels_map,
                    zf,
                    fonts,
                    slide_w=slide_w,
                    header_y_max=header_y_max,
                    footer_y_min=footer_y_min,
                    overflows=slide_overflows,
                    header_pic_min_x=logo_x,
                    audit_boxes=None if is_struct else audit_boxes,
                    paint=(lo_images is None),
                )

            slide_overlaps, slide_underfilled = ([], []) if is_struct else _check_overlaps_and_underfilled(audit_boxes)
            final_img = lo_images[idx - 1] if lo_images is not None else canvas_img
            out_png = out_dir / f"slide_{idx:02d}.png"
            final_img.save(out_png)

            ws = _measure_whitespace_ratio(final_img)
            total_overflows += len(slide_overflows)
            total_overlaps += len(slide_overlaps)
            total_underfilled += len(slide_underfilled)
            n_issues = len(slide_overflows) + len(slide_overlaps) + (0 if allow_underfilled else len(slide_underfilled))

            slides_report.append({
                "slide": idx,
                "title": title[:32],
                "png": str(out_png),
                "structural": is_struct,
                "whitespace_ratio": ws,
                "overflows": slide_overflows,
                "overlaps": slide_overlaps,
                "underfilled": slide_underfilled,
            })
            thumbs.append((f"P{idx:02d} {title[:18]}", ws, is_struct, n_issues, final_img))

    if thumbs:
        tw, th = 640, 360
        cols = 2
        rows = math.ceil(len(thumbs) / cols)
        pad = 24
        cap_h = 34
        sheet_w = cols * tw + (cols + 1) * pad
        sheet_h = rows * (th + cap_h) + (rows + 1) * pad
        sheet = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
        sdraw = ImageDraw.Draw(sheet)
        cap_font = fonts.get(16, bold=True)
        for i, (label, ws, is_struct, n_iss, simg) in enumerate(thumbs):
            r, c = divmod(i, cols)
            x0 = pad + c * (tw + pad)
            y0 = pad + r * (th + cap_h + pad)
            tag = "structural" if is_struct else f"ws {ws * 100:.0f}%"
            iss_tag = f" | ISSUES x{n_iss}" if n_iss else ""
            sdraw.text((x0, y0), f"{label}  ({tag}{iss_tag})", fill=(185, 28, 28) if n_iss else (30, 41, 59), font=cap_font)
            thumb = simg.resize((tw, th), Image.Resampling.LANCZOS)
            sheet.paste(thumb, (x0, y0 + 26))
            sdraw.rectangle((x0, y0 + 26, x0 + tw - 1, y0 + 26 + th - 1), outline=(220, 38, 38) if n_iss else (203, 213, 225), width=2)
        sheet_path = out_dir / "contact_sheet.png"
        sheet.save(sheet_path)
    else:
        sheet_path = out_dir / "contact_sheet.png"

    ok = total_overflows == 0 and total_overlaps == 0 and (allow_underfilled or total_underfilled == 0)
    report = {
        "ok": ok,
        "engine": actual_engine if thumbs else "none",
        "pptx": str(pptx_path),
        "contact_sheet": str(sheet_path),
        "overflow_count": total_overflows,
        "overlap_count": total_overlaps,
        "underfilled_count": total_underfilled,
        "slides": slides_report,
    }
    (out_dir / "visual_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Render .pptx slides (LibreOffice PDF+PNG or Pillow fallback) and run 2D geometry checks.")
    parser.add_argument("pptx", type=Path, help="Input .pptx file")
    parser.add_argument("-o", "--output-dir", type=Path, required=True, help="Output directory")
    parser.add_argument("--engine", choices=("auto", "libreoffice", "pillow"), default="auto", help="Rendering backend")
    parser.add_argument("--allow-underfilled", action="store_true", help="Do not fail exit status on tall sparse boxes")
    args = parser.parse_args(argv)
    rep = render_pptx_previews(args.pptx, args.output_dir, engine=args.engine, allow_underfilled=args.allow_underfilled)
    print(json.dumps(rep, ensure_ascii=False, indent=2))
    return 0 if rep["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
