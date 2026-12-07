#!/usr/bin/env python3
"""OOXML-to-PNG slide renderer, 2D geometric text-overflow detector, and contact-sheet builder."""
from __future__ import annotations

import argparse
import io
import json
import math
import posixpath
import sys
import zipfile
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw, ImageFont

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

EMU_PER_PX = 9525.0
CANVAS_W = 1280
CANVAS_H = 720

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


def _find_font_file(candidates: tuple[str, ...]) -> str | None:
    for path in candidates:
        if Path(path).is_file():
            return path
    return None


class _FontCache:
    def __init__(self) -> None:
        self.cjk_path = _find_font_file(CJK_FONT_CANDIDATES)
        self.mono_path = _find_font_file(MONO_FONT_CANDIDATES) or self.cjk_path
        self._cache: dict[tuple[bool, int], ImageFont.FreeTypeFont | ImageFont.ImageFont] = {}

    def get(self, size_px: int, *, mono: bool = False):
        key = (mono, max(8, size_px))
        if key in self._cache:
            return self._cache[key]
        path = self.mono_path if mono else self.cjk_path
        if path:
            try:
                font = ImageFont.truetype(path, key[1])
                self._cache[key] = font
                return font
            except Exception:
                pass
        font = ImageFont.load_default()
        self._cache[key] = font
        return font


def _hex_to_rgb(val: str | None, default: tuple[int, int, int] = (30, 41, 59)) -> tuple[int, int, int]:
    if not val or len(val) < 6:
        return default
    try:
        return int(val[0:2], 16), int(val[2:4], 16), int(val[4:6], 16)
    except ValueError:
        return default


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
            return {"bg1": (255, 255, 255), "lt1": (255, 255, 255), "tx1": (30, 41, 59), "accent1": (50, 123, 250)}.get(sch.get("val"), (242, 244, 248))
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
    dashed = ln.find("a:prstDash", NS) is not None
    return color, w_px, dashed


def _wrap_text(draw: ImageDraw.ImageDraw, text: str, font, max_w: float) -> list[str]:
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


def _draw_txBody(
    draw: ImageDraw.ImageDraw,
    txBody,
    box: tuple[float, float, float, float],
    fonts: _FontCache,
    default_color=(30, 41, 59),
    *,
    overflows: list[dict] | None = None,
    header_pic_min_x: float | None = None,
) -> None:
    if txBody is None:
        return
    x, y, w, h = box
    bodyPr = txBody.find("a:bodyPr", NS)
    anchor = bodyPr.get("anchor", "t") if bodyPr is not None else "t"
    wrap_attr = bodyPr.get("wrap", "square") if bodyPr is not None else "square"
    ml = int(bodyPr.get("lIns", "38100")) / EMU_PER_PX if bodyPr is not None else 4.0
    mr = int(bodyPr.get("rIns", "38100")) / EMU_PER_PX if bodyPr is not None else 4.0
    mt = int(bodyPr.get("tIns", "19050")) / EMU_PER_PX if bodyPr is not None else 2.0
    mb = int(bodyPr.get("bIns", "19050")) / EMU_PER_PX if bodyPr is not None else 2.0
    avail_w = max(8.0, w - ml - mr)

    rendered_paras: list[tuple[str, list[str], object, tuple[int, int, int], float, float]] = []
    total_h = 0.0
    first_text = ""
    for p in txBody.findall("a:p", NS):
        pPr = p.find("a:pPr", NS)
        algn = pPr.get("algn", "l") if pPr is not None else "l"
        spc_bef = 0.0
        if pPr is not None:
            sb = pPr.find("a:spcBef/a:spcPts", NS)
            if sb is not None:
                spc_bef = (int(sb.get("val", "0")) / 100.0) * (96.0 / 72.0)

        runs = p.findall("a:r", NS)
        txt = "".join((r.find("a:t", NS).text or "") for r in runs if r.find("a:t", NS) is not None)
        if not txt:
            continue
        if not first_text:
            first_text = txt
        r0 = runs[0]
        rPr = r0.find("a:rPr", NS)
        sz_pt = int(rPr.get("sz", "1400")) / 100.0 if rPr is not None and rPr.get("sz") else 14.0
        size_px = int(round(sz_pt * (96.0 / 72.0)))
        lat = rPr.find("a:latin", NS) if rPr is not None else None
        face = (lat.get("typeface") or "") if lat is not None else ""
        mono = any(m in face.lower() for m in ("consolas", "menlo", "mono"))
        color = _extract_fill(rPr, default_none=True) or default_color
        font = fonts.get(size_px, mono=mono)
        wrapped = txt.split("\n") if wrap_attr == "none" else _wrap_text(draw, txt, font, avail_w)
        line_h = max(12.0, size_px * 1.24)
        p_h = spc_bef + len(wrapped) * line_h
        total_h += p_h
        rendered_paras.append((algn, wrapped, font, color, spc_bef, line_h))

    if rendered_paras and overflows is not None and wrap_attr != "none":
        avail_h = max(0.0, h - mt - mb)
        if total_h > avail_h + 2.0:
            overflows.append({
                "kind": "vertical_box_overflow",
                "box_px": [round(x, 1), round(y, 1), round(w, 1), round(h, 1)],
                "rendered_h_px": round(total_h, 1),
                "avail_h_px": round(avail_h, 1),
                "text": first_text[:36],
            })

    if anchor == "ctr":
        cur_y = y + mt + max(0.0, (h - mt - mb - total_h) / 2.0)
    elif anchor == "b":
        cur_y = y + h - mb - total_h
    else:
        cur_y = y + mt

    right_limit = header_pic_min_x - 8.0 if (header_pic_min_x is not None and y < 105) else CANVAS_W - 12.0
    reported_horiz = False
    for algn, wrapped, font, color, spc_bef, line_h in rendered_paras:
        cur_y += spc_bef
        for wl in wrapped:
            if cur_y > y + h - 2:
                break
            tw = draw.textlength(wl, font=font)
            if algn == "ctr":
                tx = x + ml + max(0.0, (avail_w - tw) / 2.0)
            elif algn == "r":
                tx = x + w - mr - tw
            else:
                tx = x + ml
            if wrap_attr == "none" and overflows is not None and not reported_horiz and tx + tw > right_limit:
                overflows.append({
                    "kind": "horizontal_nowrap_overflow",
                    "right_edge_px": round(tx + tw, 1),
                    "limit_px": round(right_limit, 1),
                    "text": wl[:36],
                })
                reported_horiz = True
            draw.text((tx, cur_y), wl, fill=color, font=font)
            cur_y += line_h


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


def _render_tree(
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
    overflows: list[dict] | None = None,
    header_pic_min_x: float | None = None,
) -> None:
    for node in list(container):
        tag = node.tag.split("}")[-1]
        if tag == "pic":
            spPr = node.find("p:spPr", NS)
            box = _xfrm_box(spPr.find("a:xfrm", NS) if spPr is not None else None)
            blip = node.find(".//a:blip", NS)
            if box and blip is not None:
                rid = blip.get(f"{{{NS['r']}}}embed")
                target = rels_map.get(rid or "")
                if target and target in zf.namelist():
                    x, y, w, h = ox + box[0] * sx, oy + box[1] * sy, max(1, int(round(box[2] * sx))), max(1, int(round(box[3] * sy)))
                    try:
                        pic = Image.open(io.BytesIO(zf.read(target))).convert("RGBA").resize((w, h), Image.Resampling.LANCZOS)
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

            if fill is not None or line_col is not None:
                if geom == "ellipse":
                    draw.ellipse((x, y, x + w, y + h), fill=fill, outline=None if dashed else line_col, width=int(round(line_w)))
                elif geom == "roundRect":
                    rad = max(4.0, min(w, h) * 0.14)
                    draw.rounded_rectangle((x, y, x + w, y + h), radius=rad, fill=fill, outline=None if dashed else line_col, width=int(round(line_w)))
                else:
                    draw.rectangle((x, y, x + w, y + h), fill=fill, outline=None if dashed else line_col, width=int(round(line_w)))
                if dashed and line_col is not None:
                    _draw_dashed_rect(draw, x, y, x + w, y + h, line_col, max(1, int(round(line_w))))

            _draw_txBody(
                draw,
                node.find("p:txBody", NS),
                (x, y, w, h),
                fonts,
                overflows=overflows,
                header_pic_min_x=header_pic_min_x,
            )
        elif tag == "cxnSp":
            spPr = node.find("p:spPr", NS)
            box = _xfrm_box(spPr.find("a:xfrm", NS) if spPr is not None else None)
            if not box:
                continue
            x1, y1 = ox + box[0] * sx, oy + box[1] * sy
            x2, y2 = x1 + box[2] * sx, y1 + box[3] * sy
            col, lw, _ = _extract_line(spPr)
            col = col or (50, 123, 250)
            draw.line((x1, y1, x2, y2), fill=col, width=max(2, int(round(lw))))
            ang = math.atan2(y2 - y1, x2 - x1)
            head = 9.0
            draw.polygon([
                (x2, y2),
                (x2 - head * math.cos(ang - 0.45), y2 - head * math.sin(ang - 0.45)),
                (x2 - head * math.cos(ang + 0.45), y2 - head * math.sin(ang + 0.45)),
            ], fill=col)
        elif tag == "graphicFrame":
            box = _xfrm_box(node.find("p:xfrm", NS))
            tbl = node.find(".//a:tbl", NS)
            if not box or tbl is None:
                continue
            tx0, ty0 = ox + box[0] * sx, oy + box[1] * sy
            col_ws = [int(c.get("w", "0")) / EMU_PER_PX * sx for c in tbl.findall("a:tblGrid/a:gridCol", NS)]
            cur_y = ty0
            for tr in tbl.findall("a:tr", NS):
                rh = int(tr.get("h", "0")) / EMU_PER_PX * sy
                cur_x = tx0
                for ci, tc in enumerate(tr.findall("a:tc", NS)):
                    cw = col_ws[ci] if ci < len(col_ws) else 100.0
                    tcPr = tc.find("a:tcPr", NS)
                    c_fill = _extract_fill(tcPr, default_none=False)
                    draw.rectangle((cur_x, cur_y, cur_x + cw, cur_y + rh), fill=c_fill)
                    lnB = tcPr.find("a:lnB", NS) if tcPr is not None else None
                    if lnB is not None and lnB.find("a:noFill", NS) is None:
                        bcol = _extract_fill(lnB, default_none=True) or (226, 232, 240)
                        draw.line((cur_x, cur_y + rh - 1, cur_x + cw, cur_y + rh - 1), fill=bcol, width=1)
                    _draw_txBody(
                        draw,
                        tc.find("a:txBody", NS),
                        (cur_x, cur_y, cw, rh),
                        fonts,
                        overflows=overflows,
                    )
                    cur_x += cw
                cur_y += rh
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
                    _render_tree(img, draw, node, rels_map, zf, fonts, nox, noy, nsx, nsy, overflows=overflows, header_pic_min_x=header_pic_min_x)
                else:
                    _render_tree(img, draw, node, rels_map, zf, fonts, ox, oy, sx, sy, overflows=overflows, header_pic_min_x=header_pic_min_x)
            else:
                _render_tree(img, draw, node, rels_map, zf, fonts, ox, oy, sx, sy, overflows=overflows, header_pic_min_x=header_pic_min_x)


def _measure_whitespace_ratio(img: Image.Image) -> float:
    """Measure fraction of content-zone pixels (64,105)-(1216,670) that are light clean background."""
    raw = img.crop((64, 105, 1216, 670)).convert("RGB").tobytes()
    total = (len(raw) // 3) or 1
    clean = sum(
        1
        for i in range(0, len(raw), 3)
        if min(raw[i], raw[i + 1], raw[i + 2]) >= 234
        and (max(raw[i], raw[i + 1], raw[i + 2]) - min(raw[i], raw[i + 1], raw[i + 2])) <= 24
    )
    return round(clean / total, 4)


def _header_logo_left_x(spTree) -> float | None:
    """Detect top-right logo pictures (excluding full-slide background images) to bound header titles."""
    xs: list[float] = []
    for node in list(spTree):
        if node.tag.split("}")[-1] != "pic":
            continue
        spPr = node.find("p:spPr", NS)
        box = _xfrm_box(spPr.find("a:xfrm", NS) if spPr is not None else None)
        if box and box[1] < 105 and box[0] > 850 and box[2] < 400 and box[3] < 105:
            xs.append(box[0])
    return min(xs) if xs else None


def render_pptx_previews(pptx_path: Path, out_dir: Path) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    fonts = _FontCache()
    slides_report: list[dict] = []
    thumbs: list[tuple[str, float, bool, int, Image.Image]] = []
    total_overflows = 0

    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        if "ppt/presentation.xml" in names and "ppt/_rels/presentation.xml.rels" in names:
            pres = etree.fromstring(zf.read("ppt/presentation.xml"))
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
            img = Image.new("RGB", (CANVAS_W, CANVAS_H), bg_col)
            draw = ImageDraw.Draw(img)
            spTree = sroot.find("p:cSld/p:spTree", NS)
            slide_overflows: list[dict] = []
            if spTree is not None:
                logo_x = _header_logo_left_x(spTree)
                _render_tree(
                    img,
                    draw,
                    spTree,
                    rels_map,
                    zf,
                    fonts,
                    overflows=slide_overflows,
                    header_pic_min_x=logo_x,
                )

            out_png = out_dir / f"slide_{idx:02d}.png"
            img.save(out_png)
            ws = _measure_whitespace_ratio(img)
            texts = [t.text.strip() for t in sroot.findall(".//a:t", NS) if t.text and t.text.strip()]
            title = texts[0] if texts else f"Slide {idx}"
            is_struct = idx == 1 or idx == len(slide_parts) or ("01" in texts[:3] and "02" in texts[:6])
            total_overflows += len(slide_overflows)
            slides_report.append({
                "slide": idx,
                "title": title[:30],
                "png": str(out_png),
                "structural": is_struct,
                "whitespace_ratio": ws,
                "overflows": slide_overflows,
            })
            thumbs.append((f"P{idx:02d} {title[:18]}", ws, is_struct, len(slide_overflows), img))

    if thumbs:
        tw, th = 600, 338
        cols = 2
        rows = math.ceil(len(thumbs) / cols)
        pad = 24
        cap_h = 34
        sheet_w = cols * tw + (cols + 1) * pad
        sheet_h = rows * (th + cap_h) + (rows + 1) * pad
        sheet = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
        sdraw = ImageDraw.Draw(sheet)
        cap_font = fonts.get(16)
        for i, (label, ws, is_struct, n_ov, simg) in enumerate(thumbs):
            r, c = divmod(i, cols)
            x0 = pad + c * (tw + pad)
            y0 = pad + r * (th + cap_h + pad)
            tag = "structural slide" if is_struct else f"whitespace {ws * 100:.0f}%"
            ov_tag = f" | OVERFLOW x{n_ov}" if n_ov else ""
            sdraw.text((x0, y0), f"{label}  ({tag}{ov_tag})", fill=(185, 28, 28) if n_ov else (30, 41, 59), font=cap_font)
            thumb = simg.resize((tw, th), Image.Resampling.LANCZOS)
            sheet.paste(thumb, (x0, y0 + 26))
            sdraw.rectangle((x0, y0 + 26, x0 + tw - 1, y0 + 26 + th - 1), outline=(220, 38, 38) if n_ov else (203, 213, 225), width=2)
        sheet_path = out_dir / "contact_sheet.png"
        sheet.save(sheet_path)
    else:
        sheet_path = out_dir / "contact_sheet.png"

    report = {
        "ok": total_overflows == 0,
        "pptx": str(pptx_path),
        "contact_sheet": str(sheet_path),
        "overflow_count": total_overflows,
        "slides": slides_report,
    }
    (out_dir / "visual_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Render OOXML .pptx slides to PNGs + contact_sheet.png and check 2D box overflow.")
    parser.add_argument("pptx", type=Path, help="Input .pptx file")
    parser.add_argument("-o", "--output-dir", type=Path, required=True, help="Output directory")
    args = parser.parse_args(argv)
    rep = render_pptx_previews(args.pptx, args.output_dir)
    print(json.dumps(rep, ensure_ascii=False, indent=2))
    return 0 if rep["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
