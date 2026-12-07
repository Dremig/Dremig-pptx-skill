#!/usr/bin/env python3
"""High-DPI declarative figure renderer (`code_diff`, `bar_compare`, `image`) for dremig-pptx."""
from __future__ import annotations

import io
from pathlib import Path

from PIL import Image, ImageDraw, ImageOps

from ooxml_helpers import FontCache, ThemePalette, hex_to_rgb, px

SCALE = 2

DIFF_ROW_STYLES: dict[str, dict[str, object]] = {
    "-": {
        "row_rgb": (254, 242, 242),
        "gutter_rgb": (254, 226, 226),
        "accent_rgb": (220, 38, 38),
        "code_rgb": (153, 27, 27),
        "op_char": "-",
        "bold": False,
    },
    "+": {
        "row_rgb": (240, 253, 244),
        "gutter_rgb": (220, 252, 231),
        "accent_rgb": (22, 163, 74),
        "code_rgb": (22, 101, 52),
        "op_char": "+",
        "bold": False,
    },
    "!": {
        "row_rgb": (255, 251, 235),
        "gutter_rgb": (254, 243, 199),
        "accent_rgb": (217, 119, 6),
        "code_rgb": (146, 64, 14),
        "op_char": ">",
        "bold": True,
    },
    " ": {
        "row_rgb": None,
        "gutter_rgb": None,
        "accent_rgb": None,
        "code_rgb": (51, 65, 85),
        "op_char": "",
        "bold": False,
    },
}


def _fit_font(
    draw: ImageDraw.ImageDraw,
    fonts: FontCache,
    text: str,
    max_w: float,
    start_px: float,
    min_px: float,
    *,
    mono: bool = False,
    bold: bool = False,
):
    sz = int(round(start_px))
    floor = int(round(min_px))
    while sz > floor:
        f = fonts.get(sz, mono=mono, bold=bold)
        if draw.textlength(text, font=f) <= max_w:
            return f, sz
        sz -= 2
    return fonts.get(floor, mono=mono, bold=bold), floor


def _baseline_offset(draw: ImageDraw.ImageDraw, font, box_h: float, ref: str = "Ag中") -> float:
    bbox = draw.textbbox((0, 0), ref, font=font)
    text_h = bbox[3] - bbox[1]
    return (box_h - text_h) / 2.0 - bbox[1]


def _apply_rounded_border(img: Image.Image, radius: int, border_rgb: tuple[int, int, int]) -> Image.Image:
    w, h = img.size
    mask = Image.new("L", (w, h), 0)
    mdraw = ImageDraw.Draw(mask)
    mdraw.rounded_rectangle((0, 0, w - 1, h - 1), radius=radius, fill=255)
    out = Image.new("RGBA", (w, h), (255, 255, 255, 0))
    out.paste(img.convert("RGBA"), (0, 0), mask)
    odraw = ImageDraw.Draw(out)
    odraw.rounded_rectangle((0, 0, w - 1, h - 1), radius=radius, outline=(*border_rgb, 255), width=SCALE)
    return out


def _render_code_diff(
    fig: dict,
    width_px: float,
    height_px: float,
    theme: ThemePalette,
    fonts: FontCache,
) -> Image.Image:
    w = max(120, int(round(width_px * SCALE)))
    h = max(80, int(round(height_px * SCALE)))
    img = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    hdr_h = 34 * SCALE
    draw.rectangle((0, 0, w, hdr_h), fill=(241, 245, 249))
    draw.line((0, hdr_h, w, hdr_h), fill=(226, 232, 240), width=SCALE)

    # Top file bar: filename left, optional badge right
    tag = str(fig.get("tag") or "").strip()
    pad_x = 12 * SCALE
    tag_w = 0
    if tag:
        tag_font = fonts.get(10.5 * (96.0 / 72.0) * SCALE, bold=True)
        tw = draw.textlength(tag, font=tag_font)
        tag_w = int(round(tw + 20 * SCALE))
        tag_h = 22 * SCALE
        tx = w - pad_x - tag_w
        ty = (hdr_h - tag_h) // 2
        t_fill, t_bdr, t_acc = theme.tone(fig.get("tag_tone") or "amber")
        draw.rounded_rectangle(
            (tx, ty, tx + tag_w, ty + tag_h),
            radius=tag_h // 2,
            fill=hex_to_rgb(t_fill),
            outline=hex_to_rgb(t_acc),
            width=SCALE,
        )
        t_off = _baseline_offset(draw, tag_font, tag_h, tag)
        draw.text((tx + 10 * SCALE, ty + t_off), tag, fill=hex_to_rgb(t_acc), font=tag_font)

    file_label = str(fig.get("file") or "")
    file_max_w = w - pad_x * 2 - (tag_w + 10 * SCALE if tag_w else 0)
    f_font, _ = _fit_font(draw, fonts, file_label, max(40.0, file_max_w), 11.5 * (96.0 / 72.0) * SCALE, 8.5 * SCALE, mono=True, bold=True)
    draw.text((pad_x, _baseline_offset(draw, f_font, hdr_h, file_label)), file_label, fill=(15, 23, 42), font=f_font)

    # Flatten hunk items cleanly
    items: list[tuple[str, object]] = []
    max_no_len = 2
    code_texts: list[str] = []
    for hunk in fig.get("hunks") or ():
        if hunk.get("gap"):
            items.append(("gap", str(hunk["gap"])))
        if hunk.get("header"):
            items.append(("header", str(hunk["header"])))
        for ln in hunk.get("lines") or ():
            no_str = str(ln["no"]) if ln.get("no") is not None else ""
            max_no_len = max(max_no_len, len(no_str))
            code_texts.append(str(ln.get("code") or ""))
            items.append(("line", ln))

    n_gap = sum(1 for k, _ in items if k == "gap")
    n_hdr = sum(1 for k, _ in items if k == "header")
    n_line = max(1, sum(1 for k, _ in items if k == "line"))

    y_cur = float(hdr_h + 4 * SCALE)
    body_h = max(32.0, h - y_cur - 6 * SCALE)
    gap_h = 24.0 * SCALE
    subhdr_h = 20.0 * SCALE
    min_line_h = 17.0 * SCALE
    needed_min = n_gap * gap_h + n_hdr * subhdr_h + n_line * min_line_h
    if needed_min > body_h:
        scale_h = body_h / needed_min
        gap_h *= scale_h
        subhdr_h *= scale_h
        line_h = min_line_h * scale_h
    else:
        line_h = min(30.0 * SCALE, (body_h - n_gap * gap_h - n_hdr * subhdr_h) / n_line)

    # Fit monospace font to the widest code line and vertical row height
    start_code_px = min(line_h * 0.60, 12.0 * (96.0 / 72.0) * SCALE)
    tmp_font = fonts.get(start_code_px, mono=True)
    gutter_w = int(round(draw.textlength("8" * max(3, max_no_len), font=tmp_font) + 16 * SCALE))
    op_w = 16 * SCALE
    code_x = gutter_w + op_w + 4 * SCALE
    code_avail_w = max(60.0, w - code_x - 10 * SCALE)

    longest_line = max(code_texts, key=lambda s: draw.textlength(s, font=tmp_font), default="")
    code_font_reg, chosen_sz = _fit_font(
        draw, fonts, longest_line, code_avail_w, start_code_px, 7.5 * SCALE, mono=True, bold=False
    )
    code_font_bold = fonts.get(chosen_sz, mono=True, bold=True)
    no_font = fonts.get(max(8, int(round(chosen_sz * 0.90))), mono=True)
    sub_start_px = max(8.0, min(subhdr_h * 0.62, 10.5 * (96.0 / 72.0) * SCALE))
    gap_start_px = max(8, int(round(min(gap_h * 0.56, 10.5 * (96.0 / 72.0) * SCALE))))

    # Gutter column base fill
    draw.rectangle((0, hdr_h + 1, gutter_w, h), fill=(248, 250, 252))
    draw.line((gutter_w, hdr_h + 1, gutter_w, h), fill=(226, 232, 240), width=SCALE)

    code_y_off = _baseline_offset(draw, code_font_reg, line_h, "Ag")
    no_y_off = _baseline_offset(draw, no_font, line_h, "89")

    for kind, payload in items:
        if kind == "gap":
            y0, y1 = int(round(y_cur)), int(round(y_cur + gap_h))
            draw.rectangle((0, y0, w, y1), fill=(239, 246, 255))
            draw.line((0, y0, w, y0), fill=(191, 219, 254), width=SCALE)
            draw.line((0, y1, w, y1), fill=(191, 219, 254), width=SCALE)
            label = f"... {payload} ..."
            g_font, _ = _fit_font(draw, fonts, label, w - 24 * SCALE, gap_start_px, 8.0 * SCALE, bold=True)
            lw = draw.textlength(label, font=g_font)
            draw.text(((w - lw) / 2.0, y0 + _baseline_offset(draw, g_font, gap_h, label)), label, fill=(29, 78, 216), font=g_font)
            y_cur += gap_h
        elif kind == "header":
            y0, y1 = int(round(y_cur)), int(round(y_cur + subhdr_h))
            draw.rectangle((gutter_w + 1, y0, w, y1), fill=(248, 250, 252))
            draw.line((0, y1, w, y1), fill=(241, 245, 249), width=SCALE)
            hdr_txt = str(payload)
            s_font, _ = _fit_font(draw, fonts, hdr_txt, max(40.0, w - code_x - 12 * SCALE), sub_start_px, 8.0 * SCALE, bold=True)
            draw.text((code_x, y0 + _baseline_offset(draw, s_font, subhdr_h, hdr_txt)), hdr_txt, fill=(71, 85, 105), font=s_font)
            y_cur += subhdr_h
        else:
            ln = payload  # type: ignore[assignment]
            op = str(ln.get("op") or " ")
            style = DIFF_ROW_STYLES.get(op, DIFF_ROW_STYLES[" "])
            y0, y1 = int(round(y_cur)), int(round(y_cur + line_h))
            if style["gutter_rgb"] is not None:
                draw.rectangle((0, y0, gutter_w - 1, y1), fill=style["gutter_rgb"])  # type: ignore[arg-type]
            if style["row_rgb"] is not None:
                draw.rectangle((gutter_w + 1, y0, w, y1), fill=style["row_rgb"])  # type: ignore[arg-type]
            if style["accent_rgb"] is not None:
                draw.rectangle((gutter_w + 1, y0, gutter_w + 4 * SCALE, y1), fill=style["accent_rgb"])  # type: ignore[arg-type]

            no_str = str(ln["no"]) if ln.get("no") is not None else ""
            if no_str:
                nw = draw.textlength(no_str, font=no_font)
                draw.text((gutter_w - 8 * SCALE - nw, y0 + no_y_off), no_str, fill=(100, 116, 139) if op != " " else (148, 163, 184), font=no_font)
            if style["op_char"]:
                op_c = str(style["op_char"])
                draw.text((gutter_w + 8 * SCALE, y0 + code_y_off), op_c, fill=style["accent_rgb"], font=code_font_bold)  # type: ignore[arg-type]

            use_font = code_font_bold if style["bold"] else code_font_reg
            draw.text((code_x, y0 + code_y_off), str(ln.get("code") or ""), fill=style["code_rgb"], font=use_font)  # type: ignore[arg-type]
            y_cur += line_h

    return _apply_rounded_border(img, radius=8 * SCALE, border_rgb=(203, 213, 225))


def _render_bar_compare(
    fig: dict,
    width_px: float,
    height_px: float,
    theme: ThemePalette,
    fonts: FontCache,
) -> Image.Image:
    w = max(120, int(round(width_px * SCALE)))
    h = max(80, int(round(height_px * SCALE)))
    img = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    pad_x = 14 * SCALE
    y_cur = 10 * SCALE
    title = str(fig.get("title") or "").strip()
    if title:
        t_font, _ = _fit_font(draw, fonts, title, w - 2 * pad_x, 12.0 * (96.0 / 72.0) * SCALE, 9.0 * SCALE, bold=True)
        t_h = 26 * SCALE
        draw.text((pad_x, y_cur + _baseline_offset(draw, t_font, t_h)), title, fill=hex_to_rgb(theme.navy), font=t_font)
        y_cur += t_h + 4 * SCALE
        draw.line((pad_x, y_cur, w - pad_x, y_cur), fill=(226, 232, 240), width=SCALE)
        y_cur += 8 * SCALE

    items = list(fig.get("items") or ())
    vals = [max(0.0, float(it["value"])) for it in items]
    if fig.get("max_value") is not None:
        max_val = max(1e-6, float(fig["max_value"]))
    elif vals and max(vals) <= 100.0 and any("%" in str(it.get("display", "")) for it in items):
        max_val = 100.0
    else:
        max_val = max([1.0, *vals])

    slot_h = (h - y_cur - 14 * SCALE) / max(1, len(items))
    track_w = w - 2 * pad_x
    bar_h = max(8 * SCALE, min(13 * SCALE, int(round(slot_h * 0.24))))
    lbl_target = min(17.5 * SCALE, max(12.0 * SCALE, slot_h * 0.34))

    for idx, it in enumerate(items):
        sy = y_cur + idx * slot_h
        display = str(it.get("display") or "")
        label = str(it.get("label") or "")
        _, _, acc = theme.tone(it.get("tone"))
        acc_rgb = hex_to_rgb(acc)

        val_font = fonts.get(lbl_target, bold=True)
        vw = draw.textlength(display, font=val_font)
        lbl_max_w = max(40.0, track_w - vw - 10 * SCALE)
        lbl_font, _ = _fit_font(draw, fonts, label, lbl_max_w, lbl_target, 8.5 * SCALE, bold=False)

        row_h = max(18 * SCALE, slot_h * 0.44)
        draw.text((pad_x, sy + _baseline_offset(draw, lbl_font, row_h, label)), label, fill=(30, 41, 59), font=lbl_font)
        draw.text((w - pad_x - vw, sy + _baseline_offset(draw, val_font, row_h, display)), display, fill=acc_rgb, font=val_font)

        by = sy + row_h + 2 * SCALE
        draw.rounded_rectangle((pad_x, by, pad_x + track_w, by + bar_h), radius=bar_h // 2, fill=(241, 245, 249))
        frac = min(1.0, max(0.0, float(it["value"]) / max_val))
        if frac > 0:
            fw = max(bar_h, int(round(track_w * frac)))
            draw.rounded_rectangle((pad_x, by, pad_x + fw, by + bar_h), radius=bar_h // 2, fill=acc_rgb)

    return _apply_rounded_border(img, radius=8 * SCALE, border_rgb=hex_to_rgb(theme.border))


def _render_image_figure(
    fig: dict,
    width_px: float,
    height_px: float,
    theme: ThemePalette,
    fonts: FontCache,
    base_dir: Path | None,
) -> Image.Image:
    w = max(120, int(round(width_px * SCALE)))
    h = max(80, int(round(height_px * SCALE)))
    img = Image.new("RGB", (w, h), (255, 255, 255))
    raw_path = Path(str(fig["path"]))
    src_path = raw_path if raw_path.is_absolute() or base_dir is None else (base_dir / raw_path)

    cap = str(fig.get("caption") or "").strip()
    cap_h = 24 * SCALE if cap else 0
    pad = 8 * SCALE
    avail_w = max(16, w - 2 * pad)
    avail_h = max(16, h - 2 * pad - cap_h)

    with Image.open(src_path) as src:
        fitted = ImageOps.contain(src.convert("RGBA"), (avail_w, avail_h), Image.Resampling.LANCZOS)
        ox = (w - fitted.width) // 2
        oy = pad + (avail_h - fitted.height) // 2
        img.paste(fitted, (ox, oy), fitted)

    draw = ImageDraw.Draw(img)
    for box in fig.get("highlight_boxes") or ():
        if len(box) != 4:
            continue
        x0f, y0f, x1f, y1f = (max(0.0, min(1.0, float(v))) for v in box)
        bx0 = ox + x0f * fitted.width
        by0 = oy + y0f * fitted.height
        bx1 = ox + x1f * fitted.width
        by1 = oy + y1f * fitted.height
        draw.rectangle((bx0, by0, bx1, by1), outline=hex_to_rgb(theme.crimson), width=2 * SCALE)

    if cap:
        c_font, _ = _fit_font(draw, fonts, cap, w - 2 * pad, 11.0 * (96.0 / 72.0) * SCALE, 8.5 * SCALE)
        cw = draw.textlength(cap, font=c_font)
        draw.text(((w - cw) / 2.0, h - cap_h - 2 * SCALE + _baseline_offset(draw, c_font, cap_h)), cap, fill=hex_to_rgb(theme.muted), font=c_font)

    return _apply_rounded_border(img, radius=8 * SCALE, border_rgb=hex_to_rgb(theme.border))


def render_figure_png(
    fig: dict,
    width_px: float,
    height_px: float,
    theme: ThemePalette,
    *,
    base_dir: Path | None = None,
    fonts: FontCache | None = None,
) -> io.BytesIO:
    """Render a declarative `figure` object (`code_diff`, `bar_compare`, or `image`) into PNG bytes."""
    fcache = fonts or FontCache()
    kind = fig.get("kind")
    if kind == "code_diff":
        rendered = _render_code_diff(fig, width_px, height_px, theme, fcache)
    elif kind == "bar_compare":
        rendered = _render_bar_compare(fig, width_px, height_px, theme, fcache)
    elif kind == "image":
        rendered = _render_image_figure(fig, width_px, height_px, theme, fcache, base_dir)
    else:
        raise ValueError(f"Unsupported figure kind: {kind!r}")
    buf = io.BytesIO()
    rendered.save(buf, format="PNG")
    buf.seek(0)
    return buf


def add_figure(
    slide,
    fig: dict,
    x: float,
    y: float,
    w: float,
    h: float,
    theme: ThemePalette,
    *,
    base_dir: Path | None = None,
):
    """Render `fig` at 2x DPI and embed it onto `slide` as a native OOXML `<p:pic>`."""
    buf = render_figure_png(fig, w, h, theme, base_dir=base_dir)
    return slide.shapes.add_picture(buf, px(x), px(y), px(w), px(h))
