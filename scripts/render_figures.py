#!/usr/bin/env python3
"""High-DPI declarative figure renderer (`code_diff`, `bar_compare`, `image`) for dremig-pptx."""
from __future__ import annotations

import io
from pathlib import Path
import re

from PIL import Image, ImageDraw, ImageOps

from ooxml_helpers import FontCache, ThemePalette, hex_to_rgb, px

SCALE = 2
HUNK_HEADER_RE = re.compile(r"^@@\s+-(\d+)(?:,\d+)?\s+\+(\d+)(?:,\d+)?\s+@@")

DIFF_COLORS = {
    "hdr_bg": (246, 248, 250),
    "hdr_border": (208, 215, 222),
    "text": (31, 35, 40),
    "muted": (87, 96, 106),
    "line_no": (110, 119, 129),
    "divider": (216, 222, 228),
    "hunk_gutter": (221, 244, 255),
    "hunk_bg": (241, 248, 255),
    "ctx_gutter": (250, 251, 253),
    "del_gutter": (255, 215, 213),
    "del_bg": (255, 235, 233),
    "del_op": (207, 34, 46),
    "add_gutter": (204, 255, 216),
    "add_bg": (218, 251, 225),
    "add_op": (26, 127, 55),
    "focus_gutter": (248, 227, 161),
    "focus_bg": (255, 248, 197),
    "focus_bar": (212, 167, 44),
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
        sz -= 1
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


def _parse_code_diff_items(fig: dict) -> tuple[list[tuple[str, object]], int, list[str]]:
    """Validate pure unified-diff schema and resolve dual `(old_no, new_no)` rows."""
    if str(fig.get("tag") or "").strip() or str(fig.get("tag_tone") or "").strip():
        raise ValueError("code_diff forbids 'tag'/'tag_tone'; keep commentary in slide text outside the figure.")

    items: list[tuple[str, object]] = []
    max_no_len = 2
    code_texts: list[str] = []
    for hunk in fig.get("hunks") or ():
        if hunk.get("gap") is not None and str(hunk.get("gap")).strip():
            raise ValueError("code_diff forbids 'gap' banners; use standard '@@ ... @@' hunk headers.")
        explicit_hdr = str(hunk.get("header") or "").strip()
        if explicit_hdr and not explicit_hdr.startswith("@@"):
            raise ValueError("code_diff hunk 'header' must use standard unified diff '@@ ... @@' format.")

        old_start = hunk.get("old_start")
        new_start = hunk.get("new_start")
        if (old_start is None or new_start is None) and explicit_hdr:
            m = HUNK_HEADER_RE.match(explicit_hdr)
            if m:
                old_start = int(m.group(1)) if old_start is None else old_start
                new_start = int(m.group(2)) if new_start is None else new_start
        old_base = int(old_start) if old_start is not None else 1
        new_base = int(new_start) if new_start is not None else 1
        old_cur, new_cur = old_base, new_base
        old_count = 0
        new_count = 0

        resolved_lines: list[tuple[str, int | None, int | None, str, bool]] = []
        for ln in hunk.get("lines") or ():
            op = str(ln.get("op") if ln.get("op") is not None else " ")
            if op not in {" ", "-", "+"}:
                raise ValueError(f"code_diff line op {op!r} is invalid; expected ' ', '-', or '+'.")
            if op == " ":
                old_no = int(ln["old_no"]) if ln.get("old_no") is not None else (int(ln["no"]) if ln.get("no") is not None else old_cur)
                new_no = int(ln["new_no"]) if ln.get("new_no") is not None else (int(ln["no"]) if ln.get("no") is not None else new_cur)
                old_cur = old_no + 1
                new_cur = new_no + 1
                old_count += 1
                new_count += 1
            elif op == "-":
                old_no = int(ln["old_no"]) if ln.get("old_no") is not None else (int(ln["no"]) if ln.get("no") is not None else old_cur)
                new_no = None
                old_cur = old_no + 1
                old_count += 1
            else:
                old_no = None
                new_no = int(ln["new_no"]) if ln.get("new_no") is not None else (int(ln["no"]) if ln.get("no") is not None else new_cur)
                new_cur = new_no + 1
                new_count += 1

            for val in (old_no, new_no):
                if val is not None:
                    max_no_len = max(max_no_len, len(str(val)))
            code_str = str(ln.get("code") or "")
            code_texts.append(code_str)
            resolved_lines.append((op, old_no, new_no, code_str, bool(ln.get("focus", False))))

        if explicit_hdr:
            hdr_str = explicit_hdr
        else:
            func = str(hunk.get("func") or "").strip()
            hdr_str = f"@@ -{old_base},{old_count} +{new_base},{new_count} @@" + (f" {func}" if func else "")
        items.append(("hunk", hdr_str))
        code_texts.append(hdr_str)
        for row in resolved_lines:
            items.append(("line", row))

    return items, max_no_len, code_texts


def _render_code_diff(
    fig: dict,
    width_px: float,
    height_px: float,
    theme: ThemePalette,
    fonts: FontCache,
) -> Image.Image:
    del theme
    items, max_no_len, code_texts = _parse_code_diff_items(fig)
    w = max(120, int(round(width_px * SCALE)))
    max_h = max(80, int(round(height_px * SCALE)))

    hdr_h = 30 * SCALE
    bottom_pad = 4.0 * SCALE
    n_hunk = sum(1 for k, _ in items if k == "hunk")
    n_line = max(1, sum(1 for k, _ in items if k == "line"))

    avail_body_h = max(32.0, max_h - hdr_h - bottom_pad)
    base_hunk_h = 22.0 * SCALE
    target_line_h = 25.0 * SCALE
    min_line_h = 17.0 * SCALE
    needed_min = n_hunk * base_hunk_h + n_line * min_line_h
    if needed_min > avail_body_h:
        scale_h = avail_body_h / needed_min
        hunk_h = base_hunk_h * scale_h
        line_h = min_line_h * scale_h
        actual_h = max_h
    else:
        hunk_h = base_hunk_h
        line_h = min(target_line_h, (avail_body_h - n_hunk * hunk_h) / n_line)
        actual_h = min(max_h, max(hdr_h + 24 * SCALE, int(round(hdr_h + n_hunk * hunk_h + n_line * line_h + bottom_pad))))

    img = Image.new("RGB", (w, actual_h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    # Top file bar: repository file path only
    draw.rectangle((0, 0, w, hdr_h), fill=DIFF_COLORS["hdr_bg"])
    draw.line((0, hdr_h, w, hdr_h), fill=DIFF_COLORS["hdr_border"], width=SCALE)
    pad_x = 12 * SCALE
    file_label = str(fig.get("file") or "")
    f_font, _ = _fit_font(
        draw, fonts, file_label, max(40.0, w - pad_x * 2), 11.5 * (96.0 / 72.0) * SCALE, 8.5 * SCALE, mono=True, bold=True
    )
    draw.text((pad_x, _baseline_offset(draw, f_font, hdr_h, file_label)), file_label, fill=DIFF_COLORS["text"], font=f_font)

    # Dual line-number columns + monospace diff font fit
    start_code_px = min(line_h * 0.58, 11.5 * (96.0 / 72.0) * SCALE)
    tmp_font = fonts.get(start_code_px, mono=True)
    col_w = int(round(draw.textlength("8" * max(2, max_no_len), font=tmp_font) + 12 * SCALE))
    gutter_w = col_w * 2
    op_w = 14 * SCALE
    code_x = gutter_w + op_w + 4 * SCALE
    code_avail_w = max(60.0, w - code_x - 10 * SCALE)

    line_texts = [payload[3] for kind, payload in items if kind == "line"]  # type: ignore[index]
    longest_line = max(line_texts or code_texts, key=lambda s: draw.textlength(s, font=tmp_font), default="")
    code_font, chosen_sz = _fit_font(
        draw, fonts, longest_line, code_avail_w, start_code_px, 7.5 * SCALE, mono=True, bold=False
    )
    op_font = fonts.get(chosen_sz, mono=True, bold=True)
    no_font = fonts.get(max(8, int(round(chosen_sz * 0.90))), mono=True)
    hunk_font, _ = _fit_font(
        draw,
        fonts,
        max((str(p) for k, p in items if k == "hunk"), key=len, default="@@"),
        max(40.0, w - gutter_w - 20 * SCALE),
        min(hunk_h * 0.58, chosen_sz * 0.95),
        7.5 * SCALE,
        mono=True,
    )

    code_y_off = _baseline_offset(draw, code_font, line_h, "Ag")
    no_y_off = _baseline_offset(draw, no_font, line_h, "89")

    y_cur = float(hdr_h + SCALE)
    for kind, payload in items:
        if kind == "hunk":
            y0, y1 = int(round(y_cur)), int(round(y_cur + hunk_h))
            hdr_txt = str(payload)
            draw.rectangle((0, y0, gutter_w, y1), fill=DIFF_COLORS["hunk_gutter"])
            draw.rectangle((gutter_w + 1, y0, w, y1), fill=DIFF_COLORS["hunk_bg"])
            if y0 > hdr_h + 2 * SCALE:
                draw.line((0, y0, w, y0), fill=DIFF_COLORS["divider"], width=SCALE)
            draw.line((0, y1, w, y1), fill=DIFF_COLORS["divider"], width=SCALE)
            draw.line((gutter_w, y0, gutter_w, y1), fill=DIFF_COLORS["divider"], width=SCALE)
            dots_w = draw.textlength("...", font=hunk_font)
            h_off = _baseline_offset(draw, hunk_font, hunk_h, "@@")
            draw.text(((gutter_w - dots_w) / 2.0, y0 + h_off), "...", fill=DIFF_COLORS["muted"], font=hunk_font)
            draw.text((gutter_w + 10 * SCALE, y0 + h_off), hdr_txt, fill=DIFF_COLORS["muted"], font=hunk_font)
            y_cur += hunk_h
        else:
            op, old_no, new_no, code_str, focus = payload  # type: ignore[misc]
            y0, y1 = int(round(y_cur)), int(round(y_cur + line_h))
            if op == "-":
                g_rgb, r_rgb = DIFF_COLORS["del_gutter"], DIFF_COLORS["del_bg"]
                no_rgb, op_rgb = DIFF_COLORS["text"], DIFF_COLORS["del_op"]
            elif op == "+":
                g_rgb, r_rgb = DIFF_COLORS["add_gutter"], DIFF_COLORS["add_bg"]
                no_rgb, op_rgb = DIFF_COLORS["text"], DIFF_COLORS["add_op"]
            elif focus:
                g_rgb, r_rgb = DIFF_COLORS["focus_gutter"], DIFF_COLORS["focus_bg"]
                no_rgb, op_rgb = DIFF_COLORS["text"], DIFF_COLORS["text"]
            else:
                g_rgb, r_rgb = DIFF_COLORS["ctx_gutter"], (255, 255, 255)
                no_rgb, op_rgb = DIFF_COLORS["line_no"], DIFF_COLORS["muted"]

            draw.rectangle((0, y0, gutter_w, y1), fill=g_rgb)
            draw.rectangle((gutter_w + 1, y0, w, y1), fill=r_rgb)
            if op == " " and focus:
                draw.rectangle((gutter_w + 1, y0, gutter_w + 3 * SCALE, y1), fill=DIFF_COLORS["focus_bar"])
            draw.line((col_w, y0, col_w, y1), fill=DIFF_COLORS["divider"], width=SCALE)
            draw.line((gutter_w, y0, gutter_w, y1), fill=DIFF_COLORS["divider"], width=SCALE)

            if old_no is not None:
                o_str = str(old_no)
                ow = draw.textlength(o_str, font=no_font)
                draw.text((col_w - 6 * SCALE - ow, y0 + no_y_off), o_str, fill=no_rgb, font=no_font)
            if new_no is not None:
                n_str = str(new_no)
                nw = draw.textlength(n_str, font=no_font)
                draw.text((gutter_w - 6 * SCALE - nw, y0 + no_y_off), n_str, fill=no_rgb, font=no_font)
            if op in {"-", "+"}:
                draw.text((gutter_w + 6 * SCALE, y0 + code_y_off), op, fill=op_rgb, font=op_font)
            draw.text((code_x, y0 + code_y_off), code_str, fill=DIFF_COLORS["text"], font=code_font)
            y_cur += line_h

    return _apply_rounded_border(img, radius=6 * SCALE, border_rgb=DIFF_COLORS["hdr_border"])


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
    """Render `fig` at 2x DPI and embed it onto `slide` as a native OOXML `<p:pic>`, preserving aspect ratio."""
    buf = render_figure_png(fig, w, h, theme, base_dir=base_dir)
    with Image.open(buf) as im:
        nat_w = max(1.0, im.width / SCALE)
        nat_h = max(1.0, im.height / SCALE)
    buf.seek(0)
    scale = min(w / nat_w, h / nat_h)
    disp_w = nat_w * scale
    disp_h = nat_h * scale
    dx = x + (w - disp_w) / 2.0
    dy = y if fig.get("kind") == "code_diff" else y + (h - disp_h) / 2.0
    return slide.shapes.add_picture(buf, px(dx), px(dy), px(disp_w), px(disp_h))
