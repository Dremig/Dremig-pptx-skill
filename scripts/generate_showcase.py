#!/usr/bin/env python3
"""Generate showcase previews (`contact_sheet.png` and `before_after.png`) for README."""
from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path
from PIL import Image, ImageDraw

SKILL_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = SKILL_ROOT / "scripts"
EXAMPLES_DIR = SKILL_ROOT / "examples"
for d in (SCRIPTS_DIR, EXAMPLES_DIR):
    if str(d) not in sys.path:
        sys.path.insert(0, str(d))

from build_sample_deck import build_sample_deck  # noqa: E402
from ooxml_helpers import FontCache, wrap_text_lines  # noqa: E402
from render_preview import render_pptx_previews  # noqa: E402
from verify_pptx import verify_pptx  # noqa: E402


def _draw_bad_ai_slide(fonts: FontCache) -> Image.Image:
    """Render an illustrative anti-pattern: flat wireframe boxes, 90% hollow bottom space, zero inline emphasis."""
    w, h = 1280, 720
    img = Image.new("RGB", (w, h), (255, 255, 255))
    d = ImageDraw.Draw(img)

    d.rectangle((0, 0, w, 92), fill=(241, 245, 249))
    d.rectangle((28, 22, 38, 70), fill=(50, 123, 250))
    d.text((52, 28), "分布式缓存优化：全量架构流程与改造要点", fill=(37, 99, 235), font=fonts.get(28, bold=True))

    d.rounded_rectangle((64, 106, 1216, 148), radius=8, fill=(238, 244, 255))
    d.rectangle((64, 106, 72, 148), fill=(30, 58, 138))
    d.text((84, 115), "通过分片锁消除与后台限流策略共同推进尾延迟治理，保障并发读取稳定", fill=(30, 58, 138), font=fonts.get(16, bold=True))

    # Flat disconnected hollow pastel boxes with dead lower space & tiny connectors
    cols = [
        (64, "1. 哈希分片", "把全局锁拆分成多个分片桶以降低冲突频率。", (244, 247, 255), (191, 211, 250)),
        (360, "2. 原子切换", "通过读取新页面原子指针代替原地修改操作。", (240, 250, 245), (184, 230, 207)),
        (656, "3. 动态限速", "根据前台请求繁忙程度随时压低后台压缩速度。", (255, 248, 240), (246, 215, 176)),
        (952, "4. 灰度回切", "线上监测异常之后立刻自动化回退旧版本保障。", (248, 250, 252), (203, 213, 225)),
    ]
    f_body = fonts.get(15)
    for i, (cx, title, body, bg, bdr) in enumerate(cols):
        d.rounded_rectangle((cx, 178, cx + 264, 650), radius=12, fill=bg, outline=bdr, width=2)
        d.text((cx + 22, 204), title, fill=(30, 58, 138), font=fonts.get(20, bold=True))
        yy = 252
        for ln in wrap_text_lines(d, body, f_body, 220):
            d.text((cx + 22, yy), ln, fill=(71, 85, 105), font=f_body)
            yy += 26
        if i < 3:
            ax = cx + 270
            d.line((ax, 412, ax + 18, 412), fill=(37, 99, 235), width=2)

    return img


def main() -> int:
    with tempfile.TemporaryDirectory(prefix="dremig_showcase_") as tmp:
        tmp_dir = Path(tmp)
        out_pptx = tmp_dir / "sample_showcase.pptx"
        out_notes = tmp_dir / "sample_notes.md"
        build_sample_deck(out_pptx, theme="academic-blue", notes_out=out_notes)

        ver = verify_pptx(out_pptx, expect_slides=10, min_tables=2, min_pictures=5)
        assert ver["ok"], ver["errors"]

        prev_dir = tmp_dir / "preview"
        vis = render_pptx_previews(out_pptx, prev_dir, engine="auto")
        assert vis["ok"], json.dumps(vis, ensure_ascii=False, indent=2)

        showcase_dir = SKILL_ROOT / "examples" / "showcase"
        showcase_dir.mkdir(parents=True, exist_ok=True)
        cs_dst = showcase_dir / "contact_sheet.png"
        cs_dst.write_bytes((prev_dir / "contact_sheet.png").read_bytes())

        fonts = FontCache()
        bad_img = _draw_bad_ai_slide(fonts)
        good_img = Image.open(prev_dir / "slide_05.png").convert("RGB")

        tw, th = 720, 405
        margin = 28
        top_band = 74
        comp_w = tw * 2 + margin * 3
        comp_h = top_band + th + margin
        comp = Image.new("RGB", (comp_w, comp_h), (248, 250, 252))
        cdraw = ImageDraw.Draw(comp)

        cdraw.rounded_rectangle((margin, 18, margin + tw, 60), radius=8, fill=(254, 242, 242), outline=(252, 165, 165), width=2)
        cdraw.text((margin + 14, 27), "BEFORE: Hollow Wireframe Boxes (70% empty bottom space · flat gray text)", fill=(185, 28, 28), font=fonts.get(15, bold=True))
        comp.paste(bad_img.resize((tw, th), Image.Resampling.LANCZOS), (margin, top_band))
        cdraw.rectangle((margin, top_band, margin + tw - 1, top_band + th - 1), outline=(203, 213, 225), width=2)

        rx = margin * 2 + tw
        cdraw.rounded_rectangle((rx, 18, rx + tw, 60), radius=8, fill=(240, 253, 244), outline=(134, 239, 172), width=2)
        cdraw.text((rx + 14, 27), f"AFTER: dremig-pptx ({vis['engine']} · swimlanes + feedback loop + inline emphasis)", fill=(21, 128, 61), font=fonts.get(15, bold=True))
        comp.paste(good_img.resize((tw, th), Image.Resampling.LANCZOS), (rx, top_band))
        cdraw.rectangle((rx, top_band, rx + tw - 1, top_band + th - 1), outline=(203, 213, 225), width=2)

        ba_dst = showcase_dir / "before_after.png"
        comp.save(ba_dst)
        print(json.dumps({"engine": vis["engine"], "contact_sheet": str(cs_dst), "before_after": str(ba_dst), "verify": ver}, ensure_ascii=False, indent=2))
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
