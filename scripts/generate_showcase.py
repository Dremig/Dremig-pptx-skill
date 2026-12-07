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
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from build_pptx import build_deck  # noqa: E402
from lint_spec import _collect_strings, _visible_len, lint_spec  # noqa: E402
from render_preview import _FontCache, render_pptx_previews  # noqa: E402
from verify_pptx import verify_pptx  # noqa: E402


def _draw_bad_ai_slide(fonts: _FontCache) -> tuple[Image.Image, int]:
    """Render a miniature of an anti-pattern AI bento-grid jargon slide (unrelated storage ops)."""
    w, h = 1280, 720
    img = Image.new("RGB", (w, h), (255, 255, 255))
    d = ImageDraw.Draw(img)

    hdr_title = "分布式缓存升级：Stage 01-05 全部落地闭环压测汇总"
    takeaway = "全部落地赋能分布式缓存扩展，显著提升吞吐，告别无信息调参，队列收尾中..."

    # Cluttered header
    d.rectangle((0, 0, w, 92), fill=(241, 245, 249))
    d.rectangle((28, 22, 38, 70), fill=(37, 99, 235))
    d.text((50, 28), hdr_title, fill=(37, 99, 235), font=fonts.get(30))

    # Takeaway banner
    d.rounded_rectangle((48, 102, 1232, 144), radius=8, fill=(219, 234, 254))
    d.rectangle((48, 102, 55, 144), fill=(30, 58, 138))
    d.text((68, 112), takeaway, fill=(30, 58, 138), font=fonts.get(18))

    # 5 nested bento-grid cards + crowded badges & dense micro-text
    cards = [
        (48, 158, 415, 420, (244, 247, 255), "Stage 03 缓存重构闭环", "1.4M QPS · A-1",
         "• run_bench.sh 全面落地分片路由\n• hot_shard_mgr + LRU + NVMe预取\n• 遭遇 HTTP 404 与 OOM 紧急恢复\n• --fast-evict 增量预热队列收尾中\n• cache_worker.py 一次物化 820 桶"),
        (433, 158, 825, 420, (240, 250, 245), "Stage 04-05 R1-R3 校验", "91% Hit Rate",
         "• M1-M4 快照全部过门 · 一致性待测\n• compaction_throttle 0<rate<=64MB\n• 148 模块零 Mock · 620 pytest 通过\n• 分片深度分布 4/14 8/14 2/14\n• worker_node 物理隔离写入日志"),
        (843, 158, 1232, 420, (255, 247, 237), "K.1/K.2 混写与灰度复盘", "11ms vs 48ms",
         "• K.1 纯读达标 (混写 K.2 队列中)\n• K.2 批量读 5/7，2 组超阈不计入\n• 影子集群比对 9 同机制 3 抖动\n• 改造后高难突破，显著压低延迟\n• 下一步继续赋能十集群扩产"),
        (48, 434, 630, 684, (248, 250, 252), "锁争用 + 连接池 + 扫表硬塞同页", "3x lock wait",
         "globalMu.RLock(); defer globalMu.RUnlock();\n- return table.entries[key];\n+ shard := &table.shards[hash64(key)&63];\n/* ... hot_shard_mgr.Lookup(snap) ... */\n/* case EVICT_COLD: retry backoff(64ms) */"),
        (648, 434, 1232, 684, (248, 250, 252), "工程运维流水账（非表格碎片矩形）", "523 split shapes",
         "• PID 942180 NVMe 后台压缩抢占带宽\n• 清理 tmpfs 历史缓存 96G 释放 62G\n• shard_03->shard_63 热点倾斜排查中\n• 114 个冷桶待串行推进压测与校验\n• 60 MB 膨胀字库 · 微软雅黑静默回退"),
    ]
    f_hdr = fonts.get(17)
    f_pill = fonts.get(13)
    f_body = fonts.get(14)
    char_count = _visible_len(hdr_title) + _visible_len(takeaway)
    for x0, y0, x1, y1, bg, title, pill, body in cards:
        char_count += _visible_len(title) + _visible_len(pill) + _visible_len(body)
        d.rounded_rectangle((x0, y0, x1, y1), radius=10, fill=bg, outline=(191, 211, 250), width=2)
        d.rounded_rectangle((x0 + 12, y0 + 10, x0 + 230, y0 + 36), radius=12, fill=(37, 99, 235))
        d.text((x0 + 20, y0 + 14), title[:15], fill=(255, 255, 255), font=f_pill)
        d.rounded_rectangle((x1 - 150, y0 + 10, x1 - 12, y0 + 36), radius=12, fill=(254, 226, 226))
        d.text((x1 - 142, y0 + 14), pill[:15], fill=(185, 28, 28), font=f_pill)
        # Inner nested sub-box
        d.rounded_rectangle((x0 + 12, y0 + 46, x1 - 12, y1 - 12), radius=8, fill=(255, 255, 255), outline=(226, 232, 240), width=1)
        d.text((x0 + 20, y0 + 52), title, fill=(15, 23, 42), font=f_hdr)
        yy = y0 + 82
        for line in body.splitlines():
            d.text((x0 + 20, yy), line, fill=(51, 65, 85), font=f_body)
            yy += 26
    return img, char_count


def main() -> int:
    spec_path = SKILL_ROOT / "examples" / "sample_spec.json"
    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    lint_rep = lint_spec(spec)
    assert lint_rep["ok"], lint_rep["errors"]

    with tempfile.TemporaryDirectory() as tmp:
        build_dir = Path(tmp)
        out_pptx = build_dir / "sample_showcase.pptx"
        out_notes = build_dir / "sample_notes.md"
        build_deck(spec, out_pptx, theme_name="academic-blue", notes_out=out_notes, base_dir=spec_path.parent)

        ver = verify_pptx(out_pptx, spec_path=spec_path)
        assert ver["ok"], ver["errors"]

        showcase_dir = SKILL_ROOT / "examples" / "showcase"
        prev_dir = build_dir / "preview"
        vis = render_pptx_previews(out_pptx, prev_dir)
        assert vis["ok"], vis["slides"]

        showcase_dir.mkdir(parents=True, exist_ok=True)
        cs_src = prev_dir / "contact_sheet.png"
        cs_dst = showcase_dir / "contact_sheet.png"
        cs_dst.write_bytes(cs_src.read_bytes())

        fonts = _FontCache()
        bad_img, bad_chars = _draw_bad_ai_slide(fonts)
        good_img = Image.open(prev_dir / "slide_04.png").convert("RGB")
        good_ws = next(row["whitespace_ratio"] for row in vis["slides"] if row["slide"] == 4)
        good_strings = _collect_strings(
            spec["slides"][3],
            skip_keys={"layout", "notes", "tone", "tag_tone", "code", "figure", "mode", "highlight_rows", "col_weights", "dashed", "flow_arrow"},
        )
        good_chars = sum(_visible_len(s) for _, s in good_strings)

        tw, th = 720, 405
        margin = 28
        top_band = 74
        comp_w = tw * 2 + margin * 3
        comp_h = top_band + th + margin
        comp = Image.new("RGB", (comp_w, comp_h), (248, 250, 252))
        cdraw = ImageDraw.Draw(comp)

        cdraw.rounded_rectangle((margin, 18, margin + tw, 60), radius=8, fill=(254, 242, 242), outline=(252, 165, 165), width=2)
        cdraw.text((margin + 14, 27), f"BEFORE: Unchecked AI Slide ({bad_chars} chars · nested bento boxes · raw ops dump)", fill=(185, 28, 28), font=fonts.get(16))
        comp.paste(bad_img.resize((tw, th), Image.Resampling.LANCZOS), (margin, top_band))
        cdraw.rectangle((margin, top_band, margin + tw - 1, top_band + th - 1), outline=(203, 213, 225), width=2)

        rx = margin * 2 + tw
        cdraw.rounded_rectangle((rx, 18, rx + tw, 60), radius=8, fill=(240, 253, 244), outline=(134, 239, 172), width=2)
        cdraw.text((rx + 14, 27), f"AFTER: dremig-pptx Verified ({good_chars} chars · native <a:tbl> · {good_ws*100:.0f}% whitespace)", fill=(21, 128, 61), font=fonts.get(16))
        comp.paste(good_img.resize((tw, th), Image.Resampling.LANCZOS), (rx, top_band))
        cdraw.rectangle((rx, top_band, rx + tw - 1, top_band + th - 1), outline=(203, 213, 225), width=2)

        ba_dst = showcase_dir / "before_after.png"
        comp.save(ba_dst)
        print(json.dumps({"contact_sheet": str(cs_dst), "before_after": str(ba_dst), "verify": ver}, ensure_ascii=False, indent=2))
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
