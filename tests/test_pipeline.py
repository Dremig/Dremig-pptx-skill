"""Behavioral tests for code-driven dremig-pptx pipeline."""
from __future__ import annotations

import os
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = REPO_ROOT / "scripts"
EXAMPLES_DIR = REPO_ROOT / "examples"
for d in (SCRIPTS_DIR, EXAMPLES_DIR):
    if str(d) not in sys.path:
        sys.path.insert(0, str(d))

from build_sample_deck import build_sample_deck  # noqa: E402
from deck_builder import DeckBuilder  # noqa: E402
from extract_audience_view import extract_audience_view  # noqa: E402
from inspect_template import inspect_template  # noqa: E402
from ooxml_helpers import THEMES, add_box, add_text_box, parse_rich_runs  # noqa: E402
from render_figures import render_figure_png  # noqa: E402
from render_preview import _find_libreoffice_tools, render_pptx_previews  # noqa: E402
from verify_pptx import verify_pptx  # noqa: E402

OPTIONAL_TEMPLATE_PATH = Path(os.environ["DREMIG_PPTX_TEST_TEMPLATE"]) if os.environ.get("DREMIG_PPTX_TEST_TEMPLATE") else None
OPTIONAL_TEMPLATE_FONT = os.environ.get("DREMIG_PPTX_TEST_FONT")


def test_parse_rich_runs_inline_markers_and_font_parity() -> None:
    theme = THEMES["academic-blue"]
    runs = parse_rich_runs("启用 **64 路分片** 使 P99.9 降至 !!14.1 ms!! 详见 `lookup()`", 12.0, theme)
    assert [r["text"] for r in runs] == ["启用 ", "64 路分片", " 使 P99.9 降至 ", "14.1 ms", " 详见 ", "lookup()"]
    assert runs[1]["bold"] is True and runs[1]["color"] == theme.navy
    assert runs[3]["bold"] is True and runs[3]["color"] == theme.crimson
    assert runs[5]["mono"] is True

    # White foreground on dark surface avoids navy invisible text
    dark_runs = parse_rich_runs("核心 **亮点** 与 !!关键指标!!", 13.0, theme, color="FFFFFF")
    assert dark_runs[1]["color"] == "FFFFFF"
    assert dark_runs[3]["color"] == "FEF08A"


def test_sample_deck_builds_verifies_and_renders_cleanly(tmp_path: Path) -> None:
    out_pptx = tmp_path / "sample.pptx"
    out_notes = tmp_path / "notes.md"
    res = build_sample_deck(out_pptx, theme="academic-blue", notes_out=out_notes)
    assert res["slides"] == 10

    ver = verify_pptx(out_pptx, expect_slides=10, min_tables=2, min_pictures=5, max_mb=2.0)
    assert ver["ok"], ver["errors"]
    assert ver["notes"] == 10
    assert "Microsoft YaHei" in ver["observed_faces"]

    prev_pillow = render_pptx_previews(out_pptx, tmp_path / "prev_pillow", engine="pillow")
    assert prev_pillow["ok"], prev_pillow["slides"]
    assert prev_pillow["overflow_count"] == 0
    assert prev_pillow["overlap_count"] == 0
    assert prev_pillow["underfilled_count"] == 0
    assert Path(prev_pillow["contact_sheet"]).is_file()

    notes_md = out_notes.read_text(encoding="utf-8")
    assert "术语口径对照" in notes_md
    assert "备用：可能被问到的问题" in notes_md
    assert "数字出处" in notes_md

    soffice, pdftoppm = _find_libreoffice_tools()
    if soffice and pdftoppm:
        prev_lo = render_pptx_previews(out_pptx, tmp_path / "prev_lo", engine="auto")
        assert prev_lo["engine"] == "libreoffice"
        assert prev_lo["ok"], prev_lo["slides"]
        from PIL import Image
        with Image.open(prev_lo["slides"][2]["png"]) as s3_img:
            rgb = s3_img.convert("RGB")
            raw_hdr = rgb.crop((40, 10, int(rgb.width * 0.7), int(rgb.height * 0.12))).tobytes()
            dark_hdr_px = sum(1 for i in range(0, len(raw_hdr), 3) if raw_hdr[i] < 180 or raw_hdr[i + 1] < 180)
            assert dark_hdr_px > 400, f"expected rendered Chinese header pixels, got {dark_hdr_px}"


def test_render_preview_detects_overflow_overlap_and_underfilled_boxes(tmp_path: Path) -> None:
    # 1. Vertical box overflow
    b_ov = DeckBuilder("Overflow Test")
    b_ov.add_cover()
    s1 = b_ov.add_content_slide("溢出检查")
    s1.rich_box(64, 140, 260, 80, "这是一段故意拉长到超出高度边界的多行正文。" * 10, size_pt=13.0)
    b_ov.add_closing()
    p_ov = tmp_path / "ov.pptx"
    b_ov.save(p_ov)
    rep_ov = render_pptx_previews(p_ov, tmp_path / "rep_ov", engine="pillow")
    assert not rep_ov["ok"]
    assert rep_ov["overflow_count"] > 0

    # 2. Underfilled hollow card
    b_uf = DeckBuilder("Underfill Test")
    b_uf.add_cover()
    s2 = b_uf.add_content_slide("空框检查")
    s2.rich_box(64, 150, 320, 380, "仅仅两行文字却占了四百像素高的大空框。", size_pt=12.0, fill="F8FAFC", line="CBD5E1")
    b_uf.add_closing()
    p_uf = tmp_path / "uf.pptx"
    b_uf.save(p_uf)
    rep_uf = render_pptx_previews(p_uf, tmp_path / "rep_uf", engine="pillow")
    assert not rep_uf["ok"]
    assert rep_uf["underfilled_count"] > 0

    # 3. Overlapping sibling boxes
    b_ol = DeckBuilder("Overlap Test")
    b_ol.add_cover()
    s3 = b_ol.add_content_slide("重叠检查")
    s3.rich_box(120, 180, 240, 120, "左卡片正文第一行\n左卡片正文第二行\n左卡片正文第三行", fill="FFFFFF", line="2E5BB8")
    s3.rich_box(220, 210, 240, 120, "右卡片正文第一行\n右卡片正文第二行\n右卡片正文第三行", fill="FFFFFF", line="B45309")
    b_ol.add_closing()
    p_ol = tmp_path / "ol.pptx"
    b_ol.save(p_ol)
    rep_ol = render_pptx_previews(p_ol, tmp_path / "rep_ol", engine="pillow")
    assert not rep_ol["ok"]
    assert rep_ol["overlap_count"] > 0


def _make_synthetic_template(path: Path, *, font_name: str = "Custom Sans Test") -> None:
    """Create a 4-slide template (cover, toc, content chrome with top-right logo & ghost empty boxes, closing) + bloated font."""
    prs = Presentation()
    prs.slide_width = 1280 * 9525
    prs.slide_height = 720 * 9525
    theme = THEMES["academic-blue"]
    blank = prs.slide_layouts[6]

    s0 = prs.slides.add_slide(blank)
    add_box(s0, 0, 0, 1280, 720, fill="0339A6", line=None, radius=None)
    add_text_box(s0, 80, 200, 1000, 80, "Template Title", theme, size_pt=32, bold=True, color="FFFFFF")
    add_text_box(s0, 80, 300, 900, 50, "Template Subtitle", theme, size_pt=18, color="DBEAFE")
    add_text_box(s0, 80, 440, 700, 40, "Author | 2026", theme, size_pt=14, color="CBD5E1")

    s1 = prs.slides.add_slide(blank)
    for i in range(6):
        add_text_box(s1, 500, 90 + i * 80, 60, 60, f"0{i + 1}", theme, size_pt=24, bold=True, color="0339A6")
        add_text_box(s1, 580, 90 + i * 80, 500, 60, f"Section {i + 1}", theme, size_pt=18, color="1E293B")

    s2 = prs.slides.add_slide(blank)
    add_box(s2, 0, 0, 1280, 92, fill="F3F5F8", line=None, radius=None)
    add_box(s2, 34, 24, 8, 44, fill="0339A6", line=None, radius=None)
    # Intentionally wide header shape overlapping top-right logo region, to test clamping
    add_text_box(s2, 54, 18, 1140, 56, "Template Header Title", theme, size_pt=24, bold=True, color="0339A6")
    # Logo picture in top-right (use minimal 1x1 PNG in memory via shape substitute? No, small PNG!)
    logo_buf = _tiny_png_bytes()
    s2.shapes.add_picture(logo_buf, 1060 * 9525, 16 * 9525, 160 * 9525, 52 * 9525)
    # Empty ghost textbox in footer to test chrome filtering
    add_text_box(s2, 8, 686, 200, 28, "", theme, size_pt=10)
    add_text_box(s2, 950, 684, 300, 30, "Short 03", theme, size_pt=10, color="64748B")
    add_text_box(s2, 64, 150, 800, 300, "Old body placeholder", theme, size_pt=16)

    s3 = prs.slides.add_slide(blank)
    add_box(s3, 0, 0, 1280, 720, fill="0339A6", line=None, radius=None)
    add_text_box(s3, 120, 260, 400, 80, "THANKS", theme, size_pt=40, bold=True, color="FFFFFF")

    for sl in prs.slides:
        for shp in sl.shapes:
            if not shp.has_text_frame:
                continue
            for p in shp.text_frame.paragraphs:
                for r in p.runs:
                    rPr = r._r.get_or_add_rPr()
                    for slot in ("a:latin", "a:ea", "a:cs"):
                        el = rPr.find(qn(slot))
                        if el is None:
                            el = etree.SubElement(rPr, qn(slot))
                        el.set("typeface", font_name)

    prs.save(str(path))

    raw_tmp = path.with_suffix(".raw.pptx")
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(raw_tmp, "w", compression=zipfile.ZIP_STORED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "ppt/_rels/presentation.xml.rels":
                rroot = etree.fromstring(data)
                etree.SubElement(
                    rroot,
                    "Relationship",
                    Id="rId99",
                    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font",
                    Target="fonts/font1.fntdata",
                )
                data = etree.tostring(rroot, xml_declaration=True, encoding="UTF-8", standalone=True)
            elif info.filename == "ppt/presentation.xml":
                proot = etree.fromstring(data)
                elst = etree.SubElement(proot, qn("p:embeddedFontLst"))
                ef = etree.SubElement(elst, qn("p:embeddedFont"))
                fnt = etree.SubElement(ef, qn("p:font"))
                fnt.set("typeface", font_name)
                reg = etree.SubElement(ef, qn("p:regular"))
                reg.set(qn("r:id"), "rId99")
                data = etree.tostring(proot, xml_declaration=True, encoding="UTF-8", standalone=True)
            elif info.filename == "[Content_Types].xml":
                croot = etree.fromstring(data)
                etree.SubElement(croot, "Override", PartName="/ppt/fonts/font1.fntdata", ContentType="application/x-fontdata")
                data = etree.tostring(croot, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
        zout.writestr("ppt/fonts/font1.fntdata", b"F" * 2_500_000)
    raw_tmp.replace(path)


def _tiny_png_bytes():
    import io
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGBA", (32, 16), (3, 57, 166, 255)).save(buf, format="PNG")
    buf.seek(0)
    return buf


def test_template_inheritance_clamps_title_preserves_fonts_and_slims_fntdata(tmp_path: Path) -> None:
    tmpl = tmp_path / "synthetic_template.pptx"
    _make_synthetic_template(tmpl, font_name="Custom Sans Test")
    info = inspect_template(tmpl)
    assert info["font_regular"] == "Custom Sans Test"
    assert info["embedded_font_bytes"] == 2_500_000

    out = tmp_path / "inherited.pptx"
    res = build_sample_deck(out, template_path=tmpl)
    assert res["slimmed_font_bytes"] == 2_500_000
    assert out.stat().st_size < 1_000_000

    ver = verify_pptx(out, expect_slides=10, min_tables=2, min_pictures=5, max_mb=1.5, expected_font="Custom Sans Test")
    assert ver["ok"], ver["errors"]

    # Confirm cloned content slide title box width is clamped strictly before logo_left_px (1060)
    built = Presentation(str(out))
    title_shapes = [s for s in built.slides[2].shapes if s.has_text_frame and "全局分片" in s.text_frame.text]
    assert title_shapes
    assert (title_shapes[0].left + title_shapes[0].width) / 9525.0 <= 1060.0

    prev = render_pptx_previews(out, tmp_path / "tmpl_prev", engine="pillow")
    assert prev["ok"], prev["slides"]


def test_extract_audience_view_strips_notes_and_links_prev_pptx(tmp_path: Path) -> None:
    cur_pptx = tmp_path / "cur.pptx"
    build_sample_deck(cur_pptx)

    # Create prev deck with identifiable closing-adjacent plan slide
    b_prev = DeckBuilder("Prev Talk")
    b_prev.add_cover()
    s = b_prev.add_content_slide("上期约定：混写压缩限速待验证", notes="PRIVATE_PREV_NOTE_SHOULD_NOT_LEAK")
    s.rich_box(64, 140, 1152, 80, "下阶段完成压测闭环")
    b_prev.add_closing()
    prev_pptx = tmp_path / "prev.pptx"
    b_prev.save(prev_pptx)

    view = extract_audience_view(cur_pptx, prev_pptx)
    assert "PRIVATE_PREV_NOTE_SHOULD_NOT_LEAK" not in view
    assert "各位同事好" not in view
    assert "EMBEDDED_FIGURE" in view
    assert "上期约定：混写压缩限速待验证" in view


def test_code_diff_renders_pure_unified_diff_and_rejects_author_tags(tmp_path: Path) -> None:
    from PIL import Image

    theme = THEMES["academic-blue"]
    valid_fig = {
        "kind": "code_diff",
        "file": "pkg/store/table.go",
        "hunks": [
            {
                "old_start": 42,
                "new_start": 42,
                "func": "Put",
                "lines": [
                    {"op": " ", "code": "mu.RLock()"},
                    {"op": "-", "code": "slots[k] = v"},
                    {"op": "+", "code": "shards[k & 63].set(k, v)"},
                ],
            },
            {
                "old_start": 108,
                "new_start": 108,
                "func": "Flush",
                "lines": [
                    {"op": " ", "code": "syncPage(slot)", "focus": True},
                ],
            },
        ],
    }

    # Author commentary fields & non-unified operators must fail deterministically
    for bad_fig in (
        {**valid_fig, "tag": "bad tag"},
        {**valid_fig, "tag_tone": "green"},
        {**valid_fig, "hunks": [{**valid_fig["hunks"][0], "gap": "100 lines omitted"}]},
        {**valid_fig, "hunks": [{**valid_fig["hunks"][0], "header": "Put() · L42"}]},
        {**valid_fig, "hunks": [{**valid_fig["hunks"][0], "lines": [{"op": "!", "code": "bad()"}]}]},
    ):
        with pytest.raises(ValueError):
            render_figure_png(bad_fig, 554, 314, theme)

    # Tight vertical cropping eliminates dead bottom whitespace & add_figure preserves aspect ratio
    buf = render_figure_png(valid_fig, 554, 314, theme)
    with Image.open(buf) as im:
        fig_w, fig_h = im.size
    assert fig_w == 554 * 2
    assert fig_h < 314 * 2

    builder = DeckBuilder("Diff Embed Test")
    builder.add_cover()
    s1 = builder.add_content_slide("代码对照嵌入比例检验")
    pic = s1.figure(valid_fig, 66, 200, 554, 314)
    builder.add_closing()
    out = tmp_path / "diff_embed.pptx"
    builder.save(out)
    assert abs((pic.width / pic.height) - (fig_w / fig_h)) < 0.01


@pytest.mark.skipif(not (OPTIONAL_TEMPLATE_PATH and OPTIONAL_TEMPLATE_PATH.is_file()), reason="Optional external template env var not set")
def test_external_template_read_only_cloning(tmp_path: Path) -> None:
    out = tmp_path / "from_external_ref.pptx"
    build_sample_deck(out, template_path=OPTIONAL_TEMPLATE_PATH)
    ver = verify_pptx(out, expect_slides=10, min_tables=2, min_pictures=5, max_mb=8.0, expected_font=OPTIONAL_TEMPLATE_FONT)
    assert ver["ok"], ver["errors"]
