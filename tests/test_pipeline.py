"""Behavioral tests for dremig-pptx four-gate pipeline."""
from __future__ import annotations

import copy
import json
import os
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = REPO_ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from build_pptx import build_deck  # noqa: E402
from extract_audience_view import extract_audience_view  # noqa: E402
from inspect_template import inspect_template  # noqa: E402
from lint_spec import lint_spec  # noqa: E402
from ooxml_helpers import add_box, add_text_box, THEMES  # noqa: E402
from render_preview import render_pptx_previews  # noqa: E402
from verify_pptx import verify_pptx  # noqa: E402

SAMPLE_SPEC_PATH = REPO_ROOT / "examples" / "sample_spec.json"
OPTIONAL_TEMPLATE_PATH = Path(os.environ["DREMIG_PPTX_TEST_TEMPLATE"]) if os.environ.get("DREMIG_PPTX_TEST_TEMPLATE") else None
OPTIONAL_TEMPLATE_FONT = os.environ.get("DREMIG_PPTX_TEST_FONT")


def _sample_spec() -> dict:
    return json.loads(SAMPLE_SPEC_PATH.read_text(encoding="utf-8"))


def test_sample_spec_passes_lint() -> None:
    rep = lint_spec(_sample_spec())
    assert rep["ok"], rep["errors"]


def test_lint_validates_layout_schema_and_table_geometry() -> None:
    # Mismatched table row length -> fail
    bad_rows = _sample_spec()
    bad_rows["slides"][3]["table"]["rows"][0] = ["均衡点查读", "≤ 15 ms"]
    rep = lint_spec(bad_rows)
    assert not rep["ok"]
    assert any("expected 5 columns" in err for err in rep["errors"]), rep["errors"]

    # Out-of-range highlight_rows -> fail
    bad_hl = _sample_spec()
    bad_hl["slides"][3]["table"]["highlight_rows"] = [99]
    rep_hl = lint_spec(bad_hl)
    assert not rep_hl["ok"]
    assert any("highlight_rows" in err for err in rep_hl["errors"]), rep_hl["errors"]

    # Unsupported tone enum -> fail
    bad_tone = _sample_spec()
    bad_tone["slides"][4]["steps"][0]["tone"] = "neon-pink"
    rep_tone = lint_spec(bad_tone)
    assert not rep_tone["ok"]
    assert any("unsupported tone" in err for err in rep_tone["errors"]), rep_tone["errors"]

    # Missing required layout field -> fail
    bad_layout = _sample_spec()
    bad_layout["slides"][4].pop("steps", None)
    rep_layout = lint_spec(bad_layout)
    assert not rep_layout["ok"]
    assert any("pipeline_flow requires 2..5 step objects" in err for err in rep_layout["errors"]), rep_layout["errors"]


@pytest.mark.parametrize(
    "valid_ops_text",
    [
        "Stage 03 内存缓存触发 OOM 后重启恢复",
        "排查 HTTP 404 重试与 cache_worker.py 超时",
        "运行 pytest 复现 --fast-evict 参数边界",
    ],
)
def test_lint_does_not_block_technical_terms_by_wordlist(valid_ops_text: str) -> None:
    spec = _sample_spec()
    spec["slides"][4]["takeaway"] = valid_ops_text
    rep = lint_spec(spec)
    assert rep["ok"], rep["errors"]


def test_lint_enforces_consecutive_layout_rotation_and_slot_bounds() -> None:
    spec = _sample_spec()
    # Two adjacent data_table slides -> must fail
    spec["slides"][4] = copy.deepcopy(spec["slides"][3])
    rep = lint_spec(spec)
    assert not rep["ok"]
    assert any("consecutive content slides cannot share layout" in err for err in rep["errors"])

    # >4 KPIs exceeds metrics_evolution renderer slot bound -> must fail
    spec2 = _sample_spec()
    spec2["slides"][2]["kpis"].extend([
        {"value": "42%", "label": "额外指标A", "tone": "blue"},
        {"value": "88%", "label": "额外指标B", "tone": "green"},
    ])
    rep2 = lint_spec(spec2)
    assert not rep2["ok"]
    assert any("1..4 KPI" in err for err in rep2["errors"])

    # Two code blocks on case_walkthrough -> must fail
    spec3 = _sample_spec()
    spec3["slides"][5]["left"] = {"badge": "A", "code": ["first_block();"]}
    spec3["slides"][5]["right"] = {"badge": "B", "code": ["second_block();"]}
    rep3 = lint_spec(spec3)
    assert not rep3["ok"]
    assert any("at most 1 code block" in err for err in rep3["errors"])

    # Mixing 'code' and 'figure' in same panel -> must fail
    spec4 = _sample_spec()
    spec4["slides"][5]["left"]["code"] = ["conflict();"]
    rep4 = lint_spec(spec4)
    assert not rep4["ok"]
    assert any("cannot specify both 'code' and 'figure'" in err for err in rep4["errors"])


def test_lint_validates_declarative_figure_specs() -> None:
    bad_diff = _sample_spec()
    bad_diff["slides"][5]["left"]["figure"]["hunks"][0]["lines"][0]["op"] = "?"
    rep = lint_spec(bad_diff)
    assert not rep["ok"]
    assert any("unsupported diff op" in err for err in rep["errors"]), rep["errors"]

    bad_bar = _sample_spec()
    bad_bar["slides"][7]["columns"][0]["figure"]["items"] = [{"label": "OnlyOne", "value": 10, "display": "10 ms"}]
    rep_bar = lint_spec(bad_bar)
    assert not rep_bar["ok"]
    assert any("2..5 items" in err for err in rep_bar["errors"]), rep_bar["errors"]


def test_render_preview_detects_real_geometric_box_overflow(tmp_path: Path) -> None:
    # Arbitrary word count passes structural lint, then actual 2D rendering catches text box overflow.
    spec = _sample_spec()
    spec["slides"][4]["cards"][0]["body"] = "这是一段故意拉长直到实际渲染高度超出卡片物理边界的多行详细描述。" * 10
    lint_rep = lint_spec(spec)
    assert lint_rep["ok"], lint_rep["errors"]

    out_pptx = tmp_path / "overflow.pptx"
    build_deck(spec, out_pptx, theme_name="academic-blue")
    prev = render_pptx_previews(out_pptx, tmp_path / "preview_overflow")
    assert not prev["ok"]
    assert prev["overflow_count"] > 0
    assert prev["slides"][4]["overflows"]


def test_standalone_build_verify_and_whitespace(tmp_path: Path) -> None:
    spec = _sample_spec()
    out_pptx = tmp_path / "standalone.pptx"
    out_notes = tmp_path / "notes.md"
    build_deck(spec, out_pptx, theme_name="academic-blue", notes_out=out_notes)

    ver = verify_pptx(out_pptx, spec_path=SAMPLE_SPEC_PATH, max_mb=2.0)
    assert ver["ok"], ver["errors"]
    assert ver["slides"] == len(spec["slides"])
    assert ver["notes"] == len(spec["slides"])
    assert ver["native_tables"] >= 2
    assert ver["embedded_pictures"] >= 5
    assert "Microsoft YaHei" in ver["observed_faces"]

    prev = render_pptx_previews(out_pptx, tmp_path / "preview")
    assert prev["ok"], prev["slides"]
    assert prev["overflow_count"] == 0
    assert Path(prev["contact_sheet"]).is_file()
    assert all("whitespace_ratio" in row for row in prev["slides"])
    notes_md = out_notes.read_text(encoding="utf-8")
    assert "术语口径对照" in notes_md
    assert "备用：可能被问到的问题" in notes_md
    assert "数字出处" in notes_md


def _make_synthetic_template(path: Path, *, font_name: str = "Custom Sans Test") -> None:
    """Create a 4-slide template (cover, toc, content chrome, closing) plus an oversized font blob."""
    prs = Presentation()
    prs.slide_width = 1280 * 9525
    prs.slide_height = 720 * 9525
    theme = THEMES["academic-blue"]
    blank = prs.slide_layouts[6]

    # Slide 0: Cover
    s0 = prs.slides.add_slide(blank)
    add_box(s0, 0, 0, 1280, 720, fill="1E3A8A", line=None, radius=None)
    add_text_box(s0, 80, 200, 1000, 80, [{"text": "Template Title", "size": 32, "bold": True, "color": "FFFFFF"}], theme)
    add_text_box(s0, 80, 300, 900, 50, [{"text": "Template Subtitle", "size": 18, "color": "DBEAFE"}], theme)
    add_text_box(s0, 80, 440, 700, 40, [{"text": "Author | 2026", "size": 14, "color": "CBD5E1"}], theme)

    # Slide 1: TOC
    s1 = prs.slides.add_slide(blank)
    for i in range(6):
        add_text_box(s1, 500, 90 + i * 80, 60, 60, [{"text": f"0{i+1}", "size": 24, "bold": True, "color": "2563EB"}], theme)
        add_text_box(s1, 580, 90 + i * 80, 500, 60, [{"text": f"Section {i+1}", "size": 18, "color": "1E293B"}], theme)

    # Slide 2: Content chrome
    s2 = prs.slides.add_slide(blank)
    add_box(s2, 0, 0, 1280, 92, fill="F3F5F8", line=None, radius=None)
    add_box(s2, 34, 24, 8, 44, fill="327BFA", line=None, radius=None)
    add_text_box(s2, 54, 18, 1000, 56, [{"text": "Content Chrome Title", "size": 24, "bold": True, "color": "327BFA"}], theme)
    add_text_box(s2, 950, 684, 300, 30, [{"text": "Short 03", "size": 10, "color": "64748B"}], theme)
    add_text_box(s2, 64, 150, 800, 300, [{"text": "Old content placeholder to drop", "size": 16, "color": "1E293B"}], theme)

    # Slide 3: Closing
    s3 = prs.slides.add_slide(blank)
    add_box(s3, 0, 0, 1280, 720, fill="1E3A8A", line=None, radius=None)
    add_text_box(s3, 120, 260, 400, 80, [{"text": "THANKS", "size": 40, "bold": True, "color": "FFFFFF"}], theme)

    # Override all typeface slots in template to custom font_name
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

    # Inject a 2.5 MB dummy embedded font part to verify font slimmer removes >1MB .fntdata cleanly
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
                etree.SubElement(
                    croot,
                    "Override",
                    PartName="/ppt/fonts/font1.fntdata",
                    ContentType="application/x-fontdata",
                )
                data = etree.tostring(croot, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
        zout.writestr("ppt/fonts/font1.fntdata", b"F" * 2_500_000)
    raw_tmp.replace(path)


def test_template_inheritance_preserves_fonts_and_slims_fntdata(tmp_path: Path) -> None:
    tmpl = tmp_path / "synthetic_template.pptx"
    _make_synthetic_template(tmpl, font_name="Custom Sans Test")
    info = inspect_template(tmpl)
    assert info["font_regular"] == "Custom Sans Test"
    assert info["embedded_font_bytes"] == 2_500_000

    spec = _sample_spec()
    out = tmp_path / "inherited.pptx"
    res = build_deck(spec, out, template_path=tmpl, slim_fonts=True)
    assert res["slimmed_font_bytes"] == 2_500_000
    assert out.stat().st_size < 1_000_000

    ver = verify_pptx(out, spec_path=SAMPLE_SPEC_PATH, max_mb=1.0, expected_font="Custom Sans Test")
    assert ver["ok"], ver["errors"]
    assert ver["native_tables"] >= 2
    assert "Custom Sans Test" in ver["observed_faces"]

    tmpl_prev = render_pptx_previews(out, tmp_path / "tmpl_prev")
    assert tmpl_prev["ok"], tmpl_prev["slides"]
    assert tmpl_prev["slides"][-1]["structural"] is True


def test_extract_audience_view_strips_notes_and_links_prev_pptx(tmp_path: Path) -> None:
    spec = _sample_spec()
    sentinel = "UNIQUE_SPEAKER_ONLY_SECRET_TOKEN"
    spec["slides"][2]["notes"] = f"{spec['slides'][2]['notes']} {sentinel}"
    cur_pptx = tmp_path / "cur.pptx"
    prev_pptx = tmp_path / "prev.pptx"
    build_deck(spec, cur_pptx, theme_name="academic-blue", base_dir=SAMPLE_SPEC_PATH.parent)

    prev_spec = _sample_spec()
    prev_spec["slides"][-2]["title"] = "上期约定：混写压缩限速待验证"
    build_deck(prev_spec, prev_pptx, theme_name="academic-blue", base_dir=SAMPLE_SPEC_PATH.parent)

    view = extract_audience_view(cur_pptx, prev_pptx)
    assert sentinel not in view
    assert "EMBEDDED_FIGURE" in view
    assert "上期约定：混写压缩限速待验证" in view


@pytest.mark.skipif(not (OPTIONAL_TEMPLATE_PATH and OPTIONAL_TEMPLATE_PATH.is_file()), reason="Optional external template env var not set")
def test_external_template_read_only_cloning(tmp_path: Path) -> None:
    spec = _sample_spec()
    out = tmp_path / "from_external_ref.pptx"
    build_deck(spec, out, template_path=OPTIONAL_TEMPLATE_PATH, slim_fonts=True)
    ver = verify_pptx(out, spec_path=SAMPLE_SPEC_PATH, max_mb=8.0, expected_font=OPTIONAL_TEMPLATE_FONT)
    assert ver["ok"], ver["errors"]
    assert ver["native_tables"] >= 2
