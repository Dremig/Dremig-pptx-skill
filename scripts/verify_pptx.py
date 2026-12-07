#!/usr/bin/env python3
"""Package, OOXML relationship, native table, unified typography, and size verifier for .pptx."""
from __future__ import annotations

import argparse
import json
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
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}


def _resolve_rel_target(rels_path: str, target: str) -> str:
    # e.g. ppt/slides/_rels/slide1.xml.rels -> base = ppt/slides/
    parts = rels_path.split("/")
    base_parts = parts[:-2] if len(parts) >= 2 and parts[-2] == "_rels" else parts[:-1]
    base = "/".join(base_parts)
    joined = f"{base}/{target}" if base else target
    return posixpath.normpath(joined).lstrip("/")


def verify_pptx(
    pptx_path: Path,
    *,
    spec_path: Path | None = None,
    max_mb: float = 12.0,
    expected_font: str | None = None,
) -> dict:
    errors: list[str] = []
    warnings: list[str] = []

    if not pptx_path.is_file():
        return {"ok": False, "errors": [f"file not found: {pptx_path}"], "warnings": []}

    size_bytes = pptx_path.stat().st_size
    size_mb = size_bytes / (1024 * 1024)
    if size_mb > max_mb:
        errors.append(f"file size {size_mb:.2f} MB exceeds max {max_mb:.2f} MB")

    with zipfile.ZipFile(pptx_path, "r") as zf:
        bad_member = zf.testzip()
        if bad_member is not None:
            errors.append(f"corrupt ZIP member: {bad_member}")

        names = set(zf.namelist())
        if "[Content_Types].xml" not in names:
            errors.append("missing [Content_Types].xml")
        else:
            try:
                ct_root = etree.fromstring(zf.read("[Content_Types].xml"))
                for ov in ct_root.findall("ct:Override", NS):
                    pname = ov.get("PartName", "").lstrip("/")
                    if pname and pname not in names:
                        errors.append(f"[Content_Types].xml references missing part: /{pname}")
            except etree.XMLSyntaxError as exc:
                errors.append(f"invalid [Content_Types].xml: {exc}")

        for rels_name in sorted(n for n in names if n.endswith(".rels")):
            try:
                rroot = etree.fromstring(zf.read(rels_name))
            except etree.XMLSyntaxError as exc:
                errors.append(f"invalid rels XML {rels_name}: {exc}")
                continue
            for rel in rroot.findall("rel:Relationship", NS):
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target", "")
                if not target:
                    continue
                resolved = _resolve_rel_target(rels_name, target)
                if resolved not in names:
                    errors.append(f"dangling relationship in {rels_name}: {target} -> {resolved}")

        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        sld_ids = pres.findall("p:sldIdLst/p:sldId", NS)
        all_xml_slide_parts = sorted(
            (n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")),
            key=lambda s: int(s.rsplit("slide", 1)[1].split(".", 1)[0]),
        )
        pres_rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        rid_to_target = {
            rel.get("Id", ""): _resolve_rel_target("ppt/_rels/presentation.xml.rels", rel.get("Target", ""))
            for rel in pres_rels.findall("rel:Relationship", NS)
            if rel.get("TargetMode") != "External"
        }
        ordered_slide_parts = [
            rid_to_target[s.get(f"{{{NS['r']}}}id", "")]
            for s in sld_ids
            if rid_to_target.get(s.get(f"{{{NS['r']}}}id", "")) in names
        ]
        if len(ordered_slide_parts) != len(sld_ids) or set(ordered_slide_parts) != set(all_xml_slide_parts):
            errors.append(
                f"presentation sldIdLst targets ({len(ordered_slide_parts)}) != ppt/slides/*.xml ({len(all_xml_slide_parts)})"
            )
        slide_parts = ordered_slide_parts if len(ordered_slide_parts) == len(all_xml_slide_parts) else all_xml_slide_parts

        notes_parts = [n for n in names if n.startswith("ppt/notesSlides/notesSlide") and n.endswith(".xml")]
        if len(notes_parts) != len(slide_parts):
            errors.append(f"notesSlide count ({len(notes_parts)}) != slide count ({len(slide_parts)})")

        table_count = 0
        pic_count = 0
        mismatched_fonts: list[str] = []
        observed_faces: set[str] = set()
        for sp in slide_parts:
            sroot = etree.fromstring(zf.read(sp))
            table_count += len(sroot.findall(".//a:tbl", NS))
            pic_count += len(sroot.findall(".//p:pic", NS))
            for sp_el in sroot.findall(".//p:sp", NS):
                if sp_el.find("p:nvSpPr/p:nvPr/p:ph", NS) is not None:
                    ph_text = "".join((t.text or "") for t in sp_el.findall(".//a:t", NS)).strip()
                    if not ph_text:
                        errors.append(f"{sp}: empty placeholder <p:ph> would render 'Click to add...' prompt in PowerPoint")
            for r in sroot.findall(".//a:r", NS):
                t_el = r.find("a:t", NS)
                if t_el is None or not (t_el.text or "").strip():
                    continue
                rPr = r.find("a:rPr", NS)
                if rPr is None:
                    continue
                lat = rPr.find("a:latin", NS)
                ea = rPr.find("a:ea", NS)
                l_face = lat.get("typeface") if lat is not None else None
                e_face = ea.get("typeface") if ea is not None else None
                if l_face:
                    observed_faces.add(l_face)
                if l_face and e_face and not l_face.startswith("+") and l_face != e_face:
                    mismatched_fonts.append(f"{sp}: latin={l_face!r} != ea={e_face!r} on '{(t_el.text or '')[:16]}'")

        if mismatched_fonts:
            errors.append(f"found {len(mismatched_fonts)} latin/ea font mismatches (first: {mismatched_fonts[0]})")

        if expected_font and not any(expected_font in f for f in observed_faces):
            errors.append(f"expected font {expected_font!r} not observed in slide runs: {sorted(observed_faces)}")

        if spec_path is not None and spec_path.is_file():
            spec = json.loads(spec_path.read_text(encoding="utf-8"))
            slides = spec.get("slides") or ()
            if len(slide_parts) != len(slides):
                errors.append(f"slide count {len(slide_parts)} != spec slides {len(slides)}")
            expected_tables = sum(
                1 for s in slides
                if (isinstance(s.get("table"), dict) and s["table"].get("rows"))
            )
            if table_count < expected_tables:
                errors.append(f"native <a:tbl> count {table_count} < expected spec tables {expected_tables}")
            expected_figures = sum(
                (1 if isinstance((s.get("left") or {}).get("figure"), dict) else 0)
                + (1 if isinstance((s.get("right") or {}).get("figure"), dict) else 0)
                + sum(1 for c in (s.get("columns") or ()) if isinstance(c, dict) and isinstance(c.get("figure"), dict))
                for s in slides
            )
            if pic_count < expected_figures:
                errors.append(f"embedded <p:pic> count {pic_count} < expected spec figures {expected_figures}")

    return {
        "ok": len(errors) == 0,
        "file": str(pptx_path),
        "bytes": size_bytes,
        "size_mb": round(size_mb, 3),
        "slides": len(slide_parts) if pptx_path.is_file() else 0,
        "notes": len(notes_parts) if pptx_path.is_file() else 0,
        "native_tables": table_count if pptx_path.is_file() else 0,
        "embedded_pictures": pic_count if pptx_path.is_file() else 0,
        "observed_faces": sorted(observed_faces) if pptx_path.is_file() else [],
        "errors": errors,
        "warnings": warnings,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Verify OOXML integrity, native tables, and font parity of .pptx.")
    parser.add_argument("pptx", type=Path, help="Path to output .pptx")
    parser.add_argument("--spec", type=Path, default=None, help="Optional deck_spec.json to cross-check counts")
    parser.add_argument("--max-mb", type=float, default=12.0, help="Maximum allowed PPTX size in MB")
    parser.add_argument("--expected-font", default=None, help="Require this typeface substring to appear")
    args = parser.parse_args(argv)

    rep = verify_pptx(args.pptx, spec_path=args.spec, max_mb=args.max_mb, expected_font=args.expected_font)
    print(json.dumps(rep, ensure_ascii=False, indent=2))
    return 0 if rep["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
