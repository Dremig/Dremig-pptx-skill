#!/usr/bin/env python3
"""Deterministic narrative, jargon, density, and layout-variety linter for deck_spec.json."""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

CONTENT_LAYOUTS = {
    "metrics_evolution",
    "data_table",
    "pipeline_flow",
    "case_walkthrough",
    "stage_funnel",
    "column_attribution",
    "roadmap_checklist",
}
ALL_LAYOUTS = {"cover", "toc", "closing", *CONTENT_LAYOUTS}

DENSE_DATA_LAYOUTS = {"metrics_evolution", "data_table"}
DEFAULT_SLIDE_CHAR_CAP = 240
DENSE_SLIDE_CHAR_CAP = 320
TITLE_CHAR_CAP = 24
TAKEAWAY_CHAR_CAP = 56
ITEM_CHAR_CAP = 68
CELL_CHAR_CAP = 30
MAX_PILLS_PER_SLIDE = 5
MAX_CODE_LINES = 8
MAX_CODE_LINE_LEN = 66
MIN_CONTENT_NOTES_LEN = 25

UNCONDITIONAL_JARGON_PATTERNS = (
    ("stage_ref", re.compile(r"\bStage\s*0?\d+(?:\.\d+)?\b", re.IGNORECASE)),
    ("source_file_ext", re.compile(r"\b[a-zA-Z0-9_.-]+\.(?:py|sh|toml|json|jsonl|xml|yaml|yml)\b")),
    ("cli_flag", re.compile(r"(?:^|\s)--[a-zA-Z0-9][a-zA-Z0-9_-]*")),
    ("ops_noise", re.compile(r"(?:队列中|队列评测中|收尾中|进行中|HTTP\s*404|OOM|/dev/shm|pytest|单测通过)")),
)

MASKABLE_JARGON_PATTERNS = (
    ("alpha_code", re.compile(r"\b[A-Z]\d+(?:[–-][A-Z]?\d+)?\+?\b")),
    ("dot_phase", re.compile(r"\b[A-Z]\.\d+\b")),
    ("dash_code", re.compile(r"\b[A-Z]-[a-z0-9]\b")),
    ("snake_ident", re.compile(r"\b[a-z][a-z0-9]*(?:_[a-z0-9]+){1,}\b")),
)

AI_HYPE_BLACKLIST = (
    "全部落地",
    "全面落地",
    "落地闭环",
    "形成闭环",
    "完美闭环",
    "赋能",
    "一次物化",
    "高难突破",
    "显著提升",
    "显著区分",
    "大幅提升",
    "锐减",
    "迈向",
    "攻克",
    "抓手",
    "底座治理",
    "保驾护航",
    "告别无信息",
)
HYPE_PATTERN = re.compile("|".join(re.escape(w) for w in AI_HYPE_BLACKLIST))


def _visible_len(text: str) -> int:
    """Count visible non-whitespace characters."""
    return len(re.sub(r"\s+", "", text))


def _collect_strings(obj, *, skip_keys: set[str] = (), prefix: str = "") -> list[tuple[str, str]]:
    """Collect `(field_path, text)` pairs recursively, excluding specified keys."""
    out: list[tuple[str, str]] = []
    if isinstance(obj, str):
        if obj.strip():
            out.append((prefix, obj.strip()))
    elif isinstance(obj, list):
        for i, item in enumerate(obj):
            out.extend(_collect_strings(item, skip_keys=skip_keys, prefix=f"{prefix}[{i}]"))
    elif isinstance(obj, dict):
        for k, v in obj.items():
            if k in skip_keys:
                continue
            sub_prefix = f"{prefix}.{k}" if prefix else str(k)
            out.extend(_collect_strings(v, skip_keys=skip_keys, prefix=sub_prefix))
    return out


def _mask_allowed(text: str, allowed_terms: list[str]) -> str:
    masked = text
    for term in sorted(allowed_terms, key=len, reverse=True):
        if not term:
            continue
        # Never let allowed_terms disguise unconditional engineering codes/files/flags.
        if any(pat.search(term) for _, pat in UNCONDITIONAL_JARGON_PATTERNS):
            continue
        masked = masked.replace(term, " ")
    return masked


def _check_text_jargon_and_hype(
    text: str,
    *,
    location: str,
    allowed_terms: list[str],
    glossary: dict[str, str],
    errors: list[str],
) -> None:
    for kind, pat in UNCONDITIONAL_JARGON_PATTERNS:
        m = pat.search(text)
        if m:
            tok = m.group(0).strip()
            hint = f" (try '{glossary[tok]}')" if tok in glossary else ""
            errors.append(f"{location}: forbidden internal/ops term ({kind}) '{tok}'{hint}")

    masked = _mask_allowed(text, allowed_terms)
    for kind, pat in MASKABLE_JARGON_PATTERNS:
        m = pat.search(masked)
        if m:
            tok = m.group(0).strip()
            hint = f" -> '{glossary[tok]}'" if tok in glossary else ""
            errors.append(f"{location}: untranslated jargon ({kind}) '{tok}'{hint}")

    hm = HYPE_PATTERN.search(text)
    if hm:
        errors.append(f"{location}: banned hype phrase '{hm.group(0)}' (use concrete action + numbers)")


def _check_slide_structure(slide: dict, idx: int, errors: list[str]) -> None:
    loc = f"slide[{idx}]"
    layout = slide.get("layout")
    if layout not in ALL_LAYOUTS:
        errors.append(f"{loc}: unsupported layout {layout!r}")
        return

    title = str(slide.get("title") or "")
    if not title.strip():
        errors.append(f"{loc}: missing non-empty 'title'")
    elif layout in CONTENT_LAYOUTS and _visible_len(title) > TITLE_CHAR_CAP:
        errors.append(f"{loc}.title: {_visible_len(title)} chars exceeds cap {TITLE_CHAR_CAP}")

    takeaway = str(slide.get("takeaway") or "")
    if layout in CONTENT_LAYOUTS and takeaway and _visible_len(takeaway) > TAKEAWAY_CHAR_CAP:
        errors.append(f"{loc}.takeaway: {_visible_len(takeaway)} chars exceeds cap {TAKEAWAY_CHAR_CAP}")

    notes = str(slide.get("notes") or "").strip()
    if layout in CONTENT_LAYOUTS and _visible_len(notes) < MIN_CONTENT_NOTES_LEN:
        errors.append(f"{loc}.notes: speaker notes too short ({_visible_len(notes)} < {MIN_CONTENT_NOTES_LEN} chars)")
    elif not notes:
        errors.append(f"{loc}.notes: speaker notes must be non-empty")

    if layout not in CONTENT_LAYOUTS:
        return

    # Collect visible slide body prose (exclude layout, notes, tone, code, mode, highlight_rows, col_weights)
    skip = {"layout", "notes", "tone", "code", "mode", "highlight_rows", "col_weights", "dashed"}
    strings = _collect_strings(slide, skip_keys=skip)
    total_chars = sum(_visible_len(s) for _, s in strings)
    cap = DENSE_SLIDE_CHAR_CAP if layout in DENSE_DATA_LAYOUTS else DEFAULT_SLIDE_CHAR_CAP
    if total_chars > cap:
        errors.append(f"{loc} ({layout}): total visible text {total_chars} chars exceeds cap {cap}")

    # Item-level length caps
    for fpath, s in strings:
        if ".rows[" in fpath or fpath.startswith("table.headers"):
            if _visible_len(s) > CELL_CHAR_CAP:
                errors.append(f"{loc}.{fpath}: cell '{s}' ({_visible_len(s)} chars) > {CELL_CHAR_CAP}")
        elif fpath not in {"title", "takeaway"} and _visible_len(s) > ITEM_CHAR_CAP:
            errors.append(f"{loc}.{fpath}: item ({_visible_len(s)} chars) exceeds cap {ITEM_CHAR_CAP}")

    # Pill count cap
    pill_count = 0
    if layout == "case_walkthrough":
        pill_count += int(bool((slide.get("left") or {}).get("badge")))
        pill_count += int(bool((slide.get("right") or {}).get("badge")))
    elif layout == "stage_funnel":
        pill_count += sum(1 for st in (slide.get("stages") or ()) if st.get("metric"))
    elif layout == "column_attribution":
        pill_count += sum(1 for col in (slide.get("columns") or ()) if col.get("pill"))
    elif layout == "roadmap_checklist" and slide.get("mode", "cards") == "cards":
        pill_count += sum(1 for c in (slide.get("cards") or ()) if c.get("status"))
    if pill_count > MAX_PILLS_PER_SLIDE:
        errors.append(f"{loc}: pill badge count {pill_count} exceeds cap {MAX_PILLS_PER_SLIDE}")

    # Code block discipline
    if layout == "case_walkthrough":
        left_code = (slide.get("left") or {}).get("code") or []
        right_code = (slide.get("right") or {}).get("code") or []
        if left_code and right_code:
            errors.append(f"{loc}: at most 1 code block allowed per case_walkthrough slide")
        code = left_code or right_code
        if len(code) > MAX_CODE_LINES:
            errors.append(f"{loc}.code: {len(code)} lines exceeds cap {MAX_CODE_LINES}")
        for li, line in enumerate(code):
            if len(str(line)) > MAX_CODE_LINE_LEN:
                errors.append(f"{loc}.code[{li}]: {len(str(line))} chars exceeds {MAX_CODE_LINE_LEN}")


def lint_spec(spec: dict) -> dict:
    """Validate a parsed deck_spec dict and return `{ok, errors, warnings, stats}`."""
    errors: list[str] = []
    warnings: list[str] = []

    meta = spec.get("meta")
    if not isinstance(meta, dict):
        return {"ok": False, "errors": ["missing 'meta' object"], "warnings": [], "stats": {}}

    for req in ("title", "short_title"):
        if not str(meta.get(req) or "").strip():
            errors.append(f"meta.{req}: required non-empty string")
    glossary = meta.get("glossary_translations")
    if not isinstance(glossary, dict):
        errors.append("meta.glossary_translations: must be an object mapping internal terms to plain terms")
        glossary = {}
    allowed_terms = meta.get("allowed_terms")
    if not isinstance(allowed_terms, list) or not all(isinstance(x, str) for x in allowed_terms):
        errors.append("meta.allowed_terms: must be a list of strings")
        allowed_terms = []

    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append("slides: must be a non-empty list")
        return {"ok": False, "errors": errors, "warnings": warnings, "stats": {}}

    prev_content_layout: str | None = None
    slide_stats: list[dict] = []

    for idx, slide in enumerate(slides, 1):
        if not isinstance(slide, dict):
            errors.append(f"slide[{idx}]: must be an object")
            continue
        _check_slide_structure(slide, idx, errors)
        layout = slide.get("layout")
        if layout in CONTENT_LAYOUTS:
            if not glossary:
                errors.append(f"slide[{idx}]: meta.glossary_translations cannot be empty when content slides exist")
            if prev_content_layout == layout:
                errors.append(f"slide[{idx}]: consecutive content slides cannot share layout '{layout}'")
            prev_content_layout = layout

        skip = {"layout", "notes", "tone", "code", "mode", "highlight_rows", "col_weights", "dashed"}
        strings = _collect_strings(slide, skip_keys=skip)
        for fpath, s in strings:
            _check_text_jargon_and_hype(
                s,
                location=f"slide[{idx}].{fpath}",
                allowed_terms=allowed_terms,
                glossary=glossary,
                errors=errors,
            )
        notes = str(slide.get("notes") or "").strip()
        if notes:
            # Notes prohibit internal ops codes & hype too, though file names can appear in speaker backup only.
            hm = HYPE_PATTERN.search(notes)
            if hm:
                errors.append(f"slide[{idx}].notes: banned hype phrase '{hm.group(0)}'")

        slide_stats.append({
            "slide": idx,
            "layout": layout,
            "visible_chars": sum(_visible_len(s) for _, s in strings),
            "notes_chars": _visible_len(notes),
        })

    return {
        "ok": len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
        "stats": {"slide_count": len(slides), "slides": slide_stats},
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Audit deck_spec.json against narrative, jargon, and density gates.")
    parser.add_argument("spec_path", type=Path, help="Path to deck_spec.json")
    parser.add_argument("--json", action="store_true", help="Emit JSON report")
    args = parser.parse_args(argv)

    try:
        spec = json.loads(args.spec_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        print(f"[ERROR] Failed to read {args.spec_path}: {exc}", file=sys.stderr)
        return 1

    report = lint_spec(spec)
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        for row in report["stats"].get("slides", ()):
            print(f"  Slide {row['slide']:2d} [{row['layout']:18s}] visible={row['visible_chars']:3d} chars | notes={row['notes_chars']:3d} chars")
        if report["errors"]:
            print(f"\n[FAIL] {len(report['errors'])} gate violation(s):", file=sys.stderr)
            for err in report["errors"]:
                print(f"  - {err}", file=sys.stderr)
        else:
            print(f"\n[OK] All {report['stats'].get('slide_count', 0)} slides passed Gate 2 lint.")
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
