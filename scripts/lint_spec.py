#!/usr/bin/env python3
"""Deterministic schema, table-geometry, density, and layout-rotation linter for deck_spec.json."""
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
ALLOWED_TONES = {"blue", "navy", "green", "amber", "slate"}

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


def _visible_len(text: str) -> int:
    """Count visible non-whitespace characters."""
    return len(re.sub(r"\s+", "", text))


def _is_nonempty_str(val: object) -> bool:
    return isinstance(val, str) and bool(val.strip())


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


def _check_tones(obj, loc: str, errors: list[str]) -> None:
    """Validate that every non-null `tone` field belongs to ALLOWED_TONES."""
    if isinstance(obj, list):
        for idx, item in enumerate(obj):
            _check_tones(item, f"{loc}[{idx}]", errors)
    elif isinstance(obj, dict):
        for k, v in obj.items():
            if k == "tone" and v is not None:
                if not isinstance(v, str) or v not in ALLOWED_TONES:
                    errors.append(f"{loc}.tone: unsupported tone {v!r} (allowed: {sorted(ALLOWED_TONES)})")
            else:
                _check_tones(v, f"{loc}.{k}", errors)


def _check_table(tbl: object, loc: str, errors: list[str]) -> None:
    """Validate header/row rectangularity, column weights, and highlight row bounds."""
    if not isinstance(tbl, dict):
        errors.append(f"{loc}: table must be an object")
        return

    headers = tbl.get("headers")
    if not isinstance(headers, list) or not headers or not all(_is_nonempty_str(h) for h in headers):
        errors.append(f"{loc}.headers: must be a non-empty list of non-empty strings")
        return
    n_cols = len(headers)

    rows = tbl.get("rows")
    if not isinstance(rows, list) or not rows:
        errors.append(f"{loc}.rows: must be a non-empty list of rows")
        return
    for ri, row in enumerate(rows):
        if not isinstance(row, list) or len(row) != n_cols:
            got = len(row) if isinstance(row, list) else type(row).__name__
            errors.append(f"{loc}.rows[{ri}]: expected {n_cols} columns to match headers, got {got}")

    col_weights = tbl.get("col_weights")
    if col_weights is not None:
        valid_weights = (
            isinstance(col_weights, list)
            and len(col_weights) == n_cols
            and all(isinstance(w, (int, float)) and not isinstance(w, bool) and w > 0 for w in col_weights)
        )
        if not valid_weights:
            errors.append(f"{loc}.col_weights: must be a list of {n_cols} positive numbers")

    highlight_rows = tbl.get("highlight_rows")
    if highlight_rows is not None:
        if not isinstance(highlight_rows, list) or any(
            not isinstance(r, int) or isinstance(r, bool) or r < 0 or r >= len(rows)
            for r in highlight_rows
        ):
            errors.append(f"{loc}.highlight_rows: row indices must be integers in 0..{len(rows) - 1}")


def _check_layout_fields(slide: dict, layout: str, loc: str, errors: list[str]) -> None:
    """Validate required fields, cardinality bounds, and table geometry for each layout."""
    if layout == "toc":
        items = slide.get("items")
        if not isinstance(items, list) or not (1 <= len(items) <= 8) or not all(_is_nonempty_str(x) for x in items):
            errors.append(f"{loc}.items: toc requires 1..8 non-empty strings")
        return

    if layout == "metrics_evolution":
        kpis = slide.get("kpis")
        if not isinstance(kpis, list) or not (1 <= len(kpis) <= 4):
            errors.append(f"{loc}.kpis: metrics_evolution requires 1..4 KPI objects")
        else:
            for ki, kpi in enumerate(kpis):
                if not isinstance(kpi, dict) or not _is_nonempty_str(kpi.get("value")) or not _is_nonempty_str(kpi.get("label")):
                    errors.append(f"{loc}.kpis[{ki}]: requires non-empty 'value' and 'label'")

        _check_table(slide.get("table"), f"{loc}.table", errors)

        summary = slide.get("summary")
        if not isinstance(summary, dict):
            errors.append(f"{loc}.summary: must be an object")
        else:
            s_items = summary.get("items")
            if not isinstance(s_items, list) or not (1 <= len(s_items) <= 4):
                errors.append(f"{loc}.summary.items: requires 1..4 items")
            else:
                for si, item in enumerate(s_items):
                    if isinstance(item, str):
                        if not item.strip():
                            errors.append(f"{loc}.summary.items[{si}]: item must be non-empty")
                    elif isinstance(item, dict):
                        if not (_is_nonempty_str(item.get("heading")) or _is_nonempty_str(item.get("text"))):
                            errors.append(f"{loc}.summary.items[{si}]: requires 'heading' or 'text'")
                    else:
                        errors.append(f"{loc}.summary.items[{si}]: must be string or object")
        return

    if layout == "data_table":
        _check_table(slide.get("table"), f"{loc}.table", errors)
        cards = slide.get("cards")
        if cards is not None:
            if not isinstance(cards, list) or len(cards) > 2:
                errors.append(f"{loc}.cards: data_table supports 0..2 summary cards")
            else:
                for ci, card in enumerate(cards):
                    bullets = card.get("bullets") if isinstance(card, dict) else None
                    if (
                        not isinstance(card, dict)
                        or not _is_nonempty_str(card.get("title"))
                        or not isinstance(bullets, list)
                        or not bullets
                        or not all(_is_nonempty_str(b) for b in bullets)
                    ):
                        errors.append(f"{loc}.cards[{ci}]: requires non-empty 'title' and 'bullets'")
        return

    if layout == "pipeline_flow":
        steps = slide.get("steps")
        if not isinstance(steps, list) or not (2 <= len(steps) <= 5):
            errors.append(f"{loc}.steps: pipeline_flow requires 2..5 step objects")
        else:
            for si, st in enumerate(steps):
                if not isinstance(st, dict) or not _is_nonempty_str(st.get("title")):
                    errors.append(f"{loc}.steps[{si}]: requires non-empty 'title'")
        cards = slide.get("cards")
        if cards is not None:
            if not isinstance(cards, list) or len(cards) > 3:
                errors.append(f"{loc}.cards: pipeline_flow supports 0..3 explanation cards")
            else:
                for ci, card in enumerate(cards):
                    if not isinstance(card, dict) or not _is_nonempty_str(card.get("title")) or not _is_nonempty_str(card.get("body")):
                        errors.append(f"{loc}.cards[{ci}]: requires non-empty 'title' and 'body'")
        return

    if layout == "case_walkthrough":
        left = slide.get("left")
        right = slide.get("right")
        if not isinstance(left, dict) or not isinstance(right, dict):
            errors.append(f"{loc}: case_walkthrough requires both 'left' and 'right' objects")
            return
        left_code = left.get("code")
        right_code = right.get("code")
        if left_code is not None and not isinstance(left_code, list):
            errors.append(f"{loc}.left.code: must be a list of strings")
        if right_code is not None and not isinstance(right_code, list):
            errors.append(f"{loc}.right.code: must be a list of strings")
        if left_code and right_code:
            errors.append(f"{loc}: at most 1 code block allowed per case_walkthrough slide")
        code = (left_code if isinstance(left_code, list) else []) or (right_code if isinstance(right_code, list) else [])
        if len(code) > MAX_CODE_LINES:
            errors.append(f"{loc}.code: {len(code)} lines exceeds cap {MAX_CODE_LINES}")
        for li, line in enumerate(code):
            if len(str(line)) > MAX_CODE_LINE_LEN:
                errors.append(f"{loc}.code[{li}]: {len(str(line))} chars exceeds {MAX_CODE_LINE_LEN}")

        trace = slide.get("trace_steps")
        if trace is not None:
            if not isinstance(trace, list) or len(trace) > 5 or not all(isinstance(t, dict) for t in trace):
                errors.append(f"{loc}.trace_steps: must be a list of 0..5 step objects")
        return

    if layout == "stage_funnel":
        stages = slide.get("stages")
        if not isinstance(stages, list) or not (2 <= len(stages) <= 5):
            errors.append(f"{loc}.stages: stage_funnel requires 2..5 stage objects")
        else:
            for si, st in enumerate(stages):
                bullets = st.get("bullets") if isinstance(st, dict) else None
                if (
                    not isinstance(st, dict)
                    or not _is_nonempty_str(st.get("label"))
                    or not isinstance(bullets, list)
                    or not bullets
                    or not all(_is_nonempty_str(b) for b in bullets)
                ):
                    errors.append(f"{loc}.stages[{si}]: requires non-empty 'label' and 'bullets'")
        return

    if layout == "column_attribution":
        cols = slide.get("columns")
        if not isinstance(cols, list) or not (2 <= len(cols) <= 4):
            errors.append(f"{loc}.columns: column_attribution requires 2..4 column objects")
        else:
            for ci, col in enumerate(cols):
                if not isinstance(col, dict) or not _is_nonempty_str(col.get("title")) or not _is_nonempty_str(col.get("body")):
                    errors.append(f"{loc}.columns[{ci}]: requires non-empty 'title' and 'body'")
        return

    if layout == "roadmap_checklist":
        mode = slide.get("mode") or ("checklists" if slide.get("sections") else "cards")
        if mode not in {"cards", "checklists"}:
            errors.append(f"{loc}.mode: unsupported roadmap_checklist mode {mode!r}")
            return
        if mode == "checklists":
            sections = slide.get("sections")
            if not isinstance(sections, list) or not (1 <= len(sections) <= 2):
                errors.append(f"{loc}.sections: checklists mode requires 1..2 section objects")
            else:
                for si, sec in enumerate(sections):
                    items = sec.get("items") if isinstance(sec, dict) else None
                    if not isinstance(sec, dict) or not isinstance(items, list) or not items:
                        errors.append(f"{loc}.sections[{si}].items: requires non-empty list of items")
        else:
            cards = slide.get("cards")
            if not isinstance(cards, list) or not (1 <= len(cards) <= 4):
                errors.append(f"{loc}.cards: cards mode requires 1..4 card objects")
            else:
                for ci, card in enumerate(cards):
                    if not isinstance(card, dict) or not _is_nonempty_str(card.get("title")) or not _is_nonempty_str(card.get("body")):
                        errors.append(f"{loc}.cards[{ci}]: requires non-empty 'title' and 'body'")


def _check_slide_structure(slide: dict, idx: int, errors: list[str]) -> None:
    loc = f"slide[{idx}]"
    layout = slide.get("layout")
    if layout not in ALL_LAYOUTS:
        errors.append(f"{loc}: unsupported layout {layout!r}")
        return

    _check_tones(slide, loc, errors)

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

    _check_layout_fields(slide, layout, loc, errors)

    if layout not in CONTENT_LAYOUTS:
        return

    skip = {"layout", "notes", "tone", "code", "mode", "highlight_rows", "col_weights", "dashed"}
    strings = _collect_strings(slide, skip_keys=skip)
    total_chars = sum(_visible_len(s) for _, s in strings)
    cap = DENSE_SLIDE_CHAR_CAP if layout in DENSE_DATA_LAYOUTS else DEFAULT_SLIDE_CHAR_CAP
    if total_chars > cap:
        errors.append(f"{loc} ({layout}): total visible text {total_chars} chars exceeds cap {cap}")

    for fpath, s in strings:
        if ".rows[" in fpath or fpath.startswith("table.headers"):
            if _visible_len(s) > CELL_CHAR_CAP:
                errors.append(f"{loc}.{fpath}: cell '{s}' ({_visible_len(s)} chars) > {CELL_CHAR_CAP}")
        elif fpath not in {"title", "takeaway"} and _visible_len(s) > ITEM_CHAR_CAP:
            errors.append(f"{loc}.{fpath}: item ({_visible_len(s)} chars) exceeds cap {ITEM_CHAR_CAP}")

    pill_count = 0
    if layout == "case_walkthrough":
        pill_count += int(bool((slide.get("left") or {}).get("badge")))
        pill_count += int(bool((slide.get("right") or {}).get("badge")))
    elif layout == "stage_funnel":
        stages = slide.get("stages")
        if isinstance(stages, list):
            pill_count += sum(1 for st in stages if isinstance(st, dict) and st.get("metric"))
    elif layout == "column_attribution":
        cols = slide.get("columns")
        if isinstance(cols, list):
            pill_count += sum(1 for col in cols if isinstance(col, dict) and col.get("pill"))
    elif layout == "roadmap_checklist" and slide.get("mode", "cards") == "cards":
        cards = slide.get("cards")
        if isinstance(cards, list):
            pill_count += sum(1 for c in cards if isinstance(c, dict) and c.get("status"))
    if pill_count > MAX_PILLS_PER_SLIDE:
        errors.append(f"{loc}: pill badge count {pill_count} exceeds cap {MAX_PILLS_PER_SLIDE}")


def lint_spec(spec: dict) -> dict:
    """Validate a parsed deck_spec dict and return `{ok, errors, warnings, stats}`."""
    errors: list[str] = []
    warnings: list[str] = []

    if not isinstance(spec, dict):
        return {"ok": False, "errors": ["spec root must be a JSON object"], "warnings": [], "stats": {}}

    meta = spec.get("meta")
    if not isinstance(meta, dict):
        return {"ok": False, "errors": ["missing 'meta' object"], "warnings": [], "stats": {}}

    for req in ("title", "short_title"):
        if not _is_nonempty_str(meta.get(req)):
            errors.append(f"meta.{req}: required non-empty string")

    glossary = meta.get("glossary")
    if glossary is not None:
        if not isinstance(glossary, dict) or not all(
            _is_nonempty_str(k) and _is_nonempty_str(v) for k, v in glossary.items()
        ):
            errors.append("meta.glossary: must be an object mapping non-empty strings to non-empty strings")

    qa = spec.get("qa")
    if qa is not None:
        if not isinstance(qa, list) or any(
            not isinstance(item, dict) or not _is_nonempty_str(item.get("question")) or not _is_nonempty_str(item.get("answer"))
            for item in qa
        ):
            errors.append("qa: must be a list of objects with non-empty 'question' and 'answer'")

    sources = spec.get("sources")
    if sources is not None:
        if not isinstance(sources, list) or not all(_is_nonempty_str(s) for s in sources):
            errors.append("sources: must be a list of non-empty strings")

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
            if prev_content_layout == layout:
                errors.append(f"slide[{idx}]: consecutive content slides cannot share layout '{layout}'")
            prev_content_layout = layout

        skip = {"layout", "notes", "tone", "code", "mode", "highlight_rows", "col_weights", "dashed"}
        strings = _collect_strings(slide, skip_keys=skip)
        notes = str(slide.get("notes") or "").strip()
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
    parser = argparse.ArgumentParser(description="Audit deck_spec.json against structural schema, density, and rotation gates.")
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
