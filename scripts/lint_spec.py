#!/usr/bin/env python3
"""Deterministic schema, table-geometry, slot-bounds, and layout-rotation linter for deck_spec.json."""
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
ALLOWED_FIGURE_KINDS = {"code_diff", "bar_compare", "image"}
ALLOWED_DIFF_OPS = {" ", "+", "-", "!"}


def _visible_len(text: str) -> int:
    """Count visible non-whitespace characters (reported for observation only)."""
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
            if k in {"tone", "tag_tone"} and v is not None:
                if not isinstance(v, str) or v not in ALLOWED_TONES:
                    errors.append(f"{loc}.{k}: unsupported tone {v!r} (allowed: {sorted(ALLOWED_TONES)})")
            else:
                _check_tones(v, f"{loc}.{k}", errors)


def _check_figure(fig: object, loc: str, errors: list[str]) -> None:
    """Validate declarative figure objects (`code_diff`, `bar_compare`, `image`)."""
    if not isinstance(fig, dict):
        errors.append(f"{loc}: figure must be an object")
        return
    kind = fig.get("kind")
    if kind not in ALLOWED_FIGURE_KINDS:
        errors.append(f"{loc}.kind: unsupported figure kind {kind!r} (allowed: {sorted(ALLOWED_FIGURE_KINDS)})")
        return
    if kind == "code_diff":
        if not _is_nonempty_str(fig.get("file")):
            errors.append(f"{loc}.file: code_diff requires non-empty 'file'")
        hunks = fig.get("hunks")
        if not isinstance(hunks, list) or not (1 <= len(hunks) <= 4):
            errors.append(f"{loc}.hunks: code_diff requires 1..4 hunk objects")
            return
        for hi, hunk in enumerate(hunks):
            if not isinstance(hunk, dict):
                errors.append(f"{loc}.hunks[{hi}]: hunk must be an object")
                continue
            lines = hunk.get("lines")
            if not isinstance(lines, list) or not lines:
                errors.append(f"{loc}.hunks[{hi}].lines: requires a non-empty list of lines")
                continue
            for li, ln in enumerate(lines):
                if not isinstance(ln, dict) or not isinstance(ln.get("code"), str):
                    errors.append(f"{loc}.hunks[{hi}].lines[{li}]: requires string 'code'")
                    continue
                op = ln.get("op", " ")
                if op not in ALLOWED_DIFF_OPS:
                    errors.append(f"{loc}.hunks[{hi}].lines[{li}].op: unsupported diff op {op!r}")
    elif kind == "bar_compare":
        items = fig.get("items")
        if not isinstance(items, list) or not (2 <= len(items) <= 5):
            errors.append(f"{loc}.items: bar_compare requires 2..5 items")
            return
        max_val = fig.get("max_value")
        if max_val is not None and (isinstance(max_val, bool) or not isinstance(max_val, (int, float)) or max_val <= 0):
            errors.append(f"{loc}.max_value: must be a positive number")
        for ii, it in enumerate(items):
            val = it.get("value") if isinstance(it, dict) else None
            if (
                not isinstance(it, dict)
                or not _is_nonempty_str(it.get("label"))
                or not _is_nonempty_str(it.get("display"))
                or isinstance(val, bool)
                or not isinstance(val, (int, float))
                or val < 0
            ):
                errors.append(f"{loc}.items[{ii}]: requires non-empty 'label', 'display', and numeric 'value >= 0'")
    elif kind == "image":
        if not _is_nonempty_str(fig.get("path")):
            errors.append(f"{loc}.path: image figure requires non-empty 'path'")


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
    """Validate required fields, renderer slot bounds, and table geometry for each layout."""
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
        if left_code is not None and (not isinstance(left_code, list) or not all(isinstance(x, str) for x in left_code)):
            errors.append(f"{loc}.left.code: must be a list of strings")
        if right_code is not None and (not isinstance(right_code, list) or not all(isinstance(x, str) for x in right_code)):
            errors.append(f"{loc}.right.code: must be a list of strings")
        if left_code and right_code:
            errors.append(f"{loc}: at most 1 code block allowed per case_walkthrough slide")
        for side_name, side_obj in (("left", left), ("right", right)):
            if side_obj.get("figure") is not None:
                if side_obj.get("code"):
                    errors.append(f"{loc}.{side_name}: cannot specify both 'code' and 'figure'")
                _check_figure(side_obj["figure"], f"{loc}.{side_name}.figure", errors)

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
                elif col.get("figure") is not None:
                    _check_figure(col["figure"], f"{loc}.columns[{ci}].figure", errors)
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

    if not _is_nonempty_str(slide.get("title")):
        errors.append(f"{loc}: missing non-empty 'title'")
    if not _is_nonempty_str(slide.get("notes")):
        errors.append(f"{loc}.notes: speaker notes must be non-empty")

    _check_layout_fields(slide, layout, loc, errors)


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

        skip = {"layout", "notes", "tone", "tag_tone", "code", "figure", "mode", "highlight_rows", "col_weights", "dashed", "flow_arrow"}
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
    parser = argparse.ArgumentParser(description="Audit deck_spec.json against structural schema, table geometry, and layout rotation.")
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
            print(f"\n[OK] All {report['stats'].get('slide_count', 0)} slides passed Gate 2 structural lint.")
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
