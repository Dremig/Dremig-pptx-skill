#!/usr/bin/env python3
"""Coordinate-free slide layout renderers for dremig-pptx."""
from __future__ import annotations

from pathlib import Path
from PIL import Image, ImageDraw
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from ooxml_helpers import (
    CANVAS_H_PX,
    CANVAS_W_PX,
    CONTENT_W,
    CONTENT_X,
    FontCache,
    ThemePalette,
    add_arrow_connector,
    add_box,
    add_oval,
    add_pill,
    add_styled_table,
    add_takeaway_banner,
    add_text_box,
    px,
    set_run_font,
    wrap_text_lines,
)
from render_figures import add_figure


def render_standalone_chrome(
    slide,
    *,
    title: str,
    short_title: str,
    page_num: int,
    theme: ThemePalette,
) -> None:
    """Draw a minimal header stripe, page title, and bottom-right page footer."""
    add_box(slide, 0, 0, CANVAS_W_PX, 94, fill=theme.header_bg, line=None, radius=None)
    add_box(slide, 36, 25, 8, 44, fill=theme.primary, line=None, radius=None)
    add_text_box(
        slide,
        56,
        18,
        1120,
        58,
        [{"text": title, "size": 25.0, "bold": True, "color": theme.primary}],
        theme,
        anchor=MSO_ANCHOR.MIDDLE,
    )
    add_text_box(
        slide,
        920,
        684,
        304,
        30,
        [{"text": f"{short_title}　{page_num:02d}", "size": 10.5, "bold": False, "color": theme.muted, "align": PP_ALIGN.RIGHT}],
        theme,
        anchor=MSO_ANCHOR.MIDDLE,
    )


def render_cover(slide, spec: dict, meta: dict, theme: ThemePalette) -> None:
    """Render a standalone clean dark-navy academic/engineering cover slide."""
    add_box(slide, 0, 0, CANVAS_W_PX, CANVAS_H_PX, fill=theme.navy, line=None, radius=None)
    add_box(slide, 0, 0, 22, CANVAS_H_PX, fill=theme.primary, line=None, radius=None)
    add_box(slide, 86, 412, 180, 4, fill=theme.primary, line=None, radius=None)
    title = str(spec.get("title") or meta.get("title") or "")
    subtitle = str(spec.get("subtitle") or meta.get("subtitle") or "")
    author = str(spec.get("author") or meta.get("author") or "")
    date = str(spec.get("date") or meta.get("date") or "")
    byline = " | ".join(part for part in (author, date) if part)
    add_text_box(
        slide,
        86,
        188,
        1100,
        110,
        [{"text": title, "size": 34.0, "bold": True, "color": "FFFFFF"}],
        theme,
        anchor=MSO_ANCHOR.BOTTOM,
    )
    if subtitle:
        add_text_box(
            slide,
            86,
            312,
            1060,
            64,
            [{"text": subtitle, "size": 19.0, "bold": False, "color": "DBEAFE"}],
            theme,
            anchor=MSO_ANCHOR.TOP,
        )
    if byline:
        add_text_box(
            slide,
            86,
            452,
            820,
            44,
            [{"text": byline, "size": 15.0, "bold": False, "color": "CBD5E1"}],
            theme,
        )


def render_toc(slide, spec: dict, meta: dict, theme: ThemePalette) -> None:
    """Render a clean numbered TOC slide."""
    add_box(slide, 0, 0, 380, CANVAS_H_PX, fill=theme.header_bg, line=None, radius=None)
    add_box(slide, 380, 0, 6, CANVAS_H_PX, fill=theme.primary, line=None, radius=None)
    add_text_box(
        slide,
        72,
        280,
        260,
        120,
        [
            {"text": str(spec.get("title") or "汇报目录"), "size": 30.0, "bold": True, "color": theme.navy},
            {"text": str(meta.get("short_title") or ""), "size": 14.0, "color": theme.muted, "space_before": 10},
        ],
        theme,
    )
    items = [str(x) for x in (spec.get("items") or ())]
    if not items:
        return
    step_h = min(84.0, 520.0 / max(1, len(items)))
    start_y = 360.0 - (len(items) * step_h) / 2.0
    for idx, label in enumerate(items, 1):
        y = start_y + (idx - 1) * step_h
        add_text_box(
            slide,
            460,
            y,
            90,
            step_h - 6,
            [{"text": f"{idx:02d}", "size": 30.0, "bold": True, "color": theme.primary}],
            theme,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        add_text_box(
            slide,
            560,
            y,
            640,
            step_h - 6,
            [{"text": label, "size": 21.0, "bold": True, "color": theme.ink}],
            theme,
            anchor=MSO_ANCHOR.MIDDLE,
        )


def render_closing(slide, spec: dict, meta: dict, theme: ThemePalette) -> None:
    add_box(slide, 0, 0, CANVAS_W_PX, CANVAS_H_PX, fill=theme.navy, line=None, radius=None)
    add_box(slide, 0, 0, 22, CANVAS_H_PX, fill=theme.primary, line=None, radius=None)
    add_text_box(
        slide,
        110,
        250,
        960,
        100,
        [{"text": str(spec.get("title") or "谢谢聆听"), "size": 42.0, "bold": True, "color": "FFFFFF"}],
        theme,
        anchor=MSO_ANCHOR.MIDDLE,
    )
    sub = str(spec.get("subtitle") or "")
    if sub:
        add_text_box(
            slide,
            110,
            365,
            960,
            50,
            [{"text": sub, "size": 18.0, "color": "CBD5E1"}],
            theme,
        )


def render_metrics_evolution(slide, spec: dict, theme: ThemePalette) -> None:
    add_takeaway_banner(slide, str(spec.get("takeaway") or ""), theme)
    y_top = 166.0 if spec.get("takeaway") else 118.0

    kpis = list(spec.get("kpis") or ())[:4]
    has_detail = any(bool(k.get("detail")) for k in kpis)
    kpi_h = 146.0 if has_detail else 112.0
    if kpis:
        gap = 20.0
        n = len(kpis)
        w = (CONTENT_W - gap * (n - 1)) / n
        for i, kpi in enumerate(kpis):
            x = CONTENT_X + i * (w + gap)
            fill, _bdr, acc = theme.tone(kpi.get("tone"))
            add_box(slide, x, y_top, w, kpi_h, fill=fill, line=None, radius=0.06)
            lines = [
                {"text": str(kpi.get("value", "")), "size": 28.0 if has_detail else 29.0, "bold": True, "color": acc},
                {"text": str(kpi.get("label", "")), "size": 14.0, "bold": True, "color": theme.ink, "space_before": 6 if has_detail else 7},
            ]
            if kpi.get("detail"):
                lines.append({"text": str(kpi["detail"]), "size": 12.5, "color": theme.muted, "space_before": 5})
            add_text_box(
                slide,
                x + 14,
                y_top + (12 if has_detail else 10),
                w - 28,
                kpi_h - (22 if has_detail else 20),
                lines,
                theme,
                anchor=MSO_ANCHOR.TOP if has_detail else MSO_ANCHOR.MIDDLE,
            )

    y_bot = y_top + ((kpi_h + 20.0) if kpis else 0.0)
    h_bot = 666.0 - y_bot
    tbl_spec = spec.get("table") or {}
    left_w = 640.0
    if tbl_spec.get("title"):
        add_text_box(
            slide,
            CONTENT_X,
            y_bot,
            left_w,
            28,
            [{"text": str(tbl_spec["title"]), "size": 15.0, "bold": True, "color": theme.navy}],
            theme,
        )
    tbl_y = y_bot + (32.0 if tbl_spec.get("title") else 0.0)
    tbl_h = h_bot - (32.0 if tbl_spec.get("title") else 0.0) - (28.0 if tbl_spec.get("footnote") else 0.0)
    if tbl_spec.get("headers") and tbl_spec.get("rows"):
        add_styled_table(
            slide,
            list(tbl_spec["headers"]),
            list(tbl_spec["rows"]),
            CONTENT_X,
            tbl_y,
            left_w,
            max(140.0, tbl_h),
            theme,
            col_weights=tbl_spec.get("col_weights"),
            highlight_rows=tbl_spec.get("highlight_rows"),
            font_size=12.5,
        )
    if tbl_spec.get("footnote"):
        add_text_box(
            slide,
            CONTENT_X,
            666.0 - 24.0,
            left_w,
            24.0,
            [{"text": str(tbl_spec["footnote"]), "size": 11.5, "color": theme.muted}],
            theme,
        )

    summary = spec.get("summary") or {}
    right_x = CONTENT_X + left_w + 24.0
    right_w = CONTENT_W - left_w - 24.0
    add_box(slide, right_x, y_bot, right_w, h_bot, fill="F8FAFC", line=theme.border, line_pt=1.0, radius=0.04)
    sum_lines: list[dict] = []
    if summary.get("title"):
        sum_lines.append({"text": str(summary["title"]), "size": 15.5, "bold": True, "color": theme.navy, "space_after": 6})
    for idx, item in enumerate(summary.get("items") or ()):
        if isinstance(item, str):
            sum_lines.append({"text": f"• {item}", "size": 13.5, "color": theme.ink, "space_before": 8})
        else:
            heading = str(item.get("heading") or "")
            body = str(item.get("text") or "")
            if heading:
                sum_lines.append({"text": f"■ {heading}", "size": 14.0, "bold": True, "color": theme.navy, "space_before": 10 if idx else 4})
            if body:
                sum_lines.append({"text": body, "size": 13.0, "color": theme.ink, "space_before": 3})
    add_text_box(slide, right_x + 18, y_bot + 14, right_w - 36, h_bot - 28, sum_lines, theme)


def render_data_table(slide, spec: dict, theme: ThemePalette) -> None:
    add_takeaway_banner(slide, str(spec.get("takeaway") or ""), theme)
    y_tbl = 168.0 if spec.get("takeaway") else 120.0
    tbl_spec = spec.get("table") or {}
    cards = list(spec.get("cards") or ())[:2]
    tbl_h = 310.0 if cards else 480.0

    if tbl_spec.get("headers") and tbl_spec.get("rows"):
        add_styled_table(
            slide,
            list(tbl_spec["headers"]),
            list(tbl_spec["rows"]),
            CONTENT_X,
            y_tbl,
            CONTENT_W,
            tbl_h,
            theme,
            col_weights=tbl_spec.get("col_weights"),
            highlight_rows=tbl_spec.get("highlight_rows"),
            font_size=13.0,
        )

    if cards:
        y_card = y_tbl + tbl_h + 22.0
        h_card = 666.0 - y_card
        gap = 24.0
        cw = (CONTENT_W - gap) / 2.0
        for i, card in enumerate(cards):
            cx = CONTENT_X + i * (cw + gap)
            fill, bdr, acc = theme.tone(card.get("tone"))
            add_box(slide, cx, y_card, cw, h_card, fill=fill, line=bdr, line_pt=1.0, radius=0.04)
            lines = [{"text": str(card.get("title") or ""), "size": 15.0, "bold": True, "color": acc}]
            for b in card.get("bullets") or ():
                lines.append({"text": f"• {b}", "size": 13.5, "color": theme.ink, "space_before": 7})
            add_text_box(slide, cx + 18, y_card + 14, cw - 36, h_card - 24, lines, theme)


def render_pipeline_flow(slide, spec: dict, theme: ThemePalette) -> None:
    add_takeaway_banner(slide, str(spec.get("takeaway") or ""), theme)
    y_flow = 178.0 if spec.get("takeaway") else 132.0
    steps = list(spec.get("steps") or ())[:5]
    n = max(1, len(steps))
    node_d = 72.0
    col_w = CONTENT_W / n

    for i, st in enumerate(steps):
        cx = CONTENT_X + i * col_w + col_w / 2.0
        fill, _bdr, acc = theme.tone(st.get("tone"))
        add_oval(slide, cx - node_d / 2.0, y_flow, node_d, fill=fill, line=acc, line_pt=1.8)
        add_text_box(
            slide,
            cx - node_d / 2.0,
            y_flow,
            node_d,
            node_d,
            [{"text": str(i + 1), "size": 22.0, "bold": True, "color": acc, "align": PP_ALIGN.CENTER}],
            theme,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        add_text_box(
            slide,
            CONTENT_X + i * col_w + 8,
            y_flow + node_d + 10,
            col_w - 16,
            78,
            [
                {"text": str(st.get("title") or ""), "size": 15.5, "bold": True, "color": theme.ink, "align": PP_ALIGN.CENTER},
                {"text": str(st.get("subtitle") or ""), "size": 13.0, "color": theme.muted, "align": PP_ALIGN.CENTER, "space_before": 4},
            ],
            theme,
        )
        if i < n - 1:
            x1 = cx + node_d / 2.0 + 10.0
            x2 = CONTENT_X + (i + 1) * col_w + col_w / 2.0 - node_d / 2.0 - 10.0
            add_arrow_connector(slide, x1, y_flow + node_d / 2.0, x2, y_flow + node_d / 2.0, theme.primary)

    if spec.get("feedback_note"):
        add_text_box(
            slide,
            CONTENT_X,
            y_flow + 174,
            CONTENT_W,
            28,
            [{"text": f"[反馈环] {spec['feedback_note']}", "size": 13.0, "bold": True, "color": "C2571A", "align": PP_ALIGN.CENTER}],
            theme,
        )

    cards = list(spec.get("cards") or ())[:3]
    if cards:
        y_cards = y_flow + (216.0 if spec.get("feedback_note") else 188.0)
        h_cards = 666.0 - y_cards
        gap = 22.0
        cw = (CONTENT_W - gap * (len(cards) - 1)) / len(cards)
        for i, card in enumerate(cards):
            cx = CONTENT_X + i * (cw + gap)
            fill, bdr, acc = theme.tone(card.get("tone"))
            dashed = bool(card.get("dashed", True))
            add_box(slide, cx, y_cards, cw, h_cards, fill="FFFFFF" if dashed else fill, line=bdr, line_pt=1.4, dashed=dashed, radius=0.05)
            lines = [
                {"text": str(card.get("title") or ""), "size": 16.0, "bold": True, "color": acc, "align": PP_ALIGN.CENTER},
                {"text": str(card.get("body") or ""), "size": 13.5, "color": theme.ink, "space_before": 10},
            ]
            add_text_box(slide, cx + 18, y_cards + 18, cw - 36, h_cards - 32, lines, theme)


def _estimate_bullets_height(bullets: list[str], box_w: float, size_pt: float) -> float:
    scratch = ImageDraw.Draw(Image.new("RGB", (4, 4)))
    font = FontCache().get(size_pt * (96.0 / 72.0))
    avail_w = max(20.0, box_w - 8.0)
    total_lines = sum(len(wrap_text_lines(scratch, f"• {b}", font, avail_w)) for b in bullets)
    line_h = size_pt * (96.0 / 72.0) * 1.24
    return total_lines * line_h + max(0, len(bullets) - 1) * 4.5 + 8.0


def _render_case_panel(
    slide,
    panel: dict,
    x: float,
    y_top: float,
    panel_w: float,
    h_main: float,
    theme: ThemePalette,
    default_tone: str,
    base_dir: Path | None,
) -> None:
    """Render one comparison panel in `case_walkthrough` with optional badge, bullets, figure/code, and callout."""
    add_box(slide, x, y_top, panel_w, h_main, fill="FFFFFF", line=theme.border, line_pt=1.2, radius=0.04)
    _, _, acc = theme.tone(panel.get("tone") or default_tone)
    y_cur = y_top + 14.0
    if panel.get("badge"):
        badge = str(panel["badge"])
        pill_w = min(panel_w - 32, max(200.0, len(badge) * 16.0 + 32.0))
        add_pill(slide, x + 16, y_cur, pill_w, 28, badge, theme, fill=acc, text_color="FFFFFF", size_pt=12.5)
        y_cur += 36.0

    callout = panel.get("callout")
    bottom_reserve = 92.0 if callout else 12.0
    bullets = list(panel.get("bullets") or ())
    if bullets:
        b_size = 13.0 if (panel.get("figure") or panel.get("code")) else 14.0
        b_lines = [{"text": f"• {b}", "size": b_size, "color": theme.ink, "space_before": 4 if i else 0} for i, b in enumerate(bullets)]
        if panel.get("figure") or panel.get("code"):
            b_h = _estimate_bullets_height([str(b) for b in bullets], panel_w - 32, b_size)
        else:
            b_h = max(60.0, y_top + h_main - bottom_reserve - y_cur)
        add_text_box(slide, x + 16, y_cur, panel_w - 32, b_h, b_lines, theme)
        y_cur += b_h + 6.0

    avail_h = y_top + h_main - bottom_reserve - y_cur
    if panel.get("figure") and avail_h > 40.0:
        add_figure(slide, panel["figure"], x + 16, y_cur, panel_w - 32, avail_h, theme, base_dir=base_dir)
    elif panel.get("code") and avail_h > 40.0:
        code_lines = []
        for ln in panel["code"]:
            s = str(ln)
            color = "15803D" if s.startswith("+") else ("C2571A" if s.startswith("-") else "334155")
            code_lines.append({"text": s, "size": 11.0, "bold": s.startswith(("+", "-")), "color": color, "mono": True, "space_before": 2})
        add_box(slide, x + 16, y_cur, panel_w - 32, avail_h, fill="F1F5F9", line="CBD5E1", line_pt=1.0, radius=0.04)
        add_text_box(slide, x + 24, y_cur + 8, panel_w - 48, max(60.0, avail_h - 14), code_lines, theme, line_spacing=1.12)

    if callout:
        c_fill, c_bdr, c_acc = theme.tone(callout.get("tone") or "amber")
        cy = y_top + h_main - 88.0
        add_box(slide, x + 16, cy, panel_w - 32, 76, fill=c_fill, line=c_bdr, line_pt=1.1, radius=0.05)
        add_text_box(
            slide,
            x + 26,
            cy + 6,
            panel_w - 52,
            64,
            [
                {"text": str(callout.get("title") or ""), "size": 13.5, "bold": True, "color": c_acc},
                {"text": str(callout.get("text") or ""), "size": 13.0, "color": theme.ink, "space_before": 3},
            ],
            theme,
        )


def render_case_walkthrough(slide, spec: dict, theme: ThemePalette, *, base_dir: Path | None = None) -> None:
    add_takeaway_banner(slide, str(spec.get("takeaway") or ""), theme)
    y_top = 166.0 if spec.get("takeaway") else 118.0
    trace = list(spec.get("trace_steps") or ())[:5]
    h_main = 328.0 if trace else 490.0

    left = spec.get("left") or {}
    right = spec.get("right") or {}
    show_arrow = bool(spec.get("flow_arrow", False))
    gap = 48.0 if show_arrow else 28.0
    panel_w = (CONTENT_W - gap) / 2.0
    right_x = CONTENT_X + panel_w + gap

    _render_case_panel(slide, left, CONTENT_X, y_top, panel_w, h_main, theme, "blue", base_dir)
    if show_arrow:
        add_arrow_connector(slide, CONTENT_X + panel_w + 8, y_top + h_main / 2.0, right_x - 8, y_top + h_main / 2.0, "C2571A", width_pt=2.2)
    _render_case_panel(slide, right, right_x, y_top, panel_w, h_main, theme, "green", base_dir)

    if trace:
        y_tr = y_top + h_main + 16.0
        h_tr = 666.0 - y_tr
        t_gap = 16.0
        tw = (CONTENT_W - t_gap * (len(trace) - 1)) / len(trace)
        for i, step in enumerate(trace):
            tx = CONTENT_X + i * (tw + t_gap)
            is_last = i == len(trace) - 1
            t_fill, _, t_acc = theme.tone("amber" if is_last else "blue")
            add_box(slide, tx, y_tr, tw, h_tr, fill=t_fill, line=None, radius=0.05)
            add_oval(slide, tx + 14, y_tr + 14, 26, fill=t_acc)
            add_text_box(slide, tx + 14, y_tr + 14, 26, 26, [{"text": str(i + 1), "size": 12.0, "bold": True, "color": "FFFFFF", "align": PP_ALIGN.CENTER}], theme, anchor=MSO_ANCHOR.MIDDLE, margin_x=0)
            add_text_box(slide, tx + 46, y_tr + 14, tw - 58, 26, [{"text": str(step.get("title") or ""), "size": 14.0, "bold": True, "color": t_acc}], theme, anchor=MSO_ANCHOR.MIDDLE)
            add_text_box(slide, tx + 14, y_tr + 46, tw - 28, h_tr - 54, [{"text": str(step.get("text") or ""), "size": 12.5, "color": theme.ink}], theme)


def render_stage_funnel(slide, spec: dict, theme: ThemePalette) -> None:
    add_takeaway_banner(slide, str(spec.get("takeaway") or ""), theme)
    y_top = 168.0 if spec.get("takeaway") else 120.0
    stages = list(spec.get("stages") or ())[:5]
    footer = spec.get("footer")
    h_col = (386.0 if footer else 486.0)
    gap = 16.0
    n = max(1, len(stages))
    cw = (CONTENT_W - gap * (n - 1)) / n

    for i, st in enumerate(stages):
        x = CONTENT_X + i * (cw + gap)
        fill, bdr, acc = theme.tone(st.get("tone"))
        add_box(slide, x, y_top, cw, h_col, fill=fill, line=bdr, line_pt=1.0, radius=0.05)
        add_oval(slide, x + 14, y_top + 16, 28, fill=acc)
        add_text_box(slide, x + 14, y_top + 16, 28, 28, [{"text": str(i + 1), "size": 13.0, "bold": True, "color": "FFFFFF", "align": PP_ALIGN.CENTER}], theme, anchor=MSO_ANCHOR.MIDDLE, margin_x=0)
        add_text_box(slide, x + 48, y_top + 16, cw - 60, 30, [{"text": str(st.get("label") or ""), "size": 15.0, "bold": True, "color": theme.ink}], theme, anchor=MSO_ANCHOR.MIDDLE)
        if st.get("metric"):
            add_pill(slide, x + 14, y_top + 56, cw - 28, 32, str(st["metric"]), theme, fill="FFFFFF", text_color=acc, size_pt=13.5)
        b_lines = [{"text": f"• {b}", "size": 13.5, "color": theme.ink, "space_before": 10 if bi else 0} for bi, b in enumerate(st.get("bullets") or ())]
        add_text_box(slide, x + 14, y_top + 104, cw - 28, h_col - 118, b_lines, theme)
        if i < n - 1:
            add_arrow_connector(slide, x + cw + 2, y_top + h_col / 2.0, x + cw + gap - 2, y_top + h_col / 2.0, theme.primary)

    if footer:
        yf = y_top + h_col + 18.0
        hf = 666.0 - yf
        f_fill, f_bdr, f_acc = theme.tone("amber")
        add_box(slide, CONTENT_X, yf, CONTENT_W, hf, fill=f_fill, line=f_bdr, line_pt=1.0, radius=0.05)
        add_box(slide, CONTENT_X, yf, 6, hf, fill=f_acc, line=None, radius=None)
        add_text_box(
            slide,
            CONTENT_X + 20,
            yf + 10,
            CONTENT_W - 36,
            hf - 20,
            [
                {"text": str(footer.get("title") or ""), "size": 14.5, "bold": True, "color": f_acc},
                {"text": str(footer.get("text") or ""), "size": 14.0, "color": theme.ink, "space_before": 4},
            ],
            theme,
            anchor=MSO_ANCHOR.MIDDLE,
        )


def render_column_attribution(slide, spec: dict, theme: ThemePalette, *, base_dir: Path | None = None) -> None:
    add_takeaway_banner(slide, str(spec.get("takeaway") or ""), theme)
    y_top = 172.0 if spec.get("takeaway") else 122.0
    h_col = 664.0 - y_top
    cols = list(spec.get("columns") or ())[:4]
    gap = 20.0
    n = max(1, len(cols))
    cw = (CONTENT_W - gap * (n - 1)) / n

    for i, col in enumerate(cols):
        x = CONTENT_X + i * (cw + gap)
        _fill, bdr, acc = theme.tone(col.get("tone"))
        add_box(slide, x, y_top, cw, h_col, fill="F8FAFC", line=bdr, line_pt=1.0, radius=0.05)
        add_box(slide, x, y_top, cw, 6, fill=acc, line=None, radius=None)
        if col.get("figure"):
            add_text_box(slide, x + 18, y_top + 16, cw - 36, 34, [{"text": str(col.get("title") or ""), "size": 16.0, "bold": True, "color": theme.navy}], theme)
            fig_h = 186.0
            add_figure(slide, col["figure"], x + 16, y_top + 54, cw - 32, fig_h, theme, base_dir=base_dir)
            text_y = y_top + 54 + fig_h + 10.0
            text_h = h_col - (54 + fig_h + 10.0) - (62.0 if col.get("pill") else 16.0)
            lines = [{"text": str(col.get("body") or ""), "size": 13.5, "color": theme.ink}]
            if col.get("evidence"):
                lines.append({"text": str(col["evidence"]), "size": 13.0, "color": theme.muted, "space_before": 8})
            add_text_box(slide, x + 18, text_y, cw - 36, max(60.0, text_h), lines, theme)
        else:
            lines = [
                {"text": str(col.get("title") or ""), "size": 16.5, "bold": True, "color": theme.navy},
                {"text": str(col.get("body") or ""), "size": 14.0, "color": theme.ink, "space_before": 14},
            ]
            if col.get("evidence"):
                lines.append({"text": str(col["evidence"]), "size": 13.5, "color": theme.muted, "space_before": 14})
            add_text_box(slide, x + 20, y_top + 22, cw - 40, h_col - 92, lines, theme)
        if col.get("pill"):
            add_pill(slide, x + 20, y_top + h_col - 56, cw - 40, 36, str(col["pill"]), theme, fill=acc, text_color="FFFFFF", size_pt=12.5)


def render_roadmap_checklist(slide, spec: dict, theme: ThemePalette) -> None:
    add_takeaway_banner(slide, str(spec.get("takeaway") or ""), theme)
    y_top = 172.0 if spec.get("takeaway") else 122.0
    mode = spec.get("mode") or ("checklists" if spec.get("sections") else "cards")

    if mode == "checklists":
        sections = list(spec.get("sections") or ())[:2]
        gap = 20.0
        total_h = 664.0 - y_top
        sec_h = (total_h - gap * (len(sections) - 1)) / max(1, len(sections))
        for si, sec in enumerate(sections):
            sy = y_top + si * (sec_h + gap)
            _f, bdr, acc = theme.tone(sec.get("tone") or ("blue" if si == 0 else "navy"))
            add_box(slide, CONTENT_X, sy, CONTENT_W, sec_h, fill="F8FAFC", line=bdr, line_pt=1.0, radius=0.04)
            add_box(slide, CONTENT_X, sy, 6, sec_h, fill=acc, line=None, radius=None)
            lines = [{"text": str(sec.get("title") or ""), "size": 16.0, "bold": True, "color": theme.navy}]
            for idx, item in enumerate(sec.get("items") or (), 1):
                if isinstance(item, str):
                    lines.append({"text": f"□ {idx}. {item}", "size": 14.0, "color": theme.ink, "space_before": 10})
                else:
                    lines.append({
                        "runs": [
                            {"text": f"□ {idx}. {item.get('label', '')}：", "size": 14.0, "bold": True, "color": acc},
                            {"text": str(item.get("text") or ""), "size": 14.0, "color": theme.ink},
                        ],
                        "space_before": 10,
                    })
            add_text_box(slide, CONTENT_X + 24, sy + 16, CONTENT_W - 44, sec_h - 30, lines, theme)
        return

    cards = list(spec.get("cards") or ())[:4]
    gap = 20.0
    n = max(1, len(cards))
    cw = (CONTENT_W - gap * (n - 1)) / n
    h_card = 664.0 - y_top
    for i, card in enumerate(cards):
        x = CONTENT_X + i * (cw + gap)
        fill, bdr, acc = theme.tone(card.get("tone"))
        dashed = bool(card.get("dashed", False))
        add_box(slide, x, y_top, cw, h_card, fill="FFFFFF" if dashed else fill, line=acc if dashed else bdr, line_pt=1.4 if dashed else 1.0, dashed=dashed, radius=0.05)
        add_oval(slide, x + 18, y_top + 22, 30, fill=acc)
        add_text_box(slide, x + 18, y_top + 22, 30, 30, [{"text": str(i + 1), "size": 14.0, "bold": True, "color": "FFFFFF", "align": PP_ALIGN.CENTER}], theme, anchor=MSO_ANCHOR.MIDDLE, margin_x=0)
        add_text_box(slide, x + 56, y_top + 14, cw - 70, 54, [{"text": str(card.get("title") or ""), "size": 15.0, "bold": True, "color": theme.navy}], theme, anchor=MSO_ANCHOR.MIDDLE)
        add_text_box(slide, x + 20, y_top + 78, cw - 40, h_card - 144, [{"text": str(card.get("body") or ""), "size": 14.0, "color": theme.ink}], theme)
        if card.get("status"):
            add_pill(slide, x + 20, y_top + h_card - 54, cw - 40, 34, str(card["status"]), theme, fill="FFFFFF", text_color=acc, size_pt=12.5)


CONTENT_RENDERERS = {
    "metrics_evolution": render_metrics_evolution,
    "data_table": render_data_table,
    "pipeline_flow": render_pipeline_flow,
    "case_walkthrough": render_case_walkthrough,
    "stage_funnel": render_stage_funnel,
    "column_attribution": render_column_attribution,
    "roadmap_checklist": render_roadmap_checklist,
}
