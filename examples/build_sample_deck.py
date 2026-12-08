#!/usr/bin/env python3
"""Generic 10-slide showcase deck (Distributed KV Store Tail-Latency Governance) using DeckBuilder."""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

SKILL_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = SKILL_ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from pptx.enum.text import PP_ALIGN  # noqa: E402
from deck_builder import DeckBuilder  # noqa: E402


def build_sample_deck(
    out_pptx: Path,
    *,
    template_path: Path | None = None,
    theme: str = "academic-blue",
    notes_out: Path | None = None,
) -> dict:
    """Build a 10-slide distributed KV-store technical review deck and synchronized speaker notes."""
    builder = DeckBuilder(
        title="分布式键值存储与多级 NVMe 缓存长尾延迟治理",
        subtitle="存储内核架构季度技术复盘（示例数据集）",
        author="基础设施架构组",
        date="2026.Q4",
        short_title="存储延迟治理复盘",
        template_path=template_path,
        theme=theme,
        glossary={
            "Sharded Hash": "按 64 个物理分片隔离热键锁域的分桶哈希表",
            "Read-Through Bypass": "热值未命中内存时直接下穿至异步 NVMe 预取队列",
            "Tiered Compaction": "按冷热层级错峰限流的后台日志合并策略",
            "P99.9 Latency": "99.9% 线上的最高响应延迟阈值",
        },
        base_dir=Path(__file__).resolve().parent,
    )

    builder.add_cover(
        notes="各位同事好，今天汇报分布式键值存储系统本季度治理百万级并发下 P99.9 长尾延迟的架构调整、压测对照与下季度规划。"
    )

    builder.add_toc(
        [
            "阶段总览：全链路 P99.9 从 84 ms 降至 14 ms",
            "分集群基线：四类线上业务接入与去重",
            "核心架构：无锁分片与后台限流协同闭环",
            "源码解剖：消除全局读锁与大页跨区拷贝",
            "灰度防线：压测对比、抖动阻断与回滚门禁",
            "成本收益、多维度评估与下季度落地计划",
        ],
        notes="汇报共六部分，先总览关键指标跃升，再逐层展开无锁分片、源码改造细节与灰度门禁验证结果。",
    )

    # Slide 3: KPI strip + native table + snug stacked takeaways
    s3 = builder.add_content_slide(
        "全局分片与错峰合并使 P99.9 延迟下降 83.3%",
        takeaway="混合读写压测下：全量 P99.9 从 !!84.2 ms!! 压降至 !!14.1 ms!!，吞吐从 **680K** 升至 !!1.42M QPS!!",
        notes="第一页总览全局收益。上季度遗留的全局桶锁争用、压缩抢占带宽和盲目扩容调参问题已在本季度全部收口。",
    )
    s3.kpi_strip(
        s3.body_x, 152, s3.body_w, 72,
        [
            {"value": "4 套核心集群", "label": "跨区线上接入规模", "tone": "navy"},
            {"value": "84.2 → 14.1 ms", "label": "混写 P99.9 尾延迟", "tone": "green"},
            {"value": "680K → 1.42M", "label": "峰值稳态读写吞吐", "tone": "blue"},
            {"value": "-38.4% CPU", "label": "单节点核时开销", "tone": "amber"},
        ],
    )
    _, _, tbl_body = s3.header_card(s3.body_x, 236, 704, 428, "上季度三项遗留瓶颈与本季度实测对照", tone="navy", body_fill="FFFFFF", pad=8)
    s3.table(
        ["历史瓶颈", "本季度改造做法", "压测实测效果"],
        [
            ["全局只读锁阻塞热键扩容", "拆分为 **64 路独立分片桶**与版本戳", "锁等待占比从 41% 降至 !!3.2%!!"],
            ["后台压缩抢占读请求带宽", "按 P99 反馈动态调节 `≤ 48 MB/s`", "毛刺峰谷由 84 ms 稳至 !!14 ms!!"],
            ["多区冷数据重复加载", "启用索引缓存复用与增量水位预取", "跨节点读放大下降 !!54%!!"],
            ["缺少灰度熔断基线", "上线四重只读对照与自动秒级回切", "已拦截 !!2 起!!驱动回归抖动"],
        ],
        tbl_body[0], tbl_body[1], tbl_body[2], tbl_body[3],
        col_weights=[1.15, 1.35, 1.30],
        highlight_rows=[0, 1],
        font_size=11.0,
    )
    _, _, right_body = s3.header_card(s3.body_x + 720, 236, 448, 428, "核心判断与下阶段关注点", tone="blue", body_fill="F6F9FE")
    s3.stacked_steps(
        right_body,
        [
            {"title": "瓶颈已由锁竞争转为介质吞吐", "desc": "分片无锁化后 **CPU 锁自旋基本归零**，P99.9 !!14.1 ms!! 受限于磁盘队列深度。", "tone": "green"},
            {"title": "动态限流显著优于静态配额", "desc": "静态配额在写入突增时积压队列，按延迟余量实时让行才可保持平稳。"},
            {"title": "跨可用区强一致读尚在灰度", "desc": "多区线性读模式目前放量 !!25%!!，下季度完成全量双活压力校验。", "tone": "amber"},
        ],
        align=PP_ALIGN.LEFT,
        pad_x=12,
    )

    # Slide 4: Multi-cluster inventory table + connected workflow summary
    s4 = builder.add_content_slide(
        "四类业务集群按延迟灵敏度分层接入无锁引擎",
        takeaway="高并发读写集群全部启用 **64 分片路由**，在混合压力下将尾延迟稳定收口至 !!15 ms!! 以内",
        notes="第二页给出四类业务集群的分表账本。订单缓存与风控特征库是高频热键场景，启用分片与预取后收益最大。",
    )
    s4.table(
        ["业务集群", "节点规模", "改造前 P99.9", "优化策略", "改造后 P99.9", "稳态收益说明"],
        [
            ["kvstore-shard（订单态）", "48 节点", "!!84.2 ms!!", "64 路分片 + 零拷贝", "**14.1 ms**", "热键突增 3x 仍无锁等待"],
            ["feature-cache（风控）", "64 节点", "!!61.5 ms!!", "预取水位 + 错峰合并", "**12.8 ms**", "批读穿透率从 18% 降至 4%"],
            ["session-pool（会话）", "32 节点", "!!39.0 ms!!", "短租约内存环形队列", "**9.6 ms**", "淘汰风暴期内存碎片减少 46%"],
            ["cold-archive（归档）", "24 节点", "52.4 ms", "索引复用 + 异步压缩", "21.0 ms", "低频冷读为主，带宽让行高频集群"],
        ],
        s4.body_x, 154, s4.body_w, 294,
        col_weights=[1.35, 0.72, 0.90, 1.28, 0.90, 1.85],
        highlight_cols={2: "rose", 4: "green"},
        font_size=11.0,
    )
    box_y, box_h, card_w, arr_w = 466, 200, 356, 32
    specs_s4 = [
        ("① 分片键隔离热键域", "navy", "哈希掩码 `&63` 将单桶竞争拆散\n跨分片仅在元信息变更时短同步"),
        ("② 元信息缓存跨集群复用", "blue", "一次构建目录树热图可服务同类簇\n冷启动预热耗时由 !!18 分!! 缩至 **3 分**"),
        ("③ 合并流控与前端延迟解耦", "green", "后台磁盘带宽让位于实时点查读\n避免周期合并触发 P99.9 雪崩"),
    ]
    for i, (ttl, tn, desc) in enumerate(specs_s4):
        cx = s4.body_x + i * (card_w + arr_w + 18)
        _, _, b_rect = s4.header_card(cx, box_y, card_w, box_h, ttl, tone=tn)
        s4.stacked_steps(b_rect, [{"title": desc.split("\n")[0], "desc": desc.split("\n")[1]}], align=PP_ALIGN.CENTER)
        if i < 2:
            s4.block_arrow(cx + card_w + 9, box_y + box_h / 2 - 14, arr_w, 28, fill="93B4E8")

    # Slide 5: True 2D Swimlane + Feedback Loop Architecture Diagram
    s5 = builder.add_content_slide(
        "无锁查询路由与动态压缩流控双向反馈架构",
        takeaway="前端请求路径仅保留原子指针交换，同时根据**尾延迟余量**实时动态收放后台压缩带宽",
        notes="第三页画清整体架构闭环：左侧列出待解决的两个冲突，中间分前台读写与后台压缩两条并行流水线，底部黄色虚线反馈环每百毫秒根据延迟余量调节压缩上限。",
    )
    # Left Problem Column + Orth Bracket
    s5.rich_box(
        s5.body_x, 186, 212, 108,
        [{"text": "读热点锁冲突", "size": 13.0, "bold": True, "color": s5.theme.navy},
         {"text": "单全局锁阻塞扩容\n高并发自旋 !!41%!! 核时", "size": 10.8, "color": s5.theme.ink}],
        fill="FFFFFF", line="475569", line_pt=1.4, radius=0.07,
    )
    s5.rich_box(
        s5.body_x, 342, 212, 108,
        [{"text": "后台压缩带宽抢占", "size": 13.0, "bold": True, "color": s5.theme.navy},
         {"text": "静态限速无法应对\n突发写入积压与抖动", "size": 10.8, "color": s5.theme.ink}],
        fill="FFFFFF", line="475569", line_pt=1.4, radius=0.07,
    )
    s5.orth_arrow(268, 240, 290, 240, arrow_end=False, color="475569")
    s5.orth_arrow(268, 396, 290, 396, arrow_end=False, color="475569")
    s5.orth_arrow(290, 240, 290, 396, arrow_end=False, color="475569")
    s5.orth_arrow(290, 318, 314, 318, arrow_end=True, color="0339A6")

    # Center Swimlanes (foreground + background)
    lane1 = s5.swimlane(314, 156, 672, 148, "1. 前台请求无锁路由路径（P99.9 < 15 ms）", fill="F4F6FA", border="CBD5E1")
    nodes1 = [
        ("哈希路由分桶", "按 `hash&63` 隔离\n零跨核缓存行乒乓", "blue"),
        ("版本原子读取", "无锁 RCU 读视图\n消除读路径自旋等待", "navy"),
        ("异步 NVMe 预取", "仅冷键入环形队列\n不阻塞主干返回线程", "green"),
    ]
    nw1, ng1 = 196, 28
    for idx, (nt, nd, tn) in enumerate(nodes1):
        nx = lane1[0] + idx * (nw1 + ng1)
        t_fill, t_bdr, _ = s5.theme.tone(tn)
        s5.rich_box(nx, lane1[1] + 6, nw1, lane1[3] - 10, [{"text": nt, "size": 12.2, "bold": True}, {"text": nd, "size": 10.5, "color": s5.theme.muted}], fill="FFFFFF", line=t_bdr, line_pt=1.4)
        if idx < 2:
            s5.block_arrow(nx + nw1 + 4, lane1[1] + lane1[3] / 2 - 9, 20, 18, fill="93B4E8")

    lane2 = s5.swimlane(314, 322, 672, 152, "2. 后台压缩自适应流控闭环（不阻塞前台吞吐）", fill="F4F6FA", border="CBD5E1")
    nodes2 = [
        ("监控延迟余量", "每 `100 ms` 采集\n实时队列深度与余量", "slate"),
        ("令牌桶动态限速", "**余量充裕**升至 64M\n!!接近红线!!瞬降 8M", "rose"),
        ("分段增量合并", "冷热文件分离校验\n支持中断零代价续跑", "navy"),
    ]
    for idx, (nt, nd, tn) in enumerate(nodes2):
        nx = lane2[0] + idx * (nw1 + ng1)
        _, t_bdr, _ = s5.theme.tone(tn)
        s5.rich_box(nx, lane2[1] + 6, nw1, lane2[3] - 10, [{"text": nt, "size": 12.2, "bold": True}, {"text": nd, "size": 10.5, "color": s5.theme.muted}], fill="FFFFFF", line=t_bdr, line_pt=1.4)
        if idx < 2:
            s5.block_arrow(nx + nw1 + 4, lane2[1] + lane2[3] / 2 - 9, 20, 18, fill="93B4E8")

    # Orthogonal Feedback Loop below Lane 2
    s5.feedback_loop(
        x_from=876, y_from=474,
        x_to=412, y_to=474,
        y_rail=548,
        label="尾延迟余量反馈回流：实时统计读队列距 15 ms 阈值余量，自动下调后台压缩速率上限",
        label_w=640,
        badge_text="!",
    )

    # Right Deliverable Targets
    s5.orth_arrow(986, 230, 1012, 230, arrow_end=True, color="0339A6")
    s5.orth_arrow(986, 398, 1012, 398, arrow_end=True, color="0339A6")
    _, _, out1 = s5.header_card(1012, 156, 212, 148, "前台稳态目标", tone="navy", body_fill="FFFFFF", header_h=30, title_size=12.5)
    s5.stacked_steps(out1, [{"title": "P99.9 !!≤ 15 ms!!", "desc": "峰值 **1.42M QPS**\n无锁冲突毛刺"}], pad_x=6)
    _, _, out2 = s5.header_card(1012, 322, 212, 152, "后台资源边界", tone="green", body_fill="FFFFFF", header_h=30, title_size=12.5)
    s5.stacked_steps(out2, [{"title": "空间放大 ≤ **1.18x**", "desc": "压缩带宽自适应\n单盘 IO 利用率 !!< 65%!!"}], pad_x=6)

    s5.bottom_bar(
        s5.body_x, 616, s5.body_w, 50,
        "架构改造成效　锁争用核时 **41% → 3.2%**  |  混写 P99.9 !!84.2 ms → 14.1 ms!!  |  突发流量压缩零误伤退让 **100%**",
        size_pt=12.5,
    )

    # Slide 6: Code Diff Walkthrough (Left Bad vs Right Good + 4-stage causal summary)
    s6 = builder.add_content_slide(
        "源码对比：从全局锁竞争到无锁 64 分片与队列限流",
        takeaway="仅将热键锁拆分至 **64 路独立分桶**还不够，必须同步把后台合并通道与实时写路径解耦",
        notes="第四页用真实 Go 源码差异图对比改造前后逻辑。左侧展示改造前全局读写锁与就地重排热点，右侧展示改为按掩码分片、原子指针切换与限速让行。",
    )
    _, _, l_card = s6.header_card(s6.body_x, 152, 574, 410, "改造前：全局互斥锁叠加原地内存重排", tone="amber", body_fill="FFFFFF", header_h=32)
    s6.text(l_card[0], l_card[1], l_card[2], 44, "热点读取持有全局读锁；压缩线程申请写锁并同步重排整桶，阻塞新查询至 !!84 ms!! 以上。", size_pt=11.0, margin_y=0)
    s6.figure({
        "kind": "code_diff",
        "file": "engine/kv_table.go",
        "hunks": [
            {
                "old_start": 214,
                "new_start": 214,
                "func": "Lookup",
                "lines": [
                    {"op": " ", "code": "globalMu.RLock()"},
                    {"op": " ", "code": "defer globalMu.RUnlock()"},
                    {"op": " ", "code": "val, ok := entries[key]"},
                    {"op": " ", "code": "if !ok && allowDisk { return fetchNVMe(key) }"},
                ],
            },
            {
                "old_start": 391,
                "new_start": 391,
                "func": "Compact",
                "lines": [
                    {"op": " ", "code": "globalMu.Lock()"},
                    {"op": " ", "code": "compactAllBucketsInPlace()", "focus": True},
                    {"op": " ", "code": "globalMu.Unlock()"},
                ],
            },
        ],
    }, l_card[0], l_card[1] + 48, l_card[2], l_card[3] - 48)

    _, _, r_card = s6.header_card(s6.body_x + 594, 152, 574, 410, "改造后：64 路分片快照与异步令牌让行", tone="navy", body_fill="FFFFFF", header_h=32)
    s6.text(r_card[0], r_card[1], r_card[2], 44, "读请求改为访问单分片原子指针；后台合并按**延迟余量**下调速率并在独立页完成。", size_pt=11.0, margin_y=0)
    s6.figure({
        "kind": "code_diff",
        "file": "engine/kv_table.go",
        "hunks": [
            {
                "old_start": 214,
                "new_start": 214,
                "func": "Lookup",
                "lines": [
                    {"op": "-", "code": "globalMu.RLock()"},
                    {"op": "-", "code": "val, ok := entries[key]"},
                    {"op": "+", "code": "s := &shards[hash64(key) & 63]"},
                    {"op": "+", "code": "val, ok := s.viewPtr.Load().Get(key)"},
                ],
            },
            {
                "old_start": 391,
                "new_start": 393,
                "func": "Compact",
                "lines": [
                    {"op": "-", "code": "compactAllBucketsInPlace()"},
                    {"op": "+", "code": "limiter.SetRate(budgetFromMargin(p99))"},
                    {"op": "+", "code": "s.viewPtr.Store(buildSnapshotPage(s))"},
                ],
            },
        ],
    }, r_card[0], r_card[1] + 48, r_card[2], r_card[3] - 48)

    c_steps = [
        ("1. 分片消除锁冲突", "单锁拆为 **64 桶**，点查吞吐翻倍"),
        ("2. 指针替换消卡顿", "后台新页建好后再原子切指针"),
        ("3. 延迟余量防挤兑", "P99 逼近阈值立即降速后台 IO"),
        ("4. 冷热分离省带宽", "冷页增量合并降读放大 !!54%!!"),
    ]
    cw6, aw6 = 274, 24
    for i, (st, sd) in enumerate(c_steps):
        cx = s6.body_x + i * (cw6 + aw6)
        s6.rich_box(cx, 576, cw6, 90, [{"text": st, "size": 12.0, "bold": True, "color": s6.theme.navy}, {"text": sd, "size": 10.5, "color": s6.theme.muted}], fill="F5F8FD", line="BFD3FA", line_pt=1.0)
        if i < 3:
            s6.block_arrow(cx + cw6 + 3, 609, 18, 22, fill="93B4E8")

    # Slide 7: Multi-Column Crown Gate Pipeline
    s7 = builder.add_content_slide(
        "四道自动化灰度门禁保障高并发变更零事故上线",
        takeaway="每一项存储内核变更必须依次通过**微基准锁检**、**混合流量回放**、**异常注入**与**线上小流量对比**",
        notes="第五页汇报保障线上稳定性的四道自动化门禁，全部在独立隔离压测环境与灰度区执行。",
    )
    s7.chevron_bar(
        s7.body_x, 152, s7.body_w, 40,
        ["1. 微基准锁竞争扫描", "2. 全真混写流量回放", "3. 盘故障与慢盘注入", "4. 线上 5% 同源对比"],
        active_index="all",
    )
    gw7, gap7 = 272, 26
    gate_cols = [
        ("锁竞争零退化检查", "navy", [
            ("状态：!!100%!! 接入 CI", "合并代码前自动跑 **64 核**争用对比"),
            ("校验项：自旋时钟增量", "单次读取锁周期大于 **3%** 自动阻断"),
            ("本季度拦截 **4 次**误用锁提交", "避免锁回归流入预发集群"),
        ]),
        ("全真生产流量影子回放", "blue", [
            ("状态：连续 **4 小时**稳态验证", "按 **1.5 倍**历史高峰回放读写比"),
            ("校验项：P99.9 与 GC 停顿", "尾延迟超过 !!16 ms!! 即判定失败"),
            ("本季度拦截 **1 次**预取队列溢出", "于预发阶段提前定位内存水位"),
        ]),
        ("慢盘与节点失联注入", "amber", [
            ("状态：随机断链全覆盖", "人为抬高单盘写延迟至 **120 ms**"),
            ("校验项：切换耗时与读丢包", "需在 **500 ms** 内绕行健康副本"),
            ("本季度压测通过率 !!100%!!", "无一例引发调用方连接池耗尽"),
        ]),
        ("灰度 5% 在线对比熔断", "green", [
            ("状态：双版本指标实时比对", "同机房对照未升级基准分组"),
            ("校验项：错包率与尾延迟差", "偏离基准 **2 ms** 秒级自动切回"),
            ("上线 **12 轮**保持零事故记录", "支持分钟级全量安全发布"),
        ]),
    ]
    for i, (ttl, tn, stps) in enumerate(gate_cols):
        gx = s7.body_x + i * (gw7 + gap7)
        _, _, g_rect = s7.header_card(gx, 206, gw7, 396, ttl, tone=tn, crown=True, crown_ratio=0.86, title_size=13.0)
        s7.stacked_steps(g_rect, [{"title": a, "desc": b} for a, b in stps], align=PP_ALIGN.CENTER)
        if i < 3:
            s7.block_arrow(gx + gw7 + 4, 392, 18, 24, fill="93B4E8")

    s7.bottom_bar(
        s7.body_x, 616, s7.body_w, 50,
        "灰度准出标准　全真回放 P99.9 !!≤ 15 ms!!  |  慢盘切流恢复 !!≤ 500 ms!!  |  同机房线上偏差 **< 2 ms**",
        size_pt=12.5,
    )

    # Slide 8: 3-column charts + causal insight cards
    s8 = builder.add_content_slide(
        "定量对照：混写延迟收口、跨区一致性与单节点核时收益",
        takeaway="混合压测将 P99.9 收口至 !!14.1 ms!!，同时揭示**冷键跨区回源**仍是高开销主因",
        notes="第六页分三栏对比实测数据，每幅图下方列出因果解读与下一步定位。",
    )
    cw8, gap8 = 374, 23
    cols_s8 = [
        ("各模式 P99.9 延迟对比", "navy", {
            "kind": "bar_compare",
            "title": "64 并发线程压测实测（越低越好）",
            "max_value": 100,
            "items": [
                {"label": "改造前 · 全局读锁", "value": 84.2, "display": "84.2 ms", "tone": "rose"},
                {"label": "仅分片 · 无压缩限流", "value": 31.6, "display": "31.6 ms", "tone": "amber"},
                {"label": "分片 + 延迟动态限流", "value": 14.1, "display": "14.1 ms", "tone": "green"},
            ],
        }, [
            {"title": "因果拆解：仅分片仍剩 31.6 ms", "desc": "后台压缩写满通道仍会拖慢前段查询，必须配合**实时尾延迟反馈限流**。", "tone": "blue"},
            {"title": "全链路整体收口 !!83.3%!!", "desc": "双管齐下后峰值稳定处于 **15 ms** 红线以下。", "tone": "green"},
        ]),
        ("冷读未命中耗时归因占比", "amber", {
            "kind": "bar_compare",
            "title": "占单次冷读超时比",
            "max_value": 100,
            "items": [
                {"label": "跨区元数据二次回源", "value": 68.0, "display": "68.0%", "tone": "crimson"},
                {"label": "本地磁盘随机寻址", "value": 24.0, "display": "24.0%", "tone": "blue"},
                {"label": "内存反序列化开销", "value": 8.0, "display": "8.0%", "tone": "slate"},
            ],
        }, [
            {"title": "!!68.0%!! 耗在跨区多次查表", "desc": "旧版目录缓存失效时会跨机房重查两遍权限和分区路由表。"},
            {"title": "下季优先下沉只读目录副本", "desc": "本地只读目录就近直查后预计冷读超时压降 !!60%!!。", "tone": "amber"},
        ]),
        ("单节点核时与内存节省收益", "green", {
            "kind": "bar_compare",
            "title": "等效吞吐相对旧版本降幅",
            "max_value": 50,
            "items": [
                {"label": "单查询核时节省", "value": 38.4, "display": "-38.4%", "tone": "green"},
                {"label": "索引常驻内存占用", "value": 29.2, "display": "-29.2%", "tone": "navy"},
                {"label": "后台磁盘额外写入", "value": 46.0, "display": "-46.0%", "tone": "blue"},
            ],
        }, [
            {"title": "自旋归零释放四成算力", "desc": "消除了无效重试锁循环，同规格集群无需加机即可承载双倍流量。"},
            {"title": "全网年度预算压降", "desc": "按当前线上规模折算可释放约 **26%** 冗余扩容机器。", "tone": "green"},
        ]),
    ]
    for i, (ttl, tn, fig, c_steps) in enumerate(cols_s8):
        cx = s8.body_x + i * (cw8 + gap8)
        _, _, col_rect = s8.header_card(cx, 152, cw8, 448, ttl, tone=tn, body_fill="FFFFFF", header_h=32)
        s8.figure(fig, col_rect[0], col_rect[1], col_rect[2], 196)
        s8.stacked_steps((col_rect[0], col_rect[1] + 206, col_rect[2], col_rect[3] - 206), c_steps, gap=8, align=PP_ALIGN.LEFT)

    s8.bottom_bar(
        s8.body_x, 616, s8.body_w, 50,
        "量化复盘结论　混写延迟 !!84.2 → 14.1 ms!!  |  冷读回源占比 !!68.0%!! 待压降  |  单节点核时 **-38.4%**",
        size_pt=12.5,
    )

    # Slide 9: Roadmap checklist (2x2 header_card grid + chevron strip)
    s9 = builder.add_content_slide(
        "下季度推进计划：本地目录副本下沉与双活压测全量放量",
        takeaway="先打通**本地只读目录副本**消解 68% 回源开销，再完成跨可用区强一致全量灰度",
        notes="最后一页明确下季度的四项可量化交付物与各自验收红线。",
    )
    s9.chevron_bar(
        s9.body_x, 152, s9.body_w, 40,
        ["M1: 目录本地副本落地", "M2: 冷键预取命中提升", "M3: 双活强一致全量验证", "M4: 年度扩容预算压降"],
        active_index=0,
    )
    qw, qh = 574, 192
    quad_items = [
        ("① 下沉本地只读目录副本（第一优先）", "amber", "上线多级目录缓存并异步推送增量变更，消除跨机房双跳回源", "冷读未命中率从 18% 降至 !!≤ 7%!!；回源耗时压缩 **60% 以上**"),
        ("② 优化冷键环形预取深度", "blue", "按近五分钟访问局部性动态扩展 NVMe 批量预读宽度", "批量扫表吞吐再提升 **25%**；合并写放大稳定 **≤ 1.15x**"),
        ("③ 跨可用区线性强一致全量压测", "navy", "将目前 25% 灰度逐步扩至四个核心集群并注入机房断网故障", "断网切换 **≤ 300 ms** 恢复；P99.9 波动控制在 **18 ms** 内"),
        ("④ 交付全网容量回收与监控看板", "green", "自动回收空转扩容节点，并将延迟余量探针统一接入观测台账", "单机核时保持 **-35%** 以上收益；冗余节点释放 !!26%!!"),
    ]
    for idx, (ttl, tn, act, goal) in enumerate(quad_items):
        r, c = divmod(idx, 2)
        qx = s9.body_x + c * (qw + 20)
        qy = 206 + r * (qh + 16)
        _, _, q_rect = s9.header_card(qx, qy, qw, qh, ttl, tone=tn, body_fill="F8FAFC", header_h=32)
        s9.stacked_steps(
            q_rect,
            [{"title": "关键落地动作", "desc": act}, {"title": "量化验收红线", "desc": goal, "tone": "navy"}],
            gap=8, align=PP_ALIGN.LEFT, pad_x=12,
        )

    s9.bottom_bar(
        s9.body_x, 618, s9.body_w, 48,
        "下季度验收总纲　冷读回源 **-60%**  |  强一致断网恢复 !!≤ 300 ms!!  |  集群核时再省 !!26%!! 节点",
        size_pt=12.5,
    )

    builder.add_closing(title="THANKS", subtitle="请各位同事多提宝贵意见", notes="以上是本季度分布式键值存储长尾延迟治理汇报，请大家多提意见。")

    builder.add_qa("为什么要把单锁改为 64 路分片还要做后台动态限流？", "分片只解决读路径并发锁冲突（延迟从 84 ms 降至 31 ms）；不限制后台压缩带宽，大批量磁盘写入仍会堵住 NVMe 请求队列，必须引入基于延迟余量的自适应限流才能压到 15 ms 以内。")
    builder.add_qa("线上 5% 灰度如何保证出错时不波及主集群？", "灰度集群运行独立路由标签与物理隔离盘组，同机房监测到 P99.9 偏离基准组超过 2 ms 即由网关在一秒内自动切回。")
    builder.add_source("压测数据：存储内核压测平台 v4.2（64 并发混写 80/20，单集群 48 节点实测平均值）")

    return builder.save(out_pptx, notes_out=notes_out)


def main() -> int:
    parser = argparse.ArgumentParser(description="Build generic 10-slide distributed KV-store showcase deck.")
    parser.add_argument("-o", "--output", type=Path, required=True, help="Output .pptx path")
    parser.add_argument("--template", type=Path, default=None, help="Optional reference .pptx template")
    parser.add_argument("--theme", default="academic-blue", help="Standalone theme palette")
    parser.add_argument("--notes-out", type=Path, default=None, help="Optional synchronized speaker notes Markdown path")
    args = parser.parse_args()
    res = build_sample_deck(args.output, template_path=args.template, theme=args.theme, notes_out=args.notes_out)
    print(res)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
