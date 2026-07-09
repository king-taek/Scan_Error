# -*- coding: utf-8 -*-
"""AOI 스캔 이력 엑셀(호기별)을 집계해 docx 보고서를 생성한다.

입력: {N}호기_scan_history_no_links.xlsx (전체_시간순 시트 사용)
출력: AOI_Scan_Report.docx

집계 기준
- 행 1개 = 배치 리포트(스캔 수행) 1건. Layer/LOT/Result 등은 표시용 세로 병합이
  있으므로 병합 범위를 좌상단 값으로 채워 행 단위 값으로 복원한다.
- 에러 발생률(전체): Error_Types != 'Normal Scan' 인 행 비율 (Scan 2D Error 포함)
- 기능성 에러율: Result == 'Error' 인 행 비율 (원본 생성 로직상 Scan 2D Error
  단독 발생은 Result='Normal Scan' 처리되므로, Result 기준은 Alignment 등
  기능성 에러만 반영)
- Recovery time / 해결X 는 병합 전 원본 셀(좌상단) 기준으로 1회씩 집계
- Layer '확인필요' 행은 전 구간 제외 (사용자 요청)
"""

import glob
import os
import re
from collections import Counter, defaultdict
from datetime import datetime, timedelta

import openpyxl

# ---------------------------------------------------------------------------
# 파싱
# ---------------------------------------------------------------------------

DATE_RE = re.compile(r"(\d{2})년\s*(\d{1,2})월\s*(\d{1,2})일\s*(오전|오후)\s*(\d{1,2}):(\d{2})")
DUR_RE = re.compile(r"^(?:(\d+)일\s*)?(\d+):(\d{2}):(\d{2})$")

ERROR_TYPE_ORDER = [
    "Alignment Error",
    "Scan 2D Error",
    "Clean Reference Error",
    "Scanning Multi recipe error",
    "Camera Hardware Failure",
]


def parse_kr_datetime(value):
    if value is None:
        return None
    m = DATE_RE.search(str(value))
    if not m:
        return None
    yy, month, day, ampm, hour, minute = m.groups()
    hour = int(hour) % 12
    if ampm == "오후":
        hour += 12
    return datetime(2000 + int(yy), int(month), int(day), hour, int(minute))


def parse_duration(value):
    m = DUR_RE.match(str(value).strip())
    if not m:
        return None
    days, h, mi, s = (int(x) if x else 0 for x in m.groups())
    return timedelta(days=days, hours=h, minutes=mi, seconds=s)


def load_machine(path):
    """전체_시간순 시트를 병합 인식 방식으로 파싱해 행 dict 리스트를 반환."""
    wb = openpyxl.load_workbook(path)
    ws = wb["전체_시간순"]
    grid = [[c.value for c in row] for row in ws.iter_rows()]
    raw = [row[:] for row in grid]  # 병합 채우기 전 원본 (Recovery 1회 집계용)
    for mr in ws.merged_cells.ranges:
        v = grid[mr.min_row - 1][mr.min_col - 1]
        for r in range(mr.min_row - 1, mr.max_row):
            for c in range(mr.min_col - 1, mr.max_col):
                grid[r][c] = v

    rows = []
    for i, r in enumerate(grid[1:], start=1):
        layer = str(r[0]).strip() if r[0] else ""
        if not layer or layer == "확인필요":
            continue
        error_types = str(r[6]).strip() if r[6] else ""
        errors = [e.strip() for e in error_types.split(",") if e.strip() and e.strip() != "Normal Scan"]
        recovery_raw = str(raw[i][4]).strip() if raw[i][4] else ""
        rows.append({
            "layer": layer.replace("TB500_", ""),
            "lot": str(r[1]).strip() if r[1] else "",
            "start": parse_kr_datetime(r[2]),
            "end": parse_kr_datetime(r[3]),
            "errors": errors,                      # 개별 에러 유형 리스트 (빈 리스트 = 정상)
            "is_error_event": bool(errors),        # 기준① 전체 에러 발생
            "is_functional": str(r[7]).strip() == "Error",  # 기준② 기능성 에러
            "recovery_raw": recovery_raw,          # 원본 셀 기준 (병합 중복 없음)
            "recovery": parse_duration(recovery_raw) if recovery_raw else None,
            "unresolved": recovery_raw == "해결X",
        })
    wb.close()
    return rows


def load_all(data_dir):
    data = {}
    for path in sorted(glob.glob(os.path.join(data_dir, "*호기_scan_history_no_links.xlsx"))):
        machine = os.path.basename(path).split("_")[0]
        data[machine] = load_machine(path)
    return data


# ---------------------------------------------------------------------------
# 집계
# ---------------------------------------------------------------------------

def pct(n, d):
    return (n / d * 100) if d else 0.0


def machine_stats(rows):
    n = len(rows)
    err = sum(1 for r in rows if r["is_error_event"])
    func = sum(1 for r in rows if r["is_functional"])
    recs = [r["recovery"] for r in rows if r["recovery"]]
    starts = [r["start"] for r in rows if r["start"]]
    return {
        "scans": n,
        "error_events": err,
        "error_rate": pct(err, n),
        "functional": func,
        "functional_rate": pct(func, n),
        "unresolved": sum(1 for r in rows if r["unresolved"]),
        "recovered": len(recs),
        "avg_recovery": sum(recs, timedelta()) / len(recs) if recs else None,
        "med_recovery": sorted(recs)[len(recs) // 2] if recs else None,
        "lots": len({(r["layer"], r["lot"]) for r in rows}),
        "period": (min(starts), max(starts)) if starts else (None, None),
        "type_counts": Counter(e for r in rows for e in r["errors"]),
    }


def layer_stats(rows):
    by_layer = defaultdict(list)
    for r in rows:
        by_layer[r["layer"]].append(r)
    out = {}
    for layer, lr in by_layer.items():
        out[layer] = machine_stats(lr)
    return out


def weekly_stats(rows, start_date, end_date):
    """주별(월요일 시작) 집계. start_date~end_date 범위의 Batch_Start 기준."""
    weeks = defaultdict(lambda: {"scans": 0, "error_events": 0, "functional": 0})
    for r in rows:
        if not r["start"] or not (start_date <= r["start"].date() <= end_date):
            continue
        wk = r["start"].date() - timedelta(days=r["start"].weekday())
        w = weeks[wk]
        w["scans"] += 1
        w["error_events"] += r["is_error_event"]
        w["functional"] += r["is_functional"]
    return dict(sorted(weeks.items()))


def fmt_td(td):
    if td is None:
        return "–"
    total = int(td.total_seconds())
    h, rem = divmod(total, 3600)
    m, _ = divmod(rem, 60)
    if h >= 24:
        d, h = divmod(h, 24)
        return f"{d}일 {h}시간 {m}분"
    if h:
        return f"{h}시간 {m}분"
    return f"{m}분"


# ---------------------------------------------------------------------------
# 차트 (dataviz 팔레트, 라이트 모드)
# ---------------------------------------------------------------------------

INK = "#0b0b0b"
INK2 = "#52514e"
MUTED = "#898781"
GRID = "#e1e0d9"
BASE = "#c3c2b7"
SERIES = ["#2a78d6", "#1baf7a", "#eda100", "#008300", "#4a3aa7", "#e34948"]
CRIT = "#d03b3b"
SEQ = ["#cde2fb", "#b7d3f6", "#9ec5f4", "#86b6ef", "#6da7ec", "#5598e7",
       "#3987e5", "#2a78d6", "#256abf", "#1c5cab", "#184f95", "#104281", "#0d366b"]

TYPE_COLORS = {
    "Alignment Error": SERIES[0],
    "Scan 2D Error": SERIES[1],
    "Clean Reference Error": SERIES[2],
    "Scanning Multi recipe error": SERIES[4],
    "Camera Hardware Failure": SERIES[5],
}
TYPE_SHORT = {
    "Alignment Error": "Alignment",
    "Scan 2D Error": "Scan 2D",
    "Clean Reference Error": "Clean Reference",
    "Scanning Multi recipe error": "Multi recipe",
    "Camera Hardware Failure": "Camera HW",
}


def setup_matplotlib():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.font_manager as fm
    import matplotlib.pyplot as plt
    for f in ("NanumGothic.ttf", "NanumGothicBold.ttf"):
        p = f"/usr/share/fonts/truetype/nanum/{f}"
        if os.path.exists(p):
            fm.fontManager.addfont(p)
    plt.rcParams.update({
        "font.family": "NanumGothic",
        "figure.facecolor": "white",
        "axes.facecolor": "white",
        "axes.edgecolor": BASE,
        "axes.labelcolor": INK2,
        "axes.titlecolor": INK,
        "xtick.color": MUTED,
        "ytick.color": MUTED,
        "text.color": INK,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.spines.left": False,
        "axes.grid": True,
        "axes.grid.axis": "y",
        "grid.color": GRID,
        "grid.linewidth": 0.8,
        "axes.axisbelow": True,
        "font.size": 10,
        "svg.fonttype": "none",
    })
    return plt


def strip_axes(ax, axis="y"):
    ax.grid(axis=axis, color=GRID, linewidth=0.8)
    ax.grid(axis="x" if axis == "y" else "y", visible=False)
    ax.tick_params(length=0)


def chart_volume_composition(plt, machines, stats, path):
    """장비별 스캔 건수: 정상 / Scan 2D 단독(경미) / 기능성 에러 구성 스택바."""
    normal = [stats[m]["scans"] - stats[m]["error_events"] for m in machines]
    minor = [stats[m]["error_events"] - stats[m]["functional"] for m in machines]
    func = [stats[m]["functional"] for m in machines]
    fig, ax = plt.subplots(figsize=(8.2, 3.6), dpi=200)
    x = range(len(machines))
    kw = dict(width=0.62, edgecolor="white", linewidth=1.2)
    ax.bar(x, normal, color=BASE, label="정상 스캔", **kw)
    ax.bar(x, minor, bottom=normal, color=SERIES[2], label="에러 발생 (Scan 2D 단독)", **kw)
    bottoms = [a + b for a, b in zip(normal, minor)]
    ax.bar(x, func, bottom=bottoms, color=CRIT, label="에러 발생 (기능성 에러)", **kw)
    for i, m in enumerate(machines):
        ax.annotate(f"{stats[m]['scans']:,}", (i, stats[m]["scans"]),
                    ha="center", va="bottom", fontsize=9, color=INK2,
                    xytext=(0, 3), textcoords="offset points")
    ax.set_xticks(list(x), machines)
    ax.tick_params(axis="x", labelcolor=INK2)
    ax.set_ylabel("스캔 건수")
    strip_axes(ax)
    ax.legend(loc="upper right", frameon=False, fontsize=9, labelcolor=INK2)
    ax.set_ylim(0, max(stats[m]["scans"] for m in machines) * 1.18)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def chart_rate_comparison(plt, machines, stats, path):
    """장비별 두 기준 에러율 grouped bar."""
    r1 = [stats[m]["error_rate"] for m in machines]
    r2 = [stats[m]["functional_rate"] for m in machines]
    fig, ax = plt.subplots(figsize=(8.2, 3.6), dpi=200)
    x = range(len(machines))
    w = 0.36
    b1 = ax.bar([i - w / 2 for i in x], r1, width=w - 0.04, color=SERIES[0],
                label="에러 발생률 (Scan 2D 포함)")
    b2 = ax.bar([i + w / 2 for i in x], r2, width=w - 0.04, color=SERIES[1],
                label="기능성 에러율 (Result 기준)")
    for bars in (b1, b2):
        for b in bars:
            ax.annotate(f"{b.get_height():.1f}", (b.get_x() + b.get_width() / 2, b.get_height()),
                        ha="center", va="bottom", fontsize=8, color=INK2,
                        xytext=(0, 2), textcoords="offset points")
    ax.set_xticks(list(x), machines)
    ax.tick_params(axis="x", labelcolor=INK2)
    ax.set_ylabel("비율 (%)")
    strip_axes(ax)
    ax.legend(loc="upper right", frameon=False, fontsize=9, labelcolor=INK2)
    ax.set_ylim(0, max(r1) * 1.25)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def chart_type_distribution(plt, type_totals, path):
    """전체 에러 유형 분포 horizontal bar (건수 기준, 내림차순)."""
    items = [(t, type_totals.get(t, 0)) for t in ERROR_TYPE_ORDER if type_totals.get(t, 0)]
    items.sort(key=lambda x: x[1])
    labels = [TYPE_SHORT[t] for t, _ in items]
    vals = [v for _, v in items]
    total = sum(vals)
    fig, ax = plt.subplots(figsize=(8.2, 2.8), dpi=200)
    bars = ax.barh(labels, vals, height=0.56, color=SERIES[0])
    for b, v in zip(bars, vals):
        ax.annotate(f"{v:,}건 ({v / total * 100:.1f}%)",
                    (b.get_width(), b.get_y() + b.get_height() / 2),
                    va="center", ha="left", fontsize=9, color=INK2,
                    xytext=(4, 0), textcoords="offset points")
    ax.tick_params(axis="y", labelcolor=INK2, labelsize=10)
    strip_axes(ax, axis="x")
    ax.set_xlim(0, max(vals) * 1.22)
    ax.set_xlabel("발생 건수")
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def chart_machine_by_type(plt, machines, stats, path):
    """장비 × 에러 유형 stacked bar."""
    fig, ax = plt.subplots(figsize=(8.2, 3.8), dpi=200)
    x = range(len(machines))
    bottoms = [0] * len(machines)
    for t in ERROR_TYPE_ORDER:
        vals = [stats[m]["type_counts"].get(t, 0) for m in machines]
        if not any(vals):
            continue
        ax.bar(x, vals, bottom=bottoms, width=0.62, color=TYPE_COLORS[t],
               edgecolor="white", linewidth=1.2, label=TYPE_SHORT[t])
        bottoms = [a + b for a, b in zip(bottoms, vals)]
    for i, tot in enumerate(bottoms):
        ax.annotate(f"{tot}", (i, tot), ha="center", va="bottom", fontsize=9,
                    color=INK2, xytext=(0, 3), textcoords="offset points")
    ax.set_xticks(list(x), machines)
    ax.tick_params(axis="x", labelcolor=INK2)
    ax.set_ylabel("에러 발생 건수")
    strip_axes(ax)
    ax.legend(loc="upper right", frameon=False, fontsize=9, ncols=2, labelcolor=INK2)
    ax.set_ylim(0, max(bottoms) * 1.2)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def chart_layer_heatmap(plt, machines, per_machine_layers, layers, path):
    """장비 × Layer 에러 발생률 히트맵."""
    import matplotlib.colors as mcolors
    fig, ax = plt.subplots(figsize=(8.2, 4.0), dpi=200)
    cmap = mcolors.LinearSegmentedColormap.from_list("seq_blue", SEQ)
    rates = []
    for m in machines:
        for l in layers:
            s = per_machine_layers[m].get(l)
            if s:
                rates.append(s["error_rate"])
    vmax = max(rates) if rates else 1
    for yi, m in enumerate(machines):
        for xi, l in enumerate(layers):
            s = per_machine_layers[m].get(l)
            if s is None:
                ax.add_patch(plt.Rectangle((xi, yi), 0.94, 0.94, facecolor="#f0efec"))
                ax.text(xi + 0.47, yi + 0.47, "–", ha="center", va="center",
                        fontsize=9, color=MUTED)
            else:
                v = s["error_rate"]
                ax.add_patch(plt.Rectangle((xi, yi), 0.94, 0.94,
                                           facecolor=cmap(v / vmax if vmax else 0)))
                ax.text(xi + 0.47, yi + 0.47, f"{v:.0f}%", ha="center", va="center",
                        fontsize=9, color="white" if v / vmax > 0.55 else INK)
    ax.set_xlim(0, len(layers))
    ax.set_ylim(len(machines), 0)
    ax.set_xticks([i + 0.47 for i in range(len(layers))], layers)
    ax.set_yticks([i + 0.47 for i in range(len(machines))], machines)
    ax.tick_params(labelcolor=INK2, length=0)
    ax.grid(visible=False)
    for s in ax.spines.values():
        s.set_visible(False)
    sm = plt.cm.ScalarMappable(cmap=cmap, norm=mcolors.Normalize(0, vmax))
    cb = fig.colorbar(sm, ax=ax, shrink=0.8, pad=0.02)
    cb.set_label("에러 발생률 (%)", color=INK2, fontsize=9, rotation=270, labelpad=14)
    cb.ax.tick_params(labelsize=8, labelcolor=MUTED, length=0)
    cb.outline.set_visible(False)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def chart_weekly_trend(plt, weeks, path):
    """주별 에러율 추이(위) + 스캔 물량(아래) — 축 분리 소형 다중 패널."""
    labels = [f"{wk.month}/{wk.day}" for wk in weeks]
    rate1 = [pct(w["error_events"], w["scans"]) for w in weeks.values()]
    rate2 = [pct(w["functional"], w["scans"]) for w in weeks.values()]
    scans = [w["scans"] for w in weeks.values()]
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 4.6), dpi=200,
                                   height_ratios=[2.4, 1], sharex=True)
    x = range(len(labels))
    ax1.plot(x, rate1, color=SERIES[0], linewidth=2, marker="o", markersize=5,
             label="에러 발생률 (Scan 2D 포함)")
    ax1.plot(x, rate2, color=SERIES[1], linewidth=2, marker="s", markersize=5,
             label="기능성 에러율 (Result 기준)")
    for xi, v in zip(x, rate1):
        ax1.annotate(f"{v:.0f}", (xi, v), ha="center", va="bottom", fontsize=8,
                     color=INK2, xytext=(0, 5), textcoords="offset points")
    ax1.set_ylabel("비율 (%)")
    strip_axes(ax1)
    ax1.legend(loc="upper right", frameon=False, fontsize=9, labelcolor=INK2)
    ax1.set_ylim(0, max(rate1) * 1.3)
    ax2.bar(x, scans, width=0.55, color=SEQ[3])
    for xi, v in zip(x, scans):
        ax2.annotate(f"{v}", (xi, v), ha="center", va="bottom", fontsize=7.5,
                     color=MUTED, xytext=(0, 1), textcoords="offset points")
    ax2.set_ylabel("스캔 건수")
    ax2.set_xticks(list(x), labels)
    ax2.tick_params(axis="x", labelcolor=INK2, labelsize=8.5)
    strip_axes(ax2)
    ax2.set_xlabel("주 시작일 (월요일 기준)")
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def chart_machine_mini(plt, machine, st, path):
    """장비별 상세 페이지용: 에러 유형 구성 h-bar."""
    items = [(t, st["type_counts"].get(t, 0)) for t in ERROR_TYPE_ORDER
             if st["type_counts"].get(t, 0)]
    if not items:
        return False
    items.sort(key=lambda x: x[1])
    labels = [TYPE_SHORT[t] for t, _ in items]
    vals = [v for _, v in items]
    colors = [TYPE_COLORS[t] for t, _ in items]
    fig, ax = plt.subplots(figsize=(6.4, 0.55 + 0.42 * len(items)), dpi=200)
    bars = ax.barh(labels, vals, height=0.55, color=colors)
    for b, v in zip(bars, vals):
        ax.annotate(f"{v}건", (b.get_width(), b.get_y() + b.get_height() / 2),
                    va="center", ha="left", fontsize=9, color=INK2,
                    xytext=(4, 0), textcoords="offset points")
    ax.tick_params(axis="y", labelcolor=INK2, labelsize=9.5)
    ax.tick_params(axis="x", labelsize=8)
    strip_axes(ax, axis="x")
    ax.set_xlim(0, max(vals) * 1.25)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return True


# ---------------------------------------------------------------------------
# DOCX
# ---------------------------------------------------------------------------

def build_docx(data, out_path, chart_dir):
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    HEADER_BG = "2F5496"   # 표 헤더 남색
    ZEBRA_BG = "F2F2F2"
    WARN_BG = "FDE9E8"     # 높은 에러율 강조
    NOTE_BG = "EEF3FB"     # 안내 박스

    machines = list(data.keys())
    stats = {m: machine_stats(rows) for m, rows in data.items()}
    per_layers = {m: layer_stats(rows) for m, rows in data.items()}
    all_rows = [r for rows in data.values() for r in rows]
    total = machine_stats(all_rows)
    layers_union = sorted({r["layer"] for r in all_rows},
                          key=lambda l: (not l.startswith("PI"), l))
    weeks = weekly_stats(all_rows, datetime(2026, 5, 1).date(), datetime(2026, 7, 9).date())
    p_min = min(s["period"][0] for s in stats.values())
    p_max = max(s["period"][1] for s in stats.values())

    doc = Document()

    # 기본 스타일 (한글 폰트)
    def set_kr(style, size=None, bold=None, color=None):
        style.font.name = "맑은 고딕"
        style.element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
        if size:
            style.font.size = Pt(size)
        if bold is not None:
            style.font.bold = bold
        if color:
            style.font.color.rgb = RGBColor.from_string(color)

    set_kr(doc.styles["Normal"], size=10)
    set_kr(doc.styles["Title"], size=24, bold=True, color="1F3864")
    set_kr(doc.styles["Heading 1"], size=15, bold=True, color="1F3864")
    set_kr(doc.styles["Heading 2"], size=12, bold=True, color="2F5496")
    set_kr(doc.styles["Heading 3"], size=11, bold=True, color="404040")

    for sec in doc.sections:
        sec.top_margin = sec.bottom_margin = Cm(1.8)
        sec.left_margin = sec.right_margin = Cm(1.9)

    def shade(cell, hexcolor):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:fill"), hexcolor)
        tcPr.append(shd)

    def cell_text(cell, text, bold=False, color=None, size=9, align="center"):
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER,
                       "left": WD_ALIGN_PARAGRAPH.LEFT,
                       "right": WD_ALIGN_PARAGRAPH.RIGHT}[align]
        run = p.add_run(str(text))
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = "맑은 고딕"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
        if color:
            run.font.color.rgb = RGBColor.from_string(color)

    def make_table(headers, rows, col_widths=None, highlight=None, zebra=True):
        """headers: list[str]; rows: list[list[str]]; highlight: set[(r,c)]"""
        t = doc.add_table(rows=len(rows) + 1, cols=len(headers))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.style = "Table Grid"
        for j, h in enumerate(headers):
            c = t.cell(0, j)
            shade(c, HEADER_BG)
            cell_text(c, h, bold=True, color="FFFFFF")
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                c = t.cell(i + 1, j)
                hl = highlight and (i, j) in highlight
                if hl:
                    shade(c, WARN_BG)
                elif zebra and i % 2 == 1:
                    shade(c, ZEBRA_BG)
                cell_text(c, v, bold=bool(hl),
                          color="C00000" if hl else None,
                          align="left" if j == 0 else "center")
        if col_widths:
            for j, w in enumerate(col_widths):
                for row in t.rows:
                    row.cells[j].width = Cm(w)
        return t

    def add_picture_center(path, width_cm):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(path, width=Cm(width_cm))

    def caption(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor.from_string("898781")
        run.font.name = "맑은 고딕"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")

    def note_box(lines):
        t = doc.add_table(rows=1, cols=1)
        t.style = "Table Grid"
        c = t.cell(0, 0)
        shade(c, NOTE_BG)
        c.text = ""
        for i, (head, body) in enumerate(lines):
            p = c.paragraphs[0] if i == 0 else c.add_paragraph()
            r1 = p.add_run(head)
            r1.font.bold = True
            r1.font.size = Pt(9)
            r2 = p.add_run(body)
            r2.font.size = Pt(9)
            for r in (r1, r2):
                r.font.name = "맑은 고딕"
                r._element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")

    # ---------------- 표지/개요 ----------------
    doc.add_paragraph()
    doc.add_heading("AOI 장비 스캔 이력 분석 보고서", 0)
    sub = doc.add_paragraph()
    run = sub.add_run(
        f"분석 기간: {p_min:%Y년 %m월 %d일} ~ {p_max:%Y년 %m월 %d일}   |   "
        f"대상 장비: 17~25호기 (9대)   |   작성일: {datetime.now():%Y년 %m월 %d일}")
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor.from_string("52514E")
    run.font.name = "맑은 고딕"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
    doc.add_paragraph()

    note_box([
        ("데이터 출처  ", "각 AOI 장비 BatchReport를 정리한 스캔 이력 엑셀 9개 파일 "
                     "(전체_시간순 시트). 1행 = 배치 스캔 1건이며, Layer 미확정(확인필요) "
                     "이력은 본 보고서 집계에서 제외하였다."),
        ("기준 ① 에러 발생률  ", "전체 스캔 중 에러가 1건 이상 검출된 스캔의 비율 "
                          "(Scan 2D Error 포함). 장비의 트러블 발생 빈도를 나타낸다."),
        ("기준 ② 기능성 에러율  ", "전체 스캔 중 Result가 'Error'인 스캔의 비율. "
                            "Scan 2D Error 단독 발생은 정상 처리되므로 Alignment 등 "
                            "기능성 에러만 반영하며, 실질적 스캔 실패율에 해당한다."),
        ("장비별 데이터 시작 시점 상이  ", "17호기는 2월 말부터, 24·25호기는 5월 중순부터 "
                                "데이터가 존재하므로 누적 건수의 단순 비교에는 주의가 필요하다."),
    ])
    doc.add_paragraph()

    # ---------------- 1. 전체 요약 ----------------
    doc.add_heading("1. 전체 요약", 1)
    kpi_head = ["구분", "값"]
    rate_max_m = max(machines, key=lambda m: stats[m]["error_rate"])
    func_max_m = max(machines, key=lambda m: stats[m]["functional_rate"])
    top2 = sorted(total["type_counts"].items(), key=lambda x: -x[1])[:2]
    kpi_rows = [
        ["총 스캔 건수", f"{total['scans']:,}건 (9대 합계)"],
        ["에러 발생 스캔 (기준 ①)", f"{total['error_events']:,}건  —  발생률 {total['error_rate']:.1f}%"],
        ["기능성 에러 스캔 (기준 ②)", f"{total['functional']:,}건  —  기능성 에러율 {total['functional_rate']:.1f}%"],
        ["최다 에러 유형", " / ".join(f"{t} ({c}건)" for t, c in top2) + " (상세 2장 참조)"],
        ["에러 발생률 최고 장비", f"{rate_max_m} ({stats[rate_max_m]['error_rate']:.1f}%)"],
        ["기능성 에러율 최고 장비", f"{func_max_m} ({stats[func_max_m]['functional_rate']:.1f}%)"],
        ["미해결(해결X) 에러", f"{total['unresolved']}건"],
        ["복구 소요 시간", f"중앙값 {fmt_td(total['med_recovery'])} / 평균 {fmt_td(total['avg_recovery'])} "
                       f"(복구 확인 {total['recovered']}건, 평균은 일 단위 장기 미조치 건 포함)"],
    ]
    make_table(kpi_head, kpi_rows, col_widths=[6.5, 10.5])
    doc.add_paragraph()

    add_picture_center(os.path.join(chart_dir, "c1_volume.png"), 16.4)
    caption("그림 1. 장비별 스캔 건수 및 결과 구성 (정상 / Scan 2D 단독 / 기능성 에러)")
    add_picture_center(os.path.join(chart_dir, "c2_rates.png"), 16.4)
    caption("그림 2. 장비별 에러율 비교 — 기준 ① 에러 발생률 vs 기준 ② 기능성 에러율")

    doc.add_heading("1.1 장비별 종합 현황", 2)
    head = ["장비", "시작일", "스캔", "에러①", "발생률①", "에러②", "에러율②", "미해결", "복구 중앙값"]
    rows_tbl = []
    hl = set()
    for i, m in enumerate(machines):
        s = stats[m]
        rows_tbl.append([
            m, f"{s['period'][0]:%m/%d}", f"{s['scans']:,}",
            f"{s['error_events']}", f"{s['error_rate']:.1f}%",
            f"{s['functional']}", f"{s['functional_rate']:.1f}%",
            f"{s['unresolved']}", fmt_td(s["med_recovery"]),
        ])
        if s["error_rate"] >= total["error_rate"] * 1.3:
            hl.add((i, 4))
        if s["functional_rate"] >= total["functional_rate"] * 1.3:
            hl.add((i, 6))
    rows_tbl.append([
        "전체", f"{p_min:%m/%d}", f"{total['scans']:,}",
        f"{total['error_events']}", f"{total['error_rate']:.1f}%",
        f"{total['functional']}", f"{total['functional_rate']:.1f}%",
        f"{total['unresolved']}", fmt_td(total["med_recovery"]),
    ])
    make_table(head, rows_tbl, highlight=hl,
               col_widths=[1.7, 1.6, 1.6, 1.6, 2.0, 1.6, 2.0, 1.6, 2.6])
    caption("표 1. 장비별 종합 현황 — ①에러 발생(Scan 2D 포함), ②기능성 에러. "
            "붉은 셀은 전체 평균 대비 1.3배 이상 높은 항목")
    doc.add_page_break()

    # ---------------- 2. 에러 유형 분석 ----------------
    doc.add_heading("2. 에러 유형 분석", 1)
    doc.add_paragraph(
        "복합 발생(한 스캔에서 2개 이상 에러 검출)은 유형별로 각각 1건으로 집계하였다. "
        "따라서 유형별 합계는 에러 발생 스캔 수보다 많을 수 있다.")
    add_picture_center(os.path.join(chart_dir, "c3_types.png"), 15.5)
    caption("그림 3. 전체 에러 유형 분포 (9대 합계)")
    add_picture_center(os.path.join(chart_dir, "c4_machine_type.png"), 16.4)
    caption("그림 4. 장비별 에러 유형 구성")

    doc.add_heading("2.1 에러 유형별 발생 건수 (장비 × 유형)", 2)
    active_types = [t for t in ERROR_TYPE_ORDER if total["type_counts"].get(t, 0)]
    head = ["장비"] + [TYPE_SHORT[t] for t in active_types] + ["합계"]
    rows_tbl = []
    for m in machines:
        tc = stats[m]["type_counts"]
        rows_tbl.append([m] + [f"{tc.get(t, 0) or '–'}" for t in active_types]
                        + [f"{sum(tc.values())}"])
    tc = total["type_counts"]
    rows_tbl.append(["전체"] + [f"{tc.get(t, 0)}" for t in active_types]
                    + [f"{sum(tc.values())}"])
    make_table(head, rows_tbl)
    caption("표 2. 장비 × 에러 유형 발생 건수")
    doc.add_paragraph()

    doc.add_heading("2.2 Layer별 에러 발생률", 2)
    add_picture_center(os.path.join(chart_dir, "c5_heatmap.png"), 16.4)
    caption("그림 5. 장비 × Layer 에러 발생률 히트맵 ('–'는 해당 장비에 이력 없음)")
    doc.add_page_break()

    # ---------------- 3. 주별 추이 ----------------
    doc.add_heading("3. 주별 추이 (2026년 5월 ~ 7월)", 1)
    doc.add_paragraph(
        "5월 1일 ~ 7월 9일 구간을 주 단위(월요일 시작)로 집계하였다. "
        "9대 전체 스캔 기준이며, 5월 중순부터는 9대 모두 가동 중이다.")
    add_picture_center(os.path.join(chart_dir, "c6_weekly.png"), 16.4)
    caption("그림 6. 주별 에러율 추이(상) 및 스캔 물량(하)")

    head = ["주 시작일", "스캔", "에러 발생", "발생률", "기능성 에러", "기능성 에러율"]
    rows_tbl = []
    for wk, w in weeks.items():
        rows_tbl.append([
            f"{wk:%m/%d} 주", f"{w['scans']}",
            f"{w['error_events']}", f"{pct(w['error_events'], w['scans']):.1f}%",
            f"{w['functional']}", f"{pct(w['functional'], w['scans']):.1f}%",
        ])
    make_table(head, rows_tbl)
    caption("표 3. 주별 집계 (5/1 ~ 7/9, Batch 시작 시각 기준)")
    doc.add_page_break()

    # ---------------- 4. 장비별 상세 ----------------
    doc.add_heading("4. 장비별 상세", 1)
    for mi, m in enumerate(machines):
        s = stats[m]
        doc.add_heading(f"4.{mi + 1} {m}", 2)
        head = ["데이터 기간", "스캔", "에러①", "발생률①", "에러②", "에러율②", "미해결", "복구 중앙값"]
        rows_tbl = [[
            f"{s['period'][0]:%m/%d} ~ {s['period'][1]:%m/%d}",
            f"{s['scans']:,}", f"{s['error_events']}", f"{s['error_rate']:.1f}%",
            f"{s['functional']}", f"{s['functional_rate']:.1f}%",
            f"{s['unresolved']}", fmt_td(s["med_recovery"]),
        ]]
        make_table(head, rows_tbl, zebra=False)
        doc.add_paragraph()

        mini = os.path.join(chart_dir, f"mini_{m}.png")
        if os.path.exists(mini):
            add_picture_center(mini, 11.5)
            caption(f"그림 7-{mi + 1}. {m} 에러 유형 구성")

        head = ["Layer", "스캔", "에러 발생", "발생률", "기능성 에러", "기능성 에러율", "미해결"]
        rows_tbl = []
        hl = set()
        ls = per_layers[m]
        for i, l in enumerate([l for l in layers_union if l in ls]):
            x = ls[l]
            rows_tbl.append([
                l, f"{x['scans']}", f"{x['error_events']}", f"{x['error_rate']:.1f}%",
                f"{x['functional']}", f"{x['functional_rate']:.1f}%", f"{x['unresolved']}",
            ])
            if x["scans"] >= 10 and x["error_rate"] >= s["error_rate"] * 1.5:
                hl.add((i, 3))
        make_table(head, rows_tbl, highlight=hl)
        caption(f"표 4-{mi + 1}. {m} Layer별 현황 — 붉은 셀은 장비 평균 대비 1.5배 이상 (10건 이상 Layer)")
        if mi < len(machines) - 1:
            doc.add_page_break()
    doc.add_page_break()

    # ---------------- 5. 결론 및 특이사항 ----------------
    doc.add_heading("5. 결론 및 특이사항", 1)
    tc = total["type_counts"]
    top_types = sorted(tc.items(), key=lambda x: -x[1])[:2]
    unres = sorted(machines, key=lambda m: -stats[m]["unresolved"])
    unres = [m for m in unres if stats[m]["unresolved"] > 0][:3]
    wk_items = list(weeks.items())
    recent = wk_items[-3:-1] if len(wk_items) > 3 else wk_items
    recent_rate = pct(sum(w["error_events"] for _, w in recent),
                      sum(w["scans"] for _, w in recent))
    bullets = [
        f"전체 {total['scans']:,}건 스캔 중 에러 발생 {total['error_events']:,}건"
        f"(발생률 {total['error_rate']:.1f}%), 이 중 기능성 에러는 {total['functional']:,}건"
        f"(기능성 에러율 {total['functional_rate']:.1f}%)으로, 에러의 상당수는 "
        f"Scan 2D Error 단독 발생이었다.",
        f"에러 유형은 {TYPE_SHORT[top_types[0][0]]}({top_types[0][1]}건)와 "
        f"{TYPE_SHORT[top_types[1][0]]}({top_types[1][1]}건)가 전체의 "
        f"{pct(top_types[0][1] + top_types[1][1], sum(tc.values())):.0f}%를 차지해 "
        f"이 두 유형에 대한 원인 분석이 우선 과제이다.",
        f"장비별로는 {rate_max_m}(발생률 {stats[rate_max_m]['error_rate']:.1f}%), "
        f"{func_max_m}(기능성 에러율 {stats[func_max_m]['functional_rate']:.1f}%)가 "
        f"전체 평균({total['error_rate']:.1f}% / {total['functional_rate']:.1f}%)을 "
        f"크게 상회하여 점검 우선순위가 높다.",
        f"미해결(해결X) 에러는 총 {total['unresolved']}건이며 "
        + ((", ".join("{}({}건)".format(m, stats[m]["unresolved"]) for m in unres) + " 순으로 많다. ")
           if unres else "") +
        "해당 LOT는 마지막 스캔까지 정상 복구가 확인되지 않았으므로 개별 확인이 필요하다.",
        f"최근 2주(직전 완결 주 기준) 에러 발생률은 {recent_rate:.1f}%로 "
        f"전체 기간 평균({total['error_rate']:.1f}%) 대비 "
        f"{'높아 추세 관리가 필요하다' if recent_rate > total['error_rate'] else '낮거나 유사한 수준이다'}.",
        f"에러 복구까지 중앙값 기준 {fmt_td(total['med_recovery'])}가 소요되었다 "
        f"(복구 시각이 확인된 {total['recovered']}건 기준, 평균은 일 단위 장기 "
        f"미조치 건의 영향으로 {fmt_td(total['avg_recovery'])}).",
    ]
    for b in bullets:
        doc.add_paragraph(b, style="List Bullet")

    doc.save(out_path)
    return stats, per_layers, total, weeks


# ---------------------------------------------------------------------------
# 실행
# ---------------------------------------------------------------------------

def main():
    base = os.path.dirname(os.path.abspath(__file__))
    chart_dir = os.environ.get("CHART_DIR", os.path.join(base, "_charts"))
    os.makedirs(chart_dir, exist_ok=True)

    data = load_all(base)
    machines = list(data.keys())
    stats = {m: machine_stats(rows) for m, rows in data.items()}
    per_layers = {m: layer_stats(rows) for m, rows in data.items()}
    all_rows = [r for rows in data.values() for r in rows]
    total = machine_stats(all_rows)
    layers_union = sorted({r["layer"] for r in all_rows},
                          key=lambda l: (not l.startswith("PI"), l))
    weeks = weekly_stats(all_rows, datetime(2026, 5, 1).date(), datetime(2026, 7, 9).date())

    # 검증 출력
    print("=== 검증 ===")
    for m in machines:
        s = stats[m]
        print(f"{m}: rows={s['scans']} err={s['error_events']} ({s['error_rate']:.1f}%) "
              f"func={s['functional']} ({s['functional_rate']:.1f}%) "
              f"미해결={s['unresolved']} 복구건={s['recovered']}")
    print(f"전체: rows={total['scans']} err={total['error_events']} func={total['functional']} "
          f"미해결={total['unresolved']}")
    print("유형별:", dict(total["type_counts"]))

    plt = setup_matplotlib()
    chart_volume_composition(plt, machines, stats, os.path.join(chart_dir, "c1_volume.png"))
    chart_rate_comparison(plt, machines, stats, os.path.join(chart_dir, "c2_rates.png"))
    chart_type_distribution(plt, total["type_counts"], os.path.join(chart_dir, "c3_types.png"))
    chart_machine_by_type(plt, machines, stats, os.path.join(chart_dir, "c4_machine_type.png"))
    chart_layer_heatmap(plt, machines, per_layers, layers_union,
                        os.path.join(chart_dir, "c5_heatmap.png"))
    chart_weekly_trend(plt, weeks, os.path.join(chart_dir, "c6_weekly.png"))
    for m in machines:
        chart_machine_mini(plt, m, stats[m], os.path.join(chart_dir, f"mini_{m}.png"))
    print("차트 생성 완료:", chart_dir)

    out = os.path.join(base, "AOI_Scan_Report.docx")
    build_docx(data, out, chart_dir)
    print("보고서 생성 완료:", out)


if __name__ == "__main__":
    main()
