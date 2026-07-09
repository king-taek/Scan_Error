# -*- coding: utf-8 -*-
"""AOI 스캔 이력 엑셀(호기별)을 집계해 PDF 보고서 2부를 생성한다.

입력: {N}호기_scan_history_no_links.xlsx (전체_시간순 시트 사용)
출력: AOI_Scan_Report.pdf      (본 보고서 — 기능성 에러 분석)
      AOI_Scan2D_Report.pdf   (2부 — Scan 2D Error 전용 분석)

집계 기준
- 행 1개 = 배치 리포트(스캔 수행) 1건. 표시용 세로 병합은 좌상단 값으로 복원.
- 이벤트 축약: (Layer, LOT) 그룹 내 시간순 정렬 후, 동일한 결과(동일 에러 유형
  조합 또는 정상)가 연속되면 1건의 '이벤트'로 축약한다. 다른 결과가 끼면 각각
  집계한다. 모든 발생률/건수는 이벤트 기준.
- 본 보고서: Scan 2D Error 단독 발생 이벤트는 정상으로 취급. 단 기능성 에러
  (Alignment 등)와 동시 발생한 경우 해당 기능성 에러로 집계 (절대 정상 아님).
- 2부 보고서: Scan 2D Error가 감지된 모든 이벤트를 다루며, 단독 발생과 기능성
  에러 동반 발생을 구분해 표시한다.
- Recovery time / 해결X 는 병합 전 원본 셀 기준 1회씩 집계. 미해결(해결X)은
  복구 시간 통계에서 제외한다.
- Layer '확인필요' 행은 전 구간 제외.
"""

import glob
import os
import re
import shutil
import subprocess
import tempfile
from collections import Counter, defaultdict
from datetime import datetime, timedelta

import openpyxl

S2D = "Scan 2D Error"

FUNCTIONAL_ORDER = [
    "Alignment Error",
    "Clean Reference Error",
    "Scanning Multi recipe error",
    "Camera Hardware Failure",
]
TYPE_SHORT = {
    "Alignment Error": "Alignment",
    "Scan 2D Error": "Scan 2D",
    "Clean Reference Error": "Clean Reference",
    "Scanning Multi recipe error": "Multi recipe",
    "Camera Hardware Failure": "Camera HW",
}

# ---------------------------------------------------------------------------
# 파싱
# ---------------------------------------------------------------------------

DATE_RE = re.compile(r"(\d{2})년\s*(\d{1,2})월\s*(\d{1,2})일\s*(오전|오후)\s*(\d{1,2}):(\d{2})")
DUR_RE = re.compile(r"^(?:(\d+)일\s*)?(\d+):(\d{2}):(\d{2})$")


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
            "errors": frozenset(errors),           # 빈 세트 = 정상 스캔
            "recovery": parse_duration(recovery_raw) if recovery_raw else None,
            "unresolved": recovery_raw == "해결X",  # 미해결 — 복구 통계에서 제외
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
# 이벤트 축약 (연속 동일 결과 → 1건)
# ---------------------------------------------------------------------------

def dedupe_events(rows):
    """(Layer, LOT) 그룹 내 시간순으로 연속 동일 에러 조합(정상 포함)을 1건으로 축약."""
    groups = defaultdict(list)
    for r in rows:
        groups[(r["layer"], r["lot"])].append(r)
    events = []
    for g in groups.values():
        g.sort(key=lambda r: r["start"] or datetime.min)
        prev = None
        for r in g:
            if prev is not None and r["errors"] == prev["errors"]:
                prev["n_rows"] += 1
                continue
            ev = {"layer": r["layer"], "lot": r["lot"], "start": r["start"],
                  "errors": r["errors"], "n_rows": 1}
            events.append(ev)
            prev = ev
    events.sort(key=lambda e: e["start"] or datetime.min)
    return events


def functional(ev):
    return ev["errors"] - {S2D}


def has_s2d(ev):
    return S2D in ev["errors"]


# ---------------------------------------------------------------------------
# 집계
# ---------------------------------------------------------------------------

def pct(n, d):
    return (n / d * 100) if d else 0.0


def recovery_stats(rows):
    """복구 시간 통계 — 미해결(해결X)은 duration이 없으므로 명시적으로 제외."""
    recs = [r["recovery"] for r in rows if r["recovery"] is not None and not r["unresolved"]]
    return {
        "recovered": len(recs),
        "avg": sum(recs, timedelta()) / len(recs) if recs else None,
        "med": sorted(recs)[len(recs) // 2] if recs else None,
        "unresolved": sum(1 for r in rows if r["unresolved"]),
    }


def main_stats(events, rows):
    """본 보고서 기준: 기능성 에러(Scan 2D 단독 제외) 렌즈."""
    n = len(events)
    err_events = [e for e in events if functional(e)]
    starts = [r["start"] for r in rows if r["start"]]
    st = {
        "raw_scans": len(rows),
        "events": n,
        "errors": len(err_events),
        "error_rate": pct(len(err_events), n),
        "lots": len({(r["layer"], r["lot"]) for r in rows}),
        "period": (min(starts), max(starts)) if starts else (None, None),
        "type_counts": Counter(t for e in err_events for t in functional(e)),
    }
    st.update(recovery_stats(rows))
    return st


def s2d_stats(events, rows):
    """2부 보고서 기준: Scan 2D Error 렌즈 (단독 vs 기능성 동반)."""
    n = len(events)
    s2d_events = [e for e in events if has_s2d(e)]
    solo = [e for e in s2d_events if not functional(e)]
    combined = [e for e in s2d_events if functional(e)]
    starts = [r["start"] for r in rows if r["start"]]
    return {
        "raw_scans": len(rows),
        "events": n,
        "s2d": len(s2d_events),
        "s2d_rate": pct(len(s2d_events), n),
        "solo": len(solo),
        "solo_rate": pct(len(solo), n),
        "combined": len(combined),
        "combined_rate": pct(len(combined), n),
        "period": (min(starts), max(starts)) if starts else (None, None),
        "co_types": Counter(t for e in combined for t in functional(e)),
    }


def layer_split(events, rows):
    ev_by, row_by = defaultdict(list), defaultdict(list)
    for e in events:
        ev_by[e["layer"]].append(e)
    for r in rows:
        row_by[r["layer"]].append(r)
    return {l: (ev_by[l], row_by[l]) for l in ev_by}


def weekly(events, start_date, end_date, is_hit):
    """주별(월요일 시작) 이벤트 집계. is_hit(event) → 분자 포함 여부."""
    weeks = defaultdict(lambda: {"events": 0, "hits": 0})
    for e in events:
        if not e["start"] or not (start_date <= e["start"].date() <= end_date):
            continue
        wk = e["start"].date() - timedelta(days=e["start"].weekday())
        weeks[wk]["events"] += 1
        weeks[wk]["hits"] += bool(is_hit(e))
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
    "Clean Reference Error": SERIES[2],
    "Scanning Multi recipe error": SERIES[4],
    "Camera Hardware Failure": SERIES[5],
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
    })
    return plt


def strip_axes(ax, axis="y"):
    ax.grid(axis=axis, color=GRID, linewidth=0.8)
    ax.grid(axis="x" if axis == "y" else "y", visible=False)
    ax.tick_params(length=0)


def stacked_bar(plt, machines, series, path, ylabel, legend_ncols=1):
    """series: list of (label, color, values). 상단에 합계 라벨."""
    fig, ax = plt.subplots(figsize=(8.2, 3.6), dpi=200)
    x = range(len(machines))
    bottoms = [0] * len(machines)
    for label, color, vals in series:
        ax.bar(x, vals, bottom=bottoms, width=0.62, color=color,
               edgecolor="white", linewidth=1.2, label=label)
        bottoms = [a + b for a, b in zip(bottoms, vals)]
    for i, tot in enumerate(bottoms):
        ax.annotate(f"{tot:,}", (i, tot), ha="center", va="bottom", fontsize=9,
                    color=INK2, xytext=(0, 3), textcoords="offset points")
    ax.set_xticks(list(x), machines)
    ax.tick_params(axis="x", labelcolor=INK2)
    ax.set_ylabel(ylabel)
    strip_axes(ax)
    ax.legend(loc="upper right", frameon=False, fontsize=9, ncols=legend_ncols,
              labelcolor=INK2)
    ax.set_ylim(0, max(bottoms) * 1.18)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def rate_bar(plt, machines, rates, path, color, label=None, avg=None):
    fig, ax = plt.subplots(figsize=(8.2, 3.3), dpi=200)
    x = range(len(machines))
    bars = ax.bar(x, rates, width=0.56, color=color)
    for b in bars:
        ax.annotate(f"{b.get_height():.1f}", (b.get_x() + b.get_width() / 2, b.get_height()),
                    ha="center", va="bottom", fontsize=9, color=INK2,
                    xytext=(0, 2), textcoords="offset points")
    if avg is not None:
        ax.axhline(avg, color=MUTED, linewidth=1.2, linestyle=(0, (4, 3)))
        ax.annotate(f"전체 평균 {avg:.1f}%", (len(machines) - 0.4, avg),
                    ha="right", va="bottom", fontsize=8.5, color=MUTED)
    ax.set_xticks(list(x), machines)
    ax.tick_params(axis="x", labelcolor=INK2)
    ax.set_ylabel(label or "비율 (%)")
    strip_axes(ax)
    ax.set_ylim(0, max(rates) * 1.25)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def htype_bar(plt, items, path, color_map=None, single_color=None, show_pct=True,
              width=8.2):
    """items: [(type, count)] 오름차순 정렬해 그림."""
    items = sorted(items, key=lambda x: x[1])
    labels = [TYPE_SHORT.get(t, t) for t, _ in items]
    vals = [v for _, v in items]
    colors = ([color_map[t] for t, _ in items] if color_map else single_color)
    total = sum(vals)
    fig, ax = plt.subplots(figsize=(width, 0.7 + 0.5 * len(items)), dpi=200)
    bars = ax.barh(labels, vals, height=0.56, color=colors)
    for b, v in zip(bars, vals):
        txt = f"{v:,}건 ({v / total * 100:.1f}%)" if show_pct else f"{v:,}건"
        ax.annotate(txt, (b.get_width(), b.get_y() + b.get_height() / 2),
                    va="center", ha="left", fontsize=9, color=INK2,
                    xytext=(4, 0), textcoords="offset points")
    ax.tick_params(axis="y", labelcolor=INK2, labelsize=10)
    strip_axes(ax, axis="x")
    ax.set_xlim(0, max(vals) * 1.25)
    ax.set_xlabel("발생 건수 (이벤트)")
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def heatmap(plt, machines, cell_fn, layers, path, cbar_label):
    """cell_fn(machine, layer) → (rate, n) 또는 None."""
    import matplotlib.colors as mcolors
    fig, ax = plt.subplots(figsize=(8.2, 4.0), dpi=200)
    cmap = mcolors.LinearSegmentedColormap.from_list("seq_blue", SEQ)
    cells = {}
    for m in machines:
        for l in layers:
            v = cell_fn(m, l)
            if v is not None:
                cells[(m, l)] = v
    vmax = max((v for v in cells.values()), default=1) or 1
    for yi, m in enumerate(machines):
        for xi, l in enumerate(layers):
            v = cells.get((m, l))
            if v is None:
                ax.add_patch(plt.Rectangle((xi, yi), 0.94, 0.94, facecolor="#f0efec"))
                ax.text(xi + 0.47, yi + 0.47, "–", ha="center", va="center",
                        fontsize=9, color=MUTED)
            else:
                ax.add_patch(plt.Rectangle((xi, yi), 0.94, 0.94,
                                           facecolor=cmap(v / vmax)))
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
    cb.set_label(cbar_label, color=INK2, fontsize=9, rotation=270, labelpad=14)
    cb.ax.tick_params(labelsize=8, labelcolor=MUTED, length=0)
    cb.outline.set_visible(False)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def weekly_chart(plt, weeks, path, line_label, line_color):
    labels = [f"{wk.month}/{wk.day}" for wk in weeks]
    rates = [pct(w["hits"], w["events"]) for w in weeks.values()]
    vols = [w["events"] for w in weeks.values()]
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 4.4), dpi=200,
                                   height_ratios=[2.2, 1], sharex=True)
    x = range(len(labels))
    ax1.plot(x, rates, color=line_color, linewidth=2, marker="o", markersize=5,
             label=line_label)
    for xi, v in zip(x, rates):
        ax1.annotate(f"{v:.1f}", (xi, v), ha="center", va="bottom", fontsize=8,
                     color=INK2, xytext=(0, 5), textcoords="offset points")
    ax1.set_ylabel("비율 (%)")
    strip_axes(ax1)
    ax1.legend(loc="upper left", frameon=False, fontsize=9, labelcolor=INK2)
    ax1.set_ylim(0, max(rates) * 1.35 if max(rates) else 1)
    ax2.bar(x, vols, width=0.55, color=SEQ[3])
    for xi, v in zip(x, vols):
        ax2.annotate(f"{v}", (xi, v), ha="center", va="bottom", fontsize=7.5,
                     color=MUTED, xytext=(0, 1), textcoords="offset points")
    ax2.set_ylabel("이벤트 수")
    ax2.set_xticks(list(x), labels)
    ax2.tick_params(axis="x", labelcolor=INK2, labelsize=8.5)
    strip_axes(ax2)
    ax2.set_xlabel("주 시작일 (월요일 기준)")
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


# ---------------------------------------------------------------------------
# DOCX 공통 헬퍼
# ---------------------------------------------------------------------------

HEADER_BG = "2F5496"
ZEBRA_BG = "F2F2F2"
WARN_BG = "FDE9E8"
NOTE_BG = "EEF3FB"


class ReportDoc:
    def __init__(self):
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Cm, Pt, RGBColor
        self.qn = qn
        self.Pt, self.Cm, self.RGBColor = Pt, Cm, RGBColor
        self.doc = Document()

        def set_kr(style, size=None, bold=None, color=None):
            style.font.name = "맑은 고딕"
            style.element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
            if size:
                style.font.size = Pt(size)
            if bold is not None:
                style.font.bold = bold
            if color:
                style.font.color.rgb = RGBColor.from_string(color)

        set_kr(self.doc.styles["Normal"], size=10)
        set_kr(self.doc.styles["Title"], size=22, bold=True, color="1F3864")
        set_kr(self.doc.styles["Heading 1"], size=15, bold=True, color="1F3864")
        set_kr(self.doc.styles["Heading 2"], size=12, bold=True, color="2F5496")
        for sec in self.doc.sections:
            sec.top_margin = sec.bottom_margin = Cm(1.8)
            sec.left_margin = sec.right_margin = Cm(1.9)

    def _run(self, p, text, size=9, bold=False, color=None):
        run = p.add_run(str(text))
        run.font.size = self.Pt(size)
        run.font.bold = bold
        run.font.name = "맑은 고딕"
        run._element.rPr.rFonts.set(self.qn("w:eastAsia"), "맑은 고딕")
        if color:
            run.font.color.rgb = self.RGBColor.from_string(color)
        return run

    def shade(self, cell, hexcolor):
        from docx.oxml import OxmlElement
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(self.qn("w:val"), "clear")
        shd.set(self.qn("w:fill"), hexcolor)
        tcPr.append(shd)

    def cell_text(self, cell, text, bold=False, color=None, size=9, align="center"):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER,
                       "left": WD_ALIGN_PARAGRAPH.LEFT,
                       "right": WD_ALIGN_PARAGRAPH.RIGHT}[align]
        self._run(p, text, size=size, bold=bold, color=color)

    def table(self, headers, rows, col_widths=None, highlight=None, zebra=True):
        from docx.enum.table import WD_TABLE_ALIGNMENT
        t = self.doc.add_table(rows=len(rows) + 1, cols=len(headers))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.style = "Table Grid"
        for j, h in enumerate(headers):
            c = t.cell(0, j)
            self.shade(c, HEADER_BG)
            self.cell_text(c, h, bold=True, color="FFFFFF")
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                c = t.cell(i + 1, j)
                hl = highlight and (i, j) in highlight
                if hl:
                    self.shade(c, WARN_BG)
                elif zebra and i % 2 == 1:
                    self.shade(c, ZEBRA_BG)
                self.cell_text(c, v, bold=bool(hl),
                               color="C00000" if hl else None,
                               align="left" if j == 0 else "center")
        if col_widths:
            for j, w in enumerate(col_widths):
                for row in t.rows:
                    row.cells[j].width = self.Cm(w)
        return t

    def picture(self, path, width_cm):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(path, width=self.Cm(width_cm))

    def caption(self, text):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self._run(p, text, size=8.5, color="898781")

    def note_box(self, lines):
        t = self.doc.add_table(rows=1, cols=1)
        t.style = "Table Grid"
        c = t.cell(0, 0)
        self.shade(c, NOTE_BG)
        c.text = ""
        for i, (head, body) in enumerate(lines):
            p = c.paragraphs[0] if i == 0 else c.add_paragraph()
            self._run(p, head, size=9, bold=True)
            self._run(p, body, size=9)

    def para(self, text, style=None, size=10):
        p = self.doc.add_paragraph(style=style)
        self._run(p, text, size=size)
        return p

    def title_block(self, title, meta):
        self.doc.add_paragraph()
        self.doc.add_heading(title, 0)
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        p = self.doc.add_paragraph()
        self._run(p, meta, size=10, color="52514E")
        self.doc.add_paragraph()

    def save(self, path):
        self.doc.save(path)


# ---------------------------------------------------------------------------
# 본 보고서 (기능성 에러)
# ---------------------------------------------------------------------------

def build_main_report(machines, ev_by_m, rows_by_m, layers_union, chart_dir, out_docx):
    stats = {m: main_stats(ev_by_m[m], rows_by_m[m]) for m in machines}
    all_events = [e for m in machines for e in ev_by_m[m]]
    all_rows = [r for m in machines for r in rows_by_m[m]]
    total = main_stats(all_events, all_rows)
    per_layers = {m: {l: main_stats(ev, rw)
                      for l, (ev, rw) in layer_split(ev_by_m[m], rows_by_m[m]).items()}
                  for m in machines}
    weeks = weekly(all_events, datetime(2026, 5, 1).date(), datetime(2026, 7, 9).date(),
                   lambda e: functional(e))
    p_min = min(s["period"][0] for s in stats.values())
    p_max = max(s["period"][1] for s in stats.values())
    rate_max_m = max(machines, key=lambda m: stats[m]["error_rate"])
    top2 = sorted(total["type_counts"].items(), key=lambda x: -x[1])[:2]

    d = ReportDoc()
    d.title_block(
        "AOI 장비 스캔 이력 분석 보고서 — 본편 (기능성 에러)",
        f"분석 기간: {p_min:%Y년 %m월 %d일} ~ {p_max:%Y년 %m월 %d일}   |   "
        f"대상 장비: 17~25호기 (9대)   |   작성일: {datetime.now():%Y년 %m월 %d일}")

    d.note_box([
        ("데이터 출처  ", "각 AOI 장비 BatchReport를 정리한 스캔 이력 엑셀 9개 파일 "
                     "(전체_시간순 시트). Layer 미확정(확인필요) 이력은 제외하였다."),
        ("집계 단위: 이벤트  ", "같은 LOT에서 동일한 결과(동일 에러 조합 또는 정상)로 "
                        "연속 스캔된 경우 1건의 이벤트로 축약하였다 (예: 같은 에러로 "
                        "5회 연속 재시도 = 에러 1건). 서로 다른 결과가 번갈아 나오면 "
                        "각각 집계한다. 정상 스캔도 동일 규칙을 적용한다."),
        ("에러율 (기능성 에러 기준)  ", "Scan 2D Error 단독 발생 이벤트는 정상으로 "
                             "취급한다. 단, Alignment Error 등 기능성 에러와 동시에 "
                             "발생한 이벤트는 절대 정상으로 보지 않고 해당 기능성 "
                             "에러로 집계한다. Scan 2D Error 자체의 분석은 별도 "
                             "2부 보고서에서 다룬다."),
        ("복구 시간  ", "미해결(해결X) 건은 복구 시간 통계에서 제외하고 미해결 건수로 "
                   "별도 집계하였다."),
        ("장비별 데이터 시작 시점 상이  ", "17호기는 2월 말부터, 24·25호기는 5월 중순부터 "
                                "데이터가 존재하므로 누적 건수의 단순 비교에는 주의가 필요하다."),
    ])
    d.doc.add_paragraph()

    # 1. 전체 요약
    d.doc.add_heading("1. 전체 요약", 1)
    kpi_rows = [
        ["원시 스캔 건수", f"{total['raw_scans']:,}건 (9대 합계)"],
        ["이벤트 수 (연속 중복 제거)", f"{total['events']:,}건"],
        ["기능성 에러 이벤트", f"{total['errors']:,}건  —  에러율 {total['error_rate']:.1f}%"],
        ["최다 에러 유형", " / ".join(f"{t} ({c}건)" for t, c in top2)],
        ["에러율 최고 장비", f"{rate_max_m} ({stats[rate_max_m]['error_rate']:.1f}%)"],
        ["미해결(해결X) 에러", f"{total['unresolved']}건 (복구 시간 통계에서 제외)"],
        ["복구 소요 시간", f"중앙값 {fmt_td(total['med'])} / 평균 {fmt_td(total['avg'])} "
                       f"(복구 확인 {total['recovered']}건)"],
    ]
    d.table(["구분", "값"], kpi_rows, col_widths=[6.5, 10.5])
    d.doc.add_paragraph()

    d.picture(os.path.join(chart_dir, "m1_volume.png"), 16.4)
    d.caption("그림 1. 장비별 이벤트 구성 — 정상(Scan 2D 단독 포함) vs 기능성 에러")
    d.picture(os.path.join(chart_dir, "m2_rate.png"), 16.4)
    d.caption("그림 2. 장비별 기능성 에러율 (이벤트 기준)")

    d.doc.add_heading("1.1 장비별 종합 현황", 2)
    head = ["장비", "시작일", "원시 스캔", "이벤트", "에러", "에러율", "미해결", "복구 중앙값"]
    rows_tbl, hl = [], set()
    for i, m in enumerate(machines):
        s = stats[m]
        rows_tbl.append([m, f"{s['period'][0]:%m/%d}", f"{s['raw_scans']:,}",
                         f"{s['events']:,}", f"{s['errors']}", f"{s['error_rate']:.1f}%",
                         f"{s['unresolved']}", fmt_td(s["med"])])
        if s["error_rate"] >= total["error_rate"] * 1.3:
            hl.add((i, 5))
    rows_tbl.append(["전체", f"{p_min:%m/%d}", f"{total['raw_scans']:,}",
                     f"{total['events']:,}", f"{total['errors']}",
                     f"{total['error_rate']:.1f}%", f"{total['unresolved']}",
                     fmt_td(total["med"])])
    d.table(head, rows_tbl, highlight=hl,
            col_widths=[1.8, 1.7, 2.1, 1.9, 1.6, 1.9, 1.6, 2.6])
    d.caption("표 1. 장비별 종합 현황 — 붉은 셀은 전체 평균 대비 1.3배 이상 높은 에러율")
    d.doc.add_page_break()

    # 2. 에러 유형 분석
    d.doc.add_heading("2. 에러 유형 분석", 1)
    d.para("복합 발생(한 이벤트에서 2개 이상 기능성 에러)은 유형별로 각각 1건으로 "
           "집계하였다. Scan 2D Error는 본편 집계에서 제외되며 2부 보고서에서 다룬다.")
    d.picture(os.path.join(chart_dir, "m3_types.png"), 15.0)
    d.caption("그림 3. 기능성 에러 유형 분포 (9대 합계, 이벤트 기준)")
    d.picture(os.path.join(chart_dir, "m4_machine_type.png"), 16.4)
    d.caption("그림 4. 장비별 기능성 에러 유형 구성")

    d.doc.add_heading("2.1 에러 유형별 발생 건수 (장비 × 유형)", 2)
    active = [t for t in FUNCTIONAL_ORDER if total["type_counts"].get(t, 0)]
    head = ["장비"] + [TYPE_SHORT[t] for t in active] + ["합계"]
    rows_tbl = []
    for m in machines:
        tc = stats[m]["type_counts"]
        rows_tbl.append([m] + [f"{tc.get(t, 0) or '–'}" for t in active]
                        + [f"{sum(tc.values())}"])
    tc = total["type_counts"]
    rows_tbl.append(["전체"] + [f"{tc.get(t, 0)}" for t in active] + [f"{sum(tc.values())}"])
    d.table(head, rows_tbl)
    d.caption("표 2. 장비 × 기능성 에러 유형 발생 건수")
    d.doc.add_paragraph()

    d.doc.add_heading("2.2 Layer별 에러율", 2)
    d.picture(os.path.join(chart_dir, "m5_heatmap.png"), 16.4)
    d.caption("그림 5. 장비 × Layer 기능성 에러율 히트맵 ('–'는 해당 장비에 이력 없음)")
    d.doc.add_page_break()

    # 3. 주별 추이
    d.doc.add_heading("3. 주별 추이 (2026년 5월 ~ 7월)", 1)
    d.para("5월 1일 ~ 7월 9일 구간을 주 단위(월요일 시작)로 집계하였다. "
           "9대 전체 이벤트 기준이며, 5월 중순부터는 9대 모두 가동 중이다.")
    d.picture(os.path.join(chart_dir, "m6_weekly.png"), 16.4)
    d.caption("그림 6. 주별 기능성 에러율 추이(상) 및 이벤트 물량(하)")
    head = ["주 시작일", "이벤트", "기능성 에러", "에러율"]
    rows_tbl = [[f"{wk:%m/%d} 주", f"{w['events']}", f"{w['hits']}",
                 f"{pct(w['hits'], w['events']):.1f}%"] for wk, w in weeks.items()]
    d.table(head, rows_tbl)
    d.caption("표 3. 주별 집계 (5/1 ~ 7/9, Batch 시작 시각 기준)")
    d.doc.add_page_break()

    # 4. 장비별 상세
    d.doc.add_heading("4. 장비별 상세", 1)
    for mi, m in enumerate(machines):
        s = stats[m]
        d.doc.add_heading(f"4.{mi + 1} {m}", 2)
        head = ["데이터 기간", "원시 스캔", "이벤트", "에러", "에러율", "미해결", "복구 중앙값"]
        d.table(head, [[f"{s['period'][0]:%m/%d} ~ {s['period'][1]:%m/%d}",
                        f"{s['raw_scans']:,}", f"{s['events']:,}", f"{s['errors']}",
                        f"{s['error_rate']:.1f}%", f"{s['unresolved']}",
                        fmt_td(s["med"])]], zebra=False)
        d.doc.add_paragraph()
        mini = os.path.join(chart_dir, f"m_mini_{m}.png")
        if os.path.exists(mini):
            d.picture(mini, 11.0)
            d.caption(f"그림 7-{mi + 1}. {m} 기능성 에러 유형 구성")
        head = ["Layer", "이벤트", "에러", "에러율", "미해결"]
        rows_tbl, hl = [], set()
        ls = per_layers[m]
        for i, l in enumerate([l for l in layers_union if l in ls]):
            x = ls[l]
            rows_tbl.append([l, f"{x['events']}", f"{x['errors']}",
                             f"{x['error_rate']:.1f}%", f"{x['unresolved']}"])
            if x["events"] >= 10 and x["error_rate"] >= s["error_rate"] * 1.5:
                hl.add((i, 3))
        d.table(head, rows_tbl, highlight=hl)
        d.caption(f"표 4-{mi + 1}. {m} Layer별 현황 — 붉은 셀은 장비 평균 대비 "
                  "1.5배 이상 (10건 이상 Layer)")
        if mi < len(machines) - 1:
            d.doc.add_page_break()
    d.doc.add_page_break()

    # 5. 결론
    d.doc.add_heading("5. 결론 및 특이사항", 1)
    unres = [m for m in sorted(machines, key=lambda m: -stats[m]["unresolved"])
             if stats[m]["unresolved"] > 0][:3]
    wk_items = list(weeks.items())
    recent = wk_items[-3:-1] if len(wk_items) > 3 else wk_items
    recent_rate = pct(sum(w["hits"] for _, w in recent),
                      sum(w["events"] for _, w in recent))
    bullets = [
        f"원시 스캔 {total['raw_scans']:,}건은 연속 중복 제거 후 {total['events']:,}건의 "
        f"이벤트로 축약되었으며, 이 중 기능성 에러는 {total['errors']:,}건"
        f"(에러율 {total['error_rate']:.1f}%)이다.",
        f"기능성 에러 유형은 {TYPE_SHORT[top2[0][0]]}({top2[0][1]}건)가 "
        f"{pct(top2[0][1], sum(tc.values())):.0f}%로 압도적이며, 그 다음이 "
        f"{TYPE_SHORT[top2[1][0]]}({top2[1][1]}건)이다.",
        f"장비별로는 {rate_max_m}(에러율 {stats[rate_max_m]['error_rate']:.1f}%)가 "
        f"전체 평균({total['error_rate']:.1f}%)을 크게 상회하여 점검 우선순위가 높다.",
        f"미해결(해결X) 에러는 총 {total['unresolved']}건이며 "
        + ((", ".join("{}({}건)".format(m, stats[m]["unresolved"]) for m in unres)
            + " 순으로 많다. ") if unres else "") +
        "해당 LOT는 마지막 스캔까지 정상 복구가 확인되지 않았으므로 개별 확인이 필요하다.",
        f"최근 2주(직전 완결 주 기준) 기능성 에러율은 {recent_rate:.1f}%로 전체 기간 "
        f"평균({total['error_rate']:.1f}%) 대비 "
        f"{'높아 추세 관리가 필요하다' if recent_rate > total['error_rate'] else '낮거나 유사한 수준이다'}.",
        f"에러 복구까지 중앙값 기준 {fmt_td(total['med'])}가 소요되었다 (복구 시각이 "
        f"확인된 {total['recovered']}건 기준, 미해결 건 제외. 평균은 일 단위 장기 "
        f"체류 건의 영향으로 {fmt_td(total['avg'])}).",
    ]
    for b in bullets:
        d.para(b, style="List Bullet")
    d.save(out_docx)
    return stats, total, per_layers, weeks


def main_report_charts(plt, machines, stats, total, per_layers, weeks, layers_union, chart_dir):
    normal = [stats[m]["events"] - stats[m]["errors"] for m in machines]
    errors = [stats[m]["errors"] for m in machines]
    stacked_bar(plt, machines,
                [("정상 (Scan 2D 단독 포함)", BASE, normal),
                 ("기능성 에러", CRIT, errors)],
                os.path.join(chart_dir, "m1_volume.png"), "이벤트 수")
    rate_bar(plt, machines, [stats[m]["error_rate"] for m in machines],
             os.path.join(chart_dir, "m2_rate.png"), SERIES[0],
             label="기능성 에러율 (%)", avg=total["error_rate"])
    htype_bar(plt, [(t, c) for t, c in total["type_counts"].items()],
              os.path.join(chart_dir, "m3_types.png"), color_map=None,
              single_color=SERIES[0])
    series = []
    for t in FUNCTIONAL_ORDER:
        vals = [stats[m]["type_counts"].get(t, 0) for m in machines]
        if any(vals):
            series.append((TYPE_SHORT[t], TYPE_COLORS[t], vals))
    stacked_bar(plt, machines, series,
                os.path.join(chart_dir, "m4_machine_type.png"), "에러 발생 건수",
                legend_ncols=2)

    def cell(m, l):
        s = per_layers[m].get(l)
        return s["error_rate"] if s else None
    heatmap(plt, machines, cell, layers_union,
            os.path.join(chart_dir, "m5_heatmap.png"), "기능성 에러율 (%)")
    weekly_chart(plt, weeks, os.path.join(chart_dir, "m6_weekly.png"),
                 "기능성 에러율", SERIES[0])
    for m in machines:
        items = [(t, c) for t, c in stats[m]["type_counts"].items()]
        if items:
            htype_bar(plt, items, os.path.join(chart_dir, f"m_mini_{m}.png"),
                      color_map=TYPE_COLORS, show_pct=False, width=6.4)


# ---------------------------------------------------------------------------
# 2부 보고서 (Scan 2D Error 전용)
# ---------------------------------------------------------------------------

def build_s2d_report(machines, ev_by_m, rows_by_m, layers_union, chart_dir, out_docx):
    stats = {m: s2d_stats(ev_by_m[m], rows_by_m[m]) for m in machines}
    all_events = [e for m in machines for e in ev_by_m[m]]
    all_rows = [r for m in machines for r in rows_by_m[m]]
    total = s2d_stats(all_events, all_rows)
    per_layers = {m: {l: s2d_stats(ev, rw)
                      for l, (ev, rw) in layer_split(ev_by_m[m], rows_by_m[m]).items()}
                  for m in machines}
    weeks = weekly(all_events, datetime(2026, 5, 1).date(), datetime(2026, 7, 9).date(),
                   has_s2d)
    p_min = min(s["period"][0] for s in stats.values())
    p_max = max(s["period"][1] for s in stats.values())
    rate_max_m = max(machines, key=lambda m: stats[m]["s2d_rate"])

    d = ReportDoc()
    d.title_block(
        "AOI 장비 Scan 2D Error 분석 보고서 — 2부",
        f"분석 기간: {p_min:%Y년 %m월 %d일} ~ {p_max:%Y년 %m월 %d일}   |   "
        f"대상 장비: 17~25호기 (9대)   |   작성일: {datetime.now():%Y년 %m월 %d일}")

    d.note_box([
        ("보고서 범위  ", "본편(기능성 에러 분석)에서 정상으로 취급한 Scan 2D Error를 "
                    "전용으로 분석한다. 집계 단위(이벤트 축약), 데이터 출처, 제외 "
                    "기준은 본편과 동일하다."),
        ("단독 vs 동반  ", "'단독'은 Scan 2D Error만 감지된 이벤트, '기능성 동반'은 "
                     "Alignment Error 등 기능성 에러와 함께 감지된 이벤트다. 동반 "
                     "이벤트는 본편에서 해당 기능성 에러로 이미 집계되었으며, 여기서는 "
                     "Scan 2D 관점의 전체 그림을 위해 구분 포함한다."),
    ])
    d.doc.add_paragraph()

    # 1. 전체 요약
    d.doc.add_heading("1. 전체 요약", 1)
    kpi_rows = [
        ["이벤트 수 (연속 중복 제거)", f"{total['events']:,}건 (9대 합계)"],
        ["Scan 2D Error 이벤트", f"{total['s2d']:,}건  —  발생률 {total['s2d_rate']:.1f}%"],
        ["  └ 단독 발생", f"{total['solo']:,}건 ({total['solo_rate']:.1f}%)"],
        ["  └ 기능성 에러 동반", f"{total['combined']:,}건 ({total['combined_rate']:.1f}%)"],
        ["발생률 최고 장비", f"{rate_max_m} ({stats[rate_max_m]['s2d_rate']:.1f}%)"],
        ["동반 시 최다 기능성 에러", " / ".join(
            f"{TYPE_SHORT[t]} ({c}건)" for t, c in total["co_types"].most_common(2)) or "–"],
    ]
    d.table(["구분", "값"], kpi_rows, col_widths=[6.5, 10.5])
    d.doc.add_paragraph()

    d.picture(os.path.join(chart_dir, "s1_volume.png"), 16.4)
    d.caption("그림 1. 장비별 Scan 2D Error 이벤트 — 단독 vs 기능성 에러 동반")
    d.picture(os.path.join(chart_dir, "s2_rate.png"), 16.4)
    d.caption("그림 2. 장비별 Scan 2D Error 발생률 (이벤트 기준)")

    d.doc.add_heading("1.1 장비별 현황", 2)
    head = ["장비", "이벤트", "Scan 2D", "발생률", "단독", "기능성 동반", "동반 유형(상위)"]
    rows_tbl, hl = [], set()
    for i, m in enumerate(machines):
        s = stats[m]
        co = ", ".join(TYPE_SHORT[t] for t, _ in s["co_types"].most_common(2)) or "–"
        rows_tbl.append([m, f"{s['events']:,}", f"{s['s2d']}", f"{s['s2d_rate']:.1f}%",
                         f"{s['solo']}", f"{s['combined']}", co])
        if s["s2d_rate"] >= total["s2d_rate"] * 1.3:
            hl.add((i, 3))
    rows_tbl.append(["전체", f"{total['events']:,}", f"{total['s2d']}",
                     f"{total['s2d_rate']:.1f}%", f"{total['solo']}",
                     f"{total['combined']}", ", ".join(
                         TYPE_SHORT[t] for t, _ in total["co_types"].most_common(2)) or "–"])
    d.table(head, rows_tbl, highlight=hl,
            col_widths=[1.8, 2.0, 1.9, 2.0, 1.7, 2.2, 4.0])
    d.caption("표 1. 장비별 Scan 2D Error 현황 — 붉은 셀은 전체 평균 대비 1.3배 이상")
    d.doc.add_page_break()

    # 2. Layer별
    d.doc.add_heading("2. Layer별 발생률", 1)
    d.picture(os.path.join(chart_dir, "s3_heatmap.png"), 16.4)
    d.caption("그림 3. 장비 × Layer Scan 2D Error 발생률 히트맵 ('–'는 이력 없음)")

    head = ["Layer", "이벤트", "Scan 2D", "발생률", "단독", "기능성 동반"]
    agg = defaultdict(lambda: {"events": 0, "s2d": 0, "solo": 0, "combined": 0})
    for m in machines:
        for l, s in per_layers[m].items():
            a = agg[l]
            a["events"] += s["events"]
            a["s2d"] += s["s2d"]
            a["solo"] += s["solo"]
            a["combined"] += s["combined"]
    rows_tbl = []
    for l in [l for l in layers_union if l in agg]:
        a = agg[l]
        rows_tbl.append([l, f"{a['events']:,}", f"{a['s2d']}",
                         f"{pct(a['s2d'], a['events']):.1f}%",
                         f"{a['solo']}", f"{a['combined']}"])
    d.table(head, rows_tbl)
    d.caption("표 2. Layer별 Scan 2D Error 집계 (9대 합계)")
    d.doc.add_page_break()

    # 3. 주별 추이
    d.doc.add_heading("3. 주별 추이 (2026년 5월 ~ 7월)", 1)
    d.picture(os.path.join(chart_dir, "s4_weekly.png"), 16.4)
    d.caption("그림 4. 주별 Scan 2D Error 발생률 추이(상) 및 이벤트 물량(하)")
    head = ["주 시작일", "이벤트", "Scan 2D", "발생률"]
    rows_tbl = [[f"{wk:%m/%d} 주", f"{w['events']}", f"{w['hits']}",
                 f"{pct(w['hits'], w['events']):.1f}%"] for wk, w in weeks.items()]
    d.table(head, rows_tbl)
    d.caption("표 3. 주별 집계 (5/1 ~ 7/9, Batch 시작 시각 기준)")
    d.doc.add_page_break()

    # 4. 결론
    d.doc.add_heading("4. 결론 및 특이사항", 1)
    top3 = sorted(machines, key=lambda m: -stats[m]["s2d_rate"])[:3]
    lay_top = sorted(((l, pct(a["s2d"], a["events"]), a["s2d"]) for l, a in agg.items()
                      if a["events"] >= 30), key=lambda x: -x[1])[:2]
    wk_items = list(weeks.items())
    recent = wk_items[-3:-1] if len(wk_items) > 3 else wk_items
    recent_rate = pct(sum(w["hits"] for _, w in recent),
                      sum(w["events"] for _, w in recent))
    bullets = [
        f"전체 {total['events']:,}건 이벤트 중 Scan 2D Error가 감지된 이벤트는 "
        f"{total['s2d']:,}건(발생률 {total['s2d_rate']:.1f}%)이며, 이 중 단독 발생이 "
        f"{total['solo']}건({pct(total['solo'], total['s2d']):.0f}%), 기능성 에러 "
        f"동반이 {total['combined']}건({pct(total['combined'], total['s2d']):.0f}%)이다.",
        "발생률 상위 장비는 " + ", ".join(
            f"{m}({stats[m]['s2d_rate']:.1f}%)" for m in top3) +
        f" 순이며, 전체 평균은 {total['s2d_rate']:.1f}%이다.",
        ("Layer 중에서는 " + ", ".join(f"{l}({r:.1f}%, {c}건)" for l, r, c in lay_top) +
         " 에서 발생률이 높다 (30건 이상 Layer 기준).") if lay_top else
        "Layer별 유의미한 편중은 확인되지 않았다.",
        f"기능성 에러 동반 시 가장 많이 함께 나타난 유형은 " + ", ".join(
            f"{TYPE_SHORT[t]}({c}건)" for t, c in total["co_types"].most_common(2)) +
        " 로, 동반 발생 건은 본편 보고서에서 해당 기능성 에러로 집계되었다.",
        f"최근 2주(직전 완결 주 기준) 발생률은 {recent_rate:.1f}%로 전체 기간 "
        f"평균({total['s2d_rate']:.1f}%) 대비 "
        f"{'높아 추세 관리가 필요하다' if recent_rate > total['s2d_rate'] else '낮거나 유사한 수준이다'}.",
    ]
    for b in bullets:
        d.para(b, style="List Bullet")
    d.save(out_docx)
    return stats, total, per_layers, weeks


def s2d_report_charts(plt, machines, stats, total, per_layers, weeks, layers_union, chart_dir):
    solo = [stats[m]["solo"] for m in machines]
    combined = [stats[m]["combined"] for m in machines]
    stacked_bar(plt, machines,
                [("단독 발생", SERIES[1], solo),
                 ("기능성 에러 동반", SERIES[4], combined)],
                os.path.join(chart_dir, "s1_volume.png"), "Scan 2D 이벤트 수")
    rate_bar(plt, machines, [stats[m]["s2d_rate"] for m in machines],
             os.path.join(chart_dir, "s2_rate.png"), SERIES[1],
             label="Scan 2D 발생률 (%)", avg=total["s2d_rate"])

    def cell(m, l):
        s = per_layers[m].get(l)
        return s["s2d_rate"] if s else None
    heatmap(plt, machines, cell, layers_union,
            os.path.join(chart_dir, "s3_heatmap.png"), "Scan 2D 발생률 (%)")
    weekly_chart(plt, weeks, os.path.join(chart_dir, "s4_weekly.png"),
                 "Scan 2D 발생률", SERIES[1])


# ---------------------------------------------------------------------------
# PDF 변환
# ---------------------------------------------------------------------------

def docx_to_pdf(docx_paths, out_dir):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice(soffice)가 필요합니다: apt-get install libreoffice-writer")
    with tempfile.TemporaryDirectory() as profile:
        env = dict(os.environ, HOME=profile)
        cmd = [soffice, "--headless", f"-env:UserInstallation=file://{profile}/lo",
               "--convert-to", "pdf", "--outdir", out_dir] + list(docx_paths)
        subprocess.run(cmd, check=True, env=env, capture_output=True, timeout=300)
    return [os.path.join(out_dir, os.path.splitext(os.path.basename(p))[0] + ".pdf")
            for p in docx_paths]


# ---------------------------------------------------------------------------
# 실행
# ---------------------------------------------------------------------------

def main():
    base = os.path.dirname(os.path.abspath(__file__))
    build_dir = os.path.join(base, "_build")
    chart_dir = os.path.join(build_dir, "charts")
    os.makedirs(chart_dir, exist_ok=True)

    rows_by_m = load_all(base)
    machines = list(rows_by_m.keys())
    ev_by_m = {m: dedupe_events(rows) for m, rows in rows_by_m.items()}
    layers_union = sorted({r["layer"] for rows in rows_by_m.values() for r in rows},
                          key=lambda l: (not l.startswith("PI"), l))

    # 검증: 축약된 행수 합 == 원시 행수, 축약 사례 출력
    print("=== 이벤트 축약 검증 ===")
    for m in machines:
        rows, evs = rows_by_m[m], ev_by_m[m]
        assert sum(e["n_rows"] for e in evs) == len(rows), m
        print(f"{m}: 원시 {len(rows)}행 → 이벤트 {len(evs)}건 "
              f"(축약 {len(rows) - len(evs)}행)")
    sample = max((e for m in machines for e in ev_by_m[m] if e["errors"]),
                 key=lambda e: e["n_rows"])
    print(f"최다 축약 사례: {sample['lot']} / {sample['layer']} — "
          f"{sorted(sample['errors'])} 연속 {sample['n_rows']}회 → 1건")

    plt = setup_matplotlib()

    # 본 보고서
    m_stats = {m: main_stats(ev_by_m[m], rows_by_m[m]) for m in machines}
    all_ev = [e for m in machines for e in ev_by_m[m]]
    all_rows = [r for m in machines for r in rows_by_m[m]]
    m_total = main_stats(all_ev, all_rows)
    m_layers = {m: {l: main_stats(ev, rw)
                    for l, (ev, rw) in layer_split(ev_by_m[m], rows_by_m[m]).items()}
                for m in machines}
    m_weeks = weekly(all_ev, datetime(2026, 5, 1).date(), datetime(2026, 7, 9).date(),
                     lambda e: functional(e))
    main_report_charts(plt, machines, m_stats, m_total, m_layers, m_weeks,
                       layers_union, chart_dir)
    main_docx = os.path.join(build_dir, "AOI_Scan_Report.docx")
    build_main_report(machines, ev_by_m, rows_by_m, layers_union, chart_dir, main_docx)
    print(f"본편: 이벤트 {m_total['events']} / 기능성 에러 {m_total['errors']} "
          f"({m_total['error_rate']:.1f}%) / 유형 {dict(m_total['type_counts'])}")

    # 2부 보고서
    s_stats = {m: s2d_stats(ev_by_m[m], rows_by_m[m]) for m in machines}
    s_total = s2d_stats(all_ev, all_rows)
    s_layers = {m: {l: s2d_stats(ev, rw)
                    for l, (ev, rw) in layer_split(ev_by_m[m], rows_by_m[m]).items()}
                for m in machines}
    s_weeks = weekly(all_ev, datetime(2026, 5, 1).date(), datetime(2026, 7, 9).date(),
                     has_s2d)
    s2d_report_charts(plt, machines, s_stats, s_total, s_layers, s_weeks,
                      layers_union, chart_dir)
    s2d_docx = os.path.join(build_dir, "AOI_Scan2D_Report.docx")
    build_s2d_report(machines, ev_by_m, rows_by_m, layers_union, chart_dir, s2d_docx)
    print(f"2부: Scan 2D {s_total['s2d']}건 ({s_total['s2d_rate']:.1f}%) — "
          f"단독 {s_total['solo']} / 동반 {s_total['combined']}")

    pdfs = docx_to_pdf([main_docx, s2d_docx], base)
    for p in pdfs:
        print("PDF 생성 완료:", p)


if __name__ == "__main__":
    main()
