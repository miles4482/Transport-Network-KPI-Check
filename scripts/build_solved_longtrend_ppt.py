#!/usr/bin/env python3
"""Solved urgent sites on the long TX and OSS trend, through 9 Dec 2026.

Population is UrgentTxBWInc from FEGE_Choked_Flat_Sites_v91.xlsx
(5–7 Oct 2026): Severe and High, busy hours heavily capped.

A site is solved now only when the long trend agrees on both sides:
- daily RxMaxSpeed left the October ceiling and the 3–9 Dec median is
  still at least 15 Mbit/s and 15% above 5–7 Oct, and at least 10 Mbit/s
  above the October stuck level. The December minimum stays above that
  stuck level.
- daily DL user throughput on 3–9 Dec is at least 1 Mbps and 10% above
  5–7 Oct, and at least 0.3 Mbps above the September average, so a weak
  October week is not counted as a gain.
- daily data volume on 3–9 Dec did not fall by more than 5% versus 5–7 Oct.

Charts use the same PowerPoint layout as the Dhaka comparison deck:
daily FEGE on the left, daily OSS volume and throughput on the right,
and a black line on the sustained RxMaxSpeed step.
"""

from __future__ import annotations

import sys
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_comparison_ppt as charts

BOOK = ROOT / "FEGE_Choked_Flat_Sites_v91.xlsx"
FEG_EARLY = Path("/tmp/dhaka_raw/feg/FEG_KPI_DHAKA_Daily.csv")
FEG_LATE = Path("/tmp/dhaka_raw/feg/FEG_KPI_DHAKA_Daily_Nov16-Dec09.csv")
OSS_DIR = Path("/tmp/dhaka_raw/oss")
OUT = ROOT / "Solved_Urgent_Sites_LongTrend_v1.pptx"

PRE_START = pd.Timestamp("2026-10-05")
PRE_END = pd.Timestamp("2026-10-07")
LATE_START = pd.Timestamp("2026-12-03")
LATE_END = pd.Timestamp("2026-12-09")
SEP_START = pd.Timestamp("2026-09-01")
SEP_END = pd.Timestamp("2026-09-30")
CHART_START = date(2026, 9, 1)
CHART_END = date(2026, 12, 9)

# The comparison deck stops on 15 Nov. This check runs through 9 Dec.
charts.CHART_END = CHART_END
charts.CHART_DATES = [
    CHART_START + timedelta(days=offset) for offset in range((CHART_END - CHART_START).days + 1)
]
charts.DATE_STEP_DAYS = 14

NAVY = RGBColor(0x1F, 0x4E, 0x79)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x33, 0x33, 0x33)
CREAM = RGBColor(0xFF, 0xF2, 0xCC)
GREEN = RGBColor(0x54, 0x82, 0x35)


def _load_urgent() -> list[dict]:
    book = load_workbook(BOOK, read_only=True, data_only=True)
    rows = []
    for row in book["UrgentTxBWInc"].iter_rows(min_row=18, max_col=8, values_only=True):
        if isinstance(row[0], (int, float)) and row[1]:
            rows.append(
                {
                    "no": int(row[0]),
                    "site": str(row[1]).strip(),
                    "tech": row[2] or "",
                    "severity": row[3] or "",
                    "stuck": float(row[6]) if row[6] is not None else float("nan"),
                }
            )
    book.close()
    return rows


def _load_feg(sites: set[str]) -> pd.DataFrame:
    frames = []
    for path in (FEG_EARLY, FEG_LATE):
        frame = pd.read_csv(
            path,
            usecols=["Date", "eNodeB Name", "VS.FEGE.RxMaxSpeed(bit/s)", "VS.FEGE.RxMeanSpeed(bit/s)"],
        )
        frames.append(frame.loc[frame["eNodeB Name"].astype(str).isin(sites)])
    raw = pd.concat(frames, ignore_index=True)
    raw["day"] = pd.to_datetime(raw["Date"].astype(str) + "-2026", format="%d-%b-%Y")
    raw["rx"] = pd.to_numeric(raw["VS.FEGE.RxMaxSpeed(bit/s)"], errors="coerce") / 1_000_000
    raw["rxmean"] = pd.to_numeric(raw["VS.FEGE.RxMeanSpeed(bit/s)"], errors="coerce") / 1_000_000
    raw["eNodeB Name"] = raw["eNodeB Name"].astype(str)
    return raw


def _load_oss(sites: set[str]) -> pd.DataFrame:
    frames = []
    for path in sorted(OSS_DIR.rglob("*.csv")):
        frame = pd.read_csv(
            path,
            usecols=["Date", "eNodeB Name", "Data Volume,GB", "DL User Throughput_N", "DL User Throughput_D"],
        )
        frames.append(frame.loc[frame["eNodeB Name"].astype(str).isin(sites)])
    raw = pd.concat(frames, ignore_index=True)
    raw["day"] = pd.to_datetime(raw["Date"].astype(str) + "-2026", format="%d-%b-%Y")
    for column in ("Data Volume,GB", "DL User Throughput_N", "DL User Throughput_D"):
        raw[column] = pd.to_numeric(raw[column], errors="coerce")
    grouped = raw.groupby(["eNodeB Name", "day"], as_index=False).agg(
        vol=("Data Volume,GB", "sum"),
        n=("DL User Throughput_N", "sum"),
        d=("DL User Throughput_D", "sum"),
    )
    grouped["tp"] = np.where(grouped["d"] > 0, grouped["n"] / grouped["d"], np.nan)
    grouped["eNodeB Name"] = grouped["eNodeB Name"].astype(str)
    return grouped


def _window(frame: pd.DataFrame, site: str, column: str, start, end) -> pd.Series:
    part = frame.loc[
        (frame["eNodeB Name"] == site) & (frame["day"] >= start) & (frame["day"] <= end),
        column,
    ]
    return part[np.isfinite(part)]


def _step_date(series: pd.Series, base: float) -> pd.Timestamp | None:
    """First day whose following week, and every later week, stays above the October level."""
    if not np.isfinite(base):
        return None
    threshold = base + max(15.0, 0.15 * base)
    days = pd.date_range("2026-10-08", "2026-12-03", freq="D")
    for day in days:
        value = series.get(day, float("nan"))
        if not np.isfinite(value) or float(value) < threshold:
            continue
        ok = True
        cursor = day
        while cursor <= pd.Timestamp("2026-12-03"):
            window = series.loc[cursor : cursor + pd.Timedelta(days=6)].dropna()
            if len(window) < 5:
                ok = False
                break
            median = float(window.median())
            if not (median >= base + 15 and median >= base * 1.15):
                ok = False
                break
            cursor += pd.Timedelta(days=7)
        if ok:
            return day
    return None


def score() -> tuple[pd.DataFrame, dict[str, pd.DataFrame], dict[str, pd.DataFrame]]:
    urgent = _load_urgent()
    sites = {row["site"] for row in urgent}
    feg = _load_feg(sites)
    oss = _load_oss(sites)
    feg_by = {site: part.sort_values("day") for site, part in feg.groupby("eNodeB Name")}
    oss_by = {site: part.sort_values("day") for site, part in oss.groupby("eNodeB Name")}
    rows = []
    for item in urgent:
        site = item["site"]
        rx0 = _window(feg, site, "rx", PRE_START, PRE_END)
        rx1 = _window(feg, site, "rx", LATE_START, LATE_END)
        tp0 = _window(oss, site, "tp", PRE_START, PRE_END)
        tp1 = _window(oss, site, "tp", LATE_START, LATE_END)
        tp_sep = _window(oss, site, "tp", SEP_START, SEP_END)
        vol0 = _window(oss, site, "vol", PRE_START, PRE_END)
        vol1 = _window(oss, site, "vol", LATE_START, LATE_END)
        rx_pre = float(rx0.median()) if len(rx0) else float("nan")
        rx_late = float(rx1.median()) if len(rx1) else float("nan")
        rx_late_min = float(rx1.min()) if len(rx1) else float("nan")
        tp_pre = float(tp0.mean()) if len(tp0) else float("nan")
        tp_late = float(tp1.mean()) if len(tp1) else float("nan")
        tp_sept = float(tp_sep.mean()) if len(tp_sep) else float("nan")
        vol_pre = float(vol0.mean()) if len(vol0) else float("nan")
        vol_late = float(vol1.mean()) if len(vol1) else float("nan")
        stuck = item["stuck"]
        tx = (
            len(rx1) >= 5
            and np.isfinite(rx_pre)
            and np.isfinite(rx_late)
            and np.isfinite(rx_late_min)
            and (rx_late - rx_pre) >= 15
            and rx_late >= rx_pre * 1.15
            and (not np.isfinite(stuck) or rx_late >= stuck + 10)
            and (not np.isfinite(stuck) or rx_late_min >= stuck + 10)
        )
        oss_oct = (
            len(tp1) >= 5
            and np.isfinite(tp_pre)
            and np.isfinite(tp_late)
            and (tp_late - tp_pre) >= 1.0
            and tp_late >= tp_pre * 1.10
            and np.isfinite(vol_pre)
            and np.isfinite(vol_late)
            and vol_late >= vol_pre * 0.95
        )
        oss_long = np.isfinite(tp_sept) and np.isfinite(tp_late) and tp_late >= tp_sept + 0.3
        series = feg_by.get(site, pd.DataFrame())
        rx_series = series.set_index("day")["rx"] if len(series) else pd.Series(dtype=float)
        rows.append(
            {
                **item,
                "rx0": rx_pre,
                "rx1": rx_late,
                "rx1_min": rx_late_min,
                "tp0": tp_pre,
                "tp1": tp_late,
                "tp_sep": tp_sept,
                "vol0": vol_pre,
                "vol1": vol_late,
                "tx": bool(tx),
                "oss": bool(oss_oct and oss_long),
                "oss_oct": bool(oss_oct),
                "solved": bool(tx and oss_oct and oss_long),
                "step": _step_date(rx_series, rx_pre) if tx else None,
            }
        )
    table = pd.DataFrame(rows)
    return table, feg_by, oss_by


def _set_run(paragraph, text: str, size: int, color: RGBColor, bold: bool = False) -> None:
    paragraph.clear()
    run = paragraph.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.name = "Calibri"


def _fill(cell, hex_color: str) -> None:
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor.from_string(hex_color)


def _header_bar(slide, prs, title: str, subtitle: str) -> None:
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.78))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(0.78), prs.slide_width, Inches(0.08))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = GREEN
    stripe.line.fill.background()
    box = slide.shapes.add_textbox(Inches(0.28), Inches(0.08), Inches(12.6), Inches(0.36))
    _set_run(box.text_frame.paragraphs[0], title, 22, WHITE, True)
    sub = slide.shapes.add_textbox(Inches(0.30), Inches(0.44), Inches(12.6), Inches(0.28))
    _set_run(sub.text_frame.paragraphs[0], subtitle, 12, CREAM, False)


def _footer(slide, page: int, pages: int, text: str) -> None:
    foot = slide.shapes.add_textbox(Inches(0.28), Inches(7.18), Inches(10.8), Inches(0.26))
    _set_run(foot.text_frame.paragraphs[0], text, 10, RGBColor(0x80, 0x80, 0x80), False)
    num = slide.shapes.add_textbox(Inches(11.4), Inches(7.18), Inches(1.6), Inches(0.26))
    num.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
    _set_run(num.text_frame.paragraphs[0], f"{page} / {pages}", 10, RGBColor(0x80, 0x80, 0x80), False)


def _site_charts(slide, feg: pd.DataFrame, oss: pd.DataFrame, step) -> None:
    mark = None if step is None or pd.isna(step) else pd.Timestamp(step).date()
    charts._add_chart(
        slide,
        Inches(0.08),
        Inches(1.28),
        Inches(6.50),
        Inches(3.85),
        {
            "name": "RxMaxSpeed",
            "values": charts._on_calendar(feg, "rx"),
            "color": "2F5496",
            "axis": "Mbit/s",
            "kind": "line",
        },
        {
            "name": "RxMeanSpeed",
            "values": charts._on_calendar(feg, "rxmean"),
            "color": "C65911",
            "axis": "Mbit/s",
            "kind": "line",
        },
        mark=mark,
    )
    charts._add_chart(
        slide,
        Inches(6.72),
        Inches(1.28),
        Inches(6.50),
        Inches(3.85),
        {
            "name": "Data volume",
            "values": charts._on_calendar(oss, "vol"),
            "color": "C65911",
            "axis": "GB",
            "kind": "column",
        },
        {
            "name": "DL user throughput",
            "values": charts._on_calendar(oss, "tp"),
            "color": "2F5496",
            "axis": "Mbps",
            "kind": "line",
        },
        mark=mark,
    )


def build() -> Path:
    table, feg_by, oss_by = score()
    solved = table.loc[table["solved"]].copy()
    solved["tp_gain"] = solved["tp1"] - solved["tp0"]
    solved = solved.sort_values(["tp_gain", "site"], ascending=[False, True])
    held_back = table.loc[table["tx"] & table["oss_oct"] & ~table["solved"]].sort_values("site")
    pages = 2 + len(solved)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank)
    _header_bar(
        slide,
        prs,
        "Solved urgent sites — long trend",
        "Dhaka FEGE and OSS daily    ·    1 Sep 2026 – 9 Dec 2026    ·    latest check 3–9 Dec",
    )
    counts = [
        ("Urgent sites checked", str(len(table))),
        ("Solved on both TX and OSS", str(int(table["solved"].sum()))),
        ("TX ceiling rose, OSS long trend did not", str(int((table["tx"] & ~table["solved"]).sum()))),
        ("OSS rose, TX still on the old ceiling", str(int((table["oss"] & ~table["tx"]).sum()))),
        ("Neither trend cleared", str(int((~table["tx"] & ~table["oss"]).sum()))),
    ]
    shape = slide.shapes.add_table(1 + len(counts), 2, Inches(0.28), Inches(1.05), Inches(6.5), Inches(2.35))
    grid = shape.table
    grid.columns[0].width = Inches(4.7)
    grid.columns[1].width = Inches(1.8)
    for col, text in enumerate(("Check", "Sites")):
        cell = grid.cell(0, col)
        _fill(cell, "1F4E79")
        _set_run(cell.text_frame.paragraphs[0], text, 12, WHITE, True)
    for row_i, (label, value) in enumerate(counts, start=1):
        grid.cell(row_i, 0).text = ""
        grid.cell(row_i, 1).text = ""
        _fill(grid.cell(row_i, 0), "E2EFDA" if row_i == 2 else "F7F9FB")
        _fill(grid.cell(row_i, 1), "E2EFDA" if row_i == 2 else "F7F9FB")
        _set_run(grid.cell(row_i, 0).text_frame.paragraphs[0], label, 12, INK, row_i == 2)
        grid.cell(row_i, 1).text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _set_run(grid.cell(row_i, 1).text_frame.paragraphs[0], value, 12, NAVY, True)

    note = slide.shapes.add_textbox(Inches(6.95), Inches(1.05), Inches(6.05), Inches(3.3))
    note.text_frame.word_wrap = True
    lines = [
        "Solved now means the long trend agrees on both sides.",
        "TX: 3–9 Dec median daily RxMaxSpeed is at least 15 Mbit/s and 15% above 5–7 Oct, at least 10 Mbit/s above the October stuck level, and every December day stays above that stuck level.",
        "OSS: 3–9 Dec mean DL user throughput is at least 1 Mbps and 10% above 5–7 Oct, at least 0.3 Mbps above the September average, and data volume did not fall by more than 5%.",
        "The urgent list is UrgentTxBWInc from the 5–7 Oct report: Severe and High, busy hours heavily capped.",
    ]
    if len(held_back):
        names = ", ".join(held_back["site"].tolist())
        lines.append(
            f"TX rose and October throughput rose, but the long OSS trend did not clear September: {names}."
        )
    for i, line in enumerate(lines):
        paragraph = note.text_frame.paragraphs[0] if i == 0 else note.text_frame.add_paragraph()
        paragraph.space_after = Pt(6)
        _set_run(paragraph, line, 12, NAVY if i == 0 else INK, i == 0)
    _footer(slide, 1, pages, "Daily FEGE RxMaxSpeed and RxMeanSpeed. OSS is the site sum of cell daily volume and DL user throughput.")

    slide = prs.slides.add_slide(blank)
    _header_bar(slide, prs, "Solved sites", "Largest DL user throughput gain first. Each site has its own trend slide.")
    headers = (
        "#",
        "Site",
        "Severity",
        "RxMax 5–7 Oct",
        "RxMax 3–9 Dec",
        "DL TP Sep",
        "DL TP 5–7 Oct",
        "DL TP 3–9 Dec",
        "Volume 3–9 Dec",
        "Step",
    )
    shape = slide.shapes.add_table(1 + len(solved), len(headers), Inches(0.18), Inches(1.05), Inches(12.95), Inches(5.85))
    grid = shape.table
    widths = (0.42, 1.15, 1.05, 1.35, 1.40, 1.15, 1.40, 1.45, 1.45, 1.13)
    for index, width in enumerate(widths):
        grid.columns[index].width = Inches(width)
    for col, text in enumerate(headers):
        cell = grid.cell(0, col)
        _fill(cell, "1F4E79")
        cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _set_run(cell.text_frame.paragraphs[0], text, 10, WHITE, True)
    for row_i, item in enumerate(solved.itertuples(index=False), start=1):
        step = "" if item.step is None or pd.isna(item.step) else pd.Timestamp(item.step).strftime("%d %b")
        values = (
            str(row_i),
            item.site,
            item.severity,
            f"{item.rx0:.0f}",
            f"{item.rx1:.0f}",
            f"{item.tp_sep:.2f}",
            f"{item.tp0:.2f}",
            f"{item.tp1:.2f}",
            f"{item.vol1:.0f}",
            step,
        )
        for col, text in enumerate(values):
            cell = grid.cell(row_i, col)
            _fill(cell, "E2EFDA" if row_i % 2 else "FFFFFF")
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            _set_run(cell.text_frame.paragraphs[0], text, 11, INK, col == 1)
    _footer(slide, 2, pages, "RxMaxSpeed is Mbit/s. DL user throughput is Mbps. Data volume is GB per day.")

    for offset, item in enumerate(solved.itertuples(index=False), start=1):
        slide = prs.slides.add_slide(blank)
        step = None if item.step is None or pd.isna(item.step) else pd.Timestamp(item.step)
        step_text = "No sustained RxMaxSpeed step found" if step is None else f"Black line: RxMaxSpeed stayed up from {step:%d %b}"
        _header_bar(slide, prs, f"Solved: {item.site}", f"{item.severity}    ·    {item.tech}    ·    {offset} of {len(solved)}")
        cap = slide.shapes.add_textbox(Inches(0.20), Inches(0.90), Inches(6.3), Inches(0.32))
        _set_run(cap.text_frame.paragraphs[0], f"Daily FEGE    ·    {step_text}", 12, NAVY, True)
        cap2 = slide.shapes.add_textbox(Inches(6.78), Inches(0.90), Inches(6.3), Inches(0.32))
        _set_run(cap2.text_frame.paragraphs[0], "Site level OSS KPI, daily    ·    same dates", 12, NAVY, True)
        _site_charts(slide, feg_by.get(item.site), oss_by.get(item.site), step)
        notes = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.22), Inches(5.28), Inches(12.9), Inches(1.78))
        notes.fill.solid()
        notes.fill.fore_color.rgb = RGBColor(0xF7, 0xF9, 0xFB)
        notes.line.color.rgb = RGBColor(0xD0, 0xD7, 0xE2)
        tf = notes.text_frame
        tf.word_wrap = True
        sentences = [
            f"Solved on both trends. October stuck RxMaxSpeed was {item.stuck:.0f} Mbit/s.",
            f"Daily RxMaxSpeed median {item.rx0:.0f} → {item.rx1:.0f} Mbit/s (5–7 Oct versus 3–9 Dec). December minimum {item.rx1_min:.0f} Mbit/s.",
            f"DL user throughput {item.tp0:.2f} → {item.tp1:.2f} Mbps. September average was {item.tp_sep:.2f} Mbps.",
            f"Data volume {item.vol0:.0f} → {item.vol1:.0f} GB. The December week is still above the October ceiling.",
        ]
        for i, line in enumerate(sentences):
            paragraph = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            paragraph.space_after = Pt(2)
            _set_run(paragraph, line, 13, NAVY if i == 0 else INK, i == 0)
        _footer(slide, 2 + offset, pages, "Dates run 1 Sep–9 Dec, labelled every 14 days. The black line is the sustained RxMaxSpeed step.")

    prs.save(OUT)
    print(f"wrote {OUT} slides {pages} solved {len(solved)}")
    print(solved[["site", "rx0", "rx1", "tp_sep", "tp0", "tp1", "step"]].to_string(index=False))
    if len(held_back):
        print("held back", ", ".join(held_back["site"].tolist()))
    return OUT


if __name__ == "__main__":
    build()
