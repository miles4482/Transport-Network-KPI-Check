#!/usr/bin/env python3
"""Rebuild the FEG and OSS findings decks with daily data through 26 Dec 2026.

The November decks stop at 15 Nov. This version keeps the same chart style,
extends every daily chart to 26 Dec, and adds the December solved-site check.
The hourly choke test still ends on 8 Nov. December status is daily RxMaxSpeed.
"""

from __future__ import annotations

import sys
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_comparison_ppt as ppt

CHART_START = date(2026, 9, 1)
CHART_END = date(2026, 12, 26)
ppt.CHART_START = CHART_START
ppt.CHART_END = CHART_END
ppt.CHART_DATES = [
    CHART_START + timedelta(days=offset)
    for offset in range((CHART_END - CHART_START).days + 1)
]
ppt.DATE_STEP_DAYS = 14

OUT_FEG = Path("Comparison_v1_Findings_5Oct_vs_26Dec_v35_FEG.pptx")
OUT_OSS = Path("Comparison_v1_Findings_5Oct_vs_26Dec_v24_OSS.pptx")
FEG_OLD = Path("Comparison_v1_Findings_5Oct_vs_6Nov_v34_FEG.pptx")
OSS_OLD = Path("Comparison_v1_Findings_5Oct_vs_6Nov_v23_OSS.pptx")
COMPARE = Path("FEGE_Choked_Flat_Sites_v91.xlsx")
RECHECK = Path("December_Solved_Recheck_26Dec.xlsx")
FEG_PATHS = [
    Path("/tmp/latest_kpi/old/FEG_KPI_DHAKA_Daily.csv"),
    Path("/tmp/latest_kpi/feg_nov16_dec09.csv"),
    Path("/tmp/latest_kpi/feg_dec10_26.csv"),
]
OSS_DIR = Path("/tmp/latest_kpi/oss_all")

NAVY = RGBColor(0x1F, 0x4E, 0x79)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x33, 0x33, 0x33)
MUTED = RGBColor(0x80, 0x80, 0x80)


def _blank(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = WHITE
    bg.line.fill.background()
    return slide


def _header(slide, prs, title: str, subtitle: str) -> None:
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.86))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    box = slide.shapes.add_textbox(Inches(0.32), Inches(0.06), Inches(12.6), Inches(0.34))
    ppt._set_run(box.text_frame.paragraphs[0], title, 22, WHITE, True)
    sub = slide.shapes.add_textbox(Inches(0.32), Inches(0.42), Inches(12.6), Inches(0.38))
    sub.text_frame.word_wrap = True
    ppt._set_run(sub.text_frame.paragraphs[0], subtitle, 12, RGBColor(0xD6, 0xE3, 0xF0), False)


def _page(slide, page: int, pages: int) -> None:
    box = slide.shapes.add_textbox(Inches(11.3), Inches(7.12), Inches(1.75), Inches(0.26))
    paragraph = box.text_frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.RIGHT
    ppt._set_run(paragraph, f"{page} / {pages}", 11, MUTED, False)


def _table(slide, left, top, width, height, headers, rows, widths) -> None:
    shape = slide.shapes.add_table(1 + len(rows), len(headers), left, top, width, height)
    table = shape.table
    for index, col_width in enumerate(widths):
        table.columns[index].width = Inches(col_width)
    table.rows[0].height = Inches(0.28)
    body = Inches(max(0.18, (height.inches - 0.28) / max(len(rows), 1)))
    for col, text in enumerate(headers):
        cell = table.cell(0, col)
        ppt._set_cell_fill(cell, "1F4E79")
        ppt._set_cell_border(cell, "1F4E79", 0.4)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.03)
        cell.margin_right = Inches(0.02)
        paragraph = cell.text_frame.paragraphs[0]
        paragraph.alignment = PP_ALIGN.CENTER
        ppt._set_run(paragraph, text, 9, WHITE, True)
    for r, values in enumerate(rows, start=1):
        table.rows[r].height = body
        fill = "F7F9FB" if r % 2 else "FFFFFF"
        for c, text in enumerate(values):
            cell = table.cell(r, c)
            ppt._set_cell_fill(cell, fill)
            ppt._set_cell_border(cell, "D0D7E2", 0.4)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.03)
            cell.margin_right = Inches(0.02)
            paragraph = cell.text_frame.paragraphs[0]
            paragraph.alignment = PP_ALIGN.LEFT if c in (0, len(values) - 1) else PP_ALIGN.CENTER
            ppt._set_run(paragraph, str(text), 8, INK, False)


def _note_from_old(path: Path) -> dict[str, list[str]]:
    old = Presentation(path)
    notes = {}
    for slide in old.slides:
        title = ""
        note = ""
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            text = shape.text_frame.text.strip()
            if ": " in text and text.split(":", 1)[0] in {
                "Choked again",
                "Solved — Tx BW increased",
                "Solved",
            }:
                title = text
            if text.startswith("After ") or text.startswith("Still ") or text.startswith("Throughput") or text.startswith("Daytime") or text.startswith("The congested") or text.startswith("A small"):
                note = text
        if title and note:
            notes[title.split(": ", 1)[1]] = [line for line in note.splitlines() if line.strip()]
    return notes


def _site_order(path: Path) -> list[tuple[str, str]]:
    old = Presentation(path)
    order = []
    for slide in old.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            text = shape.text_frame.text.strip()
            if ": " in text and text.split(":", 1)[0] in {
                "Choked again",
                "Solved — Tx BW increased",
                "Solved",
            }:
                finding, site = text.split(": ", 1)
                site = site.strip()
                if site and " " not in site and len(site) <= 12:
                    order.append((finding, site))
                    break
    return order


def _load_feg(sites: set[str]) -> dict[str, pd.DataFrame]:
    frames = []
    for path in FEG_PATHS:
        frame = pd.read_csv(
            path,
            usecols=["Date", "eNodeB Name", "VS.FEGE.RxMaxSpeed(bit/s)", "VS.FEGE.RxMeanSpeed(bit/s)"],
        )
        frame = frame.loc[frame["eNodeB Name"].astype(str).str.strip().isin(sites)]
        frames.append(frame)
    raw = pd.concat(frames, ignore_index=True)
    raw["site"] = raw["eNodeB Name"].astype(str).str.strip()
    raw["day"] = pd.to_datetime(raw["Date"].astype(str) + "-2026", format="%d-%b-%Y")
    raw["rx_max"] = pd.to_numeric(raw["VS.FEGE.RxMaxSpeed(bit/s)"], errors="coerce") / 1_000_000.0
    raw["rx_mean"] = pd.to_numeric(raw["VS.FEGE.RxMeanSpeed(bit/s)"], errors="coerce") / 1_000_000.0
    raw = raw.drop_duplicates(["site", "day"], keep="last")
    return {site: part.sort_values("day") for site, part in raw.groupby("site", sort=False)}


def _load_oss(sites: set[str]) -> tuple[pd.DataFrame, dict[str, pd.DataFrame]]:
    usecols = [
        "Date",
        "eNodeB Name",
        "Data Volume,GB",
        "DL User Throughput_N",
        "DL User Throughput_D",
        "DL PRB Utilization_N",
        "DL PRB Utilization_D",
    ]
    frames = []
    for path in sorted(OSS_DIR.glob("OSS KPI Daily Cel Level_*.csv")):
        frame = pd.read_csv(path, usecols=usecols)
        frame["site"] = frame["eNodeB Name"].astype(str).str.strip()
        frame = frame.loc[frame["site"].isin(sites)]
        frames.append(frame)
    raw = pd.concat(frames, ignore_index=True)
    raw["day"] = pd.to_datetime(raw["Date"].astype(str) + "-2026", format="%d-%b-%Y")
    for column in usecols[2:]:
        raw[column] = pd.to_numeric(raw[column], errors="coerce")
    named = {
        "vol": ("Data Volume,GB", "sum"),
        "n": ("DL User Throughput_N", "sum"),
        "d": ("DL User Throughput_D", "sum"),
        "prb_n": ("DL PRB Utilization_N", "sum"),
        "prb_d": ("DL PRB Utilization_D", "sum"),
    }

    def finish(frame: pd.DataFrame) -> pd.DataFrame:
        out = frame.copy()
        out["tp"] = np.where(out["d"] > 0, out["n"] / out["d"], np.nan)
        out["prb"] = np.where(out["prb_d"] > 0, 100.0 * out["prb_n"] / out["prb_d"], np.nan)
        return out.sort_values("day")

    network = finish(raw.groupby("day", as_index=False).agg(**named))
    site_rows = finish(raw.groupby(["site", "day"], as_index=False).agg(**named))
    by_site = {site: part.drop(columns="site") for site, part in site_rows.groupby("site", sort=False)}
    return network, by_site


def _window(frame: pd.DataFrame, start: str, end: str, column: str) -> float:
    part = frame[(frame["day"] >= start) & (frame["day"] <= end)]
    values = part[column].to_numpy(dtype=float)
    values = values[np.isfinite(values)]
    return float(np.mean(values)) if len(values) else float("nan")


def _add_latest_band(chart, ymax: float) -> None:
    """Mark 20–26 Dec on the radio charts. The November bands stay."""
    from copy import deepcopy
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import qn

    plot = chart._element.chart.plotArea
    host = plot.find(qn("c:lineChart"))
    if host is None:
        host = plot.find(qn("c:barChart"))
    sample = host.find(qn("c:ser"))
    category = deepcopy(sample.find(qn("c:cat")))
    axis_ids = host.findall(qn("c:axId"))
    points = []
    for offset, day in enumerate(ppt.CHART_DATES):
        if date(2026, 12, 20) <= day <= date(2026, 12, 26):
            points.append(f'<c:pt idx="{offset}"><c:v>{ymax}</c:v></c:pt>')
    series = parse_xml(
        '<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        '<c:idx val="12"/><c:order val="12"/>'
        "<c:tx><c:v>Band 12</c:v></c:tx>"
        "</c:ser>"
    )
    series.append(deepcopy(category))
    series.append(
        parse_xml(
            '<c:val xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:numLit><c:formatCode>General</c:formatCode>'
            f'<c:ptCount val="{len(ppt.CHART_DATES)}"/>'
            f'{"".join(points)}</c:numLit></c:val>'
        )
    )
    ppt._fill_series(series, "FCE4D6", alpha=70000)
    band = parse_xml(
        '<c:areaChart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        '<c:grouping val="standard"/>'
        '<c:varyColors val="0"/>'
        "</c:areaChart>"
    )
    band.find(qn("c:varyColors")).addnext(series)
    for axis_id in axis_ids:
        band.append(deepcopy(axis_id))
    host.addprevious(band)


def _radio_chart(slide, daily: pd.DataFrame) -> None:
    ppt._chart_caption(slide, 0.28, 0.94, 6.3, "Daily data volume and DL user throughput")
    throughput_limits, volume_limits = ppt._add_chart(
        slide,
        Inches(0.08),
        Inches(1.28),
        Inches(6.55),
        Inches(5.05),
        {
            "name": "DL user throughput",
            "values": ppt._on_calendar(daily, "tp"),
            "color": "2F5496",
            "axis": "DL user throughput (Mbps)",
            "kind": "line",
        },
        {
            "name": "Data volume",
            "values": ppt._on_calendar(daily, "vol"),
            "color": "C65911",
            "axis": "Data volume (GB)",
            "kind": "column",
            "floor": "zero",
            "alpha": 50000,
        },
        legend=False,
        bands=True,
    )
    # The chart object is the last graphic frame.
    graphic = [shape for shape in slide.shapes if shape.has_chart][-1]
    _add_latest_band(graphic.chart, throughput_limits[1])
    ppt._chart_caption(slide, 6.85, 0.94, 6.2, "Daily DL PRB")
    prb_limits = ppt._add_chart(
        slide,
        Inches(6.70),
        Inches(1.28),
        Inches(6.40),
        Inches(5.05),
        {
            "name": "DL PRB",
            "values": ppt._on_calendar(daily, "prb"),
            "color": "548235",
            "axis": "DL PRB (%)",
            "kind": "column",
            "alpha": 80000,
        },
        legend=False,
        bands=True,
    )
    graphic = [shape for shape in slide.shapes if shape.has_chart][-1]
    _add_latest_band(graphic.chart, prb_limits[1])
    print(
        f"Radio axes: volume {volume_limits[0]:.0f}–{volume_limits[1]:.0f}, "
        f"throughput {throughput_limits[0]:.1f}–{throughput_limits[1]:.1f}, "
        f"PRB {prb_limits[0]:.1f}–{prb_limits[1]:.1f}",
        flush=True,
    )


def _site_slide(prs, finding, site, index, total, feg, oss, notes, status, page, pages, include_oss_note: bool) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.78))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    title = slide.shapes.add_textbox(Inches(0.28), Inches(0.08), Inches(10.2), Inches(0.36))
    ppt._set_run(title.text_frame.paragraphs[0], f"{finding}: {site}", 22, WHITE, True)
    side = slide.shapes.add_textbox(Inches(10.4), Inches(0.16), Inches(2.65), Inches(0.40))
    side.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
    ppt._set_run(side.text_frame.paragraphs[0], f"{index} of {total}", 12, WHITE, False)
    ppt._add_daily_pair(slide, feg, oss)
    box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.22), Inches(5.28), Inches(12.90), Inches(1.72)
    )
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(0xF7, 0xF9, 0xFB)
    box.line.color.rgb = RGBColor(0xD0, 0xD7, 0xE2)
    frame = box.text_frame
    frame.word_wrap = True
    lines = list(notes.get(site) or [])
    if not include_oss_note:
        lines = [line for line in lines if not line.startswith("Data BusyHour")]
    if status:
        lines = lines[:3] + [status]
    if not lines:
        lines = [status or "Daily charts run from 1 Sep through 26 Dec."]
    for i, line in enumerate(lines[:4]):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.space_after = Pt(2)
        ppt._set_run(paragraph, line, 12, NAVY if i == 0 else INK, i == 0)
    foot = slide.shapes.add_textbox(Inches(0.28), Inches(7.12), Inches(10.6), Inches(0.26))
    ppt._set_run(
        foot.text_frame.paragraphs[0],
        "Daily charts, 1 Sep–26 Dec. The black line is the first RxMaxSpeed step. December status uses daily RxMaxSpeed.",
        10,
        MUTED,
        False,
    )
    _page(slide, page, pages)


def _status_line(site: str, again: dict, solved: dict, feg: pd.DataFrame) -> str:
    if site in again:
        row = again[site]
        return (
            f"Latest daily data, 20–26 Dec: {row['status']}. "
            f"Daily RxMax {row['nov']:.0f} → {row['dec']:.0f} Mbit/s."
        )
    if site in solved:
        row = solved[site]
        return (
            f"Latest daily data, 20–26 Dec: November ceiling is gone and the daily max is no longer flat. "
            f"Daily RxMax {row['nov']:.0f} → {row['dec']:.0f} Mbit/s. "
            f"DL user throughput {row['tp0']:.1f} → {row['tp1']:.1f} Mbps."
        )
    nov = feg[(feg["day"] >= "2026-11-06") & (feg["day"] <= "2026-11-12")]["rx_max"].median()
    dec = feg[(feg["day"] >= "2026-12-20") & (feg["day"] <= "2026-12-26")]["rx_max"]
    if not np.isfinite(nov) or dec.empty:
        return "Latest daily data through 26 Dec is on the chart."
    spread = float(dec.max() - dec.min())
    flat = spread <= max(30.0, 0.10 * float(dec.median()))
    if flat and abs(float(dec.median()) - float(nov)) <= max(20.0, 0.06 * float(nov)):
        state = "daily RxMax is still flat near the November level"
    elif flat:
        state = "daily RxMax is flat on a new level"
    else:
        state = "daily RxMax is no longer flat"
    return (
        f"Latest daily data, 20–26 Dec: {state}. "
        f"Daily RxMax {float(nov):.0f} → {float(dec.median()):.0f} Mbit/s."
    )


def _read_recheck():
    import openpyxl

    wb = openpyxl.load_workbook(RECHECK, read_only=True, data_only=True)
    again = {}
    for i, row in enumerate(wb["Choked again recheck"].iter_rows(values_only=True)):
        if i == 0 or not row or not row[0]:
            continue
        again[str(row[0])] = {"status": row[1], "nov": float(row[2]), "dec": float(row[3])}
    solved = {}
    clear = []
    for i, row in enumerate(wb["Newly solved daily"].iter_rows(values_only=True)):
        if i == 0 or not row or not row[0]:
            continue
        rec = {
            "site": str(row[0]),
            "confidence": row[1],
            "nov": float(row[3]),
            "dec": float(row[5]),
            "tp0": float(row[11]),
            "tp1": float(row[12]),
            "vol0": float(row[13]),
            "vol1": float(row[14]),
        }
        solved[rec["site"]] = rec
        if rec["confidence"] == "Clear":
            clear.append(rec)
    return again, solved, clear


def _comparison_groups() -> dict[str, list[str]]:
    import openpyxl

    wb = openpyxl.load_workbook(COMPARE, read_only=True, data_only=True)
    groups = {"Choked again": [], "Solved — Tx BW increased": [], "Solved": []}
    for i, row in enumerate(wb["comparison_v1"].iter_rows(values_only=True)):
        if i < 5 or not row or not row[1]:
            continue
        groups[str(row[5])].append(str(row[1]).strip())
    return groups


def build() -> None:
    again, solved, clear = _read_recheck()
    feg_order = _site_order(FEG_OLD)
    oss_order = _site_order(OSS_OLD)
    feg_notes = _note_from_old(FEG_OLD)
    oss_notes = _note_from_old(OSS_OLD)
    groups = _comparison_groups()
    new_sites = [row["site"] for row in clear]
    sites = {site for _, site in oss_order} | set(new_sites) | {site for names in groups.values() for site in names}
    print(f"Loading daily FEGE and OSS for {len(sites)} sites...", flush=True)
    feg = _load_feg(sites)
    network_all, oss = _load_oss(sites)
    radio_sites = {site for _, site in feg_order}
    radio, _ = _load_oss(radio_sites)

    # FEG deck
    feg_pages = 3 + len(feg_order) + len(new_sites)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = _blank(prs)
    _header(
        slide,
        prs,
        "Summary of Observations",
        "Daily FEGE through 26 Dec. Hourly choke test is still 6–8 Nov. December status uses daily RxMaxSpeed.",
    )
    rows = []
    for site, rec in again.items():
        rows.append((site, f"{rec['nov']:.0f}", f"{rec['dec']:.0f}", rec["status"]))
    _table(
        slide,
        Inches(0.22),
        Inches(1.02),
        Inches(8.15),
        Inches(5.95),
        ("Site", "RxMax 6–12 Nov", "RxMax 20–26 Dec", "Latest daily status"),
        rows,
        (1.15, 1.45, 1.55, 4.00),
    )
    box = slide.shapes.add_textbox(Inches(8.55), Inches(1.08), Inches(4.5), Inches(5.7))
    frame = box.text_frame
    frame.word_wrap = True
    lines = [
        ("December recheck", True),
        ("1,834 sites still choked on 6–8 Nov.", False),
        ("1,371 still flat on 20–26 Dec.", False),
        ("None of the 26 choked-again sites are solved.", False),
        ("5 of those 26 are flat on a higher ceiling.", False),
        ("39 more sites left the November ceiling.", False),
        ("The 19 clearest have site slides here.", False),
        ("December status is daily RxMaxSpeed.", False),
    ]
    for i, (text, bold) in enumerate(lines):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.space_after = Pt(6)
        ppt._set_run(paragraph, text, 13 if bold else 12, NAVY if bold else INK, bold)
    _page(slide, 1, feg_pages)

    slide = _blank(prs)
    _header(
        slide,
        prs,
        "Newly solved on the latest daily data",
        "Still choked on 6–8 Nov. On 20–26 Dec the old ceiling is gone, the daily max is no longer flat, and RxMeanSpeed held.",
    )
    clear_rows = [
        (
            row["site"],
            f"{row['nov']:.0f}",
            f"{row['dec']:.0f}",
            f"{row['tp0']:.1f} → {row['tp1']:.1f}",
            f"{row['vol0']:.0f} → {row['vol1']:.0f}",
        )
        for row in clear
    ]
    _table(
        slide,
        Inches(0.28),
        Inches(1.05),
        Inches(12.7),
        Inches(5.85),
        ("Site", "RxMax 6–12 Nov", "RxMax 20–26 Dec", "DL throughput", "Data volume GB"),
        clear_rows,
        (1.6, 2.2, 2.3, 3.2, 3.4),
    )
    _page(slide, 2, feg_pages)

    slide = _blank(prs)
    vol0 = _window(radio, "2026-10-05", "2026-10-07", "vol")
    vol1 = _window(radio, "2026-11-06", "2026-11-08", "vol")
    vol2 = _window(radio, "2026-12-20", "2026-12-26", "vol")
    tp0 = _window(radio, "2026-10-05", "2026-10-07", "tp")
    tp1 = _window(radio, "2026-11-06", "2026-11-08", "tp")
    tp2 = _window(radio, "2026-12-20", "2026-12-26", "tp")
    prb0 = _window(radio, "2026-10-05", "2026-10-07", "prb")
    prb1 = _window(radio, "2026-11-06", "2026-11-08", "prb")
    prb2 = _window(radio, "2026-12-20", "2026-12-26", "prb")
    _header(
        slide,
        prs,
        "Radio KPI summary",
        (
            f"{len(radio_sites)} sites. 5–7 Oct → 6–8 Nov → 20–26 Dec. "
            f"Volume {vol0:,.0f} → {vol1:,.0f} → {vol2:,.0f} GB. "
            f"DL user throughput {tp0:.1f} → {tp1:.1f} → {tp2:.1f} Mbps. "
            f"DL PRB {prb0:.1f} → {prb1:.1f} → {prb2:.1f}%."
        ),
    )
    _radio_chart(slide, radio)
    foot = slide.shapes.add_textbox(Inches(0.28), Inches(6.48), Inches(12.4), Inches(0.52))
    foot.text_frame.word_wrap = True
    ppt._set_run(
        foot.text_frame.paragraphs[0],
        "Blue band 5–7 Oct. Green band 6–8 Nov. Orange band 20–26 Dec. Throughput and PRB use sum of N / sum of D.",
        11,
        MUTED,
        False,
    )
    _page(slide, 3, feg_pages)

    page = 4
    for index, (finding, site) in enumerate(feg_order, start=1):
        _site_slide(
            prs,
            finding,
            site,
            index,
            len(feg_order),
            feg[site],
            oss[site],
            feg_notes,
            _status_line(site, again, solved, feg[site]),
            page,
            feg_pages,
            False,
        )
        page += 1
        print(f"FEG {site}", flush=True)
    for index, site in enumerate(new_sites, start=1):
        _site_slide(
            prs,
            "Solved on latest daily data",
            site,
            index,
            len(new_sites),
            feg[site],
            oss[site],
            {},
            _status_line(site, again, solved, feg[site]),
            page,
            feg_pages,
            False,
        )
        page += 1
        print(f"FEG new {site}", flush=True)
    prs.save(OUT_FEG)
    print(f"Wrote {OUT_FEG}", flush=True)

    # OSS deck
    trend_names = ["Choked again", "Solved — Tx BW increased", "Solved"]
    oss_pages = 1 + len(trend_names) + len(oss_order) + len(new_sites)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = _blank(prs)
    _header(
        slide,
        prs,
        "Management summary",
        "Daily OSS and FEGE through 26 Dec. The hourly comparison remains 5–7 Oct versus 6–8 Nov.",
    )
    box = slide.shapes.add_textbox(Inches(0.36), Inches(1.10), Inches(12.5), Inches(5.6))
    frame = box.text_frame
    frame.word_wrap = True
    summary_lines = [
        "comparison_v1 stays at 394 sites: 26 choked again, 65 solved after Tx BW increased, 303 solved.",
        "On the hourly 6–8 Nov test, 1,834 sites were still choked. On 20–26 Dec, 1,371 of them are still flat on the same daily ceiling.",
        "None of the 26 choked-again sites are solved on the latest daily data.",
        "39 further sites left the November ceiling with RxMeanSpeed held. The 19 clearest sites are added at the end of this deck.",
        "Site charts are daily, 1 Sep through 26 Dec. Throughput = sum of N / sum of D across all layers.",
        "The December check is daily RxMaxSpeed. It does not replace the hourly choke test.",
    ]
    for i, text in enumerate(summary_lines):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.space_after = Pt(10)
        ppt._set_run(paragraph, text, 16, INK, False)
    _page(slide, 1, oss_pages)

    page = 2
    for finding in trend_names:
        names = set(groups[finding])
        parts = [oss[name] for name in names if name in oss]
        raw = pd.concat(parts, ignore_index=True)
        network = raw.groupby("day", as_index=False).agg(
            vol=("vol", "sum"),
            n=("n", "sum"),
            d=("d", "sum"),
            prb_n=("prb_n", "sum"),
            prb_d=("prb_d", "sum"),
        )
        network["tp"] = np.where(network["d"] > 0, network["n"] / network["d"], np.nan)
        network["prb"] = np.where(network["prb_d"] > 0, 100.0 * network["prb_n"] / network["prb_d"], np.nan)
        slide = _blank(prs)
        v0 = _window(network, "2026-11-06", "2026-11-08", "vol")
        v1 = _window(network, "2026-12-20", "2026-12-26", "vol")
        t0 = _window(network, "2026-11-06", "2026-11-08", "tp")
        t1 = _window(network, "2026-12-20", "2026-12-26", "tp")
        _header(
            slide,
            prs,
            finding,
            (
                f"{len(names)} sites. Daily data volume {v0:,.0f} → {v1:,.0f} GB, "
                f"DL user throughput {t0:.1f} → {t1:.1f} Mbps. 6–8 Nov versus 20–26 Dec."
            ),
        )
        ppt._chart_caption(slide, 0.40, 0.98, 8.0, "Daily data volume and DL user throughput")
        ppt._add_chart(
            slide,
            Inches(0.30),
            Inches(1.40),
            Inches(12.6),
            Inches(5.30),
            {
                "name": "DL user throughput",
                "values": ppt._on_calendar(network, "tp"),
                "color": "2F5496",
                "axis": "DL user throughput (Mbps)",
                "kind": "line",
            },
            {
                "name": "Data volume",
                "values": ppt._on_calendar(network, "vol"),
                "color": "C65911",
                "axis": "Data volume (GB)",
                "kind": "column",
                "floor": "zero",
                "alpha": 50000,
            },
            legend=False,
            bands=True,
        )
        _page(slide, page, oss_pages)
        page += 1
        print(f"OSS trend {finding}", flush=True)

    for index, (finding, site) in enumerate(oss_order, start=1):
        _site_slide(
            prs,
            finding,
            site,
            index,
            sum(1 for item in oss_order if item[0] == finding),
            feg[site],
            oss[site],
            oss_notes,
            _status_line(site, again, solved, feg[site]),
            page,
            oss_pages,
            True,
        )
        page += 1
    for index, site in enumerate(new_sites, start=1):
        _site_slide(
            prs,
            "Solved on latest daily data",
            site,
            index,
            len(new_sites),
            feg[site],
            oss[site],
            {},
            _status_line(site, again, solved, feg[site]),
            page,
            oss_pages,
            True,
        )
        page += 1
    prs.save(OUT_OSS)
    print(f"Wrote {OUT_OSS}", flush=True)


if __name__ == "__main__":
    build()
