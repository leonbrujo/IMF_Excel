from __future__ import annotations

import math
import re
import difflib
from datetime import datetime, timezone
from pathlib import Path
from typing import Optional, Tuple

import pandas as pd
import requests
import pycountry

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage

import matplotlib.pyplot as plt


BASE = "https://www.imf.org/external/datamapper/api/v1"


def api_indicator(indicator_code: str) -> str:
    # Accepts "NGDPD@WEO" etc., returns "NGDPD"
    return indicator_code.split("@")[0].strip()


# IMPORTANT: Do NOT send custom Referer/Accept/UA headers (can trigger 403)
def get_json(url: str) -> dict:
    r = requests.get(url, timeout=30)
    r.raise_for_status()
    return r.json()


def fetch_indicators_catalog() -> dict:
    """
    Returns the full indicators catalog from IMF DataMapper API v1.
    Typically: {"indicators": {...}} but sometimes directly {...}
    """
    j = get_json(f"{BASE}/indicators")
    if isinstance(j, dict) and "indicators" in j and isinstance(j["indicators"], dict):
        return j["indicators"]
    if isinstance(j, dict):
        return j
    raise ValueError("Unexpected indicators catalog format")


def build_indicator_index(catalog: dict) -> list[dict]:
    """
    Turns the catalog dict into a list of records with safe keys for UI filtering.
    """
    out: list[dict] = []
    for code, meta in catalog.items():
        if not isinstance(meta, dict):
            continue

        label = str(meta.get("label", "")).strip()
        dataset = str(meta.get("dataset", "")).strip()
        unit = str(meta.get("unit", "")).strip()
        freq = str(meta.get("frequency", "")).strip()
        scale = str(meta.get("scale", "")).strip()

        out.append(
            {
                "code": str(code).strip(),
                "label": label,
                "dataset": dataset,
                "unit": unit,
                "frequency": freq,
                "scale": scale,
                "search": f"{code} {label} {dataset} {unit}".lower(),
            }
        )

    out.sort(key=lambda r: (r["label"].lower(), r["code"].lower()))
    return out


def fetch_series(indicator: str, country_code: str) -> dict:
    """
    Returns dict {year_str: value}. Raises KeyError if series isn't found.
    """
    ind = api_indicator(indicator)
    j = get_json(f"{BASE}/{ind}/{country_code}")

    if isinstance(j, dict) and "values" in j:
        try:
            series = j["values"][ind][country_code]
            if isinstance(series, dict) and len(series) > 0:
                return series
        except KeyError:
            pass

    if isinstance(j, dict) and "data" in j:
        try:
            series = j["data"][ind][country_code]
            if isinstance(series, dict) and len(series) > 0:
                return series
        except KeyError:
            pass

    raise KeyError(f"No series found for {ind}/{country_code}")


def series_year_bounds(indicator: str, country_code: str) -> Tuple[Optional[int], Optional[int]]:
    """
    Returns (min_year, max_year) for a given indicator/country, or (None, None) if unavailable.
    """
    try:
        series = fetch_series(indicator, country_code)
        years: list[int] = []
        for y in series.keys():
            try:
                years.append(int(y))
            except Exception:
                pass

        if not years:
            return (None, None)

        return (min(years), max(years))
    except Exception:
        return (None, None)


def iso3_candidates_from_query(q: str, topn: int = 8):
    q = q.strip()
    if not q:
        return []

    # If user typed ISO3-like
    if len(q) == 3 and q.isalpha():
        c = pycountry.countries.get(alpha_3=q.upper())
        if c:
            return [(c.name, c.alpha_3)]
        return [(q.upper(), q.upper())]

    all_countries = list(pycountry.countries)
    names: list[tuple[str, str]] = []

    for c in all_countries:
        names.append((c.name, c.alpha_3))
        if hasattr(c, "official_name"):
            names.append((c.official_name, c.alpha_3))
        if hasattr(c, "common_name"):
            names.append((c.common_name, c.alpha_3))

    q_lc = q.lower()
    contains = [(n, a3) for (n, a3) in names if q_lc in n.lower()]

    # De-dup by ISO3 preserving order
    seen = set()
    out: list[tuple[str, str]] = []
    for n, a3 in contains:
        if a3 not in seen:
            seen.add(a3)
            out.append((n, a3))

    if out:
        return out[:topn]

    # Fuzzy match
    unique_names = list(dict.fromkeys([n for n, _ in names]))
    close = difflib.get_close_matches(q, unique_names, n=topn, cutoff=0.55)
    out2: list[tuple[str, str]] = []
    used = set()
    for hit in close:
        for n, a3 in names:
            if n == hit and a3 not in used:
                out2.append((n, a3))
                used.add(a3)
                break

    return out2[:topn]


def safe_sheet_name(name: str) -> str:
    # Excel sheet name: max 31 chars, no : \ / ? * [ ]
    name = re.sub(r"[:\\\/\?\*\[\]]", "-", name).strip()
    return (name[:31] if len(name) > 31 else name) or "Sheet"


def autosize_year_columns(ws, start_col: int, years_count: int):
    ws.column_dimensions[get_column_letter(start_col)].width = 22
    for j in range(1, years_count + 1):
        ws.column_dimensions[get_column_letter(start_col + j)].width = 12


def build_indicator_sheet(
    wb: Workbook,
    country_name: str,
    country_code: str,
    indicator_code: str,
    indicator_label: str,
    df: pd.DataFrame,
    want_growth: bool,
    want_chart: bool,
    chart_path: Optional[str],
    year_from: int,
):
    ws = wb.create_sheet(title=safe_sheet_name(api_indicator(indicator_code)))

    title_font = Font(bold=True, size=16)
    subtitle_font = Font(bold=True, size=11)
    header_font = Font(bold=True, color="FFFFFF")
    label_font = Font(bold=True)
    italic_font = Font(italic=True, size=10)

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    left_top = Alignment(horizontal="left", vertical="top", wrap_text=True)

    fill_header = PatternFill("solid", fgColor="1F4E79")
    fill_label = PatternFill("solid", fgColor="D9E1F2")

    thin = Side(style="thin", color="9E9E9E")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    start_row = 5
    start_col = 2  # column B

    years = df["Year"].tolist()
    values = df["Value"].tolist()

    growth_values = None
    if want_growth:
        growth_values = (df["Value"].pct_change() * 100.0).tolist()

    max_cols = max(8, len(years) + 1)

    # Title
    ws.cell(
        row=1,
        column=start_col,
        value=f"IMF DataMapper Report — {country_name} ({country_code})",
    ).font = title_font
    ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=start_col + max_cols)
    ws.cell(row=1, column=start_col).alignment = left

    # Subtitle
    extract_time = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    ws.cell(row=2, column=start_col, value=f"Indicator: {indicator_label}").font = subtitle_font
    ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=start_col + max_cols)
    ws.cell(row=2, column=start_col).alignment = left

    ws.cell(
        row=3,
        column=start_col,
        value=f"Code: {api_indicator(indicator_code)}  |  Extracted: {extract_time}  |  From year: {year_from}",
    ).font = Font(size=10)
    ws.merge_cells(start_row=3, start_column=start_col, end_row=3, end_column=start_col + max_cols)
    ws.cell(row=3, column=start_col).alignment = left

    # Header row
    ws.cell(row=start_row, column=start_col, value="Series").font = header_font
    ws.cell(row=start_row, column=start_col).fill = fill_header
    ws.cell(row=start_row, column=start_col).alignment = center
    ws.cell(row=start_row, column=start_col).border = border

    for j, y in enumerate(years, start=1):
        c = start_col + j
        cell = ws.cell(row=start_row, column=c, value=y)
        cell.font = header_font
        cell.fill = fill_header
        cell.alignment = center
        cell.border = border

    # Level row
    r1 = start_row + 1
    ws.cell(row=r1, column=start_col, value=api_indicator(indicator_code)).font = label_font
    ws.cell(row=r1, column=start_col).fill = fill_label
    ws.cell(row=r1, column=start_col).alignment = center
    ws.cell(row=r1, column=start_col).border = border

    for j, v in enumerate(values, start=1):
        c = start_col + j
        cell = ws.cell(row=r1, column=c, value=v)
        cell.number_format = "#,##0.00"
        cell.alignment = center
        cell.border = border

    end_table_row = r1

    # Growth row (optional)
    if want_growth:
        r2 = r1 + 1
        ws.cell(row=r2, column=start_col, value="Growth (% YoY)").font = label_font
        ws.cell(row=r2, column=start_col).fill = fill_label
        ws.cell(row=r2, column=start_col).alignment = center
        ws.cell(row=r2, column=start_col).border = border

        assert growth_values is not None
        for j, gv in enumerate(growth_values, start=1):
            c = start_col + j
            val = None
            if gv is not None and not (isinstance(gv, float) and math.isnan(gv)):
                val = float(gv)
            cell = ws.cell(row=r2, column=c, value=val)
            cell.number_format = "0.00"
            cell.alignment = center
            cell.border = border

        end_table_row = r2

    ws.freeze_panes = ws.cell(row=start_row + 1, column=start_col + 1)
    autosize_year_columns(ws, start_col, len(years))

    # Footnote
    note_row = end_table_row + 2
    code_used = f"{BASE}/{api_indicator(indicator_code)}/{country_code}"
    note_text = (
        "Source: International Monetary Fund (IMF), DataMapper API (v1). "
        f"Retrieved via: {code_used}. "
        "Processed and reported using Python (pandas, matplotlib, openpyxl)."
    )
    ws.cell(row=note_row, column=start_col, value=note_text).font = italic_font
    ws.cell(row=note_row, column=start_col).alignment = left_top
    ws.merge_cells(start_row=note_row, start_column=start_col, end_row=note_row, end_column=start_col + max_cols)

    # Insert chart
    if want_chart and chart_path and Path(chart_path).exists():
        img = XLImage(chart_path)
        img.anchor = ws.cell(row=note_row + 2, column=start_col).coordinate
        ws.add_image(img)

    return ws


def build_summary_sheet(wb: Workbook, country_name: str, country_code: str, selections: list[dict]):
    ws = wb.create_sheet(title="Summary")

    title_font = Font(bold=True, size=16)
    header_font = Font(bold=True, color="FFFFFF")
    fill_header = PatternFill("solid", fgColor="1F4E79")

    thin = Side(style="thin", color="9E9E9E")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws["B1"] = f"IMF DataMapper Report — {country_name} ({country_code})"
    ws["B1"].font = title_font

    headers = ["#", "Category", "Indicator", "Code", "Growth?", "Chart?"]
    for j, h in enumerate(headers, start=2):
        cell = ws.cell(row=3, column=j, value=h)
        cell.font = header_font
        cell.fill = fill_header
        cell.alignment = center
        cell.border = border

    for i, s in enumerate(selections, start=1):
        row = 3 + i
        vals = [
            i,
            s.get("category", ""),
            s.get("label", ""),
            api_indicator(s.get("code", "")),
            "Yes" if s.get("growth") else "No",
            "Yes" if s.get("chart") else "No",
        ]
        for j, v in enumerate(vals, start=2):
            cell = ws.cell(row=row, column=j, value=v)
            cell.alignment = left if j in (3, 4, 5) else center
            cell.border = border

    ws.column_dimensions["B"].width = 6
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 45
    ws.column_dimensions["E"].width = 18
    ws.column_dimensions["F"].width = 10
    ws.column_dimensions["G"].width = 10

    ws.freeze_panes = "B4"
    return ws


def generate_excel_report(
    country_name: str,
    country_code: str,
    year_from: int,
    year_to: Optional[int],
    selections: list[dict],
    out_dir: Path,
) -> Path:
    wb = Workbook()
    wb.remove(wb.active)

    build_summary_sheet(wb, country_name, country_code, selections)

    charts_dir = out_dir / "charts_tmp"
    charts_dir.mkdir(parents=True, exist_ok=True)

    for s in selections:
        code = s.get("code", "")
        label = s.get("label", code)

        if not code:
            continue

        try:
            series = fetch_series(code, country_code)
        except Exception:
            continue

        df = pd.Series(series, name="Value").reset_index().rename(columns={"index": "Year"})
        df["Year"] = pd.to_numeric(df["Year"], errors="coerce")
        df["Value"] = pd.to_numeric(df["Value"], errors="coerce")
        df = df.dropna(subset=["Year"]).copy()
        df["Year"] = df["Year"].astype(int)

        df = df[df["Year"] >= year_from]
        if year_to is not None:
            df = df[df["Year"] <= year_to]
        df = df.sort_values("Year").reset_index(drop=True)

        if df.empty:
            continue

        chart_path = None
        if s.get("chart"):
            plt.figure()
            plt.plot(df["Year"], df["Value"])
            plt.title(f"{api_indicator(code)} — {country_name} ({country_code})")
            plt.xlabel("Year")
            plt.ylabel(api_indicator(code))
            plt.grid(True)

            chart_path = str(charts_dir / f"chart_{api_indicator(code)}.png")
            plt.savefig(chart_path, dpi=200, bbox_inches="tight")
            plt.close()

        build_indicator_sheet(
            wb=wb,
            country_name=country_name,
            country_code=country_code,
            indicator_code=code,
            indicator_label=label,
            df=df,
            want_growth=bool(s.get("growth")),
            want_chart=bool(s.get("chart")),
            chart_path=chart_path,
            year_from=year_from,
        )

    filename = f"IMF_Report_{country_code}_{datetime.now(timezone.utc).strftime('%Y%m%d_%H%M')}.xlsx"
    out_path = out_dir / filename
    wb.save(out_path)

    return out_path
