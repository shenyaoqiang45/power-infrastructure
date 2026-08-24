"""
August 2026 workbook update (overlay on July 6 baseline):
1. Extend EIA hourly aggregation through Aug 23, 2026 (official sixMonthFiles
   EIA930_BALANCE_2026_Jul_Dec.csv downloaded from eia.gov on Aug 24, 2026).
   Methodology mirrors update_workbook_july_2026.py (same 15-BA US48 proxy,
   same 0-100 GW row filter) with one addition: hours with fewer than 14 of
   15 BAs reporting are dropped to avoid partial-hour min artifacts.
2. Add ERCOT all-time peak record (ercot.com, settled 91,089 MW Jul 22).
3. Correct PJM Jul 2 peak: unrestricted 168,158 MW = new all-time record
   (PJM OC hot-weather update, Jul 9 2026).
4. Add PJM 2028/2029 BRA results (pjm.com report, Jul 14 2026).
5. Add DOE 202(c) orders issued Jul 6 - Aug 24 (energy.gov list).
"""
from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "North_America_Power_Infrastructure_Leading_Indicators_Updated.xlsx"
BACKUP = ROOT / "North_America_Power_Infrastructure_Leading_Indicators_Updated_backup_2026-08-24.xlsx"
EIA_CSVS = [
    ROOT / "EIA930_BALANCE_2026_Jan_Jun.csv",
    ROOT / "EIA930_BALANCE_2026_Jul_Dec.csv",
]

UPDATE_DATE = "August 24, 2026"
MIN_BAS_PER_HOUR = 14  # drop partial-reporting hours

US48_BAS = [
    "ERCO", "CISO", "FPL", "DUK", "AZPS", "ISNE", "CPLE", "FPC",
    "BPAT", "BANC", "AECI", "FMPP", "IPCO", "JEA", "AVA",
]

REGION_BAS = {
    "TEX": ["ERCO"],
    "FLA": ["FPL", "FPC", "JEA", "FMPP"],
    "CAL": ["CISO", "BANC"],
    "CAR": ["DUK", "CPLE"],
    "SW": ["AZPS"],
    "NE": ["ISNE"],
    "NW": ["BPAT", "AVA"],
    "MIDW": ["AECI"],
}


def load_eia() -> tuple[pd.DataFrame, pd.DataFrame]:
    """Return (filtered df for proxy stats, raw df for big-BA reference peaks)."""
    frames = []
    for f in EIA_CSVS:
        d = pd.read_csv(
            f,
            usecols=["Balancing Authority", "UTC Time at End of Hour", "Demand (MW)"],
            low_memory=False,
        )
        frames.append(d)
    raw = pd.concat(frames, ignore_index=True)
    raw["ts"] = pd.to_datetime(
        raw["UTC Time at End of Hour"], errors="coerce", format="%m/%d/%Y %I:%M:%S %p"
    )
    raw["gw"] = pd.to_numeric(raw["Demand (MW)"], errors="coerce") / 1000
    raw = raw.dropna(subset=["ts", "gw"])
    df = raw.query("gw >= 0 and gw <= 100")
    return df, raw


def aggregate_eia(df: pd.DataFrame, raw: pd.DataFrame) -> dict:
    sub = df[df["Balancing Authority"].isin(US48_BAS)]
    grouped = sub.groupby("ts")["gw"]
    hourly = grouped.sum()
    counts = grouped.count()
    clean = hourly[counts >= MIN_BAS_PER_HOUR]

    peak_ts = clean.idxmax()
    peak_gw = round(float(clean.max()), 1)
    latest_ts = clean.index.max()
    latest_gw = round(float(clean.iloc[-1]), 1)

    monthly_rows = []
    for month in range(1, 9):
        s = clean[(clean.index.month == month) & (clean.index.year == 2026)]
        if s.empty:
            continue
        monthly_rows.append(
            {
                "month": f"2026-{month:02d}",
                "avg": round(float(s.mean()), 1),
                "peak": round(float(s.max()), 1),
                "min": round(float(s.min()), 1),
                "hours": int(len(s)),
                "lf": round(float(s.mean() / s.max()), 3) if s.max() else None,
            }
        )

    regional_rows = []
    for region, bas in REGION_BAS.items():
        rh = df[df["Balancing Authority"].isin(bas)].groupby("ts")["gw"].sum()
        if rh.empty:
            continue
        regional_rows.append(
            {
                "region": region,
                "avg": round(float(rh.mean()), 1),
                "peak": round(float(rh.max()), 1),
                "min": round(float(rh.min()), 1),
                "hours": int(len(rh)),
                "peak_to_avg": round(float(rh.max() / rh.mean()), 2),
                "peak_ts": rh.idxmax(),
            }
        )

    ba_rows = []
    for ba in US48_BAS:
        b = df[df["Balancing Authority"] == ba]
        if b.empty:
            continue
        ba_rows.append(
            {
                "ba": ba,
                "avg": round(float(b["gw"].mean()), 1),
                "peak": round(float(b["gw"].max()), 1),
                "hours": int(len(b)),
            }
        )
    ba_rows.sort(key=lambda x: x["peak"], reverse=True)

    # PJM BA reference peak from raw file (no 100 GW cap; 200 GW sanity bound
    # guards against EIA feed outliers like the TVA 924,880 MW bad row).
    pjm = raw[
        (raw["Balancing Authority"] == "PJM")
        & raw["gw"].notna()
        & (raw["gw"] > 0)
        & (raw["gw"] <= 200)
    ]
    pjm_peak = round(float(pjm["gw"].max()), 1)
    pjm_peak_ts = pjm.loc[pjm["gw"].idxmax(), "ts"]

    sample = clean.tail(168).reset_index()
    sample.columns = ["Timestamp", "US48 Demand GW"]

    return {
        "peak_gw": peak_gw,
        "peak_ts": peak_ts,
        "latest_ts": latest_ts,
        "latest_gw": latest_gw,
        "monthly_rows": monthly_rows,
        "regional_rows": regional_rows,
        "ba_rows": ba_rows,
        "pjm_eia_peak": pjm_peak,
        "pjm_eia_peak_ts": pjm_peak_ts,
        "sample": sample,
    }


def set_cell(ws, addr, value):
    ws[addr] = value


def refresh_eia_sheet(wb, stats: dict):
    ws = wb["EIA_Hourly_Data"]
    ws["A1"] = (
        "EIA Hourly Grid Monitor — 2026 YTD US Lower-48 Demand Aggregation "
        "(refreshed Aug 24, 2026; hours with <14 of 15 BAs dropped)"
    )

    for i, row in enumerate(stats["monthly_rows"]):
        r = 5 + i
        set_cell(ws, f"A{r}", row["month"])
        set_cell(ws, f"B{r}", row["avg"])
        set_cell(ws, f"C{r}", row["peak"])
        set_cell(ws, f"D{r}", row["min"])
        set_cell(ws, f"E{r}", row["hours"])
        if row["lf"] is not None:
            set_cell(ws, f"F{r}", row["lf"])

    for i, row in enumerate(stats["regional_rows"]):
        r = 16 + i
        set_cell(ws, f"A{r}", row["region"])
        set_cell(ws, f"B{r}", row["avg"])
        set_cell(ws, f"C{r}", row["peak"])
        set_cell(ws, f"D{r}", row["min"])
        set_cell(ws, f"E{r}", row["hours"])
        set_cell(ws, f"F{r}", row["peak_to_avg"])
        set_cell(ws, f"G{r}", row["peak_ts"])
        set_cell(ws, f"H{r}", row["peak"])

    for i, row in enumerate(stats["ba_rows"]):
        r = 29 + i
        set_cell(ws, f"A{r}", row["ba"])
        set_cell(ws, f"B{r}", row["avg"])
        set_cell(ws, f"C{r}", row["peak"])
        set_cell(ws, f"D{r}", row["hours"])

    # clear previous hourly sample then write the new one
    for r in range(49, 230):
        set_cell(ws, f"A{r}", None)
        set_cell(ws, f"B{r}", None)
    ws["A47"] = "Recent Hourly US48 Demand Sample (last 7 days in downloaded files)"
    ws["A48"] = "Timestamp"
    ws["B48"] = "US48 Demand GW"
    for i, (_, srow) in enumerate(stats["sample"].iterrows()):
        r = 49 + i
        set_cell(ws, f"A{r}", srow["Timestamp"].to_pydatetime())
        set_cell(ws, f"B{r}", round(float(srow["US48 Demand GW"]), 1))


def add_august_section(wb, stats: dict):
    ws = wb["Data_Update_2026"]

    # Row 13: US48 YTD peak refresh
    set_cell(ws, "D13", stats["peak_gw"])
    set_cell(ws, "F13", "Updated")
    set_cell(ws, "G13", f"EIA Form 930 refresh / {stats['peak_ts']:%Y-%m-%d %H:%M}")
    set_cell(
        ws,
        "H13",
        "YTD peak migrated Jun 11 -> Aug 18 (255.7 GW); three successive summer "
        "heat waves lifted the 15-BA US48 proxy",
    )

    # Row 68: correct PJM Jul 2 peak interpretation with official PJM OC data
    set_cell(
        ws,
        "H68",
        "CORRECTED (PJM OC Jul 9): metered 162.7 GW after ~6.1 GW demand response; "
        "unrestricted 168,158 MW is a NEW all-time record, above 165,563 MW (2006)",
    )

    # Row 74: PJM EIA BA peak now covers Jul-Aug
    set_cell(ws, "D74", stats["pjm_eia_peak"])
    set_cell(ws, "G74", f"EIA Form 930 / {stats['pjm_eia_peak_ts']:%Y-%m-%d %H:%M:%S}")
    set_cell(
        ws,
        "H74",
        "EIA-reported PJM BA peak on Jul 2; consistent with RTO metered peak 162.7 GW",
    )

    set_cell(ws, "B77", "7. August 2026 Refresh — Summer Records & DOE Emergency Orders (New)")
    headers = ("Indicator", "Original Value", "2026 Update", "Unit", "Change", "Source / Period", "Interpretation")
    for col, header in enumerate(headers, start=2):
        set_cell(ws, f"{openpyxl.utils.get_column_letter(col)}78", header)

    new_rows = [
        (
            "ERCOT all-time peak demand (settled)",
            85.508,
            91.089,
            "GW",
            "+6.5% record",
            "ERCOT yearly peak records / 2026-07-22 17:00 CT",
            "Preliminary 91,308 MW settled to 91,089 MW; prior record Aug 10 2023; "
            "normal operations, no EEA; unofficial until final settlement",
        ),
        (
            "ERCOT generation mix at record hour",
            "—",
            "48% gas + 32% solar",
            "share",
            "New",
            "EIA Today in Energy / hour ending 2026-07-22 18:00 CT",
            "Record met primarily by gas and solar; EIA-930 ERCO peak 91.1 GW matches",
        ),
        (
            "PJM unrestricted peak load (all-time)",
            165.563,
            168.158,
            "GW",
            "NEW ALL-TIME",
            "PJM OC hot-weather update / 2026-07-02 17:00-18:00 ET",
            "First all-time record since Aug 2 2006; demand response (~6.1 GW) "
            "suppressed metered load to 162.7 GW",
        ),
        (
            "PJM footprint-average temperature",
            "—",
            97,
            "°F",
            "New record",
            "PJM Inside Lines / 2026-07-02",
            "Hottest footprint-average reading on record; Mid-Atlantic low 100s F",
        ),
        (
            "PJM capacity price (2028/2029 BRA)",
            333.44,
            325.00,
            "USD/MW-day",
            "-2.5% (at cap)",
            "PJM 2028/29 BRA report / 2026-07-14",
            "3rd consecutive auction at FERC cap; cap floats with reference-resource "
            "accreditation, not softer fundamentals",
        ),
        (
            "PJM capacity shortfall (2028/29)",
            "~6.5",
            6.831,
            "GW",
            "Widened",
            "PJM 2028/29 BRA report / 138,317.8 MW UCAP cleared",
            "2nd straight shortfall vs reliability requirement; reserve margin 14.7% "
            "vs 20% target; only 525 MW new generation cleared",
        ),
        (
            "PJM BRA simulated uncapped price",
            529.80,
            554.72,
            "USD/MW-day",
            "New",
            "PJM 2028/29 BRA report simulation",
            "COMED LDA would clear $776.69; cleared value $16.4 bn vs $29.7 bn uncapped; "
            "next BRA (2029/30) Dec 2026, last under current cap authorization",
        ),
        (
            "DOE 202(c) orders issued Jul 6 - Aug 24",
            "—",
            12,
            "orders",
            "New",
            "DOE 2026 202(c) orders page / energy.gov",
            "PJM 32A/33A/35, Duke 34, SPP 36/37/37A, Guam 38, PREPA 25-1E/2E, "
            "MISO Campbell 39, Wagner 25A, Eddystone 40",
        ),
        (
            "Eddystone Units 3&4 availability mandate",
            "—",
            "Aug 23 - Nov 20",
            "period",
            "New",
            "DOE Order 202-26-40 / 2026-08-21",
            "3rd extension past planned May 31 2025 retirement; PJM + Constellation, "
            "economic dispatch required",
        ),
        (
            "MISO J.H. Campbell coal plant mandate",
            "—",
            "Aug 17 - Nov 14",
            "period",
            "New",
            "DOE Order 202-26-39 / 2026-08-14",
            "2nd 202(c) order keeping plant available past May 31 2025 shutdown date; "
            "MISO + Consumers Energy",
        ),
        (
            "US48 proxy summer peak (15-BA)",
            234.1,
            stats["peak_gw"],
            "GW",
            "Updated",
            f"EIA Form 930 / {stats['peak_ts']:%Y-%m-%d %H:%M} UTC",
            "July avg 197.6 GW (+8.2% vs Jun), Aug-to-date 204.2 GW; peaks stepped up "
            "252.4 (Jul 22) -> 255.7 (Aug 18)",
        ),
    ]

    start_row = 79
    for i, row_data in enumerate(new_rows):
        r = start_row + i
        set_cell(ws, f"B{r}", row_data[0])
        set_cell(ws, f"C{r}", row_data[1])
        set_cell(ws, f"D{r}", row_data[2])
        set_cell(ws, f"E{r}", row_data[3])
        set_cell(ws, f"F{r}", row_data[4])
        set_cell(ws, f"G{r}", row_data[5])
        set_cell(ws, f"H{r}", row_data[6])


def refresh_kpi_cells(wb, stats: dict):
    set_cell(wb["Inputs"], "B4", stats["latest_ts"].to_pydatetime())

    ws = wb["Calcs"]
    set_cell(ws, "B4", stats["peak_gw"])
    set_cell(ws, "B17", stats["peak_ts"].to_pydatetime())
    set_cell(ws, "B18", stats["latest_gw"])

    set_cell(wb["Outputs"], "B8", stats["peak_gw"])

    ws = wb["Cover"]
    set_cell(ws, "B3", "Leading Indicators Dashboard — August 2026 Update")
    set_cell(
        ws,
        "B6",
        f"Data updated: {UPDATE_DATE} | EIA timestamp: {stats['latest_ts']:%Y-%m-%d %H:%M}",
    )


def add_sources(wb):
    ws = wb["Sources"]
    sources = [
        (
            "ERCOT Yearly Peak Demand Records",
            "https://www.ercot.com/static-assets/data/news/content/a-peak-demand/all-time-records.htm",
            "All-time record 91,089 MW settled (91,308 MW preliminary) on 2026-07-22; "
            "page updated Aug 18, 2026.",
        ),
        (
            "PJM 2028/2029 Base Residual Auction Report",
            "https://www.pjm.com/-/media/DotCom/markets-ops/rpm/rpm-auction-info/2028-2029/2028-2029-bra-results-report.pdf",
            "$325.00/MW-day at FERC cap; 138,317.8 MW UCAP cleared; 6,831 MW short of "
            "reliability requirement; released Jul 14, 2026.",
        ),
        (
            "PJM OC Hot Weather Update (Jun 29 - Jul 5)",
            "https://www.pjm.com/-/media/DotCom/committees-groups/committees/oc/2026/20260709/20260709-item-04---hot-weather-update---presentation.pdf",
            "Unrestricted peak 168,158 MW on Jul 2 = new all-time record; ~6.1 GW demand "
            "response; DOE 202(c) orders granted.",
        ),
        (
            "DOE 2026 Section 202(c) Orders list",
            "https://www.energy.gov/ceser/2026-doe-202c-orders",
            "12 new/extended orders Jul 6 - Aug 24: PJM 32A/33A/35, Duke 34, SPP 36/37/37A, "
            "Guam 38, PREPA 25-1E/2E, MISO Campbell 39, Wagner 25A, Eddystone 40.",
        ),
        (
            "August 2026 data refresh",
            f"EIA930_BALANCE_2026_Jul_Dec.csv / {UPDATE_DATE}",
            "Extended US48 proxy aggregation through Aug 23; hours with <14 of 15 BAs "
            "reporting dropped to remove partial-hour min artifacts.",
        ),
    ]
    for i, (name, url, use) in enumerate(sources):
        r = 38 + i
        set_cell(ws, f"B{r}", name)
        set_cell(ws, f"C{r}", url)
        set_cell(ws, f"D{r}", use)


def main():
    if not WORKBOOK.exists():
        raise FileNotFoundError(WORKBOOK)
    for f in EIA_CSVS:
        if not f.exists():
            raise FileNotFoundError(f)

    shutil.copy2(WORKBOOK, BACKUP)
    print(f"Backup -> {BACKUP.name}")

    df, raw = load_eia()
    stats = aggregate_eia(df, raw)
    print(f"US48 proxy peak: {stats['peak_gw']} GW at {stats['peak_ts']}")
    print(f"Latest hour: {stats['latest_ts']} = {stats['latest_gw']} GW")
    print(f"PJM EIA peak: {stats['pjm_eia_peak']} GW at {stats['pjm_eia_peak_ts']}")
    for m in stats["monthly_rows"]:
        print(" ", m)

    wb = openpyxl.load_workbook(WORKBOOK)
    refresh_eia_sheet(wb, stats)
    add_august_section(wb, stats)
    refresh_kpi_cells(wb, stats)
    add_sources(wb)
    wb.save(WORKBOOK)
    wb.close()
    print(f"Saved -> {WORKBOOK.name}")


if __name__ == "__main__":
    main()
