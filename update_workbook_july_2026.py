"""
July 2026 workbook update:
1. Apply June 25 P0 fixes
2. Add PJM July emergency events
3. Refresh EIA hourly aggregation
"""
from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "North_America_Power_Infrastructure_Leading_Indicators_Updated.xlsx"
BACKUP = ROOT / "North_America_Power_Infrastructure_Leading_Indicators_Updated_backup_2026-07-06.xlsx"
EIA_CSV = ROOT / "EIA930_BALANCE_2026_Jan_Jun.csv"

UPDATE_DATE = "July 6, 2026"
EIA_TIMESTAMP = datetime(2026, 7, 1, 7, 0)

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


def load_eia() -> pd.DataFrame:
    df = pd.read_csv(
        EIA_CSV,
        usecols=["Balancing Authority", "UTC Time at End of Hour", "Demand (MW)"],
        low_memory=False,
    )
    df["ts"] = pd.to_datetime(df["UTC Time at End of Hour"], errors="coerce")
    df["gw"] = pd.to_numeric(df["Demand (MW)"], errors="coerce") / 1000
    return df.dropna(subset=["ts", "gw"]).query("gw >= 0 and gw <= 100")


def aggregate_eia(df: pd.DataFrame) -> dict:
    sub = df[df["Balancing Authority"].isin(US48_BAS)]
    hourly = sub.groupby("ts")["gw"].sum()
    peak_ts = hourly.idxmax()
    peak_gw = round(float(hourly.max()), 1)
    latest = hourly[hourly.index <= EIA_TIMESTAMP]
    reliable = latest[latest >= 150]
    latest_gw = round(float(reliable.iloc[-1] if len(reliable) else latest.iloc[-1]), 1)

    monthly_rows = []
    for month in range(1, 8):
        s = hourly[(hourly.index.month == month) & (hourly.index.year == 2026)]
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
        rsub = df[df["Balancing Authority"].isin(bas)]
        rh = rsub.groupby("ts")["gw"].sum()
        if rh.empty:
            continue
        rpeak_ts = rh.idxmax()
        regional_rows.append(
            {
                "region": region,
                "avg": round(float(rh.mean()), 1),
                "peak": round(float(rh.max()), 1),
                "min": round(float(rh.min()), 1),
                "hours": int(len(rh)),
                "peak_to_avg": round(float(rh.max() / rh.mean()), 2),
                "peak_ts": rpeak_ts,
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

    pjm_raw = pd.read_csv(
        EIA_CSV,
        usecols=["Balancing Authority", "UTC Time at End of Hour", "Demand (MW)"],
        low_memory=False,
    )
    pjm_raw["ts"] = pd.to_datetime(pjm_raw["UTC Time at End of Hour"], errors="coerce")
    pjm_raw["gw"] = pd.to_numeric(pjm_raw["Demand (MW)"], errors="coerce") / 1000
    pjm = pjm_raw[(pjm_raw["Balancing Authority"] == "PJM") & pjm_raw["gw"].notna() & (pjm_raw["gw"] > 0)]
    pjm_peak = round(float(pjm["gw"].max()), 1) if not pjm.empty else None
    pjm_peak_ts = pjm.loc[pjm["gw"].idxmax(), "ts"] if not pjm.empty else None

    sample = hourly[hourly.index >= hourly.index.max() - pd.Timedelta(days=14)]
    sample = sample.reset_index().rename(columns={"ts": "Timestamp", "gw": "US48 Demand GW"})

    return {
        "peak_gw": peak_gw,
        "peak_ts": peak_ts,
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


def apply_p0_fixes(wb):
    ws = wb["Data_Update_2026"]
    set_cell(ws, "D8", 246)
    set_cell(ws, "F8", "Revert")
    set_cell(ws, "H8", "Reverted to official NERC 246 GW winter peak (June 25 verification)")

    set_cell(ws, "D9", 438)
    set_cell(ws, "F9", "+873%")
    set_cell(ws, "G9", "ERCOT June 2026 Trending Topic PDF / 2026-06-18")
    set_cell(ws, "H9", "REVISED: Queue up from 410 GW (Apr 2026) to 438 GW; ~90% data centers")

    set_cell(ws, "D10", "~394")
    set_cell(ws, "F10", "+1,613%")
    set_cell(ws, "G10", "Derived: 438 GW x ~90% data center share")
    set_cell(ws, "H10", "Recalculated from revised ERCOT large-load queue")

    set_cell(ws, "D25", 227.8)
    set_cell(ws, "H25", "FIXED: S&P Global 2026E utility CAPEX (was decimal error 2,278)")

    set_cell(ws, "D26", 233.3)
    set_cell(ws, "H26", "FIXED: S&P Global 2027E utility CAPEX (was decimal error 2,330)")

    ws = wb["Charts_Analysis"]
    set_cell(ws, "D7", 246)
    set_cell(ws, "D8", 438)
    set_cell(ws, "D9", 394)

    ws = wb["Cover"]
    set_cell(ws, "D10", "438 GW")
    set_cell(ws, "D12", "90% data center share")

    ws = wb["A_Share_Mapping"]
    for row in range(7, 27):
        for col in range(6, 12):
            val = ws.cell(row, col).value
            if isinstance(val, str):
                if "410 GW" in val:
                    ws.cell(row, col).value = val.replace("410 GW", "438 GW")
                if "357 GW" in val:
                    ws.cell(row, col).value = val.replace("357 GW", "394 GW")

    ws = wb["Sources"]
    set_cell(ws, "D14", "ERCOT June 2026 queue data: 438 GW large load queue, ~90% data centers.")
    set_cell(ws, "D16", "2026E $227.8 bn / 2027E $233.3 bn utility CAPEX; decimal error corrected.")
    set_cell(ws, "C32", "ERCOT data center queue: 23 GW -> ~394 GW represents the most significant revision.")


def add_pjm_july_events(wb, eia_stats: dict):
    ws = wb["Data_Update_2026"]

    set_cell(ws, "B66", "6. PJM July 2026 Emergency Events (New)")
    headers = ("Indicator", "Original Value", "2026 Update", "Unit", "Change", "Source / Period", "Interpretation")
    for col, header in enumerate(headers, start=2):
        set_cell(ws, f"{openpyxl.utils.get_column_letter(col)}67", header)

    new_rows = [
        (
            "PJM operational peak (2026-07-02)",
            "—",
            162.7,
            "GW",
            "New",
            "PJM / DOE emergency filing / 2026-07-02 heat wave",
            "Preliminary peak ~162,700 MW; within 2% of all-time record 165,563 MW (2006)",
        ),
        (
            "PJM prior all-time summer peak",
            "—",
            165.563,
            "GW",
            "New",
            "PJM historical peak / 2006-08-02",
            "Benchmark record; July 2026 heat wave approached but did not exceed",
        ),
        (
            "PJM demand growth (2024-2030)",
            "—",
            32,
            "GW",
            "New",
            "PJM load forecast / Canary Media citation",
            "Net peak growth; all but ~2 GW attributed to data centers",
        ),
        (
            "DOE emergency order (Section 202(c))",
            "—",
            "202-26-32 / 33",
            "orders",
            "New",
            "DOE / effective 2026-06-30 to 2026-07-03+",
            "Authorizes PJM to exceed plant limits and curtail >=50 MW data centers to backup power",
        ),
        (
            "PJM wholesale peak price (Western Hub)",
            "—",
            1222.75,
            "USD/MWh",
            "New",
            "Yes Energy / 2026-07 heat wave",
            "Day-ahead settlement spike; ~3x comparable 2025 summer peak",
        ),
        (
            "PJM capacity price increase (3 auctions)",
            "—",
            "+1,053%",
            "%",
            "New",
            "PJM RPM / $28.92 (2022/23) to $333.44 (2027/28)",
            "Validates scarcity pricing thesis; 63% of run-up tied to data center demand per MA",
        ),
        (
            "PJM EIA BA peak (reference)",
            "—",
            eia_stats.get("pjm_eia_peak", 150.1),
            "GW",
            "New",
            f"EIA Form 930 / {eia_stats.get('pjm_eia_peak_ts', EIA_TIMESTAMP)}",
            "EIA-reported PJM balancing authority peak; lower than RTO operational total",
        ),
    ]

    start_row = 68
    for i, row_data in enumerate(new_rows):
        r = start_row + i
        set_cell(ws, f"B{r}", row_data[0])
        set_cell(ws, f"C{r}", row_data[1])
        set_cell(ws, f"D{r}", row_data[2])
        set_cell(ws, f"E{r}", row_data[3])
        set_cell(ws, f"F{r}", row_data[4])
        set_cell(ws, f"G{r}", row_data[5])
        set_cell(ws, f"H{r}", row_data[6])

    set_cell(ws, "H56", "HISTORIC: $28.92 to $329; +1,038% in three auctions; scarcity signal intensified Jul 2026")
    set_cell(ws, "H57", "Record $333.44/MW-day; cumulative +1,053% from 2022/23; 63% tied to data centers")

    ws = wb["Cover"]
    set_cell(ws, "B3", "Leading Indicators Dashboard — July 2026 Update")
    set_cell(ws, "B6", f"Data updated: {UPDATE_DATE} | EIA timestamp: {EIA_TIMESTAMP:%Y-%m-%d %H:%M}")

    ws = wb["Sources"]
    next_row = 34
    sources = [
        (
            "DOE Emergency Order 202-26-32",
            "https://www.energy.gov/documents/doe-order-no-202-26-32",
            "PJM heat-wave emergency; generation above operating limits Jun 30-Jul 3 2026.",
        ),
        (
            "DOE Emergency Order 202-26-33 (data center curtailment)",
            "https://www.energy.gov/documents/doe-order-no-202-26-33",
            "Authorizes >=50 MW large loads to switch to backup generation before EEA-3.",
        ),
        (
            "PJM July 2026 heat wave coverage",
            "https://www.electricchoice.com/blog/pjm-emergency-order-heat-wave-2026/",
            "Operational peak forecast, emergency alert stack, demand response context.",
        ),
        (
            "July 2026 data refresh",
            f"EIA930_BALANCE_2026_Jan_Jun.csv / {UPDATE_DATE}",
            "Re-aggregated US48 proxy demand from 15 primary balancing authorities.",
        ),
    ]
    for i, (name, url, use) in enumerate(sources):
        r = next_row + i
        set_cell(ws, f"B{r}", name)
        set_cell(ws, f"C{r}", url)
        set_cell(ws, f"D{r}", use)


def refresh_eia_sheet(wb, stats: dict):
    ws = wb["EIA_Hourly_Data"]
    ws["A1"] = "EIA Hourly Grid Monitor — 2026 YTD US Lower-48 Demand Aggregation (refreshed Jul 6, 2026)"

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

    sample = stats["sample"].tail(168)
    ws["A47"] = "Recent Hourly US48 Demand Sample (last 7 days in downloaded file)"
    ws["A48"] = "Timestamp"
    ws["B48"] = "US48 Demand GW"
    for i, (_, srow) in enumerate(sample.iterrows()):
        r = 49 + i
        set_cell(ws, f"A{r}", srow["Timestamp"].to_pydatetime())
        set_cell(ws, f"B{r}", round(float(srow["US48 Demand GW"]), 1))

    ws_inputs = wb["Inputs"]
    set_cell(ws_inputs, "B4", EIA_TIMESTAMP)

    ws_data = wb["Data_Update_2026"]
    set_cell(ws_data, "D13", stats["peak_gw"])
    set_cell(ws_data, "F13", "Updated")
    set_cell(
        ws_data,
        "G13",
        f"EIA Form 930 refresh / {stats['peak_ts']:%Y-%m-%d %H:%M}",
    )
    set_cell(
        ws_data,
        "H13",
        "Summer peak now exceeds winter YTD; 15-BA US48 proxy aggregation from EIA balance file",
    )

    ws_calcs = wb["Calcs"]
    set_cell(ws_calcs, "B4", stats["peak_gw"])
    set_cell(ws_calcs, "B17", stats["peak_ts"].to_pydatetime())
    set_cell(ws_calcs, "B18", stats["latest_gw"])

    ws_out = wb["Outputs"]
    set_cell(ws_out, "B8", stats["peak_gw"])


def main():
    if not WORKBOOK.exists():
        raise FileNotFoundError(WORKBOOK)
    if not EIA_CSV.exists():
        raise FileNotFoundError(EIA_CSV)

    shutil.copy2(WORKBOOK, BACKUP)
    print(f"Backup -> {BACKUP.name}")

    df = load_eia()
    stats = aggregate_eia(df)
    print(f"US48 proxy peak: {stats['peak_gw']} GW at {stats['peak_ts']}")
    print(f"PJM EIA peak: {stats['pjm_eia_peak']} GW")

    wb = openpyxl.load_workbook(WORKBOOK)
    apply_p0_fixes(wb)
    add_pjm_july_events(wb, stats)
    refresh_eia_sheet(wb, stats)
    wb.save(WORKBOOK)
    wb.close()
    print(f"Saved -> {WORKBOOK.name}")


if __name__ == "__main__":
    main()
