"""Aggregate EIA-930 Jan-Aug 2026 using the July script's exact methodology.

BA sets and filters mirror update_workbook_july_2026.py so new numbers are
comparable with what's already in the workbook.
"""
import pandas as pd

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

frames = []
for f in ["EIA930_BALANCE_2026_Jan_Jun.csv", "EIA930_BALANCE_2026_Jul_Dec.csv"]:
    d = pd.read_csv(f, usecols=["Balancing Authority", "UTC Time at End of Hour",
                                "Demand (MW)"], low_memory=False)
    frames.append(d)
df = pd.concat(frames, ignore_index=True)
df["ts"] = pd.to_datetime(df["UTC Time at End of Hour"], errors="coerce",
                          format="%m/%d/%Y %I:%M:%S %p")
df["gw"] = pd.to_numeric(df["Demand (MW)"], errors="coerce") / 1000
df = df.dropna(subset=["ts", "gw"]).query("gw >= 0 and gw <= 100")

print("coverage:", df["ts"].min(), "->", df["ts"].max())

sub = df[df["Balancing Authority"].isin(US48_BAS)]
hourly = sub.groupby("ts")["gw"].sum()
print("\n== US48 proxy (July-script 15 BAs), YTD Jan 1 - Aug 24 ==")
print("hours:", len(hourly), "| avg: %.1f GW | peak: %.1f GW @ %s"
      % (hourly.mean(), hourly.max(), hourly.idxmax()))

print("\n== Monthly ==")
for month in range(1, 9):
    s = hourly[(hourly.index.month == month) & (hourly.index.year == 2026)]
    if s.empty:
        continue
    print("2026-%02d  avg=%6.1f  peak=%6.1f  min=%6.1f  hours=%4d  lf=%.3f  peak_ts=%s"
          % (month, s.mean(), s.max(), s.min(), len(s), s.mean() / s.max(), s.idxmax()))

print("\n== Regional (Jan 1 - Aug 24) ==")
for region, bas in REGION_BAS.items():
    rh = df[df["Balancing Authority"].isin(bas)].groupby("ts")["gw"].sum()
    if rh.empty:
        continue
    print("%-4s avg=%6.1f peak=%6.1f min=%6.1f hours=%4d p2a=%.2f peak_ts=%s"
          % (region, rh.mean(), rh.max(), rh.min(), len(rh),
             rh.max() / rh.mean(), rh.idxmax()))

print("\n== BA-level (Jan 1 - Aug 24) ==")
rows = []
for ba in US48_BAS:
    b = df[df["Balancing Authority"] == ba]
    if b.empty:
        continue
    rows.append((ba, b["gw"].mean(), b["gw"].max(), len(b)))
for ba, avg, peak, n in sorted(rows, key=lambda x: -x[2]):
    print("%-5s avg=%6.1f peak=%6.1f hours=%4d" % (ba, avg, peak, n))

# PJM / MISO / ERCOT context (no 100 GW cap, outliers >3x BA median dropped)
print("\n== Big-BA reference (raw, outliers filtered) ==")
full = pd.concat(frames, ignore_index=True)
full["ts"] = pd.to_datetime(full["UTC Time at End of Hour"], errors="coerce",
                            format="%m/%d/%Y %I:%M:%S %p")
full["gw"] = pd.to_numeric(full["Demand (MW)"], errors="coerce") / 1000
full = full.dropna(subset=["ts", "gw"])
med = full.groupby("Balancing Authority")["gw"].transform("median")
full = full[full["gw"] <= 3 * med]
for ba in ["PJM", "MISO", "ERCO", "TVA", "SOCO"]:
    b = full[(full["Balancing Authority"] == ba) & (full["ts"] >= "2026-07-01")]
    if b.empty:
        continue
    i = b["gw"].idxmax()
    print("%-5s Jul-Aug peak %6.1f GW @ %s UTC | YTD peak %6.1f GW"
          % (ba, b.loc[i, "gw"], b.loc[i, "ts"],
             full[full["Balancing Authority"] == ba]["gw"].max()))

print("\n== Latest 168h sample window ==")
print(hourly.index.max() - pd.Timedelta(days=7), "->", hourly.index.max())
