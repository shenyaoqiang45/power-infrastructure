"""Test >=14-BA-per-hour guard effect on monthly stats."""
import pandas as pd

US48_BAS = [
    "ERCO", "CISO", "FPL", "DUK", "AZPS", "ISNE", "CPLE", "FPC",
    "BPAT", "BANC", "AECI", "FMPP", "IPCO", "JEA", "AVA",
]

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
sub = df[df["Balancing Authority"].isin(US48_BAS)]

g = sub.groupby("ts")["gw"]
hourly = g.sum()
count = g.count()
bad = hourly[count < 14]
print("hours with <14 BAs:", len(bad))
print(bad.head(20))
clean = hourly[count >= 14]
print("\nlast hour with 15/15:", count[count == 15].index.max())
print("clean hours:", len(clean))
for month in range(1, 9):
    s = clean[(clean.index.month == month) & (clean.index.year == 2026)]
    if s.empty:
        continue
    print("2026-%02d  avg=%6.1f  peak=%6.1f  min=%6.1f  hours=%4d  lf=%.3f"
          % (month, s.mean(), s.max(), s.min(), len(s), s.mean() / s.max()))
