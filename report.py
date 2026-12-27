"""Build the two-weekly campaign report: python report.py [--end 2026-11-29]"""
import argparse
from pathlib import Path

import numpy as np
import pandas as pd

METRICS = ["impressions", "clicks", "cost", "conversions"]


def sample(seed: int = 23) -> pd.DataFrame:
    rng = np.random.default_rng(seed); rows = []
    for c, imp, ctr, cpc, cvr in (("Search brand", 9000, .08, .6, .09), ("Search generic", 22000, .035, 1.4, .035), ("Social prospecting", 60000, .009, .8, .012), ("Display retargeting", 40000, .004, .5, .03)):
        for d in pd.date_range("2026-09-01", "2026-11-29"):
            i = int(imp * rng.normal(1, .08) * (.8 if d.day_of_week > 4 else 1)); k = rng.binomial(i, ctr); v = rng.binomial(k, cvr)
            if c == "Search generic" and d >= pd.Timestamp("2026-11-24"):
                v = 0                                                   # the tracking tag broke
            rows.append((d, c, i, k, round(k * cpc * rng.normal(1, .05), 2), v))
    return pd.DataFrame(rows, columns=["date", "campaign", *METRICS])


def add_rates(t: pd.DataFrame) -> pd.DataFrame:
    """Rates come from totals. Averaging daily rates would give quiet days too much weight."""
    return t.assign(ctr=t.clicks / t.impressions, cpc=t.cost / t.clicks, cvr=t.conversions / t.clicks, cpa=(t.cost / t.conversions).where(t.conversions > 0))


def compare(d: pd.DataFrame, end: pd.Timestamp, days: int = 14):
    now = d[(d.date > end - pd.Timedelta(days=days)) & (d.date <= end)]
    before = d[(d.date > end - pd.Timedelta(days=2 * days)) & (d.date <= end - pd.Timedelta(days=days))]
    a, b = (add_rates(x.groupby("campaign")[METRICS].sum()) for x in (now, before))
    return a, b, a / b - 1


def anomalies(d: pd.DataFrame, end: pd.Timestamp, days: int = 14, limit: float = 4.0) -> pd.DataFrame:
    """Compare each day with the 28 days before it, using the median so that one odd day doesn't hide another."""
    out = []
    for c, g in d.sort_values("date").groupby("campaign"):
        g = g.set_index("date")
        for m in ("cost", "conversions"):
            past = g[m].shift().rolling(28, min_periods=21); mid = past.median()
            mad = past.apply(lambda x: np.median(np.abs(x - np.median(x))), raw=True) * 1.4826
            z = (g[m] - mid) / mad.clip(lower=1)
            dead = (m == "conversions") & (g[m] == 0) & (mid >= 10)      # several zero days in a row widen the normal range, so check them separately
            hit = z[((z.abs() > limit) | dead) & (z.index > end - pd.Timedelta(days=days)) & (z.index <= end)]
            out += [(t.date(), c, m, float(g[m][t]), float(mid[t])) for t in hit.index]
    return pd.DataFrame(out, columns=["date", "campaign", "metric", "value", "usual"]).sort_values(["date", "campaign"], ignore_index=True)


def findings(a: pd.DataFrame, change: pd.DataFrame, odd: pd.DataFrame) -> list[str]:
    s = [f"Total spend was {a.cost.sum():,.0f} for {a.conversions.sum():,.0f} conversions ({a.cost.sum() / a.conversions.sum():,.2f} each)."]
    for c, x in change.conversions[change.conversions.abs() > .2].items():
        s.append(f"{c}: conversions {'up' if x > 0 else 'down'} {abs(x):.0%} on the previous period.")
    zero = odd[(odd.metric == "conversions") & (odd.value == 0)].groupby("campaign").size()
    s += [f"{c}: no conversions on {n} days. Check the tracking tag before judging the campaign." for c, n in zero[zero >= 3].items()]
    return s


def write(path: Path, d: pd.DataFrame, end: pd.Timestamp) -> list[str]:
    a, b, change = compare(d, end); odd = anomalies(d, end); notes = findings(a, change, odd)
    with pd.ExcelWriter(path, engine="xlsxwriter", datetime_format="yyyy-mm-dd") as xl:
        wb = xl.book; pct, num = wb.add_format({"num_format": "+0.0%;-0.0%;0.0%"}), wb.add_format({"num_format": "#,##0.00"})
        a.to_excel(xl, sheet_name="Report", startrow=len(notes) + 3); change.to_excel(xl, sheet_name="Change"); odd.to_excel(xl, sheet_name="Unusual days", index=False); d.to_excel(xl, sheet_name="Daily data", index=False)
        ws = xl.sheets["Report"]; ws.write(0, 0, f"Campaign report, 14 days to {end.date()}", wb.add_format({"bold": True, "font_size": 14}))
        for i, n in enumerate(notes):
            ws.write(i + 1, 0, "- " + n)
        ws.set_column(0, 0, 24); ws.set_column(1, 8, 13, num); xl.sheets["Change"].set_column(0, 0, 24); xl.sheets["Change"].set_column(1, 8, 13, pct)
        xl.sheets["Change"].conditional_format(1, 1, len(change), 8, {"type": "3_color_scale", "min_color": "#F4B6A6", "mid_color": "#FFFFFF", "max_color": "#A9D3B2", "mid_type": "num", "mid_value": 0})
        xl.sheets["Unusual days"].set_column(0, 4, 20); xl.sheets["Daily data"].set_column(0, 5, 18); xl.sheets["Daily data"].autofilter(0, 0, len(d), 5)
    return notes


if __name__ == "__main__":
    p = argparse.ArgumentParser(); p.add_argument("--end", default="2026-11-29"); end = pd.Timestamp(p.parse_args().end)
    Path("outputs").mkdir(exist_ok=True); print("\n".join(write(Path(f"outputs/campaign_report_{end.date()}.xlsx"), sample(), end)))
