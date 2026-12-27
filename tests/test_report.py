import pandas as pd
import pytest

from report import add_rates, anomalies, compare, sample, write

END = pd.Timestamp("2026-11-29")


def test_periods_are_14_days_and_do_not_overlap():
    d = sample(); a, b, _ = compare(d, END)
    assert a.cost.sum() == pytest.approx(d[d.date.between("2026-11-16", "2026-11-29")].cost.sum())
    assert b.cost.sum() == pytest.approx(d[d.date.between("2026-11-02", "2026-11-15")].cost.sum())


def test_no_conversions_gives_blank_cost_per_conversion():
    t = add_rates(pd.DataFrame({"impressions": [100], "clicks": [10], "cost": [5.0], "conversions": [0]})); assert t.cpa.isna().all() and t.ctr[0] == .1


def test_broken_tag_is_found():
    odd = anomalies(sample(), END); z = odd[(odd.campaign == "Search generic") & (odd.value == 0)]
    assert len(z) == 6 and str(z.date.min()) == "2026-11-24"


def test_workbook(tmp_path):
    notes = write(tmp_path / "r.xlsx", sample(), END); assert any("tracking tag" in n for n in notes)
    assert pd.ExcelFile(tmp_path / "r.xlsx").sheet_names == ["Report", "Change", "Unusual days", "Daily data"]
