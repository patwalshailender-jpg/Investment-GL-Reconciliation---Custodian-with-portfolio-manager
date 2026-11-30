import sys
from decimal import Decimal as D
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import reconcile as r  # noqa: E402

HEAD = ["ISIN", "Asset Class", "Qty", "MV", "CCY"]


def side(*rows):
    return r.normalise([HEAD, *rows], "test")


def one(c, g, amount="1000", pct="0.5"):
    return r.reconcile(c, g, D(amount), None if pct is None else D(pct))[0]["reasons"]


def row(qty="10", mv="100000", ccy="USD", isin="ZZ1"):
    return [isin, "Equity", qty, mv, ccy]


def test_tie_at_limit_and_break_above():
    assert one(side(row(mv="100500")), side(row())) == []
    assert one(side(row(mv="100500.01")), side(row())) == ["Amount Break"]


def test_lower_of_amount_and_percent_applies():
    assert one(side(row(mv="1001100")), side(row(mv="1000000"))) == ["Amount Break"]
    assert one(side(row(mv="100600")), side(row()), pct=None) == []


def test_zero_gl_uses_amount_threshold():
    assert one(side(row(mv="999")), side(row(mv="0"))) == []


def test_quantity_break():
    assert one(side(row(qty="11")), side(row())) == ["Quantity Break"]


def test_currency_mismatch_not_netted():
    assert one(side(row(mv="1")), side(row(ccy="EUR"))) == ["Currency Mismatch"]


def test_unmatched_both_ways():
    out = r.reconcile(side(row(isin="A")), side(row(isin="B")), D("1"))
    assert [x["reasons"] for x in out] == [["Unmatched-Custodian"], ["Unmatched-GL"]]


def test_lots_aggregated_and_ids_normalised():
    lines = side(row(isin=" zz1 ", mv="1,000.50"), row(mv="(0.50)"))
    assert lines[("ZZ1", "Equity")]["amount"] == D("1000")
    assert lines[("ZZ1", "Equity")]["qty"] == D("20")


@pytest.mark.parametrize("bad", [row(mv=""), row(mv="abc"), row(mv="NaN"), row(isin="")])
def test_bad_input_rejected(bad):
    with pytest.raises(r.InputError):
        side(bad)


def test_threshold_is_mandatory(tmp_path):
    with pytest.raises(SystemExit):
        r.main(["--custodian", "a.csv", "--gl", "b.csv", "--output", str(tmp_path / "o.xlsx")])
