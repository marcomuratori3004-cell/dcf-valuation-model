import math
from pathlib import Path

import pytest

from dcf.model import DCFInputs, EquityBridge, Option, run_dcf, solve_share_price

EXAMPLE = Path(__file__).parents[1] / "examples" / "northwind_industrials.json"


@pytest.fixture
def inp():
    return DCFInputs.from_json(EXAMPLE)


def test_wacc_build(inp):
    w = inp.wacc
    ke = 0.042 + 1.10 * 0.055 + 0.005
    assert math.isclose(w.cost_of_equity(), ke)
    assert math.isclose(w.wacc(0.25), 0.75 * ke + 0.25 * 0.06 * 0.75)


def test_ufcf_identity(inp):
    df = run_dcf(inp).projections
    rebuilt = df["NOPAT"] + df["D&A"] - df["CapEx"] - df["Change in NWC"]
    assert (rebuilt - df["Unlevered FCF"]).abs().max() < 1e-9


def test_gordon_and_exit_cross_check(inp):
    r = run_dcf(inp)
    # feeding the implied growth back in should reproduce the exit-multiple TV
    r2 = run_dcf(inp, g_override=r.implied_perpetual_growth)
    assert math.isclose(r2.tv_gordon, r.tv_exit, rel_tol=1e-9)
    # and the implied multiple should reproduce the Gordon TV
    r3 = run_dcf(inp, multiple_override=r.implied_exit_multiple)
    assert math.isclose(r3.tv_exit, r.tv_gordon, rel_tol=1e-9)


def test_end_of_year_convention_lowers_value(inp):
    mid = run_dcf(inp).ev_gordon
    inp.mid_year_convention = False
    assert run_dcf(inp).ev_gordon < mid


def test_value_falls_as_wacc_rises(inp):
    prices = [run_dcf(inp, wacc_override=w).price_gordon for w in (0.08, 0.09, 0.10, 0.11)]
    assert prices == sorted(prices, reverse=True)


def test_wacc_below_growth_rejected(inp):
    with pytest.raises(ValueError):
        run_dcf(inp, wacc_override=0.02, g_override=0.03)


def test_treasury_stock_method_is_self_consistent():
    b = EquityBridge(total_debt=0, cash=0, basic_shares=100,
                     options=[Option(10, 5.0), Option(10, 9.8), Option(10, 50.0)])
    price = solve_share_price(1000.0, b)
    assert math.isclose(price * b.diluted_shares(price), 1000.0, rel_tol=1e-12)
    # 9.8 strike sits below the basic price (10.0) but above the diluted price -> must be excluded
    assert 9.8 > price > 5.0
    assert math.isclose(price, 1050 / 110)


def test_no_options_means_basic_shares():
    b = EquityBridge(total_debt=0, cash=0, basic_shares=50)
    assert solve_share_price(500.0, b) == 10.0


@pytest.mark.skipif(not __import__("shutil").which("soffice"), reason="LibreOffice not installed")
def test_excel_formulas_match_python(inp, tmp_path):
    """Recalculate the formula-driven workbook in LibreOffice and compare with the engine."""
    import subprocess
    from openpyxl import load_workbook
    from dcf.excel import build_workbook

    src = build_workbook(inp, tmp_path / "dcf.xlsx")
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(tmp_path / "calc"), str(src)],
                   check=True, capture_output=True, timeout=120)
    ws = load_workbook(tmp_path / "calc" / "dcf.xlsx", data_only=True)["DCF"]
    labels = {ws.cell(row=r, column=1).value: r for r in range(1, ws.max_row + 1)}
    r = run_dcf(inp)
    row = labels["Implied share price"]
    assert math.isclose(ws.cell(row=row, column=2).value, r.price_gordon, rel_tol=1e-9)
    assert math.isclose(ws.cell(row=row, column=3).value, r.price_exit, rel_tol=1e-9)
    assert math.isclose(ws.cell(row=labels["Enterprise value"], column=2).value, r.ev_gordon, rel_tol=1e-9)
