"""Unlevered free cash flow DCF valuation engine.

Conventions follow standard sell-side / advisory practice:
  * UFCF = EBIT x (1 - t) + D&A - CapEx - increase in NWC
  * WACC from CAPM cost of equity (with optional size premium) and after-tax cost of debt
  * Terminal value by both the Gordon Growth (perpetuity) method and the exit-multiple method
  * Optional mid-year discounting convention
  * Enterprise value -> equity value bridge via net debt, minorities, preferred and non-operating assets
  * Implied share price on a diluted basis (treasury stock method for options)
"""
from __future__ import annotations

import json
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import List

import numpy as np
import pandas as pd


@dataclass
class OperatingAssumptions:
    base_revenue: float                 # last fiscal year (LTM) revenue
    revenue_growth: List[float]         # one entry per projection year
    ebitda_margin: List[float]
    da_pct_revenue: List[float]
    capex_pct_revenue: List[float]
    nwc_pct_revenue: List[float]        # NWC balance as % of revenue
    base_nwc: float                     # NWC balance in the base year
    tax_rate: float

    def __post_init__(self) -> None:
        n = len(self.revenue_growth)
        for name in ("ebitda_margin", "da_pct_revenue", "capex_pct_revenue", "nwc_pct_revenue"):
            if len(getattr(self, name)) != n:
                raise ValueError(f"{name} must have {n} entries (same as revenue_growth)")

    @property
    def years(self) -> int:
        return len(self.revenue_growth)


@dataclass
class WACCAssumptions:
    risk_free_rate: float
    levered_beta: float
    equity_risk_premium: float
    size_premium: float
    pre_tax_cost_of_debt: float
    target_debt_to_capital: float       # D / (D + E)

    def cost_of_equity(self) -> float:
        return self.risk_free_rate + self.levered_beta * self.equity_risk_premium + self.size_premium

    def after_tax_cost_of_debt(self, tax_rate: float) -> float:
        return self.pre_tax_cost_of_debt * (1 - tax_rate)

    def wacc(self, tax_rate: float) -> float:
        wd = self.target_debt_to_capital
        return (1 - wd) * self.cost_of_equity() + wd * self.after_tax_cost_of_debt(tax_rate)


@dataclass
class Option:
    number: float
    strike: float


@dataclass
class EquityBridge:
    total_debt: float
    cash: float
    minority_interest: float = 0.0
    preferred_stock: float = 0.0
    non_operating_assets: float = 0.0
    basic_shares: float = 1.0
    options: List[Option] = field(default_factory=list)

    @property
    def net_debt(self) -> float:
        return self.total_debt - self.cash

    def diluted_shares(self, share_price: float) -> float:
        """Treasury stock method: only in-the-money options dilute."""
        dilution = 0.0
        for opt in self.options:
            if share_price > opt.strike:
                dilution += opt.number - opt.number * opt.strike / share_price
        return self.basic_shares + dilution


@dataclass
class DCFInputs:
    company: str
    currency: str
    first_projection_year: int
    operating: OperatingAssumptions
    wacc: WACCAssumptions
    bridge: EquityBridge
    terminal_growth: float
    exit_multiple: float                # EV / EBITDA applied to final-year EBITDA
    mid_year_convention: bool = True

    @classmethod
    def from_json(cls, path: str | Path) -> "DCFInputs":
        raw = json.loads(Path(path).read_text())
        bridge = raw["bridge"]
        bridge["options"] = [Option(**o) for o in bridge.get("options", [])]
        return cls(
            company=raw["company"],
            currency=raw.get("currency", "USD"),
            first_projection_year=raw["first_projection_year"],
            operating=OperatingAssumptions(**raw["operating"]),
            wacc=WACCAssumptions(**raw["wacc"]),
            bridge=EquityBridge(**bridge),
            terminal_growth=raw["terminal_growth"],
            exit_multiple=raw["exit_multiple"],
            mid_year_convention=raw.get("mid_year_convention", True),
        )

    def to_dict(self) -> dict:
        return asdict(self)


@dataclass
class DCFResult:
    projections: pd.DataFrame
    wacc: float
    cost_of_equity: float
    pv_fcf: float
    tv_gordon: float
    tv_exit: float
    pv_tv_gordon: float
    pv_tv_exit: float
    ev_gordon: float
    ev_exit: float
    equity_gordon: float
    equity_exit: float
    price_gordon: float
    price_exit: float
    implied_exit_multiple: float        # multiple implied by the Gordon TV
    implied_perpetual_growth: float     # growth implied by the exit-multiple TV
    tv_pct_ev_gordon: float
    tv_pct_ev_exit: float

    def summary(self) -> pd.Series:
        keys = [
            "wacc", "cost_of_equity", "pv_fcf", "tv_gordon", "tv_exit", "ev_gordon", "ev_exit",
            "equity_gordon", "equity_exit", "price_gordon", "price_exit",
            "implied_exit_multiple", "implied_perpetual_growth", "tv_pct_ev_gordon", "tv_pct_ev_exit",
        ]
        return pd.Series({k: getattr(self, k) for k in keys})


def project_cash_flows(inp: DCFInputs) -> pd.DataFrame:
    op = inp.operating
    years = [inp.first_projection_year + i for i in range(op.years)]
    revenue, prev_rev = [], op.base_revenue
    for g in op.revenue_growth:
        prev_rev = prev_rev * (1 + g)
        revenue.append(prev_rev)
    revenue = np.array(revenue)
    ebitda = revenue * np.array(op.ebitda_margin)
    da = revenue * np.array(op.da_pct_revenue)
    ebit = ebitda - da
    taxes = ebit * op.tax_rate
    nopat = ebit - taxes
    capex = revenue * np.array(op.capex_pct_revenue)
    nwc = revenue * np.array(op.nwc_pct_revenue)
    delta_nwc = np.diff(np.concatenate([[op.base_nwc], nwc]))
    ufcf = nopat + da - capex - delta_nwc

    df = pd.DataFrame(
        {
            "Revenue": revenue,
            "Revenue growth": op.revenue_growth,
            "EBITDA": ebitda,
            "EBITDA margin": op.ebitda_margin,
            "D&A": da,
            "EBIT": ebit,
            "Taxes": taxes,
            "NOPAT": nopat,
            "CapEx": capex,
            "NWC": nwc,
            "Change in NWC": delta_nwc,
            "Unlevered FCF": ufcf,
        },
        index=pd.Index(years, name="Fiscal year"),
    )
    return df


def discount_periods(n: int, mid_year: bool) -> np.ndarray:
    t = np.arange(1, n + 1, dtype=float)
    return t - 0.5 if mid_year else t


def solve_share_price(equity_value: float, bridge: EquityBridge) -> float:
    """Solve the TSM circularity (diluted shares depend on price) in closed form.

    If the set of in-the-money tranches is I, then P = (E + sum_I n*K) / (S + sum_I n).
    Tranches are tried in ascending strike order until the assumed ITM set is self-consistent.
    """
    opts = sorted(bridge.options, key=lambda o: o.strike)
    s, proceeds, new_shares = bridge.basic_shares, 0.0, 0.0
    price = equity_value / s
    for opt in opts:
        candidate = (equity_value + proceeds + opt.number * opt.strike) / (s + new_shares + opt.number)
        if opt.strike < candidate:
            proceeds += opt.number * opt.strike
            new_shares += opt.number
            price = candidate
        else:
            break
    return price


def run_dcf(inp: DCFInputs, wacc_override: float | None = None,
            g_override: float | None = None, multiple_override: float | None = None) -> DCFResult:
    df = project_cash_flows(inp)
    tax = inp.operating.tax_rate
    wacc = wacc_override if wacc_override is not None else inp.wacc.wacc(tax)
    g = g_override if g_override is not None else inp.terminal_growth
    multiple = multiple_override if multiple_override is not None else inp.exit_multiple
    if wacc <= g:
        raise ValueError(f"WACC ({wacc:.2%}) must exceed terminal growth ({g:.2%})")

    n = len(df)
    periods = discount_periods(n, inp.mid_year_convention)
    discount_factors = 1 / (1 + wacc) ** periods
    df["Discount period"] = periods
    df["Discount factor"] = discount_factors
    df["PV of UFCF"] = df["Unlevered FCF"] * discount_factors
    pv_fcf = float(df["PV of UFCF"].sum())

    final_fcf = float(df["Unlevered FCF"].iloc[-1])
    final_ebitda = float(df["EBITDA"].iloc[-1])
    tv_gordon = final_fcf * (1 + g) / (wacc - g)
    tv_exit = final_ebitda * multiple

    # Terminal value sits at the end of year N. Under the mid-year convention the Gordon TV
    # (a perpetuity of mid-year flows) is discounted N-0.5 years, while the exit-multiple TV
    # (a transaction value at year end) is discounted N years. This matches common bank practice.
    tv_period_gordon = n - 0.5 if inp.mid_year_convention else n
    pv_tv_gordon = tv_gordon / (1 + wacc) ** tv_period_gordon
    pv_tv_exit = tv_exit / (1 + wacc) ** n

    ev_gordon = pv_fcf + pv_tv_gordon
    ev_exit = pv_fcf + pv_tv_exit

    b = inp.bridge
    adjustments = -b.net_debt - b.minority_interest - b.preferred_stock + b.non_operating_assets
    equity_gordon = ev_gordon + adjustments
    equity_exit = ev_exit + adjustments

    implied_multiple = tv_gordon / final_ebitda
    implied_g = (tv_exit * wacc - final_fcf) / (tv_exit + final_fcf)

    return DCFResult(
        projections=df,
        wacc=wacc,
        cost_of_equity=inp.wacc.cost_of_equity(),
        pv_fcf=pv_fcf,
        tv_gordon=tv_gordon,
        tv_exit=tv_exit,
        pv_tv_gordon=pv_tv_gordon,
        pv_tv_exit=pv_tv_exit,
        ev_gordon=ev_gordon,
        ev_exit=ev_exit,
        equity_gordon=equity_gordon,
        equity_exit=equity_exit,
        price_gordon=solve_share_price(equity_gordon, b),
        price_exit=solve_share_price(equity_exit, b),
        implied_exit_multiple=implied_multiple,
        implied_perpetual_growth=implied_g,
        tv_pct_ev_gordon=pv_tv_gordon / ev_gordon,
        tv_pct_ev_exit=pv_tv_exit / ev_exit,
    )


def sensitivity_wacc_growth(inp: DCFInputs, waccs: List[float], growths: List[float]) -> pd.DataFrame:
    """Implied share price (Gordon method) across WACC (rows) x terminal growth (columns)."""
    data = [[run_dcf(inp, wacc_override=w, g_override=g).price_gordon for g in growths] for w in waccs]
    return pd.DataFrame(data, index=pd.Index(waccs, name="WACC"), columns=pd.Index(growths, name="g"))


def sensitivity_wacc_multiple(inp: DCFInputs, waccs: List[float], multiples: List[float]) -> pd.DataFrame:
    """Implied share price (exit-multiple method) across WACC (rows) x EV/EBITDA (columns)."""
    data = [[run_dcf(inp, wacc_override=w, multiple_override=m).price_exit for m in multiples] for w in waccs]
    return pd.DataFrame(data, index=pd.Index(waccs, name="WACC"), columns=pd.Index(multiples, name="Exit multiple"))
