"""CLI: python -m dcf examples/northwind_industrials.json --out output/"""
from __future__ import annotations

import argparse
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from .excel import build_workbook
from .model import DCFInputs, run_dcf, sensitivity_wacc_growth


def _bridge_chart(inp: DCFInputs, res, path: Path) -> None:
    b = inp.bridge
    steps = [("PV of FCF", res.pv_fcf), ("PV of TV", res.pv_tv_gordon), ("Net debt", -b.net_debt),
             ("Minorities & pref.", -(b.minority_interest + b.preferred_stock)),
             ("Non-op. assets", b.non_operating_assets)]
    fig, ax = plt.subplots(figsize=(9, 4.5))
    running = 0.0
    for i, (label, val) in enumerate(steps):
        color = "#1F3864" if val >= 0 else "#C00000"
        ax.bar(i, abs(val), bottom=running if val >= 0 else running + val, color=color)
        ax.text(i, max(running, running + val) + res.ev_gordon * 0.01, f"{val:,.0f}", ha="center", fontsize=9)
        running += val
    ax.bar(len(steps), running, color="#548235")
    ax.text(len(steps), running + res.ev_gordon * 0.01, f"{running:,.0f}", ha="center", fontsize=9, weight="bold")
    ax.set_xticks(range(len(steps) + 1), [s[0] for s in steps] + ["Equity value"], fontsize=9)
    ax.set_title(f"{inp.company} – EV to equity bridge, perpetuity method ({inp.currency} m)")
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    fig.savefig(path, dpi=150)
    plt.close(fig)


def main() -> None:
    p = argparse.ArgumentParser(description="Run an unlevered DCF valuation")
    p.add_argument("inputs", help="JSON assumptions file")
    p.add_argument("--out", default="output", help="output directory")
    args = p.parse_args()

    inp = DCFInputs.from_json(args.inputs)
    res = run_dcf(inp)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    fmt = lambda x: f"{x:,.1f}"
    print(f"\n{inp.company} – DCF summary ({inp.currency} m)\n")
    print(res.projections[["Revenue", "EBITDA", "EBIT", "NOPAT", "CapEx", "Change in NWC", "Unlevered FCF",
                           "PV of UFCF"]].T.to_string(float_format=fmt))
    print(f"\nWACC: {res.wacc:.2%}   Cost of equity: {res.cost_of_equity:.2%}")
    print(f"{'':32}{'Perpetuity':>14}{'Exit multiple':>16}")
    for label, a, b_ in (("Enterprise value", res.ev_gordon, res.ev_exit),
                         ("Equity value", res.equity_gordon, res.equity_exit),
                         ("Implied share price", res.price_gordon, res.price_exit)):
        print(f"{label:32}{a:>14,.2f}{b_:>16,.2f}")
    print(f"{'PV of TV % of EV':32}{res.tv_pct_ev_gordon:>14.1%}{res.tv_pct_ev_exit:>16.1%}")
    print(f"Implied exit multiple (perpetuity): {res.implied_exit_multiple:.1f}x   "
          f"Implied perpetual growth (exit): {res.implied_perpetual_growth:.2%}")

    w = res.wacc
    sens = sensitivity_wacc_growth(inp, [w - 0.01, w - 0.005, w, w + 0.005, w + 0.01],
                                   [inp.terminal_growth + x for x in (-0.01, -0.005, 0, 0.005, 0.01)])
    sens.index = [f"{x:.2%}" for x in sens.index]
    sens.columns = [f"{x:.2%}" for x in sens.columns]
    print("\nShare price sensitivity – WACC (rows) x terminal growth (columns)")
    print(sens.to_string(float_format=lambda x: f"{x:,.2f}"))

    xlsx = build_workbook(inp, out / "dcf_model.xlsx")
    _bridge_chart(inp, res, out / "ev_equity_bridge.png")
    print(f"\nWrote {xlsx} and {out / 'ev_equity_bridge.png'}")


if __name__ == "__main__":
    main()
