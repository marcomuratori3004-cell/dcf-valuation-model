"""Export a fully formula-driven DCF workbook.

Every number on the DCF sheet is a live Excel formula that links back to the Inputs sheet,
so the workbook can be audited and flexed exactly like a banker-built model:
  * blue font  = hard-coded input
  * black font = formula
  * green font = link to another sheet
Sensitivity tables are calculated by the Python engine and pasted as values.
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .model import DCFInputs, sensitivity_wacc_growth, sensitivity_wacc_multiple

BLUE = Font(name="Calibri", size=10, color="0000FF")
BLACK = Font(name="Calibri", size=10, color="000000")
GREEN = Font(name="Calibri", size=10, color="008000")
BOLD = Font(name="Calibri", size=10, bold=True)
TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
SECTION_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN_TOP = Border(top=Side(style="thin"))
DOUBLE_BOTTOM = Border(bottom=Side(style="double"))

NUM = '#,##0.0_);(#,##0.0);"–"_)'
PCT = '0.0%_);(0.0%);"–"_)'
MULT = '0.0"x"'
PRICE = '#,##0.00_);(#,##0.00)'
FACTOR = '0.0000'


def _title(ws, text: str, width: int) -> None:
    ws["A1"] = text
    ws["A1"].font = TITLE
    for c in range(1, width + 1):
        ws.cell(row=1, column=c).fill = HEADER_FILL


def _section(ws, row: int, text: str, width: int) -> None:
    ws.cell(row=row, column=1, value=text).font = BOLD
    for c in range(1, width + 1):
        ws.cell(row=row, column=c).fill = SECTION_FILL


def build_workbook(inp: DCFInputs, path: str | Path) -> Path:
    op, w, b = inp.operating, inp.wacc, inp.bridge
    n = op.years
    wb = Workbook()

    # ------------------------------------------------------------------ Inputs
    ws = wb.active
    ws.title = "Inputs"
    width = 3 + n
    _title(ws, f"{inp.company} – DCF Inputs ({inp.currency} m, except per share)", width)
    ws.column_dimensions["A"].width = 42
    for c in range(2, width + 1):
        ws.column_dimensions[get_column_letter(c)].width = 12

    ref: dict[str, str] = {}

    def scalar(row: int, key: str, label: str, value, fmt: str) -> None:
        ws.cell(row=row, column=1, value=label)
        cell = ws.cell(row=row, column=2, value=value)
        cell.font, cell.number_format, cell.fill = BLUE, fmt, INPUT_FILL
        ref[key] = f"Inputs!$B${row}"

    r = 3
    _section(ws, r, "Cost of capital", width); r += 1
    scalar(r, "rf", "Risk-free rate", w.risk_free_rate, PCT); r += 1
    scalar(r, "beta", "Levered beta", w.levered_beta, "0.00"); r += 1
    scalar(r, "erp", "Equity risk premium", w.equity_risk_premium, PCT); r += 1
    scalar(r, "size", "Size premium", w.size_premium, PCT); r += 1
    scalar(r, "kd", "Pre-tax cost of debt", w.pre_tax_cost_of_debt, PCT); r += 1
    scalar(r, "wd", "Target debt / total capital", w.target_debt_to_capital, PCT); r += 1
    scalar(r, "tax", "Tax rate", op.tax_rate, PCT); r += 2

    _section(ws, r, "Terminal value", width); r += 1
    scalar(r, "g", "Perpetual growth rate", inp.terminal_growth, PCT); r += 1
    scalar(r, "mult", "Exit EV / EBITDA multiple", inp.exit_multiple, MULT); r += 1
    scalar(r, "mid", "Mid-year convention (1 = on)", 1 if inp.mid_year_convention else 0, "0"); r += 2

    _section(ws, r, "Equity bridge", width); r += 1
    scalar(r, "debt", "Total debt", b.total_debt, NUM); r += 1
    scalar(r, "cash", "Cash & equivalents", b.cash, NUM); r += 1
    scalar(r, "mi", "Minority interest", b.minority_interest, NUM); r += 1
    scalar(r, "pref", "Preferred stock", b.preferred_stock, NUM); r += 1
    scalar(r, "noa", "Non-operating assets", b.non_operating_assets, NUM); r += 1
    scalar(r, "shares", "Basic shares outstanding (m)", b.basic_shares, NUM); r += 2

    _section(ws, r, "Options / RSUs (sorted by strike)", width); r += 1
    ws.cell(row=r, column=1, value="Tranche").font = BOLD
    ws.cell(row=r, column=2, value="Number (m)").font = BOLD
    ws.cell(row=r, column=3, value="Strike").font = BOLD
    r += 1
    option_rows = []
    for i, opt in enumerate(sorted(b.options, key=lambda o: o.strike), 1):
        ws.cell(row=r, column=1, value=f"Tranche {i}")
        for col, val, fmt in ((2, opt.number, NUM), (3, opt.strike, PRICE)):
            c = ws.cell(row=r, column=col, value=val)
            c.font, c.number_format, c.fill = BLUE, fmt, INPUT_FILL
        option_rows.append(r)
        r += 1
    r += 1

    _section(ws, r, "Operating assumptions", width); r += 1
    scalar(r, "base_rev", f"Base-year revenue (FY{inp.first_projection_year - 1})", op.base_revenue, NUM); r += 1
    scalar(r, "base_nwc", "Base-year net working capital", op.base_nwc, NUM); r += 1
    ws.cell(row=r, column=1, value="Fiscal year").font = BOLD
    for i in range(n):
        c = ws.cell(row=r, column=4 + i, value=f"FY{inp.first_projection_year + i}E")
        c.font, c.alignment = BOLD, Alignment(horizontal="right")
    r += 1
    series_rows = {}
    for key, label, values in (
        ("growth", "Revenue growth", op.revenue_growth),
        ("margin", "EBITDA margin", op.ebitda_margin),
        ("da", "D&A % of revenue", op.da_pct_revenue),
        ("capex", "CapEx % of revenue", op.capex_pct_revenue),
        ("nwc", "NWC % of revenue", op.nwc_pct_revenue),
    ):
        ws.cell(row=r, column=1, value=label)
        for i, v in enumerate(values):
            c = ws.cell(row=r, column=4 + i, value=v)
            c.font, c.number_format, c.fill = BLUE, PCT, INPUT_FILL
        series_rows[key] = r
        r += 1

    # ------------------------------------------------------------------ DCF
    d = wb.create_sheet("DCF")
    dwidth = 2 + n
    _title(d, f"{inp.company} – Unlevered DCF ({inp.currency} m, except per share)", dwidth)
    d.column_dimensions["A"].width = 42
    d.column_dimensions["B"].width = 13
    for i in range(n):
        d.column_dimensions[get_column_letter(3 + i)].width = 13

    def ycol(i: int) -> str:            # DCF sheet column for projection year i
        return get_column_letter(3 + i)

    def icol(i: int) -> str:            # Inputs sheet column for projection year i
        return get_column_letter(4 + i)

    r = 3
    d.cell(row=r, column=1, value="Fiscal year").font = BOLD
    d.cell(row=r, column=2, value=f"FY{inp.first_projection_year - 1}A").font = BOLD
    for i in range(n):
        d.cell(row=r, column=3 + i, value=f"FY{inp.first_projection_year + i}E").font = BOLD
    for c in range(2, dwidth + 1):
        d.cell(row=r, column=c).alignment = Alignment(horizontal="right")
        d.cell(row=r, column=c).border = DOUBLE_BOTTOM
    r += 1

    rows: dict[str, int] = {}

    def line(key: str, label: str, base, formula_fn, fmt=NUM, font=BLACK, bold=False, top=False):
        nonlocal r
        rows[key] = r
        d.cell(row=r, column=1, value=label).font = BOLD if bold else BLACK
        if base is not None:
            c = d.cell(row=r, column=2, value=base)
            c.font, c.number_format = GREEN, fmt
        for i in range(n):
            c = d.cell(row=r, column=3 + i, value=formula_fn(i))
            c.font = Font(name="Calibri", size=10, bold=bold, color=font.color)
            c.number_format = fmt
            if top:
                c.border = THIN_TOP
        rows[key] = r
        r += 1

    prev = lambda i, key: f"{ycol(i - 1)}{rows[key]}" if i > 0 else f"B{rows[key]}"
    cur = lambda i, key: f"{ycol(i)}{rows[key]}"
    inp_s = lambda i, key: f"Inputs!{icol(i)}${series_rows[key]}"

    line("rev", "Revenue", f"={ref['base_rev']}", lambda i: f"={prev(i, 'rev')}*(1+{inp_s(i, 'growth')})", bold=True)
    line("growth", "  % growth", None, lambda i: f"={cur(i, 'rev')}/{prev(i, 'rev')}-1", PCT)
    line("ebitda", "EBITDA", None, lambda i: f"={cur(i, 'rev')}*{inp_s(i, 'margin')}", bold=True)
    line("margin", "  % margin", None, lambda i: f"={cur(i, 'ebitda')}/{cur(i, 'rev')}", PCT)
    line("da", "Less: D&A", None, lambda i: f"=-{cur(i, 'rev')}*{inp_s(i, 'da')}")
    line("ebit", "EBIT", None, lambda i: f"={cur(i, 'ebitda')}+{cur(i, 'da')}", top=True)
    line("tax", "Less: taxes on EBIT", None, lambda i: f"=-{cur(i, 'ebit')}*{ref['tax']}")
    line("nopat", "NOPAT", None, lambda i: f"={cur(i, 'ebit')}+{cur(i, 'tax')}", top=True)
    line("addda", "Plus: D&A", None, lambda i: f"=-{cur(i, 'da')}")
    line("capex", "Less: CapEx", None, lambda i: f"=-{cur(i, 'rev')}*{inp_s(i, 'capex')}")
    line("nwc", "Net working capital", f"={ref['base_nwc']}", lambda i: f"={cur(i, 'rev')}*{inp_s(i, 'nwc')}")
    line("dnwc", "Less: increase in NWC", None, lambda i: f"=-({cur(i, 'nwc')}-{prev(i, 'nwc')})")
    line("ufcf", "Unlevered free cash flow", None,
         lambda i: f"={cur(i, 'nopat')}+{cur(i, 'addda')}+{cur(i, 'capex')}+{cur(i, 'dnwc')}", bold=True, top=True)
    r += 1
    line("period", "Discount period", None, lambda i: f"={i + 1}-0.5*{ref['mid']}", "0.0")
    # WACC cell is placed below; forward reference resolved after we know its row.
    wacc_row_placeholder = "{WACC}"
    line("df", "Discount factor", None, lambda i: f"=1/(1+{wacc_row_placeholder})^{cur(i, 'period')}", FACTOR)
    line("pv", "PV of unlevered FCF", None, lambda i: f"={cur(i, 'ufcf')}*{cur(i, 'df')}", bold=True)
    r += 1

    # WACC build
    _section(d, r, "WACC", dwidth); r += 1
    v: dict[str, str] = {}

    def val(key: str, label: str, formula: str, fmt=NUM, bold=False, border=None):
        nonlocal r
        d.cell(row=r, column=1, value=label).font = BOLD if bold else BLACK
        c = d.cell(row=r, column=2, value=formula)
        c.number_format = fmt
        c.font = Font(name="Calibri", size=10, bold=bold, color="008000" if formula.startswith("=Inputs!") else "000000")
        if border:
            c.border = border
        v[key] = f"$B${r}"
        r += 1

    val("ke", "Cost of equity (CAPM + size premium)", f"={ref['rf']}+{ref['beta']}*{ref['erp']}+{ref['size']}", PCT)
    val("kd_at", "After-tax cost of debt", f"={ref['kd']}*(1-{ref['tax']})", PCT)
    val("we", "Equity / total capital", f"=1-{ref['wd']}", PCT)
    val("wacc", "WACC", f"={v['we']}*{v['ke']}+{ref['wd']}*{v['kd_at']}", PCT, bold=True, border=DOUBLE_BOTTOM)
    r += 1

    first, last = ycol(0), ycol(n - 1)
    sum_pv = f"SUM({first}{rows['pv']}:{last}{rows['pv']})"

    # Valuation – side by side: Gordon in column B, exit multiple in column C
    _section(d, r, "Enterprise value → equity value", dwidth)
    d.cell(row=r, column=2, value="Perpetuity").font = BOLD
    d.cell(row=r, column=3, value="Exit multiple").font = BOLD
    r += 1
    out: dict[str, int] = {}

    def pair(key: str, label: str, f_gordon: str, f_exit: str, fmt=NUM, bold=False, border=None):
        nonlocal r
        d.cell(row=r, column=1, value=label).font = BOLD if bold else BLACK
        for col, f in ((2, f_gordon), (3, f_exit)):
            c = d.cell(row=r, column=col, value=f)
            c.number_format = fmt
            c.font = Font(name="Calibri", size=10, bold=bold)
            if border:
                c.border = border
        out[key] = r
        r += 1

    fcf_n, ebitda_n = f"${last}${rows['ufcf']}", f"${last}${rows['ebitda']}"
    wacc = v["wacc"]
    pair("pvfcf", "Sum of PV of free cash flows", f"={sum_pv}", f"={sum_pv}")
    pair("tv", "Terminal value (undiscounted)",
         f"={fcf_n}*(1+{ref['g']})/({wacc}-{ref['g']})", f"={ebitda_n}*{ref['mult']}")
    pair("tvper", "TV discount period", f"={n}-0.5*{ref['mid']}", f"={n}", "0.0")
    pair("pvtv", "PV of terminal value",
         f"=B{out['tv']}/(1+{wacc})^B{out['tvper']}", f"=C{out['tv']}/(1+{wacc})^C{out['tvper']}")
    rr = out["pvtv"]
    pair("ev", "Enterprise value", f"=B{out['pvfcf']}+B{rr}", f"=C{out['pvfcf']}+C{rr}", bold=True, border=THIN_TOP)
    pair("tvpct", "  PV of TV as % of EV", f"=B{rr}/B{out['ev']}", f"=C{rr}/C{out['ev']}", PCT)
    pair("impl", "  Implied exit multiple / implied perpetual growth",
         f"=B{out['tv']}/{ebitda_n}", f"=(C{out['tv']}*{wacc}-{fcf_n})/(C{out['tv']}+{fcf_n})", "0.0%;-0.0%")
    d.cell(row=out["impl"], column=2).number_format = MULT
    pair("nd", "Less: net debt", f"=-({ref['debt']}-{ref['cash']})", f"=-({ref['debt']}-{ref['cash']})")
    pair("mi", "Less: minority interest & preferred", f"=-({ref['mi']}+{ref['pref']})", f"=-({ref['mi']}+{ref['pref']})")
    pair("noa", "Plus: non-operating assets", f"={ref['noa']}", f"={ref['noa']}")
    pair("eq", "Equity value", f"=B{out['ev']}+B{out['nd']}+B{out['mi']}+B{out['noa']}",
         f"=C{out['ev']}+C{out['nd']}+C{out['mi']}+C{out['noa']}", bold=True, border=THIN_TOP)
    r += 1

    # Treasury stock method, closed form (tranches sorted by strike, see model.solve_share_price)
    _section(d, r, "Diluted share count (treasury stock method)", dwidth); r += 1
    prev_itm = {"B": None, "C": None}
    for k, orow in enumerate(option_rows, 1):
        n_ref, k_ref = f"Inputs!$B${orow}", f"Inputs!$C${orow}"
        d.cell(row=r, column=1, value=f"Tranche {k} in the money? (1 = yes)")
        for col in ("B", "C"):
            eq = f"{col}{out['eq']}"
            if prev_itm[col] is None:
                pro, sh, guard = "0", "0", "TRUE"
            else:
                rows_prev = prev_itm[col]
                pro = "+".join(f"{col}{x}*Inputs!$B${o}*Inputs!$C${o}" for x, o in rows_prev)
                sh = "+".join(f"{col}{x}*Inputs!$B${o}" for x, o in rows_prev)
                guard = f"{col}{rows_prev[-1][0]}=1"
            cand = f"({eq}+{pro}+{n_ref}*{k_ref})/({ref['shares']}+{sh}+{n_ref})"
            c = d.cell(row=r, column=2 if col == "B" else 3, value=f"=IF(AND({guard},{k_ref}<{cand}),1,0)")
            c.number_format = "0"
            prev_itm[col] = (prev_itm[col] or []) + [(r, orow)]
        r += 1

    def tsm(col: str, kind: str) -> str:
        itm = prev_itm[col] or []
        if kind == "proceeds":
            terms = [f"{col}{x}*Inputs!$B${o}*Inputs!$C${o}" for x, o in itm]
        else:
            terms = [f"{col}{x}*Inputs!$B${o}" for x, o in itm]
        return "+".join(terms) if terms else "0"

    pair("price", "Implied share price",
         f"=(B{out['eq']}+{tsm('B', 'proceeds')})/({ref['shares']}+{tsm('B', 'shares')})",
         f"=(C{out['eq']}+{tsm('C', 'proceeds')})/({ref['shares']}+{tsm('C', 'shares')})",
         PRICE, bold=True, border=DOUBLE_BOTTOM)
    pair("dil", "Diluted shares (m)", f"=B{out['eq']}/B{out['price']}", f"=C{out['eq']}/C{out['price']}")

    # resolve the WACC forward reference in the discount-factor row
    for i in range(n):
        c = d.cell(row=rows["df"], column=3 + i)
        c.value = c.value.replace(wacc_row_placeholder, wacc)

    d.freeze_panes = "B4"

    # ------------------------------------------------------------------ Sensitivity
    s = wb.create_sheet("Sensitivity")
    _title(s, "Implied share price sensitivity (values from Python engine)", 8)
    s.column_dimensions["A"].width = 16
    base_wacc = inp.wacc.wacc(op.tax_rate)
    waccs = [round(base_wacc + x, 4) for x in (-0.01, -0.005, 0, 0.005, 0.01)]
    growths = [inp.terminal_growth + x for x in (-0.01, -0.005, 0, 0.005, 0.01)]
    multiples = [inp.exit_multiple + x for x in (-2, -1, 0, 1, 2)]

    def table(top: int, title: str, df, col_fmt):
        s.cell(row=top, column=1, value=title).font = BOLD
        s.cell(row=top + 1, column=1, value="WACC ↓ / →").font = BOLD
        for j, cval in enumerate(df.columns):
            c = s.cell(row=top + 1, column=2 + j, value=float(cval))
            c.number_format, c.font, c.fill = col_fmt, BOLD, SECTION_FILL
        for i, (idx, row) in enumerate(df.iterrows()):
            c = s.cell(row=top + 2 + i, column=1, value=float(idx))
            c.number_format, c.font, c.fill = PCT, BOLD, SECTION_FILL
            for j, x in enumerate(row):
                cell = s.cell(row=top + 2 + i, column=2 + j, value=float(x))
                cell.number_format = PRICE
                if i == 2 and j == 2:
                    cell.fill = INPUT_FILL
                    cell.font = BOLD
        return top + 2 + len(df) + 1

    nxt = table(3, "Perpetuity growth method", sensitivity_wacc_growth(inp, waccs, growths), PCT)
    table(nxt + 1, "Exit multiple method", sensitivity_wacc_multiple(inp, waccs, multiples), MULT)

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path
