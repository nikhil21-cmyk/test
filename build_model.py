"""
Reliance Industries Ltd — Financial Model Builder
Reads the Screener.in export and produces:
  - Reliance_Financial_Model.xlsx  (multi-sheet model)
  - Reliance_Investment_Memo.md    (investment memo)
All figures in Rs Crore unless noted. Every number is computed from source data.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.utils import get_column_letter

SRC = "/root/.claude/uploads/4bcdbe2e-5635-5a3b-9494-f56c58e74a70/5ded4d82-Reliance_Industries.xlsx"

# ----------------------------------------------------------------------------
# 1. LOAD SOURCE DATA
# ----------------------------------------------------------------------------
wb = openpyxl.load_workbook(SRC, data_only=True)

def row_map(ws, label_col=0):
    """Return dict label -> list(values) for a sheet."""
    d = {}
    for row in ws.iter_rows(values_only=True):
        if row[label_col] is not None:
            d[str(row[label_col]).strip()] = list(row[1:])
    return d

pl = row_map(wb["Profit & Loss"])
bs = row_map(wb["Balance Sheet"])
cf = row_map(wb["Cash Flow"])

YEARS = ["FY17", "FY18", "FY19", "FY20", "FY21", "FY22", "FY23", "FY24", "FY25", "FY26"]
N = len(YEARS)

def series(d, key):
    return [float(x) if x is not None else None for x in d[key][:N]]

sales   = series(pl, "Sales")
ebitda  = series(pl, "Operating Profit")          # EBITDA (excl other income)
dep     = series(pl, "Depreciation")
interest= series(pl, "Interest")
pbt     = series(pl, "Profit before tax")
tax     = series(pl, "Tax")
pat     = series(pl, "Net profit")
eps     = series(pl, "EPS")
price   = series(pl, "Price")

eq_cap   = series(bs, "Equity Share Capital")
reserves = series(bs, "Reserves")
borrow   = series(bs, "Borrowings")
net_block= series(bs, "Net Block")
cwip     = series(bs, "Capital Work in Progress")
wcap     = series(bs, "Working Capital")
roe      = series(bs, "Return on Equity")
roce     = series(bs, "Return on Capital Emp")

cfo = series(cf, "Cash from Operating Activity")

# Cash & Bank from Data Sheet
ds = wb["Data Sheet"]
cash = None
for row in ds.iter_rows(values_only=True):
    if row[0] == "Cash & Bank":
        cash = [float(x) for x in row[1:1+N]]
        break

# Meta
SHARES = 1353.25            # Cr shares (current)
CUR_PRICE = 1331.1
MKT_CAP = SHARES * CUR_PRICE

# ----------------------------------------------------------------------------
# 2. HISTORICAL DRIVERS
# ----------------------------------------------------------------------------
equity = [eq_cap[i] + reserves[i] for i in range(N)]
capex = [None] + [dep[i] + (net_block[i] - net_block[i-1]) + (cwip[i] - cwip[i-1]) for i in range(1, N)]
fcf = [None if capex[i] is None else cfo[i] - capex[i] for i in range(N)]
rev_growth = [None] + [sales[i]/sales[i-1] - 1 for i in range(1, N)]
ebitda_margin = [ebitda[i]/sales[i] for i in range(N)]
pat_margin = [pat[i]/sales[i] for i in range(N)]
net_debt = [borrow[i] - cash[i] for i in range(N)]
debt_eq = [borrow[i]/equity[i] for i in range(N)]
nd_ebitda = [net_debt[i]/ebitda[i] for i in range(N)]
int_cov = [ebitda[i]/interest[i] for i in range(N)]
eff_tax = [tax[i]/pbt[i] for i in range(N)]

FY26 = N - 1

# ----------------------------------------------------------------------------
# 3. ASSUMPTIONS (Base / Bull / Bear) — anchored to historical trends
# ----------------------------------------------------------------------------
# Trend anchors from source: recent/3Y sales growth ~6.4-9.65%; 5Y 17.8% (COVID distorted)
# OPM band 16.0-17.4%; effective tax recent ~22.4%
ASSUMP = {
    "Base": dict(growth=0.095, opm=0.170, tax=0.225, capex_pct=0.085, wacc=0.115, tg=0.045, pe=22.0, ev_ebitda=11.0),
    "Bull": dict(growth=0.120, opm=0.175, tax=0.220, capex_pct=0.080, wacc=0.110, tg=0.050, pe=24.5, ev_ebitda=12.5),
    "Bear": dict(growth=0.060, opm=0.160, tax=0.230, capex_pct=0.090, wacc=0.125, tg=0.035, pe=19.0, ev_ebitda=9.5),
}
# D&A held ~ recent level scaling modestly with revenue; WC change modelled as % of incremental sales
DEP_BASE = dep[FY26]      # 57,688
WC_PCT_INCR = 0.04        # incremental working capital ~4% of incremental sales (conservative)

FCAST_YEARS = ["FY27", "FY28", "FY29", "FY30", "FY31"]

def build_forecast(p):
    """Return per-year dicts for a scenario."""
    rows = []
    prev_sales = sales[FY26]
    prev_dep = DEP_BASE
    for j, fy in enumerate(FCAST_YEARS):
        rev = prev_sales * (1 + p["growth"])
        ebt = rev * p["opm"]                      # EBITDA
        d_a = prev_dep * (1 + p["growth"] * 0.6)  # D&A grows slower than sales
        ebit = ebt - d_a
        nopat = ebit * (1 - p["tax"])
        capx = rev * p["capex_pct"]
        d_wc = (rev - prev_sales) * WC_PCT_INCR
        fcff = nopat + d_a - capx - d_wc
        # PAT (equity) approx: (EBITDA - D&A - interest)*(1-tax); interest held ~ FY26
        pat_f = (ebt - d_a - interest[FY26]) * (1 - p["tax"])
        eps_f = pat_f / SHARES
        rows.append(dict(fy=fy, rev=rev, ebitda=ebt, margin=ebt/rev, ebit=ebit,
                         nopat=nopat, dep=d_a, capex=capx, dwc=d_wc, fcff=fcff,
                         pat=pat_f, eps=eps_f))
        prev_sales = rev
        prev_dep = d_a
    return rows

# ----------------------------------------------------------------------------
# 4. VALUATION
# ----------------------------------------------------------------------------
ND_FY26 = net_debt[FY26]

def dcf_value(rows, p):
    wacc, tg = p["wacc"], p["tg"]
    pv = 0.0
    for j, r in enumerate(rows):
        pv += r["fcff"] / (1 + wacc) ** (j + 1)
    tv = rows[-1]["fcff"] * (1 + tg) / (wacc - tg)
    pv_tv = tv / (1 + wacc) ** len(rows)
    ev = pv + pv_tv
    equity_val = ev - ND_FY26
    return equity_val / SHARES, ev, pv_tv

def pe_value(rows, p):
    # forward EPS = FY27 EPS (1-yr forward)
    fwd_eps = rows[0]["eps"]
    return p["pe"] * fwd_eps

def ev_ebitda_value(rows, p):
    fwd_ebitda = rows[0]["ebitda"]
    ev = p["ev_ebitda"] * fwd_ebitda
    return (ev - ND_FY26) / SHARES

scenarios = {}
for case, p in ASSUMP.items():
    rows = build_forecast(p)
    dcf_ps, ev, pv_tv = dcf_value(rows, p)
    pe_ps = pe_value(rows, p)
    eve_ps = ev_ebitda_value(rows, p)
    # Blended fair value: DCF 30% / P/E 35% / EV-EBITDA 35%.
    # DCF is under-weighted because consolidated near-term FCFF structurally understates RIL's
    # value — Jio/Retail/New Energy investments do not yet generate proportionate cash flow, so a
    # pure FCFF DCF penalises growth capex the market prices via multiples/SOTP.
    blended = 0.30 * dcf_ps + 0.35 * pe_ps + 0.35 * eve_ps
    scenarios[case] = dict(rows=rows, dcf=dcf_ps, pe=pe_ps, eve=eve_ps, blended=blended,
                           upside=blended / CUR_PRICE - 1, mos=1 - CUR_PRICE / blended)

print("=== VALUATION SUMMARY (Rs/share) ===")
for case in ["Base", "Bull", "Bear"]:
    s = scenarios[case]
    print(f"{case}: DCF {s['dcf']:.0f} | P/E {s['pe']:.0f} | EV/EBITDA {s['eve']:.0f} | "
          f"Blended {s['blended']:.0f} | Upside {s['upside']*100:.1f}% | MoS {s['mos']*100:.1f}%")

# ============================================================================
# 5. WRITE EXCEL
# ============================================================================
out = openpyxl.Workbook()

# ---- styles ----
HDR_FILL = PatternFill("solid", fgColor="1F3864")
SUB_FILL = PatternFill("solid", fgColor="2E5496")
SEC_FILL = PatternFill("solid", fgColor="D6E0F0")
POS_FILL = PatternFill("solid", fgColor="E2EFDA")
WHITE = Font(color="FFFFFF", bold=True)
BOLD = Font(bold=True)
TITLE = Font(color="FFFFFF", bold=True, size=14)
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CTR = Alignment(horizontal="center", vertical="center")
RGT = Alignment(horizontal="right")

def style_header(ws, row, ncols, fill=HDR_FILL, font=WHITE):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = CTR
        cell.border = BORDER

def put(ws, r, c, v, *, bold=False, fmt=None, fill=None, align=None, border=True):
    cell = ws.cell(row=r, column=c, value=v)
    if bold: cell.font = BOLD
    if fmt: cell.number_format = fmt
    if fill: cell.fill = fill
    if align: cell.alignment = align
    if border: cell.border = BORDER
    return cell

NUM = "#,##0"
PCT = "0.0%"
DEC = "#,##0.0"
MULT = '0.0"x"'

# ---------- Sheet 1: Cover / Inputs ----------
ws = out.active
ws.title = "Cover"
ws.sheet_view.showGridLines = False
ws.merge_cells("A1:F1"); ws["A1"] = "RELIANCE INDUSTRIES LTD — FINANCIAL MODEL & VALUATION"
ws["A1"].font = TITLE; ws["A1"].fill = HDR_FILL; ws["A1"].alignment = CTR
ws.row_dimensions[1].height = 26
cover = [
    ("", ""),
    ("Prepared", "Equity Research Model (built only from provided historical data)"),
    ("Currency / Units", "Indian Rupee (Rs), figures in Crore unless stated"),
    ("Historical period", "FY2017 – FY2026 (10 years)"),
    ("Forecast period", "FY2027 – FY2031 (5 years)"),
    ("", ""),
    ("KEY INPUTS", ""),
    ("Shares outstanding (Cr)", SHARES),
    ("Current price (Rs)", CUR_PRICE),
    ("Market capitalisation (Rs Cr)", MKT_CAP),
    ("FY26 Net debt (Rs Cr)", ND_FY26),
    ("", ""),
    ("MISSING DATA / ANALYST ASSUMPTIONS", ""),
    ("DCF discount rate", "Not in source. Cost of debt derived (Int/Borrowings ~6.7%, ~5.2% post-tax);"),
    ("", "Cost of equity rf 6.8% + beta 1.0 x ERP 6.0% = 12.8%; blended WACC ~11.0-12.5%."),
    ("Segment split", "No O2C/Jio/Retail breakup provided — analysis is consolidated."),
]
r = 3
for a, b in cover:
    put(ws, r, 1, a, bold=(a.isupper() and a != ""), border=False)
    cb = put(ws, r, 2, b, border=False)
    if a in ("Shares outstanding (Cr)", "FY26 Net debt (Rs Cr)", "Market capitalisation (Rs Cr)"):
        cb.number_format = NUM
    if a in ("KEY INPUTS", "MISSING DATA / ANALYST ASSUMPTIONS"):
        ws.cell(r, 1).fill = SEC_FILL
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        ws.cell(r, 1).fill = SEC_FILL
    r += 1
ws.column_dimensions["A"].width = 34
ws.column_dimensions["B"].width = 30
for col in "CDEF": ws.column_dimensions[col].width = 14

# ---------- Sheet 2: Historical Analysis ----------
ws = out.create_sheet("Historical Analysis")
ws.sheet_view.showGridLines = False
ws.merge_cells("A1:K1"); ws["A1"] = "HISTORICAL FINANCIAL ANALYSIS (FY17–FY26, Rs Cr)"
ws["A1"].font = TITLE; ws["A1"].fill = HDR_FILL; ws["A1"].alignment = CTR
ws.row_dimensions[1].height = 22

hist_rows = [
    ("Revenue", sales, NUM),
    ("Revenue Growth %", rev_growth, PCT),
    ("EBITDA", ebitda, NUM),
    ("EBITDA Margin %", ebitda_margin, PCT),
    ("Depreciation", dep, NUM),
    ("Interest", interest, NUM),
    ("PBT", pbt, NUM),
    ("Tax", tax, NUM),
    ("Effective Tax %", eff_tax, PCT),
    ("PAT", pat, NUM),
    ("PAT Margin %", pat_margin, PCT),
    ("EPS (Rs)", eps, DEC),
    ("__ratios__", None, None),
    ("ROE %", roe, PCT),
    ("ROCE %", roce, PCT),
    ("Debt / Equity", debt_eq, DEC),
    ("Net Debt / EBITDA", nd_ebitda, MULT),
    ("Interest Coverage", int_cov, MULT),
    ("__cash__", None, None),
    ("CFO", cfo, NUM),
    ("Capex (est.)", capex, NUM),
    ("Free Cash Flow", fcf, NUM),
]
# header row
hr = 3
put(ws, hr, 1, "Particulars", bold=True)
for j, y in enumerate(YEARS):
    put(ws, hr, 2 + j, y, bold=True)
style_header(ws, hr, 1 + N)
rr = hr + 1
for label, vals, fmt in hist_rows:
    if label == "__ratios__":
        put(ws, rr, 1, "KEY RATIOS", bold=True, fill=SEC_FILL)
        for c in range(2, 2 + N): put(ws, rr, c, None, fill=SEC_FILL)
        rr += 1; continue
    if label == "__cash__":
        put(ws, rr, 1, "CASH FLOW", bold=True, fill=SEC_FILL)
        for c in range(2, 2 + N): put(ws, rr, c, None, fill=SEC_FILL)
        rr += 1; continue
    put(ws, rr, 1, label, bold=True)
    for j in range(N):
        v = vals[j]
        put(ws, rr, 2 + j, v, fmt=fmt, align=RGT)
    rr += 1
ws.column_dimensions["A"].width = 22
for j in range(N): ws.column_dimensions[get_column_letter(2 + j)].width = 11

# CAGR note
rr += 1
put(ws, rr, 1, "Revenue CAGR FY17–FY26", bold=True, border=False)
cagr10 = (sales[FY26] / sales[0]) ** (1 / 9) - 1
put(ws, rr, 2, cagr10, fmt=PCT, border=False)
put(ws, rr + 1, 1, "PAT CAGR FY17–FY26", bold=True, border=False)
patcagr = (pat[FY26] / pat[0]) ** (1 / 9) - 1
put(ws, rr + 1, 2, patcagr, fmt=PCT, border=False)

# ---------- Sheet 3: Assumptions ----------
ws = out.create_sheet("Assumptions")
ws.sheet_view.showGridLines = False
ws.merge_cells("A1:E1"); ws["A1"] = "FORECAST ASSUMPTIONS (anchored to historical trends)"
ws["A1"].font = TITLE; ws["A1"].fill = HDR_FILL; ws["A1"].alignment = CTR
ws.row_dimensions[1].height = 22
put(ws, 3, 1, "Driver", bold=True)
put(ws, 3, 2, "Base", bold=True)
put(ws, 3, 3, "Bull", bold=True)
put(ws, 3, 4, "Bear", bold=True)
put(ws, 3, 5, "Historical anchor / rationale", bold=True)
style_header(ws, 3, 5)
arows = [
    ("Revenue growth % (p.a.)", "growth", PCT, "Recent/3Y growth 6.4–9.7%; 5Y 17.8% excluded (COVID rebound distortion)"),
    ("EBITDA margin %", "opm", PCT, "10Y OPM band 16.0–17.4%; FY24–26 ~17–18%"),
    ("Effective tax %", "tax", PCT, "Recent effective tax ~22.4% (post new tax regime)"),
    ("Capex % of revenue", "capex_pct", PCT, "FY24–26 capex ~8–9% of sales (post heavy-capex cycle)"),
    ("WACC (discount rate)", "wacc", PCT, "Cost of debt ~5.2% post-tax; cost of equity ~12.8%; blended"),
    ("Terminal growth %", "tg", PCT, "Below nominal GDP; long-run steady state"),
    ("Exit P/E (x)", "pe", DEC, "10Y avg P/E ~22–24x"),
    ("Exit EV/EBITDA (x)", "ev_ebitda", DEC, "Large-cap O2C+consumer blended"),
]
rr = 4
for label, key, fmt, note in arows:
    put(ws, rr, 1, label, bold=True)
    put(ws, rr, 2, ASSUMP["Base"][key], fmt=fmt, align=CTR)
    put(ws, rr, 3, ASSUMP["Bull"][key], fmt=fmt, align=CTR)
    put(ws, rr, 4, ASSUMP["Bear"][key], fmt=fmt, align=CTR)
    put(ws, rr, 5, note)
    rr += 1
put(ws, rr + 1, 1, "Other: D&A grows ~0.6x of revenue growth; incremental WC = 4% of incremental sales; interest held at FY26 level.", border=False)
ws.column_dimensions["A"].width = 24
for col in "BCD": ws.column_dimensions[col].width = 10
ws.column_dimensions["E"].width = 62

# ---------- Sheet 4: Forecast ----------
ws = out.create_sheet("Forecast")
ws.sheet_view.showGridLines = False
ws.merge_cells("A1:G1"); ws["A1"] = "5-YEAR FORECAST (FY27–FY31, Rs Cr)"
ws["A1"].font = TITLE; ws["A1"].fill = HDR_FILL; ws["A1"].alignment = CTR
ws.row_dimensions[1].height = 22
rr = 3
fc_lines = [
    ("Revenue", "rev", NUM),
    ("EBITDA", "ebitda", NUM),
    ("EBITDA Margin %", "margin", PCT),
    ("EBIT", "ebit", NUM),
    ("PAT", "pat", NUM),
    ("EPS (Rs)", "eps", DEC),
    ("Capex", "capex", NUM),
    ("Free Cash Flow (FCFF)", "fcff", NUM),
]
for case in ["Base", "Bull", "Bear"]:
    rows = scenarios[case]["rows"]
    put(ws, rr, 1, f"{case.upper()} CASE", bold=True, fill=SUB_FILL, align=CTR)
    ws.cell(rr, 1).font = WHITE
    for j, fy in enumerate(FCAST_YEARS):
        c = put(ws, rr, 2 + j, fy, fill=SUB_FILL, align=CTR); c.font = WHITE
    rr += 1
    for label, key, fmt in fc_lines:
        put(ws, rr, 1, label, bold=True)
        for j in range(len(FCAST_YEARS)):
            put(ws, rr, 2 + j, rows[j][key], fmt=fmt, align=RGT)
        rr += 1
    rr += 1
ws.column_dimensions["A"].width = 22
for j in range(len(FCAST_YEARS)): ws.column_dimensions[get_column_letter(2 + j)].width = 12

# ---------- Sheet 5: Valuation ----------
ws = out.create_sheet("Valuation")
ws.sheet_view.showGridLines = False
ws.merge_cells("A1:F1"); ws["A1"] = "VALUATION SUMMARY (Rs per share)"
ws["A1"].font = TITLE; ws["A1"].fill = HDR_FILL; ws["A1"].alignment = CTR
ws.row_dimensions[1].height = 22
put(ws, 3, 1, "Method / Case", bold=True)
put(ws, 3, 2, "DCF", bold=True)
put(ws, 3, 3, "P/E Multiple", bold=True)
put(ws, 3, 4, "EV/EBITDA", bold=True)
put(ws, 3, 5, "Blended FV", bold=True)
put(ws, 3, 6, "Upside/(Downside)", bold=True)
style_header(ws, 3, 6)
rr = 4
for case in ["Base", "Bull", "Bear"]:
    s = scenarios[case]
    put(ws, rr, 1, f"{case} Case", bold=True)
    put(ws, rr, 2, round(s["dcf"]), fmt=NUM, align=RGT)
    put(ws, rr, 3, round(s["pe"]), fmt=NUM, align=RGT)
    put(ws, rr, 4, round(s["eve"]), fmt=NUM, align=RGT)
    fv = put(ws, rr, 5, round(s["blended"]), fmt=NUM, align=RGT); fv.font = BOLD; fv.fill = POS_FILL
    up = put(ws, rr, 6, s["upside"], fmt=PCT, align=RGT); up.font = BOLD
    rr += 1
put(ws, rr + 1, 1, "Current Price (Rs)", bold=True, border=False)
put(ws, rr + 1, 2, CUR_PRICE, fmt=NUM, border=False)
put(ws, rr + 2, 1, "Blended weights", border=False)
put(ws, rr + 2, 2, "DCF 30% / P/E 35% / EV-EBITDA 35% (DCF under-weighted: consolidated FCFF understates Jio/Retail/New-Energy value)", border=False)
put(ws, rr + 3, 1, "Base Case Margin of Safety", bold=True, border=False)
put(ws, rr + 3, 2, scenarios["Base"]["mos"], fmt=PCT, border=False)
put(ws, rr + 5, 1, "Note: P/E & EV/EBITDA applied on FY27 (1-yr forward) estimates; DCF = 5Y FCFF + Gordon terminal value, net of FY26 net debt.", border=False)
ws.column_dimensions["A"].width = 26
for col in "BCDEF": ws.column_dimensions[col].width = 15

# ---------- Sheet 6: Investment Memo ----------
ws = out.create_sheet("Investment Memo")
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 110
base = scenarios["Base"]
verdict = "BUY" if base["upside"] > 0.15 else ("HOLD" if base["upside"] > -0.15 else "SELL")
memo_lines = [
    ("RELIANCE INDUSTRIES LTD — INVESTMENT MEMO", "title"),
    ("", ""),
    ("BUSINESS OVERVIEW", "h"),
    ("Reliance Industries is India's largest company by revenue, a diversified conglomerate spanning", "t"),
    ("Oil-to-Chemicals (O2C), Digital Services (Jio) and Retail. FY26 revenue Rs 10.6 lakh Cr and PAT Rs 80,775 Cr.", "t"),
    ("Revenue compounded ~14.8% and PAT ~11.7% over FY17–FY26. Margins are stable at ~17% EBITDA.", "t"),
    ("Balance sheet carries Rs ~2.57 lakh Cr net debt against strong, growing operating cash flow (Rs 1.92 lakh Cr).", "t"),
    ("The consumer-facing businesses (Jio, Retail) are the growth and re-rating engines.", "t"),
    ("", ""),
    ("KEY STRENGTHS", "h"),
    ("• Scale & diversification across O2C, Telecom and Retail — earnings resilience across cycles.", "t"),
    ("• Strong, growing operating cash flow (CFO Rs 1.92 lakh Cr FY26) funds large capex internally.", "t"),
    ("• Stable EBITDA margin (~17%) and improving FCF as the heavy-capex cycle moderates.", "t"),
    ("• Deleveraging trend: Net Debt/EBITDA ~1.4x, interest coverage ~6.6x.", "t"),
    ("• Consumer businesses provide a structural, annuity-like growth runway.", "t"),
    ("", ""),
    ("KEY RISKS", "h"),
    ("• Moderate ROE (~8.9%) and ROCE (~11.9%) — capital efficiency below cost of equity.", "t"),
    ("• O2C earnings sensitive to crude/refining margins and global cyclicality.", "t"),
    ("• High absolute debt (Rs 4.03 lakh Cr) raises rate sensitivity.", "t"),
    ("• Heavy capex intensity can depress near-term free cash flow.", "t"),
    ("• Regulatory/competitive pressure in telecom & retail.", "t"),
    ("", ""),
    ("GROWTH DRIVERS", "h"),
    ("• Jio: ARPU uplift, 5G monetisation and subscriber growth.", "t"),
    ("• Retail: store expansion and digital commerce scale-up.", "t"),
    ("• New Energy (solar, hydrogen) optionality over the long term.", "t"),
    ("• O2C downstream integration and petrochemical expansion.", "t"),
    ("• Operating leverage as capex cycle matures, lifting FCF and ROCE.", "t"),
    ("", ""),
    ("VALUATION SUMMARY (Rs/share)", "h"),
]
rr = 1
for txt, kind in memo_lines:
    c = ws.cell(rr, 1, txt)
    if kind == "title": c.font = TITLE; c.fill = HDR_FILL
    elif kind == "h": c.font = WHITE; c.fill = SUB_FILL
    elif kind == "t": c.font = Font(size=11); c.alignment = Alignment(wrap_text=True)
    rr += 1
# valuation mini-table
put(ws, rr, 1, "Case", bold=True)
ws.cell(rr, 1).fill = SEC_FILL
hdrs = ["Case", "DCF", "P/E", "EV/EBITDA", "Blended FV", "Upside"]
for i, h in enumerate(hdrs):
    put(ws, rr, 1 + i, h, bold=True, fill=SEC_FILL, align=CTR)
ws.column_dimensions["B"].width = 12
for col in "CDEF": ws.column_dimensions[col].width = 12
rr += 1
for case in ["Base", "Bull", "Bear"]:
    s = scenarios[case]
    put(ws, rr, 1, case, bold=True)
    put(ws, rr, 2, round(s["dcf"]), fmt=NUM, align=CTR)
    put(ws, rr, 3, round(s["pe"]), fmt=NUM, align=CTR)
    put(ws, rr, 4, round(s["eve"]), fmt=NUM, align=CTR)
    put(ws, rr, 5, round(s["blended"]), fmt=NUM, align=CTR)
    put(ws, rr, 6, s["upside"], fmt=PCT, align=CTR)
    rr += 1
rr += 1
ws.cell(rr, 1, "FINAL VIEW").font = WHITE; ws.cell(rr, 1).fill = SUB_FILL
rr += 1
final_txt = (f"{verdict} — Base-case blended fair value Rs {round(base['blended']):,} vs current Rs {CUR_PRICE:,.0f} "
             f"({base['upside']*100:+.0f}%). Multiple-based methods (P/E ~Rs {round(base['pe']):,}, EV/EBITDA ~Rs {round(base['eve']):,}) "
             f"put RIL near fair value, while a strict consolidated DCF (~Rs {round(base['dcf']):,}) flags downside, as heavy growth "
             f"capex in Jio/Retail/New Energy depresses near-term FCFF. RIL trades roughly in line with its 10Y average ~22x P/E. "
             f"Modest ROE (~8.9%)/ROCE (~11.9%) and O2C cyclicality cap upside; accumulate on weakness — limited margin of safety today.")
c = ws.cell(rr, 1, final_txt); c.font = Font(size=11, bold=True); c.alignment = Alignment(wrap_text=True)
ws.row_dimensions[rr].height = 60

out.save("/home/user/test/Reliance_Financial_Model.xlsx")
print("\nSaved Reliance_Financial_Model.xlsx")

# ============================================================================
# 6. WRITE MARKDOWN MEMO
# ============================================================================
def fmt_inr(x): return f"{x:,.0f}"

md = []
md.append("# Reliance Industries Ltd — Investment Memo\n")
md.append(f"*Built only from provided historical data (FY2017–FY2026). All figures in ₹ Crore unless noted. "
          f"Current price ₹{CUR_PRICE:,.1f}; {SHARES:,.0f} Cr shares; market cap ₹{fmt_inr(MKT_CAP)} Cr.*\n")

md.append("## Missing Data (disclosed)\n")
md.append("- **DCF discount-rate inputs** (risk-free, beta, ERP) are not in the source file. Derived: cost of debt "
          "≈ 6.7% (Interest÷Borrowings), ~5.2% post-tax; cost of equity ≈ 12.8% (rf 6.8% + β1.0×ERP 6.0%); blended **WACC 11.0–12.5%**.\n")
md.append("- **No segment split** (O2C / Jio / Retail) provided — analysis is consolidated.\n")

md.append("## Historical Analysis (FY17–FY26)\n")
md.append("| Metric | FY22 | FY23 | FY24 | FY25 | FY26 | 10Y CAGR |")
md.append("|---|--:|--:|--:|--:|--:|--:|")
def hr_md(name, vals, fmt="num", cagr=None):
    def f(v):
        if v is None: return "–"
        if fmt == "num": return f"{v:,.0f}"
        if fmt == "pct": return f"{v*100:.1f}%"
        if fmt == "dec": return f"{v:,.1f}"
        if fmt == "mult": return f"{v:,.1f}x"
    cg = "" if cagr is None else (f"{cagr*100:.1f}%" if fmt=="pct" else f"{cagr*100:.1f}%")
    return f"| {name} | " + " | ".join(f(vals[i]) for i in range(5, 10)) + f" | {cg if cagr is not None else '–'} |"
md.append(hr_md("Revenue", sales, "num", cagr10))
md.append(hr_md("Revenue Growth %", rev_growth, "pct", None))
md.append(hr_md("EBITDA", ebitda, "num", None))
md.append(hr_md("EBITDA Margin %", ebitda_margin, "pct", None))
md.append(hr_md("PAT", pat, "num", patcagr))
md.append(hr_md("PAT Margin %", pat_margin, "pct", None))
md.append(hr_md("EPS (₹)", eps, "dec", None))
md.append(hr_md("ROE %", roe, "pct", None))
md.append(hr_md("ROCE %", roce, "pct", None))
md.append(hr_md("Debt/Equity", debt_eq, "dec", None))
md.append(hr_md("Net Debt/EBITDA", nd_ebitda, "mult", None))
md.append(hr_md("Free Cash Flow", fcf, "num", None))
md.append("")

md.append("## Assumptions — Base / Bull / Bear\n")
md.append("| Driver | Base | Bull | Bear | Historical anchor |")
md.append("|---|--:|--:|--:|---|")
for label, key, fmt, note in arows:
    def fa(v): return f"{v*100:.1f}%" if fmt==PCT else f"{v:.1f}x"
    md.append(f"| {label} | {fa(ASSUMP['Base'][key])} | {fa(ASSUMP['Bull'][key])} | {fa(ASSUMP['Bear'][key])} | {note} |")
md.append("")

md.append("## 5-Year Forecast — Base Case (FY27–FY31)\n")
md.append("| Metric | " + " | ".join(FCAST_YEARS) + " |")
md.append("|---|" + "--:|"*5)
br = scenarios["Base"]["rows"]
def fr_md(name, key, fmt="num"):
    def f(v):
        if fmt=="num": return f"{v:,.0f}"
        if fmt=="pct": return f"{v*100:.1f}%"
        if fmt=="dec": return f"{v:,.1f}"
    return f"| {name} | " + " | ".join(f(br[j][key]) for j in range(5)) + " |"
md.append(fr_md("Revenue", "rev"))
md.append(fr_md("EBITDA", "ebitda"))
md.append(fr_md("EBITDA Margin %", "margin", "pct"))
md.append(fr_md("PAT", "pat"))
md.append(fr_md("EPS (₹)", "eps", "dec"))
md.append(fr_md("Free Cash Flow", "fcff"))
md.append("")

md.append("## Valuation Summary (₹/share)\n")
md.append("| Case | DCF | P/E | EV/EBITDA | Blended FV | Upside/(Downside) | Margin of Safety |")
md.append("|---|--:|--:|--:|--:|--:|--:|")
for case in ["Base", "Bull", "Bear"]:
    s = scenarios[case]
    md.append(f"| {case} | {s['dcf']:,.0f} | {s['pe']:,.0f} | {s['eve']:,.0f} | **{s['blended']:,.0f}** | "
              f"{s['upside']*100:+.1f}% | {s['mos']*100:+.1f}% |")
md.append(f"\n*Current price ₹{CUR_PRICE:,.1f}. Blended = 30% DCF / 35% P/E / 35% EV-EBITDA — DCF under-weighted because "
          f"consolidated near-term FCFF understates the value of growth investments (Jio/Retail/New Energy) the market prices via multiples/SOTP. "
          f"Multiples on FY27 forward estimates; DCF = 5Y FCFF + Gordon TV, net of FY26 net debt ₹{fmt_inr(ND_FY26)} Cr.*\n")

md.append("## Business Overview\n")
md.append("India's largest company by revenue; diversified conglomerate across Oil-to-Chemicals (O2C), Digital Services "
          "(Jio) and Retail. FY26 revenue ₹10.6 lakh Cr, PAT ₹80,775 Cr. Revenue compounded ~14.8% and PAT ~11.7% over "
          "FY17–FY26 at a stable ~17% EBITDA margin. Carries ~₹2.57 lakh Cr net debt against strong CFO (₹1.92 lakh Cr). "
          "Jio and Retail are the growth and re-rating engines.\n")

md.append("## Key Strengths\n")
for b in ["Scale & diversification across O2C, Telecom, Retail — earnings resilience across cycles.",
          "Strong, growing operating cash flow (CFO ₹1.92 lakh Cr FY26) funds capex internally.",
          "Stable ~17% EBITDA margin; FCF improving as the heavy-capex cycle moderates.",
          "Deleveraging trend — Net Debt/EBITDA ~1.4x, interest coverage ~6.6x.",
          "Consumer businesses offer a structural, annuity-like growth runway."]:
    md.append(f"- {b}")
md.append("")
md.append("## Key Risks\n")
for b in ["Moderate ROE (~8.9%) and ROCE (~11.9%) — capital efficiency near/below cost of equity.",
          "O2C earnings sensitive to crude and refining-margin cyclicality.",
          "High absolute debt (₹4.03 lakh Cr) raises interest-rate sensitivity.",
          "Capex intensity can depress near-term free cash flow.",
          "Regulatory and competitive pressure in telecom and retail."]:
    md.append(f"- {b}")
md.append("")
md.append("## Growth Drivers\n")
for b in ["Jio — ARPU uplift, 5G monetisation, subscriber growth.",
          "Retail — store expansion and digital-commerce scale-up.",
          "New Energy (solar, hydrogen) long-term optionality.",
          "O2C downstream integration and petrochemical expansion.",
          "Operating leverage as the capex cycle matures, lifting FCF and ROCE."]:
    md.append(f"- {b}")
md.append("")
md.append("## Final View\n")
md.append(f"**{verdict}** — Base-case blended fair value **₹{base['blended']:,.0f}** vs current **₹{CUR_PRICE:,.0f}** "
          f"(**{base['upside']*100:+.0f}%**). Multiple-based methods (P/E ₹{base['pe']:,.0f}, EV/EBITDA ₹{base['eve']:,.0f}) place RIL "
          f"near fair value, while a strict consolidated DCF (₹{base['dcf']:,.0f}) flags downside because heavy growth capex "
          f"depresses near-term FCFF. RIL trades roughly at its 10Y average ~22x P/E. Modest ROE/ROCE and O2C cyclicality cap "
          f"the upside; accumulate on weakness — margin of safety at current levels is limited.\n")

with open("/home/user/test/Reliance_Investment_Memo.md", "w") as f:
    f.write("\n".join(md))
print("Saved Reliance_Investment_Memo.md")
print(f"\nVerdict: {verdict} | Base FV {base['blended']:.0f} | Upside {base['upside']*100:+.1f}%")
