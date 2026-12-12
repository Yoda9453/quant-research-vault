#!/usr/bin/env python3
"""Build the Bloomberg input template (etf_input_TEMPLATE_bloomberg.xlsx).
Open it on a Bloomberg terminal, let the BDH formulas load, save as etf_input.xlsx."""
import datetime as dt

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = "etf_input_TEMPLATE_bloomberg.xlsx"
TR_FIELD = "DAY_TO_DAY_TOT_RETURN_GROSS_DVDS"
PX_FIELD = "PX_LAST"

# instrument, role, asset_class, cost_bps_one_way (placeholder), approx inception, description
ETFS = [
    ("SPY US Equity", "trade", "equity", 1, "1993-01", "S&P 500"),
    ("QQQ US Equity", "trade", "equity", 1, "1999-03", "Nasdaq 100"),
    ("IWM US Equity", "trade", "equity", 1, "2000-05", "Russell 2000"),
    ("EFA US Equity", "trade", "equity", 3, "2001-08", "MSCI EAFE"),
    ("EWJ US Equity", "trade", "equity", 3, "1996-03", "MSCI Japan"),
    ("EEM US Equity", "trade", "equity", 3, "2003-04", "MSCI Emerging Markets"),
    ("TIP US Equity", "trade", "rates", 2, "2003-12", "US TIPS"),
    ("IEF US Equity", "trade", "rates", 2, "2002-07", "US Treasury 7-10y"),
    ("TLT US Equity", "trade", "rates", 2, "2002-07", "US Treasury 20y+"),
    ("LQD US Equity", "trade", "credit", 3, "2002-07", "US IG corporate"),
    ("HYG US Equity", "trade", "credit", 3, "2007-04", "US high yield"),
    ("REM US Equity", "trade", "credit", 6, "2007-05", "US mortgage REITs"),
    ("VNQ US Equity", "trade", "real_assets", 2, "2004-09", "US REITs"),
    ("GLD US Equity", "trade", "real_assets", 2, "2004-11", "Gold"),
    ("DBC US Equity", "trade", "real_assets", 8, "2006-02", "Broad commodities"),
    ("DBA US Equity", "trade", "real_assets", 8, "2007-01", "Agriculture"),
    ("DBE US Equity", "trade", "real_assets", 8, "2007-01", "Energy"),
    ("BIL US Equity", "cash", "cash", 1, "2007-05", "T-bills 1-3m: cash return, not traded"),
]

HDR = PatternFill("solid", fgColor="F3F3F3")
INPUT = PatternFill("solid", fgColor="FFF2CC")
BOLD = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical="top")

wb = Workbook()

# ---------------------------------------------------------------- README
ws = wb.active
ws.title = "README"
tr_example = (f'=BDH(A$1,"{TR_FIELD}",settings!$B$2,settings!$B$3,'
              f'"Days=T","Fill=B","Dts=S")')
px_example = (f'=BDH(A$1,"{PX_FIELD}",settings!$B$2,settings!$B$3,'
              f'"Days=T","Fill=B","Dts=S","CshAdjNormal=N","CshAdjAbnormal=N","CapChg=N")')
lines = [
    ("Carver ETF pipeline - Bloomberg input template", None),
    ("", None),
    ("STEPS", "h"),
    ("1. Open on a Bloomberg terminal with the Excel add-in loaded.", None),
    ("2. Check the dates in 'settings' (yellow cells).", None),
    ("3. Wait until every block in bbg_tr_raw and bbg_close_raw has loaded (Bloomberg ribbon > Refresh Workbook if needed).", None),
    ("4. If a block shows only one cell, click its formula cell, press F2 then Enter (Excel may have added an @ to the formula).", None),
    ("5. Read the 'checks' sheet: every flag column should say OK.", None),
    ("6. Save as etf_input.xlsx next to carver_etf_pipeline.json. Python reads the saved values; it does not need Bloomberg.", None),
    ("7. Run: python carver_etf_pipeline.py carver_etf_pipeline.json", None),
    ("", None),
    ("BLOOMBERG FORMULAS (one block per ticker: ticker in row 1, formula in row 2, dates + values fill down)", "h"),
    ("Daily total return (%), dividends reinvested:", None),
    (tr_example, "code"),
    ("Close price (unadjusted, only the latest one is used for share counts):", None),
    (px_example, "code"),
    ("Days=T    trading days of THAT ETF only (no weekend or holiday rows)", None),
    ("Fill=B    any missing value stays BLANK - never filled", None),
    ("Dts=S     show the date column next to the values", None),
    ("CshAdj*=N, CapChg=N   no dividend / split adjustment on the close (unadjusted)", None),
    ("", None),
    ("BLANK DATA: WHY WE DO NOT FILL WITH THE PREVIOUS CLOSE", "h"),
    ("Filling a missing day with the previous close creates a fake 0% return that day and a double move the next day. In this method that causes four problems:", None),
    ("  a) Volatility is understated, so the vol-targeted position is too big.", None),
    ("  b) Correlations are distorted (a fake 0 next to a real move), which moves the IDM and the weights.", None),
    ("  c) A dead or suspended ETF looks alive with ~0 volatility - the worst case: maximum position on a frozen price, and the stale check never fires.", None),
    ("  d) For the total return field, 'fill previous' repeats yesterday's return, so it is counted twice.", None),
    ("", None),
    ("WHAT THE CODE DOES INSTEAD", "h"),
    ("- Each ETF keeps its own dates (separate blocks), so a missing day can never shift a column out of line. Python aligns all ETFs on the union of dates.", None),
    ("- A blank day for one ETF: no return used for its volatility or correlations, no trade, position held, P&L 0 that day; the next real return captures the move.", None),
    ("- A date blank for every ETF (exchange holiday) is dropped.", None),
    ("- Before inception there is simply no data; an ETF enters the weights once it has 1 year of history.", None),
    ("- No new data for 126 business days (~6 months) = stale: weight 0 that year and the position is closed (Carver's rule).", None),
    ("- '#N/A N/A' or any text is read as blank.", None),
    ("", None),
    ("META SHEET", "h"),
    ("role: trade = in the portfolio; cash = not traded, idle capital earns its return and it is the risk-free rate (BIL); exclude = ignored.", None),
    ("asset_class: groups for the 'equal' method - each class gets the same share, split equally inside the class.", None),
    ("cost_bps_one_way: PLACEHOLDERS - replace with half the average bid-ask spread (bps) + commission per trade.", None),
    ("To add or remove an ETF: edit row 1 of both raw sheets (keep the same tickers in both) and the meta sheet.", None),
]
ws.column_dimensions["A"].width = 130
for r, (text, kind) in enumerate(lines, start=1):
    c = ws.cell(row=r, column=1, value=text)
    if kind == "code":
        c.value = text.replace("A$1", '"SPY US Equity"')
        c.data_type = "s"  # show the formula as text, do not run it
    if r == 1:
        c.font = Font(bold=True, size=14)
    elif kind == "h":
        c.font = BOLD
        c.fill = HDR
    elif kind == "code":
        c.font = Font(name="Consolas", size=10, color="1F4E79")
    c.alignment = Alignment(wrap_text=True, vertical="top")

# ---------------------------------------------------------------- settings
st = wb.create_sheet("settings")
st["A1"], st["B1"] = "Setting", "Value"
st["A2"], st["B2"] = "Start date", dt.date(1993, 1, 1)
st["A3"], st["B3"] = "End date", "=TODAY()"
st["A4"], st["B4"] = "Total return field", TR_FIELD
st["A5"], st["B5"] = "Price field", PX_FIELD
st["A7"] = "Start before the oldest ETF (SPY, Jan 1993). Each ETF simply starts at its own first date."
for c in ("A1", "B1"):
    st[c].font = BOLD
    st[c].fill = HDR
st["B2"].fill = st["B3"].fill = INPUT
st["B2"].number_format = st["B3"].number_format = "yyyy-mm-dd"
st.column_dimensions["A"].width = 22
st.column_dimensions["B"].width = 38


# ---------------------------------------------------------------- raw sheets
def raw_sheet(name, field, extra):
    sh = wb.create_sheet(name)
    for k, row in enumerate(ETFS):
        dcol, vcol = 2 * k + 1, 2 * k + 2
        dl, vl = get_column_letter(dcol), get_column_letter(vcol)
        top = sh.cell(row=1, column=dcol, value=row[0])
        top.font = BOLD
        top.fill = INPUT
        sh.cell(row=1, column=vcol, value=None).fill = HDR
        sh.cell(row=2, column=dcol,
                value=f'=BDH({dl}$1,"{field}",settings!$B$2,settings!$B$3,'
                      f'"Days=T","Fill=B","Dts=S"{extra})')
        sh.column_dimensions[dl].width = 12
        sh.column_dimensions[vl].width = 11
        for r in range(2, 9000):
            sh.cell(row=r, column=dcol).number_format = "yyyy-mm-dd"
    sh.freeze_panes = "A2"
    return sh


raw_sheet("bbg_tr_raw", TR_FIELD, "")
raw_sheet("bbg_close_raw", PX_FIELD, ',"CshAdjNormal=N","CshAdjAbnormal=N","CapChg=N"')

# ---------------------------------------------------------------- meta
mt = wb.create_sheet("meta")
cols = ["instrument", "role", "asset_class", "cost_bps_one_way", "approx_inception", "description"]
for j, h in enumerate(cols, start=1):
    c = mt.cell(row=1, column=j, value=h)
    c.font = BOLD
    c.fill = HDR
for i, row in enumerate(ETFS, start=2):
    for j, v in enumerate(row, start=1):
        mt.cell(row=i, column=j, value=v)
    mt.cell(row=i, column=4).fill = INPUT
dv = DataValidation(type="list", formula1='"trade,cash,exclude"', allow_blank=False)
mt.add_data_validation(dv)
dv.add(f"B2:B{len(ETFS) + 20}")
for j, w in enumerate([16, 9, 13, 17, 16, 40], start=1):
    mt.column_dimensions[get_column_letter(j)].width = w
mt.freeze_panes = "A2"
mt.cell(row=len(ETFS) + 3, column=1,
        value="cost_bps_one_way values are placeholders: replace with half the average bid-ask spread + commission.")

# ---------------------------------------------------------------- checks
ck = wb.create_sheet("checks")
heads = ["Ticker", "First date", "Last date", "Trading days", "Days since last data",
         "Zero-return days", "% zero days", "Max |daily return| %", "Close last date",
         "Stale?", "Filled data?", "Spike?", "TR vs close dates"]
for j, h in enumerate(heads, start=1):
    c = ck.cell(row=1, column=j, value=h)
    c.font = BOLD
    c.fill = HDR
    c.alignment = Alignment(wrap_text=True, vertical="top")
for k, row in enumerate(ETFS):
    r = k + 2
    dl, vl = get_column_letter(2 * k + 1), get_column_letter(2 * k + 2)
    T = f"bbg_tr_raw!{dl}:{dl}"
    V = f"bbg_tr_raw!{vl}:{vl}"
    C = f"bbg_close_raw!{dl}:{dl}"
    ck.cell(row=r, column=1, value=f"=bbg_tr_raw!{dl}1")
    ck.cell(row=r, column=2, value=f"=IF(COUNT({T})=0,\"\",MIN({T}))")
    ck.cell(row=r, column=3, value=f"=IF(COUNT({T})=0,\"\",MAX({T}))")
    ck.cell(row=r, column=4, value=f"=COUNT({V})")
    ck.cell(row=r, column=5, value=f"=IF(C{r}=\"\",\"\",settings!$B$3-C{r})")
    ck.cell(row=r, column=6, value=f"=COUNTIF({V},0)")
    ck.cell(row=r, column=7, value=f"=IF(D{r}=0,\"\",F{r}/D{r})")
    ck.cell(row=r, column=8, value=f"=IF(D{r}=0,\"\",MAX(MAX({V}),-MIN({V})))")
    ck.cell(row=r, column=9, value=f"=IF(COUNT({C})=0,\"\",MAX({C}))")
    ck.cell(row=r, column=10, value=f"=IF(D{r}=0,\"NO DATA\",IF(E{r}>14,\"CHECK\",\"OK\"))")
    ck.cell(row=r, column=11, value=f"=IF(D{r}=0,\"\",IF(G{r}>0.02,\"CHECK\",\"OK\"))")
    ck.cell(row=r, column=12, value=f"=IF(D{r}=0,\"\",IF(H{r}>15,\"CHECK\",\"OK\"))")
    ck.cell(row=r, column=13, value=f"=IF(OR(C{r}=\"\",I{r}=\"\"),\"\",IF(C{r}=I{r},\"OK\",\"CHECK\"))")
    for col in (2, 3, 9):
        ck.cell(row=r, column=col).number_format = "yyyy-mm-dd"
    ck.cell(row=r, column=7).number_format = "0.0%"
    ck.cell(row=r, column=8).number_format = "0.00"
n = len(ETFS) + 3
notes = [
    "Stale?: no data in the last 14 calendar days. Filled data?: more than 2% of days with exactly 0% return - typical of 'fill previous'.",
    "Spike?: a daily total return above 15% in absolute value - check for a data error (BIL and bond ETFs should never get close).",
    "TR vs close dates: both sheets should end on the same date.",
    "Spot check one ETF on a day with no dividend: total return % should equal the price change % (PX_LAST today / yesterday - 1).",
]
for i, t in enumerate(notes):
    ck.cell(row=n + i, column=1, value=t)
widths = [16, 12, 12, 10, 11, 10, 9, 11, 12, 9, 10, 9, 11]
for j, w in enumerate(widths, start=1):
    ck.column_dimensions[get_column_letter(j)].width = w
ck.row_dimensions[1].height = 45
ck.freeze_panes = "B2"

wb.move_sheet("checks", offset=-(len(wb.sheetnames) - 2))  # README, checks, settings, ...
wb.save(OUT)
print("written", OUT, wb.sheetnames)
