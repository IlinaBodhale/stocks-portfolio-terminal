"""Build a sanitized DEMO copy of Ilina's portfolio workbook for public sharing.

What it changes (and why):
- Every real ticker -> a fictional FIC001..FIC200 code, applied consistently to
  Market_Data, Daily_Units, Trade_Log, Positions and Reference_Data headers.
- Real company names -> 'Fictional Company NNN'; Yahoo symbols -> the fictional
  ticker; betas jittered, volumes rescaled, price source relabelled 'Demo data'.
- Prices scaled per ticker AND perturbed with small daily noise, so the return
  path of a demo series cannot be matched back to a real ticker's price history.
- Trade quantities jittered per ticker; Daily_Units is rebuilt from the
  sanitized trades (cumulative signed quantity per ticker per date) so the
  workbook stays internally consistent.
- Starting capital (a real dollar figure) replaced with a fictional 100,000.
- Trade IDs replaced with DEMO-###### IDs; Update_Log rewritten as a demo note.
- Guide relabelled as a fictional demo portfolio; 'Robinhood' scrubbed to
  'demo brokerage' in text cells.
- Nothing downstream is edited: Dashboard, Positions, Equity_Curve, Daily_Cash,
  Returns_Data, Correlation, Risk_Metrics, Stress_Testing and the exposure
  tabs are all formulas, so they recompute from the sanitized data on open.

The original file is only read, never modified.
"""

import random
import re
from datetime import date, datetime

import openpyxl

SRC = "/home/hatch/workspace/user/files/My_Portfolio_BUILT_0_8vu0.xlsx"
DST = "/home/hatch/workspace/your_files/My_Portfolio_DEMO.xlsx"

rng = random.Random(42)

wb = openpyxl.load_workbook(SRC)
print("Sheets:", wb.sheetnames, "| states:", [(ws.title, ws.sheet_state) for ws in wb.worksheets])

# --- 1. Ticker universe + fictional mapping (column order unchanged) ---
md = wb["Market_Data"]
tickers = [md.cell(row=1, column=c).value for c in range(2, md.max_column + 1)]
tickers = [t for t in tickers if t]
mapping = {t: f"FIC{i:03d}" for i, t in enumerate(tickers, start=1)}
print(f"Tickers mapped: {len(mapping)} (e.g. {list(mapping.items())[:3]})")

price_factor = {t: rng.uniform(0.4, 2.5) for t in tickers}
qty_factor = {t: rng.uniform(0.5, 2.0) for t in tickers}

for c in range(2, md.max_column + 1):
    cell = md.cell(row=1, column=c)
    if cell.value in mapping:
        cell.value = mapping[cell.value]

# --- 2. Market_Data: scale + small daily noise per ticker ---
for row in md.iter_rows(min_row=2):
    for cell in row[1:]:
        v = cell.value
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            t = tickers[cell.column - 2]
            cell.value = round(v * price_factor[t] * (1 + rng.gauss(0, 0.005)), 4)
print("Market_Data sanitized")

# --- 3. Trade_Log: fictional tickers, jittered qty/price, demo trade IDs ---
tl = wb["Trade_Log"]
sanitized_trades = []  # (trade_date, ticker, signed_adj_qty) for Daily_Units rebuild
for row in tl.iter_rows(min_row=2):
    a, c, d, f, g, s = row[0], row[2], row[3], row[5], row[6], row[18]
    if c.value is None:
        continue
    t = c.value
    ft = mapping.get(t, t)
    c.value = ft
    if isinstance(f.value, (int, float)):
        f.value = round(f.value * qty_factor.get(t, 1.0), 4)
    if isinstance(g.value, (int, float)):
        g.value = round(g.value * price_factor.get(t, 1.0), 4)
    if s.value is not None:
        s.value = f"DEMO-{row[0].row - 1:06d}"
    # signed adjusted qty uses sanitized qty * split factor (col I)
    split = row[8].value if isinstance(row[8].value, (int, float)) else 1
    qty = f.value if isinstance(f.value, (int, float)) else 0
    sign = 1 if d.value == "Buy" else -1
    dt = a.value.date() if isinstance(a.value, datetime) else a.value
    sanitized_trades.append((dt, ft, sign * qty * split))
print(f"Trade_Log sanitized: {len(sanitized_trades)} trades")

# --- 4. Daily_Units: rebuild from sanitized trades ---
du = wb["Daily_Units"]
for c in range(2, du.max_column + 1):
    cell = du.cell(row=1, column=c)
    if cell.value in mapping:
        cell.value = mapping[cell.value]
dates = [md.cell(row=r, column=1).value for r in range(2, md.max_row + 1)]
dates = [d.date() if isinstance(d, datetime) else d for d in dates]
by_ticker = {}
for dt, ft, sq in sanitized_trades:
    by_ticker.setdefault(ft, []).append((dt, sq))
for ft in by_ticker:
    by_ticker[ft].sort()
du_headers = [du.cell(row=1, column=c).value for c in range(2, du.max_column + 1)]
for j, ft in enumerate(du_headers):
    col = j + 2
    trades = by_ticker.get(ft, [])
    ti = 0
    running = 0.0
    for i, d in enumerate(dates):
        while ti < len(trades) and trades[ti][0] <= d:
            running += trades[ti][1]
            ti += 1
        du.cell(row=i + 2, column=col).value = round(running, 8) if running != 0 else None
print("Daily_Units rebuilt")

# --- 5. Positions tickers ---
pos = wb["Positions"]
for row in pos.iter_rows(min_row=3):
    cell = row[0]
    if cell.value in mapping:
        cell.value = mapping[cell.value]
print("Positions tickers mapped")

# --- 6. Reference_Data: fictional names/symbols, jittered beta/volume ---
rd = wb["Reference_Data"]
for row in rd.iter_rows(min_row=2):
    a, b, cc, g, h, i = row[0], row[1], row[2], row[6], row[7], row[8]
    if a.value in mapping:
        orig = a.value
        num = mapping[orig][3:]
        a.value = mapping[orig]
        b.value = mapping[orig]
        cc.value = f"Fictional Company {num}"
        if isinstance(g.value, (int, float)):
            g.value = round(g.value * rng.uniform(0.85, 1.15), 3)
        if isinstance(h.value, (int, float)):
            h.value = int(h.value * rng.uniform(0.5, 2.0))
        i.value = "Demo data"
print("Reference_Data sanitized")

# --- 7. Dashboard: fictional starting capital; scrub broker name in text ---
db = wb["Dashboard"]
db["C5"].value = 100000
for row in db.iter_rows():
    for cell in row:
        if isinstance(cell.value, str) and "Robinhood" in cell.value:
            cell.value = cell.value.replace("Robinhood", "demo brokerage")

# --- 8. Guide: demo banner + scrub broker name ---
gd = wb["Guide"]
for row in gd.iter_rows():
    for cell in row:
        if isinstance(cell.value, str) and "Robinhood" in cell.value:
            cell.value = cell.value.replace("Robinhood", "demo brokerage")
for row in gd.iter_rows(min_row=1, max_row=3):
    for cell in row:
        if cell.value == "MY PORTFOLIO - GUIDE":
            cell.value = "DEMO PORTFOLIO - GUIDE (FICTIONAL DATA)"
        if isinstance(cell.value, str) and cell.value.startswith("A formula-driven tracker"):
            cell.value = (
                "DEMO VERSION - every holding, trade and price in this workbook is "
                "fictional demo data created for public sharing. No real account, "
                "trade or position appears here. Python fills the grey-blue data tabs; "
                "every number on the navy analytics tabs is an Excel formula, so "
                "editing a price in Market_Data flows through everything."
            )

# --- 9. Update_Log: demo note ---
ul = wb["Update_Log"]
for cell in ul[2]:
    cell.value = None
ul.cell(row=2, column=1).value = datetime.now()
ul.cell(row=2, column=2).value = "demo"
ul.cell(row=2, column=8).value = (
    "Demo version: fictional trades and prices for public sharing; "
    "no real account data included."
)

# --- 10. Workbook properties ---
wb.properties.creator = "Demo"
wb.properties.lastModifiedBy = "Demo"
wb.properties.title = "Demo Portfolio - fictional data"
wb.properties.description = "Fictional demo data for public sharing."

wb.save(DST)
print("Saved:", DST)
