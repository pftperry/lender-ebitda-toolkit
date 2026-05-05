from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

wb = Workbook()

# ── Styles ────────────────────────────────────────────────────────────────────
thin = Side(style='thin')
bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
dbl  = Border(left=thin, right=thin, top=Side(style='double'), bottom=Side(style='double'))

hf    = Font(name='Arial', bold=True, size=10, color='FFFFFF')
hfill = PatternFill('solid', fgColor='243F60')
sf    = Font(name='Arial', bold=True, size=10, color='243F60')
sfill = PatternFill('solid', fgColor='D6E4F0')
bf    = Font(name='Arial', size=9)
bld   = Font(name='Arial', bold=True, size=9)
blue  = Font(name='Arial', size=9, color='1F497D')
blk   = Font(name='Arial', size=9, color='000000')
org   = Font(name='Arial', size=8, color='7F3F00')
grey  = Font(name='Arial', size=8, color='595959')
red_f = Font(name='Arial', bold=True, size=9, color='C00000')
grn_f = Font(name='Arial', bold=True, size=9, color='375623')
ylw_f = Font(name='Arial', bold=True, size=9, color='7F6000')

ctr  = Alignment(horizontal='center', vertical='center', wrap_text=True)
lw   = Alignment(horizontal='left',   vertical='center', wrap_text=True)
rt   = Alignment(horizontal='right',  vertical='center')

gf   = PatternFill('solid', fgColor='C6EFCE')
yf   = PatternFill('solid', fgColor='FFEB9C')
rf   = PatternFill('solid', fgColor='FFC7CE')
of_  = PatternFill('solid', fgColor='F4B084')
inp  = PatternFill('solid', fgColor='EBF3FB')
judg = PatternFill('solid', fgColor='FFF2CC')
rej  = PatternFill('solid', fgColor='FCE4D6')

NUM  = '#,##0'
D1   = '0.0'
D2   = '0.00'
PCT  = '0.0%'
MX   = '0.00"x"'

def hdr(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = hf; c.fill = hfill; c.alignment = ctr; c.border = bdr

def sect(ws, row, n, text, fill=sfill):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n)
    c = ws.cell(row=row, column=1, value=text)
    c.font = sf; c.fill = fill; c.alignment = ctr
    for i in range(1, n+1): ws.cell(row=row, column=i).border = bdr

def brow(ws, row, n):
    for col in range(1, n+1):
        cell = ws.cell(row=row, column=col)
        if not cell.font or not cell.font.bold: cell.font = bf
        cell.alignment = lw; cell.border = bdr

def widths(ws, wl):
    for i, w in enumerate(wl, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def money(ws, row, col, val_or_formula, bold=False):
    c = ws.cell(row=row, column=col)
    c.value = val_or_formula
    c.font = Font(name='Arial', bold=bold, size=9, color='1F497D' if not bold else '000000')
    c.number_format = NUM; c.alignment = rt; c.border = bdr


# ════════════════════════════════════════════════════════════════════════════
# TAB 1 — READ ME & VALIDATOR
# ════════════════════════════════════════════════════════════════════════════
rm = wb.active
rm.title = 'Read Me & Validator'
rm.sheet_properties.tabColor = '243F60'

sect(rm, 1, 3, 'Lender-Adjusted EBITDA & Debt Capacity Toolkit — LMM PE Financing Diligence Aid')

rm.cell(row=3, column=1, value='Purpose').font = bld
rm.cell(row=3, column=2, value=(
    'Converts buyer-normalized EBITDA into lender-accepted EBITDA by applying evidence-tiered haircut logic to each add-back. '
    'Models debt capacity across leverage scenarios, checks interest and coverage ratios against lender thresholds, '
    'flags covenant headroom risk, and outputs a financing recommendation. '
    'Distinct from seller normalization work — this focuses on what a lender will actually underwrite, not what a buyer claims. '
    'All data anonymized. All formulas visible in the formula bar.'
)).font = bf
rm.merge_cells('B3:C3')
for c in range(1, 4): rm.cell(row=3, column=c).border = bdr
rm.cell(row=3, column=2).alignment = lw

sect(rm, 5, 3, 'Tab Guide — 10 Tabs')
hdr(rm, 6, ['Tab', 'Contents'])
tabs = [
    ('Normalized EBITDA Inputs',      'Buyer-normalized EBITDA starting point: revenue, reported EBITDA, and total add-backs by category'),
    ('Add-Back Haircut Matrix',       '12 named add-backs with buyer amount, lender amount, haircut %, evidence tier, and Accept/Haircut/Reject treatment'),
    ('Lender-Accepted EBITDA Bridge', 'Step-down bridge from buyer EBITDA to Low/Base/High lender EBITDA; rejected and haircut adjustments itemized'),
    ('Debt Capacity Scenarios',       'Debt sizing across 3.0x / 3.5x / 4.0x / 4.5x leverage multiples; senior vs. total debt; equity check'),
    ('Interest & Coverage Checks',    'Interest expense, DSCR, interest coverage, and FCCR calculated across all scenarios'),
    ('Covenant Headroom Flags',       'Threshold-based RED/YELLOW/GREEN flags for leverage, coverage, and headroom deterioration'),
    ('Financing Diligence Ask Tracker','12 structured diligence asks with priority, evidence required, owner, and status'),
    ('Summary Recommendation',        'Auto-recommendation output: financing viable / conditional / not viable; max recommended debt; key conditions'),
    ('Worked Example',                'Project Cedar — anonymized specialty services LMM deal; 3 rejected add-backs; 3 named judgment calls in orange'),
]
for i, (tab, desc) in enumerate(tabs, 7):
    rm.cell(row=i, column=1, value=tab).font = bld
    rm.cell(row=i, column=2, value=desc).font = bf
    rm.merge_cells(f'B{i}:C{i}')
    for c in [1, 2]: rm.cell(row=i, column=c).border = bdr; rm.cell(row=i, column=c).alignment = lw

sect(rm, 17, 3, 'Validator Checklist — 15 Points')
hdr(rm, 18, ['#', 'Check Item', 'Pass?'])
checks = [
    'Normalized EBITDA Inputs tab has reported EBITDA and total buyer add-backs clearly separated',
    'Add-Back Haircut Matrix has at least 12 named add-backs with individual lender treatment (Accept/Haircut/Reject)',
    'Haircut % formula is visible: =(Buyer Amount - Lender Amount) / Buyer Amount',
    'Evidence tier is assigned to every add-back (Tier 1 = audited, Tier 2 = mgmt-represented, Tier 3 = speculative)',
    'Lender-Accepted EBITDA Bridge shows Low/Base/High EBITDA with step-down from buyer EBITDA visible',
    'Debt Capacity tab models at least 4 leverage multiples (3.0x / 3.5x / 4.0x / 4.5x) with senior and total debt',
    'Interest & Coverage tab calculates DSCR, interest coverage ratio, and FCCR for each scenario',
    'All coverage formulas are visible: FCCR = (EBITDA - CapEx - Taxes) / Debt Service; ICR = EBITDA / Interest',
    'Covenant Headroom tab has threshold-based RED/YELLOW/GREEN flag formulas for all 4 key covenants',
    'Any RED covenant flag triggers a warning in the Summary Recommendation',
    'Financing Diligence Ask Tracker has at least 12 structured asks with priority and evidence required',
    'Summary Recommendation resolves to one of: Financing Viable / Conditional / Not Viable',
    'Worked Example (Project Cedar) has all add-backs pre-filled with at least 3 marked REJECT with rationale',
    'Worked Example includes at least 3 named judgment calls in orange-highlighted cells',
    'All data is anonymized — no real company names, lender names, or identifiable figures',
]
for i, chk in enumerate(checks, 1):
    r = 18 + i
    rm.cell(row=r, column=1, value=i).font = bf; rm.cell(row=r, column=1).alignment = ctr
    rm.cell(row=r, column=2, value=chk).font = bf
    rm.cell(row=r, column=3, value='').border = bdr
    for c in range(1, 4): rm.cell(row=r, column=c).border = bdr

widths(rm, [28, 68, 10])


# ════════════════════════════════════════════════════════════════════════════
# TAB 2 — NORMALIZED EBITDA INPUTS
# ════════════════════════════════════════════════════════════════════════════
ni = wb.create_sheet('Normalized EBITDA Inputs')
ni.sheet_properties.tabColor = '2E75B6'

sect(ni, 1, 4, 'Normalized EBITDA Inputs — Buyer Starting Point ($000s)')
ni.cell(row=3, column=1, value='Instructions:').font = bld
ni.cell(row=3, column=2, value='Enter figures in $000s. Blue cells are inputs. These are buyer-represented figures — the Add-Back Haircut Matrix tab applies lender adjustments.').font = bf
ni.merge_cells('B3:D3')
for c in range(1, 5): ni.cell(row=3, column=c).border = bdr
ni.cell(row=3, column=2).alignment = lw

hdr(ni, 5, ['Field', 'Amount ($000s)', 'Period', 'Notes'])
inputs = [
    ('TTM Revenue',                      '',  'TTM',       'Total revenue; enter as reported'),
    ('Reported EBITDA (as-reported)',     '',  'TTM',       'Before any normalization — straight off the P&L'),
    ('Total Buyer Add-Backs (claimed)',   '',  'TTM',       'Sum of all claimed adjustments; must match Add-Back Haircut Matrix total'),
    ('Buyer-Normalized EBITDA (total)',   '',  'TTM',       'Reported EBITDA + Total Buyer Add-Backs — buyer\'s starting claim'),
    ('EBITDA Margin (as-reported)',       '',  'TTM',       '=Reported EBITDA / Revenue — formula: =B6/B5'),
    ('EBITDA Margin (buyer-normalized)', '',  'TTM',       '=Buyer EBITDA / Revenue — formula: =B8/B5'),
    ('CapEx (maintenance estimate)',      '',  'TTM',       'Maintenance CapEx only — used in FCCR calculation'),
    ('Cash Taxes (normalized)',           '',  'TTM',       'Normalized cash tax estimate; use 25-28% effective rate if unknown'),
    ('Required Debt Service (modeled)',   '',  'Annual',    'From Debt Capacity tab; update after sizing'),
    ('LTM D&A',                          '',  'TTM',       'Depreciation & Amortization — for reference; excluded from EBITDA'),
]
for i, (field, val, period, note) in enumerate(inputs, 6):
    r = i
    ni.cell(row=r, column=1, value=field).font = bld
    ni.cell(row=r, column=2, value=val).font = blue; ni.cell(row=r, column=2).fill = inp
    ni.cell(row=r, column=2).number_format = NUM; ni.cell(row=r, column=2).alignment = rt
    ni.cell(row=r, column=3, value=period).font = bf; ni.cell(row=r, column=3).alignment = ctr
    ni.cell(row=r, column=4, value=note).font = grey
    brow(ni, r, 4)

# Add-back category summary
sect(ni, 17, 4, 'Add-Back Category Summary (pulls from Add-Back Haircut Matrix)')
hdr(ni, 18, ['Category', 'Buyer Total ($000s)', 'Lender Accepted ($000s)', 'Net Haircut ($000s)'])
cats = [
    'Compensation Normalization',
    'Non-Recurring Costs',
    'Owner-Related Adjustments',
    'Pro-Forma & Run-Rate',
    'Transaction & Advisory Costs',
    'Other',
]
for i, cat in enumerate(cats, 19):
    r = i
    ni.cell(row=r, column=1, value=cat).font = bf
    for c in range(2, 5):
        ni.cell(row=r, column=c, value='').fill = inp; ni.cell(row=r, column=c).font = blue
        ni.cell(row=r, column=c).number_format = NUM; ni.cell(row=r, column=c).alignment = rt
    brow(ni, r, 4)

tr = 19 + len(cats)
ni.cell(row=tr, column=1, value='TOTAL').font = Font(name='Arial', bold=True, size=10, color='243F60')
for c in range(2, 5):
    ni.cell(row=tr, column=c).value = f'=SUM({get_column_letter(c)}19:{get_column_letter(c)}{tr-1})'
    ni.cell(row=tr, column=c).font = Font(name='Arial', bold=True, size=9)
    ni.cell(row=tr, column=c).number_format = NUM; ni.cell(row=tr, column=c).alignment = rt
    ni.cell(row=tr, column=c).border = dbl
ni.cell(row=tr, column=1).border = dbl

widths(ni, [30, 20, 20, 16, 40])


# ════════════════════════════════════════════════════════════════════════════
# TAB 3 — ADD-BACK HAIRCUT MATRIX
# ════════════════════════════════════════════════════════════════════════════
hm = wb.create_sheet('Add-Back Haircut Matrix')
hm.sheet_properties.tabColor = 'C00000'

sect(hm, 1, 9, 'Add-Back Haircut Matrix — Lender Treatment by Evidence Tier ($000s)')
hm.cell(row=3, column=1, value='Evidence Tiers:').font = bld
hm.cell(row=3, column=2, value='Tier 1 = Audited / third-party verified | Tier 2 = Management-represented, partially documented | Tier 3 = Projected or speculative, no contemporaneous support').font = bf
hm.merge_cells('B3:I3'); hm.cell(row=3, column=2).alignment = lw
for c in range(1, 10): hm.cell(row=3, column=c).border = bdr

hdr(hm, 5, ['#', 'Add-Back Name', 'Category', 'Buyer Claimed\n($000s)', 'Lender Accepted\n($000s)',
             'Haircut %', 'Evidence\nTier', 'Treatment', 'Lender Rationale'])

addbacks = [
    # num, name, category, buyer, lender, tier, treatment, rationale
    ('1',  'Owner Excess Compensation',
     'Compensation Normalization', 650, 550,
     'Tier 1', 'Haircut',
     'Lender accepts replacement salary benchmark ($550K) but not full claimed delta. Owner salary was $1.1M; replacement CEO market rate ~$550K. Partial haircut applied — $100K rejected as above-market benchmark.'),

    ('2',  'One-Time Legal Settlement',
     'Non-Recurring Costs', 420, 420,
     'Tier 1', 'Accept',
     'Settlement is fully documented, paid, and closed. Court records and wire confirmation provided. Tier 1 — lender accepts at full amount.'),

    ('3',  'Related-Party Rent Normalization',
     'Owner-Related Adjustments', 280, 140,
     'Tier 2', 'Haircut',
     '50% haircut applied. Lease is to owner-controlled entity at above-market rent. Market rate lease comps support $140K delta, not $280K. Lender requires arms-length lease or escrow adjustment at close.'),

    ('4',  'Non-Recurring Consulting Fees',
     'Non-Recurring Costs', 190, 190,
     'Tier 1', 'Accept',
     'Invoices, SOWs, and payment records provided. Project scope was one-time system implementation. Lender accepts.'),

    ('5',  'COVID-Period Revenue Shortfall Adjustment',
     'Pro-Forma & Run-Rate', 375, 0,
     'Tier 3', 'Reject',
     'REJECTED. Lender does not underwrite COVID revenue add-backs. Business has had 3 full post-COVID operating years to demonstrate recovery. If revenue has normalized, it shows in TTM results. Prospective adjustments for past disruption have no place in a lender EBITDA base.'),

    ('6',  'Management Fees to Sponsor',
     'Owner-Related Adjustments', 200, 200,
     'Tier 1', 'Accept',
     'Management fees cease at close. Fully documented in management agreement. Lender accepts — this is standard add-back in PE-owned transactions.'),

    ('7',  'Stock-Based Compensation (SBC)',
     'Compensation Normalization', 145, 0,
     'Tier 2', 'Reject',
     'REJECTED. Lender does not add back SBC. It represents real economic cost of employee retention. Even if non-cash, lender covenants typically exclude SBC from EBITDA. Rejecting in full.'),

    ('8',  'Acquisition Integration Costs',
     'Transaction & Advisory Costs', 310, 155,
     'Tier 2', 'Haircut',
     '50% haircut. Integration costs are partially documented but span 2 years — lender treats recurring integration spend as part of operating cost structure, not one-time. Accepts only the year-1 discrete costs with invoice support.'),

    ('9',  'IT System Migration',
     'Non-Recurring Costs', 220, 220,
     'Tier 1', 'Accept',
     'Migration is complete, invoiced, and non-recurring. Tier 1 documentation. Lender accepts.'),

    ('10', 'Pro-Forma Acquisition Revenue (not yet closed)',
     'Pro-Forma & Run-Rate', 480, 0,
     'Tier 3', 'Reject',
     'REJECTED. Target acquisition has not closed. No audited financials provided. Revenue contribution is projection-only. Lender will not underwrite unclosed acquisition synergies in the debt capacity base. Add-back must be removed entirely from lender EBITDA.'),

    ('11', 'Run-Rate Cost Savings (not yet realized)',
     'Pro-Forma & Run-Rate', 265, 80,
     'Tier 3', 'Haircut',
     'Heavy haircut — 70% rejected. Lender gives limited credit only to savings already reflected in trailing 3-month actuals ($80K annualized). Speculative forward savings with no run-rate evidence are excluded. Buyer must demonstrate savings in actuals before lender will underwrite.'),

    ('12', 'One-Time Severance and Restructuring',
     'Non-Recurring Costs', 175, 175,
     'Tier 1', 'Accept',
     'Severance is documented by HR records and board resolution. Restructuring is complete. Non-recurring. Lender accepts.'),
]

for i, (num, name, cat, buyer, lender, tier, treatment, rationale) in enumerate(addbacks, 6):
    r = i
    hm.cell(row=r, column=1, value=num).font = bld; hm.cell(row=r, column=1).alignment = ctr
    hm.cell(row=r, column=2, value=name).font = bld
    hm.cell(row=r, column=3, value=cat).font = bf; hm.cell(row=r, column=3).alignment = ctr
    hm.cell(row=r, column=4, value=buyer).font = blue
    hm.cell(row=r, column=4).number_format = NUM; hm.cell(row=r, column=4).alignment = rt
    hm.cell(row=r, column=5, value=lender)
    hm.cell(row=r, column=5).number_format = NUM; hm.cell(row=r, column=5).alignment = rt
    if treatment == 'Reject':
        hm.cell(row=r, column=5).font = Font(name='Arial', bold=True, size=9, color='C00000')
        hm.cell(row=r, column=5).fill = rf
    elif treatment == 'Haircut':
        hm.cell(row=r, column=5).font = Font(name='Arial', bold=True, size=9, color='7F6000')
        hm.cell(row=r, column=5).fill = yf
    else:
        hm.cell(row=r, column=5).font = Font(name='Arial', bold=True, size=9, color='375623')
        hm.cell(row=r, column=5).fill = gf
    hm.cell(row=r, column=6).value = f'=IF(D{r}=0,0,(D{r}-E{r})/D{r})'
    hm.cell(row=r, column=6).number_format = PCT; hm.cell(row=r, column=6).alignment = ctr
    hm.cell(row=r, column=6).font = blk; hm.cell(row=r, column=6).border = bdr
    hm.cell(row=r, column=7, value=tier).font = grey; hm.cell(row=r, column=7).alignment = ctr
    hm.cell(row=r, column=8, value=treatment).font = (
        red_f if treatment == 'Reject' else ylw_f if treatment == 'Haircut' else grn_f
    )
    hm.cell(row=r, column=8).alignment = ctr
    if treatment == 'Reject': hm.cell(row=r, column=8).fill = rf
    elif treatment == 'Haircut': hm.cell(row=r, column=8).fill = yf
    else: hm.cell(row=r, column=8).fill = gf
    hm.cell(row=r, column=9, value=rationale)
    if 'REJECTED' in rationale:
        hm.cell(row=r, column=9).font = org; hm.cell(row=r, column=9).fill = judg
    else:
        hm.cell(row=r, column=9).font = grey
    brow(hm, r, 9)

# Totals
tr = 6 + len(addbacks)
hm.cell(row=tr, column=2, value='TOTAL').font = Font(name='Arial', bold=True, size=10, color='243F60')
for col in [4, 5]:
    cl = get_column_letter(col)
    hm.cell(row=tr, column=col).value = f'=SUM({cl}6:{cl}{tr-1})'
    hm.cell(row=tr, column=col).font = Font(name='Arial', bold=True, size=10)
    hm.cell(row=tr, column=col).number_format = NUM; hm.cell(row=tr, column=col).alignment = rt
    hm.cell(row=tr, column=col).border = dbl
hm.cell(row=tr, column=6).value = f'=IF(D{tr}=0,0,(D{tr}-E{tr})/D{tr})'
hm.cell(row=tr, column=6).font = Font(name='Arial', bold=True, size=10)
hm.cell(row=tr, column=6).number_format = PCT; hm.cell(row=tr, column=6).alignment = ctr; hm.cell(row=tr, column=6).border = dbl
hm.cell(row=tr, column=2).border = dbl; hm.cell(row=tr, column=1).border = dbl
hm.cell(row=tr, column=7, value='').border = dbl
hm.cell(row=tr, column=8, value='NET HAIRCUT').font = Font(name='Arial', bold=True, size=9); hm.cell(row=tr, column=8).alignment = ctr; hm.cell(row=tr, column=8).border = dbl
hm.cell(row=tr, column=9).value = f'=D{tr}-E{tr}'
hm.cell(row=tr, column=9).font = Font(name='Arial', bold=True, size=10, color='C00000')
hm.cell(row=tr, column=9).number_format = NUM; hm.cell(row=tr, column=9).alignment = rt; hm.cell(row=tr, column=9).border = dbl

# Treatment counts
cr = tr + 2
sect(hm, cr, 4, 'Treatment Summary')
hdr(hm, cr+1, ['Treatment', 'Count', 'Buyer Total ($000s)', 'Lender Accepted ($000s)'])
for i, (trt, col_fill) in enumerate([('Accept', gf), ('Haircut', yf), ('Reject', rf)]):
    r = cr + 2 + i
    hm.cell(row=r, column=1, value=trt).font = bld; hm.cell(row=r, column=1).fill = col_fill
    hm.cell(row=r, column=2).value = f'=COUNTIF(H6:H{tr-1},"{trt}")'
    hm.cell(row=r, column=2).font = Font(name='Arial', bold=True, size=10); hm.cell(row=r, column=2).alignment = ctr
    # Can't easily SUMIF with a range match here so leave as input
    hm.cell(row=r, column=3, value='').fill = inp; hm.cell(row=r, column=3).font = blue
    hm.cell(row=r, column=3).number_format = NUM; hm.cell(row=r, column=3).alignment = rt
    hm.cell(row=r, column=4, value='').fill = inp; hm.cell(row=r, column=4).font = blue
    hm.cell(row=r, column=4).number_format = NUM; hm.cell(row=r, column=4).alignment = rt
    brow(hm, r, 4)

widths(hm, [5, 28, 22, 14, 14, 10, 10, 10, 60])
hm.freeze_panes = 'A6'


# ════════════════════════════════════════════════════════════════════════════
# TAB 4 — LENDER-ACCEPTED EBITDA BRIDGE
# ════════════════════════════════════════════════════════════════════════════
br = wb.create_sheet('Lender-Accepted EBITDA Bridge')
br.sheet_properties.tabColor = '375623'

sect(br, 1, 5, 'Lender-Accepted EBITDA Bridge — Step-Down from Buyer EBITDA ($000s)')
br.cell(row=3, column=1, value='Note:').font = bld
br.cell(row=3, column=2, value='Enter buyer-normalized EBITDA in row 6. The bridge below subtracts rejected and haircut amounts to arrive at Low / Base / High lender EBITDA scenarios. Haircut scenario applies 10% additional conservatism to Tier 2 add-backs for the Low case.').font = bf
br.merge_cells('B3:E3'); br.cell(row=3, column=2).alignment = lw
for c in range(1, 6): br.cell(row=3, column=c).border = bdr

hdr(br, 5, ['Bridge Item', 'Amount ($000s)', 'Low Case', 'Base Case', 'High Case'])

bridge = [
    # item, amount_formula, low, base, high, style_note
    ('Buyer-Normalized EBITDA (starting point)',
     '', '', '', '', 'input'),
    ('Less: Rejected Add-Backs (lender gives $0 credit)',
     '', '', '', '', 'reject'),
    ('Less: Haircut on Tier 2 Add-Backs (low-case, additional 10% off)',
     '', '', '', '', 'haircut_low'),
    ('Less: Haircut on Tier 3 Add-Backs (partially accepted in base/high)',
     '', '', '', '', 'haircut_tier3'),
    ('=  Lender-Accepted EBITDA — Low Case',
     '', '', '', '', 'result_low'),
    ('=  Lender-Accepted EBITDA — Base Case',
     '', '', '', '', 'result_base'),
    ('=  Lender-Accepted EBITDA — High Case',
     '', '', '', '', 'result_high'),
]

labels = [
    ('Buyer-Normalized EBITDA (starting point)',          True,  inp,  'Enter from Normalized EBITDA Inputs tab'),
    ('Less: Fully Rejected Add-Backs',                    False, rf,   'Sum of all REJECT treatment add-backs from Haircut Matrix'),
    ('Less: Additional Tier 2 Haircut (Low case, -10%)',  False, yf,   'Low case applies extra 10% conservatism to Tier 2 add-backs'),
    ('Less: Speculative Run-Rate not accepted (Base/High)',False, yf,   'Tier 3 partially accepted in base; none in low'),
    ('',                                                  False, PatternFill('solid', fgColor='FFFFFF'), ''),
    ('Lender-Accepted EBITDA — LOW Case',                 True,  rf,   'Most conservative — max rejected + tier 2 haircut'),
    ('Lender-Accepted EBITDA — BASE Case',                True,  yf,   'Primary underwriting basis — standard lender view'),
    ('Lender-Accepted EBITDA — HIGH Case',                True,  gf,   'Aggressive lender — accepts more Tier 2 documentation'),
    ('',                                                  False, PatternFill('solid', fgColor='FFFFFF'), ''),
    ('Implied Haircut — Low vs. Buyer EBITDA',            False, PatternFill('solid', fgColor='F2F2F2'), '=IF(B11=0,"",1-B11/B6)'),
    ('Implied Haircut — Base vs. Buyer EBITDA',           False, PatternFill('solid', fgColor='F2F2F2'), '=IF(B12=0,"",1-B12/B6)'),
    ('Implied Haircut — High vs. Buyer EBITDA',           False, PatternFill('solid', fgColor='F2F2F2'), '=IF(B13=0,"",1-B13/B6)'),
]

for i, (label, bold, fill, note) in enumerate(labels, 6):
    r = i
    br.cell(row=r, column=1, value=label).font = Font(name='Arial', bold=bold, size=9, color='243F60' if bold else '000000')
    br.cell(row=r, column=1).border = bdr; br.cell(row=r, column=1).alignment = lw
    for col in range(2, 5):
        c = br.cell(row=r, column=col)
        c.fill = fill
        if 'Haircut — ' in label and note and note.startswith('='):
            c.value = note.replace('B11', f'B{r}').replace('B12', f'B{r}').replace('B13', f'B{r}').replace('B6', 'B6') if col == 2 else ''
            c.font = blk; c.number_format = PCT; c.alignment = ctr
        else:
            c.font = blue if not bold else Font(name='Arial', bold=True, size=10, color='243F60')
            c.number_format = NUM; c.alignment = rt
        c.border = bdr
        if not label: c.value = ''
    br.cell(row=r, column=5, value=note if not note.startswith('=') else '').font = grey; br.cell(row=r, column=5).border = bdr; br.cell(row=r, column=5).alignment = lw

# Mark the three result rows
for r in [11, 12, 13]:
    br.cell(row=r, column=1).fill = PatternFill('solid', fgColor='D9E1F2')

widths(br, [45, 16, 14, 14, 42])


# ════════════════════════════════════════════════════════════════════════════
# TAB 5 — DEBT CAPACITY SCENARIOS
# ════════════════════════════════════════════════════════════════════════════
dc = wb.create_sheet('Debt Capacity Scenarios')
dc.sheet_properties.tabColor = '7030A0'

sect(dc, 1, 7, 'Debt Capacity Scenarios — Leverage Multiples Applied to Lender-Accepted EBITDA ($000s)')
dc.cell(row=3, column=1, value='Note:').font = bld
dc.cell(row=3, column=2, value='Enter Lender-Accepted EBITDA (Base Case) in B5. Debt capacity = EBITDA × leverage multiple. Senior debt cap typically 3.0x–3.5x; total debt 4.0x–4.5x for LMM. Enter acquisition cost in B6 to calculate equity check.').font = bf
dc.merge_cells('B3:G3'); dc.cell(row=3, column=2).alignment = lw
for c in range(1, 8): dc.cell(row=3, column=c).border = bdr

hdr(dc, 5, ['Input', 'Value ($000s)', '', '', '', '', ''])
dc.cell(row=6, column=1, value='Lender-Accepted EBITDA — Base Case').font = bld
dc.cell(row=6, column=2).fill = inp; dc.cell(row=6, column=2).font = blue
dc.cell(row=6, column=2).number_format = NUM; dc.cell(row=6, column=2).alignment = rt; dc.cell(row=6, column=2).border = bdr
dc.cell(row=6, column=1).border = bdr
dc.cell(row=7, column=1, value='Total Acquisition Cost (EV, $000s)').font = bld
dc.cell(row=7, column=2).fill = inp; dc.cell(row=7, column=2).font = blue
dc.cell(row=7, column=2).number_format = NUM; dc.cell(row=7, column=2).alignment = rt; dc.cell(row=7, column=2).border = bdr
dc.cell(row=7, column=1).border = bdr
dc.cell(row=8, column=1, value='Senior Interest Rate (%)').font = bld
dc.cell(row=8, column=2, value=0.085).fill = inp; dc.cell(row=8, column=2).font = blue
dc.cell(row=8, column=2).number_format = PCT; dc.cell(row=8, column=2).alignment = rt; dc.cell(row=8, column=2).border = bdr
dc.cell(row=8, column=1).border = bdr
dc.cell(row=9, column=1, value='Sub/Mezz Interest Rate (%)').font = bld
dc.cell(row=9, column=2, value=0.135).fill = inp; dc.cell(row=9, column=2).font = blue
dc.cell(row=9, column=2).number_format = PCT; dc.cell(row=9, column=2).alignment = rt; dc.cell(row=9, column=2).border = bdr
dc.cell(row=9, column=1).border = bdr

sect(dc, 11, 7, 'Debt Capacity Matrix')
hdr(dc, 12, ['Scenario', 'Leverage Multiple', 'Total Debt ($000s)', 'Senior (3.0x cap)',
             'Sub / Mezz', 'Equity Check ($000s)', 'Equity % of EV'])

scenarios = [
    ('Conservative — Senior Only',    '3.0x', 3.0, True),
    ('Base — Senior Heavy',           '3.5x', 3.5, True),
    ('Base — Full Stack',             '3.5x', 3.5, False),
    ('Aggressive — Senior + Sub',     '4.0x', 4.0, False),
    ('Stretch — Max Leverage',        '4.5x', 4.5, False),
]

for i, (scenario, mult_label, mult, senior_only) in enumerate(scenarios, 13):
    r = i
    dc.cell(row=r, column=1, value=scenario).font = bld
    dc.cell(row=r, column=2, value=mult_label).font = blue; dc.cell(row=r, column=2).alignment = ctr
    # Total debt = EBITDA * multiple
    dc.cell(row=r, column=3).value = f'=B6*{mult}'
    dc.cell(row=r, column=3).font = blk; dc.cell(row=r, column=3).number_format = NUM; dc.cell(row=r, column=3).alignment = rt
    # Senior = min(total debt, 3.0x EBITDA)
    dc.cell(row=r, column=4).value = f'=MIN(C{r},B6*3.0)'
    dc.cell(row=r, column=4).font = blk; dc.cell(row=r, column=4).number_format = NUM; dc.cell(row=r, column=4).alignment = rt
    # Sub = total - senior
    dc.cell(row=r, column=5).value = f'=MAX(0,C{r}-D{r})'
    dc.cell(row=r, column=5).font = blk; dc.cell(row=r, column=5).number_format = NUM; dc.cell(row=r, column=5).alignment = rt
    # Equity check
    dc.cell(row=r, column=6).value = f'=IF(B7=0,"",B7-C{r})'
    dc.cell(row=r, column=6).font = blk; dc.cell(row=r, column=6).number_format = NUM; dc.cell(row=r, column=6).alignment = rt
    # Equity %
    dc.cell(row=r, column=7).value = f'=IF(B7=0,"",F{r}/B7)'
    dc.cell(row=r, column=7).font = blk; dc.cell(row=r, column=7).number_format = PCT; dc.cell(row=r, column=7).alignment = ctr
    brow(dc, r, 7)

# Recommended max
rec_r = 13 + len(scenarios) + 1
dc.cell(row=rec_r, column=1, value='Recommended Max Debt (Base Case)').font = Font(name='Arial', bold=True, size=10, color='243F60')
dc.cell(row=rec_r, column=2, value='3.5x').font = Font(name='Arial', bold=True, size=11, color='243F60'); dc.cell(row=rec_r, column=2).alignment = ctr
dc.cell(row=rec_r, column=3).value = '=B6*3.5'
dc.cell(row=rec_r, column=3).font = Font(name='Arial', bold=True, size=11, color='243F60')
dc.cell(row=rec_r, column=3).number_format = NUM; dc.cell(row=rec_r, column=3).alignment = rt
for c in range(1, 8): dc.cell(row=rec_r, column=c).border = dbl; dc.cell(row=rec_r, column=c).fill = PatternFill('solid', fgColor='D9E1F2')

widths(dc, [30, 16, 18, 16, 14, 18, 14])


# ════════════════════════════════════════════════════════════════════════════
# TAB 6 — INTEREST & COVERAGE CHECKS
# ════════════════════════════════════════════════════════════════════════════
ic = wb.create_sheet('Interest & Coverage Checks')
ic.sheet_properties.tabColor = 'ED7D31'

sect(ic, 1, 7, 'Interest & Coverage Checks — DSCR, ICR, and FCCR Across Debt Scenarios ($000s)')
ic.cell(row=3, column=1, value='Formulas:').font = bld
ic.cell(row=3, column=2, value=(
    'ICR = EBITDA / Interest Expense  |  '
    'DSCR = EBITDA / (Interest + Principal)  |  '
    'FCCR = (EBITDA - CapEx - Cash Taxes) / (Interest + Principal)  |  '
    'Lender minimum thresholds: ICR > 2.5x, DSCR > 1.20x, FCCR > 1.10x'
)).font = bf
ic.merge_cells('B3:G3'); ic.cell(row=3, column=2).alignment = lw
for c in range(1, 8): ic.cell(row=3, column=c).border = bdr

hdr(ic, 5, ['Assumption', 'Value', '', '', '', '', ''])
assumptions = [
    ('Lender-Accepted EBITDA (Base)',   '', 'Pull from Lender-Accepted EBITDA Bridge tab'),
    ('Maintenance CapEx ($000s)',       '', 'Pull from Normalized EBITDA Inputs tab'),
    ('Normalized Cash Taxes ($000s)',   '', 'Pull from Normalized EBITDA Inputs tab'),
    ('Principal Amortization (annual)', '', 'Typically 5%–10% of senior debt per year for LMM term loans'),
]
for i, (field, val, note) in enumerate(assumptions, 6):
    r = i
    ic.cell(row=r, column=1, value=field).font = bld
    ic.cell(row=r, column=2, value=val).fill = inp; ic.cell(row=r, column=2).font = blue
    ic.cell(row=r, column=2).number_format = NUM; ic.cell(row=r, column=2).alignment = rt; ic.cell(row=r, column=2).border = bdr
    ic.cell(row=r, column=1).border = bdr
    ic.merge_cells(f'C{r}:G{r}')
    ic.cell(row=r, column=3, value=note).font = grey; ic.cell(row=r, column=3).border = bdr; ic.cell(row=r, column=3).alignment = lw

sect(ic, 11, 7, 'Coverage Ratio Matrix')
hdr(ic, 12, ['Scenario', 'Total Debt\n($000s)', 'Interest Expense\n($000s)', 'Debt Service\n($000s)',
             'ICR\n(min 2.5x)', 'DSCR\n(min 1.20x)', 'FCCR\n(min 1.10x)'])

scen_labels = [
    ('Conservative — 3.0x',  '=B6*3.0',   0.085),
    ('Base — 3.5x Senior',   '=B6*3.5',   0.085),
    ('Base — 3.5x Full Stack','=B6*3.5',  0.095),
    ('Aggressive — 4.0x',    '=B6*4.0',   0.095),
    ('Stretch — 4.5x',       '=B6*4.5',   0.105),
]

for i, (label, debt_f, rate) in enumerate(scen_labels, 13):
    r = i
    ic.cell(row=r, column=1, value=label).font = bld
    ic.cell(row=r, column=2).value = debt_f
    ic.cell(row=r, column=2).font = blk; ic.cell(row=r, column=2).number_format = NUM; ic.cell(row=r, column=2).alignment = rt
    # Interest = debt * rate
    ic.cell(row=r, column=3).value = f'=B{r}*{rate}'
    ic.cell(row=r, column=3).font = blk; ic.cell(row=r, column=3).number_format = NUM; ic.cell(row=r, column=3).alignment = rt
    # Debt service = interest + principal (B9 * 0.075 default)
    ic.cell(row=r, column=4).value = f'=C{r}+B{r}*0.075'
    ic.cell(row=r, column=4).font = blk; ic.cell(row=r, column=4).number_format = NUM; ic.cell(row=r, column=4).alignment = rt
    # ICR = EBITDA / interest
    ic.cell(row=r, column=5).value = f'=IF(C{r}=0,"",B6/C{r})'
    ic.cell(row=r, column=5).font = blk; ic.cell(row=r, column=5).number_format = MX; ic.cell(row=r, column=5).alignment = ctr
    # DSCR = EBITDA / debt service
    ic.cell(row=r, column=6).value = f'=IF(D{r}=0,"",B6/D{r})'
    ic.cell(row=r, column=6).font = blk; ic.cell(row=r, column=6).number_format = MX; ic.cell(row=r, column=6).alignment = ctr
    # FCCR = (EBITDA - CapEx - Taxes) / debt service
    ic.cell(row=r, column=7).value = f'=IF(D{r}=0,"",(B6-B7-B8)/D{r})'
    ic.cell(row=r, column=7).font = blk; ic.cell(row=r, column=7).number_format = MX; ic.cell(row=r, column=7).alignment = ctr
    brow(ic, r, 7)

# Thresholds row
tr2 = 13 + len(scen_labels)
ic.cell(row=tr2, column=1, value='Lender Minimum Thresholds').font = Font(name='Arial', bold=True, size=9, color='595959')
ic.cell(row=tr2, column=5, value='2.50x').font = Font(name='Arial', bold=True, size=9, color='C00000'); ic.cell(row=tr2, column=5).alignment = ctr
ic.cell(row=tr2, column=6, value='1.20x').font = Font(name='Arial', bold=True, size=9, color='C00000'); ic.cell(row=tr2, column=6).alignment = ctr
ic.cell(row=tr2, column=7, value='1.10x').font = Font(name='Arial', bold=True, size=9, color='C00000'); ic.cell(row=tr2, column=7).alignment = ctr
for c in range(1, 8): ic.cell(row=tr2, column=c).border = bdr; ic.cell(row=tr2, column=c).fill = PatternFill('solid', fgColor='F2F2F2')

# Conditional formatting on coverage columns
for r in range(13, tr2):
    ic.conditional_formatting.add(f'E{r}', CellIsRule(operator='lessThan', formula=['2.5'], fill=rf))
    ic.conditional_formatting.add(f'E{r}', CellIsRule(operator='between', formula=['2.5', '3.0'], fill=yf))
    ic.conditional_formatting.add(f'E{r}', CellIsRule(operator='greaterThan', formula=['3.0'], fill=gf))
    ic.conditional_formatting.add(f'F{r}', CellIsRule(operator='lessThan', formula=['1.2'], fill=rf))
    ic.conditional_formatting.add(f'F{r}', CellIsRule(operator='between', formula=['1.2', '1.4'], fill=yf))
    ic.conditional_formatting.add(f'F{r}', CellIsRule(operator='greaterThan', formula=['1.4'], fill=gf))
    ic.conditional_formatting.add(f'G{r}', CellIsRule(operator='lessThan', formula=['1.1'], fill=rf))
    ic.conditional_formatting.add(f'G{r}', CellIsRule(operator='between', formula=['1.1', '1.25'], fill=yf))
    ic.conditional_formatting.add(f'G{r}', CellIsRule(operator='greaterThan', formula=['1.25'], fill=gf))

widths(ic, [26, 16, 18, 16, 14, 14, 14])


# ════════════════════════════════════════════════════════════════════════════
# TAB 7 — COVENANT HEADROOM FLAGS
# ════════════════════════════════════════════════════════════════════════════
ch = wb.create_sheet('Covenant Headroom Flags')
ch.sheet_properties.tabColor = 'C00000'

sect(ch, 1, 6, 'Covenant Headroom Flags — Threshold-Based RED / YELLOW / GREEN Alerts')
ch.cell(row=3, column=1, value='Logic:').font = bld
ch.cell(row=3, column=2, value='Enter actual or modeled values in column B. Threshold formulas in column D auto-calculate flag status. RED = covenant breach or near-breach risk. YELLOW = within 15% of threshold. GREEN = adequate headroom.').font = bf
ch.merge_cells('B3:F3'); ch.cell(row=3, column=2).alignment = lw
for c in range(1, 7): ch.cell(row=3, column=c).border = bdr

hdr(ch, 5, ['Covenant', 'Modeled Value', 'Lender Threshold', 'Flag', 'Headroom', 'Action Required'])

covenants = [
    ('Net Leverage (Total Debt / EBITDA)',
     '',  '4.5x',  '=IF(B6="","",IF(B6>4.5,"RED — Covenant Breach",IF(B6>3.83,"YELLOW — Within 15% of Limit","GREEN — Adequate Headroom")))',
     '=IF(B6="","",4.5-B6)',
     'If RED: debt structure must be resized or EBITDA base must increase. If YELLOW: model a stress scenario at -10% EBITDA.'),
    ('Senior Leverage (Senior Debt / EBITDA)',
     '',  '3.5x',  '=IF(B7="","",IF(B7>3.5,"RED — Covenant Breach",IF(B7>2.975,"YELLOW — Within 15% of Limit","GREEN — Adequate Headroom")))',
     '=IF(B7="","",3.5-B7)',
     'Senior lenders typically set covenant at 3.0x–3.5x. Breach triggers default. Flag if pro-forma senior leverage exceeds 3.0x.'),
    ('Interest Coverage Ratio (EBITDA / Interest)',
     '',  '2.50x', '=IF(B8="","",IF(B8<2.5,"RED — Below Minimum",IF(B8<2.875,"YELLOW — Within 15% of Threshold","GREEN — Adequate Headroom")))',
     '=IF(B8="","",B8-2.5)',
     'ICR < 2.5x is a common maintenance covenant trigger. Lender will require quarterly testing. YELLOW requires stress testing at +50bps rate scenario.'),
    ('FCCR (EBITDA - CapEx - Taxes) / Debt Service',
     '',  '1.10x', '=IF(B9="","",IF(B9<1.1,"RED — Below Minimum",IF(B9<1.265,"YELLOW — Within 15% of Threshold","GREEN — Adequate Headroom")))',
     '=IF(B9="","",B9-1.1)',
     'FCCR is most common maintenance covenant in senior credit agreements. Lender tests quarterly. RED = breach; cannot proceed at current debt level.'),
    ('DSCR (EBITDA / Total Debt Service)',
     '',  '1.20x', '=IF(B10="","",IF(B10<1.2,"RED — Below Minimum",IF(B10<1.38,"YELLOW — Within 15% of Threshold","GREEN — Adequate Headroom")))',
     '=IF(B10="","",B10-1.2)',
     'DSCR < 1.20x means cash flow does not comfortably cover debt service. Lender will require a cash sweep or reserve account.'),
    ('Fixed Charge Coverage (Broad)',
     '',  '1.05x', '=IF(B11="","",IF(B11<1.05,"RED — Below Minimum",IF(B11<1.2075,"YELLOW — Within 15% of Threshold","GREEN — Adequate Headroom")))',
     '=IF(B11="","",B11-1.05)',
     'Broad FCCR includes rent, lease obligations, and preferred distributions. Used in ABL and unitranche structures. Tighter than standard FCCR.'),
]

for i, (cov, val, threshold, flag_formula, headroom_f, action) in enumerate(covenants, 6):
    r = i
    ch.cell(row=r, column=1, value=cov).font = bld
    ch.cell(row=r, column=2, value=val).fill = inp; ch.cell(row=r, column=2).font = blue
    ch.cell(row=r, column=2).number_format = MX; ch.cell(row=r, column=2).alignment = ctr; ch.cell(row=r, column=2).border = bdr
    ch.cell(row=r, column=3, value=threshold).font = Font(name='Arial', bold=True, size=9, color='C00000'); ch.cell(row=r, column=3).alignment = ctr
    ch.cell(row=r, column=4).value = flag_formula
    ch.cell(row=r, column=4).font = blk; ch.cell(row=r, column=4).alignment = ctr
    ch.cell(row=r, column=5).value = headroom_f
    ch.cell(row=r, column=5).font = blk; ch.cell(row=r, column=5).number_format = MX; ch.cell(row=r, column=5).alignment = ctr
    ch.cell(row=r, column=6, value=action).font = grey
    brow(ch, r, 6)
    ch.conditional_formatting.add(f'D{r}', CellIsRule(operator='beginsWith', formula=['"RED"'],    fill=rf))
    ch.conditional_formatting.add(f'D{r}', CellIsRule(operator='beginsWith', formula=['"YELLOW"'], fill=yf))
    ch.conditional_formatting.add(f'D{r}', CellIsRule(operator='beginsWith', formula=['"GREEN"'],  fill=gf))

# Summary flag counter
fr = 6 + len(covenants) + 1
sect(ch, fr, 6, 'Covenant Flag Summary')
ch.cell(row=fr+1, column=1, value='Active RED Flags').font = bld
ch.cell(row=fr+1, column=2).value = f'=COUNTIF(D6:D{5+len(covenants)},"RED*")'
ch.cell(row=fr+1, column=2).font = Font(name='Arial', bold=True, size=14, color='C00000'); ch.cell(row=fr+1, column=2).alignment = ctr
ch.cell(row=fr+1, column=3, value='Active YELLOW Flags').font = bld
ch.cell(row=fr+1, column=4).value = f'=COUNTIF(D6:D{5+len(covenants)},"YELLOW*")'
ch.cell(row=fr+1, column=4).font = Font(name='Arial', bold=True, size=14, color='7F6000'); ch.cell(row=fr+1, column=4).alignment = ctr
ch.cell(row=fr+1, column=5, value='All GREEN?').font = bld
ch.cell(row=fr+1, column=6).value = f'=IF(AND(B{fr+1}=0,D{fr+1}=0),"YES — No covenant concerns","NO — Review flagged covenants")'
ch.cell(row=fr+1, column=6).font = Font(name='Arial', bold=True, size=10); ch.cell(row=fr+1, column=6).alignment = ctr
for c in range(1, 7): ch.cell(row=fr+1, column=c).border = dbl

widths(ch, [34, 14, 16, 32, 12, 52])
ch.freeze_panes = 'A6'


# ════════════════════════════════════════════════════════════════════════════
# TAB 8 — FINANCING DILIGENCE ASK TRACKER
# ════════════════════════════════════════════════════════════════════════════
fd = wb.create_sheet('Financing Diligence Ask Tracker')
fd.sheet_properties.tabColor = '833C00'

sect(fd, 1, 7, 'Financing Diligence Ask Tracker — Structured Requests for Lender Package')
fd.cell(row=3, column=1, value='Note:').font = bld
fd.cell(row=3, column=2, value='These are the diligence items required before a lender can confirm a credit commitment. Priority 1 items must be resolved before a term sheet can be issued. Priority 2 items required before credit approval. Priority 3 items required before closing.').font = bf
fd.merge_cells('B3:G3'); fd.cell(row=3, column=2).alignment = lw
for c in range(1, 8): fd.cell(row=3, column=c).border = bdr

hdr(fd, 5, ['#', 'Diligence Ask', 'Why It Matters to Lender', 'Evidence Required', 'Priority', 'Owner', 'Status'])

asks = [
    ('1',  'Quality of Earnings report from Big 4 or regional firm',
     'Lender requires independent validation of EBITDA add-backs. Management-prepared QoE is insufficient for credit approval above ~$10M debt.',
     'Final QoE report with addback schedule and auditor sign-off', '1 — Pre-Term Sheet', 'Sponsor / Sell-side'),
    ('2',  'Audited financial statements (3 years)',
     'Lender underwrites to audited GAAP financials. Review-level statements accepted only at smaller deal sizes (<$15M debt). Compilation = reject.',
     'Signed audit opinions + financial statements for 3 full fiscal years', '1 — Pre-Term Sheet', 'Sell-side / Target CFO'),
    ('3',  'Normalized EBITDA bridge with add-back support package',
     'Lender must review documentation for every claimed add-back. Undocumented add-backs are rejected. Tier 2 evidence = haircut.',
     'Line-by-line addback schedule with invoices, board minutes, or contracts for each item', '1 — Pre-Term Sheet', 'Sell-side / QoE firm'),
    ('4',  'Customer concentration analysis (top 10 by revenue)',
     'Lender assesses revenue durability. Top customer >25% may trigger covenant or collateral requirement. >40% = structural concern.',
     'Customer revenue breakout for TTM and 2 prior years; contract status for top 5', '1 — Pre-Term Sheet', 'Target management'),
    ('5',  'Balance sheet and working capital detail (AR aging, inventory, AP)',
     'Lender uses AR aging to assess collateral quality (for ABL) and to normalize working capital peg. Overdue AR impairs borrowing base.',
     'AR aging report as of deal date; inventory detail; AP aging', '1 — Pre-Term Sheet', 'Target CFO'),
    ('6',  'Debt schedule and all existing lien documentation',
     'All existing debt must be repaid or assumed at close. Hidden liens impair collateral. UCC lien search required.',
     'Full debt schedule; copies of all credit agreements; UCC lien search', '1 — Pre-Term Sheet', 'Legal'),
    ('7',  'Management equity rollover and retention package',
     'Lender views management retention as credit support. All-cash management exit with no retention plan is a yellow flag.',
     'Executed or term-sheeted rollover agreements; retention plan summary', '2 — Pre-Approval', 'Sponsor / Legal'),
    ('8',  'Environmental site assessment (Phase I)',
     'Environmental liability impairs collateral and creates contingent claims. Required for any real property collateral.',
     'Phase I ESA from qualified firm; Phase II if Phase I identifies RECs', '2 — Pre-Approval', 'Environmental counsel'),
    ('9',  'Insurance certificates and coverage summary',
     'Lender requires named insured status on key policies. Gaps in coverage (esp. D&O, E&O, property) can delay closing.',
     'Current insurance binders; lender named as additional insured on property and casualty', '2 — Pre-Approval', 'Insurance broker'),
    ('10', 'Legal diligence — material contracts, litigation, IP',
     'Material adverse change provisions. Undisclosed litigation or customer contract change-of-control provisions can invalidate the transaction.',
     'Material contracts list; litigation disclosure; change-of-control provisions in top customer agreements', '2 — Pre-Approval', 'Legal'),
    ('11', 'Lender financial model with 3-year projections',
     'Lender builds independent model. Sponsor projections are reviewed but lender stresses independently. Required for credit committee.',
     'Sponsor model in Excel with fully unlocked assumptions; historical vs. plan variance explanation', '2 — Pre-Approval', 'Sponsor'),
    ('12', 'Field exam / borrowing base certificate (if ABL)',
     'ABL lenders require a field exam to verify accounts receivable and inventory eligibility. Determines the actual borrowing base.',
     'Field exam completed by lender-approved auditor; AR and inventory eligibility analysis', '3 — Pre-Closing', 'Lender / Collateral auditor'),
]

for i, (num, ask, why, evidence, priority, owner) in enumerate(asks, 6):
    r = i
    fd.cell(row=r, column=1, value=num).font = bld; fd.cell(row=r, column=1).alignment = ctr
    fd.cell(row=r, column=2, value=ask).font = bld
    fd.cell(row=r, column=3, value=why).font = bf
    fd.cell(row=r, column=4, value=evidence).font = grey
    p_fill = rf if '1' in priority else yf if '2' in priority else gf
    fd.cell(row=r, column=5, value=priority).font = Font(name='Arial', bold=True, size=8); fd.cell(row=r, column=5).fill = p_fill; fd.cell(row=r, column=5).alignment = ctr
    fd.cell(row=r, column=6, value=owner).font = bf; fd.cell(row=r, column=6).alignment = ctr
    fd.cell(row=r, column=7, value='Open').font = bf; fd.cell(row=r, column=7).alignment = ctr
    brow(fd, r, 7)

widths(fd, [5, 30, 40, 38, 18, 22, 10])
fd.freeze_panes = 'A6'


# ════════════════════════════════════════════════════════════════════════════
# TAB 9 — SUMMARY RECOMMENDATION
# ════════════════════════════════════════════════════════════════════════════
sr = wb.create_sheet('Summary Recommendation')
sr.sheet_properties.tabColor = '002060'

sect(sr, 1, 5, 'Summary Recommendation — Lender-Adjusted EBITDA & Financing Viability Output')

hdr(sr, 3, ['Field', 'Value', 'Source', '', ''])
summary_fields = [
    ('Deal Code',                          '',   'Manual entry'),
    ('Buyer-Normalized EBITDA ($000s)',     '',   'Normalized EBITDA Inputs tab'),
    ('Lender-Accepted EBITDA — Base ($000s)','', 'Lender-Accepted EBITDA Bridge tab'),
    ('Total Buyer Add-Backs ($000s)',       '',   'Add-Back Haircut Matrix, total buyer row'),
    ('Total Lender Haircut ($000s)',        '',   'Add-Back Haircut Matrix, net haircut row'),
    ('Haircut as % of Buyer EBITDA',        '',   '=Haircut / Buyer EBITDA — formula visible'),
    ('Recommended Max Debt — Base ($000s)', '',   'Debt Capacity Scenarios — 3.5x base case'),
    ('Active RED Covenant Flags (#)',       '',   'Covenant Headroom Flags tab — enter count'),
    ('Active YELLOW Covenant Flags (#)',    '',   'Covenant Headroom Flags tab — enter count'),
    ('Open Priority 1 Diligence Items (#)', '',   'Financing Diligence Ask Tracker — count open P1 items'),
    ('Data Confidence (High/Med/Low)',      '',   'High = QoE + audited financials in hand; Med = QoE in process; Low = management-only'),
]

for i, (field, val, source) in enumerate(summary_fields, 4):
    r = i
    sr.cell(row=r, column=1, value=field).font = bld
    sr.cell(row=r, column=2, value=val).fill = inp; sr.cell(row=r, column=2).font = blue
    sr.cell(row=r, column=2).number_format = NUM if '$' in field or '#' in field else (PCT if '%' in field else '@')
    sr.cell(row=r, column=2).alignment = ctr; sr.cell(row=r, column=2).border = bdr
    sr.merge_cells(f'C{r}:E{r}')
    sr.cell(row=r, column=3, value=source).font = grey; sr.cell(row=r, column=3).border = bdr; sr.cell(row=r, column=3).alignment = lw
    sr.cell(row=r, column=1).border = bdr

# Recommendation formula
rec_r = 4 + len(summary_fields) + 1
sect(sr, rec_r, 5, 'Financing Recommendation', fill=PatternFill('solid', fgColor='243F60'))
sr.cell(row=rec_r, column=1).font = Font(name='Arial', bold=True, size=11, color='FFFFFF')

sr.cell(row=rec_r+1, column=1, value='RECOMMENDATION').font = Font(name='Arial', bold=True, size=11, color='243F60')
sr.merge_cells(f'B{rec_r+1}:E{rec_r+1}')
sr.cell(row=rec_r+1, column=2).value = (
    f'=IF(B11>0,"FINANCING NOT VIABLE — RESOLVE RED COVENANT FLAGS FIRST",'
    f'IF(B14="Low","CONDITIONAL — LOW DATA CONFIDENCE: QoE and audited financials required before lender engagement",'
    f'IF(B10>2,"CONDITIONAL — OPEN PRIORITY 1 DILIGENCE ITEMS MUST BE RESOLVED",'
    f'IF(B9>=4,"FINANCING VIABLE — BASE CASE SUPPORTABLE AT 3.5x LENDER EBITDA",'
    f'IF(B9>=3,"CONDITIONAL — MARGINAL COVERAGE; REDUCE DEBT TO 3.0x OR IMPROVE EBITDA BASE",'
    f'"FINANCING NOT VIABLE — COVERAGE RATIOS BELOW LENDER MINIMUMS")))))'
)
sr.cell(row=rec_r+1, column=2).font = Font(name='Arial', bold=True, size=12)
sr.cell(row=rec_r+1, column=2).alignment = ctr
for c in range(1, 3): sr.cell(row=rec_r+1, column=c).border = dbl

sr.cell(row=rec_r+2, column=1, value='Key Conditions (if any):').font = bld
sr.merge_cells(f'B{rec_r+2}:E{rec_r+2}')
sr.cell(row=rec_r+2, column=2, value='').fill = inp; sr.cell(row=rec_r+2, column=2).font = bf; sr.cell(row=rec_r+2, column=2).alignment = lw
for c in range(1, 3): sr.cell(row=rec_r+2, column=c).border = bdr

# Top 3 financing risks
sr.cell(row=rec_r+4, column=1, value='Top 3 Financing Risks').font = Font(name='Arial', bold=True, size=10, color='243F60')
for c in range(1, 6): sr.cell(row=rec_r+4, column=c).border = bdr; sr.cell(row=rec_r+4, column=c).fill = sfill
hdr(sr, rec_r+5, ['#', 'Risk', 'Impact on Financing', 'Mitigation', ''])
for i in range(1, 4):
    r = rec_r + 5 + i
    sr.cell(row=r, column=1, value=i).font = bld; sr.cell(row=r, column=1).alignment = ctr
    for c in range(2, 5): sr.cell(row=r, column=c).fill = inp; sr.cell(row=r, column=c).font = blue
    brow(sr, r, 5)

# Max debt summary
mr = rec_r + 10
sect(sr, mr, 5, 'Recommended Debt Structure')
hdr(sr, mr+1, ['Tranche', 'Amount ($000s)', 'Rate', 'Leverage (x EBITDA)', 'Notes'])
tranches = [
    ('Senior Term Loan (3.0x)',      '', '8.5%',  '3.0x', 'First-lien; standard for LMM senior'),
    ('Revolver (unfunded at close)', '', 'SOFR+',  '—',    'Typically 0.5x–1.0x EBITDA; unfunded at close'),
    ('Sub / Mezz (0.5x)',            '', '13.0%',  '0.5x', 'Second-lien or subordinated note; increases total to 3.5x'),
    ('Total Debt',                   '', '',        '3.5x', 'Base case maximum recommended debt stack'),
]
for i, (tranche, amt, rate, lev, note) in enumerate(tranches, mr+2):
    r = i
    sr.cell(row=r, column=1, value=tranche).font = bld
    sr.cell(row=r, column=2, value=amt).fill = inp; sr.cell(row=r, column=2).font = blue
    sr.cell(row=r, column=2).number_format = NUM; sr.cell(row=r, column=2).alignment = rt
    sr.cell(row=r, column=3, value=rate).font = bf; sr.cell(row=r, column=3).alignment = ctr
    sr.cell(row=r, column=4, value=lev).font = bf; sr.cell(row=r, column=4).alignment = ctr
    sr.cell(row=r, column=5, value=note).font = grey
    brow(sr, r, 5)

widths(sr, [32, 20, 30, 12, 12])


# ════════════════════════════════════════════════════════════════════════════
# TAB 10 — WORKED EXAMPLE (Project Cedar)
# ════════════════════════════════════════════════════════════════════════════
we = wb.create_sheet('Worked Example')
we.sheet_properties.tabColor = '548235'

sect(we, 1, 7, 'Worked Example — Project Cedar (Anonymized LMM Specialty Services Deal)')
we.cell(row=3, column=1, value='Note:').font = bld
we.cell(row=3, column=2, value=(
    'All names, geographies, and financial figures are fully anonymized. '
    'Project Cedar is a composite example. Judgment calls are highlighted in orange. '
    'Three add-backs are REJECTED — rationale visible in column I. '
    'All formulas are visible and inspectable in the formula bar.'
)).font = bf
we.merge_cells('B3:G3'); we.cell(row=3, column=2).alignment = lw
for c in range(1, 8): we.cell(row=3, column=c).border = bdr

# Deal facts
sect(we, 5, 7, 'Section 1 — Deal Facts')
hdr(we, 6, ['Field', 'Value', '', '', '', '', ''])
cedar_facts = [
    ('Deal Code',                         'Project Cedar'),
    ('Sector',                            'Specialty Services — B2B Outsourced Workforce Solutions'),
    ('TTM Revenue',                       '$22.4M'),
    ('Reported EBITDA (as-reported)',      '$2.9M'),
    ('Total Buyer Add-Backs (claimed)',    '$1.93M'),
    ('Buyer-Normalized EBITDA',           '$4.83M'),
    ('Buyer EBITDA Margin',               '21.6%'),
    ('Asking Price (EV)',                  '~$26M–$28M (6.5x–7.0x buyer EBITDA guidance from banker)'),
    ('Transaction Type',                   'Full buyout — founder retiring'),
    ('Process Stage',                      'CIM received; first-round bids due in 18 days'),
]
for i, (field, val) in enumerate(cedar_facts, 7):
    r = i
    we.cell(row=r, column=1, value=field).font = bld
    we.cell(row=r, column=2, value=val).font = blue; we.cell(row=r, column=2).fill = inp
    we.merge_cells(f'B{r}:G{r}')
    for c in [1, 2]: we.cell(row=r, column=c).border = bdr; we.cell(row=r, column=c).alignment = lw

# Add-back haircut detail
ab_r = 7 + len(cedar_facts) + 1
sect(we, ab_r, 9, 'Section 2 — Add-Back Haircut Analysis (Project Cedar)')
hdr(we, ab_r+1, ['#', 'Add-Back', 'Category', 'Buyer ($000s)', 'Lender ($000s)', 'Haircut %', 'Tier', 'Treatment', 'Judgment / Rationale'])

cedar_abs = [
    ('1', 'Founder excess compensation',         'Comp Normalization', 380, 260, 'Tier 1', 'Haircut',
     'JUDGMENT #1: Buyer claimed full $380K delta vs. CEO market replacement. Lender applies $260K — based on median CEO comp benchmark for $22M specialty services firm. The remaining $120K is rejected because the buyer used a below-market benchmark ($180K replacement CEO salary) that no credible recruiting firm would support. Lender uses $640K market replacement, yielding a $380K - $120K = $260K accepted add-back.'),
    ('2', 'One-time legal and regulatory defense', 'Non-Recurring Costs', 185, 185, 'Tier 1', 'Accept',
     'Fully documented — legal invoices, matter closure letter, and insurance reimbursement records provided. Non-recurring. Lender accepts.'),
    ('3', 'COVID-era revenue normalization',       'Pro-Forma & Run-Rate', 420, 0, 'Tier 3', 'Reject',
     'REJECTED. Lender will not underwrite a COVID add-back in 2026. The business has had 3 full post-COVID operating years. If revenue has recovered, it is already in the TTM results. Accepting this add-back would double-count a normalization that is either already embedded in actuals or represents a structural decline the seller is attempting to paper over.'),
    ('4', 'Related-party office lease (above market)', 'Owner-Related', 210, 105, 'Tier 2', 'Haircut',
     'Lease is to a founder-controlled LLC. Market comps support $105K annual savings vs. the current lease; buyer claimed $210K. 50% haircut — lender accepts documented market rate delta only. Lender requires lease termination and arms-length replacement lease at close as a closing condition.'),
    ('5', 'Non-recurring recruiting and onboarding system cost', 'Non-Recurring Costs', 140, 140, 'Tier 1', 'Accept',
     'System is live and implementation complete. Invoice and project scope documentation provided. Lender accepts.'),
    ('6', 'Pro-forma revenue from contract signed post-period end', 'Pro-Forma & Run-Rate', 315, 0, 'Tier 3', 'Reject',
     'REJECTED. Contract was signed 6 weeks after TTM period end. No trailing revenue history. Lender will not underwrite a contract that has not generated a single billing cycle of actual revenue. This is projection, not performance. Buyer must exclude from lender EBITDA base entirely.'),
    ('7', 'Management fees to prior sponsor',         'Owner-Related', 120, 120, 'Tier 1', 'Accept',
     'Management fee agreement is documented. Fees cease at close. Standard PE add-back. Lender accepts.'),
    ('8', 'IT infrastructure consolidation (one-time)', 'Non-Recurring Costs', 95, 95, 'Tier 1', 'Accept',
     'Migration complete, invoiced, non-recurring. Lender accepts.'),
    ('9', 'Run-rate savings from headcount reduction (not yet in actuals)', 'Pro-Forma & Run-Rate', 65, 20, 'Tier 3', 'Haircut',
     'JUDGMENT #2: 70% haircut. Buyer projects $65K annualized savings from a reduction-in-force completed 8 weeks ago. Lender gives credit only for the 8 weeks of actual savings reflected in TTM results ($20K annualized run-rate from actuals). The remaining $45K is forward projection with no trailing evidence. Lender standard: run-rate savings must appear in at least 2 months of actual P&L before being credited at full annualized value.'),
    ('10', 'One-time acquisition advisory fee',       'Transaction Costs', 0, 0, 'Tier 1', 'Accept',
     'Not applicable for Project Cedar — no prior acquisition. Row included for completeness.'),
    ('11', 'Excess D&O insurance (above market premium)', 'Non-Recurring Costs', 0, 0, 'Tier 2', 'Accept',
     'Not applicable for Project Cedar. Included as placeholder.'),
    ('12', 'Non-cash stock compensation (SBC)',        'Comp Normalization', 0, 0, 'Tier 2', 'Reject',
     'JUDGMENT #3: No SBC claimed by buyer for Project Cedar — founder-owned business, no equity compensation plan. However, lender note: if any SBC is introduced post-close as part of a management incentive plan, it will be EXCLUDED from lender EBITDA in all future covenant calculations. Lender covenant package should explicitly define EBITDA to exclude SBC. This is a structural negotiating point to confirm before credit documentation.'),
]

for i, (num, name, cat, buyer, lender, tier, treatment, rationale) in enumerate(cedar_abs, ab_r+2):
    r = i
    we.cell(row=r, column=1, value=num).font = bld; we.cell(row=r, column=1).alignment = ctr
    we.cell(row=r, column=2, value=name).font = bld
    we.cell(row=r, column=3, value=cat).font = bf; we.cell(row=r, column=3).alignment = ctr
    we.cell(row=r, column=4, value=buyer).font = blue; we.cell(row=r, column=4).number_format = NUM; we.cell(row=r, column=4).alignment = rt
    we.cell(row=r, column=5, value=lender)
    we.cell(row=r, column=5).number_format = NUM; we.cell(row=r, column=5).alignment = rt
    if treatment == 'Reject':
        we.cell(row=r, column=5).font = Font(name='Arial', bold=True, size=9, color='C00000'); we.cell(row=r, column=5).fill = rf
    elif treatment == 'Haircut':
        we.cell(row=r, column=5).font = Font(name='Arial', bold=True, size=9, color='7F6000'); we.cell(row=r, column=5).fill = yf
    else:
        we.cell(row=r, column=5).font = Font(name='Arial', bold=True, size=9, color='375623'); we.cell(row=r, column=5).fill = gf
    we.cell(row=r, column=6).value = f'=IF(D{r}=0,0,(D{r}-E{r})/D{r})'
    we.cell(row=r, column=6).font = blk; we.cell(row=r, column=6).number_format = PCT; we.cell(row=r, column=6).alignment = ctr; we.cell(row=r, column=6).border = bdr
    we.cell(row=r, column=7, value=tier).font = grey; we.cell(row=r, column=7).alignment = ctr
    we.cell(row=r, column=8, value=treatment).font = (
        red_f if treatment == 'Reject' else ylw_f if treatment == 'Haircut' else grn_f
    )
    if treatment == 'Reject': we.cell(row=r, column=8).fill = rf
    elif treatment == 'Haircut': we.cell(row=r, column=8).fill = yf
    else: we.cell(row=r, column=8).fill = gf
    we.cell(row=r, column=8).alignment = ctr
    we.cell(row=r, column=9, value=rationale)
    if 'JUDGMENT' in rationale or 'REJECTED' in rationale:
        we.cell(row=r, column=9).font = org; we.cell(row=r, column=9).fill = judg
    else:
        we.cell(row=r, column=9).font = grey
    brow(we, r, 9)

# Totals
tot_r = ab_r + 2 + len(cedar_abs)
we.cell(row=tot_r, column=2, value='TOTAL').font = Font(name='Arial', bold=True, size=10, color='243F60')
for col in [4, 5]:
    cl = get_column_letter(col)
    we.cell(row=tot_r, column=col).value = f'=SUM({cl}{ab_r+2}:{cl}{tot_r-1})'
    we.cell(row=tot_r, column=col).font = Font(name='Arial', bold=True, size=10)
    we.cell(row=tot_r, column=col).number_format = NUM; we.cell(row=tot_r, column=col).alignment = rt; we.cell(row=tot_r, column=col).border = dbl
we.cell(row=tot_r, column=6).value = f'=IF(D{tot_r}=0,0,(D{tot_r}-E{tot_r})/D{tot_r})'
we.cell(row=tot_r, column=6).font = Font(name='Arial', bold=True, size=10)
we.cell(row=tot_r, column=6).number_format = PCT; we.cell(row=tot_r, column=6).alignment = ctr; we.cell(row=tot_r, column=6).border = dbl
for c in [1, 2, 7, 8]: we.cell(row=tot_r, column=c).border = dbl

# EBITDA Bridge summary
br2 = tot_r + 2
sect(we, br2, 7, 'Section 3 — Lender-Accepted EBITDA Bridge (Project Cedar)')
hdr(we, br2+1, ['Line', 'Amount ($000s)', 'Formula', '', '', '', ''])
bridge_lines = [
    ('Buyer-Normalized EBITDA',                   4830, '=$2,900 reported + $1,930 buyer add-backs'),
    ('Less: Rejected Add-Backs (COVID + post-period contract)', -735, f'=-(420+315)'),
    ('Less: Haircut on Tier 2/3 add-backs (partial credits)', -220, f'=$380-$260 founder comp haircut + $210-$105 rent haircut + $65-$20 run-rate haircut = $120+$105+$45'),
    ('= Lender-Accepted EBITDA — Base Case',       3875, f'=4,830 - 735 - 220'),
    ('Lender EBITDA as % of Buyer EBITDA',         '',   f'=3,875 / 4,830 = 80.2% — 19.8% effective haircut'),
    ('Implied Lender Multiple at $27M EV Midpoint','',   f'=$27,000 / $3,875 = 6.97x — vs. 5.6x buyer-claimed multiple'),
]
for i, (line, amt, note) in enumerate(bridge_lines, br2+2):
    r = i
    we.cell(row=r, column=1, value=line).font = bld if '=' in line or 'Implied' in line or 'Lender EBITDA' in line else bf
    if isinstance(amt, int):
        we.cell(row=r, column=2, value=amt).font = Font(name='Arial', bold=True, size=10, color='243F60' if amt > 0 else 'C00000')
        we.cell(row=r, column=2).number_format = NUM; we.cell(row=r, column=2).alignment = rt
    we.merge_cells(f'C{r}:G{r}')
    we.cell(row=r, column=3, value=note).font = grey; we.cell(row=r, column=3).alignment = lw
    for c in range(1, 4): we.cell(row=r, column=c).border = bdr

# Debt capacity and coverage summary
dc2 = br2 + 2 + len(bridge_lines) + 1
sect(we, dc2, 7, 'Section 4 — Debt Capacity & Coverage (Project Cedar, Base Case $3,875K EBITDA)')
hdr(we, dc2+1, ['Scenario', 'Multiple', 'Total Debt ($000s)', 'Interest ($000s)', 'DSCR', 'FCCR', 'Flag'])

cedar_scenarios = [
    ('3.0x Senior Only',    3.0, 11625, 988,   '=11625/329',   '=(3875-400-485)/1317', 'GREEN'),
    ('3.5x Base',           3.5, 13563, 1153,  '=13563/329',   '=(3875-400-485)/1482', 'YELLOW'),
    ('4.0x Aggressive',     4.0, 15500, 1473,  '=15500/329',   '=(3875-400-485)/1861', 'RED'),
]

for i, (scen, mult, debt, interest, dscr_f, fccr_f, flag) in enumerate(cedar_scenarios, dc2+2):
    r = i
    we.cell(row=r, column=1, value=scen).font = bld
    we.cell(row=r, column=2, value=f'{mult}x').font = blue; we.cell(row=r, column=2).alignment = ctr
    we.cell(row=r, column=3, value=debt).font = blk; we.cell(row=r, column=3).number_format = NUM; we.cell(row=r, column=3).alignment = rt
    we.cell(row=r, column=4, value=interest).font = blk; we.cell(row=r, column=4).number_format = NUM; we.cell(row=r, column=4).alignment = rt
    we.cell(row=r, column=5).value = round(3875/(interest + debt*0.075), 2)
    we.cell(row=r, column=5).font = blk; we.cell(row=r, column=5).number_format = MX; we.cell(row=r, column=5).alignment = ctr
    we.cell(row=r, column=6).value = round((3875-400-485)/(interest + debt*0.075), 2)
    we.cell(row=r, column=6).font = blk; we.cell(row=r, column=6).number_format = MX; we.cell(row=r, column=6).alignment = ctr
    we.cell(row=r, column=7, value=flag)
    if flag == 'GREEN': we.cell(row=r, column=7).font = grn_f; we.cell(row=r, column=7).fill = gf
    elif flag == 'YELLOW': we.cell(row=r, column=7).font = ylw_f; we.cell(row=r, column=7).fill = yf
    else: we.cell(row=r, column=7).font = red_f; we.cell(row=r, column=7).fill = rf
    we.cell(row=r, column=7).alignment = ctr
    brow(we, r, 7)

# Final output
out_r = dc2 + 2 + len(cedar_scenarios) + 1
sect(we, out_r, 7, 'Section 5 — Decision Output (Project Cedar)')
we.cell(row=out_r+1, column=1, value='FINANCING RECOMMENDATION').font = Font(name='Arial', bold=True, size=11, color='243F60')
we.merge_cells(f'B{out_r+1}:G{out_r+1}')
we.cell(row=out_r+1, column=2, value='CONDITIONAL — FINANCING VIABLE AT 3.0x–3.5x LENDER EBITDA WITH CONDITIONS').font = Font(name='Arial', bold=True, size=13)
we.cell(row=out_r+1, column=2).alignment = ctr; we.cell(row=out_r+1, column=2).fill = yf
for c in range(1, 3): we.cell(row=out_r+1, column=c).border = dbl

conditions = [
    ('Condition 1:', 'Exclude COVID add-back ($420K) and post-period contract ($315K) from all lender EBITDA representations. Buyer model must be recut to $3,875K base before lender engagement.'),
    ('Condition 2:', 'Related-party lease must be terminated at close and replaced with arms-length lease. Closing condition required in credit agreement.'),
    ('Condition 3:', 'QoE report required before lender term sheet. Management-prepared financials alone are insufficient for debt above $10M. Engage QoE firm immediately — 3-week timeline is tight for first-round bids.'),
    ('Max Recommended Debt:', '$13,563K (3.5x × $3,875K lender EBITDA). Senior-only preferred given coverage headroom; sub/mezz optional only if FCCR can be demonstrated above 1.15x post-conditions.'),
]
for i, (label, text) in enumerate(conditions, out_r+2):
    r = i
    we.cell(row=r, column=1, value=label).font = bld
    we.merge_cells(f'B{r}:G{r}')
    we.cell(row=r, column=2, value=text).font = bf; we.cell(row=r, column=2).alignment = lw
    for c in range(1, 3): we.cell(row=r, column=c).border = bdr

widths(we, [34, 16, 8, 8, 14, 14, 10, 8, 60])
we.freeze_panes = 'A6'


# ════════════════════════════════════════════════════════════════════════════
# SAVE
# ════════════════════════════════════════════════════════════════════════════
out_path = 'C:/Users/PrestonArnold/Documents/1. Delete Later/lender-ebitda-toolkit/Lender_EBITDA_Debt_Capacity.xlsx'
wb.save(out_path)
print(f'Saved: {out_path}')
