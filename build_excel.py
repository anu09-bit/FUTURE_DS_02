import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabel
import warnings
warnings.filterwarnings('ignore')

# Load data
df           = pd.read_csv('/home/claude/raw_data.csv', parse_dates=['signup_date','churn_date'])
plan_df      = pd.read_csv('/home/claude/plan_summary.csv')
region_df    = pd.read_csv('/home/claude/region_summary.csv')
reason_df    = pd.read_csv('/home/claude/reason_df.csv')
cohorts      = pd.read_csv('/home/claude/cohorts.csv')
monthly_churn= pd.read_csv('/home/claude/monthly_churn.csv')
nps_df       = pd.read_csv('/home/claude/nps_churn.csv')

# ── COLORS ───────────────────────────────────────────────────────────────────
C_DARK_BLUE  = "1B2A4A"
C_MED_BLUE   = "2D5BE3"
C_LIGHT_BLUE = "D6E4FF"
C_ACCENT     = "E8523A"  # orange-red for churn
C_GREEN      = "2ECC71"
C_YELLOW     = "F9C74F"
C_LIGHT_GRAY = "F5F6FA"
C_MID_GRAY   = "D0D3DC"
C_WHITE      = "FFFFFF"
C_TEXT_DARK  = "1A1A2E"
C_TEXT_LIGHT = "6B7280"

def thin_border(sides='all'):
    t = Side(style='thin', color='D0D3DC')
    n = Side(style=None)
    if sides == 'all':
        return Border(left=t, right=t, top=t, bottom=t)
    b = Border(
        left=t if 'l' in sides else n,
        right=t if 'r' in sides else n,
        top=t if 't' in sides else n,
        bottom=t if 'b' in sides else n,
    )
    return b

def hdr(ws, row, col, val, bg=C_DARK_BLUE, fg=C_WHITE, bold=True, sz=11, wrap=False, center=True):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, color=fg, size=sz)
    c.fill = PatternFill('solid', fgColor=bg)
    c.alignment = Alignment(horizontal='center' if center else 'left',
                             vertical='center', wrap_text=wrap)
    c.border = thin_border()
    return c

def cell(ws, row, col, val, fmt=None, bg=None, bold=False, fg=C_TEXT_DARK, center=False, border=True):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, color=fg, size=10)
    if bg:
        c.fill = PatternFill('solid', fgColor=bg)
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(horizontal='center' if center else 'left',
                             vertical='center', indent=0 if center else 1)
    if border:
        c.border = thin_border()
    return c

def section_title(ws, row, col, text, span=8):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name='Arial', bold=True, color=C_DARK_BLUE, size=12)
    c.fill = PatternFill('solid', fgColor=C_LIGHT_BLUE)
    c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws.merge_cells(start_row=row, start_column=col,
                   end_row=row, end_column=col+span-1)
    ws.row_dimensions[row].height = 24
    return c

wb = Workbook()

# ════════════════════════════════════════════════════════════════════════════
# SHEET 1: EXECUTIVE DASHBOARD
# ════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "📊 Executive Dashboard"
ws1.sheet_view.showGridLines = False
ws1.column_dimensions['A'].width = 2

# Set column widths
for col, w in zip('BCDEFGHIJKLMNO', [18,14,14,14,14,2,18,14,14,14,14,2,4,4]):
    ws1.column_dimensions[col].width = w

# ── TITLE BANNER ─────────────────────────────────────────────────────────────
ws1.row_dimensions[1].height = 8
ws1.row_dimensions[2].height = 50
ws1.row_dimensions[3].height = 24
ws1.row_dimensions[4].height = 8

title_cell = ws1.cell(row=2, column=2, value="Customer Retention & Churn Analysis")
title_cell.font = Font(name='Arial', bold=True, color=C_WHITE, size=22)
title_cell.fill = PatternFill('solid', fgColor=C_DARK_BLUE)
title_cell.alignment = Alignment(horizontal='left', vertical='center', indent=2)
ws1.merge_cells('B2:N2')

sub_cell = ws1.cell(row=3, column=2, value="SaaS Subscription Analytics  |  Jan 2023 – Dec 2024  |  500 Customers")
sub_cell.font = Font(name='Arial', color=C_WHITE, size=11)
sub_cell.fill = PatternFill('solid', fgColor=C_MED_BLUE)
sub_cell.alignment = Alignment(horizontal='left', vertical='center', indent=2)
ws1.merge_cells('B3:N3')

# ── KPI CARDS (row 5-10) ──────────────────────────────────────────────────
ws1.row_dimensions[5].height = 8
ws1.row_dimensions[6].height = 20
ws1.row_dimensions[7].height = 36
ws1.row_dimensions[8].height = 22
ws1.row_dimensions[9].height = 18
ws1.row_dimensions[10].height = 8

kpis = [
    ("B","E", "OVERALL CHURN RATE",    "22.8%",    "114 of 500 customers",  C_ACCENT),
    ("F","F", None, None, None, None),
    ("G","J", "ACTIVE MRR",            "$57,364",  "386 paying customers",    C_MED_BLUE),
    ("K","K", None, None, None, None),
]
kpi_data = [
    ("B","E", "OVERALL CHURN RATE",    "22.8%",    "114 churned / 500 total",   C_ACCENT),
    ("G","J", "ACTIVE MRR",            "$57,364",  "386 active customers",         C_MED_BLUE),
    ("B","E", "MRR LOST TO CHURN",     "$7,746",   "Monthly revenue at risk",      "C0392B"),
    ("G","J", "AVG CUSTOMER LTV",      "$1,421",    "Across all customers",         "16A085"),
]

# Row 1 of cards
for cols, label, val, sub, color in [
    (("B","E"), "OVERALL CHURN RATE",  "22.8%",     "114 churned / 500 total",  C_ACCENT),
    (("G","J"), "ACTIVE MRR",          "$57,364",   "386 active customers",       C_MED_BLUE),
]:
    sc, ec = cols
    sc_i = ord(sc)-64; ec_i = ord(ec)-64
    for r in [6,7,8,9,10]:
        for c in range(sc_i, ec_i+1):
            ws1.cell(row=r, column=c).fill = PatternFill('solid', fgColor=color)
    lbl = ws1.cell(row=6, column=sc_i, value=label)
    lbl.font = Font(name='Arial', bold=True, color=C_WHITE, size=9)
    lbl.fill = PatternFill('solid', fgColor=color)
    lbl.alignment = Alignment(horizontal='left', vertical='center', indent=2)
    ws1.merge_cells(start_row=6, start_column=sc_i, end_row=6, end_column=ec_i)
    v = ws1.cell(row=7, column=sc_i, value=val)
    v.font = Font(name='Arial', bold=True, color=C_WHITE, size=28)
    v.fill = PatternFill('solid', fgColor=color)
    v.alignment = Alignment(horizontal='left', vertical='center', indent=2)
    ws1.merge_cells(start_row=7, start_column=sc_i, end_row=8, end_column=ec_i)
    s = ws1.cell(row=9, column=sc_i, value=sub)
    s.font = Font(name='Arial', color=C_WHITE, size=9)
    s.fill = PatternFill('solid', fgColor=color)
    s.alignment = Alignment(horizontal='left', vertical='center', indent=2)
    ws1.merge_cells(start_row=9, start_column=sc_i, end_row=9, end_column=ec_i)

# Row 2 of cards (rows 11-16)
ws1.row_dimensions[11].height = 8
ws1.row_dimensions[12].height = 20
ws1.row_dimensions[13].height = 36
ws1.row_dimensions[14].height = 22
ws1.row_dimensions[15].height = 18
ws1.row_dimensions[16].height = 8

for cols, label, val, sub, color in [
    (("B","E"), "MRR LOST TO CHURN",   "$7,746",    "Monthly revenue at risk",     "C0392B"),
    (("G","J"), "AVG CUSTOMER LTV",    "$1,421",     "Based on lifetime spend",      "1A6B3A"),
]:
    sc, ec = cols
    sc_i = ord(sc)-64; ec_i = ord(ec)-64
    for r in [12,13,14,15,16]:
        for c in range(sc_i, ec_i+1):
            ws1.cell(row=r, column=c).fill = PatternFill('solid', fgColor=color)
    lbl = ws1.cell(row=12, column=sc_i, value=label)
    lbl.font = Font(name='Arial', bold=True, color=C_WHITE, size=9)
    lbl.fill = PatternFill('solid', fgColor=color)
    lbl.alignment = Alignment(horizontal='left', vertical='center', indent=2)
    ws1.merge_cells(start_row=12, start_column=sc_i, end_row=12, end_column=ec_i)
    v = ws1.cell(row=13, column=sc_i, value=val)
    v.font = Font(name='Arial', bold=True, color=C_WHITE, size=28)
    v.fill = PatternFill('solid', fgColor=color)
    v.alignment = Alignment(horizontal='left', vertical='center', indent=2)
    ws1.merge_cells(start_row=13, start_column=sc_i, end_row=14, end_column=ec_i)
    s = ws1.cell(row=15, column=sc_i, value=sub)
    s.font = Font(name='Arial', color=C_WHITE, size=9)
    s.fill = PatternFill('solid', fgColor=color)
    s.alignment = Alignment(horizontal='left', vertical='center', indent=2)
    ws1.merge_cells(start_row=15, start_column=sc_i, end_row=15, end_column=ec_i)

# ── CHURN BY PLAN TABLE (rows 18-26) ─────────────────────────────────────────
ws1.row_dimensions[17].height = 12

section_title(ws1, 18, 2, "🔍  Churn Rate by Subscription Plan", span=5)
ws1.row_dimensions[18].height = 26

plan_headers = ["Plan", "Customers", "Churned", "Churn Rate", "Avg LTV ($)"]
for i, h in enumerate(plan_headers, 2):
    hdr(ws1, 19, i, h, bg=C_DARK_BLUE)

plan_colors = {"Starter": C_ACCENT, "Growth": C_YELLOW, "Pro": C_MED_BLUE, "Enterprise": C_GREEN}
plan_order = ['Starter','Growth','Pro','Enterprise']
plan_df['plan'] = pd.Categorical(plan_df['plan'], plan_order, ordered=True)
plan_df = plan_df.sort_values('plan').reset_index(drop=True)

for r_off, (_, row) in enumerate(plan_df.iterrows(), 20):
    bg = C_LIGHT_GRAY if r_off % 2 == 0 else C_WHITE
    cell(ws1, r_off, 2, row['plan'], bg=bg, bold=True,
         fg=plan_colors.get(row['plan'], C_TEXT_DARK))
    cell(ws1, r_off, 3, int(row['Total']), fmt='#,##0', bg=bg, center=True)
    cell(ws1, r_off, 4, int(row['Churned']), fmt='#,##0', bg=bg, center=True)
    # Churn rate with color coding
    cr = row['Churn_Rate']
    cr_bg = "FFD5D0" if cr > 0.30 else ("FFF3CD" if cr > 0.15 else "D5F5E3")
    c = ws1.cell(row=r_off, column=5, value=cr)
    c.number_format = '0.0%'
    c.font = Font(name='Arial', bold=True, size=10,
                  color="C0392B" if cr > 0.30 else ("B7791F" if cr > 0.15 else "1A6B3A"))
    c.fill = PatternFill('solid', fgColor=cr_bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = thin_border()
    cell(ws1, r_off, 6, row['Avg_LTV'], fmt='$#,##0', bg=bg, center=True)

# Totals row
tr = len(plan_df) + 20
bg = C_LIGHT_BLUE
cell(ws1, tr, 2, "TOTAL", bg=C_DARK_BLUE, bold=True, fg=C_WHITE, center=True)
cell(ws1, tr, 3, int(plan_df['Total'].sum()), fmt='#,##0', bg=C_DARK_BLUE, bold=True, fg=C_WHITE, center=True)
cell(ws1, tr, 4, int(plan_df['Churned'].sum()), fmt='#,##0', bg=C_DARK_BLUE, bold=True, fg=C_WHITE, center=True)
c = ws1.cell(row=tr, column=5, value=plan_df['Churned'].sum()/plan_df['Total'].sum())
c.number_format = '0.0%'; c.font = Font(name='Arial', bold=True, color=C_WHITE, size=10)
c.fill = PatternFill('solid', fgColor=C_DARK_BLUE)
c.alignment = Alignment(horizontal='center', vertical='center')
c.border = thin_border()
cell(ws1, tr, 6, df['lifetime_value'].mean(), fmt='$#,##0', bg=C_DARK_BLUE, bold=True, fg=C_WHITE, center=True)

# ── CHURN REASONS TABLE (rows 18-26, right side) ──────────────────────────────
section_title(ws1, 18, 8, "❌  Primary Churn Reasons", span=5)
reason_headers = ["Reason", "Customers", "% of Churned"]
for i, h in enumerate(reason_headers, 8):
    hdr(ws1, 19, i, h, bg=C_DARK_BLUE)

for r_off, (_, row) in enumerate(reason_df.iterrows(), 20):
    bg = C_LIGHT_GRAY if r_off % 2 == 0 else C_WHITE
    cell(ws1, r_off, 8, row['churn_reason'], bg=bg)
    cell(ws1, r_off, 9, int(row['Count']), fmt='#,##0', bg=bg, center=True)
    c = ws1.cell(row=r_off, column=10, value=row['Pct'])
    c.number_format = '0.0%'
    c.font = Font(name='Arial', size=10)
    c.fill = PatternFill('solid', fgColor=bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = thin_border()

# ── ENGAGEMENT COMPARISON (after plan table) ──────────────────────────────────
eng_start = tr + 2
ws1.row_dimensions[eng_start].height = 26
section_title(ws1, eng_start, 2, "📈  Engagement: Active vs Churned Customers", span=5)
eng_headers = ["Metric", "Active Customers", "Churned Customers", "Difference"]
for i, h in enumerate(eng_headers, 2):
    hdr(ws1, eng_start+1, i, h, bg="2C3E50")

active_row  = nps_df[nps_df['churned']==0].iloc[0]
churned_row = nps_df[nps_df['churned']==1].iloc[0]
eng_rows = [
    ("Avg NPS Score",           active_row['Avg_NPS'],   churned_row['Avg_NPS'],   None, '0.0'),
    ("Avg Logins / Month",      active_row['Avg_Logins'], churned_row['Avg_Logins'], None, '0.0'),
    ("Avg Support Tickets",     active_row['Avg_Tickets'], churned_row['Avg_Tickets'], None, '0.0'),
]
for r_off, (metric, act, churn, _, fmt) in enumerate(eng_rows, eng_start+2):
    bg = C_LIGHT_GRAY if r_off % 2 == 0 else C_WHITE
    cell(ws1, r_off, 2, metric, bg=bg, bold=True)
    c = ws1.cell(row=r_off, column=3, value=act)
    c.number_format = fmt; c.fill = PatternFill('solid', fgColor="D5F5E3")
    c.font = Font(name='Arial', bold=True, color="1A6B3A", size=10)
    c.alignment = Alignment(horizontal='center'); c.border = thin_border()
    c2 = ws1.cell(row=r_off, column=4, value=churn)
    c2.number_format = fmt; c2.fill = PatternFill('solid', fgColor="FFD5D0")
    c2.font = Font(name='Arial', bold=True, color="C0392B", size=10)
    c2.alignment = Alignment(horizontal='center'); c2.border = thin_border()
    diff = act - churn
    c3 = ws1.cell(row=r_off, column=5, value=diff)
    c3.number_format = ('+' if diff >= 0 else '') + fmt
    c3.fill = PatternFill('solid', fgColor="D5F5E3" if diff > 0 else "FFD5D0")
    c3.font = Font(name='Arial', bold=True,
                   color="1A6B3A" if diff > 0 else "C0392B", size=10)
    c3.alignment = Alignment(horizontal='center'); c3.border = thin_border()

print("Sheet 1 done.")

# ════════════════════════════════════════════════════════════════════════════
# SHEET 2: RAW CUSTOMER DATA
# ════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("📋 Customer Data")
ws2.sheet_view.showGridLines = False
ws2.column_dimensions['A'].width = 2

cols2 = ['customer_id','signup_date','churn_date','plan','region',
         'acquisition_source','churned','churn_reason',
         'monthly_fee','lifetime_value','lifetime_months',
         'support_tickets','avg_logins_per_month','nps_score']
nice = ['Customer ID','Signup Date','Churn Date','Plan','Region',
        'Acq. Source','Churned','Churn Reason',
        'Monthly Fee ($)','Lifetime Value ($)','Lifetime (Mo.)',
        'Support Tickets','Avg Logins/Mo','NPS Score']

for col_i, (col, nm) in enumerate(zip(cols2, nice), 2):
    ws2.column_dimensions[get_column_letter(col_i)].width = 16
    hdr(ws2, 1, col_i, nm, bg=C_DARK_BLUE)

ws2.row_dimensions[1].height = 28
ws2.freeze_panes = 'C2'

for r_i, (_, row) in enumerate(df[cols2].iterrows(), 2):
    bg = C_WHITE if r_i % 2 == 0 else C_LIGHT_GRAY
    for c_i, col in enumerate(cols2, 2):
        val = row[col]
        if pd.isna(val): val = ""
        fmt = None
        if col == 'monthly_fee': fmt = '$#,##0'
        elif col == 'lifetime_value': fmt = '$#,##0.00'
        elif col == 'signup_date' or col == 'churn_date':
            if val != "": fmt = 'YYYY-MM-DD'
        cell(ws2, r_i, c_i, val, fmt=fmt, bg=bg, center=(c_i > 3),
             fg=("C0392B" if col == 'churned' and val == 1 else
                 "1A6B3A" if col == 'churned' and val == 0 else C_TEXT_DARK))

print("Sheet 2 done.")

# ════════════════════════════════════════════════════════════════════════════
# SHEET 3: COHORT ANALYSIS
# ════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("🔄 Cohort Analysis")
ws3.sheet_view.showGridLines = False
ws3.column_dimensions['A'].width = 2

# Title
t = ws3.cell(row=2, column=2, value="Monthly Cohort Retention Analysis")
t.font = Font(name='Arial', bold=True, color=C_WHITE, size=18)
t.fill = PatternFill('solid', fgColor=C_DARK_BLUE)
t.alignment = Alignment(horizontal='left', vertical='center', indent=2)
ws3.merge_cells('B2:L2')
ws3.row_dimensions[2].height = 44

# Cohort table
section_title(ws3, 4, 2, "📅  Cohort Retention by Signup Month", span=10)
ws3.row_dimensions[4].height = 26

coh_heads = ["Signup Month", "Cohort Size", "Still Active", "Retention Rate",
             "Churned", "Churn Rate", "MRR Retained ($)", "Notes"]
for i, h in enumerate(coh_heads, 2):
    ws3.column_dimensions[get_column_letter(i)].width = 16
    hdr(ws3, 5, i, h, bg="2C3E50")

for r_off, (_, row) in enumerate(cohorts.iterrows(), 6):
    bg = C_LIGHT_GRAY if r_off % 2 == 0 else C_WHITE
    ret = row['retention_rate']
    churn_r = 1 - ret

    cell(ws3, r_off, 2, row['signup_month'], bg=bg, bold=True)
    cell(ws3, r_off, 3, int(row['cohort_size']), fmt='#,##0', bg=bg, center=True)
    cell(ws3, r_off, 4, int(row['retained']), fmt='#,##0', bg=bg, center=True)

    # Color-coded retention
    ret_bg = "D5F5E3" if ret >= 0.80 else ("FFF3CD" if ret >= 0.65 else "FFD5D0")
    ret_fg = "1A6B3A" if ret >= 0.80 else ("B7791F" if ret >= 0.65 else "C0392B")
    c = ws3.cell(row=r_off, column=5, value=ret)
    c.number_format = '0.0%'; c.fill = PatternFill('solid', fgColor=ret_bg)
    c.font = Font(name='Arial', bold=True, color=ret_fg, size=10)
    c.alignment = Alignment(horizontal='center'); c.border = thin_border()

    cell(ws3, r_off, 6, int(row['cohort_size'] - row['retained']), fmt='#,##0', bg=bg, center=True)

    chb = "FFD5D0" if churn_r >= 0.35 else ("FFF3CD" if churn_r >= 0.20 else "D5F5E3")
    chf = "C0392B" if churn_r >= 0.35 else ("B7791F" if churn_r >= 0.20 else "1A6B3A")
    c2 = ws3.cell(row=r_off, column=7, value=churn_r)
    c2.number_format = '0.0%'; c2.fill = PatternFill('solid', fgColor=chb)
    c2.font = Font(name='Arial', bold=True, color=chf, size=10)
    c2.alignment = Alignment(horizontal='center'); c2.border = thin_border()

    # Estimated retained MRR (avg $111 per customer)
    avg_mrr = 57364 / 386
    est_mrr = round(row['retained'] * avg_mrr, 0)
    cell(ws3, r_off, 8, est_mrr, fmt='$#,##0', bg=bg, center=True)
    note = "⬆ High retention" if ret >= 0.80 else ("⚠ Monitor" if ret >= 0.65 else "🔴 At risk")
    cell(ws3, r_off, 9, note, bg=bg)

# Cohort Line Chart
chart3 = LineChart()
chart3.title = "Cohort Retention Rate by Signup Month"
chart3.style = 10
chart3.y_axis.title = "Retention Rate"
chart3.x_axis.title = "Signup Month"
chart3.y_axis.numFmt = '0%'
chart3.height = 12
chart3.width = 22

last_row = 6 + len(cohorts) - 1
ret_data = Reference(ws3, min_col=5, min_row=5, max_row=last_row)
cats     = Reference(ws3, min_col=2, min_row=6, max_row=last_row)
chart3.add_data(ret_data, titles_from_data=True)
chart3.set_categories(cats)
chart3.series[0].graphicalProperties.line.solidFill = C_MED_BLUE
chart3.series[0].graphicalProperties.line.width = 20000
ws3.add_chart(chart3, "B" + str(last_row + 3))

print("Sheet 3 done.")

# ════════════════════════════════════════════════════════════════════════════
# SHEET 4: PLAN & REGION BREAKDOWN
# ════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("📦 Plan & Region Analysis")
ws4.sheet_view.showGridLines = False
ws4.column_dimensions['A'].width = 2

t4 = ws4.cell(row=2, column=2, value="Subscription Plan & Regional Churn Analysis")
t4.font = Font(name='Arial', bold=True, color=C_WHITE, size=18)
t4.fill = PatternFill('solid', fgColor=C_DARK_BLUE)
t4.alignment = Alignment(horizontal='left', vertical='center', indent=2)
ws4.merge_cells('B2:M2')
ws4.row_dimensions[2].height = 44

# Plan detail
section_title(ws4, 4, 2, "📦  Subscription Plan Performance", span=7)
ws4.row_dimensions[4].height = 26
ph = ["Plan","Customers","Churned","Churn Rate","Active MRR ($)","Avg LTV ($)","Avg Lifetime (Mo.)"]
for i, h in enumerate(ph, 2):
    ws4.column_dimensions[get_column_letter(i)].width = 17
    hdr(ws4, 5, i, h, bg=C_DARK_BLUE)

plan_colors2 = {"Starter": "FFD5D0", "Growth": "FFF3CD", "Pro": C_LIGHT_BLUE, "Enterprise": "D5F5E3"}
for r_off, (_, row) in enumerate(plan_df.iterrows(), 6):
    bg = plan_colors2.get(row['plan'], C_WHITE)
    cell(ws4, r_off, 2, row['plan'], bg=bg, bold=True)
    cell(ws4, r_off, 3, int(row['Total']), fmt='#,##0', bg=bg, center=True)
    cell(ws4, r_off, 4, int(row['Churned']), fmt='#,##0', bg=bg, center=True)
    c = ws4.cell(row=r_off, column=5, value=row['Churn_Rate'])
    c.number_format = '0.0%'; c.fill = PatternFill('solid', fgColor=bg)
    c.font = Font(name='Arial', bold=True, color=C_TEXT_DARK, size=10)
    c.alignment = Alignment(horizontal='center'); c.border = thin_border()
    cell(ws4, r_off, 6, row['Active_MRR'], fmt='$#,##0', bg=bg, center=True)
    cell(ws4, r_off, 7, row['Avg_LTV'], fmt='$#,##0', bg=bg, center=True)
    cell(ws4, r_off, 8, row['Avg_LTM'], fmt='0.0', bg=bg, center=True)

# Plan bar chart
chart4 = BarChart()
chart4.type = "col"
chart4.title = "Churn Rate by Plan"
chart4.style = 10
chart4.y_axis.numFmt = '0%'
chart4.y_axis.title = "Churn Rate"
chart4.height = 12; chart4.width = 18
pr_end = 6 + len(plan_df) - 1
cr_data = Reference(ws4, min_col=5, min_row=5, max_row=pr_end)
cats4   = Reference(ws4, min_col=2, min_row=6, max_row=pr_end)
chart4.add_data(cr_data, titles_from_data=True)
chart4.set_categories(cats4)
ws4.add_chart(chart4, "B" + str(pr_end + 3))

# Region section
rg_start = pr_end + 3
section_title(ws4, rg_start, 2, "🌍  Regional Churn Analysis", span=5)
ws4.row_dimensions[rg_start].height = 26
rh = ["Region", "Customers", "Churned", "Churn Rate", "Avg LTV ($)"]
for i, h in enumerate(rh, 2):
    hdr(ws4, rg_start+1, i, h, bg="2C3E50")

for r_off, (_, row) in enumerate(region_df.iterrows(), rg_start+2):
    bg = C_LIGHT_GRAY if r_off % 2 == 0 else C_WHITE
    cell(ws4, r_off, 2, row['region'], bg=bg, bold=True)
    cell(ws4, r_off, 3, int(row['Total']), fmt='#,##0', bg=bg, center=True)
    cell(ws4, r_off, 4, int(row['Churned']), fmt='#,##0', bg=bg, center=True)
    c = ws4.cell(row=r_off, column=5, value=row['Churn_Rate'])
    c.number_format = '0.0%'; c.fill = PatternFill('solid', fgColor=bg)
    c.font = Font(name='Arial', size=10); c.alignment = Alignment(horizontal='center')
    c.border = thin_border()
    cell(ws4, r_off, 6, row['Avg_LTV'], fmt='$#,##0', bg=bg, center=True)

print("Sheet 4 done.")

# ════════════════════════════════════════════════════════════════════════════
# SHEET 5: MONTHLY CHURN TREND
# ════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("📉 Monthly Trends")
ws5.sheet_view.showGridLines = False
ws5.column_dimensions['A'].width = 2

t5 = ws5.cell(row=2, column=2, value="Monthly Churn Trends & MRR Impact")
t5.font = Font(name='Arial', bold=True, color=C_WHITE, size=18)
t5.fill = PatternFill('solid', fgColor=C_DARK_BLUE)
t5.alignment = Alignment(horizontal='left', vertical='center', indent=2)
ws5.merge_cells('B2:J2')
ws5.row_dimensions[2].height = 44

section_title(ws5, 4, 2, "📅  Month-by-Month Churn & Lost MRR", span=5)
ws5.row_dimensions[4].height = 26

mh = ["Month", "Customers Churned", "MRR Lost ($)", "Cumulative Churned", "Cumulative MRR Lost ($)"]
for i, h in enumerate(mh, 2):
    ws5.column_dimensions[get_column_letter(i)].width = 20
    hdr(ws5, 5, i, h, bg=C_DARK_BLUE)

cumulative_churned = 0
cumulative_mrr = 0
for r_off, (_, row) in enumerate(monthly_churn.iterrows(), 6):
    bg = C_LIGHT_GRAY if r_off % 2 == 0 else C_WHITE
    cumulative_churned += row['Churned']
    cumulative_mrr += row['Lost_MRR']
    cell(ws5, r_off, 2, row['churn_month'], bg=bg, bold=True)
    cell(ws5, r_off, 3, int(row['Churned']), fmt='#,##0', bg=bg, center=True)
    cell(ws5, r_off, 4, row['Lost_MRR'], fmt='$#,##0', bg=bg, center=True)
    cell(ws5, r_off, 5, int(cumulative_churned), fmt='#,##0', bg=bg, center=True)
    cell(ws5, r_off, 6, cumulative_mrr, fmt='$#,##0', bg=bg, center=True)

# Trend chart - churned per month
mc_end = 6 + len(monthly_churn) - 1
chart5 = LineChart()
chart5.title = "Monthly Churn Volume"
chart5.style = 10
chart5.y_axis.title = "Customers Churned"
chart5.height = 14; chart5.width = 24
churn_data5 = Reference(ws5, min_col=3, min_row=5, max_row=mc_end)
cats5 = Reference(ws5, min_col=2, min_row=6, max_row=mc_end)
chart5.add_data(churn_data5, titles_from_data=True)
chart5.set_categories(cats5)
chart5.series[0].graphicalProperties.line.solidFill = C_ACCENT
chart5.series[0].graphicalProperties.line.width = 22000
ws5.add_chart(chart5, "B" + str(mc_end + 3))

print("Sheet 5 done.")

# ════════════════════════════════════════════════════════════════════════════
# SHEET 6: RECOMMENDATIONS
# ════════════════════════════════════════════════════════════════════════════
ws6 = wb.create_sheet("💡 Recommendations")
ws6.sheet_view.showGridLines = False
ws6.column_dimensions['A'].width = 2
for col in 'BCDEFGH':
    ws6.column_dimensions[col].width = 22

t6 = ws6.cell(row=2, column=2, value="Strategic Retention Recommendations")
t6.font = Font(name='Arial', bold=True, color=C_WHITE, size=18)
t6.fill = PatternFill('solid', fgColor=C_DARK_BLUE)
t6.alignment = Alignment(horizontal='left', vertical='center', indent=2)
ws6.merge_cells('B2:H2')
ws6.row_dimensions[2].height = 44

sub6 = ws6.cell(row=3, column=2,
    value="Based on analysis of 500 customers | Jan 2023 – Dec 2024")
sub6.font = Font(name='Arial', color=C_WHITE, size=11)
sub6.fill = PatternFill('solid', fgColor=C_MED_BLUE)
sub6.alignment = Alignment(horizontal='left', vertical='center', indent=2)
ws6.merge_cells('B3:H3')
ws6.row_dimensions[3].height = 24

recommendations = [
    ("🔴 CRITICAL – Price Sensitivity (23% of churn)",
     "Price too high is the #1 churn reason. Introduce annual discount plans, "
     "usage-based pricing tiers, or startup discount programs to reduce price-driven churn.",
     "Offer 20% annual plan discount; introduce a Lite plan at $15/mo",
     "HIGH", "Q3 2025", "Reduce price-churn by ~30%"),
    ("🟠 HIGH – Feature Gaps (21.9% of churn)",
     "Lack of features drives over 1 in 5 churns. Accelerate the product roadmap for "
     "the most-requested features, especially on Starter and Growth tiers.",
     "Monthly product polls; prioritize top 3 feature requests per quarter",
     "HIGH", "Q3 2025", "Reduce feature-churn by ~25%"),
    ("🟠 HIGH – Competitive Displacement (21.2% of churn)",
     "Switched to competitor is nearly as common. Launch win-back campaigns and competitive "
     "battle cards. Consider a loyalty discount for at-risk long-tenured customers.",
     "Competitive analysis every 6 months; retain-at-risk discount (10% off, 3 months)",
     "MEDIUM", "Q4 2025", "Recover 15% of competitor-lost accounts"),
    ("🟡 MEDIUM – Low Engagement Early Warning",
     "Churned customers averaged 8 logins/month vs. 18 for active. Build automated "
     "triggers to re-engage low-login customers before month 3.",
     "Set <10 logins/month alert; trigger in-app tour + CSM outreach at day 45",
     "HIGH", "Q3 2025", "Reduce early churn (< 3 mo) by 20%"),
    ("🟡 MEDIUM – Starter Plan Retention (34% churn)",
     "Starter has 3× the churn of Enterprise. Invest in better onboarding, "
     "interactive tutorials, and a 30-day success check-in from CSM.",
     "30-day onboarding journey email sequence; free 1-on-1 setup call for new Starters",
     "MEDIUM", "Q4 2025", "Reduce Starter churn from 34% to 25%"),
    ("🟢 MAINTAIN – Enterprise Expansion",
     "Enterprise churn is only 4.8% and LTV averages $6,086. Expand Enterprise "
     "outreach via Account-Based Marketing and white-glove onboarding.",
     "Dedicated CSM for Enterprise; quarterly business reviews; custom integrations",
     "LOW", "Q3 2025", "Grow Enterprise base by 25% YoY"),
]

rhead_start = 5
section_title(ws6, rhead_start, 2, "🎯  Action Plan & Recommendations", span=7)
ws6.row_dimensions[rhead_start].height = 26

rh6 = ["Priority & Finding", "Insight", "Recommended Action", "Impact", "Timeline", "Expected Outcome"]
for i, h in enumerate(rh6, 2):
    hdr(ws6, rhead_start+1, i, h, bg="2C3E50")

row_heights = [60, 60, 60, 60, 60, 60]
priority_colors = {"HIGH": "FFD5D0", "MEDIUM": "FFF3CD", "LOW": "D5F5E3"}
priority_fg     = {"HIGH": "C0392B", "MEDIUM": "B7791F", "LOW": "1A6B3A"}

for r_off, (title, insight, action, impact, timeline, outcome) in enumerate(recommendations, rhead_start+2):
    ws6.row_dimensions[r_off].height = 55
    bg = C_LIGHT_GRAY if r_off % 2 == 0 else C_WHITE
    imp_bg = priority_colors.get(impact, C_WHITE)
    imp_fg = priority_fg.get(impact, C_TEXT_DARK)

    def wc(col_i, val, bold=False, fg=C_TEXT_DARK, ibg=None):
        c = ws6.cell(row=r_off, column=col_i, value=val)
        c.font = Font(name='Arial', bold=bold, color=fg, size=10)
        c.fill = PatternFill('solid', fgColor=ibg or bg)
        c.alignment = Alignment(horizontal='left', vertical='center',
                                 wrap_text=True, indent=1)
        c.border = thin_border()
        return c

    wc(2, title, bold=True, fg=C_DARK_BLUE)
    wc(3, insight)
    wc(4, action)
    c = ws6.cell(row=r_off, column=5, value=impact)
    c.font = Font(name='Arial', bold=True, color=imp_fg, size=10)
    c.fill = PatternFill('solid', fgColor=imp_bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = thin_border()
    wc(6, timeline)
    wc(7, outcome, fg="1A6B3A")

# Footer note
fn_row = rhead_start + 2 + len(recommendations) + 1
ws6.row_dimensions[fn_row].height = 40
fn = ws6.cell(row=fn_row, column=2,
    value="📌  Note: This analysis is based on synthetic but representative SaaS subscription data. "
          "Recommendations should be validated against actual product usage data and customer interviews.")
fn.font = Font(name='Arial', italic=True, color=C_TEXT_LIGHT, size=9)
fn.fill = PatternFill('solid', fgColor=C_LIGHT_GRAY)
fn.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1)
ws6.merge_cells(start_row=fn_row, start_column=2, end_row=fn_row, end_column=8)

print("Sheet 6 done. Saving...")

# ── SAVE ──────────────────────────────────────────────────────────────────────
out_path = '/home/claude/Customer_Churn_Analysis.xlsx'
wb.save(out_path)
print(f"Saved: {out_path}")
