# Builds the public sample of the HR headcount dashboard: workbook/hr-headcount-dashboard.xlsx + sample-data/*.csv.
# Everything is invented: the company (Riverbend Electronics Pte Ltd), every person, ID, date and target.
# The workbook works like the real one in a simplified form: paste the department sheets and the IDL list as they come,
# and every view (Weekly report, Headcount by role, Pending onboard, Checks) updates with formulas.
# Usage: python build/make_workbook.py      (needs openpyxl)
import csv, datetime as dt, json, random
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

random.seed(42)
ROOT = Path(__file__).resolve().parent.parent
D = dt.date
REPORT = D(2026, 12, 7)                      # Monday; "last week" = 30 Nov - 6 Dec 2026
FIRST = ['Aiden', 'Bryan', 'Cheryl', 'Darren', 'Elaine', 'Faizal', 'Grace', 'Hafiz', 'Irene', 'Jun Wei', 'Kavitha', 'Leon', 'Mei Ling',
         'Nadia', 'Owen', 'Priya', 'Qi Hui', 'Ravi', 'Siti', 'Terence', 'Umar', 'Vanessa', 'Wei Jie', 'Xin Yi', 'Yusof', 'Zara']
LAST = ['Tan', 'Lim', 'Lee', 'Ng', 'Wong', 'Goh', 'Chua', 'Ong', 'Rahman', 'Kumar', 'Ismail', 'Teo', 'Koh', 'Yeo', 'Pillai']
used = set()
def name():
    while True:
        n = f'{random.choice(FIRST)} {random.choice(LAST)}'
        if n not in used: used.add(n); return n
_id = iter(range(2001, 9999))
def eid(): return f'RB{next(_id)}'

# ---- targets (Settings) ----
ROLES = [('Production', 'Operator L10', 40), ('Production', 'Operator L12', 44), ('Production', 'Test technician', 14),
         ('Production', 'Debug technician', 8), ('Quality', 'QC inspector', 18), ('Quality', 'MRB technician', 8),
         ('Warehouse', 'Warehouse assistant', 22)]
IDL_APPROVED = 26
SHIFTS = ['A', 'B', 'C', 'D']

def rand_date(a, b): return a + dt.timedelta(days=random.randint(0, (b - a).days))
def person(role, status):
    if status == 'current': h, l = rand_date(D(2022, 1, 5), D(2026, 11, 20)), None
    elif status == 'pending': h, l = rand_date(D(2026, 12, 8), D(2027, 1, 11)), None
    elif status == 'onboarded_lw': h, l = rand_date(D(2026, 11, 30), D(2026, 12, 6)), None
    elif status == 'left_lw': h, l = rand_date(D(2023, 1, 1), D(2026, 6, 1)), rand_date(D(2026, 11, 30), D(2026, 12, 6))
    elif status == 'serving': h, l = rand_date(D(2023, 1, 1), D(2026, 8, 1)), rand_date(D(2026, 12, 8), D(2027, 1, 6))
    elif status == 'left_old': h, l = rand_date(D(2022, 1, 1), D(2025, 6, 1)), rand_date(D(2025, 7, 1), D(2026, 11, 20))
    return {'id': eid(), 'name': name(), 'role': role, 'shift': random.choice(SHIFTS), 'hire': h, 'last': l, 'remarks': ''}

def staff(role, n_current, extra):
    out = [person(role, 'current') for _ in range(n_current)]
    for st, k in extra.items(): out += [person(role, st) for _ in range(k)]
    return out

prod = (staff('Operator L10', 36, {'pending': 3, 'onboarded_lw': 2, 'left_lw': 1, 'serving': 1, 'left_old': 2}) +
        staff('Operator L12', 41, {'pending': 2, 'onboarded_lw': 1, 'left_lw': 1, 'serving': 2, 'left_old': 1}) +
        staff('Test technician', 13, {'pending': 1, 'serving': 1}) + staff('Debug technician', 7, {'onboarded_lw': 1}) +
        staff('Line leader', 6, {}) + staff('Supervisor', 2, {}))
qual = (staff('QC inspector', 16, {'pending': 1, 'onboarded_lw': 1, 'left_lw': 1}) + staff('MRB technician', 7, {'serving': 1}) +
        [person('QA engineer', 'current') | {'shift': 'Office'} for _ in range(2)])
wh = staff('Warehouse assistant', 20, {'pending': 1, 'onboarded_lw': 1, 'left_lw': 1}) + staff('Line leader', 2, {})

# acting line leader: an operator whose Remarks make them IDL (they are on the IDL list too)
acting = next(p for p in prod if p['role'] == 'Operator L12' and p['last'] is None and p['hire'] < D(2026, 6, 1))
acting['remarks'] = 'Acting line leader since Oct'

# IDL list = every IDL-type person from the department sheets + 2 office IDL + 1 pending IDL
def is_idl(p, dept): return ('line leader' in p['role'].lower() or 'supervisor' in p['role'].lower()
                             or 'acting line leader' in p['remarks'].lower() or p['shift'] == 'Office')
idl = [{'id': p['id'], 'name': p['name'], 'dept': dept, 'pos': ('Acting line leader' if 'acting' in p['remarks'].lower() else p['role']),
        'hire': p['hire'], 'last': p['last']} for dept, rows in (('Production', prod), ('Quality', qual), ('Warehouse', wh)) for p in rows if is_idl(p, dept)]
idl += [{'id': eid(), 'name': name(), 'dept': 'HR', 'pos': 'HR executive', 'hire': D(2024, 3, 4), 'last': None},
        {'id': eid(), 'name': name(), 'dept': 'Planning', 'pos': 'Planner', 'hire': D(2025, 9, 15), 'last': D(2026, 12, 3)},
        {'id': eid(), 'name': name(), 'dept': 'Production', 'pos': 'Process engineer', 'hire': D(2026, 12, 14), 'last': None}]

# ---- seeded data problems (each one is caught on the Checks sheet) ----
# 1) day/month swap: a warehouse assistant whose confirmed start is 3 Nov 2025, pasted as 11 Mar 2025
swap = next(p for p in wh if p['role'] == 'Warehouse assistant' and p['last'] is None and p['hire'] < D(2025, 1, 1))
swap['hire'] = D(2025, 11, 3); swap_paste = D(2025, 3, 11)
# 2) counted twice: a test technician who moved to an IDL job and was added to the IDL list, still a technician on the dept sheet
dbl = next(p for p in prod if p['role'] == 'Test technician' and p['last'] is None and p['hire'] < D(2026, 1, 1))
idl.append({'id': dbl['id'], 'name': dbl['name'], 'dept': 'Production', 'pos': 'Process technician', 'hire': dbl['hire'], 'last': None})
# 3) last day before start
bad = next(p for p in qual if p['role'] == 'QC inspector' and p['last'] is None and p['hire'] > D(2024, 1, 1))
bad['last'] = bad['hire'] - dt.timedelta(days=40)
# 4) start date differs from the IDL list (acting line leader typed differently on the IDL list)
next(r for r in idl if r['id'] == acting['id'])['hire'] = acting['hire'] + dt.timedelta(days=21)
# 5) unreadable start date
tbc = next(p for p in prod if p['role'] == 'Operator L10' and p['hire'] > REPORT)
tbc['hire_text'] = 'TBC'

# Date memory = start dates already confirmed against payroll (the swap check compares new pastes with these)
memory = [(swap['id'], swap['hire'])] + [(p['id'], p['hire']) for p in random.sample([p for p in wh + qual if p is not swap], 12)]

# ---- how dates arrive in the pastes: real dates, day-first text, "7 Dec 2026" text ----
MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
def as_pasted(d, i):
    if d is None: return None
    k = i % 7
    if k == 3: return f'{d.day:02d}/{d.month:02d}/{d.year}'           # day-first text
    if k == 5: return f'{d.day} {MON[d.month - 1]} {d.year}'           # "7 Dec 2026"
    return d                                                         # real date
random.shuffle(prod); random.shuffle(qual); random.shuffle(wh)

# ======================= expected answers (independent of Excel) =======================
def status(h, l):
    if not isinstance(h, D): return 'Not counted'
    if h > REPORT: return 'Pending'
    if isinstance(l, D) and l < REPORT: return 'Left'
    return 'Current'
rows = []
for dept, lst in (('Production', prod), ('Quality', qual), ('Warehouse', wh)):
    for p in lst:
        h = None if p.get('hire_text') else (swap_paste if p is swap else p['hire'])
        rows.append({'src': dept, 'id': p['id'], 'dept': dept, 'role': p['role'], 'shift': p['shift'], 'hire': h, 'last': p['last'],
                     'type': 'IDL' if is_idl(p, dept) else 'DL'})
for r in idl: rows.append({'src': 'IDL list', 'id': r['id'], 'dept': r['dept'], 'role': r['pos'], 'shift': '', 'hire': r['hire'], 'last': r['last'], 'type': 'IDL'})
lw = lambda d: isinstance(d, D) and REPORT - dt.timedelta(7) <= d <= REPORT - dt.timedelta(1)
def summary(sel, approved):
    cur = sum(status(r['hire'], r['last']) == 'Current' for r in sel); pen = sum(status(r['hire'], r['last']) == 'Pending' for r in sel)
    vac = max(0, approved - cur)
    return {'approved': approved, 'current': cur, 'vacancy': vac, 'pending': pen, 'net_vacancy': max(0, vac - pen),
            'onboarded_lw': sum(lw(r['hire']) for r in sel), 'left_lw': sum(lw(r['last']) for r in sel),
            'serving': sum(status(r['hire'], r['last']) == 'Current' and isinstance(r['last'], D) for r in sel)}
expected = {'DL': summary([r for r in rows if r['type'] == 'DL' and r['src'] != 'IDL list'], sum(t for _, _, t in ROLES)),
            'IDL': summary([r for r in rows if r['src'] == 'IDL list'], IDL_APPROVED),
            'roles': {f'{d}|{ro}': sum(r['dept'] == d and r['role'] == ro and r['type'] == 'DL' and status(r['hire'], r['last']) == 'Current' for r in rows) for d, ro, _ in ROLES},
            'issues': 5}
(ROOT / 'build' / 'expected.json').write_text(json.dumps(expected, indent=2), encoding='utf-8')

# ======================= workbook =======================
wb = Workbook()
NAVY, GREY, PALE, RED = '1F3B57', 'F2F2F2', 'E8F0EC', 'C0392B'
HFONT, HFILL = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor=NAVY)
thin = Side(style='thin', color='D0D0D0'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
DATEF = '[$-409]d mmm yyyy'
def header(ws, row, values, col=1):
    for j, v in enumerate(values):
        c = ws.cell(row, col + j, v); c.font, c.fill, c.border = HFONT, HFILL, BOX
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1): ws.column_dimensions[get_column_letter(i)].width = w
def title(ws, text, sub=None):
    ws['A1'] = text; ws['A1'].font = Font(bold=True, size=14, color=NAVY)
    if sub: ws['A2'] = sub; ws['A2'].font = Font(italic=True, color='666666')

# --- How to use ---
hw = wb.active; hw.title = 'How to use'
title(hw, 'HR headcount dashboard (sample)', 'Fictional company: Riverbend Electronics Pte Ltd. Every name, ID and number is invented.')
steps = ['Every week:',
         '1. Paste each department\'s headcount sheet into its tab (Production, Quality, Warehouse) and the IDL list into "IDL list" - as they come, any column order.',
         '2. Set the report date on Settings (B3).',
         '3. Read "Weekly report". If it says "data problem", open "Checks": each line names the person and what to fix in the source sheet.',
         '4. "Headcount by role" shows target vs current per role and shift; "Pending onboard" lists everyone who has accepted but not started.',
         '', 'How it reads the pastes:',
         '- Columns are found by their header name (Emp ID, Name, Role, Shift, Hire Date, Last Day, Remarks), so a re-ordered export still works.',
         '- Dates can be real dates, day-first text (07/12/2026) or "7 Dec 2026". Anything else shows as "Start date not readable" and is not counted.',
         '- DL / IDL: line leaders, supervisors, office-shift staff and anyone whose Remarks say "acting line leader" are IDL (counted from the IDL list).',
         '', 'Counting rules (report date = R):',
         '- Current = started on or before R and no last day before R. Pending = starts after R.',
         '- Onboarded / left last week = start / last day in the 7 days before R. Serving notice = current with a last day set.',
         '- Vacancy = approved - current (not below 0). Net vacancy = vacancy - pending.',
         '', 'Checks it runs on every paste:',
         '- Start date not readable  - Last day before start date  - Day and month look swapped (compared with Date memory = dates already confirmed)',
         '- Counted as DL on a department sheet but also on the IDL list (double count)  - Start date differs between the department sheet and the IDL list']
for i, s in enumerate(steps, 4):
    hw.cell(i, 1, s).font = Font(bold=s.endswith(':'))
widths(hw, [150])

# --- Settings ---
st = wb.create_sheet('Settings')
title(st, 'Settings')
st['A3'] = 'Report date'; st['B3'] = REPORT; st['B3'].number_format = DATEF; st['B3'].fill = PatternFill('solid', fgColor='FFF4CE')
st['A4'] = 'IDL approved seats'; st['B4'] = IDL_APPROVED; st['B4'].fill = PatternFill('solid', fgColor='FFF4CE')
header(st, 6, ['Department', 'DL role', 'Approved (target)'])
for i, (d, ro, t) in enumerate(ROLES, 7):
    st.cell(i, 1, d); st.cell(i, 2, ro); c = st.cell(i, 3, t); c.fill = PatternFill('solid', fgColor='FFF4CE')
ROLE_END = 6 + len(ROLES)
st.cell(ROLE_END + 1, 2, 'DL total').font = Font(bold=True)
st.cell(ROLE_END + 1, 3, f'=SUM(C7:C{ROLE_END})').font = Font(bold=True)
widths(st, [22, 22, 18])

# --- raw paste sheets (column order differs per sheet on purpose) ---
def raw_sheet(name, people, cols):
    ws = wb.create_sheet(name); header(ws, 1, cols)
    for i, p in enumerate(people, 2):
        vals = {'Emp ID': p['id'], 'Name': p['name'], 'Role': p['role'], 'Shift': p['shift'], 'Remarks': p['remarks'],
                'Hire Date': p.get('hire_text') or as_pasted(swap_paste if p is swap else p['hire'], i), 'Last Day': as_pasted(p['last'], i + 1),
                'Line': random.choice(['L10-1', 'L10-2', 'L12-1', 'L12-2', '']) if name == 'Production' else '', 'Nationality': random.choice(['SG', 'MY', 'PR'])}
        for j, c in enumerate(cols, 1):
            cell = ws.cell(i, j, vals.get(c))
            if isinstance(vals.get(c), D): cell.number_format = DATEF
    widths(ws, [{'Name': 24, 'Remarks': 28, 'Role': 20, 'Hire Date': 16, 'Last Day': 16}.get(c, 12) for c in cols])
    ws.freeze_panes = 'A2'
    return ws
raw_sheet('Production', prod, ['Emp ID', 'Name', 'Line', 'Role', 'Shift', 'Hire Date', 'Last Day', 'Remarks'])
raw_sheet('Quality', qual, ['Name', 'Emp ID', 'Role', 'Shift', 'Nationality', 'Last Day', 'Hire Date', 'Remarks'])
raw_sheet('Warehouse', wh, ['Emp ID', 'Role', 'Name', 'Hire Date', 'Shift', 'Last Day', 'Remarks'])
il = wb.create_sheet('IDL list'); header(il, 1, ['Emp ID', 'Name', 'Department', 'Position', 'Hire Date', 'Last Day'])
for i, r in enumerate(idl, 2):
    for j, v in enumerate([r['id'], r['name'], r['dept'], r['pos'], as_pasted(r['hire'], i), as_pasted(r['last'], i + 1)], 1):
        c = il.cell(i, j, v)
        if isinstance(v, D): c.number_format = DATEF
widths(il, [12, 24, 14, 22, 16, 16]); il.freeze_panes = 'A2'

# --- Date memory ---
dm = wb.create_sheet('Date memory'); title(dm, 'Date memory', 'Start dates already confirmed (e.g. against payroll). A new paste whose date is the same day and month swapped is flagged.')
header(dm, 3, ['Emp ID', 'Confirmed start date'])
for i, (e, d) in enumerate(memory, 4):
    dm.cell(i, 1, e); c = dm.cell(i, 2, d); c.number_format = DATEF
widths(dm, [14, 22])

# --- Combined (helper: every pasted row read the same way) ---
cb = wb.create_sheet('Combined')
CB_COLS = ['Source', 'Emp ID', 'Name', 'Department', 'Role / position', 'Shift', 'Remarks', 'Start (as pasted)', 'Last day (as pasted)',
           'Start date', 'Last day', 'DL / IDL', 'Status', 'Onboarded last week', 'Left last week', 'Serving notice', 'On IDL list',
           'IDL list start', 'Confirmed start (Date memory)', 'Data problem', 'Problem no.', 'Other date', 'Pending flag', 'Pending no.']
header(cb, 1, CB_COLS)
BLOCKS = [('Production', 150), ('Quality', 60), ('Warehouse', 60), ('IDL list', 60)]
R = 'Settings!$B$3'
def F(sheet, hdr, rr): return f"INDEX('{sheet}'!$A$1:$Z$400,{rr},MATCH(\"{hdr}\",'{sheet}'!$A$1:$Z$1,0))"
def raw(sheet, hdr, rr): return f'IFERROR(IF({F(sheet, hdr, rr)}="","",{F(sheet, hdr, rr)}),"")'
def parse(x):
    sl = f'FIND("/",{x})'
    return (f'IF({x}="","",IF(ISNUMBER({x}),{x},IFERROR(IF(ISNUMBER({sl}),'
            f'DATE(VALUE(RIGHT({x},4)),VALUE(MID({x},{sl}+1,FIND("/",{x},{sl}+1)-{sl}-1)),VALUE(LEFT({x},{sl}-1))),'
            f'DATE(VALUE(RIGHT({x},4)),MATCH(MID({x},FIND(" ",{x})+1,3),{{"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"}},0),VALUE(LEFT({x},FIND(" ",{x})-1)))),"?")))')
r, starts = 2, {}
for sheet, n in BLOCKS:
    starts[sheet] = r
    for k in range(n):
        rr = k + 2; row = r
        isidl = sheet == 'IDL list'
        f = {
            'A': f'="{sheet}"',
            'B': f"=IFERROR({F(sheet, 'Emp ID', rr)}&\"\",\"\")",
            'C': f"=IFERROR({F(sheet, 'Name', rr)}&\"\",\"\")",
            'D': (f"=IFERROR({F(sheet, 'Department', rr)}&\"\",\"\")" if isidl else f'=IF(B{row}="","","{sheet}")'),
            'E': f"=IFERROR({F(sheet, 'Position' if isidl else 'Role', rr)}&\"\",\"\")",
            'F': '=""' if isidl else f"=IFERROR({F(sheet, 'Shift', rr)}&\"\",\"\")",
            'G': '=""' if isidl else f"=IFERROR({F(sheet, 'Remarks', rr)}&\"\",\"\")",
            'H': '=' + raw(sheet, 'Hire Date', rr), 'I': '=' + raw(sheet, 'Last Day', rr),
            'J': '=' + parse(f'H{row}'), 'K': '=' + parse(f'I{row}'),
            'L': (f'=IF(B{row}="","","IDL")' if isidl else
                  f'=IF(B{row}="","",IF(OR(ISNUMBER(SEARCH("line leader",E{row})),ISNUMBER(SEARCH("supervisor",E{row})),ISNUMBER(SEARCH("acting line leader",G{row})),F{row}="Office"),"IDL","DL"))'),
            'M': f'=IF(B{row}="","",IF(NOT(ISNUMBER(J{row})),"Not counted",IF(J{row}>{R},"Pending",IF(AND(ISNUMBER(K{row}),K{row}<{R}),"Left","Current"))))',
            'N': f'=IF(AND(ISNUMBER(J{row}),J{row}>={R}-7,J{row}<={R}-1),1,0)',
            'O': f'=IF(AND(ISNUMBER(K{row}),K{row}>={R}-7,K{row}<={R}-1),1,0)',
            'P': f'=IF(AND(M{row}="Current",ISNUMBER(K{row})),1,0)',
        }
        for col, val in f.items():
            c = cb[f'{col}{row}']; c.value = val
            if col in 'JK': c.number_format = DATEF
        r += 1
END = r - 1
i0, i1 = starts['IDL list'], END
for row in range(2, END + 1):
    cb[f'Q{row}'] = f'=IF(OR(B{row}="",A{row}="IDL list"),"",IF(COUNTIF($B${i0}:$B${i1},B{row})>0,"Y",""))'
    cb[f'R{row}'] = f'=IF(Q{row}="Y",INDEX($J${i0}:$J${i1},MATCH(B{row},$B${i0}:$B${i1},0)),"")'
    cb[f'S{row}'] = f"=IF(B{row}=\"\",\"\",IFERROR(INDEX('Date memory'!$B$4:$B$200,MATCH(B{row},'Date memory'!$A$4:$A$200,0)),\"\"))"
    cb[f'T{row}'] = (f'=IF(B{row}="","",IF(M{row}="Not counted","Start date not readable",'
                     f'IF(AND(ISNUMBER(J{row}),ISNUMBER(K{row}),K{row}<J{row}),"Last day before start date",'
                     f'IF(AND(ISNUMBER(S{row}),ISNUMBER(J{row}),J{row}<>S{row},DAY(N(J{row}))=MONTH(N(S{row})),MONTH(N(J{row}))=DAY(N(S{row})),YEAR(N(J{row}))=YEAR(N(S{row}))),"Day and month look swapped",'
                     f'IF(AND(Q{row}="Y",L{row}="DL"),"Counted as DL here and also on the IDL list",'
                     f'IF(AND(Q{row}="Y",ISNUMBER(R{row}),ISNUMBER(J{row}),R{row}<>J{row}),"Start date differs from the IDL list",""))))))')
    cb[f'U{row}'] = f'=IF(T{row}="","",COUNTIF(T$2:T{row},"?*"))'
    cb[f'V{row}'] = f'=IF(T{row}="Day and month look swapped",S{row},IF(T{row}="Start date differs from the IDL list",R{row},""))'
    cb[f'W{row}'] = f'=IF(AND(M{row}="Pending",OR(A{row}="IDL list",L{row}="DL")),1,0)'
    cb[f'X{row}'] = f'=IF(W{row}=1,SUM(W$2:W{row}),"")'
    for col in 'RSV': cb[f'{col}{row}'].number_format = DATEF
widths(cb, [11, 10, 22, 12, 20, 6, 22, 14, 14, 15, 15, 8, 11, 9, 9, 9, 7, 15, 15, 36, 8, 15, 7, 7])
cb.freeze_panes = 'C2'
CR = f'Combined!$A$2:$A${END}'
def col(c): return f'Combined!${c}$2:${c}${END}'

# --- Weekly report ---
wr = wb.create_sheet('Weekly report', 1)
title(wr, 'Weekly headcount report')
wr['A2'] = f'=IF(COUNTIF({col("T")},"?*")>0,"Data problem: "&COUNTIF({col("T")},"?*")&" line(s) to fix - see Checks","Data checks passed")'
wr['A2'].font = Font(bold=True, color=RED)
wr['A3'] = '="Report date: "&TEXT(Settings!B3,"yyyy-mm-dd")&"   |   last week = "&TEXT(Settings!B3-7,"yyyy-mm-dd")&" to "&TEXT(Settings!B3-1,"yyyy-mm-dd")'
wr['A3'].font = Font(color='555555')
header(wr, 5, ['', 'Approved', 'Current', 'Vacancy', 'Pending onboard', 'Net vacancy', 'Onboarded last week', 'Left last week', 'Serving notice'])
for row, (lab, crit) in enumerate([('DL', (col('L'), '"DL"')), ('IDL', (col('A'), '"IDL list"'))], 6):
    rng, val = crit
    wr.cell(row, 1, lab).font = Font(bold=True)
    wr.cell(row, 2, '=Settings!C%d' % (ROLE_END + 1) if lab == 'DL' else '=Settings!B4')
    wr.cell(row, 3, f'=COUNTIFS({rng},{val},{col("M")},"Current")')
    wr.cell(row, 4, f'=MAX(0,B{row}-C{row})')
    wr.cell(row, 5, f'=COUNTIFS({rng},{val},{col("M")},"Pending")')
    wr.cell(row, 6, f'=MAX(0,D{row}-E{row})')
    wr.cell(row, 7, f'=SUMIFS({col("N")},{rng},{val})')
    wr.cell(row, 8, f'=SUMIFS({col("O")},{rng},{val})')
    wr.cell(row, 9, f'=SUMIFS({col("P")},{rng},{val})')
wr.cell(8, 1, 'Total').font = Font(bold=True)
for j in range(2, 10):
    L = get_column_letter(j); c = wr.cell(8, j, f'=SUM({L}6:{L}7)'); c.font = Font(bold=True)
for rr in range(6, 9):
    for j in range(1, 10):
        c = wr.cell(rr, j); c.border = BOX; c.alignment = Alignment(horizontal='center' if j > 1 else 'left')
        if rr == 8: c.fill = PatternFill('solid', fgColor=PALE)
wr['A10'] = 'DL = department sheets, without IDL-type people. IDL = the IDL list. People with an unreadable start date are not counted (see Checks).'
wr['A10'].font = Font(italic=True, color='666666')
widths(wr, [10, 11, 11, 11, 13, 12, 14, 12, 12])

# --- Headcount by role ---
hr = wb.create_sheet('Headcount by role', 2)
title(hr, 'DL headcount by role and shift')
header(hr, 4, ['Department', 'Role', 'Approved', 'Current', 'Vacancy', 'Pending onboard', 'Shift A', 'Shift B', 'Shift C', 'Shift D'])
for i, (d, ro, _) in enumerate(ROLES):
    rr = 5 + i; s = 7 + i
    hr.cell(rr, 1, f'=Settings!A{s}'); hr.cell(rr, 2, f'=Settings!B{s}'); hr.cell(rr, 3, f'=Settings!C{s}')
    base = f'{col("D")},A{rr},{col("E")},B{rr},{col("L")},"DL"'
    hr.cell(rr, 4, f'=COUNTIFS({base},{col("M")},"Current")')
    hr.cell(rr, 5, f'=MAX(0,C{rr}-D{rr})')
    hr.cell(rr, 6, f'=COUNTIFS({base},{col("M")},"Pending")')
    for k, sh in enumerate(SHIFTS):
        hr.cell(rr, 7 + k, f'=COUNTIFS({base},{col("M")},"Current",{col("F")},"{sh}")')
TR = 5 + len(ROLES)
hr.cell(TR, 2, 'DL total').font = Font(bold=True)
for j in range(3, 11):
    L = get_column_letter(j); c = hr.cell(TR, j, f'=SUM({L}5:{L}{TR - 1})'); c.font = Font(bold=True)
for rr in range(5, TR + 1):
    for j in range(1, 11):
        c = hr.cell(rr, j); c.border = BOX
        if rr == TR: c.fill = PatternFill('solid', fgColor=PALE)
hr.conditional_formatting.add(f'E5:E{TR - 1}', FormulaRule(formula=['E5>0'], font=Font(color=RED, bold=True)))
widths(hr, [13, 20, 10, 10, 10, 13, 9, 9, 9, 9])

# --- Pending onboard ---
po = wb.create_sheet('Pending onboard', 3)
title(po, 'Pending onboard', 'Accepted the offer, start date after the report date. Sorted as pasted.')
header(po, 4, ['#', 'Emp ID', 'Name', 'Department', 'Role / position', 'DL / IDL', 'Start date'])
for n in range(1, 31):
    rr = 4 + n; m = f'MATCH({n},{col("X")},0)'
    po.cell(rr, 1, f'=IF(ISNUMBER({m}),{n},"")')
    for j, c in enumerate('BCDELJ', 2):
        cell = po.cell(rr, j, f'=IFERROR(INDEX({col(c)},{m}),"")')
        if c == 'J': cell.number_format = DATEF
widths(po, [5, 10, 24, 13, 22, 9, 14])

# --- Checks ---
ck = wb.create_sheet('Checks', 4)
title(ck, 'Checks', 'Fix these in the source sheet (or Date memory), then paste again. The dashboard never changes the pasted data.')
header(ck, 4, ['Data problem', 'Lines'], col=2)
TYPES = ['Start date not readable', 'Last day before start date', 'Day and month look swapped', 'Counted as DL here and also on the IDL list', 'Start date differs from the IDL list']
for i, t in enumerate(TYPES, 5):
    ck.cell(i, 2, t).border = BOX; c = ck.cell(i, 3, f'=COUNTIF({col("T")},B{i})'); c.border = BOX
ck.cell(10, 2, 'Total').font = Font(bold=True); ck.cell(10, 3, '=SUM(C5:C9)').font = Font(bold=True)
header(ck, 12, ['#', 'Data problem', 'Sheet', 'Emp ID', 'Name', 'Date read', 'Other date'])
for n in range(1, 21):
    rr = 12 + n; m = f'MATCH({n},{col("U")},0)'
    ck.cell(rr, 1, f'=IF(ISNUMBER({m}),{n},"")')
    for j, c in enumerate('TABCJV', 2):
        cell = ck.cell(rr, j, f'=IFERROR(INDEX({col(c)},{m}),"")')
        if c in 'JV': cell.number_format = DATEF
ck.conditional_formatting.add('C5:C9', FormulaRule(formula=['C5>0'], font=Font(color=RED, bold=True)))
widths(ck, [5, 42, 12, 10, 24, 14, 14])

for ws in wb.worksheets:   # one plain font everywhere (otherwise each PC substitutes its own default)
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None: c.font = Font(name='Arial', size=c.font.size or 10, bold=c.font.bold, italic=c.font.italic, color=c.font.color)
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = ws.title in ('Production', 'Quality', 'Warehouse', 'IDL list', 'Combined', 'Date memory')
ORDER = ['How to use', 'Weekly report', 'Headcount by role', 'Pending onboard', 'Checks', 'Settings',
         'Production', 'Quality', 'Warehouse', 'IDL list', 'Date memory', 'Combined']
wb._sheets = [wb[n] for n in ORDER]; wb.active = 1
out = ROOT / 'workbook' / 'hr-headcount-dashboard.xlsx'; out.parent.mkdir(exist_ok=True); wb.save(out)

# ---- sample-data CSVs (the same invented pastes) ----
sd = ROOT / 'sample-data'; sd.mkdir(exist_ok=True)
def iso(d): return d.isoformat() if isinstance(d, D) else (d or '')
for nm, lst in (('production', prod), ('quality', qual), ('warehouse', wh)):
    with open(sd / f'{nm}-sheet-sample.csv', 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f); w.writerow(['Emp ID', 'Name', 'Role', 'Shift', 'Hire Date', 'Last Day', 'Remarks'])
        for p in lst: w.writerow([p['id'], p['name'], p['role'], p['shift'], p.get('hire_text') or iso(swap_paste if p is swap else p['hire']), iso(p['last']), p['remarks']])
with open(sd / 'idl-list-sample.csv', 'w', newline='', encoding='utf-8') as f:
    w = csv.writer(f); w.writerow(['Emp ID', 'Name', 'Department', 'Position', 'Hire Date', 'Last Day'])
    for r_ in idl: w.writerow([r_['id'], r_['name'], r_['dept'], r_['pos'], iso(r_['hire']), iso(r_['last'])])
print('built', out, '| rows', {k: len(v) for k, v in (('production', prod), ('quality', qual), ('warehouse', wh), ('idl', idl))})
print('expected', json.dumps({k: expected[k] for k in ('DL', 'IDL')}))
