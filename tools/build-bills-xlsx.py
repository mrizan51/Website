#!/usr/bin/env python3
"""Builds PEI-Bills-Register.xlsx — the export bills on hand, kept day by day,
with a one-page Summary the partners can open or receive as a PDF.

    python tools/build-bills-xlsx.py out.xlsx                    # seeded from bills/index.html
    python tools/build-bills-xlsx.py out.xlsx --from live.xlsx   # keep the bills already entered
    python tools/build-bills-xlsx.py out.xlsx --from live.xlsx --on-hand list.json
                                       # …and bring the register to a new bills-on-hand list
    python tools/build-bills-xlsx.py --relock out.xlsx           # after recalc

A bill's life on the register:

    Received   = Advance + Realised                                 US$
    Balance    = Amount − Received                                  US$
    Rate used  = the bill's own rate, or today's spot until it has one
    Balance ₹  = Balance × Rate used
    Status     = On hand | Advance received | Part realised      (open: on the Summary)
               | Realised   (advance + realised covers the amount)
               | Settled    (closed as Settled: finished with, whatever was typed)
               | Cancelled  (closed as Cancelled: kept for the record, counted nowhere)

Every bill carries its own exchange rate, marked Forward (booked) or Spot, so no
rupee total is ever a dollar total times one rate: each is a sum over bills.
Item and buyer are independent — any buyer can take any product — so each has
its own list and its own table on the Summary.

A bill is never deleted to close it — it is realised, settled or cancelled, so
the register keeps its whole history. Clearing a row is for a line typed in
error. A list given with --on-hand closes the open bills it leaves out rather
than removing them: as Settled, with a note saying so, or, where the list says
"left_off": "paid", as realised in full.
"""
import sys, os, re, json, datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.drawing.image import Image as XLImage
from openpyxl.workbook.defined_name import DefinedName

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOGO = os.path.join(ROOT, 'stock-statement', 'assets', 'pei-mark.png')
SEED = os.path.join(ROOT, 'bills', 'index.html')

OPTS = ('--from', '--password', '--relock', '--on-hand')
args = [a for i, a in enumerate(sys.argv[1:], start=1)
        if not a.startswith('--') and sys.argv[i - 1] not in OPTS]
opt = lambda k, d=None: sys.argv[sys.argv.index(k) + 1] if k in sys.argv else d
OUT = args[0] if args else 'PEI-Bills-Register.xlsx'
SRC, ON_HAND = opt('--from'), opt('--on-hand')
PASSWORD = opt('--password', 'PEI2026')
UNLOCK = Protection(locked=False)

B0 = 7                  # first bill row on Bills
BILL_ROWS = 1000        # bills the register holds, open and closed
B1 = B0 + BILL_ROWS - 1
L0, LIST_ROWS = 5, 100  # Lists: first row, rows per list
L1 = L0 + LIST_ROWS - 1
LIST_COLS = {'Item': 1, 'Buyer': 3, 'Bank': 5}      # kept apart: a row ties nothing together
BUYER_SLOTS = 11        # buyers the Summary names; the rest fold into "Other buyers"
ITEM_SLOTS = 5          # items the Summary names
ADV_SLOTS = 6           # advances the Summary lists
LIST_SLOTS = 32         # open bills the Summary lists; more triggers a note

# Bills columns, left to right: (key, heading, width). Typed, worked out, helpers.
TYPED_COLS = [('inv', 'Invoice no', 17), ('date', 'Invoice date', 11), ('item', 'Item', 12),
              ('buyer', 'Buyer', 18), ('bank', 'Bank', 14), ('amt', 'Amount (US$)', 13),
              ('rtype', 'Forward / Spot', 10), ('rate', 'Exchange rate (₹/US$)', 13),
              ('adv', 'Advance received (US$)', 13), ('advd', 'Advance date', 11),
              ('real', 'Realised (US$)', 13), ('reald', 'Realised date', 11),
              ('close', 'Close as', 11), ('note', 'Note', 26)]
CALC_COLS = [('used', 'Rate used', 10), ('val', 'Bill value (₹)', 17), ('rec', 'Received (US$)', 13),
             ('bal', 'Balance (US$)', 14), ('balr', 'Balance (₹)', 17), ('st', 'Status', 17),
             ('days', 'Days out', 7), ('age', 'Age', 15)]
HELP_COLS = [('lk', 'List key'), ('bk', 'Buyer key'), ('ik', 'Item key'), ('ob', 'Open US$'),
             ('obr', 'Open ₹'), ('br', 'Buyer rank'), ('ir', 'Item rank'), ('op', 'Open'),
             ('ak', 'Advance key'), ('advr', 'Advance ₹'), ('rg', 'Rate group'), ('rl', 'Rate label'), ('ov', 'Over-received'),
             ('ms', 'Missing data'), ('dp', 'Duplicate inv.'), ('rx', 'Rate incomplete')]
TYPED = len(TYPED_COLS)                              # typed columns come first
SHOWN = TYPED + len(CALC_COLS)
KEYS = [k for k, *_ in TYPED_COLS + CALC_COLS + HELP_COLS]
C = {k: get_column_letter(i) for i, k in enumerate(KEYS, start=1)}      # key → column letter
N = {k: i for i, k in enumerate(KEYS, start=1)}                          # key → column number

# ---------------------------------------------------------------- relock
# A recalculation that saves through LibreOffice drops the workbook-structure
# lock, the column-level unlocking that keeps typing open below the pre-ruled
# rows, and the full extent of data validation. Re-saving through openpyxl would
# strip the cached values again, so this patches the XML in place. Run it after
# every recalc: it also gives the share bars their solid form.
if '--relock' in sys.argv:
    import zipfile, shutil, tempfile
    from openpyxl.utils.protection import hash_password
    RELOCK = {'Bills': (set(range(1, TYPED + 1)), B0, B1), 'Lists': (set(LIST_COLS.values()), L0, L1)}
    target = sys.argv[sys.argv.index('--relock') + 1]
    zin = zipfile.ZipFile(target)
    items = [(i, zin.read(i.filename)) for i in zin.infolist()]
    zin.close()
    blob = {i.filename: d for i, d in items}
    el = f'<workbookProtection workbookPassword="{hash_password(PASSWORD)}" lockStructure="1"/>'
    wbx = blob['xl/workbook.xml'].decode('utf-8')
    if re.search(r'<workbookProtection[^>]*/>', wbx):
        wbx = re.sub(r'<workbookProtection[^>]*/>', el, wbx, count=1)
    elif '<workbookProtection' in wbx:
        wbx = re.sub(r'<workbookProtection.*?</workbookProtection>', el, wbx, count=1, flags=re.S)
    else:
        for a in ('<bookViews', '<sheets'):
            if a in wbx:
                wbx = wbx.replace(a, el + a, 1)
                break
    rid = {}                      # relationship id → sheet file, whatever order the attributes come in
    for m in re.finditer(r'<Relationship\b[^>]*>', blob['xl/_rels/workbook.xml.rels'].decode('utf-8')):
        a = dict(re.findall(r'(\w+)="([^"]*)"', m.group(0)))
        rid[a.get('Id')] = a.get('Target', '').lstrip('/').removeprefix('xl/')
    targets = {}
    for m in re.finditer(r'<sheet\b[^>]*/>', wbx):
        a = dict(re.findall(r'(?:r:)?(\w+)="([^"]*)"', m.group(0)))
        if a.get('name') in RELOCK:
            targets[a['name']] = 'xl/' + rid.get(a.get('id', ''), '')
    st_xml = blob['xl/styles.xml'].decode('utf-8')
    head, rest = st_xml.split('<cellXfs', 1)
    attrs, body_and_tail = rest.split('>', 1)
    body, tail = body_and_tail.split('</cellXfs>', 1)
    xfs = re.findall(r'<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>', body, re.S)
    added = []

    def unlocked_copy(xf):
        # LibreOffice writes an explicit locked="1", so an existing element is rewritten
        if '<protection' in xf:
            xf = re.sub(r'<protection\b[^>]*/>', '<protection locked="0" hidden="0"/>', xf, count=1)
            o = xf.split('>', 1)[0]
            if 'applyProtection' not in o:
                xf = xf.replace(o, o + ' applyProtection="1"', 1)
            return xf
        if xf.endswith('/>'):
            b = xf[:-2]
            if 'applyProtection' not in b:
                b += ' applyProtection="1"'
            return b + '><protection locked="0" hidden="0"/></xf>'
        b = xf[:-len('</xf>')]
        if 'applyProtection' not in b.split('>', 1)[0]:
            o, i2 = b.split('>', 1)
            b = o + ' applyProtection="1">' + i2
        return b + '<protection locked="0" hidden="0"/></xf>'

    for name, f in targets.items():
        if f not in blob:
            continue
        open_cols, top, last = RELOCK[name]
        sx = blob[f].decode('utf-8')

        def repoint(m, open_cols=open_cols):
            c = m.group(0)
            a = dict(re.findall(r'(\w+)="([^"]*)"', c))
            lo, hi = int(a.get('min', 0)), int(a.get('max', 0))
            if not any(lo <= k <= hi for k in open_cols):
                return c
            nid = len(xfs) + len(added)
            added.append(unlocked_copy(xfs[int(a.get('style', 0))]))
            # a range holding typed and locked columns is split at each change
            out, k = [], lo
            while k <= hi:
                e, is_open = k, k in open_cols
                while e < hi and ((e + 1) in open_cols) == is_open:
                    e += 1
                    if not is_open and e > max(open_cols):
                        e = hi
                part = re.sub(r'max="\d+"', f'max="{e}"', re.sub(r'min="\d+"', f'min="{k}"', c))
                if is_open:
                    part = (re.sub(r'style="\d+"', f'style="{nid}"', part) if 'style=' in part
                            else part[:-2] + f' style="{nid}"/>')
                out.append(part)
                k = e + 1
            return ''.join(out)

        sx = re.sub(r'<col\b[^>]*/>', repoint, sx)

        def widen(m, top=top, last=last):
            parts = []
            for rng in m.group(1).split():
                mm = re.fullmatch(rf'([A-Z]+){top}:([A-Z]+)\d+', rng)
                parts.append(f'{mm.group(1)}{top}:{mm.group(2)}{last}' if mm else rng)
            return 'sqref="' + ' '.join(parts) + '"'
        sx = re.sub(r'sqref="([^"]*)"', widen, sx)
        blob[f] = sx.encode('utf-8')
    # Share bars: solid and full-width. The plain form Excel reads as a gradient
    # from 10% to 90% of the cell, so each bar also gets the newer form beside it.
    for f in [k for k in blob if k.startswith('xl/worksheets/sheet') and k.endswith('.xml')]:
        sx = blob[f].decode('utf-8')
        if '<dataBar' not in sx:
            continue
        sx = re.sub(r'(<x14:dataBar\b[^>]*?)gradient="(?:true|1)"', r'\1gradient="0"', sx)
        sx = re.sub(r'(<(?:x14:)?dataBar\b[^>]*?)minLength="\d+"', r'\1minLength="0"', sx)
        sx = re.sub(r'(<(?:x14:)?dataBar\b[^>]*?)maxLength="\d+"', r'\1maxLength="100"', sx)
        if '<x14:dataBar' not in sx:
            X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
            bars = []

            def solid(m):
                gid = '{5A4D4664-9AE0-4175-88C4-%012X}' % (len(bars) + 1)
                col = re.search(r'<color rgb="(\w{8})"/>', m.group(0)).group(1)[2:]
                bars.append(
                    '<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
                    f'<x14:cfRule type="dataBar" id="{gid}"><x14:dataBar minLength="0" maxLength="100" gradient="0" '
                    'axisPosition="none"><x14:cfvo type="num"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="max"/>'
                    f'<x14:negativeFillColor rgb="FF{col}"/></x14:dataBar></x14:cfRule>'
                    f'<xm:sqref>{m.group(1)}</xm:sqref></x14:conditionalFormatting>')
                return m.group(0).replace('</dataBar>', '</dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-'
                                          f'A62EFF666E3E}}" {X14}><x14:id>{gid}</x14:id></ext></extLst>')
            sx = re.sub(r'<conditionalFormatting sqref="([^"]*)"><cfRule type="dataBar"[^>]*><dataBar\b.*?</dataBar>',
                        solid, sx)
            sx = sx.replace('</worksheet>', '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ' + X14 +
                            '><x14:conditionalFormattings>' + ''.join(bars) +
                            '</x14:conditionalFormattings></ext></extLst></worksheet>')
        blob[f] = sx.encode('utf-8')
    if added:
        body += ''.join(added)
        attrs = re.sub(r'count="\d+"', f'count="{len(xfs) + len(added)}"', attrs)
        blob['xl/styles.xml'] = (head + '<cellXfs' + attrs + '>' + body +
                                 '</cellXfs>' + tail).encode('utf-8')
    blob['xl/workbook.xml'] = wbx.encode('utf-8')
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for info, _ in items:
            zout.writestr(info, blob[info.filename])
    tmp.close()
    shutil.move(tmp.name, target)
    os.chmod(target, 0o644)
    print(f'relocked {target}: structure locked, {len(added)} entry column ranges re-unlocked')
    sys.exit(0)

# ---------------------------------------------------------------- data
# A bill is a dict keyed as TYPED_COLS.
def seed_from_page():
    html = open(SEED, encoding='utf-8').read()
    m = re.search(r'var DATA = \[(.*?)\n\s*\];', html, re.S)
    if not m:
        sys.exit(f'DATA list not found in {SEED}')
    q = r"'((?:[^'\\]|\\.)*)'"
    rows = re.findall(rf"\[\s*{q}\s*,\s*{q}\s*,\s*{q}\s*,\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*{q}\s*\]", m.group(1))
    return [dict(inv=i, item=t, buyer=b or None, amt=float(a), adv=float(v) or None, note=n or None)
            for i, t, b, a, v, n in rows]

BILLS = seed_from_page()
LISTS = {'Item': ['Tuna', 'Mackerel', 'Shrimp', 'HOSO', 'Squid', 'Cuttlefish'],
         'Buyer': [b['buyer'] for b in BILLS if b.get('buyer') and b['buyer'] != 'part'],
         'Bank': ['Federal Bank']}
SPOT = 90
LOADED = 'The 23 bills on the list dated 30/09/26, with the three advances (invoices 47, 52 and 53).'

if SRC:
    src = load_workbook(SRC)
    s = src['Bills']
    # by heading, so a register from an earlier layout reads in as it stands
    heads = {str(s.cell(row=6, column=c).value or '').strip(): c for c in range(1, s.max_column + 1)}
    BILLS = []
    for r in range(B0, B1 + 1):
        row = {k: s.cell(row=r, column=heads[h]).value for k, h, _ in TYPED_COLS if h in heads}
        if any(v not in (None, '') for v in row.values()):
            BILLS.append(row)
    ls = src['Lists']
    lheads = {str(ls.cell(row=4, column=c).value or '').strip(): c for c in range(1, ls.max_column + 1)}
    for name in LIST_COLS:
        if name in lheads:
            got = [ls.cell(row=r, column=lheads[name]).value for r in range(L0, L1 + 1)]
            LISTS[name] = [v for v in got if v not in (None, '')] + (LISTS[name] if name == 'Item' else [])
    ref = src.defined_names['FX'].attr_text.replace('$', '').split('!')
    SPOT = src[ref[0]][ref[1]].value
    LOADED = None

key = lambda v: re.sub(r'\s+', '', str(v or '')).upper()
closed_off, added_on, updated = [], [], []
if ON_HAND:
    L = json.load(open(ON_HAND, encoding='utf-8'))
    PAID = L.get('left_off') == 'paid'
    byinv = {key(b['inv']): b for b in BILLS if b.get('inv')}
    listed = {key(b[0]) for b in L['bills']}
    for b in BILLS:
        n = lambda k: b.get(k) or 0
        is_open = not b.get('close') and (b.get('amt') is None or n('amt') - n('adv') - n('real') > 0.005)
        if is_open and key(b.get('inv')) not in listed:
            if PAID and b.get('amt') is not None:         # known to be paid: the balance came in
                b['real'], note = round(n('amt') - n('adv'), 2), 'Paid'
            else:
                b['close'], note = 'Settled', f"Off list {L['date'][:6]}{L['date'][-2:]}"
            b['note'] = ' · '.join(x for x in (b.get('note'), note) if x)
            closed_off.append(b)
    for inv, item, buyer, amt, note in L['bills']:
        b = byinv.get(key(inv))
        (updated if b else added_on).append(inv)
        if b is None:
            b = dict(inv=inv)
            BILLS.append(b)
        b.update(item=item, buyer=buyer, amt=amt, bank=L.get('bank') or b.get('bank'))
        if note:
            b['note'] = note
        LISTS['Item'].append(item)
        LISTS['Buyer'].append(buyer)
    if L.get('bank'):
        LISTS['Bank'].append(L['bank'])
    LOADED = (f"The {len(L['bills'])} bills on the list dated {L['date']}"
              + (f" ({L['bank']})" if L.get('bank') else '') + '. '
              + (f"{len(closed_off)} earlier bills not on it are {'recorded as paid in full' if PAID else 'closed as Settled'}, not deleted." if closed_off else ''))

# Each list holds a name once, whatever the source held
for name, vals in LISTS.items():
    seen = {}
    for v in vals:
        seen.setdefault(' '.join(str(v).split()).upper(), ' '.join(str(v).split()))
    LISTS[name] = sorted(seen.values(), key=str.upper) if name == 'Buyer' else list(seen.values())
if len(BILLS) > BILL_ROWS:
    sys.exit(f'{len(BILLS)} bills will not fit in {BILL_ROWS} rows')

# ---------------------------------------------------------------- style
FONT = 'Arial'
DEEP, BAND, WASH, LINE_C = '065E7A', 'E7F3F9', 'F2F8FB', 'CBDFE8'
INK, MUTED, BRAND_C, RED, GREEN = '0B2C3A', '5E7C8B', '00A2D3', 'B3261E', '1B7A43'
BLUE_IN, YELLOW, GREY, PINK = '0000FF', 'FFFF00', 'D9D9D9', 'F9D7D5'
thin = Side(style='thin', color=LINE_C)
heavy = Side(style='medium', color=DEEP)
box = Border(left=thin, right=thin, top=thin, bottom=thin)

N0 = r'#,##0'
N2 = r'#,##0.00'
N2D = r'#,##0.00;-#,##0.00;"–"'          # zero shows as a dash
INR = r'[>=10000000]"₹" ##\,##\,##\,##0.00;[>=100000]"₹" ##\,##\,##0.00;"₹" #,##0.00'
INR0 = r'[>=10000000]"₹" ##\,##\,##\,##0;[>=100000]"₹" ##\,##\,##0;"₹" #,##0'
USD0 = r'"$" #,##0'
RATE = r'0.00##'                          # forwards are booked to four places
PCT = r'0.0%'
DATE_F = 'DD/MM/YYYY'
DATE_S = 'DD/MM/YY'

wb = Workbook()
wb.remove(wb.active)

def font(size=9, **k):
    return Font(name=FONT, size=size, color=k.pop('color', INK), **k)

def fill(c):
    return PatternFill('solid', fgColor=c)

def title(ws, sub):
    ws['A1'] = 'PREMIER EXPORTS INTERNATIONAL'
    ws['A1'].font = font(14, bold=True, color=DEEP)
    ws['A2'] = sub
    ws['A2'].font = font(10, bold=True, color=MUTED)

R = lambda k: f'Bills!${C[k]}${B0}:${C[k]}${B1}'      # a whole Bills column, absolute
RNG = lambda k: f'Bills!${C[k]}$1:${C[k]}${B1}'        # same, indexed by sheet row

OPEN_N = f'COUNT({R("lk")})'
REG_N = f'SUMPRODUCT(--(LEN({R("st")})>0))'
BILLED = f'SUMIFS({R("amt")},{R("op")},1)'
BILLED_R = f'SUMIFS({R("val")},{R("op")},1)'
RECEIVED = f'SUMIFS({R("rec")},{R("op")},1)'
BALANCE = f'SUM({R("ob")})'
BALANCE_R = f'SUM({R("obr")})'
UNVALUED = f'SUMPRODUCT(({R("op")}=1)*({R("used")}=""))'     # open bills with no rate at all: no average then

# ================================================================ Summary
# One grid of ten columns carries every table: the left-hand tables use A–E, the
# right-hand ones F–J, and the list of bills all ten.
su = wb.create_sheet('Summary')
LASTC = 10
for col, w in zip('ABCDEFGHIJ', (15, 9, 12, 15, 11.5, 14, 12.5, 12, 8.5, 15)):
    su.column_dimensions[col].width = w
for col in 'LMNO':                                  # helpers, outside the print area
    su.column_dimensions[col].width = 6
    su.column_dimensions[col].hidden = True

su.row_dimensions[1].height = 34
if os.path.exists(LOGO):
    im = XLImage(LOGO)
    im.height, im.width = 42, 52
    su.add_image(im, 'A1')
su['B1'] = 'Premier Exports International'
su['B1'].font = font(16, color=BRAND_C)
su['B1'].alignment = Alignment(vertical='center')
for i, t in enumerate(['AP X/453, NH-66 Highway, Chandiroor P.O.,',
                       'Aroor, Alappuzha, Kerala - 688 537, India',
                       'GSTIN 32AADFP3158P1ZZ']):
    su.merge_cells(start_row=1 + i, start_column=7, end_row=1 + i, end_column=LASTC)
    c = su.cell(row=1 + i, column=7, value=t)
    c.font = font(8, color=MUTED)
    c.alignment = Alignment(horizontal='right', vertical='bottom' if i == 0 else 'top')
su.row_dimensions[4].height = 5
for col in range(1, LASTC + 1):
    su.cell(row=4, column=col).border = Border(bottom=Side(style='medium', color=BRAND_C))

su.row_dimensions[5].height = 22
su['A5'] = 'BILLS ON HAND'
su['A5'].font = font(16, bold=True)
su['A5'].alignment = Alignment(vertical='center')
su['A6'] = 'EXPORT BILLS RECEIVABLE · BILLED, RECEIVED AND BALANCE DUE'
su['A6'].font = font(8, bold=True, color=MUTED)
for r, lab, val, fmt, dv in ((5, 'AS AT', '=TODAY()', DATE_F,
                              DataValidation(type='date', operator='between',
                                             formula1='DATE(2020,1,1)', formula2='DATE(2040,12,31)')),
                             (6, "TODAY'S SPOT  US$ → ₹", SPOT, RATE,
                              DataValidation(type='decimal', operator='between',
                                             formula1='50', formula2='200'))):
    su.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
    k = su.cell(row=r, column=7, value=lab)
    k.font = font(8, bold=True, color=MUTED)
    k.alignment = Alignment(horizontal='right', vertical='center')
    v = su.cell(row=r, column=LASTC, value=val)
    v.number_format = fmt
    v.font = font(11, bold=True, color=BLUE_IN)
    v.fill = fill(YELLOW)
    v.border = box
    v.alignment = Alignment(horizontal='right', vertical='center')
    v.protection = UNLOCK
    dv.error = 'Enter a date' if r == 5 else 'Enter rupees per US dollar, e.g. 94.25'
    dv.showErrorMessage = True
    su.add_data_validation(dv)
    dv.add(f'J{r}')
su.row_dimensions[6].height = 18
wb.defined_names.add(DefinedName('AsAt', attr_text='Summary!$J$5'))
wb.defined_names.add(DefinedName('FX', attr_text='Summary!$J$6'))

def inr_short(expr):
    """₹ in lakh or crore, as text — the tiles' second line. expr is already in rupees."""
    return (f'="₹ "&IF(ABS({expr})>=1E7,TEXT(({expr})/1E7,"0.00")&" Cr",IF(ABS({expr})>=1E5,'
            f'TEXT(({expr})/1E5,"0.00")&" L",TEXT({expr},"#,##0")))')

TK = 8
su.row_dimensions[7].height = 6
tiles = [(1, 2, 'Bills on hand', f'={OPEN_N}', N0, f'="of "&{REG_N}&" on the register"'),
         (3, 4, 'Billed', f'={BILLED}', USD0, inr_short(BILLED_R)),
         (5, 7, 'Received against them', f'={RECEIVED}', USD0, inr_short(f'({BILLED_R}-{BALANCE_R})')),
         (8, 10, 'Balance receivable', f'={BALANCE}', USD0, inr_short(BALANCE_R))]
for i, (c0, c1, lab, f, fmt, sub) in enumerate(tiles):
    accent = i == 3
    for r in (TK, TK + 1, TK + 2):
        su.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
        for cc in range(c0, c1 + 1):
            su.cell(row=r, column=cc).fill = fill(DEEP if accent else WASH)
    k = su.cell(row=TK, column=c0, value=lab.upper())
    k.font = font(7, bold=True, color='CFE8F2' if accent else MUTED)
    k.alignment = Alignment(horizontal='left', indent=1, vertical='bottom')
    v = su.cell(row=TK + 1, column=c0, value=f)
    v.number_format = fmt
    v.font = font(15 if accent else 13, bold=True, color='FFFFFF' if accent else INK)
    v.alignment = Alignment(horizontal='left', indent=1, vertical='center')
    u = su.cell(row=TK + 2, column=c0, value=sub)
    u.font = font(8, bold=i > 0, color='FFFFFF' if accent else (INK if i else MUTED))
    u.alignment = Alignment(horizontal='left', indent=1, vertical='top')
    edge = Side(style='thin', color=DEEP if accent else LINE_C)
    gap = Side(style='thick', color='FFFFFF')       # white rule = gutter between tiles
    for r in (TK, TK + 1, TK + 2):
        for cc in range(c0, c1 + 1):
            su.cell(row=r, column=cc).border = Border(
                top=edge if r == TK else None, bottom=edge if r == TK + 2 else None,
                left=(gap if i else edge) if cc == c0 else None,
                right=(gap if i < 3 else edge) if cc == c1 else None)
su.row_dimensions[TK].height = 15
su.row_dimensions[TK + 1].height = 22
su.row_dimensions[TK + 2].height = 15

REGL = TK + 3
su.merge_cells(start_row=REGL, start_column=1, end_row=REGL, end_column=LASTC)
su.cell(row=REGL, column=1, value=(
    f'="Register: "&{REG_N}&" bills · "&{OPEN_N}&" on hand · "&COUNTIF({R("st")},"Realised")&" realised · "'
    f'&COUNTIF({R("st")},"Settled")&" settled · "&COUNTIF({R("st")},"Cancelled")&" cancelled"')
).font = font(8, color=MUTED)
su.row_dimensions[REGL].height = 16

def section(row, c0, c1, text):
    su.merge_cells(start_row=row, start_column=c0, end_row=row, end_column=c1)
    c = su.cell(row=row, column=c0, value=text.upper())
    c.font = font(8, bold=True, color=DEEP)
    c.alignment = Alignment(horizontal='left', indent=1 if c0 > 1 else 0, vertical='center')
    for col in range(c0, c1 + 1):
        su.cell(row=row, column=col).fill = fill(BAND)
    su.row_dimensions[row].height = 16

def subhead(row, c0, labels, right_from, height=22):
    for i, t in enumerate(labels):
        c = su.cell(row=row, column=c0 + i, value=t)
        c.font = font(7, bold=True, color='FFFFFF')
        c.fill = fill(DEEP)
        c.alignment = Alignment(horizontal='right' if c0 + i >= right_from else 'left',
                                vertical='bottom', wrap_text=True)
    su.row_dimensions[row].height = height

def zebra(rng, key_col, first):
    su.conditional_formatting.add(rng, FormulaRule(
        formula=[f'AND(${key_col}{first}<>"",MOD(ROW(),2)=0)'], fill=fill(WASH)))

def put(ref, f, fmt='General', total=False, **k):
    c = su[ref]
    c.value = f
    c.number_format = fmt
    c.font = font(9, bold=total, **k)
    return c

def total_line(row, cols):
    for col in cols:
        c = su[f'{col}{row}']
        c.border = Border(top=heavy, bottom=thin)
        c.font = font(9, bold=True)

def ranked(top, slots, word, name_key, rank_key, helper):
    """Bills, balance and share for each buyer (or item), largest first, with the rest folded."""
    for k in range(slots):
        r = top + k
        su[f'{helper}{r}'] = f'=IFERROR(MATCH(LARGE({R(rank_key)},{k + 1}),{R(rank_key)},0),"")'
        g = f'${helper}{r}=""'
        put(f'A{r}', f'=IF({g},"",INDEX({R(name_key)},${helper}{r}))')
        put(f'B{r}', f'=IF({g},"",COUNTIFS({R(name_key)},$A{r},{R("op")},1))', N0)
        put(f'C{r}', f'=IF({g},"",SUMIFS({R("ob")},{R(name_key)},$A{r}))', N2)
        put(f'D{r}', f'=IF({g},"",SUMIFS({R("obr")},{R(name_key)},$A{r}))', INR0)
        put(f'E{r}', f'=IF(OR({g},{BALANCE}=0),"",$C{r}/{BALANCE})', PCT)
        su.row_dimensions[r].height = 14
    end = top + slots - 1
    zebra(f'A{top}:E{end}', helper, top)
    su.conditional_formatting.add(f'E{top}:E{end}', DataBarRule(
        start_type='num', start_value=0, end_type='max', color='A9D3E3', showValue=True))
    o, t = end + 1, end + 2
    n = f'MAX(0,COUNT({R(rank_key)})-{slots})'
    muted = dict(italic=True, color=MUTED)
    put(f'A{o}', f'=IF({n}>0,"Other {word} ("&{n}&")","")', **muted)
    put(f'B{o}', f'=IF({n}>0,{OPEN_N}-SUM(B{top}:B{end}),"")', N0, **muted)
    put(f'C{o}', f'=IF({n}>0,{BALANCE}-SUM(C{top}:C{end}),"")', N2, **muted)
    put(f'D{o}', f'=IF({n}>0,{BALANCE_R}-SUM(D{top}:D{end}),"")', INR0, **muted)
    put(f'E{o}', f'=IF(OR({n}=0,{BALANCE}=0),"",C{o}/{BALANCE})', PCT, **muted)
    put(f'A{t}', 'TOTAL')
    put(f'B{t}', f'={OPEN_N}', N0)
    put(f'C{t}', f'={BALANCE}', N2)
    put(f'D{t}', f'={BALANCE_R}', INR0)
    put(f'E{t}', f'=IF(C{t}=0,"",1)', PCT)
    total_line(t, 'ABCDE')
    for row in (o, t):
        su.row_dimensions[row].height = 14
    return t

# ---- balance by buyer (A–E); exchange rates, then ageing, beside it (F–J)
S1 = REGL + 2
su.row_dimensions[S1 - 1].height = 6
section(S1, 1, 5, 'Balance by buyer')
section(S1, 6, LASTC, 'Exchange rates — booked forward and spot')
subhead(S1 + 1, 1, ['Buyer', 'Bills', 'Balance (US$)', 'Balance (₹)', 'Share'], 2)
subhead(S1 + 1, 6, ['Rate', 'Bills', 'Balance (US$)', '₹ per US$', 'Balance (₹)'], 7)
bs0 = S1 + 2
bt = ranked(bs0, BUYER_SLOTS, 'buyers', 'bk', 'br', 'L')

RATES = ['Forward', 'Spot', 'Not set']
for i, g in enumerate(RATES):
    r = bs0 + i
    quiet = dict(italic=True, color=MUTED) if g == 'Not set' else {}
    put(f'F{r}', g, **quiet)
    put(f'G{r}', f'=COUNTIFS({R("rg")},$F{r})', N0)
    put(f'H{r}', f'=SUMIFS({R("ob")},{R("rg")},$F{r})', N2D)
    put(f'I{r}', f'=IF(OR($H{r}=0,$J{r}=0),"",$J{r}/$H{r})', N2)
    put(f'J{r}', f'=SUMIFS({R("obr")},{R("rg")},$F{r})', INR0)
rt = bs0 + len(RATES)
put(f'F{rt}', 'TOTAL')
put(f'G{rt}', f'=SUM(G{bs0}:G{rt - 1})', N0)
put(f'H{rt}', f'=SUM(H{bs0}:H{rt - 1})', N2)
put(f'I{rt}', f'=IF(OR($H{rt}=0,{UNVALUED}>0),"",$J{rt}/$H{rt})', N2)
put(f'J{rt}', f'=SUM(J{bs0}:J{rt - 1})', INR0)
total_line(rt, 'FGHIJ')

AS = rt + 2                                      # ageing
section(AS, 6, LASTC, 'Ageing of balance')
subhead(AS + 1, 6, ['Days outstanding', 'Bills', 'Balance (US$)', '', 'Balance (₹)'], 7)
ag0 = AS + 2
AGES = ['0–30 days', '31–60 days', '61–90 days', 'Over 90 days', 'No invoice date']
for i, band in enumerate(AGES):
    r = ag0 + i
    quiet = dict(italic=True, color=MUTED) if band == 'No invoice date' else {}
    put(f'F{r}', band, **quiet)
    put(f'G{r}', f'=COUNTIFS({R("age")},$F{r})', N0)
    put(f'H{r}', f'=SUMIFS({R("ob")},{R("age")},$F{r})', N2D)
    put(f'J{r}', f'=SUMIFS({R("obr")},{R("age")},$F{r})', INR0)
at = ag0 + len(AGES)
put(f'F{at}', 'TOTAL')
put(f'G{at}', f'=SUM(G{ag0}:G{at - 1})', N0)
put(f'H{at}', f'=SUM(H{ag0}:H{at - 1})', N2)
put(f'I{at}', None)
put(f'J{at}', f'=SUM(J{ag0}:J{at - 1})', INR0)
total_line(at, 'FGHIJ')
for first, n in ((bs0, len(RATES)), (ag0, len(AGES))):
    for i in range(1, n, 2):
        for col in 'FGHIJ':
            su[f'{col}{first + i}'].fill = fill(WASH)
su.conditional_formatting.add(f'F{ag0 + 3}:J{ag0 + 3}', FormulaRule(
    formula=[f'$G{ag0 + 3}>0'], font=Font(name=FONT, size=9, bold=True, color=RED)))
if at != bt:
    raise SystemExit(f'layout: ageing total row {at} should line up with buyer total {bt}')

# ---- balance by item (A–E) and advances received (F–J)
S2 = bt + 2
su.row_dimensions[S2 - 1].height = 6
section(S2, 1, 5, 'Balance by item')
section(S2, 6, LASTC, 'Advances received')
subhead(S2 + 1, 1, ['Item', 'Bills', 'Balance (US$)', 'Balance (₹)', 'Share'], 2, height=14)
subhead(S2 + 1, 6, ['Invoice', 'Buyer', 'US$', '₹ per US$', '₹'], 8, height=14)
it0 = S2 + 2
itt = ranked(it0, ITEM_SLOTS, 'items', 'ik', 'ir', 'M')
for k in range(ADV_SLOTS):
    r = it0 + k
    su[f'N{r}'] = f'=IFERROR(SMALL({R("ak")},{k + 1}),"")'
    pick = lambda key, tail='': f'=IF($N{r}="","",INDEX({RNG(key)},$N{r}){tail})'
    put(f'F{r}', pick('inv', '&""'))
    put(f'G{r}', pick('bk'))
    put(f'H{r}', pick('adv'), N2)
    put(f'I{r}', pick('used'), RATE)
    put(f'J{r}', f'=IF(OR($N{r}="",$I{r}=""),"",$H{r}*$I{r})', INR0)
zebra(f'F{it0}:J{it0 + ADV_SLOTS - 1}', 'N', it0)
adt = it0 + ADV_SLOTS
ADV_N = f'COUNT({R("ak")})'
su.merge_cells(f'F{adt}:G{adt}')
put(f'F{adt}', f'=IF({ADV_N}=0,"None on open bills",{ADV_N}&IF({ADV_N}=1," bill"," bills")'
               f'&IF({ADV_N}>{ADV_SLOTS},", "&({ADV_N}-{ADV_SLOTS})&" not listed",""))')
put(f'H{adt}', f'=SUMIFS({R("adv")},{R("op")},1)', N2D)
put(f'I{adt}', None)
put(f'J{adt}', f'=SUMIFS({R("advr")},{R("op")},1)', INR0)
total_line(adt, 'FGHIJ')
if adt != itt:
    raise SystemExit(f'layout: advances total row {adt} should line up with item total {itt}')

gutter = Side(style='thick', color='FFFFFF')
for r in [*range(S1, bt + 1), *range(S2, itt + 1)]:
    c = su.cell(row=r, column=6)
    b = c.border
    c.border = Border(left=gutter, right=b.right, top=b.top, bottom=b.bottom)
    if r not in (S1, AS, S2):
        c.alignment = Alignment(horizontal='left', indent=1, vertical=c.alignment.vertical,
                                wrap_text=c.alignment.wrap_text)
for r in (AS, AS + 1):              # these rows are buyer rows too — keep them buyer height
    su.row_dimensions[r].height = 14

# ---- warnings — say what is wrong and where, or nothing at all
WR = itt + 1
su.merge_cells(start_row=WR, start_column=1, end_row=WR, end_column=LASTC)
flag = lambda k, text: f'IF(SUM({R(k)})>0,"Check Bills: "&SUM({R(k)})&" {text}. ","")'
su.cell(row=WR, column=1, value=(
    '=TRIM(' + flag('dp', 'rows share an invoice no')
    + '&' + flag('ms', 'bills lack an invoice no or amount')
    + '&' + flag('ov', 'bills show more received than billed')
    + '&' + flag('rx', 'bills need both a rate and Forward or Spot')
    + f'&IF(AND(FX="",{UNVALUED}>0),'
      '"Today\'s spot is blank — bills without their own rate have no rupee value.",""))')
).font = font(8, bold=True, color=RED)
su.row_dimensions[WR].height = 15

# ---- the open bills, in register order
LS = WR + 2
su.row_dimensions[LS - 1].height = 6
section(LS, 1, LASTC, 'Bills on hand')
subhead(LS + 1, 1, ['Invoice no', 'Inv. date', 'Item', 'Buyer', 'Amount (US$)', 'Received (US$)',
                    'Balance (US$)', 'Forward / Spot', '₹ per US$', 'Balance (₹)'], 5)
su.cell(row=LS + 1, column=8).alignment = Alignment(horizontal='left', indent=1, vertical='bottom', wrap_text=True)
LT = LS + 2
su.merge_cells(start_row=LT, start_column=1, end_row=LT, end_column=4)
su[f'A{LT}'] = f'="TOTAL — "&{OPEN_N}&IF({OPEN_N}=1," BILL"," BILLS")&" ON HAND"'
su[f'E{LT}'] = f'={BILLED}'
su[f'F{LT}'] = f'={RECEIVED}'
su[f'G{LT}'] = f'={BALANCE}'
su[f'I{LT}'] = f'=IF(OR({BALANCE}=0,{UNVALUED}>0),"",{BALANCE_R}/{BALANCE})'
su[f'J{LT}'] = f'={BALANCE_R}'
su[f'H{LT}'] = 'Average'
for col, fmt in zip('ABCDEFGHIJ', ('General',) * 4 + (N2, N2D, N2, 'General', N2, INR0)):
    c = su[f'{col}{LT}']
    c.number_format = fmt
    c.fill = fill(BAND)
    c.font = font(9, bold=True, color=DEEP)
    c.border = Border(bottom=heavy)
    c.alignment = (Alignment(horizontal='left', indent=1 if col == 'H' else 0, vertical='center')
                   if col in 'AH' else Alignment(horizontal='right', vertical='center'))
su.row_dimensions[LT].height = 18
ls0 = LT + 1
for k in range(LIST_SLOTS):
    r = ls0 + k
    su[f'O{r}'] = f'=IFERROR(SMALL({R("lk")},{k + 1}),"")'
    for col, key_, fmt in (('A', 'inv', 'General'), ('B', 'date', DATE_S), ('C', 'item', 'General'),
                           ('D', 'buyer', 'General'), ('E', 'amt', N2), ('F', 'rec', N2D), ('G', 'bal', N2),
                           ('H', 'rl', 'General'), ('I', 'used', RATE), ('J', 'balr', INR0)):
        inner = f'INDEX({RNG(key_)},$O{r})'         # INDEX on an empty cell yields 0, not blank
        c = put(f'{col}{r}', f'=IF($O{r}="","",IF({inner}="","",{inner}))', fmt)
        if col in 'BH':
            c.alignment = Alignment(horizontal='left', indent=1 if col == 'H' else 0)
    su.row_dimensions[r].height = 13
ls1 = ls0 + LIST_SLOTS - 1
def banded(ref, cond, **k):         # a state in a banded and a plain form: one rule settles each cell
    even = 'MOD(ROW(),2)=0'
    su.conditional_formatting.add(ref, FormulaRule(formula=[f'AND({cond},{even})'], fill=fill(WASH), stopIfTrue=True, **k))
    su.conditional_formatting.add(ref, FormulaRule(formula=[cond], stopIfTrue=True, **k))
late = f'INDEX({RNG("days")},$O{ls0})'
banded(f'A{ls0}:G{ls1}', f'AND($O{ls0}<>"",{late}<>"",{late}>90)', font=Font(name=FONT, size=9, color=RED))
banded(f'H{ls0}:J{ls1}', f'OR($H{ls0}="Not set",RIGHT($H{ls0},5)="today")',      # valued at today's spot
       font=Font(name=FONT, size=9, italic=True, color=MUTED))
zebra(f'A{ls0}:J{ls1}', 'O', ls0)
ov = ls1 + 1
su.merge_cells(start_row=ov, start_column=1, end_row=ov, end_column=LASTC)
su[f'A{ov}'] = (f'=IF({OPEN_N}>{LIST_SLOTS},"Note: "&({OPEN_N}-{LIST_SLOTS})&" more bills on hand are '
                f'not listed here — they are in the totals and on the Bills sheet.","")')
su[f'A{ov}'].font = font(8, bold=True, color=RED)
fn = ov + 1
su.merge_cells(start_row=fn, start_column=1, end_row=fn, end_column=LASTC)
su[f'A{fn}'] = (f'="Balance = amount − advance − realised. Each bill is valued at its own rate; a bill without one '
                f'(shown in grey italics) is at today\'s spot, ₹ "&IF(FX="","—",TEXT(FX,"0.00"))&". A bill leaves this '
                f'page once realised, settled or cancelled; every bill stays on the Bills sheet. Red: over 90 days. '
                f'As at "&TEXT(AsAt,"dd/mm/yyyy")&"."')
su[f'A{fn}'].font = font(7, italic=True, color=MUTED)
su[f'A{fn}'].alignment = Alignment(wrap_text=True, vertical='top')
su.row_dimensions[fn].height = 22
for col in range(1, LASTC + 1):
    su.cell(row=fn, column=col).border = Border(top=thin)

su.print_area = f'A1:J{fn}'
su.page_setup.orientation = 'portrait'
su.page_setup.paperSize = su.PAPERSIZE_A4
su.page_setup.fitToWidth = 1
su.page_setup.fitToHeight = 1
su.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
su.page_margins.left = su.page_margins.right = 0.4
su.page_margins.top = su.page_margins.bottom = 0.4
su.print_options.horizontalCentered = True

# ================================================================ Bills
bi = wb.create_sheet('Bills')
title(bi, 'BILLS REGISTER — ONE ROW PER EXPORT BILL, OPEN OR CLOSED')
bi['A3'] = (f'="As at "&TEXT(AsAt,"dd/mm/yyyy")&"   ·   Today\'s spot ₹ "&IF(FX="","not set",TEXT(FX,"0.00"))'
            f'&"   ·   On hand: "&{OPEN_N}&" bills, US$ "&TEXT({BALANCE},"#,##0.00")&"   (set the date and spot on Summary)"')
bi['A3'].font = font(9, bold=True, color=DEEP)
bi['A4'] = ('Type in the white columns (blue text). Each bill has its own rate: choose Forward or Spot and type the '
            'rate. Left blank, the bill is valued at today\'s spot. Any buyer can go with any item.')
bi['A4'].font = font(9, italic=True, color=MUTED)
bi.merge_cells(start_row=5, start_column=1, end_row=5, end_column=TYPED)
bi['A5'] = 'TYPE HERE'
bi.merge_cells(start_row=5, start_column=TYPED + 1, end_row=5, end_column=SHOWN)
bi.cell(row=5, column=TYPED + 1, value='WORKED OUT — LOCKED')
for col in range(1, SHOWN + 1):
    c = bi.cell(row=5, column=col)
    c.fill = fill(BAND if col <= TYPED else GREY)
    c.font = font(8, bold=True, color=DEEP if col <= TYPED else MUTED)
    c.alignment = Alignment(horizontal='center')
TEXT_KEYS = ('item', 'buyer', 'bank', 'rtype', 'close', 'note', 'st', 'age')
heads = [h for _, h, _ in TYPED_COLS + CALC_COLS] + [h for _, h in HELP_COLS]
for i, (k, h) in enumerate(zip(KEYS, heads), start=1):
    c = bi.cell(row=6, column=i, value=h)
    c.font = font(8, bold=True, color='FFFFFF')
    c.fill = fill(DEEP)
    c.border = box
    left = k == 'inv' or k in TEXT_KEYS
    c.alignment = Alignment(horizontal='left' if left else 'right', indent=1 if k in TEXT_KEYS else 0,
                            vertical='bottom', wrap_text=True)
bi.row_dimensions[6].height = 36
for k, _, w in TYPED_COLS + CALC_COLS:
    bi.column_dimensions[C[k]].width = w
for k, _ in HELP_COLS:
    bi.column_dimensions[C[k]].width = 9
    bi.column_dimensions[C[k]].hidden = True
for k, *_ in TYPED_COLS:          # typing stays open below the pre-ruled rows too
    bi.column_dimensions[C[k]].protection = UNLOCK

FMT = {'date': DATE_F, 'advd': DATE_F, 'reald': DATE_F, 'amt': N2, 'adv': N2, 'real': N2, 'rate': RATE,
       'used': RATE, 'val': INR, 'rec': N2D, 'bal': N2, 'balr': INR, 'days': N0}
for i in range(BILL_ROWS):
    r = B0 + i
    x = {k: f'${C[k]}{r}' for k in KEYS}              # this row's cells
    bill = BILLS[i] if i < len(BILLS) else {}
    for k, *_ in TYPED_COLS:
        c = bi.cell(row=r, column=N[k], value=bill.get(k) if bill.get(k) != '' else None)
        c.font = font(10, color=BLUE_IN)
        c.protection = UNLOCK
        c.border = box
        c.number_format = FMT.get(k, 'General')
        if k in TEXT_KEYS:
            c.alignment = Alignment(horizontal='left', indent=1)
    u = f'OR({x["inv"]}<>"",{x["amt"]}<>"")'
    first = lambda key, rank: (          # this buyer's (item's) first open row carries its total
        f'=IF({x["op"]}=1,IF(COUNTIFS(${C[key]}${B0}:{x[key]},{x[key]},${C["op"]}${B0}:{x["op"]},1)=1,'
        f'SUMIFS(${C["ob"]}${B0}:${C["ob"]}${B1},${C[key]}${B0}:${C[key]}${B1},{x[key]})-ROW()/1E9,""),"")')
    calc = {
        'used': (f'=IF(OR(NOT({u}),{x["st"]}="Cancelled"),"",IF(N({x["rate"]})>0,{x["rate"]},'
                 f'IF(AND({x["op"]}=1,FX<>""),FX,"")))'),
        'val': f'=IF(OR({x["used"]}="",{x["amt"]}=""),"",{x["amt"]}*{x["used"]})',
        'rec': f'=IF({u},N({x["adv"]})+N({x["real"]}),"")',
        'bal': (f'=IF(OR({x["st"]}="",{x["st"]}="Cancelled",{x["st"]}="Amount missing"),"",'
                f'IF(OR({x["st"]}="Realised",{x["st"]}="Settled"),0,{x["amt"]}-N({x["adv"]})-N({x["real"]})))'),
        'balr': f'=IF(OR({x["bal"]}="",{x["used"]}=""),"",{x["bal"]}*{x["used"]})',
        'st': (f'=IF(NOT({u}),"",IF({x["close"]}="Cancelled","Cancelled",IF({x["close"]}="Settled","Settled",'
               f'IF({x["amt"]}="","Amount missing",IF({x["amt"]}-N({x["adv"]})-N({x["real"]})<=0.005,"Realised",'
               f'IF(N({x["real"]})>0,"Part realised",IF(N({x["adv"]})>0,"Advance received","On hand")))))))'),
        'days': f'=IF(AND({x["op"]}=1,ISNUMBER({x["date"]})),AsAt-{x["date"]},"")',
        'age': (f'=IF({x["op"]}<>1,"",IF({x["days"]}="","No invoice date",IF({x["days"]}<=30,"0–30 days",'
                f'IF({x["days"]}<=60,"31–60 days",IF({x["days"]}<=90,"61–90 days","Over 90 days")))))'),
        'lk': f'=IF({x["op"]}=1,ROW(),"")',
        'bk': f'=IF({u},IF(TRIM({x["buyer"]})="","Buyer not noted",TRIM({x["buyer"]})),"")',
        'ik': f'=IF({u},IF(TRIM({x["item"]})="","Item not noted",TRIM({x["item"]})),"")',
        'ob': f'=IF(AND({x["op"]}=1,ISNUMBER({x["bal"]})),{x["bal"]},0)',
        'obr': f'=IF(AND({x["op"]}=1,ISNUMBER({x["balr"]})),{x["balr"]},0)',
        'br': first('bk', 'br'),
        'ir': first('ik', 'ir'),
        'op': (f'=IF(OR({x["st"]}="On hand",{x["st"]}="Advance received",{x["st"]}="Part realised",'
               f'{x["st"]}="Amount missing"),1,0)'),
        'ak': f'=IF(AND({x["op"]}=1,N({x["adv"]})>0),ROW(),"")',
        'advr': f'=IF(OR({x["ak"]}="",{x["used"]}=""),0,{x["adv"]}*{x["used"]})',
        'rg': f'=IF({x["op"]}<>1,"",IF(OR({x["rtype"]}="Forward",{x["rtype"]}="Spot"),{x["rtype"]},"Not set"))',
        # "…, today" and "Not set" are at today's spot; "Not chosen" has a rate but no kind
        'rl': (f'=IF({x["op"]}<>1,"",IF({x["rg"]}="Not set",IF(N({x["rate"]})>0,"Not chosen","Not set"),'
               f'{x["rg"]}&IF(N({x["rate"]})>0,"",", today")))'),
        'ov': (f'=IF(AND({u},{x["st"]}<>"Cancelled",ISNUMBER({x["amt"]}),'
               f'N({x["adv"]})+N({x["real"]})>{x["amt"]}+0.005),1,0)'),
        'ms': f'=IF(AND({u},OR({x["inv"]}="",{x["amt"]}="")),1,0)',
        'dp': f'=IF(AND({x["inv"]}<>"",COUNTIF(${C["inv"]}${B0}:${C["inv"]}${B1},{x["inv"]})>1),1,0)',
        # a forward needs its rate, and a typed rate needs its kind; a spot bill may wait for its rate
        'rx': (f'=IF(AND({x["op"]}=1,OR(AND({x["rtype"]}="Forward",N({x["rate"]})=0),'
               f'AND({x["rtype"]}="",N({x["rate"]})>0))),1,0)'),
    }
    for k, f in calc.items():
        c = bi.cell(row=r, column=N[k], value=f)
        if N[k] <= SHOWN:
            c.font = font(10, bold=k in ('bal', 'balr'))
            c.fill = fill(WASH)
            c.border = box
            c.number_format = FMT.get(k, 'General')
            c.alignment = (Alignment(horizontal='left', indent=1) if k in TEXT_KEYS
                           else Alignment(horizontal='right'))
        else:
            c.font = font(8, color=MUTED)

# dropdowns and type checks
col_ref = lambda k: f'{C[k]}{B0}:{C[k]}{B1}'
def dv_add(ws, refs, **k):
    dv = DataValidation(allow_blank=True, showErrorMessage=True, **k)
    ws.add_data_validation(dv)
    for ref in refs:
        dv.add(ref)
for k, name in (('item', 'Item'), ('buyer', 'Buyer'), ('bank', 'Bank')):
    dv_add(bi, [col_ref(k)], type='list', formula1=f'={name}List', errorStyle='warning',
           error=f'Not on the Lists sheet. Keep it anyway? (Add a new {name.lower()} there.)')
dv_add(bi, [col_ref('rtype')], type='list', formula1='"Forward,Spot"',
       error='Choose Forward or Spot, or leave blank')
dv_add(bi, [col_ref('close')], type='list', formula1='"Settled,Cancelled"',
       error='Choose Settled or Cancelled, or leave blank')
dv_add(bi, [col_ref('rate')], type='decimal', operator='between', formula1='50', formula2='200',
       error='Enter rupees per US dollar, e.g. 94.25')
dv_add(bi, [col_ref(k) for k in ('amt', 'adv', 'real')], type='decimal', operator='greaterThanOrEqual',
       formula1='0', error='Enter an amount in US dollars, 0 or more')
dv_add(bi, [col_ref(k) for k in ('date', 'advd', 'reald')], type='date', operator='between',
       formula1='DATE(2020,1,1)', formula2='DATE(2040,12,31)', error='Enter a date, e.g. 30/09/2026')

# colour carries the state; the Status column always says it in words
def cf(ref, formula, **k):
    bi.conditional_formatting.add(ref, FormulaRule(formula=[formula], **k))
y = {k: f'${C[k]}{B0}' for k in KEYS}
f10 = lambda **k: Font(name=FONT, size=10, **k)
whole = f'A{B0}:{get_column_letter(SHOWN)}{B1}'
cf(col_ref('inv'), f'{y["dp"]}=1', fill=fill(PINK), font=f10(bold=True, color=RED), stopIfTrue=True)
cf(col_ref('inv'), f'AND({y["inv"]}="",{y["amt"]}<>"")', fill=fill(PINK))
cf(col_ref('amt'), f'AND({y["inv"]}<>"",{y["amt"]}="")', fill=fill(PINK))
cf(col_ref('adv'), f'{y["ov"]}=1', fill=fill(PINK))
cf(col_ref('real'), f'{y["ov"]}=1', fill=fill(PINK))
cf(col_ref('rtype'), f'AND({y["rx"]}=1,{y["rtype"]}="")', fill=fill(PINK))
cf(col_ref('rate'), f'AND({y["rx"]}=1,N({y["rate"]})=0)', fill=fill(PINK))
cf(whole, f'{y["st"]}="Cancelled"', font=f10(color='9AA8AF', strike=True))
cf(col_ref('st'), f'{y["st"]}="Realised"', font=f10(bold=True, color=GREEN))
cf(whole, f'OR({y["st"]}="Realised",{y["st"]}="Settled")', font=f10(color='7B8E97'))
cf(f'{C["days"]}{B0}:{C["age"]}{B1}', f'AND(ISNUMBER({y["days"]}),{y["days"]}>90)', font=f10(bold=True, color=RED))
for k in ('used', 'val', 'balr'):                 # at today's spot until the bill has its own rate
    cf(col_ref(k), f'AND({y["op"]}=1,N({y["rate"]})=0)', font=f10(italic=True, color=MUTED))

bi.freeze_panes = f'B{B0}'
bi.auto_filter.ref = f'A6:{get_column_letter(SHOWN)}{B1}'
bi.print_title_rows = '6:6'
bi.page_setup.orientation = 'landscape'
bi.page_setup.paperSize = bi.PAPERSIZE_A4
bi.page_setup.fitToWidth = 1
bi.page_setup.fitToHeight = 0
bi.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# ================================================================ Lists
li = wb.create_sheet('Lists')
title(li, 'LISTS — THE DROPDOWNS ON THE BILLS SHEET')
li['A3'] = 'Three separate lists — names side by side are not linked. Any buyer can go with any item.'
li['A3'].font = font(9, italic=True, color=MUTED)
for name, col in LIST_COLS.items():
    L_ = get_column_letter(col)
    c = li.cell(row=4, column=col, value=name)
    c.font = font(9, bold=True, color='FFFFFF')
    c.fill = fill(DEEP)
    c.border = box
    c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    li.column_dimensions[L_].width = 28 if name == 'Buyer' else 22
    li.column_dimensions[L_].protection = UNLOCK
    for i in range(LIST_ROWS):
        c = li.cell(row=L0 + i, column=col, value=LISTS[name][i] if i < len(LISTS[name]) else None)
        c.font = font(10, color=BLUE_IN)
        c.border = box
        c.protection = UNLOCK
        c.alignment = Alignment(horizontal='left', indent=1)
    li.conditional_formatting.add(f'{L_}{L0}:{L_}{L1}', FormulaRule(      # the same name twice
        formula=[f'AND({L_}{L0}<>"",COUNTIF({L_}${L0}:{L_}${L1},{L_}{L0})>1)'],
        fill=fill(PINK), font=f10(color=RED)))
    wb.defined_names.add(DefinedName(f'{name}List', attr_text=(
        f'OFFSET(Lists!${L_}${L0},0,0,MAX(1,COUNTA(Lists!${L_}${L0}:${L_}${L1})),1)')))
for gapc in 'BD':
    li.column_dimensions[gapc].width = 5
li.row_dimensions[4].height = 20
li.freeze_panes = f'A{L0}'
li.page_setup.paperSize = li.PAPERSIZE_A4
li.page_setup.fitToWidth, li.page_setup.fitToHeight = 1, 0
li.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# ================================================================ Read me
rm = wb.create_sheet('Read me', 0)
title(rm, 'BILLS REGISTER — HOW IT WORKS')
rm.column_dimensions['A'].width = 2
rm.column_dimensions['B'].width = 112
lines = [
    ('h', 'Every day, on the Bills sheet'),
    ('p', '•  New bill raised — next empty row: invoice no, invoice date, item, buyer, bank, amount (US$).'),
    ('p', '•  Exchange rate — each bill has its own. Rate booked: Forward, and the booked rate. No booking: Spot, and the'),
    ('p', '    rate when the bank converts it. Until a rate is typed the bill is valued at today\'s spot, in grey italics.'),
    ('p', '•  Advance received — on that bill\'s row: Advance received (US$) and Advance date.'),
    ('p', '•  Payment realised — Realised (US$) and Realised date. When advance + realised reaches the amount,'),
    ('p', '    the bill turns Realised and leaves the Summary. A part payment leaves it open as Part realised.'),
    ('p', '•  Finished with, but the amounts do not add up or were not typed (the bank paid short, or the bill has dropped'),
    ('p', '    off your list) — Close as: Settled. To bring a bill back, clear that cell.'),
    ('p', '•  Bill raised in error or withdrawn — Close as: Cancelled. It stays on the sheet, struck through,'),
    ('p', '    and counts nowhere. Partners can still see that it existed.'),
    ('p', '•  A wrong figure — click the cell and type over it. A line typed by mistake (never a real bill) —'),
    ('p', '    select its cells from Invoice no to Note and press Delete. The empty row is ignored.'),
    ('n', ''),
    ('h', 'For the partners — the Summary sheet'),
    ('p', '"As at" shows today\'s date by itself. Type a date to report as at another day; type =TODAY() to go back.'),
    ('p', 'Type today\'s spot rate in the yellow cell. It values only the bills that have no rate of their own yet;'),
    ('p', 'a bill with its own rate never moves. Every rupee total is added up bill by bill.'),
    ('p', '"Exchange rates" shows how much is booked forward, how much is at spot, and the average rate of each.'),
    ('p', 'For the PDF — Windows: File ▸ Export ▸ Create PDF/XPS. Mac: File ▸ Save As ▸ PDF ▸ Sheet. One A4 page.'),
    ('n', ''),
    ('h', 'Items, buyers and banks — the Lists sheet'),
    ('p', 'Three separate lists that feed the dropdowns. Any buyer can take any item, so a name goes in once and is never'),
    ('p', 'paired with an item. A name typed twice turns pink. The Summary totals buyers and items separately.'),
    ('n', ''),
    ('h', 'Status — worked out, never typed'),
    ('p', 'On hand — nothing received yet.'),
    ('p', 'Advance received — an advance, no realisation yet.'),
    ('p', 'Part realised — some of the bill realised, balance still due.'),
    ('p', 'Amount missing — an invoice no with no amount yet; still listed, so it is not forgotten.'),
    ('p', 'These four are the bills on hand, and the only ones the Summary counts.'),
    ('p', 'Realised — advance + realised covers the amount. Shown grey.'),
    ('p', 'Settled — closed as Settled. Shown grey; the register keeps the bill, with whatever was typed.'),
    ('p', 'Cancelled — closed as Cancelled. Shown grey and struck through.'),
    ('n', ''),
    ('h', 'Checks that flag themselves'),
    ('p', 'Pink on Bills, and a red line on Summary, when: two rows share an invoice no; a row has an amount but no invoice'),
    ('p', 'no, or the reverse; more has been received than billed; a Forward has no rate, or a rate has no Forward or Spot.'),
    ('p', 'A bill over 90 days old shows red. Ageing needs the invoice date.'),
    ('n', ''),
    ('h', 'What can be typed into — everything else is locked'),
    ('b', "'Bills' — the white columns, Invoice no to Note.   'Lists' — items, buyers and banks."),
    ('y', "'Summary' — the two yellow cells: As at, and today's spot."),
    ('p', 'Formulas, headings and formatting are protected, and rows cannot be deleted, so the register'),
    ('p', 'cannot be broken by accident. Filtering the Bills sheet still works — filter Status to see one kind.'),
    ('p', 'To print the register itself, filter Status and untick (Blanks) first, so the empty rows stay off the paper.'),
]
if LOADED:
    lines += [('n', ''), ('h', 'As loaded'), ('p', LOADED),
              ('p', 'Invoice dates and exchange rates were not on that list — type them on Bills.')]
r = 4
for kind, text in lines:
    c = rm.cell(row=r, column=2, value=text)
    c.font = (font(10, bold=True, color=DEEP) if kind == 'h' else
              font(10, bold=True, color=BLUE_IN) if kind in 'by' else font(10))
    if kind == 'y':
        rm.cell(row=r, column=1).fill = fill(YELLOW)   # a chip in the gutter
    r += 1
rm.print_area = f'A1:B{r}'
rm.page_setup.fitToWidth = 1
rm.page_setup.fitToHeight = 1
rm.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# ---------------------------------------------------------------- protection
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
    ws.protection.password = PASSWORD
    ws.protection.sheet = True
    ws.protection.enable()
    for flag_ in ('formatCells', 'formatColumns', 'formatRows', 'insertRows', 'insertColumns',
                  'deleteRows', 'deleteColumns', 'insertHyperlinks', 'sort', 'pivotTables',
                  'objects', 'scenarios'):
        setattr(ws.protection, flag_, True)
    ws.protection.autoFilter = False
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = False
wb.security = WorkbookProtection(workbookPassword=PASSWORD, lockStructure=True)
wb.active = wb.index(su)
wb.save(OUT)
print(f'wrote {OUT}: {len(BILLS)} bills; ' + ', '.join(f'{len(v)} {k.lower()}s' for k, v in LISTS.items())
      + f'; spot {SPOT}')
if ON_HAND:
    print(f'on-hand list: {len(added_on)} added, {len(updated)} updated, {len(closed_off)} closed as ' + ('paid' if PAID else 'Settled'))
