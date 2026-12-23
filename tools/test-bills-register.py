#!/usr/bin/env python3
"""Checks the bills register against the same arithmetic done here in Python.

    python tools/test-bills-register.py register.xlsx WORKDIR [path/to/recalc.py]

Three cases, each recalculated in LibreOffice and read back:

  as given   the register as it stands
  a day      rates typed forward and spot, a forward with no rate, a rate with no
             kind, a spot bill waiting for its rate, an advance, a part payment, a
             bill paid in full, a cancellation, a settled bill reopened, a buyer
             taking a second item, a repeated invoice no, a missing amount, dates
  crowded    45 bills, 14 buyers and 8 items at different rates, more than the
             Summary lists, and no spot rate: totals must still be whole
"""
import sys, os, json, glob, shutil, subprocess, datetime as dt, warnings
from concurrent.futures import ProcessPoolExecutor
from multiprocessing import get_context
from openpyxl import load_workbook
warnings.filterwarnings('ignore')
SRC, WORK = sys.argv[1], sys.argv[2]
RC = sys.argv[3] if len(sys.argv) > 3 else next(iter(
    glob.glob('/mnt/skills/public/xlsx/scripts/recalc.py') +
    glob.glob(os.path.expanduser('~/.claude/skills/**/xlsx/scripts/recalc.py'), recursive=True)))
os.makedirs(WORK, exist_ok=True)
HEAD, B0 = 6, 7
fail = []

def cols(ws):
    return {str(ws.cell(row=HEAD, column=c).value): c for c in range(1, ws.max_column + 1)}

def typed(path):
    ws = load_workbook(path)['Bills']
    h = cols(ws)
    want = dict(inv='Invoice no', date='Invoice date', item='Item', buyer='Buyer', amt='Amount (US$)',
                kind='Forward / Spot', rate='Exchange rate (₹/US$)', adv='Advance received (US$)',
                real='Realised (US$)', close='Close as')
    out = []
    for r in range(B0, ws.max_row + 1):
        b = {k: ws.cell(row=r, column=h[t]).value for k, t in want.items()}
        if b['inv'] or b['amt'] is not None:
            out.append(dict(b, row=r))
    return out

def model(path, asat, spot):
    bills = typed(path)
    for b in bills:
        adv, real, amt = b['adv'] or 0, b['real'] or 0, b['amt']
        b['st'] = ('Cancelled' if b['close'] == 'Cancelled' else 'Settled' if b['close'] == 'Settled'
                   else 'Amount missing' if amt is None else 'Realised' if amt - adv - real <= .005
                   else 'Part realised' if real else 'Advance received' if adv else 'On hand')
        b['open'] = b['st'] in ('On hand', 'Advance received', 'Part realised', 'Amount missing')
        b['bal'] = (amt or 0) - adv - real if b['open'] and amt is not None else 0
        b['used'] = b['rate'] or (spot if b['open'] else None)
        b['inr'] = b['bal'] * (b['used'] or 0)
        b['group'] = b['kind'] if b['kind'] in ('Forward', 'Spot') else 'Not set'
        d = (asat - b['date'].date()).days if b['date'] else None
        b['age'] = ('No invoice date' if d is None else '0–30 days' if d <= 30 else '31–60 days' if d <= 60
                    else '61–90 days' if d <= 90 else 'Over 90 days')
    return bills, [b for b in bills if b['open']]

def check(tag, path, asat, spot, warn=()):
    bills, op = model(path, asat, spot)
    v = load_workbook(path, data_only=True)
    su, bi = v['Summary'], v['Bills']
    h = cols(bi)
    g = lambda ref: su[ref].value
    blank = lambda x: x in (None, '')
    def eq(name, got, want, tol=.011):
        ok = (blank(got) if want is None else got == want if isinstance(want, str)
              else isinstance(got, (int, float)) and abs(got - want) <= tol)
        if not ok:
            fail.append(f'[{tag}] {name}: got {got!r}, want {want!r}')
    find = lambda text, col='A', start=1: next(r for r in range(start, 140) if str(g(f'{col}{r}') or '').startswith(text))
    usd, inr = sum(b['bal'] for b in op), sum(b['inr'] for b in op)
    billed = sum(b['amt'] or 0 for b in op)
    eq('tile: on hand', g('A9'), len(op)); eq('tile: billed', g('C9'), billed)
    eq('tile: received', g('E9'), billed - usd); eq('tile: balance', g('H9'), usd)
    short = lambda x: f'₹ {x/1e7:.2f} Cr' if x >= 1e7 else f'₹ {x/1e5:.2f} L' if x >= 1e5 else f'₹ {x:,.0f}'
    eq('tile: balance ₹', g('H10'), short(inr))
    count = lambda s: sum(b['st'] == s for b in bills)
    eq('register line', g('A11'), f"Register: {len(bills)} bills · {len(op)} on hand · {count('Realised')} realised · "
                                  f"{count('Settled')} settled · {count('Cancelled')} cancelled")
    for b in bills:
        eq(f'Bills {b["inv"]} status', bi.cell(row=b['row'], column=h['Status']).value, b['st'])
        if b['open'] and b['amt'] is not None:
            eq(f'Bills {b["inv"]} balance ₹', bi.cell(row=b['row'], column=h['Balance (₹)']).value,
               b['inr'] if b['used'] else None)
    def table(first, slots, field, none):
        t = {}
        for b in op:
            e = t.setdefault((b[field] or '').strip() or none, [0, 0, 0, b['row']])
            e[0] += 1; e[1] += b['bal']; e[2] += b['inr']
        rank = sorted(t.items(), key=lambda kv: (-round(kv[1][1], 2), kv[1][3]))
        for k in range(slots):
            r = first + k
            n, e = rank[k] if k < len(rank) else (None, [None] * 3)
            for col, w in zip('ABCD', (n, *e[:3])):
                eq(f'{field} table {col}{r}', g(f'{col}{r}'), w)
        rest = rank[slots:]
        for col, i in (('B', 0), ('C', 1), ('D', 2)):
            eq(f'{field} other {col}', g(f'{col}{first + slots}'), sum(e[i] for _, e in rest) if rest else None)
        eq(f'{field} total US$', g(f'C{first + slots + 1}'), usd); eq(f'{field} total ₹', g(f'D{first + slots + 1}'), inr)
    table(15, 11, 'buyer', 'Buyer not noted')
    item0 = find('Item') + 1
    table(item0, 5, 'item', 'Item not noted')
    def right(first, field, names):
        for i, n in enumerate(names):
            r, m = first + i, [b for b in op if b[field] == n]
            eq(f'{field} label', g(f'F{r}'), n); eq(f'{n} bills', g(f'G{r}'), len(m))
            eq(f'{n} US$', g(f'H{r}'), sum(b['bal'] for b in m)); eq(f'{n} ₹', g(f'J{r}'), sum(b['inr'] for b in m))
    right(15, 'group', ['Forward', 'Spot', 'Not set'])
    for i, n in enumerate(['Forward', 'Spot', 'Not set']):
        m = [b for b in op if b['group'] == n]; u = sum(b['bal'] for b in m)
        eq(f'{n} average rate', g(f'I{15 + i}'), sum(b['inr'] for b in m) / u if u and all(b['used'] for b in m) else None)
    whole = all(b['used'] for b in op)
    eq('average rate, total', g('I18'), inr / usd if whole else None)
    right(find('Days outstanding', 'F') + 1, 'age', ['0–30 days', '31–60 days', '61–90 days', 'Over 90 days', 'No invoice date'])
    adv = [b for b in op if b['adv']]
    for k in range(6):
        b = adv[k] if k < len(adv) else None
        r = item0 + k
        eq(f'advance {k+1} invoice', g(f'F{r}'), b['inv'] if b else None)
        eq(f'advance {k+1} US$', g(f'H{r}'), b['adv'] if b else None)
        eq(f'advance {k+1} ₹', g(f'J{r}'), b['adv'] * b['used'] if b and b['used'] else None)
    eq('advances ₹', g(f'J{item0 + 6}'), sum(b['adv'] * (b['used'] or 0) for b in adv))
    top = find('TOTAL — ')
    eq('list average', g(f'I{top}'), inr / usd if whole else None)
    eq('list total US$', g(f'G{top}'), usd); eq('list total ₹', g(f'J{top}'), inr)
    for k in range(32):
        r = top + 1 + k
        b = op[k] if k < len(op) else None
        label = b and (('Not chosen' if b['rate'] else 'Not set') if b['group'] == 'Not set'
                       else b['group'] + ('' if b['rate'] else ', today'))
        for col, w in (('A', b and b['inv']), ('C', b and b['item']), ('D', b and b['buyer']), ('H', label),
                       ('I', b and b['used']), ('J', b and b['amt'] is not None and b['used'] and b['inr'] or None)):
            eq(f'list {col}{r}', g(f'{col}{r}'), w)
    eq('overflow note', bool(g(f'A{top + 33}')), len(op) > 32)
    w = g(f'A{item0 + 7}') or ''
    if bool(w) != bool(warn) or any(x not in w for x in warn):
        fail.append(f'[{tag}] warning line: {w!r}, want {warn}')
    print(f'  {tag:9} {len(bills):3} bills, {len(op):2} on hand, US$ {usd:>14,.2f}  ₹ {inr:>16,.2f}'
          f'   average {f"₹ {inr/usd:.4f}" if whole else "blank"}' + (f'\n            warns: {w}' if w else ''))
    return bills, op

def recalc(p):
    out = subprocess.run([sys.executable, RC, p, '280'], capture_output=True, text=True).stdout
    j = json.loads(out[out.index('{'):])
    if j.get('status') != 'success' or j.get('total_errors'):
        fail.append(f'recalc {p}: {j}')

def case(name, edit, spot, warn=()):
    p = os.path.join(WORK, name.replace(' ', '-') + '.xlsx')
    wb = load_workbook(SRC)
    wb['Summary']['J5'] = asat = dt.date(2026, 12, 23)
    wb['Summary']['J6'] = spot
    h = cols(wb['Bills'])
    def put(row, **k):
        for t, x in k.items():
            wb['Bills'].cell(row=row, column=h[{'inv': 'Invoice no', 'date': 'Invoice date', 'item': 'Item',
                'buyer': 'Buyer', 'amt': 'Amount (US$)', 'kind': 'Forward / Spot', 'rate': 'Exchange rate (₹/US$)',
                'adv': 'Advance received (US$)', 'real': 'Realised (US$)', 'close': 'Close as'}[t]]).value = x
    edit(put)
    wb.save(p)
    recalc(p)
    check(name, p, asat, spot, warn)
    return fail

row = {b['inv']: b['row'] for b in typed(SRC)}
last = max(row.values())
opened = [b['inv'] for b in model(SRC, dt.date(2026, 12, 23), 94)[1]]
closed = [i for i in row if i not in opened]


def day(put):
    o = [row[i] for i in opened]
    put(o[0], kind='Forward', rate=95.1275, date=dt.datetime(2026, 9, 1))
    put(o[1], kind='Forward', rate=94.60, date=dt.datetime(2026, 10, 20), adv=5000)
    put(o[2], kind='Spot', rate=93.85, date=dt.datetime(2026, 11, 30), real=30000)
    put(o[3], kind='Spot')                                   # waiting for its rate
    put(o[4], kind='Forward')                                # booked, rate not typed: flagged
    put(o[5], rate=94.2)                                     # rate, but neither forward nor spot: flagged
    put(o[6], kind='Spot', rate=93.9, real=49880)            # paid in full
    put(o[7], close='Cancelled')
    put(o[8], item='Tuna')                                   # a shrimp buyer taking tuna
    put(row[closed[0]], close=None, real=None)               # a closed bill brought back
    put(row[closed[1]], real=100, close='Settled')           # paid short, nothing more to come
    put(last + 1, inv='PEI/77/2026-27', item='Shrimp', buyer='Zoom', amt=60000, kind='Forward', rate=95.5)
    put(last + 2, inv='PEI/77/2026-27', item='Mackerel', buyer='Koyo', amt=1000)      # repeated number
    put(last + 3, inv='PEI/78/2026-27', item='Tuna', buyer='Irfan')                   # amount to come
DAY_WARNS = ('2 rows share an invoice no', '1 bills lack an invoice no or amount',
             '2 bills need both a rate and Forward or Spot')

def crowd(put):
    for i in range(35):
        put(last + 1 + i, inv=f'PEI/{200 + i}/2026-27', item=f'Item {i % 8}', buyer=f'Buyer {i % 14:02d}',
            amt=20000 + 731.25 * i, kind='Forward' if i % 3 else 'Spot', rate=92 + i * 0.1125, adv=500 if i % 4 == 0 else None)
def run_case(i):
    return case(*CASES[i])

CASES = [('as given', lambda put: None, 94, ()), ('a day', day, 94.35, DAY_WARNS),
         ('crowded', crowd, None, ("Today's spot is blank",))]
with ProcessPoolExecutor(len(CASES), mp_context=get_context('fork')) as pool:
    for job in [pool.submit(run_case, i) for i in range(len(CASES))]:
        fail += job.result()

# ---------------------------------------------------------------- locks, dropdowns, separate lists
wb = load_workbook(SRC)
bi, su, li = wb['Bills'], wb['Summary'], wb['Lists']
h = cols(bi)
for t in ('Invoice no', 'Item', 'Buyer', 'Bank', 'Forward / Spot', 'Exchange rate (₹/US$)', 'Note'):
    for r in (B0, B0 + 999):
        if bi.cell(row=r, column=h[t]).protection.locked: fail.append(f'Bills {t} row {r} should take typing')
for t in ('Rate used', 'Balance (₹)', 'Status', 'List key'):
    if not bi.cell(row=B0, column=h[t]).protection.locked: fail.append(f'Bills {t} should be locked')
for ref, locked in (('J5', False), ('J6', False), ('H9', True), ('I15', True)):
    if su[ref].protection.locked != locked: fail.append(f'Summary {ref} locked = {not locked}')
if not (wb.security and wb.security.lockStructure) or not all(ws.protection.sheet for ws in wb): fail.append('a lock is missing')
for col in 'ACE':
    names = [str(li[f'{col}{r}'].value).strip().upper() for r in range(5, 105) if li[f'{col}{r}'].value]
    if len(names) != len(set(names)): fail.append(f'Lists {col} holds a name twice')
if any(li[f'{c}{r}'].value for c in 'BD' for r in range(4, 105)): fail.append('Lists: the gaps between lists are not empty')
kinds = {str(d.sqref): d.type for d in bi.data_validations.dataValidation}
print('  dropdowns and checks on Bills:', len(kinds))
print('\n'.join(fail) if fail else 'all checks passed')
sys.exit(bool(fail))
