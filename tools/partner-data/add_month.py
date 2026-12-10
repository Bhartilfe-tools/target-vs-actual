"""Add one month to partner-data.js from the monthly "Partner wise 13M to 61M ... Closing" snapshot workbook.

Snapshot layout (one sheet): a Banca block and a CAB block. Per cohort the columns are
Base | Plan | Actual | Final | Curr DRR | Exp DRR | VoP | YOY | LY ; the month's persistency is "Final"
(VoP = Final - Plan and YOY = Final - LY in the sheet), "LY" is the same month last year.

Usage: python3 add_month.py <snapshot.xlsx> <Mon'YY> [partner-data.js] [--use-file-ly]
(--use-file-ly: where the file's LY differs from last year's month on the site, take the file's LY.)
Writes partner-data.js in place and prints every check; fix the workbook and rerun if a check fails.
"""
import json, re, sys
import openpyxl

SRC, MONTH = sys.argv[1], sys.argv[2]
ARGS = [a for a in sys.argv[3:] if not a.startswith('--')]
JS = ARGS[0] if ARGS else '../../partner-data.js'
USE_FILE_LY = '--use-file-ly' in sys.argv
LY_MONTH = MONTH[:-2] + '%02d' % (int(MONTH[-2:]) - 1)

COHORT_COLS = {  # cohort -> (base, final, ly) column letters
    '13M': ('C', 'F', 'K'), '25M': ('N', 'Q', 'V'), '37M': ('X', 'AA', 'AF'),
    '49M': ('AH', 'AK', 'AP'), '61M': ('AR', 'AU', 'AZ'),
}
# snapshot spelling -> name used on the site (same partner as in earlier months)
NAMES = {
    'KARNATAKA BANK LTD': 'Karnataka Bank', 'UNITY': 'Unity Bank', 'UTKARSH BANK': 'Utkarsh Bank',
    'SBM BANK': 'SBM Bank', 'AU BANK/FINCARE': 'AU Small Finance', 'FINCARE BANK': 'Fincare Bank',
    'SHIVALIK BANK': 'Shivalik Bank', 'PASCHIM BANGA GRAMIN BANK': 'Paschim Banga Bank',
    'IIFL': 'IIFL', 'SPARK': 'Spark PWM Pvt Ltd', 'BLUECHIP': 'Bluechip', 'INTEGRATED': 'Integrated',
    'CENTRUM': 'Centrum', 'NUVAMA': 'Nuvama', 'MUTHOOT': 'Muthoot', 'NANESH': 'Nanesh', '360 ONE': '360 One',
    'V-PROTECT': 'V-Protect', 'PROSALES': 'Prosales', 'BFSI': 'BFSI', 'SRIDHAR': 'Sridhar', 'RAP': 'RAP',
    'OTHERS': 'Others',
}
# In 13M, Fincare's book ran off by Jun'26 and AU Small Finance started Jul'26; the sheet's "AU Bank/Fincare" row
# continues AU Small Finance, while its LY is Fincare's (already on the site under Fincare Bank): no LY fill for it.
NO_LY_FILL = {'AU Small Finance'}
SUBTOTALS = {'ACTIVE PARTNER': 'Active', 'INACTIVE PARTNER': 'Inactive'}

def num(v):
    if v is None: return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip().replace(',', '')
    try: return float(s)
    except ValueError: return None

ws = openpyxl.load_workbook(SRC, data_only=True).worksheets[0]
cell = lambda col, r: ws[f'{col}{r}'].value

# locate blocks by their header rows
blocks = {}
for r in range(1, ws.max_row + 1):
    b = str(cell('B', r) or '').strip().upper()
    if b == 'BANCA PARTNER NAME': blocks['Banca'] = r
    if b == 'CAB PARTNER NAME': blocks['CAB'] = r
assert set(blocks) == {'Banca', 'CAB'}, f'header rows not found: {blocks}'

s = open(JS, encoding='utf-8').read()
data = json.loads(s[s.index('{'): s.rstrip().rindex(';')])
issues, added = [], 0
if MONTH not in data['months']: data['months'].append(MONTH)

for ch, hdr in blocks.items():
    rows, totals = [], {}
    for r in range(hdr + 1, ws.max_row + 1):
        raw = str(cell('B', r) or '').strip()
        if not raw: break
        key = raw.upper()
        if key.startswith('TOTAL'):
            for c, (bc, fc, lc) in COHORT_COLS.items(): totals[c] = (num(cell(bc, r)), num(cell(fc, r)), num(cell(lc, r)))
            break
        if key in SUBTOTALS:   # subtotal rows: CAB's active / inactive split, handled below
            continue
        if key not in NAMES:
            issues.append(f'{ch}: new partner name "{raw}" - add it to NAMES'); continue
        # Banca repeats the partner name in column M for 25M-61M, and it can differ from column B
        # (13M "AU Bank/Fincare" vs 25M+ "FINCARE BANK"): use it for those cohorts
        alt = str(cell('M', r) or '').strip().upper()
        if alt and alt not in NAMES: issues.append(f'{ch}: new partner name "{alt}" - add it to NAMES')
        rows.append((r, {c: NAMES.get(alt, NAMES[key]) if (c != '13M' and alt) else NAMES[key] for c in COHORT_COLS}, None))
    if ch == 'CAB':  # rows before the "Active Partner" subtotal are active
        sub = [r for r in range(hdr + 1, ws.max_row + 1) if str(cell('B', r) or '').strip().upper() == 'ACTIVE PARTNER'][0]
        rows = [(r, n, 'Active' if r < sub else 'Inactive') for r, n, _ in rows]

    for c, (bc, fc, lc) in COHORT_COLS.items():
        co = data['channels'][ch].setdefault(c, {'total': {}, 'partners': []})
        byname = {p['name']: p for p in co['partners']}
        sb = sw = 0.0
        for r, names, ccat in rows:
            name = names[c]
            base, fin, ly = num(cell(bc, r)), num(cell(fc, r)), num(cell(lc, r))
            if base and fin is not None:
                p = byname.get(name)
                if p is None:
                    p = {'name': name, 's': {}}; co['partners'].append(p); byname[name] = p
                    issues.append(f'{ch} {c}: "{name}" is new in this cohort (first month {MONTH})')
                rec = [round(base, 4), round(fin * 100, 2)] + ([ccat] if ccat else [])
                p['s'][MONTH] = rec; added += 1
                sb += base; sw += base * fin
            # LY check against the month already on the site
            if ly is not None and (base or ly):
                p = byname.get(name)
                old = p['s'].get(LY_MONTH) if p else None
                if old is None:
                    if p is not None and ly > 0 and name not in NO_LY_FILL:
                        p['s'][LY_MONTH] = [0, round(ly * 100, 2)] + ([ccat] if ccat else [])
                        issues.append(f'{ch} {c} {name}: no {LY_MONTH} on the site; LY {ly*100:.2f}% taken from this file (row % only)')
                elif abs(old[1] - ly * 100) > 0.06:
                    issues.append(f'{ch} {c} {name}: LY in file {ly*100:.2f}% vs {LY_MONTH} on site {old[1]:.2f}%'
                                  + (' -> file LY used' if USE_FILE_LY else ''))
                    if USE_FILE_LY: old[1] = round(ly * 100, 2)
        tb, tf, tl = totals.get(c, (None, None, None))
        if tb and tf is not None:
            co['total'][MONTH] = [round(tb, 4), round(tf * 100, 2)]
            if abs(sb - tb) > 0.05: issues.append(f'{ch} {c}: partners add to {sb:.2f} Cr, total row {tb:.2f} Cr')
            elif sb and abs(sw / sb - tf) > 0.002: issues.append(f'{ch} {c}: base-weighted partners {sw/sb*100:.2f}% vs total {tf*100:.2f}%')
            oldt = co['total'].get(LY_MONTH)
            if tl is not None and oldt and abs(oldt[1] - tl * 100) > 0.06:
                issues.append(f'{ch} {c}: total LY in file {tl*100:.2f}% vs {LY_MONTH} on site {oldt[1]:.2f}%')
        print(f'{ch} {c}: {MONTH} total {tb and round(tb,2)} Cr / {tf and round(tf*100,2)}%  (partners {sb:.2f} Cr)')

data['source'] = re.sub(r"data up to \w+'\d\d", f'data up to {MONTH}', data.get('source', '')) or f'data up to {MONTH}'
head = s[: s.index('window.PARTNER_PERSISTENCY')]
open(JS, 'w', encoding='utf-8').write(head + 'window.PARTNER_PERSISTENCY = ' + json.dumps(data, separators=(',', ':')) + ';\n')
print(f'\n{added} partner-months written for {MONTH}.  Checks ({len(issues)}):')
for i in issues: print(' -', i)
