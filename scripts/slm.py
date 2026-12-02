#!/usr/bin/env python3
"""serial-license-mismatch: build the Asset Summary sheet from a Fortinet asset export.

Plain Python 3 + openpyxl. Runs wherever it is invoked (the user's machine or the
agent's sandbox). The only network call is an optional GET of Fortinet's public
lifecycle CSV from GitHub; no customer data is sent anywhere.

Usage:
  python3 slm.py SOURCE.xlsx --customer "Acme Corp" [--out-dir DIR]
                 [--serial-only] [--replace]
                 [--lifecycle-csv PATH | --no-lifecycle]

Exit codes:
  0  workbook written and verified
  2  required headers missing (not a recognised export)
  3  serial-only export detected and --serial-only not given (ask the user first)
  4  'Asset Summary' sheet already exists and --replace not given (ask the user first)
  5  verification failed

stdout is a single JSON object with counts only. It never contains serial numbers,
so it is safe to pass back to a model.
"""
import argparse, csv, datetime, io, json, os, re, sys, urllib.request, zipfile
from collections import Counter, defaultdict

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.workbook.views import BookView
from openpyxl.worksheet.table import Table, TableStyleInfo

LC_BASE = 'https://raw.githubusercontent.com/jclark1978/fortinet-eol/main/data/'
FULL = ['Serial Number', 'Product Model', 'Description', 'Unit Expiration Date', 'Registration Date',
        'Support Type', 'Support Level', 'Activation Date', 'Expiration Date']
SERIAL_ONLY = FULL[:5]
SHEET = 'Asset Summary'
DF = 'mm/dd/yy'
EPOCH = datetime.date(1899, 12, 30)


def out_json(code, **kw):
    print(json.dumps(dict(status=code, **kw), indent=1, default=str))
    sys.exit({'ok': 0, 'missing_headers': 2, 'serial_only': 3, 'sheet_exists': 4, 'verify_failed': 5}[code])


def nd(v):
    """Normalise a date cell: datetime, Excel serial number, yyyy-mm-dd text, 'No coverage'."""
    if v is None:
        return None
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, (int, float)):
        return EPOCH + datetime.timedelta(days=int(v))
    s = str(v).strip()
    if not s or s.lower() == 'no coverage':
        return None
    if re.fullmatch(r'\d+(\.\d+)?', s):
        return EPOCH + datetime.timedelta(days=int(float(s)))
    for f in ('%Y-%m-%d', '%m/%d/%Y', '%m/%d/%y'):
        try:
            return datetime.datetime.strptime(s[:10], f).date()
        except ValueError:
            pass
    return None


def out_name(customer, src):
    clean = re.sub(r'[/\\:*?"<>|]', '', customer).strip()
    m = re.search(r'(\d{1,2})_(\d{1,2})_(\d{4})', os.path.basename(src))
    d = datetime.date(int(m[3]), int(m[1]), int(m[2])) if m else datetime.date.today()
    return f'{clean}-Products_{d:%m_%d_%Y}.xlsx', d


# ---------------------------------------------------------------- analysis
def analyze(ws, serial_only):
    rows = ws.iter_rows(values_only=True)
    hdr = [str(h).strip() if h is not None else '' for h in next(rows)]
    idx = {h: i for i, h in enumerate(hdr)}
    n = rtf = 0
    serials, lic = {}, defaultdict(list)
    for r in rows:
        sn = r[idx['Serial Number']]
        if sn is None or str(sn).strip() == '':
            continue
        n += 1
        sn = str(sn).strip()
        if sn not in serials:
            serials[sn] = dict(model=r[idx['Product Model']], desc=r[idx['Description']],
                               reg=nd(r[idx['Registration Date']]), unit=nd(r[idx['Unit Expiration Date']]))
        if serial_only:
            continue
        lvl = str(r[idx['Support Level']] or '').strip()
        if lvl.lower() == 'return to factory':
            rtf += 1
            continue
        lic[sn].append(dict(type=r[idx['Support Type']], level=lvl, exp=nd(r[idx['Expiration Date']])))

    outliers = []
    for sn, s in serials.items():
        if serial_only:
            s['common'] = s['unit']
            continue
        L = lic.get(sn, [])
        dates = [l['exp'] for l in L if l['exp']]
        common = None
        if dates:
            c = Counter(dates)
            top = max(c.values())
            cands = [d for d, k in c.items() if k == top]
            if len(cands) == 1:
                common = cands[0]
            else:
                fw = [l['exp'] for l in L
                      if str(l['type']).strip() == 'Firmware & General Updates' and l['exp'] in cands]
                common = fw[0] if fw else max(cands)
        s['common'] = common
        if len({l['exp'] for l in L}) > 1:
            for l in L:
                if l['exp'] != common:
                    outliers.append(dict(sn=sn, model=s['model'], type=l['type'], level=l['level'],
                                         exp=l['exp'], common=common))
    return n, rtf, serials, outliers


# ---------------------------------------------------------------- lifecycle
def fetch(url):
    with urllib.request.urlopen(url, timeout=30) as r:
        return r.read().decode('utf-8')


def lifecycle(models, csv_path, disabled):
    """Exact (case-insensitive) model match against the hardware lifecycle CSV."""
    if disabled:
        return {}, None, 'disabled'
    feed_date = None
    try:
        if csv_path:
            text = open(csv_path, encoding='utf-8').read()
        else:
            text = fetch(LC_BASE + 'hardware/all.csv')
            try:
                feed_date = json.loads(fetch(LC_BASE + 'index.json'))['datasets']['hardware']['feed_last_build_date']
            except Exception:
                pass
    except Exception as e:
        return {}, None, f'unavailable: {e.__class__.__name__}'
    by = {}
    for r in csv.DictReader(io.StringIO(text)):
        by[(r.get('model') or '').strip().lower()] = r
    out = {}
    for m in models:
        r = by.get(str(m).strip().lower())
        if r:
            out[m] = {k: nd(r.get(k)) for k in ('end_of_order', 'last_service_extension', 'end_of_support')}
    return out, feed_date, 'ok'


# ---------------------------------------------------------------- build
def build(wb, src_ws, serials, outliers, LC, title, serial_only):
    ws = wb.create_sheet(SHEET, index=wb.sheetnames.index(src_ws.title) + 1)
    ws['A1'] = title
    ws['A1'].font = Font(bold=True, size=11)
    center = Alignment(horizontal='center')

    def banner(rng, text, fill):
        ws.merge_cells(rng)
        c = ws[rng.split(':')[0]]
        c.value = text
        c.font = Font(bold=True, size=14, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=fill)
        c.alignment = Alignment(horizontal='center', vertical='center')

    def table(name, ref, style):
        t = Table(displayName=name, ref=ref)
        t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
        ws.add_table(t)

    def hdrs(row, col, names):
        for i, h in enumerate(names):
            ws.cell(row, col + i, h)

    # Table 1: Asset Report
    banner('A2:F2', 'Asset Report', '4F81BD')
    hdrs(3, 1, ['Serial Number', 'Product Model', 'Description', 'Unit Expiration Date', 'Quarter', 'Registration Date'])
    ser = sorted(serials.items(), key=lambda kv: (kv[1]['common'] is None, kv[1]['common'] or datetime.date.min, kv[0]))
    ue = 'tblSerials[[#This Row],[Unit Expiration Date]]'
    qf = f'=IF({ue}="","","Q"&ROUNDUP(MONTH({ue})/3,0)&" "&YEAR({ue}))'
    for r, (sn, s) in enumerate(ser, start=4):
        ws.cell(r, 1, sn)
        ws.cell(r, 2, s['model'])
        ws.cell(r, 3, s['desc'])
        ws.cell(r, 4, s['common']).number_format = DF
        ws.cell(r, 5, qf)
        ws.cell(r, 6, s['reg']).number_format = DF
    end1 = 3 + len(ser)
    table('tblSerials', f'A3:F{end1}', 'TableStyleMedium2')

    # Table 2: Asset Count
    banner('H2:L2', 'Asset Count', '9BBB59')
    hdrs(3, 8, ['Product Model', 'Count', 'End of Order', 'Last Service Extension', 'End of Support'])
    models = sorted({s['model'] for _, s in ser}, key=lambda m: (
        (0, LC[m]['end_of_order'] or datetime.date.max, str(m)) if m in LC else (1, datetime.date.min, str(m).lower())))
    for r, m in enumerate(models, start=4):
        ws.cell(r, 8, m)
        ws.cell(r, 9, '=COUNTIF(tblSerials[Product Model],tblAssetCount[[#This Row],[Product Model]])').alignment = center
        l = LC.get(m, {})
        for j, k in enumerate(('end_of_order', 'last_service_extension', 'end_of_support')):
            ws.cell(r, 10 + j, l.get(k)).number_format = DF
    end2 = 3 + len(models)
    table('tblAssetCount', f'H3:L{end2}', 'TableStyleMedium4')

    # Table 3: Renewal Schedule
    banner('N2:O2', 'Renewal Schedule', 'C0504D')
    hdrs(3, 14, ['Quarter', 'Count'])
    qs = sorted({(d.year, (d.month - 1) // 3 + 1) for d in (s['common'] for _, s in ser) if d})
    quarters = [f'Q{q} {y}' for y, q in qs]
    r = 4
    for q in quarters:
        ws.cell(r, 14, q)
        ws.cell(r, 15, '=COUNTIF(tblSerials[Quarter],tblRenewals[[#This Row],[Quarter]])').alignment = center
        r += 1
    no_cov = sum(1 for _, s in ser if s['common'] is None)
    if no_cov:
        ws.cell(r, 14, 'No coverage')
        ws.cell(r, 15, '=COUNTBLANK(tblSerials[Unit Expiration Date])').alignment = center
        r += 1
    end3 = r - 1
    table('tblRenewals', f'N3:O{end3}', 'TableStyleMedium3')

    # Table 4: Licenses Expiring Off-Cycle
    b4 = max(end2, end3) + 3
    banner(f'H{b4}:M{b4}', 'Licenses Expiring Off-Cycle', 'C0504D')
    h4r = b4 + 1
    hdrs(h4r, 8, ['Serial Number', 'Product Model', 'Support Type', 'Support Level', 'License Expiration', 'Serial Expiration'])
    outl = sorted(outliers, key=lambda o: (o['exp'] or datetime.date.max, o['sn']))
    r = h4r + 1
    if serial_only:
        ws.cell(r, 8, 'Not available: this export has no per-serial license entitlements (Support Type / Expiration Date)')
        r += 1
    elif not outl:
        ws.cell(r, 8, 'No mismatched serials found')
        r += 1
    for o in outl:
        ws.cell(r, 8, o['sn'])
        ws.cell(r, 9, o['model'])
        ws.cell(r, 10, o['type'])
        ws.cell(r, 11, o['level'])
        ws.cell(r, 12, o['exp']).number_format = DF
        ws.cell(r, 13, o['common']).number_format = DF
        r += 1
    end4 = r - 1
    table('tblOutliers', f'H{h4r}:M{end4}', 'TableStyleMedium3')

    # Year-band conditional formatting
    bands = [('{y}<YEAR(TODAY())', 'FFFFFF', '666666'), ('{y}=YEAR(TODAY())', '9C0006', 'FFC7CE'),
             ('{y}=YEAR(TODAY())+1', '9C6500', 'FFEB9C'), ('{y}>YEAR(TODAY())+1', '006100', 'C6EFCE')]

    def yr(rng, cell, yexpr):
        for test, font, fill in bands:
            ws.conditional_formatting.add(rng, FormulaRule(
                formula=[f'IFERROR(AND({cell}<>"",{test.format(y=yexpr)}),FALSE)'],
                font=Font(color=font), fill=PatternFill('solid', fgColor=fill, bgColor=fill)))

    yr(f'D4:D{end1}', 'D4', 'YEAR(D4)')
    yr(f'E4:E{end1}', 'E4', 'VALUE(RIGHT(E4,4))')
    yr(f'J4:L{end2}', 'J4', 'YEAR(J4)')
    yr(f'N4:N{end3}', 'N4', 'VALUE(RIGHT(N4,4))')
    yr(f'O4:O{end3}', '$N4', 'VALUE(RIGHT($N4,4))')
    s4 = h4r + 1
    if outl:
        yr(f'L{s4}:M{end4}', f'L{s4}', f'YEAR(L{s4})')

    # Accent4 look on serials that appear in both tblSerials and tblOutliers
    acc = dict(font=Font(color='FFFFFF'), fill=PatternFill('solid', fgColor='8064A2', bgColor='8064A2'))
    ws.conditional_formatting.add(f'A4:A{end1}', FormulaRule(formula=[f'COUNTIF($H${s4}:$H${end4},A4)>0'], **acc))
    ws.conditional_formatting.add(f'H{s4}:H{end4}', FormulaRule(formula=[f'COUNTIF($A$4:$A${end1},H{s4})>0'], **acc))

    for k, v in dict(A=18, B=28, C=18, D=20, E=13, F=19, G=3, H=28, I=16, J=18,
                     K=22, L=18, M=17, N=13, O=8).items():
        ws.column_dimensions[k].width = v
    ws.freeze_panes = 'A4'
    ws.sheet_view.showGridLines = False

    # Open straight to Asset Summary; source sheet hidden (not veryHidden)
    src_ws.sheet_state = 'hidden'
    src_ws.sheet_view.tabSelected = False
    ws.sheet_view.tabSelected = True
    i = wb.sheetnames.index(SHEET)
    wb.active = i
    wb.views = [BookView(activeTab=i, firstSheet=i)]

    return dict(t1=len(ser), t2=len(models), t3=end3 - 3, t4=end4 - h4r, quarters=quarters, no_coverage=no_cov,
                models=models, t4_banner_row=b4)


# ---------------------------------------------------------------- verify
def verify(path, expect, serial_only):
    problems = []
    wb = openpyxl.load_workbook(path)
    ws = wb[SHEET]
    want = dict(tblSerials=expect['t1'], tblAssetCount=expect['t2'], tblRenewals=expect['t3'], tblOutliers=expect['t4'])
    for name, n in want.items():
        if name not in ws.tables:
            problems.append(f'{name} missing')
            continue
        a, b = ws.tables[name].ref.split(':')
        rows = int(re.sub(r'\D', '', b)) - int(re.sub(r'\D', '', a))
        if rows != n:
            problems.append(f'{name} has {rows} rows, expected {n}')
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith('#') or '[@[' in c.value):
                problems.append(f'bad value at {c.coordinate}')
    if wb.worksheets[0].sheet_state != 'hidden':
        problems.append('source sheet not hidden')
    x = zipfile.ZipFile(path).read('xl/workbook.xml').decode()
    if f'activeTab="{wb.sheetnames.index(SHEET)}"' not in x:
        problems.append('activeTab not set to Asset Summary')
    return problems


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('source')
    ap.add_argument('--customer', required=True)
    ap.add_argument('--out-dir', default='.')
    ap.add_argument('--serial-only', action='store_true', help='user confirmed continuing with a serial-only export')
    ap.add_argument('--replace', action='store_true', help='user confirmed replacing an existing Asset Summary sheet')
    ap.add_argument('--lifecycle-csv', help='local copy of fortinet-eol data/hardware/all.csv (offline use)')
    ap.add_argument('--no-lifecycle', action='store_true')
    a = ap.parse_args()

    wb = openpyxl.load_workbook(a.source)
    src_ws = wb.worksheets[0]
    hdr = {str(c.value).strip() for c in next(src_ws.iter_rows(min_row=1, max_row=1)) if c.value is not None}
    if not set(SERIAL_ONLY) <= hdr:
        out_json('missing_headers', missing=[h for h in SERIAL_ONLY if h not in hdr])
    shape = 'full' if set(FULL) <= hdr else 'serial_only'
    if shape == 'serial_only' and not a.serial_only:
        out_json('serial_only', message='Export has no Support Type / Expiration Date columns. Ask the user before continuing.')
    if SHEET in wb.sheetnames:
        if not a.replace:
            out_json('sheet_exists', message=f"'{SHEET}' already exists. Ask the user before replacing it.")
        del wb[SHEET]

    serial_only = shape == 'serial_only'
    n, rtf, serials, outliers = analyze(src_ws, serial_only)
    models = sorted({s['model'] for s in serials.values()}, key=str)
    LC, feed_date, lc_status = lifecycle(models, a.lifecycle_csv, a.no_lifecycle)

    fname, pull = out_name(a.customer, a.source)
    title = f'{fname}  |  Pull date: {pull:%m/%d/%Y}'
    info = build(wb, src_ws, serials, outliers, LC, title, serial_only)
    os.makedirs(a.out_dir, exist_ok=True)
    path = os.path.abspath(os.path.join(a.out_dir, fname))
    wb.save(path)

    problems = verify(path, info, serial_only)
    q_counts = Counter(f'Q{(s["common"].month - 1) // 3 + 1} {s["common"].year}' for s in serials.values() if s['common'])
    result = dict(
        output=path, shape=shape, rows=n, return_to_factory_excluded=rtf, unique_serials=len(serials),
        mismatch_serials=len({o['sn'] for o in outliers}), odd_licenses=len(outliers),
        odd_by_support_type=dict(Counter(str(o['type']) for o in outliers)),
        odd_by_model=dict(Counter(str(o['model']) for o in outliers)),
        serials_without_date=info['no_coverage'],
        top_renewal_quarters=q_counts.most_common(3),
        lifecycle_status=lc_status, lifecycle_feed_date=feed_date,
        models_without_lifecycle=[m for m in info['models'] if m not in LC],
        table_rows=dict(asset_report=info['t1'], asset_count=info['t2'], renewal_schedule=info['t3'],
                        off_cycle=info['t4']),
        problems=problems)
    out_json('verify_failed' if problems else 'ok', **result)


if __name__ == '__main__':
    main()
