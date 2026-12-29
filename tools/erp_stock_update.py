#!/usr/bin/env python3
"""
AAG Inventory Dashboard — unattended refresh, run by GitHub Actions (.github/workflows/stock-refresh.yml).

Every run:
  1. logs in to the ERP with the account in the ERP_BASE_URL / ERP_USERNAME / ERP_PASSWORD secrets
  2. exports ST_StockRemainingReport as of today (Bangkok time)  -> sku/latest.json.gz + sku/latest_meta.json
  3. if last month is not on the dashboard yet, exports it as of its last day
                                                                 -> sku/YYYY-MM.json.gz + the month appended in index.html

The raw export (.xlsx) stays on the runner and is never committed. Nothing is written unless
every check for that part passes; a failed check ends the run with "STOP: ..." and a non-zero exit code.

Record schema of the sku files: [loc, catCode, catName, itemCode, itemName, unit, qty, amt]
"""
import sys, os, re, io, json, gzip, argparse, calendar, datetime

TRACKED = ['SMM-1952','SMM-1953','SMM-2103','SMM-2107','SMM-2115','SMM-2211','SMM-2213','SMM-2319',
           'SMM-2408','SMM-2412','SMM-2513','SMC','SMF','SMM','SMP','SMS']
MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
BKK = datetime.timezone(datetime.timedelta(hours=7))
REPORT = 'ST_StockRemainingReport'
D = lambda o: json.dumps(o, ensure_ascii=False, separators=(',', ':'))

class Stop(Exception):
    pass

def rnd(v):
    v = round(v, 2)
    return int(v) if v == int(v) else v

# ---------------------------------------------------------------- ERP
def erp_login():
    import requests
    base = os.environ.get('ERP_BASE_URL', '').rstrip('/')
    user, pw = os.environ.get('ERP_USERNAME', ''), os.environ.get('ERP_PASSWORD', '')
    if not (base and user and pw):
        raise Stop('ERP_BASE_URL / ERP_USERNAME / ERP_PASSWORD secrets are not all set')
    s = requests.Session()
    s.headers.update({'User-Agent': 'AAG-Inventory-Dashboard-Refresh/1.0'})
    r = s.get(f'{base}/Login', timeout=60); r.raise_for_status()
    m = re.search(r"initialize\('([^']*)','([^']*)','([^']*)','([^']*)'\)", r.text)
    if not m:
        raise Stop('could not read the login page (its structure may have changed)')
    tid, vid, token, tokenl = m.groups()
    def vltoken():
        r = s.get(f'{base}/api/apiauthenticationv3/getvltoken', params={'tid': tid}, timeout=60); r.raise_for_status()
        return (r.json() or {}).get('token', '')
    payload = {'u': user, 'p': pw, 'pi': '', 'rc': '', 'gi': '', 'ti': tid, 't1': token, 't2': vltoken(),
               'vu': tokenl, 'lo': '', 'lm': '', 'crm': 0}
    def prelogin():
        r = s.post(f'{base}/api/apiauthenticationv3/prelogin', json=payload, timeout=60); r.raise_for_status()
        res = r.json() or {}
        if res.get('m'):
            raise Stop('ERP login was rejected (check the username and password secrets)')
        return res
    res = prelogin()
    if res.get('clo'):                      # another session of this account is open: confirm and take over
        payload.update({'t2': vltoken(), 'lo': res.get('lo', ''), 'lm': res.get('lm', '')})
        res = prelogin()
    if res.get('clm'):
        raise Stop('ERP asked for an MFA code - this account cannot be used unattended')
    if not res.get('t'):
        raise Stop('ERP login returned no token')
    r = s.get(f'{base}/av3/v', params={'token': res['t'], 'returnUri': ''}, timeout=60); r.raise_for_status()
    return s, base

def erp_export(sess, base, day):
    body = {'parameters': json.dumps({'o': [day.strftime('%d/%m/%Y'), '', '', '']}), 'reportId': REPORT,
            'tmpltId': 0, 'tmpltPath': REPORT, 'tmpltFileName': REPORT}
    r = sess.post(f'{base}/api/apigeneralreport/GeneralReportExportToolBar', json=body, timeout=600)
    if r.status_code != 200 or 'spreadsheetml' not in (r.headers.get('content-type') or '') or len(r.content) < 500000:
        raise Stop(f'export as of {day} failed (HTTP {r.status_code}, {len(r.content)} bytes)')
    return r.content

# ---------------------------------------------------------------- export -> records
def read_export(xlsx_bytes, want_day):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    asof = None
    for r in wb['_Filter'].iter_rows(values_only=True):
        if r and r[0] == 'Date' and r[1]:
            d, m, y = str(r[1]).split(' ')[0].split('/')
            asof = datetime.date(int(y), int(m), int(d))
    if asof != want_day:
        raise Stop(f'export as-of date is {asof}, expected {want_day}')
    ws = wb[[s for s in wb.sheetnames if s != '_Filter'][0]]
    rows = [r for r in ws.iter_rows(min_row=2, values_only=True) if r[1] is not None]    # drops the grand-total trailer
    new_smm = sorted({r[1] for r in rows if str(r[1]).startswith('SMM-') and r[1] not in TRACKED})
    if new_smm:
        raise Stop(f'new SMM- location(s) in the export, ask the owner before adding: {new_smm}')
    recs = [[r[1], r[5], r[6], r[8], r[9], r[10], r[11], r[13] or 0]
            for r in rows if r[1] in TRACKED and (r[11] or 0) != 0]
    if len(recs) < 5000:
        raise Stop(f'only {len(recs)} records for the 16 warehouses - export looks incomplete')
    return recs

def gz_of(recs):
    return gzip.compress(D(recs).encode('utf-8'), compresslevel=9, mtime=0)

# ---------------------------------------------------------------- daily "latest"
def build_latest(repo, recs, day, now):
    meta = {'asOf': day.isoformat(), 'generatedAt': now.strftime('%Y-%m-%dT%H:%M:%S+07:00'),
            'rows': len(recs), 'amount': round(sum(r[7] for r in recs), 2), 'source': 'github-actions'}
    os.makedirs(os.path.join(repo, 'sku'), exist_ok=True)
    open(os.path.join(repo, 'sku', 'latest.json.gz'), 'wb').write(gz_of(recs))
    open(os.path.join(repo, 'sku', 'latest_meta.json'), 'wb').write((json.dumps(meta, ensure_ascii=False, indent=1) + '\n').encode('utf-8'))
    print(f"latest: as of {day}, {len(recs):,} records, amount {meta['amount']:,.2f}")

# ---------------------------------------------------------------- month-end
def month_target(today):
    first = today.replace(day=1)
    last = first - datetime.timedelta(days=1)
    return last, f'{last:%Y-%m}', f'{MON[last.month-1]} {last.year}'

def page_last_month(html):
    m = re.search(r'^const MONTHS = (\[.*?\]);', html, re.M)
    if not m:
        raise Stop('index.html: const MONTHS not found')
    return json.loads(m.group(1))[-1]

def patch_index(html, recs, label, prev):
    """Append one month to LOC_DATA / CAT_DATA and the three month lists. Returns (new_html, summary lines)."""
    loc = {}; cat = {}
    for r in recs:
        a = loc.setdefault(r[0], [0, 0]); a[0] += r[6]; a[1] += r[7]
        p = (r[1] or '')[:5]
        if p != 'RM.AA':
            c = cat.setdefault(p, [0, 0]); c[0] += r[6]; c[1] += r[7]
    out = html
    m = re.search(r'^const LOC_DATA = (\[.*\]);$', html, re.M)
    L = json.loads(m.group(1)) if m else None
    if not m or D(L) != m.group(1) or len(L) != len(TRACKED):
        raise Stop('index.html: LOC_DATA layout changed')
    summary = []
    for code, e in zip(TRACKED, L):
        last = e['months'][-1]
        if last['month'] != prev:
            raise Stop(f'index.html: last month for {code} is {last["month"]}, expected {prev}')
        q, am = loc.get(code, [0, 0])
        e['months'].append({'month': label, 'qty': rnd(q), 'amount': rnd(am), 'diff': rnd(am - last['amount'])})
        summary.append(f'{code:9} {last["amount"]:>16,.2f} -> {rnd(am):>16,.2f}  ({am-last["amount"]:+,.2f})')
    summary.append(f'TOTAL     {sum(e["months"][-2]["amount"] for e in L):>16,.2f} -> {sum(e["months"][-1]["amount"] for e in L):>16,.2f}')
    out = out.replace(m.group(1), D(L), 1)
    m = re.search(r'^const CAT_DATA = (\[.*\]);$', out, re.M)
    C = json.loads(m.group(1)) if m else None
    if not m or D(C) != m.group(1):
        raise Stop('index.html: CAT_DATA layout changed')
    unknown = [k for k in cat if k not in [e['code'] for e in C]]
    if unknown:
        raise Stop(f'category prefix not on the dashboard: {unknown}')
    for e in C:
        if e['months'][-1]['m'] != prev:
            raise Stop(f'index.html: last month for category {e["code"]} is not {prev}')
        q, am = cat.get(e['code'], [0, 0]); e['months'].append({'m': label, 'qty': rnd(q), 'amount': rnd(am)})
    out = out.replace(m.group(1), D(C), 1)
    for name, sep in [('MONTHS', ','), ('CAT_MONTHS', ', '), ('ALL_MONTHS_PIVOT', ', ')]:
        m = re.search(r'^const %s = (\[.*?\]);' % name, out, re.M)
        if not m or json.loads(m.group(1))[-1] != prev:
            raise Stop(f'index.html: {name} does not end with {prev}')
        out = out[:m.start(1)] + m.group(1)[:-1] + sep + f'"{label}"]' + out[m.end(1):]
    if not out.rstrip().endswith('</html>'):
        raise Stop('index.html: unexpected end of file')
    return out, summary

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--repo', default='.')
    ap.add_argument('--today', help='YYYY-MM-DD, for testing')
    ap.add_argument('--offline-daily', help='use this .xlsx instead of exporting (testing)')
    ap.add_argument('--offline-month', help='use this .xlsx instead of exporting (testing)')
    ap.add_argument('--skip-daily', action='store_true')
    a = ap.parse_args()
    now = datetime.datetime.now(BKK)
    today = datetime.date.fromisoformat(a.today) if a.today else now.date()
    failed = []
    sess = base = None
    def export(day, offline):
        nonlocal sess, base
        if offline:
            return open(offline, 'rb').read()
        if sess is None:
            sess, base = erp_login()
        return erp_export(sess, base, day)

    # 1) daily latest
    if not a.skip_daily:
        try:
            build_latest(a.repo, read_export(export(today, a.offline_daily), today), today, now)
        except Stop as e:
            failed.append(f'daily: {e}'); print(f'STOP (daily): {e}')
        except Exception as e:                                   # network errors etc. - never print response bodies
            failed.append(f'daily: {type(e).__name__}'); print(f'STOP (daily): {type(e).__name__}')

    # 2) month-end, only when last month is missing from the page
    try:
        idx = os.path.join(a.repo, 'index.html')
        html = open(idx, encoding='utf-8').read()
        last_day, key, label = month_target(today)
        on_page = page_last_month(html)
        if on_page == label:
            print(f'month-end: {label} is already on the dashboard')
        else:
            pl = (last_day.replace(day=1) - datetime.timedelta(days=1))
            prev = f'{MON[pl.month-1]} {pl.year}'
            if on_page != prev:
                raise Stop(f'dashboard ends at {on_page}; expected {prev} before adding {label} (a month was skipped)')
            recs = read_export(export(last_day, a.offline_month), last_day)
            new_html, summary = patch_index(html, recs, label, prev)
            open(os.path.join(a.repo, 'sku', f'{key}.json.gz'), 'wb').write(gz_of(recs))
            open(idx, 'w', encoding='utf-8', newline='\n').write(new_html)
            print(f'month-end: added {label} (as of {last_day}), {len(recs):,} records'); print('\n'.join(summary))
    except Stop as e:
        failed.append(f'month-end: {e}'); print(f'STOP (month-end): {e}')
    except Exception as e:
        failed.append(f'month-end: {type(e).__name__}'); print(f'STOP (month-end): {type(e).__name__}')

    if failed:
        sys.exit(1)

if __name__ == '__main__':
    main()
