"""PMO Manager: local-only, zero third-party Python dependencies."""
import calendar
import quarterly
import hana_fx
import billing_tracker
import invoice_export
import entity_bulk
import issued_invoices
import statement_export
import csv
import hashlib
import io
import json
import os
import re
import sqlite3
import threading
import webbrowser
import zipfile
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit, parse_qs, unquote
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / 'data'
DATA_DIR.mkdir(exist_ok=True)
DB_PATH = DATA_DIR / 'pmo.db'
STATIC_DIR = ROOT / 'static'
# Lets an open browser tab notice that the program was updated.
VERSION = (re.findall(r'app\.js\?v=([\d.]+)', (STATIC_DIR/'index.html').read_text(encoding='utf-8')) or [''])[0]
HOST = '127.0.0.1'
PORT = int(os.getenv('PMO_PORT', '8765'))
MAX_BYTES = 35 * 1024 * 1024
CLIENTS = ('화학','엔솔','이노텍','전자','마그나','LX판토스','LX세미콘','LX인터내셔널','MMA')
DATA_START_ROW = 3  # XML reader also needs LG Electronics row 3
MAX_DATA_ROW = 10000
# Company name is in C for Chemical/Ensol and in P for Innotek.
# All imported rows start at row 4. Innotek has no discount or HQ aggregate.
AMOUNT_COLUMNS = {
    '화학': {'subscription': 16, 'addon': 17, 'discount': 18, 'total': 19},
    '엔솔': {'subscription': 17, 'addon': 19, 'discount': None, 'total': 20},
    '이노텍': {'subscription': 11, 'addon': 12, 'discount': None, 'total': 13},
    '전자': {'subscription': 12, 'addon': 14, 'discount': 13, 'total': 16},
    '마그나': {'subscription': 11, 'addon': 13, 'discount': None, 'total': 15},
    # LX: W original fee, X fee after discount, Y specialty SM, Z addon, AA total.
    # DB subscription=W and discount=(X-W), so specialty SM is never double counted.
    'LX판토스': {'subscription': 23, 'addon': 26, 'discount': None, 'total': 27},
    'LX세미콘': {'subscription': 23, 'addon': 26, 'discount': None, 'total': 27},
    'LX인터내셔널': {'subscription': 23, 'addon': 26, 'discount': None, 'total': 27},
    'MMA': {'subscription': 16, 'addon': 18, 'discount': None, 'total': 19},
}
NAME_COLUMNS = {'화학':3,'엔솔':4,'이노텍':16,'전자':3,'마그나':2,'LX판토스':3,'LX세미콘':4,'LX인터내셔널':4,'MMA':1}
CODE_COLUMNS = {'화학':2,'엔솔':3,'이노텍':2,'전자':3,'마그나':2,'LX판토스':3,'LX세미콘':3,'LX인터내셔널':3,'MMA':1}
REGION_COLUMNS = {'화학':1,'엔솔':1,'이노텍':1,'전자':2,'마그나':1,'LX판토스':None,'LX세미콘':None,'LX인터내셔널':None,'MMA':None}
FIRST_ROWS = {'화학':4,'엔솔':3,'이노텍':4,'전자':3,'마그나':3,'LX판토스':3,'LX세미콘':3,'LX인터내셔널':3,'MMA':3}
SHARED_ELECTRON_CLIENTS = ('전자',)
NET_SUBSCRIPTION_CLIENTS = ('엔솔', '마그나', 'LX판토스', 'LX세미콘', 'LX인터내셔널')
LX_CLIENTS = ('LX판토스','LX세미콘','LX인터내셔널')
AMOUNT_LABELS = {'subscription':'구독료','addon':'부가서비스','discount':'할인','special_sm':'특화 SM 비용','total':'Total'}

NS = {'x': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'p': 'http://schemas.openxmlformats.org/package/2006/relationships'}


def db():
    conn = sqlite3.connect(DB_PATH, timeout=10)
    conn.row_factory = sqlite3.Row
    conn.execute('PRAGMA foreign_keys=ON')
    conn.execute('PRAGMA busy_timeout=10000')
    return conn


def init_db():
    with db() as c:
        c.executescript('''
        CREATE TABLE IF NOT EXISTS billing(
          client TEXT NOT NULL, period TEXT NOT NULL, company_code TEXT NOT NULL,
          region TEXT NOT NULL, company_name TEXT NOT NULL,
          subscription TEXT NOT NULL, addon TEXT NOT NULL, discount TEXT NOT NULL,
          total TEXT NOT NULL, headquarters INTEGER NOT NULL DEFAULT 0,
          source_row INTEGER NOT NULL, updated_at TEXT NOT NULL,
          PRIMARY KEY(client,period,company_code));
        CREATE TABLE IF NOT EXISTS changes(
          id INTEGER PRIMARY KEY AUTOINCREMENT, client TEXT,period TEXT,company_code TEXT,
          old_json TEXT,new_json TEXT,changed_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS imports(
          id INTEGER PRIMARY KEY AUTOINCREMENT,client TEXT,period TEXT,filename TEXT,
          file_sha256 TEXT,source_sheet TEXT,rows_imported INTEGER,changed_rows INTEGER,
          imported_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS hq_checks(
          client TEXT,period TEXT,source_amount TEXT,calculated_amount TEXT,
          updated_at TEXT,PRIMARY KEY(client,period));
        CREATE TABLE IF NOT EXISTS notes(
          id INTEGER PRIMARY KEY AUTOINCREMENT,day TEXT NOT NULL,client TEXT NOT NULL DEFAULT '',
          title TEXT NOT NULL,body TEXT NOT NULL DEFAULT '',status TEXT NOT NULL DEFAULT 'todo',
          created_at TEXT NOT NULL,updated_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS task_status(
          task_key TEXT PRIMARY KEY,completed INTEGER NOT NULL DEFAULT 0,notes TEXT NOT NULL DEFAULT '',
          updated_at TEXT NOT NULL);
        ''')
        # Existing databases migrate additively: never overwrite or drop billing rows.
        if 'special_sm' not in {x[1] for x in c.execute('PRAGMA table_info(billing)')}:
            c.execute("ALTER TABLE billing ADD COLUMN special_sm TEXT NOT NULL DEFAULT '0'")
        quarterly.setup(c)
        billing_tracker.setup(c)
        invoice_export.setup(c)
        issued_invoices.setup(c)
        statement_export.setup(c)


def iso_now():
    return datetime.now().isoformat(timespec='seconds')


def money(v, required=False):
    """Parse numeric Excel values and accounting-formatted text amounts.

    XLSX cell number formats (such as accounting backslash or ₩) are display-only;
    when a cell is actually saved as text, strip only known currency marks.
    """
    if v is None or str(v).strip() == '':
        if required:
            raise ValueError('금액 셀에 계산된 값이 없습니다. Excel에서 수식 재계산 후 저장하세요.')
        return '0'

    raw = str(v).strip()
    # Currency symbol / won sign can be displayed as a backslash depending
    # on the Windows font/locale. Some accounting sheets store it as text.
    s = re.sub(r'[\s\u00a0\u202f\u2007\u2009]', '', raw)
    s = s.replace('₩', '').replace('￦', '').replace('\\', '')
    if s.endswith('원'):
        s = s[:-1]
    s = s.replace(',', '')

    # Accounting zero placeholders: ₩ - / \ - / ( - ) / en/em dash.
    if s in ('-', '–', '—', '−', '') or s in ('(-)', '(–)', '(—)'):
        return '0'
    if s.startswith('(') and s.endswith(')'):
        s = '-' + s[1:-1]
    s = s.replace('−', '-')

    try:
        d = Decimal(s)
    except InvalidOperation:
        raise ValueError('숫자 형식이 아닌 금액: ' + raw[:40])
    if not d.is_finite():
        raise ValueError('유효하지 않은 금액')
    formatted = format(d, 'f')
    return formatted.rstrip('0').rstrip('.') if '.' in formatted else formatted


def norm_month(s):
    if not re.fullmatch(r'20\d{2}\.(0[1-9]|1[0-2])', str(s)):
        raise ValueError('청구월은 YYYY.MM 형식이어야 합니다.')
    return s


def colnum(cellref):
    match = re.match(r'([A-Z]+)', cellref)
    if not match:
        return -1
    n = 0
    for ch in match.group(1):
        n = n * 26 + ord(ch) - 64
    return n


def client_name(value):
    if value not in CLIENTS:
        raise ValueError('등록 가능한 회사: ' + ', '.join(CLIENTS))
    return value


def month_span(start, end):
    start, end = norm_month(start), norm_month(end)
    if start > end:
        raise ValueError('시작 연월이 종료 연월보다 늦습니다.')
    y, m = map(int, start.split('.'))
    out = []
    while f'{y:04d}.{m:02d}' <= end:
        out.append(f'{y:04d}.{m:02d}')
        if len(out) > 36:
            raise ValueError('한 번에 최대 36개월까지 선택할 수 있습니다.')
        m += 1
        if m == 13:
            y += 1
            m = 1
    return out


def parse_xlsx(blob, sheet_name):
    """Read XLSX cached values; never evaluate formulas or macros."""
    try:
        z = zipfile.ZipFile(io.BytesIO(blob))
    except zipfile.BadZipFile as exc:
        raise ValueError('유효한 XLSX/XLSM 파일이 아닙니다.') from exc
    with z:
        names = set(z.namelist())
        if 'xl/workbook.xml' not in names:
            raise ValueError('엑셀 통합문서 구조를 찾을 수 없습니다.')
        workbook = ET.fromstring(z.read('xl/workbook.xml'))
        sheets = workbook.find('x:sheets', NS)
        targets = {sh.get('name'): sh.get('{%s}id' % NS['r']) for sh in (sheets or [])}
        # Accept both YYYY.MM (2026.08) and YY.MM (26.08) worksheet names.
        # Keep the canonical YYYY.MM key for DB storage and comparisons.
        short_sheet_name = sheet_name[2:] if re.fullmatch(r'20\d{2}\.(0[1-9]|1[0-2])', sheet_name) else None
        compact_sheet_name = sheet_name.replace('.', '') if re.fullmatch(r'20\d{2}\.(0[1-9]|1[0-2])', sheet_name) else None
        actual_sheet_name = next((n for n in (sheet_name,short_sheet_name,compact_sheet_name) if n in targets), None)
        if actual_sheet_name is None:
            return None, [], None  # missing requested monthly sheets are skipped, never deleted
        relpath = 'xl/_rels/workbook.xml.rels'
        if relpath not in names:
            raise ValueError('시트 연결 정보가 없습니다.')
        rels = ET.fromstring(z.read(relpath))
        target_path = next((rel.get('Target') for rel in rels if rel.get('Id') == targets[actual_sheet_name]), None)
        if not target_path:
            raise ValueError('선택한 시트 연결을 찾을 수 없습니다.')
        from posixpath import normpath
        if target_path.startswith('/'):
            worksheet_path = target_path.lstrip('/')
        elif target_path.startswith('xl/'):
            worksheet_path = target_path
        else:
            worksheet_path = 'xl/' + target_path.lstrip('/')
        worksheet_path = normpath(worksheet_path)
        if worksheet_path not in names:
            raise ValueError('시트 XML을 찾을 수 없습니다: ' + worksheet_path)
        strings = []
        if 'xl/sharedStrings.xml' in names:
            root_strings = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for item in root_strings.findall('x:si', NS):
                strings.append(''.join(t.text or '' for t in item.findall('.//x:t', NS)))
        root = ET.fromstring(z.read(worksheet_path))
        cells = {}
        missing_cache = []
        for cell in root.findall('.//x:sheetData/x:row/x:c', NS):
            addr = cell.get('r', '')
            match = re.fullmatch(r'([A-Z]+)(\d+)', addr)
            if not match:
                continue
            row = int(match.group(2))
            col = colnum(addr)
            if not (DATA_START_ROW <= row <= MAX_DATA_ROW and col in (1,2,3,4,11,12,13,14,15,16,17,18,19,20,23,24,25,26,27)) and not (row == 4 and col == 20):
                continue
            v = cell.find('x:v', NS)
            typ = cell.get('t', '')
            f = cell.find('x:f', NS)
            if typ == 'inlineStr':
                val = ''.join(x.text or '' for x in cell.findall('.//x:is/x:t', NS))
            elif v is None or v.text is None:
                val = None
                if f is not None:
                    missing_cache.append(addr)
            elif typ == 's':
                try:
                    val = strings[int(v.text)]
                except (ValueError, IndexError):
                    val = ''
            elif typ == 'b':
                val = v.text == '1'
            elif typ == 'e':
                raise ValueError(f'{sheet_name} {addr}에 엑셀 수식 오류가 있습니다: {v.text}')
            else:
                val = v.text
            cells[(row, col)] = val
        return cells, missing_cache, actual_sheet_name


def extract(blob, filename, period, client, electron_last_row=None):
    if not filename.lower().endswith(('.xlsx', '.xlsm')):
        raise ValueError('XLSX 또는 XLSM 형식만 지원합니다.')
    period, client = norm_month(period), client_name(client)
    cells, missing_cache, actual_sheet = parse_xlsx(blob, period)
    if cells is None:
        return None
    rows, seen = [], set()
    missing_formula_cells = set(missing_cache)
    layout = AMOUNT_COLUMNS[client]
    name_col = NAME_COLUMNS[client]
    code_col = CODE_COLUMNS[client]
    region_col = REGION_COLUMNS[client]
    first_row = FIRST_ROWS[client]

    def cell_label(col, row):
        label = ''
        while col:
            col, digit = divmod(col - 1, 26)
            label = chr(ord('A') + digit) + label
        return f'{label}{row}'

    def read_amount(row, field):
        col = layout[field]
        if col is None:
            return '0'  # Not applicable to this client's Monthly layout
        addr = cell_label(col, row)
        value = cells.get((row, col))
        location = f'{client} / 시트 [{actual_sheet}] / {addr} ({AMOUNT_LABELS[field]})'
        if addr in missing_formula_cells:
            raise ValueError(f'{location}: 수식 계산 결과가 없습니다. Excel에서 재계산 후 저장해 주세요.')
        if field in ('subscription', 'total') and (value is None or str(value).strip() == ''):
            raise ValueError(f'{location}: 필수 금액이 비어 있습니다. Excel에서 계산 결과를 확인해 주세요.')
        try:
            return money(value, required=field in ('subscription', 'total'))
        except ValueError as exc:
            display = repr(str(value))[:90]
            raise ValueError(f'{location}: {exc} (셀 값: {display})') from exc

    # LG Electronics has unrelated summary rows following the entity list.
    # Respect the user-entered inclusive final row instead of guessing from blanks.
    final_row = electron_last_row if client in SHARED_ELECTRON_CLIENTS else MAX_DATA_ROW
    for r in range(first_row, final_row + 1):
        get = lambda col: cells.get((r, col))
        code = str(get(code_col) or '').strip()
        if not code:
            if rows:
                if client in SHARED_ELECTRON_CLIENTS:
                    # A blank code inside the explicit range is not an entity.
                    continue
                break  # Other clients stop at the first blank company-code row
            if str(get(name_col) or '').strip():
                raise ValueError(f"시트 [{actual_sheet}] {cell_label(code_col,r)}에 회사코드가 없습니다.")
            continue
        if code in seen:
            raise ValueError(f'시트 [{actual_sheet}] {cell_label(code_col,r)}: 회사코드 중복({code})')
        seen.add(code)
        rows.append(dict(client=client,period=period,company_code=code,
                         company_name=str(get(name_col) or '').strip(),region=str(get(region_col) or '').strip() if region_col else '',
                         subscription=read_amount(r, 'subscription'),
                         addon=read_amount(r, 'addon'),
                         discount=read_amount(r, 'discount'),
                         total=read_amount(r, 'total'),
                         special_sm=money(get(14 if client == '마그나' else 25 if client in LX_CLIENTS else 17)) if client in LX_CLIENTS or client in ('MMA','마그나') else '0',
                         source_row=r))
        if client in NET_SUBSCRIPTION_CLIENTS:
            net_col = 18 if client == '엔솔' else 12 if client == '마그나' else 24
            net = money(get(net_col), True)
            rows[-1]['discount'] = str(Decimal(net) - Decimal(rows[-1]['subscription']))
        # When a footer is reached after the valid list, blank codes end the scan.
    if not rows and client in SHARED_ELECTRON_CLIENTS:
        return dict(period=period,rows=[],hq_source=None,hq_source_rows=None,warnings=[])
    if not rows:
        raise ValueError(f'{period} 시트 {cell_label(code_col,first_row)} 이후에 회사코드가 없습니다. 안전을 위해 등록하지 않습니다.')
    warnings, hq_source, hq_calc = [], None, None
    if client == '화학':
        # T4 HQ validation is specific to Chemical only. Treat a missing T4 as a warning.
        t4 = cells.get((4,20))
        if t4 is not None and str(t4).strip():
            try:
                hq_source = money(t4, True)
            except ValueError as exc:
                raise ValueError(f'화학 / 시트 [{actual_sheet}] / T4 (본사합산): {exc} (셀 값: {str(t4)!r})') from exc
            hq_calc = str(sum((Decimal(r['total']) for r in rows if 4 <= r['source_row'] <= 9), Decimal('0')))
            if abs(Decimal(hq_source) - Decimal(hq_calc)) > Decimal('0.01'):
                warnings.append(f'{period}: T4와 S4:S9 합계가 다릅니다.')
        else:
            warnings.append(f'{period}: T4 본사청구 합계를 읽을 수 없어 검증을 생략했습니다.')
    return dict(period=period, rows=rows, hq_source=hq_source, hq_source_rows=hq_calc, warnings=warnings)


def preview_range(blob, filename, start, end, client, electron_last_row=None):
    client = client_name(client)
    if client in SHARED_ELECTRON_CLIENTS:
        if electron_last_row is None:
            electron_last_row = 111
        try:
            electron_last_row = int(electron_last_row)
        except (TypeError, ValueError) as exc:
            raise ValueError('전자 마지막 행은 정수여야 합니다.') from exc
        if not 3 <= electron_last_row <= MAX_DATA_ROW:
            raise ValueError(f'전자 마지막 행은 3~{MAX_DATA_ROW} 범위입니다.')
    months = month_span(start,end)
    digest = hashlib.sha256(blob).hexdigest()
    periods, skipped = [], []
    # Each workbook belongs to its selected client; Magna now has a separate Monthly workbook.
    targets = SHARED_ELECTRON_CLIENTS if client in SHARED_ELECTRON_CLIENTS else (client,)
    with db() as c:
        for period in months:
            extracts = {target:extract(blob,filename,period,target,electron_last_row) for target in targets}
            if all(v is None for v in extracts.values()):
                skipped.append(period)
                continue
            output=[]; deleted=[];warnings=[]; hq_source=None;hq_calc=None
            for target, extracted in extracts.items():
                if extracted is None:continue
                existing = {r['company_code']:dict(r) for r in c.execute(
                    'SELECT * FROM billing WHERE client=? AND period=?',(target,period))}
                previous=c.execute('SELECT period FROM billing WHERE client=? AND period<? ORDER BY period DESC LIMIT 1',(target,period)).fetchone()
                prev_hq={r['company_code'] for r in c.execute(
                    'SELECT company_code FROM billing WHERE client=? AND period=? AND headquarters=1',
                    (target,previous['period']))} if previous else set()
                for row in extracted['rows']:
                    old=existing.get(row['company_code'])
                    fields=('region','company_name','subscription','addon','discount','special_sm','total')
                    changes=[f for f in fields if old and str(old[f]) != str(row[f])]
                    hq=bool(old['headquarters']) if old else (row['company_code'] in prev_hq if previous else (target=='화학' and 4 <= row['source_row'] <= 9))
                    output.append(dict(row,headquarters=hq,prior={k:old[k] for k in fields} if old else None,
                                       changes=changes,status='new' if old is None else ('changed' if changes else 'same')))
                incoming={r['company_code'] for r in extracted['rows']}
                deleted.extend(dict(client=target,company_code=code,company_name=old['company_name'],total=old['total'])
                               for code,old in existing.items() if code not in incoming)
                warnings.extend(extracted['warnings'])
                if target=='화학':hq_source=extracted['hq_source'];hq_calc=extracted['hq_source_rows']
            if not output and not deleted:
                # The worksheet exists, but the company selection has no actual billing entities.
                skipped.append(period)
                continue
            periods.append(dict(period=period,rows=output,deleted=deleted,hq_source=hq_source,
                                hq_source_rows=hq_calc,warnings=warnings,counts={
                                k:sum(r['status']==k for r in output) for k in ('new','changed','same')}))
    if not periods:
        raise ValueError('선택 기간에 등록할 법인 데이터가 없습니다. 시트명/법인코드를 확인하세요.')
    try:
        license_result=statement_export.rates_from_blob(blob,client,[p['period'] for p in periods])
    except Exception as exc:
        license_result={p['period']:{'error':str(exc)} for p in periods}
    for month in periods:
        details=license_result.get(month['period'],{'error':'단가표를 확인하지 못했습니다.'})
        month['license_rates']=details
        if details.get('error'):month['warnings'].append('청구서 단가표 미확인: '+details['error'])
    counts={k:sum(p['counts'][k] for p in periods) for k in ('new','changed','same')}
    counts['deleted']=sum(len(p['deleted']) for p in periods)
    warnings=[]
    if skipped:warnings.append('없는 시트 또는 대상 법인이 없는 월은 건너뜁니다: '+', '.join(skipped))
    if counts['deleted']:warnings.append(f'기존 법인 {counts["deleted"]}건이 삭제 예정입니다. 변경 이력을 확인하세요.')
    return dict(client=client,start=start,end=end,periods=periods,skipped=skipped,
                filename=filename,sha256=digest,counts=counts,warnings=warnings)


def write_import(payload):
    client=client_name(payload.get('client'))
    periods=payload.get('periods')
    if not isinstance(periods,list) or not periods:raise ValueError('등록할 시트가 없습니다.')
    allowed=set(month_span(payload.get('start'),payload.get('end')))
    if len(periods)>36 or len({p.get('period') for p in periods})!=len(periods):
        raise ValueError('중복되거나 과도한 월별 데이터입니다.')
    if payload.get('confirm_update') is not True:raise ValueError('업데이트 확인이 필요합니다.')
    targets=SHARED_ELECTRON_CLIENTS if client in SHARED_ELECTRON_CLIENTS else (client,)
    now=iso_now();totals=dict(new=0,changed=0,same=0,deleted=0)
    with db() as c:
        for month in periods:
            period=norm_month(month.get('period'))
            if period not in allowed:raise ValueError('선택 범위에 없는 시트입니다.')
            rows=month.get('rows')
            if not isinstance(rows,list) or len(rows)>MAX_DATA_ROW:raise ValueError(f'{period}: 유효한 법인 데이터가 없습니다.')
            for target in targets:
                group=[r for r in rows if r.get('client')==target]
                codes=set();month_changed=0
                for row in group:
                    code=str(row.get('company_code','')).strip()
                    if not code or code in codes or row.get('period') != period:
                        raise ValueError(f'{period}: 법인코드/기간 오류')
                    codes.add(code)
                    canonical={k:str(row.get(k,'')).strip() for k in ('region','company_name')}
                    for field in ('subscription','addon','discount','special_sm','total'):
                        canonical[field]=money(row.get(field,'0'),field in ('subscription','total'))
                    canonical['headquarters']=int(bool(row.get('headquarters',False)))
                    source_row=int(row.get('source_row',0))
                    if not FIRST_ROWS[target] <= source_row <= MAX_DATA_ROW:raise ValueError('원본 행 번호 오류')
                    old=c.execute('SELECT * FROM billing WHERE client=? AND period=? AND company_code=?',(target,period,code)).fetchone()
                    if old:
                        if all(str(old[k])==str(v) for k,v in canonical.items()) and old['source_row']==source_row:
                            totals['same']+=1;continue
                        c.execute('INSERT INTO changes(client,period,company_code,old_json,new_json,changed_at) VALUES(?,?,?,?,?,?)',
                                  (target,period,code,json.dumps(dict(old),ensure_ascii=False),json.dumps(dict(canonical,action='UPDATE'),ensure_ascii=False),now))
                        c.execute("""UPDATE billing SET region=?,company_name=?,subscription=?,addon=?,discount=?,total=?,special_sm=?,
                                  headquarters=?,source_row=?,updated_at=? WHERE client=? AND period=? AND company_code=?""",
                                  (canonical['region'],canonical['company_name'],canonical['subscription'],canonical['addon'],
                                   canonical['discount'],canonical['total'],canonical['special_sm'],canonical['headquarters'],source_row,now,target,period,code))
                        totals['changed']+=1;month_changed+=1
                    else:
                        c.execute("""INSERT INTO billing(client,period,company_code,region,company_name,subscription,addon,discount,total,
                                  special_sm,headquarters,source_row,updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                                  (target,period,code,canonical['region'],canonical['company_name'],canonical['subscription'],
                                   canonical['addon'],canonical['discount'],canonical['total'],canonical['special_sm'],
                                   canonical['headquarters'],source_row,now))
                        totals['new']+=1;month_changed+=1
                # Delete only after a valid, nonempty parsed worksheet and only from this client partition.
                for old in c.execute('SELECT * FROM billing WHERE client=? AND period=?',(target,period)).fetchall():
                    if old['company_code'] in codes:continue
                    c.execute('INSERT INTO changes(client,period,company_code,old_json,new_json,changed_at) VALUES(?,?,?,?,?,?)',
                              (target,period,old['company_code'],json.dumps(dict(old),ensure_ascii=False),
                               json.dumps({'action':'DELETE'},ensure_ascii=False),now))
                    c.execute('DELETE FROM billing WHERE client=? AND period=? AND company_code=?',
                              (target,period,old['company_code']))
                    totals['deleted']+=1
                c.execute("""INSERT INTO imports(client,period,filename,file_sha256,source_sheet,rows_imported,changed_rows,imported_at)
                          VALUES(?,?,?,?,?,?,?,?)""",
                          (target,period,str(payload.get('filename',''))[:240],str(payload.get('sha256',''))[:64],
                           period,len(group),month_changed,now))
                details=month.get('license_rates') or {'error':'단가표를 읽지 못했습니다. Monthly를 다시 등록하세요.'}
                if not details.get('error') and details.get('period')==period:
                    statement_export.save_rates(c,target,details,now)
                    statement_export.mark_rate_status(c,target,period,True,'',now)
                else:
                    statement_export.mark_rate_status(c,target,period,False,details.get('error','단가표 정보 오류'),now)
                if target=='화학' and month.get('hq_source') is not None and month.get('hq_source_rows') is not None:
                    c.execute("""INSERT INTO hq_checks(client,period,source_amount,calculated_amount,updated_at) VALUES(?,?,?,?,?)
                              ON CONFLICT(client,period) DO UPDATE SET source_amount=excluded.source_amount,
                              calculated_amount=excluded.calculated_amount,updated_at=excluded.updated_at""",
                              (target,period,money(month['hq_source'],True),money(month['hq_source_rows'],True),now))
    return totals


def annual(year, metric='total', basis='use', client='화학'):
    """Monthly per-entity view or consolidated payer view with child breakdown.

    Never count both the parent aggregate and its member amounts in grand totals.
    """
    client=client_name(client)
    year=int(year)
    if not 2020<=year<=2100:raise ValueError('연도가 올바르지 않습니다.')
    if metric not in ('subscription','addon','discount','special_sm','total'):raise ValueError('금액 종류 오류')
    if basis not in ('use','invoice'):raise ValueError('집계 기준 오류')
    with db() as c:
        data=[dict(x) for x in c.execute('SELECT * FROM billing WHERE client=? AND period LIKE ? ORDER BY company_code',(client,str(year)+'.%'))]
        groups=[dict(x) for x in c.execute('SELECT parent_code,member_code FROM sales_combined_groups WHERE client=?',(client,))]
    members={}
    parent_for={}
    for g in groups:
        members.setdefault(g['parent_code'],[]).append(g['member_code'])
        parent_for[g['member_code']]=g['parent_code']
    month_names={f'{m:02}':'0' for m in range(1,13)}
    raw={}
    for r in data:
        code=r['company_code']
        item=raw.setdefault(code,dict(company_code=code,company_name=r['company_name'],region=r['region'],months=month_names.copy(),annual='0'))
        m=r['period'][-2:]
        item['months'][m]=str(Decimal(item['months'][m])+Decimal(r[metric]))
    for item in raw.values():
        item['annual']=str(sum((Decimal(v) for v in item['months'].values()),Decimal('0')))
    if basis=='use':
        rows=sorted(raw.values(),key=lambda r:r['company_code'])
    else:
        table={}
        for code,r in raw.items():
            owner=parent_for.get(code,code)
            if r['company_code'] not in parent_for and any(d['headquarters'] for d in data if d['company_code']==code):
                owner='HQ_BILL'
            name=raw.get(owner,{}).get('company_name', '본사 일괄청구' if owner=='HQ_BILL' else owner)
            region=raw.get(owner,{}).get('region','본사' if owner=='HQ_BILL' else '')
            ag=table.setdefault(owner,dict(company_code=owner,company_name=name,region=region,months=month_names.copy(),annual='0',children=[]))
            if owner!=code:
                ag['children'].append(r)
            for m,v in r['months'].items():
                ag['months'][m]=str(Decimal(ag['months'][m])+Decimal(v))
        for ag in table.values():
            ag['children'].sort(key=lambda x:x['company_code'])
            ag['annual']=str(sum((Decimal(v) for v in ag['months'].values()),Decimal('0')))
            ag['grouped']=bool(ag['children'])
        rows=sorted(table.values(),key=lambda r:(r['company_code']!='HQ_BILL',r['company_code']))
    totals={m:str(sum((Decimal(row['months'][m]) for row in rows),Decimal('0'))) for m in month_names}
    return dict(client=client,year=year,metric=metric,basis=basis,rows=rows,totals=totals,
                annual_total=str(sum((Decimal(x) for x in totals.values()),Decimal('0'))))


def first_thursday(year,month):
    for d in range(1,8):
        if date(year,month,d).weekday()==3:
            return d
    return 1


def schedule(year,month):
    year=int(year); month=int(month)
    if not 2020<=year<=2100 or not 1<=month<=12:
        raise ValueError('날짜 오류')
    last=calendar.monthrange(year,month)[1]
    def entry(day,code,title,client,desc,estimated=True):
        d=date(year,month,min(day,last)).isoformat()
        key=f'{d}:{code}'
        return dict(key=key,day=d,title=title,client=client,description=desc,estimated=estimated)
    items=[entry(4,'raw','Raw Data 수집·사용량 확인','공통','당월 청구용 원본 및 부가서비스 자료 확인'),
           entry(10,'inn','이노텍 국내 구독료 확인','이노텍','중복계정 처리 후 Monthly 검증'),
           entry(13,'ens','엔솔 국내 청구 검증','엔솔','중복계정 1/N, UC1·UC2, SMP 확인'),
           entry(16,'chem','화학 국내 Monthly 확인','화학','중복계정·부가서비스 반영, Sales 업로드 준비')]
    if month in (3,6,9,12):
        items += [entry(first_thursday(year,month),'china','전자 중국 분기 인보이스','전자','1-1차 날인·스캔·DHL 및 1-2차 베트남 User List 회신 확인'),
                  entry(9,'overseas','해외 분기 구독료·소급 정산','해외','Monthly 실사용·추정·소급·환율 기준 확인'),
                  entry(14,'anybio','애니바이오 분기 청구','화학','실사용 기준 청구 대상 월 확인')]
    with db() as c:
        states={r['task_key']:dict(r) for r in c.execute('SELECT * FROM task_status WHERE task_key LIKE ?', (f'{year}-{month:02}-%',))}
    for t in items:
        s=states.get(t['key'])
        t['completed']=bool(s['completed']) if s else False
        t['notes']=s['notes'] if s else ''
    return sorted(items,key=lambda x:x['day'])


class Handler(BaseHTTPRequestHandler):
    server_version='PMOManager/1.0'
    def log_message(self,fmt,*args):
        print('%s %s' % (self.address_string(),fmt%args))
    def headers_common(self,ctype):
        self.send_header('Content-Type',ctype)
        self.send_header('Cache-Control','no-store')
        self.send_header('X-PMO-Version',VERSION)
        self.send_header('X-Content-Type-Options','nosniff')
        self.send_header('X-Frame-Options','DENY')
        self.send_header('Content-Security-Policy',"default-src 'self'; img-src 'self' data:; style-src 'self'; script-src 'self'; connect-src 'self'; frame-ancestors 'none'")
    def respond(self,payload,status=200):
        blob=json.dumps(payload,ensure_ascii=False).encode('utf-8')
        self.send_response(status);self.headers_common('application/json; charset=utf-8');self.send_header('Content-Length',str(len(blob)));self.end_headers();self.wfile.write(blob)
    def params(self):
        return parse_qs(urlsplit(self.path).query)
    def param(self,key,default=''):
        return self.params().get(key,[default])[0]
    def body(self):
        n=int(self.headers.get('Content-Length','0'))
        if n<0 or n>MAX_BYTES:
            raise ValueError('파일 크기가 허용 범위를 초과했습니다 (최대 35MB).')
        return self.rfile.read(n)
    def jsonbody(self):
        return json.loads(self.body().decode('utf-8'))
    def read_static(self,filename,content_type):
        blob=(STATIC_DIR/filename).read_bytes()
        self.send_response(200);self.headers_common(content_type);self.send_header('Content-Length',str(len(blob)));self.end_headers();self.wfile.write(blob)
    def check_origin(self):
        origin=self.headers.get('Origin','')
        if origin and origin not in (f'http://{HOST}:{PORT}',f'http://localhost:{PORT}'):
            raise ValueError('허용되지 않은 요청 출처입니다.')
    def do_GET(self):
        try:
            path=urlsplit(self.path).path
            if path=='/':return self.read_static('index.html','text/html; charset=utf-8')
            if path=='/app.css':return self.read_static('app.css','text/css; charset=utf-8')
            if path=='/app.js':return self.read_static('app.js','text/javascript; charset=utf-8')
            if path=='/api/annual-detail':
                client=client_name(self.param('client','화학'))
                code=self.param('code','');year=int(self.param('year',str(date.today().year)))
                if not 2020<=year<=2100 or not code or len(code)>100:raise ValueError('연도 또는 법인코드 오류')
                period=self.param('period','')
                if period and (not re.fullmatch(r'20\d{2}\.(0[1-9]|1[0-2])',period) or not period.startswith(str(year)+'.')):raise ValueError('월 선택 오류')
                with db() as c:
                    args=[client,code]+([period] if period else [f'{year}.%'])
                    op='period=?' if period else 'period LIKE ?'
                    rows=[dict(r) for r in c.execute(f'''SELECT period,company_name,region,subscription,addon,discount,special_sm,total
                       FROM billing WHERE client=? AND company_code=? AND {op} ORDER BY period''',args)]
                    changes=[dict(r) for r in c.execute(f'''SELECT period,old_json,new_json,changed_at FROM changes
                       WHERE client=? AND company_code=? AND {op} ORDER BY id DESC LIMIT 100''',args)]
                return self.respond({'client':client,'company_code':code,'year':year,'period':period,'rows':rows,'changes':changes})
            if path=='/api/entity-list':
                with db() as c:return self.respond({'rows':entity_bulk.entity_list(c,self.param('client','화학'))})
            if path=='/api/entity-template':
                with db() as c:blob=entity_bulk.template(c,self.param('client','화학'))
                self.send_response(200);self.headers_common('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition','attachment; filename="entity_config_template.xlsx"')
                self.send_header('Content-Length',str(len(blob)));self.end_headers();self.wfile.write(blob);return
            if path=='/api/sales-config':
                with db() as c:return self.respond(invoice_export.configs(c,self.param('client','화학')))
            if path=='/api/sales-statements':
                with db() as c:return self.respond(invoice_export.statement_list(c,self.param('client','화학'),self.param('year',date.today().year),self.param('cycle','quarter'),int(self.param('term','1'))))
            if path=='/api/sales-preview':
                with db() as c:
                    a=(self.param('client','화학'),self.param('year',date.today().year),self.param('cycle','quarter'),int(self.param('term','1')))
                    result=invoice_export.prepare(c,*a,self.param('issue_date',date.today().isoformat()),self.param('codes').split(','))
                    return self.respond(result)
            if path=='/api/sales-export':
                with db() as c:
                    a=(self.param('client','화학'),self.param('year',date.today().year),self.param('cycle','quarter'),int(self.param('term','1')))
                    result=invoice_export.prepare(c,*a,self.param('issue_date',date.today().isoformat()),self.param('codes').split(','))
                if result['errors']:return self.respond({'error':'파일 생성 중단: '+' / '.join(result['errors'])},400)
                blob=invoice_export.excel_xlsx(result['rows'])
                self.send_response(200);self.headers_common('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition',f'attachment; filename="sales_upload_{self.param("year")}_{self.param("term")}.xlsx"')
                self.send_header('Content-Length',str(len(blob)));self.end_headers();self.wfile.write(blob);return
            if path=='/api/billing-detail':
                with db() as c:return self.respond(billing_tracker.detail(c,self.param('client','화학'),self.param('month',date.today().strftime('%Y-%m')),self.param('code','')))
            if path=='/api/statement-status':
                with db() as c:return self.respond(statement_export.status(c,self.param('client','화학'),self.param('month','')))
            if path=='/api/statement-sources':
                with db() as c:return self.respond(statement_export.source_status(c,self.param('client','화학'),self.param('month','')))
            if path=='/api/issued-summary':
                with db() as c:return self.respond(issued_invoices.summary(c,self.param('client','화학'),self.param('month',date.today().strftime('%Y-%m'))))
            if path=='/api/billing-tracker':
                with db() as c:return self.respond(billing_tracker.get(c,self.param('client','화학'),self.param('month',date.today().strftime('%Y-%m')),self.param('filter','all')))
            if path=='/api/quarterly':
                with db() as c:return self.respond(quarterly.get(c,self.param('client','화학'),self.param('year',str(date.today().year)),self.param('cycle','quarter'),self.param('term',self.param('quarter',str((date.today().month-1)//3+1)))))
            if path=='/api/annual':return self.respond(annual(self.param('year',str(date.today().year)),self.param('metric','total'),self.param('basis','use'),self.param('client','화학')))
            if path=='/api/schedule':return self.respond(schedule(self.param('year',str(date.today().year)),self.param('month',str(date.today().month))))
            if path=='/api/notes':
                with db() as c:
                    notes=[dict(x) for x in c.execute('SELECT * FROM notes ORDER BY day DESC,id DESC LIMIT 500')]
                return self.respond(dict(notes=notes))
            if path=='/api/history':
                with db() as c:
                    imports=[dict(x) for x in c.execute('SELECT * FROM imports ORDER BY id DESC LIMIT 40')]
                    changes=[dict(x) for x in c.execute('SELECT * FROM changes ORDER BY id DESC LIMIT 60')]
                return self.respond(dict(imports=imports,changes=changes))
            if path=='/api/export':
                result=annual(self.param('year',str(date.today().year)),self.param('metric','total'),self.param('basis','use'),self.param('client','화학'))
                buf=io.StringIO();w=csv.writer(buf)
                w.writerow(['회사코드','회사명','지역']+[f'{m}월' for m in range(1,13)]+['연간합계'])
                for row in result['rows']:
                    w.writerow([row['company_code'],row['company_name'],row['region']]+[row['months'][f'{m:02}'] for m in range(1,13)]+[row['annual']])
                blob=('\ufeff'+buf.getvalue()).encode('utf-8')
                self.send_response(200);self.headers_common('text/csv; charset=utf-8');self.send_header('Content-Disposition',f'attachment; filename="monthly_{result["client"]}_{result["year"]}.csv"');self.send_header('Content-Length',str(len(blob)));self.end_headers();self.wfile.write(blob);return
            return self.respond({'error':'페이지를 찾지 못했습니다.'},404)
        except Exception as exc:
            return self.respond({'error':str(exc)},400)
    def do_POST(self):
        try:
            self.check_origin()
            path=urlsplit(self.path).path
            if path=='/api/preview':
                start=self.headers.get('X-PMO-Start','')
                end=self.headers.get('X-PMO-End','')
                client=unquote(self.headers.get('X-PMO-Client',''))
                filename=unquote(self.headers.get('X-PMO-Filename','Monthly.xlsx'))
                end_row=self.headers.get('X-PMO-Last-Row') if client in SHARED_ELECTRON_CLIENTS else None
                return self.respond(preview_range(self.body(),filename,start,end,client,end_row))
            if path=='/api/statement-rates':
                with db() as c:return self.respond(statement_export.upload_rates(c,self.jsonbody(),iso_now()))
            if path=='/api/statement-hana':
                p=self.jsonbody()
                with db() as c:return self.respond(statement_export.lookup_today_fx(c,p.get('client'),iso_now()))
            if path=='/api/statement-open-sources':
                p=self.jsonbody()
                return self.respond(statement_export.open_source_directory(p.get('bill_month'),p.get('kind','source')))
            if path=='/api/statement-users':
                length=int(self.headers.get('Content-Length','0'))
                try:return self.respond(statement_export.receive_users(self.rfile,length,self.param('month','')))
                except Exception:
                    self.close_connection=True;raise
            if path=='/api/statement-generate':
                with db() as c:return self.respond(statement_export.generate_to_folder(c,self.jsonbody()))
            if path=='/api/entity-bulk-preview':
                client=unquote(self.headers.get('X-PMO-Client',''))
                with db() as c:return self.respond(entity_bulk.preview(c,client,self.body()))
            if path=='/api/entity-bulk-apply':
                with db() as c:return self.respond(entity_bulk.apply(c,self.jsonbody(),iso_now()))
            if path=='/api/issued-preview':
                with db() as c:return self.respond(issued_invoices.preview(c,self.jsonbody(),iso_now()))
            if path=='/api/issued-apply':
                with db() as c:return self.respond(issued_invoices.apply(c,self.jsonbody(),iso_now()))
            if path=='/api/issued-refresh':
                with db() as c:return self.respond(issued_invoices.refresh(c,self.jsonbody(),iso_now()))
            if path=='/api/issued-fx-refresh':
                with db() as c:return self.respond(issued_invoices.refresh_issue_rates(c,self.jsonbody(),iso_now()))
            if path=='/api/billing-tracker-save-changes':
                with db() as c:return self.respond(billing_tracker.save_changes(c,self.jsonbody(),iso_now()))
            if path=='/api/billing-bulk-status':
                with db() as c:return self.respond(billing_tracker.bulk_status(c,self.jsonbody(),iso_now()))
            if path=='/api/sales-split':
                with db() as c:return self.respond(invoice_export.save_split(c,self.jsonbody(),iso_now()))
            if path=='/api/sales-group':
                with db() as c:return self.respond(invoice_export.group_save(c,self.jsonbody(),iso_now()))
            if path=='/api/sales-config':
                with db() as c:return self.respond(invoice_export.save(c,self.jsonbody(),iso_now()))
            if path=='/api/billing-tracker':
                with db() as c:return self.respond(billing_tracker.save(c,self.jsonbody(),iso_now()))
            if path=='/api/hana-fx-apply':
                payload=self.jsonbody()
                with db() as c:
                    result=hana_fx.apply(c,payload.get('client'),payload.get('year'),payload.get('cycle','quarter'),payload.get('term',1),payload.get('slot'),payload.get('rate_date',''),iso_now())
                    return self.respond({'saved':result,'quarterly':quarterly.get(c,payload.get('client'),payload.get('year'),payload.get('cycle','quarter'),payload.get('term',1))})
            if path=='/api/quarterly':
                with db() as c:return self.respond(quarterly.save(c,self.jsonbody(),iso_now()))
            if path=='/api/import':return self.respond({'result':write_import(self.jsonbody())})
            if path=='/api/notes':
                p=self.jsonbody()
                day=str(p.get('day',''))
                date.fromisoformat(day)
                title=str(p.get('title','')).strip()
                if not title or len(title)>180:
                    raise ValueError('메모 제목을 입력하세요 (180자 이내).')
                body=str(p.get('body',''))[:10000];client=str(p.get('client',''))[:80]
                status=str(p.get('status','todo'))
                if status not in ('todo','done'):
                    raise ValueError('메모 상태 오류')
                now=iso_now()
                with db() as c:
                    if p.get('id'):
                        c.execute('UPDATE notes SET day=?,client=?,title=?,body=?,status=?,updated_at=? WHERE id=?',
                                  (day,client,title,body,status,now,int(p['id'])))
                    else:
                        c.execute('INSERT INTO notes(day,client,title,body,status,created_at,updated_at) VALUES(?,?,?,?,?,?,?)',
                                  (day,client,title,body,status,now,now))
                return self.respond({'ok':True})
            if path=='/api/task':
                p=self.jsonbody();key=str(p.get('key',''))
                if not re.fullmatch(r'\d{4}-\d{2}-\d{2}:[a-z]{2,15}',key):
                    raise ValueError('잘못된 일정 ID')
                with db() as c:
                    c.execute('''INSERT INTO task_status(task_key,completed,notes,updated_at) VALUES(?,?,?,?)
                       ON CONFLICT(task_key) DO UPDATE SET completed=excluded.completed,notes=excluded.notes,updated_at=excluded.updated_at''',
                      (key,int(bool(p.get('completed',False))),str(p.get('notes',''))[:2000],iso_now()))
                return self.respond({'ok':True})
            if path=='/api/notes/delete':
                p=self.jsonbody()
                with db() as c:c.execute('DELETE FROM notes WHERE id=?',(int(p['id']),))
                return self.respond({'ok':True})
            return self.respond({'error':'지원하지 않는 요청'},404)
        except Exception as exc:
            return self.respond({'error':str(exc)},400)


def main():
    init_db()
    server=ThreadingHTTPServer((HOST,PORT),Handler)
    url=f'http://{HOST}:{PORT}'
    print('PMO Manager 로컬 서버:',url,flush=True)
    print('종료하려면 Ctrl+C를 누르세요.',flush=True)
    threading.Timer(1,lambda:webbrowser.open(url)).start()
    try:server.serve_forever()
    except KeyboardInterrupt:pass
    finally:server.server_close()

if __name__=='__main__':main()
