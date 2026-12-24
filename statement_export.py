"""Local-only quarterly statement preview and Excel export."""
import base64, calendar, difflib, io, json, math, os, re, sys, tempfile, traceback, uuid, warnings, zipfile
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
import billing_tracker, xlsx_patch

ROOT=Path(__file__).resolve().parent
TEMPLATE=ROOT/'statement_template.xlsx'
SOURCE_ROOT=ROOT/'청구서_원본'
HEADERS=['국내외구분','대표회사코드','대표회사명','회사코드','회사명','상위조직명','지역코드','사원유형','사원유형명','고용유형','고용유형명','계정유형','PERSION_ID','EMP_ID','사번','성명','직위코드','직위명','이메일','소속','입사일','EFFCT_STRT_DATE','EFFCT_END_DATE','유형']
MONTHS=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
def excel():
    try:import openpyxl;return openpyxl
    except ImportError:
        bundled=ROOT/'statement_deps.zip'
        if bundled.exists():
            sys.path.insert(0,str(bundled))
            try:import openpyxl;return openpyxl
            except ImportError:pass
        raise ValueError('청구서 생성 구성요소가 없습니다. 패치의 statement_deps.zip을 확인해 주세요.')

def setup(c):
    c.execute('''CREATE TABLE IF NOT EXISTS statement_license_rates (
      client TEXT NOT NULL, period TEXT NOT NULL, license_type TEXT NOT NULL,
      headcount TEXT NOT NULL, amount TEXT NOT NULL, rate TEXT NOT NULL,
      source_sheet TEXT NOT NULL, updated_at TEXT NOT NULL,
      PRIMARY KEY(client,period,license_type))''')
    c.execute('''CREATE TABLE IF NOT EXISTS statement_license_status(
      client TEXT NOT NULL,period TEXT NOT NULL,valid INTEGER NOT NULL DEFAULT 0,
      message TEXT NOT NULL DEFAULT '',updated_at TEXT NOT NULL,
      PRIMARY KEY(client,period))''')
    # Rate, date and amount of each created statement, reused by Sales upload.
    c.execute('''CREATE TABLE IF NOT EXISTS statement_invoices(
      client TEXT NOT NULL,bill_month TEXT NOT NULL,company_code TEXT NOT NULL,
      currency TEXT NOT NULL,rate TEXT NOT NULL,billing_date TEXT NOT NULL,
      krw_total TEXT NOT NULL,amount TEXT NOT NULL,filename TEXT NOT NULL,updated_at TEXT NOT NULL,
      PRIMARY KEY(client,bill_month,company_code))''')
    if 'detail' not in {x[1] for x in c.execute('PRAGMA table_info(statement_invoices)')}:
        c.execute("ALTER TABLE statement_invoices ADD COLUMN detail TEXT NOT NULL DEFAULT ''")
    # A local folder only; no actual statement data is bundled with the patch.
    try:SOURCE_ROOT.mkdir(parents=True,exist_ok=True)
    except OSError:pass

def quarter_month(value):
    value=billing_tracker.monthvalue(value)
    year,month=map(int,value.split('-'))
    if month not in (3,6,9,12):raise ValueError('분기 청구월(3, 6, 9, 12월)을 선택하세요.')
    return year,month

def previous_quarter(value):
    year,month=quarter_month(value)
    index=year*12+month-1-3
    return f'{index//12:04d}-{index%12+1:02d}'

def output_directory(bill_month):
    year,month=quarter_month(bill_month)
    path=SOURCE_ROOT/f'{year:04d}-{month:02d}'
    try:path.mkdir(parents=True,exist_ok=True)
    except OSError as exc:raise ValueError('청구서 저장 폴더를 만들 수 없습니다: '+str(exc)) from exc
    return path

def source_directory(bill_month):
    path=SOURCE_ROOT/previous_quarter(bill_month)
    try:path.mkdir(parents=True,exist_ok=True)
    except OSError as exc:raise ValueError('청구서 원본 폴더를 만들 수 없습니다: '+str(exc)) from exc
    return path

_SHEET_NAMES={}
def sheet_names(path):
    """Sheet names only; cached because every company in a folder is looked up."""
    try:
        stat=path.stat();key=(str(path),stat.st_mtime_ns,stat.st_size)
        if key not in _SHEET_NAMES:
            if len(_SHEET_NAMES)>2000:_SHEET_NAMES.clear()
            _SHEET_NAMES[key]=xlsx_patch.sheet_titles(path)
        return _SHEET_NAMES[key]
    except (OSError,zipfile.BadZipFile,ValueError,KeyError,SyntaxError):return []

def inactive_reason(c,client,code,periods):
    if billing_tracker.profile_settings(c,client,code)['cycle']=='none':return "법인 설정의 청구주기가 '청구 안 함'입니다"
    last=c.execute('SELECT MAX(period) p FROM billing WHERE client=? AND company_code=?',(client,code)).fetchone()['p']
    return f"사용월({', '.join(periods)}) Monthly 자료가 없습니다 (마지막 등록: {last or '없음'})"

class FolderIndex:
    """Statement files of one folder.

    paths: files of each company, by the code in the file name or, for a file
    shared by several companies, by the sheet of that name.  members: billed
    companies having a sheet in the file, the one in the file name first.
    """
    def __init__(self,folder,codes,active,parent_of=None):
        parent_of=parent_of or {}
        self.paths={};self.members={};self.idle={}
        if not folder.is_dir():return
        patterns=[(code,re.compile(r'(?<![A-Za-z0-9])'+re.escape(code)+r'(?![A-Za-z0-9])',re.I)) for code in sorted(codes,key=len,reverse=True)]
        by_title={code.strip().casefold():code for code in active};files=[]
        resting={code.strip().casefold():code for code in codes if code not in set(active)}
        for path in sorted(folder.iterdir(),key=lambda p:p.name.casefold()):
            if not path.is_file() or path.is_symlink() or path.name.startswith('~$') or path.suffix.lower()!='.xlsx':continue
            # The first code after the month wins; at the same place the longest,
            # so "ABC" does not claim the file of "ABC-1".
            dated=MONTH_TEXT.search(path.stem);tail=path.stem[dated.end():] if dated else path.stem
            hits=[(m.start(),-len(code),code) for code,pattern in patterns for m in [pattern.search(tail)] if m]
            if not hits:hits=[(m.start(),-len(code),code) for code,pattern in patterns for m in [pattern.search(path.stem)] if m]
            owner=min(hits)[2] if hits else None
            sheets=[by_title[t] for t in (x.strip().casefold() for x in sheet_names(path)) if t in by_title]
            files.append((path,owner,sheets))
            for title in sheet_names(path):
                code=resting.get(title.strip().casefold())
                if code and code!=owner:self.idle.setdefault(code,path)
            if owner:self.paths.setdefault(owner,[]).append(path)
        owners=set(self.paths)
        for path,owner,sheets in files:
            members=[c for c in sheets if c==owner or c not in owners]
            if owner in members:members.remove(owner);members.insert(0,owner)
            elif owner and not members:members=[owner]
            for code in members:
                if code!=owner:self.paths.setdefault(code,[]).append(path)
            # The payer chosen in the combined-billing settings leads the file.
            payer=next((parent_of[c] for c in members if parent_of.get(c) in members),None)
            if payer:members.remove(payer);members.insert(0,payer)
            if members:self.members[path]=members
    def bundle(self,code):
        """Companies sharing the file of this company, first the main one."""
        paths=self.paths.get(code,[])
        return self.members.get(paths[0],[code]) if len(paths)==1 else [code]

def group_parents(c,client):
    return {x['member_code']:x['parent_code'] for x in c.execute('SELECT member_code,parent_code FROM sales_combined_groups WHERE client=?',(client,))}

def company_codes(c,client):
    return [x['company_code'] for x in c.execute('SELECT DISTINCT company_code FROM billing WHERE client=? ORDER BY company_code',(client,))]

def active_codes(c,client,periods):
    """Companies with Monthly data in the usage months and not set to no billing."""
    marks=','.join('?' for _ in periods)
    codes=[x['company_code'] for x in c.execute(f'SELECT DISTINCT company_code FROM billing WHERE client=? AND period IN ({marks}) ORDER BY company_code',(client,*(p.replace('-','.') for p in periods)))]
    return [x for x in codes if billing_tracker.profile_settings(c,client,x)['cycle']!='none']

def read_statement(path,code):
    """Currency, rate, date and (if Excel has calculated it) total of a statement."""
    with warnings.catch_warnings():
        warnings.simplefilter('ignore')
        book=excel().load_workbook(path,read_only=True,data_only=True)
    try:
        sheet=next((s for s in book.worksheets if s.title.casefold()==code.casefold()),None)
        if sheet is None:raise ValueError('법인코드 시트가 없습니다.')
        sheet.reset_dimensions()
        rows=[list(r) for r in sheet.iter_rows(min_row=1,max_row=13,max_col=8,values_only=True)]
    finally:book.close()
    at=lambda ref:(lambda r,c:rows[r-1][c-1] if r<=len(rows) else None)(*xlsx_patch.split_ref(ref))
    currency=str(at('D8') or '').strip().upper();unit=at('D9');rate=at('E9');total=at('G12')
    numeric=lambda v:isinstance(v,(int,float)) and not isinstance(v,bool) and math.isfinite(v)
    if currency not in ('USD','EUR','JPY','CNY','AUD','KRW') or not numeric(rate) or rate<=0:raise ValueError('통화(D8) 또는 환율(E9)을 읽을 수 없습니다.')
    quote=100 if currency=='JPY' else 1
    if not numeric(unit) or unit<=0:unit=quote
    day=at('B8');billed=''
    if isinstance(day,(datetime,date)):billed=day.strftime('%Y-%m-%d')
    else:
        m=re.search(r'(\d{1,2})\s+([A-Za-z]{3})[a-z]*\.?\s+(20\d{2})',str(day or ''))
        if m and m[2].title() in MONTHS:billed=f'{m[3]}-{MONTHS.index(m[2].title())+1:02d}-{int(m[1]):02d}'
    months=[Decimal(str(at(x))) if numeric(at(x)) else None for x in ('D5','E5','F5')]
    return {'months':months if None not in months else None,'currency':currency,'rate':Decimal(str(rate))*quote/Decimal(str(unit)),'billing_date':billed,
            'amount':Decimal(str(total)).quantize(Decimal('0.01'),rounding=ROUND_HALF_UP) if numeric(total) else None}

def source_status(c,client,bill_month):
    client=billing_tracker.validate_client(client)
    index=FolderIndex(source_directory(bill_month),company_codes(c,client),active_codes(c,client,usage_periods(bill_month)),group_parents(c,client))
    entries={};parent_of=group_parents(c,client);active=set(active_codes(c,client,usage_periods(bill_month)))
    for code in company_codes(c,client):
        paths=index.paths.get(code,[])
        entries[code]={'count':len(paths),'files':[p.name for p in paths],'bundle':index.bundle(code),
            'reason':''}
        if paths:continue
        parent=parent_of.get(code);files=index.paths.get(parent,[]) if parent else []
        if code in index.idle or parent and code not in active:entries[code]['reason']=inactive_reason(c,client,code,usage_periods(bill_month))
        elif files:entries[code]['reason']=f'{parent} 원본에 "{code}" 시트가 없습니다. 원본의 시트: '+', '.join(sheet_names(files[0]))
        elif parent:entries[code]['reason']=f'합산 대표 {parent}의 원본도 {previous_quarter(bill_month)} 폴더에 없습니다'
    return {'directory':str(source_directory(bill_month)),'source_month':previous_quarter(bill_month),
            'output_directory':str(output_directory(bill_month)), 'by_code':entries}

def open_source_directory(bill_month,kind='source'):
    if kind not in ('source','output'):raise ValueError('폴더 구분 오류')
    folder=source_directory(bill_month) if kind=='source' else output_directory(bill_month)
    if os.name=='nt':os.startfile(str(folder))
    return {'directory':str(folder),'opened':os.name=='nt'}

class CalcTable:
    """Billing table addressed as the standard B2:I17 layout, wherever it is.

    B month, C/D Light-A/C count and price, E/F Light-A/C fee, G add-on,
    H retroactive, I total.  A statement with a single licence type has no
    column for the other one, so "columns" maps standard to real columns.
    """
    def __init__(self,sheet,down=0,columns=None):
        self.sheet=sheet;self.down=down;self.title=sheet.title
        self.columns=columns or {c:c for c in range(2,10)}
        self.standard=not down and all(k==v for k,v in self.columns.items()) and len(self.columns)==8
        self.first=min(self.columns.values());self.last=max(self.columns.values())
    def has(self,letter):return ord(letter)-64 in self.columns
    def cell(self,row,col):return self.sheet.cell(row+self.down,self.columns[col])
    def __getitem__(self,ref):return self.cell(*xlsx_patch.split_ref(ref))
    def __setitem__(self,ref,value):self[ref].value=value
    def at(self,ref):return self[ref].coordinate
    def formula(self,ref):
        """Formula text with references inside the table moved to B2:I17."""
        value=self[ref].value
        if not isinstance(value,str) or not value.startswith('=') or self.standard:return value
        real={v:k for k,v in self.columns.items()}
        def one(ref):
            row,col=xlsx_patch.split_ref(ref);row-=self.down
            if not 2<=row<=17 or col not in real:return None
            new=xlsx_patch.make_ref(row,real[col]);letters=new.rstrip('0123456789')
            return ('$' if ref.startswith('$') else '')+letters+('$' if '$' in ref[1:] else '')+new[len(letters):]
        def move(m):
            parts=[one(ref) for ref in m[0].split(':')]
            return m[0] if None in parts else ':'.join(parts)
        ref=r'\$?[A-Za-z]{1,3}\$?\d+'
        return re.sub(r"(?<![A-Za-z0-9_!:$.'])"+ref+'(?::'+ref+')?'+r"(?![A-Za-z0-9_(:!])",move,value)

def is_count(cell):return isinstance(cell.value,str) and cell.value.startswith('=') and 'COUNTIF' in cell.value.upper()

def license_kind(value):
    """'lighta'/'lightc' for a heading, tolerating typos such as "Ligth-A"."""
    text=norm(value)
    if text in ('lighta','lightc') or not 5<=len(text)<=7 or text[-1] not in 'ac':return text
    return 'light'+text[-1] if difflib.SequenceMatcher(None,text[:-1],'light').ratio()>=.8 else text

def calc_candidates(sheet):
    """Blocks of head-count formulas on three consecutive rows."""
    bottom=min(sheet.max_row,300);right=min(sheet.max_column,200);used=set();out=[]
    for r in range(12,bottom-1):
        for c in range(2,right+1):
            if (r,c) in used or not all(is_count(sheet.cell(r+k,c)) for k in range(3)):continue
            width=1
            while c+width<=right and all(is_count(sheet.cell(r+k,c+width)) for k in range(3)):width+=1
            used.update((r+k,c+w) for k in range(4) for w in range(width))
            out.append((r,c,width))
    return out

def find_calc_table(code,book,user,start,sheets=None):
    """Locate the table by its head-count formulas, not by fixed columns."""
    found=[];seen=[]
    for sheet in sheets or book.worksheets:
        for r,c,width in calc_candidates(sheet):
            heads=[license_kind(sheet.cell(r-2,c+k).value) for k in range(width)]
            price=[license_kind(sheet.cell(r-10,c+k).value) for k in range(width)] if r>10 else []
            total=c+2*width+2
            labels=[str(sheet.cell(y,x).value).replace('\n',' ')[:24] for y in (r-3,r-2) if y>0 for x in range(c-1,total+1) if sheet.cell(y,x).value is not None]
            seen.append(f'{sheet.title}!{sheet.cell(r,c).coordinate} {width}열, 단가 제목 {"/".join(price) or "없음"}, 표 제목 {" | ".join(labels) or "없음"}')
            if heads not in (['lighta'],['lightc'],['lighta','lightc']) or price!=heads:continue
            if not all(str(sheet.cell(r+k,x).value or '').startswith('=') for k in range(3) for x in (*range(c+width,c+2*width),total)):continue
            columns={2:c-1,7:total-2,8:total-1,9:total}
            for k,kind in enumerate(heads):
                at=3 if kind=='lighta' else 4
                columns[at]=c+k;columns[at+2]=c+width+k
            found.append(CalcTable(sheet,r-13,columns))
    if len(found)==1:
        table=found[0]
        if table.sheet is user and table.first<=start+25 and table.last>=start:
            raise ValueError(f'{code}: {user.title} 시트의 사용자 목록({make_col(start)}:{make_col(start+25)}열)과 청구 계산표({make_col(table.first)}:{make_col(table.last)}열)가 실제로 겹쳐 있습니다.')
        return table
    raise ValueError(f'{code}: 인원·단가 계산표를 '+('여러 개 찾았습니다' if found else '찾지 못했습니다')
        +f'. [시트: {", ".join(book.sheetnames)}] [YEAR: {user.title}!{make_col(start)}1] [인원 수식: {"; ".join(seen[:4]) or "세 달 연속 수식 없음"}]')

def make_col(col):return xlsx_patch.make_ref(1,max(1,col))[:-1]

def load_source(code,index,bill_month,resting,idle=()):
    """Open the source file; returns its statements as separate units."""
    paths=index.paths.get(code,[])
    if not paths:raise ValueError(code+': 청구서 원본을 찾지 못했습니다. 청구서_원본/'+previous_quarter(bill_month)+' 폴더에 넣어주세요.')
    if len(paths)>1:raise ValueError(code+': 원본 파일이 여러 개입니다. 하나만 남겨 주세요: '+', '.join(x.name for x in paths))
    path=paths[0]
    try:
        raw=path.read_bytes()
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            if sum(i.file_size for i in z.infolist())>150*1024*1024:raise ValueError(code+': 원본 압축 해제 크기가 너무 큽니다.')
        # The book is only used to read and validate cells. It is never saved:
        # the output is a copy of the source file with changed cells replaced.
        package=xlsx_patch.Package(raw)
        with warnings.catch_warnings():
            warnings.simplefilter('ignore')
            book=excel().load_workbook(package.reading_copy(),keep_links=False)
    except (OSError,zipfile.BadZipFile) as exc:raise ValueError(code+': 원본 엑셀을 열 수 없습니다. 암호·문서보안(DRM) 또는 파일 손상을 확인해 주세요.') from exc
    except ValueError as exc:
        raise ValueError(str(exc) if str(exc).startswith(code+':') else code+': 원본 엑셀을 읽을 수 없습니다: '+str(exc)) from exc
    except Exception as exc:raise ValueError(code+': 원본 엑셀을 읽을 수 없습니다: '+str(exc)) from exc
    units,skipped=find_units(code,book,index.members.get(path,[code]),resting,idle)
    return package,book,path,units,skipped

def is_statement(sheet):
    """A statement sheet: three KRW months above their converted amounts."""
    return all(isinstance(sheet[x].value,str) and sheet[x].value.startswith('=') for x in ('D5','E5','F5','D12','E12','F12'))

def referenced_sheets(book,formulas):
    """Sheets of this workbook named in the formulas, in order."""
    titles={s.title.casefold():s for s in book.worksheets};out=[]
    for text in formulas:
        if not isinstance(text,str) or not text.startswith('='):continue
        for quoted,plain in re.findall(r"(?:'((?:[^']|'')+)'|([^\s'!=(),;+\-*/&<>\"^]+))!",text):
            sheet=titles.get((quoted.replace("''","'") or plain).casefold())
            if sheet is not None and sheet not in out:out.append(sheet)
    return out

def has_user_header(sheet):return any(norm(c.value)=='year' for c in sheet[1])

def linked_user_sheets(book,company):
    """User sheets this statement calculates from, following its formulas."""
    seen=[company];queue=referenced_sheets(book,[company[x].value for x in ('D5','E5','F5')]);users=[]
    while queue:
        sheet=queue.pop(0)
        if sheet in seen:continue
        seen.append(sheet)
        if has_user_header(sheet):users.append(sheet);continue
        if is_statement(sheet):continue
        queue+=referenced_sheets(book,[sheet.cell(r+k,c+w).value for r,c,width in calc_candidates(sheet) for k in range(3) for w in range(width)])
    if not users:
        users=[s for s in referenced_sheets(book,[company.cell(r+k,c+w).value for r,c,width in calc_candidates(company) for k in range(3) for w in range(width)]) if has_user_header(s)]
    return users,[s for s in seen if not has_user_header(s) or s in users]

def user_layout(code,ws):
    headers=[c.column for c in ws[1] if norm(c.value)=='year']
    if len(headers)!=1:raise ValueError(code+': '+ws.title+' 1행에서 YEAR 열을 하나 찾지 못했습니다.')
    start=headers[0]
    for offset,expected in ((1,'MONTH'),(5,'회사코드'),(6,'회사명'),(25,'유형')):
        if norm(ws.cell(1,start+offset).value)!=norm(expected):
            raise ValueError(code+': '+ws.title+'의 YEAR 이후 열 배치가 예상과 다릅니다 ('+expected+').')
    if ws.max_row>200000:raise ValueError(code+': '+ws.title+' 범위가 너무 커서 자동 정리를 중단했습니다.')
    return start

def find_units(code,book,members,resting,idle):
    """[(code, statement sheet, user sheet, first column, table)], skipped sheets."""
    sheet_of=lambda name:next((s for s in book.worksheets if s.title.strip().casefold()==name.strip().casefold()),None)
    others=[s for s in book.worksheets if is_statement(s) and s.sheet_state=='visible' and s.title.strip().casefold() not in {m.casefold() for m in members}]
    units=[];skipped=[];single=len(members)==1 and not others
    for name in members:
        company=sheet_of(name)
        if company is None:raise ValueError(name+': 원본에 법인코드와 이름이 같은 시트가 하나 필요합니다. 현재 시트: '+', '.join(book.sheetnames))
        linked,used=linked_user_sheets(book,company);user=[]
        if name!=members[0] and name in idle and not linked:skipped.append(company.title);continue
        if single:
            # Some statements name the list sheet "User"; "User list" has priority.
            for title in ('userlist','user'):
                user=[s for s in book.worksheets if norm(s.title)==title and s is not company]
                if user:break
        if not user:user=linked
        if len(user)!=1:
            raise ValueError(f'{name}: 사용자 목록 시트를 하나로 확인하지 못했습니다. [시트: {", ".join(book.sheetnames)}] [D5: {str(company["D5"].value)[:80]}] [연결된 목록 시트: {", ".join(s.title for s in user) or "없음"}]')
        start=user_layout(name,user[0])
        units.append((name,company,user[0],start,find_calc_table(name,book,user[0],start,None if single else used)))
    users=[u[2] for u in units]
    if len(set(map(id,users)))!=len(users):
        raise ValueError(code+': 여러 청구서가 같은 사용자 목록 시트를 사용합니다: '+', '.join(f'{u[0]} → {u[2].title}' for u in units))
    for sheet in others:
        own=[s for s in linked_user_sheets(book,sheet)[0] if s not in users]
        reason=resting.get(sheet.title.strip().casefold())
        if own and reason and '청구 안 함' not in reason:
            raise ValueError(f'{code}: 같은 파일의 "{sheet.title}" 시트를 갱신할 수 없습니다. {reason}. Monthly를 등록한 뒤 다시 만드세요. 더 이상 청구하지 않는 법인이면 법인 설정에서 청구주기를 청구 안 함으로 바꾸면 됩니다.')
        if own and not reason:
            raise ValueError(f'{code}: "{sheet.title}" 시트({own[0].title} 사용)와 이름이 같은 법인이 Monthly에 없습니다. Monthly의 법인코드를 확인하세요. 폐지된 법인이면 원본에서 이 시트를 지워 주세요.')
        skipped.append(sheet.title)
    return units,skipped

FULL_MONTHS=['January','February','March','April','May','June','July','August','September','October','November','December']
_MON=r'(?P<{0}>January|February|March|April|June|July|August|September|October|November|December|Sept|Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)'
_L=r'(?<![A-Za-z0-9])';_E=r'(?![A-Za-z0-9])'
# Order matters: forms with a year are tried before a month without a year.
MONTH_TEXT=re.compile('|'.join((
    _L+_MON.format('m1')+r'(?P<s1>\s*[.,]?\s*[-/]?\s*)(?P<y1>20\d{2}|[\'’]\d{2}|(?<=-)\d{2})(?!\d)',
    r'(?<!\d)(?P<y2>20\d{2})(?P<s2>\s*[.,\-/]?\s*)'+_MON.format('m2')+_E,
    r'(?<!\d)(?P<y3>20\d{2}|[\'’]\d{2})(?P<s3>\s*년\s*)(?P<n3>1[0-2]|0?[1-9])(?=\s*월)',
    r'(?<![\d./-])(?P<y4>20\d{2})(?P<s4>\s*[./-]\s*)(?P<n4>1[0-2]|0?[1-9])(?!\d|\s*[./-]\s*\d)',
    r'(?<![\d./-])(?P<n5>1[0-2]|0?[1-9])(?P<s5>\s*[./-]\s*)(?P<y5>20\d{2})(?!\d|\s*[./-]\s*\d)',
    r'(?<!\d)(?P<n6>1[0-2]|0?[1-9])(?=\s*월)',
    _L+_MON.format('m7')+_E)),re.I)

def replace_month_text(text,target):
    """Replace every spelling of the one month named in text; None if unclear."""
    old=set()
    def swap(match):
        g={k:v for k,v in match.groupdict().items() if v is not None}
        key=next(k for k in g if k[0] in 'mn');slot=key[1];word=g[key]
        if key[0]=='n':
            old.add(int(word))
            new=f'{target.month:02d}' if len(word)==2 and (word[0]=='0' or slot in '45') else str(target.month)
        else:
            old.add([m.casefold() for m in MONTHS].index(word[:3].casefold())+1)
            # June, July and Sept. are common abbreviations next to "Aug.".
            full=len(word)>4
            new=(FULL_MONTHS if full else MONTHS)[target.month-1]
            if word.isupper():new=new.upper()
        year=g.get('y'+slot);gap=g.get('s'+slot,'')
        if year is None:return new
        year=str(target.year) if len(year)==4 else year[:-2]+f'{target.year%100:02d}'
        if slot=='1':
            if key[0]=='m' and len(word)<=4 and not gap.strip() and len(year)==4:gap='. '
            return new+gap+year
        return new+gap+year if slot=='5' else year+gap+new
    updated=MONTH_TEXT.sub(swap,text)
    return updated if len(old)==1 else None

def set_header_month(sheet,address,expected_month,currency):
    """Update the month of a heading. Returns False if a formula was kept."""
    cell=sheet[address];value=cell.value
    if isinstance(value,(datetime,date)):
        # A real date shown as a month: keep its number format.
        cell_format=cell.number_format
        cell.value=datetime(expected_month.year,expected_month.month,1);cell.number_format=cell_format
        return True
    text=str(value or '');formula=text.startswith('=')
    updated=replace_month_text(re.sub(r'\u00a0',' ',text),expected_month) if not formula else None
    if formula:return False
    if updated is None:
        shown=text.replace('\n',' / ')[:80] or '(빈 셀)'
        raise ValueError(f'{sheet.title}!{address}: 제목에서 월을 하나로 확인하지 못했습니다. 현재 내용: "{shown}"')
    updated=re.sub(r'\((?:USD|EUR|JPY|CNY|AUD|KRW)\)',f'({currency})',updated,flags=re.I)
    if updated!=text:cell.value=updated
    return True

def count_user_rows(sheet,start):
    return sum(any(v is not None and v!='' for v in row) for row in
               sheet.iter_rows(min_row=2,min_col=start,max_col=start+25,values_only=True))

def cells_after_user_list(sheet,start):
    """Data right of the 26 list columns is not part of the list and is kept."""
    if sheet.max_column<start+26:return 0
    return sum(v is not None and v!='' for row in sheet.iter_rows(min_row=2,min_col=start+26,values_only=True) for v in row)

def clear_user_rows(sheet,start):
    from openpyxl.cell.cell import MergedCell
    for row in sheet.iter_rows(min_row=2,max_row=max(2,sheet.max_row),min_col=start,max_col=start+25):
        for cell in row:
            if isinstance(cell,MergedCell):raise ValueError('사용자 목록 영역에 병합된 셀이 있어 원본 정리를 중단했습니다.')
            if cell.value is not None:cell.value=None

def snapshot(sheet):
    out={}
    for row in sheet.iter_rows():
        for cell in row:
            value=cell.value
            if value is None or value=='':continue
            # Array/data-table formulas are objects without value comparison.
            out[cell.coordinate]=value if not hasattr(value,'ref') else repr(sorted((k,str(v)) for k,v in vars(value).items()))
    return out

def changed_cells(sheet,before):
    after=snapshot(sheet)
    return {ref:after.get(ref) for ref in {*before,*after}
            if type(before.get(ref)) is not type(after.get(ref)) or before.get(ref)!=after.get(ref)}

def user_list_range(start,last):
    from openpyxl.utils import get_column_letter
    return get_column_letter(start),get_column_letter(start+25),max(2,last)

def write_copy(package,units,before,cache):
    """Copy the source package and replace only the cells changed in memory.

    units: dicts with company, user, calc, start and last (last list row).
    """
    from openpyxl.utils.cell import range_boundaries
    from openpyxl.worksheet.table import Table
    from openpyxl.xml.functions import fromstring
    from openpyxl.utils.datetime import to_excel
    edited=[]
    for unit in units:
        for sheet in (unit['company'],unit['user'],unit['calc'].sheet):
            if not any(sheet is x for x in edited):edited.append(sheet)
    parts={sheet.title:package.sheet_part(sheet.title) for sheet in edited}
    changes={sheet.title:changed_cells(sheet,before[sheet.title]) for sheet in edited}
    for cells in changes.values():
        for address,value in cells.items():
            if isinstance(value,(datetime,date)):cells[address]=to_excel(value,edited[0].parent.epoch)
    users={}
    for unit in units:
        user=unit['user'];start=unit['start']
        first,last_col,bottom=user_list_range(start,unit['last']);ref=f'{first}1:{last_col}{bottom}'
        filtered=bool(user.auto_filter.ref and user.auto_filter.filterColumn)
        for path in package.tables.get(parts[user.title],[]):
            table=Table.from_tree(fromstring(package.read(path)))
            left,top,right,_=range_boundaries(table.ref)
            if top==1 and left==start and right==start+25:
                filtered=filtered or bool(table.autoFilter and table.autoFilter.filterColumn)
                package.parts[path]=xlsx_patch.patch_table(package.read(path),ref)
        unit['filtered']=filtered;users[user.title]=(ref,filtered)
        quoted=user.title.replace("'","''");index=[name for name,_ in package.sheets].index(user.title)
        package.parts[package.workbook]=xlsx_patch.patch_workbook(package.read(package.workbook),index,
            f"'{quoted}'!${first}$1:${last_col}${bottom}" if user.auto_filter.ref else None)
    for part in package.worksheets:
        sheet=next((s for s in edited if parts[s.title]==part),None)
        if sheet is None:
            # Old calculated results must not remain anywhere in the new invoice.
            package.parts[part]=xlsx_patch.patch_sheet(package.read(part),{});continue
        ref,filtered=users.get(sheet.title,(None,False));is_user=ref is not None
        package.parts[part]=xlsx_patch.patch_sheet(package.read(part),changes[sheet.title],
            cache=cache.get(sheet.title),formulas=snapshot(sheet),
            filter_ref=ref if is_user else None,unhide=is_user and filtered,style_row=2 if is_user else None)
    blob=package.build()
    # Read the finished copy back: every changed cell must hold the intended value.
    with warnings.catch_warnings():
        warnings.simplefilter('ignore')
        check=excel().load_workbook(xlsx_patch.Package(blob).reading_copy(),keep_links=False)
    for sheet in edited:
        saved=snapshot(check[sheet.title]);expected=snapshot(sheet)
        if saved!=expected:
            bad=sorted(r for r in {*saved,*expected} if saved.get(r)!=expected.get(r))[:5]
            raise ValueError(units[0]['company'].title+': 저장된 청구서 확인에 실패했습니다 ('+sheet.title+' '+', '.join(bad)+').')
    # No row of the previous quarter may survive below or between the new rows.
    for unit in units:
        kept=count_user_rows(check[unit['user'].title],unit['start'])
        if kept!=unit['last']-1:raise ValueError(f"{unit['company'].title}: {unit['user'].title} 행 수가 맞지 않아 저장을 중단했습니다 (신규 {unit['last']-1}행 / 저장 {kept}행).")
    return blob

def reject_linked_formulas(company,calc):
    """An amount calculated from another workbook would silently stay wrong."""
    cells=[(calc.sheet,calc.at(f'{c}{r}')) for r in range(13,18) for c in ('HI' if r<16 else 'I')]+[(company,f'{c}{r}') for r in (5,6,12,13) for c in 'DEFG']
    linked=[sheet.title+'!'+ref for sheet,ref in cells if isinstance(sheet[ref].value,str) and sheet[ref].value.startswith('=')
            and xlsx_patch.FORMULA_LINK.search(sheet[ref].value)]
    if linked:raise ValueError(company.title+': 청구금액 계산 수식이 다른 엑셀 파일을 참조합니다. 원본에서 이 파일의 시트를 참조하도록 고쳐 주세요: '+', '.join(linked))

def object_notes(code,package):
    notes=[]
    if package.has('xl/externalLinks/'):notes.append(code+': 외부 파일 연결을 원본 그대로 유지했습니다. Excel의 연결 업데이트 안내가 나올 수 있습니다.')
    if package.has('xl/pivotTables/','xl/queryTables/'):notes.append(code+': 피벗·쿼리 표는 원본 그대로여서 이전 분기 자료가 보일 수 있습니다. Excel에서 새로 고침하세요.')
    if re.search(r'20\d{2}|\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\b',package.drawing_text(),re.I):
        notes.append(code+': 도형·텍스트 상자에 날짜로 보이는 글자가 있습니다. 도형 안의 글자는 바뀌지 않으니 확인하세요.')
    return notes

def validate_original_formulas(company,user,calc,start,basis,currency,periods,records):
    """Do not silently replace or guess formulas in an existing statement."""
    for row in range(13,16):
        for col in 'I':
            value=calc.formula(f'{col}{row}')
            if not isinstance(value,str) or not value.startswith('='):
                raise ValueError(company.title+': '+calc.title+' '+calc.at(col+str(row))+' 수식이 없어 원본을 확인해야 합니다.')
    if basis=='estimate':
        fees=[x+'15' for x in 'EF' if calc.has(x)]
        for address,expected in (('H14',('=I13-I12','=-I12+I13','=SUM(I13,-I12)')),
                ('I16',('=I15-G15','=I15-G15-H15','=I15-(G15+H15)','='+'+'.join(fees),f'=SUM({fees[0]}:{fees[-1]})','=SUM('+fees[0]+')'*(len(fees)==1)))):
            value=calc.formula(address)
            if not isinstance(value,str) or re.sub(r'\s|\$','',value).upper() not in expected:
                raise ValueError(f'{company.title}: {calc.title} {calc.at(address)} 예상분·소급 수식을 확인하세요. 현재 내용: {str(calc[address].value)[:120]}')
    else:
        h=calc['H14'].value
        if isinstance(h,str) and h.startswith('='):
            raise ValueError(company.title+': 실사용 청구용 원본에 소급 수식이 있어 확인이 필요합니다.')
    for col in 'DEF':
        for row in (5,6,12,13):
            address=f'{col}{row}';formula=company[address].value
            if not isinstance(formula,str) or not formula.startswith('='):
                raise ValueError(company.title+': 회사코드 시트 '+address+' 수식이 없어 원본을 확인해야 합니다.')
        if currency=='JPY':
            formula=re.sub(r'\s|\$','',company[col+'12'].value).upper()
            if '100' not in formula and 'D9' not in formula:
                raise ValueError(company.title+': '+col+'12에 JPY 100엔 기준 환산이 없어 확인이 필요합니다.')

def split_arguments(text):
    out=[];depth=0;quote='';part=''
    for ch in text:
        if quote:
            if ch==quote:quote=''
        elif ch in '"\'':quote=ch
        elif ch in '([{':depth+=1
        elif ch in ')]}':depth-=1
        elif ch==',' and not depth:out.append(part.strip());part='';continue
        part+=ch
    return [*out,part.strip()]

def evaluate_count(formula,calc,user,start,rows):
    """Result of COUNTIF(S) terms joined by "+" for the new list, else None."""
    if not isinstance(formula,str) or not formula.startswith('='):return None
    term=r"COUNTIFS?\(((?:[^()\"']|\"[^\"]*\"|'[^']*')*)\)"
    body=formula[1:].strip()
    if not re.fullmatch(term+r'(?:\s*\+\s*'+term+')*',body,re.I):return None
    own=lambda name,sheet:(sheet is calc.sheet) if not name else name[:-1].strip("'").replace("''","'").casefold()==sheet.title.casefold()
    sheet_name=r"((?:'(?:[^']|'')+'|[^'!\s:]+)!)?"
    def criterion(text):
        m=re.fullmatch(sheet_name+r'(\$?[A-Za-z]{1,3}\$?\d+)(?:\s*&\s*"([^"]*)")?',text)
        if m and own(m[1],calc.sheet):
            value=calc.sheet[m[2].replace('$','')].value
            if value is None or isinstance(value,str) and value.startswith('='):return None
            return value if m[3] is None else str(value)+m[3]
        m=re.fullmatch(r'"([^"]*)"',text)
        if m:return m[1]
        return float(text) if re.fullmatch(r'\d+(?:\.\d+)?',text) else None
    def number(value):
        try:return None if isinstance(value,bool) else float(value)
        except (TypeError,ValueError):return None
    def matcher(value):
        if isinstance(value,str) and (value=='' or value[0] in '<>=' or '~' in value):return None
        if number(value) is not None:return lambda x:number(x)==number(value)
        pattern=''.join('.*' if c=='*' else '.' if c=='?' else re.escape(c) for c in str(value))
        return lambda x:isinstance(x,str) and bool(re.fullmatch(pattern,x,re.I|re.S))
    total=0
    for m in re.finditer(term,body,re.I):
        args=split_arguments(m[1])
        if len(args)<2 or len(args)%2:return None
        tests=[]
        for area,wanted in zip(args[::2],args[1::2]):
            r=re.fullmatch(sheet_name+r'\$?([A-Za-z]{1,3})(?:\$?(\d+))?:\$?([A-Za-z]{1,3})(?:\$?(\d+))?',area)
            if not r or not own(r[1],user) or r[2].upper()!=r[4].upper():return None
            index=xlsx_patch.split_ref(r[2]+'1')[1]-start;value=criterion(wanted);test=matcher(value) if value is not None else None
            if not 0<=index<26 or test is None:return None
            tests.append((index,int(r[3] or 1),int(r[5] or 1048576),test))
        total+=sum(all(top<=n<=bottom and test(row[index]) for index,top,bottom,test in tests) for n,row in enumerate(rows,2))
    return total

def repair_formulas(code,user,calc,start,periods,records):
    """Keep head-count and fee formulas that are right for the new list.

    A formula that would give a wrong or unverifiable result is replaced in the
    new file only, and each replacement is reported with its former text.
    """
    notes=[];rows=[row for period in periods for row in records[period]]
    prefix='' if calc.sheet is user else "'"+user.title.replace("'","''")+"'!"
    month_col=make_col(start+1);type_col=make_col(start+25)
    fixed=lambda ref:re.sub(r'([A-Z]+)(\d+)',r'$\1\2',ref)
    for row,period in enumerate(periods,13):
        month=int(period[-2:]);names=[r[1] for r in records[period]]
        for count,fee,label in (('C','E','Light-A'),('D','F','Light-C')):
            if not calc.has(count):continue
            cell=calc[f'{count}{row}'];old=cell.value
            expected=sum(str(r[-1] or '').casefold()==label.casefold() for r in records[period])
            if evaluate_count(old,calc,user,start,rows)!=expected:
                head=calc[f'{count}11'];kind=head.coordinate if str(head.value or '').casefold()==label.casefold() else ''
                kind=re.sub(r'(\d+)',r'$\1',kind) if kind else f'"{label}"'
                wanted=[fixed(calc.at(f'B{row}'))]
                if any(isinstance(v,str) and v.endswith('.') for v in names):wanted.append(wanted[0]+'&"."')
                if any(isinstance(v,(int,float)) for v in names):wanted.append(str(month))
                new='='+'+'.join(f'COUNTIFS({prefix}${month_col}:${month_col},{x},{prefix}${type_col}:${type_col},{kind})' for x in wanted)
                cell.value=new
                if evaluate_count(new,calc,user,start,rows)!=expected:raise ValueError(f'{code}: {calc.title} {cell.coordinate} 인원 수식을 확인할 수 없습니다. 현재 내용: {str(old)[:120]}')
                notes.append(f'{calc.title} {cell.coordinate} 인원 수식이 새 명단의 인원({expected}명)과 맞지 않아 고쳤습니다. 이전: {str(old)[:160]} → 변경: {new}')
            cell=calc[f'{fee}{row}'];old=cell.value;text=str(calc.formula(f'{fee}{row}') or '').replace('$','').upper()
            if set(re.findall(r"[A-Z]{1,3}\d+",text))!={f'{count}{row}',f'{count}{row-9}'} or '*' not in text or '[' in text or '!' in text:
                new=f'={calc.at(f"{count}{row}")}*{calc.at(f"{count}{row-9}")}';cell.value=new
                notes.append(f'{calc.title} {cell.coordinate} 금액 수식이 같은 달 인원×단가가 아니어서 고쳤습니다. 이전: {str(old)[:160]} → 변경: {new}')
    return notes

def compatible_with_cache(company,user,calc,start,periods,basis):
    """Cache only if every relevant formula is exactly the known calculation."""
    if start!=11 or calc.sheet is not user or not calc.standard:return False
    quoted="'"+user.title.replace("'","''")+"'"
    names=(quoted,user.title) if re.fullmatch(r'[A-Za-z]+',user.title) else (quoted,)
    for col in 'CD':
        for row in range(13,16):
            month=int(periods[row-13][-2:])
            expected=(f'=COUNTIFS($L:$L,$B{row},$AJ:$AJ,{col}$11)'
                f'+COUNTIFS($L:$L,{month},$AJ:$AJ,{col}$11)'
                f'+COUNTIFS($L:$L,$B{row}&".",$AJ:$AJ,{col}$11)')
            if user[f'{col}{row}'].value!=expected:return False
    for row in range(13,16):
        if user[f'E{row}'].value!=f'=C{row}*C{row-9}' or user[f'F{row}'].value!=f'=D{row}*D{row-9}':return False
        if user[f'I{row}'].value!=f'=SUM(E{row}:H{row})':return False
    if basis=='estimate' and (user['H14'].value!='=I13-I12' or user['I16'].value!='=I15-G15'):return False
    if basis=='actual' and user['H14'].value not in (None,0):return False
    for j,col in enumerate('DEF'):
        row=14+j if basis=='estimate' else 13+j
        if company[col+'5'].value not in [f'={name}!I{row}' for name in names]:return False
        if company[col+'12'].value!=f'=IF({col}6="","",IFERROR({col}6/($E$9/$D$9),"Unconfirmed"))':return False
    if user['I17'].value!=('=SUM(I14:I16)' if basis=='estimate' else '=SUM(I13:I15)'):return False
    return True

def decode(v):
    try:raw=base64.b64decode(v,validate=True)
    except Exception:raise ValueError('엑셀 파일을 읽을 수 없습니다.')
    if len(raw)>20*1024*1024:raise ValueError('개별 파일은 20MB 이하여야 합니다.')
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        if sum(x.file_size for x in z.infolist())>150*1024*1024:raise ValueError('압축 해제 크기가 너무 큽니다.')
    return raw

def norm(v):
    return re.sub(r'[\s_\-]+','',str(v or '')).casefold()

def decimal(v,context):
    try:
        x=Decimal(str(v).replace(',',''))
        if not x.is_finite():raise ValueError()
        return x
    except (InvalidOperation,ValueError,TypeError):raise ValueError(context+' 숫자 또는 저장된 수식 결과를 확인하세요.')

def find_sheet(wb,period):
    names=(period,period[2:],period.replace('.',''))
    for name in names:
        if name in wb.sheetnames:return wb[name]
    raise ValueError(period+' Monthly 시트가 없습니다.')

def extract_rates(sheet,client=None):
    # The fixed table is below the entity list; use labels rather than row numbers.
    positions=[]
    for row in sheet.iter_rows(max_row=min(sheet.max_row,10000),max_col=min(sheet.max_column,120)):
        for cell in row:
            if norm(cell.value) in ('licensecount','licencecount'):positions.append((cell.row,cell.column))
    if not positions:raise ValueError(f'{sheet.title}: License Count 표를 찾지 못했습니다.')
    candidates=[]
    for row,col in positions:
        for header_row in range(row,min(row+4,sheet.max_row)+1):
            labels={}
            for colidx in range(max(1,col),min(sheet.max_column,col+40)+1):
                label=norm(sheet.cell(header_row,colidx).value)
                if label in ('std','la','lb','lc'):labels.setdefault(label,[]).append(colidx)
            required=('la','lb','lc') if client=='전자' else ('std','la','lb','lc')
            if (all(len(labels.get(k,[]))==2 for k in required)
                    and all(len(v)==2 for v in labels.values())):
                for total_row in range(header_row+1,min(header_row+5,sheet.max_row)+1):
                    if not any(norm(sheet.cell(total_row,j).value)=='total' for j in range(max(1,col-2),min(sheet.max_column,col+5)+1)):continue
                    candidates.append((labels,total_row))
    unique={}
    for labels,total_row in candidates:
        signature=(total_row,tuple((k,tuple(labels[k])) for k in ('std','la','lb','lc') if k in labels))
        unique[signature]=(labels,total_row)
    candidates=list(unique.values())
    if len(candidates)!=1:raise ValueError(f'{sheet.title}: License Count 표가 없거나 서로 다른 표가 여러 개입니다. 표 구조를 확인하세요.')
    labels,row=candidates[0];out=[]
    for key in ('std','la','lb','lc'):
        if key not in labels:continue
        count=decimal(sheet.cell(row,labels[key][0]).value,f'{sheet.title} {key} 인원')
        amount=decimal(sheet.cell(row,labels[key][1]).value,f'{sheet.title} {key} 금액')
        if count<0 or (count==0 and amount!=0):raise ValueError(f'{sheet.title}: {key} 인원/금액 불일치')
        out.append({'type':key,'count':str(count),'amount':str(amount),'rate':str(amount/count) if count else ''})
    return out

def upload_rates(c,p,now):
    client=billing_tracker.validate_client(p.get('client'))
    wb=excel().load_workbook(io.BytesIO(decode(p.get('data',''))),read_only=True,data_only=True)
    periods=p.get('periods')
    if not isinstance(periods,list) or not periods or len(periods)>36:raise ValueError('Monthly 연월을 선택하세요.')
    result=[]
    for month in periods:
        month=billing_tracker.monthvalue(month).replace('-','.')
        if not c.execute('SELECT 1 FROM billing WHERE client=? AND period=?',(client,month)).fetchone():
            raise ValueError(month+' Monthly를 먼저 등록하세요.')
        sheet=find_sheet(wb,month);rates=extract_rates(sheet,client)
        result.append({'period':month,'sheet':sheet.title,'rates':rates})
    for item in result:
        for r in item['rates']:
            c.execute('''INSERT INTO statement_license_rates VALUES(?,?,?,?,?,?,?,?)
             ON CONFLICT(client,period,license_type) DO UPDATE SET headcount=excluded.headcount,
             amount=excluded.amount,rate=excluded.rate,source_sheet=excluded.source_sheet,updated_at=excluded.updated_at''',
             (client,item['period'],r['type'],r['count'],r['amount'],r['rate'],item['sheet'],now))
        mark_rate_status(c,client,item['period'],True,'',now)
    return {'periods':result}

def mark_rate_status(c,client,period,valid,message,now):
    c.execute('''INSERT INTO statement_license_status VALUES(?,?,?,?,?)
      ON CONFLICT(client,period) DO UPDATE SET valid=excluded.valid,message=excluded.message,updated_at=excluded.updated_at''',
      (client,period,int(valid),str(message)[:500],now))

def rates_from_blob(blob,client,periods):
    wb=excel().load_workbook(io.BytesIO(blob),read_only=True,data_only=True)
    result={}
    for period in periods:
        try:
            sheet=find_sheet(wb,period)
            result[period]={'period':period,'sheet':sheet.title,'rates':extract_rates(sheet,client)}
        except Exception as exc:
            result[period]={'period':period,'error':str(exc)}
    wb.close()
    return result

def save_rates(c,client,item,now):
    rates=item.get('rates')
    if not isinstance(rates,list) or not rates:raise ValueError('단가표 데이터 오류')
    seen=set()
    for r in rates:
        typ=r.get('type')
        if typ not in ('std','la','lb','lc') or typ in seen:raise ValueError('단가 유형 오류')
        seen.add(typ)
        count=decimal(r.get('count'),'인원');amount=decimal(r.get('amount'),'금액')
        if count<0 or (count==0 and amount!=0):raise ValueError('인원과 금액 오류')
        rate=amount/count if count else None
        c.execute('''INSERT INTO statement_license_rates VALUES(?,?,?,?,?,?,?,?)
         ON CONFLICT(client,period,license_type) DO UPDATE SET headcount=excluded.headcount,
         amount=excluded.amount,rate=excluded.rate,source_sheet=excluded.source_sheet,updated_at=excluded.updated_at''',
         (client,item['period'],typ,str(count),str(amount),str(rate) if rate is not None else '',str(item.get('sheet',''))[:100],now))

def status(c,client,bill_month):
    client=billing_tracker.validate_client(client)
    year,mm=map(int,billing_tracker.monthvalue(bill_month).split('-'))
    if mm not in (3,6,9,12):raise ValueError('분기 청구월을 선택하세요.')
    periods=[]
    for off in (-3,-2,-1):
        idx=year*12+mm-1+off
        month=f'{idx//12:04d}.{idx%12+1:02d}'
        registered=bool(c.execute('SELECT 1 FROM billing WHERE client=? AND period=? LIMIT 1',(client,month)).fetchone())
        saved={r['license_type']:dict(r) for r in c.execute('SELECT * FROM statement_license_rates WHERE client=? AND period=?',(client,month))}
        state=c.execute('SELECT valid,message FROM statement_license_status WHERE client=? AND period=?',(client,month)).fetchone()
        valid=not state or bool(state['valid'])
        missing=[k for k in ('la','lc') if not valid or k not in saved or not saved[k]['rate']]
        periods.append({'period':month,'monthly_registered':registered,'missing_rates':missing,'rates':saved,
                        'reason':state['message'] if state and not valid else ''})
    return {'periods':periods}

def lookup_today_fx(c,client,now,fetcher=None):
    import hana_fx,issued_invoices
    client=billing_tracker.validate_client(client);day=date.today().isoformat()
    rates={'KRW':'1'};sources={'KRW':'원화'}
    for cur in hana_fx.CURRENCIES:
        item=issued_invoices._issue_rate(c,client,day,cur)
        if item:
            rate,unit,source=item;rates[cur]=str(rate);sources[cur]=source
    missing=[cur for cur in hana_fx.CURRENCIES if cur not in rates]
    error=''
    if missing:
        try:
            result=(fetcher or hana_fx.fetch_rates)(day)
            if result.get('rate_date')!=day or not result.get('date_verified') or not result.get('round_verified'):
                raise ValueError('최초 고시 날짜 또는 회차를 확인하지 못했습니다.')
            for cur in missing:
                raw=result['rates'].get(cur)
                if raw is None:continue
                rate=decimal(raw,cur+' 환율')
                if rate<=0:raise ValueError(cur+' 환율 오류')
                rates[cur]=str(rate);sources[cur]=hana_fx.SOURCE
                c.execute('''INSERT INTO hana_daily_rates(rate_date,currency,rate,unit,source,fetched_at)
                  VALUES(?,?,?,?,?,?) ON CONFLICT(rate_date,currency) DO UPDATE SET
                  rate=excluded.rate,unit=excluded.unit,source=excluded.source,fetched_at=excluded.fetched_at''',
                  (day,cur,str(rate),100 if cur=='JPY' else 1,hana_fx.SOURCE,now))
        except Exception as exc:error=str(exc)
    return {'rate_date':day,'rates':rates,'sources':sources,'error':error}

def parse_users(file,period):
    wb=excel().load_workbook(io.BytesIO(decode(file['data'])),read_only=True,data_only=True)
    requested=str(file.get('sheet','')).strip()
    sheets=[wb[requested]] if requested in wb.sheetnames else ([s for s in wb if '구독료' in s.title and '대상' in s.title] if not requested else [])
    if len(sheets)!=1:raise ValueError(period+': 구독료 대상 시트 이름을 지정하세요. 시트가 없거나 여러 개입니다.')
    ws=sheets[0];matched=None
    for row in ws.iter_rows(min_row=1,max_row=min(ws.max_row,30),values_only=True):
        values=[norm(x) for x in row]
        if all(norm(k) in values for k in HEADERS):
            indexes=[values.index(norm(k)) for k in HEADERS]
            if len(set(indexes))!=len(indexes):raise ValueError(period+': 중복 열 제목')
            matched=indexes;break
    if matched is None:raise ValueError(period+': 사용자목록 열 제목을 찾지 못했습니다.')
    start=None
    # Scan once more to use the matching header row and preserve all following rows.
    for idx,row in enumerate(ws.iter_rows(values_only=True),1):
        if all(norm(k) in [norm(x) for x in row] for k in HEADERS):start=idx;break
    result={}
    y,m=map(int,period.split('-'))
    for row in ws.iter_rows(min_row=start+1,values_only=True):
        vals=[row[i] if i<len(row) else None for i in matched]
        code=str(vals[3] or '').strip()
        if not code:continue
        clean=[]
        for value in vals:
            if isinstance(value,(datetime,date)):value=value.isoformat()
            if isinstance(value,str) and value.startswith(('=','+','-','@')):value="'"+value
            clean.append(value)
        result.setdefault(code,[]).append([y,MONTHS[m-1],*clean])
    return result

USER_FILE_LIMIT=500*1024*1024
USER_LIST={}  # Latest uploaded list, in memory only: token, periods, index.

LIST_MONTHS={**{n.casefold():i for i,n in enumerate(MONTHS,1)},**{n.casefold():i for i,n in enumerate(FULL_MONTHS,1)},'sept':9}
def usage_periods(bill_month):
    year,month=quarter_month(bill_month)
    return [f'{i//12:04d}-{i%12+1:02d}' for i in range(year*12+month-4,year*12+month-1)]

def receive_users(stream,length,bill_month):
    """Spool the uploaded list to disk, index it by company, then delete it."""
    periods=usage_periods(bill_month)
    if length<=0:raise ValueError('사용자 목록 파일을 선택하세요.')
    if length>USER_FILE_LIMIT:raise ValueError('사용자 목록 파일은 500MB 이하여야 합니다.')
    with tempfile.TemporaryDirectory(prefix='pmo-users-') as folder:
        path=Path(folder)/'users.xlsx'
        with open(path,'wb') as target:
            while length:
                chunk=stream.read(min(1024*1024,length))
                if not chunk:raise ValueError('파일 전송이 중간에 끊겼습니다. 다시 시도하세요.')
                target.write(chunk);length-=len(chunk)
        try:index=parse_combined(path,periods)
        except zipfile.BadZipFile as exc:raise ValueError('사용자 목록 엑셀을 열 수 없습니다. 암호·문서보안(DRM) 또는 파일 손상을 확인해 주세요.') from exc
    counts={p:sum(map(len,index[p]['codes'].values())) for p in periods}
    companies=len({code for p in periods for code in index[p]['codes']})
    if not companies:raise ValueError('사용자 목록에 '+', '.join(periods)+' 자료가 없습니다.')
    token=uuid.uuid4().hex
    USER_LIST.clear();USER_LIST.update(token=token,periods=periods,index=index)
    return {'token':token,'periods':counts,'companies':companies}

def parse_combined(path,periods):
    """Read A2:Z from the first sheet and group by year/month and company."""
    with warnings.catch_warnings():
        warnings.simplefilter('ignore')
        wb=excel().load_workbook(path,read_only=True,data_only=True)
    try:return index_users(wb,periods)
    finally:wb.close()

def list_year(value):
    if isinstance(value,(datetime,date)):return value.year
    m=re.fullmatch(r"\s*(20\d{2})(?:\.0+)?\s*년?\s*",str(value if value is not None else ''))
    return int(m[1]) if m else None

def list_month(value):
    if isinstance(value,(datetime,date)):return value.month
    text=str(value if value is not None else '').strip().rstrip('.').casefold()
    if text in LIST_MONTHS:return LIST_MONTHS[text]
    m=re.fullmatch(r'(?:20\d{2}\s*[-./년]\s*)?(1[0-2]|0?[1-9])(?:\.0+)?\s*월?',text)
    return int(m[1]) if m else None

def find_user_table(wb):
    """(sheet, first data row, YEAR column) of the list, wherever it starts."""
    found=[]
    for ws in wb.worksheets:
        ws.reset_dimensions()  # Exported files may declare a wrong used range.
        for r,row in enumerate(ws.iter_rows(min_row=1,max_row=30,max_col=100,values_only=True),1):
            names=[norm(v) for v in row]
            at=next((i for i,x in enumerate(names) if x=='year' and names[i+1:i+2]==['month'] and names[i+5:i+7]==['회사코드','회사명']),None)
            if at is not None:found.append((ws,r+1,at+1));break
        if found and found[0][0] is wb.worksheets[0]:break
    if len(found)>1:raise ValueError('사용자 목록 표가 있는 시트가 여러 개입니다. 사용할 시트를 맨 앞으로 옮겨 주세요: '+', '.join(x[0].title for x in found))
    return found[0] if found else (wb.worksheets[0],2,1)

def index_users(wb,periods):
    if not wb.worksheets:raise ValueError('사용자 목록에 시트가 없습니다.')
    ws,top,left=find_user_table(wb)
    wanted=set(periods);result={p:{'codes':{},'names':{}} for p in periods}
    for rownum,row in enumerate(ws.iter_rows(min_row=top,min_col=left,max_col=left+25,values_only=True),top):
        if not any(v is not None and str(v).strip() for v in row):continue
        year,m=list_year(row[0]),list_month(row[1])
        if year is None or m is None:
            raise ValueError(f'사용자 목록 "{ws.title}" 시트 {rownum}행의 YEAR/MONTH를 읽을 수 없습니다. '
                f'현재 값: YEAR({make_col(left)}{rownum})="{str(row[0] if row[0] is not None else "빈칸")[:30]}", MONTH({make_col(left+1)}{rownum})="{str(row[1] if row[1] is not None else "빈칸")[:30]}"')
        period=f'{year}-{m:02d}'
        if period not in wanted:continue
        code=str(row[5] or '').strip()
        if not code:raise ValueError(f'사용자 목록 {rownum}행 회사코드가 없습니다.')
        clean=list(row)
        for i,value in enumerate(clean):
            if isinstance(value,(datetime,date)):clean[i]=value.isoformat()
            elif isinstance(value,str) and value.startswith(('=','+','-','@')):clean[i]="'"+value
            elif value is not None and not isinstance(value,(str,int,float)):clean[i]=str(value)
        clean[0]=year
        if not (isinstance(clean[1],str) and clean[1].casefold().rstrip('.')==MONTHS[m-1].casefold()) and clean[1]!=m:clean[1]=MONTHS[m-1]
        key=code.casefold()
        result[period]['codes'].setdefault(key,[]).append(clean)
        name=str(row[6] or '').strip().casefold()
        if name:result[period]['names'].setdefault(name,set()).add(key)
    return result

def resolve_user_rows(period_index,selected,period):
    """Monthly code matches F first, else uniquely matches the G company name."""
    key=selected.strip().casefold()
    if key in period_index['codes']:
        return key,period_index['codes'][key]
    candidates=period_index['names'].get(key,set())
    if len(candidates)>1:
        raise ValueError(selected+' '+period+': 사용자 목록의 회사명에 여러 회사코드가 연결되어 있습니다: '+', '.join(sorted(candidates)))
    if len(candidates)==1:
        source_code=next(iter(candidates))
        # Only take rows whose G value matched; other names under the same F
        # code must not leak into this company's statement.
        rows=[r for r in period_index['codes'][source_code] if str(r[6] or '').strip().casefold()==key]
        return source_code,rows
    raise ValueError(selected+' '+period+': 사용자 목록에 일치하는 회사코드(F열) 또는 회사명(G열)이 없습니다.')

def learned_rows(period_index,unit_code,period,user,start,others):
    """Rows for a company whose Monthly code is not in the list.

    The previous quarter's sheet shows which company code / name its people
    had.  Rows that another company claims by its own code are never taken.
    """
    text=lambda v:str(v or '').strip().casefold()
    pairs={(text(user.cell(r,start+5).value),text(user.cell(r,start+6).value)) for r in range(2,user.max_row+1)}
    pairs={p for p in pairs if p[0]}
    rows=[row for code in sorted({p[0] for p in pairs}) for row in period_index['codes'].get(code,[]) if (code,text(row[6])) in pairs]
    if not rows:
        raise ValueError(f"{unit_code} {period}: 사용자 목록에서 이 법인을 찾지 못했습니다. 회사코드(F열)나 회사명(G열)에 {unit_code}가 없고, 지난 분기 {user.title} 시트의 회사코드({', '.join(sorted({p[0].upper() for p in pairs})) or '비어 있음'})로도 찾지 못했습니다.")
    mine={id(r) for r in rows}
    for other in others:
        try:_,claimed=resolve_user_rows(period_index,other,period)
        except ValueError:continue
        if any(id(r) in mine for r in claimed):
            raise ValueError(f'{unit_code} {period}: 지난 분기 {user.title} 시트의 인원이 {other}와 같은 회사코드를 사용해 구분할 수 없습니다.')
    return rows,sorted({p[0].upper() for p in pairs})

def publish(folder,name,data):
    """Create one finished file without ever replacing an existing one."""
    try:
        with tempfile.TemporaryDirectory(prefix='.pmo-statement-',dir=folder) as stage:
            path=Path(stage)/'0'
            path.write_bytes(data)
            os.link(path,folder/name)  # Atomic creation on the same filesystem; never replaces.
    except FileExistsError as exc:
        raise ValueError('저장 폴더에 같은 이름의 파일이 있어 덮어쓰지 않았습니다: '+name) from exc
    except OSError as exc:
        raise ValueError('청구서를 저장하지 못했습니다. 저장 폴더 권한과 파일 시스템을 확인하세요: '+str(exc)) from exc

def generate_to_folder(c,p):
    """Create each company's file on its own; one failure does not stop others."""
    month=billing_tracker.monthvalue(p.get('bill_month'))
    quarter_month(month)
    folder=output_directory(month)
    items,failures=generate(c,p,folder)
    return {'output_directory':str(folder),'source_directory':str(source_directory(month)),
            'source_month':previous_quarter(month),'bill_month':month,
            'files':[item['file'] for item in items],'items':items,'failures':failures}

def formula_cache(company,user,basis,fx,unit,counts):
    """Evaluate the fixed template's simple formulas using the written inputs."""
    s=company;u=user
    required={
      'G5':'=SUM(D5:F5)','G6':'=SUM(D6:F6)',
      **{f'{col}6':f'=SUM({col}5:{col}5)' for col in 'DEF'},
      **{f'{col}13':f'=SUM({col}12)' for col in 'DEF'},
      'G12':'=IF(COUNT(D12:F12)=3,SUM(D12:F12),"")',
      'G13':'=IF(COUNT(D13:F13)=3,SUM(D13:F13),"")'}
    for address,formula in required.items():
        if s[address].value!=formula:
            raise ValueError('청구서 양식 '+address+' 수식이 달라 계산 결과를 저장할 수 없습니다.')
    def number(value):
        return float(value) if isinstance(value,(int,float)) and not isinstance(value,bool) else 0.0
    uc={}
    for i,row in enumerate(range(13,16)):
        a,b=counts[i];uc[f'C{row}']=a;uc[f'D{row}']=b
        uc[f'E{row}']=a*number(u.cell(4+i,3).value)
        uc[f'F{row}']=b*number(u.cell(4+i,4).value)
        if row==14 and basis=='estimate':uc['H14']=uc['I13']-number(u['I12'].value)
        h=uc.get(f'H{row}',number(u.cell(row,8).value))
        uc[f'I{row}']=sum((uc[f'E{row}'],uc[f'F{row}'],number(u.cell(row,7).value),h))
    if basis=='estimate':uc['I16']=uc['I15']-number(u['G15'].value)
    selected=[uc[f'I{row}'] for row in (range(14,17) if basis=='estimate' else range(13,16))]
    uc['I17']=sum(selected)
    sc={}
    for i,col in enumerate('DEF'):
        sc[col+'5']=selected[i];sc[col+'6']=selected[i]
        sc[col+'12']=selected[i]/(float(fx)/unit)
        sc[col+'13']=sc[col+'12']
    sc['G5']=sum(sc[col+'5'] for col in 'DEF')
    sc['G6']=sum(sc[col+'6'] for col in 'DEF')
    sc['G12']=sum(sc[col+'12'] for col in 'DEF')
    sc['G13']=sum(sc[col+'13'] for col in 'DEF')
    return {company.title:sc,user.title:uc}

def generate(c,p,folder):
    client=billing_tracker.validate_client(p.get('client'))
    month=billing_tracker.monthvalue(p.get('bill_month'))
    year,mm=map(int,month.split('-'))
    if mm not in (3,6,9,12):raise ValueError('현재 분기 청구월(3, 6, 9, 12월)만 지원합니다.')
    def relative(n):
        index=year*12+mm-1+n
        return f'{index//12:04d}-{index%12+1:02d}'
    periods=[relative(-3),relative(-2),relative(-1)]
    if not USER_LIST or p.get('user_token')!=USER_LIST['token'] or USER_LIST['periods']!=periods:
        raise ValueError('사용자 목록을 다시 선택해 주세요. 프로그램이 다시 시작되었거나 다른 파일로 바뀌었습니다.')
    users=USER_LIST['index']
    rates={}
    for period in periods:
        blocked=c.execute('SELECT message FROM statement_license_status WHERE client=? AND period=? AND valid=0',(client,period.replace('-','.'))).fetchone()
        if blocked:raise ValueError(period+' 최신 Monthly 단가표를 확인하세요: '+blocked['message'])
        for kind in ('la','lc'):
            r=c.execute('SELECT * FROM statement_license_rates WHERE client=? AND period=? AND license_type=?',(client,period.replace('-','.'),kind)).fetchone()
            if not r or not r['rate']:raise ValueError(period+'의 '+kind+' 단가가 없습니다. Monthly 및 단가표를 먼저 등록하세요.')
            rates[(period,kind)]=decimal(r['rate'],'단가')
    requested=p.get('codes')
    if not isinstance(requested,list) or not requested:raise ValueError('법인코드를 입력하세요.')
    codes=list(dict.fromkeys(str(x).strip() for x in requested if str(x).strip()))
    if len(codes)>150:raise ValueError('한 번에 150개 법인까지 생성 가능합니다.')
    exchange=p.get('rates')
    if not isinstance(exchange,dict):
        exchange={str(p.get('currency','')).upper():p.get('rate')}
    everyone=company_codes(c,client);active=active_codes(c,client,periods)
    resting={x.strip().casefold():inactive_reason(c,client,x,periods) for x in everyone if x not in active}
    # Closed companies can stay in Monthly with zero amounts only.
    marks=','.join('?' for _ in periods)
    idle={x['company_code'] for x in c.execute(f'SELECT company_code FROM billing WHERE client=? AND period IN ({marks}) GROUP BY company_code HAVING MAX(ABS(CAST(total AS REAL)))=0',(client,*(x.replace('-','.') for x in periods)))}
    index=FolderIndex(source_directory(month),everyone,active,group_parents(c,client))
    selected=[str(x).strip() for x in p['selected']] if isinstance(p.get('selected'),list) else []
    chosen=list(dict.fromkeys(x for code in [*codes,*selected] for x in index.bundle(code)))
    def fill(code,s,u,user_start,calc,before,issues,main_currency,taken):
        """Update one statement of the workbook in memory."""
        if billing_tracker.profile_settings(c,client,code)['cycle']!='quarter':raise ValueError(code+': 분기 청구 법인만 지원합니다.')
        cfg=c.execute('SELECT currency FROM sales_entity_config WHERE client=? AND company_code=?',(client,code)).fetchone()
        if not cfg and not main_currency:raise ValueError(code+': 법인별 설정에서 통화를 지정하세요.')
        currency=str(cfg['currency']).upper() if cfg else main_currency
        if currency not in ('USD','EUR','JPY','CNY','AUD','KRW'):raise ValueError(code+': 청구 통화를 확인하세요.')
        if main_currency and currency!=main_currency:raise ValueError(f'{code}: 같은 파일의 청구서와 통화가 다릅니다 ({main_currency} / {currency}). 법인 설정을 확인하세요.')
        fx=decimal(exchange.get(currency),currency+' 환율')
        if fx<=0:raise ValueError(currency+' 환율은 0보다 커야 합니다.')
        if currency=='KRW' and fx!=1:raise ValueError('KRW 환율은 1이어야 합니다.')
        unit=100 if currency=='JPY' else 1
        basis_row=c.execute('SELECT basis FROM overseas_billing_basis WHERE client=? AND company_code=?',(client,code)).fetchone()
        basis=basis_row['basis'] if basis_row else 'estimate'
        if basis not in ('actual','estimate'):raise ValueError(code+': 청구방식 오류')
        info=[];entity_rows={}
        for period in periods:
            row=c.execute('SELECT * FROM billing WHERE client=? AND period=? AND company_code=?',(client,period.replace('-','.'),code)).fetchone()
            if not row:raise ValueError(code+' '+period+' Monthly 금액이 없습니다.')
            info.append(dict(row))
            key=code.strip().casefold()
            if key in users[period]['codes'] or key in users[period]['names']:
                records=resolve_user_rows(users[period],code,period)[1]
            else:
                records,from_codes=learned_rows(users[period],code,period,u,user_start,[x for x in active if x!=code])
                note=f'{code}: 사용자 목록에 {code}가 없어 지난 분기 {u.title} 시트의 회사코드({", ".join(from_codes)})로 인원을 찾았습니다.'
                if note not in issues:issues.append(note)
            # The same person must not be billed by two selected companies.
            mine={id(r) for r in records};sharing=[x for x,ids in taken.get(period,[]) if ids & mine]
            for other in chosen:
                if other==code or other in sharing:continue
                try:rows=resolve_user_rows(users[period],other,period)[1]
                except ValueError:continue
                if any(id(r) in mine for r in rows):sharing.append(other)
            if sharing:raise ValueError(code+' / '+', '.join(sharing)+': 사용자 목록의 같은 인원을 중복 선택했습니다 ('+period+').')
            taken.setdefault(period,[]).append((code,mine))
            entity_rows[period]=records
        prev=None
        if basis=='estimate':
            prevperiod=relative(-4).replace('-','.')
            prev=c.execute('SELECT * FROM billing WHERE client=? AND period=? AND company_code=?',(client,prevperiod,code)).fetchone()
            if not prev:raise ValueError(code+' '+prevperiod+' Monthly 이전 예상분 근거가 없습니다.')
        reject_linked_formulas(s,calc)
        for sheet in (s,u,calc.sheet):before.setdefault(sheet.title,snapshot(sheet))
        validate_original_formulas(s,u,calc,user_start,basis,currency,periods,entity_rows)
        today=date.today()
        s['B8']=f'{today.day} {MONTHS[today.month-1]} {today.year}(Billing Date)'
        s['D8']=currency;s['D9']=unit;s['E9']=float(fx)
        # Preserve the original heading text and formatting; only update
        # its period and currency when the heading contains them.
        if isinstance(s['G11'].value,str) and not s['G11'].value.startswith('='):
            s['G11']=re.sub(r'\((?:USD|EUR|JPY|CNY|AUD|KRW)\)',f'({currency})',s['G11'].value,flags=re.I)
        for j in range(3):
            actual_date=date.fromisoformat(periods[j]+'-01')
            target_month=date(year,mm-2+j,1) if basis=='estimate' else actual_date
            col='DEF'[j]
            for address,unit_name in ((col+'4','KRW'),(col+'11',currency)):
                if not set_header_month(s,address,target_month,unit_name):
                    issues.append(f'{code}: {address} 제목은 수식이라 그대로 두었습니다. {MONTHS[target_month.month-1]}. {target_month.year} / {unit_name}로 표시되는지 확인하세요.')
        # Past quarter estimate reverses the earlier estimated subscription, without add-on.
        if basis=='estimate':
            calc['I12']=float(decimal(prev['total'],'이전 총액')-decimal(prev['addon'],'이전 부가서비스'))
            calc['B12']=MONTHS[int(periods[0][-2:])-1]
        month_counts=[];monthly_krw=[]
        for j,period in enumerate(periods):
            m=int(period[-2:]);calc.cell(4+j,2).value=MONTHS[m-1]
            for column,kind in ((3,'la'),(4,'lc')):
                if column in calc.columns:calc.cell(4+j,column).value=float(rates[(period,kind)])
            calc.cell(13+j,2).value=MONTHS[m-1]
            addon_cell=calc.cell(13+j,7)
            if addon_cell.data_type=='f':
                issues.append(f'{code}: {calc.title} {addon_cell.coordinate} 부가서비스에 있던 수식을 Monthly 부가서비스 금액으로 바꿨습니다. 이전: {str(addon_cell.value)[:160]}')
            addon_cell.value=float(decimal(info[j]['addon'],'부가서비스'))
            records=entity_rows[period];month_name=MONTHS[m-1].casefold()
            for record in records:
                raw=record[1]
                valid=(isinstance(raw,str) and raw.casefold() in (month_name,month_name+'.')) or (
                    isinstance(raw,(int,float)) and not isinstance(raw,bool) and raw==m)
                if not valid:raise ValueError(code+' '+period+': MONTH 값 '+repr(raw)+'은 Excel 인원 수식과 일치하지 않습니다. 월 영문 약자 또는 숫자를 확인하세요.')
            counts={kind:sum(str(row[-1] or '').casefold()==label.casefold() for row in records) for kind,label in (('la','Light-A'),('lc','Light-C'))}
            unknown=sorted({str(row[-1] or '(빈 유형)') for row in records if str(row[-1] or '').casefold() not in ('light-a','light-c')})
            if unknown:raise ValueError(code+' '+period+': 양식에 없는 사용자 유형 '+', '.join(unknown))
            for column,kind,label in ((3,'la','Light-A'),(4,'lc','Light-C')):
                if counts[kind] and column not in calc.columns:
                    raise ValueError(f'{code} {period}: {label} 사용자가 {counts[kind]}명 있지만 원본 청구서에 {label} 칸이 없어 금액이 빠집니다. 원본 양식에 {label} 칸을 추가해 주세요.')
            month_counts.append((counts['la'],counts['lc']))
            computed=counts['la']*rates[(period,'la')]+counts['lc']*rates[(period,'lc')]+decimal(info[j]['addon'],'부가서비스')
            monthly_krw.append((computed,decimal(info[j]['addon'],'부가서비스')))
            original=decimal(info[j]['total'],'Monthly 총액')
            if abs(computed-original)>Decimal('1'):
                issues.append(f'{code} {period}: 청구서 {computed:,.0f}원 / Monthly {original:,.0f}원, 차이 {computed-original:+,.0f}원. 인원·할인·특화비용·단가를 확인하세요.')
        if basis=='estimate':
            calc['B16']=MONTHS[mm-1]
            # The fourth unit-price row is the billing month (price left blank).
            if replace_month_text(str(calc['B7'].value or ''),date(year,mm,1)) is not None:calc['B7']=MONTHS[mm-1]
        issues.extend(repair_formulas(code,u,calc,user_start,periods,entity_rows))
        old_rows=count_user_rows(u,user_start)
        beside=0 if calc.sheet is u and calc.last>user_start else cells_after_user_list(u,user_start)
        if beside:issues.append(f'{code}: {u.title} 시트의 유형 열 오른쪽에 있는 값 {beside}개는 사용자 목록이 아니어서 그대로 두었습니다. 이전 분기 내용인지 확인하세요.')
        clear_user_rows(u,user_start)
        rowno=2
        for period in periods:
            for record in entity_rows[period]:
                for col,val in enumerate(record,user_start):u.cell(rowno,col).value=val
                rowno+=1
        cache={}
        if compatible_with_cache(s,u,calc,user_start,periods,basis):
            try:cache=formula_cache(s,u,basis,fx,unit,month_counts)
            except ValueError:issues.append(code+': 기존 수식이 검증 양식과 달라 편집 사용 후 재계산이 필요합니다.')
        else:
            issues.append(code+': 금액은 Excel에서 편집 사용을 눌러 재계산하면 표시됩니다.')
        # Same order as quarterly.components_for_slot, for a month-by-month check.
        people=[' · '.join(f'{label} {n:,}명' for label,n in (('Light-A',a),('Light-C',b)) if n) or '0명' for a,b in month_counts]
        detail=[{'amount':str(x),'note':people[j]+(f' · 부가서비스 {addon:,.0f}원' if addon else '')} for j,(x,addon) in enumerate(monthly_krw)]
        if basis=='estimate':
            detail=[{'amount':str(decimal(prev['addon'],'이전 부가서비스')-decimal(prev['total'],'이전 총액')),'note':'이전 예상분 차감'},*detail,
                    {'amount':str(monthly_krw[2][0]-monthly_krw[2][1]),'note':people[2]}]
        krw=sum(x for x,_ in monthly_krw)
        if basis=='estimate':
            krw+=monthly_krw[2][0]-monthly_krw[2][1]-(decimal(prev['total'],'이전 총액')-decimal(prev['addon'],'이전 부가서비스'))
        amount=(krw*unit/fx).quantize(Decimal('0.01'),rounding=ROUND_HALF_UP)
        return {'code':code,'company':s,'user':u,'calc':calc,'start':user_start,'last':rowno-1,'removed':old_rows,
                'cache':cache,'currency':currency,'fx':fx,'krw':krw,'amount':amount,'detail':json.dumps(detail,ensure_ascii=False)}
    def build(code):
        if not re.fullmatch(r'[A-Za-z0-9](?:[A-Za-z0-9 _.,()&-]{0,58}[A-Za-z0-9_)-])?',code):raise ValueError(code+': 파일명으로 쓸 수 없는 문자가 법인코드에 있습니다.')
        single=f'SINGLEX_HR_Specification of Transaction_{MONTHS[mm-1]}. {year}_{code}.xlsx'
        exists='저장 폴더에 같은 이름의 파일이 있어 덮어쓰지 않았습니다: '
        if not index.paths.get(code) and code in index.idle:
            raise ValueError(f'{code}: 합산 파일({index.idle[code].name})에 시트가 있지만 {resting.get(code.strip().casefold(),"이번 분기 청구 대상이 아닙니다")}.')
        current=FolderIndex(folder,everyone,active,group_parents(c,client))
        for name in index.bundle(code):
            if current.paths.get(name):
                raise ValueError(f'{code}: 저장 폴더에 이 법인의 청구서가 이미 있어 만들지 않았습니다: {current.paths[name][0].name} (다시 만들려면 기존 파일을 먼저 옮기세요.)')
        package,book,path,units,skipped=load_source(code,index,month,resting,idle)
        # Keep the previous file name (region, company list) and change its month.
        stem=replace_month_text(path.stem,date(year,mm,1))
        if stem is None and len(units)>1:raise ValueError(f'{code}: 합산 청구서 원본 파일명에서 청구월을 확인하지 못했습니다: {path.name}')
        filename=stem+'.xlsx' if stem else single
        if (folder/filename).exists():raise ValueError(exists+filename)
        before={};taken={};done=[];issues=[]
        for name,s,u,start,calc in units:
            notes=[]
            done.append(fill(name,s,u,start,calc,before,notes,done[0]['currency'] if done else '',taken))
            strip=lambda text:re.sub('^'+re.escape(name)+r':?\s*','',text)
            issues+=[(name+': ' if len(units)>1 else '')+strip(x) for x in notes]
        blob=write_copy(package,done,before,{k:v for x in done for k,v in x['cache'].items()})
        for x in done:
            if x['filtered']:issues.append(x['user'].title+' 시트에 걸려 있던 필터 조건을 해제했습니다. 새 사용자가 숨겨지지 않게 하기 위한 처리입니다.')
        for title in skipped:issues.append(f'{title} 시트는 이번 분기 청구 대상이 아니어서 고치지 않고 그대로 두었습니다. 지난 분기 내용이 남아 있으니 필요 없으면 Excel에서 지워 주세요.')
        issues+=[re.sub('^'+re.escape(code)+r':?\s*','',x) for x in object_notes(code,package)]
        publish(folder,filename,blob)
        c.execute('SAVEPOINT statement_record')
        try:
            for x in done:
                c.execute('''INSERT INTO statement_invoices(client,bill_month,company_code,currency,rate,billing_date,krw_total,amount,filename,updated_at,detail) VALUES(?,?,?,?,?,?,?,?,?,?,?)
                  ON CONFLICT(client,bill_month,company_code) DO UPDATE SET currency=excluded.currency,rate=excluded.rate,
                  billing_date=excluded.billing_date,krw_total=excluded.krw_total,amount=excluded.amount,
                  filename=excluded.filename,updated_at=excluded.updated_at,detail=excluded.detail''',
                  (client,month,x['code'],x['currency'],str(x['fx']),date.today().isoformat(),str(x['krw']),str(x['amount']),filename,datetime.now().isoformat(timespec='seconds'),x['detail']))
            c.execute('RELEASE statement_record')
        except Exception:
            c.execute('ROLLBACK TO statement_record');c.execute('RELEASE statement_record')
            (folder/filename).unlink(missing_ok=True);raise
        return {'code':code,'file':filename,'source':path.name,'notes':list(dict.fromkeys(issues)),
            'removed_rows':sum(x['removed'] for x in done),'written_rows':sum(x['last']-1 for x in done),
            'currency':done[0]['currency'],'rate':str(done[0]['fx']),'amount':str(sum(x['amount'] for x in done)),
            'units':[{'code':x['code'],'user_sheet':x['user'].title,'removed_rows':x['removed'],'written_rows':x['last']-1,'amount':str(x['amount'])} for x in done]}
    results=[];failures=[]
    for code in codes:
        try:results.append(build(code))
        except Exception as exc:
            if not isinstance(exc,ValueError):traceback.print_exc()
            failures.append({'code':code,'error':re.sub('^'+re.escape(code)+r':\s*','',str(exc)) or type(exc).__name__})
    return results,failures
