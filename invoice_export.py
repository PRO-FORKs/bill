"""Overseas Sales bulk upload: schema-managed codes, currency, and optional tax adjustment.
All amounts are invoice-currency units; no guessing SharePoint mapping values.
"""
import json
import re, io, zipfile, html
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from datetime import date

CURRENCIES=('USD','CNY','JPY','EUR','AUD','KRW')
HEADERS=['프로젝트 코드','아이템코드','아이템항번','청구처코드','세금계산서일자(증빙/매출일)','청구 금액','청구내역','수금조건','청구유형']

def setup(conn):
    conn.executescript('''
    CREATE TABLE IF NOT EXISTS sales_project_codes(client TEXT PRIMARY KEY, project_code TEXT NOT NULL DEFAULT '', updated_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS sales_entity_config(client TEXT NOT NULL, company_code TEXT NOT NULL,
      currency TEXT NOT NULL DEFAULT 'USD', item_sequence TEXT NOT NULL DEFAULT '', bill_to_code TEXT NOT NULL DEFAULT '',
      tax_adjustment TEXT NOT NULL DEFAULT '0', memo TEXT NOT NULL DEFAULT '', updated_at TEXT NOT NULL,
      PRIMARY KEY(client,company_code));
    CREATE TABLE IF NOT EXISTS sales_config_log(id INTEGER PRIMARY KEY AUTOINCREMENT, client TEXT NOT NULL, company_code TEXT NOT NULL, old_json TEXT, new_json TEXT, changed_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS sales_combined_groups (client TEXT NOT NULL, parent_code TEXT NOT NULL, member_code TEXT NOT NULL, updated_at TEXT NOT NULL, PRIMARY KEY(client,member_code));
    CREATE TABLE IF NOT EXISTS overseas_currency_rates(client TEXT NOT NULL,year INTEGER NOT NULL,cycle TEXT NOT NULL,
      term INTEGER NOT NULL,slot INTEGER NOT NULL,currency TEXT NOT NULL,rate_date TEXT NOT NULL,
      rate TEXT NOT NULL,rate_source TEXT NOT NULL,updated_at TEXT NOT NULL,
      PRIMARY KEY(client,year,cycle,term,slot,currency));
    CREATE TABLE IF NOT EXISTS sales_split_rows(client TEXT NOT NULL,company_code TEXT NOT NULL,updated_at TEXT NOT NULL,
      PRIMARY KEY(client,company_code));
    ''')

def split_heads(conn,client):
    """Main companies whose shared statement is uploaded as one row per company."""
    return {x['company_code'] for x in conn.execute('SELECT company_code FROM sales_split_rows WHERE client=?',(client,))}

def save_split(conn,p,now):
    client=p.get('client');configs(conn,client);code=str(p.get('company_code','')).strip()
    if not conn.execute('SELECT 1 FROM billing WHERE client=? AND company_code=? LIMIT 1',(client,code)).fetchone():raise ValueError('Monthly에 등록되지 않은 법인입니다.')
    if p.get('split') is True:conn.execute('INSERT OR REPLACE INTO sales_split_rows VALUES(?,?,?)',(client,code,now))
    else:conn.execute('DELETE FROM sales_split_rows WHERE client=? AND company_code=?',(client,code))
    return {'company_code':code,'split':p.get('split') is True}

def invoice_amount(value,cur):
    """JPY and KRW have no decimals; other currencies have two."""
    return decimal(value).quantize(Decimal('1') if cur in ('JPY','KRW') else Decimal('0.01'),rounding=ROUND_HALF_UP)

def currency(value):
    val=str(value or '').upper().strip()
    if val not in CURRENCIES:raise ValueError('통화코드를 확인하세요: '+val)
    return val

def decimal(value):
    try: n=Decimal(str(value).replace(',',''))
    except (InvalidOperation,ValueError):raise ValueError('유효하지 않은 숫자입니다.')
    if not n.is_finite():raise ValueError('유효하지 않은 숫자입니다.')
    return n

def configs(conn,client):
    if client not in ('화학','엔솔','이노텍','전자','마그나','LX판토스','LX세미콘','LX인터내셔널','MMA'):raise ValueError('회사 선택 오류')
    project=conn.execute('SELECT project_code FROM sales_project_codes WHERE client=?',(client,)).fetchone()
    rows=[dict(x) for x in conn.execute('SELECT * FROM sales_entity_config WHERE client=?',(client,))]
    groups=[dict(x) for x in conn.execute('SELECT parent_code,member_code FROM sales_combined_groups WHERE client=? ORDER BY parent_code,member_code',(client,))]
    return dict(project_code=project['project_code'] if project else '',rows=rows,groups=groups)

def save(conn,p,now):
    client=p.get('client');configs(conn,client)
    action=p.get('action');code=str(p.get('company_code','')).strip()
    if action=='project':
        val=str(p.get('project_code','')).strip()
        if len(val)>100:raise ValueError('프로젝트코드는 100자 이하로 입력하세요.')
        conn.execute('INSERT INTO sales_project_codes VALUES(?,?,?) ON CONFLICT(client) DO UPDATE SET project_code=excluded.project_code,updated_at=excluded.updated_at',(client,val,now))
    elif action=='entity':
        if not code:raise ValueError('법인코드를 입력하세요.')
        if not conn.execute('SELECT 1 FROM billing WHERE client=? AND company_code=? LIMIT 1',(client,code)).fetchone():raise ValueError('Monthly에 등록되지 않은 법인입니다.')
        cur=currency(p.get('currency','USD'))
        item=str(p.get('item_sequence','')).strip();bill=str(p.get('bill_to_code','')).strip()
        if len(code)>100 or len(item)>100 or len(bill)>100:raise ValueError('법인코드/항번/청구처코드가 너무 깁니다.')
        # Keep existing legacy tax/note values, even though the config UI no longer edits them.
        old=conn.execute('SELECT tax_adjustment,memo FROM sales_entity_config WHERE client=? AND company_code=?',(client,code)).fetchone()
        tax=old['tax_adjustment'] if old else '0'
        note=old['memo'] if old else ''
        # One transaction for mapping and schedule. Preserve the profile note,
        # and never change the schedule when an old/manual import omits it.
        if 'cycle' in p:
            import billing_tracker
            profile=billing_tracker.profile_settings(conn,client,code)
            billing_tracker.save(conn,{'action':'profile','client':client,
                'company_code':code,'cycle':p['cycle'],'custom_months':p.get('custom_months',''),
                'profile_note':profile['profile_note']},now)
        conn.execute('''INSERT INTO sales_entity_config VALUES(?,?,?,?,?,?,?,?)
         ON CONFLICT(client,company_code) DO UPDATE SET currency=excluded.currency,
         item_sequence=excluded.item_sequence,bill_to_code=excluded.bill_to_code,
         tax_adjustment=excluded.tax_adjustment,memo=excluded.memo,updated_at=excluded.updated_at''',
         (client,code,cur,item,bill,str(tax),note,now))
    else:raise ValueError('설정 작업 오류')
    return configs(conn,client)

def excel_xlsx(rows, headers=None):
    """Small Excel 2007+ workbook, stored as OOXML, with exact nine-column header."""
    def cell(col,row,v):
        address=f'{col}{row}'
        if isinstance(v,(int,Decimal)):
            whole=isinstance(v,Decimal) and v.as_tuple().exponent>=0
            return f'<c r="{address}" s="{4 if whole else 2}"><v>{v}</v></c>'
        if v is None:v=''
        fmt=' s="3"' if headers is not None else ''
        return f'<c r="{address}"{fmt} t="inlineStr"><is><t>{html.escape(str(v),quote=False)}</t></is></c>'
    letters='ABCDEFGHI'
    content=[]
    for i,values in enumerate([headers or HEADERS]+rows,1):
        cells=''.join(cell(letters[j],i,decimal(v) if headers is None and i>1 and j==5 else v) for j,v in enumerate(values))
        content.append(f'<row r="{i}"'+(' s="1" customFormat="1"' if i==1 else '')+'>'+cells+'</row>')
    xml='''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="20" customWidth="1"/><col min="2" max="4" width="18" customWidth="1"/><col min="5" max="5" width="24" customWidth="1"/><col min="6" max="6" width="20" customWidth="1"/><col min="7" max="7" width="62" customWidth="1"/><col min="8" max="9" width="22" customWidth="1"/></cols><sheetData>'''+''.join(content)+'''</sheetData><autoFilter ref="A1:I'''+str(len(rows)+1)+'''"/></worksheet>'''
    styles='''<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="맑은 고딕"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF27496D"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>'''
    files={
      '[Content_Types].xml':'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
      '_rels/.rels':'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
      'xl/workbook.xml':'<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="매출일괄업로드" sheetId="1" r:id="rId1"/></sheets></workbook>',
      'xl/_rels/workbook.xml.rels':'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
      'xl/styles.xml':styles,'xl/worksheets/sheet1.xml':xml}
    bio=io.BytesIO()
    with zipfile.ZipFile(bio,'w',zipfile.ZIP_DEFLATED) as z:
        for name,body in files.items():z.writestr(name,body)
    return bio.getvalue()

def folder_month(year,cycle,term):
    return f"{int(year):04d}-{int(term)*{'quarter':3,'half':6,'year':12}[cycle]:02d}"

def recorded(record,path):
    """The record belongs to this file, also after the user renamed it."""
    return bool(record) and (record['filename']==path.name or not (path.parent/record['filename']).exists())

def month_gaps(row,statement):
    """Which month differs between a statement and the current Monthly."""
    num=lambda x:decimal(x) if x is not None else None
    components=row['blocks'][-1]['components'];parts=statement['parts']
    if parts and len(parts)==len(components):
        pairs=[(c['label'],decimal(p['amount']),num(c['amount']),p['note']) for c,p in zip(components,parts)]
    elif statement['months'] and len(components)==3:
        pairs=[(c['label'],mine,num(c['amount']),'청구서 D5:F5 기준') for c,mine in zip(components,statement['months'])]
    elif statement['months']:
        # Edited or older files only show the three billed months.
        pairs=[(f'{month} 청구분',mine,num(info['amount']),'청구서 D5:F5 기준') for (month,info),mine in zip(sorted(row['billing_months'].items())[-3:],statement['months'])]
    else:return []
    return [{'label':label,'statement':str(mine),'monthly':str(theirs) if theirs is not None else None,
             'gap':str(mine-(theirs or 0)),'note':note} for label,mine,theirs,note in pairs if abs(mine-(theirs or 0))>1]

def records(conn,client,year,cycle,term):
    if cycle!='quarter':return {}
    return {x['company_code']:dict(x) for x in conn.execute(
        'SELECT * FROM statement_invoices WHERE client=? AND bill_month=?',(client,folder_month(year,cycle,term)))}

def folder_index(conn,client,year,cycle,term,q):
    import statement_export
    included={r['company_code'] for r in q['rows'] if r['included']}
    # A closed company may still have its old sheet in a shared file.
    billed={r['company_code'] for r in q['rows'] if r['included'] and any(
        c['amount'] is not None and not c['estimated'] for b in r['blocks'] for c in b['components'])}
    index=statement_export.FolderIndex(statement_export.SOURCE_ROOT/folder_month(year,cycle,term),
        statement_export.company_codes(conn,client),sorted(billed),statement_export.group_parents(conn,client))
    # For files made here the record tells which sheets were really updated.
    made=records(conn,client,year,cycle,term)
    for path,members in index.members.items():
        updated=[x for x in members if recorded(made.get(x),path)]
        if len(members)>1 and members[0] in updated:
            for code in set(members)-set(updated):index.paths[code].remove(path)
            index.members[path]=updated
    index.paths={code:paths for code,paths in index.paths.items() if paths}
    return index,included

def statement_list(conn,client,year,cycle,term):
    """Overseas companies whose statement file is in the billing-month folder."""
    import quarterly,statement_export
    q=quarterly.get(conn,client,year,cycle,int(term));month=folder_month(year,cycle,term)
    settings=configs(conn,client);parent_of={g['member_code']:g['parent_code'] for g in settings['groups']}
    names={x['company_code']:x['company_name'] for x in conn.execute('SELECT company_code,company_name FROM billing WHERE client=? ORDER BY period',(client,))}
    index,included=folder_index(conn,client,year,cycle,term,q);made=records(conn,client,year,cycle,term)
    config={x['company_code']:x for x in settings['rows']};rows={};other=[];split=split_heads(conn,client)
    ready=lambda code:bool(config.get(code,{}).get('item_sequence') and config.get(code,{}).get('bill_to_code'))
    for code,paths in index.paths.items():
        bundle=index.bundle(code);head=bundle[0]
        parent=parent_of.get(head,head);head=head if parent in bundle else parent
        members={m for m,p in parent_of.items() if p==head}|set(bundle)
        if not (included & {head,*members}):other.append(code);continue
        row=rows.setdefault(head,{'company_code':head,'company_name':names.get(head,head),'files':[],'members':set(),
            'currency':config.get(head,{}).get('currency','USD'),'duplicate':False,
            'ready':True,'split':head in split,
            'billing_date':made.get(head,{}).get('billing_date','')})
        row['members']|=members-{head}
        row['files']+=[p.name for p in paths if p.name not in row['files']];row['duplicate']=row['duplicate'] or len(paths)>1
    for row in rows.values():
        row['members']=sorted(row['members']);head=row['company_code']
        billed=[x for x in [head,*row['members']] if x in index.paths] if row['split'] else [head]
        row['unready']=[x for x in billed if not ready(x)];row['ready']=not row['unready']
    return {'month':month,'directory':str(statement_export.SOURCE_ROOT/month),
            'rows':sorted(rows.values(),key=lambda x:x['company_code']),'excluded':sorted(other)}

def statements(conn,client,year,cycle,term,codes,index):
    """Rate and amount of the selected statements; the file itself decides."""
    import statement_export
    files=index.paths;made=records(conn,client,year,cycle,term)
    out={};errors=[];notices=[]
    for code in codes:
        paths=files.get(code,[])
        if not paths:continue
        if len(paths)>1:errors.append(f'{code}: 청구월 폴더에 청구서가 여러 개입니다. 하나만 남겨 주세요: '+', '.join(p.name for p in paths));continue
        record=made.get(code)
        if not recorded(record,paths[0]):record=None
        try:found=statement_export.read_statement(paths[0],code)
        except Exception as exc:errors.append(f'{code}: 청구서 파일을 읽을 수 없습니다 ({paths[0].name}). {exc}');continue
        same=record and record['currency']==found['currency'] and abs(decimal(record['rate'])-found['rate'])<Decimal('0.0000001')
        item={**found,'krw_total':None,'source':'청구서 파일 금액','parts':None}
        if same:item['krw_total']=decimal(record['krw_total']);item['parts']=json.loads(record['detail'] or 'null')
        if found['amount'] is None:
            if same:item['amount']=decimal(record['amount']);item['source']='청구서 생성 기록'
            else:item['source']='Monthly ÷ 청구서 환율'
        elif same and abs(found['amount']-decimal(record['amount']))>Decimal('0.01'):
            notices.append(f"{code}: 청구서 파일의 금액({found['amount']:,})이 처음 만들 때({decimal(record['amount']):,})와 다릅니다. 파일 금액을 사용합니다.")
            item['krw_total']=None;item['parts']=None
        if record and not same:notices.append(f"{code}: 청구서 파일의 환율({found['rate']} {found['currency']})이 처음 만들 때({record['rate']} {record['currency']})와 다릅니다. 파일 환율을 사용합니다.")
        out[code]=item
    return out,errors,notices

def prepare(conn,client,year,cycle,term,issue_date,codes):
    """Validate or export only the selected companies."""
    codes=list(dict.fromkeys(x.strip() for x in codes if x.strip()))
    if not codes:raise ValueError('매출일괄 업로드에 넣을 법인을 선택하세요.')
    import quarterly
    groups=configs(conn,client)['groups'];wanted=set()
    index,_=folder_index(conn,client,year,cycle,term,quarterly.get(conn,client,year,cycle,int(term)))
    # A shared file is always billed as a whole, and a payer with its members.
    more=set(codes)
    while more-wanted:
        wanted|=more
        more={g['member_code'] for g in groups if g['parent_code'] in wanted}|{x for code in wanted for x in index.bundle(code)}
    made,errors,notices=statements(conn,client,year,cycle,term,sorted(wanted),index)
    broken={e.split(':',1)[0] for e in errors}
    bundles=[b for b in index.members.values() if len(b)>1 and b[0] in wanted]
    return build(conn,client,year,cycle,term,issue_date,wanted,made,broken,errors,notices,bundles)

def build(conn,client,year,cycle,term,issue_date,wanted,made,broken,errors,notices,bundles):
    import quarterly
    date.fromisoformat(issue_date)
    year=int(year);term=int(term)
    q=quarterly.get(conn,client,year,cycle,term)
    settings=configs(conn,client)
    project=settings['project_code']
    out=[];out_codes=[];details=[];without=[];other_date=[];used={};seen=set();gaps=[]
    if not project:errors.append('계열사 프로젝트코드 미등록')
    grouped={x for g in settings['groups'] for x in (g['parent_code'],g['member_code'])}
    mapping={x['company_code']:x for x in settings['rows']}
    head_of={code:b[0] for b in bundles for code in b}
    split=split_heads(conn,client);parent_of={x['member_code']:x['parent_code'] for x in settings['groups']}
    alone=lambda code:bool({head_of.get(code),parent_of.get(code),parent_of.get(head_of.get(code)),code} & split)
    for r in q['rows']:
        if not r['included'] or r['company_code'] not in wanted:continue
        code=r['company_code'];seen.add(code)
        if code in broken:continue
        cfg=mapping.get(code,{})
        # Sheets of a shared file follow the settings of its main company.
        if code in head_of and code not in mapping:cfg=mapping.get(head_of[code],{})
        cur=currency(cfg.get('currency','USD'))
        if code not in made:
            # Only amounts that a statement really shows may be billed.
            if code in grouped:without.append(code)
            else:errors.append(f'{code}: 청구월 폴더에 청구서가 없습니다. 폴더 새로고침 후 다시 선택하세요.')
            continue
        # A separate row needs the company's own codes, never those of another.
        own=mapping.get(code,{}) if alone(code) else cfg
        item=own.get('item_sequence','');bill=own.get('bill_to_code','')
        if (not item or not bill) and (alone(code) or head_of.get(code,code)==code):errors.append(f'{code}: 아이템항번 또는 청구처코드 미등록')
        statement=made.get(code)
        if statement['currency']!=cur:
            errors.append(f"{code}: 청구서는 {statement['currency']}인데 법인 설정은 {cur}입니다. 통화를 확인하고 청구서를 다시 만드세요.");continue
        if statement['amount'] is None and r['missing_months']:errors.append(f'{code}: Monthly 누락 {", ".join(r["missing_months"])}');continue
        tax=decimal(cfg.get('tax_adjustment','0'))
        amount=statement['amount'];rate=statement['rate'];unit=100 if cur=='JPY' else 1
        if amount is None:
            amount=(decimal(r['krw_total'])*unit/rate).quantize(Decimal('0.01'),rounding=ROUND_HALF_UP)
            notices.append(f'{code}: 청구서 파일에 계산된 금액이 없어 Monthly 금액을 청구서 환율로 나눴습니다. 청구서를 Excel에서 열어 편집 사용 후 저장하면 파일 금액을 그대로 씁니다.')
        used.setdefault(cur,{}).setdefault(rate,[]).append(code)
        if statement['billing_date']!=issue_date:other_date.append(f"{code}({statement['billing_date'] or '날짜 확인 불가'})")
        krw=statement['krw_total'] if statement['krw_total'] is not None else sum(statement['months']) if statement['months'] else amount*rate/unit
        # A cent of rounding is worth at most half a cent times the rate.
        gap=krw-decimal(r['krw_total']);margin=Decimal('5')+rate/unit*Decimal('0.01')
        if abs(gap)>margin:gaps.append({'code':code,'statement':str(krw),'monthly':r['krw_total'],'gap':str(gap),'rows':month_gaps(r,statement)})
        amount=invoice_amount(amount,cur)
        details.append({'code':code,'currency':cur,'amount':str(amount),'rate':f'{rate.normalize():f}','date':statement['billing_date'],'source':statement['source']})
        if tax:notices.append(f'{code}: 세금 가산액 {tax} {cur}이 더해져 청구서 금액과 다릅니다.')
        amount+=tax
        if cycle=='quarter':
            begin=(term-1)*3+1;end=term*3
        elif cycle=='half':
            begin=(term-1)*6+1;end=term*6
        else:begin=1;end=12
        period=f'(`{year%100:02d}.{begin:02d} ~ `{year%100:02d}.{end:02d})'
        description=f'SINGLEX HR Service Fee for {code}{period}'
        out_codes.append(code)
        out.append([project,'SM-004',item,bill,issue_date,str(invoice_amount(amount,cur)),description,'현금입금 60일','분기' if cycle=='quarter' else '반기' if cycle=='half' else '연간'])
    parents={x['parent_code'] for x in settings['groups']}
    missed=sorted(wanted-seen-parents-{x['member_code'] for x in settings['groups']})
    if missed:errors.append('해외 청구 대상이 아니거나 제외된 법인입니다: '+', '.join(missed))
    # One shared file is one invoice line under its main company.
    for bundle in bundles:
        if alone(bundle[0]):continue
        lines={code:line for code,line in zip(out_codes,out) if code in bundle}
        lost=[code for code in bundle if code not in lines]
        if lost:errors.append(f'{bundle[0]}: 합산 청구서의 일부 금액을 확인하지 못했습니다: '+', '.join(lost));continue
        if len({mapping.get(code,mapping.get(bundle[0],{})).get('currency','USD') for code in bundle})>1:
            errors.append(f'{bundle[0]}: 합산 청구서의 통화가 서로 다릅니다.');continue
        lines[bundle[0]][5]=str(sum(decimal(x[5]) for x in lines.values()))
        kept=[(code,line) for code,line in zip(out_codes,out) if code not in bundle or code==bundle[0]]
        out_codes=[code for code,_ in kept];out=[line for _,line in kept]
    # Companies of one group stay together, the main company first.
    def place(pair):
        code=pair[0];head=head_of.get(code,code);head=parent_of.get(head,head) if head_of.get(parent_of.get(head))!=head else head
        return head,code!=head,code
    ordered=sorted(zip(out_codes,out),key=place);out_codes=[x for x,_ in ordered];out=[x for _,x in ordered]
    # Grouped billing: the payer may be a domestic HQ entity (e.g. C000)
    # that is in Monthly but is not an overseas quarterly estimate row.
    groups=[dict(x) for x in conn.execute(
        'SELECT parent_code,member_code FROM sales_combined_groups WHERE client=?',(client,))]
    if groups:
        row_map={code:line for code,line in zip(out_codes,out)}
        remove=set()
        for g in groups:
            parent,child=g['parent_code'],g['member_code']
            if child not in row_map or alone(child):continue
            # Already added up inside the shared file.
            if head_of.get(child)==child and head_of.get(parent)==child:continue
            parent_cfg=mapping.get(parent,{})
            if not parent_cfg.get('item_sequence') or not parent_cfg.get('bill_to_code'):
                errors.append(f'{parent}: 합산 대표 아이템항번 또는 청구처코드 미등록')
                continue
            if parent_cfg.get('currency','USD')!=mapping.get(child,{}).get('currency','USD'):
                errors.append(f'{parent} / {child}: 합산청구 통화가 다릅니다.')
                continue
            if parent not in row_map:
                if cycle=='quarter':
                    begin=(term-1)*3+1;end=term*3
                elif cycle=='half':
                    begin=(term-1)*6+1;end=term*6
                else:begin=1;end=12
                period=f'(`{year%100:02d}.{begin:02d} ~ `{year%100:02d}.{end:02d})'
                # The payer's own Monthly amount is not silently added: only
                # designated overseas child invoices are consolidated here.
                row_map[parent]=[project,'SM-004',parent_cfg['item_sequence'],
                    parent_cfg['bill_to_code'],issue_date,'0',
                    f'SINGLEX HR Service Fee for {parent}{period}',
                    '현금입금 60일','분기' if cycle=='quarter' else '반기' if cycle=='half' else '연간']
                out_codes.append(parent)
            row_map[parent][5]=str(invoice_amount(decimal(row_map[parent][5])+
                decimal(row_map[child][5]),parent_cfg.get('currency','USD')))
            remove.add(child)
        out=[row_map[code] for code in out_codes if code not in remove]
    if other_date:notices.append(f'증빙/매출일({issue_date})과 청구서 Billing Date가 다른 법인: '+', '.join(other_date))
    for cur,by_rate in used.items():
        if len(by_rate)>1:notices.append(f'{cur} 환율이 청구서마다 다릅니다: '+' / '.join(f'{rate} ({", ".join(codes)})' for rate,codes in by_rate.items()))
    if without:notices.append(f'합산 그룹에 있지만 청구서 파일이 없어 금액에 넣지 않은 법인 {len(without)}개: '+', '.join(without))
    if not out:errors.append('내보낼 해외 청구 대상이 없습니다.')
    return dict(rows=out,errors=errors,notices=notices,details=details,gaps=gaps,client=client,currencies=sorted({mapping.get(r['company_code'],{}).get('currency','USD') for r in q['rows'] if r['included'] and r['company_code'] in wanted}))


def group_save(conn,p,now):
    client=p.get('client');configs(conn,client)
    parent=str(p.get('parent_code','')).strip()
    members=p.get('member_codes')
    if not parent or len(parent)>100 or not isinstance(members,list) or len(members)>200:
        raise ValueError('대표 법인 및 합산 대상 선택을 확인하세요.')
    codes={x['company_code'] for x in conn.execute('SELECT DISTINCT company_code FROM billing WHERE client=?',(client,))}
    if parent not in codes:raise ValueError('대표 법인이 해당 회사 Monthly에 등록되어 있지 않습니다.')
    if any(not isinstance(x,str) or x not in codes or x==parent for x in members) or len(set(members))!=len(members):
        raise ValueError('합산 대상 법인이 잘못됐습니다.')
    for code in members:
        other=conn.execute('SELECT parent_code FROM sales_combined_groups WHERE client=? AND member_code=?',(client,code)).fetchone()
        if other and other['parent_code']!=parent:raise ValueError(f'{code}: 다른 대표 법인에 이미 연결돼 있습니다.')
        if conn.execute('SELECT 1 FROM sales_combined_groups WHERE client=? AND parent_code=? LIMIT 1',(client,code)).fetchone():
            raise ValueError(f'{code}: 다른 그룹의 대표 법인을 합산 대상으로 지정할 수 없습니다.')
    if conn.execute('SELECT 1 FROM sales_combined_groups WHERE client=? AND member_code=?',(client,parent)).fetchone():
        raise ValueError('합산 대상 법인을 대표 법인으로 중복 지정할 수 없습니다.')
    conn.execute('DELETE FROM sales_combined_groups WHERE client=? AND parent_code=?',(client,parent))
    for code in members:
        conn.execute('INSERT INTO sales_combined_groups VALUES(?,?,?,?)',(client,parent,code,now))
    return configs(conn,client)
