"""Edit individual cells of a copied XLSX without rebuilding the workbook.

openpyxl rewrites the whole package on save and drops what it does not model
(shapes, external link details, pivots, ...).  Here the original package is
copied entry by entry and only the bytes of the cells that really change are
replaced, so every other part stays identical to the source file.
"""
import io, math, posixpath, re, zipfile
from bisect import bisect_left
from xml.etree import ElementTree
from xml.parsers import expat
from xml.sax.saxutils import escape

TAG=re.compile(rb'<(?:[^>"\']|"[^"]*"|\'[^\']*\')*>')
FORMULA_LINK=re.compile(r'\[\d+\]')

def _local(name):return name.rsplit('}',1)[-1].rsplit(':',1)[-1]

def split_ref(ref):
    m=re.fullmatch(r'\$?([A-Za-z]{1,3})\$?(\d+)',ref)
    if not m:raise ValueError('셀 주소를 해석할 수 없습니다: '+ref)
    col=0
    for ch in m[1].upper():col=col*26+ord(ch)-64
    return int(m[2]),col

def make_ref(row,col):
    out=''
    while col:col,n=divmod(col-1,26);out=chr(65+n)+out
    return out+str(row)

def _attr_pattern(name):return re.compile(rb'(\s)'+name.encode()+rb'\s*=\s*("[^"]*"|\'[^\']*\')')

def _drop_attr(tag,name):return _attr_pattern(name).sub(b'',tag,count=1)

def _set_attr(tag,name,value):
    new=name.encode()+b'="'+escape(str(value),{'"':'&quot;'}).encode('utf-8')+b'"'
    updated,n=_attr_pattern(name).subn(lambda m:m[1]+new,tag,count=1)
    if n:return updated
    end=len(tag)-(2 if tag.endswith(b'/>') else 1)
    return tag[:end].rstrip()+b' '+new+tag[end:]

def _open_tag(tag):return tag[:-2].rstrip()+b'>' if tag.endswith(b'/>') else tag

def _closed_tag(tag):return tag if tag.endswith(b'/>') else tag[:-1].rstrip()+b'/>'

def _prefix(tag):
    name=re.match(rb'<([^\s/>]+)',tag)[1]
    return name.rpartition(b':')[0]+b':' if b':' in name else b''

def _apply(data,edits):
    """edits: (start,end,replacement); insertions have start==end."""
    out=[];pos=0
    for start,end,new in sorted(edits,key=lambda x:(x[0],x[1])):
        if start<pos:raise ValueError('청구서 시트 편집 위치가 겹쳐 저장을 중단했습니다.')
        out+=(data[pos:start],new);pos=end
    out.append(data[pos:])
    return b''.join(out)

def _walk(data,start,end,text=None):
    """Report elements with exact byte offsets of the original file."""
    parser=expat.ParserCreate()
    stack=[]
    def on_start(name,attrs):
        at=parser.CurrentByteIndex;m=TAG.match(data,at)
        if not m:raise ValueError('원본 시트 XML 위치를 확인할 수 없습니다.')
        node={'name':_local(name),'attrs':attrs,'start':at,'tagend':m.end(),
              'empty':m[0].endswith(b'/>'),'depth':len(stack)}
        stack.append(node);start(node,stack)
    def on_end(name):
        node=stack.pop()
        if node['empty']:node['end']=node['inner']=node['tagend']
        else:
            node['inner']=parser.CurrentByteIndex
            node['end']=data.index(b'>',node['inner'])+1
        end(node,stack)
    parser.StartElementHandler=on_start;parser.EndElementHandler=on_end
    if text:parser.CharacterDataHandler=lambda value:text(value,stack)
    if data[:2] in (b'\xff\xfe',b'\xfe\xff'):raise ValueError('지원하지 않는 XML 인코딩입니다.')
    try:parser.Parse(data,True)
    except expat.ExpatError as exc:raise ValueError('원본 엑셀 내부 XML을 읽을 수 없습니다: '+str(exc)) from exc

def _value_xml(prefix,value):
    """(t attribute, inner xml) for a constant cell value."""
    p=prefix.decode()
    if isinstance(value,bool):return 'b',f'<{p}v>{int(value)}</{p}v>'.encode()
    if isinstance(value,(int,float)):
        if not math.isfinite(value):raise ValueError('저장할 숫자가 유효하지 않습니다.')
        return None,f'<{p}v>{value!r}</{p}v>'.encode()
    text=escape(str(value),{'\r':'&#13;'})
    return 'inlineStr',f'<{p}is><{p}t xml:space="preserve">{text}</{p}t></{p}is>'.encode('utf-8')

def _cell(prefix,ref,style,value,result=None):
    p=prefix.decode();attrs=' r="'+ref+'"'+('' if style is None else ' s="'+style+'"')
    if value is None:return f'<{p}c{attrs}/>'.encode()
    if isinstance(value,str) and value.startswith('='):
        # Callers prefix list data that begins with "=", so this is a formula.
        shown='' if result is None else f'<{p}v>{result!r}</{p}v>'
        return f'<{p}c{attrs}><{p}f>{escape(value[1:])}</{p}f>{shown}</{p}c>'.encode('utf-8')
    kind,inner=_value_xml(prefix,value)
    if kind:attrs+=' t="'+kind+'"'
    return f'<{p}c{attrs}>'.encode()+inner+f'</{p}c>'.encode()

def patch_sheet(data,changes,cache=None,formulas=None,filter_ref=None,unhide=False,style_row=None):
    """Return sheet XML with only the given cells changed.

    changes: {ref: constant or None}.  cache: known results of formula cells.
    formulas: {ref: formula text} used only when the master of a shared formula
    is overwritten.  Results of all other formulas are removed because they
    belong to the previous invoice; Excel recalculates them on opening.
    """
    changes={r:v for r,v in changes.items()};cache=dict(cache or {})
    rows=[];sheetdata=[];filters=[];dimension=[];pos={'row':0,'col':0}
    def start(node,stack):
        name=node['name'];parent=stack[-2]['name'] if len(stack)>1 else ''
        if name=='row' and parent=='sheetData':
            pos['row']=int(node['attrs'].get('r') or pos['row']+1);pos['col']=0
            node.update(row=pos['row'],cells=[]);rows.append(node)
        elif name=='c' and parent=='row':
            ref=node['attrs'].get('r')
            row,col=split_ref(ref) if ref else (pos['row'],pos['col']+1)
            pos['col']=col;node.update(ref=make_ref(row,col),col=col,f=None,v=None,text='');rows[-1]['cells'].append(node)
        elif parent=='c' and name in ('f','v'):stack[-2][name]=node
        elif name=='sheetData':sheetdata.append(node)
        elif name=='autoFilter' and node['depth']==1:filters.append(node)
        elif name=='dimension' and node['depth']==1:dimension.append(node)
    _walk(data,start,lambda node,stack:None)
    if len(sheetdata)!=1:raise ValueError('원본 시트 데이터를 찾을 수 없습니다.')
    sheetdata=sheetdata[0];edits=[];seen=set()
    prefix=_prefix(data[sheetdata['start']:sheetdata['tagend']])
    numbers=[r['row'] for r in rows]
    if any(a>=b for a,b in zip(numbers,numbers[1:])):raise ValueError('원본 시트의 행 순서가 올바르지 않습니다.')
    targets={}
    for ref in changes:
        row,col=split_ref(ref);targets.setdefault(row,{})[col]=ref
    styles={}
    if style_row:
        for r in rows:
            if r['row']==style_row:styles={c['col']:c['attrs'].get('s') for c in r['cells']}
    # Shared formulas whose master is about to disappear.
    lost=set()
    for r in rows:
        for c in r['cells']:
            f=c['f']
            if f is None or c['ref'] not in changes:continue
            kind=f['attrs'].get('t')
            if kind in ('array','dataTable') and ':' in f['attrs'].get('ref',''):
                raise ValueError(c['ref']+'에 여러 셀 배열 수식이 있어 값을 바꿀 수 없습니다.')
            if kind=='shared' and f['attrs'].get('ref'):lost.add(f['attrs'].get('si'))
    for r in rows:
        want=dict(targets.pop(r['row'],{}));inserts=[]
        for c in r['cells']:
            tag=data[c['start']:c['tagend']];ref=c['ref']
            if ref in changes:
                want.pop(c['col'],None)
                edits.append((c['start'],c['end'],_cell(prefix,ref,c['attrs'].get('s'),changes[ref],cache.get(ref))))
                if ref in cache and str(changes[ref]).startswith('='):seen.add(ref)
                continue
            f,v=c['f'],c['v']
            if f is None:continue
            if f['attrs'].get('t')=='shared' and f['attrs'].get('si') in lost:
                text=(formulas or {}).get(ref)
                if not isinstance(text,str) or not text.startswith('='):raise ValueError(ref+' 공유 수식을 보존할 수 없습니다.')
                p=prefix.decode()
                edits.append((f['start'],f['end'],f'<{p}f>{escape(text[1:])}</{p}f>'.encode('utf-8')))
            if ref in cache:
                value=cache[ref];seen.add(ref)
                if isinstance(value,bool) or not isinstance(value,(int,float)):raise ValueError(ref+' 계산 결과가 유효하지 않습니다.')
                new=_value_xml(prefix,value)[1]
            else:new=b''
            if v is not None:edits.append((v['start'],v['end'],new))
            elif new:edits.append((f['end'],f['end'],new))
            if 't' in c['attrs']:edits.append((c['start'],c['tagend'],_drop_attr(tag,'t')))
        tag=data[r['start']:r['tagend']];newtag=tag
        if want:newtag=_drop_attr(newtag,'spans')
        if unhide and r['row']>=2:newtag=_drop_attr(newtag,'hidden')
        cols=[c['col'] for c in r['cells']]
        for col in sorted(want):
            if changes[want[col]] is None:continue
            at=bisect_left(cols,col)
            inserts.append((r['cells'][at]['start'] if at<len(cols) else r['inner'],
                            _cell(prefix,want[col],styles.get(col),changes[want[col]])))
        if r['empty'] and inserts:
            edits.append((r['start'],r['end'],_open_tag(newtag)+b''.join(x for _,x in inserts)+b'</'+prefix+b'row>'))
        else:
            if newtag!=tag:edits.append((r['start'],r['tagend'],newtag))
            edits+=[(at,at,new) for at,new in inserts]
    missing=set(cache)-seen
    if missing:raise ValueError('계산 결과 저장 대상 수식을 찾지 못했습니다: '+', '.join(sorted(missing)))
    created=[]
    for row in sorted(targets):
        body=b''.join(_cell(prefix,ref,styles.get(col),changes[ref]) for col,ref in sorted(targets[row].items()) if changes[ref] is not None)
        if body:created.append((row,b'<'+prefix+f'row r="{row}">'.encode()+body+b'</'+prefix+b'row>'))
    if sheetdata['empty']:
        if created:edits.append((sheetdata['start'],sheetdata['end'],_open_tag(data[sheetdata['start']:sheetdata['tagend']])
                                 +b''.join(x for _,x in created)+b'</'+prefix+b'sheetData>'))
    else:
        for row,new in created:
            at=bisect_left(numbers,row);where=rows[at]['start'] if at<len(rows) else sheetdata['inner']
            edits.append((where,where,new))
    for node in filters:
        if filter_ref:
            edits.append((node['start'],node['end'],_closed_tag(_set_attr(data[node['start']:node['tagend']],'ref',filter_ref))))
    for node in dimension:
        points=[split_ref(x) for x in node['attrs'].get('ref','A1').split(':')]
        points+=[split_ref(r) for r,v in changes.items() if v is not None]
        low=make_ref(min(p[0] for p in points),min(p[1] for p in points))
        high=make_ref(max(p[0] for p in points),max(p[1] for p in points))
        edits.append((node['start'],node['tagend'],_set_attr(data[node['start']:node['tagend']],'ref',low if low==high else low+':'+high)))
    return _apply(data,edits)

def patch_table(data,ref):
    edits=[]
    def end(node,stack):
        if node['name']=='table' and node['depth']==0:
            if int(node['attrs'].get('totalsRowCount') or 0):raise ValueError('사용자 목록 표에 요약 행이 있어 범위를 바꿀 수 없습니다.')
            edits.append((node['start'],node['tagend'],_set_attr(data[node['start']:node['tagend']],'ref',ref)))
        elif node['name']=='autoFilter' and node['depth']==1:
            edits.append((node['start'],node['end'],_closed_tag(_set_attr(data[node['start']:node['tagend']],'ref',ref))))
        elif node['name']=='sortState' and node['depth']==1:edits.append((node['start'],node['end'],b''))
    _walk(data,lambda node,stack:None,end)
    return _apply(data,edits)

def patch_workbook(data,filter_sheet=None,filter_text=None):
    """Request a full recalculation and keep the hidden filter name in step."""
    nodes=[];edits=[]
    _walk(data,lambda node,stack:None,lambda node,stack:nodes.append(node))
    attrs=(('calcMode','auto'),('fullCalcOnLoad','1'),('forceFullCalc','1'))
    calc=[n for n in nodes if n['name']=='calcPr' and n['depth']==1]
    if calc:
        tag=data[calc[0]['start']:calc[0]['tagend']]
        for name,value in attrs:tag=_set_attr(tag,name,value)
        edits.append((calc[0]['start'],calc[0]['tagend'],tag))
    else:
        before=[n for n in nodes if n['depth']==1 and n['name'] in ('sheets','functionGroups','externalReferences','definedNames')]
        if not before:raise ValueError('원본 통합문서 구조를 확인할 수 없습니다.')
        last=max(before,key=lambda n:n['end']);p=_prefix(data[last['start']:last['tagend']]).decode()
        edits.append((last['end'],last['end'],(f'<{p}calcPr '+' '.join(f'{k}="{v}"' for k,v in attrs)+'/>').encode()))
    if filter_text:
        for n in nodes:
            if n['name']=='definedName' and n['attrs'].get('name')=='_xlnm._FilterDatabase' and n['attrs'].get('localSheetId')==str(filter_sheet) and not n['empty']:
                edits.append((n['tagend'],n['inner'],escape(filter_text).encode('utf-8')))
    return _apply(data,edits)

def _remove_nodes(data,match):
    edits=[]
    _walk(data,lambda node,stack:None,lambda node,stack:edits.append((node['start'],node['end'],b'')) if match(node) else None)
    return _apply(data,edits)

class Package:
    """Read-only view of the source file plus the parts to replace in the copy."""
    def __init__(self,raw):
        self.raw=raw;self.parts={}
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            self.names=z.namelist()
            if len(set(self.names))!=len(self.names):raise ValueError('원본 엑셀 내부에 중복 항목이 있습니다.')
            root=self._rels(z,'')
            self.workbook=next((r['target'] for r in root.values() if r['type']=='officeDocument'),'')
            if self.workbook not in self.names:raise ValueError('원본 통합문서 정보를 찾을 수 없습니다.')
            rels=self._rels(z,self.workbook);self.sheets=[];self.tables={};self.worksheets=[]
            for node in ElementTree.fromstring(z.read(self.workbook)).iter():
                if _local(node.tag)!='sheet':continue
                rel=rels.get(next((v for k,v in node.attrib.items() if _local(k)=='id'),''))
                self.sheets.append((node.get('name'),rel['target'] if rel else ''))
                if rel and rel['type']=='worksheet':
                    self.worksheets.append(rel['target'])
                    self.tables[rel['target']]=[r['target'] for r in self._rels(z,rel['target']).values() if r['type']=='table']
            self.calcchain=[r['target'] for r in rels.values() if r['type']=='calcChain']

    def _rels(self,z,part):
        folder,name=posixpath.split(part);path=posixpath.join(folder,'_rels',name+'.rels')
        if path not in self.names:return {}
        out={}
        for node in ElementTree.fromstring(z.read(path)):
            target=node.get('Target') or ''
            if node.get('TargetMode')!='External':
                target=target[1:] if target.startswith('/') else posixpath.normpath(posixpath.join(folder,target))
            out[node.get('Id')]={'type':(node.get('Type') or '').rsplit('/',1)[-1],'target':target}
        return out

    def read(self,name):
        if name in self.parts:return self.parts[name]
        with zipfile.ZipFile(io.BytesIO(self.raw)) as z:return z.read(name)

    def sheet_part(self,title):return next(p for n,p in self.sheets if n==title)

    def has(self,*prefixes):return any(n.startswith(prefixes) for n in self.names)

    def drawing_text(self):
        """Visible text of shapes; it is copied as-is and never updated."""
        out=[]
        for name in self.names:
            if re.fullmatch(r'xl/drawings/[^/]+\.xml',name):
                try:root=ElementTree.fromstring(self.read(name))
                except ElementTree.ParseError:continue
                out.append(''.join(n.text or '' for n in root.iter() if _local(n.tag)=='t'))
        return ' '.join(out)

    def reading_copy(self):
        """Copy used only to read cells: hides objects openpyxl cannot parse."""
        output=io.BytesIO()
        hide=re.compile(rb'(/relationships/)(drawing|vmlDrawing|comments|threadedComment|pivotTable|queryTable|slicer|image|chart|oleObject|control)(["\'])')
        with zipfile.ZipFile(io.BytesIO(self.raw)) as src,zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as dst:
            for info in src.infolist():
                data=src.read(info)
                if re.fullmatch(r'xl/worksheets/_rels/[^/]+\.rels',info.filename):data=hide.sub(rb'\1ignored-\2\3',data)
                elif info.filename==self.workbook:data=_remove_nodes(data,lambda n:n['name']=='pivotCaches')
                dst.writestr(info.filename,data)
        output.seek(0);return output

    def build(self):
        """Copy every entry; replaced parts only differ where they were edited."""
        output=io.BytesIO();skip=set(self.calcchain)
        folder,name=posixpath.split(self.workbook);rels=posixpath.join(folder,'_rels',name+'.rels')
        with zipfile.ZipFile(io.BytesIO(self.raw)) as src,zipfile.ZipFile(output,'w') as dst:
            for info in src.infolist():
                if info.filename in skip:continue
                data=self.parts.get(info.filename)
                if data is None:data=src.read(info)
                if skip and info.filename=='[Content_Types].xml':
                    data=_remove_nodes(data,lambda n:n['name']=='Override' and n['attrs'].get('PartName','').lstrip('/') in skip)
                elif skip and info.filename==rels:
                    data=_remove_nodes(data,lambda n:n['name']=='Relationship' and n['attrs'].get('Type','').endswith('/calcChain'))
                dst.writestr(info,data)
        return output.getvalue()

def sheet_titles(path):
    """Worksheet names in tab order without loading the workbook."""
    with zipfile.ZipFile(path) as z:
        rels=ElementTree.fromstring(z.read('_rels/.rels'))
        target=next(r.get('Target') for r in rels if (r.get('Type') or '').endswith('/officeDocument')).lstrip('/')
        return [n.get('name') for n in ElementTree.fromstring(z.read(target)).iter() if _local(n.tag)=='sheet']
