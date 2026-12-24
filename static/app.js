'use strict';
const $=s=>document.querySelector(s);
const $$=s=>Array.from(document.querySelectorAll(s));
const now=new Date();const state={tab:'overview',preview:null,calYear:now.getFullYear(),calMonth:now.getMonth()+1,notes:[]};
$('#today').textContent=new Intl.DateTimeFormat('ko-KR',{year:'numeric',month:'long',day:'numeric'}).format(now);
$('#note-day').value=localISO(now);
const prevMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1);
const defaultImportMonth = `${prevMonth.getFullYear()}-${String(prevMonth.getMonth() + 1).padStart(2, '0')}`;
$('#import-start').value = defaultImportMonth;
$('#import-end').value = defaultImportMonth;
for(let y=2024;y<=2032;y++){$('#annual-year').add(new Option(`${y}년`,String(y)))}
$('#annual-year').value=String(now.getFullYear());
function localISO(d){return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`}
const cash=x=>{const n=Number(x);return Number.isFinite(n)?new Intl.NumberFormat('ko-KR',{maximumFractionDigits:2}).format(n):String(x)};
function toast(message,error=false){const el=$('#toast');el.textContent=message;el.className='show'+(error?' error':'');clearTimeout(toast.timer);toast.timer=setTimeout(()=>el.className='',5000)}
// An open tab keeps the old screen after an update until it is reloaded.
const pageVersion=new URL(document.currentScript.src).searchParams.get('v');
function checkVersion(response){
 const server=response.headers.get('X-PMO-Version');if(!server||server===pageVersion||document.querySelector('.update-bar'))return;
 const bar=document.createElement('div'),button=document.createElement('button');bar.className='update-bar';bar.textContent=`프로그램이 ${server} 버전으로 바뀌었습니다. 화면을 새로고침해야 제대로 동작합니다.`;
 button.type='button';button.className='btn primary';button.textContent='새로고침';button.onclick=()=>location.reload();bar.append(button);document.body.prepend(bar);
}
async function api(url,opts={}){const r=await fetch(url,opts);checkVersion(r);let data;try{data=await r.json()}catch{throw Error('서버 응답을 확인할 수 없습니다.')}if(!r.ok)throw Error(data.error||'요청 실패');return data}
const post=(url,data)=>api(url,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)});
function el(tag,cls,text){const node=document.createElement(tag);if(cls)node.className=cls;if(text!==undefined)node.textContent=typeof text==='string'?text.replaceAll('엔솔','에너지솔루션'):text;return node}
function empty(parent,msg){parent.replaceChildren(el('div','empty-state',msg))}
const pages={overview:['업무 대시보드','청구 일정과 Monthly 현황을 한곳에서 관리합니다.'],monthly:['Monthly 데이터 등록','회사 및 기간을 선택해 엑셀 시트를 일괄 비교합니다.'],'billing-tracker':['청구 진행현황','법인별 청구 대상과 진행 상태·특이사항을 관리합니다.'],statement:['청구서 생성','월별 데이터와 환율을 반영해 법인별 청구서를 만듭니다.'],quarterly:['해외 예상 청구액','분기·반기·연간 월별 소급과 환율을 반영해 예상 USD를 계산합니다.'],'entity-settings':['법인 설정','회사별 프로젝트코드·법인별 청구 정보·합산 그룹을 관리합니다.'],'app-settings':['화면 설정','다크·라이트 모드를 변경합니다.'],'sales-export':['매출일괄 업로드','해외 Sales 매출일괄 업로드 Excel 파일을 생성합니다.'],annual:['연간 청구현황','선택한 회사의 월별 청구금액을 확인합니다.'],calendar:['업무 캘린더','반복 청구 업무와 완료 상태를 관리합니다.'],notes:['업무 메모','업무 처리 내용과 다음 달 확인사항을 남깁니다.'],history:['변경 이력','데이터 가져오기 및 변경 내역을 확인합니다.']};
function goto(tab){if(!Object.prototype.hasOwnProperty.call(pages,tab))tab='overview';if(state.tab==='billing-tracker'&&tab!=='billing-tracker'&&trackerDirty.size){toast('청구 진행현황에 저장하지 않은 변경사항이 있습니다.',true);return}try{sessionStorage.setItem('pmo.currentMenu',tab)}catch(_){}state.tab=tab;$$('.nav[data-tab]').forEach(n=>n.classList.toggle('active',n.dataset.tab===tab));$$('.tab').forEach(n=>n.classList.toggle('active',n.id===`tab-${tab}`));$('#page-title').textContent=pages[tab][0];$('#page-subtitle').textContent=pages[tab][1];if(tab==='billing-tracker')loadTracker();if(tab==='statement'){loadStatementEntities();loadStatementStatus()}if(tab==='quarterly')loadQuarterly();if(tab==='sales-export'||tab==='entity-settings')loadSales();if(tab==='sales-export')loadSalesStatements();if(tab==='annual')loadAnnual();if(tab==='calendar')loadCalendar();if(tab==='notes')loadNotes();if(tab==='history')loadHistory();if(tab==='overview')loadOverview()}
$$('.nav[data-tab]').forEach(n=>n.addEventListener('click',()=>goto(n.dataset.tab)));$$('[data-go]').forEach(n=>n.addEventListener('click',()=>goto(n.dataset.go)));

// One company selection shared by all billing pages. No server/DB change.
const companySelectIds=['import-client','q-client','tracker-client','sales-client','annual-client','entity-client','stmt-client'];
const companies=['화학','엔솔','이노텍','전자','마그나','LX판토스','LX세미콘','LX인터내셔널','MMA'];
const entityClient=$('#entity-client');for(const option of $('#sales-client').options)entityClient.add(new Option(option.text,option.value));
const stmtClient=$('#stmt-client');for(const option of $('#sales-client').options)stmtClient.add(new Option(option.text,option.value));
let selectedCompany='화학';
try{const saved=localStorage.getItem('pmo.selectedCompany');if(companies.includes(saved))selectedCompany=saved}catch(_){}
function syncCompany(client){
 if(!companies.includes(client))return;
 const changed=selectedCompany!==client;
 selectedCompany=client;
 try{localStorage.setItem('pmo.selectedCompany',client)}catch(_){}
 companySelectIds.forEach(id=>{const node=$('#'+id);if(node && node.value!==client)node.value=client});
 if(changed && state.preview)resetPreview();
 updateElectronRowField();
}
syncCompany(selectedCompany);
// Run after each page's own change handler, so rejected tracker changes do not propagate.
document.addEventListener('change',event=>{
 const id=event.target?.id;
 if(!companySelectIds.includes(id))return;
 const client=event.target.value;
 if(companies.includes(client) && client!==selectedCompany){syncCompany(client);if(id==='entity-client')loadSales();}
});

function resetPreview(){state.preview=null;$('#preview-area').classList.add('hidden')}
function updateElectronRowField(){
 const visible=$('#import-client').value==='전자';
 $('#electron-row-field').classList.toggle('hidden',!visible);
 $('#import-electron-last-row').disabled=!visible;
}
$('#import-client').addEventListener('change',updateElectronRowField);
updateElectronRowField();
['excel-file','import-start','import-end','import-client','import-electron-last-row'].forEach(id=>$('#'+id).addEventListener('change',resetPreview));
$('#excel-file').onchange=()=>{$('#filename').textContent=$('#excel-file').files[0]?.name||'파일을 선택해 주세요';resetPreview()};
$('#preview-btn').onclick=async()=>{
 const file=$('#excel-file').files[0];if(!file)return toast('Monthly 엑셀 파일을 선택해 주세요.',true);
 const start=$('#import-start').value.replace('-','.');const end=$('#import-end').value.replace('-','.');
 if(!/^20\d{2}\.(0[1-9]|1[0-2])$/.test(start)||!/^20\d{2}\.(0[1-9]|1[0-2])$/.test(end)||start>end)return toast('시작월과 종료월을 확인해 주세요.',true);
 const isElectron=$('#import-client').value==='전자';
 const lastRow=$('#import-electron-last-row').value.trim();
 if(isElectron&&(!/^\d+$/.test(lastRow)||Number(lastRow)<3||Number(lastRow)>10000))return toast('전자 마지막 행은 3~10000 사이의 정수를 입력해 주세요.',true);
 const btn=$('#preview-btn');btn.disabled=true;btn.textContent='기간별 시트 확인 중...';resetPreview();
 try{const blob=await file.arrayBuffer();const p=await api('/api/preview',{method:'POST',headers:{'Content-Type':'application/octet-stream','X-PMO-Start':start,'X-PMO-End':end,'X-PMO-Client':encodeURIComponent($('#import-client').value),'X-PMO-Filename':encodeURIComponent(file.name),...(isElectron?{'X-PMO-Last-Row':lastRow}:{})},body:blob});p.filename=file.name;state.preview=p;renderPreview(p);toast(`${p.client}: ${p.periods.length}개 시트 비교 완료 (신규 ${p.counts.new}, 수정 ${p.counts.changed}, 삭제 ${p.counts.deleted})`)}catch(e){toast(e.message,true)}finally{btn.disabled=false;btn.textContent='기간 전체 읽고 비교'}
};
function renderPreview(p){
 $('#preview-area').classList.remove('hidden');$('#preview-description').textContent=`${p.client} · ${p.start} ~ ${p.end} · ${p.periods.length}개 시트 · ${p.filename}`;
 const badges=$('#preview-badges');badges.replaceChildren();[['same','동일'],['changed','변경'],['new','신규'],['deleted','삭제']].forEach(([k,v])=>badges.append(el('span',`chip ${k}`,`${v} ${p.counts[k]}건`)));
 const warnings=$('#import-warnings');warnings.replaceChildren();p.warnings.forEach(w=>warnings.append(el('div','warning','⚠ '+w)));
 const months=$('#preview-months');months.replaceChildren();
 for(const m of p.periods){const box=el('div','month-item');box.append(el('strong','',m.period),el('span','',`신규 ${m.counts.new} · 수정 ${m.counts.changed} · 동일 ${m.counts.same} · 삭제 ${m.deleted.length}`));if(m.hq_source!==null)box.append(el('small','',`T4 ${cash(m.hq_source)} / S4:S9 ${cash(m.hq_source_rows)}`));m.warnings.forEach(w=>box.append(el('small','warning-text',w)));months.append(box)}
 const body=$('#preview-body');body.replaceChildren();
 for(const m of p.periods){
  for(const r of m.rows){const tr=el('tr');const first=el('td');first.append(el('strong','',`${m.period} · ${r.client} · ${r.company_name||'-'}`),el('span','subtext',`${r.company_code} · ${r.region||'지역 미지정'} · ${r.source_row}행`));tr.append(first);
   for(const fld of ['subscription','addon','discount','special_sm','total']){const cell=el('td','',cash(r[fld]));if(r.prior&&r.prior[fld]!==r[fld])cell.append(el('span','subtext',`기존 ${cash(r.prior[fld])}`));tr.append(cell)}
   const hq=el('td');const check=el('input');check.type='checkbox';check.checked=Boolean(r.headquarters);check.setAttribute('aria-label',`${m.period} ${r.company_name} 본사청구`);check.onchange=()=>{r.headquarters=check.checked};hq.append(check);tr.append(hq);
   const status=el('td');status.append(el('span',`chip ${r.status}`,{new:'신규',changed:'변경',same:'동일'}[r.status]));if(r.changes.length)status.append(el('span','subtext',`변경: ${r.changes.join(', ')}`));tr.append(status);body.append(tr)
  }
  for(const r of m.deleted){const tr=el('tr','deleted-row');const first=el('td');first.append(el('strong','',`${m.period} · ${r.client} · ${r.company_name||'-'}`),el('span','subtext',r.company_code));tr.append(first,el('td','','—'),el('td','','—'),el('td','','—'),el('td','','—'),el('td','',cash(r.total)),el('td','','—'));const status=el('td');status.append(el('span','chip deleted','삭제 예정'));tr.append(status);body.append(tr)}
 }
}
$('#import-btn').onclick=async()=>{const p=state.preview;if(!p)return;
 const n=p.counts;const message=`${p.client} / ${p.start} ~ ${p.end}\n신규 ${n.new}건 · 수정 ${n.changed}건 · 삭제 ${n.deleted}건\n\n삭제 대상은 DB에서 제거하고 변경 이력에 기록합니다. 적용할까요?`;
 if(!confirm(message))return;
 const btn=$('#import-btn');btn.disabled=true;
 try{const result=await post('/api/import',{...p,confirm_update:true});const v=result.result;toast(`등록 완료: 신규 ${v.new} / 수정 ${v.changed} / 삭제 ${v.deleted} / 동일 ${v.same}`);resetPreview()}catch(e){toast(e.message,true)}finally{btn.disabled=false}
};
async function loadAnnual(){try{
 const q=new URLSearchParams({client:$('#annual-client').value,year:$('#annual-year').value,metric:$('#annual-metric').value,basis:$('#annual-basis').value});
 const data=await api('/api/annual?'+q);$('#annual-total').textContent=cash(data.annual_total);
 const table=$('#annual-table'),head=el('tr');['회사코드 / 법인','지역',...Array.from({length:12},(_,i)=>`${i+1}월`),'연간 합계'].forEach(x=>head.append(el('th','',x)));table.querySelector('thead').replaceChildren(head);
 const body=table.querySelector('tbody');body.replaceChildren();
 if(!data.rows.length){const tr=el('tr');const td=el('td','empty-state','등록된 Monthly 데이터가 없습니다.');td.colSpan=15;tr.append(td);body.append(tr)}
 function makeRow(r,child=false,parent=''){
  const tr=el('tr',child?'annual-child-row':'annual-parent-row');if(child)tr.dataset.parent=parent;
  const name=el('td');if(child)name.append(el('span','annual-indent','↳ '));
  if(r.grouped){const toggle=el('button','annual-toggle','▸');toggle.type='button';toggle.title='합산 대상 펼치기';toggle.onclick=e=>{e.stopPropagation();const opened=toggle.textContent==='▾';toggle.textContent=opened?'▸':'▾';$$('#annual-table .annual-child-row').filter(x=>x.dataset.parent===r.company_code).forEach(x=>x.classList.toggle('hidden',opened))};name.append(toggle)}
  name.append(el('strong','',r.company_name||r.company_code),el('span','subtext',`${r.company_code}${r.grouped?' · 합산 '+r.children.length+'개 법인':''}`));tr.append(name,el('td','',r.region||''));
  for(let i=1;i<=12;i++){const m=String(i).padStart(2,'0'),cell=el('td','',cash(r.months[m]));if(!r.grouped){cell.classList.add('annual-detail-cell');cell.title='월별 상세 내역';cell.onclick=()=>openAnnualDetail(data.client,Number(data.year),r.company_code,`${data.year}.${m}`)}tr.append(cell)}
  const sum=el('td','',cash(r.annual));if(!r.grouped){sum.classList.add('annual-detail-cell');sum.onclick=()=>openAnnualDetail(data.client,Number(data.year),r.company_code)}tr.append(sum);body.append(tr)
 }
 for(const r of data.rows){makeRow(r);for(const child of (r.children||[])){makeRow(child,true,r.company_code);body.lastChild.classList.add('hidden')}}
 const foot=el('tr'),cell=el('td','','전체 합계');cell.colSpan=2;foot.append(cell);for(let i=1;i<=12;i++)foot.append(el('td','',cash(data.totals[String(i).padStart(2,'0')])));foot.append(el('td','',cash(data.annual_total)));table.querySelector('tfoot').replaceChildren(foot)
 }catch(e){toast(e.message,true)}}
['annual-client','annual-year','annual-metric','annual-basis'].forEach(x=>$('#'+x).onchange=loadAnnual);
$('#export-btn').onclick=()=>{const q=new URLSearchParams({client:$('#annual-client').value,year:$('#annual-year').value,metric:$('#annual-metric').value,basis:$('#annual-basis').value});location.href='/api/export?'+q};
async function loadCalendar(){try{const y=state.calYear,m=state.calMonth;$('#calendar-month').textContent=`${y}년 ${m}월`;const tasks=await api(`/api/schedule?year=${y}&month=${m}`);const grid=$('#calendar-grid');grid.replaceChildren();['월','화','수','목','금','토','일'].forEach(d=>grid.append(el('div','cal-head',d)));const weekday=(new Date(y,m-1,1).getDay()+6)%7;for(let i=0;i<weekday;i++)grid.append(el('div','cal-day empty'));const last=new Date(y,m,0).getDate();for(let d=1;d<=last;d++){const day=el('div','cal-day'+(localISO(new Date(y,m-1,d))===localISO(now)?' today':''));day.append(el('strong','',d));tasks.filter(t=>Number(t.day.slice(-2))===d).forEach(t=>day.append(el('div','cal-dot',t.title)));grid.append(day)}const list=$('#calendar-tasks');list.replaceChildren();for(const t of tasks){const row=el('label','task-item'+(t.completed?' done':''));const check=el('input');check.type='checkbox';check.checked=t.completed;check.onchange=async()=>{try{await post('/api/task',{key:t.key,completed:check.checked,notes:t.notes});loadCalendar()}catch(e){toast(e.message,true)}};const text=el('div');text.append(el('strong','',t.title),el('small','',`${t.client} · ${t.description} · 예상 일정`));row.append(check,el('span','date-chip',t.day.slice(5)),text);list.append(row)}}catch(e){toast(e.message,true)}}
$('#prev-month').onclick=()=>{const d=new Date(state.calYear,state.calMonth-2,1);state.calYear=d.getFullYear();state.calMonth=d.getMonth()+1;loadCalendar()};$('#next-month').onclick=()=>{const d=new Date(state.calYear,state.calMonth,1);state.calYear=d.getFullYear();state.calMonth=d.getMonth()+1;loadCalendar()};
async function loadNotes(){try{state.notes=(await api('/api/notes')).notes;const list=$('#note-list');list.replaceChildren();if(!state.notes.length)return empty(list,'아직 작성한 메모가 없습니다.');for(const note of state.notes){const block=el('div','note');const header=el('header');header.append(el('strong','',note.title),el('small','',`${note.day} · ${note.client||'공통'} · ${note.status==='done'?'완료':'진행/대기'}`));block.append(header,el('p','',note.body));const acts=el('div','actions');const edit=el('button','text-button','수정');edit.onclick=()=>{$('#note-id').value=note.id;$('#note-day').value=note.day;$('#note-title').value=note.title;$('#note-body').value=note.body;$('#note-client').value=note.client||'';$('#note-status').value=note.status;window.scrollTo({top:0,behavior:'smooth'})};const del=el('button','text-button danger','삭제');del.onclick=async()=>{if(!confirm('이 메모를 삭제할까요?'))return;try{await post('/api/notes/delete',{id:note.id});loadNotes()}catch(e){toast(e.message,true)}};acts.append(edit,del);block.append(acts);list.append(block)}}catch(e){toast(e.message,true)}}
function resetNote(){$('#note-id').value='';$('#note-day').value=localISO(now);$('#note-client').value='';$('#note-title').value='';$('#note-body').value='';$('#note-status').value='todo'}
$('#note-reset').onclick=resetNote;
$('#note-form').onsubmit=async e=>{e.preventDefault();const payload={day:$('#note-day').value,client:$('#note-client').value,title:$('#note-title').value,body:$('#note-body').value,status:$('#note-status').value};if($('#note-id').value)payload.id=Number($('#note-id').value);try{await post('/api/notes',payload);toast('메모가 저장되었습니다.');resetNote();loadNotes()}catch(err){toast(err.message,true)}};
async function loadHistory(){try{const h=await api('/api/history');const imp=$('#import-history');imp.replaceChildren();if(!h.imports.length)empty(imp,'등록 기록이 없습니다.');h.imports.forEach(x=>{const block=el('div','history-row');block.append(el('strong','',`${x.client} · ${x.period} · ${x.rows_imported}개 법인`),el('small','',`${x.filename} · ${x.imported_at} · 변경 ${x.changed_rows}건`));imp.append(block)});const change=$('#change-history');change.replaceChildren();if(!h.changes.length)empty(change,'수정 이력이 없습니다.');h.changes.forEach(x=>{const block=el('div','history-row');let old,next;try{old=JSON.parse(x.old_json);next=JSON.parse(x.new_json)}catch{}block.append(el('strong','',`${x.client} · ${x.period} · ${x.company_code}`),el('small','',`${x.changed_at} · 기존 ${cash(old?.total||0)} → 변경 ${cash(next?.total||0)}`));change.append(block)})}catch(e){toast(e.message,true)}}
// Dashboard: live tasks and unpaid legal entities, based on existing local data.
let overviewRequest=0;
function dashboardTaskRow(t){
 const row=el('div','task-item');const chip=el('span','date-chip',t.day.slice(5));const text=el('div');
 text.append(el('strong','',t.title),el('small','',`${t.client||'공통'} · ${t.kind==='memo'?'업무 메모':t.description||'반복 예정 업무'}`));
 row.append(chip,text);return row;
}
function gotoTracker(client){syncCompany(client||selectedCompany);$('#tracker-month').value=localISO(now).slice(0,7);$('#tracker-filter').value='open';goto('billing-tracker')}
async function loadOverview(){
 const request=++overviewRequest;
 const nowDay=localISO(new Date()), curMonth=nowDay.slice(0,7), today=new Date();
 const weekday=(today.getDay()+6)%7;
 const monday=new Date(today.getFullYear(),today.getMonth(),today.getDate()-weekday);
 const sunday=new Date(monday.getFullYear(),monday.getMonth(),monday.getDate()+6);
 const startDay=localISO(monday), endDay=localISO(sunday);
 const monthKeys=[...new Set([localISO(monday).slice(0,7),curMonth,localISO(sunday).slice(0,7)])];
 $('#dash-today-date').textContent=nowDay+' · 오늘 예정된 일정 및 미완료 메모';
 $('#dash-week-range').textContent=`${startDay.slice(5)} ~ ${endDay.slice(5)} (월~일)`;
 const clients=['화학','엔솔','이노텍','전자','마그나','LX판토스','LX세미콘','LX인터내셔널','MMA'];
 try{
  const results=await Promise.allSettled([
   ...monthKeys.map(month=>api(`/api/schedule?year=${month.slice(0,4)}&month=${Number(month.slice(5))}`)),
   api('/api/notes'),
   ...clients.map(client=>api('/api/billing-tracker?'+new URLSearchParams({client,month:curMonth,filter:'due'})))
  ]);
  if(request!==overviewRequest || state.tab!=='overview')return;
  const schedule=results.slice(0,monthKeys.length).filter(x=>x.status==='fulfilled').flatMap(x=>x.value||[]);
  const notesResult=results[monthKeys.length];const notes=notesResult.status==='fulfilled'?(notesResult.value.notes||[]):[];
  const tasks=[...new Map(schedule.filter(x=>!x.completed).map(x=>[x.key,x])).values()].map(x=>({...x,kind:'schedule'}));
  notes.filter(x=>x.status!=='done'&&x.day).forEach(n=>tasks.push({day:n.day,title:n.title,client:n.client,kind:'memo'}));
  const daily=tasks.filter(x=>x.day===nowDay).sort((a,b)=>a.title.localeCompare(b.title,'ko'));
  const weekly=tasks.filter(x=>x.day>=startDay&&x.day<=endDay).sort((a,b)=>a.day.localeCompare(b.day)||a.title.localeCompare(b.title,'ko'));
  $('#dash-today-count').textContent=daily.length+'건';$('#dash-week-count').textContent=weekly.length+'건';
  for(const [selector,items,placeholder,limit] of [['#dash-today-list',daily,'오늘 예정된 미완료 업무가 없습니다.',12],['#dash-week-list',weekly,'이번 주 예정된 미완료 업무가 없습니다.',16]]){
   const list=$(selector);list.replaceChildren();items.slice(0,limit).forEach(t=>list.append(dashboardTaskRow(t)));
   if(!items.length)empty(list,placeholder);
   if(items.length>limit)list.append(el('div','dashboard-muted',`외 ${items.length-limit}건 · 캘린더/메모에서 확인`));
  }
  const issues=[];
  if(results.slice(0,monthKeys.length).some(x=>x.status==='rejected'))issues.push('일부 일정 불러오기 실패');
  if(notesResult.status==='rejected')issues.push('업무 메모 불러오기 실패');
  const companies=[];let completed=0;
  clients.forEach((client,i)=>{
   const r=results[monthKeys.length+1+i];
   if(r.status==='rejected'){issues.push(`${client} 청구현황 불러오기 실패`);return}
   for(const x of r.value.rows||[]){
    if(x.status==='completed'||x.status==='skip') {if(x.status==='completed')completed++;continue}
    companies.push({...x,client});
   }
   // Count only completed scheduled companies from returned due records.
   completed+=0;
  });
  $('#dash-open-count').textContent=issues.some(x=>x.includes('청구현황 불러오기 실패'))?'확인 필요':companies.length+'개';
  $('#dash-done-count').textContent=completed+'개';
  const body=$('#dash-open-table');body.replaceChildren();
  const statusLabels={pending:'미진행',preparing:'청구 준비',review:'금액 검토',issued:'인보이스 발행',sent:'메일 발송',hold:'보류'};
  companies.sort((a,b)=>a.client.localeCompare(b.client,'ko')||a.company_code.localeCompare(b.company_code));
  companies.slice(0,50).forEach(r=>{
   const tr=el('tr','dashboard-open-row');tr.tabIndex=0;tr.title='클릭하면 해당 회사의 청구 진행현황으로 이동';
   const first=el('td');first.append(el('strong','',`${r.client} · ${r.company_name||r.company_code}`),el('small','',r.company_code));
   tr.append(first,el('td','',r.market==='domestic'?'국내':'해외'),el('td','',r.period_hint||curMonth),el('td','',statusLabels[r.status]||r.status||'미진행'),el('td','dashboard-note',r.note||r.profile_note||'—'));
   tr.addEventListener('click',()=>gotoTracker(r.client));tr.addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();gotoTracker(r.client)}});body.append(tr);
  });
  if(!companies.length){const tr=el('tr'),td=el('td','empty-state',issues.length?'청구현황 일부를 불러오지 못했습니다.':'이번 달 미완료 청구 대상이 없습니다.');td.colSpan=5;tr.append(td);body.append(tr)}
  $('#dash-open-footer').textContent=companies.length>50?`총 ${companies.length}개 중 50개 표시 · 청구 진행현황에서 전체 확인`:`이번 달 청구 대상 중 미완료 ${companies.length}개 · 이번 달 제외 상태는 집계에서 제외`;
  const warning=$('#dash-open-warning');warning.textContent=issues.join(' · ');warning.classList.toggle('hidden',!issues.length);
  $('#dash-refresh-time').textContent=`기준일 ${nowDay} · 마지막 조회 ${new Date().toLocaleTimeString('ko-KR')}`;
 }catch(e){toast('대시보드 조회 실패: '+e.message,true)}
}
$('#dash-refresh').addEventListener('click',loadOverview);
$('#dash-today-link').addEventListener('click',()=>goto('calendar'));
$('#dash-week-link').addEventListener('click',()=>goto('calendar'));
$('#dash-open-link').addEventListener('click',()=>gotoTracker(selectedCompany));
$('#dash-open-all').addEventListener('click',()=>gotoTracker(selectedCompany));
// Persist sidebar state across refresh, with independent navigation scroll.
const sidebar=$('#app-sidebar');
function setSidebarCollapsed(collapsed){
 document.body.classList.toggle('sidebar-collapsed',collapsed);
 const button=$('#sidebar-toggle');button.textContent=collapsed?'❯':'❮';button.title=collapsed?'사이드바 펼치기':'사이드바 접기';button.setAttribute('aria-label',button.title);button.setAttribute('aria-expanded',String(!collapsed));
 try{localStorage.setItem('pmo.sidebarCollapsed',collapsed?'1':'0')}catch(_){}
}
let initialCollapsed=false;try{initialCollapsed=localStorage.getItem('pmo.sidebarCollapsed')==='1'}catch(_){}
setSidebarCollapsed(initialCollapsed);
$('#sidebar-toggle').addEventListener('click',()=>setSidebarCollapsed(!document.body.classList.contains('sidebar-collapsed')));

// Overseas reconciliation: per 3-month slot FX rates for quarterly/half/annual billing.
$('#q-year').value=String(now.getFullYear());
$('#q-cycle').value='quarter';
function syncTerms(){
 const cycle=$('#q-cycle').value, term=$('#q-term');
 const n=cycle==='quarter'?4:cycle==='half'?2:1;
 const options=Array.from({length:n},(_,i)=>({value:String(i+1), label:cycle==='quarter'?`${i+1}분기`:cycle==='half'?(i===0?'상반기':'하반기'):'연간 전체'}));
 term.replaceChildren(...options.map(x=>{const o=el('option','',x.label);o.value=x.value;return o}));
 if(cycle==='quarter')term.value=String(Math.floor(now.getMonth()/3)+1);
 else if(cycle==='half')term.value=String(Math.floor(now.getMonth()/6)+1);
}
syncTerms();
function qArgs(){return {client:$('#q-client').value,year:Number($('#q-year').value),cycle:$('#q-cycle').value,term:Number($('#q-term').value)}}
const qMoney=x=>x===null||x===undefined?'—':cash(x);
function qCell(text,cls=''){return el('td',cls,text)}
function showRates(data){
 const container=$('#q-rates');container.replaceChildren();
 for(const r of data.rates){
  const card=el('div','q-rate-card');
  const heading=el('strong','',`${r.slot}분기 · ${r.is_billing_slot?'실제 청구일':'분기 말일'} 기준`);
  const row=el('div','q-rate-fields');
  const currencyLabel=el('label','','통화');const currency=el('select');
  ['USD','CNY','JPY','EUR','AUD','KRW'].forEach(c=>currency.add(new Option(c,c)));
  currency.value='USD';currencyLabel.append(currency);
  const dateLabel=el('label','','환율 기준일');const dateInput=el('input');dateInput.type='date';dateLabel.append(dateInput);
  const rateLabel=el('label','','최초고시 매매기준율');const rateInput=el('input');rateInput.type='number';rateInput.min='0.000001';rateInput.step='any';rateInput.placeholder='원화 기준';rateLabel.append(rateInput);
  const sourceLabel=el('label','','환율 출처');const source=el('select');
  [['auto','자동 (하나은행)'],['manual','수동 입력']].forEach(([v,t])=>source.add(new Option(t,v)));
  source.value='auto';sourceLabel.append(source);
  const button=el('button','btn primary','환율 자동조회 · 저장');
  const saved=r.currency_rates||{};
  const update=()=>{
   const cur=currency.value,detail=cur==='KRW'?{rate:'1',rate_date:'',rate_source:'원화 (환산 없음)'}:(saved[cur]||(cur==='USD'?r:{}));
   dateInput.value=detail.rate_date||r.rate_date||'';
   rateInput.value=detail.rate||'';
   rateLabel.firstChild.textContent=cur==='KRW'?'원화 환산율 (1:1)':`최초고시 KRW / ${cur==='JPY'?'100JPY':cur}`;
   source.value='auto';
   rateInput.readOnly=source.value==='auto';
   rateInput.placeholder=source.value==='auto'?'자동 조회 결과':'환율 직접 입력';
   button.textContent=cur==='KRW'?'환율 불필요':source.value==='auto'?'환율 자동조회 · 저장':'수동 환율 저장';
   button.disabled=cur==='KRW';
  };
  currency.onchange=update;
  source.onchange=()=>{
   rateInput.readOnly=source.value==='auto';
   button.textContent=source.value==='auto'?'환율 자동조회 · 저장':'수동 환율 저장';
  };
  button.onclick=async()=>{
   const cur=currency.value;
   if(cur==='KRW')return toast('KRW는 환율 없이 원화 금액을 그대로 사용합니다.');
   if(!dateInput.value)return toast('환율 기준일을 선택하세요.',true);
   if(source.value==='auto'){
    if(!confirm(`${dateInput.value} 하나은행 최초고시 USD/JPY/CNY/EUR/AUD 5개 환율을 조회·저장할까요?`))return;
    button.disabled=true;
    try{const result=await post('/api/hana-fx-apply',{...qArgs(),slot:r.slot,rate_date:dateInput.value});
     toast(`하나은행 최초고시 환율 저장 완료 (${result.saved.rate_date})`);await loadQuarterly();
    }catch(e){toast(e.message,true)}finally{button.disabled=false}
   }else{
    if(!rateInput.value||Number(rateInput.value)<=0)return toast('수동 환율을 입력하세요.',true);
    if(!confirm(`${r.slot}분기 ${cur} 환율 ${rateInput.value}을 저장할까요?`))return;
    button.disabled=true;
    try{await post('/api/quarterly',{...qArgs(),action:'rate',slot:r.slot,currency:cur,rate_date:dateInput.value,rate:rateInput.value,rate_source:'하나은행 최초고시 매매기준율(수동확인)'});
     toast(`${cur} 환율 저장`);await loadQuarterly();
    }catch(e){toast(e.message,true)}finally{button.disabled=false}
   }
  };
  row.append(currencyLabel,dateLabel,rateLabel,sourceLabel,button);
  card.append(heading,row);container.append(card);update();
 }
}

async function loadQuarterly(){
 try{
  const data=await api('/api/quarterly?'+new URLSearchParams(qArgs()));
  state.quarterly=data;showRates(data);
  const summary=data.summary;
  $('#q-summary').replaceChildren(el('div','',`청구 대상 ${summary.included}개 법인 · 금액 계산 ${summary.ready}개 · 부분 계산/누락 ${summary.incomplete}개`),el('div','',`통화별 예상 합계 ${Object.entries(summary.expected_by_currency||{}).map(([c,v])=>`${c} ${qMoney(v)}`).join(' / ')||'—'}`));
  const warning=$('#q-warning');warning.classList.toggle('hidden',!data.orphan_codes.length);
  warning.textContent=data.orphan_codes.length?`Monthly에서 사라진 청구 대상 코드: ${data.orphan_codes.join(', ')}. 원본 데이터를 확인하세요.`:'';
  const head=el('tr');['해외청구 / 법인',...data.months.map(m=>m.slice(2)+' 청구산정'),'산정 KRW 합계',...data.rates.map(r=>`Q${r.slot} 외화 예상`),'예상 외화 합계','상태','저장'].forEach(t=>head.append(el('th','',t)));
  $('#q-table thead').replaceChildren(head);
  const body=$('#q-table tbody');body.replaceChildren();
  if(!data.rows.length){const tr=el('tr');const td=qCell('선택 기간의 Monthly 등록 데이터가 없습니다. Monthly를 먼저 등록해 주세요.','empty-state');td.colSpan=head.childElementCount;tr.append(td);body.append(tr);return;}
  for(const r of data.rows){
   const tr=el('tr');
   const name=qCell('');const label=el('label','q-client-label');const checked=el('input');checked.type='checkbox';checked.checked=r.included;
   label.append(checked,el('strong','',r.company_name||r.company_code));name.append(label,el('span','subtext',`${r.company_code} · ${r.currency} · ${r.region||'지역 미지정'}`));tr.append(name);
   for(const month of data.months){
    const calc=r.billing_months?.[month];
    const cell=qCell(calc?.amount===null||calc?.amount===undefined?'—':qMoney(calc.amount)+(calc.partial?' *':''));
    if(calc?.partial){cell.title=`일부 항목 미등록: ${calc.missing.join(', ')} · 있는 금액만 합산`;}
    tr.append(cell);
   }
   tr.append(qCell(qMoney(r.krw_total)));
   for(const block of r.blocks)tr.append(qCell(block.expected===null?'—':`${qMoney(block.expected)} ${r.currency}`));
   tr.append(qCell(r.expected===null?'—':`${qMoney(r.expected)} ${r.currency}`));
   const statusCell=qCell(r.status);
   const detail=document.createElement('details');
   const summary=document.createElement('summary');summary.textContent='산정식 보기';detail.append(summary);
   for(const block of r.blocks){
    const section=el('div','',`Q${block.slot}: ${qMoney(block.krw_total)} KRW / ${qMoney(block.expected)} ${r.currency}`);
    detail.append(section);
    for(const c of block.components){
     const sign=c.sign===-1?'−':'+';
     detail.append(el('div','',`${sign} ${c.label} [${c.month}]: ${c.amount===null?'미등록':qMoney(Math.abs(Number(c.amount)))} KRW`));
    }
    if(block.missing.length)detail.append(el('div','',`※ 데이터 누락: ${block.missing.join(', ')} (존재 금액만 합산)`));
    if(block.rate_missing)detail.append(el('div','','※ 환율 미등록: 외화 산출 불가'));
   }
   statusCell.append(detail);tr.append(statusCell);
   for(const block of r.blocks){const cell=tr.children[1+data.months.length+1+data.rates.findIndex(x=>x.slot===block.slot)];if(cell){cell.title=block.components.map(c=>`${c.label} (${c.month}): ${c.amount===null?'데이터 없음':qMoney(c.amount)+' KRW'}`).join('\n')+(block.missing.length?'\n누락: '+block.missing.join(', '):'');}}
   const saveTd=qCell('');const basis=el('select');
   [['estimate','예상분 포함'],['actual','실사용분만']].forEach(([value,label])=>basis.add(new Option(label,value)));
   basis.value=r.basis||'estimate';basis.title='이 법인의 해외 청구 산정 방식';
   const basisSave=el('button','btn outline','산정방식 저장');basisSave.onclick=async()=>{
    basisSave.disabled=true;
    try{await post('/api/quarterly',{...qArgs(),action:'basis',company_code:r.company_code,basis:basis.value});toast('청구 산정방식 저장');await loadQuarterly()}
    catch(e){toast(e.message,true)}finally{basisSave.disabled=false}
   };
   saveTd.append(basis,basisSave);const save=el('button','btn outline','저장');save.onclick=async()=>{
    save.disabled=true;
    try{await post('/api/quarterly',{...qArgs(),action:'invoice',company_code:r.company_code,include:checked.checked,memo:r.memo||''});toast(`${r.company_code} 청구 정보 저장`);await loadQuarterly()}
    catch(e){toast(e.message,true)}finally{save.disabled=false}
   };saveTd.append(save);tr.append(saveTd);body.append(tr)
  }
 }catch(e){toast(e.message,true)}
}
['q-client','q-year','q-term'].forEach(id=>$('#'+id).onchange=loadQuarterly);
$('#q-cycle').onchange=()=>{syncTerms();loadQuarterly()};
$('#q-refresh').onclick=loadQuarterly;
let initialMenu='overview';try{initialMenu=sessionStorage.getItem('pmo.currentMenu')||'overview'}catch(_){}


// ─── Billing progress tracker ───
$('#tracker-month').value=localISO(now).slice(0,7);
const trackerMarket=[['domestic','국내'],['overseas','해외']];
const trackerCycle=[['none','청구 안 함 (상시 제외)'],['monthly','매월'],['quarter','분기(3·6·9·12월)'],['half','반기(6·12월)'],['year','연간(12월)'],['custom','예외월 직접 지정']];
const trackerStatus=[['pending','미진행'],['preparing','청구 준비'],['review','금액 검토'],['issued','인보이스 발행'],['sent','메일 발송'],['completed','완료'],['hold','보류'],['skip','이번 달 제외']];
function issuedDateDisplay(value){
 const raw=String(value??'').trim();
 const digits=raw.replace(/\D/g,'');
 if(/^\d{14}$/.test(digits))return `${digits.slice(0,4)}-${digits.slice(4,6)}-${digits.slice(6,8)} ${digits.slice(8,10)}:${digits.slice(10,12)}:${digits.slice(12,14)}`;
 if(/^\d{8}$/.test(digits))return `${digits.slice(0,4)}-${digits.slice(4,6)}-${digits.slice(6,8)}`;
 return raw||'날짜 미확인';
}
function trackerSelect(options,value){const s=el('select');for(const [v,t] of options)s.add(new Option(t,v));s.value=value;return s}
function trackerField(label,element){const wrapper=el('label','tracker-field');wrapper.append(el('span','',label),element);return wrapper}
const trackerDirty=new Map();
const autoIssueFxAttempts=new Set();
let issueFxBusy=false;
async function refreshTrackerFx(auto=false){
 if(issueFxBusy||trackerDirty.size){if(!auto)toast('변경사항 저장 후 환율을 갱신해 주세요.',true);return}
 const client=$('#tracker-client').value,month=$('#tracker-month').value;
 const current=window._trackerIssued;
 if(!current?.data?.batch){if(!auto)toast('발행 리스트를 먼저 등록해 주세요.',true);return}
 const key=client+'|'+month+'|'+(current.data.missing_rate_dates||[]).join(',');
 if(auto){if(!current.data.missing_rate_dates?.length||autoIssueFxAttempts.has(key))return;autoIssueFxAttempts.add(key)}
 issueFxBusy=true;
 const button=$('#tracker-fx-refresh');button.disabled=true;button.textContent='발행일 환율 조회 중…';
 try{
  const result=await post('/api/issued-fx-refresh',{client,bill_month:month,missing_only:auto});
  const failed=Object.keys(result.failed_dates||{});
  if(failed.length)toast('발행일 환율 조회 실패: '+failed.join(', ')+' · 발행일 환율 갱신으로 재시도 가능',true);
  else if(!auto)toast('발행일 환율 갱신 완료');
  if(result.saved_dates?.length&&state.tab==='billing-tracker'&&$('#tracker-client').value===client&&$('#tracker-month').value===month&&!trackerDirty.size)await loadTracker(true);
 }catch(e){toast(e.message,true)}
 finally{issueFxBusy=false;button.disabled=false;button.textContent='발행일 환율 갱신'}
}
$('#tracker-fx-refresh').onclick=()=>refreshTrackerFx();
function renderInvoiceComparison(parent,fact){
 if(!fact)return;
 if(fact.expected_krw!=null)parent.append(el('span','subtext',`Monthly 산정: ${cash(fact.expected_krw)} KRW`));
 if(fact.expected!=null){
  parent.append(el('span','invoice-comparison-value',`예상 ${cash(fact.expected)} ${fact.currency} · 차이 ${cash(fact.difference)} ${fact.currency}`));
  if(fact.rate_date)parent.append(el('span','subtext',`발행일 ${fact.rate_date} · ${cash(fact.rate)} KRW/${fact.rate_unit===100?'100'+fact.currency:fact.currency}`));
 }else if(fact.difference_krw!=null){
  parent.append(el('span','invoice-comparison-value',`실제 원화 환산 ${cash(fact.actual_krw)} KRW · 차이 ${cash(fact.difference_krw)} KRW`));
 }
 parent.append(el('span','subtext',fact.comparison+(fact.missing_months?.length?' · 누락 '+fact.missing_months.join(', '):'')));
}
function trackerChanged(){
 const n=trackerDirty.size;
 $('#tracker-dirty-label').textContent=n?`${n}개 법인 변경 · 저장 전에는 DB에 반영되지 않습니다`:'저장할 변경사항 없음';
 $('#tracker-save').disabled=n===0;$('#tracker-cancel').disabled=n===0;
}
function trackerStage(code,part,values,tr){
 let item=trackerDirty.get(code)||{company_code:code};
 if(JSON.stringify(values)===JSON.stringify(tr._original[part]))delete item[part];
 else item[part]=values;
 if(!item.profile&&!item.progress)trackerDirty.delete(code);else trackerDirty.set(code,item);
 tr.classList.toggle('tracker-dirty',trackerDirty.has(code));trackerChanged();
}
async function trackerSave(){
 if(!trackerDirty.size)return;
 const btn=$('#tracker-save');btn.disabled=true;
 try{
  const response=await post('/api/billing-tracker-save-changes',{client:$('#tracker-client').value,bill_month:$('#tracker-month').value,changes:[...trackerDirty.values()]});
  if([...trackerDirty.values()].some(x=>x.profile?.cycle==='none')&&$('#tracker-filter').value!=='all'){ $('#tracker-filter').value='all';trackerFilters['tracker-filter']='all' }
  trackerDirty.clear();trackerChanged();toast(`저장 완료 · ${response.legal_entities}개 법인 / ${response.fields_updated}개 항목`);await loadTracker(true);
 }catch(e){toast(e.message,true);trackerChanged()}
}
$('#tracker-save').onclick=trackerSave;
$('#tracker-cancel').onclick=()=>{if(!trackerDirty.size||confirm('저장하지 않은 변경사항을 취소할까요?')){trackerDirty.clear();trackerChanged();loadTracker(true)}};

async function loadTracker(force=false){
 if(!force&&trackerDirty.size){toast('저장하지 않은 변경사항이 있습니다. 먼저 저장하거나 취소해 주세요.',true);return}
 try{
  const q=new URLSearchParams({client:$('#tracker-client').value,month:$('#tracker-month').value,filter:$('#tracker-filter').value});
  const data=await api('/api/billing-tracker?'+q);
  const issued=await api('/api/issued-summary?'+new URLSearchParams({client:$('#tracker-client').value,month:$('#tracker-month').value}));
  window._trackerIssued={client:data.client,month:data.bill_month,data:issued};
  window._trackerEntityNames=new Map(data.rows.map(r=>[r.company_code,r.company_name||r.company_code]));
  renderIssuedCurrent(issued);
  const summary=$('#tracker-summary');summary.replaceChildren();
  [['대상 법인',data.summary.due],['완료',data.summary.completed],['진행 중',data.summary.inprogress],['미진행',data.summary.pending],['주기 미설정',data.summary.unconfigured]].forEach(([k,v])=>{const card=el('div');card.append(el('span','',k),el('strong','',String(v)));summary.append(card)});
  const msg=$('#tracker-msg');msg.classList.toggle('hidden',data.summary.unconfigured===0);msg.textContent=data.summary.unconfigured?`기본 청구주기를 사용하는 법인 ${data.summary.unconfigured}개. 예외 법인만 청구주기를 변경해 저장하세요.`:'';
  const body=$('#tracker-table tbody');body.replaceChildren();trackerChanged();
  if(!data.rows.length){const tr=el('tr'),td=el('td','empty-state','표시할 법인이 없습니다. Monthly를 먼저 등록하거나 필터를 변경해 주세요.');td.colSpan=5;tr.append(td);body.append(tr)}
  const selectedStatus=$('#tracker-status-filter').value;
  const matchStatus=r=>{
   if(selectedStatus==='all')return true;
   if(selectedStatus==='pending')return r.planned&&r.status==='pending';
   if(selectedStatus==='not_applicable')return r.cycle==='none';
   return r.status===selectedStatus;
  };
  const allByCode=new Map(data.rows.map(r=>[r.company_code,r]));
  const membersByParent=issued.group_members||{};
  const parentByChild=new Map();
  for(const [parent,members] of Object.entries(membersByParent))for(const member of members)parentByChild.set(member,parent);
  // Preserve representative rows when filtering on a child's status. If the
  // parent is unavailable in Monthly, keep its children visible at root level.
  const selected=new Set(data.rows.filter(matchStatus).map(r=>r.company_code));
  for(const code of [...selected]){const parent=parentByChild.get(code);if(parent&&allByCode.has(parent))selected.add(parent)}
  const visibleRows=data.rows.filter(r=>selected.has(r.company_code));
  const childrenByParent=new Map();
  for(const r of visibleRows){const parent=parentByChild.get(r.company_code);if(parent&&allByCode.has(parent)&&selected.has(parent)){
    if(!childrenByParent.has(parent))childrenByParent.set(parent,[]);
    childrenByParent.get(parent).push(r);
  }}
  const ordered=[];
  for(const r of visibleRows){const parent=parentByChild.get(r.company_code);
   if(parent&&allByCode.has(parent)&&selected.has(parent))continue;
   ordered.push({row:r,parent:null});
   for(const member of childrenByParent.get(r.company_code)||[])ordered.push({row:member,parent:r.company_code});
  }
  if(!ordered.length&&data.rows.length){const tr=el('tr'),td=el('td','empty-state','선택한 상태의 법인이 없습니다.');td.colSpan=5;tr.append(td);body.append(tr)}
  const expandedTrackerGroups=window._trackerExpandedGroups||(window._trackerExpandedGroups=new Set());
  for(const {row:r,parent:treeParent} of ordered){
   const children=childrenByParent.get(r.company_code)||[];
   const tr=el('tr','tracker-click-row');tr.dataset.code=r.company_code;
   if(treeParent){tr.classList.add('tracker-group-child');tr.dataset.groupParent=treeParent;tr.classList.toggle('hidden',!expandedTrackerGroups.has(treeParent));}
   const first=el('td');
   if(children.length){
    const toggle=el('button','tracker-tree-toggle',expandedTrackerGroups.has(r.company_code)?'▾':'▸');toggle.type='button';
    toggle.title='합산 대상 펼치기/접기';toggle.setAttribute('aria-expanded',String(expandedTrackerGroups.has(r.company_code)));
    toggle.onclick=()=>{const expand=!expandedTrackerGroups.has(r.company_code);
      if(expand)expandedTrackerGroups.add(r.company_code);else expandedTrackerGroups.delete(r.company_code);
      toggle.textContent=expand?'▾':'▸';toggle.setAttribute('aria-expanded',String(expand));
      [...body.querySelectorAll('tr.tracker-group-child')].filter(x=>x.dataset.groupParent===r.company_code).forEach(x=>x.classList.toggle('hidden',!expand));
    };first.append(toggle);
    first.append(el('span','tracker-tree-summary',`합산 ${children.length}개 · `));
   }else if(treeParent)first.append(el('span','tracker-tree-branch','└ '));
   first.append(el('strong','',r.company_name||r.company_code),el('span','subtext',`${r.company_code} · ${r.region||'-'}`),el('span','subtext',`최근 Monthly ${r.source_period}`));
   const detailBtn=el('button','btn outline tracker-detail-btn','상세조회');detailBtn.type='button';detailBtn.onclick=()=>openBillingDetail(data.client,data.bill_month,r.company_code);first.append(detailBtn);
   tr.append(first);
   const setting=el('td');const market=el('strong','',r.market==='domestic'?'국내 (코드 000)':'해외'),cycle=trackerSelect(trackerCycle,r.cycle);
   const custom=el('input');custom.type='text';custom.placeholder='예: 3,9,12';custom.value=r.custom_months;custom.maxLength=40;
   const profnote=el('input');profnote.type='text';profnote.placeholder='계약·청구주기 비고';profnote.value=r.profile_note;profnote.maxLength=1000;
   const applyCustom=()=>custom.classList.toggle('hidden',cycle.value!=='custom');cycle.onchange=applyCustom;applyCustom();
   setting.append(trackerField('자동 분류',market),trackerField('청구주기',cycle),custom,profnote);tr.append(setting);
   const planned=el('td');planned.append(el('strong','',r.planned?'대상':'비대상'),el('span','subtext',r.period_hint||'—'));if(r.has_entry&&!r.planned)planned.append(el('span','subtext','별도 진행 기록 있음'));tr.append(planned);
   const status=trackerSelect(trackerStatus,r.status==='not_applicable'?'pending':r.status);status.classList.add('tracker-status-select');
   const stcell=el('td');const omitted=el('span','subtext','— 청구 안 함');
   const syncStatus=()=>{const disabled=cycle.value==='none';status.disabled=disabled;status.classList.toggle('hidden',disabled);omitted.classList.toggle('hidden',!disabled)};
   stcell.append(status,omitted);
   if(r.inherited_complete)stcell.append(el('span','subtext',`합산발행 · 대표 ${r.combined_parent} 완료`));
   tr.append(stcell);syncStatus();

   const fact=issued.by_code[r.company_code];const inherited=issued.inherited_by_code?.[r.company_code];const issuedCell=el('td');
   if(fact){
     const issueDates=[...new Set((fact.rows||[]).map(x=>issuedDateDisplay(x.processed_date)).filter(x=>x!=='날짜 미확인'))].sort();
     issuedCell.append(el('strong','',`${cash(fact.amount)} ${fact.currency||'(통화 미확인)'}`),el('span','subtext',`${fact.count}건 · 발행 완료`),el('span','subtext',issueDates.length?`발행 처리일: ${issueDates.join(', ')}`:'발행 처리일 미확인'));
     renderInvoiceComparison(issuedCell,fact);
     const details=el('button','btn outline','발행 내역');details.type='button';details.onclick=()=>openIssuedDetail(issued,r.company_code);issuedCell.append(details);
   }else if(inherited){
     issuedCell.append(el('strong','',`합산발행 · 대표 ${inherited.parent_code}`),el('span','subtext',`대표 인보이스 ${inherited.parent_invoice_count}건으로 발행 확인`));
     const details=el('button','btn outline','발행 내역');details.type='button';details.onclick=()=>openIssuedDetail(issued,r.company_code);issuedCell.append(details);
   }else if(issued.unverified_by_code[r.company_code])issuedCell.append(el('strong','',`통화 확인 필요 ${issued.unverified_by_code[r.company_code].length}건`));
   else issuedCell.append(el('span','subtext',issued.batch?'발행 내역 없음':'발행 리스트 미등록'));
   tr.append(issuedCell);
   // No per-row remark editor. Existing DB notes remain untouched when saving.
   tr._original={profile:{cycle:r.cycle==='unset'?'none':r.cycle,custom_months:r.custom_months||'',profile_note:r.profile_note||''},progress:{status:r.status,note:r.note||''}};
   const profileEdit=()=>{syncStatus();if(r.status==='not_applicable'&&cycle.value!=='none'){status.value='pending';trackerStage(r.company_code,'progress',{status:'pending',note:r.note||''},tr)}trackerStage(r.company_code,'profile',{cycle:cycle.value,custom_months:cycle.value==='custom'?custom.value:'',profile_note:profnote.value},tr);};
   const progressEdit=()=>trackerStage(r.company_code,'progress',{status:status.value,note:r.note||''},tr);
   [cycle,custom,profnote].forEach(x=>x.addEventListener('input',profileEdit));
   status.addEventListener('input',progressEdit);
   cycle.addEventListener('change',profileEdit);status.addEventListener('change',progressEdit);
   body.append(tr)
  }
  if(state.tab==='billing-tracker'&&issued.missing_rate_dates?.length)void refreshTrackerFx(true);
 }catch(e){toast(e.message,true)}
}
const trackerFilters={};['tracker-client','tracker-month','tracker-filter'].forEach(id=>{
 trackerFilters[id]=$('#'+id).value;
 $('#'+id).onchange=()=>{if(trackerDirty.size){toast('먼저 변경사항을 저장하거나 취소해 주세요.',true);$('#'+id).value=trackerFilters[id];return}trackerFilters[id]=$('#'+id).value;loadTracker(true)};
});
$('#tracker-status-filter').onchange=()=>loadTracker();
$('#tracker-refresh').onclick=()=>loadTracker();

// A single invoice can cover several members. Show it once in a dialog, not an alert.
function openIssuedDetail(issued,code){
 const representative=issued.inherited_by_code?.[code]?.parent_code||code;
 const members=issued.group_members?.[representative]||[];
 const entityCodes=[representative,...members];
 const rows=entityCodes.flatMap(c=>(issued.by_code?.[c]?.rows||[]).map(r=>({...r,legal_code:c})));
 const modal=$('#billing-detail-modal'),body=$('#billing-detail-body');
 $('#billing-detail-title').textContent=`발행 내역 · ${representative}`;
 $('#billing-detail-subtitle').textContent=`${members.length?`합산청구 대표 ${representative} / 대상 ${members.join(', ')}`:`법인 ${code}`} · 발행 리스트의 L열 청구내역`;
 body.replaceChildren();
 if(!rows.length){body.append(el('div','empty-state','확인된 발행 내역이 없습니다.'));modal.classList.remove('hidden');return}
 const table=el('table','billing-detail-table'),head=el('thead'),hr=el('tr');
 ['법인','Excel 행','인보이스번호','청구내역','고객번호','발행금액','통화','처리자','처리일시','발행일 환율','원화 환산액'].forEach(name=>hr.append(el('th','',name)));head.append(hr);
 const tbody=el('tbody');
 // Build aliases from current Monthly entity names and legal codes; the L
 // column is invoice description, NOT a standalone legal-entity name.
 const known=window._trackerEntityNames||new Map();
 const aliases=[];
 for(const entityCode of new Set([...known.keys(),...entityCodes])){
  const companyName=known.get(entityCode)||'';
  if(companyName.trim())aliases.push({term:companyName.trim(),code:entityCode,name:companyName});
  if(entityCode.trim())aliases.push({term:entityCode.trim(),code:entityCode,name:companyName||entityCode});
 }
 aliases.sort((a,b)=>b.term.length-a.term.length);
 for(const r of rows){const tr=el('tr');
  [r.legal_code,r.source_row,r.invoice_number||'-'].forEach(v=>tr.append(el('td','',String(v))));
  const description=String(r.beneficiary_name||'');
  const descriptionCell=el('td');
  const hit=aliases.find(a=>description.toLocaleLowerCase().includes(a.term.toLocaleLowerCase()));
  if(hit){descriptionCell.append(el('strong','',`${hit.name} (${hit.code})`));descriptionCell.append(el('span','subtext',description));}
  else descriptionCell.textContent=description||'-';
  tr.append(descriptionCell);
  [r.customer_number||'-',cash(r.amount),r.currency||'-',r.processor||'-',issuedDateDisplay(r.processed_date),r.rate!=null?`${cash(r.rate)} KRW/${r.rate_unit===100?'100'+r.currency:r.currency}`:'미등록',r.amount_krw!=null?cash(r.amount_krw)+' KRW':'—'].forEach(v=>tr.append(el('td','',String(v))));tbody.append(tr)
 }
 table.append(head,tbody);body.append(table);
 if(members.length)body.prepend(el('div','help',`합산 대상: ${entityCodes.join(' · ')} / 대표 인보이스 금액은 법인별로 중복 합산하지 않습니다.`));
 modal.classList.remove('hidden');
}

// ─── Read-only Monthly breakdown, opened by clicking a billing tracker row ───
async function openBillingDetail(client, month, code){
 const modal=$('#billing-detail-modal'),body=$('#billing-detail-body');
 modal.classList.remove('hidden');body.replaceChildren(el('div','empty-state','상세내역 불러오는 중...'));
 try{
  const d=await api('/api/billing-detail?'+new URLSearchParams({client,month,code}));
  $('#billing-detail-title').textContent=`${d.company_name} (${d.company_code})`;
  $('#billing-detail-subtitle').textContent=`${d.bill_month} 청구 · ${d.market==='domestic'?'국내':'해외'} · 산정 상세 (KRW)`;
  body.replaceChildren();
  const keys=['subscription','addon','discount','special_sm','total'];
  const renderOne=(entity,label)=>{
   const head=el('h3','billing-group-entity-heading',label);
   const table=el('table','billing-detail-table'),thead=el('thead'),tr=el('tr');
   ['청구 반영 항목','Monthly 근거월','구독료 (원)','부가서비스 (원)','할인 (원)','특화 SM (원)','Total (원)'].forEach(s=>tr.append(el('th','',s)));thead.append(tr);
   const tbody=el('tbody');
   for(const r of entity.rows){const row=el('tr',r.available?'':'detail-missing');
    const billLabel=r.label||r.period;
    const labelCell=el('td','',billLabel+(r.available?'':' · 미등록'));
    if(r.estimated){row.classList.add('detail-estimated');labelCell.append(el('span','subtext','부가서비스 제외'))}
    row.append(labelCell);
    row.append(el('td','',r.source_period||r.period));
    for(const key of keys)row.append(el('td','',r.available||(r.estimated&&key==='addon')?cash(r[key]??'0'):'—'));
    tbody.append(row)}
   const tfoot=el('tfoot'),sum=el('tr');sum.append(el('td','','산정 합계'),el('td','',''));
   for(const key of keys)sum.append(el('td','',cash(entity.totals[key])));
   tfoot.append(sum);table.append(thead,tbody,tfoot);body.append(head,table);
   body.append(el('div','subtext',entity.cycle==='none'?'청구 안 함':
     `청구방식: ${entity.cycle==='monthly'?'매월 전월분':entity.basis==='actual'?'실사용분만':'예상분 포함'} · 차감 항목은 음수로 합산`));
  };
  body.append(el('div','help',d.notice));
  if(d.group_entities?.length){
   body.append(el('div','help',`합산청구 그룹 · 대표 ${d.group_parent} · 대상 ${d.group_entities.length}개 법인`));
   d.group_entities.forEach(entity=>renderOne(entity,`${entity.is_parent?'대표':'합산 대상'} · ${entity.company_name} (${entity.company_code})`));
   const summary=el('div','billing-group-summary');summary.append(el('strong','','그룹 산정 합계'));
   const amounts=el('div','billing-group-amounts');
   [['구독료','subscription'],['부가서비스','addon'],['할인','discount'],['특화 SM','special_sm'],['Total','total']].forEach(([title,key])=>amounts.append(el('span','',`${title}: ${cash(d.group_totals[key])}`)));
   summary.append(amounts);body.append(summary);
  }else renderOne(d,`${d.company_name} (${d.company_code})`);
  const cached=window._trackerIssued;
  if(cached?.client===client&&cached?.month===month){
   const codeForIssue=cached.data.by_code?.[code]?code:(cached.data.inherited_by_code?.[code]?.parent_code||code);
   const fact=cached.data.by_code?.[codeForIssue];
   if(fact){const comparison=el('div','billing-group-summary');comparison.append(el('strong','',`발행일 환율 비교 · ${codeForIssue}`),el('span','subtext',`실제 발행: ${cash(fact.amount)} ${fact.currency}`));
    if(fact.comparison_codes?.length)comparison.append(el('span','subtext',`비교 대상: ${fact.comparison_codes.join(', ')}`));
    renderInvoiceComparison(comparison,fact);body.append(comparison)}
  }
  if(d.missing.length)body.append(el('div','warning',`Monthly 미등록 월: ${d.missing.join(', ')} (0원 처리하지 않고 합산에서 제외)`));
 }catch(e){body.replaceChildren(el('div','warning',e.message))}
}
function closeBillingDetail(){$('#billing-detail-modal').classList.add('hidden')}
$('#billing-detail-close').onclick=closeBillingDetail;
$('#billing-detail-modal').addEventListener('click',e=>{if(e.target.id==='billing-detail-modal')closeBillingDetail()});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&!$('#billing-detail-modal').classList.contains('hidden'))closeBillingDetail()});

// ─── Annual bill breakdown and monthly change log ───
async function openAnnualDetail(client,year,code,period=''){
 const modal=$('#billing-detail-modal'),body=$('#billing-detail-body');modal.classList.remove('hidden');
 body.replaceChildren(el('div','empty-state','상세내역 및 이력 조회 중...'));
 try{
  const d=await api('/api/annual-detail?'+new URLSearchParams({client,year,code,period}));
  $('#billing-detail-title').textContent=`${code} · ${period||year+'년'} 상세내역`;
  $('#billing-detail-subtitle').textContent='Monthly P / Q / R / S 및 등록 변경 이력';
  body.replaceChildren();
  const t=el('table','billing-detail-table');const head=el('tr');['사용월','구독료','부가서비스','할인','특화 SM','총액'].forEach(v=>head.append(el('th','',v)));
  const thead=el('thead');thead.append(head);const tbody=el('tbody');
  for(const r of d.rows){const tr=el('tr');for(const v of [r.period,r.subscription,r.addon,r.discount,r.special_sm,r.total])tr.append(el('td','',v===r.period?v:cash(v)));tbody.append(tr)}
  t.append(thead,tbody);body.append(t);
  body.append(el('h3','','Monthly 변경 이력'));
  if(!d.changes.length)body.append(el('div','help','변경 기록이 없습니다.'));
  for(const change of d.changes){
   const block=el('div','panel');block.append(el('strong','',`${change.period} · ${change.changed_at.replace('T',' ')}`));
   let before=null,after=null;try{before=JSON.parse(change.old_json);after=JSON.parse(change.new_json)}catch(_){}
   const fields=[['subscription','구독료'],['addon','부가서비스'],['discount','할인'],['special_sm','특화 SM'],['total','Total']];
   for(const [key,label] of fields){const a=before?.[key],b=after?.[key];if(a!==b)block.append(el('div','',`${label}: ${a==null?'(없음)':cash(a)} → ${b==null?'(삭제)':cash(b)}`))}
   body.append(block);
  }
 }catch(e){body.replaceChildren(el('div','warning',e.message))}
}

// ─── Sales upload entity configuration and XLSX export ───
$('#sales-year').value=String(now.getFullYear());$('#sales-issue-date').value=localISO(now);
function salesTerms(){const cycle=$('#sales-cycle').value,n=cycle==='quarter'?4:cycle==='half'?2:1,term=$('#sales-term');
 term.replaceChildren(...Array.from({length:n},(_,i)=>{const o=el('option','',cycle==='quarter'?`${i+1}분기`:cycle==='half'?(i===0?'상반기':'하반기'):'연간 전체');o.value=String(i+1);return o}));
 term.value=String(cycle==='quarter'?Math.floor(now.getMonth()/3)+1:cycle==='half'?Math.floor(now.getMonth()/6)+1:1)}
salesTerms();
function salesArgs(){return {client:$('#sales-client').value,year:$('#sales-year').value,cycle:$('#sales-cycle').value,term:$('#sales-term').value,issue_date:$('#sales-issue-date').value}}
let salesGroupRows=[];let salesEntityRows=[];
async function loadSales(){
 try{
  const args=salesArgs(),[config,entityData]=await Promise.all([api('/api/sales-config?'+new URLSearchParams({client:args.client})),api('/api/entity-list?'+new URLSearchParams({client:args.client}))]);
  $('#sales-project').value=config.project_code;
  const mappings=Object.fromEntries(config.rows.map(x=>[x.company_code,x]));
  salesGroupRows=config.groups||[];salesEntityRows=entityData.rows;
  const groups=new Map(),childOf=new Map();
  for(const g of salesGroupRows){if(!groups.has(g.parent_code))groups.set(g.parent_code,[]);groups.get(g.parent_code).push(g.member_code);childOf.set(g.member_code,g.parent_code)}
  const byCode=new Map(entityData.rows.map(x=>[x.company_code,x]));
  const orderedRows=[];
  for(const r of entityData.rows){if(childOf.has(r.company_code))continue;orderedRows.push({r,parent:''});for(const code of groups.get(r.company_code)||[]){if(byCode.has(code))orderedRows.push({r:byCode.get(code),parent:r.company_code})}}
  const parentSelect=$('#sales-group-parent'),memberSelect=$('#sales-group-members');
  const parentSearch=$('#sales-group-parent-search'),memberSearch=$('#sales-group-member-search');
  const matches=(r,q)=>`${r.company_code} ${r.company_name||''}`.toLocaleLowerCase().includes(q.trim().toLocaleLowerCase());
  const renderParents=()=>{
   const chosen=parentSelect.value,query=parentSearch.value;
   parentSelect.replaceChildren(new Option('대표 법인 선택',''));
   for(const r of entityData.rows){
    if(matches(r,query)||r.company_code===chosen)parentSelect.add(new Option(`${r.company_code} · ${r.company_name||''}`,r.company_code));
   }
   parentSelect.value=chosen;
  };
  let selectedMembers=new Set();
  const renderMembers=()=>{
   const query=memberSearch.value,parent=parentSelect.value;
   memberSelect.replaceChildren();
   for(const r of entityData.rows){
    if(r.company_code===parent||!matches(r,query))continue;
    const opt=new Option(`${r.company_code} · ${r.company_name||''}`,r.company_code);
    opt.selected=selectedMembers.has(r.company_code);memberSelect.add(opt);
   }
  };
  parentSearch.value='';memberSearch.value='';
  parentSelect.onchange=()=>{
   selectedMembers=new Set(groups.get(parentSelect.value)||[]);
   memberSearch.value='';renderMembers();
  };
  parentSearch.oninput=renderParents;
  memberSearch.oninput=renderMembers;
  memberSelect.onchange=()=>{
   // 검색 중 숨겨진 법인의 선택 상태는 유지한다.
   for(const opt of memberSelect.options){if(opt.selected)selectedMembers.add(opt.value);else selectedMembers.delete(opt.value)}
  };
  renderParents();renderMembers();
  memberSelect.getSelectedMemberCodes=()=>[...selectedMembers];
  const body=$('#sales-config-table tbody');body.replaceChildren();
  if(!entityData.rows.length){const row=el('tr'),cell=el('td','empty-state','Monthly 등록된 법인이 없습니다.');cell.colSpan=6;row.append(cell);body.append(row)}
  for(const {r,parent} of orderedRows){
   const stored=mappings[r.company_code]||{},tr=el('tr');tr.dataset.code=r.company_code;
   if(parent){tr.dataset.groupParent=parent;tr.classList.add('sales-group-child')}
   const legal=el('td','',`${r.company_name||r.company_code} (${r.company_code})`);
   if(parent){legal.prepend(el('span','sales-tree-indent','↳ '))}
   else if(groups.has(r.company_code)){
    const toggle=el('button','sales-tree-toggle','▾');toggle.type='button';toggle.title='합산 대상 접기/펼치기';
    toggle.onclick=()=>{const children=$$('#sales-config-table tbody tr').filter(x=>x.dataset.groupParent===r.company_code);const hide=children.some(x=>!x.classList.contains('hidden'));children.forEach(x=>x.classList.toggle('hidden',hide));toggle.textContent=hide?'▸':'▾'};
    legal.prepend(toggle);
   }
   tr.append(legal);
   const cur=el('select');for(const c of ['USD','CNY','JPY','EUR','AUD','KRW'])cur.add(new Option(c,c));cur.value=stored.currency||'USD';
   const item=el('input');item.placeholder='SharePoint 아이템항번';item.value=stored.item_sequence||'';
   const code=el('input');code.placeholder='SharePoint 청구처코드';code.value=stored.bill_to_code||'';
   for(const input of [cur,item,code]){const td=el('td');td.append(input);tr.append(td)}
   const cycle=trackerSelect(trackerCycle,r.cycle),custom=el('input');
   custom.placeholder='청구월 (예: 1,4,7,10)';custom.value=r.custom_months||'';custom.maxLength=40;
   const schedule=el('td','entity-schedule-cell');
   const updateCustom=()=>custom.classList.toggle('hidden',cycle.value!=='custom');
   cycle.onchange=updateCustom;updateCustom();schedule.append(cycle,custom);tr.append(schedule);
   const cell=el('td'),save=el('button','btn outline','저장');save.onclick=async()=>{save.disabled=true;try{
    const custom_months=cycle.value==='custom'?custom.value.trim():'';
    const changed=cycle.value!==r.cycle||custom_months!==(r.custom_months||'');
    await post('/api/sales-config',{action:'entity',client:args.client,company_code:r.company_code,currency:cur.value,item_sequence:item.value,bill_to_code:code.value,...(changed?{cycle:cycle.value,custom_months}:{})});toast(`${r.company_code} 설정 저장`);await loadSales();await loadQuarterly()}catch(e){toast(e.message,true)}finally{save.disabled=false}};
   cell.append(save);tr.append(cell);body.append(tr)
  }
 }catch(e){toast(e.message,true)}
}
['sales-client','sales-year','sales-term'].forEach(id=>$('#'+id).onchange=loadSales);
$('#sales-cycle').onchange=()=>{salesTerms();loadSales()};
$('#sales-group-save').onclick=async()=>{
 const client=$('#sales-client').value,parent_code=$('#sales-group-parent').value;
 if(!parent_code)return toast('대표 법인을 선택해 주세요.',true);
 const member_codes=$('#sales-group-members').getSelectedMemberCodes();
 if(!confirm(`${parent_code}에 ${member_codes.length}개 법인을 합산청구 대상으로 설정할까요?`))return;
 try{await post('/api/sales-group',{client,parent_code,member_codes});toast('합산청구 그룹 저장 완료');await loadSales()}catch(e){toast(e.message,true)}
};
$('#sales-project-save').onclick=async()=>{try{await post('/api/sales-config',{action:'project',client:$('#sales-client').value,project_code:$('#sales-project').value});toast('프로젝트코드 저장')}catch(e){toast(e.message,true)}};
// Only companies with a statement file in the billing-month folder are offered.
let salesStatements=[],salesSelected=new Set(),salesListKey='',salesListRun=0;
const salesShown=()=>{const q=$('#sales-statement-search').value.trim().toLocaleLowerCase();return salesStatements.filter(r=>!q||`${r.company_code} ${r.company_name||''} ${r.members.join(' ')}`.toLocaleLowerCase().includes(q))};
function renderSalesStatements(message){
 const list=$('#sales-statement-list');list.replaceChildren();$('#sales-selected-count').textContent=`${salesSelected.size}개 선택`;
 const rows=message?[]:salesShown();
 for(const r of rows){
  const label=el('label','stmt-entity-option'),check=el('input');check.type='checkbox';check.checked=salesSelected.has(r.company_code);
  check.onchange=()=>{if(check.checked)salesSelected.add(r.company_code);else salesSelected.delete(r.company_code);$('#sales-selected-count').textContent=`${salesSelected.size}개 선택`;$('#sales-preview-result').replaceChildren()};
  label.title=r.files.join('\n');
  const name=el('span','stmt-entity-name',r.company_name||r.company_code);if(r.company_name&&r.company_name!==r.company_code)name.append(el('small','',r.company_code));
  if(r.members.length)name.append(el('small','',`합산 ${r.members.length}개 법인`));
  label.append(check,name);
  if(r.duplicate)label.append(el('span','chip changed','청구서 중복'));
  if(r.members.length){
   const mode=el('select','sales-mode');mode.setAttribute('aria-label',`${r.company_code} 업로드 행 방식`);
   mode.add(new Option('한 줄로 합산','one'));mode.add(new Option('법인별 분리','split'));mode.value=r.split?'split':'one';
   mode.onchange=async()=>{mode.disabled=true;try{await post('/api/sales-split',{client:$('#sales-client').value,company_code:r.company_code,split:mode.value==='split'});toast(`${r.company_code}: ${mode.value==='split'?'법인별로 한 줄씩':'한 줄로 합산해'} 업로드합니다.`)}catch(e){toast(e.message,true)}loadSalesStatements()};
   label.append(mode);
  }
  if(!r.ready)label.append(el('span','chip changed',`항번·청구처 미등록${r.members.length?': '+r.unready.join(', '):''}`));
  label.append(el('span','chip',r.currency),el('span','chip same',r.billing_date?`청구서 ${r.billing_date}`:'청구서 있음'));list.append(label);
 }
 if(!rows.length)list.append(el('div','empty-state',message||(salesStatements.length?'검색 결과가 없습니다.':'이 청구월 폴더에 청구서가 있는 법인이 없습니다.')));
}
async function loadSalesStatements(){
 const {client,year,cycle,term}=salesArgs(),key=[client,year,cycle,term].join('|'),run=++salesListRun;
 if(key!==salesListKey){salesSelected.clear();salesStatements=[];salesListKey=key}
 $('#sales-preview-result').replaceChildren();renderSalesStatements('청구월 폴더 확인 중...');$('#sales-statement-info').textContent='';
 try{
  const d=await api('/api/sales-statements?'+new URLSearchParams({client,year,cycle,term}));if(run!==salesListRun)return;
  salesStatements=d.rows;for(const code of [...salesSelected])if(!d.rows.some(r=>r.company_code===code))salesSelected.delete(code);
  $('#sales-statement-info').textContent=`${d.month} 폴더: ${d.directory} · 청구서 있는 법인 ${d.rows.length}개`+(d.excluded.length?` · 해외 청구 대상이 아니어서 제외: ${d.excluded.join(', ')}`:'');
  renderSalesStatements();
 }catch(e){if(run===salesListRun){salesStatements=[];renderSalesStatements('폴더를 확인하지 못했습니다: '+e.message)}}
}
$('#sales-statement-search').addEventListener('input',()=>renderSalesStatements());
$('#sales-select-all').onclick=()=>{salesShown().forEach(r=>salesSelected.add(r.company_code));$('#sales-preview-result').replaceChildren();renderSalesStatements()};
$('#sales-select-none').onclick=()=>{salesSelected.clear();$('#sales-preview-result').replaceChildren();renderSalesStatements()};
$('#sales-refresh').onclick=loadSalesStatements;
['sales-client','sales-year','sales-cycle','sales-term'].forEach(id=>$('#'+id).addEventListener('change',loadSalesStatements));
$('#sales-issue-date').addEventListener('change',()=>$('#sales-preview-result').replaceChildren());
function salesQuery(){
 if(!salesSelected.size)throw Error('법인을 먼저 선택해 주세요.');
 return new URLSearchParams({...salesArgs(),codes:[...salesSelected].join(',')});
}
const won=x=>x===null?'자료 없음':Math.round(Number(x)).toLocaleString('ko-KR')+'원';
const wonGap=x=>(Number(x)>0?'+':'')+Math.round(Number(x)).toLocaleString('ko-KR')+'원';
function salesWarnings(d){
 const nodes=d.notices.map(x=>el('div','warning',x));
 for(const g of d.gaps){
  const box=el('div','sales-gap');box.append(el('h4','',`${g.code}: 청구서와 Monthly 금액이 ${wonGap(g.gap)} 차이납니다`),el('p','',`청구서 ${won(g.statement)} / Monthly ${won(g.monthly)} · 업로드에는 청구서 금액이 들어갑니다.`));
  if(g.rows.length){
   const wrap=el('div','table-wrap'),table=el('table'),thead=el('thead'),head=el('tr'),body=el('tbody');
   ['차이 나는 달','청구서','Monthly','차이','청구서 기준'].forEach(x=>head.append(el('th','',x)));
   g.rows.forEach(r=>{const tr=el('tr');[r.label,won(r.statement),won(r.monthly),wonGap(r.gap),r.note].forEach((x,i)=>tr.append(el('td',i===3?'gap-value':'',x)));body.append(tr)});
   thead.append(head);table.append(thead,body);wrap.append(table);box.append(wrap);
  }else box.append(el('p','','어느 달인지 확인할 수 없습니다. 청구서를 Excel에서 열어 편집 사용 후 저장하고 다시 검증하세요.'));
  nodes.push(box);
 }
 return nodes;
}
// In-page dialog instead of the browser alert; resolves true when confirmed.
function askModal(title,nodes,okText){
 return new Promise(resolve=>{
  const before=document.activeElement,overlay=el('div','billing-modal ask-modal'),panel=el('div','billing-modal-panel'),body=el('div','ask-body'),foot=el('div','ask-foot');
  const heading=el('h2','',title),cancel=el('button','btn outline','취소'),ok=el('button','btn primary',okText);heading.id='ask-title';
  overlay.setAttribute('role','dialog');overlay.setAttribute('aria-modal','true');overlay.setAttribute('aria-labelledby','ask-title');cancel.type=ok.type='button';
  const close=value=>{document.removeEventListener('keydown',key,true);overlay.remove();before?.focus?.();resolve(value)};
  const key=e=>{
   if(e.key==='Escape'){e.preventDefault();e.stopPropagation();close(false)}
   if(e.key==='Tab'){e.preventDefault();(document.activeElement===ok?cancel:ok).focus()}
  };
  cancel.onclick=()=>close(false);ok.onclick=()=>close(true);overlay.onclick=e=>{if(e.target===overlay)close(false)};
  body.append(...nodes);foot.append(cancel,ok);panel.append(heading,body,foot);overlay.append(panel);document.body.append(overlay);document.addEventListener('keydown',key,true);cancel.focus();
 });
}
async function salesPreview(){
 const box=$('#sales-preview-result'),d=await api('/api/sales-preview?'+salesQuery());box.replaceChildren();
 box.append(el('h3','',`선택 ${salesSelected.size}개 법인 검증 결과`));
 for(const e of d.errors)box.append(el('div','warning','오류: '+e));
 box.append(...salesWarnings(d));
 if(!d.errors.length&&!d.notices.length&&!d.gaps.length)box.append(el('div','help','모든 법인의 금액과 환율이 청구서와 같습니다.'));
 if(d.details.length){
  const wrap=el('div','table-wrap'),table=el('table'),head=el('tr'),thead=el('thead'),body=el('tbody');
  ['법인','청구 금액','적용 환율','금액 기준'].forEach(x=>head.append(el('th','',x)));
  for(const r of d.details){const tr=el('tr');tr.append(el('td','',r.code),el('td','',`${Number(r.amount).toLocaleString('ko-KR',{minimumFractionDigits:['JPY','KRW'].includes(r.currency)?0:2,maximumFractionDigits:2})} ${r.currency}`),el('td','',r.rate||'—'),el('td','',r.source+(r.date?` (${r.date})`:'')));body.append(tr)}
  thead.append(head);table.append(thead,body);wrap.append(table);box.append(wrap);
 }
 return d;
}
$('#sales-preview-btn').onclick=async()=>{try{await salesPreview()}catch(e){$('#sales-preview-result').replaceChildren(el('div','warning',e.message))}};
$('#sales-download-btn').onclick=async()=>{try{
 const check=await salesPreview();
 if(check.errors.length)throw Error('오류를 먼저 해결해 주세요. 아래 목록을 확인하세요.');
 if((check.notices.length||check.gaps.length)&&!await askModal('다운로드 전에 확인해 주세요',salesWarnings(check),'그대로 다운로드'))return;
 const q=salesQuery(),resp=await fetch('/api/sales-export?'+q);
 if(!resp.ok){const e=await resp.json();throw Error(e.error||'파일 생성 실패')}
 const blob=await resp.blob(),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=`sales_upload_${salesArgs().client}_${salesArgs().year}_${salesArgs().term}.xlsx`;a.click();setTimeout(()=>URL.revokeObjectURL(url),10000);
 toast('매출일괄 업로드 Excel 생성 완료');
 }catch(e){toast(e.message,true)}};

// Entity mapping XLSX template + bulk insert/update preview
let entityPreview=null;
$('#entity-template-download').onclick=()=>{const client=$('#sales-client').value;location.href='/api/entity-template?'+new URLSearchParams({client})};
$('#entity-preview-btn').onclick=async()=>{const file=$('#entity-upload-file').files[0],client=$('#sales-client').value;if(!file)return toast('설정 XLSX 파일을 선택해 주세요.',true);const box=$('#entity-bulk-preview');box.replaceChildren();box.classList.add('hidden');entityPreview=null;try{const blob=await file.arrayBuffer();const result=await api('/api/entity-bulk-preview',{method:'POST',headers:{'Content-Type':'application/octet-stream','X-PMO-Client':encodeURIComponent(client)},body:blob});entityPreview=result;box.classList.remove('hidden');box.append(el('h3','',`${client} 설정 비교: 신규 ${result.counts.new} / 수정 ${result.counts.changed} / 동일 ${result.counts.same}`));box.append(el('p','',`회사 프로젝트코드: ${result.project_code}${result.project_changed?' (변경됨)':''}`));const list=el('div','help',result.rows.filter(x=>x.action!=='same').map(x=>`${x.company_code}: ${x.action==='new'?'신규':'수정'}`).join(' · ')||'법인별 변경 없음');box.append(list);const btn=el('button','btn primary','확인 후 일괄 등록/수정');btn.onclick=async()=>{if(!confirm(`${client}: 설정 ${result.rows.length}건 중 신규 ${result.counts.new}, 수정 ${result.counts.changed}건을 적용할까요?`))return;btn.disabled=true;try{const out=await post('/api/entity-bulk-apply',result);toast(`법인 설정 신규 ${out.counts.new} / 수정 ${out.counts.changed} / 동일 ${out.counts.same}`);entityPreview=null;box.classList.add('hidden');await loadSales();await loadQuarterly()}catch(e){toast(e.message,true)}finally{btn.disabled=false}};box.append(btn)}catch(e){toast(e.message,true)}};
$('#entity-upload-file').onchange=()=>{$('#entity-bulk-preview').classList.add('hidden');entityPreview=null};
$('#entity-manual-cycle').onchange=()=>$('#entity-manual-custom-field').classList.toggle('hidden',$('#entity-manual-cycle').value!=='custom');
$('#entity-manual-save').onclick=async()=>{const client=$('#sales-client').value,company_code=$('#entity-manual-code').value.trim(),currency=$('#entity-manual-currency').value.trim().toUpperCase(),item_sequence=$('#entity-manual-item').value.trim(),bill_to_code=$('#entity-manual-bill').value.trim(),cycle=$('#entity-manual-cycle').value,custom_months=cycle==='custom'?$('#entity-manual-custom-months').value.trim():'';try{await post('/api/sales-config',{action:'entity',client,company_code,currency,item_sequence,bill_to_code,...(cycle?{cycle,custom_months}:{})});toast(`${company_code} 설정 저장 완료`);await loadSales()}catch(e){toast(e.message,true)}};

// Sales-issued snapshot importer. The password travels only inside the HTTPS/local POST request body.
let issuedToken=null;
function renderIssuedCurrent(data){
 const node=$('#issued-current');if(!node)return;
 if(!data.batch){node.textContent='현재 선택 월의 실제 발행 리스트는 등록되지 않았습니다.';return}
 const total=Object.keys(data.by_code).length;
 node.textContent=`전 계열사 공통 원장: ${data.batch.filename} · ${data.batch.imported_at} · 전체 ${data.batch.count}행 · 현재 계열사 매칭 법인 ${total}개`;
}
$('#issued-refresh-btn').onclick=async()=>{
 const month=$('#tracker-month').value;
 if(!confirm(`${month}에 DB 저장된 전체 발행 원장을 현재 법인 설정 기준으로 다시 매칭할까요?\n원본 Excel 재업로드는 필요 없으며 이전 발행 원장은 보존됩니다.`))return;
 const btn=$('#issued-refresh-btn');btn.disabled=true;
 try{
  const d=await post('/api/issued-refresh',{bill_month:month});
  toast(`원장 ${d.total_rows}행 재매칭 / 매칭 ${d.counts.matched}행 / 완료 법인 ${d.completed_entities}개`);
  if(d.fx_sync?.saved_dates?.length)toast(`발행일 환율 저장: ${d.fx_sync.saved_dates.join(', ')}`);
  if(Object.keys(d.fx_sync?.failed_dates||{}).length)toast('환율 자동조회 실패: '+Object.entries(d.fx_sync.failed_dates).map(([day,error])=>`${day}: ${error}`).join(' / '),true);
  await loadTracker();
 }catch(e){toast(e.message,true)}finally{btn.disabled=false}
};
$('#issued-preview-btn').onclick=async()=>{
 const file=$('#issued-file').files[0],bill_month=$('#tracker-month').value;
 if(!file)return toast('발행 리스트 파일을 선택하세요.',true);
 if(file.size>25*1024*1024)return toast('25MB 이하 파일을 선택하세요.',true);
 const btn=$('#issued-preview-btn');btn.disabled=true;issuedToken=null;$('#issued-apply-btn').disabled=true;
 try{
  const bytes=new Uint8Array(await file.arrayBuffer());let binary='';for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.slice(i,i+8192));
  const result=await post('/api/issued-preview',{bill_month,filename:file.name,password:$('#issued-password').value,file_base64:btoa(binary)});
  issuedToken=result.token;$('#issued-password').value='';$('#issued-apply-btn').disabled=false;
  const node=$('#issued-preview');node.classList.remove('hidden');node.replaceChildren();
  const c=result.counts;
  node.append(el('p','',`전 계열사 총 ${result.total_rows}행 · 자동 매칭 ${c.matched}행 / ${result.matched_entities}개 법인 · 통화 미확인 ${c.currency_unknown} · 통화 불일치 ${c.currency_mismatch} · 미매칭 ${c.unmatched} · 중복매칭 ${c.ambiguous} · 다른 월 ${c.other_month} · 날짜 미확인 ${c.date_unknown} · 취소 제외 ${c.cancelled||0} · 상태 미확인 ${c.action_unknown||0} · 중복 제외 ${c.invoice_duplicate||0}`));
  if(result.previous)node.append(el('p','warning',`기존 ${result.previous.filename}의 같은 청구월 자료를 교체합니다. 이전 버전은 DB에 보존됩니다.`));
  const table=el('table'),head=el('thead'),hr=el('tr');['행','PJ','청구액','고객번호','법인명(L)','인보이스(P)','발행구분(Q)','계열사','매칭 법인','처리자','처리일자','판정'].forEach(v=>hr.append(el('th','',v)));head.append(hr);table.append(head);
  const body=el('tbody');for(const r of result.rows){const tr=el('tr');[r.source_row,r.project_code,r.amount,r.customer_number,r.beneficiary_name||'-',r.invoice_number||'-',r.issue_action||'-',r.mapped_client||'-',r.mapped_company_code||'-',r.processor,r.processed_date,r.match_status].forEach(v=>tr.append(el('td','',String(v))));body.append(tr)}table.append(body);const scrollArea=el('div','issued-preview-scroll');scrollArea.append(table);node.append(scrollArea);
  if(result.total_rows>result.rows.length)node.append(el('p','',`미리보기는 처음 ${result.rows.length}건만 표시합니다.`));
 }catch(e){toast(e.message,true)}finally{btn.disabled=false}
};
$('#issued-apply-btn').onclick=async()=>{
 if(!issuedToken)return;
 if(!confirm('선택 청구월의 전 계열사 발행 원장을 교체하고 매칭된 법인을 완료 처리할까요? 이전 파일은 이력으로 보존됩니다.'))return;
 const btn=$('#issued-apply-btn');btn.disabled=true;
 try{const d=await post('/api/issued-apply',{token:issuedToken});toast(d.same?`동일 파일 재매칭 완료 / 완료 법인 ${d.completed_entities}개`:`실제 발행 ${d.saved}행 저장 / 완료 처리 ${d.completed_entities}개 법인`);if(d.fx_sync?.saved_dates?.length)toast(`발행일 하나은행 환율 저장: ${d.fx_sync.saved_dates.join(', ')}`);if(Object.keys(d.fx_sync?.failed_dates||{}).length)toast('환율 자동조회 실패: '+Object.entries(d.fx_sync.failed_dates).map(([day,error])=>`${day}: ${error}`).join(' / '),true);issuedToken=null;$('#issued-preview').classList.add('hidden');await loadTracker()}catch(e){toast(e.message,true);btn.disabled=false}
};


// v2.39: Monthly stays a dedicated tab. Other Excel imports open in the active page's modal.
(function setupExcelImportDialogs(){
  const pairs=[['issued-open-modal','issued-upload-modal'],['entity-open-modal','entity-upload-modal']];
  let activeDialog=null;
  function closeDialog(dialog){
    if(!dialog)return;
    dialog.classList.add('hidden');
    document.body.classList.remove('upload-dialog-open');
    activeDialog=null;
  }
  pairs.forEach(([buttonId,dialogId])=>{
    const button=document.getElementById(buttonId),dialog=document.getElementById(dialogId);
    if(!button||!dialog)return;
    const close=dialog.querySelector('.upload-dialog-close');
    button.addEventListener('click',()=>{
      if(activeDialog && activeDialog!==dialog)closeDialog(activeDialog);
      dialog.classList.remove('hidden');document.body.classList.add('upload-dialog-open');
      activeDialog=dialog;close?.focus();
    });
    close?.addEventListener('click',()=>closeDialog(dialog));
    dialog.addEventListener('click',event=>{if(event.target===dialog)closeDialog(dialog)});
  });
  document.addEventListener('keydown',event=>{
    if(event.key==='Escape' && activeDialog && !activeDialog.classList.contains('hidden')){
      event.preventDefault();closeDialog(activeDialog);
    }
  });
})();


// Settings navigation and appearance (browser-local preferences).
const settingsToggle=$('#settings-nav-toggle'),settingsNav=$('#settings-subnav');
function showSettingsMenu(open){settingsNav.classList.toggle('hidden',!open);settingsToggle.setAttribute('aria-expanded',String(open));try{localStorage.setItem('pmo.settingsExpanded',open?'1':'0')}catch(_){}}
let settingsExpanded=false;try{settingsExpanded=localStorage.getItem('pmo.settingsExpanded')==='1'}catch(_){}
showSettingsMenu(settingsExpanded||['entity-settings','app-settings','history'].includes(state.tab));
settingsToggle.onclick=()=>{
  if(document.body.classList.contains('sidebar-collapsed'))setSidebarCollapsed(false);
  showSettingsMenu(true);
  goto('app-settings');
};
$$('#settings-subnav .nav').forEach(btn=>btn.addEventListener('click',()=>showSettingsMenu(true)));
const themeChoice=$('#ui-theme');const sysDark=window.matchMedia?.('(prefers-color-scheme: dark)');
function setTheme(next){const effective=next==='system'?(sysDark?.matches?'dark':'light'):next;document.documentElement.dataset.theme=effective;themeChoice.value=next;try{localStorage.setItem('pmo.theme',next)}catch(_){}}
let savedTheme='light';try{savedTheme=localStorage.getItem('pmo.theme')||'light'}catch(_){}
setTheme(['light','dark','system'].includes(savedTheme)?savedTheme:'light');
themeChoice.onchange=()=>setTheme(themeChoice.value);
sysDark?.addEventListener?.('change',()=>{if(themeChoice.value==='system')setTheme('system')});

// Quarterly statement export: the consolidated file is processed on this PC.
$('#stmt-month').value=localISO(now).slice(0,7);
let statementEntities=[],statementConfigs={},statementSources={},statementSelected=new Set(),statementEntityClient='',statementLoadState='idle',statementLoadError='',statementSourceError='';
let statementFx={},statementRateStatus=[],statementFxClient='',statementFxBusy=false;
function renderStatementEntities(){
 const list=$('#stmt-entity-list'),q=$('#stmt-entity-search').value.trim().toLocaleLowerCase();
 list.replaceChildren();let shown=0;
 for(const r of statementEntities){
  // Companies in one shared file are one item under its main company.
  const bundle=statementSources[r.company_code]?.bundle||[r.company_code];
  if(bundle[0]!==r.company_code&&statementEntities.some(x=>x.company_code===bundle[0]))continue;
  if(q&&!`${bundle.join(' ')} ${r.company_name||''}`.toLocaleLowerCase().includes(q))continue;
  shown++;const label=el('label','stmt-entity-option'),check=el('input');
  check.type='checkbox';check.checked=statementSelected.has(r.company_code);
  check.onchange=()=>{
   if(check.checked)statementSelected.add(r.company_code);else statementSelected.delete(r.company_code);
   const currency=statementConfigs[r.company_code]?.currency;
   if(check.checked&&statementSelected.size===1&&currency)$('#stmt-manual-currency').value=currency;
   renderStatementFx();syncManualFx();$('#stmt-selected-count').textContent=`${statementSelected.size}개 선택`;
   if(check.checked&&!statementFxBusy)fetchStatementFx(false)
  };
  const source=statementSources[r.company_code],currency=statementConfigs[r.company_code]?.currency;
  const status=source?(source.count===1?'원본 있음':source.count?'원본 중복 '+source.count+'건':source.reason?'만들 수 없음':'원본 없음'):(statementSourceError?'원본 조회 실패':statementPeriods().length?'원본 확인 중':'분기 청구월 선택 필요');
  if(source?.files?.length)label.title=source.files.join('\n');
  const name=el('span','stmt-entity-name',r.company_name||r.company_code);
  if(r.company_name&&r.company_name!==r.company_code)name.append(el('small','',r.company_code));
  if(bundle.length>1)name.append(el('small','','합산: '+bundle.join(', ')));
  if(source?.reason)name.append(el('div','stmt-reason',source.reason));
  label.append(check,name,el('span','chip '+(currency?'':'changed'),currency||'통화 미등록'),el('span','chip '+(source?.count===1?'same':'changed'),status));list.append(label);
 }
 if(!shown){
  const message=statementLoadState==='loading'?'Monthly 법인 조회 중...':
   statementLoadState==='error'?'법인 조회 실패: '+statementLoadError:
   statementLoadState!=='ready'?'법인 조회 준비 중...':
   statementEntities.length?'검색 결과가 없습니다.':'Monthly에 등록된 법인이 없습니다.';
  list.append(el('div','empty-state',message));
 }
 $('#stmt-selected-count').textContent=`${statementSelected.size}개 선택`;
}
async function loadStatementEntities(){
 try{
  const client=$('#stmt-client').value,month=$('#stmt-month').value;
  statementLoadState='loading';statementLoadError='';renderStatementEntities();
  const sourcesPromise=statementPeriods().length?api('/api/statement-sources?'+new URLSearchParams({client,month})):Promise.resolve(null);
  const [entitiesResult,configResult,sourcesResult]=await Promise.allSettled([api('/api/entity-list?'+new URLSearchParams({client})),api('/api/sales-config?'+new URLSearchParams({client})),sourcesPromise]);
  if($('#stmt-client').value!==client||$('#stmt-month').value!==month)return;
  if(statementEntityClient!==client){statementSelected.clear();if(statementEntityClient){statementFx={};statementFxClient=''}statementEntityClient=client;$('#stmt-entity-search').value=''}
  if(entitiesResult.status==='rejected'){
   statementLoadState='error';statementLoadError=entitiesResult.reason?.message||'서버 응답 오류';
   statementEntities=[];renderStatementEntities();return;
  }
  const entities=entitiesResult.value,config=configResult.status==='fulfilled'?configResult.value:null;
  const sources=sourcesResult.status==='fulfilled'?sourcesResult.value:null;
  statementLoadState='ready';statementEntities=entities.rows||[];
  statementConfigs=Object.fromEntries((config?.rows||[]).map(r=>[r.company_code,r]));statementSources=sources?.by_code||{};
  statementSourceError=sourcesResult.status==='rejected'?(sourcesResult.reason?.message||'서버 오류'):'';
  $('#stmt-source-status').textContent=sources?`원본 (${sources.source_month}): ${sources.directory} / 저장 (${month}): ${sources.output_directory}`:
   sourcesResult.status==='rejected'?'원본 폴더 조회 실패: '+(sourcesResult.reason?.message||'서버 오류'):'분기 청구월을 선택하세요.';
  if(configResult.status==='rejected')toast('법인 설정 조회 실패: '+(configResult.reason?.message||'서버 오류'),true);
  for(const code of statementSelected)if(!statementEntities.some(r=>r.company_code===code))statementSelected.delete(code);
  // Selecting a company of a shared file means selecting the whole file.
  for(const code of [...statementSelected]){const head=statementSources[code]?.bundle?.[0];if(head&&head!==code){statementSelected.delete(code);statementSelected.add(head)}}
  renderStatementEntities();renderStatementFx();
 }catch(e){statementLoadState='error';statementLoadError=e.message;renderStatementEntities();toast(e.message,true)}
}
$('#stmt-entity-search').addEventListener('input',renderStatementEntities);
function statementSelectionChanged(){
 const currencies=statementCurrencies();if(currencies.length&&!currencies.includes($('#stmt-manual-currency').value))$('#stmt-manual-currency').value=currencies[0];
 renderStatementEntities();renderStatementFx();syncManualFx();
 if(statementSelected.size&&!statementFxBusy)fetchStatementFx(false);
}
$('#stmt-select-ready').onclick=()=>{
 // Only companies shown by the search, with one source file and a currency.
 const q=$('#stmt-entity-search').value.trim().toLocaleLowerCase();
 const ready=statementEntities.filter(r=>(!q||`${r.company_code} ${r.company_name||''}`.toLocaleLowerCase().includes(q))&&statementSources[r.company_code]?.count===1&&statementSources[r.company_code].bundle[0]===r.company_code&&statementConfigs[r.company_code]?.currency);
 if(!ready.length)return toast('원본 1개와 통화가 모두 있는 법인이 없습니다.',true);
 ready.forEach(r=>statementSelected.add(r.company_code));statementSelectionChanged();
};
$('#stmt-select-none').onclick=()=>{statementSelected.clear();statementSelectionChanged()};
$('#stmt-client').addEventListener('change',()=>{
 statementSelected.clear();statementEntities=[];statementConfigs={};statementSources={};statementFx={};statementFxClient='';statementEntityClient='';statementLoadState='loading';statementSourceError='';
 $('#stmt-entity-search').value='';$('#stmt-fx-status').textContent='';
 renderStatementEntities();renderStatementFx();syncManualFx();loadStatementEntities();loadStatementStatus();
});
function statementPeriods(){
 const [year,month]=($('#stmt-month').value||'').split('-').map(Number);
 if(!year||![3,6,9,12].includes(month))return [];
 return [3,2,1].map(offset=>{const d=new Date(year,month-1-offset,1);return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`});
}
// The list is sent as a plain file and indexed once; saving only refers to it.
let statementUsers=null;
function uploadStatementUsers(){
 const file=$('#stmt-user-file').files[0],month=$('#stmt-month').value,box=$('#stmt-user-files');
 if(!file)return Promise.reject(Error('사용자 목록 파일을 선택하세요.'));
 if(file.size>500*1024*1024)return Promise.reject(Error('사용자 목록 파일은 500MB 이하여야 합니다.'));
 if(statementUsers?.file===file&&statementUsers.month===month)return statementUsers.ready;
 const job={file,month};statementUsers=job;
 box.textContent=`사용자 목록 읽는 중... (${(file.size/1048576).toFixed(1)}MB, 큰 파일은 몇 분 걸릴 수 있습니다)`;
 job.ready=api('/api/statement-users?'+new URLSearchParams({month}),{method:'POST',headers:{'Content-Type':'application/octet-stream'},body:file}).then(result=>{
  if(statementUsers===job)box.textContent=`법인 ${result.companies}개 · `+Object.entries(result.periods).map(([k,v])=>`${k} ${v.toLocaleString()}명`).join(' / ');
  return result.token;
 }).catch(e=>{if(statementUsers===job){statementUsers=null;box.textContent='읽지 못했습니다: '+e.message}throw e});
 return job.ready;
}
$('#stmt-user-file').addEventListener('change',()=>{
 statementUsers=null;statementFiles();
 if($('#stmt-user-file').files[0]&&statementPeriods().length)uploadStatementUsers().catch(e=>toast(e.message,true));
});
function statementFiles(){
 const periods=statementPeriods();
 if(!statementUsers)$('#stmt-user-files').textContent=periods.length?'필요 사용월: '+periods.join(' / '):'청구월을 3·6·9·12월 중 선택하세요.';
}
$('#stmt-month').onchange=()=>{
 statementSources={};statementSourceError='';statementUsers=null;renderStatementEntities();statementFiles();if($('#stmt-user-file').files[0])$('#stmt-user-files').textContent+=' · 저장할 때 파일을 다시 읽습니다';loadStatementStatus();loadStatementEntities();
 $('#stmt-saved-list').replaceChildren();$('#stmt-status').textContent='';
};statementFiles();
async function loadStatementStatus(){
 const client=$('#stmt-client').value,month=$('#stmt-month').value,box=$('#stmt-rate-status');
 if(!statementPeriods().length){box.textContent='분기 청구월을 선택하세요.';$('#stmt-monthly-upload').classList.add('hidden');return}
 try{
  const result=await api('/api/statement-status?'+new URLSearchParams({client,month}));
  if(client!==$('#stmt-client').value||month!==$('#stmt-month').value)return;
  statementRateStatus=result.periods;
  const needMonthly=statementRateStatus.filter(x=>!x.monthly_registered);
  const needRates=statementRateStatus.filter(x=>x.monthly_registered&&x.missing_rates.length);
  const notes=[];
  if(needMonthly.length)notes.push('Monthly 등록 필요: '+needMonthly.map(x=>x.period).join(', '));
  if(needRates.length)notes.push('단가표 등록 필요: '+needRates.map(x=>x.period+(x.reason?' ('+x.reason+')':'')).join(', '));
  box.textContent=notes.join(' / ')||'선택 분기의 Monthly와 단가표가 등록되어 있습니다.';
  $('#stmt-monthly-upload').classList.toggle('hidden',!needRates.length);
 }catch(e){box.textContent=e.message;$('#stmt-monthly-upload').classList.add('hidden')}
}
async function file64(file){
 if(!file)throw Error('파일을 선택하세요.');
 if(file.size>20*1024*1024)throw Error('파일당 20MB 이하만 가능합니다.');
 const bytes=new Uint8Array(await file.arrayBuffer());let s='';
 for(let i=0;i<bytes.length;i+=8192)s+=String.fromCharCode(...bytes.subarray(i,i+8192));
 return btoa(s);
}
$('#stmt-rates-save').onclick=async()=>{
 const btn=$('#stmt-rates-save');btn.disabled=true;
 try{const periods=statementRateStatus.filter(x=>x.monthly_registered&&x.missing_rates.length).map(x=>x.period.replace('.','-'));if(!periods.length)throw Error('등록할 누락 단가표가 없습니다.');
  const data=await file64($('#stmt-monthly').files[0]);
  const result=await post('/api/statement-rates',{client:$('#stmt-client').value,periods,data});
  await loadStatementStatus();
  toast('단가표 등록 완료');
 }catch(e){toast(e.message,true)}finally{btn.disabled=false}
};
function statementCurrencies(){
 return [...new Set([...statementSelected].map(code=>statementConfigs[code]?.currency).filter(Boolean))].sort();
}
function syncManualFx(){
 const cur=$('#stmt-manual-currency').value;
 $('#stmt-manual-fx').value=statementFx[cur]??(cur==='KRW'?'1':'');
 $('#stmt-manual-fx').placeholder=cur==='JPY'?'100엔당 환율 입력':'환율 입력';
}
$('#stmt-manual-currency').addEventListener('change',syncManualFx);
$('#stmt-manual-fx').addEventListener('input',()=>{
 const cur=$('#stmt-manual-currency').value;
 statementFx[cur]=$('#stmt-manual-fx').value;renderStatementFx();
});
function renderStatementFx(){
 const box=$('#stmt-fx-fields');box.replaceChildren();
 for(const currency of statementCurrencies()){
  const label=el('label','field',currency+(currency==='JPY'?' (100엔당)':'')+' 최초고시 환율');
  const input=el('input');input.type='number';input.min='0';input.step='any';input.placeholder='조회 실패 시 직접 입력';
  input.value=statementFx[currency]??(currency==='KRW'?'1':'');
  input.addEventListener('input',()=>{statementFx[currency]=input.value;if($('#stmt-manual-currency').value===currency)syncManualFx()});label.append(input);box.append(label);
 }
 const unconfigured=[...statementSelected].filter(code=>!statementConfigs[code]?.currency);
 if(unconfigured.length)box.append(el('span','warning','법인 설정에서 통화 등록 필요: '+unconfigured.join(', ')));
}
async function fetchStatementFx(force){
 const client=$('#stmt-client').value;
 if(statementFxBusy)return;
 if(!force&&statementFxClient===client)return;
 statementFxBusy=true;const btn=$('#stmt-fx-fetch');btn.disabled=true;
 try{
  const result=await post('/api/statement-hana',{client});
  if(client!==$('#stmt-client').value)return;
  for(const [cur,value] of Object.entries(result.rates||{}))if(force||!statementFx[cur])statementFx[cur]=value;
  statementFxClient=client;renderStatementFx();syncManualFx();
  $('#stmt-fx-status').textContent=result.rate_date+' 기준 · '+(result.error?'일부 조회 실패: '+result.error+' · 미등록 환율은 직접 입력':'기존 등록 환율 또는 하나은행 최초고시 환율');
 }catch(e){if(client===$('#stmt-client').value)$('#stmt-fx-status').textContent='환율 조회 실패: '+e.message+' · 직접 입력해 주세요.'}
 finally{statementFxBusy=false;btn.disabled=false;if(client!==$('#stmt-client').value&&statementSelected.size)fetchStatementFx(false)}
}
$('#stmt-fx-fetch').onclick=()=>fetchStatementFx(true);
async function openStatementFolder(kind){try{const result=await post('/api/statement-open-sources',{bill_month:$('#stmt-month').value,kind});if(!result.opened)toast('폴더 경로: '+result.directory)}catch(e){toast(e.message,true)}}
$('#stmt-open-sources').onclick=()=>openStatementFolder('source');
$('#stmt-open-output').onclick=()=>openStatementFolder('output');
$('#stmt-refresh-sources').onclick=()=>loadStatementEntities();
$('#stmt-next').onclick=()=>{
 // Carry the selected quarter over to the sales upload page.
 const [year,month]=($('#stmt-month').value||'').split('-').map(Number);
 if(year&&statementPeriods().length){$('#sales-year').value=String(year);$('#sales-cycle').value='quarter';salesTerms();$('#sales-term').value=String(month/3)}
 goto('sales-export');
};
function renderStatementResult(result){
 const failed=[];
 if(result.failures.length){
  const list=el('ul');result.failures.forEach(x=>{const li=el('li');li.append(el('strong','',x.code),document.createTextNode(' '+x.error));list.append(li)});
  const box=el('div','warning stmt-failures');box.append(el('p','',`저장하지 못한 법인 ${result.failures.length}개 (선택된 상태로 남겨두었습니다)`),list);failed.push(box);
 }
 if(!result.items.length)return $('#stmt-saved-list').replaceChildren(...failed);
 const box=$('#stmt-saved-list'),wrap=el('div','table-wrap'),table=el('table','stmt-result'),head=el('tr'),body=el('tbody');
 ['법인','저장 파일','사용자 목록','확인할 점'].forEach(x=>head.append(el('th','',x)));
 for(const item of result.items){
  const row=el('tr'),notes=el('td'),users=el('td');
  item.units.forEach(x=>users.append(el('div','',`${item.units.length>1?x.code+' · ':''}${x.user_sheet} 시트: 기존 ${x.removed_rows}행 삭제 → 신규 ${x.written_rows}행`)));
  if(item.notes.length){const list=el('ul');item.notes.forEach(x=>list.append(el('li','',x)));notes.append(list)}else notes.textContent='없음';
  row.append(el('td','',item.code),el('td','',item.file),users,notes);body.append(row);
 }
 const thead=el('thead');thead.append(head);table.append(thead,body);wrap.append(table);
 box.replaceChildren(...failed,el('p','subtext','저장 폴더: '+result.output_directory),wrap,el('p','subtext','Excel에서 편집 사용을 눌러 재계산한 뒤 금액을 확인하세요.'));
}
$('#stmt-create').onclick=async()=>{
 const btn=$('#stmt-create');btn.disabled=true;$('#stmt-status').textContent='생성 중...';$('#stmt-saved-list').replaceChildren();
 try{
  if(statementPeriods().length!==3)throw Error('분기 청구월을 선택하세요.');
  const client=$('#stmt-client').value,month=$('#stmt-month').value;
  const codes=[...statementSelected];if(!codes.length)throw Error('청구할 법인을 선택하세요.');
  const missing=codes.filter(code=>!statementConfigs[code]?.currency);
  if(missing.length)throw Error('법인 설정에 통화를 등록하세요: '+missing.join(', '));
  for(const cur of statementCurrencies())if(!(Number(statementFx[cur]??(cur==='KRW'?'1':''))>0))throw Error(cur+' 환율을 입력하세요.');
  $('#stmt-status').textContent='사용자 목록 읽는 중...';
  const token=await uploadStatementUsers();
  if(client!==$('#stmt-client').value||month!==$('#stmt-month').value||codes.length!==statementSelected.size||codes.some(code=>!statementSelected.has(code)))throw Error('파일을 읽는 동안 선택 항목이 변경되었습니다. 다시 시도하세요.');
  // One request per company: progress is visible and a failure stays local.
  const rates={...statementFx,KRW:'1'},total={items:[],failures:[],output_directory:''};
  for(const [i,code] of codes.entries()){
   $('#stmt-status').textContent=`청구서 만드는 중 ${i+1} / ${codes.length} (${code})`;
   try{
    const result=await post('/api/statement-generate',{client,bill_month:month,codes:[code],selected:codes,rates,user_token:token});
    total.output_directory=result.output_directory;total.items.push(...result.items);total.failures.push(...result.failures);
   }catch(e){
    // Failures of a single company come back as data; this one affects them all.
    statementUsers=null;  // Send the file again on the next attempt.
    codes.slice(i).forEach(x=>total.failures.push({code:x,error:e.message}));break;
   }
  }
  $('#stmt-status').textContent=`${total.items.length}개 저장 완료`+(total.failures.length?` · ${total.failures.length}개 실패`:'');
  renderStatementResult(total);
  if(client===$('#stmt-client').value){total.items.forEach(x=>statementSelected.delete(x.code));renderStatementEntities();renderStatementFx()}
 }catch(e){$('#stmt-status').textContent='저장하지 못했습니다';$('#stmt-saved-list').replaceChildren(el('div','warning',e.message));toast(e.message,true)}finally{btn.disabled=false}
};
renderStatementFx();syncManualFx();goto(initialMenu);
