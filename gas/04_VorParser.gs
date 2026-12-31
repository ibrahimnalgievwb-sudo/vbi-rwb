/* ══════════ 04_VorParser ══════════ */
const VOR={
ids:function(a){const ids=[];
if(a.vorSheetId)ids.push(a.vorSheetId);
const extra=prop_('VOR_BOOKS_JSON','');
if(extra){try{JSON.parse(extra).forEach(d=>{if(!d||!d.id)return;
if(a.role==='DEV_ROOT'||(d.match&&hits_(scopeName_(a),d.match))){if(ids.indexOf(d.id)<0)ids.push(d.id)}})}catch(e){}}
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.FORMS);
if(sh&&sh.getLastRow()>=2)sh.getRange(2,1,sh.getLastRow()-1,7).getDisplayValues().forEach(r=>{
if((String(r[4]||'').trim()||'Активна')!=='Активна')return;
if(!inScope_(String(r[0]||'').trim(),a))return;
const id=String(r[1]||'').trim();if(id&&ids.indexOf(id)<0)ids.push(id)});
return ids},
assertRead:function(a,id){
if(!(a&&a.valid&&(a.role==='DEV_ROOT'||a.role==='CONTRACTOR'||a.permissions.can_view_reports||a.permissions.can_load_vor||a.permissions.can_submit_weekly)))
throw new Error('Недостаточно прав для просмотра ВОР.');
if(this.ids(a).indexOf(String(id||''))===-1)throw new Error('Книга ВОР недоступна.')},
assert:function(a,id){
if(a.role!=='CONTRACTOR'&&a.role!=='DEV_ROOT'&&!a.permissions.can_submit_weekly)
throw new Error('Недостаточно прав для изменения ВОР.');
if(this.ids(a).indexOf(String(id||''))===-1)throw new Error('Книга ВОР недоступна.')},
assertFormBinding_:function(a,spreadsheetId,sheetName){
const id=String(spreadsheetId||'').trim(),sn=String(sheetName||'').trim();
if(!sn)throw new Error('Не указан лист ВОР.');
if(!scoped_(a.role))return;
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.FORMS);
if(!sh||sh.getLastRow()<2)throw new Error('Нет активной привязки листа ВОР к подрядчику.');
const rows=sh.getRange(2,1,sh.getLastRow()-1,7).getDisplayValues();
const ok=rows.some(r=>{
const status=String(r[4]||'').trim()||'Активна';
return status==='Активна'&&String(r[1]||'').trim()===id&&String(r[2]||'').trim()===sn&&inScope_(String(r[0]||'').trim(),a)});
if(!ok)throw new Error('Лист ВОР «'+sn+'» не привязан к вашему подрядчику или отключён.')},
books:function(a){const ckk='vb_'+dataVer_()+'_'+authVer_()+'_'+md5_(norm_(scopeName_(a))+'|'+a.role+'|'+(a.vorSheetId||'')).slice(0,14),
cache=CacheService.getScriptCache(),hit=cache.get(ckk);
if(hit){try{return JSON.parse(hit)}catch(e){}}
const ids=this.ids(a),out=[],named={};
const fs=DAL.ss().getSheetByName(CONFIG.SHEETS.FORMS);
if(fs&&fs.getLastRow()>=2)fs.getRange(2,1,fs.getLastRow()-1,7).getDisplayValues().forEach(r=>{
if((String(r[4]||'').trim()||'Активна')!=='Активна')return;
if(!inScope_(String(r[0]||'').trim(),a))return;
const id=String(r[1]||'').trim(),sn=String(r[2]||'').trim();if(!id||!sn)return;
if(!named[id])named[id]=[];if(named[id].indexOf(sn)<0)named[id].push(sn)});
ids.forEach(id=>{try{const ext=SpreadsheetApp.openById(id);
let sheets=ext.getSheets().map(s=>s.getName()).filter(n=>!CONFIG.SYSTEM.some(x=>n.indexOf(x)===0));
if(named[id])sheets=sheets.filter(n=>named[id].indexOf(n)>=0);
out.push({spreadsheetId:id,bookTitle:ext.getName(),label:ext.getName(),sheets:sheets})}
catch(e){out.push({spreadsheetId:id,bookTitle:'Книга недоступна',label:'Книга недоступна',sheets:[],
error:'Нет доступа к книге ВОР: '+e.message})}});
try{cache.put(ckk,JSON.stringify(out),120)}catch(e){}
return out},
detect:function(dv){let hr=-1,tr=-1,wr=-1;
for(let i=0;i<dv.length;i++){const line=dv[i].map(x=>String(x||'').trim());
if(hr<0&&line.some(x=>/^факт$/i.test(x))&&line.some(x=>/виды работ|наименование/i.test(x)))hr=i+1;
if(tr<0&&line.some(x=>/итого по смете/i.test(x)))tr=i+1;
if(wr<0&&line.some(x=>/^неделя$/i.test(x)))wr=i+1}
if(hr<0)hr=3;
const h1=dv[hr-1]||[],h2=dv[hr]||[],map={};let group='';
const n=Math.max(h1.length,h2.length);
for(let c=0;c<n;c++){const t1=String(h1[c]||'').trim(),t2=String(h2[c]||'').trim(),t=(t1+' '+t2).toLowerCase();
if(/^№/.test(t1)){map.num=c+1;group=''}
else if(/виды работ|наименование/i.test(t1)){map.name=c+1;group=''}
else if(/дата начала/i.test(t)){map.start=c+1;group=''}
else if(/дата (конца|окончания)/i.test(t)){map.end=c+1;group=''}
else if(/ед\.?\s*изм/i.test(t)){map.unit=c+1;group=''}
else if(/^проект$/i.test(t1)){map.project=c+1;group=''}
else if(/^факт$/i.test(t1)){map.fact=c+1;group=''}
else if(/материал/i.test(t1))group='mat';
else if(/^работы$/i.test(t1))group='work';
else if(/всего/i.test(t1)){group='';if(/факту/i.test(t))map.factTotal=c+1;else if(/проекту/i.test(t))map.projTotal=c+1}
else if(/%/.test(t1)){map.pct=c+1;group=''}
else if(/примечан/i.test(t1)){map.note=c+1;group=''}
if(group==='mat'){if(/цена/i.test(t2))map.matPrice=c+1;else if(/итого/i.test(t2))map.matTotal=c+1}
if(group==='work'){if(/цена/i.test(t2))map.workPrice=c+1;else if(/итого/i.test(t2))map.workTotal=c+1}}
const def={num:1,name:2,start:3,end:4,unit:5,project:6,fact:7,matPrice:8,matTotal:9,workPrice:10,
workTotal:11,factTotal:12,projTotal:13,pct:14,note:15};
Object.keys(def).forEach(k=>{if(!map[k])map[k]=def[k]});
const sub=dv[hr]||[];
return{headerRow:hr,totalRow:tr,weekRow:wr,
dataStart:sub.some(x=>/цена за ед/i.test(String(x||'')))?hr+2:hr+1,map:map,
period:String((dv[0]||[])[0]||'').trim()}},
deviation:function(note,project,unit){const s=String(note||'');if(!s)return null;
const over=s.match(/(?:превышени[ея]|превышен\w*)\D{0,20}([\d.,]+)/i),
under=s.match(/(?:снижени[ея]|уменьшени[ея]|снижен\w*)\D{0,20}([\d.,]+)/i),
fact=s.match(/фактически\s+выполнено\D{0,10}([\d.,]+)/i);
if(over)return{type:'over',delta:num_(over[1]),fact:fact?num_(fact[1]):null,project:project,unit:unit,note:s};
if(under)return{type:'under',delta:num_(under[1]),fact:fact?num_(fact[1]):null,project:project,unit:unit,note:s};
return null},
load:function(a,p){p=p||{};this.assertRead(a,p.spreadsheetId);
this.assertFormBinding_(a,p.spreadsheetId,p.sheetName);
const key='v97_'+md5_(String(p.spreadsheetId)+'|'+String(p.sheetName)).slice(0,22);
if(!p.nocache){const hit=cGet_(key);if(hit){try{return JSON.parse(hit)}catch(e){}}}
const sh=SpreadsheetApp.openById(p.spreadsheetId).getSheetByName(p.sheetName);
if(!sh)throw new Error('Лист «'+p.sheetName+'» не найден в книге ВОР.');
const lr=sh.getLastRow(),lc=Math.max(sh.getLastColumn(),15),rng=sh.getRange(1,1,lr,lc),
dv=rng.getDisplayValues(),rv=rng.getValues(),fm=rng.getFormulas();
const meta=this.detect(dv),M=meta.map,
gD=(r,c)=>String((dv[r-1]||[])[c-1]||'').trim(),gV=(r,c)=>Number((rv[r-1]||[])[c-1])||0;
const items=[];
if(meta.totalRow>0)for(let r=meta.dataStart;r<meta.totalRow;r++){const name=gD(r,M.name);if(!name)continue;
items.push({rowNumber:r,num:gD(r,M.num),name:name,workName:name,start:gD(r,M.start),end:gD(r,M.end),
startDate:gD(r,M.start),endDate:gD(r,M.end),unit:gD(r,M.unit),project:gV(r,M.project),projectStr:gD(r,M.project),
fact:gV(r,M.fact),matPrice:gV(r,M.matPrice),workPrice:gV(r,M.workPrice),
matTotalStr:gD(r,M.matTotal),workTotalStr:gD(r,M.workTotal),factTotalStr:gD(r,M.factTotal),
projTotalStr:gD(r,M.projTotal),projTotal:gV(r,M.projTotal),pctStr:gD(r,M.pct),note:gD(r,M.note),
remaining:Math.max(0,gV(r,M.project)-gV(r,M.fact)),
factLocked:!!fm[r-1][M.fact-1],noteLocked:!!fm[r-1][M.note-1],
deviation:this.deviation(gD(r,M.note),gV(r,M.project),gD(r,M.unit))})}
const T=meta.totalRow>0?{rowNumber:meta.totalRow,matTotal:gD(meta.totalRow,M.matTotal),
workTotal:gD(meta.totalRow,M.workTotal),factTotal:gD(meta.totalRow,M.factTotal),
projTotal:gD(meta.totalRow,M.projTotal),factTotalNum:gV(meta.totalRow,M.factTotal),
projTotalNum:gV(meta.totalRow,M.projTotal),pct:gD(meta.totalRow,M.pct)}:null;
const weeks=[];
if(meta.weekRow>0)for(let r=meta.weekRow+1;r<=lr;r++){const d=gD(r,1);if(!d)break;
weeks.push({rowNumber:r,date:d,pct:gD(r,2),diff:gD(r,3),fin:gD(r,4),finPct:gD(r,4)})}
const res={spreadsheetId:p.spreadsheetId,sheetName:p.sheetName,period:meta.period,hasWeekBlock:meta.weekRow>0,
items:items,totals:T,weeks:weeks,weeklyHistory:weeks,stale:this.stale(p.sheetName,items),
weekReminder:this.reminder(weeks),version:md5_(JSON.stringify(rv))};
cPut_(key,JSON.stringify(res),120);
return res},
stale:function(sheetName,items){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.DEV);
if(!sh||sh.getLastRow()<2)return[];
const rows=sh.getRange(2,1,sh.getLastRow()-1,10).getDisplayValues(),out=[];
items.forEach(it=>{const hist=rows.filter(r=>r[0]===sheetName&&String(r[1])===String(it.rowNumber));
if(!hist.length)return;
let last=null;hist.forEach(r=>{const d=ruDate_(r[8]);if(d&&(!last||d>last))last=d});
if(last){const days=Math.round((ruDate_(today_())-last)/864e5);
if(days>CONFIG.STALE)out.push({rowNumber:it.rowNumber,days:days})}});
return out},
reminder:function(weeks){const t=ruDate_(today_()),dow=t.getDay()||7;
if(dow>2)return{show:false};
const mon=new Date(t);mon.setDate(mon.getDate()-(dow-1));
const ms=Utilities.formatDate(mon,CONFIG.TZ,CONFIG.DF);
return{show:!(weeks||[]).some(w=>w.date===ms),monday:ms}},
save:function(a,p){p=p||{};this.assert(a,p.spreadsheetId);
this.assertFormBinding_(a,p.spreadsheetId,p.sheetName);
return lock_(function(){const sh=SpreadsheetApp.openById(p.spreadsheetId).getSheetByName(p.sheetName);
if(!sh)throw new Error('Лист ВОР не найден.');
const rng=sh.getRange(1,1,sh.getLastRow(),Math.max(sh.getLastColumn(),15)),
vals=rng.getValues(),forms=rng.getFormulas(),disp=rng.getDisplayValues();
const meta=VOR.detect(disp),M=meta.map;
if(meta.totalRow<0)throw new Error('В листе не найдена строка «ИТОГО ПО СМЕТЕ».');
const ups=Array.isArray(p.updates)?p.updates:[];
if(ups.length>500)throw new Error('Слишком много строк в одном сохранении.');
const eq=(x,y)=>Math.abs(x-y)<1e-9,seen={},ops=[],conflicts=[],skipped=[],devs=[];
ups.forEach(u=>{const r=parseInt(u.rowNumber,10);
if(!r||r<meta.dataStart||r>=meta.totalRow||seen[r])
throw new Error('Некорректная или повторяющаяся строка ВОР: '+u.rowNumber);
seen[r]=1;
const name=String(vals[r-1][M.name-1]||'').trim();
if(!name)throw new Error('Редактировать можно только строки работ.');
const project=Number(vals[r-1][M.project-1])||0,unit=String(vals[r-1][M.unit-1]||'').trim();
const rawFact=u.fact!==undefined?u.fact:u.factQty;
if(rawFact!==undefined){let mine=Number(String(rawFact).replace(/\s/g,'').replace(',','.'));
if(!isFinite(mine)||mine<0)throw new Error('Факт должен быть неотрицательным числом (строка '+r+').');
let noteAdd='';
if(mine>project+1e-9){const delta=Math.round((mine-project)*10000)/10000;
const factRound=Math.round(mine*10000)/10000;
noteAdd='Фактически выполнено '+factRound+', объем превышен на '+delta+' '+unit+'.';mine=project;
devs.push({sheet:p.sheetName,rowNumber:r,name:name,type:'over',project:project,fact:factRound,delta:delta,unit:unit})}
const now=Number(vals[r-1][M.fact-1])||0,bRaw=u.baseFact!==undefined?u.baseFact:u.baseFactQty;
const hasB=bRaw!==undefined&&bRaw!==null&&bRaw!=='',base=hasB?Number(String(bRaw).replace(/\s/g,'').replace(',','.')):null;
if((base===null||!eq(mine,base))&&!eq(mine,now)){
if(base!==null&&!eq(now,base)&&!privileged_(a))
conflicts.push({rowNumber:r,name:name,field:'fact',base:base,now:now,mine:mine});
else if(forms[r-1][M.fact-1])skipped.push({rowNumber:r,name:name,field:'fact'});
else ops.push({r:r,c:M.fact,v:mine})}
if(noteAdd){const curNote=String(vals[r-1][M.note-1]==null?'':vals[r-1][M.note-1]).trim();
if(curNote.indexOf(noteAdd)<0&&!forms[r-1][M.note-1])
ops.push({r:r,c:M.note,v:guard_(clean_(curNote?curNote+' '+noteAdd:noteAdd,900))})}}
if(u.note!==undefined){const mine=clean_(u.note||'',900),
now=String(vals[r-1][M.note-1]==null?'':vals[r-1][M.note-1]).trim();
const base=(u.baseNote===undefined||u.baseNote===null)?null:String(u.baseNote).trim();
if((base===null||mine!==base)&&mine!==now){
if(base!==null&&now!==base&&!privileged_(a))
conflicts.push({rowNumber:r,name:name,field:'note',base:base,now:now,mine:mine});
else if(forms[r-1][M.note-1])skipped.push({rowNumber:r,name:name,field:'note'});
else ops.push({r:r,c:M.note,v:guard_(mine)})}
const dv=VOR.deviation(mine,project,unit);
if(dv)devs.push({sheet:p.sheetName,rowNumber:r,name:name,type:dv.type,project:project,fact:dv.fact,delta:dv.delta,unit:unit})}});
ops.forEach(o=>{const cell=sh.getRange(o.r,o.c);
if(typeof o.v==='string'&&o.v!=='')cell.setNumberFormat('@');cell.setValue(o.v)});
if(devs.length||p.recordMondaySnapshot){SpreadsheetApp.flush();
if(devs.length)VOR.logDev(a,devs);
if(p.recordMondaySnapshot)VOR.snapshot(sh,meta,a)}
if(ops.length||devs.length||p.recordMondaySnapshot){SpreadsheetApp.flush();bumpData_()}
cDel_('v97_'+md5_(String(p.spreadsheetId)+'|'+String(p.sheetName)).slice(0,22));
if(ops.length)Audit.log(a,'ВОР',p.sheetName,'сохранение','', 'записано ячеек: '+ops.length+(devs.length?', отклонений: '+devs.length:''));
Log.act(a,'VOR_SAVE',p.sheetName+' / записано: '+ops.length+', конфликтов: '+conflicts.length);
const fresh=VOR.load(a,{spreadsheetId:p.spreadsheetId,sheetName:p.sheetName,nocache:true});
return{vor:fresh,form:fresh,applied:ops.length,saved:ops.length,conflicts:conflicts,skipped:skipped,deviations:devs}})},
logDev:function(a,devs){const sh=DAL.sheet(CONFIG.SHEETS.DEV,['Лист','Строка','Наименование','Тип','Проект','Факт','Отклонение','Ед.','Дата','Автор']);
const ex=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,10).getDisplayValues():[],rows=[];
devs.forEach(d=>{const tp=d.type==='out_ds'?'Вне ДС':(d.type==='over'?'Превышение':'Снижение');
const k=d.sheet+'|'+d.rowNumber+'|'+tp+'|'+d.delta;
if(ex.some(r=>r[0]+'|'+r[1]+'|'+r[3]+'|'+r[6]===k))return;
rows.push([guard_(d.sheet),d.rowNumber,guard_(d.name),tp,
d.project,d.fact,d.delta,guard_(d.unit),today_(),guard_(a.label)])});
if(rows.length){DAL.rows(sh,sh.getLastRow()+rows.length);sh.getRange(sh.getLastRow()+1,1,rows.length,10).setValues(rows)}},
deviations:function(a){
if(!a||!a.valid||(normRole_(a.role)!=='DEV_ROOT'&&normRole_(a.role)!=='DIRECTOR'))
throw new Error('Реестр отклонений доступен только руководству и разработчику.');
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.DEV);
if(!sh||sh.getLastRow()<2)return{items:[]};
const raw=sh.getRange(2,1,sh.getLastRow()-1,10).getDisplayValues();
let allowSheets=null;
if(scoped_(a.role)){allowSheets={};try{VOR.books(a).forEach(b=>(b.sheets||[]).forEach(sn=>allowSheets[norm_(sn)]=1))}catch(e){}}
return{items:raw.map((r,i)=>({rowNumber:i+2,sheet:r[0],row:r[1],name:r[2],type:r[3],project:r[4],fact:r[5],delta:r[6],unit:r[7],date:r[8],author:r[9]}))
.filter(x=>!allowSheets||allowSheets[norm_(x.sheet)]||inScope_(x.author,a))}},
snapshot:function(sh,meta,a){
if(meta.totalRow<0)throw new Error('Не найдена строка «ИТОГО ПО СМЕТЕ».');
if(meta.weekRow<0)throw new Error('На листе нет блока учёта недель (заголовок «Неделя»).');
const raw=sh.getRange(meta.totalRow,meta.map.pct).getValue(),val=typeof raw==='number'&&isFinite(raw)?raw:0;
const t=ruDate_(today_()),dow=t.getDay()||7,mon=new Date(t.getFullYear(),t.getMonth(),t.getDate()-dow+1);
const ds=Utilities.formatDate(mon,CONFIG.TZ,CONFIG.DF),start=meta.weekRow+1,mx=Math.max(sh.getLastRow(),start);
const col=sh.getRange(start,1,mx-start+1,1).getDisplayValues();
let target=start;
for(let i=0;i<col.length;i++){const d=String(col[i][0]||'').trim();
if(!d){target=start+i;break}
if(d===ds)return{already:true,date:ds};
target=start+i+1}
DAL.rows(sh,target);
const diff=target>start?'=B'+target+'-B'+(target-1):val;
sh.getRange(target,1,1,4).setValues([[ds,val,diff,val]]);
sh.getRange(target,1).setNumberFormat(CONFIG.DF).setHorizontalAlignment('center');
sh.getRange(target,2,1,3).setNumberFormat('0.00%').setHorizontalAlignment('center');
sh.getRange(target,1,1,4).setBorder(true,true,true,true,true,true,'#000000',SpreadsheetApp.BorderStyle.SOLID);
Audit.log(a,'Недельный слепок',sh.getName()+'!'+target,'создан','',ds+' / '+(val*100).toFixed(2)+'%');
return{already:false,date:ds}},
fixWeek:function(a,p){p=p||{};this.assert(a,p.spreadsheetId);
this.assertFormBinding_(a,p.spreadsheetId,p.sheetName);
return lock_(function(){const sh=SpreadsheetApp.openById(p.spreadsheetId).getSheetByName(p.sheetName);
if(!sh)throw new Error('Лист ВОР не найден.');
const meta=VOR.detect(sh.getRange(1,1,sh.getLastRow(),Math.max(sh.getLastColumn(),15)).getDisplayValues());
const r=VOR.snapshot(sh,meta,a);
SpreadsheetApp.flush();bumpData_();
cDel_('v97_'+md5_(String(p.spreadsheetId)+'|'+String(p.sheetName)).slice(0,22));
Log.act(a,'WEEK_SNAPSHOT',p.sheetName+' / '+r.date);
const fresh=VOR.load(a,{spreadsheetId:p.spreadsheetId,sheetName:p.sheetName,nocache:true});
return{already:r.already,date:r.date,vor:fresh,form:fresh}})},
rebuildTotals:function(a){const sys=a||sysAuth_(),sh=DAL.sheet(CONFIG.SHEETS.VOR_AGG,['Ключ','Книга ID','Лист','Название книги','Проект','Факт','Фин. %','Позиций','Осталось JSON','Всего осталось','Обновлено']);const rows=[];VOR.books(sys).forEach(b=>(b.sheets||[]).forEach(sn=>{try{const v=VOR.load(sys,{spreadsheetId:b.spreadsheetId,sheetName:sn,nocache:true});let pr=0,fa=0,pos=0;const left=[];(v.items||[]).forEach(it=>{const q=Number(it.project)||0,f=Number(it.fact)||0,mp=Number(it.matPrice)||0,wp=Number(it.workPrice)||0;pr+=q*(mp+wp);fa+=f*(mp+wp);pos++;if(q>0&&f<q&&it.name)left.push(String(it.name))});rows.push([b.spreadsheetId+'|'+sn,b.spreadsheetId,sn,guard_(b.bookTitle),Math.round(pr*100)/100,Math.round(fa*100)/100,pr>0?Math.round(fa/pr*10000)/100:0,pos,JSON.stringify(left.slice(0,3)),left.length,now_()])}catch(e){if(typeof Log!=='undefined'&&Log.act)Log.act(sys,'VOR_AGG_SHEET_ERROR',b.spreadsheetId+'/'+sn+': '+e.message)}}));if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,11).clearContent();if(rows.length){DAL.rows(sh,rows.length+1);sh.getRange(2,1,rows.length,11).setValues(rows)}SpreadsheetApp.flush();bumpData_();return{sheets:rows.length}},
totals:function(a){const allowedBooks={};VOR.books(a).forEach(b=>(b.sheets||[]).forEach(sn=>allowedBooks[b.spreadsheetId+'|'+sn]=1));const raw=cached_('vor_agg',function(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.VOR_AGG);if(!sh||sh.getLastRow()<2)return null;return sh.getRange(2,1,sh.getLastRow()-1,11).getValues()},300);const out={};if(raw){raw.forEach(r=>{const k=String(r[0]||'');if(!k||!allowedBooks[k])return;let left=[];try{left=JSON.parse(String(r[8]||'[]'))}catch(e){}out[k]={book:String(r[1]),sheet:String(r[2]),title:String(r[3]),project:Number(r[4])||0,fact:Number(r[5])||0,finPct:Number(r[6])||0,positions:Number(r[7])||0,left:left,leftN:Number(r[9])||0,updatedAt:String(r[10]||'')}});return{totals:out,source:'sheet'}}return{totals:out,source:'empty',hint:'Запустите «Пересчитать Агрегаты_ВОР» в меню таблицы.'}}};
function rebuildVorTotalsNow(){return lock_(function(){return VOR.rebuildTotals(sysAuth_())})}
function formsSheet_(){return DAL.sheet(CONFIG.SHEETS.FORMS,['Подрядчик','ID книги','Лист','Название формы','Статус','Создано','Автор'],'#4A154B')}
const Forms={
list:function(){const sh=formsSheet_(),rows=[];
if(sh.getLastRow()>=2)sh.getRange(2,1,sh.getLastRow()-1,7).getDisplayValues().forEach((r,i)=>{
const id=String(r[1]||'').trim();if(!id)return;
let title='Недоступна',ok=false;
try{title=SpreadsheetApp.openById(id).getName();ok=true}catch(e){}
rows.push({rowNumber:i+2,contractor:String(r[0]||'').trim(),spreadsheetId:id,sheetName:String(r[2]||'').trim(),
title:String(r[3]||'').trim(),status:String(r[4]||'').trim()||'Активна',created:String(r[5]||'').trim(),
author:String(r[6]||'').trim(),bookTitle:title,available:ok})});
return{forms:rows}},
discover:function(a,p){p=p||{};devOnly_(a);
const id=String(p.spreadsheetId||'').trim();
if(!/^[a-zA-Z0-9_-]{20,}$/.test(id))throw new Error('Некорректный ID книги.');
let ext;try{ext=SpreadsheetApp.openById(id)}catch(e){
throw new Error('Книга недоступна: '+e.message+'. Выдайте доступ аккаунту развёртывания.')}
const sheets=ext.getSheets().map(s=>s.getName()).filter(n=>!CONFIG.SYSTEM.some(x=>n.indexOf(x)===0));
return{id:id,title:ext.getName(),sheets:sheets.map(n=>{try{
const sh=ext.getSheetByName(n),
dv=sh.getRange(1,1,Math.min(sh.getLastRow(),400),Math.max(sh.getLastColumn(),15)).getDisplayValues(),m=VOR.detect(dv);
return{name:n,supported:m.totalRow>0,items:m.totalRow>0?Math.max(0,m.totalRow-m.dataStart):0,hasWeeks:m.weekRow>0}}
catch(e){return{name:n,supported:false,items:0,hasWeeks:false}}})}},
add:function(a,p){p=p||{};return lock_(function(){devOnly_(a);
const ctr=clean_(p.contractor||'',200).trim(),id=String(p.spreadsheetId||'').trim();
if(!ctr)throw new Error('Укажите подрядчика.');
if(!/^[a-zA-Z0-9_-]{20,}$/.test(id))throw new Error('Некорректный ID книги.');
let ext;try{ext=SpreadsheetApp.openById(id)}catch(e){throw new Error('Книга недоступна: '+e.message)}
const all=ext.getSheets().map(s=>s.getName());
let names=Array.isArray(p.sheets)&&p.sheets.length?p.sheets:all;
names=names.filter(n=>all.indexOf(n)>=0);
if(!names.length)throw new Error('Не выбрано ни одного листа книги.');
const sh=formsSheet_(),ex=sh.getLastRow()>=2?sh.getRange(2,1,sh.getLastRow()-1,7).getDisplayValues():[],added=[];
names.forEach(n=>{if(ex.some(r=>String(r[0]).trim()===ctr&&String(r[1]).trim()===id&&String(r[2]).trim()===n))return;
sh.appendRow([guard_(ctr),id,n,sheetText_(p.title||n,200),'Активна',now_(),a.label]);added.push(n)});
SpreadsheetApp.flush();bumpData_();bumpAuth_();Log.act(a,'FORM_ADD',ctr+' / '+added.join(', '));
return Forms.list()})},
toggle:function(a,p){return lock_(function(){devOnly_(a);
const sh=formsSheet_(),r=rowOk_(p.rowNumber,sh),cur=String(sh.getRange(r,5).getDisplayValue()||'').trim()||'Активна';
sh.getRange(r,5).setValue(cur==='Активна'?'Отключена':'Активна');
SpreadsheetApp.flush();bumpData_();bumpAuth_();return Forms.list()})},
remove:function(a,p){return lock_(function(){devOnly_(a);
const sh=formsSheet_(),r=rowOk_(p.rowNumber,sh);
Audit.log(a,'Форма ВОР',r,'удаление',sh.getRange(r,1,1,4).getDisplayValues()[0].join(' / '),'');
sh.deleteRow(r);SpreadsheetApp.flush();bumpData_();bumpAuth_();return Forms.list()})}};

