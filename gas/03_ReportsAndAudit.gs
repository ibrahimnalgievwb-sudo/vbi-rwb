/* ══════════ 03_ReportsAndAudit · раскладка журнала ══════════ */
const NEW_HEADERS_={15:'Фотоотчёт',16:'Раздел ДС',17:'Численность людей',18:'Состав бригады',19:'Техника',
20:'Объём работ',21:'Ед. изм.',22:'Описание выполненных работ',23:'ID отчёта',24:'Сдан (дата и время)',
25:'Автор',26:'Роль',27:'Служебные метки'};
function headerRow_(sh){const n=Math.min(3,sh.getLastRow());if(n<1)return 2;
const v=sh.getRange(1,1,n,Math.min(5,Math.max(sh.getLastColumn(),5))).getDisplayValues();
for(let i=0;i<n;i++)if(/^№/.test(String(v[i][0]||'').trim())&&/^дата$/i.test(String(v[i][1]||'').trim()))return i+1;
return 2}
function layout_(sh){const R=SC.REPORT,hdr=headerRow_(sh);
if(sh.getMaxColumns()<R.MAX)sh.insertColumnsAfter(sh.getMaxColumns(),R.MAX-sh.getMaxColumns());
const head=sh.getRange(hdr,1,1,R.MAX).getDisplayValues()[0],created=[];
for(let c=15;c<=R.MAX;c++)if(!String(head[c-1]||'').trim()){sh.getRange(hdr,c).setValue(NEW_HEADERS_[c]);created.push(c)}
if(created.length){
sh.getRange(hdr,15,1,R.MAX-14).setFontWeight('bold').setWrap(true).setVerticalAlignment('middle')
.setBackground('#4A154B').setFontColor('#fff');
const W={15:220,16:150,17:110,18:190,19:190,20:100,21:80,22:420,23:210,24:160,25:180,26:120,27:260};
Object.keys(W).forEach(c=>{try{sh.setColumnWidth(Number(c),W[c])}catch(e){}});
const bs=blocks_(sh),ds=bs.length?bs[0].startRow:hdr+1,rows=Math.max(1,sh.getMaxRows()-ds+1);
sh.getRange(ds,R.PEOPLE,rows,1).setNumberFormat('0').setHorizontalAlignment('center');
sh.getRange(ds,R.VOL,rows,2).setHorizontalAlignment('center');
sh.getRange(ds,R.DESC,rows,1).setWrap(true);sh.getRange(ds,R.PHOTO,rows,1).setWrap(true);
try{sh.hideColumns(R.RID,5)}catch(e){}
const nt=String(sh.getRange(hdr,R.NOTES).getDisplayValue()||'');
if(/фотоотч/i.test(nt))sh.getRange(hdr,R.NOTES).setValue('Примечания / Выполнение за день');
bumpData_()}
return{headerRow:hdr,created:created,dataStart:(blocks_(sh)[0]||{}).startRow||hdr+1}}
function reportCtx_(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Не найден лист «Отчет».');
const bs=blocks_(sh);return{sh:sh,R:SC.REPORT,hdr:headerRow_(sh),dataStart:bs.length?bs[0].startRow:3,blocks:bs}}
const _blk={};
function blocks_(sh){const sig=sh.getSheetId()+':'+sh.getLastRow()+':'+dataVer_();if(_blk[sig])return _blk[sig];
const lr=sh.getLastRow();if(lr<2)return[];
const R=SC.REPORT,vals=sh.getRange(2,1,lr-1,R.WORK).getDisplayValues(),out=[];let cur=null;
for(let i=0;i<vals.length;i++){const r=i+2,d=String(vals[i][R.DATE-1]||'').trim(),
c=String(vals[i][R.CTR-1]||'').trim(),w=String(vals[i][R.WORK-1]||'').trim();
if(d&&/^\d{2}\.\d{2}\.\d{4}$/.test(d)){if(cur)out.push(cur);cur={dateStr:d,startRow:r,endRow:r}}
else if(cur&&(c||w))cur.endRow=r}
if(cur)out.push(cur);
const keys=Object.keys(_blk);if(keys.length>6)delete _blk[keys[0]];
_blk[sig]=out;return out}
function spans_(sh){const b=blocks_(sh);if(!b.length)return[];const last=sh.getLastRow();
return b.map((x,i)=>{const se=i+1<b.length?b[i+1].startRow-1:last;
return{dateStr:x.dateStr,startRow:x.startRow,endRow:x.endRow,spanEnd:se,height:se-x.startRow+1}})}
function renumber_(sh){const R=SC.REPORT,bs=blocks_(sh);let n=0;
bs.forEach(b=>{const h=b.endRow-b.startRow+1,rng=sh.getRange(b.startRow,R.NUM,h,1),
forms=rng.getFormulas(),vals=rng.getValues(),
meta=sh.getRange(b.startRow,R.CTR,h,R.WORK-R.CTR+1).getDisplayValues(),out=[];
for(let i=0;i<h;i++){if(forms[i][0]){out.push([forms[i][0]]);continue}
const c=String(meta[i][0]||'').trim(),w=String(meta[i][R.WORK-R.CTR]||'').trim();
if(c||w){n++;out.push([n])}else out.push([vals[i][0]])}
rng.setValues(out)});return n}
/* ПОДСВЕТКА: только объединённые ячейки колонки «Дата», только сегодня */
function applyDateAccents_(sh,sp,td,dateCol){
let painted=0,cleared=0;
sp.forEach(s=>{
const h=Math.max(1,(s.spanEnd||s.endRow)-s.startRow+1);
const rng=sh.getRange(s.startRow,dateCol,h,1);
if(s.dateStr===td){rng.setBackground(CONFIG.TODAY_DATE_BG).setFontColor(CONFIG.TODAY_DATE_FG).setFontWeight('bold');painted++}
else{rng.setBackground(null).setFontColor(null).setFontWeight(null);cleared++}});
return{painted:painted,cleared:cleared}}
function highlightToday_(){
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT),td=today_();
if(!sh)return{painted:0,cleared:0,today:td,dateColumnOnly:true};
Object.keys(_blk).forEach(x=>delete _blk[x]);
const sp=spans_(sh);
if(!sp.length)return{painted:0,cleared:0,today:td,dateColumnOnly:true};
const r=applyDateAccents_(sh,sp,td,CONFIG.DATE_COL);
SpreadsheetApp.flush();bumpData_();
return{painted:r.painted,cleared:r.cleared,today:td,dateColumnOnly:true}}
function highlightTodayOnly(){const r=lock_(highlightToday_);
try{SpreadsheetApp.getUi().alert('Акцент даты обновлён.'+NL_+'Выделена только сегодняшняя дата: '+r.today+'.'+NL_+
'Блоков даты с акцентом: '+r.painted+', снято акцентов: '+r.cleared+'.'+NL_+
'Изменения затрагивают только колонку «Дата». Заливки, границы и шрифты остальных ячеек сохранены.')}catch(e){}
return r}
function ensureBlock_(auth,dateStr){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Не найден лист «Отчет»');
if(!ruOk_(dateStr))throw new Error('Некорректная дата: '+dateStr);
layout_(sh);
const R=SC.REPORT,bs=blocks_(sh),found=bs.filter(b=>b.dateStr===dateStr)[0];if(found)return found;
if(!bs.length)throw new Error('На листе «Отчет» нет базового блока.');
const t=ruDate_(dateStr),maxC=Math.max(sh.getLastColumn(),R.MAX);
let tpl=bs[0];bs.forEach(b=>{const d=ruDate_(b.dateStr);if(d&&d<=t)tpl=b});
const h=tpl.endRow-tpl.startRow+1;
let next=null;bs.forEach(b=>{const d=ruDate_(b.dateStr);if(d&&d>t&&!next)next=b});
let ns,ts=tpl.startRow;
if(next){ns=next.startRow;if(ts>=ns)ts+=h;sh.insertRowsBefore(ns,h)}
else{ns=bs[bs.length-1].endRow+1;DAL.rows(sh,ns+h-1)}
sh.getRange(ts,1,h,maxC).copyTo(sh.getRange(ns,1,h,maxC));
const dr=sh.getRange(ns,R.DATE,h,1);dr.breakApart();dr.clearContent();sh.getRange(ns,R.DATE).setValue(dateStr);
dr.mergeVertically().setVerticalAlignment('middle').setHorizontalAlignment('center');
sh.getRange(ns,R.MOVE,h,maxC-R.MOVE+1).clearContent();
let active=[];try{active=(Registry.summary(auth).rows||[]).filter(r=>!r.archive)}catch(e){}
const ex=sh.getRange(ns,1,h,maxC).getDisplayValues();
const need=active.filter(r=>findRow_(ex,ns,r.contractor,r.objectName,r.workType)<0);
let ins=ns+h-1;
need.forEach(r=>{sh.insertRowsAfter(ins,1);const nr=ins+1;
sh.getRange(ins,1,1,maxC).copyTo(sh.getRange(nr,1,1,maxC),SpreadsheetApp.CopyPasteType.PASTE_FORMAT,false);
sh.getRange(nr,1,1,maxC).clearContent();
sh.getRange(nr,R.CTR).setNumberFormat('@').setValue(guard_(r.contractor));
sh.getRange(nr,R.CITY).setNumberFormat('@').setValue(guard_(r.objectName));
sh.getRange(nr,R.WORK).setNumberFormat('@').setValue(guard_(r.workType));ins=nr});
const th=ins-ns+1,dr2=sh.getRange(ns,R.DATE,th,1);
dr2.breakApart();dr2.clearContent();dr2.setBackground(null).setFontColor(null).setFontWeight(null);
sh.getRange(ns,R.DATE).setNumberFormat('@').setValue(dateStr);
dr2.mergeVertically().setVerticalAlignment('middle').setHorizontalAlignment('center');
SpreadsheetApp.flush();bumpData_();
renumber_(sh);SpreadsheetApp.flush();bumpData_();
try{highlightToday_()}catch(e){Log.act(auth,'HIGHLIGHT_ERROR',e.message)}
Audit.log(auth,'Дневной блок',dateStr,'создан','','строк: '+th+', добавлено договоров: '+need.length);
return{dateStr:dateStr,startRow:ns,endRow:ins}}
function ensureTodayReportBlock(t){const sys=sysAuth_();
return lock_(function(){return ensureBlock_(sys,typeof t==='string'&&t?t:today_())})}
function hideOldReportDays(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);if(!sh)return;
const sp=spans_(sh);if(!sp.length)return;
const from=sp[0].startRow,to=sp[sp.length-1].spanEnd;
if(sp.length<=CONFIG.VISIBLE_DAYS){sh.showRows(from,to-from+1);bumpData_();return}
const cut=sp.length-CONFIG.VISIBLE_DAYS;
sh.hideRows(from,sp[cut-1].spanEnd-from+1);sh.showRows(sp[cut].startRow,to-sp[cut].startRow+1);bumpData_()}
function showAllReportDays(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(sh&&sh.getLastRow()>=2){sh.showRows(2,sh.getLastRow()-1);bumpData_()}}
function orderBroken_(b){const a=b.map(x=>x.dateStr).join('|'),
c=b.map(x=>x.dateStr).sort((x,y)=>ruDate_(x)-ruDate_(y)).join('|');return a!==c}
function badWindow_(t){let s=-1,e=-1;
for(let i=1;i<t.length;i++)if(t[i]<t[i-1]){s=i-1;break}
if(s<0)return null;
for(let i=t.length-2;i>=0;i--)if(t[i]>t[i+1]){e=i+1;break}
let lo=Infinity,hi=-Infinity;for(let i=s;i<=e;i++){lo=Math.min(lo,t[i]);hi=Math.max(hi,t[i])}
while(s>0&&t[s-1]>lo)s--;while(e<t.length-1&&t[e+1]<hi)e++;
return{s:s,e:e}}
function normalizeDates_(sh){const R=SC.REPORT,lr=sh.getLastRow();if(lr<3)return 0;
const rng=sh.getRange(3,R.DATE,lr-2,1),vals=rng.getValues(),disp=rng.getDisplayValues();let n=0;
for(let i=0;i<vals.length;i++){const d=String(disp[i][0]||'').trim();
if(/^\d{2}\.\d{2}\.\d{4}$/.test(d))continue;
let dt=null;
if(vals[i][0] instanceof Date)dt=vals[i][0];
else{const m=d.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{4})$/);if(m)dt=new Date(+m[3],+m[2]-1,+m[1])}
if(!dt||isNaN(dt.getTime()))continue;
sh.getRange(i+3,R.DATE).setNumberFormat('@').setValue(Utilities.formatDate(dt,CONFIG.TZ,CONFIG.DF));n++}
if(n)SpreadsheetApp.flush();return n}
function diagnoseReportDays(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Нет листа «Отчет»');
const sp=spans_(sh),times=sp.map(s=>(ruDate_(s.dateStr)||new Date(0)).getTime()),counts={};
sp.forEach(s=>counts[s.dateStr]=(counts[s.dateStr]||0)+1);
const R=SC.REPORT,rows=[['#','Дата','Строки блока','Хвост до','Высота','№ п/п','Подрядчиков','Заполнен','Дубль','Порядок']];
let breaks=0;
const filled=s=>sh.getRange(s.startRow,R.LOC,s.spanEnd-s.startRow+1,R.MAX-R.LOC+1)
.getDisplayValues().some(r=>r.some(v=>String(v||'').trim()));
const ctrs=s=>sh.getRange(s.startRow,R.CTR,s.endRow-s.startRow+1,1).getDisplayValues()
.map(x=>String(x[0]||'').trim()).filter(Boolean);
sp.forEach((s,i)=>{const nums=sh.getRange(s.startRow,R.NUM,s.endRow-s.startRow+1,1).getDisplayValues()
.map(x=>String(x[0]).trim()).filter(Boolean);
const bad=i>0&&times[i]<times[i-1];if(bad)breaks++;
rows.push([i+1,s.dateStr,s.startRow+'–'+s.endRow,s.spanEnd,s.height,
(nums[0]||'?')+'–'+(nums[nums.length-1]||'?'),ctrs(s).length,filled(s)?'да':'НЕТ',
counts[s.dateStr]>1?'ДУБЛЬ':'',bad?'НАРУШЕН':''])});
rows.push([],['=== ХВОСТЫ ==='],['После блока','Строки','Содержимое','','','','','','','']);
let gap=0;
sp.forEach(s=>{if(s.spanEnd<=s.endRow)return;const from=s.endRow+1,n=s.spanEnd-s.endRow;gap+=n;
sh.getRange(from,1,n,R.MAX).getDisplayValues().forEach((r,i)=>{const f=[];
r.forEach((v,c)=>{const t=String(v||'').trim();if(t)f.push('кол.'+(c+1)+'='+t.slice(0,60))});
rows.push([s.dateStr,from+i,f.length?f.join(' | '):'ПУСТАЯ','','','','','','',''])})});
const out=DAL.sheet('Диагностика_Отчет');out.clear();
const pad=rows.map(r=>{const x=r.slice(0,10);while(x.length<10)x.push('');return x});
out.getRange(1,1,pad.length,10).setValues(pad);
out.getRange(1,1,1,10).setFontWeight('bold').setBackground('#0f172a').setFontColor('#fff');
out.setFrozenRows(1);out.autoResizeColumns(1,10);
const win=badWindow_(times);
const sum={blocks:sp.length,orderBreaks:breaks,gapRows:gap,
duplicates:Object.keys(counts).filter(d=>counts[d]>1),
window:win?{from:sp[win.s].dateStr,to:sp[win.e].dateStr,rows:sp[win.s].startRow+'–'+sp[win.e].spanEnd,blocks:win.e-win.s+1}:null};
Logger.log(JSON.stringify(sum,null,2));
try{SpreadsheetApp.getUi().alert('Диагностика на листе «Диагностика_Отчет».'+NL_+'Блоков: '+sum.blocks+NL_+
'Разрывов порядка: '+sum.orderBreaks+NL_+'Строк в хвостах: '+sum.gapRows+NL_+
'Дубли дат: '+(sum.duplicates.join(', ')||'нет'))}catch(e){}
return sum}
function repairOrder_(dry){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Нет листа «Отчет»');
const plan=[],fixed=dry?0:normalizeDates_(sh);if(fixed)plan.push('Нормализовано дат: '+fixed);
let sp=spans_(sh);const by={};sp.forEach(s=>{(by[s.dateStr]=by[s.dateStr]||[]).push(s)});
const R=SC.REPORT,filled=s=>sh.getRange(s.startRow,R.LOC,s.spanEnd-s.startRow+1,R.MAX-R.LOC+1)
.getDisplayValues().some(r=>r.some(v=>String(v||'').trim()));
const del=[],manual=[];
Object.keys(by).forEach(d=>{const g=by[d];if(g.length<2)return;const f=g.filter(filled);
if(f.length<=1)g.forEach(s=>{if(f.indexOf(s)<0)del.push(s)});
else manual.push(d+' ('+f.length+' заполненных копии)')});
if(manual.length)throw new Error('Есть дубли, где ОБЕ копии заполнены: '+manual.join('; ')+'. Решите вручную.');
del.sort((a,b)=>b.startRow-a.startRow).forEach(s=>{
plan.push('Удалить пустой дубль '+s.dateStr+' (строки '+s.startRow+'–'+s.spanEnd+')');
if(!dry)sh.deleteRows(s.startRow,s.spanEnd-s.startRow+1)});
if(!dry&&del.length)SpreadsheetApp.flush();
sp=spans_(sh);
const times=sp.map(s=>(ruDate_(s.dateStr)||new Date(0)).getTime()),win=badWindow_(times);
if(!win){if(!dry){renumber_(sh);hideOldReportDays();highlightToday_();SpreadsheetApp.flush();bumpData_()}
plan.push('Порядок уже верный. Нумерация пересчитана.');return{changed:!dry,plan:plan,window:null}}
const region=sp.slice(win.s,win.e+1),rs=region[0].startRow,re=region[region.length-1].spanEnd,count=re-rs+1;
const sorted=region.slice().sort((a,b)=>(ruDate_(a.dateStr)||0)-(ruDate_(b.dateStr)||0));
plan.push('Участок: '+region[0].dateStr+' → '+region[region.length-1].dateStr+' | строки '+rs+'–'+re+' | блоков '+region.length);
plan.push('Новый порядок: '+sorted.map(s=>s.dateStr).join(' → '));
if(dry)return{changed:false,plan:plan,window:{from:rs,to:re,blocks:region.length}};
const maxC=Math.max(sh.getLastColumn(),R.MAX);
sh.insertRowsAfter(re,count);
let stage=re+1;
sorted.forEach(s=>{sh.getRange(s.startRow,1,s.height,maxC).copyTo(sh.getRange(stage,1,s.height,maxC));stage+=s.height});
sh.deleteRows(rs,count);SpreadsheetApp.flush();
const n=renumber_(sh);hideOldReportDays();highlightToday_();SpreadsheetApp.flush();bumpData_();
Audit.log(null,'Порядок журнала',rs+'-'+re,'ремонт','','затронуто строк: '+count);
plan.push('Готово. Нумерация: 1–'+n+'. Затронуто строк: '+count);
return{changed:true,plan:plan,window:{from:rs,to:re,blocks:region.length}}}
function repairReportOrderPreview(){const r=repairOrder_(true);
try{SpreadsheetApp.getUi().alert('ПРЕДПРОСМОТР (ничего не изменено)'+NL_+r.plan.join(NL_))}catch(e){}return r}
function repairReportOrderApply(){const ui=SpreadsheetApp.getUi(),p=repairOrder_(true);
if(ui.alert('Подтвердите ремонт',p.plan.join(NL_)+NL_+'Выполнить?',ui.ButtonSet.YES_NO)!==ui.Button.YES)
return{changed:false,plan:['Отменено']};
const r=lock_(function(){return repairOrder_(false)});ui.alert(r.plan.join(NL_));return r}
const REC_KEY='RWB_RECOVERY_CURSOR';
function recoveryBatch_(){return lock_(function(){
const props=PropertiesService.getScriptProperties(),sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Не найден лист «Отчет»');
if(orderBroken_(blocks_(sh)))throw new Error('Порядок блоков нарушен. Сначала «Применить ремонт порядка».');
const sys=sysAuth_(),start=ruDate_(props.getProperty(REC_KEY)||recoveryStart_())||ruDate_(recoveryStart_()),
end=ruDate_(today_());
const created=[],skipped=[];let n=0;const d=new Date(start);
while(d<=end&&n<CONFIG.RECOVERY_BATCH){const ds=Utilities.formatDate(d,CONFIG.TZ,CONFIG.DF);
if(blocks_(sh).some(b=>b.dateStr===ds))skipped.push(ds);else{ensureBlock_(sys,ds);created.push(ds)}
n++;d.setDate(d.getDate()+1)}
const done=d>end;
if(done)props.deleteProperty(REC_KEY);else props.setProperty(REC_KEY,Utilities.formatDate(d,CONFIG.TZ,CONFIG.DF));
if(!done){if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='recoveryTick'))
ScriptApp.newTrigger('recoveryTick').timeBased().after(60000).create()}
else ScriptApp.getProjectTriggers().forEach(t=>{if(t.getHandlerFunction()==='recoveryTick')ScriptApp.deleteTrigger(t)});
if(created.length){renumber_(sh);hideOldReportDays();highlightToday_();SpreadsheetApp.flush();bumpData_()}
Log.act(null,'RECOVERY_BATCH','Создано: '+(created.join(', ')||'—'));
return{created:created,skipped:skipped,done:done,nextDate:done?null:Utilities.formatDate(d,CONFIG.TZ,CONFIG.DF)}})}
function recoveryTick(){recoveryBatch_()}
function recoverMissingReportDays(){PropertiesService.getScriptProperties().setProperty(REC_KEY,recoveryStart_());
const r=recoveryBatch_();
try{SpreadsheetApp.getUi().alert('Создано: '+(r.created.join(', ')||'пропусков нет')+
(r.done?NL_+'Готово.':NL_+'Продолжится с '+r.nextDate))}catch(e){}return r}
function stopRecovery(){ScriptApp.getProjectTriggers().forEach(t=>{
if(t.getHandlerFunction()==='recoveryTick')ScriptApp.deleteTrigger(t)});
PropertiesService.getScriptProperties().deleteProperty(REC_KEY);
try{SpreadsheetApp.getUi().alert('Автовосстановление остановлено.')}catch(e){}}

/* ══════════ 03_ReportsAndAudit · снимок журнала, вывод, антифрод ══════════ */
const _snap={};
function snapshot_(sh){const sig=sh.getSheetId()+':'+sh.getLastRow()+':'+dataVer_();if(_snap[sig])return _snap[sig];
const R=SC.REPORT,lr=sh.getLastRow(),bs=blocks_(sh);
if(lr<3||!bs.length)return{byDate:{},dates:[]};
const start=bs[0].startRow,vals=sh.getRange(start,1,lr-start+1,R.MAX).getDisplayValues(),byDate={};
bs.forEach(b=>{const rows=[];
for(let r=b.startRow;r<=b.endRow;r++){const v=vals[r-start];if(!v)continue;
const c=String(v[R.CTR-1]||'').trim(),w=String(v[R.WORK-1]||'').trim();if(!c&&!w)continue;
const g=k=>String(v[k-1]||'').trim();
rows.push({rowNumber:r,c:norm_(c),o:norm_(String(v[R.CITY-1]||'')),w:norm_(w),raw:v,
filled:!!(g(R.NOTES)||g(R.DESC)||g(R.MOVE)||g(R.ISSUE)||g(R.PHOTO)||g(R.RID))})}
byDate[b.dateStr]={block:b,rows:rows}});
const res={byDate:byDate,dates:bs.map(b=>b.dateStr)};
const keys=Object.keys(_snap);if(keys.length>4)delete _snap[keys[0]];
_snap[sig]=res;return res}
function silentDays_(snap,ctr,city,work,todayStr){
const hit=(a,b)=>{const x=norm_(a),y=norm_(b);return !!x&&!!y&&(x.indexOf(y)>=0||y.indexOf(x)>=0)};
let n=0;
for(let d=0;d<30;d++){const ds=shift_(todayStr,-d),day=snap.byDate[ds];if(!day)continue;
let row=null,best=-1,tie=false;
day.rows.forEach(r=>{if(!r.c||!hit(r.c,ctr))return;let sc=1;
if(city&&r.o){if(!hit(r.o,city))return;sc+=2}
if(work&&r.w){if(!hit(r.w,work))return;sc+=2}
if(sc>best){best=sc;row=r;tie=false}else if(sc===best)tie=true});
if(tie||!row)continue;
if(row.filled)break;n++}
return n}
function assembleDay_(a,dateStr,snap,sumRows,active,todayStr,withIntel){
const R=SC.REPORT,day=snap.byDate[dateStr],cards=[],submitted={};
if(day)day.rows.forEach(r=>{const v=r.raw,g=k=>String(v[k-1]||'').trim();
const ctr=g(R.CTR),city=g(R.CITY),work=g(R.WORK);
if(!inScope_(ctr,a))return;
const reg=active.filter(x=>hits_(x.contractor,ctr)&&(!x.objectName||norm_(x.objectName)===norm_(city))&&
(!x.workType||norm_(x.workType)===norm_(work)))[0];
const arch=!reg&&sumRows.some(x=>hits_(x.contractor,ctr)&&x.archive);
const notes=g(R.NOTES),move=g(R.MOVE),issue=g(R.ISSUE),desc=g(R.DESC);
const photos=rowPhotos_(v),gr=GN.parse(move),flags=g(R.FLAGS);
const has=Boolean(notes||desc||issue||photos.length||g(R.RID)||(gr.shift&&move));
const card={rowNumber:r.rowNumber,date:dateStr,contractor:ctr,city:city,workType:work,location:g(R.LOC),
scheduleMove:gr.shift?gr.label:'',scheduleRaw:move,onSchedule:!gr.shift,
delayReason:gr.shift?g(R.REASON):'',delayPlan:gr.shift?g(R.PLAN):'',
nonBlockIssues:issue,nonBlockPlan:g(R.IPLAN),correspondence:g(R.CORR),dailyNotes:notes,conclusion:g(R.CONC),
hasReport:has,archive:!!arch,photos:photos,noPhoto:has&&!photos.length,
links:linksIn_(notes+NL_+g(R.CORR)),dsLinks:reg?reg.dsLinks:[],
dsNumber:g(R.DS)||(reg?((reg.dsLinks[0]||{}).label||''):''),
editable:canEditReport_(a,ctr,dateStr),windowOpen:windowOpen_(a,dateStr),
freeEdit:anytime_(a)||normRole_(a.role)==='DEV_ROOT',
expiresInDays:reg&&reg.daysLeft!==''?parseInt(reg.daysLeft,10):null,
dsSection:g(R.DS),peopleCount:g(R.PEOPLE),crew:g(R.CREW),equipment:g(R.EQ),
workVolume:g(R.VOL),workUnit:g(R.UNIT),workDescription:desc,
memo:/Памятка:/.test(flags)?(flags.match(/Памятка:[^|]*/)||[''])[0].trim():'',
integrity:/расхождени/i.test(flags)?'warn':'',exif:/Дата съёмки/i.test(flags)?'warn':''};
if(g(R.RID))card.details=[{id:g(R.RID),createdAt:g(R.AT),author:g(R.AUTHOR)}];
card.smart=Smart.build(card);
if(ctr&&!arch&&has)submitted[ctr]=1;
cards.push(card)});
const out={todayDate:todayStr,selectedDate:dateStr,cards:cards.filter(c=>!c.archive),
archiveCards:cards.filter(c=>c.archive),submittedCount:Object.keys(submitted).length,activeContracts:active.length};
if(withIntel){const silent=[],missing=[];
active.forEach(r=>{const c=cards.filter(x=>hits_(x.contractor,r.contractor)&&norm_(x.city)===norm_(r.objectName)&&
norm_(x.workType)===norm_(r.workType))[0];
if(c&&c.hasReport)return;
const days=silentDays_(snap,r.contractor,r.objectName,r.workType,todayStr);
if(days>=CONFIG.SILENT)silent.push({contractor:r.contractor,city:r.objectName,workType:r.workType,days:days});
if(dateStr===todayStr||days===0)missing.push(r.contractor)});
out.silent=silent;out.missingContractors=Array.from(new Set(missing));
out.expiring=active.filter(r=>r.daysLeft!==''&&parseInt(r.daysLeft,10)>=0&&parseInt(r.daysLeft,10)<CONFIG.EXPIRE)
.map(r=>({contractor:r.contractor,city:r.objectName,workType:r.workType,daysLeft:parseInt(r.daysLeft,10)}))}
else{out.silent=[];out.missingContractors=[];out.expiring=[]}
return out}
const Smart={build:function(c){
if(!c.hasReport)return{text:'Отчёт за смену не сдан.',tone:'bad'};
const g=GN.parse(c.scheduleMove),parts=[];
const work=String(c.workDescription||stripPhotoLines_(c.dailyNotes)||'').replace(/\s+/g,' ').trim();
const vol=[c.workVolume,c.workUnit].filter(Boolean).join(' ');
if(work)parts.push(work.length>150?work.slice(0,147)+'…':work);
if(vol)parts.push('объём '+vol);
if(c.peopleCount)parts.push(c.peopleCount+' чел.');
const head=parts.join(', ')||'Работы выполнены';
if(g.shift){const why=String(c.delayReason||'').trim();
return{text:head+'. Отставание'+(why?': '+why:'')+(c.delayPlan?'. План: '+c.delayPlan:'')+'.',tone:'warn'}}
if(String(c.nonBlockIssues||'').trim())
return{text:head+'. Работа в графике; требует решения: '+c.nonBlockIssues+'.',tone:'info'};
return{text:head+'. Работа идёт в графике'+
(c.photos&&c.photos.length?', фотофиксация приложена ('+c.photos.length+').':', без фотофиксации.'),
tone:c.photos&&c.photos.length?'ok':'warn'}}};
const Fraud={
nw:function(s){return String(s||'').toLowerCase().replace(/ё/g,'е').replace(/[^\wа-я0-9]+/g,' ').replace(/\s+/g,' ').trim()},
previous:function(ctr,ds,days){const C=reportCtx_(),R=C.R;if(!C.blocks.length)return[];
const bs=C.blocks.slice(-((days||CONFIG.DUP_DAYS)+2)),from=bs[0].startRow,to=bs[bs.length-1].endRow;
const vals=C.sh.getRange(from,1,to-from+1,R.MAX).getDisplayValues(),out=[];
bs.forEach(b=>{for(let r=b.startRow;r<=b.endRow;r++){const v=vals[r-from];if(!v)continue;
if(!hits_(String(v[R.CTR-1]||''),ctr))continue;
if(ds&&norm_(String(v[R.DS-1]||''))!==norm_(ds))continue;
const d=String(v[R.DESC-1]||'').trim();if(!d)continue;
out.push({date:b.dateStr,text:d,volume:String(v[R.VOL-1]||'').trim(),unit:String(v[R.UNIT-1]||'').trim()})}});
return out},
vorNames:function(a,ctr){const cache=CacheService.getScriptCache(),key='vn_'+md5_(norm_(ctr)).slice(0,20),hit=cache.get(key);
if(hit){try{return JSON.parse(hit)}catch(e){}}
let names=[];
try{VOR.books(a).slice(0,6).forEach(b=>{(b.sheets||[]).slice(0,8).forEach(sn=>{
try{const v=VOR.load(a,{spreadsheetId:b.spreadsheetId,sheetName:sn});
(v.items||[]).forEach(it=>names.push(it.workName))}catch(e){}})})}catch(e){}
try{cache.put(key,JSON.stringify(names),600)}catch(e){}
return names},
check:function(a,p,ctx){
const warnings=[],memos=[],text=this.nw(p.workDescription),vol=String(p.workVolume||'').trim();
if(text.length>25){const prev=this.previous(ctx.ctr,p.dsSection,CONFIG.DUP_DAYS);
const dup=prev.filter(x=>this.nw(x.text)===text&&x.date!==p.date)[0];
if(dup)warnings.push({code:'REPEAT',title:'Похоже на предыдущую смену',
text:'Такое описание уже встречалось '+dup.date+'. Это не ошибка: продолжение работ допустимо. Если менялся участок, оси или объём — добавьте детали.'})}
const people=String(p.peopleCount==null?'':p.peopleCount).trim()===''?null:Number(String(p.peopleCount).replace(',','.'));
const vn=parseFloat(vol.replace(',','.'));
if(people===0&&isFinite(vn)&&vn>0&&!GN.stop(p.workDescription))
warnings.push({code:'PEOPLE_VOLUME',title:'Расхождение: люди и объём',
text:'Указано 0 чел., но заявлен объём '+vol+' '+(p.workUnit||'')+'. Уточните численность или поясните, кем выполнен объём.'});
if(people!==null&&people>=8&&vol!==''&&isFinite(vn)&&vn===0&&!GN.stop(p.workDescription+' '+(p.nonBlockIssues||'')))
warnings.push({code:'VOLUME_ZERO',title:'Бригада без объёма',
text:'Заявлена бригада '+people+' чел., но объём нулевой. Поясните простой в «Проблемных вопросах».'});
const g=GN.parse(p.scheduleMove);
if(!g.shift&&GN.stop(p.workDescription+' '+(p.nonBlockIssues||'')+' '+(p.delayReason||'')))
warnings.push({code:'GRAPH_STOP',title:'Расхождение: график и простой',
text:'Отмечено «В графике», но в описании указаны простой/остановка. Уточните статус графика.'});
if(g.shift&&!String(p.delayReason||'').trim())
warnings.push({code:'NO_REASON',title:'Не указана причина отставания',
text:'Отмечен сдвиг графика — заполните причину и план восстановления.'});
if(p.exifDate&&ruOk_(p.exifDate)){const diff=Math.abs(days_(p.exifDate,p.date));
if(diff>CONFIG.EXIF_TOL)warnings.push({code:'EXIF',title:'Дата съёмки отличается',
text:'Дата съёмки файла '+p.exifDate+' отличается от даты отчёта '+p.date+' на '+diff+' дн.'})}
let outOfDs=false;
try{let names=(ctx.vorNames||[]).map(x=>this.nw(x));
if(!names.length&&ctx.ctr)names=this.vorNames(a,ctx.ctr).map(x=>this.nw(x));
const wt=this.nw((ctx&&ctx.workType)||p.workType||'');
const tokens=text.split(' ').filter(t=>t.length>=4);
const extraFlag=/доп\.?\s*работ|вне\s+дс|не\s+учтен|дополнительн|сопутствующ/i.test(String(p.workDescription||''));
let hit=false;
if(names.length&&tokens.length){
hit=names.some(n=>n&&(n.indexOf(text.slice(0,24))>=0||text.indexOf(n.slice(0,24))>=0||
tokens.some(t=>n.indexOf(t)>=0)));
if(!hit&&wt)hit=wt.split(' ').filter(t=>t.length>=4).some(t=>text.indexOf(t)>=0)}
if((names.length&&text.length>8&&!hit)||extraFlag){
outOfDs=true;
memos.push('Вне ДС: работы не найдены в позициях ВОР по ДС — публикация разрешена, отклонение зафиксировано в Реестре.')}}catch(e){}
return{blockers:[],warnings:warnings,memos:memos,graph:g,outOfDs:outOfDs}}};

/* ══════════ 03_ReportsAndAudit · ID договоров, реестр ══════════ */
function idSheet_(){return DAL.sheet(CONFIG.SHEETS.IDS,['Подрядчик','Объект','Вид работ','Номер договора / ДС','Дата','Ссылка','Обновлено'],'#4A154B')}
function idNumber_(text){const s=String(text||'');
const m=s.match(/(ДС|доп\.?\s*соглашени[ея]|ДПН|ДП)[\s№#.\-]*([0-9A-Za-zА-Яа-я.\-\/]{1,20})/i);
if(m)return(m[1]+' №'+m[2]).replace(/\s+/g,' ').trim();
const n=s.match(/№\s*([0-9A-Za-zА-Яа-я.\-\/]{1,20})/);
return n?'ДС №'+n[1]:''}
function idSync_(auth){const sh=idSheet_(),rows=Registry.summary(auth).rows||[],links=Drive.linksFor('',''),
rep=reportCtx_(),out=[];
rows.forEach(r=>{if(r.archive)return;
let num='',url='';
const cand=links.filter(l=>hits_(l.contractor,r.contractor)&&(!r.objectName||hits_(l.object,r.objectName)));
for(let i=0;i<cand.length;i++){const t=idNumber_((cand[i].ds||'')+' '+(cand[i].label||''));
if(t){num=t;url=cand[i].url;break}}
if(!num){const b=rep.blocks.filter(x=>x.dateStr===today_())[0]||rep.blocks[rep.blocks.length-1];
if(b){const v=rep.sh.getRange(b.startRow,1,b.endRow-b.startRow+1,rep.R.MAX).getDisplayValues();
const hit=findRow_(v,b.startRow,r.contractor,r.objectName,r.workType);
if(hit>0){const ds=String(v[hit-b.startRow][rep.R.DS-1]||'').trim();
num=idNumber_(ds)||(ds&&!/\.(pdf|webp|jpe?g|png|docx?|xlsx?)$/i.test(ds)?ds:'')}}}
if(!num)num=r.dsNumberLabel||'';
out.push([guard_(r.contractor),guard_(r.objectName),guard_(r.workType),guard_(num),guard_(r.endDate||''),url,now_()])});
if(sh.getLastRow()>=2)sh.getRange(2,1,sh.getLastRow()-1,7).clearContent();
if(out.length){DAL.rows(sh,out.length+1);sh.getRange(2,1,out.length,7).setNumberFormat('@').setValues(out)}
SpreadsheetApp.flush();bumpData_();return{rows:out.length}}
function idLookup_(ctr,obj,work){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.IDS);
if(!sh||sh.getLastRow()<2)return{num:'',url:''};
const d=sh.getRange(2,1,sh.getLastRow()-1,7).getDisplayValues();let best=null;
d.forEach(r=>{if(!hits_(r[0],ctr))return;
if(obj&&!hits_(r[1],obj))return;
if(work&&norm_(r[2])!==norm_(work)&&!hits_(r[2],work))return;
best={num:String(r[3]||'').trim(),url:String(r[5]||'').trim()}});
return best||{num:'',url:''}}
function idRename_(oldCtr,newCtr){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.IDS);
if(!sh||sh.getLastRow()<2)return;
const rng=sh.getRange(2,1,sh.getLastRow()-1,1),d=rng.getDisplayValues();let dirty=false;
const out=d.map(r=>{if(norm_(r[0])===norm_(oldCtr)){dirty=true;return[guard_(newCtr)]}return[r[0]]});
if(dirty)rng.setNumberFormat('@').setValues(out)}
function syncIdContractsNow(){const r=lock_(function(){return idSync_(sysAuth_())});
try{SpreadsheetApp.getUi().alert('Лист «ID договоров» обновлён. Строк: '+r.rows)}catch(e){}return r}
const DOC_STOP_={};
['устройство','монтаж','работ','работы','работа','прокладка','затяжка','подключение','изготовление','поставка',
'для','под','над','к','из','с','по','и','в','на','же','ж','б','мцод','кдэс','кцод','ск','территория','улица',
'объект','этап','от','до','год','г','акт','передачи','передача'].forEach(w=>DOC_STOP_[w]=1);
function docTokens_(s){return norm_(s).split(/\s+/).filter(t=>t.length>=2&&!DOC_STOP_[t])}
function docMatch_(nd,name,work){const wt=docTokens_(work),dt=docTokens_(nd+' '+name);
if(!wt.length||!dt.length)return 0;
let hits=0;wt.forEach(a=>dt.forEach(b=>{if(a===b||(a.length>6&&b.length>6&&a.slice(0,6)===b.slice(0,6)))hits++}));
return hits}
const Registry={
summary:function(a){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.SUMMARY),S=SC.SUM;
if(!sh||sh.getLastRow()<2)return{rows:[],totals:{count:0,contractSum:0,avgPercent:0,finedFact:0,finedCalc:0,byState:{}}};
const raw=cached_('summary_raw',function(){const n=sh.getLastRow()-1;
return{vals:sh.getRange(2,1,n,Math.max(sh.getLastColumn(),S.NOTES)).getDisplayValues(),
links:sh.getRange(2,S.DS,n,S.ID2-S.DS+1).getRichTextValues().map(row=>row.map(richLinks_))}},120);
const linkIdx=DAL.ss().getSheetByName(CONFIG.SHEETS.LINKS)?Drive.linksFor('',''):[];
const counts={active:0,stopped:0,payment:0,done:0},rows=[],payMap={};
try{const fsh=DAL.ss().getSheetByName(CONFIG.SHEETS.FINANCE);
if(fsh&&fsh.getLastRow()>=2){const fp=finParse_(cached_('fin_raw',function(){return fsh.getRange(1,1,fsh.getLastRow(),Math.max(fsh.getLastColumn(),SC.FIN.MAX)).getDisplayValues()},120));finApply_(fp.blocks);
(fp.blocks||[]).forEach(b=>(b.items||[]).forEach(it=>{
const k1=norm_(b.contractor)+'|'+norm_(it.objectName||b.objectName)+'|'+norm_(it.workType);
const k2=norm_(b.contractor)+'|'+norm_(it.workType);
const rec={paidSum:it.paidSum||0,advanceSum:it.advanceSum||0,advanceRemain:it.advanceRemain||0,
closedSum:it.closedSum||0,closedExplicit:it.closedExplicit===true,pendingIdSum:it.pendingIdSum||0,materialsSum:it.materialsSum||0,
diffDs:it.diffDs||0,ksClosures:it.ksClosures||[],payNote:it.payNote||''};
payMap[k1]=rec;if(!payMap[k2])payMap[k2]=rec}))}}catch(e){}
let fc=0,fr=0,sum=0,ps=0,pc=0,tf=0,tc=0,tPaid=0,tDebt=0,tPerf=0;
const g=(r,c)=>String(r[c-1]||'').trim();
raw.vals.forEach((r,idx)=>{const lk=raw.links[idx]||[],ctr=g(r,S.CTR);
if(!ctr||/^(работы завершены|итого)/i.test(ctr))return;
if(!inScope_(ctr,a))return;
const sumStr=g(r,S.SUM),cur=g(r,S.CUR),factStr=g(r,S.FF),state=stateOf_(g(r,S.STAGE)),nSum=num_(sumStr);
let nPct=num_(cur);if(state==='done'&&!nPct)nPct=100;
const accrued=num_(g(r,S.S10))+num_(g(r,S.S10A)),finedFactNum=num_(factStr);
counts[state]++;
const arch=archived_(g(r,S.STAGE),nPct,g(r,S.NOTES));
const f=state==='stopped'?{status:'Остановлено',days:null,completionDate:'',varianceDays:null,method:''}:
forecast_(state==='done'?100:nPct,num_(g(r,S.DIFF)),g(r,S.FW),g(r,S.FL),g(r,S.EXT)||g(r,S.END));
if(f.days!==null&&state!=='done')fc++;
if(f.status==='Риск отставания')fr++;
sum+=nSum;if(nPct>0){ps+=nPct;pc++}
tf+=finedFactNum;tc+=accrued;
const mine=linkIdx.filter(x=>hits_(x.contractor,ctr)&&(!g(r,S.OBJ)||hits_(x.object,g(r,S.OBJ))));
const strict=[],common=[];
mine.forEach(d=>{const nd=String(d.ds||''),label=String(d.label||nd||'Документ'),url=String(d.url||'');
if(!url)return;
const nt=docTokens_(nd);
if(!nt.length||/^(дс|документ|договор|общее)$/.test(norm_(nd))){common.push({label:label,url:url});return}
if(docMatch_(nd,label,g(r,S.WORK))>0)strict.push({label:label,url:url})});
const idLinks=mergeLinks_((lk[3]||[]).concat(lk[4]||[]),linksIn_(String(r[S.ID1-1]||'')+NL_+String(r[S.ID2-1]||'')));
const pRec=payMap[norm_(ctr)+'|'+norm_(g(r,S.OBJ))+'|'+norm_(g(r,S.WORK))]||payMap[norm_(ctr)+'|'+norm_(g(r,S.WORK))]||{paidSum:0,advanceSum:0,advanceRemain:0,closedSum:0,closedExplicit:false,pendingIdSum:0,materialsSum:0,diffDs:0,ksClosures:[],payNote:''};
const performedNum=Math.round(nSum*(nPct/100)*100)/100,paidNum=pRec.paidSum||0;
const basisClosed=(pRec.ksClosures&&pRec.ksClosures.length)||pRec.closedExplicit||pRec.closedSum>0?pRec.closedSum:performedNum;
const idMissing=!idLinks.length&&state!=='done';
const idHoldback=idMissing&&basisClosed>0?Math.round(basisClosed*(CONTRACT_FRAMEWORK.ID_HOLDBACK_PCT/100)*100)/100:0;
const debtNum=Math.max(0,Math.round((paidNum+finedFactNum-basisClosed)*100)/100);
const toPayNum=Math.max(0,Math.round((basisClosed-paidNum-finedFactNum)*100)/100);
tPaid+=paidNum;tDebt+=debtNum;tPerf+=performedNum;
rows.push({rowNumber:idx+2,contractId:(g(r,S.CID)||contractId_(ctr,g(r,S.OBJ),g(r,S.WORK))),num:g(r,S.NUM),contractor:ctr,objectName:g(r,S.OBJ),workType:g(r,S.WORK),
startDate:dateStr_(r[S.START-1]),endDate:dateStr_(r[S.END-1]),
daysLeft:(state!=='done'&&/^-?\d+$/.test(g(r,S.LEFT)))?g(r,S.LEFT):'',
state:state,archive:arch,forecast:f,accrued:accrued,overContract:nSum>0&&accrued>nSum,
extDate:dateStr_(r[S.EXT-1]),prevPct:g(r,S.PREV),diffPct:g(r,S.DIFF),
currPct:cur||(state==='done'?'100%':''),currPctRaw:cur,currPctNum:nPct,stage:g(r,S.STAGE),
contractSum:sumStr,contractSumNum:nSum,performedNum:performedNum,paidNum:paidNum,
advanceSum:pRec.advanceSum||0,advanceRemain:pRec.advanceRemain||0,closedSum:pRec.closedSum||0,
pendingIdSum:pRec.pendingIdSum||0,materialsSum:pRec.materialsSum||0,diffDs:pRec.diffDs||0,
ksClosures:pRec.ksClosures||[],payNote:pRec.payNote||'',
idHoldback:idHoldback,debtNum:debtNum,toPayNum:toPayNum,
dsLinks:mergeLinks_(mergeLinks_(lk[0],linksIn_(r[S.DS-1])),strict),commonLinks:common,
dsNumberLabel:(strict.filter(l=>/дс\s*№?\s*\d|доп\.?\s*соглаш/i.test(l.label))[0]||{}).label||'',
photoLinks:mergeLinks_(lk[1],linksIn_(r[S.PHOTO-1])),
idLinks:idLinks,
penalties:{rate10:g(r,S.R10),rateAfter10:g(r,S.R10A),day10:g(r,S.D10),dayAfter10:g(r,S.D10A),
sum10:g(r,S.S10),sumAfter10:g(r,S.S10A),reportFineRate:g(r,S.FR),daysNoReport:g(r,S.DNR),
reportFineTotal:g(r,S.FT),finedFact:factStr,finedTotal:g(r,S.FTOT)},notes:g(r,S.NOTES)})});
return{rows:rows,totals:{count:rows.length,contractSum:sum,avgPercent:pc?ps/pc:0,finedFact:tf,finedCalc:tc,
paidTotal:tPaid,debtTotal:tDebt,performedTotal:tPerf,
byState:counts,forecastedCount:fc,forecastRiskCount:fr,
activeCount:rows.filter(r=>!r.archive).length,archiveCount:rows.filter(r=>r.archive).length}}},
update:function(a,p){return lock_(function(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.SUMMARY);
if(!sh)throw new Error('Лист «Справка» не найден.');
const row=rowOk_(p.rowNumber,sh),S=SC.SUM;
if(scoped_(a.role))throw new Error('Нет доступа к редактированию реестра.');
if(!inScope_(sh.getRange(row,S.CTR).getDisplayValue().trim(),a))throw new Error('Нет доступа к этой строке реестра.');
const spec={stage:{col:S.STAGE,kind:'text'},contractSum:{col:S.SUM,kind:'money'},currPct:{col:S.CUR,kind:'pct'},
endDate:{col:S.END,kind:'date'},extDate:{col:S.EXT,kind:'date'},notes:{col:S.NOTES,kind:'text'}};
if(normRole_(a.role)==='DEV_ROOT'){spec.contractor={col:S.CTR,kind:'text'};spec.objectName={col:S.OBJ,kind:'text'};
spec.workType={col:S.WORK,kind:'text'};spec.startDate={col:S.START,kind:'date'}}
const m=merge_(sh,row,spec,p,privileged_(a)&&p.allowOverwrite!==false),res=DAL.write(sh,row,m.updates);
SpreadsheetApp.flush();Audit.log(a,'Справка',row,'изменено полей','',String(res.written));
return{rowNumber:row,applied:res.written,written:res.written,skipped:res.skipped,conflicts:m.conflicts,
overwritten:m.overwritten,message:res.written?'Записано полей: '+res.written:'Значения уже актуальны — изменений не требуется'}})},
context:function(a){const rows=Registry.summary(a).rows||[],
mine=scoped_(a.role)?rows.filter(r=>inScope_(r.contractor,a)):rows,active=mine.filter(r=>!r.archive);
const contracts=active.map(r=>{let ds=r.dsNumberLabel||'';
if(!ds){const h=idLookup_(r.contractor,r.objectName,r.workType);if(h.num)ds=h.num}
return{contractor:r.contractor,city:r.objectName,workType:r.workType,stage:r.stage,dsNumber:ds,dsLinks:r.dsLinks,
endDate:r.endDate,daysLeft:r.daysLeft,penalties:r.penalties,contractSum:r.contractSum,
freeEdit:anytime_(a)||normRole_(a.role)==='DEV_ROOT',editDays:CONFIG.EDIT_DAYS}});
return{contractor:scoped_(a.role)?scopeName_(a):'',contracts:contracts,
framework:active.length?active[0].penalties:null,
archive:mine.filter(r=>r.archive).map(r=>({contractor:r.contractor,city:r.objectName,workType:r.workType,stage:r.stage}))}},
template:function(a,ctr,city,work){const effCtr=scoped_(a.role)?scopeName_(a):ctr;
if(!effCtr||!inScope_(effCtr,a))return null;
ctr=effCtr;const C=reportCtx_(),R=C.R;if(!C.blocks.length)return null;
const bs=C.blocks.slice(-30),from=bs[0].startRow,to=bs[bs.length-1].endRow;
const vals=C.sh.getRange(from,1,to-from+1,R.MAX).getDisplayValues();
for(let bi=bs.length-1;bi>=0;bi--){const b=bs[bi];
for(let r=b.endRow;r>=b.startRow;r--){const v=vals[r-from];if(!v)continue;
if(!hits_(String(v[R.CTR-1]||''),ctr))continue;
if(city&&norm_(v[R.CITY-1])!==norm_(city))continue;
if(work&&norm_(v[R.WORK-1])!==norm_(work))continue;
if(!String(v[R.DESC-1]||'').trim()&&!String(v[R.LOC-1]||'').trim())continue;
return{city:String(v[R.CITY-1]||'').trim(),workType:String(v[R.WORK-1]||'').trim(),
dsSection:String(v[R.DS-1]||'').trim(),location:String(v[R.LOC-1]||'').trim(),
crew:String(v[R.CREW-1]||'').trim(),equipment:String(v[R.EQ-1]||'').trim(),
workVolume:String(v[R.VOL-1]||'').trim(),workUnit:String(v[R.UNIT-1]||'').trim(),
peopleCount:String(v[R.PEOPLE-1]||'').trim(),fromDate:b.dateStr}}}
return null}};

/* ══════════ 03_ReportsAndAudit · расчёты и КС-2/КС-3 ══════════ */
function r2_(x){return Math.round((Number(x)||0)*100)/100}
function parseKsJson_(raw){
  let arr=[];
  if(Array.isArray(raw))arr=raw;
  else if(typeof raw==='string'&&raw.trim()){try{arr=JSON.parse(raw)}catch(e){arr=[]}}
  if(!Array.isArray(arr))return[];
  return arr.map((x,i)=>{
    const ks2=Math.max(0,num_(x.ks2Sum!=null?x.ks2Sum:x.ks2));
    const payRaw=x.ks3Pay!=null?num_(x.ks3Pay):(x.pay!=null?num_(x.pay):null);
    const offPct=x.offsetPct!=null?Math.max(0,Math.min(100,num_(x.offsetPct))):null;
    let offSum=x.offsetSum!=null?Math.max(0,num_(x.offsetSum)):null;
    let ks3Pay=0;
    if(payRaw!==null){ks3Pay=Math.max(0,r2_(payRaw));offSum=offSum!==null?offSum:Math.max(0,r2_(ks2-ks3Pay))}
    else if(offSum!==null){offSum=Math.min(ks2,offSum);ks3Pay=Math.max(0,r2_(ks2-offSum))}
    else if(offPct!==null){offSum=r2_(ks2*offPct/100);ks3Pay=Math.max(0,r2_(ks2-offSum))}
    else{offSum=0;ks3Pay=ks2}
    return{id:String(x.id||('ks'+(i+1))),num:String(x.num||('Закрытие №'+(i+1))),date:String(x.date||''),
    ks2Sum:r2_(ks2),offsetPct:ks2>0?r2_(offSum/ks2*100):0,offsetSum:r2_(offSum),ks3Pay:r2_(ks3Pay),paid:x.paid!==false,note:String(x.note||'')}});
}
function finCalc_(o){const sNum=num_(o.contractSumNum!=null?o.contractSumNum:o.sum);
const pNum=num_(o.completionPctNum!=null?o.completionPctNum:o.pct);
const perf=r2_(sNum*pNum/100);
const ks=parseKsJson_(o.ksClosures||o.ksJson);
const advSum=num_(o.advanceSum),pay1=num_(o.pay1),pay2=num_(o.pay2),pay3=num_(o.pay3);
const directPay=r2_(pay1+pay2+pay3);
const ks3Paid=r2_(ks.reduce((a,x)=>a+(x.paid!==false?num_(x.ks3Pay):0),0));
const ks3Pending=r2_(ks.reduce((a,x)=>a+(x.paid===false?num_(x.ks3Pay):0),0));
const payFromKs=r2_(ks3Paid+(o.includeDirectPay===true?directPay:0));
const ks2Total=r2_(ks.reduce((a,x)=>a+num_(x.ks2Sum),0));
const hasExplicitPay=advSum>0||pay1>0||pay2>0||pay3>0||ks.length>0||o.paidExplicit===true;
const paidSum=hasExplicitPay?r2_(advSum+(ks.length?payFromKs:directPay)):num_(o.paidSum);
const closedRawStr=o.closedKs2!==undefined&&o.closedKs2!==null?String(o.closedKs2).trim():'';
const hasClosedCell=closedRawStr!=='';
const closedExplicit=hasClosedCell?num_(o.closedKs2):0;
const closedSum=ks.length>0?ks2Total:(hasClosedCell?closedExplicit:(o.closedSumExplicit!==undefined&&o.closedSumExplicit!==null&&String(o.closedSumExplicit).trim()!==''?num_(o.closedSumExplicit):perf));
const effPayNonAdv=ks.length?payFromKs:directPay;
const calcOffset=Math.min(advSum,Math.max(0,r2_(closedSum-effPayNonAdv)));
const advOffset=ks.length>0?r2_(ks.reduce((a,x)=>a+num_(x.offsetSum),0)):calcOffset;
const advRemain=Math.max(0,r2_(advSum-advOffset));
const ffNum=num_(o.finedFactNum!=null?o.finedFactNum:o.finedFact);
const fcNum=num_(o.finedCalcNum!=null?o.finedCalcNum:o.finedCalc);
const pendingId=num_(o.pendingIdSum),materials=num_(o.materialsSum);
const debtSum=Math.max(0,r2_(paidSum+ffNum-closedSum));
const toPaySum=Math.max(0,r2_(closedSum-paidSum-ffNum));
const netProjected=r2_(closedSum+pendingId+materials-paidSum-ffNum);
return{performedSum:perf,advanceSum:advSum,advanceOffset:advOffset,advanceRemain:advRemain,
ks3PaidSum:ks.length?payFromKs:directPay,ks3PendingSum:ks3Pending,closedSum:closedSum,paidSum:paidSum,
finedFactNum:ffNum,finedCalcNum:fcNum,pendingIdSum:pendingId,materialsSum:materials,
debtSum:debtSum,toPaySum:toPaySum,netProjected:netProjected,ksClosures:ks}}
function finParse_(raw){const F=SC.FIN,blocks=[];let cur=null,kpis=null;
const g=(r,c)=>String(r[c-1]||'').trim();
for(let i=0;i<raw.length;i++){const r=raw[i],a=String(r[0]||'').trim(),b=String(r[1]||'').trim(),c=String(r[2]||'').trim();
if(a.toLowerCase().indexOf('поз.')>=0&&r[3]){kpis={totalPositions:a,totalContractSum:String(r[3]||'').trim(),
avgCompletion:String(r[5]||'').trim(),finedFactTotal:String(r[6]||'').trim(),
finedCalcTotal:String(r[8]||r[6]||'').trim()};continue}
if(a.indexOf('—')>=0&&!b&&!c){if(cur)blocks.push(cur);
const p=a.split('—');cur={title:a,contractor:String(p[0]||'').trim(),objectName:String(p[1]||'').trim(),items:[],totalRow:null};continue}
if(!cur)continue;
if(a==='№'&&b.toLowerCase().indexOf('объект')>=0)continue;
if(a.toUpperCase().indexOf('ИТОГО ПО ДОГОВОРУ')===0){
cur.totalRow={contractSum:g(r,F.SUM),completionPct:g(r,F.PCT),finedFact:g(r,F.FF),finedCalc:g(r,F.FC)};
blocks.push(cur);cur=null;continue}
if(a&&!isNaN(parseInt(a,10))&&(b||c)){const s=g(r,F.SUM),p=g(r,F.PCT);
if(/^#(N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!)/i.test(s))continue;
const sNum=num_(s);let pNum=num_(p);
if(p&&p.indexOf('%')<0&&pNum>0&&pNum<1)pNum=r2_(pNum*100);
const ffNum=num_(g(r,F.FF)),fcNum=num_(g(r,F.FC));
const rawAdv=r.length>=F.ADV?num_(g(r,F.ADV)):0;
const rawP1=r.length>=F.PAY1?num_(g(r,F.PAY1)):0;
const rawP2=r.length>=F.PAY2?num_(g(r,F.PAY2)):0;
const rawP3=r.length>=F.PAY3?num_(g(r,F.PAY3)):0;
const rawClosedStr=r.length>=F.CLOSED_KS2?g(r,F.CLOSED_KS2):'';
const rawClosed=rawClosedStr!==''?num_(rawClosedStr):0;
const rawKs=r.length>=F.KS_JSON?g(r,F.KS_JSON):'';
const rawPend=r.length>=F.PENDING_ID?num_(g(r,F.PENDING_ID)):0;
const rawMat=r.length>=F.MATERIALS?num_(g(r,F.MATERIALS)):0;
const rawDiff=r.length>=F.DIFF_DS?num_(g(r,F.DIFF_DS)):0;
const rawPaid=r.length>=F.PAID?num_(g(r,F.PAID)):0;
const ksParsed=parseKsJson_(rawKs);
const paidExplicit=rawAdv>0||rawP1>0||rawP2>0||rawP3>0||ksParsed.length>0;
const calc=finCalc_({contractSumNum:sNum,completionPctNum:pNum,paidSum:rawPaid,advanceSum:rawAdv,
pay1:rawP1,pay2:rawP2,pay3:rawP3,closedKs2:rawClosedStr,ksJson:rawKs,pendingIdSum:rawPend,
materialsSum:rawMat,finedFactNum:ffNum,finedCalcNum:fcNum});
cur.items.push({rowNumber:i+1,num:a,objectName:b,workType:c,contractSum:s,contractSumNum:sNum,
completionPct:p,completionPctNum:pNum,performedSum:calc.performedSum,startDate:dateStr_(r[F.START-1]),endDate:dateStr_(r[F.END-1]),
daysLeft:g(r,F.LEFT),finedFact:g(r,F.FF),finedCalc:g(r,F.FC),finedFactNum:ffNum,finedCalcNum:fcNum,stage:g(r,F.STAGE),
paidSum:calc.paidSum,paidRaw:r.length>=F.PAID?g(r,F.PAID):'',paidExplicit:paidExplicit,payNote:r.length>=F.PAY_NOTE?g(r,F.PAY_NOTE):'',
advanceSum:calc.advanceSum,advanceOffset:calc.advanceOffset,advanceRemain:calc.advanceRemain,
pay1:rawP1,pay2:rawP2,pay3:rawP3,closedKs2:rawClosedStr!==''?rawClosed:null,closedExplicit:rawClosedStr!=='',closedSum:calc.closedSum,ks3PaidSum:calc.ks3PaidSum,ks3PendingSum:calc.ks3PendingSum,
ksClosures:calc.ksClosures,pendingIdSum:calc.pendingIdSum,materialsSum:calc.materialsSum,diffDs:rawDiff,
debtSum:calc.debtSum,toPaySum:calc.toPaySum,netProjected:calc.netProjected,opsManaged:false})}}
if(cur)blocks.push(cur);
return{blocks:blocks,kpis:kpis}}
function finFromSummary_(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.SUMMARY),S=SC.SUM;
if(!sh||sh.getLastRow()<2)return[];
const vals=sh.getRange(2,1,sh.getLastRow()-1,Math.max(sh.getLastColumn(),S.NOTES)).getDisplayValues(),
g=(r,c)=>String(r[c-1]||'').trim(),out=[];
vals.forEach(r=>{const c=g(r,S.CTR);if(!c||/^(итого|работы завершены)/i.test(c))return;
const raw=g(r,S.CUR),n=num_(raw);
out.push({contractor:c,objectName:g(r,S.OBJ),workType:g(r,S.WORK),contractSum:num_(g(r,S.SUM)),
pct:raw.indexOf('%')>=0?n/100:(n>1?n/100:n),start:ruDate_(g(r,S.START))||'',end:ruDate_(g(r,S.END))||'',
daysLeft:g(r,S.LEFT),finedFact:num_(g(r,S.FF)),finedCalc:num_(g(r,S.S10))+num_(g(r,S.S10A)),
stage:g(r,S.STAGE)||'В работе'})});
return out}
function finWriteGroup_(sh,start,group){const n=group.items.length;
if(!n)throw new Error('Пустой блок расчётов.');
const lines=[[group.title,'','','','','','','','','',''],
['№','Объект','Вид работ','Сумма договора','Выполнение, %','Начало','Окончание','Осталось дн.','Штраф факт','Неустойка расчёт','Стадия']];
const first=start+2,last=start+1+n;
group.items.forEach((it,i)=>lines.push([i+1,it.objectName||'',it.workType||'',it.contractSum||'',it.pct||0,
it.start||'',it.end||'',it.daysLeft||'',it.finedFact||0,it.finedCalc||0,it.stage||'В работе']));
lines.push(['ИТОГО ПО ДОГОВОРУ','','','=SUM(D'+first+':D'+last+')',
'=IFERROR(SUMPRODUCT(D'+first+':D'+last+',E'+first+':E'+last+')/SUM(D'+first+':D'+last+'),0)',
'','','','=SUM(I'+first+':I'+last+')','=SUM(J'+first+':J'+last+')','']);
DAL.rows(sh,start+lines.length-1);
sh.getRange(start,1,lines.length,11).setValues(lines);
sh.getRange(start,1,1,11).setFontWeight('bold').setBackground('#EDE7F6');
sh.getRange(start+1,1,1,11).setFontWeight('bold').setBackground('#F1F5F9');
sh.getRange(first,4,n,1).setNumberFormat('#,##0" ₽"');sh.getRange(first,5,n,1).setNumberFormat('0.0%');
sh.getRange(first,6,n,2).setNumberFormat(CONFIG.DF);sh.getRange(first,9,n,2).setNumberFormat('#,##0" ₽"');
const tr=start+lines.length-1;
sh.getRange(tr,1,1,11).setFontWeight('bold');sh.getRange(tr,4).setNumberFormat('#,##0" ₽"');
sh.getRange(tr,5).setNumberFormat('0.0%');sh.getRange(tr,9,1,2).setNumberFormat('#,##0" ₽"');
return tr}
function finKpi_(sh,force){if(sh.getLastRow()<2)return;
const a1=String(sh.getRange(1,1).getDisplayValue()||'');
if(!force&&a1.toLowerCase().indexOf('поз.')<0)return;
const items=finParse_(sh.getRange(1,1,sh.getLastRow(),Math.max(sh.getLastColumn(),SC.FIN.MAX)).getDisplayValues())
.blocks.reduce((a,b)=>a.concat(b.items),[]);
const total=items.reduce((s,i)=>s+i.contractSumNum,0),done=items.reduce((s,i)=>s+i.contractSumNum*i.completionPctNum/100,0);
const fact=items.reduce((s,i)=>s+num_(i.finedFact),0),calc=items.reduce((s,i)=>s+num_(i.finedCalc),0);
sh.getRange(1,1,1,11).setValues([['Итого поз.: '+items.length,'','',total,'',total>0?done/total:0,fact,'',calc,'','']]);
sh.getRange(1,1,1,11).setFontWeight('bold').setBackground('#F8F9FC');
sh.getRange(1,4).setNumberFormat('#,##0" ₽"');sh.getRange(1,6).setNumberFormat('0.0%');
sh.getRange(1,7).setNumberFormat('#,##0" ₽"');sh.getRange(1,9).setNumberFormat('#,##0" ₽"')}
function finEnsureHeaders_(sh,row){const F=SC.FIN;DAL.cols(sh,F.MAX);
let hdrRow=-1;
for(let r=row-1;r>=1;r--){const a=String(sh.getRange(r,1).getDisplayValue()||'').trim();if(a==='№'){hdrRow=r;break}if(a.indexOf('—')>=0)break}
if(hdrRow<1)return;
const hdrs=[[F.PAID,'Оплачено КА'],[F.PAY_NOTE,'Комментарий взаиморасчётов'],[F.ADV,'Сумма аванса'],
[F.PAY1,'Оплата 1'],[F.PAY2,'Оплата 2'],[F.PAY3,'Оплата 3'],[F.CLOSED_KS2,'Закрыто КС-2'],
[F.KS_JSON,'КС-2/КС-3 JSON'],[F.PENDING_ID,'ИД на проверке'],[F.MATERIALS,'Материалы к зачёту'],[F.DIFF_DS,'Разница с ДС']];
hdrs.forEach(h=>{if(!String(sh.getRange(hdrRow,h[0]).getDisplayValue()||'').trim()){
sh.getRange(hdrRow,h[0]).setValue(h[1]).setFontWeight('bold').setBackground('#F1F5F9')}})}
const Finance={
get:function(a){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.FINANCE);
const canInit=!!(a&&a.permissions&&(a.permissions.can_edit_finance||a.role==='DEV_ROOT'));
const empty={visible:false,kpis:null,blocks:[],empty:true,canInit:canInit,
message:'Лист «Расчеты» ещё не заполнен. Уполномоченный пользователь может сформировать его из «Справки» одной кнопкой.'};
if(!sh||sh.getLastRow()<2)return empty;
const parsed=finParse_(cached_('fin_raw',function(){
return sh.getRange(1,1,sh.getLastRow(),Math.max(sh.getLastColumn(),SC.FIN.MAX)).getDisplayValues()},120));
if(!parsed.blocks.length)return empty;
const unmatchedOps=[];finApply_(parsed.blocks,unmatchedOps);
const sc=scoped_(a.role),vis=sc?parsed.blocks.filter(b=>inScope_(b.contractor,a)):parsed.blocks;
const items=vis.reduce((x,b)=>x.concat(b.items||[]),[]);
const total=items.reduce((s,i)=>s+(i.contractSumNum||0),0),
done=items.reduce((s,i)=>s+(i.contractSumNum||0)*(i.completionPctNum||0)/100,0),
totalPaid=items.reduce((s,i)=>s+(i.paidSum||0),0),
advanceTotal=items.reduce((s,i)=>s+(i.advanceSum||0),0),
advanceRemainTotal=items.reduce((s,i)=>s+(i.advanceRemain||0),0),
closedTotal=items.reduce((s,i)=>s+(i.closedSum||0),0),
pendingIdTotal=items.reduce((s,i)=>s+(i.pendingIdSum||0),0),
materialsTotal=items.reduce((s,i)=>s+(i.materialsSum||0),0),
finedFactTotal=items.reduce((s,i)=>s+(i.finedFactNum||0),0),
debtTotal=items.reduce((s,i)=>s+(i.debtSum||0),0),
toPayTotal=items.reduce((s,i)=>s+(i.toPaySum||0),0);
return{visible:vis.length>0||!sc,empty:false,canInit:canInit,
kpis:{contractCount:items.length,totalContractSum:total,completedActs:done,paid:totalPaid,
advanceTotal:advanceTotal,advanceRemainTotal:advanceRemainTotal,closedTotal:closedTotal,
pendingIdTotal:pendingIdTotal,materialsTotal:materialsTotal,finedFactTotal:finedFactTotal,
debtTotal:debtTotal,toPayTotal:toPayTotal,
remaining:Math.max(0,total-done),overallPct:total>0?done/total*100:0,raw:sc?null:parsed.kpis},blocks:vis,unmatchedOps:sc?[]:unmatchedOps}},
update:function(a,p){p=p||{};return lock_(function(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.FINANCE);
if(!sh)throw new Error('Лист «Расчеты» не найден.');
if(scoped_(a.role))throw new Error('Нет доступа к редактированию расчётов.');
const row=rowOk_(p.rowNumber,sh),F=SC.FIN;
const aVal=String(sh.getRange(row,1).getDisplayValue()||'').trim();
if(!aVal||isNaN(parseInt(aVal,10))||/^итого/i.test(aVal))throw new Error('Редактировать можно только строки позиций договора.');
const extKeys=['paidSum','payNote','advanceSum','pay1','pay2','pay3','closedKs2','ksJson','pendingIdSum','materialsSum','diffDs'];
const touchesExt=extKeys.some(k=>p[k]!==undefined);
if(touchesExt)finEnsureHeaders_(sh,row);
const spec={objectName:{col:F.OBJ,kind:'text'},workType:{col:F.WORK,kind:'text'},
contractSum:{col:F.SUM,kind:'money'},completionPct:{col:F.PCT,kind:'pct'},
startDate:{col:F.START,kind:'date'},endDate:{col:F.END,kind:'date'},stage:{col:F.STAGE,kind:'text'},
paidSum:{col:F.PAID,kind:'money'},finedFact:{col:F.FF,kind:'money'},finedCalc:{col:F.FC,kind:'money'},
payNote:{col:F.PAY_NOTE,kind:'text'},advanceSum:{col:F.ADV,kind:'money'},
pay1:{col:F.PAY1,kind:'money'},pay2:{col:F.PAY2,kind:'money'},pay3:{col:F.PAY3,kind:'money'},
closedKs2:{col:F.CLOSED_KS2,kind:'money'},ksJson:{col:F.KS_JSON,kind:'text'},
pendingIdSum:{col:F.PENDING_ID,kind:'money'},materialsSum:{col:F.MATERIALS,kind:'money'},
diffDs:{col:F.DIFF_DS,kind:'money'}};
const m=merge_(sh,row,spec,p,privileged_(a)&&p.allowOverwrite!==false),res=DAL.write(sh,row,m.updates);
let clearedOps=0;
if(p.clearOps===true&&touchesExt&&typeof finArchiveOpsForRow_==='function'){clearedOps=finArchiveOpsForRow_(row,a)}
if(res.written>0||clearedOps>0){try{const mCols=[F.SUM,F.FF,F.FC,F.PAID,F.ADV,F.PAY1,F.PAY2,F.PAY3,F.CLOSED_KS2,F.PENDING_ID,F.MATERIALS,F.DIFF_DS];
mCols.forEach(c=>{if(m.updates[c]!==undefined)sh.getRange(row,c).setNumberFormat('#,##0" ₽"')});
if(m.updates[F.KS_JSON]!==undefined)sh.getRange(row,F.KS_JSON).setNumberFormat('@');
finKpi_(sh,false)}catch(e){}
bumpData_()}
SpreadsheetApp.flush();Audit.log(a,'Расчеты',row,'изменено полей','',String(res.written)+(clearedOps?' · архивировано операций: '+clearedOps:''));
return{rowNumber:row,applied:res.written,written:res.written,skipped:res.skipped,clearedOps:clearedOps,conflicts:m.conflicts,
overwritten:m.overwritten,message:res.written?'Записано полей: '+res.written:'Значения уже актуальны — изменений не требуется'}})},
init:function(a,force){return lock_(function(){if(scoped_(a.role))throw new Error('Нет доступа к формированию расчётов.');const ss=DAL.ss();let sh=ss.getSheetByName(CONFIG.SHEETS.FINANCE);
const rows=finFromSummary_();
if(!rows.length)throw new Error('В «Справке» нет строк договоров — формировать нечего.');
if(sh&&sh.getLastRow()>0){
const parsed=finParse_(sh.getRange(1,1,sh.getLastRow(),Math.max(sh.getLastColumn(),11)).getDisplayValues());
if(parsed.blocks.length&&!force)throw new Error('Лист «Расчеты» уже содержит блоки договоров.');
if(!force)throw new Error('Лист «Расчеты» не пуст, но блоков не найдено. Подтвердите перезапись.');
sh.clear()}else if(!sh)sh=ss.insertSheet(CONFIG.SHEETS.FINANCE);
const groups=[],map={};
rows.forEach(r=>{const k=r.contractor+' — '+r.objectName;
if(!map[k]){map[k]={title:k,items:[]};groups.push(map[k])}map[k].items.push(r)});
let r=3;groups.forEach(g=>{r=finWriteGroup_(sh,r,g)+2});
finKpi_(sh,true);sh.setFrozenRows(1);SpreadsheetApp.flush();bumpData_();
Log.act(a,'FINANCE_INIT','Блоков: '+groups.length);
return Finance.get(a)})}};

/* ══════════ 03_ReportsAndAudit · приём и ПРАВКА отчётов ══════════ */
function weeklySheet_(){return DAL.sheet(CONFIG.SHEETS.WEEKLY,['Дата сдачи','Период с','Период по','Подрядчик','Объект / Договор','Ключевые итоги','План на неделю','Риски / Проблемы','Ссылки','Автор','Время'])}
const Report={
get:function(a,req){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT),td=today_();
if(!sh)return{todayDate:td,selectedDate:td,availableDates:[td],cards:[],archiveCards:[],submittedCount:0,
missingContractors:[],silent:[],expiring:[],activeContracts:0,weekly:[]};
const bs=cached_('blocks',function(){return blocks_(sh)},120);
const dates=bs.slice().sort((x,y)=>ruDate_(y.dateStr)-ruDate_(x.dateStr)).map(b=>b.dateStr);
const sel=req&&dates.indexOf(req)>=0?req:(dates[0]||td);
const snap=snapshot_(sh),sumRows=Registry.summary(a).rows||[],active=sumRows.filter(r=>!r.archive);
const out=assembleDay_(a,sel,snap,sumRows,active,td,true);
out.availableDates=dates.length?dates:[td];
out.weekly=Report.weekly(a);
return out},
window:function(a,days){const n=Math.min(30,Math.max(1,parseInt(days,10)||CONFIG.PREFETCH));
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)return{days:{},dates:[]};
const bs=blocks_(sh).slice().sort((x,y)=>ruDate_(y.dateStr)-ruDate_(x.dateStr)).slice(0,n);
const snap=snapshot_(sh),td=today_(),sumRows=Registry.summary(a).rows||[],active=sumRows.filter(r=>!r.archive);
const weekly=Report.weekly(a),dates=bs.map(b=>b.dateStr),out={};
bs.forEach((b,i)=>{const d=assembleDay_(a,b.dateStr,snap,sumRows,active,td,i===0);
d.availableDates=dates;d.weekly=i===0?weekly:[];out[b.dateStr]=d});
return{days:out,dates:dates}},
index:function(a){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)return{dates:[],latest:''};
const snap=snapshot_(sh),R=SC.REPORT;
const ds=(snap.dates||[]).slice().sort((x,y)=>ruDate_(y)-ruDate_(x));
const out=ds.map(d=>{const rows=(snap.byDate[d]||{}).rows||[];let n=0,vis=0;
rows.forEach(r=>{const ok=inScope_(String(r.raw[R.CTR-1]||''),a);if(ok)vis++;if(r.filled&&ok)n++});
return{date:d,rows:scoped_(a.role)?vis:rows.length,reports:n}});
const w=out.filter(x=>x.reports>0);
return{dates:out,latest:w.length?w[0].date:((out[0]||{}).date||'')}},
day:function(a,date){if(!ruOk_(date))throw new Error('Некорректная дата: '+date);
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)return{date:date,cards:[],archiveCards:[],blockExists:false};
const snap=snapshot_(sh);
let sum=[];try{sum=Registry.summary(a).rows||[]}catch(e){}
const d=assembleDay_(a,date,snap,sum,sum.filter(r=>!r.archive),today_(),false);
return{date:date,cards:d.cards||[],archiveCards:d.archiveCards||[],blockExists:!!snap.byDate[date]}},
weekly:function(a){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.WEEKLY);
if(!sh||sh.getLastRow()<2)return[];
const W=SC.WEEK,from=Math.max(2,sh.getLastRow()-199);
const d=sh.getRange(from,1,sh.getLastRow()-from+1,W.MAX).getDisplayValues().reverse(),
g=(r,c)=>String(r[c-1]||'').trim(),out=[];
d.forEach((r,i)=>{const ctr=g(r,W.CTR);if(!ctr||!inScope_(ctr,a))return;
out.push({rowNumber:from+(d.length-1-i),createdAt:g(r,W.AT),periodFrom:dateStr_(r[W.FROM-1]),
periodTo:dateStr_(r[W.TO-1]),contractor:ctr,objectContract:g(r,W.OBJ),summary:g(r,W.SUM),
plan:g(r,W.PLAN),risks:g(r,W.RISK),links:g(r,W.LINKS),author:g(r,W.AUTHOR),time:g(r,W.TIME)})});
return out},
submitDaily:function(a,p){
const rid=clean_(p.requestId||'',80),key=rid?idemKey_('daily',a.token,rid):'';
if(key){const c=idemRead_(key);if(c)return c}
return lock_(function(){if(key){const c=idemRead_(key);if(c)return c}
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Лист «Отчет» не найден.');
layout_(sh);
const R=SC.REPORT,ctr=scoped_(a.role)?scopeName_(a):sheetText_(p.contractor||'',200);
if(!ctr)throw new Error(scoped_(a.role)?'Для этой роли не задана привязка к подрядчику.':'Не указан подрядчик.');
if(scoped_(a.role)&&!inScope_(ctr,a))throw new Error('Нет доступа к сдаче отчёта другого подрядчика.');
const date=clean_(p.date||'',20)||today_();
assertDate_(date);
if(!canEditReport_(a,ctr,date))
throw new Error('Нет права сдавать отчёт за '+date+'. Окно правки закрыто — попросите разработчика выдать свободную правку.');
const city=sheetText_(p.city||'',200),work=sheetText_(p.workType||'',200),ds=sheetText_(p.dsSection||'',200),
desc=sheetText_(p.workDescription||p.dailyNotes||'',3500);
if(!city||!work)throw new Error('Укажите город / объект и вид работ.');
if(!desc)throw new Error('Опишите, какие работы фактически выполнены за смену.');
let people='';
if(String(p.peopleCount==null?'':p.peopleCount).trim()!==''){
const n=Number(String(p.peopleCount).replace(',','.'));
if(!isFinite(n)||n<0||n>1000)throw new Error('Численность людей должна быть числом от 0 до 1000.');
people=Math.round(n)}
const v=Fraud.check(a,Object.assign({},p,{date:date,peopleCount:people}),{ctr:ctr,workType:work,vorNames:p.vorNames||[]});
if(!p.hasPhotos&&p.noPhotoAck!==true)throw new Error('NO_PHOTO_CONFIRM');
const g=v.graph,block=ensureBlock_(a,date),maxC=Math.max(sh.getLastColumn(),R.MAX);
const vals=sh.getRange(block.startRow,1,block.endRow-block.startRow+1,maxC).getDisplayValues();
let row=findRow_(vals,block.startRow,ctr,city,work);
if(row===-2)throw new Error('Найдено несколько подходящих строк. Уточните объект и вид работ.');
if(row===-1){const ins=block.endRow;
sh.insertRowsAfter(ins,1);row=ins+1;
sh.getRange(ins,1,1,maxC).copyTo(sh.getRange(row,1,1,maxC),SpreadsheetApp.CopyPasteType.PASTE_FORMAT,false);
sh.getRange(row,1,1,maxC).clearContent();
sh.getRange(row,R.CTR).setNumberFormat('@').setValue(guard_(ctr));
sh.getRange(row,R.CITY).setNumberFormat('@').setValue(guard_(city));
sh.getRange(row,R.WORK).setNumberFormat('@').setValue(guard_(work));
const h=row-block.startRow+1,dr=sh.getRange(block.startRow,R.DATE,h,1);
dr.breakApart();dr.clearContent();sh.getRange(block.startRow,R.DATE).setValue(date);
dr.mergeVertically().setVerticalAlignment('middle').setHorizontalAlignment('center');
if(typeof _blk==='object')Object.keys(_blk).forEach(x=>delete _blk[x]);
if(typeof _snap==='object')Object.keys(_snap).forEach(x=>delete _snap[x]);
renumber_(sh)}
const loc=sheetText_(p.location||'',500),issue=sheetText_(p.nonBlockIssues||'',500),
issuePlan=sheetText_(p.nonBlockPlan||'',500),docs=sheetText_(p.correspondence||'',1000),
crew=sheetText_(p.crew||'',1500),eq=sheetText_(p.equipment||'',1500),
vol=sheetText_(p.workVolume||'',100),unit=sheetText_(p.workUnit||'',50);
const before=sh.getRange(row,1,1,R.MAX).getDisplayValues()[0],up={};
if(loc)up[R.LOC]=loc;
up[R.MOVE]=g.canonical;
up[R.REASON]=g.shift?sheetText_(p.delayReason||g.label||'',500):'';
up[R.PLAN]=g.shift?sheetText_(p.delayPlan||'',500):'';
if(issue)up[R.ISSUE]=issue;
if(issuePlan)up[R.IPLAN]=issuePlan;
if(docs)up[R.CORR]=docs;
if(ds)up[R.DS]=ds;
if(people!=='')up[R.PEOPLE]=people;
if(crew)up[R.CREW]=crew;
if(eq)up[R.EQ]=eq;
if(vol)up[R.VOL]=vol;
if(unit)up[R.UNIT]=unit;
up[R.DESC]=desc;
const reportId='RWB-'+Utilities.getUuid();
up[R.RID]=reportId;up[R.AT]=now_();up[R.AUTHOR]=a.label;up[R.ROLE]=a.role;
DAL.write(sh,row,up);
const lines=['['+time_()+'] '+work+(ds?' / '+ds:'')];
const res=[people!==''?people+' чел.':'',crew,eq].filter(Boolean).join('; ');
if(res)lines.push('Ресурсы: '+res);
if(vol||unit)lines.push('Объём: '+[vol,unit].filter(Boolean).join(' '));
lines.push('Выполнено: '+desc);
if(!p.hasPhotos)lines.push('Сдан без фото'+(p.noPhotoReason?' (причина: '+clean_(p.noPhotoReason,200)+')':' (подтверждено подрядчиком)'));
DAL.append(sh,row,R.NOTES,lines.join(NL_),20000);
if(!p.hasPhotos)appendFlag_(sh,row,'Сдан без фото'+(p.noPhotoReason?': '+clean_(p.noPhotoReason,200):''));
v.memos.forEach(m=>appendFlag_(sh,row,m));
if(v.outOfDs){appendFlag_(sh,row,'Вне ДС: зафиксировано в Реестре');
try{VOR.logDev(a,[{sheet:ds||work||city,rowNumber:row,name:desc.slice(0,140),type:'out_ds',project:0,
fact:num_(vol)||1,delta:num_(vol)||1,unit:unit||'ед.'}])}catch(e){}}
v.warnings.forEach(w=>appendFlag_(sh,row,'Отмечено расхождение: '+w.title));
Audit.diff(a,'Отчет (ежедневный)',row,
{location:before[R.LOC-1],scheduleMove:before[R.MOVE-1],issues:before[R.ISSUE-1],desc:before[R.DESC-1]},
{location:loc||before[R.LOC-1],scheduleMove:g.canonical,issues:issue||before[R.ISSUE-1],desc:desc});
SpreadsheetApp.flush();bumpData_();
try{highlightToday_()}catch(e){}
const result={reportId:reportId,targetRow:row,reportDate:date,graph:g,warnings:v.warnings,memos:v.memos,
outOfDs:!!v.outOfDs,noPhoto:!p.hasPhotos,drivePath:CONFIG.DRIVE_ROOT+' / '+city+' / '+ctr};
if(key)idemSave_(key,result);
Log.act(a,'DAILY_REPORT',date+' / '+ctr+' / '+reportId+(v.outOfDs?' / Вне ДС':''));
return result})},
uploadPhoto:function(a,p){
const rid=clean_(p.requestId||'',80),key=rid?idemKey_('photo',a.token,rid):'';
if(key){const c=idemRead_(key);if(c)return c}
return lock_(function(){if(key){const c=idemRead_(key);if(c)return c}
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Лист «Отчет» не найден.');
layout_(sh);
const R=SC.REPORT,bs=blocks_(sh);
if(!bs.length)throw new Error('Журнал «Отчет» пуст.');
const start=bs[0].startRow,lr=sh.getLastRow(),vals=sh.getRange(start,1,lr-start+1,R.MAX).getDisplayValues();
let row=parseInt(p.rowNumber,10)||0;
const want=clean_(p.reportId||'',80);
if(want){const r=rowByRid_(sh,want);if(r)row=r;else throw new Error('Отчёт с указанным ID не найден в журнале.')}
if(!row||row<start||row>lr)throw new Error('Не указана строка журнала для фото.');
const b=bs.filter(x=>row>=x.startRow&&row<=x.endRow)[0];
if(!b)throw new Error('Строка не относится ни к одному дневному блоку.');
const v=vals[row-start],date=b.dateStr,ctr=String(v[R.CTR-1]||'').trim(),city=String(v[R.CITY-1]||'').trim(),
work=String(v[R.WORK-1]||'').trim(),ds=String(v[R.DS-1]||'').trim();
if(!ctr)throw new Error('В строке журнала не указан подрядчик.');
if(scoped_(a.role)&&!inScope_(ctr,a))throw new Error('Нет доступа к фото другого подрядчика.');
if(!canEditReport_(a,ctr,date))throw new Error('Нет права дополнять этот отчёт фото.');
const b64=String(p.base64||'').replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/,'');
if(!b64)throw new Error('Пустое изображение.');
if(b64.length>CONFIG.MAX_B64)throw new Error('Размер изображения превышает лимит.');
if(!/^[A-Za-z0-9+/]+={0,2}$/.test(b64))throw new Error('Некорректный формат изображения.');
const mime=String(p.mimeType||'').toLowerCase();
if(!/^image\/(jpeg|jpg|png|webp)$/.test(mime))throw new Error('Недопустимый тип файла.');
const bytes=Utilities.base64Decode(b64);
if(!bytes||bytes.length>CONFIG.PHOTO_BYTES)throw new Error('Файл превышает 5 МБ.');
const sig=[];for(let i=0;i<Math.min(bytes.length,12);i++)sig.push((Number(bytes[i])+256)%256);
const okJ=sig.length>=3&&sig[0]===255&&sig[1]===216&&sig[2]===255,okP=sig.length>=4&&sig[0]===137&&sig[1]===80&&sig[2]===78&&sig[3]===71,
okW=sig.length>=12&&sig[0]===82&&sig[1]===73&&sig[2]===70&&sig[8]===87&&sig[9]===69&&sig[10]===66&&sig[11]===80;
if(!(okJ||okP||okW))throw new Error('Содержимое файла не похоже на JPG, PNG или WebP.');
const existing=rowPhotos_(v);
if(existing.length>=CONFIG.PHOTO_MAX)throw new Error('Для одного отчёта можно добавить не более 20 фотографий.');
const idx=existing.length+1,caption=clean_(String(p.caption||'').replace(/[\r\n]+/g,' '),300);
const nm=clean_(String(p.fileName||'photo.jpg').replace(/[\\/:*?"<>|]/g,'_'),100)||'photo.jpg';
const finalName=date.replace(/\./g,'-')+'_'+idx+'_'+nm.replace(/^\d{2}-\d{2}-\d{4}_\d+_?/,'');
const saved=Drive.savePhoto({city:city,ctr:ctr,ds:ds,work:work},bytes,mime,finalName);
const url='https://drive.google.com/uc?export=view&id='+saved.file.getId();
DAL.append(sh,row,R.NOTES,'Фото '+idx+': '+url+(caption?' — '+caption:''),20000);
if(!String(v[R.RID-1]||'').trim()){
sh.getRange(row,R.RID).setNumberFormat('@').setValue('RWB-'+Utilities.getUuid());
sh.getRange(row,R.AT).setNumberFormat('@').setValue(now_());
sh.getRange(row,R.AUTHOR).setNumberFormat('@').setValue(a.label);
sh.getRange(row,R.ROLE).setNumberFormat('@').setValue(a.role)}
const ids=existing.map(x=>x.id),caps={};
existing.forEach(x=>{if(x.caption)caps[x.id]=x.caption});
ids.push(saved.file.getId());if(caption)caps[saved.file.getId()]=caption;
writePhotoColumn_(sh,row,ids.map(id=>({id:id,fullUrl:'https://drive.google.com/uc?export=view&id='+id,caption:caps[id]||''})));
const safeExif=ruOk_(p.exifDate)?String(p.exifDate).trim():'';
if(safeExif&&Math.abs(days_(safeExif,date))>CONFIG.EXIF_TOL){
appendFlag_(sh,row,'Дата съёмки файла отличается от даты отчёта ('+safeExif+')');
Audit.log(a,'Фото',saved.file.getId(),'EXIF',date,safeExif,'Дата съёмки отличается от даты отчёта')}
SpreadsheetApp.flush();bumpData_();
const result={fileId:saved.file.getId(),url:url,caption:caption,index:idx,folder:saved.folder.getName(),exifDate:safeExif};
if(key)idemSave_(key,result);
Log.act(a,'PHOTO_UPLOAD',date+' / '+ctr+' / '+saved.folder.getName());
return result})},
conclusion:function(a,p){return lock_(function(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Лист «Отчет» не найден.');
const r=rowOk_(p.rowNumber,sh),R=SC.REPORT,ctr=sh.getRange(r,R.CTR).getDisplayValue().trim();
const b=blocks_(sh).filter(x=>r>=x.startRow&&r<=x.endRow)[0];
if(scoped_(a.role)&&!inScope_(ctr,a))throw new Error('Нет доступа к выводу другого подрядчика.');
if(!(normRole_(a.role)==='DEV_ROOT'||a.permissions.can_edit_conclusion||canEditReport_(a,ctr,b?b.dateStr:today_())))
throw new Error('Нет права записывать вывод по этой строке.');
const text=clean_(p.conclusion||'',1000),before=sh.getRange(r,R.CONC).getDisplayValue();
const res=DAL.write(sh,r,{[R.CONC]:text});
if(ctr)syncConc_(ctr,sh.getRange(r,R.CITY).getDisplayValue().trim(),sh.getRange(r,R.WORK).getDisplayValue().trim(),text);
SpreadsheetApp.flush();if(res.written>0)bumpData_();Audit.log(a,'Общий вывод',r,'текст',before,text);
return{success:true,written:res.written,message:res.written?'Вывод записан':'Текст уже актуален'}})},
/* ПРАВКА СТАРОГО ОТЧЁТА: права, поиск строки, каноническое слияние, факт записи */
updateRow:function(a,p){
const rid=clean_(p.requestId||'',80),key=rid?idemKey_('edit',a.token,rid):'';
if(key){const c=idemRead_(key);if(c)return c}
return lock_(function(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Лист «Отчет» не найден.');
layout_(sh);
const R=SC.REPORT;
let row=parseInt(p.rowNumber,10)||0;
const reportId=clean_(p.reportId||'',80);
if(reportId){const r=rowByRid_(sh,reportId);if(r)row=r}
if(!row)throw new Error('Не указана строка журнала для правки.');
row=rowOk_(row,sh);
const t=c=>({col:c,kind:'text'});
const spec={location:t(R.LOC),scheduleMove:t(R.MOVE),delayReason:t(R.REASON),delayPlan:t(R.PLAN),
nonBlockIssues:t(R.ISSUE),nonBlockPlan:t(R.IPLAN),correspondence:t(R.CORR),dailyNotes:t(R.NOTES),
conclusion:t(R.CONC),dsSection:t(R.DS),peopleCount:t(R.PEOPLE),crew:t(R.CREW),equipment:t(R.EQ),
workVolume:t(R.VOL),workUnit:t(R.UNIT),workDescription:t(R.DESC)};
const origCtr=sh.getRange(row,R.CTR).getDisplayValue().trim();
if(scoped_(a.role)&&!inScope_(origCtr,a))throw new Error('Нет доступа к отчёту другого подрядчика.');
const scopeFilter=scoped_(a.role)?((rr,rowArr)=>inScope_(String((rowArr&&rowArr[R.CTR-1])||sh.getRange(rr,R.CTR).getDisplayValue()||'').trim(),a)):null;
const healed=healRow_(sh,row,spec,p,scopeFilter),moved=healed!==row;row=healed;
const ctr=sh.getRange(row,R.CTR).getDisplayValue().trim();
if(scoped_(a.role)&&!inScope_(ctr,a))throw new Error('Нет доступа к отчёту другого подрядчика.');
const b=blocks_(sh).filter(x=>row>=x.startRow&&row<=x.endRow)[0],dateStr=b?b.dateStr:today_();
if(!canEditReport_(a,ctr,dateStr))
throw new Error('Нет права править этот отчёт. '+(!inScope_(ctr,a)?'Отчёт другого подрядчика.':
'Окно правки закрыто — попросите разработчика выдать свободную правку.'));
if(p.scheduleMove!==undefined){const g=GN.parse(p.scheduleMove);p.scheduleMove=g.canonical;
if(!g.shift){p.delayReason='';p.delayPlan=''}else if(!p.delayReason)p.delayReason=g.label}
const before=sh.getRange(row,1,1,R.MAX).getDisplayValues()[0];
const m=merge_(sh,row,spec,p,privileged_(a)&&p.allowOverwrite!==false);
const res=DAL.write(sh,row,m.updates);
if(m.updates[R.CONC]!==undefined&&ctr)
syncConc_(ctr,sh.getRange(row,R.CITY).getDisplayValue().trim(),sh.getRange(row,R.WORK).getDisplayValue().trim(),String(p.conclusion||'').trim());
SpreadsheetApp.flush();bumpData_();
const after=sh.getRange(row,1,1,R.MAX).getDisplayValues()[0];
const changedFields=Object.keys(m.updates).map(Number);
Audit.diff(a,'Отчет (правка)',row,
{location:before[R.LOC-1],scheduleMove:before[R.MOVE-1],workVolume:before[R.VOL-1],workDescription:before[R.DESC-1]},
{location:after[R.LOC-1],scheduleMove:after[R.MOVE-1],workVolume:after[R.VOL-1],workDescription:after[R.DESC-1]});
if(m.overwritten.length)Audit.log(a,'Отчет (правка)',row,'перезапись поверх изменений','',
m.overwritten.map(o=>o.field+': '+o.now+' → '+o.mine).join('; '));
let fresh=null;
try{const d=Report.day(a,dateStr);
fresh=(d.cards||[]).concat(d.archiveCards||[]).filter(c=>c.rowNumber===row)[0]||null}catch(e){}
const msg=res.written?
('Записано полей: '+res.written+(moved?' · строка найдена автоматически':'')+
(m.overwritten.length?' · перезаписано поверх изменений: '+m.overwritten.length:'')):
(m.conflicts.length?'Конфликт версий: строку изменили в таблице. Обновите данные и повторите.':
'Значения уже актуальны — изменений не требуется');
const out={rowNumber:row,reportDate:dateStr,applied:res.written,written:res.written,skipped:res.skipped,
conflicts:m.conflicts,overwritten:m.overwritten,rowMoved:moved,changedColumns:changedFields,
row:fresh,message:msg,verified:res.written>0};
if(key&&res.written>0)idemSave_(key,out);
Log.act(a,'REPORT_EDIT',dateStr+' / стр.'+row+' / полей: '+res.written);
return out})},
submitWeekly:function(a,p){
const rid=clean_(p.requestId||'',80),key=rid?idemKey_('weekly',a.token,rid):'';
if(key){const c=idemRead_(key);if(c)return c}
return lock_(function(){const W=SC.WEEK,ctr=scoped_(a.role)?scopeName_(a):sheetText_(p.contractor||'',200);
if(!ctr)throw new Error(scoped_(a.role)?'Для этой роли не задана привязка к подрядчику.':'Не указан подрядчик.');
if(scoped_(a.role)&&!inScope_(ctr,a))throw new Error('Нет доступа к отчёту другого подрядчика.');
const from=clean_(p.periodFrom||'',20),to=clean_(p.periodTo||'',20);
if(!ruOk_(from)||!ruOk_(to))throw new Error('Период укажите в формате ДД.ММ.ГГГГ.');
if(days_(from,to)<0)throw new Error('Дата начала периода позже даты окончания.');
if(days_(from,to)>62)throw new Error('Период отчёта не может превышать 62 дня.');
const sum=guard_(clean_(p.summary||'',3000));
if(!sum)throw new Error('Заполните ключевые итоги недели.');
const r=[];
r[W.AT-1]=now_();r[W.FROM-1]=guard_(from);r[W.TO-1]=guard_(to);r[W.CTR-1]=guard_(ctr);r[W.OBJ-1]=sheetText_(p.objectContract||'',300);
r[W.SUM-1]=sum;r[W.PLAN-1]=sheetText_(p.plan||'',3000);r[W.RISK-1]=sheetText_(p.risks||'',2000);
r[W.LINKS-1]=sheetText_(p.links||'',2000);r[W.AUTHOR-1]=guard_(a.label);r[W.TIME-1]=time_();
const sh=weeklySheet_();sh.appendRow(r);
SpreadsheetApp.flush();bumpData_();
const res={success:true,rowNumber:sh.getLastRow()};
if(key)idemSave_(key,res);
Log.act(a,'WEEKLY_TEXT',ctr);
return res})},
updateWeekly:function(a,p){return lock_(function(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.WEEKLY);
if(!sh)throw new Error('Лист «Недельные_отчеты» не найден.');
const row=rowOk_(p.rowNumber,sh),W=SC.WEEK,cur=sh.getRange(row,1,1,W.MAX).getDisplayValues()[0];
if(!inScope_(String(cur[W.CTR-1]||'').trim(),a))throw new Error('Нет доступа к отчёту этого подрядчика.');
if(p.summary!==undefined&&!String(p.summary||'').trim())throw new Error('Ключевые итоги недели не могут быть пустыми.');
const ef=p.periodFrom!==undefined?String(p.periodFrom).trim():String(cur[W.FROM-1]).trim();
const et=p.periodTo!==undefined?String(p.periodTo).trim():String(cur[W.TO-1]).trim();
if(!ruOk_(ef)||!ruOk_(et))throw new Error('Период укажите в формате ДД.ММ.ГГГГ.');
if(days_(ef,et)<0)throw new Error('Дата начала периода позже даты окончания.');
const spec={periodFrom:{col:W.FROM,kind:'date'},periodTo:{col:W.TO,kind:'date'},
objectContract:{col:W.OBJ,kind:'text'},summary:{col:W.SUM,kind:'text'},plan:{col:W.PLAN,kind:'text'},
risks:{col:W.RISK,kind:'text'},links:{col:W.LINKS,kind:'text'}};
const m=merge_(sh,row,spec,p,privileged_(a)),res=DAL.write(sh,row,m.updates);
SpreadsheetApp.flush();if(res.written>0)bumpData_();Audit.log(a,'Недельный отчёт',row,'изменено полей','',String(res.written));
return{rowNumber:row,applied:res.written,written:res.written,skipped:res.skipped,conflicts:m.conflicts,
message:res.written?'Записано полей: '+res.written:'Значения уже актуальны'}})}};
function syncConc_(ctr,city,work,text){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.SUMMARY);
if(!sh||sh.getLastRow()<2)return;
const S=SC.SUM,d=sh.getRange(2,1,sh.getLastRow()-1,S.WORK).getDisplayValues();
const nc=norm_(ctr),ncity=norm_(city),nw=norm_(work),hit=(a,b)=>a.indexOf(b)>=0||b.indexOf(a)>=0;
let best=-1;
for(let i=0;i<d.length;i++){const rc=norm_(d[i][S.CTR-1]);if(!rc||!hit(rc,nc))continue;
const ro=norm_(d[i][S.OBJ-1]),rw=norm_(d[i][S.WORK-1]);
const cOk=!ncity||!ro||hit(ro,ncity),wOk=!nw||!rw||hit(rw,nw);
if(cOk&&wOk){best=i+2;break}
if(best<0&&cOk)best=i+2}
if(best<0)return;
DAL.write(sh,best,{[S.NOTES]:clean_(text,1000)});SpreadsheetApp.flush()}

/* ══════════ 03_ReportsAndAudit · миграция реестра ══════════ */
function migrate_(dry){const ss=DAL.ss(),sh=ss.getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh)throw new Error('Не найден лист «Отчет»');
const legacy=ss.getSheetByName(CONFIG.SHEETS.LEGACY)||ss.getSheetByName(CONFIG.SHEETS.LEGACY+'_архив'),plan=[];
if(!legacy||legacy.getLastRow()<2)return{dry:dry,moved:0,unmatched:0,
plan:['Реестр «'+CONFIG.SHEETS.LEGACY+'» пуст или отсутствует — переносить нечего.']};
const lay=layout_(sh),R=SC.REPORT,D=SC.LEG,start=lay.dataStart;
const reg=legacy.getRange(2,1,legacy.getLastRow()-1,Math.max(legacy.getLastColumn(),D.MAX)).getDisplayValues();
const bs=blocks_(sh),lr=sh.getLastRow(),
grid=lr>=start?sh.getRange(start,1,lr-start+1,R.MAX).getDisplayValues():[],byDate={};
bs.forEach(b=>{const rows=[];
for(let r=b.startRow;r<=b.endRow;r++){const v=grid[r-start];if(!v)continue;
const c=String(v[R.CTR-1]||'').trim(),w=String(v[R.WORK-1]||'').trim();if(!c&&!w)continue;
rows.push({row:r,ctr:c,city:String(v[R.CITY-1]||'').trim(),work:w})}
byDate[b.dateStr]={block:b,rows:rows}});
const agg={},unm=[];
reg.forEach((r,i)=>{const date=String(r[D.DATE-1]||'').trim(),ctr=String(r[D.CTR-1]||'').trim(),
city=String(r[D.CITY-1]||'').trim(),work=String(r[D.WORK-1]||'').trim();
if(!date||!ctr){unm.push([i+2,date,ctr,'нет даты или подрядчика']);return}
const day=byDate[date];
if(!day){unm.push([i+2,date,ctr,'нет дневного блока']);return}
let hit=null;
const hint=parseInt(r[D.ROW-1],10);
if(hint&&hint>=day.block.startRow&&hint<=day.block.endRow)hit=day.rows.filter(x=>x.row===hint)[0]||null;
if(!hit){let best=-1,tie=false;
day.rows.forEach(x=>{if(!x.ctr||!hits_(x.ctr,ctr))return;
let sc=1;
if(city&&x.city){if(!hits_(x.city,city))return;sc+=2}
if(work&&x.work){if(!hits_(x.work,work))return;sc+=2}
if(sc>best){best=sc;hit=x;tie=false}else if(sc===best)tie=true});
if(tie)hit=null}
if(!hit){unm.push([i+2,date,ctr,'нет строки подрядчика в блоке']);return}
const a=agg[hit.row]=agg[hit.row]||{row:hit.row,v:{},desc:[],flags:[],photos:{}},
put=(k,val)=>{const s=String(val||'').trim();if(s)a.v[k]=s};
put('loc',r[D.LOC-1]);put('ds',r[D.DS-1]);put('people',r[D.PEOPLE-1]);put('crew',r[D.CREW-1]);
put('eq',r[D.EQ-1]);put('vol',r[D.VOL-1]);put('unit',r[D.UNIT-1]);put('rid',r[D.ID-1]);
put('at',r[D.AT-1]);put('author',r[D.AUTHOR-1]);put('role',r[D.ROLE-1]);
put('issue',r[D.ISSUE-1]);put('issuePlan',r[D.IPLAN-1]);put('corr',r[D.DOCS-1]);
const g=GN.parse(r[D.MOVE-1]);a.v.move=g.canonical;
if(g.shift){put('reason',r[D.REASON-1]);put('plan',r[D.PLAN-1])}else{a.v.reason='';a.v.plan=''}
const d=String(r[D.DESC-1]||'').trim();if(d&&a.desc.indexOf(d)<0)a.desc.push(d);
const docs=String(r[D.DOCS-1]||'');
if(/Памятка:/.test(docs))a.flags.push((docs.match(/Памятка:[^|]*/)||[''])[0].trim());
if(/расхождени/i.test(docs))a.flags.push('Отмечено расхождение');
if(/Дата съёмки/i.test(docs))a.flags.push('Дата съёмки файла отличается от даты отчёта');
const caps=captionsIn_(r[D.PHOTO-1]);
photosIn_(r[D.PHOTO-1]).forEach(p=>{a.photos[p.id]=caps[p.id]||''})});
const keys=Object.keys(agg).map(Number).sort((x,y)=>x-y);
plan.push('Строк реестра: '+reg.length+', к заполнению: '+keys.length+', не сопоставлено: '+unm.length);
if(dry||!keys.length)return{dry:dry,moved:keys.length,unmatched:unm.length,plan:plan};
const stamp=Utilities.formatDate(new Date(),CONFIG.TZ,'dd-MM-yyyy_HHmm');
let bkName='Отчет_бэкап_'+stamp,k=1;
while(ss.getSheetByName(bkName)){k++;bkName='Отчет_бэкап_'+stamp+'_'+k}
const bk=sh.copyTo(ss);bk.setName(bkName);bk.hideSheet();
const from=keys[0],to=keys[keys.length-1],n=to-from+1;
const targets=[['loc',R.LOC],['ds',R.DS],['people',R.PEOPLE],['crew',R.CREW],['eq',R.EQ],['vol',R.VOL],
['unit',R.UNIT],['desc',R.DESC],['rid',R.RID],['at',R.AT],['author',R.AUTHOR],['role',R.ROLE],
['move',R.MOVE],['reason',R.REASON],['plan',R.PLAN],['issue',R.ISSUE],['issuePlan',R.IPLAN],
['corr',R.CORR],['flags',R.FLAGS]];
let ops=0,skipped=0;
targets.forEach(pair=>{const key=pair[0],col=pair[1],
disp=sh.getRange(from,col,n,1).getDisplayValues(),forms=sh.getRange(from,col,n,1).getFormulas(),out=[];
let touch=false;
for(let i=0;i<n;i++)out.push([forms[i][0]||disp[i][0]]);
keys.forEach(row=>{const a=agg[row],i=row-from;if(forms[i][0])return;
const cur=String(disp[i][0]||'').trim();
let val=null;
if(key==='desc'){if(a.desc.length&&!cur)val=a.desc.join(NL_)}
else if(key==='flags'){const nf=a.flags.filter(x=>cur.indexOf(x)<0);if(nf.length)val=(cur?cur+' | ':'')+nf.join(' | ')}
else if(key==='move'){if(a.v.move&&cur!==a.v.move)val=a.v.move}
else if(key==='reason'||key==='plan'){if(a.v.move==='Да'){if(cur)val=''}else if(a.v[key]&&!cur)val=a.v[key]}
else if(a.v[key]&&!cur)val=a.v[key];
if(val===null){if(a.v[key]&&cur)skipped++;return}
out[i]=[key==='people'&&val!==''?num_(val):guard_(clean_(val,4000))];touch=true;ops++});
if(touch)sh.getRange(from,col,n,1).setValues(out)});
const pDisp=sh.getRange(from,R.PHOTO,n,1).getDisplayValues();let photoOps=0;
keys.forEach(row=>{const a=agg[row],i=row-from,txt=String(pDisp[i][0]||''),
ids=photosIn_(txt).map(x=>x.id),caps=captionsIn_(txt);
let added=false;
Object.keys(a.photos).forEach(id=>{if(ids.indexOf(id)<0){ids.push(id);caps[id]=a.photos[id];added=true}});
if(!added||!ids.length)return;
writePhotoColumn_(sh,row,ids.map(id=>({id:id,fullUrl:'https://drive.google.com/uc?export=view&id='+id,caption:caps[id]||''})));
photoOps++});
if(unm.length){const lg=DAL.sheet('Перенос_несопоставлено',['Строка реестра','Дата','Подрядчик','Причина']);
const safeUnm=unm.map(row=>[row[0],guard_(row[1]),guard_(row[2]),guard_(row[3])]);
DAL.rows(lg,lg.getLastRow()+safeUnm.length);lg.getRange(lg.getLastRow()+1,1,safeUnm.length,4).setNumberFormat('@').setValues(safeUnm);lg.hideSheet()}
SpreadsheetApp.flush();bumpData_();
try{highlightToday_()}catch(e){}
Audit.log(null,'Миграция реестра',CONFIG.SHEETS.LEGACY,'перенос','строк: '+reg.length,
'заполнено: '+keys.length+', ячеек: '+ops);
plan.push('Перенос завершён. Ячеек: '+ops+', фото: '+photoOps+', пропущено: '+skipped+'. Бэкап: «'+bkName+'».');
return{dry:false,moved:keys.length,unmatched:unm.length,backup:bkName,plan:plan}}
function migrateRegistryPreview(){const r=migrate_(true);
try{SpreadsheetApp.getUi().alert('ПРЕДПРОСМОТР'+NL_+NL_+r.plan.join(NL_))}catch(e){}return r}
function migrateRegistryApply(){const ui=SpreadsheetApp.getUi(),p=migrate_(true);
if(ui.alert('Перенос реестра в «Отчет»',p.plan.join(NL_)+NL_+NL_+'Выполнить? Будет создан скрытый бэкап.',
ui.ButtonSet.YES_NO)!==ui.Button.YES)return{cancelled:true};
const r=lock_(function(){return migrate_(false)});ui.alert(r.plan.join(NL_));return r}
function archiveLegacyRegistry(){const ui=SpreadsheetApp.getUi(),ss=DAL.ss(),sh=ss.getSheetByName(CONFIG.SHEETS.LEGACY);
if(!sh){ui.alert('Реестр уже отсутствует или архивирован.');return{done:true}}
const C=reportCtx_();let filled=0;
if(C.sh.getLastRow()>=C.dataStart)
C.sh.getRange(C.dataStart,C.R.RID,C.sh.getLastRow()-C.dataStart+1,1).getDisplayValues()
.forEach(x=>{if(String(x[0]||'').trim())filled++});
if(!filled){ui.alert('В «Отчет» нет перенесённых отчётов. Сначала выполните перенос.');return{blocked:true}}
if(ui.alert('Архивировать реестр?','Лист будет переименован в «'+CONFIG.SHEETS.LEGACY+'_архив» и скрыт.',
ui.ButtonSet.YES_NO)!==ui.Button.YES)return{cancelled:true};
const old=ss.getSheetByName(CONFIG.SHEETS.LEGACY+'_архив');if(old)ss.deleteSheet(old);
sh.setName(CONFIG.SHEETS.LEGACY+'_архив');sh.hideSheet();bumpData_();
ui.alert('Реестр архивирован. Единственный журнал — лист «Отчет».');return{done:true}}
function restoreReportBackup(){const ui=SpreadsheetApp.getUi(),ss=DAL.ss(),
list=ss.getSheets().filter(s=>s.getName().indexOf('Отчет_бэкап_')===0).sort((a,b)=>a.getName()<b.getName()?1:-1);
if(!list.length){ui.alert('Бэкапы не найдены.');return{none:true}}
const name=list[0].getName();
if(ui.alert('Откат из бэкапа?','Лист «Отчет» будет заменён содержимым «'+name+'».',
ui.ButtonSet.YES_NO)!==ui.Button.YES)return{cancelled:true};
lock_(function(){const cur=ss.getSheetByName(CONFIG.SHEETS.REPORT),idx=cur.getIndex(),copy=list[0].copyTo(ss);
ss.deleteSheet(cur);copy.setName(CONFIG.SHEETS.REPORT);copy.showSheet();
ss.setActiveSheet(copy);ss.moveActiveSheet(idx);bumpData_()});
ui.alert('Восстановлено из «'+name+'».');return{restored:name}}

