/* ══════════ 06_CacheAndDiagnostics · лимит, версии, чанкированный кэш ══════════ */
const RateLimiter=(function(){const local=Object.create(null);
function keyFor_(prefix,token){const t=String(token||'').trim();
if(t)return prefix+'_t_'+ck_(t)+'_'+Math.floor(Date.now()/60000);
return prefix+'_anon_'+Math.floor(Date.now()/60000)}
function hit(prefix,token,max){const isAnon=!String(token||'').trim();
const limit=isAnon?Math.max(10,Math.floor((max||CONFIG.RATE)/4)):(max||CONFIG.RATE);
const key=keyFor_(prefix,token);
const curMin=Math.floor(Date.now()/60000);Object.keys(local).forEach(k=>{const m=Number(k.split('_').pop());if(m&&curMin-m>2)delete local[k]});
const ln=(local[key]||0)+1;local[key]=ln;
if(ln>limit)return false;
if(isAnon)return true;
try{const c=CacheService.getScriptCache(),cn=Number(c.get(key)||'0')+1;c.put(key,String(cn),120);if(cn>limit)return false}catch(e){}
return true}
return{check_:function(t,max){return hit('rl',t,max||CONFIG.RATE)},
checkWrite_:function(t){if(!String(t||'').trim())return false;return hit('rw',t,CONFIG.WRITE_RATE)}}})();
const VK={D:'RWB_DATA_V97',A:'RWB_AUTH_V97'},_vm={};
function bump_(k){const p=PropertiesService.getScriptProperties(),n=Number(p.getProperty(k)||'1')+1;p.setProperty(k,String(n));_vm[k]=String(n);if(k===VK.D){if(typeof _blk==='object')Object.keys(_blk).forEach(x=>delete _blk[x]);if(typeof _snap==='object')Object.keys(_snap).forEach(x=>delete _snap[x])}return n}
function ver_(k){if(_vm[k]!==undefined)return _vm[k];const v=PropertiesService.getScriptProperties().getProperty(k)||'1';_vm[k]=v;return v}
function bumpData_(){return bump_(VK.D)}function dataVer_(){return ver_(VK.D)}
function bumpAuth_(){return bump_(VK.A)}function authVer_(){return ver_(VK.A)}
function cGet_(k){try{const c=CacheService.getScriptCache(),n=Number(c.get(k+'_n')||0);if(!n||n>20)return null;
const ks=[];for(let i=0;i<n;i++)ks.push(k+'_'+i);const g=c.getAll(ks);
const out=[];for(let i=0;i<n;i++){if(g[ks[i]]==null)return null;out.push(g[ks[i]])}
return out.join('')}catch(e){return null}}
function cPut_(k,s,ttl){try{if(!s||s.length>820000)return;const c=CacheService.getScriptCache(),o={};let i=0;
for(let p=0;p<s.length;p+=90000)o[k+'_'+(i++)]=s.substr(p,90000);o[k+'_n']=String(i);
c.putAll(o,Math.min(ttl||120,21600))}catch(e){}}
function cDel_(k){try{const c=CacheService.getScriptCache(),n=Number(c.get(k+'_n')||0),ks=[k+'_n'];
for(let i=0;i<n;i++)ks.push(k+'_'+i);c.removeAll(ks)}catch(e){}}
function cached_(key,producer,ttl){const k='c_'+dataVer_()+'_'+key,hit=cGet_(k);
if(hit){try{return JSON.parse(hit)}catch(e){}}
const v=producer();cPut_(k,JSON.stringify(v),ttl);return v}
const AuthCache={get:function(t){const raw=CacheService.getScriptCache().get('a_'+authVer_()+'_'+ck_(t));
if(!raw)return null;try{const a=JSON.parse(raw);return a&&a.valid?a:null}catch(e){return null}},
set:function(t,a){try{CacheService.getScriptCache().put('a_'+authVer_()+'_'+ck_(t),JSON.stringify(a),CONFIG.AUTH_TTL)}catch(e){}}};
const DashCache={key:function(a,d){return 'd_'+dataVer_()+'_'+a.role+'_'+md5_(norm_(scopeName_(a))).slice(0,10)+'_'+permSig_(a.permissions)+'_'+(d||'cur')},
get:function(a,d){const raw=CacheService.getScriptCache().get(this.key(a,d));if(!raw)return null;try{return JSON.parse(raw)}catch(e){return null}},
set:function(a,d,data){try{const c=JSON.parse(JSON.stringify(data));delete c.admin;if(c.user)delete c.user.token;
const j=JSON.stringify(c);if(j.length>CONFIG.DASH_MAX)return;
CacheService.getScriptCache().put(this.key(a,d),j,CONFIG.DASH_TTL)}catch(e){}}};
function visit_(a){if(!a||!a.token)return;const c=CacheService.getScriptCache(),k='v_'+ck_(a.token);
if(c.get(k))return;c.put(k,'1',CONFIG.VISIT_THROTTLE);Auth.visit(a)}

/* ══════════ 06_CacheAndDiagnostics · очистка, обслуживание ══════════ */
const Purge={
photo:function(a,p){p=p||{};return lock_(function(){devOnly_(a);
const id=String(p.fileId||'').trim();if(!/^[a-zA-Z0-9_-]{20,}$/.test(id))throw new Error('Некорректный ID файла.');
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT),R=SC.REPORT;
layout_(sh);
let touched=0;
const bs=blocks_(sh);
if(bs.length){const start=bs[0].startRow,n=sh.getLastRow()-start+1;
[R.PHOTO,R.NOTES,R.FLAGS].forEach(col=>{const d2=sh.getRange(start,col,n,1).getDisplayValues();
for(let i=0;i<n;i++){const txt=String(d2[i][0]||'');if(txt.indexOf(id)<0)continue;
const cell=sh.getRange(i+start,col),caps=captionsIn_(txt),kept=photosIn_(txt).map(x=>x.id).filter(x=>x!==id);
if(col===R.PHOTO){if(!kept.length)cell.clearContent();
else writePhotoRich_(cell,kept.map(u=>({id:u,fullUrl:'https://drive.google.com/uc?export=view&id='+u,caption:caps[u]||''})))}
else{const lines=txt.split(/\r?\n/).filter(l=>l.indexOf(id)<0)
.map((l,j)=>l.replace(/Фото\s*\d+\s*:/,'Фото '+(j+1)+':')).join(NL_);
cell.setNumberFormat('@').setValue(guard_(lines)).setWrap(true)}
touched++}})}
const pi=DAL.ss().getSheetByName(CONFIG.SHEETS.PHOTO_IDX);
if(pi&&pi.getLastRow()>=2){const d3=pi.getRange(2,1,pi.getLastRow()-1,1).getDisplayValues();
for(let i=d3.length-1;i>=0;i--)if(String(d3[i][0])===id){pi.deleteRow(i+2);break}}
let trashed=false;
try{DriveApp.getFileById(id).setTrashed(true);trashed=true}catch(e){}
SpreadsheetApp.flush();bumpData_();
Audit.log(a,'Фото',id,'удаление','строк затронуто: '+touched,trashed?'файл в корзине':'файл недоступен');
return{success:true,trashed:trashed,touched:touched}})},
reportRow:function(a,p){return lock_(function(){devOnly_(a);
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT),row=rowOk_(p.rowNumber,sh),R=SC.REPORT;
layout_(sh);
const before=sh.getRange(row,1,1,R.MAX).getDisplayValues()[0].join(' | ');
if(p.clearOnly)sh.getRange(row,R.LOC,1,R.MAX-R.LOC+1).clearContent();else sh.deleteRow(row);
renumber_(sh);SpreadsheetApp.flush();bumpData_();
try{highlightToday_()}catch(e){}
Audit.log(a,'Строка журнала',row,p.clearOnly?'очистка':'удаление',before,'');
return{success:true}})},
dayBlock:function(a,p){return lock_(function(){devOnly_(a);
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT),date=String(p.date||'').trim();
const sp=spans_(sh).filter(x=>x.dateStr===date)[0];
if(!sp)throw new Error('Блок за '+date+' не найден.');
const n=sp.spanEnd-sp.startRow+1;
sh.deleteRows(sp.startRow,n);renumber_(sh);
SpreadsheetApp.flush();bumpData_();
try{highlightToday_()}catch(e){}
Audit.log(a,'Дневной блок',date,'удаление','строк: '+n,'');
return{success:true,removed:n}})},
weekSnapshot:function(a,p){return lock_(function(){devOnly_(a);
VOR.assert(a,p.spreadsheetId);
const sh=SpreadsheetApp.openById(p.spreadsheetId).getSheetByName(p.sheetName),row=rowOk_(p.rowNumber,sh);
const meta=VOR.detect(sh.getRange(1,1,sh.getLastRow(),Math.max(sh.getLastColumn(),15)).getDisplayValues());
if(meta.weekRow<0||row<=meta.weekRow)throw new Error('Строка не относится к блоку недель.');
const before=sh.getRange(row,1,1,4).getDisplayValues()[0].join(' | ');
sh.deleteRow(row);SpreadsheetApp.flush();bumpData_();
Audit.log(a,'Недельный слепок',p.sheetName+'!'+row,'удаление',before,'');
const fresh=VOR.load(a,{spreadsheetId:p.spreadsheetId,sheetName:p.sheetName,nocache:true});
return{success:true,vor:fresh,form:fresh}})},
logs:function(a,p){return lock_(function(){devOnly_(a);
const mode=String(p.mode||'all'),ss=DAL.ss();let removed=0;
[CONFIG.SHEETS.LOGS,CONFIG.SHEETS.IDEM].forEach(n=>{const sh=ss.getSheetByName(n);
if(!sh||sh.getLastRow()<2)return;
if(mode==='all'){const c=sh.getLastRow()-1;sh.deleteRows(2,c);removed+=c}
else{const days=Math.max(1,parseInt(p.olderThanDays,10)||CONFIG.KEEP_LOGS),cut=shift_(today_(),-days);
const lastRow=sh.getLastRow(),width=Math.max(1,sh.getLastColumn()),rows=sh.getRange(2,1,lastRow-1,width).getValues(),keep=[];
let shRem=0;
rows.forEach(row=>{const v=row[0],ds=v instanceof Date?Utilities.formatDate(v,CONFIG.TZ,CONFIG.DF):String(v||'').slice(0,10),dd=ruDate_(ds);if(dd&&days_(dd,cut)>0)shRem++;else keep.push(row)});
if(shRem>0){sh.getRange(2,1,lastRow-1,width).clearContent();if(keep.length)sh.getRange(2,1,keep.length,width).setValues(keep);removed+=shRem}}});
SpreadsheetApp.flush();bumpData_();
Audit.log(a,'Логи',mode,'очистка','','удалено записей: '+removed);
return{success:true,removed:removed,admin:Auth.list()}})},
audit:function(a,p){return lock_(function(){devOnly_(a);
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.AUDIT);
if(!sh||sh.getLastRow()<2)return{success:true,removed:0};
let removed=0;
if(p.rowNumber){sh.deleteRow(rowOk_(p.rowNumber,sh));removed=1}
else{const c=sh.getLastRow()-1;sh.deleteRows(2,c);removed=c}
SpreadsheetApp.flush();bumpData_();
return{success:true,removed:removed}})},
weeklyRow:function(a,p){return lock_(function(){devOnly_(a);
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.WEEKLY);
if(!sh)throw new Error('Лист «Недельные_отчеты» не найден.');
const row=rowOk_(p.rowNumber,sh),W=SC.WEEK;
const before=sh.getRange(row,1,1,Math.min(W.MAX,6)).getDisplayValues()[0].join(' | ');
sh.deleteRow(row);SpreadsheetApp.flush();bumpData_();
Audit.log(a,'Недельный отчёт',row,'удаление',before,'');
return{success:true,rowNumber:row}})}};
const Cleanup={
run:function(){const removed={logs:0,idem:0,audit:0,tails:0,orphans:0},ss=DAL.ss(),cut=shift_(today_(),-CONFIG.KEEP_LOGS);
[[CONFIG.SHEETS.LOGS,'logs'],[CONFIG.SHEETS.AUDIT,'audit'],[CONFIG.SHEETS.IDEM,'idem']].forEach(cfg=>{
const sh=ss.getSheetByName(cfg[0]);if(!sh||sh.getLastRow()<2)return;
const lastRow=sh.getLastRow(),width=Math.max(1,sh.getLastColumn()),rows=sh.getRange(2,1,lastRow-1,width).getValues(),keep=[];
let n=0;
rows.forEach(row=>{const v=row[0],d=v instanceof Date?Utilities.formatDate(v,CONFIG.TZ,CONFIG.DF):String(v||'').slice(0,10),dd=ruDate_(d);if(dd&&days_(dd,cut)>0)n++;else keep.push(row)});
if(n>0){sh.getRange(2,1,lastRow-1,width).clearContent();if(keep.length)sh.getRange(2,1,keep.length,width).setValues(keep);removed[cfg[1]]=n}});
const rep=ss.getSheetByName(CONFIG.SHEETS.REPORT);
if(rep){const sp=spans_(rep);
if(sp.length){const le=sp[sp.length-1].spanEnd,lr=rep.getLastRow();
if(lr>le){const tail=rep.getRange(le+1,1,lr-le,Math.max(rep.getLastColumn(),SC.REPORT.MAX)).getDisplayValues();
if(tail.every(r=>r.every(v=>!String(v||'').trim()))){rep.deleteRows(le+1,lr-le);removed.tails=lr-le}}}}
try{const orphanCut=shift_(today_(),-CONFIG.ORPHAN),ids={};
if(rep&&rep.getLastRow()>=3){const R=SC.REPORT,bs=blocks_(rep);
if(bs.length){const start=bs[0].startRow;
rep.getRange(start,R.NOTES,rep.getLastRow()-start+1,1).getDisplayValues().forEach(r=>photosIn_(r[0]).forEach(p=>ids[p.id]=1));
rep.getRange(start,R.PHOTO,rep.getLastRow()-start+1,1).getFormulas().forEach(r=>photosIn_(r[0]).forEach(p=>ids[p.id]=1))}}
const it=DriveApp.searchFiles('title contains "upload_draft_" and trashed = false');
while(it.hasNext()){const f=it.next();
const fileDateStr=Utilities.formatDate(f.getDateCreated(),CONFIG.TZ,CONFIG.DF);
if(!ids[f.getId()]&&days_(orphanCut,fileDateStr)<0){
f.setTrashed(true);removed.orphans++}}}catch(e){}
if(removed.logs||removed.idem||removed.audit||removed.tails||removed.orphans)bumpData_();
return removed},
hideSystem:function(){const ss=DAL.ss();let n=0;
CONFIG.SYSTEM.forEach(name=>{const sh=ss.getSheetByName(name);if(sh&&!sh.isSheetHidden()){sh.hideSheet();n++}});
return{hidden:n}},
auditFormulas:function(){const ss=DAL.ss(),out={sheets:[],formulas:0,errors:[]};
ss.getSheets().forEach(sh=>{const lr=sh.getLastRow(),lc=sh.getLastColumn();
if(lr<1||lc<1)return;
const f=sh.getRange(1,1,lr,lc).getFormulas();
let cnt=0;
for(let r=0;r<lr;r++)for(let c=0;c<lc;c++){if(!f[r][c])continue;cnt++;
if(/#REF!/.test(f[r][c]))out.errors.push({sheet:sh.getName(),row:r+1,col:c+1,formula:f[r][c]})}
out.sheets.push({name:sh.getName(),formulas:cnt});out.formulas+=cnt});
return out},
normalizeLinks:function(){const ss=DAL.ss(),fixed={tokens:0,forms:0};
const sum=ss.getSheetByName(CONFIG.SHEETS.SUMMARY);
if(!sum||sum.getLastRow()<2)return fixed;
const S=SC.SUM,rows=sum.getRange(2,1,sum.getLastRow()-1,S.WORK).getDisplayValues(),canon={};
rows.forEach(r=>{const c=String(r[S.CTR-1]||'').trim();if(c&&!/^(итого|работы)/i.test(c))canon[norm_(c)]=c});
const ts=ss.getSheetByName(CONFIG.SHEETS.TOKENS),T=SC.TOK;
if(ts&&ts.getLastRow()>=3){const d=ts.getRange(3,1,ts.getLastRow()-2,T.MAX).getDisplayValues();
d.forEach((r,i)=>{if(!scoped_(r[T.ROLE-1]))return;
const k=norm_(r[T.SCOPE-1]);
if(canon[k]&&canon[k]!==String(r[T.SCOPE-1]).trim()){
ts.getRange(i+3,T.SCOPE).setNumberFormat('@').setValue(guard_(canon[k]));fixed.tokens++}})}
const fs=ss.getSheetByName(CONFIG.SHEETS.FORMS);
if(fs&&fs.getLastRow()>=2){const d=fs.getRange(2,1,fs.getLastRow()-1,7).getDisplayValues();
d.forEach((r,i)=>{const k=norm_(r[0]);
if(canon[k]&&canon[k]!==String(r[0]).trim()){
fs.getRange(i+2,1).setNumberFormat('@').setValue(guard_(canon[k]));fixed.forms++}})}
if(fixed.tokens)bumpAuth_();
if(fixed.forms)bumpData_();
return fixed}};
function runAutoCleanupNow(){const r=lock_(function(){return Cleanup.run()});
try{SpreadsheetApp.getUi().alert('Автоочистка:'+NL_+'логов: '+r.logs+NL_+'идемпотентности: '+r.idem+NL_+
'аудита: '+r.audit+NL_+'хвостов: '+r.tails+NL_+'черновиков Диска: '+r.orphans)}catch(e){}return r}
function hideSystemSheetsNow(){const r=Cleanup.hideSystem();
try{SpreadsheetApp.getUi().alert('Скрыто системных листов: '+r.hidden)}catch(e){}return r}
function auditFormulasNow(){const r=Cleanup.auditFormulas();Logger.log(JSON.stringify(r,null,2));
try{SpreadsheetApp.getUi().alert('Формул проверено: '+r.formulas+NL_+'Ошибок #REF!: '+r.errors.length)}catch(e){}return r}
function normalizeLinksNow(){const r=Cleanup.normalizeLinks();
try{SpreadsheetApp.getUi().alert('Связность восстановлена:'+NL_+'токенов: '+r.tokens+NL_+'форм ВОР: '+r.forms)}catch(e){}return r}
function indexDriveNow(){const ui=SpreadsheetApp.getUi();let links=0,photos=0,guard=0,dl=false,dp=false;
while(guard++<12&&(!dl||!dp)){if(!dl){const r=Drive.indexLinks();links+=r.found;dl=r.done}
if(!dp){const r=Drive.indexPhotos();photos+=r.found;dp=r.done}}
ui.alert('Индексация Google Диска:'+NL_+'ссылок на ДС: '+links+NL_+'фото: '+photos+
((dl&&dp)?NL_+'Завершено.':NL_+'Продолжите запуск — курсор сохранён.'));
return{links:links,photos:photos,done:dl&&dp}}
function rebuildFinanceSheetSafe(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.FINANCE);if(!sh)return;
const maxR=Math.max(sh.getLastRow(),30),maxC=Math.max(sh.getLastColumn(),15);
DAL.rows(sh,maxR);
const rng=sh.getRange(1,1,maxR,maxC),vals=rng.getValues(),forms=rng.getFormulas(),saved=[];
for(let r=0;r<maxR;r++)for(let c=0;c<maxC;c++)
if(!forms[r][c]&&typeof vals[r][c]==='number')saved.push({r:r+1,c:c+1,v:vals[r][c]});
rng.setFontFamily('Arial').setFontSize(10);
saved.forEach(x=>sh.getRange(x.r,x.c).setValue(x.v));
SpreadsheetApp.flush();bumpData_();
try{SpreadsheetApp.getUi().alert('Лист «Расчеты» обновлён. Сохранено чисел: '+saved.length)}catch(e){}}
function initCalculationsFromMenu(){
try{Finance.init(sysAuth_(),true);SpreadsheetApp.getUi().alert('Лист «Расчеты» сформирован из «Справки».')}
catch(e){SpreadsheetApp.getUi().alert('Внимание: '+e.message)}}

/* ══════════ 06_CacheAndDiagnostics · дашборд, API, doGet ══════════ */
function userObject_(a){const p=a.permissions;
return{token:a.token,label:a.label,role:a.role,roleLabel:a.roleLabel,contractorScope:a.contractorScope,
vorSheetId:a.vorSheetId,permissions:p,
presentationMode:normRole_(a.role)==='OBSERVER_2'&&!!p.presentation_mode,
canViewPortfolio:!!p.canViewPortfolio,
canEditAll:!!(p.can_edit_registry||p.can_edit_finance||p.can_edit_conclusion),
canSubmitReports:!!(p.can_submit_daily||p.can_submit_weekly),
canEditDailyAnytime:!!p.can_edit_daily_anytime,dailyEditDays:CONFIG.EDIT_DAYS,
myEmailMissing:normRole_(a.role)==='CONTRACTOR'&&typeof Notifications!=='undefined'?!Notifications.hasEmailFast_(scopeName_(a)):false,
windows:{EDIT_DAYS:CONFIG.EDIT_DAYS,SILENT:CONFIG.SILENT,EXPIRE:CONFIG.EXPIRE,STALE:CONFIG.STALE,PREFETCH:CONFIG.PREFETCH},
spreadsheetUrl:a.role==='DEV_ROOT'?DAL.ss().getUrl():''}}
function dashboard_(a,date){if(!a||!a.valid)throw new Error(a&&a.reason||'Доступ запрещён.');
const P=a.permissions;let d=DashCache.get(a,date);
if(!d){const safe=(fn,fb)=>{try{return fn()}catch(e){Log.act(a,'DASH_SECTION_ERROR',String(e&&e.message));return fb}},
emptyRep={cards:[],archiveCards:[],weekly:[],availableDates:[],missingContractors:[],silent:[],expiring:[],todayDate:today_()};
d={summary:P.can_view_summary?safe(()=>Registry.summary(a),{rows:[],totals:{}}):{rows:[],totals:{}},
report:P.can_view_reports?safe(()=>Report.get(a,date),emptyRep):emptyRep,
finance:P.can_view_finance?safe(()=>Finance.get(a),{visible:false,kpis:null,blocks:[]}):{visible:false,kpis:null,blocks:[]},
vorBooks:P.can_load_vor||P.can_submit_weekly||P.can_view_reports?safe(()=>VOR.books(a),[]):[],
portfolioAllowed:!!P.canViewPortfolio||a.role==='DEV_ROOT'};
DashCache.set(a,date,d)}
d.user=userObject_(a);d.syncVersion=dataVer_()+'.'+authVer_();
try{d.admin=P.can_admin_users?Auth.list():null}catch(e){d.admin=null;d.adminError=String(e.message)}
return d}
function systemStatus_(a){devOnly_(a);
const ss=DAL.ss(),msk=Notifications.mskParts_(),tr=Notifications.triggerHealth_();
const cnt=n=>{try{const sh=ss.getSheetByName(n);return sh?Math.max(0,sh.getLastRow()-1):0}catch(e){return 0}};
const sheets={report:cnt(CONFIG.SHEETS.REPORT),summary:cnt(CONFIG.SHEETS.SUMMARY),finance:cnt(CONFIG.SHEETS.FINANCE),
weekly:cnt(CONFIG.SHEETS.WEEKLY),tokens:Math.max(0,cnt(CONFIG.SHEETS.TOKENS)-1),logs:cnt(CONFIG.SHEETS.LOGS),
audit:cnt(CONFIG.SHEETS.AUDIT),notifLog:cnt(CONFIG.SHEETS.NOTIF_LOG),ctrEmails:cnt(CONFIG.SHEETS.CTR_EMAILS),
vorAgg:cnt(CONFIG.SHEETS.VOR_AGG),uiDict:cnt(CONFIG.SHEETS.UI_DICT),notes:cnt(CONFIG.SHEETS.NOTES),
deviations:cnt(CONFIG.SHEETS.DEV),photos:cnt(CONFIG.SHEETS.PHOTO_IDX)};
let quotaLeft=null,quotaError='';try{quotaLeft=MailApp.getRemainingDailyQuota()}catch(e){
const m=String(e&&e.message||e);quotaError=/send_mail|MailApp|разрешени/i.test(m)?'Требуется подтвердить права в меню Google Таблицы':m}
let eco=null;try{eco=Notifications.ecosystem(a,{nocache:false})}catch(e){}
let usersCount=0,activeUsersCount=0;try{const ul=(Auth.list().users||[]);usersCount=ul.length;activeUsersCount=ul.filter(u=>u.status==='Активен').length}catch(e){}
let formsCount=0;try{formsCount=(Forms.list().forms||[]).length}catch(e){}
let ssUrl='';try{ssUrl=ss.getUrl()||''}catch(e){}
return{appVersion:APP_VERSION,dataVer:dataVer_(),authVer:authVer_(),syncVersion:dataVer_()+'.'+authVer_(),
tz:CONFIG.TZ,mskDate:msk.dateStr,mskTime:msk.hhmm,mskFull:msk.dateStr+' '+(msk.timeStr||msk.hhmm),
quotaLeft:quotaLeft,quotaError:quotaError,triggers:tr,sheets:sheets,notifStats:eco?eco.stats:null,notifSettings:eco?eco.settings:null,
usersCount:usersCount,activeUsersCount:activeUsersCount,formsCount:formsCount,spreadsheetUrl:ssUrl}}
const WRITE_ACTIONS=['saveConclusion','submitDailyReport','uploadReportPhoto','updateReportRow','updateRegistryItem',
'updateFinanceItem','finOpSave','finOpStatus','saveNote','saveUi','finOpDelete','initCalculations','saveVor','fixWeek','submitWeeklyReport','updateWeeklyReport','adminCreateUser',
'adminToggleUser','adminUpdatePermissions','adminRotateToken','adminCreateContractor','adminUpdateContractor',
'adminDeleteContractor','adminAddForm','adminToggleForm','adminRemoveForm','purgePhoto','purgeReportRow',
'purgeDayBlock','purgeWeekSnapshot','purgeWeeklyRow','purgeLogs','purgeAudit','purgeNotifLog','indexDrive','indexPhotos','highlightToday','adminSelfTest',
'saveContractorEmail','runDeadlineNotifications','saveNotificationSettings','adminFlushCache','adminInstallTriggers'];
function apiDispatch(request){
const req=request&&typeof request==='object'?request:{},action=String(req.action||'').trim(),
p=req.payload&&typeof req.payload==='object'&&!Array.isArray(req.payload)?req.payload:{},token=String(req.token||'').trim();
try{
if(!token)return fail_('Токен доступа не указан.');
if(!RateLimiter.check_(token))return fail_('Превышен лимит запросов. Подождите минуту.');
if(WRITE_ACTIONS.indexOf(action)>=0&&!RateLimiter.checkWrite_(token))
return fail_('Слишком много записей за минуту. Подождите немного.');
const quiet=['getDashboard','refresh','getSyncState','getVorVersion','getReportWindow','reportsIndex','getReportDay',
'photoData','getContractorContext','getPreviousDayTemplate','getPortfolio','getWeeklyForms','vorTotals','bootstrap',
'getNotificationEcosystem','adminSystemStatus'].indexOf(action)>=0;
const a=Auth.auth(token,action,quiet);
if(!a.valid)throw new Error(a.reason||'Доступ запрещён.');
const need=x=>Auth.need(a,x);let data;
switch(action){
case 'getSyncState':data={version:dataVer_()+'.'+authVer_()};break;
case 'getDashboard':case 'refresh':data=dashboard_(a,p.date||null);break;
case 'getReportWindow':need('can_view_reports');data=Report.window(a,p.days);break;
case 'reportsIndex':need('can_view_reports');data=Report.index(a);break;
case 'getReportDay':need('can_view_reports');data=Report.day(a,String(p.date||''));break;
case 'photoData':data=Drive.photoData(a,p);break;
case 'getContractorContext':need('can_submit_daily');data=Registry.context(a);break;
case 'getPreviousDayTemplate':need('can_submit_daily');
data=Registry.template(a,scoped_(a.role)?scopeName_(a):(p.contractor||scopeName_(a)),p.city,p.workType);break;
case 'checkDailyDraft':need('can_submit_daily');
data=Fraud.check(a,p,{ctr:scoped_(a.role)?scopeName_(a):p.contractor,vorNames:p.vorNames||[]});break;
case 'submitDailyReport':need('can_submit_daily');data=Report.submitDaily(a,p);break;
case 'uploadReportPhoto':need('can_submit_daily');data=Report.uploadPhoto(a,p);break;
case 'saveConclusion':if(normRole_(a.role)!=='DEV_ROOT'&&normRole_(a.role)!=='DIRECTOR')need('can_edit_conclusion');data=Report.conclusion(a,p);break;
case 'updateReportRow':if(normRole_(a.role)!=='DEV_ROOT'&&!a.permissions.can_edit_registry&&!a.permissions.can_submit_daily)throw new Error('Недостаточно прав для редактирования отчёта.');data=Report.updateRow(a,p);break;
case 'updateRegistryItem':need('can_edit_registry');data=Registry.update(a,p);break;
case 'updateFinanceItem':need('can_edit_finance');data=Finance.update(a,p);break;
case 'getUi':data=getUi_();break;
case 'saveUi':data=saveUi_(a,p);break;
case 'getNotes':need('can_view_reports');data=getNotes_(a);break;
case 'saveNote':data=saveNote_(a,p);break;
case 'finOpSave':need('can_edit_finance');data=FinOps.save(a,p);break;
case 'finOpStatus':need('can_edit_finance');data=FinOps.setStatus(a,p);break;
case 'finOpDelete':need('can_edit_finance');data=FinOps.remove(a,p);break;
case 'initCalculations':need('can_edit_finance');data=Finance.init(a,p.force===true);break;
case 'getWeeklyForms':need('can_view_reports');data=VOR.books(a);break;
case 'loadVorSheet':need('can_view_reports');data=VOR.load(a,p);break;
case 'getVorVersion':need('can_view_reports');data={version:VOR.load(a,p).version};break;
case 'vorTotals':need('can_view_reports');data=VOR.totals(a);break;
case 'rebuildVorTotals':devOnly_(a);data=VOR.rebuildTotals(a);break;
case 'saveVor':need('can_submit_weekly');data=VOR.save(a,p);break;
case 'fixWeek':need('can_submit_weekly');data=VOR.fixWeek(a,p);break;
case 'getDeviations':data=VOR.deviations(a);break;
case 'submitWeeklyReport':need('can_submit_weekly');data=Report.submitWeekly(a,p);break;
case 'updateWeeklyReport':need('can_submit_weekly');data=Report.updateWeekly(a,p);break;
case 'getPortfolio':data=Drive.portfolio(a,p);break;
case 'highlightToday':devOnly_(a);data=highlightToday_();break;
case 'bootstrap':{const out={config:publicConfig_(),dashboard:dashboard_(a,p.date||null)};
try{if(a.permissions.can_view_reports)out.index=Report.index(a)}catch(e){}
try{if(a.permissions.can_view_reports)out.notes=getNotes_(a).notes}catch(e){}
try{out.uiMap=getUi_().map}catch(e){}
try{if(a.permissions.can_view_reports)out.vorTotals=VOR.totals(a).totals}catch(e){}
try{if(a.permissions.can_admin_users)out.forms=Forms.list()}catch(e){}
try{if(a.role==='DEV_ROOT'||a.role==='DIRECTOR')out.deviations=VOR.deviations(a).items}catch(e){}
try{if(a.permissions.canViewPortfolio||a.role==='DEV_ROOT')out.portfolio=Drive.portfolio(a,{limit:600})}catch(e){}
try{out.ecosystem=Notifications.ecosystem(a)}catch(e){}
data=out;break}
case 'getNotificationEcosystem':data=Notifications.ecosystem(a,{nocache:p.nocache===true});break;
case 'saveContractorEmail':data=Notifications.saveContractorEmail(a,p);break;
case 'runDeadlineNotifications':devOnly_(a);data=Notifications.runManual(a,p);break;
case 'saveNotificationSettings':devOnly_(a);data=Notifications.saveSettings(a,p);break;
case 'adminListUsers':need('can_admin_users');devOnly_(a);data=Auth.list();break;
case 'adminCreateUser':need('can_admin_users');devOnly_(a);data=Auth.create(a,p);break;
case 'adminToggleUser':need('can_admin_users');devOnly_(a);data=Auth.toggle(a,p);break;
case 'adminUpdatePermissions':need('can_admin_users');devOnly_(a);data=Auth.perms(a,p);break;
case 'adminRotateToken':need('can_admin_users');devOnly_(a);data=Auth.rotate(a,p);break;
case 'adminCreateContractor':need('can_admin_users');devOnly_(a);data=Admin.createContractor(a,p);break;
case 'adminUpdateContractor':need('can_admin_users');devOnly_(a);data=Admin.updateContractor(a,p);break;
case 'adminDeleteContractor':need('can_admin_users');devOnly_(a);data=Admin.deleteContractor(a,p);break;
case 'adminListForms':need('can_admin_users');devOnly_(a);data=Forms.list();break;
case 'adminDiscoverBook':need('can_admin_users');devOnly_(a);data=Forms.discover(a,p);break;
case 'adminAddForm':need('can_admin_users');devOnly_(a);data=Forms.add(a,p);break;
case 'adminToggleForm':need('can_admin_users');devOnly_(a);data=Forms.toggle(a,p);break;
case 'adminRemoveForm':need('can_admin_users');devOnly_(a);data=Forms.remove(a,p);break;
case 'purgePhoto':devOnly_(a);data=Purge.photo(a,p);break;
case 'purgeReportRow':devOnly_(a);data=Purge.reportRow(a,p);break;
case 'purgeDayBlock':devOnly_(a);data=Purge.dayBlock(a,p);break;
case 'purgeWeekSnapshot':devOnly_(a);data=Purge.weekSnapshot(a,p);break;
case 'purgeWeeklyRow':devOnly_(a);data=Purge.weeklyRow(a,p);break;
case 'purgeLogs':devOnly_(a);data=Purge.logs(a,p);break;
case 'purgeAudit':devOnly_(a);data=Purge.audit(a,p);break;
case 'purgeNotifLog':devOnly_(a);data=Notifications.purgeLogs(a,p);break;
case 'indexDrive':devOnly_(a);data=Drive.indexLinks();break;
case 'indexPhotos':devOnly_(a);data=Drive.indexPhotos();break;
case 'adminSystemStatus':devOnly_(a);data=systemStatus_(a);break;
case 'adminFlushCache':devOnly_(a);bumpData_();bumpAuth_();cDel_('ui_dict');cDel_('notes_raw');cDel_('vor_totals');{let vorSh=0,vorErr='';try{vorSh=VOR.rebuildTotals(a).sheets||0}catch(e){vorErr=String(e&&e.message||e)}try{Audit.log(a,'Кэш и ВОР','SYSTEM','сброс','','Агрегаты ВОР: '+vorSh+(vorErr?' (ошибка: '+vorErr+')':''))}catch(e){}data={success:true,flushed:true,vorSheets:vorSh,vorError:vorErr,syncVersion:dataVer_()+'.'+authVer_()}}break;
case 'adminInstallTriggers':devOnly_(a);{const tr=installManagedTriggersQuiet_(),th=Notifications.triggerHealth_(),eco=Notifications.ecosystem(a,{nocache:true});try{Audit.log(a,'Триггеры МСК','SYSTEM','установка','',String(th.totalManaged)+'/7'+(tr.errors&&tr.errors.length?' ('+tr.errors.slice(0,2).join('; ')+')':''))}catch(e){}data={success:true,ok:!!(tr.ok&&th.totalManaged===7),installed:th.totalManaged,attempted:tr.attempted||7,errors:tr.errors||[],handlers:tr.handlers,triggers:th,ecosystem:eco}}break;
case 'adminSelfTest':devOnly_(a);data=selfTest_(a);break;
default:throw new Error('Неизвестное действие API: '+action)}
return ok_(data)}catch(e){return fail_(e.message||e)}}
function doGet(e){
const token=e&&e.parameter&&e.parameter.token?String(e.parameter.token).trim():'',
tab=e&&e.parameter&&e.parameter.tab?String(e.parameter.tab).trim():'',
rawHost=e&&e.parameter&&e.parameter.host?String(e.parameter.host).trim():'',
rawCh=e&&e.parameter&&e.parameter.ch?String(e.parameter.ch).trim():'',
rawSafe=e&&e.parameter&&e.parameter.safe?String(e.parameter.safe).trim():'',
wrapHost=/^(https:\/\/[a-z0-9-]+\.github\.io|http:\/\/localhost(?::\d+)?|http:\/\/127\.0\.0\.1(?::\d+)?)$/i.test(rawHost)?rawHost:'',
wrapCh=/^[a-f0-9]{16,64}$/i.test(rawCh)?rawCh:'',
wrapSafe=/^\d{1,3}(?:,\d{1,3}){3}$/.test(rawSafe)?rawSafe:'',
denied=m=>HtmlService.createHtmlOutput(deniedHtml_(m,wrapHost)).setTitle('Доступ ограничен — ВБИ')
.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
try{
if(!token)return denied('Токен доступа не указан.');
if(!RateLimiter.check_(token))return denied('Превышен лимит запросов. Попробуйте через минуту.');
const a=Auth.auth(token,'Вход в веб-приложение',false);
if(!a.valid)return denied(a.reason);
let initial;
try{initial=dashboard_(a,null)}
catch(err){initial={user:userObject_(a),summary:{rows:[],totals:{}},
report:{cards:[],archiveCards:[],availableDates:[],weekly:[]},
finance:{visible:false,blocks:[]},vorBooks:[],portfolioAllowed:false,bootError:String(err&&err.message)}}
initial.initialTab=tab||'summary';
initial.wrapHost=wrapHost;
initial.wrapCh=wrapCh;
initial.wrapSafe=wrapSafe;
const t=HtmlService.createTemplateFromFile('Index');
t.INITIAL_DATA_JSON=JSON.stringify(initial).replace(/</g,'\\u003c').replace(/>/g,'\\u003e')
.replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029');
return t.evaluate().setTitle('ВБИ — RWB')
.addMetaTag('viewport','width=device-width, initial-scale=1, viewport-fit=cover')
.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)}
catch(fatal){return denied('Критическая ошибка загрузки: '+String(fatal&&fatal.message))}}
function escAttr_(s){return String(s||'').replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]))}
function deniedHtml_(reason,optHost){
const safe=escAttr_(reason||'Доступ ограничен.');
let safeUrl=escAttr_(optHost||'');
if(!safeUrl){
try{const ts=DAL.ss().getSheetByName(CONFIG.SHEETS.TOKENS);
const b1=ts?String(ts.getRange('B1').getDisplayValue()||'').trim():'';
if(b1&&b1.indexOf('http')===0)safeUrl=escAttr_(b1)}catch(e){}
}
if(!safeUrl)safeUrl=escAttr_(ScriptApp.getService().getUrl()||'');
return '<!DOCTYPE html><html lang="ru"><head><meta charset="UTF-8">'+
'<meta name="viewport" content="width=device-width,initial-scale=1"><meta name="referrer" content="no-referrer">'+
'<title>Доступ ограничен — ВБИ</title>'+
'<style>*{box-sizing:border-box}body{font-family:Inter,system-ui,sans-serif;background:#140A18;color:#F4EDF7;display:flex;align-items:center;'+
'justify-content:center;min-height:100vh;margin:0;padding:24px}.box{background:#20122A;border:1px solid rgba(255,255,255,.15);'+
'padding:32px;border-radius:20px;width:min(440px,100%);text-align:center;box-shadow:0 24px 60px rgba(0,0,0,.45)}'+
'h1{color:#E879C9;font-size:22px;margin:0 0 10px}p{color:#BCA9C8;line-height:1.5;font-size:14px;margin:0 0 16px}'+
'input{width:100%;font-size:15px;padding:12px 14px;border-radius:12px;border:1px solid rgba(255,255,255,.22);background:rgba(0,0,0,.35);color:#fff;margin-bottom:10px}'+
'button{width:100%;font-size:14px;font-weight:600;padding:12px 18px;border:0;border-radius:12px;background:linear-gradient(120deg,#2A0B31,#6B1D7B,#CB11AB);color:#fff;cursor:pointer}'+
'.hint{font-size:12px;color:#8D7B9B;margin-top:14px;margin-bottom:0}</style></head>'+
'<body><div class="box"><h1>Доступ ограничен</h1><p>'+safe+'</p>'+
'<form id="f" autocomplete="off"><input id="t" type="password" required placeholder="Введите токен (rwb_...)" autocomplete="off"><button type="submit">Войти</button></form>'+
'<p class="hint">Рекомендуется входить через защищённый портал GitHub Pages, который автоматически скрывает токен из адресной строки.</p></div>'+
'<script>(function(){var base='+JSON.stringify(safeUrl)+';document.getElementById("f").addEventListener("submit",function(e){e.preventDefault();var v=document.getElementById("t").value.trim();if(!v||!base)return;var sep=base.indexOf("?")>=0?"&":"?";window.top.location.href=base+sep+"token="+encodeURIComponent(v)})})();</script></body></html>'}

/* ══════════ 06_CacheAndDiagnostics · ЧЕСТНЫЙ САМОТЕСТ ══════════ */
function selfTest_(a){
const cases=[],add=(name,fn)=>{try{const r=fn();
cases.push({name:name,ok:r===true,info:r===true?'OK':String(r)})}
catch(e){cases.push({name:name,ok:false,info:String(e.message||e)})}};
const A=role=>({valid:true,role:role,label:'TEST '+role,contractorScope:scoped_(role)?'ООО "Альта"':'',
token:'',permissions:defaultPerms_(role)}),
ANY=()=>{const p=defaultPerms_('CONTRACTOR');p.can_edit_daily_anytime=true;
return{valid:true,role:'CONTRACTOR',label:'TEST ANY',contractorScope:'ООО "Альта"',token:'',permissions:p}};
const td=today_(),TMP='__RWB_SELFTEST__',TMP2='__RWB_SELFTEST_FMT__';
add('01 DEV_ROOT: все права',()=>PERM_KEYS.every(k=>defaultPerms_('DEV_ROOT')[k]===true));
add('02 DIRECTOR: только просмотр',()=>{const p=defaultPerms_('DIRECTOR');
return p.can_view_summary&&!p.can_submit_daily&&!p.can_admin_users});
add('03 OBSERVER_2: просмотр + презентация',()=>{const p=defaultPerms_('OBSERVER_2');
return p.can_view_reports&&p.presentation_mode&&!p.canViewPortfolio});
add('04 CONTRACTOR: отчёты и ВОР',()=>{const p=defaultPerms_('CONTRACTOR');
return p.can_submit_daily&&p.can_submit_weekly&&!p.can_admin_users&&!p.canViewPortfolio});
add('05 Подрядчик без свободной правки по умолчанию',()=>defaultPerms_('CONTRACTOR').can_edit_daily_anytime===false);
add('06 DEV_ROOT не теряет права при урезанном JSON',()=>safePerms_('{"can_submit_weekly":false}','DEV_ROOT').can_submit_weekly===true);
add('07 CONTRACTOR: JSON не даёт админку',()=>safePerms_('{"can_admin_users":true}','CONTRACTOR').can_admin_users===false);
add('08 Ключ свободной правки сохраняется',()=>safePerms_('{"can_edit_daily_anytime":true}','CONTRACTOR').can_edit_daily_anytime===true);
add('09 Изоляция: кавычки/ОПФ/регистр',()=>inScope_('ООО «АЛЬТА»',A('CONTRACTOR'))===true);
add('10 Изоляция: другой подрядчик отсечён',()=>inScope_('ООО "СеверСтрой"',A('CONTRACTOR'))===false);
add('11 Изоляция: похожее имя не проходит',()=>inScope_('Альта-Строй',A('CONTRACTOR'))===false);
add('12 DEV_ROOT видит все строки',()=>inScope_('Любой',A('DEV_ROOT'))===true);
add('13 Подрядчик правит СВОЙ отчёт сегодня',()=>canEditReport_(A('CONTRACTOR'),'ООО "Альта"',td)===true);
add('14 Подрядчик правит СВОЙ отчёт вчера',()=>canEditReport_(A('CONTRACTOR'),'ООО "Альта"',shift_(td,-1))===true);
add('15 Подрядчик НЕ правит чужой отчёт',()=>canEditReport_(A('CONTRACTOR'),'ООО "СеверСтрой"',td)===false);
add('16 Свободная правка снимает окно D+400',()=>canEditReport_(ANY(),'ООО "Альта"',shift_(td,-400))===true);
add('17 Без права окно D+400 закрыто',()=>canEditReport_(A('CONTRACTOR'),'ООО "Альта"',shift_(td,-400))===false);
add('18 DEV_ROOT правит всегда',()=>canEditReport_(A('DEV_ROOT'),'Любой',shift_(td,-400))===true);
add('19 updateReportRow не требует can_edit_registry',
()=>{const s=apiDispatch.toString(),i=s.indexOf("case 'updateReportRow':");if(i<0)return false;const seg=s.slice(i,s.indexOf('break;',i));return seg.indexOf("need('can_edit_registry')")<0&&seg.indexOf('Report.updateRow')>=0});
add('20 Date листа ↔ строка «21.12.2026» равны',()=>sameVal_(new Date(2026,11,21),'21.12.2026')===true);
add('21 Строка ↔ Date листа равны (обратный порядок)',()=>sameVal_('21.12.2026',new Date(2026,11,21))===true);
add('22 Date ↔ Date одного дня равны',()=>sameVal_(new Date(2026,11,21,9,30),new Date(2026,11,21,23,59))===true);
add('23 Разные даты НЕ равны',()=>sameVal_(new Date(2026,11,21),'22.12.2026')===false);
add('24 Форматированные суммы равны числу',()=>sameVal_('132896932.9','132 896 932,90 ₽')===true);
add('25 Проценты «53.67» и «53,67 %» равны',()=>sameVal_('53.67','53,67 %')===true);
add('26 Разные числа НЕ равны (защита от «всё равно»)',()=>sameVal_('140','13,2')===false&&sameVal_(140,13.2)===false);
add('27 Дата не равна числу',()=>sameVal_(new Date(2026,11,21),'140')===false);
add('28 Антифрод: повтор описания НЕ блокирует',()=>Fraud.check(A('CONTRACTOR'),
{date:td,workDescription:'Прокладка трубы по оси А, участок 1',peopleCount:'4',scheduleMove:'в графике'},
{ctr:'ООО "Альта"',vorNames:['Прокладка трубы по оси А, участок 1']}).blockers.length===0);
add('29 Антифрод: 0 чел. + объём → warning',()=>Fraud.check(A('CONTRACTOR'),
{date:td,peopleCount:'0',workVolume:'50',workUnit:'м',workDescription:'Прокладка трубы',dsSection:'НВК'},
{ctr:'ООО "Альта"',vorNames:['Монтаж']}).warnings.some(w=>w.code==='PEOPLE_VOLUME'));
add('30 Антифрод: «в графике» + простой',()=>Fraud.check(A('CONTRACTOR'),
{date:td,scheduleMove:'нет',workDescription:'Работы остановлены, ожидаем материал',peopleCount:'5'},
{ctr:'ООО "Альта"',vorNames:['Монтаж']}).warnings.some(w=>w.code==='GRAPH_STOP'));
add('31 Внесметные работы → памятка без блокировки',()=>{const v=Fraud.check(A('CONTRACTOR'),
{date:td,workDescription:'Уборка мусора и такелажные работы',peopleCount:'4',scheduleMove:'в графике'},
{ctr:'ООО "Альта"',vorNames:['Монтаж трубы','Затяжка кабеля']});return v.blockers.length===0&&v.memos.length>0});
add('32 График: «нет» → без сдвига, «Нет» → сдвиг',
()=>GN.parse('нет').shift===false&&GN.parse('нет').canonical==='Да'&&GN.parse('Нет').shift===true);
add('33 График: фразы отсутствия сдвига',
()=>['сдвига нет','без сдвига','в графике','0','-','НЕТ'].every(x=>GN.parse(x).shift===false));
add('34 Защита от формульных инъекций',
()=>['=1+1','+1','-1','@SUM'].every(x=>guard_(x).charAt(0)==="'")&&guard_('текст')==='текст');
add('35 Валидация дат',()=>ruOk_('29.02.2024')&&!ruOk_('31.04.2026')&&!ruOk_('2026-12-15'));
add('36 Границы даты отчёта (-30…+1)',()=>{let ok=true;
try{assertDate_(td);assertDate_(shift_(td,-30));assertDate_(shift_(td,1))}catch(e){ok=false}
let rej=0;[-31,2].forEach(n=>{try{assertDate_(shift_(td,n))}catch(e){rej++}});return ok&&rej===2});
add('37 Лимит записи срабатывает',()=>{const t='st_'+Date.now();let b=false;
for(let i=0;i<CONFIG.WRITE_RATE+2;i++)if(!RateLimiter.checkWrite_(t)){b=true;break}return b});
add('38 ВОР: парсинг превышения',()=>{const d=VOR.deviation('Фактически выполнено 120, объем превышен на 20 м.',100,'м');
return !!d&&d.type==='over'&&Math.abs(d.delta-20)<1e-9});
add('39 Архив по стадии и проценту',()=>archived_('Работы остановлены. Расторжение',40,'')===true&&
archived_('В работе',100,'')===true&&archived_('В работе',40,'')===false);
add('40 Энтропия токена и отпечаток',()=>{const t=newToken_('ctr_'),f=fp_(t);
return /^rwb_[A-Za-z0-9_-]{43}$/.test(t)&&t.length===47&&f.length===10&&t.indexOf(f)<0});
add('41 Распознавание колонок ВОР',()=>{
const h1=['№ п/п','Виды Работ','Дата начала','Дата конца','Ед. измерения','Проект','Факт','Материалы','','Работы','',
'Всего по факту','Всего по проекту','% выполнения','Примечания'],
h2=['','','','','','','','Цена за ед.','Итого','Цена за ед.','Итого','','','',''],
dv=[['Сроки'],[''],h1,h2];
for(let i=0;i<3;i++)dv.push([String(i+1),'Работа '+(i+1),'','','шт.','10','0','100','0','50','0','0','1000','0','']);
dv.push(['','ИТОГО ПО СМЕТЕ','','','','','','','0','','0','0','1000','0','']);
dv.push(['','','','']);dv.push(['Неделя','Проценты','Разница','Итог']);
const m=VOR.detect(dv);
return m.headerRow===3&&m.dataStart===5&&m.totalRow===8&&m.weekRow===10&&m.map.fact===7&&m.map.pct===14&&m.map.note===15});
add('42 Умный вывод: без фото → warn, с фото → ok',
()=>Smart.build({hasReport:true,scheduleMove:'в графике',workDescription:'Монтаж',photos:[]}).tone==='warn'&&
Smart.build({hasReport:true,scheduleMove:'в графике',workDescription:'Монтаж',photos:[{id:'x'}]}).tone==='ok');
add('43 API: правка возвращает written/verified/row',()=>{const s=Report.updateRow.toString();
return s.indexOf('verified:')>=0&&s.indexOf('row:fresh')>=0&&s.indexOf('idemKey_(\'edit\'')>=0});
add('44 Подсветка меняет ТОЛЬКО колонку даты (заливки и шрифты соседей целы)',()=>{
const ss=DAL.ss();let sh=ss.getSheetByName(TMP2);if(sh)ss.deleteSheet(sh);sh=ss.insertSheet(TMP2);
try{
sh.getRange(1,1,9,5).setBackground('#d9ead3');
sh.getRange(2,3,8,1).setBackground('#fff2cc');
sh.getRange(2,4,8,1).setFontWeight('bold');
sh.getRange(2,5,8,1).setFontStyle('italic');
sh.getRange(2,2,4,1).mergeVertically();
sh.getRange(6,2,4,1).mergeVertically();
SpreadsheetApp.flush();
const sp=[{dateStr:shift_(td,-1),startRow:2,endRow:5,spanEnd:5},{dateStr:td,startRow:6,endRow:9,spanEnd:9}];
const r=applyDateAccents_(sh,sp,td,CONFIG.DATE_COL);
SpreadsheetApp.flush();
const neighbourFill=sh.getRange(3,3).getBackground().toLowerCase(),
headerFill=sh.getRange(1,1).getBackground().toLowerCase(),
neighbourBold=sh.getRange(3,4).getFontWeight(),
neighbourItalic=sh.getRange(3,5).getFontStyle(),
todayFill=sh.getRange(6,2).getBackground().toLowerCase(),
pastFill=sh.getRange(2,2).getBackground().toLowerCase();
return r.painted===1&&r.cleared===1&&neighbourFill==='#fff2cc'&&headerFill==='#d9ead3'&&
neighbourBold==='bold'&&neighbourItalic==='italic'&&
todayFill===CONFIG.TODAY_DATE_BG.toLowerCase()&&pastFill!==CONFIG.TODAY_DATE_BG.toLowerCase();
}finally{ss.deleteSheet(sh);SpreadsheetApp.flush()}});
add('45 Акцент только на текущем дне (прошлое/будущее нейтральны)',()=>{
const ss=DAL.ss();let sh=ss.getSheetByName(TMP2);if(sh)ss.deleteSheet(sh);sh=ss.insertSheet(TMP2);
try{
const sp=[{dateStr:shift_(td,-2),startRow:2,endRow:3,spanEnd:3},
{dateStr:shift_(td,-1),startRow:4,endRow:5,spanEnd:5},
{dateStr:td,startRow:6,endRow:7,spanEnd:7},
{dateStr:shift_(td,1),startRow:8,endRow:9,spanEnd:9}];
const r=applyDateAccents_(sh,sp,td,CONFIG.DATE_COL);SpreadsheetApp.flush();
const acc=CONFIG.TODAY_DATE_BG.toLowerCase();
return r.painted===1&&r.cleared===3&&sh.getRange(6,2).getBackground().toLowerCase()===acc&&
sh.getRange(2,2).getBackground().toLowerCase()!==acc&&sh.getRange(4,2).getBackground().toLowerCase()!==acc&&
sh.getRange(8,2).getBackground().toLowerCase()!==acc;
}finally{ss.deleteSheet(sh);SpreadsheetApp.flush()}});
add('46 Формулы не затираются + реальный конфликт + перезапись DEV',()=>{
const ss=DAL.ss();let sh=ss.getSheetByName(TMP);if(sh)ss.deleteSheet(sh);sh=ss.insertSheet(TMP);
try{
sh.getRange(1,1,1,4).setValues([['A','B','C','D']]);
sh.getRange(2,1,1,4).setValues([['старт','=1+1','100','текст']]);
const g=DAL.write(sh,2,{2:'ЗАМЕНА',3:250}),fOk=sh.getRange(2,2).getFormula()==='=1+1';
sh.getRange(2,1).setValue('изменено_в_таблице');SpreadsheetApp.flush();
const spec={stage:{col:1,kind:'text'},notes:{col:4,kind:'text'}},
pl={base:{stage:'старт',notes:'текст'},stage:'моё',notes:'моё примечание'};
const m1=merge_(sh,2,spec,pl,false),cf=m1.conflicts.length===1&&m1.conflicts[0].field==='stage';
const m2=merge_(sh,2,spec,pl,true),ow=m2.overwritten.length===1&&m2.updates[1]==='моё';
DAL.rows(sh,60);const grew=sh.getMaxRows()>=60,nr=DAL.template(sh,2,2,4);
return fOk&&g.skipped===1&&g.written===1&&cf&&ow&&grew&&
sh.getRange(nr,2).getFormula()==='=1+1'&&sh.getRange(nr,1).getDisplayValue()==='';
}finally{ss.deleteSheet(sh);SpreadsheetApp.flush()}});
add('47 Правка даты с Date в листе не даёт ложного конфликта',()=>{
const ss=DAL.ss();let sh=ss.getSheetByName(TMP);if(sh)ss.deleteSheet(sh);sh=ss.insertSheet(TMP);
try{
sh.getRange(1,1,1,2).setValues([['Дата','Текст']]);
sh.getRange(2,1).setValue(new Date(2026,11,21));sh.getRange(2,2).setValue('исходный');
SpreadsheetApp.flush();
const spec={d:{col:1,kind:'date'},t:{col:2,kind:'text'}};
const same=merge_(sh,2,spec,{d:'21.12.2026',t:'исходный',base:{d:'21.12.2026',t:'исходный'}},false);
const changed=merge_(sh,2,spec,{d:'21.12.2026',t:'новый',base:{d:'21.12.2026',t:'исходный'}},false);
return same.conflicts.length===0&&Object.keys(same.updates).length===0&&
changed.conflicts.length===0&&changed.updates[2]==='новый';
}finally{ss.deleteSheet(sh);SpreadsheetApp.flush()}});
add('48 Реальная запись значения в лист читается обратно',()=>{
const ss=DAL.ss();let sh=ss.getSheetByName(TMP);if(sh)ss.deleteSheet(sh);sh=ss.insertSheet(TMP);
try{
sh.getRange(1,1,1,2).setValues([['Объём','Ед.']]);
sh.getRange(2,1,1,2).setValues([['140','м²']]);SpreadsheetApp.flush();
const spec={vol:{col:1,kind:'text'},unit:{col:2,kind:'text'}};
const m=merge_(sh,2,spec,{vol:'13,2',unit:'м²',base:{vol:'140',unit:'м²'}},true);
const res=DAL.write(sh,2,m.updates);SpreadsheetApp.flush();
return res.written===1&&sh.getRange(2,1).getDisplayValue()==='13,2';
}finally{ss.deleteSheet(sh);SpreadsheetApp.flush()}});
add('49 Идемпотентность правки не блокируется ключом создания (без записи в боевой лист)',()=>{
const t='tok_'+Date.now(),kCreate=idemKey_('daily',t,'req1'),kEdit=idemKey_('edit',t,'req1'),kPhoto=idemKey_('photo',t,'req1');
return kCreate!==kEdit&&kCreate!==kPhoto&&kEdit!==kPhoto&&kEdit.indexOf('i_edit_')===0});
add('50 Кэш чанками читается обратно',()=>{const k='st_cache_'+Date.now(),s='x'.repeat(200000);
cPut_(k,s,60);const got=cGet_(k);cDel_(k);return got===s});
add('51 Защита от формульных инъекций с ведущими пробелами',
()=>[' =1+1','\t+1',' -1',' @SUM'].every(x=>guard_(x).charAt(0)==="'")&&guard_('Обычный текст')==='Обычный текст');
add('52 Мемоизация ver_ обновляется при bump_',()=>{const k='RWB_TEST_VER_'+Date.now(),v1=ver_(k),v2=bump_(k);
PropertiesService.getScriptProperties().deleteProperty(k);delete _vm[k];return String(v2)===String(Number(v1)+1)});
add('53 VOR.assertRead не пускает пользователя без прав чтения',()=>{let blocked=false;
try{VOR.assertRead({valid:true,role:'OBSERVER_1',permissions:defaultPerms_('OBSERVER_1')},'no_such_book')}catch(e){blocked=true}
return blocked});
add('54 apiDispatch: vorTotals защищён can_view_reports',
()=>apiDispatch.toString().indexOf("case 'vorTotals':need('can_view_reports')")>=0);
add('55 DAL.write использует пакетный setValues',
()=>DAL.write.toString().indexOf('rng.setValues([vals])')>=0);
add('56 apiDispatch отклоняет пустой токен до RateLimiter',
()=>apiDispatch.toString().indexOf("if(!token)return fail_(")>=0);
add('57 getPreviousDayTemplate изолирован по подрядчику',
()=>apiDispatch.toString().indexOf("scoped_(a.role)?scopeName_(a):(p.contractor||scopeName_(a))")>=0);
add('58 Report.conclusion проверяет inScope_',
()=>Report.conclusion.toString().indexOf("if(scoped_(a.role)&&!inScope_(ctr,a))")>=0);
add('59 Drive.portfolio фильтрует по inScope_ для scoped ролей',
()=>Drive.portfolio.toString().indexOf("if(scoped_(a.role))rows=rows.filter(r=>inScope_(r[2],a))")>=0);
add('60 VOR.deviations фильтрует по книгам/автору для scoped ролей',
()=>VOR.deviations.toString().indexOf("if(scoped_(a.role)){allowSheets={}")>=0);
add('61 Криптотокен rwb_ (URL-safe Base64, 47 символов) и маска',()=>{
const t=newToken_('ctr_'),m=maskToken_(t);
return /^rwb_[A-Za-z0-9_-]{43}$/.test(t)&&t.length===47&&/^rwb_.{4}….{4}$/.test(m)&&m!==t&&m.length===13});
add('62 Постоянное время сравнения timingSafeEq_',()=>
timingSafeEq_('rwb_abc123','rwb_abc123')===true&&timingSafeEq_('rwb_abc123','rwb_abc124')===false&&
timingSafeEq_('short','longer')===false&&timingSafeEq_('','')===false);
add('63 Санитизация прав: CONTRACTOR/OBSERVER не получают админку/правки',()=>{
const pC=safePerms_('{"can_admin_users":true,"can_edit_registry":true,"can_edit_finance":true,"can_edit_conclusion":true}','CONTRACTOR');
const pO=safePerms_('{"can_admin_users":true,"can_submit_daily":true,"can_submit_weekly":true,"can_edit_daily_anytime":true}','OBSERVER_2');
const pD=safePerms_('{"can_admin_users":true,"can_edit_daily_anytime":true}','DIRECTOR');
return !pC.can_admin_users&&!pC.can_edit_registry&&!pC.can_edit_finance&&!pC.can_edit_conclusion&&
!pO.can_admin_users&&!pO.can_submit_daily&&!pO.can_submit_weekly&&!pO.can_edit_daily_anytime&&
!pD.can_admin_users&&!pD.can_edit_daily_anytime});
add('64 Блок создания DEV_ROOT и пустого contractorScope',()=>{
const emptyScopeUser={valid:true,role:'CONTRACTOR',label:'Хитрый Подрядчик',contractorScope:'',permissions:defaultPerms_('CONTRACTOR')};
let blockedCreate=false;
try{appendToken_({getRange:()=>({getDisplayValue:()=>''}),getLastRow:()=>3,getMaxRows:()=>10,appendRow:()=>{}},{role:'DEV_ROOT',label:'Bad'})}catch(e){blockedCreate=true}
return blockedCreate&&scopeName_(emptyScopeUser)===''&&inScope_('Хитрый Подрядчик',emptyScopeUser)===false&&inScope_('',A('CONTRACTOR'))===false});
add('65 Защита от чтения/записи чужого подрядчика (ВОР и фото)',()=>{
let blockedVor=false;
try{VOR.assertFormBinding_(A('CONTRACTOR'),'unknown_book_id','Sheet1')}catch(e){blockedVor=true}
return blockedVor&&Drive.photoData.toString().indexOf('fileInContractorScope_')>=0&&Report.updateRow.toString().indexOf('origCtr')>=0});
add('66 Cleanup.run использует days_() вместо строкового сравнения дат',()=>
Cleanup.run.toString().indexOf('days_(orphanCut,fileDateStr)<0')>=0);
add('67 Auth.read без преждевременного выхода и с timingSafeEq_',()=>{
const s=Auth.read.toString();
return s.indexOf('timingSafeEq_')>=0&&s.indexOf('matchedRow')>=0&&s.indexOf('scoped_(role)&&!scope')>=0});
add('68 Защита от формульных инъекций в idSync_ / Drive / #REF!',()=>
idSync_.toString().indexOf('guard_')>=0&&Drive.indexPhotos.toString().indexOf('guard_')>=0&&
Drive.indexLinks.toString().indexOf('guard_')>=0&&previewRefErrors.toString().indexOf('guard_')>=0);
add('69 Drive.photoData блокирует SVG и нерастровые MIME-типы',()=>
Drive.photoData.toString().indexOf('^image\\/(jpeg|jpg|png|webp|gif)$')>=0);
add('70 Finance.update/init блокируют scoped-роли и обновляют KPI',()=>
Finance.update.toString().indexOf('scoped_(a.role)')>=0&&Finance.update.toString().indexOf('finKpi_')>=0&&
Finance.init.toString().indexOf('scoped_(a.role)')>=0);
add('71 Purge.photo проверяет формат ID, Purge.logs ограничивает days >= 1',()=>{
let blockedShort=false;
try{Purge.photo(A('DEV_ROOT'),{fileId:'abc'})}catch(e){blockedShort=true}
return blockedShort&&Purge.logs.toString().indexOf('Math.max(1,parseInt(p.olderThanDays')>=0});
add('72 VOR: очистка пробелов в baseFact, округление дельты и валидация Forms.add',()=>
VOR.save.toString().indexOf("Math.round((mine-project)*10000)/10000")>=0&&
VOR.save.toString().indexOf("replace(/\\s/g,'').replace(',','.')")>=0&&
Forms.add.toString().indexOf('^[a-zA-Z0-9_-]{20,}$')>=0);
add('73 Жёсткое разделение прав DIRECTOR / OBSERVER_1 / OBSERVER_2 / CONTRACTOR',()=>{
const pD=safePerms_('{"can_submit_daily":true,"can_submit_weekly":true,"can_admin_users":true}','DIRECTOR');
const pO1=safePerms_('{"can_submit_daily":true,"can_load_vor":true,"can_edit_registry":true}','OBSERVER_1');
const pO2=safePerms_('{"can_submit_daily":true,"can_load_vor":true,"can_edit_finance":true}','OBSERVER_2');
const pC=safePerms_('{"can_view_summary":true,"can_admin_users":true}','CONTRACTOR');
return !pD.can_submit_daily&&!pD.can_submit_weekly&&!pD.can_admin_users&&
!pO1.can_submit_daily&&!pO1.can_load_vor&&!pO1.can_edit_registry&&
!pO2.can_submit_daily&&!pO2.can_load_vor&&!pO2.can_edit_finance&&
!pC.can_view_summary&&!pC.can_admin_users});
add('74 VOR.deviations заблокирован для OBSERVER_1/2 и CONTRACTOR',()=>{
let b1=false,b2=false,b3=false;
try{VOR.deviations(A('OBSERVER_1'))}catch(e){b1=true}
try{VOR.deviations(A('OBSERVER_2'))}catch(e){b2=true}
try{VOR.deviations(A('CONTRACTOR'))}catch(e){b3=true}
return b1&&b2&&b3});
add('75 apiDispatch защищает updateReportRow и saveConclusion',()=>
apiDispatch.toString().indexOf("case 'updateReportRow':if(")>=0&&
apiDispatch.toString().indexOf("case 'saveConclusion':if(")>=0);
add('76 CONTRACT_FRAMEWORK задаёт типовые условия (§9.3, §6.1.18, §3.5, §3.14)',()=>
CONTRACT_FRAMEWORK.PENALTY_RATE_1_10===0.001&&CONTRACT_FRAMEWORK.PENALTY_RATE_11_PLUS===0.005&&
CONTRACT_FRAMEWORK.REPORT_FINE_VOL===30000&&CONTRACT_FRAMEWORK.ID_HOLDBACK_PCT===20&&
CONTRACT_FRAMEWORK.VOL_DEV_THRESHOLD_PCT===10&&CONTRACT_FRAMEWORK.LAG_THRESHOLD_DAYS===3);
add('77 Auth.perms расширяет колонки SC.TOK.MAX и возвращает strippedKeys',()=>{
const s=Auth.perms.toString();
return s.indexOf('DAL.cols(sh,SC.TOK.MAX)')>=0&&s.indexOf('strippedKeys')>=0&&s.indexOf('updatedPermissions')>=0});
add('78 Fraud.check не блокирует отчёт и помечает outOfDs при несовпадении с ВОР',()=>{
const r=Fraud.check(A('CONTRACTOR'),{workDescription:'Устройство бетонного пандуса склада на участке В',
workUnit:'м',workVolume:'10',scheduleMove:'Да',peopleCount:'4',date:td},{ctr:'ООО "Альта"',workType:'АПС',vorNames:['Монтаж датчиков АПС','Прокладка кабеля КПСЭнг']});
return Array.isArray(r.blockers)&&r.blockers.length===0&&r.outOfDs===true&&r.memos.some(m=>m.indexOf('Вне ДС')>=0)});
add('79 VOR.logDev поддерживает тип Вне ДС (out_ds)',()=>
VOR.logDev.toString().indexOf("d.type==='out_ds'?'Вне ДС'")>=0);
add('80 Finance.update допускает прямую правку всех полей «Расчетов» и finParse_ читает L–V + 0,41→41%',()=>{
const parsed=finParse_([['ООО Тест — Объект А','','','','','','','','','','','',''],
['№','Объект','Вид работ','Сумма договора','Выполнение, %','Начало','Окончание','Осталось дн.','Штраф факт','Неустойка расчёт','Стадия','Оплачено КА','Комментарий'],
['1','Объект А','ЭОМ','1000000','0,41','01.01.2026','01.06.2026','10','50000','0','В работе','450000','Аванс'],
['ИТОГО ПО ДОГОВОРУ','','','1000000','41%','','','','50000','0','','','']]);
const it=parsed.blocks[0].items[0];
return it.paidSum===450000&&it.completionPctNum===41&&it.performedSum===410000&&it.debtSum===90000&&
Finance.update.toString().indexOf('ksJson:{col:F.KS_JSON')>=0&&Finance.get.toString().indexOf('debtTotal:debtTotal')>=0});
add('81 Registry.summary рассчитывает paidNum, debtNum и idHoldback (20% ИД)',()=>{
const s=Registry.summary.toString();
return s.indexOf('ID_HOLDBACK_PCT')>=0&&s.indexOf('debtNum')>=0&&s.indexOf('paidTotal')>=0});
add('82 apiDispatch поддерживает checkDailyDraft, getDeviations и adminUpdatePermissions',()=>{
const s=apiDispatch.toString();
return s.indexOf("case 'checkDailyDraft'")>=0&&s.indexOf("case 'getDeviations'")>=0&&s.indexOf("case 'adminUpdatePermissions'")>=0});
add('83 finCalc_ рассчитывает зачёт аванса по КС-2 / КС-3 (10 млн − 30% = 7 млн)',()=>{
const c=finCalc_({contractSumNum:20000000,completionPctNum:50,advanceSum:6000000,
ksClosures:[{num:'КС-2 №1',ks2Sum:10000000,offsetPct:30}]});
return c.ksClosures[0].offsetSum===3000000&&c.ksClosures[0].ks3Pay===7000000&&
c.advanceRemain===3000000&&c.paidSum===13000000&&c.closedSum===10000000&&c.debtSum===3000000});
add('84 finParse_ читает расширенные поля аванса, КС-2/КС-3 JSON, ожидаемой ИД и материалов',()=>{
const ks=JSON.stringify([{num:'Закрытие №1',ks2Sum:59435346.19,ks3Pay:35661207.71}]);
const r=['1','Краснодар','АБЧ-1','132896932.90','53.67%','11.08.2025','31.12.2026','','0','0','Работа остановлена',
'88819980.87','СЗ','53158773.16','35661207.71','0','0','0',ks,'0','5074957.58','0'];
const p=finParse_([['ООО СеверСтрой — Краснодар'],
['№','Объект','Вид работ'],r]);
const it=p.blocks[0].items[0];
return it.advanceSum===53158773.16&&it.closedSum===59435346.19&&it.paidSum===88819980.87&&
it.materialsSum===5074957.58&&Math.abs(it.debtSum-29384634.68)<0.02});
add('85 Теоретическая неустойка (finedCalc) не раздувает реальный долг КА',()=>{
const c=finCalc_({contractSumNum:10000000,completionPctNum:50,advanceSum:5000000,finedFactNum:0,finedCalcNum:9999999});
return c.debtSum===0&&c.toPaySum===0&&c.finedCalcNum===9999999});
add('86 stateOf_ и archived_ архивируют «Работа остановлена», «Объемы перенесены», «Тендер отменен», «Работы завершены»',()=>{
return stateOf_('Работа остановлена')==='stopped'&&archived_('Работа остановлена',53.67,'')&&
stateOf_('Объемы перенесены')==='done'&&archived_('Объемы перенесены',0,'')&&
stateOf_('Тендер отменен')==='done'&&archived_('Тендер отменен',0,'')&&
stateOf_('Работы завершены')==='payment'&&archived_('Работы завершены',100,'')&&
stateOf_('Работа ведется')==='active'&&!archived_('Работа ведется',50,'')});
add('87 finParse_ возвращает closedKs2:null для пустой ячейки (не превращает в 0 ₽)',()=>{
const r=['1','Невинномысск','НВК','1000000','50%','18.11.2026','02.01.2027','','0','0','Работа ведется',
'400000','','400000','0','0','0','','','0','0','0'];
const p=finParse_([['ИП Соловьёва — Невинномысск'],['№','Объект','Вид работ'],r]);
const it=p.blocks[0].items[0];
return it.closedKs2===null&&!it.closedExplicit&&it.closedSum===500000&&it.debtSum===0&&it.toPaySum===100000});
add('89 normRole_ работает по принципу fail-closed (пусто для неизвестной роли)',()=>normRole_('UNKNOWN_ROLE')===''&&Object.keys(defaultPerms_('UNKNOWN_ROLE')).every(k=>!defaultPerms_('UNKNOWN_ROLE')[k]));
add('90 SHA-256 хэширование токенов и проверка isHashedToken_',()=>{const t=newToken_('ctr_'),h=hashToken_(t);return isHashedToken_(h)&&h!==t&&h.length===71&&timingSafeEq_(hashToken_(t),h)});
add('88 finCalc_ учитывает флаг paid:false на строках КС-3 и не дублирует оплаты 1–3',()=>{
const c=finCalc_({contractSumNum:20000000,completionPctNum:50,advanceSum:3000000,pay1:7000000,
ksClosures:[{num:'КС-2 №1',ks2Sum:10000000,offsetPct:30,paid:false}]});
const c2=finCalc_({contractSumNum:20000000,completionPctNum:50,advanceSum:3000000,pay1:1000000,includeDirectPay:true,
ksClosures:[{num:'КС-2 №1',ks2Sum:10000000,offsetPct:30,paid:true}]});
return c.paidSum===3000000&&c.ks3PendingSum===7000000&&c.closedSum===10000000&&c.toPaySum===7000000&&c2.paidSum===11000000});
add('91 Notifications.parseEmails_ и maskEmails_ валидируют и маскируют адреса',()=>{
const pe=Notifications.parseEmails_('User1@Example.COM; bad-email, user1@example.com, team@test.ru');
const mk=Notifications.maskEmails_('ivanov@example.com');
return pe.list.length===2&&pe.invalid.length===1&&pe.list[0]==='user1@example.com'&&mk==='iv***@example.com'});
add('92 Notifications.saveContractorEmail блокирует чужих подрядчиков и неавторизованные роли',()=>{
let d1=false,d2=false;
try{Notifications.saveContractorEmail({valid:true,role:'DIRECTOR',label:'Руководитель'},{contractor:'А',emails:'a@b.ru'})}catch(e){d1=/только/i.test(e.message)}
try{Notifications.saveContractorEmail({valid:true,role:'CONTRACTOR',contractorScope:'Подрядчик А',label:'А'},{contractor:'Подрядчик Б',emails:'a@b.ru'})}catch(e){d2=/другого/i.test(e.message)}
return d1&&d2});
add('93 Notifications учитывает московское расписание (20:00 и Пн 10:30)',()=>{
const m=Notifications.mskParts_(new Date('2026-12-28T07:20:00Z')); // Пн 10:20 МСК
const mon=Notifications.lastMonday_(m.dateStr);
return m.hhmm==='10:20'&&m.isoDow===1&&mon==='28.12.2026'});
add('94 Notifications: глобальное отключение и экранирование шаблонов',()=>{
const props=PropertiesService.getScriptProperties(),prev=props.getProperty(NOTIF_SETTINGS_PROP_);
try{
  const rendered=Notifications.renderTemplate_('Привет, {contractor}! Отчёт {date}',{contractor:'<script>x</script>'},true);
  if(rendered.indexOf('<script>')>=0||rendered.indexOf('&lt;script&gt;')<0)return false;
  props.setProperty(NOTIF_SETTINGS_PROP_,JSON.stringify({dailyEnabled:false,weeklyEnabled:false}));
  const rd=Notifications.runDailyDeadline(true,'TEST');
  const rw=Notifications.runWeeklyDeadline(true,'TEST');
  return rd.disabledByDev===true&&rw.disabledByDev===true;
}finally{
  if(prev===null)props.deleteProperty(NOTIF_SETTINGS_PROP_);else props.setProperty(NOTIF_SETTINGS_PROP_,prev);
}});
add('95 saveUi_ поддерживает длинные заголовки (до 1200 симв.) и отклоняет пустой ключ',()=>{
let emptyErr=false;
try{saveUi_(A('DEV_ROOT'),{from:'',to:'Тест'})}catch(e){emptyErr=true}
return emptyErr&&saveUi_.toString().indexOf('1200')>=0&&saveNote_.toString().indexOf('600')>=0});
add('96 Auth.need пропускает DEV_ROOT и Report.conclusion/updateWeekly сбрасывают кэш',()=>{
let ok=true;
try{Auth.need({valid:true,role:'DEV_ROOT',permissions:{}},'can_edit_finance')}catch(e){ok=false}
return ok&&Report.conclusion.toString().indexOf('bumpData_()')>=0&&Report.updateWeekly.toString().indexOf('bumpData_()')>=0});
add('97 Полный контроль DEV_ROOT: дайджест, триггеры МСК, очистка и защита ролей',()=>{
const props=PropertiesService.getScriptProperties(),prevSet=props.getProperty(NOTIF_SETTINGS_PROP_),prevDigEn=props.getProperty('DIGEST_ENABLED'),prevDigEm=props.getProperty('DIGEST_EMAILS');
try{
  let badEmailErr=false,nonDevW=false,nonDevL=false,nonDevT=false;
  try{Notifications.saveSettings(A('DEV_ROOT'),{digestEmails:'not-an-email'})}catch(e){badEmailErr=true}
  const saved=Notifications.saveSettings(A('DEV_ROOT'),{digestEnabled:true,digestEmails:'lead@example.com, chief@example.com'});
  const digOk=saved.settings.digestEnabled===true&&saved.settings.digestEmails==='lead@example.com, chief@example.com';
  const tr=installManagedTriggersQuiet_();
  try{Purge.weeklyRow(A('CONTRACTOR'),{rowNumber:2})}catch(e){nonDevW=true}
  try{Notifications.purgeLogs(A('DIRECTOR'),{mode:'all'})}catch(e){nonDevL=true}
  const resTok=apiDispatch({action:'adminInstallTriggers',token:'non_dev_tok'});
  const nonDevApi=!!resTok&&resTok.success===false;
  nonDevT=nonDevApi&&apiDispatch.toString().indexOf("case 'adminInstallTriggers':devOnly_(a)")>=0&&apiDispatch.toString().indexOf("case 'adminFlushCache':devOnly_(a)")>=0;
  return badEmailErr&&digOk&&tr&&tr.ok===true&&tr.installed===7&&nonDevW&&nonDevL&&nonDevT;
}finally{
  if(prevSet===null)props.deleteProperty(NOTIF_SETTINGS_PROP_);else props.setProperty(NOTIF_SETTINGS_PROP_,prevSet);
  if(prevDigEn===null)props.deleteProperty('DIGEST_ENABLED');else props.setProperty('DIGEST_ENABLED',prevDigEn);
  if(prevDigEm===null)props.deleteProperty('DIGEST_EMAILS');else props.setProperty('DIGEST_EMAILS',prevDigEm);
}});
add('98 Мониторинг adminSystemStatus (7/7 триггеров), защита дайджеста и безопасная очистка карт',()=>{
let nonDevSys=false;
try{systemStatus_(A('CONTRACTOR'))}catch(e){nonDevSys=true}
const st=systemStatus_(A('DEV_ROOT'));
const th=st&&st.triggers&&st.triggers.handlers||{};
const all7=['dailyMorningRoutine','rebuildVorTotalsNow','eveningDigestTrigger','dailyDeadlineTrigger','weeklyDeadlineTrigger','onEditTrigger','onChangeTrigger'].every(h=>typeof th[h]==='boolean');
const hasSheets=!!(st&&st.sheets&&typeof st.sheets.report==='number'&&typeof st.sheets.notifLog==='number');
const props=PropertiesService.getScriptProperties(),prevDigEn=props.getProperty('DIGEST_ENABLED');
let digDisOk=false;
try{
  props.setProperty('DIGEST_ENABLED','false');
  const rd=Notifications.runManual(A('DEV_ROOT'),{mode:'digest_evening'});
  digDisOk=!!(rd&&rd.result&&rd.result.disabledByDev===true);
}finally{
  if(prevDigEn===null)props.deleteProperty('DIGEST_ENABLED');else props.setProperty('DIGEST_ENABLED',prevDigEn);
}
const purgeSafe=Notifications.purgeLogs.toString().indexOf('days_(d, cut) > 0')>=0&&Purge.logs.toString().indexOf('days_(dd,cut)>0')>=0;
return nonDevSys&&!!st&&st.appVersion===APP_VERSION&&all7&&hasSheets&&digDisOk&&purgeSafe});
add('99 systemStatus_ формирует корректное mskFull без undefined и поле quotaError',()=>{
const st=systemStatus_(A('DEV_ROOT')),eco=Notifications.ecosystem(A('DEV_ROOT'));
return /^\d{2}\.\d{2}\.\d{4}\s\d{2}:\d{2}(:\d{2})?$/.test(String(st.mskFull||''))&&String(st.mskFull).indexOf('undefined')<0&&typeof st.quotaError==='string'&&typeof eco.quotaError==='string'});
add('100 doGet прокидывает валидированные wrapHost/wrapCh/wrapSafe, adminInstallTriggers возвращает статус и errors',()=>{
const dg=doGet.toString(),ad=apiDispatch.toString();
return dg.indexOf('initial.wrapHost=wrapHost')>=0&&dg.indexOf('initial.wrapCh=wrapCh')>=0&&dg.indexOf('initial.wrapSafe=wrapSafe')>=0&&ad.indexOf("case 'adminInstallTriggers'")>=0&&ad.indexOf('errors:tr.errors')>=0});
const passed=cases.filter(c=>c.ok).length,
report={time:now_(),total:cases.length,passed:passed,failed:cases.length-passed,cases:cases};
try{const sh=DAL.sheet(CONFIG.SHEETS.TEST,['Проверка','Результат','Детали','Время']);sh.clear();
sh.getRange(1,1,1,4).setValues([['Проверка','Результат','Детали','Время']])
.setFontWeight('bold').setBackground('#0f172a').setFontColor('#fff');
sh.getRange(2,1,cases.length,4).setValues(cases.map(c=>[c.name,c.ok?'ПРОЙДЕНО':'ПРОВАЛ',c.info,report.time]));
cases.forEach((c,i)=>sh.getRange(i+2,2).setBackground(c.ok?'#D9EAD3':'#F4CCCC'));
sh.setFrozenRows(1);sh.autoResizeColumns(1,4)}catch(e){}
Log.act(a,'SELFTEST',passed+'/'+cases.length);Logger.log(JSON.stringify(report,null,2));
return report}
function runSelfTestFromMenu(){const r=selfTest_(sysAuth_()),
bad=r.cases.filter(c=>!c.ok).map(c=>'• '+c.name+': '+c.info).join(NL_);
SpreadsheetApp.getUi().alert('Самотест: '+r.passed+' из '+r.total+' пройдено.'+
(bad?NL_+NL_+'Провалы:'+NL_+bad:NL_+NL_+'Все проверки зелёные. Протокол на листе «Самотест».'))}