/* ══════════ 02_AuthAndSecurity · базовые утилиты ══════════ */
function ok_(d){return{success:true,data:d===undefined?null:d}}
function fail_(m){return{success:false,error:String(m||'Неизвестная ошибка')}}
function lock_(fn){const l=LockService.getScriptLock();try{l.waitLock(CONFIG.LOCK_MS)}catch(e){throw new Error('Таблица сейчас занята другой операцией. Повторите через несколько секунд.')}try{return fn()}finally{try{l.releaseLock()}catch(e){}}}
function normRole_(r){const x=String(r||'').trim().toUpperCase();if(x==='BOSS_VIEW')return 'DIRECTOR';
if(x==='GUEST_SCOPE'||x==='OBSERVER')return 'OBSERVER_1';return CONFIG.ROLES[x]||''}
function norm_(s){return s?String(s).toLowerCase().replace(/ё/g,'е').replace(/[«»"'()]/g,' ')
.replace(/(^|\s)(ооо|ип|ао|зао|пао|оао|ск|пк|тд|фк)(?=\s|$)/g,' ').replace(/\s+/g,' ').trim():''}
function hits_(a,b){const x=norm_(a),y=norm_(b);return !!x&&!!y&&(x===y||x.indexOf(y)===0||y.indexOf(x)===0)}
function clean_(s,max){if(s==null)return '';const t=String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,'').trim(),
L=max||CONFIG.MAX_STR;return t.length>L?t.slice(0,L):t}
function guard_(v){return typeof v==='string'&&/^\s*[=+\-@]/.test(v)?"'"+v:v}
function sheetText_(v,m){return guard_(clean_(v,m))}
function rowOk_(r,sh){const n=parseInt(r,10);if(!n||n<2)throw new Error('Некорректная строка.');
if(sh&&n>sh.getLastRow())throw new Error('Строка вне диапазона.');return n}
function num_(s){if(s==null)return 0;let t=String(s).replace(/\s/g,'').replace(/[^\d,.\-]/g,'');
if(/\.\d{3},/.test(t))t=t.replace(/\./g,'');
const v=parseFloat(t.replace(',','.'));return isNaN(v)?0:v}
function dateStr_(v){return v?(Object.prototype.toString.call(v)==='[object Date]'?Utilities.formatDate(v,CONFIG.TZ,CONFIG.DF):String(v).trim()):''}
function now_(){return Utilities.formatDate(new Date(),CONFIG.TZ,CONFIG.DF+' '+CONFIG.TF)}
function today_(){return Utilities.formatDate(new Date(),CONFIG.TZ,CONFIG.DF)}
function time_(){return Utilities.formatDate(new Date(),CONFIG.TZ,CONFIG.TF)}
function md5_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,s,Utilities.Charset.UTF_8).map(b=>((b<0?b+256:b).toString(16)).padStart(2,'0')).join('')}
function sha_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(b=>((b<0?b+256:b).toString(16)).padStart(2,'0')).join('')}
function tokenSalt_(){const p=PropertiesService.getScriptProperties(),k=CONFIG.TOKEN_SALT_KEY||'RWB_TOKEN_SALT';
let s=String(p.getProperty(k)||'').trim();
if(s.length<32){s=sha_(Utilities.getUuid()+':'+Utilities.getUuid()+':'+Date.now()+':'+Math.random().toString(36).slice(2));try{p.setProperty(k,s)}catch(e){}}
return s}
function base64UrlNoPad_(bytes){
let b64='';
if(typeof Utilities.base64EncodeWebSafe==='function')b64=Utilities.base64EncodeWebSafe(bytes);
else b64=Utilities.base64Encode(bytes).replace(/\+/g,'-').replace(/\//g,'_');
return String(b64||'').replace(/=+$/,'')}
function newToken_(p){
const entropy=[tokenSalt_(),Utilities.getUuid(),Utilities.getUuid(),String(Date.now()),Math.random().toString(36).slice(2),Math.random().toString(36).slice(2)].join(':');
const digest=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,entropy,Utilities.Charset.UTF_8);
return String(CONFIG.TOKEN_PREFIX||'rwb_')+base64UrlNoPad_(digest)}
function timingSafeEq_(a,b){
const sa=String(a==null?'':a),sb=String(b==null?'':b);
const maxLen=Math.max(sa.length,sb.length);
let diff=sa.length^sb.length;
for(let i=0;i<maxLen;i++){
const ca=i<sa.length?sa.charCodeAt(i):0;
const cb=i<sb.length?sb.charCodeAt(i):0;
diff|=(ca^cb)}
return sa.length>0&&diff===0}
function hashToken_(t){return String(CONFIG.TOKEN_HASH_PREFIX||"sha256:")+sha_(String(t||"").trim())}
function isHashedToken_(v){return String(v||"").indexOf(String(CONFIG.TOKEN_HASH_PREFIX||"sha256:"))===0}
function maskHash_(h){const s=String(h||"").replace(/^sha256:/,"");return s.length>=12?"#"+s.slice(0,6)+"…"+s.slice(-4):"***"}
function contractId_(ctr,obj,work){return "cid_"+sha_([norm_(ctr),norm_(obj),norm_(work)].join("|")).slice(0,12)}
function contractIdLookup_(ctr,obj,work){try{const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.SUMMARY);if(!sh||sh.getLastRow()<2)return contractId_(ctr,obj,work);const S=SC.SUM,cols=Math.max(sh.getLastColumn(),S.CID);const d=sh.getRange(2,1,sh.getLastRow()-1,cols).getDisplayValues();for(let i=0;i<d.length;i++){if(norm_(d[i][S.CTR-1])===norm_(ctr)&&norm_(d[i][S.OBJ-1])===norm_(obj)&&norm_(d[i][S.WORK-1])===norm_(work)){const existing=String(d[i][S.CID-1]||"").trim();if(existing)return existing}}}catch(e){}return contractId_(ctr,obj,work)}
function ensureContractIds_(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.SUMMARY);if(!sh||sh.getLastRow()<2)return{assigned:0};const S=SC.SUM;DAL.cols(sh,S.CID);if(!String(sh.getRange(1,S.CID).getDisplayValue()||"").trim())sh.getRange(1,S.CID).setValue("contractId").setFontWeight("bold");const n=sh.getLastRow()-1,vals=sh.getRange(2,1,n,S.CID).getDisplayValues(),out=[];let assigned=0;for(let i=0;i<n;i++){const ctr=String(vals[i][S.CTR-1]||"").trim();const cur=String(vals[i][S.CID-1]||"").trim();if(!ctr||/^(итого|работы завершены)/i.test(ctr)||cur){out.push([cur]);continue}out.push([contractId_(ctr,vals[i][S.OBJ-1],vals[i][S.WORK-1])]);assigned++}if(assigned>0){sh.getRange(2,S.CID,n,1).setNumberFormat("@").setValues(out);SpreadsheetApp.flush();bumpData_()}return{assigned:assigned}}
function maskToken_(t){
const s=String(t||'').trim();if(!s)return '';
const pfx=String(CONFIG.TOKEN_PREFIX||'rwb_');
if(s.indexOf(pfx)===0&&s.length>=12)return s.slice(0,pfx.length+4)+'…'+s.slice(-4);
if(s.length>=12)return s.slice(0,6)+'…'+s.slice(-4);
return '***'}
function fp_(t){return md5_(String(t||'')).slice(0,10)}
function ck_(t){return md5_(String(t||'')).slice(0,24)}
function scoped_(r){const x=normRole_(r);return x==='CONTRACTOR'||x==='OBSERVER_2'}
function scopeName_(a){return a&&a.contractorScope?String(a.contractorScope).trim():''}
function inScope_(c,a){if(!a||!a.role)return false;if(!scoped_(a.role))return true;const s=norm_(a.contractorScope||''),x=norm_(c||'');return !!s&&!!x&&x===s}
function anytime_(a){return !!(a&&a.permissions&&a.permissions.can_edit_daily_anytime)}
function privileged_(a){return !!a&&(normRole_(a.role)==='DEV_ROOT'||!!(a.permissions&&a.permissions.can_edit_registry))}
function ruOk_(v){const m=String(v||'').trim().match(/^(\d{2})\.(\d{2})\.(\d{4})$/);if(!m)return false;
const d=new Date(+m[3],+m[2]-1,+m[1]);return d.getFullYear()===+m[3]&&d.getMonth()===+m[2]-1&&d.getDate()===+m[1]}
function ruDate_(v){if(Object.prototype.toString.call(v)==='[object Date]')return new Date(v.getFullYear(),v.getMonth(),v.getDate());
const m=String(v||'').trim().match(/^(\d{2})\.(\d{2})\.(\d{4})$/);if(!m)return null;
const d=new Date(+m[3],+m[2]-1,+m[1]);return d.getFullYear()===+m[3]&&d.getMonth()===+m[2]-1&&d.getDate()===+m[1]?d:null}
function days_(a,b){const x=ruDate_(a),y=ruDate_(b);return x&&y?Math.round((y-x)/864e5):0}
function shift_(s,n){const d=ruDate_(s);if(!d)return '';d.setDate(d.getDate()+n);return Utilities.formatDate(d,CONFIG.TZ,CONFIG.DF)}
function assertDate_(s){if(!ruOk_(s))throw new Error('Дата должна быть корректной, формат ДД.ММ.ГГГГ.');
const d=days_(s,today_());if(d<-1||d>30)throw new Error('Отчёт принимается за последние 30 дней и не более чем на 1 день вперёд.')}
function windowOpen_(a,d){if(!scoped_(a.role)||anytime_(a))return true;const n=days_(d,today_());return n>=0&&n<=CONFIG.EDIT_DAYS}
function assertWindow_(a,d){if(!scoped_(a.role)||anytime_(a))return;const n=days_(d,today_());
if(n<0)throw new Error('Нельзя редактировать отчёт за будущую дату.');
if(n>CONFIG.EDIT_DAYS)throw new Error('Окно правки закрыто: отчёт за '+d+' правится в день сдачи и на следующий день. Попросите разработчика выдать право свободной правки.')}
function canEditReport_(a,ctr,dateStr){
if(!a||!a.valid)return false;
if(normRole_(a.role)==='DEV_ROOT')return true;
if(!inScope_(ctr,a))return false;
if(a.permissions.can_edit_registry)return true;
if(!a.permissions.can_submit_daily)return false;
return anytime_(a)||windowOpen_(a,dateStr)}
/* КАНОНИЗАЦИЯ: тип Date распознаётся ДО приведения к строке — первопричина №1 */
function canonNum_(v){
if(typeof v==='number')return isFinite(v)?v:null;
if(Object.prototype.toString.call(v)==='[object Date]')return null;
const t=String(v==null?'':v).replace(/[\s\u00A0₽%]/g,'').replace(',','.');
if(!t||!/^-?\d+(\.\d+)?$/.test(t))return null;
const n=Number(t);return isFinite(n)?n:null}
function canonDate_(v){
if(Object.prototype.toString.call(v)==='[object Date]')return isNaN(v.getTime())?null:Utilities.formatDate(v,CONFIG.TZ,CONFIG.DF);
const d=ruDate_(String(v==null?'':v).trim());return d?Utilities.formatDate(d,CONFIG.TZ,CONFIG.DF):null}
function sameVal_(a,b){
if(a==null&&b==null)return true;
const da=canonDate_(a),db=canonDate_(b);
if(da&&db)return da===db;
if(da&&!db)return false;
if(db&&!da)return false;
const x=String(a==null?'':a).trim(),y=String(b==null?'':b).trim();
if(x===y)return true;
if(!x||!y)return false;
const nx=canonNum_(x),ny=canonNum_(y);
if(nx!==null&&ny!==null)return Math.abs(nx-ny)<1e-6;
if(nx!==null||ny!==null)return false;
return norm_(x)===norm_(y)}
function sanitizePermsForRole_(permsObj,role){
const r=normRole_(role),res=defaultPerms_(r);
if(r==='DEV_ROOT'){PERM_KEYS.forEach(k=>res[k]=true);return res}
if(permsObj&&typeof permsObj==='object'&&!Array.isArray(permsObj)){
PERM_KEYS.forEach(k=>{if(typeof permsObj[k]==='boolean')res[k]=permsObj[k]})}
res.can_admin_users=false;
const deny=(typeof ROLE_FORBIDDEN_PERMS==='object'&&ROLE_FORBIDDEN_PERMS[r])||[];
deny.forEach(k=>{res[k]=false});
return res}
function safePerms_(json,role){const r=normRole_(role),res=defaultPerms_(r);
if(r==='DEV_ROOT'){PERM_KEYS.forEach(k=>res[k]=true);return res}
if(json){let i;try{i=JSON.parse(String(json))}catch(e){throw new Error('Некорректный JSON прав.')}
if(!i||typeof i!=='object'||Array.isArray(i))throw new Error('Права должны быть объектом.');
Object.keys(i).forEach(k=>{if(PERM_KEYS.indexOf(k)<0)return;
if(typeof i[k]!=='boolean')throw new Error('Право «'+k+'» должно быть true/false.');res[k]=i[k]})}
return sanitizePermsForRole_(res,r)}
function perms_(j,r){try{return safePerms_(j,r)}catch(e){return sanitizePermsForRole_(defaultPerms_(r),r)}}
function permSig_(p){return PERM_KEYS.map(k=>p&&p[k]?'1':'0').join('')}
function devOnly_(a){if(!a||!a.valid||normRole_(a.role)!=='DEV_ROOT')throw new Error('Операция доступна только DEV_ROOT.')}
function sysAuth_(){return{valid:true,role:'DEV_ROOT',label:'Система',token:'',permissions:defaultPerms_('DEV_ROOT')}}
function findRow_(vals,start,name,city,work){
const nc=norm_(name),ncity=norm_(city),nw=norm_(work),hit=(a,b)=>a.indexOf(b)>=0||b.indexOf(a)>=0;
let best=-1,rows=[];
vals.forEach((r,i)=>{const rc=norm_(r[SC.REPORT.CTR-1]);if(!rc||!hit(rc,nc))return;
const ro=norm_(r[SC.REPORT.CITY-1]),rw=norm_(r[SC.REPORT.WORK-1]);let s=1;
if(ncity&&ro){if(!hit(ro,ncity))return;s+=2}
if(nw&&rw){if(!hit(rw,nw))return;s+=2}
if(s>best){best=s;rows=[start+i]}else if(s===best)rows.push(start+i)});
return !rows.length?-1:rows.length>1?-2:rows[0]}
function photosIn_(t){if(!t)return [];
const re=/https?:\/\/drive\.google\.com\/(?:uc\?export=view&id=|file\/d\/|open\?id=|thumbnail\?id=)([a-zA-Z0-9_-]{25,})/g,ids={};let m;
while((m=re.exec(String(t)))!==null)ids[m[1]]=1;
return Object.keys(ids).map(id=>({id:id,thumbUrl:'https://drive.google.com/thumbnail?id='+id+'&sz=w800',
fullUrl:'https://drive.google.com/uc?export=view&id='+id,driveUrl:'https://drive.google.com/file/d/'+id+'/view'}))}
function captionsIn_(t){const map={},re=/Фото\s*\d+\s*:\s*(https?:\/\/[^\s|]+)(?:\s*[—-]\s*([^\r\n]+))?/gi;let m;
while((m=re.exec(String(t||'')))!==null){const id=m[1].match(/[?&]id=([a-zA-Z0-9_-]{20,})/)||m[1].match(/\/d\/([a-zA-Z0-9_-]{20,})/);
if(id)map[id[1]]=String(m[2]||'').trim()}
return map}
function linksIn_(t){if(!t)return [];const out=[],seen={};
String(t).split(/\r?\n/).forEach(line=>{const m=line.match(/(https?:\/\/[^\s"'<>]+)/);if(!m)return;
const url=m[1].replace(/[),.;]+$/,'');if(seen[url])return;seen[url]=1;
let label=line.replace(url,'').replace(/^[\d.\-\s:]+/,'').replace(/[:\-\s]+$/,'').trim();
if(!label)label=url.indexOf('drive.google')>=0?'Google Диск':(url.indexOf('disk.yandex')>=0||url.indexOf('yadi.sk')>=0)?'Яндекс Диск':'Открыть ссылку';
out.push({label:label,url:url})});return out}
function stripPhotoLines_(t){return String(t||'').split(/\r?\n/).filter(l=>!/^\s*Фото\s*\d+\s*:/.test(l)).join(NL_).trim()}
function richLinks_(rt){const out=[];if(!rt)return out;
const add=(t,u)=>{if(u&&!out.some(o=>o.url===u))out.push({label:String(t||'').trim()||'Открыть',url:u})};
rt.getRuns().forEach(r=>add(r.getText(),r.getLinkUrl()));if(!out.length)add(rt.getText(),rt.getLinkUrl());return out}
function mergeLinks_(a,b){const out=(a||[]).slice();(b||[]).forEach(x=>{if(!out.some(o=>o.url===x.url))out.push(x)});return out}
function stateOf_(s){const x=String(s||'').toLowerCase().replace(/ё/g,'е');
if(/остановлен|расторж|приостанов/.test(x))return 'stopped';
if(/завершены\s+и\s+оплачены|договор\s+закрыт|тендер\s+отмен|не\s+проведен|объемы?\s+перенесен|перенесены\s+на/.test(x))return 'done';
if(/физика\s+завершена|отдел\s+оплат|работы\s+завершены/.test(x))return 'payment';return 'active'}
function archived_(stage,pct,note){const s=(String(stage||'')+' '+String(note||'')).toLowerCase().replace(/ё/g,'е');
if(/работ[аы]?\s+остановлен|расторжени|расторгнут|приостанов|договор\s+закрыт|завершены\s+и\s+оплачены|физика\s+завершена|документы\s+направлены\s+в\s+отдел\s+оплат|работы\s+завершены|объемы?\s+перенесен|тендер\s+отмен|не\s+проведен/i.test(s))return true;
return Number(pct)>=100}
function fcDays_(v){const s=String(v==null?'':v).trim().replace(/\s/g,'').replace(',','.');
if(!s||!/^-?\d+(?:\.\d+)?$/.test(s))return null;const n=Number(s);return isFinite(n)&&n>=0&&n<=3650?n:null}
function forecast_(cur,delta,fw,fl,end){
const none={status:'Недостаточно данных',days:null,completionDate:'',varianceDays:null,method:''},c=Number(cur);
if(!isFinite(c))return none;
if(c>=100)return{status:'Завершено',days:0,completionDate:today_(),varianceDays:null,method:'Факт выполнения'};
let d=fcDays_(fw),method=d!==null?'По недельному приросту из реестра':'';
if(d===null){const l=fcDays_(fl);if(l!==null&&l>0){d=l;method='По линейной регрессии из реестра'}}
const dl=Number(delta);
if(d===null&&isFinite(dl)&&dl>0.05&&c>0){d=(100-c)/dl*7;method='По приросту за неделю'}
if(d===null||!isFinite(d)||d<0||d>3650)return none;
const f=ruDate_(today_());f.setDate(f.getDate()+Math.ceil(d));
const p=ruDate_(end);let v=null;
if(p)v=Math.round((new Date(f.getFullYear(),f.getMonth(),f.getDate())-new Date(p.getFullYear(),p.getMonth(),p.getDate()))/864e5);
return{status:!p?'Без срока для сравнения':v>0?'Риск отставания':'В графике',days:Math.ceil(d),
completionDate:Utilities.formatDate(f,CONFIG.TZ,CONFIG.DF),varianceDays:v,method:method}}
const GN={NO:/^(да|yes|нет|н|no|в\s*графике|по\s*графику|идем\s*по\s*графику|в\s*плане|по\s*плану|сдвига\s*нет|нет\s*сдвига|отклонений\s*нет|нет\s*отклонений|отставания\s*нет|нет\s*отставания|без\s*(сдвига|отставания|отклонений)?|отсутствует|не\s*имеется|не\s*наблюдается|нету|не\s*т|0|[-–—.]*|ok|ок|норма|штатно)$/i,
parse:function(raw){let s=String(raw==null?'':raw).trim().replace(/\s+/g,' ').replace(/[.!;:,]+$/,'').trim();
if(!s)return{shift:false,canonical:'Да',label:'В графике'};
if(/^Нет$/.test(s))return{shift:true,canonical:'Нет',label:'Отставание'};
const low=s.toLowerCase().replace(/ё/g,'е');
if(this.NO.test(low))return{shift:false,canonical:'Да',label:'В графике'};
if(/(отстав|сдвиг|задерж|срыв|опозд|просроч|превыш)/i.test(low))return{shift:true,canonical:'Нет',label:s};
if(/^[+\-−]?\s*\d/.test(s)){const n=num_(s);return !isFinite(n)||n===0?{shift:false,canonical:'Да',label:'В графике'}:{shift:true,canonical:'Нет',label:s}}
return{shift:true,canonical:'Нет',label:s}},
stop:function(t){return /(просто[йи]|остановлен|остановк|не\s+работа|срыв|сорван|не\s+допущен|не\s+выполн|заблокирован|нет\s+доступа|ожидани[ея]\s+(материал|решени|поставк))/i.test(String(t||'').replace(/ё/g,'е'))}};

/* ══════════ 02_AuthAndSecurity · DAL, слияние, идемпотентность, аудит ══════════ */
const DAL={
ss:function(){return SpreadsheetApp.getActiveSpreadsheet()},
sheet:function(name,headers,color){const ss=this.ss();let sh=ss.getSheetByName(name);
if(!sh){sh=ss.insertSheet(name);if(headers){sh.getRange(1,1,1,headers.length).setValues([headers])
.setFontWeight('bold').setBackground(color||'#0f172a').setFontColor('#fff').setWrap(true);sh.setFrozenRows(1)}}return sh},
rows:function(sh,need){const m=sh.getMaxRows();if(need>m)sh.insertRowsAfter(m,need-m)},
cols:function(sh,need){const m=sh.getMaxColumns();if(need>m)sh.insertColumnsAfter(m,need-m)},
write:function(sh,row,upd){if(!sh||!row)throw new Error('Некорректная строка для записи.');
const cs=Object.keys(upd||{}).map(Number).filter(c=>c>=1);if(!cs.length)return{written:0,skipped:0};
const mn=Math.min.apply(null,cs),mx=Math.max.apply(null,cs),width=mx-mn+1;this.rows(sh,row);this.cols(sh,mx);
const rng=sh.getRange(row,mn,1,width),f=rng.getFormulas()[0],vals=rng.getValues()[0];let w=0,s=0;
const fmtsDate=[],fmtsText=[];
for(let j=0;j<width;j++){if(f[j])vals[j]=f[j]}
cs.forEach(c=>{const i=c-mn;if(f[i]){vals[i]=f[i];s++;return}const v=upd[c];
if(v instanceof Date)fmtsDate.push(c);else if(typeof v==='string'&&v!=='')fmtsText.push(c);
vals[i]=guard_(v);w++});
if(w>0){if(fmtsDate.length)fmtsDate.forEach(c=>sh.getRange(row,c).setNumberFormat(CONFIG.DF));
if(fmtsText.length)fmtsText.forEach(c=>sh.getRange(row,c).setNumberFormat('@'));
rng.setValues([vals]);bumpData_()}
return{written:w,skipped:s}},
append:function(sh,row,col,text,max){const cell=sh.getRange(row,col);if(cell.getFormula())return false;
const prev=cell.getDisplayValue().trim();
cell.setNumberFormat('@').setValue(guard_(clean_(prev?prev+NL_+text:text,max))).setWrap(true);bumpData_();return true},
template:function(sh,after,tpl,maxC){sh.insertRowsAfter(after,1);const r=after+1;this.cols(sh,maxC);
const s=sh.getRange(tpl,1,1,maxC),d=sh.getRange(r,1,1,maxC);
s.copyTo(d,SpreadsheetApp.CopyPasteType.PASTE_FORMAT,false);s.copyTo(d,SpreadsheetApp.CopyPasteType.PASTE_FORMULA,false);
const f=d.getFormulas()[0];let c=1;
while(c<=maxC){if(f[c-1]){c++;continue}const st=c;while(c<=maxC&&!f[c-1])c++;sh.getRange(r,st,1,c-st).clearContent()}
return r}};
function coerce_(kind,raw,sh,row,col){const s=String(raw==null?'':raw).trim();
if(kind==='money')return s===''?'':num_(s);
if(kind==='pct'){if(s==='')return '';const n=num_(s);
return String(sh.getRange(row,col).getNumberFormat()||'').indexOf('%')>=0?n/100:n}
if(kind==='date'){if(s==='')return '';const d=ruDate_(s);if(!d)throw new Error('Дата в формате ДД.ММ.ГГГГ: «'+s+'».');return d}
return guard_(clean_(s,3000))}
function merge_(sh,row,spec,p,allowOverwrite){
const mx=Math.max.apply(null,Object.keys(spec).map(k=>spec[k].col));
const disp=sh.getRange(row,1,1,mx).getDisplayValues()[0],raw=sh.getRange(row,1,1,mx).getValues()[0];
const base=p.base&&typeof p.base==='object'?p.base:null,upd={},cf=[],ow=[];
Object.keys(spec).forEach(k=>{if(p[k]===undefined)return;
const col=spec[k].col,mine=String(p[k]==null?'':p[k]).trim(),
nowD=String(disp[col-1]==null?'':disp[col-1]).trim(),nowR=raw[col-1];
if(sameVal_(mine,nowD)||sameVal_(mine,nowR))return;
if(base&&Object.prototype.hasOwnProperty.call(base,k)){
const b=String(base[k]==null?'':base[k]).trim();
if(sameVal_(mine,b))return;
if(!sameVal_(nowD,b)&&!sameVal_(nowR,b)){
if(!allowOverwrite){cf.push({field:k,base:b,now:nowD,mine:mine});return}
ow.push({field:k,base:b,now:nowD,mine:mine})}}
upd[col]=coerce_(spec[k].kind,mine,sh,row,col)});
return{updates:upd,conflicts:cf,overwritten:ow}}
function healRow_(sh,row,spec,p,rowFilter){
const base=p.base&&typeof p.base==='object'?p.base:null;if(!base)return row;
const keys=Object.keys(spec).filter(k=>base[k]!==undefined&&String(base[k]||'').trim()!=='');
if(keys.length<2)return row;
const mx=Math.max.apply(null,Object.keys(spec).map(k=>spec[k].col));
const rowData=sh.getRange(row,1,1,mx).getDisplayValues()[0];
const scoreArr=d=>{let n=0;keys.forEach(k=>{if(sameVal_(d[spec[k].col-1],base[k]))n++});return n};
if((!rowFilter||rowFilter(row,rowData))&&scoreArr(rowData)>0)return row;
const b=blocks_(sh).filter(x=>row>=x.startRow&&row<=x.endRow)[0];if(!b)return row;
const grid=sh.getRange(b.startRow,1,b.endRow-b.startRow+1,mx).getDisplayValues();
let best=row,bs=0;
for(let i=0;i<grid.length;i++){const r=b.startRow+i;if(rowFilter&&!rowFilter(r,grid[i]))continue;const s=scoreArr(grid[i]);if(s>bs){bs=s;best=r}}
return bs>=2?best:row}
function rowByRid_(sh,rid){const R=SC.REPORT,bs=blocks_(sh);if(!bs.length||!rid)return 0;
const start=bs[0].startRow,n=sh.getLastRow()-start+1;if(n<1)return 0;
const v=sh.getRange(start,R.RID,n,1).getDisplayValues();
for(let i=v.length-1;i>=0;i--)if(String(v[i][0]||'').trim()===rid)return i+start;
return 0}
function idemSheet_(){return DAL.sheet(CONFIG.SHEETS.IDEM,['Ключ','Время','Результат'])}
function idemKey_(scope,token,rid){return 'i_'+scope+'_'+ck_(token)+'_'+String(rid||'').replace(/[^a-zA-Z0-9_-]/g,'').slice(0,60)}
function idemRead_(k){if(!k)return null;const raw=CacheService.getScriptCache().get(k);
if(raw){try{return JSON.parse(raw)}catch(e){}}
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.IDEM);if(!sh||sh.getLastRow()<2)return null;
const from=Math.max(2,sh.getLastRow()-499),rows=sh.getRange(from,1,sh.getLastRow()-from+1,3).getValues(),
cut=Date.now()-CONFIG.IDEM_TTL*1000;
for(let i=rows.length-1;i>=0;i--){if(String(rows[i][0])!==k)continue;
const t=rows[i][1],ms=t instanceof Date?t.getTime():0;if(!ms||ms<cut)return null;
try{return JSON.parse(String(rows[i][2]))}catch(e){return null}}
return null}
function idemSave_(k,res){if(!k)return;const j=JSON.stringify(res);
try{CacheService.getScriptCache().put(k,j,Math.min(21600,CONFIG.IDEM_TTL))}catch(e){}
try{if(j.length<40000)idemSheet_().appendRow([k,new Date(),j])}catch(e){}}
const Log={act:function(a,action,details){try{
DAL.sheet(CONFIG.SHEETS.LOGS,['Дата и время','Отпечаток','Пользователь','Роль','Действие'])
.appendRow([now_(),a&&a.token?fp_(a.token):'',guard_(a&&a.label||''),a&&a.role||'',
guard_(clean_(String(action||'')+(details?' — '+details:''),500))])}catch(e){}}};
const Audit={log:function(a,entity,id,field,before,after,note){try{
DAL.sheet(CONFIG.SHEETS.AUDIT,['Дата и время','Автор','Роль','Отпечаток','Сущность','ID','Поле','Было','Стало','Комментарий'])
.appendRow([now_(),guard_(a&&a.label||''),a&&a.role||'',a&&a.token?fp_(a.token):'',guard_(entity),guard_(String(id)),guard_(field||''),
guard_(clean_(before,800)),guard_(clean_(after,800)),guard_(clean_(note,300))])}catch(e){}},
diff:function(a,entity,row,before,after){Object.keys(after||{}).forEach(k=>{
const b=String(before&&before[k]!=null?before[k]:''),v=String(after[k]!=null?after[k]:'');
if(!sameVal_(b,v))this.log(a,entity,row,k,b,v)})}};
function appendToken_(sh,o){
const role=normRole_(o.role);
if(role==='DEV_ROOT')throw new Error('Создание нового пользователя с ролью DEV_ROOT через веб-интерфейс запрещено.');
const pfx={DEV_ROOT:'dev_',DIRECTOR:'dir_',OBSERVER_1:'obs1_',OBSERVER_2:'obs2_',CONTRACTOR:'ctr_'}[role]||'usr_';
const token=newToken_(pfx);
let base=clean_(String(sh.getRange('B1').getDisplayValue()||'').trim(),500).replace(/\/$/,'');
if(!base){try{base=String(ScriptApp.getService().getUrl()||'').replace(/\/$/,'')}catch(e){}}
const link=base?base+'?token='+token:'?token='+token,scope=sheetText_(o.scope||'',200);
if(scoped_(role)&&!scope)throw new Error('Для подрядчика и наблюдателя укажите точное наименование подрядчика.');
const vor=String(o.vorId||'').trim();
if(vor&&!/^[a-zA-Z0-9_-]{20,}$/.test(vor))throw new Error('Некорректный ID книги ВОР.');
const sanitized=sanitizePermsForRole_(safePerms_(o.permissionsJson||'',role),role);
DAL.rows(sh,sh.getLastRow()+1);
sh.appendRow([hashToken_(token),sheetText_(o.label||'Новый пользователь',200),role,scope,vor,'Активен','выдан '+now_()+' ('+maskToken_(token)+')','',0,
JSON.stringify(sanitized)]);
return{token:maskToken_(token),link:link,role:role,scope:scope,rowNumber:sh.getLastRow(),oneTimeLink:link}}
const Auth={
auth:function(token,action,quiet){const t=String(token||'').trim();
if(!t)return{valid:false,reason:'Токен доступа не указан.'};
const c=AuthCache.get(t);if(c){if(!quiet)visit_(c);return c}
const a=this.read(t);if(!a.valid)return a;AuthCache.set(t,a);if(!quiet)visit_(a);return a},
read:function(token){const t=String(token||'').trim();
if(!t)return{valid:false,reason:'Токен доступа не указан.'};
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.TOKENS),T=SC.TOK;
if(!sh||sh.getLastRow()<3)return{valid:false,reason:'Система прав доступа не инициализирована.'};
const mx=Math.max(sh.getLastColumn(),T.MAX),d=sh.getRange(3,1,sh.getLastRow()-2,mx).getValues();
let matchedRow=null,matchedIndex=-1;
const tHash=hashToken_(t);
for(let i=0;i<d.length;i++){
const r=d[i];
const stored=String(r[T.TOKEN-1]||'').trim();
const eq=isHashedToken_(stored)?timingSafeEq_(stored,tHash):timingSafeEq_(stored,t);
if(eq&&!matchedRow){matchedRow=r;matchedIndex=i+3}}
if(!matchedRow)return{valid:false,reason:'Недействительный или удалённый токен доступа.'};
if(String(matchedRow[T.STATUS-1]||'').trim()!=='Активен')return{valid:false,reason:'Доступ по этой ссылке отключён администратором.'};
const role=normRole_(matchedRow[T.ROLE-1]);
if(!role)return{valid:false,reason:'Неизвестная роль пользователя. Обратитесь к администратору.'};
const scope=String(matchedRow[T.SCOPE-1]||'').trim();
if(scoped_(role)&&!scope)return{valid:false,reason:'Для этой роли не задана привязка к подрядчику.'};
const permissions=sanitizePermsForRole_(perms_(matchedRow[T.PERMS-1],role),role);
return{valid:true,rowIndex:matchedIndex,token:t,label:String(matchedRow[T.LABEL-1]||'').trim(),role:role,
roleLabel:CONFIG.ROLE_LABELS[role]||role,contractorScope:scope,
vorSheetId:String(matchedRow[T.VOR-1]||'').trim(),permissions:permissions,
visits:Number(matchedRow[T.VISITS-1])||0,lastVisit:String(matchedRow[T.LAST-1]||'').trim()}},
visit:function(a){try{lock_(function(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.TOKENS);if(!sh)return;
const n=Number(sh.getRange(a.rowIndex,SC.TOK.VISITS).getValue())||0;
sh.getRange(a.rowIndex,SC.TOK.LAST,1,2).setValues([[now_(),n+1]]);Log.act(a,'LOGIN','')})}catch(e){}},
need:function(a,p){if(!a||!a.valid)throw new Error('Доступ запрещён.');
if(normRole_(a.role)==='DEV_ROOT')return;
if(!a.permissions||!a.permissions[p])throw new Error('Недостаточно прав для операции.')},
list:function(){const ss=DAL.ss(),T=SC.TOK,sh=ss.getSheetByName(CONFIG.SHEETS.TOKENS),users=[],logs=[],trail=[];
if(sh&&sh.getLastRow()>=3){const mx=Math.max(sh.getLastColumn(),T.MAX);
let base=clean_(String(sh.getRange('B1').getDisplayValue()||'').trim(),500).replace(/\/$/,'');
if(!base){try{base=String(ScriptApp.getService().getUrl()||'').replace(/\/$/,'')}catch(e){}}
sh.getRange(3,1,sh.getLastRow()-2,mx).getDisplayValues().forEach((r,i)=>{if(!r[0]&&!r[1])return;
const role=normRole_(r[T.ROLE-1]),rawTok=String(r[T.TOKEN-1]||'').trim(),
hashed=isHashedToken_(rawTok),
safeMask=hashed?maskHash_(rawTok):maskToken_(rawTok),
safeLink=hashed?String(r[T.LINK-1]||'хэш (выдан однократно)').trim():'legacy: выполните миграцию в хэши';
users.push({rowNumber:i+3,token:safeMask,hashed:hashed,label:String(r[T.LABEL-1]||'').trim(),
role:role,roleLabel:CONFIG.ROLE_LABELS[role]||role,contractorScope:String(r[T.SCOPE-1]||'').trim(),
vorSheetId:String(r[T.VOR-1]||'').trim(),status:String(r[T.STATUS-1]||'').trim(),
link:safeLink,lastVisit:String(r[T.LAST-1]||'').trim(),
visits:String(r[T.VISITS-1]||'').trim(),permissions:sanitizePermsForRole_(perms_(r[T.PERMS-1],role),role)})})}
const ls=ss.getSheetByName(CONFIG.SHEETS.LOGS);
if(ls&&ls.getLastRow()>=2){const s=Math.max(2,ls.getLastRow()-99);
ls.getRange(s,1,ls.getLastRow()-s+1,SC.LOG.MAX).getDisplayValues().reverse().forEach(r=>
logs.push({time:String(r[0]||'').trim(),token:String(r[1]||'').trim(),user:String(r[2]||'').trim(),
role:String(r[3]||'').trim(),action:String(r[4]||'').trim()}))}
const au=ss.getSheetByName(CONFIG.SHEETS.AUDIT);
if(au&&au.getLastRow()>=2){const s=Math.max(2,au.getLastRow()-149),vals=au.getRange(s,1,au.getLastRow()-s+1,10).getDisplayValues();
vals.reverse().forEach((r,i)=>trail.push({rowNumber:s+(vals.length-1-i),time:r[0],author:r[1],role:r[2],
entity:r[4],id:r[5],field:r[6],before:r[7],after:r[8],note:r[9]}))}
return{users:users,logs:logs,trail:trail}},
create:function(a,p){p=p||{};return lock_(function(){devOnly_(a);
if(normRole_(p.role)==='DEV_ROOT')throw new Error('Создание нового пользователя с ролью DEV_ROOT через веб-интерфейс запрещено.');
const lbl=String(p.label||'').trim();if(!lbl)throw new Error('Укажите название/метку пользователя.');
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.TOKENS);
if(!sh)throw new Error('Лист «Доступ_и_токены» не найден.');
const sanitizedJson=JSON.stringify(sanitizePermsForRole_(safePerms_(p.permissionsJson||'',p.role),p.role));
const c=appendToken_(sh,{label:lbl,role:p.role,scope:p.contractorScope,vorId:p.vorSheetId,permissionsJson:sanitizedJson});
SpreadsheetApp.flush();bumpAuth_();Log.act(a,'USER_CREATE',lbl+' / '+normRole_(p.role)+' / '+maskToken_(c.token));
if(sanitizePermsForRole_(perms_(sanitizedJson,p.role),p.role).can_edit_daily_anytime)
Audit.log(a,'Права',c.rowNumber,'can_edit_daily_anytime','false','true','выдано при создании');
const res=Auth.list();res.createdLink=c.oneTimeLink;res.createdRow=c.rowNumber;return res})},
migrateToHashes:function(){return lock_(function(){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.TOKENS),T=SC.TOK;if(!sh||sh.getLastRow()<3)return{migrated:0,alreadyHashed:0};const n=sh.getLastRow()-2,rngT=sh.getRange(3,T.TOKEN,n,1),rngL=sh.getRange(3,T.LINK,n,1),valsT=rngT.getDisplayValues(),valsL=rngL.getDisplayValues();let migrated=0,already=0;const outT=[],outL=[];for(let i=0;i<n;i++){const raw=String(valsT[i][0]||"").trim();if(!raw){outT.push([""]);outL.push([valsL[i][0]]);continue}if(isHashedToken_(raw)){already++;outT.push([raw]);outL.push([valsL[i][0]]);continue}outT.push([hashToken_(raw)]);outL.push(["хэш ("+maskToken_(raw)+")"]);migrated++}if(migrated>0){rngT.setNumberFormat("@").setValues(outT);rngL.setNumberFormat("@").setValues(outL);SpreadsheetApp.flush();bumpAuth_()}return{migrated:migrated,alreadyHashed:already}})},
toggle:function(a,p){p=p||{};return lock_(function(){devOnly_(a);
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.TOKENS),r=rowOk_(p.rowNumber,sh);
if(r<3)throw new Error('Недопустимая строка.');
if(r===a.rowIndex)throw new Error('Нельзя отключить собственный доступ.');
const targetRole=normRole_(sh.getRange(r,SC.TOK.ROLE).getDisplayValue());
if(targetRole==='DEV_ROOT')throw new Error('Изменение статуса пользователя DEV_ROOT через веб-интерфейс запрещено.');
const cur=String(sh.getRange(r,SC.TOK.STATUS).getDisplayValue()||'').trim(),next=cur==='Активен'?'Отключен':'Активен';
sh.getRange(r,SC.TOK.STATUS).setValue(next);SpreadsheetApp.flush();bumpAuth_();
Audit.log(a,'Доступ',r,'статус',cur,next);return Auth.list()})},
perms:function(a,p){p=p||{};return lock_(function(){devOnly_(a);
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.TOKENS),r=rowOk_(p.rowNumber,sh);
if(r<3)throw new Error('Недопустимая строка.');
if(!String(p.permissionsJson||'').trim())throw new Error('Пустой JSON прав.');
DAL.cols(sh,SC.TOK.MAX);
const role=normRole_(sh.getRange(r,SC.TOK.ROLE).getDisplayValue());
if(role==='DEV_ROOT')throw new Error('Изменение прав пользователя DEV_ROOT через веб-интерфейс запрещено.');
const rawParsed=(function(){try{return JSON.parse(p.permissionsJson)||{}}catch(e){return{}}})();
const before=sanitizePermsForRole_(perms_(sh.getRange(r,SC.TOK.PERMS).getDisplayValue(),role),role),
pr=sanitizePermsForRole_(safePerms_(p.permissionsJson,role),role);
const strippedKeys=Object.keys(rawParsed).filter(k=>rawParsed[k]===true&&!pr[k]&&(ROLE_FORBIDDEN_PERMS[role]||[]).indexOf(k)>=0);
sh.getRange(r,SC.TOK.PERMS).setNumberFormat('@').setValue(JSON.stringify(pr));
SpreadsheetApp.flush();bumpAuth_();Audit.log(a,'Права',r,'JSON','',JSON.stringify(pr));
if(!!before.can_edit_daily_anytime!==!!pr.can_edit_daily_anytime)
Audit.log(a,'Права',r,'can_edit_daily_anytime',String(!!before.can_edit_daily_anytime),String(!!pr.can_edit_daily_anytime),
pr.can_edit_daily_anytime?'свободная правка выдана':'свободная правка отозвана');
const res=Auth.list();res.strippedKeys=strippedKeys;res.updatedPermissions=pr;return res})},
rotate:function(a,p){p=p||{};return lock_(function(){devOnly_(a);
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.TOKENS),T=SC.TOK,r=rowOk_(p.rowNumber,sh);
if(r<3)throw new Error('Недопустимая строка.');
const role=normRole_(sh.getRange(r,T.ROLE).getDisplayValue());
if(role==='DEV_ROOT')throw new Error('Ротация токена DEV_ROOT через веб-интерфейс запрещена.');
const pfx={DEV_ROOT:'dev_',DIRECTOR:'dir_',OBSERVER_1:'obs1_',OBSERVER_2:'obs2_',CONTRACTOR:'ctr_'}[role]||'usr_';
const token=newToken_(pfx);
let base=clean_(String(sh.getRange('B1').getDisplayValue()||'').trim(),500).replace(/\/$/,'');
if(!base){try{base=String(ScriptApp.getService().getUrl()||'').replace(/\/$/,'')}catch(e){}}
const link=base?base+'?token='+token:'?token='+token;
sh.getRange(r,T.TOKEN).setNumberFormat('@').setValue(hashToken_(token));
sh.getRange(r,T.LINK).setNumberFormat('@').setValue('выдан '+now_()+' ('+maskToken_(token)+')');
SpreadsheetApp.flush();bumpAuth_();Audit.log(a,'Токен',r,'ротация','',maskToken_(token));
const res=Auth.list();res.rotated={rowNumber:r,link:link,mask:maskToken_(token),oneTime:true};return res})}};

/* ══════════ 02_AuthAndSecurity · администрирование подрядчиков ══════════ */
const Admin={
createContractor:function(a,p){p=p||{};return lock_(function(){devOnly_(a);
const name=clean_(p.name||'',200).trim(),obj=clean_(p.objectName||'',200).trim(),work=clean_(p.workType||'',200).trim();
if(!name||!obj||!work)throw new Error('Укажите наименование подрядчика, объект и вид работ.');
const ss=DAL.ss(),S=SC.SUM,sh=ss.getSheetByName(CONFIG.SHEETS.SUMMARY);
if(!sh||sh.getLastRow()<2)throw new Error('«Справка» пуста — нет строки-образца.');
const maxC=Math.max(sh.getLastColumn(),S.NOTES),vals=sh.getRange(2,1,sh.getLastRow()-1,maxC).getDisplayValues();
let firstTot=-1,tpl=-1,lastNum=0,dup=false;
vals.forEach((r,i)=>{const c=String(r[S.CTR-1]||'').trim().toLowerCase();if(!c)return;
if(c.indexOf('итого')===0||c.indexOf('работы завершены')===0){if(firstTot<0)firstTot=i+2;return}
const n=parseInt(r[S.NUM-1],10);if(!isNaN(n))lastNum=Math.max(lastNum,n);
tpl=i+2;
if(norm_(c)===norm_(name)&&norm_(r[S.OBJ-1])===norm_(obj)&&norm_(r[S.WORK-1])===norm_(work))dup=true});
if(dup)throw new Error('Такой подрядчик с этим объектом и видом работ уже есть.');
if(tpl<0)throw new Error('В «Справке» нет ни одной строки-образца.');
const after=firstTot>0?firstTot-1:sh.getLastRow();
if(tpl>after)tpl=after;
const nr=DAL.template(sh,after,tpl,maxC),up={};
up[S.NUM]=lastNum+1;up[S.CTR]=name;up[S.OBJ]=obj;up[S.WORK]=work;up[S.STAGE]='В работе';
if(p.startDate)up[S.START]=coerce_('date',p.startDate,sh,nr,S.START);
if(p.endDate)up[S.END]=coerce_('date',p.endDate,sh,nr,S.END);
if(p.contractSum)up[S.SUM]=num_(p.contractSum);
DAL.write(sh,nr,up);
let finAdded=false;
const fs=ss.getSheetByName(CONFIG.SHEETS.FINANCE);
if(fs&&fs.getLastRow()>1&&finParse_(fs.getRange(1,1,fs.getLastRow(),Math.max(fs.getLastColumn(),11)).getDisplayValues()).blocks.length){
finWriteGroup_(fs,fs.getLastRow()+2,{title:name+' — '+obj,items:[{objectName:obj,workType:work,
contractSum:num_(p.contractSum||0),pct:0,start:ruDate_(p.startDate||'')||'',end:ruDate_(p.endDate||'')||'',
daysLeft:'',finedFact:0,finedCalc:0,stage:'В работе'}]});
finKpi_(fs,false);finAdded=true}
const rs=ss.getSheetByName(CONFIG.SHEETS.REPORT);
let repRow=0;
if(rs){const b=ensureBlock_(a,today_()),R=SC.REPORT,maxR=Math.max(rs.getLastColumn(),R.MAX);
const v=rs.getRange(b.startRow,1,b.endRow-b.startRow+1,maxR).getDisplayValues(),ex=findRow_(v,b.startRow,name,obj,work);
if(ex>0)repRow=ex;
else{repRow=DAL.template(rs,b.endRow,b.endRow,maxR);
DAL.write(rs,repRow,{[R.CTR]:name,[R.CITY]:obj,[R.WORK]:work});
const h=repRow-b.startRow+1,dr=rs.getRange(b.startRow,R.DATE,h,1);
dr.breakApart();dr.clearContent();rs.getRange(b.startRow,R.DATE).setValue(b.dateStr);
dr.mergeVertically().setVerticalAlignment('middle').setHorizontalAlignment('center');
if(typeof _blk==='object')Object.keys(_blk).forEach(x=>delete _blk[x]);
if(typeof _snap==='object')Object.keys(_snap).forEach(x=>delete _snap[x]);
renumber_(rs)}}
const ts=ss.getSheetByName(CONFIG.SHEETS.TOKENS);
if(!ts)throw new Error('Лист «Доступ_и_токены» не найден. Сначала «Обновить Доступ_и_токены».');
const ex=Auth.list().users,created=[],vor=String(p.vorSheetId||'').trim();
[['CONTRACTOR',name],['OBSERVER_2','Наблюдатель: '+name]].forEach(pair=>{
if(ex.some(u=>u.role===pair[0]&&norm_(u.contractorScope)===norm_(name)))return;
created.push(appendToken_(ts,{label:pair[1],role:pair[0],scope:name,vorId:pair[0]==='CONTRACTOR'?vor:''}))});
if(vor){try{Forms.add(a,{contractor:name,spreadsheetId:vor,sheets:null,title:''})}catch(e){Log.act(a,'FORM_AUTO_SKIP',e.message)}}
SpreadsheetApp.flush();
if(created.length)bumpAuth_();
bumpData_();
try{idSync_(a)}catch(e){}
try{highlightToday_()}catch(e){}
Audit.log(a,'Подрядчик',name,'создан','',obj+' / '+work);
const res=Auth.list();
res.created=created.map(c=>({role:c.role,link:c.link}));
res.summaryRow=nr;res.reportRow=repRow;res.financeAdded=finAdded;
return res})},
updateContractor:function(a,p){p=p||{};return lock_(function(){devOnly_(a);
const ss=DAL.ss(),sh=ss.getSheetByName(CONFIG.SHEETS.SUMMARY),row=rowOk_(p.rowNumber,sh),S=SC.SUM;
const before=sh.getRange(row,1,1,Math.max(sh.getLastColumn(),S.NOTES)).getDisplayValues()[0];
const oldCtr=String(before[S.CTR-1]||'').trim();
const spec={contractor:{col:S.CTR,kind:'text'},objectName:{col:S.OBJ,kind:'text'},workType:{col:S.WORK,kind:'text'},
stage:{col:S.STAGE,kind:'text'},contractSum:{col:S.SUM,kind:'money'},currPct:{col:S.CUR,kind:'pct'},
startDate:{col:S.START,kind:'date'},endDate:{col:S.END,kind:'date'},extDate:{col:S.EXT,kind:'date'},
notes:{col:S.NOTES,kind:'text'}};
const m=merge_(sh,row,spec,p,true),res=DAL.write(sh,row,m.updates);
const newCtr=p.contractor!==undefined?clean_(p.contractor,200).trim():oldCtr;
if(newCtr&&norm_(newCtr)!==norm_(oldCtr)){
const batchRename_=(sheet,startRow,colIdx,filterFn)=>{if(!sheet||sheet.getLastRow()<startRow)return false;const cnt=sheet.getLastRow()-startRow+1,rng=sheet.getRange(startRow,colIdx,cnt,1),vals=rng.getDisplayValues();let dirty=false;const next=vals.map((rowVal,i)=>{if(filterFn(rowVal[0],i)){dirty=true;return[guard_(newCtr)]}return[rowVal[0]]});if(dirty)rng.setNumberFormat('@').setValues(next);return dirty};
batchRename_(sh,2,S.CTR,v=>norm_(v)===norm_(oldCtr));
finRenameOps_(oldCtr,newCtr);
const ts=ss.getSheetByName(CONFIG.SHEETS.TOKENS),T=SC.TOK;
if(ts&&ts.getLastRow()>=3){const roles=ts.getRange(3,T.ROLE,ts.getLastRow()-2,1).getDisplayValues();if(batchRename_(ts,3,T.SCOPE,(v,i)=>scoped_(roles[i][0])&&norm_(v)===norm_(oldCtr)))bumpAuth_()}
batchRename_(ss.getSheetByName(CONFIG.SHEETS.FORMS),2,1,v=>norm_(v)===norm_(oldCtr));
batchRename_(ss.getSheetByName(CONFIG.SHEETS.LINKS),2,2,v=>norm_(v)===norm_(oldCtr));
batchRename_(ss.getSheetByName(CONFIG.SHEETS.REPORT),3,SC.REPORT.CTR,v=>norm_(v)===norm_(oldCtr));
idRename_(oldCtr,newCtr)}
const fin=ss.getSheetByName(CONFIG.SHEETS.FINANCE);
if(fin&&fin.getLastRow()>1)finKpi_(fin,false);
SpreadsheetApp.flush();bumpData_();
try{idSync_(a)}catch(e){}
const after=sh.getRange(row,1,1,Math.max(sh.getLastColumn(),S.NOTES)).getDisplayValues()[0];
const bObj={},aObj={};Object.keys(spec).forEach(k=>{bObj[k]=before[spec[k].col-1];aObj[k]=after[spec[k].col-1]});
Audit.diff(a,'Договор',row,bObj,aObj);
return{rowNumber:row,applied:res.written,written:res.written,skipped:res.skipped,conflicts:m.conflicts}})},
deleteContractor:function(a,p){p=p||{};return lock_(function(){devOnly_(a);
const ss=DAL.ss(),sh=ss.getSheetByName(CONFIG.SHEETS.SUMMARY),row=rowOk_(p.rowNumber,sh),S=SC.SUM;
const r=sh.getRange(row,1,1,Math.max(sh.getLastColumn(),S.NOTES)).getDisplayValues()[0];
const ctr=String(r[S.CTR-1]||'').trim(),obj=String(r[S.OBJ-1]||'').trim(),work=String(r[S.WORK-1]||'').trim();
if(!ctr)throw new Error('Строка не содержит подрядчика.');
sh.deleteRow(row);
const left=sh.getLastRow()>1&&sh.getRange(2,S.CTR,sh.getLastRow()-1,1).getDisplayValues().some(x=>norm_(x[0])===norm_(ctr));
const ts=ss.getSheetByName(CONFIG.SHEETS.TOKENS),T=SC.TOK;
let revoked=0;
if(!left&&ts&&ts.getLastRow()>=3){const d=ts.getRange(3,1,ts.getLastRow()-2,T.MAX).getDisplayValues();
d.forEach((x,i)=>{if(scoped_(x[T.ROLE-1])&&norm_(x[T.SCOPE-1])===norm_(ctr)){
ts.getRange(i+3,T.STATUS).setValue('Отключен');revoked++}});
bumpAuth_()}
const fs=ss.getSheetByName(CONFIG.SHEETS.FORMS);
if(!left&&fs&&fs.getLastRow()>=2){const d=fs.getRange(2,1,fs.getLastRow()-1,7).getDisplayValues();
d.forEach((x,i)=>{if(norm_(x[0])===norm_(ctr))fs.getRange(i+2,5).setValue('Отключена')})}
const rs=ss.getSheetByName(CONFIG.SHEETS.REPORT),R=SC.REPORT;
let repRows=0;
if(rs&&rs.getLastRow()>=3){const d=rs.getRange(3,1,rs.getLastRow()-2,R.WORK).getDisplayValues();
for(let i=d.length-1;i>=0;i--){if(norm_(d[i][R.CTR-1])===norm_(ctr)&&
(!obj||norm_(d[i][R.CITY-1])===norm_(obj))&&(!work||norm_(d[i][R.WORK-1])===norm_(work))){
const arc=ss.getSheetByName('Отчет_архив')||ss.insertSheet('Отчет_архив');
arc.appendRow([now_(),dateStr_(rs.getRange(i+3,R.DATE).getMergedRanges().length?rs.getRange(i+3,R.DATE).getMergedRanges()[0].getValue():rs.getRange(i+3,R.DATE).getValue())].concat(rs.getRange(i+3,1,1,R.MAX).getDisplayValues()[0].map(guard_)));
rs.getRange(i+3,R.LOC,1,R.MAX-R.LOC+1).clearContent();repRows++}}
renumber_(rs)}
const ids=ss.getSheetByName(CONFIG.SHEETS.IDS);
if(!left&&ids&&ids.getLastRow()>=2){const d=ids.getRange(2,1,ids.getLastRow()-1,7).getDisplayValues();
for(let i=d.length-1;i>=0;i--)if(norm_(d[i][0])===norm_(ctr))ids.deleteRow(i+2)}
const fin=ss.getSheetByName(CONFIG.SHEETS.FINANCE);
if(fin)finKpi_(fin,false);
SpreadsheetApp.flush();bumpData_();
try{highlightToday_()}catch(e){}
Audit.log(a,'Подрядчик',ctr,'удаление',obj+' / '+work,
'токенов отключено: '+revoked+', строк журнала очищено: '+repRows);
return{success:true,revoked:revoked,reportRows:repRows,summary:Registry.summary(a)}})}};

