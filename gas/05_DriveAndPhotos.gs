/* ══════════ 05_DriveAndPhotos · rich-text ссылки, ремонт ══════════ */
function writePhotoRich_(cell,list){
const lines=list.map((p,i)=>'Фото '+(i+1)+': '+p.fullUrl+(p.caption?' — '+p.caption:''));
const text=lines.join(NL_);
try{let b=SpreadsheetApp.newRichTextValue().setText(text);let pos=0;
lines.forEach((ln,i)=>{const u=list[i].fullUrl,k=ln.indexOf(u);
if(k>=0&&u)b=b.setLinkUrl(pos+k,pos+k+u.length,u);pos+=ln.length+1});
cell.setRichTextValue(b.build());cell.setWrap(true)}
catch(e){cell.setNumberFormat('@').setValue(text).setWrap(true)}}
function writePhotoColumn_(sh,row,photos){layout_(sh);
const list=(photos||[]).filter(p=>p&&p.fullUrl),cell=sh.getRange(row,SC.REPORT.PHOTO);
if(!list.length){cell.clearContent();return}
writePhotoRich_(cell,list)}
function rowPhotos_(v){const R=SC.REPORT,txt=[v[R.PHOTO-1],v[R.NOTES-1],v[R.FLAGS-1]].map(x=>String(x||'')).join(NL_);
const caps=captionsIn_(txt),by={};
photosIn_(txt).forEach(p=>{by[p.id]=Object.assign(by[p.id]||{},p)});
Object.keys(caps).forEach(id=>{if(by[id])by[id].caption=caps[id]});
return Object.keys(by).map(id=>by[id])}
function appendFlag_(sh,row,text){const cell=sh.getRange(row,SC.REPORT.FLAGS),prev=cell.getDisplayValue().trim();
if(prev.indexOf(text)>=0)return;
cell.setNumberFormat('@').setValue(guard_(clean_(prev?prev+' | '+text:text,1500)))}
function repairPhotoFormulasNow(){const ss=DAL.ss(),sh=ss.getSheetByName(CONFIG.SHEETS.REPORT);
if(!sh||sh.getLastRow()<3){try{SpreadsheetApp.getUi().alert('Журнал пуст — исправлять нечего.')}catch(e){}
return{fixed:0,restored:0}}
const R=SC.REPORT,bs=blocks_(sh),start=bs.length?bs[0].startRow:3,n=sh.getLastRow()-start+1;
const forms=sh.getRange(start,R.PHOTO,n,1).getFormulas(),disp=sh.getRange(start,R.PHOTO,n,1).getDisplayValues(),
notes=sh.getRange(start,R.NOTES,n,1).getDisplayValues(),flags=sh.getRange(start,R.FLAGS,n,1).getDisplayValues(),
dc=sh.getRange(start,R.DATE,n,2).getDisplayValues();
const leg=ss.getSheetByName(CONFIG.SHEETS.LEGACY)||ss.getSheetByName(CONFIG.SHEETS.LEGACY+'_архив'),legMap={};
if(leg&&leg.getLastRow()>=2){const D=SC.LEG,lv=leg.getRange(2,1,leg.getLastRow()-1,Math.max(leg.getLastColumn(),D.PHOTO)).getDisplayValues();
lv.forEach(r=>{const d=String(r[D.DATE-1]||'').trim(),c=norm_(String(r[D.CTR-1]||'')),t=String(r[D.PHOTO-1]||'');
if(!d||!c||!t)return;const k=c+'|'+d;legMap[k]=(legMap[k]||'')+NL_+t})}
const bk=DAL.sheet('Ремонт_фото_бэкап',['Строка','Дата','Подрядчик','Было']);
if(bk.getLastRow()>1)bk.deleteRows(2,bk.getLastRow()-1);
const bkRows=[],report=[];let fixed=0,restored=0,cleared=0;
for(let i=0;i<n;i++){const row=start+i,fm=String(forms[i][0]||''),dv=String(disp[i][0]||''),
nt=String(notes[i][0]||''),fl=String(flags[i][0]||'');
const date=String(dc[i][0]||'').trim(),ctrRaw=String(dc[i][1]||''),ctrN=norm_(ctrRaw);
const hasF=!!fm,isErr=/#ERROR!|#ОШИБКА!|#ЗНАЧ!|#ИМЯ\?|#NAME\?|#REF!|#ССЫЛКА!/.test(dv);
const seen={},order=[],caps={};
const push=t=>{if(!t)return;const cc=captionsIn_(t);
photosIn_(t).forEach(p=>{if(!seen[p.id]){seen[p.id]=1;order.push(p.id);if(cc[p.id])caps[p.id]=cc[p.id]}})};
push(fm);push(dv);push(nt);push(fl);push(legMap[ctrN+'|'+date]);
if(!order.length){if(hasF||isErr){sh.getRange(row,R.PHOTO).clearContent();
bkRows.push([row,guard_(date),guard_(ctrRaw),guard_(fm||dv)]);fixed++;cleared++;report.push('стр.'+row+': ссылок нет — очищено')}continue}
bkRows.push([row,guard_(date),guard_(ctrRaw),guard_(fm||dv)]);
const list=order.map(id=>({id:id,fullUrl:'https://drive.google.com/uc?export=view&id='+id,caption:caps[id]||''}));
writePhotoRich_(sh.getRange(row,R.PHOTO),list);fixed++;restored+=list.length;
report.push('стр.'+row+' ('+date+'): '+list.length+' фото')}
if(bkRows.length){DAL.rows(bk,bkRows.length+1);bk.getRange(2,1,bkRows.length,4).setNumberFormat('@').setValues(bkRows)}
if(fixed){SpreadsheetApp.flush();bumpData_()}
Audit.log(null,'Фотоотчёт (колонка 15)',start+'–'+(start+n-1),'ремонт','ячеек: '+fixed,'ссылок: '+restored);
try{SpreadsheetApp.getUi().alert('Ремонт завершён.'+NL_+'Ячеек: '+fixed+NL_+'Ссылок восстановлено: '+restored+NL_+
'Очищено: '+cleared+NL_+'Бэкап: «Ремонт_фото_бэкап».'+(report.length?NL_+report.slice(0,20).join(NL_):''))}catch(e){}
return{fixed:fixed,restored:restored,cleared:cleared,report:report}}

/* ══════════ 05_DriveAndPhotos · Диск «Дунья» ══════════ */
const Drive={
root:function(){const it=DriveApp.getRootFolder().getFoldersByName(CONFIG.DRIVE_ROOT);
if(!it.hasNext())throw new Error('На Google Диске не найдена папка «'+CONFIG.DRIVE_ROOT+'».');return it.next()},
find:function(parent,name){if(!name)return null;const ex=parent.getFoldersByName(name);if(ex.hasNext())return ex.next();
const it=parent.getFolders();while(it.hasNext()){const f=it.next();if(hits_(f.getName(),name))return f}return null},
isPhotoDir:function(n){const x=norm_(n);return CONFIG.PHOTO_DIRS.some(p=>x.indexOf(norm_(p))===0)},
photoIn:function(p){const it=p.getFolders();while(it.hasNext()){const f=it.next();if(this.isPhotoDir(f.getName()))return f}return null},
photoFolder:function(city,ctr,ds,work){
const ckk='pf_'+md5_([city,ctr,ds,work].join('|')).slice(0,24),cache=CacheService.getScriptCache(),hit=cache.get(ckk);
if(hit){try{return DriveApp.getFolderById(hit)}catch(e){}}
const root=this.root(),obj=this.find(root,city)||this.find(root,ctr);
if(!obj)throw new Error('В «'+CONFIG.DRIVE_ROOT+'» не найдена папка объекта «'+city+'».');
const cf=this.find(obj,ctr);
if(!cf)throw new Error('В «'+obj.getName()+'» не найдена папка подрядчика «'+ctr+'».');
let dsf=this.find(cf,ds)||this.find(cf,work);
if(!dsf){const it=cf.getFolders();let fb=null;
while(it.hasNext()){const f=it.next(),n=norm_(f.getName());
if(n==='дс'||this.isPhotoDir(n))continue;
if(!fb)fb=f;
if(work&&(n.indexOf(norm_(work))>=0||norm_(work).indexOf(n)>=0)){dsf=f;break}}
if(!dsf)dsf=fb}
const target=dsf?(this.photoIn(dsf)||this.photoIn(cf)||dsf.createFolder('Фотоотчет')):
(this.photoIn(cf)||cf.createFolder('Фотоотчет'));
try{cache.put(ckk,target.getId(),3600)}catch(e){}
return target},
savePhoto:function(ctx,bytes,mime,name){const folder=this.photoFolder(ctx.city,ctx.ctr,ctx.ds,ctx.work);
const file=folder.createFile(Utilities.newBlob(bytes,mime,String(name||'photo.jpg').replace(/[\\/:*?"<>|]/g,'_')));
if(photoPublicSharing_()){try{file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW)}catch(e){}}
return{file:file,folder:folder}},
objects:function(){const out=[],it=this.root().getFolders();while(it.hasNext())out.push(it.next());return out},
indexLinks:function(){const props=PropertiesService.getScriptProperties(),KEY='RWB_LINK_CURSOR',objs=this.objects();
if(!objs.length)return{done:true,found:0};
let idx=Number(props.getProperty(KEY)||0);if(idx>=objs.length)idx=0;
const obj=objs[idx],sh=DAL.sheet(CONFIG.SHEETS.LINKS,['Объект','Подрядчик','ДС / раздел','Тип','Название','Ссылка','Обновлено']);
const ex=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,7).getDisplayValues():[],seen={};
ex.forEach(r=>seen[String(r[5])]=1);
const rows=[];let files=0;
const cit=obj.getFolders();
while(cit.hasNext()&&files<CONFIG.DRIVE_BATCH){const ctr=cit.next(),stack=[ctr];let guard=0;
while(stack.length&&guard++<80&&files<CONFIG.DRIVE_BATCH){const dir=stack.pop();
if(!this.isPhotoDir(dir.getName())){const fit=dir.getFiles();
while(fit.hasNext()&&files<CONFIG.DRIVE_BATCH){const f=fit.next();files++;
if(!/pdf|image\/|word|excel|spreadsheet|document/.test(f.getMimeType()))continue;
const url=f.getUrl();if(seen[url])continue;seen[url]=1;
rows.push([guard_(obj.getName()),guard_(ctr.getName()),guard_(dir.getName()),
/(дс|доп\.?\s*соглаш|договор)/i.test(f.getName()+' '+dir.getName())?'ДС / договор':'Документ',
guard_(f.getName()),url,now_()])}}
const sub=dir.getFolders();while(sub.hasNext())stack.push(sub.next())}}
if(rows.length){DAL.rows(sh,sh.getLastRow()+rows.length);
sh.getRange(sh.getLastRow()+1,1,rows.length,7).setNumberFormat('@').setValues(rows);bumpData_()}
const next=idx+1,done=next>=objs.length;
if(done)props.deleteProperty(KEY);else props.setProperty(KEY,String(next));
return{done:done,object:obj.getName(),found:rows.length,nextObject:done?null:objs[next].getName()}},
linksFor:function(ctr,city){const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.LINKS);
if(!sh||sh.getLastRow()<2)return[];
return cached_('ds_links',function(){return sh.getRange(2,1,sh.getLastRow()-1,7).getDisplayValues()},300)
.filter(r=>(!ctr||hits_(r[1],ctr))&&(!city||hits_(r[0],city)))
.map(r=>({object:r[0],contractor:r[1],ds:r[2],kind:r[3],label:r[4],url:r[5]}))},
indexPhotos:function(){const props=PropertiesService.getScriptProperties(),KEY='RWB_PHOTO_CURSOR',objs=this.objects();
if(!objs.length)return{done:true,found:0};
let idx=Number(props.getProperty(KEY)||0);if(idx>=objs.length)idx=0;
const obj=objs[idx],sh=DAL.sheet(CONFIG.SHEETS.PHOTO_IDX,['ID файла','Объект','Подрядчик','ДС / раздел','Имя файла','Дата','Ссылка','Превью','Обновлено']);
const ex=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,1).getDisplayValues():[],seen={};
ex.forEach(r=>seen[String(r[0])]=1);
const rows=[];let n=0;
const cit=obj.getFolders();
while(cit.hasNext()&&n<CONFIG.DRIVE_BATCH){const ctr=cit.next(),stack=[{dir:ctr,ds:ctr.getName()}];let guard=0;
while(stack.length&&guard++<80&&n<CONFIG.DRIVE_BATCH){const node=stack.pop(),isP=this.isPhotoDir(node.dir.getName());
const fit=node.dir.getFiles();
while(fit.hasNext()&&n<CONFIG.DRIVE_BATCH){const f=fit.next();n++;
if(!/^image\//.test(f.getMimeType()))continue;
const id=f.getId();if(seen[id])continue;seen[id]=1;
const dm=String(f.getName()).match(/(\d{2})-(\d{2})-(\d{4})/);
rows.push([id,guard_(obj.getName()),guard_(ctr.getName()),guard_(isP?node.ds:node.dir.getName()),guard_(f.getName()),
dm?dm[1]+'.'+dm[2]+'.'+dm[3]:Utilities.formatDate(f.getDateCreated(),CONFIG.TZ,CONFIG.DF),
'https://drive.google.com/uc?export=view&id='+id,
'https://drive.google.com/thumbnail?id='+id+'&sz=w800',now_()])}
const sub=node.dir.getFolders();while(sub.hasNext()){const f2=sub.next();stack.push({dir:f2,ds:isP?node.ds:f2.getName()})}}}
if(rows.length){DAL.rows(sh,sh.getLastRow()+rows.length);
sh.getRange(sh.getLastRow()+1,1,rows.length,9).setNumberFormat('@').setValues(rows);bumpData_()}
const next=idx+1,done=next>=objs.length;
if(done)props.deleteProperty(KEY);else props.setProperty(KEY,String(next));
return{done:done,object:obj.getName(),found:rows.length,nextObject:done?null:objs[next].getName()}},
fileInContractorScope_:function(file,a){
if(!scoped_(a.role))return true;
let rootId='';try{rootId=this.root().getId()}catch(e){return false}
const queue=[];let seen={};
try{const ps=file.getParents();while(ps.hasNext()){const f=ps.next();queue.push({folder:f,depth:1,hitCtr:inScope_(f.getName(),a)})}}catch(e){return false}
while(queue.length){const cur=queue.shift();const fid=cur.folder.getId();
if(seen[fid])continue;seen[fid]=1;
if(fid===rootId&&cur.hitCtr)return true;
if(cur.depth>=6)continue;
try{const ps=cur.folder.getParents();while(ps.hasNext()){const p=ps.next();
queue.push({folder:p,depth:cur.depth+1,hitCtr:cur.hitCtr||inScope_(p.getName(),a)})}}catch(e){}}
return false},
photoData:function(a,p){p=p||{};
if(!(a.permissions.canViewPortfolio||a.permissions.can_view_reports||normRole_(a.role)==='DEV_ROOT'))
throw new Error('Нет права просмотра фото.');
const id=String(p.id||'').trim();
if(!/^[a-zA-Z0-9_-]{20,}$/.test(id))throw new Error('Некорректный ID файла.');
let indexedAllowed=false;
if(scoped_(a.role)){
const pis=DAL.ss().getSheetByName(CONFIG.SHEETS.PHOTO_IDX);
if(pis&&pis.getLastRow()>1){const idxRows=cached_('photo_idx',function(){return pis.getRange(2,1,pis.getLastRow()-1,9).getDisplayValues()},300);
const match=idxRows.filter(r=>String(r[0]||'').trim()===id)[0];
if(match){if(!inScope_(match[2],a))throw new Error('Нет доступа к фото другого подрядчика.');indexedAllowed=true}}}
const size=String(p.size||'m')==='l'?'l':'m',ckk='pd97_'+id+'_'+size;
let file=null;
if(scoped_(a.role)&&!indexedAllowed){
try{file=DriveApp.getFileById(id)}catch(e){
throw new Error('Файл недоступен: проверьте права на папку «'+CONFIG.DRIVE_ROOT+'».')}
if(!this.fileInContractorScope_(file,a))
throw new Error('Нет доступа к файлу: фото не принадлежит вашему подрядчику.')}
const hit=cGet_(ckk);
if(hit)return{dataUrl:hit,cached:true};
if(!file){try{file=DriveApp.getFileById(id)}catch(e){
throw new Error('Файл недоступен: проверьте права на папку «'+CONFIG.DRIVE_ROOT+'».')}}
const mime=String(file.getMimeType()||'').toLowerCase();
if(!/^image\/(jpeg|jpg|png|webp|gif)$/.test(mime))throw new Error('Запрошенный файл не является поддерживаемым изображением.');
let blob=null,bytes=null;
if(size==='m'){try{const thumbUrl='https://drive.google.com/thumbnail?id='+encodeURIComponent(id)+'&sz=w1000';const tr=UrlFetchApp.fetch(thumbUrl,{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true});if(tr.getResponseCode()===200){const tb=tr.getBlob();if(tb.getBytes().length>0&&tb.getBytes().length<=CONFIG.PROXY_BYTES){blob=tb;bytes=tb.getBytes()}}}catch(e){}}
if(!blob){blob=file.getBlob();bytes=blob.getBytes()}
if(bytes.length>CONFIG.PROXY_BYTES)throw new Error('Файл больше 3.4 МБ — откройте оригинал на Диске.');
const outMime=/^image\/(jpeg|jpg|png|webp|gif)$/i.test(String(blob.getContentType()||''))?String(blob.getContentType()).toLowerCase():mime;
const url='data:'+outMime+';base64,'+Utilities.base64Encode(bytes);
cPut_(ckk,url,21600);
return{dataUrl:url,cached:false}},
portfolio:function(a,f){
if(!a.permissions.canViewPortfolio&&normRole_(a.role)!=='DEV_ROOT')
throw new Error('Раздел «Портфолио» доступен только разработчику и уполномоченным пользователям.');
const sh=DAL.ss().getSheetByName(CONFIG.SHEETS.PHOTO_IDX);
let rows=sh&&sh.getLastRow()>1?cached_('photo_idx',function(){
return sh.getRange(2,1,sh.getLastRow()-1,9).getDisplayValues()},300):[];
const q=String(f&&f.q||'').toLowerCase().trim();
if(scoped_(a.role))rows=rows.filter(r=>inScope_(r[2],a));
rows=rows.filter(r=>(!f||!f.object||hits_(r[1],f.object))&&(!f||!f.contractor||hits_(r[2],f.contractor))&&
(!f||!f.ds||norm_(r[3]).indexOf(norm_(f.ds))>=0)&&(!f||!f.from||days_(f.from,r[5])>=0)&&
(!f||!f.to||days_(r[5],f.to)>=0)&&(!q||(r[2]+' '+r[3]+' '+r[4]).toLowerCase().indexOf(q)>=0));
const uniq=i=>{const s={};rows.forEach(r=>s[r[i]]=1);return Object.keys(s).sort()};
const lim=Math.min(600,Math.max(1,parseInt(f&&f.limit,10)||240)),off=Math.max(0,parseInt(f&&f.offset,10)||0);
return{total:rows.length,objects:uniq(1),contractors:uniq(2),sections:uniq(3),
items:rows.slice(off,off+lim).map(r=>({id:r[0],object:r[1],contractor:r[2],ds:r[3],name:r[4],date:r[5],
url:r[6],thumb:r[7],driveUrl:'https://drive.google.com/file/d/'+r[0]+'/view'}))}}};

