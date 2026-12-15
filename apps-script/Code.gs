const BASE='14lkQ6ASHeKkOwana_A7-JplwSi01MR3jCCd4OKESWEY';

function doGet(){return run_({action:'lecture'});}
function doPost(e){return run_(JSON.parse(e.postData.contents));}
function json_(x){return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);}
function check_(ok,msg){if(!ok)throw Error('ODJ '+msg);}
function rows_(s,n){return s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,n).getDisplayValues();}
function literal_(v){return /^[=+@'-]/.test(v)?String.fromCharCode(39)+v:v;}
function append_(s,row){
 const i=s.getLastRow()+1;
 if(i>s.getMaxRows())s.insertRowAfter(i-1);
 s.getRange(i,1,1,row.length).setNumberFormat('@').setValues([row.map(literal_)]);
}

function apply_(r,p,j){
 const t=JSON.parse(j.getValue()),ms=rows_(r,3),ps=rows_(p,6),idx=ms.findIndex(x=>x[0]===t.source);
 check_(idx>=0&&t.ids.every(id=>ps.some(x=>x[0]===id&&[t.source,t.id].includes(x[1]))),'Transfert à vérifier.');
 if(!ms.some(x=>x[0]===t.id))append_(r,[t.id,t.date,'active']);
 const cells=ps.map((x,i)=>t.ids.includes(x[0])?'B'+(i+2):null).filter(Boolean);
 if(cells.length)p.getRangeList(cells).setValue(t.id);
 r.getRange(idx+2,3).setValue('archive');
 SpreadsheetApp.flush();j.clearContent();SpreadsheetApp.flush();
}

function run_(q){
 const lock=LockService.getScriptLock();
 try{
  lock.waitLock(12000);
  const db=SpreadsheetApp.openById(BASE),r=db.getSheetByName('Reunions'),p=db.getSheetByName('Points'),cfg=db.getSheetByName('Parametres'),j=cfg.getRange('B4'),pin=cfg.getRange('B2');
  if(j.getValue())apply_(r,p,j);
  if(!pin.getValue()){
   pin.setNumberFormat('@').setValue(String(1000000000+parseInt(Utilities.getUuid().slice(0,8),16)));
   cfg.getRange('B3').setValue('Serveur initialisé');
  }
  return json_(act_(q,r,p,pin,j));
 }catch(e){
  return json_({ok:false,erreur:String(e.message).startsWith('ODJ ')?e.message:'Base indisponible. Réessaye.'});
 }finally{
  if(lock.hasLock()){try{SpreadsheetApp.flush();}finally{lock.releaseLock();}}
 }
}

function act_(q,r,p,pin,j){
 const ms=rows_(r,3),ps=rows_(p,6),a=ms.find(x=>x[2]==='active');
 check_(a&&ms.filter(x=>x[2]==='active').length===1,'Réunion active à vérifier.');
 const meeting=([id,date,statut])=>({id,date,statut});
 const points=m=>ps.filter(x=>x[1]===m).map(([id,reunionId,titre,description,creation])=>({id,reunionId,titre,description,creation}));
 if(q.action==='lecture')return {
  ok:true,version:2,capabilities:{reportPoints:1,editPoints:1},
  reunion:meeting(a),points:points(a[0]),
  archives:ms.filter(m=>m[2]==='archive').map(m=>({...meeting(m),points:points(m[0])}))
 };
 const admin=()=>check_(typeof q.code==='string'&&q.code.length>=8&&q.code===pin.getDisplayValue(),'Code administrateur incorrect.');
 if(['mesPoints','ajouterPoint','modifierPoint','supprimerPoint','restaurerPoint'].includes(q.action)){
  check_(typeof q.secret==='string'&&/^[a-f0-9]{64}$/.test(q.secret),'Identifiant auteur absent.');
  const hash=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,q.secret)),i=ps.findIndex(x=>x[0]===q.id),item=ps[i];
  if(q.action==='mesPoints')return {ok:true,ids:ps.filter(x=>x[5]===hash).map(x=>x[0])};
  if(q.action==='supprimerPoint'){
   check_(item&&item[1]===a[0]&&item[5]===hash,'Suppression non autorisée.');
   p.deleteRow(i+2);return {ok:true};
  }
  let titre=q.titre,txt=q.description||'';
  if(q.action==='modifierPoint'){
   check_(item&&item[1]===a[0]&&item[5]===hash,'Modification non autorisée.');
   check_(q.reunionId===a[0],'Recharge la réunion.');
  }else if(q.action==='restaurerPoint'){
   admin();check_(item&&item[1]!==a[0],'Point archivé introuvable.');
   titre=item[2];txt=item[3];
  }else check_(q.reunionId===a[0],'Recharge la réunion.');
  check_(typeof titre==='string'&&titre.trim()&&titre.length<=500&&typeof txt==='string'&&txt.length<=40000,'Titre ou description invalide.');
  if(q.action==='modifierPoint'){
   // Update only the text: keep the ID, meeting, creation date and author.
   p.getRange(i+2,3,1,2).setNumberFormat('@').setValues([[titre,txt].map(literal_)]);
   return {ok:true,id:item[0]};
  }
  const id=Utilities.getUuid();
  append_(p,[id,a[0],titre,txt,Utilities.formatDate(new Date(),'Europe/Paris','dd/MM/yyyy HH:mm:ss'),hash]);
  return {ok:true,id};
 }
 admin();
 check_(typeof q.date==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(q.date)&&!isNaN(Date.parse(q.date))&&new Date(q.date).toISOString().slice(0,10)===q.date,'Date invalide.');
 if(q.action==='modifierDate'){
  r.getRange(ms.indexOf(a)+2,2).setNumberFormat('@').setValue(q.date);return {ok:true};
 }
 check_(q.action==='nouvelleReunion'&&a[0]===q.sourceReunionId,'Recharge la réunion.');
 const ids=q.reportIds;
 check_(Array.isArray(ids)&&new Set(ids).size===ids.length&&ids.every(id=>ps.some(x=>x[0]===id&&x[1]===a[0])),'Liste de reports invalide.');
 const id=Utilities.getUuid();
 j.setValue(JSON.stringify({id,source:a[0],date:q.date,ids}));
 SpreadsheetApp.flush();apply_(r,p,j);
 return {ok:true,id,reportes:ids};
}
