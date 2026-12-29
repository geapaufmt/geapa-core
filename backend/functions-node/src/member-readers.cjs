'use strict';
// Transport and derived-write limits only; private DTOs and policies remain Core.
const routes=Object.freeze(['/admin/frequencia-rh/providencias','/admin/pessoas','/admin/pessoas/detalhe','/admin/pessoas/rga','/admin/pessoas/historico-minimo','/admin/pessoas/dados-cadastrais','/members/own','/members/operational-context','/meu-vinculo/acompanhamento','/meu-perfil/correcoes','/admin/correcoes-cadastrais','/admin/correcoes-cadastrais/detalhe','/admin/membros','/admin/ingressos-membros','/admin/ingressos-membros/catalogos','/admin/ingressos-membros/cursos','/meu-vinculo/opcoes','/meu-vinculo/solicitacoes','/admin/solicitacoes-vinculo','/admin/solicitacoes-vinculo/detalhe','/meu-vinculo/notificacoes','/meu-vinculo/notificacoes/leitura']);
const projections={'/members/own':'self','/members/operational-context':'members_context','/admin/ingressos-membros/catalogos':'members_catalog','/meu-vinculo/opcoes':'members_self','/meu-vinculo/solicitacoes':'members_self'};
// Validate the exact receipt transitions against documents read by the same transaction.
function validateNotificationWrites(s,params,uid){
 const {fail}=require('./environment.cjs'),{decode}=require('./firestore.cjs'),{isDeepStrictEqual:equal}=require('node:util');
 const need=ok=>{if(!ok)fail('PILOT_WRITE_DENIED');};
 if(!s.writes.length)return;
 const before=path=>{const encoded=s.cache.get(path)?.encoded;need(encoded);return decode(encoded);};
 const binding=before('memberAuthBindings/'+uid),person=binding.idPessoa;
 need(binding.active===true&&binding.uid===uid&&s.writes.length<=151);
 if(params.action==='ACKNOWLEDGE_NORM'){
  const notice=before('institutionalNormNotices/'+params.noticeId);
  need(notice.schemaVersion==='institutional-norm-notice-v1'&&notice.active===true&&notice.requiresAcknowledgment===true&&s.writes.length===1);
  const w=s.writes[0];
  need(w.mode==='set'&&/^institutionalNormAcknowledgments\/[a-f0-9]{32}$/.test(w.path));
  const d=decode(w.data);
  need(d.schemaVersion==='institutional-norm-acknowledgment-v1'&&d.noticeId===notice.id&&d.instrumentId===notice.instrumentId&&d.versionId===notice.versionId&&d.personId===person&&d.actorUid===uid&&Number.isSafeInteger(d.at)&&d.meaning==='ACKNOWLEDGMENT_NOT_APPROVAL_OR_WAIVER'&&w.path==='institutionalNormAcknowledgments/'+d.id);
  return;
 }
 const path='memberNotificationIndexes/'+person,oldRaw=s.cache.get(path)?.encoded?decode(s.cache.get(path).encoded):null;
 const all=params.action==='MARK_ALL_READ';
 const isInstReadPath=p=>/^institutionalEnrollmentNoticeReads\/[a-f0-9]{32}$/.test(p);
 const instWrites=s.writes.filter(w=>isInstReadPath(w.path));
 const personalWrites=s.writes.filter(w=>!isInstReadPath(w.path));
 need(instWrites.length<=50&&personalWrites.length<=101);
 for(const w of instWrites){
  need(w.mode==='set');
  const d=decode(w.data);
  need(d.schemaVersion==='institutional-enrollment-notice-read-v1'&&w.path==='institutionalEnrollmentNoticeReads/'+d.id&&/^[a-f0-9]{32}$/.test(d.id)&&/^[a-f0-9]{32}$/.test(d.noticeId)&&d.personId===person&&d.actorUid===uid&&Number.isSafeInteger(d.at));
  const notice=before('institutionalEnrollmentNotices/'+d.noticeId);
  need(notice.schemaVersion==='institutional-enrollment-notice-v1'&&notice.active===true&&notice.id===d.noticeId);
  if(!all)need(params.action==='MARK_READ'&&d.noticeId===params.notificationId);
 }
 if(!all&&instWrites.length>0){
  need(personalWrites.length===0&&instWrites.length===1);
  return;
 }
 if(all&&personalWrites.length===0){
  need(instWrites.length>0);
  return;
 }
 const old=oldRaw||before(path);
 need(old.personId===person&&old.id===person&&old.notificationIds.length<=100);
 const rows=old.notificationIds.map(id=>before('memberNotifications/'+id));
 need(rows.every((row,i)=>row.id===old.notificationIds[i]&&row.personId===person));
 need(all||params.action==='MARK_READ'&&old.notificationIds.includes(params.notificationId));
 const pending=rows.filter(row=>!row.read),selected=pending.filter(row=>all||row.id===params.notificationId);
 const writes=new Map(personalWrites.map(w=>[w.path,w]));
 const after=path=>{const w=writes.get(path);need(w?.mode==='set');return decode(w.data);};
 need(writes.size===selected.length+1&&writes.size===personalWrites.length);
 const ix=after(path),now=ix.updatedAt;
 need(Number.isSafeInteger(now)&&equal(ix,{...old,revision:old.revision+1,updatedAt:now,unreadCount:pending.length-selected.length}));
 for(const row of selected)need(equal(after('memberNotifications/'+row.id),{...row,revision:row.revision+1,read:true,readAt:now}));
}
function validateWrites(s,request,uid){
 const {fail}=require('./environment.cjs'),{decode}=require('./firestore.cjs');
 if(request.route==='/meu-vinculo/notificacoes/leitura')return validateNotificationWrites(s,request.params,uid);
 if(request.route==='/admin/pessoas/historico-minimo'){
  if(s.writes.length!==2)fail('PILOT_WRITE_DENIED');
  let seenAudit=false,seenCounter=false;
  for(const w of s.writes){
   if(w.mode!=='set'||Buffer.byteLength(JSON.stringify(w.data))>=65536)fail('PILOT_WRITE_DENIED');
   const d=decode(w.data);
   if(/^memberAudit\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-historical-directory-read-v1'&&d.actorUid===uid&&d.purpose===request.params?.purpose&&d.result==='ALLOWED'&&!seenAudit){seenAudit=true;continue;}
   if(/^memberCadastralReadCounters\/PCR_[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-cadastral-read-counter-v1'&&d.uid===uid&&!seenCounter){seenCounter=true;continue;}
   fail('PILOT_WRITE_DENIED');
  }
  if(!seenAudit||!seenCounter)fail('PILOT_WRITE_DENIED');
  return;
 }
 if(request.route==='/admin/pessoas/rga'){
  if(s.writes.length!==2)fail('PILOT_WRITE_DENIED');
  let seenAudit=false,seenCounter=false;
  for(const w of s.writes){
   if(w.mode!=='set'||Buffer.byteLength(JSON.stringify(w.data))>=65536)fail('PILOT_WRITE_DENIED');
   const d=decode(w.data);
   if(/^memberAudit\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-rga-read-v1'&&d.actorUid===uid&&d.targetPersonId===request.params?.personId&&d.purpose===request.params?.purpose&&d.result==='ALLOWED'&&!seenAudit){seenAudit=true;continue;}
   if(/^memberCadastralReadCounters\/PCR_[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-cadastral-read-counter-v1'&&d.uid===uid&&!seenCounter){seenCounter=true;continue;}
   fail('PILOT_WRITE_DENIED');
  }
  if(!seenAudit||!seenCounter)fail('PILOT_WRITE_DENIED');
  return;
 }
 if(request.route==='/admin/pessoas/dados-cadastrais'){
  if(s.writes.length!==2)fail('PILOT_WRITE_DENIED');
  let seenAudit=false,seenCounter=false;
  for(const w of s.writes){
   if(w.mode!=='set'||Buffer.byteLength(JSON.stringify(w.data))>=65536)fail('PILOT_WRITE_DENIED');
   const d=decode(w.data);
   if(/^memberAudit\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-cadastral-read-v1'&&d.actorUid===uid&&d.targetPersonId===request.params?.personId&&d.revealCpf===(request.params?.revealCpf===true)&&d.result==='ALLOWED'&&!seenAudit){seenAudit=true;continue;}
   if(/^memberCadastralReadCounters\/PCR_[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-cadastral-read-counter-v1'&&d.uid===uid&&!seenCounter){seenCounter=true;continue;}
   fail('PILOT_WRITE_DENIED');
  }
  if(!seenAudit||!seenCounter)fail('PILOT_WRITE_DENIED');
  return;
 }
 if(request.route==='/admin/correcoes-cadastrais/detalhe'&&request.params?.revelarDados===true){
  if(s.writes.length<1||s.writes.length>2)fail('PILOT_WRITE_DENIED');
  let seenAudit=false,seenCounter=false;
  for(const w of s.writes){
   if(w.mode!=='set'||Buffer.byteLength(JSON.stringify(w.data))>=65536)fail('PILOT_WRITE_DENIED');
   const d=decode(w.data);
   if(/^memberAudit\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-profile-correction-read-v1'&&d.actorUid===uid&&d.requestId===request.params.idSolicitacao&&!seenAudit){seenAudit=true;continue;}
   if(/^memberCadastralReadCounters\/PCR_[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-cadastral-read-counter-v1'&&d.uid===uid&&!seenCounter){seenCounter=true;continue;}
   fail('PILOT_WRITE_DENIED');
  }
  if(!seenAudit)fail('PILOT_WRITE_DENIED');
  return;
 }
 if(s.writes.length>1)fail('PILOT_WRITE_DENIED');
 for(const w of s.writes){const d=decode(w.data),id=projections[request.route];
  if(w.mode!=='set'||Buffer.byteLength(JSON.stringify(w.data))>=700000)fail('PILOT_WRITE_DENIED');
  if(id&&w.path==='portalReaderViews/'+uid+'/items/'+id&&d.schemaVersion==='portal-reader-view-v1'&&d.viewId===id&&d.basis?.ownerUid===uid)continue;
  fail('PILOT_WRITE_DENIED');
 }
}
module.exports={routes,projections,validateWrites};
