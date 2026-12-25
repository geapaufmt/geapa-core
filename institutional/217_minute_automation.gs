// Internal automatic archiving and deadline reminder executor for Board minutes.
// Never impersonates a director or creates fictional acknowledgments.
function f4MinuteAutomation_(){
 const C=f4Core_(),F=f4Firestore_(),N=C.need,G=f4InstitutionalGovernance_(),M=f4InstitutionalMinutes_();
 const CONTROL='institutionalMinuteAutomationControl/current',ACTOR='SYSTEM_MINUTE_AUTO_ARCHIVE';
 const clone=v=>F.decode(F.encode(v)),hash=v=>C.hash(F.encode(v));
 function control(get,o){
  const c=get(CONTROL),now=o.clock();
  N(c?.schemaVersion==='minute-automation-control-v1'&&c.enabled===true&&c.autoArchiveEnabled===true&&c.projectId===o.config.projectId&&c.executor===f4CommandExecutorId_()&&C.rev(c.revision)&&c.revision>0&&C.rev(c.epoch)&&c.epoch>0&&Number.isSafeInteger(c.startsAt)&&Number.isSafeInteger(c.expiresAt)&&c.startsAt<=now&&now<c.expiresAt,'ACCESS_REVOKED');
  const reminderHours=c.reminderHoursBefore===undefined?12:c.reminderHoursBefore;
  N(Number.isSafeInteger(reminderHours)&&reminderHours>=1&&reminderHours<=72,'SCHEMA_INVALID');
  return {...c,reminderHoursBefore:reminderHours};
 }
 function archiveKey(r){
  const m=r.minutes;
  return C.hash({kind:'MINUTE_AUTO_ARCHIVE',id:r.id,contentRevision:m.contentRevision,contentHash:m.submitted?.contentHash||''}).slice(0,32);
 }
 function reminderKey(r,personId){
  const m=r.minutes;
  return C.hash({kind:'MINUTE_ACK_REMINDER',id:r.id,contentRevision:m.contentRevision,contentHash:m.submitted?.contentHash||'',personId}).slice(0,32);
 }
 function failNoticeKey(r,code,personId){
  const m=r.minutes;
  return C.hash({kind:'MINUTE_AUTO_ARCHIVE_FAILED',id:r.id,contentRevision:m.contentRevision,contentHash:m.submitted?.contentHash||'',code,personId}).slice(0,32);
 }
 function governanceLive(g,c,o,now){
  return !!(g?.enabled===true&&f4ServiceAvailability_().live(g,now)&&g.minutesV1Enabled===true&&g.minutesAbsentAckAutoArchiveEnabled===true&&g.projectId===o.config.projectId&&g.executor===c.executor&&g.publicationEnabled===false&&g.formalApprovalEnabled===false&&g.appCheck?.mode==='REQUIRED');
 }
 function adminTargets(r){
  return [...new Set((r?.minutes?.composition?.people||[]).filter(p=>p.functions.some(f=>['PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey))).map(p=>p.personId))];
 }
 function hasFailureNotice(get,r){
  if(typeof f4MemberNotifications_!=='function')return false;
  const NMod=f4MemberNotifications_(),targets=adminTargets(r);
  for(const pid of targets){
   for(const code of ['COMPOSITION_CHANGED','CONTENT_VERSION_CONFLICT','SCOPE_TOO_LARGE']){
    if(get('memberNotifications/'+NMod.notificationIdFor(pid,failNoticeKey(r,code,pid))))return true;
   }
  }
  return false;
 }
 function hasPendingReminder(get,r,ev){
  if(typeof f4MemberNotifications_!=='function')return false;
  const NMod=f4MemberNotifications_();
  for(const abs of ev.absentRows.filter(b=>b.status!=='COMPLETED')){
   if(!get('memberNotifications/'+NMod.notificationIdFor(abs.personId,reminderKey(r,abs.personId))))return true;
  }
  return false;
 }
 function candidates(get,o){
  const c=control(get,o),g=get(G.CONTROL),now=o.clock();
  if(!governanceLive(g,c,o,now))return [];
  const v=G.state(get);
  const pdfOutbox=[],overdue=[],reminders=[],blocked=[];
  for(const r of v.records){
   if(!r?.minutes)continue;
   const m=r.minutes;
   if(m.state==='ARCHIVED'&&m.archive?.origin==='AUTOMATIC_DEADLINE_EXPIRED'&&m.archive?.operationId){
    const ob=get('minuteAutomaticDocumentOutbox/'+m.archive.operationId);
    if(ob?.state==='PENDING')pdfOutbox.push({id:r.id,dueAt:m.archive.at||0});
    continue;
   }
   if(m.state==='IN_REVIEW'&&m.ackDeadline&&!m.ackDeadline.suspendedAt&&!m.ackDeadline.completedEarlyAt){
    const ev=M.evaluate(r,now);
    if(!ev.allPresentSigned||ev.hasOpenCorrection||ev.allAbsentAcked)continue;
    if(now>=m.ackDeadline.dueAt){
     if(hasFailureNotice(get,r))blocked.push({id:r.id,dueAt:m.ackDeadline.dueAt});
     else overdue.push({id:r.id,dueAt:m.ackDeadline.dueAt});
    }else if(m.ackDeadline.dueAt<=now+c.reminderHoursBefore*3600000&&hasPendingReminder(get,r,ev)){
     reminders.push({id:r.id,dueAt:m.ackDeadline.dueAt});
    }
   }
  }
  const byDue=(a,b)=>a.dueAt-b.dueAt||a.id.localeCompare(b.id);
  pdfOutbox.sort(byDue);overdue.sort(byDue);reminders.sort(byDue);blocked.sort(byDue);
  return [...pdfOutbox,...overdue,...reminders,...blocked].map(x=>x.id).slice(0,40);
 }
 function archive(tx,o,id){
  N(C.id(id),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),c=control(get,o),g=get(G.CONTROL),now=o.clock();
  N(governanceLive(g,c,o,now),'ACCESS_REVOKED');
  const validUntil=Math.min(c.expiresAt,f4ServiceAvailability_().bound(g,now+60000));
  const v=G.state(get),r=v.records.find(x=>x.id===id);
  N(r?.minutes,'RESOURCE_NOT_FOUND');
  const m=r.minutes;
  if(m.state==='ARCHIVED'){
   if(m.archive?.origin==='AUTOMATIC_DEADLINE_EXPIRED'&&m.archive?.operationId){
    const prior=get('minuteAutomaticReceipts/'+m.archive.operationId);
    if(prior)return {...prior.result,replay:true};
   }
   return {state:'ALREADY_ARCHIVED',recordId:id};
  }
  if(m.state!=='IN_REVIEW'||!m.ackDeadline||m.ackDeadline.suspendedAt)return {state:'WAITING',recordId:id,reason:'STATE_OR_SUSPENDED'};
  const ev=M.evaluate(r,now);
  if(ev.hasOpenCorrection)return {state:'WAITING',recordId:id,reason:'CORRECTION_REQUESTED'};
  if(!ev.allPresentSigned)return {state:'WAITING',recordId:id,reason:'PRESENT_SIGNATURES_PENDING'};
  if(ev.allAbsentAcked)return {state:'COMPLETED_BY_MANIFESTATIONS',recordId:id};
  if(now<m.ackDeadline.dueAt)return {state:'WAITING',recordId:id,dueAt:m.ackDeadline.dueAt};

  // Validate deterministic idempotency receipt before any side effects.
  const operationId=archiveKey(r),rp='minuteAutomaticReceipts/'+operationId,prior=get(rp);
  if(prior){N(prior.recordId===id&&prior.state==='COMPLETED','OPERATION_CONFLICT');return {...prior.result,replay:true};}

  // Revalidate live material composition and integrity inside the committing transaction.
  const currentComp=M.composition(get,o.config,m.boardId,r.meetingDate);
  N(M.compositionMatches(m.composition,currentComp),'COMPOSITION_CHANGED');
  N(m.submitted?.contentHash&&m.submitted.contentHash===m.ackDeadline.contentHash&&m.contentRevision===m.ackDeadline.contentRevision,'CONTENT_VERSION_CONFLICT');

  const next=clone(r);
  next.minutes.state='ARCHIVED';
  next.minutes.archive={
   at:now,
   personId:ACTOR,
   origin:'AUTOMATIC_DEADLINE_EXPIRED',
   contentRevision:m.contentRevision,
   contentHash:m.submitted.contentHash,
   operationId,
   confirmationKind:'INTERNAL_ELECTRONIC_NOT_ICP_BRASIL',
   approvalMeaning:'MINUTE_TEXT_ONLY_NOT_DECISION_VOTE',
   deadlineApplied:clone(m.ackDeadline),
   unacknowledgedAbsent:ev.unackedAbsent
  };
  next.revision=r.revision+1;
  next.updatedAt=now;
  next.actorPersonId=ACTOR;
  next.operationId=operationId;

  if(next.minutes.fullText){
   N(typeof o.renderDocument==='function','CONFIG_CAPABILITY_DISABLED');
   const d=o.renderDocument(next,g.minutesPdfStorage===true);
   N(d.renderer===next.minutes.documentLayoutVersion&&d.sourceHash===next.minutes.archive.contentHash&&/^[a-f0-9]{64}$/.test(d.sha256)&&Number.isSafeInteger(d.size)&&d.size>0&&d.size<=4194304,'SCHEMA_INVALID');
   next.minutes.archive.document=d;
  }

  const hp='institutionalGovernanceHistory/current',history=get(hp)||{schemaVersion:'institutional-governance-history-v1',events:[]};
  N(Array.isArray(history.events)&&history.events.length<500,'SCOPE_TOO_LARGE');
  const event={operationId,recordId:id,actorPersonId:ACTOR,revision:next.revision,action:'MINUTE_AUTO_ARCHIVE',reason:'Arquivamento automático após vencimento do prazo operacional de ciência dos ausentes',at:now};
  const result={state:'COMPLETED',operationId,recordId:id,recordRevision:next.revision,contentRevision:m.contentRevision,minuteState:'ARCHIVED',origin:'AUTOMATIC_DEADLINE_EXPIRED',unacknowledgedAbsentCount:ev.unackedAbsent.length};
  const receipt={schemaVersion:'minute-automatic-receipt-v1',state:'COMPLETED',recordId:id,contentRevision:m.contentRevision,contentHash:m.submitted.contentHash,operationId,actorKind:'CANONICAL_SYSTEM_CONSEQUENCE',executor:c.executor,projectId:c.projectId,epoch:c.epoch,at:now,result};
  for(const path of ['commandExecutorOwners/'+operationId,'minuteAutomaticAudit/'+operationId])N(!get(path),'OPERATION_CONFLICT');

  const notifWrites=[];
  if(typeof f4MemberNotifications_==='function'){
   const NMod=f4MemberNotifications_(),overlay=new Map(),touched=new Map();
   const track=arr=>{for(const w of arr)touched.set(w.path,w);};
   const missedNames=ev.unackedAbsent.map(u=>u.name).join(', ');
   const priorRefs=Array.isArray(r.minutes.notificationRefs)?r.minutes.notificationRefs:[];
   for(const p of m.composition.people){
    const targetIds=priorRefs.filter(x=>x.personId===p.personId).map(x=>x.id);
    targetIds.push(NMod.notificationIdFor(p.personId,reminderKey(r,p.personId)));
    track(NMod.resolveByIds(get,overlay,p.personId,targetIds,now));
    const notifOp=C.hash({kind:'MINUTE_AUTO_ARCHIVED_NOTIF',operationId,personId:p.personId}).slice(0,32);
    track(NMod.emitWithOverlay(get,overlay,{personId:p.personId,operationId:notifOp,event:'MINUTE_AUTO_ARCHIVED',body:`A ata ${m.number} (versão ${m.contentRevision}) foi arquivada automaticamente após o vencimento do prazo de ${m.ackDeadline.hours}h.${missedNames?' Ciências não registradas no prazo: '+missedNames+'.':''}`,targetRoute:'/admin/gestao-institucional/governance',category:'GOVERNANCA',metadata:{minuteId:id,minuteNumber:m.number,contentRevision:m.contentRevision}},now));
   }
   next.minutes.notificationRefs=[];
   notifWrites.push(...touched.values());
  }

  const technicalWrites=[
   {path:rp,kind:'set',data:receipt},
   {path:'commandExecutorOwners/'+operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'MINUTE_AUTOMATIC_ARCHIVE',commandType:'minute.auto.archive',activityId:G.PATH,operationId,ownerUid:ACTOR,digest:hash(receipt),executor:c.executor,epoch:c.epoch,createdAt:F.Timestamp.fromMillis(now)}},
   {path:'minuteAutomaticAudit/'+operationId,kind:'set',data:{...receipt,before:r,after:next,authorizationRevision:c.revision}},
   ...notifWrites
  ];
  if(next.minutes.archive.document&&g.minutesPdfStorage===true){
   const op='minuteAutomaticDocumentOutbox/'+operationId;
   N(!get(op),'OPERATION_CONFLICT');
   technicalWrites.push({path:op,kind:'set',data:{schemaVersion:'minute-automatic-document-v1',revision:1,state:'PENDING',operationId,recordId:id,recordRevision:next.revision,descriptor:next.minutes.archive.document,createdAt:now}});
  }
  const plan={kind:'INSTITUTIONAL_GOVERNANCE',aggregateId:'current',sourceWrites:[{path:G.PATH,kind:'set',data:{...v,revision:v.revision+1,records:v.records.map(x=>x.id===id?next:x)}},{path:hp,kind:'set',data:{...history,events:[...history.events,event]}}],headWrites:[],claimWrites:[],projectionWrites:[],technicalWrites,deletes:[]};
  const P=f4TransactionPlans_(),finished=P.finalize(tx,plan,result,now,validUntil);
  N(typeof o.sealAutomaticPlan==='function','RECONCILIATION_REQUIRED');
  o.sealAutomaticPlan(finished);
  return P.applyMutationPlan(tx,finished,now);
 }
 function remind(tx,o,id){
  N(C.id(id),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),c=control(get,o),g=get(G.CONTROL),now=o.clock();
  N(governanceLive(g,c,o,now),'ACCESS_REVOKED');
  const validUntil=Math.min(c.expiresAt,f4ServiceAvailability_().bound(g,now+60000));
  const v=G.state(get),r=v.records.find(x=>x.id===id);
  if(!r?.minutes||r.minutes.state!=='IN_REVIEW'||!r.minutes.ackDeadline||r.minutes.ackDeadline.suspendedAt||r.minutes.ackDeadline.completedEarlyAt)return {state:'NONE',recordId:id};
  const m=r.minutes,dl=m.ackDeadline;
  if(now>=dl.dueAt||dl.dueAt-now>c.reminderHoursBefore*3600000)return {state:'NOT_DUE',recordId:id};
  const ev=M.evaluate(r,now);
  if(!ev.allPresentSigned||ev.hasOpenCorrection||ev.allAbsentAcked)return {state:'NOT_APPLICABLE',recordId:id};
  if(typeof f4MemberNotifications_!=='function')return {state:'NONE',recordId:id};
  const NMod=f4MemberNotifications_(),overlay=new Map(),notifWrites=[];
  const dueStr=new Date(dl.dueAt-4*3600000).toISOString().slice(0,16).replace('T',' ')+' (Cuiabá)';
  for(const abs of ev.absentRows.filter(b=>b.status!=='COMPLETED')){
   const opId=reminderKey(r,abs.personId);
   notifWrites.push(...NMod.emitWithOverlay(get,overlay,{personId:abs.personId,operationId:opId,event:'MINUTE_ACK_DEADLINE_APPROACHING',body:`O prazo para registrar sua ciência na ata ${m.number} (versão ${m.contentRevision}) vence em ${dueStr}.`,targetRoute:'/admin/gestao-institucional/governance',category:'GOVERNANCA',metadata:{minuteId:id,minuteNumber:m.number,contentRevision:m.contentRevision,pendingKind:'ACK',pendingKey:id+':v'+m.contentRevision+':ACK',dueAt:dl.dueAt}},now));
  }
  if(!notifWrites.length)return {state:'ALREADY_SENT',recordId:id};
  const result={state:'REMINDED',recordId:id,writes:notifWrites.length};
  const plan={kind:'INSTITUTIONAL_GOVERNANCE',aggregateId:'current',sourceWrites:[],headWrites:[],claimWrites:[],projectionWrites:[],technicalWrites:notifWrites,deletes:[]};
  const P=f4TransactionPlans_(),finished=P.finalize(tx,plan,result,now,validUntil);
  o.sealAutomaticPlan(finished);
  return P.applyMutationPlan(tx,finished,now);
 }
 function notifyFailure(tx,o,id,code){
  N(C.id(id),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),c=control(get,o),g=get(G.CONTROL),now=o.clock(),safeCode=/^[A-Z0-9_]{3,80}$/.test(String(code||''))?String(code):'INTERNAL_ERROR';
  N(governanceLive(g,c,o,now),'ACCESS_REVOKED');
  const validUntil=Math.min(c.expiresAt,f4ServiceAvailability_().bound(g,now+60000));
  const v=G.state(get),r=v.records.find(x=>x.id===id);
  if(!r?.minutes||typeof f4MemberNotifications_!=='function')return {state:'NONE'};
  const m=r.minutes,NMod=f4MemberNotifications_(),overlay=new Map(),notifWrites=[];
  const targets=adminTargets(r);
  for(const pid of targets){
   const opId=failNoticeKey(r,safeCode,pid);
   notifWrites.push(...NMod.emitWithOverlay(get,overlay,{personId:pid,operationId:opId,event:'MINUTE_AUTO_ARCHIVE_FAILED',body:`O arquivamento automático da ata ${m.number} (versão ${m.contentRevision}) foi bloqueado (${safeCode}). Verifique a composição e as pendências.`,targetRoute:'/admin/gestao-institucional/governance',category:'GOVERNANCA',metadata:{minuteId:id,minuteNumber:m.number,contentRevision:m.contentRevision}},now));
  }
  if(!notifWrites.length)return {state:'ALREADY_SENT'};
  const result={state:'NOTIFIED',recordId:id,code:safeCode};
  const plan={kind:'INSTITUTIONAL_GOVERNANCE',aggregateId:'current',sourceWrites:[],headWrites:[],claimWrites:[],projectionWrites:[],technicalWrites:notifWrites,deletes:[]};
  const P=f4TransactionPlans_(),finished=P.finalize(tx,plan,result,now,validUntil);
  o.sealAutomaticPlan(finished);
  return P.applyMutationPlan(tx,finished,now);
 }
 function document(tx,o,operationId,proof){
  N(C.op(operationId),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),c=control(get,o),g=get(G.CONTROL),now=o.clock(),path='minuteAutomaticDocumentOutbox/'+operationId,j=get(path);
  N(governanceLive(g,c,o,now),'ACCESS_REVOKED');
  if(!j)return {state:'NONE'};
  const a=get('minuteAutomaticAudit/'+operationId),r=get('minuteAutomaticReceipts/'+operationId);
  N(j.schemaVersion==='minute-automatic-document-v1'&&j.operationId===operationId&&['PENDING','COMPLETED'].includes(j.state)&&r?.state==='COMPLETED'&&r.executor===c.executor&&r.projectId===c.projectId&&a?.after?.id===j.recordId&&a.after.revision===j.recordRevision&&hash(a.after.minutes.archive.document)===hash(j.descriptor)&&a.operationId===operationId,'RECONCILIATION_REQUIRED');
  if(!proof)return {state:j.state,record:a.after,descriptor:j.descriptor};
  C.exact(proof,['sha256','versionId']);N(proof.sha256===j.descriptor.sha256&&typeof proof.versionId==='string'&&/^[0-9]+$/.test(proof.versionId),'RECONCILIATION_REQUIRED');
  if(j.state==='COMPLETED'){N(j.versionId===proof.versionId,'RECONCILIATION_REQUIRED');return {state:'COMPLETED'};}
  const result={state:'COMPLETED'},plan={kind:'INSTITUTIONAL_GOVERNANCE',aggregateId:'current',sourceWrites:[],headWrites:[],claimWrites:[],projectionWrites:[],technicalWrites:[{path,kind:'set',data:{...j,revision:j.revision+1,state:'COMPLETED',versionId:proof.versionId,deliveredAt:now}}],deletes:[]},P=f4TransactionPlans_(),finished=P.finalize(tx,plan,result,now,Math.min(c.expiresAt,f4ServiceAvailability_().bound(g,now+60000)));
  o.sealAutomaticPlan(finished);return P.applyMutationPlan(tx,finished,now);
 }
 return {CONTROL,ACTOR,control,archiveKey,candidates,archive,remind,notifyFailure,document};
}
