// Minute lifecycle; documentary text approval is never a vote or an executed decision.
function f4InstitutionalMinutes_(){
 const C=f4Core_(),F=f4Firestore_(),N=C.need,copy=v=>F.decode(F.encode(v)),hash=v=>C.hash(F.encode(v));
 const actions=['SUBMIT','REQUEST_CORRECTION','APPROVE_SIGN','ACKNOWLEDGE','OBSERVE','ARCHIVE'];
 const optionalReasonActions=['SUBMIT','APPROVE_SIGN','ACKNOWLEDGE','ARCHIVE'];
 const caps={EDIT:'INSTITUTIONAL_MINUTES_EDIT',SUBMIT:'INSTITUTIONAL_MINUTES_EDIT',REQUEST_CORRECTION:'INSTITUTIONAL_MINUTES_MANIFEST',APPROVE_SIGN:'INSTITUTIONAL_MINUTES_MANIFEST',ACKNOWLEDGE:'INSTITUTIONAL_MINUTES_MANIFEST',OBSERVE:'INSTITUTIONAL_MINUTES_MANIFEST',ARCHIVE:'INSTITUTIONAL_MINUTES_ARCHIVE'};
 const text=(v,max,min=1)=>typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);
 function enabled(c,action){N(c.minutesV1Enabled===true&&Array.isArray(c.minutesActions)&&c.minutesActions.includes(action),'PILOT_DISABLED');}
 function composition(get,config,boardId,date){
  N(C.id(boardId),'COMMAND_PAYLOAD_INVALID');const at=C.civilStart(date)+12*3600000,board=get('memberGovernanceBoards/'+boardId);N(board&&C.civilStart(board.startDate)<=at&&at<C.civilStart(C.nextDay(board.endDate)),'MEETING_OUTSIDE_BOARD');
  const db=F.connect(config),rows=[];let cursor;
  for(let page=0;page<5;page++){const part=db.query({collection:'memberFunctions',filters:[{field:'idDiretoria',op:'EQUAL',value:boardId}],limit:20,order:[{field:'__name__',direction:'ASCENDING'}],...(cursor?{cursor:[cursor]}:{})});rows.push(...part.map(r=>r.data));if(part.length<20)break;N(page<4,'SCOPE_TOO_LARGE');cursor=new F.DocumentReference('projects/'+config.projectId+'/databases/(default)/documents/'+(f4DevBoundary_().root?f4DevBoundary_().root+'/':'')+part.at(-1).path);}
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS')),repo=f4MemberRepository_(authority),people=[];
  f4GovernancePrefetchPeople_(get,config,[...new Set(rows.map(f=>f.idPessoa))]);
  for(const id of [...new Set(rows.map(f=>f.idPessoa))].sort()){const loaded=repo.load(get,id),d=f4MemberModel_(true,authority).derive(loaded.docs,id,loaded.reg.revision,at),person=loaded.docs['memberIdentities/'+id];if(person.technicalAccount)continue;const functions=d.currentDirectors.filter(f=>f.idDiretoria===boardId);if(functions.length)people.push({personId:id,name:person.displayName,personRevision:loaded.reg.revision,functions:functions.map(f=>({id:f.idVigencia,roleKey:f.roleKey,scopeKey:f.scopeKey,revision:f.revision}))});}
  N(people.length>0&&people.length<=20,'BOARD_COMPOSITION_UNAVAILABLE');return {boardId,boardName:board.name,boardRevision:board.revision,date,people};
 }
 function compositionMaterial(comp){
  if(!comp||typeof comp!=='object')return null;
  const people=[...(comp.people||[])].map(p=>({
   personId:p.personId,
   functions:[...(p.functions||[])].map(f=>({id:f.id,roleKey:f.roleKey,scopeKey:f.scopeKey})).sort((a,b)=>String(a.id||'').localeCompare(String(b.id||''))||String(a.roleKey||'').localeCompare(String(b.roleKey||''))||String(a.scopeKey||'').localeCompare(String(b.scopeKey||'')))
  })).sort((a,b)=>String(a.personId||'').localeCompare(String(b.personId||'')));
  return {boardId:comp.boardId,date:comp.date,people};
 }
 function compositionMatches(saved,current){
  return !!(saved&&current&&hash(compositionMaterial(saved))===hash(compositionMaterial(current)));
 }
 function resolveAssignedMinuteGrant(get,actor,recordId,now,operationId=null){
  if(!actor||!recordId||!/^GOV_[a-f0-9]{32}$/.test(recordId))return null;
  const pid=actor.binding?.idPessoa;
  if(!pid)return null;
  const idx=get('memberExplicitGrantIndexes/'+pid);
  if(!idx||!Array.isArray(idx.grantIds)||idx.grantIds.length===0)return null;
  const targetRes='institutionalGovernanceMinutes/'+recordId;
  const G=f4MemberGrantDelegationInterface_();
  let lastReason=null;
  for(const gid of idx.grantIds){
   const g=get('memberExplicitGrants/'+gid);
   if(!g||g.schemaVersion!==G.SCHEMA_V14)continue;
   if(!Array.isArray(g.capabilities)||!g.capabilities.includes('INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'))continue;
   const resList=g.targets?.allowedResources||[];
   if(!resList.includes(targetRes))continue;
   if(!g.active||g.revokedAt!==null){lastReason='GRANT_REVOKED';continue;}
   if(g.suspended===true){lastReason='GRANT_SUSPENDED';continue;}
   if(g.granteeUid!==actor.binding.uid||g.granteePersonId!==pid||g.granteeBindingVersion!==actor.binding.bindingVersion||g.granteeSubjectEpoch!==actor.subject.authzEpoch){lastReason='GRANT_REVOKED';continue;}
   let ev;
   try{ev=G.evaluateEffectiveDelegation(get,g,now,{capability:'INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED',resource:targetRes,action:'EDIT_DRAFT',operationId,requireServerIdentity:true});}
   catch(e){lastReason=e.code||'AUTHORIZATION_DENIED';continue;}
   if(ev.authorized===true)return {grant:g,eval:ev,recordId};
   lastReason=ev.reason||'AUTHORIZATION_DENIED';
  }
  if(lastReason){const err=new Error(lastReason);err.code=lastReason;throw err;}
  return null;
 }
 function scope(auth,boardId){N(auth.actor.derived.currentDirectors.some(f=>f.idDiretoria===boardId),'AUTHORIZATION_DENIED');}
 function accessible(auth,r){return !!r.minutes&&auth.actor.derived.currentDirectors.some(f=>f.idDiretoria===r.minutes.boardId)&&(r.minutes.access==='BOARD'||r.minutes.composition.people.some(p=>p.personId===auth.actor.actor.h.id));}
 function validate(get,o,input,old,auth,c){
  enabled(c,old?'EDIT':'CREATE');const m=input.minutes;C.exact(m,['number','meetingType','boardId','startTime','endTime','location','modality','agenda','decisions','outcomes','attendance','access','rectifiesId',...(Object.hasOwn(m,'fullText')?['fullText','documentLayoutVersion','images']:[])]);
  const isDelegated=Boolean(auth.delegatedMinuteGrant);
  if(isDelegated){
   N(old&&old.minutes&&old.id===auth.delegatedMinuteGrant.recordId,'MINUTE_NOT_ASSIGNED');
   N(old.minutes.access==='BOARD'&&m.access==='BOARD','MINUTE_RESTRICTED_FOR_ADVISOR');
   N(input.submitAfterSave!==true,'AUTHORIZATION_DENIED');
   N(['DRAFT','CORRECTIONS_REQUESTED'].includes(old.minutes.state),'MINUTE_STATE_INVALID');
   N(old.minutes.boardId===auth.delegatedMinuteGrant.grant.boardId,'MINUTE_NOT_ASSIGNED');
  }
  if(c.minutesNarrativeRequired||Object.hasOwn(m,'fullText')){
   N(text(m.fullText,40000,30)&&m.documentLayoutVersion==='GEAPA_MINUTE_PDF_1'&&Array.isArray(m.images)&&m.images.length<=2,'COMMAND_PAYLOAD_INVALID');
   for(const im of m.images){C.exact(im,['mime','base64','sha256','caption']);N(['image/jpeg','image/png'].includes(im.mime)&&text(im.caption,500,3)&&typeof im.base64==='string'&&im.base64.length<=90000&&/^[A-Za-z0-9+/]+={0,2}$/.test(im.base64)&&/^[a-f0-9]{64}$/.test(im.sha256),'COMMAND_PAYLOAD_INVALID');const bytes=Utilities.base64Decode(im.base64);N(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,bytes).map(x=>((x+256)%256).toString(16).padStart(2,'0')).join('')===im.sha256,'COMMAND_PAYLOAD_INVALID');}
  }
  N(input.meetingDate&&C.civilStart(input.meetingDate)<=o.clock()&&text(m.number,64)&&text(m.meetingType,100)&&text(m.location,300)&&['PRESENTIAL','REMOTE','HYBRID'].includes(m.modality)&&['BOARD','COMPOSITION'].includes(m.access),'COMMAND_PAYLOAD_INVALID');
  N(/^\d{2}:\d{2}$/.test(m.startTime)&&/^\d{2}:\d{2}$/.test(m.endTime)&&m.startTime<'24:00'&&m.endTime<'24:00'&&m.startTime.slice(3)<'60'&&m.endTime.slice(3)<'60'&&m.endTime>m.startTime,'MEETING_TIME_INVALID');
  N(text(m.agenda,8000)&&text(m.decisions,8000)&&text(m.outcomes,8000),'COMMAND_PAYLOAD_INVALID');
  if(!isDelegated)scope(auth,m.boardId);
  if(old)N((isDelegated||accessible(auth,old))&&old.minutes.state!=='ARCHIVED'&&m.boardId===old.minutes.boardId&&m.rectifiesId===old.minutes.rectifiesId,'MINUTE_IMMUTABLE');
  const comp=composition(get,o.config,m.boardId,input.meetingDate);N(Array.isArray(m.attendance)&&m.attendance.length===comp.people.length&&new Set(m.attendance.map(p=>p.personId)).size===m.attendance.length,'COMPOSITION_MISMATCH');
  for(const p of m.attendance){C.exact(p,['personId','presence']);N(comp.people.some(x=>x.personId===p.personId)&&['PRESENT','ABSENT'].includes(p.presence),'COMPOSITION_MISMATCH');}
  N(m.rectifiesId===null||/^GOV_[a-f0-9]{32}$/.test(m.rectifiesId),'COMMAND_PAYLOAD_INVALID');if(m.rectifiesId){const origin=f4InstitutionalGovernance_().state(get).records.find(r=>r.id===m.rectifiesId);N(origin?.minutes?.state==='ARCHIVED'&&accessible(auth,origin),'RECTIFICATION_SOURCE_INVALID');}
  return {...copy(m),state:'DRAFT',contentRevision:(old?.minutes?.contentRevision||0)+1,composition:comp,writerPersonId:old?.minutes?.writerPersonId||auth.actor.actor.h.id,manifestations:[],submitted:null,ackDeadline:null,archive:null};
 }
 function validateCatalogDecision(get,dec,isDelegated,access){
  N(!isDelegated,'AUTHORIZATION_DENIED');
  N(access==='BOARD','COMMAND_PAYLOAD_INVALID');
  N(dec&&typeof dec==='object'&&!Array.isArray(dec),'COMMAND_PAYLOAD_INVALID');
  N(dec.schemaVersion==='catalog-collegial-decision-v1'&&['CATALOG_ENACT','CATALOG_ROLLBACK'].includes(dec.action)&&['AGENDA_ONLY','REJECTED','APPROVED'].includes(dec.outcome),'COMMAND_PAYLOAD_INVALID');
  const Cat=f4RoleCompetencyCatalog_();
  const toMs=v=>v&&typeof v.toMillis==='function'?v.toMillis():v;
  if(dec.action==='CATALOG_ENACT'){
   C.exact(dec,['schemaVersion','action','outcome','proposalId','proposalRevision','sourceVersionId','targetVersionId','approvedContentHash','effectiveFrom','expiresAt']);
   N(C.id(dec.proposalId)&&C.rev(dec.proposalRevision)&&dec.proposalRevision>0&&C.id(dec.sourceVersionId)&&C.id(dec.targetVersionId)&&/^[a-f0-9]{64}$/.test(dec.approvedContentHash)&&/^\d{4}-\d{2}-\d{2}$/.test(dec.effectiveFrom)&&Number.isSafeInteger(dec.expiresAt),'COMMAND_PAYLOAD_INVALID');
   const prop=get('institutionalRoleCompetencyCatalogProposals/'+dec.proposalId);
   N(prop&&prop.status==='PROPOSED'&&prop.revision===dec.proposalRevision&&prop.sourceVersionId===dec.sourceVersionId&&prop.targetVersionId===dec.targetVersionId&&prop.effectiveFrom===dec.effectiveFrom,'PROCEDURE_NOT_APPROVED');
   const expMs=toMs(prop.expiresAt);
   N(expMs===dec.expiresAt,'PROCEDURE_NOT_APPROVED');
   const hashOk=Cat.computeCatalogApprovalHash(prop.proposedRoles,prop.effectiveFrom,expMs);
   N(dec.approvedContentHash===hashOk,'PROCEDURE_NOT_APPROVED');
  }else{
   C.exact(dec,['schemaVersion','action','outcome','sourceVersionId','rollbackToVersionId','targetVersionId','approvedContentHash']);
   N(C.id(dec.sourceVersionId)&&C.id(dec.rollbackToVersionId)&&dec.sourceVersionId!==dec.rollbackToVersionId&&C.id(dec.targetVersionId)&&/^[a-f0-9]{64}$/.test(dec.approvedContentHash),'COMMAND_PAYLOAD_INVALID');
   const src=get('institutionalRoleCompetencyCatalogs/'+dec.sourceVersionId);
   const prior=get('institutionalRoleCompetencyCatalogs/'+dec.rollbackToVersionId);
   N(src&&prior,'RESOURCE_NOT_FOUND');
   const hashOk=Cat.computeCatalogApprovalHash(prior.roles,null,null);
   N(dec.approvedContentHash===hashOk,'PROCEDURE_NOT_APPROVED');
  }
  return copy(dec);
 }
 function payload(r){return {title:r.title,meetingDate:r.meetingDate,body:r.body,sourceRecordId:r.sourceRecordId,sourceHash:r.sourceHash,references:r.references,...(r.attachments?{attachments:r.attachments}:{}),...(r.documentaryEvidence?{documentaryEvidence:r.documentaryEvidence}:{}),...(r.catalogDecision?{catalogDecision:r.catalogDecision}:{}),minutes:Object.fromEntries(Object.entries(r.minutes).filter(([k])=>!['state','manifestations','submitted','ackDeadline','archive','notificationRefs'].includes(k)))};}
 function contentSignature(r){
  const p=payload(r);
  const refs=(p.references||[]).map(x=>({label:x.label,url:x.url,sha256:x.sha256||'',targetId:x.targetId??null,evidence:x.evidence}));
  const atts=(p.attachments||[]).map(a=>{const f=a.existing||a.upload||a;const size=Number.isInteger(f.size)?f.size:(typeof f.base64==='string'?Utilities.base64Decode(f.base64).length:0);return {sha256:f.sha256||'',name:f.name||'',mime:f.mime||'',size,origin:f.origin||'',caption:a.caption!==undefined?a.caption:(f.caption||'')};});
  const doc=p.documentaryEvidence?{modality:p.documentaryEvidence.modality,documentDate:p.documentaryEvidence.documentDate,documentDatePrecision:p.documentaryEvidence.documentDatePrecision,documentAuthors:p.documentaryEvidence.documentAuthors,sourceDescription:p.documentaryEvidence.sourceDescription,sourceSha256:p.documentaryEvidence.sourceSha256,relations:(p.documentaryEvidence.relations||[]).map(l=>({normVersionId:l.normVersionId,expectedNormRevision:l.expectedNormRevision,expectedNormHash:l.expectedNormHash,relation:l.relation,evidence:l.evidence}))}:null;
  const mins=Object.fromEntries(Object.entries(p.minutes).filter(([k])=>!['contentRevision','writerPersonId'].includes(k)));
  return hash({title:p.title,meetingDate:p.meetingDate,body:p.body,sourceRecordId:p.sourceRecordId,sourceHash:p.sourceHash,references:refs,attachments:atts,documentaryEvidence:doc,...(p.catalogDecision?{catalogDecision:p.catalogDecision}:{}),minutes:mins});
 }
 function priorVersionManifested(r,personId){
  return !!(r.versions||[]).some(v=>v?.record?.minutes?.manifestations?.some(x=>x.personId===personId&&['APPROVE_SIGN','ACKNOWLEDGE'].includes(x.action)));
 }
 function evaluate(r,now,personId=null,canManifest=true){
  const m=r.minutes,people=m.composition?.people||[],attendance=m.attendance||[],manifs=m.manifestations||[];
  const expectedHash=m.submitted?.contentHash||null;
  const dl=m.ackDeadline||null;
  const deadlineElapsed=!!(dl&&!dl.suspendedAt&&!dl.completedEarlyAt&&now>=dl.dueAt);
  const validManif=(pid,action)=>manifs.find(x=>x.personId===pid&&x.contentRevision===m.contentRevision&&x.action===action&&(!expectedHash||!x.contentHash||x.contentHash===expectedHash))||null;
  const hasOpenCorrection=manifs.some(x=>x.action==='REQUEST_CORRECTION'&&x.contentRevision===m.contentRevision);
  const board=people.map(p=>{
   const presence=attendance.find(x=>x.personId===p.personId)?.presence||null;
   const requiredAction=presence==='PRESENT'?'APPROVE_SIGN':presence==='ABSENT'?'ACKNOWLEDGE':null;
   const hit=requiredAction?validManif(p.personId,requiredAction):null;
   const expiredMiss=!hit&&presence==='ABSENT'&&((m.state==='ARCHIVED'&&m.archive?.unacknowledgedAbsent?.some(u=>u.personId===p.personId))||(m.state==='IN_REVIEW'&&deadlineElapsed&&!hasOpenCorrection));
   const status=hit?'COMPLETED':expiredMiss?'NOT_REGISTERED_IN_TIME':m.state==='IN_REVIEW'?'PENDING':m.state==='CORRECTIONS_REQUESTED'?'WAITING_REVISION':'WAITING_SUBMISSION';
   return {personId:p.personId,name:p.name,functions:p.functions,presence,requiredAction,status,at:hit?hit.at:null,contentRevision:hit?hit.contentRevision:m.contentRevision};
  });
  const presentRows=board.filter(b=>b.presence==='PRESENT'),absentRows=board.filter(b=>b.presence==='ABSENT');
  const presentSigned=presentRows.filter(b=>b.status==='COMPLETED').length;
  const absentAcked=absentRows.filter(b=>b.status==='COMPLETED').length;
  const allPresentSigned=presentRows.length>0&&presentSigned===presentRows.length;
  const allAbsentAcked=absentRows.every(b=>b.status==='COMPLETED');
  let deadlineState='NOT_APPLICABLE';
  if(m.state==='ARCHIVED'){
   deadlineState=m.archive?.origin==='AUTOMATIC_DEADLINE_EXPIRED'?'EXPIRED':dl?.completedEarlyAt?'COMPLETED_EARLY':dl&&now>=dl.dueAt?'EXPIRED':'NOT_APPLICABLE';
  }else if(m.state==='CORRECTIONS_REQUESTED'){
   deadlineState=dl?'SUSPENDED':'NOT_STARTED';
  }else if(m.state==='IN_REVIEW'){
   if(absentRows.length===0)deadlineState='NOT_APPLICABLE';
   else if(dl?.suspendedAt||hasOpenCorrection)deadlineState='SUSPENDED';
   else if(allAbsentAcked)deadlineState=dl?'COMPLETED_EARLY':'NOT_APPLICABLE';
   else if(dl&&now>=dl.dueAt)deadlineState='EXPIRED';
   else if(!dl)deadlineState='NOT_STARTED';
   else deadlineState='RUNNING';
  }
  const archiveEligible=m.state==='IN_REVIEW'&&!hasOpenCorrection&&allPresentSigned&&(allAbsentAcked||deadlineElapsed);
  const pendingNames=m.state==='IN_REVIEW'?board.filter(b=>b.status==='PENDING').map(b=>b.name):[];
  const mandatoryTotal=board.length,mandatoryDone=presentSigned+absentAcked;
  const unackedAbsent=absentRows.filter(b=>b.status!=='COMPLETED').map(b=>({personId:b.personId,name:b.name,functions:b.functions}));
  const archiveOrigin=m.state==='ARCHIVED'?(m.archive?.origin||'MANUAL'):null;
  const summary={presentTotal:presentRows.length,presentSigned,absentTotal:absentRows.length,absentAcked,mandatoryTotal,mandatoryDone,pendingCount:pendingNames.length,hasOpenCorrection,allPresentSigned,allAbsentAcked,deadlineState,ackDeadline:dl,archiveOrigin};
  let myStatus=null;
  if(personId){
   const me=board.find(b=>b.personId===personId)||null;
   const prior=priorVersionManifested(r,personId);
   let state='NOT_PARTICIPANT',needsMyAction=false,authUnavailable=false;
   if(m.state==='DRAFT')state='DRAFT';
   else if(m.state==='ARCHIVED')state=me?.status==='COMPLETED'?(me.requiredAction==='APPROVE_SIGN'?'SIGNED':'ACKNOWLEDGED'):me?.status==='NOT_REGISTERED_IN_TIME'?'NOT_REGISTERED_IN_TIME':'ARCHIVED';
   else if(m.state==='CORRECTIONS_REQUESTED')state='CORRECTIONS_REQUESTED';
   else if(me){
    if(me.status==='COMPLETED')state=me.requiredAction==='APPROVE_SIGN'?'SIGNED':'ACKNOWLEDGED';
    else if(me.status==='NOT_REGISTERED_IN_TIME'){state='NOT_REGISTERED_IN_TIME';needsMyAction=false;}
    else{
     needsMyAction=true;
     authUnavailable=!canManifest;
     state=prior?'NEW_VERSION_PENDING':(me.requiredAction==='APPROVE_SIGN'?'SIGNATURE_PENDING':'ACK_PENDING');
    }
   }else{
    state=pendingNames.length?'WAITING_OTHERS':'READY_TO_ARCHIVE';
   }
   myStatus={presence:me?.presence||null,requiredAction:me?.requiredAction||null,state,needsMyAction,authUnavailable,priorVersionManifested:prior,at:me?.at||null,dueAt:needsMyAction&&me?.presence==='ABSENT'&&dl&&!dl.suspendedAt?dl.dueAt:null};
  }
  return {board,presentRows,absentRows,presentSigned,absentAcked,allPresentSigned,allAbsentAcked,hasOpenCorrection,deadlineState,deadlineElapsed,archiveEligible,pendingNames,unackedAbsent,summary,myStatus};
 }
 function complete(r,now=Date.now()){
  return evaluate(r,now).archiveEligible;
 }
 function deadlineParam(get){
  if(typeof f4InstitutionalParameters_!=='function')return null;
  const p=f4InstitutionalParameters_().minutesAbsentAckDeadline(get);
  return p?.configured&&Number.isSafeInteger(p.hours)&&p.hours>0?p:null;
 }
 function maybeStartDeadline(get,o,next,c,triggerPersonId){
  const m=next.minutes,now=o.clock();
  if(m.state!=='IN_REVIEW'||m.ackDeadline||c?.minutesAbsentAckAutoArchiveEnabled!==true)return false;
  const ev=evaluate(next,now);
  if(!ev.allPresentSigned||ev.hasOpenCorrection||ev.allAbsentAcked||ev.absentRows.length===0)return false;
  const param=deadlineParam(get);
  if(!param)return false;
  m.ackDeadline={schemaVersion:'minute-ack-deadline-v1',parameterId:param.parameterId,parameterRevision:param.revision,hours:param.hours,startedAt:now,dueAt:now+param.hours*3600000,contentRevision:m.contentRevision,contentHash:m.submitted.contentHash,triggerOperationId:o.operationId||null,triggerPersonId:triggerPersonId||null,completedEarlyAt:null,suspendedAt:null,suspendedReason:null};
  return true;
 }
 function transition(get,o,input,v,auth,c){
  N(!auth.delegatedMinuteGrant,'AUTHORIZATION_DENIED');
  C.exact(input,['action','id','expectedRevision','expectedRecordRevision','reason','excerpt']);
  const optionalReason=optionalReasonActions.includes(input.action);
  N(actions.includes(input.action)&&(optionalReason&&(input.reason==='')||text(input.reason,1500,optionalReason?1:10))&&text(input.excerpt,1500,0),'COMMAND_PAYLOAD_INVALID');
  enabled(c,input.action);N(v.revision===input.expectedRevision,'REVISION_CONFLICT');
  const old=v.records.find(r=>r.id===input.id);N(old?.minutes&&old.revision===input.expectedRecordRevision,'REVISION_CONFLICT');
  N(accessible(auth,old),'AUTHORIZATION_DENIED');N(old.minutes.state!=='ARCHIVED','MINUTE_IMMUTABLE');
  const next=copy(old),m=next.minutes,action=input.action,id=auth.actor.actor.h.id,now=o.clock();
  if(action==='SUBMIT'){
   N(m.state==='DRAFT','MINUTE_STATE_INVALID');
   const current=composition(get,o.config,m.boardId,old.meetingDate);N(compositionMatches(m.composition,current),'COMPOSITION_CHANGED');
   m.state='IN_REVIEW';m.submitted={at:now,personId:id,contentRevision:m.contentRevision,contentHash:hash(payload(old))};m.ackDeadline=null;
  }else if(action==='ARCHIVE'){
   const ev=evaluate(old,now);N(m.state==='IN_REVIEW'&&ev.archiveEligible,'MANIFESTATIONS_PENDING');
   N(compositionMatches(m.composition,composition(get,o.config,m.boardId,old.meetingDate)),'COMPOSITION_CHANGED');
   m.state='ARCHIVED';
   m.archive={at:now,personId:id,origin:'MANUAL',contentRevision:m.contentRevision,contentHash:m.submitted.contentHash,confirmationKind:'INTERNAL_ELECTRONIC_NOT_ICP_BRASIL',approvalMeaning:'MINUTE_TEXT_ONLY_NOT_DECISION_VOTE',...(ev.unackedAbsent.length?{deadlineApplied:copy(m.ackDeadline),unacknowledgedAbsent:ev.unackedAbsent}:m.ackDeadline?{deadlineApplied:copy(m.ackDeadline)}:{})};
  }else{
   N(m.state==='IN_REVIEW','MINUTE_STATE_INVALID');
   const person=m.composition.people.find(p=>p.personId===id),presence=m.attendance.find(p=>p.personId===id)?.presence;
   N(person,'NOT_MEETING_DIRECTOR');N(action!=='APPROVE_SIGN'||presence==='PRESENT','ABSENT_SIGNATURE_DENIED');
   N(action!=='ACKNOWLEDGE'||presence==='ABSENT','PRESENT_REQUIRES_SIGNATURE');
   N(action!=='ACKNOWLEDGE'||!(m.ackDeadline&&!m.ackDeadline.suspendedAt&&now>=m.ackDeadline.dueAt),'ACK_DEADLINE_EXPIRED');
   N(!m.manifestations.some(x=>x.personId===id&&x.action===action&&x.contentRevision===m.contentRevision),'DUPLICATE_MANIFESTATION');
   N(action!=='REQUEST_CORRECTION'||input.excerpt.length>=3,'CORRECTION_EXCERPT_REQUIRED');
   N(m.manifestations.length<80,'SCOPE_TOO_LARGE');
   m.manifestations.push({action,personId:id,functions:person.functions,at:now,contentRevision:m.contentRevision,contentHash:m.submitted.contentHash,reason:input.reason,excerpt:input.excerpt,confirmationKind:action==='APPROVE_SIGN'?'INTERNAL_ELECTRONIC_NOT_ICP_BRASIL':null});
   if(action==='REQUEST_CORRECTION'){
    m.state='CORRECTIONS_REQUESTED';
    if(m.ackDeadline&&!m.ackDeadline.suspendedAt){m.ackDeadline={...m.ackDeadline,suspendedAt:now,suspendedReason:'REQUEST_CORRECTION'};}
   }else if(action==='APPROVE_SIGN'){
    maybeStartDeadline(get,o,next,c,id);
   }else if(action==='ACKNOWLEDGE'){
    const evAfter=evaluate(next,now);
    if(m.ackDeadline&&!m.ackDeadline.completedEarlyAt&&now<m.ackDeadline.dueAt&&evAfter.allAbsentAcked){m.ackDeadline={...m.ackDeadline,completedEarlyAt:now};}
   }
  }
  return {old,next};
 }
 return {actions,optionalReasonActions,caps,enabled,composition,compositionMaterial,compositionMatches,resolveAssignedMinuteGrant,scope,accessible,validate,validateCatalogDecision,payload,contentSignature,evaluate,complete,maybeStartDeadline,transition,hash};
}
