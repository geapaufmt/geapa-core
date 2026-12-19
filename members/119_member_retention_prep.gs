// Technical preparation for temporal retention (RET-01..RET-08 / D1..D9).
// Enforces positive eligibility (A1), academic independence & residual inventory (A2),
// coordinated CPF/RGA purge planning (D1/D2), projection invalidation (D6),
// external-ledger-backed post-restore suppression (A4/D9), and command/payload sanitization (D5).
// Strictly blocked against destructive execution in PROD here.
function f4MemberRetentionPrep_(){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),T=F.Timestamp.fromMillis,A=f4MemberAuthz_();
 const CONTROL='retentionPrepControl/current';
 const LEGACY_NON_CANONICAL_COLLECTIONS=Object.freeze(['activityPrivate','presentationPrivate','certificates']);
 const REDACTED_HASH_SENTINEL='0'.repeat(64);
 const RET_05_MS=90*86400000;
 const TERMINAL_STATES=Object.freeze(['EGRESSO','DESLIGADO']);
 const TERMINAL_ENROLLMENT_STATUSES=Object.freeze(['COMPLETED','DECLINED','CANCELLED']);
 const TERMINAL_PRIVACY_STATUSES=Object.freeze(['ENCAMINHADA_FLUXO_EXISTENTE','RESPONDIDA','ENCERRADA']);
 const TERMINAL_VOLUNTARY_STATUSES=Object.freeze(typeof f4MemberVoluntaryWorkflow_==='function'?f4MemberVoluntaryWorkflow_().terminal:['CONCLUIDO','EXECUTADO','INDEFERIDO','CANCELADO_PELO_MEMBRO','CANCELADO_PELA_DIRETORIA']);
 const TERMINAL_CORRECTION_STATUSES=Object.freeze(['INDEFERIDA','CANCELADA','APLICADA']);
 const clone=v=>v===undefined?undefined:F.decode(F.encode(v));

 function asMs(v){
  if(Number.isSafeInteger(v))return v;
  if(v&&typeof v.toMillis==='function')return v.toMillis();
  if(v&&Number.isSafeInteger(v.seconds))return v.seconds*1000+Math.floor((v.nanoseconds||0)/1e6);
  if(v&&Number.isSafeInteger(v._seconds))return v._seconds*1000+Math.floor((v._nanoseconds||0)/1e6);
  if(v&&typeof v.timestampValue==='string')return Date.parse(v.timestampValue);
  return NaN;
 }

 function fold(v){
  return String(v||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/\s+/g,' ').trim();
 }

 function containsRawIdentifier(text,rawValues){
  if(typeof text!=='string'||!text)return false;
  const f=fold(text);
  for(const rv of rawValues){
   if(!rv)continue;
   if(f.includes(fold(rv)))return true;
   const digits=String(rv).replace(/\D+/g,'');
   if(digits.length>=8&&f.replace(/\D+/g,'').includes(digits))return true;
  }
  return false;
 }

 function validateControl(ctrl,config){
  N(ctrl&&ctrl.schemaVersion==='retention-prep-control-v1'&&ctrl.enabled===true,'PILOT_DISABLED');
  if(config?.projectId)N(ctrl.projectId===config.projectId,'PILOT_DISABLED');
  if(config?.environment==='PROD'||config?.projectId==='portal-geapa'){
   // Etapa 3D.5-A/B never performs physical destructive retention in PROD.
   N(ctrl.prodPurgeBlocked===true,'PILOT_DISABLED');
   C.fail('RETENTION_BLOCKED');
  }
  return ctrl;
 }

 function discoverApprovalsForPerson(get,personId,loaded,externalIds,knownEnrollments,knownApprovals){
  const found=new Map();
  const M=loaded.M,d=loaded.d;
  const emails=M.rows(d,'memberIdentifiers').filter(v=>v.kind==='EMAIL'&&v.value).map(v=>String(v.value).trim().toLowerCase());
  const rgas=M.rows(d,'memberIdentifiers').filter(v=>v.kind==='RGA'&&v.value).map(v=>String(v.value).trim().toUpperCase().replace(/[.\s\/-]+/g,''));
  const candidateIndexIds=new Set();
  for(const em of emails){
   for(const rg of rgas){
    candidateIndexIds.add('AP_'+C.hash({email:em,rga:rg}).slice(0,40));
   }
  }
  for(const e of (knownEnrollments||[])){
   if(!e||e.personId!==personId)continue;
   if(e.approvalId&&C.id(e.approvalId)){
    const ap=get('memberAdmissionApprovals/'+e.approvalId);
    if(ap)found.set(ap.id,ap);
   }
   if(e.registration?.email&&e.registration?.rga){
    const em=String(e.registration.email).trim().toLowerCase();
    const rg=String(e.registration.rga).trim().toUpperCase().replace(/[.\s\/-]+/g,'');
    candidateIndexIds.add('AP_'+C.hash({email:em,rga:rg}).slice(0,40));
   }
  }
  for(const apHint of (knownApprovals||[])){
   const aid=typeof apHint==='string'?apHint:apHint?.id;
   if(!aid||!C.id(aid))continue;
   const freshAp=get('memberAdmissionApprovals/'+aid);
   if(!freshAp)continue;
   if(freshAp.personId!==personId)continue;
   found.set(freshAp.id,freshAp);
  }
  for(const idxId of candidateIndexIds){
   const idx=get('memberAdmissionApprovalIndexes/'+idxId);
   if(idx&&Array.isArray(idx.approvalIds)){
    if(idx.personId&&idx.personId!==personId)C.fail('OWNERSHIP_MISMATCH');
    for(const aid of idx.approvalIds){
     if(!C.id(aid))continue;
     const ap=get('memberAdmissionApprovals/'+aid);
     if(ap){
      if(ap.personId!==personId)C.fail('OWNERSHIP_MISMATCH');
      found.set(ap.id,ap);
     }
    }
   }
   const legacyAp=get('memberAdmissionApprovals/'+idxId);
   if(legacyAp){
    if(legacyAp.personId!==personId)C.fail('OWNERSHIP_MISMATCH');
    found.set(legacyAp.id,legacyAp);
   }
  }
  // External approvalIds are strictly cross-check hints, NEVER trusted blindly.
  const externalList=Array.isArray(externalIds)?externalIds:[];
  for(const aid of externalList){
   N(C.id(aid),'COMMAND_PAYLOAD_INVALID');
   const ap=get('memberAdmissionApprovals/'+aid);
   if(!ap)continue;
   if(ap.personId!==personId)C.fail('OWNERSHIP_MISMATCH');
   found.set(ap.id,ap);
  }
  return [...found.values()].sort((a,b)=>String(a.id).localeCompare(String(b.id)));
 }

 function evaluateAcademicIndependence(get,personId){
  N(C.id(personId),'COMMAND_PAYLOAD_INVALID');
  const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=A.load(get,personId,control);
  const M=loaded.M;
  const priv=get('memberPrivateProfiles/'+personId)||null;
  const rgaIds=M.rows(loaded.d,'memberIdentifiers').filter(v=>v.active&&v.kind==='RGA');
  const activeRga=rgaIds[0]?.value||'';
  const courseId=typeof priv?.courseId==='string'&&priv.courseId.trim()?priv.courseId.trim():null;
  const courseDoc=courseId?get('memberCourseCatalog/'+courseId):null;
  const entrySemester=typeof priv?.entrySemester==='string'&&/^\d{4}\/[12]$/.test(priv.entrySemester.trim())?priv.entrySemester.trim():null;
  const refStr=typeof priv?.academicReference==='string'?priv.academicReference.trim():'';
  const academicReferenceContainsRga=Boolean(refStr&&(activeRga&&fold(refStr).includes(fold(activeRga))||/\b\d{8,14}\b/.test(refStr)));

  const missingFields=[];
  if(!courseId)missingFields.push('courseId');
  else if(!courseDoc||!String(courseDoc.name||'').trim()||!String(courseDoc.institution||'').trim()||!String(courseDoc.campus||'').trim()){
   missingFields.push('courseCatalogInstitutionOrCampus');
  }
  if(!entrySemester)missingFields.push('entrySemester');

  return {
   personId,
   status:missingFields.length===0?'READY_FOR_RGA_PURGE':'BLOCKED_INCONCLUSIVE_ACADEMIC',
   missingFields,
   academicReferenceContainsRga,
   hasActiveRga:rgaIds.length>0,
   materializedCourse:courseDoc?{
    courseId:courseDoc.id,
    name:courseDoc.name||null,
    institution:courseDoc.institution||null,
    campus:courseDoc.campus||null
   }:null,
   entrySemester
  };
 }

 function evaluateCommonPurgeImpediments(get,query,personId,options={}){
  const now=Number.isSafeInteger(options.now)?options.now:Date.now();
  const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=A.load(get,personId,control);
  const M=loaded.M,d=loaded.d,h=loaded.h;
  const person=d['memberIdentities/'+personId];
  const state=M.derive(d,personId,h.revision,now).state;
  const blockers=[];

  if(!person||person.active!==true||person.technicalAccount===true){
   blockers.push('IDENTITY_INACTIVE_OR_TECHNICAL');
  }
  // Canonical member model (61_member_model.gs) sets state.blocked=true for DESLIGADO to block Portal access.
  if(state.blocked===true&&state.state!=='DESLIGADO'){
   blockers.push('PERSON_STATE_BLOCKED');
  }
  if(!TERMINAL_STATES.includes(state.state)){
   blockers.push('ACTIVE_OR_NON_TERMINAL_STATE:'+state.state);
  }
  const links=M.rows(d,'memberLinks');
  const events=M.rows(d,'memberEvents');
  // Scope effective, non-superseded DESLIGAMENTO events to their exact idVinculo (never exempt a different/future link).
  const supersededIds=new Set(events.filter(ev=>ev.supersedes).map(ev=>ev.supersedes));
  const dismissedLinkIds=new Set(events.filter(ev=>ev.effect==='DESLIGAMENTO'&&!supersededIds.has(ev.id)&&ev.idVinculo&&typeof ev.effectiveDate==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(ev.effectiveDate)&&C.civilStart(ev.effectiveDate)<=now).map(ev=>ev.idVinculo));
  const hasActiveMemberLink=links.some(lk=>['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(lk.type)&&!lk.endDate&&!lk.exitDate&&!(state.state==='DESLIGADO'&&dismissedLinkIds.has(lk.id)));
  const hasTerminalEvidence=(state.state==='DESLIGADO'&&dismissedLinkIds.size>0)||links.some(lk=>(TERMINAL_STATES.includes(lk.type)&&typeof lk.startDate==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(lk.startDate))||(typeof lk.endDate==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(lk.endDate))||(typeof lk.exitDate==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(lk.exitDate)));
  if(!links.length||hasActiveMemberLink||!hasTerminalEvidence){
   blockers.push('LINK_TERMINATION_UNVERIFIED');
  }

  const enrollIx=get('memberEnrollmentIndexes/'+personId);
  if(enrollIx?.activeEnrollmentId)blockers.push('ACTIVE_ENROLLMENT');
  if(Array.isArray(options.knownEnrollments)){
   for(const e of options.knownEnrollments){
    if(e&&e.personId===personId&&!TERMINAL_ENROLLMENT_STATUSES.includes(e.status)){
     blockers.push('OPEN_ENROLLMENT:'+(e.id||'UNKNOWN'));
    }
   }
  }

  const corrIx=get('memberProfileCorrectionIndexes/'+personId);
  if(corrIx!==undefined&&corrIx!==null){
   if(!corrIx.activeByField||typeof corrIx.activeByField!=='object'||Array.isArray(corrIx.activeByField)){
    blockers.push('PROFILE_CORRECTION_INDEX_INCONCLUSIVE');
   }else if(Object.keys(corrIx.activeByField).length>0){
    blockers.push('ACTIVE_PROFILE_CORRECTION');
   }
  }
  if(Array.isArray(options.knownCorrections)){
   for(const c of options.knownCorrections){
    if(c&&c.personId===personId&&!['APLICADA','INDEFERIDA','CANCELADA','EXPIRADA'].includes(c.status)){
     blockers.push('OPEN_PROFILE_CORRECTION:'+(c.id||'UNKNOWN'));
    }
   }
  }

  const volIx=get('memberVoluntaryIndexes/'+personId);
  if(volIx!==undefined&&volIx!==null){
   if(volIx.activeRequestId)blockers.push('ACTIVE_VOLUNTARY_REQUEST');
   else if(Array.isArray(volIx.requestIds)){
    for(const vid of volIx.requestIds){
     const vq=get('memberVoluntaryRequests/'+vid);
     if(!vq){
      blockers.push('VOLUNTARY_REQUEST_INDEX_INCONCLUSIVE:'+vid);
     }else if(!TERMINAL_VOLUNTARY_STATUSES.includes(vq.status)){
      blockers.push('OPEN_VOLUNTARY_REQUEST:'+vid);
     }
    }
   }
  }

  const reqIx=get('privacyTitularPersonIndex/'+personId);
  if(reqIx!==undefined&&reqIx!==null){
   if(!Array.isArray(reqIx.requestIds)){
    blockers.push('PRIVACY_REQUEST_INDEX_INCONCLUSIVE');
   }else{
    for(const rid of reqIx.requestIds){
     const rq=get('privacyTitularRequests/'+rid);
     if(!rq){
      blockers.push('PRIVACY_REQUEST_INDEX_INCONCLUSIVE:'+rid);
     }else if(!TERMINAL_PRIVACY_STATUSES.includes(rq.status)){
      blockers.push('OPEN_PRIVACY_REQUEST:'+rid);
     }
    }
   }
  }

  if(options.activeHold===true){
   blockers.push('EXPLICIT_PRIVACY_HOLD');
  }else if(options.administrativeHoldClear!==true){
   blockers.push('ADMIN_HOLD_STATUS_UNVERIFIED');
  }

  const approvals=discoverApprovalsForPerson(get,personId,loaded,options.approvalIds,options.knownEnrollments,options.knownApprovals);
  for(const ap of approvals){
   if(ap.active===true)blockers.push('ACTIVE_ADMISSION_APPROVAL:'+ap.id);
  }

  return {loaded,state,blockers,approvals};
 }

 function evaluateCpfPurgeEligibility(get,query,personId,options={}){
  N(C.id(personId),'COMMAND_PAYLOAD_INVALID');
  const common=evaluateCommonPurgeImpediments(get,query,personId,options);
  const blockers=[...common.blockers];
  if(options.certificationPending===true){
   blockers.push('CERTIFICATION_PENDING');
  }else if(options.certificationClear!==true){
   blockers.push('CERTIFICATION_STATUS_UNVERIFIED');
  }
  if(Array.isArray(options.attendanceCases)){
   for(const ac of options.attendanceCases){
    if(ac&&ac.personId===personId&&ac.status&&!['CLOSED','RESOLVED','CANCELLED','FINALIZED'].includes(ac.status)){
     blockers.push('OPEN_ATTENDANCE_CASE:'+(ac.id||'UNKNOWN'));
    }
   }
  }
  const cpfIds=common.loaded.M.rows(common.loaded.d,'memberIdentifiers').filter(v=>v.active&&v.kind==='CPF');
  return {
   personId,
   state:common.state.state,
   status:blockers.length===0?'READY_FOR_CPF_PURGE':'BLOCKED',
   blockers,
   hasActiveCpf:cpfIds.length>0,
   discoveredApprovalIds:common.approvals.map(a=>a.id),
   preservedHistoricalAssets:{
    idPessoa:personId,
    institutionalCode:common.loaded.d['memberIdentities/'+personId]?.institutionalCode||null,
    linksCount:common.loaded.M.rows(common.loaded.d,'memberLinks').length,
    eventsCount:common.loaded.M.rows(common.loaded.d,'memberEvents').length
   }
  };
 }

 function evaluateRgaPurgeEligibility(get,query,personId,options={}){
  N(C.id(personId),'COMMAND_PAYLOAD_INVALID');
  const common=evaluateCommonPurgeImpediments(get,query,personId,options);
  const acad=evaluateAcademicIndependence(get,personId);
  const blockers=[...common.blockers];
  if(acad.status!=='READY_FOR_RGA_PURGE'){
   blockers.push('BLOCKED_INCONCLUSIVE_ACADEMIC:'+acad.missingFields.join(','));
  }
  return {
   personId,
   state:common.state.state,
   status:blockers.length===0?'READY_FOR_RGA_PURGE':'BLOCKED',
   blockers,
   hasActiveRga:acad.hasActiveRga,
   academicReferenceContainsRga:acad.academicReferenceContainsRga,
   materializedCourse:acad.materializedCourse,
   entrySemester:acad.entrySemester,
   discoveredApprovalIds:common.approvals.map(a=>a.id),
   preservedHistoricalAssets:{
    idPessoa:personId,
    institutionalCode:common.loaded.d['memberIdentities/'+personId]?.institutionalCode||null,
    linksCount:common.loaded.M.rows(common.loaded.d,'memberLinks').length,
    eventsCount:common.loaded.M.rows(common.loaded.d,'memberEvents').length
   }
  };
 }

 function inventoryResidualCopies(get,query,personId,options={}){
  N(C.id(personId),'COMMAND_PAYLOAD_INVALID');
  const now=Number.isSafeInteger(options.now)?options.now:Date.now();
  const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=A.load(get,personId,control);
  const M=loaded.M,d=loaded.d;
  const targetIds=M.rows(d,'memberIdentifiers').filter(v=>['CPF','RGA'].includes(v.kind));
  const rawValues=targetIds.map(v=>v.value);
  const claims=[];
  for(const ident of targetIds){
   const cPath='memberIdentifierClaims/'+C.hash({kind:ident.kind,value:ident.value});
   const c=get(cPath);
   if(c)claims.push({path:cPath,kind:ident.kind,ownershipValid:c.idPessoa===personId&&c.kind===ident.kind});
  }
  const priv=get('memberPrivateProfiles/'+personId);
  const academicRef=typeof priv?.academicReference==='string'?priv.academicReference.trim():'';
  const approvals=discoverApprovalsForPerson(get,personId,loaded,options.approvalIds,options.knownEnrollments,options.knownApprovals);
  const approvalEntries=approvals.map(ap=>({
   id:ap.id,
   active:ap.active===true,
   digestRedacted:ap.registrationDigest===REDACTED_HASH_SENTINEL,
   indexExists:Boolean(ap.registrationDigest&&ap.registrationDigest!==REDACTED_HASH_SENTINEL&&get('memberAdmissionApprovalIndexes/AP_'+String(ap.registrationDigest).slice(0,40)))
  }));

  const classifyRet05=(doc,statusKey,terminalList,ts)=>{
   if(String(doc.schemaVersion||'').endsWith('-v2-redacted'))return 'ALREADY_REDACTED';
   if(!terminalList.includes(doc[statusKey]))return 'ACTIVE';
   if(!Number.isFinite(ts)||(ts+RET_05_MS)>now)return 'RET05_WINDOW_OPEN';
   return 'RET05_ELIGIBLE_FOR_REDACTION';
  };

  const retainedUnderRet05=[];
  const corrections=(Array.isArray(options.knownCorrections)?options.knownCorrections:[]).filter(c=>c&&c.personId===personId&&['cpf','rga'].includes(c.field)).map(c=>{
   const cls=classifyRet05(c,'status',TERMINAL_CORRECTION_STATUSES,asMs(c.updatedAt));
   if(cls==='RET05_WINDOW_OPEN')retainedUnderRet05.push('memberProfileCorrections/'+c.id);
   return {id:c.id,field:c.field,classification:cls};
  });
  const enrollments=(Array.isArray(options.knownEnrollments)?options.knownEnrollments:[]).filter(e=>e&&e.personId===personId).map(e=>{
   const decided=asMs(e.decidedAt)||asMs(e.completedAt)||asMs(e.updatedAt);
   const cls=classifyRet05(e,'status',TERMINAL_ENROLLMENT_STATUSES,decided);
   if(cls==='RET05_WINDOW_OPEN')retainedUnderRet05.push('memberEnrollments/'+e.id);
   return {id:e.id,classification:cls};
  });

  const projectionsWithRaw=[];
  for(const pCol of ['memberPortalProfiles','memberPublicProfiles','memberCurrentStates','memberStatusViews']){
   const pDoc=get(pCol+'/'+personId);
   if(pDoc&&containsRawIdentifier(JSON.stringify(pDoc),rawValues)){
    projectionsWithRaw.push(pCol+'/'+personId);
   }
  }

  return {
   personId,
   identifierPaths:targetIds.map(v=>({path:'memberIdentifiers/'+v.id,kind:v.kind})),
   claims,
   academicReferenceResidual:academicRef.length>0,
   approvals:approvalEntries,
   corrections,
   enrollments,
   retainedUnderRet05,
   projectionsWithRaw
  };
 }

 function validateApprovalOwnershipForPurge(get,personId,loaded,externalApprovalIds,knownEnrollments,knownApprovals){
  const approvals=discoverApprovalsForPerson(get,personId,loaded,externalApprovalIds,knownEnrollments,knownApprovals);
  const deletes=[];
  const sets=[];
  const seenIdx=new Set();
  for(const ap of approvals){
   if(ap.personId!==personId)C.fail('OWNERSHIP_MISMATCH');
   if(ap.active===true)C.fail('RETENTION_BLOCKED');
   if(ap.registrationDigest&&ap.registrationDigest!==REDACTED_HASH_SENTINEL){
    const idxPath='memberAdmissionApprovalIndexes/AP_'+String(ap.registrationDigest).slice(0,40);
    if(!seenIdx.has(idxPath)){
     seenIdx.add(idxPath);
     const idx=get(idxPath);
     if(idx){
      if(idx.personId!==personId||idx.registrationDigest!==ap.registrationDigest)C.fail('OWNERSHIP_MISMATCH');
      if(Array.isArray(idx.approvalIds)){
       for(const refId of idx.approvalIds){
        const refAp=get('memberAdmissionApprovals/'+refId);
        if(refAp&&refAp.personId!==personId)C.fail('OWNERSHIP_MISMATCH');
       }
      }
      deletes.push({path:idxPath,kind:'delete',data:null});
     }
    }
    sets.push({path:'memberAdmissionApprovals/'+ap.id,kind:'set',data:{...clone(ap),revision:(ap.revision||0)+1,registrationDigest:REDACTED_HASH_SENTINEL}});
   }
  }
  return {approvals,deletes,sets};
 }

 function planIdentifierPurge(get,query,input){
  C.exact(input,['personId','operationId','approvalRef','scopes','now','certificationPending','activeHold','approvalIds',
   ...(Object.hasOwn(input,'certificationClear')?['certificationClear']:[]),
   ...(Object.hasOwn(input,'administrativeHoldClear')?['administrativeHoldClear']:[]),
   ...(Object.hasOwn(input,'knownEnrollments')?['knownEnrollments']:[]),
   ...(Object.hasOwn(input,'knownApprovals')?['knownApprovals']:[]),
   ...(Object.hasOwn(input,'knownCorrections')?['knownCorrections']:[]),
   ...(Object.hasOwn(input,'attendanceCases')?['attendanceCases']:[]),
   ...(Object.hasOwn(input,'isPostRestoreSuppression')?['isPostRestoreSuppression']:[])
  ]);
  N(C.id(input.personId)&&C.op(input.operationId)&&C.id(input.approvalRef)&&Number.isSafeInteger(input.now),'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(input.scopes)&&input.scopes.length>0&&input.scopes.every(s=>['CPF','RGA'].includes(s)),'COMMAND_PAYLOAD_INVALID');

  const scopes=[...new Set(input.scopes)];
  const postRestore=input.isPostRestoreSuppression===true;
  const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=A.load(get,input.personId,control);
  const M=loaded.M,d=loaded.d,h=loaded.h;
  const evalOpts={
   now:input.now,
   certificationPending:input.certificationPending,
   certificationClear:input.certificationClear,
   activeHold:input.activeHold,
   administrativeHoldClear:input.administrativeHoldClear,
   approvalIds:input.approvalIds,
   knownEnrollments:input.knownEnrollments,
   knownApprovals:input.knownApprovals,
   knownCorrections:input.knownCorrections,
   attendanceCases:input.attendanceCases
  };

  if(!postRestore){
   if(scopes.includes('CPF')){
    const cpfEval=evaluateCpfPurgeEligibility(get,query,input.personId,evalOpts);
    N(cpfEval.status==='READY_FOR_CPF_PURGE','RETENTION_BLOCKED');
   }
   if(scopes.includes('RGA')){
    const rgaEval=evaluateRgaPurgeEligibility(get,query,input.personId,evalOpts);
    N(rgaEval.status==='READY_FOR_RGA_PURGE','RETENTION_BLOCKED');
   }
  }

  const allIds=M.rows(d,'memberIdentifiers');
  const targetIds=allIds.filter(v=>scopes.includes(v.kind));
  const deletes=[];
  const sets=[];
  const deletedPaths=new Set();

  for(const ident of targetIds){
   N(ident.idPessoa===input.personId,'OWNERSHIP_MISMATCH');
   const iPath='memberIdentifiers/'+ident.id;
   deletes.push({path:iPath,kind:'delete',data:null});
   deletedPaths.add(iPath);
   // D1: Verify claim ownership before physically deleting deterministic unsalted hash.
   const claimPath='memberIdentifierClaims/'+C.hash({kind:ident.kind,value:ident.value});
   const claim=get(claimPath);
   if(claim){
    if(claim.idPessoa!==input.personId||claim.kind!==ident.kind)C.fail('OWNERSHIP_MISMATCH');
    deletes.push({path:claimPath,kind:'delete',data:null});
   }
  }

  // D1: Authoritative approval discovery + strict ownership validation (never trust external approvalIds blindly).
  const apRes=validateApprovalOwnershipForPurge(get,input.personId,loaded,input.approvalIds,input.knownEnrollments,input.knownApprovals);
  for(const dItem of apRes.deletes)deletes.push(dItem);
  for(const sItem of apRes.sets){
   sets.push({path:sItem.path,kind:'set',data:{...sItem.data,sanitizedByRetentionOpId:input.operationId,sanitizedAt:input.now}});
  }

  // D3: Remove RGA leakage from academicReference while preserving courseId, institution, campus, entrySemester.
  const nextDocs={...d};
  for(const dp of deletedPaths)delete nextDocs[dp];
  const privPath='memberPrivateProfiles/'+input.personId;
  const oldPriv=d[privPath];
  if(oldPriv&&scopes.includes('RGA')&&oldPriv.academicReference!==''){
   const nextPriv={...clone(oldPriv),revision:oldPriv.revision+1,academicReference:''};
   nextDocs[privPath]=nextPriv;
   sets.push({path:privPath,kind:'set',data:nextPriv});
  }

  // D2: Update aggregate head paths atomically & preserve all EMAIL/institutionalCode/links/events.
  const remainingPaths=h.paths.filter(p=>!deletedPaths.has(p)).sort();
  const nextRev=h.revision+1;
  const nextHead={schemaVersion:'m11-head-v1',id:input.personId,kind:'PERSON',revision:nextRev,paths:remainingPaths};
  sets.push({path:'memberAggregateHeads/'+input.personId,kind:'set',data:nextHead});

  // D6: Rebuild canonical projections without CPF/RGA & invalidate bound self caches.
  const R=f4MemberRepository_(control);
  const dep=R.planningHelpers().dependencies(nextDocs,p=>Object.hasOwn(nextDocs,p)?nextDocs[p]:get(p));
  const rebuilt=R.projections(nextDocs,input.personId,nextRev,input.now,dep);
  for(const [p,v] of Object.entries(rebuilt)){
   sets.push({path:p,kind:'set',data:v});
  }

  const boundUids=new Set();
  if(typeof query==='function'){
   const bRows=query({collection:'memberAuthBindings',filters:[{field:'idPessoa',op:'EQUAL',value:input.personId}],limit:2,order:[{field:'__name__',direction:'ASCENDING'}]});
   for(const row of bRows){
    if(row?.data?.uid)boundUids.add(row.data.uid);
   }
  }
  for(const uid of boundUids){
   const selfViewPath='portalReaderViews/'+uid+'/items/self';
   if(get(selfViewPath)){
    deletes.push({path:selfViewPath,kind:'delete',data:null});
   }
  }
  const fencePath='portalReaderResourceFences/members_operations';
  const oldFence=get(fencePath);
  sets.push({path:fencePath,kind:'set',data:{schemaVersion:'portal-reader-resource-fence-v1',id:'members_operations',revision:(oldFence?.revision||0)+1,updatedAt:T(input.now)}});

  // D9: Write PII-free, hash-free suppression tombstones to prevent backup/PITR/import reintroduction.
  const tombstones=[];
  for(const scope of scopes){
   const tid=input.personId+'_'+scope;
   const tDoc={
    schemaVersion:'member-privacy-purge-tombstone-v1',
    id:tid,
    personId:input.personId,
    scope,
    purgedAt:input.now,
    policyCode:'RET-03',
    operationId:input.operationId,
    approvalRef:input.approvalRef,
    personRevisionAtPurge:nextRev,
    purgedPathsCount:deletedPaths.size,
    suppressReimport:true
   };
   tombstones.push(tDoc);
   sets.push({path:'memberPrivacyPurgeTombstones/'+tid,kind:'set',data:tDoc});
  }

  // Zero-PII retention audit trail.
  const auditId=C.hash({kind:'MEMBER_RETENTION_PURGE',personId:input.personId,op:input.operationId}).slice(0,32);
  sets.push({
   path:'memberAudit/'+auditId,
   kind:'set',
   data:{
    schemaVersion:'member-retention-audit-v1',
    event:postRestore?'POST_RESTORE_SUPPRESSION_APPLIED':'IDENTIFIER_PURGE_APPLIED',
    personId:input.personId,
    scopes,
    operationId:input.operationId,
    approvalRef:input.approvalRef,
    deletedCount:deletes.length,
    purgedAt:input.now
   }
  });

  return {
   personId:input.personId,
   operationId:input.operationId,
   scopes,
   deletedIdentifierPaths:[...deletedPaths],
   invalidatedUidCaches:[...boundUids],
   tombstones,
   sets,
   deletes
  };
 }

 function executeIdentifierPurge(tx,query,input,config){
  const get=p=>tx.get(p).data();
  validateControl(get(CONTROL),config);
  const plan=planIdentifierPurge(get,query,input);
  for(const s of plan.sets)tx.set(s.path,s.data);
  for(const d of plan.deletes)tx.delete(d.path);
  return {
   status:'SYNTHETIC_PURGE_APPLIED',
   personId:plan.personId,
   scopes:plan.scopes,
   deletedCount:plan.deletes.length,
   writtenCount:plan.sets.length,
   tombstones:plan.tombstones
  };
 }

 // A4/D9: Detect and re-suppress CPF/RGA fields/claims accidentally reintroduced by backup/PITR restore,
 // including when 100% of Firestore tombstones were lost and supplied from an external zero-PII ledger.
 function planPostRestoreSuppression(get,query,input){
  C.exact(input,['personId','operationId','now','approvalIds',
   ...(Object.hasOwn(input,'externalTombstones')?['externalTombstones']:[]),
   ...(Object.hasOwn(input,'knownEnrollments')?['knownEnrollments']:[]),
   ...(Object.hasOwn(input,'knownApprovals')?['knownApprovals']:[])
  ]);
  N(C.id(input.personId)&&C.op(input.operationId)&&Number.isSafeInteger(input.now),'COMMAND_PAYLOAD_INVALID');
  const scopeSet=new Set();
  const missingInFirestore=[];
  for(const scope of ['CPF','RGA']){
   const tomb=get('memberPrivacyPurgeTombstones/'+input.personId+'_'+scope);
   if(tomb?.schemaVersion==='member-privacy-purge-tombstone-v1'&&tomb.suppressReimport===true){
    scopeSet.add(scope);
   }
  }
  const extList=Array.isArray(input.externalTombstones)?input.externalTombstones:[];
  for(const et of extList){
   if(et&&et.personId===input.personId&&['CPF','RGA'].includes(et.scope)&&et.suppressReimport===true){
    if(!get('memberPrivacyPurgeTombstones/'+input.personId+'_'+et.scope))missingInFirestore.push(et.scope);
    scopeSet.add(et.scope);
   }
  }
  const activeScopes=[...scopeSet].sort();
  if(!activeScopes.length)return {needed:false,activeScopes:[],restoredTombstones:[],sets:[],deletes:[]};
  const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=A.load(get,input.personId,control);
  const reintroduced=loaded.M.rows(loaded.d,'memberIdentifiers').filter(v=>activeScopes.includes(v.kind));
  const priv=get('memberPrivateProfiles/'+input.personId);
  const hasRgaRef=activeScopes.includes('RGA')&&typeof priv?.academicReference==='string'&&priv.academicReference.trim().length>0;
  const approvals=discoverApprovalsForPerson(get,input.personId,loaded,input.approvalIds,input.knownEnrollments,input.knownApprovals);
  const hasUnsanitizedApproval=approvals.some(ap=>ap.registrationDigest&&ap.registrationDigest!==REDACTED_HASH_SENTINEL);
  if(!reintroduced.length&&!hasRgaRef&&!hasUnsanitizedApproval&&!missingInFirestore.length){
   return {needed:false,activeScopes,restoredTombstones:[],sets:[],deletes:[]};
  }
  const subPlan=planIdentifierPurge(get,query,{
   personId:input.personId,
   operationId:input.operationId,
   approvalRef:'POST_RESTORE_SUPPRESSION',
   scopes:activeScopes,
   now:input.now,
   certificationPending:false,
   activeHold:false,
   approvalIds:input.approvalIds||[],
   knownEnrollments:input.knownEnrollments||[],
   knownApprovals:input.knownApprovals||[],
   isPostRestoreSuppression:true
  });
  return {needed:true,activeScopes,restoredTombstones:missingInFirestore,...subPlan};
 }

 // D5: Safe collector planning for expired commandRequests (RET-07) preserving tombstones & active leases.
 function planCommandRequestPurge(snapshot,now){
  N(snapshot&&Number.isSafeInteger(now),'COMMAND_PAYLOAD_INVALID');
  const requests=snapshot.commandRequests||[];
  const ledgerByOp=snapshot.commandLedgerByOp||{};
  const tombstoneByOp=snapshot.commandTombstonesByOp||{};
  const leaseByOp=snapshot.activeLeasesByOp||{};
  const reconcByOp=snapshot.reconciliationByOp||{};

  const eligible=[];
  const skipped=[];
  for(const r of requests){
   const op=r.operationId;
   const led=ledgerByOp[op];
   const tomb=tombstoneByOp[op];
   if(!led||!['COMPLETED','FAILED'].includes(led.state)){
    skipped.push({path:'commandRequests/'+op,reason:'LEDGER_NOT_TERMINAL'});
    continue;
   }
   const purgeAfter=asMs(led.requestPurgeAfter);
   if(!(purgeAfter<=now)){
    skipped.push({path:'commandRequests/'+op,reason:'RETENTION_WINDOW_NOT_ELAPSED'});
    continue;
   }
   if(!tomb||tomb.operationId!==op){
    skipped.push({path:'commandRequests/'+op,reason:'TOMBSTONE_MISSING'});
    continue;
   }
   if(leaseByOp[op]||reconcByOp[op]){
    skipped.push({path:'commandRequests/'+op,reason:'ACTIVE_LEASE_OR_RECONCILIATION'});
    continue;
   }
   eligible.push({path:'commandRequests/'+op,kind:'delete',operationId:op,commandType:led.commandType});
  }

  for(const tr of (snapshot.transientDocs||[])){
   const exp=asMs(tr.expiresAt);
   if(Number.isFinite(exp)&&exp<=now){
    eligible.push({path:tr.path,kind:'delete',reason:'EXPIRED_TRANSIENT_PAYLOAD'});
   }else{
    skipped.push({path:tr.path,reason:'NOT_EXPIRED'});
   }
  }
  return {eligible,skipped};
 }

 // D5: Redact raw CPF/RGA in completed workflows after RET-05 (90d) while preserving administrative proofs.
 function planOperationalPayloadSanitization(docs,operationId,now){
  N(C.op(operationId)&&Number.isSafeInteger(now),'COMMAND_PAYLOAD_INVALID');
  const writes=[];
  const skipped=[];

  for(const c of (docs?.corrections||[])){
   if(c.schemaVersion==='member-profile-correction-v2-redacted'){
    skipped.push({path:'memberProfileCorrections/'+c.id,reason:'ALREADY_REDACTED'});
    continue;
   }
   if(!['cpf','rga'].includes(c.field)||!TERMINAL_CORRECTION_STATUSES.includes(c.status)||!Number.isSafeInteger(c.updatedAt)||(c.updatedAt+RET_05_MS)>now){
    skipped.push({path:'memberProfileCorrections/'+c.id,reason:'NOT_ELIGIBLE_OR_WINDOW_OPEN'});
    continue;
   }
   writes.push({
    path:'memberProfileCorrections/'+c.id,
    kind:'set',
    expectedRevision:c.revision,
    data:{
     schemaVersion:'member-profile-correction-v2-redacted',
     id:c.id,
     personId:c.personId,
     revision:c.revision+1,
     field:c.field,
     previousValue:null,
     proposedValue:null,
     baseValueHash:REDACTED_HASH_SENTINEL,
     status:c.status,
     createdAt:c.createdAt,
     updatedAt:c.updatedAt,
     history:c.history,
     redactedAt:now,
     redactionOperationId:operationId,
     redactionPolicy:'RET-05'
    }
   });
  }

  for(const e of (docs?.enrollments||[])){
   if(e.schemaVersion==='member-enrollment-v2-redacted'){
    skipped.push({path:'memberEnrollments/'+e.id,reason:'ALREADY_REDACTED'});
    continue;
   }
   const decidedAt=asMs(e.decidedAt)||asMs(e.completedAt)||asMs(e.updatedAt);
   if(!TERMINAL_ENROLLMENT_STATUSES.includes(e.status)||!Number.isFinite(decidedAt)||(decidedAt+RET_05_MS)>now){
    skipped.push({path:'memberEnrollments/'+e.id,reason:'NOT_ELIGIBLE_OR_WINDOW_OPEN'});
    continue;
   }
   writes.push({
    path:'memberEnrollments/'+e.id,
    kind:'set',
    expectedRevision:e.revision||1,
    data:{
     schemaVersion:'member-enrollment-v2-redacted',
     id:e.id,
     personId:e.personId,
     revision:(e.revision||1)+1,
     status:e.status,
     decidedAt:e.decidedAt||e.completedAt||e.updatedAt,
     normAcknowledgement:e.normAcknowledgement||null,
     imageManifestation:e.imageManifestation||null,
     courseId:e.profile?.courseId||e.courseId||null,
     entrySemester:e.profile?.entrySemester||e.entrySemester||null,
     redactedAt:now,
     redactionOperationId:operationId,
     redactionPolicy:'RET-05'
    }
   });
  }

  return {writes,skipped};
 }

 return Object.freeze({
  CONTROL,
  LEGACY_NON_CANONICAL_COLLECTIONS,
  REDACTED_HASH_SENTINEL,
  evaluateAcademicIndependence,
  evaluateCommonPurgeImpediments,
  evaluateCpfPurgeEligibility,
  evaluateRgaPurgeEligibility,
  inventoryResidualCopies,
  planIdentifierPurge,
  executeIdentifierPurge,
  planPostRestoreSuppression,
  planCommandRequestPurge,
  planOperationalPayloadSanitization
 });
}
