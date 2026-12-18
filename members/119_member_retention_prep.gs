// Technical preparation for temporal retention (RET-01..RET-08 / D1..D9).
// Enforces academic independence (D3/D4), coordinated CPF/RGA purge planning (D1/D2),
// projection invalidation (D6), tombstones & post-restore suppression (D9),
// and command/payload sanitization (D5). Strictly blocked against PROD execution here.
function f4MemberRetentionPrep_(){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),T=F.Timestamp.fromMillis,A=f4MemberAuthz_();
 const CONTROL='retentionPrepControl/current';
 const LEGACY_NON_CANONICAL_COLLECTIONS=Object.freeze(['activityPrivate','presentationPrivate','certificates']);
 const REDACTED_HASH_SENTINEL='0'.repeat(64);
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

 function validateControl(ctrl,config){
  N(ctrl&&ctrl.schemaVersion==='retention-prep-control-v1'&&ctrl.enabled===true,'PILOT_DISABLED');
  if(config?.projectId)N(ctrl.projectId===config.projectId,'PILOT_DISABLED');
  if(config?.environment==='PROD'||config?.projectId==='portal-geapa'){
   // Etapa 3D.4 never performs physical destructive retention in PROD.
   N(ctrl.prodPurgeBlocked===true,'PILOT_DISABLED');
   C.fail('RETENTION_BLOCKED');
  }
  return ctrl;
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
  else if(!courseDoc||!String(courseDoc.institution||'').trim()||!String(courseDoc.campus||'').trim()){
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

 function evaluateCpfPurgeEligibility(get,query,personId,options={}){
  N(C.id(personId),'COMMAND_PAYLOAD_INVALID');
  const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=A.load(get,personId,control);
  const state=loaded.M.derive(loaded.d,personId,loaded.h.revision,options.now||Date.now()).state;
  const cpfIds=loaded.M.rows(loaded.d,'memberIdentifiers').filter(v=>v.active&&v.kind==='CPF');
  const blockers=[];

  if(!['EGRESSO','DESLIGADO'].includes(state.state)){
   blockers.push('ACTIVE_OR_NON_TERMINAL_STATE:'+state.state);
  }
  const enrollIx=get('memberEnrollmentIndexes/'+personId);
  if(enrollIx?.activeEnrollmentId)blockers.push('ACTIVE_ENROLLMENT');
  const corrIx=get('memberProfileCorrectionIndexes/'+personId);
  if(corrIx?.activeByField&&Object.keys(corrIx.activeByField).length>0)blockers.push('ACTIVE_PROFILE_CORRECTION');
  if(options.certificationPending===true)blockers.push('CERTIFICATION_PENDING');
  if(options.activeHold===true)blockers.push('EXPLICIT_PRIVACY_HOLD');

  const reqIx=get('privacyTitularPersonIndex/'+personId);
  for(const rid of (reqIx?.requestIds||[])){
   const rq=get('privacyTitularRequests/'+rid);
   if(rq&&!['ENCAMINHADA_FLUXO_EXISTENTE','RESPONDIDA','ENCERRADA'].includes(rq.status)){
    blockers.push('OPEN_PRIVACY_REQUEST:'+rid);
   }
  }

  return {
   personId,
   state:state.state,
   status:blockers.length===0?'READY_FOR_CPF_PURGE':'BLOCKED',
   blockers,
   hasActiveCpf:cpfIds.length>0,
   preservedHistoricalAssets:{
    idPessoa:personId,
    institutionalCode:loaded.d['memberIdentities/'+personId]?.institutionalCode||null,
    linksCount:loaded.M.rows(loaded.d,'memberLinks').length,
    eventsCount:loaded.M.rows(loaded.d,'memberEvents').length
   }
  };
 }

 function planIdentifierPurge(get,query,input){
  C.exact(input,['personId','operationId','approvalRef','scopes','now','certificationPending','activeHold','approvalIds']);
  N(C.id(input.personId)&&C.op(input.operationId)&&C.id(input.approvalRef)&&Number.isSafeInteger(input.now),'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(input.scopes)&&input.scopes.length>0&&input.scopes.every(s=>['CPF','RGA'].includes(s)),'COMMAND_PAYLOAD_INVALID');

  const scopes=[...new Set(input.scopes)];
  const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=A.load(get,input.personId,control);
  const M=loaded.M,d=loaded.d,h=loaded.h;
  const derived=M.derive(d,input.personId,h.revision,input.now);
  N(['EGRESSO','DESLIGADO'].includes(derived.state.state),'RETENTION_BLOCKED');

  if(scopes.includes('CPF')){
   const cpfEval=evaluateCpfPurgeEligibility(get,query,input.personId,{now:input.now,certificationPending:input.certificationPending,activeHold:input.activeHold});
   N(cpfEval.status==='READY_FOR_CPF_PURGE','RETENTION_BLOCKED');
  }
  if(scopes.includes('RGA')){
   const acadEval=evaluateAcademicIndependence(get,input.personId);
   N(acadEval.status==='READY_FOR_RGA_PURGE','RETENTION_BLOCKED');
  }

  const allIds=M.rows(d,'memberIdentifiers');
  const targetIds=allIds.filter(v=>scopes.includes(v.kind));
  const deletes=[];
  const sets=[];
  const deletedPaths=new Set();

  for(const ident of targetIds){
   const iPath='memberIdentifiers/'+ident.id;
   deletes.push({path:iPath,kind:'delete',data:null});
   deletedPaths.add(iPath);
   // D1: Physically delete deterministic unsalted claim hash (never leave active:false hash).
   const claimPath='memberIdentifierClaims/'+C.hash({kind:ident.kind,value:ident.value});
   if(get(claimPath)){
    deletes.push({path:claimPath,kind:'delete',data:null});
   }
  }

  // D1: Sanitize registrationDigest and delete AP_<hash40> index in terminal memberAdmissionApprovals if passed.
  const approvalIds=Array.isArray(input.approvalIds)?input.approvalIds:[];
  for(const aid of approvalIds){
   N(C.id(aid),'COMMAND_PAYLOAD_INVALID');
   const apPath='memberAdmissionApprovals/'+aid;
   const ap=get(apPath);
   if(!ap)continue;
   if(ap.registrationDigest&&ap.registrationDigest!==REDACTED_HASH_SENTINEL){
    const idxPath='memberAdmissionApprovalIndexes/AP_'+String(ap.registrationDigest).slice(0,40);
    if(get(idxPath))deletes.push({path:idxPath,kind:'delete',data:null});
    sets.push({path:apPath,kind:'set',data:{...clone(ap),revision:(ap.revision||0)+1,registrationDigest:REDACTED_HASH_SENTINEL,sanitizedByRetentionOpId:input.operationId,sanitizedAt:input.now}});
   }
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
   const bRows=query({collection:'memberAuthBindings',filters:[{field:'idPessoa',op:'EQUAL',value:input.personId}],limit:10,order:[{field:'__name__',direction:'ASCENDING'}]});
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
  for(const scope of scopes){
   const tid=input.personId+'_'+scope;
   sets.push({
    path:'memberPrivacyPurgeTombstones/'+tid,
    kind:'set',
    data:{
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
    }
   });
  }

  return {
   personId:input.personId,
   operationId:input.operationId,
   scopes,
   deletedIdentifierPaths:[...deletedPaths],
   invalidatedUidCaches:[...boundUids],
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
   writtenCount:plan.sets.length
  };
 }

 // D9: Detect and re-suppress CPF/RGA fields/claims accidentally reintroduced by backup/PITR restore.
 function planPostRestoreSuppression(get,query,input){
  C.exact(input,['personId','operationId','now','approvalIds']);
  N(C.id(input.personId)&&C.op(input.operationId)&&Number.isSafeInteger(input.now),'COMMAND_PAYLOAD_INVALID');
  const activeScopes=[];
  for(const scope of ['CPF','RGA']){
   const tomb=get('memberPrivacyPurgeTombstones/'+input.personId+'_'+scope);
   if(tomb?.schemaVersion==='member-privacy-purge-tombstone-v1'&&tomb.suppressReimport===true){
    activeScopes.push(scope);
   }
  }
  if(!activeScopes.length)return {needed:false,activeScopes:[],sets:[],deletes:[]};
  const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=A.load(get,input.personId,control);
  const reintroduced=loaded.M.rows(loaded.d,'memberIdentifiers').filter(v=>activeScopes.includes(v.kind));
  const priv=get('memberPrivateProfiles/'+input.personId);
  const hasRgaRef=activeScopes.includes('RGA')&&typeof priv?.academicReference==='string'&&priv.academicReference.trim().length>0;
  if(!reintroduced.length&&!hasRgaRef){
   return {needed:false,activeScopes,sets:[],deletes:[]};
  }
  const subPlan=planIdentifierPurge(get,query,{
   personId:input.personId,
   operationId:input.operationId,
   approvalRef:'POST_RESTORE_SUPPRESSION',
   scopes:activeScopes,
   now:input.now,
   certificationPending:false,
   activeHold:false,
   approvalIds:input.approvalIds||[]
  });
  return {needed:true,activeScopes,...subPlan};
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
  const RET_05_MS=90*86400000;
  const writes=[];
  const skipped=[];

  for(const c of (docs?.corrections||[])){
   if(c.schemaVersion==='member-profile-correction-v2-redacted'){
    skipped.push({path:'memberProfileCorrections/'+c.id,reason:'ALREADY_REDACTED'});
    continue;
   }
   if(!['cpf','rga'].includes(c.field)||!['INDEFERIDA','CANCELADA','APLICADA'].includes(c.status)||!Number.isSafeInteger(c.updatedAt)||(c.updatedAt+RET_05_MS)>now){
    skipped.push({path:'memberProfileCorrections/'+c.id,reason:'NOT_ELIGIBLE_OR_WINDOW_OPEN'});
    continue;
   }
   writes.push({
    path:'memberProfileCorrections/'+c.id,
    kind:'set',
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
   if(!['COMPLETED','DECLINED','CANCELLED'].includes(e.status)||!Number.isFinite(decidedAt)||(decidedAt+RET_05_MS)>now){
    skipped.push({path:'memberEnrollments/'+e.id,reason:'NOT_ELIGIBLE_OR_WINDOW_OPEN'});
    continue;
   }
   writes.push({
    path:'memberEnrollments/'+e.id,
    kind:'set',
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
  evaluateCpfPurgeEligibility,
  planIdentifierPurge,
  executeIdentifierPurge,
  planPostRestoreSuppression,
  planCommandRequestPurge,
  planOperationalPayloadSanitization
 });
}
