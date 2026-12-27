'use strict';
const crypto=require('node:crypto');
const {ActivityStore}=require('./activity-commands.cjs');
const {encode,decode}=require('./firestore.cjs');
const {createDomain}=require('./domain.cjs');
const {authenticate,appCheckGate}=require('./auth.cjs');
const {fence,fail,EXECUTOR,PROJECT}=require('./environment.cjs');
const GCS=require('./workspace-storage.cjs');
const CONTROL='actStorageControl/current';
const CORE_SYSTEM_COUNTER='memberAdmissionCounters/ACT_'+crypto.createHash('sha256').update(JSON.stringify('CORE_SYSTEM')).digest('hex').slice(0,32);
const MAX_GUARD_HINTS=140;
function refToPath(r){
 if(!r||typeof r.kind!=='string'||typeof r.id!=='string')return null;
 const map={activity:'canonicalActivities',attendanceCollection:'activityAttendanceCollections',attendancePolicy:'activityPolicies',attachmentPolicy:'activityAttachmentPolicies',attendance:'activityAttendance',justification:'activityJustifications',activityRealization:'activityRealizations',unit:'presentationUnitHeads',presentation:'canonicalPresentations',cycle:'presentationCycles',thematic:'presentationThematicRequests',policy:'presentationPolicyReferences',requirement:'presentationMaterialRequirements',submission:'presentationMaterialSubmissions',assignment:'calendarAssignments',session:'presentationSessions',realization:'presentationRealizations',opportunity:'presentationCorrectionOpportunities',outbox:'jobOutbox',flow:'presentationFlowCases'};
 if(r.kind==='config'&&r.parent)return `presentationCycles/${r.parent}/configRevisions/${r.id}`;
 const col=map[r.kind];return col?`${col}/${r.id}`:null;
}
function peekCache(active,p){return active?.cache?.get(p)?.encoded?decode(active.cache.get(p).encoded):undefined;}
class StorageStore extends ActivityStore{
 constructor(db,identity){super(db,identity);this.allowSelfMember=true;this.guardAuthHintPaths=new Set();}
 touchHint(p){
  if(!p||typeof p!=='string')return;
  if(this.guardAuthHintPaths.size<MAX_GUARD_HINTS)this.guardAuthHintPaths.add(p);
  this.hostRead(p);
 }
 prefetchGuard(){
  const s=this.active;if(!s)return;
  if(s.cache.size===0&&this.guardAuthHintPaths.size){
   for(const p of this.guardAuthHintPaths)this.hostRead(p);
   return;
  }
  const uid=this.identity?.uid,eid=this.effectId;
  for(const p of ['activityExecutorControl/current',CONTROL,'memberAuthorityControl/MEMBERS','portalReaderControl/current','portalReaderResourceFences/activities',CORE_SYSTEM_COUNTER,eid?'jobOutbox/'+eid:null,uid?'memberAuthBindings/'+uid:null,uid?'coreDevAdmins/'+uid:null,uid?'portalUsers/'+uid:null]){
   this.touchHint(p);
  }
  const c=peekCache(s,'activityExecutorControl/current'),sc=peekCache(s,CONTROL),out=eid&&peekCache(s,'jobOutbox/'+eid),b=uid&&peekCache(s,'memberAuthBindings/'+uid);
  if(Array.isArray(c?.policyIds))for(const pid of c.policyIds.slice(0,16))this.touchHint('memberAuthzPolicies/'+pid);
  if(Array.isArray(sc?.scopeIds))for(const sid of sc.scopeIds.slice(0,8))this.touchHint('actFlowExecutorScopes/'+sid);
  const op=out?.createdByOperation;
  if(op){for(const p of ['commandExecutorOwners/'+op,'commandReceipts/'+op,'commandProvenance/'+op,'commandRequests/'+op])this.touchHint(p);}
  if(out){
   for(const r of [out.policyRef,out.targetRef,out.cycleRef,out.activityRef,out.details?.administrativeRegistration?.unitRef,out.details?.administrativeRegistration?.presentationRef])this.touchHint(refToPath(r));
  }
  if(b?.idPessoa){
   for(const p of ['memberAggregateHeads/'+b.idPessoa,'memberCurrentStates/'+b.idPessoa,'memberAuthzSubjects/'+b.idPessoa,'memberIdentities/'+b.idPessoa])this.touchHint(p);
  }
  const owner=op&&peekCache(s,'commandExecutorOwners/'+op),prov=op&&peekCache(s,'commandProvenance/'+op),head=b?.idPessoa&&peekCache(s,'memberAggregateHeads/'+b.idPessoa);
  if(owner?.routeId)this.touchHint('commandExecutorRoutes/'+owner.routeId);
  if(prov?.ticketId){this.touchHint('memberAdmissionTickets/'+prov.ticketId);this.touchHint('memberAdmissionUses/'+prov.ticketId);}
  if(Array.isArray(head?.paths))for(const hp of head.paths.slice(0,40))this.touchHint(hp);
  if(Array.isArray(prov?.authRequests))for(const q of prov.authRequests){if(q?.sourceId)this.touchHint((q.kind==='EXPLICIT'?'memberExplicitGrants/':'memberAuthzPolicies/')+q.sourceId);}
  const route=owner?.routeId&&peekCache(s,'commandExecutorRoutes/'+owner.routeId);
  if(route?.scopeId)this.touchHint('actFlowExecutorScopes/'+route.scopeId);
  const prPath=refToPath(out?.targetRef),pr=prPath&&peekCache(s,prPath);
  if(pr){for(const r of [pr.materialRequirementRef,pr.photoPolicyRef,pr.photo?.policyRef,pr.realizationRef,pr.unitRef,pr.cycleRef,pr.activityRef?.ref])this.touchHint(refToPath(r));}
  const polPath=refToPath(out?.policyRef),pol=polPath&&peekCache(s,polPath);
  if(pol?.executorRuleRef)this.touchHint(refToPath(pol.executorRuleRef));
  const unitPath=refToPath(out?.details?.administrativeRegistration?.unitRef),unit=unitPath&&peekCache(s,unitPath);
  if(unit){for(const r of [unit.presentationRef,unit.assignmentRef,unit.cycleRef])this.touchHint(refToPath(r));}
  const cyclePath=refToPath(out?.cycleRef||pr?.cycleRef||unit?.cycleRef),cyc=cyclePath&&peekCache(s,cyclePath);
  if(cyc?.currentConfigRef)this.touchHint(refToPath(cyc.currentConfigRef));
  if(Array.isArray(head?.paths)){
   for(const hp of head.paths){
    if(!hp.startsWith('memberFunctions/'))continue;
    const f=peekCache(s,hp);if(!f)continue;
    for(const p of ['memberBoardHeads/'+f.idDiretoria,'memberGovernanceBoards/'+f.idDiretoria,'memberRoleCatalog/'+f.idCargo,...(f.idTermo?['memberGovernanceTerms/'+f.idTermo]:[])])this.touchHint(p);
    const bh=peekCache(s,'memberBoardHeads/'+f.idDiretoria);
    if(Array.isArray(bh?.paths))for(const bp of bh.paths.slice(0,16)){
     this.touchHint(bp);
     const bt=bp.startsWith('memberGovernanceBoardTerms/')&&peekCache(s,bp);
     if(bt?.idTermo)this.touchHint('memberGovernanceTerms/'+bt.idTermo);
    }
   }
  }
 }
 guard(){
  this.prefetchGuard();
  const c=super.guard(),S=require('./storage-control.cjs'),s=S.check(p=>this.hostRead(p),this.identity.uid,c);
  if(this.storagePinned&&this.storagePinned!==JSON.stringify(s))fail('ACCESS_REVOKED');this.storagePinned=JSON.stringify(s);
  const containsFn=this.cycleBoundary||(this.cycleBoundary=require('./act-cycle-scope.cjs').createContains());
  const selected=S.effect(p=>this.hostRead(p),s,this.effectId,this.identity.uid,true,(get,sc,path)=>containsFn(get,sc,path,this.active));
  Object.assign(this,selected);return c;
 }
 io(raw){const parsed=JSON.parse(raw);if(parsed.kind==='pilotConfig')return JSON.stringify({root:'',shared:true,executor:EXECUTOR,settings:{commands:['THEME_REGULARIZE_ADMIN','ARTIFACT_UPLOAD_REQUEST','PHOTO_UPLOAD_REQUEST','ATTENDANCE_PROOF_UPLOAD_REQUEST','OUTBOX_CLAIM','OUTBOX_OBSERVE','OUTBOX_RECONCILE'],policyIds:this.control.policyIds,admissionsPerHour:20,jobs:[],activityAgendaDirect:false}});if(parsed.kind==='systemOperationId'){if(!/^[a-f0-9]{32}$/.test(parsed.operationId||''))fail('COMMAND_TYPE_INVALID');this.operationId=parsed.operationId;return JSON.stringify(null);}return super.io(raw);}
 validateWrites(s){
  const technical=['commandRequests','commandProvenance','commandReceipts','commandLedger','commandTombstones','commandLeases','memberAudit','commandProjectionInvalidations'],added=[];
  for(const w of s.writes){
   if(w.mode==='delete')fail('PILOT_WRITE_DENIED');const [col,id]=w.path.split('/'),d=decode(w.data),v=d.snapshot||d;
   if(col==='jobOutbox'){if(id!==this.effectId)fail('PILOT_WRITE_DENIED');continue;}
   if(technical.includes(col)){if(!this.operationId||id!==this.operationId)fail('PILOT_WRITE_DENIED');continue;}
   if(col==='memberAdmissionTickets'||col==='memberAdmissionUses'){if(d.ownerUid!=='CORE_SYSTEM'||d.operationId!==this.operationId)fail('PILOT_WRITE_DENIED');continue;}
   if(col==='memberAdmissionCounters'){if(d.uid!=='CORE_SYSTEM')fail('PILOT_WRITE_DENIED');continue;}
   if(col==='portalReaderResourceFences'||w.path==='portalReaderControl/current')continue;
   if(col==='commandReconciliation'){if(v.effectId!==this.effectId)fail('PILOT_WRITE_DENIED');added.push(w.path);continue;}
   if(col==='presentationArtifacts'||col==='activityArtifacts'){
    if(v.provider!=='GOOGLE_CLOUD_STORAGE'||v.objectId!==require('./runtime-profile.cjs').profile.prefix+this.effectId||v.accessClass!=='PRIVATE'||(this.out.targetRef.kind==='presentation'?v.presentationRef?.id!==this.out.targetRef.id:v.attendanceRef?.id!==this.out.targetRef.id))fail('PILOT_WRITE_DENIED');added.push(w.path);continue;
   }
   if(col==='presentationHistory'){if(v.operationId!==this.operationId)fail('PILOT_WRITE_DENIED');added.push(w.path);continue;}
   fail('PILOT_WRITE_DENIED');
  }
  const fresh=added.filter(p=>!this.scope.resourcePaths.includes(p));
  if(fresh.length&&!this.scope.operational){if(this.scope.resourcePaths.length+fresh.length>480)fail('SCOPE_TOO_LARGE');s.writes.push({path:this.scopePath,mode:'set',data:encode({...this.scope,revision:this.scope.revision+1,resourcePaths:[...this.scope.resourcePaths,...fresh]})});}
 }
}
const INVALID_BASE64_CHAR_RE=/[^A-Za-z0-9+/]/;
/**
 * Validates canonical padded Base64 in O(n) without regex backtracking or buffer re-encoding.
 */
function decodeCanonicalBase64(str,maxBytes=GCS.CHUNK){
 if(typeof str!=='string'||!str.length||str.length%4!==0||str.length>Math.ceil(maxBytes/3)*4)fail('COMMAND_PAYLOAD_INVALID');
 const pad=str.endsWith('==')?2:str.endsWith('=')?1:0;
 const body=pad?str.slice(0,-pad):str;
 if(INVALID_BASE64_CHAR_RE.test(body))fail('COMMAND_PAYLOAD_INVALID');
 if(pad===2&&!/[AQgw]/.test(str[str.length-3]))fail('COMMAND_PAYLOAD_INVALID');
 if(pad===1&&!/[AEIMQUYcgkosw048]/.test(str[str.length-2]))fail('COMMAND_PAYLOAD_INVALID');
 const expected=(str.length/4)*3-pad;
 const bytes=Buffer.from(str,'base64');
 if(bytes.length!==expected||bytes.length<1||bytes.length>maxBytes)fail('COMMAND_PAYLOAD_INVALID');
 return bytes;
}
function effectIdHash(id){return crypto.createHash('sha256').update('geapa-storage-effect-v1:'+id).digest('hex').slice(0,16);}
function contract(body){
 if(!body||Object.keys(body).sort().join()!=='action,request'||!['storageStart','storageStatus','storageChunk','storageFinalize'].includes(body.action))fail('COMMAND_PAYLOAD_INVALID');
 const r=body.request,keys=body.action==='storageChunk'?'contentBase64,effectRef,offset':'effectRef';
 if(!r||Object.keys(r).sort().join()!==keys||Object.keys(r.effectRef||{}).sort().join()!=='id,kind'||r.effectRef.kind!=='outbox'||!/^[a-f0-9]{32}$/.test(r.effectRef.id))fail('COMMAND_PAYLOAD_INVALID');
 return r;
}
async function transfer(options){
 const {body,db,auth,token,appCheck,appCheckToken,origin,hooks={},telemetry={},gateRecheck=null}=options,env=fence(),r=contract(body),start=performance.now();
 if(process.env.GEAPA_ACT_STORAGE_ENABLED!=='true'||!env.emulator&&Object.keys(hooks).length)fail('CONFIG_CAPABILITY_DISABLED');
 if(telemetry&&typeof telemetry==='object')telemetry.effectIdHash=effectIdHash(r.effectRef.id);
 const mMetrics={authCalls:0,authMs:0,appCheckMs:0,providerMs:0,gcsInitiateMs:0,gcsProgressMs:0,gcsChunkMs:0,gcsInspectMs:0,base64DecodeMs:0,releaseMs:0};
 const verifyAuth=async()=>{const t0=performance.now();mMetrics.authCalls++;try{return await authenticate(auth,token);}finally{mMetrics.authMs+=performance.now()-t0;}};
 const verifyBeforeWrites=gateRecheck?(tx=>gateRecheck(tx)):null;
 const verifyBeforeCommit=async()=>{const r=await verifyAuth();if(gateRecheck)await gateRecheck();return r;};
 let store=null,held=null,leaseActive=false;
 const releaseLease=async phase=>{
  if(!leaseActive||!held?.lease)return;
  leaseActive=false;
  const relStart=performance.now();
  const prevWrites=store?.beforeWrites||null,prevCommit=store?.beforeCommit||null;
  if(store){store.beforeWrites=null;store.beforeCommit=null;}
  try{await phase('release',r.effectRef,held.lease);}catch{ /* The finite lease remains recoverable after a revoked session or lost reply. */ }
  finally{if(store){store.beforeWrites=prevWrites;store.beforeCommit=prevCommit;}mMetrics.releaseMs+=performance.now()-relStart;}
 };
 const buildMetrics=()=>({...(store?.metrics||{}),...mMetrics,totalMs:performance.now()-start});
 try{
  const identity=await verifyAuth();
  store=new StorageStore(db,identity);store.effectId=r.effectRef.id;
  await store.read(()=>store.guard());
  const acStart=performance.now();await appCheckGate(appCheck,appCheckToken,store.control,origin);mMetrics.appCheckMs=performance.now()-acStart;
  const domain=createDomain(x=>store.io(x)),run=(fn,x)=>{const v=domain.run(fn,x);return v===undefined?undefined:JSON.parse(v);};run('(x)=>nodeIdentity(x)',identity);
  const phase=(name,...args)=>store.transaction(()=>decode(run('(x)=>nodeStoragePhase(x)',{name,args:encode(args)})));
  const system=(plan,extra={})=>require('./trusted-system.cjs').executeSystem(store,run,plan,hooks,extra);
  const timedProvider=async(key,fn)=>{const t0=performance.now();try{return await fn();}finally{const dt=performance.now()-t0;mMetrics[key]+=dt;mMetrics.providerMs+=dt;}};
  if(body.action==='storageStatus'){
   const snap=await store.read(()=>decode(run('(x)=>nodeStoragePhase(x)',{name:'source',args:encode([r.effectRef])})));
   const out=snap.out;
   if(out.status==='CONFIRMED')return {state:'CONFIRMED',effectRef:r.effectRef,artifactRef:out.artifactRef,metrics:buildMetrics()};
   const uri=out.workspaceReservation?.sessionUri;
   if(!uri)return {state:'UNKNOWN',effectRef:r.effectRef,metrics:buildMetrics()};
   const provStart=performance.now();const provider=await (env.emulator&&hooks.provider?hooks.provider:GCS.runtimeProvider());mMetrics.providerMs+=performance.now()-provStart;
   const plan={effectId:r.effectRef.id,objectName:out.workspaceReservation.fileId,descriptor:out.details.fileDescriptor};
   const progress=await timedProvider('gcsProgressMs',()=>provider.progress(plan,uri));
   return {...progress,effectRef:r.effectRef,chunkBytes:GCS.CHUNK,metrics:buildMetrics()};
  }
  if(body.action==='storageFinalize'){
   const snap=await store.read(()=>decode(run('(x)=>nodeStoragePhase(x)',{name:'source',args:encode([r.effectRef])})));
   const out=snap.out;
   if(out.status==='CONFIRMED')return {state:'CONFIRMED',effectRef:r.effectRef,artifactRef:out.artifactRef,metrics:buildMetrics()};
   if(out.status!=='PENDING'&&out.workspaceReservation){
    const wr=out.workspaceReservation;
    if(wr.transferLease&&wr.transferLease.until>Date.now())fail('CONFLICT','TRANSFER_IN_PROGRESS');
    if((wr.transferCalls||0)>=100)fail('SCOPE_TOO_LARGE','TRANSFER_BUDGET');
    const plan={effectId:r.effectRef.id,objectName:wr.fileId,descriptor:out.details.fileDescriptor};
    const provStart=performance.now();const provider=await (env.emulator&&hooks.provider?hooks.provider:GCS.runtimeProvider());mMetrics.providerMs+=performance.now()-provStart;
    const observation=await timedProvider('gcsInspectMs',()=>provider.inspect(plan));
    if(observation.outcome!=='CONFIRMED')return {state:'UNKNOWN',effectRef:r.effectRef,metrics:buildMetrics()};
    store.beforeWrites=verifyBeforeWrites;store.beforeCommit=()=>verifyBeforeCommit();
    try{
     if(typeof hooks.afterSystemReserve==='function'){
      await phase('digest',r.effectRef,observation);
      const z=(await phase('source',r.effectRef)).out,evidenceRef=await phase('evidence',r.effectRef,z,observation);
      const p=z.status==='UNKNOWN'?await phase('commandPlan',r.effectRef,'OUTBOX_RECONCILE',{effectRef:r.effectRef,attemptId:z.attemptId,reconciliationEvidenceRef:evidenceRef,provenOutcome:'CONFIRMED'}):await phase('commandPlan',r.effectRef,'OUTBOX_OBSERVE',{effectRef:r.effectRef,attemptId:z.attemptId,leaseFence:z.leaseFence,outcome:'CONFIRMED',evidenceRef,externalId:observation.externalId});
      await system(p);
      const done=(await phase('source',r.effectRef)).out;
      return {state:done.status,effectRef:r.effectRef,artifactRef:done.artifactRef,metrics:buildMetrics()};
     }
     const fin=await store.transaction(()=>decode(run('(x)=>nodeStorageFinalizeAtomic(x)',encode({effectRef:r.effectRef,observation,worker:'CF_GEN2_DEV_STORAGE'}))));
     if(fin.claimed&&fin.plan)await hooks.afterSystemCommit?.(fin.plan);
     return {state:fin.state,effectRef:r.effectRef,artifactRef:fin.artifactRef,metrics:buildMetrics()};
    }finally{store.beforeWrites=null;store.beforeCommit=null;}
   }
  }
  store.beforeWrites=verifyBeforeWrites;
  try{
  held=await phase('acquire',r.effectRef,crypto.randomBytes(16).toString('hex'),{includeClaimPlan:body.action==='storageStart'});
  if(held.status==='CONFIRMED'){
   return {state:'CONFIRMED',effectRef:r.effectRef,artifactRef:held.artifactRef,metrics:buildMetrics()};
  }
  leaseActive=!!held.lease;
  const plan=held.plan;
  try{
   const provStart=performance.now();const provider=await (env.emulator&&hooks.provider?hooks.provider:GCS.runtimeProvider());mMetrics.providerMs+=performance.now()-provStart;
   const needsClaim=held.status==='PENDING',needsAttempt=!held.reservation.sessionUri;
   if(needsClaim&&held.claimPlan&&body.action==='storageStart'&&typeof hooks.afterSystemReserve!=='function'){
    await system(held.claimPlan,{postPhase:{kind:'attemptAndInitiating',effectRef:r.effectRef,lease:held.lease,markInitiating:needsAttempt}});
    if(needsAttempt)held.reservation.initiationStartedAt=Date.now();
   }else{
    if(needsClaim)await system(await phase('commandPlan',r.effectRef,'OUTBOX_CLAIM',{effectRef:r.effectRef,expectedAttemptState:'PENDING'}));
    if(needsAttempt){
     if(body.action==='storageStart'&&held.reservation.initiationStartedAt){await releaseLease(phase);return {state:'UNKNOWN',reason:'SESSION_RECONCILIATION_REQUIRED',effectRef:r.effectRef,metrics:buildMetrics()};}
     await phase('attemptAndInitiating',r.effectRef,held.lease,body.action==='storageStart');
     if(body.action==='storageStart')held.reservation.initiationStartedAt=Date.now();
    }
   }
   let uri=held.reservation.sessionUri,justInitiated=false;
   if(body.action==='storageStart'&&!uri){
    const created=await timedProvider('gcsInitiateMs',()=>provider.initiate(plan));
    store.beforeCommit=()=>verifyBeforeCommit();
    await phase('saveSessionRelease',r.effectRef,held.lease,created.sessionUri);
    store.beforeCommit=null;leaseActive=false;
    uri=created.sessionUri;justInitiated=true;
   }
   if(body.action==='storageFinalize'){
    store.beforeCommit=()=>verifyBeforeCommit();
    const observation=await timedProvider('gcsInspectMs',()=>provider.inspect(plan));
    if(observation.outcome!=='CONFIRMED'){await releaseLease(phase);return {state:'UNKNOWN',effectRef:r.effectRef,metrics:buildMetrics()};}
    await phase('digest',r.effectRef,observation);
    const z=(await phase('source',r.effectRef)).out,evidenceRef=await phase('evidence',r.effectRef,z,observation);
    const p=z.status==='UNKNOWN'?await phase('commandPlan',r.effectRef,'OUTBOX_RECONCILE',{effectRef:r.effectRef,attemptId:z.attemptId,reconciliationEvidenceRef:evidenceRef,provenOutcome:'CONFIRMED'}):await phase('commandPlan',r.effectRef,'OUTBOX_OBSERVE',{effectRef:r.effectRef,attemptId:z.attemptId,leaseFence:z.leaseFence,outcome:'CONFIRMED',evidenceRef,externalId:observation.externalId});
    await system(p);
    const done=(await phase('source',r.effectRef)).out;
    await releaseLease(phase);
    return {state:done.status,effectRef:r.effectRef,artifactRef:done.artifactRef,metrics:buildMetrics()};
   }
   if(!uri){await releaseLease(phase);return {state:'UNKNOWN',effectRef:r.effectRef,metrics:buildMetrics()};}
   let progress=justInitiated?{state:'UPLOADING',offset:0}:null;
   if(body.action==='storageChunk'){
    if(!Number.isSafeInteger(r.offset)||r.offset<0)fail('COMMAND_PAYLOAD_INVALID');
    const b64Start=performance.now();const bytes=decodeCanonicalBase64(r.contentBase64,GCS.CHUNK);mMetrics.base64DecodeMs=performance.now()-b64Start;
    if(r.offset%262144||r.offset+bytes.length>plan.descriptor.size||(r.offset+bytes.length<plan.descriptor.size&&bytes.length%262144))fail('VALIDATION_ERROR');
    if(r.offset===0&&plan.descriptor?.mime&&!GCS.hasValidMagicBytes(bytes.subarray(0,16),plan.descriptor.mime))fail('VALIDATION_ERROR');
    const chunkRes=await timedProvider('gcsChunkMs',()=>provider.chunk(plan,uri,r.offset,bytes));
    if(chunkRes?.state==='UPLOADED'){progress={state:'UPLOADED',offset:plan.descriptor.size};}
    else if(chunkRes?.state==='UPLOADING'&&Number.isSafeInteger(chunkRes.offset)&&chunkRes.offset>=r.offset+bytes.length){progress={state:'UPLOADING',offset:chunkRes.offset};}
    else{
     progress=await timedProvider('gcsProgressMs',()=>provider.progress(plan,uri));
     if(progress.state!=='UPLOADED'&&(progress.offset===null||progress.offset<r.offset+bytes.length))fail('REVISION_CONFLICT');
    }
   }else if(!progress){
    progress=await timedProvider('gcsProgressMs',()=>provider.progress(plan,uri));
   }
   await releaseLease(phase);
   return {...progress,effectRef:r.effectRef,chunkBytes:GCS.CHUNK,metrics:buildMetrics()};
  }finally{
   store.beforeWrites=null;store.beforeCommit=null;
   await releaseLease(phase);
  }
  }finally{store.beforeWrites=null;store.beforeCommit=null;}
 }finally{
  if(telemetry&&typeof telemetry==='object'){
   Object.assign(telemetry,buildMetrics());
  }
 }
}
module.exports={StorageStore,CONTROL,contract,decodeCanonicalBase64,effectIdHash,transfer};
