'use strict';
const crypto=require('node:crypto');
const {Store,encode,decode}=require('./firestore.cjs');
const {createDomain}=require('./domain.cjs');
const {authenticate,appCheckGate}=require('./auth.cjs');
const {fence,fail,PROJECT,EXECUTOR,ROOT}=require('./environment.cjs');
const {resolveValidatedRouteForAction}=require('./canonical-catalogs.cjs');

const CONTROL='institutionalManifestationControl/current';
const ACTIONS=['documentManifestationStatus','documentManifestationRecord','documentManifestationHistory','documentManifestationSummary','documentManifestationAttachment'];
const SUMMARY_PAGE_SIZE=500;
const SUMMARY_MAX_PAGES=10;
const FALLBACK_APP_CHECK_CONTROLS=[CONTROL,'projectionRecoveryControl/current','memberExecutorControl/current','institutionalNormUpdateControl/current','activityExecutorControl/current'];

async function scanCollection(baseQuery,store,pageSize=SUMMARY_PAGE_SIZE,maxPages=SUMMARY_MAX_PAGES){
 const docs=[];
 let cursor=null,truncated=false;
 for(let page=0;page<maxPages;page++){
  let q=baseQuery.orderBy('__name__');
  if(cursor)q=q.startAfter(cursor);
  const snap=await q.limit(pageSize).get();
  store.metrics.sdkCalls+=1;
  const pageDocs=snap.docs||[];
  docs.push(...pageDocs);
  if(pageDocs.length<pageSize){
   truncated=false;
   break;
  }
  cursor=pageDocs[pageDocs.length-1];
  if(page===maxPages-1){
   const probe=await baseQuery.orderBy('__name__').startAfter(cursor).limit(1).get();
   store.metrics.sdkCalls+=1;
   truncated=(probe.docs||[]).length>0;
  }
 }
 return {docs,truncated};
}

// Single authoritative gate catalog loaded straight from Core (no duplicated manual allowlists).
const bootGateDomain=createDomain(()=>{throw Error('UNEXPECTED_IO');});
const GATE_CATALOG=Object.freeze(JSON.parse(bootGateDomain.run('()=>f4DocumentManifestationGate_().catalog()')));

function isFastAllowed(action,request){
 if(!action||typeof action!=='string')return false;
 return JSON.parse(bootGateDomain.run('(p)=>f4DocumentManifestationGate_().isFastAllowed(p.action,p.request)',{action,request:request??null}));
}

class ManifestationStore extends Store{
 constructor(db,identity,options={}){
  super(db,identity);
  this.specializedReaders=true;
  this.queryConcurrency=4;
  this.allowInert=options.allowInert===true;
  this.gateMode=options.gateMode===true;
 }
 guard(){
  const c=this.hostRead(CONTROL);
  if(!c||c.schemaVersion!=='institutional-manifestation-control-v1'||c.projectId!==PROJECT||c.executor!==EXECUTOR||c.appCheck?.mode!=='REQUIRED'){
   if(this.allowInert)return null;
   fail('PILOT_DISABLED');
  }
  if(c.enabled!==true){
   if(this.allowInert)return null;
   fail('PILOT_DISABLED');
  }
  if(this.pinned&&JSON.stringify(c)!==this.pinned)fail('ACCESS_REVOKED');
  this.pinned=JSON.stringify(c);
  this.control=c;
  return c;
 }
 io(raw){
  const x=JSON.parse(raw);
  if(x.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});
  if(x.kind==='manifestationPlan'){
   if(this.action!=='documentManifestationRecord'||this.gateMode)fail('PILOT_WRITE_DENIED');
   this.plan=x.plan;
   return 'null';
  }
  return super.io(raw);
 }
 validateWrites(s){
  if(!s.writes.length)return;
  if(this.gateMode||this.action!=='documentManifestationRecord'||!this.plan||!/^[a-f0-9]{32}$/.test(this.operationId||''))fail('PILOT_WRITE_DENIED');
  const expected=new Map(this.plan.map(w=>[w.path,w]));
  if(expected.size!==this.plan.length)fail('PILOT_WRITE_DENIED');
  const ratePath='documentManifestationRate/'+crypto.createHash('sha256').update(JSON.stringify({kind:'DOC_MANIFESTATION_RATE_UID_V1',uid:this.identity.uid})).digest('hex').slice(0,32);
  let hasReceipt=false,hasOwner=false,hasAudit=false;
  for(const w of s.writes){
   const e=expected.get(w.path);
   if(!e||w.mode!=='set'||JSON.stringify(w.data)!==JSON.stringify(e.data))fail('PILOT_WRITE_DENIED');
   const allowed=w.path===ratePath||
    /^memberDocumentManifestations\/[a-f0-9]{32}$/.test(w.path)||
    /^memberDocumentManifestationIndexes\/[A-Za-z0-9_-]{1,64}$/.test(w.path)||
    w.path==='commandExecutorOwners/'+this.operationId||
    w.path==='documentManifestationReceipts/'+this.operationId||
    w.path==='documentManifestationAudit/'+this.operationId;
   if(!allowed)fail('PILOT_WRITE_DENIED');
   if(w.path==='documentManifestationReceipts/'+this.operationId)hasReceipt=true;
   if(w.path==='commandExecutorOwners/'+this.operationId)hasOwner=true;
   if(w.path==='documentManifestationAudit/'+this.operationId)hasAudit=true;
   if(w.path==='documentManifestationReceipts/'+this.operationId||w.path==='commandExecutorOwners/'+this.operationId||w.path==='documentManifestationAudit/'+this.operationId){
    if(this.hostRead(w.path))fail('OPERATION_CONFLICT');
    if(w.path!=='documentManifestationAudit/'+this.operationId){
     const d=decode(w.data);
     if(d.ownerUid!==this.identity.uid||d.executor!==EXECUTOR)fail('OPERATION_CONFLICT');
    }
   }
   expected.delete(w.path);
  }
  if(expected.size||!hasReceipt||!hasOwner||!hasAudit)fail('PILOT_WRITE_DENIED');
 }
}

function resolveAppCheckControl(store,ctrl){
 if(ctrl?.appCheck?.mode==='REQUIRED'&&Array.isArray(ctrl.appCheck.appIds))return ctrl;
 for(const path of FALLBACK_APP_CHECK_CONTROLS){
  const c=store.hostRead(path);
  if(c?.projectId===PROJECT&&c?.appCheck?.mode==='REQUIRED'&&Array.isArray(c.appCheck.appIds)&&c.appCheck.appIds.length){
   return c;
  }
 }
 return null;
}

async function handleManifestations({db,auth,appCheck,token,appCheckToken,origin,body,hooks={},telemetry=null}){
 const started=performance.now();
 if(!fence().emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!body||Object.keys(body).sort().join()!=='action,request'||!ACTIONS.includes(body.action)||!body.request||typeof body.request!=='object'||Array.isArray(body.request))fail('COMMAND_TYPE_INVALID');
 if(telemetry&&typeof telemetry==='object')telemetry.route=resolveValidatedRouteForAction(body.action,null)||'/document-manifestations';

 const identity=await authenticate(auth,token);
 const allowInert=body.action!=='documentManifestationRecord';
 const store=new ManifestationStore(db,identity,{allowInert});
 store.action=body.action;
 store.operationId=body.request?.operationId;
 const domain=createDomain(x=>store.io(x));
 const clockExpr=hooks.clock?'()=>'+Number(hooks.clock()):'Date.now';
 const run=(fn,x)=>JSON.parse(domain.run(fn,x));
 run('(x)=>{nodeIdentity(x);return null}',identity);

 // Pre-read control (with App Check fallback when manifestation control is disabled/absent).
 let ctrl=null;
 let appCheckCtrl=null;
 await store.read(()=>{
  ctrl=store.guard();
  appCheckCtrl=resolveAppCheckControl(store,ctrl);
 });
 store.appCheckControl=appCheckCtrl;
 if(appCheckCtrl){
  await appCheckGate(appCheck,appCheckToken,appCheckCtrl,origin);
 }else if(body.action!=='documentManifestationStatus'){
  fail(ctrl?'APP_CHECK_REQUIRED':(body.action==='documentManifestationRecord'?'PILOT_DISABLED':'APP_CHECK_REQUIRED'));
 }
 if(!ctrl&&body.action==='documentManifestationRecord'){
  fail('PILOT_DISABLED');
 }

 store.beforeCommit=async()=>{
  await hooks.beforeCommit?.();
  await authenticate(auth,token);
  const gateTarget=store.control||store.appCheckControl;
  if(gateTarget)await appCheckGate(appCheck,appCheckToken,gateTarget,origin);
 };

 let result;
 if(body.action==='documentManifestationRecord'){
  if(Object.keys(body.request).length===0)fail('COMMAND_PAYLOAD_INVALID');
  result=await store.transaction(()=>{
   store.plan=null;
   return run('(input)=>{const DM=f4DocumentManifestations_();return DM.record(nodeTx,{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+',sealManifestationPlan:p=>__io(JSON.stringify({kind:"manifestationPlan",plan:[...p.sourceWrites,...p.projectionWrites,...p.technicalWrites].map(w=>({...w,data:w.kind==="delete"?null:f4Firestore_().encode(w.data)}))}))},input);}',body.request);
  });
 }else if(body.action==='documentManifestationAttachment'){
  const q=body.request;
  if(!q||Object.keys(q).sort().join()!=='fileId,instrumentId,versionId')fail('COMMAND_PAYLOAD_INVALID');
  const readAuthz=()=>run('(q)=>{const get=p=>nodeTx.get(p).data(),C=f4Core_();C.need(('+clockExpr+')()<nodeActor.expiresAt,"ACCESS_REVOKED");return f4DocumentManifestations_().authorizeAttachment(get,{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+'},('+clockExpr+')(),q);}',q);
  const d=await store.read(readAuthz);
  const g=fence().emulator&&hooks.pdfProvider?hooks.pdfProvider:await require('./workspace-storage.cjs').runtimeProvider();
  const files=require('./institutional-files.cjs');
  const p=files.plan(d),found=await g.inspect(p);
  if(found.outcome!=='CONFIRMED'||found.sha256!==d.sha256)fail('RECONCILIATION_REQUIRED');
  const bytes=await g.downloadRange(p,found.versionId,0,d.size);
  if(files.sha(bytes)!==d.sha256)fail('RECONCILIATION_REQUIRED');
  await authenticate(auth,token);
  await appCheckGate(appCheck,appCheckToken,store.control||store.appCheckControl,origin);
  if(JSON.stringify(await store.read(readAuthz))!==JSON.stringify(d))fail('REVISION_CONFLICT');
  result={name:d.name,mime:d.mime,size:d.size,sha256:d.sha256,contentBase64:bytes.toString('base64')};
 }else if(body.action==='documentManifestationSummary'){
  if(Object.keys(body.request).length!==0)fail('COMMAND_PAYLOAD_INVALID');
  await db.runTransaction(async tx=>{
   return store.evaluate(()=>run('()=>{const get=p=>nodeTx.get(p).data();return f4DocumentManifestations_().authorizeSummary(get,{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+'},('+clockExpr+')());}',null),tx);
  },{readOnly:true});
  if(!ctrl){
   const nowTs=hooks.clock?Number(hooks.clock()):Date.now();
   result={schemaVersion:'document-manifestation-summary-v1',enabled:false,blockingEnforced:false,evaluatedAt:nowTs,denominatorScope:'BOUND_IDENTITIES_AND_ACTIVE_ENROLLMENTS',truncated:false,itemsByInstrument:{}};
  }else{
   const colPath=name=>(ROOT?ROOT+'/':'')+name;
   const pageSize=hooks.summaryPageSize||SUMMARY_PAGE_SIZE;
   const maxPages=hooks.summaryMaxPages||SUMMARY_MAX_PAGES;
   const [bScan,sScan,sessScan,iScan,rScan]=await Promise.all([
    scanCollection(db.collection(colPath('memberAuthBindings')),store,pageSize,maxPages),
    scanCollection(db.collection(colPath('memberCurrentStates')),store,pageSize,maxPages),
    scanCollection(db.collection(colPath('memberEnrollmentSessions')),store,pageSize,maxPages),
    scanCollection(db.collection(colPath('memberDocumentManifestationIndexes')),store,pageSize,maxPages),
    scanCollection(db.collection(colPath('memberDocumentManifestations')),store,pageSize,maxPages)
   ]);
   const activeBindingDocs=bScan.docs.filter(d=>d.data()?.active===true);
   const historicalUidMap=bScan.docs.map(d=>d.data()).filter(b=>b&&typeof b.uid==='string'&&typeof b.idPessoa==='string').map(b=>[b.uid,b.idPessoa]);
   const scanData={
    bindings:activeBindingDocs.map(d=>encode(d.data())),
    states:sScan.docs.map(d=>encode(d.data())),
    sessions:sessScan.docs.map(d=>encode(d.data())),
    indexes:iScan.docs.map(d=>encode(d.data())),
    records:rScan.docs.map(d=>encode(d.data()))
   };
   const stateByPid=new Map((sScan.docs||[]).map(d=>[d.data()?.idPessoa,d]).filter(([pid])=>Boolean(pid)).map(([pid,d])=>[pid,encode(d.data())]));
   const batchSize=hooks.summarySubjectBatchSize||35;
   const resolvedSubjects=[];
   for(let offset=0;offset<scanData.bindings.length;offset+=batchSize){
    const chunkBindings=scanData.bindings.slice(offset,offset+batchSize);
    const chunkPids=new Set(chunkBindings.map(b=>decode(b)?.idPessoa).filter(Boolean));
    const chunkStates=[];
    for(const pid of chunkPids){const st=stateByPid.get(pid);if(st)chunkStates.push(st);}
    const chunkSubjects=await db.runTransaction(async tx=>{
     return store.evaluate(()=>run('(sd)=>{const D=f4Firestore_().decode,get=p=>nodeTx.get(p).data();return f4DocumentManifestations_().resolveSummarySubjects(get,{bindings:sd.bindings.map(D),states:sd.states.map(D)},{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+'},('+clockExpr+')());}',{bindings:chunkBindings,states:chunkStates}),tx);
    },{readOnly:true});
    resolvedSubjects.push(...chunkSubjects);
   }
   if(scanData.sessions.length){
    for(let offset=0;offset<scanData.sessions.length;offset+=batchSize){
     const chunkSessions=scanData.sessions.slice(offset,offset+batchSize);
     const sessionSubjects=await db.runTransaction(async tx=>{
      return store.evaluate(()=>run('(sd)=>{const D=f4Firestore_().decode,get=p=>nodeTx.get(p).data();return f4DocumentManifestations_().resolveSummarySubjects(get,{bindings:[],states:[],sessions:sd.sessions.map(D)},{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+'},('+clockExpr+')());}',{sessions:chunkSessions}),tx);
     },{readOnly:true});
     const seenKeys=new Set(resolvedSubjects.map(s=>s.subjectKey));
     for(const ss of sessionSubjects){
      if(!seenKeys.has(ss.subjectKey)){
       seenKeys.add(ss.subjectKey);
       resolvedSubjects.push(ss);
      }
     }
    }
   }
   result=await db.runTransaction(async tx=>{
    return store.evaluate(()=>run('(sd)=>{const D=f4Firestore_().decode,get=p=>nodeTx.get(p).data();return f4DocumentManifestations_().computeSummary(get,{resolvedSubjects:sd.resolvedSubjects,indexes:sd.indexes.map(D),records:sd.records.map(D),historicalUidMap:sd.historicalUidMap},{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+'},('+clockExpr+')());}',{resolvedSubjects,indexes:scanData.indexes,records:scanData.records,historicalUidMap}),tx);
   },{readOnly:true});
   result={...result,truncated:bScan.truncated||sScan.truncated||sessScan.truncated||iScan.truncated||rScan.truncated};
  }
 }else{
  if(Object.keys(body.request).length!==0)fail('COMMAND_PAYLOAD_INVALID');
  const includeHistory=body.action==='documentManifestationHistory';
  result=await db.runTransaction(async tx=>{
   return store.evaluate(()=>run('(inc)=>{const get=p=>nodeTx.get(p).data();return f4DocumentManifestations_().evaluateStatus(get,{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+'},('+clockExpr+')(),inc);}',includeHistory),tx);
  },{readOnly:true});
  if(body.action==='documentManifestationHistory'&&result&&typeof result==='object'){
   result={
    schemaVersion:'document-manifestation-history-v1',
    enabled:result.enabled,
    blockingEnforced:result.blockingEnforced,
    evaluatedAt:result.evaluatedAt,
    timezone:result.timezone,
    subject:result.subject,
    history:result.history,
    activeDocuments:result.activeDocuments
   };
  }
 }

 return {
  result,
  metrics:{
   reads:store.metrics.reads,
   writes:store.metrics.writes,
   sdkCalls:store.metrics.sdkCalls,
   transactions:store.metrics.transactions,
   transactionAttempts:store.metrics.transactionAttempts,
   discoveryRounds:store.metrics.discoveryRounds,
   totalMs:Math.round(performance.now()-started)
  }
 };
}

// Canonical server-side proportional gate invoked by index.cjs dispatch().
// Zero extra overhead when request is unconditionally allowed or when control is absent/disabled/non-blocking.
// Returns { allowed, blockingEnforced, recheck } so executors also close commit-time TOCTOU windows.
async function enforceAccessGate({db,auth,appCheck,token,appCheckToken,origin,body,hooks={}}){
 const action=body?.action,request=body?.request;
 if(!action||isFastAllowed(action,request)){
  return {allowed:true,blockingEnforced:false,recheck:async()=>{}};
 }
 const evaluateCurrentGate=async(tx=null)=>{
  const ctrlRef=db.doc((ROOT?ROOT+'/':'')+CONTROL);
  const snap=await (tx?tx.get(ctrlRef):ctrlRef.get());
  const raw=snap?.exists?snap.data():null;
  if(!raw||raw.schemaVersion!=='institutional-manifestation-control-v1'||raw.projectId!==PROJECT||raw.executor!==EXECUTOR||raw.enabled!==true||raw.blockingEnforced!==true){
   return {allowed:true,blockingEnforced:false};
  }
  const identity=await authenticate(auth,token);
  const store=new ManifestationStore(db,identity,{allowInert:true,gateMode:true});
  store.action=action;
  const domain=createDomain(x=>store.io(x));
  const clockExpr=hooks.clock?'()=>'+Number(hooks.clock()):'Date.now';
  const run=(fn,x)=>JSON.parse(domain.run(fn,x));
  run('(x)=>{nodeIdentity(x);return null}',identity);
  if(tx){
   const gateState=await store.evaluate(()=>run('(p)=>{const get=path=>nodeTx.get(path).data(),DM=f4DocumentManifestations_();const c=DM.validateControl(get(DM.CONTROL),nodeConfig,'+clockExpr+'(),true);if(!c||c.blockingEnforced!==true)return {blockingEnforced:false,ctrl:null};f4DocumentManifestationGate_().checkAccess(get,{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+'},p.action,p.request,('+clockExpr+')());return {blockingEnforced:true,ctrl:c};}',{action,request}),tx);
   if(!gateState||gateState.blockingEnforced!==true)return {allowed:true,blockingEnforced:false};
   await appCheckGate(appCheck,appCheckToken,gateState.ctrl,origin);
   return {allowed:true,blockingEnforced:true};
  }
  let ctrl=null;
  await store.read(()=>{ctrl=store.guard();});
  if(!ctrl||ctrl.blockingEnforced!==true)return {allowed:true,blockingEnforced:false};
  await appCheckGate(appCheck,appCheckToken,ctrl,origin);
  await db.runTransaction(async rtx=>{
   return store.evaluate(()=>run('(p)=>{const get=path=>nodeTx.get(path).data();return f4DocumentManifestationGate_().checkAccess(get,{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+'},p.action,p.request,('+clockExpr+')());}',{action,request}),rtx);
  },{readOnly:true});
  return {allowed:true,blockingEnforced:true};
 };
 const initial=await evaluateCurrentGate();
 return {
  ...initial,
  recheck:async(tx=null)=>{await evaluateCurrentGate(tx);}
 };
}

module.exports={ACTIONS,GATE_CATALOG,isFastAllowed,ManifestationStore,handleManifestations,enforceAccessGate};
