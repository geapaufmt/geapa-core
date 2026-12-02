'use strict';
// Internal system worker for automatic publication of normative updates whose
// conference deadline elapsed without open contestation, automatic transition
// of published future-effective norms to VIGENTE (and future revocations/replacements),
// and synchronization of newly seated directors during open conferences.
// Browser credentials cannot invoke this executor.
const crypto=require('node:crypto');
const {Store}=require('./firestore.cjs'),{createDomain}=require('./domain.cjs');
const {fence,fail,PROJECT,EXECUTOR,ROOT}=require('./environment.cjs');
const CONTROL='institutionalNormUpdateControl/current',ACTOR='SYSTEM_NORM_PUBLICATION_CONSEQUENCE';

class NormAutomationStore extends Store{
 guard(){
  fence();const c=this.hostRead(CONTROL);
  const now=this.clock?this.clock():Date.now();
  if(c?.schemaVersion!=='institutional-norm-update-control-v1'||c.projectId!==PROJECT||c.executor!==EXECUTOR||c.enabled!==true||c.autoPublicationEnabled!==true||!Number.isSafeInteger(c.startsAt)||!Number.isSafeInteger(c.expiresAt)||now<c.startsAt||now>=c.expiresAt)fail('ACCESS_REVOKED');
  if(this.pinned&&this.pinned!==JSON.stringify(c))fail('ACCESS_REVOKED');
  this.pinned=JSON.stringify(c);this.control=c;return c;
 }
 io(raw){
  const x=JSON.parse(raw);
  if(x.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});
  if(x.kind==='normAutomaticPlan'){if(!['PUBLISH','OUTBOX','VALIDITY','SYNC_DIRECTORS'].includes(this.phase))fail('PILOT_WRITE_DENIED');this.plan=x.plan;return 'null';}
  return super.io(raw);
 }
 validateWrites(s){
  if(!s.writes.length)return;
  if(!this.plan||!['PUBLISH','OUTBOX','VALIDITY','SYNC_DIRECTORS'].includes(this.phase))fail('PILOT_WRITE_DENIED');
  const expected=new Map(this.plan.map(w=>[w.path,w]));
  if(expected.size!==this.plan.length)fail('PILOT_WRITE_DENIED');
  for(const w of s.writes){
   const e=expected.get(w.path);
   if(!e||w.mode!==(e.kind==='delete'?'delete':'set')||e.kind!=='delete'&&JSON.stringify(w.data)!==JSON.stringify(e.data))fail('PILOT_WRITE_DENIED');
   const allowed=
    /^institutionalNormInstruments\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^institutionalNormVersions\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^institutionalNormApprovals\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^institutionalNormUpdates\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^institutionalNormNotices\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    w.path==='institutionalNormNoticeIndex/active'||
    /^publicDocuments\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^normPublicationReceipts\/[a-f0-9]{32}$/.test(w.path)||
    /^normPublicationAudit\/[a-f0-9]{32}$/.test(w.path)||
    /^normPublicationOutbox\/[a-f0-9]{32}$/.test(w.path)||
    /^commandExecutorOwners\/[a-f0-9]{32}$/.test(w.path)||
    /^memberNotifications\/[a-f0-9]{32}$/.test(w.path)||
    /^memberNotificationIndexes\/[A-Za-z0-9_-]{1,48}$/.test(w.path);
   if(!allowed)fail('PILOT_WRITE_DENIED');
   expected.delete(w.path);
  }
  if(expected.size)fail('PILOT_WRITE_DENIED');
 }
}

const seal='p=>nodeWire({kind:"normAutomaticPlan",plan:[...p.sourceWrites,...p.headWrites,...p.claimWrites,...p.projectionWrites,...p.technicalWrites,...p.deletes].map(w=>({...w,data:w.kind==="delete"?null:codec.encode(w.data)}))})';

async function acquireLease(db,leaseKey,owner,now,ttlMs=30000){
 const ref=db.doc('commandLeases/'+leaseKey);
 return db.runTransaction(async tx=>{
  const snap=await tx.get(ref);
  const existing=snap.exists?snap.data():null;
  if(existing&&existing.state==='ACTIVE'&&existing.expiresAt>now&&existing.owner!==owner)return false;
  tx.set(ref,{schemaVersion:'norm-automation-lease-v1',id:leaseKey,owner,state:'ACTIVE',acquiredAt:now,expiresAt:now+ttlMs,attempts:(existing?.attempts||0)+1});
  return true;
 });
}

async function releaseLease(db,leaseKey,owner,now){
 const ref=db.doc('commandLeases/'+leaseKey);
 await db.runTransaction(async tx=>{
  const snap=await tx.get(ref);
  if(snap.exists&&snap.data()?.owner===owner)tx.set(ref,{...snap.data(),state:'RELEASED',releasedAt:now});
 }).catch(()=>{});
}

async function deliverOutbox({db,operationId,hooks={}}){
 const env=fence();if(!env.emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!/^[a-f0-9]{32}$/.test(operationId))fail('COMMAND_PAYLOAD_INVALID');
 const clock=hooks.clock||Date.now,fixedNow=Number(clock()),clockExpr='()=>'+fixedNow;
 if(!Number.isSafeInteger(fixedNow))fail('COMMAND_PAYLOAD_INVALID');
 const store=new NormAutomationStore(db,{uid:ACTOR}),domain=createDomain(raw=>store.io(raw));
 store.phase='OUTBOX';store.clock=clock;store.specializedReaders=true;
 store.beforeCommit=async()=>{await hooks.beforeOutboxCommit?.();};
 const result=await store.transaction(()=>{
  store.plan=null;
  return JSON.parse(domain.run('(x)=>f4InstitutionalNormAutomation_().deliverOutbox(nodeTx,{config:nodeConfig,clock:'+clockExpr+',sealAutomaticPlan:'+seal+'},x.operationId)',{operationId}));
 });
 return {result,metrics:store.metrics};
}

async function runUpdate({db,updateId,hooks={}}){
 const env=fence();if(!env.emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!/^[A-Za-z0-9_-]{1,48}$/.test(updateId))fail('COMMAND_PAYLOAD_INVALID');
 const clock=hooks.clock||Date.now,fixedNow=Number(clock()),clockExpr='()=>'+fixedNow;
 if(!Number.isSafeInteger(fixedNow))fail('COMMAND_PAYLOAD_INVALID');
 const leaseKey='normpub_'+crypto.createHash('sha256').update(updateId).digest('hex').slice(0,24);
 const owner='worker_'+crypto.randomUUID().replaceAll('-','').slice(0,16);
 const acquired=await acquireLease(db,leaseKey,owner,fixedNow);
 if(!acquired)return {published:{result:{state:'LEASE_BUSY',updateId}},outbox:null};
 try{
  const store=new NormAutomationStore(db,{uid:ACTOR}),domain=createDomain(raw=>store.io(raw));
  store.phase='PUBLISH';store.clock=clock;store.specializedReaders=true;
  store.beforeCommit=async()=>{
   await hooks.beforeCommit?.();
   if(clock()>=store.control.expiresAt)fail('ACCESS_REVOKED');
  };
  const pubResult=await store.transaction(()=>{
   store.plan=null;
   return JSON.parse(domain.run('(x)=>f4InstitutionalNormAutomation_().publish(nodeTx,{config:nodeConfig,clock:'+clockExpr+',sealAutomaticPlan:'+seal+'},x.updateId)',{updateId}));
  });
  await hooks.afterPublishCommit?.(pubResult);
  let outbox=null;
  if(pubResult.operationId&&['COMPLETED'].includes(pubResult.state)){
   outbox=await deliverOutbox({db,operationId:pubResult.operationId,hooks});
  }
  return {published:{result:pubResult,metrics:store.metrics},outbox};
 }finally{
  await releaseLease(db,leaseKey,owner,clock());
 }
}

async function runValidityReconcile({db,instrumentId,hooks={}}){
 const env=fence();if(!env.emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!/^[A-Za-z0-9_-]{1,48}$/.test(instrumentId))fail('COMMAND_PAYLOAD_INVALID');
 const clock=hooks.clock||Date.now,fixedNow=Number(clock()),clockExpr='()=>'+fixedNow;
 if(!Number.isSafeInteger(fixedNow))fail('COMMAND_PAYLOAD_INVALID');
 const leaseKey='normval_'+crypto.createHash('sha256').update(instrumentId).digest('hex').slice(0,24);
 const owner='worker_'+crypto.randomUUID().replaceAll('-','').slice(0,16);
 const acquired=await acquireLease(db,leaseKey,owner,fixedNow);
 if(!acquired)return {result:{state:'LEASE_BUSY',instrumentId}};
 try{
  const store=new NormAutomationStore(db,{uid:ACTOR}),domain=createDomain(raw=>store.io(raw));
  store.phase='VALIDITY';store.clock=clock;store.specializedReaders=true;
  store.beforeCommit=async()=>{
   await hooks.beforeValidityCommit?.();
   if(clock()>=store.control.expiresAt)fail('ACCESS_REVOKED');
  };
  const result=await store.transaction(()=>{
   store.plan=null;
   return JSON.parse(domain.run('(x)=>f4InstitutionalNormAutomation_().reconcileValidity(nodeTx,{config:nodeConfig,clock:'+clockExpr+',sealAutomaticPlan:'+seal+'},x.instrumentId)',{instrumentId}));
  });
  return {result,metrics:store.metrics};
 }finally{
  await releaseLease(db,leaseKey,owner,clock());
 }
}

async function runDirectorSync({db,updateId,hooks={}}){
 const env=fence();if(!env.emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!/^[A-Za-z0-9_-]{1,48}$/.test(updateId))fail('COMMAND_PAYLOAD_INVALID');
 const clock=hooks.clock||Date.now,fixedNow=Number(clock()),clockExpr='()=>'+fixedNow;
 if(!Number.isSafeInteger(fixedNow))fail('COMMAND_PAYLOAD_INVALID');
 const leaseKey='normsyn_'+crypto.createHash('sha256').update(updateId).digest('hex').slice(0,24);
 const owner='worker_'+crypto.randomUUID().replaceAll('-','').slice(0,16);
 const acquired=await acquireLease(db,leaseKey,owner,fixedNow);
 if(!acquired)return {result:{state:'LEASE_BUSY',updateId}};
 try{
  const store=new NormAutomationStore(db,{uid:ACTOR}),domain=createDomain(raw=>store.io(raw));
  store.phase='SYNC_DIRECTORS';store.clock=clock;store.specializedReaders=true;
  store.beforeCommit=async()=>{
   if(clock()>=store.control.expiresAt)fail('ACCESS_REVOKED');
  };
  const result=await store.transaction(()=>{
   store.plan=null;
   return JSON.parse(domain.run('(x)=>f4InstitutionalNormAutomation_().syncConferenceDirectors(nodeTx,{config:nodeConfig,clock:'+clockExpr+',sealAutomaticPlan:'+seal+'},x.updateId)',{updateId}));
  });
  return {result,metrics:store.metrics};
 }finally{
  await releaseLease(db,leaseKey,owner,clock());
 }
}

async function runDue({db,hooks={}}){
 const clock=hooks.clock||Date.now,fixedNow=Number(clock()),clockExpr='()=>'+fixedNow;
 if(!Number.isSafeInteger(fixedNow))fail('COMMAND_PAYLOAD_INVALID');
 const store=new NormAutomationStore(db,{uid:ACTOR}),domain=createDomain(raw=>store.io(raw));
 store.clock=clock;
 const due=await store.read(()=>JSON.parse(domain.run('()=>{const M=f4InstitutionalNormManagement_(),A=f4InstitutionalNormAutomation_(),get=p=>nodeTx.get(p).data(),now=('+clockExpr+')();M.validateControl(get(M.CONTROL),nodeConfig,now,true,false);const idx=get(M.INDEX)||{instrumentIds:[],updateIds:[]};const updates=[],openUpdates=[],pendingOutbox=[],validityInstruments=[];for(const id of idx.updateIds||[]){const u=get("institutionalNormUpdates/"+id);if(!u)continue;if(u.state==="IN_CONFERENCE"&&now>=u.conference.endsAt)updates.push(u.id);else if(u.state==="IN_CONFERENCE"&&now<u.conference.endsAt)openUpdates.push(u.id);else if(u.state==="PUBLISHED"&&u.publication?.operationId){const ob=get("normPublicationOutbox/"+u.publication.operationId);if(ob?.state==="PENDING")pendingOutbox.push(ob.operationId);}}for(const instId of idx.instrumentIds||[]){if(A.needsValidityReconcile(get,{config:nodeConfig,clock:()=>now},instId))validityInstruments.push(instId);}return {updates,openUpdates,pendingOutbox,validityInstruments};}',{})));
 const results=[];
 for(const updateId of due.updates.slice(0,20)){
  try{const r=await runUpdate({db,updateId,hooks});results.push({kind:'PUBLISH',updateId,state:r.published.result.state});}
  catch(e){results.push({kind:'PUBLISH',updateId,state:'BLOCKED',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'});}
 }
 for(const updateId of due.openUpdates.slice(0,20)){
  try{const r=await runDirectorSync({db,updateId,hooks});if(r.result.state!=='UNCHANGED')results.push({kind:'SYNC_DIRECTORS',updateId,state:r.result.state,notified:r.result.newDirectors||[]});}
  catch(e){results.push({kind:'SYNC_DIRECTORS',updateId,state:'BLOCKED',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'});}
 }
 for(const operationId of due.pendingOutbox.slice(0,20)){
  try{const r=await deliverOutbox({db,operationId,hooks});results.push({kind:'OUTBOX',operationId,state:r.result.state});}
  catch(e){results.push({kind:'OUTBOX',operationId,state:'BLOCKED',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'});}
 }
 for(const instrumentId of due.validityInstruments.slice(0,20)){
  try{const r=await runValidityReconcile({db,instrumentId,hooks});results.push({kind:'VALIDITY',instrumentId,state:r.result.state});}
  catch(e){results.push({kind:'VALIDITY',instrumentId,state:'BLOCKED',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'});}
 }
 return results;
}

module.exports={NormAutomationStore,runUpdate,deliverOutbox,runValidityReconcile,runDirectorSync,runDue};
