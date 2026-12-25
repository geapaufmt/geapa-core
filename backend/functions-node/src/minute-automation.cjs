'use strict';
// Internal system worker for automatic archiving of minutes whose absent
// acknowledgment deadline expired, plus approaching-deadline reminders.
// Browser credentials cannot invoke this executor.
const crypto=require('node:crypto');
const {Store}=require('./firestore.cjs'),{createDomain}=require('./domain.cjs');
const {fence,fail,PROJECT,EXECUTOR,ROOT}=require('./environment.cjs');
const CONTROL='institutionalMinuteAutomationControl/current',ACTOR='SYSTEM_MINUTE_AUTO_ARCHIVE';

class MinuteAutomationStore extends Store{
 guard(){
  fence();const c=this.hostRead(CONTROL),g=this.hostRead('institutionalGovernanceControl/current');
  const now=this.clock?this.clock():Date.now();
  const toMs=v=>typeof v==='number'?v:(v&&typeof v==='object'&&Number.isSafeInteger(v._seconds)?v._seconds*1000+Math.floor((v._nanoseconds||0)/1e6):NaN);
  const gStart=toMs(g?.startsAt),gEnd=toMs(g?.expiresAt);
  const gLive=g?.enabled===true&&g.minutesV1Enabled===true&&g.minutesAbsentAckAutoArchiveEnabled===true&&g.projectId===PROJECT&&g.executor===EXECUTOR&&g.publicationEnabled===false&&g.formalApprovalEnabled===false&&g.appCheck?.mode==='REQUIRED'&&Number.isSafeInteger(gStart)&&gStart<=now&&(g.availabilityMode==='PERMANENT'?g.expiresAt===null:(Number.isSafeInteger(gEnd)&&now<gEnd));
  if(c?.schemaVersion!=='minute-automation-control-v1'||c.projectId!==PROJECT||c.executor!==EXECUTOR||c.enabled!==true||c.autoArchiveEnabled!==true||!Number.isSafeInteger(c.startsAt)||!Number.isSafeInteger(c.expiresAt)||now<c.startsAt||now>=c.expiresAt||!gLive)fail('ACCESS_REVOKED');
  const snap=JSON.stringify({c,g});
  if(this.pinned&&this.pinned!==snap)fail('ACCESS_REVOKED');
  this.pinned=snap;this.control=c;this.govControl=g;this.govExpiresAt=g.availabilityMode==='PERMANENT'?Infinity:gEnd;return c;
 }
 io(raw){
  const x=JSON.parse(raw);
  if(x.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});
  if(x.kind==='minuteAutomaticPlan'){if(!['ARCHIVE','REMIND','NOTIFY_FAILURE','DOCUMENT'].includes(this.phase))fail('PILOT_WRITE_DENIED');this.plan=x.plan;return 'null';}
  if(x.kind==='minuteDocument'){
   if(this.phase!=='ARCHIVE'||x.record?.minutes?.state!=='ARCHIVED')fail('PILOT_WRITE_DENIED');
   const pdf=require('./minute-pdf.cjs').renderMinutePdf(x.record),G=require('./workspace-storage.cjs');
   const descriptor={renderer:pdf.renderer,sourceHash:pdf.sourceHash,sha256:pdf.sha256,size:pdf.size,storage:x.storage?'PRIVATE_STORAGE':'ON_DEMAND',objectName:x.storage?G.PREFIX+pdf.sha256.slice(0,32):null,bucket:x.storage?G.BUCKET:null};
   this.pendingPdf=x.storage?{pdf,descriptor}:null;
   return JSON.stringify(descriptor);
  }
  return super.io(raw);
 }
 validateWrites(s){
  if(!s.writes.length)return;
  if(!this.plan||!['ARCHIVE','REMIND','NOTIFY_FAILURE','DOCUMENT'].includes(this.phase))fail('PILOT_WRITE_DENIED');
  const expected=new Map(this.plan.map(w=>[w.path,w]));
  if(expected.size!==this.plan.length)fail('PILOT_WRITE_DENIED');
  for(const w of s.writes){
   const e=expected.get(w.path);
   if(!e||w.mode!==(e.kind==='delete'?'delete':'set')||e.kind!=='delete'&&JSON.stringify(w.data)!==JSON.stringify(e.data))fail('PILOT_WRITE_DENIED');
   const allowed=
    w.path==='institutionalGovernanceDrafts/current'||
    w.path==='institutionalGovernanceHistory/current'||
    /^commandExecutorOwners\/[a-f0-9]{32}$/.test(w.path)||
    /^minuteAutomaticReceipts\/[a-f0-9]{32}$/.test(w.path)||
    /^minuteAutomaticAudit\/[a-f0-9]{32}$/.test(w.path)||
    /^minuteAutomaticDocumentOutbox\/[a-f0-9]{32}$/.test(w.path)||
    /^memberNotifications\/[a-f0-9]{32}$/.test(w.path)||
    /^memberNotificationIndexes\/[A-Za-z0-9_-]{1,48}$/.test(w.path);
   if(!allowed)fail('PILOT_WRITE_DENIED');
   expected.delete(w.path);
  }
  if(expected.size)fail('PILOT_WRITE_DENIED');
 }
}

const seal='p=>nodeWire({kind:"minuteAutomaticPlan",plan:[...p.sourceWrites,...p.headWrites,...p.claimWrites,...p.projectionWrites,...p.technicalWrites,...p.deletes].map(w=>({...w,data:w.kind==="delete"?null:codec.encode(w.data)}))})';

async function acquireLease(db,leaseKey,owner,now,ttlMs=30000){
 const ref=db.doc('commandLeases/'+leaseKey);
 return db.runTransaction(async tx=>{
  const snap=await tx.get(ref);
  const existing=snap.exists?snap.data():null;
  if(existing&&existing.state==='ACTIVE'&&existing.expiresAt>now&&existing.owner!==owner)return false;
  tx.set(ref,{schemaVersion:'minute-automation-lease-v1',id:leaseKey,owner,state:'ACTIVE',acquiredAt:now,expiresAt:now+ttlMs,attempts:(existing?.attempts||0)+1});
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

async function deliverDocument({db,operationId,hooks={}}){
 const env=fence();if(!env.emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!/^[a-f0-9]{32}$/.test(operationId))fail('COMMAND_PAYLOAD_INVALID');
 const clock=hooks.clock||Date.now,fixedNow=Number(clock()),clockExpr='()=>'+fixedNow;
 const store=new MinuteAutomationStore(db,{uid:ACTOR}),domain=createDomain(raw=>store.io(raw));
 store.phase='DOCUMENT';store.clock=clock;store.specializedReaders=true;
 const job=await store.read(()=>JSON.parse(domain.run('(x)=>f4MinuteAutomation_().document(nodeTx,{config:nodeConfig,clock:'+clockExpr+',sealAutomaticPlan:'+seal+'},x.operationId,null)',{operationId})));
 if(job.state==='NONE'||job.state==='COMPLETED')return {state:job.state};
 const pdf=require('./minute-pdf.cjs').renderMinutePdf(job.record),d=job.descriptor;
 if(pdf.sha256!==d.sha256||pdf.sourceHash!==d.sourceHash||pdf.size!==d.size)fail('RECONCILIATION_REQUIRED');
 const p={effectId:d.sha256.slice(0,32),objectName:d.objectName,descriptor:{name:'ata.pdf',mime:'application/pdf',size:d.size,sha256:d.sha256}};
 const g=hooks.pdfProvider||await require('./workspace-storage.cjs').runtimeProvider();
 let found=await g.inspect(p);
 if(found.outcome!=='CONFIRMED'){
  try{const u=await g.initiate(p);await g.chunk(p,u.sessionUri,0,pdf.bytes);}catch(error){found=await g.inspect(p);if(found.outcome!=='CONFIRMED')throw error;}
  found=await g.inspect(p);
 }
 if(found.outcome!=='CONFIRMED'||found.sha256!==d.sha256)fail('RECONCILIATION_REQUIRED');
 const res=await store.transaction(()=>{store.plan=null;return JSON.parse(domain.run('(x)=>f4MinuteAutomation_().document(nodeTx,{config:nodeConfig,clock:'+clockExpr+',sealAutomaticPlan:'+seal+'},x.operationId,x.proof)',{operationId,proof:{sha256:found.sha256,versionId:found.versionId}}));});
 return {state:res.state};
}

async function runRecord({db,id,hooks={}}){
 const env=fence();if(!env.emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!/^GOV_[a-f0-9]{32}$/.test(id))fail('COMMAND_PAYLOAD_INVALID');
 const clock=hooks.clock||Date.now,fixedNow=Number(clock()),clockExpr='()=>'+fixedNow;
 if(!Number.isSafeInteger(fixedNow))fail('COMMAND_PAYLOAD_INVALID');
 const leaseKey='minarch_'+crypto.createHash('sha256').update(id).digest('hex').slice(0,24);
 const owner='worker_'+crypto.randomUUID().replaceAll('-','').slice(0,16);
 if(!await acquireLease(db,leaseKey,owner,fixedNow))return {state:'LEASE_BUSY',recordId:id};
 try{
  const store=new MinuteAutomationStore(db,{uid:ACTOR}),domain=createDomain(raw=>store.io(raw));
  store.phase='ARCHIVE';store.clock=clock;store.specializedReaders=true;
  store.beforeCommit=async()=>{await hooks.beforeCommit?.();const t=clock();if(t>=store.control.expiresAt||t>=store.govExpiresAt)fail('ACCESS_REVOKED');};
  let archResult;
  try{
   archResult=await store.transaction(()=>{
    store.plan=null;store.pendingPdf=null;
    return JSON.parse(domain.run('(x)=>f4MinuteAutomation_().archive(nodeTx,{config:nodeConfig,clock:'+clockExpr+',sealAutomaticPlan:'+seal+',renderDocument:(record,storage)=>nodeWire({kind:"minuteDocument",record,storage})},x.id)',{id}));
   });
  }catch(e){
   const code=/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR';
   if(['COMPOSITION_CHANGED','CONTENT_VERSION_CONFLICT','SCOPE_TOO_LARGE'].includes(code)){
    const nStore=new MinuteAutomationStore(db,{uid:ACTOR}),nDomain=createDomain(raw=>nStore.io(raw));
    nStore.phase='NOTIFY_FAILURE';nStore.clock=clock;nStore.specializedReaders=true;
    await nStore.transaction(()=>{nStore.plan=null;return nDomain.run('(x)=>f4MinuteAutomation_().notifyFailure(nodeTx,{config:nodeConfig,clock:'+clockExpr+',sealAutomaticPlan:'+seal+'},x.id,x.code)',{id,code});}).catch(()=>{});
   }
   throw e;
  }
  await hooks.afterCommit?.(archResult);
  if(archResult.operationId&&archResult.minuteState==='ARCHIVED'){
   await deliverDocument({db,operationId:archResult.operationId,hooks});
   return {state:archResult.state,result:archResult};
  }
  if(archResult.state==='WAITING'){
   const rStore=new MinuteAutomationStore(db,{uid:ACTOR}),rDomain=createDomain(raw=>rStore.io(raw));
   rStore.phase='REMIND';rStore.clock=clock;rStore.specializedReaders=true;
   const rem=await rStore.transaction(()=>{rStore.plan=null;return JSON.parse(rDomain.run('(x)=>f4MinuteAutomation_().remind(nodeTx,{config:nodeConfig,clock:'+clockExpr+',sealAutomaticPlan:'+seal+'},x.id)',{id}));});
   return {state:'WAITING',archive:archResult,reminder:rem};
  }
  return {state:archResult.state,result:archResult};
 }finally{
  await releaseLease(db,leaseKey,owner,clock());
 }
}

async function runDue({db,hooks={}}){
 const env=fence();if(!env.emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 const clock=hooks.clock||Date.now,fixedNow=Number(clock()),clockExpr='()=>'+fixedNow;
 const store=new MinuteAutomationStore(db,{uid:ACTOR}),domain=createDomain(raw=>store.io(raw));
 store.clock=clock;
 const ids=await store.read(()=>JSON.parse(domain.run('()=>f4MinuteAutomation_().candidates(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:'+clockExpr+'})',{})));
 const results=[];
 let processed=0;
 for(const id of ids){
  if(processed>=20)break;
  try{
   const r=await runRecord({db,id,hooks});
   results.push({recordId:id,state:r.state});
   if(r.state!=='LEASE_BUSY')processed++;
  }catch(e){
   results.push({recordId:id,state:'BLOCKED',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'});
  }
 }
 return results;
}

module.exports={MinuteAutomationStore,runRecord,runDue,deliverDocument};
