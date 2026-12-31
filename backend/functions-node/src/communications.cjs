'use strict';
const {Store,encode}=require('./firestore.cjs');
const {createDomain}=require('./domain.cjs');
const {authenticate,appCheckGate}=require('./auth.cjs');
const {fence,fail,ROOT,EXECUTOR}=require('./environment.cjs');
const {isDeepStrictEqual}=require('node:util');
const {FieldValue}=require('@google-cloud/firestore');

const actions=['communicationQuery','communicationCommand'];
const CONTROL='communicationsControl/current';
const WRITE_ALLOW_RE=/^(communication(Rules|Announcements|Batches|Receipts|AuthorIndexes|SentIndexes|Commands)|communicationsAudit|jobOutbox|memberNotifications|memberNotificationIndexes)\//;

class CommunicationStore extends Store{
 guard(){
  if(ROOT)fail('DESTINATION_INVALID');
 }
 io(raw){
  const parsed=JSON.parse(raw);
  if(parsed.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});
  return super.io(raw);
 }
 validateWrites(state){
  const expected=this.plan||[];
  if(expected.length!==state.writes.length)fail('PILOT_WRITE_DENIED');
  for(const [i,w] of state.writes.entries()){
   const plan=expected[i];
   if(w.mode!=='set'||w.path!==plan.path||!isDeepStrictEqual(w.data,plan.data)||!WRITE_ALLOW_RE.test(w.path))fail('PILOT_WRITE_DENIED');
  }
 }
}

async function transact(db,identity,method,request,beforeCommit=null,pinnedControl=null){
 const store=new CommunicationStore(db,identity);
 const domain=createDomain(raw=>store.io(raw));
 store.beforeCommit=async()=>{
  await beforeCommit?.();
  if(Date.now()>=Math.min(identity?.expiresAt??Infinity,store.accessDeadline??Infinity))fail('ACCESS_REVOKED');
 };
 return store.transaction(()=>{
  const now=Date.now();
  if(pinnedControl&&!isDeepStrictEqual(store.hostRead(CONTROL),pinnedControl))fail('ACCESS_REVOKED');
  if(identity&&now>=identity.expiresAt)fail('ACCESS_REVOKED');
  const args={identity:identity?{uid:identity.uid,expiresAt:identity.expiresAt}:null,now,request};
  const programs={
   communicationQuery:'x=>{const d=f4Communications_(),a=d.authorizeActor(nodeRead,x.identity,x.now,{requireLive:true});return {result:d.query(nodeRead,a,x.request,x.now),writes:[],validUntil:a.validUntil}}',
   communicationCommand:'x=>{const d=f4Communications_(),a=d.authorizeActor(nodeRead,x.identity,x.now,{requireLive:true,targetResource:x.request?.id?"communicationAnnouncements/"+x.request.id:null});return {...d.command(nodeRead,a,x.request,x.now),validUntil:a.validUntil}}',
   prepareExecution:'x=>f4Communications_().prepareExecution(nodeRead,x.request.id,x.now)',
   deliverBatch:'x=>f4Communications_().deliverBatch(nodeRead,x.request.id,x.request.batchIndex,x.now)',
   automatic:'x=>f4Communications_().automatic(nodeRead,x.request.id,x.now)'
  };
  const {result,writes,validUntil}=JSON.parse(domain.run(programs[method],args));
  store.accessDeadline=validUntil;
  store.plan=writes.map(w=>({path:w.path,data:encode(w.data)}));
  for(const w of store.plan)store.io(JSON.stringify({...w,kind:'write',mode:'set'}));
  return {result,metrics:store.metrics};
 });
}

async function executeAnnouncementBatches(db,announcementId,opts={}){
 const maxBatches=Number.isInteger(opts.maxBatches)&&opts.maxBatches>0?opts.maxBatches:20;
 const prep=await transact(db,null,'prepareExecution',{id:announcementId});
 if(!prep.result?.ready)return {id:announcementId,...prep.result,metrics:prep.metrics};
 const totalBatches=prep.result.totalBatches||1;
 const batchResults=[];
 let lastState='IN_PROGRESS';
 let processed=0;
 for(let i=0;i<totalBatches&&processed<maxBatches;i++){
  const res=await transact(db,null,'deliverBatch',{id:announcementId,batchIndex:i});
  batchResults.push({batchIndex:i,...res.result,metrics:res.metrics});
  if(!res.result?.replay&&!res.result?.skipped){
   processed++;
   lastState=res.result?.state||lastState;
   if(['PAUSED_CONTROL_DISABLED','BLOCKED','PARTIALLY_COMPLETED_BLOCKED','CANCELLED','PARTIALLY_COMPLETED_CANCELLED','COMPLETED','COMPLETED_NO_RECIPIENTS'].includes(lastState))break;
  }
 }
 return {id:announcementId,state:lastState,executionMode:prep.result.executionMode,totalBatches,legacyV1Count:prep.result.legacyV1Count||0,batches:batchResults};
}

async function communications({db,auth,appCheck,token,origin,appCheckToken,body}){
 if(!actions.includes(body?.action)||Object.keys(body).sort().join()!=='action,request')fail('COMMAND_PAYLOAD_INVALID');
 const identity=await authenticate(auth,token);
 const ref=db.doc(CONTROL),snap=(await db.getAll(ref))[0];
 const ctrl=snap.data();
 if(!ctrl||ctrl.schemaVersion!=='communications-control-v2'||ctrl.enabled!==true||ctrl.mode!=='DRY_RUN')fail('PILOT_DISABLED');
 if(ctrl.appCheck?.mode==='REQUIRED'){
  await appCheckGate(appCheck,appCheckToken,ctrl,origin);
 }
 const check=async()=>{
  const cur=(await db.getAll(ref))[0];
  if(!isDeepStrictEqual(cur.data(),ctrl))fail('ACCESS_REVOKED');
  await authenticate(auth,token);
  if(ctrl.appCheck?.mode==='REQUIRED')await appCheckGate(appCheck,appCheckToken,ctrl,origin);
 };
 const {result}=await transact(db,identity,body.action,body.request,check,ctrl);
 // If SEND moved announcement to IN_PROGRESS immediately, run execution now inside safe bounded batches!
 if(body.action==='communicationCommand'&&body.request?.action==='SEND'&&result?.state==='IN_PROGRESS'){
  const exec=await executeAnnouncementBatches(db,result.id);
  return {ok:true,data:{...result,state:exec.state,executionMode:exec.executionMode,totalBatches:exec.totalBatches}};
 }
 return {ok:true,data:result};
}

async function runDue(db,opts={}){
 if(db.projectId!==fence().projectId)fail('DESTINATION_INVALID');
 const maxItems=Number.isInteger(opts.maxItemsPerTick)&&opts.maxItemsPerTick>0?opts.maxItemsPerTick:25;
 const maxFailures=Number.isInteger(opts.maxFailures)&&opts.maxFailures>0?opts.maxFailures:3;
 const results=[];
 const cutoff=Date.now();
 // 1. Announcements (independent budget so paused announcements under a disabled
 // Central control never starve essential jobOutbox reconciliation).
 {
  let cursor,processedAnn=0,paused=false;
  for(;processedAnn<maxItems&&!paused;){
   let q=db.collection('communicationAnnouncements').where('communicationDue','<=',cutoff).orderBy('communicationDue').limit(Math.min(25,maxItems-processedAnn));
   if(cursor)q=q.startAfter(cursor);
   const page=await q.get();
   if(!page.size)break;
   for(const d of page.docs){
    if(processedAnn>=maxItems)break;
    const data=d.data()||{};
    if(data.nextRetryAt&&data.nextRetryAt>cutoff)continue;
    processedAnn++;
    try{
     const res=await executeAnnouncementBatches(db,d.id,{maxBatches:opts.maxBatchesPerJob||20});
     results.push(res);
     if(res?.state==='PAUSED_CONTROL_DISABLED'){paused=true;break;}
    }catch(e){
     const attempts=(data.failureCount||0)+1;
     const isolated=attempts>=maxFailures;
     const backoffMs=Math.min(3600000,60000*Math.pow(2,attempts-1));
     await d.ref.update({failureCount:attempts,lastFailureCode:e.code||'RECONCILIATION_REQUIRED',...(isolated?{state:'FAILED_ISOLATED',nextRetryAt:null,communicationDue:FieldValue.delete()}:{nextRetryAt:Date.now()+backoffMs})}).catch(()=>{});
     results.push({id:d.id,state:isolated?'FAILED_ISOLATED':'PENDING',code:e.code||'RECONCILIATION_REQUIRED',attempts});
    }
   }
   if(page.size<25||paused)break;
   cursor=page.docs.at(-1);
  }
 }
 // 2. Automatic captured outbox reconciliation (independent budget; delivered even if Central control is disabled!)
 {
  let cursor,processedOutbox=0;
  for(;processedOutbox<maxItems;){
   let q=db.collection('jobOutbox').where('communicationDue','<=',cutoff).orderBy('communicationDue').limit(Math.min(25,maxItems-processedOutbox));
   if(cursor)q=q.startAfter(cursor);
   const page=await q.get();
   if(!page.size)break;
   for(const d of page.docs){
    if(processedOutbox>=maxItems)break;
    const data=d.data()||{};
    if(data.nextRetryAt&&data.nextRetryAt>cutoff)continue;
    processedOutbox++;
    try{
     const res=await transact(db,null,'automatic',{id:d.id});
     results.push({id:d.id,...res.result});
    }catch(e){
     const attempts=(data.failureCount||0)+1;
     const isolated=attempts>=maxFailures;
     const backoffMs=Math.min(3600000,60000*Math.pow(2,attempts-1));
     await d.ref.update({failureCount:attempts,lastFailureCode:e.code||'RECONCILIATION_REQUIRED',...(isolated?{state:'FAILED_ISOLATED',nextRetryAt:null,communicationDue:FieldValue.delete()}:{nextRetryAt:Date.now()+backoffMs})}).catch(()=>{});
     results.push({id:d.id,state:isolated?'FAILED_ISOLATED':'PENDING',code:e.code||'RECONCILIATION_REQUIRED',attempts});
    }
   }
   if(page.size<25)break;
   cursor=page.docs.at(-1);
  }
 }
 return results;
}

async function reconcileAutomatic(db,opts={}){
 return runDue(db,{maxItemsPerTick:opts.maxItems||25});
}

module.exports={actions,CONTROL,CommunicationStore,communications,transact,executeAnnouncementBatches,runDue,reconcileAutomatic};
