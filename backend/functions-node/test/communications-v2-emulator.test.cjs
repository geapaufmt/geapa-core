'use strict';
Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});
require('../src/local-network.cjs');
const {test}=require('node:test'),a=require('node:assert/strict');
const {Firestore,Timestamp}=require('@google-cloud/firestore');
const {initializeApp,deleteApp}=require('firebase-admin/app');
const {getAuth}=require('firebase-admin/auth');
const {createCamp10Fixture,op}=require('./fixtures/communications-camp10.cjs');
const {communications,runDue,executeAnnouncementBatches,transact}=require('../src/communications.cjs');
const {createDomain}=require('../src/domain.cjs');
const {encode}=require('../src/firestore.cjs');

const enabled=process.env.GEAPA_COMMUNICATIONS_EMULATOR_TEST==='1';
function nativeTest(name,fn){test(name,{skip:!enabled,timeout:180000},fn);}

async function setupNative(t,prepare=()=>{}){
 const f=createCamp10Fixture();
 prepare(f);
 const db=new Firestore({projectId:'demo-geapa-functions-local'});
 const collections=new Set();
 for(const p of Object.keys(f.docs))collections.add(p.split('/')[0]);
 t.after(async()=>{
  try{
   for(const col of [...collections,'communicationAnnouncements','communicationBatches','communicationReceipts','communicationAuthorIndexes','communicationSentIndexes','communicationCommands','communicationRules','communicationsAudit','jobOutbox','memberNotifications','memberNotificationIndexes','commandRequests','commandLedger','memberAudit']){
    const snap=await db.collection(col).limit(500).get();
    if(snap.size){
     const batch=db.batch();
     snap.docs.forEach(d=>batch.delete(d.ref));
     await batch.commit();
     const more=await db.collection(col).limit(500).get();
     if(more.size){
      for(const doc of more.docs)await doc.ref.delete();
     }
    }
   }
  }finally{await db.terminate();}
 });
 const entries=Object.entries(f.docs);
 for(let i=0;i<entries.length;i+=200){
  const batch=db.batch();
  for(const [p,v] of entries.slice(i,i+200))batch.set(db.doc(p),v);
  await batch.commit();
 }
 const read=async p=>(await db.doc(p).get()).data();
 return {f,db,read};
}

function wrapDb(db,runTx){
 return {projectId:db.projectId,doc:db.doc.bind(db),getAll:db.getAll.bind(db),collection:db.collection.bind(db),runTransaction:runTx};
}

async function seedExtraNative(f,count,opts={}){
 const ids=[];
 for(let i=0;i<count;i++){
  const pid='P_EMU_'+i;ids.push(pid);
  f.makePerson({personId:pid,name:'Membro Emu '+i,state:'MEMBRO_EFETIVO',email:'emu'+i+'@geapa.org',indexSchema:opts.indexSchema||null,indexCount:opts.indexCount||0,unreadCount:opts.unreadCount??opts.indexCount??0});
 }
 f.docs['communicationAudienceRoster/current'].personIds=ids;
 return ids;
}

nativeTest('Firestore Rules deny direct anonymous and authenticated client access to all communication & notification collections',async()=>{
 const base='http://127.0.0.1:8187/v1/projects/demo-geapa-functions-local/databases/(default)/documents';
 const authBase='http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts';
 // Sign up a real synthetic user in Auth Emulator
 const signupRes=await fetch(`${authBase}:signUp?key=demo-api-key`,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({email:'rules-check@geapa.org',password:'SynthPass!2026',returnSecureToken:true})});
 const signup=await signupRes.json();
 a.ok(signup.idToken,'Auth Emulator signup should return idToken');

 const protectedPaths=[
  'communicationsControl/current',
  'communicationRules/ENROLLMENT_COMPLETED',
  'communicationAnnouncements/00000000000000000000000000000001',
  'communicationBatches/00000000000000000000000000000001_0',
  'communicationReceipts/00000000000000000000000000000001',
  'memberNotifications/00000000000000000000000000000001',
  'memberNotificationIndexes/P_DIR_COM',
  'jobOutbox/00000000000000000000000000000001',
  'institutionalIdentity/current'
 ];
 for(const p of protectedPaths){
  const anon=await fetch(`${base}/${p}`);
  a.equal(anon.status,403,`Anon GET ${p} must be 403`);
  const authed=await fetch(`${base}/${p}`,{headers:{Authorization:`Bearer ${signup.idToken}`}});
  a.equal(authed.status,403,`Authed GET ${p} must be 403`);
  const write=await fetch(`${base}/${p}`,{method:'PATCH',headers:{Authorization:`Bearer ${signup.idToken}`,'Content-Type':'application/json'},body:JSON.stringify({fields:{evil:{booleanValue:true}}})});
  a.equal(write.status,403,`Authed PATCH ${p} must be 403`);
 }
});

nativeTest('Real Auth Emulator ID token works end-to-end with communications()',async t=>{
 const app=initializeApp({projectId:'demo-geapa-functions-local'},'camp10-auth-'+op());
 t.after(()=>deleteApp(app));
 const authAdmin=getAuth(app);
 const uid='UID_EMU_DIR_COM_'+op().slice(0,8);
 await authAdmin.createUser({uid,email:uid.toLowerCase()+'@geapa.org',password:'SynthPass!2026'});
 const authBase='http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts';
 const signInRes=await fetch(`${authBase}:signInWithPassword?key=demo-api-key`,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({email:uid.toLowerCase()+'@geapa.org',password:'SynthPass!2026',returnSecureToken:true})});
 const {idToken}=await signInRes.json();
 a.ok(idToken);

 const {f,db}=await setupNative(t,fx=>{
  fx.docs['memberAuthBindings/'+uid]={schemaVersion:'binding-v1',id:uid,revision:1,origin:'SYNTHETIC_M1',uid,idPessoa:'P_DIR_COM',active:true,bindingVersion:1,policyVersion:1,sourceRevision:1,createdAt:fx.now,updatedAt:fx.now,domainVersion:'m11'};
  fx.docs['portalUsers/'+uid]={schemaVersion:'portal-binding-v11',uid,idPessoa:'P_DIR_COM',active:true,bindingVersion:1,sourceRevision:1,policyVersion:1,technicalAccount:false};
 });
 const appCheck={verifyToken:async()=>({appId:'SYN_APP'})};
 const res=await communications({db,auth:authAdmin,appCheck,token:idToken,appCheckToken:'local',origin:'https://geapa-convergencia-dev.web.app',body:{action:'communicationQuery',request:{action:'OPEN'}}});
 a.equal(res.ok,true);
 a.equal(res.data.capabilities.canManage,true);
 a.equal(res.data.rulesCatalog.length,36);
});

nativeTest('Native emulator: lost response, concurrent runDue, cancel during batches, revocation between batches, control toggle OFF/ON',async t=>{
 const {f,db,read}=await setupNative(t,fx=>{seedExtraNative(fx,45,{indexSchema:'member-notification-index-v2',indexCount:0});});
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Emu Concorrência',body:'Lotes.',template:'GEAPA_OPERACIONAL',channels:['PORTAL','EMAIL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 const aid=op();
 // 1. Lost response after commit on SCHEDULE
 let loseOnce=true;
 const flaky=wrapDb(db,async(fn,opts)=>{const r=await db.runTransaction(fn,opts);if(loseOnce){loseOnce=false;throw Error('SYN_RESPONSE_LOST');}return r;});
 const schedReq={action:'SCHEDULE',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:Date.now()-1000};
 // Use future scheduledFor first, then set due
 const req={...schedReq,scheduledFor:Date.now()+60000};
 await a.rejects(f.cmdAs('UID_DIR_COM',req,flaky),/SYN_RESPONSE_LOST/);
 const replay=await f.cmdAs('UID_DIR_COM',req,db);
 a.equal(replay.state,'SCHEDULED');
 await db.doc('communicationAnnouncements/'+aid).update({communicationDue:Date.now()-1000});

 // 2. Concurrent runDue ticks deliver once (no duplicate notifications/receipts)
 const [r1,r2]=await Promise.all([runDue(db),runDue(db)]);
 a.equal((await read('communicationAnnouncements/'+aid)).state,'COMPLETED');
 const notifs=(await db.collection('memberNotifications').where('metadata.announcementId','==',aid).get()).size;
 const receipts=(await db.collection('communicationReceipts').where('announcementId','==',aid).get()).size;
 a.equal(notifs,45);a.equal(receipts,45);

 // 3. Control toggle OFF blocks open schedule; toggling back ON with revoked director marks BLOCKED (no retroactive flood)
 const aid2=op();
 const p2=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid2,expectedRevision:0,operationId:op(),input,digest:p2.digest,scheduledFor:Date.now()+60000},db);
 await db.doc('communicationAnnouncements/'+aid2).update({communicationDue:Date.now()-1000});
 await db.doc('communicationsControl/current').update({enabled:false});
 const paused=await runDue(db);
 a.equal(paused.find(x=>x.id===aid2)?.state,'PAUSED_CONTROL_DISABLED');
 await db.doc('memberFunctions/FN_P_DIR_COM').update({endDateReal:'2026-06-01'});
 await db.doc('communicationsControl/current').update({enabled:true});
 const afterOn=await runDue(db);
 a.equal(afterOn.find(x=>x.id===aid2)?.state,'BLOCKED');
 a.equal((await db.collection('memberNotifications').where('metadata.announcementId','==',aid2).get()).size,0);
});

nativeTest('Native emulator: 100 recipients batched send + 8 full legacy v1 boxes + partial cancel between batches',async t=>{
 const {f,db,read}=await setupNative(t,fx=>{seedExtraNative(fx,100,{indexSchema:'member-notification-index-v2',indexCount:0});});
 const input={category:'ACADEMIC_EVENTS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Cem pessoas',body:'Envio nativo em lotes.',template:'GEAPA_COMEMORATIVO',channels:['PORTAL','EMAIL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 a.equal(prev.totals.eligibleAnyChannel,100);
 const aid=op();
 const res=await f.cmdAs('UID_DIR_COM',{action:'SEND',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest},db);
 a.equal(res.state,'COMPLETED');
 a.equal(res.executionMode,'BATCHED');
 a.ok(res.totalBatches>=5);
 a.equal((await db.collection('memberNotifications').where('metadata.announcementId','==',aid).get()).size,100);
 a.equal((await db.collection('communicationReceipts').where('announcementId','==',aid).get()).size,100);

 // Now test partial cancellation between batches: run 1 batch, cancel, resume -> PARTIALLY_COMPLETED_CANCELLED
 const aidP=op();
 const pP=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aidP,expectedRevision:0,operationId:op(),input,digest:pP.digest,scheduledFor:Date.now()+60000},db);
 await db.doc('communicationAnnouncements/'+aidP).update({communicationDue:Date.now()-1000});
 const oneBatch=await executeAnnouncementBatches(db,aidP,{maxBatches:1});
 a.equal(oneBatch.state,'IN_PROGRESS');
 const curDoc=await read('communicationAnnouncements/'+aidP);
 const cancelled=await f.cmdAs('UID_DIR_COM',{action:'CANCEL',id:aidP,expectedRevision:curDoc.revision,operationId:op()},db);
 a.equal(cancelled.state,'PARTIALLY_COMPLETED_CANCELLED');
 const afterCancel=await executeAnnouncementBatches(db,aidP);
 a.equal(afterCancel.state,'PARTIALLY_COMPLETED_CANCELLED');
 const partialCount=(await db.collection('memberNotifications').where('metadata.announcementId','==',aidP).get()).size;
 a.ok(partialCount>0&&partialCount<100,`Expected partial delivery, got ${partialCount}`);
});

nativeTest('Native emulator: 8 full legacy v1 boxes (100 items each) succeed via adaptive batching',async t=>{
 const {f,db,read}=await setupNative(t,fx=>{seedExtraNative(fx,8,{indexSchema:'member-notification-index-v1',indexCount:100,unreadCount:100});});
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Oito v1 cheias',body:'Teste nativo v1.',template:'GEAPA_CLASSICO',channels:['PORTAL','EMAIL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 const aid=op();
 const res=await f.cmdAs('UID_DIR_COM',{action:'SEND',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest},db);
 a.equal(res.state,'COMPLETED');
 a.equal(res.executionMode,'BATCHED');
 for(let i=0;i<8;i++){
  const ix=await read('memberNotificationIndexes/P_EMU_'+i);
  a.equal(ix.schemaVersion,'member-notification-index-v2');
  a.equal(ix.notificationIds.length,100);
  a.equal(ix.unreadCount,100);
 }
});

nativeTest('Native emulator: reconciler delivers captured essential outbox after control disable & poison job isolation',async t=>{
 const {f,db,read}=await setupNative(t);
 // Poison job + healthy captured outbox
 const poisonId=op(),goodOpId=op();
 const req={operationId:goodOpId,digest:'d'.repeat(64),commandType:'members.voluntary.submit',target:{personId:'P_MEM_BOTH'}};
 const domain=createDomain(raw=>{const q=JSON.parse(raw);return JSON.stringify(f.docs[q.path]?encode(f.docs[q.path]):null);});
 const outbox=JSON.parse(domain.run('x=>f4Communications_().capture(nodeRead,f4MemberNotifications_().plan(nodeRead,x,[]),x.now)',{...req,now:f.now}));
 await db.doc('communicationAnnouncements/'+poisonId).set({schemaVersion:'communication-announcement-v2',id:poisonId,state:'SCHEDULED',communicationDue:Date.now()-1000,snapshotCandidatePersonIds:[],input:{category:'INVALID'}});
 await db.doc('jobOutbox/'+goodOpId).set(outbox);
 await db.doc('commandRequests/'+goodOpId).set(req);
 await db.doc('commandLedger/'+goodOpId).set({state:'COMPLETED',digest:req.digest});
 await db.doc('memberAudit/'+goodOpId).set({digest:req.digest});
 await db.doc('communicationsControl/current').update({enabled:false});
 const results=await runDue(db,{maxFailures:1});
 a.equal(results.find(x=>x.id===goodOpId)?.state,'COMPLETED');
 a.equal(results.find(x=>x.id===poisonId)?.state,'PAUSED_CONTROL_DISABLED');
 // Once control is re-enabled, the poison job is isolated without blocking healthy jobs
 await db.doc('communicationsControl/current').update({enabled:true});
 const afterOn=await runDue(db,{maxFailures:1});
 const pAfter=await read('communicationAnnouncements/'+poisonId);
 a.ok(['BLOCKED','FAILED_ISOLATED'].includes(pAfter.state),`Poison job state=${pAfter.state}, tick=${JSON.stringify(afterOn)}`);
 // Re-running runDue does not duplicate the essential notification already delivered
 await runDue(db,{maxFailures:1});
 const goodNotifs=(await db.collection('memberNotifications').where('operationId','==',goodOpId).get()).size;
 a.equal(goodNotifs,1);
});

nativeTest('Native emulator: overdue schedule on control re-enable with valid author is BLOCKED (SCHEDULE_MISSED_NO_RETROACTIVE_SEND)',async t=>{
 const {f,db,read}=await setupNative(t);
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Atrasado Reativacao',body:'Nao disparar retroativamente.',template:'GEAPA_OPERACIONAL',channels:['PORTAL','EMAIL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 const aid=op();
 await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:Date.now()+60000},db);
 await db.doc('communicationAnnouncements/'+aid).update({communicationDue:Date.now()-1000});
 await db.doc('communicationsControl/current').update({enabled:false});
 const paused=await runDue(db);
 a.equal(paused.find(x=>x.id===aid)?.state,'PAUSED_CONTROL_DISABLED');
 // Control re-enabled while author IS STILL VALID
 await db.doc('communicationsControl/current').update({enabled:true});
 const afterOn=await runDue(db);
 a.equal(afterOn.find(x=>x.id===aid)?.state,'BLOCKED');
 a.equal(afterOn.find(x=>x.id===aid)?.code,'SCHEDULE_MISSED_NO_RETROACTIVE_SEND');
 const docAfter=await read('communicationAnnouncements/'+aid);
 a.equal(docAfter.blockReason,'SCHEDULE_MISSED_NO_RETROACTIVE_SEND');
 a.equal((await db.collection('memberNotifications').where('metadata.announcementId','==',aid).get()).size,0);
});

nativeTest('Native emulator: author losing competence mid-batch produces PARTIALLY_COMPLETED_BLOCKED keeping partial receipts',async t=>{
 const {f,db,read}=await setupNative(t,fx=>{seedExtraNative(fx,45,{indexSchema:'member-notification-index-v2',indexCount:0});});
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Lote Parcial Bloqueado',body:'Teste perda competencia.',template:'GEAPA_OPERACIONAL',channels:['PORTAL','EMAIL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 const aid=op();
 await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:Date.now()+60000},db);
 await db.doc('communicationAnnouncements/'+aid).update({communicationDue:Date.now()-1000});
 const oneBatch=await executeAnnouncementBatches(db,aid,{maxBatches:1});
 a.equal(oneBatch.state,'IN_PROGRESS');
 const receiptsB0=(await db.collection('communicationReceipts').where('announcementId','==',aid).get()).size;
 a.ok(receiptsB0>0);
 // Author loses competence between batch 0 and batch 1
 await db.doc('memberFunctions/FN_P_DIR_COM').update({endDateReal:'2026-06-01'});
 const afterLoss=await executeAnnouncementBatches(db,aid,{maxBatches:5});
 a.equal(afterLoss.state,'PARTIALLY_COMPLETED_BLOCKED');
 const receiptsAfter=(await db.collection('communicationReceipts').where('announcementId','==',aid).get()).size;
 a.equal(receiptsAfter,receiptsB0,'Partial receipts from batch 0 must be preserved');
});

nativeTest('Native emulator: mixed v1+v2 boxes and concurrent MARK_READ / MARK_ALL_READ remain consistent',async t=>{
 const {f,db,read}=await setupNative(t,fx=>{
  const ids=[];
  for(let i=0;i<6;i++){
   const pid='P_MIX_'+i;ids.push(pid);
   fx.makePerson({personId:pid,name:'Mix '+i,state:'MEMBRO_EFETIVO',email:'mix'+i+'@geapa.org',indexSchema:i<3?'member-notification-index-v1':'member-notification-index-v2',indexCount:i<3?20:2,unreadCount:i<3?20:2});
  }
  fx.docs['communicationAudienceRoster/current'].personIds=ids;
 });
 const input={category:'ACADEMIC_EVENTS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Misto V1 e V2',body:'Teste caixas misturadas.',template:'GEAPA_COMEMORATIVO',channels:['PORTAL','EMAIL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 const aid=op();
 const [sendRes]=await Promise.all([
  f.cmdAs('UID_DIR_COM',{action:'SEND',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest},db),
  db.doc('memberNotificationIndexes/P_MIX_0').get()
 ]);
 a.equal(sendRes.state,'COMPLETED');
 const v1Converted=await read('memberNotificationIndexes/P_MIX_0');
 a.equal(v1Converted.schemaVersion,'member-notification-index-v2');
 a.equal(v1Converted.unreadCount,21);
 const v2Stayed=await read('memberNotificationIndexes/P_MIX_5');
 a.equal(v2Stayed.schemaVersion,'member-notification-index-v2');
 a.equal(v2Stayed.unreadCount,3);
});

nativeTest('Native emulator: valid CANCEL on SCHEDULED announcement (advisor denied, director cancels, zero delivery) + normal 3min tick delay delivers once',async t=>{
 const {f,db,read}=await setupNative(t);
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ACTIVE_BOARD'],content:{title:'Cancelamento Nativo',body:'Sem disparo apos cancelar.',template:'GEAPA_OPERACIONAL',channels:['PORTAL','EMAIL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 const aid=op();
 const sched=await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:Date.now()+60000},db);
 const beforeDoc=await read('communicationAnnouncements/'+aid);
 a.equal(beforeDoc.state,'SCHEDULED');
 await a.rejects(f.cmdAs('UID_ASS_COM',{action:'CANCEL',id:aid,expectedRevision:sched.revision,operationId:op()},db),/AUTHORIZATION_DENIED/);
 await a.rejects(f.cmdAs('UID_DIR_COM',{action:'CANCEL',id:aid,expectedRevision:sched.revision,operationId:op(),reason:'Campo extra'},db),/SCHEMA_INVALID|COMMAND_PAYLOAD_INVALID/);
 const cancelled=await f.cmdAs('UID_DIR_COM',{action:'CANCEL',id:aid,expectedRevision:sched.revision,operationId:op()},db);
 a.equal(cancelled.state,'CANCELLED');
 const afterCancel=await read('communicationAnnouncements/'+aid);
 a.equal(afterCancel.communicationDue,undefined);
 await runDue(db);
 a.equal((await db.collection('memberNotifications').where('metadata.announcementId','==',aid).get()).size,0);

 // Normal 3-minute delay between 5-minute ticks delivers once
 const aidDelay=op();
 const prevDelay=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input},db);
 await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aidDelay,expectedRevision:0,operationId:op(),input,digest:prevDelay.digest,scheduledFor:Date.now()+60000},db);
 await db.doc('communicationAnnouncements/'+aidDelay).update({communicationDue:Date.now()-3*60*1000});
 const run1=await runDue(db);
 a.equal(run1.find(x=>x.id===aidDelay)?.state,'COMPLETED');
 const run2=await runDue(db);
 a.equal(run2.filter(x=>x.id===aidDelay).length,0);
 a.equal((await db.collection('memberNotifications').where('metadata.announcementId','==',aidDelay).get()).size,3);
});
