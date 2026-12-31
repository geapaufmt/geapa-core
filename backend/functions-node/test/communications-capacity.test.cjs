'use strict';
Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});
const {test}=require('node:test'),a=require('node:assert/strict');
const {createCamp10Fixture,op}=require('./fixtures/communications-camp10.cjs');

function seedExtraMembers(f,count,opts={}){
 const ids=[];
 for(let i=0;i<count;i++){
  const pid='P_SCALE_'+i;
  ids.push(pid);
  f.makePerson({
   personId:pid,
   name:'Membro Escala '+i,
   state:'MEMBRO_EFETIVO',
   email:'scale'+i+'@geapa.org',
   indexSchema:opts.indexSchema||null,
   indexCount:opts.indexCount||0,
   unreadCount:opts.unreadCount??opts.indexCount??0
  });
 }
 f.docs['communicationAudienceRoster/current'].personIds=ids;
 return ids;
}

test('CAMP-10 capacity: 0, 1, 32, 33, 100 recipients with resumable batching',async()=>{
 for(const count of [0,1,32,33,100]){
  const f=createCamp10Fixture();
  seedExtraMembers(f,count,{indexSchema:'member-notification-index-v2',indexCount:0});
  const input={category:'INSTITUTIONAL_NEWS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Escala '+count,body:'Corpo teste '+count,template:'GEAPA_OPERACIONAL',channels:['PORTAL','EMAIL']}};
  const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
  if(count===0){
   a.equal(prev.canConfirm,false);
   continue;
  }
  a.equal(prev.totals.eligibleAnyChannel,count);
  const aid=op();
  const res=await f.cmdAs('UID_DIR_COM',{action:'SEND',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest});
  a.equal(res.state,'COMPLETED',`count=${count}`);
  const expectedMode=count<=32?'SINGLE_TX':'BATCHED';
  a.equal(res.executionMode,expectedMode,`count=${count} mode`);
  const notifs=Object.values(f.docs).filter(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aid);
  const receipts=Object.values(f.docs).filter(d=>d.schemaVersion==='communication-receipt-v2'&&d.announcementId===aid);
  a.equal(notifs.length,count,`count=${count} notifs`);
  a.equal(receipts.length,count,`count=${count} receipts`);
  a.ok(receipts.every(r=>r.sent===false&&r.mode==='DRY_RUN'));
  if(count===100){
   a.ok(res.totalBatches>=5,`100 recipients should use >=5 resumable batches, got ${res.totalBatches}`);
  }
 }
});

test('CAMP-10 capacity: 6, 7 and 8 full legacy v1 boxes (100 items each) succeed via adaptive batching',async()=>{
 for(const count of [6,7,8]){
  const f=createCamp10Fixture();
  seedExtraMembers(f,count,{indexSchema:'member-notification-index-v1',indexCount:100,unreadCount:100});
  const input={category:'ACADEMIC_EVENTS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Legacy '+count,body:'Teste v1 '+count,template:'GEAPA_CLASSICO',channels:['PORTAL','EMAIL']}};
  const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
  a.equal(prev.totals.eligibleAnyChannel,count);
  const aid=op();
  const res=await f.cmdAs('UID_DIR_COM',{action:'SEND',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest});
  a.equal(res.state,'COMPLETED',`legacy v1 count=${count}`);
  a.equal(res.executionMode,'BATCHED',`legacy v1 count=${count} must use BATCHED`);
  a.ok(res.totalBatches>=2);
  for(let i=0;i<count;i++){
   const ix=f.docs['memberNotificationIndexes/P_SCALE_'+i];
   a.equal(ix.schemaVersion,'member-notification-index-v2');
   a.equal(ix.notificationIds.length,100);
   a.equal(ix.unreadCount,100);
  }
 }
});

test('CAMP-10 capacity: 99 -> 100 -> 101 window retention and exact unread count (v1 and v2)',async()=>{
 for(const schema of ['member-notification-index-v1','member-notification-index-v2']){
  const f=createCamp10Fixture();
  seedExtraMembers(f,1,{indexSchema:schema,indexCount:99,unreadCount:50});
  const input={category:'INSTITUTIONAL_NEWS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Item 100',body:'Cem.',template:'GEAPA_CLASSICO',channels:['PORTAL']}};
  const p1=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
  await f.cmdAs('UID_DIR_COM',{action:'SEND',id:op(),expectedRevision:0,operationId:op(),input,digest:p1.digest});
  let ix=f.docs['memberNotificationIndexes/P_SCALE_0'];
  a.equal(ix.schemaVersion,'member-notification-index-v2');
  a.equal(ix.notificationIds.length,100);
  a.equal(ix.unreadCount,51);

  const input2={...input,content:{...input.content,title:'Item 101'}};
  const p2=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input:input2});
  await f.cmdAs('UID_DIR_COM',{action:'SEND',id:op(),expectedRevision:0,operationId:op(),input:input2,digest:p2.digest});
  ix=f.docs['memberNotificationIndexes/P_SCALE_0'];
  a.equal(ix.notificationIds.length,100,'Window must cap at 100');
  a.equal(ix.unreadCount,52,'Oldest evicted item was read, so unread increments to 52');
  const stored=Object.values(f.docs).filter(d=>d.schemaVersion==='member-notification-v1'&&d.personId==='P_SCALE_0').length;
  a.equal(stored,101,'101st stored record preserved');
 }
});
