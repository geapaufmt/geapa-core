'use strict';
Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GEAPA_ACTIVITY_COMMANDS_ENABLED:'true',GEAPA_ACT_FLOWS_ENABLED:'true',GEAPA_ACT_EXTENSIONS_ENABLED:'true',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});
const {test}=require('node:test'),a=require('node:assert/strict');
function fixture(n=8){
 return {
  schemaVersion:'axis-content-v1',
  id:'EIXOS_20261102',
  revision:1,
  nature:'ORIENTATIVE',
  documentedUpdatedAt:'2026-04-12T13:08:04-04:00',
  guideReference:'Orientative synthetic source',
  sources:[{title:'Synthetic guide',modifiedTime:'2026-01-01T00:00:00Z',textSha256:'a'.repeat(64)}],
  items:Array.from({length:n},(_,i)=>({
   code:'EIXO_0'+(i+1),
   order:i+1,
   roman:['I','II','III','IV','V','VI','VII','VIII','IX','X'][i]||String(i+1),
   name:'Eixo '+ (i+1),
   shortName:'Eixo '+ (i+1),
   formLabel:(i+1)+' - Eixo '+ (i+1),
   summary:'Resumo do eixo '+(i+1),
   active:true,
   documentedUpdatedAt:'2026-04-12T13:08:04-04:00',
   examples:['Exemplo 1','Exemplo 2'],
   keywords:['palavra1','palavra2'],
   disciplines:['Disciplina 1'],
   guide:{scope:'Escopo orientativo completo do eixo '+(i+1),examples:['Exemplo guia'],keywords:['palavra guia'],disciplines:['Disciplina guia']},
   administrativeNotes:'NOTA_INTERNA_ADMINISTRATIVA_'+(i+1),
   reference:{path:'presentationPolicyReferences/EIXO_0'+(i+1),revision:1}
  }))
 };
}

// The same HTTP executor and domain bundle run in both modes. The default
// storage double serializes transactions and only applies staged writes on success.
function memoryDatabase(initial,projectId){
 const {Timestamp}=require('firebase-admin/firestore'),rows=new Map(),version=new Map();
 let tail=Promise.resolve(),tick=0;
 function put(path,data){rows.set(path,data);version.set(path,Timestamp.fromMillis(++tick));}
 for(const [path,data] of Object.entries(initial))put(path,data);
 const snapshot=ref=>({ref,id:ref.path.split('/').at(-1),exists:rows.has(ref.path),data:()=>rows.get(ref.path),updateTime:version.get(ref.path)});
 const db={projectId,doc(path){const ref={path,get:async()=>snapshot(ref),set:async v=>put(path,v)};return ref;},
  getAll:async(...refs)=>refs.map(snapshot),
  runTransaction(fn){const work=tail.then(async()=>{
   const writes=[],stage=(ref,data)=>writes.push([ref.path,data]);
   const value=await fn({get:async ref=>snapshot(ref),getAll:db.getAll,set:stage,update:stage});
   for(const [path,data] of writes)put(path,data);
   return value;
  });tail=work.catch(()=>{});return work;}
 };return db;
}
test('Portal axis route through the shared executor, immutable cycle policies, CAS and receipts',async t=>{
 const crypto=require('node:crypto'),{execute}=require('../src/executor.cjs'),{readAct}=require('../src/act-readers.cjs'),
  {PROJECT,DEMO,EXECUTOR}=require('../src/environment.cjs');
 const {domain,docs}=require('./activity-profile-fixture.cjs').setup('PRESIDENTE');
 const run=(fn,v)=>JSON.parse(domain.run(fn,v)),now=Date.now(),anchor='canonicalEditorial/EIXOS_CURRENT',route='/admin/eixos-tematicos/salvar';
 const v=run('v=>({...v,contentHash:f4Core_().hash(v)})',fixture());
 docs[anchor]={schemaVersion:'axis-publication-v1',contentId:v.id,revision:1,contentHash:v.contentHash};
 docs['canonicalEditorial/'+v.id]=v;
 for(const item of v.items)docs[item.reference.path]={id:item.code,usage:'THEMATIC_AXIS',approved:true,active:true,name:item.name,description:item.summary,revision:1};
 const prior='presentationCycles/SYN_OLD/configRevisions/APPROVED',axisRef={kind:'policy',id:v.items[0].code};
 docs[prior]={revision:1,approved:true,parameters:{axisRefs:[axisRef]}};
 docs['canonicalPresentations/SYN_OLD']={id:'SYN_OLD',revision:4,principalAxisRef:axisRef};
 docs['presentationQuotaOccupancies/SYN_OLD']={id:'SYN_OLD',revision:2,axisRef,phase:'REALIZED'};
 const paths=[prior,'canonicalPresentations/SYN_OLD','presentationQuotaOccupancies/SYN_OLD',v.items[0].reference.path,'canonicalEditorial/'+v.id];
 const policy=docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'],caps=['PRESENTATION_PLAN_MANAGE','ACTIVITY_BOARD_READ'];
 policy.capabilities=caps;policy.fieldMasks=Object.fromEntries(caps.map(cap=>[cap,[]]));
 policy.targets.allowedTargetScopes=['PRESENTATIONS_PLAN','ACTIVITIES'];policy.targets.allowedResources=[anchor,'activityAttendanceRegistry/current'];delete policy.targets.resourceScope;
 const commands=['AXIS_CONTENT_SAVE','AXIS_CONTENT_PUBLISH'],window={startsAt:now-5000,expiresAt:now+3600000};
 docs['activityExecutorControl/current']={schemaVersion:'activity-executor-control-v1',projectId:PROJECT,enabled:true,revision:1,actorUids:['CF_ADMIN'],policyIds:['CF_DEV_ACT_POLICY'],...window,browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYN_APP']}};
 docs['projectionRecoveryControl/current']={schemaVersion:'activity-projection-recovery-v1',projectId:PROJECT};
 Object.assign(docs['projectionRecoveryControl/current'],{namespace:'',enabled:true,revision:1,...window,policyIds:['CF_DEV_ACT_POLICY'],readModelCommands:commands,browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYN_APP']},specializedReaders:{enabled:true,actorUids:['CF_ADMIN'],routes:['/admin/eixos-tematicos']}});
 docs['actFlowExecutorScopes/SYN_AXES']={id:'SYN_AXES',projectId:PROJECT,synthetic:true,revision:1,resourcePaths:[anchor]};
 for(const cmd of commands){const id='ACT_FLOW_'+cmd;docs['commandExecutorRoutes/'+id]={schemaVersion:'geapa-act-flow-route-v1',projectId:PROJECT,routeId:id,commandType:'ACT.'+cmd,scopeId:'SYN_AXES',syntheticOnly:true,executor:EXECUTOR,state:'ACTIVE',epoch:1,revision:1,actorUids:['CF_ADMIN'],operationIds:[],maxOperations:40,availabilityMode:'TIMEBOXED',...window};}
 let db;
 if(process.env.GEAPA_AXIS_FIRESTORE_EMULATOR_TEST==='1'){
  const {Firestore}=require('@google-cloud/firestore');
  db=new Firestore({projectId:DEMO,databaseId:'axis-test-'+crypto.randomBytes(8).toString('hex')});
  t.after(()=>db.terminate());
  const batch=db.batch();for(const [path,doc] of Object.entries(docs))batch.set(db.doc(path),doc);
  await batch.commit();
 }else{db=memoryDatabase(docs,DEMO);}
 let uid='CF_ADMIN',validApp=true;
 const auth={verifyIdToken:async(_,revoked)=>{a(revoked);return {uid,sub:uid,aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,iat:Math.floor(now/1000),auth_time:Math.floor(now/1000),exp:Math.floor(now/1000)+3600};}};
 const options={db,auth,appCheck:{verifyToken:async()=>{if(!validApp)throw Error('INVALID');return {appId:'SYN_APP'};}},token:'SYN_LOCAL',appCheckToken:'SYN_LOCAL',origin:'https://geapa-convergencia-dev.web.app'};
 const call=(action,request,hooks={})=>execute({...options,body:{action,request},hooks});
 const read=async()=>(await readAct({...options,body:{action:'actRead',request:{route:'/admin/eixos-tematicos',params:{}}}})).result.data;
 const prepare=async payload=>(await call('flowPortalPrepare',{route,payload,operationId:crypto.randomBytes(16).toString('hex')})).request;
 const get=async path=>(await db.doc(path).get()).data();
 const before=await Promise.all(paths.map(get)),display=await read();a.equal(display.items.length,8);
 const {documentedUpdatedAt,reference,...first}=display.items[0];
 const newItem={...first,code:'EIXO_09',order:9,roman:'IX',name:'Eixo sintético adicional'};
 const edit={action:'DRAFT_SAVE',expectedRevision:1,expectedDraftRevision:0,items:[{...first,active:false,guide:{...first.guide,scope:'Novo enquadramento sintético'}},newItem]};
 a.equal((await call('flowRoute',{route,payload:edit})).routeId,'ACT_FLOW_AXIS_CONTENT_SAVE');
 uid='CF_NONE';await a.rejects(prepare(edit));uid='CF_ADMIN';validApp=false;await a.rejects(prepare(edit));validApp=true;
 const policyPath='memberAuthzPolicies/CF_DEV_ACT_POLICY';
 await db.doc(policyPath).set({...policy,capabilities:['ACTIVITY_BOARD_READ'],fieldMasks:{ACTIVITY_BOARD_READ:[]}});
 a.equal((await read()).rights.canManage,false);await a.rejects(prepare(edit));
 await db.doc(policyPath).set(policy);a.equal((await read()).rights.canManage,true);
 const one=await prepare(edit),two=await prepare(edit);
 const results=await Promise.allSettled([call('execute',one),call('execute',two)]);
 const success=results.filter(r=>r.status==='fulfilled'&&r.value.result.state==='COMPLETED');a.equal(success.length,1,JSON.stringify(results));
 const draft=await read();a.equal(draft.draftRevision,1);a.equal(draft.draft.items.length,9);a.equal(draft.draft.changeType,'STRUCTURAL');
 const publish={action:'PUBLISH',contentHash:draft.draft.contentHash,expectedRevision:1,expectedDraftRevision:1,basis:'Decisão sintética',minutesRef:'',materiality:'STRUCTURAL'};
 const missing=await call('execute',await prepare(publish));a.equal(missing.result.state,'FAILED');a.equal((await get(anchor)).revision,1);
 const q=await prepare({...publish,minutesRef:'ATA_PRIVADA_SINTETICA'});
 await a.rejects(call('execute',q,{beforeCommit:()=>{throw Error('SYN_ABORT');}}),/SYN_ABORT/);
 a.equal((await get(anchor)).revision,1);a.equal(await get('canonicalEditorial/EIXOS_2'),undefined);
 await a.rejects(call('execute',q,{afterCommit:()=>{throw Error('SYN_LOST_RESPONSE');}}),/SYN_LOST_RESPONSE/);
 const replay=await call('execute',q);a(['RECOVERED','COMPLETED'].includes(replay.result.state));a.equal((await get('commandReceipts/'+q.operationId)).state,'COMPLETED');
 const after=await read();a.equal(after.revision,2);a.equal(after.items.length,9);a.equal(after.draft,null);
 a.deepEqual(after.items.slice(0,8).map(x=>x.code),v.items.map(x=>x.code));a.equal(after.items[0].active,false);
 a.deepEqual(await Promise.all(paths.map(get)),before);
 a.equal(after.history[0].minutesRef,'ATA_PRIVADA_SINTETICA');
 const oldPolicy=await get(v.items[0].reference.path);
 run('x=>{f4CycleParameters_().axes(x.cfg,x.ref,null,()=>x.policy);return true;}',{cfg:before[0].parameters,ref:axisRef,policy:oldPolicy});
 const catalog=await get('canonicalEditorial/EIXOS_2');
 const selection={catalog,oldPolicy,oldRef:axisRef};
 const evaluateSelection='x=>{const get=p=>p==="canonicalEditorial/EIXOS_CURRENT"?{schemaVersion:"axis-publication-v1",contentId:x.catalog.id,revision:x.catalog.revision,contentHash:x.catalog.contentHash}:p==="canonicalEditorial/"+x.catalog.id?x.catalog:x.oldPolicy;f4CheckNewCycleAxes_(get,{axisRefs:[x.oldRef]},x.prior);return true;}';
 a.throws(()=>run(evaluateSelection,selection),/CONFIG_CAPABILITY_DISABLED/);
 a(run(evaluateSelection,{...selection,prior:before[0].parameters}));
 const index=await get('publicPages/eixos-tematicos'),pages=await Promise.all(index.sections.map(s=>get('publicPages/'+s.id)));
 a.equal(pages.length,9);a(pages.every(p=>p.sourceHash===index.sourceHash&&p.revision===2));
 a.doesNotMatch(JSON.stringify([index,...pages]),/ATA_PRIVADA|NOTA_INTERNA|publishedBy|minutesRef|administrativeNotes/);
 const editorial={...first,active:false,guide:after.items[0].guide,administrativeNotes:'NOTA_INTERNA_2'};
 const save=await call('execute',await prepare({action:'DRAFT_SAVE',items:[editorial],expectedRevision:2,expectedDraftRevision:after.draftRevision}));a.equal(save.result.state,'COMPLETED');
 const correction=await read();a.equal(correction.draft.changeType,'EDITORIAL');
 await a.rejects(prepare({...publish,unexpected:true}));
 const done=await call('execute',await prepare({...publish,materiality:'EDITORIAL',expectedRevision:2,expectedDraftRevision:correction.draftRevision,contentHash:correction.draft.contentHash}));a.equal(done.result.state,'COMPLETED');
 const latest=await read();a.equal(latest.revision,3);
 const patch={...editorial,summary:'Redação esclarecida para revisão humana'};
 const editAgain=await prepare({action:'DRAFT_SAVE',items:[patch],expectedRevision:3,expectedDraftRevision:latest.draftRevision});
 a.equal((await call('execute',editAgain)).result.state,'COMPLETED');
 const reviewed=await read();a.equal(reviewed.draft.changeType,'REVIEW_REQUIRED');
 const discard=await prepare({action:'DISCARD_DRAFT',expectedRevision:3,expectedDraftRevision:reviewed.draftRevision});
 a.equal((await call('execute',discard)).result.state,'COMPLETED');a.equal((await read()).draft,null);
 a.equal((await get(anchor)).revision,3);
 if(process.env.GEAPA_AXIS_PORTAL_ROOT)await t.test('built Portal DOM, authenticated client and public reader',()=>require('./fixtures/axis-portal.cjs')(process.env.GEAPA_AXIS_PORTAL_ROOT,{call,options,get,readAct}));
});
