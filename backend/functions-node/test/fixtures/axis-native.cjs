'use strict';
Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GEAPA_ACTIVITY_COMMANDS_ENABLED:'true',GEAPA_ACT_FLOWS_ENABLED:'true',GEAPA_ACT_EXTENSIONS_ENABLED:'true',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});
const a=require('node:assert/strict');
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

module.exports=async function createAxisHarness(t,{voters=1,realAuth=false,temporaryVoter=false}={}){
 const crypto=require('node:crypto'),{execute}=require('../../src/executor.cjs'),{readAct}=require('../../src/act-readers.cjs'),
  {PROJECT,DEMO,EXECUTOR}=require('../../src/environment.cjs');
 const {domain,docs}=require('../activity-profile-fixture.cjs').setup('PRESIDENTE');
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
 const policy=docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'],caps=['PRESENTATION_PLAN_MANAGE','PRESENTATION_AXIS_VOTE','ACTIVITY_BOARD_READ'];
 policy.capabilities=caps;policy.fieldMasks=Object.fromEntries(caps.map(cap=>[cap,[]]));
 policy.targets.allowedTargetScopes=['PRESENTATIONS_PLAN','ACTIVITIES'];policy.targets.allowedResources=[anchor,'activityAttendanceRegistry/current'];delete policy.targets.resourceScope;
 const commands=['AXIS_CONTENT_SAVE','AXIS_CONTENT_PUBLISH','AXIS_CONTENT_VOTE'],window={startsAt:now-5000,expiresAt:now+3600000};
 docs['activityExecutorControl/current']={schemaVersion:'activity-executor-control-v1',projectId:PROJECT,enabled:true,revision:1,actorUids:['CF_ADMIN'],policyIds:['CF_DEV_ACT_POLICY'],...window,browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYN_APP']}};
 docs['projectionRecoveryControl/current']={schemaVersion:'activity-projection-recovery-v1',projectId:PROJECT};
 Object.assign(docs['projectionRecoveryControl/current'],{namespace:'',enabled:true,revision:1,...window,policyIds:['CF_DEV_ACT_POLICY'],readModelCommands:commands,browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYN_APP']},specializedReaders:{enabled:true,actorUids:['CF_ADMIN'],routes:['/admin/eixos-tematicos']}});
 docs['actFlowExecutorScopes/SYN_AXES']={id:'SYN_AXES',projectId:PROJECT,synthetic:true,revision:1,resourcePaths:[anchor]};
 for(const cmd of commands){const id='ACT_FLOW_'+cmd;docs['commandExecutorRoutes/'+id]={schemaVersion:'geapa-act-flow-route-v1',projectId:PROJECT,routeId:id,commandType:'ACT.'+cmd,scopeId:'SYN_AXES',syntheticOnly:true,executor:EXECUTOR,state:'ACTIVE',epoch:1,revision:1,actorUids:['CF_ADMIN'],operationIds:[],maxOperations:40,availabilityMode:'TIMEBOXED',...window};}
 const actors=['CF_ADMIN'];const policies=['CF_DEV_ACT_POLICY'];
 for(let i=2;i<=voters;i++){
  const person='PES-00000'+i,fn='VIG-00'+i,link='VINC-00'+i,uid='CF_VOTER_'+i,role='CARGO-00'+i,policyId='AXIS_POLICY_'+i;
  const replace=v=>typeof v==='string'?v.replaceAll('PES-000001',person).replaceAll('VIG-001',fn).replaceAll('VINC-001',link).replaceAll('CARGO-001',role).replaceAll('CF_ADMIN',uid):v?.toMillis?v:Array.isArray(v)?v.map(replace):v&&typeof v==='object'?Object.fromEntries(Object.entries(v).map(([k,x])=>[k,replace(x)])):v;
  for(const prefix of ['memberIdentities/','memberPrivateProfiles/','memberAggregateHeads/','memberAuthzSubjects/','memberCurrentStates/'])docs[prefix+person]=replace(docs[prefix+'PES-000001']);
  docs['memberLinks/'+link]=replace(docs['memberLinks/VINC-001']);docs['memberFunctions/'+fn]=replace(docs['memberFunctions/VIG-001']);
  const roleKey=i===2?'VICE_PRESIDENTE':'DIRETOR_ADMINISTRATIVO',scope=i===2?'PRESIDENCIA':'ADMINISTRACAO';
  docs['memberRoleCatalog/'+role]={...replace(docs['memberRoleCatalog/CARGO-001']),roleKey};docs['memberFunctions/'+fn].scopeKey=scope;
  docs['memberAuthBindings/'+uid]=replace(docs['memberAuthBindings/CF_ADMIN']);docs['portalUsers/'+uid]=replace(docs['portalUsers/CF_ADMIN']);
  docs['memberAuthzPolicies/'+policyId]={...policy,id:policyId,actorSelector:{...policy.actorSelector,roleKey,actorScope:scope},capabilities:['PRESENTATION_AXIS_VOTE','ACTIVITY_BOARD_READ'],fieldMasks:{PRESENTATION_AXIS_VOTE:[],ACTIVITY_BOARD_READ:[]},targets:{...policy.targets,allowedPersons:[person]}};
  actors.push(uid);policies.push(policyId);
 }
 if(temporaryVoter){
  a.equal(voters,3);const fn=docs['memberFunctions/VIG-003'];
  docs['memberRoleCatalog/CARGO-003']={schemaVersion:'m1-memberRoleCatalog-v2',id:'CARGO-003',revision:1,origin:'BOARD_PROCEDURE',roleKey:'DIRETOR_TEMPORARIO',group:'DIRETORIA',active:true,boardId:fn.idDiretoria,scopeKey:fn.scopeKey,procedureId:'GOV_'+'a'.repeat(32),name:'Diretor temporario sintetico',startDate:fn.startDate,endDate:fn.endDatePlanned,advisoryAllowed:false};
  Object.assign(docs['memberAuthzPolicies/AXIS_POLICY_3'],{capabilities:['PRESENTATION_AXIS_VOTE'],fieldMasks:{PRESENTATION_AXIS_VOTE:[]},actorSelector:{kind:'ROLE',roleKey:'DIRETOR_TEMPORARIO',group:'DIRETORIA',actorScope:fn.scopeKey}});
 }
 for(const path of ['activityExecutorControl/current','projectionRecoveryControl/current']){docs[path].actorUids=actors;docs[path].policyIds=policies;}
 docs['projectionRecoveryControl/current'].specializedReaders.actorUids=actors;
 for(const cmd of commands)docs['commandExecutorRoutes/ACT_FLOW_'+cmd].actorUids=actors;
 let nativeAuth=null,tokens={};
 if(realAuth){
  const {initializeApp,deleteApp}=require('firebase-admin/app'),{getAuth}=require('firebase-admin/auth'),app=initializeApp({projectId:DEMO},'axis-'+crypto.randomBytes(6).toString('hex'));nativeAuth=getAuth(app);
  const created=[];t.after(async()=>{for(const uid of created)await nativeAuth.deleteUser(uid);await deleteApp(app);});
  const prefix='AXIS_'+crypto.randomBytes(5).toString('hex')+'_';
  for(const actor of [...actors,'CF_NONE']){
   const uid=prefix+actor,email=uid.toLowerCase()+'@example.invalid',password=crypto.randomBytes(18).toString('hex');await nativeAuth.createUser({uid,email,password});created.push(uid);
   const r=await fetch('http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=synthetic-emulator',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({email,password,returnSecureToken:true})});a(r.ok);tokens[actor]=(await r.json()).idToken;
   if(docs['memberAuthBindings/'+actor]){const b=docs['memberAuthBindings/'+actor];docs['memberAuthBindings/'+uid]={...b,id:uid,uid};delete docs['memberAuthBindings/'+actor];docs['portalUsers/'+uid]=run('x=>f4MemberRepository_().bindingView(nodeTx.get("memberAuthBindings/"+x.uid).data(),nodeTx.get("memberIdentities/"+x.person).data())',{uid,person:b.idPessoa});delete docs['portalUsers/'+actor];}
  }
  for(const doc of Object.values(docs)){if(doc.actorUids)doc.actorUids=doc.actorUids.map(uid=>prefix+uid);if(doc.specializedReaders?.actorUids)doc.specializedReaders.actorUids=doc.specializedReaders.actorUids.map(uid=>prefix+uid);}
 }
 let db;
 {
  a.equal(process.env.FIRESTORE_EMULATOR_HOST,'127.0.0.1:8187');
  const {Firestore}=require('@google-cloud/firestore');
  db=new Firestore({projectId:DEMO,databaseId:'axis-test-'+crypto.randomBytes(8).toString('hex')});
  t.after(()=>db.terminate());
  const batch=db.batch();for(const [path,doc] of Object.entries(docs))batch.set(db.doc(path),doc);
  await batch.commit();
 }
 let uid='CF_ADMIN',validApp=true;
 const auth={verifyIdToken:async(_,revoked)=>{a(revoked);return {uid,sub:uid,aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,iat:Math.floor(now/1000),auth_time:Math.floor(now/1000),exp:Math.floor(now/1000)+3600};}};
 const options={db,auth:nativeAuth||auth,appCheck:{verifyToken:async()=>{if(!validApp)throw Error('INVALID');return {appId:'SYN_APP'};}},get token(){return realAuth?tokens[uid]:'SYN_LOCAL'},appCheckToken:'SYN_LOCAL',origin:'https://geapa-convergencia-dev.web.app'};
 const call=(action,request,hooks={})=>execute({...options,body:{action,request},hooks});
 const read=async()=>(await readAct({...options,body:{action:'actRead',request:{route:'/admin/eixos-tematicos',params:{}}}})).result.data;
 const prepare=async payload=>(await call('flowPortalPrepare',{route,payload,operationId:crypto.randomBytes(16).toString('hex')})).request;
 const get=async path=>(await db.doc(path).get()).data();
 return {crypto,domain,docs,run,now,anchor,route,v,paths,axisRef,prior,policy,options,call,read,prepare,get,db,DEMO,readAct,setUid(value){uid=value;},setApp(valid){validApp=valid;}};
};
