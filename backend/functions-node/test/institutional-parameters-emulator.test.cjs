'use strict';
Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});
const {test}=require('node:test'),a=require('assert/strict'),{Firestore}=require('@google-cloud/firestore'),{changeInstitutionalParameter}=require('../src/institutional-parameters.cjs'),{PROJECT,DEMO,EXECUTOR,ROOT}=require('../src/environment.cjs'),{fixture}=require('./institutional-fixture.cjs'),crypto=require('crypto');
test('operational parameters: canonical A/B/C with authentication and atomic receipts',{skip:process.env.GEAPA_INSTITUTIONAL_EMULATOR_TEST!=='1'},async t=>{
 const db=new Firestore({projectId:DEMO,databaseId:process.env.GEAPA_PARAMETER_TEST_DATABASE||'(default)'}),ref=p=>db.doc((ROOT?ROOT+'/':'')+p),ID='ATIVIDADES_DESTACAR_PROXIMA',path='institutionalOperationalParameters/'+ID,now=Date.now(),metrics=[];let revoked=false,badApp=false;
 const auth={verifyIdToken:async(token,check)=>{a.equal(check,true);if(revoked)throw Object.assign(Error('revoked'),{code:'auth/id-token-revoked'});return {uid:token,sub:token,aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,exp:Math.floor(Date.now()/1000)+3600,iat:Math.floor(now/1000),auth_time:Math.floor(now/1000)}}},appCheck={verifyToken:async()=>{if(badApp)throw Error('INVALID');return {appId:'SYN_APP'}}};
 const call=(action,request,uid='CF_ADMIN',hooks={})=>changeInstitutionalParameter({db,auth,appCheck,token:uid,appCheckToken:'synthetic-emulator-only',origin:'https://geapa-convergencia-dev.web.app',body:{action:'institutionalParameter'+action,request},hooks});
 const input={parameterId:ID,action:'PROPOSE',proposalId:'',expectedRevision:1,expectedProposalRevision:0,value:false,reason:'Alteração de destaque exclusivamente sintética'};
 const prepare=async(patch={},uid='CF_ADMIN')=>(await call('Preview',{operationId:crypto.randomBytes(16).toString('hex'),input:{...input,...patch}},uid)).result.request;
 async function seed(mode='DIRECT'){
  const h=fixture('DIRETOR_ADMINISTRATIVO'),caps=['INSTITUTIONAL_PARAMETER_PROPOSE','INSTITUTIONAL_PARAMETER_ACKNOWLEDGE','INSTITUTIONAL_PARAMETER_DECIDE'];h.policy.targets.allowedResources=['institutionalDirectory/parameters'];
  h.docs['memberAuthzSubjects/PES-000002']={...h.docs['memberAuthzSubjects/PES-000001'],idPessoa:'PES-000002'};
  h.docs['memberCurrentStates/PES-000002']={...h.docs['memberCurrentStates/PES-000001'],idPessoa:'PES-000002'};
  h.docs['memberAuthBindings/CF_REVIEWER']={...h.docs['memberAuthBindings/CF_ADMIN'],id:'CF_REVIEWER',uid:'CF_REVIEWER',idPessoa:'PES-000002'};
  h.docs['portalUsers/CF_REVIEWER']=JSON.parse(h.domain.run('(x)=>f4MemberRepository_().bindingView(x.binding,x.person)',{binding:h.docs['memberAuthBindings/CF_REVIEWER'],person:h.docs['memberIdentities/PES-000002']}));
  h.docs['memberFunctions/VIG-002']={...h.docs['memberFunctions/VIG-001'],id:'VIG-002',idPessoa:'PES-000002',idVinculo:'VINC-002'};h.docs['memberAggregateHeads/PES-000002'].paths.push('memberFunctions/VIG-002');
  h.docs['memberRoleCatalog/REVIEW_ROLE']={...h.docs['memberRoleCatalog/CARGO-001'],id:'REVIEW_ROLE',roleKey:'PRESIDENTE'};h.docs['memberFunctions/VIG-002'].idCargo='REVIEW_ROLE';h.docs['memberFunctions/VIG-002'].scopeKey='PRESIDENCIA';
  const policy={...h.policy,id:'PARAM_POLICY',capabilities:caps,fieldMasks:Object.fromEntries(caps.map(c=>[c,['value']])),targets:{...h.policy.targets,allowedPersons:['PES-000001','PES-000002'],allowedResources:[path]}};
  const control={schemaVersion:'institutional-parameter-control-v1',projectId:PROJECT,commandType:'institutional.parameter.change',executor:EXECUTOR,enabled:true,publicationEnabled:false,epoch:1,revision:1,actorUids:['CF_ADMIN','CF_REVIEWER'],parameterIds:[ID],policyIds:['PARAM_POLICY','PARAM_REVIEW_POLICY'],availabilityMode:'TIMEBOXED',startsAt:now-1000,expiresAt:now+3600000,rateLimit:{windowMs:3600000,maxAdmissions:40},browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYN_APP']}};
  const b=db.batch();for(const [p,v]of Object.entries({...h.docs,'memberAuthzPolicies/PARAM_POLICY':{...policy,targets:{...policy.targets,allowedPersons:['PES-000001']}},'memberAuthzPolicies/PARAM_REVIEW_POLICY':{...policy,id:'PARAM_REVIEW_POLICY',actorSelector:{...policy.actorSelector,roleKey:'PRESIDENTE',actorScope:'PRESIDENCIA'},targets:{...policy.targets,allowedPersons:['PES-000002']}},'institutionalParameterControl/current':control,[path]:{schemaVersion:'institutional-operational-parameter-v1',id:ID,revision:1,value:true,mode,provenance:{kind:'SYNTHETIC'}}}))b.set(ref(p),v);
  b.delete(ref('institutionalParameterHistory/'+ID));for(const uid of ['CF_ADMIN','CF_REVIEWER'])b.delete(ref('institutionalParameterRate/'+crypto.createHash('sha256').update(JSON.stringify(uid)).digest('hex').slice(0,32)));await b.commit();return h;
 }
 // Imported historical proposals are fixtures, never admitted via the new direct contract.
 async function legacyProposal(){
  const id=crypto.randomBytes(16).toString('hex'),v=(await ref(path).get()).data();
  await ref('institutionalParameterProposals/'+id).set({schemaVersion:'institutional-parameter-proposal-v1',id,parameterId:ID,revision:1,parameterRevision:1,mode:v.mode,value:false,reason:input.reason,proposerUid:'CF_ADMIN',proposerPersonId:'PES-000001',proposerPolicies:[{id:'PARAM_POLICY',revision:1}],controlRevision:1,epoch:1,createdAt:now,expiresAt:now+3600000,state:'PROPOSED'});
  await ref('institutionalParameterHistory/'+ID).set({schemaVersion:'institutional-parameter-history-v1',events:[{operationId:id,proposalId:id,action:'PROPOSE',reason:input.reason,actorPersonId:'PES-000001',at:now,before:true,after:true,revisionBefore:1,revisionAfter:1}]});
  return {result:{proposalId:id}};
 }
 try{
 await t.test('direct preview zero writes; SIM to NAO and back; replay zero effects',async()=>{await seed();const r=await prepare(),out=await call('Execute',r);metrics.push(out.metrics);a.equal(out.result.value,false);a.equal(out.metrics.writes,7);a.equal((await call('Execute',r)).metrics.writes,0);await call('Execute',await prepare({value:true,expectedRevision:2}));a.equal((await ref(path).get()).data().value,true);a.equal((await ref('institutionalParameterHistory/'+ID).get()).data().events.length,2);});
 for(const [mode,decision,state]of [['AWARENESS','ACKNOWLEDGE','ACKNOWLEDGED'],['APPROVAL','APPROVE','APPROVED']])await t.test(mode+' requires a distinct director, exact proposal and explicit activation',async()=>{await seed(mode);const q=await legacyProposal(),id=q.result.proposalId;const patch={proposalId:id,expectedProposalRevision:1,action:decision};await a.rejects(prepare(patch),/AUTHORIZATION_DENIED/);await a.rejects(prepare({...patch,action:mode==='AWARENESS'?'APPROVE':'ACKNOWLEDGE'},'CF_REVIEWER'),/COMMAND_PAYLOAD_INVALID/);a.equal((await ref(path).get()).data().value,true);const d=await call('Execute',await prepare(patch,'CF_REVIEWER'),'CF_REVIEWER');a.equal(d.result.proposalState,state);a.equal((await ref(path).get()).data().value,true);await call('Execute',await prepare({action:'ACTIVATE',proposalId:id,expectedProposalRevision:2}));a.equal((await ref(path).get()).data().value,false);});
 await t.test('rejected proposal cannot activate; same person under second UID cannot attest',async()=>{await seed('APPROVAL');const q=(await legacyProposal()).result;await ref('memberAuthBindings/CF_REVIEWER').update({idPessoa:'PES-000001'});await ref('portalUsers/CF_REVIEWER').update({idPessoa:'PES-000001'});await a.rejects(prepare({action:'APPROVE',proposalId:q.proposalId,expectedProposalRevision:1},'CF_REVIEWER'),/AUTHORIZATION_DENIED/);await ref('memberAuthBindings/CF_REVIEWER').update({idPessoa:'PES-000002'});await ref('portalUsers/CF_REVIEWER').update({idPessoa:'PES-000002'});await call('Execute',await prepare({action:'REJECT',proposalId:q.proposalId,expectedProposalRevision:1},'CF_REVIEWER'),'CF_REVIEWER');await a.rejects(prepare({action:'ACTIVATE',proposalId:q.proposalId,expectedProposalRevision:2}),/AUTHORIZATION_DENIED/);});
 await t.test('awareness denies a different person holding the same role',async()=>{await seed('AWARENESS');const q=(await legacyProposal()).result;await ref('memberRoleCatalog/REVIEW_ROLE').update({roleKey:'DIRETOR_ADMINISTRATIVO'});await ref('memberFunctions/VIG-002').update({scopeKey:'ADMINISTRACAO'});await ref('memberAuthzPolicies/PARAM_REVIEW_POLICY').update({'actorSelector.roleKey':'DIRETOR_ADMINISTRATIVO','actorSelector.actorScope':'ADMINISTRACAO'});await a.rejects(prepare({action:'ACKNOWLEDGE',proposalId:q.proposalId,expectedProposalRevision:1},'CF_REVIEWER'),/AUTHORIZATION_DENIED/);});
 await t.test('two concurrent proposals cannot overwrite a revision',async()=>{await seed();const r1=await prepare(),r2=await prepare();const out=await Promise.allSettled([call('Execute',r1),call('Execute',r2)]);a.equal(out.filter(r=>r.status==='fulfilled').length,1);a.equal((await ref(path).get()).data().revision,2);});
 await t.test('lost response recovered after admissions close; failure before commit has no receipt',async()=>{await seed();const r=await prepare();await a.rejects(call('Execute',r,'CF_ADMIN',{afterCommit:()=>{throw Error('LOST')}}),/LOST/);await ref('institutionalParameterControl/current').update({enabled:false});a.equal((await call('Status',{operationId:r.operationId,digest:r.digest})).result.state,'COMPLETED');await seed();const s=await prepare();await a.rejects(call('Execute',s,'CF_ADMIN',{beforeCommit:()=>{throw Error('BEFORE')}}),/BEFORE/);a.equal((await call('Status',{operationId:s.operationId,digest:s.digest})).result.state,'NOT_ADMITTED');});
 await t.test('field masks, nominal target, read-only policy and foreign parameters deny at current revision',async()=>{for(const patch of [{'fieldMasks.INSTITUTIONAL_PARAMETER_PROPOSE':[]},{'targets.allowedPersons':['OTHER']},{'targets.allowedResources':['OTHER']},{active:false}]){await seed();await ref('memberAuthzPolicies/PARAM_POLICY').update(patch);await a.rejects(prepare());}await seed();for(const parameterId of ['AUTH_PROVIDER','FREQUENCIA_MINIMA','ATIVIDADES_PRELOAD_LIMITE','ATIVIDADES_PRELOAD_DETALHES'])await a.rejects(prepare({parameterId}),/COMMAND_PAYLOAD_INVALID/);await a.rejects(prepare({value:'NAO'}),/COMMAND_PAYLOAD_INVALID/);});
 await t.test('revocation, ended function and App Check failure prevent writes',async()=>{await seed();revoked=true;await a.rejects(prepare(),/AUTH_BINDING_INVALID/);revoked=false;badApp=true;await a.rejects(prepare(),/APP_CHECK_INVALID/);badApp=false;await ref('memberFunctions/VIG-001').update({endDateReal:'2020-01-01'});await a.rejects(prepare());});
 await t.test('changed decision authority or parameter revision invalidates approval',async()=>{await seed('APPROVAL');const q=(await legacyProposal()).result;await call('Execute',await prepare({action:'APPROVE',proposalId:q.proposalId,expectedProposalRevision:1},'CF_REVIEWER'),'CF_REVIEWER');await ref('memberFunctions/VIG-002').update({endDateReal:'2020-01-01'});await a.rejects(prepare({action:'ACTIVATE',proposalId:q.proposalId,expectedProposalRevision:2}));});
 await t.test('rate limit preserves recovery; no arbitrary writes or altered digest',async()=>{await seed();await ref('institutionalParameterControl/current').update({'rateLimit.maxAdmissions':1});const r=await prepare();await a.rejects(call('Execute',{...r,digest:'a'.repeat(64)}),/OPERATION_CONFLICT/);await call('Execute',r);await a.rejects(call('Execute',await prepare({value:true,expectedRevision:2})),/PILOT_LIMIT_REACHED/);a.equal((await call('Status',{operationId:r.operationId,digest:r.digest})).result.state,'COMPLETED');});
 await t.test('read catalog stays operational; current value, pending proposal and stale read fence',async()=>{await seed('AWARENESS');await legacyProposal();await ref('projectionRecoveryControl/current').set({schemaVersion:'activity-projection-recovery-v1',projectId:PROJECT,namespace:ROOT,enabled:true,revision:1,startsAt:now-1000,expiresAt:now+3600000,policyIds:['PEOPLE_POLICY'],readModelCommands:[],browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYN_APP']},specializedReaders:{enabled:true,actorUids:['CF_ADMIN'],routes:['/admin/gestao-institucional']}});const read=(hooks={})=>require('../src/act-readers.cjs').readAct({db,auth,appCheck,token:'CF_ADMIN',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action:'actRead',request:{route:'/admin/gestao-institucional',params:{section:'parameters',query:'',kind:'',page:1}}},hooks});const out=await read();metrics.push(out.metrics);a.equal(out.result.data.items.length,11);a(out.result.data.items.some(r=>r.id==='ATAS_PRAZO_CIENCIA_AUSENTES_HORAS'));const row=out.result.data.items.find(r=>r.id===ID);a.equal(row.parameter.value,true);a.equal(row.parameter.proposals.at(-1).state,'PROPOSED');a.equal(JSON.stringify(out.result).includes('proposerUid'),false);await a.rejects(read({beforeReturn:()=>ref(path).update({revision:2,value:false})}),/ACCESS_REVOKED/);});
 await t.test('institutional bootstrap without ACT permissions remains fenced and cannot read ACT',async()=>{await seed('AWARENESS');await ref('projectionRecoveryControl/current').set({schemaVersion:'activity-projection-recovery-v1',projectId:PROJECT,namespace:ROOT,enabled:true,revision:1,startsAt:now-1000,expiresAt:now+3600000,policyIds:['PEOPLE_POLICY'],readModelCommands:[],browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYN_APP']},specializedReaders:{enabled:true,actorUids:['CF_ADMIN'],routes:['/act/context','/atividades/listar']}});const read=(route='/act/context',hooks={})=>require('../src/act-readers.cjs').readAct({db,auth,appCheck,token:'CF_ADMIN',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action:'actRead',request:{route,params:{}}},hooks});const out=await read();metrics.push(out.metrics);a.equal(out.result.institutionalOnly,true);a.equal(out.result.board,false);a.equal(out.result.navigation.routes['institutional-parameters'],true);a.equal(out.metrics.writes,0);await a.rejects(read('/atividades/listar'),/AUTHORIZATION_DENIED/);await a.rejects(read('/act/context',{beforeReturn:()=>ref('memberAuthzPolicies/PEOPLE_POLICY').update({active:false})}),/ACCESS_REVOKED/);});
 for(const oldMode of ['DIRECT','AWARENESS','APPROVAL'])for(const uid of ['CF_ADMIN','CF_REVIEWER'])await t.test('V1 direct change by '+uid+' over stored '+oldMode,async()=>{
  await seed(oldMode);const before=(await ref(path).get()).data(),r=await prepare({},uid),out=await call('Execute',r,uid);
  a.equal(out.result.activated,true);a.equal(out.result.revision,2);a.equal(out.metrics.writes,7);
  a.equal((await ref(path).get()).data().mode,'DIRECT');a.equal((await ref('institutionalParameterProposals/'+r.operationId).get()).data().state,'ACTIVATED');
  const audit=(await ref('institutionalParameterAudit/'+r.operationId).get()).data();a.equal(audit.before,before.value);a.equal(audit.after,false);a.equal(audit.mode,'DIRECT');a.equal(audit.effect,'PORTAL');a(audit.policyRefs.length);
  a.equal((await call('Execute',r,uid)).metrics.writes,0);a.equal((await call('Status',{operationId:r.operationId,digest:r.digest},uid)).result.operationId,r.operationId);
 });
 for(const mode of ['DIRECT','AWARENESS','APPROVAL'])for(const role of ['VICE_PRESIDENTE','DIRETOR_RECURSOS_HUMANOS','DIRETOR_COMUNICACAO','DIRETOR_EXTENSAO','TESOUREIRO'])await t.test('V1 denies '+role+' even with policy in '+mode,async()=>{
  await seed(mode);const scope=({VICE_PRESIDENTE:'PRESIDENCIA',DIRETOR_RECURSOS_HUMANOS:'RECURSOS_HUMANOS',DIRETOR_COMUNICACAO:'COMUNICACAO',DIRETOR_EXTENSAO:'EXTENSAO',TESOUREIRO:'FINANCAS'})[role];
  await ref('memberRoleCatalog/CARGO-001').update({roleKey:role});await ref('memberFunctions/VIG-001').update({scopeKey:scope});await ref('memberAuthzPolicies/PARAM_POLICY').update({'actorSelector.roleKey':role,'actorSelector.actorScope':scope});
  await a.rejects(prepare(),/AUTHORIZATION_DENIED/);a.equal((await ref(path).get()).data().revision,1);
 });
 await t.test('ordinary member with a role-labelled policy cannot change a parameter',async()=>{
  await seed();const h=(await ref('memberAggregateHeads/PES-000001').get()).data();await ref('memberAggregateHeads/PES-000001').update({paths:h.paths.filter(p=>p!=='memberFunctions/VIG-001')});
  await a.rejects(prepare(),/AUTHORIZATION_DENIED/);a.equal((await ref(path).get()).data().revision,1);
 });
 for(const mode of ['AWARENESS','APPROVAL'])await t.test('new direct change leaves old '+mode+' proposal intact and stale',async()=>{
  await seed(mode);const old=(await legacyProposal()).result.proposalId,before=(await ref('institutionalParameterProposals/'+old).get()).data();
  await call('Execute',await prepare());a.deepEqual((await ref('institutionalParameterProposals/'+old).get()).data(),before);
  await a.rejects(prepare({action:mode==='AWARENESS'?'ACKNOWLEDGE':'APPROVE',proposalId:old,expectedRevision:2,expectedProposalRevision:1},'CF_REVIEWER'),/REVISION_CONFLICT/);
  a.equal((await ref('institutionalParameterHistory/'+ID).get()).data().events.length,2);
 });
 await t.test('revocation between preview and execute preserves all business records',async()=>{
  for(const [p,patch]of [['memberAuthzPolicies/PARAM_POLICY',{active:false}],['memberRoleCatalog/CARGO-001',{active:false}],['memberFunctions/VIG-001',{endDateReal:'2020-01-01'}]]){
   await seed();const r=await prepare();await ref(p).update(patch);await a.rejects(call('Execute',r));a.equal((await ref(path).get()).data().revision,1);a.equal((await ref('institutionalParameterReceipts/'+r.operationId).get()).exists,false);
  }
 });
 await t.test('native transaction rechecks competence revoked immediately before commit',async()=>{
  await seed();const r=await prepare();let attempts=0,mutation;
  await a.rejects(call('Execute',r,'CF_ADMIN',{beforeCommit:async()=>{
   if(attempts++===0){mutation=ref('memberAuthzPolicies/PARAM_POLICY').update({active:false});await mutation;}
  }}),/AUTHORIZATION_DENIED/);
  if(mutation)await mutation;a.equal((await ref(path).get()).data().revision,1);a.equal((await ref('institutionalParameterReceipts/'+r.operationId).get()).exists,false);
 });
 await t.test('old preview hash cannot silently acquire the new direct effect',async()=>{
  await seed('AWARENESS');const r=await prepare(),h=fixture('DIRETOR_ADMINISTRATIVO'),v=(await ref(path).get()).data();
  r.documentHash=JSON.parse(h.domain.run('(x)=>f4Core_().hash(f4Firestore_().encode({parameter:x,proposal:null}))',v));
  const {digest,...semantic}=r;r.digest=JSON.parse(h.domain.run('(x)=>f4InstitutionalParameters_().digest(nodeConfig,"CF_ADMIN",x)',semantic));
  await a.rejects(call('Execute',r),/REVISION_CONFLICT/);a.equal((await ref(path).get()).data().revision,1);
 });
 await t.test('client cannot reclassify or create a parameter through the fixed writer',async()=>{
  await seed();for(const patch of [{effect:'PORTAL'},{mode:'DIRECT'},{action:'CREATE'},{parameterId:'FREQUENCIA_MINIMA'},{parameterId:'ATIVIDADES_PRELOAD_DETALHES'},{parameterId:'ATIVIDADES_PRELOAD_LIMITE'}])await a.rejects(prepare(patch));
  a.equal((await ref(path).get()).data().revision,1);
 });
 await t.test('ATIVIDADES_ITENS_POR_PAGINA, APRESENTACOES_ITENS_POR_PAGINA and CICLOS_ITENS_POR_PAGINA bump module fences + portalReaderControl generation',async()=>{
  await seed();
  const pageId='ATIVIDADES_ITENS_POR_PAGINA',pagePath='institutionalOperationalParameters/'+pageId;
  const presId='APRESENTACOES_ITENS_POR_PAGINA',presPath='institutionalOperationalParameters/'+presId;
  const cycId='CICLOS_ITENS_POR_PAGINA',cycPath='institutionalOperationalParameters/'+cycId;
  await ref('institutionalParameterControl/current').update({parameterIds:[ID,pageId,presId,cycId]});
  await ref('memberAuthzPolicies/PARAM_POLICY').update({'targets.allowedResources':[path,pagePath,presPath,cycPath]});
  await ref(pagePath).set({schemaVersion:'institutional-operational-parameter-v1',id:pageId,revision:1,value:15,mode:'DIRECT',provenance:{kind:'SYNTHETIC'}});
  await ref(presPath).set({schemaVersion:'institutional-operational-parameter-v1',id:presId,revision:1,value:15,mode:'DIRECT',provenance:{kind:'SYNTHETIC'}});
  await ref(cycPath).set({schemaVersion:'institutional-operational-parameter-v1',id:cycId,revision:1,value:15,mode:'DIRECT',provenance:{kind:'SYNTHETIC'}});
  await ref('portalReaderControl/current').set({enabled:true,generation:3});
  for(const badVal of [5,12,35,99,true,'15'])await a.rejects(prepare({parameterId:pageId,value:badVal,expectedRevision:1}),/COMMAND_PAYLOAD_INVALID/);
  const req=await prepare({parameterId:pageId,value:20,expectedRevision:1});
  const out=await call('Execute',req);
  a.equal(out.result.activated,true);a.equal(out.result.value,20);
  a.equal((await ref(pagePath).get()).data().value,20);
  a.equal((await ref('portalReaderResourceFences/cycles_catalog').get()).data().revision,1);
  a.equal((await ref('portalReaderControl/current').get()).data().generation,4);
  await a.rejects(prepare({parameterId:presId,value:30,expectedRevision:1}),/COMMAND_PAYLOAD_INVALID/);
  const presOut=await call('Execute',await prepare({parameterId:presId,value:10,expectedRevision:1}));
  a.equal(presOut.result.activated,true);a.equal(presOut.result.value,10);
  a.equal((await ref(presPath).get()).data().value,10);
  a.equal((await ref('portalReaderResourceFences/activities').get()).data().revision,1);
  a.equal((await ref('portalReaderControl/current').get()).data().generation,5);
  await a.rejects(prepare({parameterId:cycId,value:30,expectedRevision:1}),/COMMAND_PAYLOAD_INVALID/);
  const cycOut=await call('Execute',await prepare({parameterId:cycId,value:25,expectedRevision:1}));
  a.equal(cycOut.result.activated,true);a.equal(cycOut.result.value,25);
  a.equal((await ref(cycPath).get()).data().value,25);
  a.equal((await ref('portalReaderResourceFences/cycles_catalog').get()).data().revision,2);
  a.equal((await ref('portalReaderControl/current').get()).data().generation,6);
 });
 console.log(JSON.stringify({emulatorOnly:true,metrics}));
 }finally{await db.terminate();}
});
