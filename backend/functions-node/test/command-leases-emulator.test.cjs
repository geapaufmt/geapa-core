'use strict';
Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:process.env.FIRESTORE_EMULATOR_HOST||'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:process.env.FIREBASE_AUTH_EMULATOR_HOST||'127.0.0.1:9197'});
const {test}=require('node:test'),a=require('node:assert/strict'),crypto=require('node:crypto');
const {Firestore,Timestamp}=require('@google-cloud/firestore');
const {setup}=require('./people-fixture.cjs'),{grant}=require('./dev-administrative-fixture.cjs');
const {PROJECT,DEMO,EXECUTOR}=require('../src/environment.cjs'),{executeMember}=require('../src/member-executor.cjs');

test('AUD-H08: commandLeases invariants through canonical executeMember (LEASE_LOST, expiry takeover, attempts===3 -> RECONCILIATION_REQUIRED, concurrency & idempotency)',{skip:process.env.GEAPA_COMMAND_LEASES_EMULATOR_TEST!=='1'},async t=>{
 const db=new Firestore({projectId:DEMO}),h=setup('DIRETOR_ADMINISTRATIVO',2),docs=h.docs,now=Date.now(),uid='CF_ADMIN',person=h.ids[0],corrId='b'.repeat(32);
 grant(h);h.policy.active=false;
 const appCheck={verifyToken:async()=>({appId:'SYN_APP'})};
 const auth={verifyIdToken:async(token,check)=>{a.equal(check,true);return {uid:token,sub:token,aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,iat:Math.floor(now/1000),auth_time:Math.floor(now/1000),exp:Math.floor(now/1000)+3600};}};
 const opts={db,auth,appCheck,token:uid,appCheckToken:'emulator-only',origin:'https://geapa-convergencia-dev.web.app'};
 const member=(action,request,hooks={})=>executeMember({...opts,body:{action,request},hooks});
 const sp=docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
 docs['memberAuthzPolicies/'+sp.policyId]={schemaVersion:'member-authz-policy-v13',id:sp.policyId,revision:sp.policyRevision,active:true,origin:'F4_M621_INSTITUTIONAL',approvalRef:'SYN_APPROVAL',issuedAt:sp.issuedAt,expiresAt:sp.expiresAt,proofKind:'SELF',capabilities:['MEMBERS_SELF_READ'],actorSelector:{kind:'SELF'},targets:{ownPerson:true,allowedTargetScopes:[],allowedBoards:[],allowedRoles:[],allowedPersons:[],allowedResources:['memberCurrentStates/'+docs['memberAuthBindings/'+uid].idPessoa]},fieldMasks:sp.fieldMasks};
 const gate={projectId:PROJECT,enabled:true,revision:1,startsAt:now-1000,expiresAt:now+3600000,browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYN_APP']}};
 docs['memberOperationalConfig/portal'].commands=['members.profile.correct'];
 docs['memberExecutorControl/current']={...gate,schemaVersion:'member-executor-control-v1',actorUids:[uid],scopeIds:['SYN_LEASES']};
 docs['memberExecutorScopes/SYN_LEASES']={schemaVersion:'member-executor-scope-v1',id:'SYN_LEASES',projectId:PROJECT,synthetic:true,revision:1,personIds:h.ids,approvalRefs:[]};
 docs['commandExecutorRoutes/MEMBERS_PROFILE_CORRECT']={schemaVersion:'member-executor-route-v1',projectId:PROJECT,routeId:'MEMBERS_PROFILE_CORRECT',commandType:'members.profile.correct',scopeId:'SYN_LEASES',syntheticOnly:true,executor:EXECUTOR,state:'ACTIVE',epoch:1,revision:1,actorUids:[uid],operationIds:[],maxOperations:40,startsAt:now-1000,expiresAt:now+3600000};
 const corrections=JSON.parse(h.domain.run('(x)=>f4MemberProfileCorrections_().changes(p=>f4Firestore_().connect(nodeConfig).get(p),{operationId:x.id,ownerUid:"CF_FIXTURE",commandType:"members.self.update",target:{personId:x.person},payload:{operation:"CORRECTION_REQUEST",action:"SUBMIT",requestId:x.id,field:"displayName",value:"Pessoa Lease Concorrente",reason:"Solicitação sintética para testes de lease"},decisionRef:null,evidenceRefs:[],expectedRevisions:[{resourceType:"memberProfileCorrections",id:x.id,revision:0},{resourceType:"memberProfileCorrectionIndexes",id:x.person,revision:0}]},x.now)',{id:corrId,person,now}));
 for(const w of corrections)docs[w.path]=w.data;
 t.after(()=>db.terminate());
 await fetch('http://127.0.0.1:8187/emulator/v1/projects/'+DEMO+'/databases/(default)/documents',{method:'DELETE'});
 const batch=db.batch();for(const [p,v] of Object.entries(docs))batch.set(db.doc(p),v);await batch.commit();
 const originalName=(await db.doc('memberIdentities/'+person).get()).data().displayName;
 const reviewReq=await member('memberPrepare',{operationId:crypto.randomBytes(16).toString('hex'),route:'/admin/correcoes-cadastrais/acao',payload:{requestId:corrId,revision:1,action:'REVIEW',reason:'Análise sintética de lease'}});

 // 1. Concurrent execution on same operationId + idempotent replay produces single commit and preserves APPLY outcome.
 const execReview=await member('memberExecute',reviewReq.request);
 a.equal(execReview.result.state,'COMPLETED');
 const p4=await member('memberPrepare',{operationId:crypto.randomBytes(16).toString('hex'),route:'/admin/correcoes-cadastrais/acao',payload:{requestId:corrId,revision:2,action:'APPLY',reason:'Aplicação concorrente idempotente'}});
 const race=await Promise.allSettled([member('memberExecute',p4.request),member('memberExecute',p4.request)]);
 a.ok(race.some(r=>r.status==='fulfilled'&&r.value.result.state==='COMPLETED'),JSON.stringify(race));
 a.equal((await db.doc('memberIdentities/'+person).get()).data().displayName,'Pessoa Lease Concorrente');
 a.notEqual((await db.doc('memberIdentities/'+person).get()).data().displayName,originalName);
 const replay4=await member('memberRecover',p4.key);
 a.ok(['COMPLETED','RECOVERED'].includes(replay4.result.state));
 a.equal(replay4.dto.receipt.state,'COMPLETED');
 a.equal((await db.doc('memberIdentities/'+person).get()).data().revision,2);

 // Prepare a fresh correction record for LEASE_LOST and exhaustion scenarios (within pending < 2 ticket limit).
 const corr2='c'.repeat(32),person2=h.ids[1];
 const corr2Writes=JSON.parse(h.domain.run('(x)=>f4MemberProfileCorrections_().changes(p=>f4Firestore_().connect(nodeConfig).get(p),{operationId:x.id,ownerUid:"CF_FIXTURE",commandType:"members.self.update",target:{personId:x.person},payload:{operation:"CORRECTION_REQUEST",action:"SUBMIT",requestId:x.id,field:"displayName",value:"Pessoa Lease Exaustão",reason:"Solicitação sintética 2"},decisionRef:null,evidenceRefs:[],expectedRevisions:[{resourceType:"memberProfileCorrections",id:x.id,revision:0},{resourceType:"memberProfileCorrectionIndexes",id:x.person,revision:0}]},x.now)',{id:corr2,person:person2,now}));
 const b2=db.batch();for(const w of corr2Writes)b2.set(db.doc(w.path),w.data);await b2.commit();

 // 2. Lease hijacked before finalize -> LEASE_LOST and zero business writes.
 const p1=await member('memberPrepare',{operationId:crypto.randomBytes(16).toString('hex'),route:'/admin/correcoes-cadastrais/acao',payload:{requestId:corr2,revision:1,action:'REVIEW',reason:'Teste LEASE_LOST'}});
 await a.rejects(member('memberExecute',p1.request,{afterClaim:async key=>{await db.doc('commandLeases/'+key.operationId).update({workerId:'OTHER_WORKER',fencingToken:77});}}),/LEASE_LOST/);
 a.equal((await db.doc('commandReceipts/'+p1.key.operationId).get()).exists,false);
 a.equal((await db.doc('memberProfileCorrections/'+corr2).get()).data().revision,1);

 // 3. Live foreign lease blocks takeover (LEASE_LOST); expiry allows safe takeover until attempts===3 -> RECONCILIATION_REQUIRED.
 const p2=await member('memberPrepare',{operationId:crypto.randomBytes(16).toString('hex'),route:'/admin/correcoes-cadastrais/acao',payload:{requestId:corr2,revision:1,action:'REVIEW',reason:'Teste expiração e exaustão'}});
 await a.rejects(member('memberExecute',p2.request,{afterClaim:()=>{throw Error('SYN_CRASH_1');}}),/SYN_CRASH_1/);
 let lease2=(await db.doc('commandLeases/'+p2.key.operationId).get()).data();
 a.equal(lease2.attempts,1);a.equal(lease2.state,'CLAIMED');
 // Live lease held by another worker cannot be stolen before deadline.
 await db.doc('commandLeases/'+p2.key.operationId).update({workerId:'LIVE_OTHER_WORKER'});
 await a.rejects(member('memberRecover',p2.key),/LEASE_LOST/);
 // Once expired (claimedAt <= deadline < now), safe takeover increments attempts to 2.
 const expire=async op=>{const t=Date.now();await db.doc('commandLeases/'+op).update({claimedAt:Timestamp.fromMillis(t-2000),deadline:Timestamp.fromMillis(t-1000)});};
 await expire(p2.key.operationId);
 await a.rejects(member('memberRecover',p2.key,{afterClaim:()=>{throw Error('SYN_CRASH_2');}}),/SYN_CRASH_2/);
 lease2=(await db.doc('commandLeases/'+p2.key.operationId).get()).data();
 a.equal(lease2.attempts,2);a.equal(lease2.state,'CLAIMED');
 // Expire attempt 2 -> safe takeover reaches attempt 3.
 await expire(p2.key.operationId);
 await a.rejects(member('memberRecover',p2.key,{afterClaim:()=>{throw Error('SYN_CRASH_3');}}),/SYN_CRASH_3/);
 lease2=(await db.doc('commandLeases/'+p2.key.operationId).get()).data();
 a.equal(lease2.attempts,3);a.equal(lease2.state,'CLAIMED');
 // Expire attempt 3 -> claim() exhausts to RECONCILIATION_REQUIRED, status() rejects RECONCILIATION_REQUIRED and blocks further attempts.
 await expire(p2.key.operationId);
 await a.rejects(member('memberRecover',p2.key),/RECONCILIATION_REQUIRED/);
 a.equal((await db.doc('commandLeases/'+p2.key.operationId).get()).data().state,'RECONCILIATION_REQUIRED');
 await a.rejects(member('memberRecover',p2.key),/RECONCILIATION_REQUIRED/);
 a.equal((await db.doc('commandReceipts/'+p2.key.operationId).get()).exists,false);
});
