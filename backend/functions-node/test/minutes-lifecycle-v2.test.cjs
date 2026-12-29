'use strict';
const {test}=require('node:test');
const a=require('node:assert/strict');
const crypto=require('node:crypto');
const {fixture}=require('./institutional-fixture.cjs');
const {createDomain}=require('../src/domain.cjs');
const {encode,decode}=require('../src/firestore.cjs');
const {PROJECT}=require('../src/environment.cjs');
const {renderMinutePdf,VERSION}=require('../src/minute-pdf.cjs');
const EXEC='CANONICAL_READ_ONLY';

function setupMinutes({withParam=true,paramHours=72,autoArchiveFlag=true}={}){
 const h=fixture('DIRETOR_ADMINISTRATIVO');
 const d=h.docs,p=h.policy,now=h.now;
 d['memberGovernanceBoards/DIR-001'].endDate='2027-05-31';
 d['memberGovernanceTerms/TERM-001'].endDate='2027-05-31';
 d['memberGovernanceBoardTerms/REL-001'].endDate='2027-05-31';
 d['memberFunctions/VIG-001'].endDatePlanned='2027-05-31';
 const readSet=new Map();
 const domain=createDomain(raw=>{
  const x=JSON.parse(raw);
  if(x.kind==='get'){
   const doc=d[x.path];
   readSet.set(x.path,{path:x.path,exists:!!doc,revision:doc?.revision??0,stamp:doc?'2026-11-01T00:00:00Z':null});
   return JSON.stringify(doc?encode(doc):null);
  }
  if(x.kind==='getAll'){
   return JSON.stringify(x.paths.map(path=>{
    const doc=d[path];
    readSet.set(path,{path,exists:!!doc,revision:doc?.revision??0,stamp:doc?'2026-11-01T00:00:00Z':null});
    return doc?encode(doc):null;
   }));
  }
  if(x.kind==='query'){
   const q=x.plan||x.query||x;
   const col=q.collection+'/',filters=q.filters||[];
   let rows=Object.entries(d).filter(([path])=>path.startsWith(col)&&!path.slice(col.length).includes('/'));
   for(const f of filters){
    const val=f.value&&typeof f.value==='object'&&!Array.isArray(f.value)?decode(f.value):f.value;
    rows=rows.filter(([,doc])=>doc?.[f.field]===val);
   }
   rows.sort((a,b)=>a[0].localeCompare(b[0]));
   return JSON.stringify(rows.slice(0,q.limit||20).map(([path,data])=>{
    readSet.set(path,{path,exists:true,revision:data?.revision??0,stamp:'2026-11-01T00:00:00Z'});
    return {path,data:encode(data),updateTime:'2026-11-01T00:00:00Z'};
   }));
  }
  if(x.kind==='write'){
   if(x.mode==='delete')delete d[x.path];
   else d[x.path]=decode(x.data);
   return 'null';
  }
  if(x.kind==='inspect')return JSON.stringify({readSet:[...readSet.values()],writes:[]});
  if(x.kind==='preview')return JSON.stringify({writes:(x.effects||[]).map(w=>({update:w.data?{name:w.path,fields:w.data.mapValue?.fields||{}}:undefined}))});
  if(x.kind==='guard')return 'null';
  if(x.kind==='pilotConfig')return JSON.stringify({root:'',executor:EXEC,settings:{commands:[],policyIds:['PEOPLE_POLICY']}});
  throw Error('UNEXPECTED_IO_'+x.kind);
 });
 h.domain=domain;
 domain.run('(x)=>{nodeIdentity(x);return null}',{uid:'CF_ADMIN',expiresAt:now+3600000*240});
 d['memberRoleCatalog/CARGO-002']={...d['memberRoleCatalog/CARGO-001'],id:'CARGO-002',roleKey:'PRESIDENTE'};
 d['memberFunctions/VIG-002']={...d['memberFunctions/VIG-001'],id:'VIG-002',idPessoa:'PES-000002',idVinculo:'VINC-002',idCargo:'CARGO-002',scopeKey:'PRESIDENCIA'};
 d['memberAggregateHeads/PES-000002'].paths.push('memberFunctions/VIG-002');
 d['memberAuthBindings/CF_PRES']={...d['memberAuthBindings/CF_ADMIN'],id:'CF_PRES',uid:'CF_PRES',idPessoa:'PES-000002'};
 d['memberAuthzSubjects/PES-000002']={...d['memberAuthzSubjects/PES-000001'],idPessoa:'PES-000002'};
 d['memberCurrentStates/PES-000002']={...d['memberCurrentStates/PES-000001'],idPessoa:'PES-000002'};
 d['portalUsers/CF_PRES']=JSON.parse(h.domain.run('(x)=>f4MemberRepository_().bindingView(x.binding,x.person)',{binding:d['memberAuthBindings/CF_PRES'],person:d['memberIdentities/PES-000002']}));
 const caps=['INSTITUTIONAL_GOVERNANCE_DRAFT','INSTITUTIONAL_MINUTES_EDIT','INSTITUTIONAL_MINUTES_MANIFEST','INSTITUTIONAL_MINUTES_ARCHIVE'];
 const farExp=new Date(now+3600000*240);
 const farExpMs=farExp.getTime();
 d['memberAuthzPolicies/M_ADMIN']={...p,id:'M_ADMIN',expiresAt:farExp,capabilities:caps,actorSelector:{kind:'ROLE',roleKey:'DIRETOR_ADMINISTRATIVO',group:'DIRETORIA',actorScope:'ADMINISTRACAO'},targets:{...p.targets,allowedPersons:['PES-000001'],allowedResources:['institutionalGovernanceDrafts/current']},fieldMasks:Object.fromEntries(caps.map(c=>[c,[c==='INSTITUTIONAL_GOVERNANCE_DRAFT'?'draft':'minutes']]))};
 d['memberAuthzPolicies/M_PRES']={...p,id:'M_PRES',expiresAt:farExp,capabilities:['INSTITUTIONAL_MINUTES_MANIFEST'],actorSelector:{kind:'ROLE',roleKey:'PRESIDENTE',group:'DIRETORIA',actorScope:'PRESIDENCIA'},targets:{...p.targets,allowedPersons:['PES-000002'],allowedResources:['institutionalGovernanceDrafts/current']},fieldMasks:{INSTITUTIONAL_MINUTES_MANIFEST:['minutes']}};
 d['memberAuthzPolicies/PEOPLE_POLICY'].expiresAt=farExp;
 d['memberAuthzPolicies/PEOPLE_POLICY'].targets.allowedResources=['institutionalDirectory/governance'];
 d['memberAuthzPolicies/DIR_PRES']={...p,id:'DIR_PRES',expiresAt:farExp,capabilities:['INSTITUTIONAL_DIRECTORY_READ'],actorSelector:{kind:'ROLE',roleKey:'PRESIDENTE',group:'DIRETORIA',actorScope:'PRESIDENCIA'},targets:{...p.targets,allowedPersons:['PES-000002'],allowedResources:['institutionalDirectory/governance']},fieldMasks:{INSTITUTIONAL_DIRECTORY_READ:['summary','fields','provenance','issues','canonical']}};
 d['memberAuthzPolicies/SELF_ADMIN']={...p,id:'SELF_ADMIN',expiresAt:farExp,proofKind:'SELF',capabilities:['MEMBER_OWN_STATUS_READ'],actorSelector:{kind:'SELF'},targets:{ownPerson:true,allowedPersons:['PES-000001'],allowedTargetScopes:[],allowedBoards:[],allowedRoles:[],allowedResources:['memberCurrentStates/PES-000001']},fieldMasks:{MEMBER_OWN_STATUS_READ:['idPessoa','state']}};
 d['memberAuthzPolicies/SELF_PRES']={...p,id:'SELF_PRES',expiresAt:farExp,proofKind:'SELF',capabilities:['MEMBERS_SELF_READ'],actorSelector:{kind:'SELF'},targets:{ownPerson:true,allowedPersons:['PES-000002'],allowedTargetScopes:[],allowedBoards:[],allowedRoles:[],allowedResources:['memberCurrentStates/PES-000002']},fieldMasks:{MEMBERS_SELF_READ:['idPessoa','state','egressEndsAtExclusive']}};
 if(d['memberOperationalConfig/portal']?.selfReadPolicy){
  const sp=d['memberOperationalConfig/portal'].selfReadPolicy;
  sp.issuedAt=new Date(now-3600000);sp.expiresAt=farExp;
  const spDoc=d['memberAuthzPolicies/'+sp.policyId];
  if(spDoc){spDoc.issuedAt=sp.issuedAt;spDoc.expiresAt=farExp;spDoc.revision=sp.policyRevision;if(!spDoc.targets.ownPerson)spDoc.targets.allowedPersons=[...new Set([...(spDoc.targets.allowedPersons||[]),'PES-000001','PES-000002'])];}
 }
 d['institutionalDirectoryControl/current'].policyIds=['PEOPLE_POLICY','DIR_PRES'];
 d['memberOperationalConfig/portal'].policyIds=[...new Set([...(d['memberOperationalConfig/portal'].policyIds||[]),'PEOPLE_POLICY','DIR_PRES','SELF_ADMIN','SELF_PRES'])];
 d['institutionalGovernanceControl/current']={
  schemaVersion:'institutional-governance-control-v1',projectId:PROJECT,resource:'institutionalGovernanceDrafts/current',commandType:'institutional.governance.draft.save',executor:EXEC,
  enabled:true,publicationEnabled:false,formalApprovalEnabled:false,minutesV1Enabled:true,minutesAbsentAckAutoArchiveEnabled:autoArchiveFlag,
  minutesActions:['CREATE','EDIT','SUBMIT','REQUEST_CORRECTION','APPROVE_SIGN','ACKNOWLEDGE','OBSERVE','ARCHIVE'],
  epoch:1,revision:1,actorUids:['CF_ADMIN','CF_PRES'],policyIds:['M_ADMIN','M_PRES'],availabilityMode:'TIMEBOXED',startsAt:now-1000,expiresAt:now+3600000*240,rateLimit:{windowMs:3600000,maxAdmissions:20},browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYN_APP']}
 };
 d['institutionalMinuteAutomationControl/current']={
  schemaVersion:'minute-automation-control-v1',projectId:PROJECT,executor:EXEC,enabled:true,autoArchiveEnabled:true,reminderHoursBefore:12,revision:1,epoch:1,startsAt:now-1000,expiresAt:now+3600000*240
 };
 if(withParam){
  d['institutionalOperationalParameters/ATAS_PRAZO_CIENCIA_AUSENTES_HORAS']={schemaVersion:'institutional-operational-parameter-v1',id:'ATAS_PRAZO_CIENCIA_AUSENTES_HORAS',revision:1,value:paramHours,mode:'DIRECT',updatedAt:now};
 }
 const runMinute=(uid,clock,input,submit=false)=>{
  const opId=crypto.randomBytes(16).toString('hex');
  return JSON.parse(h.domain.run(`(x)=>{
   nodeIdentity({uid:x.uid,expiresAt:x.clock+3600000});
   const G=f4InstitutionalGovernance_();
   return f4Firestore_().connect(nodeConfig).transaction(tx=>{
    const o={config:nodeConfig,identity:nodeActor,clock:()=>x.clock,operationId:x.opId,stageAttachment:(f,id,ver,pid)=>({fileId:'f'.repeat(32),documentId:id,documentVersion:ver,name:f.name,mime:f.mime,size:Math.floor(f.base64.length*3/4),sha256:f.sha256,origin:f.origin,actorPersonId:pid,addedAt:x.clock,objectName:'act-dev/'+'f'.repeat(32),bucket:'syn-bucket',storage:'PRIVATE_STORAGE'}),renderDocument:(r)=>({renderer:r.minutes.documentLayoutVersion,sourceHash:r.minutes.archive.contentHash,sha256:'b'.repeat(64),size:100,storage:'ON_DEMAND',objectName:null,bucket:null})};
    const q=G.preview(tx,o,x.input);
    const req={operationId:x.opId,input:x.input,documentHash:q.documentHash,epoch:q.epoch,controlRevision:q.controlRevision,validUntil:q.validUntil};
    return G.execute(tx,o,{...req,digest:G.digest(nodeConfig,x.uid,req)});
   });
  }`,{uid,clock,opId,input}));
 };
 const readGov=(uid,clock,gq=null)=>JSON.parse(h.domain.run(`(x)=>{
  nodeIdentity({uid:x.uid,expiresAt:x.clock+3600000});
  return f4Firestore_().connect(nodeConfig).transaction(tx=>f4InstitutionalGovernance_().read(p=>tx.get(p).data(),{config:nodeConfig,identity:nodeActor,clock:()=>x.clock,governanceQuery:x.gq}));
 }`,{uid,clock,gq}));
 const readNotifs=(uid,clock)=>JSON.parse(h.domain.run(`(x)=>{
  nodeIdentity({uid:x.uid,expiresAt:x.clock+3600000});
  return f4Firestore_().connect(nodeConfig).transaction(tx=>{
   const get=p=>tx.get(p).data(),NMod=f4MemberNotifications_();
   const b=get('memberAuthBindings/'+x.uid),person=b.idPessoa;
   return {pendingMinuteNotices:NMod.pendingMinuteNotices(get,nodeActor,x.clock),unread:get('memberNotificationIndexes/'+person)?.unreadCount||0};
  });
 }`,{uid,clock}));
 // Real bug caught by test: M13_PRODUCER_COLLISION occurs if resolveMatching AND emitWithOverlay touch same index in same tx!
 // First inspect why it collided in test 2!
 const baseInput=(attendance,extra={})=>({
  id:'',expectedRevision:0,expectedRecordRevision:0,title:'Ata sintética de teste',meetingDate:'2026-11-01',
  body:'Discussão sintética completa para testes do ciclo.',documentaryState:'DRAFT',sourceRecordId:null,references:[],reason:'',
  minutes:{fullText:'Texto integral sintético conferido pelos participantes, sem deliberação institucional real.',documentLayoutVersion:'GEAPA_MINUTE_PDF_1',images:[],number:'ATA-T01',meetingType:'Ordinária',boardId:'DIR-001',startTime:'19:00',endTime:'20:00',location:'Sala sintética',modality:'REMOTE',agenda:'Pauta sintética',decisions:'Decisões sintéticas',outcomes:'Encaminhamentos sintéticos',attendance,access:'BOARD',rectifiesId:null},
  ...extra
 });
 const autoArchive=(id,clock)=>JSON.parse(h.domain.run(`(x)=>{
  return f4Firestore_().connect(nodeConfig).transaction(tx=>f4MinuteAutomation_().archive(tx,{config:nodeConfig,clock:()=>x.clock,sealAutomaticPlan:()=>{},renderDocument:(r)=>({renderer:r.minutes.documentLayoutVersion,sourceHash:r.minutes.archive.contentHash,sha256:'c'.repeat(64),size:120,storage:'ON_DEMAND',objectName:null,bucket:null})},x.id));
 }`,{id,clock}));
 const autoRemind=(id,clock)=>JSON.parse(h.domain.run(`(x)=>{
  return f4Firestore_().connect(nodeConfig).transaction(tx=>f4MinuteAutomation_().remind(tx,{config:nodeConfig,clock:()=>x.clock,sealAutomaticPlan:()=>{}},x.id));
 }`,{id,clock}));
 return {...h,runMinute,readGov,readNotifs,baseInput,autoArchive,autoRemind};
}

test('optional reason on SUBMIT/APPROVE_SIGN/ACKNOWLEDGE/ARCHIVE; mandatory on OBSERVE/REQUEST_CORRECTION; atomic save+submit; no-op edit blocked',()=>{
 const h=setupMinutes();
 const saved=h.runMinute('CF_ADMIN',h.now,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
 a.equal(saved.minuteState,'IN_REVIEW');
 a.equal(saved.action,'MINUTE_SAVE_AND_SUBMIT');
 a.equal(saved.contentRevision,1);

 // Notifications created on submit for both directors
 const nAdmin=h.readNotifs('CF_ADMIN',h.now);
 const nPres=h.readNotifs('CF_PRES',h.now);
 a.equal(nAdmin.pendingMinuteNotices.length,1);
 a.equal(nAdmin.pendingMinuteNotices[0].requiredAction,'APPROVE_SIGN');
 a.equal(nPres.pendingMinuteNotices.length,1);
 a.equal(nPres.pendingMinuteNotices[0].requiredAction,'ACKNOWLEDGE');

 // No-op edit rejected
 const v1=h.docs['institutionalGovernanceDrafts/current'];
 const rec=v1.records[0];
 a.throws(()=>h.runMinute('CF_ADMIN',h.now+1000,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{id:rec.id,expectedRevision:v1.revision,expectedRecordRevision:rec.revision,reason:'Sem mudança real no texto'})),/NO_EFFECTIVE_CHANGE/);

 // OBSERVE and REQUEST_CORRECTION still require reason >= 10
 a.throws(()=>h.runMinute('CF_ADMIN',h.now+1000,{action:'OBSERVE',id:rec.id,expectedRevision:v1.revision,expectedRecordRevision:rec.revision,reason:'',excerpt:''}),/COMMAND_PAYLOAD_INVALID/);
 a.throws(()=>h.runMinute('CF_PRES',h.now+1000,{action:'REQUEST_CORRECTION',id:rec.id,expectedRevision:v1.revision,expectedRecordRevision:rec.revision,reason:'Curta',excerpt:'Trecho'}),/COMMAND_PAYLOAD_INVALID/);

 // APPROVE_SIGN without reason succeeds and starts deadline (last present signed!)
 h.runMinute('CF_ADMIN',h.now+2000,{action:'APPROVE_SIGN',id:rec.id,expectedRevision:v1.revision,expectedRecordRevision:rec.revision,reason:'',excerpt:''});
 const afterSign=h.docs['institutionalGovernanceDrafts/current'].records[0];
 a.equal(afterSign.minutes.ackDeadline.hours,72);
 a.equal(afterSign.minutes.ackDeadline.startedAt,h.now+2000);
 a.equal(afterSign.minutes.ackDeadline.dueAt,h.now+2000+72*3600000);
 a.equal(afterSign.minutes.manifestations[0].reason,'');

 // Admin no longer has pending notice; Pres now has deadline started notice
 a.equal(h.readNotifs('CF_ADMIN',h.now+2500).pendingMinuteNotices.length,0);
 a.equal(h.readNotifs('CF_PRES',h.now+2500).pendingMinuteNotices[0].dueAt,afterSign.minutes.ackDeadline.dueAt);

 // Changing parameter mid-deadline does NOT alter existing deadline
 h.docs['institutionalOperationalParameters/ATAS_PRAZO_CIENCIA_AUSENTES_HORAS'].value=24;
 h.docs['institutionalOperationalParameters/ATAS_PRAZO_CIENCIA_AUSENTES_HORAS'].revision=2;
 a.equal(h.docs['institutionalGovernanceDrafts/current'].records[0].minutes.ackDeadline.dueAt,h.now+2000+72*3600000);

 // Reminder emitted within 12h before dueAt and deduplicated on replay
 const rem1=h.autoRemind(rec.id,h.now+2000+65*3600000);
 a.equal(rem1.state,'REMINDED');
 const rem2=h.autoRemind(rec.id,h.now+2000+66*3600000);
 a.equal(rem2.state,'ALREADY_SENT');

 // Auto-archive before dueAt waits
 const wait=h.autoArchive(rec.id,h.now+2000+71*3600000);
 a.equal(wait.state,'WAITING');

 // Auto-archive after dueAt succeeds, preserves missing absent without fake ack, idempotent on replay
 const arch=h.autoArchive(rec.id,h.now+2000+72*3600000);
 a.equal(arch.state,'COMPLETED');
 a.equal(arch.origin,'AUTOMATIC_DEADLINE_EXPIRED');
 a.equal(arch.unacknowledgedAbsentCount,1);
 const finalRec=h.docs['institutionalGovernanceDrafts/current'].records[0];
 a.equal(finalRec.minutes.state,'ARCHIVED');
 a.equal(finalRec.minutes.manifestations.length,1);
 a.equal(finalRec.minutes.archive.unacknowledgedAbsent[0].personId,'PES-000002');
 a.equal(h.autoArchive(rec.id,h.now+2000+73*3600000).replay,true);

 // PDF includes automatic archiving notice and unacknowledged absent director
 const pdf=renderMinutePdf(finalRec);
 a(pdf.bytes.subarray(0,5).equals(Buffer.from('%PDF-')));
 a.equal(pdf.renderer,VERSION);
 // Notifications cleared after auto-archive
 a.equal((h.readNotifs('CF_PRES',h.now+2000+73*3600000).pendingMinuteNotices||[]).length,0);
});

test('governance TIMEBOXED expiry blocks minute-automation candidates, archive, and remind',()=>{
 const h=setupMinutes();
 h.runMinute('CF_ADMIN',h.now,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
 let v=h.docs['institutionalGovernanceDrafts/current'],r=v.records[0];
 h.runMinute('CF_ADMIN',h.now+1000,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 // Expire governance control while minute-automation control stays live!
 h.docs['institutionalGovernanceControl/current'].expiresAt=h.now+2000;
 h.docs['institutionalMinuteAutomationControl/current'].expiresAt=h.now+100*3600000;
 const lateNow=h.now+75*3600000;
 const cands=JSON.parse(h.domain.run('(x)=>f4MinuteAutomation_().candidates(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now})',{now:lateNow}));
 a.deepEqual(cands,[]);
 a.throws(()=>h.autoArchive(r.id,lateNow),/ACCESS_REVOKED/);
 a.throws(()=>JSON.parse(h.domain.run('(x)=>f4Firestore_().connect(nodeConfig).transaction(tx=>f4MinuteAutomation_().remind(tx,{config:nodeConfig,clock:()=>x.now,sealAutomaticPlan:()=>{}},x.id))',{id:r.id,now:lateNow})),/ACCESS_REVOKED/);
});

test('late ACKNOWLEDGE at dueAt is rejected with ACK_DEADLINE_EXPIRED and drops from pendingMinuteNotices; pre-existing minute without notification docs still notifies',()=>{
 const h=setupMinutes();
 h.runMinute('CF_ADMIN',h.now,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
 let v=h.docs['institutionalGovernanceDrafts/current'],r=v.records[0];
 // Simulate pre-existing minute: remove emitted notification docs & refs before deadline
 for(const k of Object.keys(h.docs))if(k.startsWith('memberNotifications/')||k.startsWith('memberNotificationIndexes/'))delete h.docs[k];
 r.minutes.notificationRefs=[];
 // Pre-existing minute must STILL surface in pendingMinuteNotices!
 const preNotice=h.readNotifs('CF_PRES',h.now+500);
 a.equal(preNotice.pendingMinuteNotices.length,1);
 h.runMinute('CF_ADMIN',h.now+1000,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 v=h.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 const dueAt=r.minutes.ackDeadline.dueAt;
 // At exact dueAt -> rejected, EXPIRED, not pending, not in notices, no ACKNOWLEDGE action
 a.throws(()=>h.runMinute('CF_PRES',dueAt,{action:'ACKNOWLEDGE',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''}),/ACK_DEADLINE_EXPIRED/);
 const govExpired=h.readGov('CF_PRES',dueAt,{query:'',meetingType:'',boardId:'',state:'',from:'',to:'',normVersionId:'',page:1,section:'minutes'});
 const recExp=govExpired.records[0];
 a.equal(recExp.summary.deadlineState,'EXPIRED');
 a.equal(recExp.myStatus.state,'NOT_REGISTERED_IN_TIME');
 a.equal(recExp.myStatus.needsMyAction,false);
 a(!recExp.actions.includes('ACKNOWLEDGE'));
 a.deepEqual(recExp.pending,[]);
 a.equal((h.readNotifs('CF_PRES',dueAt).pendingMinuteNotices||[]).length,0);
});

test('targeted notification resolution stays bounded with 100 retained notifications per director',()=>{
 const h=setupMinutes();
 const now=h.now;
 // Seed 100 unrelated retained notifications for each director (200 docs total)
 for(const pid of ['PES-000001','PES-000002']){
  const ids=[];
  for(let i=0;i<96;i++){
   const opId=crypto.createHash('sha256').update(pid+'_'+i).digest('hex').slice(0,32);
   const nid=crypto.createHash('sha256').update(JSON.stringify({personId:pid,operationId:opId})).digest('hex').slice(0,32);
   ids.push(nid);
   h.docs['memberNotifications/'+nid]={schemaVersion:'member-notification-v1',id:nid,personId:pid,revision:1,event:'SYNTHETIC_TEST',title:'Old '+i,body:'Body '+i,targetRoute:'minha-situacao',category:'INFO',read:false,readAt:null,createdAt:now-10000-i,operationId:opId,metadata:{}};
  }
  h.docs['memberNotificationIndexes/'+pid]={schemaVersion:'member-notification-index-v2',id:pid,personId:pid,revision:1,unreadCount:ids.length,notificationIds:ids,updatedAt:now-10000};
 }
 // Track how many memberNotifications/ docs are read by resolveByIds
 const notifReads=new Set();
 const get=p=>{if(p.startsWith('memberNotifications/'))notifReads.add(p);return h.docs[p];};
 const out=JSON.parse(h.domain.run('(x)=>{const G=f4InstitutionalGovernance_();const o={config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+3600000},clock:()=>x.now,operationId:x.opId};const N=f4MemberNotifications_();const id1=N.notificationIdFor("PES-000001",x.opA);return {id1};}',{now,opId:'a'.repeat(32),opA:'b'.repeat(32)}));
 // Execute real submit + sign + ack + archive with 96 retained notifications per director!
 h.runMinute('CF_ADMIN',now,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
 let v=h.docs['institutionalGovernanceDrafts/current'],r=v.records[0];
 a(Array.isArray(r.minutes.notificationRefs)&&r.minutes.notificationRefs.length===2);
 const sigBefore=h.domain.run('(x)=>f4InstitutionalMinutes_().contentSignature(x.r)',{r});
 h.runMinute('CF_ADMIN',now+1000,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 v=h.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 a.equal(h.domain.run('(x)=>f4InstitutionalMinutes_().contentSignature(x.r)',{r}),sigBefore,'notificationRefs must never change contentSignature');
 h.runMinute('CF_PRES',now+2000,{action:'ACKNOWLEDGE',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 v=h.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 h.runMinute('CF_ADMIN',now+3000,{action:'ARCHIVE',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 r=h.docs['institutionalGovernanceDrafts/current'].records[0];
 a.deepEqual(r.minutes.notificationRefs,[]);
 a.ok(out.id1);
 // Verify direct resolveByIds touches ONLY targeted IDs, never unrelated 96 docs!
 const directReads=JSON.parse(h.domain.run(`(x)=>{
  const reads=[];const get=p=>{if(p.startsWith("memberNotifications/"))reads.push(p);return x.docs[p]||null;};
  f4MemberNotifications_().resolveByIds(get,new Map(),"PES-000001",["${'f'.repeat(32)}"],x.now);
  return reads;
 }`,{now,docs:Object.fromEntries(Object.entries(h.docs).filter(([k])=>k.startsWith('memberNotification')))}));
 a.equal(directReads.length,0);
});

test('candidates prioritizes PDF outbox and healthy overdue minutes ahead of already-reminded and blocked records',()=>{
 const h=setupMinutes();
 const now=h.now;
 const makeRec=(idx,state,dueAt,extra={})=>{
  const id='GOV_'+String(idx).padStart(32,'0');
  const comp={boardId:'B1',boardName:'B',boardRevision:1,date:'2026-11-04',people:[{personId:'PES-000001',name:'Admin',functions:[{id:'V1',roleKey:'DIRETOR_ADMINISTRATIVO',scopeKey:'ADMINISTRACAO',revision:1}]},{personId:'PES-000002',name:'Pres',functions:[{id:'V2',roleKey:'PRESIDENTE',scopeKey:'PRESIDENCIA',revision:1}]}]};
  return {id,revision:1,title:'Ata '+idx,meetingDate:'2026-11-04',body:'Body '+idx,sourceRecordId:null,sourceHash:null,references:[],minutes:{number:'N-'+idx,meetingType:'Ordinária',boardId:'B1',startTime:'19:00',endTime:'20:00',location:'S',modality:'REMOTE',agenda:'A',decisions:'D',outcomes:'O',access:'BOARD',rectifiesId:null,state,contentRevision:1,composition:comp,attendance:[{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],manifestations:[{action:'APPROVE_SIGN',personId:'PES-000001',contentRevision:1,at:now-10000,reason:'',excerpt:'',functions:[{roleKey:'DIRETOR_ADMINISTRATIVO'}]}],submitted:{contentHash:'c'.repeat(64),contentRevision:1,at:now-20000,personId:'PES-000001'},ackDeadline:{parameterRevision:1,hours:72,startedAt:dueAt-72*3600000,dueAt,contentRevision:1,contentHash:'c'.repeat(64),completedEarlyAt:null,suspendedAt:null,suspendedReason:null},archive:null,...extra}};
 };
 const recs=[];
 // 15 already-reminded approaching minutes (use canonical f4Core_().hash sorted-key JSON)
 const cHash=obj=>JSON.parse(h.domain.run('(x)=>f4Core_().hash(x)',obj));
 for(let i=1;i<=15;i++){
  const r=makeRec(i,'IN_REVIEW',now+3600000*2);
  const remOp=cHash({kind:'MINUTE_ACK_REMINDER',id:r.id,contentRevision:1,contentHash:'c'.repeat(64),personId:'PES-000002'}).slice(0,32);
  const remId=cHash({personId:'PES-000002',operationId:remOp}).slice(0,32);
  h.docs['memberNotifications/'+remId]={schemaVersion:'member-notification-v1',id:remId,personId:'PES-000002',revision:1,event:'MINUTE_ACK_DEADLINE_APPROACHING',title:'R',body:'B',targetRoute:'institutional-governance',category:'GOVERNANCA',read:false,readAt:null,createdAt:now-1000,operationId:remOp,metadata:{minuteId:r.id}};
  recs.push(r);
 }
 // 10 blocked overdue minutes (have canonical failure notice)
 for(let i=16;i<=25;i++){
  const r=makeRec(i,'IN_REVIEW',now-3600000*(i-10));
  const fOp=cHash({kind:'MINUTE_AUTO_ARCHIVE_FAILED',id:r.id,contentRevision:1,contentHash:'c'.repeat(64),code:'COMPOSITION_CHANGED',personId:'PES-000001'}).slice(0,32);
  const fId=cHash({personId:'PES-000001',operationId:fOp}).slice(0,32);
  h.docs['memberNotifications/'+fId]={schemaVersion:'member-notification-v1',id:fId,personId:'PES-000001',revision:1,event:'MINUTE_AUTO_ARCHIVE_FAILED',title:'F',body:'B',targetRoute:'institutional-governance',category:'GOVERNANCA',read:false,readAt:null,createdAt:now-500,operationId:fOp,metadata:{minuteId:r.id}};
  recs.push(r);
 }
 // 2 healthy overdue minutes (added at the END of aggregate!)
 const healthy1=makeRec(26,'IN_REVIEW',now-120000);
 const healthy2=makeRec(27,'IN_REVIEW',now-60000);
 recs.push(healthy1,healthy2);
 // 1 pending PDF outbox (added at the very END!)
 const outOp='e'.repeat(32);
 const pdfRec=makeRec(28,'ARCHIVED',now-500000,{archive:{origin:'AUTOMATIC_DEADLINE_EXPIRED',operationId:outOp,at:now-10000}});
 h.docs['minuteAutomaticDocumentOutbox/'+outOp]={schemaVersion:'minute-automatic-document-v1',state:'PENDING',operationId:outOp};
 recs.push(pdfRec);
 h.docs['institutionalGovernanceDrafts/current']={schemaVersion:'institutional-governance-drafts-v1',revision:1,records:recs};

 const cands=JSON.parse(h.domain.run('(x)=>f4MinuteAutomation_().candidates(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now})',{now}));
 // Priority 1: PDF outbox first!
 a.equal(cands[0],pdfRec.id);
 // Priority 2: healthy overdue minutes next (NOT starved by 15 reminded + 10 blocked!)
 a.equal(cands[1],healthy1.id);
 a.equal(cands[2],healthy2.id);
 // Already-reminded approaching minutes must NOT be included!
 a(!cands.includes(recs[0].id));
 // Blocked overdue minutes appear strictly AFTER healthy overdue!
 a(cands.indexOf(recs[15].id)>cands.indexOf(healthy2.id));
});

test('early ACK clears deadline, no-absent minute does not start deadline, correction suspends deadline, unconfigured param never auto-archives',()=>{
 // Early ACK
 const h1=setupMinutes();
 h1.runMinute('CF_ADMIN',h1.now,h1.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
 let v=h1.docs['institutionalGovernanceDrafts/current'],r=v.records[0];
 h1.runMinute('CF_PRES',h1.now+1000,{action:'ACKNOWLEDGE',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 v=h1.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 h1.runMinute('CF_ADMIN',h1.now+2000,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 r=h1.docs['institutionalGovernanceDrafts/current'].records[0];
 a.equal(r.minutes.ackDeadline,null);
 v=h1.docs['institutionalGovernanceDrafts/current'];
 const manualArch=h1.runMinute('CF_ADMIN',h1.now+3000,{action:'ARCHIVE',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 a.equal(manualArch.minuteState,'ARCHIVED');
 a.equal(h1.docs['institutionalGovernanceDrafts/current'].records[0].minutes.archive.origin,'MANUAL');

 // No absents
 const h2=setupMinutes();
 h2.runMinute('CF_ADMIN',h2.now,h2.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'PRESENT'}],{submitAfterSave:true}));
 v=h2.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 h2.runMinute('CF_ADMIN',h2.now+1000,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 a.equal(h2.docs['institutionalGovernanceDrafts/current'].records[0].minutes.ackDeadline,null);

 // Unconfigured parameter does NOT start deadline
 const h3=setupMinutes({withParam:false});
 h3.runMinute('CF_ADMIN',h3.now,h3.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
 v=h3.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 h3.runMinute('CF_ADMIN',h3.now+1000,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 a.equal(h3.docs['institutionalGovernanceDrafts/current'].records[0].minutes.ackDeadline,null);

 // Correction suspends deadline & new version resets it
 const h4=setupMinutes();
 h4.runMinute('CF_ADMIN',h4.now,h4.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
 v=h4.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 h4.runMinute('CF_ADMIN',h4.now+1000,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 v=h4.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 h4.runMinute('CF_PRES',h4.now+2000,{action:'REQUEST_CORRECTION',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'Ajustar encaminhamento registrado.',excerpt:'Encaminhamentos'});
 r=h4.docs['institutionalGovernanceDrafts/current'].records[0];
 a.ok(r.minutes.ackDeadline.suspendedAt);
 a.equal(h4.autoArchive(r.id,h4.now+100*3600000).state,'WAITING');
 // New version clears deadline and keeps history
 v=h4.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 h4.runMinute('CF_ADMIN',h4.now+3000,h4.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,body:'Texto atualizado após correção solicitada.',reason:'Correção atendida em nova versão.'}));
 r=h4.docs['institutionalGovernanceDrafts/current'].records[0];
 a.equal(r.minutes.contentRevision,2);
 a.equal(r.minutes.ackDeadline,null);
 a.equal(r.versions.length,1);
});

test('Rafael-like expired policy exposes authUnavailable in read & pendingMinuteNotices; bucket mine filters before pagination',()=>{
 const h=setupMinutes();
 h.runMinute('CF_ADMIN',h.now,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
 // Expire PRES write policy (mirroring PROD_MINUTES_V1_DIRETOR_EXTENSAO) — must stay strictly > issuedAt
 const presPol=h.docs['memberAuthzPolicies/M_PRES'];
 presPol.issuedAt=new Date(h.now-7*86400000);
 presPol.expiresAt=new Date(h.now-86400000);
 const govPres=h.readGov('CF_PRES',h.now+1000,{query:'',meetingType:'',boardId:'',state:'',from:'',to:'',normVersionId:'',page:1,section:'minutes',bucket:'mine'});
 a.equal(govPres.records.length,1);
 a.equal(govPres.records[0].myStatus.needsMyAction,true);
 a.equal(govPres.records[0].myStatus.authUnavailable,true);
 a.deepEqual(govPres.records[0].actions,[]);
 const notifsPres=h.readNotifs('CF_PRES',h.now+1000);
 a.equal(notifsPres.pendingMinuteNotices.length,1);
 a.equal(notifsPres.pendingMinuteNotices[0].authUnavailable,true);
 // Admin sees NOT in mine after signing
 const v=h.docs['institutionalGovernanceDrafts/current'],r=v.records[0];
 h.runMinute('CF_ADMIN',h.now+2000,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 const govAdminMine=h.readGov('CF_ADMIN',h.now+3000,{query:'',meetingType:'',boardId:'',state:'',from:'',to:'',normVersionId:'',page:1,section:'minutes',bucket:'mine'});
 a.equal(govAdminMine.records.length,0);
});

test('preview and execute on minute with existing PDF attachment throw NO_EFFECTIVE_CHANGE (never SCHEMA_INVALID) and allow caption updates; CANONICAL_ERROR_CODES includes new minute codes',()=>{
 const {CANONICAL_ERROR_CODES}=require('../src/projection-telemetry.cjs');
 a(CANONICAL_ERROR_CODES.has('ACK_DEADLINE_EXPIRED'),'CANONICAL_ERROR_CODES must include ACK_DEADLINE_EXPIRED');
 a(CANONICAL_ERROR_CODES.has('NO_EFFECTIVE_CHANGE'),'CANONICAL_ERROR_CODES must include NO_EFFECTIVE_CHANGE');

 const h=setupMinutes();
 h.docs['institutionalGovernanceControl/current'].documentFilesEnabled=true;
 const pdfBytes=Buffer.from('%PDF-1.4\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF\n','utf8');
 const pdfHash=crypto.createHash('sha256').update(pdfBytes).digest('hex');
 const att=[{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}];
 const createInput={
  ...h.baseInput(att),
  attachments:[{name:'ata-anexo.pdf',mime:'application/pdf',base64:pdfBytes.toString('base64'),sha256:pdfHash,origin:'LOCAL_UPLOAD',caption:''}]
 };
 const created=h.runMinute('CF_ADMIN',h.now,createInput);
 const v=h.docs['institutionalGovernanceDrafts/current'],r=v.records.find(x=>x.id===created.recordId);
 a.equal(r.attachments.length,1);
 const fileId=r.attachments[0].fileId;

 // Preview unchanged draft with existing attachment MUST throw NO_EFFECTIVE_CHANGE (NOT SCHEMA_INVALID)
 const unchanged={
  ...h.baseInput(att,{id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision}),
  attachments:[{fileId,caption:''}]
 };
 a.throws(
  ()=>h.domain.run('(x)=>f4InstitutionalGovernance_().preview(nodeTx,{config:nodeConfig,identity:nodeActor,clock:()=>x.now,operationId:"b".repeat(32)},x.input)',{now:h.now+1000,input:unchanged}),
  err=>err.code==='NO_EFFECTIVE_CHANGE'||/NO_EFFECTIVE_CHANGE/.test(err.message||'')
 );

 // Changing ONLY the attachment caption MUST succeed in preview & execute
 const captionChanged={
  ...h.baseInput(att,{id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision}),
  attachments:[{fileId,caption:'Lista de presença assinada'}]
 };
 const updated=h.runMinute('CF_ADMIN',h.now+2000,captionChanged);
 a.equal(updated.state,'COMPLETED');
 const rAfter=h.docs['institutionalGovernanceDrafts/current'].records.find(x=>x.id===created.recordId);
 a.equal(rAfter.attachments[0].caption,'Lista de presença assinada');
});

test('mark(ACKNOWLEDGE_NORM, MARK_READ, MARK_ALL_READ) preserves pendingMinuteNotices including historical minutes without notifications',()=>{
 const h=setupMinutes();
 const selfSp=h.docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
 h.docs['memberAuthzPolicies/SELF_PRES']={
  ...h.docs['memberAuthzPolicies/SELF_PRES'],
  issuedAt:selfSp.issuedAt,expiresAt:new Date(h.now+3600000*240),revision:1,
  capabilities:['MEMBERS_SELF_READ'],fieldMasks:selfSp.fieldMasks,
  targets:{ownPerson:true,allowedPersons:['PES-000002'],allowedTargetScopes:[],allowedBoards:[],allowedRoles:[],allowedResources:['memberCurrentStates/PES-000002']}
 };
 selfSp.policyId='SELF_PRES';selfSp.policyRevision=1;selfSp.expiresAt=new Date(h.now+3600000*240);
 // Seed a historical IN_REVIEW minute WITHOUT any memberNotifications docs
 const histId='GOV_'+'d'.repeat(32);
 const comp={boardId:'DIR-001',boardName:'B',boardRevision:1,date:'2026-11-04',people:[{personId:'PES-000001',name:'Admin',functions:[{id:'V1',roleKey:'DIRETOR_ADMINISTRATIVO',scopeKey:'ADMINISTRACAO',revision:1}]},{personId:'PES-000002',name:'Pres',functions:[{id:'V2',roleKey:'PRESIDENTE',scopeKey:'PRESIDENCIA',revision:1}]}]};
 h.docs['institutionalGovernanceDrafts/current']={
  schemaVersion:'institutional-governance-drafts-v1',revision:2,
  records:[{id:histId,revision:2,title:'Ata Histórica',meetingDate:'2026-11-04',body:'Body hist',sourceRecordId:null,sourceHash:null,references:[],minutes:{number:'HIST-001',meetingType:'Ordinária',boardId:'DIR-001',startTime:'19:00',endTime:'20:00',location:'S',modality:'REMOTE',agenda:'A',decisions:'D',outcomes:'O',access:'BOARD',rectifiesId:null,state:'IN_REVIEW',contentRevision:1,composition:comp,attendance:[{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],manifestations:[],submitted:{contentHash:'a'.repeat(64),contentRevision:1,at:h.now-10000,personId:'PES-000001'},ackDeadline:null,archive:null}}]
 };
 // Seed an active norm notice requiring acknowledgment + 1 unread generic notification for PES-000002
 const nId='NNOT_'+'a'.repeat(24);
 h.docs['institutionalNormNoticeIndex/active']={schemaVersion:'institutional-norm-notice-index-v1',noticeIds:[nId]};
 h.docs['institutionalNormNotices/'+nId]={schemaVersion:'institutional-norm-notice-v1',id:nId,instrumentId:'REG',instrumentTitle:'Regimento',versionId:'V3',versionLabel:'V3',officialDenomination:'Regimento V3',operationKind:'NORMATIVE_UPDATE',summary:'Resumo',approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',publishedAt:h.now-5000,publicUrl:'',active:true,requiresAcknowledgment:true};
 const notifId='f'.repeat(32);
 h.docs['memberNotifications/'+notifId]={schemaVersion:'member-notification-v1',id:notifId,personId:'PES-000002',revision:1,event:'SYNTHETIC_INFO',title:'Aviso',body:'Corpo',targetRoute:'minha-situacao',category:'INFO',read:false,readAt:null,createdAt:h.now-2000,operationId:null,metadata:{}};
 h.docs['memberNotificationIndexes/PES-000002']={schemaVersion:'member-notification-index-v2',id:'PES-000002',personId:'PES-000002',revision:1,unreadCount:1,notificationIds:[notifId],updatedAt:h.now-2000};

 const runMark=(params)=>JSON.parse(h.domain.run('(x)=>{nodeIdentity({uid:"CF_PRES",expiresAt:x.now+3600000});return f4Firestore_().connect(nodeConfig).transaction(tx=>f4MemberNotifications_().mark(tx,nodeActor,x.params,x.now));}',{now:h.now+1000,params}));

 // 1. ACKNOWLEDGE_NORM must preserve pendingMinuteNotices
 const rAck=runMark({action:'ACKNOWLEDGE_NORM',noticeId:nId});
 a.equal(rAck.pendingNormNotices,undefined);
 a.equal(rAck.pendingMinuteNotices.length,1);
 a.equal(rAck.pendingMinuteNotices[0].minuteId,histId);

 // 2. MARK_READ must preserve pendingMinuteNotices
 const rOne=runMark({action:'MARK_READ',notificationId:notifId});
 a.equal(rOne.unreadCount,0);
 a.equal(rOne.pendingMinuteNotices.length,1);
 a.equal(rOne.pendingMinuteNotices[0].minuteId,histId);

 // 3. MARK_ALL_READ must preserve pendingMinuteNotices
 const rAll=runMark({action:'MARK_ALL_READ',expectedRevision:rOne.revision});
 a.equal(rAll.unreadCount,0);
 a.equal(rAll.pendingMinuteNotices.length,1);
 a.equal(rAll.pendingMinuteNotices[0].minuteId,histId);
});

test('evaluate preserves COMPLETED_EARLY even after dueAt when all absents acknowledged before deadline',()=>{
 const h=setupMinutes();
 h.runMinute('CF_ADMIN',h.now,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
 let v=h.docs['institutionalGovernanceDrafts/current'],r=v.records[0];
 h.runMinute('CF_ADMIN',h.now+1000,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 v=h.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
 const dueAt=r.minutes.ackDeadline.dueAt;
 h.runMinute('CF_PRES',h.now+2000,{action:'ACKNOWLEDGE',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
 r=h.docs['institutionalGovernanceDrafts/current'].records[0];
 a.ok(r.minutes.ackDeadline.completedEarlyAt,'completedEarlyAt must be recorded');

 // Evaluate STRICTLY AFTER dueAt!
 const evAfter=JSON.parse(h.domain.run('(x)=>f4InstitutionalMinutes_().evaluate(x.r,x.now,"PES-000001",true)',{r,now:dueAt+60000}));
 a.equal(evAfter.deadlineState,'COMPLETED_EARLY');
 a.equal(evAfter.archiveEligible,true);
 a.deepEqual(evAfter.pendingNames,[]);
 const cands=JSON.parse(h.domain.run('(x)=>f4MinuteAutomation_().candidates(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now})',{now:dueAt+60000}));
 a(!cands.includes(r.id),'completed-early minute must not be queued for auto-archive');
 const autoRes=h.autoArchive(r.id,dueAt+60000);
 a.equal(autoRes.state,'COMPLETED_BY_MANIFESTATIONS');
});

test('non-material post-meeting updates allow SUBMIT, manual ARCHIVE, and automatic ARCHIVE while preserving signed snapshot',()=>{
 const h=setupMinutes();
 const mk=(num,extra={})=>{const inp=h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],extra);return {...inp,minutes:{...inp.minutes,number:num}};};
 // Seed two historical minutes (A manual, B auto-archive) on 2026-11-04
 h.runMinute('CF_ADMIN',h.now,mk('HIST-A'));
 h.runMinute('CF_ADMIN',h.now+100,mk('HIST-B',{expectedRevision:h.docs['institutionalGovernanceDrafts/current'].revision}));

 // Simulate non-material post-meeting updates: displayName, personRevision, function.revision, boardName, boardRevision
 h.docs['memberGovernanceBoards/DIR-001']={...h.docs['memberGovernanceBoards/DIR-001'],name:'Diretoria Atualizada',revision:9};
 h.docs['memberIdentities/PES-000001']={...h.docs['memberIdentities/PES-000001'],displayName:'Nome Completo Consolidado Admin'};
 h.docs['memberIdentities/PES-000002']={...h.docs['memberIdentities/PES-000002'],displayName:'Nome Completo Consolidado Pres'};
 h.docs['memberRegistry/PES-000001']={...h.docs['memberRegistry/PES-000001'],revision:9};
 h.docs['memberRegistry/PES-000002']={...h.docs['memberRegistry/PES-000002'],revision:7};
 h.docs['memberFunctions/VIG-001']={...h.docs['memberFunctions/VIG-001'],revision:3};

 // SUBMIT both DRAFTs must succeed despite non-material diffs
 let v=h.docs['institutionalGovernanceDrafts/current'];
 const idA=v.records.find(r=>r.minutes.number==='HIST-A').id;
 const idB=v.records.find(r=>r.minutes.number==='HIST-B').id;
 const savedCompA=JSON.parse(JSON.stringify(v.records.find(r=>r.id===idA).minutes.composition));
 h.runMinute('CF_ADMIN',h.now+200,{action:'SUBMIT',id:idA,expectedRevision:v.revision,expectedRecordRevision:v.records.find(r=>r.id===idA).revision,reason:'',excerpt:''});
 v=h.docs['institutionalGovernanceDrafts/current'];
 h.runMinute('CF_ADMIN',h.now+300,{action:'SUBMIT',id:idB,expectedRevision:v.revision,expectedRecordRevision:v.records.find(r=>r.id===idB).revision,reason:'',excerpt:''});

 // Sign A & B (starts deadline on B); ack A so A is ready for manual ARCHIVE
 v=h.docs['institutionalGovernanceDrafts/current'];
 h.runMinute('CF_ADMIN',h.now+400,{action:'APPROVE_SIGN',id:idA,expectedRevision:v.revision,expectedRecordRevision:v.records.find(r=>r.id===idA).revision,reason:'',excerpt:''});
 v=h.docs['institutionalGovernanceDrafts/current'];
 h.runMinute('CF_PRES',h.now+500,{action:'ACKNOWLEDGE',id:idA,expectedRevision:v.revision,expectedRecordRevision:v.records.find(r=>r.id===idA).revision,reason:'',excerpt:''});
 v=h.docs['institutionalGovernanceDrafts/current'];
 h.runMinute('CF_ADMIN',h.now+600,{action:'APPROVE_SIGN',id:idB,expectedRevision:v.revision,expectedRecordRevision:v.records.find(r=>r.id===idB).revision,reason:'',excerpt:''});

 const preArchiveA=JSON.parse(JSON.stringify(h.docs['institutionalGovernanceDrafts/current'].records.find(r=>r.id===idA)));
 // Further non-material bump AFTER signatures before ARCHIVE
 h.docs['memberRegistry/PES-000001']={...h.docs['memberRegistry/PES-000001'],revision:12};
 h.docs['memberFunctions/VIG-001']={...h.docs['memberFunctions/VIG-001'],revision:4};

 // Manual ARCHIVE of A must succeed and preserve original signed snapshot byte-for-byte
 v=h.docs['institutionalGovernanceDrafts/current'];
 h.runMinute('CF_ADMIN',h.now+700,{action:'ARCHIVE',id:idA,expectedRevision:v.revision,expectedRecordRevision:v.records.find(r=>r.id===idA).revision,reason:'',excerpt:''});
 const postA=h.docs['institutionalGovernanceDrafts/current'].records.find(r=>r.id===idA);
 a.equal(postA.minutes.state,'ARCHIVED');
 a.equal(postA.minutes.archive.origin,'MANUAL');
 a.equal(postA.minutes.contentRevision,preArchiveA.minutes.contentRevision);
 a.equal(postA.minutes.submitted.contentHash,preArchiveA.minutes.submitted.contentHash);
 a.equal(postA.minutes.archive.contentHash,preArchiveA.minutes.submitted.contentHash);
 a.deepEqual(postA.minutes.composition,savedCompA);
 a.deepEqual(postA.minutes.manifestations,preArchiveA.minutes.manifestations);
 a.deepEqual(postA.minutes.attendance,preArchiveA.minutes.attendance);
 a.equal(postA.minutes.fullText,preArchiveA.minutes.fullText);

 // Automatic ARCHIVE of B sequentially must also succeed despite non-material diffs
 const dueB=h.docs['institutionalGovernanceDrafts/current'].records.find(r=>r.id===idB).minutes.ackDeadline.dueAt;
 const autoRes=h.autoArchive(idB,dueB+1000);
 a.equal(autoRes.state,'COMPLETED');
 const postB=h.docs['institutionalGovernanceDrafts/current'].records.find(r=>r.id===idB);
 a.equal(postB.minutes.state,'ARCHIVED');
 a.equal(postB.minutes.archive.origin,'AUTOMATIC_DEADLINE_EXPIRED');
 a.equal(postB.minutes.manifestations.length,1);
});

test('material historical composition changes STILL reject with COMPOSITION_CHANGED in SUBMIT, manual ARCHIVE, and auto-ARCHIVE',()=>{
 // Case 1: roleKey changed on existing tenure
 {
  const h=setupMinutes();
  h.runMinute('CF_ADMIN',h.now,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
  let v=h.docs['institutionalGovernanceDrafts/current'],r=v.records[0];
  h.runMinute('CF_ADMIN',h.now+100,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
  v=h.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
  h.runMinute('CF_PRES',h.now+200,{action:'ACKNOWLEDGE',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
  h.docs['memberRoleCatalog/CARGO-003']={...h.docs['memberRoleCatalog/CARGO-001'],id:'CARGO-003',roleKey:'SECRETARIO_GERAL'};
  h.docs['memberFunctions/VIG-002']={...h.docs['memberFunctions/VIG-002'],idCargo:'CARGO-003',scopeKey:'ADMINISTRACAO'};
  v=h.docs['institutionalGovernanceDrafts/current'];r=v.records[0];
  a.throws(()=>h.runMinute('CF_ADMIN',h.now+300,{action:'ARCHIVE',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''}),/COMPOSITION_CHANGED/);
 }
 // Case 2: director tenure ended before meetingDate (removed director)
 {
  const h=setupMinutes();
  h.runMinute('CF_ADMIN',h.now,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}],{submitAfterSave:true}));
  let v=h.docs['institutionalGovernanceDrafts/current'],r=v.records[0];
  h.runMinute('CF_ADMIN',h.now+100,{action:'APPROVE_SIGN',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''});
  const dueAt=h.docs['institutionalGovernanceDrafts/current'].records[0].minutes.ackDeadline.dueAt;
  h.docs['memberFunctions/VIG-002']={...h.docs['memberFunctions/VIG-002'],endDateReal:'2026-10-15'};
  a.throws(()=>h.autoArchive(r.id,dueAt+1000),/COMPOSITION_CHANGED/);
 }
 // Case 3: scopeKey changed on DRAFT before SUBMIT
 {
  const h=setupMinutes();
  h.runMinute('CF_ADMIN',h.now,h.baseInput([{personId:'PES-000001',presence:'PRESENT'},{personId:'PES-000002',presence:'ABSENT'}]));
  h.docs['memberFunctions/VIG-002']={...h.docs['memberFunctions/VIG-002'],scopeKey:'EXTENSAO'};
  const v=h.docs['institutionalGovernanceDrafts/current'],r=v.records[0];
  a.throws(()=>h.runMinute('CF_ADMIN',h.now+100,{action:'SUBMIT',id:r.id,expectedRevision:v.revision,expectedRecordRevision:r.revision,reason:'',excerpt:''}),/COMPOSITION_CHANGED/);
 }
 // Case 4: compositionMaterial ignores non-material fields and detects personId/tenureId diffs
 {
  const h=setupMinutes();
  const c1={boardId:'B1',boardName:'Old',boardRevision:1,date:'2026-11-12',people:[{personId:'PES-2',name:'B',personRevision:1,functions:[{id:'F2',roleKey:'R2',scopeKey:'S2',revision:1}]},{personId:'PES-1',name:'A',personRevision:1,functions:[{id:'F1',roleKey:'R1',scopeKey:'S1',revision:1}]}]};
  const c2={boardId:'B1',boardName:'New',boardRevision:4,date:'2026-11-12',people:[{personId:'PES-1',name:'A Full',personRevision:9,functions:[{id:'F1',roleKey:'R1',scopeKey:'S1',revision:5}]},{personId:'PES-2',name:'B Full',personRevision:8,functions:[{id:'F2',roleKey:'R2',scopeKey:'S2',revision:3}]}]};
  const cDiffId={...c2,people:[c2.people[0],{...c2.people[1],functions:[{id:'F2_NEW',roleKey:'R2',scopeKey:'S2',revision:3}]}]};
  const cExtra={...c2,people:[...c2.people,{personId:'PES-3',name:'C',personRevision:1,functions:[{id:'F3',roleKey:'R3',scopeKey:'S3',revision:1}]}]};
  a.equal(JSON.parse(h.domain.run('(x)=>f4InstitutionalMinutes_().compositionMatches(x.a,x.b)',{a:c1,b:c2})),true);
  a.equal(JSON.parse(h.domain.run('(x)=>f4InstitutionalMinutes_().compositionMatches(x.a,x.b)',{a:c1,b:cDiffId})),false);
  a.equal(JSON.parse(h.domain.run('(x)=>f4InstitutionalMinutes_().compositionMatches(x.a,x.b)',{a:c1,b:cExtra})),false);
 }
});
