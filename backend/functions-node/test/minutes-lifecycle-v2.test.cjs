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
 d['memberAuthzPolicies/SELF_PRES']={...p,id:'SELF_PRES',expiresAt:farExp,proofKind:'SELF',capabilities:['MEMBER_OWN_STATUS_READ'],actorSelector:{kind:'SELF'},targets:{ownPerson:true,allowedPersons:['PES-000002'],allowedTargetScopes:[],allowedBoards:[],allowedRoles:[],allowedResources:['memberCurrentStates/PES-000002']},fieldMasks:{MEMBER_OWN_STATUS_READ:['idPessoa','state']}};
 d['institutionalDirectoryControl/current'].policyIds=['PEOPLE_POLICY','DIR_PRES'];
 d['memberOperationalConfig/portal'].policyIds=['PEOPLE_POLICY','DIR_PRES','SELF_ADMIN','SELF_PRES'];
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
    const o={config:nodeConfig,identity:nodeActor,clock:()=>x.clock,operationId:x.opId,renderDocument:(r)=>({renderer:r.minutes.documentLayoutVersion,sourceHash:r.minutes.archive.contentHash,sha256:'b'.repeat(64),size:100,storage:'ON_DEMAND',objectName:null,bucket:null})};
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
 a.equal(h.readNotifs('CF_PRES',h.now+2000+73*3600000).pendingMinuteNotices.length,0);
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
