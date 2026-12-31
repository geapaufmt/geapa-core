'use strict';
const {test,before,after}=require('node:test'),a=require('node:assert/strict'),crypto=require('node:crypto');
const savedEnv={};
const emuEnv={GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'};
for(const [k,v] of Object.entries(emuEnv)){savedEnv[k]=process.env[k];if(!process.env[k])process.env[k]=v;}
after(()=>{for(const [k,v] of Object.entries(savedEnv)){if(v===undefined)delete process.env[k];else process.env[k]=v;}});
const {Firestore}=require('@google-cloud/firestore');
const {Timestamp}=require('firebase-admin/firestore');
const {manageNorms}=require('../src/institutional-norms.cjs');
const {runUpdate,deliverOutbox,runValidityReconcile,runDue}=require('../src/norm-automation.cjs');
const {runDue:runBoardDue}=require('../src/board-automation.cjs');
const {readAct}=require('../src/act-readers.cjs');
const {EditorialStore}=require('../src/editorial-commands.cjs');
const {createDomain}=require('../src/domain.cjs');
const {PROJECT,DEMO,EXECUTOR}=require('../src/environment.cjs');
const {decode}=require('../src/firestore.cjs');

const ORIGIN='https://geapa-convergencia-dev.web.app';
const sha=b=>crypto.createHash('sha256').update(b).digest('hex');

function makePdf(tag){
 const buf=Buffer.from('%PDF-1.4\n% synthetic fixture '+tag+'\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF\n','utf8');
 return {name:tag+'.pdf',mime:'application/pdf',base64:buf.toString('base64'),sha256:sha(buf),origin:'LOCAL_UPLOAD',caption:tag,bytes:buf};
}

function memoryProvider(){
 const objects=new Map();
 return {
  objects,
  async inspect(p){
   const item=objects.get(p.objectName);
   return item?{outcome:'CONFIRMED',sha256:item.sha256,versionId:item.versionId}:{outcome:'MISSING'};
  },
  async initiate(p){return {sessionUri:'mem://'+p.objectName};},
  async chunk(p,_uri,_offset,bytes){
   objects.set(p.objectName,{bytes:Buffer.from(bytes),sha256:sha(bytes),versionId:'1'});
   return {outcome:'CONFIRMED'};
  },
  async downloadRange(p,_v,start,end){
   const item=objects.get(p.objectName);
   if(!item)throw Object.assign(Error('NOT_FOUND'),{code:'NOT_FOUND'});
   return item.bytes.subarray(start,end);
  }
 };
}

function makeFixture(opts={}){
 const {seed}=require('./fixtures.cjs'),seeded=seed();
 const baseDocs=Object.fromEntries(Object.entries(seeded.docs).map(([k,v])=>[k,decode({mapValue:v})]));
 for(const k of Object.keys(baseDocs))if(k.startsWith('coreDevAdmins/'))delete baseDocs[k];
 const now=opts.now??Date.parse('2026-11-30T14:00:00-04:00'); // Monday 14:00 Cuiaba
 const realNow=Math.max(now,Date.now());
 const fixtureUntil=realNow+30*86400000;
 const ts=ms=>Timestamp.fromMillis(ms);
 const boardId='DIR-001';
 const termId=baseDocs['memberFunctions/VIG-001'].idTermo;
 const docs={};
 // Copy canonical board, term, authority control, and self policy templates
 for(const k of Object.keys(baseDocs)){
  if(/^(memberAuthorityControl\/|memberGovernance|memberBoardHeads\/)/.test(k))docs[k]={...baseDocs[k]};
 }
 docs['memberAuthorityControl/MEMBERS']={...docs['memberAuthorityControl/MEMBERS'],selfReadPolicy:{...docs['memberAuthorityControl/MEMBERS'].selfReadPolicy}};
 docs['memberGovernanceBoards/'+boardId]={...docs['memberGovernanceBoards/'+boardId],startDate:'2026-01-01',endDate:'2027-12-31'};
 docs['memberGovernanceTerms/'+termId]={...docs['memberGovernanceTerms/'+termId],startDate:'2026-01-01',endDate:'2027-12-31'};
 for(const k of Object.keys(docs))if(k.startsWith('memberGovernanceBoardTerms/'))docs[k]={...docs[k],startDate:'2026-01-01',endDate:'2027-12-31'};
 const selfPolicy=docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
 selfPolicy.issuedAt=ts(now-86400000);selfPolicy.expiresAt=ts(fixtureUntil);
 docs['memberAuthorityControl/MEMBERS'].updatedAt=ts(now-10000);
 docs['memberAuthzPolicies/'+selfPolicy.policyId]={schemaVersion:'member-authz-policy-v13',id:selfPolicy.policyId,revision:selfPolicy.policyRevision,active:true,origin:'F4_M621_INSTITUTIONAL',approvalRef:'SYN_SELF',issuedAt:selfPolicy.issuedAt,expiresAt:selfPolicy.expiresAt,proofKind:'SELF',capabilities:['MEMBERS_SELF_READ'],actorSelector:{kind:'SELF'},targets:{ownPerson:true,allowedTargetScopes:[],allowedBoards:[],allowedRoles:[],allowedPersons:[],allowedResources:['memberCurrentStates/PES_MEM'],commandScopes:['OWN_MEMBER_RESOURCES']},fieldMasks:selfPolicy.fieldMasks};

 const roleTemplate=baseDocs['memberRoleCatalog/CARGO-001'];
 const roles=[
  ['ROLE_PRES','PRESIDENTE','DIRETORIA','PRESIDENCIA','Presidente'],
  ['ROLE_VICE','VICE_PRESIDENTE','DIRETORIA','PRESIDENCIA','Vice-Presidente'],
  ['ROLE_ADMIN','DIRETOR_ADMINISTRATIVO','DIRETORIA','ADMINISTRACAO','Diretor Administrativo'],
  ['ROLE_RH','DIRETOR_RECURSOS_HUMANOS','DIRETORIA','RECURSOS_HUMANOS','Diretor de Recursos Humanos'],
  ['ROLE_COM','DIRETOR_COMUNICACAO','DIRETORIA','COMUNICACAO','Diretor de Comunicação'],
  ['ROLE_ASS_COM','ASSESSOR_COMUNICACAO_1','ASSESSORIA','COMUNICACAO','Assessor de Comunicação']
 ];
 for(const [id,roleKey,group] of roles){
  docs['memberRoleCatalog/'+id]={...roleTemplate,id,roleKey,group,active:true};
 }

 const idTpl=baseDocs['memberIdentities/PES-000001'];
 const linkTpl=baseDocs['memberLinks/VINC-001'];
 const fnTpl=baseDocs['memberFunctions/VIG-001'];
 const bindTpl=baseDocs['memberAuthBindings/CF_ADMIN'];
 const subjTpl=baseDocs['memberAuthzSubjects/PES-000001'];
 const stateTpl=baseDocs['memberCurrentStates/PES-000001'];
 const headTpl=baseDocs['memberAggregateHeads/PES-000001'];

 const people=[
  {uid:'UID_PRES',pid:'PES_PRES',name:'Presidente Sintético',roleId:'ROLE_PRES',roleKey:'PRESIDENTE',group:'DIRETORIA',scope:'PRESIDENCIA',activeFn:!opts.presidentVacant},
  {uid:'UID_VICE',pid:'PES_VICE',name:'Vice Sintético',roleId:'ROLE_VICE',roleKey:'VICE_PRESIDENTE',group:'DIRETORIA',scope:'PRESIDENCIA',activeFn:true},
  {uid:'UID_ADMIN',pid:'PES_ADMIN',name:'Diretor Admin Sintético',roleId:'ROLE_ADMIN',roleKey:'DIRETOR_ADMINISTRATIVO',group:'DIRETORIA',scope:'ADMINISTRACAO',activeFn:true},
  {uid:'UID_RH',pid:'PES_RH',name:'Diretor RH Sintético',roleId:'ROLE_RH',roleKey:'DIRETOR_RECURSOS_HUMANOS',group:'DIRETORIA',scope:'RECURSOS_HUMANOS',activeFn:true},
  {uid:'UID_COM',pid:'PES_COM',name:'Diretor Com Sintético',roleId:'ROLE_COM',roleKey:'DIRETOR_COMUNICACAO',group:'DIRETORIA',scope:'COMUNICACAO',activeFn:true},
  {uid:'UID_ASS',pid:'PES_ASS',name:'Assessor Com Sintético',roleId:'ROLE_ASS_COM',roleKey:'ASSESSOR_COMUNICACAO_1',group:'ASSESSORIA',scope:'COMUNICACAO',activeFn:true},
  {uid:'UID_MEM',pid:'PES_MEM',name:'Membro Efetivo Sintético',roleId:null,roleKey:null,group:null,scope:null,activeFn:false}
 ];

 const policyIds=[],dirPolicyIds=[];
 for(const p of people){
  const linkPath='memberLinks/LNK_'+p.pid;
  const fnPath=p.roleId?'memberFunctions/FN_'+p.pid:null;
  const paths=['memberIdentities/'+p.pid,linkPath,...(fnPath?[fnPath]:[])];
  docs['memberIdentities/'+p.pid]={...idTpl,id:p.pid,idPessoa:p.pid,displayName:p.name,technicalAccount:false};
  docs[linkPath]={...linkTpl,id:'LNK_'+p.pid,idPessoa:p.pid,type:'MEMBRO_EFETIVO',startDate:'2025-01-01',endDate:null};
  if(fnPath){
   docs[fnPath]={...fnTpl,id:'FN_'+p.pid,idPessoa:p.pid,idVinculo:'LNK_'+p.pid,idCargo:p.roleId,scopeKey:p.scope,idDiretoria:boardId,idTermo:termId,startDate:'2026-01-01',endDatePlanned:'2027-12-31',endDateReal:p.activeFn?null:'2026-10-01'};
  }
  docs['memberAggregateHeads/'+p.pid]={...headTpl,id:p.pid,kind:'PERSON',revision:1,paths};
  docs['memberAuthBindings/'+p.uid]={...bindTpl,id:p.uid,uid:p.uid,idPessoa:p.pid,active:true,createdAt:now-20000,updatedAt:now-10000};
  docs['portalUsers/'+p.uid]={schemaVersion:'portal-binding-v11',uid:p.uid,idPessoa:p.pid,active:true,bindingVersion:1,sourceRevision:1,policyVersion:1,technicalAccount:false};
  docs['memberAuthzSubjects/'+p.pid]={...subjTpl,idPessoa:p.pid,active:true,updatedAt:ts(now-10000)};
  docs['memberCurrentStates/'+p.pid]={...stateTpl,idPessoa:p.pid,state:'MEMBRO_EFETIVO',blocked:false,asOf:ts(now-1000),startsAt:ts(now-86400000),validUntil:ts(fixtureUntil)};

  if(p.group==='DIRETORIA'){
   const caps=['INSTITUTIONAL_NORM_CONTEST'];
   const fieldMasks={INSTITUTIONAL_NORM_CONTEST:['norms']};
   if(['PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(p.roleKey)){
    caps.push('INSTITUTIONAL_NORM_MANAGE');
    fieldMasks.INSTITUTIONAL_NORM_MANAGE=['norms'];
   }
   const polId='POL_NORM_'+p.pid;
   policyIds.push(polId);
   docs['memberAuthzPolicies/'+polId]={schemaVersion:'member-authz-policy-v13',id:polId,revision:1,active:true,origin:'F4_M621_INSTITUTIONAL',approvalRef:'APR_SYN',issuedAt:ts(now-86400000),expiresAt:ts(fixtureUntil),proofKind:'ROLE',capabilities:caps,actorSelector:{kind:'ROLE',roleKey:p.roleKey,group:p.group,actorScope:p.scope},targets:{ownPerson:false,allowedTargetScopes:[p.scope],allowedBoards:[boardId],allowedRoles:[p.roleId],allowedPersons:[p.pid],allowedResources:['institutionalNormUpdates/current']},fieldMasks};

   const dPolId='POL_DIR_'+p.pid;
   dirPolicyIds.push(dPolId);
   docs['memberAuthzPolicies/'+dPolId]={schemaVersion:'member-authz-policy-v13',id:dPolId,revision:1,active:true,origin:'F4_M621_INSTITUTIONAL',approvalRef:'APR_SYN',issuedAt:ts(now-86400000),expiresAt:ts(fixtureUntil),proofKind:'ROLE',capabilities:['INSTITUTIONAL_DIRECTORY_READ'],actorSelector:{kind:'ROLE',roleKey:p.roleKey,group:p.group,actorScope:p.scope},targets:{ownPerson:false,allowedTargetScopes:[p.scope],allowedBoards:[boardId],allowedRoles:[p.roleId],allowedPersons:[p.pid],allowedResources:['institutionalDirectory/norms','institutionalDirectory/governance']},fieldMasks:{INSTITUTIONAL_DIRECTORY_READ:['summary','fields','canonical']}};
  }
 }
 const selfPolicyId=selfPolicy.policyId;

 // Seed initial Regimento instrument + V2 (14/05/2026) version
 const regPdfV2=makePdf('REGIMENTO_V2_20260514');
 docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514']={
  schemaVersion:'institutional-norm-version-v2',
  id:'REGIMENTO_2026_OFICIAL_20260514',instrumentId:'REGIMENTO_GEAPA',revision:1,
  version:'V2',editorialRevision:1,status:'CURRENT',
  approvedOn:'2026-05-14',effectiveFrom:'2026-05-14',submittedAt:now-90*86400000,publishedAt:now-90*86400000,
  approvalRef:'APR_REG_20260514',immutableVersionRef:'REF_REG_20260514',
  supersedesVersionId:null,supersededByVersionId:null,
  summary:'2ª versão do Regimento Interno do GEAPA.',publicSummary:'2ª versão do Regimento Interno do GEAPA.',
  officialFile:{fileId:'a'.repeat(32),name:regPdfV2.name,mime:'application/pdf',size:regPdfV2.bytes.length,sha256:regPdfV2.sha256,origin:'LOCAL_UPLOAD',bucket:'geapa-syn',objectName:'inst/'+'a'.repeat(32),storage:'PRIVATE_STORAGE',documentId:'REGIMENTO_2026_OFICIAL_20260514',documentVersion:1,actorPersonId:'PES_ADMIN',addedAt:now-90*86400000,caption:'Regimento V2',order:0},
  publicUrl:'https://drive.google.com/file/d/SYN_REG_V2/view',
  minutesEvidence:null,authorPersonId:'PES_ADMIN',authorRoleKey:'DIRETOR_ADMINISTRATIVO',authorActingAsPresident:false,
  sourceUpdateId:null,publicationOperationId:null,conferenceOutcome:'CONSOLIDATED',contestationsSummary:[],editorialRevisions:[],
  operationalIntegration:{integrated:false,integratedAt:null,policyRefs:[],note:'Publicação documental não altera automaticamente parâmetros ou regras de negócio do Core.'}
 };
 docs['institutionalNormApprovals/APR_REG_20260514']={schemaVersion:'institutional-norm-approval-v2',id:'APR_REG_20260514',normId:'REGIMENTO_2026_OFICIAL_20260514',instrumentId:'REGIMENTO_GEAPA',version:'V2',active:true,immutableVersionRef:'REF_REG_20260514',approvedOn:'2026-05-14'};
 docs['institutionalNormInstruments/REGIMENTO_GEAPA']={
  schemaVersion:'institutional-norm-instrument-v1',id:'REGIMENTO_GEAPA',revision:1,
  kind:'REGIMENTO',code:'REGIMENTO',title:'Regimento Interno do GEAPA',description:'Instrumento normativo principal do GEAPA.',
  publicAccess:'PUBLIC',publicOrder:1,lifecycleState:'ACTIVE',
  currentVersionId:'REGIMENTO_2026_OFICIAL_20260514',latestPublishedVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  versionIds:['REGIMENTO_2026_OFICIAL_20260514'],activeUpdateId:null,replacedByInstrumentId:null,revocation:null,
  createdAt:now-90*86400000,updatedAt:now-90*86400000
 };
 docs['institutionalNormInstruments/index']={schemaVersion:'institutional-norm-instrument-index-v1',revision:1,instrumentIds:['REGIMENTO_GEAPA'],updateIds:[]};

 // Operational parameter (to verify norm publication NEVER mutates operational rules/parameters!)
 docs['institutionalOperationalParameters/ATIVIDADES_DESTACAR_PROXIMA']={schemaVersion:'institutional-operational-parameter-v1',id:'ATIVIDADES_DESTACAR_PROXIMA',revision:3,value:true,mode:'DIRECT'};

 docs['institutionalDirectoryControl/current']={schemaVersion:'institutional-directory-control-v1',enabled:true,policyIds:dirPolicyIds};
 docs['institutionalDirectory/norms']={schemaVersion:'institutional-directory-v1',id:'norms',revision:1,section:'norms',nature:'DOCUMENTARY_ONLY',sourceHash:'0'.repeat(64),records:[{id:'REG-2026',title:'Regimento Interno do GEAPA',kind:'DOCUMENTOS_NORMATIVOS',status:'VIGENTE',classification:'NORMATIVE_CONDITIONAL',visibility:'BOARD',fields:[{label:'DOC_ID',value:'REG-2026'},{label:'TIPO_DOCUMENTO',value:'REGIMENTO'},{label:'TITULO_COMPLETO',value:'Regimento Interno do GEAPA'},{label:'VERSAO',value:'V2'}],sources:[{document:'SYN',sheet:'DOC',row:1,hash:'1'.repeat(64)}],issues:[],canonical:{path:'institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514',status:'CURRENT',evidence:'SYN'}}]};

 docs['institutionalNormUpdateControl/current']={
  schemaVersion:'institutional-norm-update-control-v1',
  projectId:PROJECT,executor:EXECUTOR,commandType:'institutional.norm.manage',
  enabled:true,browserEnabled:true,revision:1,epoch:1,startsAt:now-86400000,expiresAt:fixtureUntil,
  appCheck:{mode:'REQUIRED',appIds:['SYN_APP']},
  actorUids:people.map(p=>p.uid),
  policyIds,boardIds:[boardId],
  rateLimit:{windowMs:3600000,maxAdmissions:40},
  conferenceBusinessDays:3,
  holidays:opts.holidays||[],
  autoPublicationEnabled:true,
  publicProjectionEnabled:true,
  memberNotificationsEnabled:true,
  documentFilesEnabled:true,
  memberNoticePersonIds:['PES_MEM','PES_RH'],
  presidentialSubstitution:opts.presidentialSubstitution||null
 };

 docs['projectionRecoveryControl/current']={
  schemaVersion:'activity-projection-recovery-v1',projectId:PROJECT,namespace:'',mode:'DEV_READERS_OPERATIONAL',
  enabled:true,revision:1,startsAt:realNow-1000,expiresAt:realNow+3600000,
  actorUids:people.map(p=>p.uid),policyIds:[selfPolicyId,...dirPolicyIds],readModelCommands:[],browserEnabled:true,
  appCheck:{mode:'REQUIRED',appIds:['SYN_APP']},
  specializedReaders:{enabled:true,actorUids:people.map(p=>p.uid),routes:['/meu-vinculo/notificacoes','/meu-vinculo/notificacoes/leitura','/admin/gestao-institucional']}
 };

 return {docs,now,boardId,people,provider:memoryProvider()};
}

function makeMemoryDb(docs){
 let stamp=1;
 const snap=(p)=>{
  const exists=Object.prototype.hasOwnProperty.call(docs,p);
  return {exists,id:p.split('/').pop(),ref:{path:p},data:()=>exists?docs[p]:undefined,updateTime:Timestamp.fromMillis(1700000000000+stamp*1000)};
 };
 const makeQuery=(col,filters=[],lim=100)=>({
  where(field,op,val){return makeQuery(col,[...filters,{field,op,val}],lim);},
  orderBy(){return makeQuery(col,filters,lim);},
  startAfter(){return makeQuery(col,filters,lim);},
  limit(n){return makeQuery(col,filters,n);},
  async get(){
   const matched=Object.keys(docs).filter(k=>k.startsWith(col+'/')&&!k.slice(col.length+1).includes('/')).sort().filter(k=>filters.every(f=>f.op==='=='?docs[k]?.[f.field]===f.val:true)).slice(0,lim);
   const list=matched.map(snap);
   return {empty:!list.length,size:list.length,docs:list};
  }
 });
 return {
  projectId:DEMO,
  doc:p=>({path:p,async get(){return snap(p);}}),
  collection:col=>makeQuery(col),
  async getAll(...refs){return refs.map(r=>snap(r.path));},
  async runTransaction(fn){
   const pending=[];
   const tx={
    async get(x){return typeof x.get==='function'&&!x.path?x.get():snap(x.path);},
    async getAll(...refs){return refs.map(r=>snap(r.path));},
    set(ref,data){pending.push({mode:'set',path:ref.path,data});},
    update(ref,data){pending.push({mode:'set',path:ref.path,data});},
    delete(ref){pending.push({mode:'delete',path:ref.path});}
   };
   const res=await fn(tx);
   stamp++;
   for(const w of pending){if(w.mode==='delete')delete docs[w.path];else docs[w.path]=w.data;}
   return res;
  }
 };
}

function makeAuth(uid,now){
 const sec=Math.floor(Math.min(now,Date.now())/1000),exp=Math.floor(Math.max(now,Date.now())/1000)+3600;
 return {verifyIdToken:async(t,revoked)=>{a.equal(revoked,true);return {uid,sub:uid,aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,iat:sec,exp,auth_time:sec};}};
}
const appCheck={verifyToken:async()=>({appId:'SYN_APP'})};

async function execNorm(db,uid,input,now,provider){
 const opId=crypto.randomUUID().replaceAll('-','');
 const auth=makeAuth(uid,now);
 const prev=await manageNorms({db,auth,appCheck,token:'syn',appCheckToken:'syn',origin:ORIGIN,body:{action:'institutionalNormPreview',request:{operationId:opId,input}},hooks:{clock:()=>now,pdfProvider:provider}});
 const exec=await manageNorms({db,auth,appCheck,token:'syn',appCheckToken:'syn',origin:ORIGIN,body:{action:'institutionalNormExecute',request:prev.result.request},hooks:{clock:()=>now,pdfProvider:provider}});
 return {preview:prev.result,execute:exec.result,request:prev.result.request};
}

test('1. Business-day calendar (America/Cuiaba): weekdays, weekends, holidays, consecutive recesses, month/year transitions, boundary ms, and immutability',()=>{
 const domain=createDomain(()=>'null');
 // Friday 2026-11-27 10:00 Cuiaba -> Day 1 Mon 11-30, Day 2 Tue 12-01, Day 3 Wed 12-02 23:59:59.999 (exclusive Thu 12-03 00:00-04:00)
 const fri=Date.parse('2026-11-27T10:00:00-04:00');
 const d1=JSON.parse(domain.run('(x)=>f4NormBusinessCalendar_().computeDeadline(x.ms,3,[])',{ms:fri}));
 a.equal(d1.startCivilDate,'2026-11-27');
 a.equal(d1.endCivilDate,'2026-12-02');
 a.equal(d1.endsAt,Date.parse('2026-12-03T00:00:00-04:00'));
 a.equal(d1.closingAtInclusive,d1.endsAt-1);
 a.equal(d1.closingConvention,'END_OF_NTH_BUSINESS_DAY_CUIABA_235959');
 a(d1.endsAt-fri>72*3600000); // Never 72 running hours!

 // Submission on Saturday -> Day 0 Sat 11-28; Day 1 Mon 11-30, Day 2 Tue 12-01, Day 3 Wed 12-02
 const sat=Date.parse('2026-11-28T15:30:00-04:00');
 const dSat=JSON.parse(domain.run('(x)=>f4NormBusinessCalendar_().computeDeadline(x.ms,3,[])',{ms:sat}));
 a.equal(dSat.startCivilDate,'2026-11-28');
 a.equal(dSat.endCivilDate,'2026-12-02');

 // Submission on Sunday -> same 3 business days Mon/Tue/Wed
 const sun=Date.parse('2026-11-29T23:59:00-04:00');
 const dSun=JSON.parse(domain.run('(x)=>f4NormBusinessCalendar_().computeDeadline(x.ms,3,[])',{ms:sun}));
 a.equal(dSun.startCivilDate,'2026-11-29');
 a.equal(dSun.endCivilDate,'2026-12-02');

 // Submission ON a holiday (Tue 2026-12-01 holiday) -> Day 0 Tue; Day 1 Wed 12-02, Day 2 Thu 12-03, Day 3 Fri 12-04
 const hol=Date.parse('2026-12-01T09:00:00-04:00');
 const dHol=JSON.parse(domain.run('(x)=>f4NormBusinessCalendar_().computeDeadline(x.ms,3,[{date:"2026-12-01",scope:"MUNICIPAL",label:"Feriado sintético"}])',{ms:hol}));
 a.equal(dHol.endCivilDate,'2026-12-04');

 // Consecutive holidays & institutional recesses (Carnaval/UFMT recess: Mon 2027-02-08, Tue 02-09, Wed 02-10)
 // Submitted Fri 2027-02-05 -> skips Sat/Sun + Mon/Tue/Wed -> Day 1 Thu 02-11, Day 2 Fri 02-12, Day 3 Mon 02-15
 const preRecess=Date.parse('2027-02-05T14:00:00-04:00');
 const recess=[
  {date:'2027-02-08',scope:'INSTITUTIONAL_RECESS',label:'Recesso UFMT'},
  {date:'2027-02-09',scope:'NATIONAL',label:'Carnaval'},
  {date:'2027-02-10',scope:'STATE',label:'Quarta-feira de Cinzas'}
 ];
 const dRec=JSON.parse(domain.run('(x)=>f4NormBusinessCalendar_().computeDeadline(x.ms,3,x.h,{controlRevision:7,calendarVersion:"2027-v1"})',{ms:preRecess,h:recess}));
 a.equal(dRec.endCivilDate,'2027-02-15');
 a.deepEqual(dRec.calendarRef.skippedHolidays,['2027-02-08','2027-02-09','2027-02-10']);
 a.equal(dRec.calendarRef.calendarVersion,'2027-v1');
 a(/^[a-f0-9]{64}$/.test(dRec.calendarRef.calendarHash));

 // Month transition (Feb 2028 leap year: Fri 2028-02-25 -> Mon 28, Tue 29, Wed Mar 01)
 const leap=Date.parse('2028-02-25T10:00:00-04:00');
 const dLeap=JSON.parse(domain.run('(x)=>f4NormBusinessCalendar_().computeDeadline(x.ms,3,[])',{ms:leap}));
 a.equal(dLeap.endCivilDate,'2028-03-01');

 // Year transition with consecutive year-end recesses & Jan 1 holiday:
 // Submitted Tue 2026-12-29 -> Wed 12-30 (Day 1), Thu 12-31 (recess), Fri 2027-01-01 (national), Sat/Sun, Mon 01-04 (Day 2), Tue 01-05 (Day 3)
 const yearEnd=Date.parse('2026-12-29T18:00:00-04:00');
 const dYear=JSON.parse(domain.run('(x)=>f4NormBusinessCalendar_().computeDeadline(x.ms,3,["2026-12-31","2027-01-01"])',{ms:yearEnd}));
 a.equal(dYear.endCivilDate,'2027-01-05');
 a.equal(dYear.endsAt,Date.parse('2027-01-06T00:00:00-04:00'));
});

test('2. Editorial update: valid without Ata, preserves sealed v1 version hash & effectiveFrom, auto-publishes, no member ack required',async()=>{
 const f=makeFixture(),db=makeMemoryDb(f.docs);
 const originalV2Snapshot=JSON.stringify(f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514']);
 const pdf=makePdf('REGIMENTO_V2_REV2_EDITORIAL');
 const sub=await execNorm(db,'UID_ADMIN',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'EDITORIAL',operationKind:'EDITORIAL_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'',summary:'Correção ortográfica e ajustes de diagramação sem alteração material.',
  approvedOn:null,effectiveFrom:null,officialPdf:{name:pdf.name,mime:pdf.mime,base64:pdf.base64,sha256:pdf.sha256,origin:pdf.origin,caption:'PDF rev2'},
  minutesEvidence:null,publicUrl:'https://drive.google.com/file/d/SYN_REG_V2_R2/view',requiresMemberAcknowledgment:false
 },f.now,f.provider);
 a.equal(sub.execute.state,'COMPLETED');
 a.equal(sub.execute.updateState,'IN_CONFERENCE');
 // Directors other than author notified via Central de Notificacoes V1
 a(f.docs['memberNotificationIndexes/PES_PRES']?.unreadCount===1);
 a(f.docs['memberNotificationIndexes/PES_RH']?.unreadCount===1);
 a.equal(f.docs['memberNotificationIndexes/PES_ADMIN'],undefined);

 // Before deadline (exact inclusive closing ms 23:59:59.999) -> WAITING
 const early=await runUpdate({db,updateId:sub.execute.updateId,hooks:{clock:()=>sub.execute.conferenceEndsAt-1}});
 a.equal(early.published.result.state,'WAITING');

 // After deadline -> automatic publication
 const pub=await runUpdate({db,updateId:sub.execute.updateId,hooks:{clock:()=>sub.execute.conferenceEndsAt}});
 a.equal(pub.published.result.state,'COMPLETED');
 a.equal(pub.published.result.publishedVersionId,'REGIMENTO_2026_OFICIAL_20260514');
 a.equal(pub.published.result.publishedEditorialRevision,2);
 // Sealed institutionalNormVersions/{id} document stays 100% immutable (zero hash drift for legacy consumers!)
 a.equal(JSON.stringify(f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514']),originalV2Snapshot);
 // Editorial revision & prior snapshot preserved cleanly in instrument editorialOverlays
 const ov=f.docs['institutionalNormInstruments/REGIMENTO_GEAPA'].editorialOverlays['REGIMENTO_2026_OFICIAL_20260514'];
 a.equal(ov.editorialRevision,2);
 a.equal(ov.editorialRevisions.length,1);
 a.equal(ov.editorialRevisions[0].editorialRevision,1);
 // NO member acknowledgment notice created for editorial update!
 a.equal(f.docs['institutionalNormNoticeIndex/active'],undefined);
 // Public projection updated cleanly with Core-verified SHA-256!
 const pubDoc=f.docs['publicDocuments/REGIMENTO_GEAPA'];
 a.equal(pubDoc.status,'VIGENTE');
 a.equal(pubDoc.editorialRevision,2);
 a.equal(pubDoc.publicUrl,'https://drive.google.com/file/d/SYN_REG_V2_R2/view');
 a.equal(pubDoc.officialSha256,pdf.sha256);
 // Operational parameters untouched
 a.equal(f.docs['institutionalOperationalParameters/ATIVIDADES_DESTACAR_PROXIMA'].revision,3);
});

test('3. Negative canonical authz & validation: rejects normative without Ata, unauthorized actors, Vice without substitution, and CMS tampering',async()=>{
 const f=makeFixture(),db=makeMemoryDb(f.docs);
 const pdf=makePdf('REGIMENTO_V3'),ata=makePdf('ATA_V3');
 const baseNorm={
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'NORMATIVE',operationKind:'NORMATIVE_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'V3',summary:'Alteração regimental aprovada em Assembleia Extraordinária.',
  approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',
  officialPdf:{name:pdf.name,mime:pdf.mime,base64:pdf.base64,sha256:pdf.sha256,origin:pdf.origin,caption:'PDF V3'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ata.name,mime:ata.mime,base64:ata.base64,sha256:ata.sha256,origin:ata.origin,caption:'Ata V3'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_REG_V3/view',requiresMemberAcknowledgment:true
 };
 // Normative without Ata -> MINUTES_REQUIRED
 await a.rejects(execNorm(db,'UID_PRES',{...baseNorm,minutesEvidence:null},f.now,f.provider),e=>e.code==='MINUTES_REQUIRED');
 // Member, Assessor de Comunicacao (CMS), Diretor de Comunicacao, Diretor RH -> AUTHORIZATION_DENIED
 for(const uid of ['UID_MEM','UID_ASS','UID_COM','UID_RH']){
  await a.rejects(execNorm(db,uid,baseNorm,f.now,f.provider),e=>['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code));
 }
 // Vice-Presidente WITHOUT presidential substitution -> PRESIDENTIAL_SUBSTITUTION_REQUIRED
 await a.rejects(execNorm(db,'UID_VICE',baseNorm,f.now,f.provider),e=>e.code==='PRESIDENTIAL_SUBSTITUTION_REQUIRED');
 // CMS EditorialStore refuses writes to publicDocuments/*
 const edStore=new EditorialStore(db,{uid:'UID_COM'});
 edStore.action='editorialExecute';edStore.operationId='a'.repeat(32);
 a.throws(()=>edStore.validateWrites({writes:[{mode:'set',path:'publicDocuments/REGIMENTO_GEAPA',data:{}}],missing:new Set()}),e=>e.code==='PILOT_WRITE_DENIED');
});

test('4. Vice-Presidente in regular presidential substitution (vacancy and explicit substitution) succeeds',async()=>{
 // Case A: Canonical vacancy of Presidente
 const fVac=makeFixture({presidentVacant:true}),dbVac=makeMemoryDb(fVac.docs);
 const pdf=makePdf('REG_SUB_VAC');
 const r1=await execNorm(dbVac,'UID_VICE',{
  action:'NORM_UPDATE_SUBMIT',boardId:fVac.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'EDITORIAL',operationKind:'EDITORIAL_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'',summary:'Atualização editorial iniciada pela Vice-Presidência em vacância.',
  approvedOn:null,effectiveFrom:null,officialPdf:{name:pdf.name,mime:pdf.mime,base64:pdf.base64,sha256:pdf.sha256,origin:pdf.origin,caption:'PDF'},
  minutesEvidence:null,publicUrl:'',requiresMemberAcknowledgment:false
 },fVac.now,fVac.provider);
 a.equal(r1.preview.preview.competence.actingAsPresident,true);
 a.equal(fVac.docs['institutionalNormUpdates/'+r1.execute.updateId].authorActingAsPresident,true);

 // Case B: Explicit active substitution record (temporary absence of Presidente, art. 20 II)
 const baseNow=Date.parse('2026-11-30T14:00:00-04:00');
 const fSub=makeFixture({now:baseNow,presidentialSubstitution:{active:true,boardId:'DIR-001',personId:'PES_VICE',functionId:'FN_PES_VICE',startsAt:baseNow-3600000,endsAt:baseNow+86400000,reason:'Afastamento temporário comunicado pelo Presidente'}});
 const dbSub=makeMemoryDb(fSub.docs);
 const r2=await execNorm(dbSub,'UID_VICE',{
  action:'NORM_UPDATE_SUBMIT',boardId:fSub.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'EDITORIAL',operationKind:'EDITORIAL_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'',summary:'Atualização editorial iniciada pela Vice-Presidência em substituição.',
  approvedOn:null,effectiveFrom:null,officialPdf:{name:pdf.name,mime:pdf.mime,base64:pdf.base64,sha256:pdf.sha256,origin:pdf.origin,caption:'PDF'},
  minutesEvidence:null,publicUrl:'',requiresMemberAcknowledgment:false
 },fSub.now,fSub.provider);
 a.equal(r2.execute.state,'COMPLETED');
 a.equal(r2.preview.preview.competence.actingAsPresident,true);
});

test('5. Full normative lifecycle: retroactive effectiveFrom (Regimento 26/11), contestation, revision, auto-publish, idempotency, recovery, member ack (non-blocking), private Ata protection',async()=>{
 const f=makeFixture(),db=makeMemoryDb(f.docs);
 const pdf1=makePdf('REGIMENTO_20261126_R1'),pdf2=makePdf('REGIMENTO_20261126_R2'),ata=makePdf('ATA_20261126');

 // Submit normative update (retroactive effectiveFrom 2026-11-26 < submission 2026-11-30)
 const sub=await execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'NORMATIVE',operationKind:'NORMATIVE_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'V3',summary:'Incorporação da reforma regimental aprovada em 26/11/2026.',
  approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',
  officialPdf:{name:pdf1.name,mime:pdf1.mime,base64:pdf1.base64,sha256:pdf1.sha256,origin:pdf1.origin,caption:'Regimento V3'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ata.name,mime:ata.mime,base64:ata.base64,sha256:ata.sha256,origin:ata.origin,caption:'Ata 26/11/2026'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_REG_20261126/view',requiresMemberAcknowledgment:true
 },f.now,f.provider);
 const updateId=sub.execute.updateId;

 // Concurrent conflicting update on same instrument is blocked!
 await a.rejects(execNorm(db,'UID_ADMIN',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:2,
  nature:'EDITORIAL',operationKind:'EDITORIAL_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'',summary:'Tentativa concorrente incompatível no mesmo instrumento.',
  approvedOn:null,effectiveFrom:null,officialPdf:{name:pdf2.name,mime:pdf2.mime,base64:pdf2.base64,sha256:pdf2.sha256,origin:pdf2.origin,caption:'PDF'},
  minutesEvidence:null,publicUrl:'',requiresMemberAcknowledgment:false
 },f.now,f.provider),e=>e.code==='UPDATE_CONFLICT_ACTIVE');

 // Read view shows supersededPendingPublication on V2 because V3 effectiveFrom <= today!
 const normRead=await readAct({db,auth:makeAuth('UID_RH',f.now),appCheck,token:'syn',appCheckToken:'syn',origin:ORIGIN,body:{action:'actRead',request:{route:'/admin/gestao-institucional',params:{section:'norms',view:'instruments',instrument:'REGIMENTO_GEAPA',query:'',visibility:'VISIBLE',page:1}}}});
 const regInstView=normRead.result.data.normManagement.instruments.find(i=>i.id==='REGIMENTO_GEAPA');
 a.equal(regInstView.pendingAlreadyEffective,true);
 a.equal(regInstView.versions[0].supersededPendingPublication,true);

 // Author cannot self-contest
 const upd1=f.docs['institutionalNormUpdates/'+updateId];
 await a.rejects(execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_CONTEST',boardId:f.boardId,updateId,expectedUpdateRevision:upd1.revision,contentHash:upd1.contentHash,reason:'Tentativa de autocontestação pelo autor.'
 },f.now+3600000,f.provider),e=>e.code==='SELF_CONTESTATION_DENIED');

 // Another director contests within deadline -> suspends publication exclusively for this update
 const contest1=await execNorm(db,'UID_RH',{
  action:'NORM_UPDATE_CONTEST',boardId:f.boardId,updateId,expectedUpdateRevision:upd1.revision,contentHash:upd1.contentHash,reason:'Anexo II com numeração de página desalinhada no PDF enviado.'
 },f.now+3600000,f.provider);
 a.equal(contest1.execute.updateState,'CONTESTED');
 // Automation refuses to publish contested update even after original deadline!
 const blockedPub=await runUpdate({db,updateId,hooks:{clock:()=>upd1.conference.endsAt+1000}});
 a.equal(blockedPub.published.result.state,'SUSPENDED_CONTESTED');

 // Resolution with REVISE_CONTENT -> proposalRevision 2, old revision archived, deadline restarted
 const resolveTime=f.now+86400000;
 const upd2=f.docs['institutionalNormUpdates/'+updateId];
 const revRes=await execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_RESOLVE',boardId:f.boardId,updateId,expectedUpdateRevision:upd2.revision,
  resolutionMode:'REVISE_CONTENT',
  basis:'Ajuste confirmado em alinhamento da Diretoria',
  rationale:'Substituído PDF com numeração corrigida preservando o texto aprovado.',
  summary:'Incorporação da reforma regimental aprovada em 26/11/2026 (PDF revisado).',
  officialPdf:{name:pdf2.name,mime:pdf2.mime,base64:pdf2.base64,sha256:pdf2.sha256,origin:pdf2.origin,caption:'Regimento V3 rev2'},
  minutesEvidence:null,approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',targetVersionLabel:'V3',
  publicUrl:'https://drive.google.com/file/d/SYN_REG_20261126_R2/view'
 },resolveTime,f.provider);
 a.equal(revRes.execute.updateState,'IN_CONFERENCE');
 a.equal(revRes.execute.proposalRevision,2);
 a(revRes.execute.conferenceEndsAt>upd1.conference.endsAt);
 a.equal(f.docs['institutionalNormUpdates/'+updateId].revisionsHistory.length,1);

 // Contestation AFTER deadline expires -> CONFERENCE_EXPIRED!
 const upd3=f.docs['institutionalNormUpdates/'+updateId];
 await a.rejects(execNorm(db,'UID_RH',{
  action:'NORM_UPDATE_CONTEST',boardId:f.boardId,updateId,expectedUpdateRevision:upd3.revision,contentHash:upd3.contentHash,reason:'Contestação tardia após encerramento do prazo.'
 },upd3.conference.endsAt,f.provider),e=>e.code==='CONFERENCE_EXPIRED');

 // Simulate partial failure: Phase 1 commits, Phase 2 (outbox) throws once, then recovers idempotently!
 let failOnce=true;
 await a.rejects(runUpdate({db,updateId,hooks:{
  clock:()=>upd3.conference.endsAt+60000,
  beforeOutboxCommit:async()=>{if(failOnce){failOnce=false;throw Object.assign(Error('SIMULATED_PARTIAL_OUTBOX_FAILURE'),{code:'SERVICE_UNAVAILABLE'});}}
 }}),e=>e.code==='SERVICE_UNAVAILABLE');

 // Phase 1 committed atomically (version + publicDocuments), outbox still PENDING
 const publishedVerId='REGIMENTO_GEAPA_V3_20261126';
 const v3=f.docs['institutionalNormVersions/'+publishedVerId];
 a(v3);
 a.equal(v3.approvedOn,'2026-11-26');
 a.equal(v3.effectiveFrom,'2026-11-26'); // NOT artificially altered to publication date!
 a(v3.publishedAt>Date.parse('2026-11-26T23:59:59-04:00')); // Vigencia anterior a publicacao!
 a.equal(v3.operationalIntegration.integrated,false); // No auto business-rule activation!
 a.equal(v3.appliesToEnrollment,false); // Documentary publication never auto-activates enrollment!
 // Sealed historical version document remains 100% immutable; succession tracked on instrument!
 a.equal(f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514'].status,'CURRENT');
 a.equal(f.docs['institutionalNormInstruments/REGIMENTO_GEAPA'].supersededVersions['REGIMENTO_2026_OFICIAL_20260514'].supersededByVersionId,publishedVerId);
 const pubDoc=f.docs['publicDocuments/REGIMENTO_GEAPA'];
 a.equal(pubDoc.status,'VIGENTE');
 a.equal(pubDoc.versionLabel,'V3');
 a.equal(pubDoc.pendingEffectiveUpdate,null);
 a.equal(pubDoc.historicalVersions.length,1);
 a.equal(pubDoc.historicalVersions[0].versionId,'REGIMENTO_2026_OFICIAL_20260514');
 // Public projection NEVER leaks private contestations or Ata!
 a.equal(JSON.stringify(pubDoc).includes('numeração de página'),false);
 a.equal(JSON.stringify(pubDoc).includes('ATA_20261126'),false);

 // Recovery via runDue finishes Phase 2 outbox without re-publishing!
 const recovered=await runDue({db,hooks:{clock:()=>upd3.conference.endsAt+120000}});
 a(recovered.some(r=>r.kind==='OUTBOX'&&r.state==='COMPLETED'));
 // Re-running publish & deliverOutbox is strictly idempotent
 const replayPub=await runUpdate({db,updateId,hooks:{clock:()=>upd3.conference.endsAt+180000}});
 a.equal(replayPub.published.result.replay,true);
 a.equal(replayPub.outbox.result.replay,true);

 // Member sees pending norm notice in Central de Notificacoes V1 & can read WITHOUT being blocked!
 const memRead1=await readAct({db,auth:makeAuth('UID_MEM',f.now),appCheck,token:'syn',appCheckToken:'syn',origin:ORIGIN,body:{action:'actRead',request:{route:'/meu-vinculo/notificacoes',params:{}}}});
 a.equal(memRead1.result.data.pendingNormNotices.length,1);
 const noticeId=memRead1.result.data.pendingNormNotices[0].noticeId;
 a(memRead1.result.data.items.some(i=>i.event==='NORM_PUBLISHED_MEMBER'));
 // Member records individual, idempotent "Tomei ciencia"
 const ack1=await readAct({db,auth:makeAuth('UID_MEM',f.now),appCheck,token:'syn',appCheckToken:'syn',origin:ORIGIN,body:{action:'actRead',request:{route:'/meu-vinculo/notificacoes/leitura',params:{action:'ACKNOWLEDGE_NORM',noticeId}}}});
 a.equal(ack1.result.data.acknowledgedNotice.replay,false);
 a.equal(ack1.result.data.acknowledgedNotice.meaning,'ACKNOWLEDGMENT_NOT_APPROVAL_OR_WAIVER');
 a.equal(ack1.result.data.pendingNormNotices,undefined);
 // Idempotent replay preserves original timestamp
 const ack2=await readAct({db,auth:makeAuth('UID_MEM',f.now+5000),appCheck,token:'syn',appCheckToken:'syn',origin:ORIGIN,body:{action:'actRead',request:{route:'/meu-vinculo/notificacoes/leitura',params:{action:'ACKNOWLEDGE_NORM',noticeId}}}});
 a.equal(ack2.result.data.acknowledgedNotice.replay,true);
 a.equal(ack2.result.data.acknowledgedNotice.at,ack1.result.data.acknowledgedNotice.at);

 // Private BOARD_RESTRICTED Ata: Director can download; Member cannot!
 const ataFileId=v3.minutesEvidence.file.fileId;
 const dlDir=await manageNorms({db,auth:makeAuth('UID_RH',f.now),appCheck,token:'syn',appCheckToken:'syn',origin:ORIGIN,body:{action:'institutionalNormAttachment',request:{sourceKind:'VERSION',id:publishedVerId,fileId:ataFileId}},hooks:{clock:()=>f.now,pdfProvider:f.provider}});
 a.equal(dlDir.result.sha256,ata.sha256);
 await a.rejects(manageNorms({db,auth:makeAuth('UID_MEM',f.now),appCheck,token:'syn',appCheckToken:'syn',origin:ORIGIN,body:{action:'institutionalNormAttachment',request:{sourceKind:'VERSION',id:publishedVerId,fileId:ataFileId}},hooks:{clock:()=>f.now,pdfProvider:f.provider}}),e=>['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code));
});

test('6. Future effectiveFrom, initial Norma Complementar registration, resolution without content change, and formal revocation',async()=>{
 const f=makeFixture(),db=makeMemoryDb(f.docs);
 const ncPdf=makePdf('NC_03_2026_V1'),ncAta=makePdf('ATA_NC_03_2026'),revAta=makePdf('ATA_REV_NC_03');

 // Register brand new Norma Complementar with FUTURE effectiveFrom (2027-01-15)
 const reg=await execNorm(db,'UID_ADMIN',{
  action:'NORM_INSTRUMENT_REGISTER',boardId:f.boardId,instrumentId:'NC_03_2026',kind:'NORMA_COMPLEMENTAR',
  code:'NC-03/2026',title:'Norma Complementar nº 03/2026 — Eventos',description:'Disciplina eventos externos do GEAPA.',
  publicAccess:'PUBLIC',publicOrder:2,targetVersionLabel:'V1',
  summary:'Criação da NC 03/2026 aprovada pela Diretoria com vigência futura.',
  approvedOn:'2026-11-28',effectiveFrom:'2027-01-15',
  officialPdf:{name:ncPdf.name,mime:ncPdf.mime,base64:ncPdf.base64,sha256:ncPdf.sha256,origin:ncPdf.origin,caption:'NC 03'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ncAta.name,mime:ncAta.mime,base64:ncAta.base64,sha256:ncAta.sha256,origin:ncAta.origin,caption:'Ata NC 03'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_NC_03_V1/view',requiresMemberAcknowledgment:true
 },f.now,f.provider);

 // Director contests, then resolved WITHOUT content change (restarts full conference!)
 const u1=f.docs['institutionalNormUpdates/'+reg.execute.updateId];
 await execNorm(db,'UID_COM',{action:'NORM_UPDATE_CONTEST',boardId:f.boardId,updateId:u1.id,expectedUpdateRevision:u1.revision,contentHash:u1.contentHash,reason:'Dúvida sobre a data de início da vigência futura.'},f.now+1000,f.provider);
 const u2=f.docs['institutionalNormUpdates/'+u1.id];
 const resNoChange=await execNorm(db,'UID_PRES',{action:'NORM_UPDATE_RESOLVE',boardId:f.boardId,updateId:u2.id,expectedUpdateRevision:u2.revision,resolutionMode:'RESUME_WITHOUT_CONTENT_CHANGE',basis:'Confirmação em ata da Diretoria',rationale:'Data 15/01/2027 confirmada conforme deliberação original.'},f.now+7200000,f.provider);
 a.equal(resNoChange.execute.updateState,'IN_CONFERENCE');
 a.equal(resNoChange.execute.proposalRevision,1); // Content unchanged, contestation preserved with resolution!
 a.equal(f.docs['institutionalNormUpdates/'+u1.id].contestations[0].status,'RESOLVED_NO_CONTENT_CHANGE');

 // Auto-publish after restarted deadline
 const pub=await runUpdate({db,updateId:u1.id,hooks:{clock:()=>resNoChange.execute.conferenceEndsAt+1000}});
 a.equal(pub.published.result.state,'COMPLETED');
 const pubDoc=f.docs['publicDocuments/NC_03_2026'];
 a.equal(pubDoc.status,'VIGENCIA_FUTURA'); // Not prematurely marked VIGENTE!
 a.equal(pubDoc.effectiveFrom,'2027-01-15');
 a.equal(f.docs['institutionalNormInstruments/NC_03_2026'].currentVersionId,null); // Future effective!

 // Also test future successor on existing VIGENTE instrument (REGIMENTO_GEAPA -> upcomingVersion!)
 const futPdf=makePdf('REG_FUTURO'),futAta=makePdf('ATA_REG_FUTURO');
 const futSub=await execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'NORMATIVE',operationKind:'NORMATIVE_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'V4',summary:'Alteração regimental com início de vigência programado para 2027.',
  approvedOn:'2026-11-30',effectiveFrom:'2027-02-01',
  officialPdf:{name:futPdf.name,mime:futPdf.mime,base64:futPdf.base64,sha256:futPdf.sha256,origin:futPdf.origin,caption:'Reg V4'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:futAta.name,mime:futAta.mime,base64:futAta.base64,sha256:futAta.sha256,origin:futAta.origin,caption:'Ata V4'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_REG_V4/view',requiresMemberAcknowledgment:true
 },f.now,f.provider);
 await runUpdate({db,updateId:futSub.execute.updateId,hooks:{clock:()=>futSub.execute.conferenceEndsAt+1000}});
 const regPub=f.docs['publicDocuments/REGIMENTO_GEAPA'];
 a.equal(regPub.status,'VIGENTE');
 a.equal(regPub.versionLabel,'V2'); // Current stays V2 until 2027-02-01!
 a.equal(regPub.upcomingVersion.versionLabel,'V4');
 a.equal(regPub.upcomingVersion.effectiveFrom,'2027-02-01');

 // Formal revocation of NC_03_2026 (requires Ata & conference!)
 const revSub=await execNorm(db,'UID_PRES',{
  action:'NORM_INSTRUMENT_REVOKE',boardId:f.boardId,instrumentId:'NC_03_2026',expectedInstrumentRevision:f.docs['institutionalNormInstruments/NC_03_2026'].revision,
  summary:'Revogação integral da NC 03/2026 por decisão da Diretoria.',
  approvedOn:'2026-11-30',effectiveFrom:'2026-11-30',
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:revAta.name,mime:revAta.mime,base64:revAta.base64,sha256:revAta.sha256,origin:revAta.origin,caption:'Ata Revogacao'},accessLevel:'BOARD_RESTRICTED'},
  requiresMemberAcknowledgment:true
 },f.now+10000,f.provider);
 await runUpdate({db,updateId:revSub.execute.updateId,hooks:{clock:()=>revSub.execute.conferenceEndsAt+1000}});
 a.equal(f.docs['institutionalNormInstruments/NC_03_2026'].lifecycleState,'REVOKED');
 a.equal(f.docs['publicDocuments/NC_03_2026'].status,'REVOGADA');
 a.equal(f.docs['publicDocuments/NC_03_2026'].published,false);
});

test('7. Native Firestore Emulator: real concurrency between contestation and auto-publication, lease fencing, and publicDocuments security rules',{
 skip:process.env.GEAPA_NORM_EMULATOR_TEST!=='1'
},async t=>{
 a.equal(process.env.FIRESTORE_EMULATOR_HOST,'127.0.0.1:8187');
 const db=new Firestore({projectId:DEMO});
 await fetch('http://127.0.0.1:8187/emulator/v1/projects/'+DEMO+'/databases/(default)/documents',{method:'DELETE'});
 const f=makeFixture(),provider=f.provider;
 const toFirestore=(v)=>{
  if(v&&typeof v==='object'&&typeof v.toMillis==='function')return require('@google-cloud/firestore').Timestamp.fromMillis(v.toMillis());
  if(Array.isArray(v))return v.map(toFirestore);
  if(v&&typeof v==='object')return Object.fromEntries(Object.entries(v).map(([k,x])=>[k,toFirestore(x)]));
  return v;
 };
 const seedBatch=db.batch();
 for(const [p,d] of Object.entries(f.docs))seedBatch.set(db.doc(p),toFirestore(d));
 await seedBatch.commit();

 t.after(async()=>{
  await db.terminate();
 });

 const pdf=makePdf('EMU_REG_V3'),ata=makePdf('EMU_ATA_V3');
 const sub=await execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'NORMATIVE',operationKind:'NORMATIVE_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'V3',summary:'Teste de concorrência real no Firestore Emulator.',
  approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',
  officialPdf:{name:pdf.name,mime:pdf.mime,base64:pdf.base64,sha256:pdf.sha256,origin:pdf.origin,caption:'PDF'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ata.name,mime:ata.mime,base64:ata.base64,sha256:ata.sha256,origin:ata.origin,caption:'Ata'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_EMU_V3/view',requiresMemberAcknowledgment:true
 },f.now,provider);
 const updateId=sub.execute.updateId;
 const updSnap=(await db.doc('institutionalNormUpdates/'+updateId).get()).data();

 // Race contestation (1ms before deadline) vs auto-publication (at deadline) concurrently!
 const [cRes,pRes]=await Promise.allSettled([
  execNorm(db,'UID_RH',{action:'NORM_UPDATE_CONTEST',boardId:f.boardId,updateId,expectedUpdateRevision:updSnap.revision,contentHash:updSnap.contentHash,reason:'Contestação concorrente em emulador Firestore.'},updSnap.conference.endsAt-1,provider),
  runUpdate({db,updateId,hooks:{clock:()=>updSnap.conference.endsAt}})
 ]);
 // Invariant: EITHER contest won (update is CONTESTED and NOT published) OR publish won (update is PUBLISHED and contest failed) — NEVER both!
 const finalUpd=(await db.doc('institutionalNormUpdates/'+updateId).get()).data();
 a(['CONTESTED','PUBLISHED'].includes(finalUpd.state));
 if(finalUpd.state==='CONTESTED'){
  a.equal(cRes.status,'fulfilled');
  a.equal(finalUpd.publication,null);
  a(!(await db.doc('institutionalNormVersions/REGIMENTO_GEAPA_V3_20261126').get()).exists);
  // Resolve & auto-publish so we also verify live Firestore rules on publicDocuments!
  const res2=await execNorm(db,'UID_PRES',{action:'NORM_UPDATE_RESOLVE',boardId:f.boardId,updateId,expectedUpdateRevision:finalUpd.revision,resolutionMode:'RESUME_WITHOUT_CONTENT_CHANGE',basis:'Confirmação emulador',rationale:'Resolução registrada no emulador para verificação de regras públicas.'},updSnap.conference.endsAt+1000,provider);
  const pub2=await runUpdate({db,updateId,hooks:{clock:()=>res2.execute.conferenceEndsAt+1000}});
  a.equal(pub2.published.result.state,'COMPLETED');
 }else{
  a.equal(pRes.status,'fulfilled');
  a.equal(cRes.status,'rejected');
 }
 // Verify Firestore Security Rules: publicDocuments readable anonymously (200); private norm collections denied (403)!
 const root='http://127.0.0.1:8187/v1/projects/'+DEMO+'/databases/(default)/documents';
 a.equal((await fetch(root+'/publicDocuments/REGIMENTO_GEAPA')).status,200);
 a.equal((await fetch(root+'/institutionalNormUpdates/'+updateId)).status,403);
 a.equal((await fetch(root+'/institutionalNormVersions/REGIMENTO_GEAPA_V3_20261126')).status,403);
 a.equal((await fetch(root+'/institutionalNormUpdateControl/current')).status,403);

 // Reconcile historical v1 version without publishedAt under real Firestore Store.evaluate + live Date.now() (must not trigger READ_DISCOVERY_LIMIT).
 await Promise.all([
  db.doc('institutionalNormVersions/NC01_SYN_V1').set({
   schemaVersion:'institutional-norm-version-v1',id:'NC01_SYN_V1',instrumentId:'NC01_SYN',
   revision:1,version:'OFICIAL_20251002',status:'CURRENT',approvedOn:'2025-10-02',effectiveFrom:'2025-10-02',
   approvalRef:'APR_REG_20260514',publicUrl:'https://drive.google.com/file/d/SYN_NC01_EMU/view',publicSummary:'NC01 histórica sem publishedAt.'
  }),
  db.doc('institutionalNormInstruments/NC01_SYN').set({
   schemaVersion:'institutional-norm-instrument-v1',id:'NC01_SYN',revision:1,kind:'NORMA_COMPLEMENTAR',code:'NC-01/2025',
   number:'01',year:2025,officialDenomination:'Norma Complementar nº 01/2025',title:'Norma Complementar nº 01/2025 — Frequência e vínculo',
   shortName:'Norma Complementar nº 01/2025 — Frequência e vínculo',description:'NC01.',publicAccess:'PUBLIC',publicOrder:2,lifecycleState:'ACTIVE',
   currentVersionId:'NC01_SYN_V1',latestPublishedVersionId:'NC01_SYN_V1',versionIds:['NC01_SYN_V1'],activeUpdateId:null,
   editorialOverlays:{},supersededVersions:{},replacedInstrumentIds:[],metadataHistory:[],replacedByInstrumentId:null,replacement:null,revocation:null,
   createdAt:Date.now()-10000,updatedAt:Date.now()-10000
  }),
  db.doc('institutionalNormInstruments/index').set({schemaVersion:'institutional-norm-instrument-index-v1',revision:9,instrumentIds:['REGIMENTO_GEAPA','NC01_SYN'],updateIds:[]})
 ]);
 const emuNow=Date.now();
 await db.doc('institutionalNormUpdateControl/current').update({startsAt:emuNow-60000,expiresAt:emuNow+3600000});
 const emuDue1=await runDue({db});
 a.equal(emuDue1.find(r=>r.instrumentId==='NC01_SYN')?.state,'COMPLETED');
 const emuNcPub=(await db.doc('publicDocuments/NC01_SYN').get()).data();
 a.equal(emuNcPub.publishedAt,0);
 const emuDue2=await runDue({db});
 a.deepEqual(emuDue2,[]);
});

test('8. Consumer compatibility: sealed v1 hashes survive editorial + normative updates for Enrollment, Board Effects, and Documentary Links; v2 opt-in works without auto-activation',async()=>{
 const f=makeFixture(),db=makeMemoryDb(f.docs);
 // Upgrade fixture's v1 baseline to exact production v1 shape consumed by 107_member_enrollment_commands & 108_member_board_effects
 const v1Norm={
  schemaVersion:'institutional-norm-version-v1',
  id:'REGIMENTO_2026_OFICIAL_20260514',versionId:'REGIMENTO_2026_OFICIAL_20260514',
  instrumentId:'REGIMENTO_GEAPA',revision:1,version:'V2',
  officialDenomination:'2ª Versão Promulgada em: 14/05/2026',
  status:'CURRENT',appliesToEnrollment:true,
  approvedOn:'2026-05-14',effectiveFrom:'2026-05-14',
  approvalRef:'APR_REG_20260514',immutableVersionRef:'REF_REG_20260514',
  pdfUrl:'https://drive.google.com/file/d/SYN_REG_V2/view',
  publicUrl:'https://drive.google.com/file/d/SYN_REG_V2/view',
  officialFile:f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514'].officialFile
 };
 const v1Approval={
  schemaVersion:'institutional-norm-approval-v1',
  id:'APR_REG_20260514',normId:'REGIMENTO_2026_OFICIAL_20260514',
  version:'V2',active:true,approvedOn:'2026-05-14',effectiveFrom:'2026-05-14',
  immutableVersionRef:'REF_REG_20260514',formalReference:'ATA_20260514_V2'
 };
 f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514']=v1Norm;
 f.docs['institutionalNormApprovals/APR_REG_20260514']=v1Approval;
 f.docs['memberOperationalConfig/enrollmentTerms']={
  schemaVersion:'member-enrollment-terms-v1',enabled:true,revision:1,
  normTermVersion:'TERM_2026_V1',normVersionIds:['REGIMENTO_2026_OFICIAL_20260514']
 };

 const domain=createDomain(raw=>{const x=JSON.parse(raw);return x.kind==='pilotConfig'?JSON.stringify({root:'',shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}}):'null';});
 const hashOf=v=>JSON.parse(domain.run('(v)=>f4Core_().hash(f4Firestore_().encode(v))',v));
 const v1HashBefore=hashOf(v1Norm),appHashBefore=hashOf(v1Approval);

 // Seed a sealed member-board-effect-basis-v1 pinning exact v1 norm & approval hashes (as in 108_member_board_effects.gs)
 const basis={
  schemaVersion:'member-board-effect-basis-v1',boardId:f.boardId,types:['DIRECTOR_APPOINTMENT'],
  normativeReferences:[{path:'institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514',sha256:v1HashBefore,approvalHash:appHashBefore}],
  termUnits:[{termId:'TERM_SYN_2026',semesterUnits:2}],allowedRoleIds:['ROLE_ADMIN'],
  advisorRoleByScope:{ADMINISTRACAO:'ROLE_ADV',TEMPORARY_SCOPE:'EVENTOS'},
  electronicProcedureEnabled:true,exceptionProcedureHashes:[],communicationProcedureHashes:[],sourceHash:'a'.repeat(64)
 };
 const basisHash=JSON.parse(domain.run('(x)=>f4Core_().hash(x)',basis));
 f.docs['memberEvidenceContents/'+basisHash]=basis;
 // Attestation verified BEFORE 2026-11-26 succession (previously initiated transitional basis!)
 const preSuccessionVerifiedAt=Date.parse('2026-11-20T12:00:00-04:00');
 f.docs['memberEvidenceAttestations/EV_BASIS_SYN']={
  schemaVersion:'member-evidence-attestation-v13',id:'EV_BASIS_SYN',revision:1,active:true,
  kind:'BOARD_DECISION',holderId:f.boardId,linkId:null,effect:'BOARD_PROCEDURE_BASIS',
  effectiveDate:'2026-01-01',issuerRef:'SYN_ISSUER',approvalRef:'SYN_APPROVAL',
  targetResourceIds:['memberGovernanceBoards/'+f.boardId],contentHash:basisHash,
  verifiedAt:Timestamp.fromMillis(preSuccessionVerifiedAt),expiresAt:Timestamp.fromMillis(f.now+90*86400000)
 };
 // Brand-new attestation verified AFTER 2026-11-26 succession pointing to superseded May 14 version!
 f.docs['memberEvidenceAttestations/EV_BASIS_POST_SUCCESSION']={
  schemaVersion:'member-evidence-attestation-v13',id:'EV_BASIS_POST_SUCCESSION',revision:1,active:true,
  kind:'BOARD_DECISION',holderId:f.boardId,linkId:null,effect:'BOARD_PROCEDURE_BASIS',
  effectiveDate:'2026-11-27',issuerRef:'SYN_ISSUER',approvalRef:'SYN_APPROVAL',
  targetResourceIds:['memberGovernanceBoards/'+f.boardId],contentHash:basisHash,
  verifiedAt:Timestamp.fromMillis(Date.parse('2026-11-27T12:00:00-04:00')),expiresAt:Timestamp.fromMillis(f.now+90*86400000)
 };

 // 1) Run Editorial Update on REGIMENTO_GEAPA -> auto-publish
 const pdfEd=makePdf('COMPAT_EDITORIAL_R2');
 const subEd=await execNorm(db,'UID_ADMIN',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'EDITORIAL',operationKind:'EDITORIAL_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'',summary:'Ajuste editorial compatível com consumidores legados.',
  approvedOn:null,effectiveFrom:null,officialPdf:{name:pdfEd.name,mime:pdfEd.mime,base64:pdfEd.base64,sha256:pdfEd.sha256,origin:pdfEd.origin,caption:'Ed'},
  minutesEvidence:null,publicUrl:'https://drive.google.com/file/d/SYN_COMPAT_ED2/view'
 },f.now,f.provider);
 await runUpdate({db,updateId:subEd.execute.updateId,hooks:{clock:()=>subEd.execute.conferenceEndsAt+1000}});

 // 2) Run Normative Update preserving official denomination "2ª Versão Promulgada em: 14/05/2026 · Última Atualização em: 26/11/2026"
 const pdfNov=makePdf('REGIMENTO_OFICIAL_20261126'),ataNov=makePdf('ATA_OFICIAL_20261126');
 const officialDenom='2ª Versão Promulgada em: 14/05/2026 · Última Atualização em: 26/11/2026';
 const subNov=await execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',
  expectedInstrumentRevision:f.docs['institutionalNormInstruments/REGIMENTO_GEAPA'].revision,
  nature:'NORMATIVE',operationKind:'NORMATIVE_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'V2_20261126',officialDenomination:officialDenom,
  summary:'Incorporação das alterações regimentais aprovadas em Assembleia Extraordinária de 26/11/2026.',
  approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',
  officialPdf:{name:pdfNov.name,mime:pdfNov.mime,base64:pdfNov.base64,sha256:pdfNov.sha256,origin:pdfNov.origin,caption:'Regimento 26/11/2026'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ataNov.name,mime:ataNov.mime,base64:ataNov.base64,sha256:ataNov.sha256,origin:ataNov.origin,caption:'Ata 26/11/2026'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_REG_20261126/view'
 },f.now+5000,f.provider);
 // While in conference, superseded May edition MUST NOT be shown as unequivocally current on publicDocuments!
 const pubDuringConf=f.docs['publicDocuments/REGIMENTO_GEAPA'];
 a(pubDuringConf.pendingEffectiveUpdate);
 a.equal(pubDuringConf.pendingEffectiveUpdate.effectiveFrom,'2026-11-26');
 a.equal(pubDuringConf.pendingEffectiveUpdate.officialDenomination,officialDenom);
 // Auto-publish after deadline
 const pubNov=await runUpdate({db,updateId:subNov.execute.updateId,hooks:{clock:()=>subNov.execute.conferenceEndsAt+1000}});
 const newVerId=pubNov.published.result.publishedVersionId;
 a.equal(newVerId,'REGIMENTO_GEAPA_V2_20261126_20261126');
 // Official denomination preserved verbatim without auto-renumbering to "3ª Versão"!
 a.equal(f.docs['institutionalNormVersions/'+newVerId].officialDenomination,officialDenom);
 a.equal(f.docs['publicDocuments/REGIMENTO_GEAPA'].officialDenomination,officialDenom);
 a.equal(f.docs['publicDocuments/REGIMENTO_GEAPA'].officialSha256,pdfNov.sha256);
 a.equal(f.docs['publicDocuments/REGIMENTO_GEAPA'].officialFileIntegrity.custodyVerifiedByCore,true);
 a.equal(f.docs['publicDocuments/REGIMENTO_GEAPA'].officialFileIntegrity.externalUrlBytesVerified,false);
 a.equal(f.docs['publicDocuments/REGIMENTO_GEAPA'].officialFileIntegrity.correspondenceStatus,'EXTERNAL_URL_DECLARED_UNVERIFIED_BYTES');
 a.equal(f.docs['publicDocuments/REGIMENTO_GEAPA'].publicUrlIntegrity,undefined);
 a.equal(f.docs['publicDocuments/REGIMENTO_GEAPA'].pendingEffectiveUpdate,null);

 // 3) PROVE sealed v1 hash did NOT drift after BOTH editorial and normative updates!
 a.equal(hashOf(f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514']),v1HashBefore);
 a.equal(hashOf(f.docs['institutionalNormApprovals/APR_REG_20260514']),appHashBefore);

 // 4) PROVE shared canonical resolver & 202_institutional_norms recognize succession cleanly!
 const memDomain=createDomain(raw=>{
  const x=JSON.parse(raw);
  if(x.kind==='pilotConfig')return JSON.stringify({root:'',shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});
  return 'null';
 });
 const runWithDocs=(expr,arg)=>{
  const plainDocs={};
  for(const [k,v] of Object.entries(f.docs)){
   plainDocs[k]=v;
  }
  const serialize=(v)=>{
   if(v&&typeof v==='object'&&typeof v.toMillis==='function')return {__ts:v.toMillis()};
   if(Array.isArray(v))return v.map(serialize);
   if(v&&typeof v==='object')return Object.fromEntries(Object.entries(v).map(([k,x])=>[k,serialize(x)]));
   return v;
  };
  return JSON.parse(memDomain.run('(p)=>{const rev=v=>{if(v&&typeof v==="object"&&!Array.isArray(v)&&Object.keys(v).length===1&&Number.isSafeInteger(v.__ts))return f4Firestore_().Timestamp.fromMillis(v.__ts);if(Array.isArray(v))return v.map(rev);if(v&&typeof v==="object"){const o={};for(const [k,x] of Object.entries(v))o[k]=rev(x);return o;}return v;};const docs=rev(p.docs);const get=path=>docs[path]||null;return ('+expr+')(get,p.arg);}',{docs:serialize(plainDocs),arg}));
 };

 const oldResolved=runWithDocs('(get,x)=>f4InstitutionalNormManagement_().resolveVersionStatus(get,"REGIMENTO_2026_OFICIAL_20260514",x.now)',{now:f.now+10000});
 a.equal(oldResolved.isCurrent,false);
 a.equal(oldResolved.superseded,true);
 a.equal(oldResolved.validityState,'HISTORICA');
 a.equal(oldResolved.supersededEffectiveFrom,'2026-11-26');
 a.equal(oldResolved.supersededByVersionId,newVerId);

 const newResolved=runWithDocs('(get,x)=>f4InstitutionalNormManagement_().resolveVersionStatus(get,x.id,x.now)',{id:newVerId,now:f.now+10000});
 a.equal(newResolved.isCurrent,true);
 a.equal(newResolved.validityState,'VIGENTE');

 // 202_institutional_norms.index recognizes superseded REG-2026 as current:false, historical:true (consultable as history, not current!)
 const normIdx=runWithDocs('(get,x)=>f4InstitutionalNorms_().index({norms:get("institutionalDirectory/norms")},get,x.now)',{now:f.now+10000});
 const reg2026Row=normIdx.versions.find(x=>x.id==='REG-2026');
 a.equal(reg2026Row.current,false);
 a.equal(reg2026Row.superseded,true);
 a.equal(reg2026Row.validityState,'HISTORICA');

 // 5) PROVE 107_member_enrollment_commands.catalog:
 //    a) Existing v1 enrollmentTerms stays operational during transition (no indiscriminate breakage)
 const enrollV1=runWithDocs('(get,x)=>f4MemberEnrollmentCommands_().catalog(get,x.now)',{now:f.now+10000});
 a.equal(enrollV1.norms.length,1);
 a.equal(enrollV1.norms[0].versionId,'REGIMENTO_2026_OFICIAL_20260514');

 //    b) Listing newly published v2 WITHOUT explicit adoptedNorms pin FAILS CLOSED (appliesToEnrollment stays false!)
 const v2Doc=f.docs['institutionalNormVersions/'+newVerId];
 const v2App=f.docs['institutionalNormApprovals/'+v2Doc.approvalRef];
 const v2SealedHash=hashOf(v2Doc),v2AppHash=hashOf(v2App);
 f.docs['memberOperationalConfig/enrollmentTerms']={...f.docs['memberOperationalConfig/enrollmentTerms'],normVersionIds:[newVerId]};
 a.throws(()=>runWithDocs('(get,x)=>f4MemberEnrollmentCommands_().catalog(get,x.now)',{now:f.now+10000}),/ACCESS_REVOKED/);

 //    c) Explicit operational adoption via enrollmentTerms.adoptedNorms adopts sealed v2 WITHOUT EVER MUTATING institutionalNormVersions/{newVerId}!
 f.docs['memberOperationalConfig/enrollmentTerms']={
  ...f.docs['memberOperationalConfig/enrollmentTerms'],
  normVersionIds:[newVerId],
  adoptedNorms:[{versionId:newVerId,sha256:v2SealedHash,approvalHash:v2AppHash}]
 };
 const enrollV2=runWithDocs('(get,x)=>f4MemberEnrollmentCommands_().catalog(get,x.now)',{now:f.now+10000});
 a.equal(enrollV2.norms[0].versionId,newVerId);
 a.equal(f.docs['institutionalNormVersions/'+newVerId].appliesToEnrollment,false); // Sealed doc UNTOUCHED!
 a.equal(hashOf(f.docs['institutionalNormVersions/'+newVerId]),v2SealedHash); // Zero hash drift!

 //    d) Tampered sha256 in adoptedNorms FAILS CLOSED!
 f.docs['memberOperationalConfig/enrollmentTerms'].adoptedNorms[0].sha256='0'.repeat(64);
 a.throws(()=>runWithDocs('(get,x)=>f4MemberEnrollmentCommands_().catalog(get,x.now)',{now:f.now+10000}),/ACCESS_REVOKED/);

 // 6) PROVE 108_member_board_effects.basis distinguishes previously verified transitional bases vs NEW bases after succession!
 //    a) Previously verified basis (2026-11-20 < 2026-11-26) STILL PASSES within its bounded expiresAt window!
 const boardEffectsTransitional=runWithDocs('(get,x)=>f4MemberBoardEffects_().basis(get,{boardProcedures:{effectEvidenceByType:{DIRECTOR_APPOINTMENT:"EV_BASIS_SYN"}}},{type:"DIRECTOR_APPOINTMENT",boardId:x.boardId,rule:"SIMPLE"},x.now)',{boardId:f.boardId,now:f.now+10000});
 a.equal(boardEffectsTransitional.ref,'EV_BASIS_SYN');
 a.equal(boardEffectsTransitional.contentHash,basisHash);

 //    b) NEW basis verified AFTER succession (2026-11-27 >= 2026-11-26) pointing to superseded May 14 version FAILS CLOSED!
 a.throws(()=>runWithDocs('(get,x)=>f4MemberBoardEffects_().basis(get,{boardProcedures:{effectEvidenceByType:{DIRECTOR_APPOINTMENT:"EV_BASIS_POST_SUCCESSION"}}},{type:"DIRECTOR_APPOINTMENT",boardId:x.boardId,rule:"SIMPLE"},x.now)',{boardId:f.boardId,now:f.now+10000}),/M13_ACT_INVALID/);
});

test('9. Mandatory member communication derived by Core, PUBLIC_URL_CORRESPONDENCE_CONFLICT, calendar immutability, and contestation resolution invariants',async()=>{
 const f=makeFixture(),db=makeMemoryDb(f.docs);
 const pdf1=makePdf('NORM_PDF_1'),ata1=makePdf('NORM_ATA_1');

 // Reject operator trying to suppress mandatory member communication on a normative update!
 await a.rejects(execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'NORMATIVE',operationKind:'NORMATIVE_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'V3',summary:'Tentativa de omitir comunicação obrigatória aos membros.',
  approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',
  officialPdf:{name:pdf1.name,mime:pdf1.mime,base64:pdf1.base64,sha256:pdf1.sha256,origin:pdf1.origin,caption:'PDF'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ata1.name,mime:ata1.mime,base64:ata1.base64,sha256:ata1.sha256,origin:ata1.origin,caption:'Ata'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_NEW_PDF/view',requiresMemberAcknowledgment:false
 },f.now,f.provider),e=>e.code==='COMMAND_PAYLOAD_INVALID');

 // Reject operator trying to force member acknowledgment on an editorial update!
 await a.rejects(execNorm(db,'UID_ADMIN',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'EDITORIAL',operationKind:'EDITORIAL_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'',summary:'Ajuste editorial não deve exigir ciência dos membros.',
  approvedOn:null,effectiveFrom:null,
  officialPdf:{name:pdf1.name,mime:pdf1.mime,base64:pdf1.base64,sha256:pdf1.sha256,origin:pdf1.origin,caption:'PDF'},
  minutesEvidence:null,publicUrl:'https://drive.google.com/file/d/SYN_ED_NEW/view',requiresMemberAcknowledgment:true
 },f.now,f.provider),e=>e.code==='COMMAND_PAYLOAD_INVALID');

 // Reject reusing the exact same external publicUrl when the official PDF bytes changed!
 await a.rejects(execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'NORMATIVE',operationKind:'NORMATIVE_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'V3',summary:'Novo PDF reutilizando erroneamente a URL da versão anterior.',
  approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',
  officialPdf:{name:pdf1.name,mime:pdf1.mime,base64:pdf1.base64,sha256:pdf1.sha256,origin:pdf1.origin,caption:'PDF'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ata1.name,mime:ata1.mime,base64:ata1.base64,sha256:ata1.sha256,origin:ata1.origin,caption:'Ata'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_REG_V2/view'
 },f.now,f.provider),e=>e.code==='PUBLIC_URL_CORRESPONDENCE_CONFLICT');

 // Submit validly omitting requiresMemberAcknowledgment -> Core derives true automatically!
 const sub=await execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'NORMATIVE',operationKind:'NORMATIVE_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'V2_20261126',officialDenomination:'2ª Versão Promulgada em: 14/05/2026 · Última Atualização em: 26/11/2026',
  summary:'Submissão com comunicação derivada pelo Core e preservação do calendário.',
  approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',
  officialPdf:{name:pdf1.name,mime:pdf1.mime,base64:pdf1.base64,sha256:pdf1.sha256,origin:pdf1.origin,caption:'PDF'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ata1.name,mime:ata1.mime,base64:ata1.base64,sha256:ata1.sha256,origin:ata1.origin,caption:'Ata'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_CORRESP_OK/view'
 },f.now,f.provider);
 const updId=sub.execute.updateId;
 const origDeadline=f.docs['institutionalNormUpdates/'+updId].conference.endsAt;
 const origCalHash=f.docs['institutionalNormUpdates/'+updId].conference.calendarRef.calendarHash;
 a.equal(f.docs['institutionalNormUpdates/'+updId].requiresMemberAcknowledgment,true);

 // Mutate holidays in control AFTER submission -> MUST NOT silently alter in-flight conference deadline!
 f.docs['institutionalNormUpdateControl/current'].holidays=['2026-12-01','2026-12-02','2026-12-03'];
 f.docs['institutionalNormUpdateControl/current'].revision+=1;
 // Auto-publish at exact original deadline STILL triggers despite later calendar change!
 const waitBefore=await runUpdate({db,updateId:updId,hooks:{clock:()=>origDeadline-1}});
 a.equal(waitBefore.published.result.state,'WAITING');
 a.equal(f.docs['institutionalNormUpdates/'+updId].conference.endsAt,origDeadline);
 a.equal(f.docs['institutionalNormUpdates/'+updId].conference.calendarRef.calendarHash,origCalHash);

 // Contest & resolve WITHOUT content change -> archives conferenceHistory, preserves file hash & proposalRevision=1, restarts full 3 business days using NEW calendar!
 const uCont=f.docs['institutionalNormUpdates/'+updId];
 await execNorm(db,'UID_RH',{action:'NORM_UPDATE_CONTEST',boardId:f.boardId,updateId:updId,expectedUpdateRevision:uCont.revision,contentHash:uCont.contentHash,reason:'Conferência de dispositivo na ata.'},f.now+1000,f.provider);
 const uAfterCont=f.docs['institutionalNormUpdates/'+updId];
 // REVISE_CONTENT with zero content changes is rejected!
 await a.rejects(execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_RESOLVE',boardId:f.boardId,updateId:updId,expectedUpdateRevision:uAfterCont.revision,
  resolutionMode:'REVISE_CONTENT',basis:'Ata reunião',rationale:'Sem alteração real de conteúdo.',
  summary:uAfterCont.summary,officialPdf:null,minutesEvidence:null,approvedOn:uAfterCont.approvedOn,effectiveFrom:uAfterCont.effectiveFrom,targetVersionLabel:uAfterCont.targetVersionLabel,officialDenomination:uAfterCont.officialDenomination,publicUrl:uAfterCont.publicUrl
 },f.now+2000,f.provider),e=>e.code==='COMMAND_PAYLOAD_INVALID');

 const resSame=await execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_RESOLVE',boardId:f.boardId,updateId:updId,expectedUpdateRevision:uAfterCont.revision,
  resolutionMode:'RESUME_WITHOUT_CONTENT_CHANGE',basis:'Deliberação da Diretoria de 30/11/2026',rationale:'Texto original conferido integralmente com a ata assinada.'
 },f.now+3000,f.provider);
 const uRes=f.docs['institutionalNormUpdates/'+updId];
 a.equal(uRes.proposalRevision,1); // NOT bumped into a fake new revision!
 a.equal(uRes.officialFile.sha256,pdf1.sha256); // Original file hash preserved!
 a.equal(uRes.conferenceHistory.length,1); // Prior conference preserved!
 a.equal(uRes.conference.cycle,2);
 a(uRes.conference.endsAt>origDeadline); // Restarted full 3 business days honoring new holidays!
 a.equal(uRes.contestations[0].resolution.meaning,'INSTITUTIONAL_RESOLUTION_RECORD_NOT_NORMATIVE_APPROVAL');
});

test('10. Automatic transition VIGENCIA_FUTURA -> VIGENTE, future REPLACEMENT & REVOCATION, newly seated director sync, and disabled-flag fail-closed',async()=>{
 const f=makeFixture(),db=makeMemoryDb(f.docs);
 const ncPdf=makePdf('NC_FUTURE_V1'),ncAta=makePdf('ATA_NC_FUTURE'),repPdf=makePdf('NC_REPL_V1'),repAta=makePdf('ATA_NC_REPL'),revAta=makePdf('ATA_NC_FUT_REV');
 // Extend control window, board, terms, functions, states, and policies to 2028 for future validity transitions
 const exp2028=Date.parse('2028-01-01T00:00:00-04:00');
 f.docs['institutionalNormUpdateControl/current'].expiresAt=exp2028;
 f.docs['memberGovernanceBoards/'+f.boardId].endDate='2028-12-31';
 for(const k of Object.keys(f.docs)){
  if(k.startsWith('memberFunctions/'))f.docs[k].endDatePlanned='2028-12-31';
  if(k.startsWith('memberGovernanceTerms/')||k.startsWith('memberGovernanceBoardTerms/'))f.docs[k].endDate='2028-12-31';
  if(k.startsWith('memberAuthzPolicies/'))f.docs[k].expiresAt=Timestamp.fromMillis(exp2028);
  if(k.startsWith('memberCurrentStates/'))f.docs[k].validUntil=Timestamp.fromMillis(exp2028);
 }
 f.docs['memberAuthorityControl/MEMBERS'].selfReadPolicy.expiresAt=Timestamp.fromMillis(exp2028);

 // 1) Register NC_04_2026 with FUTURE effectiveFrom = 2027-03-01
 const reg=await execNorm(db,'UID_ADMIN',{
  action:'NORM_INSTRUMENT_REGISTER',boardId:f.boardId,instrumentId:'NC_04_2026',kind:'NORMA_COMPLEMENTAR',
  code:'NC-04/2026',title:'Norma Complementar nº 04/2026',description:'Norma com vigência futura programada.',
  publicAccess:'PUBLIC',publicOrder:4,targetVersionLabel:'V1',officialDenomination:'1ª Versão (Vigência 01/03/2027)',
  summary:'Criação de norma com início de vigência futuro.',approvedOn:'2026-11-30',effectiveFrom:'2027-03-01',
  officialPdf:{name:ncPdf.name,mime:ncPdf.mime,base64:ncPdf.base64,sha256:ncPdf.sha256,origin:ncPdf.origin,caption:'NC04'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ncAta.name,mime:ncAta.mime,base64:ncAta.base64,sha256:ncAta.sha256,origin:ncAta.origin,caption:'Ata'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_NC04_V1/view'
 },f.now,f.provider);

 // 2) Seat a NEW director (PES_NEW_DIR) while NC_04_2026 is IN_CONFERENCE -> runDue notifies them WITHOUT changing endsAt!
 const origEndsAt=reg.execute.conferenceEndsAt;
 f.docs['memberIdentities/PES_NEW_DIR']={...f.docs['memberIdentities/PES_RH'],id:'PES_NEW_DIR',idPessoa:'PES_NEW_DIR',displayName:'Novo Diretor Sintético'};
 f.docs['memberLinks/LNK_PES_NEW_DIR']={...f.docs['memberLinks/LNK_PES_RH'],id:'LNK_PES_NEW_DIR',idPessoa:'PES_NEW_DIR'};
 f.docs['memberFunctions/FN_PES_NEW_DIR']={...f.docs['memberFunctions/FN_PES_RH'],id:'FN_PES_NEW_DIR',idPessoa:'PES_NEW_DIR',idVinculo:'LNK_PES_NEW_DIR',idCargo:'ROLE_COM',scopeKey:'COMUNICACAO',startDate:'2026-11-30'};
 f.docs['memberAggregateHeads/PES_NEW_DIR']={...f.docs['memberAggregateHeads/PES_RH'],id:'PES_NEW_DIR',paths:['memberIdentities/PES_NEW_DIR','memberLinks/LNK_PES_NEW_DIR','memberFunctions/FN_PES_NEW_DIR']};
 f.docs['memberAuthzSubjects/PES_NEW_DIR']={...f.docs['memberAuthzSubjects/PES_RH'],idPessoa:'PES_NEW_DIR'};
 f.docs['memberCurrentStates/PES_NEW_DIR']={...f.docs['memberCurrentStates/PES_RH'],idPessoa:'PES_NEW_DIR'};
 const syncRes=await runDue({db,hooks:{clock:()=>f.now+3600000}});
 a(syncRes.some(r=>r.kind==='SYNC_DIRECTORS'&&r.state==='COMPLETED'&&r.notified.includes('PES_NEW_DIR')),'syncRes='+JSON.stringify(syncRes));
 a(f.docs['memberNotificationIndexes/PES_NEW_DIR']?.unreadCount===1);
 a.equal(f.docs['institutionalNormUpdates/'+reg.execute.updateId].conference.endsAt,origEndsAt);

 // 3) Auto-publish on deadline (2026-12-04) -> published as VIGENCIA_FUTURA!
 await runDue({db,hooks:{clock:()=>origEndsAt+1000}});
 a.equal(f.docs['publicDocuments/NC_04_2026'].status,'VIGENCIA_FUTURA');
 a.equal(f.docs['institutionalNormInstruments/NC_04_2026'].currentVersionId,null);
 // Mandatory member notice created even for future-effective initial registration!
 a(f.docs['institutionalNormNoticeIndex/active'].noticeIds.length===1);

 // 4) Advance clock to 2027-03-01 (effectiveFrom) -> runDue AUTOMATICALLY transitions VIGENCIA_FUTURA -> VIGENTE with ZERO human intervention!
 const effectiveDay=Date.parse('2027-03-01T08:00:00-04:00');
 const trans=await runDue({db,hooks:{clock:()=>effectiveDay}});
 a(trans.some(r=>r.kind==='VALIDITY'&&r.instrumentId==='NC_04_2026'&&r.state==='COMPLETED'));
 a.equal(f.docs['publicDocuments/NC_04_2026'].status,'VIGENTE');
 a.equal(f.docs['institutionalNormInstruments/NC_04_2026'].currentVersionId,'NC_04_2026_V1_20270301');
 // Idempotent on subsequent runDue ticks!
 const trans2=await runDue({db,hooks:{clock:()=>effectiveDay+60000}});
 a(!trans2.some(r=>r.kind==='VALIDITY'&&r.instrumentId==='NC_04_2026'));

 // 5) Future REPLACEMENT of NC_04_2026 by REGIMENTO_GEAPA? No, register NC_05_2027 then submit REPLACEMENT targeting NC_04_2026 with future effectiveFrom 2027-06-01!
 const nc5=await execNorm(db,'UID_ADMIN',{
  action:'NORM_INSTRUMENT_REGISTER',boardId:f.boardId,instrumentId:'NC_05_2027',kind:'NORMA_COMPLEMENTAR',
  code:'NC-05/2027',title:'Norma Complementar nº 05/2027',description:'Substitui NC 04/2026.',
  publicAccess:'PUBLIC',publicOrder:5,targetVersionLabel:'V1',
  summary:'Registro inicial da NC 05/2027.',approvedOn:'2027-03-01',effectiveFrom:'2027-03-01',
  officialPdf:{name:repPdf.name,mime:repPdf.mime,base64:repPdf.base64,sha256:repPdf.sha256,origin:repPdf.origin,caption:'NC05'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:repAta.name,mime:repAta.mime,base64:repAta.base64,sha256:repAta.sha256,origin:repAta.origin,caption:'Ata'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_NC05_V1/view'
 },effectiveDay+120000,f.provider);
 await runDue({db,hooks:{clock:()=>nc5.execute.conferenceEndsAt+1000}});

 const repPdf2=makePdf('NC_05_V2_REPLACES_NC04');
 const repSub=await execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'NC_05_2027',
  expectedInstrumentRevision:f.docs['institutionalNormInstruments/NC_05_2027'].revision,
  nature:'NORMATIVE',operationKind:'REPLACEMENT',baseVersionId:'NC_05_2027_V1_20270301',
  replacementTargetId:'NC_04_2026',targetVersionLabel:'V2',
  summary:'Substitui integralmente a NC 04/2026 a partir de 01/06/2027.',
  approvedOn:'2027-03-10',effectiveFrom:'2027-06-01',
  officialPdf:{name:repPdf2.name,mime:repPdf2.mime,base64:repPdf2.base64,sha256:repPdf2.sha256,origin:repPdf2.origin,caption:'NC05 V2'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:repAta.name,mime:repAta.mime,base64:repAta.base64,sha256:repAta.sha256,origin:repAta.origin,caption:'Ata'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_NC05_V2/view'
 },Date.parse('2027-03-10T10:00:00-04:00'),f.provider);
 await runDue({db,hooks:{clock:()=>repSub.execute.conferenceEndsAt+1000}});
 // Before 2027-06-01: NC_04_2026 is STILL ACTIVE & VIGENTE!
 a.equal(f.docs['institutionalNormInstruments/NC_04_2026'].lifecycleState,'ACTIVE');
 a.equal(f.docs['publicDocuments/NC_04_2026'].status,'VIGENTE');
 // On 2027-06-01: automatic validity transition moves NC_04_2026 -> REPLACED (SUBSTITUIDA, published:false) AND promotes NC_05_2027 V2 -> VIGENTE with replacedInstruments lineage!
 await runDue({db,hooks:{clock:()=>Date.parse('2027-06-01T08:00:00-04:00')}});
 a.equal(f.docs['institutionalNormInstruments/NC_04_2026'].lifecycleState,'REPLACED');
 a.equal(f.docs['publicDocuments/NC_04_2026'].status,'SUBSTITUIDA');
 a.equal(f.docs['publicDocuments/NC_04_2026'].published,false);
 a.equal(f.docs['publicDocuments/NC_05_2027'].versionLabel,'V2');
 a.equal(f.docs['publicDocuments/NC_05_2027'].replacedInstruments[0].instrumentId,'NC_04_2026');

 // 6) Future REVOCATION of NC_05_2027 (effective 2027-09-01) -> stays VIGENTE before date, transitions to REVOGADA automatically on date!
 const futRev=await execNorm(db,'UID_PRES',{
  action:'NORM_INSTRUMENT_REVOKE',boardId:f.boardId,instrumentId:'NC_05_2027',
  expectedInstrumentRevision:f.docs['institutionalNormInstruments/NC_05_2027'].revision,
  summary:'Revogação programada da NC 05/2027 a partir de 01/09/2027.',
  approvedOn:'2027-06-10',effectiveFrom:'2027-09-01',
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:revAta.name,mime:revAta.mime,base64:revAta.base64,sha256:revAta.sha256,origin:revAta.origin,caption:'Ata Rev'},accessLevel:'BOARD_RESTRICTED'}
 },Date.parse('2027-06-10T10:00:00-04:00'),f.provider);
 await runDue({db,hooks:{clock:()=>futRev.execute.conferenceEndsAt+1000}});
 a.equal(f.docs['institutionalNormInstruments/NC_05_2027'].lifecycleState,'ACTIVE');
 a.equal(f.docs['publicDocuments/NC_05_2027'].status,'VIGENTE');
 await runDue({db,hooks:{clock:()=>Date.parse('2027-09-01T08:00:00-04:00')}});
 a.equal(f.docs['institutionalNormInstruments/NC_05_2027'].lifecycleState,'REVOKED');
 a.equal(f.docs['publicDocuments/NC_05_2027'].status,'REVOGADA');
 a.equal(f.docs['publicDocuments/NC_05_2027'].published,false);

 // 7) Disabled control flags fail closed!
 f.docs['institutionalNormUpdateControl/current'].autoPublicationEnabled=false;
 await a.rejects(runDue({db,hooks:{clock:()=>Date.parse('2027-09-02T08:00:00-04:00')}}),e=>e.code==='ACCESS_REVOKED');
 f.docs['institutionalNormUpdateControl/current'].enabled=false;
 await a.rejects(execNorm(db,'UID_PRES',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',expectedInstrumentRevision:1,
  nature:'EDITORIAL',operationKind:'EDITORIAL_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'',summary:'Deve falhar fechado quando desabilitado.',approvedOn:null,effectiveFrom:null,
  officialPdf:{name:ncPdf.name,mime:ncPdf.mime,base64:ncPdf.base64,sha256:ncPdf.sha256,origin:ncPdf.origin,caption:'PDF'},minutesEvidence:null,publicUrl:''
 },f.now,f.provider),e=>e.code==='PILOT_DISABLED');
});

test('11. HOTFIX2: historical v1 versions without publishedAt and out-of-order Firestore keys run zero-write cycles without READ_DISCOVERY_LIMIT while preserving real conferences and board automation',async()=>{
 const f=makeFixture({now:Date.parse('2026-12-01T19:00:00-04:00')});
 // Replace sealed v1 versions removing publishedAt and officialFile (exact PROD v1 shape).
 const regV1={...f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514']};
 delete regV1.publishedAt;delete regV1.officialFile;
 f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514']=regV1;
 f.docs['institutionalNormVersions/NC01_2025_OFICIAL_20251002']={
  schemaVersion:'institutional-norm-version-v1',id:'NC01_2025_OFICIAL_20251002',instrumentId:'NC01_2025',
  revision:1,version:'OFICIAL_20251002',status:'CURRENT',approvedOn:'2025-10-02',effectiveFrom:'2025-10-02',
  approvalRef:'APR_NC01_2025',publicUrl:'https://drive.google.com/file/d/SYN_NC01_V1/view',
  publicSummary:'Norma Complementar nº 01/2025 sobre frequência e vínculo.'
 };
 f.docs['institutionalNormApprovals/APR_NC01_2025']={schemaVersion:'institutional-norm-approval-v1',id:'APR_NC01_2025',normId:'NC01_2025_OFICIAL_20251002',instrumentId:'NC01_2025',active:true,approvedOn:'2025-10-02'};
 f.docs['institutionalNormInstruments/REGIMENTO_GEAPA']={
  schemaVersion:'institutional-norm-instrument-v1',id:'REGIMENTO_GEAPA',revision:1,kind:'REGIMENTO',code:'REGIMENTO',
  officialDenomination:'Regimento Interno',title:'Regimento Interno do GEAPA',shortName:'Regimento Interno',
  description:'Instrumento normativo principal do GEAPA.',publicAccess:'PUBLIC',publicOrder:1,lifecycleState:'ACTIVE',
  currentVersionId:'REGIMENTO_2026_OFICIAL_20260514',latestPublishedVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  versionIds:['REGIMENTO_2026_OFICIAL_20260514'],activeUpdateId:null,
  pendingDocumentUpdate:{operationKind:'NORMATIVE_UPDATE',effectiveFrom:'2026-11-26',approvedOn:'2026-11-26',appliesToVersionId:'REGIMENTO_2026_OFICIAL_20260514',officialDenomination:'Atualização regimental de 26/11/2026 (aguardando registro documental)',notice:'Atualização vigente aguardando registro documental.'},
  editorialOverlays:{},supersededVersions:{},replacedInstrumentIds:[],metadataHistory:[],replacedByInstrumentId:null,replacement:null,revocation:null,
  createdAt:f.now-10000,updatedAt:f.now-10000
 };
 f.docs['institutionalNormInstruments/NC01_2025']={
  schemaVersion:'institutional-norm-instrument-v1',id:'NC01_2025',revision:1,kind:'NORMA_COMPLEMENTAR',code:'NC-01/2025',
  number:'01',year:2025,officialDenomination:'Norma Complementar nº 01/2025',title:'Norma Complementar nº 01/2025 — Frequência e vínculo',
  shortName:'Norma Complementar nº 01/2025 — Frequência e vínculo',description:'Norma complementar sobre frequência e vínculo.',
  publicAccess:'PUBLIC',publicOrder:2,lifecycleState:'ACTIVE',
  currentVersionId:'NC01_2025_OFICIAL_20251002',latestPublishedVersionId:'NC01_2025_OFICIAL_20251002',
  versionIds:['NC01_2025_OFICIAL_20251002'],activeUpdateId:null,
  editorialOverlays:{},supersededVersions:{},replacedInstrumentIds:[],metadataHistory:[],replacedByInstrumentId:null,replacement:null,revocation:null,
  createdAt:f.now-10000,updatedAt:f.now-10000
 };
 f.docs['institutionalNormInstruments/index']={schemaVersion:'institutional-norm-instrument-index-v1',revision:1,instrumentIds:['REGIMENTO_GEAPA','NC01_2025'],updateIds:[]};

 // Seed publicDocuments matching initialized state with valid publishedAt on the same version AND shuffled key order (Firestore REST order).
 const domain=createDomain(()=>'null');
 const shuffleKeys=v=>{
  if(Array.isArray(v))return v.map(shuffleKeys);
  if(v&&typeof v==='object'&&Object.getPrototypeOf(v)===Object.prototype){
   return Object.fromEntries(Object.keys(v).sort().reverse().map(k=>[k,shuffleKeys(v[k])]));
  }
  return v;
 };
 const seededRegPub=JSON.parse(domain.run('(x)=>{const M=f4InstitutionalNormManagement_();const get=p=>x.docs[p];return M.publicDocumentProjection(get,x.docs["institutionalNormInstruments/REGIMENTO_GEAPA"],x.now);}',{docs:f.docs,now:f.now}));
 seededRegPub.publishedAt=f.now-50000;
 f.docs['publicDocuments/REGIMENTO_GEAPA']=shuffleKeys(seededRegPub);

 // NC01 starts without publicDocuments/NC01_2025 to verify deterministic fallback publishedAt=0 under advancing clock.
 const db=makeMemoryDb(f.docs);
 let advancingTick=f.now;
 const advancingClock=()=>++advancingTick;

 // 1) Reconcile with advancing clock (each Store discovery round sees a different ms if clock were not frozen) must NOT hit READ_DISCOVERY_LIMIT.
 const r1=await runDue({db,hooks:{clock:advancingClock}});
 a(!r1.some(x=>x.instrumentId==='REGIMENTO_GEAPA'));
 a(r1.some(x=>x.kind==='VALIDITY'&&x.instrumentId==='NC01_2025'&&x.state==='COMPLETED'));
 a.equal(f.docs['publicDocuments/REGIMENTO_GEAPA'].publishedAt,f.now-50000,'Preserves valid existing publishedAt for historical v1 without publishedAt');
 a.equal(f.docs['publicDocuments/NC01_2025'].publishedAt,0,'Uses deterministic fallback 0 without inventing publication date');

 // 2) Shuffle keys in NC01_2025 publicDocument and run multiple consecutive ticks -> ZERO writes and ZERO READ_DISCOVERY_LIMIT.
 f.docs['publicDocuments/NC01_2025']=shuffleKeys(f.docs['publicDocuments/NC01_2025']);
 for(let tick=0;tick<4;tick++){
  const res=await runDue({db,hooks:{clock:()=>f.now+(tick+1)*60000}});
  a.deepEqual(res,[]);
 }

 // 3) Active IN_CONFERENCE Regimento submission preserves conference & endsAt across cycles until expiry.
 const regPdf3=makePdf('REG_V3_2611');
 const ataPdf=makePdf('ATA_2611');
 const sub=await execNorm(db,'UID_ADMIN',{
  action:'NORM_UPDATE_SUBMIT',boardId:f.boardId,instrumentId:'REGIMENTO_GEAPA',
  expectedInstrumentRevision:f.docs['institutionalNormInstruments/REGIMENTO_GEAPA'].revision,
  nature:'NORMATIVE',operationKind:'NORMATIVE_UPDATE',baseVersionId:'REGIMENTO_2026_OFICIAL_20260514',
  targetVersionLabel:'V3',officialDenomination:'3ª Versão do Regimento Interno do GEAPA.',
  summary:'Atualização aprovada em 26/11/2026.',approvedOn:'2026-11-26',effectiveFrom:'2026-11-26',
  officialPdf:{name:regPdf3.name,mime:regPdf3.mime,base64:regPdf3.base64,sha256:regPdf3.sha256,origin:regPdf3.origin,caption:'Regimento V3'},
  minutesEvidence:{mode:'UPLOADED_ATTACHMENT',file:{name:ataPdf.name,mime:ataPdf.mime,base64:ataPdf.base64,sha256:ataPdf.sha256,origin:ataPdf.origin,caption:'Ata'},accessLevel:'BOARD_RESTRICTED'},
  publicUrl:'https://drive.google.com/file/d/SYN_REG_V3/view'
 },f.now+300000,f.provider);
 const updateId=sub.execute.updateId;
 const origEndsAt=sub.execute.conferenceEndsAt;
 const midCycle=await runDue({db,hooks:{clock:()=>origEndsAt-60000}});
 a(!midCycle.some(x=>x.kind==='PUBLISH'||x.kind==='VALIDITY'));
 a.equal(f.docs['institutionalNormUpdates/'+updateId].state,'IN_CONFERENCE');
 a.equal(f.docs['institutionalNormUpdates/'+updateId].conference.endsAt,origEndsAt);

 // 4) Direct runValidityReconcile on already-synced v1 returns UNCHANGED without READ_DISCOVERY_LIMIT.
 const direct=await runValidityReconcile({db,instrumentId:'NC01_2025',hooks:{clock:advancingClock}});
 a.equal(direct.result.state,'UNCHANGED');
 a.equal(typeof runBoardDue,'function');
});
