'use strict';
const {test,before,after}=require('node:test'),a=require('node:assert/strict'),crypto=require('node:crypto');
const savedEnv={};
const emuEnv={GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'};
for(const [k,v] of Object.entries(emuEnv)){savedEnv[k]=process.env[k];if(!process.env[k])process.env[k]=v;}
after(()=>{for(const [k,v] of Object.entries(savedEnv)){if(v===undefined)delete process.env[k];else process.env[k]=v;}});
const {Firestore}=require('@google-cloud/firestore');
const {Timestamp}=require('firebase-admin/firestore');
const {manageNorms}=require('../src/institutional-norms.cjs');
const {runUpdate,deliverOutbox,runDue}=require('../src/norm-automation.cjs');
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
 selfPolicy.issuedAt=ts(now-86400000);selfPolicy.expiresAt=ts(now+30*86400000);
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
  docs['memberCurrentStates/'+p.pid]={...stateTpl,idPessoa:p.pid,state:'MEMBRO_EFETIVO',blocked:false,asOf:ts(now-1000),startsAt:ts(now-86400000),validUntil:ts(now+30*86400000)};

  if(p.group==='DIRETORIA'){
   const caps=['INSTITUTIONAL_NORM_CONTEST'];
   const fieldMasks={INSTITUTIONAL_NORM_CONTEST:['norms']};
   if(['PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(p.roleKey)){
    caps.push('INSTITUTIONAL_NORM_MANAGE');
    fieldMasks.INSTITUTIONAL_NORM_MANAGE=['norms'];
   }
   const polId='POL_NORM_'+p.pid;
   policyIds.push(polId);
   docs['memberAuthzPolicies/'+polId]={schemaVersion:'member-authz-policy-v13',id:polId,revision:1,active:true,origin:'F4_M621_INSTITUTIONAL',approvalRef:'APR_SYN',issuedAt:ts(now-86400000),expiresAt:ts(now+30*86400000),proofKind:'ROLE',capabilities:caps,actorSelector:{kind:'ROLE',roleKey:p.roleKey,group:p.group,actorScope:p.scope},targets:{ownPerson:false,allowedTargetScopes:[p.scope],allowedBoards:[boardId],allowedRoles:[p.roleId],allowedPersons:[p.pid],allowedResources:['institutionalNormUpdates/current']},fieldMasks};

   const dPolId='POL_DIR_'+p.pid;
   dirPolicyIds.push(dPolId);
   docs['memberAuthzPolicies/'+dPolId]={schemaVersion:'member-authz-policy-v13',id:dPolId,revision:1,active:true,origin:'F4_M621_INSTITUTIONAL',approvalRef:'APR_SYN',issuedAt:ts(now-86400000),expiresAt:ts(now+30*86400000),proofKind:'ROLE',capabilities:['INSTITUTIONAL_DIRECTORY_READ'],actorSelector:{kind:'ROLE',roleKey:p.roleKey,group:p.group,actorScope:p.scope},targets:{ownPerson:false,allowedTargetScopes:[p.scope],allowedBoards:[boardId],allowedRoles:[p.roleId],allowedPersons:[p.pid],allowedResources:['institutionalDirectory/norms','institutionalDirectory/governance']},fieldMasks:{INSTITUTIONAL_DIRECTORY_READ:['summary','fields','canonical']}};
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
  enabled:true,browserEnabled:true,revision:1,epoch:1,startsAt:now-86400000,expiresAt:now+30*86400000,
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

 const realNow=Math.max(now,Date.now());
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

test('1. Business-day calendar (America/Cuiaba) skips weekends and holidays, never uses 72h',()=>{
 const domain=createDomain(()=>'null');
 // Friday 2026-11-27 10:00 Cuiaba -> Day 1 Mon 11-30, Day 2 Tue 12-01, Day 3 Wed 12-02 23:59:59.999 (exclusive Thu 12-03 00:00-04:00)
 const fri=Date.parse('2026-11-27T10:00:00-04:00');
 const d1=JSON.parse(domain.run('(x)=>f4NormBusinessCalendar_().computeDeadline(x.ms,3,[])',{ms:fri}));
 a.equal(d1.startCivilDate,'2026-11-27');
 a.equal(d1.endCivilDate,'2026-12-02');
 a.equal(d1.endsAt,Date.parse('2026-12-03T00:00:00-04:00'));
 a(d1.endsAt-fri>72*3600000); // Not 72h!
 // With holiday on 2026-12-01 (Tuesday) -> shifts to Thu 2026-12-03
 const d2=JSON.parse(domain.run('(x)=>f4NormBusinessCalendar_().computeDeadline(x.ms,3,["2026-12-01"])',{ms:fri}));
 a.equal(d2.endCivilDate,'2026-12-03');
 a.equal(d2.endsAt,Date.parse('2026-12-04T00:00:00-04:00'));
});

test('2. Editorial update: valid without Ata, preserves version & effectiveFrom, auto-publishes, no member ack required',async()=>{
 const f=makeFixture(),db=makeMemoryDb(f.docs);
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

 // Before deadline -> WAITING
 const early=await runUpdate({db,updateId:sub.execute.updateId,hooks:{clock:()=>sub.execute.conferenceEndsAt-1000}});
 a.equal(early.published.result.state,'WAITING');

 // After deadline -> automatic publication
 const pub=await runUpdate({db,updateId:sub.execute.updateId,hooks:{clock:()=>sub.execute.conferenceEndsAt}});
 a.equal(pub.published.result.state,'COMPLETED');
 a.equal(pub.published.result.publishedVersionId,'REGIMENTO_2026_OFICIAL_20260514');
 a.equal(pub.published.result.publishedEditorialRevision,2);
 // Version identity and effectiveFrom preserved; prior editorial revision archived immutably
 const ver=f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514'];
 a.equal(ver.version,'V2');
 a.equal(ver.effectiveFrom,'2026-05-14');
 a.equal(ver.editorialRevision,2);
 a.equal(ver.editorialRevisions.length,1);
 a.equal(ver.editorialRevisions[0].editorialRevision,1);
 // NO member acknowledgment notice created for editorial update!
 a.equal(f.docs['institutionalNormNoticeIndex/active'],undefined);
 // Public projection updated cleanly
 const pubDoc=f.docs['publicDocuments/REGIMENTO_GEAPA'];
 a.equal(pubDoc.status,'VIGENTE');
 a.equal(pubDoc.editorialRevision,2);
 a.equal(pubDoc.publicUrl,'https://drive.google.com/file/d/SYN_REG_V2_R2/view');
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
 a.equal(f.docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514'].status,'SUPERSEDED'); // Historical preserved!
 const pubDoc=f.docs['publicDocuments/REGIMENTO_GEAPA'];
 a.equal(pubDoc.status,'VIGENTE');
 a.equal(pubDoc.versionLabel,'V3');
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
});
