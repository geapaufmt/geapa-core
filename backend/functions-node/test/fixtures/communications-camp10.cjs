'use strict';
const assert=require('node:assert/strict');
const crypto=require('node:crypto');
const {Timestamp}=require('firebase-admin/firestore');
const {database}=require('./member-memory-db.cjs');
const {DEMO,PROJECT,EXECUTOR}=require('../../src/environment.cjs');
const {communications,transact,runDue,executeAnnouncementBatches}=require('../../src/communications.cjs');
const {seed}=require('../fixtures.cjs');
const {decode}=require('../../src/firestore.cjs');

const op=()=>crypto.randomBytes(16).toString('hex');

function makePerson(docs,opts){
 const {
  personId,uid,name,state='MEMBRO_EFETIVO',blocked=false,stale=false,technicalAccount=false,
  email=null,roleKey=null,group=null,scopeKey=null,boardId='DIR-001',
  fnStart='2026-01-01',fnEnd='2027-12-31',fnCancelled=false,
  optionalEnabled=true,categories=null,channels=null,phone=null,phoneStatus=null,
  startsAt,validUntil,indexSchema=null,indexCount=0,unreadCount=null,now=Date.now()
 }=opts;
 const linkId='VINC_'+personId;
 const headPaths=['memberIdentities/'+personId,'memberLinks/'+linkId,'memberPrivateProfiles/'+personId];
 docs['memberIdentities/'+personId]={schemaVersion:'m1-memberIdentities-v1',id:personId,revision:1,origin:'SYNTHETIC_M1',idPessoa:personId,displayName:name,technicalAccount,active:true};
 docs['memberLinks/'+linkId]={schemaVersion:'m1-memberLinks-v1',id:linkId,revision:1,origin:'SYNTHETIC_M1',idPessoa:personId,type:['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(state)?state:'MEMBRO_EFETIVO',startDate:'2026-01-01',endDate:state==='DESLIGADO'?'2026-06-01':null,exitDate:state==='DESLIGADO'?'2026-06-01':null};
 if(email){
  const emailId='ID_EMAIL_'+personId;
  headPaths.push('memberIdentifiers/'+emailId);
  docs['memberIdentifiers/'+emailId]={schemaVersion:'m1-memberIdentifiers-v1',id:emailId,origin:'SYNTHETIC_M1',revision:1,idPessoa:personId,kind:'EMAIL',value:email,active:true};
 }
 let functionId=null;
 if(roleKey&&group&&scopeKey){
  functionId='FN_'+personId;
  const roleId='CARGO_'+roleKey;
  const termId='TERM-001';
  headPaths.push('memberFunctions/'+functionId);
  docs['memberRoleCatalog/'+roleId]={schemaVersion:'m1-memberRoleCatalog-v1',id:roleId,revision:1,origin:'SYNTHETIC_M1',roleKey,group,active:true};
  docs['memberFunctions/'+functionId]={schemaVersion:'m1-memberFunctions-v1',id:functionId,revision:1,origin:'SYNTHETIC_M1',idPessoa:personId,idVinculo:linkId,idCargo:roleId,scopeKey,idDiretoria:boardId,idTermo:termId,startDate:fnStart,endDatePlanned:fnEnd,endDateReal:null,...(fnCancelled?{cancelled:true}:{})};
 }
 docs['memberAggregateHeads/'+personId]={schemaVersion:'m11-head-v1',id:personId,kind:'PERSON',revision:1,paths:headPaths};
 docs['memberCurrentStates/'+personId]={
  schemaVersion:'member-state-v1',idPessoa:personId,state,blocked,stale,sourceRevision:1,
  accessEpoch:1,policyVersion:1,asOf:Timestamp.fromMillis(now),startsAt:Timestamp.fromMillis(startsAt),
  validUntil:Timestamp.fromMillis(validUntil),egressEndsAtExclusive:null,technicalAccount
 };
 docs['memberAuthzSubjects/'+personId]={schemaVersion:'member-authz-subject-v13',idPessoa:personId,revision:1,authzEpoch:1,active:true,approvalRef:'SYN_APPROVAL',updatedAt:Timestamp.fromMillis(now)};
 if(uid){
  docs['memberAuthBindings/'+uid]={schemaVersion:'binding-v1',id:uid,revision:1,origin:'SYNTHETIC_M1',uid,idPessoa:personId,active:true,bindingVersion:1,policyVersion:1,sourceRevision:1,createdAt:now,updatedAt:now,domainVersion:'m11'};
  docs['portalUsers/'+uid]={schemaVersion:'portal-binding-v11',uid,idPessoa:personId,active:true,bindingVersion:1,sourceRevision:1,policyVersion:1,technicalAccount};
 }
 docs['memberPrivateProfiles/'+personId]={
  schemaVersion:'m1-memberPrivateProfiles-v1',
  id:personId,revision:1,origin:'SYNTHETIC_M1',idPessoa:personId,
  contactEmail:email||'',academicReference:''
 };
 docs['memberCommunicationPreferences/'+personId]={
  schemaVersion:'member-communication-preferences-v1',
  id:personId,personId,revision:1,optionalEnabled,
  categories:categories||{ACADEMIC_EVENTS:optionalEnabled,OPPORTUNITIES_AND_PARTNERSHIPS:optionalEnabled,INSTITUTIONAL_NEWS:optionalEnabled,ALUMNI_AND_RECOGNITION:optionalEnabled},
  channels:channels||{email:optionalEnabled,portal:optionalEnabled,phoneWhatsapp:false},
  updatedAt:now
 };
 if(indexSchema&&indexCount>0){
  const ids=Array.from({length:indexCount},()=>op());
  const unread=unreadCount??indexCount;
  docs['memberNotificationIndexes/'+personId]={schemaVersion:indexSchema,id:personId,personId,revision:indexCount,unreadCount:unread,notificationIds:ids,updatedAt:now};
  for(let i=0;i<indexCount;i++){
   const read=i>=unread;
   docs['memberNotifications/'+ids[i]]={schemaVersion:'member-notification-v1',id:ids[i],personId,revision:1,event:'SYNTHETIC_TEST',title:'Antiga '+i,body:'Corpo antigo '+i,targetRoute:'minha-situacao',category:'OPERACIONAL',read,readAt:read?now:null,createdAt:now-(indexCount-i)*1000,operationId:ids[i],metadata:{}};
  }
 }
 return {personId,uid,functionId};
}

function makePolicy(id,roleKey,group,scopeKey,personId,cap,now,mask){
 return {
  schemaVersion:'member-authz-policy-v13',
  id,revision:1,active:true,origin:'F4_M621_INSTITUTIONAL',approvalRef:'SYN_APP_REF',
  issuedAt:Timestamp.fromMillis(now-60000),expiresAt:Timestamp.fromMillis(now+86400000),
  proofKind:'ROLE',capabilities:[cap],
  actorSelector:{kind:'ROLE',roleKey,group,actorScope:scopeKey},
  targets:{ownPerson:false,allowedTargetScopes:[scopeKey],allowedBoards:[],allowedRoles:[],allowedPersons:[personId],allowedResources:['communications/center'],commandScopes:[]},
  fieldMasks:{[cap]:mask}
 };
}

function makeAdvisorGrant(docs,grantId,director,advisor,announcementId,now,opts={}){
 const grant={
  schemaVersion:'member-explicit-grant-v14',
  id:grantId,revision:1,active:true,grantKind:'ADVISOR_DELEGATION',origin:'ADVISOR_DELEGATION',
  approvalRef:'SYN_DELEG',
  grantorPersonId:director.personId,grantorFunctionId:director.functionId,grantorRoleKey:'DIRETOR_COMUNICACAO',
  boardId:'DIR-001',
  granteeUid:advisor.uid,granteePersonId:advisor.personId,granteeFunctionId:advisor.functionId,
  granteeBindingVersion:1,granteeSubjectEpoch:1,
  eligibleMemberStates:['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'],
  scopeKeys:['COMUNICACAO'],
  capabilities:['COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED'],
  subdelegable:false,sourceGrantId:null,
  issuedAt:opts.issuedAt??now-10000,expiresAt:opts.expiresAt??now+3600000,
  revokedAt:null,revokedReason:null,advisorConfirmationState:null,
  grantScopeMode:'DOCUMENT',targetAreaScopeKey:'COMUNICACAO',
  targets:{allowedResources:['communicationAnnouncements/'+announcementId],allowedPersons:[],allowedBoards:[],targetScopeKeys:['COMUNICACAO']},
  allowedActions:['EDIT_DRAFT','RETURN_DRAFT'],
  fieldMasks:{COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED:['announcementDraft']},
  suspended:false,subdelegationDepth:0
 };
 docs['memberExplicitGrants/'+grantId]=grant;
 docs['memberExplicitGrantIndexes/'+advisor.personId]={schemaVersion:'member-explicit-grant-index-v14',id:advisor.personId,revision:1,grantIds:[grantId]};
 const prevGrantorIdx=docs['memberExplicitGrantGrantorIndexes/'+director.functionId];
 const nextGrantorIds=[...new Set([...(prevGrantorIdx?.grantIds||[]),grantId])];
 docs['memberExplicitGrantGrantorIndexes/'+director.functionId]={schemaVersion:'member-explicit-grant-index-v14',id:director.functionId,revision:(prevGrantorIdx?.revision||0)+1,grantIds:nextGrantorIds};
 return grant;
}

function createCamp10Fixture(){
 const base=seed();
 const now=base.now;
 const startsAt=now-86400000,validUntil=now+86400000*30;
 const docs={};
 // Copy canonical control doc from seed() so every schema invariant passes verbatim.
 docs['memberAuthorityControl/MEMBERS']=decode({mapValue:base.docs['memberAuthorityControl/MEMBERS']});
 docs['memberGovernanceBoards/DIR-001']={schemaVersion:'m1-memberGovernanceBoards-v1',id:'DIR-001',revision:1,origin:'SYNTHETIC_M1',name:'Diretoria 2026',startDate:'2026-01-01',endDate:'2027-12-31'};
 docs['memberGovernanceTerms/TERM-001']={schemaVersion:'m1-memberGovernanceTerms-v1',id:'TERM-001',revision:1,origin:'SYNTHETIC_M1',name:'Termo sintético',startDate:'2026-01-01',endDate:'2027-12-31'};
 docs['memberGovernanceBoardTerms/REL-001']={schemaVersion:'m1-memberGovernanceBoardTerms-v1',id:'REL-001',revision:1,origin:'SYNTHETIC_M1',idDiretoria:'DIR-001',idTermo:'TERM-001',startDate:'2026-01-01',endDate:'2027-12-31'};
 docs['memberBoardHeads/DIR-001']={schemaVersion:'m11-head-v1',id:'DIR-001',kind:'BOARD',revision:1,paths:['memberGovernanceBoards/DIR-001','memberGovernanceBoardTerms/REL-001']};
 docs['memberOperationalConfig/notifications']={
  schemaVersion:'member-notification-policy-v1',enabled:true,mode:'DRY_RUN',
  projectId:PROJECT,environment:'DEV',revision:1,approvalRef:'SYN_NOTIF',presidencyEmail:'presidencia@geapa.org'
 };
 docs['institutionalIdentity/current']={
  schemaVersion:'institutional-identity-v1',id:'current',revision:1,
  identity:{officialName:'Grupo de Estudos e Apoio à Produção Agrícola',officialAcronym:'GEAPA',foundedAt:'1998-01-01',institutionalNature:'Acadêmico',purposes:'Estudos agrícolas',mission:'Ensinar e pesquisar',vision:'Referência',values:'Ética',slogan:'Cultivar o Conhecimento Para Colher Sabedoria',shortDescription:'GEAPA UFMT',institutionalDescription:'Descrição institucional',logoUrl:'',logoAlt:'Logo GEAPA',brandIdentity:{primaryColor:'#167d0a',secondaryColor:'#5c371a',accentColor:'#183f32',darkColor:'#163226',signatureText:'GEAPA'}},
  affiliation:{university:'Universidade Federal de Mato Grosso',universityAcronym:'UFMT',campus:'Cuiabá',institute:'Faculdade de Agronomia e Zootecnia',instituteAcronym:'FAAZ',primaryCourseId:null,otherAffiliations:[],municipality:'Cuiabá',stateCode:'MT',address:'Av. Fernando Corrêa da Costa',meetingPlace:'Auditório FAAZ',institutionalLinks:[],publicVisibility:{showAddress:true,showUniversity:true,showInstitute:true,showPrimaryCourse:true}},
  channels:[
   {id:'ch_email',purpose:'PRINCIPAL_CONTACT',type:'EMAIL',label:'E-mail oficial',value:'contato@geapa.org',description:'',visibility:'PUBLIC',active:true,essential:true,order:1,showInPublic:true,showInMemberArea:true,showInCommunications:true,audienceTypes:['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'],updatedAt:now,updatedByPersonId:'P_DIR_COM'},
   {id:'ch_insta',purpose:'PUBLIC_SOCIAL',type:'INSTAGRAM',label:'Instagram',value:'@geapaufmt',description:'',visibility:'PUBLIC',active:true,essential:false,order:2,showInPublic:true,showInMemberArea:true,showInCommunications:true,audienceTypes:['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'],updatedAt:now,updatedByPersonId:'P_DIR_COM'},
   {id:'ch_wa_membros',purpose:'WHATSAPP_MEMBERS_GROUP',type:'WHATSAPP_GROUP',label:'Grupo de Membros',value:'https://example.org/grupo-membros',description:'',visibility:'MEMBERS',active:true,essential:false,order:3,showInPublic:false,showInMemberArea:true,showInCommunications:true,audienceTypes:['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'],updatedAt:now,updatedByPersonId:'P_DIR_COM'},
   {id:'ch_wa_board',purpose:'WHATSAPP_BOARD_GROUP',type:'WHATSAPP_GROUP',label:'Grupo da Diretoria',value:'https://example.org/grupo-diretoria',description:'',visibility:'BOARD',active:true,essential:false,order:4,showInPublic:false,showInMemberArea:false,showInCommunications:true,audienceTypes:['MEMBRO_EFETIVO'],updatedAt:now,updatedByPersonId:'P_DIR_COM'}
  ],
  customFields:[],updatedAt:now,updatedByPersonId:'P_DIR_COM',lastOperationId:null
 };

 const dirCom=makePerson(docs,{personId:'P_DIR_COM',uid:'UID_DIR_COM',name:'Diretora Comunicação',state:'MEMBRO_EFETIVO',email:'dircom@geapa.org',roleKey:'DIRETOR_COMUNICACAO',group:'DIRETORIA',scopeKey:'COMUNICACAO',startsAt,validUntil,now});
 const dirAdm=makePerson(docs,{personId:'P_DIR_ADM',uid:'UID_DIR_ADM',name:'Diretor Administrativo',state:'MEMBRO_EFETIVO',email:'diradm@geapa.org',roleKey:'DIRETOR_ADMINISTRATIVO',group:'DIRETORIA',scopeKey:'ADMINISTRACAO',startsAt,validUntil,now});
 const pres=makePerson(docs,{personId:'P_PRES',uid:'UID_PRES',name:'Presidente GEAPA',state:'MEMBRO_EFETIVO',email:'pres@geapa.org',roleKey:'PRESIDENTE',group:'DIRETORIA',scopeKey:'PRESIDENCIA',startsAt,validUntil,now});
 const advisor=makePerson(docs,{personId:'P_ASS_COM',uid:'UID_ASS_COM',name:'Assessora Comunicação',state:'MEMBRO_EFETIVO',email:'asscom@geapa.org',roleKey:'ASSESSOR_COMUNICACAO_1',group:'ASSESSORIA',scopeKey:'COMUNICACAO',startsAt,validUntil,now});
 const pubEditor=makePerson(docs,{personId:'P_PUB_ED',uid:'UID_PUB_ED',name:'Editor Páginas Públicas',state:'MEMBRO_EFETIVO',email:'pubed@geapa.org',roleKey:'ASSESSOR_COMUNICACAO_2',group:'ASSESSORIA',scopeKey:'COMUNICACAO',startsAt,validUntil,now});
 const memBoth=makePerson(docs,{personId:'P_MEM_BOTH',uid:'UID_MEM_BOTH',name:'Membro Ambos Canais',state:'MEMBRO_EFETIVO',email:'ambos@geapa.org',startsAt,validUntil,now});
 const memPortalOnly=makePerson(docs,{personId:'P_MEM_PORTAL',uid:'UID_MEM_PORTAL',name:'Membro Só Portal',state:'MEMBRO_EFETIVO',email:'soportal@geapa.org',channels:{email:false,portal:true,phoneWhatsapp:false},startsAt,validUntil,now});
 const memEmailOnly=makePerson(docs,{personId:'P_MEM_EMAIL',uid:'UID_MEM_EMAIL',name:'Membro Só E-mail',state:'MEMBRO_EFETIVO',email:'soemail@geapa.org',channels:{email:true,portal:false,phoneWhatsapp:false},startsAt,validUntil,now});
 const memNone=makePerson(docs,{personId:'P_MEM_NONE',uid:'UID_MEM_NONE',name:'Membro Sem Opt-in',state:'MEMBRO_EFETIVO',email:'semoptin@geapa.org',optionalEnabled:false,startsAt,validUntil,now});
 const ingOverlap=makePerson(docs,{personId:'P_ING_1',uid:'UID_ING_1',name:'Ingressante Ativo',state:'MEMBRO_INGRESSANTE',email:'ing1@geapa.org',startsAt,validUntil,now});
 const egresso=makePerson(docs,{personId:'P_EGR_1',uid:'UID_EGR_1',name:'Egresso Inativo',state:'EGRESSO',email:'egr1@geapa.org',startsAt,validUntil,now});
 const desligado=makePerson(docs,{personId:'P_DESL_1',uid:'UID_DESL_1',name:'Desligado',state:'DESLIGADO',email:'desl1@geapa.org',startsAt,validUntil,now});
 const suspenso=makePerson(docs,{personId:'P_SUSP_1',uid:'UID_SUSP_1',name:'Suspenso',state:'SUSPENSO',email:'susp1@geapa.org',startsAt,validUntil,now});
 const techAcc=makePerson(docs,{personId:'P_TECH_1',uid:'UID_TECH_1',name:'Conta Técnica',state:'MEMBRO_EFETIVO',technicalAccount:true,email:'tech@geapa.org',startsAt,validUntil,now});

 docs['memberAuthzPolicies/POL_COMM_MANAGE']=makePolicy('POL_COMM_MANAGE','DIRETOR_COMUNICACAO','DIRETORIA','COMUNICACAO','P_DIR_COM','COMMUNICATIONS_ANNOUNCE_MANAGE',now,['compose','send','schedule','cancel','assign_draft','welcome_edit','history','audiences']);
 docs['memberAuthzPolicies/POL_COMM_TECH']=makePolicy('POL_COMM_TECH','DIRETOR_ADMINISTRATIVO','DIRETORIA','ADMINISTRACAO','P_DIR_ADM','COMMUNICATIONS_TECH_READ',now,['tech_diagnostics','audit_aggregate','rules_read']);
 docs['memberAuthzPolicies/POL_COMM_INST']=makePolicy('POL_COMM_INST','PRESIDENTE','DIRETORIA','PRESIDENCIA','P_PRES','COMMUNICATIONS_INSTITUTIONAL_READ',now,['institutional_read','audit_aggregate','history_aggregate','rules_read']);
 docs['memberAuthzPolicies/POL_PUB_ONLY']=makePolicy('POL_PUB_ONLY','ASSESSOR_COMUNICACAO_2','ASSESSORIA','COMUNICACAO','P_PUB_ED','PUBLIC_CONTENT_MANAGE',now,['pages','timeline']);

 const roster=[dirCom,dirAdm,pres,advisor,pubEditor,memBoth,memPortalOnly,memEmailOnly,memNone,ingOverlap,egresso,desligado,suspenso,techAcc].map(p=>p.personId);
 docs['communicationAudienceRoster/current']={schemaVersion:'communication-audience-roster-v1',id:'current',revision:1,personIds:roster,updatedAt:now};
 docs['communicationsControl/current']={
  schemaVersion:'communications-control-v2',projectId:PROJECT,environment:'DEV',executor:EXECUTOR,
  enabled:true,mode:'DRY_RUN',revision:1,epoch:1,startsAt:now-60000,expiresAt:now+86400000,
  policyIds:['POL_COMM_MANAGE','POL_COMM_TECH','POL_COMM_INST','POL_PUB_ONLY'],
  delegatedGrantsEnabled:true,
  governedEvents:['ENROLLMENT_COMPLETED','VOLUNTARY_RECEIVED'],
  appCheck:{mode:'OBSERVE',appIds:[]}
 };

 const rawDb=database(docs);
 const db=Object.assign({},rawDb,{
  collection(col){
   if(!['communicationAnnouncements','jobOutbox'].includes(col))return rawDb.collection(col);
   let maxDue=Infinity,lim=25,afterId=null;
   const q={
    where(f,opName,val){if(f==='communicationDue'&&opName==='<=')maxDue=val;return q;},
    orderBy(){return q;},
    limit(n){lim=n;return q;},
    startAfter(snap){afterId=snap?.id||null;return q;},
    async get(){
     let rows=Object.entries(docs).filter(([p,d])=>p.startsWith(col+'/')&&!p.slice(col.length+1).includes('/')&&Number.isSafeInteger(d?.communicationDue)&&d.communicationDue<=maxDue).sort((x,y)=>x[1].communicationDue-y[1].communicationDue||x[0].localeCompare(y[0]));
     if(afterId){const idx=rows.findIndex(([p])=>p===col+'/'+afterId);rows=idx>=0?rows.slice(idx+1):[];}
     rows=rows.slice(0,lim);
     const snapDocs=rows.map(([p,d])=>({id:p.slice(col.length+1),ref:{path:p,update:async patch=>{Object.assign(docs[p],patch);}},data:()=>structuredClone(d)}));
     return {size:snapDocs.length,empty:snapDocs.length===0,docs:snapDocs};
    }
   };
   return q;
  }
 });
 const makeAuth=uid=>({verifyIdToken:async(token,revoked)=>{assert.equal(revoked,true);assert.equal(token,'tok:'+uid);const s=Math.floor(Date.now()/1000);return {uid,sub:uid,aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,iat:s,exp:s+3600,auth_time:s};}});
 const appCheck={verifyToken:async()=>({appId:'SYN_APP'})};
 const callAs=async(uid,action,request,targetDb=db)=>(await communications({db:targetDb,auth:makeAuth(uid),appCheck,token:'tok:'+uid,appCheckToken:'local',origin:'https://geapa-convergencia-dev.web.app',body:{action,request}})).data;
 const queryAs=(uid,request,targetDb=db)=>callAs(uid,'communicationQuery',request,targetDb);
 const cmdAs=(uid,request,targetDb=db)=>callAs(uid,'communicationCommand',request,targetDb);

 return {
  now,startsAt,validUntil,docs,db,
  actors:{dirCom,dirAdm,pres,advisor,pubEditor,memBoth,memPortalOnly,memEmailOnly,memNone,ingOverlap,egresso,desligado,suspenso,techAcc},
  makePerson:(o)=>makePerson(docs,{startsAt,validUntil,now,...o}),
  makeAdvisorGrant:(gid,aid,o)=>makeAdvisorGrant(docs,gid,dirCom,advisor,aid,now,o),
  queryAs,cmdAs,runDue:(targetDb=db,o)=>runDue(targetDb,o),executeBatches:(aid,targetDb=db,o)=>executeAnnouncementBatches(targetDb,aid,o),transact
 };
}

module.exports={createCamp10Fixture,makePerson,op};
