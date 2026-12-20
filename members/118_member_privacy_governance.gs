// Administrative privacy governance: Art. 18 titular requests protocol (Fase A)
// and security/privacy incident registry (Fase B). Sectoral control only; zero additions
// to memberOperationalConfig/portal.policyIds and zero generic cadastral access.
function f4PrivacyGovernance_(){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),T=F.Timestamp.fromMillis,A=f4MemberAuthz_();
 const CONTROL='privacyGovernanceControl/current';
 const REQ_INDEX='privacyTitularRequestIndex/current';
 const INC_INDEX='privacySecurityIncidentIndex/current';

 const REQUEST_TYPES=[
  'ACCESS','CORRECTION','OPPOSITION','REVOCATION','TREATMENT_INFO',
  'BLOCK_OR_ANONYMIZATION','ELIMINATION','PORTABILITY_EXPORT','OTHER_LGPD'
 ];
 const REQUEST_STATUSES=[
  'RECEBIDA','EM_TRIAGEM','EM_ANALISE','AGUARDANDO_COMPLEMENTO',
  'ENCAMINHADA_FLUXO_EXISTENTE','RESPONDIDA','ENCERRADA'
 ];
 const REQUEST_TERMINAL=['ENCAMINHADA_FLUXO_EXISTENTE','RESPONDIDA','ENCERRADA'];
 const DECISION_OUTCOMES=[
  'PENDENTE','DEFERIDA','PARCIALMENTE_DEFERIDA','INDEFERIDA_FUNDAMENTADA',
  'REDIRECIONADA_AUTOGESTAO','ARQUIVADA_SEM_IDENTIFICACAO'
 ];
 const ROUTED_AUTHORITIES=[
  'DIRETOR_ADMINISTRATIVO','DIRETOR_RECURSOS_HUMANOS','PRESIDENCIA','DIRETORIA_COLEGIADA'
 ];
 const REUSED_FLOWS=['NONE','PRIVACY_SELF_HUB','PROFILE_CORRECTION','DOCUMENT_MANIFESTATION'];
 const REQUESTER_TYPES=['PORTAL_USER','EGRESSO','DESLIGADO','EXTERNAL_NO_ACCOUNT'];
 const INTAKE_CHANNELS=['PORTAL_SELF','EMAIL_SECRETARIA','INSTITUTIONAL_CHANNEL'];
 const DEADLINE_MODES=['SIMPLIFIED_IMMEDIATE','COMPLETE_15_DAYS','OTHER_RIGHT_15_DAYS'];
 const INCIDENT_RESPONSIBLE_ROLES=['DIRETOR_ADMINISTRATIVO','PRESIDENCIA','DIRETORIA_COLEGIADA'];

 const INCIDENT_SEVERITIES=['BAIXO','MEDIO','ALTO','CRITICO'];
 const INCIDENT_STATUSES=['DETECTADO','EM_CONTENCAO','EM_AVALIACAO','COMUNICACAO_DECIDIDA','ACOMPANHAMENTO','ENCERRADO'];
 const INCIDENT_RISKS=['EM_AVALIACAO','NAO_RELEVANTE','RELEVANTE'];
 const COMMUNICATION_DECISIONS=['PENDENTE','DISPENSADA_FUNDAMENTADA','COMUNICACAO_ANPD_E_TITULARES','COMUNICACAO_INTERNA_DIRETORIA'];

 const FORBIDDEN_ATTACHMENT_KEYS=[
  'documentFile','documentUrl','identityFile','identityDocument','rgUrl','cpfPhoto',
  'attachmentUrl','attachmentContent','proofUrl','fileBase64','idFront','idBack'
 ];

 function pick(obj,keys){
  const out={};
  if(!obj||typeof obj!=='object')return out;
  for(const k of keys){
   if(Object.prototype.hasOwnProperty.call(obj,k))out[k]=obj[k];
  }
  return out;
 }

 function safeText(val,maxLen,required=false,fieldName=''){
  if(val===null||val===undefined||val===''){
   N(!required,'COMMAND_PAYLOAD_INVALID');
   return '';
  }
  N(typeof val==='string','COMMAND_PAYLOAD_INVALID');
  N(!/[\x00-\x08\x0b\x0c\x0e-\x1f<>]/.test(val),'COMMAND_PAYLOAD_INVALID');
  const trimmed=val.trim();
  if(required)N(trimmed.length>0,'COMMAND_PAYLOAD_INVALID');
  N(trimmed.length<=maxLen,'COMMAND_PAYLOAD_INVALID');
  // Minimization guardrail: reject formatted CPF patterns in free-text privacy/incident fields.
  N(!/\b\d{3}\.\d{3}\.\d{3}-\d{2}\b/.test(trimmed),'PRIVACY_PII_PROHIBITED');
  if(fieldName==='description'&&/\b\d{11}\b/.test(trimmed)){
   N(!/\bcpf\s*[:#-]?\s*\d{11}\b/i.test(trimmed),'PRIVACY_PII_PROHIBITED');
  }
  return trimmed;
 }

 function assertNoIdentityDocPayload(obj){
  if(!obj||typeof obj!=='object')return;
  for(const k of FORBIDDEN_ATTACHMENT_KEYS){
   if(Object.prototype.hasOwnProperty.call(obj,k)&&obj[k]!==null&&obj[k]!==undefined&&obj[k]!==false&&obj[k]!==''){
    C.fail('PRIVACY_IDENTITY_DOC_PROHIBITED');
   }
  }
 }

 function validateControl(ctrl,config){
  N(ctrl&&ctrl.schemaVersion==='privacy-governance-control-v1'&&ctrl.enabled===true&&ctrl.browserEnabled===true,'PILOT_DISABLED');
  if(config?.projectId)N(ctrl.projectId===config.projectId,'PILOT_DISABLED');
  N(ctrl.appCheck?.mode==='REQUIRED'&&Array.isArray(ctrl.appCheck.appIds)&&ctrl.appCheck.appIds.length>0,'PILOT_DISABLED');
  return ctrl;
 }

 function isAuthorizedDirector(identified,get,now){
  const person=identified?.actor?.d?.['memberIdentities/'+identified.actor.h.id];
  if(!person||person.active!==true||person.technicalAccount===true)return null;
  if(identified.derived?.state?.blocked===true||identified.derived?.state?.state!=='MEMBRO_EFETIVO')return null;
  const dirs=identified.derived?.currentDirectors||[];
  // Strictly DIRETORIA group; never assessors or expired roles.
  const activeRoles=dirs.filter(d=>d&&d.group==='DIRETORIA').map(d=>d.roleKey);
  if(activeRoles.includes('DIRETOR_ADMINISTRATIVO')){
   return {personId:identified.actor.h.id,roleKey:'DIRETOR_ADMINISTRATIVO',scopeKey:'ADMINISTRACAO'};
  }
  if(activeRoles.includes('PRESIDENTE')){
   return {personId:identified.actor.h.id,roleKey:'PRESIDENTE',scopeKey:'PRESIDENCIA'};
  }
  if(activeRoles.includes('VICE_PRESIDENTE')){
   const vp=dirs.find(d=>d.roleKey==='VICE_PRESIDENTE');
   const sub=get&&get('institutionalPresidentialSubstitutions/current');
   const hasSub=!!(vp&&sub&&sub.active===true&&sub.boardId===vp.idDiretoria&&sub.personId===identified.actor.h.id&&sub.functionId===vp.idVigencia&&Number.isSafeInteger(sub.startsAt)&&Number.isSafeInteger(sub.endsAt)&&sub.startsAt<=now&&now<sub.endsAt&&typeof sub.reason==='string'&&sub.reason.trim().length>=5);
   if(vp?.hasActiveSubstitution===true||hasSub){
    return {personId:identified.actor.h.id,roleKey:'VICE_PRESIDENTE',scopeKey:'PRESIDENCIA'};
   }
  }
  if(activeRoles.includes('DIRETOR_RECURSOS_HUMANOS')){
   return {personId:identified.actor.h.id,roleKey:'DIRETOR_RECURSOS_HUMANOS',scopeKey:'RECURSOS_HUMANOS'};
  }
  return null;
 }

 function canAccessAdmin(get,identity,now,config){
  try{
   if(!identity?.uid||!(now<identity.expiresAt))return {allowed:false,role:null};
   const ctrl=get(CONTROL);
   validateControl(ctrl,config);
   if(Array.isArray(ctrl.actorUids)&&ctrl.actorUids.length>0&&!ctrl.actorUids.includes(identity.uid)){
    return {allowed:false,role:null};
   }
   const identified=A.identify(get,identity.uid,now);
   const role=isAuthorizedDirector(identified,get,now);
   if(!role)return {allowed:false,role:null};
   return {allowed:true,role,identified,control:ctrl};
  }catch{
   return {allowed:false,role:null};
  }
 }

 function identifySelf(get,identity,now,config){
  validateControl(get(CONTROL),config);
  N(identity?.uid&&now<identity.expiresAt,'ACCESS_REVOKED');
  const identified=A.identify(get,identity.uid,now);
  const pid=identified.actor.h.id;
  const person=identified.actor.d['memberIdentities/'+pid];
  const state=identified.derived.state;
  N(person&&person.active===true&&!person.technicalAccount&&!state.blocked,'ACCESS_REVOKED');
  N(['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE','EGRESSO'].includes(state.state),'AUTHORIZATION_DENIED');
  return {personId:pid,person,state:state.state,displayName:person.displayName||'',identified};
 }

 function canManageIncidents(roleKey){
  return ['DIRETOR_ADMINISTRATIVO','PRESIDENTE','VICE_PRESIDENTE'].includes(roleKey);
 }

 function canCreateRequests(roleKey){
  return ['DIRETOR_ADMINISTRATIVO','PRESIDENTE','VICE_PRESIDENTE'].includes(roleKey);
 }

 function visibleAuthoritiesFor(roleKey){
  if(roleKey==='DIRETOR_ADMINISTRATIVO')return ['DIRETOR_ADMINISTRATIVO','DIRETOR_RECURSOS_HUMANOS','PRESIDENCIA','DIRETORIA_COLEGIADA'];
  if(['PRESIDENTE','VICE_PRESIDENTE'].includes(roleKey))return ['PRESIDENCIA','DIRETORIA_COLEGIADA'];
  if(roleKey==='DIRETOR_RECURSOS_HUMANOS')return ['DIRETOR_RECURSOS_HUMANOS'];
  return [];
 }

 function resolveRequestDeadline(requestType,requestedMode,now,holidays){
  const mode=requestedMode||(requestType==='ACCESS'?'COMPLETE_15_DAYS':'OTHER_RIGHT_15_DAYS');
  N(DEADLINE_MODES.includes(mode),'COMMAND_PAYLOAD_INVALID');
  if(mode==='SIMPLIFIED_IMMEDIATE'){
   N(['ACCESS','TREATMENT_INFO'].includes(requestType),'COMMAND_PAYLOAD_INVALID');
   return {deadlineMode:mode,deadlineAt:addBusinessDaysCuiaba(now,1,holidays)};
  }
  return {deadlineMode:mode,deadlineAt:now+15*86400000};
 }

 function requireAdmin(get,identity,now,config){
  const ctrl=validateControl(get(CONTROL),config);
  N(identity?.uid&&now<identity.expiresAt,'ACCESS_REVOKED');
  if(Array.isArray(ctrl.actorUids)&&ctrl.actorUids.length>0){
   N(ctrl.actorUids.includes(identity.uid),'AUTHORIZATION_DENIED');
  }
  const identified=A.identify(get,identity.uid,now);
  const role=isAuthorizedDirector(identified,get,now);
  N(role,'AUTHORIZATION_DENIED');
  return {role,identified,control:ctrl};
 }

 function cuiabaDateCompact(ms){
  return new Date(ms-4*3600000).toISOString().slice(0,10).replace(/-/g,'');
 }

 function cuiabaDayStartMs(ms){
  const offset=4*3600*1000;
  const local=new Date(ms-offset);
  return Date.UTC(local.getUTCFullYear(),local.getUTCMonth(),local.getUTCDate())+offset;
 }

 function cuiabaDateIso(ms){
  return new Date(ms-4*3600000).toISOString().slice(0,10);
 }

 function addBusinessDaysCuiaba(startMs,businessDays,holidays){
  const offset=4*3600*1000; // Cuiaba UTC-04:00
  const holidaySet=new Set(Array.isArray(holidays)?holidays.filter(h=>typeof h==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(h)):[]);
  // Exclude the starting civil day in Cuiaba and end at 23:59:59.999-04:00 of the Nth business day.
  let cur=cuiabaDayStartMs(startMs)-offset;
  let added=0;
  while(added<businessDays){
   cur+=86400000;
   const dow=new Date(cur).getUTCDay();
   const iso=new Date(cur).toISOString().slice(0,10);
   if(dow!==0&&dow!==6&&!holidaySet.has(iso))added++;
  }
  return cur+86399999+offset;
 }

 function computeIncidentDeadlines(awarenessAt,control,initialCommunicationAt=null){
  // Strict compliance: do NOT presume small-agent doubling (6/40) unless formally declared and documented.
  const doubled=control?.smallAgentFormalized===true&&typeof control.smallAgentDeclarationRef==='string'&&control.smallAgentDeclarationRef.trim().length>=3;
  const holidays=Array.isArray(control?.holidays)?control.holidays:[];
  const initialBusinessDays=doubled?6:3;
  const complementBusinessDays=doubled?40:20;
  const initialDeadlineAt=addBusinessDaysCuiaba(awarenessAt,initialBusinessDays,holidays);
  const complementDeadlineEstimatedMaxAt=addBusinessDaysCuiaba(initialDeadlineAt,complementBusinessDays,holidays);
  const anchored=Number.isSafeInteger(initialCommunicationAt)&&initialCommunicationAt>=awarenessAt;
  const complementDeadlineAt=anchored?addBusinessDaysCuiaba(initialCommunicationAt,complementBusinessDays,holidays):null;
  return {
   smallAgentApplied:doubled,
   initialBusinessDays,
   complementBusinessDays,
   initialDeadlineAt,
   initialCommunicationAt:anchored?initialCommunicationAt:null,
   complementDeadlineAnchored:anchored,
   complementDeadlineAt,
   complementDeadlineEstimatedMaxAt,
   deadlineBasis:doubled
    ? 'Resolução CD/ANPD nº 15/2024, Art. 6º, caput, §3º e §8º, e Art. 9º, §6º c/c Art. 14, II da Res. nº 2/2022 (contagem em dobro formalizada; prazo complementar contado a partir da comunicação inicial à ANPD; dias úteis seg-sex Cuiabá -04:00).'
    : 'Resolução CD/ANPD nº 15/2024, Art. 6º, caput e §3º, e Art. 9º, caput (prazo padrão de 3 dias úteis para comunicação inicial e 20 dias úteis para complementação contados da comunicação inicial à ANPD, sem presunção de pequeno porte; dias úteis seg-sex Cuiabá -04:00).'
  };
 }

 function sanitizeRequestDto(doc){
  if(!doc)return null;
  return pick(doc,[
   'schemaVersion','id','protocolCode','revision','requesterType','intakeChannel',
   'personId','institutionalCode','requesterName','contactChannel','verificationMethod',
   'identityDocumentStored','requestType','reusedExistingFlow','linkedFlowRef',
   'subjectSummary','status','routedAuthority','deadlineMode','deadlineAt',
   'decisionOutcome','legalBasisSummary','responseSummary','actionTakenSummary',
   'receivedAt','updatedAt','respondedAt','closedAt','history'
  ]);
 }

 function sanitizeSelfRequestDto(doc){
  if(!doc)return null;
  const dto=sanitizeRequestDto(doc);
  return {
   ...dto,
   history:Array.isArray(doc.history)?doc.history.map(h=>pick(h,['at','action','status','routedAuthority','note'])):[]
  };
 }

 function sanitizeIncidentDto(doc){
  if(!doc)return null;
  const base=pick(doc,[
   'schemaVersion','id','incidentCode','revision','title','summary','severity','status',
   'detectedAt','awarenessAt','initialDeadlineAt','initialCommunicationAt','complementDeadlineAnchored','complementDeadlineAt','complementDeadlineEstimatedMaxAt',
   'initialBusinessDays','complementBusinessDays','smallAgentApplied','deadlineBasis',
   'affectedSystems','affectedCategories','estimatedAffectedCount',
   'involvesSensitiveData','involvesMinorsOrElderlyUnknown','relevantRiskOrDamage',
   'containmentMeasures','responsibleRole','actionsTaken',
   'communicationDecision','decisionRationale','communicationsLog',
   'preventiveMeasures','retentionUntil','createdAt','updatedAt','closedAt','history'
  ]);
  if(base.initialCommunicationAt===undefined)base.initialCommunicationAt=null;
  if(base.complementDeadlineAnchored===undefined)base.complementDeadlineAnchored=false;
  if(base.complementDeadlineEstimatedMaxAt===undefined)base.complementDeadlineEstimatedMaxAt=doc.complementDeadlineAt||null;
  return base;
 }

 function selfRequestList(get,identity,now,config){
  const s=identifySelf(get,identity,now,config);
  const pIx=get('privacyTitularPersonIndex/'+s.personId);
  const ids=Array.isArray(pIx?.requestIds)?pIx.requestIds.slice(-40).reverse():[];
  const requests=ids.map(rid=>get('privacyTitularRequests/'+rid)).filter(d=>d&&d.personId===s.personId).map(sanitizeSelfRequestDto);
  return {
   schemaVersion:'privacy-self-requests-v1',
   personId:s.personId,
   state:s.state,
   officialChannel:'secretaria.geapaufmt@gmail.com',
   existingFlows:{
    profileCorrectionHint:'Para corrigir nome civil, CPF, RGA, curso ou semestre de ingresso, utilize Solicitações de Correção Cadastral em Meu Perfil.',
    privacySelfHint:'Preferências de diretório, comunicação, autorização de imagem e disponibilidade de apresentações são gerenciadas diretamente nesta seção.'
   },
   requests
  };
 }

 function selfRequestSubmit(tx,identity,rawInput,now,config){
  const get=p=>tx.get(p).data();
  const s=identifySelf(get,identity,now,config);
  assertNoIdentityDocPayload(rawInput);
  C.exact(rawInput,['operationId','requestType','subjectSummary','preferredChannel','reusedExistingFlow','linkedFlowRef',...(Object.hasOwn(rawInput,'deadlineMode')?['deadlineMode']:[])]);
  N(C.op(rawInput.operationId),'COMMAND_PAYLOAD_INVALID');
  N(REQUEST_TYPES.includes(rawInput.requestType),'COMMAND_PAYLOAD_INVALID');
  const reused=rawInput.reusedExistingFlow||'NONE';
  N(REUSED_FLOWS.includes(reused),'COMMAND_PAYLOAD_INVALID');
  const subjectSummary=safeText(rawInput.subjectSummary,1000,true,'description');
  const contactChannel=safeText(rawInput.preferredChannel||s.person.contactEmail||'Portal GEAPA (conta autenticada)',160,true);
  const linkedFlowRef=safeText(rawInput.linkedFlowRef||'',120,false);
  const ctrl=get(CONTROL);
  const resolvedDeadline=resolveRequestDeadline(rawInput.requestType,Object.hasOwn(rawInput,'deadlineMode')?rawInput.deadlineMode:null,now,ctrl?.holidays);

  const recPath='privacyGovernanceReceipts/'+rawInput.operationId;
  const reqDigest=C.hash({kind:'SELF_REQ_SUBMIT',uid:identity.uid,pid:s.personId,requestType:rawInput.requestType,deadlineMode:resolvedDeadline.deadlineMode,subjectSummary,contactChannel,reused,linkedFlowRef});
  const oldReceipt=get(recPath);
  if(oldReceipt){
   N(oldReceipt.ownerUid===identity.uid&&oldReceipt.digest===reqDigest,'OPERATION_CONFLICT');
   return {replayed:true,request:sanitizeSelfRequestDto(get('privacyTitularRequests/'+oldReceipt.resourceId))};
  }

  const reqId='PRVREQ_'+rawInput.operationId;
  N(!get('privacyTitularRequests/'+reqId),'OPERATION_CONFLICT');
  const protocolCode='LGPD-'+cuiabaDateCompact(now)+'-'+rawInput.operationId.slice(0,6).toUpperCase();
  const idx=get(REQ_INDEX)||{schemaVersion:'privacy-titular-request-index-v1',revision:0,ids:[]};
  const pIx=get('privacyTitularPersonIndex/'+s.personId)||{schemaVersion:'privacy-titular-person-index-v1',personId:s.personId,revision:0,requestIds:[]};
  const {deadlineMode,deadlineAt}=resolvedDeadline;
  const doc={
   schemaVersion:'privacy-titular-request-v1',
   id:reqId,
   protocolCode,
   revision:1,
   requesterType:s.state==='EGRESSO'?'EGRESSO':'PORTAL_USER',
   intakeChannel:'PORTAL_SELF',
   personId:s.personId,
   institutionalCode:s.person.institutionalCode||null,
   requesterName:s.displayName||'Titular autenticado',
   contactChannel,
   verificationMethod:'PORTAL_AUTHENTICATED_UID_BINDING',
   identityDocumentStored:false,
   requestType:rawInput.requestType,
   reusedExistingFlow:reused,
   linkedFlowRef:linkedFlowRef||null,
   subjectSummary,
   status:'RECEBIDA',
   routedAuthority:'DIRETOR_ADMINISTRATIVO',
   deadlineMode,
   deadlineAt,
   decisionOutcome:'PENDENTE',
   legalBasisSummary:'',
   responseSummary:'',
   actionTakenSummary:'',
   receivedAt:now,
   updatedAt:now,
   respondedAt:null,
   closedAt:null,
   history:[{
    operationId:rawInput.operationId,
    actorUid:identity.uid,
    actorRole:'TITULAR',
    action:'SUBMIT_SELF',
    status:'RECEBIDA',
    routedAuthority:'DIRETOR_ADMINISTRATIVO',
    at:now,
    note:'Solicitação registrada pelo próprio titular em Meu Perfil.'
   }]
  };
  tx.set('privacyTitularRequests/'+reqId,doc);
  tx.set(REQ_INDEX,{schemaVersion:'privacy-titular-request-index-v1',revision:(idx.revision||0)+1,ids:[...(idx.ids||[]).filter(x=>x!==reqId),reqId].slice(-300)});
  tx.set('privacyTitularPersonIndex/'+s.personId,{schemaVersion:'privacy-titular-person-index-v1',personId:s.personId,revision:(pIx.revision||0)+1,requestIds:[...(pIx.requestIds||[]).filter(x=>x!==reqId),reqId].slice(-100)});
  tx.set(recPath,{schemaVersion:'privacy-governance-receipt-v1',operationId:rawInput.operationId,ownerUid:identity.uid,digest:reqDigest,resourceType:'privacyTitularRequests',resourceId:reqId,state:'COMPLETED',at:now});
  const auditId=C.hash({kind:'PRIVACY_TITULAR_REQUEST_SUBMIT',uid:identity.uid,op:rawInput.operationId}).slice(0,32);
  tx.set('memberAudit/'+auditId,{schemaVersion:'privacy-governance-audit-v1',event:'PRIVACY_TITULAR_REQUEST_SUBMITTED',actorUid:identity.uid,personId:s.personId,operationId:rawInput.operationId,resourceId:reqId,requestType:rawInput.requestType,at:now});
  return {replayed:false,request:sanitizeSelfRequestDto(doc)};
 }

 function adminSummary(get,identity,now,config){
  const auth=requireAdmin(get,identity,now,config);
  const allowedAuthorities=visibleAuthoritiesFor(auth.role.roleKey);
  const includeIncidents=canManageIncidents(auth.role.roleKey);
  const reqIx=get(REQ_INDEX);
  const reqIds=Array.isArray(reqIx?.ids)?reqIx.ids.slice(-150).reverse():[];
  const requests=reqIds.map(id=>get('privacyTitularRequests/'+id)).filter(r=>r&&allowedAuthorities.includes(r.routedAuthority)).map(sanitizeRequestDto);
  const incidents=includeIncidents?(()=>{
   const incIx=get(INC_INDEX);
   const incIds=Array.isArray(incIx?.ids)?incIx.ids.slice(-100).reverse():[];
   return incIds.map(id=>get('privacySecurityIncidents/'+id)).filter(Boolean).map(sanitizeIncidentDto);
  })():[];
  return {
   schemaVersion:'privacy-governance-admin-summary-v1',
   actorRole:auth.role.roleKey,
   actorScope:auth.role.scopeKey,
   permissions:{
    canCreateRequests:canCreateRequests(auth.role.roleKey),
    canManageIncidents:includeIncidents,
    canTriageAll:auth.role.roleKey==='DIRETOR_ADMINISTRATIVO',
    visibleAuthorities:allowedAuthorities
   },
   control:{
    revision:auth.control.revision,
    smallAgentFormalized:auth.control.smallAgentFormalized===true,
    smallAgentDeclarationRef:auth.control.smallAgentDeclarationRef||null,
    officialChannel:'secretaria.geapaufmt@gmail.com',
    autoDispatchEnabled:false
   },
   stats:{
    totalRequests:requests.length,
    openRequests:requests.filter(r=>!REQUEST_TERMINAL.includes(r.status)).length,
    overdueRequests:requests.filter(r=>!REQUEST_TERMINAL.includes(r.status)&&r.deadlineAt<now).length,
    totalIncidents:incidents.length,
    openIncidents:incidents.filter(i=>i.status!=='ENCERRADO').length
   },
   requests,
   incidents
  };
 }

 function adminRequestCreate(tx,identity,rawInput,now,config){
  const get=p=>tx.get(p).data();
  const auth=requireAdmin(get,identity,now,config);
  N(canCreateRequests(auth.role.roleKey),'AUTHORIZATION_DENIED');
  assertNoIdentityDocPayload(rawInput);
  C.exact(rawInput,['operationId','requesterType','intakeChannel','requesterName','contactChannel','personId','institutionalCode','verificationMethod','requestType','reusedExistingFlow','linkedFlowRef','subjectSummary','routedAuthority','deadlineMode']);
  N(C.op(rawInput.operationId),'COMMAND_PAYLOAD_INVALID');
  N(REQUESTER_TYPES.includes(rawInput.requesterType),'COMMAND_PAYLOAD_INVALID');
  N(INTAKE_CHANNELS.includes(rawInput.intakeChannel),'COMMAND_PAYLOAD_INVALID');
  N(REQUEST_TYPES.includes(rawInput.requestType),'COMMAND_PAYLOAD_INVALID');
  N(REUSED_FLOWS.includes(rawInput.reusedExistingFlow||'NONE'),'COMMAND_PAYLOAD_INVALID');
  N(ROUTED_AUTHORITIES.includes(rawInput.routedAuthority),'COMMAND_PAYLOAD_INVALID');
  N(visibleAuthoritiesFor(auth.role.roleKey).includes(rawInput.routedAuthority),'AUTHORIZATION_DENIED');
  const resolvedDeadline=resolveRequestDeadline(rawInput.requestType,rawInput.deadlineMode,now,auth.control?.holidays);

  const requesterName=safeText(rawInput.requesterName,140,true);
  const contactChannel=safeText(rawInput.contactChannel,160,true);
  const verificationMethod=safeText(rawInput.verificationMethod,160,true);
  const subjectSummary=safeText(rawInput.subjectSummary,1000,true,'description');
  const linkedFlowRef=safeText(rawInput.linkedFlowRef||'',120,false);
  const personId=rawInput.personId?String(rawInput.personId).trim():null;
  if(personId){
   N(C.id(personId),'COMMAND_PAYLOAD_INVALID');
   // Verify minimal existence without touching memberPrivateProfiles or memberIdentifiers
   N(!!get('memberIdentities/'+personId),'RESOURCE_NOT_FOUND');
  }
  const institutionalCode=rawInput.institutionalCode?safeText(rawInput.institutionalCode,32,false):null;

  const recPath='privacyGovernanceReceipts/'+rawInput.operationId;
  const reqDigest=C.hash({kind:'ADMIN_REQ_CREATE',uid:identity.uid,requesterType:rawInput.requesterType,intakeChannel:rawInput.intakeChannel,requesterName,contactChannel,personId,requestType:rawInput.requestType,subjectSummary,routedAuthority:rawInput.routedAuthority,deadlineMode:rawInput.deadlineMode});
  const oldReceipt=get(recPath);
  if(oldReceipt){
   N(oldReceipt.ownerUid===identity.uid&&oldReceipt.digest===reqDigest,'OPERATION_CONFLICT');
   const replayedReq=get('privacyTitularRequests/'+oldReceipt.resourceId);
   N(replayedReq&&visibleAuthoritiesFor(auth.role.roleKey).includes(replayedReq.routedAuthority),'AUTHORIZATION_DENIED');
   return {replayed:true,request:sanitizeRequestDto(replayedReq)};
  }

  const reqId='PRVREQ_'+rawInput.operationId;
  N(!get('privacyTitularRequests/'+reqId),'OPERATION_CONFLICT');
  const protocolCode='LGPD-'+cuiabaDateCompact(now)+'-'+rawInput.operationId.slice(0,6).toUpperCase();
  const idx=get(REQ_INDEX)||{schemaVersion:'privacy-titular-request-index-v1',revision:0,ids:[]};
  const pIx=personId?(get('privacyTitularPersonIndex/'+personId)||{schemaVersion:'privacy-titular-person-index-v1',personId,revision:0,requestIds:[]}):null;
  const deadlineAt=resolvedDeadline.deadlineAt;
  const doc={
   schemaVersion:'privacy-titular-request-v1',
   id:reqId,
   protocolCode,
   revision:1,
   requesterType:rawInput.requesterType,
   intakeChannel:rawInput.intakeChannel,
   personId,
   institutionalCode,
   requesterName,
   contactChannel,
   verificationMethod,
   identityDocumentStored:false,
   requestType:rawInput.requestType,
   reusedExistingFlow:rawInput.reusedExistingFlow||'NONE',
   linkedFlowRef:linkedFlowRef||null,
   subjectSummary,
   status:'RECEBIDA',
   routedAuthority:rawInput.routedAuthority,
   deadlineMode:rawInput.deadlineMode,
   deadlineAt,
   decisionOutcome:'PENDENTE',
   legalBasisSummary:'',
   responseSummary:'',
   actionTakenSummary:'',
   receivedAt:now,
   updatedAt:now,
   respondedAt:null,
   closedAt:null,
   history:[{
    operationId:rawInput.operationId,
    actorUid:identity.uid,
    actorRole:auth.role.roleKey,
    action:'CREATE_ADMIN',
    status:'RECEBIDA',
    routedAuthority:rawInput.routedAuthority,
    at:now,
    note:'Registro administrativo criado via protocolo oficial de privacidade.'
   }]
  };
  tx.set('privacyTitularRequests/'+reqId,doc);
  tx.set(REQ_INDEX,{schemaVersion:'privacy-titular-request-index-v1',revision:(idx.revision||0)+1,ids:[...(idx.ids||[]).filter(x=>x!==reqId),reqId].slice(-300)});
  if(personId){
   tx.set('privacyTitularPersonIndex/'+personId,{schemaVersion:'privacy-titular-person-index-v1',personId,revision:(pIx.revision||0)+1,requestIds:[...(pIx.requestIds||[]).filter(x=>x!==reqId),reqId].slice(-100)});
  }
  tx.set(recPath,{schemaVersion:'privacy-governance-receipt-v1',operationId:rawInput.operationId,ownerUid:identity.uid,digest:reqDigest,resourceType:'privacyTitularRequests',resourceId:reqId,state:'COMPLETED',at:now});
  const auditId=C.hash({kind:'PRIVACY_TITULAR_REQUEST_CREATE',uid:identity.uid,op:rawInput.operationId}).slice(0,32);
  tx.set('memberAudit/'+auditId,{schemaVersion:'privacy-governance-audit-v1',event:'PRIVACY_TITULAR_REQUEST_CREATED',actorUid:identity.uid,actorRole:auth.role.roleKey,personId:auth.role.personId,targetPersonId:personId,operationId:rawInput.operationId,resourceId:reqId,at:now});
  return {replayed:false,request:sanitizeRequestDto(doc)};
 }

 function adminRequestUpdate(tx,identity,rawInput,now,config){
  const get=p=>tx.get(p).data();
  const auth=requireAdmin(get,identity,now,config);
  assertNoIdentityDocPayload(rawInput);
  C.exact(rawInput,['operationId','requestId','expectedRevision','status','routedAuthority','reusedExistingFlow','linkedFlowRef','decisionOutcome','legalBasisSummary','responseSummary','actionTakenSummary','note']);
  N(C.op(rawInput.operationId)&&C.id(rawInput.requestId)&&C.rev(rawInput.expectedRevision),'COMMAND_PAYLOAD_INVALID');
  N(REQUEST_STATUSES.includes(rawInput.status)&&ROUTED_AUTHORITIES.includes(rawInput.routedAuthority)&&DECISION_OUTCOMES.includes(rawInput.decisionOutcome),'COMMAND_PAYLOAD_INVALID');
  const reused=rawInput.reusedExistingFlow||'NONE';
  N(REUSED_FLOWS.includes(reused),'COMMAND_PAYLOAD_INVALID');

  const legalBasisSummary=safeText(rawInput.legalBasisSummary||'',1000,false,'description');
  const responseSummary=safeText(rawInput.responseSummary||'',1200,false,'description');
  const actionTakenSummary=safeText(rawInput.actionTakenSummary||'',1000,false,'description');
  const linkedFlowRef=safeText(rawInput.linkedFlowRef||'',120,false);
  const note=safeText(rawInput.note||'',600,true,'description');

  const recPath='privacyGovernanceReceipts/'+rawInput.operationId;
  const reqDigest=C.hash({kind:'ADMIN_REQ_UPDATE',uid:identity.uid,requestId:rawInput.requestId,expectedRevision:rawInput.expectedRevision,status:rawInput.status,routedAuthority:rawInput.routedAuthority,reused,linkedFlowRef,decisionOutcome:rawInput.decisionOutcome,legalBasisSummary,responseSummary,actionTakenSummary,note});
  const oldReceipt=get(recPath);
  if(oldReceipt){
   N(oldReceipt.ownerUid===identity.uid&&oldReceipt.digest===reqDigest,'OPERATION_CONFLICT');
   const replayedReq=get('privacyTitularRequests/'+oldReceipt.resourceId);
   N(replayedReq&&visibleAuthoritiesFor(auth.role.roleKey).includes(replayedReq.routedAuthority),'AUTHORIZATION_DENIED');
   return {replayed:true,request:sanitizeRequestDto(replayedReq)};
  }

  const reqPath='privacyTitularRequests/'+rawInput.requestId;
  const cur=get(reqPath);
  N(cur&&cur.schemaVersion==='privacy-titular-request-v1','RESOURCE_NOT_FOUND');
  const allowedAuthorities=visibleAuthoritiesFor(auth.role.roleKey);
  N(allowedAuthorities.includes(cur.routedAuthority),'AUTHORIZATION_DENIED');
  if(auth.role.roleKey==='DIRETOR_RECURSOS_HUMANOS'){
   N(['DIRETOR_RECURSOS_HUMANOS','DIRETOR_ADMINISTRATIVO'].includes(rawInput.routedAuthority),'AUTHORIZATION_DENIED');
  }else if(['PRESIDENTE','VICE_PRESIDENTE'].includes(auth.role.roleKey)){
   N(['PRESIDENCIA','DIRETORIA_COLEGIADA','DIRETOR_ADMINISTRATIVO'].includes(rawInput.routedAuthority),'AUTHORIZATION_DENIED');
  }
  N(cur.status!=='ENCERRADA','INVALID_STATE_TRANSITION');
  C.expectedRevision(rawInput.expectedRevision,cur.revision);

  const isClosingOrResponding=['RESPONDIDA','ENCERRADA'].includes(rawInput.status);
  if(isClosingOrResponding){
   N(rawInput.decisionOutcome!=='PENDENTE','COMMAND_PAYLOAD_INVALID');
   N(responseSummary.length>0&&legalBasisSummary.length>0,'COMMAND_PAYLOAD_INVALID');
   if(cur.requestType==='ELIMINATION'){
    // Never presume automatic grant of elimination; explicit outcome + action/retention basis required.
    N(actionTakenSummary.length>0,'COMMAND_PAYLOAD_INVALID');
   }
  }
  if(rawInput.status==='ENCAMINHADA_FLUXO_EXISTENTE'){
   N(reused!=='NONE','COMMAND_PAYLOAD_INVALID');
  }

  const respondedAt=cur.respondedAt||(isClosingOrResponding?now:null);
  const closedAt=rawInput.status==='ENCERRADA'?now:cur.closedAt;
  const next={
   ...cur,
   revision:cur.revision+1,
   status:rawInput.status,
   routedAuthority:rawInput.routedAuthority,
   reusedExistingFlow:reused,
   linkedFlowRef:linkedFlowRef||null,
   decisionOutcome:rawInput.decisionOutcome,
   legalBasisSummary,
   responseSummary,
   actionTakenSummary,
   updatedAt:now,
   respondedAt,
   closedAt,
   history:[...(cur.history||[]).slice(-49),{
    operationId:rawInput.operationId,
    actorUid:identity.uid,
    actorRole:auth.role.roleKey,
    action:'UPDATE',
    status:rawInput.status,
    routedAuthority:rawInput.routedAuthority,
    at:now,
    note
   }]
  };
  tx.set(reqPath,next);
  tx.set(recPath,{schemaVersion:'privacy-governance-receipt-v1',operationId:rawInput.operationId,ownerUid:identity.uid,digest:reqDigest,resourceType:'privacyTitularRequests',resourceId:cur.id,state:'COMPLETED',at:now});
  const auditId=C.hash({kind:'PRIVACY_TITULAR_REQUEST_UPDATE',uid:identity.uid,op:rawInput.operationId}).slice(0,32);
  tx.set('memberAudit/'+auditId,{schemaVersion:'privacy-governance-audit-v1',event:'PRIVACY_TITULAR_REQUEST_UPDATED',actorUid:identity.uid,actorRole:auth.role.roleKey,personId:auth.role.personId,operationId:rawInput.operationId,resourceId:cur.id,status:next.status,decisionOutcome:next.decisionOutcome,at:now});
  return {replayed:false,request:sanitizeRequestDto(next)};
 }

 function adminIncidentCreate(tx,identity,rawInput,now,config){
  const get=p=>tx.get(p).data();
  const auth=requireAdmin(get,identity,now,config);
  N(canManageIncidents(auth.role.roleKey),'AUTHORIZATION_DENIED');
  assertNoIdentityDocPayload(rawInput);
  C.exact(rawInput,['operationId','title','summary','detectedAt','awarenessAt','severity','affectedSystems','affectedCategories','estimatedAffectedCount','involvesSensitiveData','involvesMinorsOrElderlyUnknown','containmentMeasures','responsibleRole']);
  N(C.op(rawInput.operationId)&&INCIDENT_SEVERITIES.includes(rawInput.severity)&&INCIDENT_RESPONSIBLE_ROLES.includes(rawInput.responsibleRole),'COMMAND_PAYLOAD_INVALID');
  N(Number.isSafeInteger(rawInput.detectedAt)&&Number.isSafeInteger(rawInput.awarenessAt)&&rawInput.detectedAt<=rawInput.awarenessAt&&rawInput.awarenessAt<=now+300000,'COMMAND_PAYLOAD_INVALID');
  N(Number.isSafeInteger(rawInput.estimatedAffectedCount)&&rawInput.estimatedAffectedCount>=0&&rawInput.estimatedAffectedCount<=100000,'COMMAND_PAYLOAD_INVALID');
  N(typeof rawInput.involvesSensitiveData==='boolean'&&typeof rawInput.involvesMinorsOrElderlyUnknown==='boolean','COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(rawInput.affectedSystems)&&rawInput.affectedSystems.length>0&&rawInput.affectedSystems.length<=20,'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(rawInput.affectedCategories)&&rawInput.affectedCategories.length>0&&rawInput.affectedCategories.length<=20,'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(rawInput.containmentMeasures)&&rawInput.containmentMeasures.length<=20,'COMMAND_PAYLOAD_INVALID');

  const title=safeText(rawInput.title,160,true);
  const summary=safeText(rawInput.summary,1600,true,'description');
  const affectedSystems=rawInput.affectedSystems.map(v=>safeText(v,80,true));
  const affectedCategories=rawInput.affectedCategories.map(v=>safeText(v,80,true));
  const containmentMeasures=rawInput.containmentMeasures.map(v=>safeText(v,240,true,'description'));

  const recPath='privacyGovernanceReceipts/'+rawInput.operationId;
  const reqDigest=C.hash({kind:'ADMIN_INC_CREATE',uid:identity.uid,title,summary,detectedAt:rawInput.detectedAt,awarenessAt:rawInput.awarenessAt,severity:rawInput.severity,affectedSystems,affectedCategories,estimatedAffectedCount:rawInput.estimatedAffectedCount,involvesSensitiveData:rawInput.involvesSensitiveData,involvesMinorsOrElderlyUnknown:rawInput.involvesMinorsOrElderlyUnknown,containmentMeasures,responsibleRole:rawInput.responsibleRole});
  const oldReceipt=get(recPath);
  if(oldReceipt){
   N(oldReceipt.ownerUid===identity.uid&&oldReceipt.digest===reqDigest,'OPERATION_CONFLICT');
   return {replayed:true,incident:sanitizeIncidentDto(get('privacySecurityIncidents/'+oldReceipt.resourceId))};
  }

  const deadlines=computeIncidentDeadlines(rawInput.awarenessAt,auth.control);
  const incId='PRVINC_'+rawInput.operationId;
  N(!get('privacySecurityIncidents/'+incId),'OPERATION_CONFLICT');
  const incidentCode='INC-'+cuiabaDateCompact(rawInput.awarenessAt)+'-'+rawInput.operationId.slice(0,6).toUpperCase();
  const idx=get(INC_INDEX)||{schemaVersion:'privacy-security-incident-index-v1',revision:0,ids:[]};
  const retentionUntil=rawInput.awarenessAt+5*365*86400000;
  const status=containmentMeasures.length>0?'EM_CONTENCAO':'DETECTADO';

  const doc={
   schemaVersion:'privacy-security-incident-v1',
   id:incId,
   incidentCode,
   revision:1,
   title,
   summary,
   severity:rawInput.severity,
   status,
   detectedAt:rawInput.detectedAt,
   awarenessAt:rawInput.awarenessAt,
   initialDeadlineAt:deadlines.initialDeadlineAt,
   initialCommunicationAt:deadlines.initialCommunicationAt,
   complementDeadlineAnchored:deadlines.complementDeadlineAnchored,
   complementDeadlineAt:deadlines.complementDeadlineAt,
   complementDeadlineEstimatedMaxAt:deadlines.complementDeadlineEstimatedMaxAt,
   initialBusinessDays:deadlines.initialBusinessDays,
   complementBusinessDays:deadlines.complementBusinessDays,
   smallAgentApplied:deadlines.smallAgentApplied,
   deadlineBasis:deadlines.deadlineBasis,
   affectedSystems,
   affectedCategories,
   estimatedAffectedCount:rawInput.estimatedAffectedCount,
   involvesSensitiveData:rawInput.involvesSensitiveData,
   involvesMinorsOrElderlyUnknown:rawInput.involvesMinorsOrElderlyUnknown,
   relevantRiskOrDamage:'EM_AVALIACAO',
   containmentMeasures,
   responsibleRole:rawInput.responsibleRole,
   actionsTaken:[],
   communicationDecision:'PENDENTE',
   decisionRationale:'',
   communicationsLog:[],
   preventiveMeasures:'',
   retentionUntil,
   createdAt:now,
   updatedAt:now,
   closedAt:null,
   history:[{
    operationId:rawInput.operationId,
    actorUid:identity.uid,
    actorRole:auth.role.roleKey,
    action:'CREATE_INCIDENT',
    status,
    at:now,
    note:'Registro interno de incidente aberto (Res. CD/ANPD nº 15/2024).'
   }]
  };

  tx.set('privacySecurityIncidents/'+incId,doc);
  tx.set(INC_INDEX,{schemaVersion:'privacy-security-incident-index-v1',revision:(idx.revision||0)+1,ids:[...(idx.ids||[]).filter(x=>x!==incId),incId].slice(-200)});
  tx.set(recPath,{schemaVersion:'privacy-governance-receipt-v1',operationId:rawInput.operationId,ownerUid:identity.uid,digest:reqDigest,resourceType:'privacySecurityIncidents',resourceId:incId,state:'COMPLETED',at:now});
  const auditId=C.hash({kind:'PRIVACY_INCIDENT_CREATE',uid:identity.uid,op:rawInput.operationId}).slice(0,32);
  tx.set('memberAudit/'+auditId,{schemaVersion:'privacy-governance-audit-v1',event:'PRIVACY_SECURITY_INCIDENT_CREATED',actorUid:identity.uid,actorRole:auth.role.roleKey,personId:auth.role.personId,operationId:rawInput.operationId,resourceId:incId,severity:doc.severity,at:now});
  return {replayed:false,incident:sanitizeIncidentDto(doc)};
 }

 function adminIncidentUpdate(tx,identity,rawInput,now,config){
  const get=p=>tx.get(p).data();
  const auth=requireAdmin(get,identity,now,config);
  N(canManageIncidents(auth.role.roleKey),'AUTHORIZATION_DENIED');
  assertNoIdentityDocPayload(rawInput);
  C.exact(rawInput,['operationId','incidentId','expectedRevision','status','severity','relevantRiskOrDamage','containmentMeasures','actionTaken','communicationDecision','decisionRationale','communicationEntry','preventiveMeasures','note']);
  N(C.op(rawInput.operationId)&&C.id(rawInput.incidentId)&&C.rev(rawInput.expectedRevision),'COMMAND_PAYLOAD_INVALID');
  N(INCIDENT_STATUSES.includes(rawInput.status)&&INCIDENT_SEVERITIES.includes(rawInput.severity)&&INCIDENT_RISKS.includes(rawInput.relevantRiskOrDamage)&&COMMUNICATION_DECISIONS.includes(rawInput.communicationDecision),'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(rawInput.containmentMeasures)&&rawInput.containmentMeasures.length<=30,'COMMAND_PAYLOAD_INVALID');

  const containmentMeasures=rawInput.containmentMeasures.map(v=>safeText(v,240,true,'description'));
  const actionTaken=safeText(rawInput.actionTaken||'',500,false,'description');
  const decisionRationale=safeText(rawInput.decisionRationale||'',1200,false,'description');
  const preventiveMeasures=safeText(rawInput.preventiveMeasures||'',1200,false,'description');
  const note=safeText(rawInput.note||'',600,true,'description');

  let commEntry=null;
  if(rawInput.communicationEntry!==null&&rawInput.communicationEntry!==undefined){
   C.exact(rawInput.communicationEntry,['recipient','kind','recordedAt','protocolRef','summary']);
   N(['ANPD','TITULARES','UFMT','DIRETORIA'].includes(rawInput.communicationEntry.recipient),'COMMAND_PAYLOAD_INVALID');
   N(['INICIAL','COMPLEMENTAR','INTERNA','RETIFICACAO'].includes(rawInput.communicationEntry.kind),'COMMAND_PAYLOAD_INVALID');
   N(Number.isSafeInteger(rawInput.communicationEntry.recordedAt),'COMMAND_PAYLOAD_INVALID');
   commEntry={
    recipient:rawInput.communicationEntry.recipient,
    kind:rawInput.communicationEntry.kind,
    recordedAt:rawInput.communicationEntry.recordedAt,
    protocolRef:safeText(rawInput.communicationEntry.protocolRef||'',120,false),
    summary:safeText(rawInput.communicationEntry.summary,500,true,'description'),
    // Explicit record confirming manual registration, never automated dispatch.
    dispatchedAutomatically:false
   };
  }

  const recPath='privacyGovernanceReceipts/'+rawInput.operationId;
  const reqDigest=C.hash({kind:'ADMIN_INC_UPDATE',uid:identity.uid,incidentId:rawInput.incidentId,expectedRevision:rawInput.expectedRevision,status:rawInput.status,severity:rawInput.severity,relevantRiskOrDamage:rawInput.relevantRiskOrDamage,containmentMeasures,actionTaken,communicationDecision:rawInput.communicationDecision,decisionRationale,commEntry,preventiveMeasures,note});
  const oldReceipt=get(recPath);
  if(oldReceipt){
   N(oldReceipt.ownerUid===identity.uid&&oldReceipt.digest===reqDigest,'OPERATION_CONFLICT');
   return {replayed:true,incident:sanitizeIncidentDto(get('privacySecurityIncidents/'+oldReceipt.resourceId))};
  }

  const incPath='privacySecurityIncidents/'+rawInput.incidentId;
  const cur=get(incPath);
  N(cur&&cur.schemaVersion==='privacy-security-incident-v1','RESOURCE_NOT_FOUND');
  N(cur.status!=='ENCERRADO','INVALID_STATE_TRANSITION');
  C.expectedRevision(rawInput.expectedRevision,cur.revision);
  if(commEntry){
   N(commEntry.recordedAt>=cur.awarenessAt&&commEntry.recordedAt<=now+300000,'COMMAND_PAYLOAD_INVALID');
  }

  const nextActions=actionTaken?[...(cur.actionsTaken||[]).slice(-39),{at:now,actorRole:auth.role.roleKey,summary:actionTaken}]:(cur.actionsTaken||[]);
  const nextComms=commEntry?[...(cur.communicationsLog||[]).slice(-29),commEntry]:(cur.communicationsLog||[]);
  const anpdInitialTimes=nextComms.filter(c=>c.recipient==='ANPD'&&c.kind==='INICIAL'&&Number.isSafeInteger(c.recordedAt)).map(c=>c.recordedAt);
  if(Number.isSafeInteger(cur.initialCommunicationAt))anpdInitialTimes.push(cur.initialCommunicationAt);
  const earliestAnpdInitialAt=anpdInitialTimes.length?Math.min(...anpdInitialTimes):null;
  const deadlines=computeIncidentDeadlines(cur.awarenessAt,auth.control,earliestAnpdInitialAt);

  if(['COMUNICACAO_DECIDIDA','ENCERRADO'].includes(rawInput.status)){
   N(rawInput.communicationDecision!=='PENDENTE'&&decisionRationale.length>0,'COMMAND_PAYLOAD_INVALID');
   N(rawInput.relevantRiskOrDamage!=='EM_AVALIACAO','COMMAND_PAYLOAD_INVALID');
   if(rawInput.relevantRiskOrDamage==='RELEVANTE'){
    N(rawInput.communicationDecision==='COMUNICACAO_ANPD_E_TITULARES','INCIDENT_COMMUNICATION_REQUIRED');
   }
   if(rawInput.communicationDecision==='DISPENSADA_FUNDAMENTADA'){
    N(rawInput.relevantRiskOrDamage==='NAO_RELEVANTE'&&decisionRationale.length>=20,'COMMAND_PAYLOAD_INVALID');
   }
  }
  if(rawInput.status==='ENCERRADO'){
   N(preventiveMeasures.length>0,'COMMAND_PAYLOAD_INVALID');
   if(rawInput.relevantRiskOrDamage==='RELEVANTE'||rawInput.communicationDecision==='COMUNICACAO_ANPD_E_TITULARES'){
    const hasAnpdInitial=Number.isSafeInteger(cur.initialCommunicationAt)||nextComms.some(c=>c.recipient==='ANPD'&&c.kind==='INICIAL'&&(String(c.protocolRef||'').trim().length>0||String(c.summary||'').trim().length>0));
    const hasTitularesInitial=nextComms.some(c=>c.recipient==='TITULARES'&&c.kind==='INICIAL'&&String(c.summary||'').trim().length>0);
    N(hasAnpdInitial&&hasTitularesInitial,'INCIDENT_COMMUNICATION_REQUIRED');
   }
  }

  const next={
   ...cur,
   revision:cur.revision+1,
   status:rawInput.status,
   severity:rawInput.severity,
   relevantRiskOrDamage:rawInput.relevantRiskOrDamage,
   initialDeadlineAt:deadlines.initialDeadlineAt,
   initialCommunicationAt:deadlines.initialCommunicationAt,
   complementDeadlineAnchored:deadlines.complementDeadlineAnchored,
   complementDeadlineAt:deadlines.complementDeadlineAt,
   complementDeadlineEstimatedMaxAt:deadlines.complementDeadlineEstimatedMaxAt,
   initialBusinessDays:deadlines.initialBusinessDays,
   complementBusinessDays:deadlines.complementBusinessDays,
   smallAgentApplied:deadlines.smallAgentApplied,
   deadlineBasis:deadlines.deadlineBasis,
   containmentMeasures,
   actionsTaken:nextActions,
   communicationDecision:rawInput.communicationDecision,
   decisionRationale,
   communicationsLog:nextComms,
   preventiveMeasures,
   updatedAt:now,
   closedAt:rawInput.status==='ENCERRADO'?now:cur.closedAt,
   history:[...(cur.history||[]).slice(-49),{
    operationId:rawInput.operationId,
    actorUid:identity.uid,
    actorRole:auth.role.roleKey,
    action:'UPDATE_INCIDENT',
    status:rawInput.status,
    at:now,
    note
   }]
  };
  tx.set(incPath,next);
  tx.set(recPath,{schemaVersion:'privacy-governance-receipt-v1',operationId:rawInput.operationId,ownerUid:identity.uid,digest:reqDigest,resourceType:'privacySecurityIncidents',resourceId:cur.id,state:'COMPLETED',at:now});
  const auditId=C.hash({kind:'PRIVACY_INCIDENT_UPDATE',uid:identity.uid,op:rawInput.operationId}).slice(0,32);
  tx.set('memberAudit/'+auditId,{schemaVersion:'privacy-governance-audit-v1',event:'PRIVACY_SECURITY_INCIDENT_UPDATED',actorUid:identity.uid,actorRole:auth.role.roleKey,personId:auth.role.personId,operationId:rawInput.operationId,resourceId:cur.id,status:next.status,communicationDecision:next.communicationDecision,at:now});
  return {replayed:false,incident:sanitizeIncidentDto(next)};
 }

 return Object.freeze({
  CONTROL,
  REQUEST_TYPES,
  REQUEST_STATUSES,
  DECISION_OUTCOMES,
  INCIDENT_STATUSES,
  COMMUNICATION_DECISIONS,
  canAccessAdmin,
  computeIncidentDeadlines,
  selfRequestList,
  selfRequestSubmit,
  adminSummary,
  adminRequestCreate,
  adminRequestUpdate,
  adminIncidentCreate,
  adminIncidentUpdate
 });
}
