// Canonical SELF privacy center, titular rights (LGPD Art. 18), granular consent
// controls, and Art. 18 sanitized JSON export. Never leaks third-party internal
// fields, UIDs, hashes, or admin secrets; never bypasses membership/state fences.
function f4MemberPrivacySelf_(){
 const C=f4Core_(),F=f4Firestore_(),A=f4MemberAuthz_(),N=C.need;
 const CONTROL='memberPrivacyControl/current';
 const needCode=(ok,code)=>{if(!ok){const e=new Error(code);e.code=code;throw e;}};
 const ELIGIBLE_STATES=['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE','EGRESSO'];
 const COMM_CATEGORIES=['ACADEMIC_EVENTS','OPPORTUNITIES_AND_PARTNERSHIPS','INSTITUTIONAL_NEWS','ALUMNI_AND_RECOGNITION'];
 const COMM_CHANNELS=['email','portal','phoneWhatsapp'];
 const EXPORT_RATE_WINDOW_MS=10*60*1000,MAX_EXPORTS_PER_WINDOW=10;
 const STRIP_KEYS=new Set([
  'uid','actorUid','ownerUid','createdBy','createdByUid','approvedBy','decidedBy',
  'registeredBy','conferredBy','issuerRef','internalReason','observacaoInterna',
  'observacaoInternaMaterial','observacoesInternas','baseValueHash','contentHash',
  'materialHash','previousHash','registrationDigest','ticketId','objectId','fileId',
  'bucket','policyRevision','authorityEpoch','subjectEpoch','readAuthzEpoch',
  'bindingVersion','token','secret','password','authorization','claimId','approvalId',
  'operationId','domainVersion','sourceRevision','occupationId'
 ]);

 function wire(v){
  if(v&&typeof v.toMillis==='function')return new Date(v.toMillis()).toISOString();
  if(Array.isArray(v))return v.map(wire);
  if(v&&typeof v==='object')return Object.fromEntries(Object.entries(v).map(([k,val])=>[k,wire(val)]));
  return v;
 }

 function iso(ms){
  return Number.isSafeInteger(ms)?new Date(ms).toISOString():(ms&&typeof ms.toMillis==='function'?new Date(ms.toMillis()).toISOString():null);
 }

 function pickAllowed_(obj,keys){
  if(!obj||typeof obj!=='object')return null;
  const out={};
  for(const k of keys){
   if(Object.hasOwn(obj,k)&&obj[k]!==undefined)out[k]=obj[k];
  }
  return out;
 }

 function canUsePhoneForCommunication(priv){
  return Boolean(priv&&typeof priv.phone==='string'&&priv.phone.trim().length>0&&priv.phoneConfirmationStatus==='CONFIRMED');
 }

 function buildCommDefaults(enabled,phoneOk){
  const flag=enabled===true;
  return {
   optionalEnabled:flag,
   categories:Object.fromEntries(COMM_CATEGORIES.map(k=>[k,flag])),
   channels:{email:flag,portal:flag,phoneWhatsapp:flag&&phoneOk}
  };
 }

 function resolveEffectiveCommunicationState(priv,commPrefs){
  const phoneOk=canUsePhoneForCommunication(priv);
  if(commPrefs&&commPrefs.schemaVersion==='member-communication-preferences-v1'){
   const mirrorRevoked=priv&&Object.hasOwn(priv,'optionalCommunications')&&priv.optionalCommunications===false;
   const opt=commPrefs.optionalEnabled===true&&!mirrorRevoked;
   const defaults=buildCommDefaults(opt,phoneOk);
   if(!opt){
    return {
     source:'COMMUNICATION_PREFERENCES',
     revision:commPrefs.revision||0,
     optionalEnabled:false,
     categories:Object.fromEntries(COMM_CATEGORIES.map(k=>[k,false])),
     channels:{email:false,portal:false,phoneWhatsapp:false},
     phoneOk
    };
   }
   const categories=Object.fromEntries(COMM_CATEGORIES.map(k=>[k,commPrefs.categories?.[k]===true]));
   const channels={
    email:commPrefs.channels?.email===true,
    portal:commPrefs.channels?.portal===true,
    phoneWhatsapp:commPrefs.channels?.phoneWhatsapp===true&&phoneOk
   };
   return {source:'COMMUNICATION_PREFERENCES',revision:commPrefs.revision||0,optionalEnabled:true,categories,channels,phoneOk};
  }
  const hasLegacyFlag=Boolean(priv&&typeof priv.optionalCommunications==='boolean');
  const opt=priv?.optionalCommunications===true;
  const defaults=buildCommDefaults(opt,phoneOk);
  return {
   source:hasLegacyFlag?'LEGACY_PROFILE_MIRROR':'DEFAULT_OFF',
   revision:0,
   optionalEnabled:opt,
   categories:defaults.categories,
   channels:defaults.channels,
   phoneOk
  };
 }

 function syncCommunicationPreferences(oldComm,nextPriv,now,id,opts={}){
  if(!C.id(id)||!nextPriv)return null;
  const phoneOk=canUsePhoneForCommunication(nextPriv);
  const optionalChanged=opts.optionalChanged===true;
  const phoneChanged=opts.phoneChanged===true;
  if(optionalChanged){
   const opt=nextPriv.optionalCommunications===true;
   const defaults=buildCommDefaults(opt,phoneOk);
   const categories=opt&&oldComm?.categories&&Object.values(oldComm.categories).some(v=>v===true)
    ?Object.fromEntries(COMM_CATEGORIES.map(k=>[k,oldComm.categories[k]===true]))
    :defaults.categories;
   const channels=opt&&oldComm?.channels&&Object.values(oldComm.channels).some(v=>v===true)
    ?{email:oldComm.channels.email===true,portal:oldComm.channels.portal===true,phoneWhatsapp:oldComm.channels.phoneWhatsapp===true&&phoneOk}
    :defaults.channels;
   return {
    schemaVersion:'member-communication-preferences-v1',
    id,
    personId:id,
    revision:(oldComm?.revision||0)+1,
    optionalEnabled:opt,
    categories,
    channels,
    updatedAt:now
   };
  }
  if(phoneChanged&&oldComm&&oldComm.channels?.phoneWhatsapp===true&&!phoneOk){
   return {
    schemaVersion:'member-communication-preferences-v1',
    id,
    personId:id,
    revision:(oldComm.revision||0)+1,
    optionalEnabled:oldComm.optionalEnabled===true&&nextPriv.optionalCommunications!==false,
    categories:Object.fromEntries(COMM_CATEGORIES.map(k=>[k,oldComm.categories?.[k]===true])),
    channels:{email:oldComm.channels?.email===true,portal:oldComm.channels?.portal===true,phoneWhatsapp:false},
    updatedAt:now
   };
  }
  return null;
 }

 function canSendOptionalCommunication(priv,commPrefs,category,channel){
  if(!COMM_CATEGORIES.includes(category)||!COMM_CHANNELS.includes(channel))return false;
  const eff=resolveEffectiveCommunicationState(priv,commPrefs);
  if(!eff.optionalEnabled)return false;
  if(eff.categories[category]!==true)return false;
  if(eff.channels[channel]!==true)return false;
  if(channel==='phoneWhatsapp'&&!eff.phoneOk)return false;
  return true;
 }

 function sanitizeExportValue_(val,depth=0,parentKey=''){
  if(depth>12)return null;
  if(val===null||val===undefined)return null;
  if(typeof val.toMillis==='function')return new Date(val.toMillis()).toISOString();
  if(Array.isArray(val))return val.map(item=>sanitizeExportValue_(item,depth+1,parentKey));
  if(typeof val==='object'){
   const out={};
   for(const [k,v] of Object.entries(val)){
    if(STRIP_KEYS.has(k))continue;
    if(parentKey==='review'&&k==='note')continue;
    if((parentKey==='decision'||parentKey==='history')&&['actorUid','createdByUid'].includes(k))continue;
    out[k]=sanitizeExportValue_(v,depth+1,k);
   }
   return out;
  }
  return val;
 }

 function validateControl(get){
  const ctrl=get(CONTROL);
  N(ctrl&&ctrl.schemaVersion==='member-privacy-control-v1'&&ctrl.enabled===true,'PILOT_DISABLED');
  return ctrl;
 }

 function identifySubject(get,identity,now){
  C.exact(identity,['uid','expiresAt']);
  N(C.id(identity.uid)&&Number.isSafeInteger(identity.expiresAt)&&now<identity.expiresAt,'ACCESS_REVOKED');
  validateControl(get);
  const technical=typeof f4DevAdmin_==='function'?f4DevAdmin_().profile(get,identity.uid,now):null;
  const identified=technical?f4DevAdmin_().identify(get,identity.uid,now):A.identify(get,identity.uid,now);
  const id=identified.binding.idPessoa,person=identified.person,state=identified.derived.state.state;
  N(person&&person.active===true&&!person.technicalAccount&&!identified.derived.state.blocked&&ELIGIBLE_STATES.includes(state),'ACCESS_REVOKED');
  let authRequest=null,authProof=null;
  if(!technical){
   const control=identified.control,sp=control.selfReadPolicy;
   N(sp&&C.id(sp.policyId),'ACCESS_REVOKED');
   const mask=Array.isArray(sp.fieldMasks?.MEMBERS_SELF_READ)&&sp.fieldMasks.MEMBERS_SELF_READ.length?(sp.fieldMasks.MEMBERS_SELF_READ.includes('idPessoa')?['idPessoa']:[sp.fieldMasks.MEMBERS_SELF_READ[0]]):['idPessoa'];
   authRequest={
    schemaVersion:'member-authz-request-v13',
    uid:identity.uid,
    kind:'SELF',
    capability:'MEMBERS_SELF_READ',
    sourceId:sp.policyId,
    functionId:null,
    actorScope:null,
    expected:{
     authorityEpoch:control.epoch,
     policyEpoch:control.policyEpoch,
     readAuthzEpoch:control.readAuthzEpoch,
     subjectEpoch:identified.subject.authzEpoch,
     bindingVersion:identified.binding.bindingVersion,
     personRevision:identified.actor.h.revision,
     authorizationRevision:sp.policyRevision
    },
    tokenExpiresAt:F.Timestamp.fromMillis(identity.expiresAt),
    admissionExpiresAt:F.Timestamp.fromMillis(identity.expiresAt),
    target:{
     personId:id,
     scopeKey:null,
     boardId:null,
     roleKey:null,
     resources:['memberCurrentStates/'+id],
     caseId:null,
     purpose:null,
     fieldMask:mask,
     linkId:null,
     effect:null,
     effectiveDate:null
    },
    evidenceRefs:[]
   };
   authProof=A.authorize(get,authRequest,now).proof;
  }
  return {identified,id,person,state,technical:Boolean(technical),authRequest,authProof};
 }

 function recheckSubjectAuthz(get,sub,now){
  if(sub?.authRequest&&sub?.authProof)A.recheck(get,sub.authRequest,sub.authProof,now);
 }

 function loadEnrollments(get,id,enrollmentIds){
  const list=Array.isArray(enrollmentIds)?[...new Set(enrollmentIds)].filter(eid=>C.id(eid)).slice(0,20):[];
  const out=[];
  for(const eid of list){
   const e=get('memberEnrollments/'+eid);
   if(e&&e.personId===id)out.push(e);
  }
  out.sort((a,b)=>(a.createdAt||0)-(b.createdAt||0)||String(a.id).localeCompare(String(b.id)));
  return out;
 }

 function resolveImageAuthorizationState(get,id,enrollmentIds){
  const enrollments=loadEnrollments(get,id,enrollmentIds);
  const onboardingHistory=[];
  for(const e of enrollments){
   if(e.imageManifestation){
    const im=e.imageManifestation;
    onboardingHistory.push({
     enrollmentId:e.id,
     enrollmentStatus:e.status||null,
     state:im.state,
     purpose:im.purpose||null,
     termVersion:im.termVersion||null,
     text:im.text||null,
     at:iso(im.at)
    });
   }
  }
  const ix=get('memberPrivacyImageIndexes/'+id);
  const postOnboardingHistory=[];
  if(ix&&Array.isArray(ix.manifestationIds)){
   for(const mid of ix.manifestationIds){
    const m=get('memberPrivacyImageManifestations/'+mid);
    if(m&&m.personId===id){
     postOnboardingHistory.push({
      id:m.id,
      revision:m.revision,
      decision:m.decision,
      meaning:m.meaning,
      purpose:m.purpose||null,
      supersedesEnrollmentId:m.supersedesEnrollmentId||null,
      previousManifestationId:m.previousManifestationId||null,
      at:iso(m.at)
     });
    }
   }
   postOnboardingHistory.sort((a,b)=>String(b.at||'').localeCompare(String(a.at||''))||b.revision-a.revision);
  }
  const latestPost=postOnboardingHistory[0]||null;
  const latestOnboard=onboardingHistory.length?onboardingHistory[onboardingHistory.length-1]:null;
  const effectiveState=latestPost?latestPost.decision:(latestOnboard?latestOnboard.state:'NOT_RECORDED');
  const currentSource=latestPost?'POST_ONBOARDING':(latestOnboard?'ONBOARDING':'NONE');
  return {
   effectiveState,
   currentSource,
   revision:ix?.revision||0,
   latestAt:latestPost?latestPost.at:(latestOnboard?latestOnboard.at:null),
   canGrant:effectiveState!=='GRANTED',
   canDecline:effectiveState!=='DECLINED',
   canRevoke:effectiveState==='GRANTED',
   onboardingHistory,
   postOnboardingHistory
  };
 }

 function listPresentationUnits(query,id){
  if(typeof query!=='function')return {units:[],truncated:false};
  const all=[];
  let cursor=null,truncated=false;
  for(let page=0;page<4;page++){
   const rows=query({
    collection:'presentationUnitHeads',
    filters:[{field:'personRef',op:'EQUAL',value:{kind:'person',id}}],
    limit:26,
    order:[{field:'__name__',direction:'ASCENDING'}],
    ...(cursor?{cursor:[cursor]}:{})
   });
   for(const r of rows){if(r?.data)all.push(r.data);}
   if(rows.length<26)break;
   if(page===3){truncated=true;break;}
   const last=rows[rows.length-1]?.data?.id;
   if(!last){truncated=true;break;}
   const dbPath='projects/'+f4ExecutionConfig_().projectId+'/databases/(default)/documents/'+(typeof f4DevBoundary_==='function'&&f4DevBoundary_().root?f4DevBoundary_().root+'/':'')+'presentationUnitHeads/'+last;
   cursor=new F.DocumentReference(dbPath);
  }
  return {units:all,truncated};
 }

 function listPresentationSubmissions(get,query,id){
  const listed=listPresentationUnits(query,id),units=listed.units;
  const items=[];
  const seenSubIds=new Set();
  let submissionsTruncated=false;
  for(const u of units){
   if(!u.presentationRef?.id)continue;
   const pr=get('canonicalPresentations/'+u.presentationRef.id);
   if(!pr||pr.personRef?.id!==id)continue;
   const rq=pr.materialRequirementRef?get('presentationMaterialRequirements/'+pr.materialRequirementRef.id):null;
   const currentSubId=rq?.currentSubmissionRef?.id||null;
   const pubPres=get('publicPresentations/'+pr.id);
   const pubMat=get('publicPresentationMaterials/'+pr.id);
   let subs=[];
   if(typeof query==='function'){
    const qRows=query({
     collection:'presentationMaterialSubmissions',
     filters:[{field:'presentationRef',op:'EQUAL',value:u.presentationRef}],
     limit:20,
     order:[{field:'__name__',direction:'ASCENDING'}]
    });
    if(qRows.length===20)submissionsTruncated=true;
    subs=qRows.map(r=>r.data).filter(Boolean);
   }
   if(currentSubId&&!subs.some(s=>s.id===currentSubId)){
    const cs=get('presentationMaterialSubmissions/'+currentSubId);
    if(cs)subs.push(cs);
   }
   for(const sub of subs){
    if(!sub||sub.personRef?.id!==id||seenSubIds.has(sub.id))continue;
    seenSubIds.add(sub.id);
    if(!sub.publicAvailabilityAuthorization)continue;
    const orig=sub.publicAvailabilityAuthorization;
    const avState=get('presentationMaterialAvailabilityStates/'+sub.id);
    const revoked=avState?.status==='REVOKED';
    const effectiveAuthorized=revoked?false:(orig.authorized===true);
    const isCurrentSubmission=currentSubId===sub.id;
    const matchesPubMat=Boolean(pubMat&&(pubMat.submissionId?pubMat.submissionId===sub.id:isCurrentSubmission));
    const matchesPubPres=Boolean(pubPres?.materialPubliclyAvailable===true&&(pubPres.submissionId?pubPres.submissionId===sub.id:isCurrentSubmission));
    const isPublishedSubmission=matchesPubMat||matchesPubPres;
    items.push({
     presentationId:pr.id,
     unitId:'APU_'+u.id,
     submissionId:sub.id,
     cycleId:pr.cycleRef?.id||u.cycleRef?.id||'',
     title:pr.title||'Apresentação acadêmica',
     isCurrentSubmission,
     isPublishedSubmission,
     originalAuthorized:orig.authorized===true,
     effectiveAuthorized,
     effectiveStatus:revoked?'REVOKED':(orig.authorized===true?'AUTHORIZED':'DECLINED'),
     meaning:revoked?'PUBLIC_MATERIAL_AVAILABILITY_REVOKED':(orig.meaning||''),
     instrumentId:orig.instrumentId||'',
     versionId:orig.versionId||'',
     versionNumber:orig.versionNumber||null,
     purposeId:orig.purposeId||'',
     recordedAt:iso(orig.recordedAt),
     revokedAt:avState?.revokedAt?iso(avState.revokedAt):null,
     revocationId:avState?.revocationId||null,
     canRevoke:orig.authorized===true&&!revoked,
     publicMaterialActive:isPublishedSubmission
    });
   }
  }
  items.sort((a,b)=>String(b.recordedAt||'').localeCompare(String(a.recordedAt||''))||a.submissionId.localeCompare(b.submissionId));
  return {units,items,truncated:listed.truncated||submissionsTruncated};
 }

 function buildDirectorySummary(get,id,person,state,blocked,priv){
  const pref=get('memberDirectoryPreferences/'+id);
  const eligibleForPublicDirectory=person.active===true&&!person.technicalAccount&&state==='MEMBRO_EFETIVO'&&!blocked;
  if(!pref){
   return {
    configured:false,
    schemaVersion:null,
    revision:0,
    publicKey:null,
    hidden:true,
    photoUrl:priv?.photoUrl||null,
    photoRevoked:false,
    publicListed:false,
    eligibleForPublicDirectory,
    approvedCategories:[]
   };
  }
  const idx=get('publicMemberDirectoryIndex/current');
  const pubDoc=pref.publicKey?get('publicMemberDirectory/'+pref.publicKey):null;
  const publicListed=Boolean(pubDoc&&(!idx||(Array.isArray(idx.keys)&&idx.keys.includes(pref.publicKey))));
  return {
   configured:true,
   schemaVersion:pref.schemaVersion,
   revision:pref.revision||0,
   publicKey:pref.publicKey||null,
   hidden:pref.hidden===true,
   photoUrl:pref.photoUrl||null,
   photoRevoked:pref.photoRevoked===true,
   publicListed,
   eligibleForPublicDirectory,
   approvedCategories:Array.isArray(pref.approvedCategories)?pref.approvedCategories.slice():[]
  };
 }

 function buildCommunicationSummary(get,id,priv){
  const comm=get('memberCommunicationPreferences/'+id);
  const eff=resolveEffectiveCommunicationState(priv,comm);
  return {
   revision:eff.revision,
   profileRevision:priv?.revision||0,
   optionalEnabled:eff.optionalEnabled,
   categories:eff.categories,
   channels:eff.channels,
   phonePresent:Boolean(priv?.phone),
   phoneConfirmationStatus:priv?.phoneConfirmationStatus||null,
   phoneConfirmed:eff.phoneOk,
   canUsePhoneWhatsapp:eff.phoneOk,
   essentialNotice:'Comunicações regimentais, prazos de atividades e segurança da conta permanecem sempre ativos enquanto houver vínculo ou necessidade institucional.'
  };
 }

 function buildTransparencySummary(){
  return {
   controller:'GEAPA — Grupo de Estudos em Agricultura de Precisão e Aplicada (UFMT/Sinop, ente privado despersonalizado)',
   officialChannel:'secretaria.geapaufmt@gmail.com',
   legalResponseNotice:'Fornecimento imediato simplificado (Art. 19, I) ou declaração clara e completa em até 15 dias para confirmação/acesso (Art. 19, II LGPD); atendimento administrativo dos demais pedidos do Art. 18 em prazo razoável.',
   automaticDeletionSupported:false,
   autoDeletionNotice:'A eliminação ou anonimização definitiva de registros não ocorre de forma automática pelo Portal; solicitações de eliminação/oposição dependem de análise administrativa pelo canal oficial.',
   retentionSummary:[
    {code:'RET-01',label:'Atos institucionais, vínculos históricos, funções, atas, nomeações e certificados',policy:'Permanente (acervo histórico institucional sem alteração retroativa)'},
    {code:'RET-02',label:'Contatos de egressos e desligados',policy:'Sem prazo automático de 2 anos; avaliado conforme finalidade, necessidade, revisão periódica, oposição e preferências individuais'},
    {code:'RET-03',label:'CPF e RGA pós-vínculo',policy:'Sem prazo arbitrário; descarte planejado apenas após encerramento definitivo do vínculo, resolução de pendências de certificação (CPF) e preservação independente de curso, instituição, câmpus e semestre de ingresso (RGA)'},
    {code:'RET-06',label:'Manifestações documentais e auditorias',policy:'5 anos para rastreabilidade e defesa regular de direitos'},
    {code:'RET-08',label:'Justificativas e comprovantes',policy:'Eliminação planejada em 90 dias pós-decisão definitiva, sujeita à revisão normativa'}
   ],
   exportCoverage:{
    included:['Identificação canônica e perfil privado','Identificadores próprios (CPF/RGA cadastrados sem hashes)','Resumo sanitizado do vínculo de conta','Vínculos, funções e relações institucionais','Preferências de diretório e comunicação','Histórico de ingresso e manifestação de imagem','Manifestações documentais e ciências normativas','Correções cadastrais e solicitações voluntárias próprias','Notificações, frequência, justificativas (sem notas internas da Diretoria) e apresentações próprias'],
    administrativeHandlingRequired:['Casos de acompanhamento RH (memberAttendanceCases) e pareceres internos','Arquivos binários originais em armazenamento protegido (solicitar via secretaria.geapaufmt@gmail.com)','Trilhas de auditoria técnica/segurança e logs operacionais','Pedidos de eliminação definitiva, bloqueio ou contestação de histórico']
   }
  };
 }

 function summary(get,query,identity,now,options={}){
  C.exact(options,[...(Object.hasOwn(options,'enrollmentIds')?['enrollmentIds']:[])]);
  const sub=identifySubject(get,identity,now);
  const {identified,id,person,state}=sub;
  const priv=identified.actor.d['memberPrivateProfiles/'+id]||null;
  const course=priv?.courseId?get('memberCourseCatalog/'+priv.courseId):null;
  const nom=f4MemberNames_().present(person,priv);
  const pres=listPresentationSubmissions(get,query,id);
  const directory=buildDirectorySummary(get,id,person,state,identified.derived.state.blocked,priv);
  const imageAuth=resolveImageAuthorizationState(get,id,options.enrollmentIds||[]);
  const communications=buildCommunicationSummary(get,id,priv);
  recheckSubjectAuthz(get,sub,now);
  return {
   schemaVersion:'member-privacy-self-summary-v1',
   evaluatedAt:iso(now),
   subject:{
    idPessoa:id,
    state,
    institutionalCode:person.institutionalCode||null,
    displayName:nom.socialName||nom.fullName||person.displayName||null,
    givenNames:nom.givenNames||null,
    familyNames:nom.familyNames??null,
    socialName:nom.socialName||null,
    nickname:nom.nickname||null,
    preferredName:typeof priv?.preferredName==='string'&&priv.preferredName.trim()?priv.preferredName.trim():null,
    contactEmail:priv?.contactEmail||null,
    phone:priv?.phone||null,
    phoneConfirmationStatus:priv?.phoneConfirmationStatus||null,
    courseName:course?.name||null
   },
   directoryPreferences:directory,
   imageAuthorization:imageAuth,
   presentationAuthorizations:pres.items,
   communicationPreferences:communications,
   transparency:buildTransparencySummary()
  };
 }

 function checkReceiptOrConflict(get,operationId,uid,id,expectedKind,requestDigest){
  N(typeof operationId==='string'&&/^[a-f0-9]{32}$/.test(operationId),'COMMAND_PAYLOAD_INVALID');
  const rcpPath='memberPrivacyReceipts/'+operationId,ownPath='commandExecutorOwners/'+operationId;
  const oldRcp=get(rcpPath),oldOwn=get(ownPath);
  if(oldRcp){
   N(oldRcp.schemaVersion==='member-privacy-receipt-v1'&&oldRcp.ownerUid===uid&&oldRcp.personId===id&&oldRcp.kind===expectedKind,'OPERATION_CONFLICT');
   N(oldRcp.requestDigest===requestDigest,'OPERATION_CONFLICT');
   return {replay:true,receipt:oldRcp};
  }
  N(!oldOwn,'OPERATION_CONFLICT');
  return {replay:false,rcpPath,ownPath};
 }

 function updatePreferences(tx,input,identity,now){
  const get=p=>tx.get(p).data();
  C.exact(input,['operationId',...(Object.hasOwn(input,'directoryPreferences')?['directoryPreferences']:[]),...(Object.hasOwn(input,'communicationPreferences')?['communicationPreferences']:[]),...(Object.hasOwn(input,'confirmPhone')?['confirmPhone']:[])]);
  const hasConfirmPhone=Object.hasOwn(input,'confirmPhone');
  N(Object.hasOwn(input,'directoryPreferences')||Object.hasOwn(input,'communicationPreferences')||hasConfirmPhone,'COMMAND_PAYLOAD_INVALID');
  if(hasConfirmPhone){
   N(input.confirmPhone&&Object.getPrototypeOf(input.confirmPhone)===Object.prototype,'COMMAND_PAYLOAD_INVALID');
   C.exact(input.confirmPhone,['expectedPhone','expectedProfileRevision']);
   N(typeof input.confirmPhone.expectedPhone==='string'&&input.confirmPhone.expectedPhone.trim().length>0&&Number.isSafeInteger(input.confirmPhone.expectedProfileRevision)&&input.confirmPhone.expectedProfileRevision>=0,'COMMAND_PAYLOAD_INVALID');
  }
  const sub=identifySubject(get,identity,now);
  const {identified,id}=sub;
  const priv=identified.actor.d['memberPrivateProfiles/'+id]||null;
  const requestDigest=C.hash({kind:'privacySelfPreferenceUpdate',uid:identity.uid,id,directoryPreferences:input.directoryPreferences??null,communicationPreferences:input.communicationPreferences??null,confirmPhone:input.confirmPhone??null});
  const rcpCheck=checkReceiptOrConflict(get,input.operationId,identity.uid,id,'PREFERENCE_UPDATE',requestDigest);
  if(rcpCheck.replay)return {ok:true,idempotentReplay:true,...rcpCheck.receipt.result};

  const updatedSections=[];
  const touched={};
  const writes=[];
  let nextPriv=priv?{...priv}:null;
  let privChanged=false;

  if(hasConfirmPhone){
   N(priv&&typeof priv.phone==='string'&&priv.phone.trim().length>0,'COMMAND_PAYLOAD_INVALID');
   N((priv.revision||0)===input.confirmPhone.expectedProfileRevision&&priv.phone.trim()===input.confirmPhone.expectedPhone.trim(),'REVISION_CONFLICT');
   nextPriv.phoneConfirmationStatus='CONFIRMED';
   nextPriv.phoneConfirmedAt=now;
   privChanged=true;
   updatedSections.push('PHONE_CONFIRMATION');
  }

  let directoryResult=null;
  if(Object.hasOwn(input,'directoryPreferences')){
   const dp=input.directoryPreferences;
   N(dp&&Object.getPrototypeOf(dp)===Object.prototype,'COMMAND_PAYLOAD_INVALID');
   C.exact(dp,['expectedRevision','hidden','photoRevoked']);
   N(Number.isSafeInteger(dp.expectedRevision)&&dp.expectedRevision>=0&&typeof dp.hidden==='boolean'&&typeof dp.photoRevoked==='boolean','COMMAND_PAYLOAD_INVALID');
   const prefPath='memberDirectoryPreferences/'+id,oldPref=get(prefPath);
   N((oldPref?.revision||0)===dp.expectedRevision,'REVISION_CONFLICT');
   let nextPref;
   if(!oldPref){
    nextPref={
     schemaVersion:'member-directory-preferences-v1',
     revision:1,
     publicKey:C.hash({kind:'member-directory-public-key-v1',idPessoa:id}).slice(0,32),
     hidden:dp.hidden,
     photoUrl:priv?.photoUrl||null,
     photoRevoked:dp.photoRevoked
    };
    f4MemberDirectory_().preferences(nextPref);
   }else if(oldPref.schemaVersion==='member-directory-preferences-v1'){
    f4MemberDirectory_().preferences(oldPref);
    nextPref={...oldPref,revision:oldPref.revision+1,hidden:dp.hidden,photoRevoked:dp.photoRevoked};
    f4MemberDirectory_().preferences(nextPref);
   }else{
    N(oldPref.schemaVersion==='member-team-preferences-v2','SCHEMA_INVALID');
    nextPref={...oldPref,revision:oldPref.revision+1,hidden:dp.hidden,photoRevoked:dp.photoRevoked};
   }
   touched[prefPath]=nextPref;
   const control=identified.control;
   const pubKey=nextPref.publicKey,pubPath='publicMemberDirectory/'+pubKey,proofPath='memberDirectoryProofs/'+pubKey;
   if(nextPref.schemaVersion==='member-team-preferences-v2'&&typeof f4MemberTeamProjection_==='function'){
    const teamGet=p=>p===prefPath?nextPref:(Object.hasOwn(touched,p)?touched[p]:get(p));
    const teamProj=f4MemberTeamProjection_(teamGet,id,now);
    const v1CompatPref={
     schemaVersion:'member-directory-preferences-v1',
     revision:nextPref.revision,
     publicKey:nextPref.publicKey,
     hidden:nextPref.hidden||teamProj.state==='HIDDEN',
     photoUrl:nextPref.photoUrl,
     photoRevoked:nextPref.photoRevoked
    };
    if(control.mode==='CANONICAL'&&control.activeWriterVersion==='M13'){
     const dir=f4MemberDirectory_();
     const vGet=p=>p===prefPath?v1CompatPref:(Object.hasOwn(touched,p)?touched[p]:get(p));
     const plan=dir.project(vGet,id,now);
     if(!plan.deletePaths.length&&plan.documents[pubPath]&&teamProj.dto){
      const allowBoard=Array.isArray(teamProj.dto.categories)&&teamProj.dto.categories.includes('BOARD');
      const allowedRoles=Array.isArray(teamProj.dto.roles)?[...new Set(teamProj.dto.roles.map(r=>String(r.roleKey||'').replaceAll('_',' ')).filter(Boolean))]:[];
      if(!allowBoard){
       plan.documents[pubPath]={...plan.documents[pubPath],category:'MEMBRO',functions:allowedRoles};
      }else{
       plan.documents[pubPath]={...plan.documents[pubPath],functions:allowedRoles};
      }
      if(plan.documents[proofPath])plan.documents[proofPath]={...plan.documents[proofPath],dto:plan.documents[pubPath]};
     }
     const idxOld=get('publicMemberDirectoryIndex/current');
     const keys=new Set(idxOld?.keys||[]);
     if(plan.deletePaths.length)keys.delete(pubKey);else keys.add(pubKey);
     for(const p of plan.deletePaths)if(get(p))writes.push({kind:'delete',path:p});
     for(const [p,d] of Object.entries(plan.documents))writes.push({kind:'set',path:p,data:d});
     if(idxOld||!plan.deletePaths.length){
      writes.push({kind:'set',path:'publicMemberDirectoryIndex/current',data:{schemaVersion:'public-member-directory-index-v1',keys:[...keys].sort()}});
     }
    }
   }else if(nextPref.schemaVersion==='member-directory-preferences-v1'&&control.mode==='CANONICAL'&&control.activeWriterVersion==='M13'){
    const dir=f4MemberDirectory_();
    const vGet=p=>p===prefPath?nextPref:(Object.hasOwn(touched,p)?touched[p]:get(p));
    const plan=dir.project(vGet,id,now);
    const idxOld=get('publicMemberDirectoryIndex/current');
    const keys=new Set(idxOld?.keys||[]);
    if(plan.deletePaths.length)keys.delete(pubKey);else keys.add(pubKey);
    for(const p of plan.deletePaths)if(get(p))writes.push({kind:'delete',path:p});
    for(const [p,d] of Object.entries(plan.documents))writes.push({kind:'set',path:p,data:d});
    if(idxOld||!plan.deletePaths.length){
     writes.push({kind:'set',path:'publicMemberDirectoryIndex/current',data:{schemaVersion:'public-member-directory-index-v1',keys:[...keys].sort()}});
    }
   }else{
    const existingPub=pubKey?get(pubPath):null;
    if(nextPref.hidden===true){
     if(existingPub)writes.push({kind:'delete',path:pubPath});
     if(get(proofPath))writes.push({kind:'delete',path:proofPath});
     const idxOld=get('publicMemberDirectoryIndex/current');
     if(idxOld&&Array.isArray(idxOld.keys)&&idxOld.keys.includes(pubKey)){
      writes.push({kind:'set',path:'publicMemberDirectoryIndex/current',data:{schemaVersion:'public-member-directory-index-v1',keys:idxOld.keys.filter(k=>k!==pubKey)}});
     }
    }else if(existingPub){
     const desiredPhoto=nextPref.photoRevoked===true?null:(nextPref.photoUrl||null);
     if(existingPub.photoUrl!==desiredPhoto)writes.push({kind:'set',path:pubPath,data:{...existingPub,photoUrl:desiredPhoto}});
    }
   }
   writes.push({kind:'set',path:prefPath,data:nextPref});
   updatedSections.push('DIRECTORY_PREFERENCES');
   directoryResult={revision:nextPref.revision,hidden:nextPref.hidden,photoRevoked:nextPref.photoRevoked};
  }

  let commResult=null;
  if(Object.hasOwn(input,'communicationPreferences')){
   const cp=input.communicationPreferences;
   N(priv&&cp&&Object.getPrototypeOf(cp)===Object.prototype,'COMMAND_PAYLOAD_INVALID');
   C.exact(cp,['expectedRevision','optionalEnabled','categories','channels']);
   N(Number.isSafeInteger(cp.expectedRevision)&&cp.expectedRevision>=0&&typeof cp.optionalEnabled==='boolean','COMMAND_PAYLOAD_INVALID');
   N(cp.categories&&Object.getPrototypeOf(cp.categories)===Object.prototype,'COMMAND_PAYLOAD_INVALID');
   N(cp.channels&&Object.getPrototypeOf(cp.channels)===Object.prototype,'COMMAND_PAYLOAD_INVALID');
   C.exact(cp.categories,COMM_CATEGORIES);
   C.exact(cp.channels,COMM_CHANNELS);
   for(const k of COMM_CATEGORIES)N(typeof cp.categories[k]==='boolean','COMMAND_PAYLOAD_INVALID');
   for(const k of COMM_CHANNELS)N(typeof cp.channels[k]==='boolean','COMMAND_PAYLOAD_INVALID');
   const phoneOk=canUsePhoneForCommunication(privChanged?nextPriv:priv);
   if(cp.channels.phoneWhatsapp===true)needCode(phoneOk,'PHONE_CONFIRMATION_REQUIRED');
   const commPath='memberCommunicationPreferences/'+id,oldComm=get(commPath);
   N((oldComm?.revision||0)===cp.expectedRevision,'REVISION_CONFLICT');
   const normalizedCategories=cp.optionalEnabled?{...cp.categories}:Object.fromEntries(COMM_CATEGORIES.map(k=>[k,false]));
   const normalizedChannels=cp.optionalEnabled?{...cp.channels,phoneWhatsapp:cp.channels.phoneWhatsapp===true&&phoneOk}:{email:false,portal:false,phoneWhatsapp:false};
   const nextComm={
    schemaVersion:'member-communication-preferences-v1',
    id,
    personId:id,
    revision:(oldComm?.revision||0)+1,
    optionalEnabled:cp.optionalEnabled,
    categories:normalizedCategories,
    channels:normalizedChannels,
    updatedAt:now
   };
   writes.push({kind:'set',path:commPath,data:nextComm});
   if(priv.optionalCommunications!==cp.optionalEnabled){
    nextPriv.optionalCommunications=cp.optionalEnabled;
    privChanged=true;
   }
   updatedSections.push('COMMUNICATION_PREFERENCES');
   commResult={revision:nextComm.revision,optionalEnabled:nextComm.optionalEnabled,categories:nextComm.categories,channels:nextComm.channels};
  }

  if(privChanged){
   if(nextPriv.schemaVersion==='m1-memberPrivateProfiles-v1')nextPriv.schemaVersion='m1-memberPrivateProfiles-v2';
   nextPriv.revision=(priv.revision||0)+1;
   f4MemberProfileContract_().validate(nextPriv);
   writes.push({kind:'set',path:'memberPrivateProfiles/'+id,data:nextPriv});
  }
  const selfViewPath='portalReaderViews/'+identity.uid+'/items/self';
  if(get(selfViewPath))writes.push({kind:'delete',path:selfViewPath});

  const auditId=C.hash({kind:'PRIVACY_PREFERENCE_UPDATE',uid:identity.uid,personId:id,operationId:input.operationId}).slice(0,32);
  writes.push({kind:'set',path:'memberAudit/'+auditId,data:{
   schemaVersion:'member-privacy-audit-v1',
   id:auditId,
   action:'PRIVACY_PREFERENCE_UPDATE',
   actorUid:identity.uid,
   personId:id,
   operationId:input.operationId,
   updatedSections,
   createdAt:F.Timestamp.fromMillis(now)
  }});
  const result={
   directoryPreferences:directoryResult,
   communicationPreferences:commResult,
   phoneConfirmed:canUsePhoneForCommunication(nextPriv)
  };
  writes.push({kind:'set',path:rcpCheck.ownPath,data:{schemaVersion:'command-executor-owner-v1',id:input.operationId,ownerUid:identity.uid,executor:f4CommandExecutorId_(),commandType:'privacy.self.preferences',createdAt:now}});
  writes.push({kind:'set',path:rcpCheck.rcpPath,data:{schemaVersion:'member-privacy-receipt-v1',id:input.operationId,ownerUid:identity.uid,personId:id,kind:'PREFERENCE_UPDATE',requestDigest,result,createdAt:now}});
  recheckSubjectAuthz(get,sub,now);
  for(const w of writes){
   if(w.kind==='delete')tx.delete(w.path);else tx.set(w.path,w.data);
  }
  return {ok:true,idempotentReplay:false,...result};
 }

 function recordImageManifestation(tx,input,identity,now,options={}){
  const get=p=>tx.get(p).data();
  C.exact(input,['operationId','decision','expectedRevision',...(Object.hasOwn(input,'purpose')?['purpose']:[])]);
  N(['GRANTED','DECLINED','REVOKED'].includes(input.decision),'COMMAND_PAYLOAD_INVALID');
  N(Number.isSafeInteger(input.expectedRevision)&&input.expectedRevision>=0,'COMMAND_PAYLOAD_INVALID');
  const sub=identifySubject(get,identity,now);
  const {id}=sub;
  const requestDigest=C.hash({kind:'privacySelfImageManifestationRecord',uid:identity.uid,id,decision:input.decision,expectedRevision:input.expectedRevision});
  const rcpCheck=checkReceiptOrConflict(get,input.operationId,identity.uid,id,'IMAGE_MANIFESTATION',requestDigest);
  if(rcpCheck.replay)return {ok:true,idempotentReplay:true,...rcpCheck.receipt.result};

  const state=resolveImageAuthorizationState(get,id,options.enrollmentIds||[]);
  N(state.revision===input.expectedRevision,'REVISION_CONFLICT');
  if(input.decision==='REVOKED')N(state.effectiveState==='GRANTED','MANIFESTATION_NOT_REVOCABLE');

  const ixPath='memberPrivacyImageIndexes/'+id,oldIx=get(ixPath);
  const nextRev=state.revision+1;
  const manifestId=C.hash({kind:'privacy-image-manifest-v1',personId:id,operationId:input.operationId}).slice(0,32);
  const latestOnboard=state.onboardingHistory.length?state.onboardingHistory[state.onboardingHistory.length-1]:null;
  const latestPost=state.postOnboardingHistory[0]||null;
  const meaning=input.decision==='GRANTED'?'IMAGE_AUTHORIZATION_GRANTED':(input.decision==='DECLINED'?'IMAGE_AUTHORIZATION_DECLINED':'IMAGE_AUTHORIZATION_REVOKED');
  const doc={
   schemaVersion:'member-privacy-image-manifestation-v1',
   id:manifestId,
   personId:id,
   uid:identity.uid,
   revision:nextRev,
   decision:input.decision,
   meaning,
   purpose:typeof input.purpose==='string'&&input.purpose.trim()?input.purpose.trim().slice(0,240):'Autorização facultativa de uso de imagem institucional no GEAPA.',
   supersedesEnrollmentId:latestOnboard?.enrollmentId||null,
   previousManifestationId:latestPost?.id||null,
   operationId:input.operationId,
   at:now
  };
  const nextIds=[...(oldIx?.manifestationIds||[]),manifestId].slice(-100);
  recheckSubjectAuthz(get,sub,now);
  tx.set('memberPrivacyImageManifestations/'+manifestId,doc);
  tx.set(ixPath,{
   schemaVersion:'member-privacy-image-index-v1',
   id,
   personId:id,
   revision:nextRev,
   currentManifestationId:manifestId,
   currentState:input.decision,
   manifestationIds:nextIds,
   updatedAt:now
  });
  const auditId=C.hash({kind:'PRIVACY_IMAGE_MANIFESTATION',uid:identity.uid,personId:id,operationId:input.operationId}).slice(0,32);
  tx.set('memberAudit/'+auditId,{
   schemaVersion:'member-privacy-audit-v1',
   id:auditId,
   action:'PRIVACY_IMAGE_MANIFESTATION',
   actorUid:identity.uid,
   personId:id,
   decision:input.decision,
   manifestationId:manifestId,
   operationId:input.operationId,
   createdAt:F.Timestamp.fromMillis(now)
  });
  const result={manifestationId:manifestId,revision:nextRev,decision:input.decision,effectiveState:input.decision,at:iso(now)};
  tx.set(rcpCheck.ownPath,{schemaVersion:'command-executor-owner-v1',id:input.operationId,ownerUid:identity.uid,executor:f4CommandExecutorId_(),commandType:'privacy.self.image',createdAt:now});
  tx.set(rcpCheck.rcpPath,{schemaVersion:'member-privacy-receipt-v1',id:input.operationId,ownerUid:identity.uid,personId:id,kind:'IMAGE_MANIFESTATION',requestDigest,result,createdAt:now});
  return {ok:true,idempotentReplay:false,...result};
 }

 function revokePresentationAvailability(tx,input,identity,now){
  const get=p=>tx.get(p).data();
  C.exact(input,['operationId','presentationId','submissionId',...(Object.hasOwn(input,'reason')?['reason']:[])]);
  N(C.id(input.presentationId)&&C.id(input.submissionId),'COMMAND_PAYLOAD_INVALID');
  if(Object.hasOwn(input,'reason'))N(typeof input.reason==='string'&&input.reason.length<=500,'COMMAND_PAYLOAD_INVALID');
  const sub=identifySubject(get,identity,now);
  const {id}=sub;
  const requestDigest=C.hash({kind:'privacySelfPresentationAvailabilityRevoke',uid:identity.uid,id,presentationId:input.presentationId,submissionId:input.submissionId});
  const rcpCheck=checkReceiptOrConflict(get,input.operationId,identity.uid,id,'PRESENTATION_AVAILABILITY_REVOKE',requestDigest);
  if(rcpCheck.replay)return {ok:true,idempotentReplay:true,...rcpCheck.receipt.result};

  const subm=get('presentationMaterialSubmissions/'+input.submissionId);
  const pr=get('canonicalPresentations/'+input.presentationId);
  N(subm&&pr,'RESOURCE_NOT_FOUND');
  N(subm.personRef?.id===id&&pr.personRef?.id===id&&subm.presentationRef?.id===input.presentationId,'ACCESS_REVOKED');
  const orig=subm.publicAvailabilityAuthorization;
  N(orig&&orig.authorized===true,'MANIFESTATION_NOT_REVOCABLE');

  const statePath='presentationMaterialAvailabilityStates/'+input.submissionId,oldState=get(statePath);
  needCode(oldState?.status!=='REVOKED','INVALID_STATE_TRANSITION');
  const rq=pr.materialRequirementRef?get('presentationMaterialRequirements/'+pr.materialRequirementRef.id):null;
  const isCurrentSubmission=!rq?.currentSubmissionRef?.id||rq.currentSubmissionRef.id===input.submissionId;
  // Always inspect public projections and match by explicit submissionId (or currentSubmissionRef fallback).
  const pubMatPath='publicPresentationMaterials/'+input.presentationId,pubMat=get(pubMatPath);
  const hasPubMat=Boolean(pubMat&&(pubMat.submissionId?pubMat.submissionId===input.submissionId:isCurrentSubmission));
  const pubPresPath='publicPresentations/'+input.presentationId,pubPresRaw=get(pubPresPath);
  const pubPres=pubPresRaw&&(pubPresRaw.submissionId?pubPresRaw.submissionId===input.submissionId:isCurrentSubmission)?pubPresRaw:null;
  const fencePath='portalReaderResourceFences/activities',oldFence=get(fencePath);
  const pmvPath='presentationMemberViews/'+id,oldPmv=get(pmvPath);
  recheckSubjectAuthz(get,sub,now);

  const revId=C.hash({kind:'presentation-material-availability-revocation-v1',personId:id,presentationId:input.presentationId,submissionId:input.submissionId,operationId:input.operationId}).slice(0,32);
  tx.set('presentationMaterialAvailabilityRevocations/'+revId,{
   schemaVersion:'presentation-material-availability-revocation-v1',
   id:revId,
   personId:id,
   presentationId:input.presentationId,
   submissionId:input.submissionId,
   actorUid:identity.uid,
   operationId:input.operationId,
   instrumentId:orig.instrumentId||'',
   versionId:orig.versionId||'',
   purposeId:orig.purposeId||'',
   reason:typeof input.reason==='string'?input.reason.trim():'',
   revokedAt:now
  });
  tx.set(statePath,{
   schemaVersion:'presentation-material-availability-state-v1',
   id:input.submissionId,
   submissionId:input.submissionId,
   presentationId:input.presentationId,
   personId:id,
   effectiveAuthorized:false,
   originalAuthorized:true,
   status:'REVOKED',
   revokedAt:now,
   revocationId:revId,
   operationId:input.operationId,
   revision:(oldState?.revision||0)+1
  });

  // Real downstream effect on public material projections & member/activity caches.
  let publicMaterialRemoved=false;
  if(hasPubMat){
   tx.delete(pubMatPath);
   publicMaterialRemoved=true;
  }
  let pubPresUpdated=false;
  if(pubPres&&['materialUrl','publicMaterialRef','materialAvailable','materialPubliclyAvailable','publicAvailabilityAuthorization','materialArtifactRef','submissionId'].some(k=>Object.hasOwn(pubPres,k))){
   const cleaned={...pubPres,revision:(pubPres.revision||0)+1,materialPubliclyAvailable:false};
   delete cleaned.materialUrl;
   delete cleaned.publicMaterialRef;
   delete cleaned.materialAvailable;
   delete cleaned.publicAvailabilityAuthorization;
   delete cleaned.materialArtifactRef;
   delete cleaned.submissionId;
   tx.set(pubPresPath,cleaned);
   pubPresUpdated=true;
  }
  if(oldFence){
   tx.set(fencePath,{...oldFence,revision:(oldFence.revision||0)+1,updatedAt:F.Timestamp.fromMillis(now)});
  }
  if(oldPmv&&oldPmv.state!=='INVALIDATED'){
   tx.set(pmvPath,{...oldPmv,state:'INVALIDATED',viewEpoch:(oldPmv.viewEpoch||0)+1});
  }

  const auditId=C.hash({kind:'PRESENTATION_AVAILABILITY_REVOKE',uid:identity.uid,personId:id,submissionId:input.submissionId,operationId:input.operationId}).slice(0,32);
  tx.set('memberAudit/'+auditId,{
   schemaVersion:'member-privacy-audit-v1',
   id:auditId,
   action:'PRESENTATION_AVAILABILITY_REVOKE',
   actorUid:identity.uid,
   personId:id,
   presentationId:input.presentationId,
   submissionId:input.submissionId,
   revocationId:revId,
   operationId:input.operationId,
   createdAt:F.Timestamp.fromMillis(now)
  });
  const result={
   presentationId:input.presentationId,
   submissionId:input.submissionId,
   revocationId:revId,
   effectiveStatus:'REVOKED',
   effectiveAuthorized:false,
   revokedAt:iso(now),
   projectionsInvalidated:{publicMaterialRemoved,publicPresentationUpdated:pubPresUpdated,activitiesFenceBumped:Boolean(oldFence),memberViewInvalidated:Boolean(oldPmv)}
  };
  tx.set(rcpCheck.ownPath,{schemaVersion:'command-executor-owner-v1',id:input.operationId,ownerUid:identity.uid,executor:f4CommandExecutorId_(),commandType:'privacy.self.presentationRevoke',createdAt:now});
  tx.set(rcpCheck.rcpPath,{schemaVersion:'member-privacy-receipt-v1',id:input.operationId,ownerUid:identity.uid,personId:id,kind:'PRESENTATION_AVAILABILITY_REVOKE',requestDigest,result,createdAt:now});
  return {ok:true,idempotentReplay:false,...result};
 }

 function exportOwnData(tx,query,identity,now,options={}){
  const get=p=>tx.get(p).data();
  const sub=identifySubject(get,identity,now);
  const {identified,id,person,state}=sub;

  // Per-UID rate limit on Art. 18 exports.
  const rateId='PRV_EXP_'+C.hash({kind:'PRIVACY_EXPORT_RATE_V1',uid:identity.uid}).slice(0,32);
  const ratePath='memberPrivacyRate/'+rateId,prevRate=get(ratePath);
  const inWindow=Boolean(prevRate&&Number.isSafeInteger(prevRate.windowStart)&&(now<prevRate.windowStart||(now-prevRate.windowStart)<EXPORT_RATE_WINDOW_MS));
  const windowStart=inWindow?prevRate.windowStart:now;
  const count=(inWindow?prevRate.count:0)+1;
  N(count<=MAX_EXPORTS_PER_WINDOW,'RATE_LIMIT_EXCEEDED');

  const d=identified.actor.d;
  const priv=d['memberPrivateProfiles/'+id]||null;
  const course=priv?.courseId?get('memberCourseCatalog/'+priv.courseId):null;
  const acadMeta=typeof f4MemberRga_==='function'?f4MemberRga_().resolveAcademicIdNomenclature(get,{course}):{label:'Código de identificação acadêmica',source:'DEFAULT'};
  const academicSemesterEvaluation=typeof f4AcademicPeriod_==='function'?f4AcademicPeriod_().evaluate(get,id,{now,priv}):null;
  const exportPick=(obj,keys)=>sanitizeExportValue_(pickAllowed_(obj,keys));
  const identifiers=Object.entries(d)
   .filter(([p,v])=>p.startsWith('memberIdentifiers/')&&v?.idPessoa===id)
   .map(([,v])=>exportPick(v,['kind','value','active']));
  const links=Object.entries(d)
   .filter(([p,v])=>p.startsWith('memberLinks/')&&v?.idPessoa===id)
   .map(([,v])=>exportPick(v,['id','idPessoa','type','startDate','endDate','exitDate']));
  const events=Object.entries(d)
   .filter(([p,v])=>p.startsWith('memberEvents/')&&v?.idPessoa===id)
   .map(([,v])=>exportPick(v,['id','idPessoa','idVinculo','type','effect','effectiveDate','endDate']));
  const functions=Object.entries(d)
   .filter(([p,v])=>p.startsWith('memberFunctions/')&&v?.idPessoa===id)
   .map(([,v])=>{
    const role=d['memberRoleCatalog/'+v.idCargo],board=d['memberGovernanceBoards/'+v.idDiretoria],term=v.idTermo?d['memberGovernanceTerms/'+v.idTermo]:null;
    return exportPick({...v,roleName:role?.name||role?.roleKey||null,boardName:board?.name||null,termLabel:term?.label||null},['id','idPessoa','idVinculo','idCargo','scopeKey','idDiretoria','idTermo','startDate','endDatePlanned','endDateReal','cancelled','roleName','boardName','termLabel']);
   });
  const relRaw=get('memberInstitutionalRelations/'+id);
  const relations=relRaw&&relRaw.idPessoa===id&&Array.isArray(relRaw.records)
   ?relRaw.records.map(r=>exportPick(r,['id','type','institution','department','title','startDate','endDate','active','notes'])).filter(Boolean)
   :[];

  // Document manifestations via personId, raw UID_*, and canonical hashed UID_* indexes.
  const dmDocs=[];
  const dmSeen=new Set();
  let dmTruncated=false;
  const dmMod=typeof f4DocumentManifestations_==='function'?f4DocumentManifestations_():null;
  const hashedUidKey=dmMod?.uidSubjectKeyFor?dmMod.uidSubjectKeyFor(identity.uid):('UID_'+C.hash({kind:'AUTH_UID_SUBJECT_V1',uid:identity.uid}).slice(0,24));
  for(const key of [id,'UID_'+identity.uid,hashedUidKey]){
   const ix=get('memberDocumentManifestationIndexes/'+key);
   const recIds=Array.isArray(ix?.recordIds)?ix.recordIds:[];
   if(recIds.length>200)dmTruncated=true;
   for(const recId of recIds.slice(-200)){
    if(dmSeen.has(recId))continue;
    dmSeen.add(recId);
    const rec=get('memberDocumentManifestations/'+recId);
    if(rec&&(rec.personId===id||(!rec.personId&&rec.actorUid===identity.uid))){
     dmDocs.push(exportPick(rec,['id','instrumentId','versionId','versionNumber','documentCategory','documentSubtype','officialDenomination','mode','status','decision','meaning','purposeId','purposeSummary','at','revokedAt','supersededAt','supersedesManifestationId']));
    }
   }
  }

  // Enrollments & Image Authorization history (explicit allowlist without third-party admin UIDs).
  const rawEnrollments=loadEnrollments(get,id,options.enrollmentIds||[]);
  const enrollments=rawEnrollments.map(e=>sanitizeExportValue_({
   id:e.id,
   status:e.status,
   createdAt:e.createdAt,
   respondedAt:e.respondedAt,
   completedAt:e.completedAt,
   registration:pickAllowed_(e.registration,['fullName','givenNames','familyNames','email','rga','phone']),
   academicContext:pickAllowed_(e.academicContext,['courseId','courseName','institution','campus','entrySemester','rga']),
   normAcknowledgement:pickAllowed_(e.normAcknowledgement,['acknowledged','termVersion','at']),
   imageManifestation:pickAllowed_(e.imageManifestation,['state','termVersion','text','purpose','at'])
  }));

  // Corrections
  const corrIx=get('memberProfileCorrectionIndexes/'+id);
  const corrRows=[];
  for(const cid of (corrIx?.requestIds||[]).slice(-100)){
   const cDoc=get('memberProfileCorrections/'+cid);
   if(cDoc&&cDoc.personId===id){
    const safeHistory=Array.isArray(cDoc.history)?cDoc.history.map(h=>exportPick(h,['action','at','reason'])):[];
    corrRows.push({
     ...exportPick(cDoc,['id','field','status','previousValue','proposedValue','createdAt','updatedAt']),
     history:safeHistory
    });
   }
  }

  // Voluntary requests
  const volIx=get('memberVoluntaryIndexes/'+id);
  const volRows=[];
  for(const vid of (volIx?.requestIds||[]).slice(-100)){
   const vDoc=get('memberVoluntaryRequests/'+vid);
   if(vDoc&&vDoc.personId===id){
    volRows.push(exportPick(vDoc,['id','type','status','reason','effectiveDate','createdAt','submittedAt','decidedAt','decisionReason']));
   }
  }

  // Notifications
  const notIx=get('memberNotificationIndexes/'+id);
  const notRows=[];
  for(const nid of (notIx?.notificationIds||[]).slice(-100)){
   const nDoc=get('memberNotifications/'+nid);
   if(nDoc&&nDoc.personId===id){
    notRows.push(exportPick(nDoc,['id','event','title','body','category','read','readAt','createdAt']));
   }
  }

  // Attendance + own justifications (explicit allowlist + indirect ownership check; zero third-party or internalReason).
  const attRows=[];
  const justRows=[];
  let attTruncated=false;
  let omittedUnownedCount=0;
  let inconclusiveJustificationsCount=0;
  if(typeof query==='function'){
   const qAtt=query({
    collection:'activityAttendance',
    filters:[{field:'ownerPersonRef',op:'EQUAL',value:id}],
    limit:100,
    order:[{field:'__name__',direction:'ASCENDING'}]
   });
   attTruncated=qAtt.length===100;
   const seenJust=new Set();
   for(const r of qAtt){
    const att=r?.data;
    if(!att||att.ownerPersonRef!==id)continue;
    if(att.personRef?.id&&att.personRef.id!==id){
     omittedUnownedCount++;
     continue;
    }
    const act=att.activityRef?.id?get('canonicalActivities/'+att.activityRef.id):null;
    attRows.push(exportPick({id:att.id,activityId:att.activityRef?.id||null,activityTitle:act?.title||null,civilDate:act?.civilDate||null,status:att.status,modality:att.modality||null,officialRecordedAt:att.officialRecordedAt||null},['id','activityId','activityTitle','civilDate','status','modality','officialRecordedAt']));
    for(const jRef of [att.pendingJustificationRef,att.lastJustificationRef,att.justificationDecisionRef]){
     if(!jRef?.id||seenJust.has(jRef.id))continue;
     seenJust.add(jRef.id);
     const jDoc=get('activityJustifications/'+jRef.id);
     if(!jDoc)continue;
     // Never assume ownership when canonical fields are missing: require positive owner match AND canonical attendanceRef linkage.
     const hasExplicitOwner=jDoc.ownerPersonRef===id||jDoc.personRef?.id===id;
     const hasConflictingOwner=(jDoc.ownerPersonRef&&jDoc.ownerPersonRef!==id)||(jDoc.personRef?.id&&jDoc.personRef.id!==id)||(jDoc.personId&&jDoc.personId!==id);
     const hasCanonicalAttendanceMatch=!!att.id&&jDoc.attendanceRef?.id===att.id;
     const hasConsistentActivity=!att.activityRef?.id||!jDoc.activityRef?.id||jDoc.activityRef.id===att.activityRef.id;
     if(!hasExplicitOwner||hasConflictingOwner||!hasCanonicalAttendanceMatch||!hasConsistentActivity){
      omittedUnownedCount++;
      if(!hasConflictingOwner){
       inconclusiveJustificationsCount++;
      }
      continue;
     }
     justRows.push(exportPick({id:jDoc.id,attendanceId:att.id,state:jDoc.state,reason:jDoc.reason,reasonCode:jDoc.reasonCode||null,submittedAt:jDoc.submittedAt,decisionReason:jDoc.decisionReason||null,decidedAt:jDoc.decidedAt||null,late:jDoc.late===true},['id','attendanceId','state','reason','reasonCode','submittedAt','decisionReason','decidedAt','late']));
    }
   }
  }

  const pres=listPresentationSubmissions(get,query,id);
  const presSummary=pres.units.map(u=>{
   if(!u||u.personRef?.id!==id)return null;
   const pr=u.presentationRef?.id?get('canonicalPresentations/'+u.presentationRef.id):null;
   if(!pr||pr.personRef?.id!==id)return null;
   return exportPick({presentationId:pr.id,cycleId:pr.cycleRef?.id||u.cycleRef?.id||null,title:pr.title||null,realizationState:pr.realizationState||null,occurrenceCivilDate:pr.occurrenceCivilDate||null},['presentationId','cycleId','title','realizationState','occurrenceCivilDate']);
  }).filter(Boolean);

  const directory=buildDirectorySummary(get,id,person,state,identified.derived.state.blocked,priv);
  const communications=buildCommunicationSummary(get,id,priv);
  const imageAuth=resolveImageAuthorizationState(get,id,options.enrollmentIds||[]);
  recheckSubjectAuthz(get,sub,now);

  const nextRateRev=(prevRate?.revision||0)+1;
  tx.set(ratePath,{schemaVersion:'member-privacy-rate-v1',id:rateId,uid:identity.uid,revision:nextRateRev,windowStart,count,updatedAt:now});
  const auditId=C.hash({kind:'PRIVACY_DATA_EXPORT',uid:identity.uid,personId:id,rateRevision:nextRateRev,count}).slice(0,32);
  tx.set('memberAudit/'+auditId,{
   schemaVersion:'member-privacy-export-v1',
   id:auditId,
   action:'PRIVACY_DATA_EXPORT',
   actorUid:identity.uid,
   personId:id,
   result:'ALLOWED',
   createdAt:F.Timestamp.fromMillis(now)
  });

  const exportTruncated={
   enrollments:(options.enrollmentIds||[]).length>=20,
   documentManifestations:dmTruncated,
   notifications:(notIx?.notificationIds?.length||0)>100,
   attendance:attTruncated,
   profileCorrections:(corrIx?.requestIds?.length||0)>100,
   voluntaryRequests:(volIx?.requestIds?.length||0)>100,
   presentations:pres.truncated===true
  };
  const anyTruncated=Object.values(exportTruncated).some(Boolean);

  return {
   schemaVersion:'member-data-export-v1',
   exportedAt:iso(now),
   controller:'GEAPA — Grupo de Estudos em Agricultura de Precisão e Aplicada (UFMT/Sinop)',
   officialChannel:'secretaria.geapaufmt@gmail.com',
   titular:{
    idPessoa:id,
    institutionalCode:person.institutionalCode||null,
    currentState:state,
    identity:exportPick(person,['schemaVersion','id','idPessoa','institutionalCode','displayName','givenNames','familyNames','active']),
    privateProfile:priv?exportPick({...priv,courseName:course?.name||null,courseInstitution:course?.institution||null,courseCampus:course?.campus||null,academicIdLabel:acadMeta.label},['schemaVersion','id','idPessoa','contactEmail','phone','phoneConfirmationStatus','phoneConfirmedAt','preferredName','nickname','socialName','instagram','lattes','orcid','linkedin','website','photoUrl','academicBio','academicHistory','interestAxisIds','optionalCommunications','sex','birthDate','birthplace','declinedComplementary','countryCode','stateCode','city','municipalityCode','birthCity','courseId','entrySemester','entrySemesterSource','academicReference','courseName','courseInstitution','courseCampus','academicIdLabel']):null,
    ...(academicSemesterEvaluation?{academicSemesterEvaluation}:{}),
    identifiers
   },
   accountBindingSummary:{
    linked:true,
    createdAt:iso(identified.binding.createdAt),
    updatedAt:iso(identified.binding.updatedAt)
   },
   institutionalRecord:{
    links,
    events,
    functions,
    institutionalRelations:relations
   },
   privacyAndConsents:{
    directoryPreferences:sanitizeExportValue_(directory),
    communicationPreferences:sanitizeExportValue_(communications),
    imageAuthorization:sanitizeExportValue_(imageAuth),
    documentManifestations:dmDocs,
    presentationPublicAvailability:sanitizeExportValue_(pres.items)
   },
   activitiesAndWorkflows:{
    enrollments,
    profileCorrections:corrRows,
    voluntaryRequests:volRows,
    notifications:notRows,
    attendance:attRows,
    justifications:justRows,
    presentations:presSummary
   },
   coverageAndLimitations:{
    includedCount:{
     identifiers:identifiers.length,
     links:links.length,
     functions:functions.length,
     documentManifestations:dmDocs.length,
     enrollments:enrollments.length,
     profileCorrections:corrRows.length,
     voluntaryRequests:volRows.length,
     notifications:notRows.length,
     attendance:attRows.length,
     justifications:justRows.length,
     presentations:presSummary.length,
     presentationAuthorizations:pres.items.length
    },
    omittedUnownedCount,
    inconclusiveJustificationsCount,
    truncated:exportTruncated,
    truncationNotice:anyTruncated?'Algumas coleções atingiram o limite de leitura por consulta nesta exportação automática. Solicite a extração complementar pelo canal oficial secretaria.geapaufmt@gmail.com.':'Todos os registros elegíveis dentro dos limites de consulta automática foram incluídos.',
    excludedBySecurityAndPrivacy:['Credenciais, tokens App Check/Auth, UIDs internos, chaves criptográficas e hashes de verificação','Notas e pareceres internos da Diretoria (internalReason, observacaoInterna, review.note) e UIDs de terceiros','Registros de auditoria de segurança (memberAudit), contadores e infraestrutura de comandos'],
    administrativeHandlingRequired:inconclusiveJustificationsCount>0
     ? buildTransparencySummary().exportCoverage.administrativeHandlingRequired.concat([
        'Justificativas com vínculo canônico inconclusivo ('+inconclusiveJustificationsCount+' registro(s) omitido(s) preventivamente): solicitar conferência administrativa pelo protocolo oficial em Meu Perfil ou via secretaria.geapaufmt@gmail.com.'
       ])
     : buildTransparencySummary().exportCoverage.administrativeHandlingRequired
   }
  };
 }

 return Object.freeze({
  CONTROL,
  COMM_CATEGORIES,
  COMM_CHANNELS,
  canUsePhoneForCommunication,
  resolveEffectiveCommunicationState,
  syncCommunicationPreferences,
  resolveImageAuthorizationState,
  canSendOptionalCommunication,
  summary,
  updatePreferences,
  recordImageManifestation,
  revokePresentationAvailability,
  exportOwnData
 });
}
