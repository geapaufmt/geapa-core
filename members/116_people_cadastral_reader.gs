// On-demand, purpose-scoped cadastral reader restricted exclusively to active
// DIRETOR_ADMINISTRATIVO and DIRETOR_RECURSOS_HUMANOS (or DEV synthetic scope).
// Never exposes UIDs, Auth secrets, health data, or client-supplied field masks.
function f4PeopleCadastralReader_({config,identity,clock=Date.now,auditClock=clock}) {
 const C=f4Core_(),K=f4MemberAuthzContracts_(),N=K.need,A=f4MemberAuthz_(),F=f4Firestore_(),db=F.connect(config);
 const route='/admin/pessoas/dados-cadastrais',cap='PEOPLE_CADASTRAL_READ';
 const COMMON_PURPOSES=['CIVIL_IDENTITY_VERIFICATION','CADASTRAL_REGULARIZATION','DUPLICATE_VERIFICATION','INGRESS_PROCEDURES','TENURE_MANAGEMENT'];
 const DA_ONLY_PURPOSES=['DOCUMENT_AND_CERTIFICATE_ISSUANCE'];
 const PURPOSES=['ADMINISTRATIVE_CADASTRAL_CONSULTATION',...COMMON_PURPOSES,...DA_ONLY_PURPOSES];
 const GENERAL_PATH=p=>/^member(Identities|Links|Events|Functions)\/[A-Za-z0-9_-]{1,48}$/.test(p);
 const FULL_PATH=p=>/^member(Identities|Identifiers|PrivateProfiles|Links|Events|Functions)\/[A-Za-z0-9_-]{1,48}$/.test(p);
 const WINDOW_MS=10*60*1000,MAX_READS=60,MAX_CPF_REVEALS=15;

 function resolveAccess(get,now){
  C.exact(identity,['uid','expiresAt']);
  N(C.id(identity.uid)&&Number.isSafeInteger(identity.expiresAt)&&now<identity.expiresAt,'ACCESS_REVOKED');
  const dev=f4DevAdministrativeAccess_().source(get,identity,now,cap);
  if(dev){
   return {
    technical:true,
    actor:dev.actor,
    control:dev.actor.control,
    policies:[dev.source],
    actorRoleKey:'DEV_SYNTHETIC_GRANT',
    sourceId:dev.source.id,
    sourceRevision:dev.source.revision,
    expiresAt:dev.validUntil,
    forTarget:(personId,activeMember)=>dev.source.syntheticPersonIds.includes(personId)?[{source:dev.source,mask:dev.mask}]:[]
   };
  }
  const actor=A.identify(get,identity.uid,now),settings=f4MemberPortalPrepare_({config,identity,clock}).configuration(get);
  N(settings?.enabled===true,'ACCESS_REVOKED');
  const sectoral=get('peopleCadastralControl/current');
  const DECISAO_14_EXCLUDED=new Set(['cpfReveal','rga','academicReference']);
  let policyIds=settings.policyIds,cpfRevealAllowed=true,stripDecisao14=settings.enforceDecisao14WhenControlAbsent===true;
  if(sectoral!==undefined&&sectoral!==null){
   N(sectoral.schemaVersion==='people-cadastral-control-v1'&&sectoral.enabled===true&&sectoral.browserEnabled===true,'ACCESS_REVOKED');
   if(config?.projectId&&sectoral.projectId!==undefined)N(sectoral.projectId===config.projectId,'ACCESS_REVOKED');
   N(sectoral.appCheck?.mode==='REQUIRED'&&Array.isArray(sectoral.appCheck.appIds)&&sectoral.appCheck.appIds.length>0,'ACCESS_REVOKED');
   N(Array.isArray(sectoral.policyIds)&&sectoral.policyIds.length>0&&sectoral.policyIds.length<=4&&sectoral.policyIds.every(C.id),'ACCESS_REVOKED');
   N(typeof sectoral.cpfRevealEnabled==='boolean','ACCESS_REVOKED');
   policyIds=sectoral.policyIds;
   cpfRevealAllowed=sectoral.cpfRevealEnabled===true&&sectoral.enforceDecisao14!==true;
   stripDecisao14=sectoral.enforceDecisao14===true;
  }
  if(stripDecisao14)cpfRevealAllowed=false;
  const policies=policyIds.map(id=>get('memberAuthzPolicies/'+id)).filter(p=>{
   if(!p||!p.active||!p.capabilities?.includes(cap))return false;
   K.policy(p);
   if(p.proofKind!=='ROLE'||p.targets.ownPerson)return false;
   if(!(C.ms(p.issuedAt)<=now&&now<C.ms(p.expiresAt)))return false;
   if(!['DIRETOR_ADMINISTRATIVO','DIRETOR_RECURSOS_HUMANOS'].includes(p.actorSelector.roleKey))return false;
   return actor.derived.currentFunctions.some(f=>{
    if(f.roleKey!==p.actorSelector.roleKey||f.group!==p.actorSelector.group||f.scopeKey!==p.actorSelector.actorScope)return false;
    const role=actor.actor.d['memberRoleCatalog/'+f.idCargo];
    return role&&actor.actor.M.functionEligible(actor.derived.state.state,role);
   });
  });
  N(policies.length>0,'ACCESS_REVOKED');
  const fnEnds=actor.derived.currentFunctions
   .filter(f=>policies.some(p=>p.actorSelector.roleKey===f.roleKey&&p.actorSelector.actorScope===f.scopeKey))
   .map(f=>actor.actor.M.interval(f.startDate,f.endDateReal||f.endDatePlanned).z)
   .filter(z=>z>now);
  return {
   technical:false,
   actor,
   control:actor.control,
   policies,
   actorRoleKey:policies[0].actorSelector.roleKey,
   sourceId:policies[0].id,
   sourceRevision:policies[0].revision,
   expiresAt:Math.min(identity.expiresAt,C.ms(actor.state.validUntil),C.ms(actor.derived.state.validUntil),...policies.map(p=>C.ms(p.expiresAt)),...fnEnds),
   forTarget:(personId,activeMember)=>policies.filter(p=>
    (p.targets.allowedPersons.includes(personId)&&p.targets.allowedResources.includes('memberIdentities/'+personId))||
    (activeMember&&p.targets.commandScopes?.includes('PEOPLE_CADASTRAL_CURRENT_MEMBERS'))
   ).map(p=>({source:p,mask:p.fieldMasks[cap].filter(f=>(cpfRevealAllowed||f!=='cpfReveal')&&(!stripDecisao14||!DECISAO_14_EXCLUDED.has(f)))}))
  };
 }

 function evaluateTarget(get,acc,personId,now,includePrivate){
  const M=f4MemberModel_(true,acc.control),R=f4MemberRepository_(acc.control).planningHelpers();
  const rawHead=get('memberAggregateHeads/'+personId);
  const canDiscover=acc.technical?acc.policies[0].syntheticPersonIds.includes(personId):acc.policies.some(p=>p.targets.commandScopes?.includes('PEOPLE_CADASTRAL_CURRENT_MEMBERS')||p.targets.allowedPersons.includes(personId));
  N(canDiscover,'ACCESS_REVOKED');
  N(rawHead,'RESOURCE_NOT_FOUND');
  const h=R.head(rawHead,personId,'PERSON'),docs={};
  for(const path of h.paths.filter(includePrivate?FULL_PATH:GENERAL_PATH)){
   const v=get(path);N(v&&v.idPessoa===personId,'RECONCILIATION_REQUIRED');docs[path]=v;
  }
  R.dependencies(docs,get);
  const person=docs['memberIdentities/'+personId];
  N(person&&!person.technicalAccount,'ACCESS_REVOKED');
  const derived=M.derive(docs,personId,h.revision,now);
  const activeMember=person.active===true&&!derived.state.blocked&&['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(derived.state.state);
  const permitting=acc.forTarget(personId,activeMember);
  N(permitting.length>0,'ACCESS_REVOKED');
  const mask=[...new Set(permitting.flatMap(x=>x.mask))];
  N(mask.length>0,'ACCESS_REVOKED');
  const primary=permitting[0].source;
  const actorRoleKey=acc.technical?'DEV_SYNTHETIC_GRANT':primary.actorSelector.roleKey;
  return {M,h,docs,person,derived,activeMember,mask,sourceId:primary.id,sourceRevision:primary.revision,actorRoleKey};
 }

 function probeAvailability(get,personId,now){
  try{
   N(C.id(personId),'COMMAND_PAYLOAD_INVALID');
   const acc=resolveAccess(get,now);
   const target=evaluateTarget(get,acc,personId,now,false);
   return target.mask.length>0;
  }catch{
   return false;
  }
 }

 function maskCpf(raw){
  if(!raw)return null;
  const digits=String(raw).replace(/\D/g,'');
  return digits.length>=2?'***.***.***-'+digits.slice(-2):'***';
 }

 function read(input){
  C.exact(input,['route','params']);
  N(input.route===route,'COMMAND_TYPE_INVALID');
  const p=input.params;
  C.exact(p,['personId',...(Object.hasOwn(p,'revealCpf')?['revealCpf']:[]),...(Object.hasOwn(p,'includeDemographics')?['includeDemographics']:[]),...(Object.hasOwn(p,'purpose')?['purpose']:[])]);
  N(C.id(p.personId),'COMMAND_PAYLOAD_INVALID');
  const revealCpf=p.revealCpf===true;
  const includeDemographics=p.includeDemographics===true;
  if(Object.hasOwn(p,'revealCpf'))N(typeof p.revealCpf==='boolean','COMMAND_PAYLOAD_INVALID');
  if(Object.hasOwn(p,'includeDemographics'))N(typeof p.includeDemographics==='boolean','COMMAND_PAYLOAD_INVALID');
  if(revealCpf||includeDemographics)N(Object.hasOwn(p,'purpose')&&[...COMMON_PURPOSES,...DA_ONLY_PURPOSES].includes(p.purpose),'COMMAND_PAYLOAD_INVALID');
  const purpose=Object.hasOwn(p,'purpose')?p.purpose:'ADMINISTRATIVE_CADASTRAL_CONSULTATION';
  N(PURPOSES.includes(purpose),'COMMAND_PAYLOAD_INVALID');

  return db.transaction(tx=>{
   const now=clock(),get=path=>tx.get(path).data();
   const acc=resolveAccess(get,now);
   const target=evaluateTarget(get,acc,p.personId,now,true);
   const mask=target.mask;
   const isAdminOrDev=target.actorRoleKey==='DIRETOR_ADMINISTRATIVO'||target.actorRoleKey==='DEV_SYNTHETIC_GRANT';
   const allowedPurposes=isAdminOrDev?PURPOSES:['ADMINISTRATIVE_CADASTRAL_CONSULTATION',...COMMON_PURPOSES];
   const allowedRevealPurposes=isAdminOrDev?[...COMMON_PURPOSES,...DA_ONLY_PURPOSES]:COMMON_PURPOSES;
   const hasDemographicMask=mask.includes('birthDate')||mask.includes('naturalness')||mask.includes('sex');
   if(DA_ONLY_PURPOSES.includes(purpose))N(isAdminOrDev,'CAPABILITY_REQUIRED');
   if(revealCpf){
    N(mask.includes('cpfReveal'),'CAPABILITY_REQUIRED');
    N(allowedRevealPurposes.includes(purpose),'CAPABILITY_REQUIRED');
   }
   if(includeDemographics){
    N(hasDemographicMask,'CAPABILITY_REQUIRED');
    N(allowedRevealPurposes.includes(purpose),'CAPABILITY_REQUIRED');
   }

   const priv=target.docs['memberPrivateProfiles/'+p.personId]||null;
   const course=mask.includes('course')&&priv?.courseId?get('memberCourseCatalog/'+priv.courseId):null;
   let accountBindingStatus=null;
   if(mask.includes('accountBindingStatus')){
    const bindings=db.query({collection:'memberAuthBindings',filters:[{field:'idPessoa',op:'EQUAL',value:p.personId}],order:[{field:'__name__',direction:'ASCENDING'}],limit:2});
    accountBindingStatus=bindings.some(r=>r.data?.active===true)?'VINCULADA':bindings.length?'REVOGADA':'NAO_VINCULADA';
   }

   const counterId='PCR_'+C.hash({uid:identity.uid,env:config.environment}).slice(0,32);
   const counterPath='memberCadastralReadCounters/'+counterId;
   const prevCounter=get(counterPath);
   if(prevCounter)N(prevCounter.schemaVersion==='member-cadastral-read-counter-v1'&&prevCounter.uid===identity.uid,'RECONCILIATION_REQUIRED');
   const nextCounterRevision=(prevCounter?.revision||0)+1;
   const auditAt=auditClock();
   const auditId=C.hash({kind:cap,uid:identity.uid,target:p.personId,purpose,revealCpf,includeDemographics,counterRev:nextCounterRevision,at:auditAt}).slice(0,32);
   const auditPath='memberAudit/'+auditId;
   const existingAudit=get(auditPath);
   N(!existingAudit,'REVISION_CONFLICT');

   const inWindow=!!(prevCounter&&Number.isSafeInteger(prevCounter.windowStart)&&(now<prevCounter.windowStart||(now-prevCounter.windowStart)<WINDOW_MS));
   const windowStart=inWindow?prevCounter.windowStart:now;
   const nextReads=(inWindow?prevCounter.readCount:0)+1;
   const nextReveals=(inWindow?prevCounter.cpfRevealCount:0)+(revealCpf?1:0);
   N(nextReads<=MAX_READS&&(!revealCpf||nextReveals<=MAX_CPF_REVEALS),'RATE_LIMIT_EXCEEDED');

   const activeIds=Object.entries(target.docs).filter(([path,v])=>path.startsWith('memberIdentifiers/')&&v.idPessoa===p.personId&&v.active).map(([,v])=>v);
   const pickId=kind=>{const values=[...new Set(activeIds.filter(v=>v.kind===kind).map(v=>v.value))];N(values.length<=1,'RECONCILIATION_REQUIRED');return values[0]||null;};
   const rawCpf=(mask.includes('cpfMasked')||revealCpf)?pickId('CPF'):null;
   const rawRga=mask.includes('rga')?pickId('RGA'):null;

   const out={};
   if(mask.includes('displayName'))out.displayName=target.person.displayName||null;
   if(mask.includes('givenNames'))out.givenNames=target.person.givenNames??null;
   if(mask.includes('familyNames'))out.familyNames=target.person.familyNames??null;
   if(mask.includes('preferredName'))out.preferredName=(typeof priv?.preferredName==='string'&&priv.preferredName.trim())?priv.preferredName.trim():null;
   if(mask.includes('nickname'))out.nickname=(typeof priv?.nickname==='string'&&priv.nickname.trim())?priv.nickname.trim():null;
   if(mask.includes('socialName'))out.socialName=(typeof priv?.socialName==='string'&&priv.socialName.trim())?priv.socialName.trim():null;
   if(mask.includes('rga'))out.rga=rawRga;
   if(mask.includes('contactEmail'))out.contactEmail=priv?.contactEmail??null;
   if(mask.includes('phone'))out.phone=priv?.phone??null;
   if(mask.includes('phoneConfirmationStatus'))out.phoneConfirmationStatus=priv?.phoneConfirmationStatus??null;
   if(mask.includes('course')){
    if(priv?.courseId&&course?.id===priv.courseId&&typeof course.name==='string'){
     const acadMeta=typeof f4MemberRga_==='function'?f4MemberRga_().resolveAcademicIdNomenclature(get,{course}):{label:'Código de identificação acadêmica'};
     out.course={id:course.id,name:course.name,shortName:course.shortName||'',institution:course.institution||'',institutionId:course.institutionId||null,academicIdLabel:acadMeta.label,campus:course.campus||'',academicUnit:course.academicUnit||'',level:course.level||'',active:course.active===true};
    }else{
     out.course=priv?.courseId?{id:priv.courseId,name:null,shortName:null,institution:null,institutionId:null,academicIdLabel:typeof f4MemberRga_==='function'?f4MemberRga_().DEFAULT_ACADEMIC_ID_DENOMINATION:'Código de identificação acadêmica',campus:null,academicUnit:null,level:null,active:null}:null;
    }
   }
   if(mask.includes('entrySemester'))out.entrySemester=priv?.entrySemester??null;
   if(mask.includes('academicReference'))out.academicReference=priv?.academicReference??null;
   if(mask.includes('accountBindingStatus'))out.accountBindingStatus=accountBindingStatus;
   const declinedComplementary=Array.isArray(priv?.declinedComplementary)?priv.declinedComplementary.slice():[];
   if(mask.includes('profileCompleteness')){
    const courseForCompleteness=priv?.courseId?(course||get('memberCourseCatalog/'+priv.courseId)):null;
    const cpfPurged=get('memberPrivacyPurgeTombstones/'+p.personId+'_CPF')?.suppressReimport===true;
    const rgaPurged=get('memberPrivacyPurgeTombstones/'+p.personId+'_RGA')?.suppressReimport===true;
    const comp=f4MemberProfileContract_().computeCompleteness(target.person,priv||{},pickId('CPF'),pickId('RGA'),courseForCompleteness,{cpfPurged,rgaPurged});
    out.profileCompleteness={
     complete:comp.status==='COMPLETE',
     status:comp.status,
     essentialMissing:comp.essentialMissing,
     complementaryMissing:comp.complementaryMissing,
     declinedComplementary:comp.declinedComplementary,
     missingFields:comp.missing,
     profileRevision:priv?.revision||0
    };
   }
   if(mask.includes('cpfMasked')&&!revealCpf)out.cpfMasked=maskCpf(rawCpf);
   if(revealCpf&&mask.includes('cpfReveal'))out.cpf=rawCpf;
   const projectedNaturalness=hasDemographicMask?(typeof f4MemberGeo_==='function'?f4MemberGeo_().projectForCadastral(priv):(priv?.birthCity?{city:priv.birthCity}:null)):null;
   if(mask.includes('birthDate'))out.birthDate=includeDemographics?(priv?.birthDate??null):null;
   if(mask.includes('naturalness'))out.naturalness=includeDemographics?projectedNaturalness:null;
   if(mask.includes('sex'))out.sex=includeDemographics?(priv?.sex??null):null;
   const demographicsAccess=hasDemographicMask?{
    disclosed:includeDemographics,
    requiresAdministrativePurpose:true,
    hasBirthDate:Boolean(priv?.birthDate),
    hasNaturalness:Boolean(projectedNaturalness),
    hasSex:Boolean(priv?.sex),
    declinedComplementary,
    notice:includeDemographics?'Dados demográficos individuais exibidos exclusivamente para finalidade administrativa declarada e auditada.':'Dados demográficos individuais ocultos por padrão; selecione uma finalidade administrativa específica para exibição individual auditada.'
   }:null;
   if(demographicsAccess){
    out.demographicsAccess=demographicsAccess;
   }
   if(mask.includes('individualAuthorizations')){
    const comm=get('memberCommunicationPreferences/'+p.personId);
    const hasOpt=Boolean(comm)||typeof priv?.optionalCommunications==='boolean';
    const optVal=hasOpt?(typeof f4MemberPrivacySelf_==='function'?f4MemberPrivacySelf_().resolveEffectiveCommunicationState(priv,comm).optionalEnabled:(comm?comm.optionalEnabled===true&&priv?.optionalCommunications!==false:priv?.optionalCommunications===true)):null;
    out.individualAuthorizations=(priv||comm)?{optionalCommunications:optVal}:null;
   }

   const categories=[];
   if(mask.some(f=>['displayName','givenNames','familyNames','preferredName','nickname','socialName','rga','course','entrySemester','academicReference','accountBindingStatus','profileCompleteness'].includes(f)))categories.push('ADMINISTRATIVE_ACAD_IDENTIFICATION');
   if(mask.some(f=>['contactEmail','phone','phoneConfirmationStatus'].includes(f)))categories.push('CONTACT');
   if(mask.includes('cpfMasked')||mask.includes('individualAuthorizations')||(includeDemographics&&hasDemographicMask))categories.push('RESTRICTED_CIVIL');
   if(revealCpf)categories.push('CPF_REVEAL');

   tx.set(counterPath,{
    schemaVersion:'member-cadastral-read-counter-v1',
    id:counterId,
    uid:identity.uid,
    revision:(prevCounter?.revision||0)+1,
    windowStart,
    readCount:nextReads,
    cpfRevealCount:nextReveals,
    updatedAt:F.Timestamp.fromMillis(auditAt)
   });
   tx.set(auditPath,{
    schemaVersion:'member-cadastral-read-v1',
    actorUid:identity.uid,
    actorPersonId:acc.actor.binding.idPessoa,
    actorRoleKey:target.actorRoleKey,
    targetPersonId:p.personId,
    purpose,
    revealCpf,
    includeDemographics,
    fieldCategories:categories,
    authorizationSource:target.sourceId,
    authorizationRevision:target.sourceRevision,
    result:'ALLOWED',
    createdAt:F.Timestamp.fromMillis(auditAt)
   });

   return {
    ok:true,
    data:{
     schemaVersion:'people-cadastral-detail-v1',
     idPessoa:p.personId,
     ...(target.person.institutionalCode?{institutionalCode:target.person.institutionalCode}:{}),
     purpose,
     legalBasis:'ART_20_REGIMENTO_INTERNO_LGPD_FINALIDADE_ADMINISTRATIVA',
     authorizedFields:mask.filter(f=>f!=='cpfReveal'),
     allowedPurposes,
     allowedRevealPurposes,
     canRevealCpf:mask.includes('cpfReveal'),
     cpfRevealed:revealCpf,
     demographicsDisclosed:includeDemographics,
     ...(demographicsAccess?{demographicsAccess}:{}),
     fields:out
    },
    validUntil:acc.expiresAt
   };
  });
 }

 return {route,read,resolveAccess,probeAvailability,PURPOSES,COMMON_PURPOSES,DA_ONLY_PURPOSES};
}
