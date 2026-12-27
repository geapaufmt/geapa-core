// Administrative directory. This is not the public members directory or a grant
// of MEMBERS_CASE_READ. All classification and field selection stay in Core.
function f4PeopleDirectory_({config,identity,clock=Date.now,auditClock=clock,compareSink=null}) {
 const C=f4Core_(),K=f4MemberAuthzContracts_(),N=K.need,A=f4MemberAuthz_(),F=f4Firestore_(),db=F.connect(config);
 const routes=['/admin/pessoas','/admin/pessoas/detalhe','/admin/pessoas/rga','/admin/pessoas/historico-minimo'],cap='PEOPLE_DIRECTORY_READ';
 const fields=['idPessoa','displayLabel','state','categories','functions','relations','academicSummary','rga'];
 const P7A_FIELDS=['academicSummary','rga'];
 const RGA_PURPOSES=['ACADEMIC_ACTIVITY_REGISTRATION','EXTENSION_OR_EVENT_CERTIFICATION','INSTITUTIONAL_ACADEMIC_VERIFICATION','ADMINISTRATIVE_OR_HR_DUTY'];
 const WINDOW_MS=10*60*1000,MAX_READS=60;
 const generalPath=p=>/^member(Identities|Links|Events|Functions)\/[A-Za-z0-9_-]{1,48}$/.test(p);
 const norm=s=>String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().trim();
 const semRe=/^(19\d{2}|20\d{2}|2100)\/([12])$/;
 const todayCuiaba=now=>Utilities.formatDate(new Date(now),'America/Cuiaba','yyyy-MM-dd');
 function emitCompare(entry){
  if(typeof compareSink!=='function'||!entry||typeof f4PeopleDirectoryControl_!=='function')return;
  try{compareSink(f4PeopleDirectoryControl_().sanitizeComparison(entry));}catch{}
 }
 function emitCompareFailure(route,errorCode){
  if(typeof compareSink!=='function')return;
  try{compareSink({__collectionFailure:true,route,errorCode:errorCode||'COMPARE_EVALUATOR_ERROR'});}catch{}
 }
 function isBoardActor(a){
  if(a.actor?.source?.id&&a.actor?.source?.syntheticPersonIds)return true;
  if(a.sources?.some(s=>s.syntheticPersonIds))return true;
  return Boolean(a.actor?.derived?.currentDirectors?.some(d=>d&&d.group==='DIRETORIA'));
 }
 function computeCurrentAcademicPeriod(get,entrySemester,state,now){
  if(!['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(state))return null;
  if(typeof entrySemester!=='string')return null;
  const em=semRe.exec(entrySemester.trim());
  if(!em)return null;
  const reg=get('memberOperationalConfig/registration');
  const semIds=Array.isArray(reg?.semesterIds)?reg.semesterIds:[];
  if(!semIds.length)return null;
  const today=todayCuiaba(now);
  const currentMatches=semIds.filter(C.id).map(id=>get('academicSemesters/'+id)).filter(s=>s&&typeof s.civilStart==='string'&&typeof s.civilEnd==='string'&&s.civilStart<=today&&today<=s.civilEnd);
  if(currentMatches.length!==1)return null;
  const cur=currentMatches[0];
  if(typeof cur.label!=='string')return null;
  const cm=semRe.exec(cur.label.trim());
  if(!cm)return null;
  const periodNumber=(Number(cm[1])-Number(em[1]))*2+(Number(cm[2])-Number(em[2]))+1;
  if(!Number.isInteger(periodNumber)||periodNumber<1||periodNumber>20)return null;
  return {periodNumber,label:periodNumber+'º período',referenceSemester:cur.label.trim()};
 }
 function buildAcademicSummary(get,id,state,now){
  const priv=get('memberPrivateProfiles/'+id);
  const courseId=priv&&typeof priv.courseId==='string'&&C.id(priv.courseId)?priv.courseId:null;
  const rawCourse=courseId?get('memberCourseCatalog/'+courseId):null;
  const acadMeta=typeof f4MemberRga_==='function'
   ?f4MemberRga_().resolveAcademicIdNomenclature(get,{course:rawCourse})
   :{label:'Código de identificação acadêmica'};
  const course=courseId
   ?(rawCourse&&rawCourse.id===courseId&&typeof rawCourse.name==='string'
    ?{id:rawCourse.id,name:rawCourse.name,shortName:rawCourse.shortName||'',institution:rawCourse.institution||'',institutionId:rawCourse.institutionId||null,academicIdLabel:acadMeta.label,campus:rawCourse.campus||'',academicUnit:rawCourse.academicUnit||''}
    :{id:courseId,name:null,shortName:null,institution:null,institutionId:null,academicIdLabel:acadMeta.label,campus:null,academicUnit:null})
   :null;
  const institutionEntrySemester=(priv&&typeof priv.entrySemester==='string'&&semRe.test(priv.entrySemester.trim()))?priv.entrySemester.trim():null;
  const evaluation=typeof f4AcademicPeriod_==='function'?f4AcademicPeriod_().evaluate(get,id,{now,priv,includeContestationStatus:false}):null;
  const currentAcademicPeriod=evaluation&&evaluation.applicableSemester!==null
   ?{
     periodNumber:evaluation.applicableSemester,
     label:evaluation.applicableSemesterLabel,
     referenceSemester:evaluation.referencePeriod,
     referenceDate:evaluation.referenceDate,
     needsAdministrativeVerification:evaluation.needsAdministrativeVerification,
     isRegularEnrollmentProof:false
    }
   :null;
  // Strictly ZERO raw RGA, ZERO documentary proofs, ZERO justifications, ZERO contestation/origin indicators in academicSummary.
  return {course,institutionEntrySemester,academicIdLabel:acadMeta.label,currentAcademicPeriod};
 }
 function extractGeapaEntryDate(target){
  const eventRows=target.M.rows(target.d,'memberEvents'),linkRows=target.M.rows(target.d,'memberLinks');
  const suppressed=new Set(eventRows.filter(e=>e.supersedes).map(e=>e.supersedes));
  const activeEvents=eventRows.filter(e=>!suppressed.has(e.id)&&e.effect!==null);
  const ingressDates=activeEvents.filter(e=>e.effect==='INGRESSO'||(e.type==='INGRESSO'&&!e.effect)).map(e=>e.effectiveDate).filter(Boolean).sort();
  const linkStartDates=linkRows.map(l=>l.startDate).filter(Boolean).sort();
  return ingressDates[0]||linkStartDates[0]||null;
 }
 function access(get,now){
  C.exact(identity,['uid','expiresAt']);N(C.id(identity.uid)&&now<identity.expiresAt,'ACCESS_REVOKED');
  // A separately issued UID grant is synthetic-only; DEV_ADMIN is not a role.
  const dev=f4DevAdministrativeAccess_().source(get,identity,now,cap);
  if(dev){
   N(dev.source.syntheticPersonIds.length>0&&['idPessoa','displayLabel'].every(f=>dev.mask.includes(f)),'ACCESS_REVOKED');
   const devMasks=(id,dynamicEligible=false)=>dynamicEligible===true?dev.mask:dev.mask.filter(f=>!P7A_FIELDS.includes(f));
   return {actor:dev.actor,sources:[dev.source],ids:dev.source.syntheticPersonIds,masks:devMasks,canReadDynamic:false,canReadP7aDynamic:dev.mask.some(f=>P7A_FIELDS.includes(f)),dynamicMask:[],expiresAt:dev.validUntil};
  }
  const rawCtrl=get('peopleDirectoryControl/current');
  if(rawCtrl&&rawCtrl.mode==='SECTORAL'){
   const actor=A.identify(get,identity.uid,now);
   return f4PeopleDirectoryControl_().evaluateProposedAccess(get,config,actor,rawCtrl,now,{identityExpiresAt:identity.expiresAt});
  }
  const actor=A.identify(get,identity.uid,now),settings=f4MemberPortalPrepare_({config,identity,clock}).configuration(get);
  const sources=settings.policyIds.map(id=>get('memberAuthzPolicies/'+id)).filter(p=>p?.capabilities?.includes(cap)).filter(p=>{
   K.policy(p);
   if(!p.active||p.proofKind!=='ROLE'||p.targets.ownPerson||!(C.ms(p.issuedAt)<=now&&now<C.ms(p.expiresAt)))return false;
   return actor.derived.currentFunctions.some(f=>{
    if(f.roleKey!==p.actorSelector.roleKey||f.group!==p.actorSelector.group||f.scopeKey!==p.actorSelector.actorScope)return false;
    const role=actor.actor.d['memberRoleCatalog/'+f.idCargo];
    return role&&actor.actor.M.functionEligible(actor.derived.state.state,role);
   });
  });
  N(sources.length>0,'ACCESS_REVOKED');
  const ids=[...new Set(sources.flatMap(p=>p.targets.allowedPersons))].sort();
  const dynamicSources=sources.filter(p=>!p.targets.ownPerson&&p.actorSelector?.group==='DIRETORIA'&&p.targets.commandScopes?.includes('PEOPLE_DIRECTORY_CURRENT_MEMBERS'));
  const dynamicMask=[...new Set(dynamicSources.flatMap(p=>p.fieldMasks[cap]))];
  const canReadDynamic=dynamicSources.length>0&&['idPessoa','displayLabel'].every(f=>dynamicMask.includes(f));
  const canReadP7aDynamic=dynamicSources.some(p=>p.fieldMasks[cap].some(f=>P7A_FIELDS.includes(f)));
  N(ids.length<=250&&(canReadDynamic||ids.length>0),'SCOPE_TOO_LARGE');
  // P7-A fields (academicSummary, rga) NEVER come from static allowedPersons/allowedResources lists;
  // they are restricted strictly to active, non-blocked members via DIRETORIA dynamic scope.
  const masks=(id,dynamicEligible=false)=>[...new Set(sources.flatMap(p=>{
   if(p.targets.ownPerson)return [];
   const out=[];
   const staticMatch=p.targets.allowedPersons.includes(id)&&p.targets.allowedResources.includes('memberIdentities/'+id);
   if(staticMatch)out.push(...p.fieldMasks[cap].filter(f=>!P7A_FIELDS.includes(f)));
   const dynamicMatch=dynamicEligible===true&&p.actorSelector?.group==='DIRETORIA'&&p.targets.commandScopes?.includes('PEOPLE_DIRECTORY_CURRENT_MEMBERS');
   if(dynamicMatch)out.push(...p.fieldMasks[cap]);
   return out;
  }))];
  const visible=ids.filter(id=>['idPessoa','displayLabel'].every(f=>masks(id,false).includes(f)));
  N(visible.length>0||canReadDynamic,'ACCESS_REVOKED');
  const fnEnds=actor.derived.currentFunctions
   .filter(f=>sources.some(p=>p.actorSelector.roleKey===f.roleKey&&p.actorSelector.group===f.group&&p.actorSelector.actorScope===f.scopeKey))
   .map(f=>actor.actor.M.interval(f.startDate,f.endDateReal||f.endDatePlanned).z)
   .filter(z=>z>now);
  const legacyRes={actor,sources,ids:visible,masks,canReadDynamic,canReadP7aDynamic,dynamicMask,canReadHistoricalMinimum:false,historicalMinimumMask:[],historicalMinimumOrigin:null,sourceMode:'LEGACY',rawDirectoryControl:rawCtrl||null,expiresAt:Math.min(identity.expiresAt,C.ms(actor.state.validUntil),C.ms(actor.derived.state.validUntil),...sources.map(p=>C.ms(p.expiresAt)),...fnEnds)};
  return legacyRes;
 }
 function discoverByStates(states){
  const root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
  const docPrefix='projects/'+config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
  const found=new Set();
  for(const state of states){
   let cursor=null;
   for(let page=0;page<13;page++){
    const rows=db.query({collection:'memberCurrentStates',filters:[{field:'state',op:'EQUAL',value:state}],order:[{field:'__name__',direction:'ASCENDING'}],limit:20,...(cursor?{cursor:[cursor]}:{})});
    for(const r of rows){const pid=r.path.split('/')[1];if(C.id(pid))found.add(pid);}
    N(found.size<=250,'SCOPE_TOO_LARGE');
    if(rows.length<20)break;
    N(page<12,'SCOPE_TOO_LARGE');
    cursor=new F.DocumentReference(docPrefix+rows.at(-1).path);
   }
  }
  return [...found].sort();
 }
 function discoverCurrentMemberIds(){
  return discoverByStates(['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE']);
 }
 function relation(get,id){
  const v=get('memberInstitutionalRelations/'+id);if(!v)return [];
  C.exact(v,['schemaVersion','idPessoa','revision','approvalRef','records']);N(v.schemaVersion==='people-relations-v1'&&v.idPessoa===id&&C.rev(v.revision)&&C.id(v.approvalRef)&&Array.isArray(v.records)&&v.records.length<=20,'RECONCILIATION_REQUIRED');
  const types=['ACADEMIC_COLLABORATOR','PROFESSOR','ADVISOR','COORDINATOR','EXTERNAL_PARTICIPANT','SPEAKER'];
  return v.records.map(r=>{C.exact(r,['id','type','label','sourceRef','startDate','endDate']);N(C.id(r.id)&&types.includes(r.type)&&typeof r.label==='string'&&r.label.length<=120&&C.id(r.sourceRef),'RECONCILIATION_REQUIRED');for(const d of [r.startDate,r.endDate])if(d!==null)C.civilStart(d);N(!r.startDate||!r.endDate||r.startDate<=r.endDate,'RECONCILIATION_REQUIRED');return {id:r.id,type:r.type,label:r.label,startDate:r.startDate,endDate:r.endDate};});
 }
 const validHead=(h,id)=>!!(h&&h.id===id&&h.kind==='PERSON'&&C.rev(h.revision)&&h.revision>0&&Array.isArray(h.paths));
 function general(get,id,a,now,requireActiveMember=false){
  // Reuse the canonical aggregate/head/dependency/model contracts, without
  // loading CPF, contact, birth data or identifiers for a directory query.
  const M=f4MemberModel_(true,a.actor.control),R=f4MemberRepository_(a.actor.control).planningHelpers();
  const rawHead=get('memberAggregateHeads/'+id);
  if(requireActiveMember&&!validHead(rawHead,id))return null;
  const h=R.head(rawHead,id,'PERSON'),docs={};
  for(const path of h.paths.filter(generalPath)){const v=get(path);if(!v&&requireActiveMember)return null;N(v&&v.idPessoa===id,'RECONCILIATION_REQUIRED');docs[path]=v;}
  R.dependencies(docs,get);const target={h,d:docs,M},person=docs['memberIdentities/'+id];
  if(requireActiveMember&&!person)return null;
  N(person,'RECONCILIATION_REQUIRED');
  if(person.technicalAccount)return null;
  const d=target.M.derive(target.d,id,target.h.revision,now);
  const activeMember=person.active===true&&!person.technicalAccount&&!d.state.blocked&&['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(d.state.state);
  if(requireActiveMember&&!activeMember)return null;
  const mask=a.masks(id,activeMember);
  if(!['idPessoa','displayLabel'].every(f=>mask.includes(f)))return null;
  const relations=(mask.includes('relations')||mask.includes('categories'))?relation(get,id):[],categories=[];
  if(mask.includes('categories')){
   if(['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE','MEMBRO_EM_ESPERA','SUSPENSO'].includes(d.state.state))categories.push('MEMBER');
   if(d.state.state==='EGRESSO')categories.push('EGRESS');
   if(relations.some(r=>['ACADEMIC_COLLABORATOR','PROFESSOR','ADVISOR','COORDINATOR'].includes(r.type)))categories.push('ACADEMIC');
   if(relations.some(r=>r.type==='EXTERNAL_PARTICIPANT'))categories.push('EXTERNAL');
   if(!categories.length)categories.push('UNCLASSIFIED');
  }
  const ident=target.d['memberIdentities/'+id]||person;
  const rawPortal=get('memberPortalProfiles/'+id);
  const portalProf=rawPortal&&rawPortal.sourceRevision===h.revision?rawPortal:null;
  const social=typeof rawPortal?.socialName==='string'?rawPortal.socialName.trim():'';
  const nick=typeof portalProf?.nickname==='string'?portalProf.nickname.trim():'';
  const includeExtendedNames=mask.includes('everydayName')||mask.some(f=>['state','functions','relations','history'].includes(f));
  const presentProfile=portalProf||(social?{socialName:social}:null);
  const nom=includeExtendedNames?f4MemberNames_().present(ident,presentProfile):null;
  const dto={idPessoa:id,displayLabel:social||person.displayName,...(nom?{everydayName:nom.everydayName}:{}),...(social?{socialName:social}:{}),...(nick?{nickname:nick}:{}),...(!social&&includeExtendedNames&&Object.hasOwn(person,'givenNames')?{givenNames:person.givenNames,familyNames:person.familyNames}:{}),...(person.institutionalCode?{institutionalCode:person.institutionalCode}:{})};
  if(mask.includes('state'))dto.state=d.state.state;
  if(mask.includes('categories'))dto.categories=categories;
  if(mask.includes('functions'))dto.functions=d.currentFunctions.map(f=>({roleKey:f.roleKey,group:f.group,startDate:f.startDate,endDate:f.endDateReal||f.endDatePlanned}));
  if(mask.includes('relations'))dto.relations=relations;
  if(activeMember&&mask.includes('academicSummary')&&isBoardActor(a)){dto.academicSummary=buildAcademicSummary(get,id,d.state.state,now);dto.entryDate=extractGeapaEntryDate(target);}
  return {dto,target,derived:d,mask,activeMember};
 }
 function prefetch(tx,ids,staticSet,academicIds=null){
  // Bounded server-side lookup of the approved cohort, never a private browser
  // dump or an unbounded collection scan. 250-person cap is explicit.
  const get=p=>tx.get(p).data(),batch=paths=>{for(let i=0;i<paths.length;i+=150)tx.getAll(paths.slice(i,i+150));};
  batch(ids.map(id=>'memberAggregateHeads/'+id));
  const paths=[...new Set(ids.flatMap(id=>{const h=get('memberAggregateHeads/'+id);if(!staticSet.has(id)&&!validHead(h,id))return [];N(h&&h.id===id&&h.kind==='PERSON'&&Array.isArray(h.paths),'RECONCILIATION_REQUIRED');return h.paths.filter(generalPath);} ))];
  N(paths.length<=2500,'SCOPE_TOO_LARGE');batch(paths);
  const acadSet=academicIds instanceof Set?academicIds:new Set();
  const extras=ids.flatMap(id=>['memberInstitutionalRelations/'+id,'memberPortalProfiles/'+id,...(acadSet.has(id)?['memberPrivateProfiles/'+id]:[])]);
  if(acadSet.size)extras.push('memberOperationalConfig/registration','institutionalCourseIndex/current');
  batch(extras);
  if(acadSet.size){
   const coursePaths=[...new Set([...acadSet].map(id=>get('memberPrivateProfiles/'+id)?.courseId).filter(C.id).map(cid=>'memberCourseCatalog/'+cid))];
   const reg=get('memberOperationalConfig/registration');
   const semPaths=[...new Set((Array.isArray(reg?.semesterIds)?reg.semesterIds:[]).filter(C.id).map(sid=>'academicSemesters/'+sid))];
   const refs=[...coursePaths,...semPaths];
   if(refs.length)batch(refs);
  }
 }
 function readRga(input){
  const p=input.params;
  C.exact(p,['personId','purpose','justification']);
  N(C.id(p.personId)&&RGA_PURPOSES.includes(p.purpose),'COMMAND_PAYLOAD_INVALID');
  N(typeof p.justification==='string'&&!/[\x00-\x1f<>]/.test(p.justification),'COMMAND_PAYLOAD_INVALID');
  const justification=p.justification.trim();
  N(justification.length>=10&&justification.length<=240,'COMMAND_PAYLOAD_INVALID');
  N(!/\b\d{3}\.\d{3}\.\d{3}-\d{2}\b/.test(justification),'PRIVACY_PII_PROHIBITED');
  return db.transaction(tx=>{
   const now=clock(),get=q=>tx.get(q).data();
   let a;
   try{
    a=access(get,now);
    N(isBoardActor(a),'ACCESS_REVOKED');
    const isDevSynthetic=a.sources.some(s=>s.syntheticPersonIds?.includes(p.personId));
    N(isDevSynthetic||a.canReadP7aDynamic,'ACCESS_REVOKED');
   }catch(err){
    const rc=get('peopleDirectoryControl/current');
    if(rc&&rc.mode==='COMPARE'&&typeof f4PeopleDirectoryControl_==='function'){
     emitCompare(f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,null,rc,{route:routes[2],actorOnly:true,coverageLimit:'TARGET_RGA_NOT_READ_ON_LEGACY_DENIAL'}));
    }
    throw err;
   }
   // Static allowedPersons NEVER grant /admin/pessoas/rga; target MUST be an active, unblocked member.
   const x=general(get,p.personId,a,now,true);
   if(!x||x.activeMember!==true||!x.mask.includes('rga')){
    if(a.rawDirectoryControl?.mode==='COMPARE'&&typeof f4PeopleDirectoryControl_==='function'){
     emitCompare(f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,a,a.rawDirectoryControl,{route:routes[2],actorOnly:true,coverageLimit:'TARGET_RGA_NOT_READ_ON_LEGACY_DENIAL'}));
    }
    N(false,'ACCESS_REVOKED');
   }
   if(a.rawDirectoryControl?.mode==='COMPARE'&&typeof f4PeopleDirectoryControl_==='function'){
    try{
     emitCompare(f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,a,a.rawDirectoryControl,{route:routes[2],targetState:x.derived.state.state,targetBlocked:x.derived.state.blocked===true,targetInStaticList:false,targetOrigin:'DYNAMIC'}));
    }catch{emitCompareFailure(routes[2],'COMPARE_EVALUATOR_ERROR');}
   }
   const counterId='PCR_'+C.hash({uid:identity.uid,env:config.environment}).slice(0,32);
   const counterPath='memberCadastralReadCounters/'+counterId;
   const prevCounter=get(counterPath);
   if(prevCounter)N(prevCounter.schemaVersion==='member-cadastral-read-counter-v1'&&prevCounter.uid===identity.uid,'RECONCILIATION_REQUIRED');
   const nextCounterRevision=(prevCounter?.revision||0)+1;
   const auditAt=auditClock();
   const auditId=C.hash({kind:'PEOPLE_DIRECTORY_RGA_READ',uid:identity.uid,target:p.personId,purpose:p.purpose,counterRev:nextCounterRevision,at:auditAt}).slice(0,32);
   const auditPath='memberAudit/'+auditId;
   N(!get(auditPath),'REVISION_CONFLICT');
   const inWindow=!!(prevCounter&&Number.isSafeInteger(prevCounter.windowStart)&&(now<prevCounter.windowStart||(now-prevCounter.windowStart)<WINDOW_MS));
   const windowStart=inWindow?prevCounter.windowStart:now;
   const nextReads=(inWindow?prevCounter.readCount:0)+1;
   const prevReveals=inWindow?(prevCounter.cpfRevealCount||0):0;
   N(nextReads<=MAX_READS,'RATE_LIMIT_EXCEEDED');
   const idPaths=x.target.h.paths.filter(q=>q.startsWith('memberIdentifiers/'));
   const activeRgas=[...new Set(idPaths.map(get).filter(v=>v&&v.idPessoa===p.personId&&v.active&&v.kind==='RGA').map(v=>v.value))];
   N(activeRgas.length<=1,'RECONCILIATION_REQUIRED');
   const rawRga=activeRgas[0]||null;
   const rgaPurged=get('memberPrivacyPurgeTombstones/'+p.personId+'_RGA')?.suppressReimport===true;
   const targetPriv=get('memberPrivateProfiles/'+p.personId);
   const targetCourse=targetPriv?.courseId&&C.id(targetPriv.courseId)?get('memberCourseCatalog/'+targetPriv.courseId):null;
   const acadMeta=typeof f4MemberRga_==='function'?f4MemberRga_().resolveAcademicIdNomenclature(get,{course:targetCourse}):{label:'Código de identificação acadêmica',source:'DEFAULT'};
   const person=x.target.d['memberIdentities/'+p.personId];
   const source=a.sources.find(s=>{
    if(s.syntheticPersonIds)return s.syntheticPersonIds.includes(p.personId)&&s.fieldMasks?.[cap]?.includes('rga');
    if(s.kind==='ROLE_CATALOG'||s.kind==='SECTORAL_POLICY')return a.canReadP7aDynamic===true&&a.dynamicMask.includes('rga');
    if(s.targets?.ownPerson||s.actorSelector?.group!=='DIRETORIA'||!s.fieldMasks?.[cap]?.includes('rga'))return false;
    return s.targets?.commandScopes?.includes('PEOPLE_DIRECTORY_CURRENT_MEMBERS')===true;
   });
   N(source,'ACCESS_REVOKED');
   const actorRoleKey=source.syntheticPersonIds?'DEV_SYNTHETIC_GRANT':((source.kind==='ROLE_CATALOG'||source.kind==='SECTORAL_POLICY')?(a.p7aAuthorizingRoleKey||a.matchedRoles?.[0]?.roleKey||source.actorSelector?.roleKey||'DIRETORIA'):(source.actorSelector?.roleKey||'DIRETORIA'));
   tx.set(counterPath,{schemaVersion:'member-cadastral-read-counter-v1',id:counterId,uid:identity.uid,revision:nextCounterRevision,windowStart,readCount:nextReads,cpfRevealCount:prevReveals,updatedAt:F.Timestamp.fromMillis(auditAt)});
   tx.set(auditPath,{schemaVersion:'member-rga-read-v1',actorUid:identity.uid,actorPersonId:a.actor.binding.idPessoa,actorRoleKey,targetPersonId:p.personId,purpose:p.purpose,justification,authorizationSource:source.id,authorizationRevision:source.revision,result:'ALLOWED',createdAt:F.Timestamp.fromMillis(auditAt)});
   return {ok:true,data:{schemaVersion:'people-rga-detail-v1',idPessoa:p.personId,...(person?.institutionalCode?{institutionalCode:person.institutionalCode}:{}),rga:rawRga,rgaPurged,academicIdLabel:acadMeta.label,academicIdMeta:acadMeta,purpose:p.purpose,allowedPurposes:RGA_PURPOSES,legalBasis:'POLITICA_INTERNA_V2_2_ART_10_PAR_3',notice:'Consulta pontual de '+acadMeta.label+' autorizada para finalidade institucional específica e registrada em auditoria.'},validUntil:a.expiresAt};
  });
 }
 function readHistoricalMinimum(input){
  const Cat=f4RoleCompetencyCatalog_();
  const p=input.params;
  const isSingle=Object.hasOwn(p,'personId');
  if(isSingle)C.exact(p,['personId','purpose','justification']);
  else C.exact(p,['purpose','justification','query','state','page','pageSize']);
  N(Cat.HISTORICAL_MINIMUM_PURPOSES.includes(p.purpose),'COMMAND_PAYLOAD_INVALID');
  N(typeof p.justification==='string'&&!/[\x00-\x1f<>]/.test(p.justification),'COMMAND_PAYLOAD_INVALID');
  const justification=p.justification.trim();
  N(justification.length>=10&&justification.length<=240,'COMMAND_PAYLOAD_INVALID');
  N(!/\b\d{3}\.\d{3}\.\d{3}-\d{2}\b/.test(justification),'PRIVACY_PII_PROHIBITED');
  if(isSingle){N(C.id(p.personId),'COMMAND_PAYLOAD_INVALID');}
  else{N(typeof p.query==='string'&&p.query.length<=80&&['','EGRESSO','DESLIGADO'].includes(p.state)&&Number.isInteger(p.page)&&p.page>=1&&p.page<=250&&[10,25,50].includes(p.pageSize),'COMMAND_PAYLOAD_INVALID');}
  return db.transaction(tx=>{
   const now=clock(),get=q=>tx.get(q).data(),rawCtrl=get('peopleDirectoryControl/current');
   if(rawCtrl&&rawCtrl.mode==='COMPARE'&&typeof f4PeopleDirectoryControl_==='function'){
    try{
     emitCompare(f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,null,rawCtrl,{route:routes[3],actorOnly:true,coverageLimit:'HISTORICAL_TARGETS_NOT_READ_IN_COMPARE'}));
    }catch{emitCompareFailure(routes[3],'COMPARE_EVALUATOR_ERROR');}
   }
   N(rawCtrl&&rawCtrl.mode==='SECTORAL'&&rawCtrl.historicalMinimumEnabled===true,'ACCESS_REVOKED');
   const a=access(get,now);
   N(a.sourceMode==='SECTORAL'&&a.canReadHistoricalMinimum===true,'ACCESS_REVOKED');
   const targetIds=isSingle?[p.personId]:discoverByStates(p.state?[p.state]:['EGRESSO','DESLIGADO']);
   N(targetIds.length<=250,'SCOPE_TOO_LARGE');
   if(targetIds.length){
    const batch=paths=>{for(let i=0;i<paths.length;i+=150)tx.getAll(paths.slice(i,i+150));};
    batch(targetIds.map(id=>'memberAggregateHeads/'+id));
    const genPaths=[...new Set(targetIds.flatMap(id=>{const h=get('memberAggregateHeads/'+id);if(!validHead(h,id))return [];return h.paths.filter(generalPath);}))];
    N(genPaths.length<=2500,'SCOPE_TOO_LARGE');
    batch(genPaths);
    batch(targetIds.map(id=>'memberPortalProfiles/'+id));
   }
   const M=f4MemberModel_(true,a.actor.control),R=f4MemberRepository_(a.actor.control).planningHelpers();
   const rows=[];
   const histMask=a.historicalMinimumMask||Cat.HISTORICAL_MINIMUM_FIELDS;
   for(const id of targetIds){
    const rawHead=get('memberAggregateHeads/'+id);
    if(!validHead(rawHead,id))continue;
    const h=R.head(rawHead,id,'PERSON'),docs={};
    for(const path of h.paths.filter(generalPath)){const v=get(path);if(!v||v.idPessoa!==id)continue;docs[path]=v;}
    if(!docs['memberIdentities/'+id])continue;
    R.dependencies(docs,get);
    const person=docs['memberIdentities/'+id];
    if(person.technicalAccount)continue;
    const d=M.derive(docs,id,h.revision,now);
    if(!['EGRESSO','DESLIGADO'].includes(d.state.state))continue;
    if(!isSingle&&p.state&&d.state.state!==p.state)continue;
    const rawPortal=get('memberPortalProfiles/'+id);
    const social=typeof rawPortal?.socialName==='string'?rawPortal.socialName.trim():'';
    const linkRows=M.rows(docs,'memberLinks');
    const categories=d.state.state==='EGRESSO'?['EGRESS']:['FORMER_MEMBER'];
    // Consolidate exercised functions via canonical occupation/tenure presentation:
    // excludes cancelled v3/v4 segments from effective exercise without deleting/rewriting Firestore rows.
    const histTenures=histMask.includes('functions')?f4MemberTenurePresentation_(docs,id,d,now).tenures:[];
    // Strictly minimum historical DTO (Decision 15):
    // ZERO contactEmail, ZERO phone, ZERO CPF/cpfMasked, ZERO RGA, ZERO academicSummary, ZERO exit/dismissal reason.
    const item={
     idPessoa:id,
     displayLabel:social||person.displayName,
     ...(histMask.includes('institutionalCode')&&person.institutionalCode?{institutionalCode:person.institutionalCode}:{}),
     state:d.state.state,
     ...(histMask.includes('categories')?{categories}:{}),
     ...(histMask.includes('periods')?{periods:linkRows.map(v=>({type:v.type,startDate:v.startDate,endDate:v.endDate})).sort((x,y)=>y.startDate.localeCompare(x.startDate))}:{}),
     ...(histMask.includes('functions')?{functions:histTenures.map(t=>({roleKey:t.roleKey,group:t.group,boardId:t.idDiretoria,startDate:t.startDate,endDate:t.endDate})).sort((x,y)=>y.startDate.localeCompare(x.startDate))}:{})
    };
    rows.push(item);
   }
   if(isSingle)N(rows.length===1,'RESOURCE_NOT_FOUND');
   const qNorm=!isSingle&&p.query?norm(p.query).trim():'';
   const filtered=isSingle?rows:rows.filter(v=>!qNorm||norm(v.displayLabel+' '+v.idPessoa+(v.institutionalCode?' '+v.institutionalCode:'')).includes(qNorm));
   filtered.sort((x,y)=>{const a1=norm(x.displayLabel),b1=norm(y.displayLabel);return a1<b1?-1:a1>b1?1:x.idPessoa.localeCompare(y.idPessoa);});
   const counterId='PCR_'+C.hash({uid:identity.uid,env:config.environment}).slice(0,32);
   const counterPath='memberCadastralReadCounters/'+counterId;
   const prevCounter=get(counterPath);
   if(prevCounter)N(prevCounter.schemaVersion==='member-cadastral-read-counter-v1'&&prevCounter.uid===identity.uid,'RECONCILIATION_REQUIRED');
   const nextCounterRevision=(prevCounter?.revision||0)+1;
   const auditAt=auditClock();
   const auditId=C.hash({kind:'PEOPLE_DIRECTORY_HISTORICAL_MINIMUM_READ',uid:identity.uid,target:isSingle?p.personId:'LIST',purpose:p.purpose,counterRev:nextCounterRevision,at:auditAt}).slice(0,32);
   const auditPath='memberAudit/'+auditId;
   N(!get(auditPath),'REVISION_CONFLICT');
   const inWindow=!!(prevCounter&&Number.isSafeInteger(prevCounter.windowStart)&&(now<prevCounter.windowStart||(now-prevCounter.windowStart)<WINDOW_MS));
   const windowStart=inWindow?prevCounter.windowStart:now;
   const nextReads=(inWindow?prevCounter.readCount:0)+1;
   const prevReveals=inWindow?(prevCounter.cpfRevealCount||0):0;
   N(nextReads<=MAX_READS,'RATE_LIMIT_EXCEEDED');
   const src=a.sources?.[0]||{id:'SECTORAL',revision:a.controlRevision||1};
   const actorRoleKey=a.historicalRoleKey||a.matchedRoles?.[0]?.roleKey||'DIRETOR_ADMINISTRATIVO';
   tx.set(counterPath,{schemaVersion:'member-cadastral-read-counter-v1',id:counterId,uid:identity.uid,revision:nextCounterRevision,windowStart,readCount:nextReads,cpfRevealCount:prevReveals,updatedAt:F.Timestamp.fromMillis(auditAt)});
   tx.set(auditPath,{schemaVersion:'member-historical-directory-read-v1',actorUid:identity.uid,actorPersonId:a.actor.binding.idPessoa,actorRoleKey,targetPersonId:isSingle?p.personId:null,targetCount:filtered.length,purpose:p.purpose,justification,authorizationOrigin:a.historicalMinimumOrigin||'ACTIVE_ROLE_FUNCTION',authorizationSource:src.id,authorizationRevision:src.revision,result:'ALLOWED',createdAt:F.Timestamp.fromMillis(auditAt)});
   if(isSingle){
    return {ok:true,data:{schemaVersion:'people-historical-minimum-detail-v1',item:filtered[0],purpose:p.purpose,allowedPurposes:Cat.HISTORICAL_MINIMUM_PURPOSES,privateFieldsIncluded:false,contactFieldsIncluded:false,exitReasonIncluded:false,notice:'Consulta histórica mínima de egressos e desligados (Decisão 15), registrada em auditoria.'},validUntil:a.expiresAt};
   }
   return {ok:true,data:{schemaVersion:'people-historical-minimum-list-v1',items:filtered.slice((p.page-1)*p.pageSize,p.page*p.pageSize),page:p.page,pageSize:p.pageSize,total:filtered.length,pages:Math.max(1,Math.ceil(filtered.length/p.pageSize)),purpose:p.purpose,allowedPurposes:Cat.HISTORICAL_MINIMUM_PURPOSES,privateFieldsIncluded:false,contactFieldsIncluded:false,exitReasonIncluded:false,notice:'Consulta histórica mínima de egressos e desligados (Decisão 15), registrada em auditoria.'},validUntil:a.expiresAt};
  });
 }
 function compare(input){
  C.exact(input,['route','targetState','targetInStaticList',...(Object.hasOwn(input,'targetId')?['targetId']:[])]);
  return db.transaction(tx=>{
   const now=clock(),get=q=>tx.get(q).data(),rawCtrl=get('peopleDirectoryControl/current');
   let legacy=null;
   try{
    const saved=rawCtrl&&rawCtrl.mode!=='LEGACY'?{...rawCtrl,mode:'LEGACY'}:rawCtrl;
    const legacyGet=q=>q==='peopleDirectoryControl/current'?saved:get(q);
    legacy=access(legacyGet,now);
   }catch(e){
    legacy={error:e?.code||'ACCESS_REVOKED'};
   }
   if(!rawCtrl)return {status:'NO_SECTORAL_CONTROL',route:input.route,targetState:input.targetState,legacyAllowed:!legacy.error,proposedAllowed:null,realAccessUnaffected:true};
   return f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,legacy.error?null:legacy,rawCtrl,{route:input.route,targetState:input.targetState,targetInStaticList:input.targetInStaticList===true,targetId:input.targetId});
  });
 }
 function read(input){
  C.exact(input,['route','params']);N(routes.includes(input.route),'COMMAND_TYPE_INVALID');
  if(input.route===routes[2])return readRga(input);
  if(input.route===routes[3])return readHistoricalMinimum(input);
  const p=input.params;
  if(input.route===routes[1])C.exact(p,['personId']);else C.exact(p,['query','category','state','role','order','page','pageSize',...(Object.hasOwn(p,'snapshot')?['snapshot']:[])]);
  if(input.route===routes[0]){
   N(typeof p.query==='string'&&p.query.length<=80&&['','MEMBER','EGRESS','ACADEMIC','EXTERNAL','UNCLASSIFIED'].includes(p.category)&&typeof p.state==='string'&&p.state.length<=40&&typeof p.role==='string'&&p.role.length<=48&&['name-asc','name-desc'].includes(p.order)&&Number.isInteger(p.page)&&p.page>=1&&p.page<=250&&[10,25,50].includes(p.pageSize),'COMMAND_PAYLOAD_INVALID');
   N(p.snapshot===undefined||typeof p.snapshot==='string'&&/^[a-f0-9]{64}$/.test(p.snapshot),'COMMAND_PAYLOAD_INVALID');
  }else N(C.id(p.personId),'COMMAND_PAYLOAD_INVALID');
  return db.transaction(tx=>{
   const now=clock(),get=q=>tx.get(q).data(),fence=get('portalReaderResourceFences/members_operations')?.revision||0;
   let a;
   try{
    a=access(get,now);
   }catch(err){
    const rc=get('peopleDirectoryControl/current');
    if(rc&&rc.mode==='COMPARE'&&typeof f4PeopleDirectoryControl_==='function'){
     emitCompare(f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,null,rc,{route:input.route,actorOnly:true,coverageLimit:'TARGET_COHORT_NOT_READ_ON_LEGACY_DENIAL'}));
    }
    throw err;
   }
   if(input.route===routes[1]){
    const isStatic=a.ids.includes(p.personId);
    if(!isStatic&&!a.canReadDynamic){
     if(a.rawDirectoryControl?.mode==='COMPARE'&&typeof f4PeopleDirectoryControl_==='function'){
      emitCompare(f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,a,a.rawDirectoryControl,{route:routes[1],actorOnly:true,coverageLimit:'TARGET_DETAIL_NOT_READ_ON_LEGACY_DENIAL'}));
     }
     N(false,'ACCESS_REVOKED');
    }
    const x=general(get,p.personId,a,now,!isStatic);
    if(!x){
     if(a.rawDirectoryControl?.mode==='COMPARE'&&typeof f4PeopleDirectoryControl_==='function'){
      emitCompare(f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,a,a.rawDirectoryControl,{route:routes[1],actorOnly:true,coverageLimit:'TARGET_DETAIL_NOT_READ_ON_LEGACY_DENIAL'}));
     }
     N(false,isStatic?'RESOURCE_NOT_FOUND':'ACCESS_REVOKED');
    }
    if(a.rawDirectoryControl?.mode==='COMPARE'&&typeof f4PeopleDirectoryControl_==='function'){
     try{
      const origin=isStatic?(x.activeMember&&a.canReadDynamic?'DYNAMIC_AND_STATIC':'STATIC_ONLY'):'DYNAMIC';
      emitCompare(f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,a,a.rawDirectoryControl,{route:routes[1],targetState:x.derived.state.state,targetBlocked:x.derived.state.blocked===true,targetInStaticList:origin==='STATIC_ONLY',targetOrigin:origin,legacyFields:x.mask}));
     }catch{emitCompareFailure(routes[1],'COMPARE_EVALUATOR_ERROR');}
    }
    // History is institutional data too; it needs its own explicit field mask.
    const mask=x.mask,detail={...x.dto};
    const responsibleByFnId={};
    if(mask.includes('functions')&&x.derived.currentFunctions.some(f=>f.group==='ASSESSORIA')){
     const drafts=get('institutionalGovernanceDrafts/current');
     for(const r of drafts?.records||[]){
      if(r?.kind!=='BOARD_PROCEDURE'||r.procedure?.type!=='ADVISOR_APPOINTMENT'||r.procedure?.enactment?.state!=='ENACTED')continue;
      const fnId=r.procedure.enactment.functionId,rfId=r.procedure.enactment.responsibleFunctionId;
      if(!fnId||!rfId||!x.derived.currentFunctions.some(f=>f.idVigencia===fnId))continue;
      const rf=get('memberFunctions/'+rfId),dirId=rf?get('memberIdentities/'+rf.idPessoa):null,dirPortal=rf?get('memberPortalProfiles/'+rf.idPessoa):null;
      const dirSocial=typeof dirPortal?.socialName==='string'?dirPortal.socialName.trim():'';
      if(dirSocial||dirId?.displayName)responsibleByFnId[fnId]=dirSocial||dirId.displayName;
     }
    }
    if(detail.functions){
     detail.functions=x.derived.currentFunctions.map(f=>({roleKey:f.roleKey,group:f.group,startDate:f.startDate,endDate:f.endDateReal||f.endDatePlanned,...(responsibleByFnId[f.idVigencia]?{responsibleDirectorName:responsibleByFnId[f.idVigencia]}:{})}));
    }
    if(mask.includes('history')){
     const eventRows=x.target.M.rows(x.target.d,'memberEvents'),linkRows=x.target.M.rows(x.target.d,'memberLinks');
     const suppressed=new Set(eventRows.filter(e=>e.supersedes).map(e=>e.supersedes));
     const activeEvents=eventRows.filter(e=>!suppressed.has(e.id)&&e.effect!==null);
     const ingressDates=activeEvents.filter(e=>e.effect==='INGRESSO'||(e.type==='INGRESSO'&&!e.effect)).map(e=>e.effectiveDate).filter(Boolean).sort();
     const linkStartDates=linkRows.map(l=>l.startDate).filter(Boolean).sort();
     detail.entryDate=ingressDates[0]||linkStartDates[0]||null;
     detail.history={
      links:linkRows.map(v=>({id:v.id,type:v.type,startDate:v.startDate,endDate:v.endDate})).sort((a,b)=>b.startDate.localeCompare(a.startDate)||a.id.localeCompare(b.id)),
      functions:x.target.M.rows(x.target.d,'memberFunctions').filter(f4MemberOccupations_().active).map(v=>{
       const role=x.target.d['memberRoleCatalog/'+v.idCargo],board=x.target.d['memberGovernanceBoards/'+v.idDiretoria];
       return {id:v.id,roleKey:role.roleKey,group:role.group,boardId:v.idDiretoria,boardName:board?.name||v.idDiretoria,startDate:v.startDate,endDate:v.endDateReal||v.endDatePlanned,...(responsibleByFnId[v.id]?{responsibleDirectorName:responsibleByFnId[v.id]}:{})};
      }).sort((a,b)=>b.startDate.localeCompare(a.startDate)||a.id.localeCompare(b.id)),
      events:activeEvents.filter(e=>e.type!=='RETIFICACAO'||e.effect).map(e=>({id:e.id,type:e.type==='RETIFICACAO'?e.effect:e.type,effectiveDate:e.effectiveDate,...(e.endDate?{endDate:e.endDate}:{}),...(e.idVinculo?{linkId:e.idVinculo}:{})})).sort((a,b)=>b.effectiveDate.localeCompare(a.effectiveDate)||a.id.localeCompare(b.id))
     };
     const view=f4MemberTenurePresentation_(x.target.d,p.personId,x.derived,now);
     // A history grant must not bypass the independent state/function masks.
     detail.presentation={...view,links:view.links.map(({state,...link})=>({...link,...(mask.includes('state')?{state}:{})})),tenures:mask.includes('functions')?view.tenures.map(t=>{const fnId=t.segments?.find(s=>responsibleByFnId[s.idVigencia])?.idVigencia;return fnId?{...t,responsibleDirectorName:responsibleByFnId[fnId]}:t;}):[]};
    }
    const prc=get('projectionRecoveryControl/current');
    const sr=prc&&typeof prc==='object'?prc.specializedReaders:null;
    const rgaRouteEnabled=Boolean(prc&&prc.enabled===true&&sr&&sr.enabled===true&&Array.isArray(sr.routes)&&sr.routes.includes('/admin/pessoas/rga'));
    const boardEligibleTarget=Boolean(x.activeMember&&isBoardActor(a));
    const hasDynamicBoardSource=a.canReadDynamic||a.sources.some(s=>Array.isArray(s.syntheticPersonIds));
    detail.rgaConsultationAvailable=Boolean(boardEligibleTarget&&mask.includes('rga')&&rgaRouteEnabled);
    detail.rgaConsultationStatus=detail.rgaConsultationAvailable
     ?'AVAILABLE'
     :(boardEligibleTarget&&hasDynamicBoardSource&&(!mask.includes('rga')||!rgaRouteEnabled)?'DISABLED':'UNAVAILABLE');
    detail.privateFieldsAvailable=f4PeopleCadastralReader_({config,identity,clock}).probeAvailability(get,p.personId,now);
    return {ok:true,data:detail,validUntil:a.expiresAt};
   }
   const staticSet=new Set(a.ids);
   const discoveredIds=a.canReadDynamic?discoverCurrentMemberIds():[];
   const allIds=a.canReadDynamic?[...new Set([...a.ids,...discoveredIds])].sort():a.ids;
   N(allIds.length<=250,'SCOPE_TOO_LARGE');
   const isDevSynthetic=a.sources.some(s=>Array.isArray(s.syntheticPersonIds));
   const includeAcademic=isBoardActor(a)&&(a.dynamicMask.includes('academicSummary')||(isDevSynthetic&&a.canReadP7aDynamic));
   const academicIds=includeAcademic?new Set(isDevSynthetic?allIds:discoveredIds):null;
   if(allIds.length)prefetch(tx,allIds,staticSet,academicIds);
   const resolved=allIds.map(id=>general(get,id,a,now,!staticSet.has(id))).filter(Boolean),all=resolved.map(x=>x.dto);
   if(a.rawDirectoryControl?.mode==='COMPARE'&&typeof f4PeopleDirectoryControl_==='function'){
    try{
     const bucketMap=new Map();
     for(const x of resolved){
      const id=x.dto.idPessoa,inStatic=staticSet.has(id),origin=inStatic?(x.activeMember&&a.canReadDynamic?'DYNAMIC_AND_STATIC':'STATIC_ONLY'):'DYNAMIC';
      const st=x.derived.state.state,blk=x.derived.state.blocked===true;
      const key=st+'|'+blk+'|'+origin+'|'+x.mask.slice().sort().join(',');
      const b=bucketMap.get(key)||{targetState:st,targetBlocked:blk,origin,legacyFields:x.mask.slice(),count:0};
      b.count+=1;
      bucketMap.set(key,b);
     }
     const buckets=[...bucketMap.values()];
     if(buckets.length){
      const batch=f4PeopleDirectoryControl_().compareBatch(get,config,identity,now,a,a.rawDirectoryControl,routes[0],buckets);
      for(const r of batch.results)emitCompare(r);
     }else{
      emitCompare(f4PeopleDirectoryControl_().compareAccess(get,config,identity,now,a,a.rawDirectoryControl,{route:routes[0],actorOnly:true,coverageLimit:'EMPTY_COHORT'}));
     }
    }catch{emitCompareFailure(routes[0],'COMPARE_EVALUATOR_ERROR');}
   }
   const maskEvery=field=>resolved.length?resolved.every(x=>x.mask.includes(field)):a.dynamicMask.includes(field);
   N((!p.category||maskEvery('categories'))&&(!p.state||maskEvery('state'))&&(!p.role||maskEvery('functions')),'ACCESS_REVOKED');
   const snapshot=K.digest({uid:identity.uid,sources:a.sources,actorRevision:a.actor.actor.h.revision,subject:a.actor.subject.authzEpoch,authority:a.actor.control,rows:all,fence});
   if(p.snapshot)N(p.snapshot===snapshot,'DIRECTORY_CHANGED');
   const qNorm=p.query?norm(p.query).trim():'';const rows=all.filter(v=>(!qNorm||norm(v.displayLabel+' '+(v.givenNames||'')+' '+(v.familyNames||'')+' '+(v.everydayName||'')+' '+v.idPessoa+(v.institutionalCode?' '+v.institutionalCode:'')).includes(qNorm)||(/^\d{6}$/.test(qNorm)&&v.institutionalCode?.slice(6)===qNorm))&&(!p.category||v.categories?.includes(p.category))&&(!p.state||v.state===p.state)&&(!p.role||v.functions?.some(f=>f.roleKey===p.role)));
   rows.sort((a,b)=>{const x=norm(a.displayLabel),y=norm(b.displayLabel),cmp=x<y?-1:x>y?1:a.idPessoa.localeCompare(b.idPessoa);return p.order==='name-desc'?-cmp:cmp;});
   return {ok:true,data:{items:rows.slice((p.page-1)*p.pageSize,p.page*p.pageSize),page:p.page,pageSize:p.pageSize,total:rows.length,pages:Math.max(1,Math.ceil(rows.length/p.pageSize)),snapshot,scope:'POLICY_PERSONS',options:{states:[...new Set(all.map(v=>v.state).filter(Boolean))].sort(),roles:[...new Set(all.flatMap(v=>(v.functions||[]).map(f=>f.roleKey)))].sort()},privateFieldsIncluded:false},validUntil:a.expiresAt};
  });
 }
 return {routes,read,access,compare,fields,RGA_PURPOSES};
}
