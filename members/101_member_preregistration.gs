// PRE_REGISTER extends the existing ingress command. It reserves canonical
// identity and records a draft only; no memberLink or INGRESSION event exists.
function f4MemberPreRegistration_(){
 const C=f4Core_(),N=C.need,U=f4MemberFamilyInputs_(),E=f4MemberEnrollmentContract_(),K=f4MemberCommandCatalog_();
 function validate(r){
  C.exact(r.target,['personId','linkId']);N(C.id(r.target.personId)&&r.target.linkId===null&&r.evidenceRefs.length>0,'COMMAND_PAYLOAD_INVALID');
  C.exact(r.payload,['operation','identity','identifiers','registration','profile','approvalRef',...(Object.hasOwn(r.payload,'academicContext')?['academicContext']:[]),...(Object.hasOwn(r.payload,'sourcePreregDraftId')?['sourcePreregDraftId']:[])]);N(r.payload.operation==='PRE_REGISTER'&&(r.payload.approvalRef===null?r.decisionRef===null:C.id(r.payload.approvalRef)&&C.id(r.decisionRef))&&Array.isArray(r.payload.identifiers),'COMMAND_PAYLOAD_INVALID');
  if(r.payload.sourcePreregDraftId!==undefined)N(C.id(r.payload.sourcePreregDraftId),'COMMAND_PAYLOAD_INVALID');
  if(r.payload.academicContext!==undefined){N(r.payload.academicContext&&typeof r.payload.academicContext==='object'&&!Array.isArray(r.payload.academicContext),'COMMAND_PAYLOAD_INVALID');C.exact(r.payload.academicContext,['institution','campus','identificationMethod','documentaryReference']);}
  if(r.payload.identity!==null){const idKeys=['displayName',...(['givenNames','familyNames'].filter(k=>Object.hasOwn(r.payload.identity,k)))];C.exact(r.payload.identity,idKeys);N(typeof r.payload.identity.displayName==='string','COMMAND_PAYLOAD_INVALID');if(idKeys.length>1){N(idKeys.includes('givenNames')&&idKeys.includes('familyNames'),'COMMAND_PAYLOAD_INVALID');f4MemberNames_().validateStructured(r.payload.identity.givenNames,r.payload.identity.familyNames,r.payload.identity.displayName,'COMMAND_PAYLOAD_INVALID');}}
  for(const v of r.payload.identifiers){C.exact(v,['id','kind','value']);N(C.id(v.id)&&['EMAIL','RGA'].includes(v.kind),'COMMAND_PAYLOAD_INVALID');}
  E.quick(r.payload.registration);return true;
 }
 function approval(get,ref,registration,now){
  const d=get('memberAdmissionApprovals/'+ref);N(d,'ADMISSION_APPROVAL_REQUIRED');N(d?.schemaVersion==='member-admission-approval-v1'&&d.id===ref&&C.rev(d.revision)&&d.revision>0,'SCHEMA_INVALID');N(d.active===true,'ADMISSION_APPROVAL_INACTIVE');
  N(d.registrationDigest===C.hash({email:registration.email,rga:registration.rga})&&C.id(d.reference)&&C.id(d.approvedBy),'ADMISSION_APPROVAL_REQUIRED');
  if(d.enrollmentId){const e=get('memberEnrollments/'+d.enrollmentId);N(e?.personId===d.personId&&e.approvalId===d.id&&e.approval?.reference===d.reference&&get('memberEnrollmentIndexes/'+d.personId)?.activeEnrollmentId===e.id&&['PRE_REGISTERED','INVITED','ACCEPTED'].includes(e.status),'ADMISSION_APPROVAL_INACTIVE');}
  N(['MEMBRO_INGRESSANTE','MEMBRO_EFETIVO'].includes(d.membershipType),'ADMISSION_CATEGORY_INVALID');C.civilStart(d.approvedOn);N(C.civilStart(d.approvedOn)<=now,'COMMAND_PAYLOAD_INVALID');
  if(Object.hasOwn(d,'recognizedEffects')){
   const effects=d.recognizedEffects;
   C.exact(effects,['on','reference','approvedBy']);
   N(C.id(effects.reference)&&C.id(effects.approvedBy)&&C.civilStart(effects.on)<=now&&
    get('memberOperationalConfig/registration')?.recognizePastAdmission===true,'ADMISSION_APPROVAL_REQUIRED');
  }
  return d;
 }
 function snapshot(a){
  return {reference:a.reference,approvedBy:a.approvedBy,approvedOn:a.approvedOn,membershipType:a.membershipType,...(a.recognizedEffects?{recognizedEffects:a.recognizedEffects}:{})};
 }
 function key(registration){return 'AP_'+C.hash({email:registration.email,rga:registration.rga}).slice(0,40);}
 function locate(get,registration,reference,now){
  const pair=f4MemberRegistrationIdentity_().normalize({email:registration.email,rga:registration.rga}),indexed=key(pair),index=get('memberAdmissionApprovalIndexes/'+indexed),legacy=get('memberAdmissionApprovals/'+indexed);
  if(index)N(index.schemaVersion==='member-admission-approval-index-v1'&&index.id===indexed&&C.rev(index.revision)&&index.revision>0&&index.registrationDigest===C.hash(pair)&&Array.isArray(index.approvalIds)&&index.approvalIds.length>0&&index.approvalIds.length<=16&&index.approvalIds.every(C.id)&&new Set(index.approvalIds).size===index.approvalIds.length,'ADMISSION_APPROVAL_AMBIGUOUS');
  const ids=[...new Set([...(index?.approvalIds||[]),...(legacy?[indexed]:[])])];
  N(ids.length<=1,'ADMISSION_APPROVAL_AMBIGUOUS');
  // Compatibility for an explicit historical reference. New forms never send
  // it; historical sources must be indexed through the administrative issuer.
  const ref=ids[0]||(!index&&C.id(reference)?reference:indexed);
  return approval(get,ref,pair,now);
 }
 function proposal(get,r,now){
  validate(r);const p=r.payload,id=r.target.personId,body=f4MemberActContent_().act(get,r,now),facts=body.facts;
  C.exact(facts,['schemaVersion','personId','approvalRef','approvalRevision','policyRevision']);
  N(facts.schemaVersion==='member-preregistration-v1'&&facts.personId===id&&facts.approvalRef===p.approvalRef,'M13_ACT_INVALID');
  const policy=get('memberOperationalConfig/registration');N(policy?.schemaVersion==='member-registration-policy-v1'&&policy.enabled===true&&policy.stagedEnrollment===true&&policy.revision===facts.policyRevision&&Number.isSafeInteger(policy.invitationLifetimeHours)&&policy.invitationLifetimeHours>0&&policy.invitationLifetimeHours<=720,'ACCESS_REVOKED');
  const today=Utilities.formatDate(new Date(now),'America/Cuiaba','yyyy-MM-dd'),registration=E.quick(p.registration),a=p.approvalRef===null?null:locate(get,registration,p.approvalRef,now);
  N((a?a.id===p.approvalRef&&a.revision===facts.approvalRevision&&a.reference===r.decisionRef:facts.approvalRevision===0&&r.decisionRef===null)&&K.equal(registration,p.registration),'REVISION_CONFLICT');
  const resolution=f4MemberRegistrationIdentity_().resolve(get,{email:registration.email,rga:registration.rga});N(resolution.personId===null||resolution.personId===id,'AUTH_BINDING_INVALID');
  const identity=get('memberIdentities/'+id),h=get('memberAggregateHeads/'+id),expected=U.revision(r,'memberAggregateHeads/'+id),control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  N((h?.revision||0)===expected,'REVISION_CONFLICT');N(identity?p.identity===null:!h&&p.identity?.displayName===registration.fullName&&(!Object.hasOwn(registration,'givenNames')||(p.identity.givenNames===registration.givenNames&&p.identity.familyNames===registration.familyNames)),'COMMAND_PAYLOAD_INVALID');
  if(identity){const loaded=f4MemberAuthz_().load(get,id,control),s=loaded.M.derive(loaded.d,id,loaded.h.revision,now).state;N(['SEM_VINCULO','DESLIGADO','EGRESSO','MEMBRO_EM_ESPERA'].includes(s.state),'DOMAIN_STATE_INVALID');}
  const changes=[],entity=(col,key,fields)=>({schemaVersion:'m1-'+col+'-v1',id:key,revision:1,origin:'M13_COMMAND',...fields});
  function add(path,data){const old=get(path),revision=U.revision(r,path);N((old?.revision||0)===revision&&data.revision===revision+1,'REVISION_CONFLICT');changes.push({path,expectedRevision:revision,data});}
  if(!identity)add('memberIdentities/'+id,entity('memberIdentities',id,{idPessoa:id,displayName:registration.fullName,...(Object.hasOwn(registration,'givenNames')?{givenNames:registration.givenNames,familyNames:registration.familyNames}:{}),technicalAccount:false,active:true}));
  for(const item of p.identifiers){N(!get('memberIdentifiers/'+item.id)&&resolution.identifiers.some(v=>v.kind===item.kind&&v.value===item.value),'COMMAND_PAYLOAD_INVALID');add('memberIdentifiers/'+item.id,entity('memberIdentifiers',item.id,{idPessoa:id,kind:item.kind,value:item.value,active:true}));}
  for(const item of resolution.identifiers){const claim=get('memberIdentifierClaims/'+C.hash(item));N(claim?.active&&claim.idPessoa===id||p.identifiers.filter(v=>v.kind===item.kind&&v.value===item.value).length===1,'COMMAND_PAYLOAD_INVALID');}
  const indexPath='memberEnrollmentIndexes/'+id,index=get(indexPath);N(!index||index.schemaVersion==='member-enrollment-index-v1'&&index.personId===id&&index.activeEnrollmentId===null,'OPERATION_CONFLICT');
  const enrollment=E.create({id:r.operationId,personId:id,registration,approval:a?snapshot(a):null,actorUid:r.ownerUid,now,expiresAt:now+policy.invitationLifetimeHours*3600000});
  if(p.sourcePreregDraftId){
   const draftPath='memberPreRegistrationDrafts/'+p.sourcePreregDraftId,draftDoc=get(draftPath);
   N(draftDoc&&draftDoc.schemaVersion==='member-prereg-draft-v1'&&draftDoc.status==='CONFIRMED_BY_RH'&&draftDoc.candidateEmail===registration.email&&!draftDoc.linkedEnrollmentId,'DOMAIN_STATE_INVALID');
   const actor=f4MemberAuthz_().identify(get,r.ownerUid,now);
   const isRhDir=actor.derived.currentFunctions.some(f=>f.roleKey==='DIRETOR_RECURSOS_HUMANOS'&&f.group==='DIRETORIA'&&f.scopeKey==='RECURSOS_HUMANOS'&&f.idDiretoria===draftDoc.boardId);
   N(isRhDir&&actor.binding.idPessoa!==id,'AUTHORIZATION_DENIED');
   enrollment.sourcePreregDraftId=p.sourcePreregDraftId;
   add(draftPath,{...draftDoc,revision:draftDoc.revision+1,linkedEnrollmentId:r.operationId,linkedAt:now,linkedByPersonId:actor.binding.idPessoa});
  }
  if(a&&a.id!==key(registration))enrollment.approvalId=a.id;
  enrollment.profile=E.profile(p.profile,today);
  const knownCourse=a?.courseId||get('memberPrivateProfiles/'+id)?.courseId;
  if(knownCourse&&(!enrollment.profile.courseId||a?.courseId))enrollment.profile.courseId=knownCourse;
  if(typeof f4MemberRga_==='function'){
   const ctx=p.academicContext||{};
   const inspected=f4MemberRga_().inspect(get,registration.rga,{policy,date:today,institution:ctx.institution||'',campus:ctx.campus||'',identificationMethod:ctx.identificationMethod||undefined,referenceCourseId:enrollment.profile.courseId||undefined,documentaryReference:ctx.documentaryReference||undefined});
   if(inspected.classification!=='LEGACY_NO_COURSE_CODE'){
    N(inspected.classification!=='INVALID_FORMAT','COMMAND_PAYLOAD_INVALID');
    N(inspected.classification!=='AMBIGUOUS_COURSE','COURSE_AMBIGUOUS');
    N(inspected.classification==='ELIGIBLE','COURSE_NOT_ELIGIBLE');
    if(inspected.course){
     N(!enrollment.profile.courseId||enrollment.profile.courseId===inspected.course.id,'COURSE_IDENTIFICATION_MISMATCH');
     enrollment.profile.courseId=enrollment.profile.courseId||inspected.course.id;
    }
    if(ctx.identificationMethod==='DOCUMENT_DECLARATION'&&inspected.classification==='ELIGIBLE'&&String(ctx.documentaryReference||'').trim().length>=4){
     enrollment.academicContext={
      institution:String(ctx.institution||inspected.course?.institution||'').trim(),
      campus:String(ctx.campus||inspected.course?.campus||'').trim(),
      identificationMethod:'DOCUMENT_DECLARATION',
      documentaryReference:String(ctx.documentaryReference||'').trim()
     };
    }
   }
  }
  if(enrollment.profile.courseId)E.eligibleCourse(get,policy,enrollment.profile.courseId);N(!get('memberEnrollments/'+r.operationId),'OPERATION_CONFLICT');add('memberEnrollments/'+r.operationId,enrollment);
  add(indexPath,{schemaVersion:'member-enrollment-index-v1',personId:id,revision:(index?.revision||0)+1,activeEnrollmentId:r.operationId});
  const overlay=Object.fromEntries(changes.map(v=>[v.path,v.data])),paths=[...new Set([...(h?.paths||[]),...changes.filter(v=>/^member(Identities|Identifiers)\//.test(v.path)).map(v=>v.path)])].sort();
  const future=path=>path==='memberAggregateHeads/'+id?{schemaVersion:'m11-head-v1',id,kind:'PERSON',revision:Math.max(1,expected+1),paths}:Object.hasOwn(overlay,path)?overlay[path]:get(path);
  return {changes,target:f4MemberAuthz_().load(future,id,control),effect:'PRE_REGISTRATION',effectiveDate:today,expected};
 }
 function change(c,id){
  const d=c.data;
  if(c.path.startsWith('memberPreRegistrationDrafts/')){
   N(d&&d.schemaVersion==='member-prereg-draft-v1'&&c.path==='memberPreRegistrationDrafts/'+d.draftId&&C.rev(c.expectedRevision)&&c.expectedRevision>0&&d.revision===c.expectedRevision+1&&d.status==='CONFIRMED_BY_RH'&&C.op(d.linkedEnrollmentId),'REVISION_CONFLICT');
   return true;
  }
  N(C.rev(c.expectedRevision)&&d.revision===c.expectedRevision+1&&d.personId===id,'REVISION_CONFLICT');
  if(c.path.startsWith('memberEnrollments/')){
   E.validate(d);N(c.path==='memberEnrollments/'+d.id,'COMMAND_PAYLOAD_INVALID');
   if(c.expectedRevision===0)N(d.status==='PRE_REGISTERED'&&d.revision===1&&d.uid===null&&d.invitedAt===null&&d.respondedAt===null&&d.completedAt===null&&d.normAcknowledgement===null&&d.imageManifestation===null,'COMMAND_PAYLOAD_INVALID');
  }else{C.exact(d,['schemaVersion','personId','revision','activeEnrollmentId']);N(c.path==='memberEnrollmentIndexes/'+id&&d.schemaVersion==='member-enrollment-index-v1'&&(d.activeEnrollmentId===null||C.op(d.activeEnrollmentId)),'COMMAND_PAYLOAD_INVALID');}
  return true;
 }
 return {validate,approval,key,locate,snapshot,proposal,change};
}
