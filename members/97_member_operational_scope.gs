// Optional, explicit command scopes on the existing institutional policy.
// These do not authorize a role: the normal live-function/capability proof is
// still required, and every resource is derived by a closed family producer.
function f4MemberOperationalScope_(get,q,limits,actorPerson,command,now){
 const K=f4MemberAuthzContracts_(),N=K.need;K.targets(limits);
 const scopes=limits.commandScopes||[],t=q.target;
 if(scopes.includes('ATTENDANCE_RH')&&q.capability==='MEMBERS_DISCIPLINE_EXECUTE'){
  N(q.kind==='EXPLICIT'&&!limits.ownPerson&&limits.allowedPersons.includes(t.personId)&&limits.allowedTargetScopes.includes('RECURSOS_HUMANOS')&&t.scopeKey==='RECURSOS_HUMANOS'&&t.purpose==='ATTENDANCE_RH'&&t.fieldMask.length===0&&/^ADM_[a-f0-9]{32}$/.test(t.caseId));
  const op=t.caseId.slice(4),intent=get('memberPreparedIntents/'+op),context=intent?.disciplineContext,r=intent?.input;
  N(intent?.ownerUid===q.uid&&r?.target.personId===t.personId&&r.target.linkId===t.linkId&&context?.caseId===f4MemberAttendanceCases_().caseId(t.personId,context.cycleId));
  const roots=['memberAttendanceCases/'+context.caseId,'memberLinks/'+t.linkId];K.subset(roots,limits.allowedResources);
  N(['members.attendance.record','members.discipline.dismiss'].includes(r.commandType));
  N(K.digest([...t.resources].sort())===K.digest([...roots,...(r.commandType==='members.discipline.dismiss'?['memberEvents/EVT_'+op]:[])].sort()));return true;
 }
 if(scopes.includes('ACCOUNT_BINDING')&&q.capability==='MEMBERS_BINDING_MANAGE'){
  const named=limits.allowedPersons.includes(t.personId),dynamic=scopes.includes('ACCOUNT_BINDING_CURRENT_MEMBERS');
  if(!named||q.kind==='ROLE'){if(!named)N(dynamic);const actor=f4MemberAuthz_().identify(get,q.uid,now);N(actor.derived.currentFunctions.some(f=>f.roleKey==='DIRETOR_ADMINISTRATIVO'&&f.group==='DIRETORIA'&&f.scopeKey==='ADMINISTRACAO'));if(!named)N(f4MemberBindingTargetEligible_(get,t.personId,now));}
  N((q.kind==='EXPLICIT'||(q.kind==='ROLE'&&actorPerson!==t.personId))&&!limits.ownPerson&&(named||dynamic)&&limits.allowedTargetScopes.includes('ADMINISTRACAO')&&t.scopeKey==='ADMINISTRACAO'&&t.purpose==='ACCOUNT_BINDING'&&t.fieldMask.length===0);
  if(t.resources.length===1&&t.resources[0]==='memberIdentities/'+t.personId)return true;
  const v=get('memberBindingVerifications/'+t.caseId);N(v?.schemaVersion==='member-binding-verification-v1'&&v.ownerUid===q.uid&&v.personId===t.personId);
  N(K.digest([...t.resources].sort())===K.digest(['memberAuthBindings/'+v.account.uid,'portalUsers/'+v.account.uid,'portalAccessStatus/'+v.account.uid].sort()));return true;
 }

 if(scopes.includes('OWN_MEMBER_RESOURCES')&&q.kind==='SELF'&&['MEMBERS_SELF_READ','MEMBERS_SELF_UPDATE'].includes(q.capability)){
  N(limits.ownPerson&&t.personId===actorPerson&&t.scopeKey===null&&t.boardId===null&&t.roleKey===null);
  if(q.capability==='MEMBERS_SELF_UPDATE')N(t.resources.length===1&&t.resources[0]==='memberPrivateProfiles/'+actorPerson||t.fieldMask.length===0&&t.resources.length===2&&t.resources.includes('memberProfileCorrectionIndexes/'+actorPerson)&&t.resources.some(p=>/^memberProfileCorrections\/[a-f0-9]{32}$/.test(p)));
  else{const head=get('memberAggregateHeads/'+actorPerson);N(head?.id===actorPerson&&Array.isArray(head.paths));N(t.resources.every(path=>path==='memberCurrentStates/'+actorPerson||head.paths.includes(path)&&/^member(Identities|Identifiers|PrivateProfiles|Functions)\//.test(path)&&get(path)?.idPessoa===actorPerson));}
  // Field masks, live membership, policy revisions and subject/binding fences
  // are still checked by the existing M13 authorization computation.
  return true;
 }
 if(q.capability==='MEMBERS_PROFILE_CORRECT'&&scopes.includes('PROFILE_CORRECTION')){if(scopes.includes('PROFILE_CORRECTION_CURRENT_MEMBERS')){N(q.kind==='ROLE');N(f4MemberProfileTargetEligible_(get,t.personId,now,t.purpose==='IMPORTED_INACTIVITY_RECTIFICATION'));}else N(limits.allowedPersons.includes(t.personId)||!f4ExecutionEnvironment_().production&&limits.allowedPersons.length===0);N(!limits.ownPerson&&t.scopeKey==='ADMINISTRACAO'&&limits.allowedTargetScopes.includes(t.scopeKey)&&(t.purpose==='PROFILE_CORRECTION'||t.purpose==='IMPORTED_INACTIVITY_RECTIFICATION'&&t.fieldMask.length===0&&t.resources.length===1&&t.resources[0]==='memberIdentities/'+t.personId&&get('memberImportRectificationApprovals/'+t.caseId)?.active===true)&&t.resources.every(p=>p==='memberIdentities/'+t.personId||p==='memberPrivateProfiles/'+t.personId||p==='memberProfileCorrectionIndexes/'+t.personId||p==='memberProfileCorrections/'+t.caseId||p.startsWith('memberIdentifiers/')&&get(p)?.idPessoa===t.personId||/^memberIdentifiers\/I_[a-f0-9]{32}$/.test(p)&&!get(p)));return true;}
 if(scopes.includes('ENROLLMENT_SUPERVISION')&&q.capability==='MEMBERS_INGRESS_EXECUTE'&&
    command?.payload?.operation==='MANAGE_INVITATION'&&['ACKNOWLEDGE','REQUEST_CORRECTION'].includes(command.payload.action)){
  N(q.kind==='ROLE'&&!limits.ownPerson&&limits.allowedTargetScopes.includes('ADMINISTRACAO')&&t.scopeKey==='ADMINISTRACAO'&&
    t.resources.length===1&&t.resources[0]==='memberEnrollments/'+command.payload.enrollmentId);
  return true;
 }
 if(scopes.includes('ENROLLMENT_SUPERVISION')&&!scopes.includes('ADMINISTRATIVE_INGRESS')&&q.capability==='MEMBERS_INGRESS_EXECUTE')N(false);
 if(command?.commandType==='members.ingress.execute'&&q.capability==='MEMBERS_INGRESS_EXECUTE'&&scopes.includes('ADMINISTRATIVE_INGRESS')){
  N(!limits.ownPerson&&t.scopeKey==='ADMINISTRACAO'&&limits.allowedTargetScopes.includes(t.scopeKey));
  const body=f4MemberActContent_().act(get,command,now);
  N(body.facts.schemaVersion==='member-effectivation-v1'&&command.payload.operation==='RECORD_EFFECTIVATION'||body.facts.schemaVersion==='member-administrative-ingress-v1'&&command.payload.operation==='RECORD_INGRESS'||body.facts.schemaVersion==='member-preregistration-v1'&&command.payload.operation==='PRE_REGISTER'||body.facts.schemaVersion==='member-invitation-action-v1'&&command.payload.operation==='MANAGE_INVITATION');
  // authorizeCommand already compared resources with the exact prospective
  // canonical changes; no arbitrary path prefix becomes a write capability.
  N(t.resources.every(p=>/^member(Identities|Identifiers|Links|Events|Enrollments|EnrollmentIndexes|AdmissionApprovals|AdmissionApprovalIndexes|PreRegistrationDrafts)\/[A-Za-z0-9_-]{1,48}$/.test(p)));
  return true;
 }
 if(['MEMBERS_VOLUNTARY_EXIT_EXECUTE','MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE'].includes(q.capability)&&scopes.includes('VOLUNTARY_REVIEW')){
  N(!limits.ownPerson&&t.scopeKey==='RECURSOS_HUMANOS'&&limits.allowedTargetScopes.includes(t.scopeKey));
  const request=get('memberVoluntaryRequests/'+t.caseId);f4MemberVoluntaryWorkflow_().validate(request);
  N(request.personId===t.personId&&request.linkId===t.linkId&&t.purpose===(q.capability==='MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE'?'VOLUNTARY_SUSPENSION':'VOLUNTARY_EXIT'));
  N((request.modality==='SUSPENSAO_TEMPORARIA')===(q.capability==='MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE'));
  N(t.resources.every(p=>p==='memberVoluntaryRequests/'+request.id||p==='memberVoluntaryIndexes/'+t.personId||p==='memberLinks/'+t.linkId||/^memberEvents\/EVT_[a-f0-9]{32}$/.test(p)));
  return true;
 }
 K.match(t,limits,actorPerson);return true;
}

// Existing production opt-ins use the canonical graph, never a directory projection.
function f4MemberProfileTargetEligible_(get,id,now,importRectification=false){
 const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS')),v=f4MemberAuthz_().load(get,id,control),person=v.d['memberIdentities/'+id],state=v.M.derive(v.d,id,v.h.revision,now).state;
 return !person.technicalAccount&&['MEMBRO_INGRESSANTE','MEMBRO_EFETIVO'].includes(state.state)&&(importRectification||person.active===true&&state.blocked===false);
}
function f4MemberBindingTargetEligible_(get,id,now){return f4MemberProfileTargetEligible_(get,id,now);}
function f4MemberSelfActorEligible_(get,uid,now){
 if(!f4Core_().id(uid))return null;
 const b=get('memberAuthBindings/'+uid);
 if(!b||b.uid!==uid||b.active!==true||!f4Core_().id(b.idPessoa))return null;
 const subj=get('memberAuthzSubjects/'+b.idPessoa);
 if(!subj||subj.idPessoa!==b.idPessoa||subj.active!==true)return null;
 return f4MemberProfileTargetEligible_(get,b.idPessoa,now)?b.idPessoa:null;
}
