// Technical DEV access is a separate, protected UID record. It is never a role,
// institutional grant, membership, or portable production authorization.
function f4DevAdmin_(){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),K=f4MemberAuthzContracts_();
 const project='geapa-convergencia-dev',path=uid=>'coreDevAdmins/'+uid;
 function profile(get,uid,now,required=false){
  N(C.id(uid)&&Number.isSafeInteger(now),'AUTH_BINDING_INVALID');
  const p=get(path(uid));if(!p){N(!required,'AUTHORIZATION_DENIED');return null;}
  // Runtime identity and the immutable DEV destination must agree even when a
  // copied record claims DEV. No client field can select this environment.
  f4DevBoundary_().check();
  N(f4DevBoundary_().permit({environment:'DEV',projectId:project,database:'(default)'}),'DESTINATION_INVALID');
  C.exact(p,['schemaVersion','projectId','environment','uid','active','revision','issuedAt','expiresAt','permissions','exportable']);
  N(p.schemaVersion==='core-dev-admin-v1'&&p.projectId===project&&p.environment==='DEV'&&p.uid===uid&&p.exportable===false&&p.permissions==='FUNCTIONAL_ALL'&&C.rev(p.revision)&&typeof p.active==='boolean','AUTH_BINDING_INVALID');
  const live=p.active&&C.ms(p.issuedAt)<=now&&now<C.ms(p.expiresAt);
  N(C.ms(p.issuedAt)<C.ms(p.expiresAt),'AUTH_BINDING_INVALID');
  if(!live){N(!required,'ACCESS_REVOKED');return null;}return p;
 }
 function identify(get,uid,now){
  const p=profile(get,uid,now,true),control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  N(control.mode==='CANONICAL'&&control.activeWriterVersion==='M13','ACCESS_REVOKED');
  const binding=get('memberAuthBindings/'+uid);f4MemberModel_(true).validate('memberAuthBindings',binding);
  N(binding.uid===uid&&binding.active&&binding.domainVersion==='m11'&&binding.sourceRevision===binding.revision,'AUTH_BINDING_INVALID');
  const actor=f4MemberAuthz_().load(get,binding.idPessoa,control),person=actor.d['memberIdentities/'+binding.idPessoa];
  N(K.digest(get('portalUsers/'+uid))===K.digest(f4MemberRepository_().bindingView(binding,person)),'AUTH_BINDING_INVALID');
  const subject=K.subject(get('memberAuthzSubjects/'+binding.idPessoa)),state=get('memberCurrentStates/'+binding.idPessoa);
  N(state?.idPessoa===binding.idPessoa&&state.sourceRevision===actor.h.revision,'AUTH_BINDING_INVALID');
  return {profile:p,control,binding,actor,person,subject,state,derived:actor.M.derive(actor.d,binding.idPessoa,actor.h.revision,now)};
 }
 function expected(a){return {authorityEpoch:a.control.epoch,policyEpoch:a.control.policyEpoch,readAuthzEpoch:a.control.readAuthzEpoch,subjectEpoch:a.subject.authzEpoch,bindingVersion:a.binding.bindingVersion,personRevision:a.actor.h.revision,authorizationRevision:a.profile.revision};}
 function authorize(get,q,now){
  N(q.kind==='DEV_ADMIN','AUTH_BINDING_INVALID');
  f4ActivitiesAuthzDomain_().contracts().request(q);
  const a=identify(get,q.uid,now),e=expected(a);
  N(q.sourceId===q.uid&&K.digest(q.expected)===K.digest(e)&&q.target.personId===a.binding.idPessoa,'AUTH_BINDING_INVALID');
  const end=Math.min(C.ms(q.tokenExpiresAt),C.ms(q.admissionExpiresAt),C.ms(a.profile.expiresAt));N(now<end,'ACCESS_REVOKED');
  const proof={schemaVersion:'act-authz-proof-v13',kind:'DEV_ADMIN',uid:q.uid,idPessoa:a.binding.idPessoa,capability:q.capability,...e,stateRevision:a.state.sourceRevision,targetsDigest:K.digest(q.target),evidenceRevisions:[],projectId:project,profilePath:path(q.uid),profileRevision:a.profile.revision,issuedAt:F.Timestamp.fromMillis(now),expiresAt:F.Timestamp.fromMillis(end)};
  return {...a,proof,request:q,target:a.actor};
 }
 function recheck(get,q,proof,now){
  N(proof?.kind==='DEV_ADMIN'&&C.ms(proof.issuedAt)<=now&&now<C.ms(proof.expiresAt),'ACCESS_REVOKED');
  const next=authorize(get,q,now).proof,stable=p=>Object.fromEntries(Object.entries(p).filter(([k])=>!['issuedAt','expiresAt'].includes(k)));
  N(K.digest(stable(next))===K.digest(stable(proof))&&C.ms(next.expiresAt)>=C.ms(proof.expiresAt),'ACCESS_REVOKED');return next;
 }
 return {profile,identify,expected,authorize,recheck,path};
}

// Named technical grants are independent of FUNCTIONAL_ALL and institutional
// roles. Administrative tooling owns this document; browsers cannot issue it.
function f4DevAdministrativeAccess_(){
 const C=f4Core_(),K=f4MemberAuthzContracts_(),N=K.need;
 const path=uid=>'coreDevAdministrativeGrants/'+uid;
 const fields={PEOPLE_DIRECTORY_READ:['idPessoa','displayLabel','state','categories','functions','relations','history'],PEOPLE_CADASTRAL_READ:['displayName','preferredName','rga','contactEmail','phone','course','academicReference','accountBindingStatus','profileCompleteness','cpfMasked','cpfReveal','birthDate','naturalness','sex','individualAuthorizations'],MEMBERS_PROFILE_CORRECT:['displayName','cpf','rga','birthDate','countryCode','courseId'],INSTITUTIONAL_DIRECTORY_READ:['summary','fields','provenance','issues','canonical'],INSTITUTIONAL_GOVERNANCE_DRAFT:['draft'],MEMBERS_INGRESS_EXECUTE:['preRegister']};
 function source(get,identity,now,cap){
  // Check the server destination BEFORE reading any copied DEV grant in PROD.
  if(f4ExecutionEnvironment_().production||!f4DevBoundary_().permit({environment:'DEV',projectId:'geapa-convergencia-dev',database:'(default)'}))return null;
  const g=get(path(identity.uid));if(!g)return null;
  C.exact(g,['schemaVersion','id','uid','personId','bindingVersion','subjectEpoch','projectId','environment','exportable','active','revision','issuedAt','expiresAt','approvalRef','capabilities','fieldMasks','syntheticPersonIds','sections',...(Object.hasOwn(g,'admissionApprovalIds')?['admissionApprovalIds']:[]),...(Object.hasOwn(g,'invitationWindow')?['invitationWindow']:[]),...(Object.hasOwn(g,'effectivationWindow')?['effectivationWindow']:[]),...(Object.hasOwn(g,'preregistrationWindow')?['preregistrationWindow']:[]),...(Object.hasOwn(g,'admissionTestWindow')?['admissionTestWindow']:[])]);
  if(g.admissionTestWindow){const w=g.admissionTestWindow;C.exact(w,['enrollmentId','personId','registration','membershipType','approvedOn','reason','issuedAt','expiresAt']);const r=f4MemberEnrollmentContract_().quick(w.registration);N(C.op(w.enrollmentId)&&C.id(w.personId)&&r.email.endsWith('@example.invalid')&&/^999/.test(r.rga)&&C.hash(r)===C.hash(w.registration)&&w.membershipType==='MEMBRO_INGRESSANTE'&&/^TESTE_DEV: .{10,200}$/.test(w.reason)&&C.ms(w.issuedAt)<C.ms(w.expiresAt)&&C.ms(w.expiresAt)-C.ms(w.issuedAt)<=3600000&&C.ms(w.expiresAt)<=C.ms(g.expiresAt),'AUTHORIZATION_DENIED');C.civilStart(w.approvedOn);}
  if(g.preregistrationWindow){const w=g.preregistrationWindow;C.exact(w,['personId','registration','issuedAt','expiresAt']);const r=f4MemberEnrollmentContract_().quick(w.registration);N(C.id(w.personId)&&r.email.endsWith('@example.invalid')&&/^999/.test(r.rga)&&C.hash(r)===C.hash(w.registration)&&C.ms(w.issuedAt)<C.ms(w.expiresAt)&&C.ms(w.expiresAt)-C.ms(w.issuedAt)<=2*3600000&&C.ms(w.expiresAt)<=C.ms(g.expiresAt),'AUTHORIZATION_DENIED');}
  if(g.invitationWindow){const w=g.invitationWindow;C.exact(w,['enrollmentId','issuedAt','expiresAt']);N(C.op(w.enrollmentId)&&C.ms(w.issuedAt)<C.ms(w.expiresAt)&&C.ms(w.expiresAt)-C.ms(w.issuedAt)<=2*3600000&&C.ms(w.expiresAt)<=C.ms(g.expiresAt),'AUTHORIZATION_DENIED');}
  if(g.effectivationWindow){const w=g.effectivationWindow;C.exact(w,['enrollmentId','personId','recognizedOn','reference','issuedAt','expiresAt']);N(C.op(w.enrollmentId)&&C.id(w.personId)&&/^\d{4}-\d{2}-\d{2}$/.test(w.recognizedOn)&&/^TESTE_[A-Z0-9_]{1,120}$/.test(w.reference)&&C.ms(w.issuedAt)<C.ms(w.expiresAt)&&C.ms(w.expiresAt)-C.ms(w.issuedAt)<=2*3600000&&C.ms(w.expiresAt)<=C.ms(g.expiresAt),'AUTHORIZATION_DENIED');}
  if(g.admissionApprovalIds)N(Array.isArray(g.admissionApprovalIds)&&g.admissionApprovalIds.length<=10&&g.admissionApprovalIds.every(C.id)&&new Set(g.admissionApprovalIds).size===g.admissionApprovalIds.length,'AUTHORIZATION_DENIED');
  N(g.schemaVersion==='core-dev-administrative-grant-v1'&&g.id===identity.uid&&g.uid===identity.uid&&g.projectId==='geapa-convergencia-dev'&&g.environment==='DEV'&&g.exportable===false&&typeof g.active==='boolean'&&C.rev(g.revision)&&g.revision>0&&C.id(g.personId)&&C.id(g.approvalRef),'AUTHORIZATION_DENIED');
  N(Array.isArray(g.capabilities)&&g.capabilities.length>0&&new Set(g.capabilities).size===g.capabilities.length&&g.capabilities.every(c=>Object.hasOwn(fields,c)),'AUTHORIZATION_DENIED');
  C.exact(g.fieldMasks,g.capabilities);for(const c of g.capabilities)N(Array.isArray(g.fieldMasks[c])&&g.fieldMasks[c].length>0&&new Set(g.fieldMasks[c]).size===g.fieldMasks[c].length&&g.fieldMasks[c].every(f=>fields[c].includes(f)),'AUTHORIZATION_DENIED');
  for(const [xs,valid,max]of [[g.syntheticPersonIds,C.id,100],[g.sections,s=>['identity','parameters','norms','governance'].includes(s),4]])N(Array.isArray(xs)&&xs.length<=max&&new Set(xs).size===xs.length&&xs.every(valid),'AUTHORIZATION_DENIED');
  const start=C.ms(g.issuedAt),end=C.ms(g.expiresAt);N(start<end&&end-start<=30*86400000,'AUTHORIZATION_DENIED');
  if(!g.active||now<start||now>=end||!g.capabilities.includes(cap))return null;
  N(now<identity.expiresAt,'ACCESS_REVOKED');
  const actor=f4MemberAuthz_().identify(get,identity.uid,now);
  N(actor.binding.idPessoa===g.personId&&actor.binding.bindingVersion===g.bindingVersion&&actor.subject.authzEpoch===g.subjectEpoch,'ACCESS_REVOKED');
  return {actor,source:g,policies:[g],mask:g.fieldMasks[cap],technical:true,validUntil:Math.min(end,identity.expiresAt,now+60000,C.ms(actor.state.validUntil),C.ms(actor.derived.state.validUntil))};
 }
 function institutional(get,identity,now,cap,resource){const a=source(get,identity,now,cap);if(!a)return null;
  N(cap==='INSTITUTIONAL_DIRECTORY_READ'?a.source.sections.some(s=>resource==='institutionalDirectory/'+s):cap==='INSTITUTIONAL_GOVERNANCE_DRAFT'&&resource==='institutionalGovernanceDrafts/current','AUTHORIZATION_DENIED');return a;
 }
 function correction(get,identity,now,target){const a=source(get,identity,now,'MEMBERS_PROFILE_CORRECT');N(a&&a.source.syntheticPersonIds.includes(target.personId),'AUTHORIZATION_DENIED');
  N(target.scopeKey==='ADMINISTRACAO'&&target.purpose==='PROFILE_CORRECTION'&&target.effect==='PROFILE_CORRECTION'&&target.fieldMask.every(f=>a.mask.includes(f)),'AUTHORIZATION_DENIED');
  f4MemberOperationalScope_(get,{capability:'MEMBERS_PROFILE_CORRECT',target},{ownPerson:false,allowedPersons:a.source.syntheticPersonIds,allowedTargetScopes:['ADMINISTRACAO'],allowedBoards:[],allowedRoles:[],allowedResources:[],commandScopes:['PROFILE_CORRECTION']},a.actor.binding.idPessoa);return a;
 }
 function command(get,identity,now,cap,target,r){
  if(cap==='MEMBERS_PROFILE_CORRECT')return correction(get,identity,now,target);
  if(cap==='MEMBERS_INGRESS_EXECUTE'&&r?.commandType==='members.ingress.execute'&&r.payload.operation==='RECORD_EFFECTIVATION'){
   const a=source(get,identity,now,cap),w=a?.source.effectivationWindow;
   N(w&&now>=C.ms(w.issuedAt)&&now<C.ms(w.expiresAt)&&target.personId===w.personId&&a.source.syntheticPersonIds.includes(w.personId),'AUTHORIZATION_DENIED');
   const e=f4MemberEnrollmentContract_().validate(get('memberEnrollments/'+w.enrollmentId)),approval=get('memberAdmissionApprovals/'+e.approvalId),person=get('memberIdentities/'+e.personId),facts=f4MemberActContent_().act(get,r,now).facts;
   N(e.status==='COMPLETED'&&e.personId===w.personId&&e.createdBy===identity.uid&&a.source.admissionApprovalIds?.includes(e.approvalId)&&approval?.active&&approval.synthetic===true&&approval.devTechnicalOwnerUid===identity.uid&&approval.devPersonId===w.personId&&person?.origin==='DEV_ADMIN_SYNTHETIC_V1'&&C.hash(approval.devRegistration)===C.hash(e.registration),'AUTHORIZATION_DENIED');
   N(facts.schemaVersion==='member-effectivation-v1'&&facts.personId===w.personId&&facts.recognizedOn===w.recognizedOn&&facts.reference===w.reference&&r.payload.startDate===w.recognizedOn&&target.effectiveDate===w.recognizedOn&&target.purpose==='ADMINISTRATIVE_INGRESS'&&target.effect==='EFETIVACAO'&&target.fieldMask.length===0,'AUTHORIZATION_DENIED');
   f4MemberOperationalScope_(get,{kind:'DEV_TECHNICAL',capability:cap,target},{ownPerson:false,allowedPersons:[w.personId],allowedTargetScopes:['ADMINISTRACAO'],allowedBoards:[],allowedRoles:[],allowedResources:[],commandScopes:['ADMINISTRATIVE_INGRESS']},a.actor.binding.idPessoa,r,now);return a;
  }
  if(cap==='MEMBERS_INGRESS_EXECUTE'&&r?.commandType==='members.ingress.execute'&&r.payload.operation==='MANAGE_INVITATION'){
   const a=source(get,identity,now,cap),e=f4MemberEnrollmentContract_().validate(get('memberEnrollments/'+r.payload.enrollmentId));
   N(a&&e.personId===target.personId&&(r.payload.action==='SEND'&&invitationAllowed(get,a,e,now)&&r.decisionRef===(e.approval?.reference||null)||r.payload.action==='CONFIRM_ADMISSION'&&decisionAllowed(get,a,e,now,r.payload)&&r.decisionRef==='DEC_'+r.operationId),'AUTHORIZATION_DENIED');
   N(target.purpose==='ADMINISTRATIVE_INGRESS'&&target.effect==='INVITATION'&&target.fieldMask.length===0,'AUTHORIZATION_DENIED');
   f4MemberOperationalScope_(get,{kind:'DEV_TECHNICAL',capability:cap,target},{ownPerson:false,allowedPersons:[e.personId],allowedTargetScopes:['ADMINISTRACAO'],allowedBoards:[],allowedRoles:[],allowedResources:[],commandScopes:['ADMINISTRATIVE_INGRESS']},a.actor.binding.idPessoa,r,now);return a;
  }
  N(cap==='MEMBERS_INGRESS_EXECUTE'&&r?.commandType==='members.ingress.execute'&&r.payload.operation==='PRE_REGISTER','AUTHORIZATION_DENIED');
  const a=source(get,identity,now,cap);N(a&&a.mask.includes('preRegister')&&a.source.syntheticPersonIds.includes(target.personId),'AUTHORIZATION_DENIED');
  if(r.payload.approvalRef===null){N(r.decisionRef===null&&Object.keys(r.payload.profile).length===0&&draftAllowed(get,a,r.payload.registration,target.personId,now),'AUTHORIZATION_DENIED');}
  else {N(a.source.admissionApprovalIds?.includes(r.payload.approvalRef),'AUTHORIZATION_DENIED');
  const approval=f4MemberPreRegistration_().approval(get,r.payload.approvalRef,r.payload.registration,now);
  N(approval.devTechnicalOwnerUid===identity.uid&&approval.synthetic===true&&approval.devPersonId===target.personId&&C.hash(approval.devRegistration)===C.hash(r.payload.registration)&&Object.keys(r.payload.profile).length===0,'AUTHORIZATION_DENIED');}
  N(target.purpose==='ADMINISTRATIVE_INGRESS'&&target.effect==='PRE_REGISTRATION'&&target.fieldMask.length===0,'AUTHORIZATION_DENIED');
  f4MemberOperationalScope_(get,{kind:'DEV_TECHNICAL',capability:cap,target},{ownPerson:false,allowedPersons:a.source.syntheticPersonIds,allowedTargetScopes:['ADMINISTRACAO'],allowedBoards:[],allowedRoles:[],allowedResources:[],commandScopes:['ADMINISTRATIVE_INGRESS']},a.actor.binding.idPessoa,r,now);return a;
 }
 function draftAllowed(get,a,registration,personId,now){
  const w=a?.source.preregistrationWindow,person=get('memberIdentities/'+personId);
  return !!w&&w.personId===personId&&a.source.syntheticPersonIds.includes(personId)&&now>=C.ms(w.issuedAt)&&now<C.ms(w.expiresAt)&&C.hash(w.registration)===C.hash(registration)&&person?.origin==='DEV_ADMIN_SYNTHETIC_V1'&&person.active===true&&person.technicalAccount===false;
 }
 function governanceInput(auth,input,old){if(!auth.technical)return;
  N(!input.action&&!input.minutes&&!input.documentaryEvidence&&!input.attachments?.length&&input.sourceRecordId===null&&input.references?.length===0&&input.documentaryState==='DRAFT'&&(!old||old.devTechnicalOwnerUid===auth.source.uid&&old.documentaryState==='DRAFT'&&!old.kind),'AUTHORIZATION_DENIED');
 }
 // A stale browser journal may refer to a completed pre-migration command.
 // Read only its canonical terminal state; never claim it or change executor.
 function terminalRegistration(get,identity,now,key){
  const a=source(get,identity,now,'MEMBERS_INGRESS_EXECUTE');N(a&&a.mask.includes('preRegister'),'AUTHORIZATION_DENIED');
  f4SharedCommandCatalog_().selector(key);N(key.commandType==='members.ingress.execute','AUTHORIZATION_DENIED');
  const result=f4MemberLedgerM13_().recover(get,key,identity.uid,now);
  N(result&&['COMPLETED','FAILED'].includes(result.state),'RECONCILIATION_REQUIRED');
  return {operationId:key.operationId,receipt:{state:result.state,code:result.code}};
 }
 // Recover the exact already committed synthetic registration before a new
 // preparation. This grants no invitation, candidate or activation authority.
 function registrationStatus(get,identity,now,input){
  const a=source(get,identity,now,'MEMBERS_INGRESS_EXECUTE');if(!a)return null;
  C.exact(input,['operationId','route','payload']);N(C.op(input.operationId)&&input.route==='/admin/ingressos-membros/cadastrar','COMMAND_PAYLOAD_INVALID');
  const p=input.payload,selected=Object.hasOwn(p,'categoriaIngresso')||Object.hasOwn(p,'referenciaAprovacao');C.exact(p,['nomeCompleto','emailPrincipal','rga','telefone',...(selected?['categoriaIngresso','referenciaAprovacao']:[]),...(Object.hasOwn(p,'dadosComplementares')?['dadosComplementares']:[])]);
  const registration=f4MemberEnrollmentContract_().quick({fullName:p.nomeCompleto,email:p.emailPrincipal,rga:p.rga,phone:p.telefone});
  if(!selected&&a.source.preregistrationWindow){
   const person=a.source.preregistrationWindow.personId;N(a.mask.includes('preRegister')&&Object.keys(p.dadosComplementares||{}).length===0&&draftAllowed(get,a,registration,person,now),'AUTHORIZATION_DENIED');
   const resolved=f4MemberRegistrationIdentity_().resolve(get,{email:registration.email,rga:registration.rga});N(resolved.personId===person,'AUTHORIZATION_DENIED');
   const index=get('memberEnrollmentIndexes/'+person);if(!index?.activeEnrollmentId)return null;
   const e=f4MemberEnrollmentContract_().validate(get('memberEnrollments/'+index.activeEnrollmentId)),r=get('commandRequests/'+index.activeEnrollmentId);
   N(e.personId===person&&e.draft===true&&e.approval===null&&e.createdBy===identity.uid&&C.hash(e.registration)===C.hash(registration)&&r?.ownerUid===identity.uid&&r.payload?.approvalRef===null&&r.payload?.operation==='PRE_REGISTER','OPERATION_CONFLICT');
   const result=f4MemberLedgerM13_().recover(get,{operationId:r.operationId,commandType:r.commandType,digest:r.digest},identity.uid,now);N(result?.state==='COMPLETED','RECONCILIATION_REQUIRED');return {operationId:r.operationId,receipt:{state:result.state,code:result.code}};
  }
  const approval=f4MemberPreRegistration_().locate(get,registration,p.referenciaAprovacao,now);
  if(selected)N(approval.reference===p.referenciaAprovacao&&approval.membershipType===p.categoriaIngresso,'ADMISSION_APPROVAL_REQUIRED');
  N(a.mask.includes('preRegister')&&a.source.admissionApprovalIds?.includes(approval.id)&&approval.synthetic===true&&approval.devTechnicalOwnerUid===identity.uid&&a.source.syntheticPersonIds.includes(approval.devPersonId)&&C.hash(approval.devRegistration)===C.hash(registration)&&Object.keys(p.dadosComplementares||{}).length===0,'AUTHORIZATION_DENIED');
  const resolved=f4MemberRegistrationIdentity_().resolve(get,{email:registration.email,rga:registration.rga});
  N(resolved.personId===approval.devPersonId,'AUTHORIZATION_DENIED');
  const index=get('memberEnrollmentIndexes/'+resolved.personId);if(!index?.activeEnrollmentId)return null;
  N(index.schemaVersion==='member-enrollment-index-v1'&&index.personId===resolved.personId&&C.op(index.activeEnrollmentId),'RECONCILIATION_REQUIRED');
  const enrollment=f4MemberEnrollmentContract_().validate(get('memberEnrollments/'+index.activeEnrollmentId)),r=get('commandRequests/'+index.activeEnrollmentId);
  N(enrollment.personId===resolved.personId&&C.hash(enrollment.registration)===C.hash(registration)&&enrollment.approval.reference===approval.reference&&enrollment.approval.membershipType===approval.membershipType,'OPERATION_CONFLICT');
  N(r?.ownerUid===identity.uid&&r.commandType==='members.ingress.execute'&&r.target.personId===resolved.personId&&r.payload.operation==='PRE_REGISTER'&&r.payload.approvalRef===approval.id&&C.hash(r.payload.registration)===C.hash(registration)&&Object.keys(r.payload.profile).length===0,'OPERATION_CONFLICT');
  const result=f4MemberLedgerM13_().recover(get,{operationId:r.operationId,commandType:r.commandType,digest:r.digest},identity.uid,now);
  N(result?.state==='COMPLETED','RECONCILIATION_REQUIRED');
  return {operationId:r.operationId,receipt:{state:result.state,code:result.code}};
 }
 function invitationAllowed(get,a,e,now){
  if(cycleAllowed(get,a,e,now))return true;
  const w=a?.source.invitationWindow;if(!w||w.enrollmentId!==e.id||now<C.ms(w.issuedAt)||now>=C.ms(w.expiresAt)||!a.source.syntheticPersonIds.includes(e.personId)||e.createdBy!==a.source.uid||!a.source.admissionApprovalIds?.includes(e.approvalId))return false;
  const approval=f4MemberPreRegistration_().approval(get,e.approvalId,e.registration,now),person=get('memberIdentities/'+e.personId),notifications=get('memberOperationalConfig/notifications');
  return approval.synthetic===true&&approval.devTechnicalOwnerUid===a.source.uid&&approval.devPersonId===e.personId&&person?.origin==='DEV_ADMIN_SYNTHETIC_V1'&&C.hash(approval.devRegistration)===C.hash(e.registration)&&notifications?.enabled===true&&notifications.mode==='DRY_RUN'&&notifications.projectId==='geapa-convergencia-dev'&&notifications.environment==='DEV';
 }
 function cycleAllowed(get,a,e,now){
  const w=a?.source.admissionTestWindow;if(!w||e.id!==w.enrollmentId||e.personId!==w.personId||e.createdBy!==a.source.uid||e.draft!==true||!a.source.syntheticPersonIds.includes(w.personId)||now<C.ms(w.issuedAt)||now>=C.ms(w.expiresAt)||C.hash(w.registration)!==C.hash(e.registration))return false;
  const p=get('memberIdentities/'+e.personId),index=get('memberEnrollmentIndexes/'+e.personId),n=get('memberOperationalConfig/notifications');
  return p?.origin==='DEV_ADMIN_SYNTHETIC_V1'&&p.active===true&&p.technicalAccount===false&&index?.activeEnrollmentId===e.id&&n?.enabled===true&&n.mode==='DRY_RUN'&&n.projectId==='geapa-convergencia-dev'&&n.environment==='DEV';
 }
 function decisionAllowed(get,a,e,now,p){
  if(!cycleAllowed(get,a,e,now)||e.approval!==null||!['PRE_REGISTERED','INVITED','ACCEPTED'].includes(e.status))return false;
  const w=a.source.admissionTestWindow;return !p||p.confirmed===true&&p.membershipType===w.membershipType&&p.approvedOn===w.approvedOn&&p.reason===w.reason;
 }
 return {draftAllowed,source,institutional,correction,command,governanceInput,terminalRegistration,registrationStatus,invitationAllowed,cycleAllowed,decisionAllowed,path,fields};
}
