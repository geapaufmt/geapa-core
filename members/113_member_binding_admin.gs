// Administrative account association. No grants, Auth users or contact edits.
// The host supplies a verified Google account; the browser supplies no UID.
function f4MemberBindingAdmin_({config,identity,clock=Date.now}){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),T=F.Timestamp.fromMillis,A=f4MemberAuthz_(),K=f4MemberCommandCatalog_(),db=F.connect(config),cap='MEMBERS_BINDING_MANAGE';
 const resources=uid=>['memberAuthBindings/'+uid,'portalUsers/'+uid,'portalAccessStatus/'+uid];
 function access(get,personId,operationId,uid){
  const now=clock(),c=get('memberBindingAdminControl/current');
  N(c?.schemaVersion==='member-binding-admin-control-v1'&&c.enabled===true&&c.projectId===config.projectId&&C.rev(c.revision)&&c.revision>0&&Array.isArray(c.grantIds)&&c.grantIds.length<=16&&c.grantIds.every(C.id),'ACCESS_REVOKED');
  N(C.id(personId)&&now<identity.expiresAt,'ACCESS_REVOKED');const a=A.identify(get,identity.uid,now);
  N(get('memberIdentities/'+personId)&&get('memberAggregateHeads/'+personId),'RESOURCE_NOT_FOUND');
  for(const id of c.grantIds){const g=get('memberExplicitGrants/'+id);if(!g||g.uid!==identity.uid||!g.capabilities?.includes(cap)||!(g.targets?.allowedPersons?.includes(personId)||g.targets?.commandScopes?.includes('ACCOUNT_BINDING_CURRENT_MEMBERS'))||!g.actorScopes?.includes('ADMINISTRACAO'))continue;
   const q={schemaVersion:'member-authz-request-v13',uid:identity.uid,kind:'EXPLICIT',sourceId:id,functionId:null,actorScope:'ADMINISTRACAO',capability:cap,expected:{authorityEpoch:a.control.epoch,policyEpoch:a.control.policyEpoch,readAuthzEpoch:a.control.readAuthzEpoch,subjectEpoch:a.subject.authzEpoch,bindingVersion:a.binding.bindingVersion,personRevision:a.actor.h.revision,authorizationRevision:g.revision},tokenExpiresAt:T(identity.expiresAt),admissionExpiresAt:T(Math.min(now+300000,identity.expiresAt)),target:{personId,scopeKey:'ADMINISTRACAO',boardId:null,roleKey:null,resources:uid?resources(uid):['memberIdentities/'+personId],caseId:operationId||'ACCOUNT_LOOKUP',purpose:'ACCOUNT_BINDING',fieldMask:[],linkId:null,effect:null,effectiveDate:null},evidenceRefs:[]};
   const auth=A.authorize(get,q,now);return {q,auth,control:c};
  }
  // PERM-18: Institutional DIRETOR_ADMINISTRATIVO account binding (non-delegable).
  // Preserves nominal v13 grants above until validated migration.
  // Adjusting the director's OWN account strictly requires another authorized executor
  // plus recorded Presidency participation (presidentialCoSignRef).
  if(c.institutionalAdminRoleEnabled===true){
   N(a.binding.idPessoa!==personId,'SELF_GRANT_FORBIDDEN');
   const adminFn=a.derived.currentDirectors.find(f=>f.roleKey==='DIRETOR_ADMINISTRATIVO'&&f.group==='DIRETORIA'&&f.scopeKey==='ADMINISTRACAO');
   N(adminFn,'AUTHORIZATION_DENIED');
   const targetHead=get('memberAggregateHeads/'+personId);
   let targetIsAdminDir=false;
   if(Array.isArray(targetHead?.paths)){
    for(const fp of targetHead.paths){
     if(!fp.startsWith('memberFunctions/'))continue;
     const fn=get(fp);
     if(!fn||fn.cancelled===true||fn.endDateReal)continue;
     const role=fn.idCargo&&get('memberRoleCatalog/'+fn.idCargo);
     if(role?.roleKey==='DIRETOR_ADMINISTRATIVO'&&role.group==='DIRETORIA')targetIsAdminDir=true;
    }
   }
   if(targetIsAdminDir){
    const coSign=get('memberBindingPresidentialCoSigns/'+personId);
    N(coSign&&coSign.active===true&&C.id(coSign.presidentialPersonId)&&coSign.presidentialPersonId!==personId&&coSign.presidentialPersonId!==a.binding.idPessoa&&now<C.ms(coSign.expiresAt),'PRESIDENT_REQUIRED');
   }
   if(Array.isArray(c.policyIds)&&c.policyIds.length<=16&&c.policyIds.every(C.id)){
    for(const id of c.policyIds){
     const p=get('memberAuthzPolicies/'+id);
     if(!p||p.active!==true||p.proofKind!=='ROLE'||!p.capabilities?.includes(cap)||p.actorSelector?.kind!=='ROLE'||p.actorSelector.roleKey!=='DIRETOR_ADMINISTRATIVO'||p.actorSelector.group!=='DIRETORIA'||p.actorSelector.actorScope!=='ADMINISTRACAO')continue;
     const q={schemaVersion:'member-authz-request-v13',uid:identity.uid,kind:'ROLE',sourceId:id,functionId:adminFn.idVigencia,actorScope:'ADMINISTRACAO',capability:cap,expected:{authorityEpoch:a.control.epoch,policyEpoch:a.control.policyEpoch,readAuthzEpoch:a.control.readAuthzEpoch,subjectEpoch:a.subject.authzEpoch,bindingVersion:a.binding.bindingVersion,personRevision:a.actor.h.revision,authorizationRevision:p.revision},tokenExpiresAt:T(identity.expiresAt),admissionExpiresAt:T(Math.min(now+300000,identity.expiresAt)),target:{personId,scopeKey:'ADMINISTRACAO',boardId:null,roleKey:null,resources:uid?resources(uid):['memberIdentities/'+personId],caseId:operationId||'ACCOUNT_LOOKUP',purpose:'ACCOUNT_BINDING',fieldMask:[],linkId:null,effect:null,effectiveDate:null},evidenceRefs:[]};
     const auth=A.authorize(get,q,now);return {q,auth,control:c,institutionalRole:true,executorRoleKey:'DIRETOR_ADMINISTRATIVO'};
    }
   }
   N(false,'ACCESS_REVOKED');
  }
  N(false,'ACCESS_REVOKED');
 }
 function bindings(personId){return db.query({collection:'memberAuthBindings',filters:[{field:'idPessoa',op:'EQUAL',value:personId}],order:[{field:'__name__',direction:'ASCENDING'}],limit:2}).map(v=>v.data);}
 function eligible(get,personId){const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS')),l=A.load(get,personId,control),p=l.d['memberIdentities/'+personId],state=l.M.derive(l.d,personId,l.h.revision,clock()).state;N(p.active&&!p.technicalAccount&&!state.blocked&&['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE','EGRESSO'].includes(state.state),'MEMBER_NOT_ELIGIBLE');return l;}
 function context(personId){return db.transaction(tx=>{const get=p=>tx.get(p).data();access(get,personId);const l=eligible(get,personId),state=l.M.derive(l.d,personId,l.h.revision,clock()).state;const rows=bindings(personId);N(rows.length<=1,'BINDING_CONFLICT');const hasCpfOrRga=l.M.rows(l.d,'memberIdentifiers').some(v=>v.active&&['CPF','RGA'].includes(v.kind));return {canManage:true,state:rows.length?(rows[0].active?'ASSOCIATED':'REVOKED'):'UNASSOCIATED',uid:rows[0]?.uid||null,memberState:state.state,egressoRecoveryAvailable:state.state==='EGRESSO'&&!hasCpfOrRga};});}
 function check(get,v){
  N(v?.ownerUid===identity.uid&&v.projectId===config.projectId,'ACCESS_REVOKED');access(get,v.personId,v.operationId,v.account.uid);
  N(clock()<C.ms(v.expiresAt),'BINDING_VERIFICATION_EXPIRED');const l=eligible(get,v.personId);N(l.h.revision===v.personRevision,'REVISION_CONFLICT');
  N(!get('memberEnrollmentIndexes/'+v.personId)?.activeEnrollmentId,'BINDING_CONFLICT');
  N(!get('memberAuthBindings/'+v.account.uid)&&bindings(v.personId).length===0,'BINDING_CONFLICT');
  return v;
 }
 function foldSignal(v){return String(v||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/\s+/g,' ').trim();}
 function issueRecoveryChallenge(tx,input,account){
  C.exact(input,['challengeId','personId','reference','signals','salt','nonceHash']);
  C.exact(input.signals,['displayName','secondaryType','secondaryValue']);
  N(C.id(input.challengeId)&&C.id(input.personId)&&C.id(input.reference),'COMMAND_PAYLOAD_INVALID');
  N(typeof input.salt==='string'&&/^[a-f0-9]{16,64}$/.test(input.salt)&&typeof input.nonceHash==='string'&&/^[a-f0-9]{64}$/.test(input.nonceHash),'COMMAND_PAYLOAD_INVALID');
  N(!['ID_PESSOA','INSTITUTIONAL_CODE'].includes(input.signals.secondaryType),'BINDING_EVIDENCE_REQUIRED');
  N(['CANONICAL_EMAIL','CONTACT_EMAIL','INGRESS_ACADEMIC'].includes(input.signals.secondaryType)&&typeof input.signals.displayName==='string'&&typeof input.signals.secondaryValue==='string'&&input.signals.secondaryValue.trim().length>0&&input.signals.secondaryValue.length<=160,'BINDING_EVIDENCE_REQUIRED');
  const get=p=>tx.get(p).data(),now=clock(),cPath='memberBindingChallenges/'+input.challengeId;
  access(get,input.personId);
  const l=eligible(get,input.personId),state=l.M.derive(l.d,input.personId,l.h.revision,now).state;
  N(state.state==='EGRESSO','MEMBER_NOT_ELIGIBLE');
  N(!l.M.rows(l.d,'memberIdentifiers').some(v=>v.active&&['CPF','RGA'].includes(v.kind)),'BINDING_CONFLICT');
  N(!get('memberEnrollmentIndexes/'+input.personId)?.activeEnrollmentId,'BINDING_CONFLICT');
  N(!get('memberAuthBindings/'+account.uid)&&bindings(input.personId).length===0,'BINDING_CONFLICT');
  N(!get(cPath),'OPERATION_CONFLICT');
  const pIdentity=l.d['memberIdentities/'+input.personId];
  N(pIdentity&&foldSignal(pIdentity.displayName)&&foldSignal(input.signals.displayName)===foldSignal(pIdentity.displayName),'BINDING_EVIDENCE_REQUIRED');
  const secVal=input.signals.secondaryValue;
  if(input.signals.secondaryType==='CANONICAL_EMAIL'){
   const ok=l.M.rows(l.d,'memberIdentifiers').some(v=>v.active&&v.kind==='EMAIL'&&foldSignal(v.value)===foldSignal(secVal));
   N(ok,'BINDING_EVIDENCE_REQUIRED');
  }else if(input.signals.secondaryType==='CONTACT_EMAIL'){
   const priv=get('memberPrivateProfiles/'+input.personId);
   N(priv?.contactEmail&&foldSignal(priv.contactEmail)===foldSignal(secVal),'BINDING_EVIDENCE_REQUIRED');
  }else{
   const priv=get('memberPrivateProfiles/'+input.personId),links=l.M.rows(l.d,'memberLinks');
   const matchesLink=links.some(lk=>secVal===(lk.startDate+'|'+(priv?.courseId||'')));
   const matchesSem=!!(priv?.entrySemester&&priv?.courseId&&secVal===(priv.entrySemester+'|'+priv.courseId));
   N(matchesLink||matchesSem,'BINDING_EVIDENCE_REQUIRED');
  }
  const expiresAt=now+86400000;
  const doc={schemaVersion:'member-binding-challenge-v1',id:input.challengeId,ownerUid:identity.uid,projectId:config.projectId,personId:input.personId,personRevision:l.h.revision,targetUid:account.uid,targetEmail:account.email,secondaryType:input.signals.secondaryType,reference:input.reference,salt:input.salt,nonceHash:input.nonceHash,used:false,usedAt:null,usedOperationId:null,createdAt:T(now),expiresAt:T(expiresAt)};
  tx.set(cPath,doc);
  return {challengeId:doc.id,personId:doc.personId,email:doc.targetEmail,secondaryType:doc.secondaryType,reference:doc.reference,expiresAt};
 }
 function verify(tx,input,account){
  C.exact(input,['operationId','personId','evidence']);
  N(C.op(input.operationId),'BINDING_EVIDENCE_REQUIRED');
  const get=p=>tx.get(p).data(),now=clock(),op=input.operationId,path='memberBindingVerifications/'+op;
  access(get,input.personId);const l=eligible(get,input.personId);
  const prior=get(path);
  let evidence;
  if(input.evidence?.kind==='EGRESSO_VERIFIED_RECOVERY'){
   C.exact(input.evidence,['kind','challengeId','nonceHash','reference','identityConfirmed']);
   N(C.id(input.evidence.challengeId)&&typeof input.evidence.nonceHash==='string'&&/^[a-f0-9]{64}$/.test(input.evidence.nonceHash)&&C.id(input.evidence.reference)&&input.evidence.identityConfirmed===true,'BINDING_CHALLENGE_INVALID');
   const state=l.M.derive(l.d,input.personId,l.h.revision,now).state;
   N(state.state==='EGRESSO','MEMBER_NOT_ELIGIBLE');
   N(!l.M.rows(l.d,'memberIdentifiers').some(v=>v.active&&['CPF','RGA'].includes(v.kind)),'BINDING_CONFLICT');
   const cPath='memberBindingChallenges/'+input.evidence.challengeId,ch=get(cPath);
   const sameOpReplay=!!(ch?.used===true&&ch.usedOperationId===op&&prior&&prior.ownerUid===identity.uid&&prior.personId===input.personId);
   N(ch?.schemaVersion==='member-binding-challenge-v1'&&ch.projectId===config.projectId&&ch.personId===input.personId&&ch.targetUid===account.uid&&ch.targetEmail===account.email&&(ch.used===false||sameOpReplay)&&(sameOpReplay||now<C.ms(ch.expiresAt))&&ch.nonceHash===input.evidence.nonceHash&&ch.reference===input.evidence.reference,'BINDING_CHALLENGE_INVALID');
   N(ch.ownerUid===identity.uid,'ACCESS_REVOKED');
   N(ch.personRevision===l.h.revision,'REVISION_CONFLICT');
   if(!sameOpReplay)tx.set(cPath,{...ch,used:true,usedAt:T(now),usedOperationId:op});
   evidence={kind:'EGRESSO_VERIFIED_RECOVERY',challengeId:ch.id,secondaryType:ch.secondaryType,reference:input.evidence.reference,confirmedBy:identity.uid};
  }else{
   C.exact(input.evidence,['kind','value','reference','identityConfirmed']);
   N(['CPF','RGA'].includes(input.evidence.kind)&&typeof input.evidence.value==='string'&&input.evidence.value.length<=40&&C.id(input.evidence.reference)&&input.evidence.identityConfirmed===true,'BINDING_EVIDENCE_REQUIRED');
   const ids=l.M.rows(l.d,'memberIdentifiers').filter(v=>v.active&&v.kind===input.evidence.kind&&v.value===input.evidence.value);N(ids.length===1,'BINDING_EVIDENCE_REQUIRED');
   evidence={kind:input.evidence.kind,identifierId:ids[0].id,identifierRevision:ids[0].revision,reference:input.evidence.reference,confirmedBy:identity.uid};
  }
  if(prior){N(prior.ownerUid===identity.uid&&prior.personId===input.personId&&K.equal(prior.account,account)&&K.equal(prior.evidence,evidence),'OPERATION_CONFLICT');check(get,prior);return summary(prior);}
  const v={schemaVersion:'member-binding-verification-v1',operationId:op,ownerUid:identity.uid,projectId:config.projectId,personId:input.personId,personRevision:l.h.revision,account,evidence,createdAt:T(now),expiresAt:T(Math.min(now+300000,identity.expiresAt))};
  // Authorization of the exact server-resolved UID uses this protected record.
  check(p=>p===path?v:get(p),v);tx.set(path,v);return summary(v);
 }
 function summary(v){return {operationId:v.operationId,personId:v.personId,email:v.account.email,provider:'google.com',emailVerified:true,expiresAt:C.ms(v.expiresAt),evidenceReference:v.evidence.reference};}
 function prepare(tx,input){
  C.exact(input,['operationId','personId','confirmed']);N(C.op(input.operationId)&&input.confirmed===true,'COMMAND_PAYLOAD_INVALID');const get=p=>tx.get(p).data(),op=input.operationId,v=get('memberBindingVerifications/'+op);N(v?.personId===input.personId,'ACCESS_REVOKED');
  access(get,input.personId,op,v.account.uid);const prior=get('memberPreparedIntents/'+op);if(prior){N(prior.ownerUid===identity.uid,'ACCESS_REVOKED');return prior.input;}
  check(get,v);const now=clock(),end=C.ms(v.expiresAt),r={schemaVersion:'geapa-members-command-v13',operationId:op,ownerUid:identity.uid,commandType:'members.binding.associate',target:{personId:v.personId,uid:v.account.uid},payload:{},evidenceRefs:['MVE_'+op],decisionRef:v.evidence.reference,expectedRevisions:[{resourceType:'memberAggregateHeads',id:v.personId,revision:v.personRevision},{resourceType:'memberAuthBindings',id:v.account.uid,revision:0}]};
  const subjectPath='memberAuthzSubjects/'+v.personId,subject=get(subjectPath);N(!subject||subject.active===true&&subject.idPessoa===v.personId,'ACCESS_REVOKED');if(!subject)r.expectedRevisions.push({resourceType:'memberAuthzSubjects',id:v.personId,revision:0});
  const q=access(get,v.personId,op,v.account.uid).q;q.admissionExpiresAt=T(end);
  const body={schemaVersion:'member-act-content-v13',...f4MemberActContent_().material(r),facts:{schemaVersion:'member-association-content-v13',uid:v.account.uid,idPessoa:v.personId,projectId:config.projectId,verifiedAt:C.ms(v.createdAt),expiresAt:end,verificationRef:op}},hash=C.hash(body),browser=Object.fromEntries(['schemaVersion','operationId','commandType','target','payload','evidenceRefs','decisionRef'].map(k=>[k,r[k]]));
  const pending={['memberPreparedIntents/'+op]:{schemaVersion:'member-prepared-intent-v1',operationId:op,ownerUid:identity.uid,inputHash:C.hash(input),input:browser,createdAt:T(now),expiresAt:T(end)},['memberEvidenceContents/'+hash]:body,['memberEvidenceAttestations/MVE_'+op]:{schemaVersion:'member-evidence-attestation-v13',id:'MVE_'+op,revision:1,active:true,kind:'CADASTRAL_EVIDENCE',holderId:v.personId,linkId:null,targetResourceIds:resources(v.account.uid),effect:'ACCOUNT_BINDING',effectiveDate:Utilities.formatDate(new Date(now),'America/Cuiaba','yyyy-MM-dd'),issuerRef:identity.uid,approvalRef:r.decisionRef,contentHash:hash,verifiedAt:T(now),expiresAt:T(end)},['devProtectedInputs/'+op]:{schemaVersion:'core-dev-protected-input-v1',operationId:op,ownerUid:identity.uid,materialHash:C.hash(Object.fromEntries(['commandType','target','payload','evidenceRefs','decisionRef'].map(k=>[k,r[k]]))),expectedRevisions:r.expectedRevisions,authRequests:[q]}};
  for(const p of Object.keys(pending))N(!get(p),'OPERATION_CONFLICT');for(const [p,d]of Object.entries(pending))tx.set(p,d);return browser;
 }
 return {access,context,verify,issueRecoveryChallenge,prepare,check,bindings,eligible};
}
