// CAMP-08 (Onda 2C.1-A): Contract/interface definition for the next batch (2C.1-B)
// reusing memberExplicitGrants (v14, backward-compatible with v13).
// Does NOT activate any live grant-issuing command, HTTP route, or delegation grant.
function f4MemberGrantDelegationInterface_() {
 const C=f4Core_(),K=f4MemberAuthzContracts_(),Cat=f4RoleCompetencyCatalog_(),N=K.need;
 const SCHEMA_V14='member-explicit-grant-v14';
 const SCHEMA_V13='member-explicit-grant-v13';
 const GRANT_KINDS=Object.freeze(['ADDITIONAL_GRANT','ADVISOR_DELEGATION']);
 const FORBIDDEN_DELEGATION_CAPABILITIES=Object.freeze([
  ...Cat.RESERVED_CAPABILITIES,
  ...Cat.SELF_ONLY_CAPABILITIES,
  'PERMISSIONS_ADMIN',
  'ADVISOR_DELEGATION_MANAGE'
 ]);
 function toMillis(v){
  if(v&&typeof v.toMillis==='function'&&Number.isSafeInteger(v.toMillis()))return v.toMillis();
  if(Number.isSafeInteger(v)&&v>=0)return v;
  N(false,'M13_AUTHZ_DENIED');
 }
 // Undecided delegable operations (D-02 / D-03 / D-05) receive ZERO new grants in 2C.1-A.
 const DELEGABLE_CAPABILITIES_ACTIVE=Object.freeze([]);

 function validateV14Contract(g){
  N(g&&typeof g==='object'&&Object.getPrototypeOf(g)===Object.prototype,'M13_AUTHZ_DENIED');
  if(g.schemaVersion===SCHEMA_V13){
   // Legacy v13 grants (e.g. MEMBERS_BINDING_MANAGE) stay untouched and backward-compatible.
   return {kind:'LEGACY_V13',grant:K.grant(g)};
  }
  const required=[
   'schemaVersion','id','revision','active','grantKind','origin','approvalRef',
   'grantorPersonId','grantorFunctionId','grantorRoleKey','boardId',
   'granteeUid','granteePersonId','granteeFunctionId','granteeBindingVersion','granteeSubjectEpoch',
   'eligibleMemberStates','scopeKeys','capabilities','subdelegable','sourceGrantId',
   'issuedAt','expiresAt','revokedAt','revokedReason','advisorConfirmationState'
  ];
  C.exact(g,required);
  N(g.schemaVersion===SCHEMA_V14,'M13_AUTHZ_DENIED');
  N(K.id(g.id)&&K.positive(g.revision)&&typeof g.active==='boolean','M13_AUTHZ_DENIED');
  N(GRANT_KINDS.includes(g.grantKind),'M13_AUTHZ_DENIED');
  N(K.id(g.origin)&&K.id(g.approvalRef),'M13_AUTHZ_DENIED');
  N(K.id(g.grantorPersonId)&&K.id(g.grantorFunctionId)&&typeof g.grantorRoleKey==='string'&&K.id(g.boardId),'M13_AUTHZ_DENIED');
  N(K.id(g.granteeUid)&&K.id(g.granteePersonId)&&K.id(g.granteeFunctionId)&&K.positive(g.granteeBindingVersion)&&K.positive(g.granteeSubjectEpoch),'M13_AUTHZ_DENIED');
  // Prevent self-elevation and circular delegation.
  N(g.grantorPersonId!==g.granteePersonId,'M13_AUTHZ_DENIED');
  N(Array.isArray(g.scopeKeys)&&g.scopeKeys.length>0&&new Set(g.scopeKeys).size===g.scopeKeys.length&&g.scopeKeys.every(s=>K.scopes.includes(s)),'M13_AUTHZ_DENIED');
  N(Array.isArray(g.eligibleMemberStates)&&g.eligibleMemberStates.length>0&&new Set(g.eligibleMemberStates).size===g.eligibleMemberStates.length,'M13_AUTHZ_DENIED');
  N(Array.isArray(g.capabilities)&&new Set(g.capabilities).size===g.capabilities.length,'M13_AUTHZ_DENIED');
  // Forbid reserved, SELF, admin, and delegation-management capabilities.
  N(g.capabilities.every(c=>!FORBIDDEN_DELEGATION_CAPABILITIES.includes(c)),'M13_AUTHZ_DENIED');
  N(typeof g.subdelegable==='boolean','M13_AUTHZ_DENIED');
  N(g.sourceGrantId===null||K.id(g.sourceGrantId),'M13_AUTHZ_DENIED');
  N(toMillis(g.issuedAt)<toMillis(g.expiresAt),'M13_AUTHZ_DENIED');
  N(g.revokedAt===null||Number.isSafeInteger(g.revokedAt),'M13_AUTHZ_DENIED');
  N(g.revokedReason===null||(typeof g.revokedReason==='string'&&g.revokedReason.length<=80),'M13_AUTHZ_DENIED');
  N(g.advisorConfirmationState===null||['CONFIRMATION_PENDING','CONFIRMED','DECLINED_ENDED','EXPIRED_UNCONFIRMED'].includes(g.advisorConfirmationState),'M13_AUTHZ_DENIED');

  if(g.grantKind==='ADVISOR_DELEGATION'){
   // No subdelegation allowed (DAG depth <= 1).
   N(g.subdelegable===false,'ADVISOR_SUBDELEGATION_FORBIDDEN');
   // Both active MEMBRO_EFETIVO and MEMBRO_INGRESSANTE assessors are eligible.
   N(g.eligibleMemberStates.every(s=>['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(s)),'M13_AUTHZ_DENIED');
   // Reject undecided delegable operations (D-02/D-03/D-05).
   N(g.capabilities.every(c=>DELEGABLE_CAPABILITIES_ACTIVE.includes(c)),'CAPABILITY_NOT_DELEGABLE_YET');
  }else{
   // ADDITIONAL_GRANT: only MEMBRO_EFETIVO directors may hold additional presidential grants.
   N(g.eligibleMemberStates.every(s=>s==='MEMBRO_EFETIVO'),'M13_AUTHZ_DENIED');
   N(g.grantorRoleKey==='PRESIDENTE'||g.grantorRoleKey==='VICE_PRESIDENTE','PRESIDENT_REQUIRED');
  }
  return {kind:g.grantKind,grant:g};
 }

 // Real-time fail-closed evaluation: verifies grantor authority, grantee function,
 // board scope, no restoration on simple advisor confirmation, and no self-access harm.
 function evaluateEffectiveDelegation(get,rawGrant,now,opts={}){
  const validated=validateV14Contract(rawGrant);
  if(validated.kind==='LEGACY_V13'){
   return {authorized:false,reason:'LEGACY_V13_HANDLED_BY_EXISTING_AUTHZ',origin:'EXPLICIT_INDIVIDUAL_GRANT'};
  }
  const g=validated.grant;
  if(!g.active||g.revokedAt!==null)return {authorized:false,reason:'GRANT_REVOKED',origin:g.grantKind==='ADVISOR_DELEGATION'?'ADVISOR_DELEGATION':'EXPLICIT_INDIVIDUAL_GRANT'};
  const issuedMs=toMillis(g.issuedAt),expiresMs=toMillis(g.expiresAt);
  if(!(issuedMs<=now&&now<expiresMs))return {authorized:false,reason:'GRANT_EXPIRED',origin:g.grantKind==='ADVISOR_DELEGATION'?'ADVISOR_DELEGATION':'EXPLICIT_INDIVIDUAL_GRANT'};
  // Simple confirmation of advisor link on board transition NEVER restores old delegations.
  if(g.grantKind==='ADVISOR_DELEGATION'&&g.advisorConfirmationState==='CONFIRMED'&&opts.newlyReauthorizedByDirector!==true){
   return {authorized:false,reason:'ADVISORY_DELEGATION_NOT_RESTORED',restoredPermissions:[],origin:'ADVISOR_DELEGATION'};
  }
  // Verify grantor still holds active, uncancelled, unexpired authority on the same board.
  // A future scheduled endDateReal preserves validity through end of that civil day in America/Cuiaba (-04:00),
  // distinct from immediate revocation (active=false, revokedAt!==null, or cancelled=true).
  const grantorFn=get('memberFunctions/'+g.grantorFunctionId);
  const grantorState=get('memberCurrentStates/'+g.grantorPersonId);
  if(!grantorFn||grantorFn.cancelled===true||grantorFn.idPessoa!==g.grantorPersonId||grantorFn.idDiretoria!==g.boardId){
   return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin:'ADVISOR_DELEGATION'};
  }
  const grantorEnd=grantorFn.endDateReal||grantorFn.endDatePlanned;
  if(!grantorEnd)return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin:'ADVISOR_DELEGATION'};
  const grantorStartMs=C.civilStart(grantorFn.startDate),grantorEndExcl=C.civilStart(C.nextDay(grantorEnd));
  if(!(grantorStartMs<=now&&now<grantorEndExcl)){
   return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin:'ADVISOR_DELEGATION'};
  }
  if(!grantorState||grantorState.blocked===true||grantorState.state!=='MEMBRO_EFETIVO'){
   return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin:'ADVISOR_DELEGATION'};
  }
  // Scope clamp: delegation scope must be subset of grantor's scope.
  if(!g.scopeKeys.includes(grantorFn.scopeKey)){
   return {authorized:false,reason:'SCOPE_EXCEEDS_GRANTOR',origin:'ADVISOR_DELEGATION'};
  }
  // Verify grantee still holds active function and eligible member state (preserving future scheduled endDateReal).
  const granteeFn=get('memberFunctions/'+g.granteeFunctionId);
  const granteeState=get('memberCurrentStates/'+g.granteePersonId);
  if(!granteeFn||granteeFn.cancelled===true||granteeFn.idPessoa!==g.granteePersonId||granteeFn.idDiretoria!==g.boardId){
   return {authorized:false,reason:'GRANTEE_FUNCTION_INACTIVE',origin:'ADVISOR_DELEGATION'};
  }
  const granteeEnd=granteeFn.endDateReal||granteeFn.endDatePlanned;
  if(!granteeEnd)return {authorized:false,reason:'GRANTEE_FUNCTION_INACTIVE',origin:'ADVISOR_DELEGATION'};
  const granteeStartMs=C.civilStart(granteeFn.startDate),granteeEndExcl=C.civilStart(C.nextDay(granteeEnd));
  if(!(granteeStartMs<=now&&now<granteeEndExcl)){
   return {authorized:false,reason:'GRANTEE_FUNCTION_INACTIVE',origin:'ADVISOR_DELEGATION'};
  }
  if(!granteeState||granteeState.blocked===true||!g.eligibleMemberStates.includes(granteeState.state)){
   return {authorized:false,reason:'GRANTEE_STATE_INELIGIBLE',origin:'ADVISOR_DELEGATION'};
  }
  // If linked to an advisor link with responsibleFunctionId, verify it matches grantorFunctionId.
  if(granteeFn.responsibleFunctionId&&granteeFn.responsibleFunctionId!==g.grantorFunctionId){
   return {authorized:false,reason:'RESPONSIBLE_DIRECTOR_MISMATCH',origin:'ADVISOR_DELEGATION'};
  }
  // If derived from a parent ADDITIONAL_GRANT, parent must still be active and subdelegable.
  if(g.sourceGrantId!==null){
   const parent=get('memberExplicitGrants/'+g.sourceGrantId);
   if(!parent||!parent.active||parent.subdelegable!==true||toMillis(parent.expiresAt)<=now){
    return {authorized:false,reason:'PARENT_GRANT_LOST',origin:'ADVISOR_DELEGATION'};
   }
  }
  return {
   authorized:true,
   reason:null,
   origin:g.grantKind==='ADVISOR_DELEGATION'?'ADVISOR_DELEGATION':'EXPLICIT_INDIVIDUAL_GRANT',
   effectiveCapabilities:g.capabilities.slice(),
   effectiveScopes:[grantorFn.scopeKey],
   expiresAt:Math.min(expiresMs,grantorEndExcl,granteeEndExcl)
  };
 }

 return {
  SCHEMA_V14,
  SCHEMA_V13,
  GRANT_KINDS,
  FORBIDDEN_DELEGATION_CAPABILITIES,
  DELEGABLE_CAPABILITIES_ACTIVE,
  liveCommandsEnabled:false,
  validateV14Contract,
  evaluateEffectiveDelegation
 };
}
