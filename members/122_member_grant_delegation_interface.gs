// CAMP-08 (Onda 2C.1-B): Canonical v14 grant & delegation contract and real-time
// fail-closed evaluator reusing memberExplicitGrants (backward-compatible with v13).
// Preserves all Layer 1 hard vetoes on reserved, SELF, binding, approval, and
// signing/archiving operations.
function f4MemberGrantDelegationInterface_() {
 const C=f4Core_(),K=f4MemberAuthzContracts_(),Cat=f4RoleCompetencyCatalog_(),N=K.need;
 const SCHEMA_V14='member-explicit-grant-v14';
 const SCHEMA_V13='member-explicit-grant-v13';
 const GRANT_KINDS=Object.freeze(['ADDITIONAL_GRANT','ADVISOR_DELEGATION']);
 const GRANT_SCOPE_MODES=Object.freeze(['DATE','CYCLE','PROJECT','EVENT','SUBSTITUTION','FUNCTION','DOCUMENT','SINGLE_USE']);
 const BASE_V14_KEYS=Object.freeze([
  'schemaVersion','id','revision','active','grantKind','origin','approvalRef',
  'grantorPersonId','grantorFunctionId','grantorRoleKey','boardId',
  'granteeUid','granteePersonId','granteeFunctionId','granteeBindingVersion','granteeSubjectEpoch',
  'eligibleMemberStates','scopeKeys','capabilities','subdelegable','sourceGrantId',
  'issuedAt','expiresAt','revokedAt','revokedReason','advisorConfirmationState'
 ]);
 const OPTIONAL_V14_KEYS=Object.freeze([
  'grantScopeMode','targetAreaScopeKey','targets','allowedActions','fieldMasks',
  'suspended','suspendedAt','suspendedByPersonId','suspendedReason','suspensionReturnConditions',
  'singleUse','singleUseConsumedAt','singleUseOperationId',
  'presidentialIntervention','subdelegationDepth','temporaryBoardActRef','reauthorizedFromGrantId',
  'scopeRef','pilotFence'
 ]);
 const ALL_V14_KEYS=new Set([...BASE_V14_KEYS,...OPTIONAL_V14_KEYS]);

 // Layer 1 hard vetoes — a v14 grant/delegation can NEVER include these capabilities.
 const FORBIDDEN_DELEGATION_CAPABILITIES=Object.freeze([
  ...new Set([
   ...Cat.RESERVED_CAPABILITIES,
   ...Cat.SELF_ONLY_CAPABILITIES,
   'PERMISSIONS_ADMIN',
   'ADVISOR_DELEGATION_MANAGE',
   'INSTITUTIONAL_MINUTES_EDIT',
   'INSTITUTIONAL_MINUTES_MANIFEST',
   'INSTITUTIONAL_MINUTES_ARCHIVE',
   'INSTITUTIONAL_BOARD_PROPOSE',
   'INSTITUTIONAL_NORM_DOCUMENT_MANAGE',
   'INSTITUTIONAL_DOCUMENTARY_VERIFY',
   'PUBLIC_CONTENT_MANAGE',
   'MEMBERS_INGRESS_EXECUTE',
   'MEMBERS_PROFILE_CORRECT',
   'MEMBERS_VOLUNTARY_EXIT_EXECUTE',
   'MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE',
   'MEMBERS_GOVERNANCE_EXECUTE',
   'ACTIVITY_ATTENDANCE_MANAGE',
   'ACTIVITY_ATTENDANCE_REOPEN',
   'FINANCE_EXPENSE_APPROVE',
   'FINANCE_PAYMENT_EXECUTE',
   'FINANCE_ACCOUNT_APPROVE',
   'FINANCE_BANK_CHANGE',
   'ENROLLMENT_VERIFICATION_ISSUE',
   'MEMBERS_CADASTRAL_CPF_READ',
   'MEMBERS_CADASTRAL_RGA_READ',
   'COMMUNICATIONS_ANNOUNCE_MANAGE',
   'COMMUNICATIONS_ANNOUNCE_SEND',
   'COMMUNICATIONS_ANNOUNCE_SCHEDULE',
   'COMMUNICATIONS_ANNOUNCE_CANCEL',
   'COMMUNICATIONS_RULES_MANAGE',
   'COMMUNICATIONS_AUDIENCE_SELECT',
   'COMMUNICATIONS_TECH_READ',
   'COMMUNICATIONS_INSTITUTIONAL_READ'
  ])
 ]);

 // Closed list of operational capabilities delegable under PERM-01..PERM-09.
 const DELEGABLE_CAPABILITIES_ACTIVE=Object.freeze([
  'INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED',
  'PUBLIC_CONTENT_DRAFT_EDIT',
  'COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED',
  'ACTIVITY_EXTENSAO_LOGISTICS',
  'ACTIVITY_ATTENDANCE_ORDINARY_CALL',
  'MEMBERS_RH_PREREGISTRATION_PREP',
  'MEMBERS_RH_SELECTION_SUPPORT',
  'FINANCE_OPERATIONAL_PREP',
  'PRESIDENCY_ADVISORY_SUPPORT'
 ]);

 // Closed per-capability area, actions, allowed fields, and object-scoping requirements.
 const CAPABILITY_AREA_RULES=Object.freeze({
  INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED:{
   areaScopeKey:'ADMINISTRACAO',
   allowedActions:['EDIT_DRAFT'],
   allowedFields:['minutes'],
   requiresExplicitResource:true,
   resourcePattern:/^institutionalGovernanceMinutes\/GOV_[a-f0-9]{32}$/,
   permId:'PERM-02'
  },
  PUBLIC_CONTENT_DRAFT_EDIT:{
   areaScopeKey:'COMUNICACAO',
   allowedActions:['SAVE_DRAFT'],
   allowedFields:['pages','timeline'],
   requiresExplicitResource:true,
   resourcePattern:/^canonicalEditorial\/(home|about|timeline_[A-Za-z0-9_-]{1,40})$/,
   permId:'PERM-01'
  },
  COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED:{
   areaScopeKey:'COMUNICACAO',
   allowedActions:['EDIT_DRAFT','RETURN_DRAFT'],
   allowedFields:['announcementDraft'],
   requiresExplicitResource:true,
   resourcePattern:/^communicationAnnouncements\/[a-f0-9]{32}$/,
   permId:'PERM-01'
  },
  ACTIVITY_EXTENSAO_LOGISTICS:{
   areaScopeKey:'EXTENSAO',
   allowedActions:['AGENDA_PREP','LOGISTICS_PREP'],
   allowedFields:['activities'],
   requiresExplicitResource:true,
   resourcePattern:/^canonicalActivities\/[A-Za-z0-9_-]{1,48}$/,
   permId:'PERM-03'
  },
  ACTIVITY_ATTENDANCE_ORDINARY_CALL:{
   areaScopeKey:'RECURSOS_HUMANOS',
   allowedActions:['ORDINARY_CALL'],
   allowedFields:['attendance'],
   requiresExplicitResource:true,
   resourcePattern:/^canonicalActivities\/[A-Za-z0-9_-]{1,48}$/,
   permId:'PERM-17'
  },
  MEMBERS_RH_PREREGISTRATION_PREP:{
   areaScopeKey:'RECURSOS_HUMANOS',
   allowedActions:['PREPARE_PREREGISTRATION','TRACK_ONBOARDING'],
   allowedFields:['preregistration'],
   requiresExplicitResource:false,
   resourcePattern:/^(memberEnrollments|memberIdentities)\/[A-Za-z0-9_-]{1,48}$/,
   permId:'PERM-07'
  },
  MEMBERS_RH_SELECTION_SUPPORT:{
   areaScopeKey:'RECURSOS_HUMANOS',
   allowedActions:['SELECTION_ORGANIZE','FREQUENCY_REPORT_READ','NOTICE_DRAFT'],
   allowedFields:['selection','frequencyReports','noticeDrafts'],
   requiresExplicitResource:false,
   resourcePattern:/^(memberSelection|memberFrequencyReports|memberNotices|memberIdentities)\/[A-Za-z0-9_-]{1,48}$/,
   permId:'PERM-07'
  },
  FINANCE_OPERATIONAL_PREP:{
   areaScopeKey:'FINANCAS',
   allowedActions:['BUDGET_PREP','REVENUE_EXPENSE_PREP','RECEIPT_ORGANIZE_LIMITED','ACCOUNTABILITY_DRAFT','REPORT_READ'],
   allowedFields:['budgets','drafts','receiptsLimited','accountabilityDraft','authorizedReports'],
   requiresExplicitResource:false,
   resourcePattern:/^(financeBudgets|financeEntries|financeReceipts|financeReports)\/[A-Za-z0-9_-]{1,48}$/,
   permId:'PERM-08'
  },
  PRESIDENCY_ADVISORY_SUPPORT:{
   areaScopeKey:'PRESIDENCIA',
   allowedActions:['AGENDA_SUPPORT','PAUTA_PREP','DEMAND_TRACK','DRAFT_PREP','REPORT_PREP','PROJECT_SUPPORT','PARTNERSHIP_SUPPORT'],
   allowedFields:['agenda','pautas','demands','drafts','reports','projects','partnerships'],
   requiresExplicitResource:false,
   resourcePattern:/^(presidencyAgenda|presidencyDemands|presidencyDrafts|presidencyProjects|presidencyPartnerships)\/[A-Za-z0-9_-]{1,48}$/,
   permId:'PERM-09'
  }
 });

 const ALL_ALLOWED_ACTIONS=new Set(Object.values(CAPABILITY_AREA_RULES).flatMap(r=>r.allowedActions));
 const FORBIDDEN_FIELD_TOKENS=new Set([
  'cpf','cpfMasked','cpfReveal','rga','academicReference','privateProfile',
  'birthDate','naturalness','sex','phone','penalties','dismissal','exitReason',
  'enrollmentVerification','bankAccount','bankRouting','paymentApproval'
 ]);

 const fail=(code)=>{const e=new Error(code);e.code=code;throw e;};
 function toMillis(v){
  if(v&&typeof v.toMillis==='function'&&Number.isSafeInteger(v.toMillis()))return v.toMillis();
  if(Number.isSafeInteger(v)&&v>=0)return v;
  N(false,'M13_AUTHZ_DENIED');
 }
 function safeText(v,min,max){
  return typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);
 }
 function uniqueStrings(arr,pred,nonEmpty=false){
  if(!Array.isArray(arr)||(nonEmpty&&arr.length===0))return false;
  if(new Set(arr).size!==arr.length)return false;
  return arr.every(x=>typeof x==='string'&&pred(x));
 }
 function isPlainObject(v){
  return Boolean(v)&&typeof v==='object'&&Object.getPrototypeOf(v)===Object.prototype;
 }
 function resourcePathOk(p){
  return typeof p==='string'&&/^[A-Za-z][A-Za-z0-9]*\/[A-Za-z0-9_-]{1,48}$/.test(p);
 }

 function validateOptionalFields(g){
  if(Object.hasOwn(g,'grantScopeMode')){
   N(GRANT_SCOPE_MODES.includes(g.grantScopeMode),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'scopeRef')&&g.scopeRef!==null){
   N(safeText(g.scopeRef,1,80),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'pilotFence')&&g.pilotFence!==null){
   N(isPlainObject(g.pilotFence),'M13_AUTHZ_DENIED');
   C.exact(g.pilotFence,['pilotId','controlEpoch','controlRevision','expiresAt']);
   N(K.id(g.pilotFence.pilotId)&&K.positive(g.pilotFence.controlEpoch)&&K.positive(g.pilotFence.controlRevision)&&Number.isSafeInteger(g.pilotFence.expiresAt)&&g.pilotFence.expiresAt>0,'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'targetAreaScopeKey')&&g.targetAreaScopeKey!==null){
   N(K.scopes.includes(g.targetAreaScopeKey),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'targets')&&g.targets!==null){
   N(isPlainObject(g.targets),'M13_AUTHZ_DENIED');
   C.exact(g.targets,['allowedResources','allowedPersons','allowedBoards','targetScopeKeys']);
   N(uniqueStrings(g.targets.allowedResources,resourcePathOk,false),'M13_AUTHZ_DENIED');
   N(uniqueStrings(g.targets.allowedPersons,K.id,false),'M13_AUTHZ_DENIED');
   N(uniqueStrings(g.targets.allowedBoards,K.id,false),'M13_AUTHZ_DENIED');
   N(uniqueStrings(g.targets.targetScopeKeys,s=>K.scopes.includes(s),false),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'allowedActions')&&g.allowedActions!==null){
   N(uniqueStrings(g.allowedActions,a=>ALL_ALLOWED_ACTIONS.has(a),false),'M13_AUTHZ_DENIED');
   const capActions=new Set(g.capabilities.flatMap(c=>CAPABILITY_AREA_RULES[c]?.allowedActions||[]));
   for(const a of g.allowedActions)N(capActions.has(a),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'fieldMasks')&&g.fieldMasks!==null){
   N(isPlainObject(g.fieldMasks),'M13_AUTHZ_DENIED');
   for(const [cap,list] of Object.entries(g.fieldMasks)){
    N(g.capabilities.includes(cap),'M13_AUTHZ_DENIED');
    const rule=CAPABILITY_AREA_RULES[cap];
    N(rule&&uniqueStrings(list,f=>!FORBIDDEN_FIELD_TOKENS.has(f)&&rule.allowedFields.includes(f),true),'M13_AUTHZ_DENIED');
   }
  }
  if(Object.hasOwn(g,'suspended')){
   N(typeof g.suspended==='boolean','M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'suspendedAt')&&g.suspendedAt!==null){
   N(Number.isSafeInteger(g.suspendedAt)&&g.suspendedAt>=0,'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'suspendedByPersonId')&&g.suspendedByPersonId!==null){
   N(K.id(g.suspendedByPersonId),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'suspendedReason')&&g.suspendedReason!==null){
   N(safeText(g.suspendedReason,10,300),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'suspensionReturnConditions')&&g.suspensionReturnConditions!==null){
   N(safeText(g.suspensionReturnConditions,5,300),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'singleUse')){
   N(typeof g.singleUse==='boolean','M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'singleUseConsumedAt')&&g.singleUseConsumedAt!==null){
   N(Number.isSafeInteger(g.singleUseConsumedAt)&&g.singleUseConsumedAt>=0,'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'singleUseOperationId')&&g.singleUseOperationId!==null){
   N(C.op(g.singleUseOperationId),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'presidentialIntervention')&&g.presidentialIntervention!==null){
   N(isPlainObject(g.presidentialIntervention),'M13_AUTHZ_DENIED');
   C.exact(g.presidentialIntervention,['justification','areaScopeKey','basis']);
   if(!safeText(g.presidentialIntervention.justification,10,500)){
    fail('PRESIDENTIAL_INTERVENTION_JUSTIFICATION_REQUIRED');
   }
   N(K.scopes.includes(g.presidentialIntervention.areaScopeKey),'M13_AUTHZ_DENIED');
   N(safeText(g.presidentialIntervention.basis,3,160),'M13_AUTHZ_DENIED');
  }
  if(Object.hasOwn(g,'subdelegationDepth')){
   if(![0,1].includes(g.subdelegationDepth))fail('SUBDELEGATION_DEPTH_EXCEEDED');
  }
  if(Object.hasOwn(g,'temporaryBoardActRef')&&g.temporaryBoardActRef!==null){
   N(K.id(g.temporaryBoardActRef),'TEMPORARY_BOARD_AUTHORIZATION_REQUIRED');
  }
  if(Object.hasOwn(g,'reauthorizedFromGrantId')&&g.reauthorizedFromGrantId!==null){
   N(K.id(g.reauthorizedFromGrantId)&&g.reauthorizedFromGrantId!==g.id,'M13_AUTHZ_DENIED');
  }
  // If singleUse scope mode is selected, singleUse flag must match.
  if(g.grantScopeMode==='SINGLE_USE'){
   N(g.singleUse===true,'M13_AUTHZ_DENIED');
  }
  // Enforce object-level restriction where required by PERM rules.
  for(const cap of g.capabilities){
   const rule=CAPABILITY_AREA_RULES[cap];
   if(rule&&rule.requiresExplicitResource&&g.targets){
    N(g.targets.allowedResources.length>0,'M13_AUTHZ_DENIED');
    N(g.targets.allowedResources.every(res=>rule.resourcePattern.test(res)),'M13_AUTHZ_DENIED');
   }
  }
  // Subdelegation consistency checks (PERM-15).
  if(g.sourceGrantId!==null){
   if(g.sourceGrantId===g.id)fail('DELEGATION_CYCLE_FORBIDDEN');
   if(Object.hasOwn(g,'subdelegationDepth')&&g.subdelegationDepth!==1)fail('SUBDELEGATION_DEPTH_EXCEEDED');
  }else if(Object.hasOwn(g,'subdelegationDepth')&&g.subdelegationDepth!==0){
   fail('SUBDELEGATION_DEPTH_EXCEEDED');
  }
 }

 function validateV14Contract(g){
  N(isPlainObject(g),'M13_AUTHZ_DENIED');
  if(g.schemaVersion===SCHEMA_V13){
   // Legacy v13 grants (e.g. MEMBERS_BINDING_MANAGE) stay untouched and backward-compatible.
   return {kind:'LEGACY_V13',grant:K.grant(g)};
  }
  const keys=Object.keys(g);
  for(const req of BASE_V14_KEYS)N(Object.prototype.hasOwnProperty.call(g,req),'M13_AUTHZ_DENIED');
  for(const k of keys)N(ALL_V14_KEYS.has(k),'M13_AUTHZ_DENIED');

  N(g.schemaVersion===SCHEMA_V14,'M13_AUTHZ_DENIED');
  N(K.id(g.id)&&K.positive(g.revision)&&typeof g.active==='boolean','M13_AUTHZ_DENIED');
  N(GRANT_KINDS.includes(g.grantKind),'M13_AUTHZ_DENIED');
  N(K.id(g.origin)&&K.id(g.approvalRef),'M13_AUTHZ_DENIED');
  N(K.id(g.grantorPersonId)&&K.id(g.grantorFunctionId)&&typeof g.grantorRoleKey==='string'&&K.id(g.boardId),'M13_AUTHZ_DENIED');
  N(K.id(g.granteeUid)&&K.id(g.granteePersonId)&&K.id(g.granteeFunctionId)&&K.positive(g.granteeBindingVersion)&&K.positive(g.granteeSubjectEpoch),'M13_AUTHZ_DENIED');
  // Prevent self-elevation and circular delegation, even under role accumulation (PERM-12).
  if(g.grantorPersonId===g.granteePersonId)fail('SELF_GRANT_FORBIDDEN');
  N(uniqueStrings(g.scopeKeys,s=>K.scopes.includes(s),true),'M13_AUTHZ_DENIED');
  N(uniqueStrings(g.eligibleMemberStates,s=>['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(s),true),'M13_AUTHZ_DENIED');
  N(uniqueStrings(g.capabilities,()=>true,false),'M13_AUTHZ_DENIED');
  // Forbid reserved, SELF, admin, and delegation-management capabilities.
  N(g.capabilities.every(c=>!FORBIDDEN_DELEGATION_CAPABILITIES.includes(c)),'M13_AUTHZ_DENIED');
  N(typeof g.subdelegable==='boolean','M13_AUTHZ_DENIED');
  N(g.sourceGrantId===null||K.id(g.sourceGrantId),'M13_AUTHZ_DENIED');
  N(toMillis(g.issuedAt)<toMillis(g.expiresAt),'M13_AUTHZ_DENIED');
  N(g.revokedAt===null||Number.isSafeInteger(g.revokedAt),'M13_AUTHZ_DENIED');
  N(g.revokedReason===null||(typeof g.revokedReason==='string'&&g.revokedReason.length<=80),'M13_AUTHZ_DENIED');
  N(g.advisorConfirmationState===null||['CONFIRMATION_PENDING','CONFIRMED','DECLINED_ENDED','EXPIRED_UNCONFIRMED'].includes(g.advisorConfirmationState),'M13_AUTHZ_DENIED');

  if(g.grantKind==='ADVISOR_DELEGATION'){
   // Advisors NEVER subdelegate (PERM-15: DAG depth <= 1).
   if(g.subdelegable===true)fail('ADVISOR_SUBDELEGATION_FORBIDDEN');
   // Both active MEMBRO_EFETIVO and MEMBRO_INGRESSANTE assessors are eligible (PERM-05).
   N(g.eligibleMemberStates.every(s=>['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(s)),'M13_AUTHZ_DENIED');
   // Closed list of delegable operational capabilities.
   N(g.capabilities.every(c=>DELEGABLE_CAPABILITIES_ACTIVE.includes(c)),'CAPABILITY_NOT_DELEGABLE_YET');
  }else{
   // ADDITIONAL_GRANT: only MEMBRO_EFETIVO directors may hold additional presidential grants.
   N(g.eligibleMemberStates.every(s=>s==='MEMBRO_EFETIVO'),'M13_AUTHZ_DENIED');
   N(g.grantorRoleKey==='PRESIDENTE'||g.grantorRoleKey==='VICE_PRESIDENTE','PRESIDENT_REQUIRED');
   N(g.capabilities.every(c=>DELEGABLE_CAPABILITIES_ACTIVE.includes(c)),'CAPABILITY_NOT_DELEGABLE_YET');
   // Additional grants cannot themselves be derived from another grant (max depth 1).
   if(g.sourceGrantId!==null)fail('SUBDELEGATION_DEPTH_EXCEEDED');
  }
  validateOptionalFields(g);
  return {kind:g.grantKind,grant:g};
 }

 function checkSubsetList(sub,sup){
  if(!Array.isArray(sub)||!Array.isArray(sup))return false;
  return sub.every(x=>sup.includes(x));
 }
 function isChildSubsetOfParent(child,parent){
  if(!checkSubsetList(child.capabilities,parent.capabilities))return false;
  if(parent.allowedActions){
   const childActions=child.allowedActions||child.capabilities.flatMap(c=>CAPABILITY_AREA_RULES[c]?.allowedActions||[]);
   if(!checkSubsetList(childActions,parent.allowedActions))return false;
  }
  if(parent.targets){
   if(parent.targets.allowedResources.length>0){
    if(!child.targets||!checkSubsetList(child.targets.allowedResources,parent.targets.allowedResources))return false;
   }
   if(parent.targets.targetScopeKeys.length>0){
    if(!child.targets||!checkSubsetList(child.targets.targetScopeKeys,parent.targets.targetScopeKeys))return false;
   }
  }
  if(parent.fieldMasks){
   for(const cap of child.capabilities){
    const pm=parent.fieldMasks[cap];
    const cm=child.fieldMasks?.[cap];
    if(pm&&cm&&!checkSubsetList(cm,pm))return false;
   }
  }
  return true;
 }

 // Real-time fail-closed evaluation: verifies grantor authority, grantee function,
 // board scope, suspension, single-use consumption, subdelegation parent chain,
 // temporary board authorization, presidential substitution, and no restore on confirmation.
 function evaluateEffectiveDelegation(get,rawGrant,now,opts={}){
  const validated=validateV14Contract(rawGrant);
  if(validated.kind==='LEGACY_V13'){
   return {authorized:false,reason:'LEGACY_V13_HANDLED_BY_EXISTING_AUTHZ',origin:'EXPLICIT_INDIVIDUAL_GRANT'};
  }
  const g=validated.grant;
  const origin=g.grantKind==='ADVISOR_DELEGATION'?'ADVISOR_DELEGATION':'EXPLICIT_INDIVIDUAL_GRANT';
  const depth=Number.isInteger(opts._depth)?opts._depth:0;
  if(depth>1)return {authorized:false,reason:'SUBDELEGATION_DEPTH_EXCEEDED',origin};
  if(!g.active||g.revokedAt!==null)return {authorized:false,reason:'GRANT_REVOKED',origin};
  if(g.suspended===true)return {authorized:false,reason:'GRANT_SUSPENDED',origin};
  if(g.singleUse===true&&g.singleUseConsumedAt!==null&&g.singleUseOperationId!==opts.operationId){
   return {authorized:false,reason:'GRANT_SINGLE_USE_CONSUMED',origin};
  }
  const issuedMs=toMillis(g.issuedAt),expiresMs=toMillis(g.expiresAt);
  if(!(issuedMs<=now&&now<expiresMs))return {authorized:false,reason:'GRANT_EXPIRED',origin};
  let pilotExpiresAt=expiresMs;
  if(g.pilotFence){
   const pCtrl=get('memberPermissionsControl/current');
   const ps=pCtrl?.pilotScope;
   const winOk=pCtrl&&pCtrl.schemaVersion==='member-permissions-control-v1'&&pCtrl.enabled===true&&typeof f4ServiceAvailability_==='function'&&f4ServiceAvailability_().live(pCtrl,now);
   const fenceOk=Boolean(
    winOk&&
    pCtrl.epoch===g.pilotFence.controlEpoch&&
    ps&&isPlainObject(ps)&&ps.pilotId===g.pilotFence.pilotId&&
    now<g.pilotFence.expiresAt&&
    Array.isArray(ps.actorUids)&&ps.actorUids.includes(g.granteeUid)&&
    Array.isArray(ps.targetPersonIds)&&ps.targetPersonIds.includes(g.granteePersonId)&&
    Array.isArray(ps.allowedCapabilities)&&g.capabilities.every(cap=>ps.allowedCapabilities.includes(cap))&&
    (!Array.isArray(ps.allowedBoardIds)||ps.allowedBoardIds.length===0||ps.allowedBoardIds.includes(g.boardId))&&
    (!Array.isArray(ps.allowedResources)||ps.allowedResources.length===0||(g.targets?.allowedResources?.length>0&&g.targets.allowedResources.every(res=>ps.allowedResources.includes(res))&&(!opts.resource||ps.allowedResources.includes(opts.resource))))
   );
   if(!fenceOk)return {authorized:false,reason:'PILOT_DISABLED',effectiveImmediately:true,origin};
   pilotExpiresAt=f4ServiceAvailability_().bound(pCtrl,g.pilotFence.expiresAt);
  }
  // Simple confirmation of advisor link on board transition NEVER restores old delegations (PERM-21).
  if(g.grantKind==='ADVISOR_DELEGATION'&&g.advisorConfirmationState==='CONFIRMED'&&opts.newlyReauthorizedByDirector!==true){
   return {authorized:false,reason:'ADVISORY_DELEGATION_NOT_RESTORED',restoredPermissions:[],origin};
  }

  // Board validity fence (PERM-14).
  const board=get('memberGovernanceBoards/'+g.boardId);
  let boardEndExcl=expiresMs;
  if(board){
   const bs=C.civilStart(board.startDate),be=C.civilStart(C.nextDay(board.endDate));
   if(!(bs<=now&&now<be))return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin};
   boardEndExcl=be;
  }

  // Verify grantor still holds active, uncancelled, unexpired authority on the same board.
  const grantorFn=get('memberFunctions/'+g.grantorFunctionId);
  const grantorState=get('memberCurrentStates/'+g.grantorPersonId);
  if(!grantorFn||grantorFn.cancelled===true||grantorFn.idPessoa!==g.grantorPersonId||grantorFn.idDiretoria!==g.boardId){
   return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin};
  }
  const grantorEnd=grantorFn.endDateReal||grantorFn.endDatePlanned;
  if(!grantorEnd)return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin};
  const grantorStartMs=C.civilStart(grantorFn.startDate),grantorEndExcl=C.civilStart(C.nextDay(grantorEnd));
  if(!(grantorStartMs<=now&&now<grantorEndExcl)){
   return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin};
  }
  if(!grantorState||grantorState.blocked===true||grantorState.state!=='MEMBRO_EFETIVO'){
   return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin};
  }
  const grantorSubject=get('memberAuthzSubjects/'+g.grantorPersonId);
  if(grantorSubject&&grantorSubject.active!==true){
   return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin};
  }
  const grantorRole=grantorFn.idCargo?get('memberRoleCatalog/'+grantorFn.idCargo):null;
  if(grantorFn.idCargo&&grantorRole&&grantorRole.active!==true){
   return {authorized:false,reason:'GRANTOR_AUTHORITY_LOST',effectiveImmediately:true,origin};
  }

  // PERM-12: Vice-Presidente acting as President (ADDITIONAL_GRANT or presidential intervention)
  // requires verified formal substitution or vacancy via f4PresidentialAuthority_.
  const isPresidentialAct=g.grantKind==='ADDITIONAL_GRANT'||Boolean(g.presidentialIntervention);
  if(isPresidentialAct&&g.grantorRoleKey==='VICE_PRESIDENTE'){
   if(typeof f4PresidentialAuthority_!=='function')return {authorized:false,reason:'PRESIDENTIAL_SUBSTITUTION_REQUIRED',origin};
   const pa=f4PresidentialAuthority_().resolve(get,g.grantorPersonId,g.boardId,now,{config:opts.config,allowQuery:Boolean(opts.config),requireBoard:true,requireReason:true});
   if(pa.authorized!==true||!['VICE_PRESIDENTE_SUBSTITUICAO','VICE_PRESIDENTE_VACANCIA'].includes(pa.kind)){
    return {authorized:false,reason:'PRESIDENTIAL_SUBSTITUTION_REQUIRED',origin};
   }
  }

  // PERM-10: Temporary board office requires explicit creation-act authorization
  // for advisors and the delegable capability subset; terminates with the temporary office.
  if(g.grantorRoleKey==='DIRETOR_TEMPORARIO'||grantorRole?.roleKey==='DIRETOR_TEMPORARIO'){
   if(!g.temporaryBoardActRef)return {authorized:false,reason:'TEMPORARY_BOARD_AUTHORIZATION_REQUIRED',origin};
   if(!grantorRole||grantorRole.advisorsAllowed!==true||!Array.isArray(grantorRole.delegableCapabilities)){
    return {authorized:false,reason:'TEMPORARY_BOARD_AUTHORIZATION_REQUIRED',origin};
   }
   if(grantorRole.creationActRef&&grantorRole.creationActRef!==g.temporaryBoardActRef){
    return {authorized:false,reason:'TEMPORARY_BOARD_AUTHORIZATION_REQUIRED',origin};
   }
   if(!g.capabilities.every(c=>grantorRole.delegableCapabilities.includes(c))){
    return {authorized:false,reason:'TEMPORARY_BOARD_AUTHORIZATION_REQUIRED',origin};
   }
  }

  // Scope clamp: unless grantor is exercising an explicit presidential intervention,
  // issuing an ADDITIONAL_GRANT (with targetAreaScopeKey), or acting as a temporary
  // board office whose creation act explicitly authorizes the capability subset (PERM-10),
  // delegation scope must match grantor's scope.
  const crossAreaPresidential=Boolean(
   (g.presidentialIntervention&&['PRESIDENTE','VICE_PRESIDENTE'].includes(g.grantorRoleKey))||
   (g.grantKind==='ADDITIONAL_GRANT'&&['PRESIDENTE','VICE_PRESIDENTE'].includes(g.grantorRoleKey))
  );
  const authorizedByTempAct=Boolean(
   (g.grantorRoleKey==='DIRETOR_TEMPORARIO'||grantorRole?.roleKey==='DIRETOR_TEMPORARIO')&&
   g.temporaryBoardActRef&&grantorRole?.advisorsAllowed===true&&
   Array.isArray(grantorRole.delegableCapabilities)&&
   g.capabilities.every(c=>grantorRole.delegableCapabilities.includes(c))
  );
  if(!crossAreaPresidential&&!g.scopeKeys.includes(grantorFn.scopeKey)){
   return {authorized:false,reason:'SCOPE_EXCEEDS_GRANTOR',origin};
  }
  const effectiveAreaScope=g.targetAreaScopeKey||(g.presidentialIntervention?g.presidentialIntervention.areaScopeKey:grantorFn.scopeKey);
  if(!crossAreaPresidential&&!authorizedByTempAct){
   for(const cap of g.capabilities){
    const rule=CAPABILITY_AREA_RULES[cap];
    if(rule&&rule.areaScopeKey!==grantorFn.scopeKey&&g.sourceGrantId===null){
     return {authorized:false,reason:'SCOPE_EXCEEDS_GRANTOR',origin};
    }
   }
  }else if(g.presidentialIntervention&&g.presidentialIntervention.areaScopeKey!==effectiveAreaScope){
   return {authorized:false,reason:'SCOPE_EXCEEDS_GRANTOR',origin};
  }

  // Verify grantee still holds active function and eligible member state (preserving future scheduled endDateReal).
  const granteeFn=get('memberFunctions/'+g.granteeFunctionId);
  const granteeState=get('memberCurrentStates/'+g.granteePersonId);
  if(!granteeFn||granteeFn.cancelled===true||granteeFn.idPessoa!==g.granteePersonId||granteeFn.idDiretoria!==g.boardId){
   return {authorized:false,reason:'GRANTEE_FUNCTION_INACTIVE',origin};
  }
  const granteeEnd=granteeFn.endDateReal||granteeFn.endDatePlanned;
  if(!granteeEnd)return {authorized:false,reason:'GRANTEE_FUNCTION_INACTIVE',origin};
  const granteeStartMs=C.civilStart(granteeFn.startDate),granteeEndExcl=C.civilStart(C.nextDay(granteeEnd));
  if(!(granteeStartMs<=now&&now<granteeEndExcl)){
   return {authorized:false,reason:'GRANTEE_FUNCTION_INACTIVE',origin};
  }
  if(!granteeState||granteeState.blocked===true||!g.eligibleMemberStates.includes(granteeState.state)){
   return {authorized:false,reason:'GRANTEE_STATE_INELIGIBLE',origin};
  }

  // Enforce strict role-group check when memberRoleCatalog is present.
  const granteeRole=granteeFn.idCargo?get('memberRoleCatalog/'+granteeFn.idCargo):null;
  if(granteeRole){
   if(granteeRole.active!==true)return {authorized:false,reason:'GRANTEE_FUNCTION_INACTIVE',origin};
   if(g.grantKind==='ADVISOR_DELEGATION'&&granteeRole.group!=='ASSESSORIA'){
    return {authorized:false,reason:'GRANTEE_STATE_INELIGIBLE',origin};
   }
   if(g.grantKind==='ADDITIONAL_GRANT'&&granteeRole.group!=='DIRETORIA'){
    return {authorized:false,reason:'GRANTEE_STATE_INELIGIBLE',origin};
   }
  }

  // Verify binding & subject epoch server-side when documents exist (or when required by opts.requireServerIdentity).
  const granteeBinding=get('memberAuthBindings/'+g.granteeUid);
  if(granteeBinding||opts.requireServerIdentity===true){
   if(!granteeBinding||granteeBinding.active!==true||granteeBinding.idPessoa!==g.granteePersonId||granteeBinding.bindingVersion!==g.granteeBindingVersion){
    return {authorized:false,reason:'GRANTEE_FUNCTION_INACTIVE',origin};
   }
  }
  const granteeSubject=get('memberAuthzSubjects/'+g.granteePersonId);
  if(granteeSubject||opts.requireServerIdentity===true){
   if(!granteeSubject||granteeSubject.active!==true||granteeSubject.authzEpoch!==g.granteeSubjectEpoch){
    return {authorized:false,reason:'GRANT_REVOKED',origin};
   }
  }

  // If linked to an advisor link with responsibleFunctionId (and not a justified presidential intervention),
  // verify it matches grantorFunctionId.
  if(g.grantKind==='ADVISOR_DELEGATION'&&granteeFn.responsibleFunctionId&&granteeFn.responsibleFunctionId!==g.grantorFunctionId&&!g.presidentialIntervention){
   return {authorized:false,reason:'RESPONSIBLE_DIRECTOR_MISMATCH',origin};
  }

  // If derived from a parent ADDITIONAL_GRANT, parent must still be active, non-suspended,
  // subdelegable, depth 0, assigned to grantor, and strict superset of child (PERM-15).
  let parentExpiresAt=expiresMs;
  if(g.sourceGrantId!==null){
   if(g.sourceGrantId===g.id)return {authorized:false,reason:'DELEGATION_CYCLE_FORBIDDEN',origin};
   const parent=get('memberExplicitGrants/'+g.sourceGrantId);
   if(!parent||!parent.active||parent.revokedAt!==null||parent.suspended===true||parent.subdelegable!==true){
    return {authorized:false,reason:'PARENT_GRANT_LOST',origin};
   }
   if(parent.schemaVersion===SCHEMA_V14){
    if(parent.grantKind!=='ADDITIONAL_GRANT'||parent.sourceGrantId!==null){
     return {authorized:false,reason:'SUBDELEGATION_DEPTH_EXCEEDED',origin};
    }
    if(parent.granteePersonId!==g.grantorPersonId||parent.granteeFunctionId!==g.grantorFunctionId){
     return {authorized:false,reason:'PARENT_GRANT_LOST',origin};
    }
    if(!isChildSubsetOfParent(g,parent)){
     return {authorized:false,reason:'SCOPE_EXCEEDS_GRANTOR',origin};
    }
    const parentEval=evaluateEffectiveDelegation(get,parent,now,{config:opts.config,_depth:depth+1});
    if(parentEval.authorized!==true){
     return {authorized:false,reason:'PARENT_GRANT_LOST',effectiveImmediately:true,origin};
    }
    parentExpiresAt=parentEval.expiresAt;
   }else if(toMillis(parent.expiresAt)<=now){
    return {authorized:false,reason:'PARENT_GRANT_LOST',origin};
   }else{
    parentExpiresAt=toMillis(parent.expiresAt);
   }
  }

  // Runtime check of requested capability / resource / action / fields against grant constraints.
  if(opts.capability){
   if(!g.capabilities.includes(opts.capability))return {authorized:false,reason:'CAPABILITY_DENIED',origin};
  }
  if(opts.resource&&g.targets&&g.targets.allowedResources.length>0){
   if(!g.targets.allowedResources.includes(opts.resource))return {authorized:false,reason:'RESOURCE_NOT_ASSIGNED',origin};
  }
  if(opts.action&&g.allowedActions&&g.allowedActions.length>0){
   if(!g.allowedActions.includes(opts.action))return {authorized:false,reason:'ACTION_NOT_ALLOWED',origin};
  }
  if(Array.isArray(opts.fields)&&opts.fields.length>0&&g.fieldMasks&&opts.capability&&g.fieldMasks[opts.capability]){
   if(!checkSubsetList(opts.fields,g.fieldMasks[opts.capability]))return {authorized:false,reason:'FIELD_NOT_ALLOWED',origin};
  }

  return {
   authorized:true,
   reason:null,
   origin,
   grantKind:g.grantKind,
   effectiveCapabilities:g.capabilities.slice(),
   effectiveScopes:g.targets?.targetScopeKeys?.length?g.targets.targetScopeKeys.slice():[effectiveAreaScope],
   expiresAt:Math.min(expiresMs,pilotExpiresAt,grantorEndExcl,granteeEndExcl,boardEndExcl,parentExpiresAt)
  };
 }

 return {
  SCHEMA_V14,
  SCHEMA_V13,
  GRANT_KINDS,
  GRANT_SCOPE_MODES,
  FORBIDDEN_DELEGATION_CAPABILITIES,
  DELEGABLE_CAPABILITIES_ACTIVE,
  CAPABILITY_AREA_RULES,
  FORBIDDEN_FIELD_TOKENS,
  liveCommandsEnabled:false,
  validateV14Contract,
  evaluateEffectiveDelegation,
  isChildSubsetOfParent
 };
}
