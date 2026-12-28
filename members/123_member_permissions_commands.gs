// CAMP-08 (Onda 2C.1-B): Canonical grant, delegation, suspension, restoration,
// revocation, impact preview, advisory transition confirmation, and O(1) effective
// permissions reader. Inerte/fail-closed unless memberPermissionsControl/current
// is explicitly enabled for the active environment.
function f4MemberPermissionsCommands_(){
 const C=f4Core_(),F=f4Firestore_(),K=f4MemberAuthzContracts_(),G=f4MemberGrantDelegationInterface_(),A=f4MemberAuthz_(),Adv=f4AdvisoryTransition_(),N=K.need;
 const CONTROL='memberPermissionsControl/current';
 const TYPE='members.permissions.manage';
 const HISTORY_PATH='memberPermissionHistory/current';
 const RECEIPT_PREFIX='memberPermissionReceipts/';
 const AUDIT_PREFIX='memberPermissionAudit/';
 const GRANT_PREFIX='memberExplicitGrants/';
 const GRANTEE_IDX='memberExplicitGrantIndexes/';
 const GRANTOR_IDX='memberExplicitGrantGrantorIndexes/';
 const CHILD_IDX='memberExplicitGrantChildIndexes/';
 const ADVISORY_WIN_PREFIX='memberAdvisoryTransitions/';
 const CATALOG_PROPOSAL_PREFIX='institutionalRoleCompetencyCatalogProposals/';
 const CATALOG_PREFIX='institutionalRoleCompetencyCatalogs/';
 const ACTIONS=['GRANT_ISSUE','GRANT_SUSPEND','GRANT_RESTORE','GRANT_REVOKE','ADVISORY_TRANSITION_CONFIRM','ADVISORY_TRANSITION_DECLINE','ADVISORY_TRANSITION_EXPIRE','CATALOG_PROPOSE','CATALOG_ENACT','CATALOG_ROLLBACK'];
 const hash=v=>C.hash(F.encode(v)),hex=v=>typeof v==='string'&&/^[a-f0-9]{64}$/.test(v);
 const copy=v=>F.decode(F.encode(v));
 const fail=code=>{const e=new Error(code);e.code=code;throw e;};
 const safeText=(v,min,max)=>typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);

 function control(get,config,identity,now,admit=true,inspection=false){
  C.destination(config);
  const c=get(CONTROL),actual=f4CommandExecutorId_();
  const executor=inspection&&actual==='CANONICAL_READ_ONLY'?(f4ExecutionEnvironment_().production?'CF_GEN2_PROD_V1':'CF_GEN2_DEV_EDIT_V1'):actual;
  N(c?.schemaVersion==='member-permissions-control-v1'&&c.projectId===config.projectId&&c.executor===executor&&c.appCheck?.mode==='REQUIRED'&&C.rev(c.revision)&&c.revision>0&&C.rev(c.epoch)&&c.epoch>0,'ACCESS_REVOKED');
  if(admit)N(c.enabled===true&&f4ServiceAvailability_().live(c,now),'PILOT_DISABLED');
  N(c.rateLimit?.windowMs===3600000&&Number.isInteger(c.rateLimit.maxAdmissions)&&c.rateLimit.maxAdmissions>0&&c.rateLimit.maxAdmissions<=120,'ACCESS_REVOKED');
  N(now<identity.expiresAt,'ACCESS_REVOKED');
  return c;
 }

 function identifyCaller(get,identity,now){
  const a=A.identify(get,identity.uid,now);
  return {
   identified:a,
   personId:a.binding.idPessoa,
   uid:identity.uid,
   state:a.state.state,
   currentFunctions:a.derived.currentFunctions||[],
   currentDirectors:a.derived.currentDirectors||[]
  };
 }

 function resolveGrantorAuthority(get,caller,opts,now){
  // Caller may hold multiple functions (accumulation): pick the specific matching function or fail.
  const fns=caller.currentDirectors.filter(f=>!opts.boardId||f.idDiretoria===opts.boardId);
  if(opts.grantorFunctionId){
   const chosen=fns.find(f=>f.idVigencia===opts.grantorFunctionId);
   if(!chosen)fail('AUTHORIZATION_DENIED');
   return chosen;
  }
  if(opts.preferPresidential){
   const pres=fns.find(f=>f.roleKey==='PRESIDENTE');
   if(pres)return pres;
   const vice=fns.find(f=>f.roleKey==='VICE_PRESIDENTE');
   if(vice){
    if(typeof f4PresidentialAuthority_!=='function')fail('PRESIDENTIAL_SUBSTITUTION_REQUIRED');
    const pa=f4PresidentialAuthority_().resolve(get,caller.personId,vice.idDiretoria,now,{allowQuery:false,requireBoard:true,requireReason:true});
    if(pa.authorized===true&&['VICE_PRESIDENTE_SUBSTITUICAO','VICE_PRESIDENTE_VACANCIA'].includes(pa.kind))return vice;
    fail('PRESIDENTIAL_SUBSTITUTION_REQUIRED');
   }
   fail('PRESIDENT_REQUIRED');
  }
  if(opts.targetAreaScopeKey){
   const match=fns.find(f=>f.scopeKey===opts.targetAreaScopeKey);
   if(match)return match;
  }
  if(fns.length===1)return fns[0];
  fail('AUTHORIZATION_DENIED');
 }

 function isPresidentOrActiveSubstitute(get,caller,boardId,now){
  const pres=caller.currentDirectors.find(f=>f.roleKey==='PRESIDENTE'&&(!boardId||f.idDiretoria===boardId));
  if(pres)return {ok:true,fn:pres,substituted:false};
  const vice=caller.currentDirectors.find(f=>f.roleKey==='VICE_PRESIDENTE'&&(!boardId||f.idDiretoria===boardId));
  if(vice&&typeof f4PresidentialAuthority_==='function'){
   const pa=f4PresidentialAuthority_().resolve(get,caller.personId,vice.idDiretoria,now,{allowQuery:false,requireBoard:true,requireReason:true});
   if(pa.authorized===true&&['VICE_PRESIDENTE_SUBSTITUICAO','VICE_PRESIDENTE_VACANCIA'].includes(pa.kind)){
    return {ok:true,fn:vice,substituted:true};
   }
  }
  return {ok:false,fn:null,substituted:false};
 }

 function canManageGrant(get,caller,g,now,presidentialJustification){
  if(g.grantorPersonId===caller.personId&&caller.currentDirectors.some(f=>f.idVigencia===g.grantorFunctionId)){
   return {ok:true,role:'GRANTOR',fnId:g.grantorFunctionId,viaPresidentialIntervention:false};
  }
  // Current director of the target area on the same board may suspend/restore/revoke area grants.
  const targetArea=g.targetAreaScopeKey||(Array.isArray(g.scopeKeys)?g.scopeKeys[0]:null);
  const areaDir=caller.currentDirectors.find(f=>f.idDiretoria===g.boardId&&f.scopeKey===targetArea);
  if(areaDir)return {ok:true,role:'AREA_DIRECTOR',fnId:areaDir.idVigencia,viaPresidentialIntervention:false};
  // President (or formally substituting Vice) may intervene with justification.
  const pres=isPresidentOrActiveSubstitute(get,caller,g.boardId,now);
  if(pres.ok){
   if(!safeText(presidentialJustification||'',10,500))fail('PRESIDENTIAL_INTERVENTION_JUSTIFICATION_REQUIRED');
   return {ok:true,role:pres.fn.roleKey,fnId:pres.fn.idVigencia,viaPresidentialIntervention:true};
  }
  return {ok:false};
 }

 function readIndex(get,prefix,key){
  const doc=get(prefix+key);
  if(!doc)return {schemaVersion:'member-explicit-grant-index-v1',id:key,revision:0,grantIds:[]};
  N(doc.schemaVersion==='member-explicit-grant-index-v1'&&Array.isArray(doc.grantIds)&&doc.grantIds.length<=200,'SCHEMA_INVALID');
  return doc;
 }
 function addToIndex(get,prefix,key,grantId){
  const idx=readIndex(get,prefix,key);
  const nextIds=idx.grantIds.includes(grantId)?idx.grantIds:[...idx.grantIds,grantId];
  N(nextIds.length<=200,'SCOPE_TOO_LARGE');
  return {path:prefix+key,kind:'set',data:{schemaVersion:'member-explicit-grant-index-v1',id:key,revision:idx.revision+1,grantIds:nextIds}};
 }
 function bumpSubject(get,personId,now){
  const path='memberAuthzSubjects/'+personId;
  const s=get(path);
  N(s&&s.active===true&&s.idPessoa===personId,'ACCESS_REVOKED');
  return {path,kind:'set',data:{...copy(s),revision:s.revision+1,authzEpoch:s.authzEpoch+1,updatedAt:F.Timestamp.fromMillis(now)}};
 }
 function bumpAuthorityControl(get){
  const path='memberAuthorityControl/MEMBERS';
  const ctrl=get(path);
  N(ctrl,'ACCESS_REVOKED');
  return {path,kind:'set',data:{...copy(ctrl),revision:ctrl.revision+1,readAuthzEpoch:(ctrl.readAuthzEpoch||0)+1}};
 }
 function bumpReaderControl(get){
  const path='portalReaderControl/current';
  const rc=get(path);
  if(rc&&rc.enabled===true){
   return {path,kind:'set',data:{...copy(rc),generation:(rc.generation||0)+1}};
  }
  return null;
 }

 function collectActiveChildren(get,grantId){
  const cidx=readIndex(get,CHILD_IDX,grantId);
  const out=[];
  for(const cid of cidx.grantIds){
   const cg=get(GRANT_PREFIX+cid);
   if(cg&&cg.schemaVersion===G.SCHEMA_V14&&cg.active===true&&cg.revokedAt===null)out.push(cg);
  }
  return out;
 }

 function hasActiveDuplicate(get,granteePersonId,candidate){
  const idx=readIndex(get,GRANTEE_IDX,granteePersonId);
  for(const gid of idx.grantIds){
   const ex=get(GRANT_PREFIX+gid);
   if(!ex||ex.schemaVersion!==G.SCHEMA_V14||ex.active!==true||ex.revokedAt!==null)continue;
   if(ex.granteePersonId!==granteePersonId||ex.granteeFunctionId!==candidate.granteeFunctionId)continue;
   const sameCaps=candidate.capabilities.some(c=>ex.capabilities.includes(c));
   if(!sameCaps)continue;
   const exRes=ex.targets?.allowedResources||[];
   const candRes=candidate.targets?.allowedResources||[];
   if(candRes.length===0||exRes.length===0||candRes.some(r=>exRes.includes(r)))return gid;
  }
  return null;
 }

 function prepareGrantIssue(get,caller,input,now,opId){
  const allowedKeys=['action','grantId','grantKind','approvalRef','grantorFunctionId','boardId','granteeUid','granteePersonId','granteeFunctionId','scopeKeys','targetAreaScopeKey','capabilities','subdelegable','sourceGrantId','grantScopeMode','scopeRef','targets','allowedActions','fieldMasks','expiresAt','singleUse','presidentialIntervention','temporaryBoardActRef','reauthorizedFromGrantId','reason'];
  const optionalSet=new Set(['grantorFunctionId','targetAreaScopeKey','sourceGrantId','grantScopeMode','scopeRef','targets','allowedActions','fieldMasks','singleUse','presidentialIntervention','temporaryBoardActRef','reauthorizedFromGrantId','reason']);
  for(const k of Object.keys(input))N(allowedKeys.includes(k),'COMMAND_PAYLOAD_INVALID');
  for(const k of ['action','grantId','grantKind','approvalRef','boardId','granteeUid','granteePersonId','granteeFunctionId','scopeKeys','capabilities','subdelegable','expiresAt'])N(Object.hasOwn(input,k),'COMMAND_PAYLOAD_INVALID');
  N(K.id(input.grantId)&&K.id(input.approvalRef)&&K.id(input.boardId)&&K.id(input.granteeUid)&&K.id(input.granteePersonId)&&K.id(input.granteeFunctionId),'COMMAND_PAYLOAD_INVALID');
  N(!get(GRANT_PREFIX+input.grantId),'OPERATION_CONFLICT');
  // Prevent self-grant / self-approval even under role accumulation (PERM-12).
  if(caller.personId===input.granteePersonId)fail('SELF_GRANT_FORBIDDEN');

  const isAdditional=input.grantKind==='ADDITIONAL_GRANT';
  const hasIntervention=Boolean(input.presidentialIntervention);
  const targetArea=input.targetAreaScopeKey||(input.presidentialIntervention?.areaScopeKey)||input.scopeKeys[0]||null;
  const grantorFn=resolveGrantorAuthority(get,caller,{
   boardId:input.boardId,
   grantorFunctionId:input.grantorFunctionId||null,
   preferPresidential:isAdditional||hasIntervention,
   targetAreaScopeKey:targetArea
  },now);
  if(hasIntervention){
   const pres=isPresidentOrActiveSubstitute(get,caller,input.boardId,now);
   if(!pres.ok)fail('PRESIDENT_REQUIRED');
   if(!safeText(input.presidentialIntervention.justification,10,500))fail('PRESIDENTIAL_INTERVENTION_JUSTIFICATION_REQUIRED');
  }
  const granteeBinding=get('memberAuthBindings/'+input.granteeUid);
  N(granteeBinding&&granteeBinding.active===true&&granteeBinding.idPessoa===input.granteePersonId,'GRANTEE_FUNCTION_INACTIVE');
  const granteeSubject=get('memberAuthzSubjects/'+input.granteePersonId);
  N(granteeSubject&&granteeSubject.active===true,'GRANTEE_FUNCTION_INACTIVE');

  const expiresMs=Number.isSafeInteger(input.expiresAt)?input.expiresAt:null;
  N(expiresMs!==null&&expiresMs>now,'COMMAND_PAYLOAD_INVALID');
  const scopeMode=input.grantScopeMode||'DATE';
  const singleUse=scopeMode==='SINGLE_USE'||input.singleUse===true;
  const sourceGrantId=input.sourceGrantId||null;
  const doc={
   schemaVersion:G.SCHEMA_V14,
   id:input.grantId,
   revision:1,
   active:true,
   grantKind:input.grantKind,
   origin:'PORTAL_PERMISSOES',
   approvalRef:input.approvalRef,
   grantorPersonId:caller.personId,
   grantorFunctionId:grantorFn.idVigencia,
   grantorRoleKey:grantorFn.roleKey,
   boardId:input.boardId,
   granteeUid:input.granteeUid,
   granteePersonId:input.granteePersonId,
   granteeFunctionId:input.granteeFunctionId,
   granteeBindingVersion:granteeBinding.bindingVersion,
   granteeSubjectEpoch:granteeSubject.authzEpoch,
   eligibleMemberStates:isAdditional?['MEMBRO_EFETIVO']:['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'],
   scopeKeys:input.scopeKeys,
   capabilities:input.capabilities,
   subdelegable:input.subdelegable===true,
   sourceGrantId,
   issuedAt:now,
   expiresAt:expiresMs,
   revokedAt:null,
   revokedReason:null,
   advisorConfirmationState:null,
   grantScopeMode:scopeMode,
   scopeRef:input.scopeRef||null,
   targetAreaScopeKey:targetArea,
   targets:input.targets||null,
   allowedActions:input.allowedActions||null,
   fieldMasks:input.fieldMasks||null,
   suspended:false,
   suspendedAt:null,
   suspendedByPersonId:null,
   suspendedReason:null,
   suspensionReturnConditions:null,
   singleUse,
   singleUseConsumedAt:null,
   singleUseOperationId:null,
   presidentialIntervention:input.presidentialIntervention||null,
   subdelegationDepth:sourceGrantId?1:0,
   temporaryBoardActRef:input.temporaryBoardActRef||null,
   reauthorizedFromGrantId:input.reauthorizedFromGrantId||null
  };
  G.validateV14Contract(doc);
  // Check real-time server-side eligibility using the canonical evaluator!
  const ev=G.evaluateEffectiveDelegation(p=>p===GRANT_PREFIX+doc.id?doc:get(p),doc,now,{requireServerIdentity:true,newlyReauthorizedByDirector:Boolean(input.reauthorizedFromGrantId)});
  if(ev.authorized!==true)fail(ev.reason||'AUTHORIZATION_DENIED');

  // Also reject duplicate active grants on same person/function/capability/target.
  const dupId=hasActiveDuplicate(get,doc.granteePersonId,doc);
  if(dupId)fail('GRANT_DUPLICATE_ACTIVE');

  return {
   doc,
   eval:ev,
   impact:{
    effect:'GRANT_ISSUE',
    grantId:doc.id,
    grantKind:doc.grantKind,
    granteePersonId:doc.granteePersonId,
    grantorPersonId:doc.grantorPersonId,
    grantorFunctionId:doc.grantorFunctionId,
    capabilities:doc.capabilities,
    targets:doc.targets,
    effectiveExpiresAt:ev.expiresAt,
    selfAccessPreserved:true,
    dependentGrantsAffected:[]
   }
  };
 }

 function prepareGrantSuspend(get,caller,input,now){
  C.exact(input,['action','grantId','expectedRevision','reason','returnConditions']);
  N(K.id(input.grantId)&&K.positive(input.expectedRevision)&&safeText(input.reason,10,300)&&safeText(input.returnConditions,5,300),'COMMAND_PAYLOAD_INVALID');
  const old=get(GRANT_PREFIX+input.grantId);
  N(old&&old.schemaVersion===G.SCHEMA_V14,'RESOURCE_NOT_FOUND');
  N(old.revision===input.expectedRevision,'REVISION_CONFLICT');
  if(!old.active||old.revokedAt!==null)fail('GRANT_REVOKED');
  if(old.suspended===true)fail('OPERATION_CONFLICT');
  const authz=canManageGrant(get,caller,old,now,input.reason);
  if(!authz.ok)fail('AUTHORIZATION_DENIED');
  const children=collectActiveChildren(get,old.id);
  const next={...copy(old),revision:old.revision+1,suspended:true,suspendedAt:now,suspendedByPersonId:caller.personId,suspendedReason:input.reason,suspensionReturnConditions:input.returnConditions};
  return {
   old,next,children,authz,
   impact:{
    effect:'GRANT_SUSPEND',
    grantId:old.id,
    granteePersonId:old.granteePersonId,
    capabilities:old.capabilities,
    advisorLinkPreserved:true,
    selfAccessPreserved:true,
    dependentGrantsAffected:children.map(c=>c.id)
   }
  };
 }

 function prepareGrantRestore(get,caller,input,now){
  C.exact(input,['action','grantId','expectedRevision','reason']);
  N(K.id(input.grantId)&&K.positive(input.expectedRevision)&&safeText(input.reason,10,300),'COMMAND_PAYLOAD_INVALID');
  const old=get(GRANT_PREFIX+input.grantId);
  N(old&&old.schemaVersion===G.SCHEMA_V14,'RESOURCE_NOT_FOUND');
  N(old.revision===input.expectedRevision,'REVISION_CONFLICT');
  // Never restore revoked or expired grants (PERM-16).
  if(!old.active||old.revokedAt!==null)fail('GRANT_NOT_RESTORABLE');
  if(now>=old.expiresAt)fail('GRANT_EXPIRED');
  if(old.suspended!==true)fail('OPERATION_CONFLICT');
  const authz=canManageGrant(get,caller,old,now,input.reason);
  if(!authz.ok)fail('AUTHORIZATION_DENIED');
  const currentSubject=get('memberAuthzSubjects/'+old.granteePersonId);
  N(currentSubject&&currentSubject.active===true,'GRANTEE_FUNCTION_INACTIVE');
  const next={...copy(old),revision:old.revision+1,granteeSubjectEpoch:currentSubject.authzEpoch,suspended:false,suspendedAt:null,suspendedByPersonId:null,suspendedReason:null,suspensionReturnConditions:null};
  // Full re-verification of grantor, grantee, board, parent, and epochs before restoring!
  const ev=G.evaluateEffectiveDelegation(p=>p===GRANT_PREFIX+next.id?next:get(p),next,now,{requireServerIdentity:true});
  if(ev.authorized!==true)fail(ev.reason||'GRANT_NOT_RESTORABLE');
  return {
   old,next,eval:ev,authz,
   impact:{
    effect:'GRANT_RESTORE',
    grantId:old.id,
    granteePersonId:old.granteePersonId,
    capabilities:old.capabilities,
    effectiveExpiresAt:ev.expiresAt,
    selfAccessPreserved:true,
    dependentGrantsAffected:[]
   }
  };
 }

 function prepareGrantRevoke(get,caller,input,now){
  C.exact(input,['action','grantId','expectedRevision','reason']);
  N(K.id(input.grantId)&&K.positive(input.expectedRevision)&&safeText(input.reason,10,300),'COMMAND_PAYLOAD_INVALID');
  const old=get(GRANT_PREFIX+input.grantId);
  N(old&&old.schemaVersion===G.SCHEMA_V14,'RESOURCE_NOT_FOUND');
  N(old.revision===input.expectedRevision,'REVISION_CONFLICT');
  if(!old.active||old.revokedAt!==null)fail('GRANT_REVOKED');
  const authz=canManageGrant(get,caller,old,now,input.reason);
  if(!authz.ok)fail('AUTHORIZATION_DENIED');
  const children=collectActiveChildren(get,old.id);
  const next={...copy(old),revision:old.revision+1,active:false,revokedAt:now,revokedReason:input.reason.slice(0,80)};
  const nextChildren=children.map(cg=>({...copy(cg),revision:cg.revision+1,active:false,revokedAt:now,revokedReason:'PARENT_GRANT_REVOKED'}));
  return {
   old,next,children,nextChildren,authz,
   impact:{
    effect:'GRANT_REVOKE',
    grantId:old.id,
    granteePersonId:old.granteePersonId,
    capabilities:old.capabilities,
    advisorLinkPreserved:true,
    selfAccessPreserved:true,
    dependentGrantsAffected:children.map(c=>c.id)
   }
  };
 }

 function prepareAdvisoryTransition(get,caller,input,now){
  C.exact(input,['action','transitionId','expectedRevision','justification']);
  N(K.id(input.transitionId)&&K.rev(input.expectedRevision),'COMMAND_PAYLOAD_INVALID');
  N(input.justification===null||(typeof input.justification==='string'&&input.justification.length<=500),'COMMAND_PAYLOAD_INVALID');
  const win=get(ADVISORY_WIN_PREFIX+input.transitionId);
  N(win,'RESOURCE_NOT_FOUND');
  N((win.revision||1)===input.expectedRevision,'REVISION_CONFLICT');
  const act=input.action==='ADVISORY_TRANSITION_CONFIRM'?'CONFIRM':input.action==='ADVISORY_TRANSITION_DECLINE'?'DECLINE':'EXPIRE';
  const pres=isPresidentOrActiveSubstitute(get,caller,win.boardId,now);
  const next=Adv.resolveAdvisorConfirmation(win,act,{personId:caller.personId,isPresident:pres.ok,justification:input.justification||''},now);
  return {
   old:win,
   next:{...next,revision:(win.revision||1)+1},
   impact:{
    effect:input.action,
    transitionId:input.transitionId,
    state:next.state,
    linkPreserved:next.linkPreserved,
    restoredPermissions:[],
    selfAccessPreserved:true
   }
  };
 }

 function prepareCatalogPropose(get,caller,input,now){
  const Cat=f4RoleCompetencyCatalog_();
  C.exact(input,['action','proposalId','currentVersionId','targetVersionId','normativeBasis','effectiveFrom','expiresAt','reason','proposedRoles']);
  N(K.id(input.proposalId)&&K.id(input.currentVersionId)&&K.id(input.targetVersionId),'COMMAND_PAYLOAD_INVALID');
  N(caller.currentDirectors.some(f=>['PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey)),'AUTHORIZATION_DENIED');
  N(!get(CATALOG_PROPOSAL_PREFIX+input.proposalId),'OPERATION_CONFLICT');
  const currentCatalog=get(CATALOG_PREFIX+input.currentVersionId);
  N(currentCatalog,'RESOURCE_NOT_FOUND');
  const proposal={schemaVersion:'role-competency-proposal-v1',proposalId:input.proposalId,status:'PROPOSED',proposedByPersonId:caller.personId,boardDecisionRef:null,normativeBasis:input.normativeBasis,effectiveFrom:input.effectiveFrom,reason:input.reason,targetVersionId:input.targetVersionId,proposedRoles:input.proposedRoles,expiresAt:input.expiresAt};
  const checked=Cat.validateCollegialProposal(proposal,currentCatalog,now);
  return {old:null,next:{...proposal,revision:1,createdAt:now,diff:checked.diff},impact:{effect:'CATALOG_PROPOSE',proposalId:input.proposalId,entersIntoForceAlone:false,...checked.impactSummary}};
 }

 function prepareCatalogEnact(get,caller,input,now){
  const Cat=f4RoleCompetencyCatalog_();
  C.exact(input,['action','proposalId','expectedRevision','currentVersionId','boardDecisionRef','normativeRef']);
  N(K.id(input.proposalId)&&K.positive(input.expectedRevision)&&K.id(input.currentVersionId)&&K.id(input.boardDecisionRef)&&K.id(input.normativeRef),'COMMAND_PAYLOAD_INVALID');
  const pres=isPresidentOrActiveSubstitute(get,caller,null,now);
  const isAdmin=caller.currentDirectors.some(f=>f.roleKey==='DIRETOR_ADMINISTRATIVO');
  N(pres.ok||isAdmin,'AUTHORIZATION_DENIED');
  const stored=get(CATALOG_PROPOSAL_PREFIX+input.proposalId);
  N(stored&&stored.revision===input.expectedRevision,'REVISION_CONFLICT');
  N(!get(CATALOG_PREFIX+stored.targetVersionId),'OPERATION_CONFLICT');
  const currentCatalog=get(CATALOG_PREFIX+input.currentVersionId);
  N(currentCatalog,'RESOURCE_NOT_FOUND');
  const proposalForEnact={
   schemaVersion:stored.schemaVersion,proposalId:stored.proposalId,status:'APPROVED_BY_BOARD',
   proposedByPersonId:stored.proposedByPersonId,boardDecisionRef:input.boardDecisionRef,
   normativeBasis:stored.normativeBasis,effectiveFrom:stored.effectiveFrom,reason:stored.reason,
   targetVersionId:stored.targetVersionId,proposedRoles:stored.proposedRoles,expiresAt:stored.expiresAt
  };
  const enacted=Cat.buildEnactedCatalogVersion(proposalForEnact,currentCatalog,{enactedByPersonId:caller.personId,approvalRef:input.boardDecisionRef,normativeRef:input.normativeRef},now);
  return {old:stored,nextCatalog:enacted.catalog,nextProposal:{...copy(stored),status:'ENACTED',boardDecisionRef:input.boardDecisionRef,revision:stored.revision+1,enactedAt:now},impact:{effect:'CATALOG_ENACT',proposalId:input.proposalId,versionId:enacted.catalog.versionId,revision:enacted.catalog.revision,diff:enacted.audit.diff,effectiveFrom:stored.effectiveFrom,reactivatesExpiredDelegations:false}};
 }

 function prepareCatalogRollback(get,caller,input,now){
  const Cat=f4RoleCompetencyCatalog_();
  C.exact(input,['action','currentVersionId','rollbackToVersionId','newVersionId','boardDecisionRef','normativeRef','reason']);
  N(K.id(input.currentVersionId)&&K.id(input.rollbackToVersionId)&&K.id(input.newVersionId)&&K.id(input.boardDecisionRef)&&K.id(input.normativeRef),'COMMAND_PAYLOAD_INVALID');
  const pres=isPresidentOrActiveSubstitute(get,caller,null,now);
  const isAdmin=caller.currentDirectors.some(f=>f.roleKey==='DIRETOR_ADMINISTRATIVO');
  N(pres.ok||isAdmin,'AUTHORIZATION_DENIED');
  N(!get(CATALOG_PREFIX+input.newVersionId),'OPERATION_CONFLICT');
  const currentCatalog=get(CATALOG_PREFIX+input.currentVersionId);
  const targetPrior=get(CATALOG_PREFIX+input.rollbackToVersionId);
  N(currentCatalog&&targetPrior,'RESOURCE_NOT_FOUND');
  const rolled=Cat.buildRollbackCatalogVersion(targetPrior,currentCatalog,{newVersionId:input.newVersionId,enactedByPersonId:caller.personId,boardDecisionRef:input.boardDecisionRef,normativeRef:input.normativeRef,reason:input.reason},now);
  return {old:currentCatalog,nextCatalog:rolled.catalog,rollbackMetadata:rolled.rollbackMetadata,impact:{effect:'CATALOG_ROLLBACK',versionId:rolled.catalog.versionId,revision:rolled.catalog.revision,rolledBackFromVersionId:currentCatalog.versionId,rolledBackToVersionId:targetPrior.versionId,reactivatesExpiredDelegations:false,diff:rolled.rollbackMetadata.diff}};
 }

 function preview(tx,o,input){
  N(input&&typeof input==='object'&&ACTIONS.includes(input.action),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=o.clock();
  const c=control(get,o.config,o.identity,now,true,false);
  const caller=identifyCaller(get,o.identity,now);
  let prepared;
  if(input.action==='GRANT_ISSUE')prepared=prepareGrantIssue(get,caller,input,now,o.operationId||null);
  else if(input.action==='GRANT_SUSPEND')prepared=prepareGrantSuspend(get,caller,input,now);
  else if(input.action==='GRANT_RESTORE')prepared=prepareGrantRestore(get,caller,input,now);
  else if(input.action==='GRANT_REVOKE')prepared=prepareGrantRevoke(get,caller,input,now);
  else if(input.action==='CATALOG_PROPOSE')prepared=prepareCatalogPropose(get,caller,input,now);
  else if(input.action==='CATALOG_ENACT')prepared=prepareCatalogEnact(get,caller,input,now);
  else if(input.action==='CATALOG_ROLLBACK')prepared=prepareCatalogRollback(get,caller,input,now);
  else prepared=prepareAdvisoryTransition(get,caller,input,now);
  const documentHash=hash({control:{revision:c.revision,epoch:c.epoch},input,prepared:prepared.impact,oldRev:prepared.old?.revision||0});
  return {
   action:input.action,
   impact:prepared.impact,
   documentHash,
   epoch:c.epoch,
   controlRevision:c.revision,
   validUntil:Math.min(o.identity.expiresAt,f4ServiceAvailability_().bound(c,now+60000))
  };
 }

 function digest(config,uid,r){
  return hash({projectId:config.projectId,ownerUid:uid,commandType:TYPE,...r});
 }

 function status(tx,o,key){
  C.exact(key,['operationId','digest']);
  N(C.op(key.operationId)&&hex(key.digest),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data();
  const c=control(get,o.config,o.identity,o.clock(),false,false);
  const r=get(RECEIPT_PREFIX+key.operationId),owner=get('commandExecutorOwners/'+key.operationId);
  if(!r){
   N(!owner,'RECONCILIATION_REQUIRED');
   return {state:'NOT_ADMITTED',operationId:key.operationId};
  }
  N(r.ownerUid===o.identity.uid&&r.digest===key.digest&&r.projectId===o.config.projectId&&r.executor===c.executor&&r.state==='COMPLETED'&&owner?.ownerUid===r.ownerUid&&owner.digest===r.digest&&owner.executor===r.executor&&owner.commandType===TYPE,'ACCESS_REVOKED');
  return r.result;
 }

 function execute(tx,o,r){
  C.exact(r,['operationId','input','documentHash','epoch','controlRevision','validUntil','digest']);
  N(C.op(r.operationId)&&hex(r.digest)&&hex(r.documentHash),'COMMAND_PAYLOAD_INVALID');
  const {digest:given,...semantic}=r;
  N(given===digest(o.config,o.identity.uid,semantic),'OPERATION_CONFLICT');
  const get=p=>tx.get(p).data(),now=o.clock();
  if(get(RECEIPT_PREFIX+r.operationId))return status(tx,o,{operationId:r.operationId,digest:r.digest});
  const c=control(get,o.config,o.identity,now,true,false);
  const q=preview(tx,o,r.input);
  N(r.documentHash===q.documentHash&&r.epoch===c.epoch&&r.controlRevision===c.revision,'REVISION_CONFLICT');
  N(Number.isSafeInteger(r.validUntil)&&now<r.validUntil&&r.validUntil<=now+60000,'ACCESS_REVOKED');
  for(const prefix of ['commandExecutorOwners','commandRequests','commandReceipts','commandLedger','memberPermissionAudit'])N(!get(prefix+'/'+r.operationId),'OPERATION_CONFLICT');
  const ratePath='memberPermissionRate/'+C.hash(o.identity.uid).slice(0,32),oldRate=get(ratePath),start=Math.floor(now/3600000)*3600000,count=oldRate?.windowStart===start?oldRate.count:0;
  N(Number.isInteger(count)&&count>=0&&count<c.rateLimit.maxAdmissions,'PILOT_LIMIT_REACHED');

  const caller=identifyCaller(get,o.identity,now);
  const sourceWrites=[],technicalWrites=[];
  let targetId=null,touchedSubjects=new Set(),resultExtra={},beforeDoc=null,afterDoc=null;

  if(r.input.action==='GRANT_ISSUE'){
   const p=prepareGrantIssue(get,caller,r.input,now,r.operationId);
   targetId=p.doc.id;afterDoc=p.doc;
   // Update grantee subject epoch in the same transaction so any stale cache is invalidated immediately;
   // bind the new grant document to the bumped epoch so it is immediately usable!
   const subjWrite=bumpSubject(get,p.doc.granteePersonId,now);
   p.doc.granteeSubjectEpoch=subjWrite.data.authzEpoch;
   sourceWrites.push({path:GRANT_PREFIX+p.doc.id,kind:'set',data:p.doc});
   sourceWrites.push(addToIndex(get,GRANTEE_IDX,p.doc.granteePersonId,p.doc.id));
   sourceWrites.push(addToIndex(get,GRANTOR_IDX,p.doc.grantorFunctionId,p.doc.id));
   if(p.doc.sourceGrantId)sourceWrites.push(addToIndex(get,CHILD_IDX,p.doc.sourceGrantId,p.doc.id));
   technicalWrites.push(subjWrite);
   technicalWrites.push(bumpAuthorityControl(get));
   resultExtra={grantId:p.doc.id,revision:1,effectiveExpiresAt:p.eval.expiresAt,granteeSubjectEpoch:subjWrite.data.authzEpoch};
  }else if(r.input.action==='GRANT_SUSPEND'){
   const p=prepareGrantSuspend(get,caller,r.input,now);
   targetId=p.next.id;beforeDoc=p.old;afterDoc=p.next;
   sourceWrites.push({path:GRANT_PREFIX+p.next.id,kind:'set',data:p.next});
   touchedSubjects.add(p.next.granteePersonId);
   for(const ch of p.children)touchedSubjects.add(ch.granteePersonId);
   resultExtra={grantId:p.next.id,revision:p.next.revision,suspended:true,dependentGrantsAffected:p.children.map(x=>x.id)};
  }else if(r.input.action==='GRANT_RESTORE'){
   const p=prepareGrantRestore(get,caller,r.input,now);
   targetId=p.next.id;beforeDoc=p.old;afterDoc=p.next;
   const subjWrite=bumpSubject(get,p.next.granteePersonId,now);
   p.next.granteeSubjectEpoch=subjWrite.data.authzEpoch;
   sourceWrites.push({path:GRANT_PREFIX+p.next.id,kind:'set',data:p.next});
   technicalWrites.push(subjWrite);
   technicalWrites.push(bumpAuthorityControl(get));
   resultExtra={grantId:p.next.id,revision:p.next.revision,suspended:false,effectiveExpiresAt:p.eval.expiresAt};
  }else if(r.input.action==='GRANT_REVOKE'){
   const p=prepareGrantRevoke(get,caller,r.input,now);
   targetId=p.next.id;beforeDoc=p.old;afterDoc=p.next;
   sourceWrites.push({path:GRANT_PREFIX+p.next.id,kind:'set',data:p.next});
   touchedSubjects.add(p.next.granteePersonId);
   for(const cg of p.nextChildren){
    sourceWrites.push({path:GRANT_PREFIX+cg.id,kind:'set',data:cg});
    touchedSubjects.add(cg.granteePersonId);
   }
   resultExtra={grantId:p.next.id,revision:p.next.revision,revoked:true,dependentGrantsAffected:p.nextChildren.map(x=>x.id)};
  }else if(r.input.action==='CATALOG_PROPOSE'){
   const p=prepareCatalogPropose(get,caller,r.input,now);
   targetId=r.input.proposalId;afterDoc=p.next;
   sourceWrites.push({path:CATALOG_PROPOSAL_PREFIX+targetId,kind:'set',data:p.next});
   resultExtra={proposalId:targetId,status:'PROPOSED',entersIntoForceAlone:false};
  }else if(r.input.action==='CATALOG_ENACT'){
   const p=prepareCatalogEnact(get,caller,r.input,now);
   targetId=p.nextCatalog.versionId;beforeDoc=p.old;afterDoc=p.nextCatalog;
   sourceWrites.push({path:CATALOG_PREFIX+targetId,kind:'set',data:p.nextCatalog});
   sourceWrites.push({path:CATALOG_PROPOSAL_PREFIX+r.input.proposalId,kind:'set',data:p.nextProposal});
   resultExtra={versionId:targetId,revision:p.nextCatalog.revision,proposalId:r.input.proposalId,reactivatesExpiredDelegations:false};
  }else if(r.input.action==='CATALOG_ROLLBACK'){
   const p=prepareCatalogRollback(get,caller,r.input,now);
   targetId=p.nextCatalog.versionId;beforeDoc=p.old;afterDoc=p.nextCatalog;
   sourceWrites.push({path:CATALOG_PREFIX+targetId,kind:'set',data:p.nextCatalog});
   resultExtra={versionId:targetId,revision:p.nextCatalog.revision,rolledBackToVersionId:r.input.rollbackToVersionId,reactivatesExpiredDelegations:false};
  }else{
   const p=prepareAdvisoryTransition(get,caller,r.input,now);
   targetId=r.input.transitionId;beforeDoc=p.old;afterDoc=p.next;
   sourceWrites.push({path:ADVISORY_WIN_PREFIX+targetId,kind:'set',data:p.next});
   resultExtra={transitionId:targetId,state:p.next.state,linkPreserved:p.next.linkPreserved,restoredPermissions:[]};
  }

  if(touchedSubjects.size>0){
   for(const pid of [...touchedSubjects].sort())technicalWrites.push(bumpSubject(get,pid,now));
   technicalWrites.push(bumpAuthorityControl(get));
  }

  const hist=get(HISTORY_PATH)||{schemaVersion:'member-permission-history-v1',events:[]};
  N(Array.isArray(hist.events)&&hist.events.length<500,'SCOPE_TOO_LARGE');
  const event={operationId:r.operationId,action:r.input.action,targetId,actorPersonId:caller.personId,reason:r.input.reason||r.input.justification||null,at:now};
  sourceWrites.push({path:HISTORY_PATH,kind:'set',data:{schemaVersion:'member-permission-history-v1',events:[...hist.events,event]}});

  const result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,targetId,at:now,...resultExtra};
  const receipt={schemaVersion:'member-permission-receipt-v1',projectId:o.config.projectId,executor:c.executor,ownerUid:o.identity.uid,operationId:r.operationId,digest:r.digest,epoch:c.epoch,commandType:TYPE,action:r.input.action,state:'COMPLETED',result,at:now};
  technicalWrites.push(
   {path:ratePath,kind:'set',data:{windowStart:start,count:count+1}},
   {path:'commandExecutorOwners/'+r.operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'MEMBERS_PERMISSIONS_MANAGE',operationId:r.operationId,commandType:TYPE,activityId:GRANT_PREFIX+targetId,ownerUid:o.identity.uid,digest:r.digest,executor:c.executor,epoch:c.epoch,createdAt:F.Timestamp.fromMillis(now)}},
   {path:RECEIPT_PREFIX+r.operationId,kind:'set',data:receipt},
   {path:AUDIT_PREFIX+r.operationId,kind:'set',data:{...receipt,...event,before:beforeDoc,after:afterDoc}}
  );

  const allWrites=[...sourceWrites,...technicalWrites];
  if(typeof o.sealWrites==='function')o.sealWrites(allWrites);
  for(const w of allWrites)tx.set(w.path,w.data);
  return result;
 }

 function summarizeGrant(get,g,now){
  let evaluation={authorized:false,reason:'LEGACY_V13',origin:'EXPLICIT_INDIVIDUAL_GRANT',expiresAt:null};
  if(g.schemaVersion===G.SCHEMA_V14){
   try{evaluation=G.evaluateEffectiveDelegation(get,g,now,{requireServerIdentity:false});}
   catch(e){evaluation={authorized:false,reason:e.code||'INVALID',origin:g.grantKind,expiresAt:null};}
  }else if(g.active&&g.schemaVersion===G.SCHEMA_V13){
   const exp=g.expiresAt?.toMillis?g.expiresAt.toMillis():g.expiresAt;
   evaluation={authorized:now<exp,reason:now<exp?null:'GRANT_EXPIRED',origin:'EXPLICIT_INDIVIDUAL_GRANT',expiresAt:exp};
  }
  return {
   id:g.id,
   schemaVersion:g.schemaVersion,
   revision:g.revision,
   grantKind:g.grantKind||'EXPLICIT_V13',
   origin:evaluation.origin,
   active:g.active===true,
   suspended:g.suspended===true,
   revokedAt:g.revokedAt||null,
   revokedReason:g.revokedReason||null,
   capabilities:g.capabilities||[],
   scopeKeys:g.scopeKeys||g.actorScopes||[],
   targets:g.targets||null,
   grantScopeMode:g.grantScopeMode||'DATE',
   singleUse:g.singleUse===true,
   singleUseConsumedAt:g.singleUseConsumedAt||null,
   grantorPersonId:g.grantorPersonId||null,
   grantorFunctionId:g.grantorFunctionId||null,
   granteePersonId:g.granteePersonId||g.idPessoa||null,
   granteeFunctionId:g.granteeFunctionId||null,
   sourceGrantId:g.sourceGrantId||null,
   expiresAt:g.expiresAt?.toMillis?g.expiresAt.toMillis():g.expiresAt,
   effectiveAuthorized:evaluation.authorized===true,
   effectiveReason:evaluation.reason||null,
   effectiveExpiresAt:evaluation.expiresAt||null
  };
 }

 function read(get,o,query){
  N(query&&typeof query==='object'&&['SELF','PERSON','HISTORY'].includes(query.view),'COMMAND_PAYLOAD_INVALID');
  const now=o.clock();
  control(get,o.config,o.identity,now,true,true);
  const caller=identifyCaller(get,o.identity,now);
  if(query.view==='SELF'){
   const idx=readIndex(get,GRANTEE_IDX,caller.personId);
   const grants=idx.grantIds.map(id=>get(GRANT_PREFIX+id)).filter(Boolean).map(g=>summarizeGrant(get,g,now));
   return {
    schemaVersion:'member-permissions-read-v1',
    view:'SELF',
    personId:caller.personId,
    state:caller.state,
    selfAccess:{origin:'SELF_ACCESS',active:true},
    automaticFunctions:caller.currentFunctions.map(f=>({idVigencia:f.idVigencia,roleKey:f.roleKey,group:f.group,scopeKey:f.scopeKey,boardId:f.idDiretoria,endDate:f.endDateReal||f.endDatePlanned,origin:'ACTIVE_ROLE_FUNCTION'})),
    grants
   };
  }
  const canInspectAll=caller.currentDirectors.some(f=>['PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey));
  if(query.view==='PERSON'){
   N(K.id(query.personId),'COMMAND_PAYLOAD_INVALID');
   const callerAreas=new Set(caller.currentDirectors.map(f=>f.scopeKey));
   N(canInspectAll||callerAreas.size>0,'AUTHORIZATION_DENIED');
   const idx=readIndex(get,GRANTEE_IDX,query.personId);
   const grants=idx.grantIds
    .map(id=>get(GRANT_PREFIX+id))
    .filter(Boolean)
    .filter(g=>canInspectAll||g.targetAreaScopeKey&&callerAreas.has(g.targetAreaScopeKey)||(g.scopeKeys||[]).some(s=>callerAreas.has(s)))
    .map(g=>summarizeGrant(get,g,now));
   return {schemaVersion:'member-permissions-read-v1',view:'PERSON',personId:query.personId,grants};
  }
  N(canInspectAll||caller.currentDirectors.length>0,'AUTHORIZATION_DENIED');
  const hist=get(HISTORY_PATH)||{schemaVersion:'member-permission-history-v1',events:[]};
  return {schemaVersion:'member-permissions-read-v1',view:'HISTORY',events:hist.events.slice(-100)};
 }

 return {CONTROL,TYPE,GRANT_PREFIX,GRANTEE_IDX,GRANTOR_IDX,CHILD_IDX,HISTORY_PATH,ADVISORY_WIN_PREFIX,ACTIONS,control,preview,digest,status,execute,read,readIndex,summarizeGrant};
}
