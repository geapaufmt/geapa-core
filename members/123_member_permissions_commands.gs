// CAMP-08 (Onda 2C.1-B): Canonical grant, delegation, suspension, restoration,
// revocation, impact preview, advisory transition confirmation, and O(1) effective
// permissions reader. Inerte/fail-closed unless memberPermissionsControl/current
// is explicitly enabled for the active environment.
function f4MemberPermissionsCommands_(){
 const C=f4Core_(),F=f4Firestore_(),K=f4MemberAuthzContracts_(),G=f4MemberGrantDelegationInterface_(),A=f4MemberAuthz_(),Adv=f4AdvisoryTransition_(),N=K.need;
 const CONTROL='memberPermissionsControl/current';
 const TYPE='members.permissions.manage';
 const HISTORY_PATH='memberPermissionHistory/current';
 const HISTORY_EVENT_PREFIX='memberPermissionHistoryEvents/';
 const PREREG_DRAFT_PREFIX='memberPreRegistrationDrafts/';
 const PREREG_IDX='memberPreregDraftIndexes/';
 const PRESIDENCY_TASK_PREFIX='memberPresidencyTasks/';
 const PRESIDENCY_TASK_BOARD_IDX='memberPresidencyTaskIndexes/';
 const PRESIDENCY_TASK_ASSIGNEE_IDX='memberPresidencyTaskByAssigneeIndexes/';
 const RECEIPT_PREFIX='memberPermissionReceipts/';
 const AUDIT_PREFIX='memberPermissionAudit/';
 const GRANT_PREFIX='memberExplicitGrants/';
 const GRANTEE_IDX='memberExplicitGrantIndexes/';
 const GRANTOR_IDX='memberExplicitGrantGrantorIndexes/';
 const CHILD_IDX='memberExplicitGrantChildIndexes/';
 const ADVISORY_WIN_PREFIX='memberAdvisoryTransitions/';
 const ADVISORY_IDX_PREFIX='memberAdvisoryTransitionIndexes/';
 const CATALOG_PROPOSAL_PREFIX='institutionalRoleCompetencyCatalogProposals/';
 const CATALOG_PREFIX='institutionalRoleCompetencyCatalogs/';
 const CATALOG_INDEX_PATH='institutionalRoleCompetencyCatalogIndexes/current';
 const CATALOG_PROPOSAL_INDEX_PATH='institutionalRoleCompetencyCatalogProposalIndexes/current';
 const REQUEST_PREFIX='memberPermissionRequests/';
 const REQ_BY_PERSON_IDX='memberPermissionRequestIndexes/';
 const REQ_QUEUE_IDX='memberPermissionQueueIndexes/';
 const ACTIONS=['GRANT_ISSUE','GRANT_SUSPEND','GRANT_RESTORE','GRANT_REVOKE','ADVISORY_TRANSITION_CONFIRM','ADVISORY_TRANSITION_DECLINE','ADVISORY_TRANSITION_EXPIRE','PREREG_DRAFT_CREATE','PREREG_DRAFT_UPDATE','PREREG_DRAFT_REVIEW','PREREG_DRAFT_LINK','PRESIDENCY_TASK_ASSIGN','PRESIDENCY_TASK_ACK','CATALOG_PROPOSE','CATALOG_ENACT','CATALOG_ROLLBACK','REQUEST_CREATE','REQUEST_CANCEL','REQUEST_DECIDE'];
 const OPERATIONAL_CAPABILITY_AVAILABILITY={
  INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED:{operationalTargetAvailable:true,label:'Redigir minuta de ata comum atribuída',areaScopeKey:'ADMINISTRACAO'},
  PUBLIC_CONTENT_DRAFT_EDIT:{operationalTargetAvailable:true,label:'Editar rascunho de conteúdo público atribuído',areaScopeKey:'COMUNICACAO'},
  COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED:{operationalTargetAvailable:true,label:'Redigir e devolver rascunho de comunicado atribuído',areaScopeKey:'COMUNICACAO'},
  ACTIVITY_EXTENSAO_LOGISTICS:{operationalTargetAvailable:true,label:'Apoiar agenda e logística de atividade de Extensão',areaScopeKey:'EXTENSAO'},
  ACTIVITY_ATTENDANCE_ORDINARY_CALL:{operationalTargetAvailable:true,label:'Registrar chamada ordinária em atividade atribuída',areaScopeKey:'RECURSOS_HUMANOS'},
  MEMBERS_RH_PREREGISTRATION_PREP:{operationalTargetAvailable:true,label:'Preparar rascunho de pré-cadastro para conferência do RH',areaScopeKey:'RECURSOS_HUMANOS'},
  MEMBERS_RH_SELECTION_SUPPORT:{operationalTargetAvailable:false,label:'Apoiar processo seletivo e relatórios de frequência',areaScopeKey:'RECURSOS_HUMANOS',unavailabilityReason:'Módulo operacional de seleção ainda não expõe escrita delegada.'},
  FINANCE_OPERATIONAL_PREP:{operationalTargetAvailable:false,label:'Preparar registros e rascunhos financeiros',areaScopeKey:'FINANCAS',unavailabilityReason:'Módulo financeiro/bancário ainda não existe no Core.'},
  PRESIDENCY_ADVISORY_SUPPORT:{operationalTargetAvailable:true,label:'Apoiar tarefas e acompanhamento da Presidência',areaScopeKey:'PRESIDENCIA'}
 };
 const hash=v=>C.hash(F.encode(v)),hex=v=>typeof v==='string'&&/^[a-f0-9]{64}$/.test(v);
 const copy=v=>F.decode(F.encode(v));
 const fail=code=>{const e=new Error(code);e.code=code;throw e;};
 const safeText=(v,min,max)=>typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);

 function validatePilotScope(ps){
  N(ps&&typeof ps==='object'&&Object.getPrototypeOf(ps)===Object.prototype,'ACCESS_REVOKED');
  C.exact(ps,['pilotId','actorUids','targetPersonIds','allowedActions','allowedCapabilities','allowedResources','allowedBoardIds']);
  N(K.id(ps.pilotId),'ACCESS_REVOKED');
  N(Array.isArray(ps.actorUids)&&ps.actorUids.length>0&&ps.actorUids.length<=16&&new Set(ps.actorUids).size===ps.actorUids.length&&ps.actorUids.every(K.id),'ACCESS_REVOKED');
  N(Array.isArray(ps.targetPersonIds)&&ps.targetPersonIds.length>0&&ps.targetPersonIds.length<=16&&new Set(ps.targetPersonIds).size===ps.targetPersonIds.length&&ps.targetPersonIds.every(K.id),'ACCESS_REVOKED');
  N(Array.isArray(ps.allowedActions)&&ps.allowedActions.length>0&&new Set(ps.allowedActions).size===ps.allowedActions.length&&ps.allowedActions.every(a=>ACTIONS.includes(a)),'ACCESS_REVOKED');
  N(Array.isArray(ps.allowedCapabilities)&&ps.allowedCapabilities.length>0&&new Set(ps.allowedCapabilities).size===ps.allowedCapabilities.length&&ps.allowedCapabilities.every(cap=>G.DELEGABLE_CAPABILITIES_ACTIVE.includes(cap)),'ACCESS_REVOKED');
  const resOk=r=>typeof r==='string'&&/^[A-Za-z][A-Za-z0-9]*\/[A-Za-z0-9_-]{1,48}$/.test(r);
  N(Array.isArray(ps.allowedResources)&&ps.allowedResources.length<=32&&new Set(ps.allowedResources).size===ps.allowedResources.length&&ps.allowedResources.every(resOk),'ACCESS_REVOKED');
  N(Array.isArray(ps.allowedBoardIds)&&ps.allowedBoardIds.length<=4&&new Set(ps.allowedBoardIds).size===ps.allowedBoardIds.length&&ps.allowedBoardIds.every(K.id),'ACCESS_REVOKED');
  return ps;
 }
 function enforcePilotScopeForInput(get,ps,input){
  N(ps.allowedActions.includes(input.action),'PILOT_RESOURCE_DENIED');
  if(input.action==='GRANT_ISSUE'){
   N(ps.targetPersonIds.includes(input.granteePersonId),'PILOT_RESOURCE_DENIED');
   if(input.granteeUid)N(ps.actorUids.includes(input.granteeUid),'PILOT_RESOURCE_DENIED');
   if(ps.allowedBoardIds.length>0)N(ps.allowedBoardIds.includes(input.boardId),'PILOT_RESOURCE_DENIED');
   N(Array.isArray(input.capabilities)&&input.capabilities.every(cap=>ps.allowedCapabilities.includes(cap)),'PILOT_RESOURCE_DENIED');
   if(ps.allowedResources.length>0){
    N(Array.isArray(input.targets?.allowedResources)&&input.targets.allowedResources.length>0&&input.targets.allowedResources.every(r=>ps.allowedResources.includes(r)),'PILOT_RESOURCE_DENIED');
   }
  }else if(['GRANT_SUSPEND','GRANT_RESTORE','GRANT_REVOKE'].includes(input.action)){
   const ex=get(GRANT_PREFIX+input.grantId);
   if(ex){
    N(ps.targetPersonIds.includes(ex.granteePersonId)&&(!ex.pilotFence||ex.pilotFence.pilotId===ps.pilotId),'PILOT_RESOURCE_DENIED');
    N(ps.allowedBoardIds.length===0||ps.allowedBoardIds.includes(ex.boardId),'PILOT_RESOURCE_DENIED');
    N(Array.isArray(ex.capabilities)&&ex.capabilities.every(cap=>ps.allowedCapabilities.includes(cap)),'PILOT_RESOURCE_DENIED');
    if(ps.allowedResources.length>0){
     N(Array.isArray(ex.targets?.allowedResources)&&ex.targets.allowedResources.length>0&&ex.targets.allowedResources.every(res=>ps.allowedResources.includes(res)),'PILOT_RESOURCE_DENIED');
    }
   }
  }else if(input.action==='REQUEST_CREATE'){
   if(ps.allowedBoardIds.length>0)N(ps.allowedBoardIds.includes(input.boardId),'PILOT_RESOURCE_DENIED');
   N(Array.isArray(input.capabilities)&&input.capabilities.every(cap=>ps.allowedCapabilities.includes(cap)),'PILOT_RESOURCE_DENIED');
   if(ps.allowedResources.length>0){
    N(Array.isArray(input.targets?.allowedResources)&&input.targets.allowedResources.length>0&&input.targets.allowedResources.every(r=>ps.allowedResources.includes(r)),'PILOT_RESOURCE_DENIED');
   }
  }else if(input.action==='REQUEST_DECIDE'){
   const req=get(REQUEST_PREFIX+input.requestId);
   if(req)N(ps.targetPersonIds.includes(req.requesterPersonId),'PILOT_RESOURCE_DENIED');
  }
 }
 function control(get,config,identity,now,admit=true,inspection=false){
  C.destination(config);
  const c=get(CONTROL),actual=f4CommandExecutorId_();
  const executor=inspection&&actual==='CANONICAL_READ_ONLY'?(f4ExecutionEnvironment_().production?'CF_GEN2_PROD_V1':'CF_GEN2_DEV_EDIT_V1'):actual;
  N(c?.schemaVersion==='member-permissions-control-v1'&&c.projectId===config.projectId&&c.executor===executor&&c.appCheck?.mode==='REQUIRED'&&C.rev(c.revision)&&c.revision>0&&C.rev(c.epoch)&&c.epoch>0,'ACCESS_REVOKED');
  if(admit)N(c.enabled===true&&f4ServiceAvailability_().live(c,now),'PILOT_DISABLED');
  N(c.rateLimit?.windowMs===3600000&&Number.isInteger(c.rateLimit.maxAdmissions)&&c.rateLimit.maxAdmissions>0&&c.rateLimit.maxAdmissions<=120,'ACCESS_REVOKED');
  N(now<identity.expiresAt,'ACCESS_REVOKED');
  if(c.pilotScope!==undefined&&c.pilotScope!==null){
   validatePilotScope(c.pilotScope);
   N(c.pilotScope.actorUids.includes(identity.uid),'PILOT_DISABLED');
  }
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

 function prepareGrantIssue(get,caller,input,now,opId,o,pilotCtrl=null){
  const allowedKeys=['action','grantId','grantKind','approvalRef','grantorFunctionId','boardId','granteeUid','granteePersonId','granteeFunctionId','scopeKeys','targetAreaScopeKey','capabilities','subdelegable','sourceGrantId','grantScopeMode','scopeRef','targets','allowedActions','fieldMasks','expiresAt','singleUse','presidentialIntervention','temporaryBoardActRef','reauthorizedFromGrantId','reason'];
  const optionalSet=new Set(['grantorFunctionId','granteeUid','targetAreaScopeKey','sourceGrantId','grantScopeMode','scopeRef','targets','allowedActions','fieldMasks','singleUse','presidentialIntervention','temporaryBoardActRef','reauthorizedFromGrantId','reason']);
  for(const k of Object.keys(input))N(allowedKeys.includes(k),'COMMAND_PAYLOAD_INVALID');
  for(const k of ['action','grantId','grantKind','approvalRef','boardId','granteePersonId','granteeFunctionId','scopeKeys','capabilities','subdelegable','expiresAt'])N(Object.hasOwn(input,k),'COMMAND_PAYLOAD_INVALID');
  N(K.id(input.grantId)&&K.id(input.approvalRef)&&K.id(input.boardId)&&K.id(input.granteePersonId)&&K.id(input.granteeFunctionId),'COMMAND_PAYLOAD_INVALID');
  N(input.granteeUid===undefined||input.granteeUid===null||K.id(input.granteeUid),'COMMAND_PAYLOAD_INVALID');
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
  let resolvedGranteeUid=input.granteeUid||null;
  if(!resolvedGranteeUid){
   N(o&&o.config,'GRANTEE_FUNCTION_INACTIVE');
   const db=F.connect(o.config);
   const rows=db.query({collection:'memberAuthBindings',filters:[{field:'idPessoa',op:'EQUAL',value:input.granteePersonId}],order:[{field:'__name__',direction:'ASCENDING'}],limit:2});
   const activeRows=rows.filter(r=>r.data&&r.data.active===true&&r.data.idPessoa===input.granteePersonId);
   N(activeRows.length===1,'GRANTEE_FUNCTION_INACTIVE');
   resolvedGranteeUid=activeRows[0].data.uid||activeRows[0].path.split('/')[1];
   N(K.id(resolvedGranteeUid),'GRANTEE_FUNCTION_INACTIVE');
  }
  const granteeBinding=get('memberAuthBindings/'+resolvedGranteeUid);
  N(granteeBinding&&granteeBinding.active===true&&granteeBinding.idPessoa===input.granteePersonId,'GRANTEE_FUNCTION_INACTIVE');
  if(pilotCtrl?.pilotScope){
   N(pilotCtrl.pilotScope.actorUids.includes(resolvedGranteeUid),'PILOT_RESOURCE_DENIED');
   N(pilotCtrl.pilotScope.targetPersonIds.includes(input.granteePersonId),'PILOT_RESOURCE_DENIED');
  }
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
   granteeUid:resolvedGranteeUid,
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
   reauthorizedFromGrantId:input.reauthorizedFromGrantId||null,
   ...(pilotCtrl?.pilotScope?{pilotFence:{pilotId:pilotCtrl.pilotScope.pilotId,controlEpoch:pilotCtrl.epoch,controlRevision:pilotCtrl.revision,expiresAt:f4ServiceAvailability_().bound(pilotCtrl,expiresMs)}}:{})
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

 function preparePresidencyTaskAck(get,caller,input,now){
  C.exact(input,['action','taskId','expectedRevision']);
  N(K.id(input.taskId)&&K.positive(input.expectedRevision),'COMMAND_PAYLOAD_INVALID');
  const old=get(PRESIDENCY_TASK_PREFIX+input.taskId);
  N(old&&old.schemaVersion==='member-presidency-task-v1','RESOURCE_NOT_FOUND');
  N(old.revision===input.expectedRevision,'REVISION_CONFLICT');
  if(old.assigneePersonId!==caller.personId)fail('AUTHORIZATION_DENIED');
  N(old.status!=='ACKNOWLEDGED','OPERATION_CONFLICT');
  const next={...copy(old),revision:old.revision+1,status:'ACKNOWLEDGED',acknowledgedAt:now,acknowledgedByPersonId:caller.personId};
  return {old,next,impact:{effect:'PRESIDENCY_TASK_ACK',taskId:old.taskId,areaScopeKey:'PRESIDENCIA',grantsPresidentialPowers:false,selfAccessPreserved:true}};
 }

 function addToSimpleIndex(get,prefix,key,itemId,schemaVersion){
  const doc=get(prefix+key);
  const base=doc||{schemaVersion,id:key,revision:0,ids:[]};
  N(base.schemaVersion===schemaVersion&&Array.isArray(base.ids)&&base.ids.length<=200,'SCHEMA_INVALID');
  const nextIds=base.ids.includes(itemId)?base.ids:[...base.ids,itemId];
  N(nextIds.length<=200,'SCOPE_TOO_LARGE');
  return {path:prefix+key,kind:'set',data:{schemaVersion,id:key,revision:base.revision+1,ids:nextIds}};
 }
 function readSimpleIndex(get,prefix,key,schemaVersion){
  const doc=get(prefix+key);
  if(!doc)return {schemaVersion,id:key,revision:0,ids:[]};
  N(doc.schemaVersion===schemaVersion&&Array.isArray(doc.ids)&&doc.ids.length<=200,'SCHEMA_INVALID');
  return doc;
 }

 function prepareAdvisoryTransition(get,caller,input,now){
  C.exact(input,['action','transitionId','expectedRevision','justification']);
  N(K.id(input.transitionId)&&C.rev(input.expectedRevision),'COMMAND_PAYLOAD_INVALID');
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
    transitionState:next.state,
    linkPreserved:next.linkPreserved,
    restoredPermissions:[],
    selfAccessPreserved:true
   }
  };
 }

 function readCatalogIndex(get,path,schemaVersion){
  const doc=get(path);
  if(!doc)return {schemaVersion,id:'current',revision:0,ids:[]};
  N(doc.schemaVersion===schemaVersion&&Array.isArray(doc.ids)&&doc.ids.length<=100,'SCHEMA_INVALID');
  return doc;
 }
 function addToCatalogIndex(get,path,itemId,schemaVersion){
  const idx=readCatalogIndex(get,path,schemaVersion);
  const nextIds=idx.ids.includes(itemId)?idx.ids:[...idx.ids,itemId];
  N(nextIds.length<=100,'SCOPE_TOO_LARGE');
  return {path,kind:'set',data:{schemaVersion,id:'current',revision:idx.revision+1,ids:nextIds}};
 }
 // PERM-13: Require a REAL structured collegial deliberation (ZERO text-blob inference!).
 // Record in institutionalGovernanceDrafts/current MUST be ARCHIVED (minute) or APPROVED (board procedure)
 // AND carry catalogDecision { schemaVersion:'catalog-collegial-decision-v1', action, outcome:'APPROVED', ... }
 // matching the exact proposal/revision, sourceVersionId, targetVersionId, approvedContentHash, and vigência.
 function verifyCanonicalCatalogDecision(get,boardDecisionRef,expected){
  const gov=get('institutionalGovernanceDrafts/current');
  const rec=(gov?.records||[]).find(r=>r&&r.id===boardDecisionRef);
  if(!rec)fail('PROCEDURE_NOT_APPROVED');
  const isArchivedMinute=rec.minutes?.state==='ARCHIVED';
  const isApprovedProcedure=rec.kind==='BOARD_PROCEDURE'&&rec.procedure?.state==='APPROVED';
  if(!(isArchivedMinute||isApprovedProcedure))fail('PROCEDURE_NOT_APPROVED');
  const dec=rec.catalogDecision;
  if(!dec||dec.schemaVersion!=='catalog-collegial-decision-v1')fail('PROCEDURE_NOT_APPROVED');
  if(dec.outcome!=='APPROVED')fail('PROCEDURE_NOT_APPROVED');
  if(dec.action!==expected.action)fail('PROCEDURE_NOT_APPROVED');
  if(expected.action==='CATALOG_ENACT'){
   if(dec.proposalId!==expected.proposalId)fail('PROCEDURE_NOT_APPROVED');
   if(dec.proposalRevision!==expected.proposalRevision)fail('PROCEDURE_NOT_APPROVED');
   if(dec.sourceVersionId!==expected.sourceVersionId)fail('PROCEDURE_NOT_APPROVED');
   if(dec.targetVersionId!==expected.targetVersionId)fail('PROCEDURE_NOT_APPROVED');
   if(dec.approvedContentHash!==expected.approvedContentHash)fail('PROCEDURE_NOT_APPROVED');
   if(dec.effectiveFrom!==expected.effectiveFrom)fail('PROCEDURE_NOT_APPROVED');
   if(dec.expiresAt!==expected.expiresAt)fail('PROCEDURE_NOT_APPROVED');
  }else if(expected.action==='CATALOG_ROLLBACK'){
   if(dec.sourceVersionId!==expected.sourceVersionId)fail('PROCEDURE_NOT_APPROVED');
   if(dec.rollbackToVersionId!==expected.rollbackToVersionId)fail('PROCEDURE_NOT_APPROVED');
   if(dec.targetVersionId!==expected.targetVersionId)fail('PROCEDURE_NOT_APPROVED');
   if(dec.approvedContentHash!==expected.approvedContentHash)fail('PROCEDURE_NOT_APPROVED');
  }else{
   fail('PROCEDURE_NOT_APPROVED');
  }
  return {recordId:rec.id,kind:isArchivedMinute?'ARCHIVED_MINUTE':'APPROVED_BOARD_PROCEDURE',revision:rec.revision,outcome:dec.outcome,action:dec.action,approvedContentHash:dec.approvedContentHash};
 }
 function countAffectedHoldersForRoles(get,config,changedRoleKeys,allowedAreas){
  const out=[];
  if(!changedRoleKeys.length)return out;
  const db=F.connect(config);
  const root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
  const docPrefix='projects/'+config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
  const bRows=db.query({collection:'memberGovernanceBoards',filters:[],order:[{field:'__name__',direction:'ASCENDING'}],limit:10});
  for(const br of bRows){
   const bid=br.path.split('/')[1];
   let fnCursorId=null;
   for(let page=0;page<10;page++){
    const fRows=db.query({
     collection:'memberFunctions',
     filters:[{field:'idDiretoria',op:'EQUAL',value:bid}],
     order:[{field:'__name__',direction:'ASCENDING'}],
     limit:20,
     ...(fnCursorId?{cursor:[new F.DocumentReference(docPrefix+'memberFunctions/'+fnCursorId)]}:{})
    });
    if(!fRows.length)break;
    for(const fr of fRows){
     const fn=fr.data;
     if(!fn||fn.cancelled===true||fn.endDateReal!==null)continue;
     if(allowedAreas&&!allowedAreas.includes(fn.scopeKey))continue;
     const role=fn.idCargo?get('memberRoleCatalog/'+fn.idCargo):null;
     if(!role||role.active!==true||!changedRoleKeys.includes(role.roleKey))continue;
     const person=get('memberIdentities/'+fn.idPessoa);
     out.push({roleKey:role.roleKey,personId:fn.idPessoa,displayName:person?.displayName||fn.idPessoa,scopeKey:fn.scopeKey,boardId:bid});
    }
    if(fRows.length<20)break;
    fnCursorId=fRows.at(-1).path.split('/')[1];
   }
  }
  return out;
 }
 function toEpochMs(v){
  if(v&&typeof v.toMillis==='function')return v.toMillis();
  return v;
 }
 function resolveEffectiveCatalogAt(get,now){
  const idx=readCatalogIndex(get,CATALOG_INDEX_PATH,'role-competency-catalog-index-v1');
  let active=null;
  const versions=[];
  for(const vid of idx.ids){
   const cat=get(CATALOG_PREFIX+vid);
   if(!cat)continue;
   const startMs=toEpochMs(cat.issuedAt);
   const endMs=toEpochMs(cat.expiresAt);
   const isEffective=cat.active===true&&Number.isSafeInteger(startMs)&&Number.isSafeInteger(endMs)&&startMs<=now&&now<endMs;
   versions.push({versionId:cat.versionId,revision:cat.revision,active:cat.active===true,issuedAt:startMs,expiresAt:endMs,approvalRef:cat.approvalRef,normativeRef:cat.normativeRef,roleCount:Object.keys(cat.roles||{}).length,roles:cat.roles||{},isEffectiveNow:isEffective});
   if(isEffective&&(!active||cat.revision>active.revision))active={...cat,_startMs:startMs,_endMs:endMs};
  }
  return {effective:active,versions};
 }

 function prepareCatalogPropose(get,caller,input,now,o){
  const Cat=f4RoleCompetencyCatalog_();
  C.exact(input,['action','proposalId','currentVersionId','targetVersionId','normativeBasis','effectiveFrom','expiresAt','reason','proposedRoles']);
  N(K.id(input.proposalId)&&K.id(input.currentVersionId)&&K.id(input.targetVersionId),'COMMAND_PAYLOAD_INVALID');
  N(caller.currentDirectors.some(f=>['PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey)),'AUTHORIZATION_DENIED');
  N(!get(CATALOG_PROPOSAL_PREFIX+input.proposalId),'OPERATION_CONFLICT');
  const currentCatalog=get(CATALOG_PREFIX+input.currentVersionId);
  N(currentCatalog,'RESOURCE_NOT_FOUND');
  const proposal={schemaVersion:'role-competency-proposal-v1',proposalId:input.proposalId,status:'PROPOSED',proposedByPersonId:caller.personId,boardDecisionRef:null,normativeBasis:input.normativeBasis,effectiveFrom:input.effectiveFrom,reason:input.reason,targetVersionId:input.targetVersionId,proposedRoles:input.proposedRoles,expiresAt:input.expiresAt};
  const checked=Cat.validateCollegialProposal(proposal,currentCatalog,now);
  const expMs=toEpochMs(input.expiresAt);
  const approvedContentHash=Cat.computeCatalogApprovalHash(input.proposedRoles,input.effectiveFrom,expMs);
  const changeKind=checked.diff.hasChanges?'COMPETENCY_CHANGE':'VALIDITY_RENEWAL_NO_CONTENT_CHANGE';
  const changedKeys=[...(checked.diff.changedRoles||[]).map(x=>x.roleKey),...(checked.diff.addedRoles||[]).map(x=>x.roleKey),...(checked.diff.removedRoles||[]).map(x=>x.roleKey)];
  const affectedHolders=o?.config?countAffectedHoldersForRoles(get,o.config,changedKeys,null):[];
  return {old:null,next:{...proposal,revision:1,createdAt:now,sourceVersionId:input.currentVersionId,approvedContentHash,changeKind,diff:checked.diff},impact:{effect:'CATALOG_PROPOSE',proposalId:input.proposalId,sourceVersionId:input.currentVersionId,targetVersionId:input.targetVersionId,approvedContentHash,changeKind,affectedHolders,entersIntoForceAlone:false,...checked.impactSummary}};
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
  N(stored.status==='PROPOSED','INVALID_STATE_TRANSITION');
  N(!get(CATALOG_PREFIX+stored.targetVersionId),'OPERATION_CONFLICT');
  const currentCatalog=get(CATALOG_PREFIX+input.currentVersionId);
  N(currentCatalog,'RESOURCE_NOT_FOUND');
  const storedExpMs=toEpochMs(stored.expiresAt);
  const computedHash=Cat.computeCatalogApprovalHash(stored.proposedRoles,stored.effectiveFrom,storedExpMs);
  if(stored.approvedContentHash&&stored.approvedContentHash!==computedHash)fail('PROCEDURE_NOT_APPROVED');
  const verifiedDecision=verifyCanonicalCatalogDecision(get,input.boardDecisionRef,{
   action:'CATALOG_ENACT',
   proposalId:stored.proposalId,
   proposalRevision:stored.revision,
   sourceVersionId:input.currentVersionId,
   targetVersionId:stored.targetVersionId,
   approvedContentHash:computedHash,
   effectiveFrom:stored.effectiveFrom,
   expiresAt:storedExpMs
  });
  const proposalForEnact={
   schemaVersion:stored.schemaVersion,proposalId:stored.proposalId,status:'APPROVED_BY_BOARD',
   proposedByPersonId:stored.proposedByPersonId,boardDecisionRef:verifiedDecision.recordId,
   normativeBasis:stored.normativeBasis,effectiveFrom:stored.effectiveFrom,reason:stored.reason,
   targetVersionId:stored.targetVersionId,proposedRoles:stored.proposedRoles,expiresAt:stored.expiresAt
  };
  const enacted=Cat.buildEnactedCatalogVersion(proposalForEnact,currentCatalog,{enactedByPersonId:caller.personId,approvalRef:verifiedDecision.recordId,normativeRef:input.normativeRef},now);
  return {old:stored,verifiedDecision,nextCatalog:enacted.catalog,nextProposal:{...copy(stored),status:'ENACTED',boardDecisionRef:verifiedDecision.recordId,verifiedDecisionKind:verifiedDecision.kind,revision:stored.revision+1,enactedAt:now},impact:{effect:'CATALOG_ENACT',proposalId:input.proposalId,versionId:enacted.catalog.versionId,revision:enacted.catalog.revision,verifiedDecision,diff:enacted.audit.diff,effectiveFrom:stored.effectiveFrom,approvedContentHash:computedHash,reactivatesExpiredDelegations:false}};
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
  const priorHash=Cat.computeCatalogApprovalHash(targetPrior.roles,null,null);
  const verifiedDecision=verifyCanonicalCatalogDecision(get,input.boardDecisionRef,{
   action:'CATALOG_ROLLBACK',
   sourceVersionId:input.currentVersionId,
   rollbackToVersionId:input.rollbackToVersionId,
   targetVersionId:input.newVersionId,
   approvedContentHash:priorHash
  });
  const rolled=Cat.buildRollbackCatalogVersion(targetPrior,currentCatalog,{newVersionId:input.newVersionId,enactedByPersonId:caller.personId,boardDecisionRef:verifiedDecision.recordId,normativeRef:input.normativeRef,reason:input.reason},now);
  return {old:currentCatalog,verifiedDecision,nextCatalog:rolled.catalog,rollbackMetadata:rolled.rollbackMetadata,impact:{effect:'CATALOG_ROLLBACK',versionId:rolled.catalog.versionId,revision:rolled.catalog.revision,verifiedDecision,rolledBackFromVersionId:currentCatalog.versionId,rolledBackToVersionId:targetPrior.versionId,approvedContentHash:priorHash,reactivatesExpiredDelegations:false,diff:rolled.rollbackMetadata.diff}};
 }

 function resolveDelegatedOrDirectorCap(get,caller,cap,areaScopeKey,now){
  const dir=caller.currentDirectors.find(f=>f.scopeKey===areaScopeKey);
  if(dir)return {ok:true,via:'DIRECTOR',grantId:null,boardId:dir.idDiretoria};
  const idx=readIndex(get,GRANTEE_IDX,caller.personId);
  for(const gid of idx.grantIds){
   const g=get(GRANT_PREFIX+gid);
   if(!g||g.schemaVersion!==G.SCHEMA_V14||!g.active||g.revokedAt!==null||g.suspended===true)continue;
   if(!g.capabilities?.includes(cap))continue;
   try{
    const ev=G.evaluateEffectiveDelegation(get,g,now,{capability:cap,requireServerIdentity:true});
    if(ev.authorized===true)return {ok:true,via:'DELEGATION',grantId:g.id,boardId:g.boardId};
   }catch(_err){}
  }
  return {ok:false};
 }

 function preparePreregDraftCreate(get,caller,input,now){
  C.exact(input,['action','draftId','candidateDisplayName','candidateEmail','courseCode','notes']);
  N(K.id(input.draftId)&&safeText(input.candidateDisplayName,3,160)&&safeText(input.candidateEmail,5,160)&&/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(input.candidateEmail)&&safeText(input.courseCode,2,40)&&safeText(input.notes,5,500),'COMMAND_PAYLOAD_INVALID');
  N(!get(PREREG_DRAFT_PREFIX+input.draftId),'OPERATION_CONFLICT');
  const isRhDir=caller.currentDirectors.some(f=>f.roleKey==='DIRETOR_RECURSOS_HUMANOS');
  N(!isRhDir,'DOMAIN_STATE_INVALID');
  const authz=resolveDelegatedOrDirectorCap(get,caller,'MEMBERS_RH_PREREGISTRATION_PREP','RECURSOS_HUMANOS',now);
  if(!authz.ok)fail('AUTHORIZATION_DENIED');
  const doc={
   schemaVersion:'member-prereg-draft-v1',
   draftId:input.draftId,
   revision:1,
   status:'DRAFT_READY_FOR_RH',
   areaScopeKey:'RECURSOS_HUMANOS',
   boardId:authz.boardId,
   candidateDisplayName:input.candidateDisplayName,
   candidateEmail:input.candidateEmail.toLowerCase(),
   courseCode:input.courseCode,
   notes:input.notes,
   preparedByPersonId:caller.personId,
   preparedVia:authz.via,
   grantId:authz.grantId,
   reviewedByPersonId:null,
   reviewDecision:null,
   reviewReason:null,
   linkedEnrollmentId:null,
   reviewHistory:[],
   createsMemberLink:false,
   sendsInvitation:false,
   createdAt:now,
   reviewedAt:null
  };
  return {
   old:null,doc,
   impact:{effect:'PREREG_DRAFT_CREATE',draftId:doc.draftId,areaScopeKey:'RECURSOS_HUMANOS',createsMemberLink:false,sendsInvitation:false,selfAccessPreserved:true}
  };
 }

 function preparePreregDraftUpdate(get,caller,input,now){
  C.exact(input,['action','draftId','expectedRevision','candidateDisplayName','candidateEmail','courseCode','notes']);
  N(K.id(input.draftId)&&K.positive(input.expectedRevision)&&safeText(input.candidateDisplayName,3,160)&&safeText(input.candidateEmail,5,160)&&/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(input.candidateEmail)&&safeText(input.courseCode,2,40)&&safeText(input.notes,5,500),'COMMAND_PAYLOAD_INVALID');
  const old=get(PREREG_DRAFT_PREFIX+input.draftId);
  N(old&&old.schemaVersion==='member-prereg-draft-v1','RESOURCE_NOT_FOUND');
  N(old.revision===input.expectedRevision,'REVISION_CONFLICT');
  N(old.status==='RETURNED_FOR_REVISION','INVALID_STATE_TRANSITION');
  N(old.preparedByPersonId===caller.personId,'AUTHORIZATION_DENIED');
  const authz=resolveDelegatedOrDirectorCap(get,caller,'MEMBERS_RH_PREREGISTRATION_PREP','RECURSOS_HUMANOS',now);
  if(!authz.ok)fail('AUTHORIZATION_DENIED');
  const next={
   ...copy(old),
   revision:old.revision+1,
   status:'DRAFT_READY_FOR_RH',
   candidateDisplayName:input.candidateDisplayName,
   candidateEmail:input.candidateEmail.toLowerCase(),
   courseCode:input.courseCode,
   notes:input.notes,
   updatedAt:now
  };
  return {
   old,next,
   impact:{effect:'PREREG_DRAFT_UPDATE',draftId:old.draftId,areaScopeKey:'RECURSOS_HUMANOS',createsMemberLink:false,sendsInvitation:false,selfAccessPreserved:true}
  };
 }

 function preparePreregDraftReview(get,caller,input,now){
  C.exact(input,['action','draftId','expectedRevision','decision','reason']);
  N(K.id(input.draftId)&&K.positive(input.expectedRevision)&&['CONFIRM_FOR_ADMISSION','RETURN_FOR_REVISION','REJECT'].includes(input.decision)&&safeText(input.reason,10,500),'COMMAND_PAYLOAD_INVALID');
  const old=get(PREREG_DRAFT_PREFIX+input.draftId);
  N(old&&old.schemaVersion==='member-prereg-draft-v1','RESOURCE_NOT_FOUND');
  N(old.revision===input.expectedRevision,'REVISION_CONFLICT');
  N(old.status==='DRAFT_READY_FOR_RH','INVALID_STATE_TRANSITION');
  const rhDir=caller.currentDirectors.find(f=>f.roleKey==='DIRETOR_RECURSOS_HUMANOS'&&f.idDiretoria===old.boardId);
  if(!rhDir)fail('AUTHORIZATION_DENIED');
  if(old.preparedByPersonId===caller.personId)fail('SELF_DECISION_FORBIDDEN');
  const nextStatus=input.decision==='CONFIRM_FOR_ADMISSION'?'CONFIRMED_BY_RH':input.decision==='RETURN_FOR_REVISION'?'RETURNED_FOR_REVISION':'REJECTED';
  const entry={decision:input.decision,reason:input.reason,reviewedByPersonId:caller.personId,reviewedAt:now,revision:old.revision+1};
  const nextHistory=[...(Array.isArray(old.reviewHistory)?old.reviewHistory:[]),entry];
  const next={...copy(old),revision:old.revision+1,status:nextStatus,reviewedByPersonId:caller.personId,reviewDecision:input.decision,reviewReason:input.reason,reviewHistory:nextHistory,reviewedAt:now};
  return {
   old,next,
   impact:{effect:'PREREG_DRAFT_REVIEW',draftId:old.draftId,areaScopeKey:'RECURSOS_HUMANOS',decision:input.decision,definitiveRejection:input.decision==='REJECT',createsMemberLink:false,sendsInvitation:false,selfAccessPreserved:true}
  };
 }

 function preparePreregDraftLink(get,caller,input,now){
  C.exact(input,['action','draftId','expectedRevision','enrollmentId']);
  N(K.id(input.draftId)&&K.positive(input.expectedRevision)&&C.op(input.enrollmentId),'COMMAND_PAYLOAD_INVALID');
  const old=get(PREREG_DRAFT_PREFIX+input.draftId);
  N(old&&old.schemaVersion==='member-prereg-draft-v1','RESOURCE_NOT_FOUND');
  N(old.revision===input.expectedRevision,'REVISION_CONFLICT');
  N(old.status==='CONFIRMED_BY_RH'&&!old.linkedEnrollmentId,'INVALID_STATE_TRANSITION');
  const rhDir=caller.currentDirectors.find(f=>f.roleKey==='DIRETOR_RECURSOS_HUMANOS'&&f.idDiretoria===old.boardId);
  if(!rhDir)fail('AUTHORIZATION_DENIED');
  const enr=get('memberEnrollments/'+input.enrollmentId);
  N(enr&&enr.registration?.email===old.candidateEmail&&enr.sourcePreregDraftId===old.draftId,'DOMAIN_STATE_INVALID');
  const next={...copy(old),revision:old.revision+1,linkedEnrollmentId:input.enrollmentId,linkedAt:now,linkedByPersonId:caller.personId};
  return {
   old,next,
   impact:{effect:'PREREG_DRAFT_LINK',draftId:old.draftId,enrollmentId:input.enrollmentId,areaScopeKey:'RECURSOS_HUMANOS',createsMemberLink:false,sendsInvitation:false,selfAccessPreserved:true}
  };
 }

 function projectPreregDraft(get,dd,caller,canEditPrep,isRhDir){
  if(!dd)return null;
  if(dd.status==='CONFIRMED_AWAITING_PRESIDENCY'){
   return {...dd,legacyStatusIncompatible:true,allowedActions:[]};
  }
  const sameBoardRhDir=isRhDir&&caller.currentDirectors.some(f=>f.roleKey==='DIRETOR_RECURSOS_HUMANOS'&&f.idDiretoria===dd.boardId);
  const allowedActions=[];
  if(dd.status==='DRAFT_READY_FOR_RH'&&sameBoardRhDir&&dd.preparedByPersonId!==caller.personId){
   allowedActions.push('CONFIRM_FOR_ADMISSION','RETURN_FOR_REVISION','REJECT');
  }else if(dd.status==='RETURNED_FOR_REVISION'&&dd.preparedByPersonId===caller.personId&&canEditPrep){
   allowedActions.push('UPDATE');
  }else if(dd.status==='CONFIRMED_BY_RH'&&sameBoardRhDir&&!dd.linkedEnrollmentId){
   allowedActions.push('LINK_ENROLLMENT');
  }
  const linkedId=dd.linkedEnrollmentId||null;
  const enr=linkedId?get('memberEnrollments/'+linkedId):null;
  const link=linkedId&&enr?get('memberLinks/V_'+linkedId):null;
  return {
   ...dd,
   linkedEnrollmentId:linkedId,
   linkedEnrollmentStatus:enr?.status||null,
   linkedAdmissionConfirmed:Boolean(enr?.approval),
   linkedInvitationSent:Boolean(enr&&(enr.invitedAt||['INVITED','ACCEPTED','COMPLETED','DECLINED'].includes(enr.status))),
   linkedMemberActive:Boolean(enr?.status==='COMPLETED'&&link&&link.endDate===null),
   legacyStatusIncompatible:false,
   allowedActions
  };
 }

 function preparePresidencyTaskAssign(get,caller,input,now){
  C.exact(input,['action','taskId','boardId','assigneePersonId','assigneeFunctionId','title','scopeRef']);
  N(K.id(input.taskId)&&K.id(input.boardId)&&K.id(input.assigneePersonId)&&K.id(input.assigneeFunctionId)&&safeText(input.title,5,200)&&safeText(input.scopeRef,2,120),'COMMAND_PAYLOAD_INVALID');
  N(!get(PRESIDENCY_TASK_PREFIX+input.taskId),'OPERATION_CONFLICT');
  const assigner=caller.currentDirectors.find(f=>f.idDiretoria===input.boardId&&['PRESIDENTE','VICE_PRESIDENTE'].includes(f.roleKey));
  if(!assigner)fail('AUTHORIZATION_DENIED');
  const fn=get('memberFunctions/'+input.assigneeFunctionId);
  const role=fn?.idCargo?get('memberRoleCatalog/'+fn.idCargo):null;
  N(fn&&fn.cancelled!==true&&fn.idPessoa===input.assigneePersonId&&fn.idDiretoria===input.boardId&&role?.group==='ASSESSORIA'&&fn.scopeKey==='PRESIDENCIA','GRANTEE_FUNCTION_INACTIVE');
  const doc={
   schemaVersion:'member-presidency-task-v1',taskId:input.taskId,revision:1,boardId:input.boardId,
   areaScopeKey:'PRESIDENCIA',assignedByPersonId:caller.personId,assignedByRoleKey:assigner.roleKey,
   assigneePersonId:input.assigneePersonId,assigneeFunctionId:input.assigneeFunctionId,
   title:input.title,scopeRef:input.scopeRef,grantsPresidentialPowers:false,createdAt:now
  };
  return {old:null,doc,impact:{effect:'PRESIDENCY_TASK_ASSIGN',taskId:doc.taskId,areaScopeKey:'PRESIDENCIA',granteePersonId:doc.assigneePersonId,grantsPresidentialPowers:false,selfAccessPreserved:true}};
 }

 function addToGenericIndex(get,prefix,key,itemId,schemaVersion){
  const doc=get(prefix+key);
  const base=doc||{schemaVersion,id:key,revision:0,ids:[]};
  N(base.schemaVersion===schemaVersion&&Array.isArray(base.ids)&&base.ids.length<=200,'SCHEMA_INVALID');
  const nextIds=base.ids.includes(itemId)?base.ids:[...base.ids,itemId];
  N(nextIds.length<=200,'SCOPE_TOO_LARGE');
  return {path:prefix+key,kind:'set',data:{schemaVersion,id:key,revision:base.revision+1,ids:nextIds}};
 }
 function readGenericIndex(get,prefix,key,schemaVersion){
  const doc=get(prefix+key);
  if(!doc)return {schemaVersion,id:key,revision:0,ids:[]};
  N(doc.schemaVersion===schemaVersion&&Array.isArray(doc.ids)&&doc.ids.length<=200,'SCHEMA_INVALID');
  return doc;
 }
 function resolveResourceLabels(get,allowedResources){
  const labels=[];
  let govCache=null;
  for(const resPath of (allowedResources||[])){
   if(resPath==='canonicalEditorial/home')labels.push('Página Inicial (Área Pública)');
   else if(resPath==='canonicalEditorial/about')labels.push('Página Sobre Nós (Área Pública)');
   else if(resPath.startsWith('canonicalActivities/')){const act=get(resPath);labels.push(act?.title||'Atividade');}
   else if(resPath.startsWith('institutionalGovernanceMinutes/')){
    const rid=resPath.slice('institutionalGovernanceMinutes/'.length);
    if(govCache===null)govCache=get('institutionalGovernanceDrafts/current')||{};
    const rec=(govCache.records||[]).find(r=>r&&r.id===rid&&r.minutes&&r.minutes.access==='BOARD');
    labels.push(rec?(rec.title||('Ata '+(rec.minutes.number||''))).trim():'Minuta de ata atribuída');
   }else labels.push('Recurso institucional atribuído');
  }
  return labels;
 }
 function listEligibleResourcesForCapability(get,config,cap,boardId,requiresExplicitResource,activityCache){
  if(!requiresExplicitResource)return [];
  if(cap==='PUBLIC_CONTENT_DRAFT_EDIT'){
   return [
    {resource:'canonicalEditorial/home',title:'Página Inicial (Área Pública)',kind:'EDITORIAL',date:null},
    {resource:'canonicalEditorial/about',title:'Página Sobre Nós (Área Pública)',kind:'EDITORIAL',date:null}
   ];
  }
  if(cap==='INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'){
   const gov=get('institutionalGovernanceDrafts/current');
   const out=[];
   for(const rec of (gov?.records||[])){
    if(rec?.minutes&&rec.minutes.access==='BOARD'&&['DRAFT','CORRECTIONS_REQUESTED'].includes(rec.minutes.state)&&rec.minutes.boardId===boardId){
     out.push({resource:'institutionalGovernanceMinutes/'+rec.id,title:rec.title||('Ata '+rec.minutes.number),kind:'MINUTE',date:rec.meetingDate||null});
    }
   }
   return out;
  }
  if(cap==='ACTIVITY_EXTENSAO_LOGISTICS'||cap==='ACTIVITY_ATTENDANCE_ORDINARY_CALL'){
   if(activityCache.loaded)return activityCache.items;
   const out=[];
   if(config){
    const db=F.connect(config);
    const root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
    const docPrefix='projects/'+config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
    let actCursorId=null;
    for(let page=0;page<4;page++){
     const actRows=db.query({
      collection:'canonicalActivities',
      filters:[],
      order:[{field:'__name__',direction:'ASCENDING'}],
      limit:50,
      ...(actCursorId?{cursor:[new F.DocumentReference(docPrefix+'canonicalActivities/'+actCursorId)]}:{})
     });
     if(!actRows.length)break;
     for(const row of actRows){
      const act=row.data;
      if(!act||['CANCELLED','ARCHIVED'].includes(act.status))continue;
      const aid=act.id||row.path.split('/')[1];
      out.push({resource:'canonicalActivities/'+aid,title:act.title||aid,kind:'ACTIVITY',date:act.civilDate||null});
     }
     if(actRows.length<50)break;
     actCursorId=actRows.at(-1).path.split('/')[1];
    }
   }
   activityCache.loaded=true;
   activityCache.items=out;
   return out;
  }
  return [];
 }
 function computeEligibleCapabilities(get,caller,now,config){
  const out=[];
  const seen=new Set();
  const activityCache={loaded:false,items:[]};
  for(const fn of caller.currentFunctions){
   if(!fn||fn.cancelled===true)continue;
   const role=fn.idCargo?get('memberRoleCatalog/'+fn.idCargo):null;
   const grp=role?.group||fn.group;
   let grantKind=null;
   if(grp==='ASSESSORIA'&&(caller.state==='MEMBRO_EFETIVO'||caller.state==='MEMBRO_INGRESSANTE'))grantKind='ADVISOR_DELEGATION';
   else if(grp==='DIRETORIA'&&caller.state==='MEMBRO_EFETIVO')grantKind='ADDITIONAL_GRANT';
   if(!grantKind)continue;
   for(const cap of G.DELEGABLE_CAPABILITIES_ACTIVE){
    const rule=G.CAPABILITY_AREA_RULES[cap];
    if(!rule)continue;
    if(grantKind==='ADVISOR_DELEGATION'&&fn.scopeKey&&rule.areaScopeKey!==fn.scopeKey)continue;
    const key=fn.idVigencia+'|'+cap;
    if(seen.has(key))continue;
    seen.add(key);
    const reqRes=rule.requiresExplicitResource===true;
    out.push({
     capability:cap,
     permId:rule.permId,
     areaScopeKey:rule.areaScopeKey,
     grantKind,
     boardId:fn.idDiretoria,
     functionId:fn.idVigencia,
     roleKey:fn.roleKey,
     allowedActions:rule.allowedActions.slice(),
     allowedFields:rule.allowedFields.slice(),
     requiresExplicitResource:reqRes,
     eligibleResources:listEligibleResourcesForCapability(get,config,cap,fn.idDiretoria,reqRes,activityCache)
    });
   }
  }
  return out;
 }
 function hasPendingDuplicateRequest(get,requesterPersonId,candidate){
  const idx=readGenericIndex(get,REQ_BY_PERSON_IDX,requesterPersonId,'member-permission-request-index-v1');
  for(const rid of idx.ids){
   const ex=get(REQUEST_PREFIX+rid);
   if(!ex||ex.status!=='PENDING')continue;
   if(ex.requesterFunctionId!==candidate.requesterFunctionId||ex.boardId!==candidate.boardId)continue;
   const sameCaps=candidate.capabilities.some(c=>ex.capabilities.includes(c));
   if(!sameCaps)continue;
   const exRes=ex.targets?.allowedResources||[];
   const candRes=candidate.targets?.allowedResources||[];
   if(candRes.length===0||exRes.length===0||candRes.some(r=>exRes.includes(r)))return rid;
  }
  return null;
 }
 function summarizeRequest(req){
  return {
   requestId:req.requestId,
   revision:req.revision,
   status:req.status,
   grantKind:req.grantKind,
   requesterPersonId:req.requesterPersonId,
   requesterUid:req.requesterUid,
   requesterFunctionId:req.requesterFunctionId,
   requesterRoleKey:req.requesterRoleKey,
   boardId:req.boardId,
   targetAreaScopeKey:req.targetAreaScopeKey,
   scopeKeys:req.scopeKeys||[],
   capabilities:req.capabilities||[],
   grantScopeMode:req.grantScopeMode||'DATE',
   scopeRef:req.scopeRef||null,
   targets:req.targets||null,
   allowedActions:req.allowedActions||null,
   fieldMasks:req.fieldMasks||null,
   singleUse:req.singleUse===true,
   requestedExpiresAt:req.requestedExpiresAt,
   justification:req.justification,
   createdAt:req.createdAt,
   decidedAt:req.decidedAt||null,
   decidedByPersonId:req.decidedByPersonId||null,
   decision:req.decision||null,
   decisionReason:req.decisionReason||null,
   resultingGrantId:req.resultingGrantId||null
  };
 }
 function prepareRequestCreate(get,caller,input,now){
  const allowedKeys=['action','requestId','boardId','granteeFunctionId','scopeKeys','targetAreaScopeKey','capabilities','grantScopeMode','scopeRef','targets','allowedActions','fieldMasks','requestedExpiresAt','singleUse','justification'];
  for(const k of Object.keys(input))N(allowedKeys.includes(k),'COMMAND_PAYLOAD_INVALID');
  for(const k of ['action','requestId','boardId','granteeFunctionId','scopeKeys','capabilities','requestedExpiresAt','justification'])N(Object.hasOwn(input,k),'COMMAND_PAYLOAD_INVALID');
  N(K.id(input.requestId)&&K.id(input.boardId)&&K.id(input.granteeFunctionId),'COMMAND_PAYLOAD_INVALID');
  N(safeText(input.justification,10,500),'COMMAND_PAYLOAD_INVALID');
  N(Number.isSafeInteger(input.requestedExpiresAt)&&input.requestedExpiresAt>now,'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(input.capabilities)&&input.capabilities.length>0&&new Set(input.capabilities).size===input.capabilities.length,'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(input.scopeKeys)&&input.scopeKeys.length>0&&new Set(input.scopeKeys).size===input.scopeKeys.length&&input.scopeKeys.every(s=>K.scopes.includes(s)),'COMMAND_PAYLOAD_INVALID');
  N(!get(REQUEST_PREFIX+input.requestId),'OPERATION_CONFLICT');
  // Never allow reserved/forbidden/non-delegable capabilities to be requested.
  for(const cap of input.capabilities){
   if(G.FORBIDDEN_DELEGATION_CAPABILITIES.includes(cap)||!G.DELEGABLE_CAPABILITIES_ACTIVE.includes(cap))fail('REQUEST_INELIGIBLE');
  }
  const fn=get('memberFunctions/'+input.granteeFunctionId);
  if(!fn||fn.cancelled===true||fn.idPessoa!==caller.personId||fn.idDiretoria!==input.boardId)fail('REQUEST_INELIGIBLE');
  const fnEnd=fn.endDateReal||fn.endDatePlanned;
  if(!fnEnd||!(C.civilStart(fn.startDate)<=now&&now<C.civilStart(C.nextDay(fnEnd))))fail('REQUEST_INELIGIBLE');
  const role=fn.idCargo?get('memberRoleCatalog/'+fn.idCargo):null;
  const grp=role?.group||null;
  if(role&&role.active!==true)fail('REQUEST_INELIGIBLE');
  let grantKind=null;
  if(grp==='ASSESSORIA'&&(caller.state==='MEMBRO_EFETIVO'||caller.state==='MEMBRO_INGRESSANTE'))grantKind='ADVISOR_DELEGATION';
  else if(grp==='DIRETORIA'&&caller.state==='MEMBRO_EFETIVO')grantKind='ADDITIONAL_GRANT';
  else fail('REQUEST_INELIGIBLE');

  const firstRule=G.CAPABILITY_AREA_RULES[input.capabilities[0]];
  const targetArea=input.targetAreaScopeKey||firstRule?.areaScopeKey||input.scopeKeys[0];
  N(K.scopes.includes(targetArea),'COMMAND_PAYLOAD_INVALID');
  if(grantKind==='ADVISOR_DELEGATION'){
   if(fn.scopeKey&&fn.scopeKey!==targetArea)fail('REQUEST_INELIGIBLE');
   for(const cap of input.capabilities){
    const rule=G.CAPABILITY_AREA_RULES[cap];
    if(!rule||rule.areaScopeKey!==targetArea)fail('REQUEST_INELIGIBLE');
   }
  }
  const scopeMode=input.grantScopeMode||'DATE';
  N(G.GRANT_SCOPE_MODES.includes(scopeMode),'COMMAND_PAYLOAD_INVALID');
  const singleUse=scopeMode==='SINGLE_USE'||input.singleUse===true;
  if(input.targets){
   C.exact(input.targets,['allowedResources','allowedPersons','allowedBoards','targetScopeKeys']);
  }
  for(const cap of input.capabilities){
   const rule=G.CAPABILITY_AREA_RULES[cap];
   if(rule&&rule.requiresExplicitResource){
    const res=input.targets?.allowedResources||[];
    if(res.length===0||!res.every(r=>rule.resourcePattern.test(r)))fail('COMMAND_PAYLOAD_INVALID');
   }
  }
  const doc={
   schemaVersion:'member-permission-request-v1',
   requestId:input.requestId,
   revision:1,
   status:'PENDING',
   grantKind,
   requesterPersonId:caller.personId,
   requesterUid:caller.uid,
   requesterFunctionId:fn.idVigencia||fn.id,
   requesterRoleKey:role?.roleKey||fn.roleKey||'UNKNOWN',
   boardId:input.boardId,
   targetAreaScopeKey:targetArea,
   scopeKeys:input.scopeKeys.slice(),
   capabilities:input.capabilities.slice(),
   grantScopeMode:scopeMode,
   scopeRef:input.scopeRef||null,
   targets:input.targets||null,
   allowedActions:input.allowedActions||null,
   fieldMasks:input.fieldMasks||null,
   singleUse,
   requestedExpiresAt:input.requestedExpiresAt,
   justification:input.justification,
   createdAt:now,
   decidedAt:null,
   decidedByPersonId:null,
   decision:null,
   decisionReason:null,
   resultingGrantId:null
  };
  if(hasPendingDuplicateRequest(get,caller.personId,doc))fail('REQUEST_DUPLICATE_ACTIVE');
  const queueKey=grantKind==='ADDITIONAL_GRANT'?(doc.boardId+'__PRESIDENCIA'):(doc.boardId+'__'+doc.targetAreaScopeKey);
  const allQueueKey=doc.boardId+'__ALL';
  return {
   old:null,
   doc,
   queueKey,
   allQueueKey,
   impact:{
    effect:'REQUEST_CREATE',
    requestId:doc.requestId,
    grantKind:doc.grantKind,
    targetAreaScopeKey:doc.targetAreaScopeKey,
    capabilities:doc.capabilities,
    grantsImmediateAccess:false,
    selfAccessPreserved:true
   }
  };
 }
 function prepareRequestCancel(get,caller,input,now){
  C.exact(input,['action','requestId','expectedRevision','reason']);
  N(K.id(input.requestId)&&K.positive(input.expectedRevision)&&safeText(input.reason,5,300),'COMMAND_PAYLOAD_INVALID');
  const old=get(REQUEST_PREFIX+input.requestId);
  N(old&&old.schemaVersion==='member-permission-request-v1','RESOURCE_NOT_FOUND');
  N(old.revision===input.expectedRevision,'REVISION_CONFLICT');
  if(old.requesterPersonId!==caller.personId)fail('AUTHORIZATION_DENIED');
  if(old.status!=='PENDING')fail('REQUEST_NOT_CANCELLABLE');
  const next={...copy(old),revision:old.revision+1,status:'CANCELLED',decidedAt:now,decidedByPersonId:caller.personId,decision:'CANCEL',decisionReason:input.reason};
  return {
   old,next,
   impact:{effect:'REQUEST_CANCEL',requestId:old.requestId,status:'CANCELLED',selfAccessPreserved:true}
  };
 }
 function prepareRequestDecide(get,caller,input,now,opId,o=null,pilotCtrl=null){
  const allowedKeys=['action','requestId','expectedRevision','decision','decisionReason','approvalRef','grantId','grantorFunctionId','narrowedTargets','narrowedScopeKeys','narrowedAllowedActions','narrowedFieldMasks','narrowedExpiresAt','subdelegable','presidentialIntervention'];
  for(const k of Object.keys(input))N(allowedKeys.includes(k),'COMMAND_PAYLOAD_INVALID');
  for(const k of ['action','requestId','expectedRevision','decision','decisionReason'])N(Object.hasOwn(input,k),'COMMAND_PAYLOAD_INVALID');
  N(K.id(input.requestId)&&K.positive(input.expectedRevision)&&['APPROVE','REJECT'].includes(input.decision)&&safeText(input.decisionReason,10,500),'COMMAND_PAYLOAD_INVALID');
  const old=get(REQUEST_PREFIX+input.requestId);
  N(old&&old.schemaVersion==='member-permission-request-v1','RESOURCE_NOT_FOUND');
  N(old.revision===input.expectedRevision,'REVISION_CONFLICT');
  if(old.status!=='PENDING')fail('REQUEST_ALREADY_HANDLED');
  if(caller.personId===old.requesterPersonId)fail('SELF_GRANT_FORBIDDEN');

  // Verify decider authority matches current responsible director / president.
  if(old.grantKind==='ADDITIONAL_GRANT'){
   const pres=isPresidentOrActiveSubstitute(get,caller,old.boardId,now);
   if(!pres.ok)fail('PRESIDENT_REQUIRED');
  }else{
   const areaDir=caller.currentDirectors.find(f=>f.idDiretoria===old.boardId&&f.scopeKey===old.targetAreaScopeKey);
   if(!areaDir){
    const pres=isPresidentOrActiveSubstitute(get,caller,old.boardId,now);
    if(!pres.ok)fail('AUTHORIZATION_DENIED');
    if(!input.presidentialIntervention||!safeText(input.presidentialIntervention.justification||'',10,500))fail('PRESIDENTIAL_INTERVENTION_JUSTIFICATION_REQUIRED');
   }
  }

  if(input.decision==='REJECT'){
   const next={...copy(old),revision:old.revision+1,status:'REJECTED',decidedAt:now,decidedByPersonId:caller.personId,decision:'REJECT',decisionReason:input.decisionReason,resultingGrantId:null};
   return {
    old,next,grantPrepared:null,
    impact:{effect:'REQUEST_DECIDE_REJECT',requestId:old.requestId,status:'REJECTED',granteePersonId:old.requesterPersonId,grantsCreated:0,selfAccessPreserved:true}
   };
  }

  // APPROVE: require grantId + approvalRef, allow ONLY narrowing (never widening).
  N(K.id(input.grantId)&&K.id(input.approvalRef),'COMMAND_PAYLOAD_INVALID');
  let effScopeKeys=old.scopeKeys.slice();
  if(input.narrowedScopeKeys){
   N(Array.isArray(input.narrowedScopeKeys)&&input.narrowedScopeKeys.length>0&&input.narrowedScopeKeys.every(s=>old.scopeKeys.includes(s)),'SCOPE_EXCEEDS_GRANTOR');
   effScopeKeys=input.narrowedScopeKeys.slice();
  }
  let effTargets=old.targets?copy(old.targets):null;
  if(input.narrowedTargets){
   C.exact(input.narrowedTargets,['allowedResources','allowedPersons','allowedBoards','targetScopeKeys']);
   if(old.targets?.allowedResources?.length>0){
    N(input.narrowedTargets.allowedResources.every(r=>old.targets.allowedResources.includes(r)),'SCOPE_EXCEEDS_GRANTOR');
   }
   effTargets=copy(input.narrowedTargets);
  }
  let effActions=old.allowedActions?old.allowedActions.slice():null;
  if(input.narrowedAllowedActions){
   if(old.allowedActions)N(input.narrowedAllowedActions.every(a=>old.allowedActions.includes(a)),'SCOPE_EXCEEDS_GRANTOR');
   effActions=input.narrowedAllowedActions.slice();
  }
  let effMasks=old.fieldMasks?copy(old.fieldMasks):null;
  if(input.narrowedFieldMasks){
   if(old.fieldMasks){
    for(const [cap,list] of Object.entries(input.narrowedFieldMasks)){
     if(old.fieldMasks[cap])N(Array.isArray(list)&&list.every(f=>old.fieldMasks[cap].includes(f)),'SCOPE_EXCEEDS_GRANTOR');
    }
   }
   effMasks=copy(input.narrowedFieldMasks);
  }
  let effExpiresAt=old.requestedExpiresAt;
  if(input.narrowedExpiresAt!==undefined){
   N(Number.isSafeInteger(input.narrowedExpiresAt)&&input.narrowedExpiresAt>now&&input.narrowedExpiresAt<=old.requestedExpiresAt,'COMMAND_PAYLOAD_INVALID');
   effExpiresAt=input.narrowedExpiresAt;
  }
  const grantInput={
   action:'GRANT_ISSUE',
   grantId:input.grantId,
   grantKind:old.grantKind,
   approvalRef:input.approvalRef,
   boardId:old.boardId,
   granteeUid:old.requesterUid,
   granteePersonId:old.requesterPersonId,
   granteeFunctionId:old.requesterFunctionId,
   scopeKeys:effScopeKeys,
   targetAreaScopeKey:old.targetAreaScopeKey,
   capabilities:old.capabilities.slice(),
   subdelegable:old.grantKind==='ADDITIONAL_GRANT'&&input.subdelegable===true,
   grantScopeMode:old.grantScopeMode||'DATE',
   expiresAt:effExpiresAt,
   singleUse:old.singleUse===true
  };
  if(input.grantorFunctionId)grantInput.grantorFunctionId=input.grantorFunctionId;
  if(old.scopeRef)grantInput.scopeRef=old.scopeRef;
  if(effTargets)grantInput.targets=effTargets;
  if(effActions)grantInput.allowedActions=effActions;
  if(effMasks)grantInput.fieldMasks=effMasks;
  if(input.presidentialIntervention)grantInput.presidentialIntervention=input.presidentialIntervention;
  const grantPrepared=prepareGrantIssue(get,caller,grantInput,now,opId,o,pilotCtrl);
  const next={...copy(old),revision:old.revision+1,status:'APPROVED',decidedAt:now,decidedByPersonId:caller.personId,decision:'APPROVE',decisionReason:input.decisionReason,resultingGrantId:input.grantId};
  const narrowed=Boolean(input.narrowedScopeKeys||input.narrowedTargets||input.narrowedAllowedActions||input.narrowedFieldMasks||input.narrowedExpiresAt!==undefined);
  return {
   old,next,grantPrepared,
   impact:{
    effect:'REQUEST_DECIDE_APPROVE',
    requestId:old.requestId,
    status:'APPROVED',
    grantId:input.grantId,
    granteePersonId:old.requesterPersonId,
    capabilities:old.capabilities,
    narrowed,
    effectiveExpiresAt:grantPrepared.eval.expiresAt,
    selfAccessPreserved:true
   }
  };
 }

 function preview(tx,o,input){
  N(input&&typeof input==='object'&&ACTIONS.includes(input.action),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=o.clock();
  const c=control(get,o.config,o.identity,now,true,false);
  if(c.pilotScope)enforcePilotScopeForInput(get,c.pilotScope,input);
  const caller=identifyCaller(get,o.identity,now);
  let prepared;
  if(input.action==='GRANT_ISSUE')prepared=prepareGrantIssue(get,caller,input,now,o.operationId||null,o,c);
  else if(input.action==='GRANT_SUSPEND')prepared=prepareGrantSuspend(get,caller,input,now);
  else if(input.action==='GRANT_RESTORE')prepared=prepareGrantRestore(get,caller,input,now);
  else if(input.action==='GRANT_REVOKE')prepared=prepareGrantRevoke(get,caller,input,now);
  else if(input.action==='CATALOG_PROPOSE')prepared=prepareCatalogPropose(get,caller,input,now,o);
  else if(input.action==='CATALOG_ENACT')prepared=prepareCatalogEnact(get,caller,input,now);
  else if(input.action==='CATALOG_ROLLBACK')prepared=prepareCatalogRollback(get,caller,input,now);
  else if(input.action==='REQUEST_CREATE')prepared=prepareRequestCreate(get,caller,input,now);
  else if(input.action==='REQUEST_CANCEL')prepared=prepareRequestCancel(get,caller,input,now);
  else if(input.action==='REQUEST_DECIDE')prepared=prepareRequestDecide(get,caller,input,now,o.operationId||null,o,c);
  else if(input.action==='PREREG_DRAFT_CREATE')prepared=preparePreregDraftCreate(get,caller,input,now);
  else if(input.action==='PREREG_DRAFT_UPDATE')prepared=preparePreregDraftUpdate(get,caller,input,now);
  else if(input.action==='PREREG_DRAFT_REVIEW')prepared=preparePreregDraftReview(get,caller,input,now);
  else if(input.action==='PREREG_DRAFT_LINK')prepared=preparePreregDraftLink(get,caller,input,now);
  else if(input.action==='PRESIDENCY_TASK_ASSIGN')prepared=preparePresidencyTaskAssign(get,caller,input,now);
  else if(input.action==='PRESIDENCY_TASK_ACK')prepared=preparePresidencyTaskAck(get,caller,input,now);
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
  let targetId=null,touchedSubjects=new Set(),resultExtra={},beforeDoc=null,afterDoc=null,eventAreaScopeKey='GERAL',eventGranteePersonId=null;

  if(r.input.action==='GRANT_ISSUE'){
   const p=prepareGrantIssue(get,caller,r.input,now,r.operationId,o,c);
   targetId=p.doc.id;afterDoc=p.doc;eventAreaScopeKey=p.doc.targetAreaScopeKey||p.doc.scopeKeys?.[0]||'GERAL';eventGranteePersonId=p.doc.granteePersonId;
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
   targetId=p.next.id;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey=p.next.targetAreaScopeKey||p.next.scopeKeys?.[0]||'GERAL';eventGranteePersonId=p.next.granteePersonId;
   sourceWrites.push({path:GRANT_PREFIX+p.next.id,kind:'set',data:p.next});
   touchedSubjects.add(p.next.granteePersonId);
   for(const ch of p.children)touchedSubjects.add(ch.granteePersonId);
   resultExtra={grantId:p.next.id,revision:p.next.revision,suspended:true,dependentGrantsAffected:p.children.map(x=>x.id)};
  }else if(r.input.action==='GRANT_RESTORE'){
   const p=prepareGrantRestore(get,caller,r.input,now);
   targetId=p.next.id;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey=p.next.targetAreaScopeKey||p.next.scopeKeys?.[0]||'GERAL';eventGranteePersonId=p.next.granteePersonId;
   const subjWrite=bumpSubject(get,p.next.granteePersonId,now);
   p.next.granteeSubjectEpoch=subjWrite.data.authzEpoch;
   sourceWrites.push({path:GRANT_PREFIX+p.next.id,kind:'set',data:p.next});
   technicalWrites.push(subjWrite);
   technicalWrites.push(bumpAuthorityControl(get));
   resultExtra={grantId:p.next.id,revision:p.next.revision,suspended:false,effectiveExpiresAt:p.eval.expiresAt};
  }else if(r.input.action==='GRANT_REVOKE'){
   const p=prepareGrantRevoke(get,caller,r.input,now);
   targetId=p.next.id;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey=p.next.targetAreaScopeKey||p.next.scopeKeys?.[0]||'GERAL';eventGranteePersonId=p.next.granteePersonId;
   sourceWrites.push({path:GRANT_PREFIX+p.next.id,kind:'set',data:p.next});
   touchedSubjects.add(p.next.granteePersonId);
   for(const cg of p.nextChildren){
    sourceWrites.push({path:GRANT_PREFIX+cg.id,kind:'set',data:cg});
    touchedSubjects.add(cg.granteePersonId);
   }
   resultExtra={grantId:p.next.id,revision:p.next.revision,revoked:true,dependentGrantsAffected:p.nextChildren.map(x=>x.id)};
  }else if(r.input.action==='CATALOG_PROPOSE'){
   const p=prepareCatalogPropose(get,caller,r.input,now,o);
   targetId=r.input.proposalId;afterDoc=p.next;eventAreaScopeKey='ADMINISTRACAO';
   sourceWrites.push({path:CATALOG_PROPOSAL_PREFIX+targetId,kind:'set',data:p.next});
   sourceWrites.push(addToCatalogIndex(get,CATALOG_PROPOSAL_INDEX_PATH,targetId,'role-competency-proposal-index-v1'));
   resultExtra={proposalId:targetId,status:'PROPOSED',entersIntoForceAlone:false};
  }else if(r.input.action==='CATALOG_ENACT'){
   const p=prepareCatalogEnact(get,caller,r.input,now);
   targetId=p.nextCatalog.versionId;beforeDoc=p.old;afterDoc=p.nextCatalog;eventAreaScopeKey='ADMINISTRACAO';
   sourceWrites.push({path:CATALOG_PREFIX+targetId,kind:'set',data:p.nextCatalog});
   sourceWrites.push({path:CATALOG_PROPOSAL_PREFIX+r.input.proposalId,kind:'set',data:p.nextProposal});
   sourceWrites.push(addToCatalogIndex(get,CATALOG_INDEX_PATH,targetId,'role-competency-catalog-index-v1'));
   resultExtra={versionId:targetId,revision:p.nextCatalog.revision,proposalId:r.input.proposalId,verifiedDecision:p.verifiedDecision,reactivatesExpiredDelegations:false};
  }else if(r.input.action==='CATALOG_ROLLBACK'){
   const p=prepareCatalogRollback(get,caller,r.input,now);
   targetId=p.nextCatalog.versionId;beforeDoc=p.old;afterDoc=p.nextCatalog;eventAreaScopeKey='ADMINISTRACAO';
   sourceWrites.push({path:CATALOG_PREFIX+targetId,kind:'set',data:p.nextCatalog});
   sourceWrites.push(addToCatalogIndex(get,CATALOG_INDEX_PATH,targetId,'role-competency-catalog-index-v1'));
   resultExtra={versionId:targetId,revision:p.nextCatalog.revision,rolledBackToVersionId:r.input.rollbackToVersionId,verifiedDecision:p.verifiedDecision,reactivatesExpiredDelegations:false};
  }else if(r.input.action==='REQUEST_CREATE'){
   const p=prepareRequestCreate(get,caller,r.input,now);
   targetId=p.doc.requestId;afterDoc=p.doc;eventAreaScopeKey=p.doc.targetAreaScopeKey||'GERAL';eventGranteePersonId=caller.personId;
   sourceWrites.push({path:REQUEST_PREFIX+targetId,kind:'set',data:p.doc});
   sourceWrites.push(addToGenericIndex(get,REQ_BY_PERSON_IDX,caller.personId,targetId,'member-permission-request-index-v1'));
   sourceWrites.push(addToGenericIndex(get,REQ_QUEUE_IDX,p.queueKey,targetId,'member-permission-request-index-v1'));
   sourceWrites.push(addToGenericIndex(get,REQ_QUEUE_IDX,p.allQueueKey,targetId,'member-permission-request-index-v1'));
   resultExtra={requestId:targetId,status:'PENDING',revision:1,queueKey:p.queueKey,grantsImmediateAccess:false};
  }else if(r.input.action==='REQUEST_CANCEL'){
   const p=prepareRequestCancel(get,caller,r.input,now);
   targetId=p.next.requestId;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey=p.next.targetAreaScopeKey||'GERAL';eventGranteePersonId=caller.personId;
   sourceWrites.push({path:REQUEST_PREFIX+targetId,kind:'set',data:p.next});
   resultExtra={requestId:targetId,status:'CANCELLED',revision:p.next.revision};
  }else if(r.input.action==='REQUEST_DECIDE'){
   const p=prepareRequestDecide(get,caller,r.input,now,r.operationId,o,c);
   targetId=p.next.requestId;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey=p.next.targetAreaScopeKey||'GERAL';eventGranteePersonId=p.next.requesterPersonId;
   sourceWrites.push({path:REQUEST_PREFIX+targetId,kind:'set',data:p.next});
   if(p.grantPrepared){
    const gp=p.grantPrepared;
    const subjWrite=bumpSubject(get,gp.doc.granteePersonId,now);
    gp.doc.granteeSubjectEpoch=subjWrite.data.authzEpoch;
    sourceWrites.push({path:GRANT_PREFIX+gp.doc.id,kind:'set',data:gp.doc});
    sourceWrites.push(addToIndex(get,GRANTEE_IDX,gp.doc.granteePersonId,gp.doc.id));
    sourceWrites.push(addToIndex(get,GRANTOR_IDX,gp.doc.grantorFunctionId,gp.doc.id));
    if(gp.doc.sourceGrantId)sourceWrites.push(addToIndex(get,CHILD_IDX,gp.doc.sourceGrantId,gp.doc.id));
    technicalWrites.push(subjWrite);
    technicalWrites.push(bumpAuthorityControl(get));
    resultExtra={requestId:targetId,status:'APPROVED',revision:p.next.revision,grantId:gp.doc.id,effectiveExpiresAt:gp.eval.expiresAt};
   }else{
    resultExtra={requestId:targetId,status:'REJECTED',revision:p.next.revision,grantId:null};
   }
  }else if(r.input.action==='PREREG_DRAFT_CREATE'){
   const p=preparePreregDraftCreate(get,caller,r.input,now);
   targetId=p.doc.draftId;afterDoc=p.doc;eventAreaScopeKey='RECURSOS_HUMANOS';
   sourceWrites.push({path:PREREG_DRAFT_PREFIX+targetId,kind:'set',data:p.doc});
   sourceWrites.push(addToSimpleIndex(get,PREREG_IDX,p.doc.boardId,targetId,'member-prereg-draft-index-v1'));
   resultExtra={draftId:targetId,status:p.doc.status,createsMemberLink:false,sendsInvitation:false};
  }else if(r.input.action==='PREREG_DRAFT_UPDATE'){
   const p=preparePreregDraftUpdate(get,caller,r.input,now);
   targetId=p.next.draftId;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey='RECURSOS_HUMANOS';
   sourceWrites.push({path:PREREG_DRAFT_PREFIX+targetId,kind:'set',data:p.next});
   resultExtra={draftId:targetId,status:p.next.status,revision:p.next.revision,createsMemberLink:false,sendsInvitation:false};
  }else if(r.input.action==='PREREG_DRAFT_REVIEW'){
   const p=preparePreregDraftReview(get,caller,r.input,now);
   targetId=p.next.draftId;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey='RECURSOS_HUMANOS';
   sourceWrites.push({path:PREREG_DRAFT_PREFIX+targetId,kind:'set',data:p.next});
   resultExtra={draftId:targetId,status:p.next.status,definitiveRejection:p.impact.definitiveRejection,createsMemberLink:false,sendsInvitation:false};
  }else if(r.input.action==='PREREG_DRAFT_LINK'){
   const p=preparePreregDraftLink(get,caller,r.input,now);
   targetId=p.next.draftId;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey='RECURSOS_HUMANOS';
   sourceWrites.push({path:PREREG_DRAFT_PREFIX+targetId,kind:'set',data:p.next});
   resultExtra={draftId:targetId,status:p.next.status,linkedEnrollmentId:p.next.linkedEnrollmentId,createsMemberLink:false,sendsInvitation:false};
  }else if(r.input.action==='PRESIDENCY_TASK_ASSIGN'){
   const p=preparePresidencyTaskAssign(get,caller,r.input,now);
   targetId=p.doc.taskId;afterDoc=p.doc;eventAreaScopeKey='PRESIDENCIA';eventGranteePersonId=p.doc.assigneePersonId;
   sourceWrites.push({path:PRESIDENCY_TASK_PREFIX+targetId,kind:'set',data:p.doc});
   sourceWrites.push(addToSimpleIndex(get,PRESIDENCY_TASK_BOARD_IDX,p.doc.boardId,targetId,'member-presidency-task-index-v1'));
   sourceWrites.push(addToSimpleIndex(get,PRESIDENCY_TASK_ASSIGNEE_IDX,p.doc.assigneePersonId,targetId,'member-presidency-task-index-v1'));
   resultExtra={taskId:targetId,assigneePersonId:p.doc.assigneePersonId,grantsPresidentialPowers:false};
  }else if(r.input.action==='PRESIDENCY_TASK_ACK'){
   const p=preparePresidencyTaskAck(get,caller,r.input,now);
   targetId=p.next.taskId;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey='PRESIDENCIA';eventGranteePersonId=caller.personId;
   sourceWrites.push({path:PRESIDENCY_TASK_PREFIX+targetId,kind:'set',data:p.next});
   resultExtra={taskId:targetId,status:p.next.status,acknowledgedAt:p.next.acknowledgedAt,grantsPresidentialPowers:false};
  }else{
   const p=prepareAdvisoryTransition(get,caller,r.input,now);
   targetId=r.input.transitionId;beforeDoc=p.old;afterDoc=p.next;eventAreaScopeKey=p.next.scopeKey||'GERAL';eventGranteePersonId=p.next.personId||null;
   sourceWrites.push({path:ADVISORY_WIN_PREFIX+targetId,kind:'set',data:p.next});
   resultExtra={transitionId:targetId,transitionState:p.next.state,linkPreserved:p.next.linkPreserved,restoredPermissions:[]};
  }

  if(touchedSubjects.size>0){
   for(const pid of [...touchedSubjects].sort())technicalWrites.push(bumpSubject(get,pid,now));
   technicalWrites.push(bumpAuthorityControl(get));
  }

  // Unbounded append-only history event (descending chronological docId via __name__ ASC).
  // Never blocks revocations with a single-document 500-event cap!
  const eventId=String(9999999999999-now).padStart(13,'0')+'_'+r.operationId;
  const event={schemaVersion:'member-permission-history-event-v1',eventId,operationId:r.operationId,action:r.input.action,targetId,areaScopeKey:eventAreaScopeKey,actorPersonId:caller.personId,granteePersonId:eventGranteePersonId,summary:r.input.action,reason:r.input.reason||r.input.justification||r.input.decisionReason||null,at:now};
  sourceWrites.push({path:HISTORY_EVENT_PREFIX+eventId,kind:'set',data:event});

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

 function listCanonicalInstitutionalActs(get){
  const gov=get('institutionalGovernanceDrafts/current');
  const out=[];
  for(const rec of (gov?.records||[])){
   if(!rec)continue;
   const isArchivedMinute=rec.minutes?.state==='ARCHIVED';
   const isApprovedProcedure=rec.kind==='BOARD_PROCEDURE'&&rec.procedure?.state==='APPROVED';
   if(!isArchivedMinute&&!isApprovedProcedure)continue;
   out.push({
    recordId:rec.id,
    kind:isArchivedMinute?'ARCHIVED_MINUTE':'APPROVED_BOARD_PROCEDURE',
    title:rec.title||rec.id,
    date:rec.meetingDate||null,
    number:rec.minutes?.number||null,
    decision:rec.catalogDecision&&rec.catalogDecision.schemaVersion==='catalog-collegial-decision-v1'&&rec.catalogDecision.outcome==='APPROVED'?rec.catalogDecision:null
   });
  }
  return out;
 }
 function read(get,o,query){
  N(query&&typeof query==='object'&&['SELF','PERSON','HISTORY','QUEUE','ADVISORIES','OPTIONS','CATALOG','PREREG_DRAFTS','PRESIDENCY_TASKS'].includes(query.view),'COMMAND_PAYLOAD_INVALID');
  const now=o.clock();
  const c=control(get,o.config,o.identity,now,true,true);
  const ps=c.pilotScope||null;
  const caller=identifyCaller(get,o.identity,now);
  if(query.view==='CATALOG'){
   N(caller.currentDirectors.length>0,'AUTHORIZATION_DENIED');
   const Cat=f4RoleCompetencyCatalog_();
   const canInspectAll=caller.currentDirectors.some(f=>['PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey));
   const allowedAreas=canInspectAll?null:[...new Set(caller.currentDirectors.map(f=>f.scopeKey))];
   const canPropose=caller.currentDirectors.some(f=>['PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey));
   const canEnact=isPresidentOrActiveSubstitute(get,caller,null,now).ok||caller.currentDirectors.some(f=>f.roleKey==='DIRETOR_ADMINISTRATIVO');
   const resolved=resolveEffectiveCatalogAt(get,now);
   const allActs=listCanonicalInstitutionalActs(get);
   const canonicalDecisions=allActs.filter(a=>a.decision!==null);
   const pIdx=readCatalogIndex(get,CATALOG_PROPOSAL_INDEX_PATH,'role-competency-proposal-index-v1');
   const proposals=pIdx.ids.map(pid=>get(CATALOG_PROPOSAL_PREFIX+pid)).filter(Boolean).map(pr=>{
    const expMs=toEpochMs(pr.expiresAt);
    const contentHash=pr.approvedContentHash||Cat.computeCatalogApprovalHash(pr.proposedRoles,pr.effectiveFrom,expMs);
    const changedKeys=[...(pr.diff?.changedRoles||[]).map(x=>x.roleKey),...(pr.diff?.addedRoles||[]).map(x=>x.roleKey),...(pr.diff?.removedRoles||[]).map(x=>x.roleKey)];
    const matchingDecision=canonicalDecisions.find(a=>a.decision.action==='CATALOG_ENACT'&&a.decision.proposalId===pr.proposalId&&a.decision.proposalRevision===pr.revision&&a.decision.targetVersionId===pr.targetVersionId&&a.decision.approvedContentHash===contentHash&&a.decision.effectiveFrom===pr.effectiveFrom&&a.decision.expiresAt===expMs)||null;
    return {
     proposalId:pr.proposalId,revision:pr.revision,status:pr.status,sourceVersionId:pr.sourceVersionId||null,targetVersionId:pr.targetVersionId,
     normativeBasis:pr.normativeBasis,effectiveFrom:pr.effectiveFrom,expiresAt:expMs,reason:pr.reason,
     approvedContentHash:contentHash,changeKind:pr.changeKind||(pr.diff?.hasChanges?'COMPETENCY_CHANGE':'VALIDITY_RENEWAL_NO_CONTENT_CHANGE'),
     hasMatchingApproval:Boolean(matchingDecision),matchingDecisionRecordId:matchingDecision?.recordId||null,
     affectedHolders:countAffectedHoldersForRoles(get,o.config,changedKeys,allowedAreas),
     boardDecisionRef:pr.boardDecisionRef||null,verifiedDecisionKind:pr.verifiedDecisionKind||null,
     diff:pr.diff||null
    };
   });
   return {
    schemaVersion:'member-permissions-catalog-read-v1',
    view:'CATALOG',
    effectiveVersionId:resolved.effective?.versionId||null,
    versions:resolved.versions,
    proposals,
    canonicalDecisions,
    allowedActions:{canPropose,canEnact,canRollback:canEnact}
   };
  }
  if(query.view==='SELF'){
   const idx=readIndex(get,GRANTEE_IDX,caller.personId);
   const grants=idx.grantIds.map(id=>get(GRANT_PREFIX+id)).filter(Boolean).map(g=>summarizeGrant(get,g,now));
   const reqIdx=readGenericIndex(get,REQ_BY_PERSON_IDX,caller.personId,'member-permission-request-index-v1');
   const requests=reqIdx.ids.map(id=>get(REQUEST_PREFIX+id)).filter(Boolean).map(req=>{
    const summary=summarizeRequest(req);
    const labels=resolveResourceLabels(get,req.targets?.allowedResources);
    if(labels.length)summary.resourceLabels=labels;
    return summary;
   });
   const eligibleCapabilities=computeEligibleCapabilities(get,caller,now,o.config);
   const taskIdx=readSimpleIndex(get,PRESIDENCY_TASK_ASSIGNEE_IDX,caller.personId,'member-presidency-task-index-v1');
   const assignedPresidencyTasks=taskIdx.ids.map(id=>get(PRESIDENCY_TASK_PREFIX+id)).filter(Boolean);
   const isRhDir=caller.currentDirectors.some(f=>f.roleKey==='DIRETOR_RECURSOS_HUMANOS');
   const hasRhPrep=grants.some(g=>g.effectiveAuthorized&&g.capabilities.includes('MEMBERS_RH_PREREGISTRATION_PREP'));
   let preregDrafts=[];
   if(isRhDir||hasRhPrep){
    const boards=[...new Set([...caller.currentDirectors.filter(f=>f.roleKey==='DIRETOR_RECURSOS_HUMANOS').map(f=>f.idDiretoria),...caller.currentFunctions.filter(f=>f.scopeKey==='RECURSOS_HUMANOS').map(f=>f.idDiretoria)])];
    const seenD=new Set();
    for(const bid of boards){
     const dIdx=readSimpleIndex(get,PREREG_IDX,bid,'member-prereg-draft-index-v1');
     for(const did of dIdx.ids){
      if(seenD.has(did))continue;seenD.add(did);
      const dd=get(PREREG_DRAFT_PREFIX+did);
      if(dd&&(isRhDir||dd.preparedByPersonId===caller.personId))preregDrafts.push(projectPreregDraft(get,dd,caller,isRhDir||hasRhPrep,isRhDir));
     }
    }
   }
   return {
    schemaVersion:'member-permissions-read-v1',
    view:'SELF',
    personId:caller.personId,
    state:caller.state,
    selfAccess:{origin:'SELF_ACCESS',active:true},
    automaticFunctions:caller.currentFunctions.map(f=>({idVigencia:f.idVigencia,roleKey:f.roleKey,group:f.group,scopeKey:f.scopeKey,boardId:f.idDiretoria,endDate:f.endDateReal||f.endDatePlanned,origin:'ACTIVE_ROLE_FUNCTION'})),
    grants,
    requests,
    eligibleCapabilities,
    assignedPresidencyTasks,
    preregDrafts,
    canCreatePreregDraft:!isRhDir&&hasRhPrep,
    canReviewPreregDraft:isRhDir,
    canDirectRegisterAdmission:isRhDir
   };
  }
  if(query.view==='PREREG_DRAFTS'){
   const isRhDir=caller.currentDirectors.some(f=>f.roleKey==='DIRETOR_RECURSOS_HUMANOS');
   const rhAuth=resolveDelegatedOrDirectorCap(get,caller,'MEMBERS_RH_PREREGISTRATION_PREP','RECURSOS_HUMANOS',now);
   N(isRhDir||rhAuth.ok,'AUTHORIZATION_DENIED');
   const boards=query.boardId?[query.boardId]:[...new Set([...caller.currentDirectors.map(f=>f.idDiretoria),...caller.currentFunctions.map(f=>f.idDiretoria)])];
   const drafts=[];const seen=new Set();
   for(const bid of boards){
    const dIdx=readSimpleIndex(get,PREREG_IDX,bid,'member-prereg-draft-index-v1');
    for(const did of dIdx.ids){
     if(seen.has(did))continue;seen.add(did);
     const dd=get(PREREG_DRAFT_PREFIX+did);
     if(!dd)continue;
     if(isRhDir||dd.preparedByPersonId===caller.personId)drafts.push(projectPreregDraft(get,dd,caller,isRhDir||rhAuth.ok,isRhDir));
    }
   }
   return {schemaVersion:'member-permissions-read-v1',view:'PREREG_DRAFTS',drafts,canCreate:!isRhDir&&rhAuth.ok,canReview:isRhDir,canDirectRegisterAdmission:isRhDir};
  }
  if(query.view==='PRESIDENCY_TASKS'){
   const isPV=caller.currentDirectors.some(f=>['PRESIDENTE','VICE_PRESIDENTE'].includes(f.roleKey));
   const tasks=[];const seen=new Set();
   if(isPV){
    const boards=query.boardId?[query.boardId]:[...new Set(caller.currentDirectors.map(f=>f.idDiretoria))];
    for(const bid of boards){
     const tIdx=readSimpleIndex(get,PRESIDENCY_TASK_BOARD_IDX,bid,'member-presidency-task-index-v1');
     for(const tid of tIdx.ids){
      if(seen.has(tid))continue;seen.add(tid);
      const td=get(PRESIDENCY_TASK_PREFIX+tid);
      if(td)tasks.push(td);
     }
    }
   }else{
    const tIdx=readSimpleIndex(get,PRESIDENCY_TASK_ASSIGNEE_IDX,caller.personId,'member-presidency-task-index-v1');
    for(const tid of tIdx.ids){
     const td=get(PRESIDENCY_TASK_PREFIX+tid);
     if(td)tasks.push(td);
    }
   }
   return {schemaVersion:'member-permissions-read-v1',view:'PRESIDENCY_TASKS',tasks,canAssign:isPV};
  }
  const canInspectAll=caller.currentDirectors.some(f=>['PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey));
  if(query.view==='QUEUE'){
   N(caller.currentDirectors.length>0,'AUTHORIZATION_DENIED');
   const boards=query.boardId?[query.boardId]:[...new Set(caller.currentDirectors.map(f=>f.idDiretoria))];
   N(boards.every(K.id),'COMMAND_PAYLOAD_INVALID');
   const statusFilter=query.statusFilter||'PENDING';
   N(['PENDING','ALL'].includes(statusFilter),'COMMAND_PAYLOAD_INVALID');
   const seenReq=new Set();
   const items=[];
   for(const bid of boards){
    const keys=canInspectAll
     ?[bid+'__ALL']
     :caller.currentDirectors.filter(f=>f.idDiretoria===bid).map(f=>bid+'__'+f.scopeKey);
    for(const qk of [...new Set(keys)]){
     const qIdx=readGenericIndex(get,REQ_QUEUE_IDX,qk,'member-permission-request-index-v1');
     for(const rid of qIdx.ids){
      if(seenReq.has(rid))continue;
      seenReq.add(rid);
      const req=get(REQUEST_PREFIX+rid);
      if(!req||req.schemaVersion!=='member-permission-request-v1')continue;
      if(statusFilter==='PENDING'&&req.status!=='PENDING')continue;
      const summary=summarizeRequest(req);
      const person=get('memberIdentities/'+req.requesterPersonId);
      summary.requesterDisplayName=person?.displayName||req.requesterPersonId;
      summary.requesterInstitutionalCode=person?.institutionalCode||null;
      const labels=resolveResourceLabels(get,req.targets?.allowedResources);
      if(labels.length)summary.resourceLabels=labels;
      items.push(summary);
     }
    }
   }
   items.sort((a,b)=>(b.createdAt||0)-(a.createdAt||0));
   const scopedItems=ps?items.filter(it=>ps.targetPersonIds.includes(it.requesterPersonId)&&(!ps.allowedBoardIds.length||ps.allowedBoardIds.includes(it.boardId))):items;
   return {schemaVersion:'member-permissions-read-v1',view:'QUEUE',statusFilter,items:scopedItems};
  }
  if(query.view==='ADVISORIES'){
   N(caller.currentDirectors.length>0,'AUTHORIZATION_DENIED');
   const ids=new Set();
   if(Array.isArray(query.transitionIds)){
    N(query.transitionIds.length<=50&&query.transitionIds.every(K.id),'COMMAND_PAYLOAD_INVALID');
    for(const tid of query.transitionIds)ids.add(tid);
   }else{
    const boards=query.boardId?[query.boardId]:[...new Set(caller.currentDirectors.map(f=>f.idDiretoria))];
    N(boards.every(K.id),'COMMAND_PAYLOAD_INVALID');
    for(const bid of boards){
     const aIdx=readGenericIndex(get,ADVISORY_IDX_PREFIX,bid,'member-advisory-transition-index-v1');
     for(const tid of aIdx.ids)ids.add(tid);
    }
   }
   const callerAreas=new Set(caller.currentDirectors.map(f=>f.scopeKey));
   const transitions=[];
   for(const tid of ids){
    const w=get(ADVISORY_WIN_PREFIX+tid);
    if(!w)continue;
    if(!canInspectAll&&w.scopeKey&&!callerAreas.has(w.scopeKey))continue;
    transitions.push({
     transitionId:w.transitionId||tid,
     revision:w.revision||1,
     boardId:w.boardId,
     scopeKey:w.scopeKey||null,
     personId:w.personId,
     functionId:w.functionId,
     state:w.state,
     linkPreserved:w.linkPreserved===true,
     successorDirectorPersonId:w.successorDirectorPersonId||null,
     outgoingDirectorPersonId:w.outgoingDirectorPersonId||null,
     windowStartDate:w.windowStartDate||null,
     windowEndDateExclusive:w.windowEndDateExclusive||null,
     windowEndsAtExclusive:w.windowEndsAtExclusive||null,
     restoredPermissions:[]
    });
   }
   const scopedTransitions=ps?transitions.filter(tr=>ps.targetPersonIds.includes(tr.personId)&&(!ps.allowedBoardIds.length||ps.allowedBoardIds.includes(tr.boardId))):transitions;
   return {schemaVersion:'member-permissions-read-v1',view:'ADVISORIES',transitions:scopedTransitions};
  }
  if(query.view==='OPTIONS'){
   N(canInspectAll||caller.currentDirectors.length>0,'AUTHORIZATION_DENIED');
   const callerBoards=[...new Set(caller.currentDirectors.map(f=>f.idDiretoria))];
   const boards=callerBoards.map(bid=>{const bd=get('memberGovernanceBoards/'+bid);return {id:bid,name:bd?.name||bid,startDate:bd?.startDate||null,endDate:bd?.endDate||null};});
   const selectedBoard=query.boardId&&callerBoards.includes(query.boardId)?query.boardId:callerBoards[0];
   const areas=canInspectAll
    ?['PRESIDENCIA','ADMINISTRACAO','COMUNICACAO','EXTENSAO','RECURSOS_HUMANOS','FINANCAS']
    :[...new Set(caller.currentDirectors.filter(f=>f.idDiretoria===selectedBoard).map(f=>f.scopeKey))];
   const root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
   const docPrefix='projects/'+o.config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
   const db=F.connect(o.config);
   const recipientSearch=typeof query.recipientSearch==='string'?query.recipientSearch.trim().toLowerCase():'';
   const recipientLimit=Math.min(Math.max(1,Number.isInteger(query.recipientLimit)?query.recipientLimit:25),50);
   let fnCursorId=typeof query.recipientCursor==='string'&&/^[A-Za-z0-9_-]{1,80}$/.test(query.recipientCursor)?query.recipientCursor:null;
   const recipients=[];
   const seenRec=new Set();
   let hasMoreRecipients=false;
   let nextRecipientCursor=null;
   if(selectedBoard){
    for(let page=0;page<10;page++){
     const fnRows=db.query({
      collection:'memberFunctions',
      filters:[{field:'idDiretoria',op:'EQUAL',value:selectedBoard}],
      order:[{field:'__name__',direction:'ASCENDING'}],
      limit:20,
      ...(fnCursorId?{cursor:[new F.DocumentReference(docPrefix+'memberFunctions/'+fnCursorId)]}:{})
     });
     if(!fnRows.length){hasMoreRecipients=false;nextRecipientCursor=null;break;}
     let stoppedMidPage=false;
     for(let i=0;i<fnRows.length;i++){
      const row=fnRows[i];
      const docId=row.path.split('/')[1];
      const fn=row.data;
      if(!fn||fn.cancelled===true||fn.endDateReal!==null)continue;
      if(!areas.includes(fn.scopeKey))continue;
      const role=fn.idCargo?get('memberRoleCatalog/'+fn.idCargo):null;
      if(!role||role.active!==true)continue;
      if(!['ASSESSORIA','DIRETORIA'].includes(role.group))continue;
      const person=get('memberIdentities/'+fn.idPessoa);
      if(!person||person.active!==true||person.technicalAccount===true)continue;
      if(recipientSearch){
       const hay=[person.displayName||'',person.institutionalCode||'',role.roleKey||'',fn.scopeKey||''].join(' ').toLowerCase();
       if(!hay.includes(recipientSearch))continue;
      }
      const key=fn.idPessoa+'|'+fn.id;
      if(seenRec.has(key))continue;
      seenRec.add(key);
      recipients.push({
       personId:fn.idPessoa,
       displayName:person.displayName||fn.idPessoa,
       institutionalCode:person.institutionalCode||null,
       functionId:fn.id,
       roleKey:role.roleKey,
       group:role.group,
       scopeKey:fn.scopeKey,
       boardId:fn.idDiretoria,
       endDate:fn.endDateReal||fn.endDatePlanned||null
      });
      if(recipients.length>=recipientLimit){
       if(i<fnRows.length-1||fnRows.length===20){
        hasMoreRecipients=true;
        nextRecipientCursor=docId;
       }
       stoppedMidPage=true;
       break;
      }
     }
     if(stoppedMidPage)break;
     if(fnRows.length<20){hasMoreRecipients=false;nextRecipientCursor=null;break;}
     fnCursorId=fnRows.at(-1).path.split('/')[1];
     if(page===9){hasMoreRecipients=true;nextRecipientCursor=fnCursorId;}
    }
   }
   const resources=[];
   if(areas.includes('COMUNICACAO')){
    resources.push({resource:'canonicalEditorial/home',title:'Página Inicial (Área Pública)',kind:'EDITORIAL',date:null,areaScopeKey:'COMUNICACAO',capability:'PUBLIC_CONTENT_DRAFT_EDIT'});
    resources.push({resource:'canonicalEditorial/about',title:'Página Sobre Nós (Área Pública)',kind:'EDITORIAL',date:null,areaScopeKey:'COMUNICACAO',capability:'PUBLIC_CONTENT_DRAFT_EDIT'});
    const commCtrl=get('communicationsControl/current');
    if(commCtrl?.enabled===true){
     let commCursor=null;
     for(let page=0;page<4;page++){
      const commRows=db.query({
       collection:'communicationAnnouncements',
       filters:[],
       order:[{field:'__name__',direction:'ASCENDING'}],
       limit:25,
       ...(commCursor?{cursor:[new F.DocumentReference(docPrefix+'communicationAnnouncements/'+commCursor)]}:{})
      });
      if(!commRows.length)break;
      for(const row of commRows){
       const docId=row.path.split('/')[1];
       const rec=row.data;
       if(!rec||!['DRAFT','RETURNED_FOR_REVIEW'].includes(rec.state))continue;
       const title=rec.input?.content?.title||docId;
       resources.push({resource:'communicationAnnouncements/'+docId,title:String(title).slice(0,120),kind:'COMMUNICATION_ANNOUNCEMENT',date:null,areaScopeKey:'COMUNICACAO',capability:'COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED'});
      }
      if(commRows.length<25)break;
      commCursor=commRows.at(-1).path.split('/')[1];
     }
    }
   }
   if(areas.includes('ADMINISTRACAO')){
    const gov=get('institutionalGovernanceDrafts/current');
    for(const rec of (gov?.records||[])){
     if(rec.minutes&&rec.minutes.access==='BOARD'&&['DRAFT','CORRECTIONS_REQUESTED'].includes(rec.minutes.state)&&rec.minutes.boardId===selectedBoard){
      resources.push({resource:'institutionalGovernanceMinutes/'+rec.id,title:(rec.title||('Ata '+rec.minutes.number)),kind:'MINUTE',date:rec.meetingDate||null,areaScopeKey:'ADMINISTRACAO',capability:'INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'});
     }
    }
   }
   let hasMoreActivities=false;
   let nextActivityCursor=null;
   if(areas.includes('EXTENSAO')||areas.includes('RECURSOS_HUMANOS')){
    const activitySearch=typeof query.activitySearch==='string'?query.activitySearch.trim().toLowerCase():'';
    const activityLimit=Math.min(Math.max(1,Number.isInteger(query.activityLimit)?query.activityLimit:25),50);
    let actCursorId=typeof query.activityCursor==='string'&&/^[A-Za-z0-9_-]{1,128}$/.test(query.activityCursor)?query.activityCursor:null;
    let actAdded=0;
    for(let page=0;page<4;page++){
     const actRows=db.query({
      collection:'canonicalActivities',
      filters:[],
      order:[{field:'__name__',direction:'ASCENDING'}],
      limit:50,
      ...(actCursorId?{cursor:[new F.DocumentReference(docPrefix+'canonicalActivities/'+actCursorId)]}:{})
     });
     if(!actRows.length){hasMoreActivities=false;nextActivityCursor=null;break;}
     let stoppedMidPage=false;
     for(let i=0;i<actRows.length;i++){
      const row=actRows[i];
      const docId=row.path.split('/')[1];
      const act=row.data;
      if(!act||['CANCELLED','ARCHIVED'].includes(act.status))continue;
      if(activitySearch&&!String(act.title||act.id||'').toLowerCase().includes(activitySearch))continue;
      const aid=act.id||docId;
      if(areas.includes('EXTENSAO'))resources.push({resource:'canonicalActivities/'+aid,title:act.title||aid,kind:'ACTIVITY',date:act.civilDate||null,areaScopeKey:'EXTENSAO',capability:'ACTIVITY_EXTENSAO_LOGISTICS'});
      if(areas.includes('RECURSOS_HUMANOS'))resources.push({resource:'canonicalActivities/'+aid,title:act.title||aid,kind:'ACTIVITY',date:act.civilDate||null,areaScopeKey:'RECURSOS_HUMANOS',capability:'ACTIVITY_ATTENDANCE_ORDINARY_CALL'});
      actAdded++;
      if(actAdded>=activityLimit){
       if(i<actRows.length-1||actRows.length===50){
        hasMoreActivities=true;
        nextActivityCursor=docId;
       }
       stoppedMidPage=true;
       break;
      }
     }
     if(stoppedMidPage)break;
     if(actRows.length<50){hasMoreActivities=false;nextActivityCursor=null;break;}
     actCursorId=actRows.at(-1).path.split('/')[1];
     if(page===3){hasMoreActivities=true;nextActivityCursor=actCursorId;}
    }
   }
   const canIntervene=isPresidentOrActiveSubstitute(get,caller,selectedBoard,now).ok;
   const canAssignPresidencyTask=caller.currentDirectors.some(f=>f.idDiretoria===selectedBoard&&['PRESIDENTE','VICE_PRESIDENTE'].includes(f.roleKey));
   const ownIdx=readIndex(get,GRANTEE_IDX,caller.personId);
   const subdelegableGrants=[];
   for(const gid of ownIdx.grantIds){
    const g=get(GRANT_PREFIX+gid);
    if(!g||g.schemaVersion!==G.SCHEMA_V14||!g.active||g.revokedAt!==null||g.suspended===true)continue;
    if(g.grantKind!=='ADDITIONAL_GRANT'||g.subdelegable!==true||(g.subdelegationDepth||0)!==0)continue;
    try{
     const ev=G.evaluateEffectiveDelegation(get,g,now,{requireServerIdentity:false});
     if(ev.authorized===true){
      subdelegableGrants.push({id:g.id,capabilities:g.capabilities||[],areaScopeKey:g.targetAreaScopeKey||g.scopeKeys?.[0]||null,targets:g.targets||null,allowedActions:g.allowedActions||null,expiresAt:g.expiresAt,effectiveExpiresAt:ev.expiresAt});
     }
    }catch(_err){}
   }
   const scopedBoards=ps&&ps.allowedBoardIds.length?boards.filter(b=>ps.allowedBoardIds.includes(b.id)):boards;
   const scopedRecipients=ps?recipients.filter(rec=>ps.targetPersonIds.includes(rec.personId)):recipients;
   const scopedResources=ps&&ps.allowedResources.length?resources.filter(res=>ps.allowedResources.includes(res.resource)):resources;
   const scopedCapabilities=Object.entries(OPERATIONAL_CAPABILITY_AVAILABILITY)
     .filter(([code,meta])=>areas.includes(meta.areaScopeKey)&&(!ps||ps.allowedCapabilities.includes(code)))
     .map(([code,meta])=>({code,...meta}));
   return {
    schemaVersion:'member-permissions-options-v1',
    view:'OPTIONS',
    selectedBoardId:selectedBoard||null,
    boards:scopedBoards,
    areas,
    recipients:scopedRecipients,
    nextRecipientCursor,
    hasMoreRecipients,
    resources:scopedResources,
    nextActivityCursor,
    hasMoreActivities,
    canIntervene,
    canAssignPresidencyTask,
    subdelegableGrants,
    capabilities:scopedCapabilities,
    institutionalActs:listCanonicalInstitutionalActs(get),
    availableModes:[
     {code:'DATE',label:'Data de vencimento',requiresScopeRef:false,requiresResource:false},
     {code:'CYCLE',label:'Ciclo / semestre',requiresScopeRef:true,requiresResource:false},
     {code:'PROJECT',label:'Projeto específico',requiresScopeRef:true,requiresResource:false},
     {code:'EVENT',label:'Evento / atividade',requiresScopeRef:true,requiresResource:true},
     {code:'SUBSTITUTION',label:'Substituição temporária',requiresScopeRef:true,requiresResource:false},
     {code:'FUNCTION_BOUND',label:'Vínculo com a função atual',requiresScopeRef:false,requiresResource:false},
     {code:'DOCUMENT',label:'Documento / página específica',requiresScopeRef:false,requiresResource:true},
     {code:'SINGLE_USE',label:'Uso único',requiresScopeRef:false,requiresResource:true}
    ]
   };
  }
  if(query.view==='PERSON'){
   N(K.id(query.personId),'COMMAND_PAYLOAD_INVALID');
   if(ps)N(ps.targetPersonIds.includes(query.personId),'PILOT_RESOURCE_DENIED');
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
  const callerAreas=[...new Set(caller.currentDirectors.map(f=>f.scopeKey))];
  const limit=Math.min(Math.max(1,Number.isInteger(query.limit)?query.limit:25),50);
  const filters=[];
  if(!canInspectAll){
   const reqArea=typeof query.areaScopeKey==='string'&&callerAreas.includes(query.areaScopeKey)?query.areaScopeKey:callerAreas[0];
   filters.push({field:'areaScopeKey',op:'EQUAL',value:reqArea});
  }else if(typeof query.areaScopeKey==='string'&&/^[A-Z_]{2,40}$/.test(query.areaScopeKey)){
   filters.push({field:'areaScopeKey',op:'EQUAL',value:query.areaScopeKey});
  }
  const filterActionInMemory=typeof query.action==='string'&&/^[A-Z_]{2,48}$/.test(query.action)?query.action:null;
  const targetQuery=typeof query.targetId==='string'&&query.targetId.trim()?query.targetId.trim().toLowerCase():'';
  const reqAreaFilter=filters.find(f=>f.field==='areaScopeKey')?.value||null;
  const root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
  const docPrefix='projects/'+o.config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
  let cursorId=typeof query.cursor==='string'&&/^[0-9]{13}_[a-f0-9]{32}$/.test(query.cursor)?query.cursor:null;
  const db=F.connect(o.config);
  const events=[];
  const seenOps=new Set();
  const batchLimit=Math.min(Math.max(limit,25),50);
  const useSingleActionFilter=filterActionInMemory&&filters.length===0;
  const activeFilters=useSingleActionFilter?[{field:'action',op:'EQUAL',value:filterActionInMemory}]:filters;
  let hasMoreRaw=false;
  let lastScannedId=cursorId;
  // Scan up to 10 raw pages when post-filters (action/targetId) are active so page 1
  // finds matches beyond the first raw slice and never claims false definitive absence.
  const maxBatches=(filterActionInMemory&&!useSingleActionFilter)||targetQuery?10:1;
  for(let batchIdx=0;batchIdx<maxBatches;batchIdx++){
   const rows=db.query({
    collection:'memberPermissionHistoryEvents',
    filters:activeFilters,
    order:[{field:'__name__',direction:'ASCENDING'}],
    limit:batchLimit+1,
    ...(cursorId?{cursor:[new F.DocumentReference(docPrefix+HISTORY_EVENT_PREFIX+cursorId)]}:{})
   });
   const moreAfterBatch=rows.length>batchLimit;
   const slice=rows.slice(0,batchLimit);
   if(!slice.length){hasMoreRaw=false;break;}
   let stoppedFull=false;
   for(let i=0;i<slice.length;i++){
    const r=slice[i];
    const eid=r.data.eventId||r.path.split('/')[1];
    lastScannedId=eid;
    const ev={
     eventId:eid,
     operationId:r.data.operationId,
     action:r.data.action,
     targetId:r.data.targetId,
     areaScopeKey:r.data.areaScopeKey||'GERAL',
     actorPersonId:r.data.actorPersonId,
     reason:r.data.reason||null,
     at:r.data.at
    };
    if(!useSingleActionFilter&&filterActionInMemory&&ev.action!==filterActionInMemory)continue;
    if(targetQuery&&!String(ev.targetId||'').toLowerCase().includes(targetQuery))continue;
    if(ps){
     if(!ps.allowedActions.includes(ev.action))continue;
     const targetPerson=r.data.granteePersonId||null;
     if(targetPerson&&!ps.targetPersonIds.includes(targetPerson))continue;
     if(['GRANT_ISSUE','GRANT_SUSPEND','GRANT_RESTORE','GRANT_REVOKE'].includes(ev.action)){
      const gd=ev.targetId?get(GRANT_PREFIX+ev.targetId):null;
      if(!gd||!ps.targetPersonIds.includes(gd.granteePersonId))continue;
      if(ps.allowedBoardIds.length>0&&!ps.allowedBoardIds.includes(gd.boardId))continue;
      if(!Array.isArray(gd.capabilities)||!gd.capabilities.every(cap=>ps.allowedCapabilities.includes(cap)))continue;
      if(ps.allowedResources.length>0&&(!Array.isArray(gd.targets?.allowedResources)||!gd.targets.allowedResources.length||!gd.targets.allowedResources.every(res=>ps.allowedResources.includes(res))))continue;
     }else if(['REQUEST_CREATE','REQUEST_CANCEL','REQUEST_DECIDE'].includes(ev.action)){
      const rd=ev.targetId?get(REQUEST_PREFIX+ev.targetId):null;
      if(!rd||!ps.targetPersonIds.includes(rd.requesterPersonId))continue;
      if(ps.allowedBoardIds.length>0&&!ps.allowedBoardIds.includes(rd.boardId))continue;
     }else if(!targetPerson){
      continue;
     }
    }
    if(seenOps.has(ev.operationId))continue;
    seenOps.add(ev.operationId);
    events.push(ev);
    if(events.length>=limit){
     hasMoreRaw=i<slice.length-1||moreAfterBatch;
     stoppedFull=true;
     break;
    }
   }
   if(stoppedFull)break;
   hasMoreRaw=moreAfterBatch;
   if(!moreAfterBatch)break;
   cursorId=lastScannedId;
  }
  // Backward-compatible read merge of legacy single-doc history ONLY when raw collection is exhausted.
  if(!hasMoreRaw&&canInspectAll&&events.length<limit){
   const legacy=get(HISTORY_PATH);
   if(Array.isArray(legacy?.events)&&legacy.events.length>0){
    const legacyMatches=[];
    for(const ev of [...legacy.events].reverse()){
     if(!ev||seenOps.has(ev.operationId))continue;
     if(reqAreaFilter&&reqAreaFilter!=='GERAL'&&(ev.areaScopeKey||'GERAL')!==reqAreaFilter)continue;
     if(filterActionInMemory&&ev.action!==filterActionInMemory)continue;
     if(targetQuery&&!String(ev.targetId||'').toLowerCase().includes(targetQuery))continue;
     seenOps.add(ev.operationId);
     legacyMatches.push({eventId:'LEGACY_'+ev.operationId,operationId:ev.operationId,action:ev.action,targetId:ev.targetId,areaScopeKey:ev.areaScopeKey||'GERAL',actorPersonId:ev.actorPersonId,reason:ev.reason||null,at:ev.at});
    }
    legacyMatches.sort((a,b)=>(b.at||0)-(a.at||0));
    for(const lm of legacyMatches){
     if(events.length>=limit)break;
     events.push(lm);
    }
   }
  }
  const nextCursor=hasMoreRaw&&lastScannedId?lastScannedId:null;
  const scopedEvents=ps?events.filter(ev=>ps.allowedActions.includes(ev.action)):events;
  return {schemaVersion:'member-permissions-read-v1',view:'HISTORY',events:scopedEvents,nextCursor,hasMore:hasMoreRaw};
 }

 return {CONTROL,TYPE,GRANT_PREFIX,GRANTEE_IDX,GRANTOR_IDX,CHILD_IDX,HISTORY_PATH,HISTORY_EVENT_PREFIX,PREREG_DRAFT_PREFIX,PRESIDENCY_TASK_PREFIX,ADVISORY_WIN_PREFIX,ADVISORY_IDX_PREFIX,REQUEST_PREFIX,REQ_BY_PERSON_IDX,REQ_QUEUE_IDX,ACTIONS,OPERATIONAL_CAPABILITY_AVAILABILITY,control,preview,digest,status,execute,read,readIndex,summarizeGrant,summarizeRequest};
}
