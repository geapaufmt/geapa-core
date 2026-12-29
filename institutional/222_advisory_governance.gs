// Pure domain / planning model for advisory transition on board change
// (Decisão 06 / D-11 — 26/12/2026).
// Zero automatic live writes; zero permission inheritance during the
// 15-day confirmation window; immediate revocation of outgoing delegations.
// Proposed technical convention for window start/end and missing successor
// is explicitly tagged and does not replace a formal institutional act.

function f4AdvisoryTransition_(){
 const C=f4Core_(),N=C.need;
 const CONFIRMATION_WINDOW_DAYS=15;
 const shiftDays=(iso,days)=>{C.civilStart(iso);return new Date(Date.parse(iso+'T00:00:00Z')+days*86400000).toISOString().slice(0,10);};
 const isEndedBy=(adv,refDate)=>Boolean(adv.cancelled===true||adv.endDateReal!==null||(adv.endDatePlanned&&adv.endDatePlanned<refDate));

 function planBoardChangeTransition(input){
  N(input&&typeof input==='object'&&C.id(input.boardId)&&typeof input.boardTransitionDate==='string','COMMAND_PAYLOAD_INVALID');
  C.civilStart(input.boardTransitionDate);
  const now=Number.isSafeInteger(input.now)?input.now:Date.now();
  const outgoing=input.outgoingDirector;
  N(outgoing&&C.id(outgoing.personId)&&C.id(outgoing.functionId),'COMMAND_PAYLOAD_INVALID');
  const successor=input.successorDirector||null;
  if(successor)N(C.id(successor.personId)&&C.id(successor.functionId)&&typeof successor.investitureDate==='string','COMMAND_PAYLOAD_INVALID');
  const windowStartDate=successor?successor.investitureDate:input.boardTransitionDate;
  C.civilStart(windowStartDate);
  const windowEndDateExclusive=shiftDays(windowStartDate,CONFIRMATION_WINDOW_DAYS);
  const windowEndsAtExclusive=C.civilStart(windowEndDateExclusive);

  // Immediately revoke ALL delegations granted by the outgoing titular director function
  // AND any dependent subdelegations linked via sourceGrantId (PERM-15 / PERM-21).
  // Under role accumulation, match grantorFunctionId strictly when present so
  // delegations from another still-active function held by the same person are preserved.
  const rawDelegations=Array.isArray(input.delegations)?input.delegations:[];
  const revokedIds=new Set();
  for(const d of rawDelegations){
   if(!d||d.active===false)continue;
   const matches=C.id(d.grantorFunctionId)
    ? d.grantorFunctionId===outgoing.functionId
    : (d.grantedByPersonId===outgoing.personId||d.grantorPersonId===outgoing.personId);
   if(matches&&C.id(d.id))revokedIds.add(d.id);
  }
  let added=true;
  while(added){
   added=false;
   for(const d of rawDelegations){
    if(!d||d.active===false||!C.id(d.id)||revokedIds.has(d.id))continue;
    if(C.id(d.sourceGrantId)&&revokedIds.has(d.sourceGrantId)){
     revokedIds.add(d.id);
     added=true;
    }
   }
  }
  const revokedDelegations=rawDelegations
   .filter(d=>d&&d.active!==false&&revokedIds.has(d.id))
   .map(d=>({
    delegationId:d.id,
    granteePersonId:d.granteePersonId||d.idPessoa||null,
    grantorFunctionId:d.grantorFunctionId||outgoing.functionId,
    scopeKey:d.scopeKey||(Array.isArray(d.scopeKeys)?d.scopeKeys[0]:null)||null,
    capability:d.capability||(Array.isArray(d.capabilities)?d.capabilities[0]:null)||null,
    previousState:'ACTIVE',
    nextState:'REVOKED_ON_TITULAR_EXIT',
    revokedAt:now,
    effectiveImmediately:true,
    appliesToOpenSessions:true
   }));

  // Evaluate each advisor link without reactivating ended/expired records.
  const rawAdvisors=Array.isArray(input.advisors)?input.advisors:[];
  const advisorTransitions=rawAdvisors.map(adv=>{
   N(adv&&C.id(adv.personId)&&C.id(adv.functionId),'COMMAND_PAYLOAD_INVALID');
   const base={
    personId:adv.personId,
    functionId:adv.functionId,
    boardId:input.boardId,
    outgoingDirectorPersonId:outgoing.personId,
    successorDirectorPersonId:successor?successor.personId:null,
    endDatePlanned:adv.endDatePlanned||null,
    endDateReal:adv.endDateReal||null,
    windowStartDate,
    windowEndDateExclusive,
    windowEndsAtExclusive,
    conventionStatus:'PROPOSED_TECHNICAL_CONVENTION',
    activeDelegatedPermissions:[],
    grantsNewPermissionsDuringWindow:false,
    restoredPermissions:[]
   };
   if(isEndedBy(adv,input.boardTransitionDate)){
    return {...base,state:'ENDED_NOT_REACTIVATED',linkPreserved:false,reactivatesExpiredLink:false};
   }
   if(!successor){
    return {
     ...base,
     state:'AWAITING_SUCCESSOR',
     successorAbsent:true,
     linkPreserved:true,
     requiresPresidentialInterventionOrSuccessor:true,
     reactivatesExpiredLink:false
    };
   }
   return {
    ...base,
    state:now>=windowEndsAtExclusive?'EXPIRED_UNCONFIRMED':'CONFIRMATION_PENDING',
    successorAbsent:false,
    linkPreserved:now<windowEndsAtExclusive,
    reactivatesExpiredLink:false
   };
  });

  return {
   planningOnly:true,
   boardId:input.boardId,
   boardTransitionDate:input.boardTransitionDate,
   confirmationWindowDays:CONFIRMATION_WINDOW_DAYS,
   windowStartDate,
   windowEndDateExclusive,
   windowEndsAtExclusive,
   conventionStatus:'PROPOSED_TECHNICAL_CONVENTION',
   conventionNote:'Convenção técnica proposta (sujeita a formalização): início na investidura do sucessor (ou início da transição se ausente), duração de 15 dias corridos em America/Cuiaba; na ausência de sucessor, delegações cessam e o vínculo aguarda sucessor ou intervenção presidencial justificada.',
   outgoingDirector:outgoing,
   successorDirector:successor,
   requiresEpochBump:revokedDelegations.length>0,
   revokedDelegations,
   advisorTransitions
  };
 }

 function resolveAdvisorConfirmation(windowRecord,action,actor,now){
  N(windowRecord&&typeof windowRecord==='object'&&['CONFIRM','DECLINE','EXPIRE'].includes(action),'COMMAND_PAYLOAD_INVALID');
  N(Number.isSafeInteger(now),'COMMAND_PAYLOAD_INVALID');
  if(windowRecord.state==='ENDED_NOT_REACTIVATED')C.fail('TARGET_FUNCTION_EXPIRED');
  if(windowRecord.endDateReal!==null)C.fail('TARGET_FUNCTION_EXPIRED');
  if(windowRecord.endDatePlanned&&C.civilStart(C.nextDay(windowRecord.endDatePlanned))<=now)C.fail('TARGET_FUNCTION_EXPIRED');

  const isExpired=now>=windowRecord.windowEndsAtExclusive;
  if(action==='EXPIRE'){
   N(isExpired,'VOTING_STILL_OPEN');
   return {
    ...windowRecord,
    state:'EXPIRED_UNCONFIRMED',
    linkPreserved:false,
    activeDelegatedPermissions:[],
    restoredPermissions:[],
    grantsNewPermissionsDuringWindow:false,
    resolvedAt:now,
    resolvedByPersonId:actor?.personId||null,
    reason:'CONFIRMATION_WINDOW_EXPIRED_15_DAYS'
   };
  }

  N(actor&&C.id(actor.personId),'AUTHORIZATION_DENIED');
  const isSuccessor=windowRecord.successorDirectorPersonId&&actor.personId===windowRecord.successorDirectorPersonId;
  const isPresIntervention=actor.isPresident===true&&typeof actor.justification==='string'&&actor.justification.trim().length>=10;
  N(isSuccessor||isPresIntervention,'AUTHORIZATION_DENIED');

  if(action==='CONFIRM'){
   N(!isExpired,'ADVISORY_CONFIRMATION_EXPIRED');
   // Confirming an advisor preserves the link ONLY; old delegated permissions are NEVER restored.
   return {
    ...windowRecord,
    state:'CONFIRMED',
    linkPreserved:true,
    activeDelegatedPermissions:[],
    restoredPermissions:[],
    grantsNewPermissionsDuringWindow:false,
    resolvedAt:now,
    resolvedByPersonId:actor.personId,
    presidentialIntervention:isPresIntervention&&!isSuccessor?{actorPersonId:actor.personId,justification:actor.justification.trim(),at:now}:null
   };
  }

  return {
   ...windowRecord,
   state:'DECLINED_ENDED',
   linkPreserved:false,
   activeDelegatedPermissions:[],
   restoredPermissions:[],
   grantsNewPermissionsDuringWindow:false,
   resolvedAt:now,
   resolvedByPersonId:actor.personId,
   presidentialIntervention:isPresIntervention&&!isSuccessor?{actorPersonId:actor.personId,justification:actor.justification.trim(),at:now}:null
  };
 }

 function planDelegationRevocationWrites(get,transitionPlan,now){
  N(typeof get==='function'&&transitionPlan&&typeof transitionPlan==='object'&&Number.isSafeInteger(now),'COMMAND_PAYLOAD_INVALID');
  const revoked=Array.isArray(transitionPlan.revokedDelegations)?transitionPlan.revokedDelegations:[];
  if(!revoked.length)return {planningOnly:true,writes:[],revokedGrantIds:[],revokedPolicyIds:[],bumpedSubjectIds:[],authorityControlBumped:false};
  const copy=v=>JSON.parse(JSON.stringify(v));
  const writes=[],revokedGrantIds=[],revokedPolicyIds=[],touchedSubjects=new Set();
  for(const del of revoked){
   if(!del||!C.id(del.delegationId))continue;
   const gPath='memberExplicitGrants/'+del.delegationId;
   const pPath='memberAuthzPolicies/'+del.delegationId;
   const g=get(gPath);
   const p=!g?get(pPath):null;
   if(g){
    N(g.active!==false||g.revokedReason==='TITULAR_EXIT','OPERATION_CONFLICT');
    const nextG={...copy(g),revision:(g.revision||0)+1,active:false,revokedAt:now,revokedReason:'TITULAR_EXIT'};
    writes.push({path:gPath,expectedRevision:g.revision||0,data:nextG});
    revokedGrantIds.push(del.delegationId);
    const granteePid=C.id(g.granteePersonId)?g.granteePersonId:(C.id(g.idPessoa)?g.idPessoa:(C.id(del.granteePersonId)?del.granteePersonId:null));
    if(granteePid)touchedSubjects.add(granteePid);
   }else if(p){
    const nextP={...copy(p),revision:(p.revision||0)+1,active:false,revokedAt:now,revokedReason:'TITULAR_EXIT'};
    writes.push({path:pPath,expectedRevision:p.revision||0,data:nextP});
    revokedPolicyIds.push(del.delegationId);
    if(C.id(del.granteePersonId))touchedSubjects.add(del.granteePersonId);
   }else if(C.id(del.granteePersonId)){
    touchedSubjects.add(del.granteePersonId);
   }
  }
  const bumpedSubjectIds=[];
  for(const pid of [...touchedSubjects].sort()){
   const sPath='memberAuthzSubjects/'+pid;
   const s=get(sPath);
   if(s){
    writes.push({path:sPath,expectedRevision:s.revision||0,data:{...copy(s),revision:(s.revision||0)+1,authzEpoch:(s.authzEpoch||0)+1}});
    bumpedSubjectIds.push(pid);
   }
  }
  let authorityControlBumped=false;
  const ctrl=get('memberAuthorityControl/MEMBERS');
  if(ctrl&&(revokedGrantIds.length||revokedPolicyIds.length||bumpedSubjectIds.length)){
   writes.push({path:'memberAuthorityControl/MEMBERS',expectedRevision:ctrl.revision||0,data:{...copy(ctrl),revision:(ctrl.revision||0)+1,policyEpoch:(ctrl.policyEpoch||0)+1,readAuthzEpoch:(ctrl.readAuthzEpoch||0)+1}});
   authorityControlBumped=true;
  }
  return {planningOnly:true,writes,revokedGrantIds,revokedPolicyIds,bumpedSubjectIds,authorityControlBumped};
 }

 function collectCanonicalDependentGrants(get,grantorFunctionId){
  N(typeof get==='function'&&C.id(grantorFunctionId),'COMMAND_PAYLOAD_INVALID');
  const idx=get('memberExplicitGrantGrantorIndexes/'+grantorFunctionId);
  const rootIds=Array.isArray(idx?.grantIds)?idx.grantIds:[];
  const seen=new Set(),out=[];
  const enqueue=(gid)=>{
   if(!C.id(gid)||seen.has(gid))return;
   seen.add(gid);
   const g=get('memberExplicitGrants/'+gid);
   if(g&&g.active!==false)out.push(g);
   const children=get('memberExplicitGrantChildIndexes/'+gid);
   if(Array.isArray(children?.grantIds)){
    for(const cid of children.grantIds){
     if(C.id(cid)&&!seen.has(cid)){
      seen.add(cid);
      const cg=get('memberExplicitGrants/'+cid);
      if(cg&&cg.active!==false)out.push(cg);
     }
    }
   }
  };
  for(const gid of rootIds)enqueue(gid);
  return out;
 }

 function planBoardChangeTransitionCanonical(get,input){
  N(typeof get==='function'&&input&&typeof input==='object'&&input.outgoingDirector&&C.id(input.outgoingDirector.functionId),'COMMAND_PAYLOAD_INVALID');
  const canonicalDelegations=collectCanonicalDependentGrants(get,input.outgoingDirector.functionId);
  // Canonical source takes absolute precedence over any caller-supplied delegation list.
  const mergedDelegations=[...canonicalDelegations];
  const seen=new Set(mergedDelegations.map(d=>d.id));
  for(const d of (Array.isArray(input.delegations)?input.delegations:[])){
   if(d&&C.id(d.id)&&!seen.has(d.id)){
    const stored=get('memberExplicitGrants/'+d.id);
    if(stored&&stored.active!==false){
     mergedDelegations.push(stored);
     seen.add(d.id);
    }
   }
  }
  return planBoardChangeTransition({...input,delegations:mergedDelegations});
 }

 // PERM-21: Record successor investiture during an active AWAITING_SUCCESSOR wait.
 // Preserves the original running window without restarting on mere re-execution,
 // and refuses to reactivate ended or expired advisory links.
 function recordSuccessorInvestiture(windowRecord,successor,now){
  N(windowRecord&&typeof windowRecord==='object'&&successor&&typeof successor==='object'&&Number.isSafeInteger(now),'COMMAND_PAYLOAD_INVALID');
  N(C.id(successor.personId)&&C.id(successor.functionId)&&typeof successor.investitureDate==='string','COMMAND_PAYLOAD_INVALID');
  C.civilStart(successor.investitureDate);
  if(['ENDED_NOT_REACTIVATED','DECLINED_ENDED','EXPIRED_UNCONFIRMED'].includes(windowRecord.state)){
   C.fail('TARGET_FUNCTION_EXPIRED');
  }
  if(windowRecord.endDateReal!==null)C.fail('TARGET_FUNCTION_EXPIRED');
  if(windowRecord.endDatePlanned&&C.civilStart(C.nextDay(windowRecord.endDatePlanned))<=now)C.fail('TARGET_FUNCTION_EXPIRED');
  if(now>=windowRecord.windowEndsAtExclusive)C.fail('ADVISORY_CONFIRMATION_EXPIRED');
  // Idempotent re-execution for the same successor preserves the exact window without restarting it.
  if(windowRecord.state==='CONFIRMATION_PENDING'&&windowRecord.successorDirectorPersonId===successor.personId){
   return {...windowRecord};
  }
  N(windowRecord.state==='AWAITING_SUCCESSOR','PROCEDURE_STATE_INVALID');
  return {
   ...windowRecord,
   state:'CONFIRMATION_PENDING',
   successorAbsent:false,
   successorDirectorPersonId:successor.personId,
   successorDirectorFunctionId:successor.functionId,
   successorInvestitureDate:successor.investitureDate,
   requiresPresidentialInterventionOrSuccessor:false,
   // Do NOT extend/restart an already-running deadline; keep the earlier bound (America/Cuiaba civil convention).
   windowStartDate:windowRecord.windowStartDate,
   windowEndDateExclusive:windowRecord.windowEndDateExclusive,
   windowEndsAtExclusive:windowRecord.windowEndsAtExclusive,
   activeDelegatedPermissions:[],
   grantsNewPermissionsDuringWindow:false,
   restoredPermissions:[],
   reactivatesExpiredLink:false
  };
 }

 return {CONFIRMATION_WINDOW_DAYS,planBoardChangeTransition,planBoardChangeTransitionCanonical,collectCanonicalDependentGrants,recordSuccessorInvestiture,resolveAdvisorConfirmation,planDelegationRevocationWrites};
}
