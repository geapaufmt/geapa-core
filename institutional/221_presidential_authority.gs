// Unified presidential authority resolution and protected OP-085 record model.
// Distinguishes titular presidency, formal substitution (absence/impediment),
// interim vice-presidency on verified vacancy (Art. 26 par. unico), and
// ambiguous dual vacancy (no automatic assignment).
// OP-085 remains gated behind institutionalPresidentialSubstitutionControl/current
// until institutional governance defines who is allowed to formalize substitutions.
// Never exposed as an open HTTP route in Onda 2B.1.

function f4PresidentialAuthority_(){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),copy=v=>F.decode(F.encode(v)),hash=v=>C.hash(F.encode(v));
 const SUB_PATH='institutionalPresidentialSubstitutions/current';
 const CONTROL_PATH='institutionalPresidentialSubstitutionControl/current';
 const RECEIPT_PREFIX='presidentialSubstitutionReceipts/';
 const AUDIT_PREFIX='presidentialSubstitutionAudit/';
 const text=(v,min,max)=>typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);
 const todayOf=now=>{
  if(typeof f4ActivitiesDate_==='function')return f4ActivitiesDate_().civilDate(now);
  return new Date(now-4*3600000).toISOString().slice(0,10);
 };
 const isActiveFn=(f,today)=>{
  if(!f||f.cancelled===true||f.endDateReal)return false;
  const start=f.startDate||'',end=f.endDatePlanned||'';
  return (!start||today>=start)&&(!end||today<=end);
 };

 function normalizeSubstitution(sub){
  if(!sub||typeof sub!=='object'||sub.active!==true)return null;
  const personId=sub.substitutePersonId||sub.personId||null;
  const functionId=sub.substituteFunctionId||sub.functionId||null;
  return {
   ...sub,
   personId,
   functionId,
   kind:sub.kind||'ABSENCE_OR_IMPEDIMENT'
  };
 }

 function isSubstitutionActive(rawSub,boardId,personId,functionId,now,opts={}){
  const sub=normalizeSubstitution(rawSub);
  if(!sub)return false;
  if(sub.kind!=='ABSENCE_OR_IMPEDIMENT')return false;
  if(sub.personId!==personId||sub.functionId!==functionId)return false;
  if(sub.authorizedByPersonId&&sub.authorizedByPersonId===personId)return false;
  if(!Number.isSafeInteger(sub.startsAt)||!Number.isSafeInteger(sub.endsAt)||sub.startsAt>now||now>=sub.endsAt)return false;
  if(opts.requireBoard===true||sub.boardId!==undefined){
   if(!boardId||sub.boardId!==boardId)return false;
  }
  if(opts.requireReason===true){
   if(!text(sub.reason,5,500))return false;
  }else if(sub.reason!==undefined&&typeof sub.reason==='string'&&sub.reason.trim().length<5){
   return false;
  }
  return true;
 }

 function hasActiveSubstitution(get,boardId,personId,functionId,now,opts={}){
  const raw=(get&&get(SUB_PATH))||opts.legacyFallback||null;
  return isSubstitutionActive(raw,boardId,personId,functionId,now,opts);
 }

 function findActiveBoardRoles(get,boardId,today,config=null,opts={}){
  if(!config||opts.allowQuery!==true)return {verified:false,hasPresident:null,hasVice:null,source:'UNAVAILABLE'};
  const board=get('memberGovernanceBoards/'+boardId);
  if(!board||(board.startDate&&today<board.startDate)||(board.endDate&&today>board.endDate)){
   return {verified:false,hasPresident:null,hasVice:null,source:'BOARD_UNAVAILABLE'};
  }
  let fns;
  try{
   fns=F.connect(config).query({collection:'memberFunctions',filters:[{field:'idDiretoria',op:'EQUAL',value:boardId}],limit:50,order:[{field:'__name__',direction:'ASCENDING'}]});
  }catch{
   return {verified:false,hasPresident:null,hasVice:null,source:'QUERY_ERROR'};
  }
  if(!Array.isArray(fns)||fns.length===0||fns.length>=50){
   return {verified:false,hasPresident:null,hasVice:null,source:'QUERY_INCOMPLETE'};
  }
  let hasPresident=false,hasVice=false,sawExpectedVice=!opts.expectedViceFunctionId;
  for(const row of fns){
   const f=row?.data;
   if(!f||!isActiveFn(f,today))continue;
   if(f.idDiretoria!==boardId)continue;
   if(opts.expectedViceFunctionId&&f.id===opts.expectedViceFunctionId)sawExpectedVice=true;
   if(!f.idCargo)return {verified:false,hasPresident:null,hasVice:null,source:'ROLE_MISSING'};
   const role=get('memberRoleCatalog/'+f.idCargo);
   if(!role)return {verified:false,hasPresident:null,hasVice:null,source:'ROLE_MISSING'};
   if(f.scopeKey!=='PRESIDENCIA')continue;
   if(role.roleKey==='PRESIDENTE')hasPresident=true;
   if(role.roleKey==='VICE_PRESIDENTE')hasVice=true;
  }
  if(!sawExpectedVice)return {verified:false,hasPresident:null,hasVice:null,source:'EXPECTED_VICE_NOT_CONFIRMED'};
  return {verified:true,hasPresident,hasVice,source:'QUERY'};
 }

 // Unified resolution of presidential authority for a canonical actor.
 // Vacancy NEVER accepts a caller-supplied flag, missing data, or query error.
 function resolve(get,actorPersonId,boardId,now,opts={}){
  const empty={authorized:false,kind:null,functionId:null,boardId:boardId||null,substitutionRef:null,reason:null};
  if(!get||!C.id(actorPersonId)||!Number.isSafeInteger(now))return empty;
  const today=todayOf(now);
  const head=get('memberAggregateHeads/'+actorPersonId);
  if(!head?.paths)return empty;
  let activePres=null,activeVice=null;
  for(const path of head.paths){
   if(!path.startsWith('memberFunctions/'))continue;
   const f=get(path);
   if(!isActiveFn(f,today))continue;
   if(boardId&&f.idDiretoria!==boardId)continue;
   const role=f.idCargo&&get('memberRoleCatalog/'+f.idCargo);
   if(!role||f.scopeKey!=='PRESIDENCIA')continue;
   if(role.roleKey==='PRESIDENTE')activePres=f;
   if(role.roleKey==='VICE_PRESIDENTE')activeVice=f;
  }
  if(activePres){
   return {authorized:true,kind:'PRESIDENTE',functionId:activePres.id,boardId:activePres.idDiretoria||boardId||null,substitutionRef:null,reason:null};
  }
  const targetBoard=boardId||activeVice?.idDiretoria||null;
  if(!activeVice){
   if(targetBoard&&opts.allowQuery===true&&opts.config){
    const roles=findActiveBoardRoles(get,targetBoard,today,opts.config,{allowQuery:true});
    if(roles.verified===true&&roles.hasPresident===false&&roles.hasVice===false){
     return {...empty,boardId:targetBoard,kind:'VACANT_PRESIDENCY_AND_VICE_AMBIGUOUS',reason:'SENIORITY_CRITERION_AMBIGUOUS'};
    }
   }
   return empty;
  }
  const subDoc=get(SUB_PATH);
  const rawSub=subDoc||opts.legacyFallback||null;
  if(isSubstitutionActive(rawSub,targetBoard,actorPersonId,activeVice.id,now,opts)){
   return {authorized:true,kind:'VICE_PRESIDENTE_SUBSTITUICAO',functionId:activeVice.id,boardId:targetBoard,substitutionRef:subDoc?SUB_PATH:'LEGACY_CONTROL_FALLBACK',reason:null};
  }
  if(targetBoard&&opts.allowQuery===true&&opts.config){
   const roles=findActiveBoardRoles(get,targetBoard,today,opts.config,{allowQuery:true,expectedViceFunctionId:activeVice.id});
   if(roles.verified===true&&roles.hasPresident===false&&roles.hasVice===true){
    return {authorized:true,kind:'VICE_PRESIDENTE_VACANCIA',functionId:activeVice.id,boardId:targetBoard,substitutionRef:null,reason:null};
   }
   return {...empty,boardId:targetBoard,reason:roles.verified===true?'PRESIDENTIAL_SUBSTITUTION_REQUIRED':'BOARD_COMPOSITION_UNAVAILABLE'};
  }
  if(targetBoard){
   return {...empty,boardId:targetBoard,reason:'PRESIDENTIAL_SUBSTITUTION_REQUIRED'};
  }
  return empty;
 }

 // Protected OP-085 record model & planner (no automatic HTTP exposure).
 // Starting/ending/revoking/recovering NEVER requires action from an absent President.
 function validateControl(ctrl,config,now){
  N(ctrl&&ctrl.schemaVersion==='presidential-substitution-control-v1','PILOT_DISABLED');
  if(config?.projectId)N(ctrl.projectId===config.projectId,'PILOT_DISABLED');
  N(ctrl.enabled===true,'PILOT_DISABLED');
  N(Array.isArray(ctrl.allowedFormalizerRoles)&&ctrl.allowedFormalizerRoles.length>0&&ctrl.allowedFormalizerRoles.every(r=>typeof r==='string'&&/^[A-Z_]{3,40}$/.test(r)),'PILOT_DISABLED');
  N(Number.isSafeInteger(ctrl.startsAt)&&Number.isSafeInteger(ctrl.expiresAt)&&ctrl.startsAt<=now&&now<ctrl.expiresAt,'PILOT_DISABLED');
  return ctrl;
 }

 function planMutation(get,o,input){
  C.exact(input,['action','expectedRevision','boardId','substitutePersonId','substituteFunctionId','kind','startsAt','endsAt','reason','evidenceRef']);
  N(['START','END','REVOKE'].includes(input.action)&&C.rev(input.expectedRevision)&&C.id(input.boardId)&&C.id(input.substitutePersonId)&&C.id(input.substituteFunctionId)&&C.op(o.operationId),'COMMAND_PAYLOAD_INVALID');
  const now=o.clock();
  const ctrl=validateControl(get(CONTROL_PATH),o.config,now);
  const actorPersonId=o.actorPersonId;
  N(C.id(actorPersonId),'AUTHORIZATION_DENIED');
  const actorRoles=(o.actorRoles||[]).filter(r=>typeof r==='string');
  N(actorRoles.some(r=>ctrl.allowedFormalizerRoles.includes(r)),'AUTHORIZATION_DENIED');
  N(text(input.reason,10,500),'COMMAND_PAYLOAD_INVALID');
  const existing=get(SUB_PATH)||null;
  const currentRev=existing?.revision||0;
  N(input.expectedRevision===currentRev,'REVISION_CONFLICT');
  N(!get(RECEIPT_PREFIX+o.operationId),'OPERATION_CONFLICT');

  if(input.action==='START'){
   N(input.kind==='ABSENCE_OR_IMPEDIMENT','COMMAND_PAYLOAD_INVALID');
   // Self-grant is strictly prohibited even for allowed formalizer roles.
   N(actorPersonId!==input.substitutePersonId,'PRESIDENTIAL_SUBSTITUTION_SELF_GRANT_DENIED');
   N(Number.isSafeInteger(input.startsAt)&&Number.isSafeInteger(input.endsAt)&&input.startsAt<input.endsAt&&input.endsAt>now,'COMMAND_PAYLOAD_INVALID');
   N(input.evidenceRef===null||C.id(input.evidenceRef),'COMMAND_PAYLOAD_INVALID');
   const viceFn=get('memberFunctions/'+input.substituteFunctionId);
   const viceRole=viceFn?.idCargo&&get('memberRoleCatalog/'+viceFn.idCargo);
   N(viceFn&&viceFn.idPessoa===input.substitutePersonId&&viceFn.idDiretoria===input.boardId&&isActiveFn(viceFn,todayOf(now))&&viceRole?.roleKey==='VICE_PRESIDENTE'&&viceFn.scopeKey==='PRESIDENCIA','TARGET_FUNCTION_INVALID');
   N(!existing||existing.active!==true||existing.endsAt<=now,'OPERATION_CONFLICT');
   const nextDoc={
    schemaVersion:'presidential-substitution-v1',
    id:'current',
    revision:currentRev+1,
    active:true,
    kind:'ABSENCE_OR_IMPEDIMENT',
    boardId:input.boardId,
    personId:input.substitutePersonId,
    functionId:input.substituteFunctionId,
    substitutePersonId:input.substitutePersonId,
    substituteFunctionId:input.substituteFunctionId,
    authorizedByPersonId:actorPersonId,
    startsAt:input.startsAt,
    endsAt:input.endsAt,
    reason:input.reason,
    evidenceRef:input.evidenceRef,
    operationId:o.operationId,
    updatedAt:now
   };
   const audit={schemaVersion:'presidential-substitution-audit-v1',operationId:o.operationId,action:'START',actorPersonId,boardId:input.boardId,substitutePersonId:input.substitutePersonId,reason:input.reason,evidenceRef:input.evidenceRef,before:existing?copy(existing):null,after:copy(nextDoc),at:now};
   const receipt={schemaVersion:'presidential-substitution-receipt-v1',operationId:o.operationId,state:'COMPLETED',action:'START',revisionBefore:currentRev,revisionAfter:nextDoc.revision,boardId:input.boardId,substitutePersonId:input.substitutePersonId,at:now};
   return {
    protectedCommand:'OP-085',
    writes:[
     {path:SUB_PATH,expectedRevision:currentRev,data:nextDoc},
     {path:AUDIT_PREFIX+o.operationId,expectedRevision:0,data:audit},
     {path:RECEIPT_PREFIX+o.operationId,expectedRevision:0,data:receipt}
    ],
    receipt
   };
  }

  N(existing&&existing.boardId===input.boardId&&normalizeSubstitution(existing)?.personId===input.substitutePersonId,'RESOURCE_NOT_FOUND');
  N(existing.active===true,'PROCEDURE_STATE_INVALID');
  const nextDoc={
   ...copy(existing),
   revision:currentRev+1,
   active:false,
   closedAction:input.action,
   closedByPersonId:actorPersonId,
   closedReason:input.reason,
   closedEvidenceRef:input.evidenceRef||null,
   closedAt:now,
   closedOperationId:o.operationId,
   updatedAt:now
  };
  const audit={schemaVersion:'presidential-substitution-audit-v1',operationId:o.operationId,action:input.action,actorPersonId,boardId:input.boardId,substitutePersonId:input.substitutePersonId,reason:input.reason,evidenceRef:input.evidenceRef||null,before:copy(existing),after:copy(nextDoc),at:now};
  const receipt={schemaVersion:'presidential-substitution-receipt-v1',operationId:o.operationId,state:'COMPLETED',action:input.action,revisionBefore:currentRev,revisionAfter:nextDoc.revision,boardId:input.boardId,substitutePersonId:input.substitutePersonId,at:now};
  return {
   protectedCommand:'OP-085',
   writes:[
    {path:SUB_PATH,expectedRevision:currentRev,data:nextDoc},
    {path:AUDIT_PREFIX+o.operationId,expectedRevision:0,data:audit},
    {path:RECEIPT_PREFIX+o.operationId,expectedRevision:0,data:receipt}
   ],
   receipt
  };
 }

 function recoverStatus(get,operationId){
  N(C.op(operationId),'COMMAND_PAYLOAD_INVALID');
  const receipt=get(RECEIPT_PREFIX+operationId);
  if(!receipt)return {state:'NOT_FOUND',operationId};
  return copy(receipt);
 }

 return {SUB_PATH,CONTROL_PATH,normalizeSubstitution,isSubstitutionActive,hasActiveSubstitution,findActiveBoardRoles,resolve,validateControl,planMutation,recoverStatus};
}
