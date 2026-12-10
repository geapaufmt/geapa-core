// Execution boundaries only. Payloads, authority and effects belong to the ACT contracts.
function f4ActFlowExecutor_(){
 const C=f4Core_(),N=C.need,M=f4ActivitiesModel_();
 const commands=["THEME_EXTRAORDINARY_AUTHORIZE","THEME_EXTRAORDINARY_REVOKE","THEME_REGULARIZE","THEME_REGULARIZE_ADMIN",'ACTIVITY_REPLACE','ATTENDANCE_EXTRAORDINARY_AUTHORIZE','ATTENDANCE_EXTRAORDINARY_REVOKE','ACTIVITY_IMPORT_RECOGNIZE','CYCLE_OPEN','CAPACITY_ASSESSMENT_SEAL','HISTORICAL_PREAGENDA_RECOGNIZE','PRESENTATION_CONTINUITY_CONNECT','ACTIVITY_PROMOTE_OPERATIONAL','ACTIVITY_ADMIN_REVIEW','ACTIVITY_SAVE','ACTIVITY_RECTIFICATION_PROPOSE','ACTIVITY_RECTIFICATION_DECIDE','ACTIVITY_RECTIFICATION_REVOKE','ACTIVITY_PUBLICATION_SET','ACTIVITY_REALIZE','MEMBER_PRESENTATION_ACTIVITY_CREATE','SESSION_CONFIGURE','CALENDAR_RESERVE','CALENDAR_RELEASE','CALENDAR_CHANGE_PROPOSE','CALENDAR_CHANGE_CONFIRM','JOINT_PROPOSE','JOINT_CONSENT','COMPOSITION_CONFIRM','THEME_SUBMIT','THEME_COMPLEMENT','THEME_MATERIALITY_DECIDE','THEME_VALIDATE','THEME_WITHDRAW','COMPATIBILITY_REQUEST','COMPATIBILITY_DECIDE','FINAL_TITLE_CONFIRM','OPERATIONAL_CHECK','REALIZATION_RECOGNIZE','ATTENDANCE_ROSTER_APPLY','ATTENDANCE_SAVE_DRAFT','ATTENDANCE_FINALIZE','ATTENDANCE_REOPEN','ATTENDANCE_RECORD','ATTENDANCE_CORRECT','ATTENDANCE_JUSTIFICATION_REQUEST','ATTENDANCE_JUSTIFICATION_DECIDE','ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN','ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE',...f4ActRemainingConsumers_().commands];
 const selfCommands=['ACT.ATTENDANCE_JUSTIFICATION_REQUEST','ACT.ATTENDANCE_PROOF_UPLOAD_REQUEST','ACT.ARTIFACT_UPLOAD_REQUEST','ACT.PHOTO_UPLOAD_REQUEST','ACT.PHOTO_SUBMIT','ACT.CALENDAR_RESERVE','ACT.CALENDAR_RELEASE','ACT.CALENDAR_MOVE','ACT.JOINT_PROPOSE','ACT.JOINT_CONSENT','ACT.COMPOSITION_CONFIRM','ACT.THEME_SUBMIT','ACT.THEME_COMPLEMENT','ACT.THEME_WITHDRAW','ACT.THEME_REGULARIZE','ACT.COMPATIBILITY_REQUEST','ACT.DYNAMIC_SUBMIT','ACT.DYNAMIC_CANCEL','ACT.MATERIAL_SUBMIT','ACT.MATERIAL_CORRECTION_SUBMIT','ACT.FINAL_TITLE_CONFIRM','ACT.RECONSIDERATION_REQUEST','ACT.DRAFT_SAVE','ACT.DRAFT_DELETE'];
 const supports=r=>commands.includes(r?.commandType?.slice(4))&&r.commandType.startsWith('ACT.');
 const path=r=>M.path({kind:r.kind,id:r.id,...(r.parent?{parent:r.parent}:{})});
 function route(get,config,id){
  N(f4ExecutionEnvironment_().destination(config),'DESTINATION_INVALID');
  N(id.startsWith('ACT_FLOW_')&&commands.includes(id.slice(9)),'ACCESS_REVOKED');
  const v=get('commandExecutorRoutes/'+id),list=(x,n)=>Array.isArray(x)&&x.length>0&&x.length<=n&&new Set(x).size===x.length&&x.every(C.id);
  N(v?.schemaVersion==='geapa-act-flow-route-v1'&&v.projectId===config.projectId&&v.routeId===id&&v.commandType==='ACT.'+id.slice(9)&&f4ExecutionEnvironment_().route(v)&&C.id(v.scopeId)&&f4ExecutionEnvironment_().executors.includes(v.executor)&&['ACTIVE','DRAINING','CLOSED'].includes(v.state)&&C.rev(v.epoch)&&v.epoch>0&&C.rev(v.revision)&&v.revision>0&&list(v.actorUids,f4ExecutionEnvironment_().production?128:16)&&(v.selfMembersEnabled===undefined||(v.selfMembersEnabled===true&&selfCommands.includes(v.commandType)))&&Array.isArray(v.operationIds)&&v.operationIds.length<=100&&new Set(v.operationIds).size===v.operationIds.length&&v.operationIds.every(C.op)&&f4ExecutorBudget_().valid(v)&&f4ExecutorWindow_().valid(v),'ACCESS_REVOKED');
  scope(get,v);return v;
 }
 function actorAllowed(get,v,uid,now,r){
  if(v.actorUids.includes(uid))return true;
  if(v.selfMembersEnabled!==true||!selfCommands.includes(v.commandType))return false;
  if(r?.target?.authorization?.kind&&r.target.authorization.kind!=='SELF')return false;
  return !!f4MemberSelfActorEligible_(get,uid,now);
 }
 function scope(get,v){const s=get('actFlowExecutorScopes/'+v.scopeId);N(f4ExecutionEnvironment_().scope(s)&&s.id===v.scopeId&&C.rev(s.revision)&&s.revision>0&&Array.isArray(s.resourcePaths)&&s.resourcePaths.length>0&&s.resourcePaths.length<=480&&new Set(s.resourcePaths).size===s.resourcePaths.length&&s.resourcePaths.every(p=>M.validPath(p)&&p.split('/').length<=4),'ACCESS_REVOKED');if(s.operational)f4ActCycleBoundary_().validate(s.operational);if('modelCreateOnly'in s)N(s.modelCreateOnly===true&&!s.operational&&v.commandType==='ACT.ACTIVITY_TYPE_SAVE','ACCESS_REVOKED');return s;}
 function fields(get,r,v){
  N(supports(r)&&v.commandType===r.commandType,'COMMAND_TYPE_INVALID');f4ActivitiesPipeline_().validate(r);
  const s=scope(get,v),expected=r.target.expected;if(r.commandType==='ACT.ACTIVITY_IMPORT_RECOGNIZE'){N(v.availabilityMode==='TIMEBOXED'&&!s.operational&&s.resourcePaths.includes(path(r.payload.activityRef))&&s.resourcePaths.includes(path(r.payload.recognitionRef)),'ACCESS_REVOKED','RECOGNITION_REQUIRES_BOUNDED_CAMPAIGN');const approval=get(path(r.payload.recognitionRef));N(approval?.usage==='ACTIVITY_IMPORT_RECOGNITION'&&approval.intent?.operationId===r.operationId&&approval.intent?.activityId===r.payload.activityRef.id,'ACCESS_REVOKED','RECOGNITION_INTENT_NOT_APPROVED');}if(['ACT.CYCLE_FREQUENCY_PLAN_RECOGNIZE','ACT.CONFIG_HISTORICAL_RECOGNIZE'].includes(r.commandType))N(v.availabilityMode==='TIMEBOXED'&&!s.operational&&s.resourcePaths.includes(path(r.payload.cycleRef))&&s.resourcePaths.includes(path(r.payload.recognitionRef)),'ACCESS_REVOKED','RECOGNITION_REQUIRES_BOUNDED_CAMPAIGN');if(s.modelCreateOnly)f4ActivityModelCreation_().validate(get,r,s.resourcePaths);if(s.operational){N(s.operational.commands.includes(r.commandType),'ACCESS_REVOKED');if(r.commandType==='ACT.ACTIVITY_PUBLICATION_SET'&&r.payload.action==='PUBLISH')f4ActivityExecutorRoutes_().publication(['BOARD','MEMBERS'],r.payload.visibility||get('canonicalActivities/'+r.payload.activityRef.id)?.publishedVisibility||'BOARD');}if(r.commandType==='ACT.ACTIVITY_SAVE'){const a=get('canonicalActivities/'+r.payload.activityRef?.id);N(a&&expected.some(e=>e.kind==='activity'&&e.id===a.id&&C.rev(e.revision)&&e.revision>0),'COMMAND_PAYLOAD_INVALID');f4ActivityExecutorRoutes_().editFields(r,a);}
  if(r.commandType==='ACT.ACTIVITY_PROMOTE_OPERATIONAL'&&(f4ExecutionEnvironment_().production||s.promotionIntents)){const intents=s.promotionIntents;N(Array.isArray(intents)&&intents.length>0&&intents.length<=3&&new Set(intents.map(i=>i.operationId)).size===intents.length&&intents.every(i=>C.op(i.operationId)&&/^[a-f0-9]{64}$/.test(i.requestHash)),'ACCESS_REVOKED');N(intents.some(i=>i.operationId===r.operationId&&i.requestHash===f4ActivityPromotionIntentHash_(r)),'ACCESS_REVOKED','PROMOTION_INTENT_NOT_APPROVED');}
  N(expected.length>0&&r.target.scope.targetRefs?.length>0,'COMMAND_PAYLOAD_INVALID');
  // Preserve previously approved exact roots; additional resources require the optional canonical cycle boundary.
  // An absent output is still validated/generated by the canonical handler.
  for(const ref of expected){const p=path(ref),d=get(p);if(!M.validPath(p))continue;
   // Shared epoch markers are read preconditions, never synthetic resources.
   // Their write adapters remain independently constrained.
   const sharedFence=p==='presentationCapacityHeads/registry'||p==='activityAttendanceRegistry/current';
   // Canonical revision/validation children inherit the explicitly scoped
   // aggregate, matching the write adapter. Other aggregates remain excluded.
   const scopedChild=p.split('/').length===4&&s.resourcePaths.includes(p.split('/').slice(0,2).join('/'));
   const histPrAllowed=r.commandType==='ACT.THEME_REGULARIZE_ADMIN'&&!!s.operational&&f4ActCycleBoundary_().containsHistoricalPresentation(get,p,s.operational);
   N(!d||sharedFence||(s.resourcePaths.includes(p)||scopedChild||histPrAllowed||s.operational&&f4ActCycleBoundary_().contains(get,p,s.operational,true)),'SCOPE_INVALID');
   N(d?.recordMode!=='HISTORICAL_PARTIAL'||r.commandType==='ACT.ACTIVITY_IMPORT_RECOGNIZE'&&['activity','attendanceCollection'].includes(ref.kind)&&ref.id===r.payload.activityRef.id&&s.resourcePaths.includes(p)||['ACT.PRESENTATION_CONTINUITY_CONNECT','ACT.HISTORICAL_PREAGENDA_RECOGNIZE'].includes(r.commandType)&&ref.kind==='presentation'&&ref.id===r.payload.presentationRef.id&&s.resourcePaths.includes(p)||r.commandType==='ACT.THEME_REGULARIZE_ADMIN'&&ref.kind==='presentation'&&ref.id===r.payload.presentationRef?.id&&(s.resourcePaths.includes(p)||histPrAllowed)||['ACT.ACTIVITY_ADMIN_REVIEW','ACT.ACTIVITY_PROMOTE_OPERATIONAL'].includes(r.commandType)&&ref.kind==='activity'&&ref.id===r.payload.activityRef.id&&s.resourcePaths.includes(p)&&d.administrativeReview,'PILOT_RESOURCE_DENIED');
  }
  // An original model without attendance has no existing policy anchor. A
  // protected, explicit opt-in permits only its operation-derived new output;
  // institutional authoring permission and all canonical validators still run.
  const originalOutput=s.originalModelCreation===true&&r.commandType==='ACT.ACTIVITY_MODEL_DRAFT_SAVE'&&r.payload.typeRef?.kind==='activityType'&&r.payload.typeRef.id==='cfg_'+r.operationId&&!get(path(r.payload.typeRef))&&expected.some(e=>e.kind==='activityType'&&e.id===r.payload.typeRef.id&&e.exists===false)&&r.target.scope.targetRefs.length===1&&path(r.target.scope.targetRefs[0])===path(r.payload.typeRef);
  N(originalOutput||r.target.scope.targetRefs.some(ref=>s.resourcePaths.includes(path(ref))||s.operational&&(f4ActCycleBoundary_().contains(get,path(ref),s.operational,false)||r.commandType==='ACT.THEME_REGULARIZE_ADMIN'&&f4ActCycleBoundary_().containsHistoricalPresentation(get,path(ref),s.operational))),'PILOT_RESOURCE_DENIED');
 }
 function select(get,r,config){if(!supports(r))return null;if(['ACT.ACTIVITY_SAVE','ACT.ACTIVITY_PUBLICATION_SET','ACT.ACTIVITY_REALIZE'].includes(r.commandType)&&!get('canonicalActivities/'+r.payload?.activityRef?.id)?.presentationSessionRef&&f4ActivityExecutorRoutes_().select(get,r,config))return null;const id='ACT_FLOW_'+r.commandType.slice(4);if(!get('commandExecutorRoutes/'+id))return null;const v=route(get,config,id);fields(get,r,v);return id;}
 function resource(r){return C.hash({commandType:r.commandType,scope:r.target.scope}).slice(0,32);}
 return {commands,selfCommands,supports,route,scope,fields,select,resource,actorAllowed};
}

// Reusable protected boundary for an approved cycle, independent of per-activity
// fixture lists. This is an execution limit, NEVER an institutional grant. The
// authorizer, payload contract, state machine and CAS still run unchanged.
function f4ActCycleBoundary_(){
 const C=f4Core_(),N=C.need,M=f4ActivitiesModel_();
 const list=(v,n)=>Array.isArray(v)&&v.length<=n&&new Set(v).size===v.length;
 const catalogs=['activityTypes','activityPolicies','activityAttachmentPolicies','academicSemesters','presentationAxes','presentationPolicyReferences','migrationEvidence'];
 function validate(s){
  N(s&&Object.keys(s).sort().join()===['schemaVersion','cycleIds','readOnlyPaths','commands',...('originalModelUsage'in s?['originalModelUsage']:[])].sort().join()&&s.schemaVersion==='act-cycle-boundary-v1','SCOPE_INVALID');
  N(!('originalModelUsage'in s)||s.originalModelUsage===true&&s.commands.length===1&&s.commands[0]==='ACT.ACTIVITY_SAVE','SCOPE_INVALID');
  N(list(s.cycleIds,8)&&s.cycleIds.length>0&&s.cycleIds.every(C.id)&&list(s.readOnlyPaths,80)&&s.readOnlyPaths.every(p=>M.validPath(p)&&p.split('/').length===2&&(catalogs.includes(p.split('/')[0])||['presentationCapacityHeads/registry','activityAttendanceRegistry/current'].includes(p))),'SCOPE_INVALID');
  N(list(s.commands,80)&&s.commands.length>0&&s.commands.every(c=>typeof c==='string'&&c.startsWith('ACT.')&&Object.prototype.hasOwnProperty.call(f4ActivitiesContracts_(),c.slice(4)))&&!s.commands.some(c=>['ACT.CONFIG_HISTORICAL_RECOGNIZE','ACT.ACTIVITY_IMPORT_RECOGNIZE','ACT.CYCLE_FREQUENCY_PLAN_RECOGNIZE','ACT.ACTIVITY_PROMOTE_OPERATIONAL','ACT.HISTORICAL_PREAGENDA_RECOGNIZE','ACT.ACTIVITY_ADMIN_REVIEW'].includes(c)),'SCOPE_INVALID');return s;
 }
 function cycle(get,path,depth=0,seen=new Set(),budget={n:0}){
  const cache=budget.cache||(budget.cache=new Map());if(cache.has(path))return cache.get(path);
  if(depth>8||++budget.n>96||seen.has(path)||!M.validPath(path))return null;
  const parts=path.split('/');if(parts.length===4)return cycle(get,parts.slice(0,2).join('/'),depth+1,seen,budget);
  if(parts.length!==2)return null;const [col,id]=parts;
  if(catalogs.includes(col)||/^(member|migration|public)/.test(col))return null;
  seen=new Set(seen);seen.add(path);const raw=get(path),d=raw?.snapshot||raw;if(!d||d.recordMode==='HISTORICAL_PARTIAL')return null;
  if(col==='presentationCycles')return d.id===id?id:null;
  const ids=[];if(col==='commandReconciliation'&&C.id(d.effectId)){const c=cycle(get,'jobOutbox/'+d.effectId,depth+1,seen,budget);if(!c)return null;ids.push(c);}if(d.cycleRef?.kind==='cycle'&&C.id(d.cycleRef.id))ids.push(d.cycleRef.id);if(C.id(d.cycleId))ids.push(d.cycleId);
  if(['activityAttendanceCollections','activityAgendaViews'].includes(col)){const c=cycle(get,'canonicalActivities/'+id,depth+1,seen,budget);if(!c)return null;ids.push(c);}
  const references=['activityRef','proposalRef','presentationRef','unitRef','attendanceRef','justificationRef','requirementRef','submissionRef','opportunityRef','originalSubmissionRef','sourceReviewRef','subjectRef','targetRef','sessionRef','destinationSessionRef','sourceSessionRef'].map(k=>d[k]);
  for(const k of ['activityRefs','presentationRefs','unitRefs'])if(d[k]){if(!Array.isArray(d[k])||d[k].length>40)return null;references.push(...d[k]);}
  for(const r of references){
   if(!r||!['activity','rectification','presentation','unit','attendance','justification','requirement','submission','opportunity','review','session','assignment','exceptionalWindow'].includes(r.kind))continue;
   let p;try{p=M.path(r);}catch(e){return null;}if(seen.has(p)){if(p===path||!ids.length)return null;continue;}const c=cycle(get,p,depth+1,seen,budget);if(!c)return null;ids.push(c);
  }
  const result=ids.length&&new Set(ids).size===1?ids[0]:null;if(result)cache.set(path,result);return result;
 }
 function contains(get,path,s,readOnly){validate(s);if(readOnly&&s.originalModelUsage===true&&/^activityTypes\/[A-Za-z0-9_-]+$/.test(path)&&s.cycleIds.some(id=>f4OriginalModelUsage_(get,get(path),id)))return true;if(readOnly&&s.readOnlyPaths.includes(path))return !!get(path);if(s.readOnlyPaths.includes(path))return false;const id=cycle(get,path);return !!id&&s.cycleIds.includes(id)&&get('presentationCycles/'+id)?.recordMode!=='HISTORICAL_PARTIAL'&&get('presentationCycles/'+id)?.id===id;}
 function historicalPresentationCycle(get,path){
  const parts=M.validPath(path)?path.split('/'):[],root=parts.length===2||(parts.length===4&&parts[2]==='revisions')?parts.slice(0,2).join('/'):'';
  if(!root.startsWith('canonicalPresentations/'))return null;
  const pr=get(root);if(!pr||pr.recordMode!=='HISTORICAL_PARTIAL'||pr.unitRef||pr.continuity||pr.activityRef?.resolution!=='RESOLVED'||pr.activityRef.ref?.kind!=='activity')return null;
  const a=get(M.path(pr.activityRef.ref)),id=a?.cycleRef?.kind==='cycle'&&C.id(a.cycleRef.id)?a.cycleRef.id:null;
  if(!id||get('presentationCycles/'+id)?.recordMode==='HISTORICAL_PARTIAL'||a.recordMode!=='NEW_V2'||a.status!=='OCCURRED'||!a.realizationRef)return null;
  const rz=get(M.path(a.realizationRef));
  return rz?.recognized===true&&rz.occurred===true&&(a.historicalPresentationRefs||[]).some(r=>r.id===pr.id&&M.path(r)===root)?id:null;
 }
 function containsHistoricalPresentation(get,path,s){
  validate(s);
  const direct=historicalPresentationCycle(get,path);
  if(direct)return s.cycleIds.includes(direct);
  if(!M.validPath(path))return false;
  const parts=path.split('/'),[col]=parts,d=get(path);
  if(!d||parts.length!==2)return false;
  if(col==='presentationFlowCases'&&['THEME_EXTRAORDINARY_SUBMITTED','DOCUMENTARY_MATERIAL_CONFERRED','DOCUMENTARY_PHOTO_CONFERRED'].includes(d.kind)&&d.presentationRef?.kind==='presentation'&&d.cycleRef?.kind==='cycle'){
   const id=historicalPresentationCycle(get,M.path(d.presentationRef));
   return !!id&&id===d.cycleRef.id&&s.cycleIds.includes(id);
  }
  if(col==='jobOutbox'&&d.details?.administrativeRegistration?.presentationRef?.kind==='presentation'&&d.targetRef?.kind==='presentation'&&d.targetRef.id===d.details.administrativeRegistration.presentationRef.id){
   const id=historicalPresentationCycle(get,M.path(d.targetRef));
   return !!id&&s.cycleIds.includes(id);
  }
  if(col==='presentationArtifacts'&&d.recordMode==='NEW_V2'&&d.presentationRef?.kind==='presentation'){
   const id=historicalPresentationCycle(get,M.path(d.presentationRef));
   return !!id&&s.cycleIds.includes(id);
  }
  if(col==='commandReconciliation'&&C.id(d.effectId)){
   const out=get('jobOutbox/'+d.effectId);
   if(out?.details?.administrativeRegistration?.presentationRef?.kind==='presentation'&&out.targetRef?.kind==='presentation'&&out.targetRef.id===out.details.administrativeRegistration.presentationRef.id){
    const id=historicalPresentationCycle(get,M.path(out.targetRef));
    return !!id&&s.cycleIds.includes(id);
   }
  }
  return false;
 }
 return {validate,cycle,contains,containsHistoricalPresentation};
}

// Bounded creation from approved templates; shared by authorizer and executor.
function f4ActivityModelCreation_(){
 const C=f4Core_(),M=f4ActivitiesModel_(),N=C.need;
 const editable=['description','group','materialInstructions','showCalendar','showUpcoming'];
 function validate(get,r,resources,authorizationRecheck=false){
  const p=r?.payload;N(r?.commandType==='ACT.ACTIVITY_TYPE_SAVE'&&C.op(r.operationId)&&p?.typeRef?.kind==='activityType'&&p.typeRef.id==='cfg_'+r.operationId,'AUTHORIZATION_DENIED','MODEL_CREATE_ONLY');
  const output=M.path(p.typeRef),existing=get(output),expected=r.expected||r.target?.expected;N(expected?.some(e=>e.kind==='activityType'&&e.id===p.typeRef.id&&e.exists===false),'AUTHORIZATION_DENIED','MODEL_CREATE_ONLY');N(!existing||authorizationRecheck&&existing.operationId===r.operationId&&existing.originRef?.kind==='CORE_COMMAND'&&existing.originRef.operationId===r.operationId&&existing.revision===1,'AUTHORIZATION_DENIED','MODEL_CREATE_ONLY');
  const ref=p.operationalTemplateRef;N(ref?.kind==='activityType'&&resources.includes(M.path(ref)),'AUTHORIZATION_DENIED','APPROVED_MODEL_REQUIRED');
  const base=get(M.path(ref));N(base?.recordMode==='NEW_V2'&&base.status==='ACTIVE'&&base.decision,'AUTHORIZATION_DENIED','APPROVED_MODEL_REQUIRED');
  for(const k of ['countsAttendance','countsAbsence','allowsJustification','durationMinutes','visibility','status','attendancePolicyRef'])N(M.hash(p[k]??null)===M.hash(base[k]??null),'AUTHORIZATION_DENIED','APPROVED_CRITERIA_REQUIRED');
  const protectedModel=x=>Object.fromEntries(Object.entries(x||{}).filter(([k])=>!editable.includes(k)));
  N(M.hash(protectedModel(p.portalModel))===M.hash(protectedModel(base.portalModel)),'AUTHORIZATION_DENIED','APPROVED_CRITERIA_REQUIRED');
  if(p.attendancePolicyRef)N(resources.includes(M.path(p.attendancePolicyRef)),'AUTHORIZATION_DENIED');
  return output;
 }
 return {validate,editable};
}
