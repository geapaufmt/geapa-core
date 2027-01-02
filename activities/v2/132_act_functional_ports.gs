// Hosted ACT adapters share the existing verifier, admission and command coordinator.
// Configuration and policy identifiers are protected Core inputs, never browser claims.
function f4ActivitiesFunctionalPorts_(options){
 const M=f4ActivitiesModel_(),N=M.need,F=f4Firestore_(),C=f4Core_(),db=F.connect(options.config),clock=options.clock||Date.now;
 let snapshot=null,snapshotMemo=null,readProofs=null;
 const get=p=>{if(!snapshot)return db.get(p);if(!snapshot.has(p))snapshot.set(p,db.get(p));return snapshot.get(p);};
 const identity=options.identity,settings=options.settings;
 const nextTimeBound=(now,candidates)=>{let until=identity.expiresAt;for(const t of candidates){if(Number.isFinite(t)&&t>now&&t<until)until=t;}return until;};
 const devAdminProfile=now=>{
  if(snapshotMemo&&snapshotMemo.devAdmin&&now>=snapshotMemo.devAdmin.at&&now<snapshotMemo.devAdmin.until)return snapshotMemo.devAdmin.value;
  const profile=f4DevAdmin_().profile(get,identity.uid,now);
  if(snapshotMemo){
   const raw=get('coreDevAdmins/'+identity.uid);
   const bounds=[raw?.startsAt?M.ms(raw.startsAt):NaN,raw?.expiresAt?M.ms(raw.expiresAt):NaN,profile?.expiresAt?M.ms(profile.expiresAt):NaN];
   snapshotMemo.devAdmin={at:now,until:nextTimeBound(now,bounds),value:profile};
  }
  return profile;
 };
 const identifyMember=(now,allowKey,allowFn)=>{
  if(snapshotMemo){const hit=snapshotMemo.identified.get(allowKey);if(hit&&now>=hit.at&&now<hit.until)return hit.value;}
  const identified=f4MemberAuthz_().identify(get,identity.uid,now,allowFn);
  if(snapshotMemo){
   const bounds=[M.ms(identified.state.validUntil),M.ms(identified.derived.state.validUntil)];
   for(const v of Object.values(identified.actor.d)){
    if(v?.startDate&&/^m1-member(Functions|Governance)/.test(v.schemaVersion||'')){
     const iv=identified.actor.M.interval(v.startDate,v.endDateReal||v.endDatePlanned||v.endDate);
     bounds.push(iv.a,iv.z);
    }
   }
   snapshotMemo.identified.set(allowKey,{at:now,until:nextTimeBound(now,bounds),value:identified});
  }
  return identified;
 };
 // Reuse source reads only while assembling one authorization/preparation.
 // The enclosing reader and the command pipeline still recheck fresh sources.
 function sourceSnapshot(fn,force=false,knownPaths=[]){if(snapshot&&!force)return fn();const prior=snapshot,priorMemo=snapshotMemo;snapshot=new Map();snapshotMemo={devAdmin:null,identified:new Map(),selectors:new Map(),capabilityHints:new Map()};try{
  const paths=[...new Set(['coreDevAdmins/'+identity.uid,'memberAuthorityControl/MEMBERS','memberAuthBindings/'+identity.uid,'portalUsers/'+identity.uid,...settings.policyIds.map(id=>'memberAuthzPolicies/'+id),...knownPaths])];
  function batch(missing){for(let i=0;i<missing.length;i+=180){const part=missing.slice(i,i+180),values=db.getMany(part);part.forEach((p,j)=>snapshot.set(p,values[j]));}}
  batch(paths);
  const binding=get('memberAuthBindings/'+identity.uid);
  if(binding?.idPessoa){batch(['memberAggregateHeads/'+binding.idPessoa,'memberCurrentStates/'+binding.idPessoa,'memberAuthzSubjects/'+binding.idPessoa,'memberExplicitGrantIndexes/'+binding.idPessoa].filter(p=>!snapshot.has(p)));const gIdx=get('memberExplicitGrantIndexes/'+binding.idPessoa);if(Array.isArray(gIdx?.grantIds)&&gIdx.grantIds.length){batch(gIdx.grantIds.map(gid=>'memberExplicitGrants/'+gid).filter(p=>!snapshot.has(p)));}const head=get('memberAggregateHeads/'+binding.idPessoa);if(Array.isArray(head?.paths)){batch(head.paths.filter(p=>!snapshot.has(p)));const functions=head.paths.filter(p=>p.startsWith('memberFunctions/')).map(get).filter(Boolean);batch([...new Set(functions.flatMap(f=>['memberBoardHeads/'+f.idDiretoria,'memberRoleCatalog/'+f.idCargo,'memberGovernanceTerms/'+f.idTermo]))].filter(p=>!snapshot.has(p)));batch([...new Set(functions.flatMap(f=>get('memberBoardHeads/'+f.idDiretoria)?.paths||[]))].filter(p=>!snapshot.has(p)));}}
  return fn();
 }finally{snapshot=prior;snapshotMemo=priorMemo;}}
 // One source snapshot for a list, followed by an independent fresh snapshot
 // for all final proofs. Nothing survives the request or authorizes a writer.
 function readWithAuthoritySnapshot(fn){
  // Nested read adapters share source reads; every collected proof is checked
  // against one independent fresh snapshot immediately before the outer return.
  if(readProofs)return fn(proofs=>readProofs.push(...proofs),get);
  return sourceSnapshot(()=>{readProofs=[];try{const result=fn(proofs=>readProofs.push(...proofs),get),proofs=readProofs.slice(),paths=[...snapshot.keys()];N(proofs.length>0,'AUTHORIZATION_DENIED');options.authorityPaths?.push(...paths);sourceSnapshot(()=>{for(const proof of proofs)f4SharedAuthz_().recheck(get,proof.q,proof.proof,clock());},true,paths);return result;}finally{readProofs=null;}},true);
 }
 function refs(value,out=new Map(),fromDocument=false){
  if(value&&typeof value==='object'){
   // Population coverage is a fenced Core proof, not the actor's target set.
   if(fromDocument&&value.usage==='HISTORICAL_PREAGENDA')return out;
   // A completed import seals immutable documentary evidence. Later business
   // commands fence the recognized roots, not the original source documents.
   // Explicit evidence supplied in the new command remains an input.
   if(fromDocument&&(value.schemaVersion==='act-import-recognition-v1'||value.recognition?.schemaVersion==='act-import-recognition-v1'))return out;
   if(['act-incidence-coverage-v1','act-incidence-candidate-v1','act-quota-queue-v1'].includes(value.schemaVersion)||value.coverageKind==='act-incidence-coverage-v1')return out;
   if(value.kind&&value.id){try{const path=M.path(value);if(M.validPath(path))out.set(path,value);return out}catch{}}
   // Historical links must not make every new operation load an ever-growing
   // chain. An explicitly supplied predecessor remains an input precondition.
   const historical=['predecessorRef','predecessorCoverageRef','initialCoverageRef','predecessorRecognitionRef','predecessorSubmissionRef','lastCalendarChangeRef','changeSummary','proposedBy','historicalPresentationRefs','historicalInvolvedRefs','promotion','continuity','provenanceHead'];
   for(const [key,v] of Object.entries(value)){
    // These immutable import citations are protected by the recognized root's
    // revision. They are not operational dependencies with their own revision.
    if(fromDocument&&key==='documentaryAdjustment'&&value.importRecognition?.schemaVersion==='act-import-recognition-v1')continue;
    if(fromDocument&&key==='documentarySourceRef'&&value.kind==='EXTERNAL_DISPLAY')continue;
    if(!(fromDocument&&value.kind==='HISTORICAL_PREAGENDA'&&key==='presentationRef')&&!(fromDocument&&historical.includes(key))&&!(key==='sourceManifestRef'&&value.originRef?.kind==='CORE_COMMAND')&&!['actor','actorAuthorityBasis','authorityBasis','decision','originRef','basisRevisionVector','roster','records','sourceHeads'].includes(key))refs(v,out,fromDocument);
   }
  }return out;
 }
 function selectors(roleRequired=false){
  const now=clock(),roleKey=Boolean(roleRequired);
  if(snapshotMemo){const hit=snapshotMemo.selectors.get(roleKey);if(hit&&now>=hit.at&&now<hit.until)return hit.value.slice();}
  if(!roleKey&&devAdminProfile(now)){
   const devRes=[null,'SELF'].map(actorScope=>({kind:'DEV_ADMIN',sourceId:identity.uid,functionId:null,actorScope}));
   if(snapshotMemo)snapshotMemo.selectors.set(roleKey,{at:now,until:snapshotMemo.devAdmin?.until||identity.expiresAt,value:devRes});
   return devRes.slice();
  }
  const a=identifyMember(now,'SUSP_ANY',s=>s.state==='SUSPENSO'),result=[];
  const bounds=[snapshotMemo?.identified.get('SUSP_ANY')?.until||identity.expiresAt];
  for(const sourceId of settings.policyIds){const source=get('memberAuthzPolicies/'+sourceId);if(!source?.active)continue;
   if(source.issuedAt)bounds.push(M.ms(source.issuedAt));if(source.expiresAt)bounds.push(M.ms(source.expiresAt));
   if(source.proofKind==='SELF')result.push({kind:'SELF',sourceId,functionId:null,actorScope:null});
   if(source.proofKind==='ROLE')for(const current of a.derived.currentFunctions){const f=a.actor.d['memberFunctions/'+current.idVigencia],role=f&&a.actor.d['memberRoleCatalog/'+f.idCargo];if(role?.roleKey===source.actorSelector.roleKey&&f.scopeKey===source.actorSelector.actorScope)result.push({kind:'ROLE',sourceId,functionId:f.id,actorScope:f.scopeKey});}
  }
  if(!roleKey){
   const gIdx=get('memberExplicitGrantIndexes/'+a.binding.idPessoa);
   if(Array.isArray(gIdx?.grantIds)){
    for(const gid of gIdx.grantIds){
     const g=get('memberExplicitGrants/'+gid);
     if(!g||g.schemaVersion!=='member-explicit-grant-v14'||g.active!==true||g.revokedAt!==null||g.suspended===true||!Array.isArray(g.capabilities))continue;
     if(!(g.capabilities.includes('ACTIVITY_EXTENSAO_LOGISTICS')||g.capabilities.includes('ACTIVITY_ATTENDANCE_ORDINARY_CALL')))continue;
     if(g.expiresAt)bounds.push(M.ms(g.expiresAt));
     result.push({kind:'EXPLICIT',sourceId:gid,functionId:null,actorScope:(Array.isArray(g.scopeKeys)&&g.scopeKeys[0])||g.targetAreaScopeKey||'EXTENSAO'});
    }
   }
  }
  if(snapshotMemo)snapshotMemo.selectors.set(roleKey,{at:now,until:nextTimeBound(now,bounds),value:result});
  return result.slice();
 }
 function prepare(input,quotaPrepared=false){f4DevReadTiming_().command(input.commandType);return f4DevReadTiming_().stage('prepare',()=>sourceSnapshot(()=>prepareFromSources(input,quotaPrepared),quotaPrepared));}
 function prepareFromSources(input,quotaPrepared=false){
  C.exact(input,['operationId','commandType','payload']);N(C.op(input.operationId)&&input.commandType.startsWith('ACT.'),'VALIDATION_ERROR');
  const cmd=input.commandType.slice(4),contract=f4ActivitiesContracts_()[cmd];N(contract&&settings.commands.includes(cmd),'CONFIG_CAPABILITY_DISABLED');
  if(cmd==='ACTIVITY_PROMOTE_OPERATIONAL'){const activity=get(M.path(input.payload.activityRef)),source=activity?.provenanceHead&&get(M.path(activity.provenanceHead));N(source,'UNRESOLVED_DEPENDENCY');const sourceHash=C.hash(F.encode(source));N(!input.payload.sourceHash||input.payload.sourceHash===sourceHash,'STALE_REVISION','PROMOTION_SOURCE_CHANGED');input={...input,payload:{...input.payload,sourceHash}};}
  if(['PRESENTATION_CONTINUITY_CONNECT','HISTORICAL_PREAGENDA_RECOGNIZE'].includes(cmd)){const pr=get(M.path(input.payload.presentationRef)),source=pr?.provenanceHead&&get(M.path(pr.provenanceHead));N(source,'UNRESOLVED_DEPENDENCY');const sourceHash=C.hash(F.encode(source));N(!input.payload.sourceHash||input.payload.sourceHash===sourceHash,'STALE_REVISION');input={...input,payload:{...input.payload,sourceHash}};}
  const selected=refs(input.payload);
  if(f4AxisCommand_(cmd)){const anchor=M.ref('axisDirectory','EIXOS_CURRENT');selected.set(M.path(anchor),anchor);}
  if(cmd==='DRAFT_SAVE'){const r=M.ref('draft',input.payload.draftId||M.hash({operationId:input.operationId,kind:'draft'}).slice(0,32));selected.set(M.path(r),r);}
  const expectedRefs=new Map(selected),originalCreation=cmd==='ACTIVITY_SAVE'&&!get(M.path(input.payload.activityRef))&&get(M.path(input.payload.typeRef))?.governance?.schemaVersion==='original-activity-model-v1';
  if(f4AttendanceScope_(cmd)&&cmd!=='ACTIVITY_ADMIN_REVIEW'){
   for(const a of input.payload.activityRefs||[]){const r=M.ref('attendanceCollection',a.id);expectedRefs.set(M.path(r),r);}const activity=input.payload.activityRef;if(activity&&(cmd!=='ACTIVITY_REALIZE'||input.payload.finalizeAttendance===true))expectedRefs.set(M.path(M.ref('attendanceCollection',activity.id)),M.ref('attendanceCollection',activity.id));
   if(cmd==='ATTENDANCE_ENROLL'){const r=M.ref('attendance','a_'+M.hash({activity:activity.id,person:input.payload.personRef.id}).slice(0,32));expectedRefs.set(M.path(r),r);}
  }
  if(cmd==='CYCLE_CREATE'){const r=M.ref('cycle',M.hash({operationId:input.operationId,kind:'cycle'}).slice(0,32));expectedRefs.set(M.path(r),r);}
  if(cmd==='INCIDENCE_EVALUATE'){const r=M.ref('obligation',M.hash({person:input.payload.personRef.id,cycle:input.payload.cycleRef.id,kind:'ORDINARY',version:1}).slice(0,32));expectedRefs.set(M.path(r),r);}
  if(cmd==='PUBLICATION_APPROVE')for(const pr of input.payload.presentationRefs){const r=M.ref('publication',pr.id);expectedRefs.set(M.path(r),r);}
  if(cmd==='CORRECTION_OPPORTUNITY_OPEN'){const r=M.ref('opportunity',M.hash({operationId:input.operationId,kind:'opportunity'}).slice(0,32));expectedRefs.set(M.path(r),r);}
  // Batch attendance fences its explicit roots and collection. The sealed roster
  // plus membersEpoch covers population; sheet rows retain their own revisions.
  // Neither population references nor historical activity graphs are new targets.
  const documents=new Map();
  while(documents.size<expectedRefs.size){
   N(expectedRefs.size<=48,'SCOPE_TOO_LARGE','PREPARATION_DEPENDENCIES');
   const pending=[...expectedRefs].filter(([path])=>!documents.has(path)),values=db.getMany(pending.map(([path])=>path));
   pending.forEach(([path],index)=>{const d=values[index];documents.set(path,d);if(snapshot)snapshot.set(path,d);});
   pending.forEach(([path,ref])=>{const d=documents.get(path);if(cmd==='ACTIVITY_IMPORT_RECOGNIZE')return;if(['ATTENDANCE_ROSTER_APPLY','ATTENDANCE_SAVE_DRAFT','ATTENDANCE_FINALIZE','ATTENDANCE_EXTRAORDINARY_AUTHORIZE','ATTENDANCE_EXTRAORDINARY_REVOKE'].includes(cmd))return;if(d){const parameterRefs=f4CycleParameterDependencies_(cmd,ref,d);if(parameterRefs!==null){refs(parameterRefs,expectedRefs);return;}const themeRefs=f4ThemeSubmissionDependencies_(cmd,ref.kind,d);if(themeRefs!==null){refs(themeRefs,expectedRefs);return;}const matPhotoRefs=f4MaterialAndPhotoDependencies_(cmd,ref.kind,d);if(matPhotoRefs!==null){refs(matPhotoRefs,expectedRefs);return;}const lifecycleRefs=f4ActivityLifecycleDependencies_(cmd,ref,d,input,get,M);if(lifecycleRefs!==null){refs(lifecycleRefs,expectedRefs);if(ref.kind==='cycle'&&((cmd==='ACTIVITY_PUBLICATION_SET'&&['CANCEL','REOPEN'].includes(input.payload.action))||(['ACTIVITY_SAVE','ACTIVITY_RECTIFICATION_DECIDE'].includes(cmd)&&(input.payload.calendarAssessmentRef||input.payload.sessionRef)))){const r=M.ref('capacity',ref.id);expectedRefs.set(M.path(r),r);}return;}const workflowRefs=f4JustificationWorkflowDependencies_(cmd,ref.kind,d);if(workflowRefs!==null){refs(workflowRefs,expectedRefs);if(d.activityRef?.kind==='activity'){const r=M.ref('attendanceCollection',d.activityRef.id);expectedRefs.set(M.path(r),r);}return;}const calendarReorgRefs=f4CalendarReorganizationDependencies_(cmd,ref,d,input,get,M);if(calendarReorgRefs!==null){refs(calendarReorgRefs,expectedRefs);return;}const jointCompatRefs=f4JointAndCompatibilityDependencies_(cmd,ref,d,input,get,M);if(jointCompatRefs!==null){refs(jointCompatRefs,expectedRefs);return;}const pubApproveRefs=f4PublicationApproveDependencies_(cmd,ref,d,input);if(pubApproveRefs!==null){refs(pubApproveRefs,expectedRefs);return;}const memberActRefs=f4MemberPresentationActivityDependencies_(cmd,ref,d,input,get,M);if(memberActRefs!==null){refs(memberActRefs,expectedRefs);return;}const continuityRefs=f4PresentationContinuityDependencies_(cmd,ref,d,input);if(continuityRefs!==null){refs(continuityRefs,expectedRefs);return;}const calAllocRefs=f4CalendarAllocationDependencies_(cmd,ref,d,input,get,M);if(calAllocRefs!==null){refs(calAllocRefs,expectedRefs);return;}const sessCfgRefs=f4SessionConfigureDependencies_(cmd,ref,d);if(sessCfgRefs!==null){refs(sessCfgRefs,expectedRefs);return;}}if(cmd==='ACTIVITY_REPLACE'){if(ref.kind==='activity'&&d)for(const r of [d.realizationRef,d.cycleRef||M.ref('cycle',d.cycleId)].filter(Boolean))expectedRefs.set(M.path(r),r);return;}if(originalCreation&&['activityType','attendancePolicy','cycle'].includes(ref.kind)){if(ref.kind==='activityType'&&d?.attendancePolicyRef)expectedRefs.set(M.path(d.attendancePolicyRef),d.attendancePolicyRef);return;}if(['ACTIVITY_MODEL_DRAFT_SAVE','ACTIVITY_MODEL_APPROVE','ACTIVITY_MODEL_AVAILABILITY_SET','ACTIVITY_MODEL_USAGE_SET'].includes(cmd)){if(ref.kind==='activityType'&&d?.attendancePolicyRef)expectedRefs.set(M.path(d.attendancePolicyRef),d.attendancePolicyRef);return;}if(cmd==='CYCLE_FREQUENCY_PLAN_RECOGNIZE'){if(d&&ref.kind==='policy'&&ref.id===input.payload.recognitionRef?.id){for(const r of [d.normativePolicyRef,...(d.sources||[]).map(x=>x.ref)].filter(Boolean))expectedRefs.set(M.path(r),r);}return;}if(cmd==='ACTIVITY_PROMOTE_OPERATIONAL'){if(ref.kind==='activity'&&d){const r=d.administrativeReview?.cycleRef;N(r,'UNRESOLVED_DEPENDENCY','REVIEW_NOT_INITIALIZED');expectedRefs.set(M.path(r),r);}if(ref.kind==='activityType'&&d?.attendancePolicyRef)expectedRefs.set(M.path(d.attendancePolicyRef),d.attendancePolicyRef);return;}if(d&&cmd==='ACTIVITY_ADMIN_REVIEW'&&ref.kind==='activity'){const r=d.administrativeReview?.cycleRef;N(r,'UNRESOLVED_DEPENDENCY','REVIEW_NOT_INITIALIZED');expectedRefs.set(M.path(r),r);}else if(d&&cmd!=='ACTIVITY_ADMIN_REVIEW')refs(d,expectedRefs,true);if(d&&ref.kind==='cycle'&&cmd!=='ACTIVITY_ADMIN_REVIEW'){const r=M.ref('capacity',ref.id);expectedRefs.set(M.path(r),r);}if(d?.activityRef?.kind==='activity'){const r=M.ref('attendanceCollection',d.activityRef.id);expectedRefs.set(M.path(r),r);}});
  }
  if(['ATTENDANCE_ROSTER_APPLY','ATTENDANCE_SAVE_DRAFT','ATTENDANCE_FINALIZE'].includes(cmd)||cmd==='ACTIVITY_REALIZE'&&input.payload.finalizeAttendance===true||!f4AttendanceScope_(cmd)||(cmd==='ACTIVITY_PUBLICATION_SET'&&['CANCEL','REOPEN'].includes(input.payload.action))||input.payload.calendarAssessmentRef||input.payload.sessionRef){const r=M.ref('capacity','registry');expectedRefs.set(M.path(r),r);documents.set(M.path(r),get(M.path(r)));}
  function addExpected(ref){const path=M.path(ref);if(!expectedRefs.has(path)){expectedRefs.set(path,ref);documents.set(path,get(path));}}
  // Calendar materialization reads the assignment created earlier in the same
  // atomic command. Fence its absence as well as every existing dependency.
  if(['CALENDAR_RESERVE','MEMBER_PRESENTATION_ACTIVITY_CREATE','CALENDAR_CHANGE_CONFIRM'].includes(cmd)){
   const units=input.payload.unitRef?[input.payload.unitRef]:input.payload.flowCaseRef?(get(M.path(input.payload.flowCaseRef))?.moves||[]).map(v=>v.unitRef):[];
   for(const unitRef of units)if(!get(M.path(unitRef))?.assignmentRef)addExpected(M.ref('assignment',M.hash({operationId:input.operationId,unit:unitRef.id}).slice(0,32)));
  }
  if(cmd==='QUOTA_CONFIGURE')for(const item of input.payload.axisLimits||[])addExpected(M.ref('bucket',M.hash({cycle:input.payload.cycleRef.id,axis:item.axisRef.id}).slice(0,32)));
  for(const [path,d] of documents){if(!d)continue;
   if(path===M.path(input.payload.unitRef||M.ref('unit','NONE'))&&['THEME_SUBMIT','THEME_REGULARIZE','THEME_REGULARIZE_ADMIN'].includes(cmd))addExpected(d.thematicRequestRef||M.ref('thematic',M.hash({unit:d.id,cycle:d.cycleRef.id}).slice(0,32)));
   if(cmd==='THEME_REGULARIZE_ADMIN'&&input.payload.presentationRef&&path.startsWith('canonicalActivities/')&&d.presentationSessionRef){const sess=get(M.path(d.presentationSessionRef));if(sess){addExpected(d.presentationSessionRef);for(const sl of sess.slots||[]){const u=sl?.unitRef&&get(M.path(sl.unitRef));if(u&&!u.presentationRef&&u.preAgendaBasisRef){addExpected(sl.unitRef);if(u.thematicRequestRef)addExpected(u.thematicRequestRef);}}}}
   if(cmd==='DYNAMIC_DECIDE'&&path.startsWith('presentationUnitHeads/')&&d.cycleRef)addExpected(d.dynamicOccupancyRef||M.ref('dynamic',M.hash({unit:d.id,cycle:d.cycleRef.id}).slice(0,32)));
   if(!['CALENDAR_CHANGE_PROPOSE','CALENDAR_CHANGE_CONFIRM','COMPATIBILITY_DECIDE','JOINT_PROPOSE','COMPOSITION_CONFIRM','JOINT_CONSENT','PUBLICATION_APPROVE','MEMBER_PRESENTATION_ACTIVITY_CREATE','PRESENTATION_CONTINUITY_CONNECT','CALENDAR_RESERVE','CALENDAR_RELEASE','SESSION_CONFIGURE'].includes(cmd)&&d.cycleRef?.kind&&d.cycleRef?.id){const cycle=documents.get(M.path(d.cycleRef)),cfg=cycle?.currentConfigRef&&documents.get(M.path(cycle.currentConfigRef));if(cfg?.parameters.quota)for(const axis of [d.principalAxisRef,d.candidate?.principalAxisRef,cmd==='THEME_REGULARIZE_ADMIN'&&path.startsWith('presentationUnitHeads/')?d.documentaryTheme?.principalAxisRef:null,path.startsWith('presentationQuotaOccupancies/')?d.axisRef:null,['THEME_SUBMIT','THEME_REGULARIZE','THEME_REGULARIZE_ADMIN'].includes(cmd)&&path.startsWith('presentationUnitHeads/')?input.payload.principalAxisRef:null,cmd==='THEME_VALIDATE'&&path.startsWith('presentationThematicRequests/')?input.payload.reviewedContent?.principalAxisRef:null].filter(Boolean))addExpected(M.ref('bucket',M.hash({cycle:d.cycleRef.id,axis:axis.id}).slice(0,32)));}
  }
  N(expectedRefs.size<=48,'SCOPE_TOO_LARGE','PREPARATION_DEPENDENCIES');
  const expected=[...expectedRefs].map(([path,ref])=>({...ref,...(documents.get(path)?{revision:documents.get(path).revision}:{exists:false})}));
  const direct=[...selected.values()],primary=direct.filter(r=>!['policy','artifact','config','assessment','receipt','review','realization','reconciliation'].includes(r.kind)),targetRefs=(primary.length?primary:direct).filter(r=>cmd!=='ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN'||r.kind!=='person');N(targetRefs.length>0&&targetRefs.length<=32,'SCOPE_TOO_LARGE');
  let last;
  for(const authorization of selectors(cmd.startsWith('ATTENDANCE_EXTRAORDINARY_')||(cmd.startsWith('THEME_EXTRAORDINARY_')||cmd==='THEME_REGULARIZE_ADMIN'))){if((cmd.startsWith('THEME_EXTRAORDINARY_')||cmd==='THEME_REGULARIZE_ADMIN')&&(authorization.kind!=='ROLE'||get('memberAuthzPolicies/'+authorization.sourceId)?.actorSelector.roleKey!=='DIRETOR_ADMINISTRATIVO'))continue;
   const self=authorization.kind==='SELF'||authorization.kind==='DEV_ADMIN'&&authorization.actorScope==='SELF';
   if(cmd==='DYNAMIC_CANCEL'&&input.payload.cause!=='WITHDRAWAL'&&self)continue;
   if(!contract.actors.includes(self?'PORTAL_AUTHENTICATED_MEMBER':'BOARD_ACTOR'))continue;
   // A linked session/flow can mention a partner. Do not add unrelated partner
   // documents to a member's optimistic preconditions; handlers still enforce
   // their own required reads and ownership inside the transaction.
   const binding=get('memberAuthBindings/'+identity.uid),ownExpected=!self?expected:expected.filter(ref=>{const path=M.path({kind:ref.kind,id:ref.id,...(ref.parent?{parent:ref.parent}:{})}),d=documents.get(path),owner=d?.personRef?.id||d?.ownerPersonRef||(d?.unitRef&&documents.get(M.path(d.unitRef))?.personRef?.id)||(d?.presentationRef&&documents.get(M.path(d.presentationRef))?.personRef?.id);if(!owner||owner===binding.idPessoa||selected.has(path))return true;return ['JOINT_PROPOSE','JOINT_CONSENT'].includes(cmd)&&ref.kind==='unit';});
   const request={schemaVersion:'geapa-act-command-v13',...input,target:{scope:{targetRefs},expected:ownExpected,authorization},evidenceRefs:[],decisionRef:null};
   try{const q=f4ActivitiesPipeline_().authorization(get,request,identity,clock(),identity.expiresAt)[0];f4SharedAuthz_().authorize(get,q,clock());
    if(!quotaPrepared&&cmd!=='QUOTA_CONFIGURE'){let changed=false;for(const ref of expectedRefs.values())if(ref.kind==='bucket')changed=f4ActivitiesQuotaQueue_({db,config:options.config,clock}).refresh(ref,reader=>authorizePrepared(reader,request))||changed;if(changed)return prepare(input,true);}
    return request;}catch(e){last=e;if(!['AUTH_BINDING_INVALID','ACCESS_REVOKED','AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','RESOURCE_NOT_ASSIGNED','GRANT_REVOKED','GRANT_SUSPENDED'].includes(e.code))throw e;}
  }
  N(false,'AUTHORIZATION_DENIED',last?.reasonCode||'NO_CURRENT_AUTHORITY');
 }
 function readAuthority(resources,self,readCapability,scopeKey){return sourceSnapshot(()=>readAuthorityFromSources(resources,self,readCapability,scopeKey));}
 function readAuthorityFromSources(resources,self,readCapability,scopeKey){
  const now=clock();
  if(devAdminProfile(now)){
   const d=f4DevAdmin_(),a=d.identify(get,identity.uid,now),capability=readCapability||(self?'ACTIVITY_ATTENDANCE_READ_SELF':'ACTIVITY_BOARD_READ');
   const q={schemaVersion:'act-authz-request-v13',uid:identity.uid,kind:'DEV_ADMIN',sourceId:identity.uid,functionId:null,actorScope:self?'SELF':null,capability,expected:d.expected(a),tokenExpiresAt:M.stamp(identity.expiresAt),admissionExpiresAt:M.stamp(identity.expiresAt),target:{personId:a.binding.idPessoa,scopeKey:self?'SELF':scopeKey||'ACTIVITIES',boardId:null,roleKey:null,resources,fieldMask:[],command:null},evidenceRefs:[]};
   return {personId:a.binding.idPessoa,q,proof:d.authorize(get,q,now).proof};
  }
  const capability=readCapability||(self?'ACTIVITY_ATTENDANCE_READ_SELF':'ACTIVITY_BOARD_READ'),identified=identifyMember(now,['PRESENTATION_MATERIAL_READ_SELF','PRESENTATION_MATERIAL_NOTICE_SELF'].includes(capability)?'SUSP_MAT':'SUSP_NONE',state=>['PRESENTATION_MATERIAL_READ_SELF','PRESENTATION_MATERIAL_NOTICE_SELF'].includes(capability)&&state.state==='SUSPENSO'&&state.blocked),b=identified.binding,control=identified.control,subject=identified.subject;N(['ACTIVITY_ATTENDANCE_READ_SELF','ACTIVITY_AGENDA_READ_SELF','ACTIVITY_BOARD_READ','PRESENTATION_SELF_READ','PRESENTATION_MATERIAL_READ_SELF','PRESENTATION_MATERIAL_NOTICE_SELF','PRESENTATION_BOARD_READ'].includes(capability),'VALIDATION_ERROR');
  for(const selector of selectors()){if(selector.kind==='EXPLICIT'||(selector.kind==='SELF')!==self)continue;const source=get('memberAuthzPolicies/'+selector.sourceId);if(!source||!source.capabilities.includes(capability))continue;
   const q={schemaVersion:'act-authz-request-v13',uid:identity.uid,...selector,capability,expected:{authorityEpoch:control.epoch,policyEpoch:control.policyEpoch,readAuthzEpoch:control.readAuthzEpoch,subjectEpoch:subject.authzEpoch,bindingVersion:b.bindingVersion,personRevision:identified.actor.h.revision,authorizationRevision:source.revision},tokenExpiresAt:M.stamp(identity.expiresAt),admissionExpiresAt:M.stamp(identity.expiresAt),target:{personId:b.idPessoa,scopeKey:self?'SELF':scopeKey||'ACTIVITIES',boardId:null,roleKey:null,resources,fieldMask:[],command:null},evidenceRefs:[]};
   try{const proof=f4SharedAuthz_().authorize(get,q,now).proof;return {personId:b.idPessoa,q,proof};}catch(e){if(!['AUTH_BINDING_INVALID','ACCESS_REVOKED','AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}
  }N(false,'AUTHORIZATION_DENIED');
 }
 function resume(key){
  f4SharedCommandCatalog_().selector(key);N(key.commandType.startsWith('ACT.')&&settings.commands.includes(key.commandType.slice(4)),'CONFIG_CAPABILITY_DISABLED');
  return db.transaction(tx=>{const get=p=>tx.get(p).data();f4ActivitiesPipeline_().statusAccess(get,identity,key,clock());const provenance=get('commandProvenance/'+key.operationId),ticket=provenance&&get('memberAdmissionTickets/'+provenance.ticketId);
   N(ticket?.ownerUid===identity.uid&&ticket.digest===key.digest&&ticket.requestEnvelope?.commandType===key.commandType,'AUTHORIZATION_DENIED');
   const r=ticket.requestEnvelope;return Object.fromEntries(['schemaVersion','operationId','commandType','target','payload','evidenceRefs','decisionRef'].map(k=>[k,r[k]]));
  });
 }
 function prefetchPaths(reader,paths){
  const list=[...new Set(paths.filter(p=>typeof p==='string'&&p))];
  for(let i=0;i<list.length;i+=180){const part=list.slice(i,i+180);if(typeof db?.getMany==='function')db.getMany(part);for(const p of part)reader(p);}
 }
 function safeAuthPath(r){
  if(!r||typeof r.kind!=='string'||typeof r.id!=='string')return null;
  try{const p=M.path(r);return M.validPath(p)?p:null;}catch{return null;}
 }
 function prefetchUploadAuthSources(reader,out){
  const reg=out?.details?.administrativeRegistration,op=out?.createdByOperation,uid=identity.uid;
  prefetchPaths(reader,[op?'commandProvenance/'+op:null,op?'commandRequests/'+op:null,'memberAuthorityControl/MEMBERS','memberAuthBindings/'+uid,'coreDevAdmins/'+uid,'portalUsers/'+uid,safeAuthPath(reg?.unitRef),safeAuthPath(reg?.presentationRef),safeAuthPath(out?.targetRef),safeAuthPath(out?.policyRef),safeAuthPath(out?.activityRef),safeAuthPath(out?.cycleRef)]);
  const prov=op&&reader('commandProvenance/'+op),b=reader('memberAuthBindings/'+uid),rqPay=prov?.ticketId?reader('memberAdmissionTickets/'+prov.ticketId)?.requestEnvelope?.payload:null;
  const wave2=[prov?.ticketId?'memberAdmissionTickets/'+prov.ticketId:null,safeAuthPath(rqPay?.opportunityRef)];
  for(const q of prov?.authRequests||[]){if(q?.sourceId)wave2.push((q.kind==='EXPLICIT'?'memberExplicitGrants/':'memberAuthzPolicies/')+q.sourceId);}
  if(b?.idPessoa)wave2.push('memberAggregateHeads/'+b.idPessoa,'memberCurrentStates/'+b.idPessoa,'memberAuthzSubjects/'+b.idPessoa,'memberIdentities/'+b.idPessoa);
  const u=safeAuthPath(reg?.unitRef)?reader(safeAuthPath(reg.unitRef)):null;
  if(u){wave2.push(safeAuthPath(u.presentationRef),safeAuthPath(u.assignmentRef));}
  const prPath=safeAuthPath(u?.presentationRef)||(out?.targetRef?.kind==='presentation'?safeAuthPath(out.targetRef):null);
  const pr=prPath?reader(prPath):null;
  if(pr){
   for(const r of [pr.materialRequirementRef,pr.photoPolicyRef,pr.photo?.policyRef,pr.realizationRef,pr.cycleRef,pr.activityRef?.resolution==='RESOLVED'?pr.activityRef.ref:null])wave2.push(safeAuthPath(r));
  }
  prefetchPaths(reader,wave2);
  const head=b?.idPessoa&&reader('memberAggregateHeads/'+b.idPessoa),assign=safeAuthPath(u?.assignmentRef)&&reader(safeAuthPath(u.assignmentRef));
  const req=safeAuthPath(pr?.materialRequirementRef)&&reader(safeAuthPath(pr.materialRequirementRef)),actPath=pr?.activityRef?.resolution==='RESOLVED'?safeAuthPath(pr.activityRef.ref):null,act=actPath&&reader(actPath);
  const wave3=[...(Array.isArray(head?.paths)?head.paths:[]),safeAuthPath(assign?.sessionRef),safeAuthPath(req?.uploadPolicyRef),safeAuthPath(act?.cycleRef),safeAuthPath(act?.realizationRef)];
  prefetchPaths(reader,wave3);
  if(Array.isArray(head?.paths)){
   const fns=head.paths.filter(p=>p.startsWith('memberFunctions/')).map(reader).filter(Boolean);
   prefetchPaths(reader,fns.flatMap(f=>['memberBoardHeads/'+f.idDiretoria,'memberRoleCatalog/'+f.idCargo,'memberGovernanceTerms/'+f.idTermo]));
   const bhPaths=fns.flatMap(f=>reader('memberBoardHeads/'+f.idDiretoria)?.paths||[]);
   prefetchPaths(reader,bhPaths);
   const terms=bhPaths.filter(p=>p.startsWith('memberGovernanceBoardTerms/')).map(reader).filter(Boolean).map(t=>'memberGovernanceTerms/'+t.idTermo);
   prefetchPaths(reader,terms);
  }
 }
 function authorizeUpload(reader,out){
  prefetchUploadAuthSources(reader,out);
  const registration=out?.details?.administrativeRegistration;
  if(registration){
   N(settings.commands.includes('THEME_REGULARIZE_ADMIN')&&out.actor?.uid===identity.uid&&f4ActivitiesFileStorage_().isCreate(out),'AUTHORIZATION_DENIED');
   const provenance=reader('commandProvenance/'+out.createdByOperation),ticket=provenance&&reader('memberAdmissionTickets/'+provenance.ticketId),r=ticket?.requestEnvelope;
   const matchTarget=registration.unitRef?r?.payload?.unitRef?.id===registration.unitRef.id:(registration.presentationRef&&r?.payload?.presentationRef?.id===registration.presentationRef.id);
   N(r?.commandType==='ACT.THEME_REGULARIZE_ADMIN'&&r.payload.section===registration.section&&matchTarget&&r.payload.fileDescriptor&&provenance.ownerUid===identity.uid,'AUTHORIZATION_DENIED');
   const access=f4ActivitiesPipeline_().statusAccess(reader,identity,{operationId:out.createdByOperation,commandType:r.commandType,digest:provenance.digest},clock());
   N(access.proof.kind==='ROLE'&&reader('memberRoleCatalog/'+access.proof.roleId)?.roleKey==='DIRETOR_ADMINISTRATIVO'&&access.proof.functionId===out.authorityBasis.functionBasis.functionId,'AUTHORIZATION_DENIED');
   let pr,fallbackCycleRef=null;
   if(registration.unitRef){
    const u=reader(M.path(registration.unitRef));pr=u?.presentationRef&&reader(M.path(u.presentationRef));
    const s=u?.assignmentRef&&reader(M.path(u.assignmentRef))?.sessionRef&&reader(M.path(reader(M.path(u.assignmentRef)).sessionRef)),act=s?.activityRef&&reader(M.path(s.activityRef)),actRz=act?.realizationRef&&reader(M.path(act.realizationRef));
    const realization=pr?.realizationRef&&reader(M.path(pr.realizationRef));
    N(pr&&pr.id===out.targetRef.id&&pr.personRef?.id===u.personRef.id&&(!u.membershipExit||realization?.recognized===true&&realization.occurred===true&&realization.presentationRef?.id===pr.id||act?.recordMode==='NEW_V2'&&act.status==='OCCURRED'&&actRz?.recognized===true&&actRz.occurred===true),'STALE_REVISION');
   }else{
    pr=registration.presentationRef&&reader(M.path(registration.presentationRef));
    const act=pr?.activityRef?.resolution==='RESOLVED'&&reader(M.path(pr.activityRef.ref));
    const realization=act?.realizationRef&&reader(M.path(act.realizationRef));
    N(pr?.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity&&pr.id===out.targetRef.id&&act?.recordMode==='NEW_V2'&&act.status==='OCCURRED'&&realization?.recognized===true&&realization.occurred===true,'STALE_REVISION');
    fallbackCycleRef=act?.cycleRef||null;
   }
   if(registration.section==='PHOTO'){
    const {ref,policy}=f4ActivitiesPhotoPolicy_(reader,pr,fallbackCycleRef);
    N(ref?.id===out.policyRef.id&&policy?.allowBoardUpload===true&&(!pr.photo||out.photoSubmitted&&out.status==='CONFIRMED'),'STALE_REVISION');
   }else if(registration.historicalPresentation){
    const cyc=fallbackCycleRef&&reader(M.path(fallbackCycleRef)),effCfg=cyc?.currentConfigRef&&f4CycleEffectiveConfiguration_(reader(M.path(cyc.currentConfigRef)),reader),cfgReq=effCfg?.parameters?.ordinaryMaterialRequirementRef&&reader(M.path(effCfg.parameters.ordinaryMaterialRequirementRef));
    N(cfgReq?.uploadPolicyRef?.id===out.policyRef.id&&((pr.documentaryMaterial?.revision||0)===registration.fileRevision&&!pr.documentaryMaterial||out.documentaryMaterialSubmitted&&out.status==='CONFIRMED'),'STALE_REVISION');
   }else{
    const rq=pr.materialRequirementRef&&reader(M.path(pr.materialRequirementRef));
    N(rq?.uploadPolicyRef?.id===out.policyRef.id&&((rq.revision===registration.fileRevision||registration.fileRevision===0&&rq.revision===1&&rq.originRef?.operationId===out.createdByOperation)&&!rq.currentSubmissionRef&&!rq.currentRegularizationRef||out.submissionRef&&out.status==='CONFIRMED'),'STALE_REVISION');
   }
   return;
  }
  if(out?.details?.purpose==='PRESENTATION_PHOTO')return f4ActivitiesPhotoAuthorizeUpload_(reader,out,{identity,settings,clock});
  if(out?.details?.purpose==='ATTENDANCE_PROOF')return f4AttendanceProofAuthorizeUpload_(reader,out,{identity,settings,clock});
  N(settings.commands.includes('ARTIFACT_UPLOAD_REQUEST')&&f4ActivitiesFileStorage_().isCreate(out)&&out.actor?.uid===identity.uid&&C.op(out.createdByOperation),'AUTHORIZATION_DENIED');
  const provenance=reader('commandProvenance/'+out.createdByOperation),ticket=provenance&&reader('memberAdmissionTickets/'+provenance.ticketId),request=ticket?.requestEnvelope;
  N(provenance?.ownerUid===identity.uid&&request?.commandType==='ACT.ARTIFACT_UPLOAD_REQUEST'&&M.path(request.payload.presentationRef)===M.path(out.targetRef),'AUTHORIZATION_DENIED');
  const key={operationId:out.createdByOperation,commandType:request.commandType,digest:provenance.digest};f4ActivitiesPipeline_().statusAccess(reader,identity,key,clock());
  const pr=reader(M.path(out.targetRef)),rq=pr?.materialRequirementRef&&reader(M.path(pr.materialRequirementRef)),expected=out.details.requirementRevisionRef;
  N(pr?.personRef?.id===out.actor.personId&&rq&&rq.currentRevisionRef.id===expected.id&&rq.currentRevisionRef.number===expected.number&&(!rq.currentRegularizationRef||out.status==='CONFIRMED'),'AUTHORIZATION_DENIED','UPLOAD_CONTEXT_CHANGED');
  if(request.payload.opportunityRef){const opportunity=reader(M.path(request.payload.opportunityRef));N(opportunity?.presentationRef?.id===pr.id&&opportunity.status==='OPEN'&&clock()<=M.ms(opportunity.dueAt),'DEADLINE_VIOLATION');}
 }
 function publicFact(d){const allowed=['recordMode','historicalAttendanceFact','countsAbsence','applicableAtDate','id','revision','title','name','label','location','civilDate','startsAt','endsAt','typeRef','typeSnapshot','status','personRef','membershipRef','activityRef','periodId','durationMinutes','frequencyBasis','state','opensAt','closesAt','rosterCount','unrecordedCount','reason','submittedAt','decisionReason','decidedAt','recordedAt','recordedBy','pendingJustificationRef','countsAttendance','allowsJustification','visibility','civilStart','civilEnd','unit','justifiedMode','summary','action','subjectRef','occurredAt','realizationRef','periodRef','justificationEndsAt'];return Object.fromEntries(Object.entries(d).filter(([k])=>allowed.includes(k)));}
 function read(input){
  C.exact(input,['view','limit',...['cursor','periodId','activityId'].filter(k=>Object.hasOwn(input,k))]);N(Number.isInteger(input.limit)&&input.limit>=1&&input.limit<=20,'VALIDATION_ERROR');
  const views={types:'activityTypes',activities:'canonicalActivities',periods:'activityFrequencyPeriods',collections:'activityAttendanceCollections',attendance:'activityAttendance',justifications:'activityJustifications',history:'activityHistory',mine:'activityAttendance',myHistory:'activityHistory',frequency:'activityAttendance'},collection=views[input.view];N(collection,'VALIDATION_ERROR');
  const self=['mine','myHistory','frequency'].includes(input.view),binding=get('memberAuthBindings/'+identity.uid);N(binding?.active,'AUTHORIZATION_DENIED');
  // An empty SELF listing is authorized by its protected policy and current Members identity.
  const auth=readAuthority(self?[]:['activityAttendanceRegistry/current'],self),filters=[];
  if(self)filters.push({field:'ownerPersonRef',op:'EQUAL',value:auth.personId});
  if(input.periodId){N(M.id(input.periodId),'VALIDATION_ERROR');filters.push({field:'periodId',op:'EQUAL',value:input.periodId});}
  if(input.activityId){N(M.id(input.activityId),'VALIDATION_ERROR');filters.push({field:'activityRef',op:'EQUAL',value:M.ref('activity',input.activityId)});}
  const epoch=get('activityAttendanceRegistry/current')?.epoch||0;
  if(input.cursor)N(input.cursor.epoch===epoch&&M.id(input.cursor.id),'STALE_REVISION','LIST_CHANGED');
  const plan={collection,filters,limit:input.limit,order:[{field:'__name__',direction:'ASCENDING'}]};
  if(input.cursor)plan.cursor=[new F.DocumentReference('projects/'+options.config.projectId+'/databases/(default)/documents/'+(f4DevBoundary_().root?f4DevBoundary_().root+'/':'')+collection+'/'+input.cursor.id)];
  const rows=db.query(plan),items=rows.map(({data:d})=>{
   if(self)N(d.ownerPersonRef===auth.personId,'AUTHORIZATION_DENIED');const out=publicFact(d);
   if(collection==='activityAttendance'){const activity=get(M.path(d.activityRef)),c=get('activityAttendanceCollections/'+d.activityRef.id),realization=activity?.realizationRef&&get(M.path(activity.realizationRef));out.activityTitle=activity?.title||'';out.countable=(d.recordMode==='HISTORICAL_PARTIAL'&&d.historicalAttendanceFact===true||!!c?.lastFinalizedAt&&!!d.officialRecordedAt)&&activity?.legacyStatus!=='CANCELADA'&&!['CANCELLED','NOT_OCCURRED','ARCHIVED'].includes(activity?.status);}
   return out;
  });
  f4SharedAuthz_().recheck(get,auth.q,auth.proof,clock());N((get('activityAttendanceRegistry/current')?.epoch||0)===epoch,'STALE_REVISION','LIST_CHANGED');
  const complete=rows.length<input.limit;return {items,epoch,complete,nextCursor:complete?null:{id:items[items.length-1].id,epoch},...(input.view==='frequency'?{frequency:f4AttendanceFrequency_(items,complete&&!input.cursor)}:{})};
 }
 function capabilityHintsSet(scopeKey='ACTIVITIES'){
  const now=clock(),key=String(scopeKey);
  if(snapshotMemo){const hit=snapshotMemo.capabilityHints.get(key);if(hit&&now>=hit.at&&now<hit.until)return hit.value;}
  if(devAdminProfile(now)){
   const allCaps=new Set(f4ActivitiesAuthzDomain_().contracts().caps);
   if(snapshotMemo)snapshotMemo.capabilityHints.set(key,{at:now,until:snapshotMemo.devAdmin?.until||identity.expiresAt,value:allCaps});
   return allCaps;
  }
  const hints=new Set(),K=f4ActivitiesAuthzDomain_().contracts(),binding=get('memberAuthBindings/'+identity.uid);
  const selList=selectors();
  const bounds=[snapshotMemo?.selectors.get(false)?.until||identity.expiresAt];
  for(const selector of selList)if(selector.kind==='ROLE'){
   const source=get('memberAuthzPolicies/'+selector.sourceId);
   if(source?.issuedAt)bounds.push(M.ms(source.issuedAt));if(source?.expiresAt)bounds.push(M.ms(source.expiresAt));
   try{K.policy(source);K.live(source,now);}catch(e){if(['AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED','AUTHORIZATION_DENIED'].includes(e.code))continue;throw e;}
   if(source.targets.ownPerson||!source.targets.allowedPersons.includes(binding.idPessoa)||!(source.targets.allowedTargetScopes.includes(key)||source.targets.resourceScope?.kind==='PRESENTATIONS'&&source.targets.resourceScope.cycleAccess==='ALL'&&/^PRESC_/.test(key)))continue;
   for(const cap of source.capabilities)if(K.roleCapability(cap,source.actorSelector))hints.add(cap);
  }
  if(snapshotMemo)snapshotMemo.capabilityHints.set(key,{at:now,until:nextTimeBound(now,bounds),value:hints});
  return hints;
 }
 function capabilityHints(scopeKey='ACTIVITIES'){
  return new Set(capabilityHintsSet(scopeKey));
 }
 function commandAvailable(command,scopeKey='ACTIVITIES'){
  const contract=f4ActivitiesContracts_()[command];return settings.commands.includes(command)&&!!contract&&contract.capabilities.some(cap=>capabilityHintsSet(scopeKey).has(cap));
 }
 // Availability only, for SELF UI already restricted by readAuthority and ownership.
 // This does not authorize a command; preparation/admission/commit reauthorize it.
 // Read-only capability probe through the SAME canonical command authorization.
 function commandAccess(command,targetRefs,actorScope='ROLE'){
  if(!commandConfigured(command))return false;
  const contract=f4ActivitiesContracts_()[command],payload={},activity=targetRefs.find(r=>r.kind==='activity'),window=targetRefs.find(r=>r.kind==='exceptionalWindow');
  for(const field of contract.fields.filter(f=>!f.startsWith('?')))payload[field]={};
  for(const ref of targetRefs){const field=ref.kind+'Ref';if(Object.hasOwn(payload,field)||contract.fields.includes('?'+field))payload[field]=ref;}
  if('proposalRef'in payload&&command.startsWith('ACTIVITY_RECTIFICATION_')&&targetRefs.every(r=>r.kind!=='rectification'))payload.proposalRef=M.ref('rectification','probe_'+(activity?.id||'0'));
  if(activity){if('activityRef'in payload||contract.fields.includes('?activityRef'))payload.activityRef=activity;if('activityRefs'in payload)payload.activityRefs=[activity];if('typeRef'in payload){const type=get(M.path(activity))?.typeRef;
   // Imported records can legitimately have no operational model. Do not build
   // an invalid command probe or invent a model just to render their read menu.
   if(!type)return false;payload.typeRef=type;}}
  if(window)payload.windowRef=window;
  const expected=[];
  if(f4AxisCommand_(command)){
   const ref=targetRefs[0],revision=get(M.path(ref))?.revision;
   if(!revision)return false;
   payload.expectedRevision=revision;
   expected.push({...ref,revision});
  }
  for(const authorization of selectors(command.startsWith('ATTENDANCE_EXTRAORDINARY_')||(command.startsWith('THEME_EXTRAORDINARY_')||command==='THEME_REGULARIZE_ADMIN'))){if((command.startsWith('THEME_EXTRAORDINARY_')||command==='THEME_REGULARIZE_ADMIN')&&(authorization.kind!=='ROLE'||get('memberAuthzPolicies/'+authorization.sourceId)?.actorSelector.roleKey!=='DIRETOR_ADMINISTRATIVO'))continue;
   const self=authorization.kind==='SELF'||authorization.actorScope==='SELF';
   if(self!==(actorScope==='SELF'))continue;
   const request={schemaVersion:'geapa-act-command-v13',operationId:'00000000000000000000000000000000',commandType:'ACT.'+command,payload,target:{scope:{targetRefs},expected,authorization},evidenceRefs:[],decisionRef:null};
   try{const q=f4ActivitiesPipeline_().authorization(get,request,identity,clock(),identity.expiresAt)[0],proof=f4SharedAuthz_().authorize(get,q,clock()).proof;if(readProofs)readProofs.push({q,proof});return true;}
   catch(e){if(!['AUTH_BINDING_INVALID','ACCESS_REVOKED','AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}
  }return false;
 }
 function commandAccessDetail(command,targetRefs,actorScope='ROLE'){
  if(!commandConfigured(command))return {allowed:false,category:'CONFIG_UNAVAILABLE',reason:'Operação indisponível na configuração técnica deste ambiente.'};
  const contract=f4ActivitiesContracts_()[command],activity=targetRefs.find(r=>r.kind==='activity'),actDoc=activity?get(M.path(activity)):null;
  const K=f4ActivitiesAuthzDomain_().contracts(),nowMs=clock();
  let hasRoleCompetence=false,hasLiveMatchingPolicy=false,hasExpiredMatchingPolicy=false;
  try{
   if(devAdminProfile(nowMs)){
    hasRoleCompetence=true;hasLiveMatchingPolicy=true;
   }else{
    const identified=identifyMember(nowMs,'SUSP_ANY',s=>s.state==='SUSPENSO');
    const pid=identified.binding.idPessoa;
    const matchingFns=[];
    for(const cur of identified.derived.currentFunctions){
     const f=identified.actor.d['memberFunctions/'+cur.idVigencia],role=f&&identified.actor.d['memberRoleCatalog/'+f.idCargo];
     if(!f||!role)continue;
     if(contract.capabilities.some(cap=>K.roleCapability(cap,{kind:'ROLE',roleKey:role.roleKey,group:role.group,actorScope:f.scopeKey})))matchingFns.push({f,role});
    }
    hasRoleCompetence=matchingFns.length>0;
    if(hasRoleCompetence){
     for(const sourceId of settings.policyIds){
      const p=get('memberAuthzPolicies/'+sourceId);
      if(!p||p.proofKind!=='ROLE'||!p.active)continue;
      if(!contract.capabilities.some(cap=>Array.isArray(p.capabilities)&&p.capabilities.includes(cap)))continue;
      if(!matchingFns.some(({f,role})=>p.actorSelector?.roleKey===role.roleKey&&p.actorSelector?.group===role.group&&p.actorSelector?.actorScope===f.scopeKey))continue;
      if(!p.targets?.ownPerson&&!p.targets?.allowedPersons?.includes(pid))continue;
      const expMs=p.expiresAt?M.ms(p.expiresAt):0,issMs=p.issuedAt?M.ms(p.issuedAt):0;
      if(issMs<=nowMs&&nowMs<expMs)hasLiveMatchingPolicy=true;
      else if(expMs&&expMs<=nowMs)hasExpiredMatchingPolicy=true;
     }
    }
   }
  }catch{}
  if(!hasRoleCompetence)return {allowed:false,category:'NO_INSTITUTIONAL_COMPETENCE',reason:'Seu cargo institucional vigente não possui competência para esta ação.'};
  if(activity&&contract.fields.includes('typeRef')&&!actDoc?.typeRef){
   return {allowed:false,category:'MISSING_DEPENDENCY',reason:'Dependência operacional ausente: a atividade não possui modelo operacional vinculado.'};
  }
  const routeDoc=get('commandExecutorRoutes/ACT_FLOW_'+command);
  if(routeDoc){
   if(routeDoc.state!=='ACTIVE')return {allowed:false,category:'CONFIG_UNAVAILABLE',reason:'A rota técnica desta operação está desativada ou encerrada neste ambiente.'};
   if(routeDoc.expiresAt&&M.ms(routeDoc.expiresAt)<=nowMs)return {allowed:false,category:'AUTHORIZATION_EXPIRED',reason:'A autorização técnica de execução desta ação expirou neste ambiente.'};
   if(Array.isArray(routeDoc.actorUids)&&!routeDoc.actorUids.includes(identity.uid))return {allowed:false,category:'OUT_OF_AUTHORIZED_SCOPE',reason:'Seu acesso não está incluído no escopo técnico de execução desta ação neste ambiente.'};
   if(activity&&routeDoc.scopeId&&(!['ACTIVITY_SAVE','ACTIVITY_PUBLICATION_SET','ACTIVITY_REALIZE'].includes(command)||actDoc?.presentationSessionRef)){
    const s=get('actFlowExecutorScopes/'+routeDoc.scopeId),actPath=M.path(activity);
    const inStatic=!!(s&&Array.isArray(s.resourcePaths)&&s.resourcePaths.includes(actPath));
    const inBoundary=!!(s?.operational&&f4ActCycleBoundary_().contains(get,actPath,s.operational,false));
    if(s&&!inStatic&&!inBoundary)return {allowed:false,category:'OUT_OF_AUTHORIZED_SCOPE',reason:'Esta atividade ou seu ciclo está fora do escopo operacional autorizado para esta ação.'};
   }
  }
  if(commandAccess(command,targetRefs,actorScope))return {allowed:true,category:null,reason:''};
  if(hasLiveMatchingPolicy)return {allowed:false,category:'OUT_OF_AUTHORIZED_SCOPE',reason:'Esta atividade ou seu ciclo está fora do escopo autorizado pela sua política vigente.'};
  if(hasExpiredMatchingPolicy)return {allowed:false,category:'AUTHORIZATION_EXPIRED',reason:'Sua autorização operacional para esta ação expirou neste ambiente.'};
  return {allowed:false,category:'CONFIG_UNAVAILABLE',reason:'Nenhuma política operacional ativa foi habilitada para esta ação neste ambiente.'};
 }
 function commandConfigured(command){return settings.commands.includes(command)&&!!f4ActivitiesContracts_()[command];}
 function activityContext(includeNavigation=true){return readWithAuthoritySnapshot(recheck=>{
  let auth,board=false,materialOnly=false;try{auth=readAuthority(['activityAttendanceRegistry/current'],false);board=true}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;try{auth=readAuthority([],true,'ACTIVITY_AGENDA_READ_SELF');}catch(inner){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(inner.code))throw inner;auth=readAuthority([],true,'PRESENTATION_MATERIAL_READ_SELF');materialOnly=true;}}
  const head=get('memberAggregateHeads/'+auth.personId),person=get('memberIdentities/'+auth.personId),profile=get('memberPortalProfiles/'+auth.personId);
  N(head&&person,'UNRESOLVED_DEPENDENCY');recheck([auth]);
  const hints=materialOnly?new Set():capabilityHints();
  // UI hints only. Every prepare/admission/commit reauthorizes the real command.
  const navigation=includeNavigation?f4AdministrativeNavigationHints_({get,identity,now:clock(),board,probe:(resources,capability,scope)=>{const proof=readAuthority(resources,false,capability,scope);recheck([proof]);}}):null;
  const social=(typeof profile?.socialName==='string'&&profile.socialName.trim())?profile.socialName.trim():undefined;
  const nick=profile?.sourceRevision===head.revision&&profile.nickname?profile.nickname:undefined;
  const pref=profile?.sourceRevision===head.revision&&profile.preferredName?profile.preferredName:undefined;
  return {schemaVersion:'act-portal-context-v1',operationalPreferences:f4InstitutionalParameters_().preference(get),idPessoa:auth.personId,nome:social||(profile?.sourceRevision===head.revision?profile.displayLabel:person.displayName||''),...(social?{socialName:social}:{}),...(nick?{nickname:nick}:{}),...(pref?{nomePreferencia:pref}:{}),...(person.institutionalCode?{institutionalCode:person.institutionalCode}:{}),accessProfile:auth.proof.kind==='DEV_ADMIN'?'DEV_ADMIN':null,board,materialOnly,...(navigation?{navigation}:{}),activityAgendaDirect:settings.activityAgendaDirect===true,canManageActivity:board&&hints.has('ACTIVITY_MANAGE')&&settings.commands.includes('ACTIVITY_SAVE'),canRealizeActivity:board&&hints.has('ACTIVITY_REALIZATION_MANAGE')&&settings.commands.includes('ACTIVITY_REALIZE'),canConfigureActivity:board&&[['ACTIVITY_CONFIG_MANAGE','ACTIVITY_TYPE_SAVE'],['ACTIVITY_MODEL_AUTHOR','ACTIVITY_MODEL_DRAFT_SAVE'],['ACTIVITY_MODEL_APPROVE','ACTIVITY_MODEL_APPROVE'],['ACTIVITY_MODEL_USAGE_MANAGE','ACTIVITY_MODEL_USAGE_SET']].some(([cap,command])=>hints.has(cap)&&settings.commands.includes(command)),canCreateActivity:board&&hints.has('ACTIVITY_MANAGE')&&settings.commands.includes('ACTIVITY_SAVE'),canRegisterAttendance:board&&hints.has('ACTIVITY_ATTENDANCE_MANAGE')&&settings.commands.includes('ATTENDANCE_FINALIZE'),validUntil:Math.min(identity.expiresAt,clock()+60000,navigation?.validUntil??Infinity)};
 });}
 // Institutional consultation has independent canonical ROLE policies.
 // Never renew unrelated ACT privileges merely to enter another module.
 function context(includeNavigation=true){
  try{return activityContext(includeNavigation);}catch(e){
   if(!includeNavigation||!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code))throw e;
   return sourceSnapshot(()=>{
    const result=f4InstitutionalBootstrapContext_({get,identity,now:clock()}),entries=[...snapshot.entries()],paths=entries.map(([p])=>p);
    options.authorityPaths?.push(...paths);
    sourceSnapshot(()=>{for(const [p,v] of entries)N(C.hash(get(p)==null?null:F.encode(get(p)))===C.hash(v==null?null:F.encode(v)),'ACCESS_REVOKED');f4InstitutionalBootstrapContext_({get,identity,now:clock()});},true,paths);
    return result;
   },true);
  }
 }
 function authorizePrepared(reader,request){
  N(request?.commandType?.startsWith('ACT.')&&settings.commands.includes(request.commandType.slice(4)),'CONFIG_CAPABILITY_DISABLED');
  const q=f4ActivitiesPipeline_().authorization(reader,request,identity,clock(),identity.expiresAt)[0];
  return f4SharedAuthz_().authorize(reader,q,clock());
 }
 // Preparation may validate repeatedly, but each boundary gets fresh sources.
 // Transaction prefetch uses that transaction's own reads, never this cache.
 function prefetchAuthority(tx){f4ActivitiesPrefetchCommand_(tx,identity.uid);for(let i=0;i<settings.policyIds.length;i+=180)tx.getAll(settings.policyIds.slice(i,i+180).map(id=>'memberAuthzPolicies/'+id));}
 return {withSourceSnapshot:fn=>sourceSnapshot(fn,true),recheckAuthority:auth=>sourceSnapshot(()=>f4SharedAuthz_().recheck(get,auth.q,auth.proof,clock()),true),authorizePreparedFresh:request=>sourceSnapshot(()=>authorizePrepared(get,request),true),prefetchAuthority,prepare,read,readAuthority,capabilityHints,commandAvailable,commandAccess,commandAccessDetail,commandConfigured,readWithAuthoritySnapshot,resume,context,authorizeUpload,authorizePrepared};
}

// Safe feature-discovery metadata only. No private section is read here, no
// permission is granted, and every section/command retains its own authorizer.
function f4AdministrativeNavigationHints_({get,identity,now,board,probe}){
 let director=false,validUntil=Math.min(identity.expiresAt,now+60000);
 try{const actor=f4MemberAuthz_().identify(get,identity.uid,now);director=actor.derived.currentDirectors.length>0;
  validUntil=Math.min(validUntil,f4Core_().ms(actor.derived.state.validUntil),...Object.values(actor.actor.d).filter(v=>v.startDate&&/^m1-member(Functions|Governance)/.test(v.schemaVersion)).flatMap(v=>{const i=actor.actor.M.interval(v.startDate,v.endDateReal||v.endDatePlanned||v.endDate);return [i.a,i.z].filter(t=>t>now);}));
 }catch{}
 const routes={'admin-atividades':board,'admin-justificativas':board,'admin-eixos-tematicos':board,'diretoria-competencias':board&&director,'perfis-permissoes':board&&director,'admin-apresentacoes':false};
 try{probe(['presentationCapacityHeads/registry'],'PRESENTATION_BOARD_READ','PRESENTATIONS_PLAN');routes['admin-apresentacoes']=true;}catch{}
 const control=get('institutionalDirectoryControl/current');
 for(const section of ['identity','parameters','norms','governance']){
  routes['institutional-'+section]=false;
  if(control?.schemaVersion!=='institutional-directory-control-v1'||control.enabled!==true)continue;
  try{const auth=f4InstitutionalPolicies_(get,identity,now,control.policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/'+section);routes['institutional-'+section]=auth.mask.includes('summary');validUntil=Math.min(validUntil,auth.validUntil);}catch{}
 }
 const edControl=get('editorialControl/current');
 const edLive=edControl?.schemaVersion==='editorial-control-v1'&&edControl.enabled===true&&f4ServiceAvailability_().live(edControl,now);
 if(edLive&&edControl.actorUids?.includes(identity.uid)){
  routes['admin-conteudo-publico']=false;
  for(const resPath of ['canonicalEditorial/pages','canonicalEditorial/timeline']){
   try{const auth=f4InstitutionalPolicies_(get,identity,now,edControl.policyIds,'PUBLIC_CONTENT_MANAGE',resPath);if(auth.mask.includes(resPath==='canonicalEditorial/timeline'?'timeline':'pages')){routes['admin-conteudo-publico']=true;validUntil=Math.min(validUntil,auth.validUntil);}}catch{}
  }
 }
 if(!routes['admin-conteudo-publico']&&edLive&&edControl.delegatedGrantsEnabled===true&&typeof f4EditorialCommands_==='function'){
  const dg=f4EditorialCommands_().delegatedRouteAccess(get,identity,now);
  if(dg?.allowed===true){routes['admin-conteudo-publico']=true;validUntil=Math.min(validUntil,dg.validUntil);}
 }
 if(typeof f4PrivacyGovernance_==='function'){
  routes['institutional-privacy']=f4PrivacyGovernance_().canAccessAdmin(get,identity,now,null).allowed;
 }
 routes['admin-comunicacoes']=false;
 if(typeof f4Communications_==='function'){
  try{
   const commAccess=f4Communications_().routeAccess(get,identity,now);
   if(commAccess?.allowed===true){routes['admin-comunicacoes']=true;validUntil=Math.min(validUntil,commAccess.validUntil);}
  }catch{}
 }
 return {schemaVersion:'admin-navigation-hints-v1',director,validUntil,routes};
}



// Group source fetches inside this exact transaction; authorization still derives
// and validates every source, and the next transaction starts with fresh reads.
function f4ActivitiesPrefetchCommand_(tx,uid,key){
 const C=f4Core_(),N=C.need,M=f4ActivitiesModel_();N(C.id(uid),'AUTH_BINDING_INVALID');
 const batch=paths=>{const list=[...new Set(paths.filter(p=>typeof p==='string'&&p))];N(list.length<=720,'SCOPE_TOO_LARGE');for(let i=0;i<list.length;i+=180)tx.getAll(list.slice(i,i+180));};
 const get=p=>tx.get(p).data();
 const basePaths=['memberAuthorityControl/MEMBERS','portalReaderControl/current','portalReaderResourceFences/activities',...(uid==='CORE_SYSTEM'?[]:['coreDevAdmins/'+uid,'memberAuthBindings/'+uid,'portalUsers/'+uid]),...(key?.operationId?['memberAdmissionCounters/'+(f4ActivitiesAdmissionLimits_(uid)?.counterId||uid)]:[]),...(key?.operationId?['commandRequests','commandProvenance','commandLedger','commandReceipts','commandTombstones','commandLeases','memberAudit','commandProjectionInvalidations'].map(c=>c+'/'+key.operationId):[])];
 batch(basePaths);
 const b=uid==='CORE_SYSTEM'?null:get('memberAuthBindings/'+uid);if(b?.idPessoa){
  batch(['memberAggregateHeads/'+b.idPessoa,'memberCurrentStates/'+b.idPessoa,'memberAuthzSubjects/'+b.idPessoa]);
  const h=get('memberAggregateHeads/'+b.idPessoa);if(Array.isArray(h?.paths)){
   batch(h.paths);const functions=h.paths.filter(p=>p.startsWith('memberFunctions/')).map(get).filter(Boolean);
   batch(functions.flatMap(f=>['memberBoardHeads/'+f.idDiretoria,'memberRoleCatalog/'+f.idCargo,'memberGovernanceTerms/'+f.idTermo]));
   const boardPaths=functions.flatMap(f=>get('memberBoardHeads/'+f.idDiretoria)?.paths||[]);batch(boardPaths);
   batch(boardPaths.filter(p=>p.startsWith('memberGovernanceBoardTerms/')).map(get).filter(Boolean).map(t=>'memberGovernanceTerms/'+t.idTermo));
  }
 }
 const r=key?.operationId&&get('commandRequests/'+key.operationId),p=key?.operationId&&get('commandProvenance/'+key.operationId);
 const extra=[...(r?.ticketId?['memberAdmissionTickets/'+r.ticketId,'memberAdmissionUses/'+r.ticketId]:[]),...(p?.authRequests||[]).filter(q=>['ROLE','SELF','EXPLICIT'].includes(q.kind)).map(q=>(q.kind==='EXPLICIT'?'memberExplicitGrants/':'memberAuthzPolicies/')+q.sourceId)];
 if(r?.payload?.effectRef?.kind==='outbox'){
  const effPath=M.path(r.payload.effectRef);extra.push(effPath);
  if(r.payload.evidenceRef?.kind)extra.push(M.path(r.payload.evidenceRef));
  if(r.payload.reconciliationEvidenceRef?.kind)extra.push(M.path(r.payload.reconciliationEvidenceRef));
  if(r.payload.attemptId)extra.push(effPath+'/attempts/'+r.payload.attemptId);
 }
 if(r?.target?.authorization?.ruleRef)extra.push(M.path(r.target.authorization.ruleRef));
 batch(extra);
 if(r?.payload?.effectRef?.kind==='outbox'){const out=get(M.path(r.payload.effectRef));if(out?.policyRef)batch([M.path(out.policyRef)]);}
}

// These four workflows consume frozen activity/call criteria and the current
// cycle root. Fencing those roots preserves CAS without traversing unrelated
// planning, calendar, model catalogs or sealed migration evidence. Explicit
// payload references and unknown kinds retain the ordinary dependency walk.
function f4JustificationWorkflowDependencies_(command,kind,d){
 if(!['ATTENDANCE_JUSTIFICATION_REQUEST','ATTENDANCE_JUSTIFICATION_DECIDE','ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN','ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE'].includes(command))return null;
 const selected={
  activity:['cycleRef'],
  attendanceCollection:['activityRef','exceptionalWindowRefs'],
  attendance:['activityRef','personRef','membershipRef','pendingJustificationRef'],
  justification:['activityRef','attendanceRef','personRef'],
  exceptionalWindow:['activityRefs','personRefs'],
  cycle:[]
 }[kind];
 return selected?selected.map(key=>d[key]).filter(Boolean):null;
}

// A title submission fences its live workflow, not every linked participant,
// historic capacity assessment, material policy or frequency-planning evidence.
// The normal handler still reads/validates authority, deadlines and revisions.
function f4ThemeSubmissionDependencies_(command,kind,d){
 if(command.startsWith('THEME_EXTRAORDINARY_')||command.startsWith('THEME_REGULARIZE')){if(kind==='cycle')return [d.currentConfigRef,d.scheduledConfigRef,f4ActivitiesModel_().ref('capacity',d.id)].filter(Boolean);if(kind==='config')return [d.parameters?.axisRefs,d.parameters?.clockPolicyRef,d.parameters?.preAgendaPolicyRef,d.parameters?.ordinaryMaterialRequirementRef].filter(Boolean);if(command==='THEME_REGULARIZE_ADMIN'){
   if(kind==='presentation')return [d.unitRef,d.cycleRef?.kind==='cycle'?d.cycleRef:null,d.activityRef?.resolution==='RESOLVED'?d.activityRef.ref:null,d.realizationRef,d.materialRequirementRef,d.photoPolicyRef,d.photo?.policyRef,d.photo?.artifactRef,d.documentaryMaterial?.artifactRef,d.lastThemeRegularizationRef].filter(Boolean);
   if(kind==='activity')return [d.cycleRef,d.realizationRef].filter(Boolean);
   if(kind==='policy')return [d.uploadPolicyRef,d.photoPolicyRef].filter(Boolean);
   if(kind==='requirement')return [d.uploadPolicyRef].filter(Boolean);
   if(kind==='outbox')return [d.artifactRef,d.policyRef].filter(Boolean);
   if(kind==='artifact')return [];
  }
  const fields={unit:['cycleRef','assignmentRef','presentationRef','thematicRequestRef','quotaOccupancyRef','obligationRef','preAgendaBasisRef','documentaryTheme'],cycle:['currentConfigRef','scheduledConfigRef'],config:['parameters'],assignment:['unitRef','cycleRef','sessionRef'],session:command==='THEME_REGULARIZE_ADMIN'?['cycleRef','activityRef']:['cycleRef'],presentation:['unitRef','cycleRef','realizationRef'],thematic:['principalAxisRef','candidate','analysisClock'],quota:['axisRef'],capacity:[],bucket:[],realization:[],activityRealization:[],flow:['policyRef'],policy:[],obligation:[],evidence:[]}[kind];return fields?fields.map(k=>d[k]).filter(Boolean):null;}
 if(!['THEME_SUBMIT','THEME_COMPLEMENT','THEME_VALIDATE'].includes(command))return null;
 const review=command==='THEME_VALIDATE';
 const M=f4ActivitiesModel_();
 if(kind==='cycle')return [d.currentConfigRef,d.scheduledConfigRef,M.ref('capacity',d.id)].filter(r=>r?.kind&&r.kind!=='NONE');
 if(kind==='config')return [d.parameters?.axisRefs,d.parameters?.clockPolicyRef,d.parameters?.preAgendaPolicyRef,...(review?[d.parameters?.ordinaryMaterialRequirementRef]:[])].filter(Boolean);
 if(kind==='thematic')return [d.unitRef,d.cycleRef,d.principalAxisRef,d.secondaryAxisRef,d.candidate?.principalAxisRef,d.candidate?.secondaryAxisRef,d.analysisClock?.policyRef,d.correctionCaseRef].filter(Boolean);
 // Review can materialize a presentation and move quota between axes. Fence
 // those operational roots, never historical validations, other session slots
 // or the cycle's assessments. Immutable policy bodies remain validated by the
 // handler (including manifest digest and basis revisions).
 if(review&&kind==='policy')return [d.uploadPolicyRef,...(d.basisRevisionVector||[]).map(v=>v.ref)].filter(Boolean);
 const fields={unit:['personRef','cycleRef','obligationRef','preAgendaBasisRef','assignmentRef','thematicRequestRef','quotaOccupancyRef',...(review?['presentationRef']:[])],assignment:['unitRef','cycleRef','sessionRef'],session:['cycleRef','activityRef'],activity:['cycleRef'],flow:['cycleRef','personRef','unitRef','activityRef','policyRef','requestRef'],capacity:[],policy:[],obligation:[],...(review?{presentation:[],quota:['unitRef','cycleRef','axisRef'],bucket:['queueManifestRef','priorityResolutionRef']}: {})}[kind];
 return fields?fields.map(k=>d[k]).filter(Boolean):null;
}

// Activity lifecycle commands fence only the documents their handlers actually
// read, preventing multi-activity or multi-axis fan-out on large cycles.
function f4ActivityLifecycleDependencies_(cmd,ref,d,input,get,M){
 if(!['ACTIVITY_REALIZE','ACTIVITY_PUBLICATION_SET','ACTIVITY_SAVE','ACTIVITY_RECTIFICATION_PROPOSE','ACTIVITY_RECTIFICATION_DECIDE','ACTIVITY_RECTIFICATION_REVOKE'].includes(cmd))return null;
 const kind=ref.kind,p=input.payload||{};
 if(cmd==='ACTIVITY_REALIZE'){
  if(kind==='activity')return [d.cycleRef,d.realizationRef,...(p.finalizeAttendance===true?[M.ref('attendanceCollection',d.id)]:[])].filter(Boolean);
  if(kind==='attendanceCollection')return p.finalizeAttendance===true?[d.policyRef,d.frequencyBasis?.periodRef,d.rosterSourceRef].filter(Boolean):[];
  if(kind==='attendancePolicy')return [d.frequencyBasis?.periodRef].filter(Boolean);
  return [];
 }
 if(cmd==='ACTIVITY_PUBLICATION_SET'){
  const cancelOrReopen=['CANCEL','REOPEN'].includes(p.action);
  if(kind==='activity')return [d.cycleRef,d.realizationRef,...(cancelOrReopen&&d.presentationSessionRef?[d.presentationSessionRef]:[])].filter(Boolean);
  if(kind==='cycle')return cancelOrReopen?[d.currentConfigRef,d.scheduledConfigRef&&d.scheduledConfigRef.kind!=='NONE'?d.scheduledConfigRef:null].filter(Boolean):[];
  return [];
 }
 const calendarEdit=['ACTIVITY_SAVE','ACTIVITY_RECTIFICATION_DECIDE'].includes(cmd);
 if(kind==='activity'){
  const out=[d.cycleRef,d.typeRef,d.realizationRef,d.administrativeReview?.cycleRef,M.ref('attendanceCollection',d.id),...(calendarEdit&&d.presentationSessionRef?[d.presentationSessionRef]:[])];
  if(calendarEdit&&d.presentationSessionRef){
   const s=get(M.path(d.presentationSessionRef));
   for(const sl of (s?.slots||[]).slice(0,4)){
    const u=sl?.unitRef&&get(M.path(sl.unitRef));
    for(const ur of [sl?.unitRef,u?.assignmentRef,u?.presentationRef])if(ur?.kind&&ur.id)out.push(ur);
   }
  }
  return out.filter(r=>r?.kind&&r.id);
 }
 if(kind==='rectification'){
  const act=d.activityRef?.id&&get(M.path(d.activityRef));
  const nextTypeRef=cmd==='ACTIVITY_RECTIFICATION_DECIDE'&&d.proposedChanges?.idConfigModelo?M.ref('activityType',d.proposedChanges.idConfigModelo):null;
  return [d.activityRef,d.cycleRef,act?.typeRef,nextTypeRef,act?.presentationSessionRef,act?.realizationRef,act&&M.ref('attendanceCollection',act.id)].filter(r=>r?.kind&&r.id);
 }
 if(kind==='activityType')return [d.attendancePolicyRef].filter(Boolean);
 if(kind==='attendanceCollection')return [d.policyRef,d.frequencyBasis?.periodRef].filter(Boolean);
 if(kind==='attendancePolicy')return [d.frequencyBasis?.periodRef,d.proofUploadPolicyRef].filter(Boolean);
 if(kind==='cycle'){
  if(!calendarEdit)return [];
  const cfgRefs=[d.currentConfigRef,d.scheduledConfigRef&&d.scheduledConfigRef.kind!=='NONE'?d.scheduledConfigRef:null].filter(Boolean);
  if(!cfgRefs.length)return [];
  const needsCfg=!!(p.calendarAssessmentRef||p.sessionRef);
  if(needsCfg)return cfgRefs;
  const act=p.activityRef?.kind==='activity'?get(M.path(p.activityRef)):null;
  return act?.presentationSessionRef?cfgRefs:[];
 }
 return [];
}

// Material and photo operations fence their presentation, requirement, policy,
// submission, review and outbox artifacts without traversing unrelated cycle docs.
function f4MaterialAndPhotoDependencies_(cmd,kind,d){
 if(!['ARTIFACT_UPLOAD_REQUEST','MATERIAL_SUBMIT','MATERIAL_CORRECTION_SUBMIT','MATERIAL_REVIEW','MATERIAL_RECEIVE','MATERIAL_FINAL_EVALUATE','MATERIAL_EXCEPTION','MATERIAL_CORRECTION_REQUEST','PHOTO_UPLOAD_REQUEST','PHOTO_SUBMIT','PHOTO_REVIEW'].includes(cmd))return null;
 if(kind==='presentation')return [d.unitRef,d.cycleRef?.kind==='cycle'?d.cycleRef:null,d.activityRef?.resolution==='RESOLVED'?d.activityRef.ref:null,d.materialRequirementRef,d.realizationRef,d.photoPolicyRef,d.photo?.policyRef,d.photo?.artifactRef,d.photo?.effectRef].filter(Boolean);
 if(kind==='activity')return [d.cycleRef].filter(Boolean);
 if(kind==='unit')return [d.cycleRef,d.presentationRef,d.assignmentRef].filter(Boolean);
 if(kind==='requirement')return [d.presentationRef,d.cycleRef,d.uploadPolicyRef,d.currentSubmissionRef,d.currentReviewRef,d.currentRegularizationRef,d.currentCorrectionRequestRef,...(d.receiptRefs||[])].filter(Boolean);
 if(kind==='submission')return [d.presentationRef,d.requirementRef,d.correctionOpportunityRef,...(d.artifactRefs||[])].filter(Boolean);
 if(kind==='review')return [d.presentationRef,d.submissionRef].filter(Boolean);
 if(kind==='opportunity')return [d.presentationRef,d.requirementRef,d.correctionRequestRef].filter(Boolean);
 if(kind==='correctionRequest')return [d.presentationRef,d.opportunityRef].filter(Boolean);
 if(kind==='outbox')return [d.artifactRef,d.policyRef,d.targetRef].filter(Boolean);
 if(kind==='policy')return [d.uploadPolicyRef,d.photoPolicyRef,...(Array.isArray(d.items)?d.items.map(i=>i?.ref):[])].filter(Boolean);
 if(kind==='cycle')return [d.currentConfigRef,d.scheduledConfigRef&&d.scheduledConfigRef.kind!=='NONE'?d.scheduledConfigRef:null].filter(Boolean);
 if(kind==='config')return [d.parameters?.ordinaryMaterialRequirementRef].filter(Boolean);
 if(kind==='artifact')return [d.evidenceRef].filter(Boolean);
 return [];
}

function f4CalendarConfigurationPredecessorRef_(d){
 const limited=d?.approvalScope==='OPERATIONAL_AXIS_CATALOG_AND_CLOSED_FEATURES';
 return !limited&&d?.predecessorRef?.kind==='config'&&d?.parameters?.parameterEvidence?.schemaVersion!=='cycle-parameters-v1'?d.predecessorRef:null;
}

function f4ValidDependencyRefs_(list){
 return (list||[]).filter(r=>r&&typeof r==='object'&&r.kind&&r.kind!=='NONE'&&r.id);
}

// Calendar reorganization commands fence moved units, affected session slots,
// destination activities, cycle config/capacity and proposal basis vectors without
// traversing unrelated material/photo/academic graphs or thematic quota buckets.
function f4CalendarReorganizationDependencies_(cmd,ref,d,input,get,M){
 if(!['CALENDAR_CHANGE_PROPOSE','CALENDAR_CHANGE_CONFIRM'].includes(cmd))return null;
 const p=input.payload||{};
 const flow=cmd==='CALENDAR_CHANGE_CONFIRM'&&p.flowCaseRef?.kind==='flow'?get(M.path(p.flowCaseRef)):null;
 const moves=cmd==='CALENDAR_CHANGE_PROPOSE'?(Array.isArray(p.moves)?p.moves:[]):(Array.isArray(flow?.moves)?flow.moves:[]);
 const movingUnitIds=new Set(moves.map(m=>m?.unitRef?.id).filter(Boolean));
 const destSessionIds=new Set(moves.map(m=>(m?.sessionRef||m?.toSessionRef)?.id).filter(Boolean));
 const kind=ref.kind;
 if(kind==='cycle')return f4ValidDependencyRefs_([d.currentConfigRef,d.scheduledConfigRef,M.ref('capacity',ref.id)]);
 if(kind==='config'){
  const needsMaterialTemplate=cmd==='CALENDAR_CHANGE_CONFIRM'&&[...movingUnitIds].some(uid=>{
   const u=get(M.path(M.ref('unit',uid)));
   if(!u||u.presentationRef||!u.thematicRequestRef)return false;
   return get(M.path(u.thematicRequestRef))?.workflowState==='APPROVED';
  });
  return f4ValidDependencyRefs_([f4CalendarConfigurationPredecessorRef_(d),needsMaterialTemplate?d.parameters?.ordinaryMaterialRequirementRef:null]);
 }
 if(kind==='flow'){
  if(d.kind==='CALENDAR_CHANGE'||(!d.kind&&Array.isArray(d.moves)))return f4ValidDependencyRefs_([d.cycleRef,d.configRef,...(d.moves||[]).flatMap(m=>[m?.unitRef,m?.sessionRef||m?.toSessionRef,m?.fromSessionRef]),...(d.unitRefs||[]),...(d.basisRevisionVector||[]).map(b=>b?.ref)]);
  if(d.kind==='HISTORICAL_PREAGENDA')return f4ValidDependencyRefs_([d.cycleRef,d.policyRef,d.activityRef]);
  return [];
 }
 if(kind==='assessment')return f4ValidDependencyRefs_([d.cycleRef,d.configRef,...(d.basisRevisionVector||[]).map(b=>b?.ref)]);
 if(kind==='unit'){
  if(!movingUnitIds.has(ref.id))return f4ValidDependencyRefs_([d.cycleRef]);
  return f4ValidDependencyRefs_([d.cycleRef,d.assignmentRef,d.presentationRef,d.dynamicOccupancyRef,...(!d.assignmentRef?[d.obligationRef,d.preAgendaBasisRef]:[]),...(cmd==='CALENDAR_CHANGE_CONFIRM'&&!d.presentationRef&&d.thematicRequestRef?[d.thematicRequestRef]:[])]);
 }
 if(kind==='assignment')return f4ValidDependencyRefs_([d.cycleRef,d.unitRef,d.sessionRef]);
 if(kind==='session')return f4ValidDependencyRefs_([d.cycleRef,destSessionIds.has(ref.id)?d.activityRef:null,...(d.slots||[]).map(sl=>sl?.unitRef),d.exclusiveUnitRef]);
 if(kind==='policy')return f4ValidDependencyRefs_([d.uploadPolicyRef,...(d.basisRevisionVector||[]).map(b=>b?.ref)]);
 if(['presentation','dynamic','obligation','thematic','activity','capacity','claim'].includes(kind))return [];
 return null;
}

// Publication approval fences only the operational check basis, publication
// policy, target presentations (at most 2) and their direct unit/assignment/
// session/thematic/axis/final-confirmation chain without traversing full cycle graphs.
function f4PublicationApproveDependencies_(cmd,ref,d,input){
 if(cmd!=='PUBLICATION_APPROVE')return null;
 const p=input.payload||{},kind=ref.kind;
 if(kind==='flow'||(kind==='policy'&&ref.id===p.operationalCheckRef?.id)){
  if(kind==='policy'||d.kind==='OPERATIONAL_CHECK'||ref.id===p.operationalCheckRef?.id)return f4ValidDependencyRefs_([d.cycleRef,d.presentationRef,...(d.presentationRefs||[]),...(d.basisRevisionVector||[]).map(v=>v?.ref)]);
  return [];
 }
 if(kind==='policy')return [];
 if(kind==='cycle')return f4ValidDependencyRefs_([d.currentConfigRef,d.scheduledConfigRef]);
 if(kind==='config')return f4ValidDependencyRefs_([f4CalendarConfigurationPredecessorRef_(d),d.parameters?.publicationPolicyRef]);
 if(kind==='presentation')return f4ValidDependencyRefs_([d.cycleRef,d.unitRef,d.finalConfirmationRef]);
 if(kind==='unit')return f4ValidDependencyRefs_([d.cycleRef,d.assignmentRef,d.thematicRequestRef,d.dynamicOccupancyRef]);
 if(kind==='assignment')return f4ValidDependencyRefs_([d.cycleRef,d.sessionRef]);
 if(kind==='thematic')return f4ValidDependencyRefs_([d.cycleRef,d.principalAxisRef]);
 if(kind==='session')return f4ValidDependencyRefs_([d.cycleRef]);
 if(['publication','dynamic','activity','axis','capacity'].includes(kind))return [];
 return null;
}

// Joint proposal, consent, composition confirmation and compatibility decisions
// fence shared sessions, pair units, assignments, thematic heads and criteria
// without traversing unrelated material/photo/academic graphs or quota buckets.
function f4JointAndCompatibilityDependencies_(cmd,ref,d,input,get,M){
 if(!['COMPATIBILITY_DECIDE','JOINT_PROPOSE','COMPOSITION_CONFIRM','JOINT_CONSENT'].includes(cmd))return null;
 const p=input.payload||{},kind=ref.kind;
 if(cmd==='JOINT_CONSENT'){
  if(kind==='flow')return f4ValidDependencyRefs_([d.cycleRef,...(d.unitRefs||[])]);
  if(kind==='unit')return f4ValidDependencyRefs_([d.cycleRef]);
  if(['cycle','capacity'].includes(kind))return [];
  return null;
 }
 if(cmd==='JOINT_PROPOSE'){
  if(kind==='cycle')return f4ValidDependencyRefs_([d.currentConfigRef,d.scheduledConfigRef,M.ref('capacity',ref.id)]);
  if(kind==='config')return f4ValidDependencyRefs_([f4CalendarConfigurationPredecessorRef_(d),d.parameters?.planningMode==='RECOGNIZED_PREAGENDA'?d.parameters.preAgendaPolicyRef:null]);
  if(kind==='session')return f4ValidDependencyRefs_([d.cycleRef,d.exclusiveUnitRef]);
  if(kind==='unit')return f4ValidDependencyRefs_([d.cycleRef,d.obligationRef,d.preAgendaBasisRef]);
  if(kind==='flow')return d.kind==='HISTORICAL_PREAGENDA'?f4ValidDependencyRefs_([d.cycleRef,d.policyRef,d.activityRef]):[];
  if(kind==='assessment')return f4ValidDependencyRefs_([d.cycleRef,d.configRef,...(d.basisRevisionVector||[]).map(b=>b?.ref)]);
  if(['obligation','policy','activity','capacity'].includes(kind))return [];
  return null;
 }
 if(cmd==='COMPATIBILITY_DECIDE'){
  if(kind==='session')return f4ValidDependencyRefs_([d.cycleRef,d.compatibilityRef,...(d.slots||[]).flatMap(sl=>[sl?.unitRef,sl?.assignmentRef])]);
  if(kind==='cycle')return f4ValidDependencyRefs_([d.currentConfigRef,d.scheduledConfigRef,d.policyVersionRef,M.ref('capacity',ref.id)]);
  if(kind==='config')return f4ValidDependencyRefs_([d.parameters?.compatibilityGuideRef,f4CalendarConfigurationPredecessorRef_(d)]);
  if(kind==='unit')return f4ValidDependencyRefs_([d.cycleRef,d.assignmentRef,d.thematicRequestRef,d.currentCompatibilityRequestRef]);
  if(kind==='assignment')return f4ValidDependencyRefs_([d.cycleRef,d.unitRef,d.sessionRef]);
  if(['thematic','flow','compatibility','policy','capacity'].includes(kind))return [];
  return null;
 }
 if(cmd==='COMPOSITION_CONFIRM'){
  if(kind==='flow')return f4ValidDependencyRefs_([d.cycleRef,d.sessionRef,...(d.unitRefs||[])]);
  if(kind==='assessment'||kind==='policy'){
   const isMovesManifest=ref.id===p.sealedChangeManifestRef?.id||ref.id===p.sealedScopeManifestRef?.id||d.kind==='PORTAL_JOINT_MOVES';
   return f4ValidDependencyRefs_([d.cycleRef,d.configRef,isMovesManifest?d.flowCaseRef:null,...(isMovesManifest?(d.items||[]).flatMap(i=>[i?.unitRef,i?.destinationSessionRef]):[]),...(d.basisRevisionVector||[]).map(b=>b?.ref)]);
  }
  if(kind==='cycle')return f4ValidDependencyRefs_([d.currentConfigRef,d.scheduledConfigRef,M.ref('capacity',ref.id)]);
  if(kind==='config')return f4ValidDependencyRefs_([f4CalendarConfigurationPredecessorRef_(d)]);
  if(kind==='unit')return f4ValidDependencyRefs_([d.cycleRef,d.assignmentRef,d.presentationRef,d.dynamicOccupancyRef]);
  if(kind==='assignment')return f4ValidDependencyRefs_([d.cycleRef,d.unitRef,d.sessionRef]);
  if(kind==='session')return f4ValidDependencyRefs_([d.cycleRef,d.exclusiveUnitRef]);
  if(['presentation','dynamic','capacity'].includes(kind))return [];
  return null;
 }
 return null;
}

// Publication approval fences only the operational check basis, publication
// policy, target presentations (at most 2) and their direct unit/assignment/
// session/thematic/axis/final-confirmation chain without traversing full cycle graphs.
function f4PublicationApproveDependencies_(cmd,ref,d,input){
 if(cmd!=='PUBLICATION_APPROVE')return null;
 const p=input.payload||{},kind=ref.kind;
 if(kind==='flow'||(kind==='policy'&&ref.id===p.operationalCheckRef?.id)){
  if(kind==='policy'||d.kind==='OPERATIONAL_CHECK'||ref.id===p.operationalCheckRef?.id)return f4ValidDependencyRefs_([d.cycleRef,d.presentationRef,...(d.presentationRefs||[]),...(d.basisRevisionVector||[]).map(v=>v?.ref)]);
  return [];
 }
 if(kind==='policy')return [];
 if(kind==='cycle')return f4ValidDependencyRefs_([d.currentConfigRef,d.scheduledConfigRef]);
 if(kind==='config')return f4ValidDependencyRefs_([f4CalendarConfigurationPredecessorRef_(d),d.parameters?.publicationPolicyRef]);
 if(kind==='presentation')return f4ValidDependencyRefs_([d.cycleRef,d.unitRef,d.finalConfirmationRef]);
 if(kind==='unit')return f4ValidDependencyRefs_([d.cycleRef,d.assignmentRef,d.thematicRequestRef,d.dynamicOccupancyRef]);
 if(kind==='assignment')return f4ValidDependencyRefs_([d.cycleRef,d.sessionRef]);
 if(kind==='thematic')return f4ValidDependencyRefs_([d.cycleRef,d.principalAxisRef]);
 if(kind==='session')return f4ValidDependencyRefs_([d.cycleRef]);
 if(['publication','dynamic','activity','axis','capacity'].includes(kind))return [];
 return null;
}
