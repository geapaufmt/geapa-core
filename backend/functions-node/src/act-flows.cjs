'use strict';
// The canonical catalog is loaded from the versioned Core, never a browser hint.
const {ActivityStore,control,CONTROL}=require('./activity-commands.cjs');
const {encode,decode}=require('./firestore.cjs');
const {createDomain}=require('./domain.cjs');
const {ROOT,EXECUTOR,fail,PROJECT,PRODUCTION}=require('./environment.cjs');
const {isActiveSelfMember}=require('./self-member-actor.cjs');
const bootDomain=createDomain(()=>{throw Error('UNEXPECTED_IO');});
const catalog=JSON.parse(bootDomain.run('()=>f4ActFlowExecutor_().commands'));
const selfFlowCommands=new Set(JSON.parse(bootDomain.run('()=>f4ActFlowExecutor_().selfCommands')));
const extensions=JSON.parse(bootDomain.run('()=>f4ActRemainingConsumers_().commands'));
const types=catalog.map(c=>'ACT.'+c);
class FlowStore extends ActivityStore{
 constructor(...args){super(...args);this.allowSelfMember=true;}
 guard(){const c=super.guard();if(this.routeId){const r=this.hostRead('commandExecutorRoutes/'+this.routeId);if(r){this.hostRead('actFlowExecutorScopes/'+r.scopeId);const actorOk=r.actorUids?.includes(this.identity.uid)||(r.selfMembersEnabled===true&&selfFlowCommands.has(r.commandType)&&isActiveSelfMember(p=>this.hostRead(p),this.identity.uid,Date.now()));if(this.preparation&&(r.state!=='ACTIVE'||r.executor!==EXECUTOR||!actorOk||!require('./execution-window.cjs').windowLive(r,Date.now())))fail('ACCESS_REVOKED');}}return c;}
 io(raw){
  const input=JSON.parse(raw);
  if(input.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:catalog,policyIds:this.control.policyIds,admissionsPerHour:20,jobs:[],activityAgendaDirect:false}});
  // A mixed DEV database must not add real people to synthetic attendance.
  // Only this protected executor scope selects the finite fixture population;
  // canonical membership derivation and eligibility remain unchanged.
  if(input.kind==='query'&&input.plan?.collection==='memberAggregateHeads'&&this.routeId){
   const r=this.hostRead('commandExecutorRoutes/'+this.routeId),scope=r&&this.hostRead('actFlowExecutorScopes/'+r.scopeId);
   if(this.active.missing.size)return '[]';
   if(scope?.fixturePersonIds){
    const ids=scope.fixturePersonIds,p=input.plan;
    if(scope.projectId!=='geapa-convergencia-dev'||scope.synthetic!==true||!Array.isArray(ids)||!ids.length||ids.length>30||new Set(ids).size!==ids.length||ids.some(x=>!/^PES-99[0-9]{4}$/.test(x))||p.filters?.length!==0||p.limit!==20||JSON.stringify(p.order)!==JSON.stringify([{field:'__name__',direction:'ASCENDING'}]))fail('PILOT_POPULATION_DENIED');
    const prefix='projects/geapa-convergencia-dev/databases/(default)/documents/memberAggregateHeads/',cursor=p.cursor?.[0]?.referenceValue;
    if(p.cursor&&(!Array.isArray(p.cursor)||p.cursor.length!==1||!cursor?.startsWith(prefix)||!ids.includes(cursor.slice(prefix.length))))fail('PILOT_POPULATION_DENIED');
    const selected=[...ids].sort().filter(id=>!cursor||id>cursor.slice(prefix.length)).slice(0,p.limit),rows=[];
    for(const id of selected){const path='memberAggregateHeads/'+id,head=this.hostRead(path),person=this.hostRead('memberIdentities/'+id);if(this.active.missing.size)continue;
     if(head?.id!==id||head.kind!=='PERSON'||person?.idPessoa!==id||person.origin!=='SYNTHETIC_M1'||!head.paths?.includes('memberIdentities/'+id))fail('PILOT_POPULATION_DENIED');rows.push({path,data:encode(head)});}
    return JSON.stringify(rows);
   }
  }
  if(input.kind==='query'&&['memberFunctions','memberGovernanceBoards'].includes(input.plan?.collection)&&['ACT_FLOW_AXIS_CONTENT_SAVE','ACT_FLOW_AXIS_CONTENT_PUBLISH','ACT_FLOW_AXIS_CONTENT_VOTE','ACT_FLOW_ACTIVITY_SAVE','ACT_FLOW_ACTIVITY_RECTIFICATION_PROPOSE','ACT_FLOW_ACTIVITY_RECTIFICATION_DECIDE','ACT_FLOW_ACTIVITY_RECTIFICATION_REVOKE'].includes(this.routeId)){
   const prior=this.specializedReaders;this.specializedReaders=true;
   try{return super.io(raw);}finally{this.specializedReaders=prior;}
  }
  return super.io(raw);
 }
 validateWrites(s){
  const route=this.hostRead('commandExecutorRoutes/'+this.routeId),scopePath='actFlowExecutorScopes/'+route?.scopeId,scope=route&&this.hostRead(scopePath);
  if(s.missing.size)return;
  if(scope?.synthetic!==!PRODUCTION||scope.projectId!==PROJECT)fail('PILOT_RESOURCE_DENIED');
  const technical=['memberAdmissionTickets','memberAdmissionCounters','memberAdmissionUses','commandProvenance','commandRequests','commandReceipts','commandLedger','commandTombstones','commandLeases','commandReconciliation','memberAudit','commandProjectionInvalidations','commandExecutorOwners','commandExecutorRoutes'];
  const roots=new Set(scope.resourcePaths),added=[];
  // Optional cycle boundary is protected config. No browser-provided cycle or
  // person can extend it. New canonical outputs resolve through this atomic
  // write set; existing facts must qualify before AND after the mutation.
  const boundary=scope.operational,domain=boundary&&(this.boundaryDomain||(this.boundaryDomain=createDomain(()=>{throw Error('UNEXPECTED_IO');}))); 
  const allowed=(path,writes=false,readOnly=false)=>{
   const overlay=writes?new Map(s.writes.map(w=>[w.path,decode(w.data)])):new Map(),docs={};
   // Domain runs synchronously; collect only concrete dependency reads. Missing
   // reads participate in Store discovery and transaction CAS as usual.
   for(let round=0;round<96;round++){
    const out=JSON.parse(domain.run(x=>{const missing=[];const get=p=>{if(!(p in x.docs)){missing.push(p);return null;}return x.docs[p];};const ok=f4ActCycleBoundary_().contains(get,x.path,x.boundary,x.readOnly)||x.routeId==='ACT_FLOW_THEME_REGULARIZE_ADMIN'&&f4ActCycleBoundary_().containsHistoricalPresentation(get,x.path,x.boundary);return {ok,missing};},{docs,path,boundary,readOnly,routeId:this.routeId}));
    if(!out.missing.length)return out.ok;
    for(const p of out.missing)docs[p]=overlay.has(p)?overlay.get(p):this.hostRead(p)||null;
   }return false;
  };
  for(const w of s.writes){
   const [col,id]=w.path.split('/'),root=col+'/'+id,d=decode(w.data),v=d.snapshot||d;
   if(w.mode==='delete')fail('PILOT_WRITE_DENIED');
   if(this.preparation&&!['activityAttendanceRosters','presentationCapacityAssessments','presentationPolicyReferences'].includes(col))fail('PREPARATION_WRITE_DENIED');
   if(scope.fixturePersonIds&&col==='activityAttendance'&&!scope.fixturePersonIds.includes(v.personRef?.id)){
    // An explicitly scoped, existing file-test fact may receive a SELF request.
    // This never expands the server-resolved roster or changes attendance.
    const list=scope.fixtureAttachmentAttendancePaths,old=this.hostRead(root),activity=old?.activityRef&&this.hostRead('canonicalActivities/'+old.activityRef.id);if(s.missing.size)return;
    if(this.routeId!=='ACT_FLOW_ATTENDANCE_JUSTIFICATION_REQUEST'||!Array.isArray(list)||list.length>20||!list.includes(root)||!(roots.has(root)||scope.operational&&allowed(root))||!old||activity?.originRef?.kind!=='DEV_FIXTURE'||activity.recordMode==='HISTORICAL_PARTIAL'||!(roots.has('canonicalActivities/'+old.activityRef.id)||scope.operational&&allowed('canonicalActivities/'+old.activityRef.id)))fail('PILOT_POPULATION_DENIED');
    const attachmentFields=['pendingJustificationRef','lastJustificationRef','revision','updatedAt','operationId','originRef'];
    if(v.revision!==old.revision+1||v.operationId!==this.operationId||v.originRef?.kind!=='CORE_COMMAND'||v.originRef.operationId!==this.operationId||v.pendingJustificationRef?.kind!=='justification'||v.lastJustificationRef?.id!==v.pendingJustificationRef.id)fail('PILOT_POPULATION_DENIED');
    for(const k of new Set([...Object.keys(old),...Object.keys(v)]))if(!attachmentFields.includes(k)&&JSON.stringify(encode(old[k]??null))!==JSON.stringify(encode(v[k]??null)))fail('PILOT_POPULATION_DENIED');
   }
   if(technical.includes(col)){
    if(['commandRequests','commandProvenance','commandReceipts','commandLedger','commandLeases','commandProjectionInvalidations','commandExecutorOwners'].includes(col)&&id!==this.operationId)fail('PILOT_WRITE_DENIED');
    if(col==='commandExecutorRoutes'&&id!==this.routeId)fail('PILOT_WRITE_DENIED');continue;
   }
   if(col==='portalReaderResourceFences')continue;
   if(w.path==='portalReaderControl/current')continue; // monotonic fallback installed by Store
   // Creating a scoped cycle advances the shared registry, not an institutional
   // cycle. Preserve every existing field except the canonical commit envelope
   // and the single monotonic cycle epoch. Never add the registry to a scope.
   if(w.path==='presentationCapacityHeads/registry'){
    const old=this.hostRead(w.path);if(s.missing.size)return;
    const epochField=this.routeId==='ACT_FLOW_ACTIVITY_IMPORT_RECOGNIZE'?'activityEpoch':'cycleRegistryEpoch';const envelope=['revision','updatedAt','operationId','originRef','schemaVersion','recordMode'];
    if(!['ACT_FLOW_ACTIVITY_IMPORT_RECOGNIZE','ACT_FLOW_CYCLE_CREATE','ACT_FLOW_CYCLE_OPEN'].includes(this.routeId)||!old||d.id!=='registry'||d.kind!=='DOMAIN_FENCE'||d[epochField]!==(old[epochField]??(epochField==='activityEpoch'?0:NaN))+1||d.membersEpoch!==old.membersEpoch||d.revision!==old.revision+1||d.operationId!==this.operationId||d.originRef?.kind!=='CORE_COMMAND'||d.originRef.operationId!==this.operationId||d.schemaVersion!=='act-v2-candidate'||d.recordMode!=='NEW_V2')fail('PILOT_WRITE_DENIED');
    for(const k of new Set([...Object.keys(old),...Object.keys(d)]))if(k!==epochField&&!envelope.includes(k)&&JSON.stringify(encode(old[k]??null))!==JSON.stringify(encode(d[k]??null)))fail('PILOT_WRITE_DENIED');
    continue;
   }
   // Shared invalidation marker is not a fixture entity. The canonical handler
   // may only advance it once; it cannot adopt or rewrite institutional facts.
   if(w.path==='activityAttendanceRegistry/current'){
    const old=this.hostRead(w.path);if(s.missing.size)return;
    const keys=['epoch','id','schemaVersion','recordMode','revision','createdAt','updatedAt','operationId','originRef'];
    if(Object.keys(d).some(k=>!keys.includes(k))||d.id!=='current'||d.schemaVersion!=='act-v2-candidate'||d.recordMode!=='NEW_V2'||d.epoch!==(old?.epoch||0)+1||d.revision!==(old?.revision||0)+1||d.operationId!==this.operationId||d.originRef?.kind!=='CORE_COMMAND'||d.originRef.operationId!==this.operationId||old&&JSON.stringify(encode(d.createdAt))!==JSON.stringify(encode(old.createdAt)))fail('PILOT_WRITE_DENIED');
    continue;
   }
   if(['canonicalEditorial','publicPages'].includes(col)){
    const axisRoute=['ACT_FLOW_AXIS_CONTENT_SAVE','ACT_FLOW_AXIS_CONTENT_PUBLISH','ACT_FLOW_AXIS_CONTENT_VOTE'].includes(this.routeId);
    if(!axisRoute||this.preparation||!roots.has('canonicalEditorial/EIXOS_CURRENT')||!this.validPath(w.path))fail('PILOT_WRITE_DENIED');
    if(['ACT_FLOW_AXIS_CONTENT_SAVE','ACT_FLOW_AXIS_CONTENT_VOTE'].includes(this.routeId)&&w.path!=='canonicalEditorial/EIXOS_DRAFT'&&!(this.routeId==='ACT_FLOW_AXIS_CONTENT_SAVE'&&/^canonicalEditorial\/EIXOS_DELIB_[a-f0-9]{32}$/.test(w.path)&&!this.hostRead(w.path)))fail('PILOT_WRITE_DENIED');
    continue;
   }
   if(this.routeId==='ACT_FLOW_AXIS_CONTENT_PUBLISH'&&col==='presentationPolicyReferences'){
    const prior=this.hostRead(w.path);if(s.missing.size)return;
    if(this.preparation||prior||!roots.has('canonicalEditorial/EIXOS_CURRENT')||d.id!==id||d.usage!=='THEMATIC_AXIS'||!/^EIXO_[A-Z0-9_]{1,27}$/.test(d.code)||!(id===d.code||id===d.code+'_V'+d.revision)||d.catalogContentId!=='EIXOS_'+d.revision)fail('PILOT_WRITE_DENIED');
    continue;
   }
   if(col==='presentationMemberViews'&&w.path==='presentationMemberViews/'+id&&w.mode==='set'){
    const prior=this.hostRead(w.path);if(s.missing.size)return;
    const sameBase=!!prior&&[...new Set([...Object.keys(prior),...Object.keys(d)])].every(k=>['state','viewEpoch','rebuildDueAt'].includes(k)||JSON.stringify(encode(prior[k]??null))===JSON.stringify(encode(d[k]??null)));
    const unitOwner=uid=>uid&&this.hostRead('presentationUnitHeads/'+uid)?.personRef?.id;
    const presOwner=pid=>pid&&this.hostRead('canonicalPresentations/'+pid)?.personRef?.id;
    const touched=s.writes.some(ow=>{if(ow.mode!=='set'||ow.path.split('/').length!==2)return false;const [oc]=ow.path.split('/'),od=decode(ow.data);if(['presentationUnitHeads','canonicalPresentations','presentationObligations','presentationMaterialRequirements','presentationCorrectionOpportunities','calendarAssignments','presentationThematicRequests','presentationDynamicOccupancies'].includes(oc))return od?.personRef?.id===id||unitOwner(od?.unitRef?.id)===id||presOwner(od?.presentationRef?.id)===id;if(oc==='presentationSessions'){const oldSess=this.hostRead(ow.path);return [...(od?.slots||[]),...(oldSess?.slots||[])].some(sl=>unitOwner(sl?.unitRef?.id)===id);}if(oc==='canonicalActivities')return roots.has('canonicalActivities/'+od?.id)||Boolean(boundary&&od?.presentationSessionRef?.id&&allowed('canonicalActivities/'+od?.id,true)&&(this.hostRead('presentationSessions/'+od.presentationSessionRef.id)?.slots||[]).some(sl=>unitOwner(sl?.unitRef?.id)===id));return false;});
    if(s.missing.size)return;
    if(!sameBase||d.state!=='INVALIDATED'||d.viewEpoch!==prior.viewEpoch+1||!touched)fail('PILOT_WRITE_DENIED');
    continue;
   }
   if(['ACT_FLOW_ACTIVITY_RECTIFICATION_PROPOSE','ACT_FLOW_ACTIVITY_RECTIFICATION_DECIDE','ACT_FLOW_ACTIVITY_RECTIFICATION_REVOKE'].includes(this.routeId)&&['memberNotifications','memberNotificationIndexes'].includes(col)){
    if(w.mode!=='set')fail('PILOT_WRITE_DENIED');
    if(col==='memberNotifications'&&(!/^[a-f0-9]{32}$/.test(id)||d.schemaVersion!=='member-notification-v1'||d.operationId!==this.operationId||d.revision!==1))fail('PILOT_WRITE_DENIED');
    if(col==='memberNotificationIndexes'&&(!/^[A-Za-z0-9_-]{1,48}$/.test(id)||!['member-notification-index-v1','member-notification-index-v2'].includes(d.schemaVersion)||d.id!==id||d.personId!==id))fail('PILOT_WRITE_DENIED');
    continue;
   }
   if(!this.validPath(w.path)||/^(member|migration)/.test(col))fail('PILOT_WRITE_DENIED');
   const administrativeFile=this.routeId==='ACT_FLOW_THEME_REGULARIZE_ADMIN'&&(
    col==='jobOutbox'&&['MATERIAL','PHOTO'].includes(d.details?.administrativeRegistration?.section)&&d.actor?.uid===this.identity.uid||
    col==='presentationPolicyReferences'&&d.kind==='UPLOAD_ARTIFACT_MANIFEST'&&d.state==='SEALED'&&d.complete===true&&d.effectRef?.kind==='outbox'&&id==='upl_'+d.effectRef.id&&!this.hostRead(root));
   const extension=extensions.includes(this.routeId?.slice(9))||administrativeFile,proofAssociation=col==='jobOutbox'&&this.routeId==='ACT_FLOW_ATTENDANCE_JUSTIFICATION_REQUEST';
   if(['jobOutbox','presentationPolicyReferences','activityTypes','activityPolicies'].includes(col)&&(!(extension||proofAssociation)||process.env.GEAPA_ACT_EXTENSIONS_ENABLED!=='true'&&!this.hostRead('commandExecutorOwners/'+this.operationId)))fail('PILOT_WRITE_DENIED');
   if(col==='jobOutbox'){
    const prior=this.hostRead(root);if(s.missing.size)return;
    if(!['DRIVE_CREATE','FILE_CREATE'].includes(d.effectKind))fail('PILOT_WRITE_DENIED');
    if(!prior){if(proofAssociation||d.status!=='PENDING'||d.createdByOperation!==this.operationId)fail('PILOT_WRITE_DENIED');}
    else{const command=this.routeId.slice(9),mutableFields=['submissionRef','documentaryMaterialSubmitted','photoSubmitted','revision','createdAt','updatedAt','operationId','originRef','schemaVersion','recordMode'];
     if(proofAssociation)mutableFields.push('justificationRef');
     const histMaterial=administrativeFile&&prior.details?.administrativeRegistration?.historicalPresentation===true&&prior.details.administrativeRegistration.section==='MATERIAL';
     if(!(boundary?allowed(root):roots.has(root))||!administrativeFile&&!['MATERIAL_SUBMIT','MATERIAL_CORRECTION_SUBMIT','PHOTO_SUBMIT','ATTENDANCE_JUSTIFICATION_REQUEST'].includes(command)||prior.status!=='CONFIRMED'||d.status!=='CONFIRMED')fail('PILOT_WRITE_DENIED');
     if(proofAssociation){if(prior.justificationRef||d.justificationRef?.kind!=='justification'||prior.details?.purpose!=='ATTENDANCE_PROOF'||d.submissionRef!==prior.submissionRef||d.photoSubmitted!==prior.photoSubmitted)fail('PILOT_WRITE_DENIED');}
     else if((command==='PHOTO_SUBMIT'||administrativeFile&&prior.details?.administrativeRegistration?.section==='PHOTO')?(prior.photoSubmitted||d.photoSubmitted!==true||prior.details?.purpose!=='PRESENTATION_PHOTO'||d.submissionRef!==prior.submissionRef):histMaterial?(prior.documentaryMaterialSubmitted||d.documentaryMaterialSubmitted!==true||d.submissionRef!==prior.submissionRef||d.photoSubmitted!==prior.photoSubmitted):(prior.submissionRef||!d.submissionRef||d.submissionRef.kind!=='submission'||d.photoSubmitted!==prior.photoSubmitted))fail('PILOT_WRITE_DENIED');
     if(d.schemaVersion!=='act-v2-candidate'||d.recordMode!=='NEW_V2'||d.revision!==prior.revision+1||d.operationId!==this.operationId||prior.createdAt&&JSON.stringify(encode(prior.createdAt))!==JSON.stringify(encode(d.createdAt)))fail('PILOT_WRITE_DENIED');
     for(const k of new Set([...Object.keys(prior),...Object.keys(d)]))if(!mutableFields.includes(k)&&JSON.stringify(encode(prior[k]??null))!==JSON.stringify(encode(d[k]??null)))fail('PILOT_WRITE_DENIED');
    }
   }
   if(this.preparation&&col==='presentationPolicyReferences'){
    const prior=this.hostRead(root);if(s.missing.size)return;
    if(prior&&JSON.stringify(encode(prior))!==JSON.stringify(encode(d))||d.state!=='SEALED'||d.complete!==true||!['UPLOAD_ARTIFACT_MANIFEST','PORTAL_MATERIAL_COVERAGE','PORTAL_MATERIAL_RECEIPTS','PORTAL_MATERIAL_EXCEPTION_BASIS','PORTAL_DYNAMIC_MATERIALS'].includes(d.kind)||!d.presentationRef||!(boundary?allowed('canonicalPresentations/'+d.presentationRef.id):roots.has('canonicalPresentations/'+d.presentationRef.id)))fail('PILOT_WRITE_DENIED');
    if(boundary)continue;
    roots.add(root);added.push(root);continue;
   }
   if(col==='publicPresentations'){
    const allowedFields=['publicId','schemaVersion','published','sanitized','cycleId','sourceRevision','updatedAt','title','civilDate','approvedFormat','authorizedAxis','authorizedAxisLabel','permittedDisplay','sourceSnapshotRef','revision'];
    const presAllowed=roots.has('canonicalPresentations/'+id)||Boolean(boundary&&allowed('canonicalPresentations/'+id,true));
    if(s.missing.size)return;
    if(['PUBLICATION_APPROVE','PUBLICATION_WITHDRAW'].includes(this.routeId.slice(9))){
     if(this.preparation||w.mode!=='set'||!presAllowed||d.publicId!==id||d.sanitized!==true||Object.keys(d).some(k=>!allowedFields.includes(k)))fail('PILOT_WRITE_DENIED');
     roots.add(root);if(!scope.resourcePaths.includes(root))added.push(root);continue;
    }
    const prior=this.hostRead(w.path);if(s.missing.size)return;
    const sameBase=!!prior&&prior.published===true&&[...new Set([...Object.keys(prior),...Object.keys(d)])].every(k=>['published','revision','updatedAt'].includes(k)||JSON.stringify(encode(prior[k]??null))===JSON.stringify(encode(d[k]??null)));
    const unitPres=uid=>{if(!uid)return undefined;const uw=s.writes.find(x=>x.mode==='set'&&x.path==='presentationUnitHeads/'+uid);return (uw&&decode(uw.data)?.presentationRef?.id)||this.hostRead('presentationUnitHeads/'+uid)?.presentationRef?.id;};
    const touched=s.writes.some(ow=>{if(ow.mode!=='set'||ow.path.split('/').length!==2)return false;const [oc]=ow.path.split('/'),od=decode(ow.data);if(oc==='canonicalPresentations')return od?.id===id;if(['presentationUnitHeads','calendarAssignments','presentationThematicRequests','presentationDynamicOccupancies'].includes(oc))return unitPres(oc==='presentationUnitHeads'?od?.id:od?.unitRef?.id)===id;if(oc==='presentationSessions'){const oldSess=this.hostRead(ow.path);return [...(od?.slots||[]),...(oldSess?.slots||[])].some(sl=>unitPres(sl?.unitRef?.id)===id);}if(oc==='canonicalActivities'&&od?.presentationSessionRef?.id)return (this.hostRead('presentationSessions/'+od.presentationSessionRef.id)?.slots||[]).some(sl=>unitPres(sl?.unitRef?.id)===id);return false;});
    if(s.missing.size)return;
    if(this.preparation||w.mode!=='set'||!presAllowed||!sameBase||d.published!==false||d.revision!==(prior.revision||0)+1||d.publicId!==id||d.sanitized!==true||Object.keys(d).some(k=>!allowedFields.includes(k))||!touched)fail('PILOT_WRITE_DENIED');
    continue;
   }
   if(boundary&&(roots.has(root)||roots.has(w.path)))continue; // Preserve approved exact roots and recovery compatibility.
   if(boundary){
    const prior=this.hostRead(root);if(s.missing.size)return;
    const readBefore=prior?allowed(w.path):true,readAfter=allowed(w.path,true);
    if(s.missing.size)return;
    const allowHistoricalPr=this.routeId==='ACT_FLOW_THEME_REGULARIZE_ADMIN'&&(col==='canonicalPresentations'&&v.recordMode==='HISTORICAL_PARTIAL'&&!v.unitRef&&!v.continuity||col==='jobOutbox'&&d.details?.administrativeRegistration?.presentationRef?.kind==='presentation');
    const histRevision=allowHistoricalPr&&col==='canonicalPresentations'&&w.path.split('/').length===4&&w.path.split('/')[2]==='revisions'&&d.operationId===this.operationId&&v.operationId===this.operationId;
    if(!readBefore||!readAfter||v.recordMode==='HISTORICAL_PARTIAL'&&!allowHistoricalPr||!prior&&col!=='activityAgendaViews'&&!histRevision&&(v.operationId!==this.operationId||v.originRef?.kind!=='CORE_COMMAND'||v.originRef.operationId!==this.operationId)&&!(this.preparation&&['activityAttendanceRosters','presentationCapacityAssessments'].includes(col)&&d.state==='SEALED'&&d.complete===true))fail('PILOT_RESOURCE_DENIED');
    continue;
   }
   if(scope.modelCreateOnly){const prior=this.hostRead(root);if(s.missing.size)return;if(this.routeId!=='ACT_FLOW_ACTIVITY_TYPE_SAVE'||!(col==='activityTypes'&&id==='cfg_'+this.operationId||col==='activityHistory'&&v.action==='ACTIVITY_TYPE_CREATED'&&v.subjectRef?.kind==='activityType'&&v.subjectRef.id==='cfg_'+this.operationId)||prior||v.operationId!==this.operationId||v.originRef?.operationId!==this.operationId||v.originRef?.kind!=='CORE_COMMAND')fail('PILOT_WRITE_DENIED');continue;}
   if(roots.has(root)||roots.has(w.path))continue;
   // Recognition's audit event and agenda projection are derived from the
   // sealed activity write, not additional institutional resources. Keep the
   // finite scope unchanged across a batch; never waive its 480-root bound.
   if(this.routeId==='ACT_FLOW_ACTIVITY_IMPORT_RECOGNIZE'&&['activityHistory','activityAgendaViews'].includes(col)){
    const activityId=col==='activityAgendaViews'?id:v.subjectRef?.kind==='activity'?v.subjectRef.id:null;
    const canonical=s.writes.find(x=>x.path==='canonicalActivities/'+activityId&&x.mode==='set'),activity=canonical&&decode(canonical.data);
    const documentary=activity?.recordMode==='HISTORICAL_RECOGNIZED'&&activity.historicalResolution?.schemaVersion==='activity-historical-resolution-v1'&&activity.historicalResolution.state==='FINAL'&&activity.historicalResolution.ordinaryOperationsAllowed===false&&['HISTORICAL_NO_CALL','HISTORICAL_CANCELLED','HISTORICAL_RESCHEDULE'].includes(activity.historicalResolution.kind)&&activity.historicalResolution.operationId===this.operationId;
    if(!activityId||w.path!==root||!roots.has('canonicalActivities/'+activityId)||activity?.operationId!==this.operationId||!(activity.importRecognition?.operationId===this.operationId||documentary))fail('PILOT_RESOURCE_DENIED');
    if(col==='activityHistory'){
     const prior=this.hostRead(root),approval=v.recognitionRef?.kind==='policy'&&this.hostRead('presentationPolicyReferences/'+v.recognitionRef.id);if(s.missing.size)return;
     const domain=this.boundaryDomain||(this.boundaryDomain=createDomain(()=>{throw Error('UNEXPECTED_IO');})),expectedId=JSON.parse(domain.run('(x)=>f4ActivitiesModel_().hash(x).slice(0,32)',{operationId:this.operationId,kind:'history',parent:''}));
     if(prior||id!==expectedId||!roots.has('presentationPolicyReferences/'+v.recognitionRef.id)||approval?.intent?.operationId!==this.operationId||approval.intent.activityId!==activityId||approval.intentHash!==v.intentHash||v.operationId!==this.operationId||v.originRef?.kind!=='CORE_COMMAND'||v.originRef.operationId!==this.operationId||!['IMPORTED_ACTIVITY_AND_ATTENDANCE_RECOGNIZED','HISTORICAL_NO_CALL','HISTORICAL_RESCHEDULE','HISTORICAL_CANCELLED'].includes(v.action)||documentary&&(v.action!==activity.historicalResolution.kind||approval.intent.variant!==v.action))fail('PILOT_WRITE_DENIED');
    }
    continue;
   }
   if(col==='activityAgendaViews'&&roots.has('canonicalActivities/'+id)){roots.add(root);added.push(root);continue;}
   // New outputs originate only in this canonical operation. Existing unrelated
   // documents can never be adopted into a scope through a command.
   const old=this.hostRead(root);if(s.missing.size)return;
   if(this.preparation&&!old&&['activityAttendanceRosters','presentationCapacityAssessments'].includes(col)&&d.state==='SEALED'&&d.complete===true&&[d.activityRef,d.cycleRef].some(r=>r&&roots.has(({activity:'canonicalActivities',cycle:'presentationCycles'})[r.kind]+'/'+r.id))){roots.add(root);added.push(root);continue;}
   if(old||v.operationId!==this.operationId||v.originRef?.kind!=='CORE_COMMAND'||v.originRef.operationId!==this.operationId)fail('PILOT_RESOURCE_DENIED');
   roots.add(root);added.push(root);
  }
  if(added.length){if(roots.size>480)fail('SCOPE_TOO_LARGE');s.writes.push({path:scopePath,mode:'set',data:encode({...scope,revision:scope.revision+1,resourcePaths:[...roots].sort()})});}
 }
}
function commandInput(r){if(!types.includes(r?.commandType)||!/^[a-f0-9]{32}$/.test(r.operationId))fail('COMMAND_TYPE_INVALID');}
function select(store,run,r,admit=false){
 commandInput(r);
 if(admit&&r.commandType==='ACT.THEME_EXTRAORDINARY_AUTHORIZE'&&!store.hostRead('commandExecutorOwners/'+r.operationId))fail('COMMAND_TYPE_INVALID');
 store.operationId=r.operationId;
 if(extensions.includes(r.commandType.slice(4))&&process.env.GEAPA_ACT_EXTENSIONS_ENABLED!=='true'&&!store.hostRead('commandExecutorOwners/'+r.operationId))fail('COMMAND_TYPE_INVALID');
 store.routeId=run('(r)=>{const f=f4ActFlowExecutor_(),o=nodeRead("commandExecutorOwners/"+r.operationId),id=o?.routeId||f.select(nodeRead,r,nodeConfig);f4Core_().need(id,"ACCESS_REVOKED");return id;}',r);
 store.validPath=p=>run('(p)=>f4ActivitiesModel_().validPath(p)',p);
 if(admit)run('(x)=>{const f=f4ActFlowExecutor_(),v=f.route(nodeRead,nodeConfig,x.id),n=Date.now();f4Core_().need(v.state==="ACTIVE"&&v.executor===f4CommandExecutorId_()&&f.actorAllowed(nodeRead,v,nodeActor.uid,n,x.r)&&f4ExecutorWindow_().live(v,n),"ACCESS_REVOKED");f.fields(nodeRead,x.r,v);}',{id:store.routeId,r});
}
function preparation(store,run,input,portal){
 const type=portal?run('(x)=>nodeFlowPortalType(x)',input):input.commandType;
 if(type==='ACT.THEME_EXTRAORDINARY_AUTHORIZE')fail('COMMAND_TYPE_INVALID');
 commandInput({commandType:type,operationId:input.operationId});if(extensions.includes(type.slice(4))&&process.env.GEAPA_ACT_EXTENSIONS_ENABLED!=='true')fail('COMMAND_TYPE_INVALID');store.operationId=input.operationId;store.routeId='ACT_FLOW_'+type.slice(4);store.validPath=p=>run('(p)=>f4ActivitiesModel_().validPath(p)',p);
 run('(id)=>{const f=f4ActFlowExecutor_(),v=f.route(nodeRead,nodeConfig,id),n=Date.now();f4Core_().need(v.state==="ACTIVE"&&v.executor===f4CommandExecutorId_()&&f.actorAllowed(nodeRead,v,nodeActor.uid,n)&&f4ExecutorWindow_().live(v,n),"ACCESS_REVOKED");}',store.routeId);
}
// Frequency/presentation families are deliberately not reported CURRENT until
// the canonical producer has published them. The receipt remains recoverable.
async function refresh(options,unused,key){
 // The axis catalog, draft and public pages commit in the same native transaction.
 if(['ACT.AXIS_CONTENT_SAVE','ACT.AXIS_CONTENT_PUBLISH','ACT.AXIS_CONTENT_VOTE'].includes(key.commandType)){
  if(options.projectionTelemetry&&typeof options.projectionTelemetry==='object'){
   Object.assign(options.projectionTelemetry,{projectionViewsCount:0,projectionStaleCount:0,projectionReads:0,projectionWrites:0,projectionDiscoveryRounds:0,projectionRetries:0,projectionFirestoreMs:0,projectionAuthMs:0,projectionAuthCalls:0,projectionDomainEvalMs:0,projectionDomainCpuMs:0,projectionBreakdown:[]});
  }
  return {state:'CURRENT',views:[],rebuildRequired:false};
 }
 const {recoverProjection,isActivityViewId}=require('./projection-recovery.cjs'),{ROOT}=require('./environment.cjs'),prefix=ROOT?ROOT+'/':'';
 const {buildBreakdownEntry,summarizeProjection}=require('./projection-telemetry.cjs');
 const spanCollector={firestore:[],auth:[]};
 const lookupStart=performance.now();
 const snapshots=await options.db.getAll(options.db.doc(prefix+'commandProjectionInvalidations/'+key.operationId),options.db.doc(prefix+'memberAuthBindings/'+options.identityUid));
 spanCollector.firestore.push([lookupStart,performance.now()]);
 const invalidation=snapshots[0].data(),binding=snapshots[1].data();
 const uniqueFences=[...new Set(invalidation?.fences||[])];
 const ids=[...new Set(uniqueFences.filter(id=>!id.startsWith('frequency_')||id==='frequency_'+binding?.idPessoa).map(id=>id.startsWith('frequency_')?'frequency':id))];
 const supported=ids.filter(id=>id==='frequency'||isActivityViewId(id));
 const hasSelectiveActivityCoverage=supported.some(id=>id==='activities_unclassified'||id==='cycles_catalog'||id.startsWith('activities_cycle_'));
 const skipActivities=hasSelectiveActivityCoverage&&supported.includes('activities');
 const toRebuild=skipActivities?supported.filter(id=>id!=='activities'):supported;
 const skippedLegacyViews=skipActivities?['activities']:[];
 // Independent UID+view leases and publication CAS allow two derived views to
 // rebuild concurrently. Bound fan-out; settle failures without losing the
 // successful view or changing the terminal business receipt.
 const views=new Array(toRebuild.length),breakdown=new Array(toRebuild.length);let cursor=0;
 await Promise.all(Array.from({length:Math.min(2,toRebuild.length)},async()=>{while(cursor<toRebuild.length){const i=cursor++,viewId=toRebuild[i],viewTel={},vt=performance.now();try{views[i]=await recoverProjection({...options,commandKey:key,spanCollector,telemetry:viewTel,body:{action:'projectionRecover',request:{viewId}}});breakdown[i]=buildBreakdownEntry(viewId,views[i].state,performance.now()-vt,viewTel);}catch(err){views[i]={viewId,state:'STALE',rebuildRequired:true,retryAction:'recover'};breakdown[i]=buildBreakdownEntry(viewId,'FAILED',performance.now()-vt,viewTel,err);}}}));
 if(options.projectionTelemetry&&typeof options.projectionTelemetry==='object'){
  Object.assign(options.projectionTelemetry,summarizeProjection({breakdown,lookupReads:2,spanCollector,deferredCount:ids.length-supported.length}));
 }
 return {state:toRebuild.length&&supported.length===ids.length&&views.every(v=>v.state==='CURRENT')?'CURRENT':'STALE',views,viewIds:ids,skippedLegacyViews,deferredViewCount:uniqueFences.length-ids.length,lookupMetrics:{reads:2,sdkCalls:1},rebuildRequired:!toRebuild.length||supported.length!==ids.length||views.some(v=>v.state!=='CURRENT'),retryAction:'recover'};
}
module.exports={FlowStore,types,catalog,extensions,commandInput,select,preparation,refresh,control,CONTROL};
