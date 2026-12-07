function f4ActivitiesThematic_(x){
 const {M,N,p,load,save,revision,event,config,capacity,now}=x,D=f4ActivitiesDomain_(x);
 function request(){const t=x.own(p.requestRef);N(t.workflowState!=='WITHDRAWN','INVALID_STATE_TRANSITION');return t;}
 function queue(t,priorAxis){if(!config().parameters.quota)return;const axes=[...new Map([t.principalAxisRef,t.candidate?.principalAxisRef,priorAxis].filter(Boolean).map(r=>[r.id,r])).values()];for(const axis of axes){const r=D.bucketRef(axis),b=load(r,true);save(r,{...b,pendingQueueEpoch:b.pendingQueueEpoch+1});}x.bumpCapacity();}
 function reviewedContent(t,v){
  N(t.workflowState==='ANALYSIS'&&p.decision==='APPROVE'&&t.candidate,'INVALID_STATE_TRANSITION');
  f4Core_().exact(v,['titleOrObject','principalAxisRef','materiality','reason',...('secondaryAxisRef'in v?['secondaryAxisRef']:[])]);
  N(typeof v.titleOrObject==='string'&&v.titleOrObject.trim()&&v.titleOrObject.length<=4000&&['EDITORIAL','NON_MATERIAL_COMPLEMENT','SUBSTANTIAL'].includes(v.materiality)&&typeof v.reason==='string'&&v.reason.trim()&&v.reason.length<=4000,'HUMAN_DECISION_REQUIRED');
  const cfg=config().parameters;f4CycleParameters_().axes(cfg,v.principalAxisRef,v.secondaryAxisRef,x.get);
  N(!v.secondaryAxisRef||v.secondaryAxisRef.id!==v.principalAxisRef.id,'VALIDATION_ERROR','AXIS_DUPLICATE');
  const before=t.candidate,changed=before.titleOrObject!==v.titleOrObject.trim()||before.principalAxisRef.id!==v.principalAxisRef.id||(before.secondaryAxisRef?.id||'')!==(v.secondaryAxisRef?.id||'');
  t.candidate={...before,titleOrObject:v.titleOrObject.trim(),principalAxisRef:v.principalAxisRef,materiality:v.materiality,...(changed?{completeAt:M.stamp(now)}:{})};
  if(v.secondaryAxisRef)t.candidate.secondaryAxisRef=v.secondaryAxisRef;else delete t.candidate.secondaryAxisRef;
  if(changed)t.submittedRevisionRef={...t.submittedRevisionRef,number:t.revision+1};
  t.materialityDecision={basis:{kind:'BOARD_EDIT_AND_APPROVE'},reason:v.reason,actor:x.actor,decidedAt:M.stamp(now),materiality:v.materiality};
  if(v.materiality==='SUBSTANTIAL')t.priorityBasis={completeAt:t.candidate.completeAt,operationId:x.operationId,predecessor:t.priorityBasis};
  t.priorityCompleteAt=t.priorityBasis.completeAt;
 }
 function decide(t,choice,tacit){N(['APPROVE','REJECT','REQUEST_COMPLEMENT'].includes(choice));N(t.workflowState==='ANALYSIS','INVALID_STATE_TRANSITION');const cfg=config(),priorAxis=t.principalAxisRef;if(choice==='APPROVE'){N(!t.candidate||t.candidate.materiality!=='UNDECIDED','HUMAN_DECISION_REQUIRED','MATERIALITY');if(t.candidate){t.principalAxisRef=t.candidate.principalAxisRef;t.secondaryAxisRef=t.candidate.secondaryAxisRef||{kind:"NONE"};t.acceptedRevisionRef=t.submittedRevisionRef;}D.allocate(t,t.unitRef,'C');t.workflowState='APPROVED';}
  if(choice==='REJECT'){t.workflowState='REJECTED';const u=load(t.unitRef,true);if(!t.acceptedRevisionRef&&u.quotaOccupancyRef)D.releaseQuota(u.quotaOccupancyRef);}if(choice==='REQUEST_COMPLEMENT'){N(p.correctionTerms?.nonMaterial===true,'HUMAN_DECISION_REQUIRED','MATERIALITY');const r=event('flow',{kind:'THEMATIC_ADJUSTMENT',state:'OPEN',cycleRef:x.cycleRef,personRef:load(t.unitRef).personRef,requestRef:p.requestRef,nonMaterial:true,terms:p.correctionTerms});t.correctionCaseRef=r;t.workflowState='PAUSED';t.analysisClock=t.extraordinarySubmission?{...t.analysisClock,state:'MANUAL_PAUSED'}:f4ActivitiesClock_().pause(load(t.analysisClock.policyRef),t.analysisClock,now);}
  if(!tacit)t.manualDecisionEpoch=(t.manualDecisionEpoch||0)+1;
  if(!tacit)N(typeof p.reason==='string'&&p.reason.length<=4000&&(p.internalReason===undefined||typeof p.internalReason==='string'&&p.internalReason.length<=4000),'VALIDATION_ERROR');
  const vr=event('validation',{...(!tacit?{reason:p.reason,internalReason:p.internalReason||''}:{}),personRef:load(t.unitRef).personRef,cycleRef:x.cycleRef,...f4CycleParameters_().reconsideration(cfg.parameters,now),requestRevisionRef:t.submittedRevisionRef,result:choice,decidedAt:M.stamp(now),effectiveAt:tacit?t.analysisClock.dueAt:M.stamp(now),clockBasis:t.analysisClock,configRef:load(x.cycleRef).currentConfigRef},p.requestRef.id);
  t.lastValidationRef=vr;t.clockState=t.workflowState==='PAUSED'?'PAUSED':'STOPPED';revision(p.requestRef,t);if(choice==='APPROVE')D.materialize(t.unitRef);queue(t,priorAxis);return {state:t.workflowState,validationRef:vr};
 }
 return {
 THEME_SUBMIT(){const cfg=config().parameters,u=x.own(p.unitRef);D.eligible(u);f4CycleParameters_().axes(cfg,p.principalAxisRef,p.secondaryAxisRef,x.get);N(!p.secondaryAxisRef||p.secondaryAxisRef.id!==p.principalAxisRef.id,'VALIDATION_ERROR','AXIS_DUPLICATE');N(typeof p.titleOrObject==='string'&&p.titleOrObject.trim()&&p.summary.trim(),'INCOMPLETE_REQUEST');N(['INITIAL','CHANGE_PROPOSAL'].includes(p.submissionKind));N(u.assignmentRef||cfg.early,'CONFIG_CAPABILITY_DISABLED','EARLY_OFF');if(u.assignmentRef&&!x.administrativeRecord)D.date(load(load(u.assignmentRef,true).sessionRef,true),undefined,undefined,'THEME',u);const rr=u.thematicRequestRef||M.ref('thematic',M.hash({unit:p.unitRef.id,cycle:x.cycleRef.id}).slice(0,32)),old=load(rr,true,true);N(p.submissionKind==='INITIAL'?!old:!!old,'INVALID_STATE_TRANSITION');const nextRev=(old?.revision||0)+1,submitted={kind:'thematicRevision',id:rr.id,number:nextRev};const priority={completeAt:M.stamp(now),operationId:x.operationId};const t={...old,unitRef:p.unitRef,personRef:u.personRef,cycleRef:x.cycleRef,principalAxisRef:old?.principalAxisRef||p.principalAxisRef,submittedRevisionRef:submitted,workflowState:'ANALYSIS',completeness:'COMPLETE',priorityBasis:old?.priorityBasis||priority,candidate:{titleOrObject:p.titleOrObject,summary:p.summary,principalAxisRef:p.principalAxisRef,...(p.secondaryAxisRef?{secondaryAxisRef:p.secondaryAxisRef}:{}),completeAt:M.stamp(now),materiality:old?'UNDECIDED':'INITIAL'},manualDecisionEpoch:old?.manualDecisionEpoch||0};
  if(cfg.clockPolicyRef){const clock=load(cfg.clockPolicyRef);t.analysisClock={...f4ActivitiesClock_().start(clock,now),policyRef:cfg.clockPolicyRef,manualDecisionEpoch:t.manualDecisionEpoch};}else t.analysisClock={state:'UNRESOLVED'};t.clockState=t.analysisClock.state;if(t.analysisClock.dueAt)t.nextEvaluationAt=t.analysisClock.dueAt;t.priorityCompleteAt=t.priorityBasis.completeAt;
  t.id=rr.id;
  if(cfg.quota){const b=load(D.bucketRef(p.principalAxisRef),true),oc=u.quotaOccupancyRef&&load(u.quotaOccupancyRef),same=oc&&oc.phase!=='RELEASED'&&oc.axisRef.id===p.principalAxisRef.id;if(!same&&b.heldCount+b.confirmedCount+b.realizedCount>=b.limit)t.workflowState='WAITING';else if(!old)try{D.allocate(t,p.unitRef,'H');}catch(e){if(e.code==='THEMATIC_QUOTA_EXHAUSTED'||['PRIORITY_TIE','PRIORITY_UNRESOLVED'].includes(e.reasonCode)){t.workflowState='WAITING';t.waitReason=e.reasonCode||e.code;}else throw e;}}
  if(t.workflowState==='WAITING'){t.analysisClock={state:'WAITING_ADMISSION'};t.clockState='WAITING_ADMISSION';delete t.nextEvaluationAt;}
  revision(rr,t);save(p.unitRef,{...load(p.unitRef),thematicRequestRef:rr});queue(t);return {requestRef:rr,state:t.workflowState,priorityBasis:t.priorityBasis};},
 THEME_COMPLEMENT(){const t=request(),f=load(p.correctionCaseRef,true);N(t.workflowState==='PAUSED'&&f.state==='OPEN'&&f.nonMaterial===true,'HUMAN_DECISION_REQUIRED');N(p.requestRevisionRef.number===t.submittedRevisionRef.number,'STALE_REVISION');N(Object.keys(p.contentVersion).every(k=>['titleOrObject','summary'].includes(k)),'VALIDATION_ERROR','COMPLEMENT_SCOPE');t.candidate={...t.candidate,...p.contentVersion,materiality:'NON_MATERIAL_COMPLEMENT'};t.analysisClock=t.extraordinarySubmission?{...t.analysisClock,state:'MANUAL_ONLY'}:f4ActivitiesClock_().resume(load(t.analysisClock.policyRef),t.analysisClock,now);t.workflowState='ANALYSIS';t.clockState=t.analysisClock.state;if(t.analysisClock.dueAt)t.nextEvaluationAt=t.analysisClock.dueAt;else delete t.nextEvaluationAt;t.manualDecisionEpoch++;t.analysisClock.manualDecisionEpoch=t.manualDecisionEpoch;revision(p.requestRef,t);revision(p.correctionCaseRef,{...f,state:'ANSWERED'});queue(t);return {priorityBasis:t.priorityBasis};},
 THEME_MATERIALITY_DECIDE(){const t=request();N(t.candidate&&p.submittedRevisionRef.number===t.submittedRevisionRef.number,'STALE_REVISION');N(['EDITORIAL','NON_MATERIAL_COMPLEMENT','SUBSTANTIAL'].includes(p.materiality));t.candidate.materiality=p.materiality;t.materialityDecision={basis:p.decisionBasis,reason:p.reason,actor:x.actor,decidedAt:M.stamp(now)};if(p.materiality==='SUBSTANTIAL')t.priorityBasis={completeAt:t.candidate.completeAt,operationId:x.operationId,predecessor:t.priorityBasis};t.priorityCompleteAt=t.priorityBasis.completeAt;revision(p.requestRef,t);queue(t);return {priorityBasis:t.priorityBasis};},
 THEME_VALIDATE(){const t=request();N(p.submittedRevisionRef.number===t.submittedRevisionRef.number,'STALE_REVISION');if(t.analysisClock?.state==='RUNNING'&&M.ms(t.analysisClock.dueAt)<now)N(p.decision==='APPROVE'&&!p.reviewedContent,'HUMAN_DECISION_REQUIRED','LATE_MANUAL_ACT');if(p.reviewedContent)reviewedContent(t,p.reviewedContent);return decide(t,p.decision,false);},
 THEME_TACIT_APPLY(){const t=request();N(t.revision===p.basisRevision&&t.analysisClock?.state==='RUNNING','STALE_REVISION');N(t.analysisClock.policyRef?.id===p.clockPolicyRef.id&&t.analysisClock.manualDecisionEpoch===t.manualDecisionEpoch,'STALE_REVISION','CLOCK_BASE');N(p.dueAt===M.ms(t.analysisClock.dueAt)&&p.dueAt<=now,'DEADLINE_VIOLATION');N(load(p.clockPolicyRef).approved,'HUMAN_DECISION_REQUIRED','X03');return decide(t,'APPROVE',true);},
 THEME_WITHDRAW(){const t=request(),u=load(t.unitRef,true);if(u.quotaOccupancyRef)D.releaseQuota(u.quotaOccupancyRef);revision(p.requestRef,{...t,workflowState:'WITHDRAWN'});queue(t);return {state:'WITHDRAWN'};},
 COMPATIBILITY_REQUEST(){return f4ActivitiesCompatibilityRequest_(x);},
 COMPATIBILITY_DECIDE(){return f4ActivitiesRecordCompatibility_(x);},
 ...f4ActivitiesThemeExtraordinary_({...x,themeQueue:queue}),
 ...f4ActivitiesDynamic_(x)
 };
}


// Individual, revocable authorization. Uses the enclosing command transaction,
// canonical ROLE/SELF proof, expected vector, receipt and audit effect vector.
function f4ActivitiesThemeExtraordinary_(x){
 const {M,N,p,load,save,revision,event,now}=x;
 const text=(v,max=2000)=>{N(typeof v==='string'&&v.trim()&&v.length<=max,'INCOMPLETE_REQUEST');return v.trim();};
 function administrative(){const b=x.authorityBasis.functionBasis;N(x.actor.kind==='BOARD_ACTOR'&&b?.kind==='ROLE'&&b.capability==='PRESENTATION_THEME_REVIEW'&&x.get('memberRoleCatalog/'+b.roleId)?.roleKey==='DIRETOR_ADMINISTRATIVO','AUTHORIZATION_DENIED','THEME_EXTRAORDINARY_AUTHORITY');}
 function state(direct=false){
  if(direct&&p.presentationRef){
   N(!p.unitRef,'VALIDATION_ERROR');
   const pr=load(p.presentationRef,true);
   N(pr.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity,'INVALID_STATE_TRANSITION','CANONICAL_UNIT_REQUIRED');
   N(pr.personRef?.resolution==='RESOLVED'&&pr.personRef.ref?.kind==='person'&&pr.activityRef?.resolution==='RESOLVED'&&pr.activityRef.ref?.kind==='activity','UNRESOLVED_DEPENDENCY');
   const activity=load(pr.activityRef.ref,true),r=activity.realizationRef&&load(activity.realizationRef);
   N(activity.recordMode==='NEW_V2'&&activity.status==='OCCURRED'&&activity.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT'&&(activity.historicalPresentationRefs||[]).some(ref=>ref.id===pr.id)&&r?.recognized===true&&r.occurred===true,'INVALID_STATE_TRANSITION','DOCUMENTED_REALIZATION_REQUIRED');
   return {u:null,pr,activity,r,mode:'REALIZED',historicalPresentation:true};
  }
  N(p.unitRef,'INCOMPLETE_REQUEST');
  const u=load(p.unitRef,true);
  if(direct&&u.presentationRef){
   const pr=load(u.presentationRef,true),r=pr.realizationRef&&load(pr.realizationRef);
   N(pr.unitRef?.id===u.id&&pr.personRef?.id===u.personRef.id&&pr.cycleRef?.id===u.cycleRef.id,'UNRESOLVED_DEPENDENCY','PRESENTATION_UNIT_MISMATCH');
   if(r){
    N(r.recognized===true&&r.occurred===true&&r.presentationRef?.id===pr.id,'INVALID_STATE_TRANSITION','DOCUMENTED_REALIZATION_REQUIRED');
    return {u,pr,r,mode:'REALIZED'};
   }
  }
  N(u.assignmentRef,'INVALID_STATE_TRANSITION','ASSIGNED_PRESENTATION_REQUIRED');const a=load(u.assignmentRef,true),s=load(a.sessionRef,true);N(a.status==='CONFIRMED'&&a.unitRef?.id===u.id,'INVALID_STATE_TRANSITION');const pr=u.presentationRef&&load(u.presentationRef,true),r=pr?.realizationRef&&load(pr.realizationRef),act=direct&&s.activityRef?load(s.activityRef,true,true):null,actRz=direct&&act?.realizationRef?load(act.realizationRef,true,true):null;if(r){N(r.recognized===true&&r.occurred===true&&r.presentationRef?.id===pr.id,'INVALID_STATE_TRANSITION','DOCUMENTED_REALIZATION_REQUIRED');return {u,a,s,pr,r,act,actRz,mode:'REALIZED'};}if(direct&&act?.recordMode==='NEW_V2'&&act.status==='OCCURRED'&&actRz?.recognized===true&&actRz.occurred===true){return {u,a,s,pr,r:null,act,actRz,mode:'REALIZED',realizedByActivity:true};}N(!u.membershipExit,'INVALID_STATE_TRANSITION','ASSIGNED_PRESENTATION_REQUIRED');N(M.day(now)<=s.civilDate,'UNRESOLVED_DEPENDENCY','PAST_PRESENTATION_REQUIRES_REALIZATION');f4ActivitiesDomain_(x).eligible(u);return {u,a,s,pr,mode:'SCHEDULED'};}
 function audit(kind,target,details){
  const isPr=!p.unitRef;
  return event('flow',{kind,personRef:isPr?target.personRef.ref:target.personRef,...(isPr?{presentationRef:p.presentationRef,activityRef:target.activityRef.ref}:{unitRef:p.unitRef}),cycleRef:isPr?x.cycleRef:target.cycleRef,actor:x.actor,recordedAt:M.stamp(now),operationId:x.operationId,...details});
 }
 function authorize(){administrative();N(p.confirmed===true,'HUMAN_DECISION_REQUIRED');const v=state(),u=v.u;N(u.extraordinaryTheme?.status!=='ACTIVE','CONFLICT','THEME_AUTHORIZATION_ACTIVE');const reason=text(p.reason),record=audit('THEME_EXTRAORDINARY_AUTHORIZED',u,{reason,mode:v.mode,authorityBasis:x.authorityBasis});save(p.unitRef,{...u,extraordinaryTheme:{status:'ACTIVE',mode:v.mode,reason,authorizedAt:M.stamp(now),authorizedBy:x.actor.personRef,authorizationRef:record,assignmentRef:u.assignmentRef,sessionRevision:v.s.revision,...(v.r?{realizationRef:v.pr.realizationRef}:{})}});return {state:'ACTIVE',authorizationRef:record};}
 function revoke(){administrative();N(p.confirmed===true,'HUMAN_DECISION_REQUIRED');const u=load(p.unitRef,true),g=u.extraordinaryTheme;N(g?.status==='ACTIVE','INVALID_STATE_TRANSITION');audit('THEME_EXTRAORDINARY_REVOKED',u,{authorizationRef:g.authorizationRef});save(p.unitRef,{...u,extraordinaryTheme:{...g,status:'REVOKED',endedAt:M.stamp(now),endOperationId:x.operationId}});return {state:'REVOKED'};}
 function documentation(content,required){
  const e=p.institutionalEvidence;
  if(!required&&e===undefined)return {};
  N(e&&typeof e==='object','INCOMPLETE_REQUEST','INSTITUTIONAL_CONTENT_EVIDENCE_REQUIRED');
  const precision=e.receivedAtPrecision||'EXACT';
  N(['EXACT','DATE_ONLY','UNKNOWN_HISTORICAL'].includes(precision),'VALIDATION_ERROR','INSTITUTIONAL_RECEIPT_PRECISION');
  const reference=text(e.reference,240);
  if(precision==='EXACT'){
   f4Core_().exact(e,['reference','receivedAt',...(Object.hasOwn(e,'receivedAtPrecision')?['receivedAtPrecision']:[])]);
   N(Number.isSafeInteger(e.receivedAt)&&e.receivedAt>0&&e.receivedAt<=now,'VALIDATION_ERROR','INSTITUTIONAL_RECEIPT_DATE');
   return {institutionalEvidence:{reference,receivedAt:M.stamp(e.receivedAt),receivedAtPrecision:'EXACT',attestedAt:M.stamp(now),attestedBy:x.actor.personRef,contentHash:M.hash(content)}};
  }
  if(precision==='DATE_ONLY'){
   f4Core_().exact(e,['reference','receivedAtPrecision','receivedDate']);
   M.civil(e.receivedDate);
   N(M.gap(e.receivedDate,M.day(now))>=0,'VALIDATION_ERROR','INSTITUTIONAL_RECEIPT_DATE');
   return {institutionalEvidence:{reference,receivedAt:null,receivedDate:e.receivedDate,receivedAtPrecision:'DATE_ONLY',attestedAt:M.stamp(now),attestedBy:x.actor.personRef,contentHash:M.hash(content)}};
  }
  f4Core_().exact(e,['reference','receivedAtPrecision']);
  return {institutionalEvidence:{reference,receivedAt:null,receivedAtPrecision:'UNKNOWN_HISTORICAL',attestedAt:M.stamp(now),attestedBy:x.actor.personRef,contentHash:M.hash(content)}};
 }
 function conferHistoricalDeliverable(v){
  const isPhoto=p.section==='PHOTO_CONFERENCE';
  N(p.section==='MATERIAL_CONFERENCE'||isPhoto,'VALIDATION_ERROR');
  N(p.confirmed===true,'HUMAN_DECISION_REQUIRED');
  const pr=v.pr,prRef=p.presentationRef;
  N(v.historicalPresentation&&pr&&pr.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity&&!pr.materialRequirementRef,'INVALID_STATE_TRANSITION','HISTORICAL_PRESENTATION_REQUIRED');
  N(!['titleOrObject','summary','principalAxisRef','secondaryAxisRef','fileDescriptor','effectRef','institutionalEvidence','unitRef'].some(k=>k in p),'VALIDATION_ERROR');
  N(Number.isSafeInteger(p.fileRevision),'VALIDATION_ERROR');
  const expectedRev=isPhoto?(pr.photo?.revision||0):(pr.documentaryMaterial?.revision||0);
  N(expectedRev===p.fileRevision,'STALE_REVISION','DOCUMENT_CHANGED');
  const existingConf=isPhoto?pr.documentaryPhotoConference:pr.documentaryMaterialConference;
  N(!existingConf||existingConf.state!=='CONFERRED','INVALID_STATE_TRANSITION',isPhoto?'PHOTO_ALREADY_CONFERRED':'MATERIAL_ALREADY_CONFERRED');
  const notes=p.reason!==undefined&&String(p.reason).trim()?text(p.reason,2000):'';
  const ev=pr.provenanceHead&&x.get(M.path(pr.provenanceHead));
  if(!isPhoto){
   const historicalLink=typeof ev?.literal?.LINK_MATERIAL_APRESENTACAO==='string'?ev.literal.LINK_MATERIAL_APRESENTACAO.trim():'';
   const hasCanonical=!!pr.documentaryMaterial?.artifactRef;
   if(hasCanonical){const art=x.load(pr.documentaryMaterial.artifactRef,true);N(art.presentationRef?.id===pr.id,'UNRESOLVED_DEPENDENCY','MATERIAL_FILE_PROVENANCE');}
   N(hasCanonical||historicalLink,'UNRESOLVED_DEPENDENCY','MATERIAL_FILE_REQUIRED');
   const sourceKind=hasCanonical?'ADMIN_REGULARIZED':'HISTORICAL_IMPORT';
   const rec=x.event('flow',{kind:'DOCUMENTARY_MATERIAL_CONFERRED',mode:v.mode,personRef:pr.personRef.ref,presentationRef:prRef,activityRef:pr.activityRef.ref,cycleRef:x.cycleRef,actor:x.actor,recordedAt:M.stamp(now),operationId:x.operationId,section:'MATERIAL_CONFERENCE',sourceKind,...(hasCanonical?{artifactRef:pr.documentaryMaterial.artifactRef}:{}),...(historicalLink?{historicalLink}:{}),...(notes?{notes}:{})});
   x.revision(prRef,{...pr,documentaryMaterialConference:{state:'CONFERRED',sourceKind,conferredAt:M.stamp(now),conferredBy:x.actor.personRef,conferredByUid:x.actor.uid,...(hasCanonical?{artifactRef:pr.documentaryMaterial.artifactRef}:{}),...(historicalLink?{historicalLink}:{}),...(notes?{notes}:{}),recordRef:rec,operationId:x.operationId}});
   return {recordRef:rec,state:'CONFERRED',sourceKind};
  }
  const hasCanonical=!!pr.photo?.artifactRef;
  if(hasCanonical){const art=x.load(pr.photo.artifactRef,true);N(art.presentationRef?.id===pr.id,'UNRESOLVED_DEPENDENCY','PHOTO_FILE_PROVENANCE');}
  const photoLink=typeof pr.photo?.link==='string'?pr.photo.link.trim():'',historicalLink=typeof ev?.literal?.LINK_FOTO_REUNIAO==='string'?ev.literal.LINK_FOTO_REUNIAO.trim():'';
  N(hasCanonical||photoLink||historicalLink,'UNRESOLVED_DEPENDENCY','PHOTO_FILE_REQUIRED');
  const sourceKind=pr.photo?'ADMIN_REGULARIZED':'HISTORICAL_IMPORT';
  const resolvedLink=photoLink||historicalLink;
  const rec=x.event('flow',{kind:'DOCUMENTARY_PHOTO_CONFERRED',mode:v.mode,personRef:pr.personRef.ref,presentationRef:prRef,activityRef:pr.activityRef.ref,cycleRef:x.cycleRef,actor:x.actor,recordedAt:M.stamp(now),operationId:x.operationId,section:'PHOTO_CONFERENCE',sourceKind,...(hasCanonical?{artifactRef:pr.photo.artifactRef}:{}),...(resolvedLink?{historicalLink:resolvedLink}:{}),...(notes?{notes}:{})});
  x.revision(prRef,{...pr,documentaryPhotoConference:{state:'CONFERRED',sourceKind,conferredAt:M.stamp(now),conferredBy:x.actor.personRef,conferredByUid:x.actor.uid,...(hasCanonical?{artifactRef:pr.photo.artifactRef}:{}),...(resolvedLink?{historicalLink:resolvedLink}:{}),...(notes?{notes}:{}),recordRef:rec,operationId:x.operationId}});
  return {recordRef:rec,state:'CONFERRED',sourceKind};
 }
 function directContext(v){
  N(p.confirmed===true,'HUMAN_DECISION_REQUIRED');
  const reason=text(p.reason);
  if(v.mode==='SCHEDULED'&&!p.section){
   const cfg=x.config().parameters;
   N(!f4CycleParameters_().dateAvailable(cfg,'thematicMinimumDays',M.day(now),v.s.civilDate)&&!f4ActivitiesPreagenda_().availableDeadline(x,v.s,'THEME',v.u),'INVALID_STATE_TRANSITION','ORDINARY_PERIOD_OPEN');
  }
  return {reason,submissionChannel:'ADMIN_INSTITUTIONAL',presenterRef:v.historicalPresentation?v.pr.personRef.ref:v.u.personRef,registeredBy:x.actor.personRef,recordedAt:M.stamp(now)};
 }
 function submit(admin){
  if(admin)administrative();else N(x.actor.kind==='PORTAL_AUTHENTICATED_MEMBER','AUTHORIZATION_DENIED');
  const conference=admin&&['MATERIAL_CONFERENCE','PHOTO_CONFERENCE'].includes(p.section),direct=admin&&(p.reason!==undefined||conference),v=state(direct),u=v.u,g=u?.extraordinaryTheme;
  function ensurePresentationMaterialized(){
   if(v.historicalPresentation||v.pr||v.mode!=='REALIZED')return v;
   const cfg=x.config(),templateRef=cfg.parameters?.ordinaryMaterialRequirementRef;
   N(templateRef,'UNRESOLVED_DEPENDENCY','ORDINARY_MATERIAL_POLICY');
   const template=x.manifest(templateRef);
   N(template.finalEndExclusive&&template.uploadPolicyRef,'UNRESOLVED_DEPENDENCY');
   const prRef=M.ref('presentation',M.hash({unit:u.id,kind:'presentation'}).slice(0,32)),mrRef=M.ref('requirement',prRef.id);
   N(!load(prRef,false,true)&&!load(mrRef,false,true),'CONFLICT');
   const prData={personRef:u.personRef,cycleRef:u.cycleRef,unitRef:p.unitRef,assignmentRef:u.assignmentRef,sessionRef:v.a.sessionRef,...(u.thematicRequestRef?{thematicRequestRef:u.thematicRequestRef}:{}),materialRequirementRef:mrRef,configRef:load(u.cycleRef).currentConfigRef,...(v.s.activityRef?{activityRef:v.s.activityRef}:{})};
   const mrData={personRef:u.personRef,cycleRef:u.cycleRef,presentationRef:prRef,currentRevisionRef:{id:mrRef.id,number:1},items:template.items,finalEndExclusive:template.finalEndExclusive,uploadPolicyRef:template.uploadPolicyRef,requirementTemplateRef:templateRef,...(template.operatingHours?{operatingHours:template.operatingHours}:{}),...(template.finalCivilDate?{finalCivilDate:template.finalCivilDate}:{}),materialStateRevision:1,reviewEpoch:0,opportunitiesEpoch:0,openCorrectionCount:0};
   revision(prRef,prData);revision(mrRef,mrData);save(p.unitRef,{...u,presentationRef:prRef});
   v.u=load(p.unitRef);v.pr=load(prRef);v.justMaterialized=true;return v;
  }
  if(admin&&p.section!==undefined){
   if(conference)return conferHistoricalDeliverable(v);
   N(direct,'INCOMPLETE_REQUEST');
   ensurePresentationMaterialized();
   return f4ActivitiesAdministrativeFile_(x,v,directContext(v),documentation);
  }
  N(p.fileDescriptor===undefined&&p.effectRef===undefined&&p.fileRevision===undefined,'VALIDATION_ERROR');
  const details=direct?directContext(v):{};
  if(!direct){
   N(admin||u.personRef.id===x.actor.personId,'AUTHORIZATION_DENIED','OWNER_MISMATCH');
   N(g?.status==='ACTIVE'&&g.mode===v.mode&&g.assignmentRef.id===u.assignmentRef.id&&g.sessionRevision===v.s.revision,'STALE_REVISION','THEME_AUTHORIZATION_CHANGED');
   if(v.mode==='REALIZED')N(g.realizationRef?.id===v.pr.realizationRef.id,'STALE_REVISION');
  }
  const consumes=g?.status==='ACTIVE',grantRef=consumes?{authorizationRef:g.authorizationRef}:{};
  if(direct){
   const rr=!v.historicalPresentation&&(u.thematicRequestRef||M.ref('thematic',M.hash({unit:u.id,cycle:u.cycleRef.id}).slice(0,32))),old=rr?load(rr,true,true):null;
   let before;
   if(v.historicalPresentation){
    const ev=v.pr.provenanceHead&&x.get(M.path(v.pr.provenanceHead)),lit=ev?.literal||{},lt=k=>typeof lit[k]==='string'?lit[k].trim():'',ext=v.pr.documentaryTheme||{},linked=f4HistoricalLinkedPreagendaTheme_(v.pr,v.activity,x.get).docTheme||{};
    before={};
    const prTitle=f4HistoricalPlaceholderTitle_(v.pr,lit)?'':v.pr.title;
    const vals={titleOrObject:linked.titleOrObject||ext.titleOrObject||prTitle||lt('TITULO_APRESENTACAO'),summary:linked.summary||ext.summary,principalAxisRef:linked.principalAxisRef||ext.principalAxisRef||(lt('EIXO_TEMATICO_PRINCIPAL')?{kind:'legacyAxis',id:lt('EIXO_TEMATICO_PRINCIPAL')}:undefined),secondaryAxisRef:linked.secondaryAxisRef||ext.secondaryAxisRef||(lt('EIXO_TEMATICO_SECUNDARIO')?{kind:'legacyAxis',id:lt('EIXO_TEMATICO_SECUNDARIO')}:undefined)};
    for(const [k,val] of Object.entries(vals))if(val&&val.kind!=='NONE')before[k]=val;
   }else{
    before=f4ActivitiesDocumentaryTheme_(u,old,v.pr);
   }
   const content={...before},patch={};
   for(const key of ['titleOrObject','summary','principalAxisRef','secondaryAxisRef']){
    if(p[key]===undefined||p[key]===''||p[key]?.kind==='NONE')continue;
    const value=key.endsWith('Ref')?p[key]:text(p[key],4000);
    N(!before[key]||(key.endsWith('Ref')?before[key].id===value.id:before[key]===value),'HUMAN_DECISION_REQUIRED','EXISTING_THEME_REQUIRES_CHANGE_PROCEDURE');
    if(!before[key]){content[key]=value;patch[key]=value;}
   }
   N(Object.keys(patch).length,'INCOMPLETE_REQUEST','NO_MISSING_THEME_FIELD');
   const cfg=x.config().parameters;
   const resolvedPrincipal=content.principalAxisRef?.kind==='legacyAxis'?null:content.principalAxisRef;
   const resolvedSecondary=content.secondaryAxisRef?.kind==='legacyAxis'?null:content.secondaryAxisRef;
   if(resolvedPrincipal)f4CycleParameters_().axes(cfg,resolvedPrincipal,resolvedSecondary,x.get);
   else if(resolvedSecondary)f4CycleParameters_().axes({...cfg,principalAxisRequired:false},{kind:'NONE',id:'NOT_APPLICABLE'},resolvedSecondary,x.get);
   N(!resolvedSecondary||resolvedSecondary.id!==resolvedPrincipal?.id,'VALIDATION_ERROR','AXIS_DUPLICATE');
   const target=u||v.pr,recorded=audit('THEME_EXTRAORDINARY_SUBMITTED',target,{...grantRef,...details,mode:v.mode,...documentation(content,false),content,patch,predecessorRef:target.lastThemeRegularizationRef||null});
   if(v.historicalPresentation){
    save(p.presentationRef,{...v.pr,documentaryTheme:{...(v.pr.documentaryTheme||{}),...patch},lastThemeRegularizationRef:recorded});
   }else{
    const closed=consumes?{extraordinaryTheme:{...g,status:'CONSUMED',endedAt:M.stamp(now),endOperationId:x.operationId,submissionRef:recorded}}:{};
    if(v.mode==='REALIZED'&&!v.pr)ensurePresentationMaterialized();
    save(p.unitRef,{...v.u,documentaryTheme:{...(v.u.documentaryTheme||{}),...patch},lastThemeRegularizationRef:recorded,...closed});
    // A complete initial scheduled record uses the same clock, queue and quota
    // admission as an ordinary submission. Existing decisions remain immutable.
    if(v.mode==='SCHEDULED'&&!old&&content.titleOrObject&&content.summary&&(content.principalAxisRef||cfg.principalAxisRequired===false)){
     const result=f4ActivitiesThematic_({...x,administrativeRecord:details,p:{unitRef:p.unitRef,...content,principalAxisRef:content.principalAxisRef||{kind:'NONE',id:'NOT_APPLICABLE'},submissionKind:'INITIAL'}}).THEME_SUBMIT();
     return {...result,recordRef:recorded,...(consumes?{authorizationState:'CONSUMED'}:{})};
    }
   }
   return {recordRef:recorded,state:'RECORDED_NOT_APPROVED',...(consumes?{authorizationState:'CONSUMED'}:{})};
  }
  N(p.principalAxisRef&&typeof p.titleOrObject==='string'&&typeof p.summary==='string','INCOMPLETE_REQUEST');
  const cfg=x.config().parameters;f4CycleParameters_().axes(cfg,p.principalAxisRef,p.secondaryAxisRef,x.get);N(!p.secondaryAxisRef||p.secondaryAxisRef.id!==p.principalAxisRef.id,'VALIDATION_ERROR','AXIS_DUPLICATE');const content={titleOrObject:text(p.titleOrObject,4000),summary:text(p.summary,4000),principalAxisRef:p.principalAxisRef,...(p.secondaryAxisRef?{secondaryAxisRef:p.secondaryAxisRef}:{})};
  if(admin)N(p.confirmed===true,'HUMAN_DECISION_REQUIRED');
  const evidence=admin?documentation(content,!direct):{};
  const rr=u.thematicRequestRef||M.ref('thematic',M.hash({unit:u.id,cycle:u.cycleRef.id}).slice(0,32)),old=load(rr,true,true);N(direct&&v.mode==='REALIZED'||!old||!['ANALYSIS','PAUSED','WAITING'].includes(old.workflowState),'CONFLICT','THEME_REVIEW_PENDING');if(direct&&v.mode==='SCHEDULED')N(!old?.acceptedRevisionRef&&old?.workflowState!=='APPROVED'&&!v.pr?.finalConfirmationRef,'HUMAN_DECISION_REQUIRED','APPROVED_THEME_REQUIRES_CHANGE_PROCEDURE');
  const recorded=audit('THEME_EXTRAORDINARY_SUBMITTED',u,{...grantRef,mode:v.mode,submissionChannel:admin?'ADMIN_INSTITUTIONAL':'SELF',...details,...evidence,content});
  const closed=consumes?{extraordinaryTheme:{...g,status:'CONSUMED',endedAt:M.stamp(now),endOperationId:x.operationId,submissionRef:recorded}}:{};
  const grantResult=consumes?{authorizationState:'CONSUMED'}:{};
  // Post-realization is a documentary addendum, never a replacement proposal.
  // Keep the thematic head, accepted revision, quota and realization byte-identical.
  if(v.mode==='REALIZED'){save(p.unitRef,{...u,lastThemeRegularizationRef:recorded,...closed});return {recordRef:recorded,state:'RECORDED_NOT_APPROVED',...grantResult};}
  const t={...old,id:rr.id,unitRef:p.unitRef,personRef:u.personRef,cycleRef:u.cycleRef,principalAxisRef:old?.principalAxisRef||p.principalAxisRef,submittedRevisionRef:{kind:'thematicRevision',id:rr.id,number:(old?.revision||0)+1},workflowState:'ANALYSIS',completeness:'COMPLETE',candidate:{...content,completeAt:M.stamp(now),materiality:old?'UNDECIDED':'INITIAL'},priorityBasis:old?.priorityBasis||{completeAt:M.stamp(now),operationId:x.operationId},priorityCompleteAt:old?.priorityBasis?.completeAt||M.stamp(now),manualDecisionEpoch:(old?.manualDecisionEpoch||0)+1,analysisClock:{state:'MANUAL_ONLY'},clockState:'MANUAL_ONLY',extraordinarySubmission:{mode:v.mode,recordedAt:M.stamp(now),recordRef:recorded,...grantRef}};delete t.nextEvaluationAt;revision(rr,t);save(p.unitRef,{...u,thematicRequestRef:rr,...closed});x.themeQueue?.(t);return {requestRef:rr,state:'ANALYSIS',...grantResult};
 }
 return {THEME_EXTRAORDINARY_AUTHORIZE:authorize,THEME_EXTRAORDINARY_REVOKE:revoke,THEME_REGULARIZE:()=>submit(false),THEME_REGULARIZE_ADMIN:()=>submit(true)};
}

function f4HistoricalPlaceholderTitle_(pr,literal){
 const lt=typeof literal?.TITULO_APRESENTACAO==='string'?literal.TITULO_APRESENTACAO.trim():'';
 if(lt)return false;
 const t=typeof pr?.title==='string'?pr.title.trim():'';
 if(!t)return false;
 return t.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'')==='apresentacao de membro';
}
function f4HistoricalLinkedPreagendaTheme_(pr,activity,get){
 if(!pr||!activity?.presentationSessionRef||!get)return {};
 const M=f4ActivitiesModel_(),s=get(M.path(activity.presentationSessionRef));
 if(!s||!Array.isArray(s.slots))return {};
 const prPersonId=pr.personRef?.resolution==='RESOLVED'?pr.personRef.ref?.id:null;
 for(const sl of s.slots){
  const u=sl?.unitRef&&get(M.path(sl.unitRef));
  if(!u||u.presentationRef)continue;
  const b=u.preAgendaBasisRef&&get(M.path(u.preAgendaBasisRef));
  if(!(b?.kind==='HISTORICAL_PREAGENDA'&&b.presentationRef?.id===pr.id||prPersonId&&u.personRef?.id===prPersonId))continue;
  const t=u.thematicRequestRef&&get(M.path(u.thematicRequestRef));
  return {unit:u,theme:t,docTheme:f4ActivitiesDocumentaryTheme_(u,t,null)};
 }
 return {};
}

// Documentary complements fill gaps only; accepted/presented content wins.
function f4ActivitiesDocumentaryTheme_(unit,theme,presentation){
 const candidate=theme?.candidate||{},extra=unit?.documentaryTheme||{},out={};
 const values={titleOrObject:candidate.titleOrObject||presentation?.title||extra.titleOrObject,summary:candidate.summary||extra.summary,principalAxisRef:candidate.principalAxisRef||theme?.principalAxisRef||extra.principalAxisRef,secondaryAxisRef:candidate.secondaryAxisRef||theme?.secondaryAxisRef||extra.secondaryAxisRef};
 for(const [key,value] of Object.entries(values))if(value&&value.kind!=='NONE')out[key]=value;
 return out;
}

function f4ActivitiesAdministrativeFile_(x,v,record,documentation){
 const {M,N,p}=x,{u,pr}=v,photo=p.section==='PHOTO',hist=!!v.historicalPresentation,histMat=!photo&&hist;
 N(photo||p.section==='MATERIAL','VALIDATION_ERROR');
 if(hist){
  N(pr&&pr.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity&&!pr.materialRequirementRef,'UNRESOLVED_DEPENDENCY','CANONICAL_PRESENTATION_REQUIRED');
 }else{
  N(pr&&pr.unitRef?.id===u.id&&pr.personRef?.id===u.personRef.id&&pr.cycleRef?.id===u.cycleRef.id,'UNRESOLVED_DEPENDENCY','CANONICAL_PRESENTATION_REQUIRED');
 }
 N(!['titleOrObject','summary','principalAxisRef','secondaryAxisRef'].some(k=>k in p),'VALIDATION_ERROR');
 N(!!p.fileDescriptor!==!!p.effectRef&&Number.isSafeInteger(p.fileRevision),'VALIDATION_ERROR');
 const rq=!photo&&!hist&&pr.materialRequirementRef&&x.load(pr.materialRequirementRef,true);
 const cfgReq=!photo&&hist&&x.config()?.parameters?.ordinaryMaterialRequirementRef&&x.load(x.config().parameters.ordinaryMaterialRequirementRef);
 const policyRef=photo?f4ActivitiesPhotoPolicy_(x.get,pr,x.cycleRef).ref:(histMat?cfgReq?.uploadPolicyRef:rq?.uploadPolicyRef);
 const policy=policyRef&&x.load(policyRef);
 N(policy?.approved&&policy.active&&policy.workspace?.enabled,'CONFIG_CAPABILITY_DISABLED');
 if(photo)N(policy.allowBoardUpload===true,'AUTHORIZATION_DENIED');
 else if(histMat){
  const ev=pr.provenanceHead&&x.get(M.path(pr.provenanceHead)),link=typeof ev?.literal?.LINK_MATERIAL_APRESENTACAO==='string'?ev.literal.LINK_MATERIAL_APRESENTACAO.trim():'';
  N(!pr.documentaryMaterial&&!link,'INVALID_STATE_TRANSITION','MATERIAL_REQUIRES_SEPARATE_PROCEDURE');
 }else N(rq?.presentationRef?.id===pr.id&&rq.personRef?.id===u.personRef.id&&!rq.currentRegularizationRef&&!rq.currentSubmissionRef&&!rq.openCorrectionCount&&!(rq.receiptRefs||[]).length,'INVALID_STATE_TRANSITION','MATERIAL_REQUIRES_SEPARATE_PROCEDURE');
 const proof=p.effectRef&&x.load(p.effectRef,true);
 N(photo?!pr.photo&&p.fileRevision===0:histMat?(pr.documentaryMaterial?.revision||0)===p.fileRevision:(rq.revision===p.fileRevision||v.justMaterialized===true&&p.fileRevision===0||proof?.details?.administrativeRegistration?.fileRevision===0&&rq.revision===1&&rq.originRef?.operationId===proof.createdByOperation),'STALE_REVISION','DOCUMENT_CHANGED');
 const descriptor=p.fileDescriptor||proof?.details?.fileDescriptor;
 N(descriptor,'UNRESOLVED_DEPENDENCY');
 const evidence=documentation(descriptor,true);
 const prRef=hist?p.presentationRef:u.presentationRef,targetKey=hist?{presentationRef:p.presentationRef}:{unitRef:p.unitRef};
 const intentHash=M.hash({section:p.section,...targetKey,fileRevision:p.fileRevision,reason:record.reason,evidence:p.institutionalEvidence,descriptor});
 const registration={...record,...evidence,section:p.section,mode:v.mode,...targetKey,...(histMat?{historicalPresentation:true}:{})};
 const context={...x,administrativeRecord:registration,p:{presentationRef:prRef,...(!photo&&!hist?{requirementRevisionRef:rq.currentRevisionRef}:{})}};
 if(!proof){
  const f=p.fileDescriptor;
  const extension=String(f.name).split('.').pop().toLowerCase();
  const mime={pdf:'application/pdf',ppt:'application/vnd.ms-powerpoint',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',odp:'application/vnd.oasis.opendocument.presentation'}[extension];
  N((photo||mime&&mime===f.mime)&&policy.workspace.mimeTypes.includes(f.mime)&&f.size<=policy.workspace.maximumBytes&&/^[a-f0-9]{64}$/.test(f.sha256),'VALIDATION_ERROR','UPLOAD_POLICY');
  context.p.fileDescriptor=f;
  context.emit=(kind,target,pol,details)=>x.emit(kind,target,pol,{...details,administrativeRegistration:{...targetKey,fileRevision:p.fileRevision,section:p.section,intentHash,...(histMat?{historicalPresentation:true}:{})}});
  if(photo)return {...f4ActivitiesPhotoCommands_(context).PHOTO_UPLOAD_REQUEST(),provider:f4ActivitiesFileStorage_().configured(policy)};
  if(histMat){const er=context.emit(f4ActivitiesFileStorage_().effect(policy),prRef,policyRef,{fileDescriptor:f,historicalPresentation:true,cycleRef:x.cycleRef});return {effectRef:er,provider:f4ActivitiesFileStorage_().configured(policy)};}
  return {...f4ActivitiesJobs_(context).ARTIFACT_UPLOAD_REQUEST(),provider:f4ActivitiesFileStorage_().configured(policy)};
 }
 N(p.effectRef.kind==='outbox'&&proof.actor?.uid===x.actor.uid&&proof.authorityBasis?.functionBasis?.functionId===x.authorityBasis.functionBasis.functionId&&proof.details?.administrativeRegistration?.intentHash===intentHash&&proof.policyRef?.id===policyRef.id&&proof.policyRevision===policy.revision&&proof.status==='CONFIRMED'&&proof.targetRef?.id===pr.id,'AUTHORIZATION_DENIED','ADMIN_UPLOAD_CONTEXT');
 const artifact=x.load(proof.artifactRef);
 N(f4ActivitiesFileStorage_().isArtifact(artifact)&&artifact.accessClass==='PRIVATE'&&artifact.objectId===proof.workspaceReservation?.fileId&&artifact.sha256===descriptor.sha256,'UNRESOLVED_DEPENDENCY','UPLOAD_PROOF');
 context.p.notes=record.reason;
 if(photo){context.p.effectRef=p.effectRef;return f4ActivitiesPhotoCommands_(context).PHOTO_SUBMIT();}
 if(histMat){
  N(!proof.documentaryMaterialSubmitted,'INVALID_STATE_TRANSITION','UPLOAD_ALREADY_SUBMITTED');
  x.save(p.effectRef,{...proof,documentaryMaterialSubmitted:true});
  const rec=x.event('flow',{kind:'THEME_EXTRAORDINARY_SUBMITTED',mode:v.mode,personRef:pr.personRef.ref,presentationRef:prRef,activityRef:pr.activityRef.ref,cycleRef:x.cycleRef,actor:x.actor,recordedAt:M.stamp(x.now),operationId:x.operationId,section:'MATERIAL',reason:record.reason,artifactRef:proof.artifactRef,effectRef:p.effectRef,...evidence});
  x.revision(prRef,{...pr,documentaryMaterial:{artifactRef:proof.artifactRef,effectRef:p.effectRef,revision:1,state:'RECORDED_NOT_APPROVED',submittedAt:M.stamp(x.now),submittedBy:x.actor.personRef,notes:record.reason,administrativeRegistration:registration,recordRef:rec}});
  return {artifactRef:proof.artifactRef,effectRef:p.effectRef,recordRef:rec,state:'RECORDED_NOT_APPROVED'};
 }
 const items=[{ref:proof.artifactRef}],manifestRef=M.ref('policy','upl_'+p.effectRef.id);
 N(!x.load(manifestRef,false,true),'CONFLICT');
 x.save(manifestRef,f4ActivitiesUploadManifest_(M,manifestRef,items,proof,p.effectRef));
 context.p.artifactLinkManifestRef=manifestRef;context.p.trustedUploadReceiptRef=p.effectRef;
 return f4ActivitiesMaterials_(context).MATERIAL_SUBMIT();
}
