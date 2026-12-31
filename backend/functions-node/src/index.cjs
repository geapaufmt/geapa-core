'use strict';
if(process.env.GEAPA_RUNTIME==='EMULATOR')require('./local-network.cjs');
const {onRequest}=require('firebase-functions/v2/https');
const {handler}=require('./http.cjs');
const {runtime}=require('./runtime.cjs');
const {execute}=require('./executor.cjs');
const {SERVICE_ACCOUNT}=require('./environment.cjs');
const {recoverProjection}=require('./projection-recovery.cjs');
const {readAct}=require('./act-readers.cjs');
const projectionEnabled=process.env.GEAPA_PROJECTION_RECOVERY_ENABLED==='true';
const actions=[...(process.env.GEAPA_ACT_FLOWS_ENABLED==='true'?['flowRoute','flowPreview','flowPrepare','flowPortalPrepare']:[]),'prepare','execute','status','recover',...(process.env.GEAPA_ACTIVITY_COMMANDS_ENABLED==='true'?['preview','activityRoute']:[]),...(projectionEnabled?['projectionRecover','projectionStatus']:[])];
if(process.env.GEAPA_ACT_READERS_ENABLED==='true')actions.push('actRead');
if(process.env.GEAPA_ACT_WORKSPACE_ENABLED==='true')actions.push('workspaceDownload');
if(process.env.GEAPA_ACT_STORAGE_ENABLED==='true')actions.push('storageStart','storageStatus','storageChunk','storageFinalize','storageDownload','storageNotice');
if(process.env.GEAPA_MEMBERS_ENABLED==='true')actions.push('memberRegistrationApproval','memberInspectRga','memberCourseCatalogPreview','memberCourseCatalogExecute','memberCourseCatalogStatus','memberPrepare','memberExecute','memberStatus','memberRecover','memberEnrollmentOpen','memberEnrollmentRead','memberEnrollmentPrepare');
if(process.env.GEAPA_MEMBERS_ENABLED==='true'&&!require('./environment.cjs').PRODUCTION)actions.push('memberLegacyRegistrationStatus');
// Endpoint may be deployed inert; the canonical control and distinct policy gate every call.
actions.push('editorialPreview','editorialExecute','editorialStatus','editorialMediaTransfer','editorialMediaFinalize','editorialMediaAsset','institutionalRegistryPreview','institutionalRegistryExecute','institutionalRegistryStatus','institutionalNormPreview','institutionalNormExecute','institutionalNormStatus','institutionalNormAttachment','institutionalGovernanceAttachment','institutionalGovernanceDocument','institutionalGovernancePreview','institutionalGovernanceExecute','institutionalGovernanceStatus','institutionalParameterPreview','institutionalParameterExecute','institutionalParameterStatus','institutionalPreview','institutionalExecute','institutionalStatus','institutionalVisibilityPreview','institutionalVisibilityExecute','institutionalVisibilityStatus','documentManifestationStatus','documentManifestationRecord','documentManifestationHistory','documentManifestationSummary','documentManifestationAttachment','privacySelfSummary','privacySelfPreferenceUpdate','privacySelfImageManifestationRecord','privacySelfPresentationAvailabilityRevoke','privacySelfExport','privacyGovSelfRequestList','privacyGovSelfRequestSubmit','privacyGovAdminSummary','privacyGovRequestCreate','privacyGovRequestUpdate','privacyGovIncidentCreate','privacyGovIncidentUpdate','permissionsPreview','permissionsExecute','permissionsStatus','permissionsRead','communicationQuery','communicationCommand');
if(process.env.GEAPA_MEMBERS_ENABLED==='true')actions.push(...require('./member-binding-admin.cjs').actions);
const routeDispatch=options=>options.body.action.startsWith('communication')?require('./communications.cjs').communications(options):options.body.action.startsWith('permissions')?require('./member-permissions.cjs').managePermissions(options):options.body.action.startsWith('privacyGov')?require('./privacy-governance.cjs').handlePrivacyGovernance(options):options.body.action.startsWith('privacySelf')?require('./privacy-self.cjs').handlePrivacySelf(options):options.body.action.startsWith('documentManifestation')?require('./document-manifestations.cjs').handleManifestations(options):options.body.action.startsWith('editorialMedia')?require('./editorial-media.cjs').handleMedia(options):options.body.action.startsWith('editorial')?require('./editorial-commands.cjs').manageEditorial(options):options.body.action.startsWith('memberCourseCatalog')?require('./member-course-catalog.cjs').manageMemberCourseCatalog(options):options.body.action.startsWith('memberBinding')?require('./member-binding-admin.cjs').bindingAdmin(options):options.body.action.startsWith('institutionalRegistry')?require('./institutional-registry.cjs').manageInstitutionalRegistry(options):options.body.action.startsWith('institutionalNorm')?require('./institutional-norms.cjs').manageNorms(options):options.body.action.startsWith('institutionalGovernance')?require('./institutional-governance.cjs').editGovernance(options):options.body.action.startsWith('institutionalParameter')?require('./institutional-parameters.cjs').changeInstitutionalParameter(options):options.body.action.startsWith('institutionalVisibility')?require('./institutional-visibility.cjs').changeInstitutionalVisibility(options):options.body.action.startsWith('institutional')?require('./institutional-edit.cjs').editInstitutional(options):options.body.action.startsWith('member')?require('./member-executor.cjs').executeMember(options):options.body.action==='storageNotice'?require('./storage-notice.cjs').acknowledge(options):options.body.action==='storageDownload'?require('./storage-download.cjs').download(options):options.body.action.startsWith('storage')?require('./storage-transfer.cjs').transfer(options):options.body.action==='workspaceDownload'?require('./workspace-download.cjs').download(options):options.body.action==='actRead'?readAct(options):options.body.action.startsWith('projection')?recoverProjection(options):execute(options);
const dispatch=async options=>{const gate=await require('./document-manifestations.cjs').enforceAccessGate(options);return routeDispatch({...options,gateRecheck:gate?.recheck});};
exports[require('./runtime-profile.cjs').profile.functionName]=onRequest({region:'southamerica-east1',memory:'512MiB',cpu:1,minInstances:0,maxInstances:2,concurrency:2,timeoutSeconds:120,serviceAccount:SERVICE_ACCOUNT,invoker:'public',cors:false},handler({runtime,execute:dispatch,actions}));

// Separate authenticated scheduler, absent unless explicitly enabled in the
// deployment manifest. Browser credentials cannot invoke this system executor.
// When both Board and Norm automations are enabled, they share the same
// scheduled trigger while preserving strict domain, store, control, and lease isolation.
const boardAutomationEnabled=process.env.GEAPA_BOARD_AUTOMATION_ENABLED==='true';
const normAutomationEnabled=process.env.GEAPA_NORM_AUTOMATION_ENABLED==='true';
const minuteAutomationEnabled=process.env.GEAPA_MINUTE_AUTOMATION_ENABLED==='true';
if(boardAutomationEnabled){
 const {onSchedule}=require('firebase-functions/v2/scheduler');
 exports[require('./runtime-profile.cjs').profile.functionName+'BoardConsequences']=onSchedule({schedule:'every 1 minutes',region:'southamerica-east1',memory:'512MiB',cpu:1,maxInstances:1,concurrency:1,timeoutSeconds:120,serviceAccount:SERVICE_ACCOUNT,retryCount:0},async()=>{
  const deps=await runtime();
  try{
   const results=await require('./board-automation.cjs').runDue(deps);
   console.info(JSON.stringify({event:'BOARD_AUTOMATIC_CYCLE',checked:results.length,blocked:results.filter(r=>r.state==='BLOCKED').map(r=>r.code)}));
  }catch(e){
   console.error(JSON.stringify({event:'BOARD_AUTOMATIC_CYCLE_ERROR',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'}));
  }
  if(normAutomationEnabled){
   try{
    const normResults=await require('./norm-automation.cjs').runDue(deps);
    console.info(JSON.stringify({event:'NORM_AUTOMATIC_PUBLICATION_CYCLE',checked:normResults.length,blocked:normResults.filter(r=>r.state==='BLOCKED').map(r=>r.code)}));
   }catch(e){
    console.error(JSON.stringify({event:'NORM_AUTOMATIC_PUBLICATION_ERROR',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'}));
   }
  }
  if(minuteAutomationEnabled&&Math.floor(Date.now()/60000)%15===0){
   try{
    const minResults=await require('./minute-automation.cjs').runDue(deps);
    console.info(JSON.stringify({event:'MINUTE_AUTOMATIC_ARCHIVE_CYCLE',checked:minResults.length,blocked:minResults.filter(r=>r.state==='BLOCKED').map(r=>r.code)}));
   }catch(e){
    console.error(JSON.stringify({event:'MINUTE_AUTOMATIC_ARCHIVE_ERROR',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'}));
   }
  }
 });
}else if(normAutomationEnabled){
 const {onSchedule}=require('firebase-functions/v2/scheduler');
 exports[require('./runtime-profile.cjs').profile.functionName+'NormPublication']=onSchedule({schedule:'every 5 minutes',region:'southamerica-east1',memory:'512MiB',cpu:1,maxInstances:1,concurrency:1,timeoutSeconds:120,serviceAccount:SERVICE_ACCOUNT,retryCount:0},async()=>{
  const deps=await runtime();
  try{
   const results=await require('./norm-automation.cjs').runDue(deps);
   console.info(JSON.stringify({event:'NORM_AUTOMATIC_PUBLICATION_CYCLE',checked:results.length,blocked:results.filter(r=>r.state==='BLOCKED').map(r=>r.code)}));
  }catch(e){
   console.error(JSON.stringify({event:'NORM_AUTOMATIC_PUBLICATION_ERROR',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'}));
  }
  if(minuteAutomationEnabled&&Math.floor(Date.now()/60000)%15===0){
   try{
    const minResults=await require('./minute-automation.cjs').runDue(deps);
    console.info(JSON.stringify({event:'MINUTE_AUTOMATIC_ARCHIVE_CYCLE',checked:minResults.length,blocked:minResults.filter(r=>r.state==='BLOCKED').map(r=>r.code)}));
   }catch(e){
    console.error(JSON.stringify({event:'MINUTE_AUTOMATIC_ARCHIVE_ERROR',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'}));
   }
  }
 });
}if(minuteAutomationEnabled){
 const {onSchedule}=require('firebase-functions/v2/scheduler');
 if(!boardAutomationEnabled&&!normAutomationEnabled){
  exports[require('./runtime-profile.cjs').profile.functionName+'MinuteAutoArchive']=onSchedule({schedule:'every 15 minutes',region:'southamerica-east1',memory:'512MiB',cpu:1,maxInstances:1,concurrency:1,timeoutSeconds:120,serviceAccount:SERVICE_ACCOUNT,retryCount:0},async()=>{
   const results=await require('./minute-automation.cjs').runDue(await runtime());
   console.info(JSON.stringify({event:'MINUTE_AUTOMATIC_ARCHIVE_CYCLE',checked:results.length,blocked:results.filter(r=>r.state==='BLOCKED').map(r=>r.code)}));
  });
 }
}
// Separate communications scheduler, inert unless GEAPA_COMMUNICATIONS_SCHEDULER_ENABLED === 'true'.
// Runs due scheduled announcements (when control is enabled) AND essential jobOutbox reconciliation
// (even when Central control is disabled) with strict concurrency, single-instance, zero-retry bounds.
const communicationsSchedulerEnabled=process.env.GEAPA_COMMUNICATIONS_SCHEDULER_ENABLED==='true';
if(communicationsSchedulerEnabled){
 const {onSchedule}=require('firebase-functions/v2/scheduler');
 exports[require('./runtime-profile.cjs').profile.functionName+'CommunicationsRunDue']=onSchedule({schedule:'every 5 minutes',region:'southamerica-east1',memory:'512MiB',cpu:1,maxInstances:1,concurrency:1,timeoutSeconds:120,serviceAccount:SERVICE_ACCOUNT,retryCount:0},async()=>{
  const deps=await runtime();
  try{
   const results=await require('./communications.cjs').runDue(deps.db,{maxItemsPerTick:25,maxBatchesPerJob:10,maxFailures:3});
   console.info(JSON.stringify({event:'COMMUNICATIONS_RUN_DUE_CYCLE',checked:results.length,blocked:results.filter(r=>r.state==='BLOCKED'||r.state==='PARTIALLY_COMPLETED_BLOCKED').map(r=>r.code||r.state)}));
  }catch(e){
   console.error(JSON.stringify({event:'COMMUNICATIONS_RUN_DUE_ERROR',code:/^[A-Z0-9_]{3,80}$/.test(e.code||'')?e.code:'INTERNAL_ERROR'}));
  }
 });
}

