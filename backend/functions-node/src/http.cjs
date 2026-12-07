'use strict';
const {fence,fail}=require('./environment.cjs');
const {resolveCanonicalRoute,resolveCanonicalCommandType,OPERATION_ACTIONS}=require('./canonical-catalogs.cjs');
const PROFILE=require('./runtime-profile.cjs').profile,ORIGIN=PROFILE.origin,ENVIRONMENT=PROFILE.environment,COMPONENT=ENVIRONMENT==='PROD'?'geapa-command-prod':'geapa-command-dev-pilot';
const METRIC_KEYS=['reads','writes','sdkCalls','transactionAttempts','totalMs','authMs','authCalls','prepareMs','previewMs','admissionMs','reserveMs','claimMs','statusMs','publishMs','firestoreMs','discoveryRounds','queryAttempts','queryCalls','queryFailures','emptyQueries','finalizeMs','projectionMs','dependencyCount','appCheckMs','controlReads','controlSdkCalls'];
function viewTypeOf(v){if(typeof v!=='string'||!v)return null;if(['activities','cycles_catalog','activities_unclassified','frequency'].includes(v))return v;if(/^activities_cycle_[A-Za-z0-9_-]{1,128}$/.test(v))return 'activities_cycle';if(/^activity_[A-Za-z0-9_-]{1,128}$/.test(v))return 'activity';return 'UNKNOWN';}
function safeOpId(v){return typeof v==='string'&&/^[a-f0-9]{32}$/.test(v)?v:null;}
function safeDiscovery(v){
 if(!v||!Number.isSafeInteger(v.rounds)||v.rounds<0||v.rounds>600||!Array.isArray(v.trace))return null;
 const keys=['round','newDocuments','newQueries','cachedDocuments','cachedQueries'];
 return {rounds:v.rounds,trace:v.trace.slice(0,16).filter(r=>r&&keys.every(k=>Number.isSafeInteger(r[k])&&r[k]>=0&&r[k]<=10000)).map(r=>Object.fromEntries(keys.map(k=>[k,r[k]])))};
}
function payload(value,depth=0){
 if(depth>20)fail('COMMAND_PAYLOAD_INVALID');
 if(value&&typeof value==='object'){
  if(!Array.isArray(value)&&Object.getPrototypeOf(value)!==Object.prototype)fail('COMMAND_PAYLOAD_INVALID');
  for(const [k,v]of Object.entries(value)){if(['__proto__','constructor','prototype'].includes(k))fail('COMMAND_PAYLOAD_INVALID');payload(v,depth+1);}
 }else if(!['string','number','boolean'].includes(typeof value)&&value!==null||typeof value==='number'&&!Number.isFinite(value))fail('COMMAND_PAYLOAD_INVALID');
}
const codes=new Set(['PUBLIC_URL_CORRESPONDENCE_CONFLICT','PRESIDENTIAL_SUBSTITUTION_REQUIRED','MINUTES_REQUIRED','CONFERENCE_EXPIRED','CONFERENCE_NOT_ELAPSED','SELF_CONTESTATION_DENIED','UPDATE_CONFLICT_ACTIVE','CONTESTATION_OPEN','INSTRUMENT_REVOKED','ADMISSION_APPROVAL_REQUIRED','ADMISSION_APPROVAL_INACTIVE','ADMISSION_APPROVAL_AMBIGUOUS','ADMISSION_CATEGORY_INVALID','REGISTRATION_IDENTITY_CONFLICT','DECISION_AFTER_FUNCTION_END','TARGET_FUNCTION_EXPIRED','BINDING_CONFLICT','BINDING_VERIFICATION_EXPIRED','BINDING_EVIDENCE_REQUIRED','BINDING_ACCOUNT_NOT_FOUND','BINDING_ACCOUNT_DISABLED','BINDING_EMAIL_UNVERIFIED','BINDING_GOOGLE_REQUIRED','BINDING_ACCOUNT_CHANGED','M1_OCCUPATION_INVALID','CANONICAL_OCCUPATION_PROCEDURE_REQUIRED','M1_GOVERNANCE_AMBIGUOUS','M1_GOVERNANCE_INTERVAL','RESOURCE_NOT_FOUND','NOTICE_EVIDENCE_INVALID','DEFENSE_PROCESS_BASIS_REQUIRED','NOTICE_EVIDENCE_UNVERIFIED','ELECTRONIC_FORMALIZATION_REQUIRED','MEETING_REQUIRED','PROCEDURE_NOT_APPROVED','M13_ACT_INVALID','TENURE_EVIDENCE_REQUIRED','TENURE_LIMIT_EXCEEDED','FUNCTION_EXCLUSIVITY_CONFLICT','ELECTRONIC_PROCEDURE_NORMATIVE_ENABLEMENT_REQUIRED','ART33_SPECIFIC_EXCEPTION_REQUIRED','COMMUNICATION_TO_EFFECTIVE_MEMBERS_REQUIRED','BOARD_NOT_CURRENT','TARGET_FUNCTION_INVALID','ELECTIVE_ROLE_PROTECTED','MEMBER_NOT_ELIGIBLE','TERM_OUTSIDE_BOARD','EXTENSION_INVALID','NOTICE_PERIOD_REQUIRED','RESPONSIBLE_DIRECTOR_INVALID','DEFENSE_PERIOD_REQUIRED','PRESIDENT_REQUIRED','SELF_REQUIRED','PROCEDURE_IMMUTABLE','CONTENT_VERSION_CONFLICT','DEFENSE_INVALID','DEFENSE_OR_CONSENT_PENDING','VOTING_CLOSED','NOT_ELECTOR','PROCEDURE_STATE_INVALID','VOTING_STILL_OPEN','MEETING_OUTSIDE_BOARD','BOARD_COMPOSITION_UNAVAILABLE','MEETING_TIME_INVALID','MINUTE_IMMUTABLE','COMPOSITION_MISMATCH','RECTIFICATION_SOURCE_INVALID','MINUTE_STATE_INVALID','COMPOSITION_CHANGED','MANIFESTATIONS_PENDING','NOT_MEETING_DIRECTOR','ABSENT_SIGNATURE_DENIED','PRESENT_REQUIRES_SIGNATURE','DUPLICATE_MANIFESTATION','CORRECTION_EXCERPT_REQUIRED','MINUTE_NUMBER_DUPLICATE','FUNCTION_EXPIRED','LEASE_LOST','SERVICE_UNAVAILABLE','DOCUMENTARY_EVIDENCE_REQUIRED','DOCUMENTARY_MODALITY_INVALID','DOCUMENTARY_DATE_INVALID','DOCUMENTARY_RELATION_DUPLICATE','NORMATIVE_VERSION_CONFLICT','DOCUMENT_FILE_LIMIT','DOCUMENT_FILE_SCOPE_INVALID','DOCUMENT_FILE_INVALID','DOCUMENT_FILE_DUPLICATE','DOCUMENT_IMAGE_CAPTION_REQUIRED','DOMAIN_STATE_INVALID','WORKSPACE_IDENTITY_NOT_CONFIGURED','NOT_FOUND','UNRESOLVED_DEPENDENCY','CONFIG_CAPABILITY_DISABLED','SCOPE_TOO_LARGE','AUTH_BINDING_INVALID','ACCESS_REVOKED','AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','CAPABILITY_REQUIRED','SCOPE_INVALID','REVISION_CONFLICT','STALE_REVISION','OPERATION_CONFLICT','VALIDATION_ERROR','SCHEMA_INVALID','COMMAND_TYPE_INVALID','COMMAND_PAYLOAD_INVALID','RECONCILIATION_REQUIRED','DESTINATION_INVALID','PILOT_DISABLED','PILOT_DRAINING','PILOT_RESOURCE_DENIED','PILOT_FIELD_DENIED','PILOT_WRITE_DENIED','EXECUTOR_FENCE_CONFLICT','PILOT_LIMIT_REACHED','APP_CHECK_REQUIRED','APP_CHECK_INVALID','ORIGIN_DENIED','INVALID_STATE_TRANSITION','DEADLINE_VIOLATION','HUMAN_DECISION_REQUIRED','INCOMPLETE_REQUEST','CONFLICT','ACTIVITY_REVIEW_LOCKED','LEVEL3_AUTHORIZATION_REQUIRED','FIELD_PROTECTED_LEVEL4','PROPOSAL_INVALIDATED']);
function handler({runtime,execute,log=console.info,actions=['prepare','execute','status','recover']}){
 return async(req,res)=>{
  const started=performance.now(),correlationId=require('node:crypto').randomUUID(),telemetry={};let code='OK',internalCode=null,preparationStage=null,httpStatus=200,metrics={},readDiscovery=null,commandType=null,operationId=null,result=null;
  const action=actions.includes(req.body?.action)?req.body.action:null;
  const governanceRead=action==='actRead'&&req.body?.request?.route==='/admin/gestao-institucional'&&req.body?.request?.params?.section==='governance';
  let route=action?resolveCanonicalRoute(action,req.body?.request?.route,false):null;
  if(action)commandType=resolveCanonicalCommandType(req.body?.request?.commandType);
  const viewType=action&&['projectionRecover','projectionStatus'].includes(action)?viewTypeOf(req.body?.request?.viewId):null;
  res.set('X-GEAPA-Correlation-ID',correlationId);
  res.set('Cache-Control','no-store');res.set('Vary','Origin');res.set('X-Content-Type-Options','nosniff');
  try{
   fence();const origin=req.headers.origin;
   if(origin!==undefined&&origin!==ORIGIN)fail('ORIGIN_DENIED');
   if(origin)res.set('Access-Control-Allow-Origin',ORIGIN);
   if(req.method==='OPTIONS'){
    const headers=(req.headers['access-control-request-headers']||'').toLowerCase().split(',').map(s=>s.trim()).filter(Boolean);
    if(!origin||req.headers['access-control-request-method']!=='POST'||headers.some(x=>!['authorization','content-type','x-firebase-appcheck'].includes(x)))fail('ORIGIN_DENIED');
    res.set('Access-Control-Allow-Methods','POST');res.set('Access-Control-Allow-Headers','Authorization, Content-Type, X-Firebase-AppCheck');res.set('Access-Control-Max-Age','300');httpStatus=204;return res.status(204).send('');
   }
   if(req.method!=='POST'){httpStatus=405;code='COMMAND_TYPE_INVALID';return res.status(405).json({error:{code:'COMMAND_TYPE_INVALID'}});}
   const minuteInput=['institutionalGovernancePreview','institutionalGovernanceExecute'].includes(req.body?.action)&&actions.includes(req.body.action)&&req.body?.request?.input?.minutes;
   const documentInput=(['institutionalGovernancePreview','institutionalGovernanceExecute'].includes(req.body?.action)&&actions.includes(req.body.action)&&Array.isArray(req.body?.request?.input?.attachments))||(['institutionalNormPreview','institutionalNormExecute'].includes(req.body?.action)&&actions.includes(req.body.action));
   const mediaChunkInput=req.body?.action==='editorialMediaTransfer'&&actions.includes('editorialMediaTransfer');
   const mediaFinalInput=req.body?.action==='editorialMediaFinalize'&&actions.includes('editorialMediaFinalize');
   const maximum=documentInput?8388608+524288:req.body?.action==='storageChunk'&&actions.includes('storageChunk')?Math.ceil(4*1024*1024/3)*4+4096:mediaChunkInput?1048576:mediaFinalInput?786432:minuteInput?393216:65536;
   if(!/^application\/json(?:\s*;\s*charset=utf-8)?$/i.test(req.headers['content-type']||'')||req.headers['content-encoding']&&req.headers['content-encoding']!=='identity'||(req.rawBody?.length||0)>maximum||Buffer.byteLength(JSON.stringify(req.body||{}))>maximum)fail('COMMAND_PAYLOAD_INVALID');
   payload(req.body);if(!req.body||Array.isArray(req.body)||!actions.includes(req.body.action)||!req.body.request||Array.isArray(req.body.request))fail('COMMAND_PAYLOAD_INVALID');
   const m=/^Bearer ([^\s]+)$/.exec(req.headers.authorization||'');if(!m)fail('AUTH_BINDING_INVALID');
   if(req.headers['x-firebase-appcheck']&&String(req.headers['x-firebase-appcheck']).length>16000)fail('APP_CHECK_INVALID');
   const deps=await runtime();result=await execute({...deps,token:m[1],body:req.body,origin,appCheckToken:req.headers['x-firebase-appcheck'],telemetry});
   if(governanceRead)readDiscovery=safeDiscovery(result.readDiscovery);
   const verifiedRoute=resolveCanonicalRoute(action,telemetry.route||result?.route,true);if(verifiedRoute)route=verifiedRoute;
   const resCmd=resolveCanonicalCommandType(telemetry.commandType||result?.request?.commandType||result?.key?.commandType);if(resCmd)commandType=resCmd;
   operationId=safeOpId(telemetry.operationId)||safeOpId(result?.key?.operationId)||safeOpId(result?.request?.operationId);
   if(Array.isArray(result?.request?.target?.expected)&&telemetry.dependencyCount===undefined)telemetry.dependencyCount=result.request.target.expected.length;
   Object.assign(telemetry,result?.metrics||{});return res.json(result);
  }catch(e){preparationStage=['ROSTER_DISCOVERY','COMMAND_PREPARATION'].includes(e.preparationStage)?e.preparationStage:null;if(governanceRead)readDiscovery=safeDiscovery(e.readDiscovery);internalCode=['ROSTER_DISCOVERY_LIMIT','ATTENDANCE_ROSTER_LIMIT','GUEST_ROSTER_LIMIT','PREPARATION_DEPENDENCIES','READ_BUDGET'].includes(e.reasonCode)?e.reasonCode:['READ_DISCOVERY_LIMIT','QUERY_NOT_IN_PILOT','M1_SOURCE_MISSING'].includes(e.code)?e.code:Number.isInteger(e.code)&&e.code>=0&&e.code<=16?'SDK_'+e.code:null;code=codes.has(e.code)?e.code:'RECONCILIATION_REQUIRED';httpStatus=code==='NOT_FOUND'?404:code==='UNRESOLVED_DEPENDENCY'?422:code==='AUTH_BINDING_INVALID'?401:code.includes('CONFLICT')||code==='STALE_REVISION'||code==='PROPOSAL_INVALIDATED'?409:['RECONCILIATION_REQUIRED','SERVICE_UNAVAILABLE'].includes(code)?503:403;return res.status(httpStatus).json({error:{code,...(governanceRead?{correlationId}:{})}});
  }finally{
   // Telemetry serialization/logging must remain isolated and never affect responses, receipts, or promises.
   try{
    const finalRoute=resolveCanonicalRoute(action,telemetry.route,true)||route;
    const finalCmd=resolveCanonicalCommandType(telemetry.commandType)||commandType;
    const finalOpId=operationId||safeOpId(telemetry.operationId)||(action&&OPERATION_ACTIONS.has(action)?safeOpId(req.body?.request?.operationId):null);
    metrics=Object.fromEntries(Object.entries(telemetry).filter(([k,v])=>METRIC_KEYS.includes(k)&&Number.isFinite(v)));
    // No request payloads, raw errors, headers, credentials, names or email in logs.
    log(JSON.stringify({component:COMPONENT,environment:ENVIRONMENT,httpStatus,code,internalCode,preparationStage,action,...(finalRoute?{route:finalRoute}:{}),...(finalCmd?{commandType:finalCmd}:{}),...(viewType?{viewType}:{}),correlationId,...(governanceRead?{route:'/admin/gestao-institucional',section:'governance',readDiscovery}:{}),metrics,durationMs:Math.round(performance.now()-started),operationId:finalOpId,revision:process.env.K_REVISION||'emulator'}));
   }catch{}
  }
 };
}
module.exports={handler,ORIGIN,payload};
