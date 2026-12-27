'use strict';
const {fence,fail}=require('./environment.cjs');
const {viewTypeOf,resolveValidatedRouteForAction,resolveCanonicalCommandTypeForAction}=require('./canonical-catalogs.cjs');
const {CANONICAL_ERROR_CODES,safeProjectionBreakdown,safeProjectionErrorCode}=require('./projection-telemetry.cjs');
const {safeDirectoryCompare}=require('./directory-compare-telemetry.cjs');
const PROFILE=require('./runtime-profile.cjs').profile,ORIGIN=PROFILE.origin,ENVIRONMENT=PROFILE.environment,COMPONENT=ENVIRONMENT==='PROD'?'geapa-command-prod':'geapa-command-dev-pilot';
const METRIC_KEYS=['reads','writes','sdkCalls','transactionAttempts','transactions','totalMs','authMs','authCalls','prepareMs','previewMs','admissionMs','reserveMs','claimMs','statusMs','publishMs','providerMs','gcsInitiateMs','gcsProgressMs','gcsChunkMs','gcsInspectMs','base64DecodeMs','releaseMs','firestoreMs','discoveryRounds','queryAttempts','queryCalls','queryFailures','emptyQueries','finalizeMs','projectionMs','dependencyCount','appCheckMs','controlReads','controlSdkCalls','domainEvaluationMs','domainCpuMs','projectionViewsCount','projectionStaleCount','projectionReads','projectionWrites','projectionFirestoreMs','projectionDomainEvalMs','projectionDomainCpuMs','projectionAuthMs','projectionAuthCalls','projectionDiscoveryRounds','projectionRetries'];
const STORAGE_ACTIONS=new Set(['storageStart','storageStatus','storageChunk','storageFinalize']);
function safeOpId(v){return typeof v==='string'&&/^[a-f0-9]{32}$/.test(v)?v:null;}
function safeEffectIdHash(v){return typeof v==='string'&&/^[a-f0-9]{16}$/.test(v)?v:null;}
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
const codes=CANONICAL_ERROR_CODES;
function handler({runtime,execute,log=console.info,actions=['prepare','execute','status','recover']}){
 return async(req,res)=>{
  const started=performance.now(),correlationId=require('node:crypto').randomUUID(),telemetry={};let code='OK',internalCode=null,preparationStage=null,httpStatus=200,metrics={},readDiscovery=null,route=null,commandType=null,viewType=null,operationId=null,result=null;
  const action=actions.includes(req.body?.action)?req.body.action:null;
  const governanceRead=action==='actRead'&&req.body?.request?.route==='/admin/gestao-institucional'&&req.body?.request?.params?.section==='governance';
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
   route=resolveValidatedRouteForAction(action,telemetry.route||result?.route);
   commandType=resolveCanonicalCommandTypeForAction(action,telemetry.commandType||result?.request?.commandType||result?.key?.commandType);
   viewType=action&&['projectionRecover','projectionStatus'].includes(action)?(telemetry.viewType||(result?.viewId?viewTypeOf(result.viewId):null)):null;
   operationId=safeOpId(telemetry.operationId)||safeOpId(result?.key?.operationId)||safeOpId(result?.request?.operationId);
   if(Array.isArray(result?.request?.target?.expected)&&telemetry.dependencyCount===undefined)telemetry.dependencyCount=result.request.target.expected.length;
   Object.assign(telemetry,result?.metrics||{});return res.json(result);
  }catch(e){preparationStage=['ROSTER_DISCOVERY','COMMAND_PREPARATION'].includes(e.preparationStage)?e.preparationStage:null;if(governanceRead)readDiscovery=safeDiscovery(e.readDiscovery);internalCode=['ROSTER_DISCOVERY_LIMIT','ATTENDANCE_ROSTER_LIMIT','GUEST_ROSTER_LIMIT','PREPARATION_DEPENDENCIES','READ_BUDGET'].includes(e.reasonCode)?e.reasonCode:['READ_DISCOVERY_LIMIT','QUERY_NOT_IN_PILOT','M1_SOURCE_MISSING'].includes(e.code)?e.code:Number.isInteger(e.code)&&e.code>=0&&e.code<=16?'SDK_'+e.code:null;code=codes.has(e.code)?e.code:'RECONCILIATION_REQUIRED';httpStatus=code==='NOT_FOUND'?404:code==='RATE_LIMIT_EXCEEDED'?429:['UNRESOLVED_DEPENDENCY','NORM_ACKNOWLEDGEMENT_REQUIRED','DOCUMENT_MANIFESTATION_REQUIRED','PHONE_CONFIRMATION_REQUIRED'].includes(code)?422:code==='AUTH_BINDING_INVALID'?401:code.includes('CONFLICT')||code==='STALE_REVISION'||code==='PROPOSAL_INVALIDATED'?409:['RECONCILIATION_REQUIRED','SERVICE_UNAVAILABLE'].includes(code)?503:403;return res.status(httpStatus).json({error:{code,...(governanceRead?{correlationId}:{})}});
  }finally{
   // Telemetry serialization and sync/async sink failures must stay isolated and never alter HTTP responses, receipts, or execution counts.
   try{
    const finalRoute=resolveValidatedRouteForAction(action,telemetry.route)||route;
    const finalCmd=resolveCanonicalCommandTypeForAction(action,telemetry.commandType)||commandType;
    const finalViewType=action&&['projectionRecover','projectionStatus'].includes(action)?(telemetry.viewType||viewType):null;
    const finalOpId=operationId||safeOpId(telemetry.operationId);
    const finalEffectIdHash=STORAGE_ACTIONS.has(action)?safeEffectIdHash(telemetry.effectIdHash):null;
    const governanceValidated=governanceRead&&(finalRoute==='/admin/gestao-institucional'||readDiscovery!==null);
    metrics=Object.fromEntries(Object.entries(telemetry).filter(([k,v])=>METRIC_KEYS.includes(k)&&Number.isFinite(v)));
    const projectionBreakdown=safeProjectionBreakdown(telemetry.projectionBreakdown);
    const projectionErrorCode=safeProjectionErrorCode(telemetry.projectionErrorCode);
    const directoryCompare=ENVIRONMENT!=='PROD'?safeDirectoryCompare(telemetry.directoryCompare):null;
    // No request payloads, raw errors, headers, credentials, names or email in logs.
    const sinkOut=log(JSON.stringify({component:COMPONENT,environment:ENVIRONMENT,httpStatus,code,internalCode,preparationStage,action,...(finalRoute?{route:finalRoute}:{}),...(finalCmd?{commandType:finalCmd}:{}),...(finalViewType?{viewType:finalViewType}:{}),...(finalEffectIdHash?{effectIdHash:finalEffectIdHash}:{}),correlationId,...(governanceValidated?{route:'/admin/gestao-institucional',section:'governance',readDiscovery}:{}),...(projectionBreakdown?{projectionBreakdown}:{}),...(projectionErrorCode?{projectionErrorCode}:{}),...(directoryCompare?{directoryCompare}:{}),metrics,durationMs:Math.round(performance.now()-started),operationId:finalOpId,revision:process.env.K_REVISION||'emulator'}));
    if(sinkOut&&typeof sinkOut.then==='function')Promise.resolve(sinkOut).catch(()=>{});
   }catch{}
  }
 };
}
module.exports={handler,ORIGIN,payload};
