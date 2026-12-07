'use strict';
const {fence,fail,ROOT}=require('./environment.cjs');
const {readAct}=require('./act-readers.cjs');
const {runtimeProvider}=require('./workspace-drive.cjs');
const {resolveValidatedRouteForAction}=require('./canonical-catalogs.cjs');
const routes=Object.freeze(['/v2/apresentacoes/material/arquivo','/v2/apresentacoes/foto/arquivo','/v2/justificativas/documento/arquivo']);
const SUM_KEYS=['reads','writes','sdkCalls','transactionAttempts','authMs','authCalls','appCheckMs','controlReads','controlSdkCalls','firestoreMs','discoveryRounds','queryAttempts','queryCalls','queryFailures','emptyQueries','domainEvaluationMs','transactionWallMs'];
function mergePhaseTelemetry(target,phases){
 if(!target||typeof target!=='object')return;
 for(const k of SUM_KEYS){
  let sum=0,seen=false;
  for(const p of phases){if(typeof p?.[k]==='number'&&Number.isFinite(p[k])){sum+=p[k];seen=true;}}
  if(seen)target[k]=sum;
 }
}
async function download(options){
 const env=fence(),{body,hooks={},telemetry=null}=options;
 if(!env.emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(process.env.GEAPA_ACT_WORKSPACE_ENABLED!=='true')fail('CONFIG_CAPABILITY_DISABLED');
 if(body?.action!=='workspaceDownload'||!routes.includes(body.request?.route)||Object.keys(body).sort().join()!=='action,request')fail('COMMAND_PAYLOAD_INVALID');
 const start=performance.now(),readOptions={...options,body:{action:'actRead',request:body.request},hooks:{}};
 const firstTelemetry={},lastTelemetry={};
 let providerMs,validatedRoute=null;
 try{
  const first=await readAct({...readOptions,workspacePhase:{},telemetry:firstTelemetry});
  const plan=first.result.plan;
  validatedRoute=resolveValidatedRouteForAction('workspaceDownload',body.request.route);
  // Bound inline JSON/VM memory; larger files need a separately reviewed stream.
  if(plan.request.descriptor.size>8*1024*1024)fail('SCOPE_TOO_LARGE');
  const provider=await (env.emulator&&hooks.providerFor?hooks.providerFor(plan.settings):runtimeProvider({settings:plan.settings,root:ROOT}));
  const at=performance.now(),bytes=await provider.download(plan.request,plan.version);
  providerMs=performance.now()-at;
  if(!Array.isArray(bytes)||bytes.length!==plan.request.descriptor.size||bytes.length>25*1024*1024||bytes.some(b=>!Number.isInteger(b)||b< -128||b>255))fail('UNRESOLVED_DEPENDENCY');
  const hash=require('node:crypto').createHash('sha256').update(Buffer.from(bytes.map(b=>b&255))).digest('hex');
  if(hash!==plan.request.descriptor.sha256)fail('UNRESOLVED_DEPENDENCY');
  await hooks.afterDownload?.();
  // A fresh canonical resolution checks current membership, policies, file
  // association, version and provenance. Failed/revoked reads discard bytes.
  const last=await readAct({...readOptions,workspacePhase:{expected:plan,bytes},telemetry:lastTelemetry});
  return {route:validatedRoute,result:last.result.result,metrics:{authorization:first.metrics,recheck:last.metrics,providerMs,totalMs:performance.now()-start}};
 }finally{
  if(telemetry&&typeof telemetry==='object'){
   mergePhaseTelemetry(telemetry,[firstTelemetry,lastTelemetry]);
   if(typeof providerMs==='number'&&Number.isFinite(providerMs))telemetry.providerMs=providerMs;
   if(validatedRoute)telemetry.route=validatedRoute;
  }
 }
}
module.exports={download,routes};
