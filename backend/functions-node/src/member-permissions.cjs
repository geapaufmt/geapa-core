'use strict';
const {Store}=require('./firestore.cjs');
const {createDomain}=require('./domain.cjs');
const {authenticate,appCheckGate}=require('./auth.cjs');
const {fence,fail,PROJECT,EXECUTOR,ROOT}=require('./environment.cjs');
const CONTROL='memberPermissionsControl/current';
const ACTIONS=Object.freeze(['permissionsPreview','permissionsExecute','permissionsStatus','permissionsRead']);
const availabilityDomain=createDomain(()=>{throw Error('AVAILABILITY_UNEXPECTED_IO');});
const serviceLive=(value,now)=>JSON.parse(availabilityDomain.run('(x)=>f4ServiceAvailability_().live(x.value,x.now)',{value,now}));

function validPilotScope(ps){
 if(!ps||typeof ps!=='object'||Array.isArray(ps))return false;
 const keys=Object.keys(ps).sort().join(',');
 if(keys!=='actorUids,allowedActions,allowedBoardIds,allowedCapabilities,allowedResources,pilotId,targetPersonIds')return false;
 const idOk=x=>typeof x==='string'&&/^[A-Za-z0-9_-]{1,64}$/.test(x);
 const uniq=(arr,pred,min,max)=>Array.isArray(arr)&&arr.length>=min&&arr.length<=max&&new Set(arr).size===arr.length&&arr.every(pred);
 return idOk(ps.pilotId)&&uniq(ps.actorUids,idOk,1,16)&&uniq(ps.targetPersonIds,idOk,1,16)&&uniq(ps.allowedActions,x=>typeof x==='string'&&/^[A-Z_]{2,48}$/.test(x),1,30)&&uniq(ps.allowedCapabilities,x=>typeof x==='string'&&/^[A-Z_]{2,64}$/.test(x),1,20)&&uniq(ps.allowedResources,x=>typeof x==='string'&&/^[A-Za-z][A-Za-z0-9]*\/[A-Za-z0-9_-]{1,48}$/.test(x),0,32)&&uniq(ps.allowedBoardIds,idOk,0,4);
}

class PermissionsStore extends Store{
 guard(){
  const c=this.hostRead(CONTROL);
  if(c?.projectId!==PROJECT||c.schemaVersion!=='member-permissions-control-v1'||c.executor!==EXECUTOR||c.appCheck?.mode!=='REQUIRED')fail('PILOT_DISABLED');
  if(this.action!=='permissionsStatus'&&(c.enabled!==true||!serviceLive(c,Date.now())))fail('PILOT_DISABLED');
  if(c.pilotScope!==undefined&&c.pilotScope!==null){
   if(!validPilotScope(c.pilotScope)||!c.pilotScope.actorUids.includes(this.identity?.uid))fail('PILOT_DISABLED');
  }
  if(this.pinned&&JSON.stringify(c)!==this.pinned)fail('ACCESS_REVOKED');
  this.pinned=JSON.stringify(c);this.control=c;return c;
 }
 io(raw){
  const x=JSON.parse(raw);
  if(x.kind==='permissionWrites'){
   if(this.action!=='permissionsExecute')fail('PILOT_WRITE_DENIED');
   this.sealedWrites=x.writes;return 'null';
  }
  if(x.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});
  return super.io(raw);
 }
 validateWrites(s){
  if(!s.writes.length)return;
  if(this.action!=='permissionsExecute'||!Array.isArray(this.sealedWrites))fail('PILOT_WRITE_DENIED');
  const {decode}=require('./firestore.cjs');
  const expected=new Map(this.sealedWrites.map(w=>[w.path,w]));
  const readerGate=this.hostRead('portalReaderControl/current');
  const hasAutoGate=Boolean(readerGate?.enabled&&s.writes.some(w=>w.path==='portalReaderControl/current'&&w.mode==='update'));
  if(s.writes.length!==expected.size+(hasAutoGate?1:0))fail('PILOT_WRITE_DENIED');
  const allowedPattern=/^(memberExplicitGrants\/[A-Za-z0-9_-]{1,48}|memberExplicitGrantIndexes\/[A-Za-z0-9_-]{1,48}|memberExplicitGrantGrantorIndexes\/[A-Za-z0-9_-]{1,48}|memberExplicitGrantChildIndexes\/[A-Za-z0-9_-]{1,48}|memberPermissionRequests\/[A-Za-z0-9_-]{1,48}|memberPermissionRequestIndexes\/[A-Za-z0-9_-]{1,48}|memberPermissionQueueIndexes\/[A-Za-z0-9_-]{1,80}|memberAdvisoryTransitions\/[A-Za-z0-9_-]{1,48}|institutionalRoleCompetencyCatalogProposals\/[A-Za-z0-9_-]{1,48}|institutionalRoleCompetencyCatalogs\/[A-Za-z0-9_-]{1,48}|institutionalRoleCompetencyCatalogIndexes\/current|institutionalRoleCompetencyCatalogProposalIndexes\/current|memberPermissionHistoryEvents\/[0-9]{13}_[a-f0-9]{32}|memberPreRegistrationDrafts\/[A-Za-z0-9_-]{1,48}|memberPreregDraftIndexes\/[A-Za-z0-9_-]{1,48}|memberPresidencyTasks\/[A-Za-z0-9_-]{1,48}|memberPresidencyTaskIndexes\/[A-Za-z0-9_-]{1,48}|memberPresidencyTaskByAssigneeIndexes\/[A-Za-z0-9_-]{1,48}|memberPermissionHistory\/current|memberAuthzSubjects\/[A-Za-z0-9_-]{1,48}|memberAuthorityControl\/MEMBERS|memberPermissionRate\/[a-f0-9]{32}|commandExecutorOwners\/[a-f0-9]{32}|memberPermissionReceipts\/[a-f0-9]{32}|memberPermissionAudit\/[a-f0-9]{32})$/;
  for(const w of s.writes){
   if(hasAutoGate&&w.path==='portalReaderControl/current'){
    if(w.mode!=='update'||JSON.stringify(decode(w.data))!==JSON.stringify({...readerGate,generation:readerGate.generation+1}))fail('PILOT_WRITE_DENIED');
    continue;
   }
   if(w.mode!=='set'||!allowedPattern.test(w.path))fail('PILOT_WRITE_DENIED');
   const exp=expected.get(w.path);
   if(!exp||JSON.stringify(w.data)!==JSON.stringify(exp.data))fail('PILOT_WRITE_DENIED');
  }
 }
}

async function managePermissions({db,auth,appCheck,token,appCheckToken,origin,body,hooks={},gateRecheck=null}){
 const started=performance.now();
 if(!fence().emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!body||Object.keys(body).sort().join()!=='action,request'||!ACTIONS.includes(body.action))fail('COMMAND_TYPE_INVALID');
 const identity=await authenticate(auth,token);
 const store=new PermissionsStore(db,identity);
 const domain=createDomain(x=>store.io(x));
 store.specializedReaders=true;
 store.action=body.action;
 store.operationId=body.request?.operationId;
 const run=(fn,x)=>JSON.parse(domain.run(fn,x));
 run('(x)=>{nodeIdentity(x);return null}',identity);
 await store.read(()=>store.guard());
 await appCheckGate(appCheck,appCheckToken,store.control,origin);
 store.beforeWrites=gateRecheck?(tx=>gateRecheck(tx)):null;
 store.beforeCommit=async()=>{
  await hooks.beforeCommit?.();
  await authenticate(auth,token);
  await appCheckGate(appCheck,appCheckToken,store.control,origin);
  if(gateRecheck)await gateRecheck();
 };
 const fixedNow=Date.now();
 if(body.action==='permissionsRead'){
  const result=await store.read(()=>run('(x)=>f4MemberPermissionsCommands_().read(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:nodeActor,clock:()=>x.now},x.q)',{q:body.request,now:fixedNow}));
  return {result,metrics:{...store.metrics,totalMs:performance.now()-started}};
 }
 const result=await store.transaction(()=>{
  store.sealedWrites=null;
  return run('(x)=>{const M=f4MemberPermissionsCommands_(),o={config:nodeConfig,identity:nodeActor,clock:()=>x.now,operationId:x.request.operationId,sealWrites:writes=>__io(JSON.stringify({kind:"permissionWrites",writes:writes.map(w=>({...w,data:f4Firestore_().encode(w.data)}))}))};if(x.action==="permissionsPreview"){f4Core_().exact(x.request,["operationId","input"]);f4Core_().need(f4Core_().op(x.request.operationId),"COMMAND_PAYLOAD_INVALID");const preview=M.preview(nodeTx,o,x.request.input),r={operationId:x.request.operationId,input:x.request.input,documentHash:preview.documentHash,epoch:preview.epoch,controlRevision:preview.controlRevision,validUntil:preview.validUntil};return {preview,request:{...r,digest:M.digest(nodeConfig,nodeActor.uid,r)}};}return M[x.action==="permissionsExecute"?"execute":"status"](nodeTx,o,x.request);}',{...body,now:fixedNow});
 });
 await hooks.afterCommit?.();
 await authenticate(auth,token);
 return {result,metrics:{...store.metrics,totalMs:performance.now()-started}};
}

module.exports={PermissionsStore,managePermissions,actions:ACTIONS};
