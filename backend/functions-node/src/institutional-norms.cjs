'use strict';
const {Store,decode}=require('./firestore.cjs'),{createDomain}=require('./domain.cjs');
const {authenticate,appCheckGate}=require('./auth.cjs'),{fence,fail,PROJECT,EXECUTOR,ROOT}=require('./environment.cjs');
const CONTROL='institutionalNormUpdateControl/current';

class NormManagementStore extends Store{
 guard(){
  const c=this.hostRead(CONTROL);
  if(c?.projectId!==PROJECT||c.schemaVersion!=='institutional-norm-update-control-v1'||c.executor!==EXECUTOR||c.appCheck?.mode!=='REQUIRED')fail('PILOT_DISABLED');
  if(this.action!=='institutionalNormAttachment'&&!c.actorUids?.includes(this.identity.uid))fail('AUTHORIZATION_DENIED');
  if(this.pinned&&JSON.stringify(c)!==this.pinned)fail('ACCESS_REVOKED');
  this.pinned=JSON.stringify(c);this.control=c;return c;
 }
 io(raw){
  const x=JSON.parse(raw);
  if(x.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});
  if(x.kind==='normPlan'){if(this.action!=='institutionalNormExecute')fail('PILOT_WRITE_DENIED');this.plan=x.plan;return 'null';}
  if(x.kind==='normAttachment'){
   if(this.action!=='institutionalNormExecute')fail('PILOT_WRITE_DENIED');
   const entry=require('./institutional-files.cjs').stage(x.file,x.recordId,x.version,x.personId,x.at);
   this.pendingAttachments.push(entry);
   return JSON.stringify(entry.descriptor);
  }
  return super.io(raw);
 }
 validateWrites(s){
  if(!s.writes.length)return;
  if(this.action!=='institutionalNormExecute'||!this.plan||!/^[a-f0-9]{32}$/.test(this.operationId||''))fail('PILOT_WRITE_DENIED');
  const expected=new Map(this.plan.map(w=>[w.path,w]));
  if(expected.size!==this.plan.length)fail('PILOT_WRITE_DENIED');
  const ratePath='institutionalNormRate/'+require('node:crypto').createHash('sha256').update(JSON.stringify(this.identity.uid)).digest('hex').slice(0,32);
  let hasReceipt=false,hasOwner=false,hasAudit=false;
  for(const w of s.writes){
   const e=expected.get(w.path);
   if(!e||w.mode!=='set'||JSON.stringify(w.data)!==JSON.stringify(e.data))fail('PILOT_WRITE_DENIED');
   const allowed=w.path===ratePath||
    /^institutionalNormInstruments\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^institutionalNormVersions\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^institutionalNormApprovals\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^institutionalNormUpdates\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^publicDocuments\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    /^memberNotifications\/[a-f0-9]{32}$/.test(w.path)||
    /^memberNotificationIndexes\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||
    w.path==='commandExecutorOwners/'+this.operationId||
    w.path==='institutionalNormReceipts/'+this.operationId||
    w.path==='institutionalNormAudit/'+this.operationId;
   if(!allowed)fail('PILOT_WRITE_DENIED');
   if(w.path==='institutionalNormReceipts/'+this.operationId)hasReceipt=true;
   if(w.path==='commandExecutorOwners/'+this.operationId)hasOwner=true;
   if(w.path==='institutionalNormAudit/'+this.operationId)hasAudit=true;
   if(w.path.endsWith('/'+this.operationId)){
    const d=decode(w.data);
    if(d.ownerUid!==this.identity.uid||d.executor!==EXECUTOR||this.hostRead(w.path))fail('OPERATION_CONFLICT');
   }
   expected.delete(w.path);
  }
  if(expected.size||!hasReceipt||!hasOwner||!hasAudit)fail('PILOT_WRITE_DENIED');
 }
}

async function manageNorms({db,auth,appCheck,token,appCheckToken,origin,body,hooks={},gateRecheck=null}){
 const started=performance.now();
 if(!fence().emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!body||Object.keys(body).sort().join()!=='action,request'||!['institutionalNormPreview','institutionalNormExecute','institutionalNormStatus','institutionalNormAttachment'].includes(body.action))fail('COMMAND_TYPE_INVALID');
 const identity=await authenticate(auth,token),store=new NormManagementStore(db,identity),domain=createDomain(x=>store.io(x));
 store.specializedReaders=true;store.action=body.action;store.operationId=body.request?.operationId;
 const run=(fn,x)=>JSON.parse(domain.run(fn,x));
 const clockExpr=hooks.clock?'()=>'+Number(hooks.clock()):'Date.now';
 run('(x)=>{nodeIdentity(x);return null}',identity);
 await store.read(()=>store.guard());
 await appCheckGate(appCheck,appCheckToken,store.control,origin);
 const provider=async()=>fence().emulator&&hooks.pdfProvider?hooks.pdfProvider:require('./workspace-storage.cjs').runtimeProvider();

 store.beforeWrites=gateRecheck?(tx=>gateRecheck(tx)):null;
 store.beforeCommit=async()=>{
  await hooks.beforeCommit?.();
  await authenticate(auth,token);
  await appCheckGate(appCheck,appCheckToken,store.control,origin);
  for(const entry of store.pendingAttachments||[]){
   await require('./institutional-files.cjs').persist(await provider(),entry);
   await authenticate(auth,token);
   await appCheckGate(appCheck,appCheckToken,store.control,origin);
   const now=hooks.clock?hooks.clock():Date.now();
   if(now>=body.request.validUntil)fail('ACCESS_REVOKED');
  }
  if(gateRecheck)await gateRecheck();
 };

 if(body.action==='institutionalNormAttachment'){
  const q=body.request;
  if(!q||Object.keys(q).sort().join()!=='fileId,id,sourceKind')fail('COMMAND_PAYLOAD_INVALID');
  const read=()=>run('(q)=>{const get=p=>nodeTx.get(p).data(),C=f4Core_();C.need(('+clockExpr+')()<nodeActor.expiresAt,"ACCESS_REVOKED");return f4InstitutionalNormManagement_().authorizeAttachment(get,{config:nodeConfig,identity:nodeActor,clock:'+clockExpr+'},q);}',q);
  const d=await store.read(read),g=await provider(),p=require('./institutional-files.cjs').plan(d),found=await g.inspect(p);
  if(found.outcome!=='CONFIRMED'||found.sha256!==d.sha256)fail('RECONCILIATION_REQUIRED');
  const bytes=await g.downloadRange(p,found.versionId,0,d.size);
  if(require('./institutional-files.cjs').sha(bytes)!==d.sha256)fail('RECONCILIATION_REQUIRED');
  await authenticate(auth,token);await appCheckGate(appCheck,appCheckToken,store.control,origin);
  if(JSON.stringify(await store.read(read))!==JSON.stringify(d))fail('REVISION_CONFLICT');
  return {result:{name:d.name,mime:d.mime,size:d.size,sha256:d.sha256,contentBase64:bytes.toString('base64')},metrics:store.metrics};
 }

 const result=await store.transaction(()=>{
  store.plan=null;store.pendingAttachments=[];
  return run('(x)=>{const M=f4InstitutionalNormManagement_(),o={config:nodeConfig,identity:nodeActor,clock:'+clockExpr+',operationId:x.request.operationId,sealNormPlan:p=>__io(JSON.stringify({kind:"normPlan",plan:[...p.sourceWrites,...p.headWrites,...p.claimWrites,...p.projectionWrites,...p.technicalWrites,...p.deletes].map(w=>({...w,data:w.kind==="delete"?null:f4Firestore_().encode(w.data)}))})),stageAttachment:(file,recordId,version,personId)=>JSON.parse(__io(JSON.stringify({kind:"normAttachment",file,recordId,version,personId,at:('+clockExpr+')()})))};if(x.action==="institutionalNormPreview"){f4Core_().exact(x.request,["operationId","input"]);f4Core_().need(f4Core_().op(x.request.operationId),"COMMAND_PAYLOAD_INVALID");const preview=M.preview(nodeTx,o,x.request.input),r={operationId:x.request.operationId,input:x.request.input,documentHash:preview.documentHash,epoch:preview.epoch,controlRevision:preview.controlRevision,validUntil:preview.validUntil};return {preview,request:{...r,digest:M.digest(nodeConfig,nodeActor.uid,r)}};}return M[x.action==="institutionalNormExecute"?"execute":"status"](nodeTx,o,x.request);}',body);
 });
 await hooks.afterCommit?.();
 await authenticate(auth,token);
 return {result,metrics:{...store.metrics,totalMs:performance.now()-started}};
}

module.exports={NormManagementStore,manageNorms,CONTROL};
