'use strict';
const crypto=require('node:crypto');
const {Store,decode}=require('./firestore.cjs'),{createDomain}=require('./domain.cjs');
const {authenticate,appCheckGate}=require('./auth.cjs'),{fence,fail,PROJECT,EXECUTOR,ROOT}=require('./environment.cjs');
const CONTROL='editorialControl/current';

class EditorialStore extends Store{
 guard(){
  const c=this.hostRead(CONTROL);
  if(c?.projectId!==PROJECT||c.schemaVersion!=='editorial-control-v1'||c.executor!==EXECUTOR||c.appCheck?.mode!=='REQUIRED')fail('PILOT_DISABLED');
  const inActors=Array.isArray(c.actorUids)&&c.actorUids.includes(this.identity.uid);
  if(!inActors){
   let delegatedCandidate=false;
   if(c.delegatedGrantsEnabled===true&&['editorialPreview','editorialExecute','editorialStatus'].includes(this.action)){
    const b=this.hostRead('memberAuthBindings/'+this.identity.uid);
    const idx=b?.active===true&&b.idPessoa?this.hostRead('memberExplicitGrantIndexes/'+b.idPessoa):null;
    delegatedCandidate=Boolean(Array.isArray(idx?.grantIds)&&idx.grantIds.length>0);
   }
   if(!delegatedCandidate)fail('PILOT_DISABLED');
  }
  if(this.pinned&&JSON.stringify(c)!==this.pinned)fail('ACCESS_REVOKED');
  this.pinned=JSON.stringify(c);this.control=c;return c;
 }
 io(raw){
  const parsed=JSON.parse(raw);
  if(parsed.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});
  if(parsed.kind==='grantConsumeWrite'){if(this.action!=='editorialExecute')fail('PILOT_WRITE_DENIED');this.grantConsumeWrite=parsed.write;return 'null';}
  if(parsed.kind==='editorialPublicStage'){this.stagedPublicMedia.push(parsed.item);return 'null';}
  if(parsed.kind==='editorialPublicUnpublish'){this.unpublishedPublicMedia.push(parsed.item);return 'null';}
  return super.io(raw);
 }
 validateWrites(s){
  if(!s.writes.length)return;
  if(this.action!=='editorialExecute'||!/^[a-f0-9]{32}$/.test(this.operationId||''))fail('PILOT_WRITE_DENIED');
  const ratePath='editorialRate/'+crypto.createHash('sha256').update(JSON.stringify(this.identity.uid)).digest('hex').slice(0,32);
  const fixed=new Set([ratePath,'commandExecutorOwners/'+this.operationId,'editorialReceipts/'+this.operationId,'editorialAudit/'+this.operationId]);
  let hasReceipt=false,hasOwner=false,hasAudit=false;
  for(const w of s.writes){
   if(this.grantConsumeWrite&&w.path===this.grantConsumeWrite.path){if(w.mode!=='set'||!/^memberExplicitGrants\/[A-Za-z0-9_-]{1,48}$/.test(w.path)||JSON.stringify(w.data)!==JSON.stringify(this.grantConsumeWrite.data))fail('PILOT_WRITE_DENIED');continue;}
   const isPublicDelete=w.mode==='delete'&&(/^(publicPages\/(home|about)|publicTimeline\/[A-Za-z0-9_-]{1,48}|publicEditorialMedia\/edm_[a-f0-9]{28})$/.test(w.path));
   if(!isPublicDelete&&w.mode!=='set')fail('PILOT_WRITE_DENIED');
   const isCanonical=/^canonicalEditorial\/(home|about|timeline|timeline_[A-Za-z0-9_-]{1,48})$/.test(w.path)||/^canonicalEditorialMedia\/edm_[a-f0-9]{28}$/.test(w.path)||w.path==='canonicalEditorialMediaIndex/current'||/^canonicalEditorialMediaOutbox\/[a-f0-9]{32}$/.test(w.path);
   const isVersion=/^canonicalEditorialHistory\/version_[a-f0-9]{32}$/.test(w.path);
   if(isVersion){const prevVer=this.hostRead(w.path);if(s.missing.size)return;if(prevVer)fail('OPERATION_CONFLICT');}
   const isHistory=isVersion||/^canonicalEditorialHistory\/(home|about|timeline)$/.test(w.path);
   const isPublic=/^(publicPages\/(home|about)|publicTimeline\/[A-Za-z0-9_-]{1,48}|publicEditorialMedia\/edm_[a-f0-9]{28})$/.test(w.path);
   if(!isCanonical&&!isHistory&&!isPublic&&!fixed.has(w.path))fail('PILOT_WRITE_DENIED');
   if(isPublicDelete)continue;
   const d=decode(w.data);
   if(isCanonical){
    const prevRev=this.hostRead(w.path)?.revision||0;
    if(s.missing.size)return;
    if(d.revision!==prevRev+1)fail('REVISION_CONFLICT');
   }
   if(w.path.endsWith('/'+this.operationId)&&!w.path.startsWith('canonicalEditorialMediaOutbox/')){
    const prevOp=this.hostRead(w.path);
    if(s.missing.size)return;
    if(d.ownerUid!==this.identity.uid||d.executor!==EXECUTOR||prevOp)fail('OPERATION_CONFLICT');
    if(w.path.startsWith('editorialReceipts/'))hasReceipt=true;
    if(w.path.startsWith('commandExecutorOwners/'))hasOwner=true;
    if(w.path.startsWith('editorialAudit/'))hasAudit=true;
   }
  }
  if(!hasReceipt||!hasOwner||!hasAudit)fail('PILOT_WRITE_DENIED');
 }
}

async function manageEditorial({db,auth,appCheck,token,appCheckToken,origin,body,hooks={},gateRecheck=null}){
 const started=performance.now();
 if(!fence().emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!body||Object.keys(body).sort().join()!=='action,request'||!['editorialPreview','editorialExecute','editorialStatus'].includes(body.action))fail('COMMAND_TYPE_INVALID');
 const identity=await authenticate(auth,token),store=new EditorialStore(db,identity),domain=createDomain(x=>store.io(x));
 store.action=body.action;store.operationId=body.request?.operationId;
 store.stagedPublicMedia=[];store.unpublishedPublicMedia=[];
 const env=fence();
 const mediaHelper=require('./editorial-media.cjs');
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
  if(store.stagedPublicMedia.length){
   const provider=await (env.emulator&&hooks.provider?hooks.provider:require('./workspace-storage.cjs').runtimeProvider());
   await mediaHelper.promotePublicMedia(provider,store.stagedPublicMedia);
   await authenticate(auth,token);
   await appCheckGate(appCheck,appCheckToken,store.control,origin);
  }
 };
 const result=await store.transaction(()=>{
  store.stagedPublicMedia=[];store.unpublishedPublicMedia=[];store.grantConsumeWrite=null;
  return run('(x)=>{const M=f4EditorialCommands_(),o={config:nodeConfig,identity:nodeActor,clock:Date.now,sealGrantConsumeWrite:w=>__io(JSON.stringify({kind:"grantConsumeWrite",write:{...w,data:f4Firestore_().encode(w.data)}})),stagePublicMedia:item=>__io(JSON.stringify({kind:"editorialPublicStage",item})),unpublishPublicMedia:item=>__io(JSON.stringify({kind:"editorialPublicUnpublish",item}))};if(x.action==="editorialPreview"){f4Core_().exact(x.request,["operationId","input"]);f4Core_().need(f4Core_().op(x.request.operationId),"COMMAND_PAYLOAD_INVALID");const preview=M.preview(nodeTx,o,x.request.input,x.request.operationId),r={operationId:x.request.operationId,input:x.request.input,documentHash:preview.documentHash,epoch:preview.epoch,controlRevision:preview.controlRevision,validUntil:preview.validUntil};return {preview,request:{...r,digest:M.digest(nodeConfig,nodeActor.uid,r)}};}return M[x.action==="editorialExecute"?"execute":"status"](nodeTx,o,x.request);}',body);
 });
 // publicEditorialMedia/{id} in Firestore is the authoritative public gate
 // (removed atomically on unpublish). Preserve public bytes in Storage so a
 // delayed cleanup never deletes bytes reused by concurrent republication.
 await hooks.afterCommit?.();
 await authenticate(auth,token);
 return {result,metrics:{...store.metrics,totalMs:performance.now()-started}};
}

module.exports={EditorialStore,manageEditorial,CONTROL};
