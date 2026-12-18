'use strict';
const {Store,decode}=require('./firestore.cjs');
const {createDomain}=require('./domain.cjs');
const {authenticate,appCheckGate}=require('./auth.cjs');
const {fence,fail,PROJECT,EXECUTOR,ROOT}=require('./environment.cjs');

const CONTROL='privacyGovernanceControl/current';
const ACTIONS=[
 'privacyGovSelfRequestList',
 'privacyGovSelfRequestSubmit',
 'privacyGovAdminSummary',
 'privacyGovRequestCreate',
 'privacyGovRequestUpdate',
 'privacyGovIncidentCreate',
 'privacyGovIncidentUpdate'
];
const SELF_ACTIONS=new Set(['privacyGovSelfRequestList','privacyGovSelfRequestSubmit']);
const READ_ACTIONS=new Set(['privacyGovSelfRequestList','privacyGovAdminSummary']);

class PrivacyGovernanceStore extends Store{
 constructor(db,identity){
  super(db,identity);
  this.specializedReaders=true;
  this.queryConcurrency=4;
 }
 guard(){
  const raw=this.hostRead(CONTROL);
  if(!raw||raw.schemaVersion!=='privacy-governance-control-v1'||raw.projectId!==PROJECT||raw.executor!==EXECUTOR||raw.enabled!==true||raw.browserEnabled!==true||raw.appCheck?.mode!=='REQUIRED'||!Array.isArray(raw.appCheck.appIds)||!raw.appCheck.appIds.length){
   fail('PILOT_DISABLED');
  }
  if(this.pinned&&JSON.stringify(raw)!==this.pinned)fail('ACCESS_REVOKED');
  this.pinned=JSON.stringify(raw);
  this.control=raw;
  return raw;
 }
 io(raw){
  const x=JSON.parse(raw);
  if(x.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});
  return super.io(raw);
 }
 validateWrites(s){
  if(!s.writes.length)return;
  if(READ_ACTIONS.has(this.action))fail('PILOT_WRITE_DENIED');
  const uid=this.identity.uid;
  const binding=this.hostRead('memberAuthBindings/'+uid);
  const pid=binding?.idPessoa;
  if(!binding?.active||!pid)fail('ACCESS_REVOKED');
  const op=this.operationId;
  if(!/^[a-f0-9]{32}$/.test(op||''))fail('PILOT_WRITE_DENIED');
  let hasReceipt=false,hasAudit=false;

  for(const w of s.writes){
   if(w.mode!=='set')fail('PILOT_WRITE_DENIED');
   const d=decode(w.data);
   if(w.path==='privacyGovernanceReceipts/'+op){
    if(this.hostRead(w.path)||d.schemaVersion!=='privacy-governance-receipt-v1'||d.ownerUid!==uid)fail('OPERATION_CONFLICT');
    hasReceipt=true;
    continue;
   }
   if(/^memberAudit\/[a-f0-9]{32}$/.test(w.path)){
    if(d.schemaVersion!=='privacy-governance-audit-v1'||d.actorUid!==uid||d.operationId!==op)fail('PILOT_WRITE_DENIED');
    hasAudit=true;
    continue;
   }
   if(['privacyGovSelfRequestSubmit','privacyGovRequestCreate','privacyGovRequestUpdate'].includes(this.action)){
    if(w.path==='privacyTitularRequestIndex/current'&&d.schemaVersion==='privacy-titular-request-index-v1')continue;
    if(/^privacyTitularPersonIndex\/[A-Za-z0-9_-]{1,48}$/.test(w.path)&&d.schemaVersion==='privacy-titular-person-index-v1'){
     if(this.action==='privacyGovSelfRequestSubmit'&&d.personId!==pid)fail('PILOT_WRITE_DENIED');
     continue;
    }
    if(/^privacyTitularRequests\/PRVREQ_[A-Za-z0-9_-]{1,48}$/.test(w.path)&&d.schemaVersion==='privacy-titular-request-v1'&&d.identityDocumentStored===false){
     if(this.action==='privacyGovSelfRequestSubmit'&&d.personId!==pid)fail('PILOT_WRITE_DENIED');
     continue;
    }
    fail('PILOT_WRITE_DENIED');
   }
   if(['privacyGovIncidentCreate','privacyGovIncidentUpdate'].includes(this.action)){
    if(w.path==='privacySecurityIncidentIndex/current'&&d.schemaVersion==='privacy-security-incident-index-v1')continue;
    if(/^privacySecurityIncidents\/PRVINC_[A-Za-z0-9_-]{1,48}$/.test(w.path)&&d.schemaVersion==='privacy-security-incident-v1')continue;
    fail('PILOT_WRITE_DENIED');
   }
   fail('PILOT_WRITE_DENIED');
  }
  if(!hasReceipt||!hasAudit)fail('PILOT_WRITE_DENIED');
 }
}

async function handlePrivacyGovernance({db,auth,appCheck,token,appCheckToken,origin,body,hooks={},telemetry=null}){
 const started=performance.now();
 if(!fence().emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!body||Object.keys(body).sort().join()!=='action,request'||!ACTIONS.includes(body.action)||!body.request||typeof body.request!=='object'||Array.isArray(body.request))fail('COMMAND_TYPE_INVALID');
 if(telemetry&&typeof telemetry==='object'){
  telemetry.route=SELF_ACTIONS.has(body.action)?'/meu-perfil/privacidade/solicitacoes':'/admin/gestao-institucional/privacidade';
 }

 const identity=await authenticate(auth,token);
 const store=new PrivacyGovernanceStore(db,identity);
 store.action=body.action;
 store.operationId=body.request?.operationId;
 const domain=createDomain(x=>store.io(x));
 const run=(fn,x)=>JSON.parse(domain.run(fn,x));
 run('(x)=>{nodeIdentity(x);return null}',identity);

 let appCheckCtrl=null;
 await store.read(()=>{
  appCheckCtrl=store.guard();
 });
 await appCheckGate(appCheck,appCheckToken,appCheckCtrl,origin);

 store.beforeCommit=async()=>{
  await hooks.beforeCommit?.();
  await authenticate(auth,token);
  const latestCtrl=store.guard();
  await appCheckGate(appCheck,appCheckToken,latestCtrl,origin);
 };

 const pinnedNow=hooks.clock?Number(hooks.clock()):Date.now();
 let result;
 if(body.action==='privacyGovSelfRequestList'){
  if(Object.keys(body.request).length!==0)fail('COMMAND_PAYLOAD_INVALID');
  result=await db.runTransaction(async tx=>{
   return store.evaluate(()=>run('(opts)=>{const get=p=>nodeTx.get(p).data();return f4PrivacyGovernance_().selfRequestList(get,nodeActor,'+pinnedNow+',nodeConfig);}',{}),tx);
  },{readOnly:true});
 }else if(body.action==='privacyGovSelfRequestSubmit'){
  result=await store.transaction(()=>run('(req)=>f4PrivacyGovernance_().selfRequestSubmit(nodeTx,nodeActor,req,'+pinnedNow+',nodeConfig)',body.request));
 }else if(body.action==='privacyGovAdminSummary'){
  if(Object.keys(body.request).length!==0)fail('COMMAND_PAYLOAD_INVALID');
  result=await db.runTransaction(async tx=>{
   return store.evaluate(()=>run('(opts)=>{const get=p=>nodeTx.get(p).data();return f4PrivacyGovernance_().adminSummary(get,nodeActor,'+pinnedNow+',nodeConfig);}',{}),tx);
  },{readOnly:true});
 }else if(body.action==='privacyGovRequestCreate'){
  result=await store.transaction(()=>run('(req)=>f4PrivacyGovernance_().adminRequestCreate(nodeTx,nodeActor,req,'+pinnedNow+',nodeConfig)',body.request));
 }else if(body.action==='privacyGovRequestUpdate'){
  result=await store.transaction(()=>run('(req)=>f4PrivacyGovernance_().adminRequestUpdate(nodeTx,nodeActor,req,'+pinnedNow+',nodeConfig)',body.request));
 }else if(body.action==='privacyGovIncidentCreate'){
  result=await store.transaction(()=>run('(req)=>f4PrivacyGovernance_().adminIncidentCreate(nodeTx,nodeActor,req,'+pinnedNow+',nodeConfig)',body.request));
 }else if(body.action==='privacyGovIncidentUpdate'){
  result=await store.transaction(()=>run('(req)=>f4PrivacyGovernance_().adminIncidentUpdate(nodeTx,nodeActor,req,'+pinnedNow+',nodeConfig)',body.request));
 }else{
  fail('COMMAND_TYPE_INVALID');
 }

 if(telemetry&&typeof telemetry==='object'){
  telemetry.metrics={...store.metrics,handlerMs:Math.round((performance.now()-started)*100)/100};
 }
 return {result,metrics:store.metrics};
}

module.exports={handlePrivacyGovernance,PrivacyGovernanceStore,ACTIONS,CONTROL};
