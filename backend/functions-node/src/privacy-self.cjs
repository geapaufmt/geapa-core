'use strict';
const crypto=require('node:crypto');
const {FieldPath}=require('firebase-admin/firestore');
const {Store,decode,encode}=require('./firestore.cjs');
const {createDomain}=require('./domain.cjs');
const {authenticate,appCheckGate}=require('./auth.cjs');
const {fence,fail,PROJECT,EXECUTOR,ROOT}=require('./environment.cjs');

const CONTROL='memberPrivacyControl/current';
const ACTIONS=[
 'privacySelfSummary',
 'privacySelfPreferenceUpdate',
 'privacySelfImageManifestationRecord',
 'privacySelfPresentationAvailabilityRevoke',
 'privacySelfExport'
];
const FALLBACK_APP_CHECK_CONTROLS=[
 CONTROL,
 'projectionRecoveryControl/current',
 'memberExecutorControl/current',
 'institutionalManifestationControl/current',
 'institutionalNormUpdateControl/current',
 'activityExecutorControl/current'
];

class PrivacySelfStore extends Store{
 constructor(db,identity,options={}){
  super(db,identity);
  this.specializedReaders=true;
  this.queryConcurrency=4;
  this.personId=options.personId||null;
 }
 guard(){
  const raw=this.hostRead(CONTROL);
  if(!raw)return null;
  if(raw.schemaVersion!=='member-privacy-control-v1'||raw.projectId!==PROJECT||raw.executor!==EXECUTOR||raw.enabled===false){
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
  if(this.action==='privacySelfSummary')fail('PILOT_WRITE_DENIED');
  const uid=this.identity.uid;
  const binding=this.hostRead('memberAuthBindings/'+uid);
  const pid=this.personId||binding?.idPessoa;
  if(!binding?.active||!pid||binding.idPessoa!==pid)fail('ACCESS_REVOKED');

  if(this.action==='privacySelfExport'){
   const expectedRate='memberPrivacyRate/PRV_EXP_'+crypto.createHash('sha256').update(JSON.stringify({kind:'PRIVACY_EXPORT_RATE_V1',uid})).digest('hex').slice(0,32);
   if(s.writes.length!==2)fail('PILOT_WRITE_DENIED');
   let seenRate=false,seenAudit=false;
   for(const w of s.writes){
    if(w.mode!=='set')fail('PILOT_WRITE_DENIED');
    const d=decode(w.data);
    if(w.path===expectedRate&&d.schemaVersion==='member-privacy-rate-v1'&&d.uid===uid&&!seenRate){seenRate=true;continue;}
    if(/^memberAudit\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-privacy-export-v1'&&d.actorUid===uid&&d.personId===pid&&!seenAudit){seenAudit=true;continue;}
    fail('PILOT_WRITE_DENIED');
   }
   if(!seenRate||!seenAudit)fail('PILOT_WRITE_DENIED');
   return;
  }

  const op=this.operationId;
  if(!/^[a-f0-9]{32}$/.test(op||''))fail('PILOT_WRITE_DENIED');
  let hasReceipt=false,hasOwner=false,hasAudit=false;
  const wrotePrivateProfile=s.writes.some(w=>w.path==='memberPrivateProfiles/'+pid);

  for(const w of s.writes){
   if(w.mode==='delete'){
    if(this.action==='privacySelfPreferenceUpdate'){
     if(w.path==='portalReaderViews/'+uid+'/items/self')continue;
     if(/^(publicMemberDirectory|memberDirectoryProofs)\/[a-f0-9]{32}$/.test(w.path))continue;
     fail('PILOT_WRITE_DENIED');
    }
    if(this.action==='privacySelfPresentationAvailabilityRevoke'){
     if(/^publicPresentationMaterials\/[A-Za-z0-9_-]{1,64}$/.test(w.path))continue;
     fail('PILOT_WRITE_DENIED');
    }
    fail('PILOT_WRITE_DENIED');
   }

   if(w.mode==='update'){
    if(this.action==='privacySelfPreferenceUpdate'&&wrotePrivateProfile&&w.path==='portalReaderControl/current'){
     const oldGate=this.hostRead('portalReaderControl/current');
     const d=decode(w.data);
     if(!oldGate||d.generation!==oldGate.generation+1)fail('PILOT_WRITE_DENIED');
     continue;
    }
    fail('PILOT_WRITE_DENIED');
   }

   if(w.mode!=='set')fail('PILOT_WRITE_DENIED');
   const d=decode(w.data);

   if(w.path==='commandExecutorOwners/'+op){
    if(this.hostRead(w.path)||d.ownerUid!==uid||d.executor!==EXECUTOR)fail('OPERATION_CONFLICT');
    hasOwner=true;continue;
   }
   if(w.path==='memberPrivacyReceipts/'+op){
    if(this.hostRead(w.path)||d.schemaVersion!=='member-privacy-receipt-v1'||d.ownerUid!==uid||d.personId!==pid)fail('OPERATION_CONFLICT');
    hasReceipt=true;continue;
   }
   if(/^memberAudit\/[a-f0-9]{32}$/.test(w.path)){
    if(d.schemaVersion!=='member-privacy-audit-v1'||d.actorUid!==uid||d.personId!==pid||d.operationId!==op)fail('PILOT_WRITE_DENIED');
    hasAudit=true;continue;
   }

   if(this.action==='privacySelfPreferenceUpdate'){
    if(w.path==='memberDirectoryPreferences/'+pid&&['member-directory-preferences-v1','member-team-preferences-v2'].includes(d.schemaVersion))continue;
    if(w.path==='memberCommunicationPreferences/'+pid&&d.schemaVersion==='member-communication-preferences-v1'&&d.personId===pid)continue;
    if(w.path==='memberPrivateProfiles/'+pid&&d.schemaVersion==='m1-memberPrivateProfiles-v2'&&d.idPessoa===pid)continue;
    if(/^publicMemberDirectory\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='public-member-directory-v1')continue;
    if(/^memberDirectoryProofs\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-directory-proof-v1'&&d.idPessoa===pid)continue;
    if(w.path==='publicMemberDirectoryIndex/current'&&d.schemaVersion==='public-member-directory-index-v1')continue;
    fail('PILOT_WRITE_DENIED');
   }

   if(this.action==='privacySelfImageManifestationRecord'){
    if(/^memberPrivacyImageManifestations\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-privacy-image-manifestation-v1'&&d.personId===pid&&d.uid===uid&&d.operationId===op)continue;
    if(w.path==='memberPrivacyImageIndexes/'+pid&&d.schemaVersion==='member-privacy-image-index-v1'&&d.personId===pid)continue;
    fail('PILOT_WRITE_DENIED');
   }

   if(this.action==='privacySelfPresentationAvailabilityRevoke'){
    if(/^presentationMaterialAvailabilityRevocations\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='presentation-material-availability-revocation-v1'&&d.personId===pid&&d.actorUid===uid&&d.operationId===op)continue;
    if(/^presentationMaterialAvailabilityStates\/[A-Za-z0-9_-]{1,64}$/.test(w.path)&&d.schemaVersion==='presentation-material-availability-state-v1'&&d.personId===pid&&d.status==='REVOKED'&&d.effectiveAuthorized===false&&d.operationId===op)continue;
    if(/^publicPresentations\/[A-Za-z0-9_-]{1,64}$/.test(w.path)&&d.materialPubliclyAvailable===false)continue;
    if(w.path==='portalReaderResourceFences/activities')continue;
    if(w.path==='presentationMemberViews/'+pid&&d.state==='INVALIDATED')continue;
    fail('PILOT_WRITE_DENIED');
   }

   fail('PILOT_WRITE_DENIED');
  }
  if(!hasReceipt||!hasOwner||!hasAudit)fail('PILOT_WRITE_DENIED');
 }
}

function resolveAppCheckControl(store,ctrl){
 if(ctrl?.browserEnabled===true&&ctrl?.appCheck?.mode==='REQUIRED'&&Array.isArray(ctrl.appCheck.appIds))return ctrl;
 for(const path of FALLBACK_APP_CHECK_CONTROLS){
  const c=store.hostRead(path);
  if(c?.projectId===PROJECT&&c?.browserEnabled===true&&c?.appCheck?.mode==='REQUIRED'&&Array.isArray(c.appCheck.appIds)&&c.appCheck.appIds.length){
   return c;
  }
 }
 return null;
}

async function handlePrivacySelf({db,auth,appCheck,token,appCheckToken,origin,body,hooks={},telemetry=null}){
 const started=performance.now();
 if(!fence().emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!body||Object.keys(body).sort().join()!=='action,request'||!ACTIONS.includes(body.action)||!body.request||typeof body.request!=='object'||Array.isArray(body.request))fail('COMMAND_TYPE_INVALID');
 if(telemetry&&typeof telemetry==='object')telemetry.route='/meu-perfil/privacidade';

 const identity=await authenticate(auth,token);
 const store=new PrivacySelfStore(db,identity);
 store.action=body.action;
 store.operationId=body.request?.operationId;
 const domain=createDomain(x=>store.io(x));
 const run=(fn,x)=>JSON.parse(domain.run(fn,x));
 run('(x)=>{nodeIdentity(x);return null}',identity);

 let appCheckCtrl=null;
 await store.read(()=>{
  const ctrl=store.guard();
  appCheckCtrl=resolveAppCheckControl(store,ctrl);
  const binding=store.hostRead('memberAuthBindings/'+identity.uid);
  store.personId=binding?.idPessoa||null;
 });
 if(appCheckCtrl){
  await appCheckGate(appCheck,appCheckToken,appCheckCtrl,origin);
 }else if(body.action!=='privacySelfSummary'){
  fail('APP_CHECK_REQUIRED');
 }

 store.beforeCommit=async()=>{
  await hooks.beforeCommit?.();
  await authenticate(auth,token);
  if(appCheckCtrl)await appCheckGate(appCheck,appCheckToken,appCheckCtrl,origin);
 };

 // Bounded read of own memberEnrollments ids only for actions that display/link historical enrollment image manifestations.
 let enrollmentIds=[];
 if(['privacySelfSummary','privacySelfImageManifestationRecord','privacySelfExport'].includes(body.action)&&store.personId){
  const col=db.collection((ROOT?ROOT+'/':'')+'memberEnrollments');
  const snap=await col.where('personId','==',store.personId).orderBy(FieldPath.documentId(),'asc').limit(20).get();
  store.metrics.sdkCalls+=1;
  store.metrics.reads+=snap.size;
  enrollmentIds=snap.docs.map(d=>d.id);
 }

 const pinnedNow=hooks.clock?Number(hooks.clock()):Date.now();
 let result;
 if(body.action==='privacySelfSummary'){
  if(Object.keys(body.request).length!==0)fail('COMMAND_PAYLOAD_INVALID');
  result=await db.runTransaction(async tx=>{
   return store.evaluate(()=>run('(opts)=>{const get=p=>nodeTx.get(p).data(),q=plan=>nodeDb.query(plan);return f4MemberPrivacySelf_().summary(get,q,nodeActor,'+pinnedNow+',opts);}',{enrollmentIds}),tx);
  },{readOnly:true});
 }else if(body.action==='privacySelfExport'){
  if(Object.keys(body.request).length!==0)fail('COMMAND_PAYLOAD_INVALID');
  result=await store.transaction(()=>{
   return run('(opts)=>{const q=plan=>nodeDb.query(plan);return f4MemberPrivacySelf_().exportOwnData(nodeTx,q,nodeActor,'+pinnedNow+',opts);}',{enrollmentIds});
  });
 }else if(body.action==='privacySelfPreferenceUpdate'){
  if(Object.keys(body.request).length===0)fail('COMMAND_PAYLOAD_INVALID');
  result=await store.transaction(()=>{
   return run('(input)=>f4MemberPrivacySelf_().updatePreferences(nodeTx,input,nodeActor,'+pinnedNow+')',body.request);
  });
 }else if(body.action==='privacySelfImageManifestationRecord'){
  if(Object.keys(body.request).length===0)fail('COMMAND_PAYLOAD_INVALID');
  result=await store.transaction(()=>{
   return run('(p)=>f4MemberPrivacySelf_().recordImageManifestation(nodeTx,p.input,nodeActor,'+pinnedNow+',p.opts)',{input:body.request,opts:{enrollmentIds}});
  });
 }else{
  if(Object.keys(body.request).length===0)fail('COMMAND_PAYLOAD_INVALID');
  result=await store.transaction(()=>{
   return run('(input)=>f4MemberPrivacySelf_().revokePresentationAvailability(nodeTx,input,nodeActor,'+pinnedNow+')',body.request);
  });
 }

 return {
  result,
  metrics:{
   reads:store.metrics.reads,
   writes:store.metrics.writes,
   sdkCalls:store.metrics.sdkCalls,
   transactions:store.metrics.transactions,
   transactionAttempts:store.metrics.transactionAttempts,
   discoveryRounds:store.metrics.discoveryRounds,
   totalMs:Math.round(performance.now()-started)
  }
 };
}

module.exports={ACTIONS,CONTROL,PrivacySelfStore,handlePrivacySelf};
