'use strict';
const {Store,decode}=require('./firestore.cjs');
const {createDomain}=require('./domain.cjs');
const {ENVIRONMENT,PROJECT,ROOT,fail}=require('./environment.cjs');

class RetentionPrepStore extends Store{
 constructor(db,identity){
  super(db,identity);
  this.specializedReaders=true;
  this.queryConcurrency=4;
 }
 guard(){
  if(ENVIRONMENT==='PROD'||PROJECT==='portal-geapa')fail('RETENTION_BLOCKED');
  const raw=this.hostRead('retentionPrepControl/current');
  if(!raw||raw.schemaVersion!=='retention-prep-control-v1'||raw.projectId!==PROJECT||raw.enabled!==true){
   fail('PILOT_DISABLED');
  }
  this.control=raw;
  return raw;
 }
 io(raw){
  const x=JSON.parse(raw);
  if(x.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:'RETENTION_PREP',settings:{commands:[],policyIds:[],jobs:[]}});
  return super.io(raw);
 }
 validateWrites(s){
  if(ENVIRONMENT==='PROD'||PROJECT==='portal-geapa')fail('RETENTION_BLOCKED');
  for(const w of s.writes){
   if(w.mode==='delete'){
    if(/^(memberIdentifiers|memberIdentifierClaims|memberAdmissionApprovalIndexes)\/[A-Za-z0-9_-]{1,128}$/.test(w.path))continue;
    if(/^portalReaderViews\/[A-Za-z0-9_-]{1,48}\/items\/self$/.test(w.path))continue;
    if(/^commandRequests\/[a-f0-9]{32}$/.test(w.path))continue;
    fail('PILOT_WRITE_DENIED');
   }
   if(w.mode==='update'&&w.path==='portalReaderControl/current'){
    const oldGate=this.hostRead('portalReaderControl/current');
    const d=decode(w.data);
    if(!oldGate||d.generation!==oldGate.generation+1)fail('PILOT_WRITE_DENIED');
    continue;
   }
   if(w.mode==='set'){
    const d=decode(w.data);
    if(/^memberPrivacyPurgeTombstones\/[A-Za-z0-9_-]{1,64}$/.test(w.path)&&d.schemaVersion==='member-privacy-purge-tombstone-v1')continue;
    if(/^memberProfileCorrections\/[A-Za-z0-9_-]{1,64}$/.test(w.path)&&d.schemaVersion==='member-profile-correction-v2-redacted'&&d.previousValue===null&&d.proposedValue===null)continue;
    if(/^memberEnrollments\/[A-Za-z0-9_-]{1,64}$/.test(w.path)&&d.schemaVersion==='member-enrollment-v2-redacted')continue;
    if(/^memberAudit\/[a-f0-9]{32}$/.test(w.path)&&d.schemaVersion==='member-retention-audit-v1')continue;
    if(/^(memberAggregateHeads|memberPrivateProfiles|memberCurrentStates|memberPortalProfiles|memberPublicProfiles|memberStatusViews|memberCurrentFunctions|memberCurrentDirectors|memberFunctionProofs|institutionalAccounts|memberTransitionQueue|memberAdmissionApprovals|portalReaderResourceFences|portalAccessStatus|projectionProvenance)\//.test(w.path))continue;
    fail('PILOT_WRITE_DENIED');
   }
   fail('PILOT_WRITE_DENIED');
  }
 }
}

async function evaluateRetentionReadiness(db,personId,options={}){
 const store=new RetentionPrepStore(db,{uid:'SYSTEM_RETENTION_PREP',expiresAt:Date.now()+60000});
 const domain=createDomain(x=>store.io(x));
 return db.runTransaction(async tx=>{
  return store.evaluate(()=>{
   const out=domain.run('(x)=>{const g=p=>nodeTx.get(p).data(),q=plan=>nodeDb.query(plan);const R=f4MemberRetentionPrep_();return {academic:R.evaluateAcademicIndependence(g,x.personId),rga:R.evaluateRgaPurgeEligibility(g,q,x.personId,x.options),cpf:R.evaluateCpfPurgeEligibility(g,q,x.personId,x.options),inventory:R.inventoryResidualCopies(g,q,x.personId,x.options)};}',{personId,options});
   return JSON.parse(out);
  },tx);
 },{readOnly:true});
}

async function evaluateRgaPurgeEligibility(db,personId,options={}){
 const store=new RetentionPrepStore(db,{uid:'SYSTEM_RETENTION_PREP',expiresAt:Date.now()+60000});
 const domain=createDomain(x=>store.io(x));
 return db.runTransaction(async tx=>{
  return store.evaluate(()=>{
   const out=domain.run('(x)=>{const g=p=>nodeTx.get(p).data(),q=plan=>nodeDb.query(plan);return f4MemberRetentionPrep_().evaluateRgaPurgeEligibility(g,q,x.personId,x.options);}',{personId,options});
   return JSON.parse(out);
  },tx);
 },{readOnly:true});
}

async function inventoryResidualCopies(db,personId,options={}){
 const store=new RetentionPrepStore(db,{uid:'SYSTEM_RETENTION_PREP',expiresAt:Date.now()+60000});
 const domain=createDomain(x=>store.io(x));
 return db.runTransaction(async tx=>{
  return store.evaluate(()=>{
   const out=domain.run('(x)=>{const g=p=>nodeTx.get(p).data(),q=plan=>nodeDb.query(plan);return f4MemberRetentionPrep_().inventoryResidualCopies(g,q,x.personId,x.options);}',{personId,options});
   return JSON.parse(out);
  },tx);
 },{readOnly:true});
}

async function runSyntheticPurge(db,input){
 if(ENVIRONMENT==='PROD'||PROJECT==='portal-geapa')fail('RETENTION_BLOCKED');
 const store=new RetentionPrepStore(db,{uid:'SYSTEM_RETENTION_PREP',expiresAt:Date.now()+60000});
 const domain=createDomain(x=>store.io(x));
 return store.transaction(()=>{
  const out=domain.run('(x)=>f4MemberRetentionPrep_().executeIdentifierPurge(nodeTx,plan=>nodeDb.query(plan),x,nodeConfig)',input);
  return JSON.parse(out);
 });
}

async function runPostRestoreSuppression(db,input){
 if(ENVIRONMENT==='PROD'||PROJECT==='portal-geapa')fail('RETENTION_BLOCKED');
 const store=new RetentionPrepStore(db,{uid:'SYSTEM_RETENTION_PREP',expiresAt:Date.now()+60000});
 const domain=createDomain(x=>store.io(x));
 return store.transaction(()=>{
  const out=domain.run('(x)=>{const g=p=>nodeTx.get(p).data(),q=plan=>nodeDb.query(plan);const R=f4MemberRetentionPrep_();const ctrl=g(R.CONTROL);if(!ctrl||ctrl.schemaVersion!=="retention-prep-control-v1"||ctrl.enabled!==true||ctrl.projectId!==nodeConfig.projectId)f4Core_().fail("PILOT_DISABLED");const plan=R.planPostRestoreSuppression(g,q,x);if(!plan.needed)return {status:"NO_REINTRODUCED_DATA",needed:false,activeScopes:plan.activeScopes,restoredTombstones:[]};for(const s of plan.sets)nodeTx.set(s.path,s.data);for(const d of plan.deletes)nodeTx.delete(d.path);return {status:"POST_RESTORE_SUPPRESSED",needed:true,activeScopes:plan.activeScopes,restoredTombstones:plan.restoredTombstones,deletedCount:plan.deletes.length,writtenCount:plan.sets.length,tombstones:plan.tombstones};}',input);
  return JSON.parse(out);
 });
}

function planPayloadRedaction(docs,operationId,now=Date.now()){
 const domain=createDomain(()=>{throw Error('UNEXPECTED_IO');});
 return JSON.parse(domain.run('(x)=>f4MemberRetentionPrep_().planOperationalPayloadSanitization(x.docs,x.op,x.now)',{docs,op:operationId,now}));
}

function planExpiredCommandRequests(snapshot,now=Date.now()){
 const domain=createDomain(()=>{throw Error('UNEXPECTED_IO');});
 return JSON.parse(domain.run('(x)=>f4MemberRetentionPrep_().planCommandRequestPurge(x.snapshot,x.now)',{snapshot,now}));
}

module.exports={
 RetentionPrepStore,
 evaluateRetentionReadiness,
 evaluateRgaPurgeEligibility,
 inventoryResidualCopies,
 runSyntheticPurge,
 runPostRestoreSuppression,
 planPayloadRedaction,
 planExpiredCommandRequests
};
