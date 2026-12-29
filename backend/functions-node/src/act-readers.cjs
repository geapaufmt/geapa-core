'use strict';
// Execute canonical Portal producers without business admissions or mutations.
// Bootstrap may repair only the authenticated caller's fenced SELF projections.
const {Store,decode}=require('./firestore.cjs');
const {buildDirectoryCompareTelemetry,MAX_COMPARE_ENTRIES}=require('./directory-compare-telemetry.cjs');
const {createDomain}=require('./domain.cjs');
const {authenticate,appCheckGate}=require('./auth.cjs');
const {CONTROL,validateControl}=require('./projection-recovery.cjs');
const {PROJECT,ROOT,fence,fail}=require('./environment.cjs');
const {routes:bootstrapRoutes}=require('./member-readers.cjs');
const {READER_ROUTES,BLOCKED_OPERATIONAL_READER_ROUTES}=require('./canonical-catalogs.cjs');
const {isActiveSelfMember}=require('./self-member-actor.cjs');
const MAX_SPECIALIZED_ROUTES=64;
function control(c,uid,route,linkedSynthetic=false,selfMemberActive=false){
 validateControl(c);
 const temporary=linkedSynthetic||require('./dev-institutional-reader-scope.cjs').admitted(c,uid,route,Date.now(),require('./environment.cjs').PRODUCTION);
 const dynamicSelf=c.selfMembersEnabled===true&&selfMemberActive===true;
 if(['DEV_READERS_OPERATIONAL','PROD_READERS_OPERATIONAL'].includes(c.mode)&&!c.actorUids.includes(uid)&&!temporary&&!dynamicSelf)fail('PILOT_DISABLED');
 if(['DEV_READERS_OPERATIONAL','PROD_READERS_OPERATIONAL'].includes(c.mode)&&BLOCKED_OPERATIONAL_READER_ROUTES.has(route))fail('CONFIG_CAPABILITY_DISABLED');
 const r=c.specializedReaders;
 if(r?.enabled!==true||!Array.isArray(r.actorUids)||!r.actorUids.length||r.actorUids.length>(require('./environment.cjs').PRODUCTION?128:16)||!r.actorUids.includes(uid)&&!temporary&&!dynamicSelf||
 !Array.isArray(r.routes)||!r.routes.length||r.routes.length>MAX_SPECIALIZED_ROUTES||r.routes.some(x=>typeof x!=='string'||!READER_ROUTES.has(x))||new Set(r.routes).size!==r.routes.length||!r.routes.includes(route))fail('PILOT_DISABLED');
 return c;
}
const DIRECTORY_ROUTES=new Set(['/admin/pessoas','/admin/pessoas/detalhe','/admin/pessoas/rga','/admin/pessoas/historico-minimo']);
class ReaderStore extends Store{
 constructor(db,identity,request,pinned){super(db,identity);this.request=request;this.pinned=pinned;this.specializedReaders=true;this.queryConcurrency=4;this.discoveryDiagnostics=request.route==='/admin/gestao-institucional'&&request.params?.section==='governance';if(request.route==='/admin/pessoas'||request.route==='/admin/pessoas/historico-minimo'||this.discoveryDiagnostics)this.maxCacheDocs=3300;}
 guard(){
  fence();const raw=this.hostRead(CONTROL);
  const linked=require('./dev-linked-reader-scope.cjs').admitted(p=>this.hostRead(p),this.identity.uid,this.request.route,Date.now(),require('./environment.cjs').PRODUCTION);
  const selfMemberActive=Boolean(raw?.selfMembersEnabled===true&&!raw.actorUids?.includes(this.identity.uid)&&!linked&&isActiveSelfMember(p=>this.hostRead(p),this.identity.uid,Date.now(),{allowEgresso:true}));
  const c=control(raw,this.identity.uid,this.request.route,linked,selfMemberActive);
  if(this.pinned&&JSON.stringify(c)!==JSON.stringify(this.pinned))fail('ACCESS_REVOKED');
  if(this.request.route==='/admin/pessoas/dados-cadastrais')this.hostRead('peopleCadastralControl/current');
  if(DIRECTORY_ROUTES.has(this.request.route))this.hostRead('peopleDirectoryControl/current');
  this.control=c;return c;
 }
 onResolvedRound(s){
  if(!DIRECTORY_ROUTES.has(this.request.route))return;
  try{
   const ctrlEntry=s.cache.get('peopleDirectoryControl/current');
   this.finalDirectoryControl=ctrlEntry?.exists&&ctrlEntry.encoded?decode(ctrlEntry.encoded):null;
   this.finalDirectoryCompare=Array.isArray(s.directoryCompare)?s.directoryCompare.slice():[];
   this.finalDirectoryCompareCapped=s.directoryCompareCapped===true;
   this.finalDirectoryCompareFailed=s.directoryCompareFailed===true;
  }catch{
   this.finalDirectoryControl=null;
   this.finalDirectoryCompare=[];
   this.finalDirectoryCompareCapped=false;
   this.finalDirectoryCompareFailed=true;
  }
 }
 io(raw){
  const x=JSON.parse(raw);
  if(x.kind==='directoryCompare'){
   if(!require('./environment.cjs').PRODUCTION&&DIRECTORY_ROUTES.has(this.request.route)&&this.active){
    try{
     if(!Array.isArray(this.active.directoryCompare))this.active.directoryCompare=[];
     if(this.active.directoryCompare.length<MAX_COMPARE_ENTRIES)this.active.directoryCompare.push(x.entry);
     else this.active.directoryCompareCapped=true;
    }catch{this.active.directoryCompareFailed=true;}
   }
   return 'null';
  }
  if(x.kind==='auditClock'){if(!this.active?.native)fail('TRANSACTION_REQUIRED');return JSON.stringify(this.active.preparationAt);}
  if(['preview','preparationClock'].includes(x.kind)||x.kind==='write'&&!bootstrapRoutes.includes(this.request.route))fail('PILOT_WRITE_DENIED');
  if(x.kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:false,executor:'CANONICAL_READ_ONLY',epoch:this.control.revision,settings:{commands:this.control.readModelCommands,policyIds:this.control.policyIds,admissionsPerHour:0,jobs:[],activityAgendaDirect:false}});
  // Resolve the directory's prefetched states before deciding which aggregates
  // need derivation. Unknown discovery placeholders are not missing projections.
  if(x.kind==='getAll'&&['/admin/membros','/admin/pessoas','/admin/pessoas/detalhe','/admin/pessoas/historico-minimo'].includes(this.request.route)){
   const result=super.io(raw);
   if(x.paths.some(p=>!this.active.cache.has(p)))fail('DISCOVERY_READ_PENDING');
   return result;
  }
  return super.io(raw);
 }
 validateWrites(s){
  if(!bootstrapRoutes.includes(this.request.route)){if(s.writes.length)fail('PILOT_WRITE_DENIED');return;}
  require('./member-readers.cjs').validateWrites(s,this.request,this.identity.uid);
 }
 async transaction(fn){
  this.metrics.transactions++;const started=performance.now();
  const derivedWriter=bootstrapRoutes.includes(this.request.route)&&!['/admin/pessoas','/admin/pessoas/detalhe','/meu-vinculo/notificacoes'].includes(this.request.route);
  try{return await this.db.runTransaction(async native=>{this.metrics.transactionAttempts++;return this.evaluate(fn,native);},derivedWriter?{}:{readOnly:true});}
  finally{this.metrics.transactionWallMs=(this.metrics.transactionWallMs||0)+performance.now()-started;}
 }
}
function contract(body){
 if(!body||Object.keys(body).sort().join()!=='action,request'||body.action!=='actRead'||!body.request||Array.isArray(body.request))fail('COMMAND_PAYLOAD_INVALID');
 const q=body.request,keys=q.route==='/atividades/chamada'?['activityId',...(Object.hasOwn(q,'readOnly')?['readOnly']:[]),'route']:['params','route'];
 if(Object.keys(q).sort().join()!==keys.join()||typeof q.route!=='string'||q.route.length>128)fail('COMMAND_PAYLOAD_INVALID');
 if(q.route==='/atividades/chamada'&&Object.hasOwn(q,'readOnly')&&typeof q.readOnly!=='boolean')fail('COMMAND_PAYLOAD_INVALID');
 return q;
}
async function readAct({db,auth,appCheck,token,appCheckToken,origin,body,hooks={},workspacePhase=null,telemetry=null,gateRecheck=null}){
 const started=performance.now(),request=contract(body),timing={authMs:0,authCalls:0};
 if(!fence().emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 const verify=async()=>{const t=performance.now();timing.authCalls++;try{return await authenticate(auth,token);}finally{timing.authMs+=performance.now()-t;}};
 let probe=null,store=null;
 try{
  const identity=await verify();probe=new ReaderStore(db,identity,request);let sectoralCadastral=null,sectoralDirectory=null;
  const pinned=await probe.read(()=>{const c=probe.guard();if(request.route==='/admin/pessoas/dados-cadastrais')sectoralCadastral=probe.hostRead('peopleCadastralControl/current')??null;if(DIRECTORY_ROUTES.has(request.route))sectoralDirectory=probe.hostRead('peopleDirectoryControl/current')??null;return c;});
  if(sectoralCadastral!==null){
   if(sectoralCadastral.schemaVersion!=='people-cadastral-control-v1'||sectoralCadastral.enabled!==true||sectoralCadastral.browserEnabled!==true||(sectoralCadastral.projectId!==undefined&&sectoralCadastral.projectId!==PROJECT)||sectoralCadastral.appCheck?.mode!=='REQUIRED'||!Array.isArray(sectoralCadastral.appCheck.appIds)||!sectoralCadastral.appCheck.appIds.length)fail('ACCESS_REVOKED');
  }
  const enforceSectoralDirectory=Boolean(sectoralDirectory!==null&&sectoralDirectory.mode==='SECTORAL');
  if(enforceSectoralDirectory){
   if(sectoralDirectory.schemaVersion!=='people-directory-control-v1'||sectoralDirectory.enabled!==true||sectoralDirectory.browserEnabled!==true||(sectoralDirectory.projectId!==undefined&&sectoralDirectory.projectId!==PROJECT)||sectoralDirectory.appCheck?.mode!=='REQUIRED'||!Array.isArray(sectoralDirectory.appCheck.appIds)||!sectoralDirectory.appCheck.appIds.length)fail('ACCESS_REVOKED');
  }
  const at=performance.now();try{await appCheckGate(appCheck,appCheckToken,pinned,origin);if(sectoralCadastral!==null)await appCheckGate(appCheck,appCheckToken,sectoralCadastral,origin);if(enforceSectoralDirectory)await appCheckGate(appCheck,appCheckToken,sectoralDirectory,origin);}finally{timing.appCheckMs=performance.now()-at;}
  if(telemetry&&typeof telemetry==='object'&&READER_ROUTES.has(request.route))telemetry.route=request.route;
  store=new ReaderStore(db,identity,request,pinned);const domain=createDomain(x=>store.io(x));
 if(hooks.queryConcurrency===1)store.queryConcurrency=1;
 hooks.configureDomain?.(domain);
 const run=(fn,x)=>{const v=domain.run(fn,x);return v===undefined?undefined:JSON.parse(v);};
 run('(x)=>nodeIdentity(x)',identity);
 if(!workspacePhase&&!bootstrapRoutes.includes(request.route)&&!run('(r)=>f4ActivitiesPortalReaderRoutes_().includes(r)',request.route))fail('COMMAND_TYPE_INVALID');
 if(!run('(commands)=>commands.every(c=>Object.prototype.hasOwnProperty.call(f4ActivitiesContracts_(),c))',pinned.readModelCommands))fail('PILOT_DISABLED');
 // All domain reads, policies and epochs use one consistent Firestore snapshot.
 // Token revocation is checked again before returning any private response.
 store.beforeWrites=gateRecheck?(tx=>gateRecheck(tx)):null;
 store.beforeCommit=async()=>{
  await hooks.beforeReturn?.();await verify();
  if(request.route==='/admin/pessoas/dados-cadastrais'){
   const currentSectoral=store.hostRead('peopleCadastralControl/current')??null;
   if(JSON.stringify(currentSectoral)!==JSON.stringify(sectoralCadastral))fail('ACCESS_REVOKED');
  }
  if(DIRECTORY_ROUTES.has(request.route)){
   const currentDir=store.hostRead('peopleDirectoryControl/current')??null;
   if(JSON.stringify(currentDir)!==JSON.stringify(sectoralDirectory))fail('ACCESS_REVOKED');
  }
  const linked=require('./dev-linked-reader-scope.cjs').admitted(p=>store.hostRead(p),identity.uid,request.route,Date.now(),require('./environment.cjs').PRODUCTION);const selfMemberActive=Boolean(pinned?.selfMembersEnabled===true&&!pinned.actorUids?.includes(identity.uid)&&!linked&&isActiveSelfMember(p=>store.hostRead(p),identity.uid,Date.now(),{allowEgresso:true}));control(pinned,identity.uid,request.route,linked,selfMemberActive);
  if(gateRecheck)await gateRecheck();
  // A read-only SDK transaction need not issue a commit. Explicitly recheck the
  // observed authorization/epoch versions after producing the DTO.
  const paths=[...store.active.touched].filter(p=>/^(editorialControl|canonicalEditorial|canonicalEditorialHistory|institutionalGovernance|institutionalOperationalParameters|institutionalParameter|institutionalDirectory|institutionalEditControl|institutionalIdentity|institutionalRegistry|institutionalNorm|institutionalEnrollmentNotice|institutionalCourseIndex\/|institutionalPresentation|institutionalVisibilityControl|institutionalPresidentialSubstitutions\/|institutionalRoleCompetencyCatalogs\/|activityPolicies\/|presentationCycles\/|commandExecutorRoutes\/|actFlowExecutorScopes\/|member|peopleCadastralControl\/|peopleDirectoryControl\/|coreDevAdmins\/|coreDevAdministrativeGrants\/|coreDevLinkedReaderGrants\/|projectionRecoveryControl\/|actStorageControl\/|actHistoricalFile|presentationArtifacts\/|canonicalPresentations\/|canonicalActivities\/|activityRectificationProposals\/|activityExecutorControl\/|portalReaderControl\/|portalReaderResourceFences\/|activityAttendanceRegistry\/|presentationCapacityHeads\/registry$)/.test(p));
  for(let i=0;i<paths.length;i+=180){
   const part=paths.slice(i,i+180),docs=await store.measure(()=>db.getAll(...part.map(p=>store.ref(p))));store.metrics.reads+=part.length;
   docs.forEach((d,j)=>{const old=store.active.cache.get(part[j]);if(d.exists!==old.exists||d.exists&&require('./firestore.cjs').encode(d.updateTime).timestampValue!==old.stamp)fail('ACCESS_REVOKED');});
  }
 };
 const result=await store.transaction(()=>{
  let storage;
  if(workspacePhase?.storage&&!/^APR-/.test(request.params?.idApresentacao||''))storage=require('./storage-control.cjs').check(p=>store.hostRead(p),identity.uid,store.hostRead('activityExecutorControl/current'));
  const result=workspacePhase?run('(x)=>nodeWorkspaceRead(x)',{...workspacePhase,request}):run('(q)=>nodeActRead(q)',request);
  if(storage&&result.plan.settings.provider==='GOOGLE_CLOUD_STORAGE')require('./storage-control.cjs').effect(p=>store.hostRead(p),storage,result.plan.request.effectId,identity.uid,false);
  return result;
 });
 if(Buffer.byteLength(JSON.stringify(result))>(workspacePhase?36*1024*1024:700000))fail('SCOPE_TOO_LARGE');
  return {route:request.route,result,...(store.discoveryDiagnostics?{readDiscovery:{rounds:store.metrics.discoveryRounds,trace:store.discoveryTrace||[]}}:{}),metrics:{...store.metrics,...timing,controlReads:probe.metrics.reads,controlSdkCalls:probe.metrics.sdkCalls,totalMs:Math.round(performance.now()-started)}};
 }finally{
  if(telemetry&&typeof telemetry==='object'){
   Object.assign(telemetry,timing,probe?{controlReads:probe.metrics.reads,controlSdkCalls:probe.metrics.sdkCalls}:{},store?store.metrics:{});
   if(!require('./environment.cjs').PRODUCTION&&DIRECTORY_ROUTES.has(request.route)&&store?.finalDirectoryControl?.mode==='COMPARE'){
    try{
     const cmpTelemetry=buildDirectoryCompareTelemetry(request.route,store);
     if(cmpTelemetry)telemetry.directoryCompare=cmpTelemetry;
    }catch{
     telemetry.directoryCompare={schemaVersion:'directory-compare-telemetry-v1',operation:request.route==='/admin/pessoas'?'LIST':request.route==='/admin/pessoas/detalhe'?'DETAIL':request.route==='/admin/pessoas/rga'?'RGA':'HISTORICAL_MINIMUM',controlRevision:null,catalogVersionPresent:false,requests:1,evaluatedGroups:0,processedTargets:0,scope:'NONE',outcomeCounts:{COLLECTION_ERROR:1},divergenceCounts:{},targetDivergenceCounts:{},coverageLimits:[],technicalErrorCodes:['COMPARE_COLLECTION_ERROR'],collectionStatus:'COLLECTION_FAILED'};
    }
   }
  }
 }
}
module.exports={readAct,ReaderStore,contract,control,bootstrapRoutes,MAX_SPECIALIZED_ROUTES};
