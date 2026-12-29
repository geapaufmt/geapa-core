'use strict';
const {Store,decode,encode}=require('./firestore.cjs'),{createDomain}=require('./domain.cjs');
const {fence,fail,SHARED,EXECUTOR,PROJECT,PRODUCTION,profile}=require('./environment.cjs'),{authenticate,appCheckGate}=require('./auth.cjs');
const {windowLive}=require('./execution-window.cjs');
const {isActiveSelfMember}=require('./self-member-actor.cjs');
const {resolveValidatedRouteForAction,resolveCanonicalCommandTypeForAction}=require('./canonical-catalogs.cjs');
const CONTROL='memberExecutorControl/current';
const SELF_MEMBER_COMMANDS=['members.self.update','members.voluntary.submit'];
const types=['members.attendance.record','members.discipline.dismiss','members.self.update','members.profile.correct','members.ingress.execute','members.voluntary.submit','members.voluntary.review','members.membership.voluntaryExit','members.onboarding.complete'];
function control(c,uid,candidate=false,selfMemberActive=false){fence();if(!SHARED||c?.schemaVersion!=='member-executor-control-v1'||c.projectId!==PROJECT||!c.enabled||!windowLive(c,Date.now())||!Array.isArray(c.actorUids)||c.actorUids.length>(require('./environment.cjs').PRODUCTION?128:16)||(c.selfMembersEnabled!==undefined&&c.selfMembersEnabled!==true)||(!candidate&&!c.actorUids.includes(uid)&&!(c.selfMembersEnabled===true&&selfMemberActive===true))||!Array.isArray(c.scopeIds)||!c.scopeIds.length||c.scopeIds.length>4||!c.scopeIds.every(x=>/^[A-Za-z0-9_-]{1,48}$/.test(x))||c.appCheck?.mode!=='REQUIRED'||c.browserEnabled!==true)fail('PILOT_DISABLED');return c;}
class MemberStore extends Store{
 constructor(...args){super(...args);this.specializedReaders=true;this.queryConcurrency=4;}
 guard(){const raw=this.hostRead(CONTROL);const selfMemberActive=Boolean(raw?.selfMembersEnabled===true&&!this.candidate&&!raw.actorUids?.includes(this.identity?.uid)&&isActiveSelfMember(p=>this.hostRead(p),this.identity?.uid,Date.now()));const c=control(raw,this.identity?.uid,this.candidate,selfMemberActive);if(this.pinned&&JSON.stringify(c)!==this.pinned)fail('ACCESS_REVOKED');this.pinned=JSON.stringify(c);this.control=c;this.selfMemberOnly=Boolean(!this.candidate&&!c.actorUids.includes(this.identity?.uid)&&c.selfMembersEnabled===true&&selfMemberActive);if(this.selfMemberOnly&&this.bindingUid)fail('ACCESS_REVOKED');for(const id of c.scopeIds)this.hostRead('memberExecutorScopes/'+id);return c;}
 io(raw){const x=JSON.parse(raw);if(x.kind==='auditClock'){if(!this.active?.native)fail('TRANSACTION_REQUIRED');return JSON.stringify(this.active.preparationAt);}if(x.kind==='pilotConfig')return JSON.stringify({root:'',shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],admissionsPerHour:20,jobs:[],activityAgendaDirect:false}});return super.io(raw);}
 validateWrites(s){
  if(this.terminalStatus){if(s.writes.length)fail('PILOT_WRITE_DENIED');return;}
  const op=this.operationId,person=this.personId;
  if(s.writes.length&&!person)fail('PILOT_RESOURCE_DENIED');
  const scoped=this.control.scopeIds.map(id=>this.hostRead('memberExecutorScopes/'+id));if(s.missing.size)return;
  const draft=scoped.some(v=>v?.projectId===PROJECT&&v.synthetic===!PRODUCTION&&v.preregistrationDrafts===true)&&this.inDraftScope?.(person,this.prepared);
  const fresh=person==='P_'+op&&this.prepared?.payload.operation==='PRE_REGISTER'&&scoped.some(v=>v?.projectId===PROJECT&&v.synthetic===!PRODUCTION&&v.approvalRefs?.includes(this.prepared.payload.approvalRef));
  const byEnrollment=(this.candidate||this.prepared?.commandType==='members.ingress.execute')&&
   scoped.some(v=>v?.synthetic===!PRODUCTION&&v.projectId===PROJECT&&this.inEnrollmentScope(person,v.approvalRefs));
  if(s.missing.size)return;
  const eligible=method=>{try{return JSON.parse(createDomain(raw=>{const q=JSON.parse(raw);if(q.kind!=='get')fail('SDK_OPERATION_DENIED');const value=this.hostRead(q.path);return JSON.stringify(value===undefined?null:encode(value));}).run('(x)=>'+method+'(nodeRead,x,Date.now())',person));}catch(e){if(s.missing.size)return false;throw e;}};
  const dynamic=this.prepared?.commandType==='members.profile.correct'&&scoped.some(v=>v?.synthetic===!PRODUCTION&&v.projectId===PROJECT&&v.profileCorrectionCurrentMembers===true)&&eligible('f4MemberProfileTargetEligible_');
  const bindingDynamic=(this.bindingAdministrative===true||this.bindingUid&&this.prepared?.commandType==='members.binding.associate')&&scoped.some(v=>v?.synthetic===!PRODUCTION&&v.projectId===PROJECT&&v.bindingCurrentMembers===true)&&eligible('f4MemberBindingTargetEligible_');
  const selfDynamic=SELF_MEMBER_COMMANDS.includes(this.prepared?.commandType)&&scoped.some(v=>v?.synthetic===!PRODUCTION&&v.projectId===PROJECT&&v.selfCurrentMembers===true)&&this.hostRead('memberAuthBindings/'+this.identity?.uid)?.idPessoa===person&&eligible('f4MemberProfileTargetEligible_');
  if(s.missing.size)return;
  if(!scoped.some(v=>v?.synthetic===!PRODUCTION&&v.projectId===PROJECT&&v.personIds?.includes(person))&&!fresh&&!draft&&!byEnrollment&&!dynamic&&!bindingDynamic&&!selfDynamic)fail('PILOT_RESOURCE_DENIED');
  const technical=['memberAdmissionTickets','memberAdmissionCounters','memberAdmissionUses','commandProvenance','commandRequests','commandReceipts','commandLedger','commandTombstones','commandLeases','commandReconciliation','memberAudit','commandProjectionInvalidations','commandExecutorOwners','commandExecutorRoutes'];
  const personCollections=['memberAttendanceCases','memberIdentities','memberIdentifiers','memberIdentifierClaims','memberPrivateProfiles','memberCommunicationPreferences','memberLinks','memberEvents','memberAggregateHeads','memberCurrentStates','memberStatusViews','memberScopeGrants','memberPortalProfiles','memberPublicProfiles','memberCurrentFunctions','memberCurrentDirectors','memberTransitionQueue','memberAuthzSubjects','memberVoluntaryRequests','memberVoluntaryIndexes','memberEnrollments','memberEnrollmentIndexes','memberAdmissionApprovals','memberAdmissionApprovalIndexes','memberEnrollmentFacts','memberProfileCorrections','memberProfileCorrectionIndexes','memberNotifications','memberNotificationIndexes'];
  for(const w of s.writes){const [col,id]=w.path.split('/'),d=w.mode==='delete'?null:decode(w.data),old=this.hostRead(w.path);if(s.missing.size)return;if(w.mode==='delete'){if(['memberCurrentFunctions','memberCurrentDirectors','memberFunctionProofs'].includes(col)&&id===person&&w.path.split('/')[2]==='items'&&w.path.split('/').length===4)continue;fail('PILOT_WRITE_DENIED');}
   if(col==='memberEnrollmentSessions'&&this.opening&&id===this.identity.uid&&d.uid===id&&d.personId===person&&d.environment===profile.environment&&d.projectId===PROJECT)continue;
   if(this.preparation&&!['memberPreparedIntents','devProtectedInputs','memberEvidenceContents','memberEvidenceAttestations'].includes(col))fail('PILOT_WRITE_DENIED');
   if(['memberPreparedIntents','devProtectedInputs'].includes(col)){if(id!==op||d.ownerUid!==this.identity.uid)fail('PILOT_WRITE_DENIED');continue;}
   if(col==='memberEvidenceContents'){if(d.target?.personId!==person)fail('PILOT_WRITE_DENIED');continue;}
   if(col==='memberEvidenceAttestations'){if(id!=='MVE_'+op||d.holderId!==person)fail('PILOT_WRITE_DENIED');continue;}
   if(technical.includes(col)){if(['commandRequests','commandReceipts','commandLedger','commandProvenance','commandLeases','commandExecutorOwners','commandProjectionInvalidations'].includes(col)&&id!==op)fail('PILOT_WRITE_DENIED');if(col==='commandExecutorRoutes'&&id!==this.routeId)fail('PILOT_WRITE_DENIED');continue;}
   if(w.path==='projectionRecoveryControl/current'&&((this.bindingUid&&this.prepared?.commandType==='members.binding.associate')||(this.candidate&&this.prepared?.commandType==='members.onboarding.complete'&&this.prepared?.payload?.action==='COMPLETE'))){
    const enrolledUid=this.bindingUid||this.identity.uid;
    if(!old||!Number.isSafeInteger(old.revision)||!Array.isArray(old.specializedReaders?.actorUids)||(old.actorUids===undefined?!!old.mode:!Array.isArray(old.actorUids))||d.revision!==old.revision+1)fail('PILOT_WRITE_DENIED');
    const baseActors=Array.isArray(old.actorUids)?old.actorUids:[];
    const expected={...old,revision:old.revision+1,actorUids:[...new Set([...baseActors,enrolledUid])],specializedReaders:{...old.specializedReaders,actorUids:[...new Set([...old.specializedReaders.actorUids,enrolledUid])]}};
    if(JSON.stringify(encode(d))!==JSON.stringify(encode(expected)))fail('PILOT_WRITE_DENIED');continue;
   }
   if(col==='institutionalAccounts'&&id===person)continue;
   if(this.prepared?.commandType==='members.discipline.dismiss'&&!this.preparation){
    const intent=this.hostRead('memberPreparedIntents/'+op),check=intent?.operationalChecks,source=check?.sources?.map(s=>s.path)||[];
    if(s.missing.size)return;
    if(intent?.disciplineContext&&check?.personId===person){
     const roots=['presentationUnitHeads','presentationObligations','calendarAssignments','presentationSessions','presentationQuotaOccupancies','presentationQuotaBuckets','presentationDynamicOccupancies','presentationCapacityHeads','presentationClaims'];
     const root=col+'/'+id;
     if(roots.includes(col)&&source.includes(root)&&old&&w.path.split('/').length===2&&d.operationId===op&&d.revision===old.revision+1)continue;
     if(roots.includes(col)&&source.includes(root)&&w.path.split('/').length===4&&w.path.split('/')[2]==='revisions'&&!old&&d.operationId===op&&d.snapshot?.operationId===op)continue;
     if(col==='publicPresentations'&&source.includes('canonicalPresentations/'+id)&&old&&d.published===false&&d.revision===old.revision+1)continue;
     if(w.path==='portalReaderResourceFences/activities'&&d.revision===(old?.revision||0)+1)continue;
    }
   }
   if(col==='projectionProvenance'&&['memberPortalProfiles/'+person,'memberStatusViews/'+person].includes(d.target)&&id==='M1_'+d.target.replace('/','_'))continue;
   if(w.path==='portalAccessStatus/'+person+'/state/current'||col==='memberFunctionProofs'&&id===person)continue;
   if(w.path==='presentationMemberViews/'+person){if(!old||d.state!=='INVALIDATED'||d.viewEpoch!==old.viewEpoch+1)fail('PILOT_WRITE_DENIED');continue;}
   if(personCollections.includes(col)){const owner=d.idPessoa||d.personId||(id===person?person:null),prior=old&&(old.idPessoa||old.personId||(id===person?person:null));if(owner!==person||old&&prior!==person)fail('PILOT_RESOURCE_DENIED');continue;}
   if(['memberAuthBindings','portalUsers','portalAccessStatus'].includes(col)){if(d.idPessoa!==person||old&&old.idPessoa!==person||!(this.bindingUid===id||this.candidate&&id===this.identity.uid||this.control.actorUids.includes(id)))fail('PILOT_RESOURCE_DENIED');continue;}
   if(col==='jobOutbox'&&d.kind==='MEMBERS_NOTIFICATION'&&d.mode==='DRY_RUN'&&d.projectId===PROJECT&&d.environment===profile.environment&&d.personId===person&&(id===op||(d.event==='ENROLLMENT_ACTIVATED_PRESIDENCY'&&d.sourceOperationId===op)))continue;
   if(col==='institutionalEnrollmentNotices'&&!this.preparation&&this.prepared?.commandType==='members.onboarding.complete'&&this.prepared?.payload?.action==='COMPLETE'){
    const enrollmentId=this.prepared.target?.enrollmentId;
    const hasLinkWrite=s.writes.some(xw=>xw.mode!=='delete'&&xw.path==='memberLinks/V_'+enrollmentId&&(()=>{const ld=decode(xw.data);return ld?.idPessoa===person&&ld.endDate===null;})());
    const textSafe=t=>typeof t==='string'&&t.length>0&&t.length<=300&&!/[^\s@]+@[^\s@]+\.[^\s@]+/.test(t)&&!/\b\d{11,14}\b/.test(t)&&!/\d{3}\.\d{3}\.\d{3}-\d{2}/.test(t);
    const genericTitle='Novo membro integrado ao GEAPA';
    const genericBody='Um novo membro concluiu o ingresso no grupo. Consulte o Diretório de Pessoas para mais informações.';
    if(/^[a-f0-9]{32}$/.test(id)&&hasLinkWrite&&d.schemaVersion==='institutional-enrollment-notice-v1'&&d.id===id&&d.enrollmentId===enrollmentId&&d.linkId==='V_'+enrollmentId&&d.personId===person&&d.sourceOperationId===op&&d.event==='ENROLLMENT_ACTIVATED_PRESIDENCY'&&d.targetRoute==='admin-membros'&&d.active===true&&Number.isSafeInteger(d.createdAt)&&textSafe(d.title)&&textSafe(d.body)&&d.title===genericTitle&&d.body===genericBody)continue;
    fail('PILOT_WRITE_DENIED');
   }
   if(w.path==='institutionalEnrollmentNoticeIndex/active'&&!this.preparation&&this.prepared?.commandType==='members.onboarding.complete'&&this.prepared?.payload?.action==='COMPLETE'){
    const enrollmentId=this.prepared.target?.enrollmentId;
    const noticeWrite=s.writes.find(xw=>xw.mode!=='delete'&&xw.path.startsWith('institutionalEnrollmentNotices/')&&(()=>{const nd=decode(xw.data);return nd?.enrollmentId===enrollmentId&&nd.personId===person&&nd.sourceOperationId===op;})());
    const noticeId=noticeWrite?noticeWrite.path.split('/')[1]:null;
    const prevIds=Array.isArray(old?.noticeIds)?old.noticeIds:[];
    const expectedIds=noticeId?[noticeId,...prevIds.filter(x=>x!==noticeId)].slice(0,50):null;
    if(noticeId&&d.schemaVersion==='institutional-enrollment-notice-index-v1'&&d.id==='active'&&d.revision===(old?.revision||0)+1&&Number.isSafeInteger(d.updatedAt)&&Array.isArray(d.noticeIds)&&JSON.stringify(d.noticeIds)===JSON.stringify(expectedIds))continue;
    fail('PILOT_WRITE_DENIED');
   }
   if(col==='memberPreRegistrationDrafts'&&this.prepared?.commandType==='members.ingress.execute'&&this.prepared?.payload?.operation==='PRE_REGISTER'&&this.prepared?.payload?.sourcePreregDraftId===id&&old&&old.schemaVersion==='member-prereg-draft-v1'&&old.status==='CONFIRMED_BY_RH'&&!old.linkedEnrollmentId&&d.revision===old.revision+1&&d.linkedEnrollmentId===op)continue;
   if(w.path==='portalReaderControl/current'){if(!old||d.generation!==old.generation+1)fail('PILOT_WRITE_DENIED');for(const k of Object.keys(old))if(k!=='generation'&&JSON.stringify(encode(old[k]))!==JSON.stringify(encode(d[k])))fail('PILOT_WRITE_DENIED');continue;}
   if(w.path==='portalReaderResourceFences/members_operations'){if(d.revision!==(old?.revision||0)+1)fail('PILOT_WRITE_DENIED');continue;}
   if(w.path==='presentationCapacityHeads/registry'){if(!old||d.membersEpoch!==old.membersEpoch+1)fail('PILOT_WRITE_DENIED');for(const k of Object.keys(old))if(!['membersEpoch','revision','updatedAt'].includes(k)&&JSON.stringify(encode(d[k]))!==JSON.stringify(encode(old[k])))fail('PILOT_WRITE_DENIED');continue;}
   if(w.path==='memberInstitutionalCodeCounters/current'){if(this.preparation||this.prepared?.commandType!=='members.ingress.execute'||!['PRE_REGISTER','RECORD_INGRESS'].includes(this.prepared?.payload?.operation)||!old||old.enabled!==true||!Number.isSafeInteger(old.revision)||!Number.isSafeInteger(old.lastIssued)||d.schemaVersion!=='member-institutional-code-counter-v1'||d.id!=='current'||d.enabled!==true||d.revision!==old.revision+1||d.lastIssued!==old.lastIssued+1||d.maxNumber!==999999||d.lastIssued>d.maxNumber||d.lastPersonId!==person||d.lastCode!=='GEAPA-'+String(d.lastIssued).padStart(6,'0'))fail('PILOT_WRITE_DENIED');continue;}
   fail('PILOT_WRITE_DENIED');
  }
 }
}
async function executeMember({db,auth,appCheck,token,appCheckToken,origin,body,hooks={},bindingAdmin=null,telemetry=null,gateRecheck=null}){
 const acceptedTypes=bindingAdmin?[...types,'members.binding.associate']:types;
 const started=performance.now(),env=fence(),phases={authCalls:0,authMs:0};if(!env.emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!body||Object.keys(body).sort().join()!=='action,request'||!['memberPrepare','memberExecute','memberStatus','memberRecover','memberEnrollmentOpen','memberEnrollmentRead','memberEnrollmentPrepare','memberLegacyRegistrationStatus','memberRegistrationApproval','memberInspectRga'].includes(body.action))fail('COMMAND_TYPE_INVALID');
 const phase=async(name,fn)=>{const t=performance.now();try{return await fn();}finally{phases[name]=(phases[name]||0)+performance.now()-t;}};
 const verifyActor=async()=>{phases.authCalls++;return phase('authMs',()=>authenticate(auth,token));};
 let store=null,key=null,result=null,validatedOperationId=null,validatedCommandType=null,validatedRoute=null;
 try{
 const identity=await verifyActor();store=new MemberStore(db,identity);const domain=createDomain(x=>store.io(x));
 const run=(fn,v)=>{const r=domain.run(fn,v);return r===undefined?undefined:JSON.parse(r);};run('(x)=>nodeIdentity(x)',identity);
 // Candidate requests can only enter the invitation family and its owner-bound receipt.
 const receiptLookup=['memberRecover','memberStatus'].includes(body.action)&&body.request?.commandType==='members.onboarding.complete';
 let candidate=body.action.startsWith('memberEnrollment')||
  ['memberRecover','memberStatus','memberExecute'].includes(body.action)&&body.request?.commandType==='members.onboarding.complete'&&(body.action!=='memberExecute'||body.request.payload?.operation==='ENROLLMENT');
 store.candidate=candidate;
 store.inDraftScope=(person,r)=>{
  if(!r){const index=store.hostRead('memberEnrollmentIndexes/'+person);if(!index?.activeEnrollmentId)return false;r={commandType:'members.onboarding.complete',target:{personId:person,enrollmentId:index.activeEnrollmentId},payload:{operation:'ENROLLMENT'}};}
  return JSON.parse(createDomain(raw=>{const q=JSON.parse(raw);if(q.kind!=='get')fail('SDK_OPERATION_DENIED');const value=store.hostRead(q.path);return JSON.stringify(value===undefined?null:encode(value));}).run('(r)=>f4MemberExecutor_().draftScope(nodeRead,r,{preregistrationDrafts:true})',r));
 };
 store.inEnrollmentScope=(person,refs)=>{
  if(!/^P_[a-f0-9]{32}$/.test(person)||!Array.isArray(refs))return false;
  const enrollment=store.hostRead('memberEnrollments/'+person.slice(2));
  return !!enrollment&&run('(q)=>f4MemberExecutor_().enrollmentScope(()=>q.enrollment,q.person,q.refs)',{person,refs,enrollment});
 };
 await store.read(()=>store.guard());await phase('appCheckMs',()=>appCheckGate(appCheck,appCheckToken,store.control,origin));store.beforeWrites=gateRecheck?(tx=>gateRecheck(tx)):null;store.beforeCommit=async()=>{await verifyActor();if(bindingAdmin)await bindingAdmin.recheck();if(gateRecheck)await gateRecheck();};
 if(body.action==='memberLegacyRegistrationStatus'){
  if(PRODUCTION||store.selfMemberOnly)fail('DESTINATION_INVALID');
  store.terminalStatus=true;
  const dto=await store.transaction(()=>{store.guard();return run('(key)=>f4DevAdministrativeAccess_().terminalRegistration(nodeRead,nodeActor,Date.now(),key)',body.request);});
  return {dto,metrics:{...store.metrics,...phases,totalMs:performance.now()-started}};
 }
 if(store.control.commandTypes!==undefined&&(!Array.isArray(store.control.commandTypes)||!store.control.commandTypes.length||!store.control.commandTypes.every(t=>[...types,'members.binding.associate'].includes(t))))fail('PILOT_DISABLED');
 const commandEnabled=t=>!store.control.commandTypes||store.control.commandTypes.includes(t);
 if(body.action==='memberRegistrationApproval'){
  if(store.selfMemberOnly||!commandEnabled('members.ingress.execute')||store.control.portalRoutes&&!store.control.portalRoutes.includes('/admin/ingressos-membros/cadastrar'))fail('PILOT_RESOURCE_DENIED');
  store.terminalStatus=true;
  const result=await store.transaction(()=>{store.guard();return run('(q)=>f4MemberOperationalReader_({config:nodeConfig,identity:nodeActor,clock:Date.now}).registrationApproval(q)',body.request);});
  return {result,metrics:{...store.metrics,...phases,totalMs:performance.now()-started}};
 }
 if(body.action==='memberInspectRga'){
  if(store.selfMemberOnly||(!commandEnabled('members.ingress.execute')&&!commandEnabled('members.courseCatalog.manage')))fail('PILOT_RESOURCE_DENIED');
  store.terminalStatus=true;
  const result=await store.transaction(()=>{store.guard();return run('(q)=>f4MemberOperationalReader_({config:nodeConfig,identity:nodeActor,clock:Date.now}).inspectRga(q)',body.request);});
  return {result,metrics:{...store.metrics,...phases,totalMs:performance.now()-started}};
 }
 if(body.action.startsWith('memberEnrollment')&&!commandEnabled('members.onboarding.complete'))fail('PILOT_DISABLED');
 if(body.action==='memberPrepare'&&store.control.portalRoutes&&!store.control.portalRoutes.includes(body.request?.route))fail('PILOT_RESOURCE_DENIED');
 let receiptEnrollment;
 if(receiptLookup){
  if(!/^[a-f0-9]{32}$/.test(body.request.operationId)||!/^[a-f0-9]{64}$/.test(body.request.digest))fail('COMMAND_PAYLOAD_INVALID');
  const request=await store.read(()=>store.hostRead('commandRequests/'+body.request.operationId));
  if(!request||request.ownerUid!==identity.uid||request.digest!==body.request.digest)fail('NOT_FOUND');
  candidate=request.commandType==='members.onboarding.complete'&&request.payload?.operation==='ENROLLMENT';
  store.candidate=candidate;
  if(candidate)receiptEnrollment=request.target;
  else await store.read(()=>store.guard());
 }
 let verified;
 if(candidate){
  const claims=await (async()=>{phases.authCalls++;return phase('authMs',()=>auth.verifyIdToken(token,true));})();
  if(claims.uid!==identity.uid||claims.email_verified!==true||typeof claims.email!=='string')fail('AUTH_BINDING_INVALID');
  verified={...identity,projectId:PROJECT,email:claims.email.trim().toLowerCase(),emailVerified:true};
 }
 const checked=fn=>()=>{
  store.guard();
  if(candidate&&body.action!=='memberEnrollmentOpen'){
   const target=receiptEnrollment||store.hostRead('memberEnrollmentSessions/'+identity.uid);
   const enrollment=target&&store.hostRead('memberEnrollments/'+target.enrollmentId);
   if(!enrollment||enrollment.personId!==target.personId||enrollment.registration.email!==verified.email)fail('AUTH_BINDING_INVALID');
  }
  return fn();
 };
 store.bindingUid=bindingAdmin?.uid;
 const select=r=>{if(!acceptedTypes.includes(r?.commandType)||!/^[a-f0-9]{32}$/.test(r.operationId))fail('COMMAND_TYPE_INVALID');store.operationId=r.operationId;store.personId=r.target?.personId;store.prepared=r;
  if(store.selfMemberOnly&&!SELF_MEMBER_COMMANDS.includes(r.commandType))fail('ACCESS_REVOKED');
  if(store.preparation&&!commandEnabled(r.commandType))fail('PILOT_RESOURCE_DENIED');
  store.routeId=run('(r)=>{const f=f4MemberExecutor_(),o=nodeRead("commandExecutorOwners/"+r.operationId),id=o?.routeId||f.select(nodeRead,r,nodeConfig);f4Core_().need(id,"PILOT_RESOURCE_DENIED");const v=f.route(nodeRead,nodeConfig,id);f.fields(nodeRead,r,v);return id;}',r);
  if(store.candidate&&(r.commandType!=='members.onboarding.complete'||r.payload?.operation!=='ENROLLMENT'))fail('ACCESS_REVOKED');
  if(store.preparation)run('(q)=>{const f=f4MemberExecutor_(),v=f.route(nodeRead,nodeConfig,q.id);f4Core_().need(v.state==="ACTIVE"&&f4ExecutorWindow_().live(v,Date.now(),nodeActor.uid)&&(v.actorUids.includes(nodeActor.uid)||f.invitationActor(nodeRead,q.r,nodeActor.uid,v)||f.selfActor(nodeRead,q.r,nodeActor.uid,v)),"ACCESS_REVOKED");}',{id:store.routeId,r});
 };
 let resultLocal;
 if(['memberEnrollmentOpen','memberEnrollmentRead'].includes(body.action)){
  if(Object.keys(body.request).length)fail('COMMAND_PAYLOAD_INVALID');
  store.opening=body.action==='memberEnrollmentOpen';store.preparation=store.opening;
  try{resultLocal=await store.transaction(checked(()=>{if(store.opening){const opened=run('(v)=>f4MemberEnrollmentAccess_().establish(nodeTx,v,Date.now(),nodeConfig)',verified);store.personId=opened.personId;}else store.personId=run('()=>f4MemberEnrollmentAccess_().source(nodeRead,nodeActor.uid,Date.now()).enrollment.personId');return run('()=>f4MemberEnrollmentPortal_({config:nodeConfig,identity:nodeActor,clock:Date.now}).context({})');}));}catch(error){if(error.code!=='ACCESS_REVOKED')throw error;store.preparation=false;resultLocal=await store.transaction(checked(()=>{store.personId=store.hostRead('memberEnrollmentSessions/'+identity.uid)?.personId;return run('(v)=>f4MemberEnrollmentPortal_({config:nodeConfig,identity:nodeActor,clock:Date.now}).status(v)',verified);}));}
  result=resultLocal;
  return {result,metrics:{...store.metrics,...phases,totalMs:performance.now()-started}};
 }
 if(body.action==='memberPrepare'||body.action==='memberEnrollmentPrepare'){
  if(!PRODUCTION&&body.action==='memberPrepare'&&body.request?.route==='/admin/ingressos-membros/cadastrar'&&commandEnabled('members.ingress.execute')){
   store.terminalStatus=true;
   let dto;try{dto=await store.transaction(checked(()=>run('(q)=>f4DevAdministrativeAccess_().registrationStatus(nodeRead,nodeActor,Date.now(),q)',body.request)));}finally{store.terminalStatus=false;}
   if(dto){validatedRoute=resolveValidatedRouteForAction(body.action,body.request.route);validatedCommandType='members.ingress.execute';return {recoveredExisting:true,dto,metrics:{...store.metrics,...phases,totalMs:performance.now()-started}};}
  }
  store.operationId=body.request.operationId;store.preparation=true;
  try{resultLocal=await phase('prepareMs',()=>store.transaction(checked(()=>{const r=run(body.action==='memberEnrollmentPrepare'?'(q)=>f4MemberEnrollmentPortal_({config:nodeConfig,identity:nodeActor,clock:Date.now}).prepare(q)':'(q)=>f4MemberPortalPrepare_({config:nodeConfig,identity:nodeActor,clock:Date.now}).prepare(q)',body.request);select(r);return r;})));}finally{store.preparation=false;}
  result=resultLocal;
  const preparedKey=await store.read(checked(()=>run('(r)=>({operationId:r.operationId,commandType:r.commandType,digest:f4MemberCommandCatalog_().digest(nodeConfig.projectId,{...r,ownerUid:nodeActor.uid,expectedRevisions:nodeRead("devProtectedInputs/"+r.operationId).expectedRevisions})})',result)));key=preparedKey;
  validatedOperationId=preparedKey.operationId;validatedCommandType=preparedKey.commandType;validatedRoute=resolveValidatedRouteForAction(body.action,body.request?.route);
  return {request:result,key,metrics:{...store.metrics,...phases,totalMs:performance.now()-started}};
 }
 await store.read(checked(()=>run('()=>{globalThis.pipeline=nodePipeline();return null;}')));
 if(body.action==='memberExecute'){
  await store.read(checked(()=>select(body.request)));
  key=await store.read(checked(()=>run('(r)=>{const C=f4Core_(),K=f4MemberCommandCatalog_();C.exact(r,["schemaVersion","operationId","commandType","target","payload","evidenceRefs","decisionRef"]);const p=nodeRead("devProtectedInputs/"+r.operationId);C.need(p?.ownerUid===nodeActor.uid,"ACCESS_REVOKED");return {operationId:r.operationId,commandType:r.commandType,digest:K.digest(nodeConfig.projectId,{...r,ownerUid:nodeActor.uid,expectedRevisions:p.expectedRevisions})};}',body.request)));
  validatedOperationId=key.operationId;validatedCommandType=key.commandType;
  const exists=await store.read(()=>!!store.hostRead('commandRequests/'+key.operationId));
  if(!exists){
   if(bindingAdmin&&!commandEnabled('members.binding.associate'))fail('PILOT_RESOURCE_DENIED');
   const ticket=await phase('admissionMs',()=>store.transaction(checked(()=>run(bindingAdmin?'(r)=>{const a=nodeActor,m=f4MemberProtectedInputs_(),revisions=m.revisions(nodeRead,r,a);return pipeline.admission.issue(nodeTx,pipeline.admission.authenticate("verified"),{...r,ownerUid:a.uid,expectedRevisions:revisions});}':'(r)=>pipeline.admission.issueBrowser(nodeTx,pipeline.admission.authenticate("verified"),r)',body.request))));
   await phase('reserveMs',()=>store.transaction(checked(()=>run('(t)=>{const C=f4Core_(),T=f4Firestore_().Timestamp,r={...t.requestEnvelope,ticketId:t.ticketId,receivedAt:T.fromMillis(Date.now()),state:"RECEIVED"},old=nodeRead("commandRequests/"+r.operationId),used=nodeRead("memberAdmissionUses/"+r.ticketId);f4ExecutorOwnership_().recover(nodeRead,{operationId:r.operationId,commandType:r.commandType,digest:r.digest},nodeActor.uid,nodeConfig,Date.now());if(old){C.need(old.ownerUid===r.ownerUid&&old.digest===r.digest,"OPERATION_CONFLICT");return;}C.need(!used,"OPERATION_CONFLICT");nodeTx.set("commandRequests/"+r.operationId,r);nodeTx.set("memberAdmissionUses/"+r.ticketId,{schemaVersion:"member-admission-use-v13",ticketId:r.ticketId,operationId:r.operationId,ownerUid:r.ownerUid,reservedAt:r.receivedAt});}',ticket))));
  }
 }else key=body.request;
 if(!key||Object.keys(key).sort().join()!=='commandType,digest,operationId'||!acceptedTypes.includes(key.commandType)||!/^[a-f0-9]{32}$/.test(key.operationId)||!/^[a-f0-9]{64}$/.test(key.digest))fail('COMMAND_PAYLOAD_INVALID');
 const guarded=fn=>checked(()=>{const r=store.hostRead('commandRequests/'+key.operationId);if(!r)fail('NOT_FOUND');select(r);const out=fn();validatedOperationId=r.operationId;validatedCommandType=r.commandType;return out;});
 await verifyActor();store.beforeWrites=gateRecheck?(tx=>gateRecheck(tx)):null;store.beforeCommit=async()=>{await verifyActor();if(bindingAdmin)await bindingAdmin.recheck();if(gateRecheck)await gateRecheck();};
 if(body.action==='memberStatus')result=await phase('statusMs',()=>store.transaction(guarded(()=>run('(k)=>pipeline.recovery.readStatus(nodeTx,pipeline.recovery.authenticate("verified"),k)',key))));
 else{const claim=await phase('claimMs',()=>store.transaction(guarded(()=>run('(k)=>pipeline.recovery.claim(nodeTx,pipeline.recovery.authenticate("verified"),k,f4CommandExecutorId_())',key))));
  if(claim.state!=='CLAIMED')result=claim;else{await hooks.afterClaim?.(key);try{result=await phase('finalizeMs',()=>store.transaction(guarded(()=>run('(x)=>pipeline.recovery.finalize(nodeTx,pipeline.recovery.authenticate("verified"),x.key,x.handle)',{key,handle:claim.handle}))));}catch(e){store.beforeWrites=null;store.beforeCommit=null;await store.transaction(guarded(()=>run('(x)=>pipeline.recovery.release(nodeTx,pipeline.recovery.authenticate("verified"),x.key,x.handle)',{key,handle:claim.handle}))).catch(()=>{});throw e;}await hooks.afterCommit?.(key);}}
 const dto=await store.transaction(guarded(()=>run('(k)=>f4MemberConsumers_().createLocal({config:nodeConfig,recovery:pipeline.recovery}).status(nodeTx,pipeline.recovery.authenticate("verified"),k)',key)));
 return {key,result,dto,projection:{state:'INVALIDATED',rebuildRequired:true},metrics:{...store.metrics,...phases,totalMs:performance.now()-started}};
 }finally{
  if(telemetry&&typeof telemetry==='object'){
   Object.assign(telemetry,store?store.metrics:{},phases);
   const cmd=resolveCanonicalCommandTypeForAction(body.action,validatedCommandType);
   if(typeof validatedOperationId==='string'&&/^[a-f0-9]{32}$/.test(validatedOperationId))telemetry.operationId=validatedOperationId;
   if(cmd)telemetry.commandType=cmd;
   if(validatedRoute)telemetry.route=validatedRoute;
  }
 }
}
module.exports={MemberStore,executeMember,types,CONTROL,control};
