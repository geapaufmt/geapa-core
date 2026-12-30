// M63-C internal planner. No transaction opening, remote mode, clock, RNG or public command.
function f4MemberMutationPlan_() {
 if(f4MemberMutationPlan_.value_)return f4MemberMutationPlan_.value_;
 const C=f4Core_(),F=f4Firestore_(),N=f4MemberModel_(true).need,shared=f4TransactionPlans_();
 const clone=v=>v===undefined?undefined:F.decode(F.encode(v));
 const hash=v=>C.hash(F.encode(v));
 const {finalize,appendTechnical,applyMutationPlan,assertBudget,limits:limit}=shared;
 function reader(tx){const info=F.inspectTransaction(tx),cache=new Map();return {info,get:p=>{if(!cache.has(p))cache.set(p,clone(tx.get(p).data()));return clone(cache.get(p))}}}
 function engine(control){
  const R=f4MemberRepository_(control||undefined),M=f4MemberModel_(true,control||undefined),{head,dependencies,same,personCols}=R.planningHelpers();
  const {personPath,boardPath,policyPath,policy,load,projections,bindingView}=R;
  function validate(x,get){const {id,expected,changes,now,boardExpected}=x;N(C.rev(expected)&&Array.isArray(changes)&&changes.length>0&&Number.isSafeInteger(now),'M1_BATCH_INVALID');const seen=new Set();for(const c of changes){C.exact(c,['path','expectedRevision','data']);const col=c.path.split('/')[0];if(col==='memberAuthzSubjects'){f4MemberAuthzContracts_().subject(c.data);N(c.path==='memberAuthzSubjects/'+id&&c.data.idPessoa===id&&c.expectedRevision===0&&c.data.revision===1&&!seen.has(c.path),'M1_REVISION_INVALID');seen.add(c.path);continue;}if(col==='memberAttendanceCases'){f4MemberAttendanceCases_().change(c,id,get&&get(c.path));N(!seen.has(c.path),'M1_REVISION_INVALID');seen.add(c.path);continue;}if(['memberProfileCorrections','memberProfileCorrectionIndexes'].includes(col)){f4MemberProfileCorrections_().change(c,id);N(!seen.has(c.path),'M1_REVISION_INVALID');seen.add(c.path);continue;}if(['memberAdmissionApprovals','memberAdmissionApprovalIndexes'].includes(col)){f4MemberInvitation_().approvalChange(c,id,get&&get(c.path));N(!seen.has(c.path),'M1_REVISION_INVALID');seen.add(c.path);continue;}if(col==='memberEnrollmentFacts'){f4MemberEnrollmentCommands_().change(c,id);N(!seen.has(c.path),'M1_REVISION_INVALID');seen.add(c.path);continue;}if(['memberEnrollments','memberEnrollmentIndexes','memberPreRegistrationDrafts'].includes(col)){f4MemberPreRegistration_().change(c,id);N(!seen.has(c.path),'M1_REVISION_INVALID');seen.add(c.path);continue;}if(['memberVoluntaryRequests','memberVoluntaryIndexes'].includes(col)){f4MemberVoluntaryChange_(c,id);N(!seen.has(c.path),'M1_REVISION_INVALID');seen.add(c.path);continue;}N((col==='memberRolePolicies'?c.path===policyPath(c.data.idCargo,c.data.scopeKey):c.path===col+'/'+c.data.id)&&!seen.has(c.path)&&C.rev(c.expectedRevision)&&c.data.revision===c.expectedRevision+1,'M1_REVISION_INVALID');seen.add(c.path);if(col==='memberRolePolicies')policy(c.data);else if(!['m1-memberFunctions-v2','m1-memberFunctions-v3','m1-memberFunctions-v4'].includes(c.data.schemaVersion)){const prior=c.data.prior,docs={};if(col==='memberEvents'&&['m1-memberFunctions-v2','m1-memberFunctions-v3','m1-memberFunctions-v4'].includes(prior?.schemaVersion)){const rolePath='memberRoleCatalog/'+prior.idCargo;docs[rolePath]=get&&get(rolePath);}M.validate(col,c.data,docs);}if(c.data.idPessoa)N(c.data.idPessoa===id,c.path.startsWith('memberAuthBindings/')?'M1_REASSOCIATION_DENIED':'M11_AGGREGATE_BOUNDARY')}
 }
function mutation(get,x){const {id,expected,changes,now,boardExpected}=x;const pending={},boardChanges=new Map(); const personChanged=changes.some(c=>personCols.includes(c.path.split('/')[0])),bindingChanged=changes.some(c=>c.path.startsWith('memberAuthBindings/'));const h=(personChanged||bindingChanged)?head(get(personPath(id)),id,'PERSON'):null;if(personChanged||bindingChanged)C.expectedRevision(expected,h.revision);const revision=personChanged?h.revision+1:(h?h.revision:0),paths=new Set(h?h.paths:[]);
 for(const c of changes){const col=c.path.split('/')[0],old=get(c.path);if(old&&personCols.includes(col))N(h.paths.includes(c.path),'M1_UNINDEXED_SOURCE');C.expectedRevision(c.expectedRevision,old?.revision||0);if(old){if(col==='memberFunctions'&&['m1-memberFunctions-v3','m1-memberFunctions-v4'].includes(old.schemaVersion))N(c.data.schemaVersion===old.schemaVersion&&c.data.occupationId===old.occupationId&&(!old.cancelled||c.data.cancelled===true)&&['idVinculo','idCargo','scopeKey','idDiretoria','idTermo','startDate'].every(k=>c.data[k]===old[k]),'M1_REASSOCIATION_DENIED');if(col==='memberGovernanceBoardTerms')N(old.idDiretoria===c.data.idDiretoria&&old.idTermo===c.data.idTermo,'M1_REASSOCIATION_DENIED');N(col!=='memberEvents','M1_EVENT_IMMUTABLE');if(old.idPessoa)N(c.data.idPessoa===old.idPessoa,'M1_REASSOCIATION_DENIED');if(col==='memberIdentities'){N(old.technicalAccount===c.data.technicalAccount,'M1_IDENTITY_KIND_IMMUTABLE');if(old.institutionalCode)N(c.data.institutionalCode===old.institutionalCode,'M1_REASSOCIATION_DENIED');}if(['memberLinks','memberFunctions'].includes(col))N(changes.filter(x=>x.path.startsWith('memberEvents/')&&x.data.correctionPath===c.path&&same(x.data.prior,old)).length===1,'M1_CORRECTION_REQUIRED');}
 if(col==='memberAuthBindings'){N(c.data.domainVersion==='m11'&&c.data.sourceRevision===c.data.revision&&c.data.bindingVersion===(old?.bindingVersion||0)+1&&c.data.updatedAt===now&&c.data.createdAt===(old?.createdAt??now),'M1_BINDING_VERSION')}
 let data=c.data;if(col==='memberIdentities'){if(!old&&!data.technicalAccount&&!data.institutionalCode){const counter=pending['memberInstitutionalCodeCounters/current']||get('memberInstitutionalCodeCounters/current');if(counter?.enabled===true){N(counter.schemaVersion==='member-institutional-code-counter-v1'&&counter.id==='current'&&Number.isSafeInteger(counter.revision)&&Number.isSafeInteger(counter.lastIssued)&&counter.lastIssued>=0&&counter.maxNumber===999999,'DOMAIN_STATE_INVALID');const nextNum=counter.lastIssued+1;N(nextNum<=counter.maxNumber,'INSTITUTIONAL_CODE_EXHAUSTED');const code='GEAPA-'+String(nextNum).padStart(6,'0');data=M.validate(col,{...data,institutionalCode:code});pending['memberInstitutionalCodeCounters/current']={schemaVersion:'member-institutional-code-counter-v1',id:'current',enabled:true,revision:counter.revision+1,lastIssued:nextNum,maxNumber:counter.maxNumber,lastPersonId:id,lastCode:code};}}if(data.institutionalCode&&data.institutionalCode!==old?.institutionalCode){N(!data.technicalAccount,'DOMAIN_STATE_INVALID');const claim='memberIdentifierClaims/'+C.hash({kind:'INSTITUTIONAL_CODE',value:data.institutionalCode});const actual=pending[claim]||get(claim);N(!actual||actual.idPessoa===id,'M1_IDENTIFIER_COLLISION');pending[claim]={idPessoa:id,identifierId:id,active:true};}}
 if(personCols.includes(col)){if(!old)N(!h.paths.includes(c.path),'M1_UNINDEXED_SOURCE');else N(h.paths.includes(c.path),'M1_UNINDEXED_SOURCE');paths.add(c.path)}pending[c.path]=data;
 const bid=col==='memberGovernanceBoards'?c.data.id:col==='memberGovernanceBoardTerms'?c.data.idDiretoria:null;if(bid){if(!boardChanges.has(bid))boardChanges.set(bid,head(get(boardPath(bid)),bid,'BOARD'));const bh=boardChanges.get(bid);if(!bh.paths.includes(c.path))bh.paths=bh.paths.concat(c.path)}
 }
 for(const [bid,bh]of boardChanges){C.expectedRevision(Object.prototype.hasOwnProperty.call(boardExpected,bid)?boardExpected[bid]:expected,bh.revision);pending[boardPath(bid)]={...bh,revision:bh.revision+1};}
 const nextGet=p=>Object.prototype.hasOwnProperty.call(pending,p)?pending[p]:get(p);const docs={};if(personChanged||bindingChanged){for(const path of paths){docs[path]=nextGet(path);N(docs[path]&&docs[path].idPessoa===id,'M1_SOURCE_MISSING')}for(const c of changes.filter(c=>c.path.startsWith('memberAuthBindings/')))docs[c.path]=c.data;}
 // Governance operations validate their own relations, without loading members.
 const gd={};for(const c of changes.filter(c=>!c.data.idPessoa&& !c.path.startsWith('memberRolePolicies/')&&!/^member(AttendanceCases|Voluntary(Requests|Indexes)|Profile(Corrections|CorrectionIndexes)|Enrollments|EnrollmentIndexes|EnrollmentFacts|AdmissionApprovals|AdmissionApprovalIndexes|PreRegistrationDrafts)\//.test(c.path)))gd[c.path]=c.data;
 for(const [bid,bh]of boardChanges)for(const path of bh.paths)gd[path]=nextGet(path);for(const c of changes.filter(c=>c.path.startsWith('memberRolePolicies/')))N(nextGet('memberRoleCatalog/'+c.data.idCargo),'M1_POLICY_ROLE_MISSING');for(const r of M.rows(gd,'memberGovernanceBoardTerms'))for(const path of ['memberGovernanceBoards/'+r.idDiretoria,'memberGovernanceTerms/'+r.idTermo]){gd[path]=nextGet(path);N(gd[path],'M1_GOVERNANCE_MISSING')}f4MemberModel_().graph(gd);
 let output={},dep;if(personChanged||bindingChanged){dep=dependencies(docs,nextGet);M.graph(docs);for(const c of changes.filter(c=>c.path.startsWith('memberFunctions/'))){const f=c.data,isV4=f.schemaVersion==='m1-memberFunctions-v4'&&f.idTermo===null,iv=M.interval(f.startDate,f.endDateReal||f.endDatePlanned);for(const v of (isV4?[docs['memberGovernanceBoards/'+f.idDiretoria]]:[docs['memberGovernanceBoards/'+f.idDiretoria],docs['memberGovernanceTerms/'+f.idTermo]])){const b=M.interval(v.startDate,v.endDate);N(iv.a>=b.a&&iv.z<=b.z,'M1_FUNCTION_OUTSIDE_INTERVAL')}if(!isV4)N(M.rows(docs,'memberGovernanceBoardTerms').filter(r=>r.idDiretoria===f.idDiretoria&&r.idTermo===f.idTermo&&M.interval(r.startDate,r.endDate).a<=iv.a&&M.interval(r.startDate,r.endDate).z>=iv.z).length===1,'M1_GOVERNANCE_AMBIGUOUS')}if(personChanged){pending[personPath(id)]={schemaVersion:'m11-head-v1',id,kind:'PERSON',revision,paths:[...paths].sort()};output=projections(docs,id,revision,now,dep)}for(const c of changes.filter(c=>c.path.startsWith('memberAuthBindings/'))){output['portalUsers/'+c.data.uid]=bindingView(c.data,docs['memberIdentities/'+id]);output['portalAccessStatus/'+c.data.uid]={schemaVersion:'access-binding-v12',idPessoa:c.data.idPessoa,active:c.data.active,bindingVersion:c.data.bindingVersion};}}
 // Per-value claims serialize only actual identifier collisions, never the whole domain.
 for(const c of changes.filter(c=>c.path.startsWith('memberIdentifiers/'))){const old=get(c.path);for(const v of [old,c.data].filter(Boolean)){const claim='memberIdentifierClaims/'+C.hash({kind:v.kind,value:v.value});const actual=pending[claim]||get(claim);if(v===c.data&&v.active){N(!actual||actual.active===false||actual.idPessoa===id&&actual.identifierId===v.id,'M1_IDENTIFIER_COLLISION');pending[claim]={idPessoa:id,identifierId:v.id,active:true}}else if(actual&&actual.idPessoa===id&&actual.identifierId===v.id)pending[claim]={idPessoa:id,identifierId:v.id,active:false}}}
 return {pending,output,result:{revision:personChanged?revision:changes[0].data.revision,personRevision:revision,sourceWrites:Object.keys(pending).length,projectionWrites:Object.keys(output).length}};}
function renew(get,x){const {id,expected,now,work}=x;if(work){C.exact(work,['operationId','dueAt']);N(/^[a-f0-9]{32}$/.test(work.operationId)&&Number.isSafeInteger(work.dueAt),'M12_WORK_INVALID')}const receiptPath=work?'memberTransitionReceipts/'+work.operationId:null;if(work){const previous=get(receiptPath);if(previous){N(previous.schemaVersion==='member-transition-receipt-v12'&&previous.status==='PROCESSED'&&previous.idPessoa===id&&previous.expectedPersonRevision===expected&&C.ms(previous.dueAt)===work.dueAt,'M12_OPERATION_CONFLICT');return {pending:{},output:{},result:{revision:expected,writes:0,status:'REPLAY'}}}}const loaded=load(get,id);C.expectedRevision(expected,loaded.reg.revision);N(loaded.reg.revision>0,'M1_PERSON_MISSING');const queued=get('memberTransitionQueue/'+id);N(queued&&queued.personRevision===expected&&queued.expectedPersonRevision===expected,'M11_REFRESH_FENCE');if(work){N(C.ms(queued.dueAt)===work.dueAt,'M12_DUE_CHANGED');N(work.dueAt<=now&&work.dueAt<Date.UTC(9999,11,31),'M12_NOT_DUE')}const out=projections(loaded.docs,id,expected,now,loaded),changed=Object.entries(out).filter(([path,v])=>!same(get(path),v));const pending={};if(work)pending[receiptPath]={schemaVersion:'member-transition-receipt-v12',idPessoa:id,expectedPersonRevision:expected,dueAt:M.stamp(work.dueAt),processedAt:M.stamp(now),status:'PROCESSED',projectionWrites:changed.length};return {pending,output:Object.fromEntries(changed),projectedPaths:Object.keys(out),result:{revision:expected,writes:changed.length,status:work?'PROCESSED':'REFRESHED'}}}

  return {validate,mutation,renew};
 }
 function assemble(tx,x,v,control,deadline){
  // Verified first association or completed self-onboarding enrolls its UID in
  // the technical reader cohort. Canonical policies remain unchanged.
  for(const c of x.changes||[]){
   const isBindingManage=x.authorization?.request?.kind==='EXPLICIT'&&x.authorization?.request?.capability==='MEMBERS_BINDING_MANAGE';
   const bindingBootstrap=x.accessBootstrap&&c.path.startsWith('memberAuthBindings/')&&c.data.active&&(c.expectedRevision===0||isBindingManage);
   if(!bindingBootstrap)continue;
   const readerPath='projectionRecoveryControl/current',reader=tx.get(readerPath).data();
   if(!reader&&x.authorization?.command?.commandType==='members.onboarding.complete')continue;
   N(reader,'ACCESS_REVOKED');
   const uid=c.data.uid,limit=f4ExecutionEnvironment_().production?128:16;
   N(reader.projectId===f4ExecutionEnvironment_().project&&reader.appCheck?.mode==='REQUIRED'&&reader.specializedReaders?.enabled===true&&Number.isSafeInteger(reader.revision)&&Array.isArray(reader.specializedReaders.actorUids)&&(reader.actorUids===undefined?!reader.mode:Array.isArray(reader.actorUids)),'ACCESS_REVOKED');
   if(reader.selfMembersEnabled===true)continue;
   const baseActors=Array.isArray(reader.actorUids)?reader.actorUids:[];
   const actors=[...new Set([...baseActors,uid])],specialized=[...new Set([...reader.specializedReaders.actorUids,uid])];N(actors.length<=limit&&specialized.length<=limit,'SCOPE_TOO_LARGE');
   if(actors.length!==baseActors.length||specialized.length!==reader.specializedReaders.actorUids.length)v.output[readerPath]={...reader,revision:reader.revision+1,actorUids:actors,specializedReaders:{...reader.specializedReaders,actorUids:specialized}};
  }

  if(control&&Object.keys(v.pending).some(p=>/^member(AttendanceCases|Enrollment|Voluntary|ProfileCorrection|Operational|Course|Identities|Links|Events|Functions|PreRegistrationDrafts)/.test(p))){const path='portalReaderResourceFences/members_operations',old=tx.get(path).data();v.output[path]={schemaVersion:'portal-reader-resource-fence-v1',id:'members_operations',revision:(old?.revision||0)+1,updatedAt:F.Timestamp.fromMillis(x.now)};}
  if(control&&typeof f4CoreDomainInvalidation_==='function'&&(Object.keys(v.output).some(p=>p==='memberCurrentStates/'+x.id)||(x.changes||[]).some(c=>/^member(Identities|Links|Events|Functions|AuthBindings)\//.test(c.path))))f4CoreDomainInvalidation_(p=>tx.get(p).data(),v.pending,x.id,x.now);
  {
   const privPath='memberPrivateProfiles/'+x.id,nextPriv=v.pending[privPath];
   if(nextPriv&&typeof f4MemberPrivacySelf_==='function'){
    const oldPriv=tx.get(privPath).data(),oldComm=tx.get('memberCommunicationPreferences/'+x.id).data();
    const optChanged=(oldPriv?.optionalCommunications??null)!==(nextPriv.optionalCommunications??null);
    const phoneChanged=(oldPriv?.phone||'')!==(nextPriv.phone||'')||(oldPriv?.phoneConfirmationStatus||null)!==(nextPriv.phoneConfirmationStatus||null);
    const syncedComm=f4MemberPrivacySelf_().syncCommunicationPreferences(oldComm,nextPriv,x.now,x.id,{optionalChanged:optChanged,phoneChanged});
    if(syncedComm)v.output['memberCommunicationPreferences/'+x.id]=syncedComm;
   }
  }
  const exit=(x.changes||[]).find(c=>c.path.startsWith('memberEvents/')&&c.data.effect==='DESLIGAMENTO'),rh=(x.changes||[]).find(c=>c.path.startsWith('memberAttendanceCases/')&&c.data.state==='DISMISSED');
  if(exit&&rh){const op=exit.data.id.slice(4),intent=tx.get('memberPreparedIntents/'+op).data();N(intent?.disciplineContext?.caseId===rh.data.id&&intent.operationalChecks,'AUTH_BINDING_INVALID');const effects=f4MemberAttendanceExitPlan_(p=>tx.get(p).data(),intent.operationalChecks,exit.data,x.now,op,x.authorization);for(const w of effects.writes){N(!Object.hasOwn(v.pending,w.path)&&!Object.hasOwn(v.output,w.path),'M13_PRODUCER_COLLISION');v.pending[w.path]=w.data;}v.pending[rh.path]={...v.pending[rh.path],activityEffects:effects.summary};}
  const p={schemaVersion:'member-mutation-plan-v13',aggregateId:x.id,kind:x.kind||((x.changes||[]).some(c=>/^member(Identities|Identifiers|PrivateProfiles|Links|Events|Functions)\//.test(c.path))?'TP':(x.changes||[]).some(c=>c.path.startsWith('memberAuthBindings/'))?'TB':'TG'),expectedRevisions:[],readSet:[],sourceWrites:[],headWrites:[],claimWrites:[],projectionWrites:[],technicalWrites:[],deletes:[],revisionBefore:[],revisionAfter:[],fences:control?{authorityEpoch:control.epoch,readAuthzEpoch:control.readAuthzEpoch}:null,auditFacts:{sourcePaths:[],mode:x.mode},footprint:{}};
  for(const [path,data]of Object.entries(v.pending)){const bucket=/^member(Aggregate|Board)Heads\//.test(path)?p.headWrites:path.startsWith('memberIdentifierClaims/')?p.claimWrites:(path.startsWith('memberTransitionReceipts/')||path==='memberInstitutionalCodeCounters/current')?p.technicalWrites:p.sourceWrites;bucket.push({path,data,kind:'set'});}
  for(const [path,data]of Object.entries(v.output))p.projectionWrites.push({path,data,kind:'set'});
  for(const c of x.changes||[]){p.expectedRevisions.push({path:c.path,revision:c.expectedRevision});p.auditFacts.sourcePaths.push(c.path);}
  if(control){
   const affected=(x.changes||[]).some(c=>/^member(Functions|RoleCatalog|GovernanceBoards|GovernanceTerms|GovernanceBoardTerms|RolePolicies)\//.test(c.path));
   if(affected)p.technicalWrites.push({path:'memberAuthorityControl/MEMBERS',kind:'set',data:f4MemberAuthority_().validate({...control,revision:control.revision+1,readAuthzEpoch:control.readAuthzEpoch+1,updatedAt:F.Timestamp.fromMillis(x.now)})});
   // Enumerate old indexes; never scan a collection, derive a grant or delete a source.
   const next=new Set(v.projectedPaths||Object.keys(v.output));if(next.size){for(const collection of ['memberCurrentFunctions','memberCurrentDirectors']){const index=tx.get(collection+'/'+x.id+'/index/current').data();for(const id of index?.ids||[]){N(f4MemberContracts_().id(id),'M13_PLAN_INVALID');const path=collection+'/'+x.id+'/items/'+id;if(!next.has(path))p.deletes.push({path,kind:'delete',data:null});if(collection==='memberCurrentFunctions'){const proof='memberFunctionProofs/'+x.id+'/items/'+id;if(!next.has(proof))p.deletes.push({path:proof,kind:'delete',data:null});}}}}
  }
  return finalize(tx,p,v.result,x.now,deadline);
 }
 function authority(tx,x){const info=F.inspectTransaction(tx);N((info.environment==='SYNTHETIC_LOCAL' || f4OperationalDestination_(info)),'M13_OPERATIONAL_WRITER_OFF');const control=f4MemberAuthority_().validate(tx.get('memberAuthorityControl/MEMBERS').data());N(control.mode==='CANONICAL'&&control.activeWriterVersion==='M13','M13_AUTHORITY_DENIED');return control}
 function planMutation(tx,x){
  N(x&&['LEGACY','M13'].includes(x.mode),'M13_PLAN_INVALID');
  C.exact(x,x.mode==='LEGACY'?['id','expected','changes','now','boardExpected','mode']:['id','expected','changes','now','boardExpected','mode','authorization','deadline',...(Object.hasOwn(x,'accessBootstrap')?['accessBootstrap']:[])]);
  const control=x.mode==='M13'?authority(tx,x):null,read=reader(tx),e=engine(control);let deadline=Infinity;
  if(control){
   N(Number.isSafeInteger(x.deadline)&&x.now<x.deadline,'M13_DEADLINE_EXCEEDED');const command=x.authorization.command;C.exact(x.authorization,command?['request','proof','command']:['request','proof']);
   if(command)N(f4MemberCommandCatalog_().equal(read.get('commandRequests/'+command.operationId),command),'AUTH_BINDING_INVALID');
   const q=x.authorization.request,governance=command?.commandType==='members.governance.boardTerm',proof=f4MemberEnrollmentCommands_().is(command)?f4MemberEnrollmentAccess_().recheck(read.get,q,x.authorization.proof,x.now):governance?f4MemberAuthz_().recheckGovernance(read.get,q,x.authorization.proof,x.now,command):command?f4MemberAuthz_().recheckCommand(read.get,q,x.authorization.proof,x.now,command):f4MemberAuthz_().recheck(read.get,q,x.authorization.proof,x.now);
   N((governance?q.schemaVersion==='member-authz-governance-request-v13'&&q.target.boardId===x.id:q.target.personId===x.id)&&!['MEMBERS_SELF_READ','MEMBERS_CASE_READ','MEMBERS_PRIVATE_AUDIT','PEOPLE_CADASTRAL_READ'].includes(q.capability),'M13_AUTHZ_DENIED');
   if(f4MemberEnrollmentCommands_().is(command)){const exact=f4MemberEnrollmentCommands_().proposal(read.get,command,x.now);N(exact.id===x.id&&exact.expected===x.expected&&f4MemberCommandCatalog_().equal(exact.changes,x.changes),'M13_AUTHZ_DENIED');}
   if(x.accessBootstrap){const isBindingManage=q.kind==='EXPLICIT'&&q.capability==='MEMBERS_BINDING_MANAGE';N((isBindingManage||f4MemberEnrollmentCommands_().is(command)&&command.payload.action==='COMPLETE'&&q.kind==='INVITATION')&&x.changes.some(c=>c.path.startsWith('memberAuthBindings/')&&(c.expectedRevision===0||isBindingManage)&&c.data.active&&c.data.idPessoa===x.id),'M13_AUTHZ_DENIED');}
   for(const c of x.changes){
    if(x.accessBootstrap&&c.path==='memberAuthzSubjects/'+x.id){N(!read.get(c.path)&&c.expectedRevision===0&&c.data.active===true&&c.data.authzEpoch===1&&c.data.revision===1&&C.ms(c.data.updatedAt)===x.now,'M13_AUTHZ_DENIED');f4MemberAuthzContracts_().subject(c.data);continue;}
    if(f4MemberEnrollmentCommands_().is(command))continue;
    N(q.target.resources.includes(c.path),'M13_AUTHZ_DENIED');const col=c.path.split('/')[0],allowed={memberAttendanceCases:['MEMBERS_DISCIPLINE_EXECUTE'],memberProfileCorrections:['MEMBERS_SELF_UPDATE','MEMBERS_PROFILE_CORRECT'],memberProfileCorrectionIndexes:['MEMBERS_SELF_UPDATE','MEMBERS_PROFILE_CORRECT'],memberAdmissionApprovals:['MEMBERS_INGRESS_EXECUTE'],memberAdmissionApprovalIndexes:['MEMBERS_INGRESS_EXECUTE'],memberEnrollments:['MEMBERS_INGRESS_EXECUTE'],memberEnrollmentIndexes:['MEMBERS_INGRESS_EXECUTE'],memberPreRegistrationDrafts:['MEMBERS_INGRESS_EXECUTE'],memberVoluntaryRequests:['MEMBERS_VOLUNTARY_REQUEST','MEMBERS_VOLUNTARY_EXIT_EXECUTE','MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE'],memberVoluntaryIndexes:['MEMBERS_VOLUNTARY_REQUEST','MEMBERS_VOLUNTARY_EXIT_EXECUTE','MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE'],memberPrivateProfiles:['MEMBERS_SELF_UPDATE','MEMBERS_PROFILE_CORRECT'],memberIdentities:['MEMBERS_PROFILE_CORRECT','MEMBERS_INGRESS_EXECUTE'],memberIdentifiers:['MEMBERS_PROFILE_CORRECT'],memberLinks:['MEMBERS_INGRESS_EXECUTE'],memberEvents:['MEMBERS_INGRESS_EXECUTE','MEMBERS_DISCIPLINE_EXECUTE','MEMBERS_VOLUNTARY_EXIT_EXECUTE','MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE','MEMBERS_GOVERNANCE_EXECUTE'],memberFunctions:['MEMBERS_GOVERNANCE_EXECUTE'],memberRoleCatalog:['MEMBERS_GOVERNANCE_EXECUTE'],memberGovernanceBoards:['MEMBERS_GOVERNANCE_EXECUTE'],memberGovernanceTerms:['MEMBERS_GOVERNANCE_EXECUTE'],memberGovernanceBoardTerms:['MEMBERS_GOVERNANCE_EXECUTE'],memberAuthBindings:['MEMBERS_BINDING_MANAGE']};
    N(allowed[col]?.includes(q.capability)||(command&&q.capability==='MEMBERS_INGRESS_EXECUTE'&&(col==='memberIdentifiers'||command.payload?.operation==='RECORD_INGRESS'&&col==='memberPrivateProfiles')),'M13_AUTHZ_DENIED');const old=read.get(c.path);
    if(col==='memberPrivateProfiles'&&q.capability==='MEMBERS_INGRESS_EXECUTE'){N(old?old.schemaVersion==='m1-memberPrivateProfiles-v2'&&!old.preferredName&&c.data.schemaVersion===old.schemaVersion&&c.data.revision===old.revision+1&&Object.keys(c.data).length===new Set([...Object.keys(old),'preferredName']).size&&Object.keys(c.data).every(k=>k==='preferredName'||Object.hasOwn(old,k))&&Object.keys(old).every(k=>['revision','preferredName'].includes(k)||hash(old[k])===hash(c.data[k]))&&typeof c.data.preferredName==='string'&&c.data.preferredName.trim().length>0:c.data.schemaVersion==='m1-memberPrivateProfiles-v2'&&c.data.id===x.id&&c.data.idPessoa===x.id&&c.data.origin==='M13_COMMAND'&&c.data.revision===1&&Object.keys(c.data).every(k=>['schemaVersion','id','revision','origin','idPessoa','contactEmail','academicReference','preferredName'].includes(k))&&typeof c.data.preferredName==='string'&&c.data.preferredName.trim().length>0,'M13_AUTHZ_DENIED');}
    if(['memberPrivateProfiles','memberIdentities'].includes(col)&&q.capability!=='MEMBERS_INGRESS_EXECUTE'){
     if(col==='memberPrivateProfiles'){
      const structural=['schemaVersion','id','idPessoa','origin','revision'];
      N(old||c.expectedRevision===0&&c.data.id===x.id&&c.data.idPessoa===x.id&&c.data.origin==='M13_COMMAND','M13_AUTHZ_DENIED');
      N(!old||old.schemaVersion===c.data.schemaVersion||old.schemaVersion==='m1-memberPrivateProfiles-v1'&&c.data.schemaVersion==='m1-memberPrivateProfiles-v2','M13_AUTHZ_DENIED');
      for(const key of ['id','idPessoa','origin'])N(!old||old[key]===c.data[key],'M13_AUTHZ_DENIED');
      const geoSync=q.target.fieldMask.includes('birthplace')&&Object.hasOwn(c.data,'birthplace')&&typeof f4MemberGeo_==='function'?f4MemberGeo_().syncFlatFields(c.data.birthplace):null;
      const phoneSelfSync=(q.capability==='MEMBERS_SELF_UPDATE'&&(q.target.fieldMask.includes('phone')||q.target.fieldMask.includes('phoneConfirmationStatus'))||q.target.fieldMask.includes('phoneConfirmationStatus'))&&Boolean(c.data.phone);
      const phoneAdminReset=q.capability==='MEMBERS_PROFILE_CORRECT'&&q.target.fieldMask.includes('phone')&&!q.target.fieldMask.includes('phoneConfirmationStatus')&&Boolean(c.data.phone);
      const phoneCleared=q.target.fieldMask.includes('phone')&&!c.data.phone;
      const derivedDeclined=Array.isArray(old?.declinedComplementary)&&Array.isArray(c.data.declinedComplementary)&&hash(c.data.declinedComplementary)===hash(old.declinedComplementary.filter(k=>!(k==='sex'&&q.target.fieldMask.includes('sex')&&c.data.sex)&&!(k==='birthDate'&&q.target.fieldMask.includes('birthDate')&&c.data.birthDate)&&!(k==='birthplace'&&q.target.fieldMask.includes('birthplace')&&c.data.birthplace)));
      for(const key of new Set([...Object.keys(old||{}),...Object.keys(c.data)]))if(!structural.includes(key)&&(!old||!Object.hasOwn(old,key)||!Object.hasOwn(c.data,key)||hash(old[key])!==hash(c.data[key]))){
       const derived=(geoSync&&Object.hasOwn(geoSync,key)&&hash(c.data[key])===hash(geoSync[key]))||(phoneSelfSync&&(key==='phoneConfirmationStatus'&&c.data.phoneConfirmationStatus==='CONFIRMED'||key==='phoneConfirmedAt'&&c.data.phoneConfirmedAt===x.now))||(phoneAdminReset&&(key==='phoneConfirmationStatus'&&c.data.phoneConfirmationStatus==='HISTORICAL_UNCONFIRMED'||key==='phoneConfirmedAt'&&!Object.hasOwn(c.data,'phoneConfirmedAt')))||(phoneCleared&&['phoneConfirmationStatus','phoneConfirmedAt'].includes(key)&&!Object.hasOwn(c.data,key))||(q.target.fieldMask.includes('phoneConfirmationStatus')&&c.data.phoneConfirmationStatus!=='CONFIRMED'&&key==='phoneConfirmedAt'&&!Object.hasOwn(c.data,'phoneConfirmedAt'))||(key==='entrySemesterSource'&&q.target.fieldMask.includes('entrySemester')&&c.data.entrySemesterSource==='DECLARED')||(key==='declinedComplementary'&&derivedDeclined);
       N(q.target.fieldMask.includes(key)||derived||!old&&['contactEmail','academicReference'].includes(key)&&c.data[key]==='','M13_AUTHZ_DENIED');
      }
     }else{N(old,'M13_AUTHZ_DENIED');const derivedDisplay=q.capability==='MEMBERS_PROFILE_CORRECT'&&(q.target.fieldMask.includes('givenNames')||q.target.fieldMask.includes('familyNames'))&&Object.hasOwn(c.data,'givenNames')&&c.data.displayName===f4MemberNames_().composeFullName(c.data.givenNames,c.data.familyNames);for(const key of new Set([...Object.keys(old),...Object.keys(c.data)]))if(key!=='revision'&&(!Object.hasOwn(old,key)||!Object.hasOwn(c.data,key)||hash(old[key])!==hash(c.data[key])))N(q.target.fieldMask.includes(key)||(key==='displayName'&&derivedDisplay),'M13_AUTHZ_DENIED');}
    }
    if(col==='memberFunctions'){const role=read.get('memberRoleCatalog/'+c.data.idCargo);N(c.data.schemaVersion==='m1-memberFunctions-v2'&&c.data.scopeKey===q.target.scopeKey&&c.data.idDiretoria===q.target.boardId&&role?.roleKey===q.target.roleKey,'M13_AUTHZ_DENIED')}
    if(col==='memberEvents'){
     const functionCorrection=q.capability==='MEMBERS_GOVERNANCE_EXECUTE'&&c.data.correctionPath?.startsWith('memberFunctions/'),linkCorrection=command&&q.capability==='MEMBERS_INGRESS_EXECUTE'&&c.data.correctionPath?.startsWith('memberLinks/');
     const correction=(functionCorrection||linkCorrection)&&c.data.type==='RETIFICACAO'&&c.data.effect===null&&c.data.supersedes===null;
     if(correction){const change=x.changes.find(v=>v.path===c.data.correctionPath),prior=read.get(c.data.correctionPath);N(change&&prior&&hash(prior)===hash(c.data.prior)&&(!functionCorrection||change.data.endDateReal===c.data.effectiveDate)&&q.target.resources.includes(c.data.correctionPath),'M13_AUTHZ_DENIED');}
     N((c.data.idVinculo===q.target.linkId||correction&&linkCorrection)&&(correction||c.data.effect===q.target.effect)&&c.data.effectiveDate===q.target.effectiveDate,'M13_AUTHZ_DENIED');
    }
   }
   deadline=Math.min(x.deadline,C.ms(proof.expiresAt));
  }
  e.validate(x,read.get);const v=e.mutation(read.get,x);return assemble(tx,x,v,control,deadline);
 }
 function planRenew(tx,x){
  N(x&&['LEGACY','M13'].includes(x.mode),'M13_PLAN_INVALID');C.exact(x,x.mode==='LEGACY'?['id','expected','now','work','mode']:['id','expected','now','work','mode','deadline']);
  const control=x.mode==='M13'?authority(tx,x):null;if(control)N(Number.isSafeInteger(x.deadline)&&x.now<x.deadline&&x.work,'M13_DEADLINE_EXCEEDED');
  const e=engine(control),read=reader(tx),v=e.renew(read.get,x);return assemble(tx,{...x,kind:'RENEW'},v,control,control?x.deadline:Infinity);
 }
 // D may finalize a known denial atomically, with technical documents only.
 function planTerminal(tx,id,now,deadline){N((F.inspectTransaction(tx).environment==='SYNTHETIC_LOCAL' || f4OperationalDestination_(F.inspectTransaction(tx)))&&C.id(id)&&Number.isSafeInteger(now)&&Number.isSafeInteger(deadline)&&now<deadline,'M13_PLAN_INVALID');const control=authority(tx,{});return assemble(tx,{id,now,mode:'M13',kind:'TERMINAL'}, {pending:{},output:{},result:null},control,deadline)}
 // Called only by the governance transaction; authorization and exact typed effects
 // are recomputed here. No caller-supplied arbitrary mutation plan is accepted.
 function planBoardProcedure(tx,o,record){
  const get=p=>tx.get(p).data(),now=o.clock(),{c,auth}=f4InstitutionalGovernance_().control(get,o.config,o.identity,now,true,false,'INSTITUTIONAL_BOARD_ENACT');
  const stored=get('institutionalGovernanceDrafts/current')?.records.find(r=>r.id===record.id);N(stored&&hash(stored)===hash(record),'REVISION_CONFLICT');
  const x=f4MemberBoardEffects_().resolve(get,o,stored,auth,c),control=authority(tx,x),e=engine(control),evidence=x.evidence,summary=x.summary,functionId=x.functionId,responsibleFunctionId=x.responsibleFunctionId,documentaryAuthorization=x.documentaryAuthorization,roleId=x.roleId||null,vacantRoleOnly=x.vacantRoleOnly===true;
  for(const key of ['evidence','summary','functionId','responsibleFunctionId','documentaryAuthorization','enrollmentEvidenceRef','roleId','vacantRoleOnly'])delete x[key];
  e.validate(x,get);const v=e.mutation(get,x),plan=assemble(tx,x,v,control,Math.min(x.deadline,o.validUntil||x.deadline));
  return {plan,evidence,summary,functionId,responsibleFunctionId,documentaryAuthorization,roleId,vacantRoleOnly};
 }
 function planBoardAutomatic(tx,o,record){
  const get=p=>tx.get(p).data(),proof=f4BoardAutomation_().authority(get,o,record),stored=get('institutionalGovernanceDrafts/current')?.records.find(r=>r.id===record.id);N(stored&&hash(stored)===hash(record),'REVISION_CONFLICT');
  const x=f4MemberBoardEffects_().resolve(get,{...o,automatic:true},stored,null,proof.governance),control=authority(tx,x),e=engine(control),metadata={};
  for(const key of ['evidence','summary','functionId','responsibleFunctionId','documentaryAuthorization','enrollmentEvidenceRef']){metadata[key]=x[key];delete x[key];}
  e.validate(x,get);const v=e.mutation(get,x),plan=assemble(tx,x,v,control,Math.min(x.deadline,o.validUntil));return {plan,...metadata};
 }
 // Closed documentary rectification; never exposes arbitrary changes or relaxes
 // the normal profile command's field mask. The resolver checks the existing
 // administrative capability and exact protected approval inside this transaction.
 function planImportedInactive(tx,input,now){
  const control=authority(tx,{}),resolved=f4MemberImportRectification_().resolve(p=>tx.get(p).data(),input,now);
  if(resolved.replay)return {replay:true,receipt:resolved.receipt,plan:null};
  const x=resolved.mutation,e=engine(control);e.validate(x,p=>tx.get(p).data());
  const v=e.mutation(p=>tx.get(p).data(),x);N(v.output['memberCurrentStates/'+x.id]?.blocked===false&&v.output['memberCurrentStates/'+x.id]?.state===resolved.receipt.after.state,'M13_PLAN_INVALID');
  let plan=assemble(tx,x,v,control,x.deadline);
  const w={path:resolved.receiptPath,kind:'set',data:resolved.receipt};
  plan=appendTechnical(tx,plan,[w],value=>hash(value)===hash(w));
  return {replay:false,receipt:resolved.receipt,plan};
 }
 // Called only inside the governance transaction to adjust an active advisor's endDate canonically.
 function planAdvisorUpdate(tx,o,update){
  const get=p=>tx.get(p).data(),now=o.clock(),control=authority(tx,{}),e=engine(control);
  const loaded=f4MemberAuthz_().load(get,update.personId,control),fn=loaded.d['memberFunctions/'+update.functionId];
  N(fn&&fn.idPessoa===update.personId&&fn.idDiretoria===update.boardId,'RESOURCE_NOT_FOUND');
  const today=new Date(now-4*3600000).toISOString().slice(0,10);
  const board=get('memberGovernanceBoards/'+update.boardId);
  N(board&&update.endDate>=fn.startDate&&update.endDate<=board.endDate,'TERM_OUTSIDE_BOARD');
  const nextFn={...clone(fn),revision:fn.revision+1,endDatePlanned:update.endDate};
  const evtId='EVT_'+o.operationId;N(!get('memberEvents/'+evtId),'OPERATION_CONFLICT');
  const x={id:update.personId,expected:loaded.h.revision,changes:[{path:'memberFunctions/'+fn.id,expectedRevision:fn.revision,data:nextFn},{path:'memberEvents/'+evtId,expectedRevision:0,data:{schemaVersion:'m1-memberEvents-v1',id:evtId,revision:1,origin:'BOARD_PROCEDURE',idPessoa:update.personId,idVinculo:fn.idVinculo,type:'RETIFICACAO',effect:null,effectiveDate:today,endDate:null,supersedes:null,correctionPath:'memberFunctions/'+fn.id,prior:clone(fn)}}],now,boardExpected:{},mode:'M13',deadline:Math.min(o.validUntil||now+60000,now+60000)};
  e.validate(x,get);const v=e.mutation(get,x);return {plan:assemble(tx,x,v,control,x.deadline)};
 }
 return (f4MemberMutationPlan_.value_={planImportedInactive,planBoardAutomatic,planBoardProcedure,planAdvisorUpdate,planMutation,planRenew,planTerminal,applyMutationPlan,appendTechnical,assertBudget,limits:Object.freeze(limit)});
}
