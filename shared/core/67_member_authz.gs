// M64-B: pure source recheck; caller supplies a protected transaction read function.
// No token verifier, endpoint, transaction writer, configuration or grant issuer is activated here.
function f4MemberAuthz_(domain) {
 const K=domain?domain.contracts():f4MemberAuthzContracts_(),N=K.need,C=f4Core_(),T=f4Firestore_().Timestamp;
 function head(v,id,kind){K.exact(v,['schemaVersion','id','kind','revision','paths']);N(v.schemaVersion==='m11-head-v1'&&v.id===id&&v.kind===kind&&K.positive(v.revision));K.list(v.paths,K.resource,true);return v}
 function load(get,id,control){N(K.id(id));const h=head(get('memberAggregateHeads/'+id),id,'PERSON'),d={},boards={};const M=f4MemberModel_(true,control);
 for(const p of h.paths){N(/^member(Identities|Identifiers|PrivateProfiles|Links|Events|Functions)\/[A-Za-z0-9_-]{1,48}$/.test(p));const v=get(p);N(v&&v.idPessoa===id&&p.split('/')[1]===v.id);d[p]=v;}
 N(d['memberIdentities/'+id]);for(const f of M.rows(d,'memberFunctions')){const isV4=f.schemaVersion==='m1-memberFunctions-v4'&&f.idTermo===null;N(K.id(f.idDiretoria)&&K.id(f.idCargo)&&(isV4||K.id(f.idTermo)));const bh=head(get('memberBoardHeads/'+f.idDiretoria),f.idDiretoria,'BOARD');boards[bh.id]=bh;N(bh.paths.includes('memberGovernanceBoards/'+bh.id));for(const p of bh.paths){N(p==='memberGovernanceBoards/'+bh.id||p.startsWith('memberGovernanceBoardTerms/'));const v=get(p);N(v&&v.id===p.split('/')[1]);d[p]=v;if(p.startsWith('memberGovernanceBoardTerms/')){N(v.idDiretoria===bh.id&&K.id(v.idTermo));d['memberGovernanceTerms/'+v.idTermo]=get('memberGovernanceTerms/'+v.idTermo)}}for(const p of (isV4?['memberRoleCatalog/'+f.idCargo]:['memberRoleCatalog/'+f.idCargo,'memberGovernanceTerms/'+f.idTermo]))d[p]=get(p);}
 Object.values(d).forEach(v=>N(v));M.graph(d);return {h,d,boards,M};
 }
 function identify(get,uid,now,allowRestricted){N(typeof get==='function'&&Number.isSafeInteger(now));const control=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));N(control.mode==='CANONICAL');const b=get('memberAuthBindings/'+uid);N(b&&b.uid===uid&&b.active===true&&b.domainVersion==='m11'&&b.sourceRevision===b.revision);f4MemberModel_(true).validate('memberAuthBindings',b);
 const actor=load(get,b.idPessoa,control),person=actor.d['memberIdentities/'+b.idPessoa];N(person.active&&!person.technicalAccount);const portal=get('portalUsers/'+uid);N(K.digest(portal)===K.digest(f4MemberRepository_().bindingView(b,person)));
 const state=get('memberCurrentStates/'+b.idPessoa);K.exact(state,['schemaVersion','idPessoa','state','blocked','stale','sourceRevision','accessEpoch','policyVersion','asOf','startsAt','validUntil','egressEndsAtExclusive','technicalAccount']);const derived=actor.M.derive(actor.d,b.idPessoa,actor.h.revision,now);N(state.schemaVersion==='member-state-v1'&&state.idPessoa===b.idPessoa&&state.policyVersion===1&&state.sourceRevision===actor.h.revision&&state.accessEpoch===actor.h.revision&&(!state.blocked||allowRestricted?.(state,b))&&!state.stale&&state.technicalAccount===false&&state.state===derived.state.state&&(!derived.state.blocked||allowRestricted?.(derived.state,b)));N(K.timestamp(state.startsAt)<=now&&now<K.timestamp(state.validUntil));K.timestamp(state.asOf);N(state.egressEndsAtExclusive===null?derived.state.egressEndsAtExclusive===null:K.timestamp(state.egressEndsAtExclusive)===K.timestamp(derived.state.egressEndsAtExclusive));
 const subject=K.subject(get('memberAuthzSubjects/'+b.idPessoa));N(subject.active&&subject.idPessoa===b.idPessoa);
return {control,binding:b,actor,person,state,subject,derived};}
 function compute(get,r,now,proposed,governanceCommand,memberCommand){if(governanceCommand)f4MemberGovernanceContent_().request(r);else K.request(r);const technical=r.kind==='DEV_ADMIN',identified=technical?f4DevAdmin_().identify(get,r.uid,now):identify(get,r.uid,now,(s,b)=>domain?.suspended(get,r,s,b,now)),{control,binding:b,actor,person,state,subject,derived}=identified;
 const expected={authorityEpoch:control.epoch,policyEpoch:control.policyEpoch,readAuthzEpoch:control.readAuthzEpoch,subjectEpoch:subject.authzEpoch,bindingVersion:b.bindingVersion,personRevision:actor.h.revision};for(const k of Object.keys(expected))N(r.expected[k]===expected[k]);
 const cap=r.capability,target=r.target;let source,extra={},deadline=Math.min(K.timestamp(r.tokenExpiresAt),K.timestamp(r.admissionExpiresAt),...(technical?[]:[K.timestamp(state.validUntil),K.timestamp(derived.state.validUntil)]));
 if(technical){
  N(!domain&&r.sourceId===r.uid&&r.expected.authorizationRevision===identified.profile.revision);
  source=identified.profile;extra={profilePath:f4DevAdmin_().path(r.uid),devProfileRevision:source.revision,projectId:source.projectId};
  if(['MEMBERS_SELF_READ','MEMBERS_SELF_UPDATE','MEMBERS_VOLUNTARY_REQUEST'].includes(cap))N(target.personId===b.idPessoa);
  if(cap==='MEMBERS_SELF_UPDATE'){const correction=f4MemberProfileCorrections_().selfTarget(get,target,b.idPessoa);if(correction)extra={...extra,...correction};else{const p=actor.d['memberPrivateProfiles/'+b.idPessoa];N(target.resources.length===1&&target.resources[0]==='memberPrivateProfiles/'+b.idPessoa);extra={...extra,profileId:b.idPessoa,profileRevision:p?.revision||0,fields:target.fieldMask};}}
 }else if(r.kind==='DEV_TECHNICAL'){
  N(!domain&&!governanceCommand&&['MEMBERS_PROFILE_CORRECT','MEMBERS_INGRESS_EXECUTE'].includes(cap)&&r.sourceId===r.uid);
  const dev=f4DevAdministrativeAccess_().command(get,{uid:r.uid,expiresAt:K.timestamp(r.tokenExpiresAt)},now,cap,target,memberCommand);source=dev.source;N(r.expected.authorizationRevision===source.revision);deadline=Math.min(deadline,dev.validUntil);extra={grantId:source.id,grantRevision:source.revision,technicalGrantPath:f4DevAdministrativeAccess_().path(r.uid),technicalGrantRevision:source.revision,projectId:source.projectId};
 }else if(r.kind==='EXPLICIT'){
  const rawGrant=get('memberExplicitGrants/'+r.sourceId);N(rawGrant);
  if(rawGrant.schemaVersion==='member-explicit-grant-v14'){
   let effCap=cap,effRes=target.resources?.[0]||null,effAction=null,delegatedActCap=null;
   if(domain){
    const ct=target.command?.commandType||'';
    const pl=target.command?.payload||{};
    if(cap==='ACTIVITY_MANAGE'&&ct==='ACT.ACTIVITY_SAVE'){
     effCap='ACTIVITY_EXTENSAO_LOGISTICS';effAction='LOGISTICS_PREP';delegatedActCap=effCap;
     const actPath=pl.activityRef?f4ActivitiesModel_().path(pl.activityRef):target.resources?.find(p=>p.startsWith('canonicalActivities/'));
     N(actPath&&/^canonicalActivities\/[A-Za-z0-9_-]{1,48}$/.test(actPath),'RESOURCE_NOT_ASSIGNED');
     N(get(actPath),'RESOURCE_NOT_ASSIGNED');
     N(Array.isArray(target.resources)&&target.resources.filter(p=>p.startsWith('canonicalActivities/')).every(p=>p===actPath),'RESOURCE_NOT_ASSIGNED');
     N(!pl.rectificationRef&&!pl.presidentialDirectRectification&&!Object.hasOwn(pl,'countsAttendance')&&!Object.hasOwn(pl,'countsAbsence')&&!Object.hasOwn(pl,'allowsJustification')&&!['CANCELLED','ARCHIVED','OCCURRED','NOT_OCCURRED'].includes(pl.status),'AUTHORIZATION_DENIED');
     effRes=actPath;
    }else if(cap==='ACTIVITY_ATTENDANCE_MANAGE'&&['ACT.ATTENDANCE_SAVE_DRAFT','ACT.ATTENDANCE_RECORD'].includes(ct)){
     effCap='ACTIVITY_ATTENDANCE_ORDINARY_CALL';effAction='ORDINARY_CALL';delegatedActCap=effCap;
     const actPath=pl.activityRef?f4ActivitiesModel_().path(pl.activityRef):target.resources?.find(p=>p.startsWith('canonicalActivities/'));
     N(actPath&&/^canonicalActivities\/[A-Za-z0-9_-]{1,48}$/.test(actPath),'RESOURCE_NOT_ASSIGNED');
     const actId=actPath.split('/')[1];
     N(Array.isArray(target.resources)&&target.resources.filter(p=>p.startsWith('canonicalActivities/')).every(p=>p===actPath)&&target.resources.filter(p=>p.startsWith('activityAttendanceCollections/')).every(p=>p==='activityAttendanceCollections/'+actId),'RESOURCE_NOT_ASSIGNED');
     const col=get('activityAttendanceCollections/'+actId);
     if(col){N(col.extraordinaryAttendance?.status!=='ACTIVE'&&['DRAFT','OPEN'].includes(col.state),'AUTHORIZATION_DENIED');}
     effRes=actPath;
    }else{
     N(false,'AUTHORIZATION_DENIED');
    }
   }
   const dg=f4MemberGrantDelegationInterface_().evaluateEffectiveDelegation(get,rawGrant,now,{capability:effCap,resource:effRes,action:effAction,fields:target.fieldMask||[],requireServerIdentity:true});
   N(dg.authorized===true,dg.reason||'M13_AUTHZ_DENIED');
   N(rawGrant.granteeUid===r.uid&&rawGrant.granteePersonId===b.idPessoa&&rawGrant.granteeBindingVersion===b.bindingVersion&&rawGrant.granteeSubjectEpoch===subject.authzEpoch&&rawGrant.scopeKeys.includes(r.actorScope)&&rawGrant.revision===r.expected.authorizationRevision);
   if(rawGrant.targets){
    if(rawGrant.targets.allowedResources.length>0){
     if(delegatedActCap)N(rawGrant.targets.allowedResources.includes(effRes),'RESOURCE_NOT_ASSIGNED');
     else K.subset(target.resources,rawGrant.targets.allowedResources);
    }
    if(rawGrant.targets.allowedPersons.length>0)N(rawGrant.targets.allowedPersons.includes(target.personId));
    if(target.boardId!==null&&rawGrant.targets.allowedBoards.length>0)N(rawGrant.targets.allowedBoards.includes(target.boardId));
    if(!delegatedActCap&&target.scopeKey!==null&&rawGrant.targets.targetScopeKeys.length>0)N(rawGrant.targets.targetScopeKeys.includes(target.scopeKey));
   }
   if(!delegatedActCap&&rawGrant.fieldMasks?.[effCap])K.subset(target.fieldMask,rawGrant.fieldMasks[effCap]);
   deadline=Math.min(deadline,dg.expiresAt);
   source={...rawGrant,_v14:true,_delegatedActCap:delegatedActCap};
   extra={grantId:rawGrant.id,grantRevision:rawGrant.revision,grantKind:rawGrant.grantKind,grantorPersonId:rawGrant.grantorPersonId,grantorFunctionId:rawGrant.grantorFunctionId,granteeFunctionId:rawGrant.granteeFunctionId,approvalRef:rawGrant.approvalRef,origin:dg.origin};
  }else{
   source=K.grant(rawGrant);N(source.uid===r.uid&&source.idPessoa===b.idPessoa&&source.bindingVersion===b.bindingVersion&&source.subjectEpoch===subject.authzEpoch&&source.actorScopes.includes(r.actorScope));N(state.state==='MEMBRO_EFETIVO');extra={grantId:source.id,grantRevision:source.revision,issuerRef:source.issuerRef,approvalRef:source.approvalRef,targets:source.targets};
  }
 }else{
  source=K.policy(get('memberAuthzPolicies/'+r.sourceId));N(source.proofKind===r.kind);extra={policyId:source.id,policyRevision:source.revision};
  if(r.kind==='SELF'){
   if(domain)domain.self(get,r,state,b,source,now);else {N(['MEMBERS_SELF_READ','MEMBERS_SELF_UPDATE','MEMBERS_VOLUNTARY_REQUEST'].includes(cap)&&target.personId===b.idPessoa);const sp=control.selfReadPolicy;N(['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE','EGRESSO'].includes(state.state));
   if(cap==='MEMBERS_SELF_READ'){N(source.id===sp.policyId&&source.revision===sp.policyRevision&&sp.eligibleStates.includes(state.state)&&K.digest(source.fieldMasks.MEMBERS_SELF_READ)===K.digest(sp.fieldMasks.MEMBERS_SELF_READ)&&K.timestamp(source.issuedAt)===K.timestamp(sp.issuedAt)&&K.timestamp(source.expiresAt)===K.timestamp(sp.expiresAt));
    // Minha atuacao exposes only the actor's sanitized function records. This
    // read does not make an ingressante/egresso eligible for a ROLE command.
    const ownFunctions=target.fieldMask.length===f4MemberContracts_().dtoFields.length&&target.fieldMask.every(f=>f4MemberContracts_().dtoFields.includes(f))&&target.resources.every(p=>p==='memberCurrentStates/'+b.idPessoa||p.startsWith('memberFunctions/')&&actor.d[p]?.idPessoa===b.idPessoa);
    if(!ownFunctions&&state.state==='MEMBRO_INGRESSANTE')K.subset(target.fieldMask,['idPessoa','state','displayLabel','profileDetails','contactEmail']);if(!ownFunctions&&state.state==='EGRESSO')K.subset(target.fieldMask,['idPessoa','state','egressEndsAtExclusive','displayLabel','profileDetails','contactEmail']);}
   else if(cap==='MEMBERS_VOLUNTARY_REQUEST'){N(['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(state.state)&&target.fieldMask.length===0);}
   else{N(['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(state.state));const correction=f4MemberProfileCorrections_().selfTarget(get,target,b.idPessoa);if(correction)Object.assign(extra,correction);else{K.subset(target.fieldMask,f4MemberProfileContract_().editable);const profile=actor.d['memberPrivateProfiles/'+b.idPessoa];N(target.resources.length===1&&target.resources[0]==='memberPrivateProfiles/'+b.idPessoa);extra.profileId=b.idPessoa;extra.profileRevision=profile?.revision||0;extra.fields=target.fieldMask;}}
   }
  }else{
   const f=actor.d['memberFunctions/'+r.functionId];N(f&&f.scopeKey!==null&&derived.currentFunctions.some(x=>x.idVigencia===f.id));const isV4=f.schemaVersion==='m1-memberFunctions-v4'&&f.idTermo===null;const role=actor.d['memberRoleCatalog/'+f.idCargo],s=source.actorSelector;N(actor.M.functionEligible(state.state,role));N(s.roleKey===role.roleKey&&s.group===role.group&&s.actorScope===f.scopeKey&&r.actorScope===s.actorScope&&K.roleCapability(cap,s,source.targets));const board=actor.d['memberGovernanceBoards/'+f.idDiretoria],term=isV4?null:actor.d['memberGovernanceTerms/'+f.idTermo];
   const relation=isV4?null:(()=>{const rels=actor.M.rows(actor.d,'memberGovernanceBoardTerms').filter(v=>v.idDiretoria===f.idDiretoria&&v.idTermo===f.idTermo&&actor.M.interval(v.startDate,v.endDate).a<=now&&now<actor.M.interval(v.startDate,v.endDate).z);N(rels.length===1);return rels[0];})();for(const v of (isV4?[f,board]:[f,board,term,relation])){const iv=actor.M.interval(v.startDate,v.endDateReal||v.endDatePlanned||v.endDate);N(iv.a<=now&&now<iv.z);deadline=Math.min(deadline,iv.z)}
   extra={...extra,functionId:f.id,functionRevision:f.revision,roleId:role.id,roleRevision:role.revision,actorScope:f.scopeKey,boardId:board.id,boardEpoch:actor.boards[board.id].revision,termId:isV4?null:term.id,termRevision:isV4?null:term.revision,relationId:isV4?null:relation.id,relationRevision:isV4?null:relation.revision};
  }
 }
 if(!technical&&r.kind!=='DEV_TECHNICAL'){N(source.id===r.sourceId&&source.active&&source.revision===r.expected.authorizationRevision&&(source._delegatedActCap?source.capabilities.includes(source._delegatedActCap):source.capabilities.includes(cap)));if(source._v14){const expMs=source.expiresAt&&typeof source.expiresAt.toMillis==='function'?source.expiresAt.toMillis():source.expiresAt;deadline=Math.min(deadline,expMs);}else{K.live(source,now);if(governanceCommand)f4MemberGovernanceContent_().match(target,source.targets);else{if(domain?.match)domain.match(get,target,source.targets,b.idPessoa);else if(cap==='MEMBERS_VOLUNTARY_REQUEST')f4MemberVoluntaryScope_(target,source.targets,b.idPessoa);else f4MemberOperationalScope_(get,r,source.targets,b.idPessoa,memberCommand,now);K.subset(target.fieldMask,source.fieldMasks[cap]);}deadline=Math.min(deadline,K.timestamp(source.expiresAt));}}
 const targetAggregate=domain?actor:governanceCommand?null:proposed||(target.personId===b.idPessoa?actor:load(get,target.personId,control));const targetDerived=targetAggregate&&targetAggregate.M.derive(targetAggregate.d,target.personId,targetAggregate.h.revision,now);
 const evidence=domain?[]:governanceCommand?f4MemberGovernanceContent_().evidence(get,r,governanceCommand,now).rows:f4MemberEvidence_().check(get,r,targetAggregate,now);for(const e of evidence)deadline=Math.min(deadline,K.timestamp(e.expiresAt));N(now<deadline);
 const proof={schemaVersion:domain?'act-authz-proof-v13':'member-authz-proof-v13',kind:r.kind,uid:r.uid,idPessoa:b.idPessoa,capability:cap,authorityEpoch:control.epoch,policyEpoch:control.policyEpoch,subjectEpoch:subject.authzEpoch,bindingVersion:b.bindingVersion,personRevision:actor.h.revision,stateRevision:state.sourceRevision,targetsDigest:K.digest(target),evidenceRevisions:evidence.map(e=>({id:e.id,revision:e.revision})),issuedAt:T.fromMillis(now),expiresAt:T.fromMillis(deadline),...extra};
 return {proof,control,binding:b,subject,actor,target:targetAggregate,targetDerived,request:r};
 }
 function recheck(get,r,proof,now){N(proof&&K.timestamp(proof.issuedAt)<=now&&now<K.timestamp(proof.expiresAt));const next=authorize(get,r,now).proof;const stable=v=>Object.fromEntries(Object.entries(v).filter(([k])=>!['issuedAt','expiresAt'].includes(k)));N(K.digest(stable(next))===K.digest(stable(proof))&&K.timestamp(next.expiresAt)>=K.timestamp(proof.expiresAt));return next}
 function authorize(get,r,now){return compute(get,r,now,null)}
 // Only C's exact protected ingress proposal may supply a prospective TARGET graph.
 // Actor, binding, policy/grant and every authority fence still use canonical get.
 function authorizeCommand(get,q,r,now){N(r.commandType==='members.ingress.execute'&&q.capability==='MEMBERS_INGRESS_EXECUTE'&&q.target.personId===r.target.personId&&q.target.linkId===r.target.linkId);const p=f4MemberIngressCommands_().proposal(get,r,now);N(q.target.effect===p.effect&&q.target.effectiveDate===p.effectiveDate&&K.digest([...q.target.resources].sort())===K.digest(p.changes.map(c=>c.path).sort()));return compute(get,q,now,p.target,null,r)}
 function recheckCommand(get,q,proof,now,r){N(proof&&K.timestamp(proof.issuedAt)<=now&&now<K.timestamp(proof.expiresAt));const next=authorizeCommand(get,q,r,now).proof;const stable=v=>Object.fromEntries(Object.entries(v).filter(([k])=>!['issuedAt','expiresAt'].includes(k)));N(K.digest(stable(next))===K.digest(stable(proof))&&K.timestamp(next.expiresAt)>=K.timestamp(proof.expiresAt));return next}
 function authorizeGovernance(get,q,r,now){N(r.commandType==='members.governance.boardTerm');return compute(get,q,now,null,r)}
 function recheckGovernance(get,q,proof,now,r){N(proof&&K.timestamp(proof.issuedAt)<=now&&now<K.timestamp(proof.expiresAt));const next=authorizeGovernance(get,q,r,now).proof;const stable=v=>Object.fromEntries(Object.entries(v).filter(([k])=>!['issuedAt','expiresAt'].includes(k)));N(K.digest(stable(next))===K.digest(stable(proof))&&K.timestamp(next.expiresAt)>=K.timestamp(proof.expiresAt));return next}
 function authorizeOnboardingBinding(get,q,ingress,binding,now){N(q.capability==='MEMBERS_BINDING_MANAGE'&&['EXPLICIT','DEV_ADMIN'].includes(q.kind)&&ingress.commandType==='members.ingress.execute'&&binding.commandType==='members.binding.associate'&&q.target.personId===ingress.target.personId&&binding.target.personId===ingress.target.personId);N(K.digest([...q.target.resources].sort())===K.digest(['memberAuthBindings/'+binding.target.uid,'portalUsers/'+binding.target.uid,'portalAccessStatus/'+binding.target.uid].sort()));const proposed=get('memberAggregateHeads/'+q.target.personId)?null:f4MemberIngressCommands_().proposal(get,ingress,now).target;return compute(get,q,now,proposed);}
 return {identify,authorize,recheck,load,authorizeCommand,recheckCommand,authorizeGovernance,recheckGovernance,authorizeOnboardingBinding};
}
