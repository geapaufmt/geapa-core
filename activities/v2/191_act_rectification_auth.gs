// Canonical Presidential / substituting Vice-Presidential authorization for Level-3
// post-realization activity rectifications, with atomic application and notifications.
function f4ActivitiesRectificationCommands_(x){
 const {M,N,p,load,save,revision,get,now,actor}=x;
 const P=f4ActivityEditPolicy_();
 const L3=['dataAtividade','idConfigModelo','cargaHoraria','contaPresenca','contaFalta','permiteJustificativa'];
 const text=(v,max=2000)=>{N(typeof v==='string'&&v.trim()&&v.length<=max,'INCOMPLETE_REQUEST','REASON_REQUIRED');return v.trim();};
 const stampIso=v=>typeof v==='number'?new Date(v).toISOString():M.ms(v)?new Date(M.ms(v)).toISOString():'';
 function recordHistory(action,subjectRef,summary,key){
  const r=M.ref('history',M.hash({operationId:x.operationId,action,subject:key}).slice(0,32));
  if(get(M.path(r)))return;
  save(r,{action,subjectRef,ownerPersonRef:'',visibility:'BOARD',summary,occurredAt:M.stamp(now),actorAuthorityBasis:x.authorityBasis,actor,recordedAt:M.stamp(now)});
 }
 function notifyRecipients(personIds,eventName,title,body,metadata){
  const sent=new Set();
  for(const personId of personIds){
   if(!personId||sent.has(personId))continue;
   sent.add(personId);
   const res=f4MemberNotifications_().delivery(get,{personId,operationId:x.operationId,event:eventName,title,body,targetRoute:'/admin/atividades',category:'OPERACIONAL',metadata},now);
   for(const w of res.writes)x.set(w.path,w.data);
  }
 }
 function resolvePresidentialRecipients(excludePersonId){
  const config=x.options?.config,today=M.day(now),recipients=new Set();
  if(config){
   const db=f4Firestore_().connect(config);
   const boards=db.query({collection:'memberGovernanceBoards',filters:[],limit:20,order:[{field:'__name__',direction:'ASCENDING'}]});
   const activeBoards=boards.filter(b=>{
    const d=b.data||{};const s=d.startDate||'',e=d.endDate||'';
    return (!s||today>=s)&&(!e||today<=e);
   });
   const scanBoards=activeBoards.length?activeBoards:boards;
   for(const b of scanBoards){
    const fns=db.query({collection:'memberFunctions',filters:[{field:'idDiretoria',op:'EQUAL',value:b.data.id||b.id}],limit:20,order:[{field:'__name__',direction:'ASCENDING'}]});
    for(const row of fns){
     const f=row.data,pid=f?.idPessoa;
     if(!pid||pid===excludePersonId)continue;
     const role=f.idCargo&&get('memberRoleCatalog/'+f.idCargo);
     if(!role||!['PRESIDENTE','VICE_PRESIDENTE'].includes(role.roleKey)||f.scopeKey!=='PRESIDENCIA')continue;
     if(P.hasPresidentialAuthority(get,pid,()=>now,config))recipients.add(pid);
    }
   }
  }
  const sub=f4PresidentialAuthority_().normalizeSubstitution(get('institutionalPresidentialSubstitutions/current'));
  if(sub&&sub.personId&&sub.personId!==excludePersonId&&Number.isSafeInteger(sub.startsAt)&&Number.isSafeInteger(sub.endsAt)&&sub.startsAt<=now&&now<sub.endsAt){
   if(P.hasPresidentialAuthority(get,sub.personId,()=>now,config))recipients.add(sub.personId);
  }
  return [...recipients];
 }
 return {
  ACTIVITY_RECTIFICATION_PROPOSE(){
   N(p.activityRef?.kind==='activity'&&p.proposalRef?.kind==='rectification','VALIDATION_ERROR');
   const activity=load(p.activityRef,true);
   N(Number.isSafeInteger(p.baseActivityRevision)&&p.baseActivityRevision===activity.revision,'STALE_REVISION','DISPLAYED_ACTIVITY_CHANGED');
   const c=load(M.ref('attendanceCollection',activity.id),false,true);
   const policy=P.evaluate({a:activity,c,get,clock:()=>now,board:true,actorPersonId:actor.personId,config:x.options?.config});
   N(policy.fase==='POST_REALIZATION','INVALID_STATE_TRANSITION',policy.bloqueioGeral||'POST_REALIZATION_REQUIRED');
   const reasonText=text(p.reason);
   const rawChanges=p.proposedChanges;
   N(rawChanges&&Object.getPrototypeOf(rawChanges)===Object.prototype&&Object.keys(rawChanges).length>0,'INCOMPLETE_REQUEST','RECTIFICATION_EMPTY');
   for(const key of Object.keys(rawChanges)){
    N(!P.levels[4].includes(key),'AUTHORIZATION_DENIED','FIELD_PROTECTED_LEVEL4');
    N(L3.includes(key),'VALIDATION_ERROR','RECTIFICATION_LEVEL3_ONLY');
   }
   const before=P.snapshotForDiff(activity),proposed={},changes=[];
   for(const key of L3){
    if(!Object.hasOwn(rawChanges,key))continue;
    let val=rawChanges[key];
    if(key==='dataAtividade'){M.civil(val);}
    else if(key==='idConfigModelo'){N(M.id(val),'VALIDATION_ERROR');const targetType=get('activityTypes/'+val);N(targetType&&(targetType.status==='ACTIVE'||targetType.governance?.state==='APPROVED'),'CONFIG_CAPABILITY_DISABLED');}
    else if(key==='cargaHoraria'){val=Number(val);N(Number.isFinite(val)&&val>0&&val<=24,'VALIDATION_ERROR');const mins=Math.round(val*60);N(Number.isSafeInteger(mins)&&mins>0&&mins<=1440,'VALIDATION_ERROR');val=mins/60;}
    else{N(typeof val==='boolean','VALIDATION_ERROR');}
    if(M.hash(before[key]??null)!==M.hash(val??null)){
     proposed[key]=val;
     changes.push({campo:key,rotulo:P.labels[key]||key,nivel:3,antes:before[key]??null,depois:val});
    }
   }
   N(changes.length>0,'INCOMPLETE_REQUEST','NO_EFFECTIVE_CHANGES');
   for(const ch of changes){
    if(policy.campos[ch.campo]?.requerControleIndependente)N(false,'INVALID_STATE_TRANSITION','INDEPENDENT_FREQUENCY_CONTROL_REQUIRED');
   }
   N(!get(M.path(p.proposalRef)),'CONFLICT','PROPOSAL_EXISTS');
   const propFnId=x.authorityBasis?.functionBasis?.functionId||null;
   const propFn=propFnId?get('memberFunctions/'+propFnId):null;
   const propBoardId=propFn?.idDiretoria||null;
   const propAuthEpoch=get('memberAuthorityControl/MEMBERS')?.epoch||null;
   const impacts=[...new Set(changes.flatMap(ch=>policy.campos[ch.campo]?.impactos||[]))];
   const beforeSnapshot=Object.fromEntries(changes.map(ch=>[ch.campo,ch.antes]));
   const saved=revision(p.proposalRef,{
    schemaVersion:'activity-rectification-proposal-v1',
    activityRef:p.activityRef,
    ...(activity.cycleRef?{cycleRef:activity.cycleRef}:{}),
    ...(activity.cycleId?{cycleId:activity.cycleId}:{}),
    state:'PENDING',
    baseActivityRevision:activity.revision,
    proposerPersonId:actor.personId,
    proposerPersonRef:actor.personRef,
    proposerAuthorityBasis:x.authorityBasis,
    ...(propFnId?{proposerFunctionId:propFnId}:{}),
    ...(propBoardId?{proposerBoardId:propBoardId}:{}),
    ...(propAuthEpoch!==null?{proposerAuthorityEpoch:propAuthEpoch}:{}),
    competentAuthority:'PRESIDENCIA',
    reason:reasonText,
    proposedChanges:proposed,
    proposedChangesHash:M.hash(proposed),
    beforeSnapshot,
    beforeSnapshotHash:M.hash(beforeSnapshot),
    changes,
    impacts,
    proposedAt:M.stamp(now)
   });
   recordHistory('ACTIVITY_RECTIFICATION_PROPOSED',p.activityRef,changes.map(ch=>ch.rotulo).join(', ')+' — '+reasonText,p.proposalRef.id+':PROPOSED');
   const recipients=resolvePresidentialRecipients(actor.personId);
   if(recipients.length){
    notifyRecipients(recipients,'ACTIVITY_RECTIFICATION_PROPOSED','Proposta de retificação Nível 3','A atividade "'+(activity.title||activity.id)+'" recebeu proposta de retificação estrutural para análise da Presidência.',{activityId:activity.id,proposalId:p.proposalRef.id,eventAction:'PROPOSED'});
   }
   return {proposalRef:p.proposalRef,state:saved.state,changes,notifiedCount:recipients.length};
  },
  ACTIVITY_RECTIFICATION_DECIDE(){
   N(p.proposalRef?.kind==='rectification'&&['APPROVE','REJECT'].includes(p.decision),'VALIDATION_ERROR');
   const proposal=load(p.proposalRef,true);
   N(proposal.state==='PENDING','INVALID_STATE_TRANSITION','PROPOSAL_NOT_PENDING');
   const activity=load(proposal.activityRef,true);
   const config=x.options?.config;
   const presInfo=P.presidentialAuthorityInfo(get,actor.personId,()=>now,config);
   N(presInfo.authorized,'AUTHORIZATION_DENIED','PRESIDENTIAL_AUTHORITY_REQUIRED');
   N(proposal.proposerPersonId!==actor.personId,'AUTHORIZATION_DENIED','SELF_APPROVAL_FORBIDDEN');
   const reasonText=text(p.reason);
   if(proposal.proposedChangesHash)N(M.hash(proposal.proposedChanges||{})===proposal.proposedChangesHash,'INVALID_STATE_TRANSITION','PROPOSAL_CONTENT_MISMATCH');
   if(p.decision==='APPROVE'){
    const today=M.day(now);
    const fn=proposal.proposerFunctionId?get('memberFunctions/'+proposal.proposerFunctionId):null;
    const brd=proposal.proposerBoardId?get('memberGovernanceBoards/'+proposal.proposerBoardId):null;
    const fnInvalid=!!(proposal.proposerFunctionId&&(!fn||fn.endDateReal||(fn.endDatePlanned&&today>fn.endDatePlanned)));
    const brdInvalid=!!(proposal.proposerBoardId&&brd&&brd.endDate&&today>brd.endDate);
    if(activity.revision!==proposal.baseActivityRevision||fnInvalid||brdInvalid){
     const invalidReason=activity.revision!==proposal.baseActivityRevision?'ACTIVITY_REVISION_CHANGED':'AUTHORITY_OR_BOARD_CHANGED';
     const invalidated=revision(p.proposalRef,{...proposal,state:'INVALIDATED',invalidatedReason:invalidReason,decidedBy:actor.personRef,decidedByPersonId:actor.personId,presidentialAuthority:presInfo.kind,decidedAt:M.stamp(now),decisionReason:reasonText});
     recordHistory('ACTIVITY_RECTIFICATION_INVALIDATED',proposal.activityRef,invalidReason==='ACTIVITY_REVISION_CHANGED'?'Proposta invalidada por alteração concorrente da atividade':'Proposta invalidada por mudança de gestão ou vigência institucional',p.proposalRef.id+':INVALIDATED');
     if(proposal.proposerPersonId&&proposal.proposerPersonId!==actor.personId){
      notifyRecipients([proposal.proposerPersonId],'ACTIVITY_RECTIFICATION_REVOKED','Proposta de retificação invalidada','A atividade "'+(activity.title||activity.id)+'" sofreu alteração incompatível ou mudança institucional; a proposta pendente foi invalidada sem modificar o registro.',{activityId:activity.id,proposalId:p.proposalRef.id,eventAction:'INVALIDATED',invalidatedReason:invalidReason});
     }
     return {proposalRef:p.proposalRef,state:invalidated.state,code:'PROPOSAL_INVALIDATED',invalidatedReason:invalidReason,applied:false};
    }
   }
   if(p.decision==='REJECT'){
    const rejected=revision(p.proposalRef,{...proposal,state:'REJECTED',decidedBy:actor.personRef,decidedByPersonId:actor.personId,presidentialAuthority:presInfo.kind,decidedAt:M.stamp(now),decisionReason:reasonText});
    recordHistory('ACTIVITY_RECTIFICATION_REJECTED',proposal.activityRef,reasonText,p.proposalRef.id+':REJECTED');
    if(proposal.proposerPersonId&&proposal.proposerPersonId!==actor.personId){
     notifyRecipients([proposal.proposerPersonId],'ACTIVITY_RECTIFICATION_REJECTED','Proposta de retificação indeferida','Sua proposta de retificação Nível 3 na atividade "'+(activity.title||activity.id)+'" foi indeferida: '+reasonText,{activityId:activity.id,proposalId:p.proposalRef.id,eventAction:'REJECTED'});
    }
    return {proposalRef:p.proposalRef,state:rejected.state,applied:false};
   }
   const pc=proposal.proposedChanges||{};
   let startsAt=M.ms(activity.startsAt),endsAt=M.ms(activity.endsAt);
   if(pc.dataAtividade){
    const hhmm=t=>Utilities.formatDate(new Date(M.ms(t)),'America/Cuiaba','HH:mm');
    const parseHm=s=>{const [h,m]=s.split(':').map(Number);return (h*60+m)*60000;};
    const baseDay=f4Core_().civilStart(pc.dataAtividade);
    startsAt=baseDay+parseHm(hhmm(activity.startsAt));
    endsAt=baseDay+parseHm(hhmm(activity.endsAt));
   }
   const typeRef=pc.idConfigModelo?M.ref('activityType',pc.idConfigModelo):activity.typeRef;
   const savePayload={
    activityRef:proposal.activityRef,
    typeRef,
    ...(activity.academicSemesterId?{academicSemesterRef:M.ref('academicSemester',activity.academicSemesterId)}:{}),
    title:activity.title,
    location:activity.location,
    startsAt,
    endsAt,
    status:activity.status,
    details:activity.details||{},
    ...(activity.modelContent?{modelContent:activity.modelContent}:{}),
    ...(activity.guestParticipants?{guestParticipants:activity.guestParticipants}:{}),
    ...(pc.cargaHoraria!==undefined?{durationMinutes:Math.round(Number(pc.cargaHoraria)*60)}:{}),
    ...(pc.contaPresenca!==undefined?{countsAttendance:pc.contaPresenca}:{}),
    ...(pc.contaFalta!==undefined?{countsAbsence:pc.contaFalta}:{}),
    ...(pc.permiteJustificativa!==undefined?{allowsJustification:pc.permiteJustificativa}:{}),
    editReason:reasonText,
    confirmed:true,
    rectificationRef:p.proposalRef,
    decision:{reasonCode:'PRESIDENTIAL_RECTIFICATION_APPROVED',reason:reasonText}
   };
   const rectificationMeta={proposalId:p.proposalRef.id,proposerPersonRef:proposal.proposerPersonRef,proposerPersonId:proposal.proposerPersonId,deciderPersonRef:actor.personRef,deciderPersonId:actor.personId,presidentialAuthority:presInfo.kind};
   const saveRes=f4AttendanceCommands_({...x,p:savePayload,cmd:'ACTIVITY_SAVE',rectificationApplied:true,rectificationMeta}).ACTIVITY_SAVE();
   const approved=revision(p.proposalRef,{...proposal,state:'APPROVED',appliedActivityRevision:activity.revision+1,decidedBy:actor.personRef,decidedByPersonId:actor.personId,presidentialAuthority:presInfo.kind,decidedAt:M.stamp(now),decisionReason:reasonText});
   recordHistory('ACTIVITY_RECTIFICATION_APPROVED',proposal.activityRef,reasonText,p.proposalRef.id+':APPROVED');
   if(proposal.proposerPersonId&&proposal.proposerPersonId!==actor.personId){
    notifyRecipients([proposal.proposerPersonId],'ACTIVITY_RECTIFICATION_APPROVED','Retificação Nível 3 aprovada e aplicada','Sua proposta de retificação na atividade "'+(activity.title||activity.id)+'" foi aprovada pela Presidência e aplicada.',{activityId:activity.id,proposalId:p.proposalRef.id,eventAction:'APPROVED',decidedAt:stampIso(now)});
   }
   return {proposalRef:p.proposalRef,state:approved.state,applied:true,activityRevision:activity.revision+1,editAudit:saveRes.editAudit};
  },
  ACTIVITY_RECTIFICATION_REVOKE(){
   N(p.proposalRef?.kind==='rectification','VALIDATION_ERROR');
   const proposal=load(p.proposalRef,true);
   N(proposal.state==='PENDING','INVALID_STATE_TRANSITION','PROPOSAL_NOT_PENDING');
   const activity=load(proposal.activityRef,true);
   const config=x.options?.config;
   const isPres=P.hasPresidentialAuthority(get,actor.personId,()=>now,config);
   N(actor.personId===proposal.proposerPersonId||isPres,'AUTHORIZATION_DENIED','REVOKE_NOT_AUTHORIZED');
   const reasonText=text(p.reason);
   const revoked=revision(p.proposalRef,{...proposal,state:'REVOKED',revokedBy:actor.personRef,revokedByPersonId:actor.personId,revokedAt:M.stamp(now),revokeReason:reasonText});
   recordHistory('ACTIVITY_RECTIFICATION_REVOKED',proposal.activityRef,reasonText,p.proposalRef.id+':REVOKED');
   const targets=actor.personId===proposal.proposerPersonId?resolvePresidentialRecipients(actor.personId):(proposal.proposerPersonId&&proposal.proposerPersonId!==actor.personId?[proposal.proposerPersonId]:[]);
   if(targets.length){
    notifyRecipients(targets,'ACTIVITY_RECTIFICATION_REVOKED','Proposta de retificação revogada','A proposta de retificação na atividade "'+(activity.title||activity.id)+'" foi revogada: '+reasonText,{activityId:activity.id,proposalId:p.proposalRef.id,eventAction:'REVOKED'});
   }
   return {proposalRef:p.proposalRef,state:revoked.state};
  }
 };
}
