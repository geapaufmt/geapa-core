// Request-local affordances, never an admission or a portable authorization proof.
function f4ActivityContextActions_(options,id){
 const M=f4ActivitiesModel_(),N=M.need,ports=options.ports,clock=options.clock||Date.now;
 N(M.id(id),'VALIDATION_ERROR');
 return ports.readWithAuthoritySnapshot((check,get)=>{
  const ref=M.ref('activity',id),auth=ports.readAuthority([M.path(ref)],false),a=get(M.path(ref));
  N(a&&a.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT','RESOURCE_NOT_FOUND');check([auth]);
  const now=clock(),c=get('activityAttendanceCollections/'+id),historical=['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode),locked=a.administrativeReview?.state==='CONFIRMED';
  const actions=[],memo=new Map();
  function allowed(command,refs=[ref]){const key=command+refs.map(M.path).join();if(!memo.has(key))memo.set(key,ports.commandAccess(command,refs));return memo.get(key);}
  function add(id,label,command,enabled,reason,refs){if(!command||allowed(command,refs))actions.push({id,label,enabled:!!enabled,reason:enabled?'':reason});}
  add('detail','Ver detalhes',null,true,'');
  add('edit','Editar','ACTIVITY_SAVE',!historical&&!locked&&!a.realizationRef&&!['CANCELLED','ARCHIVED'].includes(a.status),locked?'Atividade conferida: edição bloqueada.':historical?'Registro histórico: utilize a conferência autorizada.':'O estado da atividade não permite edição comum.');
  if(a.administrativeReview)add('review','Conferência administrativa','ACTIVITY_ADMIN_REVIEW',!locked, 'Atividade já conferida.');
  const normal=!historical,notCancelled=!['CANCELLED','ARCHIVED'].includes(a.status);
  if(a.publicationStatus==='PUBLICADO')add('hide','Ocultar','ACTIVITY_PUBLICATION_SET',normal,'Registro histórico somente leitura.');
  else add('publish','Publicar','ACTIVITY_PUBLICATION_SET',normal&&notCancelled&&!a.realizationRef&&!!(a.title&&a.location&&a.format&&a.typeSnapshot?.portalModel),'Estado ou dados obrigatórios impedem a publicação.');
  if(a.status==='CANCELLED')add('reopen','Reabrir','ACTIVITY_PUBLICATION_SET',normal,'Registro histórico somente leitura.');
  else add('cancel','Cancelar atividade','ACTIVITY_PUBLICATION_SET',normal&&notCancelled&&!a.realizationRef,'Atividade histórica, encerrada ou já realizada.');
  add('realize','Registrar realização','ACTIVITY_REALIZE',normal&&notCancelled&&!a.realizationRef&&a.civilDate<=M.day(now),'A atividade precisa ser operacional, ainda não realizada e ocorrer até hoje.');
  add('attendance','Gerenciar chamada','ATTENDANCE_FINALIZE',normal&&notCancelled&&!!c,'Não existe chamada operacional elegível.');
  const exceptionalAttendance=f4ExtraordinaryAttendanceEligibility_(a,c,now),authorization=c?.extraordinaryAttendance,activeAuthorization=authorization?.status==='ACTIVE';
  if(c)add('attendance-authorization',activeAuthorization?'Revogar autorização de chamada extraordinária':'Autorizar chamada extraordinária',activeAuthorization?'ATTENDANCE_EXTRAORDINARY_REVOKE':'ATTENDANCE_EXTRAORDINARY_AUTHORIZE',activeAuthorization||exceptionalAttendance.eligible,exceptionalAttendance.reason);
  if(c?.state==='CLOSED')add('attendance-view','Visualizar chamada',null,true,'');
  N((c?.exceptionalWindowRefs||[]).length<=32&&Object.keys(c?.roster||{}).length<=200,'SCOPE_TOO_LARGE');
  const windows=(c?.exceptionalWindowRefs||[]).map(r=>({ref:r,value:get(M.path(r))})).filter(v=>v.value?.activityRefs?.some(r=>r.id===id));
  const active=windows.some(v=>v.value.status==='OPEN'&&M.ms(v.value.newDeadline)>now);
  const eligibility=f4ExceptionalWindowEligibility_(get,a,c,now);
  add('window',active?'Gerenciar prazo extraordinário':'Reabrir prazo de justificativas','ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN',eligibility.eligible,eligibility.reason);
  add('history','Histórico e vínculos',null,true,'');
  const presTargets=[],coveredPreagendaUnits=new Set();
  for(const ref of a.historicalPresentationRefs||[]){
   const pr=get(M.path(ref));if(!pr)continue;
   if(pr.continuity?.schemaVersion==='presentation-continuity-v1'&&pr.unitRef){presTargets.push({kind:'unit',ref:pr.unitRef});coveredPreagendaUnits.add(pr.unitRef.id);}
   else if(pr.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity){
    const linked=f4HistoricalLinkedPreagendaTheme_(pr,a,get);
    if(linked.unit)coveredPreagendaUnits.add(linked.unit.id);
    presTargets.push({kind:'presentation',ref,pr,preAgendaUnit:linked.unit,authRef:a.status==='OCCURRED'&&a.realizationRef?ref:linked.unit?M.ref('unit',linked.unit.id):ref});
   }
  }
  if(a.presentationSessionRef){const s=get(M.path(a.presentationSessionRef));for(const sl of s?.slots||[])if(sl?.unitRef&&!coveredPreagendaUnits.has(sl.unitRef.id))presTargets.push({kind:'unit',ref:sl.unitRef,s,authRef:sl.unitRef});}
  const authorizedTargets=presTargets.filter(item=>allowed('THEME_REGULARIZE_ADMIN',[item.authRef||item.ref]));
  if(authorizedTargets.length){
   let eligible=false,firstBlocker='';
   for(const item of authorizedTargets){
    if(item.kind==='unit'){
     const u=get(M.path(item.ref)),s=item.s||(u?.assignmentRef&&get(M.path(u.assignmentRef))?.sessionRef&&get(M.path(get(M.path(u.assignmentRef)).sessionRef)));
     if(!u)continue;
     const diag=f4PresentationRegularizationDiagnostic_({kind:'unit',u,activity:a,session:s,get,ports,clock:()=>now,board:true});
     if(diag.elegivel){eligible=true;break;}
     if(!firstBlocker&&diag.resumoBloqueio)firstBlocker=diag.resumoBloqueio;
    }else{
     const pr=item.pr||get(M.path(item.ref));
     if(!pr)continue;
     const diag=f4PresentationRegularizationDiagnostic_({kind:'historical',pr,activity:a,get,ports,clock:()=>now,board:true,preAgendaUnit:item.preAgendaUnit});
     if(diag.elegivel){eligible=true;break;}
     if(!firstBlocker&&diag.resumoBloqueio)firstBlocker=diag.resumoBloqueio;
    }
   }
   actions.push({id:'presentation-regularize',label:'Registro administrativo extraordinário',enabled:!!eligible,reason:eligible?'':(firstBlocker||'Nenhuma apresentação elegível para registro administrativo extraordinário nesta atividade.')});
  }
  return {ok:true,data:{schemaVersion:'activity-actions-v1',activityId:id,revision:a.revision,title:a.title||id,validUntil:now+30000,actions,
   attendanceAuthorization:c?{collectionRevision:c.revision,status:authorization?.status||'NONE',reason:authorization?.reason||'',authorizedAt:authorization?.authorizedAt?M.ms(authorization.authorizedAt):null}:null,
   extraordinary:allowed('ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN')||allowed('ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE')?{
    eligible:eligibility.eligible,reason:eligibility.reason,canOpen:allowed('ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN')&&eligibility.eligible&&!active,
    windows:windows.map(({ref,value:w})=>({id:ref.id,revision:w.revision,status:w.status==='OPEN'&&M.ms(w.newDeadline)<=now?'EXPIRED':w.status,deadline:M.ms(w.newDeadline),reasonCode:w.reasonCode,reason:w.reason,...f4ExceptionalWindowAttribution_(get,w),personIds:(w.personRefs||[]).map(r=>r.id),canClose:w.status==='OPEN'&&allowed('ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE',[ref])})),
    recipients:eligibility.eligible?Object.values(c?.roster||{}).map(r=>get(M.path(r))).filter(f=>f?.activityRef?.id===id&&f.status==='ABSENT'&&f.applicableAtDate!==false&&f.countsAbsence!==false).map(f=>({id:f.personRef.id,label:get('memberIdentities/'+f.personRef.id)?.displayName||f.personRef.id})):[]}:null}};
 });
}

// Shared by the reader and the transactional command. No global cycle defaults.
function f4ExceptionalWindowEligibility_(get,a,c,now){
 // Historical provenance may contain a NOT_RECONSTRUCTED marker, not a typed
 // cycle reference. It is never operational eligibility or authority.
 if(['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode))return {eligible:false,reason:'Registro histórico somente leitura.'};
 const M=f4ActivitiesModel_(),cycle=a.cycleRef&&get(M.path(a.cycleRef)),day=M.day(now);
 const reason=['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)?'Registro histórico somente leitura.':!cycle||cycle.status!=='OPEN'||!cycle.civilStart||!cycle.civilEnd||day<cycle.civilStart||day>cycle.civilEnd?'O ciclo não está em andamento.':['CANCELLED','NOT_OCCURRED','ARCHIVED'].includes(a.status)?'A atividade não admite chamada disciplinar.':!a.typeSnapshot?.countsAbsence||!a.typeSnapshot?.allowsJustification?'A atividade não admite justificativas de falta.':!c?.lastFinalizedAt||c.state!=='CLOSED'?'A chamada precisa estar finalizada.':'';
 return {eligible:!reason,reason};
}

// Called only inside the authorized board readers; never guesses a missing author.
function f4ExceptionalWindowAttribution_(get,w){
 const M=f4ActivitiesModel_(),person=r=>r?.kind==='person'?get('memberIdentities/'+r.id)?.displayName||null:null;
 return {openedAt:w.openedAt?M.ms(w.openedAt):null,openedByLabel:person(w.openedBy),closedAt:w.closedAt?M.ms(w.closedAt):null,closedByLabel:person(w.closedBy)};
}
