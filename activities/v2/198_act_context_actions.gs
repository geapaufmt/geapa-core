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
  const presTargets=[];
  if(a.presentationSessionRef){const s=get(M.path(a.presentationSessionRef));for(const sl of s?.slots||[])if(sl?.unitRef)presTargets.push({kind:'unit',ref:sl.unitRef,s});}
  for(const ref of a.historicalPresentationRefs||[]){
   const pr=get(M.path(ref));if(!pr)continue;
   if(pr.continuity?.schemaVersion==='presentation-continuity-v1'&&pr.unitRef)presTargets.push({kind:'unit',ref:pr.unitRef});
   else if(pr.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity)presTargets.push({kind:'presentation',ref});
  }
  if(presTargets.length&&allowed('THEME_REGULARIZE_ADMIN',[presTargets[0].ref])){
   let eligible=false;
   for(const item of presTargets){
    if(eligible)break;
    if(item.kind==='unit'){
     const u=get(M.path(item.ref)),c=u&&get(M.path(u.cycleRef)),cfg=f4CycleEffectiveConfiguration_(c&&get(M.path(c.currentConfigRef)),get),aDoc=u?.assignmentRef&&get(M.path(u.assignmentRef)),s=item.s||(aDoc?.sessionRef&&get(M.path(aDoc.sessionRef))),t=u?.thematicRequestRef&&get(M.path(u.thematicRequestRef)),pr=u?.presentationRef&&get(M.path(u.presentationRef)),rz=pr?.realizationRef&&get(M.path(pr.realizationRef)),rq=pr?.materialRequirementRef&&get(M.path(pr.materialRequirementRef)),content=u?.documentaryTheme?f4ActivitiesDocumentaryTheme_(u,t,pr):t?.candidate||{},axis=content.principalAxisRef||t?.principalAxisRef,secondary=content.secondaryAxisRef||t?.secondaryAxisRef;
     const scheduled=aDoc&&['ACTIVE','CONFIRMED'].includes(aDoc.status),inTime=!scheduled||s&&(f4CycleParameters_().dateAvailable(cfg?.parameters,'thematicMinimumDays',M.day(now),s.civilDate)||f4ActivitiesPreagenda_().availableDeadline({get,now},s,'THEME',u));
     const themeMode=rz?.recognized&&rz.occurred?'REALIZED':aDoc?.status==='CONFIRMED'&&s?.civilDate>=M.day(now)?'SCHEDULED':null;
     if(!u||!themeMode||!(themeMode==='REALIZED'||!u.membershipExit))continue;
     const currentTitle=pr&&f4ActivitiesTitleIsCurrent_(pr,t,pr.finalConfirmationRef&&get(M.path(pr.finalConfirmationRef)))?pr.title:content.titleOrObject||'';
     const principalReq=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.principalAxisRequired!==false,secAllowed=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.secondaryAxisEnabled===true;
     const tema=(themeMode==='REALIZED'||!inTime)&&(!currentTitle||!content.summary||!axis&&principalReq||secAllowed&&(!secondary||secondary.kind==='NONE'));
     const upPol=rq?.uploadPolicyRef&&get(M.path(rq.uploadPolicyRef)),material=!!rq&&upPol?.active===true&&upPol?.approved===true&&upPol?.workspace?.enabled===true&&!rq.currentSubmissionRef&&!rq.currentRegularizationRef&&!rq.openCorrectionCount&&!(rq.receiptRefs||[]).length;
     const phPol=pr&&!pr.photo&&f4ActivitiesPhotoPolicy_(get,pr,u.cycleRef).policy,foto=!!phPol&&phPol.usage==='PRESENTATION_PHOTO'&&phPol.approved===true&&phPol.active===true&&phPol.allowBoardUpload===true&&phPol.workspace?.enabled===true;
     if(tema||material||foto)eligible=true;
    }else if(a.recordMode==='NEW_V2'&&a.status==='OCCURRED'&&a.realizationRef&&a.cycleRef?.kind==='cycle'){
     const rz=get(M.path(a.realizationRef)),pr=get(M.path(item.ref)),c=get(M.path(a.cycleRef)),cfg=f4CycleEffectiveConfiguration_(c&&get(M.path(c.currentConfigRef)),get);
     if(!rz?.recognized||!rz.occurred||!pr||!c||c.recordMode==='HISTORICAL_PARTIAL')continue;
     const ev=pr.provenanceHead&&get(M.path(pr.provenanceHead)),lit=ev?.literal||{},text=k=>typeof lit[k]==='string'?lit[k].trim():'';
     const currentTitle=pr.documentaryTheme?.titleOrObject||pr.title||text('TITULO_APRESENTACAO'),summary=pr.documentaryTheme?.summary||'',axis=pr.documentaryTheme?.principalAxisRef,secondary=pr.documentaryTheme?.secondaryAxisRef;
     const principalReq=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.principalAxisRequired!==false,secAllowed=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.secondaryAxisEnabled===true;
     const tema=!currentTitle||!summary||!axis&&!text('EIXO_TEMATICO_PRINCIPAL')&&principalReq||secAllowed&&!secondary&&!text('EIXO_TEMATICO_SECUNDARIO');
     const cfgReq=cfg?.parameters?.ordinaryMaterialRequirementRef&&get(M.path(cfg.parameters.ordinaryMaterialRequirementRef)),upPol=cfgReq?.uploadPolicyRef&&get(M.path(cfgReq.uploadPolicyRef));
     const material=!pr.materialRequirementRef&&!pr.documentaryMaterial&&!text('LINK_MATERIAL_APRESENTACAO')&&upPol?.approved===true&&upPol?.active===true&&upPol?.workspace?.enabled===true;
     const phPol=!pr.photo&&f4ActivitiesPhotoPolicy_(get,pr,a.cycleRef).policy,foto=!!phPol&&phPol.usage==='PRESENTATION_PHOTO'&&phPol.approved===true&&phPol.active===true&&phPol.allowBoardUpload===true&&phPol.workspace?.enabled===true;
     if(tema||material||foto)eligible=true;
    }
   }
   add('presentation-regularize','Registro administrativo extraordinário',null,eligible,'Nenhuma apresentação elegível com pendência documental nesta atividade.');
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
