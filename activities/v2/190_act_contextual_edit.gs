// Canonical contextual editability policy and before/after diff auditor for activities.
// All permission gates, lifecycle phase checks and 4-level controls live here in Core.
function f4ActivityEditPolicy_(){
 const M=f4ActivitiesModel_(),C=f4Core_(),N=M.need;
 const labels={
  tituloPublico:'Título público',descricaoPublica:'Descrição pública',descricaoInterna:'Descrição interna',
  local:'Local',formato:'Formato',responsavelInterno:'Responsável interno',responsavelEmail:'E-mail do responsável',
  publicoAlvo:'Público-alvo',observacoes:'Observações internas',
  horarioInicio:'Horário de início',horarioFim:'Horário de término',academicSemesterId:'Semestre letivo',
  modelContent:'Dados específicos do modelo',guestParticipants:'Participantes convidados',
  dataAtividade:'Data da atividade',idConfigModelo:'Modelo de atividade',cargaHoraria:'Carga horária (horas)',
  contaPresenca:'Contabiliza presença',contaFalta:'Contabiliza falta',permiteJustificativa:'Permite justificativa',
  idAtividade:'Identificador da atividade',cycleId:'Ciclo institucional',recordMode:'Regime do registro',
  realizationHistory:'Histórico de realização',conferenciaHistorica:'Conferência histórica preservada',
  chamadaFinalizada:'Fatos da chamada finalizada',documentosApresentacoes:'Documentos e recibos das apresentações',
  originRef:'Proveniência canônica'
 };
 const levels={
  1:['tituloPublico','descricaoPublica','descricaoInterna','local','formato','responsavelInterno','responsavelEmail','publicoAlvo','observacoes'],
  2:['horarioInicio','horarioFim','academicSemesterId','modelContent','guestParticipants'],
  3:['dataAtividade','idConfigModelo','cargaHoraria','contaPresenca','contaFalta','permiteJustificativa'],
  4:['idAtividade','cycleId','recordMode','realizationHistory','conferenciaHistorica','chamadaFinalizada','documentosApresentacoes','originRef']
 };
 function levelOf(field){for(const [k,list]of Object.entries(levels))if(list.includes(field))return Number(k);return 4;}
 function hasCollectionFacts(c){return !!(c&&(c.lastFinalizedAt||c.draftSavedAt||c.state!=='DRAFT'||c.preRosterFactCount>0));}
 function hasOccupiedSession(a,get){if(!a?.presentationSessionRef||!get)return false;const s=get(M.path(a.presentationSessionRef));return !!(s?.slots?.length);}
 function hasPresidentialAuthority(get,actorPersonId,clockFn,config=null){
  if(!get||!actorPersonId)return false;
  const now=typeof clockFn==='function'?clockFn():Date.now(),today=M.day(now);
  const head=get('memberAggregateHeads/'+actorPersonId);
  if(!head?.paths)return false;
  let activePres=false,activeVice=null;
  for(const path of head.paths){
   if(!path.startsWith('memberFunctions/'))continue;
   const f=get(path),role=f?.idCargo&&get('memberRoleCatalog/'+f.idCargo);
   if(!f||!role)continue;
   const start=f.startDate||'',end=f.endDateReal||f.endDatePlanned||'';
   if((start&&today<start)||(end&&today>end))continue;
   if(role.roleKey==='PRESIDENTE'&&f.scopeKey==='PRESIDENCIA')activePres=true;
   if(role.roleKey==='VICE_PRESIDENTE'&&f.scopeKey==='PRESIDENCIA')activeVice=f;
  }
  if(activePres)return true;
  if(!activeVice)return false;
  const sub=get('institutionalPresidentialSubstitutions/current');
  if(sub&&sub.active===true&&sub.personId===actorPersonId&&sub.functionId===activeVice.id&&Number.isSafeInteger(sub.startsAt)&&Number.isSafeInteger(sub.endsAt)&&sub.startsAt<=now&&now<sub.endsAt)return true;
  if(activeVice.idDiretoria&&config){
   const fns=f4Firestore_().connect(config).query({collection:'memberFunctions',filters:[{field:'idDiretoria',op:'EQUAL',value:activeVice.idDiretoria}],limit:20,order:[{field:'__name__',direction:'ASCENDING'}]});
   let boardHasPres=false;
   for(const row of fns){
    const bf=row.data,bRole=bf?.idCargo&&get('memberRoleCatalog/'+bf.idCargo);
    if(bRole?.roleKey!=='PRESIDENTE'||bf.scopeKey!=='PRESIDENCIA')continue;
    const bStart=bf.startDate||'',bEnd=bf.endDateReal||bf.endDatePlanned||'';
    if((!bStart||today>=bStart)&&!bf.endDateReal&&(!bEnd||today<=bEnd)){boardHasPres=true;break;}
   }
   if(!boardHasPres)return true;
   return false;
  }
  const board=activeVice.idDiretoria&&get('memberBoardHeads/'+activeVice.idDiretoria);
  if(board?.paths){
   let boardHasPres=false;
   for(const bp of board.paths){
    if(!bp.startsWith('memberFunctions/'))continue;
    const bf=get(bp),bRole=bf?.idCargo&&get('memberRoleCatalog/'+bf.idCargo);
    if(bRole?.roleKey!=='PRESIDENTE'||bf.scopeKey!=='PRESIDENCIA')continue;
    const bStart=bf.startDate||'',bEnd=bf.endDateReal||bf.endDatePlanned||'';
    if((!bStart||today>=bStart)&&!bf.endDateReal&&(!bEnd||today<=bEnd)){boardHasPres=true;break;}
   }
   if(!boardHasPres)return true;
  }
  return false;
 }
 function evaluate({a,c,get,ports,clock,board,actorPersonId,config=null}){
  const ref=a?M.ref('activity',a.id):null;
  const cycle=a?.cycleRef?.kind==='cycle'&&get?get(M.path(a.cycleRef)):null;
  const historical=['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a?.recordMode);
  const cancelled=['CANCELLED','ARCHIVED'].includes(a?.status);
  const cycleClosed=!cycle||cycle.recordMode==='HISTORICAL_PARTIAL'||cycle.status==='CLOSED';
  const realized=!!(a?.realizationRef||['OCCURRED','NOT_OCCURRED'].includes(a?.status));
  const fase=historical?'HISTORICAL_LOCKED':cancelled?'CANCELLED':cycleClosed?'CLOSED_CYCLE':realized?'POST_REALIZATION':'PRE_REALIZATION';
  const bloqueioGeral=fase==='HISTORICAL_LOCKED'?'Registro histórico somente leitura nesta tela.':fase==='CANCELLED'?'Atividades canceladas ou arquivadas não permitem edição operacional.':fase==='CLOSED_CYCLE'?'O ciclo institucional está encerrado e bloqueado para alterações.':'';
  const canSave=!!(a&&!historical&&!cancelled&&!cycleClosed&&(ports?ports.commandAccess('ACTIVITY_SAVE',[ref]):board));
  const canPropose=!!(a&&fase==='POST_REALIZATION'&&(ports?ports.commandAccess('ACTIVITY_SAVE',[ref]):board));
  const canDecideCap=!!(a&&fase==='POST_REALIZATION'&&(ports?ports.commandAccess('ACTIVITY_RECTIFICATION_DECIDE',[ref]):board));
  const canDecidePres=!actorPersonId||!get?canDecideCap:(canDecideCap&&hasPresidentialAuthority(get,actorPersonId,clock,config));
  const factsRecorded=hasCollectionFacts(c);
  const occupiedSession=hasOccupiedSession(a,get);
  const campos={};
  for(const list of Object.values(levels))for(const field of list){
   const lvl=levelOf(field);
   if(bloqueioGeral){
    campos[field]={campo:field,rotulo:labels[field]||field,nivel:lvl,modo:lvl===4?'PROTECTED_LEVEL4':'LOCKED',editavel:false,exigeJustificativa:false,exigeConfirmacao:false,requerAutorizacaoPresidencial:false,podePropor:false,motivoBloqueio:bloqueioGeral,impactos:[]};
    continue;
   }
   if(lvl===4){
    campos[field]={campo:field,rotulo:labels[field]||field,nivel:4,modo:'PROTECTED_LEVEL4',editavel:false,exigeJustificativa:false,exigeConfirmacao:false,requerAutorizacaoPresidencial:false,podePropor:false,motivoBloqueio:'Campo institucional protegido (Nível 4); imutável por edição ou retificação.',impactos:[]};
    continue;
   }
   if(fase==='PRE_REALIZATION'){
    if(['contaPresenca','contaFalta','permiteJustificativa'].includes(field)){
     campos[field]={campo:field,rotulo:labels[field]||field,nivel:3,modo:'DERIVED_FROM_MODEL',editavel:false,exigeJustificativa:false,exigeConfirmacao:false,requerAutorizacaoPresidencial:false,podePropor:false,motivoBloqueio:'Definido pelo modelo selecionado. Antes da realização, altere o campo Modelo de atividade.',impactos:[]};
    }else if(field==='idConfigModelo'){
     const blocked=factsRecorded||!!a.presentationSessionRef;
     campos[field]={campo:field,rotulo:labels[field]||field,nivel:3,modo:'DIRECT',editavel:canSave&&!blocked,exigeJustificativa:!!c,exigeConfirmacao:!!c,requerAutorizacaoPresidencial:false,podePropor:false,motivoBloqueio:blocked?(factsRecorded?'Já existem registros na chamada desta atividade.':'Atividade vinculada à agenda de apresentações não permite trocar de modelo.'):'',impactos:blocked?[]:['Atualiza carga horária, critérios de frequência e formulários aplicáveis à atividade.']};
    }else if(field==='cargaHoraria'){
     const blocked=factsRecorded;
     campos[field]={campo:field,rotulo:labels[field]||field,nivel:3,modo:'DIRECT',editavel:canSave&&!blocked,exigeJustificativa:!!c,exigeConfirmacao:!!c,requerAutorizacaoPresidencial:false,podePropor:false,motivoBloqueio:blocked?'A carga horária não pode ser alterada após início ou encerramento da chamada.':'',impactos:blocked?[]:['Atualiza a duração usada em certificados e registros de frequência da atividade.']};
    }else if(field==='dataAtividade'){
     const blocked=factsRecorded||occupiedSession;
     const needsConfirm=!!(c?.rosterCount>0||a.presentationSessionRef);
     campos[field]={campo:field,rotulo:labels[field]||field,nivel:3,modo:needsConfirm?'JUSTIFIED_DIRECT':'DIRECT',editavel:canSave&&!blocked,exigeJustificativa:needsConfirm,exigeConfirmacao:needsConfirm,requerAutorizacaoPresidencial:false,podePropor:false,motivoBloqueio:blocked?(occupiedSession?'Há apresentações vinculadas à sessão desta data. Reorganize os agendamentos primeiro.':'Já existem registros na chamada para esta data.'):'',impactos:needsConfirm?['Recalcula automaticamente as janelas operacionais de chamada e justificativa.']:[]};
    }else{
     const timeOrSem=['horarioInicio','horarioFim','academicSemesterId'].includes(field);
     const needsConfirm=timeOrSem&&!!(factsRecorded||c?.rosterCount>0||a.presentationSessionRef);
     campos[field]={campo:field,rotulo:labels[field]||field,nivel:lvl,modo:needsConfirm?'JUSTIFIED_DIRECT':'DIRECT',editavel:canSave,exigeJustificativa:needsConfirm,exigeConfirmacao:needsConfirm,requerAutorizacaoPresidencial:false,podePropor:false,motivoBloqueio:'',impactos:needsConfirm?['Atualiza a janela operacional de horário/período da atividade.']:[]};
    }
    continue;
   }
   // POST_REALIZATION
   if(lvl===1){
    campos[field]={campo:field,rotulo:labels[field]||field,nivel:1,modo:'DIRECT',editavel:canSave,exigeJustificativa:false,exigeConfirmacao:false,requerAutorizacaoPresidencial:false,podePropor:false,motivoBloqueio:'',impactos:[]};
   }else if(lvl===2){
    const imp=field==='guestParticipants'?['Atualiza a relação de participantes convidados sem alterar a lista de frequência dos membros.']:field==='academicSemesterId'?['Reclassifica o vínculo semestral informativo da atividade realizada.']:field==='modelContent'?['Atualiza dados descritivos do conteúdo sem reprocessar apresentações aprovadas.']:['Ajusta o horário registrado da atividade sem modificar fatos de presença ou realização já consolidados.'];
    campos[field]={campo:field,rotulo:labels[field]||field,nivel:2,modo:'JUSTIFIED_DIRECT',editavel:canSave,exigeJustificativa:true,exigeConfirmacao:true,requerAutorizacaoPresidencial:false,podePropor:false,motivoBloqueio:'',impactos:imp};
   }else{
    const imp=field==='dataAtividade'?['Altera a data civil oficial de uma atividade já realizada e recalcula metadados vinculados sem criar faltas retroativas.']:['Altera critérios estruturais ou carga horária após a realização (exige decisão formal da Presidência, vedada criação retroativa de faltas).'];
    campos[field]={campo:field,rotulo:labels[field]||field,nivel:3,modo:'PRESIDENTIAL_AUTHORIZATION',editavel:false,exigeJustificativa:true,exigeConfirmacao:true,requerAutorizacaoPresidencial:true,podePropor:canPropose,motivoBloqueio:'Alteração pós-realização de Nível 3 requer proposta formal e autorização da Presidência.',impactos:imp};
   }
  }
  const camposEditaveisLista=Object.values(campos).filter(v=>v.editavel).map(v=>v.campo);
  return {schemaVersion:'activity-edit-policy-v1',fase,realizada:realized,bloqueioGeral,podeEditar:camposEditaveisLista.length>0,camposEditaveisLista,podeProporRetificacaoNivel3:canPropose,podeDecidirRetificacaoNivel3:canDecidePres,campos};
 }
 function snapshotForDiff(a,type){
  if(!a)return {};
  const hour=t=>t?Utilities.formatDate(new Date(M.ms(t)),'America/Cuiaba','HH:mm'):'';
  const details=a.details||{},snap=a.typeSnapshot||{};
  return {
   tituloPublico:a.title||'',descricaoPublica:details.descricaoPublica||'',descricaoInterna:details.descricaoInterna||'',
   local:a.location||'',formato:a.format||details.formato||'',responsavelInterno:details.responsavelInterno||'',
   responsavelEmail:details.responsavelEmail||'',publicoAlvo:details.publicoAlvo||'',observacoes:details.observacoes||'',
   horarioInicio:hour(a.startsAt),horarioFim:hour(a.endsAt),academicSemesterId:a.academicSemesterId||null,
   modelContent:a.modelContent&&Object.keys(a.modelContent).length?a.modelContent:null,guestParticipants:a.guestParticipants||[],
   dataAtividade:a.civilDate||'',idConfigModelo:a.typeRef?.id||null,
   cargaHoraria:snap.durationMinutes!=null?snap.durationMinutes/60:(type?.durationMinutes!=null?type.durationMinutes/60:null),
   contaPresenca:snap.countsAttendance??null,contaFalta:snap.countsAbsence??null,permiteJustificativa:snap.allowsJustification??null
  };
 }
 function diffAndValidateSave({a,c,get,proposed,p,rectificationApplied=false}){
  if(!a)return {fase:'CREATION',maxLevel:1,changedFields:[],changes:[]};
  const policy=evaluate({a,c,get,board:true});
  N(!policy.bloqueioGeral,'INVALID_STATE_TRANSITION',policy.fase==='CANCELLED'?'ACTIVITY_CANCELLED':policy.fase==='CLOSED_CYCLE'?'CYCLE_CLOSED':'HISTORICAL_RECORD_READ_ONLY');
  const before=snapshotForDiff(a),after=proposed;
  const changes=[],changedFields=[];
  const same=(x,y)=>C.hash(f4Firestore_().encode(x??null))===C.hash(f4Firestore_().encode(y??null));
  for(const key of Object.keys(before)){
   if(same(before[key],after[key]))continue;
   const rule=policy.campos[key];
   changedFields.push(key);
   changes.push({campo:key,rotulo:labels[key]||key,nivel:rule.nivel,antes:before[key]??null,depois:after[key]??null});
   if(rectificationApplied===true){
    N(rule.nivel<=3,'AUTHORIZATION_DENIED','FIELD_PROTECTED_LEVEL4');
    continue;
   }
   N(rule.nivel<4,'AUTHORIZATION_DENIED','FIELD_PROTECTED_LEVEL4');
   if(rule.requerAutorizacaoPresidencial)N(false,'AUTHORIZATION_DENIED','LEVEL3_AUTHORIZATION_REQUIRED');
   const derivedFromNewModel=policy.fase==='PRE_REALIZATION'&&['contaPresenca','contaFalta','permiteJustificativa'].includes(key)&&after.idConfigModelo!==before.idConfigModelo;
   if(!derivedFromNewModel){
    N(rule.editavel,'INVALID_STATE_TRANSITION',rule.motivoBloqueio||'FIELD_NOT_EDITABLE');
    if(rule.exigeJustificativa){N(typeof p.editReason==='string'&&p.editReason.trim().length>0,'INCOMPLETE_REQUEST','REASON_REQUIRED');}
    if(rule.exigeConfirmacao){N(p.confirmed===true,'HUMAN_DECISION_REQUIRED','EDIT_CONFIRMATION_REQUIRED');}
   }
  }
  const maxLevel=changes.reduce((m,v)=>Math.max(m,v.nivel),1);
  return {fase:policy.fase,maxLevel,changedFields,changes};
 }
 return {levels,labels,levelOf,hasPresidentialAuthority,evaluate,snapshotForDiff,diffAndValidateSave};
}
