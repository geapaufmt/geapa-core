// Typed institutional procedures. No elections, generic effects or implicit grants.
// The governance executor owns admission, CAS, journals, receipts and audit.
function f4BoardProcedures_(){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),copy=v=>F.decode(F.encode(v)),hash=v=>C.hash(F.encode(v));
 const DAY=86400000,types={
  TEMPORARY_OFFICE:{label:'Criar cargo diretivo temporário',rule:'UNANIMITY',basis:'Art. 21',president:true},
  DIRECTOR_APPOINTMENT:{label:'Nomear diretor não eletivo',rule:'ADMINISTRATIVE',basis:'Art. 20, parágrafo único',president:true},
  ADVISOR_APPOINTMENT:{label:'Nomear assessor',rule:'ADMINISTRATIVE',basis:'Art. 22',president:false},
  ORDINARY_EXTENSION:{label:'Prorrogação ordinária',rule:'CONSENT',basis:'Arts. 23 e 24',president:true},
  EXTRAORDINARY_EXTENSION:{label:'Prorrogação extraordinária',rule:'ABSOLUTE_MAJORITY',basis:'Art. 25; exceção específica necessária',president:true},
  VOLUNTARY_EXIT:{label:'Desligamento voluntário da função',rule:'NOTICE',basis:'Art. 27, §1º',president:false},
  ADMINISTRATIVE_DISMISSAL:{label:'Dispensa administrativa de cargo de livre designação',rule:'ADMINISTRATIVE',basis:'Art. 27, III e §2º',president:true},
  DIRECTOR_WARNING:{label:'Advertência disciplinar de diretor',rule:'ABSOLUTE_MAJORITY',basis:'Art. 27, §§3º e 4º',president:true},
  DIRECTOR_SUSPENSION:{label:'Suspensão temporária de funções diretivas',rule:'ABSOLUTE_MAJORITY',basis:'Art. 27, §§3º e 4º',president:true},
  DIRECTOR_DISMISSAL:{label:'Destituição de diretor não eletivo',rule:'ABSOLUTE_MAJORITY',basis:'Art. 27, §§3º e 4º',president:true},
  ADVISOR_END:{label:'Encerramento não disciplinar de assessoria',rule:'ADMINISTRATIVE',basis:'Art. 22',president:false}
 };
 const recordTypes={...types,ADVISOR_UPDATE:{label:'Atualização de assessoria',rule:'ADMINISTRATIVE',basis:'Art. 22, §2º',president:false}};
 const caps={BP_ACCESS:'INSTITUTIONAL_BOARD_MANIFEST',BP_ACK:'INSTITUTIONAL_BOARD_MANIFEST',BP_NOTICE:'INSTITUTIONAL_BOARD_PROPOSE',BP_ENACT:'INSTITUTIONAL_BOARD_ENACT',BP_CREATE:'INSTITUTIONAL_BOARD_PROPOSE',BP_OPEN:'INSTITUTIONAL_BOARD_PROPOSE',BP_CANCEL:'INSTITUTIONAL_BOARD_PROPOSE',BP_VOTE:'INSTITUTIONAL_BOARD_MANIFEST',BP_CONSENT:'INSTITUTIONAL_BOARD_MANIFEST',BP_DEFEND:'INSTITUTIONAL_BOARD_MANIFEST',BP_CLOSE:'INSTITUTIONAL_BOARD_PROPOSE',BP_CLEARANCE:'INSTITUTIONAL_BOARD_PROPOSE',BP_ADVISOR_UPDATE:'INSTITUTIONAL_BOARD_ENACT',BP_REPLACE_PRECHECK:'INSTITUTIONAL_BOARD_ENACT'};
 const ADVISOR_END_REASONS=['VOLUNTARY_REQUEST','ASSIGNMENT_COMPLETED','TEAM_REORGANIZATION','RESPONSIBLE_DECISION','OTHER','RESPONSIBILITY_ENDED'];
 const DISMISSAL_REASON_LABELS={REORGANIZATION:'Reorganização da Diretoria',REPLACEMENT:'Substituição na condução da área',END_OF_NEED:'Encerramento da necessidade institucional',OTHER:'Outro motivo especificado'};
 const ADVISOR_ATTRIBUTIONS_BY_AREA={
  ADMINISTRACAO:[
   {id:'ADM_MINUTES_DRAFT',label:'Apoio à redação de minutas de atas',capability:'INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'},
   {id:'ADM_DOCUMENTS',label:'Organização de documentos institucionais',capability:null},
   {id:'ADM_NORMS',label:'Apoio à instrução de normas e versões',capability:null},
   {id:'ADM_RECORDS',label:'Apoio aos registros administrativos',capability:null},
   {id:'ADM_PROCESSES',label:'Acompanhamento de processos administrativos',capability:null},
   {id:'ADM_PORTAL_MAINT',label:'Apoio à manutenção operacional do Portal',capability:null}
  ],
  COMUNICACAO:[
   {id:'COM_PUBLIC_DRAFT',label:'Elaboração de rascunhos da área pública',capability:'PUBLIC_CONTENT_DRAFT_EDIT'},
   {id:'COM_SOCIAL_MEDIA',label:'Apoio à divulgação e identidade visual',capability:null},
   {id:'COM_NEWS_PREP',label:'Preparação de comunicados e notícias',capability:'COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED'}
  ],
  RECURSOS_HUMANOS:[
   {id:'RH_PREREG',label:'Apoio ao pré-cadastro e integração',capability:'MEMBERS_RH_PREREGISTRATION_PREP'},
   {id:'RH_SELECTION',label:'Apoio à organização de processos seletivos',capability:'MEMBERS_RH_SELECTION_SUPPORT'},
   {id:'RH_CALL',label:'Chamada ordinária de atividades designadas',capability:'ACTIVITY_ATTENDANCE_ORDINARY_CALL'}
  ],
  FINANCAS:[
   {id:'FIN_OPS_PREP',label:'Apoio operacional e preparação financeira',capability:'FINANCE_OPERATIONAL_PREP'},
   {id:'FIN_RECORDS',label:'Organização documental de comprovantes',capability:null}
  ],
  EXTENSAO:[
   {id:'EXT_LOGISTICS',label:'Apoio à agenda e logística de atividades',capability:'ACTIVITY_EXTENSAO_LOGISTICS'},
   {id:'EXT_REPORTS',label:'Apoio a registros de extensão',capability:null}
  ],
  PRESIDENCIA:[
   {id:'PRES_SUPPORT',label:'Assessoria compartilhada da Presidência',capability:'PRESIDENCY_ADVISORY_SUPPORT'},
   {id:'PRES_AGENDA',label:'Apoio a pautas e acompanhamento de demandas',capability:null}
  ]
 };
 const AREA_LABELS={ADMINISTRACAO:'Administrativa',COMUNICACAO:'de Comunicação',RECURSOS_HUMANOS:'de Recursos Humanos',FINANCAS:'Financeira',EXTENSAO:'de Extensão',PRESIDENCIA:'da Presidência'};
 const ADVISOR_ROLE_LABELS={ADMINISTRACAO:'Assessor Administrativo',COMUNICACAO:'Assessor de Comunicação',RECURSOS_HUMANOS:'Assessor de Recursos Humanos',FINANCAS:'Assessor Financeiro',EXTENSAO:'Assessor de Extensão',PRESIDENCIA:'Assessor da Presidência'};
 function advisorRoleLabel(scopeKey){return ADVISOR_ROLE_LABELS[scopeKey]||('Assessor '+(AREA_LABELS[scopeKey]||'de Área')).trim();}
 function advisorAttributionLabel(scopeKey,id){
  const list=ADVISOR_ATTRIBUTIONS_BY_AREA[scopeKey]||[];
  const hit=list.find(x=>x.id===id)||Object.values(ADVISOR_ATTRIBUTIONS_BY_AREA).flat().find(x=>x.id===id);
  return hit?hit.label:String(id||'').replaceAll('_',' ').toLowerCase();
 }
 function resolveAdvisorResponsibility(get,records,fn,boardId,now){
  const fnId=fn?.idVigencia||fn?.id||'';
  if(!fnId)return {status:'UNLINKED_HISTORICAL',reasonCode:'ADVISOR_APPOINTMENT_RECORD_MISSING',responsibleFunctionId:null,responsiblePersonId:null,responsibleFn:null,guidance:'Registro de assessoria sem identificador de função suficiente. A coincidência de área não autoriza gerenciamento automático.'};
  const rawFnDoc=get('memberFunctions/'+fnId)||fn;
  const enactedSources=(Array.isArray(records)?records:[]).filter(x=>x?.procedure?.type==='ADVISOR_APPOINTMENT'&&x.procedure.boardId===boardId&&x.procedure.enactment?.state==='ENACTED'&&x.procedure.enactment.functionId===fnId);
  const recordRespIds=[...new Set(enactedSources.map(x=>x.procedure?.target?.responsibleFunctionId).filter(Boolean))];
  const fnRespId=(typeof rawFnDoc?.responsibleFunctionId==='string'&&rawFnDoc.responsibleFunctionId)?rawFnDoc.responsibleFunctionId:null;
  const distinctRespIds=[...new Set([...recordRespIds,...(fnRespId?[fnRespId]:[])])];
  if(distinctRespIds.length>1){
   return {status:'AMBIGUOUS',reasonCode:'ADVISOR_RESPONSIBILITY_AMBIGUOUS',responsibleFunctionId:null,responsiblePersonId:null,responsibleFn:null,guidance:'Foram encontrados múltiplos atos ou vínculos de responsabilidade divergentes para esta assessoria. Regularize o vínculo institucional antes de alterar ou encerrar sem intervenção presidencial.'};
  }
  if(!distinctRespIds.length){
   return {status:'UNLINKED_HISTORICAL',reasonCode:'ADVISOR_APPOINTMENT_RECORD_MISSING',responsibleFunctionId:null,responsiblePersonId:null,responsibleFn:null,guidance:'Assessoria originada de registro histórico sem ato de nomeação vinculado ao responsável atual. A coincidência de área não autoriza gerenciamento automático; solicite regularização ou intervenção excepcional da Presidência.'};
  }
  const respFnId=distinctRespIds[0];
  const respFn=get('memberFunctions/'+respFnId);
  if(!respFn||respFn.idDiretoria!==boardId){
   return {status:'RESPONSIBLE_FUNCTION_MISSING',reasonCode:'RESPONSIBLE_FUNCTION_NOT_FOUND',responsibleFunctionId:respFnId,responsiblePersonId:null,responsibleFn:null,guidance:'A função do diretor responsável indicada na nomeação não foi encontrada na gestão atual. A responsabilidade não é transferida automaticamente ao sucessor.'};
  }
  const respRole=respFn.idCargo?get('memberRoleCatalog/'+respFn.idCargo):null;
  if(respRole?.roleKey!=='PRESIDENTE'&&rawFnDoc?.scopeKey&&respFn.scopeKey&&respFn.scopeKey!==rawFnDoc.scopeKey){
   return {status:'AMBIGUOUS',reasonCode:'RESPONSIBLE_AREA_MISMATCH',responsibleFunctionId:respFnId,responsiblePersonId:respFn.idPessoa||null,responsibleFn:respFn,guidance:'A área da função responsável diverge da área desta assessoria. Regularize o vínculo institucional ou utilize intervenção excepcional da Presidência.'};
  }
  const effEnd=respFn.endDateReal||respFn.endDatePlanned;
  if(respFn.cancelled===true||(typeof effEnd==='string'&&C.civilStart(C.nextDay(effEnd))<=now)){
   return {status:'RESPONSIBLE_ENDED',reasonCode:'RESPONSIBLE_FUNCTION_ENDED',responsibleFunctionId:respFnId,responsiblePersonId:respFn.idPessoa||null,responsibleFn:respFn,guidance:'A função do diretor responsável pela nomeação não está mais vigente. A responsabilidade não é transferida automaticamente ao sucessor; regularize via confirmação de assessoria ou intervenção excepcional da Presidência.'};
  }
  if(typeof respFn.startDate==='string'&&C.civilStart(respFn.startDate)>now){
   return {status:'RESPONSIBLE_NOT_YET_ACTIVE',reasonCode:'RESPONSIBLE_FUNCTION_FUTURE',responsibleFunctionId:respFnId,responsiblePersonId:respFn.idPessoa||null,responsibleFn:respFn,guidance:'A função do diretor responsável indicada ainda não entrou em vigência. Aguarde o início do exercício ou solicite intervenção excepcional da Presidência.'};
  }
  return {status:'LINKED_ACTIVE',reasonCode:null,responsibleFunctionId:respFnId,responsiblePersonId:respFn.idPessoa||null,responsibleFn:respFn,guidance:''};
 }
 const todayCivil=now=>new Date(now-4*3600000).toISOString().slice(0,10);
 const isNoReasonAction=action=>['BP_VOTE','BP_CONSENT','BP_ACCESS','BP_ACK','BP_DEFEND','BP_ENACT','BP_OPEN','BP_CLOSE','BP_CLEARANCE'].includes(action);
 const isNonVotingType=type=>!['TEMPORARY_OFFICE','EXTRAORDINARY_EXTENSION','DIRECTOR_WARNING','DIRECTOR_SUSPENSION','DIRECTOR_DISMISSAL'].includes(type);
 function defaultTexts(get,o,p){
  const identity=p.target?.personId?get('memberIdentities/'+p.target.personId):null;
  const pName=identity?.displayName||p.target?.personId||'';
  const board=get('memberGovernanceBoards/'+p.boardId);
  const bName=board?.name||p.boardId;
  const fn=p.target?.functionId?get('memberFunctions/'+p.target.functionId):null;
  const roleDoc=p.target?.roleId?get('memberRoleCatalog/'+p.target.roleId):(fn?get('memberRoleCatalog/'+fn.idCargo):null);
  const rName=roleDoc?.name||roleDoc?.roleKey||p.target?.roleName||'cargo';
  const respFn=p.target?.responsibleFunctionId?get('memberFunctions/'+p.target.responsibleFunctionId):null;
  const areaLabel=respFn?AREA_LABELS[respFn.scopeKey]||respFn.scopeKey:'';
  const map={
   ADVISOR_APPOINTMENT:{
    title:'Nomeação de assessor '+areaLabel+(pName?' · '+pName:''),
    object:'Designar '+pName+' para atuar como assessor '+areaLabel+' na gestão '+bName+', de '+p.target?.startDate+' até '+p.target?.endDate+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 22.'
   },
   ADVISOR_END:{
    title:'Encerramento de assessoria'+(pName?' · '+pName:''),
    object:'Encerrar a assessoria de '+pName+' na gestão '+bName+' em '+(p.target?.endDate||todayCivil(o.clock()))+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 22, §2º.'
   },
   DIRECTOR_APPOINTMENT:{
    title:'Nomeação de '+rName+(pName?' · '+pName:''),
    object:'Nomear '+pName+' para o cargo de '+rName+' na gestão '+bName+', de '+p.target?.startDate+' até '+p.target?.endDate+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), arts. 19, 20 e 23.'
   },
   ORDINARY_EXTENSION:{
    title:'Prorrogação ordinária · '+pName,
    object:'Prorrogar o exercício de '+pName+' no cargo '+rName+' até '+p.target?.endDate+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), arts. 23 e 24.'
   },
   EXTRAORDINARY_EXTENSION:{
    title:'Prorrogação extraordinária · '+pName,
    object:'Prorrogar extraordinariamente o exercício de '+pName+' no cargo '+rName+' até '+p.target?.endDate+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 25, §§1º a 7º.'
   },
   VOLUNTARY_EXIT:{
    title:'Renúncia voluntária · '+rName,
    object:'Comunicar a renúncia voluntária de '+pName+' ao cargo de '+rName+' na gestão '+bName+', com efeito em '+(p.target?.endDate||todayCivil(o.clock()))+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 27, II e §1º.'
   },
   ADMINISTRATIVE_DISMISSAL:{
    title:'Dispensa administrativa · '+rName,
    object:'Dispensar administrativamente '+pName+' do cargo de livre designação '+rName+' na gestão '+bName+' em '+(p.target?.endDate||todayCivil(o.clock()))+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 27, III e §2º.'
   },
   DIRECTOR_WARNING:{
    title:'Advertência disciplinar · '+pName,
    object:'Instaurar procedimento de advertência disciplinar referente a '+pName+' no cargo de '+rName+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 27, §§3º e 4º.'
   },
   DIRECTOR_SUSPENSION:{
    title:'Suspensão temporária · '+pName,
    object:'Instaurar procedimento de suspensão temporária de '+pName+' no cargo de '+rName+' de '+p.target?.suspensionStartDate+' até '+p.target?.suspensionEndDate+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 27, §§3º e 4º.'
   },
   DIRECTOR_DISMISSAL:{
    title:'Destituição de diretor · '+pName,
    object:'Instaurar procedimento de destituição de '+pName+' do cargo de '+rName+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 27, IV, §§3º e 4º.'
   },
   TEMPORARY_OFFICE:{
    title:'Criação de cargo temporário · '+(p.target?.roleName||''),
    object:'Instituir o cargo diretivo temporário "'+(p.target?.roleName||'')+'" na gestão '+bName+', vigente de '+p.target?.startDate+' até '+p.target?.endDate+'.',
    basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 21.'
   }
  };
  return map[p.type]||{title:types[p.type]?.label||'Procedimento institucional',object:'Ato institucional da gestão '+bName+'.',basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026).'};
 }
 const text=(v,min,max)=>typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);
 const person=auth=>auth.actor.actor.h.id;
 const directors=auth=>auth.actor.derived.currentDirectors;
 const isDisciplinary=type=>['DIRECTOR_WARNING','DIRECTOR_SUSPENSION','DIRECTOR_DISMISSAL'].includes(type);
 const excludesTargetFromVoting=type=>['EXTRAORDINARY_EXTENSION','DIRECTOR_WARNING','DIRECTOR_SUSPENSION','DIRECTOR_DISMISSAL'].includes(type);
 const president=(auth,board,get=null,now=null,config=null)=>directors(auth).some(f=>f.idDiretoria===board&&f.roleKey==='PRESIDENTE')||(!!get&&Number.isSafeInteger(now)&&typeof f4PresidentialAuthority_==='function'&&f4PresidentialAuthority_().resolve(get,person(auth),board,now,{config,allowQuery:!!config,requireBoard:true,requireReason:true}).authorized);
 const collective=p=>['UNANIMITY','ABSOLUTE_MAJORITY'].includes((recordTypes[p.type]?.rule)||p.rule);
 const isAdvisorType=type=>['ADVISOR_APPOINTMENT','ADVISOR_END'].includes(type);
 const eligibleState=(type,state)=>isAdvisorType(type)?['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(state):state==='MEMBRO_EFETIVO';
 const DYNAMIC_TYPES=['ADVISOR_APPOINTMENT','ADVISOR_END','DIRECTOR_APPOINTMENT','TEMPORARY_OFFICE','ORDINARY_EXTENSION','VOLUNTARY_EXIT','ADMINISTRATIVE_DISMISSAL','DIRECTOR_WARNING','DIRECTOR_SUSPENSION','DIRECTOR_DISMISSAL'];
 const generalPath=p=>/^member(Identities|Links|Events|Functions)\/[A-Za-z0-9_-]{1,48}$/.test(p);
 function dynamicTypes(c){
  const list=c?.boardProcedures?.dynamicTargetTypes;
  if(list===undefined)return [];
  N(Array.isArray(list)&&new Set(list).size===list.length&&list.every(t=>DYNAMIC_TYPES.includes(t)),'SCHEMA_INVALID');
  return list;
 }
 function loadGeneral(get,authority,id,lenient=false){
  const M=f4MemberModel_(true,authority),R=f4MemberRepository_(authority).planningHelpers(),raw=get('memberAggregateHeads/'+id);
  if(lenient&&(!raw||raw.id!==id||raw.kind!=='PERSON'||!C.rev(raw.revision)||raw.revision<=0||!Array.isArray(raw.paths)))return null;
  const h=R.head(raw,id,'PERSON'),d={};
  N(h.paths.every(p=>/^member(Identities|Identifiers|PrivateProfiles|Links|Events|Functions)\/[A-Za-z0-9_-]{1,48}$/.test(p)),'M11_HEAD_INVALID');
  for(const path of h.paths.filter(generalPath)){const v=get(path);if(!v&&lenient)return null;N(v&&v.idPessoa===id,'M1_SOURCE_MISSING');d[path]=v;}
  if(lenient&&!d['memberIdentities/'+id])return null;
  try{R.dependencies(d,get);}catch(e){if(lenient)return null;throw e;}
  return {h,d,M};
 }
 function openAdvisoryFunctions(get,loaded,boardId,now){
  const O=f4MemberOccupations_();
  return loaded.M.rows(loaded.d,'memberFunctions').filter(f=>f.idDiretoria===boardId&&O.active(f)&&f.endDateReal===null&&C.civilStart(C.nextDay(f.endDatePlanned))>now&&get('memberRoleCatalog/'+f.idCargo)?.group==='ASSESSORIA');
 }
 function targetAllowed(get,o,c,type,boardId,personId,auth){
  if(c?.boardProcedures?.targetPersonIds?.includes(personId))return true;
  if(auth?.technical||!dynamicTypes(c).includes(type))return false;
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=loadGeneral(get,authority,personId,true);
  if(!loaded)return false;
  const person=loaded.d['memberIdentities/'+personId];
  if(!person||person.technicalAccount)return false;
  const d=loaded.M.derive(loaded.d,personId,loaded.h.revision,o.clock());
  if(type==='ADVISOR_END')return d.currentFunctions.some(f=>f.idDiretoria===boardId&&f.group==='ASSESSORIA')||openAdvisoryFunctions(get,loaded,boardId,o.clock()).length>0;
  if(person.active!==true||d.state.blocked||!eligibleState(type,d.state.state))return false;
  if(['ORDINARY_EXTENSION','VOLUNTARY_EXIT','ADMINISTRATIVE_DISMISSAL','DIRECTOR_WARNING','DIRECTOR_SUSPENSION','DIRECTOR_DISMISSAL'].includes(type))return d.currentDirectors.some(f=>f.idDiretoria===boardId);
  return true;
 }
 function discoverMemberIds(config,includeIngressante,openAdvisorBoards=[]){
  const root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
  const docPrefix='projects/'+config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
  const db=F.connect(config),found=new Set();
  const states=includeIngressante?['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE']:['MEMBRO_EFETIVO'];
  for(const state of states){
   let cursor=null;
   for(let page=0;page<13;page++){
    const rows=db.query({collection:'memberCurrentStates',filters:[{field:'state',op:'EQUAL',value:state}],order:[{field:'__name__',direction:'ASCENDING'}],limit:20,...(cursor?{cursor:[cursor]}:{})});
    for(const r of rows){const pid=r.path.split('/')[1];if(C.id(pid))found.add(pid);}
    N(found.size<=250,'SCOPE_TOO_LARGE');
    if(rows.length<20)break;
    N(page<12,'SCOPE_TOO_LARGE');
    cursor=new F.DocumentReference(docPrefix+rows.at(-1).path);
   }
  }
  for(const boardId of openAdvisorBoards){
   let cursor=null;
   for(let page=0;page<13;page++){
    const rows=db.query({collection:'memberFunctions',filters:[{field:'idDiretoria',op:'EQUAL',value:boardId}],order:[{field:'__name__',direction:'ASCENDING'}],limit:20,...(cursor?{cursor:[cursor]}:{})});
    for(const r of rows){const d=r.data;if(d&&d.endDateReal===null&&d.cancelled!==true&&C.id(d.idPessoa))found.add(d.idPessoa);}
    N(found.size<=250,'SCOPE_TOO_LARGE');
    if(rows.length<20)break;
    N(page<12,'SCOPE_TOO_LARGE');
    cursor=new F.DocumentReference(docPrefix+rows.at(-1).path);
   }
  }
  return [...found].sort();
 }
 function enabled(c,action,board,type){N(c.boardProcedures?.enabled===true&&c.boardProcedures.actions?.includes(action)&&c.boardProcedures.boardIds?.includes(board)&&c.boardProcedures.types?.includes(type),'PILOT_DISABLED');}
 function scope(auth,board){N(directors(auth).some(f=>f.idDiretoria===board),'AUTHORIZATION_DENIED');}
 function composition(get,o,boardId){
  // Civil dates in the canonical graph are inclusive. Same-day midnight/expiry
  // semantics remain in Member derive; this is not a second eligibility model.
  const date=new Date(o.clock()-4*3600000).toISOString().slice(0,10);
  const raw=f4InstitutionalMinutes_().composition(get,o.config,boardId,date);
  return {boardId:raw.boardId,boardRevision:raw.boardRevision,people:raw.people.map(p=>({personId:p.personId,name:p.name,functions:p.functions.map(f=>{
   const v=get('memberFunctions/'+f.id);N(v&&v.idPessoa===p.personId&&v.idDiretoria===boardId,'COMPOSITION_MISMATCH');
   return {...f,linkId:v.idVinculo,startDate:v.startDate,endDate:v.endDateReal||v.endDatePlanned};
  }).sort((a,b)=>a.id.localeCompare(b.id)),criterion:'CURRENT_CANONICAL_DIRECTOR'})).sort((a,b)=>a.personId.localeCompare(b.personId))};
 }
 function target(get,o,type,boardId,value){
  const fields={TEMPORARY_OFFICE:['roleName','purpose','duties','startDate','endDate','advisoryAllowed'],DIRECTOR_APPOINTMENT:['personId','linkId','roleId','startDate','endDate'],ADVISOR_APPOINTMENT:['personId','linkId','responsibleFunctionId','purpose','duties','startDate','endDate'],ORDINARY_EXTENSION:['personId','functionId','endDate'],EXTRAORDINARY_EXTENSION:['personId','functionId','endDate'],VOLUNTARY_EXIT:['personId','functionId','endDate'],ADMINISTRATIVE_DISMISSAL:['personId','functionId','endDate','reason'],DIRECTOR_WARNING:['personId','functionId','grounds','defenseDeadline'],DIRECTOR_SUSPENSION:['personId','functionId','grounds','defenseDeadline','suspensionStartDate','suspensionEndDate'],DIRECTOR_DISMISSAL:['personId','functionId','grounds','defenseDeadline'],ADVISOR_END:['personId','functionId','endDate','reason']};
  const optionalFields={TEMPORARY_OFFICE:['personId','linkId','freeDismissalAllowed','enrollmentEvidenceRef'],DIRECTOR_APPOINTMENT:['enrollmentEvidenceRef'],ADVISOR_APPOINTMENT:['attributions'],ADMINISTRATIVE_DISMISSAL:['communicationRef','reasonCode'],VOLUNTARY_EXIT:['pendingDuties'],ADVISOR_END:['reasonNote']};
  const allowed=[...fields[type],...((optionalFields[type]||[]).filter(k=>Object.hasOwn(value||{},k)))];
  C.exact(value,allowed);
  const vacantTemporary=type==='TEMPORARY_OFFICE'&&!value.personId&&!value.linkId;
  const board=get('memberGovernanceBoards/'+boardId);
  N(board&&C.civilStart(board.startDate)<=o.clock()&&o.clock()<C.civilStart(C.nextDay(board.endDate)),'BOARD_NOT_CURRENT');
  if(vacantTemporary){
   C.exact(value,['roleName','purpose','duties','startDate','endDate','advisoryAllowed',...['freeDismissalAllowed'].filter(k=>Object.hasOwn(value,k))]);
   N(text(value.roleName,3,120)&&text(value.purpose,10,2000)&&text(value.duties,10,4000)&&typeof value.advisoryAllowed==='boolean'&&(!Object.hasOwn(value,'freeDismissalAllowed')||typeof value.freeDismissalAllowed==='boolean'),'COMMAND_PAYLOAD_INVALID');
   const M=f4MemberModel_(true);M.interval(value.startDate,value.endDate);
   N(C.civilStart(value.startDate)>=C.civilStart(board.startDate)&&value.endDate<=board.endDate,'TERM_OUTSIDE_BOARD');
   return {personId:null,personRevision:null,functionRevision:null,boardRevision:board.revision,vacantRoleOnly:true};
  }
  N(C.id(value.personId),'COMMAND_PAYLOAD_INVALID');
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS')),loaded=f4MemberAuthz_().load(get,value.personId,authority),d=loaded.M.derive(loaded.d,value.personId,loaded.h.revision,o.clock());
  const fn=value.functionId?loaded.d['memberFunctions/'+value.functionId]:null;
  if(value.functionId){N(fn&&fn.idPessoa===value.personId&&fn.idDiretoria===boardId,'RESOURCE_NOT_FOUND');const role=get('memberRoleCatalog/'+fn.idCargo);N(role,'RESOURCE_NOT_FOUND');const occupiedIds=f4MemberOccupations_().members(loaded.M.rows(loaded.d,'memberFunctions'),fn).filter(f4MemberOccupations_().active).map(f=>f.id);
   if(type==='ADVISOR_END')N(!loaded.d['memberIdentities/'+value.personId]?.technicalAccount&&role.group==='ASSESSORIA'&&(d.currentFunctions.some(f=>occupiedIds.includes(f.idVigencia))||openAdvisoryFunctions(get,loaded,boardId,o.clock()).some(f=>occupiedIds.includes(f.id))),'TARGET_FUNCTION_INVALID');
   else N(d.currentDirectors.some(f=>occupiedIds.includes(f.idVigencia)),'TARGET_FUNCTION_INVALID');
   if(isDisciplinary(type)||type==='ADMINISTRATIVE_DISMISSAL'||type.endsWith('EXTENSION'))N(!['PRESIDENTE','VICE_PRESIDENTE'].includes(role.roleKey),'ELECTIVE_ROLE_PROTECTED');
  }
  if(value.linkId){const link=loaded.d['memberLinks/'+value.linkId];N(link&&link.idPessoa===value.personId&&!d.state.blocked&&eligibleState(type,d.state.state)&&link.type===d.state.state,'MEMBER_NOT_ELIGIBLE');N(C.civilStart(link.startDate)<=o.clock()&&(!link.endDate||o.clock()<C.civilStart(C.nextDay(link.endDate))),'MEMBER_NOT_ELIGIBLE');}
  if(value.roleId){const role=get('memberRoleCatalog/'+value.roleId);N(role?.active&&role.group==='DIRETORIA'&&!['PRESIDENTE','VICE_PRESIDENTE'].includes(role.roleKey),'ELECTIVE_ROLE_PROTECTED');if(role.schemaVersion==='m1-memberRoleCatalog-v2'){N(role.boardId===boardId&&value.startDate>=role.startDate&&value.endDate<=role.endDate,'TERM_OUTSIDE_BOARD');}}
  if(value.startDate){loaded.M.interval(value.startDate,value.endDate);N(C.civilStart(value.startDate)>=C.civilStart(board.startDate)&&value.endDate<=board.endDate,'TERM_OUTSIDE_BOARD');}
  if(value.endDate){C.civilStart(value.endDate);N(value.endDate<=board.endDate,'TERM_OUTSIDE_BOARD');}
  if(type.includes('EXTENSION'))N(value.endDate>f4MemberOccupations_().end(f4MemberOccupations_().members(loaded.M.rows(loaded.d,'memberFunctions'),fn).filter(f4MemberOccupations_().active).at(-1)),'EXTENSION_INVALID');
  if(type==='VOLUNTARY_EXIT')N(C.civilStart(C.nextDay(value.endDate))>o.clock()&&value.endDate>=fn.startDate&&value.endDate<=board.endDate&&(!Object.hasOwn(value,'pendingDuties')||text(value.pendingDuties,0,4000)),'TERM_OUTSIDE_BOARD');
  if(type==='TEMPORARY_OFFICE')N(text(value.roleName,3,120)&&text(value.purpose,10,2000)&&text(value.duties,10,4000)&&typeof value.advisoryAllowed==='boolean'&&(!Object.hasOwn(value,'freeDismissalAllowed')||typeof value.freeDismissalAllowed==='boolean')&&(!Object.hasOwn(value,'enrollmentEvidenceRef')||value.enrollmentEvidenceRef===null||C.id(value.enrollmentEvidenceRef)),'COMMAND_PAYLOAD_INVALID');
  if(type==='DIRECTOR_APPOINTMENT')N(!Object.hasOwn(value,'enrollmentEvidenceRef')||value.enrollmentEvidenceRef===null||C.id(value.enrollmentEvidenceRef),'COMMAND_PAYLOAD_INVALID');
  // Decisões 03 & 05: PRESIDENTE may designate shared Presidency advisory (supports Pres & VP without transferring presidential power).
  // VICE_PRESIDENTE cannot independently receive an advisory appointment; temporary offices require advisoryAllowed=true.
  if(type==='ADVISOR_APPOINTMENT'){
   N(text(value.purpose,10,2000)&&text(value.duties,10,4000),'COMMAND_PAYLOAD_INVALID');
   if(Object.hasOwn(value,'attributions'))N(Array.isArray(value.attributions)&&value.attributions.length<=20&&new Set(value.attributions).size===value.attributions.length&&value.attributions.every(x=>C.id(x)),'COMMAND_PAYLOAD_INVALID');
   const responsible=get('memberFunctions/'+value.responsibleFunctionId);const respRole=responsible&&get('memberRoleCatalog/'+responsible.idCargo);
   N(responsible&&respRole&&respRole.roleKey!=='VICE_PRESIDENTE'&&(respRole.schemaVersion!=='m1-memberRoleCatalog-v2'||respRole.advisoryAllowed===true)&&composition(get,o,boardId).people.some(p=>p.functions.some(f=>f.id===responsible.id))&&value.endDate<=(responsible.endDateReal||responsible.endDatePlanned),'RESPONSIBLE_DIRECTOR_INVALID');
   const link=loaded.d['memberLinks/'+value.linkId];
   if(link?.endDate)N(value.endDate<=link.endDate,'TERM_OUTSIDE_BOARD');
  }
  if(type==='ADMINISTRATIVE_DISMISSAL')N((!Object.hasOwn(value,'reasonCode')||Object.hasOwn(DISMISSAL_REASON_LABELS,value.reasonCode))&&text(value.reason,10,2000)&&(!Object.hasOwn(value,'communicationRef')||text(value.communicationRef,1,200))&&C.civilStart(C.nextDay(value.endDate))>o.clock()&&value.endDate>=fn.startDate&&value.endDate<=board.endDate,'TERM_OUTSIDE_BOARD');
  if(isDisciplinary(type))N(text(value.grounds,20,4000)&&Number.isSafeInteger(value.defenseDeadline)&&value.defenseDeadline>0,'DEFENSE_PERIOD_REQUIRED');
  if(type==='DIRECTOR_SUSPENSION'){loaded.M.interval(value.suspensionStartDate,value.suspensionEndDate);N(value.suspensionStartDate>=fn.startDate&&value.suspensionEndDate<=board.endDate,'DISCIPLINARY_MEASURE_INVALID');}
  if(type==='ADVISOR_END')N(ADVISOR_END_REASONS.includes(value.reason)&&(!Object.hasOwn(value,'reasonNote')||text(value.reasonNote,0,1500))&&(value.reason!=='OTHER'||text(value.reasonNote||'',5,1500)),'COMMAND_PAYLOAD_INVALID');
  return {personId:value.personId,personRevision:loaded.h.revision,functionRevision:fn?.revision||null,boardRevision:board.revision};
 }
 // Process availability, authenticated access, receipt and defense are distinct facts.
 function noticeReady(p,now){
  if(p.defense?.personId===p.target.personId&&p.defense.contentHash===p.contentHash)return true;
  const n=p.notice;
  return !!(n?.receivedAt&&n.contentHash===p.contentHash&&n.recipientPersonId===p.target.personId&&n.defenseUntil>=n.receivedAt+7*DAY&&now>=n.defenseUntil&&(n.acknowledgment||n.externalEvidence));
 }
 function validateDocuments(get,o,v,auth,refs){
  N(Array.isArray(refs)&&refs.length>0&&refs.length<=10,'DOCUMENT_FILE_SCOPE_INVALID');
  for(const ref of refs){C.exact(ref,['recordId','revision','sha256']);const r=v.records.find(r=>r.id===ref.recordId);N(r&&r.revision===ref.revision&&r.attachments?.some(f=>f.sha256===ref.sha256)&&f4InstitutionalDocumentManagement_().readable(get,o,r,auth),'DOCUMENT_FILE_SCOPE_INVALID');}
 }
 function content(p){return {type:p.type,title:p.title,object:p.object,basis:p.basis,reason:p.reason,boardId:p.boardId,target:p.target,documents:p.documents,contentVersion:p.contentVersion,...(Object.hasOwn(p,'exception')?{exception:p.exception}:{}),...(Object.hasOwn(p,'workflow')?{workflow:p.workflow}:{})};}
 // New proposals seal the opening instruction. Existing proposals never acquire
 // this behavior merely because the reader or deployment changed.
 function occupationEnd(get,personId,functionId){
  // An authorized historical document may retain a former function reference.
  // Do not present that detached reference as current institutional tenure.
  const head=get('memberAggregateHeads/'+personId);if(!head?.paths?.includes('memberFunctions/'+functionId))return null;
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS')),loaded=f4MemberAuthz_().load(get,personId,authority),fn=loaded.d['memberFunctions/'+functionId];
  N(fn&&fn.idPessoa===personId,'TARGET_FUNCTION_INVALID');const O=f4MemberOccupations_(),segments=O.members(loaded.M.rows(loaded.d,'memberFunctions'),fn).filter(O.active);return segments.length?O.end(segments.at(-1)):O.end(fn);
 }
 function votingDeadline(get,o,p){
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS')),loaded=f4MemberAuthz_().load(get,p.target.personId,authority),fn=loaded.d['memberFunctions/'+p.target.functionId];
  N(fn&&fn.idPessoa===p.target.personId,'TARGET_FUNCTION_INVALID');
  const O=f4MemberOccupations_(),segments=O.members(loaded.M.rows(loaded.d,'memberFunctions'),fn).filter(O.active),end=segments.length&&O.end(segments.at(-1));
  N(end&&Number.isSafeInteger(p.days)&&o.clock()+p.days*DAY<C.civilStart(C.nextDay(end)),'DECISION_AFTER_FUNCTION_END');
  return o.clock()+p.days*DAY;
 }
 function simplified(get,o,input,c){
  C.exact(input,['flowVersion','type','target','individualGrounds','days','documents']);N(input.flowVersion===2&&input.type==='EXTRAORDINARY_EXTENSION','COMMAND_PAYLOAD_INVALID');
  const fn=get('memberFunctions/'+input.target?.functionId);N(fn&&fn.idPessoa===input.target.personId,'TARGET_FUNCTION_INVALID');
  target(get,o,input.type,fn.idDiretoria,input.target);
  const p={type:input.type,boardId:fn.idDiretoria,rule:types[input.type].rule},b=f4MemberBoardEffects_().basis(get,c,p,o.clock());
  N(['member-board-effect-basis-v3','member-board-effect-basis-v4'].includes(b.basis.schemaVersion)&&b.basis.individualException?.mode==='EXPRESS_SEALED_DELIBERATION','ART33_SPECIFIC_EXCEPTION_REQUIRED');
  const q=b.basis.procedureRequirements[p.type],minute=get('institutionalGovernanceDrafts/current').records.find(r=>r.id===q.conventionalMinuteId),identity=get('memberIdentities/'+fn.idPessoa),role=get('memberRoleCatalog/'+fn.idCargo);
  N(text(identity?.displayName,1,180)&&role,'RESOURCE_NOT_FOUND');
  const isV4=b.basis.schemaVersion==='member-board-effect-basis-v4'&&b.basis.normativeRegime==='REGIMENTO_2026_11_26';
  const exception={kind:'INDIVIDUAL_TENURE_EXCEPTION',articles:isV4?['ART_25']:['ART_33_PAR_5','ART_47'],individualGrounds:input.individualGrounds};f4BoardExtraordinary_().declaration(exception,isV4?{regime:'REGIMENTO_2026_11_26'}:{});
  const basisText=isV4?('Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 25, §§1º a 7º; '+(minute.minutes.number||minute.title)+'. Exceção individual fundamentada.'):('Arts. 33, §5º, e 47 do Regimento; '+(minute.minutes.number||minute.title)+'. Exceção individual fundamentada.');
  const value={type:p.type,boardId:p.boardId,title:'Prorrogação extraordinária · '+identity.displayName,object:'Prorrogar o exercício de '+identity.displayName+' no cargo '+(role.name||role.roleKey)+' até '+input.target.endDate+'.',basis:basisText,target:copy(input.target),documents:copy(input.documents),days:input.days,exception,workflow:{version:2,opening:'ON_CONSENT',days:input.days,basisRef:b.ref,basisHash:b.contentHash,minuteId:minute.id,minuteHash:q.conventionalMinuteHash}};
  votingDeadline(get,o,value);return value;
 }
 function originalProposal(get,o,p){
  N(p.workflow?.version===2&&p.workflow.opening==='ON_CONSENT'&&p.workflow.days===p.days&&C.op(p.creationOperationId),'RECONCILIATION_REQUIRED');
  const id=p.creationOperationId,a=get('institutionalGovernanceAudit/'+id),q=get('institutionalGovernanceReceipts/'+id),owner=get('commandExecutorOwners/'+id);
  N(a?.action==='BP_CREATE'&&a.actorPersonId===p.proposer&&a.after?.procedure?.contentHash===p.contentHash&&hash(content(a.after.procedure))===p.contentHash&&q?.state==='COMPLETED'&&q.projectId===o.config.projectId&&q.executor===f4CommandExecutorId_()&&q.operationId===id&&q.ownerUid===a.ownerUid&&q.digest===a.digest&&owner?.ownerUid===q.ownerUid&&owner.executor===q.executor&&owner.digest===q.digest,'RECONCILIATION_REQUIRED');
  return {audit:a,receipt:q};
 }
 function openOnConsent(get,o,p,c){
  const openingTime=o.clock();o={...o,clock:()=>openingTime};
  const prior=originalProposal(get,o,p);N(c.actorUids.includes(prior.receipt.ownerUid),'AUTHORIZATION_DENIED');
  const actor=f4MemberAuthz_().identify(get,prior.receipt.ownerUid,o.clock()),auth=f4InstitutionalRolePolicies_(get,actor,o.clock(),c.policyIds,caps.BP_OPEN,'institutionalGovernanceDrafts/current');
  N(auth.mask.includes('procedures')&&person(auth)===p.proposer&&president(auth,p.boardId,get,o.clock(),o.config),'PRESIDENT_REQUIRED');enabled(c,'BP_OPEN',p.boardId,p.type);
  N(targetAllowed(get,o,c,p.type,p.boardId,p.target.personId,auth)&&(c.boardProcedures.votingDaysByType?.[p.type]||[7]).includes(p.days),'SCOPE_INVALID');
  const b=f4MemberBoardEffects_().basis(get,c,p,o.clock()),w=p.workflow,q=b.basis.procedureRequirements?.[p.type];
  N(b.ref===w.basisRef&&b.contentHash===w.basisHash&&q?.conventionalMinuteId===w.minuteId&&q.conventionalMinuteHash===w.minuteHash,'CONTENT_VERSION_CONFLICT');
  const comp=composition(get,o,p.boardId);
  const excludedPersonIds=excludesTargetFromVoting(p.type)?comp.people.filter(x=>x.personId===p.target.personId).map(x=>x.personId):[];
  p.targetSnapshot=target(get,o,p.type,p.boardId,p.target);p.deadline=votingDeadline(get,o,p);p.electorate={...comp,quorumCount:comp.people.length,excludedPersonIds};p.openedAt=o.clock();p.openingOperationId=o.operationId;p.openingMode='CONSENT_AUTOMATIC';p.allowEarlyClose=c.boardProcedures.earlyCloseTypes?.includes(p.type)===true;p.state='OPEN';p.absenceOfDefenseIsAdmission=false;
 }
 function outcome(p,now){
  if(p.state!=='OPEN')return p.state;
  const people=p.electorate.people||[];
  const quorumCount=Number.isInteger(p.electorate.quorumCount)?p.electorate.quorumCount:people.length;
  const excluded=Array.isArray(p.electorate.excludedPersonIds)?p.electorate.excludedPersonIds:[];
  const voters=people.filter(x=>!excluded.includes(x.personId));
  // Never count votes from excluded interested directors, even if injected directly.
  const validVotes=(p.votes||[]).filter(v=>voters.some(x=>x.personId===v.personId));
  const yes=validVotes.filter(v=>v.choice==='YES').length,no=validVotes.filter(v=>v.choice==='NO').length,abstain=validVotes.filter(v=>v.choice==='ABSTAIN').length;
  if(now<p.deadline&&!(p.allowEarlyClose&&validVotes.length===voters.length))return 'OPEN';
  const required=p.rule==='UNANIMITY'?quorumCount:Math.floor(quorumCount/2)+1;
  if(yes>=required)return 'APPROVED';
  if((p.rule==='UNANIMITY'&&(no||abstain))||yes+(voters.length-validVotes.length)<required)return 'REJECTED';
  return 'INSUFFICIENT_MANIFESTATIONS';
 }
 function electorateBase(e){
  if(!e||typeof e!=='object')return e;
  const out={};
  for(const k of Object.keys(e))if(k!=='quorumCount'&&k!=='excludedPersonIds')out[k]=e[k];
  return out;
 }
 function effective(p,current,now){if(p.state==='OPEN'&&hash(electorateBase(p.electorate))!==hash(current))return 'SUSPENDED_COMPOSITION';return outcome(p,now);}
 function readiness(p){
  if(p.enactment?.state==='ENACTED')return copy(p.enactment);const blocks=[];if(!['APPROVED','RECORDED'].includes(p.state))blocks.push('PROCEDURE_NOT_APPROVED');
  if(collective(p))blocks.push('ELECTRONIC_PROCEDURE_NORMATIVE_ENABLEMENT_REQUIRED');
  if(p.type==='EXTRAORDINARY_EXTENSION')blocks.push('ART33_SPECIFIC_EXCEPTION_REQUIRED');
  if(p.type==='TEMPORARY_OFFICE')blocks.push('COMMUNICATION_TO_EFFECTIVE_MEMBERS_REQUIRED');
  if(['TEMPORARY_OFFICE','DIRECTOR_APPOINTMENT','ORDINARY_EXTENSION','EXTRAORDINARY_EXTENSION'].includes(p.type))blocks.push('CANONICAL_TENURE_REVALIDATION_REQUIRED');
  blocks.push('CANONICAL_EFFECT_PREVIEW_REQUIRED');
  return {state:'NOT_ENACTED',blocks};
 }
 function reason(input){
  if(input.action==='BP_VOTE'&&input.reason==='')return 'Manifestação individual autenticada sobre o conteúdo confirmado.';
  if(input.action==='BP_CONSENT'&&input.reason==='')return input.accepted?'Aceite pessoal autenticado da proposta confirmada.':'Recusa pessoal autenticada da proposta confirmada.';
  if(isNoReasonAction(input.action)&&input.reason===''){
   const labels={BP_ACCESS:'Registro de acesso autenticado ao conteúdo.',BP_ACK:'Confirmação expressa de ciência.',BP_DEFEND:'Manifestação de defesa do interessado.',BP_ENACT:'Efetivação canônica do procedimento.',BP_OPEN:'Abertura formal de deliberação.',BP_CLOSE:'Encerramento formal da apuração.',BP_CLEARANCE:'Registro administrativo de pendências.'};
   return labels[input.action]||'Registro autenticado.';
  }
  if(input.action==='BP_CREATE'&&input.reason==='')return 'Registro administrativo de '+(types[input.proposal?.type]?.label||'procedimento')+'.';
  if(input.action==='BP_ADVISOR_UPDATE'&&input.reason==='')return 'Atualização administrativa de assessoria.';
  return input.reason;
 }
 function transition(get,o,input,v,auth,c){
  const now=o.clock(),actor=person(auth);
  const allowBlankReason=isNoReasonAction(input.action)||input.action==='BP_CREATE'||input.action==='BP_ADVISOR_UPDATE';
  N(caps[input.action]&&v.revision===input.expectedRevision&&(allowBlankReason&&input.reason===''||text(input.reason,10,1500)),'REVISION_CONFLICT');
  const old=input.id?v.records.find(r=>r.id===input.id):null;
  if(input.action==='BP_ADVISOR_UPDATE'){
   C.exact(input,['action','id','expectedRevision','expectedRecordRevision','reason','update']);
   N(input.id===''&&input.expectedRecordRevision===0,'REVISION_CONFLICT');
   const u=input.update;
   C.exact(u,['boardId','personId','functionId',...['attributions','purpose','duties','endDate'].filter(k=>Object.hasOwn(u||{},k))]);
   N(C.id(u.boardId)&&C.id(u.personId)&&C.id(u.functionId),'COMMAND_PAYLOAD_INVALID');
   scope(auth,u.boardId);enabled(c,'BP_CREATE',u.boardId,'ADVISOR_APPOINTMENT');
   const fn=get('memberFunctions/'+u.functionId),role=fn&&get('memberRoleCatalog/'+fn.idCargo);
   const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
   const loaded=f4MemberAuthz_().load(get,u.personId,authority);
   const derived=loaded.M.derive(loaded.d,u.personId,loaded.h.revision,now);
   const isCurrentAdvisor=derived.currentFunctions.some(f=>f.idVigencia===u.functionId&&f.idDiretoria===u.boardId&&f.group==='ASSESSORIA');
   N(fn&&fn.idPessoa===u.personId&&fn.idDiretoria===u.boardId&&role?.group==='ASSESSORIA'&&fn.endDateReal===null&&isCurrentAdvisor,'TARGET_FUNCTION_INVALID');
   const source=v.records.find(x=>x.procedure?.type==='ADVISOR_APPOINTMENT'&&x.procedure.enactment?.state==='ENACTED'&&x.procedure.enactment.functionId===u.functionId);
   const prevUpdates=v.records.filter(x=>x.procedure?.type==='ADVISOR_UPDATE'&&x.procedure.target?.functionId===u.functionId&&x.procedure.enactment?.state==='ENACTED').sort((a,b)=>(b.procedure.enactment?.at||b.procedure.createdAt||0)-(a.procedure.enactment?.at||a.procedure.createdAt||0)||(b.revision||0)-(a.revision||0)||String(b.id||'').localeCompare(String(a.id||'')));
   const latestAfter=prevUpdates[0]?.procedure?.after;
   const resp=resolveAdvisorResponsibility(get,v.records,fn,u.boardId,now);
   const respFn=resp.responsibleFn;
   const isPres=president(auth,u.boardId,get,now,o.config);
   const isOwnResponsible=resp.status==='LINKED_ACTIVE'&&resp.responsiblePersonId===actor&&directors(auth).some(f=>f.idDiretoria===u.boardId&&f.idVigencia===resp.responsibleFunctionId);
   if(!isPres&&!isOwnResponsible)N(false,resp.status==='LINKED_ACTIVE'?'AUTHORIZATION_DENIED':'ADVISOR_RESPONSIBILITY_UNRESOLVED');
   if(isPres&&!isOwnResponsible)N(text(input.reason,10,1500),'COMMAND_PAYLOAD_INVALID');
   const board=get('memberGovernanceBoards/'+u.boardId);
   const link=get('memberLinks/'+fn.idVinculo);
   const maxEnd=[respFn?(respFn.endDateReal||respFn.endDatePlanned):board.endDate,board.endDate,link?.endDate||board.endDate].filter(Boolean).sort()[0];
   const newEndDate=Object.hasOwn(u,'endDate')?u.endDate:fn.endDatePlanned;
   N(typeof newEndDate==='string'&&newEndDate>=fn.startDate&&newEndDate<=maxEnd,'TERM_OUTSIDE_BOARD');
   if(Object.hasOwn(u,'attributions'))N(Array.isArray(u.attributions)&&u.attributions.length<=20&&new Set(u.attributions).size===u.attributions.length&&u.attributions.every(C.id),'COMMAND_PAYLOAD_INVALID');
   if(Object.hasOwn(u,'purpose'))N(text(u.purpose,10,2000),'COMMAND_PAYLOAD_INVALID');
   if(Object.hasOwn(u,'duties'))N(text(u.duties,10,4000),'COMMAND_PAYLOAD_INVALID');
   const before={endDate:fn.endDatePlanned,attributions:Array.isArray(latestAfter?.attributions)?latestAfter.attributions:(source?.procedure?.target?.attributions||[]),purpose:typeof latestAfter?.purpose==='string'?latestAfter.purpose:(source?.procedure?.target?.purpose||''),duties:typeof latestAfter?.duties==='string'?latestAfter.duties:(source?.procedure?.target?.duties||'')};
   const after={endDate:newEndDate,attributions:Object.hasOwn(u,'attributions')?u.attributions:before.attributions,purpose:Object.hasOwn(u,'purpose')?u.purpose:before.purpose,duties:Object.hasOwn(u,'duties')?u.duties:before.duties};
   const affectedGrants=collectAdvisorDependentGrants(get,u.personId,u.functionId,after,now,before);
   const procedure={schemaVersion:'board-procedure-v1',type:'ADVISOR_UPDATE',title:'Atualização de assessoria · '+(get('memberIdentities/'+u.personId)?.displayName||u.personId),object:'Atualização de vigência/atribuições da assessoria '+u.functionId+' na gestão '+u.boardId+'.',basis:'Regimento Interno do GEAPA (vigente desde 26/11/2026), art. 22, §2º.',reason:input.reason||'',boardId:u.boardId,target:{personId:u.personId,functionId:u.functionId,endDate:after.endDate,attributions:after.attributions,purpose:after.purpose,duties:after.duties},before,after,documents:[],days:null,proposer:actor,createdAt:now,state:'RECORDED',contentVersion:1,targetSnapshot:{personId:u.personId,functionRevision:fn.revision,boardRevision:board.revision},electorate:null,rule:'ADMINISTRATIVE',openedAt:null,deadline:null,closedAt:null,votes:[],consent:null,defense:null,clearance:null,allowEarlyClose:false,affectedGrants:affectedGrants.map(g=>({id:g.id,capabilities:g.capabilities,action:g.updateAction})),enactment:{state:'ENACTED',at:now,actorPersonId:actor,operationId:o.operationId||null,functionId:u.functionId},...(isPres&&!isOwnResponsible?{presidentialIntervention:{actorPersonId:actor,responsiblePersonId:respFn?.idPessoa||null,reason:input.reason,at:now}}:{})};
   procedure.contentHash=hash(content(procedure));
   return {old:null,advisorUpdate:{boardId:u.boardId,personId:u.personId,functionId:u.functionId,endDateChanged:after.endDate!==before.endDate,endDate:after.endDate,affectedGrants},next:{kind:'BOARD_PROCEDURE',title:procedure.title,meetingDate:null,body:procedure.object,documentaryState:'RECORDED',publication:'CLOSED',formalApproval:null,effectiveFrom:null,sourceRecordId:null,references:[],createdAt:now,procedure}};
  }
  if(input.action==='BP_CREATE'){
   C.exact(input,['action','id','expectedRevision','expectedRecordRevision','reason','proposal']);N(input.id===''&&input.expectedRecordRevision===0,'REVISION_CONFLICT');const compact=input.proposal?.flowVersion===2;
   let p=compact?simplified(get,o,input.proposal,c):copy(input.proposal);
   if(!compact){
    const optKeys=['title','object','basis','days','exception'].filter(k=>Object.hasOwn(p||{},k));
    C.exact(p,['type','boardId','target','documents',...optKeys]);
    N(Object.hasOwn(types,p.type),'COMMAND_PAYLOAD_INVALID');
    if(p.type==='VOLUNTARY_EXIT'&&(!p.target?.endDate))p.target={...p.target,endDate:todayCivil(now)};
    if(p.type==='ADMINISTRATIVE_DISMISSAL'&&p.target?.reasonCode&&!p.target.reason){
     p.target={...p.target,reason:DISMISSAL_REASON_LABELS[p.target.reasonCode]||p.target.reasonCode};
    }
    if(p.type==='ADVISOR_APPOINTMENT'&&(!p.target?.purpose||!p.target?.duties)){
     const respFn=get('memberFunctions/'+p.target?.responsibleFunctionId);
     const areaLabel=respFn?AREA_LABELS[respFn.scopeKey]||respFn.scopeKey:'da área';
     const cat=respFn?ADVISOR_ATTRIBUTIONS_BY_AREA[respFn.scopeKey]||[]:[];
     const attrLabels=(p.target?.attributions||[]).map(id=>cat.find(x=>x.id===id)?.label||id);
     p.target={...p.target,purpose:p.target.purpose||('Apoiar as atividades operacionais e organizacionais da Diretoria '+areaLabel+'.'),duties:p.target.duties||(attrLabels.length?attrLabels.join('; '):'Atribuições operacionais de apoio à área, conforme orientação do responsável.')};
    }
    const defs=defaultTexts(get,o,p);
    if(!Object.hasOwn(p,'title')||p.title==='')p.title=defs.title;
    if(!Object.hasOwn(p,'object')||p.object==='')p.object=defs.object;
    if(!Object.hasOwn(p,'basis')||p.basis==='')p.basis=defs.basis;
    if(isNonVotingType(p.type)){
     p.days=null;
    }else{
     N(Number.isSafeInteger(p.days)&&p.days>=1&&p.days<=30,'COMMAND_PAYLOAD_INVALID');
    }
   }
   N(Object.hasOwn(types,p.type)&&text(p.title,5,240)&&text(p.object,10,4000)&&text(p.basis,5,1500)&&(isNonVotingType(p.type)?p.days===null:(Number.isSafeInteger(p.days)&&p.days>=1&&p.days<=30)),'COMMAND_PAYLOAD_INVALID');
   if(Object.hasOwn(p,'exception')){N(p.type==='EXTRAORDINARY_EXTENSION','COMMAND_PAYLOAD_INVALID');f4BoardExtraordinary_().declaration(p.exception);}
   scope(auth,p.boardId);enabled(c,input.action,p.boardId,p.type);
   const vacantTemporary=p.type==='TEMPORARY_OFFICE'&&!p.target?.personId;
   N(vacantTemporary||targetAllowed(get,o,c,p.type,p.boardId,p.target.personId,auth),'SCOPE_INVALID');
   if(types[p.type].president)N(president(auth,p.boardId,get,now,o.config),'PRESIDENT_REQUIRED');
   if(!isNonVotingType(p.type)){
    const allowedDays=c.boardProcedures.votingDaysByType?.[p.type]||[7];N(Array.isArray(allowedDays)&&allowedDays.length>0&&allowedDays.every(n=>Number.isSafeInteger(n)&&n>=1&&n<=30)&&allowedDays.includes(p.days),'COMMAND_PAYLOAD_INVALID');
   }
   if(p.type==='ADVISOR_APPOINTMENT'){
    const respFn=get('memberFunctions/'+p.target.responsibleFunctionId);
    const respRole=respFn&&get('memberRoleCatalog/'+respFn.idCargo);
    const isPres=president(auth,p.boardId,get,now,o.config);
    if(respRole?.roleKey==='PRESIDENTE')N(isPres,'PRESIDENT_REQUIRED');
    else {
     N(isPres||respFn?.idPessoa===actor,'AUTHORIZATION_DENIED');
     if(respFn&&respFn.idPessoa!==actor&&isPres)N(text(input.reason,10,1500),'COMMAND_PAYLOAD_INVALID');
    }
   }
   if(p.type==='ADVISOR_END'){
    const advFn=get('memberFunctions/'+p.target.functionId);
    const resp=resolveAdvisorResponsibility(get,v.records,advFn||{id:p.target.functionId},p.boardId,now);
    const isPres=president(auth,p.boardId,get,now,o.config);
    const isOwnResponsible=resp.status==='LINKED_ACTIVE'&&resp.responsiblePersonId===actor&&directors(auth).some(f=>f.idDiretoria===p.boardId&&f.idVigencia===resp.responsibleFunctionId);
    if(isPres&&!isOwnResponsible)N(text(input.reason,10,1500),'COMMAND_PAYLOAD_INVALID');
    else if(!isPres&&!isOwnResponsible)N(false,resp.status==='LINKED_ACTIVE'?'AUTHORIZATION_DENIED':'ADVISOR_RESPONSIBILITY_UNRESOLVED');
   }
   if(p.type==='VOLUNTARY_EXIT')N(p.target.personId===actor,'SELF_REQUIRED');
   if(isDisciplinary(p.type))N(p.target.defenseDeadline>=now+7*DAY,'DEFENSE_PERIOD_REQUIRED');
   const targetSnapshot=target(get,o,p.type,p.boardId,p.target);N(Array.isArray(p.documents)&&p.documents.length<=10,'COMMAND_PAYLOAD_INVALID');
   if(p.type==='ORDINARY_EXTENSION'||p.type==='EXTRAORDINARY_EXTENSION'){
    const extFn=get('memberFunctions/'+p.target.functionId);
    if(extFn){
     const cls=classifyExtension(get,o,c,extFn,p.target.endDate);
     if(cls.modality==='BLOCKED')N(false,cls.code||'TENURE_LIMIT_EXCEEDED');
     if(p.type==='ORDINARY_EXTENSION'&&cls.modality==='EXTRAORDINARY_EXTENSION')N(false,'EXTRAORDINARY_EXTENSION_REQUIRED');
     if(p.type==='EXTRAORDINARY_EXTENSION'&&cls.modality==='ORDINARY_EXTENSION')N(false,'ORDINARY_EXTENSION_SUFFICIENT');
    }
   }
   for(const ref of p.documents){C.exact(ref,['recordId','revision','sha256']);const r=v.records.find(r=>r.id===ref.recordId);N(r&&r.revision===ref.revision&&r.attachments?.some(f=>f.sha256===ref.sha256)&&f4InstitutionalDocumentManagement_().readable(get,o,r,auth),'DOCUMENT_FILE_SCOPE_INVALID');}
   const state=isDisciplinary(p.type)?'DEFENSE_PENDING':['ORDINARY_EXTENSION','EXTRAORDINARY_EXTENSION'].includes(p.type)?'CONSENT_PENDING':collective({type:p.type})?'DRAFT':'RECORDED';
   const procedure={...copy(p),schemaVersion:'board-procedure-v1',reason:input.reason||'',proposer:actor,createdAt:now,state,contentVersion:1,targetSnapshot,electorate:null,rule:types[p.type].rule,openedAt:null,deadline:null,closedAt:null,votes:[],consent:null,defense:null,clearance:p.type==='VOLUNTARY_EXIT'&&p.target.pendingDuties?{at:now,personId:actor,pendingDuties:p.target.pendingDuties,meaning:'DUTIES_RECORD_NOT_RESIGNATION_VETO'}:null,allowEarlyClose:false,enactment:{state:'NOT_ENACTED'}};
   if(p.type==='ADVISOR_APPOINTMENT'){
    const respFn=get('memberFunctions/'+p.target.responsibleFunctionId);
    const respRole=respFn&&get('memberRoleCatalog/'+respFn.idCargo);
    if(respRole?.roleKey==='PRESIDENTE'){
     procedure.advisoryMetadata={sharedPresidencyAdvisory:true,supportsRoles:['PRESIDENTE','VICE_PRESIDENTE'],transfersPresidentialAuthority:false};
    }else if(respFn&&respFn.idPessoa!==actor&&president(auth,p.boardId,get,now,o.config)){
     procedure.presidentialIntervention={actorPersonId:actor,responsiblePersonId:respFn.idPessoa,reason:input.reason,at:now};
    }
   }else if(p.type==='ADVISOR_END'){
    const advFn=get('memberFunctions/'+p.target.functionId);
    if(advFn&&advFn.idPessoa!==actor&&president(auth,p.boardId,get,now,o.config)){
     const resp=resolveAdvisorResponsibility(get,v.records,advFn,p.boardId,now);
     const isOwnResp=resp.status==='LINKED_ACTIVE'&&resp.responsiblePersonId===actor&&directors(auth).some(f=>f.idDiretoria===p.boardId&&f.idVigencia===resp.responsibleFunctionId);
     if(!isOwnResp)procedure.presidentialIntervention={actorPersonId:actor,responsiblePersonId:resp.responsiblePersonId||null,reason:input.reason,at:now};
    }
   }
   if(compact)procedure.creationOperationId=o.operationId||null;
   procedure.contentHash=hash(content(procedure));
   if(isDisciplinary(p.type))procedure.notice={availableAt:now,recipientPersonId:p.target.personId,contentHash:procedure.contentHash,access:null,acknowledgment:null,externalEvidence:null,receivedAt:null,defenseUntil:p.target.defenseDeadline};
   return {old:null,next:{kind:'BOARD_PROCEDURE',title:p.title,meetingDate:null,body:p.object,documentaryState:state,publication:'CLOSED',formalApproval:null,effectiveFrom:null,sourceRecordId:null,references:[],createdAt:now,procedure}};
  }
  N(old?.kind==='BOARD_PROCEDURE'&&old.revision===input.expectedRecordRevision,'REVISION_CONFLICT');const next=copy(old),p=next.procedure;scope(auth,p.boardId);enabled(c,input.action,p.boardId,p.type);
  const base=['action','id','expectedRevision','expectedRecordRevision','reason'];
  C.exact(input,[...base,...(input.action==='BP_VOTE'?['choice','contentHash',...(['justification'].filter(k=>Object.hasOwn(input,k)))]:input.action==='BP_CONSENT'?['accepted','contentHash',...(['justification'].filter(k=>Object.hasOwn(input,k)))]:input.action==='BP_DEFEND'?['statement','contentHash']:input.action==='BP_CLEARANCE'?['pendingDuties']:input.action==='BP_ACCESS'||input.action==='BP_ACK'?['contentHash']:input.action==='BP_NOTICE'?['contentHash','receivedAt','documents']:[])]);
  N(p.enactment?.state!=='ENACTED','PROCEDURE_IMMUTABLE');
  if(input.action==='BP_ENACT'){
   const effect=f4MemberBoardEffects_().resolve(get,o,old,auth,c);
   p.enactment={documentaryAuthorization:effect.documentaryAuthorization,state:'ENACTED',at:now,actorPersonId:actor,operationId:o.operationId,functionId:effect.functionId,evidence:effect.evidence,tenure:effect.summary,responsibleFunctionId:effect.responsibleFunctionId,...(effect.roleId?{roleId:effect.roleId}:{}),...(effect.vacantRoleOnly?{vacantRoleOnly:true}:{}),...(effect.enrollmentEvidenceRef?{enrollmentEvidenceRef:effect.enrollmentEvidenceRef}:{})};
  }else if(input.action==='BP_CANCEL'){N(actor===p.proposer||president(auth,p.boardId,get,now,o.config),'AUTHORIZATION_DENIED');N(!['APPROVED','REJECTED','INSUFFICIENT_MANIFESTATIONS','CANCELLED'].includes(outcome(p,now)),'PROCEDURE_IMMUTABLE');p.state='CANCELLED';p.cancelled={at:now,personId:actor,reason:input.reason};}
  else if(input.action==='BP_CONSENT'){N(p.state==='CONSENT_PENDING'&&p.target.personId===actor,'SELF_REQUIRED');N(input.contentHash===p.contentHash&&typeof input.accepted==='boolean','CONTENT_VERSION_CONFLICT');N(!Object.hasOwn(input,'justification')||text(input.justification,0,1500),'COMMAND_PAYLOAD_INVALID');p.consent={personId:actor,at:now,accepted:input.accepted,contentHash:p.contentHash,operationId:o.operationId,...(input.justification?{justification:input.justification}:{})};p.state=input.accepted?(collective(p)?'DRAFT':'RECORDED'):'REJECTED';if(input.accepted&&p.workflow)openOnConsent(get,o,p,c);}
  else if(['BP_ACCESS','BP_ACK','BP_NOTICE'].includes(input.action)){
   N(isDisciplinary(p.type)&&p.state==='DEFENSE_PENDING','PROCEDURE_STATE_INVALID');N(input.contentHash===p.contentHash,'CONTENT_VERSION_CONFLICT');
   p.notice=p.notice||{availableAt:p.createdAt,recipientPersonId:p.target.personId,contentHash:p.contentHash,access:null,acknowledgment:null,externalEvidence:null,receivedAt:null,defenseUntil:p.target.defenseDeadline};
   const n=p.notice;N(n.contentHash===p.contentHash&&n.recipientPersonId===p.target.personId,'CONTENT_VERSION_CONFLICT');
   if(input.action==='BP_ACCESS'){N(actor===p.target.personId,'SELF_REQUIRED');N(!n.access,'DUPLICATE_MANIFESTATION');n.access={personId:actor,at:now,operationId:o.operationId,meaning:'AUTHENTICATED_ACCESS_NOT_RECEIPT_OR_AGREEMENT'};}
   else if(input.action==='BP_ACK'){N(actor===p.target.personId,'SELF_REQUIRED');N(!n.acknowledgment,'DUPLICATE_MANIFESTATION');n.acknowledgment={personId:actor,at:now,operationId:o.operationId,meaning:'RECEIPT_NOT_AGREEMENT'};n.receivedAt=n.receivedAt||now;n.defenseUntil=Math.max(n.defenseUntil,now+7*DAY);}
   else{N(president(auth,p.boardId,get,now,o.config),'PRESIDENT_REQUIRED');N(!n.externalEvidence,'DUPLICATE_MANIFESTATION');N(Number.isSafeInteger(input.receivedAt)&&input.receivedAt>=p.createdAt&&input.receivedAt<=now,'NOTICE_EVIDENCE_INVALID');validateDocuments(get,o,v,auth,input.documents);n.externalEvidence={recordedBy:actor,recordedAt:now,receivedAt:input.receivedAt,documents:copy(input.documents),operationId:o.operationId,verification:'PENDING_INSTITUTIONAL_BASIS'};n.receivedAt=n.receivedAt||input.receivedAt;n.defenseUntil=Math.max(n.defenseUntil,input.receivedAt+7*DAY);}
  }
  else if(input.action==='BP_DEFEND'){N(p.state==='DEFENSE_PENDING'&&p.target.personId===actor&&now<(p.notice?.defenseUntil||p.target.defenseDeadline),'SELF_REQUIRED');N(!p.defense&&input.contentHash===p.contentHash&&text(input.statement,1,8000),'DEFENSE_INVALID');p.defense={personId:actor,at:now,statement:input.statement,contentHash:p.contentHash,operationId:o.operationId};}
  else if(input.action==='BP_CLEARANCE'){N(p.type==='VOLUNTARY_EXIT'&&president(auth,p.boardId,get,now,o.config),'PRESIDENT_REQUIRED');N(p.state==='RECORDED'&&text(input.pendingDuties,0,4000),'COMMAND_PAYLOAD_INVALID');p.clearance={at:now,personId:actor,pendingDuties:input.pendingDuties,meaning:'DUTIES_RECORD_NOT_RESIGNATION_VETO'};}
  else if(input.action==='BP_OPEN'){
   // A date passing is not proof the affected person had a real opportunity
   // to respond. Until documented delivery is supported, only their actual
   // authenticated response can complete this stage.
   N(president(auth,p.boardId,get,now,o.config)&&collective(p),'PRESIDENT_REQUIRED');N(p.state==='DRAFT'||p.state==='DEFENSE_PENDING'&&noticeReady(p,now),'DEFENSE_OR_CONSENT_PENDING');
   if(isDisciplinary(p.type)&&!p.defense)f4MemberBoardEffects_().defenseBasis(get,c,p,now);
   const comp=composition(get,o,p.boardId);
   const excludedPersonIds=excludesTargetFromVoting(p.type)?comp.people.filter(x=>x.personId===p.target.personId).map(x=>x.personId):[];
   p.targetSnapshot=target(get,o,p.type,p.boardId,p.target);p.electorate={...comp,quorumCount:comp.people.length,excludedPersonIds};p.openedAt=now;p.openingOperationId=o.operationId;p.deadline=now+p.days*DAY;p.allowEarlyClose=c.boardProcedures.earlyCloseTypes?.includes(p.type)===true;p.state='OPEN';p.absenceOfDefenseIsAdmission=false;
  }else if(input.action==='BP_VOTE'){
   N(p.state==='OPEN'&&now<p.deadline,'VOTING_CLOSED');N(effective(p,composition(get,o,p.boardId),now)!=='SUSPENDED_COMPOSITION','COMPOSITION_CHANGED');N(p.electorate.people.some(x=>x.personId===actor),'NOT_ELECTOR');N(!(p.electorate.excludedPersonIds||[]).includes(actor),'INTERESTED_DIRECTOR_CANNOT_VOTE');N(!p.votes.some(x=>x.personId===actor),'DUPLICATE_MANIFESTATION');N(['YES','NO','ABSTAIN'].includes(input.choice)&&input.contentHash===p.contentHash,'CONTENT_VERSION_CONFLICT');
   N(!Object.hasOwn(input,'justification')||text(input.justification,0,1500),'COMMAND_PAYLOAD_INVALID');
   p.votes.push({personId:actor,choice:input.choice,at:now,contentVersion:p.contentVersion,contentHash:p.contentHash,operationId:o.operationId,confirmationKind:'INTERNAL_ELECTRONIC_NOT_ICP_BRASIL',...(input.justification?{justification:input.justification}:{})});
  }else if(input.action==='BP_CLOSE'){
   N(p.state==='OPEN','PROCEDURE_STATE_INVALID');const state=effective(p,composition(get,o,p.boardId),now);N(state!=='OPEN','VOTING_STILL_OPEN');p.state=state;p.closedAt=now;p.closedBy=actor;
  }else N(false,'COMMAND_TYPE_INVALID');
  p.enactment=readiness(p);next.documentaryState=p.state;return {old,next};
 }
 function view(get,o,r,auth,c){
  const p=copy(r.procedure),actor=person(auth);scope(auth,p.boardId);
  if(p.state==='OPEN')p.state=effective(p,composition(get,o,p.boardId),o.clock());
  const possible=[];if(president(auth,p.boardId,get,o.clock(),o.config)&&collective(p)&&(p.state==='DRAFT'||p.state==='DEFENSE_PENDING'&&noticeReady(p,o.clock())))possible.push('BP_OPEN');
  const excludedIds=Array.isArray(p.electorate?.excludedPersonIds)?p.electorate.excludedPersonIds:[];
  if(p.state==='OPEN'&&p.electorate.people.some(x=>x.personId===actor)&&!excludedIds.includes(actor)&&!p.votes.some(x=>x.personId===actor))possible.push('BP_VOTE');
  if(p.target.personId===actor&&p.state==='CONSENT_PENDING')possible.push('BP_CONSENT');
  if(p.target.personId===actor&&p.state==='DEFENSE_PENDING'&&!p.defense&&o.clock()<(p.notice?.defenseUntil||p.target.defenseDeadline))possible.push('BP_DEFEND');
  if(isDisciplinary(p.type)&&p.state==='DEFENSE_PENDING'){
   if(p.target.personId===actor){if(!p.notice?.access)possible.push('BP_ACCESS');if(!p.notice?.acknowledgment)possible.push('BP_ACK');}
   if(president(auth,p.boardId,get,o.clock(),o.config)&&!p.notice?.externalEvidence)possible.push('BP_NOTICE');
  }
  if(r.procedure.state==='OPEN'&&p.state!=='OPEN')possible.push('BP_CLOSE');
  if(p.type==='VOLUNTARY_EXIT'&&p.state==='RECORDED'&&president(auth,p.boardId,get,o.clock(),o.config))possible.push('BP_CLEARANCE');
  if((actor===p.proposer||president(auth,p.boardId,get,o.clock(),o.config))&&!['APPROVED','REJECTED','INSUFFICIENT_MANIFESTATIONS','CANCELLED'].includes(p.state))possible.push('BP_CANCEL');
  if(['RECORDED','APPROVED'].includes(p.state)&&p.enactment?.state!=='ENACTED'&&c?.boardProcedures?.actions?.includes('BP_ENACT'))possible.push('BP_ENACT');
  const actions=possible.filter(action=>{if(p.enactment?.state==='ENACTED')return false;try{enabled(c,action,p.boardId,p.type);if(action==='BP_OPEN'&&isDisciplinary(p.type)&&!p.defense)f4MemberBoardEffects_().defenseBasis(get,c,p,o.clock());f4InstitutionalGovernance_().control(get,o.config,o.identity,o.clock(),true,true,caps[action]);return true;}catch(e){if(['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED','PILOT_DISABLED','DEFENSE_PROCESS_BASIS_REQUIRED','NOTICE_EVIDENCE_UNVERIFIED','M13_ACT_INVALID','ELECTRONIC_PROCEDURE_NORMATIVE_ENABLEMENT_REQUIRED','ELECTRONIC_FORMALIZATION_REQUIRED','MEETING_REQUIRED'].includes(e.code))return false;throw e;}});
  let enactment=readiness(p);if(actions.includes('BP_ENACT')){try{const effect=f4MemberBoardEffects_().resolve(get,o,r,auth,c);enactment={state:'READY_FOR_ENACTMENT',blocks:[],tenure:effect.summary};}catch(e){actions.splice(actions.indexOf('BP_ENACT'),1);enactment={state:'NOT_ENACTED',blocks:[e.code||'RECONCILIATION_REQUIRED']};}}
  const auto=get('institutionalBoardAutomationControl/current');
  if(p.type==='EXTRAORDINARY_EXTENSION'&&['DRAFT','CONSENT_PENDING','OPEN','APPROVED'].includes(p.state)&&f4BoardExtraordinary_().candidate(auto,r)&&p.enactment?.state!=='ENACTED'&&auto?.enabled===true&&auto.projectId===o.config.projectId&&auto.startsAt<=o.clock()&&o.clock()<auto.expiresAt&&auto.boardIds?.includes(p.boardId)){
   for(const a of ['BP_ENACT','BP_CLOSE']){const i=actions.indexOf(a);if(i>=0)actions.splice(i,1);}
   const inspection=f4BoardExtraordinary_().inspect(r.procedure,get('memberFunctions/'+p.target.functionId),o.clock(),get);
   enactment={state:'AUTOMATIC_VALIDATION_PENDING',blocks:inspection.blocks};
  }
  const fn=p.target.functionId&&get('memberFunctions/'+p.target.functionId),role=fn&&get('memberRoleCatalog/'+fn.idCargo),people=p.electorate?.people||[],quorumCount=Number.isInteger(p.electorate?.quorumCount)?p.electorate.quorumCount:people.length,votersCount=people.filter(x=>!excludedIds.includes(x.personId)).length,required=quorumCount?(p.rule==='UNANIMITY'?quorumCount:Math.floor(quorumCount/2)+1):null;
  let regularEnrollment=null;
  if(['DIRECTOR_APPOINTMENT','TEMPORARY_OFFICE'].includes(p.type)&&p.target?.personId&&!p.target.functionId&&p.enactment?.state!=='ENACTED'){
   try{
    const E=f4MemberBoardEffects_(),basisDoc=E.basis(get,c,{boardId:p.boardId,type:p.type,rule:types[p.type].rule},o.clock()).basis;
    if(basisDoc.schemaVersion==='member-board-effect-basis-v4'&&basisDoc.normativeRegime==='REGIMENTO_2026_11_26'){
     const ev=E.evaluateRegularEnrollment(get,o.config,p.target.personId,basisDoc,o.clock(),{explicitRef:p.target.enrollmentEvidenceRef||null});
     regularEnrollment={required:true,status:ev.status,courseEligible:ev.courseEligible,validUntil:ev.validUntil,guidance:ev.guidance};
    }
   }catch(e){if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED','PILOT_DISABLED','M13_ACT_INVALID','ELECTRONIC_PROCEDURE_NORMATIVE_ENABLEMENT_REQUIRED','ELECTRONIC_FORMALIZATION_REQUIRED','MEETING_REQUIRED'].includes(e.code))throw e;}
  }
  const legacyRegimeNotice=p.type==='EXTRAORDINARY_EXTENSION'&&f4BoardExtraordinary_().isLegacyArticles?.(p)?'Procedimento anterior ao Regimento de 26/11/2026 (arts. 33, §5º, e 47). Conteúdo selado preservado.':null;
  const presentation={typeLabel:recordTypes[p.type]?.label||p.type,personName:p.target?.personId?(get('memberIdentities/'+p.target.personId)?.displayName||p.target.personId):'Cargo vago (sem ocupante)',roleName:role?.name||role?.roleKey||p.target.roleName||null,boardName:get('memberGovernanceBoards/'+p.boardId)?.name||p.boardId,currentEnd:fn?occupationEnd(get,p.target.personId,p.target.functionId):null,currentEndStatus:fn&&get('memberAggregateHeads/'+p.target.personId)?.paths?.includes('memberFunctions/'+p.target.functionId)?'CANONICAL':'HISTORICAL_REFERENCE_ONLY',proposedEnd:p.target.endDate||null,votesRecorded:p.votes.length,requiredVotes:required,remainingVotes:votersCount-p.votes.filter(v=>!excludedIds.includes(v.personId)).length,quorumCount,eligibleVotersCount:votersCount,excludedFromVoting:excludedIds,nextActor:p.state==='CONSENT_PENDING'?'Interessado':p.state==='OPEN'?'Diretoria vigente':p.state==='DEFENSE_PENDING'?'Interessado':enactment.state==='AUTOMATIC_VALIDATION_PENDING'?'Validação automática':null,myAction:actions.some(a=>['BP_CONSENT','BP_VOTE','BP_DEFEND','BP_ACK','BP_CLEARANCE','BP_ENACT','BP_OPEN'].includes(a)),...(regularEnrollment?{regularEnrollment}:{}),...(legacyRegimeNotice?{legacyRegimeNotice}:{}),...(p.type==='TEMPORARY_OFFICE'&&!p.target?.personId?{vacantRoleOnly:true}:{})};
  return {...r,procedure:{...p,canonicalState:r.procedure.state,enactment},presentation,documentAvailable:['APPROVED','REJECTED','INSUFFICIENT_MANIFESTATIONS','CANCELLED','SUSPENDED_COMPOSITION','RECORDED'].includes(r.procedure.state),actions};
 }
 function candidates(get,o,auth,c){
  if(!c?.boardProcedures?.enabled)return [];
  const staticIds=c.boardProcedures.targetPersonIds||[];N(Array.isArray(staticIds)&&staticIds.length<=50&&staticIds.every(C.id)&&new Set(staticIds).size===staticIds.length,'SCHEMA_INVALID');
  const dynTypes=auth?.technical?[]:dynamicTypes(c),staticSet=new Set(staticIds);
  const callerBoards=new Set(directors(auth).map(a=>a.idDiretoria));
  const openAdvisorBoards=dynTypes.includes('ADVISOR_END')?(c.boardProcedures.boardIds||[]).filter(b=>callerBoards.has(b)):[];
  const dynamicIds=dynTypes.length?discoverMemberIds(o.config,dynTypes.some(isAdvisorType),openAdvisorBoards):[];
  const ids=[...new Set([...staticIds,...dynamicIds])].sort();
  N(ids.length<=250,'SCOPE_TOO_LARGE');
  if(!ids.length)return [];
  f4GovernancePrefetchPeople_(get,o.config,ids,{generalOnly:true,staticSet});
  const now=o.clock(),authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  let v4Basis=null,v4ExtBasis=null;
  const checkBoards=(c.boardProcedures.boardIds||[]).filter(b=>callerBoards.has(b));
  const checkTypes=['DIRECTOR_APPOINTMENT','TEMPORARY_OFFICE'].filter(t=>(c.boardProcedures.types||[]).includes(t));
  for(const boardId of checkBoards){
   if(v4Basis)break;
   for(const type of checkTypes){
    try{
     const b=f4MemberBoardEffects_().basis(get,c,{boardId,type,rule:types[type].rule},now).basis;
     if(b.schemaVersion==='member-board-effect-basis-v4'&&b.normativeRegime==='REGIMENTO_2026_11_26'){v4Basis=b;break;}
    }catch(e){if(!['M13_ACT_INVALID','AUTHORIZATION_DENIED','ELECTRONIC_PROCEDURE_NORMATIVE_ENABLEMENT_REQUIRED','ELECTRONIC_FORMALIZATION_REQUIRED','MEETING_REQUIRED','SCOPE_INVALID'].includes(e.code))throw e;}
   }
  }
  const extBasisByBoard=new Map();
  for(const boardId of checkBoards){
   const eb=resolveExtBasis(get,o,c,boardId);
   if(eb){extBasisByBoard.set(boardId,eb);if(!v4ExtBasis)v4ExtBasis=eb;}
  }
  const enrollByHolder=new Map();
  if(v4Basis){
   const db=F.connect(o.config),root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
   const docPrefix='projects/'+o.config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
   const privPaths=ids.map(id=>'memberPrivateProfiles/'+id);
   for(let i=0;i<privPaths.length;i+=180)db.getMany(privPaths.slice(i,i+180));
   let cursor=null;
   const contentHashes=new Set();
   for(let page=0;page<5;page++){
    const rows=db.query({collection:'memberEvidenceAttestations',filters:[{field:'effect',op:'EQUAL',value:'REGULAR_ENROLLMENT_VERIFIED'}],limit:100,order:[{field:'__name__',direction:'ASCENDING'}],...(cursor?{cursor:[cursor]}:{})});
    for(const row of rows){
     const att=get(row.path);if(!att||!att.holderId)continue;
     if(!enrollByHolder.has(att.holderId))enrollByHolder.set(att.holderId,[]);
     enrollByHolder.get(att.holderId).push(att);
     if(typeof att.contentHash==='string'&&/^[a-f0-9]{64}$/.test(att.contentHash))contentHashes.add('memberEvidenceContents/'+att.contentHash);
    }
    if(rows.length<100)break;
    N(page<4,'SCOPE_TOO_LARGE');
    cursor=new F.DocumentReference(docPrefix+rows.at(-1).path);
   }
   const contentPaths=[...contentHashes];
   for(let i=0;i<contentPaths.length;i+=180)db.getMany(contentPaths.slice(i,i+180));
  }
  return ids.map(id=>{
   const isStatic=staticSet.has(id),loaded=loadGeneral(get,authority,id,!isStatic);
   if(!loaded)return null;
   const person=loaded.d['memberIdentities/'+id];
   if(!isStatic&&(!person||person.technicalAccount))return null;
   const d=loaded.M.derive(loaded.d,id,loaded.h.revision,now);
   const openAdvisors=dynTypes.includes('ADVISOR_END')?openAdvisorBoards.flatMap(b=>openAdvisoryFunctions(get,loaded,b,now)):[];
   if(!isStatic&&(person.active!==true||d.state.blocked)&&openAdvisors.length===0)return null;
   const activeLinks=(!person||person.technicalAccount||person.active!==true||d.state.blocked)?[]:loaded.h.paths.filter(p=>p.startsWith('memberLinks/')).map(p=>loaded.d[p]).filter(l=>['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(l.type)&&l.type===d.state.state&&C.civilStart(l.startDate)<=now&&(!l.endDate||now<C.civilStart(C.nextDay(l.endDate)))).map(l=>({id:l.id,type:l.type,endDate:l.endDate||null}));
   const allMemberFns=loaded.M.rows(loaded.d,'memberFunctions');
   const fnById=new Map();
   for(const f of d.currentFunctions){
    if(callerBoards.has(f.idDiretoria)){
     const rawFn=loaded.d['memberFunctions/'+f.idVigencia];
     const isNonElectiveDir=f.group==='DIRETORIA'&&!['PRESIDENTE','VICE_PRESIDENTE'].includes(f.roleKey);
     const extInfo=isNonElectiveDir&&rawFn?extensionInfoFor(get,o,c,rawFn,allMemberFns,extBasisByBoard.get(f.idDiretoria)||null):null;
     fnById.set(f.idVigencia,{id:f.idVigencia,roleKey:f.roleKey,label:get('memberRoleCatalog/'+rawFn.idCargo)?.name||f.roleKey,boardId:f.idDiretoria,group:f.group,startDate:rawFn?.startDate||null,endDate:rawFn?.endDateReal||rawFn?.endDatePlanned||null,...(extInfo?{extensionInfo:extInfo}:{})});
    }
   }
   for(const f of openAdvisors){
    if(!fnById.has(f.id)){
     const role=get('memberRoleCatalog/'+f.idCargo);
     fnById.set(f.id,{id:f.id,roleKey:role.roleKey,label:role.name||role.roleKey,boardId:f.idDiretoria,group:role.group,startDate:f.startDate||null,endDate:f.endDateReal||f.endDatePlanned||null});
    }
   }
   const fns=[...fnById.values()];
   const eligibleTypes=(c.boardProcedures.types||[]).filter(t=>{
    if(!isStatic&&!dynTypes.includes(t))return false;
    if(t==='ADVISOR_END')return Boolean(person&&!person.technicalAccount&&fns.some(f=>f.group==='ASSESSORIA'));
    if(!person||person.technicalAccount||!person.active||d.state.blocked||!eligibleState(t,d.state.state))return false;
    if(['DIRECTOR_APPOINTMENT','TEMPORARY_OFFICE','ADVISOR_APPOINTMENT'].includes(t))return activeLinks.some(l=>t==='ADVISOR_APPOINTMENT'?['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(l.type):l.type==='MEMBRO_EFETIVO');
    if(['ORDINARY_EXTENSION','EXTRAORDINARY_EXTENSION','VOLUNTARY_EXIT','ADMINISTRATIVE_DISMISSAL','DIRECTOR_WARNING','DIRECTOR_SUSPENSION','DIRECTOR_DISMISSAL'].includes(t))return fns.some(f=>f.group==='DIRETORIA');
    return true;
   });
   let regularEnrollment=null;
   if(v4Basis&&eligibleTypes.some(t=>t==='DIRECTOR_APPOINTMENT'||t==='TEMPORARY_OFFICE')){
    const ev=f4MemberBoardEffects_().evaluateRegularEnrollment(get,o.config,id,v4Basis,now,{prefetchedAttestations:enrollByHolder.get(id)||[]});
    regularEnrollment={required:true,status:ev.status,courseEligible:ev.courseEligible,validUntil:ev.validUntil,guidance:ev.guidance};
   }
   return {personId:id,name:person.displayName,...(person.institutionalCode?{institutionalCode:person.institutionalCode}:{}),state:d.state.state,eligible:d.state.state==='MEMBRO_EFETIVO'&&!d.state.blocked,eligibleTypes,links:activeLinks,functions:fns,...(regularEnrollment?{regularEnrollment}:{})};
  }).filter(Boolean);
 }
 function collectAdvisorDependentGrants(get,personId,functionId,after,now,before={}){
  const idx=get('memberExplicitGrantIndexes/'+personId);
  if(!Array.isArray(idx?.grantIds)||!idx.grantIds.length)return [];
  const allCapsInArea=Object.values(ADVISOR_ATTRIBUTIONS_BY_AREA).flat().filter(x=>x.capability).map(x=>x.capability);
  const keptCaps=new Set((after?.attributions||[]).map(id=>Object.values(ADVISOR_ATTRIBUTIONS_BY_AREA).flat().find(x=>x.id===id)?.capability).filter(Boolean));
  const newEndMs=after?.endDate?C.civilStart(C.nextDay(after.endDate)):null;
  const shrunkEnd=Boolean(before?.endDate&&after?.endDate&&after.endDate<before.endDate);
  const shrunkAttr=Boolean(Array.isArray(before?.attributions)&&before.attributions.some(id=>!(after?.attributions||[]).includes(id)));
  const out=[];
  for(const gid of idx.grantIds){
   const g=get('memberExplicitGrants/'+gid);
   if(!g||g.active===false||g.granteeFunctionId!==functionId)continue;
   const gExp=typeof g.expiresAt?.toMillis==='function'?g.expiresAt.toMillis():g.expiresAt;
   const capRemoved=shrunkAttr&&(g.capabilities||[]).some(cap=>allCapsInArea.includes(cap)&&!keptCaps.has(cap));
   const expiresAfter=shrunkEnd&&newEndMs&&gExp>newEndMs;
   if(capRemoved){out.push({...g,updateAction:'REVOKE_ATTR_REMOVED'});}
   else if(expiresAfter){out.push({...g,updateAction:'CLAMP_EXPIRY',clampedExpiresAt:newEndMs});}
  }
  return out;
 }
 function advisorsView(get,o,boards,ids,caller){
  const now=o.clock(),authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const gov=get('institutionalGovernanceDrafts/current'),records=gov?.records||[];
  const authLike={actor:caller};
  const D=typeof f4MemberGrantDelegationInterface_==='function'?f4MemberGrantDelegationInterface_():null;
  const toMs=v=>typeof v==='number'?v:(typeof v?.toMillis==='function'?v.toMillis():null);
  const out=[];
  for(const id of ids){
   let loaded;try{loaded=loadGeneral(get,authority,id,true);}catch{continue;}
   if(!loaded)continue;
   const d=loaded.M.derive(loaded.d,id,loaded.h.revision,now);
   const personDoc=loaded.d['memberIdentities/'+id];
   if(!personDoc||personDoc.technicalAccount)continue;
   for(const fn of d.currentFunctions.filter(f=>f.group==='ASSESSORIA'&&boards.includes(f.idDiretoria))){
    const rawFn=loaded.d['memberFunctions/'+fn.idVigencia];
    const source=records.find(x=>x.procedure?.type==='ADVISOR_APPOINTMENT'&&x.procedure.enactment?.state==='ENACTED'&&x.procedure.enactment.functionId===fn.idVigencia);
    const updates=records.filter(x=>x.procedure?.type==='ADVISOR_UPDATE'&&x.procedure.target?.functionId===fn.idVigencia&&x.procedure.enactment?.state==='ENACTED').sort((a,b)=>(b.procedure.enactment?.at||b.procedure.createdAt||0)-(a.procedure.enactment?.at||a.procedure.createdAt||0)||(b.revision||0)-(a.revision||0)||String(b.id||'').localeCompare(String(a.id||'')));
    const latest=updates[0]?.procedure?.after;
    const resp=resolveAdvisorResponsibility(get,records,fn,fn.idDiretoria,now);
    const respFn=resp.responsibleFn;
    const boardDoc=get('memberGovernanceBoards/'+fn.idDiretoria);
    const linkDoc=get('memberLinks/'+rawFn.idVinculo);
    const maxEndDate=[respFn?(respFn.endDateReal||respFn.endDatePlanned):null,boardDoc?.endDate||null,linkDoc?.endDate||null].filter(Boolean).sort()[0]||null;
    const isPres=president(authLike,fn.idDiretoria,get,now,o.config);
    const isResp=resp.status==='LINKED_ACTIVE'&&resp.responsiblePersonId===caller.actor.h.id&&caller.derived.currentDirectors.some(f=>f.idDiretoria===fn.idDiretoria&&f.idVigencia===resp.responsibleFunctionId);
    const canManage=isPres||isResp;
    const rawAttributions=Array.isArray(latest?.attributions)?latest.attributions:(Array.isArray(source?.procedure?.target?.attributions)?source.procedure.target.attributions:[]);
    let grantSummary={status:canManage?'OK':'RESTRICTED',totalRegistered:null,effectiveAuthorized:null,suspended:null,expired:null,revoked:null};
    let grantSummaries=[];
    let activeGrantsCount=null;
    if(canManage){
     try{
      const gIdx=get('memberExplicitGrantIndexes/'+id);
      const rawGrants=(Array.isArray(gIdx?.grantIds)?gIdx.grantIds:[]).map(gid=>get('memberExplicitGrants/'+gid)).filter(g=>g&&g.granteeFunctionId===fn.idVigencia);
      let effectiveAuthorized=0,suspended=0,expired=0,revoked=0;
      const effectiveRows=[];
      for(const g of rawGrants){
       const expMs=toMs(g.expiresAt);
       if(g.revokedAt||g.active===false){revoked++;continue;}
       if(g.suspended===true){suspended++;continue;}
       if(expMs!==null&&expMs<=now){expired++;continue;}
       if(D&&typeof D.evaluateEffectiveDelegation==='function'){
        const ev=D.evaluateEffectiveDelegation(get,g,now,{config:o.config});
        if(ev?.authorized===true){
         effectiveAuthorized++;
         effectiveRows.push({id:g.id,capabilities:g.capabilities||[],expiresAt:ev.expiresAt||expMs,targets:g.targets||null,effectiveAuthorized:true});
        }else if(ev?.reason==='LEGACY_V13_HANDLED_BY_EXISTING_AUTHZ'){
         effectiveAuthorized++;
         effectiveRows.push({id:g.id,capabilities:g.capabilities||[],expiresAt:expMs,targets:g.targets||null,effectiveAuthorized:true,legacy:true});
        }else if(ev?.reason==='GRANT_SUSPENDED'){suspended++;}
        else if(ev?.reason==='GRANT_EXPIRED'||ev?.reason==='PILOT_EXPIRED'){expired++;}
        else {revoked++;}
       }else{
        effectiveAuthorized++;
        effectiveRows.push({id:g.id,capabilities:g.capabilities||[],expiresAt:expMs,targets:g.targets||null,effectiveAuthorized:true});
       }
      }
      grantSummary={status:'OK',totalRegistered:rawGrants.length,effectiveAuthorized,suspended,expired,revoked};
      activeGrantsCount=effectiveAuthorized;
      grantSummaries=effectiveRows;
     }catch{
      grantSummary={status:'UNAVAILABLE',totalRegistered:null,effectiveAuthorized:null,suspended:null,expired:null,revoked:null};
      activeGrantsCount=null;
      grantSummaries=[];
     }
    }
    const contextualActions=canManage?['ADVISOR_UPDATE','ADVISOR_END','ADVISOR_REPLACE','MANAGE_PERMISSIONS']:[];
    out.push({functionId:fn.idVigencia,personId:id,name:personDoc.displayName,boardId:fn.idDiretoria,scopeKey:fn.scopeKey,roleLabel:advisorRoleLabel(fn.scopeKey),responsibleFunctionId:resp.responsibleFunctionId,responsiblePersonId:resp.responsiblePersonId,startDate:rawFn.startDate,endDate:rawFn.endDateReal||rawFn.endDatePlanned,maxEndDate,purpose:typeof latest?.purpose==='string'?latest.purpose:(source?.procedure?.target?.purpose||''),duties:typeof latest?.duties==='string'?latest.duties:(source?.procedure?.target?.duties||''),attributions:rawAttributions,attributionLabels:rawAttributions.map(a=>advisorAttributionLabel(fn.scopeKey,a)),attributionsSpecified:rawAttributions.length>0,isHistoricalRecord:resp.status!=='LINKED_ACTIVE',responsibilityStatus:resp.status,responsibilityReasonCode:resp.reasonCode,responsibilityGuidance:resp.guidance,activeGrantsCount,grantSummary,activeGrants:grantSummaries,contextualActions});
   }
  }
  return out;
 }
 function options(get,o,auth,c){
  if(!c?.boardProcedures?.enabled)return {roles:[],responsibleFunctions:[],attributionCatalogByArea:ADVISOR_ATTRIBUTIONS_BY_AREA};
  const permanentRoles=(c.boardProcedures.roleIds||[]).map(id=>get('memberRoleCatalog/'+id)).filter(r=>r?.active&&r.group==='DIRETORIA'&&!['PRESIDENTE','VICE_PRESIDENTE'].includes(r.roleKey)).map(r=>({id:r.id,label:r.name||r.roleKey,temporary:false}));
  const db=F.connect(o.config),tempRoles=[];
  for(const boardId of c.boardProcedures.boardIds||[]){
   let cur=null;
   for(let page=0;page<5;page++){
    const rows=db.query({collection:'memberRoleCatalog',filters:[{field:'boardId',op:'EQUAL',value:boardId}],limit:20,order:[{field:'__name__',direction:'ASCENDING'}],...(cur?{cursor:[cur]}:{})});
    for(const row of rows){
     const r=row.data;
     if(r&&r.schemaVersion==='m1-memberRoleCatalog-v2'&&r.active===true&&r.roleKey==='DIRETOR_TEMPORARIO'){
      tempRoles.push({id:r.id,label:(r.name||'Cargo temporário')+' (temporário)',boardId,temporary:true,startDate:r.startDate,endDate:r.endDate,advisoryAllowed:r.advisoryAllowed,freeDismissalAllowed:r.freeDismissalAllowed===true});
     }
    }
    if(rows.length<20)break;
    cur=new F.DocumentReference('projects/'+o.config.projectId+'/databases/(default)/documents/'+(f4DevBoundary_().root?f4DevBoundary_().root+'/':'')+rows.at(-1).path);
   }
  }
  const responsibleFunctions=c.boardProcedures.boardIds.flatMap(boardId=>composition(get,o,boardId).people.flatMap(person=>person.functions.filter(f=>{
   if(f.roleKey==='VICE_PRESIDENTE')return false;
   const rawFn=get('memberFunctions/'+f.id),role=rawFn&&get('memberRoleCatalog/'+rawFn.idCargo);
   if(role?.schemaVersion==='m1-memberRoleCatalog-v2'&&role.advisoryAllowed!==true)return false;
   return true;
  }).map(f=>({id:f.id,boardId,personId:person.personId,scopeKey:f.scopeKey,roleKey:f.roleKey,endDate:f.endDate,label:person.name+' · '+f.roleKey}))));
  const callerPersonId=auth?.actor?.actor?.h?.id||null;
  const callerIsPresident=c.boardProcedures.boardIds.some(b=>president(auth,b,get,o.clock(),o.config));
  const callerOwnResponsibleFunctions=responsibleFunctions.filter(r=>r.personId===callerPersonId);
  const otherResponsibleFunctions=callerIsPresident?responsibleFunctions.filter(r=>r.personId!==callerPersonId):[];
  const boardsMeta=(c.boardProcedures.boardIds||[]).map(id=>{const b=get('memberGovernanceBoards/'+id);return {id,name:b?.name||id,startDate:b?.startDate||null,endDate:b?.endDate||null};});
  return {roles:[...permanentRoles,...tempRoles],responsibleFunctions,callerOwnResponsibleFunctions,otherResponsibleFunctions,boardsMeta,attributionCatalogByArea:ADVISOR_ATTRIBUTIONS_BY_AREA,callerPersonId,callerIsPresident};
 }
 function officeSummary(get,o,fn,functions){
  let auth;try{const d=get('institutionalDirectoryControl/current');N(d?.enabled===true,'PILOT_DISABLED');auth=f4InstitutionalPolicies_(get,o.identity,o.clock(),d.policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/governance');N(auth.mask.includes('summary')&&auth.mask.includes('fields'),'AUTHORIZATION_DENIED');}
  catch(e){if(['PILOT_DISABLED','AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED'].includes(e.code))return null;throw e;}
  const occupation=f4MemberOccupations_().members(functions,functions.find(f=>f.id===fn.idVigencia)),segmentIds=occupation.map(f=>f.id);
  const v=f4InstitutionalGovernance_().state(get),rows=v.records.filter(r=>r.kind==='BOARD_PROCEDURE'&&r.procedure.boardId===fn.idDiretoria&&r.procedure.target.personId===fn.idPessoa&&(!r.procedure.target.functionId||segmentIds.includes(r.procedure.target.functionId))&&f4InstitutionalDocumentManagement_().readable(get,o,r,auth));
  const summaries=rows.map(r=>({id:r.id,title:r.title,state:outcome(r.procedure,o.clock()),effect:r.procedure.enactment?.state||'NOT_ENACTED',at:r.procedure.enactment?.at||r.procedure.closedAt||r.procedure.createdAt})).sort((a,b)=>b.at-a.at||a.id.localeCompare(b.id));
  let balance={state:'PENDING_EVIDENCE',reason:'Base documental de permanência ainda não validada nesta consulta.'};
  try{
   const E=f4MemberBoardEffects_(),c=get('institutionalGovernanceControl/current'),p={boardId:fn.idDiretoria,type:'ORDINARY_EXTENSION',rule:'ADMINISTRATIVE'},b=E.evidence(get,c,p,o.clock()).basis,today=new Date(o.clock()-4*3600000).toISOString().slice(0,10);
   if(b.schemaVersion==='member-board-effect-basis-v4'&&b.normativeRegime==='REGIMENTO_2026_11_26'){
    const board=get('memberGovernanceBoards/'+fn.idDiretoria),head=get('memberAggregateHeads/'+fn.idPessoa),events=Array.isArray(head?.paths)?head.paths.filter(x=>x.startsWith('memberEvents/')).map(get).filter(Boolean):[];
    const cal=E.calendarBalance(get,functions,today,{events,priorExtraordinaryExtensions:E.priorExtraordinary(get,fn.idPessoa),pauseOnSuspension:b.transitionalPolicy.pauseOnSuspension,countTransitionalDaysInLimit:b.transitionalPolicy.countTransitionalDaysInLimit,boardEndDate:board?.endDate,currentEndDate:fn.endDateReal||fn.endDatePlanned});
    balance={state:cal.state,unit:'MONTHS',regime:cal.regime,reason:cal.reason,asOf:cal.asOf,ordinaryLimitMonths:cal.ordinaryLimitMonths,extraordinaryLimitMonths:cal.extraordinaryLimitMonths,ordinaryRemaining:cal.remainingOrdinaryCommitted,extraordinaryRemaining:cal.remainingExtraordinaryCommitted,remainingOrdinaryAccrued:cal.remainingOrdinaryAccrued,remainingExtraordinaryAccrued:cal.remainingExtraordinaryAccrued,transitionalDays:cal.committed.transitionalDays,historical:cal.committed.historical,accrued:cal.accrued,committed:cal.committed,ordinaryCeilingDate:cal.ordinaryCeilingDate,extraordinaryCeilingDate:cal.extraordinaryCeilingDate,alerts:cal.alerts,notice:cal.notice};
   }else{
    balance=E.balance(get,functions,b.termUnits,today);
   }
  }
  catch(e){if(!['M13_ACT_INVALID','TENURE_EVIDENCE_REQUIRED'].includes(e.code))throw e;}
  return {balance,pending:summaries.filter(s=>!['APPROVED','REJECTED','INSUFFICIENT_MANIFESTATIONS','CANCELLED'].includes(s.state)&&s.effect!=='ENACTED'),latest:summaries[0]||null};
 }
 function resolveExtBasis(get,o,c,boardId){
  if(typeof f4MemberBoardEffects_!=='function')return null;
  const E=f4MemberBoardEffects_(),now=o.clock();
  for(const t of ['ORDINARY_EXTENSION','EXTRAORDINARY_EXTENSION']){
   try{
    const b=E.basis(get,c,{boardId,type:t,rule:types[t].rule},now).basis;
    if(b.schemaVersion==='member-board-effect-basis-v4'&&b.normativeRegime==='REGIMENTO_2026_11_26')return b;
   }catch(e){if(!['M13_ACT_INVALID','AUTHORIZATION_DENIED','ELECTRONIC_PROCEDURE_NORMATIVE_ENABLEMENT_REQUIRED','ELECTRONIC_FORMALIZATION_REQUIRED','MEETING_REQUIRED','SCOPE_INVALID'].includes(e.code))throw e;}
  }
  return null;
 }
 function extensionInfoFor(get,o,c,fn,functions,extBasis){
  const now=o.clock(),today=todayCivil(now),O=f4MemberOccupations_();
  const activeSegs=O.members(functions,fn).filter(O.active);
  const currentEnd=activeSegs.length?O.end(activeSegs.at(-1)):(fn.endDateReal||fn.endDatePlanned);
  const board=get('memberGovernanceBoards/'+fn.idDiretoria),boardEnd=board?.endDate||null;
  if(!extBasis)return {state:'PENDING_EVIDENCE',currentEnd,boardEnd,ordinaryCeilingDate:null,extraordinaryCeilingDate:null,ordinaryRemaining:null,extraordinaryRemaining:null,transitionalDays:0,art43Applies:false,reason:'Base documental de permanência ainda não validada para cálculo automático.'};
  const E=f4MemberBoardEffects_(),head=get('memberAggregateHeads/'+fn.idPessoa),events=Array.isArray(head?.paths)?head.paths.filter(x=>x.startsWith('memberEvents/')).map(get).filter(Boolean):[];
  const probeStart=currentEnd&&currentEnd>=today?C.nextDay(currentEnd):C.nextDay(today);
  const cal=E.calendarBalance(get,functions,today,{events,priorExtraordinaryExtensions:E.priorExtraordinary(get,fn.idPessoa),pauseOnSuspension:extBasis.transitionalPolicy.pauseOnSuspension,countTransitionalDaysInLimit:extBasis.transitionalPolicy.countTransitionalDaysInLimit,boardEndDate:boardEnd,currentEndDate:currentEnd,probeStart});
  const tDays=cal.committed?.transitionalDays||0;
  return {state:cal.state,currentEnd,boardEnd,ordinaryCeilingDate:cal.ordinaryCeilingDate||null,extraordinaryCeilingDate:cal.extraordinaryCeilingDate||null,ordinaryRemaining:cal.remainingOrdinaryCommitted||null,extraordinaryRemaining:cal.remainingExtraordinaryCommitted||null,transitionalDays:tDays,art43Applies:tDays>0,accountingState:cal.committed?.priorExtensions?.accountingState||cal.state,reason:cal.reason||null};
 }
 function classifyExtension(get,o,c,fn,proposedEndDate){
  const now=o.clock(),today=todayCivil(now);
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=f4MemberAuthz_().load(get,fn.idPessoa,authority);
  const functions=loaded.M.rows(loaded.d,'memberFunctions');
  const extBasis=resolveExtBasis(get,o,c,fn.idDiretoria);
  const info=extensionInfoFor(get,o,c,fn,functions,extBasis);
  if(!info.currentEnd||today>info.currentEnd)return {modality:'BLOCKED',code:'TARGET_FUNCTION_EXPIRED',reason:'A função já terminou; a prorrogação não reabre exercício encerrado.',info};
  if(!proposedEndDate||typeof proposedEndDate!=='string'||proposedEndDate<=info.currentEnd)return {modality:'BLOCKED',code:'EXTENSION_INVALID',reason:'A nova data deve ser posterior ao término atual ('+info.currentEnd+').',info};
  if(info.boardEnd&&proposedEndDate>info.boardEnd)return {modality:'BLOCKED',code:'TERM_OUTSIDE_BOARD',reason:'A nova data excede o término do mandato da gestão ('+info.boardEnd+').',info};
  if(!extBasis||info.state!=='CALCULATED')return {modality:'UNKNOWN',code:null,reason:info.reason,info};
  if(info.ordinaryCeilingDate&&proposedEndDate<=info.ordinaryCeilingDate)return {modality:'ORDINARY_EXTENSION',code:null,reason:'Dentro do limite ordinário de 18 meses.',info};
  if(info.extraordinaryCeilingDate&&proposedEndDate<=info.extraordinaryCeilingDate)return {modality:'EXTRAORDINARY_EXTENSION',code:null,reason:'Excede o limite ordinário de 18 meses; exige prorrogação extraordinária (art. 25) dentro dos 6 meses adicionais.',info};
  return {modality:'BLOCKED',code:'TENURE_LIMIT_EXCEEDED',reason:'A data proposta excede o saldo total permitido (18 meses ordinários + 6 meses extraordinários).',info};
 }
 function contextual(get,o,fn){
  let c,auth;try{({c,auth}=f4InstitutionalGovernance_().control(get,o.config,o.identity,o.clock(),true,true,caps.BP_CREATE));}catch(e){if(['PILOT_DISABLED','AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED'].includes(e.code))return [];throw e;}
  const control=c.boardProcedures;if(!control?.enabled||!control.actions.includes('BP_CREATE')||!control.boardIds.includes(fn.idDiretoria))return [];
  const elected=['PRESIDENTE','VICE_PRESIDENTE'].includes(fn.roleKey),self=person(auth)===fn.idPessoa,pres=president(auth,fn.idDiretoria,get,o.clock(),o.config);
  const rawFn=get('memberFunctions/'+fn.idVigencia),role=rawFn&&get('memberRoleCatalog/'+rawFn.idCargo);
  const isTemp=role?.schemaVersion==='m1-memberRoleCatalog-v2';
  const advisoryAllowed=fn.roleKey!=='VICE_PRESIDENTE'&&(!isTemp||role.advisoryAllowed===true);
  const freeDismissal=!elected&&(!isTemp||role.freeDismissalAllowed===true);
  const out=[];
  if(advisoryAllowed&&(self||pres)&&control.types.includes('ADVISOR_APPOINTMENT')){
   const areaLabel=AREA_LABELS[fn.scopeKey]||'';
   out.push({type:'ADVISOR_APPOINTMENT',label:fn.roleKey==='PRESIDENTE'?'Nomear assessor da Presidência':('Nomear assessor'+(areaLabel?' '+areaLabel:'')),boardId:fn.idDiretoria,responsibleFunctionId:fn.idVigencia,...(!self&&pres?{presidentialIntervention:true}:{})});
  }
  if(pres&&!elected&&(['ORDINARY_EXTENSION','EXTRAORDINARY_EXTENSION'].some(t=>control.types.includes(t)&&targetAllowed(get,o,c,t,fn.idDiretoria,fn.idPessoa,auth)))){
   out.push({type:'EXTEND_EXERCISE',label:'Prorrogar exercício',personId:fn.idPessoa,functionId:fn.idVigencia,boardId:fn.idDiretoria});
  }
  if(self&&control.types.includes('VOLUNTARY_EXIT')&&targetAllowed(get,o,c,'VOLUNTARY_EXIT',fn.idDiretoria,fn.idPessoa,auth)){
   out.push({type:'VOLUNTARY_EXIT',label:'Renunciar ao cargo',personId:fn.idPessoa,functionId:fn.idVigencia,boardId:fn.idDiretoria});
  }
  if(pres&&!elected&&freeDismissal&&control.types.includes('DIRECTOR_APPOINTMENT')&&control.types.includes('ADMINISTRATIVE_DISMISSAL')&&targetAllowed(get,o,c,'ADMINISTRATIVE_DISMISSAL',fn.idDiretoria,fn.idPessoa,auth)){
   out.push({type:'DIRECTOR_REPLACE',label:'Substituir ocupante',personId:fn.idPessoa,functionId:fn.idVigencia,boardId:fn.idDiretoria,roleId:rawFn.idCargo});
  }
  if(pres&&!elected&&freeDismissal&&control.types.includes('ADMINISTRATIVE_DISMISSAL')&&targetAllowed(get,o,c,'ADMINISTRATIVE_DISMISSAL',fn.idDiretoria,fn.idPessoa,auth)){
   out.push({type:'ADMINISTRATIVE_DISMISSAL',label:types.ADMINISTRATIVE_DISMISSAL.label,personId:fn.idPessoa,functionId:fn.idVigencia,boardId:fn.idDiretoria});
  }
  if(pres&&!elected&&['DIRECTOR_WARNING','DIRECTOR_SUSPENSION','DIRECTOR_DISMISSAL'].some(t=>control.types.includes(t)&&targetAllowed(get,o,c,t,fn.idDiretoria,fn.idPessoa,auth))){
   out.push({type:'DISCIPLINARY_PROCEDURE',label:'Instaurar procedimento disciplinar',personId:fn.idPessoa,functionId:fn.idVigencia,boardId:fn.idDiretoria});
  }
  return out;
 }
 function precheckReplacement(get,o,input,v,auth,c){
  const now=o.clock(),E=f4MemberBoardEffects_();
  C.exact(input,['action','boardId','mode','outgoing','incoming','reason']);
  N(input.action==='BP_REPLACE_PRECHECK'&&['DIRECTOR_REPLACE','ADVISOR_REPLACE'].includes(input.mode)&&C.id(input.boardId),'COMMAND_PAYLOAD_INVALID');
  N(input.reason===''||text(input.reason,10,1500),'COMMAND_PAYLOAD_INVALID');
  scope(auth,input.boardId);
  N(c.boardProcedures?.enabled===true&&c.boardProcedures.boardIds?.includes(input.boardId)&&c.boardProcedures.actions?.includes('BP_CREATE')&&c.boardProcedures.actions?.includes('BP_ENACT'),'PILOT_DISABLED');
  const isDir=input.mode==='DIRECTOR_REPLACE';
  const outObj=input.outgoing,inObj=input.incoming;
  N(outObj&&typeof outObj==='object'&&inObj&&typeof inObj==='object','COMMAND_PAYLOAD_INVALID');
  const existingExitId=isDir&&typeof outObj.existingExitId==='string'&&outObj.existingExitId?outObj.existingExitId:null;
  const simOverlay=new Map();
  let effectiveOutEndDate=null;
  if(existingExitId){
   C.exact(outObj,['existingExitId','personId','functionId']);
   N(C.id(existingExitId)&&C.id(outObj.personId)&&C.id(outObj.functionId),'COMMAND_PAYLOAD_INVALID');
   const exitRec=v.records.find(r=>r.id===existingExitId);
   N(exitRec&&exitRec.kind==='BOARD_PROCEDURE'&&exitRec.procedure?.type==='VOLUNTARY_EXIT'&&exitRec.procedure.boardId===input.boardId&&exitRec.procedure.target?.personId===outObj.personId&&exitRec.procedure.target?.functionId===outObj.functionId&&exitRec.procedure.state!=='CANCELLED'&&exitRec.procedure.enactment?.state==='ENACTED','RESOURCE_NOT_FOUND');
   const fn=get('memberFunctions/'+outObj.functionId);
   effectiveOutEndDate=fn?.endDateReal||exitRec.procedure.target?.endDate||null;
   N(typeof effectiveOutEndDate==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(effectiveOutEndDate),'TARGET_FUNCTION_INVALID');
  }else{
   const outType=isDir?'ADMINISTRATIVE_DISMISSAL':'ADVISOR_END';
   const outTarget=isDir
    ?{personId:outObj.personId,functionId:outObj.functionId,endDate:outObj.endDate,reasonCode:outObj.reasonCode||'REPLACEMENT',reason:outObj.reason||'Substituição coordenada do ocupante.'}
    :{personId:outObj.personId,functionId:outObj.functionId,endDate:outObj.endDate,reason:outObj.reason||'TEAM_REORGANIZATION',...(outObj.reasonNote?{reasonNote:outObj.reasonNote}:{})};
   const outCreate=transition(get,o,{action:'BP_CREATE',id:'',expectedRevision:v.revision,expectedRecordRevision:0,reason:input.reason,proposal:{type:outType,boardId:input.boardId,documents:[],target:outTarget}},v,auth,c);
   const syntheticOut={...outCreate.next,id:'GOV_'+'0'.repeat(31)+'1',revision:1,updatedAt:now,actorPersonId:person(auth),operationId:'0'.repeat(31)+'1'};
   const outEffect=E.resolve(get,o,syntheticOut,auth,c);
   for(const ch of outEffect.changes||[])if(ch&&ch.path&&ch.data)simOverlay.set(ch.path,ch.data);
   effectiveOutEndDate=outTarget.endDate;
  }
  const simGet=p=>simOverlay.has(p)?simOverlay.get(p):get(p);
  const inType=isDir?'DIRECTOR_APPOINTMENT':'ADVISOR_APPOINTMENT';
  N(typeof inObj.startDate==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(inObj.startDate)&&typeof inObj.endDate==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(inObj.endDate),'COMMAND_PAYLOAD_INVALID');
  // Regimento exclusivity applies strictly to DIRETORIA seats (not multi-occupant ASSESSORIA).
  if(isDir)N(inObj.startDate>effectiveOutEndDate,'FUNCTION_EXCLUSIVITY_CONFLICT');
  const inTarget=isDir
   ?{personId:inObj.personId,linkId:inObj.linkId,roleId:inObj.roleId,startDate:inObj.startDate,endDate:inObj.endDate}
   :{personId:inObj.personId,linkId:inObj.linkId,responsibleFunctionId:inObj.responsibleFunctionId,startDate:inObj.startDate,endDate:inObj.endDate,...(Array.isArray(inObj.attributions)&&inObj.attributions.length?{attributions:inObj.attributions}:{})};
  const inCreate=transition(simGet,o,{action:'BP_CREATE',id:'',expectedRevision:v.revision,expectedRecordRevision:0,reason:input.reason,proposal:{type:inType,boardId:input.boardId,documents:[],target:inTarget}},v,auth,c);
  const syntheticIn={...inCreate.next,id:'GOV_'+'0'.repeat(31)+'2',revision:1,updatedAt:now,actorPersonId:person(auth),operationId:'0'.repeat(31)+'2'};
  const inEffect=E.resolve(simGet,o,syntheticIn,auth,c);
  return {effectiveOutEndDate,outgoingAlreadyEnacted:Boolean(existingExitId),incomingSummary:inEffect.summary||null,incomingFunctionPreviewId:inEffect.functionId||null,exclusivityEnforced:isDir};
 }
 return {officeSummary,noticeReady,contextual,options,advisorsView,resolveAdvisorResponsibility,advisorRoleLabel,advisorAttributionLabel,collectAdvisorDependentGrants,classifyExtension,precheckReplacement,types,caps,isNonVotingType,ADVISOR_ATTRIBUTIONS_BY_AREA,ADVISOR_END_REASONS,DISMISSAL_REASON_LABELS,AREA_LABELS,ADVISOR_ROLE_LABELS,composition,target,targetAllowed,eligibleState,isDisciplinary,excludesTargetFromVoting,electorateBase,transition,view,outcome,effective,readiness,content,hash,candidates,votingDeadline,simplified,originalProposal,reason};
}

// Bounded discovery of the SAME aggregates consumed below by the canonical
// loaders. Call only after the reader has authorized and bounded the person set.
// This is not a projection, authorization decision or second member model.
function f4GovernancePrefetchPeople_(get,config,ids,opts={}){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),db=F.connect(config),H=f4MemberRepository_().planningHelpers();
 const generalOnly=opts.generalOnly===true,staticSet=opts.staticSet||new Set(ids);
 N(Array.isArray(ids)&&ids.length<=250&&ids.every(C.id),'SCOPE_TOO_LARGE');
 const many=paths=>{const unique=[...new Set(paths)];for(let i=0;i<unique.length;i+=180)db.getMany(unique.slice(i,i+180));};
 many(ids.map(id=>'memberAggregateHeads/'+id));
 const heads=ids.flatMap(id=>{const raw=get('memberAggregateHeads/'+id);if(!staticSet.has(id)&&(!raw||raw.id!==id||raw.kind!=='PERSON'||!C.rev(raw.revision)||raw.revision<=0||!Array.isArray(raw.paths)))return [];return [H.head(raw,id,'PERSON')];});
 const paths=heads.flatMap(h=>h.paths);
 N(paths.every(p=>/^member(Identities|Identifiers|PrivateProfiles|Links|Events|Functions)\/[A-Za-z0-9_-]{1,48}$/.test(p)),'M11_HEAD_INVALID');
 const fetchPaths=generalOnly?paths.filter(p=>/^member(Identities|Links|Events|Functions)\/[A-Za-z0-9_-]{1,48}$/.test(p)):paths;
 many(fetchPaths);
 const functions=fetchPaths.filter(p=>p.startsWith('memberFunctions/')).map(get).filter(Boolean);
 N(functions.every(f=>C.id(f.idDiretoria)&&C.id(f.idCargo)&&((f.schemaVersion==='m1-memberFunctions-v4'&&f.idTermo===null)||C.id(f.idTermo))),'M11_HEAD_INVALID');
 const boards=[...new Set(functions.map(f=>f.idDiretoria))];many(boards.map(id=>'memberBoardHeads/'+id));
 const boardPaths=boards.flatMap(id=>{const h=H.head(get('memberBoardHeads/'+id),id,'BOARD');N(h.paths.every(p=>p==='memberGovernanceBoards/'+id||/^memberGovernanceBoardTerms\/[A-Za-z0-9_-]{1,48}$/.test(p)),'M11_HEAD_INVALID');return h.paths;});
 many([...boardPaths,...functions.flatMap(f=>f.idTermo===null?['memberRoleCatalog/'+f.idCargo]:['memberGovernanceTerms/'+f.idTermo,'memberRoleCatalog/'+f.idCargo])]);
 const relations=boardPaths.filter(p=>p.startsWith('memberGovernanceBoardTerms/')).map(get).filter(Boolean);
 N(relations.every(r=>C.id(r.idTermo)),'M11_HEAD_INVALID');many(relations.map(r=>'memberGovernanceTerms/'+r.idTermo));
 // All schema, ownership, history and eligibility checks still run in load/derive.
}

// Safe discovery only. The command remains authoritative for the selected target,
// documentary requirements, personal manifestations and final canonical effect.
function f4BoardActionCatalog_(get,o,caller){
 const B=f4BoardProcedures_(),now=o.clock(),directors=caller.derived.currentDirectors;
 const result={schemaVersion:'board-action-catalog-v1',validUntil:Math.min(o.identity.expiresAt,now+60000),items:[]};
 if(!directors.length)return result;
 const c=get('institutionalGovernanceControl/current'),p=c?.boardProcedures;
 const known=['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED','PILOT_DISABLED'];
 let permission=null,denial=null,consult=false;
 try{permission=f4InstitutionalGovernance_().control(get,o.config,o.identity,now,true,true,B.caps.BP_CREATE);result.validUntil=Math.min(result.validUntil,permission.auth.validUntil);}catch(e){if(!known.includes(e.code))throw e;denial=e.code;}
 try{const directory=get('institutionalDirectoryControl/current');f4Core_().need(directory?.enabled===true,'PILOT_DISABLED');const auth=f4InstitutionalPolicies_(get,o.identity,now,directory.policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/governance');consult=auth.mask.includes('summary')&&auth.mask.includes('fields');result.validUntil=Math.min(result.validUntil,auth.validUntil);}catch(e){if(!known.includes(e.code))throw e;}
 for(const [id,t]of Object.entries(B.types)){
  const pres=directors.find(f=>f.roleKey==='PRESIDENTE')||directors.find(f=>p?.boardIds?.includes(f.idDiretoria)&&typeof f4PresidentialAuthority_==='function'&&f4PresidentialAuthority_().resolve(get,caller.actor.h.id,f.idDiretoria,now,{config:o.config,allowQuery:!!o.config,requireBoard:true,requireReason:true}).authorized),own=directors.find(f=>p?.boardIds?.includes(f.idDiretoria)),fn=t.president?pres:own;
  let reasonCode=null,reason='';
  if(t.president&&!pres){reasonCode='PRESIDENT_REQUIRED';reason='Exclusivo da Presidência.';}
  else if(denial){reasonCode=denial;reason=denial==='PILOT_DISABLED'?'Operação temporariamente indisponível neste ambiente.':denial==='ACCESS_REVOKED'?'A autorização precisa ser revalidada.':'Seu acesso não habilita a abertura deste procedimento.';}
  else if(!consult){reasonCode='GOVERNANCE_READ_REQUIRED';reason='Seu acesso não habilita a consulta necessária para abrir este procedimento.';}
  else if(!fn||!p?.enabled||!p.actions?.includes('BP_CREATE')||!p.types?.includes(id)||!p.boardIds?.includes(fn.idDiretoria)){reasonCode='PROCEDURE_UNAVAILABLE';reason='Procedimento indisponível neste escopo institucional.';}
  else if(id==='VOLUNTARY_EXIT'&&!B.targetAllowed(get,{config:o.config,clock:()=>now},c,id,fn.idDiretoria,caller.actor.h.id,permission?.auth)){reasonCode='SELF_SCOPE_REQUIRED';reason='Disponível apenas ao próprio interessado, dentro do escopo autorizado.';}
  const enabled=!reasonCode;
  result.items.push({id,label:t.label,enabled,reasonCode,reason,stage:'PROPOSAL',condition:id==='VOLUNTARY_EXIT'?'Solicitação pessoal; quitação e efetivação são etapas posteriores.':id.startsWith('ADVISOR_')?'A relação com o diretor responsável será conferida pelo Core.':'Abre uma proposta; requisitos documentais e efetivação são conferidos separadamente.',...(enabled?{context:{type:id,boardId:fn.idDiretoria,...(id==='VOLUNTARY_EXIT'?{personId:caller.actor.h.id,functionId:fn.idVigencia}:{})}}:{})});
 }
 result.items.push({id:'CONSULT_PROCEDURES',label:'Consultar procedimentos e deliberações',enabled:consult,reasonCode:consult?null:'AUTHORIZATION_DENIED',reason:consult?'':'Seu acesso não habilita esta consulta.',stage:'READ',condition:''});
 return result;
}

