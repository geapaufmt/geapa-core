// Historical read model. Source labels are preserved; current office display
// aliases never rewrite historical appointments. No documentary source is a grant.
function f4BoardHistory_(get,o){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),Cons=f4MemberTenureConsolidation_(),db=F.connect(o.config),now=o.clock(),control=get('institutionalDirectoryControl/current');
 N(control?.enabled&&control.boardHistoryEnabled===true,'PILOT_DISABLED');
 const auth=f4InstitutionalPolicies_(get,o.identity,now,control.policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/governance');
 N(auth.mask.includes('fields')&&auth.mask.includes('canonical'),'AUTHORIZATION_DENIED');
 const query=(collection,filters=[])=>{const result=[];let cursor;for(let page=0;page<10;page++){
  const rows=db.query({collection,filters,limit:20,order:[{field:'__name__',direction:'ASCENDING'}],...(cursor?{cursor:[cursor]}:{})});result.push(...rows.map(r=>get(r.path)));if(rows.length<20)return result;
  N(page<9,'SCOPE_TOO_LARGE');cursor=new F.DocumentReference('projects/'+o.config.projectId+'/databases/(default)/documents/'+(f4DevBoundary_().root?f4DevBoundary_().root+'/':'')+rows.at(-1).path);
 }return result;};
 // Cache each link/role/person/term lookup once per history query (zero redundant reads).
 const linkCache=new Map(),roleCache=new Map(),personCache=new Map(),termCache=new Map(),boardMap=new Map();
 const getLink=id=>{if(!linkCache.has(id))linkCache.set(id,id?get('memberLinks/'+id):null);return linkCache.get(id);};
 const getRole=id=>{if(!roleCache.has(id))roleCache.set(id,id?get('memberRoleCatalog/'+id):null);return roleCache.get(id);};
 const getPerson=id=>{if(!personCache.has(id))personCache.set(id,id?get('memberIdentities/'+id):null);return personCache.get(id);};
 const getTerm=id=>{if(!termCache.has(id))termCache.set(id,id?get('memberGovernanceTerms/'+id):null);return termCache.get(id);};
 const govDrafts=get('institutionalGovernanceDrafts/current');
 const govRecords=Array.isArray(govDrafts?.records)?govDrafts.records:[];
 const changeLabels={
  DIRECTOR_APPOINTMENT:'Nomeação de diretor',
  ADVISOR_APPOINTMENT:'Nomeação de assessor',
  ORDINARY_EXTENSION:'Prorrogação ordinária',
  EXTRAORDINARY_EXTENSION:'Prorrogação extraordinária',
  VOLUNTARY_EXIT:'Saída voluntária',
  ADMINISTRATIVE_DISMISSAL:'Dispensa administrativa',
  ADVISOR_END:'Encerramento de assessoria',
  TEMPORARY_OFFICE:'Criação de cargo temporário'
 };
 const boards=query('memberGovernanceBoards');
 for(const b of boards)boardMap.set(b.id,b);
 const records=boards.map(board=>{
  const head=get('memberBoardHeads/'+board.id);N(head&&Array.isArray(head.paths),'SCHEMA_INVALID');
  const rawBoardTerms=head.paths.filter(p=>p.startsWith('memberGovernanceBoardTerms/')).map(p=>get(p)).filter(Boolean);
  const terms=rawBoardTerms.map(r=>({associationId:r.id,startDate:r.startDate,endDate:r.endDate,term:getTerm(r.idTermo)})).map(r=>({associationId:r.associationId,startDate:r.startDate,endDate:r.endDate,id:r.term?.id,name:r.term?.name||r.term?.id}));
  const rawFunctions=query('memberFunctions',[{field:'idDiretoria',op:'EQUAL',value:board.id}]);f4MemberOccupations_().validate(rawFunctions);
  const fnDtoById=new Map();
  const functions=rawFunctions.map(f=>{
   const role=getRole(f.idCargo),person=getPerson(f.idPessoa);N(role&&person,'SCHEMA_INVALID');
   const dto={...(f4MemberOccupations_().modern(f)?{occupationId:f.occupationId,cancelled:f.cancelled,termId:f.idTermo}:{}),personId:f.idPessoa,name:person.displayName,functionId:f.id,linkId:f.idVinculo,roleId:f.idCargo,roleName:role.name||f.idCargo,roleKey:role.roleKey,group:role.group,scopeKey:f.scopeKey,startDate:f.startDate,endDate:f.endDateReal||f.endDatePlanned,endDatePlanned:f.endDatePlanned||null,endDateReal:f.endDateReal||null,revision:f.revision};
   fnDtoById.set(f.id,dto);
   return dto;
  });
  const consolidated=Cons.consolidate({
   functions:rawFunctions,
   getLink,
   getBoard:bid=>boardMap.get(bid)||get('memberGovernanceBoards/'+bid),
   getTerm,
   getRole,
   boardTerms:rawBoardTerms,
   now
  });
  const occupations=consolidated.map(ex=>{
   const person=getPerson(ex.personId);
   const activeDtos=ex.activeSegments.map(s=>fnDtoById.get(s.id)).filter(Boolean);
   const cancelledDtos=ex.cancelledSegments.map(s=>fnDtoById.get(s.id)).filter(Boolean);
   return {
    occupationId:ex.occupationId,
    explicit:ex.explicit,
    sourceKind:ex.sourceKind,
    personId:ex.personId,
    name:person?.displayName||ex.personId,
    roleId:ex.roleId,
    roleName:ex.roleName||ex.roleId,
    roleKey:ex.roleKey,
    group:ex.group,
    scopeKey:ex.scopeKey,
    startDate:ex.startDate,
    endDate:ex.endDate,
    endDatePlanned:ex.endDatePlanned,
    endDateReal:ex.endDateReal,
    endKind:ex.endKind,
    duration:ex.duration,
    status:ex.status,
    hasTransitionalExtension:ex.hasTransitionalExtension,
    ...(ex.transition?{transition:ex.transition}:{}),
    segmentIds:[...ex.activeSegments,...ex.cancelledSegments].map(s=>s.id),
    segments:[...activeDtos,...cancelledDtos],
    cancelledSegments:cancelledDtos
   };
  });
  // Authorized, strictly non-disciplinary composition changes (filtered in Core; zero free-text reasons).
  // Clearly distinguishes enacted act date (from enactment.at in Cuiabá) from effective date and resulting period.
  const civilDateOf=ms=>Number.isFinite(ms)&&ms>0?Utilities.formatDate(new Date(ms),'America/Cuiaba','yyyy-MM-dd'):null;
  const occByFnId=new Map();
  for(const ex of occupations){for(const sid of ex.segmentIds)occByFnId.set(sid,ex);}
  const changes=[];
  const coveredKeys=new Set();
  const canCheckReadable=typeof f4InstitutionalDocumentManagement_==='function';
  for(const rec of govRecords){
   if(rec?.kind!=='BOARD_PROCEDURE')continue;
   const p=rec.procedure;
   if(!p||p.boardId!==board.id||p.state==='CANCELLED'||p.enactment?.state!=='ENACTED')continue;
   if(!Cons.NON_DISCIPLINARY_HISTORY_TYPES.has(p.type))continue;
   if(canCheckReadable&&!f4InstitutionalDocumentManagement_().readable(get,o,rec,auth))continue;
   const t=p.target||{};
   const isExt=p.type==='ORDINARY_EXTENSION'||p.type==='EXTRAORDINARY_EXTENSION';
   const isExit=p.type==='VOLUNTARY_EXIT'||p.type==='ADMINISTRATIVE_DISMISSAL'||p.type==='ADVISOR_END';
   const fnId=t.functionId||p.enactment?.functionId||null;
   const fnObj=fnId?fnDtoById.get(fnId):null;
   const occ=fnId?occByFnId.get(fnId):null;
   const roleObj=t.roleId?getRole(t.roleId):(p.enactment?.roleId?getRole(p.enactment.roleId):(fnObj?getRole(fnObj.roleId):null));
   const personObj=t.personId?getPerson(t.personId):null;
   const enactedDate=civilDateOf(p.enactment?.at);
   const effectiveStartDate=(isExt||isExit)?(occ?.startDate||fnObj?.startDate||null):(t.startDate||fnObj?.startDate||null);
   const effectiveEndDate=t.endDate||fnObj?.endDate||null;
   const effectiveDate=(isExt||isExit)?effectiveEndDate:effectiveStartDate;
   const resultingPeriod=(effectiveStartDate||effectiveEndDate)?{startDate:effectiveStartDate,endDate:effectiveEndDate}:null;
   const changeDate=enactedDate||effectiveDate;
   if(!changeDate)continue;
   const personName=personObj?.displayName||null;
   const roleName=roleObj?.name||t.roleName||fnObj?.roleName||roleObj?.roleKey||'Cargo';
   const roleKey=roleObj?.roleKey||fnObj?.roleKey||'DIRETOR_TEMPORARIO';
   const group=roleObj?.group||fnObj?.group||'DIRETORIA';
   const scopeKey=roleObj?.scopeKey||fnObj?.scopeKey||null;
   changes.push({date:changeDate,enactedDate,effectiveDate,resultingPeriod,kind:p.type,label:changeLabels[p.type]||p.type,roleName,roleKey,group,scopeKey,personName,source:'PROCEDURE'});
   if(t.personId&&roleKey&&effectiveDate){
    if(isExit){
     coveredKeys.add('EXIT|'+t.personId+'|'+roleKey+'|'+effectiveDate);
     coveredKeys.add('SCHEDULED_EXIT|'+t.personId+'|'+roleKey+'|'+effectiveDate);
    }else if(!isExt){
     coveredKeys.add('ENTRY|'+t.personId+'|'+roleKey+'|'+effectiveDate);
    }
   }
  }
  for(const ex of occupations){
   if(ex.startDate>board.startDate){
    const k='ENTRY|'+ex.personId+'|'+ex.roleKey+'|'+ex.startDate;
    if(!coveredKeys.has(k)){
     changes.push({date:ex.startDate,enactedDate:null,effectiveDate:ex.startDate,resultingPeriod:{startDate:ex.startDate,endDate:ex.endDate},kind:'ENTRY',label:'Entrada no exercício',roleName:ex.roleName,roleKey:ex.roleKey,group:ex.group,scopeKey:ex.scopeKey,personName:ex.name,source:'RECORD_DATE'});
    }
   }
   if(ex.endKind==='REALIZED'&&ex.endDate&&ex.endDate<board.endDate){
    const k='EXIT|'+ex.personId+'|'+ex.roleKey+'|'+ex.endDate;
    if(!coveredKeys.has(k)){
     changes.push({date:ex.endDate,enactedDate:null,effectiveDate:ex.endDate,resultingPeriod:{startDate:ex.startDate,endDate:ex.endDate},kind:'EXIT',label:'Encerramento do exercício',roleName:ex.roleName,roleKey:ex.roleKey,group:ex.group,scopeKey:ex.scopeKey,personName:ex.name,source:'RECORD_DATE'});
    }
   }else if(ex.endKind==='SCHEDULED'&&ex.endDate&&ex.endDate<board.endDate){
    const k='SCHEDULED_EXIT|'+ex.personId+'|'+ex.roleKey+'|'+ex.endDate;
    if(!coveredKeys.has(k)){
     changes.push({date:ex.endDate,enactedDate:null,effectiveDate:ex.endDate,resultingPeriod:{startDate:ex.startDate,endDate:ex.endDate},kind:'SCHEDULED_EXIT',label:'Encerramento definido do exercício',roleName:ex.roleName,roleKey:ex.roleKey,group:ex.group,scopeKey:ex.scopeKey,personName:ex.name,source:'RECORD_DATE'});
    }
   }
  }
  changes.sort((a,b)=>String(a.date||'').localeCompare(String(b.date||''))||String(a.effectiveDate||'').localeCompare(String(b.effectiveDate||''))||String(a.kind).localeCompare(String(b.kind))||String(a.roleName||'').localeCompare(String(b.roleName||'')));
  const metadata=get('memberBoardDocumentaryMetadata/'+board.id);
  // Optional enrichment is accepted only as an explicitly verified source-bound
  // record. It cannot create boards, appointments, dates, votes or permissions.
  const verified=metadata?.schemaVersion==='board-documentary-metadata-v1'&&metadata.boardId===board.id&&metadata.boardRevision===board.revision&&metadata.verification==='VERIFIED'&&/^[a-f0-9]{64}$/.test(metadata.sourceHash||'');
  const start=C.civilStart(board.startDate),end=C.civilStart(C.nextDay(board.endDate));
  const directorOccs=occupations.filter(x=>x.group==='DIRETORIA');
  const advisorOccs=occupations.filter(x=>x.group==='ASSESSORIA');
  return {
   id:board.id,
   name:board.name,
   startDate:board.startDate,
   endDate:board.endDate,
   revision:board.revision,
   status:now<start?'PLANNED':now>=end?'ENDED':'CURRENT',
   slogan:verified?metadata.slogan||null:null,
   documents:verified?(metadata.documents||[]).filter(d=>['PLAN','GOALS','INSTITUTIONAL_FILE'].includes(d.kind)&&/^https:\/\/drive.google.com\/file\/d\/[A-Za-z0-9_-]+\/view$/.test(d.url)&&/^[a-f0-9]{64}$/.test(d.sha256)):[],
   directors:new Set(directorOccs.map(x=>x.personId)).size,
   advisors:new Set(advisorOccs.map(x=>x.personId)).size,
   directorExercises:directorOccs.length,
   advisorExercises:advisorOccs.length,
   totalExercises:occupations.length,
   presidents:[...new Set(directorOccs.filter(x=>x.roleKey==='PRESIDENTE').map(x=>x.name))],
   functions,
   occupations,
   terms,
   regimentoTransition:Cons.regimentoTransitionForBoard(board),
   compositionChanges:changes,
   issues:verified?[]:['Enriquecimento documental ainda não vinculado à gestão canônica.']
  };
 }).sort((a,b)=>a.startDate.localeCompare(b.startDate)||a.id.localeCompare(b.id));
 return {schemaVersion:'board-history-v1',asOf:new Date(now).toISOString(),validUntil:auth.validUntil,records,notice:'Somente gestões canônicas cadastradas. Ausência documental não equivale a inexistência histórica.'};
}
