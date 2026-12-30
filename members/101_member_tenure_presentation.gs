// Read-only presentation & continuous-exercise consolidation shared by
// member views (/members/own, people directory), board competencies, and
// board history. Never mutates sources, grants access, or replaces
// operational occupation identities in members/109_member_occupations.gs.
function f4MemberTenureConsolidation_(){
 const C=f4Core_(),O=f4MemberOccupations_();
 const NON_DISCIPLINARY_HISTORY_TYPES=new Set([
  'DIRECTOR_APPOINTMENT','ADVISOR_APPOINTMENT','ORDINARY_EXTENSION','EXTRAORDINARY_EXTENSION',
  'VOLUNTARY_EXIT','ADMINISTRATIVE_DISMISSAL','ADVISOR_END','TEMPORARY_OFFICE'
 ]);
 const phase=(start,end,now)=>now<C.civilStart(start)?'FUTURE':end&&now>=C.civilStart(C.nextDay(end))?'ENDED':'CURRENT';
 const measure=(start,end)=>{
  if(!start||!end||end<start)return null;
  if(typeof f4MemberBoardEffects_==='function'){
   const m=f4MemberBoardEffects_().measureSpan(start,end);
   return {months:m.wholeMonths,residualDays:m.residualDays,totalDays:m.totalDays};
  }
  const totalDays=Math.round((C.civilStart(C.nextDay(end))-C.civilStart(start))/86400000);
  return {months:Math.floor(totalDays/30.4375),residualDays:0,totalDays};
 };
 // Verified importer partitions one VIGENCIAS_FUNCOES row as
 // source.ID_VIGENCIA + '_' + term.ID_SEMESTRE_DIRETORIA for both DIRETORIA and ASSESSORIA.
 // Accept that lineage only with matching role group, exact canonical references,
 // unique board-term relation, valid member link owner, and in-bounds dates.
 function legacyLineage(f,ctx){
  if(!f||!f.idTermo||f.origin!=='VIGENCIAS_FUNCOES')return null;
  const role=ctx.getRole(f.idCargo);
  if(!role||!['DIRETORIA','ASSESSORIA'].includes(role.group))return null;
  const expectedPrefix=role.group==='DIRETORIA'?'DIRETORIA':'ASSESSORIA';
  const re=new RegExp('^VIG-LEG-'+expectedPrefix+'-\\d+_SD_\\d{4}_[12]$');
  const suffix='_'+f.idTermo;
  if(!re.test(f.id)||!f.id.endsWith(suffix))return null;
  const t=ctx.getTerm(f.idTermo),b=ctx.getBoard(f.idDiretoria),l=ctx.getLink(f.idVinculo);
  const rels=ctx.boardTerms.filter(r=>r.idDiretoria===f.idDiretoria&&r.idTermo===f.idTermo);
  const end=f.endDateReal||f.endDatePlanned;
  if(!t||!b||!l||l.idPessoa!==f.idPessoa||rels.length!==1||!end)return null;
  if(f.startDate<t.startDate||end>t.endDate||f.startDate<b.startDate||end>b.endDate||f.startDate<rels[0].startDate||end>rels[0].endDate)return null;
  return f.id.slice(0,-suffix.length);
 }
 function regimentoTransitionForBoard(board){
  if(!board||board.id!=='2026-2027'||board.startDate!=='2026-05-19')return null;
  if(board.endDate==='2027-05-18'){
   return {applicable:true,applied:false,documentedBoardEndDate:'2027-05-18',regimentalEndDate:'2027-05-31',verificationDate:'2027-05-18',transitionalWindowStart:'2027-05-19',transitionalWindowEnd:'2027-05-31',transitionalDays:13,countTransitionalDaysInLimit:false};
  }
  if(board.endDate==='2027-05-31'){
   return {applicable:true,applied:true,documentedBoardEndDate:'2027-05-31',regimentalEndDate:'2027-05-31',verificationDate:'2027-05-18',transitionalWindowStart:'2027-05-19',transitionalWindowEnd:'2027-05-31',transitionalDays:13,countTransitionalDaysInLimit:false};
  }
  return null;
 }
 function exerciseTransition(board,role,endDate,endKind,hasTransitionalExtension){
  const tr=regimentoTransitionForBoard(board);
  if(!tr)return null;
  if(!tr.applied&&role?.group==='DIRETORIA'&&endKind==='PLANNED'&&endDate==='2027-05-18'){
   return {eligibleByDate:true,applied:false,verificationDate:tr.verificationDate,regimentalEndDate:tr.regimentalEndDate};
  }
  if(tr.applied&&hasTransitionalExtension){
   return {eligibleByDate:true,applied:true,verificationDate:tr.verificationDate,regimentalEndDate:tr.regimentalEndDate,transitionalDays:tr.transitionalDays};
  }
  return null;
 }
 function consolidate(params){
  const {functions,getLink,getBoard,getTerm,getRole,boardTerms,now,currentIds}=params;
  const ctx={getLink,getBoard,getTerm,getRole,boardTerms:boardTerms||[]};
  O.validate(functions);
  const byId=new Map(functions.map(f=>[f.id,f]));
  const cancelledByOcc=new Map();
  for(const f of functions){
   if(O.modern(f)&&f.cancelled===true){
    if(!cancelledByOcc.has(f.occupationId))cancelledByOcc.set(f.occupationId,[]);
    cancelledByOcc.get(f.occupationId).push(f);
   }
  }
  const activeFns=functions.filter(O.active);
  const buckets=new Map();
  for(const f of activeFns){
   let source;
   if(O.modern(f)){
    // Follow the validated anchor's documentary lineage (supports May/2027
    // v1 sem1 + v3 anchor sem2 + v4 transition while keeping independent
    // BOARD_PROCEDURE appointments strictly separated).
    const anchor=byId.get(f.occupationId);
    const anchorLin=anchor?legacyLineage(anchor,ctx):null;
    source=anchorLin?'LIN:'+anchorLin:'OCC:'+f.occupationId;
   }else{
    const lin=legacyLineage(f,ctx);
    source=lin?'LIN:'+lin:'IND:'+f.id;
   }
   const key=JSON.stringify([source,f.idPessoa,f.idVinculo,f.idCargo,f.scopeKey,f.idDiretoria]);
   if(!buckets.has(key))buckets.set(key,[]);
   buckets.get(key).push(f);
  }
  const exercises=[];
  function emit(group){
   const first=group[0],last=group[group.length-1];
   const role=getRole(first.idCargo),board=getBoard(first.idDiretoria);
   const endDatePlanned=last.endDatePlanned||null,endDateReal=last.endDateReal||null;
   const endDate=endDateReal||endDatePlanned||null;
   const periodPhase=phase(first.startDate,endDate,now);
   const endKind=periodPhase==='ENDED'?'REALIZED':(endDateReal?'SCHEDULED':'PLANNED');
   const isCurrent=currentIds?group.some(f=>currentIds.has(f.id)):false;
   const status=currentIds?(isCurrent?'CURRENT':periodPhase==='CURRENT'?'INACTIVE':periodPhase):periodPhase;
   const hasModern=group.some(f=>O.modern(f));
   const hasTransitionalExtension=group.some(f=>f.origin==='REGIMENTO_TRANSICAO_2026_2027');
   const occIds=[...new Set(group.filter(f=>O.modern(f)).map(f=>f.occupationId))];
   const cancelledSegments=occIds.flatMap(oid=>cancelledByOcc.get(oid)||[]).sort((a,b)=>a.startDate.localeCompare(b.startDate)||a.id.localeCompare(b.id));
   const canonicalOcc=occIds.length===1?occIds[0]:null;
   exercises.push({
    id:first.id,
    occupationId:canonicalOcc||first.id,
    explicit:group.every(f=>O.modern(f)),
    sourceKind:hasModern?'CANONICAL_OCCUPATION':group.length>1?'DOCUMENTED_SOURCE_PARTITION':'INDIVIDUAL_RECORD',
    personId:first.idPessoa,
    idVinculo:first.idVinculo,
    roleId:first.idCargo,
    roleKey:role.roleKey,
    roleName:role.name||null,
    group:role.group,
    scopeKey:first.scopeKey,
    idDiretoria:first.idDiretoria,
    boardName:board.name,
    boardStartDate:board.startDate,
    boardEndDate:board.endDate,
    startDate:first.startDate,
    endDate,
    endDatePlanned,
    endDateReal,
    endKind,
    duration:measure(first.startDate,endDate),
    status,
    hasTransitionalExtension,
    transition:exerciseTransition(board,role,endDate,endKind,hasTransitionalExtension),
    activeSegments:group,
    cancelledSegments
   });
  }
  for(const group of buckets.values()){
   group.sort((a,b)=>a.startDate.localeCompare(b.startDate)||a.id.localeCompare(b.id));
   let run=[];
   for(const f of group){
    const prev=run[run.length-1];
    const modernCont=prev&&!prev.endDateReal&&O.modern(prev)&&O.modern(f)&&prev.occupationId===f.occupationId&&C.nextDay(prev.endDatePlanned)===f.startDate;
    const termBoundary=prev&&!prev.endDateReal&&prev.idTermo&&f.idTermo&&prev.idTermo!==f.idTermo&&prev.endDatePlanned===getTerm(prev.idTermo)?.endDate&&f.startDate===getTerm(f.idTermo)?.startDate&&C.nextDay(prev.endDatePlanned)===f.startDate&&(!O.modern(f)||f.id===f.occupationId);
    const consecutive=modernCont||termBoundary;
    if(prev&&!consecutive){emit(run);run=[];}
    run.push(f);
   }
   if(run.length)emit(run);
  }
  return exercises;
 }
 return {NON_DISCIPLINARY_HISTORY_TYPES,phase,measure,legacyLineage,regimentoTransitionForBoard,exerciseTransition,consolidate};
}
function f4MemberTenurePresentation_(d,id,derived,now){
 const C=f4Core_(),Cons=f4MemberTenureConsolidation_();
 const rows=col=>Object.entries(d).filter(([p,v])=>p.startsWith(col+'/')&&(!v.idPessoa||v.idPessoa===id)).map(([,v])=>v);
 const current=new Set(derived.currentFunctions.map(f=>f.idVigencia));
 const exercises=Cons.consolidate({
  functions:rows('memberFunctions'),
  getLink:lid=>d['memberLinks/'+lid],
  getBoard:bid=>d['memberGovernanceBoards/'+bid],
  getTerm:tid=>d['memberGovernanceTerms/'+tid],
  getRole:rid=>d['memberRoleCatalog/'+rid],
  boardTerms:rows('memberGovernanceBoardTerms'),
  now,
  currentIds:current
 });
 const tenures=exercises.map(ex=>({
  id:ex.id,
  idVinculo:ex.idVinculo,
  roleKey:ex.roleKey,
  ...(ex.roleName?{roleName:ex.roleName}:{}),
  group:ex.group,
  scopeKey:ex.scopeKey,
  idDiretoria:ex.idDiretoria,
  boardName:ex.boardName,
  boardStartDate:ex.boardStartDate,
  boardEndDate:ex.boardEndDate,
  startDate:ex.startDate,
  endDate:ex.endDate,
  endDatePlanned:ex.endDatePlanned,
  endDateReal:ex.endDateReal,
  endKind:ex.endKind,
  duration:ex.duration,
  status:ex.status,
  sourceKind:ex.sourceKind,
  ...(ex.transition?{transition:ex.transition}:{}),
  segments:ex.activeSegments.map(f=>({
   idVigencia:f.id,
   idTermo:f.idTermo,
   startDate:f.startDate,
   endDate:f.endDateReal||f.endDatePlanned||null,
   status:Cons.phase(f.startDate,f.endDateReal||f.endDatePlanned,now),
   revision:f.revision
  }))
 })).sort((a,b)=>b.startDate.localeCompare(a.startDate)||a.id.localeCompare(b.id));
 const links=rows('memberLinks').map(v=>{
  const periodStatus=Cons.phase(v.startDate,v.endDate,now);
  return {id:v.id,type:v.type,startDate:v.startDate,endDate:v.endDate,status:periodStatus,state:periodStatus==='CURRENT'?derived.state.state:null};
 }).sort((a,b)=>b.startDate.localeCompare(a.startDate)||a.id.localeCompare(b.id));
 return {schemaVersion:'member-tenure-presentation-v1',asOf:new Date(now).toISOString(),links,tenures};
}
