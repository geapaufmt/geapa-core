// Planning-only normative transition, future board calendar, temporary offices,
// and electoral eligibility evaluation for the GEAPA Regimento approved on
// 26/11/2026 (Onda 2B.0 preparation).
// Strictly read-only / planning-only: NEVER writes, NEVER enables commands,
// NEVER creates m1-memberFunctions-v4 records, NEVER alters authorization,
// grants, schedules, or active tenures. Activation requires Onda 2B.1/2B.2.

function f4BoardTransitionCalendar_(){return f4MemberBoardEffects_();}

function f4BoardEligibility_(){
 const C=f4Core_(),N=C.need,Cal=f4BoardTransitionCalendar_();
 const FORBIDDEN_ELIG_KEYS=['rga','academicReference','attachments','attachmentRef','cpf','evidenceType','evidenceReference','evidenceNote','justification','medicalInfo'];
 function assertNoForbiddenKeys(node,depth=0){
  if(!node||typeof node!=='object'||depth>6)return;
  if(Array.isArray(node)){for(const item of node)assertNoForbiddenKeys(item,depth+1);return;}
  for(const k of Object.keys(node)){
   N(!FORBIDDEN_ELIG_KEYS.includes(k),'COMMAND_PAYLOAD_INVALID');
   assertNoForbiddenKeys(node[k],depth+1);
  }
 }
 function validateAcademicPosition(pos){
  N(typeof pos==='object'&&!Array.isArray(pos),'COMMAND_PAYLOAD_INVALID');
  C.exact(pos,['schemaVersion','referencePeriod','calculatedSemester','calculationReliable','deferredCorrection','pendingContestation','regularEnrollmentVerified']);
  N(pos.schemaVersion==='camp07-academic-position-v1'&&typeof pos.referencePeriod==='string'&&pos.referencePeriod.trim().length>0&&typeof pos.calculationReliable==='boolean'&&typeof pos.pendingContestation==='boolean'&&typeof pos.regularEnrollmentVerified==='boolean','COMMAND_PAYLOAD_INVALID');
  N(pos.calculatedSemester===null||(Number.isInteger(pos.calculatedSemester)&&pos.calculatedSemester>=1&&pos.calculatedSemester<=20),'COMMAND_PAYLOAD_INVALID');
  if(pos.deferredCorrection!==null){
   C.exact(pos.deferredCorrection,['correctedSemester','referencePeriod','approvedAt','decisionRef']);
   N(Number.isInteger(pos.deferredCorrection.correctedSemester)&&pos.deferredCorrection.correctedSemester>=1&&pos.deferredCorrection.correctedSemester<=20&&typeof pos.deferredCorrection.referencePeriod==='string'&&pos.deferredCorrection.referencePeriod.trim().length>0&&C.id(pos.deferredCorrection.decisionRef),'COMMAND_PAYLOAD_INVALID');
  }
 }
 function evaluateElectoralEligibility(get,input){
  N(input&&typeof input==='object'&&C.id(input.personId)&&['PRESIDENTE','VICE_PRESIDENTE'].includes(input.roleKey),'COMMAND_PAYLOAD_INVALID');
  assertNoForbiddenKeys(input);
  const now=Number.isSafeInteger(input.now)?input.now:Date.now();
  const cutoffDate=input.cutoffDate||input.posseDate||new Date(now-4*3600000).toISOString().slice(0,10);
  C.civilStart(cutoffDate);
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=f4MemberAuthz_().load(get,input.personId,authority),M=loaded.M,d=loaded.d;
  const derived=M.derive(d,input.personId,loaded.h.revision,now);
  const links=M.rows(d,'memberLinks'),functions=M.rows(d,'memberFunctions'),events=M.rows(d,'memberEvents');
  const profile=d['memberPrivateProfiles/'+input.personId]||null;
  const reasons=[],ambiguityNotices=[];

  // Resolve CAMP-07 academic position contract strictly via real producer/adapter (zero duplication, zero PII).
  let pos=null,academicEvaluationSource=null;
  N(!(input.academicEvaluation!==undefined&&input.academicEvaluation!==null&&input.academicPosition!==undefined&&input.academicPosition!==null),'COMMAND_PAYLOAD_INVALID');
  if(input.academicEvaluation!==undefined&&input.academicEvaluation!==null){
   const ev=input.academicEvaluation;
   N(typeof ev==='object'&&!Array.isArray(ev)&&ev.schemaVersion==='academic-semester-evaluation-v1','COMMAND_PAYLOAD_INVALID');
   N(ev.personId===input.personId&&ev.referenceDate===cutoffDate&&ev.isRegularEnrollmentProof===false,'COMMAND_PAYLOAD_INVALID');
   N(typeof f4AcademicPeriod_==='function','RECONCILIATION_REQUIRED');
   pos=f4AcademicPeriod_().toCamp07AcademicPosition(ev,{regularEnrollmentVerified:input.regularEnrollmentVerified===true});
   academicEvaluationSource='SUPPLIED_EVALUATION_ADAPTED';
  }else if(input.academicPosition!==undefined&&input.academicPosition!==null){
   pos=input.academicPosition;
   academicEvaluationSource='SUPPLIED_POSITION';
  }else if(input.useAcademicPeriodProducer===true){
   N(typeof f4AcademicPeriod_==='function','RECONCILIATION_REQUIRED');
   const ev=f4AcademicPeriod_().evaluate(get,input.personId,{referenceDate:cutoffDate,now});
   pos=f4AcademicPeriod_().toCamp07AcademicPosition(ev,{regularEnrollmentVerified:input.regularEnrollmentVerified===true});
   academicEvaluationSource='PRODUCER_DIRECT';
  }
  if(pos!==null){
   validateAcademicPosition(pos);
  }

  // 1. Active MEMBRO_EFETIVO check
  const effectiveLinkActive=!derived.state.blocked&&derived.state.state==='MEMBRO_EFETIVO'&&links.some(l=>l.type==='MEMBRO_EFETIVO'&&l.startDate<=cutoffDate&&(!l.endDate||l.endDate>=cutoffDate));
  if(!effectiveLinkActive)reasons.push({code:'MEMBER_NOT_ELIGIBLE',message:'Elegibilidade exige vínculo vigente como membro efetivo.'});

  // 2. Agronomia course check + separate regular enrollment verification (NEVER defaults to true!)
  const courseIds=input.basis?.agronomyCourseIds;
  const explicitCourseId=typeof input.courseId==='string'?input.courseId:(profile?.courseId||null);
  const courseIdOk=Boolean(Array.isArray(courseIds)&&courseIds.length&&explicitCourseId&&courseIds.includes(explicitCourseId));
  const regularEnrollmentOk=pos?pos.regularEnrollmentVerified===true:input.regularEnrollmentVerified===true;
  const courseOk=courseIdOk&&regularEnrollmentOk;
  if(!courseOk)reasons.push({code:'AGRONOMY_COURSE_REQUIRED',message:'Elegibilidade para a Diretoria exige matrícula regular comprovada no curso de Agronomia.'});

  // 3. Minimum 6 calendar months in GEAPA (union of MEMBRO_INGRESSANTE + MEMBRO_EFETIVO up to cutoffDate)
  const membershipSpans=links.filter(l=>['MEMBRO_INGRESSANTE','MEMBRO_EFETIVO'].includes(l.type)&&l.startDate<=cutoffDate).map(l=>[l.startDate,!l.endDate||l.endDate>cutoffDate?cutoffDate:l.endDate]);
  const mergedSpans=Cal.mergeSpans(membershipSpans);
  const geapaUnion=Cal.measureUnion(membershipSpans);
  const hasMembershipGap=mergedSpans.length>1;
  const geapaElapsedMonthsSinceFirstIngress=mergedSpans.length?Cal.measureSpan(mergedSpans[0][0],cutoffDate).exactMonths:0;
  const lastSpan=mergedSpans.length?mergedSpans[mergedSpans.length-1]:null;
  const geapaContinuousMonths=(lastSpan&&lastSpan[1]===cutoffDate)?Cal.measureSpan(lastSpan[0],lastSpan[1]).exactMonths:0;
  const hasSixMonthsInGeapa=geapaUnion.exactMonths+1e-9>=6;
  const reentryContinuityAmbiguous=hasSixMonthsInGeapa&&hasMembershipGap&&(geapaContinuousMonths+1e-9<6);
  if(!hasSixMonthsInGeapa)reasons.push({code:'GEAPA_TENURE_BELOW_6_MONTHS',message:'Requisito de pelo menos 6 meses de participação ativa no GEAPA não atingido até '+cutoffDate+'.'});
  if(reentryContinuityAmbiguous)ambiguityNotices.push('GEAPA_TENURE_REENTRY_CONTINUITY_AMBIGUOUS');

  // 4. Academic semester (1st to 7th) — Decisão 09 + interface CAMP-07 (NEVER infer from RGA here)
  let effectiveSemester=null,semesterSource=null,semesterOk=false,reviewRequired=false,calculatedWithin1to7=null;
  const calendarUnresolved=Boolean(pos&&pos.referencePeriod==='CALENDAR_UNRESOLVED');
  const contestationPending=Boolean(pos&&pos.pendingContestation===true);
  if(pos){
   if(!calendarUnresolved&&pos.deferredCorrection&&pos.deferredCorrection.referencePeriod===pos.referencePeriod){
    effectiveSemester=pos.deferredCorrection.correctedSemester;
    semesterSource='DEFERRED_CONTESTATION';
   }else if(!calendarUnresolved&&pos.calculationReliable&&Number.isInteger(pos.calculatedSemester)){
    effectiveSemester=pos.calculatedSemester;
    semesterSource='CALCULATED_FROM_CAMP07';
   }
   if(contestationPending){
    reviewRequired=true;
    ambiguityNotices.push('ACADEMIC_SEMESTER_CONTESTATION_PENDING');
   }
  }else{
   const legacy=Number.isInteger(input.academicSemester)?input.academicSemester:(Number.isInteger(profile?.academicSemester)?profile.academicSemester:null);
   if(legacy!==null){effectiveSemester=legacy;semesterSource='EXPLICIT_DECLARED';}
  }

  let electoralDetermination=null;
  if(contestationPending){
   // Open contestation ALWAYS holds automated electoral approval/rejection pending review.
   calculatedWithin1to7=effectiveSemester!==null?(effectiveSemester>=1&&effectiveSemester<=7):null;
   semesterOk=false;
   reviewRequired=true;
  }else if(calendarUnresolved||effectiveSemester===null){
   reviewRequired=true;
   reasons.push({code:pos?'ACADEMIC_SEMESTER_REVIEW_REQUIRED':'ACADEMIC_SEMESTER_EVIDENCE_REQUIRED',message:'Semestre acadêmico (1º ao 7º) exige base confiável ou conferência humana; não é inferido nesta etapa.'});
   ambiguityNotices.push('ACADEMIC_SEMESTER_NOT_INFERRED_FROM_RGA');
  }else if(semesterSource==='CALCULATED_FROM_CAMP07'&&input.basis?.electoralCalculatedSemesterAccepted!==true){
   // Until the Board defines whether the calculated semester is ordinary electoral proof,
   // neither auto-approve nor permanently exclude a ticket solely from the estimate.
   calculatedWithin1to7=effectiveSemester>=1&&effectiveSemester<=7;
   semesterOk=false;
   reviewRequired=true;
   ambiguityNotices.push('ELECTORAL_SEMESTER_PROOF_RULE_PENDING_BOARD_DEFINITION');
  }else{
   if(effectiveSemester<1||effectiveSemester>7){
    reasons.push({code:'ACADEMIC_SEMESTER_OUT_OF_RANGE',message:'Candidatura restrita a discentes regularmente matriculados do 1º ao 7º semestre do curso.'});
   }else{
    semesterOk=true;
   }
  }

  // 5. Same-office re-election and same-ticket check
  const activeFns=functions.filter(f4MemberOccupations_().active);
  const sameOfficeHistory=activeFns.filter(f=>{
   const role=get('memberRoleCatalog/'+f.idCargo);
   return role?.roleKey===input.roleKey&&f.idDiretoria!==input.boardId;
  });
  const noSameOfficeReelection=sameOfficeHistory.length===0;
  if(!noSameOfficeReelection)reasons.push({code:'SAME_OFFICE_REELECTION_PROHIBITED',message:'Vedada a reeleição para o mesmo cargo eletivo ('+input.roleKey+').'});

  let sameTicketConflict=false;
  if(input.partnerPersonId&&C.id(input.partnerPersonId)){
   const partnerLoaded=f4MemberAuthz_().load(get,input.partnerPersonId,authority);
   const partnerBoards=new Set(partnerLoaded.M.rows(partnerLoaded.d,'memberFunctions').filter(f4MemberOccupations_().active).filter(f=>['PRESIDENTE','VICE_PRESIDENTE'].includes(get('memberRoleCatalog/'+f.idCargo)?.roleKey)).map(f=>f.idDiretoria));
   const ownElectedBoards=new Set(activeFns.filter(f=>['PRESIDENTE','VICE_PRESIDENTE'].includes(get('memberRoleCatalog/'+f.idCargo)?.roleKey)).map(f=>f.idDiretoria));
   sameTicketConflict=[...ownElectedBoards].some(b=>partnerBoards.has(b)&&b!==input.boardId);
   if(sameTicketConflict)reasons.push({code:'SAME_TICKET_REELECTION_PROHIBITED',message:'Vedada a reeleição da mesma chapa na composição subsequente.'});
  }

  // 6. 12-month ordinary balance on posseDate ONLY for PRESIDENTE (default countTransitionalDaysInLimit=false, Decisão 12)
  const posseDate=input.posseDate||cutoffDate;C.civilStart(posseDate);N(posseDate>=cutoffDate,'COMMAND_PAYLOAD_INVALID');
  const dayBeforePosse=new Date(C.civilStart(posseDate)-86400000).toISOString().slice(0,10);
  const priorFns=activeFns.filter(f=>f.startDate<=dayBeforePosse).map(f=>{
   const end=f.endDateReal||f.endDatePlanned;
   return {...f,endDateReal:end>dayBeforePosse?dayBeforePosse:end};
  });
  const balanceOnPosse=Cal.calendarTenure(get,priorFns,{events,countTransitionalDaysInLimit:false,...(input.basis?.transitionalPolicy||{})});
  let presidential12mOk=true;
  if(input.roleKey==='PRESIDENTE'){
   presidential12mOk=balanceOnPosse.ordinaryRemaining.exactMonths+1e-9>=12;
   if(!presidential12mOk)reasons.push({code:'PRESIDENTIAL_TENURE_INSUFFICIENT',message:'Saldo ordinário na posse ('+balanceOnPosse.ordinaryRemaining.months+'m '+balanceOnPosse.ordinaryRemaining.residualDays+'d) é inferior ao mínimo de 12 meses exigido para a Presidência (saldo extraordinário não é computado).'});
  }

  const manualBoardGate=Boolean(semesterSource==='CALCULATED_FROM_CAMP07'&&input.basis?.electoralCalculatedSemesterAccepted!==true&&reasons.length===0)||Boolean(contestationPending&&reasons.length===0)||Boolean(reentryContinuityAmbiguous&&reasons.length===0);
  if(reentryContinuityAmbiguous)reviewRequired=true;
  electoralDetermination=manualBoardGate?'MANUAL_BOARD_REVIEW_REQUIRED':(reasons.length===0?'ELIGIBLE':'INELIGIBLE');
  const eligible=manualBoardGate?null:reasons.length===0;

  return {
   planningOnly:true,
   eligible,
   electoralDetermination,
   reviewRequired,
   personId:input.personId,
   roleKey:input.roleKey,
   cutoffDate,
   reasons,
   checks:{
    effectiveLinkActive,
    courseIdOk,
    courseOk,
    regularEnrollmentVerified:regularEnrollmentOk,
    hasSixMonthsInGeapa,
    geapaParticipationMonths:geapaUnion.exactMonths,
    geapaContinuousMonths,
    geapaElapsedMonthsSinceFirstIngress,
    hasMembershipGap,
    semesterOk,
    academicSemester:effectiveSemester,
    semesterSource,
    academicEvaluationSource,
    calculatedWithin1to7,
    noSameOfficeReelection,
    sameTicketConflict,
    presidential12mRequired:input.roleKey==='PRESIDENTE',
    presidential12mOk,
    ordinaryRemainingOnPosse:balanceOnPosse.ordinaryRemaining,
    extraordinaryRemainingOnPosse:balanceOnPosse.extraordinaryRemaining,
    transitionalDaysCountedInLimit:balanceOnPosse.transitional.countInFutureBalance
   },
   ambiguityNotices
  };
 }

 // Art. 19, par. 4: ALL director positions (permanent or temporary) require active
 // MEMBRO_EFETIVO and regular enrollment in Agronomia. The 1st-7th semester rule
 // (Art. 28, par. 8) applies ONLY to electoral tickets (evaluateElectoralEligibility).
 function evaluateDirectorEligibility(get,input){
  N(input&&typeof input==='object'&&C.id(input.personId),'COMMAND_PAYLOAD_INVALID');
  assertNoForbiddenKeys(input);
  let pos=null;
  if(input.academicPosition!==undefined&&input.academicPosition!==null){
   pos=input.academicPosition;
   validateAcademicPosition(pos);
  }
  const now=Number.isSafeInteger(input.now)?input.now:Date.now();
  const cutoffDate=input.cutoffDate||new Date(now-4*3600000).toISOString().slice(0,10);
  C.civilStart(cutoffDate);
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const loaded=f4MemberAuthz_().load(get,input.personId,authority),M=loaded.M,d=loaded.d;
  const derived=M.derive(d,input.personId,loaded.h.revision,now);
  const links=M.rows(d,'memberLinks');
  const profile=d['memberPrivateProfiles/'+input.personId]||null;
  const reasons=[];
  const effectiveLinkActive=!derived.state.blocked&&derived.state.state==='MEMBRO_EFETIVO'&&links.some(l=>l.type==='MEMBRO_EFETIVO'&&l.startDate<=cutoffDate&&(!l.endDate||l.endDate>=cutoffDate));
  if(!effectiveLinkActive)reasons.push({code:'MEMBER_NOT_ELIGIBLE',message:'Cargo diretivo exige vínculo vigente como membro efetivo.'});
  const courseIds=input.basis?.agronomyCourseIds;
  const explicitCourseId=typeof input.courseId==='string'?input.courseId:(profile?.courseId||null);
  const courseIdOk=Boolean(Array.isArray(courseIds)&&courseIds.length&&explicitCourseId&&courseIds.includes(explicitCourseId));
  const regularEnrollmentOk=pos?pos.regularEnrollmentVerified===true:input.regularEnrollmentVerified===true;
  const courseOk=courseIdOk&&regularEnrollmentOk;
  if(!courseOk)reasons.push({code:'AGRONOMY_COURSE_REQUIRED',message:'Cargo diretivo exige matrícula regular comprovada no curso de Agronomia (sem inferência por RGA).'});
  return {
   planningOnly:true,
   scope:'DIRECTOR_OFFICE_ART_19_PAR_4',
   semesterRuleApplied:false,
   eligible:reasons.length===0,
   personId:input.personId,
   cutoffDate,
   reasons,
   checks:{effectiveLinkActive,courseIdOk,regularEnrollmentVerified:regularEnrollmentOk,courseOk}
  };
 }

 function evaluateVacancy(get,boardId,asOfDate,activeDirectors,vacancyDate=null,options={}){
  N(C.id(boardId),'COMMAND_PAYLOAD_INVALID');
  C.civilStart(asOfDate);
  const board=get('memberGovernanceBoards/'+boardId);
  N(board,'RESOURCE_NOT_FOUND');
  const directors=Array.isArray(activeDirectors)?activeDirectors:[];
  const hasPresident=directors.some(d=>d.boardId===boardId&&d.roleKey==='PRESIDENTE');
  const vice=directors.find(d=>d.boardId===boardId&&d.roleKey==='VICE_PRESIDENTE')||null;
  if(vacancyDate){C.civilStart(vacancyDate);N(vacancyDate<=asOfDate,'COMMAND_PAYLOAD_INVALID');}
  // Art. 26: up to 30 days to CALL the complementary election (not its election date).
  const callDeadline30d=vacancyDate?new Date(C.civilStart(vacancyDate)+30*86400000).toISOString().slice(0,10):null;
  const dateMissingNotice=!vacancyDate?['VACANCY_DATE_REQUIRED']:[];
  if(hasPresident)return {planningOnly:true,boardId,asOfDate,status:vice?'REGULAR':'VACANT_VICE_PRESIDENCY',presidencyVacant:false,vicePresidencyVacant:!vice,interimSubstitute:null,autoAssignedPresidency:false,complementaryElectionRequired:!vice,complementaryElectionDeadline:vice?null:callDeadline30d,complementaryElectionCallDeadline:vice?null:callDeadline30d,deadlineMeaning:'CALL_COMPLEMENTARY_ELECTION_MAX_30_DAYS',ambiguityNotices:vice?[]:dateMissingNotice};
  if(vice)return {planningOnly:true,boardId,asOfDate,status:'VACANT_PRESIDENCY_INTERIM_VICE',presidencyVacant:true,vicePresidencyVacant:false,interimSubstitute:{personId:vice.personId,roleKey:'VICE_PRESIDENTE',functionId:vice.idVigencia||null},autoAssignedPresidency:false,complementaryElectionRequired:true,complementaryElectionDeadline:callDeadline30d,complementaryElectionCallDeadline:callDeadline30d,deadlineMeaning:'CALL_COMPLEMENTARY_ELECTION_MAX_30_DAYS',ambiguityNotices:dateMissingNotice};

  // Decisão 10 (dual vacancy without Vice): 4-tier tie-breaker ranking:
  // 1) accumulatedDirectorDays DESC, 2) currentBoardInvestitureDate ASC,
  // 3) effectiveMembershipStartDate ASC, 4) tie -> formal deliberation.
  const remaining=directors.filter(d=>d.boardId===boardId&&!['PRESIDENTE','VICE_PRESIDENTE'].includes(d.roleKey));
  const metricsMap=options.directorMetrics||{};
  let evidenceIncomplete=false;
  const ranking=remaining.map(d=>{
   const m=metricsMap[d.personId]||{};
   let accDays=Number.isSafeInteger(m.accumulatedDirectorDays)?m.accumulatedDirectorDays:null;
   let boardInv=typeof m.currentBoardInvestitureDate==='string'?m.currentBoardInvestitureDate:(d.startDate||null);
   let effStart=typeof m.effectiveMembershipStartDate==='string'?m.effectiveMembershipStartDate:null;
   if((accDays===null||!effStart)&&get&&get('memberAggregateHeads/'+d.personId)){
    try{
     const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
     const loaded=f4MemberAuthz_().load(get,d.personId,authority);
     const fns=loaded.M.rows(loaded.d,'memberFunctions');
     const links=loaded.M.rows(loaded.d,'memberLinks');
     if(accDays===null)accDays=Cal.calendarTenure(get,fns,{countTransitionalDaysInLimit:false}).totalDays;
     if(!boardInv){const cur=fns.filter(f=>f.idDiretoria===boardId).sort((a,b)=>a.startDate.localeCompare(b.startDate))[0];boardInv=cur?cur.startDate:null;}
     if(!effStart){const ef=links.filter(l=>l.type==='MEMBRO_EFETIVO').sort((a,b)=>a.startDate.localeCompare(b.startDate))[0];effStart=ef?ef.startDate:null;}
    }catch{}
   }
   if(accDays===null||!boardInv||!effStart)evidenceIncomplete=true;
   return {personId:d.personId,roleKey:d.roleKey,functionId:d.idVigencia||null,accumulatedDirectorDays:accDays,currentBoardInvestitureDate:boardInv,effectiveMembershipStartDate:effStart};
  }).sort((a,b)=>{
   if((b.accumulatedDirectorDays??-1)!==(a.accumulatedDirectorDays??-1))return (b.accumulatedDirectorDays??-1)-(a.accumulatedDirectorDays??-1);
   const bi=(a.currentBoardInvestitureDate||'9999-99-99').localeCompare(b.currentBoardInvestitureDate||'9999-99-99');
   if(bi!==0)return bi;
   return (a.effectiveMembershipStartDate||'9999-99-99').localeCompare(b.effectiveMembershipStartDate||'9999-99-99');
  });
  const top=ranking[0]||null,second=ranking[1]||null;
  const persistentTie=Boolean(top&&second&&top.accumulatedDirectorDays===second.accumulatedDirectorDays&&top.currentBoardInvestitureDate===second.currentBoardInvestitureDate&&top.effectiveMembershipStartDate===second.effectiveMembershipStartDate);
  const formalized=options.seniorityRuleFormalized===true;
  const notices=[...dateMissingNotice];
  if(!formalized)notices.push('SENIORITY_CRITERION_AMBIGUOUS');
  if(evidenceIncomplete)notices.push('TENURE_EVIDENCE_REQUIRED');
  if(persistentTie)notices.push('TIE_REQUIRES_FORMAL_DELIBERATION');
  const canAssign=formalized&&!evidenceIncomplete&&!persistentTie&&Boolean(top);
  return {
   planningOnly:true,boardId,asOfDate,status:'VACANT_PRESIDENCY_AND_VICE',presidencyVacant:true,vicePresidencyVacant:true,
   interimSubstitute:canAssign?{personId:top.personId,roleKey:top.roleKey,functionId:top.functionId}:null,
   autoAssignedPresidency:canAssign,
   proposedSuccessionRanking:ranking,
   proposedInterimCandidate:(!evidenceIncomplete&&!persistentTie&&top)?{personId:top.personId,roleKey:top.roleKey,functionId:top.functionId}:null,
   requiresFormalDeliberation:Boolean(!ranking.length||persistentTie||evidenceIncomplete),
   formalizationStatus:formalized?'FORMALIZED':'PROPOSED_DEVELOPMENT_RULE',
   complementaryElectionRequired:true,complementaryElectionDeadline:callDeadline30d,complementaryElectionCallDeadline:callDeadline30d,deadlineMeaning:'CALL_COMPLEMENTARY_ELECTION_MAX_30_DAYS',
   ambiguityNotices:notices
  };
 }

 return {evaluateDirectorEligibility,evaluateElectoralEligibility,evaluateVacancy};
}

function f4BoardTransition2026_(){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),E=f4MemberBoardEffects_(),Cal=f4BoardTransitionCalendar_(),copy=v=>F.decode(F.encode(v)),hash=v=>C.hash(F.encode(v));
 const OLD_END='2027-05-18',TRANSITION_START='2027-05-19',TRANSITION_END='2027-05-31',ORIGIN='REGIMENTO_TRANSICAO_2026_2027';

 function verifyTransitionNorm(get,manifest,now){
  N(now>=C.civilStart('2026-11-26')&&manifest&&C.id(manifest.boardId)&&typeof manifest.normPath==='string'&&/^institutionalNormVersions\/[A-Za-z0-9_-]{1,80}$/.test(manifest.normPath)&&/^[a-f0-9]{64}$/.test(manifest.normHash||'')&&/^[a-f0-9]{64}$/.test(manifest.approvalHash||''),'TRANSITION_NORM_NOT_VERIFIED');
  const norm=get(manifest.normPath),approval=norm&&get('institutionalNormApprovals/'+norm.approvalRef);
  const recordDigest=norm?hash(norm):null;
  N(norm?.status==='CURRENT'&&recordDigest===manifest.normHash&&C.civilStart(norm.effectiveFrom)<=now&&approval?.active===true&&approval.normId===norm.id&&approval.immutableVersionRef===norm.immutableVersionRef&&hash(approval)===manifest.approvalHash,'TRANSITION_NORM_NOT_VERIFIED');
  // Distinguish original file SHA-256 from Firestore record hash (PEND-08).
  const recordedSourceFileSha=norm.sourceFileSha256||norm.sourceSha256||null;
  if(manifest.sourceFileSha256!==undefined||manifest.requireSourceFileHash===true){
   N(/^[a-f0-9]{64}$/.test(manifest.sourceFileSha256||'')&&recordedSourceFileSha===manifest.sourceFileSha256,'TRANSITION_NORM_NOT_VERIFIED');
   N(manifest.sourceFileSha256!==manifest.normHash,'TRANSITION_NORM_NOT_VERIFIED');
  }
  const normId=manifest.normPath.slice('institutionalNormVersions/'.length);
  if(typeof f4InstitutionalNormManagement_==='function'){
   const resolved=f4InstitutionalNormManagement_().resolveVersionStatus(get,normId,now);
   N(!resolved.superseded&&!resolved.revoked&&!resolved.replaced&&!resolved.future,'TRANSITION_NORM_NOT_VERIFIED');
   if(resolved.managedByInstrument)N(resolved.isCurrent===true&&resolved.approvalValid===true,'TRANSITION_NORM_NOT_VERIFIED');
  }
  let actDocumentVerified=false;
  if(manifest.actDocumentRef){
   const d=get('institutionalGovernanceDrafts/current')?.records?.find(r=>r.id===manifest.actDocumentRef);
   N(Boolean(d&&(d.minutes?.state==='ARCHIVED'||d.procedure?.enactment?.state==='ENACTED'||d.documentaryState==='ARCHIVED')),'TRANSITION_NORM_NOT_VERIFIED');
   actDocumentVerified=true;
  }
  // Never declare human verification without an active, verified attestation record.
  let humanVerificationRecorded=false;
  if(manifest.humanVerificationAttestationRef){
   N(C.id(manifest.humanVerificationAttestationRef),'TRANSITION_NORM_NOT_VERIFIED');
   const att=get('memberEvidenceAttestations/'+manifest.humanVerificationAttestationRef);
   N(att&&att.active===true&&att.effect==='NORM_HUMAN_VERIFICATION'&&C.ms(att.verifiedAt)<=now&&now<C.ms(att.expiresAt)&&Array.isArray(att.targetResourceIds)&&att.targetResourceIds.includes(manifest.normPath),'TRANSITION_NORM_NOT_VERIFIED');
   humanVerificationRecorded=true;
  }
  return {norm,approval,recordHash:recordDigest,sourceFileSha256:recordedSourceFileSha,sourceFileHashVerified:Boolean(manifest.sourceFileSha256&&recordedSourceFileSha===manifest.sourceFileSha256),actDocumentVerified,humanVerificationRecorded};
 }

 function activeBoardOccupationsEnding(O,originals,boardId,targetEnd){
  const byOcc=new Map();
  for(const f of originals.filter(x=>O.active(x)&&x.idDiretoria===boardId)){
   const oid=O.id(f);
   if(!byOcc.has(oid))byOcc.set(oid,[]);
   byOcc.get(oid).push(f);
  }
  const eligible=[];
  for(const [,segs]of byOcc.entries()){
   segs.sort((a,b)=>a.startDate.localeCompare(b.startDate)||a.id.localeCompare(b.id));
   const last=segs.at(-1);
   if(last&&last.endDateReal===null&&last.endDatePlanned===targetEnd)eligible.push(last);
  }
  return eligible.sort((a,b)=>a.startDate.localeCompare(b.startDate)||a.id.localeCompare(b.id));
 }

 function validatePairwiseAccumulation(get,lastSegs,collegialApproved){
  if(lastSegs.length<=1)return {allowed:true,accumulationKind:lastSegs.length?'SINGLE_OFFICE':'NONE',requiresCollegialAuthorization:false};
  const checked=[];
  for(let i=0;i<lastSegs.length;i++){
   const seg=lastSegs[i];
   const role=get('memberRoleCatalog/'+seg.idCargo);
   if(!role)return {allowed:false,code:'TARGET_FUNCTION_INVALID',reason:'ROLE_MISSING',requiresCollegialAuthorization:false};
   const res=E.validateAccumulation(get,checked,role,[seg],{collegialAccumulationApproved:collegialApproved===true});
   if(!res.allowed)return res;
   checked.push(seg);
  }
  const hasDualPermanent=lastSegs.filter(s=>{const r=get('memberRoleCatalog/'+s.idCargo);return r&&r.group==='DIRETORIA'&&r.roleKey!=='DIRETOR_TEMPORARIO';}).length>=2;
  return {allowed:true,accumulationKind:hasDualPermanent?'DUAL_PERMANENT_APPROVED':'WITH_TEMPORARY_OFFICE',requiresCollegialAuthorization:hasDualPermanent};
 }

 function priorExtensionsFor(get,personId){return Cal.priorExtraordinary(get,personId);}

 function discoverBoardOccupations(get,config,boardId){
  N(config&&C.id(boardId),'COMMAND_PAYLOAD_INVALID');
  const db=F.connect(config),root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
  const docPrefix='projects/'+config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
  const all=[],seen=new Set();
  let cursor=null;
  for(let page=0;page<10;page++){
   const rows=db.query({collection:'memberFunctions',filters:[{field:'idDiretoria',op:'EQUAL',value:boardId}],limit:20,order:[{field:'__name__',direction:'ASCENDING'}],...(cursor?{cursor:[cursor]}:{})});
   for(const row of rows){
    const doc=get(row.path);
    if(doc&&!seen.has(doc.id)){seen.add(doc.id);all.push(doc);}
   }
   if(rows.length<20)break;
   N(page<9,'SCOPE_TOO_LARGE');
   cursor=new F.DocumentReference(docPrefix+rows.at(-1).path);
  }
  return all.sort((a,b)=>a.id.localeCompare(b.id));
 }

 function discoverBoardEligibleSet(get,config,boardId,now){
  const allBoardFunctions=discoverBoardOccupations(get,config,boardId);
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const O=f4MemberOccupations_();
  const personIds=[...new Set(allBoardFunctions.map(f=>f.idPessoa).filter(C.id))].sort();
  const eligiblePeople=[],excludedPeople=[];
  for(const pid of personIds){
   const loaded=f4MemberAuthz_().load(get,pid,authority),M=loaded.M,d=loaded.d,originals=M.rows(d,'memberFunctions');
   O.validate(originals);
   const boardFns=originals.filter(f=>f.idDiretoria===boardId);
   const activeBoardFns=boardFns.filter(O.active);
   const activeDirectors=activeBoardFns.filter(f=>get('memberRoleCatalog/'+f.idCargo)?.group==='DIRETORIA');
   const eligibleLastSegs=activeBoardOccupationsEnding(O,originals,boardId,OLD_END).filter(s=>get('memberRoleCatalog/'+s.idCargo)?.group==='DIRETORIA');
   if(!eligibleLastSegs.length){
    const hasAdvisory=activeBoardFns.some(f=>get('memberRoleCatalog/'+f.idCargo)?.group==='ASSESSORIA');
    const endedBefore=activeDirectors.some(f=>(f.endDateReal||f.endDatePlanned)<OLD_END);
    const reason=hasAdvisory&&!activeDirectors.length?'ADVISORY_ROLE_NOT_BOARD_DIRECTOR':(endedBefore?'OCCUPATION_ENDED_BEFORE_2027_05_18':'NO_ACTIVE_OCCUPATION_ENDING_2027_05_18');
    excludedPeople.push({personId:pid,reason});
    continue;
   }
   const derived=M.derive(d,pid,loaded.h.revision,now);
   if(derived.state.blocked||derived.state.state!=='MEMBRO_EFETIVO'){
    excludedPeople.push({personId:pid,reason:'MEMBER_NOT_ELIGIBLE'});
    continue;
   }
   const roleDocs=eligibleLastSegs.map(s=>get('memberRoleCatalog/'+s.idCargo));
   if(roleDocs.some(r=>!r||r.group!=='DIRETORIA'||r.active!==true)){
    excludedPeople.push({personId:pid,reason:'TARGET_FUNCTION_INVALID'});
    continue;
   }
   const temporaryRoleIds=roleDocs.filter(r=>r.schemaVersion==='m1-memberRoleCatalog-v2'&&r.endDate<TRANSITION_END).map(r=>r.id);
   eligiblePeople.push({
    personId:pid,
    personRevision:loaded.h.revision,
    functionIds:eligibleLastSegs.map(s=>s.id).sort(),
    roleIds:[...new Set(eligibleLastSegs.map(s=>s.idCargo))].sort(),
    roleKeys:[...new Set(roleDocs.map(r=>r.roleKey))].sort(),
    rolePairs:eligibleLastSegs.map((s,i)=>({roleKey:roleDocs[i].roleKey,scopeKey:s.scopeKey})),
    temporaryRoleIds:[...new Set(temporaryRoleIds)].sort()
   });
  }
  return {allBoardFunctions,eligiblePeople,excludedPeople};
 }

 function inspectPendingContinuity(get,manifest,eligibleEntries){
  const transitionEndExcl=C.civilStart(C.nextDay(TRANSITION_END));
  const oldEndStart=C.civilStart(OLD_END);
  const pinnedControls=new Set((Array.isArray(manifest.controlContinuity)?manifest.controlContinuity:[]).map(x=>x.path));
  const pinnedPolicies=new Set((Array.isArray(manifest.policyContinuity)?manifest.policyContinuity:[]).map(x=>x.policyId));
  const omittedControls=[];
  for(const path of ['institutionalMinuteAutomationControl/current','institutionalNormUpdateControl/current']){
   const ctrl=get(path);
   if(!ctrl||ctrl.enabled!==true)continue;
   const expMs=typeof ctrl.expiresAt==='number'?ctrl.expiresAt:C.ms(ctrl.expiresAt);
   if(expMs<transitionEndExcl&&!pinnedControls.has(path)){
    omittedControls.push({path,expiresAt:expMs,reason:'CONTROL_EXPIRES_BEFORE_TRANSITION_END'});
   }
  }
  const candidatePolicyIds=[...new Set([
   ...(get('institutionalDirectoryControl/current')?.policyIds||[]),
   ...(get('institutionalGovernanceControl/current')?.policyIds||[]),
   ...(get('memberOperationalConfig/portal')?.policyIds||[]),
   ...(Array.isArray(manifest.auditPolicyIds)?manifest.auditPolicyIds:[])
  ].filter(C.id))].sort();
  const pairs=eligibleEntries.flatMap(e=>e.rolePairs||[]);
  const omittedPolicies=[];
  for(const policyId of candidatePolicyIds){
   if(pinnedPolicies.has(policyId))continue;
   const pol=get('memberAuthzPolicies/'+policyId);
   if(!pol||pol.active!==true||pol.proofKind!=='ROLE'||pol.actorSelector?.kind!=='ROLE')continue;
   const expMs=typeof pol.expiresAt?.toMillis==='function'?pol.expiresAt.toMillis():C.ms(pol.expiresAt);
   if(!(expMs>=oldEndStart&&expMs<transitionEndExcl))continue;
   const matches=pairs.some(pair=>pair.roleKey===pol.actorSelector.roleKey&&pair.scopeKey===pol.actorSelector.actorScope);
   if(matches){
    omittedPolicies.push({policyId,roleKey:pol.actorSelector.roleKey,actorScope:pol.actorSelector.actorScope,expiresAt:expMs,reason:'POLICY_EXPIRES_BEFORE_TRANSITION_END'});
   }
  }
  return {omittedControls,omittedPolicies};
 }

 function validateBoardCalendar(get,spec){
  N(spec&&C.id(spec.boardId)&&typeof spec.name==='string'&&spec.name.trim().length>0,'COMMAND_PAYLOAD_INVALID');
  C.civilStart(spec.startDate);C.civilStart(spec.endDate);
  N(spec.startDate<spec.endDate,'TERM_OUTSIDE_BOARD');
  const [sy,sm,sd]=spec.startDate.split('-').map(Number),[ey,em,ed]=spec.endDate.split('-').map(Number);
  if(spec.kind==='TRANSITION_2026_2027'){
   N(spec.startDate==='2026-05-19'&&spec.endDate===TRANSITION_END,'BOARD_NOT_ELIGIBLE_FOR_TRANSITION');
  }else{
   N(spec.startDate>='2027-06-01'&&sm===6&&sd===1&&ey===sy+1&&em===5&&ed===31,'TERM_OUTSIDE_BOARD');
  }
  for(const existingId of (spec.existingBoardIds||[])){
   if(existingId===spec.boardId)continue;
   const b=get('memberGovernanceBoards/'+existingId);if(!b)continue;
   N(spec.endDate<b.startDate||spec.startDate>b.endDate,'FUNCTION_EXCLUSIVITY_CONFLICT');
  }
  return {boardId:spec.boardId,startDate:spec.startDate,endDate:spec.endDate,decoupledFromTerms:true};
 }

 function planNextBoard(tx,o,manifest){
  C.exact(manifest,['normPath','normHash','approvalHash','boardId','name','startDate','endDate','existingBoardIds']);
  const get=p=>tx.get(p).data(),now=o.clock();
  verifyTransitionNorm(get,manifest,now);
  validateBoardCalendar(get,{boardId:manifest.boardId,name:manifest.name,startDate:manifest.startDate,endDate:manifest.endDate,existingBoardIds:manifest.existingBoardIds,kind:'REGULAR_ANNUAL'});
  N(!get('memberGovernanceBoards/'+manifest.boardId)&&!get('memberBoardHeads/'+manifest.boardId),'REVISION_CONFLICT');
  const board={schemaVersion:'m1-memberGovernanceBoards-v1',id:manifest.boardId,revision:1,origin:ORIGIN,name:manifest.name.trim(),startDate:manifest.startDate,endDate:manifest.endDate};
  const head={schemaVersion:'m11-head-v1',id:manifest.boardId,kind:'BOARD',revision:1,paths:['memberGovernanceBoards/'+manifest.boardId]};
  return {
   planningOnly:true,
   decoupledFromTerms:true,
   writes:[
    {path:'memberGovernanceBoards/'+manifest.boardId,expectedRevision:0,data:board},
    {path:'memberBoardHeads/'+manifest.boardId,expectedRevision:0,data:head}
   ]
  };
 }

 function simulateTransition(get,options){
  N(options&&C.id(options.boardId)&&Array.isArray(options.personIds),'COMMAND_PAYLOAD_INVALID');
  const now=Number.isSafeInteger(options.now)?options.now:Date.now();
  const board=get('memberGovernanceBoards/'+options.boardId);N(board,'RESOURCE_NOT_FOUND');
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const O=f4MemberOccupations_();
  const policies=(options.policyIds||[]).map(id=>get('memberAuthzPolicies/'+id)).filter(Boolean);
  const cutoffMs=C.civilStart(C.nextDay(TRANSITION_END)),people=[],summary={eligibleForExtensionCount:0,exceedsLimitsButProtectedByArt43Count:0,policyRenewalNeededCount:0,divergencesCount:0,blocksCount:0,temporaryOfficeFlagCount:0};

  for(const personId of options.personIds){
   const loaded=f4MemberAuthz_().load(get,personId,authority),M=loaded.M,d=loaded.d;
   const derived=M.derive(d,personId,loaded.h.revision,now);
   const originals=M.rows(d,'memberFunctions'),events=M.rows(d,'memberEvents'),priorExtra=priorExtensionsFor(get,personId);
   const eligibleLastSegs=activeBoardOccupationsEnding(O,originals,options.boardId,OLD_END);
   const lastSeg=eligibleLastSegs.at(-1)||null;
   const role=lastSeg?get('memberRoleCatalog/'+lastSeg.idCargo):null;
   const rolesForAll=eligibleLastSegs.map(s=>({seg:s,role:get('memberRoleCatalog/'+s.idCargo)}));
   const collegialApproved=Boolean(options.collegialAccumulationApprovals&&options.collegialAccumulationApprovals[personId]===true);
   const accCheck=validatePairwiseAccumulation(get,eligibleLastSegs,collegialApproved);
   const legacyBalance=options.termUnits?E.balance(get,originals,options.termUnits,options.asOf||'2026-11-25'):null;
   const currentCalendar=Cal.calendarTenure(get,originals,{events,priorExtraordinaryExtensions:priorExtra,countTransitionalDaysInLimit:false});

   // Art. 43: directors in active exercise on 2027-05-18 remain until 2027-05-31
   // regardless of crossing 18m or 24m limits; this continuity is NOT an extraordinary extension.
   // Permitted accumulation (e.g. permanent + temporary, or collegially approved dual permanent)
   // extends ALL eligible occupations while counting calendar days ONCE and preserving 1 vote per person.
   let extendedCounting=null,extendedNotCounting=null,canContinueToMay31=false,blocker=null;
   if(!eligibleLastSegs.length){blocker='NO_ACTIVE_FUNCTION_ENDING_2027_05_18';}
   else if(rolesForAll.some(x=>x.role?.group!=='DIRETORIA'||x.role.active!==true)){blocker='TARGET_FUNCTION_INVALID';}
   else if(derived.state.blocked||derived.state.state!=='MEMBRO_EFETIVO'){blocker='MEMBER_NOT_ELIGIBLE';}
   else if(!accCheck.allowed){blocker=accCheck.code||'ACCUMULATION_POLICY_VIOLATION';}
   else{
    canContinueToMay31=true;
    const extSegs=eligibleLastSegs.map(s=>({schemaVersion:'m1-memberFunctions-v4',id:'SIM_'+s.id,revision:1,origin:ORIGIN,occupationId:O.id(s),cancelled:false,idPessoa:personId,idVinculo:s.idVinculo,idCargo:s.idCargo,scopeKey:s.scopeKey,idDiretoria:options.boardId,idTermo:null,startDate:TRANSITION_START,endDatePlanned:TRANSITION_END,endDateReal:null}));
    const nextFns=[...originals,...extSegs];
    extendedCounting=Cal.calendarTenure(get,nextFns,{events,priorExtraordinaryExtensions:priorExtra,countTransitionalDaysInLimit:true});
    extendedNotCounting=Cal.calendarTenure(get,nextFns,{events,priorExtraordinaryExtensions:priorExtra,countTransitionalDaysInLimit:false});
   }

   const polExpMs=p=>typeof p.expiresAt?.toMillis==='function'?p.expiresAt.toMillis():Date.parse(p.expiresAt);
   const expPolicies=rolesForAll.length?policies.filter(p=>p.active&&p.proofKind==='ROLE'&&rolesForAll.some(x=>x.role&&p.actorSelector?.roleKey===x.role.roleKey&&p.actorSelector?.actorScope===x.seg.scopeKey)&&polExpMs(p)<cutoffMs):[];
   const policyRenewalRequired=expPolicies.length>0||(rolesForAll.length>0&&policies.length>0&&rolesForAll.some(x=>x.role&&!policies.some(p=>p.active&&p.proofKind==='ROLE'&&p.actorSelector?.roleKey===x.role.roleKey&&polExpMs(p)>=cutoffMs)));
   const tempEntries=rolesForAll.filter(x=>x.role?.roleKey==='DIRETOR_TEMPORARIO');
   const temporaryOfficeFlag=tempEntries.length>0;
   const requiresRoleCatalogExtension=tempEntries.some(x=>x.role?.schemaVersion==='m1-memberRoleCatalog-v2'&&x.role.endDate<TRANSITION_END);
   const tempRole=tempEntries[0]?.role||null;
   const exceeds18mHistorical=Boolean(extendedCounting&&extendedCounting.historical.exactMonths>18+1e-9);
   const exceeds24mHistorical=Boolean(extendedCounting&&extendedCounting.historical.exactMonths>24+1e-9);
   const effectiveBlocked=Boolean(extendedNotCounting&&extendedNotCounting.ordinaryRemaining.exactMonths<=1e-9&&extendedNotCounting.extraordinaryRemaining.exactMonths<=1e-9);
   const divergenceFromLegacy=Boolean(legacyBalance&&(legacyBalance.committed.semesterEquivalents*6).toFixed(2)!==currentCalendar.exactMonths.toFixed(2));

   if(canContinueToMay31){summary.eligibleForExtensionCount++;if(exceeds18mHistorical||exceeds24mHistorical)summary.exceedsLimitsButProtectedByArt43Count++;}
   else summary.blocksCount++;
   if(policyRenewalRequired)summary.policyRenewalNeededCount++;
   if(divergenceFromLegacy)summary.divergencesCount++;
   if(temporaryOfficeFlag)summary.temporaryOfficeFlagCount++;

   people.push({
    personId,
    displayName:d['memberIdentities/'+personId]?.displayName||personId,
    roleKey:role?.roleKey||null,
    currentEnd:lastSeg?(lastSeg.endDateReal||lastSeg.endDatePlanned):null,
    occupations:rolesForAll.map(x=>({functionId:x.seg.id,occupationId:O.id(x.seg),roleId:x.seg.idCargo,roleKey:x.role?.roleKey||null,scopeKey:x.seg.scopeKey,currentEnd:x.seg.endDateReal||x.seg.endDatePlanned,isTemporary:x.role?.roleKey==='DIRETOR_TEMPORARIO',requiresRoleCatalogExtension:Boolean(x.role?.schemaVersion==='m1-memberRoleCatalog-v2'&&x.role.endDate<TRANSITION_END)})),
    accumulation:{count:eligibleLastSegs.length,kind:accCheck.accumulationKind||null,allowed:accCheck.allowed,votesPerPerson:1,singleCalendarTimeCount:true},
    eligibleForExtension:canContinueToMay31,
    extensionBlocker:blocker,
    transitionalContinuity:{
     authorized:canContinueToMay31,
     legalBasis:'ART_43_TRANSITORIA',
     countsAsExtraordinaryExtension:false,
     exceeds18mDuringTransition:exceeds18mHistorical,
     exceeds24mDuringTransition:exceeds24mHistorical,
     historicalCrossingProtectedByArt43:exceeds18mHistorical||exceeds24mHistorical,
     blockedAfterTransitionEnd:effectiveBlocked,
     hasRemainingBalanceAfterTransition:Boolean(extendedNotCounting&&!effectiveBlocked),
     balanceDoesNotAuthorizeInvestiture:true
    },
    historicalAccounting:{
     beforeTransitionMonths:currentCalendar.historical.exactMonths,
     afterTransitionHistoricalMonths:extendedCounting?extendedCounting.historical.exactMonths:null,
     transitionalDaysAdded:extendedCounting?extendedCounting.transitional.days:0
    },
    balanceConsumption:{
     defaultPolicy:'NOT_COUNTING_13D',
     effective:extendedNotCounting?{ordinaryUsed:extendedNotCounting.ordinaryUsed,extraordinaryUsed:extendedNotCounting.extraordinaryUsed,ordinaryRemainingForFuture:extendedNotCounting.ordinaryRemaining,extraordinaryRemainingForFuture:extendedNotCounting.extraordinaryRemaining}:null,
     comparativeAlternativeCounting13d:extendedCounting?{ordinaryUsed:extendedCounting.ordinaryUsed,extraordinaryUsed:extendedCounting.extraordinaryUsed,ordinaryRemainingForFuture:extendedCounting.ordinaryRemaining,extraordinaryRemainingForFuture:extendedCounting.extraordinaryRemaining}:null,
     counting13d:extendedCounting?{ordinaryUsed:extendedCounting.ordinaryUsed,extraordinaryUsed:extendedCounting.extraordinaryUsed,ordinaryRemainingForFuture:extendedCounting.ordinaryRemaining,extraordinaryRemainingForFuture:extendedCounting.extraordinaryRemaining}:null,
     notCounting13d:extendedNotCounting?{ordinaryUsed:extendedNotCounting.ordinaryUsed,extraordinaryUsed:extendedNotCounting.extraordinaryUsed,ordinaryRemainingForFuture:extendedNotCounting.ordinaryRemaining,extraordinaryRemainingForFuture:extendedNotCounting.extraordinaryRemaining}:null
    },
    priorExtensionsSummary:{count:priorExtra.length,records:priorExtra,accountingState:currentCalendar.priorExtensions.accountingState,unresolvedProcedureIds:currentCalendar.priorExtensions.unresolvedProcedureIds,noArtificialBalanceReset:currentCalendar.priorExtensions.noArtificialBalanceReset},
    temporaryOffice:temporaryOfficeFlag&&tempRole?{roleId:tempRole.id,roleName:tempRole.name||tempRole.roleKey,roleEndDate:tempRole.endDate||null,expresslyIncludedInTransition:canContinueToMay31,endsAtBoardEndUnlessRenewed:true,requiresRoleCatalogExtension,renewalByNextBoardRequiredAfter:TRANSITION_END}:null,
    temporaryOfficeFlag,
    policyRenewalRequired,
    expiringPolicyIds:expPolicies.map(p=>p.id),
    legacySemesters:legacyBalance?legacyBalance.committed.semesterEquivalents:null,
    currentCalendarMonths:currentCalendar.exactMonths,
    afterTransitionCountingMonths:extendedCounting?extendedCounting.exactMonths:null,
    afterTransitionNotCountingMonths:extendedNotCounting?extendedNotCounting.exactMonths:null,
    divergenceFromLegacy,
    suspensionsDetected:currentCalendar.suspensionsDetected.length>0
   });
  }

  return {
   planningOnly:true,
   defaultCountTransitionalDaysInLimit:false,
   formalizationNotice:'ART_43_PAR_3_EXPLICIT_INTERPRETATION_RECOMMENDED_BEFORE_FUTURE_EFFECTS',
   boardId:options.boardId,
   boardTransition:{fromEnd:board.endDate,toEnd:TRANSITION_END,transitionalWindow:[TRANSITION_START,TRANSITION_END],transitionalDays:board.endDate===OLD_END?13:0},
   people,
   summary
  };
 }

 function planTransition2026_2027(tx,o,manifest){
  const optionalKeys=['extendTemporaryRoleIds','policyContinuity','controlContinuity','collegialAccumulationApprovals','sourceFileSha256','requireSourceFileHash','actDocumentRef','humanVerificationAttestationRef'];
  C.exact(manifest,['normPath','normHash','approvalHash','boardId','personIds','operationIdPrefix','asOf','countTransitionalDaysInLimit',...optionalKeys.filter(k=>Object.hasOwn(manifest,k))]);
  N(Array.isArray(manifest.personIds)&&manifest.personIds.every(C.id)&&new Set(manifest.personIds).size===manifest.personIds.length&&C.id(manifest.operationIdPrefix)&&manifest.asOf===OLD_END&&typeof manifest.countTransitionalDaysInLimit==='boolean','COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=o.clock();
  const normResult=verifyTransitionNorm(get,manifest,now);
  const board=get('memberGovernanceBoards/'+manifest.boardId);
  N(board&&board.startDate==='2026-05-19'&&board.endDate===OLD_END,'BOARD_NOT_ELIGIBLE_FOR_TRANSITION');
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const O=f4MemberOccupations_();
  const nextBoard={...copy(board),revision:board.revision+1,endDate:TRANSITION_END};
  const boardWrite={path:'memberGovernanceBoards/'+manifest.boardId,expectedRevision:board.revision,data:nextBoard};
  const boardHead=get('memberBoardHeads/'+manifest.boardId);N(boardHead?.paths?.includes(boardWrite.path),'M1_SOURCE_MISSING');
  const boardHeadWrite={path:'memberBoardHeads/'+manifest.boardId,expectedRevision:boardHead.revision,data:{...copy(boardHead),revision:boardHead.revision+1}};
  const authorityWrite={path:'memberAuthorityControl/MEMBERS',expectedRevision:authority.revision,data:f4MemberAuthority_().validate({...copy(authority),revision:authority.revision+1,readAuthzEpoch:authority.readAuthzEpoch+1,updatedAt:F.Timestamp.fromMillis(now)})};
  const roleWrites=[],policyWrites=[],controlWrites=[],memberPlans=[],skipped=[];
  const extendTmpIds=new Set(Array.isArray(manifest.extendTemporaryRoleIds)?manifest.extendTemporaryRoleIds:[]);
  const polPins=Array.isArray(manifest.policyContinuity)?manifest.policyContinuity:[];
  const ctrlPins=Array.isArray(manifest.controlContinuity)?manifest.controlContinuity:[];
  const accApprovals=manifest.collegialAccumulationApprovals||{};
  const transitionEndExcl=C.civilStart(C.nextDay(TRANSITION_END));

  for(const personId of manifest.personIds){
   const loaded=f4MemberAuthz_().load(get,personId,authority),M=loaded.M,d=loaded.d,originals=M.rows(d,'memberFunctions');
   O.validate(originals);
   const eligibleLastSegs=activeBoardOccupationsEnding(O,originals,manifest.boardId,OLD_END);
   if(!eligibleLastSegs.length){skipped.push({personId,reason:'NO_ACTIVE_OCCUPATION_ENDING_2027_05_18'});continue;}
   const derived=M.derive(d,personId,loaded.h.revision,now);
   if(derived.state.blocked||derived.state.state!=='MEMBRO_EFETIVO'){skipped.push({personId,reason:'MEMBER_NOT_ELIGIBLE'});continue;}
   const accCheck=validatePairwiseAccumulation(get,eligibleLastSegs,accApprovals[personId]===true);
   if(!accCheck.allowed){skipped.push({personId,reason:accCheck.code||'ACCUMULATION_POLICY_VIOLATION'});continue;}

   const plannedSegments=[],plannedAnchorConversions=[],personRoleWrites=[];
   let personBlocked=null;
   for(const lastSeg of eligibleLastSegs){
    const roleDoc=get('memberRoleCatalog/'+lastSeg.idCargo);
    if(roleDoc?.group!=='DIRETORIA'||roleDoc.active!==true){personBlocked='TARGET_FUNCTION_INVALID';break;}
    let effectiveRoleDoc=roleDoc;
    if(roleDoc?.schemaVersion==='m1-memberRoleCatalog-v2'&&roleDoc.endDate<TRANSITION_END){
     if(!extendTmpIds.has(roleDoc.id)){personBlocked='TEMPORARY_ROLE_TERM_NOT_EXTENDED_IN_MANIFEST';break;}
     effectiveRoleDoc={...copy(roleDoc),revision:roleDoc.revision+1,endDate:TRANSITION_END};
     if(!roleWrites.some(w=>w.path==='memberRoleCatalog/'+roleDoc.id)&&!personRoleWrites.some(w=>w.path==='memberRoleCatalog/'+roleDoc.id))personRoleWrites.push({path:'memberRoleCatalog/'+roleDoc.id,expectedRevision:roleDoc.revision,data:effectiveRoleDoc});
    }
    const newSegId='VIG_'+C.hash({op:manifest.operationIdPrefix,boardId:manifest.boardId,personId,oldId:lastSeg.id,start:TRANSITION_START}).slice(0,32);
    N(!get('memberFunctions/'+newSegId),'REVISION_CONFLICT');
    N(C.nextDay(lastSeg.endDatePlanned)===TRANSITION_START&&lastSeg.endDateReal===null,'M1_OCCUPATION_INVALID');
    const plannedSegment={schemaVersion:'m1-memberFunctions-v4',id:newSegId,revision:1,origin:ORIGIN,occupationId:O.id(lastSeg),cancelled:false,idPessoa:personId,idVinculo:lastSeg.idVinculo,idCargo:lastSeg.idCargo,scopeKey:lastSeg.scopeKey,idDiretoria:manifest.boardId,idTermo:null,startDate:TRANSITION_START,endDatePlanned:TRANSITION_END,endDateReal:null};
    const converted=O.modern(lastSeg)?null:{...copy(lastSeg),schemaVersion:'m1-memberFunctions-v3',revision:lastSeg.revision+1,occupationId:lastSeg.id,cancelled:false};
    const correctionId='EVT_'+C.hash({op:manifest.operationIdPrefix,personId,legacyAnchor:lastSeg.id}).slice(0,32);
    const correction=converted?{schemaVersion:'m1-memberEvents-v1',id:correctionId,revision:1,origin:ORIGIN,idPessoa:personId,idVinculo:lastSeg.idVinculo,type:'RETIFICACAO',effect:null,effectiveDate:TRANSITION_START,endDate:null,supersedes:null,correctionPath:'memberFunctions/'+lastSeg.id,prior:copy(lastSeg)}:null;
    if(correction)N(!get('memberEvents/'+correctionId),'REVISION_CONFLICT');
    plannedSegments.push(plannedSegment);
    if(converted)plannedAnchorConversions.push({anchorWrite:{path:'memberFunctions/'+lastSeg.id,expectedRevision:lastSeg.revision,data:converted},correctionWrite:{path:'memberEvents/'+correctionId,expectedRevision:0,data:correction}});

    for(const pin of polPins.filter(x=>x.functionId===lastSeg.id&&x.personId===personId)){
     C.exact(pin,['personId','functionId','policyId','revision','sha256']);N(C.id(pin.policyId)&&C.rev(pin.revision)&&/^[a-f0-9]{64}$/.test(pin.sha256),'SCHEMA_INVALID');
     const pPath='memberAuthzPolicies/'+pin.policyId,oldPol=get(pPath);f4MemberAuthzContracts_().policy(oldPol);
     N(oldPol.active===true&&oldPol.revision===pin.revision&&hash(oldPol)===pin.sha256&&oldPol.proofKind==='ROLE'&&oldPol.actorSelector.kind==='ROLE'&&oldPol.actorSelector.roleKey===effectiveRoleDoc.roleKey&&oldPol.targets.allowedPersons.length===1&&oldPol.targets.allowedPersons[0]===personId,'AUTHORIZATION_DENIED');
     if(C.ms(oldPol.expiresAt)<transitionEndExcl&&!policyWrites.some(w=>w.path===pPath)){
      const nextPol={...copy(oldPol),revision:oldPol.revision+1,expiresAt:F.Timestamp.fromMillis(transitionEndExcl)};f4MemberAuthzContracts_().policy(nextPol);
      policyWrites.push({path:pPath,expectedRevision:oldPol.revision,data:nextPol});
     }
    }
   }
   if(personBlocked){skipped.push({personId,reason:personBlocked});continue;}
   for(const rw of personRoleWrites)roleWrites.push(rw);

   const convById=new Map(plannedAnchorConversions.map(x=>[x.anchorWrite.data.id,x.anchorWrite.data]));
   const nextFns=[...originals.map(f=>convById.get(f.id)||f),...plannedSegments];
   const priorExtra=priorExtensionsFor(get,personId);
   const accounting=Cal.calendarTenure(get,nextFns,{events:M.rows(d,'memberEvents'),priorExtraordinaryExtensions:priorExtra,countTransitionalDaysInLimit:manifest.countTransitionalDaysInLimit});

   memberPlans.push({
    personId,
    functionId:plannedSegments[0].id,
    functionIds:plannedSegments.map(s=>s.id),
    expectedPersonRevision:loaded.h.revision,
    legalBasis:'ART_43_TRANSITORIA',
    countsAsExtraordinaryExtension:false,
    accumulationKind:accCheck.accumulationKind,
    requiresV4Contract:true,
    plannedSegment:plannedSegments[0],
    plannedAnchorConversion:plannedAnchorConversions[0]||null,
    plannedSegments,
    plannedAnchorConversions,
    accounting
   });
  }

  for(const pin of ctrlPins){
   C.exact(pin,['path','revision','sha256']);
   N(['institutionalMinuteAutomationControl/current','institutionalNormUpdateControl/current'].includes(pin.path)&&C.rev(pin.revision)&&/^[a-f0-9]{64}$/.test(pin.sha256),'SCHEMA_INVALID');
   const oldCtrl=get(pin.path);
   N(oldCtrl&&oldCtrl.enabled===true&&oldCtrl.revision===pin.revision&&hash(oldCtrl)===pin.sha256,'REVISION_CONFLICT');
   const expMs=typeof oldCtrl.expiresAt==='number'?oldCtrl.expiresAt:C.ms(oldCtrl.expiresAt);
   if(expMs<transitionEndExcl&&!controlWrites.some(w=>w.path===pin.path)){
    const nextExp=typeof oldCtrl.expiresAt==='number'?transitionEndExcl:F.Timestamp.fromMillis(transitionEndExcl);
    controlWrites.push({path:pin.path,expectedRevision:oldCtrl.revision,data:{...copy(oldCtrl),revision:oldCtrl.revision+1,expiresAt:nextExp}});
   }
  }

  return {
   planningOnly:true,
   v4ActivationDeferredTo2B1:false,
   requiresEligibilityRecheckOn:OLD_END,
   normVerification:{recordHash:normResult.recordHash,sourceFileSha256:normResult.sourceFileSha256,sourceFileHashVerified:normResult.sourceFileHashVerified,actDocumentVerified:normResult.actDocumentVerified,humanVerificationRecorded:normResult.humanVerificationRecorded},
   boardWrite,
   boardHeadWrite,
   authorityWrite,
   roleWrites,
   policyWrites,
   controlWrites,
   memberPlans,
   skipped,
   normPath:manifest.normPath,
   countTransitionalDaysInLimit:manifest.countTransitionalDaysInLimit
  };
 }

 // Strict pre-execution validation at cutoff date 2027-05-18 (America/Cuiaba).
 // Separates planning, validation, and transactional application.
 function validateTransitionExecution(get,manifest,now,config=null){
  N(manifest&&typeof manifest==='object'&&!Array.isArray(manifest),'COMMAND_PAYLOAD_INVALID');
  N(C.op(manifest.operationId),'COMMAND_PAYLOAD_INVALID');
  const required=['normPath','normHash','approvalHash','sourceFileSha256','boardId','expectedBoardRevision','expectedBoardHeadRevision','expectedAuthorityRevision','expectedPersonRevisions','personIds','asOf','countTransitionalDaysInLimit'];
  for(const k of required)N(Object.hasOwn(manifest,k),'COMMAND_PAYLOAD_INVALID');
  N(manifest.countTransitionalDaysInLimit===false,'COMMAND_PAYLOAD_INVALID');
  N(manifest.asOf===OLD_END,'COMMAND_PAYLOAD_INVALID');
  const todayCuiaba=new Date(now-4*3600000).toISOString().slice(0,10);
  N(todayCuiaba===OLD_END,'BOARD_NOT_ELIGIBLE_FOR_TRANSITION');
  N(C.rev(manifest.expectedBoardRevision)&&C.rev(manifest.expectedBoardHeadRevision)&&C.rev(manifest.expectedAuthorityRevision)&&manifest.expectedPersonRevisions&&typeof manifest.expectedPersonRevisions==='object'&&!Array.isArray(manifest.expectedPersonRevisions),'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(manifest.personIds)&&manifest.personIds.length>0&&manifest.personIds.every(C.id)&&new Set(manifest.personIds).size===manifest.personIds.length,'COMMAND_PAYLOAD_INVALID');
  const revKeys=Object.keys(manifest.expectedPersonRevisions);
  N(revKeys.length===manifest.personIds.length&&manifest.personIds.every(pid=>Object.hasOwn(manifest.expectedPersonRevisions,pid)),'RECONCILIATION_REQUIRED');
  for(const pid of manifest.personIds)N(C.rev(manifest.expectedPersonRevisions[pid]),'COMMAND_PAYLOAD_INVALID');
  const board=get('memberGovernanceBoards/'+manifest.boardId);
  N(board&&board.revision===manifest.expectedBoardRevision,'REVISION_CONFLICT');
  const bh=get('memberBoardHeads/'+manifest.boardId);
  N(bh&&bh.revision===manifest.expectedBoardHeadRevision,'REVISION_CONFLICT');
  const auth=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  N(auth.revision===manifest.expectedAuthorityRevision,'REVISION_CONFLICT');
  let canonical=null,pendingContinuity={omittedControls:[],omittedPolicies:[]};
  if(config){
   canonical=discoverBoardEligibleSet(get,config,manifest.boardId,now);
   const manifestSet=new Set(manifest.personIds);
   for(const ep of canonical.eligiblePeople){
    N(manifestSet.has(ep.personId),'RECONCILIATION_REQUIRED');
    if(manifest.expectedOccupationsByPerson&&Object.hasOwn(manifest.expectedOccupationsByPerson,ep.personId)){
     const expIds=[...manifest.expectedOccupationsByPerson[ep.personId]].sort();
     N(JSON.stringify(expIds)===JSON.stringify(ep.functionIds),'RECONCILIATION_REQUIRED');
    }
   }
   pendingContinuity=inspectPendingContinuity(get,manifest,canonical.eligiblePeople);
  }
  const planManifest={
   normPath:manifest.normPath,
   normHash:manifest.normHash,
   approvalHash:manifest.approvalHash,
   sourceFileSha256:manifest.sourceFileSha256,
   requireSourceFileHash:true,
   boardId:manifest.boardId,
   personIds:manifest.personIds,
   operationIdPrefix:manifest.operationId,
   asOf:manifest.asOf,
   countTransitionalDaysInLimit:false,
   ...(Object.hasOwn(manifest,'extendTemporaryRoleIds')?{extendTemporaryRoleIds:manifest.extendTemporaryRoleIds}:{}),
   ...(Object.hasOwn(manifest,'policyContinuity')?{policyContinuity:manifest.policyContinuity}:{}),
   ...(Object.hasOwn(manifest,'controlContinuity')?{controlContinuity:manifest.controlContinuity}:{}),
   ...(Object.hasOwn(manifest,'collegialAccumulationApprovals')?{collegialAccumulationApprovals:manifest.collegialAccumulationApprovals}:{}),
   ...(Object.hasOwn(manifest,'actDocumentRef')?{actDocumentRef:manifest.actDocumentRef}:{}),
   ...(Object.hasOwn(manifest,'humanVerificationAttestationRef')?{humanVerificationAttestationRef:manifest.humanVerificationAttestationRef}:{})
  };
  const plan=planTransition2026_2027({get:p=>({data:()=>get(p)})},{clock:()=>now},planManifest);
  // Fail closed: zero skipped people allowed during atomic execution!
  if(plan.skipped.length>0){
   const first=plan.skipped[0];
   N(false,['ACCUMULATION_POLICY_VIOLATION','TARGET_FUNCTION_INVALID','MEMBER_NOT_ELIGIBLE'].includes(first.reason)?first.reason:'RECONCILIATION_REQUIRED');
  }
  for(const mp of plan.memberPlans){
   N(mp.expectedPersonRevision===manifest.expectedPersonRevisions[mp.personId],'REVISION_CONFLICT');
  }
  const reconciliation={
   includedPeople:[...manifest.personIds].sort(),
   excludedPeople:canonical?canonical.excludedPeople:[],
   canonicalEligibleCount:canonical?canonical.eligiblePeople.length:manifest.personIds.length,
   pendingContinuity
  };
  return {valid:true,cutoffDate:todayCuiaba,manifestDigest:hash(manifest),plan,reconciliation};
 }

 // Builds the full atomic Firestore transaction write set (<= 450 writes).
 // Never commits partial state; supports idempotent replay via boardTransitionReceipts.
 function buildTransitionApplyPlan(get,manifest,now,config=null){
  N(manifest&&C.op(manifest.operationId),'COMMAND_PAYLOAD_INVALID');
  const receiptPath='boardTransitionReceipts/'+manifest.operationId;
  const manifestDigest=hash(manifest);
  const existingReceipt=get(receiptPath);
  if(existingReceipt){
   N(existingReceipt.schemaVersion==='board-transition-receipt-v1'&&existingReceipt.state==='APPLIED'&&existingReceipt.manifestDigest===manifestDigest,'OPERATION_CONFLICT');
   return {status:'IDEMPOTENT_REPLAY',writes:[],receipt:existingReceipt};
  }
  const {plan,reconciliation}=validateTransitionExecution(get,manifest,now,config);
  const pending={};
  const put=(path,expectedRevision,data)=>{pending[path]={path,expectedRevision,data};};
  const boardBefore=copy(get(plan.boardWrite.path));
  const rolesBefore=plan.roleWrites.map(w=>copy(get(w.path)));
  const policiesBefore=plan.policyWrites.map(w=>copy(get(w.path)));
  const controlsBefore=plan.controlWrites.map(w=>copy(get(w.path)));
  put(plan.boardWrite.path,plan.boardWrite.expectedRevision,plan.boardWrite.data);
  put(plan.boardHeadWrite.path,plan.boardHeadWrite.expectedRevision,plan.boardHeadWrite.data);
  put(plan.authorityWrite.path,plan.authorityWrite.expectedRevision,plan.authorityWrite.data);
  for(const w of [...plan.roleWrites,...plan.policyWrites,...plan.controlWrites])put(w.path,w.expectedRevision,w.data);

  const nextAuthority=plan.authorityWrite.data;
  const M=f4MemberModel_(true,nextAuthority);
  const R=f4MemberRepository_(nextAuthority);
  const overlayGet=p=>Object.hasOwn(pending,p)?pending[p].data:get(p);
  const createdSegmentIds=[],convertedAnchorIds=[],createdEventIds=[],personRevisionsAfter={};

  for(const mp of plan.memberPlans){
   const pid=mp.personId;
   const h=get('memberAggregateHeads/'+pid);
   const paths=new Set(h.paths);
   for(const conv of mp.plannedAnchorConversions){
    put(conv.anchorWrite.path,conv.anchorWrite.expectedRevision,conv.anchorWrite.data);
    put(conv.correctionWrite.path,conv.correctionWrite.expectedRevision,conv.correctionWrite.data);
    paths.add(conv.correctionWrite.path);
    convertedAnchorIds.push(conv.anchorWrite.data.id);
    createdEventIds.push(conv.correctionWrite.data.id);
   }
   for(const seg of mp.plannedSegments){
    put('memberFunctions/'+seg.id,0,seg);
    paths.add('memberFunctions/'+seg.id);
    createdSegmentIds.push(seg.id);
   }
   const nextRev=h.revision+1;
   const nextPaths=[...paths].sort();
   put('memberAggregateHeads/'+pid,h.revision,{schemaVersion:'m11-head-v1',id:pid,kind:'PERSON',revision:nextRev,paths:nextPaths});
   personRevisionsAfter[pid]=nextRev;

   const docs={};
   for(const p of nextPaths)docs[p]=overlayGet(p);
   const dep=R.planningHelpers().dependencies(docs,overlayGet);
   M.graph(docs);
   const proj=R.projections(docs,pid,nextRev,now,dep);
   for(const [p,data]of Object.entries(proj)){
    const prev=get(p);
    put(p,prev?.revision??null,data);
   }
  }

  const receipt={
   schemaVersion:'board-transition-receipt-v1',
   id:manifest.operationId,
   revision:1,
   state:'APPLIED',
   boardId:manifest.boardId,
   manifestDigest,
   appliedAt:F.Timestamp.fromMillis(now),
   revertedAt:null,
   normPath:manifest.normPath,
   normVerification:plan.normVerification,
   boardBefore:{path:plan.boardWrite.path,endDate:boardBefore.endDate,revision:boardBefore.revision},
   rolesBefore:rolesBefore.map(r=>({path:'memberRoleCatalog/'+r.id,endDate:r.endDate,revision:r.revision})),
   policiesBefore:policiesBefore.map(p=>({path:'memberAuthzPolicies/'+p.id,expiresAt:p.expiresAt,revision:p.revision})),
   controlsBefore:plan.controlWrites.map(w=>{const old=get(w.path);return {path:w.path,expiresAt:old.expiresAt,revision:old.revision};}),
   personIds:[...manifest.personIds],
   reconciliationSummary:{canonicalEligibleCount:reconciliation.canonicalEligibleCount,excludedCount:reconciliation.excludedPeople.length,pendingContinuity:reconciliation.pendingContinuity},
   createdSegmentIds,
   convertedAnchorIds,
   createdEventIds,
   personRevisionsAfter,
   writeCount:Object.keys(pending).length+1
  };
  put(receiptPath,0,receipt);
  const writes=Object.values(pending);
  N(writes.length<=450,'SCOPE_TOO_LARGE');
  return {status:'APPLY',writes,receipt};
 }

 // Safe reversal preserving ALL subsequent institutional acts created after the transition.
 function buildTransitionRevertPlan(get,operationId,now,config=null){
  N(C.op(operationId),'COMMAND_PAYLOAD_INVALID');
  const receiptPath='boardTransitionReceipts/'+operationId;
  const receipt=get(receiptPath);
  N(receipt&&receipt.schemaVersion==='board-transition-receipt-v1','RESOURCE_NOT_FOUND');
  if(receipt.state==='REVERTED')return {status:'IDEMPOTENT_REVERT_REPLAY',writes:[],receipt};
  N(receipt.state==='APPLIED','OPERATION_CONFLICT');

  const pending={};
  const put=(path,expectedRevision,data)=>{pending[path]={path,expectedRevision,data};};
  const createdSet=new Set(receipt.createdSegmentIds||[]);
  const overlayGet=p=>Object.hasOwn(pending,p)?pending[p].data:get(p);

  // Restore authority first (bump readAuthzEpoch so cached views invalidate immediately)
  const auth=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
  const nextAuthority=f4MemberAuthority_().validate({...copy(auth),revision:auth.revision+1,readAuthzEpoch:auth.readAuthzEpoch+1,updatedAt:F.Timestamp.fromMillis(now)});
  put('memberAuthorityControl/MEMBERS',auth.revision,nextAuthority);

  // Check board/role endDate revert does NOT orphan ANY non-transitional active function covering 19-31/05,
  // INCLUDING functions created for people OUTSIDE receipt.personIds!
  const curBoard=get(receipt.boardBefore.path);
  N(curBoard&&curBoard.endDate===TRANSITION_END,'REVISION_CONFLICT');
  const checkedFns=new Map();
  if(config){
   for(const f of discoverBoardOccupations(get,config,receipt.boardId))checkedFns.set(f.id,f);
  }
  for(const pid of receipt.personIds){
   const h=get('memberAggregateHeads/'+pid);
   for(const p of h.paths.filter(x=>x.startsWith('memberFunctions/'))){
    const f=get(p);
    if(f&&!checkedFns.has(f.id))checkedFns.set(f.id,f);
   }
  }
  const roleEndBefore=new Map((receipt.rolesBefore||[]).map(rb=>[rb.path.slice('memberRoleCatalog/'.length),rb.endDate]));
  for(const f of checkedFns.values()){
   if(!f||createdSet.has(f.id)||f.cancelled===true)continue;
   const fEnd=f.endDateReal||f.endDatePlanned;
   if(f.idDiretoria===receipt.boardId&&fEnd>receipt.boardBefore.endDate){
    N(false,'RECONCILIATION_REQUIRED');
   }
   if(roleEndBefore.has(f.idCargo)&&fEnd>roleEndBefore.get(f.idCargo)){
    N(false,'RECONCILIATION_REQUIRED');
   }
  }
  put(receipt.boardBefore.path,curBoard.revision,{...copy(curBoard),revision:curBoard.revision+1,endDate:receipt.boardBefore.endDate});
  const bh=get('memberBoardHeads/'+receipt.boardId);
  put('memberBoardHeads/'+receipt.boardId,bh.revision,{...copy(bh),revision:bh.revision+1});

  // Restore temporary roles, policies, and controls ONLY if not superseded by later revision
  for(const rb of receipt.rolesBefore||[]){
   const cur=get(rb.path);
   N(cur&&cur.revision===rb.revision+1,'REVISION_CONFLICT');
   put(rb.path,cur.revision,{...copy(cur),revision:cur.revision+1,endDate:rb.endDate});
  }
  for(const pb of receipt.policiesBefore||[]){
   const cur=get(pb.path);
   N(cur&&cur.revision===pb.revision+1,'REVISION_CONFLICT');
   put(pb.path,cur.revision,{...copy(cur),revision:cur.revision+1,expiresAt:pb.expiresAt});
  }
  for(const cb of receipt.controlsBefore||[]){
   const cur=get(cb.path);
   N(cur&&cur.revision===cb.revision+1,'REVISION_CONFLICT');
   put(cb.path,cur.revision,{...copy(cur),revision:cur.revision+1,expiresAt:cb.expiresAt});
  }

  // Cancel ONLY transitional v4 segments per person; preserve all subsequent acts intact!
  const M=f4MemberModel_(true,nextAuthority);
  const R=f4MemberRepository_(nextAuthority);
  for(const pid of receipt.personIds){
   const h=get('memberAggregateHeads/'+pid);
   const paths=new Set(h.paths);
   let touched=false;
   for(const p of h.paths.filter(x=>x.startsWith('memberFunctions/'))){
    const f=get(p);
    if(!f||!createdSet.has(f.id)||f.cancelled===true)continue;
    const cancelled={...copy(f),revision:f.revision+1,cancelled:true};
    const revEvtId='EVT_'+C.hash({op:operationId,revert:true,segId:f.id}).slice(0,32);
    N(!get('memberEvents/'+revEvtId),'OPERATION_CONFLICT');
    const revEvt={schemaVersion:'m1-memberEvents-v1',id:revEvtId,revision:1,origin:ORIGIN,idPessoa:pid,idVinculo:f.idVinculo,type:'RETIFICACAO',effect:null,effectiveDate:TRANSITION_START,endDate:null,supersedes:null,correctionPath:p,prior:copy(f)};
    put(p,f.revision,cancelled);
    put('memberEvents/'+revEvtId,0,revEvt);
    paths.add('memberEvents/'+revEvtId);
    touched=true;
   }
   if(!touched)continue;
   const nextRev=h.revision+1;
   const nextPaths=[...paths].sort();
   put('memberAggregateHeads/'+pid,h.revision,{schemaVersion:'m11-head-v1',id:pid,kind:'PERSON',revision:nextRev,paths:nextPaths});
   const docs={};
   for(const p of nextPaths)docs[p]=overlayGet(p);
   const dep=R.planningHelpers().dependencies(docs,overlayGet);
   M.graph(docs);
   const proj=R.projections(docs,pid,nextRev,now,dep);
   for(const [p,data]of Object.entries(proj)){
    const prev=get(p);
    put(p,prev?.revision??null,data);
   }
  }

  const nextReceipt={...copy(receipt),revision:receipt.revision+1,state:'REVERTED',revertedAt:F.Timestamp.fromMillis(now)};
  put(receiptPath,receipt.revision,nextReceipt);
  const writes=Object.values(pending);
  N(writes.length<=450,'SCOPE_TOO_LARGE');
  return {status:'REVERT',writes,receipt:nextReceipt};
 }

 return {verifyTransitionNorm,validateBoardCalendar,planNextBoard,simulateTransition,planTransition2026_2027,discoverBoardOccupations,discoverBoardEligibleSet,inspectPendingContinuity,validateTransitionExecution,buildTransitionApplyPlan,buildTransitionRevertPlan,OLD_END,TRANSITION_START,TRANSITION_END,ORIGIN};
}
