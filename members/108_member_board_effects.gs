// Typed bridge from a sealed institutional procedure to the existing Membros
// mutation engine. This module never writes, grants access or issues evidence.
function f4MemberBoardEffects_(){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),copy=v=>F.decode(F.encode(v)),hash=v=>C.hash(F.encode(v));
 const collective=p=>['UNANIMITY','ABSOLUTE_MAJORITY'].includes(p.rule);
 function basis(get,c,p,now){
  const ref=c.boardProcedures?.effectEvidenceByType?.[p.type];N(C.id(ref),'M13_ACT_INVALID');
  const a=f4MemberEvidence_().validate(get('memberEvidenceAttestations/'+ref));
  N(a.active&&a.kind==='BOARD_DECISION'&&a.holderId===p.boardId&&a.effect==='BOARD_PROCEDURE_BASIS'&&a.targetResourceIds.includes('memberGovernanceBoards/'+p.boardId)&&C.ms(a.verifiedAt)<=now&&now<C.ms(a.expiresAt),'M13_ACT_INVALID');
  const b=f4MemberActContent_().read(get,a.contentHash);
  const v4=b.schemaVersion==='member-board-effect-basis-v4',v3=v4||b.schemaVersion==='member-board-effect-basis-v3',v2=v3||b.schemaVersion==='member-board-effect-basis-v2';
  C.exact(b,['schemaVersion','boardId','types','normativeReferences','termUnits','allowedRoleIds','advisorRoleByScope','electronicProcedureEnabled','exceptionProcedureHashes','communicationProcedureHashes','sourceHash',...(v2?['procedureRequirements','defenseProcess']:[]),...(v3?['individualException']:[]),...(v4?['normativeRegime','decoupledFromTerms','agronomyCourseIds','freeDesignationRoleKeys','transitionalPolicy',...(Object.hasOwn(b,'allowLegacyEnrollmentCourseBinding')?['allowLegacyEnrollmentCourseBinding']:[])]:[])]);
  N(['member-board-effect-basis-v1','member-board-effect-basis-v2','member-board-effect-basis-v3','member-board-effect-basis-v4'].includes(b.schemaVersion)&&b.boardId===p.boardId&&Array.isArray(b.types)&&b.types.includes(p.type)&&/^[a-f0-9]{64}$/.test(b.sourceHash),'M13_ACT_INVALID');
  if(v4)N(b.normativeRegime==='REGIMENTO_2026_11_26'&&typeof b.decoupledFromTerms==='boolean'&&Array.isArray(b.agronomyCourseIds)&&Array.isArray(b.freeDesignationRoleKeys)&&typeof b.transitionalPolicy?.pauseOnSuspension==='boolean'&&typeof b.transitionalPolicy?.countTransitionalDaysInLimit==='boolean'&&(!Object.hasOwn(b,'allowLegacyEnrollmentCourseBinding')||typeof b.allowLegacyEnrollmentCourseBinding==='boolean'),'M13_ACT_INVALID');
  N(Array.isArray(b.normativeReferences)&&b.normativeReferences.length>0,'M13_ACT_INVALID');
  for(const ref of b.normativeReferences){
   C.exact(ref,['path','sha256','approvalHash']);N(/^institutionalNormVersions\/[A-Za-z0-9_-]+$/.test(ref.path),'M13_ACT_INVALID');
   const norm=get(ref.path),approval=norm&&get('institutionalNormApprovals/'+norm.approvalRef);
   N(norm?.status==='CURRENT'&&hash(norm)===ref.sha256&&C.civilStart(norm.effectiveFrom)<=now&&approval?.active===true&&approval.normId===norm.id&&approval.immutableVersionRef===norm.immutableVersionRef&&hash(approval)===ref.approvalHash,'M13_ACT_INVALID');
   if(typeof f4InstitutionalNormManagement_==='function'){
    const resolved=f4InstitutionalNormManagement_().resolveVersionStatus(get,ref.path.slice('institutionalNormVersions/'.length),now);
    if(resolved.managedByInstrument&&!resolved.isCurrent){
     N(!resolved.future,'M13_ACT_INVALID');
     N(resolved.supersededEffectiveFrom&&C.ms(a.verifiedAt)<C.civilStart(resolved.supersededEffectiveFrom),'M13_ACT_INVALID');
    }
   }
  }
  if(collective(p)){
   if(!v2)N(b.electronicProcedureEnabled===true,'ELECTRONIC_PROCEDURE_NORMATIVE_ENABLEMENT_REQUIRED');
   else{
    const q=b.procedureRequirements?.[p.type];N(q&&['MINUTES_REQUIRED','MEETING_REQUIRED','ADDITIONAL_EXCEPTION'].includes(q.category),'ELECTRONIC_FORMALIZATION_REQUIRED');
    N(q.category!=='MEETING_REQUIRED','MEETING_REQUIRED');
    const d=get('institutionalGovernanceDrafts/current')?.records.find(r=>r.id===q.conventionalMinuteId);
    N(d?.minutes?.state==='ARCHIVED'&&d.minutes.archive?.contentHash===d.minutes.submitted?.contentHash&&hash(d)===q.conventionalMinuteHash&&q.authorizedTypes?.includes(p.type)&&q.authorizesAsynchronous===true,'ELECTRONIC_FORMALIZATION_REQUIRED');
   }
  }
  return {basis:b,ref,contentHash:a.contentHash};
 }
 function evidence(get,c,p,now){
  const result=basis(get,c,p,now),b=result.basis;
  if(p.type==='EXTRAORDINARY_EXTENSION'){if(['member-board-effect-basis-v3','member-board-effect-basis-v4'].includes(b.schemaVersion))f4BoardExtraordinary_().evidence(get,b,p,now);else N(b.exceptionProcedureHashes.includes(p.contentHash),'ART33_SPECIFIC_EXCEPTION_REQUIRED');}
  if(p.type==='TEMPORARY_OFFICE'&&b.schemaVersion!=='member-board-effect-basis-v4')N(b.communicationProcedureHashes.includes(p.contentHash),'COMMUNICATION_TO_EFFECTIVE_MEMBERS_REQUIRED');
  return result;
 }
 function defenseBasis(get,c,p,now){
  const b=evidence(get,c,p,now).basis;
  N(['member-board-effect-basis-v2','member-board-effect-basis-v3','member-board-effect-basis-v4'].includes(b.schemaVersion)&&b.defenseProcess?.allowProceedWithoutStatement===true&&b.defenseProcess.minimumDays>=7,'DEFENSE_PROCESS_BASIS_REQUIRED');
  const n=p.notice;N(f4BoardProcedures_().noticeReady(p,now)&&now>=n.receivedAt+b.defenseProcess.minimumDays*86400000,'DEFENSE_PROCESS_BASIS_REQUIRED');
  if(!n.acknowledgment)N(n.externalEvidence&&b.defenseProcess.verifiedNoticeOperationIds?.includes(n.externalEvidence.operationId),'NOTICE_EVIDENCE_UNVERIFIED');
  return true;
 }
 // Calendar-month tenure engine (Art. 24-25 of Regimento 26/11/2026).
 const isLeap=y=>(y%4===0&&y%100!==0)||y%400===0;
 const monthDays=(y,m)=>[31,isLeap(y)?29:28,31,30,31,30,31,31,30,31,30,31][m-1];
 const pad2=n=>String(n).padStart(2,'0');
 const shiftDays=(iso,n)=>new Date(Date.parse(iso+'T00:00:00Z')+n*86400000).toISOString().slice(0,10);
 function addCalendarMonths(iso,months){
  C.civilStart(iso);N(Number.isInteger(months)&&months>=0,'SCHEMA_INVALID');
  const [y,m,d]=iso.split('-').map(Number),total=(y*12+(m-1))+months,ny=Math.floor(total/12),nm=(total%12)+1,nd=Math.min(d,monthDays(ny,nm));
  return `${String(ny).padStart(4,'0')}-${pad2(nm)}-${pad2(nd)}`;
 }
 function daysBetween(startIso,endExclIso){return Math.round((C.civilStart(endExclIso)-C.civilStart(startIso))/86400000);}
 function mergeSpans(spans){
  const sorted=[...spans].filter(([a,z])=>a&&z&&a<=z).sort((a,b)=>a[0].localeCompare(b[0])||a[1].localeCompare(b[1]));
  const out=[];
  for(const [a,z]of sorted){const last=out.at(-1);if(last&&a<=C.nextDay(last[1])){if(z>last[1])last[1]=z;}else out.push([a,z]);}
  return out;
 }
 function subtractSpans(spans,cuts){
  let current=mergeSpans(spans);
  for(const [ca,cz]of mergeSpans(cuts)){
   const next=[];
   for(const [a,z]of current){
    if(cz<a||ca>z){next.push([a,z]);continue;}
    if(ca>a)next.push([a,shiftDays(ca,-1)]);
    if(cz<z)next.push([C.nextDay(cz),z]);
   }
   current=next;
  }
  return current;
 }
 function measureSpan(a,z){
  const endExcl=C.nextDay(z);let m=0;
  while(addCalendarMonths(a,m+1)<=endExcl)m++;
  const remStart=addCalendarMonths(a,m),nextStart=addCalendarMonths(a,m+1),residualDays=daysBetween(remStart,endExcl),localMonthDays=daysBetween(remStart,nextStart);
  return {startDate:a,endDate:z,wholeMonths:m,residualDays,localMonthDays,exactMonths:m+(residualDays/localMonthDays),totalDays:daysBetween(a,endExcl)};
 }
 function measureUnion(spans,anchorDate=null){
  const merged=mergeSpans(spans),measured=merged.map(([a,z])=>measureSpan(a,z));
  const totalDays=measured.reduce((s,x)=>s+x.totalDays,0),anchor=anchorDate||merged[0]?.[0]||null;
  if(!totalDays)return {months:0,residualDays:0,exactMonths:0,totalDays:0,spans:[],anchorDate:anchor,virtualEndExclusive:anchor};
  const virtualEndExclusive=shiftDays(anchor,totalDays),m=measureSpan(anchor,shiftDays(virtualEndExclusive,-1));
  return {months:m.wholeMonths,residualDays:m.residualDays,exactMonths:m.exactMonths,totalDays,spans:measured,anchorDate:anchor,virtualEndExclusive};
 }
 function lastAllowedDate(priorSpans,probeStart,limitMonths,maxDate,anchorDate=null){
  if(!probeStart||!maxDate||probeStart>maxDate)return null;
  const maxTest=measureUnion([...priorSpans,[probeStart,maxDate]],anchorDate);
  if(maxTest.exactMonths<=limitMonths+1e-9)return maxDate;
  if(measureUnion([...priorSpans,[probeStart,probeStart]],anchorDate).exactMonths>limitMonths+1e-9)return null;
  let lo=0,hi=daysBetween(probeStart,C.nextDay(maxDate))-1,best=probeStart;
  while(lo<=hi){const mid=Math.floor((lo+hi)/2),cand=shiftDays(probeStart,mid);if(measureUnion([...priorSpans,[probeStart,cand]],anchorDate).exactMonths<=limitMonths+1e-9){best=cand;lo=mid+1;}else hi=mid-1;}
  return best;
 }
 const DEFAULT_FREE_DESIGNATION_ROLE_KEYS=['DIRETOR_ADMINISTRATIVO','DIRETOR_RECURSOS_HUMANOS','DIRETOR_FINANCEIRO','TESOUREIRO','DIRETOR_COMUNICACAO'];
 const seatOf=rk=>['DIRETOR_FINANCEIRO','TESOUREIRO'].includes(rk)?'__FINANCEIRO__':rk;
 const isElective=rk=>['PRESIDENTE','VICE_PRESIDENTE'].includes(rk);
 const isPermanentDirector=r=>r&&r.group==='DIRETORIA'&&r.roleKey!=='DIRETOR_TEMPORARIO';
 // Controlled accumulation validator (Decisão 01 — 26/12/2026).
 // Never allows Pres+Vice, Pres/Vice+permanent directorship, or duplicate seat.
 // Allows temporary office accumulation and collegially-approved dual permanent directorship.
 function validateAccumulation(get,existingFunctions,newRole,newSegments,options={}){
  if(!newRole||newRole.group!=='DIRETORIA')return {allowed:true,accumulationKind:'NON_DIRECTOR',requiresCollegialAuthorization:false};
  const O=f4MemberOccupations_();
  const bounds=f=>({a:C.civilStart(f.startDate),z:C.civilStart(C.nextDay(f.endDateReal||f.endDatePlanned))});
  const overlap=(x,y)=>x.a<y.z&&y.a<x.z;
  const activeNew=(newSegments||[]).filter(O.active);
  const colliding=(existingFunctions||[]).filter(O.active).filter(f=>{
   const r=get('memberRoleCatalog/'+f.idCargo);
   if(r?.group!=='DIRETORIA')return false;
   return activeNew.some(n=>overlap(bounds(f),bounds(n)));
  });
  if(!colliding.length)return {allowed:true,accumulationKind:'SINGLE_OFFICE',requiresCollegialAuthorization:false};
  let requiresCollegial=false,hasTemp=newRole.roleKey==='DIRETOR_TEMPORARIO';
  for(const f of colliding){
   const r=get('memberRoleCatalog/'+f.idCargo);
   if(!r)continue;
   if(seatOf(r.roleKey)===seatOf(newRole.roleKey))return {allowed:false,code:'FUNCTION_EXCLUSIVITY_CONFLICT',reason:'SAME_CANONICAL_SEAT',requiresCollegialAuthorization:false};
   if(isElective(r.roleKey)&&isElective(newRole.roleKey))return {allowed:false,code:'ACCUMULATION_POLICY_VIOLATION',reason:'PRESIDENT_AND_VICE_FORBIDDEN',requiresCollegialAuthorization:false};
   if((isElective(r.roleKey)&&isPermanentDirector(newRole))||(isElective(newRole.roleKey)&&isPermanentDirector(r)))return {allowed:false,code:'ACCUMULATION_POLICY_VIOLATION',reason:'ELECTIVE_AND_PERMANENT_DIRECTOR_FORBIDDEN',requiresCollegialAuthorization:false};
   if(isPermanentDirector(r)&&isPermanentDirector(newRole))requiresCollegial=true;
   if(r.roleKey==='DIRETOR_TEMPORARIO')hasTemp=true;
  }
  if(requiresCollegial&&options.collegialAccumulationApproved!==true){
   return {allowed:false,code:'ACCUMULATION_POLICY_VIOLATION',reason:'DUAL_PERMANENT_DIRECTORSHIP_REQUIRES_COLLEGIAL_APPROVAL',requiresCollegialAuthorization:true};
  }
  return {allowed:true,accumulationKind:requiresCollegial?'DUAL_PERMANENT_APPROVED':(hasTemp?'WITH_TEMPORARY_OFFICE':'ALLOWED'),requiresCollegialAuthorization:requiresCollegial};
 }
 function calendarTenure(get,functions,options={}){
  const activeFns=functions.filter(f4MemberOccupations_().active);
  const TRANS_START='2027-05-19',TRANS_END='2027-05-31';
  const pauseOnSuspension=options.pauseOnSuspension!==false;
  const rawEvents=(options.events||[]).filter(e=>e.effect==='SUSPENSAO'&&!e.suppressed&&e.effectiveDate&&e.endDate);
  const rawSusp=(Array.isArray(options.suspensions)?options.suspensions:[]).filter(s=>s&&s.startDate&&s.endDate&&s.startDate<=s.endDate);
  const allSuspensions=[
   ...rawEvents.map(e=>({startDate:e.effectiveDate,endDate:e.endDate,functionId:e.functionId||null})),
   ...rawSusp.map(s=>({startDate:s.startDate,endDate:s.endDate,functionId:s.functionId||null}))
  ];
  const boardSpans=[],transitionalSpans=[];
  for(const f of activeFns){
   const role=get('memberRoleCatalog/'+f.idCargo);if(role?.group!=='DIRETORIA')continue;
   const end=f.endDateReal||f.endDatePlanned;if(!end||end<f.startDate)continue;
   let effectiveSpans=[[f.startDate,end]];
   if(pauseOnSuspension&&allSuspensions.length){
    const cuts=allSuspensions.filter(s=>!s.functionId||s.functionId===f.id).map(s=>[s.startDate,s.endDate]);
    if(cuts.length)effectiveSpans=subtractSpans(effectiveSpans,cuts);
   }
   for(const [sa,sz]of effectiveSpans){
    boardSpans.push([sa,sz]);
    if(f.origin==='REGIMENTO_TRANSICAO_2026_2027'){
     // Constrain transitional exclusion strictly to [2027-05-19, 2027-05-31] (Decisão 12).
     const ta=sa>TRANS_START?sa:TRANS_START,tz=sz<TRANS_END?sz:TRANS_END;
     if(ta<=tz)transitionalSpans.push([ta,tz]);
    }
   }
  }
  const suspensionSpans=allSuspensions.map(s=>[s.startDate,s.endDate]);
  const historicalSpans=mergeSpans(boardSpans);
  const mergedTransitional=mergeSpans(transitionalSpans);
  const nonTransitionalSpans=mergedTransitional.length?subtractSpans(historicalSpans,mergedTransitional):historicalSpans;
  // Default is FALSE (Decisão 12 / M3 & M6): 13 transitional days do NOT consume 18m/6m limits.
  const countTransitional=options.countTransitionalDaysInLimit===true;
  const limitSpans=countTransitional?historicalSpans:nonTransitionalSpans;
  const rawAnchor=mergeSpans(activeFns.filter(f=>{const r=get('memberRoleCatalog/'+f.idCargo);return r?.group==='DIRETORIA';}).map(f=>[f.startDate,f.endDateReal||f.endDatePlanned]))[0]?.[0]||null;
  const anchor=rawAnchor||historicalSpans[0]?.[0]||null;
  const hMeasured=measureUnion(historicalSpans,anchor),nonTransMeasured=measureUnion(nonTransitionalSpans,anchor),m=measureUnion(limitSpans,anchor),tMeasured=measureUnion(mergedTransitional);
  const priorExtraList=Array.isArray(options.priorExtraordinaryExtensions)?options.priorExtraordinaryExtensions:[];
  const priorExtraSpans=priorExtraList.filter(x=>x.startDate&&x.endDate).flatMap(x=>historicalSpans.map(([a,z])=>[a>x.startDate?a:x.startDate,z<x.endDate?z:x.endDate]).filter(([a,z])=>a<=z));
  const unresolvedPrior=priorExtraList.filter(x=>!x.startDate||!x.endDate).map(x=>x.procedureId);
  const priorExtraMeasured=measureUnion(priorExtraSpans);
  const ordinaryUsedMonths=Math.min(18,m.exactMonths),extraordinaryUsedMonths=Math.max(0,m.exactMonths-18,priorExtraMeasured.exactMonths);
  const extraordinaryByProcedureMonths=Math.max(0,nonTransMeasured.exactMonths-18);
  const transitionalExtraMonths=Math.max(0,extraordinaryUsedMonths-extraordinaryByProcedureMonths);
  const ordinaryRemainingExact=Math.max(0,18-m.exactMonths),extraordinaryRemainingExact=Math.max(0,6-extraordinaryUsedMonths);
  const toMD=(exact)=>({months:Math.floor(exact+1e-9),residualDays:0,exactMonths:exact});
  const duration=(a,z,exact)=>{if(!a||!z||a>=z)return toMD(Math.max(0,exact));const v=measureSpan(a,shiftDays(z,-1));return {months:v.wholeMonths,residualDays:v.residualDays,exactMonths:exact};};
  const end18=anchor&&addCalendarMonths(anchor,18),end24=anchor&&addCalendarMonths(anchor,24),cursor=m.virtualEndExclusive;
  return {
   unit:'MONTHS',ordinaryLimitMonths:18,extraordinaryLimitMonths:6,
   months:m.months,residualDays:m.residualDays,exactMonths:m.exactMonths,totalDays:m.totalDays,spans:m.spans,anchorDate:anchor,virtualEndExclusive:cursor,
   historical:{months:hMeasured.months,residualDays:hMeasured.residualDays,exactMonths:hMeasured.exactMonths,totalDays:hMeasured.totalDays},
   transitional:{days:tMeasured.totalDays,spans:mergedTransitional,countInFutureBalance:countTransitional,countsAsExtraordinaryExtension:false,addsExtraLimitDays:false,transitionalExtraMonths:toMD(transitionalExtraMonths)},
   priorExtensions:{count:priorExtraList.length,records:priorExtraList,nonTransitionalExactMonths:nonTransMeasured.exactMonths,extraordinaryByProcedure:toMD(Math.max(extraordinaryByProcedureMonths,priorExtraMeasured.exactMonths)),unresolvedProcedureIds:unresolvedPrior,accountingState:unresolvedPrior.length?'RECONCILIATION_REQUIRED':'CALCULATED',noArtificialBalanceReset:unresolvedPrior.length===0},
   ordinaryUsed:duration(anchor,cursor&&cursor<end18?cursor:end18,ordinaryUsedMonths),ordinaryRemaining:duration(cursor,end18,ordinaryRemainingExact),
   extraordinaryUsed:priorExtraMeasured.exactMonths>Math.max(0,m.exactMonths-18)?{months:priorExtraMeasured.months,residualDays:priorExtraMeasured.residualDays,exactMonths:extraordinaryUsedMonths}:duration(end18,cursor,extraordinaryUsedMonths),extraordinaryRemaining:priorExtraMeasured.exactMonths>Math.max(0,m.exactMonths-18)?duration(priorExtraMeasured.virtualEndExclusive,addCalendarMonths(priorExtraMeasured.anchorDate,6),extraordinaryRemainingExact):duration(cursor&&cursor>end18?cursor:end18,end24,extraordinaryRemainingExact),
   transitionalDays:tMeasured.totalDays,suspensionsDetected:suspensionSpans,criterion:'FIRST_INVESTITURE_PAUSED_CALENDAR_18_6'
  };
 }
 function priorExtraordinary(get,personId,excludeId){
  const records=get('institutionalGovernanceDrafts/current')?.records||[];
  return records.filter(x=>x.kind==='BOARD_PROCEDURE'&&x.procedure?.type==='EXTRAORDINARY_EXTENSION'&&x.procedure.target?.personId===personId&&x.procedure.enactment?.state==='ENACTED'&&x.id!==excludeId).map(x=>({procedureId:x.id,boardId:x.procedure.boardId,functionId:x.procedure.target.functionId,approvedEndDate:x.procedure.target.endDate,enactedAt:x.procedure.enactment.at,...(x.procedure.enactment.extraordinaryPeriod||{})}));
 }
 function calendarBalance(get,functions,today,options={}){
  const applicable=functions.filter(f=>f.startDate<=today).map(f=>({...f,endDateReal:(f.endDateReal||f.endDatePlanned)>today?today:(f.endDateReal||f.endDatePlanned)}));
  const accrued=calendarTenure(get,applicable,options),committed=calendarTenure(get,functions,options);
  const probeStart=options.probeStart||C.nextDay(today),capDate=options.boardEndDate||addCalendarMonths(probeStart,24);
  const committedSpans=committed.spans.map(s=>[s.startDate,s.endDate]);
  const ordinaryCeilingDate=lastAllowedDate(committedSpans,probeStart,18,capDate,committed.anchorDate);
  const extraordinaryCeilingDate=lastAllowedDate(committedSpans,probeStart,Math.max(18,committed.exactMonths)+committed.extraordinaryRemaining.exactMonths,capDate,committed.anchorDate);
  const alerts=[];
  if(committed.ordinaryRemaining.exactMonths<=1+1e-9&&committed.ordinaryRemaining.exactMonths>0)alerts.push({code:'ORDINARY_LIMIT_NEAR',severity:'WARNING',message:'Saldo ordinário inferior a 1 mês. Novas extensões acima de 18 meses exigirão prorrogação extraordinária.',deadline:ordinaryCeilingDate});
  if(options.currentEndDate&&options.currentEndDate>=today&&daysBetween(today,C.nextDay(options.currentEndDate))<=30)alerts.push({code:'OCCUPATION_EXPIRING_SOON',severity:'WARNING',message:'Vigência individual próxima do término ('+options.currentEndDate+'). Avalie prorrogação ou encerramento.',deadline:options.currentEndDate});
  return {state:committed.priorExtensions.accountingState==='CALCULATED'?'CALCULATED':'PENDING_EVIDENCE',reason:committed.priorExtensions.accountingState==='CALCULATED'?null:'Conferir os intervalos das prorrogações anteriores antes de calcular novo saldo extraordinário.',regime:'REGIMENTO_2026_11_26',unit:'MONTHS',asOf:today,ordinaryLimitMonths:18,extraordinaryLimitMonths:6,accrued,committed,remainingOrdinaryAccrued:accrued.ordinaryRemaining,remainingOrdinaryCommitted:committed.ordinaryRemaining,remainingExtraordinaryAccrued:accrued.extraordinaryRemaining,remainingExtraordinaryCommitted:committed.extraordinaryRemaining,ordinaryCeilingDate,extraordinaryCeilingDate,alerts,notice:'Saldo em meses de calendário (18 ordinários + até 6 extraordinários acumulados). Não constitui autorização automática.'};
 }
 function timelyDecision(p,oldEnd,now){
  const oldEndExcl=C.civilStart(C.nextDay(oldEnd));
  if(now<oldEndExcl)return null;
  if(!p.type.includes('EXTENSION')||!p.consent?.accepted||p.consent.personId!==p.target.personId||p.consent.contentHash!==p.contentHash||!(p.consent.at<oldEndExcl))return null;
  if(!collective(p))return {mode:'TIMELY_DECISION_RECORD_RECOVERY',decisionAt:p.consent.at,recordedAt:now,priorEnd:oldEnd};
  if(p.state!=='APPROVED'||!Number.isSafeInteger(p.openedAt)||!Number.isSafeInteger(p.deadline)||p.openedAt>=oldEndExcl||p.deadline>oldEndExcl)return null;
  const people=p.electorate?.people||[],quorumCount=Number.isInteger(p.electorate?.quorumCount)?p.electorate.quorumCount:people.length,excluded=p.electorate?.excludedPersonIds||[],voters=people.filter(x=>!excluded.includes(x.personId)),votes=p.votes||[];
  if(!people.length||new Set(people.map(x=>x.personId)).size!==people.length||new Set(votes.map(v=>v.personId)).size!==votes.length)return null;
  if(votes.some(v=>!voters.some(x=>x.personId===v.personId)||!['YES','NO','ABSTAIN'].includes(v.choice)||v.contentHash!==p.contentHash||!Number.isSafeInteger(v.at)||v.at<p.openedAt||v.at>=p.deadline||v.at>=oldEndExcl))return null;
  if(votes.filter(v=>v.choice==='YES').length<Math.floor(quorumCount/2)+1)return null;
  const early=p.allowEarlyClose===true&&votes.length===voters.length;
  const decisionAt=early?Math.max(p.openedAt,...votes.map(v=>v.at)):p.deadline;
  if(decisionAt>=oldEndExcl||decisionAt>now||p.closedAt&&p.closedAt<decisionAt)return null;
  return {mode:'TIMELY_DECISION_RECORD_RECOVERY',decisionAt,recordedAt:now,priorEnd:oldEnd};
 }
 // A semester is a documented canonical period, never a fixed 180 days.
 // Overlapping appointments count each civil day only once in the same period.
 function tenure(get,functions,termUnits){
  functions=functions.filter(f4MemberOccupations_().active);
  N(Array.isArray(termUnits)&&termUnits.every(t=>C.id(t.termId)&&[1,2].includes(t.semesterUnits))&&new Set(termUnits.map(t=>t.termId)).size===termUnits.length,'TENURE_EVIDENCE_REQUIRED');let total=0,afterElection=0;const groups={};
  const elected=functions.filter(f=>['PRESIDENTE','VICE_PRESIDENTE'].includes(get('memberRoleCatalog/'+f.idCargo)?.roleKey));
  const electedEnd=elected.length?Math.max(...elected.map(f=>C.civilStart(C.nextDay(f.endDateReal||f.endDatePlanned)))):null;
  for(const f of functions){const role=get('memberRoleCatalog/'+f.idCargo);if(role?.group!=='DIRETORIA')continue;const term=get('memberGovernanceTerms/'+f.idTermo),units=termUnits.find(t=>t.termId===f.idTermo)?.semesterUnits;N(term&&[1,2].includes(units),'TENURE_EVIDENCE_REQUIRED');
   const a=C.civilStart(f.startDate),z=C.civilStart(C.nextDay(f.endDateReal||f.endDatePlanned)),ta=C.civilStart(term.startDate),tz=C.civilStart(C.nextDay(term.endDate));N(a>=ta&&z<=tz,'TENURE_EVIDENCE_REQUIRED');(groups[f.idTermo]||(groups[f.idTermo]={ta,tz,units,spans:[]})).spans.push([a,z]);
  }
  // Different period IDs may not overlap: unresolved historical aliases need evidence.
  const gs=Object.values(groups).sort((a,b)=>a.ta-b.ta);for(let i=1;i<gs.length;i++)N(gs[i-1].tz<=gs[i].ta,'TENURE_EVIDENCE_REQUIRED');
  for(const g of gs){const merged=[];for(const span of g.spans.sort((a,b)=>a[0]-b[0])){const last=merged.at(-1);if(last&&span[0]<=last[1])last[1]=Math.max(last[1],span[1]);else merged.push([...span]);}for(const [a,z]of merged){total+=(z-a)/(g.tz-g.ta)*g.units;if(electedEnd!==null)afterElection+=Math.max(0,z-Math.max(a,electedEnd))/(g.tz-g.ta)*g.units;}}
  return {semesterEquivalents:total,postElectedSemesterEquivalents:afterElection,hasElectedHistory:electedEnd!==null,criterion:'UNION_OF_CIVIL_DAYS_OVER_DOCUMENTED_PERIODS'};
 }
 function balance(get,functions,termUnits,today){
  const applicable=functions.filter(f=>f.startDate<=today),accrued=tenure(get,applicable.map(f=>({...f,endDateReal:(f.endDateReal||f.endDatePlanned)>today?today:(f.endDateReal||f.endDatePlanned)})),termUnits),committed=tenure(get,functions,termUnits);
  const remaining=s=>Math.max(0,Math.min(3-s.semesterEquivalents,s.hasElectedHistory?1-s.postElectedSemesterEquivalents:3));
  return {state:'CALCULATED',asOf:today,accrued,committed,remainingAccrued:remaining(accrued),remainingAfterDocumentedTerms:remaining(committed),notice:'Saldo documental não autoriza prorrogação; fundamento, revisão, período e competência são revalidados.'};
 }
 const ENROLLMENT_GUIDANCE={
  MISSING:'Nenhuma comprovação vigente de matrícula regular em Agronomia foi encontrada. Ainda não há comando de emissão no Portal; solicite conferência e registro administrativo/RH competente antes de efetivar.',
  EXPIRED:'A comprovação anterior de matrícula regular expirou. Ainda não há comando de renovação no Portal; solicite nova conferência e registro administrativo/RH competente antes de efetivar.',
  NEEDS_REVIEW:'A comprovação ou o curso cadastrado requer revisão administrativa (inativa, curso divergente, data futura ou registro inválido). Corrija a conferência pelo fluxo administrativo/RH competente antes de efetivar.'
 };
 function evaluateRegularEnrollment(get,config,personId,basisDoc,now,options={}){
  const isV4=basisDoc?.schemaVersion==='member-board-effect-basis-v4'&&basisDoc.normativeRegime==='REGIMENTO_2026_11_26';
  if(!isV4)return {required:false,status:'NOT_REQUIRED',courseEligible:true,evidenceRef:null,validUntil:null,guidance:''};
  const priv=get('memberPrivateProfiles/'+personId)||null;
  const courseIds=Array.isArray(basisDoc.agronomyCourseIds)?basisDoc.agronomyCourseIds:[];
  const courseEligible=Boolean(courseIds.length>0&&typeof priv?.courseId==='string'&&courseIds.includes(priv.courseId));
  const explicitRef=typeof options.explicitRef==='string'&&options.explicitRef?options.explicitRef:null;
  let rawDocs=[];
  if(explicitRef){
   if(C.id(explicitRef)){
    const doc=get('memberEvidenceAttestations/'+explicitRef);
    if(doc)rawDocs=[doc];
   }
  }else if(Array.isArray(options.prefetchedAttestations)){
   rawDocs=options.prefetchedAttestations.filter(a=>a&&a.holderId===personId&&a.effect==='REGULAR_ENROLLMENT_VERIFIED');
  }else if(config){
   const db=F.connect(config),root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
   const docPrefix='projects/'+config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
   let cursor=null;
   for(let page=0;page<5;page++){
    const rows=db.query({collection:'memberEvidenceAttestations',filters:[{field:'holderId',op:'EQUAL',value:personId}],limit:20,order:[{field:'__name__',direction:'ASCENDING'}],...(cursor?{cursor:[cursor]}:{})});
    for(const row of rows){const doc=get(row.path);if(doc)rawDocs.push(doc);}
    if(rows.length<20)break;
    N(page<4,'SCOPE_TOO_LARGE');
    cursor=new F.DocumentReference(docPrefix+rows.at(-1).path);
   }
   rawDocs=rawDocs.filter(a=>a&&a.holderId===personId&&a.effect==='REGULAR_ENROLLMENT_VERIFIED');
  }
  const relevant=explicitRef?rawDocs:rawDocs;
  let needsReview=false,latestExpiredMs=null,bestValid=null,bestValidVerifiedAt=-1,bestValidExpiresAt=null;
  for(const raw of relevant){
   if(explicitRef&&(raw.holderId!==personId||raw.effect!=='REGULAR_ENROLLMENT_VERIFIED')){continue;}
   let att;
   try{att=f4MemberEvidence_().validate(raw);}catch{needsReview=true;continue;}
   if(att.active!==true){needsReview=true;continue;}
   const vMs=C.ms(att.verifiedAt),eMs=C.ms(att.expiresAt);
   if(vMs>now){needsReview=true;continue;}
   if(now>=eMs){if(latestExpiredMs===null||eMs>latestExpiredMs)latestExpiredMs=eMs;continue;}
   // Strict course-binding & content-integrity verification (Onda 2C.1-A):
   // Never auto-accept an attestation when no trustworthy source binds it to the holder and pertinent course.
   const contentDoc=get('memberEvidenceContents/'+att.contentHash);
   const targetCourseIds=att.targetResourceIds.filter(r=>r.startsWith('memberCourseCatalog/')).map(r=>r.slice('memberCourseCatalog/'.length));
   const targetPersonIds=att.targetResourceIds.map(r=>/^member(Identities|PrivateProfiles|CurrentStates)\/([A-Za-z0-9_-]{1,48})$/.exec(r)?.[2]||null).filter(Boolean);
   if(targetPersonIds.some(id=>id!==personId)){needsReview=true;continue;}
   const hasOwnPersonTarget=targetPersonIds.includes(personId);
   let boundCourseId=null;
   if(contentDoc){
    if(f4MemberActContent_().digest(contentDoc)!==att.contentHash){needsReview=true;continue;}
    const holderInContent=contentDoc.holderId!==undefined?contentDoc.holderId:(contentDoc.personId!==undefined?contentDoc.personId:contentDoc.facts?.personId);
    if(holderInContent!==undefined){
     if(typeof holderInContent!=='string'||holderInContent!==personId){needsReview=true;continue;}
    }else if(!hasOwnPersonTarget){
     // When content does not state the holder explicitly, the evidence set MUST bind the holder via targetResourceIds.
     needsReview=true;continue;
    }
    const candidateCourse=contentDoc.courseId!==undefined?contentDoc.courseId:contentDoc.facts?.courseId;
    if(typeof candidateCourse!=='string'||!C.id(candidateCourse)){needsReview=true;continue;}
    boundCourseId=candidateCourse;
    if(targetCourseIds.length>0&&(targetCourseIds.length!==1||targetCourseIds[0]!==boundCourseId)){needsReview=true;continue;}
   }else{
    const allowLegacy=options.allowLegacyTargetCourseBinding===true||basisDoc.allowLegacyEnrollmentCourseBinding===true;
    if(allowLegacy&&hasOwnPersonTarget&&targetCourseIds.length===1&&C.id(targetCourseIds[0])){
     boundCourseId=targetCourseIds[0];
    }else{
     needsReview=true;continue;
    }
   }
   if(boundCourseId!==priv?.courseId||!courseIds.includes(boundCourseId)){needsReview=true;continue;}
   if(!bestValid||vMs>bestValidVerifiedAt||(vMs===bestValidVerifiedAt&&att.id.localeCompare(bestValid.id)>0)){bestValid=att;bestValidVerifiedAt=vMs;bestValidExpiresAt=eMs;}
  }
  if(bestValid&&courseEligible)return {required:true,status:'VALID',courseEligible:true,evidenceRef:bestValid.id,validUntil:bestValidExpiresAt,guidance:''};
  if(bestValid&&!courseEligible)return {required:true,status:'NEEDS_REVIEW',courseEligible:false,evidenceRef:null,validUntil:bestValidExpiresAt,guidance:'O curso cadastrado não corresponde a Agronomia na base vigente. Solicite revisão cadastral administrativa/RH antes de efetivar.'};
  if(needsReview)return {required:true,status:'NEEDS_REVIEW',courseEligible,evidenceRef:null,validUntil:latestExpiredMs,guidance:ENROLLMENT_GUIDANCE.NEEDS_REVIEW};
  if(latestExpiredMs!==null)return {required:true,status:'EXPIRED',courseEligible,evidenceRef:null,validUntil:latestExpiredMs,guidance:ENROLLMENT_GUIDANCE.EXPIRED};
  return {required:true,status:'MISSING',courseEligible,evidenceRef:null,validUntil:null,guidance:ENROLLMENT_GUIDANCE.MISSING};
 }
 function resolve(get,o,r,auth,c){
  const p=r.procedure,now=o.clock(),automatic=o.automatic===true?f4BoardAutomation_().authority(get,o,r):null,actor=automatic?automatic.actor:auth.actor.actor.h.id,B=f4BoardProcedures_();
  N(r.kind==='BOARD_PROCEDURE'&&['RECORDED','APPROVED'].includes(p.state)&&p.enactment?.state!=='ENACTED','PROCEDURE_NOT_APPROVED');
  const vacantTemporaryOffice=p.type==='TEMPORARY_OFFICE'&&!p.target?.personId;
  N(c.boardProcedures?.enabled&&c.boardProcedures.actions.includes('BP_ENACT')&&c.boardProcedures.types.includes(p.type)&&c.boardProcedures.boardIds.includes(p.boardId)&&(vacantTemporaryOffice||(automatic?c.boardProcedures.targetPersonIds.includes(p.target.personId):B.targetAllowed(get,o,c,p.type,p.boardId,p.target.personId,auth))),'SCOPE_INVALID');
  const own=automatic?[]:auth.actor.derived.currentDirectors.filter(f=>f.idDiretoria===p.boardId),pres=own.length>0&&(own.some(f=>f.roleKey==='PRESIDENTE')||(typeof f4PresidentialAuthority_==='function'&&f4PresidentialAuthority_().resolve(get,actor,p.boardId,now,{config:o.config,allowQuery:!!o.config,requireBoard:true,requireReason:true}).authorized));N(automatic||own.length,'AUTHORIZATION_DENIED');
  if(automatic)N(p.type==='EXTRAORDINARY_EXTENSION','AUTHORIZATION_DENIED');
  else if(p.type==='VOLUNTARY_EXIT')N(actor===p.target.personId||pres,'SELF_REQUIRED');
  else if(p.type==='ADVISOR_APPOINTMENT'){const responsible=get('memberFunctions/'+p.target.responsibleFunctionId);N(pres||responsible?.idPessoa===actor&&own.some(f=>f.idVigencia===responsible.id),'AUTHORIZATION_DENIED');}
  else if(p.type==='ADVISOR_END'){const records=get('institutionalGovernanceDrafts/current')?.records||[],advFn=get('memberFunctions/'+p.target.functionId),resp=B.resolveAdvisorResponsibility(get,records,advFn||{id:p.target.functionId},p.boardId,now),isOwnResp=resp.status==='LINKED_ACTIVE'&&resp.responsiblePersonId===actor&&own.some(f=>f.idVigencia===resp.responsibleFunctionId);N(pres||isOwnResp,resp.status==='LINKED_ACTIVE'?'AUTHORIZATION_DENIED':'ADVISOR_RESPONSIBILITY_UNRESOLVED');}
  else N(pres,'PRESIDENT_REQUIRED');
  N(B.hash(B.content(p))===p.contentHash,'CONTENT_VERSION_CONFLICT');
  if(collective(p)){N(p.state==='APPROVED'&&B.hash(B.composition(get,o,p.boardId))===B.hash(B.electorateBase?B.electorateBase(p.electorate):p.electorate),'COMPOSITION_CHANGED');N(B.outcome({...p,state:'OPEN'},now)==='APPROVED','PROCEDURE_NOT_APPROVED');}
  if(p.type.includes('EXTENSION'))N(p.consent?.accepted===true&&p.consent.personId===p.target.personId&&p.consent.contentHash===p.contentHash,'DEFENSE_OR_CONSENT_PENDING');
  if(['DIRECTOR_DISMISSAL','DIRECTOR_WARNING','DIRECTOR_SUSPENSION'].includes(p.type)){N(B.noticeReady(p,now),'DEFENSE_OR_CONSENT_PENDING');if(!p.defense)defenseBasis(get,c,p,now);}
  const {basis,ref,contentHash}=evidence(get,c,p,now),t=p.target,board=get('memberGovernanceBoards/'+p.boardId),today=new Date(now-4*3600000).toISOString().slice(0,10);
  N(board&&board.startDate<=today&&today<=board.endDate,'BOARD_NOT_CURRENT');N(board.revision===p.targetSnapshot.boardRevision,'REVISION_CONFLICT');
  // Autonomous vacant TEMPORARY_OFFICE (Regimento 26/11/2026, art. 21): creates ONLY the role catalog record,
  // with zero fictional person, zero memberFunctions and zero permissions granted.
  if(vacantTemporaryOffice){
   N(C.id(basis.advisorRoleByScope.TEMPORARY_SCOPE)&&f4MemberContracts_().scopes.includes(basis.advisorRoleByScope.TEMPORARY_SCOPE),'M13_ACT_INVALID');
   N(t.startDate>=today&&t.endDate<=board.endDate,'TERM_OUTSIDE_BOARD');
   const scope=basis.advisorRoleByScope.TEMPORARY_SCOPE,roleId='CARGO_'+r.id.slice(4);
   N(!get('memberRoleCatalog/'+roleId),'REVISION_CONFLICT');
   const role={schemaVersion:'m1-memberRoleCatalog-v2',id:roleId,revision:1,origin:'BOARD_PROCEDURE',roleKey:'DIRETOR_TEMPORARIO',group:'DIRETORIA',active:true,boardId:p.boardId,scopeKey:scope,procedureId:r.id,name:t.roleName,startDate:t.startDate,endDate:t.endDate,advisoryAllowed:t.advisoryAllowed,...(typeof t.freeDismissalAllowed==='boolean'?{freeDismissalAllowed:t.freeDismissalAllowed}:{})};
   return {documentaryAuthorization:copy(basis.procedureRequirements[p.type]||null),id:roleId,expected:0,changes:[{path:'memberRoleCatalog/'+roleId,expectedRevision:0,data:role}],now,boardExpected:{},mode:'M13',deadline:auth.validUntil,evidence:{ref,contentHash},summary:null,functionId:null,roleId,responsibleFunctionId:null,vacantRoleOnly:true};
  }
  const authority=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS')),loaded=f4MemberAuthz_().load(get,p.target.personId,authority),M=loaded.M,d=loaded.d;
  if(p.type==='ADMINISTRATIVE_DISMISSAL')N(basis.schemaVersion==='member-board-effect-basis-v4','ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED');
  N(loaded.h.revision===p.targetSnapshot.personRevision,'REVISION_CONFLICT');
  const state=M.derive(d,t.personId,loaded.h.revision,now);if(p.type==='ADVISOR_END')N(!d['memberIdentities/'+t.personId]?.technicalAccount,'MEMBER_NOT_ELIGIBLE');else N(!state.state.blocked&&B.eligibleState(p.type,state.state.state),'MEMBER_NOT_ELIGIBLE');
  const O=f4MemberOccupations_(),originals=M.rows(d,'memberFunctions'),old=t.functionId?d['memberFunctions/'+t.functionId]:null;let fn,role,roleChange=null,segments=null,resolvedEnrollmentRef=null;
  if(p.type==='DIRECTOR_APPOINTMENT'||p.type==='TEMPORARY_OFFICE'){
   const isRegimento2026=basis.schemaVersion==='member-board-effect-basis-v4'&&basis.normativeRegime==='REGIMENTO_2026_11_26';
   if(isRegimento2026&&!old){
    const enroll=evaluateRegularEnrollment(get,o.config,t.personId,basis,now,{explicitRef:t.enrollmentEvidenceRef||null});
    N(enroll.status==='VALID'&&enroll.courseEligible&&C.id(enroll.evidenceRef),'AGRONOMY_COURSE_REQUIRED');
    resolvedEnrollmentRef=enroll.evidenceRef;
   }
  }
  const isRegimento2026=basis.schemaVersion==='member-board-effect-basis-v4'&&basis.normativeRegime==='REGIMENTO_2026_11_26';
  const decoupled=isRegimento2026&&basis.decoupledFromTerms===true;
  if(old){const occActive=O.members(originals,old).filter(O.active);const openAdvisory=p.type==='ADVISOR_END'&&occActive.some(s=>s.endDateReal===null&&C.civilStart(C.nextDay(s.endDatePlanned))>now);N(old.revision===p.targetSnapshot.functionRevision&&old.endDateReal===null&&(state.currentFunctions.some(f=>occActive.some(s=>s.id===f.idVigencia))||openAdvisory),'REVISION_CONFLICT');role=get('memberRoleCatalog/'+old.idCargo);N(role?.active,'TARGET_FUNCTION_INVALID');
   if(p.type!=='VOLUNTARY_EXIT')N(!['PRESIDENTE','VICE_PRESIDENTE'].includes(role.roleKey),'ELECTIVE_ROLE_PROTECTED');
   if(p.type==='ADMINISTRATIVE_DISMISSAL'){
    const tempAllowed=role.schemaVersion==='m1-memberRoleCatalog-v2'&&role.freeDismissalAllowed===true;
    const permAllowed=Array.isArray(basis.freeDesignationRoleKeys)&&basis.freeDesignationRoleKeys.includes(role.roleKey);
    N(tempAllowed||permAllowed,'ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED');
   }
   if(p.type==='ADVISOR_END')N(role.group==='ASSESSORIA','TARGET_FUNCTION_INVALID');else N(role.group==='DIRETORIA','TARGET_FUNCTION_INVALID');
   const end=['DIRECTOR_DISMISSAL','ADMINISTRATIVE_DISMISSAL'].includes(p.type)?(p.type==='ADMINISTRATIVE_DISMISSAL'?(t.endDate||today):today):(t.endDate||today);
   if(['DIRECTOR_WARNING','DIRECTOR_SUSPENSION'].includes(p.type)){
    // Warning preserves the seat without event; suspension records canonical SUSPENSAO interval while preserving titularity.
    fn=copy(old);segments=null;
   }else{
    N((p.type==='VOLUNTARY_EXIT'?C.civilStart(C.nextDay(end))>p.createdAt:end>=today)&&end>=old.startDate&&end<=board.endDate,'TERM_OUTSIDE_BOARD');
    if(p.type.includes('EXTENSION')){segments=O.extend(get,originals,old,end,{decoupledFromTerms:decoupled});fn=segments.find(f=>f.id===old.id)||copy(old);}
    else{segments=O.close(originals,old,end);fn=segments.find(f=>f.id===old.id)||copy(old);}
   }
  }else{
   N(t.startDate>=today&&t.endDate<=board.endDate,'TERM_OUTSIDE_BOARD');const link=d['memberLinks/'+t.linkId];N(link&&link.idPessoa===t.personId&&link.type===(p.type==='ADVISOR_APPOINTMENT'?state.state.state:'MEMBRO_EFETIVO')&&link.startDate<=t.startDate&&(!link.endDate||link.endDate>=t.endDate),'MEMBER_NOT_ELIGIBLE');
   let roleId=t.roleId,scope;
   if(p.type==='ADVISOR_APPOINTMENT'){const responsible=get('memberFunctions/'+t.responsibleFunctionId);const respRole=responsible&&get('memberRoleCatalog/'+responsible.idCargo);N(responsible&&respRole&&respRole.roleKey!=='VICE_PRESIDENTE'&&(respRole.schemaVersion!=='m1-memberRoleCatalog-v2'||respRole.advisoryAllowed===true)&&B.composition(get,o,p.boardId).people.some(x=>x.functions.some(f=>f.id===responsible.id))&&t.endDate<=(responsible.endDateReal||responsible.endDatePlanned),'RESPONSIBLE_DIRECTOR_INVALID');scope=responsible.scopeKey;roleId=basis.advisorRoleByScope[scope];}
   if(p.type==='TEMPORARY_OFFICE'){N(C.id(basis.advisorRoleByScope.TEMPORARY_SCOPE)&&f4MemberContracts_().scopes.includes(basis.advisorRoleByScope.TEMPORARY_SCOPE),'M13_ACT_INVALID');scope=basis.advisorRoleByScope.TEMPORARY_SCOPE;roleId='CARGO_'+r.id.slice(4);role={schemaVersion:'m1-memberRoleCatalog-v2',id:roleId,revision:1,origin:'BOARD_PROCEDURE',roleKey:'DIRETOR_TEMPORARIO',group:'DIRETORIA',active:true,boardId:p.boardId,scopeKey:scope,procedureId:r.id,name:t.roleName,startDate:t.startDate,endDate:t.endDate,advisoryAllowed:t.advisoryAllowed,...(typeof t.freeDismissalAllowed==='boolean'?{freeDismissalAllowed:t.freeDismissalAllowed}:{})};N(!get('memberRoleCatalog/'+roleId),'REVISION_CONFLICT');roleChange={path:'memberRoleCatalog/'+roleId,expectedRevision:0,data:role};}
   else{
    const candidateRole=get('memberRoleCatalog/'+roleId);
    const isAutonomousTemp=p.type==='DIRECTOR_APPOINTMENT'&&candidateRole?.schemaVersion==='m1-memberRoleCatalog-v2'&&candidateRole.active===true&&candidateRole.roleKey==='DIRETOR_TEMPORARIO'&&candidateRole.boardId===p.boardId;
    N(isAutonomousTemp||basis.allowedRoleIds.includes(roleId),'SCOPE_INVALID');
    role=candidateRole;N(role?.active&&!['PRESIDENTE','VICE_PRESIDENTE'].includes(role.roleKey),'ELECTIVE_ROLE_PROTECTED');
    if(isAutonomousTemp){N(t.startDate>=role.startDate&&t.endDate<=role.endDate,'TERM_OUTSIDE_BOARD');scope=role.scopeKey;}
    else scope=f4MemberContracts_().roles[role.roleKey]?.[1];
    N(role.group===(p.type==='ADVISOR_APPOINTMENT'?'ASSESSORIA':'DIRETORIA'),'TARGET_FUNCTION_INVALID');
   }
   const id='VIG_'+r.id.slice(4);N(!get('memberFunctions/'+id),'REVISION_CONFLICT');
   if(decoupled){
    fn={schemaVersion:'m1-memberFunctions-v4',id,revision:1,origin:'BOARD_PROCEDURE',occupationId:id,cancelled:false,idPessoa:t.personId,idVinculo:t.linkId,idCargo:roleId,scopeKey:scope,idDiretoria:p.boardId,idTermo:null,startDate:t.startDate,endDatePlanned:t.endDate,endDateReal:null};
    segments=[fn];
   }else{
    const periods=O.periods(get,p.boardId,t.startDate,t.endDate);
    fn={schemaVersion:'m1-memberFunctions-v2',id,revision:1,origin:'BOARD_PROCEDURE',idPessoa:t.personId,idVinculo:t.linkId,idCargo:roleId,scopeKey:scope,idDiretoria:p.boardId,idTermo:periods[0].termId,startDate:t.startDate,endDatePlanned:periods[0].endDate,endDateReal:null};
    segments=periods.map((period,index)=>({...copy(fn),schemaVersion:'m1-memberFunctions-v3',occupationId:id,cancelled:false,id:index?'VIG_'+C.hash({occupationId:id,termId:period.termId,startDate:period.startDate}).slice(0,32):id,idTermo:period.termId,startDate:period.startDate,endDatePlanned:period.endDate}));fn=segments[0];
   }
  }
  segments=segments||[fn];const ids=new Set(segments.map(f=>f.id)),all=originals.filter(f=>!ids.has(f.id)),nextFunctions=[...all,...segments];O.validate(nextFunctions);
  const nextGet=path=>path==='memberRoleCatalog/'+role.id?role:get(path),bounds=f=>M.interval(f.startDate,f.endDateReal||f.endDatePlanned),overlap=(a,b)=>a.a<b.z&&b.a<a.z;
  const accCheck=validateAccumulation(nextGet,all,role,segments,{collegialAccumulationApproved:p.collegialAccumulationApproved===true});
  N(accCheck.allowed,accCheck.code||'FUNCTION_EXCLUSIVITY_CONFLICT');
  // The authority epoch read/write serializes this bounded inventory with every
  // canonical Membros function mutation, including concurrent appointments.
  // For DIRETORIA: enforce single-occupant seat exclusivity.
  // For ASSESSORIA (Decisão 04): allow multiple distinct occupants with no fixed headcount cap.
  const db=F.connect(o.config);let cursor;for(let page=0;page<10;page++){const rows=db.query({collection:'memberFunctions',filters:[{field:'idDiretoria',op:'EQUAL',value:p.boardId}],limit:20,order:[{field:'__name__',direction:'ASCENDING'}],...(cursor?{cursor:[cursor]}:{})});for(const row of rows){const f=get(row.path);const otherRole=f&&get('memberRoleCatalog/'+f.idCargo);const conflict=role.group==='DIRETORIA'?(f&&(f.idCargo===fn.idCargo||(otherRole?.group==='DIRETORIA'&&seatOf(otherRole.roleKey)===seatOf(role.roleKey)))):(f&&f.idPessoa===fn.idPessoa&&f.idCargo===fn.idCargo);N(ids.has(f.id)||!O.active(f)||!conflict||!segments.filter(O.active).some(n=>overlap(bounds(f),bounds(n))),'FUNCTION_EXCLUSIVITY_CONFLICT');}if(rows.length<20)break;N(page<9,'SCOPE_TOO_LARGE');cursor=new F.DocumentReference('projects/'+o.config.projectId+'/databases/(default)/documents/'+(f4DevBoundary_().root?f4DevBoundary_().root+'/':'')+rows.at(-1).path);}
  const applyExtraCheck=p.type==='EXTRAORDINARY_EXTENSION';
  const priorExtraList=isRegimento2026||applyExtraCheck?priorExtraordinary(get,t.personId,r.id):[];
  if(applyExtraCheck){const unresolved=priorExtraList.filter(x=>!x.startDate||!x.endDate);N(!unresolved.length,'TENURE_EVIDENCE_REQUIRED');}
  const needsSummary=role.group==='DIRETORIA'&&['DIRECTOR_APPOINTMENT','TEMPORARY_OFFICE','ORDINARY_EXTENSION','EXTRAORDINARY_EXTENSION'].includes(p.type);
  const summary=needsSummary?(isRegimento2026?calendarTenure(nextGet,nextFunctions,{events:M.rows(d,'memberEvents'),priorExtraordinaryExtensions:priorExtraList,pauseOnSuspension:basis.transitionalPolicy.pauseOnSuspension,countTransitionalDaysInLimit:basis.transitionalPolicy.countTransitionalDaysInLimit}):tenure(nextGet,nextFunctions,basis.termUnits)):null;
  if(summary){
   if(isRegimento2026){
    if(p.type!=='EXTRAORDINARY_EXTENSION')N(summary.exactMonths<=18+1e-9,'TENURE_LIMIT_EXCEEDED');
    else N(summary.extraordinaryUsed.exactMonths<=6+1e-9&&summary.exactMonths<=24+1e-9,'TENURE_LIMIT_EXCEEDED');
   }else if(p.type!=='EXTRAORDINARY_EXTENSION'){
    N(summary.semesterEquivalents<=3+1e-10&&(!summary.hasElectedHistory||summary.postElectedSemesterEquivalents<=1+1e-10),'TENURE_LIMIT_EXCEEDED');
   }
  }
  if(!['DIRECTOR_WARNING','DIRECTOR_SUSPENSION'].includes(p.type))for(const segment of segments)if(!O.modern(segment))segment.schemaVersion='m1-memberFunctions-v2';
  const changes=p.type==='DIRECTOR_WARNING'?[]:p.type==='DIRECTOR_SUSPENSION'?(()=>{const sid='EVT_'+o.operationId;N(!get('memberEvents/'+sid),'OPERATION_CONFLICT');return [{path:'memberEvents/'+sid,expectedRevision:0,data:{schemaVersion:'m1-memberEvents-v1',id:sid,revision:1,origin:'BOARD_PROCEDURE',idPessoa:t.personId,idVinculo:old.idVinculo,type:'SUSPENSAO',effect:'SUSPENSAO',effectiveDate:t.suspensionStartDate,endDate:t.suspensionEndDate,supersedes:null,correctionPath:null,prior:null}}];})():[...(roleChange?[roleChange]:[]),...segments.map(f=>({path:'memberFunctions/'+f.id,expectedRevision:originals.find(x=>x.id===f.id)?.revision||0,data:f}))];
  if(!['DIRECTOR_WARNING','DIRECTOR_SUSPENSION'].includes(p.type))for(const changed of segments){const old=originals.find(f=>f.id===changed.id);if(!old)continue;const fn=changed,id='EVT_'+(old.id===t.functionId?o.operationId:C.hash({operationId:o.operationId,functionId:old.id}).slice(0,32));N(!get('memberEvents/'+id),'OPERATION_CONFLICT');changes.push({path:'memberEvents/'+id,expectedRevision:0,data:{schemaVersion:'m1-memberEvents-v1',id,revision:1,origin:'BOARD_PROCEDURE',idPessoa:t.personId,idVinculo:fn.idVinculo,type:'RETIFICACAO',effect:null,effectiveDate:today,endDate:null,supersedes:null,correctionPath:'memberFunctions/'+fn.id,prior:copy(old)}});}
  if(automatic)N(['member-board-effect-basis-v3','member-board-effect-basis-v4'].includes(basis.schemaVersion),'M13_ACT_INVALID');
  return {documentaryAuthorization:collective(p)&&['member-board-effect-basis-v2','member-board-effect-basis-v3','member-board-effect-basis-v4'].includes(basis.schemaVersion)?copy(basis.procedureRequirements[p.type]):null,id:t.personId,expected:loaded.h.revision,changes,now,boardExpected:{},mode:'M13',deadline:automatic?automatic.validUntil:auth.validUntil,evidence:{ref,contentHash},summary,functionId:fn.id,responsibleFunctionId:t.responsibleFunctionId||null,...(resolvedEnrollmentRef?{enrollmentEvidenceRef:resolvedEnrollmentRef}:{})};
 }
 return {resolve,evaluateRegularEnrollment,tenure,balance,basis,evidence,defenseBasis,DEFAULT_FREE_DESIGNATION_ROLE_KEYS,validateAccumulation,addCalendarMonths,daysBetween,mergeSpans,subtractSpans,measureSpan,measureUnion,lastAllowedDate,calendarTenure,priorExtraordinary,calendarBalance,timelyDecision};
}
