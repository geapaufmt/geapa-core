// Canonical academic semester calculation, calendar resolution, contestation
// validation, and read contract for Onda 2B.1 (academic-semester-evaluation-v1).
// Never requires raw RGA presence (supports RET-03 purged identifiers when
// entrySemester is preserved). Never exposes raw RGA, proofs, or justifications.
function f4AcademicPeriod_(){
 const C=f4Core_(),N=C.need;
 const SEM_RE=/^(19\d{2}|20\d{2}|2100)\/([12])$/;
 const DATE_RE=/^\d{4}-\d{2}-\d{2}$/;
 const CONTESTATION_EVIDENCE_TYPES=Object.freeze([
  'ACADEMIC_DECLARATION',
  'ACADEMIC_TRANSCRIPT',
  'LEAVE_OR_RETURN_PROOF',
  'EQUIVALENT_ACADEMIC_PROOF'
 ]);
 const ORIGIN_LABELS=Object.freeze({
  MASK_DERIVED_ENTRY_ESTIMATE:'Estimativa derivada de máscara confiável e calendário letivo',
  DECLARED_ENTRY_ESTIMATE:'Estimativa com base em ingresso declarado/conferido e calendário letivo',
  VERIFIED_CONTESTATION_PROGRESSION:'Semestre conferido por contestação deferida (com progressão automática)',
  INSUFFICIENT_BASIS:'Base insuficiente para cálculo — conferência recomendada'
 });
 const ELECTORAL_SUFFICIENCY_NOTE='Estimativa ou progressão cadastral não comprova matrícula regular; a suficiência eleitoral depende do critério admitido pela Diretoria (Regimento Interno, art. 28, § 8º).';
 const MEDICAL_TERM_RE=/\b(atestado\s+m[eé]dico|laudo\s+m[eé]dico|cid[\s-]*10|diagn[oó]stico\s+m[eé]dico|receitu[aá]rio|exame\s+m[eé]dico)\b/i;
 const PUBLIC_URL_RE=/(https?:\/\/|www\.|drive\.google\.com|docs\.google\.com|dropbox\.com|onedrive\.live\.com)/i;

 function needCode(ok,code){
  if(!ok){const e=new Error(code);e.code=code;throw e;}
 }

 function parseSemester(raw){
  if(typeof raw!=='string')return null;
  const s=raw.trim();
  const m=SEM_RE.exec(s);
  if(!m)return null;
  const year=Number(m[1]);
  if(year<1980||year>2100)return null;
  return {year,semester:Number(m[2]),raw:m[1]+'/'+m[2]};
 }

 function semesterDiff(fromStr,toStr){
  const a=parseSemester(fromStr),b=parseSemester(toStr);
  if(!a||!b)return null;
  return (b.year-a.year)*2+(b.semester-a.semester);
 }

 function resolveCalendarPeriod(get,referenceDate){
  if(typeof get!=='function'||typeof referenceDate!=='string'||!DATE_RE.test(referenceDate))return null;
  const reg=get('memberOperationalConfig/registration');
  const semIds=Array.isArray(reg?.semesterIds)?reg.semesterIds:[];
  if(!semIds.length)return null;
  const matches=semIds.filter(C.id).map(id=>get('academicSemesters/'+id))
   .filter(s=>s&&typeof s.civilStart==='string'&&typeof s.civilEnd==='string'&&s.civilStart<=referenceDate&&referenceDate<=s.civilEnd);
  if(matches.length!==1)return null;
  const cur=matches[0];
  const parsed=parseSemester(cur.label);
  if(!parsed)return null;
  return {id:cur.id||null,label:parsed.raw,civilStart:cur.civilStart,civilEnd:cur.civilEnd};
 }

 function validateOverride(v){
  if(v===null)return null;
  N(v&&typeof v==='object'&&Object.getPrototypeOf(v)===Object.prototype,'COMMAND_PAYLOAD_INVALID');
  C.exact(v,['schemaVersion','baseSemester','referencePeriod','decisionRef','approvedAt']);
  N(v.schemaVersion==='academic-semester-override-v1','COMMAND_PAYLOAD_INVALID');
  N(Number.isInteger(v.baseSemester)&&v.baseSemester>=1&&v.baseSemester<=20,'COMMAND_PAYLOAD_INVALID');
  N(parseSemester(v.referencePeriod)!==null,'COMMAND_PAYLOAD_INVALID');
  N(C.id(v.decisionRef)||C.op(v.decisionRef),'COMMAND_PAYLOAD_INVALID');
  N(Number.isSafeInteger(v.approvedAt)&&v.approvedAt>0,'COMMAND_PAYLOAD_INVALID');
  return v;
 }

 function checkRestrictedEvidenceText(str){
  needCode(!PUBLIC_URL_RE.test(str),'PUBLIC_ATTACHMENT_PROHIBITED');
  needCode(!MEDICAL_TERM_RE.test(str),'MEDICAL_EVIDENCE_PROHIBITED');
 }

 function parseContestationValue(raw){
  let obj=raw;
  if(typeof raw==='string'){
   const trimmed=raw.trim();
   N(trimmed.length>=2&&trimmed.length<=1500,'COMMAND_PAYLOAD_INVALID');
   try{obj=JSON.parse(trimmed);}catch{N(false,'COMMAND_PAYLOAD_INVALID');}
  }
  N(obj&&typeof obj==='object'&&!Array.isArray(obj)&&Object.getPrototypeOf(obj)===Object.prototype,'COMMAND_PAYLOAD_INVALID');
  const hasNote=Object.hasOwn(obj,'evidenceNote');
  C.exact(obj,['correctedSemester','referencePeriod','evidenceType','evidenceReference',...(hasNote?['evidenceNote']:[])]);
  const sem=Number(obj.correctedSemester);
  N(Number.isInteger(sem)&&sem>=1&&sem<=20,'COMMAND_PAYLOAD_INVALID');
  const refParsed=parseSemester(obj.referencePeriod);
  N(refParsed!==null,'COMMAND_PAYLOAD_INVALID');
  N(CONTESTATION_EVIDENCE_TYPES.includes(obj.evidenceType),'COMMAND_PAYLOAD_INVALID');
  N(typeof obj.evidenceReference==='string'&&!/[\x00-\x1f<>]/.test(obj.evidenceReference),'COMMAND_PAYLOAD_INVALID');
  const ref=obj.evidenceReference.trim();
  N(ref.length>=4&&ref.length<=240,'COMMAND_PAYLOAD_INVALID');
  checkRestrictedEvidenceText(ref);
  let note='';
  if(hasNote){
   N(typeof obj.evidenceNote==='string'&&!/[\x00-\x1f<>]/.test(obj.evidenceNote),'COMMAND_PAYLOAD_INVALID');
   note=obj.evidenceNote.trim();
   N(note.length<=240,'COMMAND_PAYLOAD_INVALID');
   if(note)checkRestrictedEvidenceText(note);
  }
  return {
   correctedSemester:sem,
   referencePeriod:refParsed.raw,
   evidenceType:obj.evidenceType,
   evidenceReference:ref,
   ...(note?{evidenceNote:note}:{})
  };
 }

 function serializeContestationValue(raw){
  const p=parseContestationValue(raw);
  return JSON.stringify(p);
 }

 function buildOverrideFromContestation(parsed,decisionRef,now){
  const ov={
   schemaVersion:'academic-semester-override-v1',
   baseSemester:parsed.correctedSemester,
   referencePeriod:parsed.referencePeriod,
   decisionRef,
   approvedAt:now
  };
  return validateOverride(ov);
 }

 function snapshotForCas(get,personId){
  const priv=typeof get==='function'?get('memberPrivateProfiles/'+personId):null;
  const ov=priv?.academicSemesterOverride||null;
  const entry=(priv&&typeof priv.entrySemester==='string'&&parseSemester(priv.entrySemester))?priv.entrySemester.trim():null;
  if(!ov&&!entry)return null;
  return JSON.stringify({
   override:ov?{baseSemester:ov.baseSemester,referencePeriod:ov.referencePeriod,decisionRef:ov.decisionRef}:null,
   entrySemester:entry
  });
 }

 function evaluate(get,personId,opts={}){
  const now=Number.isSafeInteger(opts.now)?opts.now:Date.now();
  const includeContestationStatus=opts.includeContestationStatus!==false;
  const referenceDate=(typeof opts.referenceDate==='string'&&DATE_RE.test(opts.referenceDate))
   ?opts.referenceDate
   :Utilities.formatDate(new Date(now),'America/Cuiaba','yyyy-MM-dd');
  const priv=Object.hasOwn(opts,'priv')?opts.priv:(typeof get==='function'?get('memberPrivateProfiles/'+personId):null);
  const cal=resolveCalendarPeriod(get,referenceDate);
  const entrySemester=(priv&&typeof priv.entrySemester==='string'&&parseSemester(priv.entrySemester))?priv.entrySemester.trim():null;
  const entrySemesterSource=priv?.entrySemesterSource||null;

  let validOverride=null;
  if(priv?.academicSemesterOverride){
   try{validOverride=validateOverride(priv.academicSemesterOverride);}catch{validOverride=null;}
  }

  let calculatedSemester=null;
  if(entrySemester&&cal){
   const rawDiff=semesterDiff(entrySemester,cal.label);
   if(rawDiff!==null){
    const rawSem=rawDiff+1;
    if(Number.isInteger(rawSem)&&rawSem>=1&&rawSem<=20)calculatedSemester=rawSem;
   }
  }

  let applicableSemester=null;
  let origin='INSUFFICIENT_BASIS';
  let overrideDecisionRef=null;
  let deferredCorrection=null;

  if(validOverride&&cal){
   const diff=semesterDiff(validOverride.referencePeriod,cal.label);
   if(diff!==null&&diff>=0){
    const sem=validOverride.baseSemester+diff;
    if(Number.isInteger(sem)&&sem>=1&&sem<=20){
     applicableSemester=sem;
     origin='VERIFIED_CONTESTATION_PROGRESSION';
     overrideDecisionRef=validOverride.decisionRef;
     deferredCorrection={
      correctedSemester:sem,
      referencePeriod:cal.label,
      approvedAt:validOverride.approvedAt,
      decisionRef:validOverride.decisionRef,
      overrideBase:{
       baseSemester:validOverride.baseSemester,
       referencePeriod:validOverride.referencePeriod
      }
     };
    }
   }
  }
  if(applicableSemester===null&&calculatedSemester!==null){
   applicableSemester=calculatedSemester;
   origin=entrySemesterSource==='RGA_DERIVED'?'MASK_DERIVED_ENTRY_ESTIMATE':'DECLARED_ENTRY_ESTIMATE';
  }

  const calculationReliable=applicableSemester!==null;
  const base={
   schemaVersion:'academic-semester-evaluation-v1',
   personId,
   referenceDate,
   referencePeriod:cal?cal.label:null,
   referenceSemesterId:cal?cal.id:null,
   applicableSemester,
   applicableSemesterLabel:applicableSemester!==null?applicableSemester+'º semestre':null,
   calculatedSemester,
   calculationReliable,
   deferredCorrection,
   origin,
   originLabel:ORIGIN_LABELS[origin],
   entrySemester,
   entrySemesterSource,
   needsAdministrativeVerification:origin==='INSUFFICIENT_BASIS',
   isRegularEnrollmentProof:false,
   electoralSufficiencyNote:ELECTORAL_SUFFICIENCY_NOTE
  };

  if(!includeContestationStatus){
   return base;
  }

  const ix=typeof get==='function'?get('memberProfileCorrectionIndexes/'+personId):null;
  const pendingId=(ix?.activeByField&&typeof ix.activeByField.academicSemester==='string')?ix.activeByField.academicSemester:null;
  const hasPendingContestation=Boolean(pendingId);
  let latestRejectedId=null;
  if(!hasPendingContestation&&origin!=='VERIFIED_CONTESTATION_PROGRESSION'&&Array.isArray(ix?.requestIds)&&typeof get==='function'){
   const recent=ix.requestIds.slice(-10).reverse();
   for(const cid of recent){
    const rec=get('memberProfileCorrections/'+cid);
    if(rec&&rec.field==='academicSemester'&&rec.status==='INDEFERIDA'){
     latestRejectedId=rec.id||cid;
     break;
    }
   }
  }

  let reviewStatus='NONE';
  let decisionReference=null;
  if(hasPendingContestation){
   reviewStatus='PENDING_CONTESTATION';
   decisionReference=overrideDecisionRef||pendingId;
  }else if(origin==='VERIFIED_CONTESTATION_PROGRESSION'){
   reviewStatus='APPROVED_OVERRIDE';
   decisionReference=overrideDecisionRef;
  }else if(latestRejectedId){
   reviewStatus='REJECTED';
   decisionReference=latestRejectedId;
  }

  return {
   ...base,
   reviewStatus,
   hasPendingContestation,
   decisionReference,
   electoralHoldRecommended:hasPendingContestation
  };
 }

 function toCamp07AcademicPosition(evaluation,opts={}){
  const forbidden=['rga','academicReference','cpf','attachments','evidenceReference','justification'];
  N(evaluation&&typeof evaluation==='object'&&!Array.isArray(evaluation),'COMMAND_PAYLOAD_INVALID');
  N(opts&&typeof opts==='object'&&!Array.isArray(opts),'COMMAND_PAYLOAD_INVALID');
  N(evaluation.schemaVersion==='academic-semester-evaluation-v1','COMMAND_PAYLOAD_INVALID');
  for(const k of forbidden){
   N(!Object.hasOwn(evaluation,k)&&!Object.hasOwn(opts,k),'COMMAND_PAYLOAD_INVALID');
  }
  const hasCal=typeof evaluation.referencePeriod==='string'&&evaluation.referencePeriod.trim().length>0;
  const dc=evaluation.deferredCorrection;
  return {
   schemaVersion:'camp07-academic-position-v1',
   referencePeriod:hasCal?evaluation.referencePeriod.trim():'CALENDAR_UNRESOLVED',
   calculatedSemester:evaluation.calculatedSemester===null||evaluation.calculatedSemester===undefined?null:evaluation.calculatedSemester,
   calculationReliable:Boolean(evaluation.calculationReliable)&&hasCal,
   deferredCorrection:dc&&hasCal?{
    correctedSemester:dc.correctedSemester,
    referencePeriod:dc.referencePeriod,
    approvedAt:dc.approvedAt,
    decisionRef:dc.decisionRef
   }:null,
   pendingContestation:evaluation.hasPendingContestation===true,
   regularEnrollmentVerified:opts.regularEnrollmentVerified===true
  };
 }

 return Object.freeze({
  CONTESTATION_EVIDENCE_TYPES,
  ORIGIN_LABELS,
  ELECTORAL_SUFFICIENCY_NOTE,
  parseSemester,
  semesterDiff,
  resolveCalendarPeriod,
  validateOverride,
  checkRestrictedEvidenceText,
  parseContestationValue,
  serializeContestationValue,
  buildOverrideFromContestation,
  snapshotForCas,
  evaluate,
  toCamp07AcademicPosition
 });
}
