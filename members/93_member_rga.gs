// Centralized academic registration normalization, configurable mask interpreter,
// overlap/ambiguity validator, mask tester, entry semester extractor, and canonical course catalog resolver.
// Core-only authority: matching an academic mask never proves identity, active
// university enrollment, or eligibility for ingress on its own.
function f4MemberRga_(){
 const C=f4Core_(),N=C.need;

 function clean(raw){
  if(typeof raw!=='string')return '';
  return raw.trim().toUpperCase().replace(/[.\s\/-]+/g,'');
 }

 function foldText(raw){
  if(typeof raw!=='string')return '';
  return raw.trim().normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/\s+/g,' ');
 }

 function isUfmtInstitution(inst){
  const s=foldText(inst);
  if(!s)return false; // Never guess UFMT before the institution is explicitly identified.
  return s==='ufmt'||/\bufmt\b/.test(s)||s.includes('universidade federal de mato grosso');
 }

 const DEFAULT_ACADEMIC_ID_DENOMINATION='Código de identificação acadêmica';

 function normalizeAcademicIdConfig(raw){
  if(!raw||typeof raw!=='object')return {academicIdDenomination:null,academicIdAcronym:null};
  const cleanOpt=(v,max)=>{
   if(v===null||v===undefined||v==='')return null;
   N(typeof v==='string'&&v.length<=max&&!/[\x00-\x1f<>]/.test(v),'COMMAND_PAYLOAD_INVALID');
   const s=v.trim().replace(/\s+/g,' ');
   return s||null;
  };
  return {
   academicIdDenomination:cleanOpt(raw.academicIdDenomination,100),
   academicIdAcronym:cleanOpt(raw.academicIdAcronym,24)
  };
 }

 function formatAcademicIdLabel(denomination,acronym){
  const base=(typeof denomination==='string'&&denomination.trim())?denomination.trim():DEFAULT_ACADEMIC_ID_DENOMINATION;
  const sig=(typeof acronym==='string'&&acronym.trim())?acronym.trim():'';
  if(!sig)return base;
  const paren='('+sig+')';
  if(base.toUpperCase().includes(paren.toUpperCase()))return base;
  return base+' '+paren;
 }

 function resolveAcademicIdNomenclature(get,opts={}){
  const course=opts.course||(opts.courseId&&C.id(opts.courseId)&&typeof get==='function'?get('memberCourseCatalog/'+opts.courseId):null)||null;
  const institutionId=(opts.institutionId&&C.id(opts.institutionId))?opts.institutionId:(course?.institutionId&&C.id(course.institutionId)?course.institutionId:null);
  const idx=typeof get==='function'?get('institutionalCourseIndex/current'):null;
  const instEntry=(institutionId&&idx?.institutions&&typeof idx.institutions==='object'&&Object.hasOwn(idx.institutions,institutionId))?idx.institutions[institutionId]:null;
  const instActive=instEntry&&instEntry.active!==false?instEntry:null;
  const instDenom=instActive?.academicIdDenomination||null;
  const instAcronym=instActive?.academicIdAcronym||null;
  const hasCourseDenom=typeof course?.academicIdDenomination==='string'&&course.academicIdDenomination.trim().length>0;
  const hasCourseAcronym=typeof course?.academicIdAcronym==='string'&&course.academicIdAcronym.trim().length>0;
  let denomination=DEFAULT_ACADEMIC_ID_DENOMINATION;
  let acronym=null;
  let source='DEFAULT';
  if(hasCourseDenom||hasCourseAcronym){
   denomination=hasCourseDenom?course.academicIdDenomination.trim():(instDenom||DEFAULT_ACADEMIC_ID_DENOMINATION);
   acronym=hasCourseAcronym?course.academicIdAcronym.trim():null;
   source='COURSE_OVERRIDE';
  }else if(instActive&&(instDenom||instAcronym)){
   denomination=instDenom||DEFAULT_ACADEMIC_ID_DENOMINATION;
   acronym=instAcronym||null;
   source='INSTITUTION_CONFIG';
  }
  const label=formatAcademicIdLabel(denomination,acronym);
  return {
   schemaVersion:'academic-id-nomenclature-v1',
   institutionId,
   denomination,
   acronym,
   label,
   shortLabel:acronym||denomination,
   source,
   ruleIndependent:true
  };
 }

 function normalizeCampusKey(campus){
  const s=foldText(campus);
  if(!s)return '';
  return s.replace(/^campus universitario de\s+/,'').replace(/^campus de\s+/,'').replace(/^campus\s+/,'');
 }

 function normalizeEntrySemester(raw){
  if(raw===null||raw===undefined||raw==='')return null;
  N(typeof raw==='string','COMMAND_PAYLOAD_INVALID');
  const s=raw.trim();
  const m=/^(19\d{2}|20\d{2}|2100)\/([12])$/.exec(s);
  N(m&&Number(m[1])>=1980&&Number(m[1])<=2100,'COMMAND_PAYLOAD_INVALID');
  return m[1]+'/'+m[2];
 }

 function extractEntrySemester(rawRga,pattern=null,options={}){
  const rga=clean(rawRga);
  if(!/^\d{5,30}$/.test(rga))return null;
  if(pattern){
   if(pattern.entrySemesterEncoding==='NONE')return null;
   const trusted=pattern.entrySemesterEncoding==='YYYY_S_PREFIX'||isUfmtInstitution(pattern.institution||options.institution||'');
   if(!trusted)return null;
   if(typeof pattern.mask==='string'&&pattern.mask.slice(0,5)!=='#####')return null;
  }else{
   const trusted=options.trustedUfmtRule===true||isUfmtInstitution(options.institution||'');
   if(!trusted)return null;
  }
  const m=/^((19|20)\d{2})([12])\d+$/.exec(rga);
  if(!m)return null;
  const year=Number(m[1]),maxYear=new Date().getUTCFullYear()+2;
  if(year<1980||year>maxYear)return null;
  return year+'/'+m[3];
 }

 function parse(raw){
  const rga=clean(raw);
  if(!/^[A-Z0-9]{5,30}$/.test(rga)){
   return {validFormat:false,reason:'RGA_FORMAT_INVALID',rga,digits:rga.length,isNumeric:false,isAlphanumeric:false,isUfmt12:false,entryYear:null,entrySemester:null,campusDigit:null,courseCode:null,sequence:null,entryPeriodLabel:null};
  }
  const isNumeric=/^\d+$/.test(rga),isUfmt12=/^\d{12}$/.test(rga);
  const yearPrefix=/^((19|20)\d{2})([12])\d+$/.exec(rga);
  const entryYear=yearPrefix?Number(yearPrefix[1]):null,entrySemester=yearPrefix?Number(yearPrefix[3]):null;
  const campusDigit=isUfmt12?rga.slice(5,6):null,courseCode=isUfmt12?rga.slice(6,9):null,sequence=isUfmt12?rga.slice(9,12):null;
  return {validFormat:true,reason:null,rga,digits:rga.length,isNumeric,isAlphanumeric:true,isUfmt12,entryYear,entrySemester,campusDigit,courseCode,sequence,entryPeriodLabel:entryYear&&entrySemester?entryYear+'/'+entrySemester:null};
 }

 function analyzeMask(rawMask,institution='',campus=''){
  N(typeof rawMask==='string','MASK_INVALID_CHARACTERS');
  const mask=rawMask.trim().toUpperCase().replace(/\s+/g,'');
  N(mask.length>=5&&mask.length<=30,'MASK_LENGTH_INVALID');
  N(/^[#@*0-9A-Z]+$/.test(mask),'MASK_INVALID_CHARACTERS');
  const tokens=[];
  let fixedCount=0,variableCount=0;
  for(let i=0;i<mask.length;i++){
   const ch=mask[i];
   let kind,label,isFixed=false;
   if(ch==='#'){kind='DIGIT_WILDCARD';label='Algarismo (0-9)';variableCount++;}
   else if(ch==='@'){kind='LETTER_WILDCARD';label='Letra (A-Z)';variableCount++;}
   else if(ch==='*'){kind='ALPHANUM_WILDCARD';label='Alfanumérico (A-Z / 0-9)';variableCount++;}
   else if(/^\d$/.test(ch)){kind='LITERAL_DIGIT';label='Literal '+ch;fixedCount++;isFixed=true;}
   else {kind='LITERAL_LETTER';label='Literal '+ch;fixedCount++;isFixed=true;}
   tokens.push({index:i,position:i+1,char:ch,kind,label,isFixed});
  }
  N(fixedCount>=2&&(mask.length<=14||fixedCount>=3),'MASK_TOO_GENERIC');
  const ufmt=isUfmtInstitution(institution);
  if(ufmt){
   // Proven UFMT academic structure: 12 digits with course code literals in positions 7..9 (indices 6..8).
   N(/^[0-9#]{6}[0-9]{3}[0-9#]{3}$/.test(mask),'MASK_INCOMPATIBLE_FORMAT');
  }
  return {valid:true,mask,length:mask.length,fixedCount,variableCount,isUfmtCompatible:/^[0-9#]{6}[0-9]{3}[0-9#]{3}$/.test(mask),ufmtInstitution:ufmt,campusKey:normalizeCampusKey(campus),tokens};
 }

 function tokenCharSetOverlap(a,b){
  const isDigit=c=>/^\d$/.test(c),isLetter=c=>/^[A-Z]$/.test(c);
  if(isDigit(a)&&isDigit(b))return a===b?a:null;
  if(isLetter(a)&&isLetter(b))return a===b?a:null;
  if(isDigit(a))return (b==='#'||b==='*')?a:null;
  if(isDigit(b))return (a==='#'||a==='*')?b:null;
  if(isLetter(a))return (b==='@'||b==='*')?a:null;
  if(isLetter(b))return (a==='@'||a==='*')?b:null;
  if(a==='#'&&b==='@'||a==='@'&&b==='#')return null;
  if(a==='#'||b==='#')return '0';
  if(a==='@'||b==='@')return 'A';
  return '0';
 }

 function masksOverlap(maskA,maskB){
  if(typeof maskA!=='string'||typeof maskB!=='string'||maskA.length!==maskB.length)return {overlaps:false,witness:null};
  let witness='';
  for(let i=0;i<maskA.length;i++){
   const ch=tokenCharSetOverlap(maskA[i],maskB[i]);
   if(ch===null)return {overlaps:false,witness:null};
   witness+=ch;
  }
  return {overlaps:true,witness};
 }

 function periodsOverlap(a,b){
  if(a.applicableTo&&b.applicableFrom&&a.applicableTo<b.applicableFrom)return false;
  if(b.applicableTo&&a.applicableFrom&&b.applicableTo<a.applicableFrom)return false;
  return true;
 }

 function matchesMask(rgaClean,pattern){
  const mask=pattern.mask;
  if(!rgaClean||!mask||rgaClean.length!==mask.length)return false;
  for(let i=0;i<mask.length;i++){
   const t=mask[i],ch=rgaClean[i];
   if(t==='#'){if(!/^\d$/.test(ch))return false;}
   else if(t==='@'){if(!/^[A-Z]$/.test(ch))return false;}
   else if(t==='*'){if(!/^[A-Z0-9]$/.test(ch))return false;}
   else if(ch!==t)return false;
  }
  if(isUfmtInstitution(pattern.institution)&&rgaClean.length===12&&/^\d{12}$/.test(rgaClean)){
   // Guard UFMT modern semester digit only when positions 1..5 use modern year+semester syntax.
   if(/^((19|20)\d{2})([03-9])/.test(rgaClean)&&mask.slice(0,5)==='#####')return false;
  }
  return true;
 }

 function isEligibleForIngress(course,policy){
  if(!course||course.schemaVersion!=='member-course-v1'||course.active!==true)return false;
  if(course.eligibleForIngress===false)return false;
  if(Array.isArray(policy?.courseIds)&&!policy.courseIds.includes(course.id))return false;
  return true;
 }

 function normalizeRgaCodeEntry(raw){
  if(typeof raw==='string'){
   N(/^\d{3}$/.test(raw),'COMMAND_PAYLOAD_INVALID');
   return {code:raw,active:true,campus:null,university:null,academicUnit:null,applicableFrom:null,applicableTo:null,notes:''};
  }
  N(raw&&typeof raw==='object'&&!Array.isArray(raw),'COMMAND_PAYLOAD_INVALID');
  C.exact(raw,['code',...(Object.hasOwn(raw,'active')?['active']:[]),...(Object.hasOwn(raw,'campus')?['campus']:[]),...(Object.hasOwn(raw,'university')?['university']:[]),...(Object.hasOwn(raw,'academicUnit')?['academicUnit']:[]),...(Object.hasOwn(raw,'applicableFrom')?['applicableFrom']:[]),...(Object.hasOwn(raw,'applicableTo')?['applicableTo']:[]),...(Object.hasOwn(raw,'notes')?['notes']:[])]);
  N(typeof raw.code==='string'&&/^\d{3}$/.test(raw.code),'COMMAND_PAYLOAD_INVALID');
  const active=raw.active!==false;
  const from=raw.applicableFrom?String(raw.applicableFrom).trim():null,to=raw.applicableTo?String(raw.applicableTo).trim():null;
  if(from)C.civilStart(from);if(to)C.civilStart(to);if(from&&to)N(from<=to,'COMMAND_PAYLOAD_INVALID');
  return {code:raw.code,active,campus:raw.campus?String(raw.campus).trim().slice(0,80):null,university:raw.university?String(raw.university).trim().slice(0,80):null,academicUnit:raw.academicUnit?String(raw.academicUnit).trim().slice(0,120):null,applicableFrom:from,applicableTo:to,notes:raw.notes?String(raw.notes).trim().slice(0,300):''};
 }

 function normalizePatternEntry(raw,courseId,defaultInstitution,defaultCampus,now,actorPersonId,operationId,previousPatterns=[]){
  N(raw&&typeof raw==='object'&&!Array.isArray(raw),'COMMAND_PAYLOAD_INVALID');
  C.exact(raw,[
   ...(Object.hasOwn(raw,'id')?['id']:[]),
   ...(Object.hasOwn(raw,'courseId')?['courseId']:[]),
   ...(Object.hasOwn(raw,'institution')?['institution']:[]),
   ...(Object.hasOwn(raw,'campus')?['campus']:[]),
   'mask',
   ...(Object.hasOwn(raw,'active')?['active']:[]),
   ...(Object.hasOwn(raw,'applicableFrom')?['applicableFrom']:[]),
   ...(Object.hasOwn(raw,'applicableTo')?['applicableTo']:[]),
   ...(Object.hasOwn(raw,'provenance')?['provenance']:[]),
   ...(Object.hasOwn(raw,'notes')?['notes']:[]),
   ...(Object.hasOwn(raw,'basis')?['basis']:[])
  ]);
  const institution=String(raw.institution!==undefined?raw.institution:defaultInstitution||'').trim().slice(0,120);
  N(institution.length>=2,'COMMAND_PAYLOAD_INVALID');
  const campus=String(raw.campus!==undefined?raw.campus:defaultCampus||'').trim().slice(0,120);
  const info=analyzeMask(raw.mask,institution,campus);
  const id=raw.id?String(raw.id).trim():'PAT_'+C.hash({courseId,mask:info.mask,institution:foldText(institution),campus:normalizeCampusKey(campus),salt:operationId}).slice(0,12);
  N(C.id(id)&&id!==info.mask,'COMMAND_PAYLOAD_INVALID');
  if(Object.hasOwn(raw,'courseId'))N(raw.courseId===courseId,'COMMAND_PAYLOAD_INVALID');
  const from=raw.applicableFrom?String(raw.applicableFrom).trim():null,to=raw.applicableTo?String(raw.applicableTo).trim():null;
  if(from)C.civilStart(from);if(to)C.civilStart(to);if(from&&to)N(from<=to,'COMMAND_PAYLOAD_INVALID');
  const active=raw.active!==false;
  const provenance=String(raw.provenance||'').trim().slice(0,200);
  const notes=String(raw.notes||'').trim().slice(0,300);
  const prev=Array.isArray(previousPatterns)?previousPatterns.find(p=>p.id===id):null;
  const changed=!prev||prev.mask!==info.mask||prev.institution!==institution||prev.campus!==campus||prev.active!==active||(prev.applicableFrom||null)!==from||(prev.applicableTo||null)!==to||prev.provenance!==provenance;
  const prevHistory=Array.isArray(prev?.history)?prev.history:[];
  const history=changed?[...prevHistory.slice(-29),{operationId:operationId||null,action:prev?'PATTERN_UPDATE':'PATTERN_CREATE',at:now||0,actorPersonId:actorPersonId||null,mask:info.mask,institution,campus,active,applicableFrom:from,applicableTo:to,provenance,basis:String(raw.basis||'').trim().slice(0,400)}]:prevHistory;
  return {id,courseId,institution,campus,mask:info.mask,length:info.length,active,applicableFrom:from,applicableTo:to,provenance,notes,updatedAt:changed?(now||prev?.updatedAt||0):(prev?.updatedAt||now||0),updatedByPersonId:changed?(actorPersonId||prev?.updatedByPersonId||null):(prev?.updatedByPersonId||actorPersonId||null),history};
 }

 function derivePatternsFromCourse(course){
  if(Array.isArray(course?.patterns)&&course.patterns.length){
   return course.patterns.map(p=>({
    id:p.id,courseId:course.id,institution:p.institution||course.institution||'',campus:p.campus!==undefined?p.campus:(course.campus||''),
    mask:p.mask,length:p.mask?.length||0,active:p.active!==false,applicableFrom:p.applicableFrom||null,applicableTo:p.applicableTo||null,
    provenance:p.provenance||'',notes:p.notes||'',updatedAt:p.updatedAt||null,updatedByPersonId:p.updatedByPersonId||null,
    history:Array.isArray(p.history)?p.history:[]
   }));
  }
  const codes=Array.isArray(course?.rgaCodes)?course.rgaCodes.map(normalizeRgaCodeEntry):[];
  return codes.map(c=>({
   id:'RGA_'+c.code,courseId:course.id,institution:c.university||course.institution||'',campus:c.campus||course.campus||'',
   mask:'######'+c.code+'###',length:12,active:c.active!==false,applicableFrom:c.applicableFrom||null,applicableTo:c.applicableTo||null,
   provenance:'LEGACY_RGA_CODE',notes:c.notes||'',updatedAt:course.updatedAt||null,updatedByPersonId:course.updatedByPersonId||null,history:[]
  }));
 }

 function validateCatalogPatterns(allCourses,targetCourseId,patterns){
  const seenSelf=new Set();
  const warnings=[];
  for(const p of patterns){
   const selfKey=p.mask+'|'+foldText(p.institution)+'|'+normalizeCampusKey(p.campus)+'|'+(p.applicableFrom||'')+'|'+(p.applicableTo||'');
   N(!seenSelf.has(selfKey),'COURSE_DUPLICATE_MASK');
   seenSelf.add(selfKey);
  }
  for(let i=0;i<patterns.length;i++){
   for(let j=i+1;j<patterns.length;j++){
    const a=patterns[i],b=patterns[j];
    if(!a.active||!b.active)continue;
    if(a.mask===b.mask&&foldText(a.institution)===foldText(b.institution)&&normalizeCampusKey(a.campus)===normalizeCampusKey(b.campus)&&periodsOverlap(a,b)){
     N(false,'COURSE_DUPLICATE_MASK');
    }
   }
  }
  for(const p of patterns){
   if(!p.active)continue;
   const pInst=foldText(p.institution),pCamp=normalizeCampusKey(p.campus);
   for(const other of allCourses){
    if(other.id===targetCourseId||other.active===false)continue;
    const otherPatterns=derivePatternsFromCourse(other).filter(op=>op.active!==false);
    for(const op of otherPatterns){
     const ov=masksOverlap(p.mask,op.mask);
     if(!ov.overlaps||!periodsOverlap(p,op))continue;
     const oInst=foldText(op.institution),oCamp=normalizeCampusKey(op.campus);
     const sameInst=pInst===oInst||(isUfmtInstitution(pInst)&&isUfmtInstitution(oInst));
     const sameCampus=!pCamp||!oCamp||pCamp===oCamp;
     if(sameInst&&sameCampus){
      N(false,'COURSE_MASK_OVERLAP');
     }
     if(!sameInst){
      warnings.push({code:'CROSS_INSTITUTION_MASK_OVERLAP',mask:p.mask,otherCourseId:other.id,otherCourseName:other.name,otherInstitution:op.institution,otherMask:op.mask,witness:ov.witness,message:'A máscara '+p.mask+' também sobrepõe o padrão '+op.mask+' do curso '+other.name+' ('+op.institution+'). Ao cadastrar estudantes nessa situação será exigida a seleção da instituição para desambiguar.'});
     }
    }
   }
  }
  return warnings;
 }

 function courseSummary(course,eligible,matchedPattern=null){
  const patterns=derivePatternsFromCourse(course);
  return {
   id:course.id,name:course.name,shortName:course.shortName||null,university:course.institution||course.university||null,
   institutionId:course.institutionId||null,
   academicIdDenomination:course.academicIdDenomination||null,
   academicIdAcronym:course.academicIdAcronym||null,
   campus:course.campus||null,academicUnit:course.academicUnit||null,level:course.level||'GRADUACAO',
   active:course.active===true,eligibleForIngress:eligible,isPrimaryAffiliation:course.isPrimaryAffiliation===true,
   supportsDocumentaryIdentification:course.supportsDocumentaryIdentification===true,
   patterns:patterns.map(p=>({id:p.id,institution:p.institution,campus:p.campus,mask:p.mask,length:p.length,active:p.active,applicableFrom:p.applicableFrom,applicableTo:p.applicableTo,provenance:p.provenance})),
   rgaCodes:Array.isArray(course.rgaCodes)?course.rgaCodes.map(normalizeRgaCodeEntry):[],
   ...(matchedPattern?{matchedPattern:{id:matchedPattern.id,institution:matchedPattern.institution,campus:matchedPattern.campus,mask:matchedPattern.mask,provenance:matchedPattern.provenance}}:{})
  };
 }

 function collectCourses(get,queryFn,policy){
  const byId=new Map();
  const add=c=>{if(c&&c.schemaVersion==='member-course-v1'&&C.id(c.id))byId.set(c.id,c);};
  const idx=get('institutionalCourseIndex/current');
  if(Array.isArray(idx?.courseIds))for(const id of idx.courseIds)if(C.id(id))add(get('memberCourseCatalog/'+id));
  if(Array.isArray(policy?.courseIds))for(const id of policy.courseIds)if(C.id(id)&&!byId.has(id))add(get('memberCourseCatalog/'+id));
  if(typeof queryFn==='function'){
   const rows=queryFn({collection:'memberCourseCatalog',filters:[],order:[{field:'__name__',direction:'ASCENDING'}],limit:100});
   for(const r of rows)add(r?.data||r);
  }
  return [...byId.values()].sort((a,b)=>(a.name||'').localeCompare(b.name||'','pt-BR')||a.id.localeCompare(b.id));
 }

 function patternApplicableOnDate(entry,approxDate){
  if(!approxDate)return true;
  if(entry.applicableFrom&&approxDate<entry.applicableFrom)return false;
  if(entry.applicableTo&&approxDate>entry.applicableTo)return false;
  return true;
 }

 function inspect(get,rawRga,opts={}){
  const policy=opts.policy!==undefined?opts.policy:get('memberOperationalConfig/registration');
  const courses=Array.isArray(opts.courses)?opts.courses:collectCourses(get,opts.queryFn,policy);
  const parsed=parse(rawRga);
  const eligibleCourses=courses.filter(c=>isEligibleForIngress(c,policy));
  const instSet=new Map();
  for(const c of eligibleCourses){
   const label=String(c.institution||'').trim();
   const key=foldText(label);
   if(key&&!instSet.has(key))instSet.set(key,label);
  }
  const availableInstitutions=[...instSet.values()];
  const hasMultipleInstitutions=availableInstitutions.length>1;
  const docInstitutions=Array.isArray(policy?.documentaryInstitutions)?policy.documentaryInstitutions.map(foldText):[];
  const defaultNomenclature=resolveAcademicIdNomenclature(get,{institutionId:opts.institutionId||null});
  const withNom=(payload,courseObj=null)=>{
   const meta=courseObj?resolveAcademicIdNomenclature(get,{course:courseObj}):defaultNomenclature;
   return {...payload,academicIdMeta:meta,academicIdLabel:meta.label};
  };

  // Optional Section 5 documentary course identification path (strictly gated by institution policy + active eligible course).
  if(opts.identificationMethod==='DOCUMENT_DECLARATION'&&opts.referenceCourseId){
   if(!parsed.validFormat){
    return withNom({classification:'INVALID_FORMAT',validFormat:false,eligible:false,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:null,matchedPattern:null,matchedCourses:[],institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:'Informe um registro acadêmico válido (5 a 30 caracteres alfanuméricos).'});
   }
   const course=courses.find(c=>c.id===opts.referenceCourseId)||null;
   if(!course)return withNom({classification:'UNKNOWN_COURSE',validFormat:true,eligible:false,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:null,matchedPattern:null,matchedCourses:[],institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:'Curso declarado não encontrado no catálogo institucional.'});
   const allowedByPolicy=docInstitutions.includes(foldText(course.institution||''))&&course.supportsDocumentaryIdentification===true;
   N(allowedByPolicy,'DOCUMENTARY_IDENTIFICATION_NOT_ALLOWED');
   const ref=String(opts.documentaryReference||'').trim();
   N(ref.length>=4,'DOCUMENTARY_EVIDENCE_REQUIRED');
   if(!isEligibleForIngress(course,policy)){
    return withNom({classification:'KNOWN_NOT_ELIGIBLE',validFormat:true,eligible:false,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:courseSummary(course,false),matchedPattern:null,matchedCourses:[courseSummary(course,false)],institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:'Curso identificado ('+course.name+'), mas não elegível para novos ingressos segundo a política vigente.'},course);
   }
   return withNom({classification:'ELIGIBLE',validFormat:true,eligible:true,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,identificationMethod:'DOCUMENT_DECLARATION',documentaryReference:ref,normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:courseSummary(course,true),matchedPattern:null,matchedCourses:[courseSummary(course,true)],institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:'Curso identificado por declaração documental autorizada: '+course.name+'.'},course);
  }

  const allPatterns=courses.flatMap(c=>derivePatternsFromCourse(c).map(p=>({course:c,pattern:p})));
  const hasCatalogPatterns=allPatterns.length>0;
  const strictUfmt12=opts.strictUfmt12===true||policy?.enforceUfmtRga===true;

  if(!parsed.validFormat){
   return withNom({classification:'INVALID_FORMAT',validFormat:false,eligible:false,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:null,matchedPattern:null,matchedCourses:[],institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:'Informe um registro acadêmico válido (5 a 30 caracteres alfanuméricos, sem símbolos inválidos).'});
  }

  if(!hasCatalogPatterns&&!strictUfmt12){
   if(!parsed.isNumeric){
    return withNom({classification:'INVALID_FORMAT',validFormat:false,eligible:false,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:null,matchedPattern:null,matchedCourses:[],institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:'Informe um '+defaultNomenclature.label.toLowerCase()+' válido no padrão institucional.'});
   }
   return withNom({classification:'LEGACY_NO_COURSE_CODE',validFormat:true,eligible:null,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:true,normalizedRga:parsed.rga,derivedEntrySemester:extractEntrySemester(parsed.rga,null,{institution:opts.institution||''}),parsed,course:null,matchedPattern:null,matchedCourses:[],institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:'Catálogo de máscaras ainda não configurado; selecione o curso no catálogo oficial.'});
  }

  if(!parsed.isUfmt12&&strictUfmt12&&!hasCatalogPatterns){
   return withNom({classification:'INVALID_FORMAT',validFormat:false,eligible:false,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:null,matchedPattern:null,matchedCourses:[],institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:'O código de identificação acadêmica (RGA) da UFMT exige exatamente 12 dígitos.'});
  }

  const instFilter=opts.institution?foldText(opts.institution):'';
  const campFilter=opts.campus?normalizeCampusKey(opts.campus):'';
  const referenceDate=opts.date||(parsed.entryYear&&parsed.entrySemester?parsed.entryYear+'-'+(parsed.entrySemester===1?'03-01':'08-01'):null);

  const rawMatches=[];
  const historicalMatches=[];
  for(const {course,pattern} of allPatterns){
   if(instFilter&&foldText(pattern.institution)!==instFilter&&!(isUfmtInstitution(instFilter)&&isUfmtInstitution(pattern.institution)))continue;
   if(campFilter&&pattern.campus&&normalizeCampusKey(pattern.campus)!==campFilter)continue;
   if(!matchesMask(parsed.rga,pattern))continue;
   if(pattern.active!==true||!patternApplicableOnDate(pattern,referenceDate)){
    historicalMatches.push({course,pattern});
    if(!opts.includeHistorical)continue;
   }
   rawMatches.push({course,pattern});
  }

  if(!rawMatches.length&&!historicalMatches.length&&parsed.isUfmt12&&/^((19|20)\d{2})([03-9])/.test(parsed.rga)&&Boolean(instFilter)&&isUfmtInstitution(instFilter)){
   return withNom({classification:'INVALID_FORMAT',validFormat:false,eligible:false,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:null,matchedPattern:null,matchedCourses:[],institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:'O 5º dígito do código de identificação acadêmica (RGA) da UFMT deve indicar semestre 1 ou 2.'});
  }

  if(!rawMatches.length){
   const histCourses=historicalMatches.map(({course,pattern})=>courseSummary(course,isEligibleForIngress(course,policy),pattern));
   return withNom({classification:'UNKNOWN_COURSE',validFormat:true,eligible:false,ambiguous:false,requiresInstitutionSelection:hasMultipleInstitutions&&!instFilter,requiresManualSelection:false,normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:null,matchedPattern:null,matchedCourses:[],historicalMatches:histCourses,institutions:availableInstitutions,hasMultipleInstitutions,provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,message:histCourses.length?'O registro acadêmico corresponde apenas a um padrão histórico encerrado ou inativo ('+histCourses[0].name+'), sem correspondência ativa no catálogo atual.':'O registro acadêmico não corresponde a nenhuma máscara ativa cadastrada no Catálogo Acadêmico.'});
  }

  const byCourse=new Map();
  for(const {course,pattern} of rawMatches){
   if(!byCourse.has(course.id))byCourse.set(course.id,{course,pattern});
  }
  const uniqueMatches=[...byCourse.values()];
  const matchedSummaries=uniqueMatches.map(({course,pattern})=>courseSummary(course,isEligibleForIngress(course,policy),pattern));

  if(uniqueMatches.length>1){
   const insts=new Set(uniqueMatches.map(m=>foldText(m.pattern.institution)));
   const campuses=new Set(uniqueMatches.map(m=>normalizeCampusKey(m.pattern.campus)));
   return withNom({
    classification:'AMBIGUOUS_COURSE',validFormat:true,eligible:false,ambiguous:true,
    requiresInstitutionSelection:insts.size>1,requiresCampusSelection:insts.size===1&&campuses.size>1,requiresManualSelection:false,
    normalizedRga:parsed.rga,derivedEntrySemester:null,parsed,course:null,matchedPattern:null,matchedCourses:matchedSummaries,institutions:availableInstitutions,hasMultipleInstitutions,
    provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,
    message:insts.size>1?'Registro compatível com máscaras de instituições diferentes ('+matchedSummaries.map(c=>c.name+' — '+(c.university||'')).join('; ')+'). Selecione a instituição para desambiguar.':'Registro compatível com múltiplos cursos no mesmo contexto. Resolva a ambiguidade no catálogo ou informe o campus.'
   });
  }

  const {course,pattern}=uniqueMatches[0];
  const eligible=isEligibleForIngress(course,policy);
  const summary=courseSummary(course,eligible,pattern);
  const derivedEntrySemester=extractEntrySemester(parsed.rga,pattern,{institution:course.institution||''});
  if(!eligible){
   return withNom({
    classification:'KNOWN_NOT_ELIGIBLE',validFormat:true,eligible:false,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,
    normalizedRga:parsed.rga,derivedEntrySemester,parsed,course:summary,matchedPattern:summary.matchedPattern,matchedCourses:[summary],institutions:availableInstitutions,hasMultipleInstitutions,
    provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,
    message:'Curso identificado por máscara ('+course.name+'), mas não elegível para novos ingressos segundo a política vigente.'
   },course);
  }
  return withNom({
   classification:'ELIGIBLE',validFormat:true,eligible:true,ambiguous:false,requiresInstitutionSelection:false,requiresManualSelection:false,
   normalizedRga:parsed.rga,derivedEntrySemester,parsed,course:summary,matchedPattern:summary.matchedPattern,matchedCourses:[summary],institutions:availableInstitutions,hasMultipleInstitutions,
   provesIdentity:false,provesActiveEnrollment:false,isEligibilityCheckOnly:true,
   message:'Curso identificado e elegível para ingresso: '+course.name+(pattern.institution?' ('+pattern.institution+(pattern.campus?' · '+pattern.campus:'')+')':'')+'.'
  },course);
 }

 function testMask(get,queryFn,params,now){
  N(params&&typeof params==='object'&&!Array.isArray(params),'COMMAND_PAYLOAD_INVALID');
  C.exact(params,['mask','institution',...(Object.hasOwn(params,'campus')?['campus']:[]),...(Object.hasOwn(params,'sampleRga')?['sampleRga']:[]),...(Object.hasOwn(params,'existingCourseId')?['existingCourseId']:[])]);
  const reg=get('memberOperationalConfig/registration')||{courseIds:[]};
  const allCourses=collectCourses(get,queryFn,reg);
  const inst=String(params.institution||'').trim(),camp=String(params.campus||'').trim();
  let analysis;
  try{
   analysis=analyzeMask(params.mask,inst,camp);
  }catch(e){
   return {valid:false,errorCode:e.code||'MASK_INVALID',errorMessage:'Máscara inválida: '+(e.code==='MASK_LENGTH_INVALID'?'o comprimento deve estar entre 5 e 30 caracteres.':e.code==='MASK_INVALID_CHARACTERS'?'use apenas #, @, *, letras A-Z ou algarismos 0-9.':e.code==='MASK_TOO_GENERIC'?'inclua elementos identificadores literais fixos suficientes.':e.code==='MASK_INCOMPATIBLE_FORMAT'?'para a UFMT, utilize 12 algarismos/# com o código do curso fixo nas posições 7 a 9.':'verifique o padrão informado.'),sampleTest:null,overlapError:null,warnings:[]};
  }
  let overlapError=null,warnings=[];
  try{
   const candidatePat={id:params.existingCourseId||'PAT_PREVIEW',courseId:params.existingCourseId||'COURSE_PREVIEW',institution:inst,campus:camp,mask:analysis.mask,length:analysis.length,active:true,applicableFrom:null,applicableTo:null,provenance:'PREVIEW'};
   warnings=validateCatalogPatterns(allCourses,params.existingCourseId||'__PREVIEW__',[candidatePat]);
  }catch(e){
   overlapError={code:e.code||'COURSE_MASK_OVERLAP',message:e.code==='COURSE_DUPLICATE_MASK'?'Esta máscara já existe no curso.':e.code==='COURSE_MASK_OVERLAP'?'A máscara sobrepõe outro padrão ativo na mesma instituição/campus.':'Conflito no catálogo.'};
  }
  let sampleTest=null;
  if(typeof params.sampleRga==='string'&&params.sampleRga.trim()){
   const normalized=clean(params.sampleRga);
   const matchesCandidate=matchesMask(normalized,{mask:analysis.mask,institution:inst,campus:camp});
   const inspected=inspect(get,params.sampleRga,{courses:allCourses,policy:reg,institution:inst,campus:camp,date:Utilities.formatDate(new Date(now||Date.now()),'America/Cuiaba','yyyy-MM-dd')});
   sampleTest={raw:params.sampleRga,normalized,length:normalized.length,matchesCandidate,catalogResolution:inspected};
  }
  return {valid:true,analysis,overlapError,warnings,sampleTest};
 }

 return {
  DEFAULT_ACADEMIC_ID_DENOMINATION,normalizeAcademicIdConfig,formatAcademicIdLabel,resolveAcademicIdNomenclature,
  clean,foldText,isUfmtInstitution,normalizeCampusKey,normalizeEntrySemester,extractEntrySemester,parse,analyzeMask,masksOverlap,matchesMask,
  isEligibleForIngress,normalizeRgaCodeEntry,normalizePatternEntry,derivePatternsFromCourse,validateCatalogPatterns,
  courseSummary,collectCourses,inspect,testMask
 };
}
