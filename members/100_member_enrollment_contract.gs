// Pure enrollment rules for the existing Members command family. No writer,
// permission grant, mail send, binding creation or membership activation here.
// Ordinary registration is a draft; the existing ingress kernel remains the
// sole producer of a membership event after these facts have been validated.
function f4MemberEnrollmentContract_(){
 const C=f4Core_(),N=C.need,K=f4MemberCommandCatalog_();
 const required=['cpf','courseId'];
 const fields=[...required,'birthDate','countryCode','city','stateCode','municipalityCode','displayName','nickname','socialName','instagram','lattes','orcid','linkedin','website','photoUrl','academicBio','academicHistory','interestAxisIds','optionalCommunications','birthCity','sex','birthplace','declinedComplementary','entrySemester','entrySemesterSource','phoneConfirmationStatus','phoneConfirmedAt'];
 const acknowledgement='Declaro que tive acesso ao Regimento Interno e às Normas Complementares vigentes do GEAPA, estou ciente de suas disposições e comprometo-me a cumpri-las.';
 function text(v,max,empty=true){N(typeof v==='string'&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f<>]/.test(v),'COMMAND_PAYLOAD_INVALID');const s=v.trim();N(empty||s.length>0,'COMMAND_PAYLOAD_INVALID');return s;}
 function cpf(value){
  const n=text(value,20,false).replace(/[.\s-]/g,'');N(/^\d{11}$/.test(n)&&!(/^(\d)\1{10}$/).test(n),'COMMAND_PAYLOAD_INVALID');
  // Same check-digit algorithm as corePerfilNormalizeCpf_ in the existing Core.
  function digit(base,weight){let sum=0;for(let i=0;i<base.length;i++)sum+=Number(base[i])*(weight-i);const rest=(sum*10)%11;return rest===10?0:rest;}
  N(digit(n.slice(0,9),10)===Number(n[9])&&digit(n.slice(0,10),11)===Number(n[10]),'COMMAND_PAYLOAD_INVALID');return n;
 }
 function quick(value){
  const hasStructured=Object.hasOwn(value||{},'givenNames')||Object.hasOwn(value||{},'familyNames');
  C.exact(value,[...(hasStructured?['givenNames','familyNames']:[]),'fullName','email','rga','phone']);
  let givenNames,familyNames,fullName;
  if(hasStructured){
   const MN=f4MemberNames_();
   givenNames=MN.normalizePart(value.givenNames,120,true);
   familyNames=value.familyNames===null||value.familyNames===undefined?null:(MN.normalizeNullablePart(value.familyNames,120)||null);
   fullName=MN.composeFullName(givenNames,familyNames);
   if(value.fullName!==undefined&&value.fullName!==null&&String(value.fullName).trim()!==''){
    N(MN.collapse(String(value.fullName))===fullName,'COMMAND_PAYLOAD_INVALID');
   }
  }else{
   fullName=text(value.fullName,180,false).replace(/\s+/g,' ');
   N(fullName.length>=5,'COMMAND_PAYLOAD_INVALID');
  }
  const email=text(value.email,180,false).toLowerCase(),rga=typeof f4MemberRga_==='function'?f4MemberRga_().clean(text(value.rga,40,false)):text(value.rga,40,false).toUpperCase().replace(/[.\s\/-]+/g,'');
  N(/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)&&/^[A-Z0-9]{5,30}$/.test(rga),'COMMAND_PAYLOAD_INVALID');
  let phone=text(value.phone,40,false).replace(/[\s()+.-]/g,'');N(/^\d{7,15}$/.test(phone),'COMMAND_PAYLOAD_INVALID');
  // Local Brazilian numbers follow the pre-existing registration convention.
  if(phone.length===10||phone.length===11)phone='55'+phone;
  N(/^[1-9]\d{6,14}$/.test(phone),'COMMAND_PAYLOAD_INVALID');
  return {...(hasStructured?{givenNames,familyNames}:{}),fullName,email,rga,phone:'+'+phone};
 }
 function profile(p,today){
  N(p&&Object.getPrototypeOf(p)===Object.prototype&&Object.keys(p).every(k=>fields.includes(k)),'COMMAND_PAYLOAD_INVALID');
  const out={};for(const [key,v]of Object.entries(p)){
   if(key==='interestAxisIds'){N(Array.isArray(v)&&v.length<=20&&v.every(C.id)&&new Set(v).size===v.length,'COMMAND_PAYLOAD_INVALID');out[key]=v.slice();continue;}
   if(key==='optionalCommunications'){N(typeof v==='boolean','COMMAND_PAYLOAD_INVALID');out[key]=v;continue;}
   if(key==='declinedComplementary'){out[key]=typeof f4MemberGeo_==='function'?f4MemberGeo_().normalizeDeclinedComplementary(v):[];continue;}
   if(key==='birthplace'){
    if(v===null){out.birthplace=null;out.countryCode='';out.stateCode='';out.municipalityCode='';out.city='';out.birthCity='';}
    else{const bp=f4MemberGeo_().normalizeBirthplace(v);out.birthplace=bp;Object.assign(out,f4MemberGeo_().syncFlatFields(bp));}
    continue;
   }
   if(key==='phoneConfirmedAt'){N(v===null||(Number.isSafeInteger(v)&&v>=0),'COMMAND_PAYLOAD_INVALID');out[key]=v;continue;}
   if(key==='phoneConfirmationStatus'){N(v===null||['CONFIRMED','HISTORICAL_UNCONFIRMED','UNCONFIRMED'].includes(v),'COMMAND_PAYLOAD_INVALID');out[key]=v;continue;}
   if(key==='entrySemesterSource'){N(v===null||['RGA_DERIVED','DECLARED','MIGRATED'].includes(v),'COMMAND_PAYLOAD_INVALID');out[key]=v;continue;}
   const s=text(v,key==='academicBio'||key==='academicHistory'?3000:key.endsWith('Url')||['lattes','linkedin','website'].includes(key)?2000:180);
   if(key==='cpf'&&s)out[key]=cpf(s);
   else if(key==='entrySemester'&&s)out[key]=typeof f4MemberRga_==='function'?f4MemberRga_().normalizeEntrySemester(s):s;
   else out[key]=s;
   if(key==='socialName')out[key]=s.replace(/\s+/g,' ');
   if(key==='birthDate'&&s){C.civilStart(s);N(s>='1900-01-01'&&s<=today,'COMMAND_PAYLOAD_INVALID');}
   if(key==='nickname'&&s)N(s.length<=80,'COMMAND_PAYLOAD_INVALID');
   if(key==='countryCode'&&s)N(/^[A-Z]{2}$/.test(s),'COMMAND_PAYLOAD_INVALID');
   // Optional private historical facts. Birthplace is distinct from the broader city-of-origin field;
   // country of origin is not inferred from a Brazilian state or nationality.
   if(key==='sex'&&s)N(s.length<=60,'COMMAND_PAYLOAD_INVALID');
   if(key==='stateCode'&&s){
    const rawCc=String(p.countryCode||p.birthplace?.countryCode||'').trim().toUpperCase();
    const isBr=rawCc==='BR'||(!rawCc&&!/^[A-Z]{2}-[A-Z0-9]{1,6}$/.test(s));
    if(isBr)N(['AC','AL','AP','AM','BA','CE','DF','ES','GO','MA','MT','MS','MG','PA','PB','PR','PE','PI','RJ','RN','RS','RO','RR','SC','SP','SE','TO'].includes(s),'COMMAND_PAYLOAD_INVALID');
    else N(/^[A-Z0-9-]{1,16}$/.test(s),'COMMAND_PAYLOAD_INVALID');
   }
   if(key==='municipalityCode'&&s)N(/^\d{7}$/.test(s),'COMMAND_PAYLOAD_INVALID');
   if(key==='courseId'&&s)N(C.id(s),'COMMAND_PAYLOAD_INVALID');
   if(['lattes','linkedin','website','photoUrl'].includes(key)&&s)N(/^https:\/\/[^\s/@]+(?:\/[^\s]*)?$/.test(s),'COMMAND_PAYLOAD_INVALID');
   if(key==='orcid'&&s)N(/^\d{4}-\d{4}-\d{4}-[\dX]{4}$/.test(s),'COMMAND_PAYLOAD_INVALID');
   if(key==='instagram'&&s)N(/^@?[a-zA-Z0-9._]{1,30}$/.test(s),'COMMAND_PAYLOAD_INVALID');
  }
  return out;
 }
 function eligibleCourse(get,policy,id){
  const course=get('memberCourseCatalog/'+id);
  N(Array.isArray(policy?.courseIds)&&policy.courseIds.includes(id)&&course?.active===true&&course.eligibleForIngress!==false&&course.id===id&&course.schemaVersion==='member-course-v1'&&C.rev(course.revision)&&course.revision>0,'COMMAND_PAYLOAD_INVALID');
  return course;
 }
 function completeness(get,p,today){
  const v=profile(p,today),essentialMissing=required.filter(k=>!v[k]);
  if(v.countryCode==='BR'&&v.stateCode){N(['AC','AL','AP','AM','BA','CE','DF','ES','GO','MA','MT','MS','MG','PA','PB','PR','PE','PI','RJ','RN','RS','RO','RR','SC','SP','SE','TO'].includes(v.stateCode),'COMMAND_PAYLOAD_INVALID');}
  if(v.municipalityCode&&!v.birthplace){
   const cityDoc=get('memberMunicipalityCatalog/'+v.municipalityCode);
   if(cityDoc){N(cityDoc?.active&&cityDoc.countryCode===v.countryCode&&cityDoc.stateCode===v.stateCode&&cityDoc.name===v.city,'COMMAND_PAYLOAD_INVALID');}
   else if(typeof f4MemberGeo_==='function'&&v.countryCode==='BR'){const m=f4MemberGeo_().findMunicipality(v.stateCode,v.municipalityCode);N(m&&(!v.city||f4MemberGeo_().fold(m.name)===f4MemberGeo_().fold(v.city)),'COMMAND_PAYLOAD_INVALID');}
   else N(false,'COMMAND_PAYLOAD_INVALID');
  }
  const declined=Array.isArray(v.declinedComplementary)?v.declinedComplementary:[];
  const hasBirthplace=Boolean(v.birthplace?.municipalityName||v.city||v.birthCity);
  const complementaryMissing=[];
  if(!v.sex&&!declined.includes('sex'))complementaryMissing.push('sex');
  if(!v.birthDate&&!declined.includes('birthDate'))complementaryMissing.push('birthDate');
  if(!hasBirthplace&&!declined.includes('birthplace'))complementaryMissing.push('birthplace');
  let course=null;if(v.courseId){course=get('memberCourseCatalog/'+v.courseId);N(course?.schemaVersion==='member-course-v1'&&course.id===v.courseId&&course.active===true&&C.rev(course.revision)&&course.revision>0,'COMMAND_PAYLOAD_INVALID');}
  // Academic institution/campus/level come from the course catalog. Complementary
  // demographic fields NEVER block enrollment completion.
  return {complete:essentialMissing.length===0,missing:essentialMissing,essentialMissing,complementaryMissing,declinedComplementary:declined,profile:v,course};
 }
 function identity(invite,verified,now,projectId){
  N(projectId===f4ExecutionEnvironment_().project&&verified?.projectId===projectId&&verified.emailVerified===true&&C.id(verified.uid)&&Number.isSafeInteger(verified.expiresAt)&&now<verified.expiresAt,'AUTH_BINDING_INVALID');
  N(typeof verified.email==='string'&&verified.email.trim().toLowerCase()===invite.registration.email,'AUTH_BINDING_INVALID');
  N(invite.uid===null||invite.uid===verified.uid,'AUTH_BINDING_INVALID');
  N(invite.status!=='CANCELLED'&&now<invite.expiresAt,'ACCESS_REVOKED');return verified.uid;
 }
 function validateApprovalShape(a,now){
  C.exact(a,['reference','approvedBy','approvedOn','membershipType',...(Object.hasOwn(a,'recognizedEffects')?['recognizedEffects']:[])]);
  if(a.recognizedEffects){
   const e=a.recognizedEffects;C.exact(e,['on','reference','approvedBy']);
   N(C.id(e.reference)&&C.id(e.approvedBy)&&C.civilStart(e.on)<=now,'SCHEMA_INVALID');
  }
 }
 function validateAcademicContext(ac){
  N(ac&&typeof ac==='object'&&!Array.isArray(ac),'SCHEMA_INVALID');
  C.exact(ac,['institution','campus','identificationMethod','documentaryReference']);
  N(typeof ac.institution==='string'&&ac.institution.length<=180&&typeof ac.campus==='string'&&ac.campus.length<=180,'SCHEMA_INVALID');
  N(ac.identificationMethod===null||ac.identificationMethod===''||['DOCUMENT_DECLARATION','RGA_MASK'].includes(ac.identificationMethod),'SCHEMA_INVALID');
  N(ac.documentaryReference===null||(typeof ac.documentaryReference==='string'&&ac.documentaryReference.length<=240),'SCHEMA_INVALID');
  if(ac.identificationMethod==='DOCUMENT_DECLARATION')N(typeof ac.documentaryReference==='string'&&ac.documentaryReference.trim().length>=4,'SCHEMA_INVALID');
 }
 function create({id,personId,registration,approval,actorUid,now,expiresAt}){
  N(C.op(id)&&C.id(personId)&&C.id(actorUid)&&Number.isSafeInteger(now)&&Number.isSafeInteger(expiresAt)&&expiresAt>now,'COMMAND_PAYLOAD_INVALID');
  if(approval!==null){validateApprovalShape(approval,now);
  N(C.id(approval.reference)&&C.id(approval.approvedBy)&&['MEMBRO_INGRESSANTE','MEMBRO_EFETIVO'].includes(approval.membershipType),'COMMAND_PAYLOAD_INVALID');
  C.civilStart(approval.approvedOn);N(C.civilStart(approval.approvedOn)<=now,'COMMAND_PAYLOAD_INVALID');}
  return {schemaVersion:'member-enrollment-v1',id,personId,revision:1,registration:quick(registration),approval:approval===null?null:{...approval},...(approval===null?{draft:true}:{}),createdBy:actorUid,createdAt:now,updatedAt:now,expiresAt,uid:null,status:'PRE_REGISTERED',invitedAt:null,respondedAt:null,completedAt:null,profile:{},normAcknowledgement:null,imageManifestation:null};
 }
 function validate(v){
  if(v?.schemaVersion==='member-enrollment-v2-redacted'){
   C.exact(v,['schemaVersion','id','personId','revision','status','decidedAt','normAcknowledgement','imageManifestation','courseId','entrySemester','redactedAt','redactionOperationId','redactionPolicy']);
   N(C.op(v.id)&&C.id(v.personId)&&C.rev(v.revision)&&v.revision>0&&['COMPLETED','DECLINED','CANCELLED'].includes(v.status)&&v.redactionPolicy==='RET-05'&&C.op(v.redactionOperationId),'SCHEMA_INVALID');
   const decidedMs=Number.isSafeInteger(v.decidedAt)?v.decidedAt:C.ms(v.decidedAt);
   N(Number.isSafeInteger(decidedMs)&&Number.isSafeInteger(v.redactedAt)&&v.redactedAt>=decidedMs,'SCHEMA_INVALID');
   N(v.courseId===null||(typeof v.courseId==='string'&&C.id(v.courseId)),'SCHEMA_INVALID');
   N(v.entrySemester===null||(typeof v.entrySemester==='string'&&/^\d{4}\/[12]$/.test(v.entrySemester)),'SCHEMA_INVALID');
   return v;
  }
  C.exact(v,['schemaVersion','id','personId','revision','registration','approval','createdBy','createdAt','updatedAt','expiresAt','uid','status','invitedAt','respondedAt','completedAt','profile','normAcknowledgement','imageManifestation',...(Object.hasOwn(v,'academicContext')?['academicContext']:[]),...(Object.hasOwn(v,'review')?['review']:[]),...(Object.hasOwn(v,'approvalId')?['approvalId']:[]),...(Object.hasOwn(v,'draft')?['draft']:[]),...(Object.hasOwn(v,'sourcePreregDraftId')?['sourcePreregDraftId']:[])]);
  if(Object.hasOwn(v,'academicContext'))validateAcademicContext(v.academicContext);
  if(Object.hasOwn(v,'sourcePreregDraftId'))N(C.id(v.sourcePreregDraftId),'SCHEMA_INVALID');
  if(Object.hasOwn(v,'draft'))N(v.draft===true,'SCHEMA_INVALID');
  if(Object.hasOwn(v,'approvalId'))N(v.approval!==null&&C.id(v.approvalId),'SCHEMA_INVALID');
  if(v.review){C.exact(v.review,['state','at','actorUid','note']);N(['ACKNOWLEDGED','CORRECTION_REQUESTED','RESOLVED'].includes(v.review.state)&&C.id(v.review.actorUid)&&Number.isSafeInteger(v.review.at)&&v.review.at>=v.createdAt&&v.review.at<=v.updatedAt,'SCHEMA_INVALID');text(v.review.note,500,false);}
  N(v.schemaVersion==='member-enrollment-v1'&&C.op(v.id)&&C.id(v.personId)&&C.id(v.createdBy)&&C.rev(v.revision)&&v.revision>0&&['PRE_REGISTERED','INVITED','ACCEPTED','DECLINED','CANCELLED','COMPLETED'].includes(v.status),'SCHEMA_INVALID');
  N(K.equal(quick(v.registration),v.registration)&&Number.isSafeInteger(v.createdAt)&&Number.isSafeInteger(v.updatedAt)&&v.createdAt<=v.updatedAt&&Number.isSafeInteger(v.expiresAt)&&v.expiresAt>v.createdAt,'SCHEMA_INVALID');
  if(v.approval!==null){validateApprovalShape(v.approval,v.updatedAt);N(C.id(v.approval.reference)&&C.id(v.approval.approvedBy)&&['MEMBRO_INGRESSANTE','MEMBRO_EFETIVO'].includes(v.approval.membershipType)&&C.civilStart(v.approval.approvedOn)<=v.updatedAt,'SCHEMA_INVALID');}
  else N(v.draft===true&&v.status!=='COMPLETED','SCHEMA_INVALID');
  N(v.uid===null||C.id(v.uid),'SCHEMA_INVALID');for(const k of ['invitedAt','respondedAt','completedAt'])N(v[k]===null||Number.isSafeInteger(v[k])&&v.createdAt<=v[k]&&v[k]<=v.updatedAt,'SCHEMA_INVALID');
  N(!['ACCEPTED','DECLINED','COMPLETED'].includes(v.status)||v.uid!==null&&v.respondedAt!==null&&v.invitedAt!==null,'SCHEMA_INVALID');
  N(v.status!=='PRE_REGISTERED'||v.invitedAt===null&&v.uid===null&&v.respondedAt===null&&v.completedAt===null,'SCHEMA_INVALID');
  N(v.status!=='INVITED'||v.invitedAt!==null&&v.uid===null&&v.respondedAt===null,'SCHEMA_INVALID');
  N(v.status==='COMPLETED'?v.completedAt!==null:v.completedAt===null,'SCHEMA_INVALID');
  profile(v.profile,'9999-12-31');return v;
 }
 function response(old,expectedRevision,action,verified,now,projectId){
  N(old.revision===expectedRevision,'REVISION_CONFLICT');N(['ACCEPT','DECLINE'].includes(action)&&['INVITED','ACCEPTED'].includes(old.status)&&old.invitedAt!==null,'DOMAIN_STATE_INVALID');
  const uid=identity(old,verified,now,projectId);N(old.status!=='ACCEPTED'||action==='ACCEPT','DOMAIN_STATE_INVALID');
  return {...old,uid,status:action==='ACCEPT'?'ACCEPTED':'DECLINED',respondedAt:old.respondedAt||now,revision:old.revision+1,updatedAt:now};
 }
 function save(old,expectedRevision,patch,verified,now,projectId,today){
  N(old.revision===expectedRevision,'REVISION_CONFLICT');const uid=identity(old,verified,now,projectId);N(old.uid===uid&&old.status==='ACCEPTED','ACCESS_REVOKED');
  // Identifiers provided at pre-registration are deliberately absent from the
  // editable patch. Corrections go through the existing administrative flow.
  return {...old,revision:old.revision+1,profile:{...old.profile,...profile(patch,today)},updatedAt:now};
 }
 function normReceipt({personId,enrollmentId,uid,catalog,accepted,now,termVersion}){
  N(accepted===true&&C.id(personId)&&C.op(enrollmentId)&&C.id(uid)&&C.id(termVersion)&&Array.isArray(catalog)&&catalog.length>0,'COMMAND_PAYLOAD_INVALID');
  const documents=catalog.map(v=>{
   N(v?.status==='CURRENT'&&v.appliesToEnrollment===true&&C.id(v.id)&&C.id(v.version)&&C.id(v.approvalRef)&&typeof v.immutableVersionRef==='string'&&v.immutableVersionRef.length>0&&/^https:\/\//.test(v.pdfUrl),'DOMAIN_STATE_INVALID');
   N(C.civilStart(v.effectiveFrom)<=now,'DOMAIN_STATE_INVALID');return {id:v.id,version:v.version,immutableVersionRef:v.immutableVersionRef,contentHash:v.contentHash||null};
  });N(new Set(documents.map(v=>v.id)).size===documents.length,'DOMAIN_STATE_INVALID');
  return {schemaVersion:'member-norm-acknowledgement-v1',personId,enrollmentId,uid,at:now,termVersion,text:acknowledgement,documents};
 }
 function imageReceipt({personId,enrollmentId,uid,choice,term,now,previous}){
  N(C.id(personId)&&C.op(enrollmentId)&&C.id(uid)&&['GRANTED','DECLINED','REVOKED'].includes(choice)&&C.id(term?.version),'COMMAND_PAYLOAD_INVALID');
  N(choice!=='REVOKED'||previous?.state==='GRANTED','DOMAIN_STATE_INVALID');
  if(previous)N(previous.personId===personId&&previous.uid===uid&&previous.enrollmentId===enrollmentId,'AUTH_BINDING_INVALID');
  return {schemaVersion:'member-image-manifestation-v1',personId,enrollmentId,uid,at:now,state:choice,termVersion:term.version,text:text(term.text,3000,false),purpose:text(term.purpose,1000,false),previousHash:previous?C.hash(previous):null};
 }
 function ready(get,old,expectedRevision,verified,now,projectId,today,norms){
  N(old.approval!==null,'ADMISSION_APPROVAL_REQUIRED');
  N(old.revision===expectedRevision,'REVISION_CONFLICT');const uid=identity(old,verified,now,projectId);N(old.uid===uid&&old.status==='ACCEPTED'&&old.respondedAt!==null,'ACCESS_REVOKED');
  const state=completeness(get,old.profile,today);N(state.complete,'COMMAND_PAYLOAD_INVALID');
  const claim=get('memberIdentifierClaims/'+C.hash({kind:'CPF',value:state.profile.cpf}));N(!claim||claim.active===true&&claim.idPessoa===old.personId,'RECONCILIATION_REQUIRED');
  const receipt=old.normAcknowledgement;N(receipt,'NORM_ACKNOWLEDGEMENT_REQUIRED');
  N(receipt.personId===old.personId&&receipt.enrollmentId===old.id&&receipt.uid===uid&&receipt.at>=old.respondedAt&&receipt.at<=now,'AUTH_BINDING_INVALID');
  const current=normReceipt({personId:old.personId,enrollmentId:old.id,uid,catalog:norms,accepted:true,now,termVersion:receipt.termVersion});
  N(K.equal({...current,at:receipt.at},receipt),'NORMATIVE_VERSION_CONFLICT');
  // Returns protected ingress facts, never active membership. The caller must
  // commit them together with the existing ingress/binding kernel and receipt.
  return {personId:old.personId,uid,enrollmentId:old.id,membershipType:old.approval.membershipType,effectiveDate:today,completedAt:now,courseId:state.course.id,courseRevision:state.course.revision,profile:state.profile,normAcknowledgement:receipt};
 }
 return {quick,cpf,profile,eligibleCourse,completeness,identity,create,validate,response,save,normReceipt,imageReceipt,ready,acknowledgement};
}
