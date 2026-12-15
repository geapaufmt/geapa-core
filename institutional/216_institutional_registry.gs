// Canonical Institutional Identity, Communication Channels, Academic Affiliation,
// and Hybrid Custom Fields management.
// Course Catalog & RGA Masks remain owned solely by members/93a_member_course_catalog.gs.
function f4InstitutionalRegistry_(){
 const C=f4Core_(),F=f4Firestore_(),N=f4MemberAuthzContracts_().need;
 const PATH='institutionalIdentity/current',HISTORY_PATH='institutionalIdentityHistory/current',PUBLIC_PATH='publicInstitutional/current',COURSE_INDEX_PATH='institutionalCourseIndex/current';
 const CHANNEL_TYPES=['EMAIL','PHONE','WHATSAPP','WHATSAPP_GROUP','INSTAGRAM','FACEBOOK','LINKEDIN','TIKTOK','YOUTUBE','WEBSITE','ADDRESS','CUSTOM'];
 const CHANNEL_PURPOSES=['PRINCIPAL_CONTACT','PUBLIC_SOCIAL','WHATSAPP_GENERAL_GROUP','WHATSAPP_MEMBERS_GROUP','WHATSAPP_BOARD_GROUP','ADMISSION_SUPPORT','PUBLIC_SITE','PHYSICAL_ADDRESS','CUSTOM'];
 const SINGLETON_PURPOSES=['PRINCIPAL_CONTACT','WHATSAPP_GENERAL_GROUP','WHATSAPP_MEMBERS_GROUP','WHATSAPP_BOARD_GROUP','ADMISSION_SUPPORT'];
 const VISIBILITIES=['PUBLIC','MEMBERS','BOARD','RESTRICTED'];
 const CUSTOM_FIELD_TYPES=['TEXT','LONG_TEXT','URL','EMAIL','PHONE','DATE','NUMBER','ADDRESS','INSTITUTIONAL_REF'];
 const CUSTOM_FIELD_SCOPES=['IDENTITY','AFFILIATION'];
 const CUSTOM_FIELD_VISIBILITIES=['PUBLIC','MEMBERS','BOARD'];
 const RESERVED_KEYS=new Set(['officialname','officialacronym','foundedat','institutionalnature','purposes','mission','vision','values','slogan','shortdescription','institutionaldescription','logourl','logoalt','brandidentity','university','universityacronym','campus','institute','instituteacronym','primarycourseid','otheraffiliations','municipality','statecode','address','meetingplace','institutionallinks','rga','eligibility','eligibleforingress','permission','permissions','capability','capabilities','role','roles','approvalref','courseids','coordinator','president','board','active','schema','schemaversion','revision','publicupdate']);
 const hash=v=>C.hash(F.encode(v));

 function text(v,max=2000,min=0){
  N(typeof v==='string','COMMAND_PAYLOAD_INVALID');
  const cleaned=v.replace(/<script[\s\S]*?<\/script>/gi,'').replace(/<[^>]*>/g,'').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g,'').trim();
  N(cleaned.length>=min&&cleaned.length<=max,'COMMAND_PAYLOAD_INVALID');
  return cleaned;
 }

 function safeHttps(v,max=500,required=false){
  if(v==null||v===''){N(!required,'COMMAND_PAYLOAD_INVALID');return '';}
  const s=text(v,max,required?1:0);
  if(!s)return '';
  N(/^https:\/\/[A-Za-z0-9.-]+(?::\d+)?(?:\/[^\s<>"'\\]*)?$/i.test(s)&&!/^https:\/\/[^/]*@/i.test(s)&&!/^https:\/\/(?:localhost|127\.|169\.254\.|10\.|192\.168\.|172\.(?:1[6-9]|2\d|3[01])\.)/i.test(s),'COMMAND_PAYLOAD_INVALID');
  return s;
 }

 function isSecretInvite(v){
  return /(?:chat\.whatsapp\.com|joinchat|token=|invite\?)/i.test(String(v||''));
 }

 function validateChannelValue(type,raw){
  const v=text(raw,500,1);
  N(!/[\r\n]/.test(v),'COMMAND_PAYLOAD_INVALID');
  if(type==='EMAIL'){N(/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v),'COMMAND_PAYLOAD_INVALID');return v.toLowerCase();}
  if(['PHONE','WHATSAPP'].includes(type)){
   let digits=v.replace(/[\s()+.-]/g,'');N(/^\d{10,15}$/.test(digits),'COMMAND_PAYLOAD_INVALID');
   if(digits.length===10||digits.length===11)digits='55'+digits;
   return '+'+digits;
  }
  if(type==='WHATSAPP_GROUP'){return safeHttps(v,500,true);}
  if(['INSTAGRAM','TIKTOK'].includes(type)){
   if(v.startsWith('http://')||v.startsWith('https://'))return safeHttps(v,500,true);
   const h=v.replace(/^@+/,'');N(/^[A-Za-z0-9._]{1,40}$/.test(h)&&!h.includes('..'),'COMMAND_PAYLOAD_INVALID');
   return '@'+h;
  }
  if(['FACEBOOK','LINKEDIN','YOUTUBE','WEBSITE'].includes(type))return safeHttps(v,500,true);
  if(type==='ADDRESS'){N(v.length>=3,'COMMAND_PAYLOAD_INVALID');return v;}
  if(/^https?:\/\//i.test(v))return safeHttps(v,500,true);
  return v;
 }

 function normalizeChannel(raw){
  N(raw&&typeof raw==='object'&&!Array.isArray(raw),'SCHEMA_INVALID');
  C.exact(raw,['id','purpose','type','label','value','description','visibility','active','essential','order','showInPublic','showInMemberArea','showInCommunications','audienceTypes','updatedAt','updatedByPersonId']);
  N(C.id(raw.id)&&CHANNEL_PURPOSES.includes(raw.purpose)&&CHANNEL_TYPES.includes(raw.type)&&VISIBILITIES.includes(raw.visibility),'SCHEMA_INVALID');
  N(typeof raw.active==='boolean'&&typeof raw.essential==='boolean'&&Number.isInteger(raw.order)&&raw.order>=0&&raw.order<=1000,'SCHEMA_INVALID');
  N(typeof raw.showInPublic==='boolean'&&typeof raw.showInMemberArea==='boolean'&&typeof raw.showInCommunications==='boolean','SCHEMA_INVALID');
  N(Array.isArray(raw.audienceTypes)&&raw.audienceTypes.length>0&&raw.audienceTypes.length<=2&&new Set(raw.audienceTypes).size===raw.audienceTypes.length&&raw.audienceTypes.every(a=>['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(a)),'SCHEMA_INVALID');
  const label=text(raw.label,120,1),value=validateChannelValue(raw.type,raw.value),description=text(raw.description||'',400,0);
  // Invite links and internal WhatsApp groups can never reach PUBLIC projections or bundles.
  if(raw.type==='WHATSAPP_GROUP'||raw.purpose.startsWith('WHATSAPP_')||isSecretInvite(value)){
   N(raw.visibility!=='PUBLIC'&&raw.showInPublic===false,'CHANNEL_VISIBILITY_RESTRICTED');
  }
  if(raw.purpose==='WHATSAPP_BOARD_GROUP'){
   N(['BOARD','RESTRICTED'].includes(raw.visibility)&&raw.showInPublic===false&&raw.showInMemberArea===false,'CHANNEL_VISIBILITY_RESTRICTED');
  }
  if(raw.visibility!=='PUBLIC')N(raw.showInPublic===false,'CHANNEL_VISIBILITY_RESTRICTED');
  if(['BOARD','RESTRICTED'].includes(raw.visibility))N(raw.showInMemberArea===false,'CHANNEL_VISIBILITY_RESTRICTED');
  return {id:raw.id,purpose:raw.purpose,type:raw.type,label,value,description,visibility:raw.visibility,active:raw.active,essential:raw.essential,order:raw.order,showInPublic:raw.showInPublic,showInMemberArea:raw.showInMemberArea,showInCommunications:raw.showInCommunications,audienceTypes:raw.audienceTypes.slice(),updatedAt:raw.updatedAt??null,updatedByPersonId:raw.updatedByPersonId||null};
 }

 function validateCustomFieldValue(type,raw){
  const v=text(raw,type==='LONG_TEXT'?4000:500,1);
  if(type==='EMAIL'){N(/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v),'COMMAND_PAYLOAD_INVALID');return v.toLowerCase();}
  if(type==='URL')return safeHttps(v,500,true);
  if(type==='PHONE'){let d=v.replace(/[\s()+.-]/g,'');N(/^\d{10,15}$/.test(d),'COMMAND_PAYLOAD_INVALID');if(d.length===10||d.length===11)d='55'+d;return '+'+d;}
  if(type==='DATE'){C.civilStart(v);return v;}
  if(type==='NUMBER'){N(/^-?\d+(?:[.,]\d+)?$/.test(v),'COMMAND_PAYLOAD_INVALID');return v.replace(',','.');}
  return v;
 }

 function normalizeCustomField(raw){
  N(raw&&typeof raw==='object'&&!Array.isArray(raw),'SCHEMA_INVALID');
  C.exact(raw,['id','key','label','type','value','scope','tier','visibility','order','active','description','updatedAt','updatedByPersonId']);
  N(C.id(raw.id)&&CUSTOM_FIELD_TYPES.includes(raw.type)&&CUSTOM_FIELD_SCOPES.includes(raw.scope)&&raw.tier==='OPTIONAL'&&CUSTOM_FIELD_VISIBILITIES.includes(raw.visibility),'CUSTOM_FIELD_PROTECTED');
  const key=text(raw.key,64,2);N(/^[A-Za-z][A-Za-z0-9_]{1,63}$/.test(key),'COMMAND_PAYLOAD_INVALID');
  N(!RESERVED_KEYS.has(key.toLowerCase().replace(/_/g,'')),'CUSTOM_FIELD_PROTECTED');
  const value=validateCustomFieldValue(raw.type,raw.value);
  if(raw.visibility==='PUBLIC')N(!isSecretInvite(value),'CHANNEL_VISIBILITY_RESTRICTED');
  N(typeof raw.active==='boolean'&&Number.isInteger(raw.order)&&raw.order>=0&&raw.order<=1000,'SCHEMA_INVALID');
  return {id:raw.id,key,label:text(raw.label,120,1),type:raw.type,value,scope:raw.scope,tier:'OPTIONAL',visibility:raw.visibility,order:raw.order,active:raw.active,description:text(raw.description||'',300,0),updatedAt:raw.updatedAt??null,updatedByPersonId:raw.updatedByPersonId||null};
 }

 function hexColor(v,fallback){
  if(v==null||v==='')return fallback;
  const s=String(v).trim();N(/^#[0-9a-fA-F]{6}$/.test(s),'COMMAND_PAYLOAD_INVALID');return s.toLowerCase();
 }

 function empty(){
  return {
   schemaVersion:'institutional-identity-v1',id:'current',revision:0,
   identity:{officialName:'',officialAcronym:'',foundedAt:'',institutionalNature:'',purposes:'',mission:'',vision:'',values:'',slogan:'',shortDescription:'',institutionalDescription:'',logoUrl:'',logoAlt:'',brandIdentity:{primaryColor:'#167d0a',secondaryColor:'#5c371a',accentColor:'#183f32',darkColor:'#163226',signatureText:''}},
   affiliation:{university:'',universityAcronym:'',campus:'',institute:'',instituteAcronym:'',primaryCourseId:null,otherAffiliations:[],municipality:'',stateCode:'',address:'',meetingPlace:'',institutionalLinks:[],publicVisibility:{showAddress:true,showUniversity:true,showInstitute:true,showPrimaryCourse:true}},
   channels:[],customFields:[],updatedAt:null,updatedByPersonId:null,lastOperationId:null
  };
 }

 function validate(doc){
  N(doc&&typeof doc==='object'&&!Array.isArray(doc),'SCHEMA_INVALID');
  C.exact(doc,['schemaVersion','id','revision','identity','affiliation','channels','customFields','updatedAt','updatedByPersonId','lastOperationId']);
  N(doc.schemaVersion==='institutional-identity-v1'&&doc.id==='current'&&C.rev(doc.revision),'SCHEMA_INVALID');
  const i=doc.identity;N(i&&typeof i==='object','SCHEMA_INVALID');
  C.exact(i,['officialName','officialAcronym','foundedAt','institutionalNature','purposes','mission','vision','values','slogan','shortDescription','institutionalDescription','logoUrl','logoAlt','brandIdentity']);
  text(i.officialName,200);text(i.officialAcronym,40);if(i.foundedAt)C.civilStart(i.foundedAt);text(i.institutionalNature,500);text(i.purposes,3000);text(i.mission,1500);text(i.vision,1500);text(i.values,1500);text(i.slogan,300);text(i.shortDescription,600);text(i.institutionalDescription,4000);if(i.logoUrl)safeHttps(i.logoUrl,500,true);text(i.logoAlt,180);
  const b=i.brandIdentity;C.exact(b,['primaryColor','secondaryColor','accentColor','darkColor','signatureText']);
  hexColor(b.primaryColor,'#167d0a');hexColor(b.secondaryColor,'#5c371a');hexColor(b.accentColor,'#183f32');hexColor(b.darkColor,'#163226');text(b.signatureText,300);

  const a=doc.affiliation;N(a&&typeof a==='object','SCHEMA_INVALID');
  C.exact(a,['university','universityAcronym','campus','institute','instituteAcronym','primaryCourseId','otherAffiliations','municipality','stateCode','address','meetingPlace','institutionalLinks','publicVisibility']);
  text(a.university,200);text(a.universityAcronym,40);text(a.campus,180);text(a.institute,200);text(a.instituteAcronym,40);
  N(a.primaryCourseId===null||C.id(a.primaryCourseId),'SCHEMA_INVALID');
  text(a.municipality,120);if(a.stateCode)N(/^[A-Z]{2}$/.test(a.stateCode),'SCHEMA_INVALID');text(a.address,400);text(a.meetingPlace,240);
  N(Array.isArray(a.otherAffiliations)&&a.otherAffiliations.length<=20,'SCOPE_TOO_LARGE');
  for(const o of a.otherAffiliations){C.exact(o,['id','label','acronym','unitType','url','notes']);N(C.id(o.id),'SCHEMA_INVALID');text(o.label,180,1);text(o.acronym,40);text(o.unitType,80);if(o.url)safeHttps(o.url,500,true);text(o.notes,400);}
  N(Array.isArray(a.institutionalLinks)&&a.institutionalLinks.length<=20,'SCOPE_TOO_LARGE');
  for(const l of a.institutionalLinks){C.exact(l,['id','label','url','unit']);N(C.id(l.id),'SCHEMA_INVALID');text(l.label,120,1);safeHttps(l.url,500,true);text(l.unit,120);}
  C.exact(a.publicVisibility,['showAddress','showUniversity','showInstitute','showPrimaryCourse']);
  N(Object.values(a.publicVisibility).every(v=>typeof v==='boolean'),'SCHEMA_INVALID');

  N(Array.isArray(doc.channels)&&doc.channels.length<=80,'SCOPE_TOO_LARGE');
  const chList=doc.channels.map(normalizeChannel);
  N(new Set(chList.map(c=>c.id)).size===chList.length,'SCHEMA_INVALID');
  for(const sp of SINGLETON_PURPOSES)N(chList.filter(c=>c.active&&c.purpose===sp).length<=1,'SCHEMA_INVALID');

  N(Array.isArray(doc.customFields)&&doc.customFields.length<=50,'SCOPE_TOO_LARGE');
  const cfList=doc.customFields.map(normalizeCustomField);
  N(new Set(cfList.map(f=>f.id)).size===cfList.length,'SCHEMA_INVALID');
  N(new Set(cfList.map(f=>f.scope+':'+f.key.toLowerCase())).size===cfList.length,'SCHEMA_INVALID');
  return doc;
 }

 function resolvePrimaryCourse(get,doc){
  const courseIdx=get(COURSE_INDEX_PATH);
  const courseIds=Array.isArray(courseIdx?.courseIds)?courseIdx.courseIds:[];
  for(const cid of courseIds){
   const c=get('memberCourseCatalog/'+cid);
   if(c&&c.isPrimaryAffiliation===true)return c;
  }
  const fallbackId=courseIdx?.primaryCourseId||doc?.affiliation?.primaryCourseId||null;
  return fallbackId?get('memberCourseCatalog/'+fallbackId):null;
 }

 function projectPublic(get,doc,now){
  validate(doc);
  const a=doc.affiliation,pv=a.publicVisibility;
  const primary=pv.showPrimaryCourse?resolvePrimaryCourse(get,doc):null;
  const safeChannels=doc.channels.filter(c=>c.active===true&&c.visibility==='PUBLIC'&&c.showInPublic===true&&c.type!=='WHATSAPP_GROUP'&&!c.purpose.startsWith('WHATSAPP_')&&!isSecretInvite(c.value))
   .sort((x,y)=>x.order-y.order||x.id.localeCompare(y.id))
   .map(({id,purpose,type,label,value,description,order})=>({id,purpose,type,label,value,description,order}));
  const safeFields=doc.customFields.filter(f=>f.active===true&&f.visibility==='PUBLIC'&&!isSecretInvite(f.value))
   .sort((x,y)=>x.order-y.order||x.id.localeCompare(y.id))
   .map(({id,key,label,type,value,scope,description,order})=>({id,key,label,type,value,scope,description,order}));
  const pubAff={
   university:pv.showUniversity?a.university:'',universityAcronym:pv.showUniversity?a.universityAcronym:'',campus:pv.showUniversity?a.campus:'',
   institute:pv.showInstitute?a.institute:'',instituteAcronym:pv.showInstitute?a.instituteAcronym:'',
   primaryCourse:primary?{id:primary.id,name:primary.name,shortName:primary.shortName||''}:null,
   otherAffiliations:a.otherAffiliations.map(({id,label,acronym,unitType,url,notes})=>({id,label,acronym,unitType,url,notes})),
   municipality:a.municipality,stateCode:a.stateCode,address:pv.showAddress?a.address:'',meetingPlace:pv.showAddress?a.meetingPlace:'',
   institutionalLinks:a.institutionalLinks.map(({id,label,url,unit})=>({id,label,url,unit}))
  };
  return {
   schemaVersion:'geapa-public-institutional-v1',id:'current',published:true,sanitized:true,
   sourceRevision:doc.revision,sourceHash:hash(doc),publishedAt:now,
   identity:{officialName:doc.identity.officialName,officialAcronym:doc.identity.officialAcronym,foundedAt:doc.identity.foundedAt,institutionalNature:doc.identity.institutionalNature,purposes:doc.identity.purposes,mission:doc.identity.mission,vision:doc.identity.vision,values:doc.identity.values,slogan:doc.identity.slogan,shortDescription:doc.identity.shortDescription,institutionalDescription:doc.identity.institutionalDescription,logoUrl:doc.identity.logoUrl,logoAlt:doc.identity.logoAlt,signatureText:doc.identity.brandIdentity.signatureText||''},
   affiliation:pubAff,channels:safeChannels,customFields:safeFields
  };
 }

 function memberChannels(get,membershipState){
  if(!['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(membershipState))return [];
  const doc=get(PATH);if(!doc||doc.schemaVersion!=='institutional-identity-v1')return [];
  return (doc.channels||[]).filter(c=>c.active===true&&['PUBLIC','MEMBERS'].includes(c.visibility)&&c.showInMemberArea===true&&c.purpose!=='WHATSAPP_BOARD_GROUP'&&(!Array.isArray(c.audienceTypes)||!c.audienceTypes.length||c.audienceTypes.includes(membershipState)))
   .sort((x,y)=>x.order-y.order||x.id.localeCompare(y.id))
   .map(({id,purpose,type,label,value,description,visibility,order,showInCommunications})=>({id,purpose,type,label,value,description,visibility,order,showInCommunications:showInCommunications===true}));
 }

 function resolveByPurpose(doc,purpose,opts={}){
  if(!doc||!Array.isArray(doc.channels))return null;
  const rows=doc.channels.filter(c=>c.active===true&&c.purpose===purpose&&(opts.visibility?opts.visibility.includes(c.visibility):true)&&(!opts.membershipType||!Array.isArray(c.audienceTypes)||!c.audienceTypes.length||c.audienceTypes.includes(opts.membershipType))&&(!opts.forCommunications||c.showInCommunications===true))
   .sort((x,y)=>x.order-y.order||x.id.localeCompare(y.id));
  return opts.all?rows:(rows[0]||null);
 }

 function mailBrandValues(get){
  const legacy=get('memberOperationalConfig/mailBrand'),doc=get(PATH);
  if(doc&&doc.schemaVersion==='institutional-identity-v1'){
   const emailCh=resolveByPurpose(doc,'PRINCIPAL_CONTACT')||doc.channels.find(c=>c.active&&c.type==='EMAIL'&&c.visibility!=='RESTRICTED');
   const primaryCourse=resolvePrimaryCourse(get,doc);
   const lv=legacy?.values||{};
   return {
    schemaVersion:'member-mail-brand-v1',revision:doc.revision||legacy?.revision||1,approvalRef:legacy?.approvalRef||'CANONICAL_IDENTITY',
    values:{
     orgName:doc.identity.officialName||lv.orgName||'Grupo de Estudos e Apoio à Produção Agrícola',
     shortName:doc.identity.officialAcronym||lv.shortName||'GEAPA',
     quote:doc.identity.slogan||lv.quote||'"Cultivar o Conhecimento Para Colher Sabedoria"',
     officialEmail:emailCh?.value||lv.officialEmail||'',
     universityName:doc.affiliation.university||lv.universityName||'',
     universityShortName:doc.affiliation.universityAcronym||lv.universityShortName||'',
     instituteName:doc.affiliation.institute||lv.instituteName||'',
     instituteShortName:doc.affiliation.instituteAcronym||lv.instituteShortName||'',
     courseName:primaryCourse?.name||lv.courseName||'',
     greenColor:doc.identity.brandIdentity.primaryColor||lv.greenColor||'#167d0a',
     brownColor:doc.identity.brandIdentity.secondaryColor||lv.brownColor||'#5c371a',
     blackColor:doc.identity.brandIdentity.darkColor||lv.blackColor||'#163226'
    }
   };
  }
  return legacy||null;
 }

 return {PATH,HISTORY_PATH,PUBLIC_PATH,COURSE_INDEX_PATH,CHANNEL_TYPES,CHANNEL_PURPOSES,SINGLETON_PURPOSES,VISIBILITIES,CUSTOM_FIELD_TYPES,CUSTOM_FIELD_SCOPES,CUSTOM_FIELD_VISIBILITIES,empty,validate,normalizeChannel,normalizeCustomField,validateChannelValue,validateCustomFieldValue,safeHttps,text,isSecretInvite,hexColor,projectPublic,memberChannels,resolveByPurpose,mailBrandValues};
}

function f4InstitutionalRegistryCommands_(){
 const C=f4Core_(),F=f4Firestore_(),N=f4MemberAuthzContracts_().need,R=f4InstitutionalRegistry_(),Rga=f4MemberRga_(),P=f4TransactionPlans_();
 const Cal=typeof f4ActivitiesDate_==='function'?f4ActivitiesDate_():{civilDate:n=>Utilities.formatDate(new Date(n),'America/Cuiaba','yyyy-MM-dd')};
 const CONTROL='institutionalRegistryControl/current',TYPE='institutional.registry.manage',CAP='INSTITUTIONAL_CONTACT_EDIT';
 const ACTIONS=['IDENTITY_EDITORIAL_UPDATE','IDENTITY_CONSTITUTIVE_UPDATE','CUSTOM_FIELD_UPSERT','CUSTOM_FIELD_REMOVE','CUSTOM_FIELD_REORDER','CHANNEL_UPSERT','CHANNEL_SET_ACTIVE','CHANNEL_REMOVE','CHANNEL_REORDER','AFFILIATION_UPDATE'];
 const hash=v=>C.hash(F.encode(v)),hex=x=>typeof x==='string'&&/^[a-f0-9]{64}$/.test(x);

 function hasActiveSubstitution(get,c,boardId,personId,functionId,now){
  const sub=get('institutionalPresidentialSubstitutions/current')||c.presidentialSubstitution||null;
  return !!(sub&&sub.active===true&&sub.boardId===boardId&&sub.personId===personId&&sub.functionId===functionId&&Number.isSafeInteger(sub.startsAt)&&Number.isSafeInteger(sub.endsAt)&&sub.startsAt<=now&&now<sub.endsAt&&typeof sub.reason==='string'&&sub.reason.trim().length>=5);
 }

 function requiredMaskFor(input,currentDoc){
  const a=input?.action;
  if(a==='IDENTITY_EDITORIAL_UPDATE')return 'editorialIdentity';
  if(a==='IDENTITY_CONSTITUTIVE_UPDATE')return 'constitutiveIdentity';
  if(['CUSTOM_FIELD_UPSERT','CUSTOM_FIELD_REMOVE','CUSTOM_FIELD_REORDER'].includes(a)){
   if(input?.scope==='AFFILIATION'||input?.customField?.scope==='AFFILIATION')return 'affiliation';
   const targetFieldId=a==='CUSTOM_FIELD_REMOVE'?input?.fieldId:input?.customField?.id;
   if(targetFieldId&&Array.isArray(currentDoc?.customFields)){
    const existing=currentDoc.customFields.find(f=>f.id===targetFieldId);
    if(existing&&existing.scope==='AFFILIATION')return 'affiliation';
   }
   return 'customFields';
  }
  if(['CHANNEL_UPSERT','CHANNEL_SET_ACTIVE','CHANNEL_REMOVE','CHANNEL_REORDER'].includes(a))return 'channels';
  if(a==='AFFILIATION_UPDATE')return 'affiliation';
  N(false,'COMMAND_PAYLOAD_INVALID');
 }

 function resolveCompetence(get,config,c,auth,maskKey,input,now){
  if(auth.technical)return {personId:auth.actor.actor.h.id,roleKey:'DEV_ADMIN',actingAsPresident:false,substitutionKind:null,boardId:null,canManageBoardChannels:true};
  const personId=auth.actor.actor.h.id;
  const dirs=auth.actor.derived.currentDirectors||[];
  const matchedDirs=dirs.filter(d=>auth.policies.some(p=>p.proofKind==='ROLE'&&p.fieldMasks?.[CAP]?.includes(maskKey)&&p.actorSelector.roleKey===d.roleKey&&p.actorSelector.group===d.group&&p.actorSelector.actorScope===d.scopeKey));
  N(matchedDirs.length>0,'AUTHORIZATION_DENIED');

  const boardIds=Array.isArray(c.boardIds)&&c.boardIds.length?c.boardIds:[...new Set(matchedDirs.map(d=>d.idDiretoria))];
  const admin=matchedDirs.find(d=>d.roleKey==='DIRETOR_ADMINISTRATIVO'&&d.scopeKey==='ADMINISTRACAO');
  const pres=matchedDirs.find(d=>d.roleKey==='PRESIDENTE'&&d.scopeKey==='PRESIDENCIA');
  const vice=matchedDirs.find(d=>d.roleKey==='VICE_PRESIDENTE'&&d.scopeKey==='PRESIDENCIA');
  const comm=matchedDirs.find(d=>d.roleKey==='DIRETOR_COMUNICACAO'&&d.scopeKey==='COMUNICACAO');

  if(pres)return {personId,roleKey:'PRESIDENTE',actingAsPresident:false,substitutionKind:null,boardId:pres.idDiretoria,canManageBoardChannels:true};
  if(admin)return {personId,roleKey:'DIRETOR_ADMINISTRATIVO',actingAsPresident:false,substitutionKind:null,boardId:admin.idDiretoria,canManageBoardChannels:true};
  if(vice&&boardIds.includes(vice.idDiretoria)){
   const comp=f4InstitutionalMinutes_().composition(get,config,vice.idDiretoria,Cal.civilDate(now));
   N(comp.people.some(p=>p.personId===personId),'AUTHORIZATION_DENIED');
   const boardHasPresident=comp.people.some(p=>p.functions.some(f=>f.roleKey==='PRESIDENTE'));
   const explicitSub=hasActiveSubstitution(get,c,vice.idDiretoria,personId,vice.idVigencia,now);
   N(!boardHasPresident||explicitSub,'PRESIDENTIAL_SUBSTITUTION_REQUIRED');
   return {personId,roleKey:'VICE_PRESIDENTE',actingAsPresident:true,substitutionKind:!boardHasPresident?'PRESIDENTIAL_VACANCY':'EXPLICIT_SUBSTITUTION',boardId:vice.idDiretoria,canManageBoardChannels:true};
  }
  if(comm){
   N(['editorialIdentity','customFields','channels'].includes(maskKey),'AUTHORIZATION_DENIED');
   if(input?.channel&&(input.channel.purpose==='WHATSAPP_BOARD_GROUP'||input.channel.visibility==='BOARD'||input.channel.visibility==='RESTRICTED'))N(false,'AUTHORIZATION_DENIED');
   return {personId,roleKey:'DIRETOR_COMUNICACAO',actingAsPresident:false,substitutionKind:null,boardId:comm.idDiretoria,canManageBoardChannels:false};
  }
  N(false,'AUTHORIZATION_DENIED');
 }

 function actorAdmitted(get,c,uid,now){
  const listOk=Array.isArray(c?.actorUids)&&c.actorUids.length<=32;
  if(listOk&&c.actorUids.includes(uid))return true;
  if(c?.selfMembersEnabled!==true)return false;
  try{
   const a=f4MemberAuthz_().identify(get,uid,now);
   return Boolean(a?.binding?.active&&a?.derived?.state&&['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(a.derived.state.state)&&!a.derived.state.blocked);
  }catch{return false;}
 }

 function control(get,config,identity,now,admit,maskKey,input,inspection=false){
  C.destination(config);const c=get(CONTROL);
  const actual=f4CommandExecutorId_(),expected=inspection&&actual==='CANONICAL_READ_ONLY'?(f4ExecutionEnvironment_().production?'CF_GEN2_PROD_V1':'CF_GEN2_DEV_EDIT_V1'):actual;
  const validActors=(Array.isArray(c?.actorUids)&&c.actorUids.length>0&&c.actorUids.length<=32)||(c?.selfMembersEnabled===true&&(!c.actorUids||(Array.isArray(c.actorUids)&&c.actorUids.length<=32)));
  N(c?.schemaVersion==='institutional-registry-control-v1'&&c.projectId===config.projectId&&c.executor===expected&&c.commandType===TYPE&&c.appCheck?.mode==='REQUIRED'&&C.rev(c.revision)&&c.revision>0&&C.rev(c.epoch)&&c.epoch>0&&validActors&&actorAdmitted(get,c,identity.uid,now),'ACCESS_REVOKED');
  N(c.rateLimit?.windowMs===3600000&&Number.isInteger(c.rateLimit.maxAdmissions)&&c.rateLimit.maxAdmissions>0&&c.rateLimit.maxAdmissions<=120,'ACCESS_REVOKED');
  if(admit)N(c.enabled===true&&f4ServiceAvailability_().live(c,now),'PILOT_DISABLED');
  const auth=f4InstitutionalPolicies_(get,identity,now,c.policyIds,CAP,R.PATH);
  N(auth.mask.includes(maskKey),'AUTHORIZATION_DENIED');
  const competence=resolveCompetence(get,config,c,auth,maskKey,input,now);
  return {c,auth,competence};
 }

 function permissionsSummary(get,config,identity,now){
  const out={canEditEditorialIdentity:false,canEditConstitutiveIdentity:false,canManageChannels:false,canManageBoardChannels:false,canEditAffiliation:false,canManageCourses:false,effectiveRoleKey:null,substitutionKind:null,substitutionRequiredHint:false};
  const coursePerms=typeof f4MemberCourseCatalogCommands_==='function'?f4MemberCourseCatalogCommands_().permissionsSummary(get,config,identity,now):{canManageCourses:false,roleKey:null,substitutionKind:null,substitutionRequiredHint:false};
  out.canManageCourses=coursePerms.canManageCourses===true;
  if(coursePerms.substitutionRequiredHint)out.substitutionRequiredHint=true;
  const c=get(CONTROL);
  if(c&&c.enabled===true&&f4ServiceAvailability_().live(c,now)&&actorAdmitted(get,c,identity.uid,now)){
   const check=(mask,key,sample={})=>{try{const r=control(get,config,identity,now,true,mask,sample,true);out.effectiveRoleKey=out.effectiveRoleKey||r.competence.roleKey;out.substitutionKind=out.substitutionKind||r.competence.substitutionKind;return r.competence;}catch(e){if(e.code==='PRESIDENTIAL_SUBSTITUTION_REQUIRED')out.substitutionRequiredHint=true;if(!['AUTHORIZATION_DENIED','ACCESS_REVOKED','PILOT_DISABLED','M13_AUTHZ_DENIED','PRESIDENTIAL_SUBSTITUTION_REQUIRED','MEETING_OUTSIDE_BOARD','BOARD_COMPOSITION_UNAVAILABLE'].includes(e.code))throw e;return null;}};
   if(check('editorialIdentity'))out.canEditEditorialIdentity=true;
   if(check('constitutiveIdentity'))out.canEditConstitutiveIdentity=true;
   const chComp=check('channels');if(chComp){out.canManageChannels=true;out.canManageBoardChannels=!!chComp.canManageBoardChannels;}
   if(check('affiliation'))out.canEditAffiliation=true;
  }
  if(!out.effectiveRoleKey&&coursePerms.roleKey)out.effectiveRoleKey=coursePerms.roleKey;
  if(!out.substitutionKind&&coursePerms.substitutionKind)out.substitutionKind=coursePerms.substitutionKind;
  return out;
 }

 function prepareState(get,o,input,operationId,competence){
  N(input&&typeof input==='object'&&!Array.isArray(input)&&ACTIONS.includes(input.action),'COMMAND_PAYLOAD_INVALID');
  const now=o.clock(),currentDoc=get(R.PATH);
  if(currentDoc)R.validate(currentDoc);
  const doc=currentDoc?JSON.parse(JSON.stringify(currentDoc)):R.empty();
  N(Number.isSafeInteger(input.expectedRevision)&&input.expectedRevision===doc.revision,'REVISION_CONFLICT');

  let beforeSnapshot=null,afterSnapshot=null,targetId=R.PATH,basis='',section='identity';

  if(input.action==='IDENTITY_EDITORIAL_UPDATE'){
   C.exact(input,['action','expectedRevision','patch',...(Object.hasOwn(input,'reason')?['reason']:[])]);
   const p=input.patch;N(p&&typeof p==='object'&&!Array.isArray(p),'COMMAND_PAYLOAD_INVALID');
   C.exact(p,['mission','vision','values','slogan','shortDescription','institutionalDescription','logoUrl','logoAlt','brandIdentity']);
   basis=R.text(input.reason||'',1000,0);
   beforeSnapshot={...doc.identity};
   const nextId={
    ...doc.identity,
    mission:R.text(p.mission,1500,0),vision:R.text(p.vision,1500,0),values:R.text(p.values,1500,0),
    slogan:R.text(p.slogan,300,0),shortDescription:R.text(p.shortDescription,600,0),
    institutionalDescription:R.text(p.institutionalDescription,4000,0),
    logoUrl:R.safeHttps(p.logoUrl,500,false),logoAlt:R.text(p.logoAlt,180,0),
    brandIdentity:{
     primaryColor:R.hexColor(p.brandIdentity?.primaryColor,'#167d0a'),
     secondaryColor:R.hexColor(p.brandIdentity?.secondaryColor,'#5c371a'),
     accentColor:R.hexColor(p.brandIdentity?.accentColor,'#183f32'),
     darkColor:R.hexColor(p.brandIdentity?.darkColor,'#163226'),
     signatureText:R.text(p.brandIdentity?.signatureText||'',300,0)
    }
   };
   N(JSON.stringify(nextId)!==JSON.stringify(doc.identity),'COMMAND_PAYLOAD_INVALID');
   doc.identity=nextId;afterSnapshot=nextId;section='identity';
  }else if(input.action==='IDENTITY_CONSTITUTIVE_UPDATE'){
   C.exact(input,['action','expectedRevision','patch','basis','confirmBasis']);
   basis=R.text(input.basis,1000,10);N(input.confirmBasis===true,'BASIS_REQUIRED');
   const p=input.patch;C.exact(p,['officialName','officialAcronym','foundedAt','institutionalNature','purposes']);
   beforeSnapshot={officialName:doc.identity.officialName,officialAcronym:doc.identity.officialAcronym,foundedAt:doc.identity.foundedAt,institutionalNature:doc.identity.institutionalNature,purposes:doc.identity.purposes};
   const foundedAt=p.foundedAt?String(p.foundedAt).trim():'';if(foundedAt)C.civilStart(foundedAt);
   const nextC={officialName:R.text(p.officialName,200,2),officialAcronym:R.text(p.officialAcronym,40,2),foundedAt,institutionalNature:R.text(p.institutionalNature,500,0),purposes:R.text(p.purposes,3000,0)};
   N(JSON.stringify(nextC)!==JSON.stringify(beforeSnapshot),'COMMAND_PAYLOAD_INVALID');
   doc.identity={...doc.identity,...nextC};afterSnapshot=nextC;section='identity';
  }else if(input.action==='CUSTOM_FIELD_UPSERT'){
   C.exact(input,['action','expectedRevision','customField',...(Object.hasOwn(input,'reason')?['reason']:[])]);
   basis=R.text(input.reason||'',1000,0);
   const cf=input.customField,id=cf.id||('CF_'+operationId.slice(0,12));
   const existing=doc.customFields.find(f=>f.id===id)||null;
   if(existing&&existing.scope==='AFFILIATION')N(competence.roleKey!=='DIRETOR_COMUNICACAO','AUTHORIZATION_DENIED');
   const candidate=R.normalizeCustomField({id,key:cf.key,label:cf.label,type:cf.type,value:cf.value,scope:cf.scope,tier:'OPTIONAL',visibility:cf.visibility,order:Number.isInteger(cf.order)?cf.order:doc.customFields.length,active:cf.active!==false,description:cf.description||'',updatedAt:now,updatedByPersonId:competence.personId});
   beforeSnapshot=existing;afterSnapshot=candidate;targetId=id;section=candidate.scope==='AFFILIATION'?'affiliation':'identity';
   doc.customFields=[...doc.customFields.filter(f=>f.id!==id),candidate].sort((a,b)=>a.order-b.order||a.id.localeCompare(b.id));
  }else if(input.action==='CUSTOM_FIELD_REMOVE'){
   C.exact(input,['action','expectedRevision','fieldId',...(Object.hasOwn(input,'reason')?['reason']:[])]);
   basis=R.text(input.reason||'',1000,0);
   const existing=doc.customFields.find(f=>f.id===input.fieldId);N(existing,'RESOURCE_NOT_FOUND');
   if(existing.scope==='AFFILIATION')N(competence.roleKey!=='DIRETOR_COMUNICACAO','AUTHORIZATION_DENIED');
   beforeSnapshot=existing;afterSnapshot=null;targetId=existing.id;section=existing.scope==='AFFILIATION'?'affiliation':'identity';
   doc.customFields=doc.customFields.filter(f=>f.id!==input.fieldId);
  }else if(input.action==='CUSTOM_FIELD_REORDER'){
   C.exact(input,['action','expectedRevision','scope','orderedIds']);
   N(R.CUSTOM_FIELD_SCOPES.includes(input.scope)&&Array.isArray(input.orderedIds),'COMMAND_PAYLOAD_INVALID');
   const scoped=doc.customFields.filter(f=>f.scope===input.scope);
   N(input.orderedIds.length===scoped.length&&new Set(input.orderedIds).size===scoped.length&&scoped.every(f=>input.orderedIds.includes(f.id)),'COMMAND_PAYLOAD_INVALID');
   beforeSnapshot=scoped.map(f=>f.id);afterSnapshot=input.orderedIds.slice();section=input.scope==='AFFILIATION'?'affiliation':'identity';
   const map=new Map(input.orderedIds.map((id,idx)=>[id,idx]));
   doc.customFields=doc.customFields.map(f=>f.scope===input.scope?{...f,order:map.get(f.id),updatedAt:now,updatedByPersonId:competence.personId}:f).sort((a,b)=>a.order-b.order||a.id.localeCompare(b.id));
  }else if(input.action==='CHANNEL_UPSERT'){
   C.exact(input,['action','expectedRevision','channel',...(Object.hasOwn(input,'reason')?['reason']:[])]);
   basis=R.text(input.reason||'',1000,0);
   const raw=input.channel,id=raw.id||('CH_'+operationId.slice(0,12));
   const existing=doc.channels.find(c=>c.id===id)||null;
   if(existing&&!competence.canManageBoardChannels&&(existing.purpose==='WHATSAPP_BOARD_GROUP'||['BOARD','RESTRICTED'].includes(existing.visibility)))N(false,'AUTHORIZATION_DENIED');
   const candidate=R.normalizeChannel({id,purpose:raw.purpose,type:raw.type,label:raw.label,value:raw.value,description:raw.description||'',visibility:raw.visibility,active:raw.active!==false,essential:existing?existing.essential:raw.essential===true,order:Number.isInteger(raw.order)?raw.order:doc.channels.length,showInPublic:raw.showInPublic===true,showInMemberArea:raw.showInMemberArea===true,showInCommunications:raw.showInCommunications!==false,audienceTypes:Array.isArray(raw.audienceTypes)&&raw.audienceTypes.length?raw.audienceTypes:['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'],updatedAt:now,updatedByPersonId:competence.personId});
   beforeSnapshot=existing;afterSnapshot=candidate;targetId=id;section='channels';
   doc.channels=[...doc.channels.filter(c=>c.id!==id),candidate].sort((a,b)=>a.order-b.order||a.id.localeCompare(b.id));
  }else if(input.action==='CHANNEL_SET_ACTIVE'){
   C.exact(input,['action','expectedRevision','channelId','active',...(Object.hasOwn(input,'reason')?['reason']:[])]);
   N(typeof input.active==='boolean','COMMAND_PAYLOAD_INVALID');basis=R.text(input.reason||'',1000,0);
   const existing=doc.channels.find(c=>c.id===input.channelId);N(existing,'RESOURCE_NOT_FOUND');
   if(!competence.canManageBoardChannels&&(existing.purpose==='WHATSAPP_BOARD_GROUP'||['BOARD','RESTRICTED'].includes(existing.visibility)))N(false,'AUTHORIZATION_DENIED');
   N(existing.active!==input.active,'COMMAND_PAYLOAD_INVALID');
   const next={...existing,active:input.active,updatedAt:now,updatedByPersonId:competence.personId};
   beforeSnapshot=existing;afterSnapshot=next;targetId=existing.id;section='channels';
   doc.channels=doc.channels.map(c=>c.id===existing.id?next:c);
  }else if(input.action==='CHANNEL_REMOVE'){
   C.exact(input,['action','expectedRevision','channelId',...(Object.hasOwn(input,'reason')?['reason']:[])]);
   basis=R.text(input.reason||'',1000,0);
   const existing=doc.channels.find(c=>c.id===input.channelId);N(existing,'RESOURCE_NOT_FOUND');
   N(!existing.essential,'DOMAIN_STATE_INVALID');
   if(!competence.canManageBoardChannels&&(existing.purpose==='WHATSAPP_BOARD_GROUP'||['BOARD','RESTRICTED'].includes(existing.visibility)))N(false,'AUTHORIZATION_DENIED');
   beforeSnapshot=existing;afterSnapshot=null;targetId=existing.id;section='channels';
   doc.channels=doc.channels.filter(c=>c.id!==existing.id);
  }else if(input.action==='CHANNEL_REORDER'){
   C.exact(input,['action','expectedRevision','orderedIds']);
   N(Array.isArray(input.orderedIds)&&input.orderedIds.length===doc.channels.length&&new Set(input.orderedIds).size===doc.channels.length&&doc.channels.every(c=>input.orderedIds.includes(c.id)),'COMMAND_PAYLOAD_INVALID');
   beforeSnapshot=doc.channels.map(c=>c.id);afterSnapshot=input.orderedIds.slice();section='channels';
   const map=new Map(input.orderedIds.map((id,idx)=>[id,idx]));
   doc.channels=doc.channels.map(c=>({...c,order:map.get(c.id),updatedAt:now,updatedByPersonId:competence.personId})).sort((a,b)=>a.order-b.order||a.id.localeCompare(b.id));
  }else if(input.action==='AFFILIATION_UPDATE'){
   C.exact(input,['action','expectedRevision','affiliation',...(Object.hasOwn(input,'basis')?['basis']:[])]);
   const p=input.affiliation;C.exact(p,['university','universityAcronym','campus','institute','instituteAcronym','primaryCourseId','otherAffiliations','municipality','stateCode','address','meetingPlace','institutionalLinks','publicVisibility']);
   const structuralChanged=p.university!==doc.affiliation.university||p.universityAcronym!==doc.affiliation.universityAcronym||p.campus!==doc.affiliation.campus||p.institute!==doc.affiliation.institute||p.instituteAcronym!==doc.affiliation.instituteAcronym||(p.primaryCourseId||null)!==(doc.affiliation.primaryCourseId||null);
   basis=structuralChanged?R.text(input.basis||'',1000,10):R.text(input.basis||'',1000,0);
   if(p.primaryCourseId){
    const cDoc=get('memberCourseCatalog/'+p.primaryCourseId);
    N(cDoc&&cDoc.schemaVersion==='member-course-v1'&&cDoc.active===true,'RESOURCE_NOT_FOUND');
   }
   beforeSnapshot={...doc.affiliation};
   doc.affiliation={
    university:R.text(p.university,200,0),universityAcronym:R.text(p.universityAcronym,40,0),
    campus:R.text(p.campus,180,0),institute:R.text(p.institute,200,0),instituteAcronym:R.text(p.instituteAcronym,40,0),
    primaryCourseId:p.primaryCourseId||null,
    otherAffiliations:(p.otherAffiliations||[]).map((x,idx)=>({id:x.id||('AFF_'+(idx+1)),label:R.text(x.label,180,1),acronym:R.text(x.acronym||'',40,0),unitType:R.text(x.unitType||'',80,0),url:R.safeHttps(x.url||'',500,false),notes:R.text(x.notes||'',400,0)})),
    municipality:R.text(p.municipality||'',120,0),stateCode:p.stateCode?String(p.stateCode).trim().toUpperCase():'',
    address:R.text(p.address||'',400,0),meetingPlace:R.text(p.meetingPlace||'',240,0),
    institutionalLinks:(p.institutionalLinks||[]).map((l,idx)=>({id:l.id||('LNK_'+(idx+1)),label:R.text(l.label,120,1),url:R.safeHttps(l.url,500,true),unit:R.text(l.unit||'',120,0)})),
    publicVisibility:{showAddress:p.publicVisibility?.showAddress!==false,showUniversity:p.publicVisibility?.showUniversity!==false,showInstitute:p.publicVisibility?.showInstitute!==false,showPrimaryCourse:p.publicVisibility?.showPrimaryCourse!==false}
   };
   afterSnapshot={...doc.affiliation};section='affiliation';
  }

  doc.revision=doc.revision+1;doc.updatedAt=now;doc.updatedByPersonId=competence.personId;doc.lastOperationId=operationId;
  R.validate(doc);
  const baseHash=hash({identity:currentDoc||null});
  return {doc,identityChanged:true,section,targetId,basis,beforeSnapshot,afterSnapshot,beforeRevision:currentDoc?.revision||0,afterRevision:doc.revision,baseHash};
 }

 function preview(tx,options,input,operationId='0'.repeat(32)){
  const get=p=>tx.get(p).data(),now=options.clock(),maskKey=requiredMaskFor(input,get(R.PATH));
  const {c,auth,competence}=control(get,options.config,options.identity,now,true,maskKey,input);
  const p=prepareState(get,options,input,operationId,competence);
  return {action:input.action,section:p.section,targetId:p.targetId,beforeRevision:p.beforeRevision,afterRevision:p.afterRevision,beforeSnapshot:p.beforeSnapshot,afterSnapshot:p.afterSnapshot,basis:p.basis,roleKey:competence.roleKey,substitutionKind:competence.substitutionKind,warnings:[],documentHash:p.baseHash,epoch:c.epoch,controlRevision:c.revision,validUntil:Math.min(auth.validUntil,f4ServiceAvailability_().bound(c,now+60000)),publicUpdate:c.publicationEnabled===true&&p.identityChanged};
 }

 function digest(config,uid,r){return hash({projectId:config.projectId,ownerUid:uid,commandType:TYPE,...r});}

 function status(tx,options,key){
  C.exact(key,['operationId','digest']);N(C.op(key.operationId)&&hex(key.digest),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=options.clock();
  const r=get('institutionalRegistryReceipts/'+key.operationId),o=get('commandExecutorOwners/'+key.operationId);
  if(!r){control(get,options.config,options.identity,now,false,'editorialIdentity',{},true);N(!o,'RECONCILIATION_REQUIRED');return {state:'NOT_ADMITTED',operationId:key.operationId};}
  const mask=r.maskKey||'editorialIdentity';
  const {c}=control(get,options.config,options.identity,now,false,mask,{},true);
  N(r.ownerUid===options.identity.uid&&r.digest===key.digest&&r.projectId===options.config.projectId&&r.executor===c.executor&&o?.digest===r.digest&&o.ownerUid===r.ownerUid&&o.executor===r.executor&&o.commandType===TYPE&&o.epoch===r.epoch&&r.state==='COMPLETED','ACCESS_REVOKED');
  return r.result;
 }

 function execute(tx,options,r){
  C.exact(r,['operationId','input','documentHash','epoch','controlRevision','validUntil','digest']);
  N(C.op(r.operationId)&&hex(r.documentHash)&&hex(r.digest),'COMMAND_PAYLOAD_INVALID');
  const {digest:given,...semantic}=r;N(given===digest(options.config,options.identity.uid,semantic),'OPERATION_CONFLICT');
  const get=p=>tx.get(p).data(),now=options.clock();
  if(get('institutionalRegistryReceipts/'+r.operationId))return status(tx,options,{operationId:r.operationId,digest:r.digest});
  const maskKey=requiredMaskFor(r.input,get(R.PATH));
  const {c,auth,competence}=control(get,options.config,options.identity,now,true,maskKey,r.input);
  const p=prepareState(get,options,r.input,r.operationId,competence);
  N(r.epoch===c.epoch&&r.controlRevision===c.revision&&p.baseHash===r.documentHash,'REVISION_CONFLICT');
  N(Number.isSafeInteger(r.validUntil)&&now<r.validUntil&&r.validUntil<=now+60000,'ACCESS_REVOKED');
  for(const prefix of ['commandExecutorOwners','commandRequests','commandReceipts','commandLedger','institutionalIdentityAudit'])N(!get(prefix+'/'+r.operationId),'OPERATION_CONFLICT');
  const bucket='institutionalRegistryRate/'+C.hash(options.identity.uid).slice(0,32),oldRate=get(bucket),start=Math.floor(now/3600000)*3600000,count=oldRate?.windowStart===start?oldRate.count:0;
  N(Number.isInteger(count)&&count>=0&&count<c.rateLimit.maxAdmissions,'PILOT_LIMIT_REACHED');

  const sourceWrites=[{path:R.PATH,kind:'set',data:p.doc}];
  const hist=get(R.HISTORY_PATH)||{schemaVersion:'institutional-identity-history-v1',revision:0,events:[]};
  const event={operationId:r.operationId,action:r.input.action,section:p.section,targetId:p.targetId,actorPersonId:competence.personId,actorUid:options.identity.uid,roleKey:competence.roleKey,substitutionKind:competence.substitutionKind,at:now,basis:p.basis,before:p.beforeSnapshot,after:p.afterSnapshot,revisionBefore:p.beforeRevision,revisionAfter:p.afterRevision};
  sourceWrites.push({path:R.HISTORY_PATH,kind:'set',data:{schemaVersion:'institutional-identity-history-v1',revision:(hist.revision||0)+1,events:[...(hist.events||[]).slice(-199),event]}});

  const projectionWrites=[];
  let publicUpdate=false;
  const resolveWithOverlay=path=>{const found=sourceWrites.findLast(w=>w.path===path);return found?found.data:get(path);};
  if(c.publicationEnabled===true){
   projectionWrites.push({path:R.PUBLIC_PATH,kind:'set',data:R.projectPublic(resolveWithOverlay,p.doc,now)});
   publicUpdate=true;
  }
  const existingMailBrand=get('memberOperationalConfig/mailBrand');
  if(existingMailBrand){
   const nextBrand=R.mailBrandValues(resolveWithOverlay);
   projectionWrites.push({path:'memberOperationalConfig/mailBrand',kind:'set',data:{...existingMailBrand,revision:(existingMailBrand.revision||0)+1,values:nextBrand.values}});
  }
  const membersFence=get('portalReaderResourceFences/members_operations');
  if(membersFence){
   projectionWrites.push({path:'portalReaderResourceFences/members_operations',kind:'set',data:{...membersFence,revision:(membersFence.revision||0)+1,updatedAt:now}});
  }

  const stamp=F.Timestamp.fromMillis(now);
  const result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,section:p.section,targetId:p.targetId,revision:p.afterRevision,publicUpdate};
  const receipt={schemaVersion:'institutional-registry-receipt-v1',projectId:options.config.projectId,operationId:r.operationId,ownerUid:options.identity.uid,actorPersonId:competence.personId,commandType:TYPE,maskKey,executor:c.executor,epoch:c.epoch,digest:r.digest,result,state:'COMPLETED',at:stamp};
  const technicalWrites=[
   {path:bucket,kind:'set',data:{windowStart:start,count:count+1}},
   {path:'commandExecutorOwners/'+r.operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'INSTITUTIONAL_REGISTRY_MANAGE',operationId:r.operationId,commandType:TYPE,activityId:R.PATH,ownerUid:options.identity.uid,digest:r.digest,executor:c.executor,epoch:c.epoch,createdAt:stamp}},
   {path:'institutionalRegistryReceipts/'+r.operationId,kind:'set',data:receipt},
   {path:'institutionalIdentityAudit/'+r.operationId,kind:'set',data:{...receipt,...event,policyRefs:auth.policies.map(x=>({id:x.id,revision:x.revision}))}}
  ];
  const plan={kind:'INSTITUTIONAL_REGISTRY',aggregateId:'current',sourceWrites,headWrites:[],claimWrites:[],projectionWrites,technicalWrites,deletes:[]};
  return P.applyMutationPlan(tx,P.finalize(tx,plan,result,now,Math.min(auth.validUntil,r.validUntil)),options.clock());
 }

 function readView(get,queryFn,options,now){
  const reg=get('memberOperationalConfig/registration')||{courseIds:[]};
  const rawDoc=get(R.PATH);
  const doc=rawDoc?JSON.parse(JSON.stringify(rawDoc)):R.empty();
  const perms=permissionsSummary(get,options.config,options.identity,now);
  const canSeeRestricted=(channel)=>perms.canManageBoardChannels||(channel.visibility!=='BOARD'&&channel.visibility!=='RESTRICTED'&&channel.purpose!=='WHATSAPP_BOARD_GROUP');
  const sanitizedChannels=doc.channels.map(ch=>{
   if(ch.visibility==='RESTRICTED'||!canSeeRestricted(ch)){
    return {...ch,value:null,redacted:true};
   }
   return {...ch,redacted:false};
  });
  const allCourses=Rga.collectCourses(get,queryFn,reg);
  const courses=allCourses.map(c=>({
   id:c.id,revision:c.revision||1,name:c.name,shortName:c.shortName||'',institution:c.institution||'',campus:c.campus||'',academicUnit:c.academicUnit||'',level:c.level||'GRADUACAO',
   patterns:Rga.derivePatternsFromCourse(c).map(p=>({...p,analysis:(()=>{try{return Rga.analyzeMask(p.mask,p.institution,p.campus);}catch(e){return {valid:false,errorCode:e.code||'MASK_INVALID',mask:p.mask,length:p.mask?.length||0,tokens:[]};}})()})),
   rgaCodes:Array.isArray(c.rgaCodes)?c.rgaCodes.map(Rga.normalizeRgaCodeEntry):[],active:c.active===true,eligibleForIngress:Rga.isEligibleForIngress(c,reg),definedEligible:c.eligibleForIngress!==false,isPrimaryAffiliation:c.isPrimaryAffiliation===true,
   supportsDocumentaryIdentification:c.supportsDocumentaryIdentification===true,applicableFrom:c.applicableFrom||null,applicableTo:c.applicableTo||null,normativeBasis:c.normativeBasis||'',notes:c.notes||'',updatedAt:c.updatedAt||null,
   history:Array.isArray(c.history)?c.history.slice(-15).reverse():[]
  }));
  const overlapWarnings=[];
  for(const c of allCourses.filter(x=>x.active!==false)){
   try{overlapWarnings.push(...Rga.validateCatalogPatterns(allCourses,c.id,Rga.derivePatternsFromCourse(c)));}catch{}
  }
  const hist=get(R.HISTORY_PATH);
  const regControl=get(CONTROL);
  const sanitizeSnapshotChannel=ch=>{
   if(!ch||typeof ch!=='object'||Array.isArray(ch))return ch;
   if(ch.visibility==='RESTRICTED'||!canSeeRestricted(ch))return {...ch,value:null,redacted:true};
   return ch;
  };
  const sanitizedHistory=(Array.isArray(hist?.events)?hist.events.slice(-40).reverse():[]).map(ev=>{
   if(!ev||typeof ev!=='object')return ev;
   const {actorUid:_omittedUid,...rest}=ev;
   if(rest.section!=='channels')return rest;
   const hiddenBefore=rest.before&&typeof rest.before==='object'&&!Array.isArray(rest.before)&&(rest.before.visibility==='RESTRICTED'||!canSeeRestricted(rest.before));
   const hiddenAfter=rest.after&&typeof rest.after==='object'&&!Array.isArray(rest.after)&&(rest.after.visibility==='RESTRICTED'||!canSeeRestricted(rest.after));
   return {
    ...rest,
    before:sanitizeSnapshotChannel(rest.before),
    after:sanitizeSnapshotChannel(rest.after),
    ...(hiddenBefore||hiddenAfter?{redacted:true}:{})
   };
  });
  const derivedPrimaryCourseId=courses.find(c=>c.isPrimaryAffiliation)?.id||doc.affiliation.primaryCourseId||null;
  const affiliationOut={...doc.affiliation,primaryCourseId:derivedPrimaryCourseId};
  return {
   schemaVersion:'institutional-registry-view-v1',configured:!!rawDoc,registryEnabled:regControl?.enabled===true&&f4ServiceAvailability_().live(regControl,now),publicationEnabled:regControl?.publicationEnabled===true,
   revision:doc.revision,policyRevision:reg.revision||0,identity:doc.identity,affiliation:affiliationOut,channels:sanitizedChannels,customFields:doc.customFields,
   courses,primaryCourseId:derivedPrimaryCourseId,
   documentaryInstitutions:Array.isArray(reg.documentaryInstitutions)?reg.documentaryInstitutions:[],
   maskSyntaxHelp:{'#':'Qualquer algarismo (0 a 9)','@':'Qualquer letra (A a Z)','*':'Qualquer caractere alfanumérico (A a Z ou 0 a 9)','0-9 / A-Z':'Valores literais obrigatórios (0 não é curinga)'},
   warnings:overlapWarnings,
   history:sanitizedHistory,
   editingPermissions:perms
  };
 }

 return {CONTROL,TYPE,CAP,ACTIONS,requiredMaskFor,resolveCompetence,control,permissionsSummary,preview,digest,status,execute,readView};
}
