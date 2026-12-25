// Institutional Document Catalog V2 (policies, guidance, and reference documents)
// layered cleanly onto the existing normative custody, audit, and public projection engine.
// Preserves all sealed normative rules, never auto-enables blocking acceptances in Etapa 3A-3B,
// and never writes outside Core canonical transactions.

function f4InstitutionalDocumentCatalog_(){
 const C=f4Core_(),F=f4Firestore_(),N=f4MemberAuthzContracts_().need;
 const clone=v=>F.decode(F.encode(v)),hash=v=>C.hash(F.encode(v));
 const text=(v,min,max)=>typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);

 const CATEGORIES=['NORMATIVE','POLICY','GUIDANCE','REFERENCE'];
 const NON_NORMATIVE_CATEGORIES=['POLICY','GUIDANCE','REFERENCE'];
 const SUBTYPES_BY_CATEGORY={
  NORMATIVE:['REGIMENTO','NORMA_COMPLEMENTAR','OUTRO'],
  POLICY:['TERMOS_DE_USO','POLITICA_PRIVACIDADE','POLITICA_GESTAO_DADOS','POLITICA_SEGURANCA_INFORMACAO','POLITICA_RETENCAO_DESCARTE','POLITICA_COOKIES','POLITICA_CONSOLIDADA'],
  GUIDANCE:['MANUAL','GUIA','ORIENTACAO','TUTORIAL','CARTILHA','DECLARACAO_INFORMATIVA','GUIA_EIXOS_REF'],
  REFERENCE:['DOCUMENTO_CONSTITUTIVO','REFERENCIA_ACADEMICA','REFERENCIA_INSTITUCIONAL','MODELO','DOCUMENTO_HISTORICO']
 };
 const CANONICAL_FORMATS=['OFFICIAL_PDF','STRUCTURED_TEXT','HYBRID'];
 const CHANGE_NATURES=['MATERIAL','EDITORIAL'];
 const MANIFESTATION_MODES=['NONE','ACCEPTANCE','ACKNOWLEDGMENT','SPECIFIC_CONSENT'];
 const TARGET_AUDIENCES=['PUBLIC_VISITOR','CANDIDATE','ACTIVE_MEMBER','EGRESSO','BOARD','COLLABORATOR','ALL_AUTHENTICATED'];
 const ACCESS_LEVELS=['PUBLIC','MEMBERS_ONLY','BOARD_ONLY'];
 const DOC_ACTIONS=['DOC_REGISTER','DOC_DRAFT_SAVE','DOC_DRAFT_DISCARD','DOC_PUBLISH','DOC_ARCHIVE_OR_REVOKE'];
 const RESERVED_SLUGS=new Set(['inicio','home','about','sobre','historia','normas','documentos','contato','eixos-tematicos','equipe','parceiros','processo-seletivo','login','ingresso','avaliacao-egresso','meu-perfil','minha-situacao','atividades']);

 function instrumentCategory(inst){
  return CATEGORIES.includes(inst?.documentCategory)?inst.documentCategory:'NORMATIVE';
 }

 function hasUnsafeMarkup(s){
  if(typeof s!=='string')return true;
  return /<\s*script\b|javascript\s*:|vbscript\s*:|data\s*:text\/html|<\s*iframe\b|\bon[a-z]+\s*=/i.test(s);
 }

 function safeHref(url){
  if(typeof url!=='string'||url!==url.trim()||!url.length)return false;
  if(/^#\/[a-z0-9][a-z0-9/_-]{0,120}$/.test(url))return true;
  return /^https:\/\/[A-Za-z0-9.-]+(?::443)?\/[^\s"'<>]{0,1800}$/.test(url)&&
   !/^https:\/\/(?:localhost|127\.|169\.254\.|10\.|192\.168\.)/i.test(url)&&
   !hasUnsafeMarkup(url);
 }

 function validateSlug(slug){
  if(slug===null||slug===undefined||slug==='')return null;
  N(typeof slug==='string'&&/^[a-z0-9][a-z0-9-]{1,62}[a-z0-9]$/.test(slug)&&!RESERVED_SLUGS.has(slug),'COMMAND_PAYLOAD_INVALID');
  return slug;
 }

 function assertUniqueSlug(get,idx,slug,selfId){
  if(!slug)return;
  for(const id of idx?.instrumentIds||[]){
   if(id===selfId)continue;
   const other=get('institutionalNormInstruments/'+id);
   if(other&&other.lifecycleState!=='REVOKED'&&other.publicSlug===slug)N(false,'OPERATION_CONFLICT');
  }
 }

 function validateStructuredContent(sc){
  if(sc===null||sc===undefined)return null;
  N(sc&&typeof sc==='object'&&!Array.isArray(sc),'COMMAND_PAYLOAD_INVALID');
  const allowed=['schemaVersion','format','sections',...(Object.hasOwn(sc,'preamble')?['preamble']:[])];
  C.exact(sc,allowed);
  N(sc.schemaVersion==='institutional-doc-content-v1'&&sc.format==='SECTIONS_V1','COMMAND_PAYLOAD_INVALID');
  const preamble=Object.hasOwn(sc,'preamble')&&sc.preamble!==null?(N(typeof sc.preamble==='string','COMMAND_PAYLOAD_INVALID'),sc.preamble.trim()):'';
  if(preamble)N(text(preamble,1,2000)&&!hasUnsafeMarkup(preamble),'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(sc.sections)&&sc.sections.length>=1&&sc.sections.length<=40,'COMMAND_PAYLOAD_INVALID');
  const seenIds=new Set();
  const sections=sc.sections.map(sec=>{
   N(sec&&typeof sec==='object'&&!Array.isArray(sec),'COMMAND_PAYLOAD_INVALID');
   const keys=['id','heading','body',...(Object.hasOwn(sec,'items')?['items']:[]),...(Object.hasOwn(sec,'links')?['links']:[])];
   C.exact(sec,keys);
   N(C.id(sec.id)&&!seenIds.has(sec.id),'COMMAND_PAYLOAD_INVALID');
   seenIds.add(sec.id);
   N(text(sec.heading,1,160)&&!hasUnsafeMarkup(sec.heading),'COMMAND_PAYLOAD_INVALID');
   N(typeof sec.body==='string'&&sec.body===sec.body.trim()&&sec.body.length<=8000&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(sec.body)&&!hasUnsafeMarkup(sec.body),'COMMAND_PAYLOAD_INVALID');
   const items=Array.isArray(sec.items)?sec.items:[];
   N(items.length<=40,'COMMAND_PAYLOAD_INVALID');
   const cleanItems=items.map(item=>{
    N(text(item,1,500)&&!hasUnsafeMarkup(item),'COMMAND_PAYLOAD_INVALID');
    return item;
   });
   const links=Array.isArray(sec.links)?sec.links:[];
   N(links.length<=15,'COMMAND_PAYLOAD_INVALID');
   const cleanLinks=links.map(lk=>{
    N(lk&&typeof lk==='object'&&!Array.isArray(lk),'COMMAND_PAYLOAD_INVALID');
    C.exact(lk,['label','href']);
    N(text(lk.label,1,120)&&!hasUnsafeMarkup(lk.label)&&safeHref(lk.href),'COMMAND_PAYLOAD_INVALID');
    return {label:lk.label,href:lk.href};
   });
   N(sec.body.length>0||cleanItems.length>0,'COMMAND_PAYLOAD_INVALID');
   return {id:sec.id,heading:sec.heading,body:sec.body,...(cleanItems.length?{items:cleanItems}:{}),...(cleanLinks.length?{links:cleanLinks}:{})};
  });
  const normalized={schemaVersion:'institutional-doc-content-v1',format:'SECTIONS_V1',...(preamble?{preamble}:{}),sections};
  return {normalized,contentSha256:hash(normalized)};
 }

 function validateManifestationConfig(cfg,opts){
  const context=opts&&typeof opts==='object'?opts:{};
  if(cfg===null||cfg===undefined){
   return {mode:'NONE',targetAudiences:[],blockingEnforced:false,note:''};
  }
  N(cfg&&typeof cfg==='object'&&!Array.isArray(cfg),'COMMAND_PAYLOAD_INVALID');
  const optKeys=['note','purposeId','purposeSummary'].filter(k=>Object.hasOwn(cfg,k));
  C.exact(cfg,['mode','targetAudiences','blockingEnforced',...optKeys]);
  N(MANIFESTATION_MODES.includes(cfg.mode)&&typeof cfg.blockingEnforced==='boolean','COMMAND_PAYLOAD_INVALID');
  const allowBlocking=cfg.blockingEnforced===true&&context.documentCategory==='POLICY'&&context.documentSubtype==='TERMOS_DE_USO'&&cfg.mode==='ACCEPTANCE';
  N(!cfg.blockingEnforced||allowBlocking,'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(cfg.targetAudiences)&&new Set(cfg.targetAudiences).size===cfg.targetAudiences.length&&cfg.targetAudiences.every(a=>TARGET_AUDIENCES.includes(a)),'COMMAND_PAYLOAD_INVALID');
  if(cfg.mode==='NONE')N(cfg.targetAudiences.length===0,'COMMAND_PAYLOAD_INVALID');
  else N(cfg.targetAudiences.length>=1,'COMMAND_PAYLOAD_INVALID');
  const note=Object.hasOwn(cfg,'note')&&cfg.note!==null?(N(typeof cfg.note==='string','COMMAND_PAYLOAD_INVALID'),cfg.note.trim()):'';
  if(note)N(text(note,1,400)&&!hasUnsafeMarkup(note),'COMMAND_PAYLOAD_INVALID');
  const rawPurposeId=Object.hasOwn(cfg,'purposeId')&&cfg.purposeId!==null&&cfg.purposeId!==''?cfg.purposeId:null;
  const rawPurposeSummary=Object.hasOwn(cfg,'purposeSummary')&&cfg.purposeSummary!==null?(N(typeof cfg.purposeSummary==='string','COMMAND_PAYLOAD_INVALID'),cfg.purposeSummary.trim()):'';
  if(cfg.mode==='SPECIFIC_CONSENT'){
   N(rawPurposeId&&C.id(rawPurposeId)&&text(rawPurposeSummary,5,240)&&!hasUnsafeMarkup(rawPurposeSummary),'COMMAND_PAYLOAD_INVALID');
  }else{
   N(rawPurposeId===null&&rawPurposeSummary==='','COMMAND_PAYLOAD_INVALID');
  }
  return {
   mode:cfg.mode,
   targetAudiences:[...cfg.targetAudiences],
   blockingEnforced:cfg.blockingEnforced===true,
   note,
   ...(rawPurposeId?{purposeId:rawPurposeId,purposeSummary:rawPurposeSummary}:{})
  };
 }

 function nextVersionNumber(prevSemver,changeNature){
  N(CHANGE_NATURES.includes(changeNature),'COMMAND_PAYLOAD_INVALID');
  if(!prevSemver){
   N(changeNature==='MATERIAL','COMMAND_PAYLOAD_INVALID');
   return '1.0';
  }
  const m=/^(\d+)\.(\d+)$/.exec(String(prevSemver));
  N(m,'SCHEMA_INVALID');
  const major=Number(m[1]),minor=Number(m[2]);
  if(changeNature==='MATERIAL')return (major+1)+'.0';
  N(major>=1,'COMMAND_PAYLOAD_INVALID');
  return major+'.'+(minor+1);
 }

 function versionBindingKey(meta){
  return hash({
   kind:'DOC_VERSION_BINDING_V1',
   instrumentId:meta.instrumentId,
   versionId:meta.versionId,
   versionLabel:meta.versionLabel,
   versionNumber:meta.versionNumber||null,
   contentSha256:meta.contentSha256||null,
   officialPdfSha256:meta.officialPdfSha256||null
  });
 }

 function validateExternalAuthorityRef(ref,subtype){
  if(ref===null||ref===undefined)return null;
  N(subtype==='GUIA_EIXOS_REF'&&ref&&typeof ref==='object'&&!Array.isArray(ref),'COMMAND_PAYLOAD_INVALID');
  C.exact(ref,['kind','route']);
  N(ref.kind==='THEMATIC_AXES'&&ref.route==='eixos-tematicos','COMMAND_PAYLOAD_INVALID');
  return {kind:ref.kind,route:ref.route};
 }

 function validateApprovalReference(ref){
  if(ref===null||ref===undefined||ref==='')return null;
  N(text(ref,3,240)&&!hasUnsafeMarkup(ref),'COMMAND_PAYLOAD_INVALID');
  return ref;
 }

 function validateOfficialVersionNumber(v){
  if(v===null||v===undefined||v==='')return null;
  N(typeof v==='string'&&/^[1-9]\d{0,2}\.\d{1,2}$/.test(v),'COMMAND_PAYLOAD_INVALID');
  return v;
 }

 function validateOptionalCivilDate(v,Cal){
  if(v===null||v===undefined||v==='')return null;
  N(typeof v==='string'&&Cal.validDate(v),'DOCUMENTARY_DATE_INVALID');
  return v;
 }

 function prepareDocAction(get,o,input,deps){
  const {c,auth,competence,idx,Cal,now,validatePdfUpload,validatePublicUrl,assertUrlCorrespondence,effectiveVersion,versionDocId,versionAccessLevel}=deps;
  N(DOC_ACTIONS.includes(input.action),'COMMAND_TYPE_INVALID');

  if(input.action==='DOC_REGISTER'){
   const opt=['shortName','publicSlug','parentDocumentId','annexLabel','externalAuthorityRef','manifestationConfig','initialDraft'];
   C.exact(input,['action','boardId','instrumentId','documentCategory','documentSubtype','code','title','description','accessLevel','publicOrder','canonicalFormat',...opt.filter(k=>Object.hasOwn(input,k))]);
   N(C.id(input.instrumentId)&&NON_NORMATIVE_CATEGORIES.includes(input.documentCategory),'COMMAND_PAYLOAD_INVALID');
   N(SUBTYPES_BY_CATEGORY[input.documentCategory].includes(input.documentSubtype),'COMMAND_PAYLOAD_INVALID');
   N(text(input.code,2,40)&&text(input.title,5,240)&&!hasUnsafeMarkup(input.title)&&text(input.description,5,1000)&&!hasUnsafeMarkup(input.description)&&ACCESS_LEVELS.includes(input.accessLevel)&&Number.isInteger(input.publicOrder)&&input.publicOrder>=0&&input.publicOrder<=999&&CANONICAL_FORMATS.includes(input.canonicalFormat),'COMMAND_PAYLOAD_INVALID');
   N(!get('institutionalNormInstruments/'+input.instrumentId),'OPERATION_CONFLICT');
   const shortName=Object.hasOwn(input,'shortName')&&input.shortName!==null&&input.shortName!==''?input.shortName:null;
   if(shortName!==null)N(text(shortName,2,120)&&!hasUnsafeMarkup(shortName),'COMMAND_PAYLOAD_INVALID');
   const publicSlug=validateSlug(input.publicSlug);
   assertUniqueSlug(get,idx,publicSlug,null);
   const parentDocumentId=Object.hasOwn(input,'parentDocumentId')&&input.parentDocumentId!==null&&input.parentDocumentId!==''?input.parentDocumentId:null;
   if(parentDocumentId!==null){
    N(C.id(parentDocumentId)&&parentDocumentId!==input.instrumentId,'COMMAND_PAYLOAD_INVALID');
    const parent=get('institutionalNormInstruments/'+parentDocumentId);
    N(parent&&parent.schemaVersion==='institutional-norm-instrument-v1','RESOURCE_NOT_FOUND');
   }
   const annexLabel=Object.hasOwn(input,'annexLabel')&&input.annexLabel!==null&&input.annexLabel!==''?input.annexLabel:null;
   if(annexLabel!==null)N(text(annexLabel,1,80)&&!hasUnsafeMarkup(annexLabel),'COMMAND_PAYLOAD_INVALID');
   const externalAuthorityRef=validateExternalAuthorityRef(input.externalAuthorityRef,input.documentSubtype);
   const manifestationConfig=validateManifestationConfig(input.manifestationConfig,{documentCategory:input.documentCategory,documentSubtype:input.documentSubtype});

   let draftSummary='',draftStructured=null,draftPublicUrl='',draftEffectiveFrom=Cal.civilDate(now),draftApprovalRef=null,draftApprovedOn=null,draftOfficialUpload=null,draftChangeNature='MATERIAL',draftOfficialVersionNumber=null;
   if(input.initialDraft&&typeof input.initialDraft==='object'&&!Array.isArray(input.initialDraft)){
    const d=input.initialDraft;
    const dOpt=['summary','structuredContent','publicUrl','effectiveFrom','approvalReference','approvedOn','officialPdf','changeNature','officialVersionNumber'];
    C.exact(d,dOpt.filter(k=>Object.hasOwn(d,k)));
    if(Object.hasOwn(d,'summary')&&d.summary!==null&&d.summary!==''){N(text(d.summary,5,2000)&&!hasUnsafeMarkup(d.summary),'COMMAND_PAYLOAD_INVALID');draftSummary=d.summary;}
    if(Object.hasOwn(d,'structuredContent')&&d.structuredContent!==null)draftStructured=validateStructuredContent(d.structuredContent);
    if(Object.hasOwn(d,'publicUrl'))draftPublicUrl=validatePublicUrl(d.publicUrl);
    if(Object.hasOwn(d,'effectiveFrom')&&d.effectiveFrom!==null&&d.effectiveFrom!==''){N(Cal.validDate(d.effectiveFrom),'DOCUMENTARY_DATE_INVALID');draftEffectiveFrom=d.effectiveFrom;}
    if(Object.hasOwn(d,'approvalReference'))draftApprovalRef=validateApprovalReference(d.approvalReference);
    if(Object.hasOwn(d,'approvedOn'))draftApprovedOn=validateOptionalCivilDate(d.approvedOn,Cal);
    if(Object.hasOwn(d,'officialVersionNumber'))draftOfficialVersionNumber=validateOfficialVersionNumber(d.officialVersionNumber);
    if(Object.hasOwn(d,'changeNature')&&d.changeNature!==null){N(d.changeNature==='MATERIAL','COMMAND_PAYLOAD_INVALID');draftChangeNature=d.changeNature;}
    if(Object.hasOwn(d,'officialPdf')&&d.officialPdf!==null){
     N(c.documentFilesEnabled===true,'PILOT_DISABLED');
     draftOfficialUpload=validatePdfUpload(d.officialPdf,'Arquivo PDF em rascunho documental');
    }
   }

   return {
    c,auth,competence,idx,shortName,publicSlug,parentDocumentId,annexLabel,externalAuthorityRef,manifestationConfig,
    draft:{
     summary:draftSummary,structuredContent:draftStructured?.normalized||null,contentSha256:draftStructured?.contentSha256||null,
     publicUrl:draftPublicUrl,effectiveFrom:draftEffectiveFrom,approvalReference:draftApprovalRef,approvedOn:draftApprovedOn,changeNature:draftChangeNature,
     officialVersionNumber:draftOfficialVersionNumber,officialUpload:draftOfficialUpload
    },
    uploads:{official:draftOfficialUpload,minutes:null},
    beforeValue:'Novo documento institucional ('+input.instrumentId+')',
    value:input.title+' · '+input.documentCategory+'/'+input.documentSubtype+' · Rascunho inicial (não publicado)',
    documentHash:hash({idxRevision:idx.revision,action:input.action,instrumentId:input.instrumentId,documentCategory:input.documentCategory,documentSubtype:input.documentSubtype,code:input.code,title:input.title,publicSlug,canonicalFormat:input.canonicalFormat,manifestationConfig,draftSummary,officialVersionNumber:draftOfficialVersionNumber,approvedOn:draftApprovedOn,contentSha256:draftStructured?.contentSha256||null,officialSha256:draftOfficialUpload?.upload?.sha256||null})
   };
  }

  N(C.id(input.instrumentId)&&C.rev(input.expectedInstrumentRevision),'COMMAND_PAYLOAD_INVALID');
  const instrument=get('institutionalNormInstruments/'+input.instrumentId);
  N(instrument&&instrument.schemaVersion==='institutional-norm-instrument-v1','RESOURCE_NOT_FOUND');
  N(NON_NORMATIVE_CATEGORIES.includes(instrumentCategory(instrument)),'PROCEDURE_STATE_INVALID');
  N(instrument.revision===input.expectedInstrumentRevision,'REVISION_CONFLICT');

  if(input.action==='DOC_DRAFT_SAVE'){
   N(['DRAFT','ACTIVE'].includes(instrument.lifecycleState),'PROCEDURE_STATE_INVALID');
   const opt=['title','shortName','description','accessLevel','publicOrder','publicSlug','parentDocumentId','annexLabel','canonicalFormat','changeNature','officialVersionNumber','summary','effectiveFrom','approvalReference','approvedOn','publicUrl','structuredContent','officialPdf','clearDraftPdf','manifestationConfig'];
   C.exact(input,['action','boardId','instrumentId','expectedInstrumentRevision',...opt.filter(k=>Object.hasOwn(input,k))]);
   const curDraft=instrument.activeDraft||{};
   const nextTitle=Object.hasOwn(input,'title')?input.title:(curDraft.title||instrument.title);
   N(text(nextTitle,5,240)&&!hasUnsafeMarkup(nextTitle),'COMMAND_PAYLOAD_INVALID');
   const nextDesc=Object.hasOwn(input,'description')?input.description:(curDraft.description||instrument.description);
   N(text(nextDesc,5,1000)&&!hasUnsafeMarkup(nextDesc),'COMMAND_PAYLOAD_INVALID');
   const nextShortName=Object.hasOwn(input,'shortName')?(input.shortName===null||input.shortName===''?null:input.shortName):(curDraft.shortName!==undefined?curDraft.shortName:(instrument.shortName||null));
   if(nextShortName!==null)N(text(nextShortName,2,120)&&!hasUnsafeMarkup(nextShortName),'COMMAND_PAYLOAD_INVALID');
   const nextAccess=Object.hasOwn(input,'accessLevel')?input.accessLevel:(curDraft.accessLevel||instrument.publicAccess);
   N(ACCESS_LEVELS.includes(nextAccess),'COMMAND_PAYLOAD_INVALID');
   const nextOrder=Object.hasOwn(input,'publicOrder')?input.publicOrder:(Number.isInteger(curDraft.publicOrder)?curDraft.publicOrder:(instrument.publicOrder??100));
   N(Number.isInteger(nextOrder)&&nextOrder>=0&&nextOrder<=999,'COMMAND_PAYLOAD_INVALID');
   const nextSlug=Object.hasOwn(input,'publicSlug')?validateSlug(input.publicSlug):(curDraft.publicSlug!==undefined?curDraft.publicSlug:(instrument.publicSlug||null));
   assertUniqueSlug(get,idx,nextSlug,instrument.id);
   const nextParent=Object.hasOwn(input,'parentDocumentId')?(input.parentDocumentId===null||input.parentDocumentId===''?null:input.parentDocumentId):(curDraft.parentDocumentId!==undefined?curDraft.parentDocumentId:(instrument.parentDocumentId||null));
   if(nextParent!==null){N(C.id(nextParent)&&nextParent!==instrument.id,'COMMAND_PAYLOAD_INVALID');N(get('institutionalNormInstruments/'+nextParent),'RESOURCE_NOT_FOUND');}
   const nextAnnex=Object.hasOwn(input,'annexLabel')?(input.annexLabel===null||input.annexLabel===''?null:input.annexLabel):(curDraft.annexLabel!==undefined?curDraft.annexLabel:(instrument.annexLabel||null));
   if(nextAnnex!==null)N(text(nextAnnex,1,80)&&!hasUnsafeMarkup(nextAnnex),'COMMAND_PAYLOAD_INVALID');
   const nextFormat=Object.hasOwn(input,'canonicalFormat')?input.canonicalFormat:(curDraft.canonicalFormat||instrument.canonicalFormat||'STRUCTURED_TEXT');
   N(CANONICAL_FORMATS.includes(nextFormat),'COMMAND_PAYLOAD_INVALID');
   const nextChangeNature=Object.hasOwn(input,'changeNature')?input.changeNature:(curDraft.changeNature||(instrument.currentVersionId?'EDITORIAL':'MATERIAL'));
   N(CHANGE_NATURES.includes(nextChangeNature),'COMMAND_PAYLOAD_INVALID');
   if(!instrument.versionIds?.length)N(nextChangeNature==='MATERIAL','COMMAND_PAYLOAD_INVALID');
   const nextSummary=Object.hasOwn(input,'summary')?(input.summary===null||input.summary===''?'':(N(typeof input.summary==='string','COMMAND_PAYLOAD_INVALID'),input.summary.trim())):(curDraft.summary||'');
   if(nextSummary)N(text(nextSummary,5,2000)&&!hasUnsafeMarkup(nextSummary),'COMMAND_PAYLOAD_INVALID');
   const nextEff=Object.hasOwn(input,'effectiveFrom')&&input.effectiveFrom!==null&&input.effectiveFrom!==''?input.effectiveFrom:(curDraft.effectiveFrom||Cal.civilDate(now));
   N(Cal.validDate(nextEff),'DOCUMENTARY_DATE_INVALID');
   const nextApprovalRef=Object.hasOwn(input,'approvalReference')?validateApprovalReference(input.approvalReference):(curDraft.approvalReference||null);
   const nextApprovedOn=Object.hasOwn(input,'approvedOn')?validateOptionalCivilDate(input.approvedOn,Cal):(curDraft.approvedOn||null);
   const nextOfficialVersionNumber=Object.hasOwn(input,'officialVersionNumber')?validateOfficialVersionNumber(input.officialVersionNumber):(curDraft.officialVersionNumber||null);
   const nextPublicUrl=Object.hasOwn(input,'publicUrl')?validatePublicUrl(input.publicUrl):(curDraft.publicUrl||'');
   const scResult=Object.hasOwn(input,'structuredContent')?validateStructuredContent(input.structuredContent):(curDraft.structuredContent?{normalized:curDraft.structuredContent,contentSha256:curDraft.contentSha256||hash(curDraft.structuredContent)}:null);
   const nextManifestCfg=Object.hasOwn(input,'manifestationConfig')?validateManifestationConfig(input.manifestationConfig,{documentCategory:instrumentCategory(instrument),documentSubtype:instrument.documentSubtype||instrument.kind}):(curDraft.manifestationConfig||instrument.manifestationConfig||validateManifestationConfig(null));
   let officialUpload=null;
   if(Object.hasOwn(input,'officialPdf')&&input.officialPdf!==null){
    N(c.documentFilesEnabled===true,'PILOT_DISABLED');
    officialUpload=validatePdfUpload(input.officialPdf,'Arquivo PDF em rascunho documental');
   }
   const keepPdf=input.clearDraftPdf===true?null:(officialUpload?null:(curDraft.officialFile||null));

   return {
    c,auth,competence,idx,instrument,uploads:{official:officialUpload,minutes:null},
    draftPayload:{
     title:nextTitle,shortName:nextShortName,description:nextDesc,accessLevel:nextAccess,publicOrder:nextOrder,
     publicSlug:nextSlug,parentDocumentId:nextParent,annexLabel:nextAnnex,canonicalFormat:nextFormat,
     changeNature:nextChangeNature,officialVersionNumber:nextOfficialVersionNumber,summary:nextSummary,effectiveFrom:nextEff,approvalReference:nextApprovalRef,approvedOn:nextApprovedOn,
     publicUrl:nextPublicUrl,structuredContent:scResult?.normalized||null,contentSha256:scResult?.contentSha256||null,
     keptOfficialFile:keepPdf,manifestationConfig:nextManifestCfg
    },
    beforeValue:instrument.title+' · '+(instrument.activeDraft?'Rascunho rev. '+instrument.activeDraft.draftRevision:'Sem rascunho ativo'),
    value:nextTitle+' · Rascunho salvo (versão vigente preservada intacta)',
    documentHash:hash({instrumentHash:hash(instrument),action:input.action,nextTitle,nextShortName,nextDesc,nextAccess,nextOrder,nextSlug,nextFormat,nextChangeNature,nextOfficialVersionNumber,nextSummary,nextEff,nextApprovalRef,nextApprovedOn,nextPublicUrl,contentSha256:scResult?.contentSha256||null,officialSha256:officialUpload?.upload?.sha256||keepPdf?.sha256||null,nextManifestCfg})
   };
  }

  if(input.action==='DOC_DRAFT_DISCARD'){
   C.exact(input,['action','boardId','instrumentId','expectedInstrumentRevision']);
   N(!!instrument.activeDraft,'PROCEDURE_STATE_INVALID');
   return {
    c,auth,competence,idx,instrument,uploads:{official:null,minutes:null},
    beforeValue:instrument.title+' · Rascunho rev. '+instrument.activeDraft.draftRevision,
    value:'Descarte de rascunho (versão publicada anterior preservada sem alterações)',
    documentHash:hash({instrumentHash:hash(instrument),action:input.action})
   };
  }

  if(input.action==='DOC_PUBLISH'){
   N(['DRAFT','ACTIVE'].includes(instrument.lifecycleState),'PROCEDURE_STATE_INVALID');
   C.exact(input,['action','boardId','instrumentId','expectedInstrumentRevision',...['expectedDraftRevision','officialVersionNumber','approvedOn'].filter(k=>Object.hasOwn(input,k))]);
   const draft=instrument.activeDraft;
   N(draft&&typeof draft==='object','PROCEDURE_STATE_INVALID');
   if(Object.hasOwn(input,'expectedDraftRevision'))N(draft.draftRevision===input.expectedDraftRevision,'REVISION_CONFLICT');
   const cat=instrumentCategory(instrument);
   const format=draft.canonicalFormat||instrument.canonicalFormat||'STRUCTURED_TEXT';
   const changeNature=draft.changeNature||(instrument.versionIds?.length?'EDITORIAL':'MATERIAL');
   const prevVerRaw=instrument.latestPublishedVersionId?get('institutionalNormVersions/'+instrument.latestPublishedVersionId):(instrument.versionIds?.length?get('institutionalNormVersions/'+instrument.versionIds.at(-1)):null);
   const prevVer=prevVerRaw?effectiveVersion(prevVerRaw,instrument):null;
   const requestedOfficialVersion=Object.hasOwn(input,'officialVersionNumber')?validateOfficialVersionNumber(input.officialVersionNumber):validateOfficialVersionNumber(draft.officialVersionNumber||null);
   const effectiveApprovedOn=Object.hasOwn(input,'approvedOn')?validateOptionalCivilDate(input.approvedOn,Cal):validateOptionalCivilDate(draft.approvedOn||null,Cal);
   const approvalDateStatus=effectiveApprovedOn?'INFORMED':(draft.approvalReference?'INDETERMINATE':'NOT_APPLICABLE');
   const internalSequenceNumber=nextVersionNumber(prevVer?.internalSequenceNumber||prevVer?.versionNumber||null,changeNature);
   const targetSemver=requestedOfficialVersion||nextVersionNumber(prevVer?.versionNumber||null,changeNature);
   for(const existingId of instrument.versionIds||[]){
    const ev=get('institutionalNormVersions/'+existingId);
    if(ev&&ev.versionNumber===targetSemver)N(false,'OPERATION_CONFLICT');
   }
   N(text(draft.summary,10,2000),'COMMAND_PAYLOAD_INVALID');
   N(Cal.validDate(draft.effectiveFrom),'DOCUMENTARY_DATE_INVALID');

   // Proportional governance: MATERIAL policy publication requires explicit approval reference;
   // GUIDANCE, REFERENCE, and EDITORIAL revisions can publish without formal board approval docs.
   if(cat==='POLICY'&&changeNature==='MATERIAL'){
    N(text(draft.approvalReference,3,240),'BASIS_REQUIRED');
   }
   const hasStructured=!!(draft.structuredContent&&Array.isArray(draft.structuredContent.sections)&&draft.structuredContent.sections.length>=1);
   const effectivePdf=draft.officialFile||prevVer?.officialFile||null;
   const effectiveUrl=draft.publicUrl||(draft.officialFile?'':(prevVer?.publicUrl||''));
   const effectiveAccess=draft.accessLevel||instrument.publicAccess;
   if(format==='STRUCTURED_TEXT')N(hasStructured,'COMMAND_PAYLOAD_INVALID');
   else if(format==='OFFICIAL_PDF')N(effectiveAccess==='PUBLIC'?!!effectiveUrl:(!!effectivePdf||!!effectiveUrl),'DOCUMENT_FILE_INVALID');
   else N(hasStructured&&(!!effectivePdf||!!effectiveUrl),'COMMAND_PAYLOAD_INVALID');

   if(prevVer&&effectiveUrl&&effectivePdf){
    assertUrlCorrespondence(effectiveUrl,effectivePdf.sha256,prevVer.publicUrl||prevVer.pdfUrl||'',prevVer.officialFile?.sha256||prevVer.contentHash||null);
   }
   assertUniqueSlug(get,idx,draft.publicSlug||instrument.publicSlug||null,instrument.id);
   const docSubtype=instrument.documentSubtype||instrument.kind;
   const manifestationConfig=validateManifestationConfig(draft.manifestationConfig||instrument.manifestationConfig,{documentCategory:cat,documentSubtype:docSubtype});
   const nextParent=draft.parentDocumentId!==undefined?(draft.parentDocumentId||null):(instrument.parentDocumentId||null);
   if(cat==='POLICY'&&prevVer&&changeNature==='EDITORIAL'){
    const prevAccess=versionAccessLevel(prevVer,instrument);
    const prevManifestCfg=validateManifestationConfig(prevVerRaw?.manifestationConfig||instrument.manifestationConfig,{documentCategory:cat,documentSubtype:docSubtype});
    const prevParent=prevVerRaw&&Object.hasOwn(prevVerRaw,'parentDocumentId')?(prevVerRaw.parentDocumentId||null):(instrument.parentDocumentId||null);
    const prevAud=[...prevManifestCfg.targetAudiences].sort().join(',');
    const curAud=[...manifestationConfig.targetAudiences].sort().join(',');
    const structuralChanged=effectiveAccess!==prevAccess||manifestationConfig.mode!==prevManifestCfg.mode||manifestationConfig.blockingEnforced!==prevManifestCfg.blockingEnforced||(manifestationConfig.purposeId||null)!==(prevManifestCfg.purposeId||null)||(manifestationConfig.purposeSummary||'')!==(prevManifestCfg.purposeSummary||'')||curAud!==prevAud||nextParent!==prevParent;
    N(!structuralChanged,'BASIS_REQUIRED');
   }

   const nextShortName=draft.shortName!==undefined?draft.shortName:(instrument.shortName??null);
   const nextDesc=draft.description||instrument.description;
   const nextOrder=Number.isInteger(draft.publicOrder)?draft.publicOrder:instrument.publicOrder;
   const nextAnnex=draft.annexLabel!==undefined?draft.annexLabel:(instrument.annexLabel||null);
   return {
    c,auth,competence,idx,instrument,draft,prevVer,prevVerRaw,format,changeNature,targetSemver,internalSequenceNumber,officialVersionNumber:requestedOfficialVersion,effectiveApprovedOn,approvalDateStatus,
    effectiveAccess,nextParent,nextShortName,nextDesc,nextOrder,nextAnnex,effectivePdf,effectiveUrl,manifestationConfig,uploads:{official:null,minutes:null},
    beforeValue:instrument.title+' · '+(prevVer?'v'+(prevVer.versionNumber||'1.0'):'Rascunho sem publicação'),
    value:instrument.title+' · Publicar versão v'+targetSemver+' ('+changeNature+') · acesso '+effectiveAccess,
    documentHash:hash({instrumentHash:hash(instrument),action:input.action,draftRevision:draft.draftRevision,targetSemver,internalSequenceNumber,officialVersionNumber:requestedOfficialVersion,approvedOn:effectiveApprovedOn,approvalDateStatus,changeNature,format,effectiveAccess,nextParent,nextShortName,nextOrder,nextAnnex,manifestationConfig,contentSha256:draft.contentSha256||null,officialSha256:effectivePdf?.sha256||null,effectiveUrl,effectiveFrom:draft.effectiveFrom})
   };
  }

  // DOC_ARCHIVE_OR_REVOKE
  C.exact(input,['action','boardId','instrumentId','expectedInstrumentRevision','outcome','summary']);
  N(['ARCHIVED','REVOKED'].includes(input.outcome)&&text(input.summary,10,2000)&&!hasUnsafeMarkup(input.summary),'COMMAND_PAYLOAD_INVALID');
  N(['DRAFT','ACTIVE'].includes(instrument.lifecycleState),'PROCEDURE_STATE_INVALID');
  return {
   c,auth,competence,idx,instrument,outcome:input.outcome,summary:input.summary,uploads:{official:null,minutes:null},
   beforeValue:instrument.title+' · '+instrument.lifecycleState,
   value:(input.outcome==='ARCHIVED'?'Arquivamento documental':'Revogação documental')+' (histórico preservado; projeção pública encerrada)',
   documentHash:hash({instrumentHash:hash(instrument),action:input.action,outcome:input.outcome,summary:input.summary})
  };
 }

 function executeDocAction(get,o,r,p,now,deps){
  const {Cal,publicDocumentProjection,hiddenPublicProjection,versionDocId,instrumentDisplayLabel,INDEX}=deps;
  const sourceWrites=[],projectionWrites=[];
  const todayDate=Cal.civilDate(now);
  let before=null,after=null,result=null;

  if(r.input.action==='DOC_REGISTER'){
   const draft={
    schemaVersion:'institutional-doc-draft-v1',
    draftRevision:1,
    title:r.input.title,
    shortName:p.shortName,
    description:r.input.description,
    accessLevel:r.input.accessLevel,
    publicOrder:r.input.publicOrder,
    publicSlug:p.publicSlug,
    parentDocumentId:p.parentDocumentId,
    annexLabel:p.annexLabel,
    canonicalFormat:r.input.canonicalFormat,
    changeNature:p.draft.changeNature,
    ...(p.draft.officialVersionNumber?{officialVersionNumber:p.draft.officialVersionNumber}:{}),
    summary:p.draft.summary,
    effectiveFrom:p.draft.effectiveFrom,
    approvalReference:p.draft.approvalReference,
    approvedOn:p.draft.approvedOn||null,
    publicUrl:p.draft.publicUrl,
    structuredContent:p.draft.structuredContent,
    contentSha256:p.draft.contentSha256,
    officialFile:p.uploads.official?f4InstitutionalDocumentFiles_().materialize([p.uploads.official],o,r.input.instrumentId+'_D1',1,p.competence.personId)[0]:null,
    manifestationConfig:p.manifestationConfig,
    updatedAt:now,
    updatedByPersonId:p.competence.personId
   };
   const inst={
    schemaVersion:'institutional-norm-instrument-v1',
    id:r.input.instrumentId,
    revision:1,
    documentCategory:r.input.documentCategory,
    documentSubtype:r.input.documentSubtype,
    kind:'OUTRO',
    code:r.input.code,
    officialDenomination:r.input.title,
    title:r.input.title,
    ...(p.shortName!==null?{shortName:p.shortName}:{}),
    description:r.input.description,
    publicAccess:r.input.accessLevel,
    publicOrder:r.input.publicOrder,
    publicSlug:p.publicSlug,
    parentDocumentId:p.parentDocumentId,
    annexLabel:p.annexLabel,
    canonicalFormat:r.input.canonicalFormat,
    ...(p.externalAuthorityRef?{externalAuthorityRef:p.externalAuthorityRef}:{}),
    manifestationConfig:p.manifestationConfig,
    lifecycleState:'DRAFT',
    currentVersionId:null,
    latestPublishedVersionId:null,
    versionNumber:null,
    versionIds:[],
    activeUpdateId:null,
    activeDraft:draft,
    editorialOverlays:{},
    supersededVersions:{},
    replacedInstrumentIds:[],
    metadataHistory:[],
    replacedByInstrumentId:null,
    replacement:null,
    revocation:null,
    archival:null,
    createdAt:now,
    updatedAt:now
   };
   const nextIdx={...p.idx,revision:p.idx.revision+1,instrumentIds:[...p.idx.instrumentIds,inst.id]};
   sourceWrites.push(
    {path:'institutionalNormInstruments/'+inst.id,kind:'set',data:inst},
    {path:INDEX,kind:'set',data:nextIdx}
   );
   before=null;after=inst;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:inst.id,revision:inst.revision,lifecycleState:inst.lifecycleState,publicUpdate:false};
  }else if(r.input.action==='DOC_DRAFT_SAVE'){
   const nextInst=clone(p.instrument);
   const prevRev=p.instrument.activeDraft?.draftRevision||0;
   const d=p.draftPayload;
   const draftFile=p.uploads.official?f4InstitutionalDocumentFiles_().materialize([p.uploads.official],o,nextInst.id+'_D'+(prevRev+1),1,p.competence.personId)[0]:d.keptOfficialFile;
   nextInst.revision+=1;
   nextInst.updatedAt=now;
   nextInst.activeDraft={
    schemaVersion:'institutional-doc-draft-v1',
    draftRevision:prevRev+1,
    title:d.title,shortName:d.shortName,description:d.description,accessLevel:d.accessLevel,publicOrder:d.publicOrder,
    publicSlug:d.publicSlug,parentDocumentId:d.parentDocumentId,annexLabel:d.annexLabel,canonicalFormat:d.canonicalFormat,
    changeNature:d.changeNature,...(d.officialVersionNumber?{officialVersionNumber:d.officialVersionNumber}:{}),summary:d.summary,effectiveFrom:d.effectiveFrom,approvalReference:d.approvalReference,approvedOn:d.approvedOn||null,
    publicUrl:d.publicUrl,structuredContent:d.structuredContent,contentSha256:d.contentSha256,
    officialFile:draftFile,manifestationConfig:d.manifestationConfig,
    updatedAt:now,updatedByPersonId:p.competence.personId
   };
   sourceWrites.push({path:'institutionalNormInstruments/'+nextInst.id,kind:'set',data:nextInst});
   before=p.instrument;after=nextInst;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:nextInst.id,revision:nextInst.revision,draftRevision:nextInst.activeDraft.draftRevision,publicUpdate:false};
  }else if(r.input.action==='DOC_DRAFT_DISCARD'){
   const nextInst=clone(p.instrument);
   nextInst.revision+=1;nextInst.activeDraft=null;nextInst.updatedAt=now;
   sourceWrites.push({path:'institutionalNormInstruments/'+nextInst.id,kind:'set',data:nextInst});
   before=p.instrument;after=nextInst;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:nextInst.id,revision:nextInst.revision,publicUpdate:false};
  }else if(r.input.action==='DOC_PUBLISH'){
   const d=p.draft;
   const verSlug='v'+p.targetSemver.replace('.','_');
   const versionId=(p.instrument.id.slice(0,28)+'_'+verSlug+'_'+r.operationId.slice(0,8)).slice(0,48);
   N(!get('institutionalNormVersions/'+versionId),'OPERATION_CONFLICT');
   const approvalId=d.approvalReference?'NAPR_'+r.operationId.slice(0,24):null;
   const immutableRef='NREF_'+r.operationId.slice(0,24);
   const targetVersionLabel='v'+p.targetSemver;
   const contentSha256=d.contentSha256||null;
   const officialPdfSha256=p.effectivePdf?.sha256||null;
   const bindingKey=versionBindingKey({
    instrumentId:p.instrument.id,versionId,versionLabel:targetVersionLabel,versionNumber:p.targetSemver,contentSha256,officialPdfSha256
   });
   const newVersion={
    schemaVersion:'institutional-norm-version-v2',
    id:versionId,versionId,instrumentId:p.instrument.id,revision:1,
    documentCategory:instrumentCategory(p.instrument),
    documentSubtype:p.instrument.documentSubtype||p.instrument.kind,
    version:targetVersionLabel,versionNumber:p.targetSemver,internalSequenceNumber:p.internalSequenceNumber,...(p.officialVersionNumber?{officialVersionNumber:p.officialVersionNumber}:{}),changeNature:p.changeNature,
    officialDenomination:d.title||p.instrument.title,shortName:p.nextShortName,description:p.nextDesc,publicOrder:p.nextOrder,editorialRevision:1,
    status:'CURRENT',appliesToEnrollment:false,
    approvedOn:p.effectiveApprovedOn||null,
    approvalDateStatus:p.approvalDateStatus,
    evidenceRecordedAt:d.approvalReference?now:null,
    approvalReference:d.approvalReference||null,
    effectiveFrom:d.effectiveFrom,
    submittedAt:d.updatedAt||now,publishedAt:now,
    approvalRef:approvalId,immutableVersionRef:immutableRef,
    supersedesVersionId:p.prevVer?versionDocId(p.prevVer):null,supersededByVersionId:null,
    summary:d.summary,publicSummary:d.summary,
    canonicalFormat:p.format,
    accessLevel:p.effectiveAccess,
    parentDocumentId:p.nextParent,
    annexLabel:p.nextAnnex,
    structuredContent:d.structuredContent||null,
    contentSha256,
    pairedContentSha256:p.format==='HYBRID'?contentSha256:null,
    officialFile:p.effectivePdf,publicUrl:p.effectiveUrl||'',pdfUrl:p.effectiveUrl||'',
    contentHash:officialPdfSha256||contentSha256||null,
    versionBindingKey:bindingKey,
    manifestationConfig:p.manifestationConfig,
    minutesEvidence:null,
    authorPersonId:p.competence.personId,authorRoleKey:p.competence.roleKey,authorActingAsPresident:p.competence.actingAsPresident,
    sourceUpdateId:null,publicationOperationId:r.operationId,
    conferenceOutcome:'PROPORTIONAL_DIRECT_PUBLICATION',
    contestationsSummary:[],editorialRevisions:[],
    operationalIntegration:{integrated:false,integratedAt:null,policyRefs:[],note:'Publicação documental não altera automaticamente regras de negócio do Core.'}
   };
   sourceWrites.push({path:'institutionalNormVersions/'+versionId,kind:'set',data:newVersion});
   if(approvalId){
    sourceWrites.push({path:'institutionalNormApprovals/'+approvalId,kind:'set',data:{
     schemaVersion:'institutional-norm-approval-v2',
     id:approvalId,normId:versionId,instrumentId:p.instrument.id,version:targetVersionLabel,
     active:true,immutableVersionRef:immutableRef,approvedOn:p.effectiveApprovedOn||null,approvalDateStatus:p.approvalDateStatus,effectiveFrom:d.effectiveFrom,
     formalReference:d.approvalReference,minutesEvidence:null,sourceUpdateId:null,recordedAt:now,
     meaning:'DOCUMENTARY_APPROVAL_RECORD_NOT_AUTOMATED_VOTE'
    }});
   }
   const nextInst=clone(p.instrument);
   nextInst.supersededVersions=nextInst.supersededVersions||{};
   if(p.prevVerRaw){
    nextInst.supersededVersions[versionDocId(p.prevVerRaw)]={supersededByVersionId:versionId,effectiveFrom:d.effectiveFrom,operationId:r.operationId};
   }
   nextInst.revision+=1;
   const effectiveNow=d.effectiveFrom<=todayDate;
   if(effectiveNow||!p.prevVer){
    nextInst.title=d.title||nextInst.title;
    nextInst.officialDenomination=nextInst.title;
    nextInst.shortName=p.nextShortName;
    if(nextInst.shortName===null||nextInst.shortName==='')delete nextInst.shortName;
    nextInst.description=p.nextDesc;
    nextInst.publicAccess=p.effectiveAccess;
    nextInst.publicOrder=p.nextOrder;
    nextInst.parentDocumentId=p.nextParent;
    nextInst.annexLabel=p.nextAnnex;
    nextInst.canonicalFormat=p.format;
    nextInst.manifestationConfig=p.manifestationConfig;
    nextInst.versionNumber=p.targetSemver;
   }
   if(effectiveNow){
    nextInst.currentVersionId=versionId;
   }
   if(effectiveNow||p.effectiveAccess==='PUBLIC'){
    nextInst.publicSlug=d.publicSlug!==undefined?d.publicSlug:(nextInst.publicSlug||null);
   }
   nextInst.versionIds=[...(nextInst.versionIds||[]),versionId];
   nextInst.latestPublishedVersionId=versionId;
   if(effectiveNow||nextInst.lifecycleState==='DRAFT'){
    nextInst.lifecycleState='ACTIVE';
   }
   nextInst.activeDraft=null;
   nextInst.updatedAt=now;
   sourceWrites.push({path:'institutionalNormInstruments/'+nextInst.id,kind:'set',data:nextInst});

   let publicUpdate=false;
   if(p.c.publicProjectionEnabled!==false){
    const overlay=new Map(sourceWrites.map(w=>[w.path,w.data]));
    const postGet=path=>overlay.has(path)?overlay.get(path):get(path);
    const existingPub=get('publicDocuments/'+nextInst.id);
    const pubDoc=publicDocumentProjection(postGet,nextInst,now);
    if(pubDoc){
     projectionWrites.push({path:'publicDocuments/'+nextInst.id,kind:'set',data:pubDoc});
     publicUpdate=true;
    }else if(existingPub&&existingPub.published===true){
     projectionWrites.push({path:'publicDocuments/'+nextInst.id,kind:'set',data:hiddenPublicProjection(existingPub,nextInst,'RESTRITO')});
     publicUpdate=true;
    }
   }
   before=p.instrument;after=nextInst;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:nextInst.id,revision:nextInst.revision,publishedVersionId:versionId,versionNumber:p.targetSemver,internalSequenceNumber:p.internalSequenceNumber,displayLabel:instrumentDisplayLabel(nextInst),publicUpdate};
  }else{
   // DOC_ARCHIVE_OR_REVOKE
   const nextInst=clone(p.instrument);
   nextInst.revision+=1;
   nextInst.lifecycleState=p.outcome;
   nextInst.currentVersionId=null;
   nextInst.activeDraft=null;
   nextInst.updatedAt=now;
   if(p.outcome==='REVOKED'){
    nextInst.revocation={updateId:null,approvedOn:todayDate,effectiveFrom:todayDate,summary:p.summary,minutesEvidence:null,recordedAt:now,operationId:r.operationId};
   }else{
    nextInst.archival={effectiveFrom:todayDate,summary:p.summary,recordedAt:now,operationId:r.operationId,actorPersonId:p.competence.personId};
   }
   sourceWrites.push({path:'institutionalNormInstruments/'+nextInst.id,kind:'set',data:nextInst});
   let publicUpdate=false;
   const existingPub=get('publicDocuments/'+nextInst.id);
   if(existingPub){
    const hiddenStatus=p.outcome==='ARCHIVED'?'ARQUIVADA':'REVOGADA';
    projectionWrites.push({path:'publicDocuments/'+nextInst.id,kind:'set',data:hiddenPublicProjection(existingPub,nextInst,hiddenStatus)});
    publicUpdate=true;
   }
   before=p.instrument;after=nextInst;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:nextInst.id,revision:nextInst.revision,lifecycleState:nextInst.lifecycleState,publicUpdate};
  }
  return {sourceWrites,projectionWrites,before,after,result};
 }

 return {
  CATEGORIES,NON_NORMATIVE_CATEGORIES,SUBTYPES_BY_CATEGORY,CANONICAL_FORMATS,CHANGE_NATURES,MANIFESTATION_MODES,TARGET_AUDIENCES,ACCESS_LEVELS,DOC_ACTIONS,
  instrumentCategory,validateStructuredContent,validateManifestationConfig,nextVersionNumber,versionBindingKey,prepareDocAction,executeDocAction
 };
}
