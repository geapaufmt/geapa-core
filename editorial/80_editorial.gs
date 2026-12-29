// F4A: canonical editorial domain, commands, projections and read view.
function f4Editorial_() {
  if (f4Editorial_.value_) return f4Editorial_.value_;
  return (f4Editorial_.value_ = (function () {
'use strict';
const C=f4Core_(),P=f4Projections_();const {Timestamp}=f4Firestore_();
function decide(get,r,auth,now){C.need(auth.p.technicalAccount===false&&auth.account.human===true,'CAPABILITY_REQUIRED');const path='canonicalEditorial/'+r.payload.pageId,old=get(path);C.need(old&&old.draft===true&&old.page.id===r.payload.pageId,'DOMAIN_STATE_INVALID');C.expectedRevision(r.expectedRevision,old.revision);const page=old.page;C.need(page.revision===old.revision,'DOMAIN_STATE_INVALID');const checked=P.publicPages({sourceRevision:old.revision,data:page}).dto;const candidate={id:checked.id,schemaVersion:checked.schemaVersion,published:true,sanitized:true,title:checked.title,subtitle:checked.subtitle,sections:checked.sections,sourceHash:checked.sourceHash,sourceUpdatedAt:checked.sourceUpdatedAt,updatedAt:Timestamp.fromMillis(now),revision:old.revision+1};const projection=P.publicPages({sourceRevision:candidate.revision,data:candidate});return {path,data:{draft:false,revision:candidate.revision,page:projection.dto},before:old.revision,after:candidate.revision,projectionPath:'publicPages/'+candidate.id,projection}}
return {decide};
  })());
}

// Runtime Gen2 editorial authority: canonical drafts, published projections,
// timeline source, immutable version history, CAS and idempotency receipts.
function f4EditorialCommands_(){
 const C=f4Core_(),F=f4Firestore_(),N=f4MemberAuthzContracts_().need,P=f4Projections_(),A=f4Public_(),T=f4TransactionPlans_(),PM=f4InstitutionalParameters_();
 const CONTROL='editorialControl/current',TYPE='editorial.public.manage',CAP='PUBLIC_CONTENT_MANAGE';
 const PAGE_IDS=['home','about'],SECTION_TYPES=['TEXT','HERO','CTA','IMAGE_TEXT','DOCUMENT_LIST'];
 const ACTIONS=['PAGE_SAVE_DRAFT','PAGE_APPROVE_DRAFT','PAGE_PUBLISH','PAGE_UNPUBLISH','TIMELINE_SAVE_DRAFT','TIMELINE_PUBLISH','TIMELINE_UNPUBLISH','TIMELINE_REORDER','MEDIA_UPLOAD_PREPARE','MEDIA_ARCHIVE'];
 const ADVISOR_BLOCKED_ACTIONS=new Set(['PAGE_PUBLISH','PAGE_UNPUBLISH','PAGE_APPROVE_DRAFT','TIMELINE_PUBLISH','TIMELINE_UNPUBLISH','TIMELINE_REORDER','MEDIA_ARCHIVE']);
 const ALLOWED_MEDIA_MIMES=['image/jpeg','image/png','image/webp'];
 const hash=v=>C.hash(F.encode(v)),hex=v=>typeof v==='string'&&/^[a-f0-9]{64}$/.test(v);
 const mediaIdOk=v=>typeof v==='string'&&/^edm_[a-f0-9]{28}$/.test(v);
 const pagePath=id=>'canonicalEditorial/'+id,timelineIndexPath='canonicalEditorial/timeline',timelineItemPath=id=>'canonicalEditorial/timeline_'+id,historyPath=k=>'canonicalEditorialHistory/'+k;
 const mediaIndexPath='canonicalEditorialMediaIndex/current',mediaDocPath=id=>'canonicalEditorialMedia/'+id,mediaOutboxPath=id=>'canonicalEditorialMediaOutbox/'+id,publicMediaPath=id=>'publicEditorialMedia/'+id;
 const envTagOf=projectId=>projectId==='portal-geapa'?'prod':'dev';
 const bucketOf=projectId=>projectId+'.firebasestorage.app';
 const prefixOf=projectId=>envTagOf(projectId)==='prod'?'act-prod/':'act-dev/';
 const publicMediaUrl=(projectId,id)=>'https://firebasestorage.googleapis.com/v0/b/'+bucketOf(projectId)+'/o/'+encodeURIComponent('public-editorial/'+envTagOf(projectId)+'/'+id)+'?alt=media';
 const tsMillis=v=>v==null?null:typeof v==='number'?v:typeof v?.toMillis==='function'?v.toMillis():Number.isFinite(Date.parse(String(v)))?Date.parse(String(v)):null;

 function resolveDelegatedEditorialGrant(get,actor,targetRes,now){
  const pid=actor.binding?.idPessoa;
  if(!pid||!targetRes)return null;
  const idx=get('memberExplicitGrantIndexes/'+pid);
  if(!idx||!Array.isArray(idx.grantIds)||idx.grantIds.length===0)return null;
  const G=f4MemberGrantDelegationInterface_();
  let lastReason=null;
  for(const gid of idx.grantIds){
   const g=get('memberExplicitGrants/'+gid);
   if(!g||g.schemaVersion!==G.SCHEMA_V14)continue;
   if(!Array.isArray(g.capabilities)||!g.capabilities.includes('PUBLIC_CONTENT_DRAFT_EDIT'))continue;
   const resList=g.targets?.allowedResources||[];
   if(!resList.includes(targetRes))continue;
   if(g.granteeUid!==actor.binding.uid||g.granteePersonId!==pid||g.granteeBindingVersion!==actor.binding.bindingVersion||g.granteeSubjectEpoch!==actor.subject.authzEpoch){lastReason='GRANT_REVOKED';continue;}
   let ev;
   try{ev=G.evaluateEffectiveDelegation(get,g,now,{capability:'PUBLIC_CONTENT_DRAFT_EDIT',resource:targetRes,action:'SAVE_DRAFT',requireServerIdentity:true});}
   catch(e){lastReason=e.code||'AUTHORIZATION_DENIED';continue;}
   if(ev.authorized===true)return {grant:g,eval:ev,targetRes};
   lastReason=ev.reason||'AUTHORIZATION_DENIED';
  }
  if(lastReason){const err=new Error(lastReason);err.code=lastReason;throw err;}
  return null;
 }

 function control(get,config,identity,now,admit,resourcePath,inspection=false,action=null,targetRes=null){
  C.destination(config);const c=get(CONTROL),actual=f4CommandExecutorId_();
  const expected=inspection&&actual==='CANONICAL_READ_ONLY'?(f4ExecutionEnvironment_().production?'CF_GEN2_PROD_V1':'CF_GEN2_DEV_EDIT_V1'):actual;
  const inActors=Array.isArray(c?.actorUids)&&c.actorUids.length>0&&c.actorUids.length<=32&&c.actorUids.includes(identity.uid);
  const delegatedEligible=Boolean(c?.delegatedGrantsEnabled===true&&['PAGE_SAVE_DRAFT','TIMELINE_SAVE_DRAFT'].includes(action)&&targetRes);
  N(c?.schemaVersion==='editorial-control-v1'&&c.projectId===config.projectId&&c.executor===expected&&c.commandType===TYPE&&C.rev(c.revision)&&c.revision>0&&C.rev(c.epoch)&&c.epoch>0&&(inActors||delegatedEligible),'ACCESS_REVOKED');
  N(c.rateLimit?.windowMs===3600000&&Number.isInteger(c.rateLimit.maxAdmissions)&&c.rateLimit.maxAdmissions>0&&c.rateLimit.maxAdmissions<=120,'ACCESS_REVOKED');
  if(admit)N(c.enabled===true&&f4ServiceAvailability_().live(c,now),'PILOT_DISABLED');
  if(inActors){
   try{
    const auth=f4InstitutionalPolicies_(get,identity,now,c.policyIds,CAP,resourcePath);
    if(resourcePath==='canonicalEditorial/timeline')N(auth.mask.includes('timeline'),'AUTHORIZATION_DENIED');
    else N(auth.mask.includes('pages'),'AUTHORIZATION_DENIED');
    // PERM-01: Block legacy advisor policies (e.g. ASSESSOR_COMUNICACAO_1/2) from publishing/approving when enabled.
    if(c.blockAdvisorDirectPublish===true&&ADVISOR_BLOCKED_ACTIONS.has(action)){
     const hasDirectorRole=(auth.actor?.derived?.currentFunctions||[]).some(f=>f.group==='DIRETORIA');
     const onlyAdvisorPolicy=auth.policies.length>0&&auth.policies.every(p=>p.actorSelector?.group==='ASSESSORIA');
     if(!hasDirectorRole&&onlyAdvisorPolicy)N(false,'AUTHORIZATION_DENIED');
    }
    return {c,auth};
   }catch(e){
    if(!(delegatedEligible&&['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code)))throw e;
   }
  }
  if(delegatedEligible){
   const actor=f4MemberAuthz_().identify(get,identity.uid,now);
   const dg=resolveDelegatedEditorialGrant(get,actor,targetRes,now);
   N(dg,'RESOURCE_NOT_ASSIGNED');
   return {c,auth:{actor,policies:[],mask:[resourcePath==='canonicalEditorial/timeline'?'timeline':'pages'],validUntil:Math.min(identity.expiresAt,now+60000,dg.eval.expiresAt),delegatedEditorialGrant:dg}};
  }
  N(false,'AUTHORIZATION_DENIED');
 }

 function controlAnyEditorial(get,config,identity,now,admit=true,inspection=false){
  let last=null;
  for(const resPath of ['canonicalEditorial/pages','canonicalEditorial/timeline']){
   try{return {...control(get,config,identity,now,admit,resPath,inspection),resourcePath:resPath};}catch(e){if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code))throw e;last=e;}
  }
  throw last||Object.assign(Error('AUTHORIZATION_DENIED'),{code:'AUTHORIZATION_DENIED'});
 }

 function validateMediaIndex(v){
  if(!v)return {schemaVersion:'canonical-editorial-media-index-v1',revision:0,items:[],updatedAt:null,updatedByPersonId:null};
  N(v.schemaVersion==='canonical-editorial-media-index-v1'&&C.rev(v.revision)&&Array.isArray(v.items)&&v.items.length<=500,'SCHEMA_INVALID');
  return v;
 }
 function validateMediaDoc(v,id){
  if(!v)return null;
  N(v.schemaVersion==='canonical-editorial-media-v1'&&v.id===id&&C.rev(v.revision),'SCHEMA_INVALID');
  return v;
 }
 function collectMediaIdsFromSections(sections){
  const ids=[];
  if(Array.isArray(sections))for(const s of sections)if(mediaIdOk(s?.imageMediaId))ids.push(s.imageMediaId);
  return [...new Set(ids)];
 }
 function collectMediaIdsFromTimelineItem(rec){
  const ids=[];
  if(mediaIdOk(rec?.imageMediaId))ids.push(rec.imageMediaId);
  return [...new Set(ids)];
 }
 function summarizeMedia(doc){
  return {id:doc.id,revision:doc.revision,name:doc.name,mime:doc.mime,width:doc.width,height:doc.height,size:doc.size,sha256:doc.sha256,thumbMime:doc.thumbMime,thumbSize:doc.thumbSize,thumbSha256:doc.thumbSha256,altText:doc.altText||'',status:doc.status,draftRefCount:Array.isArray(doc.draftTargets)?doc.draftTargets.length:0,publishedRefCount:Array.isArray(doc.publishedTargets)?doc.publishedTargets.length:0,historyRefCount:Number(doc.historyRefCount||0),draftTargets:[...(doc.draftTargets||[])],publishedTargets:[...(doc.publishedTargets||[])],createdAt:doc.createdAt,createdByPersonId:doc.createdByPersonId};
 }

 function sanitizeSectionInput(raw,index){
  N(raw&&typeof raw==='object'&&!Array.isArray(raw),'COMMAND_PAYLOAD_INVALID');
  C.exact(raw,['id','type','title','subtitle','text','imageUrl','buttonText','buttonUrl','order','published',...(Object.hasOwn(raw,'imageMediaId')?['imageMediaId']:[]),...(Object.hasOwn(raw,'imageAlt')?['imageAlt']:[])]);
  const type=String(raw.type||'TEXT');
  N(SECTION_TYPES.includes(type)&&typeof raw.published==='boolean','COMMAND_PAYLOAD_INVALID');
  const id=A.text(raw.id||('sec_'+(index+1)),100);
  N(/^[A-Za-z0-9_-]{1,100}$/.test(id),'COMMAND_PAYLOAD_INVALID');
  const rawMedia=Object.hasOwn(raw,'imageMediaId')?String(raw.imageMediaId??'').trim():'';
  const imageMediaId=rawMedia?A.mediaId(rawMedia):'';
  if(rawMedia)N(!!imageMediaId,'COMMAND_PAYLOAD_INVALID');
  const rawImg=String(raw.imageUrl??'').trim(),imageUrl=rawImg?A.url(rawImg,true):'';
  if(rawImg)N(!!imageUrl,'COMMAND_PAYLOAD_INVALID');
  const imageAlt=Object.hasOwn(raw,'imageAlt')?A.text(raw.imageAlt,300):'';
  const rawBtn=String(raw.buttonUrl??'').trim(),buttonUrl=rawBtn?A.url(rawBtn,false):'';
  if(rawBtn)N(!!buttonUrl,'COMMAND_PAYLOAD_INVALID');
  const order=Number.isSafeInteger(Number(raw.order))?Number(raw.order):(index+1);
  return {id,type,title:A.text(raw.title,240),subtitle:A.text(raw.subtitle,600),text:type==='DOCUMENT_LIST'?'':A.text(raw.text,8000),imageUrl:imageMediaId?'':imageUrl,imageMediaId,imageAlt,buttonText:A.text(raw.buttonText,100),buttonUrl,order,published:raw.published===true};
 }

 function sanitizePageDraft(pageId,raw){
  N(PAGE_IDS.includes(pageId)&&raw&&typeof raw==='object'&&!Array.isArray(raw),'COMMAND_PAYLOAD_INVALID');
  C.exact(raw,['title','subtitle','sections']);
  N(typeof raw.title==='string'&&typeof raw.subtitle==='string'&&Array.isArray(raw.sections),'COMMAND_PAYLOAD_INVALID');
  N(raw.sections.length>0&&raw.sections.length<=30,'COMMAND_PAYLOAD_INVALID');
  const title=A.text(raw.title,240);N(title.length>0,'COMMAND_PAYLOAD_INVALID');
  const subtitle=A.text(raw.subtitle,600);
  const seen=new Set();
  const sections=raw.sections.map((s,i)=>{const clean=sanitizeSectionInput(s,i);N(!seen.has(clean.id),'COMMAND_PAYLOAD_INVALID');seen.add(clean.id);return {...clean,order:i+1};});
  return {title,subtitle,sections};
 }

 function sanitizeTimelineDraft(raw,fallbackOrder){
  N(raw&&typeof raw==='object'&&!Array.isArray(raw),'COMMAND_PAYLOAD_INVALID');
  C.exact(raw,['year','date','title','description','imageUrl','order',...(Object.hasOwn(raw,'imageMediaId')?['imageMediaId']:[]),...(Object.hasOwn(raw,'imageAlt')?['imageAlt']:[])]);
  const year=Number(raw.year);N(Number.isInteger(year)&&year>=1900&&year<=2200,'COMMAND_PAYLOAD_INVALID');
  const rawDate=String(raw.date??'').trim(),date=rawDate?A.civilDate(rawDate):'';
  if(rawDate)N(!!date,'COMMAND_PAYLOAD_INVALID');
  const title=A.text(raw.title,240);N(title.length>0,'COMMAND_PAYLOAD_INVALID');
  const description=A.text(raw.description,8000);N(description.length>0,'COMMAND_PAYLOAD_INVALID');
  const rawMedia=Object.hasOwn(raw,'imageMediaId')?String(raw.imageMediaId??'').trim():'';
  const imageMediaId=rawMedia?A.mediaId(rawMedia):'';
  if(rawMedia)N(!!imageMediaId,'COMMAND_PAYLOAD_INVALID');
  const rawImg=String(raw.imageUrl??'').trim(),imageUrl=rawImg?A.url(rawImg,true):'';
  if(rawImg)N(!!imageUrl,'COMMAND_PAYLOAD_INVALID');
  const imageAlt=Object.hasOwn(raw,'imageAlt')?A.text(raw.imageAlt,300):'';
  const order=Number(raw.order??fallbackOrder);N(Number.isInteger(order)&&order>=0&&order<=10000,'COMMAND_PAYLOAD_INVALID');
  return {year,date,title,description,imageUrl:imageMediaId?'':imageUrl,imageMediaId,imageAlt,order};
 }

 function emptyPage(id){
  return {schemaVersion:'canonical-editorial-page-v1',id,revision:0,draftRevision:0,publishedRevision:0,hasDraft:false,published:false,draft:null,publishedSnapshot:null,updatedAt:null,updatedByPersonId:null};
 }
 function emptyTimelineIndex(){
  return {schemaVersion:'canonical-editorial-timeline-index-v1',revision:0,itemIds:[],updatedAt:null,updatedByPersonId:null};
 }

 function validatePageCanonical(v,id){
  if(!v)return emptyPage(id);
  // Support legacy canonicalEditorial/{id} envelope if seeded before Fase 2.
  if(Object.hasOwn(v,'page')&&Object.hasOwn(v,'draft')){
   const p=v.page||{};const isDraft=v.draft===true;
   return {schemaVersion:'canonical-editorial-page-v1',id,revision:Number(v.revision||0),draftRevision:isDraft?Number(v.revision||0):0,publishedRevision:p.published===true?Number(v.revision||0):0,hasDraft:isDraft,published:p.published===true,draft:isDraft?{title:A.text(p.title,240),subtitle:A.text(p.subtitle,600),sections:Array.isArray(p.sections)?p.sections:[]}:null,publishedSnapshot:p.published===true?p:null,updatedAt:tsMillis(p.updatedAt),updatedByPersonId:null};
  }
  N(v.schemaVersion==='canonical-editorial-page-v1'&&v.id===id&&C.rev(v.revision),'SCHEMA_INVALID');
  return v;
 }

 function validateTimelineIndex(v){
  if(!v)return emptyTimelineIndex();
  N(v.schemaVersion==='canonical-editorial-timeline-index-v1'&&C.rev(v.revision)&&Array.isArray(v.itemIds)&&v.itemIds.length<=100&&v.itemIds.every(C.id)&&new Set(v.itemIds).size===v.itemIds.length,'SCHEMA_INVALID');
  return v;
 }

 function validateTimelineItemCanonical(v,id){
  if(!v)return null;
  N(v.schemaVersion==='canonical-editorial-timeline-item-v1'&&v.id===id&&C.rev(v.revision),'SCHEMA_INVALID');
  return v;
 }

 function assertMediaDimensions(get,size,width,height){
  const cfg=PM.editorialMediaConfig(get),maxBytes=Math.min(cfg.hardMaxFileBytes,cfg.maxFileBytes),maxRes=Math.min(cfg.hardMaxResolutionPx,cfg.maxResolutionPx);
  N(Number.isSafeInteger(size)&&size>=12&&size<=maxBytes,'VALIDATION_ERROR','MEDIA_SIZE_LIMIT');
  N(Number.isSafeInteger(width)&&Number.isSafeInteger(height)&&width>=16&&height>=16&&width<=maxRes&&height<=maxRes&&width*height<=cfg.hardMaxPixels,'VALIDATION_ERROR','MEDIA_RESOLUTION_LIMIT');
  return cfg;
 }

 function validateMediaPrepareInput(get,o,raw){
  N(raw&&typeof raw==='object'&&!Array.isArray(raw),'COMMAND_PAYLOAD_INVALID');
  C.exact(raw,['action','content']);
  const c=raw.content;
  N(c&&typeof c==='object'&&!Array.isArray(c),'COMMAND_PAYLOAD_INVALID');
  C.exact(c,['name','mime','size','sha256','width','height','thumbMime','thumbSize','thumbSha256','altText']);
  const name=A.text(c.name,180);
  N(name.length>0&&!/[\x00-\x1f\\/]/.test(name),'COMMAND_PAYLOAD_INVALID');
  N(ALLOWED_MEDIA_MIMES.includes(c.mime)&&ALLOWED_MEDIA_MIMES.includes(c.thumbMime),'VALIDATION_ERROR','MEDIA_FORMAT_UNSUPPORTED');
  const cfg=assertMediaDimensions(get,c.size,c.width,c.height);
  N(Number.isSafeInteger(c.thumbSize)&&c.thumbSize>=12&&c.thumbSize<=cfg.hardMaxThumbBytes,'VALIDATION_ERROR','MEDIA_THUMB_LIMIT');
  N(hex(c.sha256)&&hex(c.thumbSha256),'COMMAND_PAYLOAD_INVALID');
  const altText=A.text(c.altText||'',300);
  return {name,mime:c.mime,size:c.size,sha256:c.sha256,width:c.width,height:c.height,thumbMime:c.thumbMime,thumbSize:c.thumbSize,thumbSha256:c.thumbSha256,altText,cfg};
 }

 function ensureActiveMediaRefs(get,mediaIds){
  for(const id of mediaIds){
   const m=validateMediaDoc(get(mediaDocPath(id)),id);
   N(m&&m.status!=='ARCHIVED','RESOURCE_NOT_FOUND');
  }
 }

 function resolvePublishedSections(projectId,sections){
  return sections.map(s=>mediaIdOk(s.imageMediaId)?{...s,imageUrl:publicMediaUrl(projectId,s.imageMediaId),imageAlt:s.imageAlt||''}:{...s,imageMediaId:'',imageAlt:s.imageAlt||''});
 }
 function resolvePublishedTimelineData(projectId,item){
  return mediaIdOk(item.imageMediaId)?{...item,imageUrl:publicMediaUrl(projectId,item.imageMediaId),imageAlt:item.imageAlt||''}:{...item,imageMediaId:'',imageAlt:item.imageAlt||''};
 }

 function preview(tx,o,input,operationId=null){
  N(input&&typeof input==='object'&&!Array.isArray(input)&&ACTIONS.includes(input.action),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=o.clock();

  if(input.action==='MEDIA_UPLOAD_PREPARE'){
   const {c,auth,resourcePath}=controlAnyEditorial(get,o.config,o.identity,now,true);
   const validUntil=Math.min(auth.validUntil,f4ServiceAvailability_().bound(c,now+60000));
   const spec=validateMediaPrepareInput(get,o,input);
   const idx=validateMediaIndex(get(mediaIndexPath));
   const activeMatch=idx.items.find(it=>it.sha256===spec.sha256&&it.status!=='ARCHIVED')||null;
   let targetMediaId=activeMatch?activeMatch.id:('edm_'+C.hash(o.config.projectId+'|editorial-media|'+spec.sha256).slice(0,28));
   if(!activeMatch){
    const prevByHashId=validateMediaDoc(get(mediaDocPath(targetMediaId)),targetMediaId);
    if(prevByHashId?.status==='ARCHIVED'){
     targetMediaId=operationId?'edm_'+C.hash(operationId+'|'+spec.sha256).slice(0,28):'edm_'+C.hash(now+'|'+spec.sha256).slice(0,28);
    }
    N(idx.items.length<500,'SCOPE_TOO_LARGE');
   }
   return {action:input.action,targetId:targetMediaId,resourcePath,beforeRevision:0,afterRevision:1,deduplicated:!!activeMatch,mediaSpec:spec,summary:(activeMatch?'Reutilização de mídia existente ':'Preparação de envio de mídia ')+spec.name+'.',documentHash:hash({control:{revision:c.revision,epoch:c.epoch},spec,activeId:activeMatch?.id||null,idxRev:idx.revision}),epoch:c.epoch,controlRevision:c.revision,validUntil,publicUpdate:false};
  }

  if(input.action==='MEDIA_ARCHIVE'){
   C.exact(input,['action','mediaId','expectedRevision']);
   N(mediaIdOk(input.mediaId)&&C.rev(input.expectedRevision)&&input.expectedRevision>0,'COMMAND_PAYLOAD_INVALID');
   const {c,auth,resourcePath}=controlAnyEditorial(get,o.config,o.identity,now,true);
   const validUntil=Math.min(auth.validUntil,f4ServiceAvailability_().bound(c,now+60000));
   const idx=validateMediaIndex(get(mediaIndexPath));
   const media=validateMediaDoc(get(mediaDocPath(input.mediaId)),input.mediaId);
   N(media&&media.status!=='ARCHIVED','RESOURCE_NOT_FOUND');
   N(media.revision===input.expectedRevision,'REVISION_CONFLICT');
   N((media.publishedTargets||[]).length===0&&(media.draftTargets||[]).length===0&&Number(media.historyRefCount||0)===0,'DOMAIN_STATE_INVALID','MEDIA_STILL_REFERENCED');
   return {action:input.action,targetId:input.mediaId,resourcePath,beforeRevision:media.revision,afterRevision:media.revision+1,summary:'Arquivamento lógico da imagem sem referências '+media.name+'.',documentHash:hash({control:{revision:c.revision,epoch:c.epoch},media,idxRev:idx.revision}),epoch:c.epoch,controlRevision:c.revision,validUntil,publicUpdate:false};
  }

  const isTimeline=input.action.startsWith('TIMELINE_');
  const resourcePath=isTimeline?'canonicalEditorial/timeline':'canonicalEditorial/pages';
  const targetRes=!isTimeline&&PAGE_IDS.includes(input.pageId)?('canonicalEditorial/'+input.pageId):(isTimeline&&input.itemId?('canonicalEditorial/timeline_'+input.itemId):null);
  const {c,auth}=control(get,o.config,o.identity,now,true,resourcePath,false,input.action,targetRes);
  const validUntil=Math.min(auth.validUntil,f4ServiceAvailability_().bound(c,now+60000));

  if(!isTimeline){
   C.exact(input,['action','pageId','expectedRevision',...(input.action==='PAGE_SAVE_DRAFT'?['content']:input.action==='PAGE_APPROVE_DRAFT'?['expectedDraftSourceHash']:[])]);
   N(PAGE_IDS.includes(input.pageId)&&C.rev(input.expectedRevision),'COMMAND_PAYLOAD_INVALID');
   const doc=validatePageCanonical(get(pagePath(input.pageId)),input.pageId);
   N(doc.revision===input.expectedRevision,'REVISION_CONFLICT');
   let summary='',draft=doc.draft;
   if(input.action==='PAGE_SAVE_DRAFT'){
    draft=sanitizePageDraft(input.pageId,input.content);
    ensureActiveMediaRefs(get,collectMediaIdsFromSections(draft.sections));
    summary='Rascunho da página '+input.pageId+' salvo ('+draft.sections.length+' blocos).';
   }else if(input.action==='PAGE_APPROVE_DRAFT'){
    N(!auth.delegatedEditorialGrant,'AUTHORIZATION_DENIED');
    N((auth.actor?.derived?.currentFunctions||[]).some(f=>f.roleKey==='DIRETOR_COMUNICACAO'),'AUTHORIZATION_DENIED');
    N(doc.hasDraft&&doc.draft&&doc.draft.sourceHash===input.expectedDraftSourceHash,'REVISION_CONFLICT');
    summary='Aprovação da versão do rascunho da página '+input.pageId+' para publicação.';
   }else if(input.action==='PAGE_PUBLISH'){
    N(!auth.delegatedEditorialGrant,'AUTHORIZATION_DENIED');
    if(c.requireDraftApprovalForDelegated===true&&doc.draftEditedByDelegated===true){
     N(doc.draftApproval&&doc.draftApproval.draftSourceHash===doc.draft?.sourceHash&&doc.draftApproval.approvedByRole==='DIRETOR_COMUNICACAO','PROCEDURE_NOT_APPROVED');
    }
    const candidate=doc.draft||doc.publishedSnapshot;
    const rawPub=candidate&&Array.isArray(candidate.sections)?candidate.sections.filter(s=>s.published===true):[];
    N(candidate&&rawPub.length>0,'DOMAIN_STATE_INVALID');
    ensureActiveMediaRefs(get,collectMediaIdsFromSections(rawPub));
    const pubSections=resolvePublishedSections(o.config.projectId,rawPub);
    // Pre-validate publicPages DTO before commit
    const nextRev=doc.revision+1,ts=F.Timestamp.fromMillis(now);
    const pubData={id:input.pageId,schemaVersion:'geapa-public-v2.1',published:true,sanitized:true,title:candidate.title,subtitle:candidate.subtitle||'',sections:pubSections,sourceHash:hash(candidate),sourceUpdatedAt:ts,updatedAt:ts,revision:nextRev};
    P.publicPages({sourceRevision:nextRev,data:pubData});
    summary='Publicação da página '+input.pageId+' para revisão '+nextRev+'.';
   }else{
    N(!auth.delegatedEditorialGrant,'AUTHORIZATION_DENIED');
    N(doc.published===true,'DOMAIN_STATE_INVALID');
    summary='Despublicação da página '+input.pageId+'.';
   }
   return {action:input.action,targetId:input.pageId,resourcePath,beforeRevision:doc.revision,afterRevision:doc.revision+1,summary,draft,documentHash:hash({control:{revision:c.revision,epoch:c.epoch},doc}),epoch:c.epoch,controlRevision:c.revision,validUntil,publicUpdate:!['PAGE_SAVE_DRAFT','PAGE_APPROVE_DRAFT'].includes(input.action)};
  }

  const idx=validateTimelineIndex(get(timelineIndexPath));
  if(input.action==='TIMELINE_REORDER'){
   C.exact(input,['action','expectedIndexRevision','items']);
   N(C.rev(input.expectedIndexRevision)&&Array.isArray(input.items)&&input.items.length===idx.itemIds.length&&idx.itemIds.length>0,'COMMAND_PAYLOAD_INVALID');
   N(idx.revision===input.expectedIndexRevision,'REVISION_CONFLICT');
   const seen=new Set(),items=[];
   if(typeof tx.getAll==='function')tx.getAll(idx.itemIds.map(timelineItemPath));
   for(const entry of input.items){
    C.exact(entry,['id','expectedRevision']);N(C.id(entry.id)&&C.rev(entry.expectedRevision)&&!seen.has(entry.id)&&idx.itemIds.includes(entry.id),'COMMAND_PAYLOAD_INVALID');
    seen.add(entry.id);
    const item=validateTimelineItemCanonical(get(timelineItemPath(entry.id)),entry.id);N(item,'RESOURCE_NOT_FOUND');
    N(item.revision===entry.expectedRevision,'REVISION_CONFLICT');
    items.push(item);
   }
   return {action:input.action,targetId:'timeline',resourcePath,beforeRevision:idx.revision,afterRevision:idx.revision+1,summary:'Reordenação de '+items.length+' marco(s) históricos.',itemIds:input.items.map(x=>x.id),documentHash:hash({control:{revision:c.revision,epoch:c.epoch},idx,items}),epoch:c.epoch,controlRevision:c.revision,validUntil,publicUpdate:items.some(i=>i.published===true)};
  }

  C.exact(input,['action','itemId','expectedRevision',...(input.action==='TIMELINE_SAVE_DRAFT'?['expectedIndexRevision','content']:[])]);
  N(C.rev(input.expectedRevision),'COMMAND_PAYLOAD_INVALID');
  const creating=input.action==='TIMELINE_SAVE_DRAFT'&&(input.itemId===null||input.itemId==='');
  if(creating){
   N(C.rev(input.expectedIndexRevision)&&idx.itemIds.length<100,'COMMAND_PAYLOAD_INVALID');
   N(idx.revision===input.expectedIndexRevision,'REVISION_CONFLICT');
   N(input.expectedRevision===0,'REVISION_CONFLICT');
  }else{
   N(C.id(input.itemId),'COMMAND_PAYLOAD_INVALID');
   if(input.action==='TIMELINE_SAVE_DRAFT')N(C.rev(input.expectedIndexRevision)&&idx.revision===input.expectedIndexRevision,'REVISION_CONFLICT');
  }
  const targetId=creating?(operationId?'marco_'+operationId.slice(0,12):'marco_preview'):input.itemId;
  const rawExisting=get(timelineItemPath(targetId));
  if(creating)N(!rawExisting,'OPERATION_CONFLICT');
  const oldItem=creating?null:validateTimelineItemCanonical(rawExisting,targetId);
  if(!creating)N(oldItem,'RESOURCE_NOT_FOUND');
  const currentRev=oldItem?oldItem.revision:0;
  N(currentRev===input.expectedRevision,'REVISION_CONFLICT');

  let summary='',draft=oldItem?.draft||null;
  if(input.action==='TIMELINE_SAVE_DRAFT'){
   draft=sanitizeTimelineDraft(input.content,idx.itemIds.length+1);
   ensureActiveMediaRefs(get,collectMediaIdsFromTimelineItem(draft));
   summary=(creating?'Criação':'Atualização')+' de rascunho do marco '+draft.year+' — '+draft.title+'.';
  }else if(input.action==='TIMELINE_PUBLISH'){
   const candidate=oldItem.draft||oldItem.publishedSnapshot;N(candidate,'DOMAIN_STATE_INVALID');
   ensureActiveMediaRefs(get,collectMediaIdsFromTimelineItem(candidate));
   const resolved=resolvePublishedTimelineData(o.config.projectId,candidate);
   const nextRev=oldItem.revision+1,ts=F.Timestamp.fromMillis(now);
   P.publicTimeline({sourceRevision:nextRev,data:{id:targetId,schemaVersion:'geapa-public-v2.1',published:true,sanitized:true,year:resolved.year,date:resolved.date||'',title:resolved.title,description:resolved.description,imageUrl:resolved.imageUrl||'',imageMediaId:resolved.imageMediaId||'',imageAlt:resolved.imageAlt||'',order:resolved.order,sourceHash:hash(candidate),updatedAt:ts,revision:nextRev}});
   summary='Publicação do marco histórico '+candidate.year+' — '+candidate.title+'.';
  }else if(input.action==='TIMELINE_UNPUBLISH'){
   N(oldItem.published===true,'DOMAIN_STATE_INVALID');
   summary='Despublicação do marco histórico '+targetId+'.';
  }else{
   N(false,'COMMAND_PAYLOAD_INVALID');
  }
  return {action:input.action,targetId,creating,resourcePath,beforeRevision:currentRev,afterRevision:currentRev+1,summary,draft,documentHash:hash({control:{revision:c.revision,epoch:c.epoch},idx,item:oldItem}),epoch:c.epoch,controlRevision:c.revision,validUntil,publicUpdate:input.action!=='TIMELINE_SAVE_DRAFT'};
 }

 function digest(config,uid,r){return hash({projectId:config.projectId,ownerUid:uid,commandType:TYPE,...r});}

 function status(tx,o,key){
  C.exact(key,['operationId','digest']);N(C.op(key.operationId)&&hex(key.digest),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),r=get('editorialReceipts/'+key.operationId),owner=get('commandExecutorOwners/'+key.operationId);
  if(!r){
   controlAnyEditorial(get,o.config,o.identity,o.clock(),false);
   N(!owner,'RECONCILIATION_REQUIRED');
   return {state:'NOT_ADMITTED',operationId:key.operationId};
  }
  const resPath=r.resourcePath||'canonicalEditorial/pages';
  const {c}=control(get,o.config,o.identity,o.clock(),false,resPath);
  N(r.ownerUid===o.identity.uid&&r.digest===key.digest&&r.projectId===o.config.projectId&&r.executor===c.executor&&r.state==='COMPLETED'&&owner?.digest===r.digest&&owner.ownerUid===r.ownerUid&&owner.executor===r.executor&&owner.commandType===TYPE,'ACCESS_REVOKED');
  return r.result||{state:'COMPLETED',operationId:r.operationId,action:r.action,targetId:r.targetId,revision:r.revisionAfter,published:r.published,hasDraft:r.hasDraft,publicUpdate:r.publicUpdate};
 }

 function appendHistory(get,targetKey,event){
  const versionPath=id=>historyPath('version_'+id);
  const h=get(historyPath(targetKey))||{schemaVersion:'canonical-editorial-history-v1',targetId:targetKey,events:[]};
  N(h.schemaVersion==='canonical-editorial-history-v1'&&Array.isArray(h.events),'SCHEMA_INVALID');
  const events=[...h.events,event];
  const inline=events.filter(e=>Object.hasOwn(e,'snapshot'));
  const writes=inline.map(e=>{
   N(C.op(e.operationId)&&hash(e.snapshot)===e.snapshotHash,'SCHEMA_INVALID');
   const path=versionPath(e.operationId);
   N(!get(path),'OPERATION_CONFLICT');
   return {path,kind:'set',data:{schemaVersion:'canonical-editorial-version-v1',historyTarget:targetKey,event:e}};
  });
  const summaries=events.slice(-100).map(({snapshot,...summary})=>summary);
  writes.push({path:historyPath(targetKey),kind:'set',data:{schemaVersion:'canonical-editorial-history-v1',targetId:targetKey,events:summaries}});
  return writes;
 }

 function reconcileTargetMedia(get,tx,o,targetKey,beforeDraftIds,afterDraftIds,beforePubIds,afterPubIds,historyIds,now,actorPersonId,sourceWrites,projectionWrites,deletes){
  const touched=[...new Set([...beforeDraftIds,...afterDraftIds,...beforePubIds,...afterPubIds,...historyIds])];
  if(!touched.length)return;
  const idx=validateMediaIndex(get(mediaIndexPath));
  if(typeof tx.getAll==='function')tx.getAll(touched.map(mediaDocPath));
  const indexMap=new Map(idx.items.map(it=>[it.id,it]));
  const envTag=envTagOf(o.config.projectId),bucket=bucketOf(o.config.projectId);
  let indexChanged=false;

  for(const id of touched){
   const doc=validateMediaDoc(get(mediaDocPath(id)),id);
   N(doc,'RESOURCE_NOT_FOUND');
   const prevDraft=[...(doc.draftTargets||[])],prevPub=[...(doc.publishedTargets||[])];
   const nextDraftSet=new Set(prevDraft),nextPubSet=new Set(prevPub);
   if(afterDraftIds.includes(id))nextDraftSet.add(targetKey);else nextDraftSet.delete(targetKey);
   if(afterPubIds.includes(id))nextPubSet.add(targetKey);else nextPubSet.delete(targetKey);
   const nextDraft=[...nextDraftSet].sort(),nextPub=[...nextPubSet].sort();
   const nextHistory=Number(doc.historyRefCount||0)+(historyIds.includes(id)?1:0);
   const nextStatus=doc.status==='ARCHIVED'?'ARCHIVED':nextPub.length>0?'PUBLISHED':nextDraft.length>0?'IN_DRAFT':'AVAILABLE';
   const updatedDoc={...doc,revision:doc.revision+1,status:nextStatus,draftTargets:nextDraft,publishedTargets:nextPub,historyRefCount:nextHistory,updatedAt:now,updatedByPersonId:actorPersonId};
   sourceWrites.push({path:mediaDocPath(id),kind:'set',data:updatedDoc});
   indexMap.set(id,summarizeMedia(updatedDoc));
   indexChanged=true;

   if(nextPub.length>0){
    const publicObjectPath='public-editorial/'+envTag+'/'+id;
    projectionWrites.push({path:publicMediaPath(id),kind:'set',data:{schemaVersion:'public-editorial-media-v1',id,environment:envTag,bucket,objectPath:publicObjectPath,mime:doc.mime,size:doc.size,width:doc.width,height:doc.height,sha256:doc.sha256,published:true,sanitized:true,revision:updatedDoc.revision}});
    o.stagePublicMedia?.({mediaId:id,outboxId:doc.outboxId||'',objectName:doc.objectName,publicObjectPath,mime:doc.mime,size:doc.size,sha256:doc.sha256});
   }else if(prevPub.length>0&&nextPub.length===0){
    if(get(publicMediaPath(id)))deletes.push({path:publicMediaPath(id),kind:'delete',data:null});
    o.unpublishPublicMedia?.({mediaId:id,publicObjectPath:'public-editorial/'+envTag+'/'+id});
   }
  }

  if(indexChanged){
   const orderedItems=[...indexMap.values()].sort((a,b)=>(b.createdAt||0)-(a.createdAt||0)||a.id.localeCompare(b.id));
   sourceWrites.push({path:mediaIndexPath,kind:'set',data:{schemaVersion:'canonical-editorial-media-index-v1',revision:idx.revision+1,items:orderedItems,updatedAt:now,updatedByPersonId:actorPersonId}});
  }
 }

 function execute(tx,o,r){
  C.exact(r,['operationId','input','documentHash','epoch','controlRevision','validUntil','digest']);
  N(C.op(r.operationId)&&hex(r.documentHash)&&hex(r.digest),'COMMAND_PAYLOAD_INVALID');
  const {digest:given,...semantic}=r;N(given===digest(o.config,o.identity.uid,semantic),'OPERATION_CONFLICT');
  const get=p=>tx.get(p).data(),now=o.clock();
  if(get('editorialReceipts/'+r.operationId))return status(tx,o,{operationId:r.operationId,digest:r.digest});
  const q=preview(tx,o,r.input,r.operationId),targetRes=q.resourcePath==='canonicalEditorial/pages'&&PAGE_IDS.includes(r.input.pageId)?('canonicalEditorial/'+r.input.pageId):(q.resourcePath==='canonicalEditorial/timeline'&&r.input.itemId?('canonicalEditorial/timeline_'+r.input.itemId):null),{c,auth}=control(get,o.config,o.identity,now,true,q.resourcePath,false,r.input.action,targetRes);
  N(q.documentHash===r.documentHash&&c.epoch===r.epoch&&c.revision===r.controlRevision,'REVISION_CONFLICT');
  N(Number.isSafeInteger(r.validUntil)&&now<r.validUntil&&r.validUntil<=now+60000,'ACCESS_REVOKED');
  for(const prefix of ['commandExecutorOwners','commandRequests','commandReceipts','commandLedger','editorialAudit'])N(!get(prefix+'/'+r.operationId),'OPERATION_CONFLICT');
  const bucket='editorialRate/'+C.hash(o.identity.uid).slice(0,32),rate=get(bucket),start=Math.floor(now/3600000)*3600000,count=rate?.windowStart===start?rate.count:0;
  N(Number.isInteger(count)&&count>=0&&count<c.rateLimit.maxAdmissions,'PILOT_LIMIT_REACHED');

  const actorPersonId=auth.actor.actor.h.id,stamp=F.Timestamp.fromMillis(now);
  const sourceWrites=[],projectionWrites=[],deletes=[];
  let resultPublished=false,resultHasDraft=false,snapshotForHistory=null,extraResult={};

  if(q.action==='MEDIA_UPLOAD_PREPARE'){
   const spec=q.mediaSpec,idx=validateMediaIndex(get(mediaIndexPath));
   if(q.deduplicated){
    const existing=validateMediaDoc(get(mediaDocPath(q.targetId)),q.targetId);
    N(existing&&existing.status!=='ARCHIVED','RESOURCE_NOT_FOUND');
    extraResult={deduplicated:true,media:summarizeMedia(existing),outboxId:null};
   }else{
    N(!get(mediaOutboxPath(r.operationId)),'OPERATION_CONFLICT');
    const envTag=envTagOf(o.config.projectId),bkt=bucketOf(o.config.projectId),pfx=prefixOf(o.config.projectId);
    const outbox={schemaVersion:'canonical-editorial-media-outbox-v1',id:r.operationId,operationId:r.operationId,mediaId:q.targetId,status:'RESERVED',ownerUid:o.identity.uid,actorPersonId,projectId:o.config.projectId,environment:envTag,bucket:bkt,objectName:pfx+'editorial/media/'+q.targetId,thumbObjectName:pfx+'editorial/thumbs/'+q.targetId,publicObjectPath:'public-editorial/'+envTag+'/'+q.targetId,descriptor:{name:spec.name,mime:spec.mime,size:spec.size,sha256:spec.sha256,width:spec.width,height:spec.height},thumbDescriptor:{mime:spec.thumbMime,size:spec.thumbSize,sha256:spec.thumbSha256},altText:spec.altText,sessionUri:null,createdAt:now,expiresAt:Math.min(auth.validUntil,now+3600000),revision:1};
    sourceWrites.push({path:mediaOutboxPath(r.operationId),kind:'set',data:outbox});
    extraResult={deduplicated:false,outboxId:r.operationId,mediaId:q.targetId,media:null};
   }
  }else if(q.action==='MEDIA_ARCHIVE'){
   const idx=validateMediaIndex(get(mediaIndexPath)),old=validateMediaDoc(get(mediaDocPath(q.targetId)),q.targetId);
   const nextMedia={...old,revision:old.revision+1,status:'ARCHIVED',archivedAt:now,archivedByPersonId:actorPersonId,updatedAt:now,updatedByPersonId:actorPersonId};
   sourceWrites.push({path:mediaDocPath(q.targetId),kind:'set',data:nextMedia});
   const nextItems=idx.items.map(it=>it.id===q.targetId?summarizeMedia(nextMedia):it);
   sourceWrites.push({path:mediaIndexPath,kind:'set',data:{schemaVersion:'canonical-editorial-media-index-v1',revision:idx.revision+1,items:nextItems,updatedAt:now,updatedByPersonId:actorPersonId}});
   extraResult={media:summarizeMedia(nextMedia)};
  }else if(!q.action.startsWith('TIMELINE_')){
   const old=validatePageCanonical(get(pagePath(q.targetId)),q.targetId),nextRev=old.revision+1;
   const beforeDraftIds=collectMediaIdsFromSections(old.draft?.sections);
   const beforePubIds=old.published===true?collectMediaIdsFromSections(old.publishedSnapshot?.sections):[];
   let nextDoc,afterDraftIds=beforeDraftIds,afterPubIds=beforePubIds;
   if(q.action==='PAGE_SAVE_DRAFT'){
    const draftObj={...q.draft,sourceHash:hash(q.draft),updatedAt:now,updatedByPersonId:actorPersonId};
    // PERM-01: Any edit after approval invalidates prior draftApproval, requiring fresh approval by DIRETOR_COMUNICACAO.
    nextDoc={schemaVersion:'canonical-editorial-page-v1',id:q.targetId,revision:nextRev,draftRevision:nextRev,publishedRevision:old.publishedRevision||0,hasDraft:true,published:old.published===true,draft:draftObj,draftApproval:null,draftEditedByDelegated:Boolean(auth.delegatedEditorialGrant||old.draftEditedByDelegated),publishedSnapshot:old.publishedSnapshot||null,updatedAt:now,updatedByPersonId:actorPersonId};
    afterDraftIds=collectMediaIdsFromSections(draftObj.sections);
    resultPublished=nextDoc.published;resultHasDraft=true;snapshotForHistory=draftObj;
   }else if(q.action==='PAGE_APPROVE_DRAFT'){
    const approval={draftSourceHash:old.draft.sourceHash,approvedByPersonId:actorPersonId,approvedByRole:'DIRETOR_COMUNICACAO',approvedAt:now,operationId:r.operationId};
    nextDoc={...old,revision:nextRev,draftApproval:approval,updatedAt:now,updatedByPersonId:actorPersonId};
    resultPublished=old.published===true;resultHasDraft=true;snapshotForHistory={draftApproval:approval};
   }else if(q.action==='PAGE_PUBLISH'){
    const base=old.draft||old.publishedSnapshot;
    const rawPub=base.sections.filter(s=>s.published===true);
    const pubSections=resolvePublishedSections(o.config.projectId,rawPub);
    const pubSource={id:q.targetId,schemaVersion:'geapa-public-v2.1',published:true,sanitized:true,title:base.title,subtitle:base.subtitle||'',sections:pubSections,sourceHash:hash(base),sourceUpdatedAt:stamp,updatedAt:stamp,revision:nextRev};
    const proj=P.publicPages({sourceRevision:nextRev,data:pubSource});
    const pubSnapshot={title:proj.dto.title,subtitle:proj.dto.subtitle,sections:proj.dto.sections,sourceHash:proj.dto.sourceHash,revision:nextRev,updatedAt:now,updatedByPersonId:actorPersonId};
    nextDoc={schemaVersion:'canonical-editorial-page-v1',id:q.targetId,revision:nextRev,draftRevision:old.draftRevision||nextRev,publishedRevision:nextRev,hasDraft:false,published:true,draft:old.draft||pubSnapshot,publishedSnapshot:pubSnapshot,updatedAt:now,updatedByPersonId:actorPersonId};
    afterDraftIds=collectMediaIdsFromSections(nextDoc.draft?.sections);
    afterPubIds=collectMediaIdsFromSections(pubSnapshot.sections);
    projectionWrites.push({path:'publicPages/'+q.targetId,kind:'set',data:proj.dto});
    resultPublished=true;resultHasDraft=false;snapshotForHistory=pubSnapshot;
   }else{
    nextDoc={schemaVersion:'canonical-editorial-page-v1',id:q.targetId,revision:nextRev,draftRevision:old.draftRevision||old.revision,publishedRevision:0,hasDraft:true,published:false,draft:old.draft||old.publishedSnapshot,publishedSnapshot:null,updatedAt:now,updatedByPersonId:actorPersonId};
    deletes.push({path:'publicPages/'+q.targetId,kind:'delete',data:null});
    afterDraftIds=collectMediaIdsFromSections(nextDoc.draft?.sections);
    afterPubIds=[];
    resultPublished=false;resultHasDraft=true;snapshotForHistory={unpublishedRevision:old.publishedRevision};
   }
   const historyMediaIds=collectMediaIdsFromSections(snapshotForHistory?.sections);
   reconcileTargetMedia(get,tx,o,'page:'+q.targetId,beforeDraftIds,afterDraftIds,beforePubIds,afterPubIds,historyMediaIds,now,actorPersonId,sourceWrites,projectionWrites,deletes);
   sourceWrites.push({path:pagePath(q.targetId),kind:'set',data:nextDoc});
   sourceWrites.push(...appendHistory(get,q.targetId,{operationId:r.operationId,action:q.action,targetId:q.targetId,revisionBefore:old.revision,revisionAfter:nextRev,actorPersonId,actorUid:o.identity.uid,at:now,summary:q.summary,snapshotHash:hash(snapshotForHistory),snapshot:snapshotForHistory}));
  }else if(q.action==='TIMELINE_REORDER'){
   const idx=validateTimelineIndex(get(timelineIndexPath)),nextIdxRev=idx.revision+1;
   q.itemIds.forEach((id,position)=>{
    const item=validateTimelineItemCanonical(get(timelineItemPath(id)),id),nextItemRev=item.revision+1,order=position+1;
    const nextDraft=item.draft?{...item.draft,order,updatedAt:now,updatedByPersonId:actorPersonId}:null;
    let nextPub=item.publishedSnapshot?{...item.publishedSnapshot,order,revision:nextItemRev,updatedAt:now,updatedByPersonId:actorPersonId}:null;
    if(item.published===true&&nextPub){
     const resolved=resolvePublishedTimelineData(o.config.projectId,nextPub);
     const proj=P.publicTimeline({sourceRevision:nextItemRev,data:{id,schemaVersion:'geapa-public-v2.1',published:true,sanitized:true,year:resolved.year,date:resolved.date||'',title:resolved.title,description:resolved.description,imageUrl:resolved.imageUrl||'',imageMediaId:resolved.imageMediaId||'',imageAlt:resolved.imageAlt||'',order,sourceHash:resolved.sourceHash||hash(resolved),updatedAt:stamp,revision:nextItemRev}});
     projectionWrites.push({path:'publicTimeline/'+id,kind:'set',data:proj.dto});
     nextPub={...resolved,order,revision:nextItemRev};
    }
    sourceWrites.push({path:timelineItemPath(id),kind:'set',data:{...item,revision:nextItemRev,publishedRevision:item.published===true?nextItemRev:item.publishedRevision,draft:nextDraft,publishedSnapshot:nextPub,updatedAt:now,updatedByPersonId:actorPersonId}});
   });
   sourceWrites.push({path:timelineIndexPath,kind:'set',data:{schemaVersion:'canonical-editorial-timeline-index-v1',revision:nextIdxRev,itemIds:q.itemIds,updatedAt:now,updatedByPersonId:actorPersonId}});
   snapshotForHistory={itemIds:q.itemIds};
   sourceWrites.push(...appendHistory(get,'timeline',{operationId:r.operationId,action:q.action,targetId:'timeline',revisionBefore:idx.revision,revisionAfter:nextIdxRev,actorPersonId,actorUid:o.identity.uid,at:now,summary:q.summary,snapshotHash:hash(snapshotForHistory),snapshot:snapshotForHistory}));
  }else{
   const idx=validateTimelineIndex(get(timelineIndexPath));
   const old=q.creating?null:validateTimelineItemCanonical(get(timelineItemPath(q.targetId)),q.targetId);
   const oldRev=old?old.revision:0,nextRev=oldRev+1;
   const beforeDraftIds=collectMediaIdsFromTimelineItem(old?.draft);
   const beforePubIds=old?.published===true?collectMediaIdsFromTimelineItem(old.publishedSnapshot):[];
   let nextDoc,afterDraftIds=beforeDraftIds,afterPubIds=beforePubIds;
   if(q.action==='TIMELINE_SAVE_DRAFT'){
    const draftObj={...q.draft,sourceHash:hash(q.draft),updatedAt:now,updatedByPersonId:actorPersonId};
    nextDoc={schemaVersion:'canonical-editorial-timeline-item-v1',id:q.targetId,revision:nextRev,draftRevision:nextRev,publishedRevision:old?.publishedRevision||0,hasDraft:true,published:old?.published===true,draft:draftObj,publishedSnapshot:old?.publishedSnapshot||null,updatedAt:now,updatedByPersonId:actorPersonId};
    if(q.creating){
     sourceWrites.push({path:timelineIndexPath,kind:'set',data:{schemaVersion:'canonical-editorial-timeline-index-v1',revision:idx.revision+1,itemIds:[...idx.itemIds,q.targetId],updatedAt:now,updatedByPersonId:actorPersonId}});
    }
    afterDraftIds=collectMediaIdsFromTimelineItem(draftObj);
    resultPublished=nextDoc.published;resultHasDraft=true;snapshotForHistory=draftObj;
   }else if(q.action==='TIMELINE_PUBLISH'){
    const base=old.draft||old.publishedSnapshot;
    const resolved=resolvePublishedTimelineData(o.config.projectId,base);
    const pubSource={id:q.targetId,schemaVersion:'geapa-public-v2.1',published:true,sanitized:true,year:resolved.year,date:resolved.date||'',title:resolved.title,description:resolved.description,imageUrl:resolved.imageUrl||'',imageMediaId:resolved.imageMediaId||'',imageAlt:resolved.imageAlt||'',order:resolved.order,sourceHash:hash(base),updatedAt:stamp,revision:nextRev};
    const proj=P.publicTimeline({sourceRevision:nextRev,data:pubSource});
    const pubSnapshot={year:proj.dto.year,date:proj.dto.date,title:proj.dto.title,description:proj.dto.description,imageUrl:proj.dto.imageUrl,imageMediaId:proj.dto.imageMediaId||'',imageAlt:proj.dto.imageAlt||'',order:proj.dto.order,sourceHash:proj.dto.sourceHash,revision:nextRev,updatedAt:now,updatedByPersonId:actorPersonId};
    nextDoc={schemaVersion:'canonical-editorial-timeline-item-v1',id:q.targetId,revision:nextRev,draftRevision:old.draftRevision||nextRev,publishedRevision:nextRev,hasDraft:false,published:true,draft:old.draft||pubSnapshot,publishedSnapshot:pubSnapshot,updatedAt:now,updatedByPersonId:actorPersonId};
    afterDraftIds=collectMediaIdsFromTimelineItem(nextDoc.draft);
    afterPubIds=collectMediaIdsFromTimelineItem(pubSnapshot);
    projectionWrites.push({path:'publicTimeline/'+q.targetId,kind:'set',data:proj.dto});
    resultPublished=true;resultHasDraft=false;snapshotForHistory=pubSnapshot;
   }else if(q.action==='TIMELINE_UNPUBLISH'){
    nextDoc={schemaVersion:'canonical-editorial-timeline-item-v1',id:q.targetId,revision:nextRev,draftRevision:old.draftRevision||old.revision,publishedRevision:0,hasDraft:true,published:false,draft:old.draft||old.publishedSnapshot,publishedSnapshot:null,updatedAt:now,updatedByPersonId:actorPersonId};
    deletes.push({path:'publicTimeline/'+q.targetId,kind:'delete',data:null});
    afterDraftIds=collectMediaIdsFromTimelineItem(nextDoc.draft);
    afterPubIds=[];
    resultPublished=false;resultHasDraft=true;snapshotForHistory={unpublishedRevision:old.publishedRevision};
   }else{
    N(false,'COMMAND_PAYLOAD_INVALID');
   }
   const historyMediaIds=collectMediaIdsFromTimelineItem(snapshotForHistory);
   reconcileTargetMedia(get,tx,o,'timeline:'+q.targetId,beforeDraftIds,afterDraftIds,beforePubIds,afterPubIds,historyMediaIds,now,actorPersonId,sourceWrites,projectionWrites,deletes);
   sourceWrites.push({path:timelineItemPath(q.targetId),kind:'set',data:nextDoc});
   sourceWrites.push(...appendHistory(get,'timeline',{operationId:r.operationId,action:q.action,targetId:q.targetId,revisionBefore:oldRev,revisionAfter:nextRev,actorPersonId,actorUid:o.identity.uid,at:now,summary:q.summary,snapshotHash:hash(snapshotForHistory),snapshot:snapshotForHistory}));
  }

  const result={state:'COMPLETED',operationId:r.operationId,action:q.action,targetId:q.targetId,revision:q.afterRevision,published:resultPublished,hasDraft:resultHasDraft,publicUpdate:q.publicUpdate,...extraResult};
  const receipt={schemaVersion:'editorial-receipt-v1',projectId:o.config.projectId,operationId:r.operationId,ownerUid:o.identity.uid,actorPersonId,executor:c.executor,epoch:c.epoch,commandType:TYPE,action:q.action,resourcePath:q.resourcePath,targetId:q.targetId,digest:r.digest,revisionBefore:q.beforeRevision,revisionAfter:q.afterRevision,published:resultPublished,hasDraft:resultHasDraft,publicUpdate:q.publicUpdate,result,state:'COMPLETED',at:now};
  const grantRef=auth.delegatedEditorialGrant?{id:auth.delegatedEditorialGrant.grant.id,revision:auth.delegatedEditorialGrant.grant.revision,grantKind:auth.delegatedEditorialGrant.grant.grantKind,grantorPersonId:auth.delegatedEditorialGrant.grant.grantorPersonId,grantorFunctionId:auth.delegatedEditorialGrant.grant.grantorFunctionId}:null;
  const grantConsumeWrite=auth.delegatedEditorialGrant?.grant.singleUse===true?{path:'memberExplicitGrants/'+auth.delegatedEditorialGrant.grant.id,kind:'set',data:{...F.decode(F.encode(auth.delegatedEditorialGrant.grant)),revision:auth.delegatedEditorialGrant.grant.revision+1,singleUseConsumedAt:now,singleUseOperationId:r.operationId}}:null;
  if(grantConsumeWrite&&typeof o.sealGrantConsumeWrite==='function')o.sealGrantConsumeWrite(grantConsumeWrite);
  const technicalWrites=[
   {path:bucket,kind:'set',data:{windowStart:start,count:count+1}},
   {path:'commandExecutorOwners/'+r.operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'PUBLIC_CONTENT_MANAGE',operationId:r.operationId,commandType:TYPE,activityId:q.resourcePath,ownerUid:o.identity.uid,digest:r.digest,executor:c.executor,epoch:c.epoch,createdAt:stamp}},
   {path:'editorialReceipts/'+r.operationId,kind:'set',data:receipt},
   {path:'editorialAudit/'+r.operationId,kind:'set',data:{...receipt,summary:q.summary,policyRefs:auth.policies.map(p=>({id:p.id,revision:p.revision})),...(grantRef?{grantRef}:{})}},
   ...(grantConsumeWrite?[grantConsumeWrite]:[])
  ];
  const plan={kind:'PUBLIC_EDITORIAL',aggregateId:q.targetId,sourceWrites,headWrites:[],claimWrites:[],projectionWrites,technicalWrites,deletes};
  return T.applyMutationPlan(tx,T.finalize(tx,plan,result,now,Math.min(auth.validUntil,r.validUntil)),o.clock());
 }

 function completeMediaUpload(tx,o,args){
  C.exact(args,['operationId','outboxId','observed']);
  N(C.op(args.operationId)&&C.op(args.outboxId),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=o.clock();
  const {c,auth,resourcePath}=controlAnyEditorial(get,o.config,o.identity,now,true);
  const existingReceipt=get('editorialReceipts/'+args.operationId);
  if(existingReceipt){
   N(existingReceipt.ownerUid===o.identity.uid&&existingReceipt.projectId===o.config.projectId&&existingReceipt.executor===c.executor,'ACCESS_REVOKED');
   return existingReceipt.result;
  }
  const out=get(mediaOutboxPath(args.outboxId));
  N(out?.schemaVersion==='canonical-editorial-media-outbox-v1'&&out.ownerUid===o.identity.uid&&out.projectId===o.config.projectId,'AUTHORIZATION_DENIED');
  if(out.status==='COMPLETED'){
   const m=validateMediaDoc(get(mediaDocPath(out.mediaId)),out.mediaId);
   N(m,'RESOURCE_NOT_FOUND');
   return {state:'COMPLETED',action:'MEDIA_UPLOAD_COMPLETE',media:summarizeMedia(m)};
  }
  N(out.status==='RESERVED'&&now<=out.expiresAt,'DOMAIN_STATE_INVALID');
  for(const prefix of ['commandExecutorOwners','commandRequests','commandReceipts','commandLedger','editorialAudit'])N(!get(prefix+'/'+args.operationId),'OPERATION_CONFLICT');
  const obs=args.observed||{};
  N(obs.sha256===out.descriptor.sha256&&obs.size===out.descriptor.size&&obs.mime===out.descriptor.mime&&obs.width===out.descriptor.width&&obs.height===out.descriptor.height,'UNRESOLVED_DEPENDENCY');
  assertMediaDimensions(get,obs.size,obs.width,obs.height);
  const idx=validateMediaIndex(get(mediaIndexPath));
  N(!get(mediaDocPath(out.mediaId)),'OPERATION_CONFLICT');
  const actorPersonId=auth.actor.actor.h.id,stamp=F.Timestamp.fromMillis(now);
  const nextOutbox={...out,revision:out.revision+1,status:'COMPLETED',completedAt:now,generation:obs.generation||null};
  const mediaDoc={schemaVersion:'canonical-editorial-media-v1',id:out.mediaId,revision:1,projectId:o.config.projectId,environment:out.environment,bucket:out.bucket,objectName:out.objectName,thumbObjectName:out.thumbObjectName,publicObjectPath:out.publicObjectPath,name:out.descriptor.name,mime:out.descriptor.mime,size:out.descriptor.size,sha256:out.descriptor.sha256,width:out.descriptor.width,height:out.descriptor.height,thumbMime:out.thumbDescriptor.mime,thumbSize:out.thumbDescriptor.size,thumbSha256:out.thumbDescriptor.sha256,altText:out.altText||'',status:'AVAILABLE',draftTargets:[],publishedTargets:[],historyRefCount:0,generation:obs.generation||null,createdAt:now,updatedAt:now,createdByPersonId:actorPersonId,updatedByPersonId:actorPersonId,outboxId:out.id};
  const nextItems=[summarizeMedia(mediaDoc),...idx.items.filter(x=>x.id!==mediaDoc.id)];
  const sourceWrites=[
   {path:mediaOutboxPath(args.outboxId),kind:'set',data:nextOutbox},
   {path:mediaDocPath(mediaDoc.id),kind:'set',data:mediaDoc},
   {path:mediaIndexPath,kind:'set',data:{schemaVersion:'canonical-editorial-media-index-v1',revision:idx.revision+1,items:nextItems,updatedAt:now,updatedByPersonId:actorPersonId}}
  ];
  const result={state:'COMPLETED',operationId:args.operationId,action:'MEDIA_UPLOAD_COMPLETE',targetId:mediaDoc.id,revision:1,media:summarizeMedia(mediaDoc),publicUpdate:false};
  const digestVal=hash({projectId:o.config.projectId,ownerUid:o.identity.uid,commandType:TYPE,operationId:args.operationId,mediaId:mediaDoc.id});
  const receipt={schemaVersion:'editorial-receipt-v1',projectId:o.config.projectId,operationId:args.operationId,ownerUid:o.identity.uid,actorPersonId,executor:c.executor,epoch:c.epoch,commandType:TYPE,action:'MEDIA_UPLOAD_COMPLETE',resourcePath,targetId:mediaDoc.id,digest:digestVal,revisionBefore:0,revisionAfter:1,published:false,hasDraft:false,publicUpdate:false,result,state:'COMPLETED',at:now};
  const technicalWrites=[
   {path:'commandExecutorOwners/'+args.operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'PUBLIC_CONTENT_MANAGE',operationId:args.operationId,commandType:TYPE,activityId:'canonicalEditorialMedia/'+mediaDoc.id,ownerUid:o.identity.uid,digest:digestVal,executor:c.executor,epoch:c.epoch,createdAt:stamp}},
   {path:'editorialReceipts/'+args.operationId,kind:'set',data:receipt},
   {path:'editorialAudit/'+args.operationId,kind:'set',data:{...receipt,summary:'Envio confirmado de mídia editorial '+mediaDoc.name+'.',policyRefs:auth.policies.map(p=>({id:p.id,revision:p.revision}))}}
  ];
  const plan={kind:'PUBLIC_EDITORIAL',aggregateId:mediaDoc.id,sourceWrites,headWrites:[],claimWrites:[],projectionWrites:[],technicalWrites,deletes:[]};
  return T.applyMutationPlan(tx,T.finalize(tx,plan,result,now,auth.validUntil),o.clock());
 }

 function authorizeMediaAsset(get,o,q){
  N(q&&typeof q==='object'&&!Array.isArray(q),'COMMAND_PAYLOAD_INVALID');
  C.exact(q,['mediaId','kind']);
  N(mediaIdOk(q.mediaId)&&['thumb','master'].includes(q.kind),'COMMAND_PAYLOAD_INVALID');
  const now=o.clock();
  controlAnyEditorial(get,o.config,o.identity,now,true,true);
  const m=validateMediaDoc(get(mediaDocPath(q.mediaId)),q.mediaId);
  N(m&&m.status!=='ARCHIVED','RESOURCE_NOT_FOUND');
  const isThumb=q.kind==='thumb';
  return {mediaId:m.id,outboxId:m.outboxId||'',kind:q.kind,bucket:m.bucket,objectName:isThumb?m.thumbObjectName:m.objectName,mime:isThumb?m.thumbMime:m.mime,size:isThumb?m.thumbSize:m.size,sha256:isThumb?m.thumbSha256:m.sha256,name:m.name};
 }

 function buildPageActions(page,ctrl,ctx){
  const hasDraft=!!(page&&page.hasDraft&&page.draft&&page.draft.sourceHash);
  const hasPublished=!!(page&&page.published===true);
  const requiresDraftApproval=!!(ctrl&&ctrl.requireDraftApprovalForDelegated===true&&page&&page.draftEditedByDelegated===true&&hasDraft);
  const isDraftApproved=!!(hasDraft&&page.draftApproval&&page.draftApproval.draftSourceHash===page.draft.sourceHash&&page.draftApproval.approvedByRole==='DIRETOR_COMUNICACAO');
  const canSaveDraft=!!ctx.canManagePages;
  const canApproveDraft=!!(!ctx.delegatedAdvisorOnly&&ctx.canApproveDrafts&&requiresDraftApproval&&hasDraft&&!isDraftApproved);
  const canPublish=!!(!ctx.delegatedAdvisorOnly&&ctx.canPublishPages&&(hasDraft||hasPublished)&&(!requiresDraftApproval||isDraftApproved));
  const canUnpublish=!!(!ctx.delegatedAdvisorOnly&&ctx.canPublishPages&&hasPublished);
  return {requiresDraftApproval,isDraftApproved,canSaveDraft,canApproveDraft,canPublish,canUnpublish};
 }

 function readView(options,params){
  N(params&&typeof params==='object'&&!Array.isArray(params),'COMMAND_PAYLOAD_INVALID');
  const version=Object.hasOwn(params,'operationId');
  const isLibrary=params?.view==='mediaLibrary';
  C.exact(params,version?['operationId','historyTarget']:isLibrary?['view',...(Object.hasOwn(params,'query')?['query']:[]),...(Object.hasOwn(params,'statusFilter')?['statusFilter']:[]),...(Object.hasOwn(params,'page')?['page']:[])]:[]);
  if(version)N(C.op(params.operationId)&&['home','about','timeline'].includes(params.historyTarget),'COMMAND_PAYLOAD_INVALID');
  return F.connect(options.config).transaction(tx=>{
   const get=p=>tx.get(p).data(),now=(options.clock||Date.now)();
   if(version){
    const target=params.historyTarget,resource=target==='timeline'?'timeline':'pages';
    control(get,options.config,options.identity,now,true,'canonicalEditorial/'+resource,true);
    const saved=get(historyPath('version_'+params.operationId));
    const event=saved?.historyTarget===target?saved.event:get(historyPath(target))?.events.find(e=>e.operationId===params.operationId);
    N(event?.operationId===params.operationId&&Object.hasOwn(event,'snapshot'),'RESOURCE_NOT_FOUND');
    return {ok:true,data:{snapshot:event.snapshot}};
   }
   if(isLibrary){
    const {auth}=controlAnyEditorial(get,options.config,options.identity,now,true,true);
    const PG=f4Pagination_();
    const cfg=PM.editorialMediaConfig(get);
    const canonicalPageSize=PG.enforceCanonicalPageSize(undefined,cfg.libraryPageSize,[6,8,12,16],8);
    const normalizedQuery=PG.normalizeTextQuery(params.query??'');
    const statusFilter=String(params.statusFilter||'ALL');
    N(['ALL','AVAILABLE','IN_DRAFT','PUBLISHED'].includes(statusFilter),'VALIDATION_ERROR');
    const requestedPage=params.page===undefined?1:Number(params.page);
    N(Number.isInteger(requestedPage)&&requestedPage>=1&&requestedPage<=200,'VALIDATION_ERROR');
    const idx=validateMediaIndex(get(mediaIndexPath));
    const filtered=idx.items.filter(it=>{
     if(it.status==='ARCHIVED')return false;
     if(statusFilter!=='ALL'&&it.status!==statusFilter)return false;
     if(!normalizedQuery)return true;
     return PG.normalizeSearchText((it.name||'')+' '+(it.altText||'')+' '+(it.id||'')).includes(normalizedQuery);
    });
    const total=filtered.length,pages=Math.max(1,Math.ceil(total/canonicalPageSize)),page=Math.min(requestedPage,pages);
    const start=(page-1)*canonicalPageSize;
    return {ok:true,data:{schemaVersion:'editorial-media-library-v1',indexRevision:idx.revision,items:filtered.slice(start,start+canonicalPageSize),total,page,pages,pageSize:canonicalPageSize,statusFilter,query:params.query||'',mediaConfig:cfg,validUntil:auth.validUntil}};
   }
   let authPages=null,authTimeline=null,c=null;
   const allowDelegatedFallback=get(CONTROL)?.delegatedGrantsEnabled===true;
   try{const r=control(get,options.config,options.identity,now,true,'canonicalEditorial/pages',true);authPages=r.auth;c=r.c;}catch(e){if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED',...(allowDelegatedFallback?['ACCESS_REVOKED']:[])].includes(e.code))throw e;}
   try{const r=control(get,options.config,options.identity,now,true,'canonicalEditorial/timeline',true);authTimeline=r.auth;c=c||r.c;}catch(e){if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED',...(allowDelegatedFallback?['ACCESS_REVOKED']:[])].includes(e.code))throw e;}
   // PERM-01: Delegated advisor draft-only view — returns ONLY assigned page(s), never timeline/unassigned/publish.
   if(!authPages&&!authTimeline){
    const rawCtrl=get(CONTROL);
    if(rawCtrl?.delegatedGrantsEnabled===true&&rawCtrl.enabled===true&&f4ServiceAvailability_().live(rawCtrl,now)){
     const actor=f4MemberAuthz_().identify(get,options.identity.uid,now);
     const assignedPageIds=[];
     let minExp=Infinity;
     for(const id of PAGE_IDS){
      try{
       const dg=resolveDelegatedEditorialGrant(get,actor,'canonicalEditorial/'+id,now);
       if(dg&&dg.eval?.authorized===true){
        assignedPageIds.push(id);
        minExp=Math.min(minExp,dg.eval.expiresAt||Infinity);
       }
      }catch(_err){}
     }
     if(assignedPageIds.length>0){
      const pages={};
      const mediaRefs={};
      const referencedIds=new Set();
      for(const id of assignedPageIds){
       pages[id]=validatePageCanonical(get(pagePath(id)),id);
       for(const mid of collectMediaIdsFromSections(pages[id]?.draft?.sections))referencedIds.add(mid);
       for(const mid of collectMediaIdsFromSections(pages[id]?.publishedSnapshot?.sections))referencedIds.add(mid);
      }
      if(referencedIds.size){
       const idx=validateMediaIndex(get(mediaIndexPath));
       for(const it of idx.items)if(referencedIds.has(it.id))mediaRefs[it.id]=it;
      }
      const mediaConfig=PM.editorialMediaConfig(get);
      const validUntil=Math.min(f4ServiceAvailability_().bound(rawCtrl,now+60000),options.identity.expiresAt,minExp);
      const pageActions={};
      for(const id of Object.keys(pages))pageActions[id]=buildPageActions(pages[id],rawCtrl,{canManagePages:true,canPublishPages:false,canApproveDrafts:false,delegatedAdvisorOnly:true});
      return {ok:true,data:{schemaVersion:'editorial-admin-view-v1',controlRevision:rawCtrl.revision,epoch:rawCtrl.epoch,canManagePages:true,canManageTimeline:false,canPublishPages:false,canApproveDrafts:false,delegatedAdvisorOnly:true,requireDraftApprovalForDelegated:rawCtrl.requireDraftApprovalForDelegated===true,pageActions,assignedPageIds,pages,timeline:{revision:0,items:[]},history:{home:[],about:[],timeline:[]},mediaConfig,mediaRefs,validUntil}};
     }
    }
   }
   N(authPages||authTimeline,'AUTHORIZATION_DENIED');
   const canManagePages=!!authPages,canManageTimeline=!!authTimeline;
   const actorFns=authPages?.actor?.derived?.currentFunctions||authTimeline?.actor?.derived?.currentFunctions||[];
   const hasDirectorRole=actorFns.some(f=>f.group==='DIRETORIA');
   const onlyAdvisorPol=authPages&&authPages.policies.length>0&&authPages.policies.every(p=>p.actorSelector?.group==='ASSESSORIA');
   const canPublishPages=canManagePages&&!(c.blockAdvisorDirectPublish===true&&!hasDirectorRole&&onlyAdvisorPol);
   const canApproveDrafts=canManagePages&&actorFns.some(f=>f.roleKey==='DIRETOR_COMUNICACAO');
   const validUntil=Math.min(f4ServiceAvailability_().bound(c,now+60000),options.identity.expiresAt,authPages?.validUntil??Infinity,authTimeline?.validUntil??Infinity);
   const pages={};
   if(canManagePages){
    for(const id of PAGE_IDS)pages[id]=validatePageCanonical(get(pagePath(id)),id);
   }
   let timeline={revision:0,items:[]};
   if(canManageTimeline){
    const idx=validateTimelineIndex(get(timelineIndexPath));
    if(idx.itemIds.length&&typeof tx.getAll==='function')tx.getAll(idx.itemIds.map(timelineItemPath));
    const items=idx.itemIds.map(id=>validateTimelineItemCanonical(get(timelineItemPath(id)),id)).filter(Boolean);
    timeline={revision:idx.revision,items};
   }
   const history={home:[],about:[],timeline:[]};
   if(canManagePages){
    for(const id of PAGE_IDS){const h=get(historyPath(id));if(h){N(h.schemaVersion==='canonical-editorial-history-v1'&&Array.isArray(h.events),'SCHEMA_INVALID');history[id]=[...h.events].reverse();}}
   }
   if(canManageTimeline){
    const h=get(historyPath('timeline'));if(h){N(h.schemaVersion==='canonical-editorial-history-v1'&&Array.isArray(h.events),'SCHEMA_INVALID');history.timeline=[...h.events].reverse();}
   }
   const referencedIds=new Set();
   for(const id of PAGE_IDS){
    for(const mid of collectMediaIdsFromSections(pages[id]?.draft?.sections))referencedIds.add(mid);
    for(const mid of collectMediaIdsFromSections(pages[id]?.publishedSnapshot?.sections))referencedIds.add(mid);
   }
   for(const item of timeline.items){
    for(const mid of collectMediaIdsFromTimelineItem(item.draft))referencedIds.add(mid);
    for(const mid of collectMediaIdsFromTimelineItem(item.publishedSnapshot))referencedIds.add(mid);
   }
   const mediaRefs={};
   if(referencedIds.size){
    const idx=validateMediaIndex(get(mediaIndexPath));
    for(const it of idx.items)if(referencedIds.has(it.id))mediaRefs[it.id]=it;
   }
   const mediaConfig=PM.editorialMediaConfig(get);
   const pageActions={};
   for(const id of Object.keys(pages))pageActions[id]=buildPageActions(pages[id],c,{canManagePages,canPublishPages,canApproveDrafts,delegatedAdvisorOnly:false});
   return {ok:true,data:{schemaVersion:'editorial-admin-view-v1',controlRevision:c.revision,epoch:c.epoch,canManagePages,canManageTimeline,canPublishPages,canApproveDrafts,delegatedAdvisorOnly:false,requireDraftApprovalForDelegated:c.requireDraftApprovalForDelegated===true,pageActions,assignedPageIds:canManagePages?PAGE_IDS.slice():[],pages,timeline,history,mediaConfig,mediaRefs,validUntil}};
  });
 }

 function delegatedRouteAccess(get,identity,now){
  const c=get(CONTROL);
  if(!(c?.schemaVersion==='editorial-control-v1'&&c.enabled===true&&c.projectId===f4ExecutionEnvironment_().project&&f4ServiceAvailability_().live(c,now)&&c.delegatedGrantsEnabled===true))return {allowed:false};
  let actor;
  try{actor=f4MemberAuthz_().identify(get,identity.uid,now);}catch{return {allowed:false};}
  const assignedPageIds=[];
  let minExp=Infinity;
  for(const id of PAGE_IDS){
   try{
    const dg=resolveDelegatedEditorialGrant(get,actor,'canonicalEditorial/'+id,now);
    if(dg&&dg.eval?.authorized===true){
     assignedPageIds.push(id);
     minExp=Math.min(minExp,dg.eval.expiresAt||Infinity);
    }
   }catch{}
  }
  if(!assignedPageIds.length)return {allowed:false};
  const validUntil=Math.min(f4ServiceAvailability_().bound(c,now+60000),identity.expiresAt,minExp);
  return {allowed:true,actor,assignedPageIds,validUntil};
 }

 return {control,controlAnyEditorial,delegatedRouteAccess,preview,execute,status,digest,readView,completeMediaUpload,authorizeMediaAsset,CONTROL,TYPE,CAP,PAGE_IDS,ACTIONS};
}

function f4EditorialRead_(options,params){
 return f4EditorialCommands_().readView(options,params);
}
