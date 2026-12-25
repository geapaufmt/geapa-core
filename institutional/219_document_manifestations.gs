// Canonical Institutional Document Manifestations & Proportional Access Gate (Etapa 3C)
// Single Core authority for applicability, version binding, idempotent recording,
// editorial-vs-material succession, consent revocation, and proportional gating.
// Keeps operational policy count untouched (zero additions to memberOperationalConfig/portal.policyIds)
// and remains completely inert until institutionalManifestationControl/current is enabled.

function f4DocumentManifestations_(){
 const C=f4Core_(),F=f4Firestore_(),N=f4MemberAuthzContracts_().need,Cal=f4NormBusinessCalendar_();
 const M=f4InstitutionalNormManagement_(),Cat=f4InstitutionalDocumentCatalog_();
 const clone=v=>F.decode(F.encode(v)),hash=v=>C.hash(F.encode(v));
 const CONTROL='institutionalManifestationControl/current';
 const INDEX='memberDocumentManifestationIndexes';
 const RECORDS='memberDocumentManifestations';
 const DECISION_VALUES=['CONFIRM','DECLINE','DEFER','REVOKE'];
 const TERMINAL_RECORD_DECISIONS=new Set(['CONFIRM','DECLINE','REVOKE']);

 function validateControl(c,config,now,allowDisabled){
  if(!c){
   if(allowDisabled)return null;
   N(false,'PILOT_DISABLED');
  }
  const ok=c.schemaVersion==='institutional-manifestation-control-v1'&&
   c.projectId===config.projectId&&
   c.executor===f4CommandExecutorId_()&&
   typeof c.enabled==='boolean'&&
   typeof c.blockingEnforced==='boolean'&&
   (!Object.hasOwn(c,'presentationPublicAvailabilityEnabled')||typeof c.presentationPublicAvailabilityEnabled==='boolean')&&
   c.appCheck&&c.appCheck.mode==='REQUIRED'&&
   Array.isArray(c.appCheck.appIds);
  if(!ok){
   if(allowDisabled)return null;
   N(false,'PILOT_DISABLED');
  }
  if(c.enabled!==true){
   if(allowDisabled)return null;
   N(false,'PILOT_DISABLED');
  }
  if(c.expiresAt!==undefined&&c.expiresAt!==null){
   const exp=C.ms(c.expiresAt);
   if(!Number.isFinite(exp)||now>=exp){
    if(allowDisabled)return null;
    N(false,'PILOT_DISABLED');
   }
  }
  const windowMs=Number.isSafeInteger(c.rateLimit?.windowMs)&&c.rateLimit.windowMs>=60000?c.rateLimit.windowMs:3600000;
  const maxAdmissions=Number.isSafeInteger(c.rateLimit?.maxAdmissions)&&c.rateLimit.maxAdmissions>=1&&c.rateLimit.maxAdmissions<=200?c.rateLimit.maxAdmissions:40;
  return {...c,presentationPublicAvailabilityEnabled:c.presentationPublicAvailabilityEnabled===true,rateLimit:{windowMs,maxAdmissions}};
 }

 function hasActiveInstitutionalRelation(rel,todayDate){
  if(!rel)return false;
  if(rel.active===true)return true;
  if(!Array.isArray(rel.records))return false;
  return rel.records.some(r=>(!r.startDate||r.startDate<=todayDate)&&(!r.endDate||todayDate<=r.endDate));
 }

 function isCanonicalDirector(get,pid,now,memCtrl){
  try{
   const ctrl=memCtrl||f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
   if(!ctrl||ctrl.mode!=='CANONICAL')return false;
   const h=get('memberAggregateHeads/'+pid);
   if(!h||!Array.isArray(h.paths)||!h.paths.some(p=>p.startsWith('memberFunctions/')))return false;
   const actor=f4MemberAuthz_().load(get,pid,ctrl);
   const derived=actor.M.derive(actor.d,pid,actor.h.revision,now);
   return Array.isArray(derived?.currentDirectors)&&derived.currentDirectors.length>0;
  }catch(_e){
   return false;
  }
 }

 function uidSubjectKeyFor(uid){
  return 'UID_'+C.hash({kind:'AUTH_UID_SUBJECT_V1',uid}).slice(0,24);
 }

 function resolveSubject(get,config,identity,now){
  C.exact(identity,['uid','expiresAt']);
  N(C.id(identity.uid)&&Number.isSafeInteger(identity.expiresAt),'AUTH_BINDING_INVALID');
  N(Number.isSafeInteger(now)&&now<identity.expiresAt,'ACCESS_REVOKED');
  const uid=identity.uid;
  const uidSubjectKey=uidSubjectKeyFor(uid);
  const binding=get('memberAuthBindings/'+uid);
  if(binding&&binding.active===true&&binding.uid===uid&&C.id(binding.idPessoa)){
   const pid=binding.idPessoa;
   const person=get('memberIdentities/'+pid);
   const cur=get('memberCurrentStates/'+pid);
   if(person?.technicalAccount===true||cur?.state==='ADMIN_TECNICO'){
    return {subjectKey:'TECH_'+pid,uidSubjectKey,subjectKind:'TECHNICAL_ACCOUNT',personId:pid,uid,audiences:[],isTechnical:true};
   }
   const todayDate=Cal.civilDate(now);
   const rel=get('memberInstitutionalRelations/'+pid);
   const validUntilMs=cur?.validUntil!==undefined&&cur?.validUntil!==null?C.ms(cur.validUntil):Infinity;
   const stateNotExpired=Number.isFinite(validUntilMs)?now<validUntilMs:true;
   const audiences=new Set(['ALL_AUTHENTICATED']);
   if(cur&&cur.blocked===false&&stateNotExpired){
    if(['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(cur.state)){
     audiences.add('ACTIVE_MEMBER');
     if(isCanonicalDirector(get,pid,now)){
      audiences.add('BOARD');
     }
    }else if(cur.state==='EGRESSO'){
     audiences.add('EGRESSO');
    }
   }else if(cur?.state==='MEMBRO_EM_ESPERA'){
    audiences.add('CANDIDATE');
   }
   if(hasActiveInstitutionalRelation(rel,todayDate)){
    audiences.add('COLLABORATOR');
   }
   const subjectKind=audiences.has('BOARD')?'BOARD':audiences.has('ACTIVE_MEMBER')?'ACTIVE_MEMBER':audiences.has('EGRESSO')?'EGRESSO':audiences.has('CANDIDATE')?'CANDIDATE':audiences.has('COLLABORATOR')?'COLLABORATOR':'AUTHENTICATED_USER';
   return {subjectKey:pid,uidSubjectKey,subjectKind,personId:pid,uid,audiences:[...audiences].sort(),isTechnical:false};
  }
  const session=get('memberEnrollmentSessions/'+uid);
  if(session&&session.schemaVersion==='member-enrollment-session-v1'&&session.uid===uid&&session.projectId===config.projectId&&C.id(session.personId)){
   return {subjectKey:session.personId,uidSubjectKey,subjectKind:'CANDIDATE',personId:session.personId,uid,audiences:['ALL_AUTHENTICATED','CANDIDATE'],isTechnical:false};
  }
  return {subjectKey:uidSubjectKey,uidSubjectKey,subjectKind:'AUTHENTICATED_USER',personId:null,uid,audiences:['ALL_AUTHENTICATED'],isTechnical:false};
 }

 function bindingKeyForVersion(inst,ver){
  if(ver.versionBindingKey)return ver.versionBindingKey;
  return Cat.versionBindingKey({
   instrumentId:inst.id,
   versionId:M.versionDocId(ver),
   versionLabel:ver.version,
   versionNumber:ver.versionNumber||null,
   contentSha256:ver.contentSha256||null,
   officialPdfSha256:ver.officialFile?.sha256||null
  });
 }

 function effectiveManifestConfig(rawVer,ver,inst){
  const cfg=rawVer?.manifestationConfig||ver?.manifestationConfig||inst?.manifestationConfig||null;
  if(!cfg)return {mode:'NONE',targetAudiences:[],blockingEnforced:false,note:''};
  return {
   mode:Cat.MANIFESTATION_MODES.includes(cfg.mode)?cfg.mode:'NONE',
   targetAudiences:Array.isArray(cfg.targetAudiences)?cfg.targetAudiences:[],
   blockingEnforced:cfg.blockingEnforced===true,
   note:typeof cfg.note==='string'?cfg.note:'',
   ...(cfg.purposeId?{purposeId:cfg.purposeId,purposeSummary:cfg.purposeSummary||''}:{})
  };
 }

 // Collects binding keys covered by an editorial lineage without crossing any MATERIAL boundary.
 function editorialLineageKeys(get,inst,vigenteVer,vigenteCfg){
  const keys=new Set([bindingKeyForVersion(inst,vigenteVer)]);
  let cursor=vigenteVer;
  const visited=new Set([M.versionDocId(cursor)]);
  while(cursor){
   const nature=cursor.changeNature||(cursor.versionNumber&&!/\.0$/.test(cursor.versionNumber)?'EDITORIAL':'MATERIAL');
   if(nature==='MATERIAL')break;
   if(!cursor.supersedesVersionId||visited.has(cursor.supersedesVersionId))break;
   visited.add(cursor.supersedesVersionId);
   const prevRaw=get('institutionalNormVersions/'+cursor.supersedesVersionId);
   if(!prevRaw)break;
   const prevEff=M.effectiveVersion(prevRaw,inst);
   const prevCfg=effectiveManifestConfig(prevRaw,prevEff,inst);
   if(prevCfg.mode!==vigenteCfg.mode||(prevCfg.purposeId||null)!==(vigenteCfg.purposeId||null))break;
   keys.add(bindingKeyForVersion(inst,prevEff));
   cursor=prevEff;
  }
  return keys;
 }

 function meaningFor(mode,decision){
  if(decision==='DEFER')return 'MANIFESTATION_DEFERRED';
  if(decision==='REVOKE')return 'SPECIFIC_CONSENT_REVOKED';
  if(decision==='DECLINE'){
   return mode==='SPECIFIC_CONSENT'?'SPECIFIC_CONSENT_DECLINED':'MANIFESTATION_DECLINED_NO_ACCEPTANCE';
  }
  if(mode==='ACCEPTANCE')return 'TERMS_OF_USE_ACCEPTANCE';
  if(mode==='ACKNOWLEDGMENT')return 'PRIVACY_POLICY_ACKNOWLEDGMENT_NOT_CONSENT_OR_WAIVER';
  if(mode==='SPECIFIC_CONSENT')return 'SPECIFIC_CONSENT_GRANTED';
  return 'DOCUMENT_MANIFESTATION_CONFIRMED';
 }

 function readSubjectRecords(get,subjectOrKey,includeHistory){
  const primaryKey=typeof subjectOrKey==='string'?subjectOrKey:subjectOrKey?.subjectKey;
  const secondaryKey=typeof subjectOrKey==='object'&&subjectOrKey?.uidSubjectKey&&subjectOrKey.uidSubjectKey!==primaryKey&&!subjectOrKey?.isTechnical?subjectOrKey.uidSubjectKey:null;
  const subjectUid=typeof subjectOrKey==='object'?subjectOrKey?.uid:null;
  const keys=[primaryKey,...(secondaryKey?[secondaryKey]:[])].filter(Boolean);
  let primaryIdx=null;
  const seen=new Map();
  for(const key of keys){
   const idx=get(INDEX+'/'+key);
   if(!idx)continue;
   N(idx.schemaVersion==='member-document-manifestation-index-v1'&&idx.subjectKey===key&&Array.isArray(idx.recordIds),'SCHEMA_INVALID');
   const isFoldedSecondary=secondaryKey&&key===secondaryKey;
   if(isFoldedSecondary&&(!subjectUid||idx.uid!==subjectUid))continue;
   if(key===primaryKey)primaryIdx=idx;
   const targetIds=(!includeHistory&&idx.latestByInstrument&&typeof idx.latestByInstrument==='object')
    ?[...new Set(Object.values(idx.latestByInstrument).map(v=>v?.recordId).filter(id=>typeof id==='string'&&id))]
    :idx.recordIds;
   for(const id of targetIds){
    if(seen.has(id))continue;
    const rec=get(RECORDS+'/'+id);
    if(!rec)continue;
    if(isFoldedSecondary&&rec.actorUid!==subjectUid)continue;
    seen.set(id,rec);
   }
  }
  const records=[...seen.values()].sort((a,b)=>(a.at||0)-(b.at||0)||String(a.id).localeCompare(String(b.id)));
  return {idx:primaryIdx,records};
 }

 function subjectCanReadAccessLevel(accessLevel,audiences){
  const has=aud=>Array.isArray(audiences)?audiences.includes(aud):audiences&&typeof audiences.has==='function'?audiences.has(aud):false;
  if(accessLevel==='BOARD_ONLY')return has('BOARD');
  if(accessLevel==='MEMBERS_ONLY')return ['ACTIVE_MEMBER','BOARD','EGRESSO','COLLABORATOR'].some(has);
  return true;
 }

 function buildHistoryView(get,records,activeByInstrument,audiences,controlActive){
  const revokedTargets=new Set(records.filter(r=>r.decision==='REVOKE'&&r.previousRecordId).map(r=>r.previousRecordId));
  return [...records].reverse().map(r=>{
   const active=activeByInstrument?activeByInstrument.get(r.instrumentId)||null:null;
   const inst=get('institutionalNormInstruments/'+r.instrumentId);
   let lifecycleStatus='HISTORY_ONLY';
   if(revokedTargets.has(r.id)||r.decision==='REVOKE'){
    lifecycleStatus='REVOKED';
   }else if(!inst||['ARCHIVED','REVOKED','REPLACED'].includes(inst.lifecycleState)){
    lifecycleStatus='DOCUMENT_INACTIVE';
   }else if(active&&active.latestRecord?.id===r.id){
    lifecycleStatus=r.decision==='DECLINE'?'DECLINED':'ACTIVE';
   }else if(active&&!active.eligibleBindingKeys.includes(r.versionBindingKey)){
    lifecycleStatus='SUPERSEDED_BY_MATERIAL_UPDATE';
   }
   let matchedVersion=null;
   let versionReadable=false;
   let accessLevel='PUBLIC';
   if(inst&&inst.lifecycleState!=='DRAFT'){
    const effV=M.instrumentVersions(get,inst).find(v=>M.versionDocId(v)===r.versionId)||null;
    if(effV&&effV.status!=='DRAFT'&&inst.draftVersionId!==r.versionId){
     accessLevel=M.versionAccessLevel(effV,inst);
     if(subjectCanReadAccessLevel(accessLevel,audiences)){
      matchedVersion=effV;
      versionReadable=true;
     }
    }
   }
   return {
    id:r.id,
    instrumentId:r.instrumentId,
    versionId:r.versionId,
    versionLabel:r.versionLabel,
    versionNumber:r.versionNumber||null,
    versionBindingKey:r.versionBindingKey,
    documentTitle:r.documentTitle||inst?.title||r.instrumentId,
    documentCategory:r.documentCategory||(inst?Cat.instrumentCategory(inst):'POLICY'),
    documentSubtype:r.documentSubtype||inst?.documentSubtype||null,
    publicSlug:r.publicSlug||inst?.publicSlug||null,
    mode:r.mode,
    decision:r.decision,
    meaning:r.meaning,
    purposeId:r.purposeId||null,
    purposeSummary:r.purposeSummary||'',
    at:r.at,
    operationId:r.operationId,
    previousRecordId:r.previousRecordId||null,
    lifecycleStatus,
    canRevoke:Boolean(controlActive&&active&&active.revocable&&active.latestRecord?.id===r.id),
    accessLevel,
    versionReadable,
    canonicalFormat:versionReadable?(matchedVersion.canonicalFormat||inst?.canonicalFormat||'OFFICIAL_PDF'):null,
    structuredContent:versionReadable?(matchedVersion.structuredContent||null):null,
    summary:versionReadable?(matchedVersion.summary||''):'',
    description:versionReadable?(matchedVersion.description||inst?.description||''):'',
    publicUrl:versionReadable?(matchedVersion.publicUrl||matchedVersion.pdfUrl||''):'',
    hasOfficialPdf:Boolean(versionReadable&&matchedVersion?.officialFile?.fileId),
    officialFileId:versionReadable?(matchedVersion?.officialFile?.fileId||null):null,
    officialPdfSha256:versionReadable?(matchedVersion?.officialFile?.sha256||null):null
   };
  });
 }

 function inertStatus(now,subject,reason,history=[]){
  return {
   schemaVersion:'document-manifestation-status-v1',
   enabled:false,
   blockingEnforced:false,
   presentationPublicAvailabilityEnabled:false,
   disabledReason:reason||'CONTROL_INACTIVE',
   evaluatedAt:now,
   timezone:'America/Cuiaba',
   subject:{subjectKey:subject?.subjectKey||null,subjectKind:subject?.subjectKind||null,audiences:subject?.audiences||[]},
   pending:[],
   activeDocuments:[],
   history,
   restrictions:{active:false,blocked:false,pendingBlockingCount:0,blockingDocumentIds:[],message:null}
  };
 }

 function evaluateStatus(get,o,now,includeHistory=false){
  const subject=resolveSubject(get,o.config,o.identity,now);
  const c=validateControl(get(CONTROL),o.config,now,true);
  if(!c){
   const rawHistory=includeHistory&&!subject.isTechnical
    ?buildHistoryView(get,readSubjectRecords(get,subject,true).records,null,subject.audiences,false)
    :[];
   return inertStatus(now,subject,'CONTROL_INACTIVE',rawHistory);
  }
  if(subject.isTechnical){
   return {
    schemaVersion:'document-manifestation-status-v1',
    enabled:true,
    blockingEnforced:c.blockingEnforced===true,
    presentationPublicAvailabilityEnabled:c.presentationPublicAvailabilityEnabled===true,
    evaluatedAt:now,
    timezone:'America/Cuiaba',
    subject:{subjectKey:subject.subjectKey,subjectKind:subject.subjectKind,audiences:[]},
    pending:[],
    activeDocuments:[],
    history:[],
    restrictions:{active:c.blockingEnforced===true,blocked:false,pendingBlockingCount:0,blockingDocumentIds:[],message:null}
   };
  }

  const todayDate=Cal.civilDate(now);
  const normIdx=get(M.INDEX);
  const {records}=readSubjectRecords(get,subject,includeHistory);
  const activeDocuments=[];
  const pending=[];
  const activeByInstrument=new Map();

  for(const instrumentId of normIdx?.instrumentIds||[]){
   const inst=get('institutionalNormInstruments/'+instrumentId);
   if(!inst||inst.schemaVersion!=='institutional-norm-instrument-v1')continue;
   if(['DRAFT','ARCHIVED','REVOKED','REPLACED'].includes(inst.lifecycleState))continue;
   if(inst.revocation?.effectiveFrom&&inst.revocation.effectiveFrom<=todayDate)continue;
   if(inst.replacement?.effectiveFrom&&inst.replacement.effectiveFrom<=todayDate)continue;

   const allVersions=M.instrumentVersions(get,inst);
   const vigenteVer=allVersions.find(v=>M.versionValidityState(v,allVersions,inst,todayDate)==='VIGENTE')||null;
   if(!vigenteVer)continue;

   const vid=M.versionDocId(vigenteVer);
   const rawVer=get('institutionalNormVersions/'+vid);
   const mCfg=effectiveManifestConfig(rawVer,vigenteVer,inst);
   if(mCfg.mode==='NONE')continue;

   const accessLevel=M.versionAccessLevel(vigenteVer,inst);
   if(!subjectCanReadAccessLevel(accessLevel,subject.audiences))continue;
   if(!mCfg.targetAudiences.some(a=>subject.audiences.includes(a)))continue;

   const bindingKey=bindingKeyForVersion(inst,vigenteVer);
   const lineageKeys=editorialLineageKeys(get,inst,vigenteVer,mCfg);
   const matching=records.filter(r=>r.instrumentId===inst.id&&lineageKeys.has(r.versionBindingKey)&&TERMINAL_RECORD_DECISIONS.has(r.decision));
   const latest=matching.at(-1)||null;

   let status='PENDING';
   if(latest?.decision==='CONFIRM')status='CONFIRMED';
   else if(latest?.decision==='DECLINE'&&mCfg.mode==='SPECIFIC_CONSENT')status='DECLINED';
   else if(latest?.decision==='REVOKE'&&mCfg.mode==='SPECIFIC_CONSENT')status='REVOKED';

   const isPending=status==='PENDING';
   const docCat=Cat.instrumentCategory(inst);
   const docSubtype=inst.documentSubtype||inst.kind;
   const blocking=Boolean(c.blockingEnforced===true&&docCat==='POLICY'&&docSubtype==='TERMOS_DE_USO'&&mCfg.mode==='ACCEPTANCE'&&mCfg.blockingEnforced===true&&isPending);
   const docView={
    instrumentId:inst.id,
    versionId:vid,
    versionLabel:vigenteVer.version,
    versionNumber:vigenteVer.versionNumber||rawVer?.versionNumber||null,
    changeNature:vigenteVer.changeNature||rawVer?.changeNature||null,
    versionBindingKey:bindingKey,
    eligibleBindingKeys:[...lineageKeys],
    contentSha256:vigenteVer.contentSha256||null,
    officialPdfSha256:vigenteVer.officialFile?.sha256||null,
    officialFileId:vigenteVer.officialFile?.fileId||null,
    hasOfficialPdf:Boolean(vigenteVer.officialFile?.fileId),
    publicSlug:inst.publicSlug||null,
    title:vigenteVer.officialDenomination||inst.title,
    shortName:vigenteVer.shortName||inst.shortName||null,
    description:vigenteVer.description||inst.description||'',
    summary:vigenteVer.summary||'',
    category:docCat,
    subtype:docSubtype,
    accessLevel,
    canonicalFormat:vigenteVer.canonicalFormat||inst.canonicalFormat||'OFFICIAL_PDF',
    structuredContent:vigenteVer.structuredContent||null,
    publicUrl:vigenteVer.publicUrl||vigenteVer.pdfUrl||'',
    effectiveFrom:vigenteVer.effectiveFrom,
    mode:mCfg.mode,
    purposeId:mCfg.purposeId||null,
    purposeSummary:mCfg.purposeSummary||'',
    note:mCfg.note||'',
    blocking,
    status,
    revocable:mCfg.mode==='SPECIFIC_CONSENT'&&status==='CONFIRMED',
    latestRecord:latest?{
     id:latest.id,
     decision:latest.decision,
     meaning:latest.meaning,
     at:latest.at,
     versionId:latest.versionId,
     versionNumber:latest.versionNumber||null,
     versionBindingKey:latest.versionBindingKey
    }:null
   };
   activeDocuments.push(docView);
   activeByInstrument.set(inst.id,docView);
   if(isPending)pending.push(docView);
  }

  const history=buildHistoryView(get,records,activeByInstrument,subject.audiences,true);

  const blockingDocs=pending.filter(d=>d.blocking===true);
  return {
   schemaVersion:'document-manifestation-status-v1',
   enabled:true,
   blockingEnforced:c.blockingEnforced===true,
   presentationPublicAvailabilityEnabled:c.presentationPublicAvailabilityEnabled===true,
   evaluatedAt:now,
   timezone:'America/Cuiaba',
   subject:{subjectKey:subject.subjectKey,subjectKind:subject.subjectKind,audiences:subject.audiences},
   pending,
   activeDocuments,
   history,
   restrictions:{
    active:c.blockingEnforced===true,
    blocked:blockingDocs.length>0,
    pendingBlockingCount:blockingDocs.length,
    blockingDocumentIds:blockingDocs.map(d=>d.instrumentId),
    message:blockingDocs.length>0?'Aceite da versão vigente dos Termos de Uso pendente para operações operacionais e administrativas.':null
   }
  };
 }

 function record(tx,o,input){
  const get=p=>tx.get(p).data(),now=o.clock();
  N(input&&typeof input==='object'&&!Array.isArray(input),'COMMAND_PAYLOAD_INVALID');
  if(Object.hasOwn(input,'personId')||Object.hasOwn(input,'targetPersonId')||Object.hasOwn(input,'targetUid')||Object.hasOwn(input,'actorUid')||Object.hasOwn(input,'uid')){
   N(false,'SELF_REQUIRED');
  }
  C.exact(input,['operationId','items',...(Object.hasOwn(input,'subjectId')?['subjectId']:[])]);
  N(C.op(input.operationId),'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(input.items)&&input.items.length>=1&&input.items.length<=10,'COMMAND_PAYLOAD_INVALID');

  const receiptPath='documentManifestationReceipts/'+input.operationId;
  const existingReceipt=get(receiptPath);
  if(existingReceipt){
   N(existingReceipt.ownerUid===o.identity.uid&&existingReceipt.state==='COMPLETED','OPERATION_CONFLICT');
   return {...existingReceipt.result,replay:true};
  }
  for(const prefix of ['commandExecutorOwners','documentManifestationAudit']){
   N(!get(prefix+'/'+input.operationId),'OPERATION_CONFLICT');
  }

  const c=validateControl(get(CONTROL),o.config,now,false);
  const subject=resolveSubject(get,o.config,o.identity,now);
  N(!subject.isTechnical,'AUTHORIZATION_DENIED');
  if(Object.hasOwn(input,'subjectId')&&input.subjectId!==null&&input.subjectId!==''){
   N(input.subjectId===subject.subjectKey,'SELF_REQUIRED');
  }

  const uidHash=C.hash({kind:'DOC_MANIFESTATION_RATE_UID_V1',uid:o.identity.uid}).slice(0,32);
  const ratePath='documentManifestationRate/'+uidHash;
  const rateDoc=get(ratePath);
  const winStart=rateDoc&&now-rateDoc.windowStart<c.rateLimit.windowMs?rateDoc.windowStart:now;
  const winCount=rateDoc&&winStart===rateDoc.windowStart?rateDoc.count:0;
  N(winCount<c.rateLimit.maxAdmissions,'RATE_LIMIT_EXCEEDED');

  const preStatus=evaluateStatus(get,o,now);
  const activeMap=new Map(preStatus.activeDocuments.map(d=>[d.instrumentId,d]));
  const idxPath=INDEX+'/'+subject.subjectKey;
  const oldIdx=get(idxPath);
  const nextRecordIds=Array.isArray(oldIdx?.recordIds)?[...oldIdx.recordIds]:[];
  const nextLatestByInstrument={...(oldIdx?.latestByInstrument&&typeof oldIdx.latestByInstrument==='object'?clone(oldIdx.latestByInstrument):{})};
  if(!oldIdx?.latestByInstrument&&nextRecordIds.length){
   for(const doc of preStatus.activeDocuments){
    if(doc.latestRecord?.id)nextLatestByInstrument[doc.instrumentId]={recordId:doc.latestRecord.id,decision:doc.latestRecord.decision,versionId:doc.latestRecord.versionId,versionBindingKey:doc.latestRecord.versionBindingKey,at:doc.latestRecord.at};
   }
  }
  const seenInstruments=new Set();
  const sourceWrites=[];
  const recorded=[];
  const deduplicated=[];

  for(let i=0;i<input.items.length;i++){
   const item=input.items[i];
   N(item&&typeof item==='object'&&!Array.isArray(item),'COMMAND_PAYLOAD_INVALID');
   const optPurpose=Object.hasOwn(item,'purposeId')?['purposeId']:[];
   C.exact(item,['instrumentId','versionId','versionBindingKey','decision',...optPurpose]);
   N(C.id(item.instrumentId)&&typeof item.versionId==='string'&&item.versionId.length>=1&&item.versionId.length<=64,'COMMAND_PAYLOAD_INVALID');
   N(typeof item.versionBindingKey==='string'&&/^[a-f0-9]{64}$/.test(item.versionBindingKey)&&DECISION_VALUES.includes(item.decision),'COMMAND_PAYLOAD_INVALID');
   N(!seenInstruments.has(item.instrumentId),'OPERATION_CONFLICT');
   seenInstruments.add(item.instrumentId);

   const activeDoc=activeMap.get(item.instrumentId)||null;
   if(!activeDoc){
    const inst=get('institutionalNormInstruments/'+item.instrumentId);
    N(inst,'RESOURCE_NOT_FOUND');
    // Instrument was archived, revoked, changed audience, or replaced during confirmation.
    N(false,'MANIFESTATION_VERSION_CONFLICT');
   }
   if(activeDoc.versionId!==item.versionId||activeDoc.versionBindingKey!==item.versionBindingKey){
    N(false,'MANIFESTATION_VERSION_CONFLICT');
   }
   if(activeDoc.mode==='SPECIFIC_CONSENT'&&Object.hasOwn(item,'purposeId')&&item.purposeId!==null){
    N(item.purposeId===activeDoc.purposeId,'COMMAND_PAYLOAD_INVALID');
   }
   if(item.decision==='REVOKE'){
    N(activeDoc.mode==='SPECIFIC_CONSENT','MANIFESTATION_NOT_REVOCABLE');
    N(activeDoc.status==='CONFIRMED'&&activeDoc.latestRecord?.id,'PROCEDURE_STATE_INVALID');
   }

   if(item.decision==='CONFIRM'&&activeDoc.status==='CONFIRMED'&&activeDoc.latestRecord?.versionBindingKey===activeDoc.versionBindingKey){
    deduplicated.push({instrumentId:activeDoc.instrumentId,versionId:activeDoc.versionId,existingRecordId:activeDoc.latestRecord.id});
    continue;
   }
   if(item.decision==='DECLINE'&&activeDoc.mode==='SPECIFIC_CONSENT'&&activeDoc.status==='DECLINED'&&activeDoc.latestRecord?.versionBindingKey===activeDoc.versionBindingKey){
    deduplicated.push({instrumentId:activeDoc.instrumentId,versionId:activeDoc.versionId,existingRecordId:activeDoc.latestRecord.id});
    continue;
   }

   const recordId=C.hash({kind:'DOC_MANIFESTATION_RECORD_V1',operationId:input.operationId,subjectKey:subject.subjectKey,instrumentId:activeDoc.instrumentId,versionBindingKey:activeDoc.versionBindingKey,idx:i}).slice(0,32);
   N(!get(RECORDS+'/'+recordId),'OPERATION_CONFLICT');
   const rec={
    schemaVersion:'member-document-manifestation-v1',
    id:recordId,
    subjectKey:subject.subjectKey,
    subjectKind:subject.subjectKind,
    personId:subject.personId,
    actorUid:o.identity.uid,
    instrumentId:activeDoc.instrumentId,
    versionId:activeDoc.versionId,
    versionLabel:activeDoc.versionLabel,
    versionNumber:activeDoc.versionNumber,
    versionBindingKey:activeDoc.versionBindingKey,
    contentSha256:activeDoc.contentSha256,
    officialPdfSha256:activeDoc.officialPdfSha256,
    documentTitle:activeDoc.title,
    documentCategory:activeDoc.category,
    documentSubtype:activeDoc.subtype,
    publicSlug:activeDoc.publicSlug,
    mode:activeDoc.mode,
    decision:item.decision,
    meaning:meaningFor(activeDoc.mode,item.decision),
    purposeId:activeDoc.purposeId,
    purposeSummary:activeDoc.purposeSummary,
    previousRecordId:item.decision==='REVOKE'?activeDoc.latestRecord.id:null,
    at:now,
    operationId:input.operationId
   };
   sourceWrites.push({path:RECORDS+'/'+recordId,kind:'set',data:rec});
   nextRecordIds.push(recordId);
   if(TERMINAL_RECORD_DECISIONS.has(rec.decision)){
    nextLatestByInstrument[rec.instrumentId]={recordId,decision:rec.decision,versionId:rec.versionId,versionBindingKey:rec.versionBindingKey,at:rec.at};
   }
   recorded.push({recordId,instrumentId:rec.instrumentId,versionId:rec.versionId,versionNumber:rec.versionNumber,decision:rec.decision,meaning:rec.meaning});
  }

  N(recorded.length>0||deduplicated.length>0,'COMMAND_PAYLOAD_INVALID');
  if(recorded.length>0){
   N(nextRecordIds.length<=500,'SCOPE_TOO_LARGE');
   sourceWrites.push({
    path:idxPath,
    kind:'set',
    data:{
     schemaVersion:'member-document-manifestation-index-v1',
     id:subject.subjectKey,
     subjectKey:subject.subjectKey,
     subjectKind:subject.subjectKind,
     personId:subject.personId,
     uid:o.identity.uid,
     revision:(oldIdx?.revision||0)+1,
     recordIds:nextRecordIds,
     latestByInstrument:nextLatestByInstrument,
     updatedAt:now
    }
   });
  }

  const overlay=new Map(sourceWrites.map(w=>[w.path,w.data]));
  const postGet=path=>overlay.has(path)?overlay.get(path):get(path);
  const postStatus=evaluateStatus(postGet,o,now);
  const digest=hash({operationId:input.operationId,subjectKey:subject.subjectKey,items:input.items});
  const result={
   state:'COMPLETED',
   operationId:input.operationId,
   recorded,
   deduplicated,
   status:postStatus,
   replay:false
  };
  const receipt={
   schemaVersion:'document-manifestation-receipt-v1',
   projectId:o.config.projectId,
   executor:c.executor,
   ownerUid:o.identity.uid,
   operationId:input.operationId,
   digest,
   state:'COMPLETED',
   result,
   at:now
  };
  const technicalWrites=[
   {path:ratePath,kind:'set',data:{windowStart:winStart,count:winCount+1}},
   {path:'commandExecutorOwners/'+input.operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'DOCUMENT_MANIFESTATION_RECORD',commandType:'institutional.document.manifestation.record',activityId:idxPath,operationId:input.operationId,ownerUid:o.identity.uid,digest,executor:c.executor,epoch:c.revision||1,createdAt:F.Timestamp.fromMillis(now)}},
   {path:receiptPath,kind:'set',data:receipt},
   {path:'documentManifestationAudit/'+input.operationId,kind:'set',data:{schemaVersion:'document-manifestation-audit-v1',operationId:input.operationId,subjectKey:subject.subjectKey,subjectKind:subject.subjectKind,recordedCount:recorded.length,deduplicatedCount:deduplicated.length,items:recorded.map(r=>({instrumentId:r.instrumentId,versionId:r.versionId,decision:r.decision,meaning:r.meaning})),at:now}}
  ];
  const P=f4TransactionPlans_(),plan={kind:'DOCUMENT_MANIFESTATION',aggregateId:subject.subjectKey,sourceWrites,headWrites:[],claimWrites:[],projectionWrites:[],technicalWrites,deletes:[]};
  for(const w of [...sourceWrites,...technicalWrites])get(w.path);
  if(typeof o.sealManifestationPlan==='function')o.sealManifestationPlan(plan);
  return P.applyMutationPlan(tx,P.finalize(tx,plan,result,now,Math.min(o.identity.expiresAt,now+300000)),o.clock());
 }

 // Strictly aggregated compliance summary (zero PII) authorized exclusively
 // through existing INSTITUTIONAL_NORM_MANAGE or INSTITUTIONAL_DIRECTORY_READ policies.
 function authorizeSummary(get,o,now){
  let authorized=false;
  try{
   M.authorize(get,{...o,clock:()=>now},'DOC_DRAFT_SAVE',null,true,true);
   authorized=true;
  }catch(e){
   if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED','PILOT_DISABLED','PRESIDENTIAL_SUBSTITUTION_REQUIRED','BOARD_COMPOSITION_UNAVAILABLE'].includes(e.code))throw e;
  }
  if(!authorized){
   const dirControl=get('institutionalDirectoryControl/current');
   N(dirControl?.enabled===true&&dirControl.schemaVersion==='institutional-directory-control-v1','ACCESS_REVOKED');
   const dirAuth=f4InstitutionalPolicies_(get,o.identity,now,dirControl.policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/norms');
   N(dirAuth.mask.includes('fields'),'AUTHORIZATION_DENIED');
   N(dirAuth.actor?.person?.technicalAccount!==true,'AUTHORIZATION_DENIED');
   N((dirAuth.actor?.derived?.currentDirectors||[]).length>0,'AUTHORIZATION_DENIED');
  }
  return {authorized:true};
 }

 function resolveSummarySubjects(get,scanData,o,now){
  authorizeSummary(get,o,now);
  const c=validateControl(get(CONTROL),o.config,now,true);
  if(!c)return [];
  let memCtrl=null;
  try{memCtrl=f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));}catch(_e){memCtrl=null;}
  const todayDate=Cal.civilDate(now);
  const bindings=Array.isArray(scanData?.bindings)?scanData.bindings:[];
  const states=Array.isArray(scanData?.states)?scanData.states:[];
  const sessions=Array.isArray(scanData?.sessions)?scanData.sessions:[];
  const stateByPid=new Map(states.map(s=>[s.idPessoa,s]));
  const boundSubjects=[];
  const seenPids=new Set();
  for(const b of bindings){
   if(!b||b.active!==true||!C.id(b.idPessoa))continue;
   const cur=stateByPid.get(b.idPessoa);
   if(!cur||cur.technicalAccount===true||cur.state==='ADMIN_TECNICO')continue;
   const validUntilMs=cur.validUntil!==undefined&&cur.validUntil!==null?C.ms(cur.validUntil):Infinity;
   const notExp=Number.isFinite(validUntilMs)?now<validUntilMs:true;
   const aud=new Set(['ALL_AUTHENTICATED']);
   if(cur.blocked===false&&notExp){
    if(['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(cur.state)){
     aud.add('ACTIVE_MEMBER');
     if(isCanonicalDirector(get,b.idPessoa,now,memCtrl)){
      aud.add('BOARD');
     }
    }else if(cur.state==='EGRESSO'){
     aud.add('EGRESSO');
    }
   }else if(cur.state==='MEMBRO_EM_ESPERA'){
    aud.add('CANDIDATE');
   }
   const rel=get('memberInstitutionalRelations/'+b.idPessoa);
   if(hasActiveInstitutionalRelation(rel,todayDate))aud.add('COLLABORATOR');
   seenPids.add(b.idPessoa);
   boundSubjects.push({subjectKey:b.idPessoa,uid:b.uid||null,audiences:[...aud]});
  }
  const toMs=v=>{if(v==null)return null;if(typeof v==='number')return Number.isFinite(v)?v:NaN;try{return C.ms(v);}catch{return NaN;}};
  for(const s of sessions){
   if(!s||s.schemaVersion!=='member-enrollment-session-v1'||s.projectId!==o.config.projectId||!C.id(s.personId)||!C.id(s.uid)||!C.op(s.enrollmentId))continue;
   const sIss=toMs(s.issuedAt),sExp=toMs(s.expiresAt);
   if(!Number.isFinite(sIss)||!Number.isFinite(sExp)||now<sIss||now>=sExp)continue;
   const enr=get('memberEnrollments/'+s.enrollmentId);
   const enrExp=toMs(enr?.expiresAt);
   if(!enr||enr.personId!==s.personId||!['INVITED','ACCEPTED'].includes(enr.status)||enr.invitedAt===null||enrExp===null||!Number.isFinite(enrExp)||now>=enrExp)continue;
   if(seenPids.has(s.personId))continue;
   seenPids.add(s.personId);
   boundSubjects.push({subjectKey:s.personId,uid:s.uid,audiences:['ALL_AUTHENTICATED','CANDIDATE']});
  }
  return boundSubjects;
 }

 function computeSummary(get,scanData,o,now){
  authorizeSummary(get,o,now);
  const c=validateControl(get(CONTROL),o.config,now,true);
  if(!c){
   return {
    schemaVersion:'document-manifestation-summary-v1',
    enabled:false,
    blockingEnforced:false,
    evaluatedAt:now,
    denominatorScope:'BOUND_IDENTITIES_AND_ACTIVE_ENROLLMENTS',
    itemsByInstrument:{}
   };
  }
  const normIdx=get(M.INDEX);
  const todayDate=Cal.civilDate(now);
  const indexes=Array.isArray(scanData?.indexes)?scanData.indexes:[];
  const records=Array.isArray(scanData?.records)?scanData.records:[];
  const recById=new Map(records.map(r=>[r.id,r]));
  const boundSubjects=Array.isArray(scanData?.resolvedSubjects)
   ?scanData.resolvedSubjects.map(s=>({subjectKey:s.subjectKey,uid:s.uid||null,audiences:new Set(Array.isArray(s.audiences)?s.audiences:[])}))
   :resolveSummarySubjects(get,scanData,o,now).map(s=>({subjectKey:s.subjectKey,uid:s.uid||null,audiences:new Set(s.audiences)}));

  const uidToCanonical=new Map();
  if(Array.isArray(scanData?.historicalUidMap)){
   for(const pair of scanData.historicalUidMap){
    if(Array.isArray(pair)&&C.id(pair[0])&&C.id(pair[1]))uidToCanonical.set(pair[0],pair[1]);
   }
  }
  for(const s of boundSubjects){
   if(s.uid&&!String(s.subjectKey).startsWith('UID_'))uidToCanonical.set(s.uid,s.subjectKey);
  }
  const recordsByCanonical=new Map();
  for(const ix of indexes){
   if(!ix||!Array.isArray(ix.recordIds))continue;
   const isPreBindUid=typeof ix.subjectKey==='string'&&ix.subjectKey.startsWith('UID_');
   if(isPreBindUid&&ix.uid&&!uidToCanonical.has(ix.uid)){
    const hb=get('memberAuthBindings/'+ix.uid);
    if(hb&&C.id(hb.idPessoa))uidToCanonical.set(ix.uid,hb.idPessoa);
   }
   const foldedTarget=isPreBindUid&&ix.uid&&uidToCanonical.has(ix.uid)?uidToCanonical.get(ix.uid):ix.subjectKey;
   let list=recordsByCanonical.get(foldedTarget);
   if(!list){list=[];recordsByCanonical.set(foldedTarget,list);}
   for(const id of ix.recordIds){
    const rec=recById.get(id);
    if(!rec)continue;
    if(isPreBindUid&&foldedTarget!==ix.subjectKey&&rec.actorUid!==ix.uid)continue;
    list.push(rec);
   }
  }

  const itemsByInstrument={};
  for(const instrumentId of normIdx?.instrumentIds||[]){
   const inst=get('institutionalNormInstruments/'+instrumentId);
   if(!inst||inst.schemaVersion!=='institutional-norm-instrument-v1')continue;
   if(['DRAFT','ARCHIVED','REVOKED','REPLACED'].includes(inst.lifecycleState))continue;
   if(inst.revocation?.effectiveFrom&&inst.revocation.effectiveFrom<=todayDate)continue;
   if(inst.replacement?.effectiveFrom&&inst.replacement.effectiveFrom<=todayDate)continue;
   const allVersions=M.instrumentVersions(get,inst);
   const vigenteVer=allVersions.find(v=>M.versionValidityState(v,allVersions,inst,todayDate)==='VIGENTE')||null;
   if(!vigenteVer)continue;
   const rawVer=get('institutionalNormVersions/'+M.versionDocId(vigenteVer));
   const mCfg=effectiveManifestConfig(rawVer,vigenteVer,inst);
   if(mCfg.mode==='NONE')continue;
   const accessLevel=M.versionAccessLevel(vigenteVer,inst);
   const lineageKeys=editorialLineageKeys(get,inst,vigenteVer,mCfg);

   const coveredSubjects=new Set();
   for(const s of boundSubjects){
    if(!subjectCanReadAccessLevel(accessLevel,s.audiences))continue;
    if(mCfg.targetAudiences.some(a=>s.audiences.has(a)))coveredSubjects.add(s.subjectKey);
   }
   let confirmedCount=0,declinedCount=0,revokedCount=0,formerlyCoveredCount=0;
   for(const [subjectKey,subjectRecords] of recordsByCanonical.entries()){
    const matching=subjectRecords
     .filter(r=>r&&r.instrumentId===inst.id&&lineageKeys.has(r.versionBindingKey)&&TERMINAL_RECORD_DECISIONS.has(r.decision))
     .sort((a,b)=>(a.at||0)-(b.at||0)||String(a.id).localeCompare(String(b.id)));
    const latest=matching.at(-1);
    if(!latest)continue;
    if(!coveredSubjects.has(subjectKey)){
     formerlyCoveredCount++;
     continue;
    }
    if(latest.decision==='CONFIRM')confirmedCount++;
    else if(latest.decision==='DECLINE'&&mCfg.mode==='SPECIFIC_CONSENT')declinedCount++;
    else if(latest.decision==='REVOKE'&&mCfg.mode==='SPECIFIC_CONSENT')revokedCount++;
   }
   const coveredCount=coveredSubjects.size;
   const completedCount=confirmedCount+declinedCount+revokedCount;
   const pendingCount=Math.max(0,coveredCount-completedCount);
   const unenumerableAudiences=mCfg.targetAudiences.filter(a=>['PUBLIC_VISITOR'].includes(a));
   itemsByInstrument[inst.id]={
    instrumentId:inst.id,
    versionId:M.versionDocId(vigenteVer),
    versionNumber:vigenteVer.versionNumber||rawVer?.versionNumber||null,
    mode:mCfg.mode,
    targetAudiences:mCfg.targetAudiences,
    accessLevel,
    blockingEnforced:mCfg.blockingEnforced===true,
    coveredCount,
    confirmedCount,
    declinedCount,
    revokedCount,
    pendingCount,
    formerlyCoveredCount,
    denominatorScope:'BOUND_IDENTITIES_AND_ACTIVE_ENROLLMENTS',
    unenumerableAudiences
   };
  }
  return {
   schemaVersion:'document-manifestation-summary-v1',
   enabled:Boolean(c),
   blockingEnforced:Boolean(c?.blockingEnforced),
   evaluatedAt:now,
   denominatorScope:'BOUND_IDENTITIES_AND_ACTIVE_ENROLLMENTS',
   itemsByInstrument
  };
 }

 function presentationPublicAvailabilityPolicy(get,config,now){
  const c=validateControl(get(CONTROL),config,now,true);
  if(!c||c.presentationPublicAvailabilityEnabled!==true){
   return {enabled:false,policyAvailable:false,document:null};
  }
  const todayDate=Cal.civilDate(now);
  const normIdx=get(M.INDEX);
  for(const instrumentId of normIdx?.instrumentIds||[]){
   const inst=get('institutionalNormInstruments/'+instrumentId);
   if(!inst||inst.schemaVersion!=='institutional-norm-instrument-v1')continue;
   if(['DRAFT','ARCHIVED','REVOKED','REPLACED'].includes(inst.lifecycleState))continue;
   if(inst.revocation?.effectiveFrom&&inst.revocation.effectiveFrom<=todayDate)continue;
   if(inst.replacement?.effectiveFrom&&inst.replacement.effectiveFrom<=todayDate)continue;
   if(Cat.instrumentCategory(inst)!=='POLICY')continue;
   const allVersions=M.instrumentVersions(get,inst);
   const vigenteVer=allVersions.find(v=>M.versionValidityState(v,allVersions,inst,todayDate)==='VIGENTE')||null;
   if(!vigenteVer||vigenteVer.status==='DRAFT')continue;
   const vid=M.versionDocId(vigenteVer);
   const rawVer=get('institutionalNormVersions/'+vid);
   const mCfg=effectiveManifestConfig(rawVer,vigenteVer,inst);
   if(mCfg.mode==='SPECIFIC_CONSENT'&&mCfg.purposeId==='PRESENTATION_MATERIAL_PUBLIC_AVAILABILITY'){
    return {
     enabled:true,
     policyAvailable:true,
     document:{
      instrumentId:inst.id,
      versionId:vid,
      versionLabel:vigenteVer.version,
      versionNumber:vigenteVer.versionNumber||rawVer?.versionNumber||null,
      versionBindingKey:bindingKeyForVersion(inst,vigenteVer),
      title:vigenteVer.officialDenomination||inst.title,
      purposeId:mCfg.purposeId,
      purposeSummary:mCfg.purposeSummary||'',
      note:mCfg.note||''
     }
    };
   }
  }
  return {enabled:true,policyAvailable:false,document:null};
 }

 function authorizeAttachment(get,o,now,input){
  C.exact(input,['instrumentId','versionId','fileId']);
  N(C.id(input.instrumentId)&&C.id(input.versionId)&&C.id(input.fileId),'COMMAND_PAYLOAD_INVALID');
  const subject=resolveSubject(get,o.config,o.identity,now);
  N(!subject.isTechnical,'AUTHORIZATION_DENIED');
  const inst=get('institutionalNormInstruments/'+input.instrumentId);N(inst,'RESOURCE_NOT_FOUND');
  N(inst.lifecycleState!=='DRAFT'&&inst.draftVersionId!==input.versionId,'AUTHORIZATION_DENIED');
  const vEff=M.instrumentVersions(get,inst).find(v=>M.versionDocId(v)===input.versionId)||null;
  const rawV=get('institutionalNormVersions/'+input.versionId);
  N(vEff&&vEff.status!=='DRAFT','AUTHORIZATION_DENIED');
  const accessLevel=M.versionAccessLevel(vEff,inst);
  N(subjectCanReadAccessLevel(accessLevel,subject.audiences),'AUTHORIZATION_DENIED');
  const status=evaluateStatus(get,o,now,false);
  const inActive=status.enabled===true&&status.activeDocuments.some(d=>d.instrumentId===input.instrumentId&&d.versionId===input.versionId);
  const inHistory=!inActive&&readSubjectRecords(get,subject,true).records.some(r=>r.instrumentId===input.instrumentId&&r.versionId===input.versionId);
  N(inActive||inHistory,'AUTHORIZATION_DENIED');
  const file=vEff?.officialFile?.fileId===input.fileId?vEff.officialFile:rawV?.officialFile?.fileId===input.fileId?rawV.officialFile:(vEff?.editorialRevisions||rawV?.editorialRevisions||[]).find(er=>er.officialFile?.fileId===input.fileId)?.officialFile||null;
  N(file&&file.fileId===input.fileId&&file.mime==='application/pdf','RESOURCE_NOT_FOUND');
  return file;
 }

 return {CONTROL,INDEX,RECORDS,DECISION_VALUES,validateControl,resolveSubject,evaluateStatus,record,authorizeSummary,resolveSummarySubjects,computeSummary,presentationPublicAvailabilityPolicy,authorizeAttachment};
}

// Canonical proportional access gate: blocks only non-essential/restrictable operations
// when control.enabled === true && control.blockingEnforced === true AND a blocking
// TERMOS_DE_USO (POLICY + ACCEPTANCE + blockingEnforced) manifestation is pending.
// Preserves both ESSENTIAL_SELF (titular rights/obligations) and ESSENTIAL_INSTITUTIONAL
// (statutory attendance, justification review, defense/RH manifestation, voluntary exit processing, norm contestation).
function f4DocumentManifestationGate_(){
 const C=f4Core_(),N=C.need,DM=f4DocumentManifestations_();
 const ALWAYS_ALLOWED_ACTIONS=[
  'documentManifestationStatus','documentManifestationRecord','documentManifestationHistory','documentManifestationSummary','documentManifestationAttachment',
  'privacySelfSummary','privacySelfPreferenceUpdate','privacySelfImageManifestationRecord','privacySelfPresentationAvailabilityRevoke','privacySelfExport',
  'privacyGovSelfRequestList','privacyGovSelfRequestSubmit','privacyGovAdminSummary','privacyGovRequestCreate','privacyGovRequestUpdate','privacyGovIncidentCreate','privacyGovIncidentUpdate',
  'status','recover','memberStatus','memberRecover','storageStatus','storageNotice',
  'institutionalNormStatus','institutionalNormAttachment',
  'institutionalRegistryStatus','institutionalGovernanceStatus','institutionalGovernanceAttachment','institutionalGovernanceDocument','institutionalParameterStatus','institutionalVisibilityStatus','institutionalStatus',
  'editorialStatus','memberCourseCatalogStatus','memberBindingStatus','projectionStatus',
  'memberEnrollmentOpen','memberEnrollmentRead','memberEnrollmentPrepare'
 ];
 const ESSENTIAL_SELF_ACT_READ_ROUTES=[
  '/act/context',
  '/members/own',
  '/members/operational-context',
  '/meu-vinculo/acompanhamento',
  '/meu-vinculo/opcoes',
  '/meu-vinculo/solicitacoes',
  '/meu-vinculo/notificacoes',
  '/meu-vinculo/notificacoes/leitura',
  '/meu-perfil/correcoes',
  '/v2/minha-frequencia',
  '/v2/minhas-apresentacoes',
  '/v2/apresentacoes/pendencias',
  '/v2/apresentacoes/eixos',
  '/v2/apresentacoes/material/historico',
  '/v2/apresentacoes/compatibilidade',
  '/v2/apresentacoes/finalizacao',
  '/v2/justificativas/pendencias',
  '/v2/justificativas/config',
  '/atividades/detalhes-preload',
  '/atividades/detalhe',
  '/atividades/acoes-proprias'
 ];
 const ESSENTIAL_INSTITUTIONAL_ACT_READ_ROUTES=[
  '/atividades/chamada',
  '/admin/justificativas/janelas',
  '/admin/frequencia-rh',
  '/admin/frequencia-rh/providencias',
  '/admin/correcoes-cadastrais',
  '/admin/correcoes-cadastrais/detalhe',
  '/admin/solicitacoes-vinculo',
  '/admin/solicitacoes-vinculo/detalhe'
 ];
 const ESSENTIAL_SELF_MEMBER_ROUTES=[
  '/meu-perfil/salvar',
  '/meu-perfil/correcoes/solicitar',
  '/meu-perfil/correcoes/acao',
  '/meu-vinculo/solicitar-desligamento',
  '/meu-vinculo/solicitar-suspensao',
  '/meu-vinculo/solicitacoes/acao'
 ];
 const ESSENTIAL_INSTITUTIONAL_MEMBER_ROUTES=[
  '/admin/correcoes-cadastrais/acao',
  '/admin/solicitacoes-vinculo/acao',
  '/admin/frequencia-rh/providencia'
 ];
 const ESSENTIAL_SELF_MEMBER_COMMANDS=[
  'members.self.update',
  'members.voluntary.submit',
  'members.voluntary.review',
  'members.onboarding.complete'
 ];
 const ESSENTIAL_INSTITUTIONAL_MEMBER_COMMANDS=[
  'members.profile.correct',
  'members.membership.voluntaryExit',
  'members.attendance.record'
 ];
 const ESSENTIAL_SELF_ACT_COMMANDS=[
  'ACT.ATTENDANCE_JUSTIFICATION_REQUEST',
  'ACT.ATTENDANCE_PROOF_UPLOAD_REQUEST',
  'ACT.ARTIFACT_UPLOAD_REQUEST',
  'ACT.MATERIAL_SUBMIT',
  'ACT.MATERIAL_CORRECTION_SUBMIT',
  'ACT.THEME_SUBMIT',
  'ACT.THEME_COMPLEMENT',
  'ACT.THEME_WITHDRAW',
  'ACT.THEME_REGULARIZE',
  'ACT.FINAL_TITLE_CONFIRM',
  'ACT.COMPATIBILITY_REQUEST'
 ];
 const ESSENTIAL_INSTITUTIONAL_ACT_COMMANDS=[
  'ACT.ATTENDANCE_ROSTER_APPLY',
  'ACT.ATTENDANCE_SAVE_DRAFT',
  'ACT.ATTENDANCE_FINALIZE',
  'ACT.ATTENDANCE_RECORD',
  'ACT.ATTENDANCE_CORRECT',
  'ACT.ATTENDANCE_JUSTIFICATION_DECIDE',
  'ACT.ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN',
  'ACT.ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE'
 ];
 const ESSENTIAL_FLOW_ROUTES=[
  '/v2/justificativas/documento/iniciar',
  '/v2/justificativas/enviar',
  '/v2/justificativas/analisar',
  '/v2/apresentacoes/material/iniciar',
  '/v2/apresentacoes/material/submeter',
  '/v2/apresentacoes/titulo-eixo/enviar',
  '/v2/apresentacoes/titulo-eixo/regularizar',
  '/v2/apresentacoes/titulo-eixo/retirar',
  '/v2/apresentacoes/finalizacao',
  '/v2/apresentacoes/compatibilidade',
  '/atividades/chamada/preparar',
  '/atividades/chamada/salvar',
  '/admin/justificativas/janelas/abrir',
  '/admin/justificativas/janelas/encerrar'
 ];
 const ESSENTIAL_DOWNLOAD_ROUTES=[
  '/v2/justificativas/documento/arquivo',
  '/v2/apresentacoes/material/arquivo'
 ];
 const ESSENTIAL_PROJECTION_VIEW_EXACT=['frequency'];
 const ALWAYS_ALLOWED_SET=new Set(ALWAYS_ALLOWED_ACTIONS);
 const ACT_READ_SET=new Set([...ESSENTIAL_SELF_ACT_READ_ROUTES,...ESSENTIAL_INSTITUTIONAL_ACT_READ_ROUTES]);
 const MEMBER_SELF_ROUTE_SET=new Set(ESSENTIAL_SELF_MEMBER_ROUTES);
 const MEMBER_INST_ROUTE_SET=new Set(ESSENTIAL_INSTITUTIONAL_MEMBER_ROUTES);
 const ACT_CMD_SET=new Set([...ESSENTIAL_SELF_ACT_COMMANDS,...ESSENTIAL_INSTITUTIONAL_ACT_COMMANDS]);
 const FLOW_ROUTE_SET=new Set(ESSENTIAL_FLOW_ROUTES);
 const DOWNLOAD_ROUTE_SET=new Set(ESSENTIAL_DOWNLOAD_ROUTES);

 function catalog(){
  return {
   alwaysAllowedActions:ALWAYS_ALLOWED_ACTIONS,
   essentialSelfActReadRoutes:ESSENTIAL_SELF_ACT_READ_ROUTES,
   essentialInstitutionalActReadRoutes:ESSENTIAL_INSTITUTIONAL_ACT_READ_ROUTES,
   essentialSelfMemberRoutes:ESSENTIAL_SELF_MEMBER_ROUTES,
   essentialInstitutionalMemberRoutes:ESSENTIAL_INSTITUTIONAL_MEMBER_ROUTES,
   essentialSelfMemberCommands:ESSENTIAL_SELF_MEMBER_COMMANDS,
   essentialInstitutionalMemberCommands:ESSENTIAL_INSTITUTIONAL_MEMBER_COMMANDS,
   essentialSelfActCommands:ESSENTIAL_SELF_ACT_COMMANDS,
   essentialInstitutionalActCommands:ESSENTIAL_INSTITUTIONAL_ACT_COMMANDS,
   essentialFlowRoutes:ESSENTIAL_FLOW_ROUTES,
   essentialDownloadRoutes:ESSENTIAL_DOWNLOAD_ROUTES,
   essentialProjectionViewsExact:ESSENTIAL_PROJECTION_VIEW_EXACT
  };
 }

 function isFastAllowed(action,request){
  if(ALWAYS_ALLOWED_SET.has(action))return true;
  if(action==='actRead'&&ACT_READ_SET.has(request?.route))return true;
  if(action==='actRead'&&request?.route==='/admin/gestao-institucional'&&['governance','norms'].includes(request?.params?.section))return true;
  if(action==='projectionRecover'){
   const vid=request?.viewId;
   if(ESSENTIAL_PROJECTION_VIEW_EXACT.includes(vid)||(/^activity_[A-Za-z0-9_-]{1,128}$/.test(vid||'')))return true;
   return false;
  }
  if((action==='institutionalNormPreview'||action==='institutionalNormExecute')&&request?.input?.action==='NORM_UPDATE_CONTEST')return true;
  if((action==='institutionalGovernancePreview'||action==='institutionalGovernanceExecute')&&['APPROVE_SIGN','ACKNOWLEDGE','REQUEST_CORRECTION','OBSERVE','ARCHIVE'].includes(request?.input?.action))return true;
  if(action==='memberPrepare'){
   const r=request?.route;
   if(MEMBER_SELF_ROUTE_SET.has(r)){
    if(r==='/meu-vinculo/solicitacoes/acao')return ['CANCEL_SELF','COMPLEMENT'].includes(request?.payload?.action);
    return true;
   }
   if(MEMBER_INST_ROUTE_SET.has(r)){
    if(r==='/admin/frequencia-rh/providencia')return request?.payload?.action==='MANIFESTATION';
    return true;
   }
   return false;
  }
  if(action==='memberExecute'){
   const cmd=request?.commandType;
   if(cmd==='members.self.update'||cmd==='members.voluntary.submit'||cmd==='members.onboarding.complete'||cmd==='members.membership.voluntaryExit')return true;
   if(cmd==='members.voluntary.review')return ['CANCEL_SELF','COMPLEMENT','START','REQUEST_COMPLEMENT','SCHEDULE','READY','CANCEL_ADMIN','DENY','APPROVE','START_SUSPENSION','RETURN'].includes(request?.payload?.action);
   if(cmd==='members.profile.correct')return request?.payload?.operation==='CORRECTION_REQUEST';
   if(cmd==='members.attendance.record')return request?.payload?.action==='MANIFESTATION';
   return false;
  }
  if(['prepare','execute','preview','flowPrepare','flowPortalPrepare'].includes(action)&&ACT_CMD_SET.has(request?.commandType))return true;
  if(['flowPrepare','flowPortalPrepare','flowRoute','flowPreview','activityRoute'].includes(action)&&FLOW_ROUTE_SET.has(request?.route)){
   if(request.route==='/v2/apresentacoes/finalizacao')return request?.payload?.acao==='TITULO';
   if(request.route==='/v2/apresentacoes/compatibilidade')return request?.payload?.action==='REQUEST';
   if(request.route==='/atividades/chamada/salvar')return ['SALVAR','FINALIZAR','REGISTRAR','CORRIGIR'].includes(request?.payload?.operacao);
   return true;
  }
  if(['storageDownload','workspaceDownload'].includes(action)&&DOWNLOAD_ROUTE_SET.has(request?.route))return true;
  return false;
 }

 function isOperationUnconditionallyAllowed(get,action,request){
  if(isFastAllowed(action,request))return true;
  if(['storageStart','storageChunk','storageFinalize'].includes(action)){
   const effectId=typeof request?.effectRef?.id==='string'?request.effectRef.id:typeof request?.effectId==='string'?request.effectId:null;
   if(effectId&&C.id(effectId)){
    const out=get('jobOutbox/'+effectId);
    if(out&&(['ATTENDANCE_PROOF','PRESENTATION_MATERIAL'].includes(out.details?.purpose)||(!out.details?.purpose&&!out.details?.administrativeRegistration&&out.targetRef?.kind==='presentation'&&Boolean(out.details?.requirementRevisionRef))))return true;
   }
  }
  return false;
 }

 function checkAccess(get,o,action,request,now){
  const c=DM.validateControl(get(DM.CONTROL),o.config,now,true);
  if(!c||c.blockingEnforced!==true)return {blocked:false,pendingBlockingCount:0};
  if(isOperationUnconditionallyAllowed(get,action,request))return {blocked:false,pendingBlockingCount:0};
  const status=DM.evaluateStatus(get,o,now);
  if(status.restrictions.blocked){
   N(false,'DOCUMENT_MANIFESTATION_REQUIRED');
  }
  return {blocked:false,pendingBlockingCount:0};
 }

 return {catalog,isFastAllowed,isOperationUnconditionallyAllowed,checkAccess};
}
