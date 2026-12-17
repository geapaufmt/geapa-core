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
  return {...c,rateLimit:{windowMs,maxAdmissions}};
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

 function resolveSubject(get,config,identity,now){
  C.exact(identity,['uid','expiresAt']);
  N(C.id(identity.uid)&&Number.isSafeInteger(identity.expiresAt),'AUTH_BINDING_INVALID');
  N(Number.isSafeInteger(now)&&now<identity.expiresAt,'ACCESS_REVOKED');
  const uid=identity.uid;
  const binding=get('memberAuthBindings/'+uid);
  if(binding&&binding.active===true&&binding.uid===uid&&C.id(binding.idPessoa)){
   const pid=binding.idPessoa;
   const person=get('memberIdentities/'+pid);
   const cur=get('memberCurrentStates/'+pid);
   if(person?.technicalAccount===true||cur?.state==='ADMIN_TECNICO'){
    return {subjectKey:'TECH_'+pid,subjectKind:'TECHNICAL_ACCOUNT',personId:pid,uid,audiences:[],isTechnical:true};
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
   return {subjectKey:pid,subjectKind,personId:pid,uid,audiences:[...audiences].sort(),isTechnical:false};
  }
  const session=get('memberEnrollmentSessions/'+uid);
  if(session&&session.schemaVersion==='member-enrollment-session-v1'&&session.uid===uid&&session.projectId===config.projectId&&C.id(session.personId)){
   return {subjectKey:session.personId,subjectKind:'CANDIDATE',personId:session.personId,uid,audiences:['ALL_AUTHENTICATED','CANDIDATE'],isTechnical:false};
  }
  const uidHash=C.hash({kind:'AUTH_UID_SUBJECT_V1',uid}).slice(0,24);
  return {subjectKey:'UID_'+uidHash,subjectKind:'AUTHENTICATED_USER',personId:null,uid,audiences:['ALL_AUTHENTICATED'],isTechnical:false};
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

 function readSubjectRecords(get,subjectKey,includeHistory){
  const idx=get(INDEX+'/'+subjectKey);
  if(!idx)return {idx:null,records:[]};
  N(idx.schemaVersion==='member-document-manifestation-index-v1'&&idx.subjectKey===subjectKey&&Array.isArray(idx.recordIds),'SCHEMA_INVALID');
  if(!includeHistory&&idx.latestByInstrument&&typeof idx.latestByInstrument==='object'){
   const latestIds=[...new Set(Object.values(idx.latestByInstrument).map(v=>v?.recordId).filter(id=>typeof id==='string'&&id))];
   const records=latestIds.map(id=>get(RECORDS+'/'+id)).filter(Boolean).sort((a,b)=>(a.at||0)-(b.at||0)||String(a.id).localeCompare(String(b.id)));
   return {idx,records};
  }
  const records=idx.recordIds.map(id=>get(RECORDS+'/'+id)).filter(Boolean).sort((a,b)=>(a.at||0)-(b.at||0)||String(a.id).localeCompare(String(b.id)));
  return {idx,records};
 }

 function inertStatus(now,subject,reason){
  return {
   schemaVersion:'document-manifestation-status-v1',
   enabled:false,
   blockingEnforced:false,
   disabledReason:reason||'CONTROL_INACTIVE',
   evaluatedAt:now,
   timezone:'America/Cuiaba',
   subject:{subjectKey:subject?.subjectKey||null,subjectKind:subject?.subjectKind||null,audiences:subject?.audiences||[]},
   pending:[],
   activeDocuments:[],
   history:[],
   restrictions:{active:false,blocked:false,pendingBlockingCount:0,blockingDocumentIds:[],message:null}
  };
 }

 function evaluateStatus(get,o,now,includeHistory=false){
  const subject=resolveSubject(get,o.config,o.identity,now);
  const c=validateControl(get(CONTROL),o.config,now,true);
  if(!c)return inertStatus(now,subject,'CONTROL_INACTIVE');
  if(subject.isTechnical){
   return {
    schemaVersion:'document-manifestation-status-v1',
    enabled:true,
    blockingEnforced:c.blockingEnforced===true,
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
  const {records}=readSubjectRecords(get,subject.subjectKey,includeHistory);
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
   if(accessLevel==='BOARD_ONLY'&&!subject.audiences.includes('BOARD'))continue;
   if(accessLevel==='MEMBERS_ONLY'&&!['ACTIVE_MEMBER','BOARD','EGRESSO','COLLABORATOR'].some(a=>subject.audiences.includes(a)))continue;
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

  const revokedTargets=new Set(records.filter(r=>r.decision==='REVOKE'&&r.previousRecordId).map(r=>r.previousRecordId));
  const history=[...records].reverse().map(r=>{
   const active=activeByInstrument.get(r.instrumentId)||null;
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
    canRevoke:Boolean(active&&active.revocable&&active.latestRecord?.id===r.id)
   };
  });

  const blockingDocs=pending.filter(d=>d.blocking===true);
  return {
   schemaVersion:'document-manifestation-status-v1',
   enabled:true,
   blockingEnforced:c.blockingEnforced===true,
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
  const stateByPid=new Map(states.map(s=>[s.idPessoa,s]));
  const boundSubjects=[];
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
   boundSubjects.push({subjectKey:b.idPessoa,audiences:[...aud]});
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
    itemsByInstrument:{}
   };
  }
  const normIdx=get(M.INDEX);
  const todayDate=Cal.civilDate(now);
  const indexes=Array.isArray(scanData?.indexes)?scanData.indexes:[];
  const records=Array.isArray(scanData?.records)?scanData.records:[];
  const recById=new Map(records.map(r=>[r.id,r]));
  const boundSubjects=Array.isArray(scanData?.resolvedSubjects)
   ?scanData.resolvedSubjects.map(s=>({subjectKey:s.subjectKey,audiences:new Set(Array.isArray(s.audiences)?s.audiences:[])}))
   :resolveSummarySubjects(get,scanData,o,now).map(s=>({subjectKey:s.subjectKey,audiences:new Set(s.audiences)}));

  const itemsByInstrument={};
  for(const instrumentId of normIdx?.instrumentIds||[]){
   const inst=get('institutionalNormInstruments/'+instrumentId);
   if(!inst||inst.schemaVersion!=='institutional-norm-instrument-v1')continue;
   if(['DRAFT','ARCHIVED','REVOKED','REPLACED'].includes(inst.lifecycleState))continue;
   const allVersions=M.instrumentVersions(get,inst);
   const vigenteVer=allVersions.find(v=>M.versionValidityState(v,allVersions,inst,todayDate)==='VIGENTE')||null;
   if(!vigenteVer)continue;
   const rawVer=get('institutionalNormVersions/'+M.versionDocId(vigenteVer));
   const mCfg=effectiveManifestConfig(rawVer,vigenteVer,inst);
   if(mCfg.mode==='NONE')continue;
   const lineageKeys=editorialLineageKeys(get,inst,vigenteVer,mCfg);

   const coveredSubjects=new Set();
   for(const s of boundSubjects){
    if(mCfg.targetAudiences.some(a=>s.audiences.has(a)))coveredSubjects.add(s.subjectKey);
   }
   let confirmedCount=0,declinedCount=0,revokedCount=0;
   for(const ix of indexes){
    if(!coveredSubjects.has(ix.subjectKey)){
     const subjectRecs=(ix.recordIds||[]).map(id=>recById.get(id)).filter(r=>r&&r.instrumentId===inst.id&&lineageKeys.has(r.versionBindingKey));
     if(!subjectRecs.length)continue;
     coveredSubjects.add(ix.subjectKey);
    }
    const matching=(ix.recordIds||[]).map(id=>recById.get(id)).filter(r=>r&&r.instrumentId===inst.id&&lineageKeys.has(r.versionBindingKey)&&TERMINAL_RECORD_DECISIONS.has(r.decision)).sort((a,b)=>(a.at||0)-(b.at||0));
    const latest=matching.at(-1);
    if(!latest)continue;
    if(latest.decision==='CONFIRM')confirmedCount++;
    else if(latest.decision==='DECLINE'&&mCfg.mode==='SPECIFIC_CONSENT')declinedCount++;
    else if(latest.decision==='REVOKE'&&mCfg.mode==='SPECIFIC_CONSENT')revokedCount++;
   }
   const coveredCount=coveredSubjects.size;
   const completedCount=confirmedCount+declinedCount+revokedCount;
   const pendingCount=Math.max(0,coveredCount-completedCount);
   itemsByInstrument[inst.id]={
    instrumentId:inst.id,
    versionId:M.versionDocId(vigenteVer),
    versionNumber:vigenteVer.versionNumber||rawVer?.versionNumber||null,
    mode:mCfg.mode,
    targetAudiences:mCfg.targetAudiences,
    blockingEnforced:mCfg.blockingEnforced===true,
    coveredCount,
    confirmedCount,
    declinedCount,
    revokedCount,
    pendingCount
   };
  }
  return {
   schemaVersion:'document-manifestation-summary-v1',
   enabled:Boolean(c),
   blockingEnforced:Boolean(c?.blockingEnforced),
   evaluatedAt:now,
   itemsByInstrument
  };
 }

 function authorizeAttachment(get,o,now,input){
  C.exact(input,['instrumentId','versionId','fileId']);
  N(C.id(input.instrumentId)&&C.id(input.versionId)&&C.id(input.fileId),'COMMAND_PAYLOAD_INVALID');
  const status=evaluateStatus(get,o,now,false);
  N(status.enabled===true,'PILOT_DISABLED');
  const match=status.activeDocuments.find(d=>d.instrumentId===input.instrumentId&&d.versionId===input.versionId);
  N(match,'AUTHORIZATION_DENIED');
  const inst=get('institutionalNormInstruments/'+input.instrumentId);N(inst,'RESOURCE_NOT_FOUND');
  const vEff=M.instrumentVersions(get,inst).find(v=>M.versionDocId(v)===input.versionId)||null;
  const rawV=get('institutionalNormVersions/'+input.versionId);
  const file=vEff?.officialFile?.fileId===input.fileId?vEff.officialFile:rawV?.officialFile?.fileId===input.fileId?rawV.officialFile:(vEff?.editorialRevisions||rawV?.editorialRevisions||[]).find(er=>er.officialFile?.fileId===input.fileId)?.officialFile||null;
  N(file&&file.fileId===input.fileId&&file.mime==='application/pdf','RESOURCE_NOT_FOUND');
  return file;
 }

 return {CONTROL,INDEX,RECORDS,DECISION_VALUES,validateControl,resolveSubject,evaluateStatus,record,authorizeSummary,resolveSummarySubjects,computeSummary,authorizeAttachment};
}

// Canonical proportional access gate: blocks only non-essential operational/admin calls
// when control.enabled === true && control.blockingEnforced === true AND a blocking
// TERMOS_DE_USO (POLICY + ACCEPTANCE + blockingEnforced) manifestation is pending.
// Never suspends links, roles, self profile, corrections, attendance/frequency/justifications,
// presentation material delivery, voluntary exit, or enrollment itself.
function f4DocumentManifestationGate_(){
 const C=f4Core_(),N=C.need,DM=f4DocumentManifestations_();
 const ALWAYS_ALLOWED_ACTIONS=new Set([
  'documentManifestationStatus','documentManifestationRecord','documentManifestationHistory','documentManifestationSummary','documentManifestationAttachment',
  'status','recover','memberStatus','memberRecover','storageStatus','storageNotice',
  'institutionalNormStatus','institutionalNormAttachment',
  'institutionalRegistryStatus','institutionalGovernanceStatus','institutionalParameterStatus','institutionalVisibilityStatus','institutionalStatus',
  'editorialStatus','memberCourseCatalogStatus','memberBindingStatus','projectionStatus',
  'memberEnrollmentOpen','memberEnrollmentRead','memberEnrollmentPrepare'
 ]);
 const ESSENTIAL_ACT_READ_ROUTES=new Set([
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
  '/v2/justificativas/pendencias',
  '/v2/justificativas/config',
  '/atividades/detalhes-preload',
  '/atividades/detalhe',
  '/atividades/acoes-proprias'
 ]);
 const ESSENTIAL_MEMBER_ROUTES=new Set([
  '/meu-perfil/salvar',
  '/meu-perfil/correcoes/solicitar',
  '/meu-perfil/correcoes/acao',
  '/meu-vinculo/solicitar-desligamento',
  '/meu-vinculo/solicitar-suspensao',
  '/meu-vinculo/solicitacoes/acao'
 ]);
 const ESSENTIAL_MEMBER_COMMANDS=new Set([
  'members.self.update',
  'members.profile.correct',
  'members.voluntary.submit',
  'members.membership.voluntaryExit',
  'members.onboarding.complete'
 ]);
 const ESSENTIAL_ACT_COMMANDS=new Set([
  'ACT.ATTENDANCE_JUSTIFICATION_REQUEST',
  'ACT.ATTENDANCE_PROOF_UPLOAD_REQUEST',
  'ACT.ARTIFACT_UPLOAD_REQUEST',
  'ACT.MATERIAL_SUBMIT',
  'ACT.MATERIAL_CORRECTION_SUBMIT'
 ]);
 const ESSENTIAL_FLOW_ROUTES=new Set([
  '/v2/justificativas/documento/iniciar',
  '/v2/justificativas/enviar',
  '/v2/apresentacoes/material/iniciar',
  '/v2/apresentacoes/material/submeter'
 ]);
 const ESSENTIAL_DOWNLOAD_ROUTES=new Set([
  '/v2/justificativas/documento/arquivo',
  '/v2/apresentacoes/material/arquivo'
 ]);

 function isOperationUnconditionallyAllowed(get,action,request){
  if(ALWAYS_ALLOWED_ACTIONS.has(action))return true;
  if(action==='actRead'&&ESSENTIAL_ACT_READ_ROUTES.has(request?.route))return true;
  if(action==='memberPrepare'&&ESSENTIAL_MEMBER_ROUTES.has(request?.route)){
   if(request.route==='/meu-vinculo/solicitacoes/acao'&&request?.payload?.action&&!['CANCEL_SELF','COMPLEMENT'].includes(request.payload.action))return false;
   return true;
  }
  if((action==='memberPrepare'||action==='memberExecute')&&ESSENTIAL_MEMBER_COMMANDS.has(request?.commandType))return true;
  if(['prepare','execute','preview','flowPrepare','flowPortalPrepare'].includes(action)&&ESSENTIAL_ACT_COMMANDS.has(request?.commandType))return true;
  if(['flowPrepare','flowPortalPrepare','flowRoute','flowPreview','activityRoute'].includes(action)&&ESSENTIAL_FLOW_ROUTES.has(request?.route))return true;
  if(['storageDownload','workspaceDownload'].includes(action)&&ESSENTIAL_DOWNLOAD_ROUTES.has(request?.route))return true;
  if(['storageStart','storageChunk','storageFinalize'].includes(action)){
   const effectId=typeof request?.effectRef?.id==='string'?request.effectRef.id:typeof request?.effectId==='string'?request.effectId:null;
   if(effectId&&C.id(effectId)){
    const out=get('jobOutbox/'+effectId);
    if(out&&['ATTENDANCE_PROOF','PRESENTATION_MATERIAL'].includes(out.details?.purpose))return true;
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

 return {isOperationUnconditionallyAllowed,checkAccess};
}
