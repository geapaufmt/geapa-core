// Canonical normative instrument management, administrative conference,
// succession, publicDocuments projection, automatic publication, automatic
// validity transition, and open-conference board synchronization.
// Administrative conference never replaces formal institutional deliberation
// (Regimento Interno arts. 39 and 41) and never auto-activates Core rules.

function f4NormBusinessCalendar_(){
 const C=f4Core_(),N=C.need,OFFSET=-4*3600000;
 const SCOPES=['NATIONAL','STATE','MUNICIPAL','INSTITUTIONAL_RECESS'];
 function validDate(d){
  return typeof d==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(d)&&new Date(d+'T12:00:00Z').toISOString().slice(0,10)===d;
 }
 function civilDate(ms){
  N(Number.isSafeInteger(ms),'COMMAND_PAYLOAD_INVALID');
  return new Date(ms+OFFSET).toISOString().slice(0,10);
 }
 function dayOfWeek(date){
  N(validDate(date),'COMMAND_PAYLOAD_INVALID');
  return new Date(date+'T12:00:00Z').getUTCDay();
 }
 function normalizeHolidays(rawHolidays=[],extraHolidays=[]){
  N(Array.isArray(rawHolidays)&&Array.isArray(extraHolidays),'SCHEMA_INVALID');
  const combined=[...rawHolidays,...extraHolidays];
  N(combined.length<=200,'SCHEMA_INVALID');
  const byDate=new Map();
  for(const item of combined){
   if(typeof item==='string'){
    N(validDate(item),'SCHEMA_INVALID');
    if(!byDate.has(item))byDate.set(item,{date:item,scope:'INSTITUTIONAL_RECESS',label:''});
   }else{
    N(item&&typeof item==='object'&&!Array.isArray(item)&&validDate(item.date),'SCHEMA_INVALID');
    const scope=item.scope||'INSTITUTIONAL_RECESS';
    N(SCOPES.includes(scope),'SCHEMA_INVALID');
    const label=typeof item.label==='string'?item.label.trim().slice(0,120):'';
    byDate.set(item.date,{date:item.date,scope,label});
   }
  }
  const entries=[...byDate.values()].sort((a,b)=>a.date.localeCompare(b.date));
  const dates=entries.map(e=>e.date);
  return {dates,entries,hash:C.hash(entries)};
 }
 function isBusinessDay(date,holidays=[]){
  const dow=dayOfWeek(date);
  const dates=Array.isArray(holidays)?holidays.map(h=>typeof h==='string'?h:h.date):[];
  return dow>=1&&dow<=5&&!dates.includes(date);
 }
 // Definitive operational convention (America/Cuiaba, UTC-04:00):
 // Day 0 is the submission civil date; counting begins on the next business
 // day (Mon-Fri excluding registered national/state/municipal holidays and
 // institutional recesses) and ends at 23:59:59.999-04:00 of the Nth business
 // day (exclusive boundary: nextDay 00:00:00.000-04:00). Never 72 running hours.
 function computeDeadline(startMs,businessDays,holidays=[],meta={}){
  N(Number.isSafeInteger(startMs)&&Number.isInteger(businessDays)&&businessDays>=1&&businessDays<=15,'COMMAND_PAYLOAD_INVALID');
  const norm=normalizeHolidays(holidays,meta.extraHolidays||[]);
  const startCivilDate=civilDate(startMs);
  let cursor=startCivilDate,counted=0,guard=0;
  const skippedHolidays=[];
  while(counted<businessDays){
   cursor=C.nextDay(cursor);guard++;N(guard<=366,'SCHEMA_INVALID');
   const dow=dayOfWeek(cursor);
   if(dow>=1&&dow<=5){
    if(norm.dates.includes(cursor))skippedHolidays.push(cursor);
    else counted++;
   }
  }
  const endCivilDate=cursor;
  const endsAt=C.civilStart(C.nextDay(endCivilDate));
  return {
   timezone:'America/Cuiaba',businessDays,startCivilDate,endCivilDate,
   startsAt:startMs,endsAt,closingAtInclusive:endsAt-1,
   closingConvention:'END_OF_NTH_BUSINESS_DAY_CUIABA_235959',
   calendarRef:{
    source:meta.source||'institutionalNormUpdateControl/current',
    controlRevision:meta.controlRevision??null,
    calendarVersion:meta.calendarVersion||('rev-'+(meta.controlRevision??0)),
    calendarHash:norm.hash,
    skippedHolidays
   }
  };
 }
 return {validDate,civilDate,dayOfWeek,normalizeHolidays,isBusinessDay,computeDeadline};
}

function f4InstitutionalNormManagement_(){
 const C=f4Core_(),F=f4Firestore_(),N=f4MemberAuthzContracts_().need,Cal=f4NormBusinessCalendar_();
 const CONTROL='institutionalNormUpdateControl/current',INDEX='institutionalNormInstruments/index',NOTICE_INDEX='institutionalNormNoticeIndex/active',TYPE='institutional.norm.manage';
 const hash=v=>C.hash(F.encode(v)),hex=v=>typeof v==='string'&&/^[a-f0-9]{64}$/.test(v),clone=v=>F.decode(F.encode(v));
 const text=(v,min,max)=>typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);
 const ACTIONS=['NORM_UPDATE_SUBMIT','NORM_INSTRUMENT_REGISTER','NORM_INSTRUMENT_REVOKE','NORM_UPDATE_CONTEST','NORM_UPDATE_RESOLVE','NORM_UPDATE_CANCEL','NORM_METADATA_UPDATE','DOC_REGISTER','DOC_DRAFT_SAVE','DOC_DRAFT_DISCARD','DOC_PUBLISH','DOC_ARCHIVE_OR_REVOKE'];
 const Cat=typeof f4InstitutionalDocumentCatalog_==='function'?f4InstitutionalDocumentCatalog_():null;
 const isDocAction=a=>!!(Cat&&Cat.DOC_ACTIONS.includes(a));
 const KINDS=['REGIMENTO','NORMA_COMPLEMENTAR','OUTRO'];
 const ACCESS_LEVELS=['PUBLIC','MEMBERS_ONLY','BOARD_ONLY'];
 const versionDocId=v=>v?.versionId||v?.id||null;

 function findInstrumentByVersion(get,docId){
  if(!docId)return null;
  const idx=get(INDEX);
  for(const id of idx?.instrumentIds||[]){
   const inst=get('institutionalNormInstruments/'+id);
   if(inst&&Array.isArray(inst.versionIds)&&inst.versionIds.includes(docId))return inst;
  }
  return null;
 }

 function instrumentDisplayLabel(inst){
  if(!inst)return '';
  if(inst.shortName)return inst.shortName;
  if(inst.kind==='REGIMENTO')return inst.officialDenomination||'Regimento Interno';
  if(inst.kind==='NORMA_COMPLEMENTAR'){
   const base=inst.number&&inst.year?('Norma Complementar nº '+inst.number+'/'+inst.year):(inst.officialDenomination||'');
   if(base&&inst.title&&inst.title.startsWith(base))return inst.title;
   return base||inst.title||inst.code||inst.id;
  }
  return inst.title||inst.officialDenomination||inst.code||inst.id;
 }

 function indexState(get){
  const idx=get(INDEX)||{schemaVersion:'institutional-norm-instrument-index-v1',revision:0,instrumentIds:[],updateIds:[]};
  N(idx.schemaVersion==='institutional-norm-instrument-index-v1'&&C.rev(idx.revision)&&Array.isArray(idx.instrumentIds)&&idx.instrumentIds.length<=100&&Array.isArray(idx.updateIds)&&idx.updateIds.length<=250,'SCHEMA_INVALID');
  return idx;
 }

 function readCalendarHolidays(get,c){
  const extra=[];
  let source=CONTROL;
  if(c.calendarConfigPath){
   N(/^(institutionalOperationalParameters|memberOperationalConfig)\/[A-Za-z0-9_-]{1,64}$/.test(c.calendarConfigPath),'SCHEMA_INVALID');
   const cfg=get(c.calendarConfigPath);
   if(cfg&&Array.isArray(cfg.holidays)){extra.push(...cfg.holidays);source=CONTROL+'+'+c.calendarConfigPath;}
   else if(cfg&&Array.isArray(cfg.dates)){extra.push(...cfg.dates);source=CONTROL+'+'+c.calendarConfigPath;}
  }
  const norm=Cal.normalizeHolidays(c.holidays||[],extra);
  return {norm,meta:{source,controlRevision:c.revision,calendarVersion:c.calendarVersion||('rev-'+c.revision),extraHolidays:extra}};
 }

 function validateControl(c,config,now,admit,inspection){
  C.destination(config);
  const actual=f4CommandExecutorId_(),executor=inspection&&actual==='CANONICAL_READ_ONLY'?(f4ExecutionEnvironment_().production?'CF_GEN2_PROD_V1':'CF_GEN2_DEV_EDIT_V1'):actual;
  N(c?.schemaVersion==='institutional-norm-update-control-v1'&&c.projectId===config.projectId&&c.executor===executor&&c.commandType===TYPE&&c.appCheck?.mode==='REQUIRED'&&C.rev(c.revision)&&c.revision>0&&C.rev(c.epoch)&&c.epoch>0,'ACCESS_REVOKED');
  if(admit)N(c.enabled===true&&f4ServiceAvailability_().live(c,now),'PILOT_DISABLED');
  N(Array.isArray(c.actorUids)&&c.actorUids.length<=64&&Array.isArray(c.boardIds)&&c.boardIds.length>0&&c.boardIds.length<=10&&c.boardIds.every(C.id),'ACCESS_REVOKED');
  N(c.rateLimit?.windowMs===3600000&&Number.isInteger(c.rateLimit.maxAdmissions)&&c.rateLimit.maxAdmissions>0&&c.rateLimit.maxAdmissions<=40,'ACCESS_REVOKED');
  const days=c.conferenceBusinessDays??3;N(Number.isInteger(days)&&days>=1&&days<=15,'SCHEMA_INVALID');
  Cal.normalizeHolidays(c.holidays||[],[]);
  return {...c,conferenceBusinessDays:days,holidays:c.holidays||[]};
 }

 function boardComposition(get,config,boardId,now){
  const date=Cal.civilDate(now);
  return f4InstitutionalMinutes_().composition(get,config,boardId,date);
 }

 function hasActiveSubstitution(get,c,boardId,personId,functionId,now){
  const sub=get('institutionalPresidentialSubstitutions/current')||c.presidentialSubstitution||null;
  return !!(sub&&sub.active===true&&sub.boardId===boardId&&sub.personId===personId&&sub.functionId===functionId&&Number.isSafeInteger(sub.startsAt)&&Number.isSafeInteger(sub.endsAt)&&sub.startsAt<=now&&now<sub.endsAt&&text(sub.reason,5,500));
 }

 // Verify material competence strictly from canonical board composition and
 // active functions/substitution records. Never trust Portal role labels or UIDs.
 function resolveCompetence(get,o,c,auth,boardId,action){
  const now=o.clock(),personId=auth.actor.actor.h.id;
  const dirs=(auth.actor.derived.currentDirectors||[]).filter(f=>f.idDiretoria===boardId);
  N(dirs.length>0,'AUTHORIZATION_DENIED');
  const comp=boardComposition(get,o.config,boardId,now);
  N(comp.people.some(p=>p.personId===personId),'AUTHORIZATION_DENIED');
  if(action==='NORM_UPDATE_CONTEST'){
   return {personId,roleKey:dirs[0].roleKey,actingAsPresident:false,boardId,composition:comp};
  }
  const pres=dirs.find(f=>f.roleKey==='PRESIDENTE'&&f.scopeKey==='PRESIDENCIA');
  if(pres)return {personId,roleKey:'PRESIDENTE',actingAsPresident:false,boardId,composition:comp};
  const admin=dirs.find(f=>f.roleKey==='DIRETOR_ADMINISTRATIVO'&&f.scopeKey==='ADMINISTRACAO');
  if(admin)return {personId,roleKey:'DIRETOR_ADMINISTRATIVO',actingAsPresident:false,boardId,composition:comp};
  const vice=dirs.find(f=>f.roleKey==='VICE_PRESIDENTE'&&f.scopeKey==='PRESIDENCIA');
  if(vice){
   const boardHasPresident=comp.people.some(p=>p.functions.some(f=>f.roleKey==='PRESIDENTE'));
   const explicitSub=hasActiveSubstitution(get,c,boardId,personId,vice.idVigencia,now);
   N(!boardHasPresident||explicitSub,'PRESIDENTIAL_SUBSTITUTION_REQUIRED');
   return {personId,roleKey:'VICE_PRESIDENTE',actingAsPresident:true,substitutionKind:!boardHasPresident?'PRESIDENTIAL_VACANCY':'EXPLICIT_SUBSTITUTION',boardId,composition:comp};
  }
  N(false,'AUTHORIZATION_DENIED');
 }

 function capabilityFor(action){
  return action==='NORM_UPDATE_CONTEST'?'INSTITUTIONAL_NORM_CONTEST':'INSTITUTIONAL_NORM_MANAGE';
 }

 function authorize(get,o,action,boardId,admit=true,inspection=false){
  const now=o.clock(),c=validateControl(get(CONTROL),o.config,now,admit,inspection);
  N(c.actorUids.includes(o.identity.uid),'AUTHORIZATION_DENIED');
  const cap=capabilityFor(action);
  const auth=f4InstitutionalPolicies_(get,o.identity,now,c.policyIds,cap,'institutionalNormUpdates/current');
  N(auth.mask.includes('norms')&&!auth.technical,'AUTHORIZATION_DENIED');
  const targetBoard=boardId||c.boardIds.find(b=>(auth.actor.derived.currentDirectors||[]).some(f=>f.idDiretoria===b));
  N(targetBoard&&c.boardIds.includes(targetBoard),'AUTHORIZATION_DENIED');
  const competence=resolveCompetence(get,o,c,auth,targetBoard,action);
  return {c,auth,competence};
 }

 function validatePdfUpload(file,label){
  N(file&&typeof file==='object'&&!Array.isArray(file),'DOCUMENT_FILE_INVALID');
  N(file.mime==='application/pdf','DOCUMENT_FILE_INVALID');
  const prepared=f4InstitutionalDocumentFiles_().prepare({attachments:[{...file,caption:file.caption||label}]},null);
  N(prepared.length===1&&prepared[0].upload,'DOCUMENT_FILE_INVALID');
  return prepared[0];
 }

 function validateMinutesEvidence(get,o,instrumentKind,evidence,auth){
  N(evidence&&typeof evidence==='object'&&!Array.isArray(evidence),'MINUTES_REQUIRED');
  const expectedMeeting=instrumentKind==='REGIMENTO'?'ASSEMBLEIA_EXTRAORDINARIA_EFETIVOS':'REUNIAO_DIRETORIA';
  const expectedBasis=instrumentKind==='REGIMENTO'?'ART_41_REGIMENTO':'ART_39_REGIMENTO';
  if(evidence.mode==='UPLOADED_ATTACHMENT'){
   C.exact(evidence,['mode','file','accessLevel',...(Object.hasOwn(evidence,'meetingDate')?['meetingDate']:[])]);
   N(['BOARD_RESTRICTED','MEMBERS_RESTRICTED'].includes(evidence.accessLevel),'COMMAND_PAYLOAD_INVALID');
   if(evidence.meetingDate!==undefined&&evidence.meetingDate!==null)N(Cal.validDate(evidence.meetingDate),'DOCUMENTARY_DATE_INVALID');
   const upload=validatePdfUpload(evidence.file,'Ata comprobatória da deliberação');
   return {mode:'UPLOADED_ATTACHMENT',upload,accessLevel:evidence.accessLevel,meetingDate:evidence.meetingDate||null,meetingKind:expectedMeeting,normativeBasis:expectedBasis};
  }
  if(evidence.mode==='EXISTING_GOVERNANCE_RECORD'){
   C.exact(evidence,['mode','governanceRecordId','governanceRecordRevision','fileId']);
   N(/^GOV_[a-f0-9]{32}$/.test(evidence.governanceRecordId)&&C.rev(evidence.governanceRecordRevision)&&/^[a-f0-9]{32}$/.test(evidence.fileId),'COMMAND_PAYLOAD_INVALID');
   const drafts=f4InstitutionalGovernance_().state(get);
   const rec=drafts.records.find(r=>r.id===evidence.governanceRecordId);
   N(rec&&rec.revision===evidence.governanceRecordRevision,'REVISION_CONFLICT');
   const file=rec.attachments?.find(f=>f.fileId===evidence.fileId&&f.mime==='application/pdf');
   N(file,'DOCUMENT_FILE_SCOPE_INVALID');
   if(rec.minutes)N(f4InstitutionalMinutes_().accessible(auth,rec),'AUTHORIZATION_DENIED');
   return {mode:'EXISTING_GOVERNANCE_RECORD',governanceRecordId:rec.id,governanceRecordRevision:rec.revision,governanceRecordHash:hash(rec),fileId:file.fileId,fileName:file.name,sha256:file.sha256,title:rec.title,accessLevel:'BOARD_RESTRICTED',meetingKind:expectedMeeting,normativeBasis:expectedBasis};
  }
  N(false,'MINUTES_REQUIRED');
 }

 function validatePublicUrl(url){
  if(url===null||url===undefined||url==='')return '';
  N(typeof url==='string'&&/^https:\/\/[A-Za-z0-9.-]+(?::443)?\/[^\s"'<>]{1,1800}$/.test(url)&&!/^https:\/\/(?:localhost|127\.|169\.254\.|10\.|192\.168\.)/i.test(url),'COMMAND_PAYLOAD_INVALID');
  return url;
 }

 // Compose immutable canonical institutionalNormVersions/{id} with non-mutating
 // editorial overlays and succession metadata stored on the instrument.
 // This guarantees sealed v1/v2 version hashes never drift for enrollment,
 // board effects, documentary links, or import recognition consumers.
 function effectiveVersion(version,instrument){
  if(!version)return null;
  const vid=versionDocId(version);
  const ov=instrument?.editorialOverlays?.[vid]||instrument?.editorialOverlays?.[version.id]||null;
  const sup=instrument?.supersededVersions?.[vid]||instrument?.supersededVersions?.[version.id]||null;
  return {
   ...version,
   id:vid,
   legacyNormId:version.id,
   officialDenomination:version.officialDenomination||version.label||(/^OFICIAL_\d{8}$/.test(version.version||'')&&instrument?.officialDenomination?instrument.officialDenomination:version.version),
   editorialRevision:ov?.editorialRevision??(version.editorialRevision||1),
   officialFile:ov?.officialFile??(version.officialFile||null),
   publicUrl:ov?.publicUrl??(version.publicUrl||version.pdfUrl||''),
   lastEditorialSummary:ov?.lastEditorialSummary??(version.lastEditorialSummary||null),
   lastEditorialPublishedAt:ov?.lastEditorialPublishedAt??(version.lastEditorialPublishedAt||null),
   lastEditorialOperationId:ov?.lastEditorialOperationId??(version.lastEditorialOperationId||null),
   lastEditorialAuthorPersonId:ov?.lastEditorialAuthorPersonId??(version.lastEditorialAuthorPersonId||null),
   conferenceOutcome:ov?.conferenceOutcome??(version.conferenceOutcome||null),
   contestationsSummary:ov?.contestationsSummary??(version.contestationsSummary||[]),
   editorialRevisions:ov?.editorialRevisions??(version.editorialRevisions||[]),
   supersededByVersionId:sup?.supersededByVersionId??(version.supersededByVersionId||null)
  };
 }

 function versionValidityState(version,allVersions,instrument,todayDate){
  if(instrument?.lifecycleState==='ARCHIVED')return 'ARQUIVADA';
  if(instrument?.revocation?.effectiveFrom&&instrument.revocation.effectiveFrom<=todayDate)return 'REVOGADA';
  if(instrument?.lifecycleState==='REVOKED'&&(!instrument.revocation?.effectiveFrom||instrument.revocation.effectiveFrom<=todayDate))return 'REVOGADA';
  if(instrument?.replacement?.effectiveFrom&&instrument.replacement.effectiveFrom<=todayDate)return 'HISTORICA';
  if(instrument?.lifecycleState==='REPLACED'&&(!instrument.replacement?.effectiveFrom||instrument.replacement.effectiveFrom<=todayDate))return 'HISTORICA';
  if(version.status==='REVOKED')return 'REVOGADA';
  if(version.effectiveFrom>todayDate)return 'VIGENCIA_FUTURA';
  const vid=versionDocId(version);
  const sup=instrument?.supersededVersions?.[vid]||(version.legacyNormId?instrument?.supersededVersions?.[version.legacyNormId]:null);
  if(sup&&sup.effectiveFrom<=todayDate)return 'HISTORICA';
  const hasEffectiveSuccessor=allVersions.some(other=>versionDocId(other)!==vid&&other.status!=='REVOKED'&&other.effectiveFrom<=todayDate&&(other.supersedesVersionId===vid||(other.effectiveFrom>version.effectiveFrom||(other.effectiveFrom===version.effectiveFrom&&(other.publishedAt||0)>(version.publishedAt||0)))));
  if(hasEffectiveSuccessor)return 'HISTORICA';
  return 'VIGENTE';
 }

 function instrumentVersions(get,instrument){
  return (instrument.versionIds||[]).map(id=>effectiveVersion(get('institutionalNormVersions/'+id),instrument)).filter(Boolean);
 }

 // Shared canonical resolver for normative validity and succession across all
 // Core domains (Directory/Norms, Enrollment, Board Effects, Governance).
 // Distinguishes immutable historical records (which retain status:'CURRENT'
 // so sealed hashes never drift) from actual current normative authority.
 function resolveVersionStatus(get,versionId,now){
  const v=get('institutionalNormVersions/'+versionId);
  if(!v)return {exists:false,managedByInstrument:false,validityState:'MISSING',isCurrent:false,historical:false,superseded:false,revoked:false,replaced:false,future:false,supersededEffectiveFrom:null,supersededByVersionId:null,effectiveFrom:null,approvalValid:false};
  const vid=versionDocId(v);
  const a=v.approvalRef?get('institutionalNormApprovals/'+v.approvalRef):null;
  const todayDate=Cal.civilDate(now);
  const inst=(v.instrumentId?get('institutionalNormInstruments/'+v.instrumentId):null)||findInstrumentByVersion(get,versionId);
  const isNonNormative=!!(Cat&&inst&&Cat.instrumentCategory(inst)!=='NORMATIVE');
  const approvalValid=(isNonNormative&&!v.approvalRef)?true:!!(a&&a.active===true&&(a.normId===v.id||a.normId===vid)&&(!v.version||a.version===v.version)&&a.immutableVersionRef===v.immutableVersionRef);
  if(inst&&inst.schemaVersion==='institutional-norm-instrument-v1'){
   const versions=instrumentVersions(get,inst);
   const eff=effectiveVersion(v,inst);
   const state=versionValidityState(eff,versions,inst,todayDate);
   const sup=inst.supersededVersions?.[versionId]||inst.supersededVersions?.[v.id]||null;
   const revokedNow=!!(inst.revocation?.effectiveFrom&&inst.revocation.effectiveFrom<=todayDate)||(inst.lifecycleState==='REVOKED'&&!inst.revocation?.effectiveFrom);
   const replacedNow=!!(inst.replacement?.effectiveFrom&&inst.replacement.effectiveFrom<=todayDate)||(inst.lifecycleState==='REPLACED'&&!inst.replacement?.effectiveFrom);
   const effectiveSuccessor=versions.find(other=>other.id!==eff.id&&other.status!=='REVOKED'&&other.effectiveFrom<=todayDate&&(other.supersedesVersionId===eff.id||(other.effectiveFrom>eff.effectiveFrom||(other.effectiveFrom===eff.effectiveFrom&&(other.publishedAt||0)>(eff.publishedAt||0)))))||null;
   const supersededEffectiveFrom=revokedNow?(inst.revocation?.effectiveFrom||todayDate):replacedNow?(inst.replacement?.effectiveFrom||todayDate):(sup&&sup.effectiveFrom<=todayDate?sup.effectiveFrom:(effectiveSuccessor?effectiveSuccessor.effectiveFrom:null));
   const supersededByVersionId=sup?.supersededByVersionId||effectiveSuccessor?.id||null;
   return {
    exists:true,managedByInstrument:true,instrumentId:inst.id,
    validityState:state,
    isCurrent:state==='VIGENTE'&&v.status==='CURRENT'&&approvalValid,
    historical:state==='HISTORICA',
    superseded:state==='HISTORICA',
    revoked:state==='REVOGADA',
    replaced:replacedNow,
    future:state==='VIGENCIA_FUTURA',
    supersededEffectiveFrom,supersededByVersionId,
    effectiveFrom:v.effectiveFrom||null,approvalValid
   };
  }
  // Legacy unmanaged v1 fallback (preserves exact pre-existing contracts).
  const validEff=Cal.validDate(v.effectiveFrom);
  const future=validEff&&v.effectiveFrom>todayDate;
  const revoked=v.status==='REVOKED';
  const isCurrent=v.status==='CURRENT'&&approvalValid&&validEff&&!future;
  const state=revoked?'REVOGADA':future?'VIGENCIA_FUTURA':isCurrent?'VIGENTE':'HISTORICA';
  return {exists:true,managedByInstrument:false,instrumentId:v.instrumentId||null,validityState:state,isCurrent,historical:state==='HISTORICA',superseded:false,revoked,replaced:false,future,supersededEffectiveFrom:null,supersededByVersionId:null,effectiveFrom:v.effectiveFrom||null,approvalValid};
 }

 function versionAccessLevel(version,instrument){
  if(version&&ACCESS_LEVELS.includes(version.accessLevel))return version.accessLevel;
  return instrument&&ACCESS_LEVELS.includes(instrument.publicAccess)?instrument.publicAccess:'MEMBERS_ONLY';
 }

 function hiddenPublicProjection(existingPub,instrument,hiddenStatus){
  const cat=Cat?Cat.instrumentCategory(instrument):'NORMATIVE';
  const fallbackType=cat==='POLICY'?'Política Institucional':cat==='GUIDANCE'?'Documento Orientativo':cat==='REFERENCE'?'Documento de Referência':'Documento Normativo';
  const base=existingPub||{};
  return {
   id:base.id||instrument.id,
   schemaVersion:'geapa-public-document-v1',
   published:false,
   sanitized:true,
   type:base.type||fallbackType,
   code:base.code||instrument.code||instrument.id,
   title:base.title||instrumentDisplayLabel(instrument),
   summary:'',
   status:hiddenStatus,
   validityState:hiddenStatus,
   year:Number.isInteger(base.year)?base.year:2026,
   publicUrl:null,
   order:Number.isInteger(base.order)?base.order:(Number.isInteger(instrument.publicOrder)?instrument.publicOrder:100),
   ...(cat!=='NORMATIVE'?{documentCategory:cat,documentSubtype:instrument.documentSubtype||instrument.kind}:{}),
   versionId:base.versionId||instrument.latestPublishedVersionId||instrument.currentVersionId||'',
   versionLabel:base.versionLabel||'',
   officialDenomination:base.officialDenomination||instrumentDisplayLabel(instrument),
   editorialRevision:Number.isInteger(base.editorialRevision)?base.editorialRevision:1,
   approvedOn:base.approvedOn||null,
   effectiveFrom:base.effectiveFrom||'',
   publishedAt:Number.isSafeInteger(base.publishedAt)?base.publishedAt:0,
   officialSha256:null,
   officialFileIntegrity:null,
   pendingEffectiveUpdate:null,
   upcomingVersion:null,
   historicalVersions:[]
  };
 }

 function publicDocumentProjection(get,instrument,now){
  const todayDate=Cal.civilDate(now);
  const existingPub=get('publicDocuments/'+instrument.id)||null;
  const resolvePublishedAt=(versionObj,existingNode)=>{
   if(Number.isSafeInteger(versionObj?.publishedAt)&&versionObj.publishedAt>0)return versionObj.publishedAt;
   if(existingNode&&existingNode.versionId===versionObj?.id&&Number.isSafeInteger(existingNode.publishedAt)&&existingNode.publishedAt>0)return existingNode.publishedAt;
   return 0;
  };
  const versions=instrumentVersions(get,instrument);
  if(!versions.length)return null;
  const cat=Cat?Cat.instrumentCategory(instrument):'NORMATIVE';
  const hasPublicBody=v=>!!(v&&(v.publicUrl||v.pdfUrl||(cat!=='NORMATIVE'&&v.structuredContent&&Array.isArray(v.structuredContent.sections)&&v.structuredContent.sections.length)));
  const enriched=versions.map(v=>({v,state:versionValidityState(v,versions,instrument,todayDate),isPublic:versionAccessLevel(v,instrument)==='PUBLIC'}));
  const isArchivedNow=instrument.lifecycleState==='ARCHIVED';
  const isRevokedNow=!!(instrument.revocation?.effectiveFrom&&instrument.revocation.effectiveFrom<=todayDate)||(instrument.lifecycleState==='REVOKED'&&!instrument.revocation?.effectiveFrom);
  const isReplacedNow=!!(instrument.replacement?.effectiveFrom&&instrument.replacement.effectiveFrom<=todayDate)||(instrument.lifecycleState==='REPLACED'&&!instrument.replacement?.effectiveFrom);
  const vigenteAll=enriched.find(x=>x.state==='VIGENTE')||null;
  const publicUpcoming=enriched.filter(x=>x.state==='VIGENCIA_FUTURA'&&x.isPublic&&hasPublicBody(x.v)).sort((a,b)=>a.v.effectiveFrom.localeCompare(b.v.effectiveFrom))[0]||null;
  const publicHistorical=enriched.filter(x=>x.state==='HISTORICA'&&x.isPublic&&hasPublicBody(x.v)).sort((a,b)=>b.v.effectiveFrom.localeCompare(a.v.effectiveFrom));
  const publicLast=enriched.filter(x=>x.isPublic&&hasPublicBody(x.v)).at(-1)||null;
  let primary=null;
  if(vigenteAll){
   if(vigenteAll.isPublic&&hasPublicBody(vigenteAll.v)){
    primary=vigenteAll;
   }else if(!isArchivedNow&&!isRevokedNow&&!isReplacedNow&&publicUpcoming){
    primary=publicUpcoming;
   }else{
    return null;
   }
  }else{
   primary=publicUpcoming||publicLast;
  }
  if(!primary||!primary.isPublic||!hasPublicBody(primary.v))return null;
  const primaryUrl=primary.v.publicUrl||primary.v.pdfUrl||'';
  const status=isArchivedNow?'ARQUIVADA':isRevokedNow?'REVOGADA':isReplacedNow?'SUBSTITUIDA':primary.state;
  const subtype=instrument.documentSubtype||instrument.kind;
  const typeLabel=cat==='POLICY'?'Política Institucional':cat==='GUIDANCE'?'Documento Orientativo':cat==='REFERENCE'?'Documento de Referência':instrument.kind==='REGIMENTO'?'Regimento Interno':instrument.kind==='NORMA_COMPLEMENTAR'?'Norma Complementar':'Documento Normativo';

  // Sanitized warning when an institutionally effective update/revocation is
  // undergoing conference (never exposes contestations, Atas, or admin notes).
  let pendingEffectiveUpdate=null;
  if(instrument.activeUpdateId&&status==='VIGENTE'){
   const au=get('institutionalNormUpdates/'+instrument.activeUpdateId);
   if(au&&['IN_CONFERENCE','CONTESTED'].includes(au.state)&&au.nature==='NORMATIVE'&&au.effectiveFrom<=todayDate){
    pendingEffectiveUpdate={
     operationKind:au.operationKind,
     effectiveFrom:au.effectiveFrom,
     approvedOn:au.approvedOn||null,
     officialDenomination:au.officialDenomination||au.targetVersionLabel,
     notice:'Há atualização normativa com vigência institucional em curso aguardando conclusão da publicação documental no Portal. Esta versão anterior não deve ser considerada inequivocamente atual.'
    };
   }
  }
  if(!pendingEffectiveUpdate&&instrument.pendingDocumentUpdate&&status==='VIGENTE'){
   const pdu=instrument.pendingDocumentUpdate;
   if(pdu.effectiveFrom&&pdu.effectiveFrom<=todayDate&&(!pdu.appliesToVersionId||pdu.appliesToVersionId===primary.v.id)){
    pendingEffectiveUpdate={
     operationKind:pdu.operationKind||'NORMATIVE_UPDATE',
     effectiveFrom:pdu.effectiveFrom,
     approvedOn:pdu.approvedOn||null,
     officialDenomination:pdu.officialDenomination||'Atualização normativa com vigência institucional em curso',
     notice:pdu.notice||'Há atualização normativa já aprovada e vigente institucionalmente aguardando registro documental no Portal. Esta edição anterior não deve ser considerada inequivocamente atual.'
    };
   }
  }

  const custodiedSha=v=>v?.officialFile?.fileId&&v?.officialFile?.sha256?v.officialFile.sha256:null;
  const versionIntegrity=v=>{
   const sha=custodiedSha(v);
   return {
    officialSha256:sha,
    officialFileName:sha?v.officialFile.name||null:null,
    officialFileSize:sha?v.officialFile.size||null:null,
    custodyVerifiedByCore:!!sha,
    externalUrlBytesVerified:false,
    correspondenceStatus:'EXTERNAL_URL_DECLARED_UNVERIFIED_BYTES',
    note:sha?'O SHA-256 certifica exclusivamente o PDF oficial sob custódia imutável do Core; o Core não busca nem verifica os bytes da URL pública externa.':'Versão cadastrada sem arquivo PDF custodiado no Core; apenas referência externa declarada, sem verificação automática de bytes.'
   };
  };

  // Historical lineage of replaced instruments (strictly classified as SUBSTITUIDA; only PUBLIC versions).
  const replacedInstruments=(instrument.replacedInstrumentIds||[]).map(rid=>{
   const oldInst=get('institutionalNormInstruments/'+rid);
   if(!oldInst)return null;
   const oldVers=instrumentVersions(get,oldInst).filter(v=>versionAccessLevel(v,oldInst)==='PUBLIC'&&(v.publicUrl||v.pdfUrl)).map(v=>({
    versionId:v.id,versionLabel:v.version,officialDenomination:v.officialDenomination||v.version,
    effectiveFrom:v.effectiveFrom,publicUrl:v.publicUrl||v.pdfUrl,
    officialSha256:custodiedSha(v),status:'SUBSTITUIDA'
   }));
   if(!oldVers.length)return null;
   return {instrumentId:oldInst.id,code:oldInst.code,title:oldInst.title,status:'SUBSTITUIDA',replacedEffectiveFrom:oldInst.replacement?.effectiveFrom||null,versions:oldVers};
  }).filter(Boolean);

  let safeParentId=null,safeAnnexLabel=null;
  const candParentId=Object.hasOwn(primary.v,'parentDocumentId')?(primary.v.parentDocumentId||null):(instrument.parentDocumentId||null);
  const candAnnexLabel=Object.hasOwn(primary.v,'annexLabel')?(primary.v.annexLabel||null):(instrument.annexLabel||null);
  const candOrder=Number.isInteger(primary.v.publicOrder)?primary.v.publicOrder:(Number.isInteger(instrument.publicOrder)?instrument.publicOrder:100);
  const candTitle=primary.state==='VIGENCIA_FUTURA'?(primary.v.shortName||primary.v.officialDenomination||instrumentDisplayLabel(instrument)):instrumentDisplayLabel(instrument);
  if(cat!=='NORMATIVE'&&candParentId){
   const par=get('institutionalNormInstruments/'+candParentId);
   if(par&&!['REVOKED','ARCHIVED'].includes(par.lifecycleState)){
    const parVers=instrumentVersions(get,par);
    const parVig=parVers.find(pv=>versionValidityState(pv,parVers,par,todayDate)==='VIGENTE');
    const parHasPublic=parVig?versionAccessLevel(parVig,par)==='PUBLIC':parVers.some(pv=>versionAccessLevel(pv,par)==='PUBLIC'&&versionValidityState(pv,parVers,par,todayDate)==='VIGENCIA_FUTURA');
    if(parHasPublic){safeParentId=candParentId;safeAnnexLabel=candAnnexLabel;}
   }
  }

  const upcomingPublic=status==='VIGENTE'&&publicUpcoming&&primary.v.id!==publicUpcoming.v.id?publicUpcoming:null;
  const primarySha=custodiedSha(primary.v);
  return {
   id:instrument.id,
   schemaVersion:'geapa-public-document-v1',
   published:status==='VIGENTE'||status==='VIGENCIA_FUTURA',
   sanitized:true,
   type:typeLabel,
   code:instrument.code,
   title:candTitle,
   summary:primary.v.publicSummary||primary.v.summary||instrument.description||'',
   status,
   validityState:status,
   year:Number(primary.v.effectiveFrom.slice(0,4)),
   publicUrl:primaryUrl||null,
   order:candOrder,
   ...(cat!=='NORMATIVE'?{
    documentCategory:cat,
    documentSubtype:subtype,
    ...(instrument.publicSlug?{publicSlug:instrument.publicSlug}:{}),
    canonicalFormat:primary.v.canonicalFormat||instrument.canonicalFormat||'STRUCTURED_TEXT',
    ...(primary.v.structuredContent?{structuredContent:primary.v.structuredContent}:{}),
    ...(primary.v.manifestationConfig?.mode?{manifestationMode:primary.v.manifestationConfig.mode}:{}),
    ...(safeParentId?{parentDocumentId:safeParentId}:{}),
    ...(safeParentId&&safeAnnexLabel?{annexLabel:safeAnnexLabel}:{}),
    ...(primary.v.versionNumber?{versionNumber:primary.v.versionNumber}:{})
   }:{}),
   versionId:primary.v.id,
   versionLabel:primary.v.version,
   officialDenomination:primary.v.officialDenomination||primary.v.version,
   editorialRevision:primary.v.editorialRevision||1,
   approvedOn:primary.v.approvedOn||null,
   effectiveFrom:primary.v.effectiveFrom,
   publishedAt:resolvePublishedAt(primary.v,existingPub),
   officialSha256:primarySha,
   officialFileIntegrity:versionIntegrity(primary.v),
   pendingEffectiveUpdate,
   upcomingVersion:upcomingPublic?{
    versionId:upcomingPublic.v.id,
    versionLabel:upcomingPublic.v.version,
    officialDenomination:upcomingPublic.v.officialDenomination||upcomingPublic.v.version,
    title:instrument.title,
    summary:upcomingPublic.v.publicSummary||upcomingPublic.v.summary||'',
    approvedOn:upcomingPublic.v.approvedOn||null,
    effectiveFrom:upcomingPublic.v.effectiveFrom,
    publishedAt:resolvePublishedAt(upcomingPublic.v,existingPub?.upcomingVersion||null),
    publicUrl:cat!=='NORMATIVE'?(upcomingPublic.v.publicUrl||upcomingPublic.v.pdfUrl||null):(upcomingPublic.v.publicUrl||upcomingPublic.v.pdfUrl),
    officialSha256:custodiedSha(upcomingPublic.v),
    ...(cat!=='NORMATIVE'&&upcomingPublic.v.versionNumber?{versionNumber:upcomingPublic.v.versionNumber}:{}),
    status:'VIGENCIA_FUTURA'
   }:null,
   historicalVersions:publicHistorical.map(x=>({
    versionId:x.v.id,
    versionLabel:x.v.version,
    officialDenomination:x.v.officialDenomination||x.v.version,
    editorialRevision:x.v.editorialRevision||1,
    approvedOn:x.v.approvedOn||null,
    effectiveFrom:x.v.effectiveFrom,
    publishedAt:x.v.publishedAt||0,
    summary:x.v.publicSummary||x.v.summary||'',
    publicUrl:cat!=='NORMATIVE'?(x.v.publicUrl||x.v.pdfUrl||null):(x.v.publicUrl||x.v.pdfUrl),
    officialSha256:custodiedSha(x.v),
    ...(cat!=='NORMATIVE'&&x.v.versionNumber?{versionNumber:x.v.versionNumber}:{}),
    status:'HISTORICA'
   })),
   ...(replacedInstruments.length?{replacedInstruments}:{})
  };
 }

 function contentForHash(u){
  return {instrumentId:u.instrumentId,operationKind:u.operationKind,nature:u.nature,baseVersionId:u.baseVersionId,baseVersionHash:u.baseVersionHash,targetVersionLabel:u.targetVersionLabel,officialDenomination:u.officialDenomination||u.targetVersionLabel,proposalRevision:u.proposalRevision,summary:u.summary,approvedOn:u.approvedOn,effectiveFrom:u.effectiveFrom,publicUrl:u.publicUrl,officialSha256:u.officialFile?.sha256||null,minutesSha256:u.minutesEvidence?.file?.sha256||u.minutesEvidence?.sha256||null,requiresMemberAcknowledgment:u.requiresMemberAcknowledgment,replacementTargetId:u.replacementTargetId||null};
 }

 function assertUrlCorrespondence(publicUrl,newSha,prevUrl,prevSha){
  if(publicUrl&&prevUrl&&publicUrl===prevUrl&&prevSha&&newSha&&newSha!==prevSha){
   N(false,'PUBLIC_URL_CORRESPONDENCE_CONFLICT');
  }
 }

 function prepare(get,o,input){
  N(input&&typeof input==='object'&&!Array.isArray(input)&&ACTIONS.includes(input.action),'COMMAND_TYPE_INVALID');
  const now=o.clock();
  const {c,auth,competence}=authorize(get,o,input.action,input.boardId||null,true,false);
  const idx=indexState(get);
  if(isDocAction(input.action)){
   return Cat.prepareDocAction(get,o,input,{c,auth,competence,idx,Cal,now,validatePdfUpload,validatePublicUrl,assertUrlCorrespondence,effectiveVersion,versionDocId,versionAccessLevel});
  }
  const calData=readCalendarHolidays(get,c);

  if(input.action==='NORM_INSTRUMENT_REGISTER'){
   C.exact(input,['action','boardId','instrumentId','kind','code','title','description','publicAccess','publicOrder','targetVersionLabel','summary','approvedOn','effectiveFrom','officialPdf','minutesEvidence','publicUrl',...(Object.hasOwn(input,'officialDenomination')?['officialDenomination']:[]),...(Object.hasOwn(input,'shortName')?['shortName']:[]),...(Object.hasOwn(input,'number')?['number']:[]),...(Object.hasOwn(input,'year')?['year']:[]),...(Object.hasOwn(input,'requiresMemberAcknowledgment')?['requiresMemberAcknowledgment']:[])]);
   N(C.id(input.instrumentId)&&KINDS.includes(input.kind)&&text(input.code,2,40)&&text(input.title,5,240)&&text(input.description,5,1000)&&ACCESS_LEVELS.includes(input.publicAccess)&&Number.isInteger(input.publicOrder)&&input.publicOrder>=0&&input.publicOrder<=999,'COMMAND_PAYLOAD_INVALID');
   N(text(input.targetVersionLabel,1,40)&&text(input.summary,10,2000)&&Cal.validDate(input.approvedOn)&&Cal.validDate(input.effectiveFrom),'COMMAND_PAYLOAD_INVALID');
   // Mandatory member communication for all material normative changes (derived by Core).
   if(Object.hasOwn(input,'requiresMemberAcknowledgment'))N(input.requiresMemberAcknowledgment===true,'COMMAND_PAYLOAD_INVALID');
   const officialDenomination=Object.hasOwn(input,'officialDenomination')&&input.officialDenomination!==null&&input.officialDenomination!==''?input.officialDenomination:(input.kind==='REGIMENTO'?'Regimento Interno':input.targetVersionLabel);
   N(text(officialDenomination,1,200),'COMMAND_PAYLOAD_INVALID');
   const shortName=Object.hasOwn(input,'shortName')&&input.shortName!==null&&input.shortName!==''?input.shortName:null;
   if(shortName!==null)N(text(shortName,2,120),'COMMAND_PAYLOAD_INVALID');
   const number=Object.hasOwn(input,'number')&&input.number!==null&&input.number!==''?String(input.number).trim():null;
   if(number!==null)N(/^[A-Za-z0-9./-]{1,20}$/.test(number),'COMMAND_PAYLOAD_INVALID');
   const year=Object.hasOwn(input,'year')&&input.year!==null?input.year:null;
   if(year!==null)N(Number.isInteger(year)&&year>=2000&&year<=2100,'COMMAND_PAYLOAD_INVALID');
   N(!get('institutionalNormInstruments/'+input.instrumentId),'OPERATION_CONFLICT');
   N(c.documentFilesEnabled===true,'PILOT_DISABLED');
   const officialUpload=validatePdfUpload(input.officialPdf,'Documento normativo oficial (PDF)');
   const minutes=validateMinutesEvidence(get,o,input.kind,input.minutesEvidence,auth);
   const publicUrl=validatePublicUrl(input.publicUrl);
   const deadline=Cal.computeDeadline(now,c.conferenceBusinessDays,c.holidays,calData.meta);
   const notified=competence.composition.people.filter(p=>p.personId!==competence.personId).map(p=>p.personId);
   N(notified.length>0,'BOARD_COMPOSITION_UNAVAILABLE');
   return {
    c,auth,competence,idx,
    uploads:{official:officialUpload,minutes:minutes.mode==='UPLOADED_ATTACHMENT'?minutes.upload:null},
    minutesPrepared:minutes,officialDenomination,shortName,number,year,requiresAck:true,deadline,notified,publicUrl,
    beforeValue:'Novo instrumento normativo ('+input.instrumentId+')',
    value:input.title+' · '+officialDenomination+' · Registro inicial normativo · conferência até '+deadline.endCivilDate+' (America/Cuiaba)',
    documentHash:hash({idxRevision:idx.revision,action:input.action,instrumentId:input.instrumentId,code:input.code,title:input.title,version:input.targetVersionLabel,officialDenomination,shortName,number,year,approvedOn:input.approvedOn,effectiveFrom:input.effectiveFrom,officialSha256:officialUpload.upload.sha256,minutesSha256:minutes.mode==='UPLOADED_ATTACHMENT'?minutes.upload.upload.sha256:minutes.sha256})
   };
  }

  if(input.action==='NORM_METADATA_UPDATE'){
   C.exact(input,['action','boardId','instrumentId','expectedInstrumentRevision','shortName','description','reason']);
   N(C.id(input.instrumentId)&&C.rev(input.expectedInstrumentRevision)&&text(input.description,5,1000)&&text(input.reason,5,1000),'COMMAND_PAYLOAD_INVALID');
   const shortName=input.shortName===null||input.shortName===''?null:input.shortName;
   if(shortName!==null)N(text(shortName,2,120),'COMMAND_PAYLOAD_INVALID');
   const instrument=get('institutionalNormInstruments/'+input.instrumentId);
   N(instrument&&instrument.schemaVersion==='institutional-norm-instrument-v1','RESOURCE_NOT_FOUND');
   N(instrument.revision===input.expectedInstrumentRevision,'REVISION_CONFLICT');
   N(instrument.lifecycleState==='ACTIVE','INSTRUMENT_REVOKED');
   N((instrument.shortName||null)!==shortName||instrument.description!==input.description,'COMMAND_PAYLOAD_INVALID');
   return {
    c,auth,competence,idx,instrument,shortName,description:input.description,reason:input.reason,
    beforeValue:instrumentDisplayLabel(instrument)+' · '+instrument.description.slice(0,120),
    value:(shortName||instrumentDisplayLabel({...instrument,shortName}))+' · '+input.description.slice(0,120)+' (apenas metadados cadastrais; sem conferência ou alteração de vigência)',
    documentHash:hash({instrumentHash:hash(instrument),action:input.action,shortName,description:input.description,reason:input.reason})
   };
  }

  if(input.action==='NORM_UPDATE_SUBMIT'){
   C.exact(input,['action','boardId','instrumentId','expectedInstrumentRevision','nature','operationKind','baseVersionId','targetVersionLabel','summary','approvedOn','effectiveFrom','officialPdf','minutesEvidence','publicUrl',...(Object.hasOwn(input,'officialDenomination')?['officialDenomination']:[]),...(Object.hasOwn(input,'requiresMemberAcknowledgment')?['requiresMemberAcknowledgment']:[]),...(Object.hasOwn(input,'replacementTargetId')?['replacementTargetId']:[])]);
   N(C.id(input.instrumentId)&&C.rev(input.expectedInstrumentRevision)&&['EDITORIAL','NORMATIVE'].includes(input.nature)&&['EDITORIAL_UPDATE','NORMATIVE_UPDATE','REPLACEMENT'].includes(input.operationKind),'COMMAND_PAYLOAD_INVALID');
   N((input.nature==='EDITORIAL'&&input.operationKind==='EDITORIAL_UPDATE')||(input.nature==='NORMATIVE'&&['NORMATIVE_UPDATE','REPLACEMENT'].includes(input.operationKind)),'COMMAND_PAYLOAD_INVALID');
   N(text(input.summary,10,2000),'COMMAND_PAYLOAD_INVALID');
   const instrument=get('institutionalNormInstruments/'+input.instrumentId);
   N(instrument&&instrument.schemaVersion==='institutional-norm-instrument-v1','RESOURCE_NOT_FOUND');
   N((Cat?Cat.instrumentCategory(instrument):'NORMATIVE')==='NORMATIVE','PROCEDURE_STATE_INVALID');
   N(instrument.revision===input.expectedInstrumentRevision,'REVISION_CONFLICT');
   N(instrument.lifecycleState==='ACTIVE','INSTRUMENT_REVOKED');
   N(!instrument.activeUpdateId,'UPDATE_CONFLICT_ACTIVE');
   N(C.id(input.baseVersionId)&&instrument.versionIds.includes(input.baseVersionId),'NORMATIVE_VERSION_CONFLICT');
   const rawBase=get('institutionalNormVersions/'+input.baseVersionId);
   N(rawBase,'NORMATIVE_VERSION_CONFLICT');
   const baseVersion=effectiveVersion(rawBase,instrument);
   N(c.documentFilesEnabled===true,'PILOT_DISABLED');
   const officialUpload=validatePdfUpload(input.officialPdf,'Novo arquivo da norma (PDF)');
   let minutes=null,approvedOn=null,effectiveFrom=baseVersion.effectiveFrom,targetVersionLabel=baseVersion.version,officialDenomination=baseVersion.officialDenomination||baseVersion.version,requiresAck=false,replacementTarget=null;
   if(input.nature==='EDITORIAL'){
    N(input.minutesEvidence===null&&input.approvedOn===null,'COMMAND_PAYLOAD_INVALID');
    N(input.effectiveFrom===null||input.effectiveFrom===baseVersion.effectiveFrom,'COMMAND_PAYLOAD_INVALID');
    if(Object.hasOwn(input,'requiresMemberAcknowledgment'))N(input.requiresMemberAcknowledgment===false,'COMMAND_PAYLOAD_INVALID');
    approvedOn=baseVersion.approvedOn||null;
    effectiveFrom=baseVersion.effectiveFrom;
    targetVersionLabel=baseVersion.version;
    officialDenomination=baseVersion.officialDenomination||baseVersion.version;
    requiresAck=false;
   }else{
    N(text(input.targetVersionLabel,1,40)&&Cal.validDate(input.approvedOn)&&Cal.validDate(input.effectiveFrom),'COMMAND_PAYLOAD_INVALID');
    // Mandatory member communication derived by Core (operator cannot suppress).
    if(Object.hasOwn(input,'requiresMemberAcknowledgment'))N(input.requiresMemberAcknowledgment===true,'COMMAND_PAYLOAD_INVALID');
    officialDenomination=Object.hasOwn(input,'officialDenomination')&&input.officialDenomination!==null&&input.officialDenomination!==''?input.officialDenomination:input.targetVersionLabel;
    N(text(officialDenomination,1,200),'COMMAND_PAYLOAD_INVALID');
    minutes=validateMinutesEvidence(get,o,instrument.kind,input.minutesEvidence,auth);
    approvedOn=input.approvedOn;
    effectiveFrom=input.effectiveFrom;
    targetVersionLabel=input.targetVersionLabel;
    requiresAck=true;
    if(input.operationKind==='REPLACEMENT'){
     N(C.id(input.replacementTargetId)&&input.replacementTargetId!==instrument.id,'COMMAND_PAYLOAD_INVALID');
     replacementTarget=get('institutionalNormInstruments/'+input.replacementTargetId);
     N(replacementTarget&&replacementTarget.lifecycleState==='ACTIVE'&&!replacementTarget.activeUpdateId,'RESOURCE_NOT_FOUND');
    }
   }
   const publicUrl=validatePublicUrl(input.publicUrl);
   assertUrlCorrespondence(publicUrl,officialUpload.upload.sha256,baseVersion.publicUrl||baseVersion.pdfUrl||'',baseVersion.officialFile?.sha256||baseVersion.contentHash||null);
   const deadline=Cal.computeDeadline(now,c.conferenceBusinessDays,c.holidays,calData.meta);
   const notified=competence.composition.people.filter(p=>p.personId!==competence.personId).map(p=>p.personId);
   N(notified.length>0,'BOARD_COMPOSITION_UNAVAILABLE');
   return {
    c,auth,competence,idx,instrument,baseVersion,rawBase,replacementTarget,
    uploads:{official:officialUpload,minutes:minutes?.mode==='UPLOADED_ATTACHMENT'?minutes.upload:null},
    minutesPrepared:minutes,approvedOn,effectiveFrom,targetVersionLabel,officialDenomination,requiresAck,deadline,notified,publicUrl,
    beforeValue:instrument.title+' · referência '+baseVersion.officialDenomination+' ('+baseVersion.version+' · rev. '+(baseVersion.editorialRevision||1)+')',
    value:(input.nature==='EDITORIAL'?'Revisão editorial':'Nova versão normativa '+officialDenomination+' ('+targetVersionLabel+')')+' · vigência '+effectiveFrom+' · conferência até '+deadline.endCivilDate+' (America/Cuiaba)',
    documentHash:hash({instrumentHash:hash(instrument),baseVersionHash:hash(rawBase),nature:input.nature,operationKind:input.operationKind,targetVersionLabel,officialDenomination,approvedOn,effectiveFrom,publicUrl,summary:input.summary,officialSha256:officialUpload.upload.sha256,minutesSha256:minutes?(minutes.mode==='UPLOADED_ATTACHMENT'?minutes.upload.upload.sha256:minutes.sha256):null})
   };
  }

  if(input.action==='NORM_INSTRUMENT_REVOKE'){
   C.exact(input,['action','boardId','instrumentId','expectedInstrumentRevision','summary','approvedOn','effectiveFrom','minutesEvidence',...(Object.hasOwn(input,'requiresMemberAcknowledgment')?['requiresMemberAcknowledgment']:[])]);
   N(C.id(input.instrumentId)&&C.rev(input.expectedInstrumentRevision)&&text(input.summary,10,2000)&&Cal.validDate(input.approvedOn)&&Cal.validDate(input.effectiveFrom),'COMMAND_PAYLOAD_INVALID');
   if(Object.hasOwn(input,'requiresMemberAcknowledgment'))N(input.requiresMemberAcknowledgment===true,'COMMAND_PAYLOAD_INVALID');
   const instrument=get('institutionalNormInstruments/'+input.instrumentId);
   N(instrument&&instrument.schemaVersion==='institutional-norm-instrument-v1','RESOURCE_NOT_FOUND');
   N((Cat?Cat.instrumentCategory(instrument):'NORMATIVE')==='NORMATIVE','PROCEDURE_STATE_INVALID');
   N(instrument.revision===input.expectedInstrumentRevision,'REVISION_CONFLICT');
   N(instrument.lifecycleState==='ACTIVE','INSTRUMENT_REVOKED');
   N(!instrument.activeUpdateId,'UPDATE_CONFLICT_ACTIVE');
   N(instrument.kind!=='REGIMENTO','COMMAND_PAYLOAD_INVALID');
   const rawBase=instrument.currentVersionId?get('institutionalNormVersions/'+instrument.currentVersionId):get('institutionalNormVersions/'+(instrument.versionIds||[]).at(-1));
   N(rawBase,'NORMATIVE_VERSION_CONFLICT');
   const baseVersion=effectiveVersion(rawBase,instrument);
   const minutes=validateMinutesEvidence(get,o,instrument.kind,input.minutesEvidence,auth);
   const deadline=Cal.computeDeadline(now,c.conferenceBusinessDays,c.holidays,calData.meta);
   const notified=competence.composition.people.filter(p=>p.personId!==competence.personId).map(p=>p.personId);
   N(notified.length>0,'BOARD_COMPOSITION_UNAVAILABLE');
   return {
    c,auth,competence,idx,instrument,baseVersion,rawBase,
    uploads:{official:null,minutes:minutes.mode==='UPLOADED_ATTACHMENT'?minutes.upload:null},
    minutesPrepared:minutes,approvedOn:input.approvedOn,effectiveFrom:input.effectiveFrom,targetVersionLabel:baseVersion.version,officialDenomination:baseVersion.officialDenomination||baseVersion.version,requiresAck:true,deadline,notified,publicUrl:'',
    beforeValue:instrument.title+' · '+instrument.lifecycleState,
    value:'Revogação integral · vigência '+input.effectiveFrom+' · conferência até '+deadline.endCivilDate+' (America/Cuiaba)',
    documentHash:hash({instrumentHash:hash(instrument),action:input.action,approvedOn:input.approvedOn,effectiveFrom:input.effectiveFrom,summary:input.summary,minutesSha256:minutes.mode==='UPLOADED_ATTACHMENT'?minutes.upload.upload.sha256:minutes.sha256})
   };
  }

  if(input.action==='NORM_UPDATE_CONTEST'){
   C.exact(input,['action','boardId','updateId','expectedUpdateRevision','contentHash','reason']);
   N(C.id(input.updateId)&&C.rev(input.expectedUpdateRevision)&&hex(input.contentHash)&&text(input.reason,10,1500),'COMMAND_PAYLOAD_INVALID');
   const update=get('institutionalNormUpdates/'+input.updateId);
   N(update&&update.schemaVersion==='institutional-norm-update-v1','RESOURCE_NOT_FOUND');
   N(update.revision===input.expectedUpdateRevision&&update.contentHash===input.contentHash,'REVISION_CONFLICT');
   N(update.state==='IN_CONFERENCE','PROCEDURE_STATE_INVALID');
   N(now<update.conference.endsAt,'CONFERENCE_EXPIRED');
   N(update.authorPersonId!==competence.personId,'SELF_CONTESTATION_DENIED');
   N(update.boardId===competence.boardId,'AUTHORIZATION_DENIED');
   const instrument=get('institutionalNormInstruments/'+update.instrumentId);
   return {
    c,auth,competence,idx,update,instrument,
    beforeValue:update.instrumentTitle+' · Em conferência (revisão '+update.proposalRevision+')',
    value:'Contestação registrada · publicação suspensa exclusivamente para esta proposta',
    documentHash:hash({updateHash:hash(update),reason:input.reason,contestant:competence.personId})
   };
  }

  if(input.action==='NORM_UPDATE_RESOLVE'){
   C.exact(input,['action','boardId','updateId','expectedUpdateRevision','resolutionMode','rationale','basis',...(input.resolutionMode==='REVISE_CONTENT'?['summary','officialPdf','minutesEvidence','approvedOn','effectiveFrom','targetVersionLabel','publicUrl',...(Object.hasOwn(input,'officialDenomination')?['officialDenomination']:[])]:[])]);
   N(C.id(input.updateId)&&C.rev(input.expectedUpdateRevision)&&['REVISE_CONTENT','RESUME_WITHOUT_CONTENT_CHANGE'].includes(input.resolutionMode)&&text(input.rationale,10,2000)&&text(input.basis,5,1000),'COMMAND_PAYLOAD_INVALID');
   const update=get('institutionalNormUpdates/'+input.updateId);
   N(update&&update.schemaVersion==='institutional-norm-update-v1','RESOURCE_NOT_FOUND');
   N(update.revision===input.expectedUpdateRevision,'REVISION_CONFLICT');
   N(update.state==='CONTESTED'&&update.contestations.some(x=>x.status==='OPEN'),'PROCEDURE_STATE_INVALID');
   N(update.boardId===competence.boardId,'AUTHORIZATION_DENIED');
   const instrument=get('institutionalNormInstruments/'+update.instrumentId);
   const deadline=Cal.computeDeadline(now,c.conferenceBusinessDays,c.holidays,calData.meta);
   const notified=competence.composition.people.filter(p=>p.personId!==competence.personId).map(p=>p.personId);
   N(notified.length>0,'BOARD_COMPOSITION_UNAVAILABLE');
   let uploads={official:null,minutes:null},minutesPrepared=null,revisedSummary=update.summary,revisedApprovedOn=update.approvedOn,revisedEffectiveFrom=update.effectiveFrom,revisedVersionLabel=update.targetVersionLabel,revisedOfficialDenomination=update.officialDenomination||update.targetVersionLabel,revisedPublicUrl=update.publicUrl||'';
   if(input.resolutionMode==='REVISE_CONTENT'){
    N(text(input.summary,10,2000),'COMMAND_PAYLOAD_INVALID');
    revisedSummary=input.summary;
    if(input.officialPdf){
     N(c.documentFilesEnabled===true,'PILOT_DISABLED');
     uploads.official=validatePdfUpload(input.officialPdf,'Nova revisão do documento normativo (PDF)');
    }
    if(update.nature==='NORMATIVE'){
     N(Cal.validDate(input.approvedOn)&&Cal.validDate(input.effectiveFrom),'COMMAND_PAYLOAD_INVALID');
     revisedApprovedOn=input.approvedOn;revisedEffectiveFrom=input.effectiveFrom;
     if(update.operationKind!=='REVOCATION'){
      N(text(input.targetVersionLabel,1,40),'COMMAND_PAYLOAD_INVALID');
      revisedVersionLabel=input.targetVersionLabel;
      if(Object.hasOwn(input,'officialDenomination')&&input.officialDenomination!==null&&input.officialDenomination!==''){
       N(text(input.officialDenomination,1,200),'COMMAND_PAYLOAD_INVALID');
       revisedOfficialDenomination=input.officialDenomination;
      }else if(input.targetVersionLabel!==update.targetVersionLabel&&revisedOfficialDenomination===update.targetVersionLabel){
       revisedOfficialDenomination=input.targetVersionLabel;
      }
     }
     if(input.minutesEvidence){
      minutesPrepared=validateMinutesEvidence(get,o,update.instrumentKind,input.minutesEvidence,auth);
      if(minutesPrepared.mode==='UPLOADED_ATTACHMENT')uploads.minutes=minutesPrepared.upload;
     }
    }
    if(input.publicUrl!==undefined)revisedPublicUrl=validatePublicUrl(input.publicUrl);
    const changed=revisedSummary!==update.summary||!!uploads.official||!!minutesPrepared||revisedApprovedOn!==update.approvedOn||revisedEffectiveFrom!==update.effectiveFrom||revisedVersionLabel!==update.targetVersionLabel||revisedOfficialDenomination!==(update.officialDenomination||update.targetVersionLabel)||revisedPublicUrl!==(update.publicUrl||'');
    N(changed,'COMMAND_PAYLOAD_INVALID');
    if(uploads.official){
     assertUrlCorrespondence(revisedPublicUrl,uploads.official.upload.sha256,update.publicUrl||'',update.officialFile?.sha256||null);
    }
   }
   return {
    c,auth,competence,idx,update,instrument,uploads,minutesPrepared,deadline,notified,
    revisedSummary,revisedApprovedOn,revisedEffectiveFrom,revisedVersionLabel,revisedOfficialDenomination,revisedPublicUrl,
    beforeValue:update.instrumentTitle+' · Contestado (revisão '+update.proposalRevision+')',
    value:(input.resolutionMode==='REVISE_CONTENT'?'Nova revisão da proposta (rev. '+(update.proposalRevision+1)+')':'Resolução institucional sem alteração de conteúdo')+' · reinício integral da conferência até '+deadline.endCivilDate+' (America/Cuiaba)',
    documentHash:hash({updateHash:hash(update),resolutionMode:input.resolutionMode,rationale:input.rationale,basis:input.basis,revisedSummary,revisedApprovedOn,revisedEffectiveFrom,revisedVersionLabel,revisedOfficialDenomination,revisedPublicUrl,officialSha256:uploads.official?.upload?.sha256||null,minutesSha256:uploads.minutes?.upload?.sha256||minutesPrepared?.sha256||null})
   };
  }

  // NORM_UPDATE_CANCEL
  C.exact(input,['action','boardId','updateId','expectedUpdateRevision','reason']);
  N(C.id(input.updateId)&&C.rev(input.expectedUpdateRevision)&&text(input.reason,10,1500),'COMMAND_PAYLOAD_INVALID');
  const update=get('institutionalNormUpdates/'+input.updateId);
  N(update&&update.schemaVersion==='institutional-norm-update-v1','RESOURCE_NOT_FOUND');
  N(update.revision===input.expectedUpdateRevision,'REVISION_CONFLICT');
  N(['IN_CONFERENCE','CONTESTED'].includes(update.state),'PROCEDURE_STATE_INVALID');
  N(update.boardId===competence.boardId,'AUTHORIZATION_DENIED');
  const instrument=get('institutionalNormInstruments/'+update.instrumentId);
  return {
   c,auth,competence,idx,update,instrument,
   beforeValue:update.instrumentTitle+' · '+update.state,
   value:'Cancelamento administrativo da proposta sem publicação (histórico preservado)',
   documentHash:hash({updateHash:hash(update),reason:input.reason})
  };
 }

 function preview(tx,o,input){
  const get=p=>tx.get(p).data(),now=o.clock(),p=prepare(get,o,input);
  return {
   action:input.action,beforeValue:p.beforeValue,value:p.value,
   documentHash:p.documentHash,epoch:p.c.epoch,controlRevision:p.c.revision,
   validUntil:Math.min(p.auth.validUntil,f4ServiceAvailability_().bound(p.c,now+60000)),
   competence:{personId:p.competence.personId,roleKey:p.competence.roleKey,actingAsPresident:p.competence.actingAsPresident},
   conference:p.deadline||null,publicUpdate:false
  };
 }

 function digest(config,uid,r){return hash({projectId:config.projectId,ownerUid:uid,commandType:TYPE,...r});}

 function status(tx,o,key){
  C.exact(key,['operationId','digest']);N(C.op(key.operationId)&&hex(key.digest),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),r=get('institutionalNormReceipts/'+key.operationId),owner=get('commandExecutorOwners/'+key.operationId);
  const {c}=authorize(get,o,r?.action||'NORM_UPDATE_SUBMIT',null,false,false);
  if(!r){N(!owner,'RECONCILIATION_REQUIRED');return {state:'NOT_ADMITTED',operationId:key.operationId};}
  N(r.ownerUid===o.identity.uid&&r.digest===key.digest&&r.projectId===o.config.projectId&&r.executor===c.executor&&r.state==='COMPLETED'&&owner?.ownerUid===r.ownerUid&&owner.digest===r.digest&&owner.executor===r.executor&&owner.commandType===TYPE,'ACCESS_REVOKED');
  return r.result;
 }

 function notifyRecipients(get,personIds,event,title,body,baseOperationId,metadata,now){
  const notif=f4MemberNotifications_(),writes=[];
  const safeTitle=String(title||'').trim().slice(0,200),safeBody=String(body||'').trim().slice(0,1950);
  const enrichedMeta={domain:'INSTITUTIONAL_NORMS',channelPolicy:'IN_APP_REQUIRED_MULTICHANNEL_READY',eventVersion:1,...metadata};
  for(const pid of [...new Set(personIds)].sort()){
   const opId=C.hash({kind:'NORM_NOTIF',baseOperationId,pid,event}).slice(0,32);
   const d=notif.delivery(get,{personId:pid,operationId:opId,event,title:safeTitle,body:safeBody,category:'NORMATIVO',metadata:enrichedMeta},now);
   writes.push(...d.writes);
  }
  return writes;
 }

 function execute(tx,o,r){
  C.exact(r,['operationId','input','documentHash','epoch','controlRevision','validUntil','digest']);
  N(C.op(r.operationId)&&hex(r.digest)&&hex(r.documentHash),'COMMAND_PAYLOAD_INVALID');
  const {digest:given,...semantic}=r;N(given===digest(o.config,o.identity.uid,semantic),'OPERATION_CONFLICT');
  const get=p=>tx.get(p).data(),now=o.clock();
  if(get('institutionalNormReceipts/'+r.operationId))return status(tx,o,{operationId:r.operationId,digest:r.digest});

  const p=prepare(get,o,r.input);
  N(r.documentHash===p.documentHash&&r.epoch===p.c.epoch&&r.controlRevision===p.c.revision,'REVISION_CONFLICT');
  N(Number.isSafeInteger(r.validUntil)&&now<r.validUntil&&r.validUntil<=now+60000,'ACCESS_REVOKED');
  for(const prefix of ['commandExecutorOwners','commandRequests','commandReceipts','commandLedger','institutionalNormAudit'])N(!get(prefix+'/'+r.operationId),'OPERATION_CONFLICT');

  const bucket='institutionalNormRate/'+C.hash(o.identity.uid).slice(0,32),oldRate=get(bucket),start=Math.floor(now/3600000)*3600000,count=oldRate?.windowStart===start?oldRate.count:0;
  N(Number.isInteger(count)&&count>=0&&count<p.c.rateLimit.maxAdmissions,'PILOT_LIMIT_REACHED');

  const sourceWrites=[],projectionWrites=[];
  let result,before=null,after=null,touchedInstrument=null;

  if(isDocAction(r.input.action)){
   const docOut=Cat.executeDocAction(get,o,r,p,now,{Cal,publicDocumentProjection,hiddenPublicProjection,versionDocId,instrumentDisplayLabel,INDEX});
   sourceWrites.push(...docOut.sourceWrites);
   projectionWrites.push(...docOut.projectionWrites);
   before=docOut.before;after=docOut.after;result=docOut.result;
  }else if(r.input.action==='NORM_METADATA_UPDATE'){
   const nextInst=clone(p.instrument);
   nextInst.revision+=1;
   nextInst.shortName=p.shortName;
   nextInst.description=p.description;
   nextInst.metadataHistory=[...(Array.isArray(p.instrument.metadataHistory)?p.instrument.metadataHistory:[]).slice(-49),{
    at:now,operationId:r.operationId,actorPersonId:p.competence.personId,actorRoleKey:p.competence.roleKey,actingAsPresident:p.competence.actingAsPresident,
    reason:p.reason,
    before:{shortName:p.instrument.shortName||null,description:p.instrument.description},
    after:{shortName:p.shortName,description:p.description}
   }];
   nextInst.updatedAt=now;
   sourceWrites.push({path:'institutionalNormInstruments/'+nextInst.id,kind:'set',data:nextInst});
   touchedInstrument=nextInst;
   before=p.instrument;after=nextInst;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:nextInst.id,revision:nextInst.revision,shortName:nextInst.shortName,description:nextInst.description,displayLabel:instrumentDisplayLabel(nextInst),publicUpdate:false};
  }else if(r.input.action==='NORM_INSTRUMENT_REGISTER'||r.input.action==='NORM_UPDATE_SUBMIT'||r.input.action==='NORM_INSTRUMENT_REVOKE'){
   const updateId='NUPD_'+r.operationId.slice(0,24);
   const isRegister=r.input.action==='NORM_INSTRUMENT_REGISTER';
   const isRevoke=r.input.action==='NORM_INSTRUMENT_REVOKE';
   const instrument=isRegister?{
    schemaVersion:'institutional-norm-instrument-v1',id:r.input.instrumentId,revision:1,
    kind:r.input.kind,code:r.input.code,officialDenomination:p.officialDenomination,title:r.input.title,description:r.input.description,
    ...(p.shortName!==null?{shortName:p.shortName}:{}),
    ...(p.number!==null?{number:p.number}:{}),
    ...(p.year!==null?{year:p.year}:{}),
    publicAccess:r.input.publicAccess,publicOrder:r.input.publicOrder,lifecycleState:'ACTIVE',
    currentVersionId:null,latestPublishedVersionId:null,versionIds:[],activeUpdateId:updateId,
    editorialOverlays:{},supersededVersions:{},replacedInstrumentIds:[],metadataHistory:[],
    replacedByInstrumentId:null,replacement:null,revocation:null,createdAt:now,updatedAt:now
   }:{...clone(p.instrument),revision:p.instrument.revision+1,activeUpdateId:updateId,updatedAt:now};

   const officialFile=p.uploads.official?f4InstitutionalDocumentFiles_().materialize([p.uploads.official],o,updateId,1,p.competence.personId)[0]:null;
   let minutesEvidence=null;
   if(p.minutesPrepared){
    if(p.minutesPrepared.mode==='UPLOADED_ATTACHMENT'){
     const minutesFile=f4InstitutionalDocumentFiles_().materialize([p.uploads.minutes],o,updateId,1,p.competence.personId)[0];
     minutesEvidence={mode:'UPLOADED_ATTACHMENT',file:minutesFile,accessLevel:p.minutesPrepared.accessLevel,meetingDate:p.minutesPrepared.meetingDate,meetingKind:p.minutesPrepared.meetingKind,normativeBasis:p.minutesPrepared.normativeBasis};
    }else{
     minutesEvidence=p.minutesPrepared;
    }
   }

   const nature=isRegister||isRevoke?'NORMATIVE':r.input.nature;
   const operationKind=isRegister?'INITIAL_REGISTRATION':isRevoke?'REVOCATION':r.input.operationKind;
   const targetVersionLabel=isRegister?r.input.targetVersionLabel:p.targetVersionLabel;
   const officialDenomination=p.officialDenomination||targetVersionLabel;
   const update={
    schemaVersion:'institutional-norm-update-v1',id:updateId,revision:1,proposalRevision:1,
    instrumentId:instrument.id,instrumentKind:instrument.kind,instrumentTitle:instrument.title,instrumentCode:instrument.code,
    operationKind,nature,state:'IN_CONFERENCE',
    baseVersionId:isRegister?null:p.baseVersion.id,
    baseVersionLabel:isRegister?null:p.baseVersion.version,
    baseVersionHash:isRegister?null:hash(p.rawBase),
    targetVersionLabel,officialDenomination,
    summary:r.input.summary,
    approvedOn:isRegister?r.input.approvedOn:p.approvedOn,
    effectiveFrom:isRegister?r.input.effectiveFrom:p.effectiveFrom,
    publicUrl:p.publicUrl,
    officialFile,minutesEvidence,
    requiresMemberAcknowledgment:nature==='NORMATIVE',
    replacementTargetId:r.input.replacementTargetId||null,
    boardId:p.competence.boardId,
    authorPersonId:p.competence.personId,
    authorRoleKey:p.competence.roleKey,
    authorActingAsPresident:p.competence.actingAsPresident,
    authorUid:o.identity.uid,
    submittedAt:now,updatedAt:now,operationId:r.operationId,
    conference:{
     cycle:1,...p.deadline,
     directorsSnapshot:p.competence.composition,
     notifiedDirectorPersonIds:p.notified,
     compositionChangePolicy:'CURRENT_DIRECTORS_CAN_CONTEST_AND_PRESERVE_DEADLINE'
    },
    conferenceHistory:[],contestations:[],revisionsHistory:[],publication:null,cancellation:null
   };
   update.contentHash=hash(contentForHash(update));

   const nextIdx={...p.idx,revision:p.idx.revision+1,instrumentIds:isRegister?[...p.idx.instrumentIds,instrument.id]:p.idx.instrumentIds,updateIds:[...p.idx.updateIds,updateId]};
   sourceWrites.push(
    {path:'institutionalNormInstruments/'+instrument.id,kind:'set',data:instrument},
    {path:'institutionalNormUpdates/'+updateId,kind:'set',data:update},
    {path:INDEX,kind:'set',data:nextIdx}
   );
   touchedInstrument=instrument;
   const notifTitle=(nature==='EDITORIAL'?'Revisão editorial submetida à conferência: ':'Atualização normativa submetida à conferência: ')+instrument.title;
   const notifBody=r.input.summary.slice(0,220)+' Prazo de contestação até '+p.deadline.endCivilDate+' (America/Cuiaba).';
   projectionWrites.push(...notifyRecipients(get,p.notified,'NORM_CONFERENCE_SUBMITTED',notifTitle,notifBody,r.operationId,{updateId,instrumentId:instrument.id,instrumentCode:instrument.code,officialDenomination,operationKind,nature,effectiveFrom:update.effectiveFrom},now));
   before=isRegister?null:p.instrument;after=update;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:instrument.id,updateId,updateState:update.state,proposalRevision:update.proposalRevision,conferenceEndsAt:update.conference.endsAt,conferenceEndCivilDate:update.conference.endCivilDate,publicUpdate:false};
  }else if(r.input.action==='NORM_UPDATE_CONTEST'){
   const next=clone(p.update);
   const contestId='NCON_'+r.operationId.slice(0,24);
   next.revision+=1;next.state='CONTESTED';next.updatedAt=now;next.operationId=r.operationId;
   next.contestations.push({id:contestId,cycle:next.conference.cycle,proposalRevision:next.proposalRevision,contestantPersonId:p.competence.personId,contestantRoleKey:p.competence.roleKey,contestantUid:o.identity.uid,at:now,reason:r.input.reason,operationId:r.operationId,status:'OPEN',resolution:null});
   sourceWrites.push({path:'institutionalNormUpdates/'+next.id,kind:'set',data:next});
   touchedInstrument=p.instrument||null;
   const boardHasPresident=p.competence.composition.people.some(x=>x.functions.some(f=>f.roleKey==='PRESIDENTE'));
   const competentTargets=p.competence.composition.people.filter(x=>{
    if(x.personId===p.competence.personId)return false;
    if(x.personId===next.authorPersonId)return true;
    if(x.functions.some(f=>['PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey)))return true;
    const viceFn=x.functions.find(f=>f.roleKey==='VICE_PRESIDENTE');
    if(viceFn&&(!boardHasPresident||hasActiveSubstitution(get,p.c,next.boardId,x.personId,viceFn.id||viceFn.idVigencia,now)))return true;
    return false;
   }).map(x=>x.personId);
   projectionWrites.push(...notifyRecipients(get,competentTargets,'NORM_CONFERENCE_CONTESTED','Contestação registrada: '+next.instrumentTitle,'Publicação suspensa por contestação. Motivo: '+r.input.reason.slice(0,240),r.operationId,{updateId:next.id,contestId,instrumentId:next.instrumentId,instrumentCode:next.instrumentCode,officialDenomination:next.officialDenomination||next.targetVersionLabel,operationKind:next.operationKind,nature:next.nature},now));
   before=p.update;after=next;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:next.instrumentId,updateId:next.id,contestId,updateState:next.state,publicUpdate:false};
  }else if(r.input.action==='NORM_UPDATE_RESOLVE'){
   const next=clone(p.update);
   const isRevise=r.input.resolutionMode==='REVISE_CONTENT';
   next.conferenceHistory=[...(p.update.conferenceHistory||[]),{...p.update.conference,archivedAt:now,reason:r.input.resolutionMode}];
   if(isRevise){
    next.revisionsHistory.push({proposalRevision:p.update.proposalRevision,cycle:p.update.conference.cycle,summary:p.update.summary,approvedOn:p.update.approvedOn,effectiveFrom:p.update.effectiveFrom,targetVersionLabel:p.update.targetVersionLabel,officialDenomination:p.update.officialDenomination||p.update.targetVersionLabel,publicUrl:p.update.publicUrl||'',officialFile:p.update.officialFile,minutesEvidence:p.update.minutesEvidence,contentHash:p.update.contentHash,conference:p.update.conference,archivedAt:now});
    next.proposalRevision+=1;
    next.summary=p.revisedSummary;
    next.approvedOn=p.revisedApprovedOn;
    next.effectiveFrom=p.revisedEffectiveFrom;
    next.targetVersionLabel=p.revisedVersionLabel;
    next.officialDenomination=p.revisedOfficialDenomination;
    next.publicUrl=p.revisedPublicUrl;
    if(p.uploads.official)next.officialFile=f4InstitutionalDocumentFiles_().materialize([p.uploads.official],o,next.id,next.proposalRevision,p.competence.personId)[0];
    if(p.minutesPrepared){
     if(p.minutesPrepared.mode==='UPLOADED_ATTACHMENT'){
      const mf=f4InstitutionalDocumentFiles_().materialize([p.uploads.minutes],o,next.id,next.proposalRevision,p.competence.personId)[0];
      next.minutesEvidence={mode:'UPLOADED_ATTACHMENT',file:mf,accessLevel:p.minutesPrepared.accessLevel,meetingDate:p.minutesPrepared.meetingDate,meetingKind:p.minutesPrepared.meetingKind,normativeBasis:p.minutesPrepared.normativeBasis};
     }else{
      next.minutesEvidence=p.minutesPrepared;
     }
    }
   }
   const resolutionStatus=isRevise?'RESOLVED_WITH_REVISION':'RESOLVED_NO_CONTENT_CHANGE';
   for(const cItem of next.contestations){
    if(cItem.status==='OPEN'){
     cItem.status=resolutionStatus;
     cItem.resolution={at:now,resolvedByPersonId:p.competence.personId,resolvedByRoleKey:p.competence.roleKey,decision:r.input.resolutionMode,rationale:r.input.rationale,basis:r.input.basis,operationId:r.operationId,nextAction:'CONFERENCE_RESTARTED_FULL_WINDOW',meaning:'INSTITUTIONAL_RESOLUTION_RECORD_NOT_NORMATIVE_APPROVAL'};
    }
   }
   next.revision+=1;next.state='IN_CONFERENCE';next.updatedAt=now;next.operationId=r.operationId;
   next.conference={cycle:p.update.conference.cycle+1,...p.deadline,directorsSnapshot:p.competence.composition,notifiedDirectorPersonIds:p.notified,compositionChangePolicy:'CURRENT_DIRECTORS_CAN_CONTEST_AND_PRESERVE_DEADLINE'};
   next.contentHash=hash(contentForHash(next));
   sourceWrites.push({path:'institutionalNormUpdates/'+next.id,kind:'set',data:next});
   touchedInstrument=p.instrument||null;
   projectionWrites.push(...notifyRecipients(get,p.notified,'NORM_CONFERENCE_RESOLVED','Contestação resolvida — nova conferência: '+next.instrumentTitle,(isRevise?'Nova revisão da proposta submetida. ':'Resolução institucional registrada sem alteração do documento. ')+'Novo prazo de conferência até '+p.deadline.endCivilDate+' (America/Cuiaba).',r.operationId,{updateId:next.id,instrumentId:next.instrumentId,instrumentCode:next.instrumentCode,officialDenomination:next.officialDenomination||next.targetVersionLabel,resolutionMode:r.input.resolutionMode,proposalRevision:next.proposalRevision,operationKind:next.operationKind,nature:next.nature},now));
   before=p.update;after=next;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:next.instrumentId,updateId:next.id,updateState:next.state,proposalRevision:next.proposalRevision,conferenceEndsAt:next.conference.endsAt,conferenceEndCivilDate:next.conference.endCivilDate,publicUpdate:false};
  }else{
   // NORM_UPDATE_CANCEL
   const next=clone(p.update);
   for(const cItem of next.contestations)if(cItem.status==='OPEN')cItem.status='CLOSED_BY_CANCELLATION';
   next.revision+=1;next.state='CANCELLED';next.updatedAt=now;next.operationId=r.operationId;
   next.cancellation={cancelledAt:now,cancelledByPersonId:p.competence.personId,cancelledByRoleKey:p.competence.roleKey,reason:r.input.reason,operationId:r.operationId};
   sourceWrites.push({path:'institutionalNormUpdates/'+next.id,kind:'set',data:next});
   if(p.instrument&&p.instrument.activeUpdateId===next.id){
    const nextInst={...clone(p.instrument),revision:p.instrument.revision+1,activeUpdateId:null,updatedAt:now};
    sourceWrites.push({path:'institutionalNormInstruments/'+nextInst.id,kind:'set',data:nextInst});
    touchedInstrument=nextInst;
   }
   before=p.update;after=next;
   result={state:'COMPLETED',operationId:r.operationId,action:r.input.action,instrumentId:next.instrumentId,updateId:next.id,updateState:next.state,publicUpdate:false};
  }

  // Keep publicDocuments warning flag (pendingEffectiveUpdate) synchronized so
  // a superseded norm is never presented as unequivocally current while an
  // already-effective normative update is in conference or contested.
  if(touchedInstrument&&p.c.publicProjectionEnabled!==false){
   const overlay=new Map(sourceWrites.map(w=>[w.path,w.data]));
   const postGet=path=>overlay.has(path)?overlay.get(path):get(path);
   const currentPub=get('publicDocuments/'+touchedInstrument.id);
   const nextPub=publicDocumentProjection(postGet,touchedInstrument,now);
   const hiddenPub=!nextPub&&currentPub&&currentPub.published===true?hiddenPublicProjection(currentPub,touchedInstrument,'RESTRITO'):null;
   const desiredPub=nextPub||hiddenPub;
   const pubDiffers=desiredPub&&(!currentPub||C.hash(currentPub)!==C.hash(desiredPub));
   if(pubDiffers&&(currentPub||desiredPub.pendingEffectiveUpdate)){
    projectionWrites.push({path:'publicDocuments/'+touchedInstrument.id,kind:'set',data:desiredPub});
   }
  }

  const receipt={schemaVersion:'institutional-norm-receipt-v1',projectId:o.config.projectId,executor:p.c.executor,ownerUid:o.identity.uid,operationId:r.operationId,digest:r.digest,epoch:p.c.epoch,commandType:TYPE,action:r.input.action,state:'COMPLETED',result,at:now};
  const technicalWrites=[
   {path:bucket,kind:'set',data:{windowStart:start,count:count+1}},
   {path:'commandExecutorOwners/'+r.operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'INSTITUTIONAL_NORM_MANAGE',operationId:r.operationId,commandType:TYPE,activityId:'institutionalNormUpdates/current',ownerUid:o.identity.uid,digest:r.digest,executor:p.c.executor,epoch:p.c.epoch,createdAt:F.Timestamp.fromMillis(now)}},
   {path:'institutionalNormReceipts/'+r.operationId,kind:'set',data:receipt},
   {path:'institutionalNormAudit/'+r.operationId,kind:'set',data:{...receipt,actorPersonId:p.competence.personId,actorRoleKey:p.competence.roleKey,actingAsPresident:p.competence.actingAsPresident,before,after,policyRefs:p.auth.policies.map(x=>({id:x.id,revision:x.revision}))}}
  ];
  const P=f4TransactionPlans_(),plan={kind:'INSTITUTIONAL_NORM',aggregateId:result.instrumentId,sourceWrites,headWrites:[],claimWrites:[],projectionWrites,technicalWrites,deletes:[]};
  for(const w of [...sourceWrites,...projectionWrites,...technicalWrites])get(w.path);
  if(typeof o.sealNormPlan==='function')o.sealNormPlan(plan);
  return P.applyMutationPlan(tx,P.finalize(tx,plan,result,now,Math.min(p.auth.validUntil,r.validUntil)),o.clock());
 }

 // Authorized attachment inspection for official PDFs and restricted Atas.
 function authorizeAttachment(get,o,q){
  C.exact(q,['sourceKind','id','fileId']);
  N(['UPDATE','VERSION','DRAFT'].includes(q.sourceKind)&&C.id(q.id)&&/^[a-f0-9]{32}$/.test(q.fileId),'COMMAND_PAYLOAD_INVALID');
  const now=o.clock();
  const dirControl=get('institutionalDirectoryControl/current');
  N(dirControl?.enabled===true,'ACCESS_REVOKED');
  const dirAuth=f4InstitutionalPolicies_(get,o.identity,now,dirControl.policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/norms');
  N(dirAuth.mask.includes('fields'),'AUTHORIZATION_DENIED');
  const isDirector=(dirAuth.actor?.derived?.currentDirectors||[]).length>0;

  if(q.sourceKind==='DRAFT'){
   const inst=get('institutionalNormInstruments/'+q.id);N(inst,'RESOURCE_NOT_FOUND');
   N(isDirector,'AUTHORIZATION_DENIED');
   if(inst.activeDraft?.officialFile?.fileId===q.fileId)return inst.activeDraft.officialFile;
   N(false,'RESOURCE_NOT_FOUND');
  }

  if(q.sourceKind==='UPDATE'){
   const u=get('institutionalNormUpdates/'+q.id);N(u,'RESOURCE_NOT_FOUND');
   N(isDirector,'AUTHORIZATION_DENIED');
   if(u.officialFile?.fileId===q.fileId)return u.officialFile;
   if(u.minutesEvidence?.mode==='UPLOADED_ATTACHMENT'&&u.minutesEvidence.file?.fileId===q.fileId)return u.minutesEvidence.file;
   for(const rev of u.revisionsHistory||[]){
    if(rev.officialFile?.fileId===q.fileId)return rev.officialFile;
    if(rev.minutesEvidence?.mode==='UPLOADED_ATTACHMENT'&&rev.minutesEvidence.file?.fileId===q.fileId)return rev.minutesEvidence.file;
   }
   N(false,'RESOURCE_NOT_FOUND');
  }
  const rawV=get('institutionalNormVersions/'+q.id);N(rawV,'RESOURCE_NOT_FOUND');
  const inst=(rawV.instrumentId?get('institutionalNormInstruments/'+rawV.instrumentId):null)||findInstrumentByVersion(get,q.id);
  const v=effectiveVersion(rawV,inst);
  N(versionAccessLevel(v,inst)!=='BOARD_ONLY'||isDirector,'AUTHORIZATION_DENIED');
  if(v.officialFile?.fileId===q.fileId)return v.officialFile;
  if(rawV.officialFile?.fileId===q.fileId)return rawV.officialFile;
  for(const er of v.editorialRevisions||[])if(er.officialFile?.fileId===q.fileId)return er.officialFile;
  for(const er of rawV.editorialRevisions||[])if(er.officialFile?.fileId===q.fileId)return er.officialFile;
  if(v.minutesEvidence?.mode==='UPLOADED_ATTACHMENT'&&v.minutesEvidence.file?.fileId===q.fileId){
   N(v.minutesEvidence.accessLevel==='MEMBERS_RESTRICTED'||isDirector,'AUTHORIZATION_DENIED');
   return v.minutesEvidence.file;
  }
  N(false,'RESOURCE_NOT_FOUND');
 }

 function readView(get,o,now){
  const idx=get(INDEX),c=get(CONTROL);
  if(!idx&&!c)return null;
  const todayDate=Cal.civilDate(now);
  const stateIdx=idx||{schemaVersion:'institutional-norm-instrument-index-v1',revision:0,instrumentIds:[],updateIds:[]};
  let canInitiateUpdate=false,canContestUpdate=false,actingAsPresident=false,competentRoleKey=null,boardId=null,personId=null,isDirector=false;
  try{
   const dirControl=get('institutionalDirectoryControl/current');
   if(dirControl?.enabled===true){
    const dirAuth=f4InstitutionalPolicies_(get,o.identity,now,dirControl.policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/norms');
    isDirector=(dirAuth.actor?.derived?.currentDirectors||[]).length>0;
   }
  }catch(e){if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED','PILOT_DISABLED'].includes(e.code))throw e;}
  if(c&&c.enabled===true){
   try{
    const a=authorize(get,{...o,clock:()=>now},'NORM_UPDATE_SUBMIT',null,true,true);
    canInitiateUpdate=true;actingAsPresident=a.competence.actingAsPresident;competentRoleKey=a.competence.roleKey;boardId=a.competence.boardId;personId=a.competence.personId;isDirector=true;
   }catch(e){if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED','PILOT_DISABLED','PRESIDENTIAL_SUBSTITUTION_REQUIRED','BOARD_COMPOSITION_UNAVAILABLE'].includes(e.code))throw e;}
   try{
    const a=authorize(get,{...o,clock:()=>now},'NORM_UPDATE_CONTEST',null,true,true);
    canContestUpdate=true;boardId=boardId||a.competence.boardId;personId=personId||a.competence.personId;isDirector=true;
   }catch(e){if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED','PILOT_DISABLED','BOARD_COMPOSITION_UNAVAILABLE'].includes(e.code))throw e;}
  }

  const allUpdates=(stateIdx.updateIds||[]).map(id=>get('institutionalNormUpdates/'+id)).filter(Boolean);
  const instruments=(stateIdx.instrumentIds||[]).map(id=>get('institutionalNormInstruments/'+id)).filter(Boolean).map(inst=>{
   const versions=instrumentVersions(get,inst);
   const visibleVersions=isDirector?versions:versions.filter(v=>versionAccessLevel(v,inst)!=='BOARD_ONLY');
   if(!isDirector&&inst.publicAccess==='BOARD_ONLY'&&visibleVersions.length===0)return null;
   const instUpdates=allUpdates.filter(u=>u.instrumentId===inst.id).sort((a,b)=>b.submittedAt-a.submittedAt);
   const activeUpdate=inst.activeUpdateId?instUpdates.find(u=>u.id===inst.activeUpdateId)||null:null;
   const activePendingEffective=!!(activeUpdate&&['IN_CONFERENCE','CONTESTED'].includes(activeUpdate.state)&&activeUpdate.nature==='NORMATIVE'&&activeUpdate.effectiveFrom<=todayDate);
   const docPending=inst.pendingDocumentUpdate?.effectiveFrom&&inst.pendingDocumentUpdate.effectiveFrom<=todayDate?inst.pendingDocumentUpdate:null;
   const pendingAlreadyEffective=activePendingEffective||!!docPending;
   const updates=isDirector?instUpdates:[];
   const versionViews=visibleVersions.map(v=>{
    const validityState=versionValidityState(v,versions,inst,todayDate);
    const versionPending=validityState==='VIGENTE'&&(activePendingEffective||(!!docPending&&(!docPending.appliesToVersionId||docPending.appliesToVersionId===v.id)));
    return {
     id:v.id,instrumentId:inst.id,version:v.version,
     versionNumber:v.versionNumber||null,
     internalSequenceNumber:isDirector?(v.internalSequenceNumber||null):null,
     changeNature:v.changeNature||null,
     canonicalFormat:v.canonicalFormat||'OFFICIAL_PDF',
     structuredContent:v.structuredContent||null,
     contentSha256:v.contentSha256||null,
     pairedContentSha256:v.pairedContentSha256||null,
     versionBindingKey:v.versionBindingKey||null,
     accessLevel:versionAccessLevel(v,inst),
     manifestationConfig:v.manifestationConfig||null,
     officialDenomination:v.officialDenomination||v.version,
     editorialRevision:v.editorialRevision||1,
     status:v.status,validityState,supersededPendingPublication:versionPending,
     approvedOn:v.approvedOn||null,
     approvalReference:v.approvalReference||null,
     approvalDateStatus:v.approvalDateStatus||(v.approvedOn?'INFORMED':(v.approvalReference?'INDETERMINATE':'NOT_APPLICABLE')),
     evidenceRecordedAt:v.evidenceRecordedAt||null,
     effectiveFrom:v.effectiveFrom,submittedAt:v.submittedAt||null,publishedAt:v.publishedAt||null,
     coreIntegratedAt:v.operationalIntegration?.integratedAt||null,
     operationalIntegration:v.operationalIntegration||{integrated:false,integratedAt:null,policyRefs:[],note:'Publicação documental não altera automaticamente regras de negócio do Core.'},
     summary:v.summary||'',authorPersonId:v.authorPersonId||null,authorRoleKey:v.authorRoleKey||null,
     officialFile:v.officialFile||null,publicUrl:v.publicUrl||v.pdfUrl||'',
     minutesEvidence:v.minutesEvidence||null,
     conferenceOutcome:v.conferenceOutcome||null,
     contestationsSummary:v.contestationsSummary||[],
     editorialRevisions:v.editorialRevisions||[],
     sourceUpdateId:v.sourceUpdateId||null,
     publicationOperationId:v.publicationOperationId||null
    };
   }).sort((a,b)=>b.effectiveFrom.localeCompare(a.effectiveFrom)||(b.publishedAt||0)-(a.publishedAt||0));
   const currentVerView=versionViews.find(v=>v.id===inst.currentVersionId)||versionViews[0]||null;
   const docCat=Cat?Cat.instrumentCategory(inst):'NORMATIVE';
   return {
    id:inst.id,revision:inst.revision,
    documentCategory:docCat,
    documentSubtype:inst.documentSubtype||inst.kind,
    kind:inst.kind,code:inst.code,
    number:inst.number||null,year:inst.year??null,
    officialDenomination:inst.officialDenomination||(inst.kind==='REGIMENTO'?'Regimento Interno':inst.title),
    title:inst.title,shortName:inst.shortName||null,displayLabel:instrumentDisplayLabel(inst),
    description:inst.description,
    publicAccess:inst.publicAccess,publicOrder:Number.isInteger(inst.publicOrder)?inst.publicOrder:100,
    publicSlug:inst.publicSlug||null,
    parentDocumentId:inst.parentDocumentId||null,
    annexLabel:inst.annexLabel||null,
    canonicalFormat:inst.canonicalFormat||'OFFICIAL_PDF',
    versionNumber:inst.versionNumber||currentVerView?.versionNumber||null,
    externalAuthorityRef:inst.externalAuthorityRef||null,
    manifestationConfig:inst.manifestationConfig||{mode:'NONE',targetAudiences:[],blockingEnforced:false,note:''},
    activeDraft:isDirector?(inst.activeDraft||null):null,
    structuredContent:currentVerView?.structuredContent||null,
    lifecycleState:inst.lifecycleState,
    currentVersionId:inst.currentVersionId,latestPublishedVersionId:inst.latestPublishedVersionId,
    activeUpdateId:inst.activeUpdateId,replacedByInstrumentId:inst.replacedByInstrumentId||null,
    replacement:inst.replacement||null,revocation:inst.revocation||null,archival:inst.archival||null,
    metadataHistory:inst.metadataHistory||[],canEditMetadata:canInitiateUpdate&&inst.lifecycleState==='ACTIVE',
    pendingAlreadyEffective,
    pendingDocumentUpdate:docPending||null,
    versions:versionViews,
    updates:updates.map(u=>({
     ...u,
     officialDenomination:u.officialDenomination||u.targetVersionLabel,
     canContest:canContestUpdate&&u.state==='IN_CONFERENCE'&&now<u.conference.endsAt&&u.authorPersonId!==personId&&u.boardId===boardId,
     canResolve:canInitiateUpdate&&u.state==='CONTESTED'&&u.boardId===boardId,
     canCancel:canInitiateUpdate&&['IN_CONFERENCE','CONTESTED'].includes(u.state)&&u.boardId===boardId
    }))
   };
  }).filter(Boolean).sort((a,b)=>a.publicOrder-b.publicOrder||a.id.localeCompare(b.id));

  // Selectable already-registered governance minutes with PDF attachments (no mandatory pre-registration).
  let availableMinutes=[];
  if(isDirector){
   try{
    const drafts=get('institutionalGovernanceDrafts/current');
    if(drafts?.records){
     availableMinutes=drafts.records.filter(r=>!r.kind&&(r.attachments||[]).some(f=>f.mime==='application/pdf')).map(r=>({
      governanceRecordId:r.id,governanceRecordRevision:r.revision,title:r.title,meetingDate:r.meetingDate||null,
      files:r.attachments.filter(f=>f.mime==='application/pdf').map(f=>({fileId:f.fileId,name:f.name,sha256:f.sha256}))
     }));
    }
   }catch(_){}
  }

  return {
   schemaVersion:'institutional-norm-management-view-v1',
   todayCuiaba:todayDate,
   conferenceBusinessDays:c?.conferenceBusinessDays??3,
   timezone:'America/Cuiaba',
   boardId,personId,canInitiateUpdate,canContestUpdate,actingAsPresident,competentRoleKey,
   documentFilesEnabled:c?.documentFilesEnabled===true,
   instruments,availableMinutes
  };
 }

 return {CONTROL,INDEX,NOTICE_INDEX,TYPE,ACTIONS,versionDocId,validateControl,boardComposition,resolveCompetence,authorize,preview,digest,status,execute,authorizeAttachment,effectiveVersion,instrumentVersions,resolveVersionStatus,versionAccessLevel,hiddenPublicProjection,publicDocumentProjection,versionValidityState,readView,contentForHash,notifyRecipients};
}

// Canonical system consequence executor for automatic norm publication,
// automatic future-validity transitions, and open-conference director sync.
// Never impersonates a director; never callable from browser credentials.
function f4InstitutionalNormAutomation_(){
 const C=f4Core_(),F=f4Firestore_(),N=C.need,M=f4InstitutionalNormManagement_(),Cal=f4NormBusinessCalendar_();
 const ACTOR='SYSTEM_NORM_PUBLICATION_CONSEQUENCE',hash=v=>C.hash(F.encode(v)),clone=v=>F.decode(F.encode(v));

 function opKey(u){
  return C.hash({kind:'NORM_AUTO_PUBLISH',updateId:u.id,proposalRevision:u.proposalRevision,cycle:u.conference.cycle,contentHash:u.contentHash}).slice(0,32);
 }

 // Phase 1: Atomic Core commit (sealed new version/approval or non-mutating
 // editorial overlay + instrument succession + publicDocuments projection +
 // receipt + audit + outbox for notifications).
 function publish(tx,o,updateId){
  N(C.id(updateId),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=o.clock();
  const c=M.validateControl(get(M.CONTROL),o.config,now,true,false);
  N(c.autoPublicationEnabled===true,'PILOT_DISABLED');
  const u=get('institutionalNormUpdates/'+updateId);
  N(u&&u.schemaVersion==='institutional-norm-update-v1','RESOURCE_NOT_FOUND');
  const operationId=opKey(u);
  const receiptPath='normPublicationReceipts/'+operationId,existing=get(receiptPath);
  if(existing){
   N(existing.updateId===updateId&&existing.contentHash===u.contentHash&&existing.state==='COMPLETED','OPERATION_CONFLICT');
   return {...existing.result,replay:true};
  }
  if(u.state==='PUBLISHED')return {state:'UNCHANGED',updateId,replay:true};
  if(u.state==='CONTESTED')return {state:'SUSPENDED_CONTESTED',updateId};
  if(u.state==='CANCELLED')return {state:'CANCELLED',updateId};
  N(u.state==='IN_CONFERENCE','PROCEDURE_STATE_INVALID');
  N(u.contestations.every(x=>x.status!=='OPEN'),'CONTESTATION_OPEN');
  if(now<u.conference.endsAt)return {state:'WAITING',updateId,dueAt:u.conference.endsAt};
  N(u.conference.notifiedDirectorPersonIds?.length>0,'RECONCILIATION_REQUIRED');

  const instrument=get('institutionalNormInstruments/'+u.instrumentId);
  N(instrument&&instrument.activeUpdateId===u.id,'RECONCILIATION_REQUIRED');
  for(const prefix of ['commandExecutorOwners','normPublicationAudit','normPublicationOutbox'])N(!get(prefix+'/'+operationId),'OPERATION_CONFLICT');

  const todayDate=Cal.civilDate(now);
  const sourceWrites=[],projectionWrites=[];
  const nextInst=clone(instrument);
  nextInst.editorialOverlays=nextInst.editorialOverlays||{};
  nextInst.supersededVersions=nextInst.supersededVersions||{};
  nextInst.replacedInstrumentIds=nextInst.replacedInstrumentIds||[];
  let publishedVersionId,publishedEditorialRevision=1;
  const resolvedContestations=u.contestations.map(x=>({id:x.id,contestantPersonId:x.contestantPersonId,at:x.at,reason:x.reason,status:x.status,resolution:x.resolution}));
  const officialDenomination=u.officialDenomination||u.targetVersionLabel;

  if(u.operationKind==='EDITORIAL_UPDATE'){
   // Preserve sealed institutionalNormVersions/{baseVersionId} untouched!
   // Store editorial revision cleanly in instrument.editorialOverlays so
   // historical hashes for enrollment, board effects, and documentary links never drift.
   const rawBase=get('institutionalNormVersions/'+u.baseVersionId);
   N(rawBase,'NORMATIVE_VERSION_CONFLICT');
   const baseEff=M.effectiveVersion(rawBase,nextInst);
   const prevRev=baseEff.editorialRevision||1;
   const nextRev=prevRev+1;
   const priorSnapshot={
    editorialRevision:prevRev,
    officialFile:baseEff.officialFile||null,
    publicUrl:baseEff.publicUrl||baseEff.pdfUrl||'',
    summary:baseEff.lastEditorialSummary||baseEff.summary||'',
    authorPersonId:baseEff.lastEditorialAuthorPersonId||baseEff.authorPersonId||null,
    publishedAt:baseEff.lastEditorialPublishedAt||baseEff.publishedAt||null,
    publicationOperationId:baseEff.lastEditorialOperationId||baseEff.publicationOperationId||null
   };
   const baseVid=M.versionDocId(rawBase);
   nextInst.editorialOverlays[baseVid]={
    editorialRevision:nextRev,
    officialFile:u.officialFile,
    publicUrl:u.publicUrl||baseEff.publicUrl||'',
    lastEditorialSummary:u.summary,
    lastEditorialPublishedAt:now,
    lastEditorialOperationId:operationId,
    lastEditorialAuthorPersonId:u.authorPersonId,
    conferenceOutcome:'NO_CONTESTATION_DEADLINE_ELAPSED',
    contestationsSummary:[...(baseEff.contestationsSummary||[]),...resolvedContestations],
    editorialRevisions:[...(baseEff.editorialRevisions||[]),priorSnapshot]
   };
   publishedVersionId=baseVid;
   publishedEditorialRevision=nextRev;
  }else if(u.operationKind==='REVOCATION'){
   nextInst.revocation={updateId:u.id,approvedOn:u.approvedOn,effectiveFrom:u.effectiveFrom,summary:u.summary,minutesEvidence:u.minutesEvidence,recordedAt:now,operationId};
   if(u.effectiveFrom<=todayDate){
    nextInst.lifecycleState='REVOKED';
    nextInst.currentVersionId=null;
   }
   publishedVersionId=u.baseVersionId;
  }else{
   // NORMATIVE_UPDATE, INITIAL_REGISTRATION, or REPLACEMENT
   const slug=u.targetVersionLabel.replace(/[^A-Za-z0-9_-]/g,'_').slice(0,16);
   const versionId=(u.instrumentId+'_'+slug+'_'+u.effectiveFrom.replaceAll('-','')).slice(0,48);
   N(!get('institutionalNormVersions/'+versionId),'OPERATION_CONFLICT');
   const approvalId='NAPR_'+operationId.slice(0,24);
   const immutableRef='NREF_'+operationId.slice(0,24);
   const formalRef=u.minutesEvidence?.mode==='EXISTING_GOVERNANCE_RECORD'?u.minutesEvidence.governanceRecordId:('ATA_'+operationId.slice(0,20));
   // Populate v2 + v1-compatible fields (appliesToEnrollment defaults to false
   // so documentary publication NEVER auto-activates enrollment or Core rules).
   const newVersion={
    schemaVersion:'institutional-norm-version-v2',
    id:versionId,versionId,instrumentId:u.instrumentId,revision:1,
    version:u.targetVersionLabel,officialDenomination,editorialRevision:1,
    status:'CURRENT',appliesToEnrollment:false,
    approvedOn:u.approvedOn,effectiveFrom:u.effectiveFrom,
    submittedAt:u.submittedAt,publishedAt:now,
    approvalRef:approvalId,immutableVersionRef:immutableRef,
    supersedesVersionId:u.baseVersionId||null,supersededByVersionId:null,
    summary:u.summary,publicSummary:u.summary,
    officialFile:u.officialFile,publicUrl:u.publicUrl||'',pdfUrl:u.publicUrl||'',
    contentHash:u.officialFile?.sha256||null,
    minutesEvidence:u.minutesEvidence,
    authorPersonId:u.authorPersonId,authorRoleKey:u.authorRoleKey,authorActingAsPresident:u.authorActingAsPresident,
    sourceUpdateId:u.id,publicationOperationId:operationId,
    conferenceOutcome:'NO_CONTESTATION_DEADLINE_ELAPSED',
    contestationsSummary:resolvedContestations,
    editorialRevisions:[],
    operationalIntegration:{integrated:false,integratedAt:null,policyRefs:[],note:'Publicação documental não altera automaticamente parâmetros ou regras de negócio do Core.'}
   };
   const approvalDoc={
    schemaVersion:'institutional-norm-approval-v2',
    id:approvalId,normId:versionId,instrumentId:u.instrumentId,version:u.targetVersionLabel,
    active:true,immutableVersionRef:immutableRef,approvedOn:u.approvedOn,effectiveFrom:u.effectiveFrom,
    formalReference:formalRef,
    minutesEvidence:u.minutesEvidence,sourceUpdateId:u.id,recordedAt:now,
    meaning:'DOCUMENTARY_APPROVAL_RECORD_NOT_AUTOMATED_VOTE'
   };
   sourceWrites.push(
    {path:'institutionalNormVersions/'+versionId,kind:'set',data:newVersion},
    {path:'institutionalNormApprovals/'+approvalId,kind:'set',data:approvalDoc}
   );
   // Record succession on instrument without mutating sealed previous version doc!
   if(u.baseVersionId){
    const prev=get('institutionalNormVersions/'+u.baseVersionId);
    if(prev){
     nextInst.supersededVersions[M.versionDocId(prev)]={supersededByVersionId:versionId,effectiveFrom:u.effectiveFrom,operationId};
    }
   }
   if(u.operationKind==='REPLACEMENT'&&u.replacementTargetId){
    const replaced=get('institutionalNormInstruments/'+u.replacementTargetId);
    if(replaced){
     const nextReplaced={
      ...clone(replaced),
      revision:replaced.revision+1,
      replacedByInstrumentId:nextInst.id,
      replacement:{replacedByInstrumentId:nextInst.id,effectiveFrom:u.effectiveFrom,approvedOn:u.approvedOn,summary:u.summary,updateId:u.id,operationId},
      ...(u.effectiveFrom<=todayDate?{lifecycleState:'REPLACED',currentVersionId:null}:{}),
      updatedAt:now
     };
     sourceWrites.push({path:'institutionalNormInstruments/'+nextReplaced.id,kind:'set',data:nextReplaced});
     if(!nextInst.replacedInstrumentIds.includes(nextReplaced.id))nextInst.replacedInstrumentIds.push(nextReplaced.id);
    }
   }
   nextInst.versionIds=[...nextInst.versionIds,versionId];
   nextInst.latestPublishedVersionId=versionId;
   if(u.effectiveFrom<=todayDate)nextInst.currentVersionId=versionId;
   publishedVersionId=versionId;
   publishedEditorialRevision=1;
  }

  nextInst.revision+=1;nextInst.activeUpdateId=null;nextInst.updatedAt=now;
  if(u.nature==='NORMATIVE')nextInst.pendingDocumentUpdate=null;
  sourceWrites.push({path:'institutionalNormInstruments/'+nextInst.id,kind:'set',data:nextInst});

  // Build canonical publicDocuments projection from the post-commit view!
  const overlay=new Map(sourceWrites.map(w=>[w.path,w.data]));
  const postGet=p=>overlay.has(p)?overlay.get(p):get(p);
  let publicDocumentId=null;
  if(c.publicProjectionEnabled!==false){
   const existingPub=get('publicDocuments/'+nextInst.id);
   const pubDoc=M.publicDocumentProjection(postGet,nextInst,now);
   if(pubDoc){
    projectionWrites.push({path:'publicDocuments/'+nextInst.id,kind:'set',data:pubDoc});
    publicDocumentId=nextInst.id;
   }else if(existingPub&&existingPub.published===true){
    projectionWrites.push({path:'publicDocuments/'+nextInst.id,kind:'set',data:M.hiddenPublicProjection(existingPub,nextInst,'RESTRITO')});
   }
  }
  if(u.operationKind==='REPLACEMENT'&&u.replacementTargetId&&c.publicProjectionEnabled!==false){
   const repInst=postGet('institutionalNormInstruments/'+u.replacementTargetId);
   if(repInst){
    const repPub=M.publicDocumentProjection(postGet,repInst,now);
    const existingRep=get('publicDocuments/'+repInst.id);
    if(repPub)projectionWrites.push({path:'publicDocuments/'+repInst.id,kind:'set',data:repPub});
    else if(existingRep&&existingRep.published===true)projectionWrites.push({path:'publicDocuments/'+repInst.id,kind:'set',data:M.hiddenPublicProjection(existingRep,repInst,'SUBSTITUIDA')});
   }
  }

  const nextUpdate=clone(u);
  nextUpdate.revision+=1;nextUpdate.state='PUBLISHED';nextUpdate.updatedAt=now;nextUpdate.operationId=operationId;
  nextUpdate.publication={
   publishedAt:now,operationId,actorKind:'CANONICAL_SYSTEM_CONSEQUENCE',
   publishedVersionId,publishedEditorialRevision,publicDocumentId,
   publicProjectionSyncedAt:publicDocumentId?now:null,
   conferenceOutcome:'NO_CONTESTATION_DEADLINE_ELAPSED'
  };
  sourceWrites.push({path:'institutionalNormUpdates/'+nextUpdate.id,kind:'set',data:nextUpdate});

  // Include current board directors at publication time + author + prior notified directors.
  let liveDirectors=[];
  try{liveDirectors=M.boardComposition(get,o.config,u.boardId,now).people.map(x=>x.personId);}catch(_){}
  const directorRecipients=[...new Set([u.authorPersonId,...(u.conference.notifiedDirectorPersonIds||[]),...liveDirectors])].sort();
  // Mandatory member communication derived strictly by Core for all material normative changes.
  const requiresAck=u.nature==='NORMATIVE';
  const outbox={
   schemaVersion:'norm-publication-outbox-v1',
   operationId,state:'PENDING',revision:1,createdAt:now,deliveredAt:null,
   updateId:u.id,instrumentId:nextInst.id,instrumentCode:nextInst.code,instrumentTitle:nextInst.title,
   nature:u.nature,operationKind:u.operationKind,
   versionId:publishedVersionId,versionLabel:u.targetVersionLabel,officialDenomination,editorialRevision:publishedEditorialRevision,
   summary:u.summary,approvedOn:u.approvedOn,effectiveFrom:u.effectiveFrom,publishedAt:now,
   publicUrl:u.publicUrl||'',
   directorRecipients,
   requiresMemberAcknowledgment:requiresAck,
   memberRecipients:Array.isArray(c.memberNoticePersonIds)?c.memberNoticePersonIds:[],
   noticeId:requiresAck?'NNOT_'+operationId.slice(0,24):null
  };

  const result={state:'COMPLETED',operationId,updateId:u.id,instrumentId:nextInst.id,publishedVersionId,publishedEditorialRevision,publicDocumentId,outboxState:'PENDING',replay:false};
  const receipt={schemaVersion:'norm-publication-receipt-v1',state:'COMPLETED',updateId:u.id,instrumentId:nextInst.id,contentHash:u.contentHash,operationId,actorKind:'CANONICAL_SYSTEM_CONSEQUENCE',executor:c.executor,projectId:c.projectId,epoch:c.epoch,at:now,result};
  const technicalWrites=[
   {path:receiptPath,kind:'set',data:receipt},
   {path:'commandExecutorOwners/'+operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'NORM_AUTOMATIC_PUBLICATION',commandType:'institutional.norm.autopublish',activityId:'institutionalNormUpdates/'+u.id,operationId,ownerUid:ACTOR,digest:hash(receipt),executor:c.executor,epoch:c.epoch,createdAt:F.Timestamp.fromMillis(now)}},
   {path:'normPublicationAudit/'+operationId,kind:'set',data:{...receipt,before:{instrument,update:u},after:{instrument:nextInst,update:nextUpdate}}},
   {path:'normPublicationOutbox/'+operationId,kind:'set',data:outbox}
  ];
  const P=f4TransactionPlans_(),plan={kind:'INSTITUTIONAL_NORM_PUBLICATION',aggregateId:nextInst.id,sourceWrites,headWrites:[],claimWrites:[],projectionWrites,technicalWrites,deletes:[]};
  for(const w of [...sourceWrites,...projectionWrites,...technicalWrites])get(w.path);
  const finished=P.finalize(tx,plan,result,now,Math.min(c.expiresAt,now+60000));
  if(typeof o.sealAutomaticPlan==='function')o.sealAutomaticPlan(finished);
  return P.applyMutationPlan(tx,finished,o.clock());
 }

 // Phase 2: Idempotent delivery of director publication notifications, active
 // member normative notice (for "Tomei ciência"), and member notifications.
 function deliverOutbox(tx,o,operationId){
  N(C.op(operationId),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=o.clock();
  const c=M.validateControl(get(M.CONTROL),o.config,now,true,false);
  const path='normPublicationOutbox/'+operationId,job=get(path);
  if(!job)return {state:'NONE',operationId};
  N(job.schemaVersion==='norm-publication-outbox-v1'&&job.operationId===operationId,'RECONCILIATION_REQUIRED');
  if(job.state==='COMPLETED')return {state:'COMPLETED',operationId,replay:true};

  const notif=f4MemberNotifications_(),projectionWrites=[],sourceWrites=[];
  const denom=job.officialDenomination||job.versionLabel;
  const baseMeta={domain:'INSTITUTIONAL_NORMS',channelPolicy:'IN_APP_REQUIRED_MULTICHANNEL_READY',eventVersion:1,updateId:job.updateId,instrumentId:job.instrumentId,instrumentCode:job.instrumentCode||'',versionId:job.versionId,versionLabel:job.versionLabel,officialDenomination:denom,operationKind:job.operationKind,nature:job.nature,effectiveFrom:job.effectiveFrom,approvedOn:job.approvedOn||null};

  for(const pid of job.directorRecipients||[]){
   const opId=C.hash({kind:'NORM_PUB_DIR',operationId,pid}).slice(0,32);
   const d=notif.delivery(get,{personId:pid,operationId:opId,event:'NORM_PUBLISHED_DIRECTOR',title:('Atualização normativa publicada: '+job.instrumentTitle).slice(0,200),body:((job.nature==='EDITORIAL'?'Revisão editorial rev. '+job.editorialRevision:'Versão normativa '+denom)+' publicada automaticamente após conferência. '+job.summary.slice(0,180)).slice(0,1950),category:'NORMATIVO',metadata:baseMeta},now);
   projectionWrites.push(...d.writes);
  }

  // Editorial updates NEVER require member acknowledgment ("Tomei ciência").
  // Material normative changes ALWAYS generate mandatory member notice.
  if(job.requiresMemberAcknowledgment===true&&job.nature==='NORMATIVE'&&job.noticeId){
   const notice={
    schemaVersion:'institutional-norm-notice-v1',
    id:job.noticeId,active:true,requiresAcknowledgment:true,
    instrumentId:job.instrumentId,instrumentTitle:job.instrumentTitle,
    versionId:job.versionId,versionLabel:job.versionLabel,officialDenomination:denom,
    operationKind:job.operationKind,updateId:job.updateId,summary:job.summary,
    approvedOn:job.approvedOn,effectiveFrom:job.effectiveFrom,publishedAt:job.publishedAt,
    publicUrl:job.publicUrl||'',createdAt:now,
    noticeMeaning:'INFORMATIONAL_AWARENESS_NOT_CONSENT_OR_WAIVER'
   };
   const idx=get(M.NOTICE_INDEX)||{schemaVersion:'institutional-norm-notice-index-v1',revision:0,noticeIds:[],updatedAt:0};
   const nextIds=[job.noticeId,...(idx.noticeIds||[]).filter(id=>id!==job.noticeId)].slice(0,20);
   sourceWrites.push(
    {path:'institutionalNormNotices/'+job.noticeId,kind:'set',data:notice},
    {path:M.NOTICE_INDEX,kind:'set',data:{schemaVersion:'institutional-norm-notice-index-v1',revision:idx.revision+1,noticeIds:nextIds,updatedAt:now}}
   );
   if(c.memberNotificationsEnabled!==false){
    const overlay=new Map(projectionWrites.map(w=>[w.path,w.data]));
    const postGet=p=>overlay.has(p)?overlay.get(p):get(p);
    for(const pid of [...new Set(job.memberRecipients||[])].sort()){
     const opId=C.hash({kind:'NORM_PUB_MEM',operationId,pid}).slice(0,32);
     const d=notif.delivery(postGet,{personId:pid,operationId:opId,event:'NORM_PUBLISHED_MEMBER',title:('Norma atualizada: '+job.instrumentTitle+' ('+denom+')').slice(0,200),body:(job.summary.slice(0,200)+' Início da vigência: '+job.effectiveFrom+'. Consulte o documento atualizado e registre sua ciência no Portal.').slice(0,1950),category:'NORMATIVO',metadata:{...baseMeta,noticeId:job.noticeId,requiresAcknowledgment:true}},now);
     for(const w of d.writes){overlay.set(w.path,w.data);projectionWrites.push(w);}
    }
   }
  }

  const deduped=new Map();for(const w of projectionWrites)deduped.set(w.path,w);
  const nextJob={...job,revision:job.revision+1,state:'COMPLETED',deliveredAt:now};
  const result={state:'COMPLETED',operationId,noticeId:job.noticeId,replay:false};
  const P=f4TransactionPlans_(),plan={kind:'INSTITUTIONAL_NORM_PUBLICATION_OUTBOX',aggregateId:job.instrumentId,sourceWrites,headWrites:[],claimWrites:[],projectionWrites:[...deduped.values()],technicalWrites:[{path,kind:'set',data:nextJob}],deletes:[]};
  for(const w of [...sourceWrites,...deduped.values(),{path}])get(w.path);
  const finished=P.finalize(tx,plan,result,now,Math.min(c.expiresAt,now+60000));
  if(typeof o.sealAutomaticPlan==='function')o.sealAutomaticPlan(finished);
  return P.applyMutationPlan(tx,finished,o.clock());
 }

 // Compute expected validity state for an instrument as of todayDate (America/Cuiaba).
 function expectedValidity(get,instrument,c,now){
  const todayDate=Cal.civilDate(now);
  const versions=M.instrumentVersions(get,instrument);
  const revokedNow=!!(instrument.revocation?.effectiveFrom&&instrument.revocation.effectiveFrom<=todayDate)||(instrument.lifecycleState==='REVOKED'&&!instrument.revocation?.effectiveFrom);
  const replacedNow=!!(instrument.replacement?.effectiveFrom&&instrument.replacement.effectiveFrom<=todayDate)||(instrument.lifecycleState==='REPLACED'&&!instrument.replacement?.effectiveFrom);
  const archivedNow=instrument.lifecycleState==='ARCHIVED';
  let expectedLifecycle='ACTIVE',expectedCurrentVersionId=null,expectedPublicAccess=instrument.publicAccess,vigente=null;
  if(archivedNow){
   expectedLifecycle='ARCHIVED';
   expectedCurrentVersionId=null;
  }else if(revokedNow){
   expectedLifecycle='REVOKED';
   expectedCurrentVersionId=null;
  }else if(replacedNow){
   expectedLifecycle='REPLACED';
   expectedCurrentVersionId=null;
  }else{
   vigente=versions.find(v=>M.versionValidityState(v,versions,instrument,todayDate)==='VIGENTE')||null;
   expectedCurrentVersionId=vigente?vigente.id:null;
   if(vigente)expectedPublicAccess=M.versionAccessLevel(vigente,instrument);
  }
  const isCatDoc=['POLICY','GUIDANCE','REFERENCE'].includes(instrument.documentCategory);
  const nextInst={
   ...clone(instrument),
   lifecycleState:expectedLifecycle,
   currentVersionId:expectedCurrentVersionId,
   publicAccess:expectedPublicAccess,
   ...(vigente&&isCatDoc?{
    title:vigente.officialDenomination||instrument.title,
    officialDenomination:vigente.officialDenomination||instrument.officialDenomination,
    ...(Object.hasOwn(vigente,'description')&&vigente.description?{description:vigente.description}:{}),
    ...(Number.isInteger(vigente.publicOrder)?{publicOrder:vigente.publicOrder}:{}),
    ...(Object.hasOwn(vigente,'canonicalFormat')&&vigente.canonicalFormat?{canonicalFormat:vigente.canonicalFormat}:{}),
    ...(Object.hasOwn(vigente,'annexLabel')?{annexLabel:vigente.annexLabel||null}:{}),
    versionNumber:vigente.versionNumber||instrument.versionNumber||null,
    manifestationConfig:vigente.manifestationConfig||instrument.manifestationConfig,
    parentDocumentId:Object.hasOwn(vigente,'parentDocumentId')?(vigente.parentDocumentId||null):(instrument.parentDocumentId||null)
   }:{})
  };
  if(vigente&&isCatDoc&&Object.hasOwn(vigente,'shortName')){
   if(vigente.shortName===null||vigente.shortName==='')delete nextInst.shortName;
   else nextInst.shortName=vigente.shortName;
  }
  const currentPub=get('publicDocuments/'+instrument.id)||null;
  const expectedPub=c.publicProjectionEnabled!==false?M.publicDocumentProjection(p=>p==='institutionalNormInstruments/'+instrument.id?nextInst:get(p),nextInst,now):null;
  const hiddenPub=!expectedPub&&currentPub&&currentPub.published===true?M.hiddenPublicProjection(currentPub,nextInst,'RESTRITO'):null;
  const desiredPub=expectedPub||hiddenPub;
  const pubChanged=desiredPub?(!currentPub||C.hash(currentPub)!==C.hash(desiredPub)):false;
  const changed=instrument.lifecycleState!==expectedLifecycle||instrument.currentVersionId!==expectedCurrentVersionId||instrument.publicAccess!==expectedPublicAccess||C.hash(nextInst)!==C.hash(instrument)||pubChanged;
  return {changed,expectedLifecycle,expectedCurrentVersionId,nextInst,expectedPub:desiredPub,currentPub,todayDate};
 }

 function needsValidityReconcile(get,o,instrumentId){
  const now=o.clock(),c=M.validateControl(get(M.CONTROL),o.config,now,true,false);
  const inst=get('institutionalNormInstruments/'+instrumentId);
  if(!inst||!inst.versionIds?.length)return false;
  return expectedValidity(get,inst,c,now).changed;
 }

 // Automatic transition of published future-effective versions to VIGENTE
 // (and future revocations/replacements to effective) without human intervention
 // and without mutating sealed institutionalNormVersions/* or activating Core rules.
 function reconcileValidity(tx,o,instrumentId){
  N(C.id(instrumentId),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=o.clock();
  const c=M.validateControl(get(M.CONTROL),o.config,now,true,false);
  N(c.autoPublicationEnabled===true,'PILOT_DISABLED');
  const instrument=get('institutionalNormInstruments/'+instrumentId);
  N(instrument&&instrument.schemaVersion==='institutional-norm-instrument-v1','RESOURCE_NOT_FOUND');
  const exp=expectedValidity(get,instrument,c,now);
  if(!exp.changed)return {state:'UNCHANGED',instrumentId,lifecycleState:instrument.lifecycleState,currentVersionId:instrument.currentVersionId};
  const operationId=C.hash({kind:'NORM_AUTO_VALIDITY',instrumentId,lifecycleState:exp.expectedLifecycle,currentVersionId:exp.expectedCurrentVersionId,pubHash:exp.expectedPub?hash(exp.expectedPub):null}).slice(0,32);
  const receiptPath='normPublicationReceipts/'+operationId,existing=get(receiptPath);
  if(existing){
   N(existing.instrumentId===instrumentId&&existing.state==='COMPLETED','OPERATION_CONFLICT');
   return {...existing.result,replay:true};
  }
  for(const prefix of ['commandExecutorOwners','normPublicationAudit'])N(!get(prefix+'/'+operationId),'OPERATION_CONFLICT');
  const nextInst={...exp.nextInst,revision:instrument.revision+1,updatedAt:now};
  const sourceWrites=[{path:'institutionalNormInstruments/'+nextInst.id,kind:'set',data:nextInst}];
  const projectionWrites=exp.expectedPub?[{path:'publicDocuments/'+nextInst.id,kind:'set',data:exp.expectedPub}]:[];
  const result={state:'COMPLETED',operationId,instrumentId:nextInst.id,lifecycleState:nextInst.lifecycleState,currentVersionId:nextInst.currentVersionId,publicStatus:exp.expectedPub?.status||null,effectiveDateCuiaba:exp.todayDate,operationalRulesActivated:false,replay:false};
  const receipt={schemaVersion:'norm-validity-receipt-v1',state:'COMPLETED',instrumentId:nextInst.id,operationId,actorKind:'CANONICAL_SYSTEM_CONSEQUENCE',executor:c.executor,projectId:c.projectId,epoch:c.epoch,at:now,result};
  const technicalWrites=[
   {path:receiptPath,kind:'set',data:receipt},
   {path:'commandExecutorOwners/'+operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'NORM_AUTOMATIC_VALIDITY',commandType:'institutional.norm.validity.transition',activityId:'institutionalNormInstruments/'+nextInst.id,operationId,ownerUid:ACTOR,digest:hash(receipt),executor:c.executor,epoch:c.epoch,createdAt:F.Timestamp.fromMillis(now)}},
   {path:'normPublicationAudit/'+operationId,kind:'set',data:{...receipt,before:instrument,after:nextInst}}
  ];
  const P=f4TransactionPlans_(),plan={kind:'INSTITUTIONAL_NORM_VALIDITY',aggregateId:nextInst.id,sourceWrites,headWrites:[],claimWrites:[],projectionWrites,technicalWrites,deletes:[]};
  for(const w of [...sourceWrites,...projectionWrites,...technicalWrites])get(w.path);
  const finished=P.finalize(tx,plan,result,now,Math.min(c.expiresAt,now+60000));
  if(typeof o.sealAutomaticPlan==='function')o.sealAutomaticPlan(finished);
  return P.applyMutationPlan(tx,finished,o.clock());
 }

 // Notify newly seated directors during an open conference without altering endsAt.
 function syncConferenceDirectors(tx,o,updateId){
  N(C.id(updateId),'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data(),now=o.clock();
  const c=M.validateControl(get(M.CONTROL),o.config,now,true,false);
  N(c.autoPublicationEnabled===true,'PILOT_DISABLED');
  const u=get('institutionalNormUpdates/'+updateId);
  if(!u||u.state!=='IN_CONFERENCE'||now>=u.conference.endsAt)return {state:'UNCHANGED',updateId};
  const comp=M.boardComposition(get,o.config,u.boardId,now);
  const existingNotified=u.conference.notifiedDirectorPersonIds||[];
  const newDirectors=comp.people.map(x=>x.personId).filter(pid=>pid!==u.authorPersonId&&!existingNotified.includes(pid)).sort();
  if(!newDirectors.length)return {state:'UNCHANGED',updateId};
  const operationId=C.hash({kind:'NORM_SYNC_DIRECTORS',updateId:u.id,cycle:u.conference.cycle,newDirectors}).slice(0,32);
  const receiptPath='normPublicationReceipts/'+operationId,existing=get(receiptPath);
  if(existing)return {...existing.result,replay:true};
  for(const prefix of ['commandExecutorOwners','normPublicationAudit'])N(!get(prefix+'/'+operationId),'OPERATION_CONFLICT');
  const next=clone(u);
  next.revision+=1;next.updatedAt=now;
  next.conference={...u.conference,notifiedDirectorPersonIds:[...existingNotified,...newDirectors],directorsSnapshot:comp};
  const notifTitle=(u.nature==='EDITORIAL'?'Revisão editorial em conferência: ':'Atualização normativa em conferência: ')+u.instrumentTitle;
  const notifBody=u.summary.slice(0,220)+' Prazo de contestação preservado até '+u.conference.endCivilDate+' (America/Cuiaba).';
  const projectionWrites=M.notifyRecipients(get,newDirectors,'NORM_CONFERENCE_SUBMITTED',notifTitle,notifBody,operationId,{updateId:u.id,instrumentId:u.instrumentId,instrumentCode:u.instrumentCode,officialDenomination:u.officialDenomination||u.targetVersionLabel,operationKind:u.operationKind,nature:u.nature,effectiveFrom:u.effectiveFrom,newlySeatedDirector:true},now);
  const sourceWrites=[{path:'institutionalNormUpdates/'+next.id,kind:'set',data:next}];
  const result={state:'COMPLETED',operationId,updateId:u.id,newDirectors,preservedEndsAt:u.conference.endsAt,replay:false};
  const receipt={schemaVersion:'norm-director-sync-receipt-v1',state:'COMPLETED',updateId:u.id,operationId,actorKind:'CANONICAL_SYSTEM_CONSEQUENCE',executor:c.executor,projectId:c.projectId,epoch:c.epoch,at:now,result};
  const technicalWrites=[
   {path:receiptPath,kind:'set',data:receipt},
   {path:'commandExecutorOwners/'+operationId,kind:'set',data:{schemaVersion:'institutional-command-owner-v1',routeId:'NORM_DIRECTOR_SYNC',commandType:'institutional.norm.director.sync',activityId:'institutionalNormUpdates/'+u.id,operationId,ownerUid:ACTOR,digest:hash(receipt),executor:c.executor,epoch:c.epoch,createdAt:F.Timestamp.fromMillis(now)}},
   {path:'normPublicationAudit/'+operationId,kind:'set',data:{...receipt,before:u,after:next}}
  ];
  const P=f4TransactionPlans_(),plan={kind:'INSTITUTIONAL_NORM_DIRECTOR_SYNC',aggregateId:u.instrumentId,sourceWrites,headWrites:[],claimWrites:[],projectionWrites,technicalWrites,deletes:[]};
  for(const w of [...sourceWrites,...projectionWrites,...technicalWrites])get(w.path);
  const finished=P.finalize(tx,plan,result,now,Math.min(c.expiresAt,now+60000));
  if(typeof o.sealAutomaticPlan==='function')o.sealAutomaticPlan(finished);
  return P.applyMutationPlan(tx,finished,o.clock());
 }

 return {ACTOR,opKey,publish,deliverOutbox,needsValidityReconcile,reconcileValidity,syncConferenceDirectors};
}
