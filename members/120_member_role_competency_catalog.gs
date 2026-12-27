// CAMP-08 (Onda 2C.1-A): Versioned Role Competency Catalog (Layer 2) guarded
// by immutable institutional invariants in code (Layer 1).
// Never infers authority from informational UI catalogs (113_member_access_catalog.gs).
// Does not expand RESERVED/SELF capabilities or expose forbidden private fields.
function f4RoleCompetencyCatalog_() {
 const C=f4Core_(),K=f4MemberAuthzContracts_(),MC=f4MemberContracts_(),N=K.need;
 const CATALOG_COLLECTION='institutionalRoleCompetencyCatalogs';
 const SCHEMA_VERSION='role-competency-catalog-v1';

 // Layer 1 — Immutable code invariants (a Firestore catalog CANNOT override or widen these).
 const RESERVED_CAPABILITIES=Object.freeze([
  'PEOPLE_CADASTRAL_READ',
  'MEMBERS_PRIVATE_AUDIT',
  'MEMBERS_BINDING_MANAGE',
  'MEMBERS_DISCIPLINE_EXECUTE',
  'INSTITUTIONAL_BOARD_ENACT',
  'INSTITUTIONAL_BOARD_MANIFEST',
  'INSTITUTIONAL_NORM_MANAGE',
  'INSTITUTIONAL_PARAMETER_DECIDE',
  'ACTIVITY_RECTIFICATION_AUTHORIZE',
  'ACTIVITY_ATTENDANCE_EXCEPTION_AUTHORIZE',
  'THEME_REGULARIZE_ADMIN'
 ]);
 const SELF_ONLY_CAPABILITIES=Object.freeze([
  'MEMBERS_SELF_READ',
  'MEMBERS_SELF_UPDATE',
  'MEMBERS_VOLUNTARY_REQUEST'
 ]);
 const FORBIDDEN_DIRECTORY_FIELDS=Object.freeze([
  'cpf','cpfMasked','cpfReveal','phone','contactEmail','birthDate',
  'naturalness','sex','academicReference','exitReason','dismissalReason',
  'evidenceRef','attachments','contestationHistory'
 ]);
 const ACTIVE_DIRECTORY_BASE_FIELDS=Object.freeze([
  'idPessoa','displayLabel','state','categories','functions','relations','history'
 ]);
 const P7A_DIRECTORY_FIELDS=Object.freeze(['academicSummary','rga']);
 const ALL_ACTIVE_DIRECTORY_FIELDS=Object.freeze([...ACTIVE_DIRECTORY_BASE_FIELDS,...P7A_DIRECTORY_FIELDS]);

 // Decision 15 (26/12/2026): strictly Administração and Presidência may read minimal historical egress/dismissed records.
 // Vice-Presidente may only inherit President's historical minimum authority during verified formal substitution.
 const HISTORICAL_MINIMUM_ALLOWED_ROLES=Object.freeze(['DIRETOR_ADMINISTRATIVO','PRESIDENTE']);
 const HISTORICAL_MINIMUM_FIELDS=Object.freeze([
  'idPessoa','displayLabel','institutionalCode','state','categories','functions','periods'
 ]);
 const HISTORICAL_MINIMUM_PURPOSES=Object.freeze([
  'HISTORICAL_VERIFICATION','INSTITUTIONAL_MEMORY','CERTIFICATION_SUPPORT','GOVERNANCE_AUDIT'
 ]);
 const AUTHORIZATION_ORIGINS=Object.freeze([
  'ACTIVE_ROLE_FUNCTION',
  'SELF_ACCESS',
  'EXPLICIT_INDIVIDUAL_GRANT',
  'ADVISOR_DELEGATION',
  'HISTORICAL_LABEL_ONLY'
 ]);
 const DIRECTIVE_ROLES_9=Object.freeze([
  'PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO','DIRETOR_RECURSOS_HUMANOS',
  'DIRETOR_FINANCEIRO','TESOUREIRO','DIRETOR_COMUNICACAO','DIRETOR_EXTENSAO','DIRETOR_TEMPORARIO'
 ]);
 const POLICY_ROLES_7=Object.freeze([
  'PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO','DIRETOR_RECURSOS_HUMANOS',
  'DIRETOR_FINANCEIRO','DIRETOR_COMUNICACAO','DIRETOR_EXTENSAO'
 ]);
 const ROLE_ENTRY_KEYS=[
  'group','scopes','directoryActiveEnabled','directoryActiveMask',
  'p7aAllowed','historicalMinimumEnabled','historicalMinimumMask',
  'requiresPresidentialSubstitution','exclusivePresidentialActsAllowed','allowedTemporaryRoleIds'
 ];
 const CATALOG_KEYS=[
  'schemaVersion','versionId','revision','active','approvalRef','normativeRef',
  'issuedAt','expiresAt','contentHash','roles'
 ];

 function toMillis(v){
  if(v&&typeof v.toMillis==='function'&&Number.isSafeInteger(v.toMillis()))return v.toMillis();
  if(Number.isSafeInteger(v)&&v>=0)return v;
  N(false,'ACCESS_REVOKED');
 }
 function payloadWithoutHash(doc){
  const out={};
  for(const k of CATALOG_KEYS){
   if(k==='contentHash')continue;
   if(Object.prototype.hasOwnProperty.call(doc,k))out[k]=doc[k];
  }
  return out;
 }
 function computeContentHash(doc){
  return K.digest(payloadWithoutHash(doc));
 }
 function validateRoleEntry(roleKey,entry){
  const isTemp=roleKey==='DIRETOR_TEMPORARIO';
  const isCouncil=roleKey==='CONSELHEIRO_CONSULTIVO';
  const known=MC.roles[roleKey];
  N(isTemp||isCouncil||Boolean(known),'ACCESS_REVOKED');
  C.exact(entry,ROLE_ENTRY_KEYS);
  N(typeof entry.directoryActiveEnabled==='boolean','ACCESS_REVOKED');
  N(typeof entry.p7aAllowed==='boolean','ACCESS_REVOKED');
  N(typeof entry.historicalMinimumEnabled==='boolean','ACCESS_REVOKED');
  N(typeof entry.requiresPresidentialSubstitution==='boolean','ACCESS_REVOKED');
  N(typeof entry.exclusivePresidentialActsAllowed==='boolean','ACCESS_REVOKED');
  N(Array.isArray(entry.scopes)&&new Set(entry.scopes).size===entry.scopes.length&&entry.scopes.every(s=>MC.scopes.includes(s)),'ACCESS_REVOKED');
  N(Array.isArray(entry.directoryActiveMask)&&new Set(entry.directoryActiveMask).size===entry.directoryActiveMask.length,'ACCESS_REVOKED');
  N(Array.isArray(entry.historicalMinimumMask)&&new Set(entry.historicalMinimumMask).size===entry.historicalMinimumMask.length,'ACCESS_REVOKED');

  // Group and scope invariants (Layer 1 — catalog cannot remap role groups or broaden scopes).
  if(isTemp){
   N(entry.group==='DIRETORIA'&&entry.scopes.length>0,'ACCESS_REVOKED');
   N(entry.allowedTemporaryRoleIds===null||(Array.isArray(entry.allowedTemporaryRoleIds)&&entry.allowedTemporaryRoleIds.length>0&&new Set(entry.allowedTemporaryRoleIds).size===entry.allowedTemporaryRoleIds.length&&entry.allowedTemporaryRoleIds.every(C.id)),'ACCESS_REVOKED');
   N(entry.historicalMinimumEnabled===false,'ACCESS_REVOKED');
   N(entry.exclusivePresidentialActsAllowed===false,'ACCESS_REVOKED');
  }else if(isCouncil){
   N(entry.group==='CONSELHO'&&entry.scopes.length===0,'ACCESS_REVOKED');
   N(entry.allowedTemporaryRoleIds===null,'ACCESS_REVOKED');
   N(entry.directoryActiveEnabled===false&&entry.p7aAllowed===false&&entry.historicalMinimumEnabled===false&&entry.exclusivePresidentialActsAllowed===false,'ACCESS_REVOKED');
  }else{
   const [expectedGroup,expectedScope]=known;
   N(entry.group===expectedGroup,'ACCESS_REVOKED');
   N(entry.scopes.length===1&&entry.scopes[0]===expectedScope,'ACCESS_REVOKED');
   N(entry.allowedTemporaryRoleIds===null,'ACCESS_REVOKED');
  }

  // Explicitly forbid sensitive fields anywhere in directory or historical masks.
  for(const f of entry.directoryActiveMask){
   N(!FORBIDDEN_DIRECTORY_FIELDS.includes(f),'ACCESS_REVOKED');
   N(ALL_ACTIVE_DIRECTORY_FIELDS.includes(f),'ACCESS_REVOKED');
  }
  for(const f of entry.historicalMinimumMask){
   N(!FORBIDDEN_DIRECTORY_FIELDS.includes(f),'ACCESS_REVOKED');
   N(!P7A_DIRECTORY_FIELDS.includes(f),'ACCESS_REVOKED');
   N(HISTORICAL_MINIMUM_FIELDS.includes(f),'ACCESS_REVOKED');
  }

  // Finance separation: DIRETOR_FINANCEIRO and TESOUREIRO stay strictly bound to FINANCAS.
  if(['DIRETOR_FINANCEIRO','TESOUREIRO'].includes(roleKey)){
   N(entry.group==='DIRETORIA'&&entry.scopes.length===1&&entry.scopes[0]==='FINANCAS','ACCESS_REVOKED');
   N(entry.historicalMinimumEnabled===false&&entry.exclusivePresidentialActsAllowed===false,'ACCESS_REVOKED');
  }
  // Vice-Presidente active directory read does NOT depend on presidential substitution.
  // Exclusive presidential acts remain forbidden on bare Vice.
  if(roleKey==='VICE_PRESIDENTE'){
   N(entry.requiresPresidentialSubstitution===false,'ACCESS_REVOKED');
   N(entry.exclusivePresidentialActsAllowed===false,'ACCESS_REVOKED');
   N(entry.historicalMinimumEnabled===false,'ACCESS_REVOKED');
  }
  // Exclusive presidential acts allowed strictly for PRESIDENTE.
  if(entry.exclusivePresidentialActsAllowed===true){
   N(roleKey==='PRESIDENTE','ACCESS_REVOKED');
  }
  // Decision 15 Layer 1 guard: historicalMinimumEnabled strictly restricted to Administração and Presidência.
  if(entry.historicalMinimumEnabled===true){
   N(HISTORICAL_MINIMUM_ALLOWED_ROLES.includes(roleKey),'ACCESS_REVOKED');
   N(entry.requiresPresidentialSubstitution===false,'ACCESS_REVOKED');
   N(['idPessoa','displayLabel','state'].every(f=>entry.historicalMinimumMask.includes(f)),'ACCESS_REVOKED');
  }
  // Non-directive groups (ASSESSORIA / CONSELHO) never get blanket directory or historical access from the role catalog.
  if(entry.group!=='DIRETORIA'){
   N(entry.directoryActiveEnabled===false&&entry.p7aAllowed===false&&entry.historicalMinimumEnabled===false&&entry.exclusivePresidentialActsAllowed===false,'ACCESS_REVOKED');
  }
  if(!entry.p7aAllowed){
   N(!entry.directoryActiveMask.some(f=>P7A_DIRECTORY_FIELDS.includes(f)),'ACCESS_REVOKED');
  }
  if(entry.directoryActiveEnabled){
   N(['idPessoa','displayLabel'].every(f=>entry.directoryActiveMask.includes(f)),'ACCESS_REVOKED');
  }else{
   N(entry.directoryActiveMask.length===0&&entry.p7aAllowed===false,'ACCESS_REVOKED');
  }
  if(!entry.historicalMinimumEnabled){
   N(entry.historicalMinimumMask.length===0,'ACCESS_REVOKED');
  }
 }
 function validateCatalog(doc,now){
  N(doc&&typeof doc==='object'&&Object.getPrototypeOf(doc)===Object.prototype,'ACCESS_REVOKED');
  C.exact(doc,CATALOG_KEYS);
  N(doc.schemaVersion===SCHEMA_VERSION&&C.id(doc.versionId)&&K.positive(doc.revision)&&doc.active===true&&C.id(doc.approvalRef)&&C.id(doc.normativeRef),'ACCESS_REVOKED');
  const issuedMs=toMillis(doc.issuedAt),expiresMs=toMillis(doc.expiresAt);
  N(issuedMs<expiresMs,'ACCESS_REVOKED');
  if(Number.isSafeInteger(now))N(issuedMs<=now&&now<expiresMs,'ACCESS_REVOKED');
  N(typeof doc.contentHash==='string'&&/^[a-f0-9]{64}$/.test(doc.contentHash),'ACCESS_REVOKED');
  N(computeContentHash(doc)===doc.contentHash,'ACCESS_REVOKED');
  N(doc.roles&&typeof doc.roles==='object'&&Object.getPrototypeOf(doc.roles)===Object.prototype,'ACCESS_REVOKED');
  const roleKeys=Object.keys(doc.roles);
  N(roleKeys.length>0&&roleKeys.length<=40,'ACCESS_REVOKED');
  for(const rk of roleKeys)validateRoleEntry(rk,doc.roles[rk]);
  return {...doc,_issuedMs:issuedMs,_expiresMs:expiresMs};
 }

 function proposedReferenceCatalog(opts={}){
  const versionId=opts.versionId||'ROLE_CATALOG_2C1A_V1';
  const revision=Number.isSafeInteger(opts.revision)&&opts.revision>0?opts.revision:1;
  const approvalRef=opts.approvalRef||'CAMP08_2C1A_REFERENCE';
  const normativeRef=opts.normativeRef||'REGIMENTO_GEAPA_V3_20261126';
  const issuedAt=opts.issuedAt!==undefined?opts.issuedAt:Date.UTC(2026,11,26,0,0,0);
  const expiresAt=opts.expiresAt!==undefined?opts.expiresAt:Date.UTC(2027,5,1,4,0,0);
  const includeP7a=opts.includeP7a===true;
  const activeMask=includeP7a?[...ACTIVE_DIRECTORY_BASE_FIELDS,...P7A_DIRECTORY_FIELDS]:[...ACTIVE_DIRECTORY_BASE_FIELDS];
  const allowedTemporaryScopes=Array.isArray(opts.allowedTemporaryScopes)&&opts.allowedTemporaryScopes.length>0?opts.allowedTemporaryScopes:['EVENTOS'];
  const allowedTemporaryRoleIds=Array.isArray(opts.allowedTemporaryRoleIds)&&opts.allowedTemporaryRoleIds.length>0?opts.allowedTemporaryRoleIds:null;
  const dirEntry=(roleKey,histEnabled=false)=>({
   group:'DIRETORIA',
   scopes:[MC.roles[roleKey][1]],
   directoryActiveEnabled:true,
   directoryActiveMask:activeMask.slice(),
   p7aAllowed:includeP7a,
   historicalMinimumEnabled:histEnabled,
   historicalMinimumMask:histEnabled?HISTORICAL_MINIMUM_FIELDS.slice():[],
   requiresPresidentialSubstitution:false,
   exclusivePresidentialActsAllowed:roleKey==='PRESIDENTE',
   allowedTemporaryRoleIds:null
  });
  const roles={
   PRESIDENTE:dirEntry('PRESIDENTE',true),
   VICE_PRESIDENTE:dirEntry('VICE_PRESIDENTE',false),
   DIRETOR_ADMINISTRATIVO:dirEntry('DIRETOR_ADMINISTRATIVO',true),
   DIRETOR_RECURSOS_HUMANOS:dirEntry('DIRETOR_RECURSOS_HUMANOS',false),
   DIRETOR_FINANCEIRO:dirEntry('DIRETOR_FINANCEIRO',false),
   TESOUREIRO:dirEntry('TESOUREIRO',false),
   DIRETOR_COMUNICACAO:dirEntry('DIRETOR_COMUNICACAO',false),
   DIRETOR_EXTENSAO:dirEntry('DIRETOR_EXTENSAO',false),
   DIRETOR_TEMPORARIO:{
    group:'DIRETORIA',
    scopes:allowedTemporaryScopes.slice(),
    directoryActiveEnabled:true,
    directoryActiveMask:activeMask.slice(),
    p7aAllowed:includeP7a,
    historicalMinimumEnabled:false,
    historicalMinimumMask:[],
    requiresPresidentialSubstitution:false,
    exclusivePresidentialActsAllowed:false,
    allowedTemporaryRoleIds
   },
   CONSELHEIRO_CONSULTIVO:{
    group:'CONSELHO',
    scopes:[],
    directoryActiveEnabled:false,
    directoryActiveMask:[],
    p7aAllowed:false,
    historicalMinimumEnabled:false,
    historicalMinimumMask:[],
    requiresPresidentialSubstitution:false,
    exclusivePresidentialActsAllowed:false,
    allowedTemporaryRoleIds:null
   }
  };
  for(const [rk,[grp,sc]] of Object.entries(MC.roles)){
   if(grp==='ASSESSORIA'){
    roles[rk]={
     group:'ASSESSORIA',
     scopes:[sc],
     directoryActiveEnabled:false,
     directoryActiveMask:[],
     p7aAllowed:false,
     historicalMinimumEnabled:false,
     historicalMinimumMask:[],
     requiresPresidentialSubstitution:false,
     exclusivePresidentialActsAllowed:false,
     allowedTemporaryRoleIds:null
    };
   }
  }
  const base={schemaVersion:SCHEMA_VERSION,versionId,revision,active:true,approvalRef,normativeRef,issuedAt,expiresAt,roles};
  return {...base,contentHash:computeContentHash(base)};
 }

 function resolveActorRoleDirectoryEntry(get,actor,catalog,now,opts={}){
  const validCat=validateCatalog(catalog,now);
  const p7aEnabled=opts.p7aEnabled===true;
  const historicalMinimumEnabled=opts.historicalMinimumEnabled===true;
  const activeMaskSet=new Set();
  const matchedFunctions=[];
  const matchedRoles=[];
  let canReadHistoricalMinimum=false;
  let historicalMinimumOrigin=null;
  let historicalRoleKey=null;
  let activeAuthorizingRoleKey=null;
  let p7aAuthorizingRoleKey=null;
  let histMaskSet=new Set();
  let viceSubstituted=false;
  const fnEnds=[];

  for(const fn of actor.derived.currentFunctions||[]){
   const entry=validCat.roles[fn.roleKey];
   if(!entry)continue;
   const roleDoc=actor.actor.d['memberRoleCatalog/'+fn.idCargo];
   if(!roleDoc||roleDoc.active!==true)continue;
   if(!actor.actor.M.functionEligible(actor.derived.state.state,roleDoc))continue;
   if(fn.group!==entry.group||!entry.scopes.includes(fn.scopeKey))continue;
   if(fn.roleKey==='DIRETOR_TEMPORARIO'&&entry.allowedTemporaryRoleIds!==null&&!entry.allowedTemporaryRoleIds.includes(fn.idCargo))continue;

   const ivEnd=actor.actor.M.interval(fn.startDate,fn.endDateReal||fn.endDatePlanned).z;
   if(ivEnd<=now)continue;

   if(entry.directoryActiveEnabled){
    const allowedFields=entry.directoryActiveMask.filter(f=>!P7A_DIRECTORY_FIELDS.includes(f)||(p7aEnabled&&entry.p7aAllowed));
    if(['idPessoa','displayLabel'].every(f=>allowedFields.includes(f))){
     for(const f of allowedFields)activeMaskSet.add(f);
     if(activeAuthorizingRoleKey===null)activeAuthorizingRoleKey=fn.roleKey;
     if(p7aAuthorizingRoleKey===null&&p7aEnabled&&entry.p7aAllowed&&allowedFields.includes('rga'))p7aAuthorizingRoleKey=fn.roleKey;
     matchedFunctions.push(fn);
     matchedRoles.push({roleKey:fn.roleKey,group:fn.group,scopeKey:fn.scopeKey,functionId:fn.idVigencia,roleId:fn.idCargo,origin:'ACTIVE_ROLE_FUNCTION'});
     fnEnds.push(ivEnd);
    }
   }

   if(historicalMinimumEnabled&&entry.historicalMinimumEnabled&&HISTORICAL_MINIMUM_ALLOWED_ROLES.includes(fn.roleKey)){
    if(!canReadHistoricalMinimum){
     canReadHistoricalMinimum=true;
     historicalMinimumOrigin='ACTIVE_ROLE_FUNCTION';
     historicalRoleKey=fn.roleKey;
    }
    for(const f of entry.historicalMinimumMask)histMaskSet.add(f);
   }

   // Vice-Presidente may exercise President's historical minimum read ONLY under verified formal substitution/vacancy.
   if(historicalMinimumEnabled&&!canReadHistoricalMinimum&&fn.roleKey==='VICE_PRESIDENTE'&&validCat.roles.PRESIDENTE?.historicalMinimumEnabled===true&&typeof f4PresidentialAuthority_==='function'){
    const pa=f4PresidentialAuthority_().resolve(get,actor.binding.idPessoa,fn.idDiretoria,now,{config:opts.config,allowQuery:Boolean(opts.config),requireBoard:true,requireReason:true});
    if(pa.authorized===true&&['VICE_PRESIDENTE_SUBSTITUICAO','VICE_PRESIDENTE_VACANCIA'].includes(pa.kind)){
     canReadHistoricalMinimum=true;
     viceSubstituted=true;
     historicalMinimumOrigin='PRESIDENTIAL_SUBSTITUTION';
     historicalRoleKey='VICE_PRESIDENTE';
     for(const f of validCat.roles.PRESIDENTE.historicalMinimumMask)histMaskSet.add(f);
    }
   }
  }

  return {
   origin:'ACTIVE_ROLE_FUNCTION',
   catalogVersionId:validCat.versionId,
   catalogRevision:validCat.revision,
   matchedFunctions,
   matchedRoles,
   activeAuthorizingRoleKey,
   p7aAuthorizingRoleKey,
   dynamicMask:[...activeMaskSet],
   canReadDynamic:matchedFunctions.length>0&&activeMaskSet.has('idPessoa')&&activeMaskSet.has('displayLabel'),
   canReadP7aDynamic:activeMaskSet.has('academicSummary')||activeMaskSet.has('rga'),
   canReadHistoricalMinimum,
   historicalMinimumMask:canReadHistoricalMinimum?[...histMaskSet]:[],
   historicalMinimumOrigin,
   historicalRoleKey,
   viceSubstituted,
   expiresAt:Math.min(validCat._expiresMs,...fnEnds)
  };
 }

 return {
  CATALOG_COLLECTION,
  SCHEMA_VERSION,
  RESERVED_CAPABILITIES,
  SELF_ONLY_CAPABILITIES,
  FORBIDDEN_DIRECTORY_FIELDS,
  ACTIVE_DIRECTORY_BASE_FIELDS,
  P7A_DIRECTORY_FIELDS,
  ALL_ACTIVE_DIRECTORY_FIELDS,
  HISTORICAL_MINIMUM_ALLOWED_ROLES,
  HISTORICAL_MINIMUM_FIELDS,
  HISTORICAL_MINIMUM_PURPOSES,
  AUTHORIZATION_ORIGINS,
  DIRECTIVE_ROLES_9,
  POLICY_ROLES_7,
  computeContentHash,
  validateRoleEntry,
  validateCatalog,
  proposedReferenceCatalog,
  resolveActorRoleDirectoryEntry
 };
}
