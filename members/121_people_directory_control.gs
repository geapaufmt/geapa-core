// CAMP-08 (Onda 2C.1-A): Dedicated control document peopleDirectoryControl/current
// separating PEOPLE_DIRECTORY_READ from memberOperationalConfig/portal.policyIds.
// Supports LEGACY (default), COMPARE (shadow evaluation — never alters real access),
// and SECTORAL (new authoritative path — fails closed, never falls back to legacy).
function f4PeopleDirectoryControl_() {
 const C=f4Core_(),K=f4MemberAuthzContracts_(),Cat=f4RoleCompetencyCatalog_(),N=K.need;
 const CONTROL_PATH='peopleDirectoryControl/current';
 const SCHEMA_VERSION='people-directory-control-v1';
 const VALID_MODES=Object.freeze(['LEGACY','COMPARE','SECTORAL']);
 const CONTROL_KEYS=[
  'schemaVersion','projectId','revision','enabled','browserEnabled','mode',
  'approvalRef','appCheck','issuedAt','expiresAt','catalogVersionId',
  'policyIdsByRole','p7aEnabled','historicalMinimumEnabled','updatedAt'
 ];

 function toMillis(v){
  if(v&&typeof v.toMillis==='function'&&Number.isSafeInteger(v.toMillis()))return v.toMillis();
  if(Number.isSafeInteger(v)&&v>=0)return v;
  N(false,'ACCESS_REVOKED');
 }
 function validateControl(ctrl,config,now){
  N(ctrl&&typeof ctrl==='object'&&Object.getPrototypeOf(ctrl)===Object.prototype,'ACCESS_REVOKED');
  C.exact(ctrl,CONTROL_KEYS);
  N(ctrl.schemaVersion===SCHEMA_VERSION,'ACCESS_REVOKED');
  N(ctrl.enabled===true&&ctrl.browserEnabled===true,'ACCESS_REVOKED');
  N(VALID_MODES.includes(ctrl.mode),'ACCESS_REVOKED');
  N(K.positive(ctrl.revision)&&C.id(ctrl.approvalRef),'ACCESS_REVOKED');
  if(config?.projectId&&ctrl.projectId!==undefined)N(ctrl.projectId===config.projectId,'ACCESS_REVOKED');
  N(ctrl.appCheck&&ctrl.appCheck.mode==='REQUIRED'&&Array.isArray(ctrl.appCheck.appIds)&&ctrl.appCheck.appIds.length>0&&ctrl.appCheck.appIds.length<=4&&ctrl.appCheck.appIds.every(x=>typeof x==='string'&&x.length>0&&x.length<=200&&/^[A-Za-z0-9:_-]+$/.test(x)),'ACCESS_REVOKED');
  const issuedMs=toMillis(ctrl.issuedAt),expiresMs=toMillis(ctrl.expiresAt);
  N(issuedMs<expiresMs,'ACCESS_REVOKED');
  if(Number.isSafeInteger(now))N(issuedMs<=now&&now<expiresMs,'ACCESS_REVOKED');
  toMillis(ctrl.updatedAt);
  N(typeof ctrl.p7aEnabled==='boolean'&&typeof ctrl.historicalMinimumEnabled==='boolean','ACCESS_REVOKED');
  N(ctrl.catalogVersionId===null||C.id(ctrl.catalogVersionId),'ACCESS_REVOKED');
  if(ctrl.policyIdsByRole!==null){
   N(ctrl.policyIdsByRole&&typeof ctrl.policyIdsByRole==='object'&&Object.getPrototypeOf(ctrl.policyIdsByRole)===Object.prototype,'ACCESS_REVOKED');
   const keys=Object.keys(ctrl.policyIdsByRole);
   N(keys.length<=16,'ACCESS_REVOKED');
   for(const rk of keys){
    N((Object.prototype.hasOwnProperty.call(f4MemberContracts_().roles,rk)||rk==='DIRETOR_TEMPORARIO')&&C.id(ctrl.policyIdsByRole[rk]),'ACCESS_REVOKED');
   }
  }
  if(ctrl.mode!=='LEGACY'){
   const hasPolicyMap=ctrl.policyIdsByRole&&Object.keys(ctrl.policyIdsByRole).length>0;
   N(ctrl.catalogVersionId!==null||hasPolicyMap,'ACCESS_REVOKED');
  }
  return {...ctrl,_issuedMs:issuedMs,_expiresMs:expiresMs};
 }

 // O(1) lookup: reads at most 1 catalog document and/or 1 policy doc per active actor role.
 // NEVER scans all policies in memberAuthzPolicies or memberOperationalConfig/portal.
 function evaluateProposedAccess(get,config,actor,rawCtrl,now,opts={}){
  const ctrl=validateControl(rawCtrl,config,now);
  const sources=[];
  const dynamicMaskSet=new Set();
  const fnEnds=[];
  let canReadHistoricalMinimum=false;
  let historicalMinimumMask=[];
  let historicalMinimumOrigin=null;
  let historicalRoleKey=null;
  let viceSubstituted=false;
  let matchedRoles=[];
  let deadline=Math.min(
   opts.identityExpiresAt||ctrl._expiresMs,
   C.ms(actor.state.validUntil),
   C.ms(actor.derived.state.validUntil),
   ctrl._expiresMs
  );

  // Branch A: versioned catalog (Layer 2 bounded by Layer 1 code invariants) — 1 Firestore read (or index lookup for EFFECTIVE_LATEST).
  if(ctrl.catalogVersionId!==null){
   let catDoc=null;
   if(ctrl.catalogVersionId==='EFFECTIVE_LATEST'){
    const idxDoc=get('institutionalRoleCompetencyCatalogIndexes/current');
    if(idxDoc&&Array.isArray(idxDoc.ids)){
     let best=null;
     for(const vid of idxDoc.ids){
      const cand=get(Cat.CATALOG_COLLECTION+'/'+vid);
      if(!cand||cand.active!==true)continue;
      const sm=cand.issuedAt?.toMillis?cand.issuedAt.toMillis():cand.issuedAt;
      const em=cand.expiresAt?.toMillis?cand.expiresAt.toMillis():cand.expiresAt;
      if(Number.isSafeInteger(sm)&&Number.isSafeInteger(em)&&sm<=now&&now<em){
       if(!best||cand.revision>best.revision)best=cand;
      }
     }
     catDoc=best;
    }
   }else{
    const catPath=Cat.CATALOG_COLLECTION+'/'+ctrl.catalogVersionId;
    catDoc=Object.prototype.hasOwnProperty.call(opts,'prefetchedCatalog')?opts.prefetchedCatalog:get(catPath);
   }
   N(catDoc,'ACCESS_REVOKED');
   const resolved=Cat.resolveActorRoleDirectoryEntry(get,actor,catDoc,now,{
    config,
    p7aEnabled:ctrl.p7aEnabled,
    historicalMinimumEnabled:ctrl.historicalMinimumEnabled
   });
   N(resolved.canReadDynamic,'ACCESS_REVOKED');
   for(const f of resolved.dynamicMask)dynamicMaskSet.add(f);
   matchedRoles=resolved.matchedRoles;
   canReadHistoricalMinimum=resolved.canReadHistoricalMinimum;
   historicalMinimumMask=resolved.historicalMinimumMask;
   historicalMinimumOrigin=resolved.historicalMinimumOrigin;
   historicalRoleKey=resolved.historicalRoleKey;
   viceSubstituted=resolved.viceSubstituted;
   deadline=Math.min(deadline,resolved.expiresAt);
   sources.push({
    id:catDoc.versionId,
    revision:catDoc.revision,
    kind:'ROLE_CATALOG',
    approvalRef:catDoc.approvalRef,
    normativeRef:catDoc.normativeRef
   });
  }

  // Branch B: optional O(1) per-role policy pointer clamp/overlay (never scans all policies).
  if(ctrl.policyIdsByRole&&Object.keys(ctrl.policyIdsByRole).length>0){
   const activeRolePolicies=[];
   for(const f of actor.derived.currentFunctions||[]){
    const pid=ctrl.policyIdsByRole[f.roleKey];
    if(!pid)continue;
    const p=get('memberAuthzPolicies/'+pid);
    if(!p||!p.active||p.proofKind!=='ROLE'||p.targets?.ownPerson)continue;
    K.policy(p);
    if(!p.capabilities?.includes('PEOPLE_DIRECTORY_READ'))continue;
    if(!(C.ms(p.issuedAt)<=now&&now<C.ms(p.expiresAt)))continue;
    if(f.roleKey!==p.actorSelector.roleKey||f.group!==p.actorSelector.group||f.scopeKey!==p.actorSelector.actorScope)continue;
    const role=actor.actor.d['memberRoleCatalog/'+f.idCargo];
    if(!role||!actor.actor.M.functionEligible(actor.derived.state.state,role))continue;
    activeRolePolicies.push({p,f});
   }
   N(activeRolePolicies.length>0,'ACCESS_REVOKED');
   if(ctrl.catalogVersionId===null){
    // Policy-map-only mode: access comes strictly from matched per-role policy pointers.
    for(const {p,f} of activeRolePolicies){
     const mask=p.fieldMasks.PEOPLE_DIRECTORY_READ.filter(field=>!Cat.FORBIDDEN_DIRECTORY_FIELDS.includes(field)&&(!Cat.P7A_DIRECTORY_FIELDS.includes(field)||ctrl.p7aEnabled));
     if(['idPessoa','displayLabel'].every(req=>mask.includes(req))){
      for(const field of mask)dynamicMaskSet.add(field);
      matchedRoles.push({roleKey:f.roleKey,group:f.group,scopeKey:f.scopeKey,functionId:f.idVigencia,roleId:f.idCargo,origin:'ACTIVE_ROLE_FUNCTION'});
      const ivEnd=actor.actor.M.interval(f.startDate,f.endDateReal||f.endDatePlanned).z;
      if(ivEnd>now)fnEnds.push(ivEnd);
      deadline=Math.min(deadline,C.ms(p.expiresAt),ivEnd);
      sources.push({id:p.id,revision:p.revision,kind:'SECTORAL_POLICY',approvalRef:p.approvalRef,actorSelector:p.actorSelector});
     }
    }
   }else{
    // Both catalog and policy map present: intersect masks (never union/escalate!).
    const policyMaskSet=new Set(activeRolePolicies.flatMap(({p})=>p.fieldMasks.PEOPLE_DIRECTORY_READ));
    for(const field of [...dynamicMaskSet]){
     if(!policyMaskSet.has(field))dynamicMaskSet.delete(field);
    }
    for(const {p} of activeRolePolicies){
     deadline=Math.min(deadline,C.ms(p.expiresAt));
     sources.push({id:p.id,revision:p.revision,kind:'SECTORAL_POLICY',approvalRef:p.approvalRef,actorSelector:p.actorSelector});
    }
   }
  }

  const dynamicMask=[...dynamicMaskSet];
  N(dynamicMask.includes('idPessoa')&&dynamicMask.includes('displayLabel'),'ACCESS_REVOKED');
  const canReadP7aDynamic=ctrl.p7aEnabled&&dynamicMask.some(f=>Cat.P7A_DIRECTORY_FIELDS.includes(f));
  // Sectoral mode NEVER trusts static allowedPersons/allowedResources lists (eliminates DIV-23).
  const masks=(_id,dynamicEligible=false)=>dynamicEligible===true?dynamicMask:[];

  return {
   actor,
   sources,
   ids:[],
   masks,
   canReadDynamic:true,
   canReadP7aDynamic,
   dynamicMask,
   canReadHistoricalMinimum,
   historicalMinimumMask,
   historicalMinimumOrigin,
   historicalRoleKey,
   activeAuthorizingRoleKey:matchedRoles[0]?.roleKey||null,
   p7aAuthorizingRoleKey:canReadP7aDynamic?(matchedRoles[0]?.roleKey||null):null,
   viceSubstituted,
   matchedRoles,
   expiresAt:Math.min(deadline,...fnEnds),
   sourceMode:'SECTORAL',
   controlRevision:ctrl.revision,
   p7aEnabled:ctrl.p7aEnabled,
   historicalMinimumEnabled:ctrl.historicalMinimumEnabled
  };
 }

 // Independent expected-outcome matrix decoupled from the Firestore catalog document being evaluated.
 // Prevents a misconfigured or tampered catalog from self-validating improper gains/losses as "intended".
 const EXPECTED_DIRECTIVE_ROLES_9=Object.freeze([
  'PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO','DIRETOR_RECURSOS_HUMANOS',
  'DIRETOR_FINANCEIRO','TESOUREIRO','DIRETOR_COMUNICACAO','DIRETOR_EXTENSAO','DIRETOR_TEMPORARIO'
 ]);
 const EXPECTED_BASE_7=Object.freeze(['idPessoa','displayLabel','state','categories','functions','relations','history']);
 const EXPECTED_P7A_2=Object.freeze(['academicSummary','rga']);
 const EXPECTED_HIST_7=Object.freeze(['idPessoa','displayLabel','institutionalCode','state','categories','functions','periods']);
 const EXPECTED_HIST_ROLES=Object.freeze(['PRESIDENTE','DIRETOR_ADMINISTRATIVO']);

 function expectedOutcome(ctx){
  const route=ctx.route;
  const roleKeys=Array.isArray(ctx.actorRoleKeys)?ctx.actorRoleKeys:(ctx.actorRoleKey?[ctx.actorRoleKey]:[]);
  const actorActive=ctx.actorActive!==false;
  const p7aEnabled=ctx.p7aEnabled===true;
  const historicalMinimumEnabled=ctx.historicalMinimumEnabled===true;
  const viceSubstituted=ctx.viceSubstituted===true;
  const targetState=ctx.targetState;
  const targetBlocked=ctx.targetBlocked===true;
  const tempScopeValid=ctx.tempScopeValid!==false;
  const activeTarget=(targetState==='MEMBRO_EFETIVO'||targetState==='MEMBRO_INGRESSANTE')&&!targetBlocked;
  const historicalTarget=targetState==='EGRESSO'||targetState==='DESLIGADO';
  const eligibleRole=actorActive&&roleKeys.some(rk=>EXPECTED_DIRECTIVE_ROLES_9.includes(rk)&&(rk!=='DIRETOR_TEMPORARIO'||tempScopeValid));
  if(route==='/admin/pessoas/historico-minimo'){
   if(!historicalTarget)return {allowed:false,fields:[],validTarget:false};
   const histRole=actorActive&&roleKeys.some(rk=>EXPECTED_HIST_ROLES.includes(rk)||(rk==='VICE_PRESIDENTE'&&viceSubstituted));
   return {allowed:Boolean(historicalMinimumEnabled&&histRole),fields:historicalMinimumEnabled&&histRole?EXPECTED_HIST_7.slice():[],validTarget:true};
  }
  if(route==='/admin/pessoas/rga'){
   const ok=Boolean(eligibleRole&&activeTarget&&p7aEnabled);
   return {allowed:ok,fields:ok?['idPessoa','rga']:[],validTarget:activeTarget};
  }
  const ok=Boolean(eligibleRole&&activeTarget);
  const fields=ok?(p7aEnabled?[...EXPECTED_BASE_7,...EXPECTED_P7A_2]:EXPECTED_BASE_7.slice()):[];
  return {allowed:ok,fields,validTarget:activeTarget};
 }

 function classifyDivergence({route,targetState,targetBlocked,targetInStaticList,legacyAllowed,legacyFields,proposedAllowed,proposedFields,expected}){
  const legSet=new Set(legacyFields||[]),propSet=new Set(proposedFields||[]),expSet=new Set(expected.fields||[]);
  const addedFields=[...propSet].filter(f=>!legSet.has(f)).sort();
  const removedFields=[...legSet].filter(f=>!propSet.has(f)).sort();
  const unexpectedAddedFields=[...propSet].filter(f=>!expSet.has(f)).sort();
  const unexpectedRemovedFields=[...expSet].filter(f=>!propSet.has(f)).sort();
  const activeTarget=(targetState==='MEMBRO_EFETIVO'||targetState==='MEMBRO_INGRESSANTE')&&!targetBlocked;
  const isHistoricalRoute=route==='/admin/pessoas/historico-minimo';

  // Priority 1: compare proposed against the INDEPENDENT expected-outcome matrix first.
  if(proposedAllowed&&!expected.allowed){
   return {divergenceClass:'UNEXPECTED_GAIN',reason:'Ganho indevido em relação à matriz esperada independente.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
  }
  if(!proposedAllowed&&expected.allowed){
   return {divergenceClass:'UNEXPECTED_LOSS',reason:'Perda indevida em relação à matriz esperada independente.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
  }
  if(unexpectedAddedFields.length>0){
   return {divergenceClass:'UNEXPECTED_FIELD_GAIN',reason:'Campo excedente fora da máscara esperada independente.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
  }
  if(unexpectedRemovedFields.length>0){
   return {divergenceClass:'UNEXPECTED_FIELD_LOSS',reason:'Campo esperado ausente na máscara proposta.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
  }

  // Priority 2: proposed matches expected matrix; now explain differences vs LEGACY.
  if(isHistoricalRoute){
   if(!legacyAllowed&&proposedAllowed){
    return {divergenceClass:'INTENDED_DECISION_15',reason:'Decisão 15: histórico mínimo auditado habilitado exclusivamente para Administração/Presidência (ou substituição formal do Vice).',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
   }
   return {divergenceClass:legacyAllowed===proposedAllowed&&!addedFields.length&&!removedFields.length?'MATCH':'INTENDED_RESTRICTION',reason:'Decisão 15 consistente com a matriz esperada.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
  }
  if(!activeTarget&&legacyAllowed&&!proposedAllowed&&targetInStaticList){
   return {divergenceClass:'INTENDED_DECISION_15',reason:'Decisão 15 / DIV-23: remoção de acesso legado via lista estática allowedPersons para alvo não ativo.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
  }
  if(!legacyAllowed&&proposedAllowed){
   return {divergenceClass:'INTENDED_ROLE_COVERAGE',reason:'Cobertura explícita do cargo conforme matriz esperada independente.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
  }
  if(legacyAllowed&&!proposedAllowed){
   return {divergenceClass:'INTENDED_RESTRICTION',reason:'Restrição prevista pela matriz esperada independente.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
  }
  if(addedFields.length||removedFields.length){
   return {divergenceClass:'INTENDED_MASK_CHANGE',reason:'Ajuste de máscara aderente à matriz esperada independente.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
  }
  return {divergenceClass:'MATCH',reason:'Acesso e campos equivalentes entre modelo legado, controle setorial e matriz esperada.',addedFields,removedFields,unexpectedAddedFields,unexpectedRemovedFields};
 }

 function isNormalDenialCode(code){
  return ['ACCESS_REVOKED','M13_AUTHZ_DENIED','PILOT_DISABLED','SCOPE_INVALID','RESOURCE_NOT_FOUND'].includes(code);
 }

 // Strict sanitizer: strips personal IDs, target IDs, field values, attachments, and free-text justifications.
 function sanitizeComparison(entry){
  if(!entry||typeof entry!=='object')return null;
  return {
   route:typeof entry.route==='string'?entry.route:null,
   actorRoleKey:typeof entry.actorRoleKey==='string'?entry.actorRoleKey:null,
   targetCategory:typeof entry.targetCategory==='string'?entry.targetCategory:(typeof entry.targetState==='string'?entry.targetState:'UNSPECIFIED'),
   targetOrigin:typeof entry.targetOrigin==='string'?entry.targetOrigin:null,
   targetCount:Number.isInteger(entry.targetCount)&&entry.targetCount>=0?entry.targetCount:1,
   outcomeKind:entry.outcomeKind||'COMPARED',
   legacyAllowed:typeof entry.legacyAllowed==='boolean'?entry.legacyAllowed:null,
   proposedAllowed:typeof entry.proposedAllowed==='boolean'?entry.proposedAllowed:null,
   addedFields:Array.isArray(entry.addedFields)?entry.addedFields.slice():[],
   removedFields:Array.isArray(entry.removedFields)?entry.removedFields.slice():[],
   divergenceClass:entry.divergenceClass||'MATCH',
   errorCode:typeof entry.errorCode==='string'?entry.errorCode:null,
   coverageLimit:typeof entry.coverageLimit==='string'?entry.coverageLimit:null,
   realAccessUnaffected:true
  };
 }

 function summarizeComparisons(entries){
  const map=new Map();
  for(const raw of entries||[]){
   const s=sanitizeComparison(raw);
   if(!s)continue;
   const key=JSON.stringify([s.route,s.actorRoleKey,s.targetCategory,s.outcomeKind,s.divergenceClass]);
   const prev=map.get(key)||{route:s.route,actorRoleKey:s.actorRoleKey,targetCategory:s.targetCategory,outcomeKind:s.outcomeKind,divergenceClass:s.divergenceClass,operations:0,targetItems:0};
   prev.operations+=1;
   prev.targetItems+=s.targetCount;
   map.set(key,prev);
  }
  return [...map.values()].sort((a,b)=>String(a.route).localeCompare(String(b.route))||String(a.actorRoleKey).localeCompare(String(b.actorRoleKey))||String(a.divergenceClass).localeCompare(String(b.divergenceClass)));
 }

 // Evaluate proposed decision against legacy + independent expected-outcome matrix.
 // Supports optional precomputed `proposedResult` (used by compareBatch to avoid extra Firestore reads).
 function compareAccess(get,config,identity,now,legacyAccess,rawCtrl,opts={}){
  const route=opts.route;
  N(typeof route==='string'&&route.length>0,'COMMAND_PAYLOAD_INVALID');
  const actorOnly=opts.actorOnly===true;
  const targetState=actorOnly?null:opts.targetState;
  const targetBlocked=opts.targetBlocked===true;
  const targetInStaticList=opts.targetInStaticList===true;
  const legacyOk=Boolean(legacyAccess&&!legacyAccess.error);
  const legacyRole=legacyAccess?.sources?.[0]?.actorSelector?.roleKey||legacyAccess?.matchedRoles?.[0]?.roleKey||null;
  const isHistoricalRoute=route==='/admin/pessoas/historico-minimo';
  const isRgaRoute=route==='/admin/pessoas/rga';
  const targetOrigin=opts.targetOrigin||(targetInStaticList?'STATIC_ONLY':'DYNAMIC');

  if(!actorOnly&&typeof targetState!=='string'){
   return sanitizeComparison({
    route,actorRoleKey:legacyRole,targetCategory:'NOT_EVALUATED',targetOrigin,targetCount:0,
    outcomeKind:'NOT_EVALUATED_SAFE_LIMIT',legacyAllowed:legacyOk,proposedAllowed:null,
    divergenceClass:'NOT_EVALUATED_SAFE_LIMIT',coverageLimit:opts.coverageLimit||'MISSING_TARGET_STATE',realAccessUnaffected:true
   });
  }
  if(isHistoricalRoute&&!actorOnly&&targetState!=='EGRESSO'&&targetState!=='DESLIGADO'){
   return {
    status:'NOT_EVALUATED_SAFE_LIMIT',outcomeKind:'NOT_EVALUATED_SAFE_LIMIT',
    route,actorRoleKey:legacyRole,targetState,targetCategory:targetState,targetOrigin,targetInStaticList,
    legacyAllowed:false,proposedAllowed:null,addedFields:[],removedFields:[],
    divergenceClass:'NOT_EVALUATED_SAFE_LIMIT',coverageLimit:'HISTORICAL_ROUTE_EGRESSO_DESLIGADO_ONLY',
    realAccessUnaffected:true,reason:'Rota de histórico mínimo aplica-se exclusivamente a EGRESSO e DESLIGADO.'
   };
  }

  const activeTarget=Boolean(!actorOnly&&(targetState==='MEMBRO_EFETIVO'||targetState==='MEMBRO_INGRESSANTE')&&!targetBlocked);
  let legacyAllowed=false,legacyFields=[];
  if(legacyOk&&!actorOnly){
   if(isHistoricalRoute){
    legacyAllowed=false;legacyFields=[];
   }else if(isRgaRoute){
    legacyAllowed=Boolean(activeTarget&&legacyAccess.canReadP7aDynamic&&legacyAccess.dynamicMask?.includes('rga'));
    legacyFields=legacyAllowed?['idPessoa','rga']:[];
   }else if(Array.isArray(opts.legacyFields)){
    legacyFields=opts.legacyFields.slice();
    legacyAllowed=legacyFields.includes('idPessoa')&&legacyFields.includes('displayLabel');
   }else{
    legacyFields=activeTarget?(legacyAccess.dynamicMask||[]):((targetInStaticList&&typeof legacyAccess.masks==='function')?legacyAccess.masks(opts.targetId||'__PROBE__',false):[]);
    legacyAllowed=legacyFields.includes('idPessoa')&&legacyFields.includes('displayLabel');
   }
  }

  let proposed=opts.proposedResult||null;
  if(!proposed){
   let prefetchedCatalog;
   try{
    const ctrl=validateControl(rawCtrl,config,now);
    if(ctrl.catalogVersionId!==null){
     prefetchedCatalog=get(Cat.CATALOG_COLLECTION+'/'+ctrl.catalogVersionId);
     N(prefetchedCatalog,'ACCESS_REVOKED');
     Cat.validateCatalog(prefetchedCatalog,now,config);
    }
   }catch(_ctrlErr){
    return {
     status:'EVALUATION_ERROR',outcomeKind:'CONFIG_OR_EXECUTION_ERROR',errorCode:'CONTROL_OR_CATALOG_INVALID',
     route,actorRoleKey:legacyRole,targetState,targetCategory:actorOnly?'ACTOR_ONLY':targetState,targetOrigin:actorOnly?'NONE':targetOrigin,targetInStaticList,
     targetCount:actorOnly?0:(Number.isInteger(opts.targetCount)?opts.targetCount:1),
     legacyAllowed:actorOnly?false:legacyAllowed,proposedAllowed:null,proposedDecision:'EVALUATION_ERROR',
     addedFields:[],removedFields:[],divergenceClass:'EVALUATION_ERROR',
     coverageLimit:actorOnly?(opts.coverageLimit||'TARGET_COHORT_NOT_READ_ON_LEGACY_DENIAL'):null,
     realAccessUnaffected:true,foundation:'SHADOW_COMPARE_ISOLATED',
     reason:'Controle ou catálogo inválido/ausente ao avaliar peopleDirectoryControl/current; acesso real preservado no modelo legado.'
    };
   }
   try{
    const actor=legacyAccess?.actor||f4MemberAuthz_().identify(get,identity.uid,now);
    proposed=evaluateProposedAccess(get,config,actor,rawCtrl,now,{identityExpiresAt:identity.expiresAt,...(prefetchedCatalog!==undefined?{prefetchedCatalog}:{})});
   }catch(e){
    const code=e?.code||'ACCESS_REVOKED';
    const isDenial=isNormalDenialCode(code);
    if(isDenial){
     // Normal authorization denial on proposed side (e.g., non-director, ended role, or revoked clamp).
     // When LEGACY authorized the actor on this target, keep actorActive=true so an unexpected clamp revocation surfaces as UNEXPECTED_LOSS.
     const expDenied=actorOnly?{allowed:false,fields:[]}:expectedOutcome({
      route,actorRoleKey:legacyRole,actorRoleKeys:legacyRole?[legacyRole]:[],actorActive:Boolean(legacyOk&&legacyAllowed),
      targetState,targetBlocked,p7aEnabled:rawCtrl?.p7aEnabled===true,historicalMinimumEnabled:rawCtrl?.historicalMinimumEnabled===true
     });
     const div=actorOnly
      ?{divergenceClass:'NOT_EVALUATED_SAFE_LIMIT',reason:'Recusa normal sem alvo seguro para leitura.',addedFields:[],removedFields:[],unexpectedAddedFields:[],unexpectedRemovedFields:[]}
      :classifyDivergence({route,targetState,targetBlocked,targetInStaticList,legacyAllowed,legacyFields,proposedAllowed:false,proposedFields:[],expected:expDenied});
     return {
      status:'NORMAL_DENIAL',outcomeKind:'NORMAL_DENIAL',errorCode:code,
      route,actorRoleKey:legacyRole,targetState,targetCategory:actorOnly?'ACTOR_ONLY':targetState,targetOrigin:actorOnly?'NONE':targetOrigin,targetInStaticList,
      targetCount:actorOnly?0:(Number.isInteger(opts.targetCount)?opts.targetCount:1),
      legacyAllowed:actorOnly?false:legacyAllowed,proposedAllowed:false,proposedDecision:'DENIED',
      addedFields:div.addedFields,removedFields:div.removedFields,
      unexpectedAddedFields:div.unexpectedAddedFields,unexpectedRemovedFields:div.unexpectedRemovedFields,
      divergenceClass:div.divergenceClass,coverageLimit:actorOnly?(opts.coverageLimit||'TARGET_COHORT_NOT_READ_ON_LEGACY_DENIAL'):null,
      realAccessUnaffected:true,foundation:'SHADOW_COMPARE_ISOLATED',reason:div.reason
     };
    }
    return {
     status:'EVALUATION_ERROR',outcomeKind:'CONFIG_OR_EXECUTION_ERROR',errorCode:code,
     route,actorRoleKey:legacyRole,targetState,targetCategory:actorOnly?'ACTOR_ONLY':targetState,targetOrigin:actorOnly?'NONE':targetOrigin,targetInStaticList,
     targetCount:actorOnly?0:(Number.isInteger(opts.targetCount)?opts.targetCount:1),
     legacyAllowed:actorOnly?false:legacyAllowed,proposedAllowed:null,proposedDecision:'EVALUATION_ERROR',
     addedFields:[],removedFields:[],divergenceClass:'EVALUATION_ERROR',
     realAccessUnaffected:true,foundation:'SHADOW_COMPARE_ISOLATED',
     reason:'Falha de configuração/execução ao avaliar peopleDirectoryControl/current; acesso real preservado no modelo legado.'
    };
   }
  }

  // Handle actor-only mode (legacy denied; zero restricted target reads performed).
  if(actorOnly){
   return {
    status:'NOT_EVALUATED_SAFE_LIMIT',outcomeKind:'NOT_EVALUATED_SAFE_LIMIT',
    route,actorRoleKey:proposed.matchedRoles?.[0]?.roleKey||legacyRole,
    targetState:null,targetCategory:'ACTOR_ONLY',targetOrigin:'NONE',targetInStaticList:false,targetCount:0,
    legacyAllowed:false,proposedAllowed:null,addedFields:[],removedFields:[],
    divergenceClass:'NOT_EVALUATED_SAFE_LIMIT',
    coverageLimit:opts.coverageLimit||'TARGET_COHORT_NOT_READ_ON_LEGACY_DENIAL',
    realAccessUnaffected:true,foundation:proposed.sources.map(s=>s.kind+':'+s.id).join(','),
    reason:'Recusa legada preservada; alvo restrito não foi lido para comparação em sombra.'
   };
  }

  const proposedRoleKeys=(proposed.matchedRoles||[]).map(r=>r.roleKey);
  const proposedRole=isHistoricalRoute?(proposed.historicalRoleKey||proposedRoleKeys[0]||legacyRole):(isRgaRoute?(proposed.p7aAuthorizingRoleKey||proposedRoleKeys[0]||legacyRole):(proposed.activeAuthorizingRoleKey||proposedRoleKeys[0]||legacyRole));
  let proposedAllowed=false,proposedFields=[];
  if(isHistoricalRoute){
   proposedAllowed=Boolean(proposed.canReadHistoricalMinimum);
   proposedFields=proposedAllowed?proposed.historicalMinimumMask.slice():[];
  }else if(isRgaRoute){
   proposedAllowed=Boolean(activeTarget&&proposed.canReadP7aDynamic&&proposed.dynamicMask.includes('rga'));
   proposedFields=proposedAllowed?['idPessoa','rga']:[];
  }else{
   proposedFields=activeTarget?proposed.dynamicMask.slice():[];
   proposedAllowed=activeTarget&&proposedFields.includes('idPessoa')&&proposedFields.includes('displayLabel');
  }

  // Optional test override hook for proving UNEXPECTED_GAIN / UNEXPECTED_FIELD_GAIN / UNEXPECTED_LOSS detection.
  if(opts.proposedOverride){
   if(typeof opts.proposedOverride.allowed==='boolean')proposedAllowed=opts.proposedOverride.allowed;
   if(Array.isArray(opts.proposedOverride.fields))proposedFields=opts.proposedOverride.fields.slice();
  }

  const actorRoleKeysForExp=proposedRoleKeys.length?proposedRoleKeys:(legacyRole?[legacyRole]:[]);
  const exp=expectedOutcome({
   route,actorRoleKey:proposedRole,actorRoleKeys:actorRoleKeysForExp,actorActive:true,
   targetState,targetBlocked,
   p7aEnabled:rawCtrl?.p7aEnabled===true,
   historicalMinimumEnabled:rawCtrl?.historicalMinimumEnabled===true,
   viceSubstituted:proposed.viceSubstituted===true,
   tempScopeValid:opts.tempScopeValid!==false
  });
  const div=classifyDivergence({
   route,targetState,targetBlocked,targetInStaticList,
   legacyAllowed,legacyFields,proposedAllowed,proposedFields,expected:exp
  });

  return {
   status:'COMPARED',outcomeKind:'COMPARED',
   route,actorRoleKey:proposedRole,targetState,targetCategory:targetState,targetOrigin,targetInStaticList,
   targetCount:Number.isInteger(opts.targetCount)?opts.targetCount:1,
   legacyAllowed,proposedAllowed,
   addedFields:div.addedFields,removedFields:div.removedFields,
   unexpectedAddedFields:div.unexpectedAddedFields,unexpectedRemovedFields:div.unexpectedRemovedFields,
   divergenceClass:div.divergenceClass,
   foundation:proposed.sources.map(s=>s.kind+':'+s.id).join(','),
   reason:div.reason,
   expiresAt:proposed.expiresAt,
   realAccessUnaffected:true,
   dependencies:{
    controlPath:CONTROL_PATH,controlRevision:proposed.controlRevision,
    catalogVersionId:rawCtrl?.catalogVersionId||null,route,
    p7aEnabled:proposed.p7aEnabled,historicalMinimumEnabled:proposed.historicalMinimumEnabled
   }
  };
 }

 // Batch shadow comparison for mixed list results: evaluates proposed access ONCE (1 catalog read total,
 // 0 extra reads per person) and compares inclusion/exclusion & masks per category bucket.
 function compareBatch(get,config,identity,now,legacyAccess,rawCtrl,route,buckets){
  let proposed=null,evalErr=null,ctrlInvalid=false,prefetchedCatalog;
  try{
   const ctrl=validateControl(rawCtrl,config,now);
   if(ctrl.catalogVersionId!==null){
    prefetchedCatalog=get(Cat.CATALOG_COLLECTION+'/'+ctrl.catalogVersionId);
    N(prefetchedCatalog,'ACCESS_REVOKED');
    Cat.validateCatalog(prefetchedCatalog,now,config);
   }
  }catch(_ctrlErr){
   ctrlInvalid=true;
  }
  if(!ctrlInvalid){
   try{
    const actor=legacyAccess?.actor||f4MemberAuthz_().identify(get,identity.uid,now);
    proposed=evaluateProposedAccess(get,config,actor,rawCtrl,now,{identityExpiresAt:identity.expiresAt,...(prefetchedCatalog!==undefined?{prefetchedCatalog}:{})});
   }catch(e){
    evalErr=e;
   }
  }
  const results=[];
  for(const b of buckets||[]){
   if(ctrlInvalid){
    results.push(sanitizeComparison({
     route,actorRoleKey:legacyAccess?.sources?.[0]?.actorSelector?.roleKey||null,
     targetCategory:b.targetState,targetOrigin:b.origin,targetCount:b.count,
     outcomeKind:'CONFIG_OR_EXECUTION_ERROR',
     legacyAllowed:true,proposedAllowed:null,
     divergenceClass:'EVALUATION_ERROR',errorCode:'CONTROL_OR_CATALOG_INVALID',realAccessUnaffected:true
    }));
   }else if(evalErr){
    const code=evalErr?.code||'ACCESS_REVOKED';
    const isDenial=isNormalDenialCode(code);
    results.push(sanitizeComparison({
     route,actorRoleKey:legacyAccess?.sources?.[0]?.actorSelector?.roleKey||null,
     targetCategory:b.targetState,targetOrigin:b.origin,targetCount:b.count,
     outcomeKind:isDenial?'NORMAL_DENIAL':'CONFIG_OR_EXECUTION_ERROR',
     legacyAllowed:true,proposedAllowed:isDenial?false:null,
     divergenceClass:isDenial?'UNEXPECTED_LOSS':'EVALUATION_ERROR',errorCode:code,realAccessUnaffected:true
    }));
   }else{
    const r=compareAccess(get,config,identity,now,legacyAccess,rawCtrl,{
     route,targetState:b.targetState,targetBlocked:b.targetBlocked===true,
     targetInStaticList:b.origin==='STATIC_ONLY',targetOrigin:b.origin,
     targetCount:b.count,legacyFields:b.legacyFields,proposedResult:proposed
    });
    results.push(sanitizeComparison(r));
   }
  }
  return {results,summary:summarizeComparisons(results)};
 }

 // Read-only auditor for memberOperationalConfig/portal.policyIds (cap <= 16).
 // Never removes, renews, or migrates any policy automatically.
 function auditPortalPoliciesInventory(get,now){
  const portal=get('memberOperationalConfig/portal');
  const ids=Array.isArray(portal?.policyIds)?portal.policyIds:[];
  const cap=16;
  const entries=[];
  const activeDirMasksByRole={};
  for(const id of ids){
   const p=get('memberAuthzPolicies/'+id);
   if(!p)continue;
   const caps=Array.isArray(p.capabilities)?p.capabilities:[];
   if(p.active&&caps.includes('PEOPLE_DIRECTORY_READ')&&p.proofKind==='ROLE'&&C.ms(p.expiresAt)>now){
    const rk=p.actorSelector?.roleKey;
    const len=(p.fieldMasks?.PEOPLE_DIRECTORY_READ||[]).length;
    if(rk&&(!activeDirMasksByRole[rk]||len>activeDirMasksByRole[rk].len)){
     activeDirMasksByRole[rk]={id,len};
    }
   }
  }
  const counts={EXPIRED:0,LEGACY_OVERLAP:0,CADASTRAL_PRE_P7B:0,DIRECTORY_DIRECTIVE:0,SELF_PERMANENT:0,OTHER:0};
  for(const id of ids){
   const p=get('memberAuthzPolicies/'+id);
   if(!p){
    counts.OTHER++;
    entries.push({id,classification:'OTHER',reason:'Documento não encontrado',expiresAt:null,substitute:null,dependencies:[]});
    continue;
   }
   const expMs=C.ms(p.expiresAt);
   const caps=Array.isArray(p.capabilities)?p.capabilities:[];
   const roleKey=p.proofKind==='SELF'?'SELF':(p.actorSelector?.roleKey||null);
   let classification='OTHER',substitute=null,dependencies=[],reason='';
   if(expMs<=now){
    classification='EXPIRED';
    reason='Expirada em '+new Date(expMs).toISOString()+'; confirmar uso residual/substituta antes de remover.';
    substitute=caps.includes('MEMBERS_INGRESS_EXECUTE')?'Fluxo canônico de ingresso / nova política vigente':caps.includes('MEMBERS_SELF_UPDATE')?'Avaliar renovação SELF explícita':'Confirmar substituta';
    dependencies=['memberOperationalConfig/portal'];
   }else if(p.proofKind==='SELF'&&caps.includes('MEMBERS_SELF_READ')){
    classification='SELF_PERMANENT';
    reason='Acesso próprio permanente — preservar.';
    dependencies=['memberAuthorityControl/MEMBERS'];
   }else if(caps.includes('PEOPLE_CADASTRAL_READ')){
    classification='CADASTRAL_PRE_P7B';
    reason='Política cadastral pré-P7-B — avaliar transição para peopleCadastralControl/current sem ampliar escopo.';
    substitute='peopleCadastralControl/current';
    dependencies=['memberOperationalConfig/portal','peopleCadastralControl/current'];
   }else if(caps.includes('PEOPLE_DIRECTORY_READ')){
    const best=roleKey&&activeDirMasksByRole[roleKey];
    const myLen=(p.fieldMasks?.PEOPLE_DIRECTORY_READ||[]).length;
    if(best&&best.id!==id&&best.len>myLen){
     classification='LEGACY_OVERLAP';
     substitute=best.id;
     reason='Sobreposição legada coberta por '+best.id+' ('+best.len+' campos vs '+myLen+').';
     dependencies=['memberOperationalConfig/portal','peopleDirectoryControl/current'];
    }else{
     classification='DIRECTORY_DIRECTIVE';
     substitute='peopleDirectoryControl/current';
     reason='Política diretiva ativa de Diretório — candidata a migração controlada para peopleDirectoryControl/current.';
     dependencies=['memberOperationalConfig/portal','peopleDirectoryControl/current'];
    }
   }else{
    classification='OTHER';
    reason='Outra política operacional em portal.policyIds.';
    dependencies=['memberOperationalConfig/portal'];
   }
   counts[classification]++;
   entries.push({
    id,
    roleKey,
    proofKind:p.proofKind,
    capabilities:caps,
    fieldCount:caps.reduce((s,c)=>s+((p.fieldMasks?.[c]||[]).length),0),
    expiresAt:new Date(expMs).toISOString(),
    classification,
    substitute,
    dependencies,
    reason
   });
  }
  return {
   schemaVersion:'portal-policy-inventory-audit-v1',
   slotCount:ids.length,
   slotCap:cap,
   remainingSlots:Math.max(0,cap-ids.length),
   mutated:false,
   counts,
   entries
  };
 }

 return {
  CONTROL_PATH,
  SCHEMA_VERSION,
  VALID_MODES,
  validateControl,
  evaluateProposedAccess,
  expectedOutcome,
  compareAccess,
  compareBatch,
  sanitizeComparison,
  summarizeComparisons,
  auditPortalPoliciesInventory
 };
}
