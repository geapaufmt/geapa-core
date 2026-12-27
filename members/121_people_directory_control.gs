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
  N(ctrl.appCheck&&ctrl.appCheck.mode==='REQUIRED'&&Array.isArray(ctrl.appCheck.appIds)&&ctrl.appCheck.appIds.length>0&&ctrl.appCheck.appIds.every(C.id),'ACCESS_REVOKED');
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

  // Branch A: versioned catalog (Layer 2 bounded by Layer 1 code invariants) — 1 Firestore read.
  if(ctrl.catalogVersionId!==null){
   const catPath=Cat.CATALOG_COLLECTION+'/'+ctrl.catalogVersionId;
   const catDoc=get(catPath);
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
   if(ctrl.catalogVersionId===null){
    // Policy-map-only mode: access comes strictly from matched per-role policy pointers.
    N(activeRolePolicies.length>0,'ACCESS_REVOKED');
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
   }else if(activeRolePolicies.length>0){
    // Both catalog and policy map present: intersect masks (never union/escalate!).
    const policyMaskSet=new Set(activeRolePolicies.flatMap(({p})=>p.fieldMasks.PEOPLE_DIRECTORY_READ));
    for(const field of [...dynamicMaskSet]){
     if(!policyMaskSet.has(field))dynamicMaskSet.delete(field);
    }
    for(const {p} of activeRolePolicies){
     deadline=Math.min(deadline,C.ms(p.expiresAt));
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
   viceSubstituted,
   matchedRoles,
   expiresAt:Math.min(deadline,...fnEnds),
   sourceMode:'SECTORAL',
   controlRevision:ctrl.revision,
   p7aEnabled:ctrl.p7aEnabled,
   historicalMinimumEnabled:ctrl.historicalMinimumEnabled
  };
 }

 // Compare legacy and proposed decisions strictly independently (no permission union, no private values logged).
 function compareAccess(get,config,identity,now,legacyAccess,rawCtrl,opts={}){
  const route=opts.route||'/admin/pessoas';
  const targetState=opts.targetState||'MEMBRO_EFETIVO';
  const targetInStaticList=opts.targetInStaticList===true;
  const legacyOk=Boolean(legacyAccess&&!legacyAccess.error);
  const legacyRole=legacyAccess?.sources?.[0]?.actorSelector?.roleKey||legacyAccess?.matchedRoles?.[0]?.roleKey||null;
  const activeTarget=targetState==='MEMBRO_EFETIVO'||targetState==='MEMBRO_INGRESSANTE';
  const isHistoricalRoute=route==='/admin/pessoas/historico-minimo';
  const isRgaRoute=route==='/admin/pessoas/rga';

  let legacyAllowed=false,legacyFields=[];
  if(legacyOk){
   if(isHistoricalRoute){
    legacyAllowed=false;
    legacyFields=[];
   }else if(isRgaRoute){
    legacyAllowed=Boolean(activeTarget&&legacyAccess.canReadP7aDynamic&&legacyAccess.dynamicMask?.includes('rga'));
    legacyFields=legacyAllowed?['idPessoa','rga']:[];
   }else{
    legacyFields=activeTarget?(legacyAccess.dynamicMask||[]):((targetInStaticList&&typeof legacyAccess.masks==='function')?legacyAccess.masks(opts.targetId||'__PROBE__',false):[]);
    legacyAllowed=legacyFields.includes('idPessoa')&&legacyFields.includes('displayLabel');
   }
  }

  let proposed=null;
  try{
   const actor=legacyAccess?.actor||f4MemberAuthz_().identify(get,identity.uid,now);
   proposed=evaluateProposedAccess(get,config,actor,rawCtrl,now,{identityExpiresAt:identity.expiresAt});
  }catch(e){
   return {
    status:'EVALUATION_ERROR',
    errorCode:e?.code||'ACCESS_REVOKED',
    route,
    actorRoleKey:legacyRole,
    targetState,
    targetInStaticList,
    legacyAllowed,
    proposedAllowed:null,
    proposedDecision:'EVALUATION_ERROR',
    addedFields:[],
    removedFields:[],
    divergenceClass:'EVALUATION_ERROR',
    realAccessUnaffected:true,
    foundation:'SHADOW_COMPARE_ISOLATED',
    reason:'Falha ao avaliar peopleDirectoryControl/current; acesso real preservado no modelo legado.'
   };
  }

  const proposedRole=proposed.matchedRoles?.[0]?.roleKey||legacyRole;
  let proposedAllowed=false,proposedFields=[];
  if(isHistoricalRoute){
   proposedAllowed=Boolean(!activeTarget&&proposed.canReadHistoricalMinimum);
   proposedFields=proposedAllowed?proposed.historicalMinimumMask.slice():[];
  }else if(isRgaRoute){
   proposedAllowed=Boolean(activeTarget&&proposed.canReadP7aDynamic&&proposed.dynamicMask.includes('rga'));
   proposedFields=proposedAllowed?['idPessoa','rga']:[];
  }else{
   proposedFields=activeTarget?proposed.dynamicMask.slice():[];
   proposedAllowed=activeTarget&&proposedFields.includes('idPessoa')&&proposedFields.includes('displayLabel');
  }

  const legSet=new Set(legacyFields),propSet=new Set(proposedFields);
  const addedFields=[...propSet].filter(f=>!legSet.has(f)).sort();
  const removedFields=[...legSet].filter(f=>!propSet.has(f)).sort();

  let divergenceClass='MATCH',reason='Acesso e campos equivalentes entre modelo legado e controle setorial.';
  if(!activeTarget&&isHistoricalRoute){
   if(!legacyAllowed&&proposedAllowed){
    divergenceClass='INTENDED_DECISION_15';
    reason='Decisão 15: histórico mínimo auditado habilitado exclusivamente para Administração/Presidência (ou substituição formal do Vice).';
   }else if(legacyAllowed!==proposedAllowed||addedFields.length||removedFields.length){
    divergenceClass='REGRESSION';
    reason='Divergência inesperada na rota de histórico mínimo.';
   }
  }else if(!activeTarget&&!isHistoricalRoute){
   if(legacyAllowed&&!proposedAllowed&&targetInStaticList){
    divergenceClass='INTENDED_DECISION_15';
    reason='Decisão 15 / DIV-23: remoção de acesso legado via lista estática allowedPersons para egressos/desligados na listagem comum.';
   }else if(legacyAllowed!==proposedAllowed){
    divergenceClass='REGRESSION';
    reason='Divergência inesperada para alvo não ativo em rota comum.';
   }
  }else if(legacyAllowed!==proposedAllowed){
   if(!legacyAllowed&&proposedAllowed){
    divergenceClass='INTENDED_ROLE_COVERAGE';
    reason='Cobertura explícita do cargo no catálogo versionado (evita ausência de slot em portal.policyIds).';
   }else{
    divergenceClass='REGRESSION';
    reason='Perda de acesso ativo entre modelo legado e modelo proposto.';
   }
  }else if(addedFields.length||removedFields.length){
   divergenceClass='REGRESSION';
   reason='Diferença de máscara de campos em alvo ativo.';
  }

  return {
   status:'COMPARED',
   route,
   actorRoleKey:proposedRole,
   targetState,
   targetInStaticList,
   legacyAllowed,
   proposedAllowed,
   addedFields,
   removedFields,
   divergenceClass,
   foundation:proposed.sources.map(s=>s.kind+':'+s.id).join(','),
   reason,
   expiresAt:proposed.expiresAt,
   realAccessUnaffected:true,
   dependencies:{
    controlPath:CONTROL_PATH,
    controlRevision:proposed.controlRevision,
    catalogVersionId:rawCtrl?.catalogVersionId||null,
    route,
    p7aEnabled:proposed.p7aEnabled,
    historicalMinimumEnabled:proposed.historicalMinimumEnabled
   }
  };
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
  compareAccess,
  auditPortalPoliciesInventory
 };
}
