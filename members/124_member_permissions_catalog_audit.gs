// CAMP-08 (Onda 2C.1-C): Executable PERM-01..PERM-22 operation matrix,
// legacy overbroad permission audit, nominal actorUids migration simulator
// (PERM-06 / PERM-18), and separate DEV cadastral alignment package builder
// (Decision 14 — exact 18 fields, mask-only comparison, zero personal values).
// Read-only planning & audit helpers: performs ZERO remote writes or grants.
function f4PermissionsCatalogAudit_(){
 const C=f4Core_();
 const DECISAO_14_FIELDS_18=Object.freeze([
  'displayName','givenNames','familyNames','preferredName','nickname','socialName',
  'contactEmail','phone','phoneConfirmationStatus','course','entrySemester',
  'accountBindingStatus','profileCompleteness','cpfMasked','birthDate','naturalness',
  'sex','individualAuthorizations'
 ]);
 const DECISAO_14_FORBIDDEN=Object.freeze(['cpfReveal','rga','academicReference']);
 const MAX_PORTAL_POLICY_IDS=16;

 const PERM_OPERATION_MATRIX=Object.freeze([
  {id:'PERM-01',dRefs:['D-03','D-05'],area:'COMUNICACAO',capability:'PUBLIC_CONTENT_DRAFT_EDIT',operations:['editorial.public.manage:PAGE_SAVE_DRAFT','editorial.public.manage:TIMELINE_SAVE_DRAFT','editorial.public.manage:PAGE_APPROVE_DRAFT'],authorizer:'DIRETOR_COMUNICACAO',executor:'ASSESSOR_COMUNICACAO|DIRETOR_COMUNICACAO',requiresSeparation:true,separationNote:'Separado de PAGE_PUBLISH/UNPUBLISH/TIMELINE_PUBLISH/REORDER; edição após aprovação limpa draftApproval.',status:'IMPLEMENTED_LOCAL'},
  {id:'PERM-02',dRefs:['D-03'],area:'ADMINISTRACAO',capability:'INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED',operations:['institutional.governance.draft.save:EDIT_MINUTE_DRAFT'],authorizer:'DIRETOR_ADMINISTRATIVO',executor:'ASSESSOR_ADMINISTRATIVO',requiresSeparation:true,separationNote:'Restrito ao recordId comum (access=BOARD); nega restritas, manifestações, assinatura e arquivamento.',status:'IMPLEMENTED_LOCAL_EMU_VERIFIED'},
  {id:'PERM-03',dRefs:['D-03'],area:'EXTENSAO',capability:'ACTIVITY_EXTENSAO_LOGISTICS',operations:['ACT.ACTIVITY_SAVE(agenda)','ACT.CALENDAR_RESERVE'],authorizer:'DIRETOR_EXTENSAO',executor:'ASSESSOR_EXTENSAO',requiresSeparation:true,separationNote:'Não concede chamada, correção, reabertura, exceção ou retificação (PERM-17).',status:'CONTRACT_AND_TESTS_ONLY'},
  {id:'PERM-04',dRefs:['D-12'],area:'TRANSVERSAL',capability:'GRANT_ISSUE(presidentialIntervention)',operations:['members.permissions.manage:GRANT_ISSUE'],authorizer:'DIRETOR_AREA|PRESIDENTE(justificado)',executor:'DIRECTOR|PRESIDENTE',requiresSeparation:false,separationNote:'Intervenção presidencial exige justificativa, fundamento, área, destinatário, escopo e prazo.',status:'IMPLEMENTED_LOCAL'},
  {id:'PERM-05',dRefs:['D-13'],area:'TRANSVERSAL',capability:'ADVISOR_DELEGATION',operations:['members.permissions.manage:GRANT_ISSUE'],authorizer:'DIRETOR_AREA',executor:'ASSESSOR(MEMBRO_EFETIVO|MEMBRO_INGRESSANTE)',requiresSeparation:false,separationNote:'Não transfere voto, elegibilidade diretiva ou poderes reservados.',status:'IMPLEMENTED_LOCAL_EMU_VERIFIED'},
  {id:'PERM-06',dRefs:['D-14','D-16'],area:'TRANSVERSAL',capability:'MIGRATION_V14',operations:['actorUids_audit','simulateNominalMigration'],authorizer:'DIRETORIA',executor:'ADMINISTRACAO',requiresSeparation:true,separationNote:'Preserva controles técnicos e SELF; compara por operação sem somar antigas e novas.',status:'SIMULATED_READY'},
  {id:'PERM-07',dRefs:['D-02','D-03'],area:'RECURSOS_HUMANOS',capability:'MEMBERS_RH_PREREGISTRATION_PREP|MEMBERS_RH_SELECTION_SUPPORT|ACTIVITY_ATTENDANCE_ORDINARY_CALL',operations:['members.ingress.execute:PRE_REGISTER','ACT.ATTENDANCE_RECORD'],authorizer:'DIRETOR_RECURSOS_HUMANOS',executor:'ASSESSOR_RECURSOS_HUMANOS',requiresSeparation:true,separationNote:'Veda ficha privada, RGA, CPF, comprovantes, penalidades, desligamento, matrícula e efetivação.',status:'CONTRACT_AND_TESTS_ONLY'},
  {id:'PERM-08',dRefs:['D-01','D-03'],area:'FINANCAS',capability:'FINANCE_OPERATIONAL_PREP',operations:['finance.contract_only'],authorizer:'DIRETOR_FINANCEIRO|TESOUREIRO',executor:'ASSESSOR_FINANCEIRO',requiresSeparation:true,separationNote:'Contrato e vetos testados (sem módulo bancário/financeiro no Core nesta campanha).',status:'CONTRACT_AND_TESTS_ONLY'},
  {id:'PERM-09',dRefs:['D-11'],area:'PRESIDENCIA',capability:'PRESIDENCY_ADVISORY_SUPPORT',operations:['presidency.advisory.support'],authorizer:'PRESIDENTE(delega)|VICE_PRESIDENTE(distribui)',executor:'ASSESSOR_PRESIDENCIA',requiresSeparation:true,separationNote:'Zero representação formal, voto, nomeação, destituição ou aprovação de atos presidenciais.',status:'CONTRACT_AND_TESTS_ONLY'},
  {id:'PERM-10',dRefs:['D-11'],area:'EVENTOS|TEMPORARIA',capability:'DIRETOR_TEMPORARIO(actRef)',operations:['members.permissions.manage:GRANT_ISSUE'],authorizer:'ATO_CRIACAO_DIRETORIA_TEMPORARIA',executor:'DIRETOR_TEMPORARIO',requiresSeparation:true,separationNote:'Exige advisorsAllowed=true e delegableCapabilities no ato; cessa ao término.',status:'IMPLEMENTED_LOCAL'},
  {id:'PERM-11',dRefs:['D-02','D-15'],area:'TRANSVERSAL',capability:'AUTHORIZATION_ORIGINS',operations:['members.permissions.manage:read(SELF|PERSON)'],authorizer:'CANONICAL_CORE',executor:'ALL_AUTHENTICATED',requiresSeparation:false,separationNote:'Separa SELF, função automática, concessão adicional, delegação e reservada.',status:'IMPLEMENTED_LOCAL_EMU_VERIFIED'},
  {id:'PERM-12',dRefs:['D-10','D-12'],area:'TRANSVERSAL',capability:'AUTHORITY_SEPARATION',operations:['members.permissions.manage:*'],authorizer:'PRESIDENTE|VICE(substituicao)|DIRETOR|ADMIN',executor:'SAME_NOT_SELF',requiresSeparation:true,separationNote:'Proíbe autoconcessão/autoaprovação inclusive sob acúmulo; Vice requer substituição formal.',status:'IMPLEMENTED_LOCAL'},
  {id:'PERM-13',dRefs:['D-15'],area:'TRANSVERSAL',capability:'CATALOG_VERSIONING',operations:['members.permissions.manage:CATALOG_PROPOSE|CATALOG_ENACT|CATALOG_ROLLBACK'],authorizer:'DIRETORIA_COLEGIADA',executor:'PRESIDENTE|DIRETOR_ADMINISTRATIVO',requiresSeparation:true,separationNote:'Proposta não vigora sozinha; reversão gera nova versão sem reativar delegações vencidas.',status:'IMPLEMENTED_LOCAL'},
  {id:'PERM-14',dRefs:['D-03','D-14'],area:'TRANSVERSAL',capability:'GRANT_LIFETIME_AND_SINGLE_USE',operations:['members.permissions.manage:GRANT_ISSUE'],authorizer:'OUTORGANTE',executor:'GRANTEE',requiresSeparation:false,separationNote:'8 modos verificáveis; menor prazo vence; uso único atômico com replay idempotente.',status:'IMPLEMENTED_LOCAL_EMU_VERIFIED'},
  {id:'PERM-15',dRefs:['D-12'],area:'TRANSVERSAL',capability:'SUBDELEGATION_BOUND',operations:['members.permissions.manage:GRANT_ISSUE(sourceGrantId)'],authorizer:'PRESIDENTE(origem)|DIRETOR(subdelega)',executor:'ASSESSOR',requiresSeparation:true,separationNote:'Assessores nunca repassam; máx. 1 nível; sem ciclos; perda/suspensão da origem derruba derivados.',status:'IMPLEMENTED_LOCAL'},
  {id:'PERM-16',dRefs:['D-14'],area:'TRANSVERSAL',capability:'GRANT_SUSPEND_RESTORE_REVOKE',operations:['members.permissions.manage:GRANT_SUSPEND|GRANT_RESTORE|GRANT_REVOKE'],authorizer:'OUTORGANTE|DIRETOR_AREA|PRESIDENTE',executor:'COMPETENT_AUTHORITY',requiresSeparation:false,separationNote:'Sem destituição automática; restabelecimento revalida tudo; recusa revogada/expirada.',status:'IMPLEMENTED_LOCAL_EMU_VERIFIED'},
  {id:'PERM-17',dRefs:['D-06','D-07'],area:'RECURSOS_HUMANOS',capability:'ACTIVITY_ATTENDANCE_ORDINARY_CALL',operations:['ACT.ATTENDANCE_RECORD','ACT.ATTENDANCE_CORRECT','ACT.ATTENDANCE_REOPEN','ACT.ATTENDANCE_EXTRAORDINARY_AUTHORIZE'],authorizer:'DIRETOR_RECURSOS_HUMANOS',executor:'RH|RESPONSAVEL|ASSESSOR_RH(ordinaria)',requiresSeparation:true,separationNote:'Separa chamada, correção, reabertura, autorização extraordinária e execução; sem ativar minuta NC 01/2025.',status:'CONTRACT_AND_TESTS_ONLY'},
  {id:'PERM-18',dRefs:['D-16'],area:'ADMINISTRACAO',capability:'MEMBERS_BINDING_MANAGE',operations:['members.binding.associate','memberBindingVerify','memberBindingConfirm'],authorizer:'DIRETOR_ADMINISTRATIVO(institucional)|V13_NOMINAL',executor:'OTHER_EXECUTOR_ON_SELF',requiresSeparation:true,separationNote:'Não delegável; própria conta exige outro executor + participação registrada da Presidência.',status:'IMPLEMENTED_LOCAL'},
  {id:'PERM-19',dRefs:['D-09'],area:'RECURSOS_HUMANOS',capability:'INGRESS_SEPARATION',operations:['members.ingress.execute:PRE_REGISTER','PREREG_DRAFT_CREATE','PREREG_DRAFT_UPDATE','PREREG_DRAFT_REVIEW(CONFIRM_FOR_ADMISSION|RETURN_FOR_REVISION|REJECT)','PREREG_DRAFT_LINK','members.ingress.execute:MANAGE_INVITATION','members.onboarding.complete','ENROLLMENT_ACTIVATED_PRESIDENCY(informative_only)'],authorizer:'RH(direto_ou_conferencia)',executor:'RH|ASSESSOR_RH(preparo)|SISTEMA(convite_ativa_avisa)',requiresSeparation:true,separationNote:'Retificado em 28/12/2026: ingresso ordinário independe de aprovação, despacho, ciência ou login da Presidência; aviso informativo único (dados mínimos) somente após vínculo ativo.',status:'IMPLEMENTED_LOCAL_EMU_VERIFIED'},
  {id:'PERM-20',dRefs:['D-08'],area:'ADMINISTRACAO',capability:'THEME_REGULARIZE_ADMIN',operations:['ACT.THEME_REGULARIZE_ADMIN'],authorizer:'AUTORIZADOR_EXTRAORDINARIO',executor:'DIRETOR_ADMINISTRATIVO',requiresSeparation:true,separationNote:'Não amplia para frequência, eixos ou outros atos.',status:'EXISTING_COMMAND_PRESERVED'},
  {id:'PERM-21',dRefs:['D-11'],area:'TRANSVERSAL',capability:'ADVISORY_TRANSITION_15D',operations:['planBoardChangeTransitionCanonical','recordSuccessorInvestiture','ADVISORY_TRANSITION_CONFIRM|DECLINE|EXPIRE'],authorizer:'SUCESSOR|PRESIDENTE(justificado)',executor:'CANONICAL_TRANSITION',requiresSeparation:false,separationNote:'15 dias corridos (America/Cuiaba); saída elimina delegações; confirmação preserva só vínculo; sem reiniciar prazo.',status:'IMPLEMENTED_LOCAL'},
  {id:'PERM-22',dRefs:['D-03','D-14'],area:'TRANSVERSAL',capability:'SELF_PERMISSIONS_AND_REQUESTS',operations:['permissionsRead(SELF)','permissionsRequest(2C.3)'],authorizer:'RESPONSAVEL_AREA',executor:'AUTHENTICATED_MEMBER',requiresSeparation:true,separationNote:'Exibe acessos próprios, origem, prazo e pedidos em Configurações → Minhas permissões (onda 2C.3).',status:'CORE_READ_READY_UI_2C3'}
 ]);

 // Detect legacy automatic/policy grants that may exceed PERM-01..PERM-22 boundaries.
 function auditLegacyOverbroadAccess(snapshot={}){
  const findings=[];
  const policies=Array.isArray(snapshot.policies)?snapshot.policies:[];
  for(const p of policies){
   if(!p||p.active!==true)continue;
   const roleKey=p.actorSelector?.roleKey||'';
   const group=p.actorSelector?.group||'';
   const caps=Array.isArray(p.capabilities)?p.capabilities:[];
   if(group==='ASSESSORIA'&&caps.includes('PUBLIC_CONTENT_MANAGE')){
    findings.push({
     severity:'HIGH',
     code:'LEGACY_ADVISOR_PUBLIC_PUBLISH',
     sourceId:p.id,
     roleKey,
     permId:'PERM-01',
     recommendation:'Habilitar blockAdvisorDirectPublish=true e migrar para PUBLIC_CONTENT_DRAFT_EDIT (v14).'
    });
   }
   if(caps.includes('MEMBERS_BINDING_MANAGE')){
    findings.push({
     severity:'MEDIUM',
     code:'NOMINAL_BINDING_GRANT_ACTIVE',
     sourceId:p.id,
     roleKey:roleKey||'EXPLICIT_V13',
     permId:'PERM-18',
     recommendation:'Preservar até migração validada para institutionalAdminRoleEnabled=true com co-assinatura presidencial.'
    });
   }
  }
  const controls=snapshot.controls||{};
  const actorUidsInventory=[];
  for(const [name,ctrl] of Object.entries(controls)){
   if(!ctrl||!Array.isArray(ctrl.actorUids))continue;
   const isTechnicalOnly=name==='projectionRecoveryControl'||name==='coreDevAdmins';
   actorUidsInventory.push({
    control:name,
    count:ctrl.actorUids.length,
    purpose:isTechnicalOnly?'TECHNICAL_ENVIRONMENT_ADMISSION':'BUSINESS_AND_PILOT_ADMISSION',
    preserveUntilMigrated:true
   });
  }
  findings.push({
   severity:'INFO',
   code:'VICE_PRESIDENTE_ACT_AUDIT',
   sourceId:'activities/v2/126_act_shared_auth.gs',
   roleKey:'VICE_PRESIDENTE',
   permId:'PERM-12',
   recommendation:'Confirmar uso de f4PresidentialAuthority_.resolve em atos presidenciais de atividades; não ativar OP-085 sem deliberação.'
  });
  return {schemaVersion:'legacy-permission-audit-v1',findings,actorUidsInventory};
 }

 // PERM-06: Compare BEFORE vs AFTER without summing old + new grants.
 // Preserves SELF policy and portal.policyIds <= 16 invariant.
 function simulateNominalMigration(snapshot={}){
  const policyIds=Array.isArray(snapshot.portalPolicyIds)?snapshot.portalPolicyIds:[];
  const policies=snapshot.policiesById||{};
  const now=Number.isSafeInteger(snapshot.now)?snapshot.now:Date.now();
  const keptSelf=[];
  const expired=[];
  const overlapping=[];
  const migratedToCatalog=[];
  const preservedNominal=[];
  const seenRoleCap=new Map();

  for(const pid of policyIds){
   const p=policies[pid];
   if(!p){expired.push({id:pid,reason:'MISSING'});continue;}
   if(p.proofKind==='SELF'){keptSelf.push(pid);continue;}
   const expMs=p.expiresAt?.toMillis?p.expiresAt.toMillis():p.expiresAt;
   if(!p.active||(Number.isSafeInteger(expMs)&&expMs<=now)){
    expired.push({id:pid,reason:!p.active?'INACTIVE':'EXPIRED'});
    continue;
   }
   if((p.capabilities||[]).includes('MEMBERS_BINDING_MANAGE')){
    preservedNominal.push({id:pid,reason:'PRESERVE_UNTIL_PERM18_VALIDATED'});
    continue;
   }
   const key=(p.actorSelector?.roleKey||'')+'|'+(p.capabilities||[]).slice().sort().join(',');
   const prev=seenRoleCap.get(key);
   if(prev){
    const prevFields=(policies[prev]?.fieldMasks?.PEOPLE_DIRECTORY_READ||[]).length;
    const curFields=(p.fieldMasks?.PEOPLE_DIRECTORY_READ||[]).length;
    if(curFields>prevFields){
     overlapping.push({id:prev,supersededBy:pid});
     migratedToCatalog.splice(migratedToCatalog.indexOf(prev),1,pid);
     seenRoleCap.set(key,pid);
    }else{
     overlapping.push({id:pid,supersededBy:prev});
    }
   }else{
    seenRoleCap.set(key,pid);
    migratedToCatalog.push(pid);
   }
  }
  const afterPolicyIds=[...new Set([...keptSelf,...preservedNominal.map(x=>x.id)])];
  return {
   schemaVersion:'nominal-migration-simulation-v1',
   beforeCount:policyIds.length,
   afterCount:afterPolicyIds.length,
   withinCap16:afterPolicyIds.length<=MAX_PORTAL_POLICY_IDS,
   selfPreserved:keptSelf.length>0||!policyIds.some(id=>policies[id]?.proofKind==='SELF'),
   keptSelf,
   expired,
   overlapping,
   migratedToCatalog,
   preservedNominal,
   afterPolicyIds,
   summedOldAndNew:false,
   rollbackPlan:{
    restorePortalPolicyIds:policyIds.slice(),
    requiresReenablingExpired:false,
    preservesSelf:true
   }
  };
 }

 // Decision 14 (26/12/2026) — Separate DEV cadastral alignment package.
 // Mask-only comparison: NEVER reads, accepts, or outputs personal values.
 function buildDevCadastralAlignmentPackage(snapshot={}){
  const entries=Array.isArray(snapshot.cadastralPolicies)?snapshot.cadastralPolicies:[];
  const diffs=entries.map(p=>{
   const currentMask=Array.isArray(p.fieldMasks?.PEOPLE_CADASTRAL_READ)?p.fieldMasks.PEOPLE_CADASTRAL_READ:[];
   const targetMask=DECISAO_14_FIELDS_18.slice();
   const removed=currentMask.filter(f=>!targetMask.includes(f));
   const added=targetMask.filter(f=>!currentMask.includes(f));
   return {
    policyId:p.id,
    roleKey:p.actorSelector?.roleKey||null,
    beforeCount:currentMask.length,
    afterCount:targetMask.length,
    removed,
    added,
    removesForbidden3:DECISAO_14_FORBIDDEN.filter(f=>currentMask.includes(f)),
    cpfMaskedOnly:true,
    valuesInspected:false
   };
  });
  return {
   schemaVersion:'dev-cadastral-alignment-package-v1',
   decisionRef:'DECISAO_DEV_14_20261226',
   targetEnvironment:'DEV_ONLY_NOT_APPLIED',
   prodP7bReapplied:false,
   exactTargetFields:DECISAO_14_FIELDS_18.slice(),
   excludedFields:DECISAO_14_FORBIDDEN.slice(),
   rgaSeparateRoute:'/admin/pessoas/rga',
   preconditions:[
    'Confirmar peopleCadastralControl/current com enforceDecisao14: true e cpfRevealEnabled: false.',
    'Confirmar ausência de leitura de valores pessoais na aplicação.',
    'Manter rota /admin/pessoas/rga separada sob P7-A.'
   ],
   diffs,
   rollbackPlan:{
    description:'Restaurar backup de máscaras de PEOPLE_CADASTRAL_READ e versão anterior de peopleCadastralControl/current.',
    restorePolicies:entries.map(p=>({id:p.id,mask:(p.fieldMasks?.PEOPLE_CADASTRAL_READ||[]).slice()}))
   }
  };
 }

 return {
  DECISAO_14_FIELDS_18,
  DECISAO_14_FORBIDDEN,
  MAX_PORTAL_POLICY_IDS,
  PERM_OPERATION_MATRIX,
  auditLegacyOverbroadAccess,
  simulateNominalMigration,
  buildDevCadastralAlignmentPackage
 };
}
