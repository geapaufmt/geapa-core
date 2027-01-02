// CAMP-10: Canonical Central de Comunicações V2 (Core domain).
// Zero synthetic grants, zero *.invalid restriction, strict institutional-identity-v1
// consumption, strict privacy filtering via members/117_member_privacy_self.gs,
// collaborative advisor drafts via CAMP-08 v14 grants, and resumable batched delivery.
function f4Communications_(){
 const C=f4Core_(),F=f4Firestore_(),N=C.need,V1=f4MemberNotifications_(),Priv=f4MemberPrivacySelf_();
 const CONTROL='communicationsControl/current';
 const SCHEMA_CONTROL='communications-control-v2';
 const SCHEMA_RULE='communication-rule-v2';
 const SCHEMA_ANNOUNCEMENT='communication-announcement-v2';
 const SCHEMA_BATCH='communication-batch-v2';
 const SCHEMA_RECEIPT='communication-receipt-v2';
 const RESOURCE_PATH='communications/center';

 const CAP_MANAGE='COMMUNICATIONS_ANNOUNCE_MANAGE';
 const CAP_TECH='COMMUNICATIONS_TECH_READ';
 const CAP_INST='COMMUNICATIONS_INSTITUTIONAL_READ';
 const CAP_DRAFT_DELEGATED='COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED';

 const TEMPLATES=Object.freeze(['GEAPA_CLASSICO','GEAPA_COMEMORATIVO','GEAPA_OPERACIONAL']);
 const CATEGORIES=Object.freeze(['ACADEMIC_EVENTS','OPPORTUNITIES_AND_PARTNERSHIPS','INSTITUTIONAL_NEWS','ALUMNI_AND_RECOGNITION']);
 const CATEGORY_LABELS=Object.freeze({
  ACADEMIC_EVENTS:'Eventos acadêmicos, simpósios e palestras',
  OPPORTUNITIES_AND_PARTNERSHIPS:'Oportunidades, estágios e parcerias',
  INSTITUTIONAL_NEWS:'Boletins e comunicados institucionais gerais',
  ALUMNI_AND_RECOGNITION:'Relacionamento e notícias para egressos'
 });
 const AUDIENCE_SELECTORS=Object.freeze(['ALL_ACTIVE_MEMBERS','INCOMING_ONLY','ACTIVE_BOARD']);
 const AUDIENCE_LABELS=Object.freeze({
  ALL_ACTIVE_MEMBERS:'Todos os membros ativos',
  INCOMING_ONLY:'Somente ingressantes',
  ACTIVE_BOARD:'Diretoria em exercício'
 });
 const CHANNEL_REF_DEFS=Object.freeze([
  {ref:'contato.email_oficial',label:'E-mail institucional oficial',purpose:'PRINCIPAL_CONTACT',visibility:'PUBLIC'},
  {ref:'rede.instagram',label:'Instagram institucional',purpose:'PUBLIC_SOCIAL',visibility:'PUBLIC'},
  {ref:'site.publico',label:'Site institucional público',purpose:'PUBLIC_SITE',visibility:'PUBLIC'},
  {ref:'canal.whatsapp_avisos',label:'Grupo de Avisos (WhatsApp)',purpose:'WHATSAPP_GENERAL_GROUP',visibility:'MEMBERS'},
  {ref:'canal.whatsapp_membros',label:'Grupo de Membros (WhatsApp)',purpose:'WHATSAPP_MEMBERS_GROUP',visibility:'MEMBERS'}
 ].map(x=>Object.freeze(x)));
 const ALLOWED_CHANNEL_REFS=new Set(CHANNEL_REF_DEFS.map(x=>x.ref));
 const SEMANTIC_TOKENS=Object.freeze([
  {key:'identidade.nome_oficial',label:'Nome oficial do grupo',group:'Identidade',visibility:'PUBLIC'},
  {key:'identidade.sigla',label:'Sigla oficial do grupo',group:'Identidade',visibility:'PUBLIC'},
  {key:'identidade.lema',label:'Lema institucional',group:'Identidade',visibility:'PUBLIC'},
  {key:'contato.email_oficial',label:'E-mail institucional oficial',group:'Contatos',visibility:'PUBLIC'},
  {key:'academico.universidade',label:'Universidade',group:'Referências acadêmicas',visibility:'PUBLIC'},
  {key:'academico.universidade_sigla',label:'Sigla da universidade',group:'Referências acadêmicas',visibility:'PUBLIC'},
  {key:'academico.instituto',label:'Instituto ou unidade',group:'Referências acadêmicas',visibility:'PUBLIC'},
  {key:'academico.instituto_sigla',label:'Sigla do instituto',group:'Referências acadêmicas',visibility:'PUBLIC'},
  {key:'academico.curso',label:'Curso vinculado',group:'Referências acadêmicas',visibility:'PUBLIC'},
  {key:'destinatario.nome',label:'Nome do destinatário',group:'Destinatário',visibility:'MEMBERS'}
 ].map(x=>Object.freeze(x)));
 const TOKEN_SET=new Set(SEMANTIC_TOKENS.map(t=>t.key));

 // Truthful classification of all 36 keys in members/109_member_notifications.gs.
 const CATALOG_META=Object.freeze({
  ENROLLMENT_REGISTERED:{domain:'Ingresso',label:'Pré-cadastro (legado)',classification:'LEGACY_INACTIVE',nature:'ESSENCIAL',trigger:'Desativado em main (sem fila de aprovação presidencial)',recipientDesc:'N/A — não reativar',confidential:false},
  ENROLLMENT_INVITATION:{domain:'Ingresso',label:'Convite de ingresso',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Envio/reenvio de convite (members.ingress.execute)',recipientDesc:'Convidado',confidential:false},
  ENROLLMENT_ACCEPTED:{domain:'Ingresso',label:'Convite aceito',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Aceite pelo convidado (members.onboarding.complete)',recipientDesc:'Candidato',confidential:false},
  ENROLLMENT_DECLINED:{domain:'Ingresso',label:'Convite recusado',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Recusa pelo convidado (members.onboarding.complete)',recipientDesc:'Candidato',confidential:false},
  ENROLLMENT_COMPLETED:{domain:'Ingresso',label:'Boas-vindas ao ingresso confirmado',classification:'GOVERNABLE_EDITABLE',nature:'ESSENCIAL',trigger:'Conclusão do ingresso (members.onboarding.complete)',recipientDesc:'Novo membro integrado',confidential:false},
  ENROLLMENT_ACTIVATED_PRESIDENCY:{domain:'Ingresso',label:'Aviso de novo membro à Presidência',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Pós-ativação do vínculo (members.onboarding.complete)',recipientDesc:'Titular vigente da Presidência',confidential:false,postActivationOnly:true},
  VOLUNTARY_RECEIVED:{domain:'Vínculo',label:'Recebimento de solicitação voluntária',classification:'GOVERNABLE_PROTECTED',nature:'ESSENCIAL',trigger:'Protocolo de solicitação voluntária (members.voluntary.submit)',recipientDesc:'Titular solicitante',confidential:false},
  VOLUNTARY_DECIDED:{domain:'Vínculo',label:'Decisão em solicitação voluntária',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'OPERACIONAL',trigger:'Deliberação administrativa (members.voluntary.review)',recipientDesc:'Titular solicitante',confidential:false},
  VOLUNTARY_EXIT:{domain:'Vínculo',label:'Desligamento voluntário registrado',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Registro de desligamento (members.membership.voluntaryExit)',recipientDesc:'Titular',confidential:false},
  VOLUNTARY_SUSPENSION:{domain:'Vínculo',label:'Suspensão voluntária registrada',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Deliberação de suspensão (members.voluntary.review)',recipientDesc:'Titular',confidential:false},
  VOLUNTARY_RETURN:{domain:'Vínculo',label:'Retorno de suspensão registrado',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'OPERACIONAL',trigger:'Retorno de suspensão (members.voluntary.review)',recipientDesc:'Titular',confidential:false},
  PROFILE_CORRECTION_COMPLEMENT_REQUESTED:{domain:'Perfil',label:'Complemento solicitado em correção cadastral',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'OPERACIONAL',trigger:'Solicitação de complemento (members.profile.correct)',recipientDesc:'Titular',confidential:false},
  PROFILE_CORRECTION_APPLIED:{domain:'Perfil',label:'Correção cadastral deferida',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'OPERACIONAL',trigger:'Aplicação de correção (members.profile.correct)',recipientDesc:'Titular',confidential:false},
  PROFILE_CORRECTION_REJECTED:{domain:'Perfil',label:'Correção cadastral indeferida',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'OPERACIONAL',trigger:'Indeferimento de correção (members.profile.correct)',recipientDesc:'Titular',confidential:false},
  NORM_CONFERENCE_SUBMITTED:{domain:'Normas',label:'Norma submetida à conferência',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Fluxo normativo (215_institutional_norm_management)',recipientDesc:'Diretores competentes',confidential:false},
  NORM_CONFERENCE_CONTESTED:{domain:'Normas',label:'Contestação em atualização normativa',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Fluxo normativo (215_institutional_norm_management)',recipientDesc:'Diretores competentes',confidential:false},
  NORM_CONFERENCE_RESOLVED:{domain:'Normas',label:'Contestação resolvida — nova conferência',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Fluxo normativo (215_institutional_norm_management)',recipientDesc:'Diretores competentes',confidential:false},
  NORM_PUBLISHED_DIRECTOR:{domain:'Normas',label:'Atualização normativa publicada (Diretoria)',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Publicação normativa automática',recipientDesc:'Diretores competentes',confidential:false},
  NORM_PUBLISHED_MEMBER:{domain:'Normas',label:'Atualização normativa publicada (Membros)',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Publicação normativa automática (ciência separada)',recipientDesc:'Membros ativos',confidential:false},
  ACTIVITY_RECTIFICATION_PROPOSED:{domain:'Atividades',label:'Proposta de retificação Nível 3',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'OPERACIONAL',trigger:'Retificação de atividade (191_act_rectification_auth)',recipientDesc:'Presidência',confidential:false},
  ACTIVITY_RECTIFICATION_APPROVED:{domain:'Atividades',label:'Retificação Nível 3 aprovada',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'OPERACIONAL',trigger:'Retificação de atividade (191_act_rectification_auth)',recipientDesc:'Proponente',confidential:false},
  ACTIVITY_RECTIFICATION_REJECTED:{domain:'Atividades',label:'Retificação Nível 3 indeferida',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'OPERACIONAL',trigger:'Retificação de atividade (191_act_rectification_auth)',recipientDesc:'Proponente',confidential:false},
  ACTIVITY_RECTIFICATION_REVOKED:{domain:'Atividades',label:'Retificação Nível 3 revogada',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'OPERACIONAL',trigger:'Retificação de atividade (191_act_rectification_auth)',recipientDesc:'Envolvidos',confidential:false},
  MINUTE_SIGNATURE_PENDING:{domain:'Atas',label:'Assinatura de ata pendente',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Conferência de atas (206_institutional_governance)',recipientDesc:'Diretores presentes',confidential:false},
  MINUTE_ACK_PENDING:{domain:'Atas',label:'Ciência de ata pendente',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Conferência de atas (206_institutional_governance)',recipientDesc:'Diretores ausentes',confidential:false},
  MINUTE_ACK_DEADLINE_STARTED:{domain:'Atas',label:'Prazo para ciência de ata iniciado',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Conferência de atas (206_institutional_governance)',recipientDesc:'Diretores ausentes',confidential:false},
  MINUTE_ACK_DEADLINE_APPROACHING:{domain:'Atas',label:'Prazo de ciência próximo do vencimento',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Automação de atas (217_minute_automation)',recipientDesc:'Diretores ausentes',confidential:false},
  MINUTE_NEW_VERSION_PENDING:{domain:'Atas',label:'Nova versão de ata aguardando conferência',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Conferência de atas (206_institutional_governance)',recipientDesc:'Integrantes da reunião',confidential:false},
  MINUTE_CORRECTION_REQUESTED:{domain:'Atas',label:'Correção solicitada em ata',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Conferência de atas (206_institutional_governance)',recipientDesc:'Diretoria Administrativa',confidential:false},
  MINUTE_MANIFESTATIONS_COMPLETE:{domain:'Atas',label:'Manifestações da ata concluídas',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Conferência de atas (206_institutional_governance)',recipientDesc:'Diretoria Administrativa',confidential:false},
  MINUTE_AUTO_ARCHIVED:{domain:'Atas',label:'Ata arquivada automaticamente',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Automação de atas (217_minute_automation)',recipientDesc:'Integrantes da reunião',confidential:false},
  MINUTE_AUTO_ARCHIVE_FAILED:{domain:'Atas',label:'Falha no arquivamento automático de ata',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Automação de atas (217_minute_automation)',recipientDesc:'Diretoria Administrativa',confidential:false},
  BOARD_VOLUNTARY_EXIT_NOTICE:{domain:'Procedimentos',label:'Renúncia voluntária comunicada',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Procedimentos de diretoria (206_institutional_governance)',recipientDesc:'Presidência',confidential:false},
  BOARD_CONFIDENTIAL_NOTICE:{domain:'Procedimentos',label:'Comunicação institucional restrita',classification:'ACTIVE_IN_DOMAIN_READONLY',nature:'ESSENCIAL',trigger:'Procedimento restrito (somente metadados protegidos)',recipientDesc:'Titular alvo (sigiloso)',confidential:true},
  SYNTHETIC_TEST:{domain:'Ensaio',label:'Notificação de ensaio sintético',classification:'TEST_ONLY',nature:'OPERACIONAL',trigger:'Somente testes locais/DEV (99_member_operational_reader)',recipientDesc:'Titular sintético',confidential:false},
  SYSTEM_ANNOUNCEMENT:{domain:'Comunicados',label:'Comunicado institucional manual/agendado',classification:'MANUAL_DELIVERY',nature:'FACULTATIVA',trigger:'Envio manual pela Central de Comunicações V2',recipientDesc:'Públicos elegíveis conforme preferências',confidential:false}
 });

 const DEFAULT_WELCOME=Object.freeze({
  greeting:'Olá, {{destinatario.nome}}! Seja bem-vindo(a) a {{identidade.nome_oficial}} ({{identidade.sigla}}).',
  complementaryGuidance:'Explore sua área no Portal para consultar calendário de atividades, documentos normativos e os canais oficiais destinados à sua categoria.',
  template:'GEAPA_COMEMORATIVO'
 });

 const rulePath=id=>'communicationRules/'+id;
 const messagePath=id=>'communicationAnnouncements/'+id;
 const batchPath=(aid,idx)=>'communicationBatches/'+aid+'_'+idx;
 const receiptPath=(opId,pid,ch)=>'communicationReceipts/'+C.hash({opId,pid,ch}).slice(0,32);
 const versionPath=(path,n)=>path+'/versions/'+n;
 const row=(path,data)=>({path,data,kind:'set'});
 const unique=arr=>Array.isArray(arr)&&new Set(arr).size===arr.length;
 const RESTRICTED_URL_RE=/(?:chat\.whatsapp\.com|wa\.me\/|api\.whatsapp\.com|whatsapp\.com\/channel|joinchat|invite\?)/i;
 const EMAIL_RE=/^[^\s@]+@[^\s@]+\.[^\s@]+$/;

 function safeString(v,max,allowEmpty=false){
  return typeof v==='string'&&(allowEmpty||v.trim().length>0)&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);
 }
 function extractTokens(text){
  const keys=[],stripped=String(text||'').replace(/\{\{([a-z]+(?:\.[a-z0-9_]+)+)\}\}/g,(_,k)=>{keys.push(k);return '';});
  N(!/\{\{|\}\}/.test(stripped),'COMMAND_PAYLOAD_INVALID');
  for(const k of keys)N(TOKEN_SET.has(k),'COMMAND_PAYLOAD_INVALID');
  return keys;
 }
 function assertSafeTextAndTokens(text){
  extractTokens(text);
  N(!RESTRICTED_URL_RE.test(String(text||'')),'COMMAND_PAYLOAD_INVALID');
 }

 function validateControl(ctrl,now,requireLive=true){
  const env=f4ExecutionEnvironment_(),exec=f4CommandExecutorId_();
  N(ctrl&&ctrl.schemaVersion===SCHEMA_CONTROL&&ctrl.projectId===env.project&&ctrl.environment===env.environment&&ctrl.mode==='DRY_RUN','PILOT_DISABLED');
  N(ctrl.executor===exec||exec==='CANONICAL_READ_ONLY','ACCESS_REVOKED');
  N(C.rev(ctrl.revision)&&ctrl.revision>0&&C.rev(ctrl.epoch)&&ctrl.epoch>0,'SCHEMA_INVALID');
  N(Array.isArray(ctrl.policyIds)&&ctrl.policyIds.length>0&&ctrl.policyIds.length<=16&&unique(ctrl.policyIds)&&ctrl.policyIds.every(C.id),'ACCESS_REVOKED');
  if(ctrl.governedEvents!==undefined){
   N(Array.isArray(ctrl.governedEvents)&&unique(ctrl.governedEvents)&&ctrl.governedEvents.every(e=>['ENROLLMENT_COMPLETED','VOLUNTARY_RECEIVED'].includes(e)),'SCHEMA_INVALID');
  }
  if(ctrl.resumedAt!==undefined&&ctrl.resumedAt!==null){
   N(Number.isSafeInteger(ctrl.resumedAt)&&ctrl.resumedAt>0,'SCHEMA_INVALID');
  }
  if(requireLive){
   N(ctrl.enabled===true&&Number.isSafeInteger(ctrl.startsAt)&&Number.isSafeInteger(ctrl.expiresAt)&&ctrl.startsAt<=now&&now<ctrl.expiresAt,'PILOT_DISABLED');
  }
  return ctrl;
 }
 function readControl(get,now,requireLive=true){
  return validateControl(get(CONTROL),now,requireLive);
 }

 function resolveDelegatedGrantsForActor(get,actor,now,targetResource=null){
  const pid=actor.binding?.idPessoa;if(!pid)return [];
  const idx=get('memberExplicitGrantIndexes/'+pid);
  if(!idx||!Array.isArray(idx.grantIds)||!idx.grantIds.length)return [];
  const G=f4MemberGrantDelegationInterface_();
  const matches=[];
  for(const gid of idx.grantIds){
   const g=get('memberExplicitGrants/'+gid);
   if(!g||g.schemaVersion!==G.SCHEMA_V14)continue;
   if(!Array.isArray(g.capabilities)||!g.capabilities.includes(CAP_DRAFT_DELEGATED))continue;
   if(g.granteeUid!==actor.binding.uid||g.granteePersonId!==pid||g.granteeBindingVersion!==actor.binding.bindingVersion||g.granteeSubjectEpoch!==actor.subject.authzEpoch)continue;
   const allowedRes=(g.targets?.allowedResources||[]).filter(r=>/^communicationAnnouncements\/[a-f0-9]{32}$/.test(r));
   const resToCheck=targetResource?[targetResource]:allowedRes;
   for(const res of resToCheck){
    try{
     const ev=G.evaluateEffectiveDelegation(get,g,now,{capability:CAP_DRAFT_DELEGATED,resource:res,action:'EDIT_DRAFT',requireServerIdentity:true});
     if(ev.authorized===true)matches.push({grant:g,eval:ev,resource:res,announcementId:res.split('/')[1]});
    }catch(_e){}
   }
  }
  return matches;
 }

 function authorizeActor(get,identity,now,opts={}){
  N(identity&&C.id(identity.uid)&&Number.isSafeInteger(identity.expiresAt)&&now<identity.expiresAt,'ACCESS_REVOKED');
  const ctrl=readControl(get,now,opts.requireLive!==false);
  const policies=ctrl.policyIds;
  const roles=[];let validUntil=Math.min(identity.expiresAt,ctrl.expiresAt||identity.expiresAt,now+60000);
  let identifiedActor=null;
  const tryCap=cap=>{
   try{
    const res=f4InstitutionalPolicies_(get,identity,now,policies,cap,RESOURCE_PATH);
    if(!identifiedActor&&res.actor)identifiedActor=res.actor;
    validUntil=Math.min(validUntil,res.validUntil);
    return res;
   }catch(e){
    if(['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED'].includes(e.code))return null;
    throw e;
   }
  };
  const manageAuth=tryCap(CAP_MANAGE);
  const techAuth=tryCap(CAP_TECH);
  const instAuth=tryCap(CAP_INST);
  if(manageAuth)roles.push('COMUNICACAO_DIRETOR');
  if(techAuth)roles.push('ADMIN_TECH');
  if(instAuth)roles.push('PRESIDENCIA_READ');
  let delegated=[];
  if(!manageAuth&&ctrl.delegatedGrantsEnabled===true){
   try{
    identifiedActor=identifiedActor||f4MemberAuthz_().identify(get,identity.uid,now);
    delegated=resolveDelegatedGrantsForActor(get,identifiedActor,now,opts.targetResource||null);
    if(delegated.length>0){
     roles.push('ADVISOR_DELEGATED');
     validUntil=Math.min(validUntil,...delegated.map(d=>d.eval.expiresAt));
    }
   }catch(e){
    if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED'].includes(e.code))throw e;
   }
  }
  N(roles.length>0,'AUTHORIZATION_DENIED');
  const personId=identifiedActor?.binding?.idPessoa||manageAuth?.actor?.actor?.h?.id||techAuth?.actor?.actor?.h?.id||instAuth?.actor?.actor?.h?.id||identity.uid;
  const bindingVersion=identifiedActor?.binding?.bindingVersion??0;
  const roleFns=(identifiedActor?.derived?.currentDirectors||[]).filter(f=>f.group==='DIRETORIA').map(f=>f.roleKey);
  const grantorFunctionIds=[...new Set((identifiedActor?.derived?.currentDirectors||[]).filter(f=>f.group==='DIRETORIA').map(f=>f.id||f.functionId).filter(C.id))];
  const primaryRoleKey=roleFns.includes('DIRETOR_COMUNICACAO')?'DIRETOR_COMUNICACAO':roleFns[0]||roles[0];
  return {
   ctrl,
   uid:identity.uid,
   personId,
   bindingVersion,
   scope:C.hash([identity.uid,personId,bindingVersion]).slice(0,32),
   roles,
   canManage:Boolean(manageAuth),
   canTechRead:Boolean(techAuth),
   canInstRead:Boolean(instAuth),
   canDelegatedDraft:delegated.length>0,
   delegated,
   grantorFunctionIds,
   primaryRoleKey,
   validUntil
  };
 }

 function routeAccess(get,identity,now){
  try{
   const a=authorizeActor(get,identity,now,{requireLive:true});
   return {allowed:true,roles:a.roles,validUntil:a.validUntil};
  }catch(_e){
   return {allowed:false,roles:[],validUntil:now+15000};
  }
 }

 function resolveIdentity(get,now,membershipType=null){
  const R=typeof f4InstitutionalRegistry_==='function'?f4InstitutionalRegistry_():null;
  const rawDoc=get('institutionalIdentity/current');
  const doc=rawDoc&&R?R.validate(JSON.parse(JSON.stringify(rawDoc))):null;
  const mailBrand=R?R.mailBrandValues(get):V1.brand(get);
  const bv=mailBrand.values;
  const pub=(doc&&R)?R.projectPublic(get,doc,now):get('publicInstitutional/current');
  const channelMap={};
  for(const def of CHANNEL_REF_DEFS){
   if(def.visibility==='MEMBERS'){
    const list=doc&&R?R.resolveByPurpose(doc,def.purpose,{visibility:['MEMBERS'],...(membershipType?{membershipType}:{}),forCommunications:true,all:true}):[];
    channelMap[def.ref]=list.length?{status:'RESOLVED',label:list[0].label,value:list[0].value,visibility:'MEMBERS'}:{status:doc?'UNAVAILABLE':'PENDING_PROVIDER',label:def.label,value:null,visibility:'MEMBERS'};
   }else{
    const list=(pub?.channels||[]).filter(c=>c.purpose===def.purpose);
    channelMap[def.ref]=list.length?{status:'RESOLVED',label:list[0].label,value:list[0].value,visibility:'PUBLIC'}:{status:def.ref==='contato.email_oficial'&&bv.officialEmail?'RESOLVED':'UNAVAILABLE',label:def.label,value:def.ref==='contato.email_oficial'&&bv.officialEmail?bv.officialEmail:null,visibility:'PUBLIC'};
   }
  }
  const tokens={
   'identidade.nome_oficial':bv.orgName,
   'identidade.sigla':bv.shortName,
   'identidade.lema':bv.quote,
   'contato.email_oficial':bv.officialEmail||'',
   'academico.universidade':bv.universityName||'',
   'academico.universidade_sigla':bv.universityShortName||'',
   'academico.instituto':bv.instituteName||'',
   'academico.instituto_sigla':bv.instituteShortName||'',
   'academico.curso':bv.courseName||''
  };
  const fingerprint=C.hash({source:doc?'CANONICAL_IDENTITY_V1':'MAIL_BRAND_FALLBACK',revision:doc?.revision??mailBrand.revision,brand:bv,channels:channelMap});
  return {
   source:doc?'CANONICAL_IDENTITY_V1':'MAIL_BRAND_FALLBACK',
   revision:doc?.revision??mailBrand.revision,
   fingerprint,
   brandValues:bv,
   tokens,
   channels:channelMap,
   doc
  };
 }

 function interpolate(text,ctx,recipientName='Membro'){
  return String(text||'').replace(/\{\{([a-z]+(?:\.[a-z0-9_]+)+)\}\}/g,(_,key)=>{
   if(key==='destinatario.nome')return recipientName||'Membro';
   return ctx.tokens[key]||'[indisponível]';
  });
 }

 function validateContent(value){
  N(value&&typeof value==='object'&&!Array.isArray(value),'COMMAND_PAYLOAD_INVALID');
  const allowed=['title','body','template','channels','channelRefs'];
  C.exact(value,Object.hasOwn(value,'channelRefs')?allowed:['title','body','template','channels']);
  N(safeString(value.title,120)&&safeString(value.body,2000)&&TEMPLATES.includes(value.template)&&unique(value.channels)&&value.channels.length>0&&value.channels.every(c=>['PORTAL','EMAIL'].includes(c)),'COMMAND_PAYLOAD_INVALID');
  const refs=Object.hasOwn(value,'channelRefs')?value.channelRefs:[];
  N(unique(refs)&&refs.every(r=>ALLOWED_CHANNEL_REFS.has(r)),'COMMAND_PAYLOAD_INVALID');
  assertSafeTextAndTokens(value.title);
  assertSafeTextAndTokens(value.body);
  return {title:value.title.trim(),body:value.body.trim(),template:value.template,channels:[...value.channels].sort(),channelRefs:[...refs].sort()};
 }

 function validateDraftOnlyContent(value){
  N(value&&typeof value==='object'&&!Array.isArray(value),'COMMAND_PAYLOAD_INVALID');
  C.exact(value,['title','body','template']);
  N(safeString(value.title,120)&&safeString(value.body,2000)&&TEMPLATES.includes(value.template),'COMMAND_PAYLOAD_INVALID');
  assertSafeTextAndTokens(value.title);
  assertSafeTextAndTokens(value.body);
  return {title:value.title.trim(),body:value.body.trim(),template:value.template};
 }

 function renderMessage(get,content,now,opts={}){
  const ctx=opts.identityCtx||resolveIdentity(get,now,opts.membershipType||null);
  const title=interpolate(content.title,ctx,opts.recipientName||'Membro').trim();
  const body=interpolate(content.body,ctx,opts.recipientName||'Membro').trim();
  const resolvedChannels=(content.channelRefs||[]).map(ref=>{
   const ch=ctx.channels[ref];
   return {ref,label:ch?.label||ref,status:ch?.status||'UNAVAILABLE',value:ch?.status==='RESOLVED'?ch.value:null,visibility:ch?.visibility||'PUBLIC'};
  });
  const activeChannels=resolvedChannels.filter(c=>c.status==='RESOLVED'&&c.value);
  const portalBody=activeChannels.length?body+'\n\nCanais institucionais:\n'+activeChannels.map(c=>'- '+c.label+': '+c.value).join('\n'):body;
  N(title.length>0&&title.length<=200&&portalBody.length<=2000,'COMMAND_PAYLOAD_INVALID');
  const env=f4ExecutionEnvironment_();
  const baseUrl=V1.portalBaseUrl();
  const subjectPrefix=env.production?'[SIMULAÇÃO — DRY_RUN] ':'[DEV — SIMULAÇÃO] ';
  const ctaLabel=env.production?'Acessar o Portal':'Acessar o Portal DEV';
  const blocks=activeChannels.length?[{title:'Canais institucionais',items:activeChannels.map(c=>({label:c.label,value:c.value}))}]:[];
  const email=content.channels.includes('EMAIL')?coreMailRenderEmailTemplate_(content.template,subjectPrefix+title,{
   eyebrow:'Comunicação institucional (simulação)',
   title,
   introText:body,
   blocks,
   cta:{label:ctaLabel,url:baseUrl+'/#/app/minha-situacao'},
   footerNote:'Simulação local (DRY_RUN). Nenhum e-mail foi enviado.'
  },ctx.brandValues):null;
  return {
   portal:content.channels.includes('PORTAL')?{title,body:portalBody}:null,
   email:email?{subject:subjectPrefix+title,html:email.htmlBody}:null,
   identitySource:ctx.source,
   identityRevision:ctx.revision,
   identityFingerprint:ctx.fingerprint,
   resolvedChannels
  };
 }

 function getRoster(get,ctrl){
  const doc=get('communicationAudienceRoster/current');
  if(doc&&Array.isArray(doc.personIds))return [...new Set(doc.personIds.filter(C.id))].sort();
  if(Array.isArray(ctrl?.rosterPersonIds))return [...new Set(ctrl.rosterPersonIds.filter(C.id))].sort();
  return [];
 }

 function isActiveBoardMember(get,head,now){
  if(!head||!Array.isArray(head.paths))return false;
  const fnPaths=head.paths.filter(p=>p.startsWith('memberFunctions/'));
  if(!fnPaths.length)return false;
  for(const fp of fnPaths){
   const fn=get(fp);
   if(!fn||fn.cancelled===true||!fn.startDate)continue;
   const role=fn.idCargo?get('memberRoleCatalog/'+fn.idCargo):null;
   if((role?.group||fn.group)!=='DIRETORIA')continue;
   const end=fn.endDateReal||fn.endDatePlanned;
   if(!end)continue;
   const sMs=C.civilStart(fn.startDate),eMs=C.civilStart(C.nextDay(end));
   if(sMs<=now&&now<eMs)return true;
  }
  return false;
 }

 function findEmailAddress(get,head,personId){
  if(!head||!Array.isArray(head.paths))return null;
  const emails=[...new Set(head.paths.filter(p=>p.startsWith('memberIdentifiers/')).map(get).filter(v=>v&&v.active===true&&v.idPessoa===personId&&v.kind==='EMAIL'&&typeof v.value==='string'&&EMAIL_RE.test(v.value.trim())).map(v=>v.value.trim().toLowerCase()))];
  return emails.length===1?emails[0]:null;
 }

 function resolveAudienceEvaluation(get,ctrl,selectors,category,requestedChannels,now,snapshotIds=null){
  N(unique(selectors)&&selectors.length>0&&selectors.every(s=>AUDIENCE_SELECTORS.includes(s)),'COMMAND_PAYLOAD_INVALID');
  N(CATEGORIES.includes(category),'COMMAND_PAYLOAD_INVALID');
  N(unique(requestedChannels)&&requestedChannels.length>0&&requestedChannels.every(c=>['PORTAL','EMAIL'].includes(c)),'COMMAND_PAYLOAD_INVALID');
  const redundantSelectors=[];
  if(selectors.includes('ALL_ACTIVE_MEMBERS')&&selectors.includes('INCOMING_ONLY')){
   redundantSelectors.push('INCOMING_ONLY já está incluído em ALL_ACTIVE_MEMBERS.');
  }
  const roster=snapshotIds? [...new Set(snapshotIds.filter(C.id))].sort() : getRoster(get,ctrl);
  // Batch-discover person docs in single rounds (avoiding sequential throw-per-person).
  const states=roster.map(p=>get('memberCurrentStates/'+p));
  const heads=roster.map(p=>get('memberAggregateHeads/'+p));
  const privs=roster.map(p=>get('memberPrivateProfiles/'+p));
  const comms=roster.map(p=>get('memberCommunicationPreferences/'+p));
  const fnPaths=[];
  for(const h of heads){if(h&&Array.isArray(h.paths))for(const fp of h.paths)if(fp.startsWith('memberFunctions/')||fp.startsWith('memberIdentifiers/'))fnPaths.push(fp);}
  for(const fp of fnPaths)get(fp);

  const selectedMap=new Map();
  let overlapCount=0;
  const exclusions={ineligibleState:0,optOutOrCategory:0,channelDisabled:0,missingEmail:0};
  const candidates=[];
  const recipientStates={};
  const portalTargets=[],emailTargets=[];
  let bothChannels=0,portalOnly=0,emailOnly=0;
  for(let i=0;i<roster.length;i++){
   const pid=roster[i],s=states[i],h=heads[i],priv=privs[i],cp=comms[i];
   const activeMember=Boolean(s&&h&&s.idPessoa===pid&&h.id===pid&&s.sourceRevision===h.revision&&s.blocked===false&&!s.stale&&!s.technicalAccount&&['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(s.state)&&C.ms(s.startsAt)<=now&&now<C.ms(s.validUntil));
   const matchedSelectors=[];
   if(activeMember){
    if(selectors.includes('ALL_ACTIVE_MEMBERS'))matchedSelectors.push('ALL_ACTIVE_MEMBERS');
    if(selectors.includes('INCOMING_ONLY')&&s.state==='MEMBRO_INGRESSANTE')matchedSelectors.push('INCOMING_ONLY');
    if(selectors.includes('ACTIVE_BOARD')&&isActiveBoardMember(get,h,now))matchedSelectors.push('ACTIVE_BOARD');
   }
   if(!matchedSelectors.length){
    if(snapshotIds)exclusions.ineligibleState++;
    continue;
   }
   if(matchedSelectors.length>1)overlapCount++;
   candidates.push(pid);
   recipientStates[pid]=s.state;
   const wantPortal=requestedChannels.includes('PORTAL');
   const wantEmail=requestedChannels.includes('EMAIL');
   const okPortal=wantPortal&&Priv.canSendOptionalCommunication(priv,cp,category,'portal');
   const okEmailPref=wantEmail&&Priv.canSendOptionalCommunication(priv,cp,category,'email');
   const emailAddr=okEmailPref?findEmailAddress(get,h,pid):null;
   const okEmail=Boolean(okEmailPref&&emailAddr);
   if(okPortal&&okEmail){bothChannels++;portalTargets.push(pid);emailTargets.push({personId:pid,email:emailAddr});}
   else if(okPortal){portalOnly++;portalTargets.push(pid);}
   else if(okEmail){emailOnly++;emailTargets.push({personId:pid,email:emailAddr});}
   else{
    if(okEmailPref&&!emailAddr)exclusions.missingEmail++;
    else{
     const eff=Priv.resolveEffectiveCommunicationState(priv,cp);
     if(!eff.optionalEnabled||!eff.categories[category])exclusions.optOutOrCategory++;
     else exclusions.channelDisabled++;
    }
   }
   selectedMap.set(pid,{personId:pid,okPortal,okEmail,email:emailAddr});
  }
  const eligibleAnyChannel=selectedMap.size-([...selectedMap.values()].filter(x=>!x.okPortal&&!x.okEmail).length);
  return {
   snapshotCandidatePersonIds:candidates.sort(),
   recipientStates,
   portalTargets:portalTargets.sort(),
   emailTargets:emailTargets.sort((a,b)=>a.personId.localeCompare(b.personId)),
   totals:{
    candidates:candidates.length,
    eligibleAnyChannel,
    portalEligible:portalTargets.length,
    emailEligible:emailTargets.length,
    bothChannels,
    portalOnly,
    emailOnly,
    overlapCount
   },
   exclusions,
   redundantSelectors,
   canConfirm:eligibleAnyChannel>0,
   emptyReason:eligibleAnyChannel===0?'Nenhum destinatário elegível para os públicos, categoria e canais selecionados. Verifique as preferências ou o alcance do público.':null
  };
 }

 function welcomeRule(get,cfg){
  const saved=get(rulePath('ENROLLMENT_COMPLETED'));
  const content=saved?.content||{...DEFAULT_WELCOME};
  return {
   schemaVersion:SCHEMA_RULE,
   id:'ENROLLMENT_COMPLETED',
   revision:saved?.revision||0,
   classification:'GOVERNABLE_EDITABLE',
   nature:'ESSENCIAL',
   enabled:true,
   delayMinutes:0,
   requiredChannels:['EMAIL','PORTAL'],
   lockedFields:['enabled','delayMinutes','channels','template','officialGuidance','portalLinks','authorizedWhatsAppChannels'],
   content:{
    greeting:content.greeting,
    complementaryGuidance:content.complementaryGuidance,
    template:'GEAPA_COMEMORATIVO'
   },
   updatedAt:saved?.updatedAt||null,
   updatedBy:saved?.updatedBy||null
  };
 }

 function voluntaryRule(get){
  const saved=get(rulePath('VOLUNTARY_RECEIVED'));
  return {
   schemaVersion:SCHEMA_RULE,
   id:'VOLUNTARY_RECEIVED',
   revision:saved?.revision||0,
   classification:'GOVERNABLE_PROTECTED',
   nature:'ESSENCIAL',
   enabled:true,
   delayMinutes:0,
   requiredChannels:['EMAIL','PORTAL'],
   lockedFields:['enabled','delayMinutes','channels','content'],
   content:{title:V1.message('VOLUNTARY_RECEIVED')[0],body:V1.message('VOLUNTARY_RECEIVED')[1],template:'GEAPA_OPERACIONAL'},
   updatedAt:saved?.updatedAt||null,
   updatedBy:saved?.updatedBy||null
  };
 }

 function buildCatalog(get,cfg){
  const items=[];
  for(const [key,meta] of Object.entries(CATALOG_META)){
   const base={id:key,domain:meta.domain,label:meta.label,classification:meta.classification,nature:meta.nature,trigger:meta.trigger,recipientDesc:meta.recipientDesc,confidential:Boolean(meta.confidential),postActivationOnly:Boolean(meta.postActivationOnly)};
   if(key==='ENROLLMENT_COMPLETED')items.push({...base,rule:welcomeRule(get,cfg)});
   else if(key==='VOLUNTARY_RECEIVED')items.push({...base,rule:voluntaryRule(get)});
   else items.push(base);
  }
  return items;
 }

 function capture(get,outbox,now){
  if(!outbox||!['ENROLLMENT_COMPLETED','VOLUNTARY_RECEIVED'].includes(outbox.event))return outbox;
  const rawCtrl=get(CONTROL);
  if(!rawCtrl||rawCtrl.schemaVersion!==SCHEMA_CONTROL||rawCtrl.enabled!==true)return outbox;
  const env=f4ExecutionEnvironment_();
  if(rawCtrl.projectId!==env.project||rawCtrl.environment!==env.environment||rawCtrl.mode!=='DRY_RUN')return outbox;
  if(!(Number.isSafeInteger(rawCtrl.startsAt)&&Number.isSafeInteger(rawCtrl.expiresAt)&&rawCtrl.startsAt<=now&&now<rawCtrl.expiresAt))return outbox;
  const governed=Array.isArray(rawCtrl.governedEvents)?rawCtrl.governedEvents:['ENROLLMENT_COMPLETED'];
  if(!governed.includes(outbox.event))return outbox;
  if(outbox.event==='ENROLLMENT_COMPLETED'){
   const r=welcomeRule(get,rawCtrl);
   return {...outbox,communication:{schemaVersion:'communication-capture-v2',ruleId:r.id,ruleRevision:r.revision,greeting:r.content.greeting,complementaryGuidance:r.content.complementaryGuidance,template:r.content.template,channels:['EMAIL','PORTAL'],capturedAt:now},communicationDue:now};
  }
  const v=voluntaryRule(get);
  return {...outbox,communication:{schemaVersion:'communication-capture-v2',ruleId:v.id,ruleRevision:v.revision,template:v.content.template,channels:['EMAIL','PORTAL'],capturedAt:now},communicationDue:now};
 }

 function automatic(get,id,now){
  N(C.op(id),'COMMAND_PAYLOAD_INVALID');
  const path='jobOutbox/'+id,o=get(path);
  N(o?.communication&&['ENROLLMENT_COMPLETED','VOLUNTARY_RECEIVED'].includes(o.event),'RESOURCE_NOT_FOUND');
  if(o.state==='COMPLETED')return {result:{state:'COMPLETED',replay:true},writes:[]};
  if(o.state==='FAILED_ISOLATED')return {result:{state:'FAILED_ISOLATED',skipped:true},writes:[]};
  N(o.state==='PENDING','RECONCILIATION_REQUIRED');
  // Reconciler intentionally delivers already-captured essential events even if Central control is disabled.
  const source=V1.source(get,id);
  const p=V1.policy(get);
  N(p.revision===o.policyRevision,'REVISION_CONFLICT');
  const writes=[];
  let emailReceipt={mode:'DRY_RUN',sent:false,operationId:id,event:o.event,channel:'SIMULATED_EMAIL',completedAt:now};
  if(o.event==='ENROLLMENT_COMPLETED'){
   const enrollment=o.enrollmentId?get('memberEnrollments/'+o.enrollmentId):null;
   const membershipType=enrollment?.approval?.membershipType||'MEMBRO_INGRESSANTE';
   const identityDoc=get('memberIdentities/'+o.personId);
   const ctx=resolveIdentity(get,now,membershipType);
   const wc=V1.welcomeContext(get,o.personId,membershipType,now);
   const greeting=interpolate(o.communication.greeting||DEFAULT_WELCOME.greeting,ctx,identityDoc?.displayName||'Novo membro');
   const extra=interpolate(o.communication.complementaryGuidance||DEFAULT_WELCOME.complementaryGuidance,ctx,identityDoc?.displayName||'Novo membro');
   const officialTitle='Boas-vindas ao '+wc.shortName;
   const officialBody=(greeting+'\n\n'+wc.guidance+'\n\n'+extra+'\n\nPortal: '+wc.portalUrl+'\nNormas: '+wc.normsUrl).slice(0,2000);
   const del=V1.delivery(get,{personId:o.personId,operationId:id,event:o.event,title:officialTitle,body:officialBody,targetRoute:'/app/minha-situacao',category:'OPERACIONAL',metadata:{ruleRevision:o.communication.ruleRevision}},now);
   writes.push(...del.writes);
   const blocks=[
    {title:'Orientações da categoria',text:wc.guidance},
    {title:'Orientação complementar',text:extra},
    {title:'Acesso e normas',items:[{label:'Portal',value:wc.portalUrl},{label:'Normas',value:wc.normsUrl}]}
   ];
   if(wc.whatsappChannels.length)blocks.push({title:'Grupos para membros',items:wc.whatsappChannels.map(c=>({label:c.label,value:c.value}))});
   if(wc.publicChannels.length)blocks.push({title:'Canais oficiais',items:wc.publicChannels.map(c=>({label:c.label,value:c.value}))});
   const env=f4ExecutionEnvironment_();
   const rendered=coreMailRenderEmailTemplate_(o.communication.template||'GEAPA_COMEMORATIVO',(env.production?'[SIMULAÇÃO — DRY_RUN] ':'[DEV — SIMULAÇÃO] ')+officialTitle,{eyebrow:'Boas-vindas institucionais',title:'Ingresso confirmado no '+wc.shortName,subtitle:wc.orgName,introText:greeting,blocks,cta:{label:env.production?'Acessar o Portal':'Acessar o Portal DEV',url:wc.portalUrl},footerNote:'Simulação local (DRY_RUN). Nenhum e-mail foi enviado.'},ctx.brandValues);
   emailReceipt={...emailReceipt,recipientDigest:C.hash(source.recipient),contentDigest:C.hash(rendered),identityRevision:ctx.revision,ruleRevision:o.communication.ruleRevision,portalDelivered:true};
  }else{
   const [t,b,route]=V1.message(o.event);
   const del=V1.delivery(get,{personId:o.personId,operationId:id,event:o.event,title:t,body:b,targetRoute:route,category:'OPERACIONAL',metadata:{ruleRevision:o.communication.ruleRevision}},now);
   writes.push(...del.writes);
   emailReceipt={...emailReceipt,recipientDigest:C.hash(source.recipient),contentDigest:C.hash({t,b}),ruleRevision:o.communication.ruleRevision,portalDelivered:true};
  }
  const {communicationDue,...rest}=o;
  writes.push(row(path,{...rest,state:'COMPLETED',attempts:(o.attempts||0)+1,notificationReceipt:emailReceipt}));
  return {result:{state:'COMPLETED',event:o.event,replay:false},writes};
 }

 function welcomePreview(get,input,now){
  C.exact(input,['greeting','complementaryGuidance']);
  N(safeString(input.greeting,240)&&safeString(input.complementaryGuidance,800),'COMMAND_PAYLOAD_INVALID');
  assertSafeTextAndTokens(input.greeting);
  assertSafeTextAndTokens(input.complementaryGuidance);
  const ctx=resolveIdentity(get,now,'MEMBRO_INGRESSANTE');
  const wc=V1.welcomeContext(get,'PREVIEW_MEMBER','MEMBRO_INGRESSANTE',now);
  const greeting=interpolate(input.greeting.trim(),ctx,'Novo Membro');
  const extra=interpolate(input.complementaryGuidance.trim(),ctx,'Novo Membro');
  const title='Boas-vindas ao '+wc.shortName;
  const portalBody=(greeting+'\n\n'+wc.guidance+'\n\n'+extra+'\n\nPortal: '+wc.portalUrl+'\nNormas: '+wc.normsUrl).slice(0,2000);
  const blocks=[
   {title:'Orientações da categoria (Membro Ingressante)',text:wc.guidance},
   {title:'Orientação complementar',text:extra},
   {title:'Normas e acesso inicial',items:[{label:'Acesso ao Portal',value:wc.portalUrl},{label:'Regimento Interno e Normas',value:wc.normsUrl}]}
  ];
  if(wc.whatsappChannels.length)blocks.push({title:'Grupos para membros (visibilidade MEMBERS)',items:wc.whatsappChannels.map(c=>({label:c.label,value:c.value}))});
  if(wc.publicChannels.length)blocks.push({title:'Canais oficiais públicos',items:wc.publicChannels.map(c=>({label:c.label,value:c.value}))});
  const env=f4ExecutionEnvironment_();
  const email=coreMailRenderEmailTemplate_('GEAPA_COMEMORATIVO',(env.production?'[SIMULAÇÃO — DRY_RUN] ':'[DEV — SIMULAÇÃO] ')+title,{eyebrow:'Boas-vindas institucionais',title:'Ingresso confirmado no '+wc.shortName,subtitle:wc.orgName,introText:greeting,blocks,cta:{label:env.production?'Acessar o Portal':'Acessar o Portal DEV',url:wc.portalUrl},footerNote:'Simulação local (DRY_RUN). Nenhum e-mail foi enviado.'},ctx.brandValues);
  return {template:'GEAPA_COMEMORATIVO',templateLocked:true,portal:{title,body:portalBody},email:{subject:email.subject,html:email.htmlBody},identitySource:ctx.source,identityRevision:ctx.revision,identityFingerprint:ctx.fingerprint,resolvedChannels:Object.entries(ctx.channels).map(([ref,c])=>({ref,...c}))};
 }

 function validateAnnouncementInput(input){
  N(input&&typeof input==='object'&&!Array.isArray(input),'COMMAND_PAYLOAD_INVALID');
  C.exact(input,['category','audiences','content']);
  N(CATEGORIES.includes(input.category),'COMMAND_PAYLOAD_INVALID');
  N(unique(input.audiences)&&input.audiences.length>0&&input.audiences.every(a=>AUDIENCE_SELECTORS.includes(a)),'COMMAND_PAYLOAD_INVALID');
  return {category:input.category,audiences:[...input.audiences].sort(),content:validateContent(input.content)};
 }

 function previewAnnouncement(get,a,input,now,snapshotIds=null){
  const validated=validateAnnouncementInput(input);
  const ctx=resolveIdentity(get,now);
  const rendered=renderMessage(get,validated.content,now,{identityCtx:ctx});
  const evalRes=resolveAudienceEvaluation(get,a.ctrl,validated.audiences,validated.category,validated.content.channels,now,snapshotIds);
  const digest=C.hash({
   input:validated,
   identityFingerprint:ctx.fingerprint,
   authorPersonId:a.personId,
   authorRoleKey:a.primaryRoleKey,
   snapshotCandidatePersonIds:evalRes.snapshotCandidatePersonIds,
   portalTargets:evalRes.portalTargets,
   emailTargets:evalRes.emailTargets.map(x=>[x.personId,C.hash(x.email)])
  });
  return {
   ...rendered,
   category:validated.category,
   categoryLabel:CATEGORY_LABELS[validated.category],
   audiences:validated.audiences,
   totals:evalRes.totals,
   exclusions:evalRes.exclusions,
   redundantSelectors:evalRes.redundantSelectors,
   canConfirm:evalRes.canConfirm,
   emptyReason:evalRes.emptyReason,
   snapshotCandidatePersonIds:evalRes.snapshotCandidatePersonIds,
   portalTargets:evalRes.portalTargets,
   emailTargetsCount:evalRes.emailTargets.length,
   digest
  };
 }

 function sanitizePublicPreview(p){
  const {snapshotCandidatePersonIds,portalTargets,...safe}=p;
  return safe;
 }

 function sanitizeAnnouncementForRole(doc,a,get=null){
  if(!doc)return null;
  const isOwner=doc.ownerScope===a.scope||a.canManage;
  const isAssignedAdvisor=a.canDelegatedDraft&&a.delegated.some(d=>d.announcementId===doc.id);
  if(a.canManage&&isOwner){
   if(get&&doc.assignedAdvisorPersonId){
    const name=get('memberIdentities/'+doc.assignedAdvisorPersonId)?.displayName||null;
    return {...doc,assignedAdvisorName:name};
   }
   return doc;
  }
  if(isAssignedAdvisor){
   return {
    id:doc.id,revision:doc.revision,state:doc.state,
    content:{title:doc.input.content.title,body:doc.input.content.body,template:doc.input.content.template},
    assignedAdvisorPersonId:doc.assignedAdvisorPersonId||null,
    returnedRevision:doc.returnedRevision||null,
    returnedAt:doc.returnedAt||null,
    updatedAt:doc.updatedAt
   };
  }
  return {
   id:doc.id,revision:doc.revision,state:doc.state,category:doc.input.category,audiences:doc.input.audiences,
   title:doc.input.content.title,summary:doc.summary||null,communicationDue:doc.communicationDue||null,
   blockReason:doc.blockReason||null,createdAt:doc.createdAt,updatedAt:doc.updatedAt
  };
 }

 function versionWrites(path,doc,actorId,now){
  const next={...doc,revision:(doc.revision||0)+1,updatedAt:now,updatedBy:actorId};
  return [row(path,next),row(versionPath(path,next.revision),next)];
 }

 function indexHeadPush(get,indexPath,id,previousField){
  const first=get(indexPath)?.first||null;
  return {first,write:row(indexPath,{first:id})};
 }

 function listByIndex(get,indexPath,previousField,cursor,limit=15){
  let id=cursor||get(indexPath)?.first||null;
  const items=[];
  while(id&&items.length<limit){
   const d=get(messagePath(id));
   if(!d)break;
   items.push(d);
   id=d[previousField]||null;
  }
  return {items,next:id};
 }

 function query(get,a,q,now){
  const action=q?.action;
  if(action==='OPEN'){
   C.exact(q,['action']);
   const identityCtx=resolveIdentity(get,now);
   const catalog=buildCatalog(get,a.ctrl);
   return {
    roles:a.roles,
    capabilities:{canManage:a.canManage,canTechRead:a.canTechRead,canInstRead:a.canInstRead,canDelegatedDraft:a.canDelegatedDraft},
    categories:CATEGORIES.map(k=>({key:k,label:CATEGORY_LABELS[k]})),
    audiences:AUDIENCE_SELECTORS.map(k=>({key:k,label:AUDIENCE_LABELS[k]})),
    templates:TEMPLATES,
    channelCatalog:CHANNEL_REF_DEFS.map(d=>({ref:d.ref,label:d.label,visibility:d.visibility,status:identityCtx.channels[d.ref]?.status||'UNAVAILABLE'})),
    semanticTokens:SEMANTIC_TOKENS,
    identityProvider:{source:identityCtx.source,revision:identityCtx.revision,contract:'institutional-identity-v1'},
    rulesCatalog:catalog,
    mode:'DRY_RUN',
    delegatedGrantsEnabled:a.ctrl.delegatedGrantsEnabled===true,
    controlRevision:a.ctrl.revision,
    validUntil:a.validUntil
   };
  }
  if(action==='RULES_CATALOG'){
   C.exact(q,['action']);
   return {items:buildCatalog(get,a.ctrl)};
  }
  if(action==='RULE_PREVIEW'){
   C.exact(q,['action','id','input']);
   N(a.canManage,'AUTHORIZATION_DENIED');
   N(q.id==='ENROLLMENT_COMPLETED','COMMAND_PAYLOAD_INVALID');
   return welcomePreview(get,q.input,now);
  }
  if(action==='HISTORY'){
   C.exact(q,['action','kind','id','before']);
   N(['RULE','ANNOUNCEMENT'].includes(q.kind)&&C.rev(q.before),'COMMAND_PAYLOAD_INVALID');
   if(q.kind==='RULE'){
    N(a.canManage||a.canTechRead||a.canInstRead,'AUTHORIZATION_DENIED');
    N(q.id==='ENROLLMENT_COMPLETED','RESOURCE_NOT_FOUND');
    const r=welcomeRule(get,a.ctrl),path=rulePath(q.id),items=[];
    let n=q.before?Math.min(q.before-1,r.revision):r.revision;
    for(;n>0&&items.length<10;n--){const v=get(versionPath(path,n));if(v)items.push(v);}
    return {items,next:n>0?n+1:0};
   }
   N(C.op(q.id),'COMMAND_PAYLOAD_INVALID');
   const doc=get(messagePath(q.id));
   N(doc&&(a.canManage&&doc.ownerScope===a.scope||(a.canDelegatedDraft&&a.delegated.some(d=>d.announcementId===q.id))),'RESOURCE_NOT_FOUND');
   const items=[];
   let n=q.before?Math.min(q.before-1,doc.revision):doc.revision;
   for(;n>0&&items.length<10;n--){const v=get(versionPath(messagePath(q.id),n));if(v)items.push(sanitizeAnnouncementForRole(v,a));}
   return {items,next:n>0?n+1:0};
  }
  if(action==='PREVIEW'){
   C.exact(q,['action','input']);
   N(a.canManage,'AUTHORIZATION_DENIED');
   return sanitizePublicPreview(previewAnnouncement(get,a,q.input,now));
  }
  if(action==='LIST'){
   C.exact(q,['action','cursor']);
   N(a.canManage,'AUTHORIZATION_DENIED');
   N(q.cursor===null||C.op(q.cursor),'COMMAND_PAYLOAD_INVALID');
   const res=listByIndex(get,'communicationAuthorIndexes/'+a.scope,'previous',q.cursor,15);
   return {items:res.items.filter(d=>d.ownerScope===a.scope).map(d=>sanitizeAnnouncementForRole(d,a,get)),next:res.next};
  }
  if(action==='DRAFT_DELEGATES'){
   C.exact(q,['action','id']);
   N(a.canManage,'AUTHORIZATION_DENIED');
   N(C.op(q.id),'COMMAND_PAYLOAD_INVALID');
   const path=messagePath(q.id),doc=get(path);
   N(doc&&doc.ownerScope===a.scope,'RESOURCE_NOT_FOUND');
   const assignedAdvisorName=doc.assignedAdvisorPersonId?(get('memberIdentities/'+doc.assignedAdvisorPersonId)?.displayName||null):null;
   const eligibleGrants=[];
   if(a.ctrl.delegatedGrantsEnabled===true){
    const G=f4MemberGrantDelegationInterface_();
    const fnIds=new Set(a.grantorFunctionIds||[]);
    const head=get('memberAggregateHeads/'+a.personId);
    if(head&&Array.isArray(head.paths)){
     for(const fp of head.paths){if(fp.startsWith('memberFunctions/'))fnIds.add(fp.slice('memberFunctions/'.length));}
    }
    const seen=new Set();
    for(const fnId of fnIds){
     if(!C.id(fnId))continue;
     const idx=get('memberExplicitGrantGrantorIndexes/'+fnId);
     if(!idx||!Array.isArray(idx.grantIds))continue;
     for(const gid of idx.grantIds){
      if(seen.has(gid)||!C.id(gid))continue;
      seen.add(gid);
      const g=get('memberExplicitGrants/'+gid);
      if(!g||g.schemaVersion!==G.SCHEMA_V14)continue;
      if(!Array.isArray(g.capabilities)||!g.capabilities.includes(CAP_DRAFT_DELEGATED))continue;
      if(!Array.isArray(g.targets?.allowedResources)||!g.targets.allowedResources.includes(path))continue;
      try{
       const ev=G.evaluateEffectiveDelegation(get,g,now,{capability:CAP_DRAFT_DELEGATED,resource:path,action:'EDIT_DRAFT',requireServerIdentity:true});
       if(ev.authorized===true){
        const advName=get('memberIdentities/'+g.granteePersonId)?.displayName||g.granteePersonId;
        eligibleGrants.push({grantId:g.id,advisorPersonId:g.granteePersonId,advisorName:advName,expiresAt:ev.expiresAt});
       }
      }catch(_e){}
     }
    }
    eligibleGrants.sort((x,y)=>x.advisorName.localeCompare(y.advisorName));
   }
   return {
    id:doc.id,
    delegatedGrantsEnabled:a.ctrl.delegatedGrantsEnabled===true,
    assignedAdvisorPersonId:doc.assignedAdvisorPersonId||null,
    assignedAdvisorName,
    assignedGrantId:doc.assignedGrantId||null,
    eligibleGrants
   };
  }
  if(action==='LIST_ASSIGNED'){
   C.exact(q,['action','cursor']);
   N(a.canDelegatedDraft||a.canManage,'AUTHORIZATION_DENIED');
   if(a.canDelegatedDraft&&!a.canManage){
    const items=a.delegated.map(d=>get(messagePath(d.announcementId))).filter(d=>d&&d.assignedAdvisorPersonId===a.personId&&['ASSIGNED_TO_ADVISOR','RETURNED_FOR_REVIEW'].includes(d.state)).map(d=>sanitizeAnnouncementForRole(d,a));
    return {items,next:null};
   }
   const res=listByIndex(get,'communicationAuthorIndexes/'+a.scope,'previous',q.cursor,25);
   return {items:res.items.filter(d=>d.assignedAdvisorPersonId),next:res.next};
  }
  if(action==='GET_ANNOUNCEMENT'){
   C.exact(q,['action','id']);
   N(C.op(q.id),'COMMAND_PAYLOAD_INVALID');
   const doc=get(messagePath(q.id));
   N(doc,'RESOURCE_NOT_FOUND');
   const isOwner=a.canManage&&doc.ownerScope===a.scope;
   const isAdvisor=a.canDelegatedDraft&&a.delegated.some(d=>d.announcementId===q.id)&&doc.assignedAdvisorPersonId===a.personId;
   N(isOwner||isAdvisor,'RESOURCE_NOT_FOUND');
   return sanitizeAnnouncementForRole(doc,a,get);
  }
  if(action==='SENT'){
   C.exact(q,['action','audience','cursor']);
   N(a.canManage||a.canInstRead||a.canTechRead,'AUTHORIZATION_DENIED');
   N(AUDIENCE_SELECTORS.includes(q.audience)&&(q.cursor===null||C.op(q.cursor)),'COMMAND_PAYLOAD_INVALID');
   const res=listByIndex(get,'communicationSentIndexes/'+q.audience,'previousSent_'+q.audience,q.cursor,15);
   return {
    items:res.items.map(sent=>({
     id:sent.id,
     title:sent.input.content.title,
     body:sent.input.content.body,
     category:sent.input.category,
     categoryLabel:CATEGORY_LABELS[sent.input.category],
     template:sent.input.content.template,
     audiences:sent.input.audiences,
     channels:sent.input.content.channels,
     state:sent.state,
     at:sent.completedAt||sent.updatedAt,
     summary:sent.summary||null,
     blockReason:sent.blockReason||null
    })),
    next:res.next
   };
  }
  if(action==='TECH_DIAGNOSTICS'){
   C.exact(q,['action']);
   N(a.canTechRead||a.canInstRead||a.canManage,'AUTHORIZATION_DENIED');
   const ctrl=a.ctrl;
   const roster=getRoster(get,ctrl);
   return {
    control:{schemaVersion:ctrl.schemaVersion,enabled:ctrl.enabled,mode:ctrl.mode,revision:ctrl.revision,epoch:ctrl.epoch,startsAt:ctrl.startsAt,expiresAt:ctrl.expiresAt,delegatedGrantsEnabled:ctrl.delegatedGrantsEnabled===true,governedEvents:ctrl.governedEvents||['ENROLLMENT_COMPLETED'],policyCount:ctrl.policyIds.length},
    rosterCount:roster.length,
    rulesCount:Object.keys(CATALOG_META).length,
    activeGovernableCount:2,
    editableCount:1,
    deliveryMode:'DRY_RUN',
    externalEmailSent:false
   };
  }
  if(action==='AUDIT_AGGREGATE'){
   C.exact(q,['action','cursor']);
   N(a.canTechRead||a.canInstRead||a.canManage,'AUTHORIZATION_DENIED');
   N(q.cursor===null||C.op(q.cursor),'COMMAND_PAYLOAD_INVALID');
   const items=[];
   for(const aud of AUDIENCE_SELECTORS){
    const res=listByIndex(get,'communicationSentIndexes/'+aud,'previousSent_'+aud,null,10);
    for(const sent of res.items){
     if(items.some(x=>x.id===sent.id))continue;
     items.push({id:sent.id,state:sent.state,category:sent.input.category,audiences:sent.input.audiences,at:sent.completedAt||sent.updatedAt,summary:sent.summary||null,blockReason:sent.blockReason||null});
    }
   }
   items.sort((x,y)=>y.at-x.at);
   return {items:items.slice(0,25),next:null};
  }
  N(false,'COMMAND_TYPE_INVALID');
 }

 function command(get,a,q,now){
  const action=q?.action;
  const baseFields=['action','id','operationId','expectedRevision'];
  const extras={
   SAVE_RULE:['input'],
   SAVE:['input'],
   ASSIGN_DRAFT:['advisorPersonId','grantId'],
   UNASSIGN_DRAFT:[],
   EDIT_ASSIGNED_DRAFT:['input'],
   RETURN_ASSIGNED_DRAFT:[],
   SEND:['input','digest'],
   SCHEDULE:['input','digest','scheduledFor'],
   CANCEL:[]
  };
  N(Object.hasOwn(extras,action),'COMMAND_TYPE_INVALID');
  C.exact(q,[...baseFields,...extras[action]]);
  N(C.op(q.operationId)&&C.rev(q.expectedRevision),'COMMAND_PAYLOAD_INVALID');
  const logPath='communicationCommands/'+C.hash([a.scope,q.operationId]).slice(0,32);
  const reqDigest=C.hash(q),existingReceipt=get(logPath);
  if(existingReceipt){
   N(existingReceipt.digest===reqDigest,'OPERATION_CONFLICT');
   return {writes:[],result:existingReceipt.result};
  }
  const writes=[];

  if(action==='SAVE_RULE'){
   N(a.canManage,'AUTHORIZATION_DENIED');
   N(q.id==='ENROLLMENT_COMPLETED','COMMAND_PAYLOAD_INVALID');
   const current=welcomeRule(get,a.ctrl);
   C.expectedRevision(q.expectedRevision,current.revision);
   C.exact(q.input,['greeting','complementaryGuidance']);
   N(safeString(q.input.greeting,240)&&safeString(q.input.complementaryGuidance,800),'COMMAND_PAYLOAD_INVALID');
   assertSafeTextAndTokens(q.input.greeting);
   assertSafeTextAndTokens(q.input.complementaryGuidance);
   const nextDoc={...current,content:{greeting:q.input.greeting.trim(),complementaryGuidance:q.input.complementaryGuidance.trim(),template:'GEAPA_COMEMORATIVO'}};
   writes.push(...versionWrites(rulePath(q.id),nextDoc,a.uid,now));
   const result={id:q.id,revision:current.revision+1,state:'SAVED',template:'GEAPA_COMEMORATIVO'};
   writes.push(row(logPath,{digest:reqDigest,result}));
   return {result,writes};
  }

  N(C.op(q.id),'COMMAND_PAYLOAD_INVALID');
  const path=messagePath(q.id);
  let doc=get(path);

  if(action==='EDIT_ASSIGNED_DRAFT'||action==='RETURN_ASSIGNED_DRAFT'){
   N(a.canDelegatedDraft&&!a.canManage,'AUTHORIZATION_DENIED');
   N(doc&&doc.assignedAdvisorPersonId===a.personId,'RESOURCE_NOT_FOUND');
   N(a.delegated.some(d=>d.announcementId===q.id),'AUTHORIZATION_DENIED');
   N(doc.state==='ASSIGNED_TO_ADVISOR','DOMAIN_STATE_INVALID');
   C.expectedRevision(q.expectedRevision,doc.revision);
   let nextDoc={...doc};
   if(action==='EDIT_ASSIGNED_DRAFT'){
    const draftContent=validateDraftOnlyContent(q.input);
    nextDoc.input={...doc.input,content:{...doc.input.content,...draftContent}};
   }else{
    nextDoc.state='RETURNED_FOR_REVIEW';
    nextDoc.returnedRevision=doc.revision+1;
    nextDoc.returnedByPersonId=a.personId;
    nextDoc.returnedAt=now;
   }
   writes.push(...versionWrites(path,nextDoc,a.uid,now));
   const result={id:doc.id,revision:doc.revision+1,state:nextDoc.state};
   writes.push(row(logPath,{digest:reqDigest,result}));
   return {result,writes};
  }

  // All remaining commands require DIRETOR_COMUNICACAO (or formally authorized substitute).
  N(a.canManage,'AUTHORIZATION_DENIED');
  if(doc)N(doc.ownerScope===a.scope,'RESOURCE_NOT_FOUND');
  C.expectedRevision(q.expectedRevision,doc?.revision||0);

  if(action==='ASSIGN_DRAFT'){
   N(doc&&['DRAFT','RETURNED_FOR_REVIEW','ASSIGNED_TO_ADVISOR'].includes(doc.state),'DOMAIN_STATE_INVALID');
   N(C.id(q.advisorPersonId)&&C.id(q.grantId),'COMMAND_PAYLOAD_INVALID');
   const G=f4MemberGrantDelegationInterface_(),g=get('memberExplicitGrants/'+q.grantId);
   N(g&&g.schemaVersion===G.SCHEMA_V14&&g.granteePersonId===q.advisorPersonId&&g.capabilities?.includes(CAP_DRAFT_DELEGATED),'AUTHORIZATION_DENIED');
   const ev=G.evaluateEffectiveDelegation(get,g,now,{capability:CAP_DRAFT_DELEGATED,resource:path,action:'EDIT_DRAFT',requireServerIdentity:true});
   N(ev.authorized===true,'AUTHORIZATION_DENIED');
   const nextDoc={...doc,state:'ASSIGNED_TO_ADVISOR',assignedAdvisorPersonId:q.advisorPersonId,assignedGrantId:q.grantId,assignedAt:now};
   writes.push(...versionWrites(path,nextDoc,a.uid,now));
   const result={id:doc.id,revision:doc.revision+1,state:nextDoc.state};
   writes.push(row(logPath,{digest:reqDigest,result}));
   return {result,writes};
  }

  if(action==='UNASSIGN_DRAFT'){
   N(doc&&['ASSIGNED_TO_ADVISOR','RETURNED_FOR_REVIEW'].includes(doc.state),'DOMAIN_STATE_INVALID');
   const nextDoc={...doc,state:'DRAFT',assignedAdvisorPersonId:null,assignedGrantId:null};
   writes.push(...versionWrites(path,nextDoc,a.uid,now));
   const result={id:doc.id,revision:doc.revision+1,state:nextDoc.state};
   writes.push(row(logPath,{digest:reqDigest,result}));
   return {result,writes};
  }

  if(action==='CANCEL'){
   N(doc&&['DRAFT','ASSIGNED_TO_ADVISOR','RETURNED_FOR_REVIEW','SCHEDULED','IN_PROGRESS','BLOCKED'].includes(doc.state),'DOMAIN_STATE_INVALID');
   const isPartial=doc.state==='IN_PROGRESS'&&(doc.summary?.completedBatches||0)>0;
   const nextDoc={...doc,state:isPartial?'PARTIALLY_COMPLETED_CANCELLED':'CANCELLED',cancelledAt:now};
   delete nextDoc.communicationDue;
   writes.push(...versionWrites(path,nextDoc,a.uid,now));
   const result={id:doc.id,revision:doc.revision+1,state:nextDoc.state};
   writes.push(row(logPath,{digest:reqDigest,result}));
   return {result,writes};
  }

  // SAVE, SEND, SCHEDULE
  N(!doc||['DRAFT','RETURNED_FOR_REVIEW','BLOCKED'].includes(doc.state),'DOMAIN_STATE_INVALID');
  const validated=validateAnnouncementInput(q.input);
  if(!doc){
   const idxPush=indexHeadPush(get,'communicationAuthorIndexes/'+a.scope,q.id,'previous');
   doc={schemaVersion:SCHEMA_ANNOUNCEMENT,id:q.id,owner:a.uid,ownerPersonId:a.personId,ownerRoleKey:a.primaryRoleKey,ownerScope:a.scope,revision:0,createdAt:now,previous:idxPush.first};
   writes.push(idxPush.write);
  }
  doc={...doc,input:validated,state:'DRAFT',ownerPersonId:a.personId,ownerRoleKey:a.primaryRoleKey};
  delete doc.blockReason;delete doc.previewDigest;delete doc.communicationDue;delete doc.totalBatches;delete doc.pausedControlDisabled;delete doc.scheduledControlEpoch;delete doc.scheduledControlStartsAt;

  if(action==='SAVE'){
   writes.push(...versionWrites(path,doc,a.uid,now));
   const result={id:doc.id,revision:doc.revision+1,state:'DRAFT'};
   writes.push(row(logPath,{digest:reqDigest,result}));
   return {result,writes};
  }

  // SEND or SCHEDULE — verify digest strictly
  const p=previewAnnouncement(get,a,validated,now);
  N(p.digest===q.digest,'REVISION_CONFLICT');
  N(p.canConfirm===true,'DOMAIN_STATE_INVALID');
  doc.previewDigest=p.digest;
  doc.identityFingerprint=p.identityFingerprint;
  doc.snapshotCandidatePersonIds=p.snapshotCandidatePersonIds;
  doc.previewSummary={totals:p.totals,exclusions:p.exclusions};
  doc.executionOperationId=C.hash(['comm-exec',doc.id,doc.revision+1]).slice(0,32);

  if(action==='SCHEDULE'){
   N(Number.isSafeInteger(q.scheduledFor)&&q.scheduledFor>now,'COMMAND_PAYLOAD_INVALID');
   doc.state='SCHEDULED';
   doc.communicationDue=q.scheduledFor;
   doc.scheduledControlEpoch=a.ctrl.epoch;
   doc.scheduledControlStartsAt=a.ctrl.startsAt;
   writes.push(...versionWrites(path,doc,a.uid,now));
   const result={id:doc.id,revision:doc.revision+1,state:'SCHEDULED',scheduledFor:q.scheduledFor,totals:p.totals,exclusions:p.exclusions};
   writes.push(row(logPath,{digest:reqDigest,result}));
   return {result,writes};
  }

  // SEND now: mark READY_TO_DISPATCH so communications.cjs runs SINGLE_TX or BATCHED safely!
  doc.state='IN_PROGRESS';
  doc.communicationDue=now;
  doc.summary={portalDelivered:0,emailSimulated:0,excluded:0,optOutOrCategory:0,channelDisabled:0,missingEmail:0,ineligibleState:0,totalBatches:0,completedBatches:0,executionMode:'PENDING'};
  writes.push(...versionWrites(path,doc,a.uid,now));
  const result={id:doc.id,revision:doc.revision+1,state:'IN_PROGRESS',executionOperationId:doc.executionOperationId,totals:p.totals,exclusions:p.exclusions};
  writes.push(row(logPath,{digest:reqDigest,result}));
  return {result,writes};
 }

 function inspectIndexVersions(get,personIds){
  let legacyV1=0;const types={};
  const ixs=personIds.map(p=>get('memberNotificationIndexes/'+p));
  for(let i=0;i<personIds.length;i++){
   const isV1=ixs[i]?.schemaVersion==='member-notification-index-v1';
   types[personIds[i]]=isV1?'v1':'v2';
   if(isV1)legacyV1++;
  }
  return {legacyV1,types};
 }

 function deliverBatch(get,announcementId,batchIndex,now){
  const aPath=messagePath(announcementId),doc=get(aPath);
  if(!doc||doc.state!=='IN_PROGRESS')return {result:{state:doc?.state||'MISSING',skipped:true},writes:[]};
  const bPath=batchPath(announcementId,batchIndex),b=get(bPath);
  N(b&&b.schemaVersion===SCHEMA_BATCH&&b.announcementId===announcementId,'RESOURCE_NOT_FOUND');
  if(b.state==='COMPLETED')return {result:{state:'COMPLETED',replay:true},writes:[]};
  if(b.state==='CANCELLED'||b.state==='BLOCKED')return {result:{state:b.state,skipped:true},writes:[]};

  // Revalidate control, live author authority (no automatic director transfer!), and identity.
  let ctrl,authorAuth,ctx;
  try{
   ctrl=readControl(get,now,true);
   authorAuth=authorizeActor(get,{uid:doc.owner,expiresAt:now+60000},now,{requireLive:true});
   N(authorAuth.canManage&&authorAuth.personId===doc.ownerPersonId&&authorAuth.primaryRoleKey===doc.ownerRoleKey,'ACCESS_REVOKED');
   ctx=resolveIdentity(get,now);
   N(ctx.fingerprint===doc.identityFingerprint,'REVISION_CONFLICT');
  }catch(e){
   const code=['PILOT_DISABLED','ACCESS_REVOKED','AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','REVISION_CONFLICT'].includes(e.code)?e.code:'ACCESS_REVOKED';
   if(code==='PILOT_DISABLED')return {result:{state:'PAUSED_CONTROL_DISABLED',code},writes:[]};
   const nextBatch={...b,state:'BLOCKED',blockReason:code,updatedAt:now};
   const hasDone=(doc.summary?.completedBatches||0)>0;
   const nextDoc={...doc,state:hasDone?'PARTIALLY_COMPLETED_BLOCKED':'BLOCKED',blockReason:code};
   delete nextDoc.communicationDue;
   return {result:{state:nextDoc.state,code},writes:[row(bPath,nextBatch),...versionWrites(aPath,nextDoc,'SCHEDULER',now)]};
  }

  const evalRes=resolveAudienceEvaluation(get,ctrl,doc.input.audiences,doc.input.category,doc.input.content.channels,now,b.personIds);
  const renderedByType={};
  const renderedFor=pid=>{
   const mType=evalRes.recipientStates?.[pid]||'MEMBRO_INGRESSANTE';
   if(!renderedByType[mType]){
    const typedCtx=resolveIdentity(get,now,mType);
    renderedByType[mType]=renderMessage(get,doc.input.content,now,{identityCtx:typedCtx});
   }
   return renderedByType[mType];
  };
  const opId=doc.executionOperationId;
  // Prefetch notification docs and indexes for all portal targets in 1 round.
  for(const pid of evalRes.portalTargets){
   get('memberNotificationIndexes/'+pid);
   get('memberNotifications/'+C.hash({personId:pid,operationId:opId}).slice(0,32));
  }
  const writes=[];
  let portalCount=0,emailCount=0;
  for(const pid of evalRes.portalTargets){
   const rMsg=renderedFor(pid);
   const del=V1.delivery(get,{personId:pid,operationId:opId,event:'SYSTEM_ANNOUNCEMENT',title:rMsg.portal.title,body:rMsg.portal.body,targetRoute:'/app/minha-situacao',category:doc.input.category,metadata:{announcementId:doc.id}},now);
   writes.push(...del.writes);
   if(!del.replay)portalCount++;
  }
  for(const et of evalRes.emailTargets){
   const rPath=receiptPath(opId,et.personId,'SIMULATED_EMAIL');
   if(!get(rPath)){
    const rMsg=renderedFor(et.personId);
    writes.push(row(rPath,{schemaVersion:SCHEMA_RECEIPT,announcementId:doc.id,executionOperationId:opId,personId:et.personId,channel:'SIMULATED_EMAIL',mode:'DRY_RUN',sent:false,recipientDigest:C.hash(et.email),contentDigest:C.hash(rMsg.email),identityRevision:ctx.revision,completedAt:now}));
    emailCount++;
   }
  }
  const nextBatch={...b,state:'COMPLETED',portalDelivered:portalCount,emailSimulated:emailCount,exclusions:evalRes.exclusions,completedAt:now,updatedAt:now};
  writes.push(row(bPath,nextBatch));

  const prev=doc.summary||{};
  const nextSummary={
   ...prev,
   portalDelivered:(prev.portalDelivered||0)+portalCount,
   emailSimulated:(prev.emailSimulated||0)+emailCount,
   excluded:(prev.excluded||0)+evalRes.exclusions.ineligibleState+evalRes.exclusions.optOutOrCategory+evalRes.exclusions.channelDisabled+evalRes.exclusions.missingEmail,
   optOutOrCategory:(prev.optOutOrCategory||0)+evalRes.exclusions.optOutOrCategory,
   channelDisabled:(prev.channelDisabled||0)+evalRes.exclusions.channelDisabled,
   missingEmail:(prev.missingEmail||0)+evalRes.exclusions.missingEmail,
   ineligibleState:(prev.ineligibleState||0)+evalRes.exclusions.ineligibleState,
   completedBatches:(prev.completedBatches||0)+1,
   totalBatches:prev.totalBatches||doc.totalBatches||1
  };
  let nextDoc={...doc,summary:nextSummary};
  if(nextSummary.completedBatches>=nextSummary.totalBatches){
   nextDoc.state=(nextSummary.portalDelivered+nextSummary.emailSimulated)===0?'COMPLETED_NO_RECIPIENTS':'COMPLETED';
   nextDoc.completedAt=now;
   delete nextDoc.communicationDue;
   for(const aud of doc.input.audiences){
    const sIdx='communicationSentIndexes/'+aud;
    const prevFirst=get(sIdx)?.first||null;
    nextDoc['previousSent_'+aud]=prevFirst;
    writes.push(row(sIdx,{first:doc.id}));
   }
  }
  writes.push(...versionWrites(aPath,nextDoc,'SCHEDULER',now));
  return {result:{state:nextDoc.state,batchIndex,portalDelivered:portalCount,emailSimulated:emailCount,exclusions:evalRes.exclusions},writes};
 }

 function prepareExecution(get,announcementId,now){
  const aPath=messagePath(announcementId),doc=get(aPath);
  if(!doc||!['SCHEDULED','IN_PROGRESS'].includes(doc.state))return {result:{state:doc?.state||'MISSING',ready:false},writes:[]};
  if(doc.state==='IN_PROGRESS'&&doc.totalBatches>0)return {result:{state:'IN_PROGRESS',ready:true,totalBatches:doc.totalBatches,executionMode:doc.summary?.executionMode||'BATCHED'},writes:[]};
  if(doc.state==='SCHEDULED'&&doc.communicationDue>now)return {result:{state:'SCHEDULED',ready:false},writes:[]};

  // Revalidate control, author authority (NO automatic transfer on director change), identity.
  let ctrl,authorAuth,ctx;
  try{
   ctrl=readControl(get,now,true);
   authorAuth=authorizeActor(get,{uid:doc.owner,expiresAt:now+60000},now,{requireLive:true});
   N(authorAuth.canManage&&authorAuth.personId===doc.ownerPersonId&&authorAuth.primaryRoleKey===doc.ownerRoleKey,'ACCESS_REVOKED');
   ctx=resolveIdentity(get,now);
   N(ctx.fingerprint===doc.identityFingerprint,'REVISION_CONFLICT');
  }catch(e){
   const code=['PILOT_DISABLED','ACCESS_REVOKED','AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','REVISION_CONFLICT'].includes(e.code)?e.code:'ACCESS_REVOKED';
   if(code==='PILOT_DISABLED'){
    if(doc.state==='SCHEDULED'&&doc.pausedControlDisabled!==true){
     return {result:{state:'PAUSED_CONTROL_DISABLED',ready:false,code},writes:versionWrites(aPath,{...doc,pausedControlDisabled:true},'SCHEDULER',now)};
    }
    return {result:{state:'PAUSED_CONTROL_DISABLED',ready:false,alreadyMarked:doc.pausedControlDisabled===true,code},writes:[]};
   }
   const nextDoc={...doc,state:'BLOCKED',blockReason:code};
   delete nextDoc.communicationDue;
   return {result:{state:'BLOCKED',ready:false,code},writes:versionWrites(aPath,nextDoc,'SCHEDULER',now)};
  }

  // Prevent silent retroactive firing of scheduled announcements that were missed while control was disabled or overdue (>15 min).
  const MISSED_SCHEDULE_GRACE_MS=15*60*1000;
  const dueMs=typeof doc.communicationDue==='number'?doc.communicationDue:null;
  const missedDuringPause=doc.state==='SCHEDULED'&&(
   doc.pausedControlDisabled===true||
   (dueMs!==null&&now-dueMs>MISSED_SCHEDULE_GRACE_MS)||
   (dueMs!==null&&Number.isSafeInteger(ctrl.startsAt)&&ctrl.startsAt!==doc.scheduledControlStartsAt&&dueMs<ctrl.startsAt)||
   (dueMs!==null&&Number.isSafeInteger(ctrl.resumedAt)&&dueMs<=ctrl.resumedAt)||
   (Number.isSafeInteger(doc.scheduledControlEpoch)&&ctrl.epoch>doc.scheduledControlEpoch)
  );
  if(missedDuringPause){
   const nextDoc={...doc,state:'BLOCKED',blockReason:'SCHEDULE_MISSED_NO_RETROACTIVE_SEND'};
   delete nextDoc.communicationDue;
   return {result:{state:'BLOCKED',ready:false,code:'SCHEDULE_MISSED_NO_RETROACTIVE_SEND'},writes:versionWrites(aPath,nextDoc,'SCHEDULER',now)};
  }

  const snapshotIds=Array.isArray(doc.snapshotCandidatePersonIds)?doc.snapshotCandidatePersonIds:[];
  const {legacyV1,types}=inspectIndexVersions(get,snapshotIds);
  // Partition adaptively so EVERY batch fits safely inside Store's 720-doc / 400-write / 120-round budgets.
  const canSingleTx=snapshotIds.length<=32&&legacyV1<=4;
  const batches=[];
  if(canSingleTx){
   batches.push(snapshotIds);
  }else{
   let current=[],curV1=0,curV2=0;
   for(const pid of snapshotIds){
    const isV1=types[pid]==='v1';
    const nextV1=curV1+(isV1?1:0),nextV2=curV2+(isV1?0:1);
    const estCost=nextV1*105+nextV2*8;
    if(current.length>0&&(nextV1>4||nextV2>20||estCost>460)){
     batches.push(current);current=[];curV1=0;curV2=0;
    }
    current.push(pid);if(isV1)curV1++;else curV2++;
   }
   if(current.length)batches.push(current);
   if(!batches.length)batches.push([]);
  }
  const writes=[];
  for(let i=0;i<batches.length;i++){
   writes.push(row(batchPath(announcementId,i),{schemaVersion:SCHEMA_BATCH,announcementId,batchIndex:i,personIds:batches[i],state:'PENDING',createdAt:now,updatedAt:now}));
  }
  const executionMode=canSingleTx?'SINGLE_TX':'BATCHED';
  const nextDoc={...doc,state:'IN_PROGRESS',totalBatches:batches.length,summary:{portalDelivered:0,emailSimulated:0,excluded:0,optOutOrCategory:0,channelDisabled:0,missingEmail:0,ineligibleState:0,totalBatches:batches.length,completedBatches:0,executionMode,legacyV1Count:legacyV1}};
  writes.push(...versionWrites(aPath,nextDoc,'SCHEDULER',now));
  return {result:{state:'IN_PROGRESS',ready:true,totalBatches:batches.length,executionMode,legacyV1Count:legacyV1},writes};
 }

 return {
  CONTROL,
  SCHEMA_CONTROL,
  CAPS:{CAP_MANAGE,CAP_TECH,CAP_INST,CAP_DRAFT_DELEGATED},
  CATEGORY_LABELS,
  AUDIENCE_LABELS,
  CATALOG_META,
  readControl,
  authorizeActor,
  routeAccess,
  resolveIdentity,
  resolveAudienceEvaluation,
  query,
  command,
  capture,
  automatic,
  prepareExecution,
  deliverBatch
 };
}
