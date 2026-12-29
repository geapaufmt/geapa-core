// Existing jobOutbox and Mail Hub renderer; DEV delivery is an explicit dry-run.
// This adapter neither reads Sheets nor sends Gmail. Canonical changes commit
// independently of delivery, and the outbox is replayed by its command key.
function f4MemberNotifications_(){
 const C=f4Core_(),N=C.need,K=f4MemberCommandCatalog_();
 const messages={
  ENROLLMENT_REGISTERED:['Novo pré-cadastro de membro','Um pré-cadastro está disponível para conferência da Presidência.','/admin/membros'],
  ENROLLMENT_INVITATION:['Convite de ingresso no GEAPA','Há um convite para completar seu cadastro no GEAPA. Acesse o Portal para aceitar ou recusar. O convite não ativa seu vínculo.','/ingresso'],
  ENROLLMENT_ACCEPTED:['Convite aceito — cadastro pendente','Seu aceite foi registrado. Complete os dados obrigatórios e registre a ciência das normas para confirmar o ingresso.','/ingresso'],
  ENROLLMENT_DECLINED:['Recusa de convite registrada','Sua decisão foi registrada. Nenhum vínculo foi ativado.','/ingresso'],
  ENROLLMENT_COMPLETED:['Ingresso confirmado','Seu cadastro foi concluído e o vínculo foi ativado. Consulte sua situação no Portal.','/app/minha-situacao'],
  ENROLLMENT_ACTIVATED_PRESIDENCY:['Novo membro integrado ao GEAPA','Um novo membro concluiu o ingresso e teve o vínculo institucional ativado no Portal.','/admin/membros'],
  VOLUNTARY_RECEIVED:['Solicitação recebida','Sua solicitação foi registrada e aguarda análise humana. O protocolo não altera seu vínculo.','/app/meu-vinculo'],
  VOLUNTARY_DECIDED:['Solicitação atualizada','A análise de sua solicitação foi registrada. Consulte a decisão e as datas aplicáveis no Portal.','/app/meu-vinculo'],
  VOLUNTARY_EXIT:['Desligamento voluntário registrado','A decisão humana sobre o desligamento foi registrada. Consulte a data de efeito e o histórico da solicitação no Portal.','/app/meu-vinculo'],
  VOLUNTARY_SUSPENSION:['Suspensão voluntária registrada','A decisão de suspensão temporária foi registrada. Consulte o período e o histórico no Portal.','/app/meu-vinculo'],
  VOLUNTARY_RETURN:['Retorno de suspensão registrado','O retorno da suspensão foi registrado no seu vínculo.','/app/meu-vinculo'],
  PROFILE_CORRECTION_COMPLEMENT_REQUESTED:['Complemento solicitado em correção cadastral','A administração solicitou informações complementares na sua solicitação cadastral. Acesse Meu Perfil para responder.','/app/meu-perfil'],
  PROFILE_CORRECTION_APPLIED:['Solicitação de correção cadastral deferida','Sua solicitação de correção cadastral foi analisada e aplicada. Consulte o histórico atualizado em Meu Perfil.','/app/meu-perfil'],
  PROFILE_CORRECTION_REJECTED:['Solicitação de correção cadastral indeferida','A análise da sua solicitação cadastral foi registrada. Consulte o motivo público no histórico em Meu Perfil.','/app/meu-perfil'],
  SYNTHETIC_TEST:['Notificação de ensaio sintético','Evento sintético gerado para validação da Central de Notificações.','/app/minha-situacao'],
  SYSTEM_ANNOUNCEMENT:['Comunicado institucional','Aviso institucional do GEAPA aos membros.','/app/minha-situacao'],
  NORM_CONFERENCE_SUBMITTED:['Norma submetida à conferência','Uma atualização de instrumento normativo foi submetida à conferência administrativa da Diretoria.','/admin/gestao-institucional/norms'],
  NORM_CONFERENCE_CONTESTED:['Contestação em atualização normativa','Uma atualização normativa em conferência recebeu contestação e teve sua publicação suspensa.','/admin/gestao-institucional/norms'],
  NORM_CONFERENCE_RESOLVED:['Contestação resolvida — nova conferência','Uma contestação foi resolvida e um novo prazo de conferência administrativa foi iniciado.','/admin/gestao-institucional/norms'],
  NORM_PUBLISHED_DIRECTOR:['Atualização normativa publicada','Uma atualização normativa foi consolidada e publicada automaticamente após a conferência.','/admin/gestao-institucional/norms'],
  NORM_PUBLISHED_MEMBER:['Nova atualização normativa publicada','Uma alteração normativa relevante foi publicada no Portal. Consulte o resumo e registre sua ciência.','/documentos'],
  ACTIVITY_RECTIFICATION_PROPOSED:['Proposta de retificação de atividade','Uma proposta de retificação Nível 3 aguarda decisão da Presidência.','/admin/atividades'],
  ACTIVITY_RECTIFICATION_APPROVED:['Retificação de atividade aprovada','Sua proposta de retificação Nível 3 foi aprovada e aplicada pela Presidência.','/admin/atividades'],
  ACTIVITY_RECTIFICATION_REJECTED:['Retificação de atividade indeferida','Sua proposta de retificação Nível 3 foi indeferida pela Presidência.','/admin/atividades'],
  ACTIVITY_RECTIFICATION_REVOKED:['Proposta de retificação revogada','Uma proposta de retificação Nível 3 foi revogada antes da decisão.','/admin/atividades'],
  MINUTE_SIGNATURE_PENDING:['Assinatura de ata pendente','Uma ata encaminhada para conferência aguarda sua assinatura eletrônica interna.','/admin/gestao-institucional/governance'],
  MINUTE_ACK_PENDING:['Ciência de ata pendente','Uma ata encaminhada para conferência aguarda o registro da sua ciência como ausente.','/admin/gestao-institucional/governance'],
  MINUTE_ACK_DEADLINE_STARTED:['Prazo para ciência iniciado','Todos os presentes assinaram a ata. O prazo operacional para ciência dos ausentes foi iniciado.','/admin/gestao-institucional/governance'],
  MINUTE_ACK_DEADLINE_APPROACHING:['Prazo de ciência próximo do vencimento','O prazo para registrar ciência nesta ata vence em breve. Após o vencimento, o arquivamento automático poderá ocorrer sem ciência fictícia.','/admin/gestao-institucional/governance'],
  MINUTE_NEW_VERSION_PENDING:['Nova versão de ata aguardando conferência','Uma nova versão da ata foi registrada e exige nova manifestação dos integrantes.','/admin/gestao-institucional/governance'],
  MINUTE_CORRECTION_REQUESTED:['Correção solicitada em ata','Uma solicitação de correção suspendeu a conferência da ata até revisão do texto.','/admin/gestao-institucional/governance'],
  MINUTE_MANIFESTATIONS_COMPLETE:['Manifestações da ata concluídas','Todas as assinaturas e ciências exigidas para esta versão foram registradas. A ata está pronta para arquivamento.','/admin/gestao-institucional/governance'],
  MINUTE_AUTO_ARCHIVED:['Ata arquivada automaticamente','O prazo operacional de ciência foi encerrado e a ata foi arquivada automaticamente pelo sistema.','/admin/gestao-institucional/governance'],
  MINUTE_AUTO_ARCHIVE_FAILED:['Falha no arquivamento automático de ata','O sistema encontrou um impedimento operacional ao arquivar automaticamente uma ata vencida. Verifique a composição e as pendências.','/admin/gestao-institucional/governance']
 };
 function policy(get){const p=get('memberOperationalConfig/notifications');N(p?.schemaVersion==='member-notification-policy-v1'&&p.enabled===true&&p.mode==='DRY_RUN'&&p.projectId===f4ExecutionEnvironment_().project&&p.environment===f4ExecutionEnvironment_().environment&&C.rev(p.revision)&&p.revision>0&&C.id(p.approvalRef),'ACCESS_REVOKED');return p;}
 function presidencyNoticeId(enrollmentId){
  return C.hash({kind:'ENROLLMENT_ACTIVATED_PRESIDENCY',linkId:'V_'+enrollmentId}).slice(0,32);
 }
 function presidencyNoticeReadId(noticeId,personId){
  return C.hash({kind:'INSTITUTIONAL_ENROLLMENT_NOTICE_READ',noticeId,personId}).slice(0,32);
 }
 function formatCivilDateBr(iso){
  return typeof iso==='string'&&/^(\d{4})-(\d{2})-(\d{2})$/.test(iso)?iso.slice(8,10)+'/'+iso.slice(5,7)+'/'+iso.slice(0,4):String(iso||'');
 }
 function safeNoticeMemberLabel(get,personId,changes){
  const fromChange=(changes||[]).find(c=>c.path==='memberIdentities/'+personId&&c.data)?.data;
  const idDoc=fromChange||get('memberIdentities/'+personId);
  const rawLabel=typeof f4MemberNames_==='function'&&idDoc?.displayName?f4MemberNames_().everydayLabel(get,personId,idDoc.displayName):(idDoc?.displayName||'Novo membro');
  const label=String(rawLabel||'Novo membro').replace(/\s+/g,' ').trim().slice(0,80)||'Novo membro';
  const code=typeof idDoc?.institutionalCode==='string'&&/^GEAPA-\d{6}$/.test(idDoc.institutionalCode)?idDoc.institutionalCode:null;
  return {label,code};
 }
 function validateNoticeIndex(raw){
  if(!raw)return {schemaVersion:'institutional-enrollment-notice-index-v1',id:'active',revision:0,noticeIds:[],updatedAt:0};
  N(raw.schemaVersion==='institutional-enrollment-notice-index-v1'&&raw.id==='active'&&C.rev(raw.revision)&&Array.isArray(raw.noticeIds)&&raw.noticeIds.length<=50&&raw.noticeIds.every(C.op),'SCHEMA_INVALID');
  return raw;
 }
 function buildInstitutionalPresidencyNotice(get,enrollmentId,personId,sourceOperationId,linkData,changes,now){
  const noticeId=presidencyNoticeId(enrollmentId);
  const existing=get('institutionalEnrollmentNotices/'+noticeId);
  const idx=validateNoticeIndex(get('institutionalEnrollmentNoticeIndex/active'));
  if(existing){
   return {noticeId,replay:true,notice:existing,writes:[]};
  }
  const {label,code}=safeNoticeMemberLabel(get,personId,changes);
  const categoryLabel=linkData?.type==='MEMBRO_EFETIVO'?'Membro Efetivo':'Membro Ingressante';
  const dateBr=formatCivilDateBr(linkData?.startDate||'');
  const body=(label+(code?' ('+code+')':'')+' · '+categoryLabel+(dateBr?' · vínculo ativo desde '+dateBr:'')+'. Aviso informativo.').slice(0,300);
  const notice={
   schemaVersion:'institutional-enrollment-notice-v1',
   id:noticeId,
   enrollmentId,
   linkId:'V_'+enrollmentId,
   personId,
   sourceOperationId,
   event:'ENROLLMENT_ACTIVATED_PRESIDENCY',
   title:'Novo membro integrado ao GEAPA',
   body,
   targetRoute:'admin-membros',
   createdAt:now,
   active:true
  };
  const nextIds=[noticeId,...idx.noticeIds.filter(x=>x!==noticeId)].slice(0,50);
  const nextIdx={
   schemaVersion:'institutional-enrollment-notice-index-v1',
   id:'active',
   revision:idx.revision+1,
   noticeIds:nextIds,
   updatedAt:now
  };
  return {
   noticeId,
   replay:false,
   notice,
   writes:[
    {path:'institutionalEnrollmentNotices/'+noticeId,data:notice,kind:'set'},
    {path:'institutionalEnrollmentNoticeIndex/active',data:nextIdx,kind:'set'}
   ]
  };
 }
 function planInstitutionalPresidencyNotice(get,r,changes,now){
  if(!f4MemberEnrollmentCommands_().is(r)||r.payload.action!=='COMPLETE')return null;
  const linkPath='memberLinks/V_'+r.target.enrollmentId;
  const linkWrite=(changes||[]).find(c=>c.path===linkPath&&c.data&&c.data.idPessoa===r.target.personId&&c.data.endDate===null);
  if(!linkWrite)return null;
  return buildInstitutionalPresidencyNotice(get,r.target.enrollmentId,r.target.personId,r.operationId,linkWrite.data,changes,now);
 }
 function isCurrentPresidencyHolder(get,personId,now,config){
  if(typeof f4PresidentialAuthority_!=='function')return false;
  const res=f4PresidentialAuthority_().resolve(get,personId,null,now,{config:config||null,allowQuery:Boolean(config)});
  return Boolean(res&&res.authorized===true&&['PRESIDENTE','VICE_PRESIDENTE_SUBSTITUICAO','VICE_PRESIDENTE_VACANCIA'].includes(res.kind));
 }
 function presidencyEnrollmentNotices(get,personId,now,config){
  if(!isCurrentPresidencyHolder(get,personId,now,config))return [];
  const rawIdx=get('institutionalEnrollmentNoticeIndex/active');
  if(!rawIdx||rawIdx.schemaVersion!=='institutional-enrollment-notice-index-v1'||!Array.isArray(rawIdx.noticeIds)||!rawIdx.noticeIds.length)return [];
  const out=[];
  for(const nid of rawIdx.noticeIds.slice(0,50)){
   if(!C.op(nid))continue;
   const notice=get('institutionalEnrollmentNotices/'+nid);
   if(!notice||notice.schemaVersion!=='institutional-enrollment-notice-v1'||notice.active!==true||notice.id!==nid)continue;
   const readDoc=get('institutionalEnrollmentNoticeReads/'+presidencyNoticeReadId(notice.id,personId));
   const isRead=Boolean(readDoc&&readDoc.schemaVersion==='institutional-enrollment-notice-read-v1'&&readDoc.personId===personId&&readDoc.noticeId===notice.id);
   out.push({
    id:notice.id,
    title:notice.title,
    body:notice.body,
    event:notice.event||'ENROLLMENT_ACTIVATED_PRESIDENCY',
    read:isRead,
    readAt:isRead&&Number.isSafeInteger(readDoc.at)?readDoc.at:null,
    createdAt:notice.createdAt,
    targetRoute:destination(notice.targetRoute||'/admin/membros')||'admin-membros',
    metadata:null
   });
  }
  return out;
 }
 function reconcileInstitutionalPresidencyNotice(tx,config,identity,enrollmentId,now){
  C.destination(config);
  N(C.op(enrollmentId)&&identity&&Number.isSafeInteger(now)&&now<identity.expiresAt,'COMMAND_PAYLOAD_INVALID');
  const get=p=>tx.get(p).data();
  const isDevAdmin=typeof f4DevAdmin_==='function'&&Boolean(f4DevAdmin_().profile(get,identity.uid,now));
  let authorized=isDevAdmin;
  if(!authorized&&typeof f4MemberAuthz_==='function'){
   const a=f4MemberAuthz_().identify(get,identity.uid,now);
   authorized=(a.derived.currentDirectors||[]).some(f=>['PRESIDENCIA','RECURSOS_HUMANOS'].includes(f.scopeKey));
  }
  N(authorized,'ACCESS_REVOKED');
  const enrollment=get('memberEnrollments/'+enrollmentId);
  N(enrollment&&enrollment.status==='COMPLETED'&&C.id(enrollment.personId),'RESOURCE_NOT_FOUND');
  const link=get('memberLinks/V_'+enrollmentId);
  N(link&&link.idPessoa===enrollment.personId&&link.endDate===null,'RECONCILIATION_REQUIRED');
  const noticeId=presidencyNoticeId(enrollmentId);
  const existing=get('institutionalEnrollmentNotices/'+noticeId);
  const idx=validateNoticeIndex(get('institutionalEnrollmentNoticeIndex/active'));
  if(existing&&idx.noticeIds.includes(noticeId)){
   return {noticeId,state:'ALREADY_PRESENT',replay:true,recovered:false};
  }
  const sourceOpId=existing?.sourceOperationId||C.hash({kind:'RECON_PRES_SOURCE',enrollmentId}).slice(0,32);
  const auditPath='memberAudit/RECON_PRES_'+noticeId;
  const existingAudit=get(auditPath);
  const planned=!existing?buildInstitutionalPresidencyNotice(get,enrollmentId,enrollment.personId,sourceOpId,link,[],now):null;
  const nextIds=existing?[noticeId,...idx.noticeIds.filter(x=>x!==noticeId)].slice(0,50):null;
  // Stage all reads before the first write to satisfy Firestore transaction ordering.
  if(planned){
   for(const w of planned.writes)tx.set(w.path,w.data);
  }else{
   tx.set('institutionalEnrollmentNoticeIndex/active',{schemaVersion:'institutional-enrollment-notice-index-v1',id:'active',revision:idx.revision+1,noticeIds:nextIds,updatedAt:now});
  }
  if(!existingAudit){
   tx.set(auditPath,{schemaVersion:'institutional-enrollment-notice-reconciliation-v1',id:'RECON_PRES_'+noticeId,noticeId,enrollmentId,personId:enrollment.personId,actorUid:identity.uid,at:now,result:'RECOVERED'});
  }
  return {noticeId,state:'RECOVERED',replay:false,recovered:true};
 }
 function mergeNotificationItems(personalItems,presItems){
  const seen=new Set(),merged=[];
  for(const item of [...personalItems,...presItems]){
   if(!item||seen.has(item.id))continue;
   seen.add(item.id);merged.push(item);
  }
  merged.sort((a,b)=>(b.createdAt||0)-(a.createdAt||0)||String(a.id).localeCompare(String(b.id)));
  return merged.slice(0,capacity);
 }
 function event(r,changes){
  if(f4MemberEnrollmentCommands_().is(r))return {ACCEPT:'ENROLLMENT_ACCEPTED',DECLINE:'ENROLLMENT_DECLINED',COMPLETE:'ENROLLMENT_COMPLETED'}[r.payload.action]||null;
  if(r.commandType==='members.voluntary.submit')return 'VOLUNTARY_RECEIVED';
  if(r.commandType==='members.membership.voluntaryExit')return 'VOLUNTARY_EXIT';
  if(r.commandType==='members.voluntary.review'){
   if(!['APPROVE','RETURN','DENY','REQUEST_COMPLEMENT','CANCEL_ADMIN'].includes(r.payload.action))return null;
   return r.payload.requestKind==='SUSPENSAO_TEMPORARIA'&&['APPROVE','RETURN'].includes(r.payload.action)?r.payload.action==='RETURN'?'VOLUNTARY_RETURN':'VOLUNTARY_SUSPENSION':'VOLUNTARY_DECIDED';
  }
  if(r.commandType==='members.profile.correct'&&r.payload?.operation==='CORRECTION_REQUEST'){
   return {REQUEST_COMPLEMENT:'PROFILE_CORRECTION_COMPLEMENT_REQUESTED',APPLY:'PROFILE_CORRECTION_APPLIED',REJECT:'PROFILE_CORRECTION_REJECTED'}[r.payload.action]||null;
  }
  return null;
 }
 function plan(get,r,changes){
  const kind=event(r,changes);if(!kind)return null;
  const configured=get('memberOperationalConfig/notifications');if(!configured||configured.enabled===false)return null;
  const p=policy(get),request=changes.find(c=>c.path.startsWith('memberVoluntaryRequests/')||c.path.startsWith('memberProfileCorrections/'))?.data;
  return {schemaVersion:'member-notification-outbox-v1',operationId:r.operationId,commandType:r.commandType,kind:'MEMBERS_NOTIFICATION',event:kind,state:'PENDING',idempotencyKey:r.operationId,attempts:0,personId:r.target.personId,enrollmentId:r.target.enrollmentId||null,requestId:request?.id||null,policyRevision:p.revision,projectId:p.projectId,environment:p.environment,mode:p.mode,sourceDigest:r.digest};
 }
 function planPresidencyNotice(get,r,changes){
  if(!f4MemberEnrollmentCommands_().is(r)||r.payload.action!=='COMPLETE')return null;
  const linkPath='memberLinks/V_'+r.target.enrollmentId;
  const linkWrite=(changes||[]).find(c=>c.path===linkPath&&c.data&&c.data.idPessoa===r.target.personId&&c.data.endDate===null);
  if(!linkWrite)return null;
  const configured=get('memberOperationalConfig/notifications');if(!configured||configured.enabled===false)return null;
  const p=policy(get),noticeId=presidencyNoticeId(r.target.enrollmentId);
  return {schemaVersion:'member-notification-outbox-v1',id:noticeId,operationId:noticeId,sourceOperationId:r.operationId,linkId:'V_'+r.target.enrollmentId,commandType:r.commandType,kind:'MEMBERS_NOTIFICATION',event:'ENROLLMENT_ACTIVATED_PRESIDENCY',state:'PENDING',idempotencyKey:noticeId,attempts:0,personId:r.target.personId,enrollmentId:r.target.enrollmentId,policyRevision:p.revision,projectId:p.projectId,environment:p.environment,mode:p.mode,sourceDigest:r.digest};
 }
 function source(get,id){
  const o=get('jobOutbox/'+id),srcId=o?.sourceOperationId||id,r=get('commandRequests/'+srcId),l=get('commandLedger/'+srcId),audit=get('memberAudit/'+srcId);
  N(o?.kind==='MEMBERS_NOTIFICATION'&&o.schemaVersion==='member-notification-outbox-v1'&&o.operationId===id&&o.idempotencyKey===id&&o.environment===f4ExecutionEnvironment_().environment&&o.projectId===f4ExecutionEnvironment_().project&&o.mode==='DRY_RUN'&&messages[o.event],'COMMAND_PAYLOAD_INVALID');
  N(r?.operationId===srcId&&r.digest===o.sourceDigest&&r.target.personId===o.personId&&l?.state==='COMPLETED'&&l.digest===r.digest&&audit?.digest===r.digest,'RECONCILIATION_REQUIRED');
  if(o.event==='ENROLLMENT_ACTIVATED_PRESIDENCY'){
   N(f4MemberEnrollmentCommands_().is(r)&&r.payload.action==='COMPLETE'&&o.enrollmentId===r.target.enrollmentId&&o.linkId==='V_'+o.enrollmentId&&id===presidencyNoticeId(o.enrollmentId),'RECONCILIATION_REQUIRED');
   const link=get('memberLinks/'+o.linkId);
   N(link&&link.idPessoa===o.personId&&link.endDate===null,'RECONCILIATION_REQUIRED');
   const recipient=policy(get).presidencyEmail;
   N(typeof recipient==='string'&&/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(recipient),'UNRESOLVED_DEPENDENCY');
   return {outbox:o,recipient};
  }
  if(o.event==='ENROLLMENT_INVITATION')N(r.commandType==='members.ingress.execute'&&r.payload.operation==='MANAGE_INVITATION'&&['SEND','RESEND'].includes(r.payload.action)&&r.payload.enrollmentId===o.enrollmentId,'RECONCILIATION_REQUIRED');
  else N(event(r,[])===o.event,'RECONCILIATION_REQUIRED');
  if(o.event==='ENROLLMENT_REGISTERED'){
   const recipient=policy(get).presidencyEmail;
   N(typeof recipient==='string'&&/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(recipient),'UNRESOLVED_DEPENDENCY');
   return {outbox:o,recipient};
  }
  if(o.enrollmentId){const e=f4MemberEnrollmentContract_().validate(get('memberEnrollments/'+o.enrollmentId));N(e.personId===o.personId,'AUTH_BINDING_INVALID');if(e.schemaVersion==='member-enrollment-v2-redacted')return {outbox:o,recipient:null,superseded:true};const superseded=o.event==='ENROLLMENT_INVITATION'&&e.status!=='INVITED'||o.event==='ENROLLMENT_ACCEPTED'&&e.status!=='ACCEPTED';return {outbox:o,recipient:e.registration.email,superseded};}
  const h=get('memberAggregateHeads/'+o.personId);N(h?.id===o.personId&&Array.isArray(h.paths),'AUTH_BINDING_INVALID');
  const addresses=[...new Set(h.paths.filter(p=>p.startsWith('memberIdentifiers/')).map(get).filter(v=>v?.idPessoa===o.personId&&v.active&&v.kind==='EMAIL').map(v=>v.value))];
  N(addresses.length===1,'RECONCILIATION_REQUIRED');return {outbox:o,recipient:addresses[0]};
 }
 function brand(get){
  const resolved=typeof f4InstitutionalRegistry_==='function'?f4InstitutionalRegistry_().mailBrandValues(get):get('memberOperationalConfig/mailBrand');
  N(resolved?.schemaVersion==='member-mail-brand-v1'&&C.rev(resolved.revision)&&resolved.revision>0&&C.id(resolved.approvalRef),'SCHEMA_INVALID');
  const b=resolved.values;
  N(b&&['orgName','shortName','quote'].every(k=>typeof b[k]==='string'&&b[k].trim().length>0&&b[k].length<=500),'SCHEMA_INVALID');
  N(['officialEmail','universityName','universityShortName','instituteName','instituteShortName','courseName'].every(k=>typeof b[k]==='string'&&b[k].length<=200)&&['greenColor','brownColor','blackColor'].every(k=>/^#[0-9a-f]{6}$/i.test(b[k])),'SCHEMA_INVALID');
  return resolved;
 }
 function message(id){return Object.hasOwn(messages,id)?messages[id]:null;}
 function welcomeContext(get,personId,membershipType,now){
  const rawDoc=get('institutionalIdentity/current');
  const R=typeof f4InstitutionalRegistry_==='function'?f4InstitutionalRegistry_():null;
  const doc=rawDoc&&R?R.validate(JSON.parse(JSON.stringify(rawDoc))):null;
  const pub=(doc&&R)?R.projectPublic(get,doc,now):get('publicInstitutional/current');
  const portalUrl='https://geapa-convergencia-dev.web.app/#/app/minha-situacao';
  const normsUrl='https://geapa-convergencia-dev.web.app/#/documentos';
  const guidance=membershipType==='MEMBRO_EFETIVO'
   ?'Você integra o GEAPA como Membro Efetivo, com direitos plenos de participação, apresentação de temas e exercício de funções nos termos do Regimento Interno vigente.'
   :'Você ingressa como Membro Ingressante. Acompanhe suas atividades, prazos e orientações de integração no Portal para futura efetivação conforme o Regimento Interno vigente.';
  const publicChannels=(pub?.channels||[]).filter(c=>c.purpose==='PRINCIPAL_CONTACT'||c.purpose==='PUBLIC_SOCIAL'||c.purpose==='PUBLIC_SITE').map(c=>({label:c.label,value:c.value,purpose:c.purpose}));
  const whatsappChannels=doc&&R&&membershipType?['WHATSAPP_GENERAL_GROUP','WHATSAPP_MEMBERS_GROUP'].flatMap(purpose=>R.resolveByPurpose(doc,purpose,{visibility:['MEMBERS'],membershipType,forCommunications:true,all:true})).map(c=>({label:c.label,value:c.value,purpose:c.purpose})):[];
  return {
   personId,membershipType:membershipType||null,portalUrl,normsUrl,guidance,
   orgName:doc?.identity?.officialName||pub?.identity?.officialName||'Grupo de Estudos e Apoio à Produção Agrícola',
   shortName:doc?.identity?.officialAcronym||pub?.identity?.officialAcronym||'GEAPA',
   slogan:doc?.identity?.slogan||pub?.identity?.slogan||'',
   publicChannels,whatsappChannels
  };
 }
 function render(get,id){
  const {outbox:o,recipient,superseded}=source(get,id),p=policy(get);N(p.revision===o.policyRevision,'REVISION_CONFLICT');
  if(superseded)return {recipient,policyRevision:p.revision,suppressed:true,reason:'ENROLLMENT_STATE_CHANGED'};
  const mailBrand=brand(get),b=mailBrand.values;
  const [subject,text,route]=messages[o.event],url='https://geapa-convergencia-dev.web.app/#'+route;
  let rendered;
  if(o.event==='ENROLLMENT_ACTIVATED_PRESIDENCY'&&o.enrollmentId){
   const link=get('memberLinks/'+o.linkId);
   const identityDoc=get('memberIdentities/'+o.personId);
   const safeLabel=typeof f4MemberNames_==='function'&&identityDoc?.displayName?f4MemberNames_().everydayLabel(get,o.personId,identityDoc.displayName):(identityDoc?.displayName||'Novo membro');
   const code=identityDoc?.institutionalCode||null;
   const categoryLabel=link?.type==='MEMBRO_EFETIVO'?'Membro Efetivo':'Membro Ingressante';
   const items=[
    {label:'Membro',value:safeLabel+(code?' ('+code+')':'')},
    {label:'Categoria',value:categoryLabel},
    {label:'Início do vínculo ativo',value:link?.startDate||''}
   ];
   rendered=coreMailRenderEmailTemplate_('GEAPA_OPERACIONAL','[DEV — SIMULAÇÃO] '+subject,{
    eyebrow:'Aviso informativo — sem pendência de ação',
    title:'Novo membro integrado ao GEAPA',
    subtitle:'Ingresso ordinário concluído com vínculo ativo',
    introText:'Este é um aviso exclusivamente informativo. Nenhuma aprovação, despacho, ciência formal ou resposta da Presidência é exigida.',
    blocks:[{title:'Resumo mínimo do vínculo',items}],
    cta:{label:'Consultar membros no Portal DEV',url},
    footerNote:'Mensagem informativa de teste. Nenhum e-mail foi enviado. Sem dados privados, documentos, CPF ou código acadêmico.'
   },b);
  }else if(o.event==='ENROLLMENT_COMPLETED'&&o.enrollmentId){
   const enrollment=f4MemberEnrollmentContract_().validate(get('memberEnrollments/'+o.enrollmentId));
   N(enrollment.personId===o.personId&&enrollment.status==='COMPLETED','ENROLLMENT_NOT_COMPLETED');
   const membershipType=enrollment.approval?.membershipType||'MEMBRO_INGRESSANTE';
   const wc=welcomeContext(get,o.personId,membershipType,Date.now());
   const blocks=[
    {title:'Orientações da categoria ('+(membershipType==='MEMBRO_EFETIVO'?'Membro Efetivo':'Membro Ingressante')+')',text:wc.guidance},
    {title:'Normas e acesso inicial',items:[
     {label:'Acesso ao Portal do Membro',value:wc.portalUrl},
     {label:'Regimento Interno e Normas vigentes',value:wc.normsUrl}
    ]}
   ];
   if(wc.whatsappChannels.length){
    blocks.push({title:'Grupos de comunicação para membros',items:wc.whatsappChannels.map(c=>({label:c.label,value:c.value}))});
   }
   if(wc.publicChannels.length){
    blocks.push({title:'Canais oficiais institucionais',items:wc.publicChannels.map(c=>({label:c.label,value:c.value}))});
   }
   rendered=coreMailRenderEmailTemplate_('GEAPA_OPERACIONAL','[DEV — SIMULAÇÃO] Boas-vindas ao '+wc.shortName,{
    eyebrow:'Boas-vindas institucionais',
    title:'Ingresso confirmado no '+wc.shortName,
    subtitle:wc.orgName,
    introText:text,
    blocks,
    cta:{label:'Acessar o Portal DEV',url:wc.portalUrl},
    footerNote:'Mensagem de teste. Nenhum e-mail foi enviado.'
   },b);
  }else{
   rendered=coreMailRenderEmailTemplate_(o.event==='ENROLLMENT_INVITATION'?'GEAPA_CONVITE':'GEAPA_OPERACIONAL','[DEV — SIMULAÇÃO] '+subject,{introText:text,cta:{label:'Acessar o Portal DEV',url},footerNote:'Mensagem de teste. Nenhum e-mail foi enviado.'},b);
  }
  N(typeof recipient==='string'&&/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(recipient),'SCHEMA_INVALID');
  return {recipient,rendered,policyRevision:p.revision,brandRevision:mailBrand.revision};
 }
 function consumer({config,identity,clock=Date.now}){
  N(config.projectId==='geapa-convergencia-dev'&&f4DevBoundary_().permit(config),'ACCESS_REVOKED');const db=f4Firestore_().connect(config);
  return {
   preview(id){
    N(C.op(id),'COMMAND_PAYLOAD_INVALID');
    return db.transaction(tx=>{
     const get=p=>tx.get(p).data(),now=clock();
     N(identity&&now<identity.expiresAt&&f4DevAdmin_().profile(get,identity.uid,now),'ACCESS_REVOKED');
     const v=render(get,id);
     return {operationId:id,recipient:v.recipient,rendered:v.rendered,policyRevision:v.policyRevision,brandRevision:v.brandRevision||null,suppressed:v.suppressed||false,mode:'DRY_RUN',isRealMail:false};
    });
   },
   run(id,options={}){
    N(C.op(id),'COMMAND_PAYLOAD_INVALID');
    return db.transaction(tx=>{
     const get=p=>tx.get(p).data(),now=clock();N(identity&&now<identity.expiresAt&&f4DevAdmin_().profile(get,identity.uid,now),'ACCESS_REVOKED');
     const {outbox:o}=source(get,id);policy(get);
     if(o.state==='COMPLETED'&&o.resolution==='LOCAL_SIMULATION_CONFIRMED_NO_RESEND'&&o.lastError?.mode==='DRY_RUN'&&o.lastError.sent===false){return {...o.lastError,state:'COMPLETED',resolution:o.resolution,replay:true};}
     if(o.state==='COMPLETED'){N(o.notificationReceipt?.mode==='DRY_RUN'&&o.notificationReceipt.sent===false,'RECONCILIATION_REQUIRED');return {...o.notificationReceipt,replay:true};}
     N(o.state==='PENDING'||(o.state==='RECONCILIATION_REQUIRED'&&options&&options.retry===true),'RECONCILIATION_REQUIRED');
     if(options&&options.simulateFailure){
      const failureReceipt={mode:'DRY_RUN',sent:false,operationId:id,event:o.event,actorUid:identity.uid,failedAt:now,channel:'SIMULATED_EMAIL',error:options.failureCode||'EXTERNAL_CHANNEL_FAILED',errorMessage:options.failureMessage||'Falha simulada no canal de entrega externa.'};
      tx.set('jobOutbox/'+id,{...o,state:'RECONCILIATION_REQUIRED',attempts:o.attempts+1,lastError:failureReceipt});
      tx.set('commandReconciliation/'+id,{active:true,reason:'EXTERNAL_CHANNEL_FAILED',idempotencyKey:id,at:now});
      return {...failureReceipt,state:'RECONCILIATION_REQUIRED',replay:false};
     }
     const v=render(get,id),receipt={mode:'DRY_RUN',sent:false,operationId:id,event:o.event,policyRevision:v.policyRevision,brandRevision:v.brandRevision||null,contentDigest:v.suppressed?null:C.hash(v.rendered),recipientDigest:C.hash({email:v.recipient}),actorUid:identity.uid,completedAt:now,channel:'SIMULATED_EMAIL',...(v.suppressed?{suppressed:true,reason:v.reason}:{})};
     tx.set('jobOutbox/'+id,{...o,state:'COMPLETED',attempts:o.attempts+1,notificationReceipt:receipt});
     const recon=get('commandReconciliation/'+id);
     if(recon&&recon.active===true)tx.set('commandReconciliation/'+id,{...recon,active:false,resolvedAt:now,resolvedByUid:identity.uid});
     return {...receipt,replay:false};
    });
   }
  };
 }
 function record(v){
  C.exact(v,['schemaVersion','id','personId','revision','event','title','body','targetRoute','category','read','readAt','createdAt','operationId','metadata']);
  N(v.schemaVersion==='member-notification-v1'&&C.op(v.id)&&C.id(v.personId)&&C.rev(v.revision)&&v.revision>0,'SCHEMA_INVALID');
  N(typeof v.title==='string'&&v.title.length<=200&&typeof v.body==='string'&&v.body.length<=2000,'SCHEMA_INVALID');
  N(typeof v.read==='boolean'&&(v.readAt===null||Number.isSafeInteger(v.readAt)),'SCHEMA_INVALID');
  N(Number.isSafeInteger(v.createdAt)&&(v.operationId===null||C.op(v.operationId)),'SCHEMA_INVALID');
  return v;
 }
 function index(v,personId){
  if(!v)return {schemaVersion:'member-notification-index-v1',id:personId,personId,revision:0,unreadCount:0,notificationIds:[],updatedAt:0};
  C.exact(v,['schemaVersion','id','personId','revision','unreadCount','notificationIds','updatedAt']);
  N(['member-notification-index-v1','member-notification-index-v2'].includes(v.schemaVersion)&&v.id===personId&&v.personId===personId&&C.rev(v.revision)&&Number.isSafeInteger(v.unreadCount)&&v.unreadCount>=0&&Array.isArray(v.notificationIds)&&v.notificationIds.every(C.op),'SCHEMA_INVALID');
  return v;
 }
 const capacity=100;
 const routes={'/app/minha-situacao':'minha-situacao','/app/meu-vinculo':'minha-situacao','/app/meu-perfil':'meu-perfil','/ingresso':'ingresso','/admin/membros':'admin-membros','/admin/atividades':'admin-atividades','/admin/gestao-institucional/norms':'institutional-norms','/admin/gestao-institucional/governance':'institutional-governance','/documentos':'normas','/normas':'normas'};
 function destination(value){const target=Object.hasOwn(routes,value)?routes[value]:value;return Object.values(routes).includes(target)?target:null;}
 function inbox(get,personId){
  const ix=index(get('memberNotificationIndexes/'+personId),personId);
  N(ix.notificationIds.length<=capacity&&new Set(ix.notificationIds).size===ix.notificationIds.length,'SCHEMA_INVALID');
  const records=ix.notificationIds.map(id=>get('memberNotifications/'+id));
  const items=records.map((item,i)=>{
   const id=ix.notificationIds[i];
   N(item?.personId===personId&&item.id===id,'RECONCILIATION_REQUIRED');
   return record(item);
  });
  return {ix,items,unreadCount:items.filter(item=>!item.read).length};
 }
 function delivery(get,payload,now){
  const {personId,operationId,event}=payload;
  N(C.id(personId)&&C.op(operationId)&&Object.hasOwn(messages,event),'COMMAND_PAYLOAD_INVALID');
  const [title,body,route]=messages[event],targetRoute=destination(payload.targetRoute??route);
  N(targetRoute,'COMMAND_PAYLOAD_INVALID');
  const id=C.hash({personId,operationId}).slice(0,32);
  const content={event,title:payload.title?.trim()||title,body:payload.body?.trim()||body,targetRoute,category:payload.category||'OPERACIONAL',metadata:payload.metadata||{}};
  const notification=record({schemaVersion:'member-notification-v1',id,personId,operationId,revision:1,...content,createdAt:now,read:false,readAt:null});
  const ix=index(get('memberNotificationIndexes/'+personId),personId);
  const legacy=get('memberNotifications/'+operationId);
  const previous=get('memberNotifications/'+id) || (legacy?.personId===personId?legacy:null);
  if(previous){
   record(previous);
   N(previous.personId===personId&&previous.operationId===operationId&&
    Object.keys(content).every(key=>C.hash(key==='targetRoute'?destination(previous[key]):previous[key])===C.hash(content[key])),'OPERATION_CONFLICT');
   return {notification:previous,index:ix,replay:true,writes:[]};
  }
  N(ix.notificationIds.length<=capacity&&new Set(ix.notificationIds).size===ix.notificationIds.length&&!ix.notificationIds.includes(id),'RECONCILIATION_REQUIRED');
  // V1 counts cover the visible window. Recount full legacy indexes before eviction.
  const retained=ix.notificationIds.slice(0,capacity-1);
  let unread=ix.unreadCount;
  if(ix.schemaVersion==='member-notification-index-v2'){
   N(unread<=ix.notificationIds.length,'SCHEMA_INVALID');
   if(ix.notificationIds.length===capacity){
    const last=ix.notificationIds[capacity-1],evicted=get('memberNotifications/'+last);
    N(evicted?.personId===personId&&evicted.id===last,'RECONCILIATION_REQUIRED');
    if(!record(evicted).read)unread--;
    N(unread>=0,'SCHEMA_INVALID');
   }
  }else{
   const box=inbox(get,personId);
   unread=box.items.slice(0,capacity-1).filter(item=>!item.read).length;
  }
  const next={...ix,schemaVersion:'member-notification-index-v2',notificationIds:[id,...retained],revision:ix.revision+1,updatedAt:now,unreadCount:unread+1};
  const writes=[{kind:'set',path:'memberNotifications/'+id,data:notification},{kind:'set',path:'memberNotificationIndexes/'+personId,data:next}];
  return {notification,index:next,replay:false,writes};
 }
 function emit(tx,payload,now){
  const {writes,...result}=delivery(p=>tx.get(p).data(),payload,now);
  for(const w of writes)tx.set(w.path,w.data);
  return result;
 }
 function ownPerson(get,identity,now){
  return f4MemberOwnReader_().read(get,identity,{view:'status'},now).data.idPessoa;
 }
 function normAckId(noticeId,personId){return C.hash({kind:'INSTITUTIONAL_NORM_ACK',noticeId,personId}).slice(0,32);}
 function pendingNormNotices(get,personId){
  const idx=get('institutionalNormNoticeIndex/active');
  if(!idx||idx.schemaVersion!=='institutional-norm-notice-index-v1'||!Array.isArray(idx.noticeIds)||!idx.noticeIds.length)return [];
  const out=[];
  for(const noticeId of idx.noticeIds.slice(0,10)){
   if(!C.op(noticeId)&&!C.id(noticeId))continue;
   const notice=get('institutionalNormNotices/'+noticeId);
   if(!notice||notice.schemaVersion!=='institutional-norm-notice-v1'||notice.active!==true||notice.requiresAcknowledgment!==true)continue;
   const ack=get('institutionalNormAcknowledgments/'+normAckId(notice.id,personId));
   if(ack)continue;
   out.push({noticeId:notice.id,instrumentId:notice.instrumentId,instrumentTitle:notice.instrumentTitle,versionId:notice.versionId,versionLabel:notice.versionLabel,officialDenomination:notice.officialDenomination||notice.versionLabel,operationKind:notice.operationKind||'NORMATIVE_UPDATE',summary:notice.summary,approvedOn:notice.approvedOn,effectiveFrom:notice.effectiveFrom,publishedAt:notice.publishedAt,publicUrl:notice.publicUrl||'',disclaimer:'O registro de ciência não constitui concordância, aprovação ou renúncia a direitos e não impede o acesso às demais funcionalidades do Portal.'});
  }
  return out;
 }
 function safeMetadata(meta){
  if(!meta||typeof meta!=='object'||Array.isArray(meta))return null;
  const out={};
  for(const k of ['activityId','minuteId','minuteNumber','contentRevision','pendingKind','pendingKey','dueAt']){
   const v=meta[k];
   if(typeof v==='string'&&v.length>0&&v.length<=120)out[k]=v;
   else if(typeof v==='number'&&Number.isSafeInteger(v)&&v>0)out[k]=v;
  }
  return Object.keys(out).length?out:null;
 }
 function notificationIdFor(personId,operationId){return C.hash({personId,operationId}).slice(0,32);}
 function resolveByIds(get,overlay,personId,ids,now){
  const unique=[...new Set((ids||[]).filter(C.op))];
  if(!unique.length)return [];
  const read=p=>overlay.has(p)?overlay.get(p):get(p);
  const ix=index(read('memberNotificationIndexes/'+personId),personId);
  if(!ix.notificationIds.length)return [];
  const present=new Set(ix.notificationIds);
  const writes=[];let count=0;
  for(const nid of unique){
   if(!present.has(nid))continue;
   const path='memberNotifications/'+nid,item=read(path);
   if(!item||item.personId!==personId||item.read===true)continue;
   const next={...record(item),read:true,readAt:now,revision:item.revision+1};
   overlay.set(path,next);writes.push({kind:'set',path,data:next});count++;
  }
  if(count>0){
   const nextIx={...ix,revision:ix.revision+1,updatedAt:now,unreadCount:Math.max(0,ix.unreadCount-count)};
   const ixPath='memberNotificationIndexes/'+personId;
   overlay.set(ixPath,nextIx);writes.push({kind:'set',path:ixPath,data:nextIx});
  }
  return writes;
 }
 function resolveMatching(get,overlay,personId,matchFn,now){
  const read=p=>overlay.has(p)?overlay.get(p):get(p);
  const ix=index(read('memberNotificationIndexes/'+personId),personId);
  if(!ix.notificationIds.length)return [];
  const writes=[];let count=0;
  for(const nid of ix.notificationIds){
   const path='memberNotifications/'+nid,item=read(path);
   if(!item||item.personId!==personId||item.read===true)continue;
   if(!matchFn(item))continue;
   const next={...record(item),read:true,readAt:now,revision:item.revision+1};
   overlay.set(path,next);writes.push({kind:'set',path,data:next});count++;
  }
  if(count>0){
   const nextIx={...ix,revision:ix.revision+1,updatedAt:now,unreadCount:Math.max(0,ix.unreadCount-count)};
   const ixPath='memberNotificationIndexes/'+personId;
   overlay.set(ixPath,nextIx);writes.push({kind:'set',path:ixPath,data:nextIx});
  }
  return writes;
 }
 function emitWithOverlay(get,overlay,payload,now){
  const read=p=>overlay.has(p)?overlay.get(p):get(p);
  const res=delivery(read,payload,now);
  for(const w of res.writes)overlay.set(w.path,w.data);
  return res.writes;
 }
 function pendingMinuteNotices(get,identity,now){
  if(typeof f4InstitutionalGovernance_!=='function'||typeof f4InstitutionalMinutes_!=='function')return [];
  const dirCtrl=get('institutionalDirectoryControl/current');
  if(!dirCtrl||dirCtrl.enabled!==true)return [];
  let dirAuth;
  try{
   dirAuth=f4InstitutionalPolicies_(get,identity,now,dirCtrl.policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/governance');
   if(!dirAuth.mask.includes('summary')||!dirAuth.mask.includes('fields'))return [];
  }catch(e){
   if(['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED','PILOT_DISABLED'].includes(e?.code))return [];
   throw e;
  }
  const personId=dirAuth.actor.actor.h.id;
  const gCtrl=get('institutionalGovernanceControl/current');
  let canManifest=false;
  try{
   if(gCtrl?.enabled===true&&gCtrl.minutesV1Enabled===true){
    const gCfg=typeof f4ExecutionConfig_==='function'?f4ExecutionConfig_():null;
    if(gCfg){
     f4InstitutionalGovernance_().control(get,gCfg,identity,now,true,true,'INSTITUTIONAL_MINUTES_MANIFEST');
     canManifest=true;
    }
   }
  }catch(e){
   if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED','PILOT_DISABLED','DESTINATION_INVALID'].includes(e?.code))throw e;
  }
  const drafts=get('institutionalGovernanceDrafts/current');
  if(!drafts||!Array.isArray(drafts.records)||!drafts.records.length)return [];
  const M=f4InstitutionalMinutes_(),out=[];
  for(const r of drafts.records){
   if(!r?.minutes||r.minutes.state!=='IN_REVIEW')continue;
   if(dirAuth.technical&&r.devTechnicalOwnerUid!==identity.uid)continue;
   if(!M.accessible(dirAuth,r))continue;
   const ev=M.evaluate(r,now,personId,canManifest);
   if(!ev.myStatus.needsMyAction)continue;
   out.push({
    minuteId:r.id,
    number:r.minutes.number,
    title:r.title,
    meetingDate:r.meetingDate||null,
    contentRevision:r.minutes.contentRevision,
    presence:ev.myStatus.presence,
    requiredAction:ev.myStatus.requiredAction,
    priorVersionManifested:ev.myStatus.priorVersionManifested===true,
    deadlineState:ev.deadlineState,
    dueAt:ev.myStatus.dueAt||null,
    authUnavailable:ev.myStatus.authUnavailable===true
   });
  }
  out.sort((a,b)=>{
   if(a.dueAt&&b.dueAt&&a.dueAt!==b.dueAt)return a.dueAt-b.dueAt;
   if(a.dueAt&&!b.dueAt)return -1;
   if(!a.dueAt&&b.dueAt)return 1;
   return String(a.meetingDate||'').localeCompare(String(b.meetingDate||''))||a.minuteId.localeCompare(b.minuteId);
  });
  return out;
 }
 function view(items,personId,now,revision,notices=[],minuteNotices=[]){
  return {schemaVersion:'member-notification-view-v1',personId,asOf:now,revision,totalCount:items.length,
   unreadCount:items.filter(item=>!item.read).length,items:items.map(({id,title,body,event,read,readAt,createdAt,targetRoute,metadata})=>{
    const meta=safeMetadata(metadata);
    return {id,title,body,event,read,readAt,createdAt,targetRoute:destination(targetRoute),...(meta?{metadata:meta}:{})};
   }),
   ...(notices.length?{pendingNormNotices:notices}:{}),
   ...(minuteNotices.length?{pendingMinuteNotices:minuteNotices}:{})};
 }
 function readAuthorized(get,identity,now,config=null){
  const person=ownPerson(get,identity,now);
  const {items,ix}=inbox(get,person);
  const presItems=presidencyEnrollmentNotices(get,person,now,config);
  const merged=mergeNotificationItems(items,presItems);
  return view(merged,person,now,ix.revision,pendingNormNotices(get,person),pendingMinuteNotices(get,identity,now));
 }
 function mark(tx,identity,params,now,config=null){
  const get=p=>tx.get(p).data(),person=ownPerson(get,identity,now);
  const minuteNotices=pendingMinuteNotices(get,identity,now);
  const presItems=presidencyEnrollmentNotices(get,person,now,config);
  if(params?.action==='ACKNOWLEDGE_NORM'){
   C.exact(params,['action','noticeId']);
   N(C.op(params.noticeId)||C.id(params.noticeId),'COMMAND_PAYLOAD_INVALID');
   const notice=get('institutionalNormNotices/'+params.noticeId);
   N(notice&&notice.schemaVersion==='institutional-norm-notice-v1'&&notice.active===true&&notice.requiresAcknowledgment===true,'RESOURCE_NOT_FOUND');
   const ackId=normAckId(notice.id,person),ackPath='institutionalNormAcknowledgments/'+ackId,existing=get(ackPath);
   const {ix,items}=inbox(get,person);
   const remaining=pendingNormNotices(get,person).filter(n=>n.noticeId!==notice.id);
   if(!existing){
    tx.set(ackPath,{schemaVersion:'institutional-norm-acknowledgment-v1',id:ackId,noticeId:notice.id,instrumentId:notice.instrumentId,versionId:notice.versionId,personId:person,actorUid:identity.uid,at:now,meaning:'ACKNOWLEDGMENT_NOT_APPROVAL_OR_WAIVER'});
   }
   return {...view(mergeNotificationItems(items,presItems),person,now,ix.revision,remaining,minuteNotices),acknowledgedNotice:{noticeId:notice.id,ackId,at:existing?existing.at:now,replay:!!existing,meaning:'ACKNOWLEDGMENT_NOT_APPROVAL_OR_WAIVER'}};
  }
  const all=params?.action==='MARK_ALL_READ';
  C.exact(params,all?['action','expectedRevision']:['action','notificationId']);
  N(all||params.action==='MARK_READ'&&C.op(params.notificationId),'COMMAND_PAYLOAD_INVALID');
  const {ix,items,unreadCount}=inbox(get,person);
  const notices=pendingNormNotices(get,person);
  const inPersonal=!all&&ix.notificationIds.includes(params.notificationId);
  const presTarget=!all&&!inPersonal?presItems.find(x=>x.id===params.notificationId):null;
  N(all||inPersonal||Boolean(presTarget),'RESOURCE_NOT_FOUND');
  if(all){
   N(C.rev(params.expectedRevision),'COMMAND_PAYLOAD_INVALID');
   N(params.expectedRevision===ix.revision||(!unreadCount&&!presItems.some(x=>!x.read)),'REVISION_CONFLICT');
  }
  if(!all&&presTarget){
   if(!presTarget.read){
    const readId=presidencyNoticeReadId(presTarget.id,person);
    tx.set('institutionalEnrollmentNoticeReads/'+readId,{schemaVersion:'institutional-enrollment-notice-read-v1',id:readId,noticeId:presTarget.id,personId:person,actorUid:identity.uid,at:now});
   }
   const updatedPres=presItems.map(item=>item.id===presTarget.id&&!item.read?{...item,read:true,readAt:now}:item);
   return view(mergeNotificationItems(items,updatedPres),person,now,ix.revision,notices,minuteNotices);
  }
  let count=0;
  const updated=items.map(item=>{
   if(item.read||!all&&item.id!==params.notificationId)return item;
   const next={...item,read:true,readAt:now,revision:item.revision+1};
   tx.set('memberNotifications/'+item.id,next);count++;
   return next;
  });
  const changed=count>0||ix.unreadCount!==unreadCount;
  if(changed)tx.set('memberNotificationIndexes/'+person,{...ix,revision:ix.revision+1,updatedAt:now,unreadCount:unreadCount-count});
  let updatedPres=presItems;
  if(all){
   updatedPres=presItems.map(item=>{
    if(item.read)return item;
    const readId=presidencyNoticeReadId(item.id,person);
    tx.set('institutionalEnrollmentNoticeReads/'+readId,{schemaVersion:'institutional-enrollment-notice-read-v1',id:readId,noticeId:item.id,personId:person,actorUid:identity.uid,at:now});
    return {...item,read:true,readAt:now};
   });
  }
  return view(mergeNotificationItems(updated,updatedPres),person,now,ix.revision+(changed?1:0),notices,minuteNotices);
 }
 return {plan,planPresidencyNotice,planInstitutionalPresidencyNotice,presidencyNoticeId,presidencyNoticeReadId,reconcileInstitutionalPresidencyNotice,isCurrentPresidencyHolder,source,render,consumer,delivery,emit,emitWithOverlay,notificationIdFor,resolveByIds,resolveMatching,readAuthorized,mark,normAckId,brand,message,welcomeContext,pendingMinuteNotices};
}
