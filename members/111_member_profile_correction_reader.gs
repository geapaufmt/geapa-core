// Bounded private dossiers. These are kept behind the Core because analysis
// reveals sensitive proposed values, not a general member-directory projection.
function f4MemberProfileCorrectionReader_({config,identity,clock=Date.now,auditClock=clock}){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),K=f4MemberAuthzContracts_(),W=f4MemberProfileCorrections_(),db=F.connect(config);
 const routes=['/meu-perfil/correcoes','/admin/correcoes-cadastrais','/admin/correcoes-cadastrais/detalhe'];
 const fields={displayName:'NOME_COMPLETO',givenNames:'NOMES_PROPRIOS',familyNames:'SOBRENOMES',cpf:'CPF',rga:'RGA',birthDate:'DATA_NASCIMENTO',countryCode:'PAIS_ORIGEM',courseId:'CURSO_ID',entrySemester:'SEMESTRE_INGRESSO',academicSemester:'SEMESTRE_ACADEMICO'};
 const COMMON_PURPOSES=['CIVIL_IDENTITY_VERIFICATION','CADASTRAL_REGULARIZATION','DUPLICATE_VERIFICATION','INGRESS_PROCEDURES','TENURE_MANAGEMENT'];
 const DA_ONLY_PURPOSES=['DOCUMENT_AND_CERTIFICATE_ISSUANCE'];
 function access(get,now,self){
  N(C.id(identity.uid)&&Number.isSafeInteger(identity.expiresAt)&&now<identity.expiresAt,'ACCESS_REVOKED');
  const technical=f4DevAdmin_().profile(get,identity.uid,now),actor=technical?f4DevAdmin_().identify(get,identity.uid,now):f4MemberAuthz_().identify(get,identity.uid,now),settings=f4MemberPortalPrepare_({config,identity,clock}).configuration(get);
  N(settings.commands.includes(self?'members.self.update':'members.profile.correct'),'ACCESS_REVOKED');
  if(!self){const dev=f4DevAdministrativeAccess_().source(get,identity,now,'MEMBERS_PROFILE_CORRECT');if(dev)return {actor:dev.actor,source:dev.source,mask:dev.mask,persons:dev.source.syntheticPersonIds,expires:dev.validUntil,technical:true};}
  if(technical)return {actor,source:technical,mask:W.fields,persons:null,expires:Math.min(identity.expiresAt,C.ms(technical.expiresAt)),technical:true};
  const cap=self?'MEMBERS_SELF_UPDATE':'MEMBERS_PROFILE_CORRECT';
  const source=settings.policyIds.map(id=>get('memberAuthzPolicies/'+id)).find(p=>{
   if(!p?.active||!p.capabilities?.includes(cap))return false;K.policy(p);if(!(C.ms(p.issuedAt)<=now&&now<C.ms(p.expiresAt)))return false;
   if(self)return p.proofKind==='SELF'&&p.targets.ownPerson&&p.targets.commandScopes?.includes('OWN_MEMBER_RESOURCES')&&['MEMBRO_INGRESSANTE','MEMBRO_EFETIVO'].includes(actor.state.state);
   if(p.proofKind!=='ROLE'||p.targets.ownPerson||!p.targets.commandScopes?.includes('PROFILE_CORRECTION'))return false;
   if(!['ADMINISTRACAO','RECURSOS_HUMANOS'].some(sc=>p.targets.allowedTargetScopes.includes(sc)))return false;
   return actor.derived.currentFunctions.some(f=>f.roleKey===p.actorSelector.roleKey&&f.group===p.actorSelector.group&&f.scopeKey===p.actorSelector.actorScope);
  });N(source,'ACCESS_REVOKED');
  // Dynamic membership is opt-in; each selected target is rechecked canonically.
  const dynamic=!self&&source.targets.commandScopes?.includes('PROFILE_CORRECTION_CURRENT_MEMBERS'),persons=self?[actor.binding.idPessoa]:dynamic?null:source.targets.allowedPersons.length?source.targets.allowedPersons:f4ExecutionEnvironment_().production?[]:null;
  return {actor,source,persons,dynamic,mask:self?W.fields:W.fields.filter(f=>source.fieldMasks[cap].includes(f)),expires:Math.min(identity.expiresAt,C.ms(source.expiresAt),C.ms(actor.state.validUntil)),technical:false};
 }
 function resolveAcadLabel(get,personId){
  if(typeof f4MemberRga_!=='function')return 'Código de identificação acadêmica';
  const priv=get('memberPrivateProfiles/'+personId);
  const course=priv?.courseId?get('memberCourseCatalog/'+priv.courseId):null;
  return f4MemberRga_().resolveAcademicIdNomenclature(get,{course}).label;
 }
 function formatSemesterCasLabel(raw){
  if(!raw)return '';
  try{
   const o=typeof raw==='string'?JSON.parse(raw):raw;
   if(o?.override?.baseSemester)return o.override.baseSemester+'º semestre ('+(o.override.referencePeriod||'')+')';
   if(o?.entrySemester)return 'Ingresso '+o.entrySemester;
  }catch{}
  return String(raw);
 }
 function dto(get,v,reveal,actorPersonId=null,self=false){
  const isSem=v.field==='academicSemester';
  const privateField=['cpf','rga','birthDate','academicSemester'].includes(v.field),acadLabel=resolveAcadLabel(get,v.personId);
  let contestationDetails=null;
  if(isSem&&typeof f4AcademicPeriod_==='function'){
   try{contestationDetails=f4AcademicPeriod_().parseContestationValue(v.proposedValue);}catch{contestationDetails=null;}
  }
  const mask=x=>{
   if(x==null)return '';
   if(isSem){
    if(x===v.proposedValue&&contestationDetails)return contestationDetails.correctedSemester+'º semestre ('+contestationDetails.referencePeriod+')';
    return formatSemesterCasLabel(x);
   }
   return privateField?'••••'+String(x).slice(-2):String(x);
  };
  const identity=get('memberIdentities/'+v.personId),portalProf=get('memberPortalProfiles/'+v.personId);
  N(identity?.idPessoa===v.personId,'RECONCILIATION_REQUIRED');
  const social=typeof portalProf?.socialName==='string'?portalProf.socialName.trim():'';
  const personObj=social
   ?{nomeExibicao:social,socialName:social,everydayName:f4MemberNames_().everydayName({socialName:social}),...(identity.institutionalCode?{institutionalCode:identity.institutionalCode}:{}),rgaMascarado:'',emailMascarado:''}
   :{nomeExibicao:identity.displayName,...(Object.hasOwn(identity,'givenNames')?{givenNames:identity.givenNames,familyNames:identity.familyNames}:{}),everydayName:f4MemberNames_().everydayName(identity),...(identity.institutionalCode?{institutionalCode:identity.institutionalCode}:{}),rgaMascarado:'',emailMascarado:''};
  const selfDecisionBlocked=!self&&Boolean(actorPersonId)&&v.personId===actorPersonId;
  const curValRaw=W.source(get,v.personId,v.field).value;
  return {
   id:v.id,revision:v.revision,campo:fields[v.field],field:v.field,academicIdLabel:acadLabel,status:v.status,solicitadoEm:new Date(v.createdAt).toISOString(),
   valorSolicitadoMascarado:mask(v.proposedValue),pessoa:personObj,requerRevelacao:true,dadosRevelados:reveal,
   valorAtual:reveal?(isSem?formatSemesterCasLabel(curValRaw):curValRaw):mask(curValRaw),
   valorSolicitado:reveal?(isSem&&contestationDetails?contestationDetails.correctedSemester+'º semestre ('+contestationDetails.referencePeriod+')':v.proposedValue):mask(v.proposedValue),
   ...(reveal?{
    valorAnterior:isSem?formatSemesterCasLabel(v.previousValue):v.previousValue,
    ...(isSem&&contestationDetails?{contestationDetails}:{}),
    justificativa:v.history[0].reason,
    historicoDecisoes:v.history.map(h=>({status:h.action,motivoPublico:h.reason,analisadoEm:new Date(h.at).toISOString()})),
    canAnalyze:!selfDecisionBlocked&&!W.terminal.includes(v.status),
    canApply:!selfDecisionBlocked&&['PENDENTE','EM_ANALISE'].includes(v.status),
    ...(selfDecisionBlocked?{selfDecisionBlocked:true}:{})
   }:{canAnalyze:false,canApply:false,...(selfDecisionBlocked?{selfDecisionBlocked:true}:{})})
  };
 }
 function read(input){
  C.exact(input,['route','params']);const {route,params}=input;
  N(routes.includes(route),'COMMAND_TYPE_INVALID');
  if(route==='/meu-perfil/correcoes')return db.transaction(tx=>{
   C.exact(params,[]);const get=p=>tx.get(p).data(),a=access(get,clock(),true),id=a.actor.binding.idPessoa,ix=W.index(get('memberProfileCorrectionIndexes/'+id),id);
   const items=ix.requestIds.map(key=>W.record(get('memberProfileCorrections/'+key))).map(v=>{N(v.personId===id,'RECONCILIATION_REQUIRED');return {...dto(get,v,true,id,true),canCancel:!W.terminal.includes(v.status),canComplement:v.status==='COMPLEMENTO_SOLICITADO'};});
   const courseIds=get('memberOperationalConfig/registration')?.courseIds||[];N(Array.isArray(courseIds)&&courseIds.length<=100&&courseIds.every(C.id),'SCHEMA_INVALID');
   const courses=courseIds.map(id=>get('memberCourseCatalog/'+id)).filter(c=>c?.active).map(c=>({id:c.id,name:c.name}));
   const selfIdentity=get('memberIdentities/'+id);
   const selfFields=Object.hasOwn(selfIdentity||{},'givenNames')?W.fields.filter(f=>f!=='displayName'):W.fields.filter(f=>!['givenNames','familyNames'].includes(f));
   return {ok:true,data:{items,fields:selfFields,courses,academicIdLabel:resolveAcadLabel(get,id),personRevision:a.actor.actor.h.revision,validUntil:a.expires}};
  });
  const detail=route.endsWith('/detalhe');
  C.exact(params,detail?['idSolicitacao','revelarDados',...(Object.hasOwn(params,'purpose')?['purpose']:[])]:['cursor','status','field']);
  N(detail?C.op(params.idSolicitacao)&&typeof params.revelarDados==='boolean'&&(!Object.hasOwn(params,'purpose')||[...COMMON_PURPOSES,...DA_ONLY_PURPOSES].includes(params.purpose)):(!params.status||W.statuses.includes(params.status))&&(!params.field||W.fields.includes(params.field)),'COMMAND_PAYLOAD_INVALID');
  const before=access(p=>db.get(p),clock(),false),fence=db.get('portalReaderResourceFences/members_operations')?.revision||0;
  const paging=detail?null:f4MemberListPage_({uid:identity.uid,route,source:before.source,actor:before.actor,fence,filters:{status:params.status,field:params.field}}),after=paging?.after(params.cursor);
  const filters=[];if(after)filters.push({field:'id',op:'GREATER_THAN',value:after});if(params.status)filters.push({field:'status',op:'EQUAL',value:params.status});if(params.field){N(before.mask.includes(params.field),'ACCESS_REVOKED');filters.push({field:'field',op:'EQUAL',value:params.field});}
  // Named targets use their canonical indexes, never a scan of private dossiers.
  // Fetch at most one page; cursor/fence still bind actor, policy and generation.
  let rows;
  if(detail)rows=[{path:'memberProfileCorrections/'+params.idSolicitacao}];
  else if(before.persons!==null){
   N(before.persons.length<=100,'SCOPE_TOO_LARGE');
   const ids=[...new Set(before.persons.flatMap(id=>W.index(db.get('memberProfileCorrectionIndexes/'+id),id).requestIds))].sort().filter(id=>!after||id>after);
   rows=ids.slice(0,10).map(id=>({path:'memberProfileCorrections/'+id}));
  }else rows=db.query({collection:'memberProfileCorrections',filters,order:[{field:'id',direction:'ASCENDING'}],limit:10});
  return db.transaction(tx=>{
   const get=p=>tx.get(p).data(),now=clock(),a=access(get,now,false);N(K.digest(a.source)===K.digest(before.source)&&a.actor.actor.h.revision===before.actor.actor.h.revision&&(get('portalReaderResourceFences/members_operations')?.revision||0)===fence,'ACCESS_REVOKED');
   const values=rows.map(v=>W.record(v.data||get(v.path))),permitted=v=>a.dynamic?f4MemberProfileTargetEligible_(get,v.personId,now):a.persons===null||a.persons.includes(v.personId);
   if(detail)N(permitted(values[0])&&a.mask.includes(values[0].field),'ACCESS_REVOKED');
   else if(!a.dynamic)N(values.every(permitted),'ACCESS_REVOKED');
   const isCpfReveal=detail&&params.revelarDados&&values[0].field==='cpf';
   let counterWrite=null;
   if(isCpfReveal){
    // Guard CPF plaintext reveal in correction details with shared rate limit, purpose binding, and audit-before-delivery
    // without depending on PEOPLE_CADASTRAL_READ being globally enabled in PROD.
    const roleKey=a.technical?'DEV_ADMIN':a.source.actorSelector?.roleKey;
    N(a.technical||['DIRETOR_ADMINISTRATIVO','DIRETOR_RECURSOS_HUMANOS'].includes(roleKey),'CAPABILITY_REQUIRED');
    N(Object.hasOwn(params,'purpose')&&[...COMMON_PURPOSES,...DA_ONLY_PURPOSES].includes(params.purpose),'COMMAND_PAYLOAD_INVALID');
    if(!a.technical&&DA_ONLY_PURPOSES.includes(params.purpose))N(roleKey!=='DIRETOR_RECURSOS_HUMANOS','AUTHORIZATION_DENIED');
    const counterId='PCR_'+C.hash({uid:identity.uid,env:config.environment}).slice(0,32),counterPath='memberCadastralReadCounters/'+counterId,prevCounter=get(counterPath);
    if(prevCounter)N(prevCounter.schemaVersion==='member-cadastral-read-counter-v1'&&prevCounter.uid===identity.uid,'RECONCILIATION_REQUIRED');
    const WINDOW_MS=10*60*1000,MAX_READS=60,MAX_CPF_REVEALS=15;
    const inWindow=!!(prevCounter&&Number.isSafeInteger(prevCounter.windowStart)&&(now<prevCounter.windowStart||(now-prevCounter.windowStart)<WINDOW_MS));
    const windowStart=inWindow?prevCounter.windowStart:now,nextReads=(inWindow?prevCounter.readCount:0)+1,nextReveals=(inWindow?prevCounter.cpfRevealCount:0)+1;
    N(nextReads<=MAX_READS&&nextReveals<=MAX_CPF_REVEALS,'RATE_LIMIT_EXCEEDED');
    counterWrite={path:counterPath,data:{schemaVersion:'member-cadastral-read-counter-v1',id:counterId,uid:identity.uid,revision:(prevCounter?.revision||0)+1,windowStart,readCount:nextReads,cpfRevealCount:nextReveals,updatedAt:F.Timestamp.fromMillis(auditClock())}};
   }
   const actorPersonId=a.actor?.binding?.idPessoa||null;
   const items=values.filter(v=>permitted(v)&&a.mask.includes(v.field)&&(detail||(!params.status||v.status===params.status)&&(!params.field||v.field===params.field))).map(v=>dto(get,v,detail&&params.revelarDados,actorPersonId,false));
   if(detail){if(params.revelarDados){const id=C.hash({uid:identity.uid,request:values[0].id,at:auditClock(),purpose:params.purpose||'PROFILE_CORRECTION_READ'}).slice(0,32),p='memberAudit/'+id;get(p);if(counterWrite)tx.set(counterWrite.path,counterWrite.data);tx.set(p,{schemaVersion:'member-profile-correction-read-v1',actorUid:identity.uid,requestId:values[0].id,requestRevision:values[0].revision,field:values[0].field,...(params.purpose?{purpose:params.purpose}:{}),createdAt:F.Timestamp.fromMillis(auditClock()),authorizationSource:a.source.id||'DEV_ADMIN',authorizationRevision:a.source.revision});}return {ok:true,data:items[0]};}
   return {ok:true,data:{solicitacoes:items,nextCursor:rows.length===10?paging.next(values.at(-1).id):null,pageSize:10}};
  });
 }
 return {read,routes,access};
}
