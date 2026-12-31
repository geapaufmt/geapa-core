// Administrative drafts only. Original documentary rows, approvals, validity and
// publication are never written by this contract. A reference is not an approval.
function f4InstitutionalGovernance_(){
 const C=f4Core_(),F=f4Firestore_(),N=C.need,PATH='institutionalGovernanceDrafts/current',CONTROL='institutionalGovernanceControl/current',TYPE='institutional.governance.draft.save',CAP='INSTITUTIONAL_GOVERNANCE_DRAFT';
 const hash=v=>C.hash(F.encode(v)),hex=v=>typeof v==='string'&&/^[a-f0-9]{64}$/.test(v);
 const text=(v,max,min=0)=>typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(v);
 function state(get){const v=get(PATH)||{schemaVersion:'institutional-governance-drafts-v1',revision:0,records:[]};N(v.schemaVersion==='institutional-governance-drafts-v1'&&C.rev(v.revision)&&Array.isArray(v.records)&&v.records.length<=100&&new Set(v.records.map(r=>r.id)).size===v.records.length,'SCHEMA_INVALID');return v;}
 function control(get,config,identity,now,admit,inspection=false,cap=CAP,targetMinuteId=null,operationId=null){
  C.destination(config);const c=get(CONTROL),actual=f4CommandExecutorId_(),executor=inspection&&actual==='CANONICAL_READ_ONLY'?(f4ExecutionEnvironment_().production?'CF_GEN2_PROD_V1':'CF_GEN2_DEV_EDIT_V1'):actual;
  N(c?.schemaVersion==='institutional-governance-control-v1'&&c.projectId===config.projectId&&c.executor===executor&&c.resource===PATH&&c.commandType===TYPE&&c.publicationEnabled===false&&c.formalApprovalEnabled===false&&c.appCheck?.mode==='REQUIRED'&&C.rev(c.revision)&&c.revision>0&&C.rev(c.epoch)&&c.epoch>0,'ACCESS_REVOKED');
  const inActors=Array.isArray(c.actorUids)&&c.actorUids.length<=16&&c.actorUids.includes(identity.uid);
  const delegatedEligible=c.delegatedGrantsEnabled===true&&cap==='INSTITUTIONAL_MINUTES_EDIT'&&Boolean(targetMinuteId);
  f4MemberAuthzContracts_().need(inActors||delegatedEligible,'AUTHORIZATION_DENIED');
  if(admit)f4MemberAuthzContracts_().need(c.enabled===true&&f4ServiceAvailability_().live(c,now),'PILOT_DISABLED');
  N(c.rateLimit?.windowMs===3600000&&Number.isInteger(c.rateLimit.maxAdmissions)&&c.rateLimit.maxAdmissions>0&&c.rateLimit.maxAdmissions<=20,'ACCESS_REVOKED');
  if(inActors){
   try{
    const auth=f4InstitutionalPolicies_(get,identity,now,c.policyIds,cap,PATH);
    f4MemberAuthzContracts_().need(auth.mask.includes(Object.values(f4BoardProcedures_().caps).includes(cap)?'procedures':Object.values(f4InstitutionalDocumentManagement_().caps).includes(cap)?'documents':cap===CAP?'draft':'minutes'),'AUTHORIZATION_DENIED');
    return {c,auth};
   }catch(e){
    if(!(c.delegatedGrantsEnabled===true&&cap==='INSTITUTIONAL_MINUTES_EDIT'&&targetMinuteId&&['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code)))throw e;
   }
  }
  if(c.delegatedGrantsEnabled===true&&cap==='INSTITUTIONAL_MINUTES_EDIT'&&targetMinuteId){
   const actor=f4MemberAuthz_().identify(get,identity.uid,now);
   const dg=f4InstitutionalMinutes_().resolveAssignedMinuteGrant(get,actor,targetMinuteId,now,operationId);
   f4MemberAuthzContracts_().need(dg,'MINUTE_NOT_ASSIGNED');
   return {c,auth:{actor,policies:[],mask:['minutes'],validUntil:Math.min(identity.expiresAt,now+60000,dg.eval.expiresAt),delegatedMinuteGrant:dg}};
  }
  f4MemberAuthzContracts_().need(false,'AUTHORIZATION_DENIED');
 }
 function prepare(get,input,v){
  C.exact(input,['id','expectedRevision','expectedRecordRevision','title','meetingDate','body','documentaryState','sourceRecordId','references','reason',...(Object.hasOwn(input,'minutes')?['minutes']:[]),...(Object.hasOwn(input,'submitAfterSave')?['submitAfterSave']:[]),...(Object.hasOwn(input,'documentaryEvidence')?['documentaryEvidence']:[]),...(Object.hasOwn(input,'attachments')?['attachments']:[]),...(Object.hasOwn(input,'catalogDecision')?['catalogDecision']:[])]);
  N(!Object.hasOwn(input,'submitAfterSave')||(typeof input.submitAfterSave==='boolean'&&Object.hasOwn(input,'minutes')),'COMMAND_PAYLOAD_INVALID');
  N(!Object.hasOwn(input,'catalogDecision')||(Object.hasOwn(input,'minutes')&&(input.catalogDecision===null||typeof input.catalogDecision==='object'&&!Array.isArray(input.catalogDecision))),'COMMAND_PAYLOAD_INVALID');
  N(v.revision===input.expectedRevision&&C.rev(input.expectedRecordRevision),'REVISION_CONFLICT');
  N(input.id===''||/^GOV_[a-f0-9]{32}$/.test(input.id),'COMMAND_PAYLOAD_INVALID');
  N(text(input.title,240,5)&&text(input.body,8000,10)&&['DRAFT','UNDER_REVIEW','EVIDENCE_PENDING'].includes(input.documentaryState),'COMMAND_PAYLOAD_INVALID');
  N(input.meetingDate===null||typeof input.meetingDate==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(input.meetingDate)&&new Date(input.meetingDate+'T12:00:00Z').toISOString().slice(0,10)===input.meetingDate,'COMMAND_PAYLOAD_INVALID');
  const old=v.records.find(r=>r.id===input.id);N(!old?.kind,'COMMAND_TYPE_INVALID');N(input.id?old&&old.revision===input.expectedRecordRevision&&old.formalApproval===null&&old.publication==='CLOSED'&&['DRAFT','UNDER_REVIEW','EVIDENCE_PENDING'].includes(old.documentaryState):input.expectedRecordRevision===0,'REVISION_CONFLICT');
  // A private working draft has no institutional effect. Audit still records actor,
  // time, revisions and before/after; never manufacture a reason for the author.
  const routine=input.documentaryState==='DRAFT'&&!input.sourceRecordId&&!input.minutes?.rectifiesId&&(!old||old.documentaryState==='DRAFT'&&!old.sourceRecordId&&(!old.minutes||old.minutes.state==='DRAFT'&&!old.minutes.rectifiesId));
  const submitOrdinary=input.submitAfterSave===true&&input.documentaryState==='DRAFT'&&!input.sourceRecordId&&!input.minutes?.rectifiesId&&(!old||!old.minutes?.rectifiesId&&old.minutes?.state==='DRAFT');
  N((routine||submitOrdinary)&&input.reason===''||text(input.reason,1000,10),'COMMAND_PAYLOAD_INVALID');
  N(!old?.minutes||input.minutes&&old.minutes.state!=='ARCHIVED','MINUTE_IMMUTABLE');
  const source=get('institutionalDirectory/governance'),sourceRow=input.sourceRecordId?source?.records.find(r=>r.id===input.sourceRecordId&&r.visibility==='BOARD'):null;
  N(input.sourceRecordId===null||C.id(input.sourceRecordId)&&sourceRow,'RESOURCE_NOT_FOUND');
  if(old)N(old.sourceRecordId===input.sourceRecordId,'COMMAND_PAYLOAD_INVALID');
  N(Array.isArray(input.references)&&input.references.length<=10,'COMMAND_PAYLOAD_INVALID');
  const references=input.references.map(r=>{
   C.exact(r,['label','url','sha256','targetId','evidence']);
   const isFileUrl=/^https:\/\/drive\.google\.com\/file\/d\/[A-Za-z0-9_-]+\/(?:view)?$/.test(r.url);
   const isFolderUrl=/^https:\/\/drive\.google\.com\/drive\/folders\/[A-Za-z0-9_-]+$/.test(r.url);
   N(text(r.label,160,3)&&text(r.evidence,1500,10)&&(isFileUrl||isFolderUrl),'COMMAND_PAYLOAD_INVALID');
   if(isFolderUrl){N(r.sha256===''&&r.targetId===null,'COMMAND_PAYLOAD_INVALID');}
   else{N(hex(r.sha256)&&(r.targetId===null||C.id(r.targetId)),'COMMAND_PAYLOAD_INVALID');}
   const target=r.targetId?get('institutionalDirectory/norms')?.records.find(t=>t.id===r.targetId&&t.visibility==='BOARD'):null;N(!r.targetId||target,'RESOURCE_NOT_FOUND');
   // Only an explicit original documentary relation establishes a proven link.
   const proven=!!target&&sourceRow?.fields.some(f=>['DOC_ID','DOC_ALVO','DOCUMENTO_RELACIONADO_ID'].includes(f.label)&&f.value.split(/[;,]/).map(x=>x.trim()).includes(r.targetId));
   return {...r,association:proven?'DOCUMENTED_SOURCE_LINK':r.targetId?'PENDING_VERIFICATION':'DOCUMENT_REFERENCE',targetHash:target?hash(target):null};
  });
  N(new Set(references.map(r=>r.url)).size===references.length,'COMMAND_PAYLOAD_INVALID');
  return {old,references,sourceHash:sourceRow?hash(sourceRow):null,documentaryEvidence:f4InstitutionalDocumentaryLinks_().normalize(get,input,old),attachments:f4InstitutionalDocumentFiles_().prepare(input,old)};
 }
 function capability(input){const M=f4InstitutionalMinutes_();return f4BoardProcedures_().caps[input.action]||f4InstitutionalDocumentManagement_().caps[input.action]|| (input.action==='COMPOSITION'?CAP:input.action?M.caps[input.action]:input.minutes&&(input.id||input.submitAfterSave===true)?M.caps.EDIT:CAP);}
 function minuteNotificationWrites(get,o,action,old,record,submitAfterSave){
  if(!record?.minutes||typeof f4MemberNotifications_!=='function')return [];
  const NMod=f4MemberNotifications_(),M=f4InstitutionalMinutes_(),overlay=new Map(),touched=new Map(),now=o.clock(),opId=o.operationId;
  const track=arr=>{for(const w of arr)touched.set(w.path,w);};
  const m=record.minutes,people=m.composition?.people||[],attendance=m.attendance||[];
  const presenceOf=pid=>attendance.find(a=>a.personId===pid)?.presence;
  const rev=m.contentRevision,num=m.number;
  const priorRefs=Array.isArray(old?.minutes?.notificationRefs)?old.minutes.notificationRefs:(Array.isArray(m.notificationRefs)?m.notificationRefs:[]);
  const keptRefs=priorRefs.map(x=>({...x}));
  const reminderIdFor=(pid,rRev,rHash)=>NMod.notificationIdFor(pid,C.hash({kind:'MINUTE_ACK_REMINDER',id:record.id,contentRevision:rRev,contentHash:rHash||'',personId:pid}).slice(0,32));
  const remRev=old?.minutes?.contentRevision??rev,remHash=old?.minutes?.submitted?.contentHash||m.submitted?.contentHash||'';
  const resolveTargeted=(personId,pred,includeReminder=false)=>{
   const matchIds=[];
   for(let i=keptRefs.length-1;i>=0;i--){
    const ref=keptRefs[i];
    if(ref.personId===personId&&pred({event:ref.event,metadata:{minuteId:record.id,contentRevision:ref.contentRevision}})){
     matchIds.push(ref.id);
     keptRefs.splice(i,1);
    }
   }
   if(includeReminder)matchIds.push(reminderIdFor(personId,remRev,remHash));
   if(matchIds.length)track(NMod.resolveByIds(get,overlay,personId,matchIds,now));
  };
  const add=(personId,event,salt,body,meta={})=>{
   const notifOpId=C.hash({kind:'MINUTE_NOTIF',opId,personId,event,salt}).slice(0,32);
   const id=NMod.notificationIdFor(personId,notifOpId);
   track(NMod.emitWithOverlay(get,overlay,{personId,operationId:notifOpId,event,body,targetRoute:'/admin/gestao-institucional/governance',category:'GOVERNANCA',metadata:{minuteId:record.id,minuteNumber:num,contentRevision:rev,...meta}},now));
   if(keptRefs.length<120&&!keptRefs.some(x=>x.id===id&&x.personId===personId))keptRefs.push({personId,id,event,contentRevision:rev});
  };
  const forMinute=item=>item.metadata?.minuteId===record.id;
  const effectiveAction=submitAfterSave?'SUBMIT':action;
  if(effectiveAction==='SUBMIT'){
   const isNewVersion=(old?.versions?.length||0)>0||rev>1;
   for(const p of people){
    resolveTargeted(p.personId,item=>forMinute(item)&&['MINUTE_SIGNATURE_PENDING','MINUTE_ACK_PENDING','MINUTE_NEW_VERSION_PENDING','MINUTE_CORRECTION_REQUESTED','MINUTE_ACK_DEADLINE_STARTED','MINUTE_ACK_DEADLINE_APPROACHING'].includes(item.event),true);
    const pr=presenceOf(p.personId);
    const kind=pr==='PRESENT'?'SIGN':'ACK';
    const event=isNewVersion?'MINUTE_NEW_VERSION_PENDING':(pr==='PRESENT'?'MINUTE_SIGNATURE_PENDING':'MINUTE_ACK_PENDING');
    add(p.personId,event,'submit_v'+rev,`A ata ${num} (versão ${rev}) aguarda sua ${pr==='PRESENT'?'assinatura como presente':'ciência como ausente'}.`,{pendingKind:kind,pendingKey:record.id+':v'+rev+':'+kind});
   }
  }else if(!action&&old?.minutes&&old.minutes.state!=='DRAFT'){
   for(const p of people){
    resolveTargeted(p.personId,item=>forMinute(item)&&['MINUTE_SIGNATURE_PENDING','MINUTE_ACK_PENDING','MINUTE_NEW_VERSION_PENDING','MINUTE_CORRECTION_REQUESTED','MINUTE_ACK_DEADLINE_STARTED','MINUTE_ACK_DEADLINE_APPROACHING'].includes(item.event),true);
   }
  }else if(action==='APPROVE_SIGN'){
   const actorId=record.actorPersonId;
   resolveTargeted(actorId,item=>forMinute(item)&&item.metadata?.contentRevision===rev&&['MINUTE_SIGNATURE_PENDING','MINUTE_NEW_VERSION_PENDING'].includes(item.event),false);
   const ev=M.evaluate(record,now);
   if(m.ackDeadline&&!old?.minutes?.ackDeadline){
    const dueStr=new Date(m.ackDeadline.dueAt-4*3600000).toISOString().slice(0,16).replace('T',' ')+' (Cuiabá)';
    for(const abs of ev.absentRows.filter(b=>b.status!=='COMPLETED')){
     resolveTargeted(abs.personId,item=>forMinute(item)&&item.metadata?.contentRevision===rev&&['MINUTE_ACK_PENDING','MINUTE_NEW_VERSION_PENDING'].includes(item.event),false);
     add(abs.personId,'MINUTE_ACK_DEADLINE_STARTED','dl_v'+rev,`Todos os presentes assinaram a ata ${num} (versão ${rev}). Prazo para registrar sua ciência: ${m.ackDeadline.hours}h (até ${dueStr}).`,{pendingKind:'ACK',pendingKey:record.id+':v'+rev+':ACK',dueAt:m.ackDeadline.dueAt});
    }
   }else if(ev.archiveEligible){
    const targets=[...new Set([m.writerPersonId,...people.filter(p=>p.functions.some(f=>['PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey))).map(p=>p.personId)].filter(Boolean))];
    for(const pid of targets)add(pid,'MINUTE_MANIFESTATIONS_COMPLETE','done_v'+rev,`Todas as manifestações obrigatórias da ata ${num} (versão ${rev}) foram concluídas. Ela pode ser arquivada.`,{pendingKind:'ARCHIVE'});
   }
  }else if(action==='ACKNOWLEDGE'){
   const actorId=record.actorPersonId;
   resolveTargeted(actorId,item=>forMinute(item)&&item.metadata?.contentRevision===rev&&['MINUTE_ACK_PENDING','MINUTE_NEW_VERSION_PENDING','MINUTE_ACK_DEADLINE_STARTED','MINUTE_ACK_DEADLINE_APPROACHING'].includes(item.event),true);
   const ev=M.evaluate(record,now);
   if(ev.archiveEligible){
    const targets=[...new Set([m.writerPersonId,...people.filter(p=>p.functions.some(f=>['PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey))).map(p=>p.personId)].filter(Boolean))];
    for(const pid of targets)add(pid,'MINUTE_MANIFESTATIONS_COMPLETE','done_v'+rev,`Todas as manifestações obrigatórias da ata ${num} (versão ${rev}) foram concluídas. Ela pode ser arquivada.`,{pendingKind:'ARCHIVE'});
   }
  }else if(action==='REQUEST_CORRECTION'){
   const targets=[...new Set([m.writerPersonId,...people.filter(p=>p.functions.some(f=>['PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(f.roleKey))).map(p=>p.personId)].filter(Boolean))];
   for(const p of people){
    resolveTargeted(p.personId,item=>forMinute(item)&&['MINUTE_SIGNATURE_PENDING','MINUTE_ACK_PENDING','MINUTE_NEW_VERSION_PENDING','MINUTE_ACK_DEADLINE_STARTED','MINUTE_ACK_DEADLINE_APPROACHING'].includes(item.event),true);
   }
   for(const pid of targets)add(pid,'MINUTE_CORRECTION_REQUESTED','corr_v'+rev,`Uma correção foi solicitada na ata ${num} (versão ${rev}). Revise o texto para retomar a conferência.`,{pendingKind:'CORRECTION'});
  }else if(action==='ARCHIVE'){
   for(const p of people){
    resolveTargeted(p.personId,item=>forMinute(item),true);
   }
   keptRefs.length=0;
  }
  record.minutes.notificationRefs=keptRefs;
  return [...touched.values()];
 }
 function preview(tx,o,input){const get=p=>tx.get(p).data(),now=o.clock(),cap=capability(input);N(cap,'COMMAND_TYPE_INVALID');const targetMinuteId=!input.action&&input.minutes&&input.id&&input.submitAfterSave!==true?input.id:null;const {c,auth}=control(get,o.config,o.identity,now,true,false,cap,targetMinuteId,o.operationId||null),v=state(get),M=f4InstitutionalMinutes_();f4DevAdministrativeAccess_().governanceInput(auth,input,v.records.find(r=>r.id===input.id));let documentHash,value,beforeValue,composition=null;if(input.attachments?.some(f=>!f.fileId))N(c.documentFilesEnabled===true,'PILOT_DISABLED');if(input.documentaryEvidence){N(c.documentaryLinksEnabled===true,'ACCESS_REVOKED');N(input.documentaryEvidence.relations.every(r=>c.documentaryNormVersionIds?.includes(r.normVersionId)),'SCOPE_INVALID');}if(input.documentaryEvidence?.relations?.length){const na=f4InstitutionalPolicies_(get,o.identity,now,get('institutionalDirectoryControl/current').policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/norms');N(na.mask.includes('fields')&&na.mask.includes('canonical'),'AUTHORIZATION_DENIED');}
 if(input.action==='COMPOSITION'){C.exact(input,['action','boardId','meetingDate']);M.enabled(c,'CREATE');M.scope(auth,input.boardId);composition=M.composition(get,o.config,input.boardId,input.meetingDate);documentHash=hash(composition);value='Composição canônica na data da reunião';beforeValue='Consulta';}
 else if(input.action==='BP_REPLACE_PRECHECK'){const pre=f4BoardProcedures_().precheckReplacement(get,o,input,v,auth,c);documentHash=hash({v,input,pre});beforeValue='Conferência prévia de substituição coordenada';value='Pré-validação aprovada: saída até '+pre.effectiveOutEndDate+' e entrada a partir de '+input.incoming.startDate+'.';return {beforeValue,value,reason:input.reason||'',documentHash,epoch:c.epoch,controlRevision:c.revision,validUntil:Math.min(auth.validUntil,f4ServiceAvailability_().bound(c,now+60000)),publicUpdate:false,formalApproval:false,precheck:pre};}
 else if(f4BoardProcedures_().caps[input.action]){const B=f4BoardProcedures_(),p=B.transition(get,o,input,v,auth,c),pr=p.next.procedure;documentHash=hash({v,input,target:pr.targetSnapshot,electorate:pr.electorate,...(pr.workflow?{sealed:B.content(pr)}:{}),...(input.action==='BP_ENACT'?{effects:((e)=>({id:e.id,expected:e.expected,changes:e.changes,evidence:e.evidence,summary:e.summary}))(f4MemberBoardEffects_().resolve(get,o,p.old,auth,c))}:{})});beforeValue=p.old?.procedure.state||'Novo procedimento';const humanState={DRAFT:'Proposta em preparação',DEFENSE_PENDING:'Aguardando manifestação do interessado',CONSENT_PENDING:'Aguardando aceite do interessado',OPEN:'Em deliberação',APPROVED:'Aprovada',REJECTED:'Rejeitada',INSUFFICIENT_MANIFESTATIONS:'Manifestações insuficientes',SUSPENDED_COMPOSITION:'Suspensa (composição alterada)',CANCELLED:'Cancelada',RECORDED:'Pronto para efetivação'}[pr.state]||pr.state;if(input.action==='BP_CREATE'&&pr.type==='ADVISOR_APPOINTMENT'){const respFn=pr.target?.responsibleFunctionId?get('memberFunctions/'+pr.target.responsibleFunctionId):null,personDoc=pr.target?.personId?get('memberIdentities/'+pr.target.personId):null,scopeKey=respFn?.scopeKey||'ADMINISTRACAO',attrList=Array.isArray(pr.target?.attributions)?pr.target.attributions:[],attrTxt=attrList.length?attrList.map(id=>B.advisorAttributionLabel(scopeKey,id)).join(', '):'Atribuições ainda não especificadas';value=B.advisorRoleLabel(scopeKey)+' · '+(personDoc?.displayName||pr.target?.personId||'')+'\nVigência: '+pr.target?.startDate+' até '+pr.target?.endDate+'\nAtribuições: '+attrTxt+'\nConfirmação única pelo responsável: não exige votação, aceite do assessor nem aprovação da Presidência.';}else if(input.action==='BP_ADVISOR_UPDATE'){const impacted=Array.isArray(pr.affectedGrants)?pr.affectedGrants.length:0;value=p.next.title+'\nNovo término previsto: '+(pr.target?.endDate||'')+'\nDelegações dependentes reavaliadas: '+impacted+'.';}else{value=p.next.title+' · '+humanState+(input.action==='BP_CREATE'&&pr.workflow?'\n'+pr.object+'\n'+pr.basis+'\nFundamentação individual: '+pr.exception.individualGrounds+'\nPrazo: '+pr.days+' dia(s), contado a partir do aceite. A compatibilidade com a vigência será revalidada no aceite.':input.action==='BP_CONSENT'?'\nResposta: '+(input.accepted?'Aceito.':'Não aceito.')+(input.accepted&&pr.workflow?' A confirmação abrirá a votação automaticamente.':''):input.action==='BP_VOTE'?'\nVoto: '+({YES:'Favorável',NO:'Contrário',ABSTAIN:'Abstenção'})[input.choice]:'')+(input.action==='BP_ENACT'?' · efetivação canônica da função, sem alteração do vínculo de membro':' · efeito institucional condicionado à confirmação e às validações do Core');}}
 else if(f4InstitutionalDocumentManagement_().caps[input.action]){const p=f4InstitutionalDocumentManagement_().prepare(get,o,input,v,c);documentHash=hash({v,input});beforeValue=p.old?'Revisão documental '+p.old.revision:'Novo registro documental';value=p.next.title+' · '+(input.decision||'PDF oficial e complementos')+' · '+input.reason;}
 else if(input.action){const p=M.transition(get,o,input,v,auth,c);documentHash=hash({v,action:input.action,input});beforeValue=p.old.minutes.state;value=input.action+' · '+p.old.title+' · versão '+p.old.minutes.contentRevision;}
 else{const p=prepare(get,input,v),minutes=input.minutes?M.validate(get,o,input,p.old,auth,c):null,catalogDecision=minutes&&input.catalogDecision?M.validateCatalogDecision(get,input.catalogDecision,Boolean(auth.delegatedMinuteGrant),input.minutes.access):null;if(minutes){if(input.submitAfterSave===true){M.enabled(c,'SUBMIT');const submAuth=control(get,o.config,o.identity,now,true,false,M.caps.SUBMIT);N(submAuth,'AUTHORIZATION_DENIED');}N(!v.records.some(r=>r.id!==input.id&&r.minutes?.boardId===minutes.boardId&&r.minutes?.number===minutes.number),'MINUTE_NUMBER_DUPLICATE');if(p.old?.minutes){const candidate={title:input.title,meetingDate:input.meetingDate,body:input.body,sourceRecordId:input.sourceRecordId,sourceHash:p.sourceHash,references:p.references,...(p.attachments.length?{attachments:p.attachments}:{}),...(p.documentaryEvidence?{documentaryEvidence:p.documentaryEvidence}:{}),...(catalogDecision?{catalogDecision}:{}),minutes};if(M.contentSignature(candidate)===M.contentSignature(p.old)&&!(input.submitAfterSave===true&&p.old.minutes.state==='DRAFT'))throw Object.assign(Error('NO_EFFECTIVE_CHANGE'),{code:'NO_EFFECTIVE_CHANGE'});}}const grantRef=auth.delegatedMinuteGrant?{id:auth.delegatedMinuteGrant.grant.id,revision:auth.delegatedMinuteGrant.grant.revision}:null;documentHash=hash({v,references:p.references,sourceHash:p.sourceHash,documentaryEvidence:p.documentaryEvidence,attachments:p.attachments,submitAfterSave:input.submitAfterSave===true,...(catalogDecision?{catalogDecision}:{}),...(grantRef?{grantRef}:{}),...(minutes?{minutes}:{})});beforeValue=p.old?p.old.title+' · revisão '+p.old.revision:'Novo rascunho administrativo';value=input.title+'\nData: '+(input.meetingDate||'Não informada')+'\n'+input.body+'\nDocumentos de apoio: '+p.references.length+(minutes?'\nAta '+minutes.number+' · '+minutes.composition.people.length+' diretores na composição canônica'+(catalogDecision?' · Deliberação de catálogo: '+catalogDecision.action+' ('+catalogDecision.outcome+')':'')+(input.submitAfterSave===true?' · Encaminhar para conferência':''):'');}
 return {beforeValue,value,reason:f4BoardProcedures_().reason(input)||'',documentHash,epoch:c.epoch,controlRevision:c.revision,validUntil:Math.min(auth.validUntil,f4ServiceAvailability_().bound(c,now+60000)),publicUpdate:false,formalApproval:false,...(composition?{composition}:{})};}
 function digest(config,uid,r){return hash({projectId:config.projectId,ownerUid:uid,commandType:TYPE,...r});}
 function status(tx,o,key){C.exact(key,['operationId','digest']);N(C.op(key.operationId)&&hex(key.digest),'COMMAND_PAYLOAD_INVALID');const get=p=>tx.get(p).data(),r=get('institutionalGovernanceReceipts/'+key.operationId),owner=get('commandExecutorOwners/'+key.operationId);let permitted;if(r?.ownerUid===o.identity.uid&&r?.grantRef?.id){const c=get(CONTROL);N(c?.schemaVersion==='institutional-governance-control-v1'&&c.projectId===o.config.projectId&&c.executor===f4CommandExecutorId_(),'ACCESS_REVOKED');permitted={c};}else{for(const cap of r?[r.capability||CAP]:[...new Set([CAP,...Object.values(f4InstitutionalMinutes_().caps),...Object.values(f4InstitutionalDocumentManagement_().caps),...Object.values(f4BoardProcedures_().caps)])]){try{permitted=control(get,o.config,o.identity,o.clock(),false,false,cap);break;}catch(e){if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}}}N(permitted,'AUTHORIZATION_DENIED');const {c}=permitted;if(!r){N(!owner,'RECONCILIATION_REQUIRED');return {state:'NOT_ADMITTED',operationId:key.operationId};}N(r.ownerUid===o.identity.uid&&r.digest===key.digest&&r.projectId===o.config.projectId&&r.executor===c.executor&&r.state==='COMPLETED'&&owner?.ownerUid===r.ownerUid&&owner.digest===r.digest&&owner.executor===r.executor&&owner.commandType===TYPE,'ACCESS_REVOKED');return r.result;}
 function execute(tx,o,r){
  C.exact(r,['operationId','input','documentHash','epoch','controlRevision','validUntil','digest']);N(C.op(r.operationId)&&hex(r.digest)&&hex(r.documentHash),'COMMAND_PAYLOAD_INVALID');const {digest:given,...semantic}=r;N(given===digest(o.config,o.identity.uid,semantic),'OPERATION_CONFLICT');const get=p=>tx.get(p).data(),now=o.clock();if(get('institutionalGovernanceReceipts/'+r.operationId))return status(tx,o,{operationId:r.operationId,digest:r.digest});
  N(!['COMPOSITION','BP_REPLACE_PRECHECK'].includes(r.input.action),'COMMAND_TYPE_INVALID');const cap=capability(r.input),targetMinuteId=!r.input.action&&r.input.minutes&&r.input.id&&r.input.submitAfterSave!==true?r.input.id:null,q=preview(tx,o,r.input),{c,auth}=control(get,o.config,o.identity,now,true,false,cap,targetMinuteId,r.operationId),v=state(get),M=f4InstitutionalMinutes_(),p=f4BoardProcedures_().caps[r.input.action]?f4BoardProcedures_().transition(get,o,r.input,v,auth,c):f4InstitutionalDocumentManagement_().caps[r.input.action]?f4InstitutionalDocumentManagement_().prepare(get,o,r.input,v,c):r.input.action?M.transition(get,o,r.input,v,auth,c):prepare(get,r.input,v);N(r.documentHash===q.documentHash&&r.epoch===c.epoch&&r.controlRevision===c.revision,'REVISION_CONFLICT');N(Number.isSafeInteger(r.validUntil)&&now<r.validUntil&&r.validUntil<=now+60000,'ACCESS_REVOKED');
  for(const prefix of ['commandExecutorOwners','commandRequests','commandReceipts','commandLedger','institutionalGovernanceAudit'])N(!get(prefix+'/'+r.operationId),'OPERATION_CONFLICT');
  const bucket='institutionalGovernanceRate/'+C.hash(o.identity.uid).slice(0,32),oldRate=get(bucket),start=Math.floor(now/3600000)*3600000,count=oldRate?.windowStart===start?oldRate.count:0;N(Number.isInteger(count)&&count>=0&&count<c.rateLimit.maxAdmissions,'PILOT_LIMIT_REACHED');
  const hp='institutionalGovernanceHistory/current',history=get(hp)||{schemaVersion:'institutional-governance-history-v1',events:[]};N(Array.isArray(history.events)&&history.events.length<500,'SCOPE_TOO_LARGE');
  const id=r.input.id||'GOV_'+r.operationId;let record=r.input.action?{...p.next,id,revision:(p.old?.revision||0)+1,updatedAt:now,actorPersonId:auth.actor.actor.h.id,operationId:r.operationId}:{id,revision:(p.old?.revision||0)+1,title:r.input.title,meetingDate:r.input.meetingDate,body:r.input.body,documentaryState:r.input.documentaryState,sourceRecordId:r.input.sourceRecordId,sourceHash:p.sourceHash,references:p.references,formalApproval:null,publication:'CLOSED',effectiveFrom:null,createdAt:p.old?.createdAt||now,updatedAt:now,actorPersonId:auth.actor.actor.h.id,operationId:r.operationId};
  if(auth.technical)record.devTechnicalOwnerUid=o.identity.uid;
  if((!r.input.action||r.input.action==='NORM_FILES_SAVE')&&p.attachments.length)record.attachments=f4InstitutionalDocumentFiles_().materialize(p.attachments,o,id,record.revision,auth.actor.actor.h.id);
  if(record.kind==='BOARD_PROCEDURE'&&c.boardProcedures?.pdfStorage===true&&['APPROVED','REJECTED','INSUFFICIENT_MANIFESTATIONS','CANCELLED','SUSPENDED_COMPOSITION','RECORDED'].includes(record.procedure.state)){
   N(typeof o.renderProcedureDocument==='function','CONFIG_CAPABILITY_DISABLED');
   const d=o.renderProcedureDocument(record);N(['GEAPA_BOARD_PROCEDURE_PDF_1','GEAPA_BOARD_PROCEDURE_PDF_2','GEAPA_BOARD_PROCEDURE_PDF_3','GEAPA_BOARD_PROCEDURE_PDF_4'].includes(d.renderer)&&hex(d.sourceHash)&&hex(d.sha256)&&Number.isSafeInteger(d.size)&&d.size>0&&d.size<=4194304&&d.storage==='PRIVATE_STORAGE','SCHEMA_INVALID');
   record.procedure.documentHistory=[...(p.old?.procedure.documentHistory||[]),...(p.old?.procedure.document?[{recordRevision:p.old.revision,descriptor:p.old.procedure.document}]:[])];N(record.procedure.documentHistory.length<=20,'SCOPE_TOO_LARGE');record.procedure.document=d;
  }
  if(record.versions)N(record.versions.length<=20,'SCOPE_TOO_LARGE');
  if(!r.input.action&&p.documentaryEvidence)record.documentaryEvidence=p.documentaryEvidence;
  let submitAfterSave=false;
  if(r.input.minutes){
   const nextMinutes=M.validate(get,o,r.input,p.old,auth,c);
   const nextCatalogDecision=r.input.catalogDecision?M.validateCatalogDecision(get,r.input.catalogDecision,Boolean(auth.delegatedMinuteGrant),r.input.minutes.access):null;
   record.minutes=nextMinutes;
   if(nextCatalogDecision)record.catalogDecision=nextCatalogDecision;
   const noContentDiff=!!(p.old?.minutes&&M.contentSignature(record)===M.contentSignature(p.old));
   if(noContentDiff&&r.input.submitAfterSave===true&&p.old.minutes.state==='DRAFT'){
    record={...p.old,revision:p.old.revision+1,updatedAt:now,actorPersonId:auth.actor.actor.h.id,operationId:r.operationId,minutes:{...p.old.minutes,state:'IN_REVIEW',submitted:{at:now,personId:auth.actor.actor.h.id,contentRevision:p.old.minutes.contentRevision,contentHash:M.hash(M.payload(p.old))},ackDeadline:null}};
    submitAfterSave=true;
   }else{
    N(!noContentDiff,'NO_EFFECTIVE_CHANGE');
    record.versions=[...(p.old?.versions||[]),...(p.old?.minutes?[{contentRevision:p.old.minutes.contentRevision,record:Object.fromEntries(Object.entries(p.old).filter(([k])=>k!=='versions'))}]:[])];N(record.versions.length<=20,'SCOPE_TOO_LARGE');
    if(r.input.submitAfterSave===true){
     M.enabled(c,'SUBMIT');control(get,o.config,o.identity,now,true,false,M.caps.SUBMIT);
     record.minutes={...record.minutes,state:'IN_REVIEW',submitted:{at:now,personId:auth.actor.actor.h.id,contentRevision:record.minutes.contentRevision,contentHash:M.hash(M.payload(record))},ackDeadline:null};
     submitAfterSave=true;
    }
   }
  }
  if(r.input.action==='ARCHIVE'&&record.minutes.fullText){N(typeof o.renderDocument==='function','CONFIG_CAPABILITY_DISABLED');const d=o.renderDocument(record,c.minutesPdfStorage===true);N(d.renderer===record.minutes.documentLayoutVersion&&d.sourceHash===record.minutes.archive.contentHash&&hex(d.sha256)&&Number.isSafeInteger(d.size)&&d.size>0&&d.size<=4194304,'SCHEMA_INVALID');record.minutes.archive.document=d;}
  const notifWrites=record.minutes?minuteNotificationWrites(get,o,r.input.action,p.old,record,submitAfterSave):[];
  if(record.kind==='BOARD_PROCEDURE'&&typeof f4MemberNotifications_==='function'){
   const NMod=f4MemberNotifications_(),ov=new Map(),touchedN=new Map();
   const emitProc=(pid,event,salt,body,meta={})=>{
    const opId=C.hash({kind:'PROC_NOTIF',opId:r.operationId,pid,event,salt}).slice(0,32);
    for(const w of NMod.emitWithOverlay(get,ov,{personId:pid,operationId:opId,event,body,targetRoute:'/admin/gestao-institucional/governance',category:'GOVERNANCA',metadata:{procedureId:id,procedureType:record.procedure.type,...meta}},now))touchedN.set(w.path,w);
   };
   if(r.input.action==='BP_CREATE'&&record.procedure.type==='VOLUNTARY_EXIT'){
    const comp=f4BoardProcedures_().composition(get,o,record.procedure.boardId);
    for(const pres of comp.people.filter(x=>x.functions.some(f=>f.roleKey==='PRESIDENTE'))){
     emitProc(pres.personId,'BOARD_VOLUNTARY_EXIT_NOTICE','ve_'+id,'Renúncia voluntária comunicada na gestão '+record.procedure.boardId+'. Consulte Procedimentos.');
    }
   }else if(r.input.action==='BP_CREATE'&&f4BoardProcedures_().isDisciplinary(record.procedure.type)){
    emitProc(record.procedure.target.personId,'BOARD_CONFIDENTIAL_NOTICE','disc_'+id,'Há uma comunicação institucional restrita aguardando sua ciência.');
   }
   for(const w of touchedN.values())notifWrites.push(w);
  }
  if(notifWrites.length&&typeof o.sealNotificationWrites==='function')o.sealNotificationWrites(notifWrites);
  N(p.old||v.records.length<100,'SCOPE_TOO_LARGE');const next={...v,revision:v.revision+1,records:p.old?v.records.map(x=>x.id===id?record:x):[...v.records,record]};N(JSON.stringify(next).length<500000,'SCOPE_TOO_LARGE');
  const effect=r.input.action==='BP_ENACT'?f4MemberMutationPlan_().planBoardProcedure(tx,{...o,validUntil:r.validUntil},p.old):(r.input.action==='BP_ADVISOR_UPDATE'&&p.advisorUpdate?.endDateChanged?f4MemberMutationPlan_().planAdvisorUpdate(tx,{...o,validUntil:r.validUntil},p.advisorUpdate):null);
  const grantRevWrites=[];
  if(r.input.action==='BP_ADVISOR_UPDATE'&&p.advisorUpdate?.affectedGrants?.length){
   const touchedSubj=new Set();
   for(const g of p.advisorUpdate.affectedGrants){
    const curG=get('memberExplicitGrants/'+g.id);
    if(!curG||curG.active===false)continue;
    if(g.updateAction==='REVOKE_ATTR_REMOVED'){
     grantRevWrites.push({path:'memberExplicitGrants/'+g.id,kind:'set',data:{...F.decode(F.encode(curG)),revision:(curG.revision||0)+1,active:false,revokedAt:now,revokedReason:'ATTRIBUTION_REMOVED'}});
    }else if(g.updateAction==='CLAMP_EXPIRY'){
     grantRevWrites.push({path:'memberExplicitGrants/'+g.id,kind:'set',data:{...F.decode(F.encode(curG)),revision:(curG.revision||0)+1,expiresAt:F.Timestamp.fromMillis(g.clampedExpiresAt)}});
    }
    if(C.id(g.granteePersonId))touchedSubj.add(g.granteePersonId);
   }
   for(const pid of [...touchedSubj].sort()){
    const s=get('memberAuthzSubjects/'+pid);
    if(s)grantRevWrites.push({path:'memberAuthzSubjects/'+pid,kind:'set',data:{...F.decode(F.encode(s)),revision:(s.revision||0)+1,authzEpoch:(s.authzEpoch||0)+1}});
   }
  }else if(r.input.action==='BP_ENACT'&&record.procedure.type==='ADVISOR_END'&&record.procedure.target?.functionId){
   const gIdx=get('memberExplicitGrantIndexes/'+record.procedure.target.personId);
   let revokedAny=false;
   for(const gid of (Array.isArray(gIdx?.grantIds)?gIdx.grantIds:[])){
    const curG=get('memberExplicitGrants/'+gid);
    if(curG&&curG.active!==false&&curG.granteeFunctionId===record.procedure.target.functionId){
     grantRevWrites.push({path:'memberExplicitGrants/'+gid,kind:'set',data:{...F.decode(F.encode(curG)),revision:(curG.revision||0)+1,active:false,revokedAt:now,revokedReason:'ADVISOR_ENDED'}});
     revokedAny=true;
    }
   }
   if(revokedAny){
    const s=get('memberAuthzSubjects/'+record.procedure.target.personId);
    if(s)grantRevWrites.push({path:'memberAuthzSubjects/'+record.procedure.target.personId,kind:'set',data:{...F.decode(F.encode(s)),revision:(s.revision||0)+1,authzEpoch:(s.authzEpoch||0)+1}});
   }
  }else if(r.input.action==='BP_ENACT'&&['ADMINISTRATIVE_DISMISSAL','DIRECTOR_DISMISSAL','VOLUNTARY_EXIT'].includes(record.procedure.type)&&record.procedure.target?.functionId&&typeof f4AdvisoryTransition_==='function'){
   const tr=f4AdvisoryTransition_().planBoardChangeTransitionCanonical(get,{boardId:record.procedure.boardId,boardTransitionDate:record.procedure.target.endDate||new Date(now-4*3600000).toISOString().slice(0,10),outgoingDirector:{personId:record.procedure.target.personId,functionId:record.procedure.target.functionId},advisors:[],now});
   const rev=f4AdvisoryTransition_().planDelegationRevocationWrites(get,tr,now);
   for(const w of rev.writes){
    if(w.path==='memberAuthorityControl/MEMBERS')continue; // Already bumped by member mutation plan!
    grantRevWrites.push({path:w.path,kind:'set',data:w.data});
   }
  }
  if(grantRevWrites.length&&typeof o.sealGrantRevocationWrites==='function')o.sealGrantRevocationWrites(grantRevWrites);
  const effectiveAction=r.input.action||(submitAfterSave?'MINUTE_SAVE_AND_SUBMIT':r.input.minutes?'MINUTE_SAVE':'DRAFT_SAVE');
  const grantRef=auth.delegatedMinuteGrant?{id:auth.delegatedMinuteGrant.grant.id,revision:auth.delegatedMinuteGrant.grant.revision,grantKind:auth.delegatedMinuteGrant.grant.grantKind,grantorPersonId:auth.delegatedMinuteGrant.grant.grantorPersonId,grantorFunctionId:auth.delegatedMinuteGrant.grant.grantorFunctionId}:null;
  const grantConsumeWrite=auth.delegatedMinuteGrant?.grant.singleUse===true?{path:'memberExplicitGrants/'+auth.delegatedMinuteGrant.grant.id,kind:'set',data:{...F.decode(F.encode(auth.delegatedMinuteGrant.grant)),revision:auth.delegatedMinuteGrant.grant.revision+1,singleUseConsumedAt:now,singleUseOperationId:r.operationId}}:null;
  if(grantConsumeWrite&&typeof o.sealGrantConsumeWrite==='function')o.sealGrantConsumeWrite(grantConsumeWrite);
  const result={state:'COMPLETED',operationId:r.operationId,recordId:id,action:effectiveAction,revision:next.revision,recordRevision:record.revision,contentRevision:record.minutes?.contentRevision??null,minuteState:record.minutes?.state||null,at:now,publicUpdate:false,formalApproval:false},receipt={schemaVersion:'institutional-governance-receipt-v1',projectId:o.config.projectId,executor:c.executor,ownerUid:o.identity.uid,operationId:r.operationId,digest:r.digest,epoch:c.epoch,commandType:TYPE,capability:cap,action:effectiveAction,state:'COMPLETED',result,at:now,...(grantRef?{grantRef}:{})},event={operationId:r.operationId,recordId:id,actorPersonId:record.actorPersonId,revision:record.revision,reason:f4BoardProcedures_().reason(r.input),at:now};
  const writes=[{path:PATH,data:next},{path:hp,data:{...history,events:[...history.events,event]}},{path:bucket,data:{windowStart:start,count:count+1}},{path:'commandExecutorOwners/'+r.operationId,data:{schemaVersion:'institutional-command-owner-v1',routeId:'INSTITUTIONAL_GOVERNANCE_DRAFT',operationId:r.operationId,commandType:TYPE,activityId:PATH,ownerUid:o.identity.uid,digest:r.digest,executor:c.executor,epoch:c.epoch,createdAt:F.Timestamp.fromMillis(now)}},{path:'institutionalGovernanceReceipts/'+r.operationId,data:receipt},{path:'institutionalGovernanceAudit/'+r.operationId,data:{...receipt,...event,before:p.old||null,after:record,policyRefs:auth.policies.map(x=>({id:x.id,revision:x.revision})),...(grantRef?{grantRef}:{})}}];
  const P=f4TransactionPlans_(),plan={kind:'INSTITUTIONAL_GOVERNANCE',aggregateId:'current',sourceWrites:writes.slice(0,2).map(w=>({...w,kind:'set'})),headWrites:[],claimWrites:[],projectionWrites:[],technicalWrites:[...writes.slice(2).map(w=>({...w,kind:'set'})),...notifWrites,...grantRevWrites,...(grantConsumeWrite?[grantConsumeWrite]:[])],deletes:[]};if(effect){for(const key of ['sourceWrites','headWrites','claimWrites','projectionWrites','technicalWrites','deletes'])plan[key].push(...effect.plan[key]);N(typeof o.sealMemberPlan==='function','CONFIG_CAPABILITY_DISABLED');o.sealMemberPlan(effect.plan);result.enactment=record.procedure.enactment;}
  return P.applyMutationPlan(tx,P.finalize(tx,plan,result,now,Math.min(auth.validUntil,r.validUntil)),o.clock());
 }
 function read(get,o){const now=o.clock(),c=get(CONTROL);let auth;try{auth=f4InstitutionalPolicies_(get,o.identity,now,get('institutionalDirectoryControl/current').policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/governance');N(auth.mask.includes('summary')&&auth.mask.includes('fields'),'AUTHORIZATION_DENIED');}catch(e){
  // PERM-02: Allow an advisor holding an active assigned common-minute draft grant
  // to read ONLY their assigned draft minute(s) via the normal governance reader.
  if(!(c?.delegatedGrantsEnabled===true&&['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED'].includes(e.code)))throw e;
  const actor=f4MemberAuthz_().identify(get,o.identity.uid,now);
  const pid=actor.binding?.idPessoa;
  const idx=pid?get('memberExplicitGrantIndexes/'+pid):null;
  const vAll=state(get),M=f4InstitutionalMinutes_();
  const assigned=[];
  for(const rec of vAll.records){
   if(!rec.minutes||rec.minutes.access!=='BOARD'||!['DRAFT','CORRECTIONS_REQUESTED'].includes(rec.minutes.state))continue;
   if(!idx?.grantIds?.length)continue;
   try{
    const dg=M.resolveAssignedMinuteGrant(get,actor,rec.id,now);
    if(dg&&dg.eval?.authorized===true){
     assigned.push({...rec,actions:['EDIT'],pending:[],delegatedReadOnlyGrant:{id:dg.grant.id,expiresAt:dg.eval.expiresAt}});
    }
   }catch(_err){}
  }
  N(assigned.length>0,'AUTHORIZATION_DENIED');
  return {records:assigned,pagination:{page:1,pages:1,total:assigned.length},routineDraftSaveEnabled:true,procedureOptions:{roles:[],responsibleFunctions:[]},procedurePeople:[],procedureTypes:[],documentManagement:{canManageNormFiles:false,canVerifyLinks:false,targets:[],normFiles:[]},documentFilesEnabled:false,normativeVersions:[],catalogDeliberationOptions:null,revision:vAll.revision,canEdit:false,canCreateMinute:false,delegatedMinuteView:true,boards:[...new Set(assigned.map(r=>r.minutes.boardId))].map(id=>({id,name:get('memberGovernanceBoards/'+id)?.name||id})),history:[],publicationEnabled:false,formalApprovalEnabled:false};
 }const v=state(get),h=get('institutionalGovernanceHistory/current'),M=f4InstitutionalMinutes_();let canEdit=false;const permitted={};for(const cap of [CAP,...new Set(Object.values(M.caps)),...Object.values(f4InstitutionalDocumentManagement_().caps),...new Set(Object.values(f4BoardProcedures_().caps))])try{control(get,o.config,o.identity,now,true,true,cap);permitted[cap]=true;}catch(e){if(!['ACCESS_REVOKED','AUTHORIZATION_DENIED','PILOT_DISABLED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}canEdit=!!permitted[CAP];const records=v.records.filter(r=>!auth.technical||r.devTechnicalOwnerUid===o.identity.uid).filter(r=>f4InstitutionalDocumentManagement_().readable(get,o,r,auth)).map(r=>{if(r.kind==='BOARD_PROCEDURE')return f4BoardProcedures_().view(get,o,r,auth,get(CONTROL));if(!r.minutes)return r;const m=r.minutes,person=auth.actor.actor.h.id,canManifest=!!(c?.minutesV1Enabled&&permitted[M.caps.APPROVE_SIGN]),ev=M.evaluate(r,now,person,canManifest),presence=m.attendance.find(p=>p.personId===person)?.presence,actions=[];const allow=(a,yes)=>{if(yes&&c?.minutesV1Enabled&&c.minutesActions?.includes(a)&&permitted[M.caps[a]])actions.push(a);};allow('EDIT',m.state!=='ARCHIVED');allow('SUBMIT',m.state==='DRAFT');allow('ARCHIVE',ev.archiveEligible);for(const action of ['APPROVE_SIGN','ACKNOWLEDGE','REQUEST_CORRECTION','OBSERVE'])allow(action,m.state==='IN_REVIEW'&&!!presence&&!m.manifestations.some(x=>x.personId===person&&x.action===action&&x.contentRevision===m.contentRevision)&&(action!=='APPROVE_SIGN'||presence==='PRESENT')&&(action!=='ACKNOWLEDGE'||presence==='ABSENT'&&!ev.deadlineElapsed));return {...r,actions,pending:ev.pendingNames,myStatus:ev.myStatus,manifestationBoard:ev.board,summary:ev.summary,presentation:{myAction:ev.myStatus?.needsMyAction===true}};});let normativeVersions=[];try{const na=f4InstitutionalPolicies_(get,o.identity,now,get('institutionalDirectoryControl/current').policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/norms');N(na.mask.includes('fields')&&na.mask.includes('canonical'),'AUTHORIZATION_DENIED');normativeVersions=(get('institutionalDirectory/norms')?.records||[]).filter(r=>r.visibility==='BOARD'&&r.canonical?.path?.startsWith('institutionalNormVersions/')).map(r=>{const n=get(r.canonical.path);return n&&C.rev(n.revision)&&(c?.documentaryLinksEnabled||c?.normFilesEnabled||c?.documentaryVerificationEnabled)&&c.documentaryNormVersionIds?.includes(n.id)?{id:n.id,label:r.title+' · '+n.version,revision:n.revision,hash:hash(n)}:null;}).filter(Boolean);}catch(e){if(!['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}const page=f4InstitutionalDocumentaryLinks_().page(records.filter(r=>!r.kind||r.kind==='BOARD_PROCEDURE'),o.governanceQuery);let catalogDeliberationOptions=null;if(typeof f4RoleCompetencyCatalog_==='function'){const Cat=f4RoleCompetencyCatalog_(),toMs=x=>x&&typeof x.toMillis==='function'?x.toMillis():x;const pIdx=get('institutionalRoleCompetencyCatalogProposalIndexes/current');const cIdx=get('institutionalRoleCompetencyCatalogIndexes/current');const proposals=(pIdx?.ids||[]).map(id=>get('institutionalRoleCompetencyCatalogProposals/'+id)).filter(pr=>pr&&pr.status==='PROPOSED').map(pr=>{const expMs=toMs(pr.expiresAt);return {proposalId:pr.proposalId,revision:pr.revision,sourceVersionId:pr.sourceVersionId,targetVersionId:pr.targetVersionId,effectiveFrom:pr.effectiveFrom,expiresAt:expMs,approvedContentHash:Cat.computeCatalogApprovalHash(pr.proposedRoles,pr.effectiveFrom,expMs),justification:pr.justification||pr.reason||''};});const catalogs=(cIdx?.ids||[]).map(id=>get('institutionalRoleCompetencyCatalogs/'+id)).filter(Boolean).map(cat=>({versionId:cat.versionId,revision:cat.revision,active:cat.active===true,approvalHash:Cat.computeCatalogApprovalHash(cat.roles,null,null)}));catalogDeliberationOptions={proposals,catalogs};}return {...page,routineDraftSaveEnabled:true,procedureOptions:permitted.INSTITUTIONAL_BOARD_PROPOSE?f4BoardProcedures_().options(get,o,auth,c):{roles:[],responsibleFunctions:[]},procedurePeople:permitted.INSTITUTIONAL_BOARD_PROPOSE?f4BoardProcedures_().candidates(get,o,auth,c):[],procedureTypes:c?.boardProcedures?.enabled&&permitted.INSTITUTIONAL_BOARD_PROPOSE?Object.entries(f4BoardProcedures_().types).filter(([id,t])=>c.boardProcedures.types.includes(id)&&(!t.president||auth.actor.derived.currentDirectors.some(f=>f.roleKey==='PRESIDENTE'))).map(([id,t])=>({id,label:t.label,basis:t.basis,rule:t.rule,allowedDays:c.boardProcedures.votingDaysByType?.[id]||[7],...(id==='EXTRAORDINARY_EXTENSION'?{flowVersion:2}:{})})):[],documentManagement:{canManageNormFiles:!!permitted.INSTITUTIONAL_NORM_DOCUMENT_MANAGE&&c?.normFilesEnabled===true,canVerifyLinks:!!permitted.INSTITUTIONAL_DOCUMENTARY_VERIFY&&c?.documentaryVerificationEnabled===true,targets:records.filter(r=>r.documentaryEvidence).map(r=>({id:r.id,revision:r.revision,hash:hash(v.records.find(t=>t.id===r.id)),title:r.title,documentaryEvidence:r.documentaryEvidence,attachments:(r.attachments||[]).filter(f=>f.sha256===r.documentaryEvidence.sourceSha256),relations:r.documentaryEvidence.relations,reviewHistory:records.filter(t=>t.kind==='DOCUMENTARY_LINK_REVIEW'&&t.review.targetId===r.id),reviews:f4InstitutionalDocumentManagement_().reviews(records,v.records.find(t=>t.id===r.id)).filter(t=>{const n=get('institutionalNormVersions/'+t.review.norm.id);return n?.revision===t.review.norm.revision&&hash(n)===t.review.norm.hash;})})),normFiles:records.filter(r=>r.kind==='NORM_DOCUMENT_FILES')},documentFilesEnabled:c?.documentFilesEnabled===true,normativeVersions,catalogDeliberationOptions,revision:v.revision,canEdit,canCreateMinute:canEdit&&c?.minutesV1Enabled===true&&c.minutesActions?.includes('CREATE'),boards:[...new Set(auth.actor.derived.currentDirectors.map(f=>f.idDiretoria))].map(id=>{const b=get('memberGovernanceBoards/'+id);return {id,name:b?.name||id,startDate:b?.startDate||null,endDate:b?.endDate||null};}),records:page.records,history:(h?.events||[]).filter(e=>page.records.some(r=>r.id===e.recordId)),publicationEnabled:false,formalApprovalEnabled:false};}

 function document(get,o,id){const K=f4MemberAuthzContracts_().need;K(get('institutionalDirectoryControl/current')?.enabled===true,'ACCESS_REVOKED');const a=f4InstitutionalPolicies_(get,o.identity,o.clock(),get('institutionalDirectoryControl/current').policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/governance');K(a.mask.includes('summary')&&a.mask.includes('fields'),'AUTHORIZATION_DENIED');const r=state(get).records.find(r=>r.id===id);K(r&&(!a.technical||r.devTechnicalOwnerUid===o.identity.uid)&&f4InstitutionalDocumentManagement_().readable(get,o,r,a),'AUTHORIZATION_DENIED');return r;}
 return {PATH,CONTROL,TYPE,CAP,hash,state,control,prepare,preview,digest,status,execute,read,document};
}
