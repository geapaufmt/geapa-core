// Existing presentation cards and title/axis forms. A stable unit selector also
// represents the pre-approval stage; it never creates C10 just to display a card.
function f4ActivitiesPresentationCompat_(options){
 const M=f4ActivitiesModel_(),N=M.need,C=f4Core_(),F=f4Firestore_(),db=F.connect(options.config),ports=options.ports,clock=options.clock||Date.now,cache=new Map();
 let materialOnly=false;const calendarManagers=new Set();
 const get=p=>{if(!cache.has(p))cache.set(p,db.get(p));return cache.get(p)},doc=r=>r?.kind&&r.kind!=='NONE'?get(M.path(r)):null;
 function prefetch(paths){const missing=[...new Set(paths)].filter(p=>!cache.has(p));for(let i=0;i<missing.length;i+=180){const batch=missing.slice(i,i+180),values=db.getMany(batch);batch.forEach((p,j)=>cache.set(p,values[j]));}}
 function all(collection,filters=[]){let cursor,rows=[];for(let page=0;page<50;page++){const next=db.query({collection,filters,limit:20,order:[{field:'__name__',direction:'ASCENDING'}],...(cursor?{cursor:[cursor]}:{})});for(const r of next){cache.set(collection+'/'+r.data.id,r.data);rows.push(r.data);}if(next.length<20)return rows;cursor=new F.DocumentReference('projects/'+options.config.projectId+'/databases/(default)/documents/'+(f4DevBoundary_().root?f4DevBoundary_().root+'/':'')+collection+'/'+next[next.length-1].data.id);}N(false,'SCOPE_TOO_LARGE','PRESENTATION_LIST_REQUIRES_PAGING');}
 function unit(id){N(typeof id==='string'&&id.startsWith('APU_')&&M.id(id.slice(4)),'VALIDATION_ERROR');const u=get('presentationUnitHeads/'+id.slice(4));N(u?.personRef&&u.cycleRef,'UNRESOLVED_DEPENDENCY');return u;}
 function authorize(u,board){return ports.readAuthority([M.path(M.ref('unit',u.id))],!board,board?'PRESENTATION_BOARD_READ':materialOnly?'PRESENTATION_MATERIAL_READ_SELF':'PRESENTATION_SELF_READ',board?'PRESC_'+u.cycleRef.id:undefined);}
 function hydrate(units,board){
  prefetch(units.flatMap(u=>[u.cycleRef,u.assignmentRef,u.thematicRequestRef,u.presentationRef,u.currentDynamicProposalRef,u.dynamicOccupancyRef,u.lastThemeRegularizationRef].filter(Boolean).map(M.path).concat(board?['memberAggregateHeads/'+u.personRef.id,'memberIdentities/'+u.personRef.id,'memberPortalProfiles/'+u.personRef.id]:[])));
  prefetch(units.flatMap(u=>{const c=doc(u.cycleRef),a=doc(u.assignmentRef),t=doc(u.thematicRequestRef),p=doc(u.presentationRef);return [c?.currentConfigRef,a?.sessionRef,t?.lastValidationRef,t?.workflowState==='PAUSED'?t.correctionCaseRef:null,p?.realizationRef,p?.finalConfirmationRef,p?.materialRequirementRef].filter(Boolean).map(M.path);}));
  prefetch(units.flatMap(u=>{const c=doc(u.cycleRef),openCycle=c?.status==='OPEN'&&c?.recordMode!=='HISTORICAL_PARTIAL',t=doc(u.thematicRequestRef),p=doc(u.presentationRef),r=doc(p?.materialRequirementRef);return [u.documentaryTheme?.principalAxisRef,u.documentaryTheme?.secondaryAxisRef,t?.principalAxisRef,t?.secondaryAxisRef,t?.candidate?.principalAxisRef,t?.candidate?.secondaryAxisRef,r?.currentSubmissionRef,r?.currentReviewRef,r?.currentRegularizationRef,...(openCycle&&r&&!r.currentRegularizationRef?[r.currentCorrectionRequestRef,r.uploadPolicyRef]:[])].filter(ref=>ref&&ref.kind!=='NONE').map(M.path);}));
  prefetch(units.flatMap(u=>{const c=doc(u.cycleRef);if(c?.status!=='OPEN'||c?.recordMode==='HISTORICAL_PARTIAL')return [];const pr=doc(u.presentationRef),rq=doc(pr?.materialRequirementRef),request=rq&&!rq.currentRegularizationRef&&doc(rq.currentCorrectionRequestRef),submission=rq&&!rq.currentRegularizationRef&&doc(rq.currentSubmissionRef);return [request?.opportunityRef,submission?.correctionOpportunityRef].filter(Boolean).map(M.path);}));
 }
 const titleStatus=s=>({ANALYSIS:'ENVIADO',PAUSED:'AJUSTE_SOLICITADO',WAITING:'AGUARDANDO_VAGA',APPROVED:'APROVADO',REJECTED:'REPROVADO',WITHDRAWN:'CANCELADO'}[s]||'PENDENTE');
 function row(u,board,opts={}){
  const c=doc(u.cycleRef),cfg=f4CycleEffectiveConfiguration_(doc(c?.currentConfigRef),get),a=doc(u.assignmentRef),s=doc(a?.sessionRef),t=doc(u.thematicRequestRef),pr=doc(u.presentationRef),rz=doc(pr?.realizationRef),rq=doc(pr?.materialRequirementRef),review=doc(rq?.currentReviewRef),validation=doc(t?.lastValidationRef),flow=t?.workflowState==='PAUSED'?doc(t.correctionCaseRef):null,content=u.documentaryTheme?f4ActivitiesDocumentaryTheme_(u,t,pr):t?.candidate||{},axis=content.principalAxisRef||t?.principalAxisRef,secondary=content.secondaryAxisRef||t?.secondaryAxisRef;
  const active=!!cfg?.approved&&c.status==='OPEN',scheduled=a&&['ACTIVE','CONFIRMED'].includes(a.status),inTime=!scheduled||s&&(f4CycleParameters_().dateAvailable(cfg.parameters,'thematicMinimumDays',M.day(clock()),s.civilDate)||f4ActivitiesPreagenda_().availableDeadline({get,now:clock()},s,'THEME',u)),complement=t?.workflowState==='PAUSED'&&flow?.state==='OPEN'&&flow.nonMaterial===true;
  const editable=active&&!rz?.recognized&&(scheduled||cfg.parameters.early)&&(!t||!['WAITING','WITHDRAWN'].includes(t.workflowState))&&(complement||inTime);
  const currentTitle=pr&&f4ActivitiesTitleIsCurrent_(pr,t,doc(pr.finalConfirmationRef))?pr.title:content.titleOrObject||'';
  const activity=s?.activityRef&&doc(s.activityRef),calendar=activity?f4ActivityAcademicMetadata_(activity,get):{academicSemesterId:null,academicSemesterLabel:'',historicalSemesterLabel:'',semesterResolution:'UNDEFINED',rotuloSemestre:''};
  const dto={...calendar,cycleId:u.cycleRef.id,cycleLabel:c?.cycleLabel||u.cycleRef.id,canonicalPresentationId:pr?.id||'',idApresentacao:'APU_'+u.id,idAtividade:s?.activityRef?.id||'',dataAtividade:scheduled?s?.civilDate||'':'',tema:currentTitle,tituloApresentacao:currentTitle,resumoTema:content.summary||'',eixoTematicoPrincipal:axis?.kind==='NONE'?'':axis?.id||'',eixoPrincipalObrigatorio:!f4CycleParameters_().isManaged(cfg?.parameters)||cfg.parameters.principalAxisRequired!==false,eixoSecundarioPermitido:!f4CycleParameters_().isManaged(cfg?.parameters)||cfg.parameters.secondaryAxisEnabled===true,eixoTematicoSecundario:secondary?.kind==='NONE'?'':secondary?.id||'',statusTituloEixo:titleStatus(t?.workflowState),statusApresentacao:rz?.recognized?'REALIZADA':scheduled?'AGENDADA':'AGUARDANDO_AGENDAMENTO',statusMaterial:rq?.currentRegularizationRef?(doc(rq.currentRegularizationRef)?.basisKind==='EXCEPTION'?'DISPENSADO':'APROVADO'):review?.outcome==='CORRECTABLE_DEFECT'?'AJUSTE_SOLICITADO':rq?.currentSubmissionRef?(doc(rq.currentSubmissionRef)?.predecessorSubmissionRef?'REENVIADO':'RECEBIDO'):'PENDENTE',mensagemTituloEixo:t?.workflowState==='PAUSED'?flow?.terms?.reason||validation?.reason||'':validation?.reason||'',observacaoPublica:validation?.reason||'',acoesMembro:{podeEditarTituloEixo:!!editable&&!materialOnly,podeEnviarMaterial:false,podeReenviarMaterial:false,podeAbrirMaterial:false,podeEnviarFotoReuniao:false,podeReenviarFotoReuniao:false,podeAbrirFotoReuniao:false,podeAbrirPastaAtividade:false}};
  if(board){const person=get('memberIdentities/'+u.personRef.id),head=get('memberAggregateHeads/'+u.personRef.id),profile=get('memberPortalProfiles/'+u.personRef.id),pending=t?.workflowState==='ANALYSIS',decidable=pending&&t?.candidate?.materiality!=='UNDECIDED';const fullName=profile&&head&&profile.sourceRevision===head.revision?profile.displayLabel:person?.displayName||'';const social=typeof profile?.socialName==='string'&&profile.socialName.trim()?profile.socialName.trim():undefined;const nick=profile&&head&&profile.sourceRevision===head.revision&&profile.nickname?profile.nickname:undefined;const pref=profile&&head&&profile.sourceRevision===head.revision&&profile.preferredName?profile.preferredName:undefined;dto.nomeApresentador=social||fullName;dto.everydayNameApresentador=typeof f4MemberNames_==='function'?f4MemberNames_().everydayName({fullName,givenNames:person?.givenNames,familyNames:person?.familyNames,socialName:social,nickname:nick,preferredName:pref}):(social||nick||pref||fullName);if(!social&&person&&Object.hasOwn(person,'givenNames')){dto.givenNamesApresentador=person.givenNames;dto.familyNamesApresentador=person.familyNames;}if(social)dto.socialNameApresentador=social;if(nick)dto.nicknameApresentador=nick;if(pref)dto.nomePreferenciaApresentador=pref;if(person?.institutionalCode)dto.institutionalCodeApresentador=person.institutionalCode;dto.idPessoaPrincipal=u.personRef.id;dto.observacaoInterna=validation?.internalReason||'';dto.acoesGestao={podeAprovarTituloEixo:!!decidable,podeSolicitarAjusteTituloEixo:!!pending,podeReprovarTituloEixo:!!pending,podeEditarAprovarTituloEixo:!!pending};}
  if(board&&pr){dto.canonicalRealizationAvailable=true;dto.realizacaoPendente=!rz?.recognized&&!!scheduled&&!!s&&M.gap(s.civilDate,M.day(clock()))>=0;}
  dto.canonicalCompatibilityAvailable=!materialOnly&&cfg?.approved&&((cfg.parameters.shared===true&&c.status==='OPEN'&&s?.slots.length===2)||!!s?.compatibilityRef);
  dto.canonicalCalendarAvailable=!materialOnly&&cfg?.approved&&c?.status==='OPEN'&&!rz?.recognized;dto.agendaPendente=board&&calendarManagers.has(u.id)&&dto.canonicalCalendarAvailable&&!u.assignmentRef;
  dto.canonicalDynamicAvailable=!materialOnly&&!!(cfg?.approved&&cfg.parameters.dynamic||u.currentDynamicProposalRef||u.dynamicOccupancyRef);dto.dinamicaPendente=board&&(doc(u.currentDynamicProposalRef)?.state==='OPEN'||doc(u.dynamicOccupancyRef)?.state==='ACTIVE');
  dto.canonicalFinalizationAvailable=!materialOnly&&!!pr;
  dto.canonicalBasis={unitRevision:u.revision,thematicRevision:t?.revision||0};
  dto.canonicalThemeWithdrawalAvailable=!board&&!materialOnly&&!!t&&['ANALYSIS','PAUSED','WAITING'].includes(t.workflowState)&&!!editable&&ports.commandConfigured('THEME_WITHDRAW');
  const activeTheme=u.extraordinaryTheme?.status==='ACTIVE',themeMode=rz?.recognized&&rz.occurred?'REALIZED':a?.status==='CONFIRMED'&&s?.civilDate>=M.day(clock())?'SCHEDULED':null;
  dto.regularizacaoTema={status:u.extraordinaryTheme?.status||'NONE',mode:themeMode,reason:u.extraordinaryTheme?.reason||'',recordedAt:u.extraordinaryTheme?.endedAt?new Date(M.ms(u.extraordinaryTheme.endedAt)).toISOString():null};
  dto.acoesMembro.podeRegularizarTituloEixo=!board&&!materialOnly&&activeTheme&&u.extraordinaryTheme.mode===themeMode&&ports.commandAccess('THEME_REGULARIZE',[M.ref('unit',u.id)],'SELF');
  const addendum=doc(u.lastThemeRegularizationRef);if(addendum?.kind==='THEME_EXTRAORDINARY_SUBMITTED'&&addendum.mode==='REALIZED')dto.registroPosteriorTema={title:addendum.content?.titleOrObject||'',summary:addendum.content?.summary||'',principalAxisId:addendum.content?.principalAxisRef?.id||'',secondaryAxisId:addendum.content?.secondaryAxisRef?.id||'',recordedAt:new Date(M.ms(addendum.recordedAt)).toISOString(),channel:addendum.submissionChannel,status:'RECORDED_NOT_APPROVED'};
  if(board){dto.acoesGestao.podeRegistrarRegularizacaoTema=!!themeMode&&(themeMode==='REALIZED'||!u.membershipExit)&&ports.commandAccess('THEME_REGULARIZE_ADMIN',[M.ref('unit',u.id)]);dto.acoesGestao.podeAutorizarRegularizacaoTema=false;dto.acoesGestao.podeRevogarRegularizacaoTema=activeTheme&&ports.commandAccess('THEME_EXTRAORDINARY_REVOKE',[M.ref('unit',u.id)]);}
  dto.canonicalMaterialityAvailable=board&&!!t&&['ANALYSIS','WAITING'].includes(t.workflowState)&&t.candidate?.materiality==='UNDECIDED'&&ports.commandAvailable('THEME_MATERIALITY_DECIDE','PRESC_'+u.cycleRef.id);
  if(rq){dto.canonicalMaterialBasis={unitRevision:u.revision,requirementRevision:rq.revision};const activeCycle=c?.status==='OPEN'&&c?.recordMode!=='HISTORICAL_PARTIAL',hasResolvedMaterial=!!rq.currentRegularizationRef,opportunity=(activeCycle&&!hasResolvedMaterial)?doc(doc(rq.currentCorrectionRequestRef)?.opportunityRef||doc(rq.currentSubmissionRef)?.correctionOpportunityRef):null,canCorrect=opportunity?.status==='OPEN'&&opportunity.notifiedAt&&clock()<=M.ms(opportunity.dueAt),policy=(activeCycle&&!hasResolvedMaterial&&(!rq.openCorrectionCount||canCorrect||opportunity?.status==='AWAITING_NOTICE'))?doc(rq.uploadPolicyRef):null,canAcknowledge=opportunity?.status==='AWAITING_NOTICE'&&clock()<M.ms(opportunity.dueAt)&&policy?.portalCorrectionNotice?.approved&&policy.portalCorrectionNotice.channel==='PORTAL_EXPLICIT_ACK',enabled=activeCycle&&(!rq.openCorrectionCount||canCorrect||canAcknowledge)&&policy?.approved&&policy.active&&policy.workspace?.enabled===true&&!hasResolvedMaterial;dto.acoesMembro.podeEnviarMaterial=!!enabled&&!rq.currentSubmissionRef;dto.acoesMembro.podeReenviarMaterial=!!enabled&&!!rq.currentSubmissionRef;if(board){const reviewPol=(activeCycle&&rq.currentSubmissionRef&&!hasResolvedMaterial)?(policy||doc(rq.uploadPolicyRef)):null,rule=reviewPol?.portalReview,configured=rule?.approved&&rule.mode==='COMPLETE_FILE_REVIEW'&&Array.isArray(rule.coveredItemIds)&&rq.items.length===rule.coveredItemIds.length&&rq.items.every(i=>rule.coveredItemIds.includes(i.itemId));Object.assign(dto.acoesGestao,{podeAprovarMaterial:!!configured&&!!rq.currentSubmissionRef&&!hasResolvedMaterial&&(!rq.openCorrectionCount||!!doc(rq.currentSubmissionRef)?.correctionOpportunityRef),podeSolicitarAjusteMaterial:!!configured&&!!rq.currentSubmissionRef&&!hasResolvedMaterial&&(!rq.openCorrectionCount||opportunity?.status==='AWAITING_NOTICE'&&clock()>=M.ms(opportunity.dueAt)),podeDispensarMaterial:!!configured&&!hasResolvedMaterial&&!rq.openCorrectionCount});dto.observacaoInternaMaterial=review?.internalReason||'';}dto.mensagemMaterial=(review?.reason||'')+(opportunity?.status==='AWAITING_NOTICE'?' Aguardando confirmação de ciência da oportunidade de correção.':'');if(opportunity){if(board&&opportunity.status==='AWAITING_NOTICE'&&clock()>=M.ms(opportunity.dueAt))dto.canonicalCorrectionTermsRevision=opportunity.revision;dto.canonicalMaterialOpportunityId=opportunity.id;if(canAcknowledge)dto.canonicalCorrectionNotice={opportunityId:opportunity.id,opportunityRevision:opportunity.revision,dueAt:M.ms(opportunity.dueAt)};dto.prazoCorrecao=opportunity.dueAt?new Date(M.ms(opportunity.dueAt)).toISOString():'';dto.statusOportunidadeCorrecao=opportunity.status;}}
  const submission=doc(rq?.currentSubmissionRef);if(submission?.artifactRefs?.length===1){dto.canonicalMaterialFile=true;dto.acoesMembro.podeAbrirMaterial=true;}
  if(submission?.publicAvailabilityAuthorization){
   const paAuth=submission.publicAvailabilityAuthorization;
   const avState=submission.id?get('presentationMaterialAvailabilityStates/'+submission.id):null;
   const revoked=avState?.status==='REVOKED';
   dto.publicAvailabilityAuthorization={authorized:revoked?false:(paAuth.authorized===true),originalAuthorized:paAuth.authorized===true,effectiveStatus:revoked?'REVOKED':(paAuth.authorized===true?'AUTHORIZED':'DECLINED'),meaning:revoked?'PUBLIC_MATERIAL_AVAILABILITY_REVOKED':(paAuth.meaning||''),instrumentId:paAuth.instrumentId||'',versionId:paAuth.versionId||'',...(paAuth.versionNumber?{versionNumber:paAuth.versionNumber}:{}),versionBindingKey:paAuth.versionBindingKey||'',purposeId:paAuth.purposeId||'',recordedAt:paAuth.recordedAt?new Date(M.ms(paAuth.recordedAt)).toISOString():null,...(revoked&&avState?.revokedAt?{revokedAt:new Date(M.ms(avState.revokedAt)).toISOString(),revocationId:avState.revocationId||null}:{})};
  }
  if(!opts.listProjection&&typeof f4DocumentManifestations_==='function'){
   const paPolicy=f4DocumentManifestations_().presentationPublicAvailabilityPolicy(get,options.config,clock());
   if(paPolicy.enabled&&paPolicy.policyAvailable&&!board){dto.publicAvailabilityPolicy=paPolicy;}
  }
  dto.classificacaoMaterial=dto.statusMaterial==='APROVADO'||dto.statusMaterial==='DISPENSADO'?'CONFERIDO_OU_APROVADO':rq?.currentRegularizationRef?'REGULARIZADO_POS_REALIZACAO':['RECEBIDO','REENVIADO','EM_ANALISE','AJUSTE_SOLICITADO'].includes(dto.statusMaterial)?(submission?.artifactRefs?.length===1?'SUBMETIDO_MEMBRO_REVISAO':'INACESSIVEL_OU_INCONSISTENTE'):'PENDENTE';
  dto.eixoTematicoPrincipalRotulo=doc(axis)?.label||doc(axis)?.name||dto.eixoTematicoPrincipal;
  dto.eixoTematicoSecundarioRotulo=doc(secondary)?.label||doc(secondary)?.name||dto.eixoTematicoSecundario;
  if(pr&&!materialOnly){const cycleOpenPhoto=c?.status==='OPEN'&&c?.recordMode!=='HISTORICAL_PARTIAL',photo=pr.photo,{policy}=(cycleOpenPhoto||pr.photoPolicyRef||photo)?f4ActivitiesPhotoPolicy_(get,pr):{policy:null},enabled=policy?.approved&&policy.active&&policy.usage==='PRESENTATION_PHOTO',mutable=!photo||['SUBMITTED','CORRECTION_REQUESTED'].includes(photo.state);dto.canonicalPhotoRevision=photo?.revision||0;dto.fotoReuniaoObrigatoria=!!enabled&&policy.required===true;dto.statusFotoReuniao=!enabled?'NAO_SE_APLICA':photo?({SUBMITTED:'RECEBIDO',CORRECTION_REQUESTED:'AJUSTE_SOLICITADO',APPROVED:'APROVADO',DISPENSED:'DISPENSADO'}[photo.state]||'PENDENTE'):(policy.required===true?'PENDENTE':'OPCIONAL');dto.linkFotoReuniao=photo?.link||'';dto.canonicalPhotoFile=!!photo?.artifactRef;dto.mensagemFotoReuniao=photo?.reason||'';Object.assign(dto.acoesMembro,{podeEnviarFotoReuniao:!!enabled&&policy.allowMemberUpload===true&&mutable&&!photo,podeReenviarFotoReuniao:!!enabled&&policy.allowMemberUpload===true&&mutable&&!!photo,podeAbrirFotoReuniao:!!photo?.artifactRef||!!photo?.link});if(board)Object.assign(dto.acoesGestao,{podeEnviarFotoReuniao:!!enabled&&policy.allowBoardUpload===true&&mutable,podeEnviarFotoReuniaoGestao:!!enabled&&policy.allowBoardUpload===true&&mutable,podeAprovarFotoReuniao:!!enabled&&policy.allowBoardReview===true&&photo?.state==='SUBMITTED',podeSolicitarAjusteFotoReuniao:!!enabled&&policy.allowBoardReview===true&&photo?.state==='SUBMITTED',podeDispensarFotoReuniao:!!enabled&&policy.allowBoardReview===true&&mutable});}
  if(board){
   const scope='PRESC_'+u.cycleRef.id,available=command=>ports.commandAvailable(command,scope),actions=dto.acoesGestao||{};
   for(const key of ['podeAprovarTituloEixo','podeSolicitarAjusteTituloEixo','podeReprovarTituloEixo','podeEditarAprovarTituloEixo'])actions[key]=!!actions[key]&&available('THEME_VALIDATE');
   for(const key of ['podeAprovarMaterial','podeSolicitarAjusteMaterial'])actions[key]=!!actions[key]&&available('MATERIAL_REVIEW');
   actions.podeDispensarMaterial=!!actions.podeDispensarMaterial&&available('MATERIAL_EXCEPTION');
   for(const key of ['podeEnviarFotoReuniao','podeEnviarFotoReuniaoGestao'])actions[key]=!!actions[key]&&available('PHOTO_SUBMIT');
   for(const key of ['podeAprovarFotoReuniao','podeSolicitarAjusteFotoReuniao','podeDispensarFotoReuniao'])actions[key]=!!actions[key]&&available('PHOTO_REVIEW');
   dto.canonicalRealizationAvailable=!!dto.canonicalRealizationAvailable&&available('REALIZATION_RECOGNIZE');
   dto.realizacaoPendente=!!dto.realizacaoPendente&&dto.canonicalRealizationAvailable;
  }
  const unitDiag=board&&!opts.listProjection?f4PresentationRegularizationDiagnostic_({kind:'unit',u,activity,session:s,get,ports,clock,board}):null;
  if(board&&unitDiag){
   dto.realizacaoAtividadePendente=!!unitDiag.realizacaoAtividadePendente;
   dto.diagnosticoRegularizacao=unitDiag;
   if(dto.acoesGestao.podeRegistrarRegularizacaoTema){
    dto.regularizacaoDocumental=unitDiag.secoes;
    dto.acoesGestao.podeRegistrarRegularizacaoTema=unitDiag.elegivel;
   }
  }
  return dto;
 }
 function historicalPresentationRow(pr,board,activityArg,artifactsArg){
  const activity=activityArg||(pr.activityRef?.resolution==='RESOLVED'&&doc(pr.activityRef.ref));
  N(pr?.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity&&activity,'UNRESOLVED_DEPENDENCY');
  const evidence=pr.provenanceHead&&doc(pr.provenanceHead),literal=evidence?.literal||{},text=k=>typeof literal[k]==='string'?literal[k].trim():'';
  const personId=pr.personRef?.resolution==='RESOLVED'?pr.personRef.ref.id:null,person=personId&&get('memberIdentities/'+personId);
  const files=artifactsArg||all('presentationArtifacts',[{field:'activityRef',op:'EQUAL',value:{resolution:'RESOLVED',ref:{kind:'activity',id:activity.id}}}]).filter(v=>v.presentationRef?.ref?.id===pr.id);
  const links={};
  for(const file of files){const e=file.provenanceHead&&doc(file.provenanceHead),kind=e?.literal?.TIPO_ARQUIVO_ATIVIDADE;if(kind&&file.link&&!links[kind])links[kind]=file.link;}
  const cycRef=activity.cycleRef?.kind==='cycle'?activity.cycleRef:null,c=cycRef&&doc(cycRef),cfg=c&&f4CycleEffectiveConfiguration_(doc(c.currentConfigRef),get);
  const rz=activity.realizationRef&&doc(activity.realizationRef),ext=pr.documentaryTheme||{};
  const linked=f4HistoricalLinkedPreagendaTheme_(pr,activity,get),linkedTheme=linked.docTheme||{};
  const axis=linkedTheme.principalAxisRef||(ext.principalAxisRef?.kind&&ext.principalAxisRef.kind!=='NONE'?ext.principalAxisRef:null);
  const secondary=linkedTheme.secondaryAxisRef||(ext.secondaryAxisRef?.kind&&ext.secondaryAxisRef.kind!=='NONE'?ext.secondaryAxisRef:null);
  const principalLabel=axis?(doc(axis)?.label||doc(axis)?.name||axis.id):text('EIXO_TEMATICO_PRINCIPAL'),secondaryLabel=secondary?(doc(secondary)?.label||doc(secondary)?.name||secondary.id):text('EIXO_TEMATICO_SECUNDARIO');
  const placeholderTitle=f4HistoricalPlaceholderTitle_(pr,literal);
  const realTitle=linkedTheme.titleOrObject||ext.titleOrObject||(placeholderTitle?'':pr.title)||text('TITULO_APRESENTACAO');
  const title=realTitle||(placeholderTitle?pr.title:''),summary=linkedTheme.summary||ext.summary||'';
  const principalReq=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.principalAxisRequired!==false,secAllowed=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.secondaryAxisEnabled===true;
  const hasMaterial=!!(pr.documentaryMaterial?.artifactRef||links.SLIDE_APRESENTACAO||text('LINK_MATERIAL_APRESENTACAO'));
  const canonicalMatArtifact=pr.documentaryMaterial?.artifactRef?doc(pr.documentaryMaterial.artifactRef):null;
  const canonicalMatValid=!pr.documentaryMaterial||(!!canonicalMatArtifact&&canonicalMatArtifact.presentationRef?.id===pr.id);
  const matConf=pr.documentaryMaterialConference?.state==='CONFERRED'?pr.documentaryMaterialConference:null;
  const rawStatusMaterial=text('STATUS_ENVIO_MATERIAL');
  const photoPol=cycRef&&f4ActivitiesPhotoPolicy_(get,pr,cycRef).policy,photoEnabled=!!photoPol&&photoPol.usage==='PRESENTATION_PHOTO'&&photoPol.approved===true&&photoPol.active===true;
  const hasPhoto=!!((pr.photo&&pr.photo.state!=='DISPENSED'&&(pr.photo.artifactRef||pr.photo.link))||links.FOTO_REUNIAO);
  const canonicalPhotoArtifact=pr.photo?.artifactRef?doc(pr.photo.artifactRef):null;
  const canonicalPhotoValid=!pr.photo?.artifactRef||(!!canonicalPhotoArtifact&&canonicalPhotoArtifact.presentationRef?.id===pr.id);
  const photoConf=pr.documentaryPhotoConference?.state==='CONFERRED'?pr.documentaryPhotoConference:null;
  const eligibleRealized=activity.recordMode==='NEW_V2'&&activity.status==='OCCURRED'&&activity.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT'&&!!rz?.recognized&&!!rz.occurred&&!!c&&c.recordMode!=='HISTORICAL_PARTIAL'&&(activity.historicalPresentationRefs||[]).some(r=>r.id===pr.id);
  const addendum=doc(pr.lastThemeRegularizationRef);
  const diag=board?f4PresentationRegularizationDiagnostic_({kind:'historical',pr,activity,get,ports,clock,board,artifacts:files,preAgendaUnit:linked.unit}):null;
  const matConfBy=matConf?.conferredBy?doc(matConf.conferredBy):null;
  const photoConfBy=photoConf?.conferredBy?doc(photoConf.conferredBy):null;
  const classificacaoMaterial=matConf?'CONFERIDO_OU_APROVADO':(!canonicalMatValid||(rawStatusMaterial==='RECEBIDO'&&!hasMaterial))?'INACESSIVEL_OU_INCONSISTENTE':pr.documentaryMaterial?.artifactRef?'RECEBIDO_REGULARIZACAO_ADMIN':hasMaterial?'IMPORTADO_ACERVO_HISTORICO':'PENDENTE';
  const dto={
   ...f4ActivityAcademicMetadata_(activity,get),
   cycleId:c?.id||'',cycleLabel:c?.cycleLabel||c?.id||'',
   canonicalPresentationId:pr.id,idApresentacao:pr.id,idAtividade:activity.id,
   recordMode:'HISTORICAL_PARTIAL',somenteConsulta:!eligibleRealized,
   dataAtividade:activity.civilDate||'',tema:title,tituloApresentacao:title,tituloPlaceholder:!!(!realTitle&&placeholderTitle),resumoTema:summary,
   idPessoaPrincipal:personId||'',nomeApresentador:typeof f4MemberNames_==='function'?f4MemberNames_().everydayLabel(get,personId,person?.displayName||''):(person?.displayName||''),
   eixoTematicoPrincipal:axis?.id||text('EIXO_TEMATICO_PRINCIPAL'),eixoTematicoPrincipalRotulo:principalLabel,
   eixoTematicoSecundario:secondary?.id||text('EIXO_TEMATICO_SECUNDARIO'),eixoTematicoSecundarioRotulo:secondaryLabel,
   eixoPrincipalObrigatorio:principalReq,eixoSecundarioPermitido:secAllowed,
   statusApresentacao:pr.legacyStatus||(rz?.recognized?'REALIZADA':'NAO_INFORMADO'),
   statusTituloEixo:linked.theme?.workflowState?titleStatus(linked.theme.workflowState):(ext.titleOrObject||ext.summary||(ext.principalAxisRef&&ext.principalAxisRef.kind!=='NONE')||(ext.secondaryAxisRef&&ext.secondaryAxisRef.kind!=='NONE')?'REGISTRO_DOCUMENTAL':(text('STATUS_TITULO_EIXO')||'NAO_RECONSTRUIDO')),
   statusMaterial:matConf?'CONFERIDO':(pr.documentaryMaterial?'RECEBIDO':(rawStatusMaterial||(hasMaterial?'REFERENCIA_HISTORICA':'PENDENTE'))),
   classificacaoMaterial,
   statusFotoReuniao:photoConf?'CONFERIDO':(pr.photo?({SUBMITTED:'RECEBIDO',CORRECTION_REQUESTED:'AJUSTE_SOLICITADO',APPROVED:'APROVADO',DISPENSED:'DISPENSADO'}[pr.photo.state]||'PENDENTE'):(photoEnabled?(photoPol.required===true?'PENDENTE':'OPCIONAL'):(links.FOTO_REUNIAO?'REFERENCIA_HISTORICA':'NAO_SE_APLICA'))),
   fotoReuniaoObrigatoria:!!photoEnabled&&photoPol.required===true,
   linkMaterial:links.SLIDE_APRESENTACAO||text('LINK_MATERIAL_APRESENTACAO'),linkFotoReuniao:pr.photo?.link||links.FOTO_REUNIAO||'',
   canonicalMaterialFile:!!pr.documentaryMaterial?.artifactRef,canonicalPhotoFile:!!pr.photo?.artifactRef,canonicalPhotoRevision:pr.photo?.revision||0,
   canonicalBasis:{unitRevision:pr.revision,thematicRevision:0},
   canonicalMaterialBasis:{unitRevision:pr.revision,requirementRevision:pr.documentaryMaterial?.revision||0},
   ...(matConf?{conferenciaDocumentalMaterial:{estado:'CONFERIDO',origem:matConf.sourceKind||'HISTORICAL_IMPORT',conferidoEm:new Date(M.ms(matConf.conferredAt)).toISOString(),conferidoPorId:matConf.conferredBy?.id||'',conferidoPorNome:typeof f4MemberNames_==='function'?f4MemberNames_().everydayLabel(get,matConf.conferredBy?.id,matConfBy?.displayName||''):(matConfBy?.displayName||''),observacoes:matConf.notes||''}}:{}),
   ...(photoConf?{conferenciaDocumentalFoto:{estado:'CONFERIDO',origem:photoConf.sourceKind||'ADMIN_REGULARIZED',conferidoEm:new Date(M.ms(photoConf.conferredAt)).toISOString(),conferidoPorId:photoConf.conferredBy?.id||'',conferidoPorNome:typeof f4MemberNames_==='function'?f4MemberNames_().everydayLabel(get,photoConf.conferredBy?.id,photoConfBy?.displayName||''):(photoConfBy?.displayName||''),observacoes:photoConf.notes||''}}:{}),
   ...(addendum?.kind==='THEME_EXTRAORDINARY_SUBMITTED'?{registroPosteriorTema:{title:addendum.content?.titleOrObject||'',summary:addendum.content?.summary||'',principalAxisId:addendum.content?.principalAxisRef?.id||'',secondaryAxisId:addendum.content?.secondaryAxisRef?.id||'',recordedAt:new Date(M.ms(addendum.recordedAt)).toISOString(),channel:addendum.submissionChannel,status:'RECORDED_NOT_APPROVED'}}:{}),
   acoesMembro:{podeEditarTituloEixo:false,podeEnviarMaterial:false,podeReenviarMaterial:false,podeAbrirMaterial:hasMaterial,podeEnviarFotoReuniao:false,podeReenviarFotoReuniao:false,podeAbrirFotoReuniao:hasPhoto,podeAbrirPastaAtividade:false},
   acoesGestao:{},canonicalRealizationAvailable:false,canonicalFinalizationAvailable:false,
   ...(diag?{diagnosticoRegularizacao:diag,realizacaoAtividadePendente:diag.realizacaoAtividadePendente}:{})
  };
  const canAdminHist=!!(board&&eligibleRealized&&ports.commandAccess('THEME_REGULARIZE_ADMIN',[M.ref('presentation',pr.id)]));
  if(canAdminHist){
   dto.regularizacaoDocumental=diag.secoes;
   dto.acoesGestao.podeRegistrarRegularizacaoTema=diag.elegivel;
  }
  if(board){
   dto.acoesGestao.podeConferirMaterialDocumental=!!(canAdminHist&&hasMaterial&&canonicalMatValid&&!matConf);
   if(!matConf&&(hasMaterial||rawStatusMaterial==='RECEBIDO')&&!dto.acoesGestao.podeConferirMaterialDocumental){
    dto.motivoBloqueioConferenciaMaterial=(!canonicalMatValid||!hasMaterial)?'O registro indica arquivo recebido, mas não há arquivo canônico nem link histórico acessível para conferência.':!eligibleRealized?'A atividade precisa ter a realização reconhecida antes da conferência documental.':'A conferência documental exige competência vigente da Diretoria Administrativa.';
   }
   dto.acoesGestao.podeConferirFotoDocumental=!!(canAdminHist&&hasPhoto&&canonicalPhotoValid&&!photoConf);
   if(!photoConf&&hasPhoto&&!dto.acoesGestao.podeConferirFotoDocumental){
    dto.motivoBloqueioConferenciaFoto=!canonicalPhotoValid?'A referência do arquivo fotográfico não pôde ser verificada com integridade para conferência.':!eligibleRealized?'A atividade precisa ter a realização reconhecida antes da conferência da fotografia.':'A conferência documental da fotografia exige competência vigente da Diretoria Administrativa.';
   }
  }
  return dto;
 }
 function consistent(){const entries=[...cache];for(let i=0;i<entries.length;i+=180){const part=entries.slice(i,i+180),fresh=db.getMany(part.map(([p])=>p));part.forEach(([,before],j)=>N(C.hash(F.encode(before||null))===C.hash(F.encode(fresh[j]||null)),'STALE_REVISION','PRESENTATION_READ_CHANGED'));}}
 function read(route,params={}){return ports.readWithAuthoritySnapshot(recheck=>readSnapshot(route,params,recheck));}
 function readSnapshot(route,params,recheck){
  if(route==='/v2/apresentacoes/eixos'&&'idApresentacao'in params){
   C.exact(params,['idApresentacao']);cache.clear();materialOnly=false;let auth,cycle;
   if(typeof params.idApresentacao==='string'&&params.idApresentacao.startsWith('APR-')&&M.id(params.idApresentacao)){
    const pr=get('canonicalPresentations/'+params.idApresentacao),act=pr?.activityRef?.resolution==='RESOLVED'&&doc(pr.activityRef.ref);
    N(pr?.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity&&act?.cycleRef?.kind==='cycle','UNRESOLVED_DEPENDENCY');
    auth=ports.readAuthority([M.path(M.ref('presentation',pr.id))],false,'PRESENTATION_BOARD_READ','PRESC_'+act.cycleRef.id);
    cycle=doc(act.cycleRef);
   }else{
    const u=unit(params.idApresentacao);
    try{auth=authorize(u,false);N(auth.personId===u.personRef.id,'AUTHORIZATION_DENIED');}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;auth=authorize(u,true);}
    cycle=doc(u.cycleRef);
   }
   const cfg=doc(cycle?.currentConfigRef);N(cfg?.approved&&(!cfg.parameters.axisRefs||Array.isArray(cfg.parameters.axisRefs)&&cfg.parameters.axisRefs.length<=64),'CONFIG_CAPABILITY_DISABLED');
   prefetch((cfg.parameters.axisRefs||[]).map(M.path));const axes=(cfg.parameters.axisRefs||[]).map(r=>({ref:r,value:doc(r)})).filter(x=>x.value?.approved&&x.value.active).map(({ref,value})=>({valor:ref.id,rotuloFormulario:value.label||value.name||ref.id,descricaoResumida:value.description||''}));
   consistent();recheck([auth]);return {ok:true,data:{eixos:axes}};
  }
  cache.clear();calendarManagers.clear();materialOnly=false;let board=route==='/v2/apresentacoes/pendencias';const selfPage=route==='/v2/minhas-apresentacoes';
  const pendAllowed=['incluirSemPendencias','incluirOutrosCiclos','cycleId','pageSize','cursor','search','scope'].filter(k=>k in params);
  C.exact(params,[...(board?pendAllowed:[]),...(selfPage&&'cursor'in params?['cursor']:[])]);
  if('incluirSemPendencias'in params)N(typeof params.incluirSemPendencias==='boolean','VALIDATION_ERROR');
  if('incluirOutrosCiclos'in params)N(typeof params.incluirOutrosCiclos==='boolean','VALIDATION_ERROR');
  N(board||['/v2/minhas-apresentacoes','/v2/apresentacoes/eixos'].includes(route),'VALIDATION_ERROR');
  const segmentedBoard=board&&(Object.hasOwn(params,'cycleId')||Object.hasOwn(params,'pageSize')||Object.hasOwn(params,'cursor')||Object.hasOwn(params,'search')||Object.hasOwn(params,'scope')||Object.hasOwn(params,'incluirOutrosCiclos'));
  const authority=()=>ports.readAuthority(board?['presentationCapacityHeads/registry']:[],!board,board?'PRESENTATION_BOARD_READ':materialOnly?'PRESENTATION_MATERIAL_READ_SELF':'PRESENTATION_SELF_READ',board?'PRESENTATIONS_PLAN':undefined);let auth;if(route==='/v2/apresentacoes/eixos'){try{auth=ports.readAuthority(['presentationCapacityHeads/registry'],false,'PRESENTATION_BOARD_READ','PRESENTATIONS_PLAN');board=true;}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}}try{if(!auth)auth=authority();}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;if(route==='/v2/minhas-apresentacoes'){materialOnly=true;auth=authority();}else if(route==='/v2/apresentacoes/eixos'){board=true;auth=authority();}else throw e;}
  if(segmentedBoard){
   const proofs=[auth];
   const PG=f4Pagination_(),registry=get('presentationCapacityHeads/registry');
   const allCycles=all('presentationCycles',[]),openCycles=allCycles.filter(c=>c.status==='OPEN'&&c.recordMode!=='HISTORICAL_PARTIAL');
   const explicitOpen=registry?.currentCycleRef?.kind==='cycle'?openCycles.find(c=>c.id===registry.currentCycleRef.id):null;
   const defaultCycleId=explicitOpen?explicitOpen.id:(openCycles.length===1?openCycles[0].id:null);
   const pagePref=typeof f4InstitutionalParameters_==='function'?f4InstitutionalParameters_().modulePageSize(get,'APRESENTACOES_ITENS_POR_PAGINA'):{value:15,allowedValues:[10,15,20,25]};
   const pageSize=PG.enforceCanonicalPageSize(params.pageSize,pagePref.value,pagePref.allowedValues,15);
   const fenceRevision=get('portalReaderResourceFences/activities')?.revision||0;
   const requestedCycleId=params.incluirOutrosCiclos===true?'ALL':(typeof params.cycleId==='string'&&params.cycleId.trim()?params.cycleId.trim():defaultCycleId);
   const statusWeight={OPEN:0,CLOSED:1,DRAFT:2};
   const cycleCatalog=[...allCycles].sort((x,y)=>(statusWeight[x.status]??3)-(statusWeight[y.status]??3)||String(y.civilStart||'').localeCompare(String(x.civilStart||''))||x.id.localeCompare(y.id)).map(c=>({id:c.id,label:c.cycleLabel||c.id,status:c.status||'OPEN',recordMode:c.recordMode||'NEW_V2',isCurrent:c.id===defaultCycleId}));
   const otherCycles=cycleCatalog.filter(c=>c.id!==requestedCycleId&&(c.status==='OPEN'||c.recordMode==='HISTORICAL_PARTIAL'||c.status==='CLOSED'));
   if(!requestedCycleId){
    const emptyPag=PG.envelope({items:[],page:1,pageSize,hasMore:false,hasPrev:false,totalItems:0,scopeKey:'presentations_select',fenceRevision});
    consistent();recheck(proofs);return {ok:true,data:{pendencias:[],cycleId:null,requiresCycleSelection:true,cycles:cycleCatalog,outrosCiclosPendentes:otherCycles,pagination:emptyPag,ultimaAtualizacao:new Date(clock()).toISOString()}};
   }
   const isAllCycles=requestedCycleId==='ALL';
   if(!isAllCycles)N(M.id(requestedCycleId)&&allCycles.some(c=>c.id===requestedCycleId),'VALIDATION_ERROR','SELECT_CANONICAL_CYCLE');
   const scopeKey='presentations_'+requestedCycleId,searchNorm=PG.normalizeTextQuery(params.search||'');
   const filtersHash=C.hash(F.encode({cycleId:requestedCycleId,incluirSemPendencias:params.incluirSemPendencias===true,searchNorm}));
   const cursor=params.cursor?PG.validateCursor(params.cursor,{scopeKey,fenceRevision,pageSize,filtersHash}):null;
   const offset=cursor?.offset||0,currentPage=cursor?.page||Math.floor(offset/pageSize)+1;
   const unitFilter=isAllCycles?[]:[{field:'cycleRef',op:'EQUAL',value:M.ref('cycle',requestedCycleId)}];
   const rawUnits=all('presentationUnitHeads',unitFilter);
   const rawOccActs=(isAllCycles?all('canonicalActivities',[{field:'status',op:'EQUAL',value:'OCCURRED'}]):all('canonicalActivities',[{field:'cycleRef',op:'EQUAL',value:M.ref('cycle',requestedCycleId)}])).filter(act=>act.status==='OCCURRED'&&act.recordMode==='NEW_V2'&&act.realizationRef&&act.cycleRef?.kind==='cycle'&&Array.isArray(act.historicalPresentationRefs)&&act.historicalPresentationRefs.length);
   if(rawOccActs.length){prefetch(rawOccActs.flatMap(act=>act.historicalPresentationRefs.filter(r=>r?.kind&&r.kind!=='NONE'&&r.id).map(M.path)));}
   const unitCandidates=rawUnits.filter(u=>u.recordMode!=='HISTORICAL_PARTIAL');
   const authUnits=[];
   const unitGroups=new Map();
   for(const u of unitCandidates){const cid=u.cycleRef?.id||'';if(!cid)continue;if(!unitGroups.has(cid))unitGroups.set(cid,[]);unitGroups.get(cid).push(u);}
   for(const [cid,grp]of unitGroups)for(let i=0;i<grp.length;i+=32){const batch=grp.slice(i,i+32);try{proofs.push(ports.readAuthority(batch.map(u=>M.path(M.ref('unit',u.id))),false,'PRESENTATION_BOARD_READ','PRESC_'+cid));authUnits.push(...batch);}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID'].includes(e.code))throw e;for(const u of batch)try{proofs.push(authorize(u,true));authUnits.push(u);}catch(inner){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID'].includes(inner.code))throw inner;}}}
   const histCandidates=[];
   const hGroups=new Map();
   for(const act of rawOccActs)for(const pRef of act.historicalPresentationRefs){const pr=doc(pRef);if(pr?.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity&&pr.activityRef?.resolution==='RESOLVED'&&pr.activityRef.ref?.kind==='activity'&&pr.activityRef.ref.id===act.id){if(!hGroups.has(act.cycleRef.id))hGroups.set(act.cycleRef.id,[]);hGroups.get(act.cycleRef.id).push(pr);}}
   for(const [cid,grp]of hGroups)for(let i=0;i<grp.length;i+=32){const batch=grp.slice(i,i+32);try{proofs.push(ports.readAuthority(batch.map(pr=>M.path(M.ref('presentation',pr.id))),false,'PRESENTATION_BOARD_READ','PRESC_'+cid));histCandidates.push(...batch);}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}}
   const preFilterText=(rawId,rawTitle,rawActId)=>!searchNorm||PG.normalizeSearchText([rawId,rawTitle,rawActId].filter(Boolean).join(' ')).includes(searchNorm);
   const histActIds=new Set(histCandidates.map(pr=>pr.activityRef?.ref?.id).filter(Boolean));
   const coveredActSet=new Set();
   if(authUnits.length)prefetch(authUnits.map(u=>u.assignmentRef).filter(Boolean).map(M.path));
   const unitEntries=authUnits.filter(u=>{
    if(!u.presentationRef&&u.preAgendaBasisRef){const a=doc(u.assignmentRef),s=a?.sessionRef&&doc(a.sessionRef);if(s?.activityRef?.id&&histActIds.has(s.activityRef.id))return false;}
    return true;
   }).map(u=>({kind:'UNIT',sortKey:'APU_'+u.id,u}));
   const histEntries=histCandidates.map(pr=>({kind:'HIST',sortKey:pr.id,pr}));
   const mergedEntries=[...unitEntries,...histEntries].sort((a,b)=>a.sortKey.localeCompare(b.sortKey));
   let scanEntries=mergedEntries,skipOffset=0;
   if(searchNorm){
    prefetch(mergedEntries.flatMap(e=>{
     if(e.kind==='UNIT'){const u=e.u;return [u.cycleRef,u.thematicRequestRef,u.presentationRef,'memberIdentities/'+u.personRef.id,'memberPortalProfiles/'+u.personRef.id].filter(Boolean).map(v=>typeof v==='string'?v:M.path(v));}
     const pr=e.pr;return [pr.provenanceHead,pr.activityRef?.ref,pr.personRef?.resolution==='RESOLVED'?pr.personRef.ref:null].filter(Boolean).map(M.path);
    }));
    prefetch(mergedEntries.flatMap(e=>{
     if(e.kind==='UNIT'){const u=e.u,t=doc(u.thematicRequestRef);return [u.documentaryTheme?.principalAxisRef,t?.principalAxisRef,t?.candidate?.principalAxisRef].filter(r=>r&&r.kind!=='NONE').map(M.path);}
     const pr=e.pr,act=pr.activityRef?.ref&&doc(pr.activityRef.ref);return [act?.cycleRef,pr.documentaryTheme?.principalAxisRef].filter(r=>r&&r.kind!=='NONE').map(M.path);
    }));
    scanEntries=mergedEntries.filter(e=>{
     if(e.kind==='UNIT'){
      const u=e.u,c=doc(u.cycleRef),t=doc(u.thematicRequestRef),pr=doc(u.presentationRef),person=get('memberIdentities/'+u.personRef.id),profile=get('memberPortalProfiles/'+u.personRef.id),a=doc(u.assignmentRef),s=doc(a?.sessionRef),ax=doc(u.documentaryTheme?.principalAxisRef||t?.principalAxisRef||t?.candidate?.principalAxisRef);
      const social=typeof profile?.socialName==='string'&&profile.socialName.trim()?profile.socialName.trim():'';
      return PG.normalizeSearchText(['APU_'+u.id,pr?.id,pr?.title,u.documentaryTheme?.titleOrObject,t?.candidate?.titleOrObject,s?.activityRef?.id,social||profile?.displayLabel,social?'':person?.displayName,u.personRef.id,c?.cycleLabel,ax?.label,ax?.name].filter(Boolean).join(' ')).includes(searchNorm);
     }
     const pr=e.pr,act=pr.activityRef?.ref&&doc(pr.activityRef.ref),c=act?.cycleRef&&doc(act.cycleRef),lit=doc(pr.provenanceHead)?.literal||{},personId=pr.personRef?.resolution==='RESOLVED'?pr.personRef.ref.id:'',person=personId&&get('memberIdentities/'+personId),ax=doc(pr.documentaryTheme?.principalAxisRef);
     const histLabel=personId?(typeof f4MemberNames_==='function'?f4MemberNames_().everydayLabel(get,personId,person?.displayName||''):person?.displayName):'';
     return PG.normalizeSearchText([pr.id,pr.title,pr.documentaryTheme?.titleOrObject,lit.TITULO_APRESENTACAO,lit.EIXO_TEMATICO_PRINCIPAL,act?.id,act?.title,histLabel,c?.cycleLabel,ax?.label,ax?.name].filter(Boolean).join(' ')).includes(searchNorm);
    });
   }
   const isPendingRow=r=>params.incluirSemPendencias===true||r.acoesGestao?.podeRegistrarRegularizacaoTema||r.acoesGestao?.podeRevogarRegularizacaoTema||r.acoesGestao?.podeConferirMaterialDocumental||r.acoesGestao?.podeConferirFotoDocumental||r.realizacaoAtividadePendente||(r.canonicalMaterialBasis&&r.statusMaterial==='PENDENTE')||r.fotoReuniaoObrigatoria&&!['APROVADO','DISPENSADO','CONFERIDO'].includes(r.statusFotoReuniao)||['RECEBIDO','AJUSTE_SOLICITADO'].includes(r.statusFotoReuniao)||r.agendaPendente||r.dinamicaPendente||r.realizacaoPendente||['ENVIADO','AJUSTE_SOLICITADO','AGUARDANDO_VAGA'].includes(r.statusTituloEixo)||['RECEBIDO','REENVIADO','EM_ANALISE','AJUSTE_SOLICITADO'].includes(r.statusMaterial);
   const collectedRows=[];let hasMore=false;
   if(params.incluirSemPendencias===true&&!searchNorm){
    hasMore=scanEntries.length>offset+pageSize;
    scanEntries=scanEntries.slice(offset,offset+pageSize);
    skipOffset=offset;
   }
   const batchSize=Math.min(20,Math.max(pageSize,15));
   for(let idx=0;idx<scanEntries.length;idx+=batchSize){
    const slice=scanEntries.slice(idx,idx+batchSize);
    const sliceUnits=slice.filter(e=>e.kind==='UNIT').map(e=>e.u);
    const sliceHist=slice.filter(e=>e.kind==='HIST').map(e=>e.pr);
    if(sliceUnits.length){
     hydrate(sliceUnits,true);
     for(const u of sliceUnits)try{const proof=authorize(u,true),pol=get('memberAuthzPolicies/'+proof.q.sourceId);proofs.push(proof);if(proof.q.kind==='DEV_ADMIN'||pol?.capabilities.includes('PRESENTATION_PLAN_MANAGE'))calendarManagers.add(u.id);}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}
    }
    if(sliceHist.length){
     prefetch(sliceHist.flatMap(pr=>{const act=doc(pr.activityRef.ref),c=doc(act?.cycleRef),cfg=doc(c?.currentConfigRef),cfgReq=cfg?.parameters?.ordinaryMaterialRequirementRef&&doc(cfg.parameters.ordinaryMaterialRequirementRef),upPol=cfgReq?.uploadPolicyRef&&doc(cfgReq.uploadPolicyRef),sess=act?.presentationSessionRef&&doc(act.presentationSessionRef);return [act?.realizationRef,pr.provenanceHead,pr.lastThemeRegularizationRef,pr.documentaryMaterial?.artifactRef,pr.photo?.artifactRef,pr.documentaryMaterialConference?.conferredBy,pr.documentaryPhotoConference?.conferredBy,c?.currentConfigRef,cfg?.parameters?.ordinaryMaterialRequirementRef,cfgReq?.uploadPolicyRef,upPol?.photoPolicyRef,act?.presentationSessionRef,...(cfg?.parameters?.axisRefs||[]),...(sess?.slots||[]).map(sl=>sl?.unitRef),pr.personRef?.resolution==='RESOLVED'?pr.personRef.ref:null].filter(Boolean).map(M.path);}));
    }
    for(const e of slice){
     const r=e.kind==='UNIT'?row(e.u,true):historicalPresentationRow(e.pr,true);
     if(e.kind==='HIST'&&r.idAtividade)coveredActSet.add(r.idAtividade);
     if(!isPendingRow(r))continue;
     if(searchNorm){const hay=PG.normalizeSearchText([r.idApresentacao,r.tituloApresentacao,r.tema,r.tituloAtividade,r.idAtividade,r.nomeApresentador,r.rotuloCiclo,r.eixoTematicoPrincipalRotulo].filter(Boolean).join(' '));if(!hay.includes(searchNorm))continue;}
     collectedRows.push(r);
     if(skipOffset===0&&collectedRows.length>offset+pageSize){hasMore=true;break;}
    }
    if(skipOffset===0&&hasMore)break;
   }
   const pageRows=skipOffset>0?collectedRows.slice(0,pageSize):collectedRows.slice(offset,offset+pageSize);
   const nextCursor=hasMore?PG.makeCursor({offset:offset+pageSize,page:currentPage+1,pageSize,scopeKey,fenceRevision,filtersHash,direction:'NEXT'}):null;
   const pagination=PG.envelope({items:pageRows,page:currentPage,pageSize,hasMore,hasPrev:currentPage>1,nextCursor,totalItems:null,scopeKey,fenceRevision,mode:'OFFSET_CYCLE'});
   consistent();recheck(proofs);
   return {ok:true,data:{pendencias:pageRows,cycleId:isAllCycles?null:requestedCycleId,incluirOutrosCiclos:isAllCycles,requiresCycleSelection:false,cycles:cycleCatalog,outrosCiclosPendentes:otherCycles,pagination,ultimaAtualizacao:new Date(clock()).toISOString()}};
  }
  // SELF history is a bounded person query. Catalogue/admin composition keeps
  // its existing authorization path until its scoped read model is paginated.
  if(Object.hasOwn(params,'pageSize'))f4Pagination_().enforceCanonicalPageSize(params.pageSize,15,[10,15,20,25],15);
  let page=null;if(selfPage){const fence=get('portalReaderResourceFences/activities');N(fence&&Number.isSafeInteger(fence.revision),'STALE_REVISION');const selfPref=typeof f4InstitutionalParameters_==='function'?f4InstitutionalParameters_().modulePageSize(get,'APRESENTACOES_ITENS_POR_PAGINA'):{value:15,allowedValues:[10,15,20,25]};page=f4ActivitiesOwnPresentationPage_({db,config:options.config,personId:auth.personId,fence:fence.revision,cursor:params.cursor,includeHistorical:!materialOnly,pageSize:selfPref.value});for(const u of page.items)cache.set((u.recordMode==='HISTORICAL_PARTIAL'?'canonicalPresentations/':'presentationUnitHeads/')+u.id,u);}
  const candidates=page?page.items:all('presentationUnitHeads',board?[]:[{field:'personRef',op:'EQUAL',value:M.ref('person',auth.personId)}]),proofs=[auth],units=[];
  const groups=new Map();for(const u of candidates.filter(u=>u.recordMode!=='HISTORICAL_PARTIAL')){N(board||u.personRef.id===auth.personId,'AUTHORIZATION_DENIED');const key=u.cycleRef.id;if(!groups.has(key))groups.set(key,[]);groups.get(key).push(u);}
  for(const [cycleId,group] of groups)for(let i=0;i<group.length;i+=32){const batch=group.slice(i,i+32);try{proofs.push(ports.readAuthority(batch.map(u=>M.path(M.ref('unit',u.id))),!board,board?'PRESENTATION_BOARD_READ':materialOnly?'PRESENTATION_MATERIAL_READ_SELF':'PRESENTATION_SELF_READ',board?'PRESC_'+cycleId:undefined));units.push(...batch);}catch(e){if((!board&&!materialOnly)||!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID'].includes(e.code))throw e;for(const u of batch)try{proofs.push(authorize(u,board));units.push(u);}catch(inner){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID'].includes(inner.code))throw inner;}}}if(route!=='/v2/apresentacoes/eixos')hydrate(units,board);
  if(board&&route!=='/v2/apresentacoes/eixos')for(const u of units)try{const proof=authorize(u,true),policy=get('memberAuthzPolicies/'+proof.q.sourceId);proofs.push(proof);if(proof.q.kind==='DEV_ADMIN'||policy?.capabilities.includes('PRESENTATION_PLAN_MANAGE'))calendarManagers.add(u.id);}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}
  const historicalRows=[];
  if(board&&route==='/v2/apresentacoes/pendencias'){
   const occActs=all('canonicalActivities',[{field:'status',op:'EQUAL',value:'OCCURRED'}]).filter(act=>act.recordMode==='NEW_V2'&&act.realizationRef&&act.cycleRef?.kind==='cycle'&&Array.isArray(act.historicalPresentationRefs)&&act.historicalPresentationRefs.length);
   prefetch(occActs.flatMap(act=>act.historicalPresentationRefs.map(M.path)));
   const hGroups=new Map();
   for(const act of occActs){
    for(const pRef of act.historicalPresentationRefs){
     const pr=doc(pRef);
     if(pr?.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity&&pr.activityRef?.resolution==='RESOLVED'&&pr.activityRef.ref?.kind==='activity'&&pr.activityRef.ref.id===act.id){
      if(!hGroups.has(act.cycleRef.id))hGroups.set(act.cycleRef.id,[]);
      hGroups.get(act.cycleRef.id).push(pr);
     }
    }
   }
   for(const [cycleId,group] of hGroups)for(let i=0;i<group.length;i+=32){
    const batch=group.slice(i,i+32);
    try{
     proofs.push(ports.readAuthority(batch.map(pr=>M.path(M.ref('presentation',pr.id))),false,'PRESENTATION_BOARD_READ','PRESC_'+cycleId));
     prefetch(batch.flatMap(pr=>{const act=doc(pr.activityRef.ref),c=doc(act?.cycleRef),cfg=doc(c?.currentConfigRef),cfgReq=cfg?.parameters?.ordinaryMaterialRequirementRef&&doc(cfg.parameters.ordinaryMaterialRequirementRef),upPol=cfgReq?.uploadPolicyRef&&doc(cfgReq.uploadPolicyRef),sess=act?.presentationSessionRef&&doc(act.presentationSessionRef);return [act?.realizationRef,pr.provenanceHead,pr.lastThemeRegularizationRef,pr.documentaryMaterial?.artifactRef,pr.photo?.artifactRef,pr.documentaryMaterialConference?.conferredBy,pr.documentaryPhotoConference?.conferredBy,c?.currentConfigRef,cfg?.parameters?.ordinaryMaterialRequirementRef,cfgReq?.uploadPolicyRef,upPol?.photoPolicyRef,act?.presentationSessionRef,...(cfg?.parameters?.axisRefs||[]),...(sess?.slots||[]).map(sl=>sl?.unitRef),pr.personRef?.resolution==='RESOLVED'?pr.personRef.ref:null].filter(Boolean).map(M.path);}));
     prefetch(batch.flatMap(pr=>{const act=doc(pr.activityRef.ref),sess=act?.presentationSessionRef&&doc(act.presentationSessionRef);return (sess?.slots||[]).flatMap(sl=>{const u=sl?.unitRef&&doc(sl.unitRef);return [u?.thematicRequestRef,u?.preAgendaBasisRef].filter(Boolean).map(M.path);});}));
     for(const pr of batch)historicalRows.push(historicalPresentationRow(pr,true));
    }catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}
   }
  }
  let data;
  if(route==='/v2/apresentacoes/eixos'){const axes=new Map();if(board)for(const cycle of all('presentationCycles',[])){try{proofs.push(ports.readAuthority([M.path(M.ref('cycle',cycle.id))],false,'PRESENTATION_BOARD_READ','PRESC_'+cycle.id));const config=doc(cycle.currentConfigRef);if(config?.approved)for(const ref of config.parameters.axisRefs||[]){const a=doc(ref);if(a?.approved&&a.active)axes.set(ref.id,{valor:ref.id,rotuloFormulario:a.label||a.name||ref.id,descricaoResumida:a.description||''});}}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}} for(const u of units){const cfg=doc(doc(u.cycleRef)?.currentConfigRef);for(const ref of cfg?.parameters.axisRefs||[]){const a=doc(ref);if(a?.approved&&a.active)axes.set(ref.id,{valor:ref.id,rotuloFormulario:a.label||a.name||ref.id,descricaoResumida:a.description||''});}}data={eixos:[...axes.values()]};}
  else {const coveredActivities=new Set(historicalRows.map(r=>r.idAtividade).filter(Boolean));const activeUnits=board?units.filter(u=>!(!u.presentationRef&&u.preAgendaBasisRef&&coveredActivities.has(doc(doc(u.assignmentRef)?.sessionRef)?.activityRef?.id))):units;const rows=[...activeUnits.map(u=>row(u,board)),...historicalRows];if(selfPage&&!materialOnly){const selfHist=candidates.filter(u=>u.recordMode==='HISTORICAL_PARTIAL');if(selfHist.length){prefetch(selfHist.flatMap(pr=>[pr.activityRef?.ref,pr.provenanceHead,pr.documentaryTheme?.principalAxisRef,pr.documentaryTheme?.secondaryAxisRef].filter(r=>r&&r.kind&&r.kind!=='NONE').map(M.path)));prefetch(selfHist.map(pr=>pr.activityRef?.ref&&doc(pr.activityRef.ref)?.cycleRef).filter(r=>r&&r.kind==='cycle').map(M.path));}for(const pr of selfHist)rows.push(f4ActivitiesHistoricalOwnPresentation_(pr,auth.personId,get));rows.sort((a,b)=>{const key=r=>r.recordMode==='HISTORICAL_PARTIAL'?r.idApresentacao:r.idApresentacao.slice(4);return key(a)<key(b)?-1:key(a)>key(b)?1:0;});}data=board?{pendencias:rows.filter(r=>params.incluirSemPendencias===true||r.acoesGestao?.podeRegistrarRegularizacaoTema||r.acoesGestao?.podeRevogarRegularizacaoTema||r.acoesGestao?.podeConferirMaterialDocumental||r.acoesGestao?.podeConferirFotoDocumental||r.realizacaoAtividadePendente||(r.canonicalMaterialBasis&&r.statusMaterial==='PENDENTE')||r.fotoReuniaoObrigatoria&&!['APROVADO','DISPENSADO','CONFERIDO'].includes(r.statusFotoReuniao)||['RECEBIDO','AJUSTE_SOLICITADO'].includes(r.statusFotoReuniao)||r.agendaPendente||r.dinamicaPendente||r.realizacaoPendente||['ENVIADO','AJUSTE_SOLICITADO','AGUARDANDO_VAGA'].includes(r.statusTituloEixo)||['RECEBIDO','REENVIADO','EM_ANALISE','AJUSTE_SOLICITADO'].includes(r.statusMaterial))}:{apresentacoes:rows};}
  consistent();recheck(proofs);if(page)N(db.get('portalReaderResourceFences/activities')?.revision===get('portalReaderResourceFences/activities').revision,'STALE_REVISION');return {ok:true,data:{...data,...(page?{pagination:page.pagination}:{}),ultimaAtualizacao:new Date(clock()).toISOString()}};
 }
 function prepare(input){
  cache.clear();C.exact(input,['operationId','route','payload','basis']);C.exact(input.basis,['unitRevision','thematicRevision']);const p=input.payload,route=input.route,optional='requestId'in p?['requestId']:[];if(p.requestId!==undefined)N(typeof p.requestId==='string'&&p.requestId.length<=120,'VALIDATION_ERROR');
  if(typeof p.idApresentacao==='string'&&!p.idApresentacao.startsWith('APU_')&&route==='/v2/apresentacoes/titulo-eixo/registrar'){
   N(M.id(p.idApresentacao),'VALIDATION_ERROR');
   const pr=get('canonicalPresentations/'+p.idApresentacao),act=pr?.activityRef?.resolution==='RESOLVED'&&doc(pr.activityRef.ref);
   N(pr?.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity&&act?.cycleRef?.kind==='cycle','UNRESOLVED_DEPENDENCY');
   N(pr.revision===input.basis.unitRevision&&input.basis.thematicRevision===0,'STALE_REVISION','DISPLAYED_THEME_CHANGED');
   ports.readAuthority([M.path(M.ref('presentation',pr.id))],false,'PRESENTATION_BOARD_READ','PRESC_'+act.cycleRef.id);
   let payload;
   if('section' in p){
    if(['MATERIAL_CONFERENCE','PHOTO_CONFERENCE'].includes(p.section)){
     C.exact(p,['idApresentacao','section','fileRevision','confirmed',...('motivo'in p?['motivo']:[]),...optional]);
     payload={presentationRef:M.ref('presentation',pr.id),section:p.section,fileRevision:p.fileRevision,confirmed:p.confirmed,...('motivo'in p?{reason:p.motivo}:{})};
    }else{
     C.exact(p,['idApresentacao','section','fileRevision','motivo','confirmed','institutionalEvidence',...('effectRef'in p?['effectRef']:['fileDescriptor']),...optional]);
     payload={presentationRef:M.ref('presentation',pr.id),section:p.section,fileRevision:p.fileRevision,reason:p.motivo,confirmed:p.confirmed,institutionalEvidence:p.institutionalEvidence,...('effectRef'in p?{effectRef:p.effectRef}:{fileDescriptor:p.fileDescriptor})};
    }
   }else{
    C.exact(p,['idApresentacao',...['tituloApresentacao','eixoTematicoPrincipal','eixoTematicoSecundario','observacoes'].filter(k=>k in p),'confirmed',...['motivo','institutionalEvidence'].filter(k=>k in p),...optional]);
    payload={presentationRef:M.ref('presentation',pr.id),...(p.tituloApresentacao!==undefined?{titleOrObject:p.tituloApresentacao}:{}),...(p.observacoes!==undefined?{summary:p.observacoes}:{}),...(p.eixoTematicoPrincipal?{principalAxisRef:M.ref('policy',p.eixoTematicoPrincipal)}:{}),...(p.eixoTematicoSecundario?{secondaryAxisRef:M.ref('policy',p.eixoTematicoSecundario)}:{}),...('motivo'in p?{reason:p.motivo}:{}),...('institutionalEvidence'in p?{institutionalEvidence:p.institutionalEvidence}:{}),confirmed:p.confirmed};
   }
   const prepared=ports.prepare({operationId:input.operationId,commandType:'ACT.THEME_REGULARIZE_ADMIN',payload});
   N(prepared.target.expected.some(e=>e.kind==='presentation'&&e.id===pr.id&&e.revision===input.basis.unitRevision),'STALE_REVISION');
   return prepared;
  }
  const u=unit(p.idApresentacao),t=doc(u.thematicRequestRef);N(u.revision===input.basis.unitRevision&&(t?.revision||0)===input.basis.thematicRevision,'STALE_REVISION','DISPLAYED_THEME_CHANGED');let cmd,payload;
  if(['/v2/apresentacoes/titulo-eixo/autorizar','/v2/apresentacoes/titulo-eixo/revogar'].includes(route)){
   const revoke=route.endsWith('/revogar');C.exact(p,['idApresentacao','confirmed',...(revoke?[]:['motivo']),...optional]);authorize(u,true);cmd=revoke?'THEME_EXTRAORDINARY_REVOKE':'THEME_EXTRAORDINARY_AUTHORIZE';payload={unitRef:M.ref('unit',u.id),confirmed:p.confirmed,...(revoke?{}:{reason:p.motivo})};
  }else if(route==='/v2/apresentacoes/titulo-eixo/registrar'&&'section' in p){
   C.exact(p,['idApresentacao','section','fileRevision','motivo','confirmed','institutionalEvidence',...('effectRef'in p?['effectRef']:['fileDescriptor']),...optional]);
   authorize(u,true);cmd='THEME_REGULARIZE_ADMIN';
   payload={unitRef:M.ref('unit',u.id),section:p.section,fileRevision:p.fileRevision,reason:p.motivo,confirmed:p.confirmed,institutionalEvidence:p.institutionalEvidence,...('effectRef'in p?{effectRef:p.effectRef}:{fileDescriptor:p.fileDescriptor})};
  }else if(['/v2/apresentacoes/titulo-eixo/regularizar','/v2/apresentacoes/titulo-eixo/registrar'].includes(route)){
   const admin=route.endsWith('/registrar'),direct=admin&&'motivo'in p;C.exact(p,['idApresentacao',...['tituloApresentacao','eixoTematicoPrincipal','eixoTematicoSecundario','observacoes'].filter(k=>!direct||k in p),...(admin?['confirmed',...['motivo','institutionalEvidence'].filter(k=>k in p)]:[]),...optional]);const auth=authorize(u,admin);N(admin||u.personRef.id===auth.personId,'AUTHORIZATION_DENIED');cmd=admin?'THEME_REGULARIZE_ADMIN':'THEME_REGULARIZE';payload={unitRef:M.ref('unit',u.id),...(p.tituloApresentacao!==undefined?{titleOrObject:p.tituloApresentacao}:{}),...(p.observacoes!==undefined?{summary:p.observacoes}:{}),...(p.eixoTematicoPrincipal?{principalAxisRef:M.ref('policy',p.eixoTematicoPrincipal)}:direct?{}:{principalAxisRef:{kind:'NONE',id:'NOT_APPLICABLE'}}),...(p.eixoTematicoSecundario?{secondaryAxisRef:M.ref('policy',p.eixoTematicoSecundario)}:{}),...(admin?{...('motivo'in p?{reason:p.motivo}:{}),...('institutionalEvidence'in p?{institutionalEvidence:p.institutionalEvidence}:{}),confirmed:p.confirmed}:{})};
  }else if(route==='/v2/apresentacoes/titulo-eixo/enviar'){
   C.exact(p,['idApresentacao','tituloApresentacao','eixoTematicoPrincipal','eixoTematicoSecundario','observacoes',...optional]);const auth=authorize(u,false);N(u.personRef.id===auth.personId,'AUTHORIZATION_DENIED');
   for(const key of ['tituloApresentacao','observacoes'])N(typeof p[key]==='string'&&p[key].trim()&&p[key].length<=4000,'INCOMPLETE_REQUEST');const principal=p.eixoTematicoPrincipal?M.ref('policy',p.eixoTematicoPrincipal):{kind:'NONE',id:'NOT_APPLICABLE'},secondary=p.eixoTematicoSecundario?M.ref('policy',p.eixoTematicoSecundario):null;
   if(t?.workflowState==='PAUSED'){N((t.candidate?.principalAxisRef||t.principalAxisRef).id===principal.id&&(t.candidate?.secondaryAxisRef?.id||'')===(secondary?.id||''),'HUMAN_DECISION_REQUIRED','COMPLEMENT_AXIS_CHANGE');cmd='THEME_COMPLEMENT';payload={requestRef:u.thematicRequestRef,requestRevisionRef:t.submittedRevisionRef,correctionCaseRef:t.correctionCaseRef,contentVersion:{titleOrObject:p.tituloApresentacao.trim(),summary:p.observacoes.trim()}};}
   else{cmd='THEME_SUBMIT';payload={unitRef:M.ref('unit',u.id),titleOrObject:p.tituloApresentacao.trim(),summary:p.observacoes.trim(),principalAxisRef:principal,...(secondary?{secondaryAxisRef:secondary}:{}),submissionKind:t?'CHANGE_PROPOSAL':'INITIAL'};}
  }else if(route==='/v2/apresentacoes/titulo-eixo/retirar'||route==='/v2/apresentacoes/titulo-eixo/natureza'){
   const withdraw=route.endsWith('/retirar');C.exact(p,['idApresentacao','motivo',...(withdraw?[]:['materialidade']),...optional]);
   N(t&&typeof p.motivo==='string'&&p.motivo.trim()&&p.motivo.length<=2000,'INCOMPLETE_REQUEST');
   const auth=authorize(u,!withdraw);if(withdraw)N(u.personRef.id===auth.personId,'AUTHORIZATION_DENIED');
   const cycle=doc(u.cycleRef),cfg=doc(cycle.currentConfigRef),pr=doc(u.presentationRef);
   N(cycle.status==='OPEN'&&cfg?.approved&&!doc(pr?.realizationRef)?.recognized,'INVALID_STATE_TRANSITION');
   N(['ANALYSIS','PAUSED','WAITING'].includes(t.workflowState),'INVALID_STATE_TRANSITION','THEME_PROPOSAL_REQUIRED');
   if(withdraw){cmd='THEME_WITHDRAW';payload={requestRef:u.thematicRequestRef,reason:p.motivo.trim()};}
   else{N(t.candidate?.materiality==='UNDECIDED'&&['EDITORIAL','NON_MATERIAL_COMPLEMENT','SUBSTANTIAL'].includes(p.materialidade),'INVALID_STATE_TRANSITION');cmd='THEME_MATERIALITY_DECIDE';payload={requestRef:u.thematicRequestRef,submittedRevisionRef:t.submittedRevisionRef,materiality:p.materialidade,reason:p.motivo.trim(),decisionBasis:{kind:'BOARD_OPERATIONAL_CLASSIFICATION',reason:p.motivo.trim()}};}
   consistent();ports.recheckAuthority(auth);
  }else{
   N(['/v2/apresentacoes/titulo-eixo/revisar','/v2/apresentacoes/titulo-eixo/reprovar'].includes(route),'VALIDATION_ERROR');const edit=p.decisao==='EDITAR_E_APROVAR';C.exact(p,['idApresentacao','decisao','observacaoPublica','observacaoInterna',...(edit?['tituloApresentacao','eixoTematicoPrincipal','eixoTematicoSecundario','materialidade']:[]),...optional]);authorize(u,true);N(t,'UNRESOLVED_DEPENDENCY');
   const decision={EDITAR_E_APROVAR:'APPROVE',APROVAR:'APPROVE',REPROVAR:'REJECT',SOLICITAR_AJUSTE:'REQUEST_COMPLEMENT'}[p.decisao];N(decision&&typeof p.observacaoPublica==='string'&&typeof p.observacaoInterna==='string'&&p.observacaoPublica.length<=4000&&p.observacaoInterna.length<=4000,'VALIDATION_ERROR');N(route!=='/v2/apresentacoes/titulo-eixo/reprovar'||decision==='REJECT','VALIDATION_ERROR');
   N(decision==='APPROVE'||p.observacaoPublica.trim()||p.observacaoInterna.trim(),'INCOMPLETE_REQUEST');cmd='THEME_VALIDATE';payload={requestRef:u.thematicRequestRef,submittedRevisionRef:t.submittedRevisionRef,decision,reason:p.observacaoPublica.trim(),internalReason:p.observacaoInterna.trim(),...(edit?{reviewedContent:{titleOrObject:p.tituloApresentacao,principalAxisRef:p.eixoTematicoPrincipal?M.ref('policy',p.eixoTematicoPrincipal):{kind:'NONE',id:'NOT_APPLICABLE'},...(p.eixoTematicoSecundario?{secondaryAxisRef:M.ref('policy',p.eixoTematicoSecundario)}:{}),materiality:p.materialidade,reason:p.observacaoInterna.trim()}}:{}),...(decision==='REQUEST_COMPLEMENT'?{correctionTerms:{nonMaterial:true,reason:p.observacaoPublica.trim(),scope:'TITLE_SUMMARY_ONLY'}}:{})};
  }
  const prepared=ports.prepare({operationId:input.operationId,commandType:'ACT.'+cmd,payload});
  if(cmd==='THEME_REGULARIZE_ADMIN'){
   N(prepared.target.expected.some(e=>e.kind==='unit'&&e.id===u.id&&e.revision===input.basis.unitRevision),'STALE_REVISION');
   if(t)N(prepared.target.expected.some(e=>e.kind==='thematic'&&e.id===t.id&&e.revision===input.basis.thematicRevision),'STALE_REVISION');
  }
  return prepared;
 }
 function activityRelations(activity,opts={}){
  cache.clear();calendarManagers.clear();materialOnly=false;
  if(f4ActivityHasHistoricalRelations_(activity))return ports.readWithAuthoritySnapshot(check=>{
   const auth=ports.readAuthority(['canonicalActivities/'+activity.id],false,'ACTIVITY_BOARD_READ');
   const files=all('presentationArtifacts',[{field:'activityRef',op:'EQUAL',value:{resolution:'RESOLVED',ref:{kind:'activity',id:activity.id}}}]);
   prefetch((activity.historicalPresentationRefs||[]).map(M.path));
   const presentations=(activity.historicalPresentationRefs||[]).map(doc);
   const hasRef=r=>!!(r&&typeof r==='object'&&r.kind&&r.kind!=='NONE'&&r.id);
   prefetch([...presentations.map(p=>p?.provenanceHead).filter(hasRef).map(M.path),...presentations.filter(p=>p?.personRef?.resolution==='RESOLVED'&&hasRef(p.personRef.ref)).map(p=>'memberIdentities/'+p.personRef.ref.id),...files.map(f=>f.provenanceHead).filter(hasRef).map(M.path),...[activity.realizationRef,activity.cycleRef,activity.presentationSessionRef].filter(hasRef).map(M.path),activityAttendanceCollectionsPath(activity.id)]);
   const cPre=hasRef(activity.cycleRef)&&activity.cycleRef.kind==='cycle'&&doc(activity.cycleRef),cfgPre=cPre&&hasRef(cPre.currentConfigRef)&&doc(cPre.currentConfigRef),cfgReqPre=cfgPre?.parameters?.ordinaryMaterialRequirementRef&&hasRef(cfgPre.parameters.ordinaryMaterialRequirementRef)&&doc(cfgPre.parameters.ordinaryMaterialRequirementRef),upPolPre=cfgReqPre?.uploadPolicyRef&&hasRef(cfgReqPre.uploadPolicyRef)&&doc(cfgReqPre.uploadPolicyRef),sessPre=hasRef(activity.presentationSessionRef)&&doc(activity.presentationSessionRef);
   prefetch([...(opts.listProjection?[]:(cfgPre?.parameters?.axisRefs||[])),cfgPre?.parameters?.ordinaryMaterialRequirementRef,cfgReqPre?.uploadPolicyRef,upPolPre?.photoPolicyRef,...(sessPre?.slots||[]).map(sl=>sl?.unitRef)].filter(hasRef).map(M.path));
   prefetch((sessPre?.slots||[]).flatMap(sl=>{const u=hasRef(sl?.unitRef)&&doc(sl.unitRef);return [u?.thematicRequestRef,u?.preAgendaBasisRef,u?.assignmentRef].filter(hasRef).map(M.path);}));
   const result=f4ActivityHistoricalRelations_(activity,get,files),proofs=[auth];
   for(const pr of presentations){
    if(pr?.continuity?.schemaVersion==='presentation-continuity-v1'){
     const u=doc(pr.unitRef);N(u?.presentationRef?.id===pr.id,'UNRESOLVED_DEPENDENCY');
     try{const proof=authorize(u,true);hydrate([u],true);proofs.push(proof);const dto=row(u,true,opts);dto.canonicalPresentationId=pr.id;const at=result.apresentacoes.findIndex(v=>v.idApresentacao===pr.id);N(at>=0,'UNRESOLVED_DEPENDENCY');dto.documentos=result.apresentacoes[at].documentos||[];result.apresentacoes[at]=dto;}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}
    }else if(pr?.recordMode==='HISTORICAL_PARTIAL'&&!pr.unitRef&&!pr.continuity&&activity.recordMode==='NEW_V2'&&activity.status==='OCCURRED'&&activity.realizationRef&&activity.cycleRef?.kind==='cycle'){
     try{
      const prRef=M.ref('presentation',pr.id),proof=ports.readAuthority([M.path(prRef)],false,'PRESENTATION_BOARD_READ','PRESC_'+activity.cycleRef.id);
      proofs.push(proof);
      prefetch([activity.realizationRef,pr.lastThemeRegularizationRef,pr.documentaryMaterial?.artifactRef,pr.photo?.artifactRef,pr.documentaryMaterialConference?.conferredBy,pr.documentaryPhotoConference?.conferredBy,activity.cycleRef].filter(hasRef).map(M.path));
      const c=hasRef(activity.cycleRef)&&doc(activity.cycleRef),cfg=c&&hasRef(c.currentConfigRef)&&doc(c.currentConfigRef);
      prefetch([...(opts.listProjection?[]:(cfg?.parameters?.axisRefs||[])),cfg?.parameters?.ordinaryMaterialRequirementRef].filter(hasRef).map(M.path));
      const dto=historicalPresentationRow(pr,true,activity,files.filter(v=>v.presentationRef?.ref?.id===pr.id));
      const at=result.apresentacoes.findIndex(v=>v.idApresentacao===pr.id);N(at>=0,'UNRESOLVED_DEPENDENCY');
      dto.documentos=result.apresentacoes[at].documentos||[];
      result.apresentacoes[at]=dto;
     }catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','ACCESS_REVOKED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}
    }else if(pr){
     const readiness=activity.promotion?f4PresentationContinuity_().inspect(activity,pr,get,clock()):null;
     if(readiness)result.pendencias.push({idApresentacao:pr.id,tipo:'CONTINUIDADE',status:readiness.state,statusRotulo:readiness.stateLabel,motivos:readiness.blockers,motivosDescritos:readiness.blockerDetails});
     const at=result.apresentacoes.findIndex(v=>v.idApresentacao===pr.id);
     if(at>=0){
      const linked=f4HistoricalLinkedPreagendaTheme_(pr,activity,get),linkedTheme=linked.docTheme||{};
      const diag=opts.listProjection?null:f4PresentationRegularizationDiagnostic_({kind:'historical',pr,activity,get,ports,clock,board:true,artifacts:files.filter(v=>v.presentationRef?.ref?.id===pr.id),preAgendaUnit:linked.unit,continuityReadiness:readiness});
      const item=result.apresentacoes[at],cycRef=activity.cycleRef?.kind==='cycle'?activity.cycleRef:null,photoPol=cycRef&&f4ActivitiesPhotoPolicy_(get,pr,cycRef).policy,photoEnabled=!!photoPol&&photoPol.usage==='PRESENTATION_PHOTO'&&photoPol.approved===true&&photoPol.active===true;
      const axis=linkedTheme.principalAxisRef||(pr.documentaryTheme?.principalAxisRef?.kind&&pr.documentaryTheme.principalAxisRef.kind!=='NONE'?pr.documentaryTheme.principalAxisRef:null);
      const secondary=linkedTheme.secondaryAxisRef||(pr.documentaryTheme?.secondaryAxisRef?.kind&&pr.documentaryTheme.secondaryAxisRef.kind!=='NONE'?pr.documentaryTheme.secondaryAxisRef:null);
      const matConf=pr.documentaryMaterialConference?.state==='CONFERRED'?pr.documentaryMaterialConference:null;
      const photoConf=pr.documentaryPhotoConference?.state==='CONFERRED'?pr.documentaryPhotoConference:null;
      if(!opts.listProjection)prefetch([pr.documentaryMaterial?.artifactRef,pr.photo?.artifactRef,matConf?.conferredBy,photoConf?.conferredBy].filter(hasRef).map(M.path));
      const matConfBy=matConf?.conferredBy?doc(matConf.conferredBy):null,photoConfBy=photoConf?.conferredBy?doc(photoConf.conferredBy):null;
      Object.assign(item,{
       ...(diag?{diagnosticoRegularizacao:diag,tituloPlaceholder:diag.tituloPlaceholder,realizacaoAtividadePendente:diag.realizacaoAtividadePendente}:{}),
       fotoReuniaoObrigatoria:!!photoEnabled&&photoPol.required===true,
       ...(pr.photo||photoConf?{}:photoEnabled?{statusFotoReuniao:photoPol.required===true?'PENDENTE':'OPCIONAL'}:{}),
       ...(linkedTheme.titleOrObject?{tema:linkedTheme.titleOrObject,tituloApresentacao:linkedTheme.titleOrObject}:{}),
       ...(linkedTheme.summary?{resumoTema:linkedTheme.summary}:{}),
       ...(axis?{eixoTematicoPrincipal:axis.id,eixoTematicoPrincipalRotulo:doc(axis)?.label||doc(axis)?.name||axis.id}:{}),
       ...(secondary?{eixoTematicoSecundario:secondary.id,eixoTematicoSecundarioRotulo:doc(secondary)?.label||doc(secondary)?.name||secondary.id}:{}),
       ...(linked.theme?.workflowState?{statusTituloEixo:titleStatus(linked.theme.workflowState)}:{}),
       ...((pr.documentaryMaterial?.artifactRef||pr.photo?.artifactRef)?{
        ...(pr.documentaryMaterial?.artifactRef?{canonicalMaterialFile:true}:{}),
        ...(pr.photo?.artifactRef?{canonicalPhotoFile:true}:{}),
        acoesMembro:{
         ...item.acoesMembro,
         ...(pr.documentaryMaterial?.artifactRef?{podeAbrirMaterial:true}:{}),
         ...(pr.photo?.artifactRef?{podeAbrirFotoReuniao:true}:{})
        }
       }:{}),
       ...(pr.photo?.link&&!item.linkFotoReuniao?{linkFotoReuniao:pr.photo.link}:{}),
       ...(matConf?{conferenciaDocumentalMaterial:{estado:'CONFERIDO',origem:matConf.sourceKind||'HISTORICAL_IMPORT',conferidoEm:new Date(M.ms(matConf.conferredAt)).toISOString(),conferidoPorId:matConf.conferredBy?.id||'',conferidoPorNome:typeof f4MemberNames_==='function'?f4MemberNames_().everydayLabel(get,matConf.conferredBy?.id,matConfBy?.displayName||''):(matConfBy?.displayName||''),observacoes:matConf.notes||''}}:{}),
       ...(photoConf?{conferenciaDocumentalFoto:{estado:'CONFERIDO',origem:photoConf.sourceKind||'ADMIN_REGULARIZED',conferidoEm:new Date(M.ms(photoConf.conferredAt)).toISOString(),conferidoPorId:photoConf.conferredBy?.id||'',conferidoPorNome:typeof f4MemberNames_==='function'?f4MemberNames_().everydayLabel(get,photoConf.conferredBy?.id,photoConfBy?.displayName||''):(photoConfBy?.displayName||''),observacoes:photoConf.notes||''}}:{})
      });
     }
    }
   }
   consistent();check(proofs);return result;
  });
  if(!activity.presentationSessionRef)return {apresentacoes:[],envolvidos:[],pendencias:[]};
  const session=doc(activity.presentationSessionRef);N(session?.activityRef?.id===activity.id&&session.slots.length<=2,'UNRESOLVED_DEPENDENCY','ACTIVITY_SESSION_DRIFT');
  const auth=ports.readAuthority([M.path(activity.presentationSessionRef)],false,'PRESENTATION_BOARD_READ','PRESC_'+session.cycleRef.id);
  const units=session.slots.map(slot=>doc(slot.unitRef));N(units.every(u=>u&&u.cycleRef.id===session.cycleRef.id),'UNRESOLVED_DEPENDENCY');
  if(opts.listProjection){
   prefetch(units.flatMap(u=>[u.thematicRequestRef,u.presentationRef].filter(Boolean).map(M.path)));
   prefetch(units.flatMap(u=>[doc(u.presentationRef)?.materialRequirementRef].filter(Boolean).map(M.path)));
   const pendencias=[];
   for(const u of units){
    const t=doc(u.thematicRequestRef),pr=doc(u.presentationRef),rq=doc(pr?.materialRequirementRef);
    const stTema=titleStatus(t?.workflowState);if(stTema!=='APROVADO')pendencias.push({idApresentacao:'APU_'+u.id,tipo:'TITULO_EIXO',status:stTema});
    const stMat=rq?.currentRegularizationRef?'APROVADO':rq?.currentSubmissionRef?'RECEBIDO':'PENDENTE';if(stMat!=='APROVADO')pendencias.push({idApresentacao:'APU_'+u.id,tipo:'MATERIAL',status:stMat});
    if(pr){
     const {policy}=f4ActivitiesPhotoPolicy_(get,pr),photo=pr.photo,enabled=policy?.approved&&policy.active&&policy.usage==='PRESENTATION_PHOTO';
     const stFoto=!enabled?'NAO_SE_APLICA':photo?({SUBMITTED:'RECEBIDO',CORRECTION_REQUESTED:'AJUSTE_SOLICITADO',APPROVED:'APROVADO',DISPENSED:'DISPENSADO'}[photo.state]||'PENDENTE'):(policy.required===true?'PENDENTE':'OPCIONAL');
     if(enabled&&policy.required===true&&!['APROVADO','DISPENSADO'].includes(stFoto))pendencias.push({idApresentacao:'APU_'+u.id,tipo:'FOTO',status:stFoto});
    }
   }
   consistent();f4SharedAuthz_().recheck(p=>db.get(p),auth.q,auth.proof,clock());return {apresentacoes:[],envolvidos:[],pendencias,qtdApresentacoes:units.length};
  }
  hydrate(units,true);
  const apresentacoes=units.map(u=>row(u,true,opts)),envolvidos=apresentacoes.map(p=>({idPessoa:p.idPessoaPrincipal,nome:p.nomeApresentador,...(p.socialNameApresentador?{socialName:p.socialNameApresentador}:{}),...(p.nicknameApresentador?{nickname:p.nicknameApresentador}:{}),...(p.nomePreferenciaApresentador?{preferredName:p.nomePreferenciaApresentador}:{}),...(p.institutionalCodeApresentador?{institutionalCode:p.institutionalCodeApresentador}:{}),papel:'APRESENTADOR'})),pendencias=[];
  for(const p of apresentacoes){if(p.fotoReuniaoObrigatoria&&!['APROVADO','DISPENSADO'].includes(p.statusFotoReuniao))pendencias.push({idApresentacao:p.idApresentacao,tipo:'FOTO',status:p.statusFotoReuniao});if(p.statusTituloEixo!=='APROVADO')pendencias.push({idApresentacao:p.idApresentacao,tipo:'TITULO_EIXO',status:p.statusTituloEixo});if(!['APROVADO','DISPENSADO'].includes(p.statusMaterial))pendencias.push({idApresentacao:p.idApresentacao,tipo:'MATERIAL',status:p.statusMaterial});}
  consistent();f4SharedAuthz_().recheck(p=>db.get(p),auth.q,auth.proof,clock());return {apresentacoes,envolvidos,pendencias};
 }
 function activityRelationsBatch(activities,opts={}){
  const results=new Map();
  if(!activities||!activities.length)return results;
  const sessionActs=[];
  for(const a of activities){
   if(f4ActivityHasHistoricalRelations_(a)){
    try{results.set(a.id,activityRelations(a,opts));}
    catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','M13_AUTHZ_DENIED'].includes(e.code))throw e;results.set(a.id,{restricted:true,apresentacoes:[],envolvidos:[],pendencias:[{tipo:'APRESENTACAO',status:'CONSULTA_RESTRITA'}]});}
   }else if(!a.presentationSessionRef){
    results.set(a.id,{apresentacoes:[],envolvidos:[],pendencias:[]});
   }else sessionActs.push(a);
  }
  if(!sessionActs.length)return results;
  cache.clear();calendarManagers.clear();materialOnly=false;
  prefetch(sessionActs.map(a=>M.path(a.presentationSessionRef)));
  const sessionsByCycle=new Map();
  for(const a of sessionActs){
   const session=doc(a.presentationSessionRef);
   N(session?.activityRef?.id===a.id&&session.slots.length<=2,'UNRESOLVED_DEPENDENCY','ACTIVITY_SESSION_DRIFT');
   const cid=session.cycleRef.id;
   if(!sessionsByCycle.has(cid))sessionsByCycle.set(cid,[]);
   sessionsByCycle.get(cid).push({activity:a,session});
  }
  const proofs=[],authorized=[],deniedCodes=['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','M13_AUTHZ_DENIED'];
  for(const [cycleId,group] of sessionsByCycle)for(let i=0;i<group.length;i+=32){
   const chunk=group.slice(i,i+32);
   try{
    proofs.push(ports.readAuthority(chunk.map(x=>M.path(x.activity.presentationSessionRef)),false,'PRESENTATION_BOARD_READ','PRESC_'+cycleId));
    authorized.push(...chunk);
   }catch(e){
    if(!deniedCodes.includes(e.code))throw e;
    for(const x of chunk)try{
     proofs.push(ports.readAuthority([M.path(x.activity.presentationSessionRef)],false,'PRESENTATION_BOARD_READ','PRESC_'+cycleId));
     authorized.push(x);
    }catch(inner){
     if(!deniedCodes.includes(inner.code))throw inner;
     results.set(x.activity.id,{restricted:true,apresentacoes:[],envolvidos:[],pendencias:[{tipo:'APRESENTACAO',status:'CONSULTA_RESTRITA'}]});
    }
   }
  }
  if(!authorized.length){consistent();return results;}
  prefetch(authorized.flatMap(x=>x.session.slots.map(slot=>M.path(slot.unitRef))));
  const allUnits=[];
  for(const x of authorized){
   x.units=x.session.slots.map(slot=>doc(slot.unitRef));
   N(x.units.every(u=>u&&u.cycleRef.id===x.session.cycleRef.id),'UNRESOLVED_DEPENDENCY');
   allUnits.push(...x.units);
  }
  if(opts.listProjection){
   prefetch(allUnits.flatMap(u=>[u.thematicRequestRef,u.presentationRef,u.cycleRef].filter(Boolean).map(M.path)));
   prefetch(allUnits.flatMap(u=>{
    const pr=doc(u.presentationRef),c=doc(u.cycleRef),fallbackCyc=pr?.activityRef?.resolution==='RESOLVED'&&doc(pr.activityRef.ref)?.cycleRef;
    return [pr?.materialRequirementRef,pr?.photoPolicyRef,pr?.photo?.policyRef,c?.currentConfigRef,fallbackCyc].filter(Boolean).map(M.path);
   }));
   prefetch(allUnits.flatMap(u=>{
    const pr=doc(u.presentationRef),rq=doc(pr?.materialRequirementRef),cyc=doc(pr?.cycleRef)||(u.cycleRef&&doc(u.cycleRef)),cfg=doc(cyc?.currentConfigRef);
    return [rq?.uploadPolicyRef,cfg?.parameters?.ordinaryMaterialRequirementRef].filter(Boolean).map(M.path);
   }));
   prefetch(allUnits.flatMap(u=>{
    const pr=doc(u.presentationRef),rq=doc(pr?.materialRequirementRef),up=doc(rq?.uploadPolicyRef),cyc=doc(pr?.cycleRef)||(u.cycleRef&&doc(u.cycleRef)),cfg=doc(cyc?.currentConfigRef),cfgReq=doc(cfg?.parameters?.ordinaryMaterialRequirementRef);
    return [up?.photoPolicyRef,cfgReq?.uploadPolicyRef].filter(Boolean).map(M.path);
   }));
   prefetch(allUnits.flatMap(u=>{
    const pr=doc(u.presentationRef),cyc=doc(pr?.cycleRef)||(u.cycleRef&&doc(u.cycleRef)),cfg=doc(cyc?.currentConfigRef),cfgReq=doc(cfg?.parameters?.ordinaryMaterialRequirementRef),cfgUp=doc(cfgReq?.uploadPolicyRef);
    return [cfgUp?.photoPolicyRef].filter(Boolean).map(M.path);
   }));
   for(const x of authorized){
    const pendencias=[];
    for(const u of x.units){
     const t=doc(u.thematicRequestRef),pr=doc(u.presentationRef),rq=doc(pr?.materialRequirementRef);
     const stTema=titleStatus(t?.workflowState);if(stTema!=='APROVADO')pendencias.push({idApresentacao:'APU_'+u.id,tipo:'TITULO_EIXO',status:stTema});
     const stMat=rq?.currentRegularizationRef?'APROVADO':rq?.currentSubmissionRef?'RECEBIDO':'PENDENTE';if(stMat!=='APROVADO')pendencias.push({idApresentacao:'APU_'+u.id,tipo:'MATERIAL',status:stMat});
     if(pr){
      const {policy}=f4ActivitiesPhotoPolicy_(get,pr),photo=pr.photo,enabled=policy?.approved&&policy.active&&policy.usage==='PRESENTATION_PHOTO';
      const stFoto=!enabled?'NAO_SE_APLICA':photo?({SUBMITTED:'RECEBIDO',CORRECTION_REQUESTED:'AJUSTE_SOLICITADO',APPROVED:'APROVADO',DISPENSED:'DISPENSADO'}[photo.state]||'PENDENTE'):(policy.required===true?'PENDENTE':'OPCIONAL');
      if(enabled&&policy.required===true&&!['APROVADO','DISPENSADO'].includes(stFoto))pendencias.push({idApresentacao:'APU_'+u.id,tipo:'FOTO',status:stFoto});
     }
    }
    results.set(x.activity.id,{apresentacoes:[],envolvidos:[],pendencias,qtdApresentacoes:x.units.length});
   }
  }else{
   hydrate(allUnits,true);
   prefetch(authorized.flatMap(x=>[x.session.activityRef?'activityAttendanceCollections/'+x.session.activityRef.id:null,x.session.activityRef?M.path(x.session.activityRef):null].filter(Boolean)));
   prefetch(allUnits.flatMap(u=>{const pr=doc(u.presentationRef),c=doc(u.cycleRef),cfg=doc(c?.currentConfigRef),cfgReq=doc(cfg?.parameters?.ordinaryMaterialRequirementRef),up=doc(pr?.materialRequirementRef?doc(pr.materialRequirementRef)?.uploadPolicyRef:cfgReq?.uploadPolicyRef);return [pr?.photoPolicyRef,pr?.photo?.policyRef,cfgReq?.uploadPolicyRef,up?.photoPolicyRef].filter(Boolean).map(M.path);}));
   for(const x of authorized){
    const apresentacoes=x.units.map(u=>row(u,true,opts)),envolvidos=apresentacoes.map(p=>({idPessoa:p.idPessoaPrincipal,nome:p.nomeApresentador,...(p.socialNameApresentador?{socialName:p.socialNameApresentador}:{}),...(p.nicknameApresentador?{nickname:p.nicknameApresentador}:{}),...(p.nomePreferenciaApresentador?{preferredName:p.nomePreferenciaApresentador}:{}),...(p.institutionalCodeApresentador?{institutionalCode:p.institutionalCodeApresentador}:{}),papel:'APRESENTADOR'})),pendencias=[];
    for(const p of apresentacoes){if(p.fotoReuniaoObrigatoria&&!['APROVADO','DISPENSADO'].includes(p.statusFotoReuniao))pendencias.push({idApresentacao:p.idApresentacao,tipo:'FOTO',status:p.statusFotoReuniao});if(p.statusTituloEixo!=='APROVADO')pendencias.push({idApresentacao:p.idApresentacao,tipo:'TITULO_EIXO',status:p.statusTituloEixo});if(!['APROVADO','DISPENSADO'].includes(p.statusMaterial))pendencias.push({idApresentacao:p.idApresentacao,tipo:'MATERIAL',status:p.statusMaterial});}
    results.set(x.activity.id,{apresentacoes,envolvidos,pendencias});
   }
  }
  consistent();
  const recheckFn=f4SharedAuthz_().recheck,recheckRead=p=>db.get(p),now=clock();
  for(const auth of proofs)recheckFn(recheckRead,auth.q,auth.proof,now);
  return results;
 }
 return {read,prepare,activityRelations,activityRelationsBatch};
}

function activityAttendanceCollectionsPath(id){return 'activityAttendanceCollections/'+id;}

// Single canonical evaluator shared by presentation lists, activity details and context actions.
 function f4PresentationRegularizationDiagnostic_(ctx){
  const M=f4ActivitiesModel_(),doc=r=>r?.kind&&r.kind!=='NONE'?ctx.get(M.path(r)):null,get=ctx.get,clock=ctx.clock,nowDay=M.day(clock());
  const pendencias=[],complementares=[],naoReconstruidos=[],opcionais=[],regularizados=[],impedimentos=[];
  const pushUnique=(arr,val)=>{if(val&&!arr.includes(val))arr.push(val);};
  const addImp=imp=>{if(imp&&!impedimentos.some(x=>x.codigo===imp.codigo))impedimentos.push(imp);};
  if(ctx.kind==='historical'){
   const pr=ctx.pr,activity=ctx.activity,ev=pr.provenanceHead&&doc(pr.provenanceHead),literal=ev?.literal||{},text=k=>typeof literal[k]==='string'?literal[k].trim():'';
   const cycRef=activity?.cycleRef?.kind==='cycle'?activity.cycleRef:null,c=cycRef&&doc(cycRef),cfg=c&&f4CycleEffectiveConfiguration_(doc(c.currentConfigRef),get);
   const rz=activity?.realizationRef&&doc(activity.realizationRef);
   const linked=ctx.preAgendaUnit?{unit:ctx.preAgendaUnit,theme:ctx.preAgendaUnit.thematicRequestRef&&doc(ctx.preAgendaUnit.thematicRequestRef),docTheme:f4ActivitiesDocumentaryTheme_(ctx.preAgendaUnit,ctx.preAgendaUnit.thematicRequestRef&&doc(ctx.preAgendaUnit.thematicRequestRef),null)}:f4HistoricalLinkedPreagendaTheme_(pr,activity,get);
   const ext=pr.documentaryTheme||{},lt=linked.docTheme||{};
   const axis=lt.principalAxisRef||(ext.principalAxisRef?.kind&&ext.principalAxisRef.kind!=='NONE'?ext.principalAxisRef:null);
   const secondary=lt.secondaryAxisRef||(ext.secondaryAxisRef?.kind&&ext.secondaryAxisRef.kind!=='NONE'?ext.secondaryAxisRef:null);
   const principalLabel=axis?(doc(axis)?.label||doc(axis)?.name||axis.id):text('EIXO_TEMATICO_PRINCIPAL'),secondaryLabel=secondary?(doc(secondary)?.label||doc(secondary)?.name||secondary.id):text('EIXO_TEMATICO_SECUNDARIO');
   const tituloPlaceholder=f4HistoricalPlaceholderTitle_(pr,literal);
   const title=lt.titleOrObject||ext.titleOrObject||(tituloPlaceholder?'':pr.title)||text('TITULO_APRESENTACAO'),summary=lt.summary||ext.summary||'';
   const principalReq=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.principalAxisRequired!==false,secAllowed=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.secondaryAxisEnabled===true;
   const missingRequiredTema=!title||!principalLabel&&principalReq||secAllowed&&!secondaryLabel;
   const missingTema=missingRequiredTema||!summary;
   const links={};for(const file of ctx.artifacts||[]){const e=file.provenanceHead&&doc(file.provenanceHead),k=e?.literal?.TIPO_ARQUIVO_ATIVIDADE;if(k&&file.link&&!links[k])links[k]=file.link;}
   const hasMaterial=!!(pr.documentaryMaterial?.artifactRef||links.SLIDE_APRESENTACAO||text('LINK_MATERIAL_APRESENTACAO'));
   const eligibleRealized=!!activity&&activity.recordMode==='NEW_V2'&&activity.status==='OCCURRED'&&activity.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT'&&!!rz?.recognized&&!!rz.occurred&&!!c&&c.recordMode!=='HISTORICAL_PARTIAL'&&(activity.historicalPresentationRefs||[]).some(r=>r.id===pr.id);
   const openOrOperable=!!cycRef&&!!c&&c.recordMode!=='HISTORICAL_PARTIAL'&&(eligibleRealized||c.status==='OPEN'||pr.photoPolicyRef);
   const cfgReq=(eligibleRealized&&!hasMaterial)?cfg?.parameters?.ordinaryMaterialRequirementRef&&doc(cfg.parameters.ordinaryMaterialRequirementRef):null,upPol=cfgReq?.uploadPolicyRef&&doc(cfgReq.uploadPolicyRef),matPolOk=!!upPol&&upPol.approved===true&&upPol.active===true&&upPol.workspace?.enabled===true;
   const hasPhoto=!!((pr.photo&&pr.photo.state!=='DISPENSED'&&(pr.photo.artifactRef||pr.photo.link))||links.FOTO_REUNIAO);
   const photoPol=(!hasPhoto&&openOrOperable)?f4ActivitiesPhotoPolicy_(get,pr,cycRef).policy:null,photoEnabled=!!photoPol&&photoPol.usage==='PRESENTATION_PHOTO'&&photoPol.approved===true&&photoPol.active===true;
   const photoBoardOk=photoEnabled&&photoPol.allowBoardUpload===true&&photoPol.workspace?.enabled===true;
   if(!title)pushUnique(pendencias,tituloPlaceholder?'Título real da apresentação pendente (registro com marcador genérico "Apresentação de Membro")':'Título da apresentação pendente');
   if(!principalLabel&&principalReq)pushUnique(pendencias,'Eixo temático principal pendente');
   if(secAllowed&&!secondaryLabel)pushUnique(pendencias,'Eixo temático secundário pendente');
   if(!summary)pushUnique(complementares,'Resumo do tema complementar ainda não informado');
   if(!missingRequiredTema)pushUnique(regularizados,linked.theme?.workflowState==='APPROVED'?'Título e eixos já aprovados':'Título e eixos já informados');
   if(summary)pushUnique(regularizados,'Resumo do tema já informado');
   if(hasMaterial)pushUnique(regularizados,'Slide/material já registrado');else pushUnique(pendencias,'Slide/material pendente');
   if(hasPhoto)pushUnique(regularizados,'Foto da reunião já registrada');
   else if(!photoEnabled){pushUnique(naoReconstruidos,'Foto da reunião não reconstruída na migração histórica');pushUnique(opcionais,'Foto da reunião sem política ativa de obrigatoriedade neste ciclo');}
   else if(photoPol.required===true)pushUnique(pendencias,'Foto da reunião pendente (obrigatória)');
   else pushUnique(opcionais,'Foto da reunião opcional neste ciclo (ainda não enviada)');
   const realizacaoAtividadePendente=!!activity&&activity.recordMode==='NEW_V2'&&activity.status==='SCHEDULED'&&!rz?.recognized&&!!activity.civilDate&&activity.civilDate<=nowDay;
   if(!eligibleRealized){
    if(activity?.status==='CANCELLED'||activity?.legacyStatus==='CANCELADA'||activity?.historicalResolution?.kind==='HISTORICAL_CANCELLED')addImp({codigo:'ATIVIDADE_CANCELADA',titulo:'Atividade cancelada',motivo:'Esta apresentação pertence a uma atividade cancelada.',procedimento:'Atividades canceladas não admitem realização nem regularização documental.',competencia:'Nenhuma ação aplicável',acaoDireta:null});
    else if(!c||c.recordMode==='HISTORICAL_PARTIAL'||c.status==='CLOSED')addImp({codigo:'CICLO_HISTORICO_SOMENTE_LEITURA',titulo:'Registro histórico de ciclo encerrado',motivo:'O ciclo '+(c?.cycleLabel||c?.id||'anterior')+' está encerrado e é somente leitura.',procedimento:'Consulte os dados preservados; regularizações extraordinárias valem apenas para o ciclo operacional vigente.',competencia:'Somente consulta',acaoDireta:null});
    else if(activity?.recordMode==='HISTORICAL_RECOGNIZED'){
     if(activity.historicalResolution?.kind==='HISTORICAL_RESCHEDULE')addImp({codigo:'HISTORICO_REAGENDADO_SEM_OPERACAO',titulo:'Reagendamento histórico sem sessão operacional',motivo:'A atividade consta como reagendamento histórico para '+(activity.civilDate||'data não informada')+', sem sessão operacional nem realização reconhecida.',procedimento:'Conferir institucionalmente se a atividade ocorreu ou deve ser cancelada antes de qualquer registro documental.',competencia:'Presidente, Vice-Presidente ou Diretor Administrativo',acaoDireta:null});
     else addImp({codigo:'HISTORICO_TERMINAL_SOMENTE_LEITURA',titulo:'Registro histórico definitivo',motivo:'A atividade foi encerrada em regime histórico definitivo somente leitura.',procedimento:'Regularização extraordinária indisponível para registros históricos definitivos.',competencia:'Somente consulta',acaoDireta:null});
    }else if(realizacaoAtividadePendente){
     const att=activity?.id?get('activityAttendanceCollections/'+activity.id):null;
     const chamadaFechada=att?.state==='CLOSED'&&!!att?.lastFinalizedAt;
     addImp({codigo:'REALIZACAO_ATIVIDADE_PENDENTE',titulo:'Realização da atividade ainda não reconhecida',motivo:'A atividade está planejada para '+activity.civilDate+(chamadaFechada?' (com chamada finalizada)':'')+', mas ainda não possui reconhecimento de realização.',procedimento:'Execute "Registrar realização" na atividade para confirmar oficialmente que a atividade ocorreu e liberar o registro administrativo extraordinário.',competencia:'Presidente, Vice-Presidente ou Diretor Administrativo',acaoDireta:'realize'});
    }else if(activity?.status==='SCHEDULED')addImp({codigo:'ATIVIDADE_FUTURA_PLANEJADA',titulo:'Atividade agendada para data futura',motivo:'A atividade está planejada para '+(activity.civilDate||'data futura')+' e ainda não ocorreu.',procedimento:'Aguarde a ocorrência da atividade ou utilize o fluxo ordinário de envio pelo apresentador.',competencia:'Apresentador ou Diretoria',acaoDireta:null});
    else if(activity?.status==='NOT_OCCURRED')addImp({codigo:'ATIVIDADE_NAO_OCORREU',titulo:'Atividade reconhecida como não ocorrida',motivo:'A atividade foi marcada como não ocorrida.',procedimento:'Apresentações de atividades não ocorridas não admitem regularização.',competencia:'Nenhuma ação aplicável',acaoDireta:null});
    else addImp({codigo:'ATIVIDADE_HISTORICA_NAO_PROMOVIDA',titulo:'Atividade histórica sem reconhecimento operacional',motivo:'A atividade ainda não possui reconhecimento operacional no ciclo atual.',procedimento:'Conclua o reconhecimento da atividade antes de operar apresentações.',competencia:'Presidente, Vice-Presidente ou Diretor Administrativo',acaoDireta:null});
    if(ctx.continuityReadiness?.state==='BLOCKED')for(const b of ctx.continuityReadiness.blockerDetails||[])if(b.code!=='FUTURE_SCHEDULED_ACTIVITY_REQUIRED')addImp({codigo:'CONTINUIDADE_'+b.code,titulo:b.label,motivo:b.reason,procedimento:b.procedure,competencia:b.competence,acaoDireta:null});
   }else{
    if(!hasMaterial&&!matPolOk)addImp({codigo:'POLITICA_MATERIAL_INDISPONIVEL',titulo:'Política de envio de slide indisponível',motivo:'O slide está pendente, mas a política ordinária de upload do ciclo não está ativa/aprovada para envio privado.',procedimento:'Revisar e aprovar a política de upload de material do ciclo.',competencia:'Presidente, Vice-Presidente ou Diretor Administrativo',acaoDireta:'config'});
    if(!hasPhoto&&photoEnabled&&photoPol.required===true&&!photoBoardOk)addImp({codigo:'POLITICA_FOTO_INDISPONIVEL',titulo:'Envio administrativo de foto não habilitado',motivo:'A política de foto obrigatória do ciclo não habilita envio privado pela diretoria.',procedimento:'Habilitar envio pela diretoria na política de foto do ciclo ou tornar a foto opcional.',competencia:'Presidente, Vice-Presidente ou Diretor Administrativo',acaoDireta:'config'});
    if(ctx.board&&!ctx.ports.commandAccess('THEME_REGULARIZE_ADMIN',[M.ref('presentation',pr.id)]))addImp({codigo:'SEM_COMPETENCIA_DIRETOR_ADMINISTRATIVO',titulo:'Competência de Diretor Administrativo exigida',motivo:'O registro administrativo extraordinário é privativo de Diretor Administrativo com função vigente e escopo no ciclo.',procedimento:'Solicite a atuação do Diretor Administrativo ou verifique a política/escopo de acesso.',competencia:'Diretor Administrativo',acaoDireta:null});
   }
   const secoes={tema:missingTema,material:!pr.documentaryMaterial&&!hasMaterial&&matPolOk,foto:!pr.photo&&!links.FOTO_REUNIAO&&photoBoardOk};
   const elegivel=!!(eligibleRealized&&Object.values(secoes).some(Boolean)&&(!ctx.board||ctx.ports.commandAccess('THEME_REGULARIZE_ADMIN',[M.ref('presentation',pr.id)])));
   const estadoDocumental=impedimentos.some(i=>['ATIVIDADE_CANCELADA','CICLO_HISTORICO_SOMENTE_LEITURA','HISTORICO_TERMINAL_SOMENTE_LEITURA'].includes(i.codigo))?'ENCERRADA':impedimentos.length&&!elegivel?'BLOQUEADA':(!pendencias.length&&!complementares.length)?'REGULARIZADA':naoReconstruidos.length&&regularizados.length?'PARCIALMENTE_RECONSTRUIDA':pendencias.length?'PENDENTE':'COMPLEMENTAR';
   const resumoBloqueio=impedimentos[0]?impedimentos[0].motivo+' '+impedimentos[0].procedimento:((!pendencias.length&&!complementares.length)?'Todas as pendências documentais desta apresentação já estão regularizadas.':!pendencias.length&&complementares.length?'Os itens obrigatórios estão completos; apenas informações complementares ou opcionais permanecem disponíveis para registro.':!Object.values(secoes).some(Boolean)?'Nenhuma seção documental disponível para regularização nesta apresentação.':'');
   return {elegivel,estadoDocumental,tituloPlaceholder,realizacaoAtividadePendente,secoes,pendencias,complementares,naoReconstruidos,opcionais,regularizados,impedimentos,resumoBloqueio};
  }
  const u=ctx.u,c=doc(u.cycleRef),cfg=f4CycleEffectiveConfiguration_(doc(c?.currentConfigRef),get),a=doc(u.assignmentRef),s=ctx.session||doc(a?.sessionRef),t=doc(u.thematicRequestRef),pr=doc(u.presentationRef),rz=doc(pr?.realizationRef),rq=doc(pr?.materialRequirementRef),activity=ctx.activity||(s?.activityRef&&doc(s.activityRef)),actRz=activity?.realizationRef&&doc(activity.realizationRef);
  const content=u.documentaryTheme?f4ActivitiesDocumentaryTheme_(u,t,pr):t?.candidate||{},axis=content.principalAxisRef||t?.principalAxisRef,secondary=content.secondaryAxisRef||t?.secondaryAxisRef;
  const scheduled=a&&['ACTIVE','CONFIRMED'].includes(a.status),inTime=!scheduled||s&&(f4CycleParameters_().dateAvailable(cfg?.parameters,'thematicMinimumDays',nowDay,s.civilDate)||f4ActivitiesPreagenda_().availableDeadline({get,now:clock()},s,'THEME',u));
  const currentTitle=pr&&f4ActivitiesTitleIsCurrent_(pr,t,doc(pr.finalConfirmationRef))?pr.title:content.titleOrObject||'';
  const principalReq=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.principalAxisRequired!==false,secAllowed=!f4CycleParameters_().isManaged(cfg?.parameters)||cfg?.parameters?.secondaryAxisEnabled===true;
  const activityRealized=activity?.recordMode==='NEW_V2'&&activity.status==='OCCURRED'&&actRz?.recognized===true&&actRz.occurred===true;
  const themeMode=(rz?.recognized&&rz.occurred||!rz&&activityRealized)?'REALIZED':a?.status==='CONFIRMED'&&s?.civilDate>=nowDay?'SCHEDULED':null;
  const cycleOpen=c?.status==='OPEN'&&c?.recordMode!=='HISTORICAL_PARTIAL';
  const needMatPol=cycleOpen&&(rq?!rq.currentSubmissionRef&&!rq.currentRegularizationRef&&!rq.openCorrectionCount&&!(rq.receiptRefs||[]).length:themeMode==='REALIZED');
  const cfgReq=needMatPol&&cfg?.parameters?.ordinaryMaterialRequirementRef&&doc(cfg.parameters.ordinaryMaterialRequirementRef);
  const upPol=needMatPol?doc(rq?.uploadPolicyRef||cfgReq?.uploadPolicyRef):null,matPolOk=!!upPol&&upPol.active===true&&upPol.approved===true&&upPol.workspace?.enabled===true&&needMatPol;
  const needPhotoPol=cycleOpen&&(!pr||!pr.photo)&&(!!pr||themeMode==='REALIZED');
  const phPol=needPhotoPol&&f4ActivitiesPhotoPolicy_(get,pr||{cycleRef:u.cycleRef},u.cycleRef).policy,photoOk=!!phPol&&phPol.usage==='PRESENTATION_PHOTO'&&phPol.approved===true&&phPol.active===true&&phPol.allowBoardUpload===true&&phPol.workspace?.enabled===true;
  const missingReqUnitTema=!currentTitle||(!axis||axis.kind==='NONE')&&principalReq||secAllowed&&(!secondary||secondary.kind==='NONE');
  const missingTemaFields=missingReqUnitTema||!content.summary;
  if(!currentTitle)pushUnique(pendencias,'Título da apresentação pendente');
  if((!axis||axis.kind==='NONE')&&principalReq)pushUnique(pendencias,'Eixo temático principal pendente');
  if(secAllowed&&(!secondary||secondary.kind==='NONE'))pushUnique(pendencias,'Eixo temático secundário pendente');
  if(!content.summary)pushUnique(complementares,'Resumo do tema complementar ainda não informado');
  if(!missingReqUnitTema)pushUnique(regularizados,t?.workflowState==='APPROVED'?'Título e eixos já aprovados':'Título e eixos já informados');
  if(content.summary)pushUnique(regularizados,'Resumo do tema já informado');
  if(rq?.currentRegularizationRef||rq?.currentSubmissionRef)pushUnique(regularizados,'Slide/material já submetido ou regularizado');else pushUnique(pendencias,'Slide/material pendente');
  if(pr?.photo)pushUnique(regularizados,'Foto da reunião já registrada');else if(!pr&&themeMode!=='REALIZED')pushUnique(naoReconstruidos,'Foto da reunião não reconstruída (apresentação ainda não materializada)');else if(phPol?.required===true)pushUnique(pendencias,'Foto da reunião pendente (obrigatória)');else pushUnique(opcionais,'Foto da reunião opcional neste ciclo');
  const realizacaoAtividadePendente=!!activity&&activity.recordMode==='NEW_V2'&&activity.status==='SCHEDULED'&&!actRz?.recognized&&!!(s?.civilDate||activity.civilDate)&&(s?.civilDate||activity.civilDate)<=nowDay;
  if(!themeMode){
   if(realizacaoAtividadePendente){
    const att=activity?.id?get('activityAttendanceCollections/'+activity.id):null;
    const chamadaFechada=att?.state==='CLOSED'&&!!att?.lastFinalizedAt;
    addImp({codigo:'REALIZACAO_ATIVIDADE_PENDENTE',titulo:'Realização da atividade ainda não reconhecida',motivo:'A atividade está planejada para '+(s?.civilDate||activity.civilDate)+(chamadaFechada?' (com chamada finalizada)':'')+', mas ainda não possui reconhecimento oficial de realização.',procedimento:'Acesse "Registrar realização" na atividade para confirmar se ela ocorreu. Em seguida, as pendências da apresentação ficarão disponíveis para registro administrativo.',competencia:'Presidente, Vice-Presidente ou Diretor Administrativo',acaoDireta:'realize'});
   }else if(a?.status==='CONFIRMED'&&!s)addImp({codigo:'SESSAO_AUSENTE',titulo:'Sessão da apresentação ausente',motivo:'A alocação não está vinculada a uma sessão operacional válida.',procedimento:'Configurar a sessão da apresentação.',competencia:'Presidente, Vice-Presidente ou Diretor Administrativo',acaoDireta:null});
   else addImp({codigo:'REALIZACAO_APRESENTACAO_PENDENTE',titulo:'Apresentação sem realização reconhecida',motivo:'A apresentação ainda não foi reconhecida como realizada.',procedimento:'Reconhecer a realização antes do registro extraordinário pós-realização.',competencia:'Presidente, Vice-Presidente ou Diretor Administrativo',acaoDireta:null});
  }else if(themeMode!=='REALIZED'&&u.membershipExit){
   addImp({codigo:'VINCULO_ENCERRADO',titulo:'Vínculo do apresentador encerrado',motivo:'O apresentador teve desligamento antes da realização da apresentação.',procedimento:'Apenas apresentações efetivamente realizadas admitem complemento após desligamento.',competencia:'Diretor Administrativo',acaoDireta:null});
  }else if(themeMode==='SCHEDULED'&&inTime&&missingTemaFields){
   addImp({codigo:'PRAZO_ORDINARIO_ABERTO',titulo:'Prazo ordinário ainda aberto',motivo:'O prazo ordinário para o apresentador enviar título e eixos ainda está aberto.',procedimento:'O apresentador pode enviar diretamente pelo Portal; o registro extraordinário aplica-se quando o prazo ordinário expirou ou após realização.',competencia:'Apresentador',acaoDireta:null});
  }
  if(ctx.board&&themeMode&&(themeMode==='REALIZED'||!u.membershipExit)&&!ctx.ports.commandAccess('THEME_REGULARIZE_ADMIN',[M.ref('unit',u.id)])){
   addImp({codigo:'SEM_COMPETENCIA_DIRETOR_ADMINISTRATIVO',titulo:'Competência de Diretor Administrativo exigida',motivo:'O registro administrativo extraordinário exige função vigente de Diretor Administrativo.',procedimento:'Solicite a operação a um Diretor Administrativo autorizado.',competencia:'Diretor Administrativo',acaoDireta:null});
  }
  const secoes={tema:(themeMode==='REALIZED'||!inTime)&&missingTemaFields,material:matPolOk,foto:photoOk};
  const elegivel=!!(themeMode&&(themeMode==='REALIZED'||!u.membershipExit)&&Object.values(secoes).some(Boolean)&&(!ctx.board||ctx.ports.commandAccess('THEME_REGULARIZE_ADMIN',[M.ref('unit',u.id)])));
  const estadoDocumental=impedimentos.length&&!elegivel?'BLOQUEADA':(!pendencias.length&&!complementares.length)?'REGULARIZADA':naoReconstruidos.length&&regularizados.length?'PARCIALMENTE_RECONSTRUIDA':pendencias.length?'PENDENTE':'COMPLEMENTAR';
  const resumoBloqueio=impedimentos[0]?impedimentos[0].motivo+' '+impedimentos[0].procedimento:((!pendencias.length&&!complementares.length)?'Todas as pendências documentais desta apresentação já estão regularizadas.':!pendencias.length&&complementares.length?'Os itens obrigatórios estão completos; apenas informações complementares ou opcionais permanecem disponíveis para registro.':'Nenhuma seção documental disponível para regularização nesta apresentação.');
  return {elegivel,estadoDocumental,tituloPlaceholder:false,realizacaoAtividadePendente,secoes,pendencias,complementares,naoReconstruidos,opcionais,regularizados,impedimentos,resumoBloqueio};
}

function f4ActivitiesOwnPresentationPage_({db,config,personId,fence,cursor,includeHistorical=false,pageSize=15}){
 const M=f4ActivitiesModel_(),C=f4Core_(),F=f4Firestore_(),PG=f4Pagination_();
 const resolvedSize=PG.enforceCanonicalPageSize(undefined,pageSize,[10,15,20,25],15);
 M.need(M.id(personId)&&Number.isSafeInteger(fence)&&fence>=0,'VALIDATION_ERROR');
 if(cursor){C.exact(cursor,['afterId','personId','fence',...('pageSize'in cursor?['pageSize']:[])]);M.need(M.id(cursor.afterId)&&cursor.personId===personId,'VALIDATION_ERROR');M.need(cursor.fence===fence&&(!('pageSize'in cursor)||cursor.pageSize===resolvedSize),'STALE_REVISION');}
 const root=f4DevBoundary_().root,base='projects/'+config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
 const limit=resolvedSize+1;
 const rows=db.query({collection:'presentationUnitHeads',filters:[{field:'personRef',op:'EQUAL',value:M.ref('person',personId)}],order:[{field:'__name__',direction:'ASCENDING'}],limit,...(cursor?{cursor:[new F.DocumentReference(base+'presentationUnitHeads/'+cursor.afterId)]}:{})});
 M.need(rows.every(r=>r.data.personRef?.kind==='person'&&r.data.personRef.id===personId),'AUTHORIZATION_DENIED');
 const historical=includeHistorical?db.query({collection:'canonicalPresentations',filters:[{field:'personRef.ref.id',op:'EQUAL',value:personId}],order:[{field:'__name__',direction:'ASCENDING'}],limit,...(cursor?{cursor:[new F.DocumentReference(base+'canonicalPresentations/'+cursor.afterId)]}:{})}):[];
 M.need(historical.every(r=>r.data.recordMode==='HISTORICAL_PARTIAL'&&r.data.personRef?.resolution==='RESOLVED'&&r.data.personRef.ref?.kind==='person'&&r.data.personRef.ref.id===personId),'AUTHORIZATION_DENIED');
 const merged=[...rows,...historical].map(r=>r.data).sort((a,b)=>a.id<b.id?-1:a.id>b.id?1:0);M.need(new Set(merged.map(r=>r.id)).size===merged.length,'UNRESOLVED_DEPENDENCY');
 const items=merged.slice(0,resolvedSize),hasMore=merged.length>resolvedSize;
 return {items,pagination:{pageSize:resolvedSize,hasMore,nextCursor:hasMore?{afterId:items.at(-1).id,personId,fence,pageSize:resolvedSize}:null}};
}

// SELF reuses literal history, without other participants or new file authority.
function f4ActivitiesHistoricalOwnPresentation_(pr,personId,get){
 const M=f4ActivitiesModel_(),N=M.need;
 N(pr?.recordMode==='HISTORICAL_PARTIAL'&&pr.personRef?.resolution==='RESOLVED'&&pr.personRef.ref?.kind==='person'&&pr.personRef.ref.id===personId,'AUTHORIZATION_DENIED');
 const activity=pr.activityRef?.resolution==='RESOLVED'&&pr.activityRef.ref?.kind==='activity'&&get(M.path(pr.activityRef.ref));
 N(f4ActivityHasHistoricalRelations_(activity)&&activity.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT'&&(activity.historicalPresentationRefs||[]).some(r=>r.id===pr.id&&M.path(r)==='canonicalPresentations/'+pr.id),'UNRESOLVED_DEPENDENCY');
 const ref=activity.historicalPresentationRefs.find(r=>r.id===pr.id);
 return f4ActivityHistoricalRelations_({...activity,historicalPresentationRefs:[ref],historicalInvolvedRefs:[]},get,[]).apresentacoes[0];
}
