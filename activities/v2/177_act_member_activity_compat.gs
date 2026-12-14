function f4ActivitiesMemberActivityCompat_(options,all,temporal){
 const M=f4ActivitiesModel_(),N=M.need,C=f4Core_(),F=f4Firestore_(),db=F.connect(options.config),get=p=>db.get(p),ports=options.ports,clock=options.clock||Date.now;
 function docPrefix(){return 'projects/'+options.config.projectId+'/databases/(default)/documents/'+(typeof f4DevBoundary_==='function'&&f4DevBoundary_().root?f4DevBoundary_().root+'/':'');}
 function cycleFor(date,cycleId){
  M.civil(date);
  if(cycleId){
   N(M.id(cycleId),'VALIDATION_ERROR');
   const c=get('presentationCycles/'+cycleId);
   N(c&&c.status==='OPEN'&&c.civilStart&&c.civilEnd&&M.gap(c.civilStart,date)>=0&&M.gap(date,c.civilEnd)>=0,'CONFIG_CAPABILITY_DISABLED','UNAMBIGUOUS_OPEN_CYCLE_REQUIRED');
   const auth=ports.readAuthority([M.path(M.ref('cycle',c.id))],false,'PRESENTATION_BOARD_READ','PRESC_'+c.id);
   return {cycle:c,auth};
  }
  const matches=[];let cursor=null,exhausted=false;
  for(let page=0;page<10;page++){
   const batch=db.query({collection:'presentationCycles',filters:[{field:'status',op:'EQUAL',value:'OPEN'}],limit:20,order:[{field:'__name__',direction:'ASCENDING'}],...(cursor?{cursor:[cursor]}:{})});
   for(const r of batch){
    const c=r.data;
    if(c?.status==='OPEN'&&c.civilStart&&c.civilEnd&&M.gap(c.civilStart,date)>=0&&M.gap(date,c.civilEnd)>=0){
     matches.push(c);
     if(matches.length>1)N(false,'CONFIG_CAPABILITY_DISABLED','UNAMBIGUOUS_OPEN_CYCLE_REQUIRED');
    }
   }
   if(batch.length<20){exhausted=true;break;}
   cursor=new F.DocumentReference(docPrefix()+batch[batch.length-1].path);
  }
  N(exhausted,'SCOPE_TOO_LARGE','OPEN_CYCLE_SCAN_INCOMPLETE');
  N(matches.length===1,'CONFIG_CAPABILITY_DISABLED','UNAMBIGUOUS_OPEN_CYCLE_REQUIRED');
  const cycle=matches[0],auth=ports.readAuthority([M.path(M.ref('cycle',cycle.id))],false,'PRESENTATION_BOARD_READ','PRESC_'+cycle.id);
  return {cycle,auth};
 }
 function recheck(auth){f4SharedAuthz_().recheck(get,auth.q,auth.proof,clock());}
 function units(cycle){return all('presentationUnitHeads',[{field:'cycleRef',op:'EQUAL',value:M.ref('cycle',cycle.id)}],10).map(r=>r.data).filter(u=>u.cycleRef?.id===cycle.id&&u.obligationRef);}
 function prefetchPaths(paths,cacheMap){
  const missing=[...new Set(paths)].filter(p=>p&&!cacheMap.has(p));
  if(!missing.length)return;
  if(typeof db.getMany==='function'){
   for(let i=0;i<missing.length;i+=180){const part=missing.slice(i,i+180),vals=db.getMany(part);part.forEach((p,j)=>cacheMap.set(p,vals[j]));}
   return;
  }
  for(const p of missing)cacheMap.set(p,get(p));
 }
 function display(unit,read=get){const head=read('memberAggregateHeads/'+unit.personRef.id);N(head?.paths?.includes(M.path(unit.personRef)),'UNRESOLVED_DEPENDENCY');const person=read(M.path(unit.personRef)),rga=head.paths.filter(p=>p.startsWith('memberIdentifiers/')).map(read).filter(v=>v?.idPessoa===unit.personRef.id&&v.kind==='RGA'&&v.active),profile=head.paths.includes('memberPrivateProfiles/'+unit.personRef.id)?read('memberPrivateProfiles/'+unit.personRef.id):null;N(rga.length<=1,'UNRESOLVED_DEPENDENCY','RGA_AMBIGUOUS');const social=typeof profile?.socialName==='string'?profile.socialName.trim():'';const pn=typeof profile?.preferredName==='string'?profile.preferredName.trim():'';const nick=typeof profile?.nickname==='string'?profile.nickname.trim():'';const fullName=person?.displayName||'';return {nomeExibicao:social||fullName,everydayName:typeof f4MemberNames_==='function'?f4MemberNames_().everydayName({fullName,givenNames:person?.givenNames,familyNames:person?.familyNames,socialName:social,nickname:nick,preferredName:pn}):(social||nick||pn||fullName),...(!social&&person&&Object.hasOwn(person,'givenNames')?{givenNames:person.givenNames,familyNames:person.familyNames}:{}),...(social?{socialName:social}:{}),...(nick?{nickname:nick}:{}),...(pn?{nomePreferencia:pn}:{}),...(person?.institutionalCode?{institutionalCode:person.institutionalCode}:{}),rga:rga[0]?.value||'',email:profile?.contactEmail||''};}
 function available(unit,at,read=get){const ob=read(M.path(unit.obligationRef));N(ob?.incidenceState==='INCIDENT'&&ob.result!=='SATISFIED'&&!unit.assignmentRef&&!unit.presentationRef,'INVALID_STATE_TRANSITION','PRESENTER_ALREADY_SCHEDULED');return f4ActivitiesMemberActivityPerson_(read,unit.personRef,at);}
 function read(params){
  const allowed=['idConfig','referencia',...('cycleId'in params?['cycleId']:[])];
  C.exact(params,allowed);
  const type=get('activityTypes/'+params.idConfig);N(type?.status==='ACTIVE'&&type.portalModel?.memberPresentation,'CONFIG_CAPABILITY_DISABLED');
  if(!params.referencia)return {membros:[]};
  const cycleIdParam=params.cycleId!==undefined&&params.cycleId!==null?String(params.cycleId).trim():'';
  const {cycle,auth}=cycleFor(params.referencia,cycleIdParam||undefined),at=C.civilStart(params.referencia),cycleUnits=units(cycle);
  const cacheMap=new Map(),cachedRead=p=>{if(!cacheMap.has(p))cacheMap.set(p,get(p));return cacheMap.get(p);};
  prefetchPaths(cycleUnits.flatMap(u=>[M.path(u.obligationRef),'memberAggregateHeads/'+u.personRef.id,M.path(u.personRef)]),cacheMap);
  const headPaths=cycleUnits.flatMap(u=>{const head=cachedRead('memberAggregateHeads/'+u.personRef.id);return Array.isArray(head?.paths)?head.paths.filter(p=>/^member(Identities|Links|Events|Identifiers|PrivateProfiles)\//.test(p)):[];});
  prefetchPaths(headPaths,cacheMap);
  const members=cycleUnits.map(unit=>{let eligible=true;try{available(unit,at,cachedRead);}catch(e){if(!['INVALID_STATE_TRANSITION','AUTHORIZATION_DENIED'].includes(e.code))throw e;eligible=false;}return {idPessoa:unit.personRef.id,...display(unit,cachedRead),idCiclo:cycle.id,elegivelApresentacao:eligible,situacaoApresentacaoNoCicloRotulo:eligible?'':'Indisponível para agendamento no ciclo'};});
  recheck(auth);return {membros:members};
 }
 function creation(body){const v=body.atividade,type=get('activityTypes/'+body.idConfig),time=temporal(v),{cycle,auth}=cycleFor(v.dataAtividade,v.cycleId),matches=units(cycle).filter(u=>u.personRef.id===v.idPessoaPrincipal);N(matches.length===1,'UNRESOLVED_DEPENDENCY','APPROVED_INCIDENCE_REQUIRED');const unit=matches[0];const context=f4ActivityCreationContext_(get,type,{...v,cycleId:cycle.id},clock());available(unit,time.startsAt);const config=f4CycleEffectiveConfiguration_(get(M.path(cycle.currentConfigRef)),get);N(config?.approved&&f4CycleParameters_().dateAvailable(config.parameters,'newDateMinimumDays',M.day(clock()),v.dataAtividade),'DEADLINE_VIOLATION','CYCLE_NEW_DATE_DEADLINE');N(typeof v.local==='string'&&v.local.trim(),'INCOMPLETE_REQUEST');const details=f4ActivityPortalDetails_(Object.fromEntries(Object.entries(v).filter(([k])=>['descricaoPublica','descricaoInterna','formato','responsavelInterno','responsavelEmail','publicoAlvo','observacoes'].includes(k))));N(details.formato,'INCOMPLETE_REQUEST');recheck(auth);return {type,context,temporal:time,details,memberSelection:{cycleRef:M.ref('cycle',cycle.id),...(context.academicSemesterRef?{academicSemesterRef:context.academicSemesterRef}:{}),unitRef:M.ref('unit',unit.id)},token:M.hash({idConfig:type.id,typeRevision:type.revision,cycleRevision:cycle.revision,configRevision:config.revision,context,unitRevision:unit.revision,personRevision:get('memberAggregateHeads/'+unit.personRef.id)?.revision,atividade:v})};}
 function prepare(input,value){const selection=value.memberSelection,p={activityRef:M.ref('activity','act_'+input.operationId),sessionRef:M.ref('session','session_'+input.operationId),typeRef:M.ref('activityType',value.type.id),...selection,...value.temporal,location:input.payload.atividade.local,details:value.details,decision:{reasonCode:'PORTAL_MODEL_CREATION',reason:'Criação confirmada pelo responsável no Portal'}};
  let intent={operationId:input.operationId,commandType:'ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE',payload:{...p,assessmentRef:M.ref('assessment','pending_'+input.operationId)}};
  let authorized=ports.prepare(intent);ports.authorizePrepared(get,authorized);
  const cycle=get(M.path(selection.cycleRef)),head=get('presentationCapacityHeads/'+cycle.id),registry=get('presentationCapacityHeads/registry');
  if(!(head?.state==='SEALED'&&head.synchronizedMembersEpoch===registry?.membersEpoch&&head.synchronizedCycleRegistryEpoch===registry?.cycleRegistryEpoch&&M.ms(head.validUntil)>clock()+5000)){const jobs=options.jobs||[],index=jobs.findIndex(j=>j.kind==='CAPACITY_SYNC'&&j.cycleId===cycle.id);N(index>=0&&options.pipeline,'UNRESOLVED_DEPENDENCY','CAPACITY_REFRESH_NOT_CONFIGURED');f4ActivitiesConfiguredJobs_({config:options.config,db,pipeline:options.pipeline,jobs,clock}).run(index);authorized=ports.prepare(intent);}
  const authorize=reader=>{ports.authorizePrepared(reader,authorized);return true;};
  const proof=f4ActivitiesPreparation_({db,clock,capacitySource:f4ActivitiesCapacitySource_({db,clock,config:options.config}),authorize,prefetchAuthority:tx=>ports.prefetchAuthority(tx),executionGate:()=>authorize(get)}).prepareCapacity(null,selection.cycleRef,cycle.currentConfigRef,{});
  return ports.prepare({...intent,payload:{...p,assessmentRef:proof}});
 }
 return {read,creation,prepare};
}