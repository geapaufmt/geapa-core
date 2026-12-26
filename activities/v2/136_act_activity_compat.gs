function f4ActivitiesActivityCompat_(options){
 const M=f4ActivitiesModel_(),N=M.need,C=f4Core_(),F=f4Firestore_(),db=F.connect(options.config),ports=options.ports,clock=options.clock||Date.now;
 const board=()=>ports.readAuthority(['activityAttendanceRegistry/current'],false);
 function portalRelations(value){return {...value,apresentacoesPublicas:value.apresentacoes.map(p=>({...p,linkMaterialPublico:p.linkMaterial||''})),envolvidosPublicos:value.envolvidos};}
 const denied=e=>['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED'].includes(e.code);
 function access(admin){return admin?{auth:board(),admin:true}:{auth:ports.readAuthority([],true,'ACTIVITY_AGENDA_READ_SELF'),admin:false};}
 // A missing right to presentation administration must not deny an otherwise
 // authorized activity detail. Never turn dependency/network failures into data.
 function relations(a){try{return f4ActivitiesPresentationCompat_(options).activityRelations(a);}catch(e){if(!denied(e))throw e;return {apresentacoes:[],envolvidos:[],pendencias:[{tipo:'APRESENTACAO',status:'CONSULTA_RESTRITA'}]};}}
 function recheck(a){ports.recheckAuthority(a);}
 const iso=t=>t?new Date(M.ms(t)).toISOString():'';
 const hour=t=>Utilities.formatDate(new Date(M.ms(t)),'America/Cuiaba','HH:mm');
 function priorJustification(a,c,personId,read=p=>db.get(p)){
  if(['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)||!c||!personId)return {};
  const id='a_'+M.hash({activity:a.id,person:personId}).slice(0,32),fact=read('activityAttendance/'+id),jr=fact?.pendingJustificationRef||fact?.lastJustificationRef,j=jr&&read(M.path(jr)),now=clock();
  return {podeJustificarAusenciaFutura:!!(a.typeSnapshot?.allowsJustification===true&&now<M.ms(a.startsAt)&&c.justificationOpensAt&&now>=M.ms(c.justificationOpensAt)&&!j&&fact?.applicableAtDate!==false&&a.status==='SCHEDULED'),justificativaPreviaEnviada:!!j&&j.state==='PREVIOUS',statusJustificativaPrevia:j?.state==='PREVIOUS'?'PREVIA':'',mensagemJustificativaPrevia:j?'Acompanhe em Meu vínculo > Minha frequência.':''};
 }
 function prefetchPriorJustifications(rows,collectionsMap,personId,cacheMap){
  if(!personId||!rows.length)return;
  const allFactPaths=[...new Set(rows.filter(a=>!['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)&&collectionsMap.get(a.id)).map(a=>'activityAttendance/a_'+M.hash({activity:a.id,person:personId}).slice(0,32)))];
  const missingFactPaths=allFactPaths.filter(p=>!cacheMap.has(p));
  for(let i=0;i<missingFactPaths.length;i+=180){const part=missingFactPaths.slice(i,i+180),vals=db.getMany(part);part.forEach((p,j)=>cacheMap.set(p,vals[j]));}
  const justPaths=[...new Set(allFactPaths.map(p=>{const f=cacheMap.get(p),jr=f?.pendingJustificationRef||f?.lastJustificationRef;return jr?M.path(jr):null;}).filter(p=>p&&!cacheMap.has(p)))];
  for(let i=0;i<justPaths.length;i+=180){const part=justPaths.slice(i,i+180),vals=db.getMany(part);part.forEach((p,j)=>cacheMap.set(p,vals[j]));}
 }
 function prefetchActivityDtoSources(rows,cacheMap){
  if(!rows.length)return;
  const loadPaths=paths=>{
   const missing=[...new Set(paths)].filter(p=>p&&!cacheMap.has(p));
   for(let i=0;i<missing.length;i+=180){const part=missing.slice(i,i+180),vals=db.getMany(part);part.forEach((p,j)=>cacheMap.set(p,vals[j]));}
  };
  loadPaths(rows.flatMap(a=>[
   ...(a.provenanceHead?.id?['migrationEvidence/'+a.provenanceHead.id]:[]),
   ...(a.academicSemesterId?['academicSemesters/'+a.academicSemesterId]:[]),
   ...(a.realizationRef?.kind&&a.realizationRef.kind!=='NONE'?[M.path(a.realizationRef)]:[]),
   ...(a.cycleRef?.kind==='cycle'?[M.path(a.cycleRef)]:[]),
   ...(a.presentationSessionRef?.kind&&a.presentationSessionRef.kind!=='NONE'?[M.path(a.presentationSessionRef)]:[])
  ]));
  const sessions=rows.map(a=>a.presentationSessionRef?.kind&&a.presentationSessionRef.kind!=='NONE'?cacheMap.get(M.path(a.presentationSessionRef)):null).filter(Boolean);
  loadPaths(sessions.flatMap(s=>(s.slots||[]).map(sl=>sl?.unitRef?M.path(sl.unitRef):null)));
  const units=sessions.flatMap(s=>(s.slots||[]).map(sl=>sl?.unitRef?cacheMap.get(M.path(sl.unitRef)):null)).filter(Boolean);
  loadPaths(units.map(u=>u.presentationRef?M.path(u.presentationRef):null));
  const pubs=units.map(u=>{const pr=u.presentationRef?cacheMap.get(M.path(u.presentationRef)):null;return pr?'publicPresentations/'+pr.id:null;});
  loadPaths(pubs);
 }
 function dto(a,c,admin,read=p=>db.get(p),listProjection=false,precomputedRelations=null){const value=f4ActivityPortalDto_(a,c,admin,clock,f4ActivityPublishedPresentations_(a,read),read);if(admin&&['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)&&a.provenanceHead)Object.assign(value,f4ActivityHistoricalDetails_(a,read));if(admin&&f4ActivityHasHistoricalRelations_(a)){value.qtdApresentacoes=a.historicalPresentationRefs?.length||0;value.possuiApresentacoes=value.qtdApresentacoes>0;}if(admin&&a.presentationSessionRef){try{const related=precomputedRelations||f4ActivitiesPresentationCompat_(options).activityRelations(a,{listProjection});if(related.restricted){value.pendencias=[{tipo:'APRESENTACAO',status:'CONSULTA_RESTRITA'}];}else{value.apresentacoes=related.apresentacoes;value.envolvidos=related.envolvidos;value.pendencias=related.pendencias;value.qtdApresentacoes=Number.isInteger(related.qtdApresentacoes)?related.qtdApresentacoes:related.apresentacoes.length;value.possuiApresentacoes=value.qtdApresentacoes>0;}}catch(e){if(!['AUTHORIZATION_DENIED','AUTH_BINDING_INVALID','M13_AUTHZ_DENIED'].includes(e.code))throw e;value.pendencias=[{tipo:'APRESENTACAO',status:'CONSULTA_RESTRITA'}];}}if(admin){value.podeEditar=value.podeEditar&&ports.commandAvailable('ACTIVITY_SAVE');value.podeConferir=value.podeConferir===true&&ports.commandAvailable('ACTIVITY_ADMIN_REVIEW');value.podeRegistrarChamadaAgora=value.podeRegistrarChamadaAgora&&ports.commandAvailable('ATTENDANCE_FINALIZE');value.podeRegistrarChamada=value.podeRegistrarChamada&&ports.commandAvailable('ATTENDANCE_FINALIZE');}return value;}

 function all(collection,filters=[],maxPages=4){const pageSize=['canonicalActivities','presentationArtifacts'].includes(collection)?100:20;let cursor,rows=[];for(let i=0;i<maxPages;i++){const page=db.query({collection,filters,limit:pageSize,order:[{field:'__name__',direction:'ASCENDING'}],...(cursor?{cursor:[cursor]}:{})});rows.push(...page);if(page.length<pageSize)return rows;cursor=new F.DocumentReference('projects/'+options.config.projectId+'/databases/(default)/documents/'+(f4DevBoundary_().root?f4DevBoundary_().root+'/':'')+page[page.length-1].path);}N(false,'SCOPE_TOO_LARGE','ACTIVITY_LIST_REQUIRES_PAGING');}
 function docPrefix(){return 'projects/'+options.config.projectId+'/databases/(default)/documents/'+(f4DevBoundary_().root?f4DevBoundary_().root+'/':'');}
 function refDoc(path){return new F.DocumentReference(docPrefix()+path);}
 function isCycleSegmentedRequest(params){
  if(!params||typeof params!=='object')return false;
  return params.catalogOnly===true||params.scope==='CYCLE'||params.unclassified===true||Boolean(params.cycleId)||['cursor','search','texto','semesterId','order','statusOperacional','statusPublicacao','visibilidade','modelo','tipo','subtipo','pendencia','modo'].some(k=>Object.hasOwn(params,k));
 }
 function buildCycleCatalog(){
  const rawCycles=all('presentationCycles',[],10).map(r=>r.data),rawSemesters=all('academicSemesters',[],10).map(r=>r.data),rawTypes=all('activityTypes',[],10).map(r=>r.data);
  const registry=db.get('presentationCapacityHeads/registry');
  const pagePref=typeof f4InstitutionalParameters_==='function'?f4InstitutionalParameters_().activityPageSize(p=>db.get(p)):{value:15,allowedValues:[10,15,20,25,30],integration:'DEFAULT_FALLBACK'};
  const openCycles=rawCycles.filter(c=>c.status==='OPEN'&&c.recordMode!=='HISTORICAL_PARTIAL');
  const explicitId=registry?.currentCycleRef?.kind==='cycle'?registry.currentCycleRef.id:null;
  const explicitOpen=explicitId?openCycles.find(c=>c.id===explicitId):null;
  const currentCycleId=explicitOpen?explicitOpen.id:(openCycles.length===1?openCycles[0].id:null);
  const currentCycleResolution=explicitOpen?'UNIQUE_EXPLICIT_CURRENT':(openCycles.length===1?'UNIQUE_OPEN_CYCLE':openCycles.length>1?'MULTIPLE_OPEN_CYCLES':'NO_OPEN_CYCLE');
  const statusWeight={OPEN:0,CLOSED:1,DRAFT:2};
  const sortedCycles=[...rawCycles].sort((x,y)=>{
   const wx=x.recordMode==='HISTORICAL_PARTIAL'?1:(statusWeight[x.status]??3),wy=y.recordMode==='HISTORICAL_PARTIAL'?1:(statusWeight[y.status]??3);
   if(wx!==wy)return wx-wy;
   const sx=x.civilStart||'',sy=y.civilStart||'';
   if(sx!==sy)return sy.localeCompare(sx);
   return String(x.cycleLabel||x.id).localeCompare(String(y.cycleLabel||y.id),'pt-BR')||x.id.localeCompare(y.id);
  });
  const semByCycle=new Map();
  for(const s of rawSemesters){const cid=s.cycleId||s.cycleRef?.id||'';if(!cid)continue;if(!semByCycle.has(cid))semByCycle.set(cid,[]);semByCycle.get(cid).push({id:s.id,label:s.label||s.semesterLabel||s.id,civilStart:s.civilStart??null,civilEnd:s.civilEnd??null});}
  for(const list of semByCycle.values())list.sort((x,y)=>String(y.civilStart||'').localeCompare(String(x.civilStart||''))||x.id.localeCompare(y.id));
  const cycles=sortedCycles.map(c=>({id:c.id,label:c.cycleLabel||c.id,status:c.status||'OPEN',recordMode:c.recordMode||'NEW_V2',civilStart:c.civilStart??null,civilEnd:c.civilEnd??null,isCurrent:c.id===currentCycleId,semesters:semByCycle.get(c.id)||[]}));
  const activeModels=rawTypes.filter(t=>t.status==='ACTIVE'&&t.portalModel);
  return {
   schemaVersion:'activities-cycle-catalog-v1',
   currentCycleId,
   currentCycleResolution,
   requiresCycleSelection:!currentCycleId,
   cycles,
   unclassifiedCategory:{id:'SEM_CICLO_RECONSTRUIDO',viewId:'activities_unclassified',label:'Registros históricos sem ciclo canônico'},
   defaultPageSize:pagePref.value,
   allowedPageSizes:pagePref.allowedValues,
   defaultPageSizeSource:pagePref.integration,
   filterOptions:{
    statusOperacionais:['PLANEJADA','REALIZADA','NAO_REALIZADA','CANCELADA','ARQUIVADA'],
    statusPublicacao:['RASCUNHO','PUBLICADA','OCULTA'],
    visibilidades:['DIRETORIA','MEMBROS','PUBLICA'],
    pendencias:['TITULO_EIXO','MATERIAL','FOTO_REUNIAO'],
    modelos:[...new Set(activeModels.map(t=>t.id))].sort(),
    tipos:[...new Set(activeModels.map(t=>t.portalModel?.type).filter(Boolean))].sort(),
    subtipos:[...new Set(activeModels.map(t=>t.portalModel?.subtype).filter(Boolean))].sort()
   },
   ultimaAtualizacao:new Date(clock()).toISOString()
  };
 }
 function readCycleScopedData({route,params,scope,relatedProofs,projectionPair=false}){
  const PG=f4Pagination_(),isAdminRoute=route==='/admin/atividades',visible=a=>a.publicationStatus==='PUBLICADO'&&['PUBLIC','MEMBERS'].includes(a.publishedVisibility);
  if(params.catalogOnly===true)return buildCycleCatalog();
  const pagePref=typeof f4InstitutionalParameters_==='function'?f4InstitutionalParameters_().activityPageSize(p=>db.get(p)):{value:15,allowedValues:[10,15,20,25,30],integration:'DEFAULT_FALLBACK'};
  const pageSize=PG.enforceCanonicalPageSize(params.pageSize,pagePref.value,pagePref.allowedValues,15);
  const requestedCycleId=params.cycleId==='SEM_CICLO_RECONSTRUIDO'?'':String(params.cycleId||'').trim();
  const isUnclassified=params.unclassified===true||params.cycleId==='SEM_CICLO_RECONSTRUIDO';
  let catalog=null,effectiveCycleId=isUnclassified?null:(requestedCycleId||null);
  if(!isUnclassified&&!effectiveCycleId){
   catalog=buildCycleCatalog();
   effectiveCycleId=catalog.currentCycleId||null;
  }
  const scopeKey=isUnclassified?'activities_unclassified':(effectiveCycleId?'activities_cycle_'+effectiveCycleId:'');
  if(!effectiveCycleId&&!isUnclassified){
   const emptyFilters={...(catalog?.filterOptions||{}),ciclos:[]};
   const emptyPag=PG.envelope({items:[],page:1,pageSize,hasMore:false,hasPrev:false,totalItems:0,scopeKey:'',fenceRevision:0});
   return projectionPair
    ?{bundle:{ok:true,data:{calendario:[],catalog,cycleId:null,unclassified:false,requiresCycleSelection:true,pagination:emptyPag,ultimaAtualizacao:catalog.ultimaAtualizacao}},...(scope.admin?{admin:{ok:true,data:{atividades:[],opcoesFiltros:emptyFilters,catalog,cycleId:null,unclassified:false,requiresCycleSelection:true,pagination:emptyPag,ultimaAtualizacao:catalog.ultimaAtualizacao}}}:{}),cycleId:null,unclassified:false,requiresCycleSelection:true,pagination:emptyPag}
    :(isAdminRoute?{atividades:[],opcoesFiltros:emptyFilters,catalog,cycleId:null,unclassified:false,requiresCycleSelection:true,pagination:emptyPag,ultimaAtualizacao:catalog.ultimaAtualizacao}:{calendario:[],detalhesPorId:{},catalog,cycleId:null,unclassified:false,requiresCycleSelection:true,pagination:emptyPag,ultimaAtualizacao:catalog.ultimaAtualizacao});
  }
  const selectedCycle=effectiveCycleId?db.get('presentationCycles/'+effectiveCycleId):null;
  const semRefs=(selectedCycle?.academicSemesterRefs||[]).filter(r=>r?.kind==='semester'&&r.id);
  const cycleSemesters=semRefs.length?db.getMany(semRefs.map(M.path)).filter(Boolean).map(s=>({id:s.id,label:s.label||s.semesterLabel||s.id,civilStart:s.civilStart??null,civilEnd:s.civilEnd??null})):[];
  const fenceRevision=db.get('portalReaderResourceFences/'+scopeKey)?.revision||0;
  let parsedFilters={};if(typeof params.filtros==='string'&&params.filtros.trim()){try{parsedFilters=JSON.parse(params.filtros);}catch{parsedFilters={};}}
  const semesterId=String(params.semesterId??parsedFilters.ciclo??'').trim();
  const searchRaw=String(params.search??params.texto??parsedFilters.texto??'');
  const searchNorm=PG.normalizeTextQuery(searchRaw);
  const statusOp=String(params.statusOperacional??parsedFilters.statusOperacional??'').trim();
  const statusPub=String(params.statusPublicacao??parsedFilters.statusPublicacao??'').trim();
  const vis=String(params.visibilidade??parsedFilters.visibilidade??'').trim();
  const modelo=String(params.modelo??parsedFilters.modelo??'').trim();
  const tipo=String(params.tipo??parsedFilters.tipo??'').trim();
  const subtipo=String(params.subtipo??parsedFilters.subtipo??'').trim();
  const pendencia=String(params.pendencia??parsedFilters.pendencia??'').trim();
  const modo=String(params.modo??'').trim();
  const order=String(params.order||'canonical').trim();
  N(['canonical','date-desc','date-asc','title-asc'].includes(order),'VALIDATION_ERROR');
  const filtersHash=C.hash(F.encode({semesterId,searchNorm,statusOp,statusPub,vis,modelo,tipo,subtipo,pendencia,modo,order}));
  const cursor=params.cursor?PG.validateCursor(params.cursor,{scopeKey,fenceRevision,pageSize,filtersHash}):null;
  const currentPage=cursor?.page||(Number.isInteger(cursor?.offset)?Math.floor(cursor.offset/pageSize)+1:1);
  const baseFilters=isUnclassified?[{field:'recordMode',op:'EQUAL',value:'HISTORICAL_PARTIAL'}]:[{field:'cycleRef',op:'EQUAL',value:M.ref('cycle',effectiveCycleId)}];
  const isEligibleUnclassified=a=>!isUnclassified||(!a.cycleId&&(!a.cycleRef||a.cycleRef.kind!=='cycle'));
  const authorizeAdminBatch=cands=>{
   if(!scope.admin||!cands.length)return new Set();
   const okIds=new Set();
   const authGrp=grp=>{const proof=ports.readAuthority(grp.map(a=>'canonicalActivities/'+a.id),false,'ACTIVITY_BOARD_READ');relatedProofs.push(proof);grp.forEach(a=>okIds.add(a.id));};
   for(let i=0;i<cands.length;i+=32){const grp=cands.slice(i,i+32);try{authGrp(grp);}catch(e){if(!denied(e))throw e;for(const row of grp)try{authGrp([row]);}catch(inner){if(!denied(inner))throw inner;}}}
   return okIds;
  };
  const hasFilter=Boolean(searchNorm||semesterId||statusOp||statusPub||vis||modelo||tipo||subtipo||pendencia||modo);
  const rawStatus=a=>a.recordMode==='HISTORICAL_PARTIAL'?(a.legacyStatus||'NAO_INFORMADO'):({SCHEDULED:'PLANEJADA',OCCURRED:'REALIZADA',REALIZED:'REALIZADA',NOT_OCCURRED:'NAO_REALIZADA',CANCELLED:'CANCELADA',ARCHIVED:'ARQUIVADA'}[a.status]||'NAO_INFORMADO');
  const rawPub=a=>a.publicationStatus==='PUBLICADO'?'PUBLICADA':(a.publicationStatus||'');
  const rawVis=a=>a.publicationStatus==='OCULTA'?'OCULTA':({BOARD:'DIRETORIA',MEMBERS:'MEMBROS',PUBLIC:'PUBLICA'}[a.publishedVisibility||'BOARD']||'DIRETORIA');
  const todayDay=M.day(clock()),semEvidence=new Map(),targetSemLabel=semesterId?(cycleSemesters.find(s=>s.id===semesterId)?.label||semesterId):'';
  const filterChunk=rows=>{
   let cands=rows.filter(a=>{
    if(!isAdminRoute&&!projectionPair&&!visible(a))return false;
    if(modo==='proximas'&&(rawStatus(a)!=='PLANEJADA'||(a.civilDate&&a.civilDate<todayDay)))return false;
    if(modo==='historico'&&(rawStatus(a)==='PLANEJADA'&&(!a.civilDate||a.civilDate>=todayDay)))return false;
    if(statusOp&&rawStatus(a)!==statusOp)return false;
    if(statusPub&&rawPub(a)!==statusPub)return false;
    if(vis&&rawVis(a)!==vis)return false;
    if(modelo&&(a.typeRef?.id||'')!==modelo)return false;
    if(tipo&&(a.typeSnapshot?.portalModel?.type||'')!==tipo)return false;
    if(subtipo&&(a.typeSnapshot?.portalModel?.subtype||'')!==subtipo)return false;
    if(searchNorm){
     const hay=PG.normalizeSearchText([a.id,a.title,a.location,a.civilDate,a.typeSnapshot?.name,a.typeSnapshot?.portalModel?.type,a.typeSnapshot?.portalModel?.subtype,a.details?.responsavelInterno,a.details?.descricaoPublica].filter(Boolean).join(' '));
     if(!hay.includes(searchNorm))return false;
    }
    return true;
   });
   if(semesterId&&cands.length){
    const evIds=[...new Set(cands.filter(a=>!a.academicSemesterId&&a.provenanceHead?.id).map(a=>'migrationEvidence/'+a.provenanceHead.id))].filter(p=>!semEvidence.has(p));
    for(let i=0;i<evIds.length;i+=180){const part=evIds.slice(i,i+180),vals=db.getMany(part);part.forEach((p,j)=>semEvidence.set(p,vals[j]));}
    cands=cands.filter(a=>{
     const ev=a.provenanceHead?.id?semEvidence.get('migrationEvidence/'+a.provenanceHead.id):null;
     const litSem=ev?.literal?.ANO&&ev?.literal?.SEMESTRE?ev.literal.ANO+'/'+ev.literal.SEMESTRE:'';
     return a.academicSemesterId===semesterId||litSem===targetSemLabel||a.academicSemesterId===targetSemLabel;
    });
   }
   if(pendencia&&isAdminRoute&&cands.length){
    const relTargets=cands.filter(a=>a.presentationSessionRef||(a.historicalPresentationRefs||[]).length);
    const relMap=relTargets.length?f4ActivitiesPresentationCompat_(options).activityRelationsBatch(relTargets,{listProjection:true}):new Map();
    cands=cands.filter(a=>{
     if(!a.presentationSessionRef&&!(a.historicalPresentationRefs||[]).length)return false;
     const rel=relMap.get(a.id)||{pendencias:[]};
     return (rel.pendencias||[]).some(p=>p.tipo===pendencia&&!['APROVADO','DISPENSADO','CONSULTA_RESTRITA','FECHADA'].includes(p.status));
    });
   }
   return cands;
  };
  const fastCanonical=order==='canonical';
  let pageRows=[],adminPageIds=new Set(),hasMore=false,totalItems=null,afterCursorId=cursor?.afterId||null,scanExhausted=false;
  if(fastCanonical){
   const collected=[],memberCollected=[];
   let scanCursor=afterCursorId?refDoc('canonicalActivities/'+afterCursorId):null;
   const targetCount=pageSize+1,chunkLimit=hasFilter?Math.min(100,Math.max(50,targetCount*3)):Math.min(100,Math.max(targetCount,isUnclassified||(!scope.admin&&!projectionPair)?35:targetCount));
   for(let scan=0;scan<40;scan++){
    const rawBatch=db.query({collection:'canonicalActivities',filters:baseFilters,limit:chunkLimit,order:[{field:'__name__',direction:'ASCENDING'}],...(scanCursor?{cursor:[scanCursor]}:{})}).map(r=>r.data);
    if(!rawBatch.length){scanExhausted=true;break;}
    scanCursor=refDoc('canonicalActivities/'+rawBatch[rawBatch.length-1].id);
    const activeBatch=rawBatch.filter(a=>a.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT'&&isEligibleUnclassified(a));
    const candidateBatch=hasFilter?filterChunk(activeBatch):activeBatch;
    const authOk=scope.admin?authorizeAdminBatch(candidateBatch):new Set();
    for(const a of candidateBatch){
     const adminOk=scope.admin&&authOk.has(a.id),visOk=visible(a);
     if(projectionPair){
      if(adminOk||visOk)collected.push({a,adminOk,visOk});
     }else if(isAdminRoute){
      if(adminOk)collected.push({a,adminOk,visOk});
     }else{
      if(visOk)memberCollected.push({a,adminOk,visOk});
     }
     if((projectionPair?collected:isAdminRoute?collected:memberCollected).length>=targetCount)break;
    }
    if((projectionPair?collected:isAdminRoute?collected:memberCollected).length>=targetCount)break;
    if(rawBatch.length<chunkLimit){scanExhausted=true;break;}
   }
   const chosen=projectionPair?collected:isAdminRoute?collected:memberCollected;
   hasMore=chosen.length>pageSize||(!scanExhausted&&chosen.length===pageSize);
   const sliced=chosen.slice(0,pageSize);
   pageRows=sliced.map(x=>x.a);
   adminPageIds=new Set(sliced.filter(x=>x.adminOk).map(x=>x.a.id));
  }else{
   let allInCycle=[],scanCursor=null;
   for(let scan=0;scan<20;scan++){
    const batch=db.query({collection:'canonicalActivities',filters:baseFilters,limit:100,order:[{field:'__name__',direction:'ASCENDING'}],...(scanCursor?{cursor:[scanCursor]}:{})}).map(r=>r.data);
    if(!batch.length)break;
    allInCycle.push(...batch.filter(a=>a.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT'&&isEligibleUnclassified(a)));
    if(batch.length<100)break;
    scanCursor=refDoc('canonicalActivities/'+batch[batch.length-1].id);
   }
   let candidates=hasFilter?filterChunk(allInCycle):allInCycle.filter(a=>isAdminRoute||visible(a));
   candidates.sort((x,y)=>{
    if(order==='date-desc')return String(y.civilDate||'').localeCompare(String(x.civilDate||''))||x.id.localeCompare(y.id);
    if(order==='date-asc')return String(x.civilDate||'9999-99-99').localeCompare(String(y.civilDate||'9999-99-99'))||x.id.localeCompare(y.id);
    if(order==='title-asc')return String(x.title||'').localeCompare(String(y.title||''))||x.id.localeCompare(y.id);
    return x.id.localeCompare(y.id);
   });
   totalItems=candidates.length;
   const offset=cursor?.offset||0;
   const windowRows=candidates.slice(offset,offset+pageSize);
   const authOk=scope.admin?authorizeAdminBatch(windowRows):new Set();
   pageRows=windowRows.filter(a=>isAdminRoute?authOk.has(a.id):visible(a));
   adminPageIds=authOk;
   hasMore=offset+pageSize<totalItems;
  }
  const collections=new Map();
  if(pageRows.length){
   const colPaths=pageRows.map(a=>'activityAttendanceCollections/'+a.id);
   for(let i=0;i<colPaths.length;i+=100){const part=colPaths.slice(i,i+100),vals=db.getMany(part);part.forEach((_,j)=>collections.set(pageRows[i+j].id,vals[j]));}
  }
  const evidence=new Map();
  prefetchActivityDtoSources(pageRows,evidence);
  const memberRowsForPJ=pageRows.filter(a=>projectionPair?visible(a):!isAdminRoute);
  prefetchPriorJustifications(memberRowsForPJ,collections,scope.auth.personId,evidence);
  const literal=p=>{if(!evidence.has(p))evidence.set(p,db.get(p));return evidence.get(p);};
  const memberList=memberRowsForPJ.map(a=>f4ActivityProjectionCalendarRow_({...dto(a,collections.get(a.id),false,literal),...priorJustification(a,collections.get(a.id),scope.auth.personId,literal)},false));
  const adminRows=(projectionPair&&scope.admin||isAdminRoute)?pageRows.filter(a=>adminPageIds.has(a.id)):[];
  const adminSessionRows=adminRows.filter(a=>a.presentationSessionRef);
  const adminRelMap=adminSessionRows.length?f4ActivitiesPresentationCompat_(options).activityRelationsBatch(adminSessionRows,{listProjection:true}):new Map();
  const adminList=(projectionPair&&scope.admin||isAdminRoute)?adminRows.map(a=>f4ActivityProjectionCalendarRow_(dto(a,collections.get(a.id),true,literal,true,adminRelMap.get(a.id)||null),true)):null;
  const lastRow=pageRows.length?pageRows[pageRows.length-1]:null;
  const nextCursor=hasMore?(fastCanonical?(lastRow?PG.makeCursor({afterId:lastRow.id,page:currentPage+1,pageSize,scopeKey,fenceRevision,filtersHash,direction:'NEXT'}):null):PG.makeCursor({offset:(cursor?.offset||0)+pageSize,page:currentPage+1,pageSize,scopeKey,fenceRevision,filtersHash,direction:'NEXT'})):null;
  const pagination=PG.envelope({items:adminList||memberList,page:currentPage,pageSize,hasMore,hasPrev:currentPage>1,nextCursor,totalItems,scopeKey,fenceRevision,mode:fastCanonical?'CURSOR':'OFFSET_CYCLE'});
  const cycleSemLabels=cycleSemesters.map(s=>s.label);
  const valuesOf=key=>[...new Set((adminList||memberList).map(item=>item[key]).filter(Boolean))].sort();
  const opcoesFiltros={statusOperacionais:['PLANEJADA','REALIZADA','NAO_REALIZADA','CANCELADA','ARQUIVADA'],statusPublicacao:['RASCUNHO','PUBLICADA','OCULTA'],visibilidades:['DIRETORIA','MEMBROS','PUBLICA'],pendencias:['TITULO_EIXO','MATERIAL','FOTO_REUNIAO'],ciclos:cycleSemLabels,semestres:cycleSemesters,modelos:valuesOf('idConfigModelo'),tipos:valuesOf('tipoAtividade'),subtipos:valuesOf('subtipoAtividade')};
  const stamped=new Date(clock()).toISOString();
  if(projectionPair){
   const adminData=adminList?{atividades:adminList,opcoesFiltros,cycleId:effectiveCycleId,unclassified:isUnclassified,requiresCycleSelection:false,pagination,ultimaAtualizacao:stamped}:null;
   const bundleData={calendario:memberList,cycleId:effectiveCycleId,unclassified:isUnclassified,requiresCycleSelection:false,pagination,ultimaAtualizacao:stamped};
   return {bundle:{ok:true,data:bundleData},...(adminData?{admin:{ok:true,data:adminData}}:{}),cycleId:effectiveCycleId,unclassified:isUnclassified,requiresCycleSelection:false,pagination};
  }
  if(isAdminRoute)return {atividades:adminList||[],opcoesFiltros,cycleId:effectiveCycleId,unclassified:isUnclassified,requiresCycleSelection:false,pagination,ultimaAtualizacao:stamped};
  if(route==='/atividades/listar')return {calendario:memberList,cycleId:effectiveCycleId,unclassified:isUnclassified,requiresCycleSelection:false,pagination,ultimaAtualizacao:stamped};
  return {calendario:memberList,detalhesPorId:Object.fromEntries(memberList.map(d=>[d.idAtividade,d])),cycleId:effectiveCycleId,unclassified:isUnclassified,requiresCycleSelection:false,pagination,ultimaAtualizacao:stamped};
 }
 function realizationHistory(a){const items=[],seen=new Set();let ref=a.realizationRef;while(ref&&ref.kind!=='NONE'){N(ref.kind==='activityRealization'&&!seen.has(ref.id)&&items.length<30,'UNRESOLVED_DEPENDENCY','REALIZATION_HISTORY');seen.add(ref.id);const value=db.get(M.path(ref));N(value?.activityRef?.id===a.id&&value.recognized===true,'UNRESOLVED_DEPENDENCY');items.push({id:value.id,ocorreu:value.occurred,dataOcorrencia:value.occurrenceTemporalObject.civilDate,motivo:typeof value.basis?.reason==='string'?value.basis.reason:'',reconhecidaEm:iso(value.recognizedAt)});ref=value.predecessorRef;}return items;}
 function read(route,params={}){return ports.readWithAuthoritySnapshot(check=>readSnapshot(route,params,check));}
 function readSnapshot(route,params,check,projectionPair=false,projectionIds=null){
  const admin=route.startsWith('/admin/')||['/atividades/modelos','/atividades/modelo/membros-apresentadores'].includes(route);let scope;
  if(projectionPair){try{scope=access(true);}catch(e){if(!denied(e))throw e;scope=access(false);}}else scope=access(admin);
  const epoch=db.get('activityAttendanceRegistry/current')?.epoch||0,relatedProofs=[];let data;
  if(route==='/atividades/modelo/membros-apresentadores'){N(scope.admin,'AUTHORIZATION_DENIED');data=f4ActivitiesMemberActivityCompat_(options,all,temporal).read(params);}
  else if(route==='/atividades/acoes-proprias'){
   C.exact(params,['items']);N(Array.isArray(params.items)&&params.items.length<=32,'SCOPE_TOO_LARGE');const seen=new Set();data={};
   for(const item of params.items){C.exact(item,['id','sourceActivityRevision','sourceCollectionRevision']);N(M.id(item.id)&&!seen.has(item.id),'VALIDATION_ERROR');seen.add(item.id);
    const a=db.get('canonicalActivities/'+item.id),c=db.get('activityAttendanceCollections/'+item.id);N(a&&a.publicationStatus==='PUBLICADO'&&['PUBLIC','MEMBERS'].includes(a.publishedVisibility),'AUTHORIZATION_DENIED');
    N(a.revision===item.sourceActivityRevision&&(c?.revision||0)===item.sourceCollectionRevision,'STALE_REVISION','AGENDA_CHANGED');data[item.id]=priorJustification(a,c,scope.auth.personId);
   }
  }
  else if(route==='/atividades/modelos'){N(scope.admin,'AUTHORIZATION_DENIED');const cycles=all('presentationCycles',[],10).map(r=>r.data).filter(c=>c.status==='OPEN'&&c.recordMode==='NEW_V2'),policies=all('activityPolicies',[],10).map(r=>r.data).filter(p=>p.approved===true&&p.active!==false&&p.recordMode==='NEW_V2');data={modelos:all('activityTypes',[],10).filter(r=>r.data.status==='ACTIVE'&&r.data.portalModel).map(r=>({...f4ActivityPortalModelDto_(r.data),originalModel:!!r.data.governance,usageContexts:cycles.filter(c=>!r.data.governance||f4OriginalModelUsage_(p=>db.get(p),r.data,c.id)).map(c=>({...f4CycleMeetingDefaults_(p=>db.get(p),{kind:'cycle',id:c.id}),attendanceRequired:r.data.countsAttendance===true,attendancePolicies:policies.filter(p=>p.cycleRef?.id===c.id).map(p=>({id:p.id,label:p.label||p.name||p.id,revision:p.revision,preferred:p.id===r.data.attendancePolicyRef?.id}))}))})).filter(v=>v.usageContexts.length)};}
  else if(['/atividades/detalhe','/admin/atividades/detalhe'].includes(route)){
   N(M.id(params.idAtividade),'VALIDATION_ERROR');const a=db.get('canonicalActivities/'+params.idAtividade);N(a&&a.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT'&&(scope.admin||a.publicationStatus==='PUBLICADO'&&['PUBLIC','MEMBERS'].includes(a.publishedVisibility)),'AUTHORIZATION_DENIED');
   if(admin)relatedProofs.push(ports.readAuthority(['canonicalActivities/'+a.id],false,'ACTIVITY_BOARD_READ'));
   const collection=db.get('activityAttendanceCollections/'+a.id);
   let relData=admin?relations(a):null,editPolicy=null,canFinalizeOnRealize=false,modelosDisponiveis=[],semestresDisponiveis=[],ciclosDisponiveis=[],propostasRetificacao=[];
   const item={...dto(a,collection,scope.admin,undefined,false,a.presentationSessionRef?relData:null),...priorJustification(a,collection,scope.auth.personId)};if(!admin){const related=relations(a);item.documentosConsultados=true;item.documentosEstado=related.pendencias.some(p=>p.status==='CONSULTA_RESTRITA')?'RESTRICTED':'AVAILABLE';if(item.documentosEstado==='AVAILABLE'){item.apresentacoesPublicas=f4ActivityDocumentaryRows_(related.apresentacoes);item.apresentacoes=item.apresentacoesPublicas;}}
   if(admin){
    const readFn=p=>db.get(p);
    item.dimensoesOperacionais=f4ActivityDimensions_(a,collection,relData.apresentacoes||item.apresentacoes||[],readFn,clock());
    editPolicy=f4ActivityEditPolicy_().evaluate({a,c:collection,get:readFn,ports,clock,board:true,actorPersonId:scope.auth.personId,config:options.config});
    item.podeEditar=editPolicy.podeEditar;
    const cycle=a.cycleRef?.kind==='cycle'?db.get(M.path(a.cycleRef)):null;
    if(editPolicy.campos?.cycleId?.editavel){
     ciclosDisponiveis=all('presentationCycles',[],10).map(r=>r.data).filter(cy=>cy.status==='OPEN'&&cy.recordMode==='NEW_V2').map(cy=>({id:cy.id,label:cy.cycleLabel||cy.id,civilStart:cy.civilStart??null,civilEnd:cy.civilEnd??null}));
    }
    if(cycle?.academicSemesterRefs)semestresDisponiveis=cycle.academicSemesterRefs.map(r=>r?.kind==='semester'?db.get(M.path(r)):null).filter(Boolean).map(s=>({id:s.id,label:s.label||s.semesterLabel||s.id,civilStart:s.civilStart??null,civilEnd:s.civilEnd??null}));
    if(editPolicy.campos?.idConfigModelo?.editavel||editPolicy.podeProporRetificacaoNivel3){
     modelosDisponiveis=all('activityTypes',[],10).map(r=>r.data).filter(t=>t.status==='ACTIVE'&&t.portalModel&&(!t.governance||f4OriginalModelUsage_(readFn,t,a.cycleId||a.cycleRef?.id))).map(t=>({idConfig:t.id,nome:t.name||t.id,cargaHoraria:t.durationMinutes!=null?t.durationMinutes/60:null,contaPresenca:t.countsAttendance===true,contaFalta:t.countsAbsence===true,permiteJustificativa:t.allowsJustification===true}));
    }
    const proposals=all('activityRectificationProposals',[{field:'activityRef.id',op:'EQUAL',value:a.id}]).map(r=>r.data).sort((x,y)=>(M.ms(y.proposedAt)||0)-(M.ms(x.proposedAt)||0));
    propostasRetificacao=proposals.map(pr=>{
     const propName=pr.proposerPersonId?(typeof f4MemberNames_==='function'?f4MemberNames_().everydayLabel(db,pr.proposerPersonId,pr.proposerPersonId):(db.get('memberIdentities/'+pr.proposerPersonId)?.displayName||pr.proposerPersonId)):'';
     const decName=pr.decidedByPersonId?(typeof f4MemberNames_==='function'?f4MemberNames_().everydayLabel(db,pr.decidedByPersonId,pr.decidedByPersonId):(db.get('memberIdentities/'+pr.decidedByPersonId)?.displayName||pr.decidedByPersonId)):'';
     const isPending=pr.state==='PENDING';
     return {id:pr.id||'',revision:pr.revision??0,estado:pr.state||'',criadaEm:iso(pr.proposedAt),proponentePessoaId:pr.proposerPersonId||'',proponenteNome:propName,baseActivityRevision:pr.baseActivityRevision??null,motivo:pr.reason||'',alteracoes:pr.changes||[],impactos:pr.impacts||[],decididaEm:pr.decidedAt?iso(pr.decidedAt):'',decisorNome:decName,motivoDecisao:pr.decisionReason||pr.revokeReason||'',podeDecidir:!!(isPending&&editPolicy.podeDecidirRetificacaoNivel3&&pr.proposerPersonId!==scope.auth.personId),podeRevogar:!!(isPending&&(pr.proposerPersonId===scope.auth.personId||editPolicy.podeDecidirRetificacaoNivel3))};
    });
    canFinalizeOnRealize=!!(ports.commandAccess('ACTIVITY_REALIZE',[M.ref('activity',a.id)])&&ports.commandAccess('ATTENDANCE_FINALIZE',[M.ref('activity',a.id)])&&!['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)&&a.status==='SCHEDULED'&&!a.realizationRef&&collection&&['DRAFT','OPEN','REOPENED'].includes(collection.state)&&collection.rosterCount>0&&collection.rosterActivityRevision===a.revision&&f4AttendanceOperationalWindow_(a,collection,clock()));
   }
   const canPublicationSet=admin?ports.commandAccess('ACTIVITY_PUBLICATION_SET',[M.ref('activity',a.id)]):false;
   data=admin?{atividade:item,canonicalActivityRevision:a.revision,historicoRealizacao:realizationHistory(a),podeRegistrarRealizacao:ports.commandAvailable('ACTIVITY_REALIZE')&&!['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)&&!['CANCELLED','ARCHIVED'].includes(a.status),podeFinalizarChamadaNaRealizacao:canFinalizeOnRealize,collectionRevisionParaRealizacao:canFinalizeOnRealize?collection.revision:null,politicaEdicao:editPolicy,camposEditaveis:editPolicy.camposEditaveisLista,dimensoesOperacionais:item.dimensoesOperacionais,propostasRetificacao,modelosDisponiveis,semestresDisponiveis,ciclosDisponiveis,modeloAplicado:{nomeModeloPortal:a.typeSnapshot?.name||'Não reconstruído',cargaHoraria:a.typeSnapshot?.durationMinutes!=null?a.typeSnapshot.durationMinutes/60:null,contaPresenca:a.typeSnapshot?.countsAttendance??null,contaFalta:a.typeSnapshot?.countsAbsence??null,permiteJustificativa:a.typeSnapshot?.allowsJustification??null},...relData,podePublicar:ports.commandAvailable('ACTIVITY_PUBLICATION_SET')&&!['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)&&!a.realizationRef&&!['CANCELLED','ARCHIVED'].includes(a.status),podeOcultar:canPublicationSet&&!['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)&&a.publicationStatus==='PUBLICADO',podeCancelar:canPublicationSet&&!['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)&&!a.realizationRef&&!['CANCELLED','ARCHIVED'].includes(a.status),podeReabrir:ports.commandAvailable('ACTIVITY_PUBLICATION_SET')&&!['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(a.recordMode)&&a.status==='CANCELLED'}:item;
  }else if(isCycleSegmentedRequest(params)&&['/atividades/listar','/atividades/bundle','/admin/atividades'].includes(route)){
   data=readCycleScopedData({route,params,scope,relatedProofs,projectionPair});
   if(route==='/atividades/listar'&&!projectionPair)data=data;
  }else{
   N(['/atividades/listar','/atividades/bundle','/atividades/detalhes-preload','/admin/atividades'].includes(route),'VALIDATION_ERROR');
   if(params&&Object.hasOwn(params,'pageSize'))f4Pagination_().enforceCanonicalPageSize(params.pageSize,15,[10,15,20,25,30],15);
   // IDs are supplied only by the trusted projection producer, never by a Portal query.
   if(projectionIds)N(projectionPair&&Array.isArray(projectionIds)&&projectionIds.length<=64&&projectionIds.every(M.id)&&new Set(projectionIds).size===projectionIds.length,'SCOPE_TOO_LARGE');
   const source=projectionIds?db.getMany([...projectionIds].sort().map(id=>'canonicalActivities/'+id)).filter(Boolean):all('canonicalActivities').map(r=>r.data);
   const visible=a=>a.publicationStatus==='PUBLICADO'&&['PUBLIC','MEMBERS'].includes(a.publishedVisibility);
   const adminIds=new Set();
   if(scope.admin){
    // The existing authorizer validates EVERY resource in a proof. Share that
    // work across bounded groups, retaining its normal fresh final recheck.
    // A group spanning different policies falls back to the original per-row
    // authorization; a denied row never inherits another row's access.
    const candidates=source.filter(a=>a.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT');
    const authorize=group=>{const proof=ports.readAuthority(group.map(a=>'canonicalActivities/'+a.id),false,'ACTIVITY_BOARD_READ');relatedProofs.push(proof);group.forEach(a=>adminIds.add(a.id));};
    for(let i=0;i<candidates.length;i+=32){const group=candidates.slice(i,i+32);try{authorize(group);}catch(e){if(!denied(e))throw e;for(const row of group)try{authorize([row]);}catch(inner){if(!denied(inner))throw inner;}}}
   }
   const rows=source.filter(a=>a.sourceSnapshotState!=='ABSENT_FROM_CURRENT_SNAPSHOT').filter(a=>projectionPair?adminIds.has(a.id)||visible(a):scope.admin?adminIds.has(a.id):visible(a));
   const collections=new Map();for(let i=0;i<rows.length;i+=100){const batch=rows.slice(i,i+100),values=db.getMany(batch.map(a=>'activityAttendanceCollections/'+a.id));batch.forEach((a,j)=>collections.set(a.id,values[j]));}
   // Historical provenance and shared DTO sources are fetched once per page group; no cache survives this read.
   const evidence=new Map();
   prefetchActivityDtoSources(rows,evidence);
   prefetchPriorJustifications(rows.filter(a=>!projectionPair||visible(a)),collections,scope.auth.personId,evidence);
   const literal=p=>{if(!evidence.has(p))evidence.set(p,db.get(p));return evidence.get(p);};
   const memberTargets=rows.filter(a=>!projectionPair||visible(a));
   const memberSessionRows=(!projectionPair&&scope.admin)?memberTargets.filter(a=>a.presentationSessionRef):[];
   const memberRelMap=memberSessionRows.length?f4ActivitiesPresentationCompat_(options).activityRelationsBatch(memberSessionRows,{listProjection:false}):new Map();
   const list=memberTargets.map(a=>({...dto(a,collections.get(a.id),projectionPair?false:scope.admin,literal,false,memberRelMap.get(a.id)||null),...priorJustification(a,collections.get(a.id),scope.auth.personId,literal)}));
   // The private projection needs both existing contracts. Preserve the admin
   // rows before the normal history enrichments; do not rerun the whole list.
   const adminRows=projectionPair&&scope.admin?rows.filter(a=>adminIds.has(a.id)):[];
   const adminSessionRows=adminRows.filter(a=>a.presentationSessionRef);
   const adminRelMap=adminSessionRows.length?f4ActivitiesPresentationCompat_(options).activityRelationsBatch(adminSessionRows,{listProjection:true}):new Map();
   const adminList=projectionPair&&scope.admin?adminRows.map(a=>dto(a,collections.get(a.id),true,literal,true,adminRelMap.get(a.id)||null)):null;
   // The existing history cards and preloaded detail consume these same fields.
   // Keep parent activity authorization, and batch only the literal historical relations.
   if(!admin&&!projectionPair&&scope.admin){const historic=rows.filter(f4ActivityHasHistoricalRelations_),ids=new Set(historic.map(a=>a.id));
    if(historic.length){for(let i=0;i<historic.length;i+=32)relatedProofs.push(ports.readAuthority(historic.slice(i,i+32).map(a=>'canonicalActivities/'+a.id),false,'ACTIVITY_BOARD_READ'));
     const cache=new Map(),batch=paths=>{const missing=[...new Set(paths)].filter(p=>!cache.has(p));for(let i=0;i<missing.length;i+=180){const part=missing.slice(i,i+180),v=db.getMany(part);part.forEach((p,j)=>cache.set(p,v[j]));}},get=p=>{if(!cache.has(p))cache.set(p,db.get(p));return cache.get(p)};
     batch(historic.flatMap(a=>(a.historicalPresentationRefs||[]).map(M.path)));
     // Directed review updates retain the same evidence producer and parent
     // authorization. Reuse the existing bounded artifact-by-activity query;
     // never scan the entire file catalog for one corrected historical card.
     const artifactRows=projectionIds?historic.flatMap(a=>all('presentationArtifacts',[{field:'activityRef',op:'EQUAL',value:{resolution:'RESOLVED',ref:M.ref('activity',a.id)}}])):all('presentationArtifacts');
     const files=artifactRows.map(r=>r.data).filter(f=>f.recordMode==='HISTORICAL_PARTIAL'&&f.activityRef?.resolution==='RESOLVED'&&ids.has(f.activityRef.ref.id));
     const presentations=historic.flatMap(a=>(a.historicalPresentationRefs||[]).map(r=>get(M.path(r))));
     batch([...presentations.map(p=>p?.provenanceHead).filter(Boolean).map(M.path),...presentations.filter(p=>p?.personRef?.resolution==='RESOLVED').map(p=>'memberIdentities/'+p.personRef.ref.id),...files.map(f=>f.provenanceHead).filter(Boolean).map(M.path)]);
     for(const a of historic)Object.assign(list.find(v=>v.idAtividade===a.id),portalRelations(f4ActivityHistoricalRelations_(a,get,files)));
     const entries=[...cache];for(let i=0;i<entries.length;i+=180){const part=entries.slice(i,i+180),fresh=db.getMany(part.map(([p])=>p));part.forEach(([,before],j)=>N(C.hash(F.encode(before||null))===C.hash(F.encode(fresh[j]||null)),'STALE_REVISION','HISTORICAL_READ_CHANGED'));}
    }
   }
   if(projectionPair&&options.listMaintenance){const now=clock();options.listMaintenance.rows=rows.map(a=>{const c=collections.get(a.id),times=[a.startsAt,c?.opensAt,c?.justificationOpensAt].filter(Boolean).map(M.ms);if(c?.closesAt)times.push(M.ms(c.closesAt)+1);return {id:a.id,nextAt:a.presentationSessionRef?0:Math.min(...times.filter(t=>t>now),Number.MAX_SAFE_INTEGER)};});}
   data=projectionPair?f4ActivityProjectionListPack_(list,adminList,clock()):admin?f4ActivityProjectionAdminList_(list):route==='/atividades/listar'?list:{calendario:list,detalhesPorId:Object.fromEntries(list.map(d=>[d.idAtividade,d])),ultimaAtualizacao:new Date(clock()).toISOString()};
  }
  if(projectionPair&&scope.admin)relatedProofs.push(ports.readAuthority([],true,'ACTIVITY_AGENDA_READ_SELF'));
  check([scope.auth,...relatedProofs]);N((db.get('activityAttendanceRegistry/current')?.epoch||0)===epoch,'STALE_REVISION','ACTIVITY_LIST_CHANGED');return {ok:true,data,...(route==='/atividades/acoes-proprias'?{sourceEpoch:epoch}:{})};
 }
 // The current Portal sends 18h00; the administrative editor also uses 18:00.
 function temporal(value){N(typeof value.dataAtividade==='string'&&/^\d\d[:h]\d\d$/.test(value.horarioInicio)&&/^\d\d[:h]\d\d$/.test(value.horarioFim),'VALIDATION_ERROR');M.civil(value.dataAtividade);const minutes=s=>{const [h,m]=s.split(/[:h]/).map(Number);N(h<24&&m<60,'VALIDATION_ERROR');return h*60+m},start=C.civilStart(value.dataAtividade)+minutes(value.horarioInicio)*60000,end=C.civilStart(value.dataAtividade)+minutes(value.horarioFim)*60000;N(end>start,'VALIDATION_ERROR');return {startsAt:start,endsAt:end};}
 function creation(body){
  C.exact(body,['idConfig','dryRun','atividade',...('confirmacaoToken'in body?['confirmacaoToken']:[])]);N(M.id(body.idConfig),'VALIDATION_ERROR');const type=db.get('activityTypes/'+body.idConfig);N(type?.status==='ACTIVE'&&type.portalModel,'CONFIG_CAPABILITY_DISABLED');
  const v=body.atividade;N(v&&Object.keys(v).every(k=>['cycleId','academicSemesterId','attendancePolicyId','tituloPublico','dataAtividade','horarioInicio','horarioFim','local','descricaoPublica','descricaoInterna','formato','responsavelInterno','responsavelEmail','publicoAlvo','observacoes','eixoTematicoPrincipal','eixoTematicoSecundario','idPessoaPrincipal','nomePessoaPrincipalPublico','rgaPessoaPrincipal','emailPessoaPrincipal','tipoPessoaPrincipal','papelPessoaPrincipal','instituicaoPessoaPrincipal'].includes(k)),'UNRESOLVED_DEPENDENCY','PRESENTATION_CREATION_ADAPTER_REQUIRED');
  const model=f4ActivityPortalModelDto_(type);if(model.tituloEixoPosterior)return f4ActivitiesMemberActivityCompat_(options,all,temporal).creation(body);const modelContent=f4ActivityContentFromPortal_(type.portalModel,v,p=>db.get(p),temporal(v).startsAt);
  N(typeof v.tituloPublico==='string'&&v.tituloPublico.trim()&&v.tituloPublico.length<=180&&typeof v.local==='string'&&v.local.trim(),'INCOMPLETE_REQUEST');
  const details=f4ActivityPortalDetails_(Object.fromEntries(Object.entries(v).filter(([k])=>['descricaoPublica','descricaoInterna','formato','responsavelInterno','responsavelEmail','publicoAlvo','observacoes'].includes(k))));N(details.formato,'INCOMPLETE_REQUEST');
  const context=f4ActivityCreationContext_(p=>db.get(p),type,v,clock()),{cycleRef,academicSemesterRef}=context;
  if(type.governance)N(f4OriginalModelUsage_(p=>db.get(p),type,cycleRef?.id),'AUTHORIZATION_DENIED','MODEL_USAGE_NOT_AUTHORIZED');
  let selectedPolicy,policyRevision;if(type.countsAttendance){const policies=all('activityPolicies',[{field:'cycleRef',op:'EQUAL',value:cycleRef}]).map(r=>r.data).filter(d=>d.approved===true&&d.active!==false&&d.cycleRef?.id===cycleRef.id);const explicit=v.attendancePolicyId&&policies.find(d=>d.id===v.attendancePolicyId);N(!v.attendancePolicyId||explicit,'CONFIG_CAPABILITY_DISABLED','CYCLE_ATTENDANCE_POLICY_REQUIRED');const original=explicit||policies.find(d=>d.id===type.attendancePolicyRef?.id);N(original||policies.length===1,'CONFIG_CAPABILITY_DISABLED','SELECT_CYCLE_ATTENDANCE_POLICY');const selected=f4ActivityModelCyclePolicy_(p=>db.get(p),type,cycleRef.id,{kind:'attendancePolicy',id:(original||policies[0]).id});selectedPolicy=selected.ref;policyRevision=selected.policy.revision;}return {type,attendancePolicyRef:selectedPolicy,cycleRef,academicSemesterRef,context,temporal:temporal(v),details,modelContent,token:M.hash({idConfig:type.id,revision:type.revision,atividade:v,modelContent,context,...(selectedPolicy?{attendancePolicyRef:selectedPolicy,policyRevision}:{})})};
 }
 function preview(body){return ports.withSourceSnapshot(()=>{const auth=board(),v=creation(body);recheck(auth);return {ok:true,data:{atividadePreview:{...body.atividade,...(v.context?{cycleId:v.context.cycleId,cycleLabel:v.context.cycleLabel,academicSemesterId:v.context.academicSemesterId,academicSemesterLabel:v.context.academicSemesterLabel}:{}),statusOperacional:'PLANEJADA',statusPublicacaoPortal:'RASCUNHO',visibilidadePortal:'DIRETORIA'},confirmacaoToken:v.token}};});}
 function prepare(input){return ports.withSourceSnapshot(()=>prepareFromSources(input));}
 function prepareFromSources(input){C.exact(input,['operationId','route','payload']);const auth=board(),p=input.payload;let command,displayedRevision;
  if(input.route==='/atividades/modelo/criar'){const value=creation(p);N(p.dryRun===false&&p.confirmacaoToken===value.token,'STALE_REVISION','MODEL_CONFIRMATION_CHANGED');if(value.memberSelection)return f4ActivitiesMemberActivityCompat_(options,all,temporal).prepare(input,value);command={commandType:'ACT.ACTIVITY_SAVE',payload:{...(value.attendancePolicyRef?{attendancePolicyRef:value.attendancePolicyRef}:{}),cycleRef:value.cycleRef,...(value.academicSemesterRef?{academicSemesterRef:value.academicSemesterRef}:{}),activityRef:M.ref('activity','act_'+input.operationId),typeRef:M.ref('activityType',p.idConfig),title:p.atividade.tituloPublico,location:p.atividade.local,...value.temporal,status:'SCHEDULED',details:value.details,modelContent:value.modelContent,decision:{reasonCode:'PORTAL_MODEL_CREATION',reason:'Criação confirmada pelo responsável no Portal'}}};}
  else if(input.route==='/admin/atividades/salvar'){C.exact(p,['idAtividade','revision','campos',...('motivo'in p?['motivo']:[]),...('confirmado'in p?['confirmado']:[]),...('retificacaoPresidencialDireta'in p?['retificacaoPresidencialDireta']:[])]);displayedRevision=p.revision;N(Number.isSafeInteger(displayedRevision)&&displayedRevision>0,'VALIDATION_ERROR');N(M.id(p.idAtividade),'VALIDATION_ERROR');const a=db.get('canonicalActivities/'+p.idAtividade);N(a,'NOT_FOUND');N(a.revision===displayedRevision,'STALE_REVISION','DISPLAYED_ACTIVITY_CHANGED');const current=dto(a,null,true),presDirect=p.retificacaoPresidencialDireta===true,preRealization=!a.realizationRef&&!['OCCURRED','NOT_OCCURRED'].includes(a.status),allowed=['tituloPublico','dataAtividade','horarioInicio','horarioFim','local','descricaoPublica','descricaoInterna','formato','responsavelInterno','responsavelEmail','publicoAlvo','observacoes','idConfigModelo','academicSemesterId','cargaHoraria','modelContent','guestParticipants',...(preRealization?['cycleId']:[]),...(presDirect?['contaPresenca','contaFalta','permiteJustificativa']:[])];N(p.campos&&Object.getPrototypeOf(p.campos)===Object.prototype&&Object.keys(p.campos).every(k=>allowed.includes(k)),'VALIDATION_ERROR','PROTECTED_MODEL_FIELDS');const v={...current,...p.campos},details=f4ActivityPortalDetails_(Object.fromEntries(Object.entries(v).filter(([k])=>['descricaoPublica','descricaoInterna','formato','responsavelInterno','responsavelEmail','publicoAlvo','observacoes'].includes(k)))),nextCycleId='cycleId'in p.campos&&p.campos.cycleId?p.campos.cycleId:a.cycleId,cycleChanged=nextCycleId&&nextCycleId!==a.cycleId,nextSemId='academicSemesterId'in p.campos?p.campos.academicSemesterId:(cycleChanged?null:a.academicSemesterId),nextTypeRef=p.campos.idConfigModelo?M.ref('activityType',p.campos.idConfigModelo):a.typeRef;let nextAttendancePolicyRef=null;if(cycleChanged){const nextType=db.get(M.path(nextTypeRef)),policies=all('activityPolicies',[{field:'cycleRef',op:'EQUAL',value:M.ref('cycle',nextCycleId)}]).map(r=>r.data).filter(d=>d.approved===true&&d.active!==false&&d.cycleRef?.id===nextCycleId);if(nextType?.countsAttendance){const preferred=nextType.attendancePolicyRef?.id&&policies.find(d=>d.id===nextType.attendancePolicyRef.id);const chosen=preferred||(policies.length===1?policies[0]:null);N(chosen,'CONFIG_CAPABILITY_DISABLED','CYCLE_ATTENDANCE_POLICY_REQUIRED');nextAttendancePolicyRef=M.ref('attendancePolicy',chosen.id);}}let durationMinutes;if('cargaHoraria'in p.campos&&p.campos.cargaHoraria!==''&&p.campos.cargaHoraria!==null&&p.campos.cargaHoraria!==undefined){durationMinutes=Math.round(Number(p.campos.cargaHoraria)*60);N(Number.isSafeInteger(durationMinutes)&&durationMinutes>0&&durationMinutes<=1440,'VALIDATION_ERROR');}command={commandType:'ACT.ACTIVITY_SAVE',payload:{activityRef:M.ref('activity',a.id),typeRef:nextTypeRef,...(cycleChanged?{cycleRef:M.ref('cycle',nextCycleId)}:'cycleId'in p.campos?{}:{}),...(nextAttendancePolicyRef?{attendancePolicyRef:nextAttendancePolicyRef}:{}),...(nextSemId?{academicSemesterRef:M.ref('academicSemester',nextSemId)}:{}),...(durationMinutes!==undefined?{durationMinutes}:{}),...('modelContent'in p.campos?{modelContent:p.campos.modelContent}:{}),...('guestParticipants'in p.campos?{guestParticipants:p.campos.guestParticipants}:{}),...(presDirect&&'contaPresenca'in p.campos?{countsAttendance:p.campos.contaPresenca===true}:{}),...(presDirect&&'contaFalta'in p.campos?{countsAbsence:p.campos.contaFalta===true}:{}),...(presDirect&&'permiteJustificativa'in p.campos?{allowsJustification:p.campos.permiteJustificativa===true}:{}),...(presDirect?{presidentialDirectRectification:true}:{}),...(typeof p.motivo==='string'&&p.motivo.trim()?{editReason:p.motivo.trim()}:{}),...(p.confirmado===true?{confirmed:true}:{}),title:v.tituloPublico,location:v.local,...(v.dataAtividade===current.dataAtividade&&v.horarioInicio===current.horarioInicio&&v.horarioFim===current.horarioFim?{startsAt:M.ms(a.startsAt),endsAt:M.ms(a.endsAt)}:temporal(v)),status:a.status,details,decision:{reasonCode:'PORTAL_ADMIN_EDIT',reason:typeof p.motivo==='string'&&p.motivo.trim()?p.motivo.trim():'Edição pelo responsável no Portal'}}};}
  else if(input.route==='/admin/atividades/realizacao'){C.exact(p,['idAtividade','revision','ocorreu','dataOcorrencia',...('motivo'in p?['motivo']:[]),...('finalizarChamada'in p?['finalizarChamada']:[]),...('collectionRevision'in p?['collectionRevision']:[])]);displayedRevision=p.revision;N(M.id(p.idAtividade)&&typeof p.ocorreu==='boolean'&&Number.isSafeInteger(p.revision),'VALIDATION_ERROR');M.civil(p.dataOcorrencia);N(M.gap(p.dataOcorrencia,M.day(clock()))>=0,'VALIDATION_ERROR','FUTURE_OCCURRENCE');const activityRef=M.ref('activity',p.idAtividade),a=db.get(M.path(activityRef));N(a?.revision===p.revision,'STALE_REVISION','DISPLAYED_ACTIVITY_CHANGED');const defaultOnDate=p.ocorreu===true&&p.dataOcorrencia===a.civilDate&&!a.realizationRef,rawReason=typeof p.motivo==='string'?p.motivo.trim():'';N(defaultOnDate&&rawReason.length<=2000||rawReason.length>0&&rawReason.length<=2000,'VALIDATION_ERROR','REASON_REQUIRED');const reason=rawReason||'Realização confirmada na data prevista pelo Portal.';if(p.finalizarChamada===true){N(p.ocorreu===true,'INVALID_STATE_TRANSITION','CANNOT_FINALIZE_ATTENDANCE_NOT_OCCURRED');N(Number.isSafeInteger(p.collectionRevision)&&p.collectionRevision>0,'VALIDATION_ERROR');}command={commandType:'ACT.ACTIVITY_REALIZE',payload:{activityRef,occurred:p.ocorreu,occurrenceTemporalObject:{precision:'DAY',civilDate:p.dataOcorrencia},basis:{reasonCode:a.realizationRef?'PORTAL_REALIZATION_REVISION':'PORTAL_REALIZATION_RECOGNITION',reason},predecessorRef:a.realizationRef||{kind:'NONE'},...(p.finalizarChamada===true?{finalizeAttendance:true,collectionRevision:p.collectionRevision,attendanceRecords:{}}:{} )}};}
  else if(input.route==='/admin/atividades/retificacao/propor'){C.exact(p,['idAtividade','revision','campos','motivo']);displayedRevision=p.revision;N(M.id(p.idAtividade)&&Number.isSafeInteger(displayedRevision)&&displayedRevision>0&&typeof p.motivo==='string'&&p.motivo.trim()&&p.motivo.length<=2000&&p.campos&&Object.getPrototypeOf(p.campos)===Object.prototype&&Object.keys(p.campos).length>0,'VALIDATION_ERROR');const a=db.get('canonicalActivities/'+p.idAtividade);N(a,'NOT_FOUND');N(a.revision===displayedRevision,'STALE_REVISION','DISPLAYED_ACTIVITY_CHANGED');command={commandType:'ACT.ACTIVITY_RECTIFICATION_PROPOSE',payload:{activityRef:M.ref('activity',a.id),proposalRef:M.ref('rectification','rect_'+input.operationId),baseActivityRevision:displayedRevision,proposedChanges:p.campos,reason:p.motivo.trim()}};}
  else if(input.route==='/admin/atividades/retificacao/decidir'){C.exact(p,['idProposta','decisao','motivo']);N(M.id(p.idProposta)&&['APPROVE','REJECT'].includes(p.decisao)&&typeof p.motivo==='string'&&p.motivo.trim()&&p.motivo.length<=2000,'VALIDATION_ERROR');command={commandType:'ACT.ACTIVITY_RECTIFICATION_DECIDE',payload:{proposalRef:M.ref('rectification',p.idProposta),decision:p.decisao,reason:p.motivo.trim()}};}
  else if(input.route==='/admin/atividades/retificacao/revogar'){C.exact(p,['idProposta','motivo']);N(M.id(p.idProposta)&&typeof p.motivo==='string'&&p.motivo.trim()&&p.motivo.length<=2000,'VALIDATION_ERROR');command={commandType:'ACT.ACTIVITY_RECTIFICATION_REVOKE',payload:{proposalRef:M.ref('rectification',p.idProposta),reason:p.motivo.trim()}};}
  else{const actions={'/admin/atividades/publicar':'PUBLISH','/admin/atividades/ocultar':'HIDE','/admin/atividades/cancelar':'CANCEL','/admin/atividades/reabrir':'REOPEN'};N(actions[input.route],'VALIDATION_ERROR');C.exact(p,['idAtividade','revision',...('visibility'in p?['visibility']:[])]);N(!('visibility'in p)||input.route==='/admin/atividades/publicar'&&['BOARD','MEMBERS','PUBLIC'].includes(p.visibility),'VALIDATION_ERROR');displayedRevision=p.revision;N(Number.isSafeInteger(displayedRevision)&&displayedRevision>0,'VALIDATION_ERROR');N(db.get('canonicalActivities/'+p.idAtividade)?.revision===displayedRevision,'STALE_REVISION','DISPLAYED_ACTIVITY_CHANGED');command={commandType:'ACT.ACTIVITY_PUBLICATION_SET',payload:{activityRef:M.ref('activity',p.idAtividade),action:actions[input.route],...('visibility'in p?{visibility:p.visibility}:{})}};}
  if(command.payload.activityRef){const target=db.get(M.path(command.payload.activityRef));N(!['HISTORICAL_PARTIAL','HISTORICAL_RECOGNIZED'].includes(target?.recordMode),'UNRESOLVED_DEPENDENCY','HISTORICAL_RECORD_REQUIRES_RECONCILIATION');}let request={operationId:input.operationId,...command};if(['ACT.ACTIVITY_SAVE','ACT.ACTIVITY_PUBLICATION_SET'].includes(command.commandType))request=f4ActivitiesPrepareActivityCalendar_(options,request,db.get(M.path(command.payload.activityRef)));const prepared=ports.prepare(request);if(displayedRevision!==undefined)N(prepared.target.expected.some(ref=>ref.kind==='activity'&&ref.id===p.idAtividade&&ref.revision===displayedRevision),'STALE_REVISION','DISPLAYED_ACTIVITY_CHANGED');return prepared;
 }
 // Trusted producer entry point, not an HTTP route or a command.
 function readProjectionList(ids=null){return ports.readWithAuthoritySnapshot(check=>readSnapshot('/atividades/bundle',{},check,true,ids)).data;}
 function readCycleCatalog(){return ports.readWithAuthoritySnapshot(check=>readSnapshot('/atividades/bundle',{catalogOnly:true},check,true)).data;}
 function readProjectionCyclePage(viewId){
  const isUnclassified=viewId==='activities_unclassified';
  const cycleId=isUnclassified?'SEM_CICLO_RECONSTRUIDO':viewId.replace(/^activities_cycle_/,'');
  N(isUnclassified||M.id(cycleId),'VALIDATION_ERROR');
  return ports.readWithAuthoritySnapshot(check=>readSnapshot('/atividades/bundle',{scope:'CYCLE',...(isUnclassified?{unclassified:true}:{cycleId})},check,true)).data;
 }
 return {read,readProjectionList,readCycleCatalog,readProjectionCyclePage,preview,prepare};
}

// Same filters and DTO shape for complete and directed publication.
function f4ActivityProjectionAdminList_(rows){const values=key=>[...new Set(rows.map(item=>item[key]).filter(Boolean))].sort();return {atividades:rows,opcoesFiltros:{statusOperacionais:values('statusOperacional'),statusPublicacao:values('statusPublicacaoPortal'),visibilidades:values('visibilidadePortal'),ciclos:values('rotuloSemestre'),modelos:values('idConfigModelo'),tipos:values('tipoAtividade'),subtipos:values('subtipoAtividade')}};}
// Keep absent calendar metadata, empty list boilerplate and non-admin operational
// badges out of duplicated list rows so the projection fits its 700 KB budget.
// Full metadata, dimensions and provenance remain on the canonical detail producer.
function f4ActivityProjectionCalendarRow_(row,isAdmin=false){const copy={...row};for(const key of ['academicSemesterId','cycleId','academicSemesterLabel','historicalSemesterLabel','historicalCycleId','rotuloSemestre'])if(copy[key]===null||copy[key]==='')delete copy[key];if(copy.semesterResolution==='UNDEFINED')delete copy.semesterResolution;delete copy.semesterProvenanceRef;
 for(const key of ['descricaoPublica','descricaoInterna','observacoes','responsavelInterno','responsavelEmail','publicoAlvo','local','formato','tipoAtividade','subtipoAtividade','chamadaDisponivelEm','chamadaEncerraEm','statusChamadaAtualizadoEm','ultimaAtualizacao','horarioInicio','horarioFim','horarioCompleto','dataHoraInicio','dataHoraFim','diaSemana','tituloConteudoPublico','nomeModeloPortal'])if(copy[key]==='')delete copy[key];
 for(const key of ['envolvidos','pendencias','apresentacoes','apresentacoesPublicas'])if(Array.isArray(copy[key])&&!copy[key].length)delete copy[key];
 if(!isAdmin){delete copy.dimensoesOperacionais;}
 else{
  delete copy.apresentacoesPublicas;
  if(copy.dimensoesOperacionais&&typeof copy.dimensoesOperacionais==='object'){
   const compact={};
   for(const dimKey of ['planejamento','publicacao','realizacao','frequencia','documentacao']){
    const dim=copy.dimensoesOperacionais[dimKey];
    if(dim&&typeof dim==='object')compact[dimKey]={codigo:dim.codigo,rotulo:dim.rotulo};
   }
   copy.dimensoesOperacionais=compact;
  }
 }
 // Nested list presentations share their parent activity's calendar. Retain
 // the existing label contract, but avoid copying the full evidence envelope
 // into both private/public arrays. Standalone detail and SELF stay complete.
 for(const key of ['apresentacoes','apresentacoesPublicas'])if(Array.isArray(copy[key]))copy[key]=copy[key].map(p=>{const value={...p};for(const field of ['academicSemesterId','cycleId','cycleLabel','academicSemesterLabel','historicalSemesterLabel','historicalCycleId','semesterResolution','semesterProvenanceRef'])delete value[field];return value;});
 return copy;}
function f4ActivityProjectionListPack_(rows,adminRows,now){f4ActivitiesModel_().need(rows.length<400,'SCOPE_TOO_LARGE','ACTIVITY_LIST_REQUIRES_PAGING');return {bundle:{ok:true,data:{calendario:rows.map(r=>f4ActivityProjectionCalendarRow_(r,false)),ultimaAtualizacao:new Date(now).toISOString()}},...(adminRows?{admin:{ok:true,data:f4ActivityProjectionAdminList_(adminRows.map(r=>f4ActivityProjectionCalendarRow_(r,true)))}}:{})};}
