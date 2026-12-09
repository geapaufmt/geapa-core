// Small adapters for existing commands. No normative policy is created here.
function f4ActivitiesGovernanceCompat_(options){
 const M=f4ActivitiesModel_(),N=M.need,C=f4Core_(),F=f4Firestore_(),db=F.connect(options.config),ports=options.ports,clock=options.clock||Date.now;
 const docPrefix=()=>'projects/'+options.config.projectId+'/databases/(default)/documents/'+(typeof f4DevBoundary_==='function'&&f4DevBoundary_().root?f4DevBoundary_().root+'/':'');
 const refDoc=(collection,id)=>typeof F.DocumentReference==='function'?new F.DocumentReference(docPrefix()+collection+'/'+id):{referenceValue:docPrefix()+collection+'/'+id};
 function all(collection){let cursor,rows=[];for(let page=0;page<30;page++){const part=db.query({collection,filters:[],order:[{field:'__name__',direction:'ASCENDING'}],limit:20,...(cursor?{cursor:[cursor]}:{})});rows.push(...part.map(r=>r.data));if(part.length<20)return rows;cursor=new F.DocumentReference(docPrefix()+part[part.length-1].path);}N(false,'SCOPE_TOO_LARGE');}
 function cyclePagination(params={}){
  const PG=typeof f4Pagination_==='function'?f4Pagination_():{
   enforceCanonicalPageSize:(req,canonical,allowed=[10,15,20,25],fallback=15)=>{N(req===undefined||req===null||req==='','VALIDATION_ERROR','PAGE_SIZE_MANIPULATION_DENIED');return Number.isSafeInteger(canonical)&&allowed.includes(canonical)?canonical:fallback;},
   normalizeSearchText:raw=>raw===undefined||raw===null?'':String(raw).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,''),
   normalizeTextQuery:raw=>raw===undefined||raw===null?'':String(raw).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,''),
   validateCursor:(c)=>{N(c&&typeof c==='object','VALIDATION_ERROR','INVALID_CURSOR');return c;},
   makeCursor:v=>v,
   envelope:({items=[],page=1,pageSize=15,hasMore=false,hasPrev=false,nextCursor=null,totalItems=null,scopeKey='',fenceRevision=0,mode='CURSOR'})=>({schemaVersion:'portal-pagination-v1',mode,page,pageSize,returned:items.length,hasMore:!!hasMore,hasPrev:!!hasPrev,nextCursor:hasMore?nextCursor:null,prevCursor:null,totalItems,totalPages:null,scopeKey,fenceRevision})
  };
  const safeParams=params&&typeof params==='object'&&!Array.isArray(params)?params:{};
  const allowed=['cursor','status','search','order','pageSize'].filter(k=>Object.hasOwn(safeParams,k));
  if(typeof C.exact==='function')C.exact(safeParams,allowed);
  const pagePref=typeof f4InstitutionalParameters_==='function'&&typeof db.get==='function'?f4InstitutionalParameters_().cyclePageSize(p=>db.get(p)):{value:15,allowedValues:[10,15,20,25],integration:'DEFAULT_FALLBACK'};
  const pageSize=PG.enforceCanonicalPageSize(safeParams.pageSize,pagePref.value,pagePref.allowedValues,15);
  const status=safeParams.status===undefined||safeParams.status===null?'':String(safeParams.status).trim();
  N(!status||['DRAFT','OPEN','CLOSED'].includes(status),'VALIDATION_ERROR','INVALID_CYCLE_STATUS_FILTER');
  const order=safeParams.order===undefined||safeParams.order===null||safeParams.order===''?'canonical':String(safeParams.order).trim();
  N(['canonical','start-desc','start-asc'].includes(order),'VALIDATION_ERROR','INVALID_CYCLE_ORDER');
  const searchRaw=safeParams.search===undefined||safeParams.search===null?'':safeParams.search;
  const searchNorm=PG.normalizeTextQuery(searchRaw);
  const scopeKey='cycles_governance';
  const fenceRevision=(typeof db.get==='function'?db.get('portalReaderResourceFences/cycles_catalog')?.revision:0)||0;
  const filtersHash=typeof C.hash==='function'&&typeof F.encode==='function'?C.hash(F.encode({status,searchNorm,order})):'';
  const cursor=safeParams.cursor?PG.validateCursor(safeParams.cursor,{scopeKey,fenceRevision,pageSize,filtersHash}):null;
  if(cursor){
   N(typeof cursor.afterId==='string'&&cursor.afterId.length>0,'VALIDATION_ERROR','INVALID_CURSOR_ID');
   if(order==='canonical')N(!Object.hasOwn(cursor,'afterValue'),'VALIDATION_ERROR','INVALID_CURSOR_VALUE');
   else N(typeof cursor.afterValue==='string'&&cursor.afterValue.length>0,'VALIDATION_ERROR','INVALID_CURSOR_VALUE');
  }
  const currentPage=cursor?.page||1;
  const fsFilters=order==='canonical'&&status?[{field:'status',op:'EQUAL',value:status}]:[];
  const fsOrder=order==='start-desc'
   ?[{field:'civilStart',direction:'DESCENDING'},{field:'__name__',direction:'DESCENDING'}]
   :order==='start-asc'
   ?[{field:'civilStart',direction:'ASCENDING'},{field:'__name__',direction:'ASCENDING'}]
   :[{field:'__name__',direction:'ASCENDING'}];
  const hasPostFilter=Boolean(searchNorm||(order!=='canonical'&&status));
  const maxFilteredScan=160;
  const baseChunkLimit=hasPostFilter?Math.min(40,Math.max(pageSize*2,20)):Math.min(40,pageSize+1);
  let scanCursor=cursor?.afterId?(order==='canonical'?[refDoc('presentationCycles',cursor.afterId)]:[cursor.afterValue,refDoc('presentationCycles',cursor.afterId)]):null;
  const collected=[];
  let scanExhausted=false,lastRawScanned=null,scannedCount=0;
  for(let scan=0;scan<20;scan++){
   const remaining=hasPostFilter?maxFilteredScan-scannedCount:baseChunkLimit;
   if(remaining<=0)break;
   const chunkLimit=hasPostFilter?Math.min(baseChunkLimit,remaining):baseChunkLimit;
   const rawBatch=db.query({collection:'presentationCycles',filters:fsFilters,order:fsOrder,limit:chunkLimit,...(scanCursor?{cursor:scanCursor}:{})}).map(r=>r.data);
   if(!rawBatch.length){scanExhausted=true;break;}
   scannedCount+=rawBatch.length;
   const lastRaw=rawBatch[rawBatch.length-1];
   lastRawScanned=lastRaw;
   scanCursor=order==='canonical'?[refDoc('presentationCycles',lastRaw.id)]:[lastRaw.civilStart,refDoc('presentationCycles',lastRaw.id)];
   for(const c of rawBatch){
    if(order!=='canonical'&&status&&c.status!==status)continue;
    if(searchNorm){
     const hay=PG.normalizeSearchText([c.id,c.cycleLabel,c.civilStart,c.civilEnd,c.status].filter(Boolean).join(' '));
     if(!hay.includes(searchNorm))continue;
    }
    collected.push(c);
    if(collected.length>=pageSize+1)break;
   }
   if(collected.length>=pageSize+1)break;
   if(rawBatch.length<chunkLimit){scanExhausted=true;break;}
  }
  const pageCycles=collected.slice(0,pageSize);
  const cursorAnchor=collected.length>pageSize?(pageCycles.length?pageCycles[pageCycles.length-1]:null):(!scanExhausted?lastRawScanned:null);
  const canBuildCursor=Boolean(cursorAnchor&&(order==='canonical'||(typeof cursorAnchor.civilStart==='string'&&cursorAnchor.civilStart.length>0)));
  const nextCursor=canBuildCursor?PG.makeCursor({afterId:cursorAnchor.id,...(order!=='canonical'?{afterValue:cursorAnchor.civilStart}:{}),page:currentPage+1,pageSize,scopeKey,fenceRevision,filtersHash,direction:'NEXT'}):null;
  const hasMore=Boolean(nextCursor);
  const pagination=PG.envelope({items:pageCycles,page:currentPage,pageSize,hasMore,hasPrev:currentPage>1,nextCursor,totalItems:null,scopeKey,fenceRevision,mode:'CURSOR'});
  return {pageCycles,pagination,paginationConfig:{parameterId:'CICLOS_ITENS_POR_PAGINA',pageSize,allowedPageSizes:pagePref.allowedValues,source:pagePref.integration},appliedFilters:{status,search:String(searchRaw||''),order}};
 }
 function read(route,params={}){
  const auth=ports.readAuthority(['activityAttendanceRegistry/current'],false);let data;
  if(route==='/admin/ciclos-semestres'){
   const canEditCycle=ports.commandAvailable('CYCLE_GOVERNANCE_EDIT','PRESENTATIONS_PLAN');
   const references=all('presentationPolicyReferences');
   function recognitions(c){if(c.status!=='OPEN'||c.recordMode!=='NEW_V2'||c.frequencyPlanning||!ports.commandAvailable('CYCLE_FREQUENCY_PLAN_RECOGNIZE','PRESC_'+c.id))return [];return references.filter(r=>r.usage==='FREQUENCY_PLANNING_RECOGNITION'&&r.active===true&&r.approved===true&&r.cycleRef?.id===c.id&&r.expectedCycleRevision===c.revision&&M.ms(r.issuedAt)<=clock()&&clock()<M.ms(r.expiresAt)&&M.hash(r.plan)===r.planHash).map(r=>({id:r.id,revision:r.revision,plan:r.plan,approvalEvidence:r.approvalEvidence}));}
   const paged=cyclePagination(params);
   const rawSemesters=all('academicSemesters');
   const cycleLabelById=new Map(paged.pageCycles.map(c=>[c.id,c.cycleLabel||c.id]));
   if(typeof db.getMany==='function'){
    const missingCycleIds=[...new Set(rawSemesters.map(s=>s.cycleId).filter(id=>id&&!cycleLabelById.has(id)))];
    for(let i=0;i<missingCycleIds.length;i+=180){
     const part=missingCycleIds.slice(i,i+180),vals=db.getMany(part.map(id=>'presentationCycles/'+id));
     part.forEach((id,idx)=>{if(vals[idx]?.cycleLabel)cycleLabelById.set(id,vals[idx].cycleLabel);});
    }
   }
   data={
    cycles:paged.pageCycles.map(c=>({id:c.id,revision:c.revision,label:c.cycleLabel,civilStart:c.civilStart,civilEnd:c.civilEnd,status:c.status,recordMode:c.recordMode||'NEW_V2',canEdit:c.status!=='CLOSED'&&c.recordMode!=='HISTORICAL_PARTIAL'&&canEditCycle,academicSemesterIds:(c.academicSemesterRefs||[]).map(r=>r.id),configRevision:c.currentConfigRef?.id||null,canManageParameters:ports.commandAvailable('CONFIG_DRAFT_SAVE','PRESC_'+c.id),recognitions:recognitions(c),frequencyPlanning:c.frequencyPlanning||null,frequencyPlanningRequired:c.frequencyPlanningRequired===true,canPlanFrequency:c.status==='DRAFT'&&c.recordMode!=='HISTORICAL_PARTIAL'&&ports.commandAvailable('CYCLE_FREQUENCY_PLAN_SAVE','PRESC_'+c.id),canApproveFrequency:c.status==='DRAFT'&&c.recordMode!=='HISTORICAL_PARTIAL'&&ports.commandAvailable('CYCLE_FREQUENCY_PLAN_APPROVE','PRESC_'+c.id)})),
    semesters:rawSemesters.map(s=>({id:s.id,revision:s.revision,label:s.label,civilStart:s.civilStart,civilEnd:s.civilEnd,status:s.status,cycleId:s.cycleId||null,cycleLabel:s.cycleId?(cycleLabelById.get(s.cycleId)||null):null})),
    frequencyPolicies:references.filter(p=>p.usage==='FREQUENCY_PLANNING'&&p.approved&&p.active).map(p=>({id:p.id,label:p.label||p.id,revision:p.revision,rules:p.frequencyPlanning})),
    policies:references.filter(p=>p.usage==='CYCLE'&&p.approved&&p.active).map(p=>({id:p.id,label:p.label||p.id})),
    canSaveSemester:ports.commandAvailable('ACTIVITY_SEMESTER_SAVE'),
    canCreateCycle:ports.commandAvailable('CYCLE_CREATE','PRESENTATIONS_PLAN'),
    pagination:paged.pagination,
    paginationConfig:paged.paginationConfig,
    appliedFilters:paged.appliedFilters
   };
  }else{
   N(route==='/admin/justificativas/janelas','VALIDATION_ERROR');const activities=all('canonicalActivities').filter(a=>a.recordMode!=='HISTORICAL_PARTIAL'&&a.typeSnapshot?.allowsJustification&&a.typeSnapshot.countsAbsence===true&&!['CANCELLED','NOT_OCCURRED','ARCHIVED'].includes(a.status));
   const collections=db.getMany(activities.map(a=>'activityAttendanceCollections/'+a.id));
   data={activities:activities.filter((a,i)=>collections[i]?.lastFinalizedAt).map(a=>({id:a.id,label:a.title,civilDate:a.civilDate})),windows:all('activityExceptionalJustificationWindows').map(w=>({id:w.id,revision:w.revision,status:w.status==='OPEN'&&M.ms(w.newDeadline)<=clock()?'EXPIRED':w.status,deadline:M.ms(w.newDeadline),activityIds:w.activityRefs.map(r=>r.id),reasonCode:w.reasonCode,reason:w.reason,...f4ExceptionalWindowAttribution_(p=>db.get(p),w)})),canOpen:ports.commandAvailable('ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN'),canClose:ports.commandAvailable('ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE')};
  }
  ports.recheckAuthority(auth);return {ok:true,data};
 }
 function prepare(input){
  C.exact(input,['operationId','route','payload']);const p=input.payload;let commandType,payload,expected;
  if(input.route==='/admin/atividades/substituicao'){
   C.exact(p,['activityId','activityRevision','replacementId','replacementRevision','reason']);N([p.activityId,p.replacementId].every(M.id)&&typeof p.reason==='string'&&p.reason.trim().length>=10&&p.reason.length<=2000,'VALIDATION_ERROR');
   N(db.get('canonicalActivities/'+p.activityId)?.revision===p.activityRevision&&db.get('canonicalActivities/'+p.replacementId)?.revision===p.replacementRevision,'STALE_REVISION');
   commandType='ACTIVITY_REPLACE';expected={ref:M.ref('activity',p.activityId),revision:p.activityRevision};payload={activityRef:expected.ref,replacementRef:M.ref('activity',p.replacementId),decision:{reasonCode:'DOCUMENTED_ACTIVITY_REPLACEMENT',reason:p.reason}};
  }else if(['/atividades/chamada/extraordinaria/autorizar','/atividades/chamada/extraordinaria/revogar'].includes(input.route)){
   const revoke=input.route.endsWith('/revogar');C.exact(p,['activityId','collectionRevision',...(revoke?['confirmed']:['reason'])]);
   commandType=revoke?'ATTENDANCE_EXTRAORDINARY_REVOKE':'ATTENDANCE_EXTRAORDINARY_AUTHORIZE';expected={ref:M.ref('attendanceCollection',p.activityId),revision:p.collectionRevision};payload={activityRef:M.ref('activity',p.activityId),collectionRevision:p.collectionRevision,...(revoke?{confirmed:p.confirmed}:{reason:p.reason})};
  }else if(input.route==='/admin/ciclos-semestres/semestre'){
   C.exact(p,['id','revision','label','civilStart','civilEnd','status','reason']);const semesterRef=M.ref('academicSemester',p.id||'sem_'+input.operationId);expected={ref:semesterRef,revision:p.revision};
   commandType='ACTIVITY_SEMESTER_SAVE';payload={semesterRef,label:p.label,civilStart:p.civilStart,civilEnd:p.civilEnd,status:p.status,reason:p.reason};
  }else if(input.route==='/admin/ciclos-semestres/ciclo'){
   C.exact(p,['id','revision','label','civilStart','civilEnd','semesterIds','policyId','reason']);N(Array.isArray(p.semesterIds),'VALIDATION_ERROR');
   if(p.id){commandType='CYCLE_GOVERNANCE_EDIT';expected={ref:M.ref('cycle',p.id),revision:p.revision};payload={cycleRef:expected.ref,label:p.label,civilStart:p.civilStart,civilEnd:p.civilEnd,academicSemesterRefs:p.semesterIds.map(id=>M.ref('academicSemester',id)),confirmAssociations:true,reason:p.reason};}
   else{N(p.revision===0,'VALIDATION_ERROR');const policy=db.get('presentationPolicyReferences/'+p.policyId);N(policy?.usage==='CYCLE'&&policy.approved&&policy.active,'CONFIG_CAPABILITY_DISABLED');N(typeof p.label==='string'&&p.label.trim()&&p.label.length<=120&&typeof p.reason==='string'&&p.reason.trim()&&p.reason.length<=2000,'INCOMPLETE_REQUEST');commandType='CYCLE_CREATE';payload={policyRef:M.ref('policy',p.policyId),cycleLabel:p.label,civilStart:p.civilStart,civilEnd:p.civilEnd,timezone:'America/Cuiaba',frequencyPlanningRequired:true,academicSemesterRefs:p.semesterIds.map(id=>M.ref('academicSemester',id)),confirmAssociations:true,decisionBasis:{reasonCode:'OPERATIONAL_CYCLE_DATES',reason:p.reason}};}
  }else if(input.route==='/admin/justificativas/janelas/abrir'){
   C.exact(p,['activityIds','deadline','reasonCode','reason',...('personIds'in p?['personIds']:[])]);N(Array.isArray(p.activityIds)&&(!('personIds'in p)||Array.isArray(p.personIds)&&p.personIds.length<=30&&p.personIds.every(M.id)),'VALIDATION_ERROR');commandType='ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN';payload={activityRefs:p.activityIds.map(id=>M.ref('activity',id)),personRefs:(p.personIds||[]).map(id=>M.ref('person',id)),newDeadline:p.deadline,reasonCode:p.reasonCode,reason:p.reason};
  }else{
   N(input.route==='/admin/justificativas/janelas/encerrar','VALIDATION_ERROR');C.exact(p,['id','revision','action','reason']);commandType='ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE';expected={ref:M.ref('exceptionalWindow',p.id),revision:p.revision};payload={windowRef:expected.ref,action:p.action,reason:p.reason};
  }
  if(expected){N(Number.isSafeInteger(expected.revision)&&expected.revision>=0,'VALIDATION_ERROR');N((db.get(M.path(expected.ref))?.revision||0)===expected.revision,'STALE_REVISION');}
  const prepared=ports.prepare({operationId:input.operationId,commandType:'ACT.'+commandType,payload});
  if(expected)N(prepared.target.expected.some(e=>M.path({kind:e.kind,id:e.id,...(e.parent?{parent:e.parent}:{})})===M.path(expected.ref)&&(expected.revision?e.revision===expected.revision:e.exists===false)),'STALE_REVISION');
  if(commandType==='ACTIVITY_REPLACE')N(prepared.target.expected.some(e=>e.kind==='activity'&&e.id===p.replacementId&&e.revision===p.replacementRevision),'STALE_REVISION');
  return prepared;
 }
 return {read,prepare};
}