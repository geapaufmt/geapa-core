// Administrative directory. This is not the public members directory or a grant
// of MEMBERS_CASE_READ. All classification and field selection stay in Core.
function f4PeopleDirectory_({config,identity,clock=Date.now}) {
 const C=f4Core_(),K=f4MemberAuthzContracts_(),N=K.need,A=f4MemberAuthz_(),F=f4Firestore_(),db=F.connect(config);
 const routes=['/admin/pessoas','/admin/pessoas/detalhe'],cap='PEOPLE_DIRECTORY_READ';
 const fields=['idPessoa','displayLabel','state','categories','functions','relations'];
 const generalPath=p=>/^member(Identities|Links|Events|Functions)\/[A-Za-z0-9_-]{1,48}$/.test(p);
 const norm=s=>String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().trim();
 function access(get,now){
  C.exact(identity,['uid','expiresAt']);N(C.id(identity.uid)&&now<identity.expiresAt,'ACCESS_REVOKED');
  // A separately issued UID grant is synthetic-only; DEV_ADMIN is not a role.
  const dev=f4DevAdministrativeAccess_().source(get,identity,now,cap);
  if(dev){N(dev.source.syntheticPersonIds.length>0&&['idPessoa','displayLabel'].every(f=>dev.mask.includes(f)),'ACCESS_REVOKED');return {actor:dev.actor,sources:[dev.source],ids:dev.source.syntheticPersonIds,masks:()=>dev.mask,canReadDynamic:false,dynamicMask:[],expiresAt:dev.validUntil};}
  const actor=A.identify(get,identity.uid,now),settings=f4MemberPortalPrepare_({config,identity,clock}).configuration(get);
  const sources=settings.policyIds.map(id=>get('memberAuthzPolicies/'+id)).filter(p=>p?.capabilities?.includes(cap)).filter(p=>{
   K.policy(p);return p.active&&p.proofKind==='ROLE'&&C.ms(p.issuedAt)<=now&&now<C.ms(p.expiresAt)&&actor.derived.currentFunctions.some(f=>f.roleKey===p.actorSelector.roleKey&&f.group===p.actorSelector.group&&f.scopeKey===p.actorSelector.actorScope);
  });
  N(sources.length>0,'ACCESS_REVOKED');
  const ids=[...new Set(sources.flatMap(p=>p.targets.allowedPersons))].sort();
  const dynamicSources=sources.filter(p=>!p.targets.ownPerson&&p.targets.commandScopes?.includes('PEOPLE_DIRECTORY_CURRENT_MEMBERS'));
  const dynamicMask=[...new Set(dynamicSources.flatMap(p=>p.fieldMasks[cap]))];
  const canReadDynamic=dynamicSources.length>0&&['idPessoa','displayLabel'].every(f=>dynamicMask.includes(f));
  N(ids.length<=250&&(canReadDynamic||ids.length>0),'SCOPE_TOO_LARGE');
  const masks=(id,dynamicEligible=false)=>[...new Set(sources.filter(p=>!p.targets.ownPerson&&(p.targets.allowedPersons.includes(id)&&p.targets.allowedResources.includes('memberIdentities/'+id)||dynamicEligible===true&&p.targets.commandScopes?.includes('PEOPLE_DIRECTORY_CURRENT_MEMBERS'))).flatMap(p=>p.fieldMasks[cap]))];
  const visible=ids.filter(id=>['idPessoa','displayLabel'].every(f=>masks(id,false).includes(f)));
  N(visible.length>0||canReadDynamic,'ACCESS_REVOKED');
  return {actor,sources,ids:visible,masks,canReadDynamic,dynamicMask,expiresAt:Math.min(identity.expiresAt,C.ms(actor.state.validUntil),C.ms(actor.derived.state.validUntil),...sources.map(p=>C.ms(p.expiresAt)))};
 }
 function discoverCurrentMemberIds(){
  const root=typeof f4DevBoundary_==='function'?f4DevBoundary_().root:'';
  const docPrefix='projects/'+config.projectId+'/databases/(default)/documents/'+(root?root+'/':'');
  const found=new Set();
  for(const state of ['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE']){
   let cursor=null;
   for(let page=0;page<13;page++){
    const rows=db.query({collection:'memberCurrentStates',filters:[{field:'state',op:'EQUAL',value:state}],order:[{field:'__name__',direction:'ASCENDING'}],limit:20,...(cursor?{cursor:[cursor]}:{})});
    for(const r of rows){const pid=r.path.split('/')[1];if(C.id(pid))found.add(pid);}
    N(found.size<=250,'SCOPE_TOO_LARGE');
    if(rows.length<20)break;
    N(page<12,'SCOPE_TOO_LARGE');
    cursor=new F.DocumentReference(docPrefix+rows.at(-1).path);
   }
  }
  return [...found].sort();
 }
 function relation(get,id){
  const v=get('memberInstitutionalRelations/'+id);if(!v)return [];
  C.exact(v,['schemaVersion','idPessoa','revision','approvalRef','records']);N(v.schemaVersion==='people-relations-v1'&&v.idPessoa===id&&C.rev(v.revision)&&C.id(v.approvalRef)&&Array.isArray(v.records)&&v.records.length<=20,'RECONCILIATION_REQUIRED');
  const types=['ACADEMIC_COLLABORATOR','PROFESSOR','ADVISOR','COORDINATOR','EXTERNAL_PARTICIPANT','SPEAKER'];
  return v.records.map(r=>{C.exact(r,['id','type','label','sourceRef','startDate','endDate']);N(C.id(r.id)&&types.includes(r.type)&&typeof r.label==='string'&&r.label.length<=120&&C.id(r.sourceRef),'RECONCILIATION_REQUIRED');for(const d of [r.startDate,r.endDate])if(d!==null)C.civilStart(d);N(!r.startDate||!r.endDate||r.startDate<=r.endDate,'RECONCILIATION_REQUIRED');return {id:r.id,type:r.type,label:r.label,startDate:r.startDate,endDate:r.endDate};});
 }
 const validHead=(h,id)=>!!(h&&h.id===id&&h.kind==='PERSON'&&C.rev(h.revision)&&h.revision>0&&Array.isArray(h.paths));
 function general(get,id,a,now,requireActiveMember=false){
  // Reuse the canonical aggregate/head/dependency/model contracts, without
  // loading CPF, contact, birth data or identifiers for a directory query.
  const M=f4MemberModel_(true,a.actor.control),R=f4MemberRepository_(a.actor.control).planningHelpers();
  const rawHead=get('memberAggregateHeads/'+id);
  if(requireActiveMember&&!validHead(rawHead,id))return null;
  const h=R.head(rawHead,id,'PERSON'),docs={};
  for(const path of h.paths.filter(generalPath)){const v=get(path);if(!v&&requireActiveMember)return null;N(v&&v.idPessoa===id,'RECONCILIATION_REQUIRED');docs[path]=v;}
  R.dependencies(docs,get);const target={h,d:docs,M},person=docs['memberIdentities/'+id];
  if(requireActiveMember&&!person)return null;
  N(person,'RECONCILIATION_REQUIRED');
  if(person.technicalAccount)return null;
  const d=target.M.derive(target.d,id,target.h.revision,now);
  const activeMember=person.active===true&&!d.state.blocked&&['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE'].includes(d.state.state);
  if(requireActiveMember&&!activeMember)return null;
  const mask=a.masks(id,activeMember);
  if(!['idPessoa','displayLabel'].every(f=>mask.includes(f)))return null;
  const relations=(mask.includes('relations')||mask.includes('categories'))?relation(get,id):[],categories=[];
  if(mask.includes('categories')){
   if(['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE','MEMBRO_EM_ESPERA','SUSPENSO'].includes(d.state.state))categories.push('MEMBER');
   if(d.state.state==='EGRESSO')categories.push('EGRESS');
   if(relations.some(r=>['ACADEMIC_COLLABORATOR','PROFESSOR','ADVISOR','COORDINATOR'].includes(r.type)))categories.push('ACADEMIC');
   if(relations.some(r=>r.type==='EXTERNAL_PARTICIPANT'))categories.push('EXTERNAL');
   if(!categories.length)categories.push('UNCLASSIFIED');
  }
  const ident=target.d['memberIdentities/'+id]||person;
  const rawPortal=get('memberPortalProfiles/'+id);
  const portalProf=rawPortal&&rawPortal.sourceRevision===h.revision?rawPortal:null;
  const social=typeof rawPortal?.socialName==='string'?rawPortal.socialName.trim():'';
  const nick=typeof portalProf?.nickname==='string'?portalProf.nickname.trim():'';
  const includeExtendedNames=mask.includes('everydayName')||mask.some(f=>['state','functions','relations','history'].includes(f));
  const presentProfile=portalProf||(social?{socialName:social}:null);
  const nom=includeExtendedNames?f4MemberNames_().present(ident,presentProfile):null;
  const dto={idPessoa:id,displayLabel:social||person.displayName,...(nom?{everydayName:nom.everydayName}:{}),...(social?{socialName:social}:{}),...(nick?{nickname:nick}:{}),...(!social&&includeExtendedNames&&Object.hasOwn(person,'givenNames')?{givenNames:person.givenNames,familyNames:person.familyNames}:{}),...(person.institutionalCode?{institutionalCode:person.institutionalCode}:{})};
  if(mask.includes('state'))dto.state=d.state.state;
  if(mask.includes('categories'))dto.categories=categories;
  if(mask.includes('functions'))dto.functions=d.currentFunctions.map(f=>({roleKey:f.roleKey,group:f.group,startDate:f.startDate,endDate:f.endDateReal||f.endDatePlanned}));
  if(mask.includes('relations'))dto.relations=relations;
  return {dto,target,derived:d,mask};
 }
 function prefetch(tx,ids,staticSet){
  // Bounded server-side lookup of the approved cohort, never a private browser
  // dump or an unbounded collection scan. 250-person cap is explicit.
  const get=p=>tx.get(p).data(),batch=paths=>{for(let i=0;i<paths.length;i+=150)tx.getAll(paths.slice(i,i+150));};
  batch(ids.map(id=>'memberAggregateHeads/'+id));
  const paths=[...new Set(ids.flatMap(id=>{const h=get('memberAggregateHeads/'+id);if(!staticSet.has(id)&&!validHead(h,id))return [];N(h&&h.id===id&&h.kind==='PERSON'&&Array.isArray(h.paths),'RECONCILIATION_REQUIRED');return h.paths.filter(generalPath);} ))];
  N(paths.length<=2500,'SCOPE_TOO_LARGE');batch(paths);batch(ids.flatMap(id=>['memberInstitutionalRelations/'+id,'memberPortalProfiles/'+id]));
 }
 function read(input){
  C.exact(input,['route','params']);N(routes.includes(input.route),'COMMAND_TYPE_INVALID');const p=input.params;
  if(input.route===routes[1])C.exact(p,['personId']);else C.exact(p,['query','category','state','role','order','page','pageSize',...(Object.hasOwn(p,'snapshot')?['snapshot']:[])]);
  if(input.route===routes[0]){
   N(typeof p.query==='string'&&p.query.length<=80&&['','MEMBER','EGRESS','ACADEMIC','EXTERNAL','UNCLASSIFIED'].includes(p.category)&&typeof p.state==='string'&&p.state.length<=40&&typeof p.role==='string'&&p.role.length<=48&&['name-asc','name-desc'].includes(p.order)&&Number.isInteger(p.page)&&p.page>=1&&p.page<=250&&[10,25,50].includes(p.pageSize),'COMMAND_PAYLOAD_INVALID');
   N(p.snapshot===undefined||typeof p.snapshot==='string'&&/^[a-f0-9]{64}$/.test(p.snapshot),'COMMAND_PAYLOAD_INVALID');
  }else N(C.id(p.personId),'COMMAND_PAYLOAD_INVALID');
  return db.transaction(tx=>{
   const now=clock(),get=q=>tx.get(q).data(),a=access(get,now),fence=get('portalReaderResourceFences/members_operations')?.revision||0;
   if(input.route===routes[1]){
    const isStatic=a.ids.includes(p.personId);
    N(isStatic||a.canReadDynamic,'ACCESS_REVOKED');const x=general(get,p.personId,a,now,!isStatic);N(x,isStatic?'RESOURCE_NOT_FOUND':'ACCESS_REVOKED');
    // History is institutional data too; it needs its own explicit field mask.
    const mask=x.mask,detail={...x.dto};
    const responsibleByFnId={};
    if(mask.includes('functions')&&x.derived.currentFunctions.some(f=>f.group==='ASSESSORIA')){
     const drafts=get('institutionalGovernanceDrafts/current');
     for(const r of drafts?.records||[]){
      if(r?.kind!=='BOARD_PROCEDURE'||r.procedure?.type!=='ADVISOR_APPOINTMENT'||r.procedure?.enactment?.state!=='ENACTED')continue;
      const fnId=r.procedure.enactment.functionId,rfId=r.procedure.enactment.responsibleFunctionId;
      if(!fnId||!rfId||!x.derived.currentFunctions.some(f=>f.idVigencia===fnId))continue;
      const rf=get('memberFunctions/'+rfId),dirId=rf?get('memberIdentities/'+rf.idPessoa):null,dirPortal=rf?get('memberPortalProfiles/'+rf.idPessoa):null;
      const dirSocial=typeof dirPortal?.socialName==='string'?dirPortal.socialName.trim():'';
      if(dirSocial||dirId?.displayName)responsibleByFnId[fnId]=dirSocial||dirId.displayName;
     }
    }
    if(detail.functions){
     detail.functions=x.derived.currentFunctions.map(f=>({roleKey:f.roleKey,group:f.group,startDate:f.startDate,endDate:f.endDateReal||f.endDatePlanned,...(responsibleByFnId[f.idVigencia]?{responsibleDirectorName:responsibleByFnId[f.idVigencia]}:{})}));
    }
    if(mask.includes('history')){
     const eventRows=x.target.M.rows(x.target.d,'memberEvents'),linkRows=x.target.M.rows(x.target.d,'memberLinks');
     const suppressed=new Set(eventRows.filter(e=>e.supersedes).map(e=>e.supersedes));
     const activeEvents=eventRows.filter(e=>!suppressed.has(e.id)&&e.effect!==null);
     const ingressDates=activeEvents.filter(e=>e.effect==='INGRESSO'||(e.type==='INGRESSO'&&!e.effect)).map(e=>e.effectiveDate).filter(Boolean).sort();
     const linkStartDates=linkRows.map(l=>l.startDate).filter(Boolean).sort();
     detail.entryDate=ingressDates[0]||linkStartDates[0]||null;
     detail.history={
      links:linkRows.map(v=>({id:v.id,type:v.type,startDate:v.startDate,endDate:v.endDate})).sort((a,b)=>b.startDate.localeCompare(a.startDate)||a.id.localeCompare(b.id)),
      functions:x.target.M.rows(x.target.d,'memberFunctions').map(v=>{
       const role=x.target.d['memberRoleCatalog/'+v.idCargo],board=x.target.d['memberGovernanceBoards/'+v.idDiretoria];
       return {id:v.id,roleKey:role.roleKey,group:role.group,boardId:v.idDiretoria,boardName:board?.name||v.idDiretoria,startDate:v.startDate,endDate:v.endDateReal||v.endDatePlanned,...(responsibleByFnId[v.id]?{responsibleDirectorName:responsibleByFnId[v.id]}:{})};
      }).sort((a,b)=>b.startDate.localeCompare(a.startDate)||a.id.localeCompare(b.id)),
      events:activeEvents.filter(e=>e.type!=='RETIFICACAO'||e.effect).map(e=>({id:e.id,type:e.type==='RETIFICACAO'?e.effect:e.type,effectiveDate:e.effectiveDate,...(e.endDate?{endDate:e.endDate}:{}),...(e.idVinculo?{linkId:e.idVinculo}:{})})).sort((a,b)=>b.effectiveDate.localeCompare(a.effectiveDate)||a.id.localeCompare(b.id))
     };
     const view=f4MemberTenurePresentation_(x.target.d,p.personId,x.derived,now);
     // A history grant must not bypass the independent state/function masks.
     detail.presentation={...view,links:view.links.map(({state,...link})=>({...link,...(mask.includes('state')?{state}:{})})),tenures:mask.includes('functions')?view.tenures.map(t=>{const fnId=t.segments?.find(s=>responsibleByFnId[s.idVigencia])?.idVigencia;return fnId?{...t,responsibleDirectorName:responsibleByFnId[fnId]}:t;}):[]};
    }
    detail.privateFieldsAvailable=f4PeopleCadastralReader_({config,identity,clock}).probeAvailability(get,p.personId,now);
    return {ok:true,data:detail,validUntil:a.expiresAt};
   }
   const staticSet=new Set(a.ids);
   const allIds=a.canReadDynamic?[...new Set([...a.ids,...discoverCurrentMemberIds()])].sort():a.ids;
   N(allIds.length<=250,'SCOPE_TOO_LARGE');
   if(allIds.length)prefetch(tx,allIds,staticSet);
   const resolved=allIds.map(id=>general(get,id,a,now,!staticSet.has(id))).filter(Boolean),all=resolved.map(x=>x.dto);
   const maskEvery=field=>resolved.length?resolved.every(x=>x.mask.includes(field)):a.dynamicMask.includes(field);
   N((!p.category||maskEvery('categories'))&&(!p.state||maskEvery('state'))&&(!p.role||maskEvery('functions')),'ACCESS_REVOKED');
   const snapshot=K.digest({uid:identity.uid,sources:a.sources,actorRevision:a.actor.actor.h.revision,subject:a.actor.subject.authzEpoch,authority:a.actor.control,rows:all,fence});
   if(p.snapshot)N(p.snapshot===snapshot,'DIRECTORY_CHANGED');
   const qNorm=p.query?norm(p.query).trim():'';const rows=all.filter(v=>(!qNorm||norm(v.displayLabel+' '+(v.givenNames||'')+' '+(v.familyNames||'')+' '+(v.everydayName||'')+' '+v.idPessoa+(v.institutionalCode?' '+v.institutionalCode:'')).includes(qNorm)||(/^\d{6}$/.test(qNorm)&&v.institutionalCode?.slice(6)===qNorm))&&(!p.category||v.categories?.includes(p.category))&&(!p.state||v.state===p.state)&&(!p.role||v.functions?.some(f=>f.roleKey===p.role)));
   rows.sort((a,b)=>{const x=norm(a.displayLabel),y=norm(b.displayLabel),cmp=x<y?-1:x>y?1:a.idPessoa.localeCompare(b.idPessoa);return p.order==='name-desc'?-cmp:cmp;});
   return {ok:true,data:{items:rows.slice((p.page-1)*p.pageSize,p.page*p.pageSize),page:p.page,pageSize:p.pageSize,total:rows.length,pages:Math.max(1,Math.ceil(rows.length/p.pageSize)),snapshot,scope:'POLICY_PERSONS',options:{states:[...new Set(all.map(v=>v.state).filter(Boolean))].sort(),roles:[...new Set(all.flatMap(v=>(v.functions||[]).map(f=>f.roleKey)))].sort()},privateFieldsIncluded:false},validUntil:a.expiresAt};
  });
 }
 return {routes,read,access,fields};
}
