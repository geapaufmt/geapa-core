// Orientative content extends existing axis references; it never authorizes a theme.
function f4AxisContent_(){
 const C=f4Core_(),N=f4ActivitiesModel_().need;
 function validate(v){
  N(v&&(v.schemaVersion==='axis-content-v1'||v.schemaVersion==='axis-content-v2')&&v.nature==='ORIENTATIVE'&&v.revision>0&&/^[a-f0-9]{64}$/.test(v.contentHash)&&Array.isArray(v.items)&&v.items.length>=1&&v.items.length<=30,'SCHEMA_INVALID');
  const {contentHash,...content}=v;N(C.hash(content)===contentHash,'SCHEMA_INVALID');
  const seenCodes=new Set(),seenOrders=new Set();
  v.items.forEach((x)=>{
   N(typeof x.code==='string'&&/^EIXO_[A-Z0-9_]{1,27}$/.test(x.code)&&Number.isSafeInteger(x.order)&&x.order>0&&typeof x.active==='boolean'&&(x.reference?.path==='presentationPolicyReferences/'+x.code||x.reference?.path==='presentationPolicyReferences/'+x.code+'_V'+x.reference?.revision)&&Number.isSafeInteger(x.reference?.revision)&&x.reference.revision>0,'SCHEMA_INVALID');
   N(!seenCodes.has(x.code)&&!seenOrders.has(x.order),'SCHEMA_INVALID');
   seenCodes.add(x.code);seenOrders.add(x.order);
   for(const k of ['name','shortName','formLabel','summary','roman','documentedUpdatedAt'])N(typeof x[k]==='string'&&x[k].length>0&&x[k].length<=1000,'SCHEMA_INVALID');
   N(typeof x.guide?.scope==='string'&&x.guide.scope.length>0&&x.guide.scope.length<=8000&&typeof x.administrativeNotes==='string','SCHEMA_INVALID');
   N(x.complementaryInfo===undefined||(typeof x.complementaryInfo==='string'&&x.complementaryInfo.length<=4000&&!/[<>]/.test(x.complementaryInfo)),'SCHEMA_INVALID');
   for(const y of [x,x.guide])for(const k of ['examples','keywords','disciplines'])N(Array.isArray(y[k])&&y[k].length>0&&y[k].length<=40&&y[k].every(s=>typeof s==='string'&&s.length>0&&s.length<=1000),'SCHEMA_INVALID');
  });
  return v;
 }
 // Explicit allowlist: notes, policy contents, operation IDs and source ACLs do not leave this boundary.
 function publicItem(x){return {code:x.code,order:x.order,roman:x.roman,name:x.name,shortName:x.shortName,formLabel:x.formLabel,summary:x.summary,active:x.active,examples:[...x.examples],keywords:[...x.keywords],disciplines:[...x.disciplines],documentedUpdatedAt:x.documentedUpdatedAt,complementaryInfo:typeof x.complementaryInfo==='string'?x.complementaryInfo.replace(/\r\n?/g,'\n').trim():'',guide:{scope:x.guide.scope,examples:[...x.guide.examples],keywords:[...x.guide.keywords],disciplines:[...x.guide.disciplines]}};}
 function publish(v,approval,at){
  validate(v);C.exact(approval,['contentHash','revision']);N(approval.contentHash===v.contentHash&&approval.revision===v.revision,'REVISION_CONFLICT');N(Number.isFinite(Date.parse(at)),'SCHEMA_INVALID');
  const section=(id,title,text,order,subtitle='')=>({id,type:'TEXT',title,subtitle,text,imageUrl:'',buttonText:'',buttonUrl:'',order,published:true});
  const page=(id,title,subtitle,sections)=>f4Projections_().publicPages({sourceRevision:v.revision,data:{id,schemaVersion:'geapa-public-v2.1',published:true,sanitized:true,title,subtitle,sections,sourceHash:v.contentHash,sourceUpdatedAt:v.documentedUpdatedAt,updatedAt:at,revision:v.revision}}).dto;
  const pages=v.items.map(x=>{const y=publicItem(x),sections=[section('identity','Identificação',[y.code,y.roman,y.shortName,y.formLabel,y.active?'Ativo':'Inativo',y.documentedUpdatedAt].join('\n'),0),section('scope','O que abrange',y.guide.scope,1),section('guide-examples','Exemplos de temas',y.guide.examples.join('\n'),2),section('guide-keywords','Palavras-chave',y.guide.keywords.join('\n'),3),section('guide-disciplines','Disciplinas relacionadas',y.guide.disciplines.join('\n'),4),...(y.complementaryInfo?[section('complementary-info','Informações complementares',y.complementaryInfo,5)]:[])];return page((v.pagePrefix||v.id)+'_'+x.code,y.name,y.summary,sections);});
  const index=page('eixos-tematicos','Eixos temáticos','Guia orientativo, sem valor normativo.',v.items.map((x,i)=>section(pages[i].id,x.roman+' — '+x.name,x.summary,x.order,x.code)));
  return {index,pages};
 }
 function classifyChange(priorItems,nextItems){
  // Whitespace and display order do not change eligibility. Any other public
  // wording can change meaning, including examples and classification labels.
  const normalize=v=>typeof v==='string'?v.trim().replace(/\s+/g,' '):Array.isArray(v)?v.map(normalize):v;
  const meaning=item=>[item.active,...['name','shortName','formLabel','summary','examples','keywords','disciplines'].map(k=>normalize(item[k])),...['scope','examples','keywords','disciplines'].map(k=>normalize(item.guide[k]))];
  const prior=new Map(priorItems.map(item=>[item.code,item]));
  const details=nextItems.filter(item=>!prior.has(item.code)||C.hash(meaning(item))!==C.hash(meaning(prior.get(item.code)))).map(item=>item.code);
  N(priorItems.every(old=>nextItems.some(item=>item.code===old.code)),'VALIDATION_ERROR','AXIS_DELETION_FORBIDDEN');
  const structural=nextItems.some(item=>{
   const old=prior.get(item.code);
   return !old||old.active!==item.active||normalize(old.name)!==normalize(item.name)||normalize(old.shortName)!==normalize(item.shortName);
  });
  return {changeType:structural?'STRUCTURAL':details.length?'REVIEW_REQUIRED':'EDITORIAL',details};
 }
 function current(get){
  const pointer=get('canonicalEditorial/EIXOS_CURRENT');
  N(pointer?.schemaVersion==='axis-publication-v1'&&/^EIXOS_[0-9A-Za-z_-]{1,32}$/.test(pointer.contentId),'PROJECTION_NOT_READY');
  const v=validate(get('canonicalEditorial/'+pointer.contentId));
  N(v.id===pointer.contentId&&v.contentHash===pointer.contentHash&&v.revision===pointer.revision,'PROJECTION_NOT_READY');
  return v;
 }
 function policy(item,get){
  const doc=get(item.reference.path);
  N(doc&&'presentationPolicyReferences/'+doc.id===item.reference.path&&doc.usage==='THEMATIC_AXIS'&&doc.approved===true&&doc.active===item.active&&doc.revision===item.reference.revision&&doc.name===item.name&&doc.description===item.summary,'PROJECTION_NOT_READY');
  return doc;
 }
 return {validate,publicItem,publish,classifyChange,current,policy};
}
function f4AxisCommand_(cmd){return ['AXIS_CONTENT_SAVE','AXIS_CONTENT_PUBLISH','AXIS_CONTENT_VOTE'].includes(cmd);}
// Axis decisions share the Board's canonical electorate and outcome rules.
// Storage, authorization, CAS, audit and receipts remain in the ACT executor.
function f4AxisDeliberation_(){
 const C=f4Core_(),N=f4ActivitiesModel_().need,B=f4BoardProcedures_();
 function composition(get,config,now,boardId){return B.composition(get,{config,clock:()=>now},boardId);}
 function state(p,get,config,now){
  if(!p)return null;
  if(B.hash(p.electorate)!==B.hash(composition(get,config,now,p.boardId)))return 'SUSPENDED_COMPOSITION';
  return B.outcome(p,now);
 }
 function requireApproved(p,draft,get,config,now){
  N(p&&p.contentHash===draft.contentHash&&p.expectedRevision===draft.expectedRevision&&p.rule==='ABSOLUTE_MAJORITY'&&state(p,get,config,now)==='APPROVED','HUMAN_DECISION_REQUIRED','AXIS_VOTE_REQUIRED');
 }
 return {composition,state,requireApproved};
}
function f4AxisRouteActive_(get,config,uid,cmd,now){
 const r=get('commandExecutorRoutes/ACT_FLOW_'+cmd);
 return !!(r&&r.commandType==='ACT.'+cmd&&r.state==='ACTIVE'&&r.projectId===config?.projectId&&f4ExecutorWindow_().live(r,now)&&Array.isArray(r.actorUids)&&(!uid?r.actorUids.length>0:r.actorUids.includes(uid)));
}
function f4AxisControlAdmits_(get,cmd){
 const c=get('projectionRecoveryControl/current');
 if(!c)return true;
 return !Array.isArray(c.readModelCommands)||c.readModelCommands.includes(cmd);
}
function f4AxisContentRead_(options){
 const A=f4AxisContent_(),now=(options.clock||Date.now)();
 return options.ports.readWithAuthoritySnapshot((check,get)=>{
  const proof=options.ports.readAuthority(['activityAttendanceRegistry/current'],false,'ACTIVITY_BOARD_READ');
  const v=A.current(get);
  v.items.forEach(item=>A.policy(item,get));
  const record=get('canonicalEditorial/EIXOS_DRAFT'),history=[];
  for(let revision=v.revision;revision>=Math.max(1,v.revision-10);revision--){
   const h=get('canonicalEditorial/EIXOS_REV_'+revision);
   if(h)history.push({revision,contentId:h.contentId||h.id,publishedAt:h.publishedAt,publishedBy:h.publishedBy||'',reason:h.reason||'',minutesRef:h.minutesRef||'',itemCount:h.itemCount??h.items?.length});
   else if(revision===v.revision)history.push({revision,contentId:v.id,itemCount:v.items.length});
  }
  const anchor=[{kind:'axisDirectory',id:'EIXOS_CURRENT'}];
  const flowGoverned=Boolean(options.config?.executor==='CANONICAL_READ_ONLY'||get('commandExecutorRoutes/ACT_FLOW_AXIS_CONTENT_SAVE')||get('commandExecutorRoutes/ACT_FLOW_AXIS_CONTENT_PUBLISH')||get('commandExecutorRoutes/ACT_FLOW_AXIS_CONTENT_VOTE'));
  const admitted=cmd=>f4AxisControlAdmits_(get,cmd)&&options.ports.commandAccess(cmd,anchor)&&(!flowGoverned||f4AxisRouteActive_(get,options.config,options.identity.uid,cmd,now));
  const votingEnabled=f4AxisControlAdmits_(get,'AXIS_CONTENT_VOTE')&&(!flowGoverned||f4AxisRouteActive_(get,options.config,null,'AXIS_CONTENT_VOTE',now));
  const canManage=admitted('AXIS_CONTENT_SAVE');
  const rights={canManage,canPublish:admitted('AXIS_CONTENT_PUBLISH'),canVote:admitted('AXIS_CONTENT_VOTE'),canPropose:canManage&&votingEnabled};
  const proposal=record?.proposal?{...record.proposal,effectiveState:f4AxisDeliberation_().state(record.proposal,get,options.config,now)}:null;
  check([proof]);
  return {ok:true,data:{schemaVersion:'axis-directory-v1',revision:v.revision,contentHash:v.contentHash,nature:v.nature,
   rights,items:v.items.map(item=>({...A.publicItem(item),administrativeNotes:item.administrativeNotes,reference:item.reference})),
   draft:record?.schemaVersion==='axis-content-draft-v2'&&record.state==='OPEN'?record:null,proposal,draftRevision:record?.revision||0,history,sources:v.sources,
   validUntil:Math.min(now+60000,options.identity.expiresAt)}};
 });
}
function f4AxisContentCommands_(x){
 const C=f4Core_(),N=f4ActivitiesModel_().need,A=f4AxisContent_(),D=f4AxisDeliberation_(),p=x.p,draftPath='canonicalEditorial/EIXOS_DRAFT';
 const stamp=()=>new Date(x.now).toISOString();
 function state(){
  const current=A.current(x.get),draft=x.get(draftPath);
  N(p.expectedRevision===current.revision&&p.expectedDraftRevision===(draft?.revision||0),'STALE_REVISION','AXIS_REVISION_CHANGED');
  return {current,draft,revision:(draft?.revision||0)+1};
 }
 function closed(revision){return {schemaVersion:'axis-content-draft-v2',revision,state:'CLOSED',operationId:x.operationId};}
 function updated(item,previous){
  C.exact(item,['code','order','roman','name','shortName','formLabel','summary','active','examples','keywords','disciplines','guide','administrativeNotes',...('complementaryInfo'in item?['complementaryInfo']:[])]);
  C.exact(item.guide,['scope','examples','keywords','disciplines']);
  const inline=value=>typeof value==='string'&&value.trim()===value&&!/[<>\r\n]/.test(value);
  N(['name','shortName','formLabel','roman'].every(key=>inline(item[key]))&&item.name.length<=240&&item.summary.length<=600&&item.roman.length+item.name.length+3<=240,'VALIDATION_ERROR','AXIS_DISPLAY_TEXT');
  N([item,item.guide].every(group=>['examples','keywords','disciplines'].every(key=>Array.isArray(group[key])&&group[key].every(inline)&&group[key].join('\n').length<=8000)),'VALIDATION_ERROR','AXIS_LIST_TEXT');
  N(/^EIXO_[A-Z0-9_]{1,27}$/.test(item.code)&&!/_V\d+$/.test(item.code)&&typeof item.administrativeNotes==='string'&&item.administrativeNotes.length<=4000,'VALIDATION_ERROR');
  if('complementaryInfo'in item)N(typeof item.complementaryInfo==='string'&&item.complementaryInfo.length<=4000&&!/[<>]/.test(item.complementaryInfo),'VALIDATION_ERROR');
  const complementary='complementaryInfo'in item?{complementaryInfo:item.complementaryInfo.replace(/\r\n?/g,'\n').trim()}:{};
  return {...item,...complementary,documentedUpdatedAt:stamp().slice(0,10),reference:previous?.reference||{path:'presentationPolicyReferences/'+item.code,revision:1}};
 }
 function validatePublic(v){
  const signed={...v,contentHash:C.hash(v)};
  A.validate(signed);
  const projection=A.publish(signed,{contentHash:signed.contentHash,revision:signed.revision},stamp());
  return {signed,projection};
 }
 function recordHistory(v,meta){
  const path='canonicalEditorial/EIXOS_REV_'+v.revision;
  N(!x.get(path),'CONFLICT','AXIS_HISTORY_EXISTS');
  x.set(path,{revision:v.revision,contentId:v.id,contentHash:v.contentHash,itemCount:v.items.length,...meta});
 }
 return {
  AXIS_CONTENT_SAVE(){
   N(f4AxisControlAdmits_(x.get,'AXIS_CONTENT_SAVE'),'ACCESS_REVOKED','AXIS_COMMAND_DISABLED');
   const {current,draft,revision}=state();
   if(p.action==='PROPOSE'){
    if(x.get('commandExecutorRoutes/ACT_FLOW_AXIS_CONTENT_SAVE'))N(f4AxisControlAdmits_(x.get,'AXIS_CONTENT_VOTE')&&f4AxisRouteActive_(x.get,x.options.config,null,'AXIS_CONTENT_VOTE',x.now),'CONFIG_CAPABILITY_DISABLED','AXIS_VOTING_NOT_ENABLED');
    N(draft?.state==='OPEN'&&!draft.proposal&&draft.contentHash===p.contentHash&&draft.expectedRevision===current.revision,'STALE_REVISION','DRAFT_CHANGED');
    N(draft.changeType!=='EDITORIAL'&&p.materiality==='STRUCTURAL'&&typeof p.basis==='string'&&p.basis.trim().length>=10&&p.basis.length<=2000&&[5,7,10,15].includes(p.days),'VALIDATION_ERROR');
    const caller=f4MemberAuthz_().identify(x.get,x.principal.uid,x.now),boards=[...new Set(caller.derived.currentDirectors.map(f=>f.idDiretoria))];
    N(boards.length===1,'AUTHORIZATION_DENIED','BOARD_SCOPE_AMBIGUOUS');
    const boardId=boards[0],electorate=D.composition(x.get,x.options.config,x.now,boardId);
    N(electorate.people.length>0&&electorate.people.some(v=>v.personId===x.actor.personId),'AUTHORIZATION_DENIED');
    const proposal={id:x.operationId,state:'OPEN',rule:'ABSOLUTE_MAJORITY',expectedRevision:current.revision,contentHash:draft.contentHash,boardId,electorate,votes:[],basis:p.basis.trim(),openedAt:x.now,deadline:x.now+p.days*86400000,allowEarlyClose:true,proposer:x.actor.personId};
    x.set(draftPath,{...draft,revision,proposal});return {state:'PROPOSED',revision};
   }
   if(p.action==='DISCARD_DRAFT'){
    N(draft?.state==='OPEN','INVALID_STATE_TRANSITION');
    if(draft.proposal){
     const result=D.state(draft.proposal,x.get,x.options.config,x.now);
     N(!['OPEN','APPROVED'].includes(result),'INVALID_STATE_TRANSITION','AXIS_VOTING_IN_PROGRESS');
     const path='canonicalEditorial/EIXOS_DELIB_'+draft.proposal.id;N(!x.get(path),'CONFLICT');
     x.set(path,{...draft.proposal,state:result,closedAt:x.now,closedBy:x.actor.personId});
    }
    x.set(draftPath,closed(revision));return {state:'DISCARDED'};
   }
   N(!draft?.proposal,'INVALID_STATE_TRANSITION','AXIS_PROPOSAL_SEALED');
   N(p.action==='DRAFT_SAVE'&&Array.isArray(p.items)&&p.items.length>0&&new Set(p.items.map(item=>item.code)).size===p.items.length,'VALIDATION_ERROR');
   const items=new Map((draft?.state==='OPEN'?draft.items:current.items).map(item=>[item.code,item]));
   for(const item of p.items)items.set(item.code,updated(item,items.get(item.code)));
   const next=[...items.values()].sort((a,b)=>a.order-b.order);
   const {contentHash:priorHash,...base}=current;
   const {signed}=validatePublic({...base,items:next});
   const change=A.classifyChange(current.items,next);
   x.set(draftPath,{schemaVersion:'axis-content-draft-v2',state:'OPEN',revision,expectedRevision:current.revision,items:next,contentHash:signed.contentHash,...change,updatedAt:stamp(),updatedBy:x.actor.personId});
   return {state:'DRAFT_SAVED',revision,contentHash:signed.contentHash,...change};
  },
  AXIS_CONTENT_VOTE(){
   N(f4AxisControlAdmits_(x.get,'AXIS_CONTENT_VOTE'),'ACCESS_REVOKED','AXIS_COMMAND_DISABLED');
   const {draft,revision}=state(),proposal=draft?.proposal;
   N(p.action==='VOTE'&&draft?.state==='OPEN'&&proposal&&p.contentHash===proposal.contentHash&&draft.contentHash===p.contentHash,'STALE_REVISION','DRAFT_CHANGED');
   N(D.state(proposal,x.get,x.options.config,x.now)==='OPEN'&&x.now<proposal.deadline,'INVALID_STATE_TRANSITION','AXIS_VOTING_CLOSED');
   N(proposal.electorate.people.some(v=>v.personId===x.actor.personId),'AUTHORIZATION_DENIED','AXIS_ELECTOR_REQUIRED');
   N(['YES','NO','ABSTAIN'].includes(p.choice),'VALIDATION_ERROR');
   const votes=proposal.votes.filter(v=>v.personId!==x.actor.personId).concat({personId:x.actor.personId,choice:p.choice,at:x.now,operationId:x.operationId});
   x.set(draftPath,{...draft,revision,proposal:{...proposal,votes}});return {state:'VOTED',revision};
  },
  AXIS_CONTENT_PUBLISH(){
   N(f4AxisControlAdmits_(x.get,'AXIS_CONTENT_PUBLISH'),'ACCESS_REVOKED','AXIS_COMMAND_DISABLED');
   const {current,draft,revision}=state();
   N(p.action==='PUBLISH'&&draft?.state==='OPEN'&&draft.expectedRevision===current.revision&&draft.contentHash===p.contentHash,'STALE_REVISION','DRAFT_CHANGED');
   const {contentHash:previousHash,...base}=current;
   N(C.hash({...base,items:draft.items})===p.contentHash,'CONFLICT','DRAFT_HASH_MISMATCH');
   const change=A.classifyChange(current.items,draft.items);
   N(typeof p.basis==='string'&&p.basis.trim()&&p.basis.length<=2000&&typeof p.minutesRef==='string'&&p.minutesRef.length<=300,'VALIDATION_ERROR');
   N(['STRUCTURAL','EDITORIAL'].includes(p.materiality)&&(change.changeType==='REVIEW_REQUIRED'||p.materiality===change.changeType),'VALIDATION_ERROR','MATERIALITY_REQUIRED');
   N(!draft.proposal||p.materiality==='STRUCTURAL','HUMAN_DECISION_REQUIRED','AXIS_VOTE_REQUIRED');
   if(p.materiality==='STRUCTURAL'){
    if(x.get('commandExecutorRoutes/ACT_FLOW_AXIS_CONTENT_PUBLISH'))N(f4AxisControlAdmits_(x.get,'AXIS_CONTENT_VOTE')&&f4AxisRouteActive_(x.get,x.options.config,null,'AXIS_CONTENT_VOTE',x.now),'CONFIG_CAPABILITY_DISABLED','AXIS_VOTING_NOT_ENABLED');
    D.requireApproved(draft.proposal,draft,x.get,x.options.config,x.now);
   }
   const number=current.revision+1,id='EIXOS_'+number,prior=new Map(current.items.map(item=>[item.code,item]));
   N(!x.get('canonicalEditorial/'+id),'CONFLICT','AXIS_REVISION_EXISTS');
   const items=draft.items.map(item=>{
    const old=prior.get(item.code);
    if(old)A.policy(old,x.get);
    if(old&&old.active===item.active&&old.name===item.name&&old.formLabel===item.formLabel&&old.summary===item.summary&&!change.details.includes(item.code))return {...item,reference:old.reference};
    const policyId=old?item.code+'_V'+number:item.code,path='presentationPolicyReferences/'+policyId;
    N(!x.get(path),'CONFLICT','AXIS_POLICY_EXISTS');
    x.set(path,{id:policyId,code:item.code,usage:'THEMATIC_AXIS',approved:true,active:item.active,name:item.name,label:item.formLabel,description:item.summary,revision:number,catalogContentId:id});
    return {...item,reference:{path,revision:number}};
   });
   const {signed,projection}=validatePublic({...base,id,pagePrefix:current.pagePrefix||current.id,revision:number,documentedUpdatedAt:stamp(),items});
   if(!x.get('canonicalEditorial/EIXOS_REV_'+current.revision))recordHistory(current,{});
   recordHistory(signed,{publishedAt:stamp(),publishedBy:x.actor.personId,operationId:x.operationId,reason:p.basis.trim(),minutesRef:p.minutesRef.trim(),changeType:p.materiality,classification:change.changeType,...(draft.proposal?{deliberation:{...draft.proposal,state:'ENACTED',approvedAt:x.now}}:{})});
   x.set('canonicalEditorial/'+id,signed);
   x.set('canonicalEditorial/EIXOS_CURRENT',{schemaVersion:'axis-publication-v1',contentId:id,revision:number,contentHash:signed.contentHash});
   for(const page of [projection.index,...projection.pages])x.set('publicPages/'+page.id,page);
   x.set(draftPath,closed(revision));
   return {state:'PUBLISHED',revision:number,contentHash:signed.contentHash};
  }
 };
}
function f4AxisContentCompat_(options){
 const C=f4Core_(),N=f4ActivitiesModel_().need;
 function prepare(input){
  C.exact(input,['operationId','route','payload']);
  const p=input.payload,action=p.action;
  N(input.route==='/admin/eixos-tematicos/salvar'&&['DRAFT_SAVE','DISCARD_DRAFT','PUBLISH','PROPOSE','VOTE'].includes(action),'VALIDATION_ERROR');
  C.exact(p,['action','expectedRevision','expectedDraftRevision',...(action==='DRAFT_SAVE'?['items']:action==='PUBLISH'?['basis','minutesRef','contentHash','materiality']:action==='PROPOSE'?['basis','contentHash','materiality','days']:action==='VOTE'?['contentHash','choice']:[])]);
  N(Number.isSafeInteger(p.expectedRevision)&&p.expectedRevision>0&&Number.isSafeInteger(p.expectedDraftRevision)&&p.expectedDraftRevision>=0,'VALIDATION_ERROR');
  return options.ports.prepare({operationId:input.operationId,commandType:action==='PUBLISH'?'ACT.AXIS_CONTENT_PUBLISH':action==='VOTE'?'ACT.AXIS_CONTENT_VOTE':'ACT.AXIS_CONTENT_SAVE',payload:p});
 }
 return {prepare,read:params=>{C.exact(params,[]);return f4AxisContentRead_(options);}};
}
function f4AxisCatalogPath_(path){
 return /^canonicalEditorial\/EIXOS_(?:CURRENT|DRAFT|DELIB_[a-f0-9]{32}|REV_[1-9]\d*|[0-9]+)$/.test(path)||
  /^publicPages\/(?:eixos-tematicos|EIXOS_[0-9A-Za-z_-]{1,32}_EIXO_[A-Z0-9_]{1,27})$/.test(path);
}
