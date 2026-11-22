// Orientative content extends existing axis references; it never authorizes a theme.
function f4AxisContent_(){
 const C=f4Core_(),N=C.need;
 function validate(v){
  N(v&&(v.schemaVersion==='axis-content-v1'||v.schemaVersion==='axis-content-v2')&&v.nature==='ORIENTATIVE'&&v.revision>0&&/^[a-f0-9]{64}$/.test(v.contentHash)&&Array.isArray(v.items)&&v.items.length>=1&&v.items.length<=64,'SCHEMA_INVALID');
  const {contentHash,...content}=v;N(C.hash(content)===contentHash,'SCHEMA_INVALID');
  const seenCodes=new Set(),seenOrders=new Set();
  v.items.forEach((x)=>{
   N(typeof x.code==='string'&&/^[A-Z0-9_]{3,32}$/.test(x.code)&&Number.isSafeInteger(x.order)&&x.order>0&&typeof x.active==='boolean'&&x.reference?.path==='presentationPolicyReferences/'+x.code&&x.reference.revision>0,'SCHEMA_INVALID');
   N(!seenCodes.has(x.code)&&!seenOrders.has(x.order),'SCHEMA_INVALID');
   seenCodes.add(x.code);seenOrders.add(x.order);
   for(const k of ['name','shortName','formLabel','summary','roman','documentedUpdatedAt'])N(typeof x[k]==='string'&&x[k].length>0&&x[k].length<=1000,'SCHEMA_INVALID');
   N(typeof x.guide?.scope==='string'&&x.guide.scope.length>0&&x.guide.scope.length<=8000&&typeof x.administrativeNotes==='string','SCHEMA_INVALID');
   for(const y of [x,x.guide])for(const k of ['examples','keywords','disciplines'])N(Array.isArray(y[k])&&y[k].length>0&&y[k].length<=40&&y[k].every(s=>typeof s==='string'&&s.length>0&&s.length<=1000),'SCHEMA_INVALID');
  });
  return v;
 }
 // Explicit allowlist: notes, policy contents, operation IDs and source ACLs do not leave this boundary.
 function publicItem(x){return {code:x.code,order:x.order,roman:x.roman,name:x.name,shortName:x.shortName,formLabel:x.formLabel,summary:x.summary,active:x.active,examples:[...x.examples],keywords:[...x.keywords],disciplines:[...x.disciplines],documentedUpdatedAt:x.documentedUpdatedAt,guide:{scope:x.guide.scope,examples:[...x.guide.examples],keywords:[...x.guide.keywords],disciplines:[...x.guide.disciplines]}};}
 function publish(v,approval,at){
  validate(v);C.exact(approval,['contentHash','revision']);N(approval.contentHash===v.contentHash&&approval.revision===v.revision,'REVISION_CONFLICT');N(Number.isFinite(Date.parse(at)),'SCHEMA_INVALID');
  const section=(id,title,text,order,subtitle='')=>({id,type:'TEXT',title,subtitle,text,imageUrl:'',buttonText:'',buttonUrl:'',order,published:true});
  const page=(id,title,subtitle,sections)=>f4Projections_().publicPages({sourceRevision:v.revision,data:{id,schemaVersion:'geapa-public-v2.1',published:true,sanitized:true,title,subtitle,sections,sourceHash:v.contentHash,sourceUpdatedAt:v.documentedUpdatedAt,updatedAt:at,revision:v.revision}}).dto;
  const pages=v.items.map(x=>{const y=publicItem(x),sections=[section('identity','Identificação',[y.code,y.roman,y.shortName,y.formLabel,y.active?'Ativo':'Inativo',y.documentedUpdatedAt].join('\n'),0),section('scope','O que abrange',y.guide.scope,1),section('guide-examples','Exemplos do guia',y.guide.examples.join('\n'),2),section('examples','Exemplos da planilha',y.examples.join('\n'),3),section('keywords','Palavras-chave da planilha',y.keywords.join('\n'),4),section('guide-keywords','Palavras-chave do guia',y.guide.keywords.join('\n'),5),section('disciplines','Disciplinas da planilha',y.disciplines.join('\n'),6),section('guide-disciplines','Disciplinas do guia',y.guide.disciplines.join('\n'),7),section('provenance','Proveniência','Guia de Eixos Temáticos GEAPA (2025); planilha EIXOS_TEMATICOS_OFICIAIS. Conteúdo orientativo, sem valor normativo. '+(v.guideReference||''),8)];return page(v.id+'_'+x.code,y.name,y.summary,sections);});
  const index=page('eixos-tematicos','Eixos temáticos','Guia orientativo, sem valor normativo.',v.items.map((x,i)=>section(pages[i].id,x.roman+' — '+x.name,x.summary,x.order,x.code)));
  return {index,pages};
 }
 function classifyChange(priorItems,nextItems){
  const pMap=new Map((priorItems||[]).map(x=>[x.code,x]));
  let structural=false,details=[];
  if((priorItems||[]).length!==nextItems.length){structural=true;details.push('QUANTIDADE_ALTERADA');}
  for(const x of nextItems){
   const p=pMap.get(x.code);
   if(!p){structural=true;details.push('EIXO_NOVO_'+x.code);continue;}
   if(p.name!==x.name){structural=true;details.push('NOME_ALTERADO_'+x.code);}
   if(p.shortName!==x.shortName){structural=true;details.push('NOME_CURTO_ALTERADO_'+x.code);}
   if(p.active!==x.active){structural=true;details.push('STATUS_ALTERADO_'+x.code);}
   if(p.order!==x.order){structural=true;details.push('ORDEM_ALTERADA_'+x.code);}
   if(p.roman!==x.roman){structural=true;details.push('NUMERAL_ALTERADO_'+x.code);}
  }
  return {changeType:structural?'STRUCTURAL':'EDITORIAL',details};
 }
 function evaluateOutcome(p,now){
  if(p.state!=='OPEN')return p.state;
  const n=p.electorate?.people?.length||0;
  if(n===0)return 'INSUFFICIENT_MANIFESTATIONS';
  const yes=p.votes.filter(v=>v.choice==='YES').length;
  const no=p.votes.filter(v=>v.choice==='NO').length;
  const required=Math.floor(n/2)+1;
  if(yes>=required)return 'APPROVED';
  if(no>n-required)return 'REJECTED';
  if(now>=p.deadline){
   return yes>=required?'APPROVED':'REJECTED';
  }
  return 'OPEN';
 }
 return {validate,publicItem,publish,classifyChange,evaluateOutcome};
}
function f4AxisContentRead_(options){
 const N=f4Core_().need,now=(options.clock||Date.now)();
 return options.ports.readWithAuthoritySnapshot((check,get)=>{
  const proof=options.ports.readAuthority(['activityAttendanceRegistry/current'],false,'ACTIVITY_BOARD_READ');
  const pointer=get('canonicalEditorial/EIXOS_CURRENT');N(pointer?.schemaVersion==='axis-publication-v1'&&/^EIXOS_[0-9A-Za-z_-]{1,32}$/.test(pointer.contentId),'PROJECTION_NOT_READY');
  const v=f4AxisContent_().validate(get('canonicalEditorial/'+pointer.contentId));N(v.contentHash===pointer.contentHash&&v.revision===pointer.revision,'PROJECTION_NOT_READY');
  const items=v.items.map(x=>{const ref=get(x.reference.path);N(ref?.id===x.code&&ref.usage==='THEMATIC_AXIS'&&ref.approved&&ref.active===x.active&&ref.revision===x.reference.revision&&ref.name===x.name&&ref.description===x.summary,'PROJECTION_NOT_READY');return {...f4AxisContent_().publicItem(x),administrativeNotes:x.administrativeNotes,reference:{...x.reference}};});
  const rawDraft=get('canonicalEditorial/EIXOS_DRAFT');
  let draft=null;
  if(rawDraft&&rawDraft.schemaVersion==='axis-content-draft-v1'){
   draft={...rawDraft,items:rawDraft.items.map(x=>({...x}))};
  }
  const rawProposal=get('canonicalEditorial/EIXOS_PROPOSAL_CURRENT');
  let proposal=null;
  if(rawProposal&&rawProposal.schemaVersion==='axis-proposal-v1'){
   const effectiveState=f4AxisContent_().evaluateOutcome(rawProposal,now);
   proposal={...rawProposal,effectiveState,votes:rawProposal.votes.map(x=>({...x})),electorate:{people:rawProposal.electorate?.people?.map(x=>({...x}))||[]}};
  }
  const history=[];
  for(let r=v.revision;r>=Math.max(1,v.revision-10);r--){
   const h=get('canonicalEditorial/EIXOS_REV_'+r);
   if(h&&h.revision===r)history.push({revision:h.revision,contentId:h.id,contentHash:h.contentHash,publishedAt:h.publishedAt,publishedBy:h.publishedBy,reason:h.reason||'',nature:h.nature,itemCount:h.items?.length||0});
  }
  check([proof]);
  return {ok:true,data:{
   schemaVersion:'axis-directory-v1',
   revision:v.revision,
   contentHash:v.contentHash,
   nature:v.nature,
   items,
   current:{id:v.id,revision:v.revision,contentHash:v.contentHash,documentedUpdatedAt:v.documentedUpdatedAt,items,sources:v.sources},
   draft,
   proposal,
   history,
   rights:{canManage:true,canPublish:true,canVote:true},
   sources:v.sources.map(s=>({title:s.title,modifiedTime:s.modifiedTime,textSha256:s.textSha256})),
   validUntil:Math.min(now+60000,options.identity.expiresAt)
  }};
 });
}
function f4AxisContentCommands_(x){
 const C=f4Core_(),M=x.M||f4ActivitiesModel_(),N=x.N||C.need,p=x.p,now=x.now||Date.now();
 return {
  AXIS_CONTENT_SAVE(){
   N(['DRAFT_SAVE','DISCARD_DRAFT'].includes(p.action),'VALIDATION_ERROR');
   if(p.action==='DISCARD_DRAFT'){
    x.set('canonicalEditorial/EIXOS_DRAFT',null);
    return {state:'DISCARDED'};
   }
   const pointer=x.get('canonicalEditorial/EIXOS_CURRENT');
   N(pointer?.schemaVersion==='axis-publication-v1','PROJECTION_NOT_READY');
   N(pointer.revision===p.expectedRevision,'STALE_REVISION');
   const current=x.get('canonicalEditorial/'+pointer.contentId);
   N(current&&current.revision===p.expectedRevision,'STALE_REVISION');
   
   // Items validation
   const draftContent={
    schemaVersion:'axis-content-v1',
    id:current.id,
    revision:current.revision,
    nature:'ORIENTATIVE',
    documentedUpdatedAt:new Date(now).toISOString(),
    guideReference:current.guideReference||'Cadastro institucional de eixos temáticos.',
    sources:current.sources||[],
    items:p.items.map(item=>({
     code:item.code,
     order:item.order,
     roman:item.roman,
     name:item.name,
     shortName:item.shortName,
     formLabel:item.formLabel,
     summary:item.summary,
     active:item.active===true,
     documentedUpdatedAt:item.documentedUpdatedAt||new Date(now).toISOString().slice(0,10),
     examples:Array.isArray(item.examples)?item.examples:[],
     keywords:Array.isArray(item.keywords)?item.keywords:[],
     disciplines:Array.isArray(item.disciplines)?item.disciplines:[],
     guide:{
      scope:item.guide?.scope||'',
      examples:Array.isArray(item.guide?.examples)?item.guide.examples:[],
      keywords:Array.isArray(item.guide?.keywords)?item.guide.keywords:[],
      disciplines:Array.isArray(item.guide?.disciplines)?item.guide.disciplines:[]
     },
     administrativeNotes:item.administrativeNotes||'',
     reference:item.reference||{path:'presentationPolicyReferences/'+item.code,revision:1}
    }))
   };
   const contentHash=C.hash(draftContent);
   const change=f4AxisContent_().classifyChange(current.items,draftContent.items);
   const draftRecord={
    schemaVersion:'axis-content-draft-v1',
    id:'EIXOS_DRAFT',
    expectedRevision:p.expectedRevision,
    nature:'ORIENTATIVE',
    basis:p.basis,
    changeType:change.changeType,
    details:change.details,
    documentedUpdatedAt:draftContent.documentedUpdatedAt,
    items:draftContent.items,
    contentHash,
    updatedAt:M.stamp(now),
    updatedBy:x.actor?.personRef?.id||x.actor?.personId||'DIRETORIA'
   };
   x.set('canonicalEditorial/EIXOS_DRAFT',draftRecord);
   return {state:'DRAFT_SAVED',contentHash,changeType:change.changeType};
  },
  AXIS_CONTENT_PUBLISH(){
   const pointer=x.get('canonicalEditorial/EIXOS_CURRENT');
   N(pointer?.schemaVersion==='axis-publication-v1','PROJECTION_NOT_READY');
   N(pointer.revision===p.expectedRevision,'STALE_REVISION');
   const draft=x.get('canonicalEditorial/EIXOS_DRAFT');
   N(draft&&draft.schemaVersion==='axis-content-draft-v1'&&draft.expectedRevision===p.expectedRevision,'STALE_REVISION','DRAFT_REQUIRED');
   N(draft.contentHash===p.contentHash,'STALE_REVISION','DRAFT_HASH_MISMATCH');
   
   const current=x.get('canonicalEditorial/'+pointer.contentId);
   const change=f4AxisContent_().classifyChange(current?.items||[],draft.items);
   N(change.changeType==='EDITORIAL','ELECTRONIC_FORMALIZATION_REQUIRED');
   
   const newRevision=pointer.revision+1;
   const newId='EIXOS_'+newRevision;
   const fullContent={
    schemaVersion:'axis-content-v1',
    id:newId,
    revision:newRevision,
    nature:'ORIENTATIVE',
    documentedUpdatedAt:draft.documentedUpdatedAt,
    guideReference:'Guia Oficial de Eixos Temáticos GEAPA (2026). Cadastro institucional primário.',
    sources:[{title:'Cadastro Institucional de Eixos Temáticos',modifiedTime:new Date(now).toISOString(),textSha256:draft.contentHash}],
    items:draft.items.map(it=>({
     ...it,
     reference:{path:'presentationPolicyReferences/'+it.code,revision:newRevision}
    }))
   };
   fullContent.contentHash=C.hash(fullContent);
   f4AxisContent_().validate(fullContent);
   
   // 1. Save new historical content
   x.set('canonicalEditorial/'+newId,fullContent);
   x.set('canonicalEditorial/EIXOS_REV_'+newRevision,{
    ...fullContent,
    publishedAt:M.stamp(now),
    publishedBy:x.actor?.personRef?.id||x.actor?.personId||'DIRETORIA',
    reason:p.basis
   });
   
   // 2. Update EIXOS_CURRENT pointer
   x.set('canonicalEditorial/EIXOS_CURRENT',{
    schemaVersion:'axis-publication-v1',
    contentId:newId,
    contentHash:fullContent.contentHash,
    revision:newRevision,
    publishedAt:M.stamp(now),
    publishedBy:x.actor?.personRef?.id||x.actor?.personId||'DIRETORIA',
    reason:p.basis
   });
   
   // 3. Update presentationPolicyReferences for each axis
   for(const it of fullContent.items){
    const policyPath='presentationPolicyReferences/'+it.code;
    const oldPolicy=x.get(policyPath);
    x.set(policyPath,{
     ...oldPolicy,
     id:it.code,
     code:it.code,
     usage:'THEMATIC_AXIS',
     approved:true,
     active:it.active===true,
     name:it.name,
     label:it.formLabel||it.name,
     description:it.summary,
     order:it.order,
     revision:newRevision,
     updatedAt:M.stamp(now)
    });
   }
   
   // 4. Update public projections
   const publishedPages=f4AxisContent_().publish(fullContent,{contentHash:fullContent.contentHash,revision:newRevision},new Date(now).toISOString());
   x.set('publicPages/eixos-tematicos',publishedPages.index);
   for(const pg of publishedPages.pages){
    x.set('publicPages/'+pg.id,pg);
   }
   
   // 5. Clean draft
   x.set('canonicalEditorial/EIXOS_DRAFT',null);
   return {state:'PUBLISHED',revision:newRevision,contentHash:fullContent.contentHash};
  },
  AXIS_PROPOSAL_CREATE(){
   N(p.action==='PROPOSE_STRUCTURAL_CHANGE','VALIDATION_ERROR');
   const pointer=x.get('canonicalEditorial/EIXOS_CURRENT');
   N(pointer?.schemaVersion==='axis-publication-v1','PROJECTION_NOT_READY');
   N(pointer.revision===p.expectedRevision,'STALE_REVISION');
   const current=x.get('canonicalEditorial/'+pointer.contentId);
   N(current&&current.revision===p.expectedRevision,'STALE_REVISION');
   N(Array.isArray(p.items)&&p.items.length>=1&&p.items.length<=64,'VALIDATION_ERROR');
   N(typeof p.basis==='string'&&p.basis.trim().length>=10&&p.basis.trim().length<=2000,'VALIDATION_ERROR');
   const days=Number.isSafeInteger(p.days)&&p.days>=1&&p.days<=30?p.days:7;
   
   const change=f4AxisContent_().classifyChange(current.items,p.items);
   N(change.changeType==='STRUCTURAL','COMMAND_PAYLOAD_INVALID');
   
   let electorate=p.electorate;
   if(!electorate||!Array.isArray(electorate.people)||electorate.people.length===0){
    const actors=x.actor?.electorate?.people||[{personId:x.actor?.personRef?.id||x.actor?.personId||'DIRETORIA',name:x.actor?.name||'Diretoria'}];
    electorate={people:actors};
   }
   
   const propId='PROP_EIXOS_'+(pointer.revision+1)+'_'+now;
   const proposedItems=p.items.map(item=>({
    code:item.code,
    order:item.order,
    roman:item.roman,
    name:item.name,
    shortName:item.shortName,
    formLabel:item.formLabel,
    summary:item.summary,
    active:item.active===true,
    documentedUpdatedAt:item.documentedUpdatedAt||new Date(now).toISOString().slice(0,10),
    examples:Array.isArray(item.examples)?item.examples:[],
    keywords:Array.isArray(item.keywords)?item.keywords:[],
    disciplines:Array.isArray(item.disciplines)?item.disciplines:[],
    guide:{
     scope:item.guide?.scope||'',
     examples:Array.isArray(item.guide?.examples)?item.guide.examples:[],
     keywords:Array.isArray(item.guide?.keywords)?item.guide.keywords:[],
     disciplines:Array.isArray(item.guide?.disciplines)?item.guide.disciplines:[]
    },
    administrativeNotes:item.administrativeNotes||'',
    reference:item.reference||{path:'presentationPolicyReferences/'+item.code,revision:pointer.revision+1}
   }));
   
   const proposalContent={
    schemaVersion:'axis-content-v1',
    revision:pointer.revision+1,
    items:proposedItems
   };
   const contentHash=C.hash(proposalContent);
   const proposal={
    schemaVersion:'axis-proposal-v1',
    id:propId,
    expectedRevision:pointer.revision,
    targetRevision:pointer.revision+1,
    proposer:x.actor?.personRef?.id||x.actor?.personId||'DIRETORIA',
    proposerName:x.actor?.name||'Diretoria Proponente',
    title:'Reorganização Estrutural de Eixos Temáticos · Revisão '+(pointer.revision+1),
    basis:p.basis.trim(),
    changeType:'STRUCTURAL',
    details:change.details,
    days,
    createdAt:now,
    openedAt:now,
    deadline:now+days*86400000,
    rule:'ABSOLUTE_MAJORITY',
    state:'OPEN',
    electorate,
    votes:[],
    proposedItems,
    contentHash
   };
   x.set('canonicalEditorial/EIXOS_PROPOSAL_CURRENT',proposal);
   x.set('canonicalEditorial/'+propId,proposal);
   return {state:'OPEN',proposalId:propId,deadline:proposal.deadline,changeType:'STRUCTURAL',details:change.details};
  },
  AXIS_PROPOSAL_VOTE(){
   N(p.action==='PROPOSAL_VOTE','VALIDATION_ERROR');
   N(['YES','NO','ABSTAIN'].includes(p.choice),'COMMAND_PAYLOAD_INVALID');
   const proposal=x.get('canonicalEditorial/EIXOS_PROPOSAL_CURRENT');
   N(proposal&&proposal.schemaVersion==='axis-proposal-v1','PROPOSAL_NOT_FOUND');
   N(proposal.id===p.proposalId,'PROPOSAL_NOT_FOUND');
   N(proposal.state==='OPEN','VOTING_CLOSED');
   N(now<proposal.deadline,'VOTING_CLOSED');
   
   const actorId=x.actor?.personRef?.id||x.actor?.personId||p.voterId;
   N(actorId,'AUTHORIZATION_DENIED');
   const elector=proposal.electorate.people.find(e=>e.personId===actorId);
   N(elector,'NOT_ELECTOR');
   
   proposal.votes=proposal.votes.filter(v=>v.personId!==actorId);
   proposal.votes.push({
    personId:actorId,
    name:elector.name||actorId,
    choice:p.choice,
    at:now,
    reason:p.reason||''
   });
   
   const outcome=f4AxisContent_().evaluateOutcome(proposal,now);
   proposal.state=outcome;
   if(['APPROVED','REJECTED'].includes(outcome)){
    proposal.closedAt=now;
   }
   x.set('canonicalEditorial/EIXOS_PROPOSAL_CURRENT',proposal);
   x.set('canonicalEditorial/'+proposal.id,proposal);
   return {
    state:proposal.state,
    votesCount:proposal.votes.length,
    yesCount:proposal.votes.filter(v=>v.choice==='YES').length,
    noCount:proposal.votes.filter(v=>v.choice==='NO').length,
    required:Math.floor(proposal.electorate.people.length/2)+1
   };
  },
  AXIS_PROPOSAL_CLOSE(){
   N(p.action==='PROPOSAL_CLOSE','VALIDATION_ERROR');
   const proposal=x.get('canonicalEditorial/EIXOS_PROPOSAL_CURRENT');
   N(proposal&&proposal.schemaVersion==='axis-proposal-v1','PROPOSAL_NOT_FOUND');
   N(proposal.id===p.proposalId,'PROPOSAL_NOT_FOUND');
   N(proposal.state==='OPEN','PROCEDURE_STATE_INVALID');
   const outcome=f4AxisContent_().evaluateOutcome(proposal,now);
   N(outcome!=='OPEN','VOTING_STILL_OPEN');
   proposal.state=outcome;
   proposal.closedAt=now;
   x.set('canonicalEditorial/EIXOS_PROPOSAL_CURRENT',proposal);
   x.set('canonicalEditorial/'+proposal.id,proposal);
   return {state:proposal.state};
  },
  AXIS_PROPOSAL_ENACT(){
   N(p.action==='PROPOSAL_ENACT','VALIDATION_ERROR');
   const proposal=x.get('canonicalEditorial/EIXOS_PROPOSAL_CURRENT');
   N(proposal&&proposal.schemaVersion==='axis-proposal-v1','PROPOSAL_NOT_FOUND');
   N(proposal.id===p.proposalId,'PROPOSAL_NOT_FOUND');
   N(proposal.state==='APPROVED','PROCEDURE_NOT_APPROVED');
   
   const pointer=x.get('canonicalEditorial/EIXOS_CURRENT');
   N(pointer?.schemaVersion==='axis-publication-v1','PROJECTION_NOT_READY');
   N(pointer.revision===proposal.expectedRevision,'STALE_REVISION');
   
   const newRevision=pointer.revision+1;
   const newId='EIXOS_'+newRevision;
   const fullContent={
    schemaVersion:'axis-content-v1',
    id:newId,
    revision:newRevision,
    nature:'ORIENTATIVE',
    documentedUpdatedAt:new Date(now).toISOString(),
    guideReference:'Guia Oficial de Eixos Temáticos GEAPA (2026). Deliberação colegiada aprovada pela Diretoria.',
    sources:[{
     title:'Deliberação de Eixos Temáticos · '+proposal.title,
     modifiedTime:new Date(now).toISOString(),
     textSha256:proposal.contentHash
    }],
    items:proposal.proposedItems.map(it=>({
     ...it,
     reference:{path:'presentationPolicyReferences/'+it.code,revision:newRevision}
    }))
   };
   fullContent.contentHash=C.hash(fullContent);
   f4AxisContent_().validate(fullContent);
   
   // 1. Save new historical content
   x.set('canonicalEditorial/'+newId,fullContent);
   x.set('canonicalEditorial/EIXOS_REV_'+newRevision,{
    ...fullContent,
    publishedAt:M.stamp(now),
    publishedBy:x.actor?.personRef?.id||x.actor?.personId||'DIRETORIA',
    reason:proposal.basis,
    deliberationId:proposal.id
   });
   
   // 2. Update EIXOS_CURRENT pointer
   x.set('canonicalEditorial/EIXOS_CURRENT',{
    schemaVersion:'axis-publication-v1',
    contentId:newId,
    contentHash:fullContent.contentHash,
    revision:newRevision,
    publishedAt:M.stamp(now),
    publishedBy:x.actor?.personRef?.id||x.actor?.personId||'DIRETORIA',
    reason:proposal.basis,
    deliberationId:proposal.id
   });
   
   // 3. Update presentationPolicyReferences for each axis
   for(const it of fullContent.items){
    const policyPath='presentationPolicyReferences/'+it.code;
    const oldPolicy=x.get(policyPath);
    x.set(policyPath,{
     ...oldPolicy,
     id:it.code,
     code:it.code,
     usage:'THEMATIC_AXIS',
     approved:true,
     active:it.active===true,
     name:it.name,
     label:it.formLabel||it.name,
     description:it.summary,
     order:it.order,
     revision:newRevision,
     updatedAt:M.stamp(now)
    });
   }
   
   // 4. Update public projections
   const publishedPages=f4AxisContent_().publish(fullContent,{contentHash:fullContent.contentHash,revision:newRevision},new Date(now).toISOString());
   x.set('publicPages/eixos-tematicos',publishedPages.index);
   for(const pg of publishedPages.pages){
    x.set('publicPages/'+pg.id,pg);
   }
   
   // 5. Update proposal status to ENACTED and clean draft
   proposal.state='ENACTED';
   proposal.enactedAt=now;
   proposal.enactedRevision=newRevision;
   x.set('canonicalEditorial/EIXOS_PROPOSAL_CURRENT',proposal);
   x.set('canonicalEditorial/'+proposal.id,proposal);
   x.set('canonicalEditorial/EIXOS_DRAFT',null);
   return {state:'ENACTED',revision:newRevision,contentHash:fullContent.contentHash};
  },
  AXIS_PROPOSAL_ARCHIVE(){
   N(p.action==='PROPOSAL_ARCHIVE','VALIDATION_ERROR');
   const proposal=x.get('canonicalEditorial/EIXOS_PROPOSAL_CURRENT');
   N(proposal&&proposal.schemaVersion==='axis-proposal-v1','PROPOSAL_NOT_FOUND');
   N(proposal.id===p.proposalId,'PROPOSAL_NOT_FOUND');
   N(['REJECTED','INSUFFICIENT_MANIFESTATIONS'].includes(proposal.state),'PROCEDURE_STATE_INVALID');
   proposal.state='ARCHIVED';
   proposal.archivedAt=now;
   x.set('canonicalEditorial/EIXOS_PROPOSAL_CURRENT',null);
   x.set('canonicalEditorial/'+proposal.id,proposal);
   return {state:'ARCHIVED'};
  }
 };
}
function f4AxisContentCompat_(options){
 const C=f4Core_(),N=C.need,F=f4Firestore_(),ports=options.ports;
 const db=F.connect(options.config);
 function read(params){
  C.exact(params,[]);
  return f4AxisContentRead_(options);
 }
 function prepare(input){
  C.exact(input,['operationId','route','payload']);
  N(input.route==='/admin/eixos-tematicos/salvar','VALIDATION_ERROR');
  const p=input.payload;
  N(['DRAFT_SAVE','PUBLISH','DISCARD_DRAFT','PROPOSE_STRUCTURAL_CHANGE','PROPOSAL_VOTE','PROPOSAL_CLOSE','PROPOSAL_ENACT','PROPOSAL_ARCHIVE'].includes(p.action),'VALIDATION_ERROR');
  const auth=ports.readAuthority(['activityAttendanceRegistry/current'],false,'ACTIVITY_BOARD_READ');
  ports.recheckAuthority(auth);
  
  if(p.action==='DISCARD_DRAFT'){
   C.exact(p,['action']);
   const commandType='ACT.AXIS_CONTENT_SAVE';
   return ports.prepare({operationId:input.operationId,commandType,payload:{action:'DISCARD_DRAFT'}});
  }
  
  if(p.action==='DRAFT_SAVE'){
   C.exact(p,['action','items','basis','expectedRevision']);
   N(Array.isArray(p.items)&&p.items.length>=1&&p.items.length<=64,'VALIDATION_ERROR');
   N(typeof p.basis==='string'&&p.basis.trim()&&p.basis.length<=2000,'VALIDATION_ERROR');
   N(Number.isSafeInteger(p.expectedRevision)&&p.expectedRevision>0,'VALIDATION_ERROR');
   
   const pointer=db.get('canonicalEditorial/EIXOS_CURRENT');
   N(pointer?.revision===p.expectedRevision,'STALE_REVISION');
   const current=db.get('canonicalEditorial/'+pointer.contentId);
   N(current&&current.revision===p.expectedRevision,'STALE_REVISION');
   
   const change=f4AxisContent_().classifyChange(current.items,p.items);
   const commandType='ACT.AXIS_CONTENT_SAVE';
   return ports.prepare({operationId:input.operationId,commandType,payload:{action:'DRAFT_SAVE',items:p.items,basis:p.basis.trim(),changeType:change.changeType,expectedRevision:p.expectedRevision}});
  }
  
  if(p.action==='PUBLISH'){
   C.exact(p,['action','basis','expectedRevision','contentHash']);
   N(typeof p.basis==='string'&&p.basis.trim()&&p.basis.length<=2000,'VALIDATION_ERROR');
   N(Number.isSafeInteger(p.expectedRevision)&&p.expectedRevision>0,'VALIDATION_ERROR');
   N(typeof p.contentHash==='string'&&/^[a-f0-9]{64}$/.test(p.contentHash),'VALIDATION_ERROR');
   
   const pointer=db.get('canonicalEditorial/EIXOS_CURRENT');
   N(pointer?.revision===p.expectedRevision,'STALE_REVISION');
   const draft=db.get('canonicalEditorial/EIXOS_DRAFT');
   N(draft&&draft.schemaVersion==='axis-content-draft-v1'&&draft.expectedRevision===p.expectedRevision,'STALE_REVISION','DRAFT_REQUIRED');
   N(draft.contentHash===p.contentHash,'STALE_REVISION','DRAFT_HASH_MISMATCH');
   
   const commandType='ACT.AXIS_CONTENT_PUBLISH';
   return ports.prepare({operationId:input.operationId,commandType,payload:{action:'PUBLISH',basis:p.basis.trim(),expectedRevision:p.expectedRevision,contentHash:p.contentHash}});
  }
  
  if(p.action==='PROPOSE_STRUCTURAL_CHANGE'){
   C.exact(p,['action','items','basis','expectedRevision','days']);
   N(Array.isArray(p.items)&&p.items.length>=1&&p.items.length<=64,'VALIDATION_ERROR');
   N(typeof p.basis==='string'&&p.basis.trim().length>=10&&p.basis.length<=2000,'VALIDATION_ERROR');
   N(Number.isSafeInteger(p.expectedRevision)&&p.expectedRevision>0,'VALIDATION_ERROR');
   N(Number.isSafeInteger(p.days)&&p.days>=1&&p.days<=30,'VALIDATION_ERROR');
   const commandType='ACT.AXIS_PROPOSAL_CREATE';
   return ports.prepare({operationId:input.operationId,commandType,payload:{action:'PROPOSE_STRUCTURAL_CHANGE',items:p.items,basis:p.basis.trim(),expectedRevision:p.expectedRevision,days:p.days}});
  }
  
  if(p.action==='PROPOSAL_VOTE'){
   C.exact(p,['action','proposalId','choice']);
   N(typeof p.proposalId==='string'&&p.proposalId.length>0,'VALIDATION_ERROR');
   N(['YES','NO','ABSTAIN'].includes(p.choice),'VALIDATION_ERROR');
   const commandType='ACT.AXIS_PROPOSAL_VOTE';
   return ports.prepare({operationId:input.operationId,commandType,payload:{action:'PROPOSAL_VOTE',proposalId:p.proposalId,choice:p.choice}});
  }
  
  if(p.action==='PROPOSAL_CLOSE'){
   C.exact(p,['action','proposalId']);
   N(typeof p.proposalId==='string'&&p.proposalId.length>0,'VALIDATION_ERROR');
   const commandType='ACT.AXIS_PROPOSAL_CLOSE';
   return ports.prepare({operationId:input.operationId,commandType,payload:{action:'PROPOSAL_CLOSE',proposalId:p.proposalId}});
  }
  
  if(p.action==='PROPOSAL_ENACT'){
   C.exact(p,['action','proposalId']);
   N(typeof p.proposalId==='string'&&p.proposalId.length>0,'VALIDATION_ERROR');
   const commandType='ACT.AXIS_PROPOSAL_ENACT';
   return ports.prepare({operationId:input.operationId,commandType,payload:{action:'PROPOSAL_ENACT',proposalId:p.proposalId}});
  }
  
  if(p.action==='PROPOSAL_ARCHIVE'){
   C.exact(p,['action','proposalId']);
   N(typeof p.proposalId==='string'&&p.proposalId.length>0,'VALIDATION_ERROR');
   const commandType='ACT.AXIS_PROPOSAL_ARCHIVE';
   return ports.prepare({operationId:input.operationId,commandType,payload:{action:'PROPOSAL_ARCHIVE',proposalId:p.proposalId}});
  }
  N(false,'VALIDATION_ERROR');
 }
 return {read,prepare};
}
