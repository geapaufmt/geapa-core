// Derived documentary index. It never changes normative authority or public publication.
function f4InstitutionalNorms_(){
 const C=f4Core_(),N=f4MemberAuthzContracts_().need,M=f4InstitutionalDirectoryModel_();
 const field=(r,k)=>r.fields.find(f=>f.label===k)?.value||'';
 function index(sections,get,now){
  const records=Object.entries(sections).flatMap(([section,v])=>{M.validate(v);return v.records.filter(r=>r.visibility==='BOARD').map(r=>({...r,section}));});
  const docs=records.filter(r=>r.section==='norms'&&r.kind==='DOCUMENTOS_NORMATIVOS'),byId=new Map(docs.map(r=>[r.id,r])),all=new Map(records.map(r=>[r.id,r]));
  const regDocs=docs.filter(r=>field(r,'TIPO_DOCUMENTO')==='REGIMENTO'&&field(r,'TITULO_COMPLETO').length>10);
  const regCanonicalTitles=new Set(regDocs.filter(r=>r.canonical?.path?.startsWith('institutionalNormVersions/')).map(r=>field(r,'TITULO_COMPLETO')));
  const versions=docs.map(r=>{const versionId=r.canonical?.path?.startsWith('institutionalNormVersions/')?r.canonical.path.slice('institutionalNormVersions/'.length):null,v=versionId?get(r.canonical.path):null,a=v?.approvalRef?get('institutionalNormApprovals/'+v.approvalRef):null;
   const resolved=versionId&&typeof f4InstitutionalNormManagement_==='function'?f4InstitutionalNormManagement_().resolveVersionStatus(get,versionId,now):null;
   const isCurrent=resolved?.managedByInstrument?resolved.isCurrent:(!!v&&v.status==='CURRENT'&&a?.active===true&&a.normId===v.id&&a.version===v.version&&a.immutableVersionRef===v.immutableVersionRef&&/^\d{4}-\d{2}-\d{2}$/.test(v.effectiveFrom)&&Date.parse(v.effectiveFrom+'T00:00:00Z')<=now);
   // Only already public, canonical source references are exposed as public links.
   const rawUrl=v?.publicUrl||v?.pdfUrl||'';
   const files=(v?.provenance?.readAccess==='PUBLIC'||v?.schemaVersion==='institutional-norm-version-v2')&&/^https:\/\/[A-Za-z0-9.-]+\//.test(rawUrl)?[{url:rawUrl,label:'Arquivo canônico',reference:v.versionId||v.id||r.id}]:[];
   const isRegGroup=field(r,'TIPO_DOCUMENTO')==='REGIMENTO'&&regCanonicalTitles.has(field(r,'TITULO_COMPLETO'));
   const instrumentId=v?.instrumentId||(isRegGroup?'REGIMENTO_GEAPA':'INSTR_'+r.id);
   return {id:r.id,instrumentId,title:r.title,description:field(r,'ASSUNTO_MACRO'),version:v?.version||field(r,'VERSAO'),editorialRevision:v?.editorialRevision||1,documentaryStatus:r.status,current:isCurrent,superseded:!!resolved?.superseded,validityState:resolved?.validityState||(isCurrent?'VIGENTE':'HISTORICA'),effectiveFrom:isCurrent?v.effectiveFrom:null,approvedOn:v?.approvedOn||null,publishedAt:v?.publishedAt||null,files,recordId:r.id};});
  const versionMap=new Map(versions.map(v=>[v.id,v])),relations=[];
  function targets(r){
   const direct=['DOC_ID','DOC_ALVO','DOCUMENTO_RELACIONADO_ID'].map(k=>({key:k,value:field(r,k)})).filter(x=>x.value);
   const base=field(r,'BASE_LEGAL'),device=field(r,'DISPOSITIVO_ID');
   if(base)direct.push({key:'BASE_LEGAL',value:base});if(device)direct.push({key:'DISPOSITIVO_ID',value:device});
   return direct.flatMap(x=>x.value.split(/[;,]/).map(value=>({key:x.key,value:value.trim()}))).filter(x=>x.value).flatMap(x=>{if(byId.has(x.value))return [{versionId:x.value,evidence:x.key+' = '+x.value}];const linked=all.get(x.value),doc=linked&&field(linked,'DOC_ID');return linked?.kind==='DISPOSITIVOS_NORMATIVOS'&&byId.has(doc)?[{versionId:doc,evidence:x.key+' = '+x.value+' → DOC_ID = '+doc}]:[];});
  }
  for(const r of records){let links=r.kind==='DOCUMENTOS_NORMATIVOS'?[{versionId:r.id,evidence:'Identidade documental DOC_ID'}]:targets(r);links=links.filter((x,i,a)=>a.findIndex(y=>y.versionId===x.versionId)===i);
   const explicit=field(r,'DOC_ID')||field(r,'DOC_ALVO');if(explicit&&!byId.has(explicit))links=[];
   const group=r.section==='parameters'?'parameters':r.section==='governance'?'governance':r.kind==='DOCUMENTOS_NORMATIVOS'?'versions':r.kind==='DISPOSITIVOS_NORMATIVOS'?'provisions':r.kind==='PROPOSTAS_E_EMENDAS'?'proposals':field(r,'CATEGORIA')==='FAQ'?'faq':'explanations';
   relations.push({section:r.section,recordId:r.id,group,links:links.map(x=>({...x,instrumentId:versionMap.get(x.versionId).instrumentId,historical:versionMap.get(x.versionId).documentaryStatus==='SUBSTITUIDO'||versionMap.get(x.versionId).superseded===true,current:versionMap.get(x.versionId).current})),reviewRequired:!links.length||group==='faq'||r.issues.length>0});
  }
  const instruments=[...new Set(versions.map(v=>v.instrumentId))].map(id=>{const rows=versions.filter(v=>v.instrumentId===id);return {id,title:id==='REGIMENTO_GEAPA'?'Regimento Interno do GEAPA':rows[0].title,description:rows[0].description,versionIds:rows.map(v=>v.id),currentVersionIds:rows.filter(v=>v.current).map(v=>v.id)};});
  return {schemaVersion:'institutional-norm-index-v1',sourceHash:C.hash(Object.entries(sections).map(([k,v])=>({section:k,revision:v.revision,hash:C.hash(v)}))),instruments,versions,relations};
 }
 function eligible(r){return r.visibility==='BOARD'&&!r.canonical&&((r.kind==='PROPOSTAS_E_EMENDAS'&&['RASCUNHO','EM_PROPOSTA'].includes(r.status))||r.kind==='PORTAL_GEAPA'||(r.kind==='Ata / deliberação'&&['RASCUNHO','EM_REDACAO'].includes(r.status)&&!field(r,'DOCUMENTO_RELACIONADO_ID')&&!['APROVADA','APROVADO'].includes(field(r,'RESULTADO'))));}
 function overlay(v,section){if(!v)return {schemaVersion:'institutional-presentation-v1',section,revision:0,entries:[]};C.exact(v,['schemaVersion','section','revision','entries']);N(v.schemaVersion==='institutional-presentation-v1'&&v.section===section&&['norms','governance'].includes(section)&&C.rev(v.revision)&&Array.isArray(v.entries)&&v.entries.length<=150,'SCHEMA_INVALID');N(new Set(v.entries.map(e=>e.recordId)).size===v.entries.length,'SCHEMA_INVALID');for(const e of v.entries){C.exact(e,['recordId','hidden','reason','actorPersonId','at','operationId']);N(C.id(e.recordId)&&typeof e.hidden==='boolean'&&typeof e.reason==='string'&&e.reason.length>=10&&e.reason.length<=1000&&C.id(e.actorPersonId)&&C.op(e.operationId)&&Number.isSafeInteger(e.at),'SCHEMA_INVALID');}return v;}
 return {index,field,eligible,overlay};
}

function f4InstitutionalNormRead_(options,params){
 const C=f4Core_(),N=f4MemberAuthzContracts_().need,M=f4InstitutionalDirectoryModel_(),I=f4InstitutionalNorms_();
 C.exact(params,['section','view','instrument','query','visibility','page',...(Object.hasOwn(params,'governanceQuery')?['governanceQuery']:[])]);N(['norms','governance'].includes(params.section)&&params.view==='instruments'&&typeof params.instrument==='string'&&params.instrument.length<=80&&typeof params.query==='string'&&params.query.length<=80&&['VISIBLE','HIDDEN','ALL'].includes(params.visibility)&&Number.isInteger(params.page)&&params.page>=1&&params.page<=50,'COMMAND_PAYLOAD_INVALID');
 return f4Firestore_().connect(options.config).transaction(tx=>{
  const get=p=>tx.get(p).data(),now=(options.clock||Date.now)(),control=get('institutionalDirectoryControl/current');N(control?.enabled===true&&control.schemaVersion==='institutional-directory-control-v1','FEATURE_DISABLED');
  let governanceQuery={query:params.query,meetingType:'',boardId:'',state:'',from:'',to:'',normVersionId:'',page:1};if(params.governanceQuery){N(typeof params.governanceQuery==='string'&&params.governanceQuery.length<1500,'COMMAND_PAYLOAD_INVALID');try{governanceQuery=JSON.parse(params.governanceQuery);}catch(e){N(false,'COMMAND_PAYLOAD_INVALID');}}
  const resolve=s=>f4InstitutionalPolicies_(get,options.identity,now,control.policyIds,'INSTITUTIONAL_DIRECTORY_READ','institutionalDirectory/'+s);
  let auth;
  try{auth=resolve(params.section);N(auth.mask.includes('summary')&&auth.mask.includes('fields'),'AUTHORIZATION_DENIED');}
  catch(e){
   // PERM-02: Allow an advisor with an active assigned common-minute draft grant to read ONLY
   // their assigned minute(s) via the normal governance route WITHOUT granting general directory access.
   if(!(params.section==='governance'&&get('institutionalGovernanceControl/current')?.delegatedGrantsEnabled===true&&['AUTHORIZATION_DENIED','M13_AUTHZ_DENIED','ACCESS_REVOKED'].includes(e.code)))throw e;
   const gov=f4InstitutionalGovernance_().read(get,{...options,clock:()=>now,governanceQuery});
   N(gov?.delegatedMinuteView===true&&Array.isArray(gov.records)&&gov.records.length>0,'AUTHORIZATION_DENIED');
   const minValidUntil=Math.min(options.identity.expiresAt,now+60000,...gov.records.map(r=>r.delegatedReadOnlyGrant?.expiresAt||now+60000));
   return {ok:true,data:{schemaVersion:'institutional-instruments-view-v1',section:'governance',index:{schemaVersion:'institutional-norm-index-v1',sourceHash:'',instruments:[],versions:[]},instrument:'',items:[],total:0,page:1,pages:1,hiddenCount:0,unavailableSections:['governance','norms'],revision:0,validUntil:minValidUntil,publicationEnabled:false,delegatedMinuteOnly:true,governance:gov}};
  }
  const sections={},masks={},auths=[auth],unavailable=[];
  for(const s of params.section==='norms'?['norms','parameters','governance']:['governance','norms']){let a;try{a=s===params.section?auth:resolve(s);N(a.mask.includes('summary')&&a.mask.includes('fields'),'AUTHORIZATION_DENIED');}catch(e){if(e.code==='AUTHORIZATION_DENIED'){unavailable.push(s);continue;}throw e;}const v=get('institutionalDirectory/'+s);if(!v){if(s===params.section)N(false,'PROJECTION_NOT_READY');unavailable.push(s);continue;}M.validate(v);sections[s]=v;masks[s]=a.mask;auths.push(a);}
  const idx=I.index(sections,get,now),visibility={};for(const s of Object.keys(sections))if(['norms','governance'].includes(s))visibility[s]=I.overlay(get('institutionalPresentation/'+s),s);
  const histories={};for(const s of Object.keys(visibility)){const h=get('institutionalPresentationHistory/'+s);N(!h||(h.schemaVersion==='institutional-presentation-history-v1'&&Array.isArray(h.events)&&h.events.length<=500),'SCHEMA_INVALID');histories[s]=h?.events||[];}
  const actions={};for(const s of Object.keys(visibility)){actions[s]=[];try{const a=f4InstitutionalVisibilityCommands_().control(get,options.config,options.identity,now,true,s,true);actions[s]=sections[s].records.filter(r=>I.eligible(r)&&a.c.recordIds[s]?.includes(r.id)&&a.auth.mask.includes('presentation')).map(r=>r.id);}catch(e){if(!['AUTHORIZATION_DENIED','ACCESS_REVOKED','PILOT_DISABLED','FEATURE_DISABLED','M13_AUTHZ_DENIED'].includes(e.code))throw e;}}
  const normalize=s=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
  let rows=Object.entries(sections).flatMap(([s,v])=>M.dto(v,masks[s]).map(r=>{const rel=idx.relations.find(x=>x.section===s&&x.recordId===r.id),presentation=I.eligible(v.records.find(x=>x.id===r.id))?(visibility[s]?.entries.find(e=>e.recordId===r.id)||null):null;return {...r,...(s==='parameters'&&masks[s].includes('canonical')?{parameterEvidence:f4InstitutionalParameterEvidence_(r,get,rel.links)}:{}),section:s,relation:rel,presentation,presentationHistory:(histories[s]||[]).filter(e=>e.recordId===r.id),canChangePresentation:actions[s]?.includes(r.id)||false,sourceRevision:v.revision,presentationRevision:visibility[s]?.revision||0};}));
  if(params.section==='governance')rows=rows.filter(r=>r.section==='governance');
  else if(params.instrument==='UNRESOLVED')rows=rows.filter(r=>!r.relation.links.length);else if(params.instrument)rows=rows.filter(r=>r.relation.links.some(l=>l.instrumentId===params.instrument));
  const hiddenCount=rows.filter(r=>r.presentation?.hidden===true).length;
  rows=rows.filter(r=>params.visibility==='ALL'||(params.visibility==='HIDDEN')===(r.presentation?.hidden===true)).filter(r=>!params.query||normalize(r.id+' '+r.title+' '+r.fields.map(f=>f.value).join(' ')).includes(normalize(params.query)));
  if(params.section==='norms'&&sections.governance){const gv=f4InstitutionalGovernance_().read(get,{...options,clock:()=>now});for(const row of rows){const target=sections.norms.records.find(n=>n.id===row.id)?.canonical?.path;if(!target?.startsWith('institutionalNormVersions/'))continue;const versionId=target.slice('institutionalNormVersions/'.length);row.documentaryProofs=gv.documentManagement.targets.filter(r=>r.relations.some(l=>l.normVersionId===versionId));row.normFileRecord=gv.documentManagement.normFiles.find(r=>r.normativeFiles.norm.id===versionId)||null;row.documentManagement={revision:gv.revision,norm:gv.normativeVersions.find(n=>n.id===versionId)||null,canManageNormFiles:gv.documentManagement.canManageNormFiles,canVerifyLinks:gv.documentManagement.canVerifyLinks,documentFilesEnabled:gv.documentFilesEnabled};}}
  const order=['versions','provisions','proposals','faq','explanations','parameters','governance'];rows.sort((a,b)=>order.indexOf(a.relation.group)-order.indexOf(b.relation.group)||(a.relation.group==='versions'?Number(b.relation.links.some(l=>l.current))-Number(a.relation.links.some(l=>l.current)):0)||a.id.localeCompare(b.id));
  // Do not expose relationships/contents from sections without a read policy or fields mask.
  const safeIndex={...idx,relations:undefined};delete safeIndex.relations;
  const normManagement=params.section==='norms'&&typeof f4InstitutionalNormManagement_==='function'?f4InstitutionalNormManagement_().readView(get,options,now):null;
  return {ok:true,data:{schemaVersion:'institutional-instruments-view-v1',section:params.section,index:safeIndex,instrument:params.instrument,items:params.section==='norms'&&!params.instrument?[]:rows.slice((params.page-1)*40,params.page*40),total:rows.length,page:params.page,pages:Math.max(1,Math.ceil(rows.length/40)),hiddenCount,unavailableSections:unavailable,revision:sections[params.section].revision,validUntil:Math.min(...auths.map(a=>a.validUntil)),publicationEnabled:false,...(normManagement?{normManagement}:{}),...(params.section==='governance'?{governance:f4InstitutionalGovernance_().read(get,{...options,clock:()=>now,governanceQuery})}:{})}};
 });
}

