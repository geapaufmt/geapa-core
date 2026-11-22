const {test}=require('node:test'),a=require('node:assert/strict'),fs=require('fs'),vm=require('vm'),path=require('path'),{createDomain}=require('../src/domain.cjs');

function setup(){
 const d=createDomain(()=>{throw Error('UNEXPECTED_EXTERNAL_IO')});
 vm.runInContext(fs.readFileSync(path.resolve(__dirname,'../../../activities/v2/199_act_axis_content.gs'),'utf8'),d.context);
 const run=(fn,x)=>JSON.parse(d.run(fn,x));
 return {d,run};
}

function fixture(n=8){
 return {
  schemaVersion:'axis-content-v1',
  id:'EIXOS_20261102',
  revision:1,
  nature:'ORIENTATIVE',
  documentedUpdatedAt:'2026-04-12T13:08:04-04:00',
  guideReference:'Orientative synthetic source',
  sources:[{title:'Synthetic guide',modifiedTime:'2026-01-01T00:00:00Z',textSha256:'a'.repeat(64)}],
  items:Array.from({length:n},(_,i)=>({
   code:'EIXO_0'+(i+1),
   order:i+1,
   roman:['I','II','III','IV','V','VI','VII','VIII','IX','X'][i]||String(i+1),
   name:'Eixo '+ (i+1),
   shortName:'Eixo '+ (i+1),
   formLabel:(i+1)+' - Eixo '+ (i+1),
   summary:'Resumo do eixo '+(i+1),
   active:true,
   documentedUpdatedAt:'2026-04-12T13:08:04-04:00',
   examples:['Exemplo 1','Exemplo 2'],
   keywords:['palavra1','palavra2'],
   disciplines:['Disciplina 1'],
   guide:{scope:'Escopo orientativo completo do eixo '+(i+1),examples:['Exemplo guia'],keywords:['palavra guia'],disciplines:['Disciplina guia']},
   administrativeNotes:'NOTA_INTERNA_ADMINISTRATIVA_'+(i+1),
   reference:{path:'presentationPolicyReferences/EIXO_0'+(i+1),revision:1}
  }))
 };
}

test('draft save records valid draft with change classification and hash', ()=>{
 const {run}=setup();
 const current=fixture(8);
 const signedCurrent=run('v=>({...v,contentHash:f4Core_().hash(v)})',current);
 
 const fn=`x=>{
  const store=new Map();
  store.set('canonicalEditorial/EIXOS_CURRENT',{schemaVersion:'axis-publication-v1',contentId:x.current.id,contentHash:x.current.contentHash,revision:x.current.revision});
  store.set('canonicalEditorial/'+x.current.id,x.current);
  
  const env={
   now:1000,
   actor:{personId:'ADMIN_01'},
   p:{action:'DRAFT_SAVE',expectedRevision:1,basis:'Ajuste editorial dos temas',items:x.items},
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  const res=f4AxisContentCommands_(env).AXIS_CONTENT_SAVE();
  return {res,draft:store.get('canonicalEditorial/EIXOS_DRAFT')};
 }`;
 
 // 1. Editorial change
 const modifiedItems=JSON.parse(JSON.stringify(current.items));
 modifiedItems[0].summary='Resumo temático com foco em solo e nutrição avançada';
 const r1=run(fn,{current:signedCurrent,items:modifiedItems});
 a.equal(r1.res.state,'DRAFT_SAVED');
 a.equal(r1.res.changeType,'EDITORIAL');
 a.equal(r1.draft.schemaVersion,'axis-content-draft-v1');
 a.equal(r1.draft.expectedRevision,1);
 
 // 2. Structural change: add 9th axis
 const items9=[...current.items,{
  code:'EIXO_09',order:9,roman:'IX',name:'Inteligência Artificial na Agricultura',
  shortName:'IA Agro',formLabel:'IX - IA Agro',summary:'Resumo de IA no campo',active:true,
  documentedUpdatedAt:'2026-11-22',examples:['Modelagem'],keywords:['visão computacional'],
  disciplines:['Computação'],guide:{scope:'Escopo de IA',examples:['Drones'],keywords:['sensores'],disciplines:['Engenharia']},
  administrativeNotes:'Novo eixo proposto',reference:{path:'presentationPolicyReferences/EIXO_09',revision:1}
 }];
 const r2=run(fn,{current:signedCurrent,items:items9});
 a.equal(r2.res.changeType,'STRUCTURAL');
 a.equal(r2.draft.items.length,9);
 
 // 3. Structural change: alter name of axis 1
 const itemsName=JSON.parse(JSON.stringify(current.items));
 itemsName[0].name='Solo e Nutrição Avançada';
 const r3=run(fn,{current:signedCurrent,items:itemsName});
 a.equal(r3.res.changeType,'STRUCTURAL');
 a(r3.draft.details.some(d=>d.includes('NOME_ALTERADO_EIXO_01')));
});

test('draft discard removes pending draft without affecting published content',()=>{
 const {run}=setup();
 const fn=`()=>{
  const store=new Map();
  store.set('canonicalEditorial/EIXOS_DRAFT',{schemaVersion:'axis-content-draft-v1',id:'EIXOS_DRAFT'});
  const env={
   p:{action:'DISCARD_DRAFT'},
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);}
  };
  const res=f4AxisContentCommands_(env).AXIS_CONTENT_SAVE();
  return {res,hasDraft:store.has('canonicalEditorial/EIXOS_DRAFT')};
 }`;
 const r=run(fn,{});
 a.equal(r.res.state,'DISCARDED');
 a.equal(r.hasDraft,false);
});

test('editorial publish increments revision, updates policies and public projections directly without deliberation',()=>{
 const {run}=setup();
 const current=fixture(8);
 const signedCurrent=run('v=>({...v,contentHash:f4Core_().hash(v)})',current);
 
 const fn=`x=>{
  const store=new Map();
  store.set('canonicalEditorial/EIXOS_CURRENT',{schemaVersion:'axis-publication-v1',contentId:x.current.id,contentHash:x.current.contentHash,revision:1});
  store.set('canonicalEditorial/'+x.current.id,x.current);
  for(const it of x.current.items){
   store.set(it.reference.path,{id:it.code,code:it.code,usage:'THEMATIC_AXIS',approved:true,active:true,name:it.name,label:it.formLabel,description:it.summary,order:it.order,revision:1});
  }
  
  // Editorial change: update description, examples, keywords of Eixo 1
  const draftItems=x.current.items.map(it=>({...it}));
  draftItems[0].summary='Resumo atualizado editorialmente com maior detalhamento agronômico.';
  draftItems[0].examples=['Solo degradado','Recuperação com bioinsumos'];
  
  const draftContent={schemaVersion:'axis-content-v1',id:'EIXOS_2',revision:2,nature:'ORIENTATIVE',documentedUpdatedAt:'2026-11-22T00:00:00Z',guideReference:'Guia 2026',sources:x.current.sources,items:draftItems};
  const draftHash=f4Core_().hash(draftContent);
  store.set('canonicalEditorial/EIXOS_DRAFT',{
   schemaVersion:'axis-content-draft-v1',
   id:'EIXOS_DRAFT',
   expectedRevision:1,
   contentHash:draftHash,
   documentedUpdatedAt:'2026-11-22T00:00:00Z',
   items:draftItems
  });
  
  const env={
   now:2000,
   actor:{personId:'DIRETORIA_01'},
   p:{action:'PUBLISH',expectedRevision:1,contentHash:draftHash,basis:'Ajuste editorial da descrição e exemplos do eixo 1'},
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  
  const res=f4AxisContentCommands_(env).AXIS_CONTENT_PUBLISH();
  return {
   res,
   pointer:store.get('canonicalEditorial/EIXOS_CURRENT'),
   hasDraft:store.has('canonicalEditorial/EIXOS_DRAFT'),
   policyEixo1:store.get('presentationPolicyReferences/EIXO_01'),
   publicIndex:store.get('publicPages/eixos-tematicos'),
   newRevisionRecord:store.get('canonicalEditorial/EIXOS_REV_2')
  };
 }`;
 
 const r=run(fn,{current:signedCurrent});
 a.equal(r.res.state,'PUBLISHED');
 a.equal(r.res.revision,2);
 a.equal(r.pointer.revision,2);
 a.equal(r.hasDraft,false);
 a.equal(r.policyEixo1.description,'Resumo atualizado editorialmente com maior detalhamento agronômico.');
 a.equal(r.publicIndex.sections.length,8);
 a.equal(r.newRevisionRecord.revision,2);
});

test('structural change direct publish is rejected with DELIBERATION_REQUIRED',()=>{
 const {run}=setup();
 const current=fixture(8);
 const signedCurrent=run('v=>({...v,contentHash:f4Core_().hash(v)})',current);
 
 const fn=`x=>{
  const store=new Map();
  store.set('canonicalEditorial/EIXOS_CURRENT',{schemaVersion:'axis-publication-v1',contentId:x.current.id,contentHash:x.current.contentHash,revision:1});
  store.set('canonicalEditorial/'+x.current.id,x.current);
  
  // Structural change: deactivating an axis
  const draftItems=x.current.items.map(it=>({...it}));
  draftItems[0].active=false;
  
  const draftContent={schemaVersion:'axis-content-v1',id:'EIXOS_2',revision:2,nature:'ORIENTATIVE',documentedUpdatedAt:'2026-11-22T00:00:00Z',guideReference:'Guia 2026',sources:x.current.sources,items:draftItems};
  const draftHash=f4Core_().hash(draftContent);
  store.set('canonicalEditorial/EIXOS_DRAFT',{
   schemaVersion:'axis-content-draft-v1',
   id:'EIXOS_DRAFT',
   expectedRevision:1,
   contentHash:draftHash,
   documentedUpdatedAt:'2026-11-22T00:00:00Z',
   items:draftItems
  });
  
  const env={
   now:2000,
   actor:{personId:'DIRETORIA_01'},
   p:{action:'PUBLISH',expectedRevision:1,contentHash:draftHash,basis:'Tentativa de publicação direta sem deliberação'},
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  
  return f4AxisContentCommands_(env).AXIS_CONTENT_PUBLISH();
 }`;
 
 a.throws(()=>run(fn,{current:signedCurrent}),/ELECTRONIC_FORMALIZATION_REQUIRED/);
});

test('structural proposal deliberation: approved by absolute majority enacts new version',()=>{
 const {run}=setup();
 const current=fixture(8);
 const signedCurrent=run('v=>({...v,contentHash:f4Core_().hash(v)})',current);
 
 const fn=`x=>{
  const store=new Map();
  store.set('canonicalEditorial/EIXOS_CURRENT',{schemaVersion:'axis-publication-v1',contentId:x.current.id,contentHash:x.current.contentHash,revision:1});
  store.set('canonicalEditorial/'+x.current.id,x.current);
  for(const it of x.current.items){
   store.set(it.reference.path,{id:it.code,code:it.code,usage:'THEMATIC_AXIS',approved:true,active:true,name:it.name,label:it.formLabel,description:it.summary,order:it.order,revision:1});
  }
  
  // 5 directors on board
  const electorate={
   people:[
    {personId:'DIR_01',name:'Diretor Presidente'},
    {personId:'DIR_02',name:'Diretora Secretária'},
    {personId:'DIR_03',name:'Diretor Financeiro'},
    {personId:'DIR_04',name:'Diretor Técnico'},
    {personId:'DIR_05',name:'Diretor de Comunicação'}
   ]
  };
  
  // Propose adding 9th axis and deactivating 1st axis
  const propItems=x.current.items.map(it=>({...it}));
  propItems[0].active=false;
  propItems.push({
   code:'EIXO_09',order:9,roman:'IX',name:'Biotecnologia e Genômica',shortName:'Biotec',formLabel:'IX - Biotec',
   summary:'Aplicações biotecnológicas',active:true,documentedUpdatedAt:'2026-11-22',
   examples:['PCR'],keywords:['crispr'],disciplines:['Genética'],
   guide:{scope:'Escopo Biotec',examples:['Edição gênica'],keywords:['transgênicos'],disciplines:['Biotecnologia']},
   administrativeNotes:'Novo eixo aprovado',reference:{path:'presentationPolicyReferences/EIXO_09',revision:1}
  });
  
  const envCreate={
   now:1000,
   actor:{personId:'DIR_01',name:'Diretor Presidente'},
   p:{
    action:'PROPOSE_STRUCTURAL_CHANGE',
    expectedRevision:1,
    items:propItems,
    basis:'Proposta formal para inserção do Eixo IX e desativação do Eixo I',
    days:7,
    electorate
   },
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  
  const created=f4AxisContentCommands_(envCreate).AXIS_PROPOSAL_CREATE();
  const proposalId=created.proposalId;
  const initialPropState=store.get('canonicalEditorial/EIXOS_PROPOSAL_CURRENT')?.state;
  
  // Vote 1: DIR_01 votes YES -> 1/3 (still OPEN)
  const envV1={
   now:2000,
   actor:{personId:'DIR_01'},
   p:{action:'PROPOSAL_VOTE',proposalId,choice:'YES'},
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  const v1=f4AxisContentCommands_(envV1).AXIS_PROPOSAL_VOTE();
  
  // Vote 2: DIR_02 votes YES -> 2/3 (still OPEN)
  const envV2={
   now:3000,
   actor:{personId:'DIR_02'},
   p:{action:'PROPOSAL_VOTE',proposalId,choice:'YES'},
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  const v2=f4AxisContentCommands_(envV2).AXIS_PROPOSAL_VOTE();
  
  // Vote 3: DIR_03 votes YES -> 3/3 (reaching absolute majority: Math.floor(5/2) + 1 = 3 -> APPROVED!)
  const envV3={
   now:4000,
   actor:{personId:'DIR_03'},
   p:{action:'PROPOSAL_VOTE',proposalId,choice:'YES'},
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  const v3=f4AxisContentCommands_(envV3).AXIS_PROPOSAL_VOTE();
  
  // Enact proposal
  const envEnact={
   now:5000,
   actor:{personId:'DIR_01'},
   p:{action:'PROPOSAL_ENACT',proposalId},
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  const enacted=f4AxisContentCommands_(envEnact).AXIS_PROPOSAL_ENACT();
  
  return {
   created,
   initialState:initialPropState,
   v1State:v1.state,
   v2State:v2.state,
   v3State:v3.state,
   enacted,
   pointer:store.get('canonicalEditorial/EIXOS_CURRENT'),
   policyEixo1:store.get('presentationPolicyReferences/EIXO_01'),
   policyEixo9:store.get('presentationPolicyReferences/EIXO_09'),
   publicIndex:store.get('publicPages/eixos-tematicos')
  };
 }`;
 
 const r=run(fn,{current:signedCurrent});
 a.equal(r.created.state,'OPEN');
 a.equal(r.initialState,'OPEN');
 a.equal(r.v1State,'OPEN');
 a.equal(r.v2State,'OPEN');
 a.equal(r.v3State,'APPROVED'); // Absolute majority reached!
 a.equal(r.enacted.state,'ENACTED');
 a.equal(r.enacted.revision,2);
 a.equal(r.pointer.revision,2);
 a.equal(r.policyEixo1.active,false);
 a.equal(r.policyEixo9.active,true);
 a.equal(r.policyEixo9.revision,2);
 a.equal(r.publicIndex.sections.length,9);
});

test('structural proposal deliberation: rejected when majority votes NO and nothing is altered',()=>{
 const {run}=setup();
 const current=fixture(8);
 const signedCurrent=run('v=>({...v,contentHash:f4Core_().hash(v)})',current);
 
 const fn=`x=>{
  const store=new Map();
  store.set('canonicalEditorial/EIXOS_CURRENT',{schemaVersion:'axis-publication-v1',contentId:x.current.id,contentHash:x.current.contentHash,revision:1});
  store.set('canonicalEditorial/'+x.current.id,x.current);
  
  const electorate={
   people:[
    {personId:'DIR_01',name:'Diretor Presidente'},
    {personId:'DIR_02',name:'Diretora Secretária'},
    {personId:'DIR_03',name:'Diretor Financeiro'},
    {personId:'DIR_04',name:'Diretor Técnico'},
    {personId:'DIR_05',name:'Diretor de Comunicação'}
   ]
  };
  
  // Propose deactivating all except 2
  const propItems=x.current.items.slice(0,2);
  
  const envCreate={
   now:1000,
   actor:{personId:'DIR_01'},
   p:{
    action:'PROPOSE_STRUCTURAL_CHANGE',
    expectedRevision:1,
    items:propItems,
    basis:'Proposta drástica de redução de eixos',
    days:7,
    electorate
   },
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  const created=f4AxisContentCommands_(envCreate).AXIS_PROPOSAL_CREATE();
  const proposalId=created.proposalId;
  
  // 3 directors vote NO
  for(const voter of ['DIR_02','DIR_03','DIR_04']){
   const envVote={
    now:2000,
    actor:{personId:voter},
    p:{action:'PROPOSAL_VOTE',proposalId,choice:'NO'},
    get:p=>store.get(p),
    set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
    M:f4ActivitiesModel_()
   };
   f4AxisContentCommands_(envVote).AXIS_PROPOSAL_VOTE();
  }
  
  const rejectedProp=store.get('canonicalEditorial/EIXOS_PROPOSAL_CURRENT');
  
  // Try enact rejected proposal - must throw
  let enactError=null;
  try{
   const envEnact={
    now:3000,
    actor:{personId:'DIR_01'},
    p:{action:'PROPOSAL_ENACT',proposalId},
    get:p=>store.get(p),
    set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
    M:f4ActivitiesModel_()
   };
   f4AxisContentCommands_(envEnact).AXIS_PROPOSAL_ENACT();
  }catch(err){
   enactError=err.message;
  }
  
  return {
   proposalState:rejectedProp.state,
   enactError,
   pointerAfter:store.get('canonicalEditorial/EIXOS_CURRENT')
  };
 }`;
 
 const r=run(fn,{current:signedCurrent});
 a.equal(r.proposalState,'REJECTED');
 a.equal(r.enactError,'PROCEDURE_NOT_APPROVED');
 // Canonical content completely unchanged!
 a.equal(r.pointerAfter.revision,1);
 a.equal(r.pointerAfter.contentId,signedCurrent.id);
});

test('stale revision and hash mismatch are rejected on publish',()=>{
 const {run}=setup();
 const current=fixture(8);
 const signedCurrent=run('v=>({...v,contentHash:f4Core_().hash(v)})',current);
 
 const fn=`x=>{
  const store=new Map();
  store.set('canonicalEditorial/EIXOS_CURRENT',{schemaVersion:'axis-publication-v1',contentId:x.current.id,contentHash:x.current.contentHash,revision:2});
  store.set('canonicalEditorial/EIXOS_DRAFT',{schemaVersion:'axis-content-draft-v1',expectedRevision:1,contentHash:'a'.repeat(64)});
  const env={
   now:2000,
   actor:{personId:'DIRETORIA_01'},
   p:{action:'PUBLISH',expectedRevision:1,contentHash:'a'.repeat(64),basis:'Publicar'},
   get:p=>store.get(p),
   set:(p,v)=>{if(v===null)store.delete(p);else store.set(p,v);},
   M:f4ActivitiesModel_()
  };
  return f4AxisContentCommands_(env).AXIS_CONTENT_PUBLISH();
 }`;
 
 a.throws(()=>run(fn,{current:signedCurrent}));
});
