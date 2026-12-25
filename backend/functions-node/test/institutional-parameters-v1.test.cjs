const {test}=require('node:test'),a=require('node:assert/strict'),{fixture}=require('./institutional-fixture.cjs'),{PROJECT}=require('../src/environment.cjs');
const ID='ATIVIDADES_DESTACAR_PROXIMA',path='institutionalOperationalParameters/'+ID;
function setup(role='DIRETOR_ADMINISTRATIVO',mode='AWARENESS'){
 const h=fixture(role),caps=['INSTITUTIONAL_PARAMETER_PROPOSE','INSTITUTIONAL_PARAMETER_ACKNOWLEDGE','INSTITUTIONAL_PARAMETER_DECIDE'];
 h.policy.targets.allowedResources=['institutionalDirectory/parameters'];
 h.docs['memberAuthzPolicies/PARAM_POLICY']={...h.policy,id:'PARAM_POLICY',capabilities:caps,fieldMasks:Object.fromEntries(caps.map(c=>[c,['value']])),targets:{...h.policy.targets,allowedResources:[path]}};
 h.docs['institutionalParameterControl/current']={schemaVersion:'institutional-parameter-control-v1',projectId:PROJECT,commandType:'institutional.parameter.change',executor:'CF_GEN2_DEV_EDIT_V1',enabled:true,publicationEnabled:false,epoch:1,revision:1,actorUids:['CF_ADMIN'],parameterIds:[ID],policyIds:['PARAM_POLICY'],availabilityMode:'TIMEBOXED',startsAt:h.now-1000,expiresAt:h.now+3600000,rateLimit:{windowMs:3600000,maxAdmissions:40},appCheck:{mode:'REQUIRED'}};
 h.docs[path]={schemaVersion:'institutional-operational-parameter-v1',id:ID,revision:1,value:true,mode};
 h.view=()=>h.read({section:'parameters'}).data;
 return h;
}
test('ten Portal effects, one GEAPA operational parameter and no unapproved catalog invented',()=>{
 const h=setup(),before=JSON.stringify(h.docs),v=h.view();a.equal(v.items.length,11);a(v.items.slice(0,10).every(r=>r.parameter.effect==='PORTAL'));
 a.equal(v.items[0].parameter.mode,'DIRECT');a.equal(v.items[0].parameter.storedMode,'AWARENESS');a.equal(v.items[0].parameter.actions.PROPOSE,true);
 a.equal(v.items[1].id,'ATIVIDADES_ITENS_POR_PAGINA');a.equal(v.items[1].classification,'CONFIGURABLE');a.equal(v.items[1].parameter.type,'INTEGER');a.deepEqual(v.items[1].parameter.allowedValues,[10,15,20,25,30]);a.equal(v.items[1].parameter.group,'Paginação por módulo');
 a.equal(v.items[2].id,'APRESENTACOES_ITENS_POR_PAGINA');a.equal(v.items[2].classification,'CONFIGURABLE');a.equal(v.items[2].parameter.type,'INTEGER');a.deepEqual(v.items[2].parameter.allowedValues,[10,15,20,25]);a.equal(v.items[2].parameter.group,'Paginação por módulo');
 a.equal(v.items[3].id,'CICLOS_ITENS_POR_PAGINA');a.equal(v.items[3].classification,'CONFIGURABLE');a.equal(v.items[3].parameter.type,'INTEGER');a.deepEqual(v.items[3].parameter.allowedValues,[10,15,20,25]);a.equal(v.items[3].parameter.group,'Paginação por módulo');a.equal(v.items[3].kind,'Ciclos');a.equal(v.items[3].parameter.documentaryValue,'15');
 for(const r of v.items.slice(4,6)){a.equal(r.classification,'TECHNICAL_RESTRICTED');a.equal(r.parameter.editable,false);a.deepEqual(r.parameter.actions,{});a(r.parameter.blockedReason);}
 for(const r of v.items.slice(6,10)){a.equal(r.classification,'CONFIGURABLE');a.equal(r.parameter.editable,true);a.equal(r.kind,'Área Pública');}
 a.equal(v.items[10].id,'ATAS_PRAZO_CIENCIA_AUSENTES_HORAS');a.equal(v.items[10].classification,'CONFIGURABLE');a.equal(v.items[10].parameter.effect,'GEAPA');a.equal(v.items[10].kind,'Atas da Diretoria');a.deepEqual(v.items[10].parameter.allowedValues,[24,48,72,96,120,168]);a.equal(v.items[10].parameter.documentaryValue,'72');a.equal(v.items[10].parameter.unit,'Horas corridas');a.equal(v.items[10].status,'NOT_INTEGRATED');
 const mediaCfg=()=>JSON.parse(h.domain.run('()=>f4Firestore_().connect(nodeConfig).transaction(tx=>f4InstitutionalParameters_().editorialMediaConfig(p=>tx.get(p).data()))'));
 a.deepEqual(mediaCfg(),{schemaVersion:'editorial-media-config-v1',maxFileKb:1536,maxFileBytes:1536*1024,maxResolutionPx:1600,webpQuality:82,libraryPageSize:8,hardMaxFileBytes:3145728,hardMaxResolutionPx:2560,hardMaxPixels:6000000,hardMaxThumbBytes:262144,hardMaxRawBytes:15*1024*1024});
 a.equal(JSON.stringify(h.docs),before);
});
for(const mode of ['DIRECT','AWARENESS','APPROVAL'])for(const role of ['PRESIDENTE','DIRETOR_ADMINISTRATIVO','VICE_PRESIDENTE','DIRETOR_RECURSOS_HUMANOS','DIRETOR_COMUNICACAO','DIRETOR_EXTENSAO','TESOUREIRO'])test(mode+' material competence for '+role,()=>{
 const h=setup(role,mode),p=h.view().items[0].parameter;a.equal(p.actions.PROPOSE,['PRESIDENTE','DIRETOR_ADMINISTRATIVO'].includes(role));
 if(!p.actions.PROPOSE)a(p.blockedReason);
});
test('role name without current investment, policy or mask never authorizes',()=>{
 for(const change of [h=>h.docs['memberRoleCatalog/CARGO-001'].active=false,h=>h.docs['memberAuthzPolicies/PARAM_POLICY'].active=false,h=>h.docs['memberAuthzPolicies/PARAM_POLICY'].fieldMasks.INSTITUTIONAL_PARAMETER_PROPOSE=[],h=>h.docs['institutionalParameterControl/current'].executor='CF_GEN2_PROD_V1',h=>h.docs['institutionalParameterControl/current'].projectId='geapa-prod']){
  const h=setup();change(h);try{a.equal(h.view().items[0].parameter.actions.PROPOSE,false);}catch(e){a.match(e.message,/AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);}
 }
});
test('preference has only highlightNext; modulePageSize validates allowed integers, defaults to 15 and rejects client pageSize',()=>{
 const h=setup(),read=()=>JSON.parse(h.domain.run('()=>f4Firestore_().connect(nodeConfig).transaction(tx=>f4InstitutionalParameters_().preference(p=>tx.get(p).data()))'));
 a.deepEqual(read(),{schemaVersion:'activity-display-preferences-v1',revision:1,highlightNext:true,integration:'CANONICAL'});
 h.docs[path].value=false;a.equal(read().highlightNext,false);
 const readSize=()=>JSON.parse(h.domain.run('()=>f4Firestore_().connect(nodeConfig).transaction(tx=>f4InstitutionalParameters_().activityPageSize(p=>tx.get(p).data()))'));
 a.deepEqual(readSize(),{schemaVersion:'activity-pagination-preference-v1',revision:0,parameterId:'ATIVIDADES_ITENS_POR_PAGINA',value:15,allowedValues:[10,15,20,25,30],integration:'DEFAULT_FALLBACK'});
 h.docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA']={schemaVersion:'institutional-operational-parameter-v1',id:'ATIVIDADES_ITENS_POR_PAGINA',revision:2,value:25,mode:'DIRECT'};
 a.deepEqual(readSize(),{schemaVersion:'activity-pagination-preference-v1',revision:2,parameterId:'ATIVIDADES_ITENS_POR_PAGINA',value:25,allowedValues:[10,15,20,25,30],integration:'CANONICAL'});
 const readPresSize=()=>JSON.parse(h.domain.run('()=>f4Firestore_().connect(nodeConfig).transaction(tx=>f4InstitutionalParameters_().modulePageSize(p=>tx.get(p).data(),"APRESENTACOES_ITENS_POR_PAGINA"))'));
 a.deepEqual(readPresSize(),{schemaVersion:'module-pagination-preference-v1',revision:0,parameterId:'APRESENTACOES_ITENS_POR_PAGINA',value:15,allowedValues:[10,15,20,25],integration:'DEFAULT_FALLBACK'});
 h.docs['institutionalOperationalParameters/APRESENTACOES_ITENS_POR_PAGINA']={schemaVersion:'institutional-operational-parameter-v1',id:'APRESENTACOES_ITENS_POR_PAGINA',revision:3,value:10,mode:'DIRECT'};
 a.deepEqual(readPresSize(),{schemaVersion:'module-pagination-preference-v1',revision:3,parameterId:'APRESENTACOES_ITENS_POR_PAGINA',value:10,allowedValues:[10,15,20,25],integration:'CANONICAL'});
 const readCycleSize=()=>JSON.parse(h.domain.run('()=>f4Firestore_().connect(nodeConfig).transaction(tx=>f4InstitutionalParameters_().cyclePageSize(p=>tx.get(p).data()))'));
 a.deepEqual(readCycleSize(),{schemaVersion:'module-pagination-preference-v1',revision:0,parameterId:'CICLOS_ITENS_POR_PAGINA',value:15,allowedValues:[10,15,20,25],integration:'DEFAULT_FALLBACK'});
 h.docs['institutionalOperationalParameters/CICLOS_ITENS_POR_PAGINA']={schemaVersion:'institutional-operational-parameter-v1',id:'CICLOS_ITENS_POR_PAGINA',revision:4,value:20,mode:'DIRECT'};
 a.deepEqual(readCycleSize(),{schemaVersion:'module-pagination-preference-v1',revision:4,parameterId:'CICLOS_ITENS_POR_PAGINA',value:20,allowedValues:[10,15,20,25],integration:'CANONICAL'});
 const pg=()=>JSON.parse(h.domain.run('()=>({d:f4Pagination_().enforceCanonicalPageSize(undefined,25,[10,15,20,25,30],15),q:f4Pagination_().normalizeTextQuery(" Apresentação Única ")})'));
 a.deepEqual(pg(),{d:25,q:'apresentacao unica'});
 a.throws(()=>h.domain.run('()=>f4Pagination_().enforceCanonicalPageSize(10,25,[10,15,20,25,30],15)'),/VALIDATION_ERROR/);
});
test('accumulated PRESIDENTE + DIRETOR_ADMINISTRATIVO roles remain authorized for institutional parameters',()=>{
 const h=setup('DIRETOR_ADMINISTRATIVO');
 h.docs['memberRoleCatalog/CARGO-002']={...h.docs['memberRoleCatalog/CARGO-001'],id:'CARGO-002',roleKey:'PRESIDENTE'};
 h.docs['memberFunctions/VIG-002']={...h.docs['memberFunctions/VIG-001'],id:'VIG-002',idCargo:'CARGO-002',scopeKey:'PRESIDENCIA'};
 h.docs['memberAggregateHeads/PES-000001'].paths.push('memberFunctions/VIG-002');
 h.docs['memberAuthzPolicies/PARAM_PRES_POLICY']={...h.docs['memberAuthzPolicies/PARAM_POLICY'],id:'PARAM_PRES_POLICY',actorSelector:{kind:'ROLE',roleKey:'PRESIDENTE',group:'DIRETORIA',actorScope:'PRESIDENCIA'}};
 h.docs['institutionalParameterControl/current'].policyIds=['PARAM_POLICY','PARAM_PRES_POLICY'];
 a.equal(h.view().items[0].parameter.actions.PROPOSE,true);
});
