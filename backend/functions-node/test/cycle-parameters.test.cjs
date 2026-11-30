'use strict';
const {test}=require('node:test'),a=require('node:assert/strict');
const {harness}=require('./model-frequency.test.cjs');
const ref=(kind,id,parent)=>({kind,id,...(parent?{parent}:{})}),now=Date.parse('2026-11-03T18:00:00Z');
function setup(){
 const h=harness({}),evaluate=(code,input)=>JSON.parse(h.domain.run(code,input));
 const catalog=evaluate('()=>f4CycleParameterCatalog_()'),parameters={timezone:'America/Cuiaba',parameterEvidence:{schemaVersion:'cycle-parameters-v1',items:Object.fromEntries(catalog.map(f=>[f.key,{status:'UNESTABLISHED',basis:''}]))}};
 const set=(k,v,basis='Synthetic cycle decision')=>{parameters[k]=v;parameters.parameterEvidence.items[k]={status:'DEFINED',basis};};
 const policy={id:'SYN_NORM',revision:1,approved:true,active:true,usage:'CYCLE',parameterGovernance:{schemaVersion:'cycle-parameters-v1',status:'APPROVED',normativeReference:'Synthetic institutional specification; no legal effect',sources:[],rules:Object.fromEntries(catalog.map(f=>[f.key,{editable:true,basis:'Synthetic delegation',allowNotApplicable:true}]))}};
 const source={id:'SYN_SOURCE',revision:1,status:'APPROVED',synthetic:true,content:'Test norm only'};
 policy.parameterGovernance.sources=[{ref:ref('evidence',source.id),hash:evaluate('v=>f4CycleParameterDocumentHash_(v)',source)}];
 const cycle={id:'SYN_CYCLE',revision:1,recordMode:'NEW_V2',status:'DRAFT',civilStart:'2026-01-01',civilEnd:'2026-12-31',policyVersionRef:ref('policy',policy.id)};
 Object.assign(h.docs,{'presentationCycles/SYN_CYCLE':cycle,'presentationPolicyReferences/SYN_NORM':policy,'migrationEvidence/SYN_SOURCE':source,'presentationCapacityHeads/SYN_CYCLE':{id:'SYN_CYCLE',revision:1,recordMode:'NEW_V2',capacityEpoch:0,state:'BUILDING'},'presentationCapacityHeads/registry':{id:'registry',revision:1,membersEpoch:0,cycleRegistryEpoch:1}});
 const options=()=>({allowed:['PRESENTATION_PLAN_MANAGE'],dependencyRefs:[cycle.policyVersionRef,ref('evidence',source.id),ref('capacity',cycle.id),ref('capacity','registry'),...[h.docs['presentationCycles/SYN_CYCLE'].draftConfigRef,h.docs['presentationCycles/SYN_CYCLE'].currentConfigRef].filter(r=>r?.kind==='config')]});
 const draft=()=>h.ok('CONFIG_DRAFT_SAVE',{cycleRef:ref('cycle',cycle.id),parameters,effectiveFrom:now+60000,reason:'Synthetic draft'},options());
 return {...h,evaluate,catalog,parameters,set,policy,source,cycle,options,draft};
}
test('catalog has independent title/theme/dynamic deadlines and no board dynamic model',()=>{const h=setup();a(h.catalog.some(f=>f.key==='titleMinimumDays'));a(h.catalog.some(f=>f.key==='thematicMinimumDays'));a(h.catalog.some(f=>f.key==='dynamicRequestLeadDays'));a(!h.catalog.some(f=>f.key==='countsAttendance'||f.key==='DINAMICA_DIRETORIA'));});
test('undefined is neither zero nor next-cycle fallback; explicit zero is preserved',()=>{const h=setup();a.throws(()=>h.evaluate('p=>f4CycleParameters_().days(p,"newDateMinimumDays")',{}),/CONFIG_CAPABILITY_DISABLED/);a.equal(h.evaluate('p=>f4CycleParameters_().days(p,"newDateMinimumDays")',{newDateMinimumDays:0}),0);a.deepEqual(h.evaluate('p=>f4CycleParameters_().entry(p,"titleMinimumDays")',{}),{status:'UNESTABLISHED',basis:''});});
test('immutable drafts save separately from active parameters and preserve predecessor drafts',()=>{const h=setup();h.set('titleMinimumDays',7);h.draft();const first=h.docs['presentationCycles/SYN_CYCLE'].draftConfigRef;a.equal(h.docs['presentationCycles/SYN_CYCLE'].currentConfigRef,undefined);h.set('titleMinimumDays',9);h.draft();const current=h.docs['presentationCycles/SYN_CYCLE'].draftConfigRef;a.notEqual(first.id,current.id);a.equal(h.docs['presentationCycles/SYN_CYCLE/configRevisions/'+first.id].parameters.titleMinimumDays,7);a.equal(h.docs['presentationCycles/SYN_CYCLE/configRevisions/'+current.id].predecessorDraftRef.id,first.id);});
test('draft cannot assign value to unknown or not applicable status',()=>{for(const state of ['UNESTABLISHED','NOT_APPLICABLE']){const h=setup();h.parameters.titleMinimumDays=10;h.parameters.parameterEvidence.items.titleMinimumDays={status:state,basis:'Synthetic'};const r=h.run('CONFIG_DRAFT_SAVE',{cycleRef:ref('cycle','SYN_CYCLE'),parameters:h.parameters,effectiveFrom:now+1,reason:'test'},h.options());a.equal(r.response.businessState,'REJECTED');a.equal(r.writes.length,0);}});
test('two normative policies authorize different cycle deadlines without universal floors',()=>{const h=setup();for(const [title,theme,lead]of [[3,7,14],[10,20,30]]){h.set('titleMinimumDays',title);h.set('thematicMinimumDays',theme);h.set('newDateMinimumDays',lead);const out=h.evaluate('i=>f4CycleParameters_().validate(i.parameters,i.cycle,i.policy,p=>i.source,true)',{parameters:h.parameters,cycle:h.cycle,policy:h.policy,source:h.source});a.equal(out.titleMinimumDays,title);a.equal(out.thematicMinimumDays,theme);a.equal(out.newDateMinimumDays,lead);}});
for(const [name,change]of Object.entries({minimum:h=>{h.policy.parameterGovernance.rules.titleMinimumDays.min=10;h.set('titleMinimumDays',3);},fixed:h=>{h.policy.parameterGovernance.rules.dynamic={fixed:false,basis:'Synthetic'};h.set('dynamic',true);h.set('dynamicLimit',2);},draftNorm:h=>h.policy.parameterGovernance.status='DRAFT',changedSource:h=>h.source.content='Changed',missingBasis:h=>{h.set('titleMinimumDays',3,'');},undelegated:h=>{h.set('titleMinimumDays',3);delete h.policy.parameterGovernance.rules.titleMinimumDays;}}))test('approval refuses '+name,()=>{const h=setup();change(h);a.throws(()=>h.evaluate('i=>f4CycleParameters_().validate(i.parameters,i.cycle,i.policy,p=>i.source,true)',{parameters:h.parameters,cycle:h.cycle,policy:h.policy,source:h.source}));});
test('open cycle cannot use drafting to bypass structural freeze',()=>{const h=setup();h.cycle.status='OPEN';h.set('calendarMode','MEMBER_SELF_SCHEDULE');h.set('selfSchedulingWindow',{opensAt:now,endsAtExclusive:now+3600000});const r=h.run('CONFIG_DRAFT_SAVE',{cycleRef:ref('cycle',h.cycle.id),parameters:h.parameters,effectiveFrom:now+1,reason:'test'},h.options());a.equal(r.response.businessState,'REJECTED');a.equal(r.writes.length,0);});
module.exports={setup,ref,now};
function approve(h){
 const c=h.docs['presentationCycles/SYN_CYCLE'],r=c.draftConfigRef,d=h.docs['presentationCycles/SYN_CYCLE/configRevisions/'+r.id];
 return h.ok('CONFIG_RECORD',{cycleRef:ref('cycle',c.id),parameters:d.parameters,parameterClasses:c.status==='OPEN'?'OPERATIONAL':'STRUCTURAL',effectiveFrom:d.effectiveFrom.toMillis?.()??d.effectiveFrom,predecessorRef:c.currentConfigRef||{kind:'NONE',id:'INITIAL'},approvalBasis:{reasonCode:'SYN_APPROVAL',reason:'Synthetic approval'},draftRef:r,itemManifestRef:r},h.options());
}
test('draft approval uses CONFIG_RECORD, is immutable and leaves activation explicit',()=>{const h=setup();h.set('titleMinimumDays',7);h.draft();const draft=h.docs['presentationCycles/SYN_CYCLE'].draftConfigRef;approve(h);const c=h.docs['presentationCycles/SYN_CYCLE'];a.equal(c.currentConfigRef,undefined);a.equal(c.activationState,'SCHEDULED');const approved=h.docs['presentationCycles/SYN_CYCLE/configRevisions/'+c.scheduledConfigRef.id];a.equal(approved.state,'APPROVED');a.equal(approved.draftSourceRef.id,draft.id);a.equal(approved.parameters.titleMinimumDays,7);a.equal(h.docs['presentationCycles/SYN_CYCLE/configRevisions/'+draft.id].approved,false);});
test('approval rejects changed draft hash and source policy; no partial writes',()=>{for(const which of ['hash','policy']){const h=setup();h.draft();const d=h.docs['presentationCycles/SYN_CYCLE/configRevisions/'+h.docs['presentationCycles/SYN_CYCLE'].draftConfigRef.id];if(which==='hash')d.parameters.titleMinimumDays=4;else h.policy.revision++;const before=JSON.stringify(h.docs);a.throws(()=>approve(h));a.equal(JSON.stringify(h.docs),before);}});
test('historical documentary recognition preserves OPEN and exact 25/5/80 frequency plus all assignments',()=>{
 const h=setup();h.cycle.status='OPEN';h.cycle.frequencyPlanning={periods:[{state:'APPROVED',attendanceActivitiesCount:25,normativeMeetingsCount:25,absenceLimit:5,rules:{minimumAttendanceBasisPoints:8000,maxAbsenceBasisPoints:2000}}]};
 h.docs['calendarAssignments/SYN_EXISTING']={id:'SYN_EXISTING',revision:3,sessionRef:ref('session','SYN_SESSION'),status:'CONFIRMED'};
 const beforePlan=JSON.stringify(h.cycle.frequencyPlanning),beforeAssignment=JSON.stringify(h.docs['calendarAssignments/SYN_EXISTING']);
 const approval={id:'SYN_RECOGNITION',revision:1,approved:true,active:true,usage:'CYCLE_PARAMETER_RECOGNITION',cycleRef:ref('cycle',h.cycle.id),expectedCycleRevision:1,issuedAt:now-1,expiresAt:now+100000,preservesAcquiredRights:true,parameters:h.parameters,parametersHash:h.evaluate('p=>f4ActivitiesModel_().hash(p)',h.parameters),currentConfigurationHash:h.evaluate('p=>f4CycleParameterDocumentHash_(p)',null),documentaryEvidence:'Synthetic evidence: remaining parameters not established',sources:h.policy.parameterGovernance.sources};
 h.docs['presentationPolicyReferences/SYN_RECOGNITION']=approval;
 const r=h.ok('CONFIG_HISTORICAL_RECOGNIZE',{cycleRef:ref('cycle',h.cycle.id),parameters:h.parameters,recognitionRef:ref('policy',approval.id),reason:'Documentary recognition only'},h.options());
 const c=h.docs['presentationCycles/SYN_CYCLE'];a.equal(c.status,'OPEN');a.equal(JSON.stringify(c.frequencyPlanning),beforePlan);a.equal(JSON.stringify(h.docs['calendarAssignments/SYN_EXISTING']),beforeAssignment);
 a(r.writes.every(w=>w.path.startsWith('presentationCycles/')||w.path==='presentationCapacityHeads/SYN_CYCLE'));
 const config=h.docs['presentationCycles/SYN_CYCLE/configRevisions/'+c.currentConfigRef.id];a.equal(config.recognition.originalApproval.precision,'UNKNOWN');a.equal(config.parameters.newDateMinimumDays,undefined);a.equal(config.parameters.parameterEvidence.items.newDateMinimumDays.status,'UNESTABLISHED');
});
test('configuration dependency discovery excludes historical reconciliation and predecessor graphs',()=>{const h=setup(),deps=h.evaluate('d=>f4CycleParameterDependencies_("CONFIG_DRAFT_SAVE",{kind:"cycle",id:"SYN_CYCLE"},d)',{policyVersionRef:ref('policy','N'),currentConfigRef:ref('config','C','SYN_CYCLE'),historicalPresentationRefs:[ref('presentation','P')],frequencyPlanning:{sources:[ref('evidence','PRIVATE')]}});a.deepEqual(deps,[ref('policy','N'),ref('config','C','SYN_CYCLE'),ref('capacity','SYN_CYCLE')]);});

test('AUD-H06: normative and historical source checks use positive status allowlist and reject drafts/unknown states',()=>{
 for(const bad of [{status:'EM_PROPOSTA'},{status:'RASCUNHO'},{status:'MINUTA'},{status:'DRAFT'},{status:'PROPOSED'},{status:'REVOGADA'},{status:'SUBSTITUIDO'},{status:'UNKNOWN_STATE'},{status:undefined},{status:'APPROVED',isDraft:true},{status:'ARCHIVED'}]){
  const h=setup();
  h.set('titleMinimumDays',7);
  Object.assign(h.source,bad);
  if(bad.status===undefined)delete h.source.status;
  h.policy.parameterGovernance.sources=[{ref:ref('evidence',h.source.id),hash:h.evaluate('v=>f4CycleParameterDocumentHash_(v)',h.source)}];
  a.throws(()=>h.evaluate('i=>f4CycleParameters_().validate(i.parameters,i.cycle,i.policy,p=>i.source,true)',{parameters:h.parameters,cycle:h.cycle,policy:h.policy,source:h.source}),/HUMAN_DECISION_REQUIRED/,JSON.stringify(bad));
 }
 for(const goodStatus of ['CURRENT','VIGENTE','APPROVED']){
  const h=setup();h.set('titleMinimumDays',7);h.source.status=goodStatus;
  h.policy.parameterGovernance.sources=[{ref:ref('evidence',h.source.id),hash:h.evaluate('v=>f4CycleParameterDocumentHash_(v)',h.source)}];
  a.equal(h.evaluate('i=>f4CycleParameters_().validate(i.parameters,i.cycle,i.policy,p=>i.source,true)',{parameters:h.parameters,cycle:h.cycle,policy:h.policy,source:h.source}).titleMinimumDays,7);
 }
 for(const bad of [{status:'EM_PROPOSTA'},{status:'RASCUNHO'},{status:'MINUTA'},{status:'REVOGADA'},{status:'UNKNOWN_STATE'},{status:undefined},{status:'ARCHIVED',isDraft:true}]){
  const h=setup();h.cycle.status='OPEN';
  Object.assign(h.source,bad);
  if(bad.status===undefined)delete h.source.status;
  h.docs['migrationEvidence/SYN_SOURCE']=h.source;
  const sources=[{ref:ref('evidence',h.source.id),hash:h.evaluate('v=>f4CycleParameterDocumentHash_(v)',h.source)}];
  const approval={id:'SYN_RECOGNITION',revision:1,approved:true,active:true,usage:'CYCLE_PARAMETER_RECOGNITION',cycleRef:ref('cycle',h.cycle.id),expectedCycleRevision:1,issuedAt:now-1,expiresAt:now+100000,preservesAcquiredRights:true,parameters:h.parameters,parametersHash:h.evaluate('p=>f4ActivitiesModel_().hash(p)',h.parameters),currentConfigurationHash:h.evaluate('p=>f4CycleParameterDocumentHash_(p)',null),documentaryEvidence:'Synthetic evidence',sources};
  h.docs['presentationPolicyReferences/SYN_RECOGNITION']=approval;
  const rej=h.run('CONFIG_HISTORICAL_RECOGNIZE',{cycleRef:ref('cycle',h.cycle.id),parameters:h.parameters,recognitionRef:ref('policy',approval.id),reason:'Documentary recognition only'},h.options());
  a.equal(rej.response.businessState,'REJECTED',JSON.stringify(bad));
  a.equal(rej.response.error.reasonCode,'DRAFT_IS_NOT_HISTORICAL_EVIDENCE',JSON.stringify(bad));
 }
 for(const histStatus of ['CURRENT','VIGENTE','APPROVED','ARCHIVED','HISTORICAL','DOCUMENTED']){
  const h=setup();h.cycle.status='OPEN';h.source.status=histStatus;h.docs['migrationEvidence/SYN_SOURCE']=h.source;
  const sources=[{ref:ref('evidence',h.source.id),hash:h.evaluate('v=>f4CycleParameterDocumentHash_(v)',h.source)}];
  const approval={id:'SYN_RECOGNITION',revision:1,approved:true,active:true,usage:'CYCLE_PARAMETER_RECOGNITION',cycleRef:ref('cycle',h.cycle.id),expectedCycleRevision:1,issuedAt:now-1,expiresAt:now+100000,preservesAcquiredRights:true,parameters:h.parameters,parametersHash:h.evaluate('p=>f4ActivitiesModel_().hash(p)',h.parameters),currentConfigurationHash:h.evaluate('p=>f4CycleParameterDocumentHash_(p)',null),documentaryEvidence:'Synthetic evidence',sources};
  h.docs['presentationPolicyReferences/SYN_RECOGNITION']=approval;
  const out=h.ok('CONFIG_HISTORICAL_RECOGNIZE',{cycleRef:ref('cycle',h.cycle.id),parameters:h.parameters,recognitionRef:ref('policy',approval.id),reason:'Documentary recognition only'},h.options());
  a.equal(out.response.businessState,'COMMIT_APPLIED');
  a.ok(h.docs['presentationCycles/SYN_CYCLE'].currentConfigRef);
 }
});
