'use strict';
const {test}=require('node:test');
const a=require('node:assert/strict');
const {Timestamp}=require('@google-cloud/firestore');
const {createDomain}=require('../src/domain.cjs');
const {encode,decode}=require('../src/firestore.cjs');
const {agenda}=require('./agenda-matrix-fixture.cjs');

function makeHarness(customize){
 const fx=agenda('MEMBRO_EFETIVO');
 const docs=fx.docs;
 const now=Date.now();
 const base=docs['canonicalActivities/FUTURE'];
 const col=(id,offsetMs=-60000)=>({
  schemaVersion:'act-attendance-collection-v1',
  id,
  revision:1,
  state:'DRAFT',
  recordMode:'NEW_V2',
  justificationOpensAt:Timestamp.fromMillis(now+offsetMs)
 });
 const put=(id,act,attendanceCol)=>{
  docs['canonicalActivities/'+id]=act;
  if(attendanceCol)docs['activityAttendanceCollections/'+id]=attendanceCol;
 };
 const mkAct=(id,extra={})=>{
  const d={
   ...base,
   id,
   status:'SCHEDULED',
   recordMode:'NEW_V2',
   publicationStatus:'PUBLICADO',
   publishedVisibility:'MEMBERS',
   startsAt:Timestamp.fromMillis(now+3600000),
   endsAt:Timestamp.fromMillis(now+7200000),
   ...extra
  };
  return d;
 };
 customize({docs,now,base,col,put,mkAct});
 const domain=createDomain(raw=>{
  const x=JSON.parse(raw);
  if(x.kind==='query'){
   const rows=Object.entries(docs)
    .filter(([p,v])=>p.split('/').length===2&&p.startsWith(x.plan.collection+'/')&&x.plan.filters.every(f=>require('node:util').isDeepStrictEqual(v[f.field],decode(f.value))))
    .sort(([k1],[k2])=>k1.localeCompare(k2));
   return JSON.stringify(rows.slice(0,x.plan.limit).map(([path,data])=>({path,data:encode(data)})));
  }
  if(x.kind==='get')return JSON.stringify(docs[x.path]?encode(docs[x.path]):null);
  if(x.kind==='getAll')return JSON.stringify(x.paths.map(p=>docs[p]?encode(docs[p]):null));
  if(x.kind==='guard')return 'null';
  if(x.kind==='pilotConfig')return JSON.stringify({root:'',executor:'CANONICAL_READ_ONLY',settings:{commands:[],policyIds:['CF_DEV_ACT_POLICY']}});
  throw Error('UNEXPECTED_IO_'+x.kind);
 });
 const callCompat=(fnExpr,arg)=>JSON.parse(domain.run(fnExpr,arg));
 const readBundle=()=>callCompat('(now)=>{const o={config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:now+60000},settings:nodeSettings(),clock:()=>now};o.ports=f4ActivitiesFunctionalPorts_(o);return f4ActivitiesActivityCompat_(o).read("/atividades/bundle",{});}',now);
 const readProjection=()=>callCompat('(now)=>{const o={config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:now+60000},settings:nodeSettings(),clock:()=>now};o.ports=f4ActivitiesFunctionalPorts_(o);return f4ActivitiesActivityCompat_(o).readProjectionList();}',now);
 return {docs,now,readBundle,readProjection};
}

test('priorJustification: valid path, missing typeSnapshot, partial history, projection parity and recovery',async t=>{
 await t.test('valid NEW_V2 activities honor typeSnapshot.allowsJustification strictly',()=>{
  const h=makeHarness(({put,mkAct,col,base})=>{
   put('ACT_ALLOW',mkAct('ACT_ALLOW',{typeSnapshot:{...base.typeSnapshot,allowsJustification:true}}),col('ACT_ALLOW'));
   put('ACT_DENY',mkAct('ACT_DENY',{typeSnapshot:{...base.typeSnapshot,allowsJustification:false}}),col('ACT_DENY'));
  });
  const direct=h.readBundle().data.calendario;
  const proj=h.readProjection().bundle.data.calendario;
  a.equal(direct.find(r=>r.idAtividade==='ACT_ALLOW').podeJustificarAusenciaFutura,true);
  a.equal(direct.find(r=>r.idAtividade==='ACT_DENY').podeJustificarAusenciaFutura,false);
  a.equal(proj.find(r=>r.idAtividade==='ACT_ALLOW').podeJustificarAusenciaFutura,true);
  a.equal(proj.find(r=>r.idAtividade==='ACT_DENY').podeJustificarAusenciaFutura,false);
 });

 await t.test('missing, null or empty typeSnapshot never throws and never grants justification',()=>{
  const h=makeHarness(({put,mkAct,col})=>{
   const noSnap=mkAct('ACT_UNDEF');delete noSnap.typeSnapshot;
   put('ACT_UNDEF',noSnap,col('ACT_UNDEF'));
   put('ACT_NULL',mkAct('ACT_NULL',{typeSnapshot:null}),col('ACT_NULL'));
   put('ACT_EMPTY',mkAct('ACT_EMPTY',{typeSnapshot:{}}),col('ACT_EMPTY'));
  });
  const direct=h.readBundle().data.calendario;
  const proj=h.readProjection().bundle.data.calendario;
  for(const id of ['ACT_UNDEF','ACT_NULL','ACT_EMPTY']){
   a.equal(direct.find(r=>r.idAtividade===id).podeJustificarAusenciaFutura,false);
   a.equal(proj.find(r=>r.idAtividade===id).podeJustificarAusenciaFutura,false);
  }
 });

 await t.test('historical partial and recognized records without typeSnapshot return no prior justification option',()=>{
  const h=makeHarness(({put,mkAct,col})=>{
   const hp=mkAct('ACT_HP',{recordMode:'HISTORICAL_PARTIAL',status:null,legacyStatus:'REALIZADA'});delete hp.typeSnapshot;
   const hr=mkAct('ACT_HR',{recordMode:'HISTORICAL_RECOGNIZED',status:null,legacyStatus:'REALIZADA'});delete hr.typeSnapshot;
   put('ACT_HP',hp,col('ACT_HP'));
   put('ACT_HR',hr,col('ACT_HR'));
  });
  const direct=h.readBundle().data.calendario;
  const proj=h.readProjection().bundle.data.calendario;
  for(const id of ['ACT_HP','ACT_HR']){
   a.equal(direct.find(r=>r.idAtividade===id).podeJustificarAusenciaFutura,undefined);
   a.equal(proj.find(r=>r.idAtividade===id).podeJustificarAusenciaFutura,undefined);
  }
 });

 await t.test('recovery restores justification only after typeSnapshot.allowsJustification === true is populated',()=>{
  const h=makeHarness(({put,mkAct,col})=>{
   const act=mkAct('ACT_REC');delete act.typeSnapshot;
   put('ACT_REC',act,col('ACT_REC'));
  });
  a.equal(h.readBundle().data.calendario.find(r=>r.idAtividade==='ACT_REC').podeJustificarAusenciaFutura,false);
  a.equal(h.readProjection().bundle.data.calendario.find(r=>r.idAtividade==='ACT_REC').podeJustificarAusenciaFutura,false);
  h.docs['canonicalActivities/ACT_REC'].typeSnapshot={allowsJustification:true,countsAttendance:true,countsAbsence:true,durationMinutes:60,name:'Reunião'};
  a.equal(h.readBundle().data.calendario.find(r=>r.idAtividade==='ACT_REC').podeJustificarAusenciaFutura,true);
  a.equal(h.readProjection().bundle.data.calendario.find(r=>r.idAtividade==='ACT_REC').podeJustificarAusenciaFutura,true);
 });
});
