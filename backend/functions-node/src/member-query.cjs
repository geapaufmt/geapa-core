'use strict';
// Bounded query shapes emitted by canonical member readers, never client SDK plans.
const {FieldPath}=require('firebase-admin/firestore');
const {fail,PROJECT,ROOT}=require('./environment.cjs');
const collections=['memberAggregateHeads','memberEnrollments','memberProfileCorrections','memberVoluntaryRequests','presentationUnitHeads'];
function memberQuery(db,p,decode){
 if(p?.collection==='memberAuthBindings'){
  if(Object.keys(p).sort().join()!=='collection,filters,limit,order'||p.limit!==2||JSON.stringify(p.order)!==JSON.stringify([{field:'__name__',direction:'ASCENDING'}])||p.filters?.length!==1||p.filters[0].field!=='idPessoa'||p.filters[0].op!=='EQUAL'||!(/^[A-Za-z0-9_-]{1,48}$/).test(decode(p.filters[0].value)))fail('QUERY_NOT_IN_PILOT');
  return db.collection((ROOT?ROOT+'/':'')+'memberAuthBindings').where('idPessoa','==',decode(p.filters[0].value)).orderBy(FieldPath.documentId(),'asc').limit(2);
 }
 if(p?.collection==='memberCurrentStates'){
  if(Object.keys(p).some(k=>!['collection','filters','limit','order','cursor'].includes(k))||!Number.isInteger(p.limit)||p.limit<1||p.limit>20||JSON.stringify(p.order)!==JSON.stringify([{field:'__name__',direction:'ASCENDING'}])||!Array.isArray(p.filters)||p.filters.length!==1)fail('QUERY_NOT_IN_PILOT');
  const f=p.filters[0];
  if(!f||Object.keys(f).sort().join()!=='field,op,value'||f.field!=='state'||f.op!=='EQUAL')fail('QUERY_NOT_IN_PILOT');
  const state=decode(f.value);
  if(!['MEMBRO_EFETIVO','MEMBRO_INGRESSANTE','EGRESSO','DESLIGADO'].includes(state))fail('QUERY_NOT_IN_PILOT');
  let q=db.collection((ROOT?ROOT+'/':'')+'memberCurrentStates').where('state','==',state).orderBy(FieldPath.documentId(),'asc').limit(p.limit);
  if(p.cursor!==undefined){
   const prefix='projects/'+PROJECT+'/databases/(default)/documents/'+(ROOT?ROOT+'/':'')+'memberCurrentStates/';
   const tail=p.cursor?.[0],value=tail?.referenceValue;
   if(!Array.isArray(p.cursor)||p.cursor.length!==1||!tail||Object.keys(tail).join()!=='referenceValue'||typeof value!=='string'||!value.startsWith(prefix)||!/^[A-Za-z0-9_-]{1,48}$/.test(value.slice(prefix.length)))fail('QUERY_NOT_IN_PILOT');
   q=q.startAfter(db.doc((ROOT?ROOT+'/':'')+'memberCurrentStates/'+value.slice(prefix.length)));
  }
  return q;
 }
 if(!collections.includes(p?.collection))return null;
 const voluntary=p.collection==='memberVoluntaryRequests',order=voluntary?[{field:'createdAt',direction:'DESCENDING'},{field:'id',direction:'ASCENDING'}]:[{field:'id',direction:'ASCENDING'}];
 if(JSON.stringify(p.order)!==JSON.stringify(order))return null;
 if(Object.keys(p).some(k=>!['collection','filters','limit','order','cursor'].includes(k))||!Number.isInteger(p.limit)||p.limit<1||p.limit>20||!Array.isArray(p.filters)||p.filters.length>(voluntary?6:3))fail('QUERY_NOT_IN_PILOT');
 let q=db.collection((ROOT?ROOT+'/':'')+p.collection),seen=new Set();
 for(const f of p.filters){const v=decode(f.value);if(Object.keys(f).sort().join()!=='field,op,value'||seen.has(f.field+':'+f.op))fail('QUERY_NOT_IN_PILOT');seen.add(f.field+':'+f.op);
  const allowed=p.collection==='presentationUnitHeads'&&f.field==='personRef'&&f.op==='EQUAL'&&v?.kind==='person'&&Object.keys(v).length===2&&/^[A-Za-z0-9_-]{1,48}$/.test(v.id)||f.field==='id'&&f.op==='GREATER_THAN'&&typeof v==='string'&&/^[A-Za-z0-9_-]{1,48}$/.test(v)||f.op==='EQUAL'&&typeof v==='string'&&v.length<=100&&((p.collection==='memberProfileCorrections'&&['status','field'].includes(f.field))||(voluntary&&['status','modality','personId','semesterId'].includes(f.field)));
  const range=voluntary&&f.field==='createdAt'&&['GREATER_THAN_OR_EQUAL','LESS_THAN'].includes(f.op)&&typeof v?.toMillis==='function';if(!allowed&&!range)fail('QUERY_NOT_IN_PILOT');q=q.where(f.field,({EQUAL:'==',GREATER_THAN:'>',GREATER_THAN_OR_EQUAL:'>=',LESS_THAN:'<'})[f.op],v);
 }
 for(const o of order)q=q.orderBy(o.field,o.direction==='ASCENDING'?'asc':'desc');q=q.limit(p.limit);
 if(p.collection==='presentationUnitHeads'&&(p.filters.length!==1||p.filters[0].field!=='personRef'))fail('QUERY_NOT_IN_PILOT');
 if(p.cursor){if(!Array.isArray(p.cursor))fail('QUERY_NOT_IN_PILOT');const values=p.cursor.map(decode);if(voluntary){if(values.length!==2||typeof values[0]?.toMillis!=='function'||!/^[a-f0-9]{32}$/.test(values[1]))fail('QUERY_NOT_IN_PILOT');}else if(p.collection!=='presentationUnitHeads'||values.length!==1||typeof values[0]!=='string'||!/^[A-Za-z0-9_-]{1,48}$/.test(values[0]))fail('QUERY_NOT_IN_PILOT');q=q.startAfter(...values);}
 return q;
}
module.exports={memberQuery};
