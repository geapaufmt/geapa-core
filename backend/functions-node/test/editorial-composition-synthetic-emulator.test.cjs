'use strict';
const {test}=require('node:test'),a=require('node:assert/strict'),fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {Firestore}=require('@google-cloud/firestore'),{randomUUID}=require('node:crypto');
const {transformEditorialRules}=require('../scripts/compose-editorial-rules.cjs');

test('AUD-H02: offline editorial composition over full synthetic ruleset enforces public read and denies private/client writes',{skip:process.env.GEAPA_EDITORIAL_COMPOSITION_TEST!=='1'},async t=>{
 const project='demo-geapa-functions-local',baseUrl='http://127.0.0.1:8187',authUrl='http://127.0.0.1:9197';
 a.equal(process.env.FIRESTORE_EMULATOR_HOST,'127.0.0.1:8187');
 a.equal(process.env.FIREBASE_AUTH_EMULATOR_HOST,'127.0.0.1:9197');
 const baseRules=fs.readFileSync(path.join(__dirname,'fixtures','synthetic-full-base.rules'),'utf8');
 const originalRules=fs.readFileSync(path.join(__dirname,'firestore.rules'),'utf8');
 const composed=transformEditorialRules(baseRules,{release:'synthetic-base',ruleset:'synthetic-composed'});
 const tmpFile=path.join(os.tmpdir(),'geapa-composed-'+randomUUID().slice(0,8)+'.rules');
 fs.writeFileSync(tmpFile,composed.rules);
 const db=new Firestore({projectId:project});
 const signup=await fetch(authUrl+'/identitytoolkit.googleapis.com/v1/accounts:signUp?key=demo',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({returnSecureToken:true})});
 a.equal(signup.status,200);
 const {idToken,localId}=await signup.json();
 const id='syn_'+randomUUID().replaceAll('-','').slice(0,16);
 const pageValid={schemaVersion:'geapa-public-v2.1',id:'about',published:true,sanitized:true,title:'Sobre',sections:[{type:'TEXT'}]};
 const axisValid={schemaVersion:'geapa-public-v2.1',id:'EIXOS_2026_EIXO_01',published:true,sanitized:true,title:'Eixo 1',sections:[{type:'TEXT'}]};
 const timelineValid={schemaVersion:'geapa-public-v2.1',id,published:true,sanitized:true,title:'Marco'};
 const docValid={schemaVersion:'geapa-public-document-v1',id,published:true,sanitized:true,status:'VIGENTE',title:'Regimento'};
 const records={
  'publicPages/about':pageValid,
  'publicPages/EIXOS_2026_EIXO_01':axisValid,
  'publicPages/EIXOS_SYN_DRAFT':{schemaVersion:'geapa-public-v2.1',id:'EIXOS_SYN_DRAFT',published:false,sanitized:true,title:'Draft',sections:[{type:'TEXT'}]},
  ['publicTimeline/'+id]:timelineValid,
  ['publicDocuments/'+id]:docValid,
  'canonicalEditorial/EIXOS_DRAFT':{secret:true},
  ['portalAccessStatus/'+localId]:{status:'ACTIVE'}
 };
 t.after(async()=>{
  await fetch(baseUrl+'/emulator/v1/projects/'+project+':securityRules',{method:'PUT',headers:{'Content-Type':'application/json'},body:JSON.stringify({rules:{files:[{name:'security.rules',content:originalRules}]}})}).catch(()=>{});
  const cleanup=db.batch();for(const p of Object.keys(records))cleanup.delete(db.doc(p));await cleanup.commit().catch(()=>{});
  await db.terminate();
  await fetch(authUrl+'/identitytoolkit.googleapis.com/v1/accounts:delete?key=demo',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({idToken})}).catch(()=>{});
  fs.rmSync(tmpFile,{force:true});
 });
 const putRules=await fetch(baseUrl+'/emulator/v1/projects/'+project+':securityRules',{method:'PUT',headers:{'Content-Type':'application/json'},body:JSON.stringify({rules:{files:[{name:'security.rules',content:composed.rules}]}})});
 a.equal(putRules.status,200);
 const report=await putRules.json();a(!report.issues?.some(i=>i.severity==='ERROR'),JSON.stringify(report));
 const batch=db.batch();for(const [p,v] of Object.entries(records))batch.set(db.doc(p),v);await batch.commit();
 const docUrl=baseUrl+'/v1/projects/'+project+'/databases/(default)/documents';
 for(const token of [null,idToken]){
  const headers={'Content-Type':'application/json',...(token?{Authorization:'Bearer '+token}:{})};
  for(const [p,expected] of [['publicPages/about',200],['publicPages/home',404],['publicPages/EIXOS_2026_EIXO_01',200],['publicPages/EIXOS_SYN_DRAFT',403],['publicTimeline/'+id,200],['publicDocuments/'+id,200],['canonicalEditorial/EIXOS_DRAFT',403],['memberFunctions/VIG-001',403],['commandLeases/a',403],['editorialControl/current',403]]){
   a.equal((await fetch(docUrl+'/'+p,{headers})).status,expected,p+' auth='+!!token);
  }
  a.equal((await fetch(docUrl+'/portalAccessStatus/'+localId,{headers})).status,token?200:403);
  for(const p of ['publicPages/about','publicTimeline/'+id,'publicDocuments/'+id,'canonicalEditorial/EIXOS_DRAFT','editorialControl/current','portalAccessStatus/'+localId]){
   a.equal((await fetch(docUrl+'/'+p,{method:'PATCH',headers,body:JSON.stringify({fields:{tamper:{booleanValue:true}}})})).status,403,'write '+p);
  }
 }
});
