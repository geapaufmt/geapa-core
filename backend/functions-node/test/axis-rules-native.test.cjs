'use strict';
const {test}=require('node:test'),a=require('node:assert/strict'),fs=require('node:fs');
test('emulator fixture denies direct canonical reads and writes, including authenticated clients',{
 skip:process.env.GEAPA_AXIS_FIRESTORE_EMULATOR_TEST!=='1'
},async t=>{
 const h=await require('./fixtures/axis-native.cjs')(t,{realAuth:true});
 const base='http://127.0.0.1:8187',project='demo-geapa-functions-local';
 const rules=await fetch(base+'/emulator/v1/projects/'+project+':securityRules',{
  method:'PUT',headers:{'Content-Type':'application/json'},
  body:JSON.stringify({rules:{files:[{name:'security.rules',content:fs.readFileSync(process.env.GEAPA_AXIS_RULES_FILE||(__dirname+'/firestore.rules'),'utf8')}]}})
 });
 a.equal(rules.status,200);const report=await rules.json();a(!report.issues?.some(i=>i.severity==='ERROR'),JSON.stringify(report));
 const url=base+'/v1/projects/'+project+'/databases/(default)/documents/canonicalEditorial/SYN_AXIS_DIRECT_DENIED';
 for(const authorization of [null,'Bearer '+h.options.token])for(const method of ['GET','PATCH']){
  const r=await fetch(url,{method,headers:{'Content-Type':'application/json',...(authorization?{Authorization:authorization}:{})},...(method==='PATCH'?{body:JSON.stringify({fields:{synthetic:{booleanValue:true}}})}:{})});
  a.equal(r.status,403,method+' '+await r.text());
 }
 // The server SDK still reaches the native database; its authority is checked by Core.
 a.equal((await h.read()).revision,1);
});
