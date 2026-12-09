'use strict';
// Adapter for the single canonical boundary. No business authorization here.
const {createDomain}=require('./domain.cjs');
function createContains(){
 const domain=createDomain(()=>{throw Error('UNEXPECTED_IO');});
 const evalMemos=new WeakMap();
 return function contains(get,scope,path,evalCtx){
  if(scope?.resourcePaths?.includes(path))return true;
  if(!scope?.operational)return false;
  let memo=null,memoKey=null;
  if(evalCtx&&typeof evalCtx==='object'&&!(evalCtx.writes&&evalCtx.writes.length)){
   memo=evalMemos.get(evalCtx);
   if(!memo){memo=new Map();evalMemos.set(evalCtx,memo);}
   memoKey=(scope.id||'')+'|'+(scope.revision??'')+'|'+path;
   if(memo.has(memoKey))return memo.get(memoKey);
  }
  const docs={};
  let incomplete=false;
  for(let i=0;i<96;i++){
   const out=JSON.parse(domain.run(x=>{const missing=[],get=p=>{if(!(p in x.docs)){missing.push(p);return null;}return x.docs[p];};const d=x.path.startsWith('jobOutbox/')?get(x.path):null;const ok=f4ActCycleBoundary_().contains(get,x.path,x.boundary,false)||!!d?.details?.administrativeRegistration?.presentationRef&&f4ActCycleBoundary_().containsHistoricalPresentation(get,x.path,x.boundary);return {ok,missing};},{docs,path,boundary:scope.operational}));
   if(!out.missing.length){
    if(memo&&!incomplete&&!(evalCtx.writes&&evalCtx.writes.length))memo.set(memoKey,out.ok);
    return out.ok;
   }
   for(const p of out.missing){
    const missingBefore=evalCtx?.missing?.size||0;
    docs[p]=get(p)||null;
    if(evalCtx?.missing&&evalCtx.missing.size>missingBefore)incomplete=true;
   }
  }return false;
 };
}
module.exports={createContains,contains:(...args)=>createContains()(...args)};
