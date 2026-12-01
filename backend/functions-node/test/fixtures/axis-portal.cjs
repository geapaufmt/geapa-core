'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),{pathToFileURL}=require('node:url');
const {registerHooks,createRequire}=require('node:module');

// Exercise the actual built Portal against the shared Core executor. Only the
// network, Firebase token issuance and read-only public SDK are replaced.
module.exports=async function exercisePortal(portal,{call,options,get,readAct}){
 const {JSDOM}=createRequire(path.resolve(portal,'package.json'))('jsdom');
 const dom=new JSDOM('<main id="placeholder-content"></main>',{url:'https://synthetic.invalid',pretendToBeVisual:true});
 const {window}=dom,assets=path.resolve(portal,'dist/dev/assets'),url=p=>pathToFileURL(path.join(assets,p)).href;
 for(const key of ['window','document','HTMLElement','Element','HTMLInputElement','HTMLFormElement','HTMLSelectElement','FormData','CustomEvent','MutationObserver','requestAnimationFrame'])globalThis[key]=key==='window'?window:window[key];
 const moduleUrl=src=>'data:text/javascript,'+encodeURIComponent(src);
 const hook=registerHooks({resolve(specifier,context,next){
  if(specifier.startsWith('/assets/'))return {url:url(specifier.slice(8)),shortCircuit:true};
  if(specifier.endsWith('/dev-app-check.mjs')||specifier==='./dev-app-check.mjs')return {url:moduleUrl("export async function devAppCheck(){return 'SYN_LOCAL'}"),shortCircuit:true};
  if(specifier.startsWith('https://www.gstatic.com/firebasejs/')&&specifier.endsWith('/firebase-app.js'))return {url:moduleUrl('export const getApps=()=>[],initializeApp=()=>({});'),shortCircuit:true};
  if(specifier.startsWith('https://www.gstatic.com/firebasejs/')&&specifier.endsWith('/firebase-firestore.js'))return {url:moduleUrl('export const initializeFirestore=()=>({}),doc=(_,p)=>p,getDocFromServer=globalThis.axisPublicTestRead;'),shortCircuit:true};
  return next(specifier,context);
 }});
 const publicPaths=[];
 globalThis.axisPublicTestRead=async p=>{assert.match(p,/^publicPages\//);publicPaths.push(p);const data=await get(p);return {exists:()=>!!data,data:()=>data};};
 const ticket={uid:'CF_ADMIN',generation:1};
 const auth={uid:ticket.uid,capture:()=>ticket,assert:t=>assert.equal(t,ticket),token:async()=>options.token,listeners:new Set(),pending:new Set()};
 const traces=[];
 const fetchImpl=async (address,init)=>{
  const response=value=>({ok:true,json:async()=>value});
  if(address==='/firebase-config.json')return response({projectId:'geapa-convergencia-dev',authDomain:'geapa-convergencia-dev.firebaseapp.com',apiKey:'AIza'+'x'.repeat(35),appId:'1:520248492623:web:abc',messagingSenderId:'520248492623'});
  if(address==='/assets/act-command/act-flow-executor-routes.json')return response(JSON.parse(fs.readFileSync(path.join(assets,'act-command/act-flow-executor-routes.json'),'utf8')));
  const {action,request}=JSON.parse(init.body);
  assert.equal(init.headers.Authorization,'Bearer '+options.token);assert.equal(init.headers['X-Firebase-AppCheck'],'SYN_LOCAL');
  traces.push(action);
  return response(action==='actRead'?await readAct({...options,body:{action,request}}):await call(action,request));
 };
 const originalFetch=globalThis.fetch;globalThis.fetch=fetchImpl;
 const query=s=>window.document.querySelector(s);
 const until=async predicate=>{for(let i=0;i<200;i++){if(predicate())return;await new Promise(resolve=>setTimeout(resolve,20));}throw Error('Portal: '+window.document.body.textContent.slice(-1400)+'; transport '+traces.join(','));};
 let route='admin-eixos-tematicos';
 try{
  const {createActBrowserClient}=await import(url('act-command/act-browser-client.mjs'));
  window.PortalGeapaApi=createActBrowserClient({auth,db:{app:{options:{projectId:'geapa-convergencia-dev'}}},sdk:{},storage:window.sessionStorage,fetchImpl,enabled:true});
  window.PortalGeapaNavigation={getRotaAtual:()=>route};
  await import(url('act-ui/axis-directory.mjs'));await until(()=>query('[data-axis-new]'));
  query('[data-axis-new]').click();const form=query('[data-axis-edit-form]');
  for(const [field,value] of Object.entries({name:'Solo sintético',shortName:'Solo',formLabel:'Solo',summary:'Resumo sintético',scope:'Escopo sintético',examples:'Exemplo sintético',keywords:'solo',disciplines:'Agronomia',administrativeNotes:'NOTA_INTERNA_UI'}))form.elements.namedItem(field).value=value;
  form.requestSubmit();query('[data-axis-save-draft]').click();
  await until(()=>query('[data-axis-publish-open]:not(:disabled)'));
  query('[data-axis-publish-open]').click();
  const publish=query('[data-axis-publish-form]');publish.elements.basis.value='Decisão sintética da Diretoria';
  publish.requestSubmit();await until(()=>query('[data-axis-vote-form]'));
  query('[data-axis-vote-form]').requestSubmit();await until(()=>query('[data-axis-enact]'));
  query('[data-axis-enact]').click();await until(()=>query('[data-axis-count]')?.textContent.includes('versão 4'));
  assert.equal((await get('canonicalEditorial/EIXOS_REV_4')).deliberation.rule,'ABSOLUTE_MAJORITY');
  route='eixos-tematicos';document.dispatchEvent(new window.Event('portal:navigationchange'));
  await until(()=>query('[data-axis-public]'));assert.match(document.body.textContent,/Solo sintético/);
  assert.equal(query('[data-axis-new]'),null);assert.doesNotMatch(document.body.textContent,/ATA_PRIVADA|NOTA_INTERNA/);
  assert.equal(publicPaths.length,11);assert.equal(traces.filter(a=>a==='execute').length,4);
 }finally{route='';document.dispatchEvent(new window.Event('portal:navigationchange'));hook.deregister();window.close();globalThis.fetch=originalFetch;delete globalThis.axisPublicTestRead;}
};
