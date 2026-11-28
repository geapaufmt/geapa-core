'use strict';
// Local synthetic rehearsal only. Actual executor + Firestore + Auth Emulator;
// App Check issuance is simulated, never an alternate deployed entry point.
const fs=require('node:fs'),path=require('node:path'),http=require('node:http');
const root=path.resolve(process.env.GEAPA_AXIS_PORTAL_ROOT||path.resolve(__dirname,'../../../../../geapa-portal-eixos'),'dist/dev');
const cleanup=[];
(async()=>{
 const h=await require('./axis-native.cjs')({after:fn=>cleanup.push(fn)},{voters:3,realAuth:true});
 const {execute}=require('../../src/executor.cjs');
 const projection=h.run('v=>f4AxisContent_().publish(v,{contentHash:v.contentHash,revision:v.revision},new Date().toISOString())',h.v);
 for(const p of [projection.index,...projection.pages])await h.db.doc('publicPages/'+p.id).set(p);
 const html=`<!doctype html><html lang="pt-BR"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Eixos · Ensaio sintético local</title>
 <style>body{font-family:Arial,sans-serif;margin:24px;background:#f5f7f5;color:#183b30}button,input,select,textarea{font:inherit;padding:8px;margin:5px}label{display:block}textarea{width:90%}.geapa-axis-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:16px}.geapa-record-card{background:white;border:1px solid #becdc5;border-radius:12px;padding:18px}.modal-backdrop{position:fixed;inset:0;background:#0008;z-index:10;overflow:auto;padding:30px}.modal-panel{max-width:800px;margin:auto;background:white;padding:25px}.modal-backdrop[hidden]{display:none}fieldset{border:0}.modal-topbar{display:flex;justify-content:space-between}button{cursor:pointer}</style>
 <h1>Ensaio sintético local · Eixos V1</h1><p>Firestore e Auth Emulator. App Check simulado. Sem acesso remoto.</p><nav><button id="admin">Gestão</button><button id="public">Consulta pública</button><label>Sessão sintética<select id="account"><option value="CF_ADMIN">Presidência</option><option value="CF_VOTER_2">Vice-presidência</option><option value="CF_VOTER_3">Diretoria administrativa</option></select></label><button id="logout">Encerrar sessão</button></nav><main id="placeholder-content"></main><script type="module" src="/rehearsal.mjs"></script></html>`;
 const script=`import {createActBrowserClient} from '/assets/act-command/act-browser-client.mjs';
 let ticket=null,route='admin-eixos-tematicos';const auth={get uid(){return ticket?.uid||null},capture:()=>ticket,assert:t=>{if(!ticket||t!==ticket)throw Error('SESSION_CHANGED')},token:async t=>{auth.assert(t);return ticket.token},listeners:new Set(),pending:new Set()};
 const nativeFetch=window.fetch.bind(window);const fetchImpl=async(url,init)=>{if(String(url).includes('cloudfunctions.net'))return nativeFetch('/command',init);return nativeFetch(url,init)};
 window.PortalGeapaApi=createActBrowserClient({auth,db:{app:{options:{projectId:'geapa-convergencia-dev'}}},sdk:{},storage:sessionStorage,fetchImpl,enabled:true});window.PortalGeapaNavigation={getRotaAtual:()=>route};
 const clear=()=>{ticket=null;for(const p of auth.pending)p.abort();document.dispatchEvent(new Event('portal:act-session-cleared'));};
 async function login(){clear();const s=await(await nativeFetch('/session?actor='+document.querySelector('#account').value)).json();ticket={...s,generation:Date.now()};document.dispatchEvent(new Event('portal:navigationchange'));}
 document.querySelector('#account').onchange=login;document.querySelector('#logout').onclick=clear;
 document.querySelector('#admin').onclick=()=>{route='admin-eixos-tematicos';document.dispatchEvent(new Event('portal:navigationchange'))};document.querySelector('#public').onclick=()=>{route='eixos-tematicos';document.dispatchEvent(new Event('portal:navigationchange'))};
 await login();await import('/assets/act-ui/axis-directory.mjs');`;
 const server=http.createServer(async(req,res)=>{
  try{
   const url=new URL(req.url,'http://127.0.0.1:4189');res.setHeader('Cache-Control','no-store');
   const json=v=>{res.setHeader('Content-Type','application/json');res.end(JSON.stringify(v));};
   if(url.pathname==='/session'){
    const actor=url.searchParams.get('actor');if(!['CF_ADMIN','CF_VOTER_2','CF_VOTER_3'].includes(actor))throw Error('SYNTHETIC_ACTOR_REQUIRED');
    h.setUid(actor);const token=h.options.token,claims=await h.options.auth.verifyIdToken(token,true);return json({uid:claims.uid,token});
   }
   if(url.pathname==='/command'){
    if(req.method!=='POST')throw Error('POST_REQUIRED');let raw='';for await(const part of req){raw+=part;if(raw.length>100000)throw Error('REQUEST_TOO_LARGE');}
    const body=JSON.parse(raw),options={...h.options,token:String(req.headers.authorization||'').replace(/^Bearer /,''),appCheckToken:req.headers['x-firebase-appcheck'],body};
    return json(body.action==='actRead'?await h.readAct(options):await execute(options));
   }
   if(url.pathname==='/published'){const index=await h.get('publicPages/eixos-tematicos');return json({index,pages:await Promise.all(index.sections.map(s=>h.get('publicPages/'+s.id)))});}
   if(url.pathname==='/firebase-config.json')return json({projectId:'geapa-convergencia-dev',authDomain:'geapa-convergencia-dev.firebaseapp.com',apiKey:'AIza'+'x'.repeat(35),appId:'1:520248492623:web:abc',messagingSenderId:'520248492623'});
   if(url.pathname==='/'){res.setHeader('Content-Type','text/html; charset=utf-8');return res.end(html);}
   const overrides={'/rehearsal.mjs':script,'/assets/act-command/dev-app-check.mjs':"export async function devAppCheck(){return 'SYN_LOCAL'}",'/assets/act-command/axis-public.mjs':"export async function readPublicAxes(){const r=await fetch('/published');if(!r.ok)throw Error('READ_FAILED');return r.json()}"};
   if(overrides[url.pathname]){res.setHeader('Content-Type','text/javascript');return res.end(overrides[url.pathname]);}
   const file=path.resolve(root,'.'+url.pathname);if(!file.startsWith(root+path.sep)||!fs.statSync(file).isFile())throw Error('NOT_FOUND');
   res.setHeader('Content-Type',file.endsWith('.json')?'application/json':file.endsWith('.css')?'text/css':'text/javascript');res.end(fs.readFileSync(file));
  }catch(e){res.statusCode=400;res.setHeader('Content-Type','application/json');res.end(JSON.stringify({ok:false,error:e.code||e.message,message:e.message}));}
 });server.listen(4189,'127.0.0.1',()=>console.log('AXIS_NATIVE_BROWSER_READY http://127.0.0.1:4189'));
 process.on('SIGINT',async()=>{server.close();for(const fn of cleanup)await fn();process.exit(0);});
})().catch(e=>{console.error(e);process.exitCode=1;});
