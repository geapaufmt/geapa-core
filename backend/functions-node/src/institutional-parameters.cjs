'use strict';
const {Store,decode}=require('./firestore.cjs'),{createDomain}=require('./domain.cjs'),{authenticate,appCheckGate}=require('./auth.cjs'),{fence,fail,PROJECT,EXECUTOR,ROOT}=require('./environment.cjs');
const CONFIGURABLE_IDS=new Set(['ATIVIDADES_DESTACAR_PROXIMA','ATIVIDADES_ITENS_POR_PAGINA','APRESENTACOES_ITENS_POR_PAGINA','CICLOS_ITENS_POR_PAGINA','PORTAL_MIDIA_TAMANHO_MAX_KB','PORTAL_MIDIA_RESOLUCAO_MAX','PORTAL_MIDIA_QUALIDADE_WEBP','PORTAL_MIDIA_ITENS_POR_PAGINA','ATAS_PRAZO_CIENCIA_AUSENTES_HORAS']);
const PAGINATION_IDS=new Set(['ATIVIDADES_ITENS_POR_PAGINA','APRESENTACOES_ITENS_POR_PAGINA','CICLOS_ITENS_POR_PAGINA']);
class ParameterStore extends Store{
 guard(){const c=this.hostRead('institutionalParameterControl/current');if(c?.projectId!==PROJECT||c.schemaVersion!=='institutional-parameter-control-v1'||c.executor!==EXECUTOR||c.publicationEnabled!==false||!c.actorUids?.includes(this.identity.uid)||c.appCheck?.mode!=='REQUIRED')fail('PILOT_DISABLED');if(this.pinned&&JSON.stringify(c)!==this.pinned)fail('ACCESS_REVOKED');this.pinned=JSON.stringify(c);this.control=c;return c;}
 io(raw){if(JSON.parse(raw).kind==='pilotConfig')return JSON.stringify({root:ROOT,shared:true,executor:EXECUTOR,settings:{commands:[],policyIds:[],jobs:[]}});return super.io(raw);}
 validateWrites(s){
  if(!s.writes.length)return;
  const id=this.parameterId||'ATIVIDADES_DESTACAR_PROXIMA';
  if(!CONFIGURABLE_IDS.has(id)||this.action!=='institutionalParameterExecute'||s.writes.length<6||s.writes.length>9)fail('PILOT_WRITE_DENIED');
  const fencePath=(id==='ATIVIDADES_ITENS_POR_PAGINA'||id==='CICLOS_ITENS_POR_PAGINA')?'portalReaderResourceFences/cycles_catalog':id==='APRESENTACOES_ITENS_POR_PAGINA'?'portalReaderResourceFences/activities':null;
  const allowed=new Set(['institutionalOperationalParameters/'+id,'institutionalParameterProposals/'+this.proposalId,'institutionalParameterHistory/'+id,'institutionalParameterRate/'+require('crypto').createHash('sha256').update(JSON.stringify(this.identity.uid)).digest('hex').slice(0,32),'commandExecutorOwners/'+this.operationId,'institutionalParameterReceipts/'+this.operationId,'institutionalParameterAudit/'+this.operationId,...(fencePath?[fencePath]:[]),...(PAGINATION_IDS.has(id)?['portalReaderControl/current']:[])]);
  for(const w of s.writes){
   if(w.mode!=='set'||!allowed.has(w.path))fail('PILOT_WRITE_DENIED');
   const d=decode(w.data);
   if(w.path.startsWith('institutionalOperationalParameters/')&&d.revision!==(this.hostRead(w.path)?.revision||0)+1)fail('REVISION_CONFLICT');
   if(fencePath&&w.path===fencePath&&d.revision!==(this.hostRead(w.path)?.revision||0)+1)fail('REVISION_CONFLICT');
   if(w.path==='portalReaderControl/current'&&d.generation!==(this.hostRead(w.path)?.generation||0)+1)fail('REVISION_CONFLICT');
   if(/^(commandExecutorOwners|institutionalParameterReceipts|institutionalParameterAudit)\//.test(w.path)&&(d.ownerUid!==this.identity.uid||d.executor!==EXECUTOR||this.hostRead(w.path)))fail('OPERATION_CONFLICT');
  }
 }
}
async function changeInstitutionalParameter({db,auth,appCheck,token,appCheckToken,origin,body,hooks={},gateRecheck=null}){
 const started=performance.now();
 if(!fence().emulator&&Object.keys(hooks).length)fail('DESTINATION_INVALID');
 if(!body||Object.keys(body).sort().join()!=='action,request'||!['institutionalParameterPreview','institutionalParameterExecute','institutionalParameterStatus'].includes(body.action))fail('COMMAND_TYPE_INVALID');
 const identity=await authenticate(auth,token),store=new ParameterStore(db,identity),domain=createDomain(x=>store.io(x));
 store.action=body.action;store.operationId=body.request?.operationId;store.parameterId=body.request?.input?.parameterId;store.proposalId=body.request?.input?.action==='PROPOSE'?store.operationId:body.request?.input?.proposalId;
 const run=(fn,x)=>JSON.parse(domain.run(fn,x));
 run('(x)=>{nodeIdentity(x);return null}',identity);
 await store.read(()=>store.guard());
 await appCheckGate(appCheck,appCheckToken,store.control,origin);
 store.beforeWrites=gateRecheck?(tx=>gateRecheck(tx)):null;
 store.beforeCommit=async()=>{await hooks.beforeCommit?.();await authenticate(auth,token);await appCheckGate(appCheck,appCheckToken,store.control,origin);if(gateRecheck)await gateRecheck();};
 const result=await store.transaction(()=>run('(x)=>{const M=f4InstitutionalParameters_(),o={config:nodeConfig,identity:nodeActor,clock:Date.now};if(x.action==="institutionalParameterPreview"){f4Core_().exact(x.request,["operationId","input"]);f4Core_().need(f4Core_().op(x.request.operationId),"COMMAND_PAYLOAD_INVALID");const preview=M.preview(nodeTx,o,x.request.input),r={operationId:x.request.operationId,input:x.request.input,documentHash:preview.documentHash,epoch:preview.epoch,controlRevision:preview.controlRevision,validUntil:preview.validUntil};return {preview,request:{...r,digest:M.digest(nodeConfig,nodeActor.uid,r)}};}return M[x.action==="institutionalParameterExecute"?"execute":"status"](nodeTx,o,x.request);}',body));
 await hooks.afterCommit?.();
 await authenticate(auth,token);
 return {result,metrics:{...store.metrics,totalMs:performance.now()-started}};
}
module.exports={ParameterStore,changeInstitutionalParameter};
