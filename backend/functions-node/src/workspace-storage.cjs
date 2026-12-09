'use strict';
// Transport only. Authorization, ownership and durable effect transitions belong
// to the canonical Core. Session URLs are secrets and must remain server-side.
const crypto=require('node:crypto');
const {fail,PROJECT,SERVICE_ACCOUNT}=require('./environment.cjs');
const BUCKET=PROJECT+'.firebasestorage.app',PREFIX=require('./runtime-profile.cjs').profile.prefix,MAXIMUM=50*1024*1024,CHUNK=4*1024*1024;
const ORIGIN='https://storage.googleapis.com';
const TYPES=new Set(['application/pdf','application/vnd.ms-powerpoint','application/vnd.openxmlformats-officedocument.presentationml.presentation','application/vnd.oasis.opendocument.presentation','image/jpeg','image/png','image/webp','application/msword','application/vnd.openxmlformats-officedocument.wordprocessingml.document']);
const ZIP_MIMES=new Set(['application/vnd.openxmlformats-officedocument.presentationml.presentation','application/vnd.oasis.opendocument.presentation','application/vnd.openxmlformats-officedocument.wordprocessingml.document']);
const OLE_MIMES=new Set(['application/vnd.ms-powerpoint','application/msword']);
const PUBLIC_EDITORIAL_RE=/^public-editorial\/(dev|prod)\/edm_[a-f0-9]{28}$/;
/**
 * Validates container/file signature against expected MIME using leading bytes only.
 */
function hasValidMagicBytes(head,mime){
 if(!Buffer.isBuffer(head)||!head.length||typeof mime!=='string')return false;
 if(mime==='application/pdf')return head.length>=5&&head.subarray(0,5).toString('latin1')==='%PDF-';
 if(mime==='image/jpeg')return head.length>=3&&head[0]===0xff&&head[1]===0xd8&&head[2]===0xff;
 if(mime==='image/png')return head.length>=8&&head.subarray(0,8).equals(Buffer.from([0x89,0x50,0x4e,0x47,0x0d,0x0a,0x1a,0x0a]));
 if(mime==='image/webp')return head.length>=12&&head.subarray(0,4).toString('latin1')==='RIFF'&&head.subarray(8,12).toString('latin1')==='WEBP';
 if(ZIP_MIMES.has(mime))return head.length>=4&&head[0]===0x50&&head[1]===0x4b&&head[2]===0x03&&head[3]===0x04;
 if(OLE_MIMES.has(mime))return head.length>=8&&head.subarray(0,8).equals(Buffer.from([0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1]));
 return false;
}
function isEditorialObject(name){
 return typeof name==='string'&&(new RegExp('^'+PREFIX.replace('/','\\/')+'editorial\\/(media|thumbs)\\/edm_[a-f0-9]{28}$').test(name)||PUBLIC_EDITORIAL_RE.test(name));
}
function editorialPlan(p){
 const keys=p?Object.keys(p).sort().join():'';
 if(!p||(keys!=='descriptor,editorial,effectId,objectName'&&keys!=='cacheControl,descriptor,editorial,effectId,objectName')||p.editorial!==true||!/^[a-f0-9]{32}$/.test(p.effectId)||!isEditorialObject(p.objectName))fail('DESTINATION_INVALID');
 const d=p.descriptor;
 if(!d||Object.keys(d).sort().join()!=='mime,name,sha256,size'||typeof d.name!=='string'||!d.name.trim()||d.name.length>240||/[\x00-\x1f\x7f]/.test(d.name)||!['image/jpeg','image/png','image/webp'].includes(d.mime)||!Number.isSafeInteger(d.size)||d.size<1||d.size>3145728||!/^[a-f0-9]{64}$/.test(d.sha256))fail('VALIDATION_ERROR');
 return p;
}
function plan(p,readOnly=false){
 if(p?.editorial===true)return editorialPlan(p);
 if(!p||Object.keys(p).sort().join()!=='descriptor,effectId,objectName'||!/^[a-f0-9]{32}$/.test(p.effectId)||p.objectName!==PREFIX+p.effectId&&!(readOnly&&require('./environment.cjs').PRODUCTION&&p.objectName==='act-history/'+p.effectId))fail('DESTINATION_INVALID');
 const d=p.descriptor;
 if(!d||Object.keys(d).sort().join()!=='mime,name,sha256,size'||typeof d.name!=='string'||!d.name.trim()||d.name.length>240||/[\x00-\x1f\x7f]/.test(d.name)||!TYPES.has(d.mime)||!Number.isSafeInteger(d.size)||d.size<1||d.size>MAXIMUM||!/^[a-f0-9]{64}$/.test(d.sha256))fail('VALIDATION_ERROR');
 return p;
}
function session(uri){
 let u;try{u=new URL(uri);}catch{fail('DESTINATION_INVALID');}
 if(u.origin!==ORIGIN||u.username||u.password||u.hash||u.pathname!=='/upload/storage/v1/b/'+BUCKET+'/o'||u.searchParams.get('uploadType')!=='resumable'||!u.searchParams.get('upload_id'))fail('DESTINATION_INVALID');
 return u.href;
}
function provider({token,fetchImpl=fetch,timeoutMs=45000}){
 if(typeof token!=='function')fail('CONFIG_CAPABILITY_DISABLED');
 async function call(url,method,headers={},body){
  return fetchImpl(url,{method,headers:{Authorization:'Bearer '+await token(),...headers},body,redirect:'manual',signal:AbortSignal.timeout(timeoutMs)});
 }
 const resource=(p,readOnly=false)=>ORIGIN+'/storage/v1/b/'+BUCKET+'/o/'+encodeURIComponent(plan(p,readOnly).objectName);
 async function initiate(p){
  plan(p);
  // A precondition makes even an abandoned/duplicate upload session unable to
  // overwrite a completed object. The fixed length bounds each session.
  // Bucket IAM and the authenticated Core enforce access. Object ACLs are
  // unnecessary and rejected by uniform-access buckets.
  const cc=p.editorial===true&&p.cacheControl==='PUBLIC'&&PUBLIC_EDITORIAL_RE.test(p.objectName)?'public, max-age=300, must-revalidate':'private, no-store';
  const r=await call(ORIGIN+'/upload/storage/v1/b/'+BUCKET+'/o?uploadType=resumable&ifGenerationMatch=0','POST',{'Content-Type':'application/json','X-Upload-Content-Type':p.descriptor.mime,'X-Upload-Content-Length':String(p.descriptor.size)},JSON.stringify({name:p.objectName,contentType:p.descriptor.mime,cacheControl:cc,metadata:{environment:require('./runtime-profile.cjs').profile.environment,effectId:p.effectId,sha256:p.descriptor.sha256}}));
  if(r.status!==200)fail('RECONCILIATION_REQUIRED');
  return {sessionUri:session(r.headers.get('location'))};
 }
 async function progress(p,uri){
  plan(p);const r=await call(session(uri),'PUT',{'Content-Length':'0','Content-Range':'bytes */'+p.descriptor.size});
  if(r.status===200||r.status===201)return {state:'UPLOADED',offset:p.descriptor.size};
  if(r.status===404||r.status===410)return {state:'UNKNOWN',offset:null};
  if(r.status!==308)fail('RECONCILIATION_REQUIRED');
  const range=r.headers.get('range');if(range&&!/^bytes=0-\d+$/.test(range))fail('UNRESOLVED_DEPENDENCY');
  const offset=range?Number(range.slice(8))+1:0;
  if(!Number.isSafeInteger(offset)||offset<0||offset>=p.descriptor.size)fail('UNRESOLVED_DEPENDENCY');
  return {state:'UPLOADING',offset};
 }
 async function chunk(p,uri,offset,bytes){
  plan(p);if(!Buffer.isBuffer(bytes)||!bytes.length||bytes.length>CHUNK||!Number.isSafeInteger(offset)||offset<0||offset%262144||offset+bytes.length>p.descriptor.size||(offset+bytes.length<p.descriptor.size&&bytes.length%262144))fail('VALIDATION_ERROR');
  const r=await call(session(uri),'PUT',{'Content-Type':p.descriptor.mime,'Content-Length':String(bytes.length),'Content-Range':`bytes ${offset}-${offset+bytes.length-1}/${p.descriptor.size}`},bytes);
  if(r.status===200||r.status===201)return {state:'UPLOADED',offset:p.descriptor.size};
  if(r.status===308){
   const range=r.headers?.get?.('range');
   if(range&&/^bytes=0-\d+$/.test(range)){
    const nextOffset=Number(range.slice(8))+1;
    if(Number.isSafeInteger(nextOffset)&&nextOffset>0&&nextOffset<p.descriptor.size)return {state:'UPLOADING',offset:nextOffset};
   }
   return {state:'UPLOADING',offset:null};
  }
  return {state:'UNKNOWN',offset:null};
 }
 function metadata(p,d){
  if(d?.bucket!==BUCKET||d.name!==p.objectName||d.metadata?.environment!==require('./runtime-profile.cjs').profile.environment||d.metadata.effectId!==p.effectId||d.metadata.sha256!==p.descriptor.sha256||String(d.size)!==String(p.descriptor.size)||d.contentType!==p.descriptor.mime||!/^\d+$/.test(d.generation)||d.metadata.firebaseStorageDownloadTokens||!d.md5Hash)fail('UNRESOLVED_DEPENDENCY');
  return d;
 }
 async function inspect(p){
  const r=await call(resource(p),'GET');
  if(r.status===404)return {outcome:'UNKNOWN',reason:'OBJECT_NOT_OBSERVED'};
  if(r.status!==200)fail('RECONCILIATION_REQUIRED');
  const d=metadata(p,await r.json());
  // Never trust the client-provided SHA stored in object metadata. Read and hash
  // the immutable generation once before producing a trusted upload receipt.
  const media=await call(resource(p)+'?alt=media&generation='+d.generation,'GET');
  if(media.status!==200)fail('RECONCILIATION_REQUIRED');
  const sha=crypto.createHash('sha256'),md5=crypto.createHash('md5'),headChunks=[];let size=0,headBytes=0;
  for await(const chunkBytes of media.body||[]){
   const buf=Buffer.isBuffer(chunkBytes)?chunkBytes:Buffer.from(chunkBytes);
   size+=buf.length;if(size>p.descriptor.size)fail('UNRESOLVED_DEPENDENCY');
   if(headBytes<16){const take=buf.subarray(0,16-headBytes);headChunks.push(take);headBytes+=take.length;}
   sha.update(buf);md5.update(buf);
  }
  const head=Buffer.concat(headChunks,headBytes);
  if(!hasValidMagicBytes(head,d.contentType))fail('VALIDATION_ERROR');
  const digest=sha.digest('hex'),sum=md5.digest('base64');
  if(size!==p.descriptor.size||digest!==p.descriptor.sha256||sum!==d.md5Hash)fail('UNRESOLVED_DEPENDENCY');
  return {outcome:'CONFIRMED',provider:'GOOGLE_CLOUD_STORAGE',externalId:p.objectName,versionId:d.generation,providerVersion:d.metageneration,sha256:digest,md5:Buffer.from(sum,'base64').toString('hex'),size,mime:d.contentType,bucket:BUCKET};
 }
 async function downloadRange(p,generation,offset,length){
  plan(p,true);if(!/^\d+$/.test(generation)||!Number.isSafeInteger(offset)||offset<0||!Number.isSafeInteger(length)||length<1||length>CHUNK||offset+length>p.descriptor.size)fail('VALIDATION_ERROR');
  const r=await call(resource(p,true)+'?alt=media&generation='+generation,'GET',{Range:`bytes=${offset}-${offset+length-1}`});
  if(r.status!==206&&!(r.status===200&&offset===0&&length===p.descriptor.size))fail('UNRESOLVED_DEPENDENCY');
  const parts=[];let count=0;for await(const b of r.body||[]){count+=b.length;if(count>length)fail('UNRESOLVED_DEPENDENCY');parts.push(Buffer.from(b));}
  if(count!==length)fail('UNRESOLVED_DEPENDENCY');return Buffer.concat(parts);
 }
 async function deletePublicObject(objectName){
  if(!PUBLIC_EDITORIAL_RE.test(objectName||''))fail('DESTINATION_INVALID');
  const r=await call(ORIGIN+'/storage/v1/b/'+BUCKET+'/o/'+encodeURIComponent(objectName),'DELETE');
  if(![200,204,404].includes(r.status))fail('RECONCILIATION_REQUIRED');
  return {deleted:r.status!==404};
 }
 return Object.freeze({initiate,progress,chunk,inspect,downloadRange,deletePublicObject});
}
let cachedProvider={key:null,promise:null,instance:null};
function resetRuntimeProviderCache(){cachedProvider={key:null,promise:null,instance:null};}
async function runtimeProvider(){
 const {fence,metadataIdentity}=require('./environment.cjs');if(fence().emulator)fail('DESTINATION_INVALID');
 const cacheKey=`${PROJECT}|${BUCKET}|${PREFIX}|${SERVICE_ACCOUNT}`;
 if(cachedProvider.key===cacheKey&&cachedProvider.instance)return cachedProvider.instance;
 if(cachedProvider.key===cacheKey&&cachedProvider.promise)return cachedProvider.promise;
 const initPromise=(async()=>{
  await metadataIdentity();
  const {GoogleAuth,Compute}=require('google-auth-library'),auth=new GoogleAuth({projectId:PROJECT,scopes:['https://www.googleapis.com/auth/devstorage.read_write']}),client=await auth.getClient();
  if(!(client instanceof Compute))fail('DESTINATION_INVALID');
  const inst=provider({token:async()=>{try{const t=await client.getAccessToken();if(!t?.token){resetRuntimeProviderCache();fail('DESTINATION_INVALID');}return t.token;}catch(err){resetRuntimeProviderCache();if(err?.code==='DESTINATION_INVALID')throw err;fail('DESTINATION_INVALID');}}});
  cachedProvider={key:cacheKey,promise:null,instance:inst};
  return inst;
 })();
 cachedProvider={key:cacheKey,promise:initPromise,instance:null};
 try{return await initPromise;}catch(err){resetRuntimeProviderCache();throw err;}
}
module.exports={BUCKET,PREFIX,MAXIMUM,CHUNK,hasValidMagicBytes,plan,session,provider,runtimeProvider,resetRuntimeProviderCache};
