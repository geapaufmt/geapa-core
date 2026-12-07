'use strict';
require('../src/local-network.cjs');
const {test}=require('node:test'),a=require('assert/strict'),fs=require('node:fs'),p=require('node:path'),crypto=require('node:crypto');
const {fixture}=require('./institutional-fixture.cjs');
const {PROJECT,DEMO,EXECUTOR,ROOT}=require('../src/environment.cjs');
const {EditorialStore}=require('../src/editorial-commands.cjs');
const {encode}=require('../src/firestore.cjs');

function setupEditorial(role='DIRETOR_COMUNICACAO',group='DIRETORIA',scope='COMUNICACAO'){
 const h=fixture('DIRETOR_ADMINISTRATIVO');
 h.docs['memberRoleCatalog/CARGO-001'].roleKey=role;
 h.docs['memberRoleCatalog/CARGO-001'].group=group;
 h.docs['memberFunctions/VIG-001'].scopeKey=scope;
 const policy={
  ...h.policy,
  id:'EDITORIAL_POLICY',
  actorSelector:{kind:'ROLE',roleKey:role,group,actorScope:scope},
  capabilities:['PUBLIC_CONTENT_MANAGE'],
  fieldMasks:{PUBLIC_CONTENT_MANAGE:['pages','timeline']},
  targets:{...h.policy.targets,allowedTargetScopes:['COMUNICACAO','ADMINISTRACAO','PRESIDENCIA'],allowedResources:['canonicalEditorial/pages','canonicalEditorial/timeline']}
 };
 h.docs['memberAuthzPolicies/EDITORIAL_POLICY']=policy;
 h.docs['editorialControl/current']={
  schemaVersion:'editorial-control-v1',
  projectId:PROJECT,
  commandType:'editorial.public.manage',
  enabled:true,
  executor:EXECUTOR,
  epoch:1,
  revision:1,
  actorUids:['CF_ADMIN'],
  policyIds:['EDITORIAL_POLICY'],
  availabilityMode:'TIMEBOXED',
  startsAt:h.now-1000,
  expiresAt:h.now+3600000,
  rateLimit:{windowMs:3600000,maxAdmissions:60},
  browserEnabled:true,
  appCheck:{mode:'REQUIRED',appIds:['SYN_APP']}
 };
 return h;
}

test('PUBLIC_CONTENT_MANAGE policy accepts Communication, Presidency and Administrative roles and rejects unrelated roles',()=>{
 const h=fixture();
 const cases=[
  ['DIRETOR_COMUNICACAO','DIRETORIA','COMUNICACAO',true],
  ['ASSESSOR_COMUNICACAO_1','ASSESSORIA','COMUNICACAO',true],
  ['ASSESSOR_COMUNICACAO_2','ASSESSORIA','COMUNICACAO',true],
  ['PRESIDENTE','DIRETORIA','PRESIDENCIA',true],
  ['VICE_PRESIDENTE','DIRETORIA','PRESIDENCIA',true],
  ['DIRETOR_ADMINISTRATIVO','DIRETORIA','ADMINISTRACAO',true],
  ['DIRETOR_RECURSOS_HUMANOS','DIRETORIA','RECURSOS_HUMANOS',false],
  ['TESOUREIRO','DIRETORIA','FINANCAS',false],
  ['DIRETOR_EXTENSAO','DIRETORIA','EXTENSAO',false],
  ['CONSELHEIRO_CONSULTIVO','CONSELHO','CONSELHO',false]
 ];
 for(const [roleKey,group,actorScope,expected] of cases){
  a.equal(JSON.parse(h.domain.run('(s)=>f4MemberAuthzContracts_().roleCapability("PUBLIC_CONTENT_MANAGE",s)',{roleKey,group,actorScope})),expected,roleKey);
 }
});

test('publicTimeline sanitizer and projection reject unsafe URLs, invalid years and script injection',()=>{
 const h=setupEditorial();
 const good=JSON.parse(h.domain.run('(x)=>f4Projections_().publicTimeline({sourceRevision:1,data:{id:"marco_1",schemaVersion:"geapa-public-v2.1",published:true,sanitized:true,year:2025,date:"14/05/2025",title:"Fundação <b>GEAPA</b>",description:"<script>alert(1)</script>Marco inicial",imageUrl:"https://firebasestorage.googleapis.com/v0/b/portal/o/foto.jpg",order:1,sourceHash:"a".repeat(64),updatedAt:new Date(x.now).toISOString(),revision:1}}).dto',{now:h.now}));
 a.equal(good.date,'2025-05-14');
 a.equal(good.title,'Fundação GEAPA');
 a.equal(good.description,'Marco inicial');
 a.throws(()=>h.domain.run('(x)=>f4Projections_().publicTimeline({sourceRevision:1,data:{id:"marco_1",schemaVersion:"geapa-public-v2.1",published:true,sanitized:true,year:1800,date:"",title:"X",description:"Y",imageUrl:"",order:1,sourceHash:"a".repeat(64),updatedAt:new Date(x.now).toISOString(),revision:1}})',{now:h.now}));
 a.equal(JSON.parse(h.domain.run('()=>f4Public_().url("javascript:alert(1)",true)')),'');
});

test('canonical editorial preview rejects invalid payloads and keeps publicPages untouched',()=>{
 const h=setupEditorial('ASSESSOR_COMUNICACAO_1','ASSESSORIA','COMUNICACAO');
 const op1=crypto.randomBytes(16).toString('hex');
 const input1={action:'PAGE_SAVE_DRAFT',pageId:'about',expectedRevision:0,content:{title:'Sobre o GEAPA',subtitle:'Agroecologia UFMT',sections:[{id:'sec_hero',type:'HERO',title:'Missão',subtitle:'',text:'<script>x</script>Promover agroecologia.',imageUrl:'https://firebasestorage.googleapis.com/v0/b/portal/o/hero.png',buttonText:'Eixos',buttonUrl:'#/eixos-tematicos',order:1,published:true}]}};
 const prev1=JSON.parse(h.domain.run('(x)=>{f4CommandExecutorId_=()=>"'+EXECUTOR+'";const M=f4EditorialCommands_(),o={config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now};const p=M.preview(nodeTx,o,x.input,x.op);const r={operationId:x.op,input:x.input,documentHash:p.documentHash,epoch:p.epoch,controlRevision:p.controlRevision,validUntil:p.validUntil};return {...r,digest:M.digest(o.config,"CF_ADMIN",r),publicUpdate:p.publicUpdate};}',{now:h.now,input:input1,op:op1}));
 a.equal(h.docs['publicPages/about'],undefined);
 a.equal(prev1.publicUpdate,false);
 a.equal(prev1.input.pageId,'about');
 a.equal(prev1.digest.length,64);
});

test('EditorialStore refuses writes during preview/status, rejects unpinned control and enforces path fence',()=>{
 Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:DEMO,FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});
 const s=new EditorialStore({projectId:DEMO,doc:x=>x},{uid:'CF_ADMIN'});
 s.action='editorialPreview';s.operationId='a'.repeat(32);
 a.throws(()=>s.validateWrites({writes:[{path:'publicPages/about',mode:'set',data:encode({})}]}),/PILOT_WRITE_DENIED/);
 s.action='editorialExecute';
 a.throws(()=>s.validateWrites({writes:[{path:'memberIdentities/PES-000001',mode:'set',data:encode({})}]}),/PILOT_WRITE_DENIED/);
});

test('navigation hints expose admin-conteudo-publico only when editorialControl enables an authorized actor',()=>{
 const h=setupEditorial();
 const hintsWithControl=JSON.parse(h.domain.run('(x)=>f4AdministrativeNavigationHints_({get:p=>f4Firestore_().connect(nodeConfig).get(p),identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},now:x.now,board:true,probe:()=>{throw Error("DENIED")}})',{now:h.now}));
 a.equal(hintsWithControl.routes['admin-conteudo-publico'],true);
 delete h.docs['editorialControl/current'];
 const hintsWithoutControl=JSON.parse(h.domain.run('(x)=>f4AdministrativeNavigationHints_({get:p=>f4Firestore_().connect(nodeConfig).get(p),identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},now:x.now,board:true,probe:()=>{throw Error("DENIED")}})',{now:h.now}));
 a.equal(hintsWithoutControl.routes['admin-conteudo-publico'],undefined);
});

test('runtime index.cjs exposes editorialPreview, editorialExecute, editorialStatus and actRead supports /admin/conteudo-publico',()=>{
 const idx=fs.readFileSync(p.resolve(__dirname,'../src/index.cjs'),'utf8');
 a(idx.includes("'editorialPreview','editorialExecute','editorialStatus'"));
 a(idx.includes("require('./editorial-commands.cjs').manageEditorial(options)"));
 const readers=fs.readFileSync(p.resolve(__dirname,'../src/act-readers.cjs'),'utf8');
 a(readers.includes('canonicalEditorial|canonicalEditorialHistory'));
 const {control}=require('../src/act-readers.cjs');
 const c={schemaVersion:'activity-projection-recovery-v1',projectId:PROJECT,namespace:ROOT,enabled:true,revision:1,startsAt:Date.now()-1000,expiresAt:Date.now()+60000,readModelCommands:[],policyIds:['SYNTHETIC_POLICY'],browserEnabled:true,appCheck:{mode:'REQUIRED',appIds:['SYNTHETIC_APP']},specializedReaders:{enabled:true,actorUids:['SYNTHETIC_ACTOR'],routes:['/admin/conteudo-publico']}};
 a.equal(control(c,'SYNTHETIC_ACTOR','/admin/conteudo-publico'),c);
});

test('editorial sanitizers restrict imageUrl to firebasestorage and bootstrap hints enforce live(edControl)',()=>{
 const h=setupEditorial();
 a.equal(JSON.parse(h.domain.run('()=>f4Public_().url("https://example.org/outside.png",true)')),'');
 a.equal(JSON.parse(h.domain.run('()=>f4Public_().url("https://firebasestorage.googleapis.com/v0/b/portal/o/a.png",true)')),'https://firebasestorage.googleapis.com/v0/b/portal/o/a.png');
 a.equal(JSON.parse(h.domain.run('()=>f4Public_().url("https://example.org/doc.pdf",false)')),'https://example.org/doc.pdf');
 h.docs['editorialControl/current'].expiresAt=h.now-1;
 a.throws(()=>h.domain.run('(x)=>f4InstitutionalBootstrapContext_({get:p=>f4Firestore_().connect(nodeConfig).get(p),identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},now:x.now})',{now:h.now}),/AUTHORIZATION_DENIED/);
});

test('compose-editorial-rules validates DEV/PROD releases and rejects drifted hashes',()=>{
 const {compose}=require('../scripts/compose-editorial-rules.cjs');
 const prodPrefix='rules_version = \'2\';\nservice cloud.firestore {\n  match /databases/{database}/documents {\n';
 const prodMid='    match /publicPages/{id} {\n      allow get: if resource.data.id == id && published(resource.data,\'geapa-public-v2.1\',[\'id\']) && resource.data.sections.size() <= 30;\n    }\n    // B02:\n  }\n}\n';
 a.throws(()=>compose({release:'projects/portal-geapa/releases/cloud.firestore',files:[{content:prodPrefix+prodMid}]}),/Rules source changed/);
 a.throws(()=>compose({release:'projects/unknown/releases/cloud.firestore',files:[{content:prodPrefix+prodMid}]}),/Unexpected rules release/);
});

test('editorial binary inspector validates PNG/JPEG/WebP dimensions and blocks SVG, polyglots and unstripped EXIF GPS',()=>{
 const {inspectImageBytes}=require('../src/editorial-media.cjs');
 function makePng(w,h){
  const buf=Buffer.alloc(37);
  Buffer.from([137,80,78,71,13,10,26,10]).copy(buf,0);
  buf.writeUInt32BE(13,8);buf.write('IHDR',12,4,'ascii');buf.writeUInt32BE(w,16);buf.writeUInt32BE(h,20);
  buf[24]=8;buf[25]=6;buf.writeUInt32BE(0,29);buf.write('IEND',33,4,'ascii');
  return Buffer.concat([buf.subarray(0,29),Buffer.from([0,0,0,0]),Buffer.from('IEND'),Buffer.from([0,0,0,0])]);
 }
 function makeWebpVp8l(w,h){
  const buf=Buffer.alloc(28);
  buf.write('RIFF',0,4,'ascii');buf.writeUInt32LE(20,4);buf.write('WEBP',8,4,'ascii');
  buf.write('VP8L',12,4,'ascii');buf.writeUInt32LE(8,16);
  const b0=(w-1)&0xff,b1=(((w-1)>>8)&0x3f)|((((h-1)&0x03)<<6)),b2=((h-1)>>2)&0xff,b3=((h-1)>>10)&0x0f;
  buf[20]=0x2f;buf[21]=b0;buf[22]=b1;buf[23]=b2;buf[24]=b3;
  return buf;
 }
 function makeJpeg(w,h,withGps=false){
  const sof=Buffer.from([0xff,0xc0,0x00,0x0b,0x08,(h>>8)&0xff,h&0xff,(w>>8)&0xff,w&0xff,0x01,0x01,0x11,0x00]);
  const app1=withGps?Buffer.concat([Buffer.from([0xff,0xe1,0x00,0x0c]),Buffer.from('Exif\0\0','ascii'),Buffer.from([0x88,0x25,0x00,0x00])]):Buffer.alloc(0);
  return Buffer.concat([Buffer.from([0xff,0xd8]),app1,sof,Buffer.from([0xff,0xd9])]);
 }
 const p=makePng(120,80);a.equal(inspectImageBytes(p,'image/png',{width:120,height:80}).width,120);
 const w=makeWebpVp8l(640,360);a.equal(inspectImageBytes(w,'image/webp',{width:640,height:360}).height,360);
 const j=makeJpeg(800,600,false);a.equal(inspectImageBytes(j,'image/jpeg',{width:800,height:600}).width,800);
 a.throws(()=>inspectImageBytes(Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"><script>alert(1)</script></svg>'),'image/png'),/DOCUMENT_FILE_INVALID/);
 a.throws(()=>inspectImageBytes(p,'image/jpeg'),/DOCUMENT_FILE_INVALID/);
 a.throws(()=>inspectImageBytes(p,'image/png',{width:999,height:80}),/UNRESOLVED_DEPENDENCY/);
 a.throws(()=>inspectImageBytes(makeJpeg(800,600,true),'image/jpeg',{width:800,height:600}),/DOCUMENT_FILE_INVALID/);
 a.throws(()=>inspectImageBytes(makePng(3000,3000),'image/png'),/VALIDATION_ERROR/);
});

test('index.cjs exposes editorialMediaTransfer, editorialMediaFinalize and editorialMediaAsset and workspace-storage fences editorial prefixes',()=>{
 const idx=fs.readFileSync(p.resolve(__dirname,'../src/index.cjs'),'utf8');
 for(const action of ['editorialMediaTransfer','editorialMediaFinalize','editorialMediaAsset'])a(idx.includes("'"+action+"'"),action);
 const {editorialPlan}=(()=>{
  const WS=require('../src/workspace-storage.cjs');
  a.throws(()=>WS.plan({editorial:true,effectId:'a'.repeat(32),objectName:'other/bad',descriptor:{name:'a.webp',mime:'image/webp',size:100,sha256:'b'.repeat(64)}}),/DESTINATION_INVALID/);
  return {editorialPlan:WS.plan({editorial:true,effectId:'a'.repeat(32),objectName:'act-dev/editorial/media/edm_'+'a'.repeat(28),descriptor:{name:'a.webp',mime:'image/webp',size:100,sha256:'b'.repeat(64)}})};
 })();
 a(editorialPlan.editorial);
});

test('workspace-storage tightens public editorial Cache-Control and storage.rules enforces private isolation and read-only public get',async()=>{
 const WS=require('../src/workspace-storage.cjs');
 const seen=[];
 const mockProvider=WS.provider({
  token:async()=>'tok',
  fetchImpl:async(url,_init)=>{seen.push({url,body:JSON.parse(_init.body)});return {status:200,headers:new Headers({location:'https://storage.googleapis.com/upload/storage/v1/b/geapa-convergencia-dev.firebasestorage.app/o?uploadType=resumable&upload_id=u1'})};}
 });
 const pubId='edm_'+'1'.repeat(28);
 await mockProvider.initiate({editorial:true,cacheControl:'PUBLIC',effectId:'1'.repeat(32),objectName:'public-editorial/dev/'+pubId,descriptor:{name:'hero.webp',mime:'image/webp',size:256,sha256:'2'.repeat(64)}});
 await mockProvider.initiate({editorial:true,effectId:'3'.repeat(32),objectName:'act-dev/editorial/media/'+pubId,descriptor:{name:'priv.webp',mime:'image/webp',size:256,sha256:'2'.repeat(64)}});
 a.equal(seen[0].body.cacheControl,'public, max-age=300, must-revalidate');
 a.equal(seen[1].body.cacheControl,'private, no-store');

 const rules=fs.readFileSync(p.resolve(__dirname,'../storage.rules'),'utf8');
 a.match(rules,/rules_version\s*=\s*'2'/);
 a.match(rules,/match\s+\/public-editorial\/\{env\}\/\{mediaId\}/);
 a.match(rules,/firestore\.exists\(\/databases\/\(default\)\/documents\/publicEditorialMedia\/\$\(mediaId\)\)/);
 a.match(rules,/firestore\.get\(\/databases\/\(default\)\/documents\/publicEditorialMedia\/\$\(mediaId\)\)\.data/);
 a.match(rules,/data\.published\s*==\s*true/);
 a.match(rules,/data\.environment\s*==\s*env/);
 a.match(rules,/data\.objectPath\s*==\s*\('public-editorial\/'\s*\+\s*env\s*\+\s*'\/'\s*\+\s*mediaId\)/);
 a.match(rules,/allow get:\s*if\s*\(env == 'dev' \|\| env == 'prod'\)\s*&&\s*mediaId\.matches\('\^edm_\[a-f0-9\]\{28\}\$'\)\s*&&\s*isPublishedEditorialMedia\(env, mediaId\)/);
 a.match(rules,/allow list:\s*if false/);
 a.match(rules,/allow write:\s*if false/);
 a.match(rules,/match\s+\/\{allPaths=\*\*\}\s*\{\s*allow read, write:\s*if false;\s*\}/);
});

test('completeMediaUpload enforces current institutional editorialMediaConfig bounds even on reserved outboxes',()=>{
 const h=setupEditorial();
 const mediaId='edm_'+'a'.repeat(28);
 const outboxId='b'.repeat(32);
 const opId='c'.repeat(32);
 h.docs['canonicalEditorialMediaIndex/current']={schemaVersion:'canonical-editorial-media-index-v1',revision:1,items:[],updatedAt:h.now,updatedByPersonId:'PES-0001'};
 h.docs['canonicalEditorialMediaOutbox/'+outboxId]={
  schemaVersion:'canonical-editorial-media-outbox-v1',id:outboxId,mediaId,revision:1,status:'RESERVED',
  projectId:PROJECT,environment:'DEV',bucket:PROJECT+'.firebasestorage.app',
  objectName:'act-dev/editorial/media/'+mediaId,thumbObjectName:'act-dev/editorial/thumbs/'+mediaId,
  publicObjectPath:'public-editorial/dev/'+mediaId,ownerUid:'CF_ADMIN',
  descriptor:{name:'wide.webp',mime:'image/webp',size:700*1024,sha256:'d'.repeat(64),width:1800,height:1000},
  thumbDescriptor:{mime:'image/webp',size:64,sha256:'e'.repeat(64)},
  altText:'Teste',createdAt:h.now,expiresAt:h.now+3600000
 };
 h.docs['institutionalOperationalParameters/PORTAL_MIDIA_TAMANHO_MAX_KB']={schemaVersion:'institutional-operational-parameter-v1',id:'PORTAL_MIDIA_TAMANHO_MAX_KB',revision:1,value:512,mode:'DIRECT'};
 h.docs['institutionalOperationalParameters/PORTAL_MIDIA_RESOLUCAO_MAX']={schemaVersion:'institutional-operational-parameter-v1',id:'PORTAL_MIDIA_RESOLUCAO_MAX',revision:1,value:1280,mode:'DIRECT'};
 a.throws(()=>h.domain.run('(q)=>{f4CommandExecutorId_=()=>"'+EXECUTOR+'";return f4Firestore_().connect(nodeConfig).transaction(tx=>f4EditorialCommands_().completeMediaUpload(tx,{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:q.now+60000},clock:()=>q.now},q.args));}',{
  now:h.now,
  args:{operationId:opId,outboxId,observed:{sha256:'d'.repeat(64),size:700*1024,mime:'image/webp',width:1800,height:1000}}
 }),/VALIDATION_ERROR/);
});

test('compose-editorial-rules includes imageMediaId and imageAlt in publicTimeline allowlist without mutating prefix/suffix',()=>{
 const {transformEditorialRules}=require('../scripts/compose-editorial-rules.cjs');
 const sample = [
  'rules_version = \'2\';',
  'service cloud.firestore {',
  '  match /databases/{database}/documents {',
  "    match /publicPages/{id} {",
  "      allow get: if resource.data.id == id && published(resource.data,'geapa-public-v2.1',",
  "        ['id','schemaVersion','published','sanitized','title','subtitle','sections','sourceHash','sourceUpdatedAt','updatedAt','revision'])",
  '        && resource.data.sections is list && resource.data.sections.size() > 0 && resource.data.sections.size() <= 30;',
  '    }',
  '    match /publicTimeline/{id} {',
  "      allow get: if resource.data.id == id && published(resource.data,'geapa-public-v2.1',",
  "        ['id','schemaVersion','published','sanitized','year','date','title','description','imageUrl','order','sourceHash','updatedAt','revision']);",
  '      allow list: if boundedQuery(100);',
  '    }',
  '    match /publicDocuments/{id} {',
  "      allow get: if resource.data.id == id && resource.data.status == 'VIGENTE' && published(resource.data,'geapa-public-document-v1',['id','schemaVersion','published','sanitized','type','title','summary','status','year','publicUrl','order']);",
  '    }',
  '    // B02: untouched suffix',
  '    match /other/{id} { allow read, write: if false; }',
  '  }',
  '}'
 ].join('\n');
 const res = transformEditorialRules(sample);
 a(res.rules.includes("['id','schemaVersion','published','sanitized','year','date','title','description','imageUrl','imageMediaId','imageAlt','order','sourceHash','updatedAt','revision']"));
 a(res.rules.includes('match /publicEditorialMedia/{id}'));
 a(res.rules.includes('// B02: untouched suffix'));
});

test('promotePublicMedia and editorialMediaAsset resolve real outboxId and thumb effectId without UNRESOLVED_DEPENDENCY',async()=>{
 const h=setupEditorial();
 const {promotePublicMedia,handleMedia}=require('../src/editorial-media.cjs');
 const mediaId='edm_'+'1'.repeat(28);
 const outboxId='a'.repeat(32);
 const pubEffectId=crypto.createHash('sha256').update('pub|'+mediaId).digest('hex').slice(0,32);
 const thumbEffectId=crypto.createHash('sha256').update('thumb|'+outboxId).digest('hex').slice(0,32);
 const makePng=(w,fill)=>{
  const buf=Buffer.alloc(37);
  Buffer.from([137,80,78,71,13,10,26,10]).copy(buf,0);
  buf.writeUInt32BE(13,8);buf.write('IHDR',12,4,'ascii');buf.writeUInt32BE(w,16);buf.writeUInt32BE(80,20);
  buf[24]=8;buf[25]=6;buf.writeUInt32BE(0,29);Buffer.from('IEND').copy(buf,33);
  buf[28]=fill;
  return buf;
 };
 const master=makePng(120,7),thumb=makePng(60,3);
 const masterSha=crypto.createHash('sha256').update(master).digest('hex');
 const thumbSha=crypto.createHash('sha256').update(thumb).digest('hex');
 const privPath='act-dev/editorial/media/'+mediaId,thumbPath='act-dev/editorial/thumbs/'+mediaId,pubPath='public-editorial/dev/'+mediaId;
 const objects=new Map([
  [privPath,{effectId:outboxId,bytes:master,mime:'image/png',sha256:masterSha,generation:'1'}],
  [thumbPath,{effectId:thumbEffectId,bytes:thumb,mime:'image/png',sha256:thumbSha,generation:'2'}]
 ]);
 const strictProvider={
  async inspect(plan){
   const obj=objects.get(plan.objectName);
   if(!obj)return {outcome:'UNKNOWN',reason:'OBJECT_NOT_OBSERVED'};
   if(obj.effectId!==plan.effectId)throw Object.assign(Error('UNRESOLVED_DEPENDENCY'),{code:'UNRESOLVED_DEPENDENCY'});
   return {outcome:'CONFIRMED',provider:'GOOGLE_CLOUD_STORAGE',externalId:plan.objectName,versionId:obj.generation,sha256:obj.sha256,size:obj.bytes.length,mime:obj.mime};
  },
  async downloadRange(plan,_gen,offset,len){return objects.get(plan.objectName).bytes.subarray(offset,offset+len);},
  async initiate(plan){return {sessionUri:'https://upload.example.invalid/'+encodeURIComponent(plan.objectName)};},
  async chunk(plan,uri,_offset,bytes){
   const objName=decodeURIComponent(uri.split('/').pop());
   objects.set(objName,{effectId:plan.effectId,bytes:Buffer.from(bytes),mime:plan.descriptor.mime,sha256:crypto.createHash('sha256').update(bytes).digest('hex'),generation:'3'});
   return {state:'UPLOADED'};
  }
 };

 await promotePublicMedia(strictProvider,[{mediaId,outboxId,objectName:privPath,publicObjectPath:pubPath,mime:'image/png',size:master.length,sha256:masterSha}]);
 a.equal(objects.get(pubPath).effectId,pubEffectId);
 a.equal(objects.get(pubPath).sha256,masterSha);
 await a.rejects(promotePublicMedia(strictProvider,[{mediaId,outboxId:'9'.repeat(32),objectName:privPath,publicObjectPath:'public-editorial/dev/edm_'+'2'.repeat(28),mime:'image/png',size:master.length,sha256:masterSha}]),/UNRESOLVED_DEPENDENCY/);

 h.docs['canonicalEditorialMedia/'+mediaId]={
  schemaVersion:'canonical-editorial-media-v1',id:mediaId,outboxId,revision:2,status:'IN_DRAFT',
  projectId:PROJECT,environment:'DEV',bucket:PROJECT+'.firebasestorage.app',
  objectName:privPath,thumbObjectName:thumbPath,publicObjectPath:pubPath,
  name:'foto.png',mime:'image/png',size:master.length,sha256:masterSha,width:120,height:80,
  thumbMime:'image/png',thumbSize:thumb.length,thumbSha256:thumbSha,altText:'Teste',
  createdAt:h.now,updatedAt:h.now
 };
 const stripRoot=pPath=>pPath.startsWith(ROOT+'/')?pPath.slice(ROOT.length+1):pPath;
 const snap=ref=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);return {exists:!!h.docs[k],updateTime:new Date(h.now),data:()=>h.docs[k]};};
 const db={
  projectId:PROJECT,
  doc:path=>({path}),
  getAll:async(...refs)=>refs.map(snap),
  runTransaction:fn=>fn({
   get:async ref=>snap(ref),
   getAll:async(...refs)=>refs.map(snap),
   set:(ref,v)=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);h.docs[k]=v;},
   update:(ref,v)=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);h.docs[k]={...(h.docs[k]||{}),...v};}
  })
 };
 const auth={verifyIdToken:async()=>({uid:'CF_ADMIN',sub:'CF_ADMIN',aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,exp:Math.floor(h.now/1000)+3600,iat:Math.floor(h.now/1000),auth_time:Math.floor(h.now/1000)})};
 const appCheck={verifyToken:async()=>({appId:'SYN_APP'})};
 const thumbRes=await handleMedia({db:{...db,projectId:DEMO},auth,appCheck,token:'tok',appCheckToken:'app',origin:'https://geapa-convergencia-dev.web.app',body:{action:'editorialMediaAsset',request:{mediaId,kind:'thumb'}},hooks:{provider:strictProvider}});
 a.equal(thumbRes.result.sha256,thumbSha);
 const masterRes=await handleMedia({db:{...db,projectId:DEMO},auth,appCheck,token:'tok',appCheckToken:'app',origin:'https://geapa-convergencia-dev.web.app',body:{action:'editorialMediaAsset',request:{mediaId,kind:'master'}},hooks:{provider:strictProvider}});
 a.equal(masterRes.result.sha256,masterSha);
});

test('[FIX-4.1] unpublish revokes publicEditorialMedia without physical deletion and survives concurrent republication',async()=>{
 const h=setupEditorial();
 const {manageEditorial}=require('../src/editorial-commands.cjs');
 const mediaId='edm_'+'5'.repeat(28);
 const outboxId='5'.repeat(32);
 const pubPath='public-editorial/dev/'+mediaId;
 const privPath='act-dev/editorial/media/'+mediaId;
 const thumbPath='act-dev/editorial/thumbs/'+mediaId;
 const master=Buffer.alloc(37);
 Buffer.from([137,80,78,71,13,10,26,10]).copy(master,0);
 master.writeUInt32BE(13,8);master.write('IHDR',12,4,'ascii');master.writeUInt32BE(120,16);master.writeUInt32BE(80,20);
 master[24]=8;master[25]=6;Buffer.from('IEND').copy(master,33);
 const masterSha=crypto.createHash('sha256').update(master).digest('hex');

 const pubEffectId=crypto.createHash('sha256').update('pub|'+mediaId).digest('hex').slice(0,32);
 const objects=new Map([
  [privPath,{effectId:outboxId,bytes:master,mime:'image/png',sha256:masterSha,generation:'1'}],
  [pubPath,{effectId:pubEffectId,bytes:master,mime:'image/png',sha256:masterSha,generation:'2'}]
 ]);
 let deleteCalls=0;
 const provider={
  async inspect(plan){
   const obj=objects.get(plan.objectName);
   if(!obj)return {outcome:'UNKNOWN',reason:'OBJECT_NOT_OBSERVED'};
   if(obj.effectId!==plan.effectId)throw Object.assign(Error('UNRESOLVED_DEPENDENCY'),{code:'UNRESOLVED_DEPENDENCY'});
   return {outcome:'CONFIRMED',provider:'GOOGLE_CLOUD_STORAGE',externalId:plan.objectName,versionId:obj.generation,sha256:obj.sha256,size:obj.bytes.length,mime:obj.mime};
  },
  async downloadRange(plan,_gen,offset,len){return objects.get(plan.objectName).bytes.subarray(offset,offset+len);},
  async initiate(plan){return {sessionUri:'https://upload.example.invalid/'+encodeURIComponent(plan.objectName)};},
  async chunk(){return {state:'UPLOADED'};},
  async deletePublicObject(){deleteCalls++;return {deleted:true};}
 };

 h.docs['canonicalEditorialMediaIndex/current']={schemaVersion:'canonical-editorial-media-index-v1',revision:2,items:[{id:mediaId,revision:2,name:'foto.png',mime:'image/png',width:120,height:80,size:master.length,sha256:masterSha,thumbMime:'image/png',thumbSize:master.length,thumbSha256:masterSha,altText:'Foto',status:'PUBLISHED',draftTargets:['page:about'],publishedTargets:['page:about'],historyRefCount:1,createdAt:h.now,createdByPersonId:'PES-0001'}],updatedAt:h.now,updatedByPersonId:'PES-0001'};
 h.docs['canonicalEditorialMedia/'+mediaId]={schemaVersion:'canonical-editorial-media-v1',id:mediaId,outboxId,revision:2,status:'PUBLISHED',projectId:PROJECT,environment:'DEV',bucket:PROJECT+'.firebasestorage.app',objectName:privPath,thumbObjectName:thumbPath,publicObjectPath:pubPath,name:'foto.png',mime:'image/png',size:master.length,sha256:masterSha,width:120,height:80,thumbMime:'image/png',thumbSize:master.length,thumbSha256:masterSha,altText:'Foto',draftTargets:['page:about'],publishedTargets:['page:about'],historyRefCount:1,createdAt:h.now,updatedAt:h.now,createdByPersonId:'PES-0001',updatedByPersonId:'PES-0001'};
 h.docs['publicEditorialMedia/'+mediaId]={schemaVersion:'public-editorial-media-v1',id:mediaId,environment:'dev',bucket:PROJECT+'.firebasestorage.app',objectPath:pubPath,mime:'image/png',size:master.length,width:120,height:80,sha256:masterSha,published:true,sanitized:true,revision:2};
 h.docs['canonicalEditorial/about']={schemaVersion:'canonical-editorial-page-v1',id:'about',revision:1,draftRevision:1,publishedRevision:1,hasDraft:false,published:true,draft:{title:'Sobre',subtitle:'Sub',sections:[{id:'sec1',type:'IMAGE_TEXT',title:'T',subtitle:'',text:'D',imageUrl:'',imageMediaId:mediaId,imageAlt:'Foto',buttonText:'',buttonUrl:'',order:1,published:true}]},publishedSnapshot:{title:'Sobre',subtitle:'Sub',sections:[{id:'sec1',type:'IMAGE_TEXT',title:'T',subtitle:'',text:'D',imageUrl:'',imageMediaId:mediaId,imageAlt:'Foto',buttonText:'',buttonUrl:'',order:1,published:true}]},updatedAt:h.now,updatedByPersonId:'PES-0001'};
 h.docs['publicPages/about']={id:'about',schemaVersion:'geapa-public-v2.1',published:true,sanitized:true,title:'Sobre',subtitle:'Sub',sections:h.docs['canonicalEditorial/about'].publishedSnapshot.sections,sourceHash:'a'.repeat(64),sourceUpdatedAt:new Date(h.now),updatedAt:new Date(h.now),revision:1};
 h.docs['editorialControl/current'].expiresAt=Date.now()+3600000;
 h.docs['editorialControl/current'].startsAt=Date.now()-60000;

 const stripRoot=pPath=>pPath.startsWith(ROOT+'/')?pPath.slice(ROOT.length+1):pPath;
 const snap=ref=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);return {exists:!!h.docs[k],updateTime:new Date(h.now),data:()=>h.docs[k]};};
 const db={
  projectId:DEMO,
  doc:path=>({path}),
  getAll:async(...refs)=>refs.map(snap),
  runTransaction:fn=>fn({
   get:async ref=>snap(ref),
   getAll:async(...refs)=>refs.map(snap),
   set:(ref,v)=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);h.docs[k]=v;},
   update:(ref,v)=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);h.docs[k]={...(h.docs[k]||{}),...v};},
   delete:ref=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);delete h.docs[k];}
  })
 };
 const auth={verifyIdToken:async()=>({uid:'CF_ADMIN',sub:'CF_ADMIN',aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,exp:Math.floor(Date.now()/1000)+3600,iat:Math.floor(Date.now()/1000),auth_time:Math.floor(Date.now()/1000)})};
 const appCheck={verifyToken:async()=>({appId:'SYN_APP'})};
 Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:DEMO,FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});

 const callEd=async(action,request,hooks)=>manageEditorial({db,auth,appCheck,token:'tok',appCheckToken:'app',origin:'https://geapa-convergencia-dev.web.app',body:{action,request},hooks});
 const runOp=async(input,hooks={})=>{
  const pRes=await callEd('editorialPreview',{operationId:crypto.randomBytes(16).toString('hex'),input},{provider:hooks.provider});
  return callEd('editorialExecute',pRes.result.request,hooks);
 };

 // Simulate concurrent republication happening right after unpublish transaction commits
 const unpubRes=await runOp({action:'PAGE_UNPUBLISH',pageId:'about',expectedRevision:1},{
  provider,
  afterCommit:async()=>{
   await runOp({action:'PAGE_PUBLISH',pageId:'about',expectedRevision:2},{provider});
  }
 });
 a.equal(unpubRes.result.action,'PAGE_UNPUBLISH');
 a.equal(deleteCalls,0,'Unpublish must never physically delete public storage objects even with afterCommit concurrency');
 a.equal(objects.has(pubPath),true);
 a.equal(h.docs['publicEditorialMedia/'+mediaId]?.published,true,'Concurrent republication keeps publicEditorialMedia authorized and bytes intact');

 // Standalone normal unpublish removes authorization gate while leaving bytes untouched
 const unpub2=await runOp({action:'PAGE_UNPUBLISH',pageId:'about',expectedRevision:3},{provider});
 a.equal(unpub2.result.action,'PAGE_UNPUBLISH');
 a.equal(deleteCalls,0);
 a.equal(objects.has(pubPath),true,'Bytes preserved without physical deletion');
 a.equal(h.docs['publicEditorialMedia/'+mediaId],undefined,'Authorization doc removed atomically');
});

test('[FIX-4.2] controlAnyEditorial preserves authorized resourcePath for pages-only, timeline-only, dual and unauthorized editors',async()=>{
 const {manageEditorial}=require('../src/editorial-commands.cjs');
 const makeEnvHost=(mask,resources)=>{
  const h=setupEditorial();
  h.docs['memberAuthzPolicies/EDITORIAL_POLICY'].fieldMasks={PUBLIC_CONTENT_MANAGE:mask};
  h.docs['memberAuthzPolicies/EDITORIAL_POLICY'].targets.allowedResources=resources;
  h.docs['editorialControl/current'].expiresAt=Date.now()+3600000;
  h.docs['editorialControl/current'].startsAt=Date.now()-60000;
  const stripRoot=pPath=>pPath.startsWith(ROOT+'/')?pPath.slice(ROOT.length+1):pPath;
  const snap=ref=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);return {exists:!!h.docs[k],updateTime:new Date(h.now),data:()=>h.docs[k]};};
  const db={
   projectId:DEMO,
   doc:path=>({path}),
   getAll:async(...refs)=>refs.map(snap),
   runTransaction:fn=>fn({
    get:async ref=>snap(ref),
    getAll:async(...refs)=>refs.map(snap),
    set:(ref,v)=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);h.docs[k]=v;},
    update:(ref,v)=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);h.docs[k]={...(h.docs[k]||{}),...v};},
    delete:ref=>{const k=stripRoot(typeof ref==='string'?ref:ref.path);delete h.docs[k];}
   })
  };
  const auth={verifyIdToken:async()=>({uid:'CF_ADMIN',sub:'CF_ADMIN',aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,exp:Math.floor(Date.now()/1000)+3600,iat:Math.floor(Date.now()/1000),auth_time:Math.floor(Date.now()/1000)})};
  const appCheck={verifyToken:async()=>({appId:'SYN_APP'})};
  Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:DEMO,FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});
  const callEd=(action,request)=>manageEditorial({db,auth,appCheck,token:'tok',appCheckToken:'app',origin:'https://geapa-convergencia-dev.web.app',body:{action,request}});
  const completeInDomain=(outboxId,sha,w,ht,op)=>JSON.parse(h.domain.run('(q)=>{f4CommandExecutorId_=()=>"'+EXECUTOR+'";const M=f4EditorialCommands_(),o={config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:q.now+60000},clock:()=>q.now};return M.preview(nodeTx,o,{action:"MEDIA_UPLOAD_PREPARE",content:{name:"s.png",mime:"image/png",size:128,sha256:q.sha,width:120,height:80,thumbMime:"image/png",thumbSize:64,thumbSha256:"'+'b'.repeat(64)+'",altText:"T"}},q.op).resourcePath;}',{now:h.now,sha,op}))&&outboxId;
  return {h,callEd,completeInDomain};
 };
 const masterSha='a'.repeat(64),thumbSha='b'.repeat(64);
 const prepInput={action:'MEDIA_UPLOAD_PREPARE',content:{name:'slide.png',mime:'image/png',size:128,sha256:masterSha,width:120,height:80,thumbMime:'image/png',thumbSize:64,thumbSha256:thumbSha,altText:'Teste'}};

 // 1. Pages-only editor
 {
  const {h,callEd}=makeEnvHost(['pages'],['canonicalEditorial/pages']);
  const op1=crypto.randomBytes(16).toString('hex');
  const p1=await callEd('editorialPreview',{operationId:op1,input:prepInput});
  a.equal(p1.result.preview.resourcePath,'canonicalEditorial/pages');
  const ex1=await callEd('editorialExecute',p1.result.request);
  a.equal(ex1.result.state,'COMPLETED');
  a.equal(h.docs['editorialReceipts/'+op1].resourcePath,'canonicalEditorial/pages');
  const st1=await callEd('editorialStatus',{operationId:op1,digest:p1.result.request.digest});
  a.equal(st1.result.state,'COMPLETED');
  const mediaId=ex1.result.mediaId;
  h.docs['canonicalEditorialMedia/'+mediaId]={schemaVersion:'canonical-editorial-media-v1',id:mediaId,revision:1,status:'AVAILABLE',draftTargets:[],publishedTargets:[],historyRefCount:0,name:'slide.png',mime:'image/png',width:120,height:80,size:128,sha256:masterSha,thumbMime:'image/png',thumbSize:64,thumbSha256:thumbSha,altText:'Teste',createdAt:h.now,updatedAt:h.now,createdByPersonId:'PES-0001',updatedByPersonId:'PES-0001'};
  h.docs['canonicalEditorialMediaIndex/current']={schemaVersion:'canonical-editorial-media-index-v1',revision:1,items:[{id:mediaId,revision:1,status:'AVAILABLE',name:'slide.png'}],updatedAt:h.now,updatedByPersonId:'PES-0001'};
  const opArch=crypto.randomBytes(16).toString('hex');
  const pa=await callEd('editorialPreview',{operationId:opArch,input:{action:'MEDIA_ARCHIVE',mediaId,expectedRevision:1}});
  a.equal(pa.result.preview.resourcePath,'canonicalEditorial/pages');
  const ea=await callEd('editorialExecute',pa.result.request);
  a.equal(ea.result.media.status,'ARCHIVED');
  await a.rejects(callEd('editorialPreview',{operationId:crypto.randomBytes(16).toString('hex'),input:{action:'TIMELINE_SAVE_DRAFT',itemId:null,expectedRevision:0,expectedIndexRevision:0,content:{year:2026,date:'',title:'T',description:'D',imageUrl:'',order:1}}}),/AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);
 }

 // 2. Timeline-only editor (regression case: previously failed with AUTHORIZATION_DENIED on execute!)
 {
  const {h,callEd}=makeEnvHost(['timeline'],['canonicalEditorial/timeline']);
  const op1=crypto.randomBytes(16).toString('hex');
  const p1=await callEd('editorialPreview',{operationId:op1,input:prepInput});
  a.equal(p1.result.preview.resourcePath,'canonicalEditorial/timeline');
  const ex1=await callEd('editorialExecute',p1.result.request);
  a.equal(ex1.result.state,'COMPLETED');
  a.equal(h.docs['editorialReceipts/'+op1].resourcePath,'canonicalEditorial/timeline');
  const st1=await callEd('editorialStatus',{operationId:op1,digest:p1.result.request.digest});
  a.equal(st1.result.state,'COMPLETED');
  const mediaId=ex1.result.mediaId;
  h.docs['canonicalEditorialMedia/'+mediaId]={schemaVersion:'canonical-editorial-media-v1',id:mediaId,revision:1,status:'AVAILABLE',draftTargets:[],publishedTargets:[],historyRefCount:0,name:'slide.png',mime:'image/png',width:120,height:80,size:128,sha256:masterSha,thumbMime:'image/png',thumbSize:64,thumbSha256:thumbSha,altText:'Teste',createdAt:h.now,updatedAt:h.now,createdByPersonId:'PES-0001',updatedByPersonId:'PES-0001'};
  h.docs['canonicalEditorialMediaIndex/current']={schemaVersion:'canonical-editorial-media-index-v1',revision:1,items:[{id:mediaId,revision:1,status:'AVAILABLE',name:'slide.png'}],updatedAt:h.now,updatedByPersonId:'PES-0001'};
  const opArch=crypto.randomBytes(16).toString('hex');
  const pa=await callEd('editorialPreview',{operationId:opArch,input:{action:'MEDIA_ARCHIVE',mediaId,expectedRevision:1}});
  a.equal(pa.result.preview.resourcePath,'canonicalEditorial/timeline');
  const ea=await callEd('editorialExecute',pa.result.request);
  a.equal(ea.result.media.status,'ARCHIVED');
  await a.rejects(callEd('editorialPreview',{operationId:crypto.randomBytes(16).toString('hex'),input:{action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:0,content:{title:'H',subtitle:'',sections:[{id:'s1',type:'TEXT',title:'T',subtitle:'',text:'X',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}}}),/AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);
 }

 // 3. Dual editor (pages + timeline)
 {
  const {callEd}=makeEnvHost(['pages','timeline'],['canonicalEditorial/pages','canonicalEditorial/timeline']);
  const p1=await callEd('editorialPreview',{operationId:crypto.randomBytes(16).toString('hex'),input:prepInput});
  a.equal(p1.result.preview.resourcePath,'canonicalEditorial/pages');
  const ex1=await callEd('editorialExecute',p1.result.request);
  a.equal(ex1.result.state,'COMPLETED');
 }

 // 4. Unauthorized editor
 {
  const {callEd}=makeEnvHost([],[]);
  await a.rejects(callEd('editorialPreview',{operationId:crypto.randomBytes(16).toString('hex'),input:prepInput}),/AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);
 }
});
