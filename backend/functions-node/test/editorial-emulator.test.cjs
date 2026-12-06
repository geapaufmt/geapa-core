'use strict';
Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});
const {test}=require('node:test'),a=require('assert/strict'),{Firestore}=require('@google-cloud/firestore'),crypto=require('node:crypto');
const {manageEditorial}=require('../src/editorial-commands.cjs'),{readAct}=require('../src/act-readers.cjs'),{PROJECT,DEMO,EXECUTOR,ROOT}=require('../src/environment.cjs');
const {fixture}=require('./institutional-fixture.cjs');

test('editorial CMS end-to-end on Firestore Emulator: authz, drafts, preview, publish, history, idempotency, concurrency, revocation and unpublish',{skip:process.env.GEAPA_EDITORIAL_EMULATOR_TEST!=='1'},async t=>{
 const db=new Firestore({projectId:DEMO}),ref=p=>db.doc((ROOT?ROOT+'/':'')+p),now=Date.now(),metrics=[];
 let revoked=false,badApp=false,currentUid='CF_ADMIN';
 const auth={verifyIdToken:async(token,check)=>{a.equal(check,true);if(revoked)throw Object.assign(Error('revoked'),{code:'auth/id-token-revoked'});return {uid:currentUid,sub:currentUid,aud:DEMO,iss:'https://securetoken.google.com/'+DEMO,exp:Math.floor(now/1000)+3600,iat:Math.floor(now/1000),auth_time:Math.floor(now/1000)}}};
 const appCheck={verifyToken:async()=>{if(badApp)throw Error('INVALID');return {appId:'SYN_APP'}}};
 const call=(action,request,hooks={})=>manageEditorial({db,auth,appCheck,token:'synthetic-emulator-only',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action:'editorial'+action,request},hooks});
 const prepare=async input=>(await call('Preview',{operationId:crypto.randomBytes(16).toString('hex'),input})).result;

 async function seed(role='DIRETOR_COMUNICACAO',group='DIRETORIA',scope='COMUNICACAO'){
  const h=fixture('DIRETOR_ADMINISTRATIVO');
  h.docs['memberRoleCatalog/CARGO-001'].roleKey=role;
  h.docs['memberRoleCatalog/CARGO-001'].group=group;
  h.docs['memberFunctions/VIG-001'].scopeKey=scope;
  const edPolicy={
   ...h.policy,
   id:'EDITORIAL_POLICY',
   actorSelector:{kind:'ROLE',roleKey:role,group,actorScope:scope},
   capabilities:['PUBLIC_CONTENT_MANAGE'],
   fieldMasks:{PUBLIC_CONTENT_MANAGE:['pages','timeline']},
   targets:{...h.policy.targets,allowedTargetScopes:['COMUNICACAO','ADMINISTRACAO','PRESIDENCIA'],allowedResources:['canonicalEditorial/pages','canonicalEditorial/timeline']}
  };
  const edControl={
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
   startsAt:now-1000,
   expiresAt:now+3600000,
   rateLimit:{windowMs:3600000,maxAdmissions:60},
   browserEnabled:true,
   appCheck:{mode:'REQUIRED',appIds:['SYN_APP']}
  };
  const recControl={
   schemaVersion:'activity-projection-recovery-v1',
   projectId:PROJECT,
   namespace:ROOT,
   enabled:true,
   revision:1,
   startsAt:now-1000,
   expiresAt:now+3600000,
   policyIds:['EDITORIAL_POLICY'],
   readModelCommands:[],
   browserEnabled:true,
   appCheck:{mode:'REQUIRED',appIds:['SYN_APP']},
   specializedReaders:{enabled:true,actorUids:['CF_ADMIN'],routes:['/act/context','/admin/conteudo-publico']}
  };
  const b=db.batch();
  for(const [path,v]of Object.entries({...h.docs,'memberAuthzPolicies/EDITORIAL_POLICY':edPolicy,'editorialControl/current':edControl,'projectionRecoveryControl/current':recControl}))b.set(ref(path),v);
  for(const del of ['canonicalEditorial/home','canonicalEditorial/about','canonicalEditorial/timeline','canonicalEditorialHistory/home','canonicalEditorialHistory/about','canonicalEditorialHistory/timeline','publicPages/home','publicPages/about','editorialRate/'+crypto.createHash('sha256').update(JSON.stringify('CF_ADMIN')).digest('hex').slice(0,32)])b.delete(ref(del));
  const oldTimeline=await db.collection('canonicalEditorial').get();
  for(const d of oldTimeline.docs)if(d.id.startsWith('timeline_'))b.delete(d.ref);
  const oldPubTimeline=await db.collection('publicTimeline').get();
  for(const d of oldPubTimeline.docs)b.delete(d.ref);
  for(const col of ['canonicalEditorialMedia','canonicalEditorialMediaIndex','canonicalEditorialMediaOutbox','publicEditorialMedia']){
   const s=await db.collection(col).get();
   for(const d of s.docs)b.delete(d.ref);
  }
  await b.commit();
 }

 try{
  await t.test('1 & 2. authorized Assessor de Comunicacao bootstraps context and reads /admin/conteudo-publico without writes',async()=>{
   await seed('ASSESSOR_COMUNICACAO_1','ASSESSORIA','COMUNICACAO');
   const ctx=await readAct({db,auth,appCheck,token:'synthetic-emulator-only',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action:'actRead',request:{route:'/act/context',params:{}}}});
   a.equal(ctx.result.institutionalOnly,true);
   a.equal(ctx.result.navigation.routes['admin-conteudo-publico'],true);
   a.equal(ctx.metrics.writes,0);
   const view=await readAct({db,auth,appCheck,token:'synthetic-emulator-only',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action:'actRead',request:{route:'/admin/conteudo-publico',params:{}}}});
   a.equal(view.result.data.schemaVersion,'editorial-admin-view-v1');
   a.equal(view.result.data.canManagePages,true);
   a.equal(view.result.data.canManageTimeline,true);
   a.equal(view.metrics.writes,0);
  });

  await t.test('3-8. save draft (private), preview (zero writes), publish, update public, keep history, idempotent replay, unpublish',async()=>{
   await seed();
   const draftPrep=await prepare({action:'PAGE_SAVE_DRAFT',pageId:'about',expectedRevision:0,content:{title:'Sobre o GEAPA',subtitle:'Subtítulo oficial',sections:[{id:'sec_hero',type:'HERO',title:'Nossa Missão',subtitle:'UFMT',text:'Atuação em agroecologia <script>alert(1)</script>',imageUrl:'https://firebasestorage.googleapis.com/v0/b/portal-geapa/o/foto.png',buttonText:'Ver Eixos',buttonUrl:'#/eixos-tematicos',order:1,published:true},{id:'sec_hidden',type:'TEXT',title:'Nota interna rascunho',subtitle:'',text:'Não publicar ainda',imageUrl:'',buttonText:'',buttonUrl:'',order:2,published:false}]}});
   a.equal(draftPrep.preview.publicUpdate,false);
   const draftExec=await call('Execute',draftPrep.request);
   metrics.push(draftExec.metrics);
   a.equal(draftExec.result.state,'COMPLETED');
   a.equal(draftExec.result.revision,1);
   a.equal(draftExec.result.hasDraft,true);
   a.equal(draftExec.result.published,false);
   // Public collection MUST remain absent after draft save
   a.equal((await ref('publicPages/about').get()).exists,false);

   // Preview of PAGE_PUBLISH must execute zero writes and keep publicPages absent
   const pubPrep=await prepare({action:'PAGE_PUBLISH',pageId:'about',expectedRevision:1});
   a.equal(pubPrep.preview.publicUpdate,true);
   a.equal((await ref('publicPages/about').get()).exists,false);

   // Publish v1 -> revision 2
   const pubExec=await call('Execute',pubPrep.request);
   metrics.push(pubExec.metrics);
   a.equal(pubExec.result.state,'COMPLETED');
   a.equal(pubExec.result.published,true);
   a.equal(pubExec.result.revision,2);
   const pubSnap=(await ref('publicPages/about').get()).data();
   a.equal(pubSnap.published,true);
   a.equal(pubSnap.sanitized,true);
   a.equal(pubSnap.revision,2);
   a.equal(pubSnap.sections.length,1); // unpublished section excluded!
   a.equal(pubSnap.sections[0].text,'Atuação em agroecologia');

   // Idempotent replay with same request -> zero writes!
   const replay=await call('Execute',pubPrep.request);
   a.equal(replay.metrics.writes,0);
   a.equal(replay.result.state,'COMPLETED');
   a.equal(replay.result.revision,2);

   // Save draft v2 and publish v2 -> history preserves v1 + v2!
   const d2=await prepare({action:'PAGE_SAVE_DRAFT',pageId:'about',expectedRevision:2,content:{title:'Sobre o GEAPA v2',subtitle:'Atualizado',sections:[{id:'sec_hero',type:'HERO',title:'Missão v2',subtitle:'',text:'Texto v2',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}});
   await call('Execute',d2.request);
   const p2=await prepare({action:'PAGE_PUBLISH',pageId:'about',expectedRevision:3});
   await call('Execute',p2.request);
   a.equal((await ref('publicPages/about').get()).data().title,'Sobre o GEAPA v2');
   const hist=(await ref('canonicalEditorialHistory/about').get()).data();
   a.equal(hist.events.length,4);
   a.equal(hist.events[1].revisionAfter,2);
   a.equal(hist.events[1].snapshot,undefined);
   const version=await readAct({db,auth,appCheck,token:'synthetic-emulator-only',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action:'actRead',request:{route:'/admin/conteudo-publico',params:{historyTarget:'about',operationId:hist.events[1].operationId}}}});
   a.equal(version.result.data.snapshot.title,'Sobre o GEAPA');
   a.equal(hist.events[3].revisionAfter,4);

   // Unpublish removes publicPages/about completely while retaining draft & history!
   const unpub=await prepare({action:'PAGE_UNPUBLISH',pageId:'about',expectedRevision:4});
   const unpubExec=await call('Execute',unpub.request);
   a.equal(unpubExec.result.state,'COMPLETED');
   a.equal(unpubExec.result.published,false);
   a.equal((await ref('publicPages/about').get()).exists,false);
   a.equal((await ref('canonicalEditorial/about').get()).data().published,false);
   a.equal((await ref('canonicalEditorial/about').get()).data().draft.title,'Sobre o GEAPA v2');
  });

  await t.test('timeline canonical workflow: create, publish, reorder published only, unpublish',async()=>{
   await seed();
   // Create first item (published later)
   const t1=await prepare({action:'TIMELINE_SAVE_DRAFT',itemId:null,expectedRevision:0,expectedIndexRevision:0,content:{year:2020,date:'10/03/2020',title:'Criação',description:'Início do grupo',imageUrl:'',order:1}});
   const r1=await call('Execute',t1.request);
   const id1=r1.result.targetId;
   // Create second item (kept strictly as draft)
   const t2=await prepare({action:'TIMELINE_SAVE_DRAFT',itemId:null,expectedRevision:0,expectedIndexRevision:1,content:{year:2024,date:'2024-08-01',title:'Rascunho Sigiloso',description:'Não publicado',imageUrl:'',order:2}});
   const r2=await call('Execute',t2.request);
   const id2=r2.result.targetId;
   a.equal((await ref('publicTimeline/'+id1).get()).exists,false);
   a.equal((await ref('publicTimeline/'+id2).get()).exists,false);

   // Publish item 1 only
   const pub1=await prepare({action:'TIMELINE_PUBLISH',itemId:id1,expectedRevision:1});
   await call('Execute',pub1.request);
   a.equal((await ref('publicTimeline/'+id1).get()).exists,true);
   a.equal((await ref('publicTimeline/'+id1).get()).data().date,'2020-03-10');

   // Reorder items [id2, id1] -> id1 gets order 2 in publicTimeline, id2 stays unpublished!
   const reord=await prepare({action:'TIMELINE_REORDER',expectedIndexRevision:2,items:[{id:id2,expectedRevision:1},{id:id1,expectedRevision:2}]});
   await call('Execute',reord.request);
   a.equal((await ref('publicTimeline/'+id1).get()).data().order,2);
   a.equal((await ref('publicTimeline/'+id2).get()).exists,false);

   // Unpublish id1 removes publicTimeline/id1
   const unpub=await prepare({action:'TIMELINE_UNPUBLISH',itemId:id1,expectedRevision:3});
   await call('Execute',unpub.request);
   a.equal((await ref('publicTimeline/'+id1).get()).exists,false);
  });

  await t.test('9 & 10. concurrency, lost response, pre-commit abort, revocation and invalid URLs',async()=>{
   await seed();
   // Concurrency on revision 0
   const pA=await prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:0,content:{title:'Home A',subtitle:'',sections:[{id:'s1',type:'HERO',title:'A',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}});
   const pB=await prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:0,content:{title:'Home B',subtitle:'',sections:[{id:'s1',type:'HERO',title:'B',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}});
   const raced=await Promise.allSettled([call('Execute',pA.request),call('Execute',pB.request)]);
   a.equal(raced.filter(x=>x.status==='fulfilled').length,1);
   a.equal(raced.filter(x=>x.status==='rejected').length,1);

   // Lost response after commit + closed admission -> status recovers COMPLETED with 0 writes
   const pLost=await prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:1,content:{title:'Home Lost',subtitle:'',sections:[{id:'s1',type:'HERO',title:'C',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}});
   await a.rejects(call('Execute',pLost.request,{afterCommit:()=>{throw Error('TIMEOUT_LOST_RESPONSE')}}),/TIMEOUT_LOST_RESPONSE/);
   await ref('editorialControl/current').update({enabled:false});
   const rec=await call('Status',{operationId:pLost.request.operationId,digest:pLost.request.digest});
   a.equal(rec.result.state,'COMPLETED');
   a.equal(rec.metrics.writes,0);

   // Failure before commit -> zero state, status NOT_ADMITTED
   await ref('editorialControl/current').update({enabled:true});
   const pPre=await prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:2,content:{title:'Abort',subtitle:'',sections:[{id:'s1',type:'HERO',title:'D',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}});
   await a.rejects(call('Execute',pPre.request,{beforeCommit:()=>{throw Error('ABORT_PRE')}}),/ABORT_PRE/);
   a.equal((await ref('canonicalEditorial/home').get()).data().revision,2);
   a.equal((await call('Status',{operationId:pPre.request.operationId,digest:pPre.request.digest})).result.state,'NOT_ADMITTED');

   // Reject unsafe URL & unauthorized role & policy revocation mid-flight
   await a.rejects(prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:2,content:{title:'Bad',subtitle:'',sections:[{id:'s1',type:'HERO',title:'D',subtitle:'',text:'T',imageUrl:'javascript:alert(1)',buttonText:'',buttonUrl:'',order:1,published:true}]}}),/COMMAND_PAYLOAD_INVALID/);

   const pRev=await prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:2,content:{title:'Revoked',subtitle:'',sections:[{id:'s1',type:'HERO',title:'E',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}});
   await ref('memberAuthzPolicies/EDITORIAL_POLICY').update({active:false});
   await a.rejects(call('Execute',pRev.request),/AUTHORIZATION_DENIED/);

   await ref('memberAuthzPolicies/EDITORIAL_POLICY').update({active:true});
   revoked=true;await a.rejects(prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:2,content:{title:'X',subtitle:'',sections:[{id:'s1',type:'HERO',title:'X',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}}),/AUTH_BINDING_INVALID/);
   revoked=false;badApp=true;await a.rejects(prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:2,content:{title:'X',subtitle:'',sections:[{id:'s1',type:'HERO',title:'X',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}}),/APP_CHECK_INVALID/);
   badApp=false;

   // Different user cannot recover another owner's status
   currentUid='OTHER_UID';
   await ref('editorialControl/current').update({actorUids:['CF_ADMIN','OTHER_UID']});
   await a.rejects(call('Status',{operationId:pLost.request.operationId,digest:pLost.request.digest}),/AUTHORIZATION_DENIED|ACCESS_REVOKED|M13_AUTHZ_DENIED/);
   currentUid='CF_ADMIN';
  });

  await t.test('ASSESSOR_COMUNICACAO_1 publishes Area Publica directly under Regimento 26/11 delegation; missing, expired and revoked delegation and institutional/norm writes fail closed',async()=>{
   // Without delegation (assessor role absent from editorialControl/active policy) -> denied
   await seed('DIRETOR_COMUNICACAO','DIRETORIA','COMUNICACAO');
   await ref('memberRoleCatalog/CARGO-001').update({roleKey:'ASSESSOR_COMUNICACAO_1'});
   await ref('memberFunctions/VIG-001').update({scopeKey:'COMUNICACAO'});
   await a.rejects(prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:0,content:{title:'Sem delegação',subtitle:'',sections:[{id:'sec_1',type:'HERO',title:'X',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}}),/AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);

   // Valid delegation -> assessor publishes directly
   await seed('ASSESSOR_COMUNICACAO_1','ASSESSORIA','COMUNICACAO');
   const d=await prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:0,content:{title:'GEAPA Home',subtitle:'Subtítulo institucional',sections:[{id:'sec_1',type:'HERO',title:'Bem-vindo',subtitle:'',text:'Produção agrícola na UFMT',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}});
   a.equal((await call('Execute',d.request)).result.state,'COMPLETED');
   const pub=await prepare({action:'PAGE_PUBLISH',pageId:'home',expectedRevision:1});
   const res=await call('Execute',pub.request);
   a.equal(res.result.state,'COMPLETED');
   a.equal(res.result.published,true);
   a.equal((await ref('publicPages/home').get()).data().title,'GEAPA Home');

   // Expired delegation denies prepare & execute
   await ref('memberAuthzPolicies/EDITORIAL_POLICY').update({expiresAt:new Date(now-1000).toISOString()});
   await a.rejects(prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:2,content:{title:'Expirada',subtitle:'',sections:[{id:'sec_1',type:'HERO',title:'X',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}}),/AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);

   // Revoked delegation denies prepare & execute
   await ref('memberAuthzPolicies/EDITORIAL_POLICY').update({expiresAt:new Date(now+86400000).toISOString(),active:false});
   await a.rejects(prepare({action:'PAGE_SAVE_DRAFT',pageId:'home',expectedRevision:2,content:{title:'Revogada',subtitle:'',sections:[{id:'sec_1',type:'HERO',title:'X',subtitle:'',text:'T',imageUrl:'',buttonText:'',buttonUrl:'',order:1,published:true}]}}),/AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);

   // Assessor de Comunicacao cannot edit institutional norms or distinct administrative records
   await ref('memberAuthzPolicies/EDITORIAL_POLICY').update({active:true});
   await a.rejects(require('../src/institutional-governance.cjs').editGovernance({db,auth,appCheck,token:'synthetic-emulator-only',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action:'institutionalGovernancePreview',request:{operationId:crypto.randomBytes(16).toString('hex'),input:{id:'',expectedRevision:0,expectedRecordRevision:0,title:'Tentativa de norma',meetingDate:null,body:'Assessor não edita norma.',documentaryState:'DRAFT',sourceRecordId:null,references:[],reason:''}}}}),/AUTHORIZATION_DENIED|PILOT_DISABLED/);
   await a.rejects(require('../src/institutional-parameters.cjs').changeInstitutionalParameter({db,auth,appCheck,token:'synthetic-emulator-only',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action:'institutionalParameterPreview',request:{operationId:crypto.randomBytes(16).toString('hex'),input:{parameterId:'ATIVIDADES_DESTACAR_PROXIMA',action:'PROPOSE',proposalId:'',expectedRevision:1,expectedProposalRevision:0,value:false,reason:'Assessor não altera parâmetro administrativo'}}}}),/AUTHORIZATION_DENIED|PILOT_DISABLED/);
  });

  await t.test('integrated editorial media lifecycle: chunked upload, binary validation, dedupe, private draft, publish promotion, shared unpublish, archive guard and paginated library',async()=>{
   await seed();
   const {handleMedia}=require('../src/editorial-media.cjs');
   const bucketObjects=new Map(),sessions=new Map();
   let seq=0,deleteCalls=0;
   const mockProvider={
    async initiate(plan){
     if(bucketObjects.has(plan.objectName))throw Object.assign(Error('ALREADY_EXISTS'),{code:'OPERATION_CONFLICT'});
     const uri='https://storage.googleapis.com/upload/storage/v1/b/'+PROJECT+'.firebasestorage.app/o?uploadType=resumable&upload_id=syn_'+(++seq);
     sessions.set(uri,{plan,chunks:[],uploaded:false});
     return {sessionUri:uri};
    },
    async progress(_plan,uri){
     const s=sessions.get(uri);
     if(!s)return {state:'UNKNOWN',offset:null};
     const size=s.chunks.reduce((n,b)=>n+b.length,0);
     return s.uploaded?{state:'UPLOADED',offset:size}:{state:'UPLOADING',offset:size};
    },
    async chunk(plan,uri,offset,bytes){
     const s=sessions.get(uri),cur=s.chunks.reduce((n,b)=>n+b.length,0);
     if(offset!==cur)throw Object.assign(Error('OFFSET_MISMATCH'),{code:'REVISION_CONFLICT'});
     s.chunks.push(Buffer.from(bytes));
     const total=cur+bytes.length;
     if(total===plan.descriptor.size){
      s.uploaded=true;
      bucketObjects.set(plan.objectName,{effectId:plan.effectId,bytes:Buffer.concat(s.chunks),mime:plan.descriptor.mime,sha256:crypto.createHash('sha256').update(Buffer.concat(s.chunks)).digest('hex'),generation:String(100+seq)});
      return {state:'UPLOADED'};
     }
     return {state:'UPLOADING'};
    },
    async inspect(plan){
     const obj=bucketObjects.get(plan.objectName);
     if(!obj)return {outcome:'UNKNOWN',reason:'OBJECT_NOT_OBSERVED'};
     if(obj.effectId!==plan.effectId)throw Object.assign(Error('UNRESOLVED_DEPENDENCY'),{code:'UNRESOLVED_DEPENDENCY'});
     return {outcome:'CONFIRMED',provider:'GOOGLE_CLOUD_STORAGE',externalId:plan.objectName,versionId:obj.generation,sha256:obj.sha256,size:obj.bytes.length,mime:obj.mime};
    },
    async downloadRange(plan,_gen,offset,len){
     const obj=bucketObjects.get(plan.objectName);
     return obj.bytes.subarray(offset,offset+len);
    },
    async deletePublicObject(objectName){
     deleteCalls++;
     return {deleted:bucketObjects.delete(objectName)};
    }
   };
   const makePng=(w,h,fillByte=7,payloadLen=524288+64)=>{
    const ihdr=Buffer.alloc(25);
    ihdr.writeUInt32BE(13,0);ihdr.write('IHDR',4,4,'ascii');ihdr.writeUInt32BE(w,8);ihdr.writeUInt32BE(h,12);
    ihdr[16]=8;ihdr[17]=6;
    const idat=Buffer.alloc(12+payloadLen,fillByte);
    idat.writeUInt32BE(payloadLen,0);idat.write('IDAT',4,4,'ascii');idat.writeUInt32BE(0,8+payloadLen);
    const iend=Buffer.alloc(12);iend.writeUInt32BE(0,0);iend.write('IEND',4,4,'ascii');
    return Buffer.concat([Buffer.from([137,80,78,71,13,10,26,10]),ihdr,idat,iend]);
   };
   const mainBytes=makePng(1280,720,9,524288+64),thumbBytes=makePng(320,180,3,2048);
   const mainSha=crypto.createHash('sha256').update(mainBytes).digest('hex');
   const thumbSha=crypto.createHash('sha256').update(thumbBytes).digest('hex');
   const prep=await prepare({action:'MEDIA_UPLOAD_PREPARE',content:{name:'capa-agroecologia.png',mime:'image/png',size:mainBytes.length,sha256:mainSha,width:1280,height:720,thumbMime:'image/png',thumbSize:thumbBytes.length,thumbSha256:thumbSha,altText:'Mutirão agroecológico na UFMT'}});
   const outRes=await call('Execute',prep.request,{provider:mockProvider});
   a.equal(outRes.result.deduplicated,false);
   const outboxId=outRes.result.outboxId,mediaId=outRes.result.mediaId;

   const mediaCall=(action,request)=>handleMedia({db,auth,appCheck,token:'synthetic-emulator-only',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action,request},hooks:{provider:mockProvider}});
   const st=await mediaCall('editorialMediaTransfer',{step:'start',outboxId});
   a.equal(st.result.state,'UPLOADING');
   a.equal(st.result.offset,0);
   a.equal(st.result.sessionUri,undefined);
   const chunkSize=st.result.chunkBytes;
   const c1=await mediaCall('editorialMediaTransfer',{step:'chunk',outboxId,offset:0,contentBase64:mainBytes.subarray(0,chunkSize).toString('base64')});
   a.equal(c1.result.state,'UPLOADING');
   // Reconnect progress query recovers exact committed offset
   const recProg=await mediaCall('editorialMediaTransfer',{step:'progress',outboxId});
   a.equal(recProg.result.offset,chunkSize);
   const c2=await mediaCall('editorialMediaTransfer',{step:'chunk',outboxId,offset:chunkSize,contentBase64:mainBytes.subarray(chunkSize).toString('base64')});
   a.equal(c2.result.state,'UPLOADED');

   const finOp=crypto.randomBytes(16).toString('hex');
   const fin=await mediaCall('editorialMediaFinalize',{operationId:finOp,outboxId,thumbBase64:thumbBytes.toString('base64')});
   a.equal(fin.result.state,'COMPLETED');
   a.equal(fin.result.media.id,mediaId);
   a.equal(fin.result.media.status,'AVAILABLE');
   // Public bucket object and Firestore public gate MUST NOT exist before publication
   a.equal(bucketObjects.has('public-editorial/dev/'+mediaId),false);
   a.equal((await ref('publicEditorialMedia/'+mediaId).get()).exists,false);

   // Deduplication for identical bytes reuses existing mediaId with 0 new GCS writes
   const dupPrep=await prepare({action:'MEDIA_UPLOAD_PREPARE',content:{name:'copia.png',mime:'image/png',size:mainBytes.length,sha256:mainSha,width:1280,height:720,thumbMime:'image/png',thumbSize:thumbBytes.length,thumbSha256:thumbSha,altText:'Outra legenda'}});
   const dupExec=await call('Execute',dupPrep.request,{provider:mockProvider});
   a.equal(dupExec.result.deduplicated,true);
   a.equal(dupExec.result.media.id,mediaId);

   // Save draft referencing mediaId -> private master/thumb accessible via Core; public objects still absent!
   const draftPage=await prepare({action:'PAGE_SAVE_DRAFT',pageId:'about',expectedRevision:0,content:{title:'Sobre',subtitle:'Sub',sections:[{id:'sec_img',type:'IMAGE_TEXT',title:'Atividade',subtitle:'',text:'Descrição',imageUrl:'',imageMediaId:mediaId,imageAlt:'Mutirão agroecológico',buttonText:'',buttonUrl:'',order:1,published:true}]}});
   await call('Execute',draftPage.request,{provider:mockProvider});
   a.equal((await ref('canonicalEditorialMedia/'+mediaId).get()).data().status,'IN_DRAFT');
   a.equal(bucketObjects.has('public-editorial/dev/'+mediaId),false);
   a.equal((await ref('publicEditorialMedia/'+mediaId).get()).exists,false);
   const thumbAsset=await mediaCall('editorialMediaAsset',{mediaId,kind:'thumb'});
   a.equal(thumbAsset.result.sha256,thumbSha);

   // Archive MUST refuse referenced media already at preview/admission boundary
   await a.rejects(prepare({action:'MEDIA_ARCHIVE',mediaId,expectedRevision:2}),/DOMAIN_STATE_INVALID/);

   // Publish page -> promotes public GCS object + publicEditorialMedia + sets safe firebasestorage URL
   const pubPage=await prepare({action:'PAGE_PUBLISH',pageId:'about',expectedRevision:1});
   await call('Execute',pubPage.request,{provider:mockProvider});
   a.equal(bucketObjects.has('public-editorial/dev/'+mediaId),true);
   a.equal((await ref('publicEditorialMedia/'+mediaId).get()).exists,true);
   const pubAbout=(await ref('publicPages/about').get()).data();
   a.equal(pubAbout.sections[0].imageMediaId,mediaId);
   a.equal(pubAbout.sections[0].imageAlt,'Mutirão agroecológico');
   a(pubAbout.sections[0].imageUrl.startsWith('https://firebasestorage.googleapis.com/v0/b/'));
   a(!pubAbout.sections[0].imageUrl.includes('token='));

   // Share same image with a published timeline item -> unpublishing page MUST keep public object alive!
   const tSave=await prepare({action:'TIMELINE_SAVE_DRAFT',itemId:null,expectedRevision:0,expectedIndexRevision:0,content:{year:2025,date:'2025-06-01',title:'Marco foto',description:'Descrição',imageUrl:'',imageMediaId:mediaId,imageAlt:'Marco UFMT',order:1}});
   const tSaveRes=await call('Execute',tSave.request,{provider:mockProvider});
   const tlId=tSaveRes.result.targetId;
   const tPub=await prepare({action:'TIMELINE_PUBLISH',itemId:tlId,expectedRevision:1});
   await call('Execute',tPub.request,{provider:mockProvider});
   const unpubAbout=await prepare({action:'PAGE_UNPUBLISH',pageId:'about',expectedRevision:2});
   await call('Execute',unpubAbout.request,{provider:mockProvider});
   a.equal(bucketObjects.has('public-editorial/dev/'+mediaId),true);
   a.equal((await ref('publicEditorialMedia/'+mediaId).get()).exists,true);

   // Unpublish remaining timeline item -> revokes publicEditorialMedia ONLY without deleting public GCS bytes or history!
   const unpubTl=await prepare({action:'TIMELINE_UNPUBLISH',itemId:tlId,expectedRevision:2});
   await call('Execute',unpubTl.request,{provider:mockProvider});
   a.equal(deleteCalls,0,'Unpublish must never physically delete public storage objects');
   a.equal(bucketObjects.has('public-editorial/dev/'+mediaId),true,'Public bytes preserved behind Firestore gate');
   a.equal((await ref('publicEditorialMedia/'+mediaId).get()).exists,false);
   a.equal(bucketObjects.has('act-dev/editorial/media/'+mediaId),true);
   // Republishing the same media reuses preserved public bytes and restores publicEditorialMedia/{id}
   const repubTl=await prepare({action:'TIMELINE_PUBLISH',itemId:tlId,expectedRevision:3});
   await call('Execute',repubTl.request,{provider:mockProvider});
   a.equal(bucketObjects.has('public-editorial/dev/'+mediaId),true);
   a.equal((await ref('publicEditorialMedia/'+mediaId).get()).exists,true);
   const unpubTl2=await prepare({action:'TIMELINE_UNPUBLISH',itemId:tlId,expectedRevision:4});
   await call('Execute',unpubTl2.request,{provider:mockProvider});
   a.equal(deleteCalls,0);
   a.equal((await ref('publicEditorialMedia/'+mediaId).get()).exists,false);
   const aboutHist=(await ref('canonicalEditorialHistory/about').get()).data();
   const tlHist=(await ref('canonicalEditorialHistory/timeline').get()).data();
   a(aboutHist.events.length>=2);
   a(tlHist.events.some(e=>e.action==='TIMELINE_UNPUBLISH'));

   // Policy revocation mid-upload blocks editorialMediaTransfer at authorization boundary
   const revMediaPrep=await prepare({action:'MEDIA_UPLOAD_PREPARE',content:{name:'revogado.png',mime:'image/png',size:mainBytes.length,sha256:crypto.createHash('sha256').update(Buffer.concat([mainBytes,Buffer.from([1])])).digest('hex'),width:1280,height:720,thumbMime:'image/png',thumbSize:thumbBytes.length,thumbSha256:thumbSha,altText:'Revogação'}});
   const revMediaExec=await call('Execute',revMediaPrep.request,{provider:mockProvider});
   const revOutboxId=revMediaExec.result.outboxId;
   await ref('memberAuthzPolicies/EDITORIAL_POLICY').update({active:false});
   await a.rejects(mediaCall('editorialMediaTransfer',{step:'start',outboxId:revOutboxId}),/AUTHORIZATION_DENIED|ACCESS_REVOKED/);
   await ref('memberAuthzPolicies/EDITORIAL_POLICY').update({active:true});

   // Paginated library query honors parameter limit and text search
   const libView=await readAct({db,auth,appCheck,token:'synthetic-emulator-only',appCheckToken:'synthetic',origin:'https://geapa-convergencia-dev.web.app',body:{action:'actRead',request:{route:'/admin/conteudo-publico',params:{view:'mediaLibrary',query:'ufmt',statusFilter:'ALL',page:1}}}});
   a.equal(libView.result.data.schemaVersion,'editorial-media-library-v1');
   a.equal(libView.result.data.items.length,1);
   a.equal(libView.result.data.pageSize,8);
  });

  if(process.env.GEAPA_EDITORIAL_BROWSER_TEST==='1'){
   await t.test('browser on desktop and mobile with real HTTP, emulated Auth and Firestore',async()=>{
    await require('./editorial-browser.cjs').browserAcceptance(db,seed);
   });
  }
  console.log(JSON.stringify({emulatorOnly:true,metrics}));
 }finally{await db.terminate();}
});
