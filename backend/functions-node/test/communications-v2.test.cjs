'use strict';
Object.assign(process.env,{GEAPA_RUNTIME:'EMULATOR',GEAPA_PILOT_MODE:'SHARED_DEV',GCLOUD_PROJECT:'demo-geapa-functions-local',FUNCTIONS_EMULATOR:'true',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197'});
const {test}=require('node:test'),a=require('node:assert/strict');
const {createCamp10Fixture,op}=require('./fixtures/communications-camp10.cjs');
const {createDomain}=require('../src/domain.cjs');
const {encode}=require('../src/firestore.cjs');

test('CAMP-10 Case 1: delegated field-day invite, overlap dedup, Cuiaba schedule, opt-out & link loss before tick, replay safe',async()=>{
 const f=createCamp10Fixture();
 const aid=op();
 const initialInput={category:'ACADEMIC_EVENTS',audiences:['ALL_ACTIVE_MEMBERS','INCOMING_ONLY'],content:{title:'Convite Dia de Campo',body:'Rascunho inicial para revisão.',template:'GEAPA_COMEMORATIVO',channels:['PORTAL','EMAIL'],channelRefs:['contato.email_oficial','canal.whatsapp_membros']}};

 // 1. Director saves draft
 const saved=await f.cmdAs('UID_DIR_COM',{action:'SAVE',id:aid,expectedRevision:0,operationId:op(),input:initialInput});
 a.equal(saved.state,'DRAFT');a.equal(saved.revision,1);

 // 2. Create CAMP-08 v14 delegated grant scoped strictly to this draft & assign
 f.makeAdvisorGrant('GRANT_ASS_1',aid);
 const assigned=await f.cmdAs('UID_DIR_COM',{action:'ASSIGN_DRAFT',id:aid,expectedRevision:1,operationId:op(),advisorPersonId:f.actors.advisor.personId,grantId:'GRANT_ASS_1'});
 a.equal(assigned.state,'ASSIGNED_TO_ADVISOR');

 // 3. Advisor lists assigned, edits text only, and returns version to Director
 const advList=await f.queryAs('UID_ASS_COM',{action:'LIST_ASSIGNED',cursor:null});
 a.equal(advList.items.length,1);a.equal(advList.items[0].id,aid);
 const edited=await f.cmdAs('UID_ASS_COM',{action:'EDIT_ASSIGNED_DRAFT',id:aid,expectedRevision:2,operationId:op(),input:{title:'Dia de Campo — Fazenda Experimental',body:'Saída às 08h de Cuiabá. Traga proteção solar.',template:'GEAPA_COMEMORATIVO'}});
 a.equal(edited.revision,3);
 // Advisor CANNOT send, schedule, cancel, edit rules, or pick audiences
 await a.rejects(f.cmdAs('UID_ASS_COM',{action:'SEND',id:aid,expectedRevision:3,operationId:op(),input:initialInput,digest:'a'.repeat(64)}),/AUTHORIZATION_DENIED/);
 await a.rejects(f.cmdAs('UID_ASS_COM',{action:'SAVE_RULE',id:'ENROLLMENT_COMPLETED',expectedRevision:0,operationId:op(),input:{greeting:'x',complementaryGuidance:'y'}}),/AUTHORIZATION_DENIED/);
 const returned=await f.cmdAs('UID_ASS_COM',{action:'RETURN_ASSIGNED_DRAFT',id:aid,expectedRevision:3,operationId:op()});
 a.equal(returned.state,'RETURNED_FOR_REVIEW');

 // 4. Revoke advisor grant: Director still owns returned text, advisor loses access!
 f.docs['memberExplicitGrants/GRANT_ASS_1'].revokedAt=f.now;
 await a.rejects(f.queryAs('UID_ASS_COM',{action:'GET_ANNOUNCEMENT',id:aid}),/AUTHORIZATION_DENIED/);
 const dirView=await f.queryAs('UID_DIR_COM',{action:'GET_ANNOUNCEMENT',id:aid});
 a.equal(dirView.input.content.title,'Dia de Campo — Fazenda Experimental');
 a.equal(dirView.state,'RETURNED_FOR_REVIEW');

 // 5. Director previews with overlapping selectors & checks redundancy + channel breakdown (no individual leaks)
 const finalInput={...dirView.input,category:'ACADEMIC_EVENTS',audiences:['ALL_ACTIVE_MEMBERS','INCOMING_ONLY']};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input:finalInput});
 a.equal(prev.canConfirm,true);
 a.ok(prev.redundantSelectors.some(s=>s.includes('INCOMING_ONLY')));
 a.ok(prev.totals.overlapCount>=1);
 a.ok(prev.totals.bothChannels>=1&&prev.totals.portalOnly>=1&&prev.totals.emailOnly>=1);
 a.equal(JSON.stringify(prev).includes('P_MEM_NONE'),false,'Preview must NEVER leak individual opt-out identity');

 // 6. Schedule for 08:00 Cuiaba (UTC-04:00)
 const future8am=Date.parse('2027-01-15T08:00:00-04:00');
 const sched=await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid,expectedRevision:4,operationId:op(),input:finalInput,digest:prev.digest,scheduledFor:future8am});
 a.equal(sched.state,'SCHEDULED');

 // 7. Before dispatch: memBoth opts out of ACADEMIC_EVENTS; ingOverlap loses active link!
 f.docs['memberCommunicationPreferences/P_MEM_BOTH']={schemaVersion:'member-communication-preferences-v1',id:'P_MEM_BOTH',personId:'P_MEM_BOTH',revision:2,optionalEnabled:true,categories:{ACADEMIC_EVENTS:false,OPPORTUNITIES_AND_PARTNERSHIPS:true,INSTITUTIONAL_NEWS:true,ALUMNI_AND_RECOGNITION:true},channels:{email:true,portal:true,phoneWhatsapp:false},updatedAt:f.now};
 f.docs['memberCurrentStates/P_ING_1'].state='DESLIGADO';

 // Advance due time and execute tick
 f.docs['communicationAnnouncements/'+aid].communicationDue=Date.now()-1000;
 const run1=await f.runDue();
 const execRes=run1.find(x=>x.id===aid);
 a.equal(execRes.state,'COMPLETED');

 // Verify excluded people got NOTHING, and eligible people got EXACTLY 1
 const notifs=Object.values(f.docs).filter(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aid);
 a.equal(notifs.some(n=>n.personId==='P_MEM_BOTH'),false);
 a.equal(notifs.some(n=>n.personId==='P_ING_1'),false);
 a.equal(notifs.some(n=>n.personId==='P_MEM_NONE'),false);
 a.equal(notifs.some(n=>n.personId==='P_EGR_1'),false);
 a.equal(notifs.some(n=>n.personId==='P_DESL_1'),false);
 a.equal(notifs.some(n=>n.personId==='P_SUSP_1'),false);
 a.equal(notifs.some(n=>n.personId==='P_TECH_1'),false);
 a.equal(notifs.filter(n=>n.personId==='P_MEM_PORTAL').length,1);
 a.equal(notifs.some(n=>n.personId==='P_MEM_EMAIL'),false,'Email-only must not get Portal bell');
 const receipts=Object.values(f.docs).filter(d=>d.schemaVersion==='communication-receipt-v2'&&d.announcementId===aid);
 a.equal(receipts.some(r=>r.personId==='P_MEM_EMAIL'&&r.sent===false&&r.mode==='DRY_RUN'&&r.channel==='SIMULATED_EMAIL'),true);
 a.equal(receipts.some(r=>r.personId==='P_MEM_PORTAL'),false,'Portal-only must not get email receipt');

 // 8. Replay tick produces zero duplicates!
 const replay=await f.runDue();
 a.equal(replay.length,0);
 const receiptsAfter=Object.values(f.docs).filter(d=>d.schemaVersion==='communication-receipt-v2'&&d.announcementId===aid);
 a.equal(receiptsAfter.length,receipts.length);
});

test('CAMP-10 Case 2: direct send without advisor or extra approval, and zero-eligible disables confirmation',async()=>{
 const f=createCamp10Fixture();
 const aid=op();
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ACTIVE_BOARD'],content:{title:'Boletim Diretoria',body:'Aviso direto sem assessor.',template:'GEAPA_OPERACIONAL',channels:['PORTAL','EMAIL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
 a.equal(prev.canConfirm,true);
 a.equal(prev.totals.eligibleAnyChannel,3,'Only DIR_COM, DIR_ADM, PRES have active DIRETORIA role');
 const sent=await f.cmdAs('UID_DIR_COM',{action:'SEND',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest});
 a.equal(sent.state,'COMPLETED');

 // Zero-eligible case: everyone in ACTIVE_BOARD opts out
 for(const pid of ['P_DIR_COM','P_DIR_ADM','P_PRES']){
  f.docs['memberCommunicationPreferences/'+pid].optionalEnabled=false;
 }
 const zeroPrev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
 a.equal(zeroPrev.canConfirm,false);
 a.ok(zeroPrev.emptyReason.includes('Nenhum destinatário elegível'));
 await a.rejects(f.cmdAs('UID_DIR_COM',{action:'SEND',id:op(),expectedRevision:0,operationId:op(),input,digest:zeroPrev.digest}),/DOMAIN_STATE_INVALID/);
});

test('CAMP-10 permissions matrix, control fences and PUBLIC_CONTENT isolation',async()=>{
 const f=createCamp10Fixture();
 // Editor de páginas públicas is DENIED everywhere
 await a.rejects(f.queryAs('UID_PUB_ED',{action:'OPEN'}),/AUTHORIZATION_DENIED/);
 // Diretor Administrativo: tech read & aggregate audit ONLY
 const admOpen=await f.queryAs('UID_DIR_ADM',{action:'OPEN'});
 a.equal(admOpen.capabilities.canTechRead,true);a.equal(admOpen.capabilities.canManage,false);
 const diag=await f.queryAs('UID_DIR_ADM',{action:'TECH_DIAGNOSTICS'});
 a.equal(diag.deliveryMode,'DRY_RUN');a.equal(diag.externalEmailSent,false);
 await a.rejects(f.queryAs('UID_DIR_ADM',{action:'LIST',cursor:null}),/AUTHORIZATION_DENIED/);
 await a.rejects(f.cmdAs('UID_DIR_ADM',{action:'SAVE',id:op(),expectedRevision:0,operationId:op(),input:{category:'ACADEMIC_EVENTS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'T',body:'B',template:'GEAPA_CLASSICO',channels:['PORTAL']}}}),/AUTHORIZATION_DENIED/);
 // Presidência: institutional read ONLY, no approval queue, no manual send
 const presOpen=await f.queryAs('UID_PRES',{action:'OPEN'});
 a.equal(presOpen.capabilities.canInstRead,true);a.equal(presOpen.capabilities.canManage,false);
 const presSent=await f.queryAs('UID_PRES',{action:'SENT',audience:'ALL_ACTIVE_MEMBERS',cursor:null});
 a.ok(Array.isArray(presSent.items));
 await a.rejects(f.cmdAs('UID_PRES',{action:'SEND',id:op(),expectedRevision:0,operationId:op(),input:{category:'ACADEMIC_EVENTS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'T',body:'B',template:'GEAPA_CLASSICO',channels:['PORTAL']}},digest:'a'.repeat(64)}),/AUTHORIZATION_DENIED/);
 // Control disabled / expired / missing
 f.docs['communicationsControl/current'].enabled=false;
 await a.rejects(f.queryAs('UID_DIR_COM',{action:'OPEN'}),/PILOT_DISABLED/);
 delete f.docs['communicationsControl/current'];
 await a.rejects(f.queryAs('UID_DIR_COM',{action:'OPEN'}),/PILOT_DISABLED/);
});

test('CAMP-10 truthful 36-key catalog, ENROLLMENT_COMPLETED welcome edit, anti-hardcoding & reconciler after disable',async()=>{
 const f=createCamp10Fixture();
 const open=await f.queryAs('UID_DIR_COM',{action:'OPEN'});
 a.equal(open.rulesCatalog.length,36);
 a.equal(open.rulesCatalog.filter(x=>x.classification==='GOVERNABLE_EDITABLE').length,1);
 a.equal(open.rulesCatalog.filter(x=>x.classification==='GOVERNABLE_PROTECTED').length,1);
 a.equal(open.rulesCatalog.find(x=>x.id==='ENROLLMENT_REGISTERED').classification,'LEGACY_INACTIVE');
 a.equal(open.rulesCatalog.find(x=>x.id==='ENROLLMENT_ACTIVATED_PRESIDENCY').postActivationOnly,true);
 a.equal(open.rulesCatalog.find(x=>x.id==='BOARD_CONFIDENTIAL_NOTICE').confidential,true);

 // Block hardcoded WhatsApp invite URL in welcome edit
 await a.rejects(f.cmdAs('UID_DIR_COM',{action:'SAVE_RULE',id:'ENROLLMENT_COMPLETED',expectedRevision:0,operationId:op(),input:{greeting:'Entre em https://chat.whatsapp.com/ABC123',complementaryGuidance:'Guia'}}),/COMMAND_PAYLOAD_INVALID/);

 // Reject changing locked template on ENROLLMENT_COMPLETED (both preview and save)
 await a.rejects(f.cmdAs('UID_DIR_COM',{action:'SAVE_RULE',id:'ENROLLMENT_COMPLETED',expectedRevision:0,operationId:op(),input:{greeting:'Bem-vindo(a)!',complementaryGuidance:'Guia',template:'GEAPA_CLASSICO'}}),/SCHEMA_INVALID|COMMAND_PAYLOAD_INVALID/);
 await a.rejects(f.queryAs('UID_DIR_COM',{action:'RULE_PREVIEW',id:'ENROLLMENT_COMPLETED',input:{greeting:'Bem-vindo(a)!',complementaryGuidance:'Guia',template:'GEAPA_CLASSICO'}}),/SCHEMA_INVALID|COMMAND_PAYLOAD_INVALID/);

 // Valid welcome preview does NOT save; valid welcome edit persists GEAPA_COMEMORATIVO locked
 const prevBeforeSave=await f.queryAs('UID_DIR_COM',{action:'RULE_PREVIEW',id:'ENROLLMENT_COMPLETED',input:{greeting:'Prévia apenas, {{destinatario.nome}}!',complementaryGuidance:'Sem salvar ainda.'}});
 a.equal(prevBeforeSave.template,'GEAPA_COMEMORATIVO');
 a.equal(prevBeforeSave.templateLocked,true);
 a.ok(prevBeforeSave.portal.body.includes('Novo Membro'));
 a.ok(prevBeforeSave.email.html.includes('DRY_RUN')||prevBeforeSave.email.html.includes('SIMULAÇÃO'));
 a.equal(f.docs['communicationRules/ENROLLMENT_COMPLETED'],undefined,'RULE_PREVIEW must not persist rule');

 const okEdit=await f.cmdAs('UID_DIR_COM',{action:'SAVE_RULE',id:'ENROLLMENT_COMPLETED',expectedRevision:0,operationId:op(),input:{greeting:'Bem-vindo(a), {{destinatario.nome}}!',complementaryGuidance:'Participe das reuniões quinzenais.'}});
 a.equal(okEdit.revision,1);
 a.equal(okEdit.template,'GEAPA_COMEMORATIVO');

 // Disable Central control AFTER capture: reconciler MUST still deliver captured essential outbox!
 const capOpId=op();
 const req={operationId:capOpId,digest:'b'.repeat(64),commandType:'members.voluntary.submit',target:{personId:'P_MEM_BOTH'}};
 const domain=createDomain(raw=>{const q=JSON.parse(raw);return JSON.stringify(f.docs[q.path]?encode(f.docs[q.path]):null);});
 const outbox=JSON.parse(domain.run('x=>f4Communications_().capture(nodeRead,f4MemberNotifications_().plan(nodeRead,x,[]),x.now)',{...req,now:f.now}));
 a.ok(outbox.communication);
 Object.assign(f.docs,{['jobOutbox/'+capOpId]:outbox,['commandRequests/'+capOpId]:req,['commandLedger/'+capOpId]:{state:'COMPLETED',digest:req.digest},['memberAudit/'+capOpId]:{digest:req.digest}});
 f.docs['communicationsControl/current'].enabled=false;
 const rec=await f.runDue();
 a.equal(rec.find(x=>x.id===capOpId)?.state,'COMPLETED');
 const recReplay=await f.runDue();
 a.equal(recReplay.length,0);
});

test('CAMP-10 director change blocks scheduled announcement without automatic transfer',async()=>{
 const f=createCamp10Fixture();
 const aid=op();
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Aviso Agendado',body:'Teste troca de diretoria.',template:'GEAPA_CLASSICO',channels:['PORTAL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
 await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:f.now+60000});
 // Cancel original director function before due time
 f.docs['memberFunctions/FN_P_DIR_COM'].endDateReal='2026-06-01';
 f.docs['communicationAnnouncements/'+aid].communicationDue=Date.now()-1000;
 const res=await f.runDue();
 a.equal(res.find(x=>x.id===aid)?.state,'BLOCKED');
});

test('CAMP-10 ALUMNI_AND_RECOGNITION never auto-includes EGRESSO',async()=>{
 const f=createCamp10Fixture();
 const input={category:'ALUMNI_AND_RECOGNITION',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Reconhecimento',body:'Homenagem.',template:'GEAPA_COMEMORATIVO',channels:['PORTAL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
 a.ok(prev.canConfirm);
 const aid=op();
 await f.cmdAs('UID_DIR_COM',{action:'SEND',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest});
 const deliveredToEgresso=Object.values(f.docs).some(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aid&&d.personId==='P_EGR_1');
 a.equal(deliveredToEgresso,false);
});

test('CAMP-10 concurrent advisor edit conflict, advisor function loss, and binding swap denial',async()=>{
 const f=createCamp10Fixture();
 const aid=op();
 const input={category:'ACADEMIC_EVENTS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Minuta',body:'Texto 1',template:'GEAPA_CLASSICO',channels:['PORTAL']}};
 await f.cmdAs('UID_DIR_COM',{action:'SAVE',id:aid,expectedRevision:0,operationId:op(),input});
 f.makeAdvisorGrant('GRANT_CONC_1',aid);
 await f.cmdAs('UID_DIR_COM',{action:'ASSIGN_DRAFT',id:aid,expectedRevision:1,operationId:op(),advisorPersonId:f.actors.advisor.personId,grantId:'GRANT_CONC_1'});
 // Concurrent edit conflict: stale revision 1 rejected, valid revision 2 succeeds
 await a.rejects(f.cmdAs('UID_ASS_COM',{action:'EDIT_ASSIGNED_DRAFT',id:aid,expectedRevision:1,operationId:op(),input:{title:'Stale',body:'Stale',template:'GEAPA_CLASSICO'}}),/REVISION_CONFLICT/);
 const ok1=await f.cmdAs('UID_ASS_COM',{action:'EDIT_ASSIGNED_DRAFT',id:aid,expectedRevision:2,operationId:op(),input:{title:'Rev 3',body:'Atualizado',template:'GEAPA_CLASSICO'}});
 a.equal(ok1.revision,3);
 // Advisor loses function -> immediately denied!
 f.docs['memberFunctions/FN_P_ASS_COM'].endDateReal='2026-06-01';
 await a.rejects(f.cmdAs('UID_ASS_COM',{action:'RETURN_ASSIGNED_DRAFT',id:aid,expectedRevision:3,operationId:op()}),/AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);
 // Director still reads the saved text cleanly!
 const dirRead=await f.queryAs('UID_DIR_COM',{action:'GET_ANNOUNCEMENT',id:aid});
 a.equal(dirRead.input.content.title,'Rev 3');
 // Binding version swap denies director access immediately (keep memberAuthBindings schema invariant: bindingVersion===revision<=sourceRevision)
 Object.assign(f.docs['memberAuthBindings/UID_DIR_COM'],{bindingVersion:2,revision:2,sourceRevision:2});
 f.docs['communicationsControl/current'].delegatedGrantsEnabled=false;
 await a.rejects(f.queryAs('UID_DIR_COM',{action:'OPEN'}),/AUTHORIZATION_DENIED|M13_AUTHZ_DENIED|BINDING_STALE/);
});

test('CAMP-10 offline PROD vs DEV URL isolation check (zero DEV URL leakage in PROD)',()=>{
 const {execFileSync}=require('node:child_process');
 const path=require('node:path');
 const out=execFileSync(process.execPath,['-e',`
  const runtime=require('./src/runtime-profile.cjs');
  const dev=runtime.select({GEAPA_TARGET_ENVIRONMENT:'DEV'});
  const prod=runtime.select({GEAPA_TARGET_ENVIRONMENT:'PROD'});
  console.log(JSON.stringify({devOrigin:dev.origin,prodOrigin:prod.origin}));
 `],{cwd:path.resolve(__dirname,'..'),encoding:'utf8'});
 const profiles=JSON.parse(out);
 a.equal(profiles.devOrigin,'https://geapa-convergencia-dev.web.app');
 a.equal(profiles.prodOrigin,'https://portal-geapa.web.app');
 const notifSrc=require('node:fs').readFileSync(path.resolve(__dirname,'../../../members/109_member_notifications.gs'),'utf8');
 a.ok(notifSrc.includes('function portalBaseUrl()'));
 a.ok(notifSrc.includes("f4ExecutionEnvironment_().production?'https://portal-geapa.web.app':'https://geapa-convergencia-dev.web.app'"));
 a.ok(!notifSrc.includes("const url='https://geapa-convergencia-dev.web.app"));
});

test('CAMP-10 VOLUNTARY_RECEIVED protected compatibility prevents duplicate V1/V2 delivery',async()=>{
 const f=createCamp10Fixture();
 const capOpId=op();
 const req={operationId:capOpId,digest:'c'.repeat(64),commandType:'members.voluntary.submit',target:{personId:'P_MEM_BOTH'}};
 const domain=createDomain(raw=>{const q=JSON.parse(raw);return JSON.stringify(f.docs[q.path]?encode(f.docs[q.path]):null);});
 const outbox=JSON.parse(domain.run('x=>f4Communications_().capture(nodeRead,f4MemberNotifications_().plan(nodeRead,x,[]),x.now)',{...req,now:f.now}));
 a.ok(outbox.communication);
 a.equal(outbox.communication.ruleId,'VOLUNTARY_RECEIVED');
 Object.assign(f.docs,{['jobOutbox/'+capOpId]:outbox,['commandRequests/'+capOpId]:req,['commandLedger/'+capOpId]:{state:'COMPLETED',digest:req.digest},['memberAudit/'+capOpId]:{digest:req.digest}});
 // Cannot pause or edit protected VOLUNTARY_RECEIVED rule
 await a.rejects(f.cmdAs('UID_DIR_COM',{action:'SAVE_RULE',id:'VOLUNTARY_RECEIVED',expectedRevision:0,operationId:op(),input:{greeting:'x',complementaryGuidance:'y',template:'GEAPA_OPERACIONAL'}}),/COMMAND_PAYLOAD_INVALID/);
 // Run V2 automatic delivery twice -> single bell notification
 const first=await f.runDue();
 a.equal(first.find(x=>x.id===capOpId)?.state,'COMPLETED');
 const second=await f.runDue();
 a.equal(second.length,0);
 const notifs=Object.values(f.docs).filter(d=>d.schemaVersion==='member-notification-v1'&&d.operationId===capOpId);
 a.equal(notifs.length,1);
});

test('CAMP-10 newly eligible member after confirm excluded from frozen snapshot; overdue schedule after re-enable blocked with SCHEDULE_MISSED_NO_RETROACTIVE_SEND',async()=>{
 const f=createCamp10Fixture();
 const input={category:'ACADEMIC_EVENTS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Snapshot Congelado',body:'Teste snapshot.',template:'GEAPA_OPERACIONAL',channels:['PORTAL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
 const aid=op();
 const sched=await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:Date.now()+60000});
 a.equal(sched.state,'SCHEDULED');
 // Add a newly eligible member AFTER confirmation -> must NOT receive message!
 f.makePerson({personId:'P_LATE_JOIN',name:'Tardio Sintético',state:'MEMBRO_EFETIVO',email:'tardio@geapa.org'});
 f.docs['communicationAudienceRoster/current'].personIds.push('P_LATE_JOIN');
 f.docs['communicationAnnouncements/'+aid].communicationDue=Date.now()-1000;
 const ran=await f.runDue();
 a.equal(ran.find(x=>x.id===aid)?.state,'COMPLETED');
 a.equal(Object.values(f.docs).some(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aid&&d.personId==='P_LATE_JOIN'),false,'Late joiner must be excluded from frozen snapshot');

 // Control disabled while scheduled -> overdue -> control re-enabled WITH valid author -> BLOCKED (NO retroactive send!)
 const aid2=op();
 const prev2=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
 await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid2,expectedRevision:0,operationId:op(),input,digest:prev2.digest,scheduledFor:Date.now()+60000});
 f.docs['communicationAnnouncements/'+aid2].communicationDue=Date.now()-1000;
 f.docs['communicationsControl/current'].enabled=false;
 const paused=await f.runDue();
 a.equal(paused.find(x=>x.id===aid2)?.state,'PAUSED_CONTROL_DISABLED');
 a.equal(f.docs['communicationAnnouncements/'+aid2].pausedControlDisabled,true);
 f.docs['communicationsControl/current'].enabled=true;
 const reenabled=await f.runDue();
 a.equal(reenabled.find(x=>x.id===aid2)?.state,'BLOCKED');
 a.equal(reenabled.find(x=>x.id===aid2)?.code,'SCHEDULE_MISSED_NO_RETROACTIVE_SEND');
 a.equal(f.docs['communicationAnnouncements/'+aid2].blockReason,'SCHEDULE_MISSED_NO_RETROACTIVE_SEND');
 a.equal(Object.values(f.docs).some(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aid2),false,'Must NOT send retroactively after re-enable');
});

test('CAMP-10 valid CANCEL on SCHEDULED announcement (advisor denied, director cancels, zero delivery) vs malformed CANCEL (SCHEMA_INVALID)',async()=>{
 const f=createCamp10Fixture();
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ACTIVE_BOARD'],content:{title:'Cancelamento Valido',body:'Teste cancelamento.',template:'GEAPA_OPERACIONAL',channels:['PORTAL','EMAIL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
 const aid=op();
 const sched=await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:Date.now()+60000});
 a.equal(sched.state,'SCHEDULED');
 const dueBefore=f.docs['communicationAnnouncements/'+aid].communicationDue;

 // Valid CANCEL shape by advisor -> AUTHORIZATION_DENIED, schedule untouched
 await a.rejects(f.cmdAs('UID_ASS_COM',{action:'CANCEL',id:aid,expectedRevision:sched.revision,operationId:op()}),/AUTHORIZATION_DENIED/);
 a.equal(f.docs['communicationAnnouncements/'+aid].state,'SCHEDULED');
 a.equal(f.docs['communicationAnnouncements/'+aid].communicationDue,dueBefore);

 // Malformed CANCEL shape (extra reason field) -> SCHEMA_INVALID (separate contract test)
 await a.rejects(f.cmdAs('UID_DIR_COM',{action:'CANCEL',id:aid,expectedRevision:sched.revision,operationId:op(),reason:'Extra proibido'}),/SCHEMA_INVALID|COMMAND_PAYLOAD_INVALID/);
 a.equal(f.docs['communicationAnnouncements/'+aid].state,'SCHEDULED');

 // Valid CANCEL shape by director -> CANCELLED, communicationDue removed, zero delivery later
 const cancelled=await f.cmdAs('UID_DIR_COM',{action:'CANCEL',id:aid,expectedRevision:sched.revision,operationId:op()});
 a.equal(cancelled.state,'CANCELLED');
 a.equal(f.docs['communicationAnnouncements/'+aid].communicationDue,undefined);
 const dueRan=await f.runDue();
 a.equal(dueRan.length,0);
 a.equal(Object.values(f.docs).some(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aid),false);
});

test('CAMP-10 normal 3-minute delay between 5-minute scheduler cycles delivers once (not blocked as missed)',async()=>{
 const f=createCamp10Fixture();
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ACTIVE_BOARD'],content:{title:'Atraso Normal 3min',body:'Deve entregar uma vez no ciclo valido.',template:'GEAPA_OPERACIONAL',channels:['PORTAL']}};
 const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
 const aid=op();
 await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:Date.now()+60000});
 // Simulate normal scheduler tick lag of 3 minutes (< 15 min grace, control never disabled)
 f.docs['communicationAnnouncements/'+aid].communicationDue=Date.now()-3*60*1000;
 const first=await f.runDue();
 a.equal(first.find(x=>x.id===aid)?.state,'COMPLETED');
 const replay=await f.runDue();
 a.equal(replay.length,0);
 const delivered=Object.values(f.docs).filter(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aid);
 a.equal(delivered.length,3,'ACTIVE_BOARD has 3 active directors');
});

test('CAMP-10 COM_NEWS_PREP maps to COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED keeping COM_PUBLIC_DRAFT separate',()=>{
 const fs=require('node:fs'),path=require('node:path');
 const src=fs.readFileSync(path.resolve(__dirname,'../../../institutional/211_board_procedures.gs'),'utf8');
 a.match(src,/\{id:'COM_NEWS_PREP',label:'Preparação de comunicados e notícias',capability:'COMMUNICATIONS_ANNOUNCEMENT_DRAFT_ASSIGNED'\}/);
 a.match(src,/\{id:'COM_PUBLIC_DRAFT',label:'Elaboração de rascunhos da área pública',capability:'PUBLIC_CONTENT_DRAFT_EDIT'\}/);
 const idxSrc=fs.readFileSync(path.resolve(__dirname,'../src/index.cjs'),'utf8');
 a.match(idxSrc,/GEAPA_COMMUNICATIONS_SCHEDULER_ENABLED==='true'/);
 a.match(idxSrc,/every 5 minutes/);
 a.match(idxSrc,/maxInstances:1,concurrency:1/);
 a.match(idxSrc,/retryCount:0/);
});

test('CAMP-10 Codex fixes: restricted MEMBERS channel per category, SEND-from-BLOCKED resets batches, independent jobOutbox budget, and FAILED_ISOLATED drops communicationDue',async()=>{
 // 1. Restricted MEMBERS channel (MEMBRO_EFETIVO only) must NOT leak to MEMBRO_INGRESSANTE in mixed batch
 const f=createCamp10Fixture();
 f.makePerson({personId:'P_ING_LINK',name:'Ingressante Teste',state:'MEMBRO_INGRESSANTE',email:'ing.link@geapa.org'});
 f.docs['communicationAudienceRoster/current'].personIds.push('P_ING_LINK');
 f.docs['institutionalIdentity/current']={
  schemaVersion:'institutional-identity-v1',id:'current',revision:1,
  identity:{officialName:'GEAPA',officialAcronym:'GEAPA',foundedAt:'',institutionalNature:'',purposes:'',mission:'',vision:'',values:'',slogan:'Lema',shortDescription:'',institutionalDescription:'',logoUrl:'',logoAlt:'',brandIdentity:{primaryColor:'#167d0a',secondaryColor:'#5c371a',accentColor:'#183f32',darkColor:'#163226',signatureText:''}},
  affiliation:{university:'',universityAcronym:'',campus:'',institute:'',instituteAcronym:'',primaryCourseId:null,otherAffiliations:[],municipality:'',stateCode:'',address:'',meetingPlace:'',institutionalLinks:[],publicVisibility:{showAddress:true,showUniversity:true,showInstitute:true,showPrimaryCourse:true}},
  channels:[
   {id:'ch-efet',purpose:'WHATSAPP_MEMBERS_GROUP',type:'WHATSAPP_GROUP',label:'Grupo Efetivos',value:'https://example.invalid/efetivos-only',description:'',visibility:'MEMBERS',active:true,essential:false,order:1,showInPublic:false,showInMemberArea:true,showInCommunications:true,audienceTypes:['MEMBRO_EFETIVO'],updatedAt:null,updatedByPersonId:null}
  ],
  customFields:[],updatedAt:null,updatedByPersonId:null,lastOperationId:null
 };
 const inputLink={category:'INSTITUTIONAL_NEWS',audiences:['ALL_ACTIVE_MEMBERS'],content:{title:'Aviso Canais',body:'Texto base.',template:'GEAPA_OPERACIONAL',channels:['PORTAL'],channelRefs:['canal.whatsapp_membros']}};
 const prevLink=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input:inputLink});
 const aidLink=op();
 const sentLink=await f.cmdAs('UID_DIR_COM',{action:'SEND',id:aidLink,expectedRevision:0,operationId:op(),input:inputLink,digest:prevLink.digest});
 a.equal(sentLink.state,'COMPLETED');
 const ingNotif=Object.values(f.docs).find(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aidLink&&d.personId==='P_ING_LINK');
 const efNotif=Object.values(f.docs).find(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aidLink&&d.personId==='P_MEM_BOTH');
 a.ok(ingNotif&&efNotif,'Both recipients receive the announcement');
 a.equal(ingNotif.body.includes('efetivos-only'),false,'Incoming member must NOT receive effective-only channel link');
 a.equal(efNotif.body.includes('efetivos-only'),true,'Effective member MUST receive effective-only channel link');

 // 2. SEND-from-BLOCKED resets stale totalBatches & pausedControlDisabled so fresh batch delivers
 const f2=createCamp10Fixture();
 const inputBlk={category:'INSTITUTIONAL_NEWS',audiences:['ACTIVE_BOARD'],content:{title:'Reenviopos Bloqueio',body:'Corpo inicial.',template:'GEAPA_OPERACIONAL',channels:['PORTAL']}};
 const prevBlk=await f2.queryAs('UID_DIR_COM',{action:'PREVIEW',input:inputBlk});
 const aidBlk=op();
 await f2.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aidBlk,expectedRevision:0,operationId:op(),input:inputBlk,digest:prevBlk.digest,scheduledFor:Date.now()+60000});
 // Simulate paused + missed -> BLOCKED with stale batch doc left behind
 f2.docs['communicationAnnouncements/'+aidBlk].state='BLOCKED';
 f2.docs['communicationAnnouncements/'+aidBlk].totalBatches=1;
 f2.docs['communicationAnnouncements/'+aidBlk].pausedControlDisabled=true;
 f2.docs['communicationBatches/'+aidBlk+'_0']={schemaVersion:'communication-batch-v2',announcementId:aidBlk,batchIndex:0,personIds:['P_DIR_COM'],state:'BLOCKED',createdAt:Date.now()-1000,updatedAt:Date.now()-1000};
 const blkRev=f2.docs['communicationAnnouncements/'+aidBlk].revision;
 const resent=await f2.cmdAs('UID_DIR_COM',{action:'SEND',id:aidBlk,expectedRevision:blkRev,operationId:op(),input:inputBlk,digest:prevBlk.digest});
 a.equal(resent.state,'COMPLETED','SEND-from-BLOCKED must reset old batch metadata and deliver');
 a.equal(f2.docs['communicationAnnouncements/'+aidBlk].pausedControlDisabled,undefined);

 // 3. Static assertions for independent jobOutbox budget + FieldValue.delete() on FAILED_ISOLATED
 const fs=require('node:fs'),path=require('node:path');
 const cjsSrc=fs.readFileSync(path.resolve(__dirname,'../src/communications.cjs'),'utf8');
 a.match(cjsSrc,/processedAnn=0;/);
 a.match(cjsSrc,/processedOutbox=0/);
 a.doesNotMatch(cjsSrc,/if\(res\?\.state==='PAUSED_CONTROL_DISABLED'\)\{paused=true;break;\}/);
 a.equal((cjsSrc.match(/communicationDue:FieldValue\.delete\(\)/g)||[]).length,2,'Both catch blocks must remove communicationDue when FAILED_ISOLATED');
 const gsSrc=fs.readFileSync(path.resolve(__dirname,'../../../institutional/217_communications.gs'),'utf8');
 a.match(gsSrc,/o\.state==='FAILED_ISOLATED'\)return \{result:\{state:'FAILED_ISOLATED',skipped:true\},writes:\[\]\}/);
});

test('CAMP-10 multi-item pause (with and without tick during pause), normal 14:03->14:05 tick, director replacement during pause, and DRAFT_DELEGATES query',async()=>{
 const input={category:'INSTITUTIONAL_NEWS',audiences:['ACTIVE_BOARD'],content:{title:'Multi Pausa',body:'Teste de multiplos agendados.',template:'GEAPA_OPERACIONAL',channels:['PORTAL']}};

 // 1. Multi-item pause WITH tick during pause: ALL 3 marked pausedControlDisabled AND ALL 3 blocked after re-enable within 15 min
 {
  const f=createCamp10Fixture();
  const baseNow=Date.now();
  const ids=[op(),op(),op()];
  for(let i=0;i<3;i++){
   const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
   await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:ids[i],expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:baseNow+60000*(i+1)});
  }
  for(let i=0;i<3;i++)f.docs['communicationAnnouncements/'+ids[i]].communicationDue=baseNow-60000*(3-i);
  f.docs['communicationsControl/current'].enabled=false;
  const pausedRun=await f.runDue();
  for(const id of ids){
   a.equal(pausedRun.find(x=>x.id===id)?.state,'PAUSED_CONTROL_DISABLED','Every paused announcement must be marked, not just the first');
   a.equal(f.docs['communicationAnnouncements/'+id].pausedControlDisabled,true);
  }
  // Re-enable within 5 minutes even keeping same startsAt/epoch
  f.docs['communicationsControl/current'].enabled=true;
  const resumedRun=await f.runDue();
  for(const id of ids){
   a.equal(resumedRun.find(x=>x.id===id)?.state,'BLOCKED');
   a.equal(resumedRun.find(x=>x.id===id)?.code,'SCHEDULE_MISSED_NO_RETROACTIVE_SEND');
   a.equal(Object.values(f.docs).some(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===id),false);
  }
 }

 // 2. Multi-item pause WITHOUT tick during pause: re-enable with resumedAt/epoch bump blocks ALL 3 within 15 min
 {
  const f=createCamp10Fixture();
  const baseNow=Date.now();
  const ids=[op(),op(),op()];
  for(let i=0;i<3;i++){
   const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
   await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:ids[i],expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:baseNow+60000*(i+1)});
  }
  for(let i=0;i<3;i++)f.docs['communicationAnnouncements/'+ids[i]].communicationDue=baseNow-60000*(3-i);
  // Zero ticks during pause! Re-enable bumps epoch and sets resumedAt=baseNow
  f.docs['communicationsControl/current'].epoch=(f.docs['communicationsControl/current'].epoch||1)+1;
  f.docs['communicationsControl/current'].resumedAt=baseNow;
  const resumedRun=await f.runDue();
  for(const id of ids){
   a.equal(resumedRun.find(x=>x.id===id)?.state,'BLOCKED');
   a.equal(resumedRun.find(x=>x.id===id)?.code,'SCHEDULE_MISSED_NO_RETROACTIVE_SEND');
   a.equal(Object.values(f.docs).some(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===id),false);
  }
 }

 // 3. Normal active tick (14:03 scheduled -> 14:05 processed, Central continuously active) delivers ONCE
 {
  const f=createCamp10Fixture();
  const prev=await f.queryAs('UID_DIR_COM',{action:'PREVIEW',input});
  const aid=op();
  await f.cmdAs('UID_DIR_COM',{action:'SCHEDULE',id:aid,expectedRevision:0,operationId:op(),input,digest:prev.digest,scheduledFor:Date.now()+60000});
  f.docs['communicationAnnouncements/'+aid].communicationDue=Date.now()-2*60*1000;
  const first=await f.runDue();
  a.equal(first.find(x=>x.id===aid)?.state,'COMPLETED');
  const second=await f.runDue();
  a.equal(second.length,0);
  a.equal(Object.values(f.docs).filter(d=>d.schemaVersion==='member-notification-v1'&&d.metadata?.announcementId===aid).length,3);
 }

 // 4. DRAFT_DELEGATES returns eligible advisor name, rejects non-manager, omits revoked grants
 {
  const f=createCamp10Fixture();
  const aid=op();
  await f.cmdAs('UID_DIR_COM',{action:'SAVE',id:aid,expectedRevision:0,operationId:op(),input});
  const emptyDel=await f.queryAs('UID_DIR_COM',{action:'DRAFT_DELEGATES',id:aid});
  a.equal(emptyDel.delegatedGrantsEnabled,true);
  a.deepEqual(emptyDel.eligibleGrants,[]);
  const gid='GR_CAMP10_TEST_DELEGATES';
  f.makeAdvisorGrant(gid,aid);
  const populated=await f.queryAs('UID_DIR_COM',{action:'DRAFT_DELEGATES',id:aid});
  a.equal(populated.eligibleGrants.length,1);
  a.equal(populated.eligibleGrants[0].grantId,gid);
  a.equal(populated.eligibleGrants[0].advisorPersonId,'P_ASS_COM');
  a.ok(typeof populated.eligibleGrants[0].advisorName==='string'&&populated.eligibleGrants[0].advisorName.length>0);
  await a.rejects(f.queryAs('UID_ASS_COM',{action:'DRAFT_DELEGATES',id:aid}),/AUTHORIZATION_DENIED/);
  // Revoke grant -> omitted from eligibleGrants
  f.docs['memberExplicitGrants/'+gid].active=false;
  f.docs['memberExplicitGrants/'+gid].revokedAt=Date.now();
  const afterRev=await f.queryAs('UID_DIR_COM',{action:'DRAFT_DELEGATES',id:aid});
  a.deepEqual(afterRev.eligibleGrants,[]);
 }
});
