'use strict';
const {test}=require('node:test'),a=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const root=path.resolve(__dirname,'../../..');
test('ordinary and extraordinary extension cannot bypass elected mandates',()=>{const h=harness();for(const type of ['ORDINARY_EXTENSION','EXTRAORDINARY_EXTENSION'])a.throws(()=>h.create({type,target:{personId:'PES-000001',functionId:'VIG-001',endDate:'2026-12-30'}}),/ELECTIVE_ROLE_PROTECTED/);});
test('ordinary extension requires own authenticated acceptance and preserves individual evidence',()=>{const h=harness();h.docs['memberRoleCatalog/CARGO-001'].roleKey='DIRETOR_ADMINISTRATIVO';h.docs['memberFunctions/VIG-001'].scopeKey='ADMINISTRACAO';h.docs['memberFunctions/VIG-001'].endDatePlanned='2026-11-30';const r={...h.create({type:'ORDINARY_EXTENSION',target:{personId:'PES-000001',functionId:'VIG-001',endDate:'2026-12-30'}}),id:'GOV_'+'1'.repeat(32),revision:1};a.equal(r.procedure.state,'CONSENT_PENDING');const input={action:'BP_CONSENT',id:r.id,expectedRevision:1,expectedRecordRevision:1,reason:'Aceite sintético pessoal documentado',accepted:true,contentHash:r.procedure.contentHash},v={revision:1,records:[r]},other={actor:{actor:{h:{id:'PES-000002'}},derived:{currentDirectors:[{idDiretoria:'DIR-001',roleKey:'PRESIDENTE'}]}}};a.throws(()=>h.transition(input,v,other),/SELF_REQUIRED/);const next=h.transition(input,v).next;a.equal(next.procedure.state,'RECORDED');a.equal(next.procedure.consent.personId,'PES-000001');a.equal(next.procedure.enactment.state,'NOT_ENACTED');a.equal(h.docs['memberFunctions/VIG-001'].endDatePlanned,'2026-11-30');a.equal(h.transition({...input,accepted:false},v).next.procedure.state,'REJECTED');});
test('default voting period cannot be shortened by the proposer',()=>{const h=harness();a.throws(()=>h.create({days:1}),/COMMAND_PAYLOAD_INVALID/);h.c.boardProcedures.votingDaysByType={TEMPORARY_OFFICE:[7,10]};a.equal(h.create({days:10}).procedure.days,10);a.throws(()=>h.create({days:8}),/COMMAND_PAYLOAD_INVALID/);});
test('expiry cannot cancel an already determined outcome or count silence as defense',()=>{const h=harness(),r={...h.create(),id:'GOV_'+'1'.repeat(32),revision:1},p=r.procedure;p.state='OPEN';p.deadline=h.now-1;p.electorate={people:[{personId:'PES-000001'}]};p.votes=[{personId:'PES-000001',choice:'YES'}];const input={action:'BP_CANCEL',id:r.id,expectedRevision:1,expectedRecordRevision:1,reason:'Não cancelar resultado já apurado'};a.throws(()=>h.transition(input,{revision:1,records:[r]}),/PROCEDURE_IMMUTABLE/);p.state='DEFENSE_PENDING';p.type='DIRECTOR_DISMISSAL';p.target.defenseDeadline=h.now-1;p.defense=null;a.throws(()=>h.transition({...input,action:'BP_OPEN'},{revision:1,records:[r]}),/DEFENSE_OR_CONSENT_PENDING/);});
test('governance filters combine canonical board, date, type and proposer before pagination',()=>{const h=harness();vm.runInContext(fs.readFileSync(root+'/institutional/208_institutional_documentary_links.gs','utf8'),h.domain.context);const records=Array.from({length:14},(_,i)=>({id:'P'+i,title:'Projeto sintético',documentaryState:'APPROVED',procedure:{state:'APPROVED',boardId:i===0?'OTHER':'DIR-001',type:'TEMPORARY_OFFICE',proposer:'PES-000001',createdAt:Date.parse('2026-11-10T03:00:00Z'),documents:[{recordId:'DOC_SYN'}]}}));const q={query:'sintetico',meetingType:'',boardId:'DIR-001',state:'APPROVED',from:'2026-11-09',to:'2026-11-09',normVersionId:'',procedureType:'TEMPORARY_OFFICE',proposer:'PES-000001',documentId:'DOC_SYN',page:2};const result=JSON.parse(h.domain.run('(x)=>f4InstitutionalDocumentaryLinks_().page(x.records,x.q)',{records,q}));a.equal(result.pagination.total,13);a.equal(result.records.length,3);a(result.records.every(r=>r.procedure.boardId==='DIR-001'));q.to='2026-11-08';a.throws(()=>h.domain.run('(x)=>f4InstitutionalDocumentaryLinks_().page(x.records,x.q)',{records,q}));});
function harness(fixedNow=Date.parse('2026-11-18T12:00:00-04:00')){
 const h=require('./institutional-fixture.cjs').fixture('PRESIDENTE');if(fixedNow!==undefined)h.now=fixedNow;
 for(const file of ['shared/core/10_shared_core.gs','institutional/211_board_procedures.gs'])vm.runInContext(fs.readFileSync(path.join(root,file),'utf8'),h.domain.context);
 const auth={actor:{actor:{h:{id:'PES-000001'}},derived:{currentDirectors:[{idDiretoria:'DIR-001',roleKey:'PRESIDENTE'}]}}};
 const c={boardProcedures:{enabled:true,actions:['BP_ACCESS','BP_ACK','BP_NOTICE','BP_CREATE','BP_OPEN','BP_VOTE','BP_CLOSE','BP_CONSENT','BP_DEFEND','BP_CLEARANCE','BP_CANCEL'],boardIds:['DIR-001'],targetPersonIds:['PES-000001','PES-000002'],types:['TEMPORARY_OFFICE','DIRECTOR_APPOINTMENT','ADVISOR_APPOINTMENT','ORDINARY_EXTENSION','EXTRAORDINARY_EXTENSION','VOLUNTARY_EXIT','DIRECTOR_DISMISSAL','ADVISOR_END'],earlyCloseTypes:['TEMPORARY_OFFICE','EXTRAORDINARY_EXTENSION','DIRECTOR_DISMISSAL']}};
 const proposal={type:'TEMPORARY_OFFICE',title:'Diretoria sintética de projeto',object:'Finalidade estritamente sintética do projeto',basis:'Regimento, artigo 30, fixture local',boardId:'DIR-001',target:{personId:'PES-000002',linkId:'VINC-002',roleName:'Diretor de projeto sintético',purpose:'Organizar somente o projeto sintético',duties:'Acompanhar as tarefas sintéticas autorizadas',startDate:'2026-11-15',endDate:'2026-12-30',advisoryAllowed:true},documents:[],days:7};
 const transition=(input,v={revision:0,records:[]},actor=auth,clock=h.now)=>JSON.parse(h.domain.run('(x)=>f4BoardProcedures_().transition(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"a".repeat(32)},x.input,x.v,x.auth,x.c)',{input,v,auth:actor,c,now:clock}));
 const create=(patch={},actor=auth)=>transition({action:'BP_CREATE',id:'',expectedRevision:0,expectedRecordRevision:0,reason:'Teste sintético sem efeitos reais',proposal:{...proposal,...patch}},undefined,actor).next;
 const outcome=(p,now)=>JSON.parse(h.domain.run('(x)=>f4BoardProcedures_().outcome(x.p,x.now)',{p,now}));
 return {...h,auth,c,proposal,transition,create,outcome};
}
test('typed proposal preserves original graph, no appointments, grants or synthetic effects',()=>{const h=harness(),before=JSON.stringify(h.docs),r=h.create();a.equal(r.procedure.state,'DRAFT');a.equal(r.procedure.rule,'UNANIMITY');a.equal(r.formalApproval,null);a.equal(r.publication,'CLOSED');a.equal(r.meetingDate,null);a.equal(JSON.stringify(h.docs),before);a.equal(r.procedure.targetSnapshot.personId,'PES-000002');});
test('canonical policy schema requires explicit new capability and field mask',()=>{const h=harness();vm.runInContext(fs.readFileSync(root+'/members/66_member_contracts.gs','utf8'),h.domain.context);const policy={...h.policy,capabilities:['INSTITUTIONAL_BOARD_PROPOSE'],fieldMasks:{INSTITUTIONAL_BOARD_PROPOSE:['procedures']}};h.docs['memberAuthzPolicies/PROCEDURE']=policy;a.doesNotThrow(()=>h.domain.run('()=>f4MemberAuthzContracts_().policy(nodeTx.get("memberAuthzPolicies/PROCEDURE").data())',{}));policy.fieldMasks={INSTITUTIONAL_BOARD_PROPOSE:['privateProfiles']};a.throws(()=>h.domain.run('()=>f4MemberAuthzContracts_().policy(nodeTx.get("memberAuthzPolicies/PROCEDURE").data())',{}));});
test('cannot lower quorum, create a permanent office, forge proposer or vote by proxy',()=>{const h=harness();for(const patch of [{rule:'ABSOLUTE_MAJORITY'},{proposer:'OTHER'},{type:'PERMANENT_OFFICE'}])a.throws(()=>h.create(patch));const voter={actor:{actor:{h:{id:'PES-000002'}},derived:{currentDirectors:[{idDiretoria:'DIR-001',roleKey:'DIRETOR_ADMINISTRATIVO'}]}}};a.throws(()=>h.create({},voter),/PRESIDENT_REQUIRED/);});
test('appointments cannot target President or Vice, suspended links, outsiders or another board',()=>{const h=harness();a.throws(()=>h.create({type:'DIRECTOR_APPOINTMENT',target:{personId:'PES-000002',linkId:'VINC-002',roleId:'CARGO-001',startDate:'2026-11-15',endDate:'2026-12-30'}}),/ELECTIVE_ROLE_PROTECTED/);a.throws(()=>h.create({boardId:'OTHER'}));h.docs['memberLinks/VINC-002'].endDate='2026-02-01';a.throws(()=>h.create());});
test('target must be canonically effective; lifetime cannot exceed board',()=>{const h=harness();const boardEndYear=Number(h.docs['memberGovernanceBoards/DIR-001'].endDate.slice(0,4));a.throws(()=>h.create({target:{...h.proposal.target,endDate:`${boardEndYear+1}-01-01`}}),/TERM_OUTSIDE_BOARD/);a.throws(()=>h.create({target:{...h.proposal.target,personId:'MISSING'}}));});
test('results use entire frozen electorate, never respondents only',()=>{const h=harness(),base={state:'OPEN',rule:'UNANIMITY',electorate:{people:[1,2,3]},votes:[],deadline:100,allowEarlyClose:true};const votes=choices=>choices.map(choice=>({choice}));a.equal(h.outcome({...base,votes:votes(['YES','YES'])},101),'INSUFFICIENT_MANIFESTATIONS');a.equal(h.outcome({...base,votes:votes(['YES','YES','ABSTAIN'])},99),'REJECTED');a.equal(h.outcome({...base,votes:votes(['YES','YES','NO'])},101),'REJECTED');a.equal(h.outcome({...base,votes:votes(['YES','YES','YES'])},99),'APPROVED');a.equal(h.outcome({...base,rule:'ABSOLUTE_MAJORITY',votes:votes(['YES','YES'])},99),'OPEN');a.equal(h.outcome({...base,rule:'ABSOLUTE_MAJORITY',votes:votes(['YES','YES'])},101),'APPROVED');a.equal(h.outcome({...base,rule:'ABSOLUTE_MAJORITY',votes:votes(['YES','ABSTAIN'])},101),'INSUFFICIENT_MANIFESTATIONS');});
test('early close needs both all votes and explicit type setting; deadline excludes equal instant',()=>{const h=harness(),p={state:'OPEN',rule:'UNANIMITY',electorate:{people:[1]},votes:[{choice:'YES'}],deadline:100,allowEarlyClose:false};a.equal(h.outcome(p,99),'OPEN');a.equal(h.outcome(p,100),'APPROVED');});
test('composition changes suspend approval and never replace electorate',()=>{const h=harness(),p={state:'OPEN',electorate:{people:[1,2]},deadline:100,votes:[],rule:'UNANIMITY'};a.equal(JSON.parse(h.domain.run('(x)=>f4BoardProcedures_().effective(x.p,{people:[1,3]},200)',{p})),'SUSPENDED_COMPOSITION');a.deepEqual(p.electorate,{people:[1,2]});});
test('approval leaves normative gate, term exception and member executor closed',()=>{const h=harness();const r=JSON.parse(h.domain.run('()=>f4BoardProcedures_().readiness({type:"EXTRAORDINARY_EXTENSION",state:"APPROVED"})',{}));a.equal(r.state,'NOT_ENACTED');a(r.blocks.includes('ART33_SPECIFIC_EXCEPTION_REQUIRED'));a(r.blocks.includes('ELECTRONIC_PROCEDURE_NORMATIVE_ENABLEMENT_REQUIRED'));a(r.blocks.includes('CANONICAL_EFFECT_PREVIEW_REQUIRED'));});
test('stale aggregate/record revisions and material edits are rejected',()=>{const h=harness(),r={...h.create(),id:'GOV_'+'1'.repeat(32),revision:1},v={revision:1,records:[r]};a.throws(()=>h.transition({action:'BP_CANCEL',id:r.id,expectedRevision:0,expectedRecordRevision:1,reason:'Cancelamento sintético autorizado'},v),/REVISION_CONFLICT/);a.throws(()=>h.transition({action:'BP_CANCEL',id:r.id,expectedRevision:1,expectedRecordRevision:0,reason:'Cancelamento sintético autorizado'},v),/REVISION_CONFLICT/);a.throws(()=>h.transition({action:'BP_CANCEL',id:r.id,expectedRevision:1,expectedRecordRevision:1,reason:'Cancelamento sintético autorizado',target:{personId:'OTHER'}},v));});
test('cancellation preserves evidence and is immutable after final decision',()=>{const h=harness(),r={...h.create(),id:'GOV_'+'1'.repeat(32),revision:1},v={revision:1,records:[r]},q={action:'BP_CANCEL',id:r.id,expectedRevision:1,expectedRecordRevision:1,reason:'Cancelamento sintético autorizado'};const out=h.transition(q,v);a.equal(out.next.procedure.state,'CANCELLED');a.deepEqual(out.next.procedure.target,r.procedure.target);r.procedure.state='APPROVED';a.throws(()=>h.transition(q,v),/PROCEDURE_IMMUTABLE/);});
test('voluntary exit is SELF without advance notice (Art. 27, §1º) and rejects retroactive endDate',()=>{const h=harness(Date.parse('2026-11-15T12:00:00-04:00')),target={personId:'PES-000001',functionId:'VIG-001',endDate:'2026-12-01'};a.equal(h.create({type:'VOLUNTARY_EXIT',target}).procedure.state,'RECORDED');a.equal(h.create({type:'VOLUNTARY_EXIT',target:{...target,endDate:'2026-11-15'}}).procedure.state,'RECORDED');a.throws(()=>h.create({type:'VOLUNTARY_EXIT',target:{...target,endDate:'2026-11-14'}}),/TERM_OUTSIDE_BOARD/);a.throws(()=>h.create({type:'VOLUNTARY_EXIT',target:{...target,personId:'PES-000002'}}),/SELF_REQUIRED/);});
// Midnight in Cuiabá on 2 December is 04:00 UTC (2026-12-01 is rejected only starting 2026-12-02T04:00Z). Mock only this test's Date.
const noticeBoundary = Date.parse('2026-12-02T04:00:00.000Z');
const exitTarget = {personId:'PES-000001',functionId:'VIG-001',endDate:'2026-12-01'};

for (const offset of [-1, 0, 1]) {
 test('voluntary exit effective day boundary in Cuiabá, request offset '+offset+' ms', t => {
  t.mock.timers.enable({apis:['Date'], now:noticeBoundary + offset});
  const h=harness(Date.now()), proposal={type:'VOLUNTARY_EXIT',target:exitTarget};
  if (offset >= 0) {
   a.throws(()=>h.create(proposal), /TERM_OUTSIDE_BOARD/);
   return;
  }
  const before=JSON.stringify(h.docs);
  a.equal(h.create(proposal).procedure.state,'RECORDED');
  a.equal(JSON.stringify(h.docs),before);
 });
}

test('voluntary exit requires the target to be the authenticated person', t => {
 t.mock.timers.enable({apis:['Date'], now:noticeBoundary - 60000});
 const h=harness(Date.now());
 a.throws(()=>h.create({type:'VOLUNTARY_EXIT',target:{...exitTarget,personId:'PES-000002'}}), /SELF_REQUIRED/);
});

test('clearance records outstanding duties without vetoing resignation', t => {
 t.mock.timers.enable({apis:['Date'], now:noticeBoundary - 60000});
 const h=harness(Date.now()), r={...h.create({type:'VOLUNTARY_EXIT',target:exitTarget}),id:'GOV_'+'1'.repeat(32),revision:1};
 const out=h.transition({action:'BP_CLEARANCE',id:r.id,expectedRevision:1,expectedRecordRevision:1,reason:'Registro sintético de pendências',pendingDuties:'Entregar documento sintético'},{revision:1,records:[r]});
 a.equal(out.next.procedure.state,'RECORDED');
 a.equal(out.next.procedure.clearance.meaning,'DUTIES_RECORD_NOT_RESIGNATION_VETO');
});
test('enacted administrative records cannot be cancelled or mutated',()=>{const h=harness(),r={...h.create(),id:'GOV_'+'1'.repeat(32),revision:1};r.procedure.state='RECORDED';r.procedure.enactment={state:'ENACTED'};a.throws(()=>h.transition({action:'BP_CANCEL',id:r.id,expectedRevision:1,expectedRecordRevision:1,reason:'Do not erase a canonical effect'},{revision:1,records:[r]}),/PROCEDURE_IMMUTABLE/);});

test('availability and authenticated access never imply receipt, agreement or waiver',()=>{
 const h=harness(),r={...h.create(),id:'GOV_'+'2'.repeat(32),revision:1};Object.assign(r.procedure,{type:'DIRECTOR_DISMISSAL',state:'DEFENSE_PENDING',target:{personId:'PES-000001',defenseDeadline:h.now+7*86400000}});
 const base={id:r.id,expectedRevision:1,expectedRecordRevision:1,reason:'Registro sintético de acesso pessoal',contentHash:r.procedure.contentHash},v={revision:1,records:[r]};
 const accessed=h.transition({...base,action:'BP_ACCESS'},v).next;a.equal(accessed.procedure.notice.receivedAt,null);a.equal(accessed.procedure.notice.acknowledgment,null);a.equal(accessed.procedure.state,'DEFENSE_PENDING');
 a.throws(()=>h.transition({...base,action:'BP_ACCESS'},{revision:1,records:[accessed]}),/DUPLICATE_MANIFESTATION/);
 const acknowledged=h.transition({...base,action:'BP_ACK'},{revision:1,records:[accessed]},h.auth,h.now+86400000).next;
 a.equal(acknowledged.procedure.notice.receivedAt,h.now+86400000);a.equal(acknowledged.procedure.notice.defenseUntil,h.now+8*86400000);a.equal(acknowledged.procedure.defense,null);
 const ready=p=>JSON.parse(h.domain.run('(x)=>f4BoardProcedures_().noticeReady(x.p,x.now)',{p,now:h.now+7*86400000}));a.equal(ready(acknowledged.procedure),false);
 a.throws(()=>h.transition({...base,action:'BP_ACK',contentHash:'f'.repeat(64)},v),/CONTENT_VERSION_CONFLICT/);
 const other={actor:{actor:{h:{id:'PES-000002'}},derived:{currentDirectors:[{idDiretoria:'DIR-001',roleKey:'PRESIDENTE'}]}}};a.throws(()=>h.transition({...base,action:'BP_ACK'},v,other),/SELF_REQUIRED/);
});

test('external receipt cannot be invented or detached from an authorized document',()=>{
 const h=harness(),r={...h.create(),id:'GOV_'+'3'.repeat(32),revision:1};Object.assign(r.procedure,{type:'DIRECTOR_DISMISSAL',state:'DEFENSE_PENDING',target:{personId:'PES-000002',defenseDeadline:h.now+7*86400000}});
 const q={action:'BP_NOTICE',id:r.id,expectedRevision:1,expectedRecordRevision:1,reason:'Comunicação institucional sintética',contentHash:r.procedure.contentHash,receivedAt:h.now,documents:[]},v={revision:1,records:[r]};
 a.throws(()=>h.transition(q,v),/DOCUMENT_FILE_SCOPE_INVALID/);a.throws(()=>h.transition({...q,receivedAt:h.now+1},v),/NOTICE_EVIDENCE_INVALID/);a.throws(()=>h.transition({...q,receivedAt:r.procedure.createdAt-1},v),/NOTICE_EVIDENCE_INVALID/);
});

test('AUD-H07: f4BoardDuties_ aligns active director roles to Regimento 26/11/2026 while preserving historical roles',()=>{
 const h=harness();
 const getDuty=role=>JSON.parse(h.domain.run('r=>f4BoardDuties_(r)',role));
 for(const role of ['PRESIDENTE','VICE_PRESIDENTE','DIRETOR_ADMINISTRATIVO','DIRETOR_RECURSOS_HUMANOS','DIRETOR_FINANCEIRO','DIRETOR_COMUNICACAO']){
  const d=getDuty(role);
  a.equal(d.verified,true,role);
  a.match(d.source,/26\/11\/2026/,role);
 }
 for(const legacyRole of ['SECRETARIO_GERAL','SECRETARIO_EXECUTIVO','TESOUREIRO']){
  const d=getDuty(legacyRole);
  a.equal(d.verified,true,legacyRole);
  a.match(d.source,/histórico\/transição/,legacyRole);
 }
 const temp=getDuty('DIRETOR_EXTENSAO');
 a.equal(temp.verified,false);
 a.match(temp.source,/26\/11\/2026/);
});

test('Art. 27 §1º immediate VOLUNTARY_EXIT works without pending role migration and preserves historical acts',()=>{
 for(const [role,scope] of [['DIRETOR_ADMINISTRATIVO','ADMINISTRACAO'],['DIRETOR_FINANCEIRO','FINANCAS'],['TESOUREIRO','FINANCAS'],['SECRETARIO_GERAL','SECRETARIA']]){
  const h=harness(Date.parse('2026-11-26T12:00:00-04:00'));
  h.docs['memberRoleCatalog/CARGO-001'].roleKey=role;
  h.docs['memberFunctions/VIG-001'].scopeKey=scope;
  const before=JSON.stringify(h.docs);
  const created=h.create({type:'VOLUNTARY_EXIT',target:{personId:'PES-000001',functionId:'VIG-001',endDate:'2026-11-26'}});
  a.equal(created.procedure.state,'RECORDED',role);
  a.equal(created.procedure.enactment.state,'NOT_ENACTED',role);
  a.equal(JSON.stringify(h.docs),before,'historical graph must remain intact');
 }
});
