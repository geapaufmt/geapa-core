'use strict';
const {test}=require('node:test'),a=require('node:assert/strict');
const enabled=process.env.GEAPA_AXIS_FIRESTORE_EMULATOR_TEST==='1';
async function setup(t,options={}){
 const h=await require('./fixtures/axis-native.cjs')(t,{voters:3,realAuth:true,...options});
 h.act=async(action,extra={})=>{const d=await h.read();return h.call('execute',await h.prepare({action,expectedRevision:d.revision,expectedDraftRevision:d.draftRevision,...extra}));};
 const {reference,documentedUpdatedAt,...item}=(await h.read()).items[0];
 a.equal((await h.act('DRAFT_SAVE',{items:[{...item,active:false}]})).result.state,'COMPLETED');
 h.hash=(await h.read()).draft.contentHash;
 a.equal((await h.act('PROPOSE',{contentHash:h.hash,basis:'Proposta sintetica de alteracao estrutural',days:7,materiality:'STRUCTURAL'})).result.state,'COMPLETED');
 h.vote=choice=>h.act('VOTE',{contentHash:h.hash,choice});
 h.publish=()=>h.act('PUBLISH',{contentHash:h.hash,basis:'Publicacao da decisao sintetica',minutesRef:'',materiality:'STRUCTURAL'});
 return h;
}
test('native Firestore and Auth: absolute majority, personal vote, owner isolation and immutable history',{skip:!enabled},async t=>{
 const h=await setup(t);a.equal((await h.read()).proposal.electorate.people.length,3);
 a.equal((await h.publish()).result.state,'FAILED');
 const initial=await h.read(),ownVote=await h.prepare({action:'VOTE',choice:'YES',contentHash:h.hash,expectedRevision:1,expectedDraftRevision:initial.draftRevision});
 const first=await h.call('execute',ownVote);a.equal(first.result.state,'COMPLETED');
 // Rectification replaces the same person's vote, never adds a second vote.
 a.equal((await h.vote('YES')).result.state,'COMPLETED');a.equal((await h.read()).proposal.votes.length,1);
 h.setUid('CF_VOTER_2');a.equal((await h.read()).rights.canManage,false);a.equal((await h.read()).rights.canVote,true);
 await a.rejects(h.call('execute',ownVote));
 a.equal((await h.vote('YES')).result.state,'COMPLETED');a.equal((await h.read()).proposal.effectiveState,'OPEN');
 h.setUid('CF_VOTER_3');a.equal((await h.vote('ABSTAIN')).result.state,'COMPLETED');
 h.setUid('CF_ADMIN');a.equal((await h.read()).proposal.effectiveState,'APPROVED');
 a.equal((await h.publish()).result.state,'COMPLETED');
 const history=await h.get('canonicalEditorial/EIXOS_REV_2');a.equal(history.deliberation.rule,'ABSOLUTE_MAJORITY');a.equal(history.deliberation.votes.length,3);
 a.equal((await h.get('canonicalPresentations/SYN_OLD')).revision,4);a.equal((await h.get('presentationQuotaOccupancies/SYN_OLD')).revision,2);
});

test('temporary director votes through canonical term and vote-only policy without management access',{skip:!enabled},async t=>{
 const h=await setup(t,{temporaryVoter:true}),d=await h.read();
 a.equal(d.proposal.electorate.people.length,3);
 h.setUid('CF_VOTER_3');
 const payload={action:'VOTE',choice:'YES',contentHash:h.hash,expectedRevision:1,expectedDraftRevision:d.draftRevision};
 const q=await h.prepare(payload);a.equal((await h.call('execute',q)).result.state,'COMPLETED');
 await a.rejects(h.prepare({action:'DISCARD_DRAFT',expectedRevision:1,expectedDraftRevision:d.draftRevision+1}));
 h.setUid('CF_ADMIN');a.equal((await h.read()).proposal.votes.length,1);
});
test('native authorization rechecks revoked vote policy and board composition before publication',{skip:!enabled},async t=>{
 const h=await setup(t);await h.vote('YES');h.setUid('CF_VOTER_2');
 const d=await h.read(),q=await h.prepare({action:'VOTE',choice:'YES',contentHash:h.hash,expectedRevision:1,expectedDraftRevision:d.draftRevision});
 await h.db.doc('memberAuthzPolicies/AXIS_POLICY_2').update({active:false});
 await a.rejects(h.call('execute',q));h.setUid('CF_ADMIN');a.equal((await h.read()).proposal.votes.length,1);
 await h.db.doc('memberAuthzPolicies/AXIS_POLICY_2').update({active:true});
 h.setUid('CF_VOTER_2');await h.vote('YES');h.setUid('CF_VOTER_3');await h.vote('NO');h.setUid('CF_ADMIN');
 a.equal((await h.read()).proposal.effectiveState,'APPROVED');
 await h.db.doc('memberFunctions/VIG-003').update({revision:2});
 a.equal((await h.read()).proposal.effectiveState,'SUSPENDED_COMPOSITION');a.equal((await h.publish()).result.state,'FAILED');
 a.equal((await h.get(h.anchor)).revision,1);
 a.equal((await h.act('DISCARD_DRAFT')).result.state,'COMPLETED');
});
test('native rejection, expiry and changed content cannot publish and retain their decision',{skip:!enabled},async t=>{
 const h=await setup(t);await h.vote('YES');h.setUid('CF_VOTER_2');await h.vote('NO');h.setUid('CF_VOTER_3');await h.vote('ABSTAIN');h.setUid('CF_ADMIN');
 const d=await h.read();a.equal(d.proposal.effectiveState,'REJECTED');a.equal((await h.publish()).result.state,'FAILED');
 a.equal((await h.act('DISCARD_DRAFT')).result.state,'COMPLETED');a.equal((await h.get('canonicalEditorial/EIXOS_DELIB_'+d.proposal.id)).state,'REJECTED');
 const second=await setup(t);
 a.equal((await second.act('DRAFT_SAVE',{items:[{...(await second.read()).draft.items[0]}]})).result.state,'FAILED');
 await second.db.doc('canonicalEditorial/EIXOS_DRAFT').update({'proposal.deadline':Date.now()-1000});
 a.equal((await second.read()).proposal.effectiveState,'INSUFFICIENT_MANIFESTATIONS');a.equal((await second.vote('YES')).result.state,'FAILED');a.equal((await second.publish()).result.state,'FAILED');
});

test('AUD-H01: canonical executor enforces readModelCommands and ACT_FLOW route gates directly without UI reliance',{skip:!enabled},async t=>{
 const h=await setup(t);
 // 1. Removing AXIS_CONTENT_PUBLISH from readModelCommands updates rights AND blocks direct PUBLISH.
 await h.db.doc('projectionRecoveryControl/current').update({readModelCommands:['AXIS_CONTENT_SAVE','AXIS_CONTENT_VOTE']});
 a.equal((await h.read()).rights.canPublish,false);
 a.equal((await h.publish()).result.state,'FAILED');
 a.equal((await h.get(h.anchor)).revision,1);
 await h.db.doc('projectionRecoveryControl/current').update({readModelCommands:['AXIS_CONTENT_SAVE','AXIS_CONTENT_PUBLISH','AXIS_CONTENT_VOTE']});

 // 2. Disabling ACT_FLOW_AXIS_CONTENT_PUBLISH denies direct PUBLISH even if actor holds PRESENTATION_PLAN_MANAGE.
 await h.db.doc('commandExecutorRoutes/ACT_FLOW_AXIS_CONTENT_PUBLISH').update({state:'DISABLED'});
 a.equal((await h.read()).rights.canPublish,false);
 await a.rejects(h.publish(),/ACCESS_REVOKED/);
 await h.db.doc('commandExecutorRoutes/ACT_FLOW_AXIS_CONTENT_PUBLISH').update({state:'ACTIVE'});

 // 3. Actor without PRESENTATION_PLAN_MANAGE (CF_VOTER_2) cannot DRAFT_SAVE, PROPOSE or PUBLISH directly.
 h.setUid('CF_VOTER_2');
 await a.rejects(h.act('DRAFT_SAVE',{items:[{...((await h.read()).items[0]),reference:undefined,documentedUpdatedAt:undefined,active:false}]}),/AUTHORIZATION_DENIED/);
 await a.rejects(h.publish(),/AUTHORIZATION_DENIED/);
 h.setUid('CF_ADMIN');

 // 4. Disabling ACT_FLOW_AXIS_CONTENT_VOTE sets canPropose/canVote false, blocks VOTE/PROPOSE/STRUCTURAL PUBLISH,
 //    while progressive availability keeps DRAFT_SAVE + EDITORIAL PUBLISH operational.
 await h.db.doc('canonicalEditorial/EIXOS_DRAFT').update({'proposal.deadline':Date.now()-1000});
 a.equal((await h.act('DISCARD_DRAFT')).result.state,'COMPLETED');
 const item0={...(await h.read()).items[0]};delete item0.reference;delete item0.documentedUpdatedAt;
 const edSave=await h.act('DRAFT_SAVE',{items:[{...item0,administrativeNotes:'Nota interna editorial progressiva'}]});
 a.equal(edSave.result.state,'COMPLETED');
 a.equal((await h.read()).draft.changeType,'EDITORIAL');
 const edHash=(await h.read()).draft.contentHash;
 await h.db.doc('commandExecutorRoutes/ACT_FLOW_AXIS_CONTENT_VOTE').update({state:'DISABLED'});
 const gated=await h.read();
 a.equal(gated.rights.canVote,false);
 a.equal(gated.rights.canPropose,false);
 a.equal(gated.rights.canPublish,true);
 a.equal((await h.act('PROPOSE',{contentHash:edHash,basis:'Bloqueio sem rota de votação',days:7,materiality:'STRUCTURAL'})).result.state,'FAILED');
 a.equal((await h.act('PUBLISH',{contentHash:edHash,basis:'Publicação estrutural sem rota de votação',minutesRef:'ATA_1',materiality:'STRUCTURAL'})).result.state,'FAILED');
 await a.rejects(h.act('VOTE',{contentHash:edHash,choice:'YES'}),/ACCESS_REVOKED/);
 a.equal((await h.act('PUBLISH',{contentHash:edHash,basis:'Publicação editorial progressiva',minutesRef:'',materiality:'EDITORIAL'})).result.state,'COMPLETED');
 a.equal((await h.read()).revision,2);
});
