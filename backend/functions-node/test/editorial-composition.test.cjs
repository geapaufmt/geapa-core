'use strict';
const {test} = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {Firestore, Timestamp} = require('@google-cloud/firestore');
const {transformEditorialRules} = require('../scripts/compose-editorial-rules.cjs');

test('full rules composition preserves owner, member directory, projections and private isolation', {
  skip: process.env.GEAPA_EDITORIAL_COMPOSITION_TEST !== '1'
}, async () => {
  assert.equal(process.env.GCLOUD_PROJECT, 'demo-geapa-functions-local');
  assert.equal(process.env.FIRESTORE_EMULATOR_HOST, '127.0.0.1:8187');
  assert.equal(process.env.FIREBASE_AUTH_EMULATOR_HOST, '127.0.0.1:9197');
  const project = 'demo-geapa-functions-local';
  const db = new Firestore({projectId: project});
  const root = `http://127.0.0.1:8187/v1/projects/${project}/databases/(default)/documents/`;
  const authRoot = 'http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts:';
  const rulesUrl = `http://127.0.0.1:8187/emulator/v1/projects/${project}:securityRules`;
  const baseRules = fs.readFileSync(path.join(__dirname, 'fixtures/synthetic-full-base.rules'), 'utf8');
  const composedRules = process.env.GEAPA_AXIS_RULES_FILE && fs.existsSync(process.env.GEAPA_AXIS_RULES_FILE)
    ? fs.readFileSync(process.env.GEAPA_AXIS_RULES_FILE, 'utf8')
    : transformEditorialRules(baseRules, {release: 'synthetic-full-base', ruleset: 'synthetic'}).rules;
  const putRules = async content => {
    const resp = await fetch(rulesUrl, {
      method: 'PUT',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({rules: {files: [{name: 'firestore.rules', content}]}})
    });
    assert.equal(resp.status, 200);
    const report = await resp.json();
    assert.equal(Boolean(report.issues?.some(i => i.severity === 'ERROR')), false, JSON.stringify(report));
  };
  const users = [];
  const records = {};
  try {
    await putRules(composedRules);
    for (let i=0;i<2;i++) {
      const response = await fetch(authRoot+'signUp?key=demo', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({returnSecureToken:true})});
      assert.equal(response.status,200); users.push(await response.json());
    }
    const prefix = 'coreDevValidation/ACT_FUNCTIONAL_20261008/';
    const now = Date.now(), uid = users[0].localId;
    const status = {schemaVersion:'portal-access-status-v1',status:'ACTIVE',updatedAt:Timestamp.fromMillis(now-1000),validUntil:Timestamp.fromMillis(now+3600000)};
    const publicShape = {schemaVersion:'geapa-public-v2.1',published:true,sanitized:true};
    Object.assign(records, {
      ['portalAccessStatus/'+uid]:status,
      [prefix+'portalAccessStatus/'+uid]:status,
      [prefix+'publicMemberDirectoryIndex/current']:{schemaVersion:'public-member-directory-index-v1',keys:[]},
      [prefix+'publicPresentations/synthetic']:{schemaVersion:1,published:true,sanitized:true},
      [prefix+'publicPages/home']:{...publicShape,id:'home',title:'Synthetic preserved namespace',sections:[{type:'TEXT'}]}
    });
    const privateCollections = ['canonicalEditorial','canonicalEditorialHistory','editorialControl','editorialReceipts','editorialAudit','editorialRate','commandExecutorOwners','memberAuthBindings','memberFunctions','memberCurrentStates','memberAuthzPolicies','institutionalDocuments','memberAdmissionApprovals','portalReaderControl'];
    for(const collection of privateCollections) records[collection+'/synthetic']={ownerUid:uid,published:true,sanitized:true};
    const batch=db.batch(); for(const [p,v] of Object.entries(records)) batch.set(db.doc(p),v); await batch.commit();
    for(const user of [null,...users]) {
      const headers={'Content-Type':'application/json',...(user?{Authorization:'Bearer '+user.idToken}:{})};
      for(const p of ['portalAccessStatus/'+uid,prefix+'portalAccessStatus/'+uid]) {
        assert.equal((await fetch(root+p,{headers})).status,user?.localId===uid?200:403,p);
      }
      for(const p of [prefix+'publicMemberDirectoryIndex/current',prefix+'publicPresentations/synthetic',prefix+'publicPages/home']) {
        assert.equal((await fetch(root+p,{headers})).status,200,p);
      }
      for(const collection of privateCollections) {
        assert.equal((await fetch(root+collection+'/synthetic',{headers})).status,403,collection);
      }
      for(const p of Object.keys(records)) {
        for(const method of ['PATCH','DELETE']) {
          assert.equal((await fetch(root+p,{method,headers,...(method==='PATCH'?{body:'{"fields":{}}'}:{})})).status,403,method+' '+p);
        }
      }
      for(const collection of [...privateCollections,'publicPages','portalAccessStatus']) {
        const query={structuredQuery:{from:[{collectionId:collection}],limit:1}};
        assert.equal((await fetch(root.slice(0,-1)+':runQuery',{method:'POST',headers,body:JSON.stringify(query)})).status,403,'list '+collection);
      }
    }
  } finally {
    try {
      const keys = Object.keys(records);
      if (keys.length) {
        const batch = db.batch();
        for (const p of keys) batch.delete(db.doc(p));
        await batch.commit();
      }
    } catch {}
    try { await db.terminate(); } catch {}
    for (const u of users) {
      try {
        await fetch(authRoot + 'delete?key=demo', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ idToken: u.idToken }) });
      } catch {}
    }
    try { await putRules(fs.readFileSync(path.join(__dirname, 'firestore.rules'), 'utf8')); } catch {}
  }
});
