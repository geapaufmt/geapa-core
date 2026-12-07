'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { Firestore } = require('@google-cloud/firestore');
const { randomUUID } = require('node:crypto');

test('editorial public queries and client isolation under Firestore rules', {
  skip: process.env.GEAPA_EDITORIAL_RULES_TEST !== '1'
}, async () => {
  const project = 'demo-geapa-functions-local';
  assert.equal(process.env.FIRESTORE_EMULATOR_HOST, '127.0.0.1:8187');
  assert.equal(process.env.FIREBASE_AUTH_EMULATOR_HOST, '127.0.0.1:9197');
  const db = new Firestore({projectId: project});
  const id = 'rule_' + randomUUID().replaceAll('-', '');
  const root = 'http://127.0.0.1:8187/v1/projects/' + project + '/databases/(default)/documents';
  const timeline = {schemaVersion:'geapa-public-v2.1', published:true, sanitized:true};
  const norm = {schemaVersion:'geapa-public-document-v1', published:true, sanitized:true, status:'VIGENTE'};
  const axisId = 'EIXOS_CICLO_B7_EIXO_SOLO_2';
  const historicalAxisId = 'EIXOS_20260101_EIXO_08';
  const unpublishedAxisId = 'EIXOS_B7_EIXO_RESTRITO';
  const records = {
    ['publicPages/'+axisId]: {...timeline,id:axisId,title:'Synthetic axis',sections:[{type:'TEXT'}]},
    ['publicPages/'+historicalAxisId]: {...timeline,id:historicalAxisId,title:'Synthetic historical axis',sections:[{type:'TEXT'}]},
    ['publicPages/'+unpublishedAxisId]: {...timeline,id:unpublishedAxisId,title:'Private',sections:[{type:'TEXT'}],published:false},
    ['publicPages/EIXOS_TEST_EIXO_UNSANITIZED']: {...timeline,id:'EIXOS_TEST_EIXO_UNSANITIZED',title:'Invalid',sections:[{type:'TEXT'}],sanitized:false},
    ['publicPages/EIXOS_TEST_EIXO_SCHEMA']: {...timeline,id:'EIXOS_TEST_EIXO_SCHEMA',title:'Invalid',sections:[{type:'TEXT'}],schemaVersion:'invalid'},
    ['publicPages/EIXOS_TEST_EIXO_MISMATCH']: {...timeline,id:'home',title:'Invalid',sections:[{type:'TEXT'}]},
    ['publicTimeline/' + id]: {...timeline,id,title:'Synthetic timeline'},
    ['publicTimeline/' + id + '_private']: {...timeline,id:id+'_private',title:'Private',published:false},
    ['publicDocuments/' + id]: {...norm,id,title:'Synthetic norm'},
    ['publicDocuments/' + id + '_future']: {...norm,id:id+'_future',title:'Future norm',status:'VIGENCIA_FUTURA'},
    ['publicDocuments/' + id + '_old']: {...norm,id:id+'_old',title:'Revoked norm',status:'REVOGADA'},
    ['publicDocuments/' + id + '_superseded']: {...norm,id:id+'_superseded',title:'Superseded norm',status:'SUBSTITUIDA'},
    ['coreDevValidation/CF_DEV_EDIT_PILOT_V1/publicTimeline/' + id]: timeline
  };
  const signup = await fetch('http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts:signUp?key=demo', {
    method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({returnSecureToken:true})
  });
  assert.equal(signup.status,200);
  const {idToken} = await signup.json();
  assert.ok(idToken);
  try {
    const batch = db.batch();
    for (const [path,data] of Object.entries(records)) batch.set(db.doc(path), data);
    await batch.commit();
    for (const token of [null,idToken]) {
      const headers = {'Content-Type':'application/json'};
      if (token) headers.Authorization = 'Bearer ' + token;
      for (const [path,status] of [
        ['publicPages/'+axisId,200], ['publicPages/'+historicalAxisId,200],
        ['publicPages/'+unpublishedAxisId,403], ['publicPages/EIXOS_DRAFT',403],
        ['publicPages/EIXOS_TEST_EIXO_UNSANITIZED',403], ['publicPages/EIXOS_TEST_EIXO_SCHEMA',403],
        ['publicPages/EIXOS_TEST_EIXO_MISMATCH',403], ['publicPages/EIXOS_MISSING_EIXO_SYN',404],
        ['canonicalEditorial/EIXOS_CURRENT',403], ['canonicalEditorial/EIXOS_DRAFT',403],
        ['publicTimeline/'+id,200], ['publicDocuments/'+id,200], ['publicDocuments/'+id+'_future',200], ['publicTimeline/'+id+'_private',403],
        ['publicDocuments/'+id+'_old',403], ['publicDocuments/'+id+'_superseded',403], ['coreDevValidation/CF_DEV_EDIT_PILOT_V1/publicTimeline/'+id,403],
        ['publicPages/unknown',403], ...['canonicalEditorial','canonicalEditorialHistory','canonicalEditorialMedia','canonicalEditorialMediaIndex','canonicalEditorialMediaOutbox','editorialReceipts',
          'editorialAudit','editorialRate','commandExecutorOwners','editorialControl'].map(c=>[c+'/'+id,403])
      ]) assert.equal((await fetch(root+'/'+path,{headers})).status,status,path);
      for (const path of ['publicPages/home','publicPages/'+axisId,'publicTimeline/'+id,'publicDocuments/'+id,'canonicalEditorial/home','editorialControl/current']) {
        const response = await fetch(root+'/'+path,{method:'PATCH',headers,body:JSON.stringify({fields:{}})});
        assert.equal(response.status,403,path);
        assert.equal((await fetch(root+'/'+path,{method:'DELETE',headers})).status,403,'delete '+path);
      }
      async function query(collection, fields, limit) {
        const filters = Object.entries(fields).map(([fieldPath,value])=>({fieldFilter:{
          field:{fieldPath}, op:'EQUAL', value:typeof value==='boolean'?{booleanValue:value}:{stringValue:value}
        }}));
        const structuredQuery = {from:[{collectionId:collection}],limit};
        if (filters.length) structuredQuery.where = {compositeFilter:{op:'AND',filters}};
        return fetch(root+':runQuery',{method:'POST',headers,body:JSON.stringify({structuredQuery})});
      }
      for (const [collection,fields] of [['publicTimeline',timeline],['publicDocuments',norm],['publicDocuments',{...norm,status:'VIGENCIA_FUTURA'}]]) {
        const response = await query(collection,fields,101);
        assert.equal(response.status,200);
        const rows = await response.json();
        const expectedId = fields.status === 'VIGENCIA_FUTURA' ? id + '_future' : id;
        assert.ok(rows.some(row=>row.document?.name.endsWith('/'+expectedId)));
        assert.ok(!rows.some(row=>row.document?.name.endsWith('/'+id+'_old')));
        assert.ok(!rows.some(row=>row.document?.name.endsWith('/'+id+'_superseded')));
        assert.equal((await query(collection,{},101)).status,403);
        assert.equal((await query(collection,fields,102)).status,403);
      }
      const {status,...withoutStatus} = norm;
      assert.equal((await query('publicDocuments',withoutStatus,101)).status,403);
    }
  } finally {
    try {
      const cleanup = db.batch();
      for (const p of Object.keys(records)) cleanup.delete(db.doc(p));
      await cleanup.commit();
    } catch {}
    try { await db.terminate(); } catch {}
    try {
      await fetch('http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts:delete?key=demo', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ idToken })
      });
    } catch {}
  }
});

test('editorial Storage rules enforce Firestore publicEditorialMedia gate on public-editorial and isolate private prefixes on Storage Emulator', {
  skip: process.env.GEAPA_EDITORIAL_RULES_TEST !== '1' || !process.env.FIREBASE_STORAGE_EMULATOR_HOST
}, async () => {
  const storageOrigin = 'http://' + process.env.FIREBASE_STORAGE_EMULATOR_HOST;
  const bucket = 'demo-geapa-functions-local.appspot.com';
  const db = new Firestore({ projectId: 'demo-geapa-functions-local' });
  const mediaId = 'edm_' + 'a'.repeat(28);
  const reusedMediaId = 'edm_' + 'c'.repeat(28);
  const pubObj = 'public-editorial/dev/' + mediaId;
  const reusedObj = 'public-editorial/dev/' + reusedMediaId;
  const privObj = 'act-dev/editorial/media/' + mediaId;

  const gateData = (id, env, objPath, overrides = {}) => ({
    schemaVersion: 'public-editorial-media-v1',
    id,
    environment: env,
    bucket,
    objectPath: objPath,
    mime: 'image/webp',
    size: 24,
    width: 16,
    height: 16,
    sha256: 'd'.repeat(64),
    published: true,
    sanitized: true,
    revision: 1,
    ...overrides
  });

  try {
    // Admin/owner seed via Storage Emulator owner token
    for (const obj of [pubObj, reusedObj, privObj]) {
      const up = await fetch(`${storageOrigin}/v0/b/${bucket}/o?name=${encodeURIComponent(obj)}`, {
        method: 'POST',
        headers: { Authorization: 'Bearer owner', 'Content-Type': 'image/webp' },
        body: Buffer.from('RIFF\x10\x00\x00\x00WEBPVP8L\x04\x00\x00\x00/\x00\x00\x00\x00', 'binary')
      });
      assert.equal(up.status, 200, 'seed ' + obj);
    }
    // 1. Unpublished / unreferenced object MUST be denied even when bytes exist in public-editorial/dev/
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(pubObj)}?alt=media`)).status, 403);

    // 2. Authorized published gate in publicEditorialMedia/{id} -> HTTP 200
    await db.doc('publicEditorialMedia/' + mediaId).set(gateData(mediaId, 'dev', pubObj));
    await db.doc('publicEditorialMedia/' + reusedMediaId).set(gateData(reusedMediaId, 'dev', reusedObj));
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(pubObj)}?alt=media`)).status, 200);
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(reusedObj)}?alt=media`)).status, 200);

    // 3. Mismatched environment or published:false gate -> HTTP 403
    await db.doc('publicEditorialMedia/' + mediaId).set(gateData(mediaId, 'prod', pubObj));
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(pubObj)}?alt=media`)).status, 403);
    await db.doc('publicEditorialMedia/' + mediaId).set(gateData(mediaId, 'dev', pubObj, { published: false }));
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(pubObj)}?alt=media`)).status, 403);

    // 4. Delete gate doc (simulating unpublish without physical GCS deletion) -> HTTP 403 immediately, while reused image remains HTTP 200
    await db.doc('publicEditorialMedia/' + mediaId).delete();
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(pubObj)}?alt=media`)).status, 403);
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(reusedObj)}?alt=media`)).status, 200);

    // 4b. Republication restores gate doc over preserved GCS bytes -> HTTP 200 immediately
    await db.doc('publicEditorialMedia/' + mediaId).set(gateData(mediaId, 'dev', pubObj, { revision: 2 }));
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(pubObj)}?alt=media`)).status, 200);

    // 5. Anonymous read MUST be denied on private objects and prefix listing
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(privObj)}?alt=media`)).status, 403);
    assert.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o?prefix=public-editorial/`)).status, 403);

    // 6. Authenticated client write MUST be denied everywhere
    const signup = await fetch('http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts:signUp?key=demo', {
      method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ returnSecureToken: true })
    });
    const { idToken } = await signup.json();
    try {
      const clientWrite = await fetch(`${storageOrigin}/v0/b/${bucket}/o?name=${encodeURIComponent('public-editorial/dev/edm_' + 'b'.repeat(28))}`, {
        method: 'POST',
        headers: { Authorization: `Bearer ${idToken}`, 'Content-Type': 'image/webp' },
        body: Buffer.from('x')
      });
      assert.equal(clientWrite.status, 403);
    } finally {
      await fetch('http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts:delete?key=demo', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ idToken })
      });
    }
  } finally {
    try { await db.doc('publicEditorialMedia/' + mediaId).delete(); } catch {}
    try { await db.doc('publicEditorialMedia/' + reusedMediaId).delete(); } catch {}
    for (const obj of [pubObj, reusedObj, privObj]) {
      try {
        await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(obj)}`, {
          method: 'DELETE',
          headers: { Authorization: 'Bearer owner' }
        });
      } catch {}
    }
    try { await db.terminate(); } catch {}
  }
});
