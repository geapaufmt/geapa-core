#!/usr/bin/env node
'use strict';
const { planInstitutionalIncorporation } = require('../src/institutional-incorporation.cjs');

function parseArgs(argv) {
  const out = { preview: true, apply: false, publishPublic: false, project: '' };
  for (const arg of argv.slice(2)) {
    if (arg === '--apply') {
      out.apply = true;
      out.preview = false;
    } else if (arg === '--preview') {
      out.preview = true;
      out.apply = false;
    } else if (arg === '--publish-public') {
      out.publishPublic = true;
    } else if (arg.startsWith('--project=')) {
      out.project = arg.slice('--project='.length).trim();
    }
  }
  return out;
}

async function main() {
  const args = parseArgs(process.argv);
  if (args.apply && args.project !== 'geapa-convergencia-dev' && !process.env.FIRESTORE_EMULATOR_HOST) {
    throw new Error('Aplicação bloqueada: exige --project=geapa-convergencia-dev ou FIRESTORE_EMULATOR_HOST ativo.');
  }
  const { initializeApp, getApps } = require('firebase-admin/app');
  const { getFirestore } = require('firebase-admin/firestore');
  const projectId = args.project || 'geapa-convergencia-dev';
  if (!getApps().length) initializeApp({ projectId });
  const db = getFirestore();

  const targetPaths = [
    'institutionalIdentity/current',
    'institutionalIdentityHistory/current',
    'institutionalCourseIndex/current',
    'publicInstitutional/current',
    'institutionalDirectory/identity',
    'memberOperationalConfig/registration',
    'memberOperationalConfig/mailBrand',
    'memberCourseCatalog/AGRONOMIA_UFMT_SINOP'
  ];
  const docs = {};
  const snaps = await db.getAll(...targetPaths.map(p => db.doc(p)));
  targetPaths.forEach((p, i) => {
    if (snaps[i].exists) docs[p] = snaps[i].data();
  });

  const courseSnap = await db.collection('memberCourseCatalog').limit(100).get();
  for (const d of courseSnap.docs) docs['memberCourseCatalog/' + d.id] = d.data();

  const plan = planInstitutionalIncorporation({ docs, now: Date.now(), publishPublic: args.publishPublic });
  if (!args.apply || plan.noop) {
    console.log(
      JSON.stringify(
        { mode: args.apply ? 'apply' : 'preview', projectId, noop: plan.noop, summary: plan.summary, paths: plan.writes.map(w => w.path) },
        null,
        2
      )
    );
    return;
  }

  await db.runTransaction(async tx => {
    const snaps = await Promise.all(plan.writes.map(w => tx.get(db.doc(w.path))));
    for (let i = 0; i < plan.writes.length; i++) {
      const w = plan.writes[i];
      const current = snaps[i];
      const expected = (current.exists ? current.data().revision || 0 : 0) + 1;
      if (w.data.revision && w.data.revision !== expected && current.exists) {
        throw new Error('CONFLICT_' + w.path);
      }
    }
    for (const w of plan.writes) {
      tx.set(db.doc(w.path), w.data);
    }
  });
  console.log(
    JSON.stringify(
      { mode: 'apply', projectId, applied: true, summary: plan.summary, paths: plan.writes.map(w => w.path) },
      null,
      2
    )
  );
}

if (require.main === module) {
  main().catch(err => {
    console.error(err?.message || err);
    process.exit(1);
  });
}

module.exports = { parseArgs };
