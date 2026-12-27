'use strict';
// Emulator-only transactional executor for Art. 43 (2026->2027 board transition).
// NEVER imported by src/index.cjs, src/worker.cjs, src/act-readers.cjs or verify-release.cjs.
// Hard-guarded by fence().emulator === true: throws DESTINATION_INVALID outside emulator.
const { Store, encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { fence, fail } = require('../src/environment.cjs');

function assertEmulatorOnly() {
  const f = fence();
  if (!f.emulator || !process.env.FIRESTORE_EMULATOR_HOST) {
    fail('DESTINATION_INVALID');
  }
}

class EmulatorTransitionStore extends Store {
  guard() {
    assertEmulatorOnly();
    return { emulatorOnly: true };
  }
  io(raw) {
    const x = JSON.parse(raw);
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR_ONLY_TRANSITION', settings: { commands: [], policyIds: [], jobs: [] } });
    }
    return super.io(raw);
  }
  validateWrites(s) {
    if (s.writes.length > 450) fail('SCOPE_TOO_LARGE');
  }
}

function makeDomain(store) {
  return createDomain((raw) => store.io(raw));
}

function encodePlanWrites(domain, planResult) {
  const out = [];
  for (const w of planResult.writes) {
    out.push({ path: w.path, expectedRevision: w.expectedRevision, data: w.data });
  }
  return out;
}

async function runWithClock(db, identity, fnExpr, payload, hooks = {}) {
  assertEmulatorOnly();
  const store = new EmulatorTransitionStore(db, identity);
  const domain = makeDomain(store);
  store.beforeCommit = hooks.beforeCommit || null;
  const result = await store.transaction(() => {
    const raw = domain.run(
      `(x)=>{
        const T=f4BoardTransition2026_();
        const get=p=>nodeTx.get(p).data();
        const out=${fnExpr};
        if(out && Array.isArray(out.writes)){
          for(const w of out.writes){
            const cur=nodeTx.get(w.path).data();
            if(w.expectedRevision===null || w.expectedRevision===undefined){
              // projection overwrite allowed (already guarded by aggregate head revision CAS)
            }else if(w.expectedRevision===0){
              if(cur)f4Core_().fail('REVISION_CONFLICT');
            }else{
              if(!cur || cur.revision!==w.expectedRevision)f4Core_().fail('REVISION_CONFLICT');
            }
          }
          for(const w of out.writes){
            nodeTx.set(w.path,w.data);
          }
        }
        return out;
      }`,
      payload
    );
    return JSON.parse(raw);
  });
  await hooks.afterCommit?.(result);
  return result;
}

async function applyTransition({ db, identity, manifest, now, hooks = {} }) {
  assertEmulatorOnly();
  return runWithClock(
    db,
    identity,
    'T.buildTransitionApplyPlan(get,x.manifest,x.now,nodeConfig)',
    { manifest, now },
    hooks
  );
}

async function revertTransition({ db, identity, operationId, now, hooks = {} }) {
  assertEmulatorOnly();
  return runWithClock(
    db,
    identity,
    'T.buildTransitionRevertPlan(get,x.operationId,x.now,nodeConfig)',
    { operationId, now },
    hooks
  );
}

async function validateTransition({ db, identity, manifest, now }) {
  assertEmulatorOnly();
  const store = new EmulatorTransitionStore(db, identity);
  const domain = makeDomain(store);
  const raw = await store.read(() => domain.run(
    '(x)=>{const T=f4BoardTransition2026_();const get=p=>nodeTx.get(p).data();return T.validateTransitionExecution(get,x.manifest,x.now,nodeConfig);}',
    { manifest, now }
  ));
  return JSON.parse(raw);
}

module.exports = {
  assertEmulatorOnly,
  applyTransition,
  revertTransition,
  validateTransition,
  encode,
  decode
};
