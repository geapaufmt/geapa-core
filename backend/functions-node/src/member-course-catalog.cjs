'use strict';
const crypto = require('node:crypto');
const { Store, decode } = require('./firestore.cjs');
const { createDomain } = require('./domain.cjs');
const { authenticate, appCheckGate } = require('./auth.cjs');
const { windowLive } = require('./execution-window.cjs');
const { isActiveSelfMember } = require('./self-member-actor.cjs');
const { fence, fail, PROJECT, EXECUTOR, PRODUCTION } = require('./environment.cjs');

const CONTROL = 'memberExecutorControl/current';

class MemberCourseCatalogStore extends Store {
  guard() {
    const c = this.hostRead(CONTROL);
    const selfMemberActive = Boolean(
      c?.selfMembersEnabled === true &&
      this.identity?.uid &&
      !c.actorUids?.includes(this.identity.uid) &&
      isActiveSelfMember(p => this.hostRead(p), this.identity.uid, Date.now())
    );
    if (
      c?.projectId !== PROJECT ||
      c.schemaVersion !== 'member-executor-control-v1' ||
      !c.enabled ||
      !windowLive(c, Date.now()) ||
      !this.identity?.uid ||
      (!c.actorUids?.includes(this.identity.uid) && !selfMemberActive) ||
      c.appCheck?.mode !== 'REQUIRED' ||
      c.browserEnabled !== true
    ) {
      fail('PILOT_DISABLED');
    }
    if (this.pinned && JSON.stringify(c) !== this.pinned) fail('ACCESS_REVOKED');
    this.pinned = JSON.stringify(c);
    this.control = c;
    return c;
  }

  io(raw) {
    const x = JSON.parse(raw);
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', shared: true, executor: EXECUTOR, settings: { commands: [], policyIds: [], jobs: [] } });
    }
    return super.io(raw);
  }

  validateWrites(s) {
    if (!s.writes.length) return;
    if (this.action !== 'memberCourseCatalogExecute' || !/^[a-f0-9]{32}$/.test(this.operationId || '')) {
      fail('PILOT_WRITE_DENIED');
    }
    const ratePath = 'memberCourseCatalogRate/' + crypto.createHash('sha256').update(JSON.stringify(this.identity.uid)).digest('hex').slice(0, 32);
    let hasOwner = false, hasReceipt = false, hasAudit = false;
    for (const w of s.writes) {
      if (w.mode !== 'set') fail('PILOT_WRITE_DENIED');
      const isCoursePath = /^memberCourseCatalog\/[A-Za-z0-9_-]{1,64}$/.test(w.path);
      const allowed = isCoursePath ||
        w.path === 'institutionalCourseIndex/current' ||
        w.path === 'memberOperationalConfig/registration' ||
        w.path === 'portalReaderResourceFences/members_operations' ||
        w.path === ratePath ||
        w.path === 'commandExecutorOwners/' + this.operationId ||
        w.path === 'memberCourseCatalogReceipts/' + this.operationId ||
        w.path === 'memberAudit/' + this.operationId;
      if (!allowed) fail('PILOT_WRITE_DENIED');
      const d = decode(w.data);
      if (isCoursePath) {
        const prev = this.hostRead(w.path);
        if (prev && d.revision !== prev.revision + 1) fail('REVISION_CONFLICT');
        if (!prev && d.revision !== 1) fail('REVISION_CONFLICT');
      }
      if (w.path === 'commandExecutorOwners/' + this.operationId) {
        hasOwner = true;
        if (this.hostRead(w.path) || d.ownerUid !== this.identity.uid || d.executor !== EXECUTOR) fail('OPERATION_CONFLICT');
      }
      if (w.path === 'memberCourseCatalogReceipts/' + this.operationId) {
        hasReceipt = true;
        if (this.hostRead(w.path) || d.ownerUid !== this.identity.uid) fail('OPERATION_CONFLICT');
      }
      if (w.path === 'memberAudit/' + this.operationId) {
        hasAudit = true;
        if (this.hostRead(w.path) || d.actorUid !== this.identity.uid) fail('OPERATION_CONFLICT');
      }
    }
    if (!hasOwner || !hasReceipt || !hasAudit) fail('PILOT_WRITE_DENIED');
  }
}

async function manageMemberCourseCatalog({ db, auth, appCheck, token, appCheckToken, origin, body, hooks = {}, gateRecheck = null }) {
  const started = performance.now();
  if (!fence().emulator && Object.keys(hooks).length) fail('DESTINATION_INVALID');
  if (
    !body ||
    Object.keys(body).sort().join() !== 'action,request' ||
    !['memberCourseCatalogPreview', 'memberCourseCatalogExecute', 'memberCourseCatalogStatus'].includes(body.action)
  ) {
    fail('COMMAND_TYPE_INVALID');
  }
  const identity = await authenticate(auth, token);
  const store = new MemberCourseCatalogStore(db, identity);
  store.specializedReaders = true;
  store.queryConcurrency = 4;
  const domain = createDomain(x => store.io(x));
  store.action = body.action;
  store.operationId = body.request?.operationId;
  const run = (fn, x) => JSON.parse(domain.run(fn, x));
  run('(x)=>{nodeIdentity(x);return null}', identity);
  await store.read(() => store.guard());
  await appCheckGate(appCheck, appCheckToken, store.control, origin);
  store.beforeWrites = gateRecheck ? (tx => gateRecheck(tx)) : null;
  store.beforeCommit = async () => {
    await hooks.beforeCommit?.();
    await authenticate(auth, token);
    await appCheckGate(appCheck, appCheckToken, store.control, origin);
    if (gateRecheck) await gateRecheck();
  };
  const result = await store.transaction(() => run(
    `(x)=>{
      const M=f4MemberCourseCatalogCommands_(),o={config:nodeConfig,identity:nodeActor,clock:Date.now};
      const qFn=q=>{try{return f4Firestore_().connect(nodeConfig).query(q);}catch(e){if(!/QUERY_NOT_IN_PILOT/.test(String(e?.code||e?.message))&&/UNEXPECTED|MEMORY|NOT_SUPPORTED/i.test(String(e?.message||e?.code)))return [];throw e;}};
      if(x.action==="memberCourseCatalogPreview"){
        f4Core_().exact(x.request,["operationId","input"]);
        f4Core_().need(f4Core_().op(x.request.operationId),"COMMAND_PAYLOAD_INVALID");
        const preview=M.preview(nodeTx,qFn,o,x.request.input,x.request.operationId),
          r={operationId:x.request.operationId,input:x.request.input,documentHash:preview.documentHash,validUntil:preview.validUntil};
        return {preview,request:{...r,digest:M.digest(nodeConfig,nodeActor.uid,r)}};
      }
      if(x.action==="memberCourseCatalogExecute")return M.execute(nodeTx,qFn,o,x.request);
      return M.status(nodeTx,o,x.request);
    }`,
    body
  ));
  await hooks.afterCommit?.();
  await authenticate(auth, token);
  return { result, metrics: { ...store.metrics, totalMs: performance.now() - started } };
}

module.exports = { MemberCourseCatalogStore, manageMemberCourseCatalog };
