'use strict';
const crypto = require('node:crypto');
const { decode, encode } = require('./firestore.cjs');
const { createDomain } = require('./domain.cjs');
const { authenticate, appCheckGate } = require('./auth.cjs');
const { fence, fail, PROJECT, EXECUTOR } = require('./environment.cjs');
const GCS = require('./workspace-storage.cjs');
const { EditorialStore } = require('./editorial-commands.cjs');

const MEDIA_CHUNK = 524288; // 512 KiB (exact multiple of GCS 256 KiB alignment)
const HARD_MAX_BYTES = 3145728;
const HARD_MAX_THUMB = 262144;
const HARD_MAX_DIM = 2560;
const HARD_MAX_PIXELS = 6000000;
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

function hasActiveScriptBytes(buf) {
  const probe = buf.subarray(0, Math.min(buf.length, 8192)).toString('latin1').toLowerCase();
  if (/^\s*<(?:!doctype|html|svg|script|\?xml|\?php)/.test(probe)) return true;
  const full = buf.length <= 65536 ? buf.toString('latin1').toLowerCase() : probe;
  return full.includes('<script') || full.includes('javascript:') || full.includes('<?php');
}

function parsePng(buf) {
  if (buf.length < 24 || !buf.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))) return null;
  if (buf.subarray(12, 16).toString('ascii') !== 'IHDR') return null;
  const width = buf.readUInt32BE(16), height = buf.readUInt32BE(20);
  let pos = 8;
  while (pos + 12 <= buf.length) {
    const len = buf.readUInt32BE(pos);
    const type = buf.subarray(pos + 4, pos + 8).toString('ascii');
    if (pos + 12 + len > buf.length) return null;
    if (['tEXt', 'iTXt', 'zTXt', 'eXIf'].includes(type)) {
      const seg = buf.subarray(pos + 8, pos + 8 + len).toString('latin1').toLowerCase();
      if (seg.includes('<script') || seg.includes('gpslatitude') || seg.includes('gpslongitude')) return null;
    }
    pos += 12 + len;
    if (type === 'IEND') break;
  }
  return { width, height };
}

function parseJpeg(buf) {
  if (buf.length < 12 || buf[0] !== 0xff || buf[1] !== 0xd8 || buf[2] !== 0xff) return null;
  let pos = 2;
  while (pos + 4 <= buf.length) {
    while (pos < buf.length && buf[pos] === 0xff) pos++;
    if (pos >= buf.length) break;
    const marker = buf[pos++];
    if (marker === 0xd8 || marker === 0x01) continue;
    if (marker === 0xd9 || marker === 0xda) break;
    if (pos + 2 > buf.length) return null;
    const segLen = buf.readUInt16BE(pos);
    if (segLen < 2 || pos + segLen > buf.length) return null;
    const segData = buf.subarray(pos + 2, pos + segLen);
    if (marker >= 0xe0 && marker <= 0xef) {
      const txt = segData.toString('latin1').toLowerCase();
      if (txt.includes('<script') || txt.includes('gpslatitude') || txt.includes('gpslongitude')) return null;
      if (marker === 0xe1 && segData.subarray(0, 6).equals(Buffer.from('Exif\0\0', 'ascii'))) {
        // Reject APP1 Exif blocks carrying GPS IFD pointer tag (0x8825 BE or 0x2588 LE)
        if (segData.includes(Buffer.from([0x88, 0x25])) || segData.includes(Buffer.from([0x25, 0x88]))) return null;
      }
    }
    if ((marker >= 0xc0 && marker <= 0xcf) && ![0xc4, 0xc8, 0xcc].includes(marker)) {
      if (segLen < 7) return null;
      const height = buf.readUInt16BE(pos + 3), width = buf.readUInt16BE(pos + 5);
      return { width, height };
    }
    pos += segLen;
  }
  return null;
}

function parseWebp(buf) {
  if (buf.length < 24 || buf.subarray(0, 4).toString('ascii') !== 'RIFF' || buf.subarray(8, 12).toString('ascii') !== 'WEBP') return null;
  let pos = 12, dims = null;
  while (pos + 8 <= buf.length) {
    const fourcc = buf.subarray(pos, pos + 4).toString('ascii');
    const size = buf.readUInt32LE(pos + 4);
    const dataStart = pos + 8;
    if (dataStart + size > buf.length) return null;
    const chunk = buf.subarray(dataStart, dataStart + size);
    if (!dims) {
      if (fourcc === 'VP8 ' && size >= 10 && chunk[3] === 0x9d && chunk[4] === 0x01 && chunk[5] === 0x2a) {
        dims = { width: chunk.readUInt16LE(6) & 0x3fff, height: chunk.readUInt16LE(8) & 0x3fff };
      } else if (fourcc === 'VP8L' && size >= 5 && chunk[0] === 0x2f) {
        const b0 = chunk[1], b1 = chunk[2], b2 = chunk[3], b3 = chunk[4];
        dims = { width: 1 + (((b1 & 0x3f) << 8) | b0), height: 1 + (((b3 & 0x0f) << 10) | (b2 << 2) | ((b1 & 0xc0) >> 6)) };
      } else if (fourcc === 'VP8X' && size >= 10) {
        dims = {
          width: 1 + (chunk[4] | (chunk[5] << 8) | (chunk[6] << 16)),
          height: 1 + (chunk[7] | (chunk[8] << 8) | (chunk[9] << 16))
        };
      }
    }
    if (fourcc === 'EXIF' || fourcc === 'XMP ') {
      const txt = chunk.toString('latin1').toLowerCase();
      if (txt.includes('<script') || txt.includes('gpslatitude') || txt.includes('gpslongitude')) return null;
      if (fourcc === 'EXIF' && (chunk.includes(Buffer.from([0x88, 0x25])) || chunk.includes(Buffer.from([0x25, 0x88])))) return null;
    }
    pos = dataStart + size + (size % 2);
  }
  return dims;
}

function inspectImageBytes(bytes, mime, expected = {}) {
  if (!Buffer.isBuffer(bytes) || bytes.length < 12 || bytes.length > HARD_MAX_BYTES) fail('DOCUMENT_FILE_INVALID');
  if (hasActiveScriptBytes(bytes)) fail('DOCUMENT_FILE_INVALID');
  const dims = mime === 'image/png' ? parsePng(bytes) : mime === 'image/jpeg' ? parseJpeg(bytes) : mime === 'image/webp' ? parseWebp(bytes) : null;
  if (!dims || !Number.isInteger(dims.width) || !Number.isInteger(dims.height)) fail('DOCUMENT_FILE_INVALID');
  const maxDim = expected.maxDim || HARD_MAX_DIM;
  if (dims.width < 16 || dims.height < 16 || dims.width > maxDim || dims.height > maxDim || dims.width * dims.height > HARD_MAX_PIXELS) fail('VALIDATION_ERROR');
  if (expected.width !== undefined && dims.width !== expected.width) fail('UNRESOLVED_DEPENDENCY');
  if (expected.height !== undefined && dims.height !== expected.height) fail('UNRESOLVED_DEPENDENCY');
  return { mime, size: bytes.length, sha256: sha(bytes), width: dims.width, height: dims.height };
}

async function downloadAll(provider, plan, generation, size) {
  const parts = [];
  for (let offset = 0; offset < size; offset += MEDIA_CHUNK) {
    const len = Math.min(MEDIA_CHUNK, size - offset);
    parts.push(await provider.downloadRange(plan, generation, offset, len));
  }
  return Buffer.concat(parts);
}

async function uploadBuffer(provider, plan, bytes) {
  let progress;
  const started = await provider.initiate(plan);
  for (let offset = 0; offset < bytes.length; offset += MEDIA_CHUNK) {
    progress = await provider.chunk(plan, started.sessionUri, offset, bytes.subarray(offset, Math.min(offset + MEDIA_CHUNK, bytes.length)));
  }
  return progress;
}

async function promotePublicMedia(provider, items = []) {
  for (const item of items) {
    const pubEffectId = crypto.createHash('sha256').update('pub|' + item.mediaId).digest('hex').slice(0, 32);
    const pubPlan = { editorial: true, effectId: pubEffectId, objectName: item.publicObjectPath, cacheControl: 'PUBLIC', descriptor: { name: item.mediaId, mime: item.mime, size: item.size, sha256: item.sha256 } };
    const existing = await provider.inspect(pubPlan);
    if (existing.outcome === 'CONFIRMED' && existing.sha256 === item.sha256) continue;
    const privEffectId = /^[a-f0-9]{32}$/.test(item.outboxId || '') ? item.outboxId : item.mediaId.slice(4).padEnd(32, '0');
    const privPlan = { editorial: true, effectId: privEffectId, objectName: item.objectName, descriptor: { name: item.mediaId, mime: item.mime, size: item.size, sha256: item.sha256 } };
    const privFound = await provider.inspect(privPlan);
    if (privFound.outcome !== 'CONFIRMED' || privFound.sha256 !== item.sha256) fail('RECONCILIATION_REQUIRED');
    const bytes = await downloadAll(provider, privPlan, privFound.versionId, item.size);
    inspectImageBytes(bytes, item.mime);
    await uploadBuffer(provider, pubPlan, bytes);
    const verified = await provider.inspect(pubPlan);
    if (verified.outcome !== 'CONFIRMED' || verified.sha256 !== item.sha256) fail('RECONCILIATION_REQUIRED');
  }
}

async function cleanupPublicMedia(provider, items = []) {
  for (const item of items) {
    if (item?.publicObjectPath) {
      await provider.deletePublicObject(item.publicObjectPath).catch(() => {});
    }
  }
}

async function handleMedia({ db, auth, appCheck, token, appCheckToken, origin, body, hooks = {}, gateRecheck = null }) {
  const started = performance.now();
  const env = fence();
  if (!env.emulator && Object.keys(hooks).length) fail('DESTINATION_INVALID');
  if (!body || Object.keys(body).sort().join() !== 'action,request' || !['editorialMediaTransfer', 'editorialMediaFinalize', 'editorialMediaAsset'].includes(body.action)) {
    fail('COMMAND_PAYLOAD_INVALID');
  }
  const identity = await authenticate(auth, token);
  const store = new EditorialStore(db, identity);
  const domain = createDomain(x => store.io(x));
  const run = (fn, x) => JSON.parse(domain.run(fn, x));
  run('(x)=>{nodeIdentity(x);return null}', identity);
  await store.read(() => store.guard());
  await appCheckGate(appCheck, appCheckToken, store.control, origin);
  const provider = await (env.emulator && hooks.provider ? hooks.provider : GCS.runtimeProvider());

  if (body.action === 'editorialMediaAsset') {
    const q = body.request;
    if (!q || Object.keys(q).sort().join() !== 'kind,mediaId' || !/^edm_[a-f0-9]{28}$/.test(q.mediaId) || !['thumb', 'master'].includes(q.kind)) {
      fail('COMMAND_PAYLOAD_INVALID');
    }
    const authz = await store.read(() => run('(q)=>f4EditorialCommands_().authorizeMediaAsset(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:nodeActor,clock:Date.now},q)', q));
    const masterEffectId = /^[a-f0-9]{32}$/.test(authz.outboxId || '') ? authz.outboxId : authz.mediaId.slice(4).padEnd(32, '0');
    const assetEffectId = authz.kind === 'thumb' && /^[a-f0-9]{32}$/.test(authz.outboxId || '')
      ? crypto.createHash('sha256').update('thumb|' + authz.outboxId).digest('hex').slice(0, 32)
      : masterEffectId;
    const plan = { editorial: true, effectId: assetEffectId, objectName: authz.objectName, descriptor: { name: authz.name, mime: authz.mime, size: authz.size, sha256: authz.sha256 } };
    const found = await provider.inspect(plan);
    if (found.outcome !== 'CONFIRMED' || found.sha256 !== authz.sha256) fail('RECONCILIATION_REQUIRED');
    const bytes = await downloadAll(provider, plan, found.versionId, authz.size);
    if (sha(bytes) !== authz.sha256) fail('UNRESOLVED_DEPENDENCY');
    await authenticate(auth, token);
    await appCheckGate(appCheck, appCheckToken, store.control, origin);
    return {
      result: { mediaId: authz.mediaId, kind: authz.kind, name: authz.name, mime: authz.mime, size: authz.size, sha256: authz.sha256, contentBase64: bytes.toString('base64') },
      metrics: { ...store.metrics, totalMs: performance.now() - started }
    };
  }

  if (body.action === 'editorialMediaTransfer') {
    const q = body.request;
    const expectedKeys = q?.step === 'chunk' ? 'contentBase64,offset,outboxId,step' : 'outboxId,step';
    if (!q || Object.keys(q).sort().join() !== expectedKeys || !['start', 'progress', 'chunk'].includes(q.step) || !/^[a-f0-9]{32}$/.test(q.outboxId)) {
      fail('COMMAND_PAYLOAD_INVALID');
    }
    const out = await store.read(() => {
      run('()=>f4EditorialCommands_().controlAnyEditorial(p=>nodeTx.get(p).data(),nodeConfig,nodeActor,Date.now(),true)');
      const d = store.hostRead('canonicalEditorialMediaOutbox/' + q.outboxId);
      if (!d || d.ownerUid !== identity.uid || d.projectId !== PROJECT || d.status !== 'RESERVED' || Date.now() > d.expiresAt) fail('AUTHORIZATION_DENIED');
      return d;
    });
    const plan = { editorial: true, effectId: out.id, objectName: out.objectName, descriptor: { name: out.descriptor.name, mime: out.descriptor.mime, size: out.descriptor.size, sha256: out.descriptor.sha256 } };
    let uri = out.sessionUri;
    if (q.step === 'start' && !uri) {
      const initiated = await provider.initiate(plan);
      uri = initiated.sessionUri;
      await store.db.runTransaction(async tx => {
        if (gateRecheck) await gateRecheck(tx);
        const ref = store.db.doc('canonicalEditorialMediaOutbox/' + q.outboxId);
        const snap = await tx.get(ref);
        const cur = snap.exists ? snap.data() : null;
        if (!cur || cur.ownerUid !== identity.uid || cur.status !== 'RESERVED') fail('AUTHORIZATION_DENIED');
        if (!cur.sessionUri) tx.set(ref, { ...cur, sessionUri: uri, revision: (cur.revision || 1) + 1 });
        else uri = cur.sessionUri;
      });
    }
    if (!uri) return { result: { state: 'UNKNOWN', outboxId: q.outboxId }, metrics: { ...store.metrics, totalMs: performance.now() - started } };
    let progress = await provider.progress(plan, uri);
    if (q.step === 'chunk') {
      if (!Number.isSafeInteger(q.offset) || typeof q.contentBase64 !== 'string' || q.contentBase64.length > Math.ceil(MEDIA_CHUNK / 3) * 4) fail('COMMAND_PAYLOAD_INVALID');
      const bytes = Buffer.from(q.contentBase64, 'base64');
      if (bytes.toString('base64') !== q.contentBase64) fail('COMMAND_PAYLOAD_INVALID');
      if (progress.state === 'UPLOADING' && progress.offset === q.offset) {
        await provider.chunk(plan, uri, q.offset, bytes);
        progress = await provider.progress(plan, uri);
      } else if (progress.offset === null || progress.offset < q.offset + bytes.length) {
        fail('REVISION_CONFLICT');
      }
    }
    return { result: { ...progress, outboxId: q.outboxId, chunkBytes: MEDIA_CHUNK }, metrics: { ...store.metrics, totalMs: performance.now() - started } };
  }

  // editorialMediaFinalize
  const q = body.request;
  if (!q || Object.keys(q).sort().join() !== 'operationId,outboxId,thumbBase64' || !/^[a-f0-9]{32}$/.test(q.operationId) || !/^[a-f0-9]{32}$/.test(q.outboxId) || typeof q.thumbBase64 !== 'string' || q.thumbBase64.length > 350000) {
    fail('COMMAND_PAYLOAD_INVALID');
  }
  store.action = 'editorialExecute';
  store.operationId = q.operationId;
  const out = await store.read(() => {
    const existing = store.hostRead('editorialReceipts/' + q.operationId);
    if (existing) return { alreadyCompleted: true, receipt: existing };
    const d = store.hostRead('canonicalEditorialMediaOutbox/' + q.outboxId);
    if (!d || d.ownerUid !== identity.uid || d.projectId !== PROJECT) fail('AUTHORIZATION_DENIED');
    if (d.status !== 'RESERVED' || Date.now() > d.expiresAt) fail('DOMAIN_STATE_INVALID');
    return d;
  });
  if (out.alreadyCompleted) {
    if (out.receipt.ownerUid !== identity.uid || out.receipt.projectId !== PROJECT) fail('ACCESS_REVOKED');
    return { result: out.receipt.result, metrics: { ...store.metrics, totalMs: performance.now() - started } };
  }

  const thumbBytes = Buffer.from(q.thumbBase64, 'base64');
  if (thumbBytes.toString('base64') !== q.thumbBase64 || thumbBytes.length !== out.thumbDescriptor.size || sha(thumbBytes) !== out.thumbDescriptor.sha256) {
    fail('UNRESOLVED_DEPENDENCY');
  }
  inspectImageBytes(thumbBytes, out.thumbDescriptor.mime, { maxDim: 640 });

  const mainPlan = { editorial: true, effectId: out.id, objectName: out.objectName, descriptor: { name: out.descriptor.name, mime: out.descriptor.mime, size: out.descriptor.size, sha256: out.descriptor.sha256 } };
  const found = await provider.inspect(mainPlan);
  if (found.outcome !== 'CONFIRMED') fail('RECONCILIATION_REQUIRED');
  const mainBytes = await downloadAll(provider, mainPlan, found.versionId, out.descriptor.size);
  const inspected = inspectImageBytes(mainBytes, out.descriptor.mime, { width: out.descriptor.width, height: out.descriptor.height });
  if (inspected.sha256 !== out.descriptor.sha256) fail('UNRESOLVED_DEPENDENCY');

  const thumbEffectId = crypto.createHash('sha256').update('thumb|' + out.id).digest('hex').slice(0, 32);
  const thumbPlan = { editorial: true, effectId: thumbEffectId, objectName: out.thumbObjectName, descriptor: { name: 'thumb-' + out.descriptor.name, mime: out.thumbDescriptor.mime, size: thumbBytes.length, sha256: out.thumbDescriptor.sha256 } };
  const existingThumb = await provider.inspect(thumbPlan);
  if (existingThumb.outcome !== 'CONFIRMED') {
    await uploadBuffer(provider, thumbPlan, thumbBytes);
    const thumbDone = await provider.inspect(thumbPlan);
    if (thumbDone.outcome !== 'CONFIRMED' || thumbDone.sha256 !== out.thumbDescriptor.sha256) fail('RECONCILIATION_REQUIRED');
  }

  store.beforeWrites = gateRecheck ? (tx => gateRecheck(tx)) : null;
  store.beforeCommit = async () => {
    await hooks.beforeCommit?.();
    await authenticate(auth, token);
    await appCheckGate(appCheck, appCheckToken, store.control, origin);
    if (gateRecheck) await gateRecheck();
  };
  const result = await store.transaction(() => run('(x)=>f4EditorialCommands_().completeMediaUpload(nodeTx,{config:nodeConfig,identity:nodeActor,clock:Date.now},x)', { operationId: q.operationId, outboxId: q.outboxId, observed: { ...inspected, generation: found.versionId } }));
  await hooks.afterCommit?.();
  await authenticate(auth, token);
  return { result, metrics: { ...store.metrics, totalMs: performance.now() - started } };
}

module.exports = {
  MEDIA_CHUNK,
  HARD_MAX_BYTES,
  HARD_MAX_THUMB,
  HARD_MAX_DIM,
  HARD_MAX_PIXELS,
  inspectImageBytes,
  promotePublicMedia,
  cleanupPublicMedia,
  handleMedia
};
