'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { Timestamp } = require('@google-cloud/firestore');

const OP_A = '1'.repeat(32);
const OP_B = '2'.repeat(32);

function makeRhHarness(configure) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  const now = f.now;
  // Remove DEV_ADMIN bypass so requestFor exercises ROLE policy selection
  for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];

  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_RECURSOS_HUMANOS';
  docs['memberRoleCatalog/CARGO-001'].group = 'DIRETORIA';
  docs['memberFunctions/VIG-001'].scopeKey = 'RECURSOS_HUMANOS';
  docs['memberGovernanceBoards/DIR-001'].endDate = '2027-05-31';
  docs['memberFunctions/VIG-001'].endDatePlanned = '2027-05-31';
  docs['memberCurrentStates/PES-000001'].validUntil = Timestamp.fromMillis(now + 86400000 * 30);

  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    enabled: true,
    approvalRef: 'APV_SYN_PORTAL',
    commands: ['members.ingress.execute'],
    policyIds: []
  };
  docs['memberOperationalConfig/registration'] = {
    schemaVersion: 'member-registration-policy-v1',
    enabled: true,
    stagedEnrollment: true,
    approvalRef: 'APV_SYN_REG',
    revision: 1,
    invitationLifetimeHours: 48,
    allowedForms: ['PROCESSO_SELETIVO'],
    courseIds: [],
    semesterIds: []
  };

  if (configure) configure({ docs, now, Timestamp });

  const makeDomain = () => createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (x.kind === 'write') { if (x.mode === 'delete') delete docs[x.path]; else docs[x.path] = decode(x.data); return 'null'; }
    if (x.kind === 'inspect' || x.kind === 'getAll' || x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({
        root: '',
        shared: true,
        executor: 'CF_GEN2_DEV_EDIT_V1',
        settings: { commands: ['members.ingress.execute'], policyIds: docs['memberOperationalConfig/portal'].policyIds }
      });
    }
    throw new Error('UNEXPECTED_IO_' + x.kind);
  });

  function mkRolePolicy(id, { issuedAt, expiresAt, active = true, roleKey = 'DIRETOR_RECURSOS_HUMANOS', group = 'DIRETORIA', actorScope = 'RECURSOS_HUMANOS', capabilities = ['MEMBERS_INGRESS_EXECUTE'], commandScopes = ['ADMINISTRATIVE_INGRESS'], allowedTargetScopes = ['ADMINISTRACAO'], extra = {} } = {}) {
    return {
      schemaVersion: 'member-authz-policy-v13',
      id,
      revision: 1,
      active,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'APV_' + id,
      issuedAt: Timestamp.fromMillis(issuedAt),
      expiresAt: Timestamp.fromMillis(expiresAt),
      proofKind: 'ROLE',
      capabilities,
      actorSelector: { kind: 'ROLE', roleKey, group, actorScope },
      targets: {
        ownPerson: false,
        allowedTargetScopes,
        allowedBoards: [],
        allowedRoles: [],
        allowedPersons: [],
        allowedResources: [],
        commandScopes
      },
      fieldMasks: Object.fromEntries(capabilities.map((c) => [c, []])),
      ...extra
    };
  }

  function prepareIngress(opId = OP_A, clockMs = now) {
    const domain = makeDomain();
    return JSON.parse(domain.run(
      '(x) => f4MemberPortalPrepare_({ config: nodeConfig, identity: { uid: "CF_ADMIN", expiresAt: x.now + 3600000 }, clock: () => x.now }).prepare(x.input)',
      {
        now: clockMs,
        input: {
          operationId: opId,
          route: '/admin/ingressos-membros/cadastrar',
          payload: {
            nomeCompleto: 'Candidato Teste',
            emailPrincipal: 'cand.policy@example.invalid',
            rga: '202611801001',
            telefone: '66999990001'
          }
        }
      }
    ));
  }

  function selectedSourceId(opId = OP_A) {
    return docs['devProtectedInputs/' + opId]?.authRequests?.[0]?.sourceId || null;
  }

  function recheckPrepared(opId = OP_A, clockMs = now) {
    const domain = makeDomain();
    return JSON.parse(domain.run(
      '(x) => { const p = nodeRead("devProtectedInputs/" + x.opId); const intent = nodeRead("memberPreparedIntents/" + x.opId); const att = nodeRead("memberEvidenceAttestations/" + intent.input.evidenceRefs[0]); const r = { ...intent.input, ownerUid: intent.ownerUid, expectedRevisions: p.expectedRevisions }; return f4MemberAuthz_().authorizeCommand(nodeRead, p.authRequests[0], r, x.now); }',
      { opId, now: clockMs }
    ));
  }

  return { docs, now, mkRolePolicy, prepareIngress, selectedSourceId, recheckPrepared };
}

test('Item 1: active expired ROLE policy before valid policy is skipped; valid policy is selected', () => {
  const h = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_EXPIRED'] = hPolicy(now - 7200000, now - 1000, 'POL_EXPIRED');
    docs['memberAuthzPolicies/POL_VALID'] = hPolicy(now - 3600000, now + 3600000, 'POL_VALID');
    docs['memberOperationalConfig/portal'].policyIds = ['POL_EXPIRED', 'POL_VALID'];
  });
  h.prepareIngress(OP_A);
  a.equal(h.selectedSourceId(OP_A), 'POL_VALID');
});

function hPolicy(issuedAt, expiresAt, id) {
  return {
    schemaVersion: 'member-authz-policy-v13',
    id,
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APV_' + id,
    issuedAt: Timestamp.fromMillis(issuedAt),
    expiresAt: Timestamp.fromMillis(expiresAt),
    proofKind: 'ROLE',
    capabilities: ['MEMBERS_INGRESS_EXECUTE'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ADMINISTRACAO'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [],
      allowedResources: [],
      commandScopes: ['ADMINISTRATIVE_INGRESS']
    },
    fieldMasks: { MEMBERS_INGRESS_EXECUTE: [] }
  };
}

test('Item 1: reversed order and multiple valid policies preserve priority order among valid options', () => {
  const h1 = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_VALID_1'] = hPolicy(now - 3600000, now + 3600000, 'POL_VALID_1');
    docs['memberAuthzPolicies/POL_EXPIRED'] = hPolicy(now - 7200000, now - 1000, 'POL_EXPIRED');
    docs['memberOperationalConfig/portal'].policyIds = ['POL_VALID_1', 'POL_EXPIRED'];
  });
  h1.prepareIngress(OP_A);
  a.equal(h1.selectedSourceId(OP_A), 'POL_VALID_1');

  const h2 = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_EXPIRED'] = hPolicy(now - 7200000, now - 1000, 'POL_EXPIRED');
    docs['memberAuthzPolicies/POL_VALID_1'] = hPolicy(now - 3600000, now + 3600000, 'POL_VALID_1');
    docs['memberAuthzPolicies/POL_VALID_2'] = hPolicy(now - 3600000, now + 7200000, 'POL_VALID_2');
    docs['memberOperationalConfig/portal'].policyIds = ['POL_EXPIRED', 'POL_VALID_1', 'POL_VALID_2'];
  });
  h2.prepareIngress(OP_B);
  a.equal(h2.selectedSourceId(OP_B), 'POL_VALID_1');
});

test('Item 1: future-start policy before valid policy is skipped', () => {
  const h = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_FUTURE'] = hPolicy(now + 1000, now + 7200000, 'POL_FUTURE');
    docs['memberAuthzPolicies/POL_VALID'] = hPolicy(now - 1000, now + 3600000, 'POL_VALID');
    docs['memberOperationalConfig/portal'].policyIds = ['POL_FUTURE', 'POL_VALID'];
  });
  h.prepareIngress(OP_A);
  a.equal(h.selectedSourceId(OP_A), 'POL_VALID');
});

test('Item 1: exact expiration instant (now === expiresAt) is treated as expired', () => {
  const hFallback = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_AT_EXP'] = hPolicy(now - 3600000, now, 'POL_AT_EXP');
    docs['memberAuthzPolicies/POL_VALID'] = hPolicy(now - 3600000, now + 3600000, 'POL_VALID');
    docs['memberOperationalConfig/portal'].policyIds = ['POL_AT_EXP', 'POL_VALID'];
  });
  hFallback.prepareIngress(OP_A, hFallback.now);
  a.equal(hFallback.selectedSourceId(OP_A), 'POL_VALID');

  const hOnly = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_AT_EXP'] = hPolicy(now - 3600000, now, 'POL_AT_EXP');
    docs['memberOperationalConfig/portal'].policyIds = ['POL_AT_EXP'];
  });
  a.throws(() => hOnly.prepareIngress(OP_B, hOnly.now), /ACCESS_REVOKED/);
});

test('Item 1: absence of any valid policy denies with ACCESS_REVOKED', () => {
  const h = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_EXPIRED'] = hPolicy(now - 7200000, now - 1000, 'POL_EXPIRED');
    docs['memberAuthzPolicies/POL_FUTURE'] = hPolicy(now + 60000, now + 7200000, 'POL_FUTURE');
    docs['memberOperationalConfig/portal'].policyIds = ['POL_EXPIRED', 'POL_FUTURE'];
  });
  a.throws(() => h.prepareIngress(OP_A), /ACCESS_REVOKED/);
});

test('Item 1: revocation or expiration between prepare and execute fails authorization', () => {
  const h = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_VALID'] = hPolicy(now - 3600000, now + 60000, 'POL_VALID');
    docs['memberOperationalConfig/portal'].policyIds = ['POL_VALID'];
  });
  h.prepareIngress(OP_A, h.now);
  a.equal(h.selectedSourceId(OP_A), 'POL_VALID');

  // Revoke before execute
  h.docs['memberAuthzPolicies/POL_VALID'].active = false;
  a.throws(() => h.recheckPrepared(OP_A, h.now), /M13_AUTHZ_DENIED|ACCESS_REVOKED/);

  // Re-activate, then test expiration at execution time
  h.docs['memberAuthzPolicies/POL_VALID'].active = true;
  a.throws(() => h.recheckPrepared(OP_A, h.now + 60000), /M13_AUTHZ_DENIED|ACCESS_REVOKED/);
});

test('Item 1: missing competence or mismatched role/group denies with ACCESS_REVOKED', () => {
  const hWrongRole = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_ADMIN_ONLY'] = {
      ...hPolicy(now - 3600000, now + 3600000, 'POL_ADMIN_ONLY'),
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' }
    };
    docs['memberOperationalConfig/portal'].policyIds = ['POL_ADMIN_ONLY'];
  });
  a.throws(() => hWrongRole.prepareIngress(OP_A), /ACCESS_REVOKED/);

  const hNoCap = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_READ_ONLY'] = {
      ...hPolicy(now - 3600000, now + 3600000, 'POL_READ_ONLY'),
      capabilities: ['MEMBERS_CASE_READ'],
      fieldMasks: { MEMBERS_CASE_READ: ['idPessoa'] }
    };
    docs['memberOperationalConfig/portal'].policyIds = ['POL_READ_ONLY'];
  });
  a.throws(() => hNoCap.prepareIngress(OP_B), /ACCESS_REVOKED/);
});

test('Item 1: invalid policy contract (e.g., issuedAt >= expiresAt) is NOT silently ignored', () => {
  const h = makeRhHarness(({ docs, now }) => {
    docs['memberAuthzPolicies/POL_BROKEN'] = hPolicy(now + 3600000, now - 3600000, 'POL_BROKEN');
    docs['memberAuthzPolicies/POL_VALID'] = hPolicy(now - 3600000, now + 3600000, 'POL_VALID');
    docs['memberOperationalConfig/portal'].policyIds = ['POL_BROKEN', 'POL_VALID'];
  });
  a.throws(() => h.prepareIngress(OP_A), /M13_AUTHZ_DENIED|SCHEMA_INVALID|ACCESS_REVOKED/);
});

test('Item 1: cap of 16 policyIds remains strictly enforced', () => {
  const h = makeRhHarness(({ docs, now }) => {
    const ids = Array.from({ length: 17 }, (_, i) => 'POL_' + String(i + 1).padStart(2, '0'));
    docs['memberOperationalConfig/portal'].policyIds = ids;
    docs['memberAuthzPolicies/POL_17'] = hPolicy(now - 3600000, now + 3600000, 'POL_17');
  });
  a.throws(() => h.prepareIngress(OP_A), /ACCESS_REVOKED/);
});
