'use strict';
/**
 * Read-only / dry-run operational audit for cycle presentations.
 * Never mutates Firestore or creates institutional facts.
 *
 * Usage:
 *   node scripts/audit-cycle-presentations.cjs --cycle=GEAPA_2026 --project=portal-geapa
 */
const { Firestore } = require('@google-cloud/firestore');

const CATEGORIES = Object.freeze({
  REGULAR_OPERATIONAL: 'Regular e operacional',
  OPERATIONAL_REGULARIZABLE: 'Operacional com pendências regularizáveis',
  DEPENDS_REALIZATION: 'Dependente de reconhecimento de realização',
  DEPENDS_RECONSTRUCTION_CONTINUITY: 'Dependente de reconstrução ou continuidade',
  DEPENDS_CONFIG: 'Dependente de configuração operacional',
  DEPENDS_AUTHZ: 'Dependente de autorização',
  DIVERGENCE_HUMAN_REVIEW: 'Com divergência documental que exige conferência humana',
  HISTORICAL_READ_ONLY: 'Histórica legitimamente somente leitura',
  CANCELLED_TERMINAL: 'Cancelada ou encerrada sem possibilidade de regularização pertinente'
});

function parseArgs(argv) {
  const args = { cycle: 'GEAPA_2026', project: process.env.GCLOUD_PROJECT || 'geapa-convergencia-dev', now: Date.now() };
  for (const a of argv) {
    if (a.startsWith('--cycle=')) args.cycle = a.slice(8);
    else if (a.startsWith('--project=')) args.project = a.slice(10);
    else if (a.startsWith('--now=')) args.now = Date.parse(a.slice(6));
  }
  return args;
}

function cuiabaDay(ms) {
  return new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(ms));
}

function resolveRefId(ref) {
  if (!ref) return null;
  if (ref.resolution === 'RESOLVED') return ref.ref?.id || null;
  return ref.id || null;
}

function classifyPresentation(pr, ctx) {
  const actId = resolveRefId(pr.activityRef);
  const act = actId ? ctx.activities[actId] : null;
  const actEv = act?.provenanceHead?.id ? ctx.evidence[act.provenanceHead.id]?.literal : null;
  const prEv = pr.provenanceHead?.id ? ctx.evidence[pr.provenanceHead.id]?.literal : {};
  const cycleId = pr.cycleRef?.id || act?.cycleRef?.id || act?.cycleId || actEv?.CICLO || prEv?.CICLO || null;
  const cyc = cycleId ? ctx.cycles[cycleId] : null;

  if (!cyc || cyc.recordMode === 'HISTORICAL_PARTIAL' || cyc.status === 'CLOSED') {
    return {
      category: CATEGORIES.HISTORICAL_READ_ONLY,
      cycleId,
      actId,
      deterministic: false,
      actions: ['Manter somente leitura (ciclo histórico encerrado).']
    };
  }
  if (cycleId !== ctx.targetCycle) {
    return { category: CATEGORIES.HISTORICAL_READ_ONLY, cycleId, actId, deterministic: false, actions: [] };
  }
  if (act?.status === 'CANCELLED' || act?.legacyStatus === 'CANCELADA' || act?.historicalResolution?.kind === 'HISTORICAL_CANCELLED') {
    return {
      category: CATEGORIES.CANCELLED_TERMINAL,
      cycleId,
      actId,
      deterministic: false,
      actions: ['Nenhuma ação documental (atividade cancelada).']
    };
  }
  if (act?.recordMode === 'HISTORICAL_RECOGNIZED' && act?.historicalResolution?.kind === 'HISTORICAL_RESCHEDULE') {
    return {
      category: CATEGORIES.DIVERGENCE_HUMAN_REVIEW,
      cycleId,
      actId,
      deterministic: false,
      actions: ['Conferência humana obrigatória: atividade reagendada em modo histórico sem sessão nem chamada/realização.']
    };
  }
  if (act?.recordMode === 'NEW_V2' && act.status === 'SCHEDULED' && !act.realizationRef) {
    const actions = [];
    if (act.civilDate && act.civilDate <= ctx.today) {
      actions.push('Decisão humana: executar ACTIVITY_REALIZE (confirmar se ocorreu ou não ocorreu).');
    } else {
      actions.push('Aguardar data futura da atividade.');
    }
    return {
      category: CATEGORIES.DEPENDS_REALIZATION,
      cycleId,
      actId,
      deterministic: false,
      actions
    };
  }
  if (act?.recordMode === 'NEW_V2' && act.status === 'OCCURRED' && act.realizationRef) {
    const hasPlaceholderTitle = typeof pr.title === 'string' &&
      pr.title.trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '') === 'apresentacao de membro' &&
      !String(prEv.TITULO_APRESENTACAO || '').trim();
    const hasTitle = Boolean(pr.documentaryTheme?.titleOrObject || (!hasPlaceholderTitle && pr.title) || String(prEv.TITULO_APRESENTACAO || '').trim());
    const hasSummary = Boolean(pr.documentaryTheme?.summary);
    const hasAxis1 = Boolean(pr.documentaryTheme?.principalAxisRef || String(prEv.EIXO_TEMATICO_PRINCIPAL || '').trim());
    const hasAxis2 = Boolean(pr.documentaryTheme?.secondaryAxisRef || String(prEv.EIXO_TEMATICO_SECUNDARIO || '').trim());
    const hasMat = Boolean(pr.documentaryMaterial || String(prEv.LINK_MATERIAL_APRESENTACAO || '').trim() || ctx.artifactsByPr[pr._id]?.some(a => a.kind === 'SLIDE_APRESENTACAO'));
    if (!hasTitle || !hasSummary || !hasAxis1 || !hasAxis2 || !hasMat) {
      return {
        category: CATEGORIES.OPERATIONAL_REGULARIZABLE,
        cycleId,
        actId,
        deterministic: false,
        missing: { title: !hasTitle, summary: !hasSummary, axis1: !hasAxis1, axis2: !hasAxis2, material: !hasMat },
        actions: ['Regularizar campos/arquivos ausentes via THEME_REGULARIZE_ADMIN após deploy da correção.']
      };
    }
    return {
      category: CATEGORIES.REGULAR_OPERATIONAL,
      cycleId,
      actId,
      deterministic: true,
      actions: []
    };
  }
  return {
    category: CATEGORIES.DEPENDS_RECONSTRUCTION_CONTINUITY,
    cycleId,
    actId,
    deterministic: false,
    actions: ['Verificar reconstrução/continuidade da atividade e apresentação.']
  };
}

function toEpochMs(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : NaN;
  if (!value) return NaN;
  if (typeof value.toMillis === 'function') return value.toMillis();
  if (typeof value.seconds === 'number') return (value.seconds * 1000) + Math.floor((value.nanoseconds || 0) / 1e6);
  if (typeof value._seconds === 'number') return (value._seconds * 1000) + Math.floor((value._nanoseconds || 0) / 1e6);
  return Date.parse(value);
}

function auditConfig(ctx) {
  const cyc = ctx.cycles[ctx.targetCycle];
  const cfgRefId = cyc?.currentConfigRef?.id;
  const cfg = cfgRefId ? ctx.configRevisions[cfgRefId] : null;
  const matReqId = cfg?.parameters?.ordinaryMaterialRequirementRef?.id;
  const matReq = matReqId ? ctx.policies[matReqId] : null;
  const upPolId = matReq?.uploadPolicyRef?.id;
  const upPol = upPolId ? ctx.policies[upPolId] : null;
  const photoPolId = upPol?.photoPolicyRef?.id;
  const photoPath = photoPolId ? `presentationPolicyReferences/${photoPolId}` : null;
  const capHead = ctx.capacityHeads[ctx.targetCycle];
  const registry = ctx.capacityHeads.registry;

  const issues = [];
  if (photoPath) {
    for (const scopeId of Object.keys(ctx.scopes)) {
      const s = ctx.scopes[scopeId];
      if (s.operational?.cycleIds?.includes(ctx.targetCycle) && !(s.operational.readOnlyPaths || []).includes(photoPath)) {
        issues.push({ kind: 'SCOPE_MISSING_PHOTO_POLICY', target: `actFlowExecutorScopes/${scopeId}`, missingPath: photoPath, deterministic: true });
      }
    }
    for (const pId of ctx.controlPolicyIds) {
      const p = ctx.authzPolicies[pId];
      if (p?.targets?.resourceScope?.kind === 'PRESENTATIONS' && p.targets.resourceScope.cycleIds?.includes(ctx.targetCycle) && !(p.targets.allowedResources || []).includes(photoPath)) {
        issues.push({ kind: 'AUTHZ_POLICY_MISSING_PHOTO_POLICY', target: `memberAuthzPolicies/${pId}`, missingPath: photoPath, deterministic: true });
      }
    }
  }
  if (!capHead || capHead.state !== 'SEALED' || capHead.synchronizedMembersEpoch !== registry?.membersEpoch || (capHead.validUntil && !(toEpochMs(capHead.validUntil) > ctx.now))) {
    issues.push({ kind: 'CAPACITY_HEAD_EXPIRED_OR_STALE', target: `presentationCapacityHeads/${ctx.targetCycle}`, deterministic: true });
  }
  return issues;
}

async function runAudit(args) {
  const db = new Firestore({ projectId: args.project });
  const loadCol = async name => {
    const snap = await db.collection(name).get();
    return Object.fromEntries(snap.docs.map(d => [d.id, { _id: d.id, ...d.data() }]));
  };
  const [cycles, activities, presentations, evidence, artifacts, policies, capacityHeads, authzPolicies, scopes, execCtrl] = await Promise.all([
    loadCol('presentationCycles'),
    loadCol('canonicalActivities'),
    loadCol('canonicalPresentations'),
    loadCol('migrationEvidence'),
    loadCol('presentationArtifacts'),
    loadCol('presentationPolicyReferences'),
    loadCol('presentationCapacityHeads'),
    loadCol('memberAuthzPolicies'),
    loadCol('actFlowExecutorScopes'),
    db.doc('activityExecutorControl/current').get()
  ]);
  const cfgSnap = await db.collection(`presentationCycles/${args.cycle}/configRevisions`).get();
  const configRevisions = Object.fromEntries(cfgSnap.docs.map(d => [d.id, { _id: d.id, ...d.data() }]));

  const artifactsByPr = {};
  for (const a of Object.values(artifacts)) {
    const prId = resolveRefId(a.presentationRef);
    if (!prId) continue;
    const ev = a.provenanceHead?.id ? evidence[a.provenanceHead.id]?.literal : null;
    (artifactsByPr[prId] ||= []).push({ id: a._id, kind: ev?.TIPO_ARQUIVO_ATIVIDADE || a.targetKind || '' });
  }
  const ctx = {
    targetCycle: args.cycle,
    today: cuiabaDay(args.now),
    now: args.now,
    cycles,
    activities,
    evidence,
    artifactsByPr,
    policies,
    configRevisions,
    capacityHeads,
    authzPolicies,
    scopes,
    controlPolicyIds: execCtrl.data()?.policyIds || []
  };

  const summary = {};
  const records = [];
  for (const pr of Object.values(presentations).sort((a, b) => a._id.localeCompare(b._id))) {
    const res = classifyPresentation(pr, ctx);
    summary[res.category] = (summary[res.category] || 0) + 1;
    records.push({ id: pr._id, ...res });
  }
  const configIssues = auditConfig(ctx);
  return { dryRun: true, project: args.project, cycle: args.cycle, totalPresentations: records.length, summary, configIssues, records };
}

if (require.main === module) {
  runAudit(parseArgs(process.argv.slice(2)))
    .then(out => console.log(JSON.stringify(out, null, 2)))
    .catch(err => { console.error(err); process.exitCode = 1; });
}

module.exports = { CATEGORIES, classifyPresentation, auditConfig, runAudit };
