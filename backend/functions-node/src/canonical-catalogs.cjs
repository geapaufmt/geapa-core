'use strict';
// Canonical closed allowlists derived strictly from Core domain contracts and executors.
// Telemetry and control validation must use these closed catalogs instead of trusting
// arbitrary client strings matching generic regexes.

const { routes: memberReaderRoutes } = require('./member-readers.cjs');

// Canonical 37 ACT portal reader routes (mirrors f4ActivitiesPortalReaderRoutes_()).
const ACT_READER_ROUTES = Object.freeze([
  '/admin/atividades',
  '/admin/conteudo-publico',
  '/admin/frequencia-rh',
  '/admin/ciclos-semestres/parametros',
  '/admin/gestao-institucional',
  '/admin/eixos-tematicos',
  '/admin/diretoria-competencias',
  '/atividades/listar',
  '/atividades/bundle',
  '/atividades/detalhes-preload',
  '/atividades/detalhe',
  '/admin/apresentacoes/entrega-publicacao',
  '/admin/apresentacoes/regras',
  '/admin/apresentacoes/cotas',
  '/admin/apresentacoes/incidencia',
  '/admin/apresentacoes/planejamento',
  '/admin/ciclos-semestres',
  '/admin/justificativas/janelas',
  '/admin/atividades/configuracoes',
  '/v2/apresentacoes/finalizacao',
  '/v2/apresentacoes/compatibilidade',
  '/v2/apresentacoes/reorganizacao',
  '/v2/apresentacoes/agenda',
  '/v2/apresentacoes/dinamica',
  '/v2/apresentacoes/realizacao',
  '/v2/apresentacoes/material/historico',
  '/v2/minhas-apresentacoes',
  '/v2/apresentacoes/pendencias',
  '/v2/apresentacoes/eixos',
  '/v2/minha-frequencia',
  '/v2/justificativas/pendencias',
  '/v2/justificativas/config',
  '/atividades/chamada',
  '/act/context',
  '/atividades/modelos',
  '/atividades/modelo/membros-apresentadores',
  '/atividades/acoes-proprias'
]);

const MEMBER_READER_ROUTES = Object.freeze([...memberReaderRoutes]);
// Canonical 3 download reader routes (mirrors workspace-download.cjs).
const DOWNLOAD_READER_ROUTES = Object.freeze([
  '/v2/apresentacoes/material/arquivo',
  '/v2/apresentacoes/foto/arquivo',
  '/v2/justificativas/documento/arquivo'
]);

// Canonical 62 specialized reader + workspace download routes.
const READER_ROUTES = new Set([
  ...ACT_READER_ROUTES,
  ...MEMBER_READER_ROUTES,
  ...DOWNLOAD_READER_ROUTES
]);

// Canonical routes kept in the catalog that are disabled during operational rollout modes.
const BLOCKED_OPERATIONAL_READER_ROUTES = new Set([
  '/admin/apresentacoes/cotas',
  '/admin/apresentacoes/incidencia'
]);

const PORTAL_WRITE_AND_PREPARE_ROUTES = Object.freeze([
  '/admin/apresentacoes/configuracao/salvar',
  '/admin/apresentacoes/cotas/salvar',
  '/admin/apresentacoes/entrega-publicacao/salvar',
  '/admin/apresentacoes/incidencia/salvar',
  '/admin/apresentacoes/planejamento/salvar',
  '/admin/apresentacoes/regras/salvar',
  '/admin/atividades/cancelar',
  '/admin/atividades/conferencia',
  '/admin/atividades/configuracoes/salvar',
  '/admin/atividades/modelos/aprovar',
  '/admin/atividades/modelos/disponibilidade',
  '/admin/atividades/modelos/original',
  '/admin/atividades/modelos/uso',
  '/admin/atividades/ocultar',
  '/admin/atividades/publicar',
  '/admin/atividades/reabrir',
  '/admin/atividades/realizacao',
  '/admin/atividades/retificacao/decidir',
  '/admin/atividades/retificacao/propor',
  '/admin/atividades/retificacao/revogar',
  '/admin/atividades/salvar',
  '/admin/atividades/substituicao',
  '/admin/ciclos-semestres/ciclo',
  '/admin/ciclos-semestres/frequencia/aprovar',
  '/admin/ciclos-semestres/frequencia/reconhecer',
  '/admin/ciclos-semestres/frequencia/salvar',
  '/admin/ciclos-semestres/parametros/salvar',
  '/admin/ciclos-semestres/semestre',
  '/admin/correcoes-cadastrais/acao',
  '/admin/eixos-tematicos/salvar',
  '/admin/frequencia-rh/providencia',
  '/admin/gestao-institucional/norms',
  '/admin/ingressos-membros/admitir-excepcional',
  '/admin/ingressos-membros/cadastrar',
  '/admin/ingressos-membros/convite',
  '/admin/justificativas/janelas/abrir',
  '/admin/justificativas/janelas/encerrar',
  '/admin/membros/corrigir-perfil',
  '/admin/membros/efetivar',
  '/admin/solicitacoes-vinculo/acao',
  '/atividades/chamada/extraordinaria/autorizar',
  '/atividades/chamada/extraordinaria/revogar',
  '/atividades/chamada/preparar',
  '/atividades/chamada/salvar',
  '/atividades/modelo/criar',
  '/atividades/modelo/validar',
  '/meu-perfil/correcoes/acao',
  '/meu-perfil/correcoes/solicitar',
  '/meu-perfil/salvar',
  '/meu-vinculo/solicitacoes/acao',
  '/meu-vinculo/solicitar-desligamento',
  '/meu-vinculo/solicitar-suspensao',
  '/normas',
  '/v2/apresentacoes/foto/iniciar',
  '/v2/apresentacoes/foto/registrar',
  '/v2/apresentacoes/foto/revisar',
  '/v2/apresentacoes/material/iniciar',
  '/v2/apresentacoes/material/revisar',
  '/v2/apresentacoes/material/submeter',
  '/v2/apresentacoes/titulo-eixo/autorizar',
  '/v2/apresentacoes/titulo-eixo/enviar',
  '/v2/apresentacoes/titulo-eixo/natureza',
  '/v2/apresentacoes/titulo-eixo/registrar',
  '/v2/apresentacoes/titulo-eixo/regularizar',
  '/v2/apresentacoes/titulo-eixo/reprovar',
  '/v2/apresentacoes/titulo-eixo/retirar',
  '/v2/apresentacoes/titulo-eixo/revisar',
  '/v2/apresentacoes/titulo-eixo/revogar',
  '/v2/justificativas/analisar',
  '/v2/justificativas/documento/iniciar',
  '/v2/justificativas/enviar'
]);

const WRITE_AND_PREPARE_ROUTES = new Set([
  ...PORTAL_WRITE_AND_PREPARE_ROUTES,
  '/v2/apresentacoes/finalizacao',
  '/v2/apresentacoes/realizacao',
  '/v2/apresentacoes/compatibilidade',
  '/v2/apresentacoes/agenda',
  '/v2/apresentacoes/reorganizacao'
]);

const ALL_PORTAL_ROUTES = new Set([
  ...READER_ROUTES,
  ...PORTAL_WRITE_AND_PREPARE_ROUTES
]);

const ACT_COMMAND_TYPES = new Set([
  'ACT.THEME_EXTRAORDINARY_AUTHORIZE',
  'ACT.THEME_EXTRAORDINARY_REVOKE',
  'ACT.THEME_REGULARIZE',
  'ACT.THEME_REGULARIZE_ADMIN',
  'ACT.ACTIVITY_REPLACE',
  'ACT.ATTENDANCE_EXTRAORDINARY_AUTHORIZE',
  'ACT.ATTENDANCE_EXTRAORDINARY_REVOKE',
  'ACT.ACTIVITY_IMPORT_RECOGNIZE',
  'ACT.CYCLE_OPEN',
  'ACT.CAPACITY_ASSESSMENT_SEAL',
  'ACT.HISTORICAL_PREAGENDA_RECOGNIZE',
  'ACT.PRESENTATION_CONTINUITY_CONNECT',
  'ACT.ACTIVITY_PROMOTE_OPERATIONAL',
  'ACT.ACTIVITY_ADMIN_REVIEW',
  'ACT.ACTIVITY_SAVE',
  'ACT.ACTIVITY_RECTIFICATION_PROPOSE',
  'ACT.ACTIVITY_RECTIFICATION_DECIDE',
  'ACT.ACTIVITY_RECTIFICATION_REVOKE',
  'ACT.ACTIVITY_PUBLICATION_SET',
  'ACT.ACTIVITY_REALIZE',
  'ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE',
  'ACT.SESSION_CONFIGURE',
  'ACT.CALENDAR_RESERVE',
  'ACT.CALENDAR_RELEASE',
  'ACT.CALENDAR_CHANGE_PROPOSE',
  'ACT.CALENDAR_CHANGE_CONFIRM',
  'ACT.JOINT_PROPOSE',
  'ACT.JOINT_CONSENT',
  'ACT.COMPOSITION_CONFIRM',
  'ACT.THEME_SUBMIT',
  'ACT.THEME_COMPLEMENT',
  'ACT.THEME_MATERIALITY_DECIDE',
  'ACT.THEME_VALIDATE',
  'ACT.THEME_WITHDRAW',
  'ACT.COMPATIBILITY_REQUEST',
  'ACT.COMPATIBILITY_DECIDE',
  'ACT.FINAL_TITLE_CONFIRM',
  'ACT.OPERATIONAL_CHECK',
  'ACT.REALIZATION_RECOGNIZE',
  'ACT.ATTENDANCE_ROSTER_APPLY',
  'ACT.ATTENDANCE_SAVE_DRAFT',
  'ACT.ATTENDANCE_FINALIZE',
  'ACT.ATTENDANCE_REOPEN',
  'ACT.ATTENDANCE_RECORD',
  'ACT.ATTENDANCE_CORRECT',
  'ACT.ATTENDANCE_JUSTIFICATION_REQUEST',
  'ACT.ATTENDANCE_JUSTIFICATION_DECIDE',
  'ACT.ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN',
  'ACT.ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE',
  'ACT.CONFIG_DRAFT_SAVE',
  'ACT.CONFIG_HISTORICAL_RECOGNIZE',
  'ACT.ACTIVITY_MODEL_USAGE_SET',
  'ACT.CYCLE_FREQUENCY_PLAN_RECOGNIZE',
  'ACT.ACTIVITY_MODEL_DRAFT_SAVE',
  'ACT.ACTIVITY_MODEL_APPROVE',
  'ACT.ACTIVITY_MODEL_AVAILABILITY_SET',
  'ACT.CYCLE_FREQUENCY_PLAN_SAVE',
  'ACT.CYCLE_FREQUENCY_PLAN_APPROVE',
  'ACT.CYCLE_THEME_SETTINGS_RECORD',
  'ACT.CYCLE_MATERIAL_SETTINGS_RECORD',
  'ACT.ACTIVITY_TYPE_SAVE',
  'ACT.ACTIVITY_POLICY_SAVE',
  'ACT.ACTIVITY_SEMESTER_SAVE',
  'ACT.CYCLE_CREATE',
  'ACT.CYCLE_GOVERNANCE_EDIT',
  'ACT.CONFIG_RECORD',
  'ACT.CONFIG_ACTIVATE',
  'ACT.DYNAMIC_SUBMIT',
  'ACT.DYNAMIC_DECIDE',
  'ACT.DYNAMIC_CANCEL',
  'ACT.PUBLICATION_APPROVE',
  'ACT.PUBLICATION_WITHDRAW',
  'ACT.ARTIFACT_UPLOAD_REQUEST',
  'ACT.MATERIAL_SUBMIT',
  'ACT.MATERIAL_CORRECTION_SUBMIT',
  'ACT.MATERIAL_REVIEW',
  'ACT.MATERIAL_RECEIVE',
  'ACT.MATERIAL_FINAL_EVALUATE',
  'ACT.MATERIAL_EXCEPTION',
  'ACT.MATERIAL_CORRECTION_REQUEST',
  'ACT.CORRECTION_OPPORTUNITY_OPEN',
  'ACT.CORRECTION_TERMS_REVISE',
  'ACT.PHOTO_UPLOAD_REQUEST',
  'ACT.PHOTO_SUBMIT',
  'ACT.PHOTO_REVIEW',
  'ACT.ATTENDANCE_PROOF_UPLOAD_REQUEST',
  'ACT.AXIS_CONTENT_SAVE',
  'ACT.AXIS_CONTENT_PUBLISH',
  'ACT.AXIS_CONTENT_VOTE'
]);

const MEMBER_COMMAND_TYPES = new Set([
  'members.attendance.record',
  'members.discipline.dismiss',
  'members.self.update',
  'members.profile.correct',
  'members.ingress.execute',
  'members.voluntary.submit',
  'members.voluntary.review',
  'members.membership.voluntaryExit',
  'members.onboarding.complete',
  'members.binding.associate'
]);

// Total 99 entries: 89 ACT command types + 10 Member command types.
const COMMAND_TYPES = new Set([
  ...ACT_COMMAND_TYPES,
  ...MEMBER_COMMAND_TYPES
]);

const ROUTE_ACTIONS = new Set([
  'actRead',
  'workspaceDownload',
  'flowRoute',
  'flowPreview',
  'flowPrepare',
  'flowPortalPrepare',
  'memberPrepare',
  'memberEnrollmentPrepare'
]);

const ACT_COMMAND_ACTIONS = new Set([
  'prepare',
  'execute',
  'status',
  'recover',
  'preview',
  'flowPreview',
  'flowPrepare',
  'flowPortalPrepare'
]);

const MEMBER_COMMAND_ACTIONS = new Set([
  'memberPrepare',
  'memberExecute',
  'memberStatus',
  'memberRecover',
  'memberEnrollmentPrepare'
]);

const OPERATION_ACTIONS = new Set([
  'prepare',
  'execute',
  'status',
  'recover',
  'flowPrepare',
  'flowPortalPrepare',
  'memberPrepare',
  'memberExecute',
  'memberStatus',
  'memberRecover',
  'memberEnrollmentPrepare',
  'memberBindingVerify',
  'memberBindingChallengeIssue',
  'memberBindingConfirm',
  'privacySelfPreferenceUpdate',
  'privacySelfImageManifestationRecord',
  'privacySelfPresentationAvailabilityRevoke',
  'privacyGovSelfRequestSubmit',
  'privacyGovRequestCreate',
  'privacyGovRequestUpdate',
  'privacyGovIncidentCreate',
  'privacyGovIncidentUpdate',
  'memberBindingStatus',
  'memberCourseCatalogPreview',
  'memberCourseCatalogExecute',
  'memberCourseCatalogStatus',
  'editorialPreview',
  'editorialExecute',
  'editorialStatus',
  'editorialMediaTransfer',
  'editorialMediaFinalize',
  'institutionalRegistryPreview',
  'institutionalRegistryExecute',
  'institutionalRegistryStatus',
  'institutionalNormPreview',
  'institutionalNormExecute',
  'institutionalNormStatus',
  'institutionalGovernancePreview',
  'institutionalGovernanceExecute',
  'institutionalGovernanceStatus',
  'institutionalParameterPreview',
  'institutionalParameterExecute',
  'institutionalParameterStatus',
  'institutionalPreview',
  'institutionalExecute',
  'institutionalStatus',
  'institutionalVisibilityPreview',
  'institutionalVisibilityExecute',
  'institutionalVisibilityStatus',
  'storageStart',
  'storageStatus',
  'storageChunk',
  'storageFinalize',
  'permissionsPreview',
  'permissionsExecute',
  'permissionsStatus'
]);

function resolveValidatedRouteForAction(action, raw) {
  if (typeof raw !== 'string' || !raw || !action || !ROUTE_ACTIONS.has(action)) return null;
  if (action === 'actRead') return READER_ROUTES.has(raw) ? raw : null;
  if (action === 'workspaceDownload') return DOWNLOAD_READER_ROUTES.includes(raw) ? raw : null;
  return WRITE_AND_PREPARE_ROUTES.has(raw) ? raw : null;
}

function resolveCanonicalCommandTypeForAction(action, raw) {
  if (typeof raw !== 'string' || !raw || !action) return null;
  if (ACT_COMMAND_ACTIONS.has(action)) return ACT_COMMAND_TYPES.has(raw) ? raw : null;
  if (MEMBER_COMMAND_ACTIONS.has(action)) return MEMBER_COMMAND_TYPES.has(raw) ? raw : null;
  return null;
}

function viewTypeOf(v) {
  if (typeof v !== 'string' || !v) return null;
  if (['activities', 'cycles_catalog', 'activities_unclassified', 'frequency'].includes(v)) return v;
  if (/^activities_cycle_[A-Za-z0-9_-]{1,128}$/.test(v)) return 'activities_cycle';
  if (/^activity_[A-Za-z0-9_-]{1,128}$/.test(v)) return 'activity';
  return 'UNKNOWN';
}

function resolveCanonicalRoute(action, raw, verified = false) {
  if (typeof raw !== 'string' || !raw) return null;
  if (verified) return ALL_PORTAL_ROUTES.has(raw) ? raw : 'UNKNOWN';
  if (!action || !ROUTE_ACTIONS.has(action)) return 'UNKNOWN';
  if (action === 'actRead') return READER_ROUTES.has(raw) ? raw : 'UNKNOWN';
  if (action === 'workspaceDownload') {
    return DOWNLOAD_READER_ROUTES.includes(raw) ? raw : 'UNKNOWN';
  }
  return ALL_PORTAL_ROUTES.has(raw) ? raw : 'UNKNOWN';
}

function resolveCanonicalCommandType(raw) {
  if (typeof raw !== 'string' || !raw) return null;
  return COMMAND_TYPES.has(raw) ? raw : 'UNKNOWN';
}

module.exports = {
  ACT_READER_ROUTES,
  MEMBER_READER_ROUTES,
  DOWNLOAD_READER_ROUTES,
  READER_ROUTES,
  BLOCKED_OPERATIONAL_READER_ROUTES,
  ALL_PORTAL_ROUTES,
  ACT_COMMAND_TYPES,
  MEMBER_COMMAND_TYPES,
  COMMAND_TYPES,
  ROUTE_ACTIONS,
  ACT_COMMAND_ACTIONS,
  MEMBER_COMMAND_ACTIONS,
  OPERATION_ACTIONS,
  viewTypeOf,
  resolveValidatedRouteForAction,
  resolveCanonicalCommandTypeForAction,
  resolveCanonicalRoute,
  resolveCanonicalCommandType
};
