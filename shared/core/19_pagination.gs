// Shared canonical pagination and text-filter helpers for Portal operational queries.
// Never authorizes unfiltered unlimited collection scans or browser-only enforcement.
function f4Pagination_() {
 const DEFAULT_ACTIVITY_PAGE_SIZE = 15;
 const ACTIVITY_PAGE_SIZES = Object.freeze([10, 15, 20, 25, 30]);
 const PRESENTATION_PAGE_SIZES = Object.freeze([10, 15, 20, 25]);
 const CYCLE_PAGE_SIZES = Object.freeze([10, 15, 20, 25]);
 const MODULE_CONFIGS = Object.freeze({
  ATIVIDADES_ITENS_POR_PAGINA: Object.freeze({ defaultSize: 15, allowed: ACTIVITY_PAGE_SIZES }),
  APRESENTACOES_ITENS_POR_PAGINA: Object.freeze({ defaultSize: 15, allowed: PRESENTATION_PAGE_SIZES }),
  CICLOS_ITENS_POR_PAGINA: Object.freeze({ defaultSize: 15, allowed: CYCLE_PAGE_SIZES })
 });
 function need(ok, code, reason) {
  if (!ok) {
   const e = new Error(code || 'VALIDATION_ERROR');
   e.code = e.message;
   if (reason) e.reasonCode = reason;
   throw e;
  }
 }
 function resolvePageSize(requested, defaultSize = DEFAULT_ACTIVITY_PAGE_SIZE, allowed = ACTIVITY_PAGE_SIZES) {
  const fallback = allowed.includes(defaultSize) ? defaultSize : DEFAULT_ACTIVITY_PAGE_SIZE;
  if (requested === undefined || requested === null || requested === '') return fallback;
  const parsed = Number(requested);
  need(Number.isSafeInteger(parsed) && allowed.includes(parsed), 'VALIDATION_ERROR', 'INVALID_PAGE_SIZE');
  return parsed;
 }
 // Server-authoritative page size enforcement: rejects client overrides and bounds
 // operational queries with the module's canonical parameter or safe fallback.
 function enforceCanonicalPageSize(requested, canonicalSize, allowed = ACTIVITY_PAGE_SIZES, fallbackSize = DEFAULT_ACTIVITY_PAGE_SIZE) {
  if (requested !== undefined && requested !== null && requested !== '') {
   need(false, 'VALIDATION_ERROR', 'PAGE_SIZE_MANIPULATION_DENIED');
  }
  const safeFallback = allowed.includes(fallbackSize) ? fallbackSize : (allowed[0] || DEFAULT_ACTIVITY_PAGE_SIZE);
  return Number.isSafeInteger(canonicalSize) && allowed.includes(canonicalSize) ? canonicalSize : safeFallback;
 }
 function normalizeSearchText(raw) {
  if (raw === undefined || raw === null) return '';
  return String(raw).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
 }
 function normalizeTextQuery(raw) {
  if (raw === undefined || raw === null) return '';
  need(typeof raw === 'string' && raw.length <= 80, 'VALIDATION_ERROR', 'INVALID_TEXT_FILTER');
  return normalizeSearchText(raw);
 }
 function validateCursor(cursor, expected = {}) {
  if (cursor === undefined || cursor === null || cursor === '') return null;
  const C = f4Core_(), M = f4ActivitiesModel_();
  need(!!cursor && typeof cursor === 'object' && !Array.isArray(cursor), 'VALIDATION_ERROR', 'INVALID_CURSOR');
  const keys = Object.keys(cursor).sort();
  const allowedKeys = ['afterId', 'afterValue', 'direction', 'fenceRevision', 'filtersHash', 'offset', 'page', 'pageSize', 'scopeKey'];
  need(keys.every(k => allowedKeys.includes(k)), 'COMMAND_PAYLOAD_INVALID', 'INVALID_CURSOR_KEYS');
  need(typeof cursor.scopeKey === 'string' && /^[A-Za-z0-9_:/-]{1,160}$/.test(cursor.scopeKey), 'VALIDATION_ERROR', 'INVALID_CURSOR_SCOPE');
  if (expected.scopeKey !== undefined) need(cursor.scopeKey === expected.scopeKey, 'STALE_REVISION', 'PAGINATION_SCOPE_CHANGED');
  if (Object.hasOwn(cursor, 'fenceRevision')) {
   need(Number.isSafeInteger(cursor.fenceRevision) && cursor.fenceRevision >= 0, 'VALIDATION_ERROR');
   if (expected.fenceRevision !== undefined) need(cursor.fenceRevision === expected.fenceRevision, 'STALE_REVISION', 'PAGINATION_FENCE_CHANGED');
  }
  if (Object.hasOwn(cursor, 'filtersHash')) {
   need(typeof cursor.filtersHash === 'string' && /^[a-f0-9]{64}$/.test(cursor.filtersHash), 'VALIDATION_ERROR');
   if (expected.filtersHash !== undefined) need(cursor.filtersHash === expected.filtersHash, 'STALE_REVISION', 'PAGINATION_FILTERS_CHANGED');
  }
  if (Object.hasOwn(cursor, 'pageSize')) {
   need(Number.isSafeInteger(cursor.pageSize) && cursor.pageSize >= 1 && cursor.pageSize <= 100, 'VALIDATION_ERROR');
   if (expected.pageSize !== undefined) need(cursor.pageSize === expected.pageSize, 'STALE_REVISION', 'PAGINATION_SIZE_CHANGED');
  }
  if (Object.hasOwn(cursor, 'afterId') && cursor.afterId !== null) need(M.id(cursor.afterId), 'VALIDATION_ERROR', 'INVALID_CURSOR_ID');
  if (Object.hasOwn(cursor, 'afterValue') && cursor.afterValue !== null) need(typeof cursor.afterValue === 'string' && cursor.afterValue.length > 0 && cursor.afterValue.length <= 64, 'VALIDATION_ERROR', 'INVALID_CURSOR_VALUE');
  if (Object.hasOwn(cursor, 'offset')) need(Number.isSafeInteger(cursor.offset) && cursor.offset >= 0 && cursor.offset <= 10000, 'VALIDATION_ERROR');
  if (Object.hasOwn(cursor, 'page')) need(Number.isSafeInteger(cursor.page) && cursor.page >= 1 && cursor.page <= 1000, 'VALIDATION_ERROR');
  if (Object.hasOwn(cursor, 'direction')) need(['NEXT', 'PREV', 'EXACT'].includes(cursor.direction), 'VALIDATION_ERROR');
  return C.exact(cursor, keys) || cursor;
 }
 function makeCursor({ afterId = null, afterValue = null, offset = null, page = null, pageSize = DEFAULT_ACTIVITY_PAGE_SIZE, scopeKey, fenceRevision = 0, filtersHash = '', direction = 'NEXT' }) {
  return {
   scopeKey,
   pageSize,
   fenceRevision,
   ...(filtersHash ? { filtersHash } : {}),
   ...(afterId ? { afterId } : {}),
   ...(afterValue !== null && afterValue !== undefined ? { afterValue } : {}),
   ...(offset !== null && offset !== undefined ? { offset } : {}),
   ...(page !== null && page !== undefined ? { page } : {}),
   direction
  };
 }
 function envelope({ items = [], page = 1, pageSize = DEFAULT_ACTIVITY_PAGE_SIZE, hasMore = false, hasPrev = false, nextCursor = null, prevCursor = null, totalItems = null, scopeKey = '', fenceRevision = 0, mode = 'CURSOR' }) {
  const totalPages = typeof totalItems === 'number' && totalItems >= 0 ? Math.max(1, Math.ceil(totalItems / pageSize)) : null;
  return {
   schemaVersion: 'portal-pagination-v1',
   mode,
   page,
   pageSize,
   returned: Array.isArray(items) ? items.length : 0,
   hasMore: !!hasMore,
   hasPrev: !!hasPrev,
   nextCursor: hasMore ? nextCursor : null,
   prevCursor: hasPrev ? prevCursor : null,
   totalItems,
   totalPages,
   scopeKey,
   fenceRevision
  };
 }
 return {
  DEFAULT_ACTIVITY_PAGE_SIZE,
  ACTIVITY_PAGE_SIZES,
  PRESENTATION_PAGE_SIZES,
  CYCLE_PAGE_SIZES,
  MODULE_CONFIGS,
  resolvePageSize,
  enforceCanonicalPageSize,
  normalizeSearchText,
  normalizeTextQuery,
  validateCursor,
  makeCursor,
  envelope
 };
}
