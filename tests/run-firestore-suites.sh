#!/usr/bin/env bash
# Run from backend/functions-node under firebase emulators:exec.
set -eu
[[ "${FIRESTORE_EMULATOR_HOST:-}" == "127.0.0.1:8187" ]]
documents='http://127.0.0.1:8187/emulator/v1/projects/demo-geapa-functions-local/databases/(default)/documents'

# Resolve Portal build root cleanly across local sibling layouts when unset.
if [[ -z "${GEAPA_AXIS_PORTAL_ROOT:-}" ]]; then
  for candidate in "../../../convergencia-portal" "../../../geapa-portal"; do
    if [[ -d "${candidate}/dist/dev/assets" && -d "${candidate}/node_modules/jsdom" ]]; then
      GEAPA_AXIS_PORTAL_ROOT="$(cd "$candidate" && pwd)"
      export GEAPA_AXIS_PORTAL_ROOT
      break
    fi
  done
fi
if [[ "${GEAPA_AXIS_PORTAL_REQUIRED:-}" == "1" ]]; then
  if [[ -z "${GEAPA_AXIS_PORTAL_ROOT:-}" || ! -d "${GEAPA_AXIS_PORTAL_ROOT}/dist/dev/assets" || ! -d "${GEAPA_AXIS_PORTAL_ROOT}/node_modules/jsdom" ]]; then
    echo "ERROR: GEAPA_AXIS_PORTAL_REQUIRED=1 but GEAPA_AXIS_PORTAL_ROOT is missing or lacks dist/dev/assets and node_modules/jsdom" >&2
    exit 1
  fi
fi

# Always exercise a complete composed ruleset in axis-rules-native when unset.
TMP_RULES_DIR=""
cleanup() {
  if [[ -n "$TMP_RULES_DIR" && -d "$TMP_RULES_DIR" ]]; then
    rm -rf "$TMP_RULES_DIR"
  fi
}
trap cleanup EXIT
if [[ -z "${GEAPA_AXIS_RULES_FILE:-}" && -f "test/fixtures/synthetic-full-base.rules" ]]; then
  TMP_RULES_DIR="$(mktemp -d)"
  node scripts/compose-editorial-rules.cjs --raw-rules "test/fixtures/synthetic-full-base.rules" "${TMP_RULES_DIR}/composed-synthetic.rules" >/dev/null
  export GEAPA_AXIS_RULES_FILE="${TMP_RULES_DIR}/composed-synthetic.rules"
fi

status=0
export GEAPA_TRANSITION_EMULATOR_TEST="${GEAPA_TRANSITION_EMULATOR_TEST:-1}"
for suite in test/enrollment-lifecycle.test.cjs test/*-emulator.test.cjs test/institutional-norm-management.test.cjs test/document-manifestations.test.cjs test/notification-center.test.cjs test/editorial-rules.test.cjs test/import-recognition-executor.test.cjs test/axis-rules-native.test.cjs test/axis-voting-native.test.cjs test/axis-management.test.cjs test/editorial-composition.test.cjs; do
  # Some fixtures use the default database and enumerate whole collections.
  curl --noproxy '*' --fail --silent --show-error --output /dev/null --request DELETE "$documents"
  node --test "$suite" || status=1
done
exit "$status"
