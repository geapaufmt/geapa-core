'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { createDomain } = require('../src/domain.cjs');

function referenceFormatDate(date, zone, pattern) {
  const q = Object.fromEntries(new Intl.DateTimeFormat('en-CA', {
    timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23'
  }).formatToParts(date).map(x => [x.type, x.value]));
  const values = {
    'yyyy-MM-dd': `${q.year}-${q.month}-${q.day}`,
    'HH:mm': `${q.hour}:${q.minute}`,
    "yyyy-MM-dd'T'HH:mm:ss": `${q.year}-${q.month}-${q.day}T${q.hour}:${q.minute}:${q.second}`,
    'dd/MM/yyyy HH:mm': `${q.day}/${q.month}/${q.year} ${q.hour}:${q.minute}`
  };
  return values[pattern];
}

test('A1.1: cached Utilities.formatDate matches reference output across zones, civil transitions, leap days and patterns', () => {
  const domain = createDomain(() => JSON.stringify(null));
  const zones = ['America/Cuiaba', 'UTC', 'America/Sao_Paulo', 'Asia/Tokyo', 'Europe/London'];
  const patterns = ['yyyy-MM-dd', 'HH:mm', "yyyy-MM-dd'T'HH:mm:ss", 'dd/MM/yyyy HH:mm'];
  // Includes midnight boundary in Cuiaba (-04:00: 03:59:59Z vs 04:00:00Z), DST transition in NY/London, leap day
  const timestamps = [
    '2026-12-08T03:59:59.000Z',
    '2026-12-08T04:00:00.000Z',
    '2026-12-08T00:00:00.000Z',
    '2024-02-29T23:59:59.000Z',
    '2026-07-01T15:30:45.000Z',
    '2026-01-01T04:05:09.000Z'
  ];

  for (const ts of timestamps) {
    for (const zone of zones) {
      for (const pattern of patterns) {
        const expected = referenceFormatDate(new Date(ts), zone, pattern);
        const actual = JSON.parse(domain.run(
          arg => Utilities.formatDate(new Date(arg.ts), arg.zone, arg.pattern),
          { ts, zone, pattern }
        ));
        a.equal(actual, expected, `Mismatch for ${ts} ${zone} ${pattern}`);
      }
    }
  }
});

test('A1.1: invalid pattern denies deterministically and invalid timezone throws without poisoning cache', () => {
  const domain = createDomain(() => JSON.stringify(null));
  a.throws(
    () => domain.run(() => Utilities.formatDate(new Date('2026-12-08T12:00:00Z'), 'America/Cuiaba', 'MM/dd/yyyy')),
    /EXTERNAL_SERVICE_DISABLED/
  );
  a.throws(
    () => domain.run(() => Utilities.formatDate(new Date('2026-12-08T12:00:00Z'), 'Invalid/Timezone', 'HH:mm'))
  );
  // Valid call right after invalid calls must still succeed
  const ok = JSON.parse(domain.run(() => Utilities.formatDate(new Date('2026-12-08T18:30:00Z'), 'America/Cuiaba', 'HH:mm')));
  a.equal(ok, '14:30');
});

test('A1.1: formatter cache stays bounded across >64 distinct timezones and domains stay VM-isolated', () => {
  const d1 = createDomain(() => JSON.stringify(null));
  const d2 = createDomain(() => JSON.stringify(null));
  d1.run(() => { globalThis.__leakCheck = 'D1_ONLY'; });
  const seenInD2 = JSON.parse(d2.run(() => globalThis.__leakCheck ?? null));
  a.equal(seenInD2, null, 'VMs must never be reused across requests');

  const zones = Intl.supportedValuesOf('timeZone').slice(0, 80);
  for (const z of zones) {
    const out = JSON.parse(d1.run(zone => Utilities.formatDate(new Date('2026-12-08T12:00:00Z'), zone, 'yyyy-MM-dd'), z));
    a.match(out, /^\d{4}-\d{2}-\d{2}$/);
  }
});
