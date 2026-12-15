'use strict';
// Offline composition only. The authenticated snapshot stays outside Git.
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const assert = require('node:assert/strict');
const hash = value => crypto.createHash('sha256').update(value).digest('hex');
const EXPECTED_RELEASES = Object.freeze({
  'projects/geapa-convergencia-dev/releases/cloud.firestore': [
    'f157666bdd77d961406fa6a7e99c5736bde4acd7591cb08c756eaf3e253c64dc',
    '72c2d44d929ee15f077a7e896051f57d2e55988ed2277fd0acc28a009346f388',
    '011e7d4584f46728a93d1787d7c8443b419f0e687e0154fba79cac28236f6889'
  ],
  'projects/portal-geapa/releases/cloud.firestore': [
    'f9efe7f017be45c9b3c27128bca10b961b2b13f2e39548f04619cdeb796fd4fe',
    'e32f902aaa11434b87d82fa3f3dbf9a7044a9b5104f7979d6e37a547c7839608',
    '11682dd59ae8eb3d1326b0014f00c315e137ee963c8da6be008d66870013eda4'
  ]
});
function transformEditorialRules(source, meta = {}) {
  const start = source.indexOf('    match /publicPages/{id} {');
  const end = source.indexOf('    // B02:', start);
  const devMarker = source.indexOf('    match /coreDevValidation/');
  assert.ok(start > 0 && end > start && (devMarker === -1 || end < devMarker));
  const before = source.slice(start, end);
  // Retain existing DTO key allowlists, ID equality and size/type checks.
  const mediaRule = source.includes('match /publicEditorialMedia/{id}')
    ? ''
    : "    match /publicEditorialMedia/{id} {\n" +
      "      allow get: if database == '(default)'\n" +
      "        && resource.data.id == id\n" +
      "        && resource.data.schemaVersion == 'public-editorial-media-v1'\n" +
      "        && resource.data.published == true\n" +
      "        && resource.data.sanitized == true;\n" +
      "      allow list, write: if false;\n" +
      "    }\n";
  const institutionalRule = source.includes('match /publicInstitutional/')
    ? ''
    : "    match /publicInstitutional/current {\n" +
      "      allow get: if database == '(default)'\n" +
      "        && resource.data.schemaVersion == 'geapa-public-institutional-v1'\n" +
      "        && resource.data.published == true\n" +
      "        && resource.data.sanitized == true;\n" +
      "      allow list, write: if false;\n" +
      "    }\n";
  const after = before
    .replace("allow get: if resource.data.id == id && published(resource.data,'geapa-public-v2.1',", "allow get: if database == '(default)'\n        && (id in ['home','about','eixos-tematicos'] || id.matches('EIXOS_[0-9A-Za-z_-]{1,32}_EIXO_[A-Z0-9_]{1,27}'))\n        && (resource == null || (resource.data.id == id && published(resource.data,'geapa-public-v2.1',")
    .replace('resource.data.sections.size() <= 30;', 'resource.data.sections.size() <= 30));')
    .replaceAll('allow get: if resource.data.id == id', "allow get: if database == '(default)' && resource.data.id == id")
    .replace("['id','schemaVersion','published','sanitized','year','date','title','description','imageUrl','order','sourceHash','updatedAt','revision']", "['id','schemaVersion','published','sanitized','year','date','title','description','imageUrl','imageMediaId','imageAlt','order','sourceHash','updatedAt','revision']")
    .replaceAll("resource.data.status == 'VIGENTE'", "resource.data.status in ['VIGENTE','VIGENCIA_FUTURA']")
    .replace(/published\(resource\.data,'geapa-public-document-v1',\[[^\]]+\]\)/, "published(resource.data,'geapa-public-document-v1',['id','schemaVersion','published','sanitized','type','code','title','summary','status','validityState','year','publicUrl','order','versionId','versionLabel','officialDenomination','editorialRevision','approvedOn','effectiveFrom','publishedAt','officialSha256','officialFileIntegrity','pendingEffectiveUpdate','upcomingVersion','historicalVersions','replacedInstruments','documentCategory','documentSubtype','publicSlug','canonicalFormat','structuredContent','manifestationMode','parentDocumentId','annexLabel','versionNumber'])")
    .replaceAll('boundedQuery(100)', "database == '(default)' && boundedQuery(101)") + mediaRule + institutionalRule;
  assert.notEqual(after, before);
  const result = source.slice(0, start) + after + source.slice(end);
  assert.equal(result.replace(after, before), source, 'Unexpected changes outside the root public matches');
  return {rules: result, manifest: {schemaVersion: 1, remoteActionsAuthorized: false,
    release: meta.release || 'synthetic-local', ruleset: meta.ruleset || 'synthetic-local', readAt: meta.readAt || null,
    sourceSha256: hash(source), composedSha256: hash(result),
    changedScope: ['publicPages/{id}', 'publicTimeline/{id}', 'publicDocuments/{id}', 'publicEditorialMedia/{id}', 'publicInstitutional/current'],
    unchangedPrefixSha256: hash(source.slice(0, start)), unchangedSuffixSha256: hash(source.slice(end))}};
}
function compose(snapshot) {
  const expected = EXPECTED_RELEASES[snapshot?.release];
  assert.ok(expected, 'Unexpected rules release: ' + snapshot?.release);
  assert.equal(snapshot.files.length, 1);
  const source = snapshot.files[0].content;
  const accepted = Array.isArray(expected) ? expected : [expected];
  assert.ok(accepted.includes(hash(source)), 'Rules source changed: review the new full ruleset before composing');
  return transformEditorialRules(source, {release: snapshot.release, ruleset: snapshot.ruleset, readAt: snapshot.readAt});
}
if (require.main === module) {
  const args = process.argv.slice(2);
  if (args[0] === '--raw-rules') {
    const [input, output] = args.slice(1);
    assert.ok(input && output, 'Usage: node scripts/compose-editorial-rules.cjs --raw-rules <base.rules> <output.rules>');
    const result = transformEditorialRules(fs.readFileSync(input, 'utf8'), {release: path.basename(input), ruleset: 'synthetic'});
    fs.mkdirSync(path.dirname(output), {recursive: true});
    fs.writeFileSync(output, result.rules);
    fs.writeFileSync(output + '.manifest.json', JSON.stringify(result.manifest, null, 2) + '\n');
    console.log(JSON.stringify(result.manifest));
  } else {
    const [input, output] = args;
    assert.ok(input && output, 'Usage: node scripts/compose-editorial-rules.cjs <source.json> <output.rules>');
    const result = compose(JSON.parse(fs.readFileSync(input, 'utf8')));
    fs.mkdirSync(path.dirname(output), {recursive: true});
    fs.writeFileSync(output, result.rules);
    fs.writeFileSync(output + '.manifest.json', JSON.stringify(result.manifest, null, 2) + '\n');
    console.log(JSON.stringify(result.manifest));
  }
}
module.exports = {compose, transformEditorialRules};
