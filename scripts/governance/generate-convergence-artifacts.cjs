#!/usr/bin/env node
'use strict';

const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');

const CORE_ROOT = path.resolve(__dirname, '../..');
const GOVERNANCE_DIR = path.join(CORE_ROOT, 'docs', 'governance');
const REGISTRY_PATH = path.join(GOVERNANCE_DIR, 'convergence-registry.json');
const DERIVED_DIR = path.join(GOVERNANCE_DIR, 'derived');
const DERIVED_MD_PATH = path.join(DERIVED_DIR, 'RESUMO-CONVERGENCIA-DERIVADO.md');

// --- Minimal pure-Node CRC32 + ZIP builder ---
const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function buildZip(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBuf = Buffer.from(entry.name, 'utf8');
    const rawBuf = Buffer.isBuffer(entry.data) ? entry.data : Buffer.from(String(entry.data), 'utf8');
    const compBuf = zlib.deflateRawSync(rawBuf, { level: 6 });
    const crc = crc32(rawBuf);

    const localHeader = Buffer.alloc(30);
    localHeader.writeUInt32LE(0x04034b50, 0);
    localHeader.writeUInt16LE(20, 4);
    localHeader.writeUInt16LE(0x0800, 6);
    localHeader.writeUInt16LE(8, 8);
    localHeader.writeUInt16LE(0, 10);
    localHeader.writeUInt16LE(0x5821, 12);
    localHeader.writeUInt32LE(crc, 14);
    localHeader.writeUInt32LE(compBuf.length, 18);
    localHeader.writeUInt32LE(rawBuf.length, 22);
    localHeader.writeUInt16LE(nameBuf.length, 26);
    localHeader.writeUInt16LE(0, 28);

    localParts.push(localHeader, nameBuf, compBuf);

    const centralHeader = Buffer.alloc(46);
    centralHeader.writeUInt32LE(0x02014b50, 0);
    centralHeader.writeUInt16LE(20, 4);
    centralHeader.writeUInt16LE(20, 6);
    centralHeader.writeUInt16LE(0x0800, 8);
    centralHeader.writeUInt16LE(8, 10);
    centralHeader.writeUInt16LE(0, 12);
    centralHeader.writeUInt16LE(0x5821, 14);
    centralHeader.writeUInt32LE(crc, 16);
    centralHeader.writeUInt32LE(compBuf.length, 20);
    centralHeader.writeUInt32LE(rawBuf.length, 24);
    centralHeader.writeUInt16LE(nameBuf.length, 28);
    centralHeader.writeUInt16LE(0, 30);
    centralHeader.writeUInt16LE(0, 32);
    centralHeader.writeUInt16LE(0, 34);
    centralHeader.writeUInt16LE(0, 36);
    centralHeader.writeUInt32LE(0, 38);
    centralHeader.writeUInt32LE(offset, 42);

    centralParts.push(centralHeader, nameBuf);
    offset += localHeader.length + nameBuf.length + compBuf.length;
  }

  const centralSize = centralParts.reduce((s, b) => s + b.length, 0);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralSize, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  return Buffer.concat([...localParts, ...centralParts, eocd]);
}

function cleanXmlText(val) {
  const s = val == null ? '' : String(val);
  return s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
}

function escXml(val) {
  return cleanXmlText(val)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function colLetter(colIdx1) {
  let n = colIdx1;
  let out = '';
  while (n > 0) {
    const r = (n - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function buildStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="10"/><name val="Calibri"/><color rgb="FF1F2933"/></font>
    <font><b/><sz val="10"/><name val="Calibri"/><color rgb="FFFFFFFF"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/><color rgb="FF1B5E3A"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1B5E3A"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF3F7F4"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD5E0D9"/></left>
      <right style="thin"><color rgb="FFD5E0D9"/></right>
      <top style="thin"><color rgb="FFD5E0D9"/></top>
      <bottom style="thin"><color rgb="FFD5E0D9"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;
}

function buildWorksheetXml(columns, rows) {
  const colCount = columns.length;
  const lastCol = colLetter(colCount);
  const totalRows = rows.length + 1;

  const colWidths = columns.map((c) => {
    let maxLen = String(c.header).length;
    for (const r of rows) {
      const v = String(r[c.key] ?? '');
      const longestLine = v.split(/\r?\n/).reduce((m, line) => Math.max(m, line.length), 0);
      if (longestLine > maxLen) maxLen = longestLine;
    }
    return Math.min(c.maxWidth || 54, Math.max(c.minWidth || 14, maxLen + 3));
  });

  const colsXml = colWidths
    .map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`)
    .join('');

  const rowsXmlParts = [];
  const headerCells = columns.map((c, ci) => {
    const ref = `${colLetter(ci + 1)}1`;
    return `<c r="${ref}" t="inlineStr" s="1"><is><t xml:space="preserve">${escXml(c.header)}</t></is></c>`;
  }).join('');
  rowsXmlParts.push(`<row r="1" ht="26" customHeight="1">${headerCells}</row>`);

  rows.forEach((rowObj, rIdx) => {
    const rowNum = rIdx + 2;
    const styleId = rIdx % 2 === 1 ? 2 : 0;
    const cells = columns.map((c, ci) => {
      const ref = `${colLetter(ci + 1)}${rowNum}`;
      return `<c r="${ref}" t="inlineStr" s="${styleId}"><is><t xml:space="preserve">${escXml(rowObj[c.key] ?? '')}</t></is></c>`;
    }).join('');
    rowsXmlParts.push(`<row r="${rowNum}">${cells}</row>`);
  });

  const autoFilterXml = rows.length > 0 ? `<autoFilter ref="A1:${lastCol}${totalRows}"/>` : '';

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:${lastCol}${totalRows}"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="18"/>
  <cols>${colsXml}</cols>
  <sheetData>${rowsXmlParts.join('')}</sheetData>
  ${autoFilterXml}
</worksheet>`;
}

function formatAxis(ax) {
  if (!ax) return '';
  return ax.note ? `${ax.state} (${ax.note})` : ax.state;
}

function buildWorkbookSpec(reg) {
  const legendRows = [
    { item: 'Campanha / Missão', valor: `${reg.campaign} · ${reg.mission}`, observacao: `Schema ${reg.schemaVersion} | Verificado em ${reg.lastVerifiedAt}` },
    { item: 'Core main HEAD', valor: reg.authorities.coreMainHead, observacao: reg.authorities.core },
    { item: 'Portal main HEAD', valor: reg.authorities.portalMainHead, observacao: reg.authorities.portal },
    { item: 'Fonte canônica JSON', valor: 'docs/governance/convergence-registry.json', observacao: 'Planilha derivada automaticamente por scripts/governance/generate-convergence-artifacts.cjs' },
    { item: 'Campanhas registradas', valor: String(reg.campanhas.length), observacao: 'Ativas, isoladas, concluídas/operacionais e substituídas' },
    { item: 'Funcionalidades inventariadas', valor: String(reg.funcionalidades.length), observacao: 'Domínios A–J sem inflação artificial' },
    { item: 'Branches e worktrees', valor: String(reg.branches_worktrees.length), observacao: 'Inclui SHAs completos (40 chars) das frentes locais prioritárias' },
    { item: 'Dependências mapeadas', valor: String(reg.dependencias.length), observacao: 'MANDATORY, DESIRABLE, INTEGRATION_ONLY, NONE, UNVERIFIED' },
    { item: 'Conflitos mapeados', valor: String(reg.conflitos.length), observacao: 'Textuais, semânticos, normativos e operacionais' },
    { item: 'Decisões catalogadas', valor: String(reg.decisoes.length), observacao: 'APPROVED, UNAPPROVED_PROPOSAL, SUPERSEDED, PENDING, REQUIRES_CONFIRMATION' },
    { item: 'Baselines monitoradas', valor: String(reg.baselines.length), observacao: `Revalidação em ${reg.lastVerifiedAt}` },
    { item: 'Pendências priorizadas', valor: String(reg.pendencias.length), observacao: 'Fila P0–P3' },
    { item: 'Ondas de Priorização', valor: String(reg.priorizacao.length), observacao: 'Ondas 0 a 5 com paralelismo explícito' },
    { item: 'Estratégias de Aproveitamento', valor: String(reg.estrategias_aproveitamento.length), observacao: 'Classificação das implementações isoladas/históricas' }
  ];

  const campaignRows = reg.campanhas.map((c) => ({
    id: c.id,
    nome: c.nome,
    categoria: c.categoria,
    state: c.state,
    scope: c.scope,
    owner: c.owner,
    repositorio: c.repositorio,
    branchWorktree: c.branchWorktree,
    shaOrigem: c.shaOrigem,
    shaFinal: c.shaFinal,
    estadoArvore: c.estadoArvore,
    dependencies: c.dependencies.join(', ') || '(nenhuma)',
    blockers: c.blockers.join(' | ') || '(nenhum)',
    testesExistentes: c.testesExistentes,
    devState: c.deploymentAndEnablement.dev,
    prodState: c.deploymentAndEnablement.prod,
    enabledInProd: c.deploymentAndEnablement.enabledInProd ? 'SIM' : 'NAO',
    conflitos: c.conflitos,
    reuseStrategy: c.reuseNote ? `${c.reuseStrategy} — ${c.reuseNote}` : c.reuseStrategy,
    codeMaturity: formatAxis(c.axes.codeMaturity),
    repoIntegration: formatAxis(c.axes.repoIntegration),
    artifactDeployment: formatAxis(c.axes.artifactDeployment),
    operationalConfig: formatAxis(c.axes.operationalConfig),
    dataMigration: formatAxis(c.axes.dataMigration),
    featureEnablement: formatAxis(c.axes.featureEnablement),
    homologation: formatAxis(c.axes.homologation),
    lastVerifiedAt: c.lastVerifiedAt,
    verificationSource: c.verificationSource,
    evidence: c.evidence.join('; ')
  }));

  const funcRows = reg.funcionalidades.map((f) => ({
    id: f.id,
    dominio: f.dominio,
    nome: f.nome,
    state: f.state,
    campaignId: f.campaignId || '(transversal/futura)',
    owner: f.owner,
    provenance: f.provenance,
    enabledInProd: f.deploymentAndEnablement.enabledInProd ? 'SIM' : 'NAO',
    devState: f.deploymentAndEnablement.dev,
    prodState: f.deploymentAndEnablement.prod,
    codeMaturity: formatAxis(f.axes.codeMaturity),
    repoIntegration: formatAxis(f.axes.repoIntegration),
    artifactDeployment: formatAxis(f.axes.artifactDeployment),
    operationalConfig: formatAxis(f.axes.operationalConfig),
    dataMigration: formatAxis(f.axes.dataMigration),
    featureEnablement: formatAxis(f.axes.featureEnablement),
    homologation: formatAxis(f.axes.homologation),
    blockers: f.blockers.join(' | ') || '(nenhum)',
    evidence: f.evidence.join('; '),
    lastVerifiedAt: f.lastVerifiedAt,
    observacoes: f.observacoes || ''
  }));

  const decRows = reg.decisoes.map((d) => ({
    id: d.id,
    tema: d.tema,
    status: d.status,
    owner: d.owner,
    resumo: d.governanceDimensions
      ? `${d.resumo} | [Finalidade: ${d.governanceDimensions.institutionalPurpose} | Conformidade: ${d.governanceDimensions.complianceAssessment} | Ativação: ${d.governanceDimensions.activationDecision} | Orientação: ${d.governanceDimensions.institutionalGuidance} | Autorizações: ${d.governanceDimensions.operationalAuthorizations}]`
      : d.resumo,
    evidence: d.evidence.join('; '),
    provenance: d.provenance,
    lastVerifiedAt: d.lastVerifiedAt,
    verificationSource: d.verificationSource
  }));

  return [
    {
      name: '00_Legenda_e_Resumo',
      columns: [
        { key: 'item', header: 'Item / Indicador', minWidth: 30, maxWidth: 42 },
        { key: 'valor', header: 'Valor Verificado', minWidth: 36, maxWidth: 52 },
        { key: 'observacao', header: 'Observação / Critério', minWidth: 48, maxWidth: 72 }
      ],
      rows: legendRows
    },
    {
      name: '01_Campanhas',
      columns: [
        { key: 'id', header: 'ID', minWidth: 10, maxWidth: 12 },
        { key: 'nome', header: 'Campanha', minWidth: 32, maxWidth: 42 },
        { key: 'categoria', header: 'Categoria', minWidth: 24, maxWidth: 32 },
        { key: 'state', header: 'Maturidade Global', minWidth: 18, maxWidth: 22 },
        { key: 'scope', header: 'Escopo / Objetivo', minWidth: 40, maxWidth: 60 },
        { key: 'owner', header: 'Responsabilidade', minWidth: 22, maxWidth: 32 },
        { key: 'repositorio', header: 'Repositório', minWidth: 22, maxWidth: 30 },
        { key: 'branchWorktree', header: 'Branch / Worktree', minWidth: 28, maxWidth: 44 },
        { key: 'shaOrigem', header: 'SHA Origem', minWidth: 18, maxWidth: 44 },
        { key: 'shaFinal', header: 'SHA Final', minWidth: 22, maxWidth: 46 },
        { key: 'estadoArvore', header: 'Estado Árvore', minWidth: 22, maxWidth: 38 },
        { key: 'dependencies', header: 'Dependências', minWidth: 20, maxWidth: 32 },
        { key: 'blockers', header: 'Bloqueadores', minWidth: 34, maxWidth: 58 },
        { key: 'testesExistentes', header: 'Testes', minWidth: 32, maxWidth: 52 },
        { key: 'devState', header: 'DEV', minWidth: 16, maxWidth: 22 },
        { key: 'prodState', header: 'PROD', minWidth: 16, maxWidth: 22 },
        { key: 'enabledInProd', header: 'Habilitado PROD', minWidth: 15, maxWidth: 18 },
        { key: 'conflitos', header: 'Conflitos', minWidth: 34, maxWidth: 56 },
        { key: 'reuseStrategy', header: 'Estratégia', minWidth: 32, maxWidth: 52 },
        { key: 'codeMaturity', header: 'Mat. Código', minWidth: 18, maxWidth: 34 },
        { key: 'repoIntegration', header: 'Mat. Integração', minWidth: 18, maxWidth: 34 },
        { key: 'artifactDeployment', header: 'Mat. Publicação', minWidth: 18, maxWidth: 34 },
        { key: 'operationalConfig', header: 'Mat. Config', minWidth: 18, maxWidth: 36 },
        { key: 'dataMigration', header: 'Mat. Migração', minWidth: 18, maxWidth: 36 },
        { key: 'featureEnablement', header: 'Mat. Habilitação', minWidth: 18, maxWidth: 36 },
        { key: 'homologation', header: 'Mat. Homologação', minWidth: 18, maxWidth: 36 },
        { key: 'lastVerifiedAt', header: 'Verificado Em', minWidth: 14, maxWidth: 16 },
        { key: 'verificationSource', header: 'Fonte Verificação', minWidth: 20, maxWidth: 26 },
        { key: 'evidence', header: 'Evidências Versionáveis', minWidth: 36, maxWidth: 62 }
      ],
      rows: campaignRows
    },
    {
      name: '02_Funcionalidades',
      columns: [
        { key: 'id', header: 'ID', minWidth: 11, maxWidth: 14 },
        { key: 'dominio', header: 'Domínio', minWidth: 28, maxWidth: 36 },
        { key: 'nome', header: 'Funcionalidade', minWidth: 42, maxWidth: 62 },
        { key: 'state', header: 'Maturidade Global', minWidth: 18, maxWidth: 22 },
        { key: 'campaignId', header: 'Campanha', minWidth: 14, maxWidth: 22 },
        { key: 'owner', header: 'Responsabilidade', minWidth: 22, maxWidth: 32 },
        { key: 'provenance', header: 'Proveniência', minWidth: 24, maxWidth: 38 },
        { key: 'enabledInProd', header: 'Ativa PROD', minWidth: 12, maxWidth: 15 },
        { key: 'devState', header: 'DEV', minWidth: 16, maxWidth: 22 },
        { key: 'prodState', header: 'PROD', minWidth: 16, maxWidth: 22 },
        { key: 'codeMaturity', header: 'Código', minWidth: 18, maxWidth: 34 },
        { key: 'repoIntegration', header: 'Integração Repos', minWidth: 18, maxWidth: 34 },
        { key: 'artifactDeployment', header: 'Publicação', minWidth: 18, maxWidth: 34 },
        { key: 'operationalConfig', header: 'Config Operacional', minWidth: 20, maxWidth: 38 },
        { key: 'dataMigration', header: 'Migração Dados', minWidth: 18, maxWidth: 36 },
        { key: 'featureEnablement', header: 'Habilitação', minWidth: 18, maxWidth: 34 },
        { key: 'homologation', header: 'Homologação', minWidth: 18, maxWidth: 34 },
        { key: 'blockers', header: 'Bloqueadores', minWidth: 32, maxWidth: 56 },
        { key: 'evidence', header: 'Evidências Versionáveis', minWidth: 36, maxWidth: 60 },
        { key: 'lastVerifiedAt', header: 'Verificado Em', minWidth: 14, maxWidth: 16 },
        { key: 'observacoes', header: 'Observações', minWidth: 36, maxWidth: 60 }
      ],
      rows: funcRows
    },
    {
      name: '03_Branches_e_Worktrees',
      columns: [
        { key: 'id', header: 'ID', minWidth: 8, maxWidth: 12 },
        { key: 'repo', header: 'Repositório', minWidth: 18, maxWidth: 26 },
        { key: 'tipo', header: 'Tipo', minWidth: 20, maxWidth: 26 },
        { key: 'nome', header: 'Branch / Referência', minWidth: 34, maxWidth: 54 },
        { key: 'worktree', header: 'Worktree(s)', minWidth: 26, maxWidth: 46 },
        { key: 'sha', header: 'SHA', minWidth: 42, maxWidth: 44 },
        { key: 'baseSha', header: 'Base SHA', minWidth: 42, maxWidth: 44 },
        { key: 'aheadBehind', header: 'Ahead / Behind', minWidth: 15, maxWidth: 20 },
        { key: 'originSync', header: 'Sync GitHub', minWidth: 14, maxWidth: 20 },
        { key: 'estadoArvore', header: 'Estado Árvore', minWidth: 20, maxWidth: 36 },
        { key: 'categoria', header: 'Classificação', minWidth: 22, maxWidth: 30 },
        { key: 'reuseStrategy', header: 'Estratégia', minWidth: 18, maxWidth: 24 },
        { key: 'custodyBundle', header: 'Bundle de Custódia', minWidth: 30, maxWidth: 48 },
        { key: 'lastVerifiedAt', header: 'Verificado Em', minWidth: 14, maxWidth: 16 }
      ],
      rows: reg.branches_worktrees
    },
    {
      name: '04_Dependencias',
      columns: [
        { key: 'id', header: 'ID', minWidth: 10, maxWidth: 14 },
        { key: 'origem', header: 'Frente / Componente Dependente', minWidth: 36, maxWidth: 54 },
        { key: 'destino', header: 'Depende de', minWidth: 36, maxWidth: 58 },
        { key: 'dependencyType', header: 'Tipo', minWidth: 18, maxWidth: 24 },
        { key: 'dependencyDegree', header: 'Grau', minWidth: 16, maxWidth: 20 },
        { key: 'justificativa', header: 'Justificativa Técnica / Normativa', minWidth: 46, maxWidth: 68 },
        { key: 'lastVerifiedAt', header: 'Verificado Em', minWidth: 14, maxWidth: 16 }
      ],
      rows: reg.dependencias
    },
    {
      name: '05_Conflitos',
      columns: [
        { key: 'id', header: 'ID', minWidth: 12, maxWidth: 14 },
        { key: 'campanhas', header: 'Campanhas Envolvidas', minWidth: 32, maxWidth: 48 },
        { key: 'arquivosContratos', header: 'Arquivos / Contratos Compartilhados', minWidth: 40, maxWidth: 60 },
        { key: 'natureza', header: 'Natureza do Conflito', minWidth: 28, maxWidth: 44 },
        { key: 'dependenciaOrdem', header: 'Dependência de Ordem', minWidth: 36, maxWidth: 54 },
        { key: 'risk', header: 'Risco', minWidth: 12, maxWidth: 16 },
        { key: 'status', header: 'Status', minWidth: 20, maxWidth: 26 },
        { key: 'integracaoIncremental', header: 'Integração Incremental?', minWidth: 24, maxWidth: 40 },
        { key: 'decisaoArquitetural', header: 'Decisão Arquitetural', minWidth: 26, maxWidth: 44 },
        { key: 'lastVerifiedAt', header: 'Verificado Em', minWidth: 14, maxWidth: 16 }
      ],
      rows: reg.conflitos
    },
    {
      name: '06_Decisoes',
      columns: [
        { key: 'id', header: 'ID', minWidth: 12, maxWidth: 16 },
        { key: 'tema', header: 'Tema / Domínio', minWidth: 34, maxWidth: 52 },
        { key: 'status', header: 'Status Oficial', minWidth: 22, maxWidth: 26 },
        { key: 'owner', header: 'Responsável / Instância', minWidth: 24, maxWidth: 34 },
        { key: 'resumo', header: 'Síntese Documentada', minWidth: 48, maxWidth: 74 },
        { key: 'evidence', header: 'Evidências Versionáveis', minWidth: 36, maxWidth: 58 },
        { key: 'provenance', header: 'Proveniência', minWidth: 24, maxWidth: 38 },
        { key: 'verificationSource', header: 'Fonte Verificação', minWidth: 20, maxWidth: 26 },
        { key: 'lastVerifiedAt', header: 'Verificado Em', minWidth: 14, maxWidth: 16 }
      ],
      rows: decRows
    },
    {
      name: '07_Baselines',
      columns: [
        { key: 'id', header: 'ID', minWidth: 10, maxWidth: 14 },
        { key: 'componente', header: 'Componente / Dimensão', minWidth: 28, maxWidth: 38 },
        { key: 'mainRepo', header: 'Repositório Oficial (main)', minWidth: 34, maxWidth: 52 },
        { key: 'devLive', header: 'DEV Live (geapa-convergencia-dev)', minWidth: 36, maxWidth: 56 },
        { key: 'prodLive', header: 'PROD Live (portal-geapa)', minWidth: 36, maxWidth: 56 },
        { key: 'divergencia', header: 'Divergências Identificadas', minWidth: 40, maxWidth: 64 },
        { key: 'verificationSource', header: 'Fonte', minWidth: 20, maxWidth: 24 },
        { key: 'lastVerifiedAt', header: 'Verificado Em', minWidth: 14, maxWidth: 16 }
      ],
      rows: reg.baselines
    },
    {
      name: '08_Pendencias',
      columns: [
        { key: 'id', header: 'ID', minWidth: 12, maxWidth: 14 },
        { key: 'frente', header: 'Frente / Campanha', minWidth: 26, maxWidth: 36 },
        { key: 'prioridade', header: 'Prioridade', minWidth: 16, maxWidth: 20 },
        { key: 'status', header: 'Status', minWidth: 12, maxWidth: 16 },
        { key: 'descricao', header: 'Descrição da Pendência', minWidth: 48, maxWidth: 72 },
        { key: 'bloqueador', header: 'Bloqueador / Pré-requisito', minWidth: 28, maxWidth: 44 },
        { key: 'lastVerifiedAt', header: 'Verificado Em', minWidth: 14, maxWidth: 16 }
      ],
      rows: reg.pendencias
    },
    {
      name: '09_Priorizacao',
      columns: [
        { key: 'onda', header: 'Onda', minWidth: 10, maxWidth: 14 },
        { key: 'nome', header: 'Título da Onda', minWidth: 32, maxWidth: 48 },
        { key: 'escopo', header: 'Escopo Principal', minWidth: 48, maxWidth: 70 },
        { key: 'prioridade', header: 'Prioridade', minWidth: 12, maxWidth: 16 },
        { key: 'complexidade', header: 'Complexidade', minWidth: 16, maxWidth: 22 },
        { key: 'risco', header: 'Risco', minWidth: 20, maxWidth: 32 },
        { key: 'dependencias', header: 'Dependências', minWidth: 28, maxWidth: 44 },
        { key: 'reaproveitamento', header: 'Reaproveitamento', minWidth: 32, maxWidth: 50 },
        { key: 'campanhasRelacionadas', header: 'Campanhas', minWidth: 28, maxWidth: 44 },
        { key: 'parallelizableWith', header: 'Paralelismo Seguro', minWidth: 30, maxWidth: 48 }
      ],
      rows: reg.priorizacao
    },
    {
      name: '10_Estrategias_Aproveitamento',
      columns: [
        { key: 'id', header: 'ID', minWidth: 10, maxWidth: 14 },
        { key: 'implementacao', header: 'Implementação / Grupo', minWidth: 36, maxWidth: 54 },
        { key: 'reuseStrategy', header: 'Estratégia', minWidth: 18, maxWidth: 24 },
        { key: 'justificativaArquitetural', header: 'Justificativa (Arquitetura, Contratos, Normas, Valor)', minWidth: 48, maxWidth: 72 },
        { key: 'acoesRequeridas', header: 'Ações Requeridas', minWidth: 44, maxWidth: 66 },
        { key: 'lastVerifiedAt', header: 'Verificado Em', minWidth: 14, maxWidth: 16 }
      ],
      rows: reg.estrategias_aproveitamento
    }
  ];
}

function buildWorkbookBuffer(reg) {
  const sheets = buildWorkbookSpec(reg);
  const entries = [];

  const contentTypeOverrides = sheets
    .map((_, idx) => `<Override PartName="/xl/worksheets/sheet${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)
    .join('\n  ');

  entries.push({
    name: '[Content_Types].xml',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/contenttypes">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${contentTypeOverrides}
</Types>`
  });

  entries.push({
    name: '_rels/.rels',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  });

  const sheetsXml = sheets
    .map((s, idx) => `<sheet name="${escXml(s.name)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`)
    .join('\n    ');

  entries.push({
    name: 'xl/workbook.xml',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheetsXml}
  </sheets>
</workbook>`
  });

  const sheetRels = sheets
    .map((_, idx) => `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`)
    .join('\n  ');

  entries.push({
    name: 'xl/_rels/workbook.xml.rels',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheetRels}
  <Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
  });

  entries.push({ name: 'xl/styles.xml', data: buildStylesXml() });

  sheets.forEach((s, idx) => {
    entries.push({
      name: `xl/worksheets/sheet${idx + 1}.xml`,
      data: buildWorksheetXml(s.columns, s.rows)
    });
  });

  return { buffer: buildZip(entries), sheets };
}

function mdCell(val) {
  return String(val ?? '').replace(/\|/g, '\\|').replace(/\r?\n/g, ' ');
}

function buildDerivedMarkdown(reg) {
  const countBy = (arr, keyFn) => {
    const map = new Map();
    for (const item of arr) {
      const k = keyFn(item);
      map.set(k, (map.get(k) || 0) + 1);
    }
    return [...map.entries()];
  };

  const funcByState = countBy(reg.funcionalidades, (f) => f.state);
  const funcByDomain = countBy(reg.funcionalidades, (f) => f.dominio);
  const campByCat = countBy(reg.campanhas, (c) => c.categoria);
  const decByStatus = countBy(reg.decisoes, (d) => d.status);

  const lines = [];
  lines.push('<!-- ARQUIVO GERADO AUTOMATICAMENTE POR scripts/governance/generate-convergence-artifacts.cjs -->');
  lines.push('<!-- NÃO EDITAR MANUALMENTE — editar docs/governance/convergence-registry.json e regerar. -->');
  lines.push('');
  lines.push('# Resumo Derivado de Convergência — Portal GEAPA');
  lines.push('');
  lines.push(`- **Campanha / Missão:** \`${reg.campaign}\` · \`${reg.mission}\``);
  lines.push(`- **Última verificação registrada:** \`${reg.lastVerifiedAt}\` (\`schemaVersion: ${reg.schemaVersion}\`)`);
  lines.push(`- **HEAD Core \`main\`:** \`${reg.authorities.coreMainHead}\``);
  lines.push(`- **HEAD Portal \`main\`:** \`${reg.authorities.portalMainHead}\``);
  lines.push('');
  lines.push('## 1. Totais Canônicos');
  lines.push('');
  lines.push('| Coleção | Quantidade |');
  lines.push('|---|---:|');
  lines.push(`| Campanhas | ${reg.campanhas.length} |`);
  lines.push(`| Funcionalidades (Domínios A–J) | ${reg.funcionalidades.length} |`);
  lines.push(`| Registros de Branches e Worktrees | ${reg.branches_worktrees.length} |`);
  lines.push(`| Dependências mapeadas | ${reg.dependencias.length} |`);
  lines.push(`| Conflitos mapeados | ${reg.conflitos.length} |`);
  lines.push(`| Decisões catalogadas | ${reg.decisoes.length} |`);
  lines.push(`| Baselines monitoradas | ${reg.baselines.length} |`);
  lines.push(`| Pendências registradas | ${reg.pendencias.length} |`);
  lines.push(`| Ondas do Roadmap | ${reg.priorizacao.length} |`);
  lines.push('');
  lines.push('## 2. Distribuição das Funcionalidades por Maturidade e Domínio');
  lines.push('');
  lines.push('### Por Maturidade Global');
  lines.push('');
  lines.push('| Estado | Quantidade |');
  lines.push('|---|---:|');
  for (const [k, v] of funcByState) lines.push(`| \`${k}\` | ${v} |`);
  lines.push('');
  lines.push('### Por Domínio Funcional');
  lines.push('');
  lines.push('| Domínio | Quantidade |');
  lines.push('|---|---:|');
  for (const [k, v] of funcByDomain) lines.push(`| ${mdCell(k)} | ${v} |`);
  lines.push('');
  lines.push('## 3. Campanhas por Categoria e Decisões por Status');
  lines.push('');
  lines.push('| Categoria de Campanha | Quantidade |');
  lines.push('|---|---:|');
  for (const [k, v] of campByCat) lines.push(`| \`${k}\` | ${v} |`);
  lines.push('');
  lines.push('| Status da Decisão | Quantidade |');
  lines.push('|---|---:|');
  for (const [k, v] of decByStatus) lines.push(`| \`${k}\` | ${v} |`);
  lines.push('');
  lines.push('## 4. Visão Tabular de Campanhas');
  lines.push('');
  lines.push('| ID | Campanha | Estado | DEV | PROD | Ativa PROD | Estratégia |');
  lines.push('|---|---|---|---|---|---|---|');
  for (const c of reg.campanhas) {
    lines.push(`| \`${c.id}\` | ${mdCell(c.nome)} | \`${c.state}\` | \`${c.deploymentAndEnablement.dev}\` | \`${c.deploymentAndEnablement.prod}\` | ${c.deploymentAndEnablement.enabledInProd ? 'Sim' : 'Não'} | \`${c.reuseStrategy}\` |`);
  }
  lines.push('');
  lines.push('## 5. Visão Tabular de Conflitos e Baselines');
  lines.push('');
  lines.push('| ID | Campanhas | Risco | Status | Dependência de Ordem |');
  lines.push('|---|---|---|---|---|');
  for (const cf of reg.conflitos) {
    lines.push(`| \`${cf.id}\` | ${mdCell(cf.campanhas)} | \`${cf.risk}\` | \`${cf.status}\` | ${mdCell(cf.dependenciaOrdem)} |`);
  }
  lines.push('');
  lines.push('| ID | Componente | `main` | DEV Live | PROD Live |');
  lines.push('|---|---|---|---|---|');
  for (const b of reg.baselines) {
    lines.push(`| \`${b.id}\` | ${mdCell(b.componente)} | ${mdCell(b.mainRepo)} | ${mdCell(b.devLive)} | ${mdCell(b.prodLive)} |`);
  }
  lines.push('');
  return lines.join('\n');
}

function main() {
  const args = process.argv.slice(2);
  let xlsxOut = null;
  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--xlsx' && args[i + 1]) {
      xlsxOut = path.resolve(args[i + 1]);
      i++;
    }
  }

  const reg = JSON.parse(fs.readFileSync(REGISTRY_PATH, 'utf8'));
  fs.mkdirSync(DERIVED_DIR, { recursive: true });

  const mdContent = buildDerivedMarkdown(reg);
  fs.writeFileSync(DERIVED_MD_PATH, mdContent, 'utf8');
  console.log('DERIVED_MD_OK:', path.relative(CORE_ROOT, DERIVED_MD_PATH));

  if (xlsxOut) {
    fs.mkdirSync(path.dirname(xlsxOut), { recursive: true });
    const { buffer, sheets } = buildWorkbookBuffer(reg);
    fs.writeFileSync(xlsxOut, buffer);
    console.log('XLSX_OK:', xlsxOut, '| bytes:', buffer.length, '| sheets:', sheets.length);
  }
}

if (require.main === module) {
  main();
}

module.exports = {
  CORE_ROOT,
  GOVERNANCE_DIR,
  REGISTRY_PATH,
  DERIVED_MD_PATH,
  buildDerivedMarkdown,
  buildWorkbookSpec,
  buildWorkbookBuffer
};
