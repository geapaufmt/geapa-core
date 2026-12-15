<!-- ARQUIVO GERADO AUTOMATICAMENTE POR scripts/governance/generate-convergence-artifacts.cjs -->
<!-- NÃO EDITAR MANUALMENTE — editar docs/governance/convergence-registry.json e regerar. -->

# Resumo Derivado de Convergência — Portal GEAPA

- **Campanha / Missão:** `GEAPA-SYSTEM-CONVERGENCE-2026` · `MISSAO-02`
- **Última verificação registrada:** `2026-12-15` (`schemaVersion: 2.0.0`)
- **HEAD Core `main`:** `048aee278c3e8c18f1c57b320172c66783e1172a`
- **HEAD Portal `main`:** `89b5a12e2f97f847f053ab2e4ddd83e46f122e09`

## 1. Totais Canônicos

| Coleção | Quantidade |
|---|---:|
| Campanhas | 14 |
| Funcionalidades (Domínios A–J) | 54 |
| Registros de Branches e Worktrees | 24 |
| Dependências mapeadas | 13 |
| Conflitos mapeados | 7 |
| Decisões catalogadas | 20 |
| Baselines monitoradas | 9 |
| Pendências registradas | 10 |
| Ondas do Roadmap | 6 |

## 2. Distribuição das Funcionalidades por Maturidade e Domínio

### Por Maturidade Global

| Estado | Quantidade |
|---|---:|
| `OPERATIONAL` | 24 |
| `DEV_VALIDATED` | 7 |
| `DESIGNED` | 6 |
| `PLANNED` | 12 |
| `DEFERRED` | 1 |
| `ISOLATED` | 3 |
| `SUPERSEDED` | 1 |

### Por Domínio Funcional

| Domínio | Quantidade |
|---|---:|
| A. Identidade pessoal e cadastro | 9 |
| B. Identidade institucional | 5 |
| C. Governança de acesso | 7 |
| D. Recursos humanos | 5 |
| E. Atividades acadêmicas | 7 |
| F. Frequência | 4 |
| G. Governança institucional | 4 |
| H. Comunicações | 3 |
| I. Privacidade, segurança e auditoria | 5 |
| J. Expansões futuras | 5 |

## 3. Campanhas por Categoria e Decisões por Status

| Categoria de Campanha | Quantidade |
|---|---:|
| `CONCLUIDA_OPERACIONAL` | 5 |
| `CONCLUIDA_PARCIALMENTE_DESATIVADA` | 1 |
| `ATIVA_EM_EXECUCAO` | 2 |
| `SUBSTITUIDA` | 3 |
| `ISOLADA_NAO_INTEGRADA` | 3 |

| Status da Decisão | Quantidade |
|---|---:|
| `APPROVED` | 10 |
| `PENDING` | 6 |
| `UNAPPROVED_PROPOSAL` | 3 |
| `SUPERSEDED` | 1 |

## 4. Visão Tabular de Campanhas

| ID | Campanha | Estado | DEV | PROD | Ativa PROD | Estratégia |
|---|---|---|---|---|---|---|
| `CAMP-01` | GEAPA-SOURCE-CONVERGENCE-2026 | `OPERATIONAL` | `OPERATIONAL` | `OPERATIONAL` | Sim | `INCORPORATE` |
| `CAMP-02` | CONVERGENCIA-ONDAS-0-2-20261129 | `OPERATIONAL` | `OPERATIONAL` | `OPERATIONAL` | Sim | `INCORPORATE` |
| `CAMP-03` | DESIGN-SYSTEM-V2-E-CHANGELOG | `OPERATIONAL` | `OPERATIONAL` | `OPERATIONAL` | Sim | `INCORPORATE` |
| `CAMP-04` | TRES-FRENTES-ATIVIDADES-MIDIA-SANEAMENTO-20261206 | `OPERATIONAL` | `OPERATIONAL` | `OPERATIONAL` | Sim | `INCORPORATE` |
| `CAMP-05` | GEAPA-STABILIZACAO-FINAL-2026 | `OPERATIONAL` | `OPERATIONAL` | `OPERATIONAL` | Sim | `INCORPORATE` |
| `CAMP-06` | GEAPA-PEOPLE-GOVERNANCE-2026 | `PROD_DEPLOYED` | `DEV_VALIDATED` | `PARTIAL` | Sim | `INCORPORATE` |
| `CAMP-07` | GEAPA-DATA-PRIVACY-2026 | `DEV_VALIDATED` | `DEV_VALIDATED` | `PARTIAL` | Não | `PRESERVE_ACTIVE` |
| `CAMP-08` | GEAPA-COMPETENCIAS-DELEGACOES-2026 | `DESIGNED` | `DESIGNED` | `PLANNED` | Não | `PRESERVE_ACTIVE` |
| `CAMP-09` | IDENTIDADE-CADASTROS-INSTITUCIONAIS-V1 | `SUPERSEDED` | `SUPERSEDED` | `SUPERSEDED` | Não | `SUPERSEDED` |
| `CAMP-10` | CENTRAL-COMUNICACOES-V2 | `ISOLATED` | `ISOLATED` | `ISOLATED` | Não | `RECONCILE` |
| `CAMP-11` | ADEQUACAO-REGIMENTAL-MANDATOS | `ISOLATED` | `ISOLATED` | `ISOLATED` | Não | `RECONCILE` |
| `CAMP-12` | RH-FREQUENCY-NC01-LOCAL | `ISOLATED` | `ISOLATED` | `ISOLATED` | Não | `RECONCILE` |
| `CAMP-13` | RH-EXCESS-ABSENCE-WORKFLOW-LOCAL | `SUPERSEDED` | `SUPERSEDED` | `SUPERSEDED` | Não | `SUPERSEDED` |
| `CAMP-14` | DRAFT-PR27-FEEDBACK-EGRESSO-LEGADO | `SUPERSEDED` | `SUPERSEDED` | `SUPERSEDED` | Não | `ARCHIVE` |

## 5. Visão Tabular de Conflitos e Baselines

| ID | Campanhas | Risco | Status | Dependência de Ordem |
|---|---|---|---|---|
| `CONFL-01` | Identidade Institucional Integrada (main / CAMP-07) vs Central de Comunicações V2 (CAMP-10) | `MEDIUM` | `RESOLVED_IN_DIRECTIVE` | Reconciliar CAMP-10 adaptando-a ao contrato institucional vigente (evoluindo-o se necessário, sem segunda autoridade) |
| `CONFL-02` | Identidade V1 branch antiga (CAMP-09) vs main (CAMP-07) | `LOW` | `RESOLVED_IN_DIRECTIVE` | Não mesclar CAMP-09; considerá-la substituída/convergida |
| `CONFL-03` | GEAPA-COMPETENCIAS-DELEGACOES-2026 (CAMP-08) vs Adequação Regimental Mandatos (CAMP-11) | `HIGH` | `OPEN` | Deliberar D-01..D-17 e M1-M7 conjuntamente na Onda 2 antes de editar os arquivos compartilhados |
| `CONFL-04` | GEAPA-DATA-PRIVACY-2026 / Lote C (CAMP-06/07) vs Competências/Delegações (CAMP-08) | `HIGH` | `OPEN` | Expandir ou substituir o teto de 16 políticas antes da Etapa 2 de Competências |
| `CONFL-05` | Adequação Regimental Mandatos (CAMP-11) vs Portal main (DTOs & DS V2) | `CRITICAL` | `OPEN` | Corrigir M03, prefixo 215_ e adequar UI ao DS V2 antes de integrar |
| `CONFL-06` | RH Frequency NC01 Local (CAMP-12) vs main + DS V2 + Competências (D-06) | `HIGH` | `OPEN` | Manter CAMP-12 isolada até aprovação formal da NC 01/2025 revisada e decisão D-06; melhorias compatíveis com normas vigentes seguem livres |
| `CONFL-07` | Comunicações V2 (CAMP-10) vs Notificações V1 + Infraestrutura compartilhada | `MEDIUM` | `OPEN` | Saneamento de inboxes e atualização para DS V2/specialized-readers-config na Onda 4 |

| ID | Componente | `main` | DEV Live | PROD Live |
|---|---|---|---|---|
| `BASE-01` | Repositório geapa-core (main) | 048aee278c3e8c18f1c57b320172c66783e1172a (#95, 272 .gs em core-sources.json) | 048aee278c3e (verificado 15/12) | e720d96b8330 (#90, Etapa 2A, 14/12 02:47Z) |
| `BASE-02` | Repositório geapa-portal (main) | 89b5a12e2f97f847f053ab2e4ddd83e46f122e09 (#98, changelog 2026.12.14.1) | 8163cd56e74f (verificado 15/12) | d183ff0bc722 (#92, Etapa 2A, changelog 2026.12.12.1) |
| `BASE-03` | Cloud Run / Functions API | backend/functions-node/src/index.cjs | geapacommanddevpilot-00226-kam (15/12 00:50Z, 65/65 paridade) | geapacommand-00072-wox (14/12 02:47Z, 62/62 paridade) |
| `BASE-04` | Cloud Run / Worker Consequências | board/norm automation | geapacommanddevpilotboardconsequences-00016-duk (15/12 00:50Z, sem GEAPA_NORM_AUTOMATION_ENABLED) | geapacommandboardconsequences-00014-vuj (BOARD + NORM automation = true) |
| `BASE-05` | Firebase Hosting | dist/<ambiente> | release 9dc91574162f / editorial 2026.12.14.1 (202 assets) | release a6fbed4485e9 / editorial 2026.12.12.1 (167 arquivos) |
| `BASE-06` | Regras Firestore & Incorporação Grupo B | backend/functions-node/test/firestore.rules + scripts/incorporate-institutional-identity.cjs | publicInstitutionalRuleDeployedOnDev: false (compose-editorial-rules.cjs sem publicInstitutional); incorporação aplicada em DEV (noop: true) | Sem publicInstitutional; incorporação bloqueada fora de DEV/emulador |
| `BASE-07` | Capacidades Desativadas e Consulta Cadastral | GEAPA_* flags & Control Docs | GEAPA_ACT_WORKSPACE_ENABLED=false; consulta cadastral homologada em DEV | GEAPA_ACT_WORKSPACE_ENABLED=false; PEOPLE_CADASTRAL_READ desativada (0 policies); cotas/incidencia bloqueadas |
| `BASE-08` | Paired Portal Fixture (Core CI) | 48714e72137cec72dae52b12824cd76593467e6a (09/12) | N/A | N/A |
| `BASE-09` | Políticas, Regimento e Migrações PROD | Manifestos --dry-run H1-H4 + policyIds | REGIMENTO_2026_OFICIAL_20260514 (reportado); incorporação DEV concluída | REGIMENTO_GEAPA_V3_20261126; 102/102 códigos e nominais 2A aplicados; policyIds=14/16; 6 manifestos H1-H4 em --dry-run (casConflict: 0) |
