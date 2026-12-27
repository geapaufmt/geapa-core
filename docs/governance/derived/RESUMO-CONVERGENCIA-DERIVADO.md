<!-- ARQUIVO GERADO AUTOMATICAMENTE POR scripts/governance/generate-convergence-artifacts.cjs -->
<!-- NÃO EDITAR MANUALMENTE — editar docs/governance/convergence-registry.json e regerar. -->

# Resumo Derivado de Convergência — Portal GEAPA

- **Campanha / Missão:** `GEAPA-SYSTEM-CONVERGENCE-2026` · `MISSAO-02`
- **Última verificação registrada:** `2026-12-27` (`schemaVersion: 2.0.0`)
- **HEAD Core `main`:** `1e272b9877049a52bcf3fb0fff683539656dc83d`
- **HEAD Portal `main`:** `dc3dcacfb7fa6aa810a85c4e8cac7c6719c7716c`

## 1. Totais Canônicos

| Coleção | Quantidade |
|---|---:|
| Campanhas | 15 |
| Funcionalidades (Domínios A–J) | 56 |
| Registros de Branches e Worktrees | 24 |
| Dependências mapeadas | 14 |
| Conflitos mapeados | 7 |
| Decisões catalogadas | 23 |
| Baselines monitoradas | 9 |
| Pendências registradas | 13 |
| Ondas do Roadmap | 6 |

## 2. Distribuição das Funcionalidades por Maturidade e Domínio

### Por Maturidade Global

| Estado | Quantidade |
|---|---:|
| `OPERATIONAL` | 24 |
| `DEV_VALIDATED` | 11 |
| `PROD_DEPLOYED` | 1 |
| `PLANNED` | 12 |
| `DESIGNED` | 3 |
| `DEFERRED` | 1 |
| `ISOLATED` | 3 |
| `SUPERSEDED` | 1 |

### Por Domínio Funcional

| Domínio | Quantidade |
|---|---:|
| A. Identidade pessoal e cadastro | 9 |
| B. Identidade institucional | 6 |
| C. Governança de acesso | 7 |
| D. Recursos humanos | 5 |
| E. Atividades acadêmicas | 7 |
| F. Frequência | 4 |
| G. Governança institucional | 5 |
| H. Comunicações | 3 |
| I. Privacidade, segurança e auditoria | 5 |
| J. Expansões futuras | 5 |

## 3. Campanhas por Categoria e Decisões por Status

| Categoria de Campanha | Quantidade |
|---|---:|
| `CONCLUIDA_OPERACIONAL` | 5 |
| `CONCLUIDA_PARCIALMENTE_DESATIVADA` | 2 |
| `ATIVA_EM_EXECUCAO` | 2 |
| `SUBSTITUIDA` | 3 |
| `ISOLADA_NAO_INTEGRADA` | 3 |

| Status da Decisão | Quantidade |
|---|---:|
| `APPROVED` | 15 |
| `PENDING` | 4 |
| `REQUIRES_CONFIRMATION` | 1 |
| `UNAPPROVED_PROPOSAL` | 2 |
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
| `CAMP-07` | GEAPA-DATA-PRIVACY-2026 | `PROD_DEPLOYED` | `DEV_VALIDATED` | `PROD_DEPLOYED` | Sim | `PRESERVE_ACTIVE` |
| `CAMP-08` | GEAPA-COMPETENCIAS-DELEGACOES-2026 | `IN_DEVELOPMENT` | `IN_DEVELOPMENT` | `PLANNED` | Não | `PRESERVE_ACTIVE` |
| `CAMP-09` | IDENTIDADE-CADASTROS-INSTITUCIONAIS-V1 | `SUPERSEDED` | `SUPERSEDED` | `SUPERSEDED` | Não | `SUPERSEDED` |
| `CAMP-10` | CENTRAL-COMUNICACOES-V2 | `ISOLATED` | `ISOLATED` | `ISOLATED` | Não | `RECONCILE` |
| `CAMP-11` | ADEQUACAO-REGIMENTAL-MANDATOS | `ISOLATED` | `ISOLATED` | `ISOLATED` | Não | `RECONCILE` |
| `CAMP-12` | RH-FREQUENCY-NC01-LOCAL | `ISOLATED` | `ISOLATED` | `ISOLATED` | Não | `RECONCILE` |
| `CAMP-13` | RH-EXCESS-ABSENCE-WORKFLOW-LOCAL | `SUPERSEDED` | `SUPERSEDED` | `SUPERSEDED` | Não | `SUPERSEDED` |
| `CAMP-14` | DRAFT-PR27-FEEDBACK-EGRESSO-LEGADO | `SUPERSEDED` | `SUPERSEDED` | `SUPERSEDED` | Não | `ARCHIVE` |
| `CAMP-15` | GEAPA-PORTAL-SETTINGS-V1 | `DEV_VALIDATED` | `DEV_VALIDATED` | `PLANNED` | Não | `INCORPORATE` |

## 5. Visão Tabular de Conflitos e Baselines

| ID | Campanhas | Risco | Status | Dependência de Ordem |
|---|---|---|---|---|
| `CONFL-01` | Identidade Institucional Integrada (main / CAMP-07) vs Central de Comunicações V2 (CAMP-10) | `MEDIUM` | `RESOLVED_IN_DIRECTIVE` | Reconciliar CAMP-10 adaptando-a ao contrato institucional vigente (evoluindo-o se necessário, sem segunda autoridade) |
| `CONFL-02` | Identidade V1 branch antiga (CAMP-09) vs main (CAMP-07) | `LOW` | `RESOLVED_IN_DIRECTIVE` | Não mesclar CAMP-09; considerá-la substituída/convergida |
| `CONFL-03` | GEAPA-COMPETENCIAS-DELEGACOES-2026 (CAMP-08) vs Adequação Regimental Mandatos (CAMP-11) | `HIGH` | `OPEN` | Deliberar D-01..D-17 e M1-M7 conjuntamente na Onda 2 antes de editar os arquivos compartilhados |
| `CONFL-04` | GEAPA-DATA-PRIVACY-2026 / Lote C (CAMP-06/07) vs Competências/Delegações (CAMP-08) | `HIGH` | `OPEN` | Frentes A/B/C de P7 não disputam mais slots em portal.policyIds; refatorar o teto geral <= 16 apenas na Etapa 2 de CAMP-08. |
| `CONFL-05` | Adequação Regimental Mandatos (CAMP-11) vs Portal main (DTOs & DS V2) | `CRITICAL` | `OPEN` | Corrigir M03, prefixo 215_ e adequar UI ao DS V2 antes de integrar |
| `CONFL-06` | RH Frequency NC01 Local (CAMP-12) vs main + DS V2 + Competências (D-06) | `HIGH` | `OPEN` | Manter CAMP-12 isolada até aprovação formal da NC 01/2025 revisada e decisão D-06; melhorias compatíveis com normas vigentes seguem livres |
| `CONFL-07` | Comunicações V2 (CAMP-10) vs Notificações V1 + Infraestrutura compartilhada | `MEDIUM` | `OPEN` | Saneamento de inboxes e atualização para DS V2/specialized-readers-config na Onda 4 |

| ID | Componente | `main` | DEV Live | PROD Live |
|---|---|---|---|---|
| `BASE-01` | Repositório geapa-core (main) | main pós-3D.8 (Core PR #139 702da984f1a0 + PR #140 P8 ledger imutável por lote) | 702da984f1a0 (geapacommanddevpilot-00249-vod / geapacommanddevpilotboardconsequences-00037-veq, manifestSha256 e4805a87...) | 702da984f1a0-prod (geapacommand-00080-xat / geapacommandboardconsequences-00021-ned, manifestSha256 0d3d7c26...) |
| `BASE-02` | Repositório geapa-portal (main) | 5fc3270bb5ed2b8db30f54a0fb826b6c30edf37f (Portal PR #127) | d35be3688b0348a799ac3ec84733b19be1cd6caf (editorial 2026.12.18.1, releaseId 99a7b4a0e631, /service-worker.js 200) | 5fc3270bb5ed2b8db30f54a0fb826b6c30edf37f (releaseId 072948613510, Hosting dc356727cd8094d4, 217 arquivos; rollback b55b8fc85b63b67d) |
| `BASE-03` | Cloud Run / Functions API | backend/functions-node/src/index.cjs | geapacommanddevpilot-00238-hoc (sha 30a5307e3458, envPreserved=true, paridade 70/70) | geapacommand-00080-xat (702da984f1a0-prod, PR #139, rollback 00079-kev, 0 erros) |
| `BASE-04` | Cloud Run / Worker Consequências | board/norm automation | geapacommanddevpilotboardconsequences-00028-xag (sha 30a5307e3458, envPreserved=true, paridade 70/70) | geapacommandboardconsequences-00021-ned (702da984f1a0-prod, PR #139, GEAPA_NORM_AUTOMATION_ENABLED=true, rollback 00020-him) |
| `BASE-05` | Firebase Hosting | dist/<ambiente> | releaseId 99a7b4a0e631 / editorial 2026.12.18.1 (d35be368, 216 assets, SW geapa-static-99a7b4a0e631) | versionId dc356727cd8094d4 / releaseId 072948613510 / editorial 2026.12.25.1 (5fc3270bb5ed, 217 arquivos; rollback b55b8fc85b63b67d) |
| `BASE-06` | Regras Firestore & Incorporação Grupo B | backend/functions-node/scripts/compose-editorial-rules.cjs + incorporate-institutional-identity.cjs (#96) | Rules DEV rulesets/553f8813-78c0-4dbd-ac3f-441f29e89adb (composed sha256 2053e991fc29df0bca7c62bfdbb21c1a6cf69a229306f41f1337fad7a47c6a05; 35 chaves publicDocuments) | Rules PROD rulesets/7c42811b-8ad2-4aad-8261-8c2259880295 (composed sha256 d96042d09ecf74686b622345bd91d66abe2f82877bf7f999ccb7ded3a5dcfb09; 35 chaves publicDocuments) |
| `BASE-07` | Capacidades Desativadas e Consulta Cadastral | GEAPA_* flags & Control Docs | GEAPA_ACT_WORKSPACE_ENABLED=false; consulta cadastral homologada em DEV | GEAPA_ACT_WORKSPACE_ENABLED=false; P3 ativo (rev. 1); P5 ativo (EGRESSO rev. 13); P6 ativo (rev. 1, smallAgentFormalized=false); P7-B ativo (peopleCadastralControl rev. 1, cpfRevealEnabled=false, portal.policyIds=14/16); P7-A preparado (manifesto efc5ca35... para 2027-01-04); P7-C bloqueada (dupla trava); P4B=404; P8=404; notifications.mode=DRY_RUN |
| `BASE-08` | Paired Portal Fixture (Core CI) | 48714e72137cec72dae52b12824cd76593467e6a (09/12) | N/A | N/A |
| `BASE-09` | Políticas, Manifestos Consolidados e Plano de Recuperação | apply-operational-config-manifest.cjs (#98) + member-cadastral-regularization-manifest.cjs (#99/#101) + rollback-compatibility-e720d96b.test.cjs (#96) | REGIMENTO_2026_OFICIAL_20260514 (reportado); compatibilidade v1->v2 validada em DEV | REGIMENTO_GEAPA_V3_20261126; OpConfig 29415f0d... APLICADO (audit 809ace00..., 9 docs, portal 14<=16, 4 PROD_INST_REG_* em institutionalRegistryControl, directory 7, prc 32); Cenário B 6805906d... APLICADO (audit 1ea32d63..., 91 perfis / 242 ocorrências / 85 HISTORICAL_UNCONFIRMED / 101 v2) + reparos versionados PR #99 (audit b8d4e6e4..., 102/102 states.technicalAccount) e PR #101 (audit a416294b..., 102/102 portalAccessStatus updatedAt==asOf); members/98_member_portal_prepare.gs ainda mantém trava <=16; downgrade direto para e720d96b PROIBIDO após primeira escrita de campo novo |
