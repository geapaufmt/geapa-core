# Estado Operacional do Ecossistema GEAPA

**Campanha:** `GEAPA-SYSTEM-CONVERGENCE-2026` · **Data de verificação:** `2026-12-15` (atualizado após publicação Etapa 2B–2D PROD `GEAPA-DATA-PRIVACY-2BCD-PROD-20261215`)  
**Regra de evidência:** Separação explícita entre **Verificação Direta** (comandos em Git, GitHub, Cloud Run e HTTP) e **Informação Reportada** por entregáveis de campanhas ativas.

---

## 1. Repositórios Oficiais (`main` em `2026-12-15` — Verificação Direta)

- **`geapaufmt/geapa-core`:** `19f2224...` (`origin/main` após PR `#97` governança + PR `#99`/`#101` forward-fix `.cjs`; runtime `.gs` de PROD igual a `b019479239c19c0560104e885fdc330dfd5a8282` `#98`, `272` fontes `.gs`). *(Nota: o clone principal local mantém 4 commits anteriores locais à frente de `origin/main` preservados sem sobrescrita).*
  - Integrações pós-Missão 01: PR `#93` (Grupo B + applier CAS), PR `#94` (fallback vazio em incorporação), PR `#95` (`demographicsAccess`), PR `#96` (`d57597e5` — composição de regras `publicInstitutional`, trava PROD em incorporação, applier consolidado com upgrade `v1->v2` e teste de rollback contra `e720d96b`), PR `#98` (`b0194792` — validação semântica pré-aplicação de OpConfig e trava `16/48` caracteres), PR `#97` (`6c1a0e62` — governança de convergência M02), PR `#99` (`87312fe` — `technicalAccount` em `memberCurrentStates`) e PR `#101` (`19f2224` — sincronização de `portalAccessStatus/.../state/current.updatedAt` com `memberCurrentStates.asOf`).
  - `backend/functions-node/config/paired-portal-fixture.json` permanece apontando para `48714e72137cec72dae52b12824cd76593467e6a` (registrado como pendência `PEND-08`).
- **`geapaufmt/geapa-portal`:** `09c04ca3985179ed6130bb4282745e923f0eea79` (`main` e `origin/main` sincronizados após PR `#99` somente governança sobre código `#98` `89b5a12e`, `CLEAN`, `1` Draft PR legado `#27` aberto, `1` stash local `stash@{0}`, `public/changelog.json` em `currentEditorialId: "2026.12.14.1"`).
  - Integrações pós-Missão 01: PR `#96` (Grupo B + UI 2B–2D), PR `#97` (admissão pública de `#/contato`), PR `#98` (`89b5a12e` — escape de hífen no atributo HTML `pattern` para modo RegExp `v`) e PR `#99` (`09c04ca3` — referência documental de governança).

---

## 2. Ambientes Live: DEV vs PROD (`2026-12-15`)

As tabelas comparativas atualizadas constam em [`derived/RESUMO-CONVERGENCIA-DERIVADO.md`](./derived/RESUMO-CONVERGENCIA-DERIVADO.md) (`BASE-01` a `BASE-09`). Destaques operacionais:

### Ambiente DEV (`geapa-convergencia-dev`)
- **Cloud Run / Functions (Verificação Direta `gcloud`):**
  - API `geapacommanddevpilot`: revisão **`geapacommanddevpilot-00227-tel`** (construída a partir de `d57597e5` `#96`; paridade `.gs`/`src/*.cjs` igual a `b0194792` `#98`).
  - Worker `geapacommanddevpilotboardconsequences`: revisão **`geapacommanddevpilotboardconsequences-00017-qug`** (construída a partir de `d57597e5` `#96`).
- **Portal Hosting & Firestore Rules DEV (Informação Reportada — `PLANO-CONSOLIDADO-PUBLICACAO-REGULARIZACAO-PROD-GEAPA.md`):**
  - Portal Hosting DEV: Version ID **`469dc5f423a2f0c9`**, `releaseId=e96bbc9fd531` (código `89b5a12e`, `editorial=2026.12.14.1`).
  - Rules DEV: ruleset `0e024539-2167-4b68-b401-97d5f5cfe6d8` com leitura anônima `GET publicInstitutional/current` comprovada em `HTTP 200`.
  - Homologação pós-PR `#98`: paridade estrutural `14+4` aprovada em Chrome DEV (`allPassed: true`, `consoleErrorCount: 0`, `restoreVerified: true`).

### Ambiente PROD (`portal-geapa`) — Publicado Etapa 2B–2D + Cenário B (`GEAPA-DATA-PRIVACY-2BCD-PROD-20261215`)
- **Cloud Run / Functions (Verificação Direta):**
  - API `geapacommand`: revisão **`geapacommand-00073-saf`** (build `b019479239c1-prod`, paridade `65/65` ZIP).
  - Worker `geapacommandboardconsequences`: revisão **`geapacommandboardconsequences-00015-kes`** (build `b019479239c1-prod`, `BOARD` + `NORM` habilitados, Scheduler `ENABLED`).
- **Portal Hosting & Firestore Rules PROD (Verificação Direta):**
  - Portal Hosting PROD: `versionId=e1d7d01823fc2beb`, `release=1797355925294000`, `releaseId=e5aa8cfc9196` (`editorial=2026.12.14.1`, build `09c04ca3` / código `89b5a12e`; usar sempre `versionId` para eventual rollback de Hosting).
  - Rules PROD: `projects/portal-geapa/rulesets/1ca23356-4b70-401b-9b0a-ffcdfdb372c2` (`composedSha256=11682dd59ae8eb3d1326b0014f00c315e137ee963c8da6be008d66870013eda4`); `GET publicInstitutional/current` anônimo em `HTTP 200` (sanitizado, sem WhatsApp) e listagem/privados em `HTTP 403`.
- **Dados, Configurações e Políticas PROD (Verificação Direta):**
  - Códigos institucionais (`102/102`, faixa até `GEAPA-000104`), migração nominal consolidada (`102/102`), incorporação institucional Grupo B (`1c414ce7...`, op `b9182a0bef7f8488554d2d31b3ef0764`, 5 documentos) e regularização histórica **Cenário B (`6805906d...`, audit `1ea32d631a2ff727ec065469b49978ce`, `91/102` perfis, `242` ocorrências, `85` telefones em `HISTORICAL_UNCONFIRMED`, `101/101 v2`)** + reparos versionados via PR `#99` (`audit b8d4e6e457306d4de3896c111963cb24`, `102/102 memberCurrentStates.technicalAccount`) e PR `#101` (`audit a416294bc9ca8c78110a938b61fdc491`, `102/102 portalAccessStatus updatedAt==asOf`) aplicados e verificados sem dados sintéticos.
  - Consulta cadastral privada (`PEOPLE_CADASTRAL_READ` / `Lote C` / `cpfReveal`) **deliberadamente desativada em PROD** (`cadastralRouteEnabledInPrc: false`, `cadastralPoliciesCount: 0`) e notificações mantidas em **`DRY_RUN`**.
  - Manifesto OpConfig 9 docs (`29415f0d...`, audit `809ace00255e204f857ba48ab313e8d1`) aplicado com validação semântica aprovada, mantendo `portal.policyIds` em `14 <= 16` e as 4 políticas `PROD_INST_REG_*` exclusivamente em `institutionalRegistryControl/current` (`4 <= 16`). O teto estrutural `s.policyIds.length <= 16` em `members/98_member_portal_prepare.gs` continua ativo e aberto (`CONFL-04`) para futuras expansões (`CAMP-08` / `Lote C`). Downgrade direto de API/Worker para `e720d96b` é PROIBIDO após as escritas `v2`/2B–2D.

---

## 3. Divergências e Pré-requisitos Remanescentes

1. **Delta `main`/DEV vs PROD (`Etapa 2B–2D` + `Grupo B` + `Cenário B`):** Publicados e verificados em PROD sob `GEAPA-DATA-PRIVACY-2BCD-PROD-20261215`. Frentes de privacidade LGPD (`DEC-SIS-08/11/18`) e Lote C cadastral permanecem em etapas próprias.
2. **Bloqueador estrutural persistente (`<= 16` políticas):** a trava `s.policyIds.length <= 16` em `members/98_member_portal_prepare.gs` não foi removida; refatoração planejada para `CAMP-08`.
3. **Diferenças operacionais residuais:** `paired-portal-fixture.json` no Core desatualizado (`48714e7`), custódia do Regimento em DEV reportada em `20260514` (vs `20261126` em PROD) e divergência de flags/Scheduler entre workers DEV e PROD.
4. **Campanha publicada em PROD (`geapa-core#132` / `geapa-portal#123`, `2026-12-25` — encerrada e verificada):**
   - Merges: Core `main` `d7e10f31f7e5` (`verify` + `verify-governance` aprovados) e Portal `main` `17830a0daee6` (`verify` aprovado).
   - Artefatos publicados em PROD: `geapaCommand` (`geapacommand-00076-jop`), `geapaCommandBoardConsequences` (`geapacommandboardconsequences-00017-xoc`, `GEAPA_BOARD_AUTOMATION_ENABLED=true`, `GEAPA_NORM_AUTOMATION_ENABLED=true`, `GEAPA_MINUTE_AUTOMATION_ENABLED=true`) e Portal Hosting `102eb0b5dbb3` (`editorial=2026.12.25.1`).
   - Regularização de autorizações via CAS transacional: `PROD_MINUTES_V1_DIRETOR_EXTENSAO` (rev. 2) e `PROD_BOARD_DIRETOR_EXTENSAO` (rev. 2) renovadas até `2027-05-19T04:00:00Z` preservando integralmente as competências e máscaras originais (`DIRETOR_ADMINISTRATIVO` mantida em `2027-03-02T04:00:00Z`, registrada como melhoria futura independente de monitoramento preventivo em `PEND-13`).
   - Ativação prospectiva do prazo de ciência: `ATAS_PRAZO_CIENCIA_AUSENTES_HORAS = 72` (`DIRECT`, rev. 1, editável por `PRESIDENTE` e `DIRETOR_ADMINISTRATIVO`), `institutionalGovernanceControl/current` rev. 7 / epoch 6 (`minutesAbsentAckAutoArchiveEnabled: true`, `PERMANENT`), `institutionalMinuteAutomationControl/current` rev. 1 (`CF_GEN2_PROD_V1`, `expiresAt: 2027-05-19T04:00:00Z`).
   - Verificação espontânea do Cloud Scheduler em PROD (`2026-12-25T18:45:03Z`): `MINUTE_AUTOMATIC_ARCHIVE_CYCLE` (`checked: 0`, `blocked: []`), `BOARD_AUTOMATIC_CYCLE` e `NORM_AUTOMATIC_PUBLICATION_CYCLE` saudáveis e sem erros. `ATA_DIR-2026-005` e `ATA_DIR-2026-006` permanecem intactas sob o fluxo histórico manual (`IN_REVIEW`, `contentRevision: 2`, `ackDeadline: null`, `6` manifestações, sem manifestação artificial em nome do titular da Diretoria de Extensão).
5. **Andamento em código (`CAMP-08` · Onda 2C.1-A, `2026-12-27`, sem deploy nesta revisão):**
   - PR `#146` (validação estrita de matrícula regular e binding de titular) integrado em `geapa-core` `main` (`62b59c7464d9e58ca6cf063a6c720e2f24c391b4`).
   - PR `#147` (catálogo em 2 camadas, controle setorial de diretório em `LEGACY` default, `COMPARE` no caminho real, blindagens fail-closed em `act-readers.cjs` e `policyIdsByRole`, filtro de funções canceladas `v3`/`v4` no histórico mínimo e interface `v14` sem comandos live) em integração — nenhum deploy de DEV/PROD nem ativação `SECTORAL` foi realizado nesta revisão.
