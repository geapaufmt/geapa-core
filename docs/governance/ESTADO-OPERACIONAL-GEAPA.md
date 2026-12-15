# Estado Operacional do Ecossistema GEAPA

**Campanha:** `GEAPA-SYSTEM-CONVERGENCE-2026` · **Data de verificação:** `2026-12-15`  
**Regra de evidência:** Separação explícita entre **Verificação Direta** (comandos em Git, GitHub, Cloud Run e HTTP) e **Informação Reportada** por entregáveis de campanhas ativas. Nenhuma alteração em DEV ou PROD foi executada nesta missão.

---

## 1. Repositórios Oficiais (`main` em `2026-12-15` — Verificação Direta)

- **`geapaufmt/geapa-core`:** `048aee278c3e8c18f1c57b320172c66783e1172a` (`main` e `origin/main` sincronizados, `CLEAN`, `0` PRs abertos, `272` fontes `.gs` listadas em `backend/functions-node/core-sources.json`).
  - Integrações recentes pós-Missão 01: PR `#93` (`2026-12-14T22:47Z`, Grupo B + applier CAS), PR `#94` (`2026-12-15T00:00Z`, fallback vazio em incorporação), PR `#95` (`2026-12-15T00:48Z`, `demographicsAccess` top-level).
  - `backend/functions-node/config/paired-portal-fixture.json` permanece apontando para `48714e72137cec72dae52b12824cd76593467e6a` (registrado como pendência `PEND-08`).
- **`geapaufmt/geapa-portal`:** `89b5a12e2f97f847f053ab2e4ddd83e46f122e09` (`main` e `origin/main` sincronizados, `CLEAN`, `1` Draft PR legado `#27` aberto, `1` stash local `stash@{0}`, `public/changelog.json` em `currentEditorialId: "2026.12.14.1"`).
  - Integrações recentes pós-Missão 01: PR `#96` (`2026-12-14T22:48Z`, fechamento Grupo B + UI 2B–2D), PR `#97` (`2026-12-14T23:30Z`, admissão pública de `#/contato`), PR `#98` (escape de hífen no atributo HTML `pattern` para modo RegExp `v`).

---

## 2. Ambientes Live: DEV vs PROD (`2026-12-15`)

As tabelas comparativas atualizadas constam em [`derived/RESUMO-CONVERGENCIA-DERIVADO.md`](./derived/RESUMO-CONVERGENCIA-DERIVADO.md) (`BASE-01` a `BASE-09`). Destaques operacionais:

### Ambiente DEV (`geapa-convergencia-dev`)
- **Cloud Run / Functions (Verificação Direta `gcloud`):**
  - API `geapacommanddevpilot`: revisão **`geapacommanddevpilot-00226-kam`** (`2026-12-15T00:50:12Z`), construída a partir de `048aee278c3e` (`65/65` paridades reportadas).
  - Worker `geapacommanddevpilotboardconsequences`: revisão **`geapacommanddevpilotboardconsequences-00016-duk`** (`2026-12-15T00:50:43Z`), ainda sem `GEAPA_NORM_AUTOMATION_ENABLED` e com Scheduler `geapa-board-extraordinary-dev` em `PAUSED`.
- **Portal Hosting DEV (Verificação Direta HTTP):** `release=9dc91574162f`, `editorial=2026.12.14.1` (`202` assets verificados segundo relatório de homologação).
- **Homologação e Incorporação em DEV (Informação Reportada — `RELATORIO-HOMOLOGACAO-COMPLEMENTAR-ETAPA-2BCD-GEAPA.md`):**
  - Homologação complementar em Chrome real contra DEV (`2026-12-15T01:12:39Z`): `6/6` cenários aprovados (`allPassed: true`, `restoreVerified: true`, `pageErrors: []`, 1 aviso de console não bloqueante de regex HTML `[A-Za-z0-9_-]+`).
  - Incorporação institucional aplicada em DEV (`noop: true` no preview posterior).
  - **Pendência explícita de segurança:** `publicInstitutionalRuleDeployedOnDev: false`, pois `scripts/compose-editorial-rules.cjs` ainda não compõe `match /publicInstitutional/{id}`.

### Ambiente PROD (`portal-geapa`) — Intocado (`prodWritesPerformed: 0` desde 14/12)
- **Cloud Run / Functions (Verificação Direta `gcloud`):**
  - API `geapacommand`: revisão **`geapacommand-00072-wox`** (`2026-12-14T02:47:17Z`, build `e720d96b8330` — Etapa 2A).
  - Worker `geapacommandboardconsequences`: revisão **`geapacommandboardconsequences-00014-vuj`** (`2026-12-14T02:48:07Z`, `BOARD` + `NORM` habilitados, Scheduler `ENABLED`).
- **Portal Hosting PROD (Verificação Direta HTTP):** `release=a6fbed4485e9`, `editorial=2026.12.12.1` (build `d183ff0bc722` — Etapa 2A).
- **Dados e Políticas PROD:**
  - *(Verificação Direta — `gcloud run` + HTTP PROD; e Informação Reportada — `MATRIZ-CONVERGENCIA-IDENTIDADE-CADASTROS-V1-GEAPA.md`, `Core PR #88`)* Códigos institucionais (`102/102`, faixa até `GEAPA-000104`) e migração nominal consolidada (`102/102` após deliberação dos 4 casos em `DEC-SIS-04`) constam como ativos e encerrados em PROD.
  - *(Informação Reportada — `RELATORIO-HOMOLOGACAO-COMPLEMENTAR-ETAPA-2BCD-GEAPA.md` e `PENDENCIAS-MATERIAIS-DECISAO-ETAPA-2BCD-GEAPA.md`)* Consulta cadastral privada (`PEOPLE_CADASTRAL_READ` / `Lote C` / `cpfReveal`) **deliberadamente desativada em PROD** (`cadastralRouteEnabledInPrc: false`, `cadastralPoliciesCount: 0`, `prodWritesPerformed: 0`).
  - *(Informação Reportada — `RELATORIO-ETAPA-1-COMPETENCIAS-DELEGACOES-GEAPA.md` e `members/98_member_portal_prepare.gs`)* Teto `memberOperationalConfig/portal.policyIds`: `14/16` ocupados (atinge `16/16` caso `Lote C` seja ativado sem refatoração do limite).
  - *(Informação Reportada — `SUMARIO-MANIFESTOS-HISTORICOS-CATEGORIA-VINCULO-GEAPA.md`)* **6 Manifestos históricos `--dry-run` PROD:** `casConflict: 0` em todos os 6 (`COURSE_RGA`: `apply 46`; `ENTRY_SEMESTER`: `apply 49`; `BIRTHPLACE_IBGE`: `apply 36`; `LATTES_URL`: `apply 6`; `ACADEMIC_HISTORY`: `apply 20`; `PHONE_E164`: `apply 85` pendente decisão `DEC-SIS-19`).

---

## 3. Divergências e Pré-requisitos Atuais para PROD

1. **Delta `main`/DEV vs PROD (`Etapa 2B–2D` + `Grupo B`):** `048aee27` / `8163cd56` estão em DEV, e `89b5a12e` (`#98`) já está em `main` do Portal; o pacote consolidado aguarda autorização de promoção em PROD.
2. **Pré-requisitos técnicos obrigatórios antes da promoção Grupo B em PROD:**
   - Compor `match /publicInstitutional/{id}` em `scripts/compose-editorial-rules.cjs` (com testes de emulador e revisão de segurança).
   - Adicionar trava formal de autorização PROD em `scripts/incorporate-institutional-identity.cjs` (atualmente restrito a `geapa-convergencia-dev` e emulador).
3. **Diferenças operacionais residuais:** `paired-portal-fixture.json` no Core desatualizado (`48714e7`), custódia do Regimento em DEV reportada em `20260514` (vs `20261126` em PROD) e ausência de `GEAPA_NORM_AUTOMATION_ENABLED` no worker DEV.
