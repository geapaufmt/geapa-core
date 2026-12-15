# Estado Operacional do Ecossistema GEAPA

**Campanha:** `GEAPA-SYSTEM-CONVERGENCE-2026` · **Data de verificação:** `2026-12-15`  
**Regra de evidência:** Separação explícita entre **Verificação Direta** (comandos em Git, GitHub, Cloud Run e HTTP) e **Informação Reportada** por entregáveis de campanhas ativas. Nenhuma alteração em DEV ou PROD foi executada nesta missão.

---

## 1. Repositórios Oficiais (`main` em `2026-12-15` — Verificação Direta)

- **`geapaufmt/geapa-core`:** `b019479239c19c0560104e885fdc330dfd5a8282` (`origin/main` após PR `#98`, `272` fontes `.gs`; runtime `.gs`/`src/*.cjs` igual a `d57597e5` `#96`). *(Nota: o clone principal local mantém 4 commits anteriores locais à frente de `origin/main` preservados sem sobrescrita).*
  - Integrações pós-Missão 01: PR `#93` (Grupo B + applier CAS), PR `#94` (fallback vazio em incorporação), PR `#95` (`demographicsAccess`), PR `#96` (`d57597e5` — composição de regras `publicInstitutional`, trava PROD em incorporação, applier consolidado com upgrade `v1->v2` e teste de rollback contra `e720d96b`) e PR `#98` (`b0194792` — validação semântica pré-aplicação de OpConfig e trava `16/48` caracteres).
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

### Ambiente PROD (`portal-geapa`) — Intocado (`prodWritesPerformed: 0` desde 14/12)
- **Cloud Run / Functions:** *(Informação Reportada / Verificada na janela Etapa 2A; conta local `geapadev` sem leitura direta `run.services.get` em `portal-geapa`)*
  - API `geapacommand`: revisão **`geapacommand-00072-wox`** (`2026-12-14T02:47:17Z`, build `e720d96b8330` — Etapa 2A).
  - Worker `geapacommandboardconsequences`: revisão **`geapacommandboardconsequences-00014-vuj`** (`2026-12-14T02:48:07Z`, `BOARD` + `NORM` habilitados, Scheduler `ENABLED`).
- **Portal Hosting PROD:** `versionId=6c5f08f980e7e42a` (`releaseId=a6fbed4485e9`, `editorial=2026.12.12.1`, build `d183ff0bc722` — Etapa 2A; usar sempre `versionId` para eventual rollback de Hosting).
- **Dados e Políticas PROD:**
  - *(Informação Reportada — `MATRIZ-CONVERGENCIA-IDENTIDADE-CADASTROS-V1-GEAPA.md` e `Core PR #88`)* Códigos institucionais (`102/102`, faixa até `GEAPA-000104`) e migração nominal consolidada (`102/102` após deliberação dos 4 casos em `DEC-SIS-04`) constam como ativos e encerrados em PROD.
  - *(Informação Reportada — `PENDENCIAS-MATERIAIS-DECISAO-ETAPA-2BCD-GEAPA.md` e `PLANO-CONSOLIDADO-PUBLICACAO-REGULARIZACAO-PROD-GEAPA.md`)* Consulta cadastral privada (`PEOPLE_CADASTRAL_READ` / `Lote C` / `cpfReveal`) **deliberadamente desativada em PROD** (`cadastralRouteEnabledInPrc: false`, `cadastralPoliciesCount: 0`, `prodWritesPerformed: 0`).
  - *(Verificação Direta — `origin/main:members/98_member_portal_prepare.gs:8`; e Informação Reportada — `PLANO-CONSOLIDADO`)* O limite estrutural `s.policyIds.length <= 16` **continua ativo em `members/98_member_portal_prepare.gs`**. O manifesto operacional anterior de 10 docs (`4279cee5...`, que elevava `portal.policyIds` de `14 -> 18` e excedia `48` chars em 2 IDs) foi expressamente invalidado pelo PR `#98` em favor do manifesto de 9 docs (`29415f0d...`, `casConflict: 0`), mantendo `portal.policyIds` intocado em `14 <= 16` e vinculando as 4 políticas `PROD_INST_REG_*` exclusivamente a `institutionalRegistryControl/current` (`4 <= 16`). O teto `<= 16` permanece como bloqueador crítico aberto para futuras expansões (`CAMP-08` / `Lote C`).
  - *(Informação Reportada — `PLANO-CONSOLIDADO` e `Core PR #96`)* **Regularização histórica Cenário B (`6805906d...`):** aprovado funcionalmente (`DEC-SIS-19`, `91/102` perfis, `242` ocorrências, `85` `PHONE_E164` em `HISTORICAL_UNCONFIRMED`, `--dry-run casConflict: 0`, promoção legada `v1 -> v2` validada e plano de recuperação proibindo downgrade direto para `e720d96b` após a primeira escrita de campo novo). Aguarda exclusivamente o portão único operacional PROD.

---

## 3. Divergências e Pré-requisitos Atuais para PROD

1. **Delta `main`/DEV vs PROD (`Etapa 2B–2D` + `Grupo B`):** `b0194792` / `09c04ca3` (`89b5a12e`) têm todos os pré-requisitos técnicos resolvidos e homologados em DEV; aguardam **exclusivamente autorização explícita no portão único PROD** (`Rules 11682dd5...`, `OpConfig 29415f0d...`, `Incorp. 1c414ce7...` e `Cenário B 6805906d...`).
2. **Bloqueador estrutural persistente (`<= 16` políticas):** a trava `s.policyIds.length <= 16` em `members/98_member_portal_prepare.gs` não foi removida; não assumir resolução antes de entrega específica de `CAMP-08`.
3. **Diferenças operacionais residuais:** `paired-portal-fixture.json` no Core desatualizado (`48714e7`), custódia do Regimento em DEV reportada em `20260514` (vs `20261126` em PROD) e divergência de flags/Scheduler entre workers DEV e PROD.
