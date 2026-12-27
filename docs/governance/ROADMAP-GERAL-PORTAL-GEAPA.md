# Roadmap Geral e Mapa de Dependências e Conflitos — Portal GEAPA

**Campanha:** `GEAPA-SYSTEM-CONVERGENCE-2026` · **Atualização:** `2026-12-15`  
**Fonte estruturada:** [`convergence-registry.json`](./convergence-registry.json) · **Totais derivados:** [`derived/RESUMO-CONVERGENCIA-DERIVADO.md`](./derived/RESUMO-CONVERGENCIA-DERIVADO.md)

---

## 1. Diretrizes de Organização

1. **Dependências obrigatórias vs preferências de organização:** apenas bloqueios técnicos, contratuais, operacionais ou normativos impõem sequência estrita; frentes sem acoplamento material podem evoluir em paralelo.
2. **Sem prazos arbitrários:** o sequenciamento expressa prioridades, dependências reais e risco relativo, sem cronogramas artificiais.
3. **Separação normativa explícita:** melhorias operacionais de RH e frequência compatíveis com as normas vigentes (`FUNC-F04`) e a reestruturação pontual de modelos/parâmetros de atividades (`FUNC-E07`) **não ficam bloqueadas** pelas minutas não aprovadas (`NC 01/2025 Minuta Revisada` e `NC 02/2026`).
4. **Identidade institucional convergida como autoridade única:** Grupos A e B foram convergidos em `main` e homologados em DEV (`CAMP-07`, PRs `#91–#95` Core / `#93–#97` Portal); futuras integrações de Comunicações V2 devem adaptar-se ao contrato `institutional-identity-v1` vigente (`DEC-SIS-20`).

---

## 2. Mapa de Dependências

As 13 dependências formais (`DEP-01` a `DEP-13`) estão estruturadas com tipo (`dependencyType`) e grau (`MANDATORY`, `DESIRABLE`, `INTEGRATION_ONLY`, `NONE`, `UNVERIFIED`) em [`convergence-registry.json`](./convergence-registry.json).

```mermaid
flowchart TD
  O0["Onda 0: Governança, Custódia e Higiene Base"] --> PREPROD["PR pré-PROD: compose-editorial-rules + trava PROD incorporação"]
  PREPROD --> P2BCD["Onda 1: Promoção Etapa 2B-2D + Grupo B em PROD"]
  P2BCD --> H14["Lotes H1-H4 (após DEC-SIS-19)"]
  P2BCD --> DEC08["Deliberação DEC-SIS-08 (Consulta Cadastral)"]
  DEC08 --> LOTEC["Ativação Lote C (consome policyIds 16/16)"]
  P2BCD --> LGPDFE["Frentes B-res, D e E (após DEC-SIS-11/18)"]

  TETO["Remoção/Expansão do teto policyIds <= 16"] --> COMP["Onda 2: Competências e Delegações (Etapa 2/3)"]
  DELIBD["Deliberação D-01..D-17"] --> COMP
  LOTEC -. "Esgota teto atual se não expandido" .-> TETO

  COMP --> VP["Comando OP-085 (Substituição Presidencial)"]
  DELIBM["Deliberação M1-M7 + Fix M03 + DS V2"] --> MAND["Onda 2: Mandatos (Regime v4 + DIV-19)"]
  COMP <--> |"Compartilham 211/213/108/189/66"| MAND
  MAND --> TRANS["Executor Transacional Transição 2026-2027 (antes de mai/2027)"]

  P2BCD --> COMV2["Onda 4: Comunicações V2 (adaptada a institutional-identity-v1)"]
  COMP --> COMV2
  INBOX["Saneamento Inboxes V1 (SCOPE_TOO_LARGE)"] --> COMV2

  ACTVIG["Onda 3A (Paralela): Melhorias RH/Freq Vigentes (FUNC-F04) + Atividades Pontual (FUNC-E07)"]
  NC01AP["Aprovação Formal NC 01/2025 Revisada + D-06"] --> NC01["Onda 3B (Condicionada): Fluxo Excesso/Recurso (CAMP-12)"]
  COMP --> NC01
```

### Caminho Crítico e Paralelismo Seguro
- **Trilha Crítica 1 (Fechamento Cadastral PROD):** Pré-requisitos técnicos resolvidos em `PR #96` e `PR #98` → Autorização de portão único PROD (`b0194792` / `09c04ca3`, Rules `11682dd5...`, OpConfig `29415f0d...`, Incorp. `1c414ce7...`) → Execução do **Cenário B aprovado (`DEC-SIS-19`, `6805906d...`)** → Frentes B-residual, D e E.
- **Trilha Crítica 2 (Governança de Acesso e Mandatos):** Deliberações `D-01..D-17` + `M1–M7` + remoção do bloqueador estrutural persistente `policyIds <= 16` em `members/98_member_portal_prepare.gs` → Execução coordenada de `CAMP-08` (Competências/Delegações + `OP-085`) e `CAMP-11` (Mandatos v4 + `M03` + `DIV-19`) → Executor transacional de transição `2026–2027` antes de maio/2027.
- **Trilha Crítica 3 (Comunicações V2 e Gestão Documental/Rodapés):** Conclusão da Trilha 1 (identidade em PROD) + Trilha 2 (competências) + saneamento dos `8+` inboxes V1 (`SCOPE_TOO_LARGE`) + provedor real de e-mail para `CAMP-10`; em paralelo/Onda 4, deliberação técnica `DEC-SIS-22` para `FUNC-G05` (Gestão Documental em 4 subabas) e `FUNC-B06` (Rodapés público e autenticado).
- **Paralelismo Seguro:**
  - Enquanto `CAMP-07` fecha pendências pré-PROD e deliberações LGPD, a Diretoria pode deliberar `D-01..D-17` e `M1–M7`.
  - Melhorias operacionais de RH/Frequência compatíveis com normas vigentes (`FUNC-F04`) e reestruturação pontual de modelos/parâmetros de atividades (`FUNC-E07`) podem prosseguir **sem aguardar** a aprovação das minutas de `NC 01/2025` revisada ou `NC 02/2026`.
  - Higiene técnica (`paired-portal-fixture.json`, custódia DEV do Regimento `20261126`, `SF-002-R01`, ajuste menor de regex HTML) independe das frentes maiores.

---

## 3. Mapa de Conflitos (`CONFL-01` a `CONFL-07`)

| ID | Campanhas | Natureza e Situação (`2026-12-15`) | Ordem / Mitigação Requerida |
|---|---|---|---|
| `CONFL-01` | `CAMP-07` (`main`) ↔ `CAMP-10` (Comunicações V2) | **MEDIUM / `RESOLVED_IN_DIRECTIVE`:** Grupo B já está integrado com `institutional-identity-v1`. Comunicações V2 deve adaptar-se ao contrato canônico vigente (`DEC-SIS-20`), sem criar segunda autoridade. | Adaptar `CAMP-10` durante reconciliação na Onda 4. |
| `CONFL-02` | `CAMP-09` (branch antiga) ↔ `CAMP-07` (`main`) | **LOW / `RESOLVED_IN_DIRECTIVE`:** Grupos A e B integralmente convergidos em `main` (`#91–#95` Core, `#93–#97` Portal). | Não mesclar branch antiga (`SUPERSEDED`). |
| `CONFL-03` | `CAMP-08` (Competências) ↔ `CAMP-11` (Mandatos) | **HIGH / `OPEN`:** Compartilham `211_board_procedures.gs`, `213_board_extraordinary.gs` (`DIV-19`), `108_member_board_effects.gs`, `189_board_competencies.gs`, `66_member_contracts.gs` e `OP-085`. | Deliberar `D-01..D-17` e `M1–M7` juntos; integrar coordenadamente na Onda 2. |
| `CONFL-04` | `CAMP-06/07` (`Lote C`) ↔ `CAMP-08` | **HIGH / `OPEN`:** PR `#98` invalidou o manifesto de 18 políticas (`4279cee5...`) mantendo `portal.policyIds` em `14/16` no OpConfig (`29415f0d...`), porém o teto rígido `<= 16` em `members/98_member_portal_prepare.gs` **continua ativo**. | Expandir/substituir o teto `<= 16` em `98_member_portal_prepare.gs` na Etapa 2 de `CAMP-08`. |
| `CONFL-05` | `CAMP-11` (Mandatos) ↔ Portal `main` | **CRITICAL / `OPEN`:** Defeitos bloqueantes `M03` (`dtos.mjs` rejeita `safe-member-function-v14`, `m12-dtos.mjs` quebra `scopeKey: null` de conselheiros), colisão de prefixo `215_` e pré-DS V2. | Corrigir `M03`, prefixo `215_` e UI em DS V2 antes de integrar. |
| `CONFL-06` | `CAMP-12` (`NC 01` local) ↔ `main` + `CAMP-08` (`D-06`) | **HIGH / `OPEN`:** Implementa minuta revisada sem vigência, pendente `F3` (impedimento votante) e `D-06`. | Manter isolada até aprovação formal da minuta; `FUNC-F04` segue livre. |
| `CONFL-07` | `CAMP-10` (Comunicações V2) ↔ Notificações V1 | **MEDIUM / `OPEN`:** `8+` inboxes legados atingem `SCOPE_TOO_LARGE` e há alto drift de `navigation.mjs`, `config/assets.json` e DS V2. | Migrar inboxes legados e atualizar para DS V2 na Onda 4. |

---

## 4. Roadmap Revisado (Ondas 0 a 5)

```mermaid
flowchart LR
  W0["Onda 0: Governança, Custódia e Higiene Base"] --> W1["Onda 1: Fechamento Cadastral/Identidade PROD + LGPD"]
  W1 --> W2["Onda 2: Competências/Delegações + Mandatos e Transição 2026-2027"]
  W0 --> W3A["Onda 3A: RH/Freq Vigente (FUNC-F04) + Atividades Pontual (FUNC-E07)"]
  W2 --> W3B["Onda 3B: Regras Condicionadas (NC 01/NC 02 se aprovadas)"]
  W1 --> W4["Onda 4: Comunicações V2 (sobre Identity V1) + Escala"]
  W2 --> W4
  W3B --> W5["Onda 5: Expansões Institucionais e Acadêmicas"]
  W4 --> W5
```

1. **Onda 0 — Institucionalização Documental, Custódia e Higiene Base (`P0`):** conclusão da Missão 02 (Portal `#99` mesclado; Core `#97` em integração final), validação de recuperabilidade dos 8 bundles, alinhamento futuro de `paired-portal-fixture.json`, custódia do Regimento em DEV (`20261126`) e correção `SF-002-R01`.
2. **Onda 1 — Fechamento Cadastral e Identidade em PROD + Privacidade (`P0`):** pré-requisitos técnicos já integrados (`#96`/`#98` Core e `#98` Portal); resta autorização no portão único PROD para publicação de `b0194792` / `09c04ca3`, execução do **Cenário B aprovado (`DEC-SIS-19`, `6805906d...`)**, deliberações `DEC-SIS-08`/`11`/`18` e Frentes B-residual, D e E.
3. **Onda 2 — Governança de Acesso e Adequação Regimental de Mandatos (`P1`):** remoção obrigatória do bloqueador estrutural `policyIds <= 16` em `members/98_member_portal_prepare.gs`; execução coordenada de `CAMP-08` (Onda 2C.1-A em código via Core PR `#146` integrado em `62b59c7` e PR `#147` em integração sob `LEGACY` default, sem ativação `SECTORAL` nem delegações live; demais ondas `2C.1-B+` / `OP-085` aguardam deliberação `D-01..D-17`) e `CAMP-11` (`M03`, `DIV-19`, Regime v4, DS V2, executor transacional de transição `2026–2027` antes de maio/2027).
4. **Onda 3 — Evoluções de Atividades, RH e Frequência (`P2`):**
   - *Trilha 3A (paralelizável, sem espera normativa):* melhorias operacionais de RH/frequência compatíveis com normas vigentes (`FUNC-F04`) e reestruturação pontual de modelos e parâmetros de atividades (`FUNC-E07`).
   - *Trilha 3B (condicionada):* reconciliação de `CAMP-12` (`NC 01/2025` revisada) e adequações à `NC 02/2026` somente se formalmente aprovadas.
5. **Onda 4 — Serviços Administrativos Transversais (`P2`):** reconciliação de `Central de Comunicações V2` adaptada a `institutional-identity-v1` (`DEC-SIS-20`), migração dos `8+` inboxes `SCOPE_TOO_LARGE`, provedor real, `#/app/preferencias`, backlog (`A2.1`, `A2.2`, `B2`, paginação) e nova frente de **Gestão Documental Institucional (`FUNC-G05`) e Rodapés (`FUNC-B06`)** após deliberação técnica `DEC-SIS-22`.
6. **Onda 5 — Expansões Institucionais e Acadêmicas (`P3`):** Certificação (`#/app/certificados`), Estatísticas/Relatórios, Finanças, Tarefas, Eleições, Coordenação Acadêmica, Professores/Colaboradores, **Relacionamento com Egressos (GitHub Issue #112)**, Ensino de Idiomas e páginas públicas futuras.
