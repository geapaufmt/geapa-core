# Relatório de Encerramento — Missão 02 (`GEAPA-SYSTEM-CONVERGENCE-2026`)

**Campanha:** `GEAPA-SYSTEM-CONVERGENCE-2026` · **Missão 02 — Institucionalização da Governança Técnica e Documental**  
**Data:** `2026-12-15`

---

## 1. Objetivo e Limites Respeitados

Transformar o diagnóstico da Missão 01 em infraestrutura permanente, versionável, automatizável e consultável nos repositórios oficiais `geapaufmt/geapa-core` e `geapaufmt/geapa-portal`, sem criar domínio operacional novo, sem alterar regras de negócio/permissões, sem modificar DEV ou PROD e preservando integralmente os entregáveis originais da Missão 01, as campanhas ativas (`GEAPA-DATA-PRIVACY-2026` e `GEAPA-COMPETENCIAS-DELEGACOES-2026`) e todas as branches/worktrees existentes.

---

## 2. Atualizações Materiais Incorporadas (`2026-12-15`)

1. **Baselines oficiais atualizadas:** `geapa-core` `048aee278c3e8c18f1c57b320172c66783e1172a` (`#93–#95`), `geapa-portal` `89b5a12e2f97f847f053ab2e4ddd83e46f122e09` (`#96–#98`), DEV em `geapacommanddevpilot-00226-kam` / `00016-duk` / Hosting `9dc91574162f` (homologação complementar `6/6` em `2026-12-15T01:12Z`) e PROD intocado em `geapacommand-00072-wox` / Hosting `a6fbed4485e9`.
2. **Consolidação nominal encerrada (`DEC-SIS-04`):** atualizada para `APPROVED` e encerrada (4 casos deliberados pelo responsável; `102/102` aplicados em PROD), mantendo `preferredName` legado separado em `DEC-SIS-10` / `FUNC-A09`.
3. **Convergência de Identidade Institucional (`CAMP-07`, `CAMP-09`, `FUNC-B02`):** Grupos A e B integralmente convergidos em `main`; `CAMP-09` reclassificada para `SUPERSEDED`; `FUNC-B02` atualizada para `DEV_VALIDATED` (`enabledInProd: false`, com bloqueadores explícitos de `compose-editorial-rules.cjs`, trava PROD de `incorporate-institutional-identity.cjs` e publicação PROD).
4. **Comunicações V2 (`CONFL-01`, `DEC-SIS-20`):** `CONFL-01` reclassificado para `MEDIUM / RESOLVED_IN_DIRECTIVE`, estabelecendo `institutionalIdentity/current` (`institutional-identity-v1`) como autoridade canônica única à qual Comunicações V2 deverá adaptar-se.
5. **Consulta Cadastral Privada (`DEC-SIS-08`):** preservada desativada em PROD, decomposta em 5 dimensões explícitas sem presumir autorização prévia vinculante da UFMT/DPO.
6. **Campanhas Futuras (`FUNC-F04`, `FUNC-E07`):** melhorias de RH/frequência compatíveis com normas vigentes (`FUNC-F04`) e reestruturação pontual de modelos/parâmetros de atividades (`FUNC-E07`) explicitamente desacopladas das minutas pendentes (`NC 01/2025 revisada` / `NC 02/2026`).

---

## 3. Infraestrutura Entregue e Validações

- **Schema & Registro Canônico (Core):** `docs/governance/convergence-registry.schema.json` (`v2.0.0`) e `docs/governance/convergence-registry.json` (enums reconciliados, sem `PARTIALLY_OPERATIONAL`/`PARCIAL`/`N/A`, 7 eixos estruturados e zero caminhos absolutos ou PII).
- **Automação & CI leve (Core):** `scripts/governance/generate-convergence-artifacts.cjs` (gera `docs/governance/derived/RESUMO-CONVERGENCIA-DERIVADO.md` e `MATRIZ-CONVERGENCIA-GEAPA.xlsx` sob demanda), `scripts/governance/verify-convergence.cjs` (validação completa em 10 frentes) e `.github/workflows/governance-docs.yml` (execução restrita a alterações de governança).
- **Documentação permanente e ponteiro Portal:** `docs/governance/*` no Core + `docs/CONVERGENCE-GOVERNANCE.md` no Portal + ajustes pontuais em `AGENTS.md` de ambos os repositórios.
- **Custódia verificada local:** `8` Git bundles das 4 frentes locais prioritárias (`Comunicações V2`, `Mandatos`, `RH/Frequência NC 01` e `RH Excess` com 0 arquivos exclusivos frente a `NC 01`) gerados e validados com `git bundle verify` em armazenamento local protegido fora do Git.
- **Revisão independente Codex (Missão 02):** conduzida em modo somente leitura por blocos (**Bloco A** e **Bloco B**) com duas revalidações subsequentes, resultando no parecer final **`APROVADO_COM_RESSALVAS`** (ressalva de Node local `v24.19.0`, coberta em Node 22 pelo GitHub Actions). Posteriormente, o *Codex PR Review* em GitHub (`PRRT_kwDORVlbw87Ec3Gc`) recomendou substituir invariantes rígidas de snapshot em `verify-convergence.cjs` por invariantes estruturais e de transição rastreável — recomendação incorporada antes do encerramento oficial.
- **Integração oficial e atualização incremental de encerramento:**
  - `geapaufmt/geapa-portal` PR `#99` integrado em `main` (`09c04ca3985179ed6130bb4282745e923f0eea79`, CI Node 22 `verify` pass).
  - `geapaufmt/geapa-core` PR `#97` reconciliado com `origin/main` após PRs `#96` (`d57597e5`) e `#98` (`b0194792`), incorporando aprovação funcional do Cenário B (`DEC-SIS-19`), registro da nova frente conceitual de Gestão Documental Institucional e Rodapés (`DEC-SIS-21`/`DEC-SIS-22`, `FUNC-G05`/`FUNC-B06`), manutenção do alerta estrutural `policyIds <= 16` em `members/98_member_portal_prepare.gs` (`CONFL-04`), verificação de recuperabilidade dos `8` bundles (`git clone` + `git fsck --full --strict`) e refatoração sustentável de `verify-convergence.cjs` (`supersededBy`). Com o encerramento da Missão 02, a campanha `GEAPA-SYSTEM-CONVERGENCE-2026` passa ao regime permanente de atualização incremental pelas campanhas especializadas.
