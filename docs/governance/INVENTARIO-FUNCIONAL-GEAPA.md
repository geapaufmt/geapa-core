# Inventário Funcional e do Patrimônio Técnico — Portal GEAPA

**Campanha:** `GEAPA-SYSTEM-CONVERGENCE-2026` · **Atualização:** `2026-12-15`  
**Fonte estruturada:** [`convergence-registry.json`](./convergence-registry.json) · **Tabelas quantitativas geradas:** [`derived/RESUMO-CONVERGENCIA-DERIVADO.md`](./derived/RESUMO-CONVERGENCIA-DERIVADO.md)

---

## 1. Modelo de Maturidade Reconciliado (Schema v2.0.0)

Para evitar ambiguidades e valores compostos, cada funcionalidade e campanha registra:
- **Estado global (`maturityState`, 13 valores):** `PLANNED`, `DESIGNED`, `IN_DEVELOPMENT`, `ISOLATED`, `INTEGRATED`, `DEV_DEPLOYED`, `DEV_VALIDATED`, `PROD_READY`, `PROD_DEPLOYED`, `OPERATIONAL`, `DEFERRED`, `SUPERSEDED`, `ARCHIVED`.
- **7 eixos independentes (`{ state, note }` sobre `axisState`, 16 valores):**
  1. `codeMaturity`
  2. `repoIntegration`
  3. `artifactDeployment`
  4. `operationalConfig`
  5. `dataMigration`
  6. `featureEnablement`
  7. `homologation`
- **Invariante estrita de governança:** nenhuma funcionalidade cujo `deploymentAndEnablement.enabledInProd` seja `false` pode ser classificada como `OPERATIONAL` (verificada automaticamente por `scripts/governance/verify-convergence.cjs`).

---

## 2. Síntese por Domínio Funcional (`A` a `J`)

Os quantitativos exatos por status e domínio estão mantidos automaticamente em [`derived/RESUMO-CONVERGENCIA-DERIVADO.md`](./derived/RESUMO-CONVERGENCIA-DERIVADO.md). Abaixo estão os destaques e fronteiras funcionais de cada domínio:

### A. Identidade Pessoal e Cadastro (`FUNC-A01`–`FUNC-A09`)
- **Operacionais em PROD (`OPERATIONAL`):** identidade canônica (`PES-`/`P_`), códigos `GEAPA-XXXXXX` (`102/102`), modelo nominal estruturado (`102/102` consolidados após deliberação executiva em `DEC-SIS-04`) e solicitações de correção cadastral.
- **Homologadas em DEV / Pendentes de PROD (`DEV_VALIDATED`):** nome social autodeclarado (`FUNC-A04`), perfil editável em 6 seções com 3 categorias e opt-out (`FUNC-A05`), catálogo geográfico IBGE + divisões estrangeiras (`FUNC-A06`), catálogo acadêmico/RGA Grupo A (`FUNC-A07`).
- **Desenhada (`DESIGNED`):** autoclassificação única futura de `preferredName` legado e hub "Privacidade e Meus Dados" (`FUNC-A09`).

### B. Identidade Institucional (`FUNC-B01`–`FUNC-B05`)
- **Operacionais em PROD (`OPERATIONAL`):** diretório estático legado (`FUNC-B01`), Área Pública V2 e Mídia Editorial V1 (`FUNC-B03`, pendência menor `SF-002-R01`), Parâmetros Institucionais (`FUNC-B05`, 8 parâmetros).
- **Homologada em DEV / Pendente pré-PROD (`DEV_VALIDATED`):** registro institucional canônico `institutionalIdentity/current`, canais oficiais, afiliação UFMT e página `#/contato` (`FUNC-B02`, convergida via PRs `#93–#95` Core e `#96–#97` Portal). **Não** é `OPERATIONAL` enquanto penderem composição de `match /publicInstitutional/{id}` em `compose-editorial-rules.cjs`, trava PROD em `incorporate-institutional-identity.cjs` e deploy PROD.
- **Planejada (`PLANNED`):** páginas públicas futuras `#/processo-seletivo`, `#/interesse`, `#/producao-cientifica` (`FUNC-B04`).

### C. Governança de Acesso (`FUNC-C01`–`FUNC-C07`)
- **Operacionais em PROD (`OPERATIONAL`):** autorização por função/políticas + CAS (`72` capabilities / `87` operações), `SELF` dinâmico (`19` docs / `14` rotas), vinculação assistida (`Account Binding`), assessorias para ingressantes.
- **Desenhadas (`DESIGNED` — `CAMP-08` Etapa 1):** catálogo híbrido 2 camadas + `ASSESSOR` não numerado (`FUNC-C05`), concessões presidenciais e delegações `v14` + UI 4 abas (`FUNC-C06`), comando de substituição presidencial `OP-085` (`FUNC-C07`).

### D. Recursos Humanos (`FUNC-D01`–`FUNC-D05`)
- **Operacionais em PROD (`OPERATIONAL`):** pré-cadastro/admissão `SF-001` (`FUNC-D01`), Diretório de Pessoas em 3 abas (`FUNC-D02`), solicitações de vínculo / saída voluntária / egressos (`FUNC-D03`), atribuições disciplinares correntes (`FUNC-D04`).
- **Planejada (`PLANNED`):** regularização cadastral histórica PROD `Lotes H1–H4` (`FUNC-D05`, 6 manifestos verificados com `casConflict: 0` em `--dry-run`).

### E. Atividades Acadêmicas (`FUNC-E01`–`FUNC-E07`)
- **Operacionais em PROD (`OPERATIONAL`):** gestão em 5 dimensões + edição L1–L4 (`FUNC-E01`), fluxo de apresentações + Storage B1 (`FUNC-E02`), Eixos Temáticos V1 (`FUNC-E03`).
- **Postergadas (`DEFERRED`):** telas bloqueadas de Cotas e Incidência (`FUNC-E04`).
- **Planejadas (`PLANNED`):** adequação à `NC 02/2026 Minuta Simplificada` (`FUNC-E05`), inscrições/participações/calendário (`FUNC-E06`), e **reestruturação pontual de modelos e parâmetros de atividades pretendida pelo responsável (`FUNC-E07`)** (desacoplada das minutas pendentes).

### F. Frequência (`FUNC-F01`–`FUNC-F04`)
- **Operacional em PROD (`OPERATIONAL`):** chamadas, presenças, faltas, justificativas e janela excepcional sob a `NC 01/2025` vigente (`FUNC-F01`).
- **Isolada (`ISOLATED`):** fluxo disciplinar futuro de excesso de faltas, recurso à Diretoria e abono individual sob `NC 01/2025 Minuta Revisada` (`FUNC-F02` / `CAMP-12`).
- **Planejadas (`PLANNED`):** certificação (`FUNC-F03`) e **melhorias operacionais de RH e frequência compatíveis com as normas vigentes (`FUNC-F04`)**, explicitamente não bloqueadas por `FUNC-F02`.

### G. Governança Institucional (`FUNC-G01`–`FUNC-G04`)
- **Operacionais em PROD (`OPERATIONAL`):** diretorias, procedimentos, atas, deliberações e worker (`FUNC-G01`), gestão normativa V1 + calendário (`FUNC-G02`, DEV defasado em custódia/flag normativa).
- **Isolada (`ISOLATED`):** regime v4 de mandatos, relógio calendário virtual 18/24m, correção `DIV-19` e planejamento de transição `2026–2027` (`FUNC-G03` / `CAMP-11`).
- **Planejada (`PLANNED`):** eleições e chapas (`FUNC-G04`).

### H. Comunicações (`FUNC-H01`–`FUNC-H03`)
- **Operacional em PROD (`OPERATIONAL`):** Central de Notificações V1 / sininho (`FUNC-H01`, `8+` inboxes legados próximos ao `SCOPE_TOO_LARGE`).
- **Homologada em DEV parcial (`DEV_VALIDATED`, eixos `operationalConfig`/`featureEnablement` em `PARTIAL`):** preferências `optionalCommunications` no perfil vs rota placeholder `#/app/preferencias` (`FUNC-H03`).
- **Isolada (`ISOLATED`):** Central de Comunicações V2 (`FUNC-H02` / `CAMP-10`, a adaptar para `institutional-identity-v1`).

### I. Privacidade, Segurança e Auditoria (`FUNC-I01`–`FUNC-I05`)
- **Operacionais em PROD (`OPERATIONAL`):** Firebase Auth + App Check + CORS + recovery journals (`FUNC-I01`), recuperação de projeções + CAS + fences (`FUNC-I05`).
- **Homologada em DEV / Desativada em PROD (`DEV_VALIDATED`, `prod: DISABLED_IN_PROD`):** consulta cadastral privada sob demanda e `cpfReveal` DA+RH (`FUNC-I02`).
- **Desenhadas (`DESIGNED`):** Termos e Privacidade versionados (`FUNC-I03`), Política Interna de Dados + retenção/expurgo (`FUNC-I04`).

### J. Expansões Futuras (`FUNC-J01`–`FUNC-J05`)
- **Planejadas (`PLANNED`):** Estatísticas/Relatórios (`FUNC-J01`), Tarefas (`FUNC-J02`), Coordenação acadêmica/professores/idiomas (`FUNC-J03`), Finanças/Tesouraria (`FUNC-J04`).
- **Substituída (`SUPERSEDED`):** Workspace Drive legado (`FUNC-J05`, `GEAPA_ACT_WORKSPACE_ENABLED=false`).

---

## 3. Campanhas e Patrimônio Técnico Local

- **Campanhas Ativas Preservadas:** `CAMP-07` (`GEAPA-DATA-PRIVACY-2026`, `DEV_VALIDATED` até Grupo B/2B–2D) e `CAMP-08` (`GEAPA-COMPETENCIAS-DELEGACOES-2026`, `DESIGNED` Etapa 1).
- **Campanha Recém-Convergida (`SUPERSEDED`):** `CAMP-09` (`feature/identidade-cadastros-institucionais-v1`) teve Grupos A e B integralmente absorvidos em `main` por `CAMP-07`.
- **Campanhas Isoladas Substantivas Ativas em Custódia:** `CAMP-10` (Comunicações V2), `CAMP-11` (Mandatos) e `CAMP-12` (RH/Frequência NC 01). `CAMP-13` (`rh-excess-absence-workflow-local`) confirmada sem arquivos exclusivos frente a `CAMP-12` (`SUPERSEDED`). Detalhes de SHAs, bundles e higiene estão em [`PLANO-CUSTODIA-HIGIENE-BRANCHES-LOCAIS.md`](./PLANO-CUSTODIA-HIGIENE-BRANCHES-LOCAIS.md).
