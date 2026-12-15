# Protocolo Permanente de Convergência e Atualização Contínua — Portal GEAPA

**Campanha:** `GEAPA-SYSTEM-CONVERGENCE-2026` · **Atualização:** `2026-12-15`  
**Escopo:** Coordenação leve entre campanhas especializadas nos repositórios `geapaufmt/geapa-core` e `geapaufmt/geapa-portal`.

---

## 1. Princípios Operacionais

1. **Baixo custo de coordenação:** o protocolo não cria comitês, aprovações intermediárias ou rituais burocráticos para decisões técnicas ordinárias.
2. **Autoridades preservadas:** `geapa-core` detém domínio, autorização, contratos e dados; `geapa-portal` detém UI/UX e Design System V2.
3. **Sem churn por commit:** ajustes cosméticos, correções editoriais ou refatorações internas sem impacto funcional, arquitetural ou de baseline **não exigem** atualização do roadmap nem do registro transversal.
4. **Não presumir sincronismo:** `main`, DEV e PROD evoluem em portões distintos; sempre distinguir baseline integrada de ambiente publicado.

---

## 2. Procedimento para Campanhas Funcionais Relevantes (10 Passos)

1. **Consultar governança vigente:** ler [`ROADMAP-GERAL-PORTAL-GEAPA.md`](./ROADMAP-GERAL-PORTAL-GEAPA.md), [`INVENTARIO-FUNCIONAL-GEAPA.md`](./INVENTARIO-FUNCIONAL-GEAPA.md) e [`REGISTRO-DECISOES-GEAPA.md`](./REGISTRO-DECISOES-GEAPA.md).
2. **Identificar trabalhos anteriores aproveitáveis:** verificar `branches_worktrees` e [`PLANO-CUSTODIA-HIGIENE-BRANCHES-LOCAIS.md`](./PLANO-CUSTODIA-HIGIENE-BRANCHES-LOCAIS.md) antes de reconstruir do zero.
3. **Definir escopo e baseline oficial:** partir sempre do `origin/main` atualizado de `geapa-core` e/ou `geapa-portal` em worktree isolada.
4. **Mapear dependências e conflitos:** conferir `dependencias` e `conflitos` em [`convergence-registry.json`](./convergence-registry.json) (ex.: teto `policyIds<=16`, contratos compartilhados, vigência normativa).
5. **Desenvolver em isolamento:** respeitar `AGENTS.md` (fontes `.gs` listadas em `core-sources.json`; UI TypeScript em DS V2 sem hex fora de `tokens.css`).
6. **Reconciliar continuamente:** atualizar contra `origin/main` antes do PR, sem sobrescrever entregas concorrentes legítimas.
7. **Executar testes e revisões:** suítes completas do Core (`npm ci`, `npm run build`, `npm test`, `node --test ../../tests/*.test.cjs`, emulador quando aplicável) e Portal (`npm ci`, `npm run verify`, `node scripts/check-reproducible.cjs`).
8. **Homologar em DEV:** validar na versão publicada em `geapa-convergencia-dev` com Auth/App Check reais e fixtures sintéticas.
9. **Validar projeções derivadas, regras e fluxos autenticados após aplicação sintética integral:** em futuras migrações ou evoluções de contratos/esquemas cadastrais, validar explicitamente as projeções derivadas (`memberCurrentStates`, `portalAccessStatus`, `portalReaderViews`), as regras Firestore aplicáveis (`m12AccessState`) e os fluxos autenticados completos após simulação sintética integral, sem considerar `--dry-run` isolado ou atualização parcial como prova suficiente.
10. **Preparar autorização consolidada de PROD:** gerar pacote reproduzível a partir do SHA integrado, manifesto e plano de rollback antes de qualquer efeito em `portal-geapa`. *(PR/merge nunca autorizam deploy.)*
11. **Atualizar registro transversal (quando aplicável):** atualizar [`convergence-registry.json`](./convergence-registry.json), rodar `generate-convergence-artifacts.cjs` e validar com `node scripts/governance/verify-convergence.cjs`.

---

## 3. Eventos que Justificam Atualização do Registro (`convergence-registry.json`)

Atualizar o registro transversal **apenas** na ocorrência de um ou mais dos eventos materiais abaixo (registrando data `lastVerifiedAt` e evidência versionável):

1. Início de campanha relevante.
2. Aprovação, confirmação ou substituição de decisão (`DEC-SIS-*`).
3. Identificação de nova dependência (`DEP-*`).
4. Descoberta ou resolução de conflito material (`CONFL-*`).
5. Integração de implementação anteriormente isolada.
6. Homologação relevante em DEV.
7. Preparação formal de pacote para PROD.
8. Publicação em PROD.
9. Alteração de configuração operacional (políticas, flags `GEAPA_*`, regras Firestore, rotas PRC).
10. Migração de dados relevante.
11. Encerramento ou substituição de campanha (`CAMP-*`).
