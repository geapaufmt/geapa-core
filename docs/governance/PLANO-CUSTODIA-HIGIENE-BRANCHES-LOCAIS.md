# Plano de Custódia e Higiene das Branches e Worktrees Locais

**Campanha:** `GEAPA-SYSTEM-CONVERGENCE-2026` · **Atualização:** `2026-12-15`  
**Princípio:** Preservar integralmente todo patrimônio técnico local aproveitável antes de qualquer ação futura de limpeza. **Nenhuma branch, stash ou worktree é excluída nesta missão, e nenhuma branch local é enviada indiscriminadamente ao GitHub.**

---

## 1. Inventário e Custódia das Frentes Locais Prioritárias

As 4 frentes abaixo (8 worktrees/branches pareadas Core + Portal) possuem implementações locais exclusivas (`LOCAL_ONLY`, `CLEAN`) e foram custodiadas em **Git bundles verificados (`git bundle verify`)** fora do repositório Git, com SHAs completos de 40 caracteres registrados para recuperabilidade determinística:

| Frente | Repo | Branch | SHA Final (40 caracteres) | Base SHA em `main` (40 caracteres) | Bundle de Custódia (local protegido) | Situação e Destino |
|---|---|---|---|---|---|---|
| **Comunicações V2** (`CAMP-10`) | Core | `feature/central-comunicacoes-v2` | `21b3fae6d6c46ee90476ed91605d70c71d63059a` | `75b192bd2cbcc3a28b04e339b456355773801e57` | `core-central-comunicacoes-v2.bundle` | **Preservar** para Onda 4 (adaptar a `institutional-identity-v1` + DS V2). |
| **Comunicações V2** (`CAMP-10`) | Portal | `feature/central-comunicacoes-v2` | `b33ae0a6d0ba1aba7497842d1e037f29d37e88ef` | `c15f6622f2382d20148b10829fe1f76077bc232f` | `portal-central-comunicacoes-v2.bundle` | **Preservar** para Onda 4 (migrar componentes para DS V2). |
| **Mandatos Regimento 26/11** (`CAMP-11`) | Core | `feat/adequacao-regimental-mandatos` | `46959c601d10b750b0b747ef8cbbb0ce22ffdffb` | `64449c5fac329b91c29a00175fbebb13d3d79800` | `core-adequacao-regimental-mandatos.bundle` | **Preservar** para Onda 2 (coordenar com `CAMP-08`, resolver `M1–M7`). |
| **Mandatos Regimento 26/11** (`CAMP-11`) | Portal | `feat/adequacao-regimental-mandatos` | `cd283f2703a64f0000fec5b7a6510796c10c3920` | `a87e5a57ad3b8f4d1469682a0704644548e9583f` | `portal-adequacao-regimental-mandatos.bundle` | **Preservar** para Onda 2 (corrigir `M03` + DS V2). |
| **RH / Frequência NC 01** (`CAMP-12`) | Core | `feature/rh-frequency-nc01-local` | `7f3417b9a4ff0eb7f34b7877fd98f4bd2bf22109` | `64449c5fac329b91c29a00175fbebb13d3d79800` | `core-rh-frequency-nc01-local.bundle` | **Preservar** para Onda 3B (condicionada à aprovação da minuta NC 01). |
| **RH / Frequência NC 01** (`CAMP-12`) | Portal | `feature/rh-frequency-nc01-local` | `5f914f23978b6dcb5b14f9b62d31696d4cc3bd7b` | `a87e5a57ad3b8f4d1469682a0704644548e9583f` | `portal-rh-frequency-nc01-local.bundle` | **Preservar** para Onda 3B (DS V2 após aprovação NC 01). |
| **RH Excess Workflow** (`CAMP-13`, substituída) | Core | `feature/rh-excess-absence-workflow-local` | `3ab4cc4a2cd6fde51b24462caed2b746b3365e74` | `87e3569f419709f016f6a8e45c1d8c0f237b422c` | `core-rh-excess-absence-workflow-local.bundle` | **Substituída:** `git diff` contra base confirmou **0 arquivos exclusivos** frente a `CAMP-12`. Bundle garante custódia histórica antes de futuro descarte. |
| **RH Excess Workflow** (`CAMP-13`, substituída) | Portal | `feature/rh-excess-absence-workflow-local` | `839b6a8dd81de41d1db412f075c56187de7a8ca8` | `6881b1224df9bb3e647136d6b5321928a544d0f2` | `portal-rh-excess-absence-workflow-local.bundle` | **Substituída:** `git diff` contra base confirmou **0 arquivos exclusivos** frente a `CAMP-12`. Bundle garante custódia histórica antes de futuro descarte. |

> **Nota sobre Identidade V1 (`CAMP-09`):** `feature/identidade-cadastros-institucionais-v1` (Core `8bdc8447cdfb242df50f4e1176761cd0c3bee30d` / Portal `0233b27d420b0d5a52af8c64721f28a7d47feb7b`) já teve Grupos A e B integralmente convergidos em `main` via `CAMP-07` (`PRs #91–#95` Core e `#93–#97` Portal), passando a `SUPERSEDED`.

---

## 2. Estratégia de Custódia e Recuperação Segura

1. **Mecanismo local escolhido (`git bundle`) e teste de recuperabilidade (`2026-12-15`):**
   - Todos os **8 bundles** foram verificados em diretório isolado e descartável com: (a) conferência integral de `SHA-256`; (b) `git bundle verify`; (c) `git clone --branch <branch> <bundle>`; (d) confirmação exata do SHA de `HEAD` (40 caracteres); e (e) **`git fsck --full --strict` com saída `0`** e árvore de trabalho íntegra (`538`–`572` arquivos Core; `439`–`464` Portal), removendo o diretório temporário ao término.
   - Permanece fora do Git junto ao manifesto `CUSTODY-MANIFEST.json` (incluindo SHA-256, `recoveryVerifiedAt`, `fsckExitCode: 0`, `checkedOutFilesCount` e ausência de padrões de CPF/segredos nos diffs).
   - **Limitação explícita:** bundles `.bundle` capturam **exclusivamente commits Git alcançáveis pela branch**; **não preservam** alterações não commitadas da árvore de trabalho, stashes locais (`stash@{0}`) nem evidências ou manifestos armazenados fora do Git.
   - **Armazenamento redundante e protegido recomendado:** manter pelo menos duas cópias offline/localmente segregadas em mídia ou diretório protegido com controle de acesso e cópia de segurança institucional restrita (sem publicar em repositórios públicos ou anexar PII sem higienização), verificando `sha256` após qualquer cópia de backup.
   - **Recuperação determinística em qualquer momento:** `git clone --branch <branch> <bundle> <nova-pasta>` ou `git fetch <bundle> <branch>:refs/heads/recuperada/<nome>`.
2. **Revisão obrigatória de privacidade antes de eventual publicação remota:**
   - Caso futuramente alguma dessas branches venha a ser enviada ao GitHub, executar obrigatoriamente inspeção de todo o range `baseSha..sha` quanto a ausência de dados pessoais reais, URLs/convites privados, dumps ou overlays antes de qualquer `git push`.

---

## 3. Plano Posterior de Higiene Técnica (Separando Preservação de Descarte Seguro)

A execução efetiva de limpeza fica condicionada à autorização do responsável pelo projeto e deve seguir estritamente 4 fases não destrutivas:

1. **Fase H-1 — Verificação de Worktrees `DIRTY` e `stash@{0}` (antes de qualquer descarte):**
   - Comparar o diff não commitado de `admissao-portal` (7 arquivos), `governanca-subabas-portal` (6 arquivos), `governanca-subabas-validacao` (8 arquivos) e `stash@{0}` (`fix/admissao-login-dev`, 6 arquivos) contra o `main` atual.
   - Avaliar utilidade residual das branches auxiliares `ci/executor-hosting-dev` (`5aca8b0c34672d68e15f33cfef02bc643a9ba317`) e `fix/hosting-release-root` (`4634e8a2fbcf8e0a120f0ec42af709d8231a8355`), além das secundárias `feat/rh-prod-enablement-20261122`, `fix/saneamento-apresentacoes-ciclo-2026`, `stabilize/pia-20261120-ensaio` e `verify/registro-documental-dev`.
2. **Fase H-2 — Descarte seguro de resíduos já integrados em `main`:**
   - Worktrees limpas de PRs já integrados via squash merge (`40+` worktrees de Nov–Dez/2026, incluindo `geapa-core-identidade` / `geapa-portal-identidade` após convergência de `CAMP-09`).
   - Worktrees `DIRTY` com sujeira exclusivamente temporária/snapshot de campanhas concluídas (`geapa-core-eixos`, `geapa-portal-eixos`, `geapa-portal-notificacoes`, `pia-portal`, `core-conjunto`, `verifica-governanca-publicacao-20261126`).
   - Encerramento formal do Draft PR `#27` (`origin/codex/portal-feedback-egresso`) no GitHub.
3. **Fase H-3 — Preservação ativa durante o ciclo de convergência:**
   - Manter preservados os bundles verificados (e, opcionalmente, as worktrees limpas de `Comunicações V2`, `Mandatos` e `RH/Frequência NC 01`) até a conclusão de suas respectivas Ondas (`Onda 2`, `Onda 3B` e `Onda 4`).
   - Somente após integração ou descarte formal aprovado de `CAMP-10`, `CAMP-11` e `CAMP-12`, arquivar seus bundles e remover suas worktrees.
4. **Fase H-4 — Campanhas ativas intocadas:**
   - Nunca tocar em worktrees pertencentes a `GEAPA-DATA-PRIVACY-2026` ou `GEAPA-COMPETENCIAS-DELEGACOES-2026` sem coordenação explícita com as respectivas frentes.
