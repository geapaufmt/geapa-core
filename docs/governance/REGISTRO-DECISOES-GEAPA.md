# Registro Consolidado de Decisões — Portal GEAPA

**Campanha:** `GEAPA-SYSTEM-CONVERGENCE-2026` · **Atualização:** `2026-12-15`  
**Fonte estruturada:** [`convergence-registry.json`](./convergence-registry.json) (`decisoes`)

> **Princípio normativo:** A existência de código implementado em branch ou worktree **não implica aprovação institucional**. Cada decisão distingue estritamente `APPROVED`, `UNAPPROVED_PROPOSAL`, `SUPERSEDED`, `PENDING` e `REQUIRES_CONFIRMATION`, com evidências versionáveis e responsabilidade explícita.

---

## 1. Catálogo de Decisões (`DEC-SIS-01` a `DEC-SIS-20`)

| ID | Tema | Status | Síntese Atualizada (`2026-12-15`) |
|---|---|---|---|
| `DEC-SIS-01` | Autoridade Core vs Portal | `APPROVED` | `geapa-core` rege domínio/contratos/dados/autorização; `geapa-portal` rege UI/UX e DS V2. |
| `DEC-SIS-02` | Códigos institucionais `GEAPA-XXXXXX` | `APPROVED` | Código permanente independente de `PES-`/`P_`, emissão atômica (`102/102` em PROD, `lastIssued: 104`). |
| `DEC-SIS-03` | Modelo nominal estruturado e monônimos | `APPROVED` | `givenNames` + `familyNames` opcional + `nickname` + desambiguação por `GEAPA-XXXXXX` sem expor sobrenome civil. |
| `DEC-SIS-04` | **Deliberação dos 4 casos nominais e conclusão PROD (102/102)** | `APPROVED` | **Encerrada e não reaberta:** os 4 casos anteriormente pendentes foram expressamente deliberados pelo responsável e a migração nominal consolidada das 102 identidades foi aplicada em PROD. `preferredName` legado permanece tratado separadamente (`DEC-SIS-10` / `FUNC-A09`). |
| `DEC-SIS-05` | Nome social autodeclarado | `APPROVED` | Autodeclarado sem prova médica/judicial; prioridade diária `socialName > nickname > preferredName > derived` com ocultação do nome civil na UI cotidiana. |
| `DEC-SIS-06` | Gestão cadastral em 3 categorias e opt-out | `APPROVED` | `Essencial` / `Complementar` / `Facultativo`; demográficos complementares não bloqueantes com `declinedComplementary`. |
| `DEC-SIS-07` | Revelação de CPF (`cpfReveal`) para DA e RH | `APPROVED` | `DIRETOR_ADMINISTRATIVO` (6 finalidades, incl. `DOCUMENT_AND_CERTIFICATE_ISSUANCE`) e `DIRETOR_RECURSOS_HUMANOS` (5 finalidades comuns), exclusiva por `ROLE`, auditada e não delegável. Homologada em DEV; inativa em PROD enquanto Lote C estiver desabilitado. |
| `DEC-SIS-08` | **Consulta cadastral privada em PROD (`PEOPLE_CADASTRAL_READ` / Lote C)** | `PENDING` | Preservada **desativada em PROD** (`cadastralRouteEnabledInPrc: false`, `cadastralPoliciesCount: 0`). Sem exigência normativa comprovada de autorização prévia vinculante da UFMT/DPO. Estruturada em 5 dimensões na Seção 2 abaixo. |
| `DEC-SIS-09` | Convergência completa Identidade e Cadastro (Grupos A e B) | `APPROVED` | Grupos A e B integralmente convergidos em `main` e homologados em DEV (Core `#91–#95`, Portal `#93–#97`); restam pré-requisitos de regra Firestore e trava PROD. |
| `DEC-SIS-10` | Autoclassificação futura de `preferredName` legado | `PENDING` | Registro legado único com `preferredName` preservado sem conversão automática até entrega de fluxo próprio do titular na Frente B residual (`FUNC-A09`). |
| `DEC-SIS-11` | Textos legais LGPD (`Termos`, `Privacidade`, `Política Interna`) | `UNAPPROVED_PROPOSAL` | Minutas redigidas na Etapa 1 aguardam aprovação formal em ata de Diretoria para Frentes D e E. |
| `DEC-SIS-12` | Simplificações administrativas e modelos de atividades | `APPROVED` | Remoção de `ACTIVITY_ADMIN_REVIEW` ordinária, 5 dimensões de atividades, edição L1–L4, admissão `SF-001`. Ativas em PROD. |
| `DEC-SIS-13` | Funções, assessorias, competências, concessões e delegações (`D-01..D-17`) | `UNAPPROVED_PROPOSAL` | Arquitetura proposta na Etapa 1 de `CAMP-08` (catálogo 2 camadas, `ASSESSOR` unificado, `v14`, split de 11 capabilities, `OP-085`) aguarda deliberação executiva para iniciar Etapa 2. |
| `DEC-SIS-14` | Aplicação do Regimento Interno 26/11/2026 e Mandatos (`M1–M7`) | `PENDING` | Regimento 3ª versão vigente e custodiado em PROD (pendente DEV); decisões `M1–M7` e executor de transição `2026–2027` seguem pendentes. |
| `DEC-SIS-15` | `NC 01/2025` vigente vs minutas não aprovadas (`NC 01 rev.` / `NC 02`) | `UNAPPROVED_PROPOSAL` | `NC 01/2025` original segue vigente para `GEAPA_2026`; minutas não têm vigência. Melhorias compatíveis com normas vigentes (`FUNC-F04`, `FUNC-E07`) **não** estão bloqueadas por esta pendência. |
| `DEC-SIS-16` | Regras operacionais de Comunicações V2 (provedor real, audiência, templates) | `PENDING` | 5 decisões abertas de `CAMP-10` (competências, classificação de eventos, segmentos, templates, saída de `DRY_RUN`). |
| `DEC-SIS-17` | Proposta antiga de suprimir `sex` e postergar `CPF` (`Etapa 1 DEC-04`) | `SUPERSEDED` | Substituída pelo modelo em 3 categorias da Etapa 2B–2D (`DEC-SIS-06`). |
| `DEC-SIS-18` | Nome social vs nome civil em documentos formais | `PENDING` | Consolidar diretriz institucional/UFMT para certificados, atas e integrações acadêmicas antes de alterar contratos documentais formais. |
| `DEC-SIS-19` | Escopo da regularização histórica PROD (`H1–H4`) e política `PHONE_E164` | `PENDING` | Definir se regularização inicial cobre todos os `102` vínculos ou apenas `23` ativos, e escolher Opção A (pré-gravar histórico para confirmação) vs Opção B (solicitar no próximo login; tratar 1 conflitante ativo) para `PHONE_E164`. |
| `DEC-SIS-20` | **Autoridade canônica de identidade institucional para Comunicações V2** | `APPROVED` | O contrato integrado `institutionalIdentity/current` (`institutional-identity-v1`, `channels[]`, `PUBLIC\|MEMBERS\|BOARD\|RESTRICTED`) é a autoridade única. Comunicações V2 deve adaptar-se a ele (evoluindo-o canonicamente se preciso), sem criar segunda autoridade. |

---

## 2. Decomposição Estruturada de `DEC-SIS-08` (Consulta Cadastral Privada em PROD)

Conforme diretriz metodológica, a consulta cadastral privada permanece desativada em PROD e seus cinco planos de análise e deliberação são mantidos separados (sem presumir pré-aprovação vinculante externa sem fundamento normativo):

1. **Finalidade institucional:** viabilizar acompanhamento cadastral administrativo e de RH sobre membros ativos com acesso mínimo necessário e revelação de CPF restrita a finalidades auditadas.
2. **Avaliação de conformidade:** salvaguardas técnicas implementadas e homologadas em DEV (`PRs #86, #91, #95` Core; `#89, #93, #96` Portal — pré-auditoria, rate limit 60/15, `Cache-Control: no-store`, proibição de delegação a assessores); não há exigência normativa comprovada de autorização prévia vinculante da UFMT/DPO como pré-condição jurídica.
3. **Decisão de ativação:** pendente de deliberação executiva/Diretoria em momento próprio antes da habilitação em PROD.
4. **Eventuais orientações institucionais:** comunicação ou consulta orientativa à Ouvidoria/DPO da UFMT permanece facultativa como boa prática de governança, não como bloqueio normativo presumido.
5. **Autorizações operacionais:** quando deliberada a ativação, requer autorização específica de PROD para inserir as 2 políticas `PROD_PEOPLE_CADASTRAL_*` (observando o teto atual `policyIds 14/16 -> 16/16`) e habilitar a rota em `projectionRecoveryControl/current`.
