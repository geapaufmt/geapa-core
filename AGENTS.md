# Core GEAPA: instruções atuais

- Fonte única de regras institucionais, contratos, autorização, domínio e operações sobre dados.
- Frontend, TypeScript, Design System, navegação e Hosting pertencem a geapaufmt/geapa-portal.
- Preservar Auth, App Check, vínculo/função vigente, capability/policy, máscaras, CAS, ownership, idempotência, receipts, leases, auditoria, fences e recuperação.
- Não criar segunda autoridade em Sheets, cache de navegador ou adaptador Node.
- Não inferir vigência de norma, decisão humana, aprovação, vínculo ou permissão.
- Fontes .gs canônicas são reutilizadas pelo bundle Node: editar a fonte listada em core-sources.json, nunca generated/.
- Compilar a partir de checkpoint versionado; testar com Node 22 e fixtures sintéticas. Não criar fatos institucionais em PROD para testes.
- Não versionar overlays nominais, evidências privadas, tokens, credenciais ou dumps de Firestore/Auth.
- Push/PR/merge não autorizam deploy. Exigir autorização de ambiente, manifesto e rollback antes de efeitos remotos.
- Preservar worktrees e checkpoints. Não fazer force-push ou downgrade de executor com operações recuperáveis.
- docs/history e arquivos antigos são referência de compatibilidade; suas descrições Apps Script/Sheets não definem a arquitetura operacional atual.
- 
## Eficiência de contexto e tratamento de legado

- `geapa-core` e `geapa-portal` são os únicos repositórios operacionais do GEAPA.
- Consultar prioritariamente os arquivos diretamente relacionados à tarefa.
- Evitar leituras integrais dos repositórios, auditorias abrangentes e investigações repetitivas sem necessidade concreta.
- Consultar repositórios arquivados, documentação histórica e checkpoints somente quando houver necessidade específica.
- Não utilizar implementações legadas como autoridade operacional ou normativa.
- Priorizar simplicidade, reutilização, eliminação de redundâncias e manutenção de uma única fonte de autoridade.
- Carregar contexto complementar progressivamente, conforme a necessidade da tarefa.
- Preservar os controles de segurança, integridade, autorização, testes e rastreabilidade existentes.

## Governança de convergência

- A coordenação transversal permanente fica em `docs/governance/` (`README.md`, `convergence-registry.json`, `ROADMAP-GERAL-PORTAL-GEAPA.md`, `INVENTARIO-FUNCIONAL-GEAPA.md`, `REGISTRO-DECISOES-GEAPA.md`, `ESTADO-OPERACIONAL-GEAPA.md` e `PROTOCOLO-CONVERGENCIA-GEAPA.md`).
- Campanhas funcionais relevantes devem: (1) consultar as decisões aplicáveis; (2) identificar trabalhos anteriores aproveitáveis; (3) verificar dependências e conflitos; (4) iniciar sempre a partir da baseline oficial atual; e (5) atualizar os registros transversais efetivamente afetados ao concluir entregas materiais (executando `node scripts/governance/generate-convergence-artifacts.cjs` e `node scripts/governance/verify-convergence.cjs`).
- PRs que alterem caminhos funcionais do Core (`institutional/`, `members/`, `activities/`, `editorial/`, `shared/`, `backend/functions-node/src/`) devem declarar o impacto editorial no corpo do PR (`Editorial-Portal-Sync: ...`, `Editorial-Pending: <id>` ou `Editorial-Impact: none — <motivo >= 15 caracteres>`), verificado por `scripts/governance/check-editorial-impact.cjs`.
- Correções cosméticas, ajustes editoriais ou refatorações internas sem impacto funcional, arquitetural ou de baseline não exigem atualização do roadmap nem do registro. Não há etapas intermediárias adicionais de aprovação para decisões técnicas ordinárias.
