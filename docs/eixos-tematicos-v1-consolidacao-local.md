# Eixos Temáticos V1 — consolidação local

Data: 27/11/2026. Branch: `feature/eixos-tematicos-v1`.

## Situação

Candidata local preparada para integração e homologação. Não houve push, PR, merge remoto, publicação, alteração de permissões reais ou escrita em dados institucionais. O aceite integral continua condicionado à interface em navegador real e à homologação com Auth e App Check reais em DEV, que não foi publicada nesta etapa.

## Continuidade e reconciliação

- Repositório: `geapaufmt/geapa-core`; worktree `C:\GEAPA-NOVO\repos\geapa-core-eixos`.
- Implementação original preservada: `07fc66d`; auditoria anterior recuperada até `971d414`, incluindo seus checkpoints intermediários. O relatório anterior foi consultado em `C:\GEAPA-NOVO\Relatórios\relatorio-eixos-tematicos-v1.md`.
- `main` oficial incorporada: `64449c5fac329b91c29a00175fbebb13d3d79800`, merge local `ceedf8e`. Reconsulta remota ao fim da campanha confirmou a mesma main.
- Portal correspondente: `geapaufmt/geapa-portal`, mesma branch, original `6ced016`, auditoria até `ce36bef`, main `a87e5a57ad3b8f4d1469682a0704644548e9583f`, merge local `2e92e19`.
- Não houve reinício do módulo, rebase destrutivo ou descarte das pastas locais preexistentes `axis-ci-probe` e `axis-worktree-deps`.

## Referências institucionais consultadas

1. [Regimento Interno Oficial GEAPA 2026](https://drive.google.com/file/d/1b3EUIfojkP_K_OywZZXaSAAyUXPyvjDV/view), da [pasta indicada como vigente pelo usuário](https://drive.google.com/drive/folders/1LRcTfB9JXj4ENv5Cv4RXcP2P4yF8xm01). Arquivo modificado em 27/11/2026; texto registra última atualização em 26/11/2026. Respeitados a composição canônica da Diretoria, o voto por pessoa e a preservação dos registros anteriores.
2. [NC 02/2026 — Minuta Simplificada](https://drive.google.com/file/d/1sRaKcfu-2nEFtF5A4kl0KOIvc1VIipUR/view), modificação de 26/11/2026, da [pasta de minutas](https://drive.google.com/drive/folders/1L_tHR7koNi7GTadFpJ2dsd-j5YxHeaq0). Continua classificada como minuta sem vigência. Seus arts. 10 e 11 foram considerados como proposta; nenhuma disposição foi cadastrada ou ativada como norma vigente.

A votação eletrônica por maioria absoluta para mudanças estruturais é requisito funcional expresso do usuário. Esta entrega não atribui vigência à minuta para justificar o requisito.

## Correções e contratos

- Restaurada a votação que faltava no checkpoint auditado. Composição, funções vigentes e apuração reutilizam `f4BoardProcedures_`; autorização, transação, CAS, idempotência, recibos, auditoria e recuperação continuam no executor ACT compartilhado.
- Comandos: `ACT.AXIS_CONTENT_SAVE` (rascunho, proposta, descarte/arquivamento), `ACT.AXIS_CONTENT_VOTE` (voto individual) e `ACT.AXIS_CONTENT_PUBLISH` (publicação). A rota do Portal é `/admin/eixos-tematicos/salvar`.
- Proposta sela conteúdo, revisão e eleitorado. Um voto por pessoa, com retificação, escolhas favorável/contrário/abstenção, prazo e maioria absoluta. Apuração antecipada exige manifestação de todos; ao fim do prazo, aplica-se a apuração canônica. Alteração na composição suspende a proposta. Edição posterior ao selo e publicação sem aprovação são recusadas.
- A capability de voto é `PRESENTATION_AXIS_VOTE`; políticas, vigências e controles continuam necessários. Não se concede gestão a todo votante. Diretor temporário pode votar pela função canônica e policy específica; isso não amplia suas demais capabilities. A consulta administrativa continua exigindo autorização de leitura canônica própria.
- Identidade, criação e ativação/desativação são estruturais. Mudanças de texto público, inclusive abrangência, exemplos e rótulos, exigem classificação humana explícita; enquadramento ou significado alterado segue votação. Ordem, espaços e notas internas são editoriais. A classificação e seu fundamento ficam registrados. O sistema não presume que consiga decidir semanticamente se uma mudança de redação altera a abrangência.
- Correção editorial não exige voto nem ata adicional. Referência de ata permanece compatível com o histórico, sem obrigatoriedade redundante.
- Publicação cria versões imutáveis, ponteiro atual e projeção pública saneada na mesma transação. Eixos anteriores, políticas já referenciadas, configurações de ciclos, apresentações e reservas históricas não são reescritos.
- Portal inclui o comando de voto nas variantes DEV e PROD. A consulta pública reflete a versão publicada; notas privadas e deliberações não são publicadas.
- Guia Oficial em PDF efetivo, derivado da versão publicada, com revisão, hash, índice, situação dos eixos, abrangência e exemplos. Conteúdo orientativo, sem valor normativo. Não exporta rascunho nem notas privadas.

## Validação e evidências

Evidências locais ignoradas pelo Git em `backend/functions-node/evidence/axis-consolidation/` e logs `axis-*.log` na pasta Functions. Portal mantém seus logs e `evidence/axis-consolidation/guia-sintetico.pdf`.

| Verificação | Resultado |
| --- | --- |
| Instalação com lockfiles, build Core com Node 22 | Aprovados |
| Suíte geral Core | 1.181 aprovados, 32 condicionados a emulador pulados nesta execução, zero falhas |
| Testes da raiz Core | 4 aprovados |
| Bateria nativa existente, 27 arquivos | 306 aprovados, zero falhas e zero pulados; `native-final-summary.json` vincula os logs finais |
| Eixos com Firestore e Auth Emulator | Maioria absoluta com três pessoas, retificação, diretor temporário, ownership, autorização revogada, alteração de composição, rejeição, prazo e histórico |
| Integração Portal compilado + executor + Firestore | Rascunho → proposta → voto → publicação → leitura pública; concorrência, atomicidade e recuperação de recibo aprovadas |
| Regras da fixture do emulador | Acesso direto canônico recusado, anônimo e autenticado; não constitui homologação das regras remotas |
| Portal | 445 testes aprovados, typecheck/build DEV e PROD, build reproduzível |
| PDF | Arquivo de seis páginas com dados sintéticos; extração de texto e inspeção visual de capa e paginação longa aprovadas |
| Isolamento da interface | DOM descarta respostas atrasadas, modal e dados privados após encerramento/troca de sessão e navegação |

Os testes de persistência de eixos não têm fallback em memória. A suíte geral contém testes unitários complementares; eles não substituem a bateria nativa. Nos ensaios nativos de voto e regras, os tokens são emitidos e validados pelo Auth Emulator. App Check permanece simulado nos testes locais, inclusive a negação de token inválido. O ensaio do Portal usa DOM/JSDOM e transporte controlado; não equivale a um navegador real.

As três repetições da bateria geral resolveram problemas do ensaio: limite de 180 segundos insuficiente para admissão (concluída em cerca de 207 segundos), variável de host ausente no teste de reconstrução e resíduos sintéticos no banco padrão do teste de prefetch. Os logs iniciais e finais foram preservados; não houve alteração de domínio nessas frentes nem relaxamento de autorização.

## Ambiente local reproduzível

- Node 22.22.0, Java 21, Firebase CLI 15.34.0 e Firestore Emulator 1.22.0.
- Exclusivamente projeto local `demo-geapa-functions-local`, Firestore `127.0.0.1:8187` e Auth `127.0.0.1:9197`.
- Corrigida a referência a `test/firestore.rules`, antes ausente. A fixture nega toda leitura/escrita direta; SDK servidor continua sujeito aos controles canônicos do executor.
- `firebase.emulator.json` mantém a trava de deploy. O arranque por CLI pode precisar de execução fora do sandbox para acesso ao configstore local; isso não pede nem concede permissões de nuvem.
- Com emuladores ativos, em `backend/functions-node`, executar com Node 22: `node scripts/test-axis-native.cjs`. Para incluir o Portal compilado, definir `GEAPA_AXIS_PORTAL_ROOT=C:/GEAPA-NOVO/repos/geapa-portal-eixos`. Sem emuladores, o runner falha; não troca para mocks.
- Para iniciar o ensaio visual local: `node test/fixtures/axis-browser-server.cjs`, com a mesma variável. Servidor restrito a loopback, dados/identidades sintéticos e App Check simulado; é uma fixture, não uma entrada de produção.
- `npm run release -- --prod` é somente empacotamento local; o manifesto conserva `remoteActionsAuthorized:false`.

## Pendências e critérios de aceite em DEV

1. Executar a interface em navegador real: edição editorial, alteração de abrangência com classificação explícita, proposta estrutural, votos de pessoas distintas, publicação, histórico, página pública, download do PDF, troca de conta e expiração. Nesta sessão o host de automação de navegador estava indisponível e a autorização da janela nativa expirou. Nenhum resultado visual de navegador foi presumido.
2. Após autorização de uma etapa de publicação DEV, reconciliar com main e live novamente; publicar o par Core/Portal identificado; configurar a nova rota e policies mínimas por mecanismos canônicos, com fixtures sintéticas, expiração e encerramento verificado. Testar Auth e App Check reais na versão efetivamente publicada.
3. Confirmar recibo recuperado pelo mesmo executor, proibir voto de identidade sem vigência ou capability, repetir tentativa concorrente e leitura após publicação. Conferir que apresentações, reservas e configurações anteriores permanecem byte a byte equivalentes nos campos não afetados.
4. Vincular evidências de navegador, comandos, readback e limpeza sintética ao par de SHAs homologado. Integrar somente após CI e proteções aplicáveis, sem presumir autorização de PROD.

Rollback futuro deve preservar versões, recibos e comandos recuperáveis; não fazer downgrade isolado do executor sobre operações novas. Nenhuma ação de rollback ou publicação foi executada nesta etapa.
