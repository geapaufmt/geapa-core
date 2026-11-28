# Parâmetros operacionais — piloto visual e competência V1

Base: `64449c5fac329b91c29a00175fbebb13d3d79800`. Implementação exclusivamente local, coordenada com o Portal a partir de `a87e5a57ad3b8f4d1469682a0704644548e9583f`.

## Contrato

A fonte canônica continua sendo `institutional/204_institutional_parameters.gs`, listada em `backend/functions-node/core-sources.json`. O adaptador Node, o transporte autenticado e o consumidor da agenda não foram substituídos.

O catálogo fechado acrescenta `effect: PORTAL`, `changeMode` e `editable`. Somente `ATIVIDADES_DESTACAR_PROXIMA` aceita alteração, exclusivamente booleana e visual. O payload não aceita categoria, modo, criação de chave ou parâmetros de frequência, prazo e segurança. Os dois parâmetros de preload continuam sem consumidor canônico nem escrita permitida. Nenhum parâmetro operacional GEAPA é inventado a partir de registros documentais.

Novos `PROPOSE` do destaque usam `DIRECT`, inclusive quando o registro anterior contém `AWARENESS` ou `APPROVAL`. A operação confirma valor, revisão, proposta ativada, histórico, auditoria e recibo na mesma transação. Não há ciência, aprovação ou ativação posterior nesse caminho. `publicUpdate` continua falso; a preferência é consumida pela agenda autenticada existente.

O catálogo expõe `mode` como rito de uma nova alteração e `storedMode` como evidência do registro anterior. Campos adicionais são compatíveis com o leitor antigo. O contrato HTTP e os nomes das ações não mudam.

## Competência e autorização

Toda admissão mutante aplica a competência material, independentemente do modo. A política ROLE precisa corresponder a função corrente derivada canonicamente na Diretoria e ao escopo do cargo. Presidência e Diretoria Administrativa são os únicos cargos admitidos, além dos controles já exigidos de identidade, vínculo, política, alvo nominal, máscara `value`, executor, projeto, janela, limite e App Check. A mera autorização técnica de DEV não substitui investidura institucional.

A função `preview` é executada novamente durante `execute`. As leituras canônicas participam da transação nativa, preservando detecção de revogação e conflitos até o commit. A consulta de recibos conserva a autorização histórica de recuperação e não aplica retroativamente a nova restrição material; continua exigindo identidade, autorização canônica, dono, digest e executor corretos.

O Regimento disponibilizado pelo responsável institucional identifica vigência desde 26/11/2026. Arts. 19–20 confirmam o cargo administrativo permanente e suas atribuições sobre registros e sistemas; o art. 20, II trata de substituição em impedimento ou ausência. Arts. 25–26 e 43 distinguem prorrogação, vacância e transição. Referência: https://drive.google.com/file/d/1NbHkM255VXvkbPKwwIabId88xwUgmRJ5/view . SHA-256 conferido: `54eb67d5f90891fe395e48fa507902559ab6cf75b765b53f55b7ae8c4344c192`.

A branch local de mandatos `5c8efa7` contém avaliação de vacância/interinidade e alterações de funções v4, mas não está integrada e não fornece autorização canônica de substituição temporária para este comando. Não foi incorporada. O Vice sem função presidencial reconhecida continua recusado. Habilitar o exercício por substituição depende de integrar o contrato correspondente em Governança/Membros e testar essa prova; não foi criado um cadastro paralelo nem inferida substituição a partir de vacância, cargo ou prorrogação.

## Compatibilidade

- Propostas anteriores preservam modo, estado, justificativa e história. Enquanto a mesma revisão for válida, podem concluir o rito original com competência atual revalidada.
- Uma alteração direta avança a revisão e torna propostas antigas incompatíveis com a nova base. O leitor as marca `STALE_BASE`, retira as ações e mantém os registros intactos.
- `documentHash` inclui modo efetivo e versão de competência. Uma prévia preparada pelo código antigo precisa ser refeita; não pode produzir silenciosamente o novo efeito direto.
- Operação já confirmada é recuperada pelo recibo original. Repetir o mesmo identificador não gera outro efeito.
- A reversão exige preservar recibos e conhecer o modo já persistido. Não restaurar valores, apagar propostas nem retroceder revisões para reverter código.

## Validação e continuidade

`institutional-parameters-v1.test.cjs` cobre o catálogo, competência nos três modos, máscara, investidura, ambiente e o único campo de preferência executável. `institutional-parameters-emulator.test.cjs` cobre alterações por ambos os cargos, negativas, propostas históricas, CAS, perda de resposta, auditoria, revogação antes do commit e prévias antigas. A CI inclui essa suíte condicional em banco de emulador próprio por `GEAPA_PARAMETER_TEST_DATABASE`.

Os testes locais usam fixtures sintéticas e verificadores Auth/App Check simulados. Não são homologação publicada nem prova de Auth/App Check reais. Para homologar em DEV: reconciliar main e live novamente, preservar Notificações e outras candidatas publicadas, compor sem integrar automaticamente branches não aprovadas, conferir manifests/rollback e só então usar concessões sintéticas mínimas, com expiração e encerramento verificado. Esta entrega não autoriza deploy.

Entrega 2: reutilizar esta fronteira de competência e o catálogo, sem ativação implícita de consumidores. Cadastro tipado, conferência, notificações, publicação normativa e parâmetros de ciclo permanecem fora deste incremento.
