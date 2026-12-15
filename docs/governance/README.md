# Governança de Convergência Sistêmica (`GEAPA-SYSTEM-CONVERGENCE-2026`)

Este diretório constitui a infraestrutura documental permanente de coordenação arquitetural e técnica do ecossistema Portal GEAPA no repositório canônico `geapaufmt/geapa-core`.

> **Limites institucionais:** Esta governança não cria um novo domínio operacional do Portal, camada de execução ou instância burocrática de aprovação. As autoridades permanecem exclusivamente `geapaufmt/geapa-core` (regras, contratos, autorização, dados) e `geapaufmt/geapa-portal` (UI/UX e Design System V2).

---

## Classificação dos Documentos

| Categoria | Artefatos | Regra de Manutenção |
|---|---|---|
| **1. Fonte Estruturada Canônica** | [`convergence-registry.json`](./convergence-registry.json)<br>[`convergence-registry.schema.json`](./convergence-registry.schema.json) | Única fonte versionada de campanhas, funcionalidades, dependências, conflitos, decisões, baselines e roadmap. Nunca reutilizar IDs históricos (`CAMP-*`, `FUNC-*`, `DEP-*`, `CONFL-*`, `DEC-SIS-*`). |
| **2. Documentos Derivados Automaticamente** | [`derived/RESUMO-CONVERGENCIA-DERIVADO.md`](./derived/RESUMO-CONVERGENCIA-DERIVADO.md)<br>*(+ planilha `.xlsx` gerada sob demanda fora do Git)* | Gerados deterministicamente a partir do JSON canônico. Nunca editar manualmente. |
| **3. Documentos Narrativos Correntes** | [`ROADMAP-GERAL-PORTAL-GEAPA.md`](./ROADMAP-GERAL-PORTAL-GEAPA.md)<br>[`INVENTARIO-FUNCIONAL-GEAPA.md`](./INVENTARIO-FUNCIONAL-GEAPA.md)<br>[`REGISTRO-DECISOES-GEAPA.md`](./REGISTRO-DECISOES-GEAPA.md)<br>[`PROTOCOLO-CONVERGENCIA-GEAPA.md`](./PROTOCOLO-CONVERGENCIA-GEAPA.md)<br>[`PLANO-CUSTODIA-HIGIENE-BRANCHES-LOCAIS.md`](./PLANO-CUSTODIA-HIGIENE-BRANCHES-LOCAIS.md) | Explicam diretrizes, racional arquitetural, diagramas de dependência e procedimentos sem duplicar tabelas quantitativas mantidas no derivado. |
| **4. Estado Operacional Pontual** | [`ESTADO-OPERACIONAL-GEAPA.md`](./ESTADO-OPERACIONAL-GEAPA.md) | Registro datado de `main`, DEV e PROD distinguindo verificação direta de informação reportada. |
| **5. Registros Históricos Imutáveis** | [`history/MISSAO-01-20261214.md`](./history/MISSAO-01-20261214.md)<br>[`history/RELATORIO-MISSAO-02-CONVERGENCIA-GEAPA.md`](./history/RELATORIO-MISSAO-02-CONVERGENCIA-GEAPA.md) | Fotografias históricas das missões; preservar sem alterar retroativamente. |

---

## Automação e Validação

- **Regerar derivado Markdown:**
  ```sh
  node scripts/governance/generate-convergence-artifacts.cjs
  ```
- **Regerar matriz Excel derivada (opcional, fora do Git):**
  ```sh
  node scripts/governance/generate-convergence-artifacts.cjs --xlsx <caminho-fora-do-repo>/MATRIZ-CONVERGENCIA-GEAPA.xlsx
  ```
- **Validar integridade integral (schema, IDs, referências, enums, derivado, OOXML, ausência de caminhos locais e zero PII):**
  ```sh
  node scripts/governance/verify-convergence.cjs
  ```
- **Referência no Portal:** `geapaufmt/geapa-portal` mantém apenas o ponteiro leve `docs/CONVERGENCE-GOVERNANCE.md` apontando para esta fonte única.
