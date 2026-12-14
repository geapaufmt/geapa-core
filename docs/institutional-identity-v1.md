# Identidade e Referências Institucionais V1 (`geapa-core`)

## Visão geral

O domínio de **Gestão de Identidade e Cadastros Institucionais V1** separa claramente as responsabilidades entre a Frente de Catálogo Acadêmico (Grupo A) e a Frente de Identidade e Canais Institucionais (Grupo B):

- `institutional/216_institutional_registry.gs` + `src/institutional-registry.cjs`:
  - `institutionalIdentity/current`: identidade institucional (campos constitutivos protegidos + campos editoriais), canais de comunicação e finalidades operacionais, vinculação acadêmica e campos personalizados híbridos.
  - `institutionalIdentityHistory/current`: histórico cronológico consolidado de alterações com ator, função vigente, base e snapshots antes/depois.
  - `publicInstitutional/current`: projeção pública sanitizada (`geapa-public-institutional-v1`), contendo **apenas** canais públicos (`visibility === 'PUBLIC'` e `showInPublic === true`), vedando terminantemente links de convite ou grupos internos de WhatsApp.
- `members/93a_member_course_catalog.gs` + `members/93_member_rga.gs` + `src/member-course-catalog.cjs` (Grupo A — autoridade exclusiva do catálogo de cursos e máscaras):
  - `memberCourseCatalog/{courseId}` e `institutionalCourseIndex/current`: catálogo administrável de cursos conhecidos e seus padrões configuráveis de identificação acadêmica.

## Identificação acadêmica por máscaras configuráveis

Em substituição a posições fixas de RGA, `f4MemberRga_()` implementa padrões configuráveis:

| Símbolo | Significado |
| --- | --- |
| `#` | Qualquer algarismo de `0` a `9` |
| `@` | Qualquer letra de `A` a `Z` |
| `*` | Qualquer letra ou algarismo (`A-Z` ou `0-9`) |
| `0-9`, `A-Z` | Valores literais obrigatórios (`0` nunca é curinga) |

Regras obrigatórias no Core:
- Normalização preserva **zeros à esquerda** sem conversão numérica do identificador.
- Cada padrão exige elementos fixos suficientes (`fixedCount >= 2`, rejeitando padrões genéricos e expressões regulares arbitrárias).
- Padrões da UFMT validam compatibilidade com os 12 dígitos acadêmicos comprovados e os dígitos fixos de curso nas posições 7–9.
- Sobreposições no mesmo contexto `(instituição, campus)` e período bloqueiam o salvamento (`COURSE_MASK_OVERLAP`); sobreposições entre instituições distintas geram alerta e exigem seleção da instituição para desambiguação (`AMBIGUOUS_COURSE`) no ingresso.
- A identificação por máscara **não comprova** identidade pessoal, matrícula ativa ou regularidade acadêmica.
- Instituições sem codificação de curso no registro podem utilizar `DOCUMENT_DECLARATION` somente quando habilitadas na política da instituição e em curso elegível (nunca como bypass).

## Competências e substituição presidencial

As permissões são resolvidas no Core pelos vínculos e funções vigentes (`resolveCompetence`):
- **Presidente** e **Diretor Administrativo**: gestão integral da identidade, canais (inclusive Diretoria), vinculações e catálogo de cursos (exigindo `basis` para alterações constitutivas, estruturais ou normativas, e exigindo `'courses'` em `fieldMasks.INSTITUTIONAL_CONTACT_EDIT` ou `MEMBERS_INGRESS_EXECUTE` para o catálogo de cursos).
- **Diretor de Comunicação**: gestão direta de informações editoriais, campos personalizados não estruturais (`scope === 'IDENTITY'`) e canais de comunicação públicos/membros; vedado alterar dados constitutivos, vinculações, catálogo acadêmico ou canais da Diretoria (`BOARD`/`RESTRICTED`).
- **Diretor de Recursos Humanos**: acesso negado à edição de identidade institucional, canais e gestão do catálogo acadêmico.
- **Vice-Presidente**: somente quando houver vacância presidencial na diretoria vigente ou registro explícito ativo em `institutionalPresidentialSubstitutions/current`; fora dessas hipóteses retorna `PRESIDENTIAL_SUBSTITUTION_REQUIRED`.
