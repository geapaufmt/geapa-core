# Contrato de Identificação Acadêmica e Semestre

Este documento descreve o contrato técnico vigente no Core do GEAPA para denominação do código de identificação acadêmica, cálculo cotidiano do semestre letivo, contestação administrativa e adaptação para avaliação de elegibilidade eleitoral.

## Fontes canônicas no código

- **Produtor canônico de semestre:** `f4AcademicPeriod_().evaluate(get, personId, opts)` em `members/93b_member_academic_period.gs` (esquema `academic-semester-evaluation-v1`).
- **Adaptador canônico para elegibilidade (CAMP-07 → Onda 2B.1):** `f4AcademicPeriod_().toCamp07AcademicPosition(evaluation, opts)` em `members/93b_member_academic_period.gs` (esquema `camp07-academic-position-v1`), consumido por `f4BoardEligibility_().evaluateElectoralEligibility` em `institutional/220_board_regimento_transition.gs` (presente no lote de mandatos).
- **Denominação dinâmica do identificador acadêmico:** `f4MemberRga_().resolveAcademicIdNomenclature(get, { course })` em `members/93_member_rga.gs` (padrão genérico `"Código de identificação acadêmica"` quando não houver denominação cadastrada no catálogo institucional/curso).
- **Diretório Interno:** `f4PeopleDirectory_()` em `members/100_people_directory.gs` (consulta pontual auditada em `/admin/pessoas/rga`, sem expor o código na listagem nem na ficha cadastral genérica de 18 campos).

## Regras de cálculo cotidiano e prevalência

1. **Cálculo cotidiano (`calculatedSemester`):**
   - Deriva da diferença semestral entre `entrySemester` (mantido em `memberPrivateProfiles/{idPessoa}` mesmo quando o RGA bruto tenha sido descartado por `RET-03`) e o semestre letivo vigente resolvido em `academicSemesters/*` via `memberOperationalConfig/registration.semesterIds` para `referenceDate` (fuso `America/Cuiaba`).
   - Origens possíveis sem override: `MASK_DERIVED_ENTRY_ESTIMATE` (quando `entrySemesterSource === 'RGA_DERIVED'`), `DECLARED_ENTRY_ESTIMATE` (ingresso declarado/conferido) ou `INSUFFICIENT_BASIS` (base insuficiente — `needsAdministrativeVerification: true`).

2. **Prevalência da correção deferida (`APPROVED_OVERRIDE` / `deferredCorrection`):**
   - Quando existir `academicSemesterOverride` válido (`academic-semester-override-v1`) com `referencePeriod` igual ou anterior ao período letivo de referência, a progressão parte de `baseSemester + diff(referencePeriod, currentPeriod)`.
   - Nesse caso, `applicableSemester` adota o valor corrigido (`origin: 'VERIFIED_CONTESTATION_PROGRESSION'`), prevalecendo sobre o cálculo cotidiano simples (`calculatedSemester`).

3. **Encaminhamento manual em contestação pendente (`PENDING_CONTESTATION`):**
   - Quando `memberProfileCorrectionIndexes/{idPessoa}.activeByField.academicSemester` indicar solicitação aberta, `hasPendingContestation` é `true`, `reviewStatus` é `'PENDING_CONTESTATION'` e `electoralHoldRecommended` é `true`.
   - No adaptador `toCamp07AcademicPosition`, `pendingContestation: true` sinaliza retenção automática de aprovação ou indeferimento eleitoral, exigindo conferência administrativa humana.
   - Indicadores de contestação (`hasPendingContestation`, `reviewStatus`, `decisionReference`) **e** indicadores de origem (`origin`, `originLabel`, incluindo `VERIFIED_CONTESTATION_PROGRESSION`) **não** são incluídos no `academicSummary` do Diretório Interno (`includeContestationStatus: false`). O produtor interno `f4AcademicPeriod_().evaluate` preserva esses campos exclusivamente para a análise autorizada e para a própria pessoa.

## Separação entre matrícula regular, semestre e faixa eleitoral

- **Matrícula regular (Regimento Interno, arts. 19, § 4º, e 28, § 2º):** o cálculo ou progressão cadastral de semestre **nunca** comprova matrícula regular (`isRegularEnrollmentProof: false`). No adaptador `toCamp07AcademicPosition`, `regularEnrollmentVerified` é sempre informado separadamente (booleano explícito, `false` por padrão), nunca inferido do semestre calculado.
- **Faixa de semestre da chapa (Regimento Interno, art. 28, § 8º):** a suficiência do semestre para compor chapa (1º ao 7º semestre) depende do critério admitido pela Diretoria e permanece separada da comprovação de matrícula regular e da estimativa cotidiana cadastral.

## Comprovação documental sem upload de arquivo no Portal

- **Não há upload de arquivo no Portal** para contestação de semestre ou comprovação acadêmica.
- O campo `evidenceReference` aceita exclusivamente referência textual restrita (4 a 240 caracteres): **código oficial de verificação** ou referência a **canal restrito ligado ao protocolo** da solicitação.
- O produtor valida e rejeita:
  - URLs públicas ou serviços abertos de compartilhamento (`PUBLIC_ATTACHMENT_PROHIBITED`);
  - termos indicativos de atestado/laudo/diagnóstico médico (`MEDICAL_EVIDENCE_PROHIBITED`).
- As chaves proibidas (`rga`, `academicReference`, `attachments`, `cpf`, `evidenceReference`, `justification`) são recusadas pelo adaptador `toCamp07AcademicPosition` (`COMMAND_PAYLOAD_INVALID`).

## Campos do contrato adaptado (`camp07-academic-position-v1`)

| Campo | Origem | Finalidade |
| --- | --- | --- |
| `schemaVersion` | constante | `'camp07-academic-position-v1'` |
| `referencePeriod` | `evaluation.referencePeriod` ou `'CALENDAR_UNRESOLVED'` | Semestre letivo de referência |
| `calculatedSemester` | `evaluation.calculatedSemester` | Cálculo cotidiano (1 a 20 ou `null`) |
| `calculationReliable` | `Boolean(evaluation.calculationReliable) && hasCal` | Confiabilidade da base de cálculo |
| `deferredCorrection` | `evaluation.deferredCorrection` (quando houver calendário) | Correção deferida prevalente (`correctedSemester`, `referencePeriod`, `approvedAt`, `decisionRef`) |
| `pendingContestation` | `evaluation.hasPendingContestation === true` | Retenção para análise manual em contestação pendente |
| `regularEnrollmentVerified` | `opts.regularEnrollmentVerified === true` | Verificação independente de matrícula regular |

## Diretrizes de sigilo

- O código acadêmico bruto (`rga`) nunca integra listagem, resumo (`academicSummary`), ficha cadastral genérica (18 campos) nem o adaptador de elegibilidade.
- A consulta ao código acadêmico ocorre exclusivamente pela rota auditada `/admin/pessoas/rga`, com finalidade institucional, justificativa objetiva (10 a 240 caracteres, sem CPF), controle de frequência e validação de ator/alvo no servidor.
- Quando `/admin/pessoas/detalhe` é consultado, `rgaConsultationStatus` informa de modo fechado `'AVAILABLE'`, `'DISABLED'` (recurso/máscara ou rota desabilitada para diretor ativo consultando membro ativo) ou `'UNAVAILABLE'` (demais casos, sem deduzir ou expor motivo interno).
- A disponibilidade da rota `/admin/pessoas/rga` adota semântica *fail-closed* alinhada a `backend/functions-node/src/act-readers.cjs`: `rgaRouteEnabled` só é `true` quando `projectionRecoveryControl/current` existe com `enabled === true`, `specializedReaders.enabled === true` e `specializedReaders.routes` é um array contendo `'/admin/pessoas/rga'`. Em configuração **ausente**, **incompleta** (ex.: `specializedReaders` ou `routes` ausente/inválido) ou **desligada** (`enabled: false`, `specializedReaders.enabled: false` ou rota ausente), `rgaConsultationAvailable` retorna `false` (e `rgaConsultationStatus: 'DISABLED'` para diretor ativo consultando membro ativo).
