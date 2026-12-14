# Comunicações e Boas-Vindas Institucionais (`V1 -> V2`)

## Autoridade de marca e mensagens

`members/109_member_notifications.gs` consome dinamicamente o registro canônico (`f4InstitutionalRegistry_().mailBrandValues(get)` via `brand(get)`) e expõe `message(id)` e `welcomeContext(get, personId, membershipType, now)` para reutilização pela frente de **Comunicações Institucionais V2**.

## Boas-vindas no ingresso confirmado (`ENROLLMENT_COMPLETED`)

- O envio simulado (`mode: 'DRY_RUN'`, `sent: false`) ocorre somente após confirmação conclusiva do ingresso (`enrollment.status === 'COMPLETED'`).
- Pré-candidatos (`PRE_REGISTERED`, `INVITED`, `ACCEPTED`) nunca recebem links internos de grupos de WhatsApp.
- Canais exibidos em `welcomeContext` filtram exclusivamente:
  - Canais públicos (`PRINCIPAL_CONTACT`, `PUBLIC_SOCIAL`, `PUBLIC_SITE`) de `publicInstitutional/current`.
  - Canais de grupos para membros (`WHATSAPP_GENERAL_GROUP`, `WHATSAPP_MEMBERS_GROUP`) com `active === true`, `visibility === 'MEMBERS'`, `showInCommunications === true` e `audienceTypes.includes(membershipType)`.
- Canais `BOARD`, `RESTRICTED` e `WHATSAPP_BOARD_GROUP` nunca são incluídos em comunicações gerais ou de ingresso.
- Alterações cadastrais em `institutionalIdentity/current` atualizam os dados para futuras renderizações e **nunca** disparam envios automáticos de e-mail.
