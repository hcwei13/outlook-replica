# Outlook: local behavior contract

This is a public scope projection of the project-authored historical APP_SPEC, not Microsoft documentation or a claim of product parity.

## Contract surfaces

Microsoft Graph v1.0 is a published reference. Outlook Web RPC and the OfficeTown local tool API are distinct observation surfaces. The selected native engine is versioned independently from the historical operation registry and the optional Host integration.

## Historical operation families

| Tool name | Method and Graph-relative route | Documented success |
|---|---|---|
| `outlook_mail_list` | `GET /me/messages` | 200 |
| `outlook_mail_folder_list` | `GET /me/mailFolders/{folder_id}/messages` | 200 |
| `outlook_mail_get` | `GET /me/messages/{message_id}` | 200 |
| `outlook_mail_create_draft` | `POST /me/messages` | 201 |
| `outlook_mail_update` | `PATCH /me/messages/{message_id}` | 200 |
| `outlook_mail_send_draft` | `POST /me/messages/{message_id}/send` | 202 |
| `outlook_mail_send` | `POST /me/sendMail` | 202 |
| `outlook_mail_delete` | `DELETE /me/messages/{message_id}` | 204 |
| `outlook_mail_reply` | `POST /me/messages/{message_id}/reply` | 202 |
| `outlook_mail_move` | `POST /me/messages/{message_id}/move` | 201 |
| `outlook_mailbox_settings_get` | `GET /me/mailboxSettings` | 200 |
| `outlook_mailbox_settings_update` | `PATCH /me/mailboxSettings` | 200 |
| `outlook_mail_attachment_add` | `POST /me/messages/{message_id}/attachments` | 201 |
| `outlook_mail_attachment_list` | `GET /me/messages/{message_id}/attachments` | 200 |
| `outlook_mail_attachment_get` | `GET /me/messages/{message_id}/attachments/{attachment_id}` | 200 |
| `outlook_mail_attachment_delete` | `DELETE /me/messages/{message_id}/attachments/{attachment_id}` | 204 |
| `outlook_mail_attachment_raw` | `GET /me/messages/{message_id}/attachments/{attachment_id}/$value` | 200 |

## Local guarantees and limitations

The Node service uses per-mailbox owners, a private Unix socket, a writer lease/epoch, segmented durable storage and operation receipts; mailbox state and retained receipts support bounded restart/replay. It models selected mail, folders, attachments, calendar, contacts and settings. The historical Graph table is not an entitlement list. OfficeTown Host grants, actor delivery and orchestration are additional layers outside this native-only package. There is no real external mail, GUI, tenant sign-in or Microsoft parity certification. Native MIME reconstruction is not an original-byte guarantee.

See OPERATIONS.json (historical operation-level rules), REA_PLAN.json (evidence required), and SOURCES.json (public references).
