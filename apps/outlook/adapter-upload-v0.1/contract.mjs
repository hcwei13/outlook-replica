import { OPERATIONS as PREDECESSOR_OPERATIONS } from "../adapter-v0.4/contract.mjs";

export const ADAPTER = Object.freeze({
  id: "outlook-upload-adapter",
  version: "0.1.0",
  qualification: "synthetic_protocol_unqualified"
});

// Only the newly owned literal is traversed. Predecessor objects are untouched.
function freezeLiteral(value) {
  if (value !== null && typeof value === "object") {
    for (const child of Object.values(value)) freezeLiteral(child);
    Object.freeze(value);
  }
  return value;
}

// Verbatim NEW3 data from OUTLOOK_UPLOAD_INTERFACE_BINDING_003.md §2.
export const NEW3 = freezeLiteral([
  {
    "id": "mail.attachment.upload.create",
    "method": "POST",
    "path": "/me/messages/{message_id}/attachments/createUploadSession",
    "bodyTypes": [
      "application/json"
    ],
    "collection": false,
    "leastDelegatedPermission": "Mail.ReadWrite",
    "tool": {
      "name": "outlook_mail_attachment_upload_create",
      "description": "Create a bounded synthetic local file upload session on an owned draft; returns an opaque connection-scoped handle.",
      "inputSchema": {
        "type": "object",
        "properties": {
          "message_id": {
            "type": "string",
            "minLength": 1,
            "maxLength": 1024,
            "pattern": "^[^\\u0000-\\u001f\\u007f]+(?![\\s\\S])",
            "not": {
              "enum": [
                ".",
                ".."
              ]
            }
          },
          "attachment_item": {
            "type": "object",
            "properties": {
              "attachmentType": {
                "type": "string",
                "enum": [
                  "file"
                ]
              },
              "name": {
                "type": "string",
                "minLength": 1,
                "maxLength": 1024,
                "pattern": "^[^\\u0000-\\u001f\\u007f]+(?![\\s\\S])"
              },
              "size": {
                "type": "integer",
                "minimum": 4194304,
                "maximum": 8388608
              },
              "contentType": {
                "type": "string",
                "minLength": 3,
                "maxLength": 127,
                "pattern": "^[!#$%&'*+.^_`|~0-9A-Za-z-]+/[!#$%&'*+.^_`|~0-9A-Za-z-]+(?![\\s\\S])"
              },
              "isInline": {
                "type": "boolean"
              },
              "contentId": {
                "anyOf": [
                  {
                    "type": "string",
                    "minLength": 1,
                    "maxLength": 1024,
                    "pattern": "^[^\\u0000-\\u001f\\u007f]+(?![\\s\\S])"
                  },
                  {
                    "type": "null"
                  }
                ]
              }
            },
            "required": [
              "attachmentType",
              "name",
              "size"
            ],
            "additionalProperties": false
          }
        },
        "required": [
          "message_id",
          "attachment_item"
        ],
        "additionalProperties": false
      },
      "annotations": {
        "readOnlyHint": false,
        "destructiveHint": true,
        "openWorldHint": false
      }
    }
  },
  {
    "id": "mail.attachment.upload.chunk",
    "method": "PUT",
    "path": "{registered_capability}",
    "bodyTypes": [
      "application/octet-stream"
    ],
    "collection": false,
    "leastDelegatedPermission": "Mail.ReadWrite",
    "tool": {
      "name": "outlook_mail_attachment_upload_chunk",
      "description": "Upload one bounded contiguous file chunk or exactly replay a recorded partition through its connection-scoped handle.",
      "inputSchema": {
        "type": "object",
        "properties": {
          "session_handle": {
            "type": "string",
            "pattern": "^uh_[0-9a-f]{64}(?![\\s\\S])"
          },
          "start": {
            "type": "integer",
            "minimum": 0,
            "maximum": 9007199254740991
          },
          "end": {
            "type": "integer",
            "minimum": 0,
            "maximum": 9007199254740991
          },
          "total": {
            "type": "integer",
            "minimum": 4194304,
            "maximum": 8388608
          },
          "content_base64": {
            "type": "string",
            "minLength": 4,
            "maxLength": 174764,
            "pattern": "^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?(?![\\s\\S])"
          }
        },
        "required": [
          "session_handle",
          "start",
          "end",
          "total",
          "content_base64"
        ],
        "additionalProperties": false
      },
      "annotations": {
        "readOnlyHint": false,
        "destructiveHint": true,
        "openWorldHint": false
      }
    }
  },
  {
    "id": "mail.attachment.upload.cancel",
    "method": "DELETE",
    "path": "{registered_capability}",
    "bodyTypes": [],
    "collection": false,
    "leastDelegatedPermission": "Mail.ReadWrite",
    "tool": {
      "name": "outlook_mail_attachment_upload_cancel",
      "description": "Cancel a bounded synthetic local upload session or replay its cancellation through its connection-scoped handle.",
      "inputSchema": {
        "type": "object",
        "properties": {
          "session_handle": {
            "type": "string",
            "pattern": "^uh_[0-9a-f]{64}(?![\\s\\S])"
          }
        },
        "required": [
          "session_handle"
        ],
        "additionalProperties": false
      },
      "annotations": {
        "readOnlyHint": false,
        "destructiveHint": true,
        "openWorldHint": false
      }
    }
  }
]);

export const OPERATIONS = Object.freeze([...PREDECESSOR_OPERATIONS, ...NEW3]);

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
