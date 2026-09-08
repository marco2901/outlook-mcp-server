/**
 * Email module for Outlook MCP server
 */
const handleListEmails = require('./list');
const handleSearchEmails = require('./search');
const handleReadEmail = require('./read');
const handleSendEmail = require('./send');
const handleDraftEmail = require('./draft');
const handleMarkAsRead = require('./mark-as-read');
const handleDeleteEmail = require('./delete');
const handleListAttachments = require('./list-attachments');
const handleGetAttachment = require('./get-attachment');
const { handleReplyEmail, handleForwardEmail } = require('./reply');
const handleSendDraft = require('./send-draft');

// Reusable schema fragment for the `attachments` array on send-email / draft-email.
const ATTACHMENTS_SCHEMA = {
  type: "array",
  description:
    "Optional file attachments. Each entry must provide either `contentBytes` (base64 of the file, " +
    "<= 3 MB) OR `onedrivePath` / `onedriveItemId` to attach a file from OneDrive. " +
    "For files larger than 3 MB use onedrive-share to send a link instead.",
  items: {
    type: "object",
    properties: {
      name: { type: "string", description: "Filename shown to the recipient" },
      contentType: { type: "string", description: "MIME type (e.g. application/pdf). Optional, sniffed from OneDrive if omitted." },
      contentBytes: { type: "string", description: "Base64-encoded file content. Mutually exclusive with onedrivePath/onedriveItemId." },
      onedrivePath: { type: "string", description: "OneDrive path, e.g. /Documents/foo.pdf. Loaded into the attachment server-side." },
      onedriveItemId: { type: "string", description: "OneDrive item ID. Alternative to onedrivePath." }
    }
  }
};

// Email tool definitions
const emailTools = [
  {
    name: "list-emails",
    description: "Lists recent emails from your inbox",
    inputSchema: {
      type: "object",
      properties: {
        folder: {
          type: "string",
          description: "Email folder to list (e.g., 'inbox', 'sent', 'drafts', default: 'inbox')"
        },
        count: {
          type: "number",
          description: "Number of emails to retrieve (default: 10, max: 50)"
        }
      },
      required: []
    },
    handler: handleListEmails
  },
  {
    name: "search-emails",
    description: "Search for emails using various criteria",
    inputSchema: {
      type: "object",
      properties: {
        query: {
          type: "string",
          description: "Search query text to find in emails"
        },
        folder: {
          type: "string",
          description: "Email folder to search in (default: 'inbox')"
        },
        from: {
          type: "string",
          description: "Filter by sender email address or name"
        },
        to: {
          type: "string",
          description: "Filter by recipient email address or name"
        },
        subject: {
          type: "string",
          description: "Filter by email subject"
        },
        hasAttachments: {
          type: "boolean",
          description: "Filter to only emails with attachments"
        },
        unreadOnly: {
          type: "boolean",
          description: "Filter to only unread emails"
        },
        count: {
          type: "number",
          description: "Number of results to return (default: 10, max: 50)"
        }
      },
      required: []
    },
    handler: handleSearchEmails
  },
  {
    name: "read-email",
    description: "Reads the content of a specific email. HTML emails are securely sanitized to extract only visible text, preventing prompt injection attacks via hidden content.",
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "ID of the email to read"
        },
        includeRawHtml: {
          type: "boolean",
          description: "Include raw HTML content (UNSAFE - for debugging only, may contain hidden prompt injection content)"
        }
      },
      required: ["id"]
    },
    handler: handleReadEmail
  },
  {
    name: "send-email",
    description:
      "Starts a NEW email conversation. Supports plain text/HTML content and file attachments " +
      "(inline base64 or loaded from OneDrive). " +
      "Do NOT use this to answer an existing message — it always opens a new thread, so the " +
      "recipient loses the conversation history. Use reply-email (or forward-email) instead " +
      "whenever you have the id of a message you are responding to.",
    inputSchema: {
      type: "object",
      properties: {
        to: {
          type: "string",
          description: "Comma-separated list of recipient email addresses"
        },
        cc: {
          type: "string",
          description: "Comma-separated list of CC recipient email addresses"
        },
        bcc: {
          type: "string",
          description: "Comma-separated list of BCC recipient email addresses"
        },
        subject: {
          type: "string",
          description: "Email subject"
        },
        body: {
          type: "string",
          description: "Email body content (plain text or HTML)"
        },
        isHtml: {
          type: "boolean",
          description: "Set to true to send as HTML, false for plain text. If not specified, auto-detects based on <html> tag presence."
        },
        importance: {
          type: "string",
          description: "Email importance (normal, high, low)",
          enum: ["normal", "high", "low"]
        },
        saveToSentItems: {
          type: "boolean",
          description: "Whether to save the email to sent items"
        },
        attachments: ATTACHMENTS_SCHEMA
      },
      required: ["to", "subject", "body"]
    },
    handler: handleSendEmail
  },
  {
    name: "draft-email",
    description: "Creates and saves an email draft in Outlook. Supports file attachments (inline base64 or loaded from OneDrive).",
    inputSchema: {
      type: "object",
      properties: {
        to: {
          type: "string",
          description: "Comma-separated list of recipient email addresses"
        },
        cc: {
          type: "string",
          description: "Comma-separated list of CC recipient email addresses"
        },
        bcc: {
          type: "string",
          description: "Comma-separated list of BCC recipient email addresses"
        },
        subject: {
          type: "string",
          description: "Draft email subject"
        },
        body: {
          type: "string",
          description: "Draft email body content (can be plain text or HTML)"
        },
        importance: {
          type: "string",
          description: "Email importance (normal, high, low)",
          enum: ["normal", "high", "low"]
        },
        attachments: ATTACHMENTS_SCHEMA
      },
      required: []
    },
    handler: handleDraftEmail
  },
  {
    name: "mark-as-read",
    description: "Marks an email as read or unread",
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "ID of the email to mark as read/unread"
        },
        isRead: {
          type: "boolean",
          description: "Whether to mark as read (true) or unread (false). Default: true"
        }
      },
      required: ["id"]
    },
    handler: handleMarkAsRead
  },
  {
    name: "delete-email",
    description: "Deletes an email by moving it to Deleted Items (trash). Use permanent=true to hard delete.",
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "ID of the email to delete"
        },
        permanent: {
          type: "boolean",
          description: "If true, permanently delete the email instead of moving to Deleted Items. Default: false"
        }
      },
      required: ["id"]
    },
    handler: handleDeleteEmail
  },
  {
    name: "list-attachments",
    description: "Lists the attachments on a single email (id, name, contentType, size, isInline). Use get-attachment to download one.",
    inputSchema: {
      type: "object",
      properties: {
        id: { type: "string", description: "Email ID" }
      },
      required: ["id"]
    },
    handler: handleListAttachments
  },
  {
    name: "get-attachment",
    description: "Downloads a single email attachment. By default returns base64 inline (for files < 256 KB). Pass saveToOneDrive to persist the file to a given OneDrive path instead — handles arbitrary sizes via chunked upload session, and writes raw binary so PDFs / images / Office files arrive intact.",
    inputSchema: {
      type: "object",
      properties: {
        id: { type: "string", description: "Email ID containing the attachment" },
        attachmentId: { type: "string", description: "Attachment ID from list-attachments" },
        saveToOneDrive: {
          type: "string",
          description: "Optional. If set, decode the file and upload to this OneDrive path (e.g. \"/Documents/from-mail/foo.pdf\") instead of returning base64."
        }
      },
      required: ["id", "attachmentId"]
    },
    handler: handleGetAttachment
  },
  {
    name: "reply-email",
    description:
      "Replies to an existing email and KEEPS IT IN THE SAME THREAD (sets conversationId plus the " +
      "In-Reply-To / References headers, and quotes the original underneath your text). " +
      "This is the correct tool for answering any message — send-email would start a new conversation. " +
      "Defaults to creating a draft so you can review it; pass send=true to send immediately. " +
      "Set replyAll=true to include all original recipients.",
    inputSchema: {
      type: "object",
      properties: {
        id: { type: "string", description: "ID of the message being replied to (from list-emails / search-emails / read-email)." },
        body: { type: "string", description: "Your reply text. Inserted ABOVE the quoted original — the quote is preserved automatically." },
        isHtml: { type: "boolean", description: "Force HTML (true) or plain text (false). Default: match the original message's format." },
        replyAll: { type: "boolean", description: "Reply to all original recipients instead of just the sender. Default false." },
        send: { type: "boolean", description: "true = send immediately. false (default) = create a draft and return its id for review." },
        to: { type: "string", description: "Optional override of the To recipients (comma-separated). Default: whoever Graph picks for a reply." },
        cc: { type: "string", description: "Optional additional CC recipients (comma-separated)." },
        bcc: { type: "string", description: "Optional BCC recipients (comma-separated)." },
        importance: { type: "string", enum: ["low", "normal", "high"], description: "Optional importance for the reply." },
        attachments: ATTACHMENTS_SCHEMA
      },
      required: ["id"]
    },
    handler: handleReplyEmail
  },
  {
    name: "forward-email",
    description:
      "Forwards an existing email to new recipients while keeping it in the original thread " +
      "(original message and its attachments are carried over automatically). " +
      "Defaults to creating a draft; pass send=true to send immediately.",
    inputSchema: {
      type: "object",
      properties: {
        id: { type: "string", description: "ID of the message to forward." },
        to: { type: "string", description: "Recipient email addresses, comma-separated. Required." },
        body: { type: "string", description: "Your comment. Inserted ABOVE the forwarded original." },
        isHtml: { type: "boolean", description: "Force HTML (true) or plain text (false). Default: match the original." },
        send: { type: "boolean", description: "true = send immediately. false (default) = create a draft and return its id." },
        cc: { type: "string", description: "Optional CC recipients (comma-separated)." },
        bcc: { type: "string", description: "Optional BCC recipients (comma-separated)." },
        attachments: ATTACHMENTS_SCHEMA
      },
      required: ["id", "to"]
    },
    handler: handleForwardEmail
  },
  {
    name: "send-draft",
    description:
      "Sends an existing draft by id — the second half of the review workflow used by " +
      "draft-email, reply-email and forward-email. Threading is preserved for reply/forward drafts.",
    inputSchema: {
      type: "object",
      properties: {
        id: { type: "string", description: "Draft ID returned by draft-email / reply-email / forward-email." }
      },
      required: ["id"]
    },
    handler: handleSendDraft
  }
];

module.exports = {
  emailTools,
  handleListEmails,
  handleSearchEmails,
  handleReadEmail,
  handleSendEmail,
  handleDraftEmail,
  handleMarkAsRead,
  handleDeleteEmail,
  handleListAttachments,
  handleGetAttachment,
  handleReplyEmail,
  handleForwardEmail,
  handleSendDraft
};
