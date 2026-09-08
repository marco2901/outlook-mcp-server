/**
 * Reply / reply-all / forward on an existing message.
 *
 * Why a dedicated module: send-email and draft-email post a brand new
 * message object, so Outlook starts a NEW conversation every time. Only
 * Graph's createReply / createReplyAll / createForward endpoints carry the
 * conversationId plus the In-Reply-To / References internet headers that
 * keep the mail inside the original thread.
 *
 * Flow used here (same for all three verbs):
 *   1. POST /me/messages/{id}/create{Reply|ReplyAll|Forward}  -> draft with
 *      the original quoted underneath and threading headers already set
 *   2. PATCH the draft to prepend the caller's text above the quote and to
 *      apply recipient overrides
 *   3. POST /me/messages/{draftId}/attachments per attachment (optional)
 *   4. POST /me/messages/{draftId}/send when send=true, otherwise return
 *      the draft id so the user can review it in Outlook first
 */
const { callGraphAPI } = require('../utils/graph-api');
const { ensureAuthenticated } = require('../auth');
const { normalizeAttachments } = require('../utils/attachment-helpers');

function toRecipientList(value) {
  if (!value) return undefined;
  const raw = Array.isArray(value) ? value : String(value).split(',');
  const list = raw
    .map((e) => String(e).trim())
    .filter(Boolean)
    .map((address) => ({ emailAddress: { address } }));
  return list.length > 0 ? list : undefined;
}

/**
 * Put the caller's text above the quoted original instead of replacing it.
 */
function prependToDraftBody(draftBody, text, isHtml) {
  const originalContent = (draftBody && draftBody.content) || '';
  const originalType = (draftBody && draftBody.contentType) || 'html';
  const useHtml = isHtml === undefined
    ? originalType.toLowerCase() === 'html'
    : isHtml === true;

  if (useHtml) {
    const asHtml = /<[a-z][\s\S]*>/i.test(text)
      ? text
      : `<div>${escapeHtml(text).replace(/\n/g, '<br>')}</div>`;
    return { contentType: 'HTML', content: `${asHtml}<br>${originalContent}` };
  }
  return { contentType: 'Text', content: `${text}\n\n${originalContent}` };
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/**
 * Shared implementation for reply / replyAll / forward.
 * @param {object} args
 * @param {'createReply'|'createReplyAll'|'createForward'} action
 * @param {string} verb - human label used in the response text
 */
async function buildThreadedDraft(args, action, verb) {
  const a = args || {};
  const sourceId = a.id;

  if (!sourceId) {
    return { content: [{ type: 'text', text: 'Email id is required (the message you are replying to / forwarding).' }] };
  }
  if (action === 'createForward' && !a.to) {
    return { content: [{ type: 'text', text: "'to' is required when forwarding — specify at least one recipient." }] };
  }

  try {
    const accessToken = await ensureAuthenticated();

    // 1. Create the threaded draft. Graph fills in conversationId,
    //    In-Reply-To and References for us.
    const draft = await callGraphAPI(
      accessToken,
      'POST',
      `me/messages/${encodeURIComponent(sourceId)}/${action}`
    );

    if (!draft || !draft.id) {
      return { content: [{ type: 'text', text: `Graph did not return a draft for ${verb}.` }] };
    }

    // 2. Prepend the caller's text and apply recipient overrides.
    const patch = {};
    if (typeof a.body === 'string' && a.body.length > 0) {
      patch.body = prependToDraftBody(draft.body, a.body, a.isHtml);
    }
    const to = toRecipientList(a.to);
    const cc = toRecipientList(a.cc);
    const bcc = toRecipientList(a.bcc);
    if (to) patch.toRecipients = to;
    if (cc) patch.ccRecipients = cc;
    if (bcc) patch.bccRecipients = bcc;
    if (a.subject !== undefined) patch.subject = a.subject;
    if (a.importance !== undefined) patch.importance = a.importance;

    let current = draft;
    if (Object.keys(patch).length > 0) {
      current = await callGraphAPI(
        accessToken,
        'PATCH',
        `me/messages/${encodeURIComponent(draft.id)}`,
        patch
      );
    }

    // 3. Attachments — added one by one to the existing draft.
    const graphAttachments = await normalizeAttachments(accessToken, a.attachments);
    for (const attachment of graphAttachments) {
      await callGraphAPI(
        accessToken,
        'POST',
        `me/messages/${encodeURIComponent(draft.id)}/attachments`,
        attachment
      );
    }

    const recipients = (current.toRecipients || draft.toRecipients || [])
      .map((r) => r.emailAddress && r.emailAddress.address)
      .filter(Boolean)
      .join(', ');
    const attachmentSummary = graphAttachments.length > 0
      ? `\nAttachments: ${graphAttachments.length} (${graphAttachments.map((x) => x.name).join(', ')})`
      : '';

    // 4. Send now, or hand back the draft for review.
    if (a.send === true) {
      await callGraphAPI(accessToken, 'POST', `me/messages/${encodeURIComponent(draft.id)}/send`);
      return {
        content: [{
          type: 'text',
          text:
            `${verb} sent — stays in the original thread.\n\n` +
            `Subject: ${current.subject || draft.subject}\n` +
            `To:      ${recipients || '(unchanged from original)'}${attachmentSummary}`
        }]
      };
    }

    return {
      content: [{
        type: 'text',
        text:
          `${verb} draft created in the original thread (not sent yet).\n\n` +
          `Draft ID: ${draft.id}\n` +
          `Subject:  ${current.subject || draft.subject}\n` +
          `To:       ${recipients || '(unchanged from original)'}${attachmentSummary}\n\n` +
          `Review it in Outlook, then send with send-draft (id = the Draft ID above), ` +
          `or re-run this tool with send=true.`
      }]
    };
  } catch (error) {
    if (error.message === 'Authentication required') {
      return { content: [{ type: 'text', text: "Authentication required. Please use the 'authenticate' tool first." }] };
    }
    return { content: [{ type: 'text', text: `Error creating ${verb}: ${error.message}` }] };
  }
}

async function handleReplyEmail(args) {
  const replyAll = args && args.replyAll === true;
  return buildThreadedDraft(
    args,
    replyAll ? 'createReplyAll' : 'createReply',
    replyAll ? 'Reply-all' : 'Reply'
  );
}

async function handleForwardEmail(args) {
  return buildThreadedDraft(args, 'createForward', 'Forward');
}

module.exports = { handleReplyEmail, handleForwardEmail };
