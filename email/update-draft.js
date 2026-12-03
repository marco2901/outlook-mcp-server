/**
 * Revise an existing draft IN PLACE (PATCH /me/messages/{id}).
 *
 * The draft keeps its id and its thread, so the draft the user sees in
 * Outlook is always the current version. Only the writer's own text above
 * the quoted original is replaced; the quote stays untouched.
 */
const { callGraphAPI } = require('../utils/graph-api');
const { ensureAuthenticated } = require('../auth');
const { toRecipientList, updateDraftInPlace, recipientsOf } = require('./draft-utils');

async function handleUpdateDraft(args) {
  const a = args || {};
  if (!a.id) {
    return { content: [{ type: 'text', text: 'Draft id is required.' }] };
  }

  const hasChange = ['body', 'subject', 'to', 'cc', 'bcc', 'importance', 'attachments', 'removeAttachments']
    .some((k) => a[k] !== undefined) || a.replaceAttachments === true ||
    (Array.isArray(a.replacements) && a.replacements.length > 0);
  if (!hasChange) {
    return {
      content: [{
        type: 'text',
        text: 'Nothing to change. Pass body (new own text), replacements, subject, to/cc/bcc, importance, attachments or removeAttachments.'
      }]
    };
  }

  try {
    const accessToken = await ensureAuthenticated();
    const draft = await callGraphAPI(accessToken, 'GET', `me/messages/${encodeURIComponent(a.id)}`, null, {
      $select: 'id,subject,isDraft,conversationId,body,toRecipients'
    });
    if (!draft || !draft.id) {
      return { content: [{ type: 'text', text: `Draft ${a.id} not found (maybe already sent or deleted).` }] };
    }
    if (draft.isDraft === false) {
      return {
        content: [{
          type: 'text',
          text: `"${draft.subject}" has already been sent — it can no longer be edited. Use reply-email to answer in the same thread.`
        }]
      };
    }

    const changeArgs = { ...a };
    for (const f of ['to', 'cc', 'bcc']) {
      if (typeof changeArgs[f] === 'string') changeArgs[f] = toRecipientList(changeArgs[f]);
    }

    const { draft: current, changed, notes } = await updateDraftInPlace(accessToken, draft, changeArgs);

    const lines = [
      'Draft revised in place (same draft id, same thread).',
      '',
      `Draft ID: ${draft.id}`,
      `Subject:  ${(current && current.subject) || draft.subject}`,
      `To:       ${recipientsOf(current) || recipientsOf(draft) || '(none)'}`
    ];
    if (changed.length) lines.push(`Changed:  ${changed.join(', ')}`);
    for (const n of notes) lines.push(n);
    return { content: [{ type: 'text', text: lines.join('\n') }] };
  } catch (error) {
    if (error.message === 'Authentication required') {
      return { content: [{ type: 'text', text: "Authentication required. Please use the 'authenticate' tool first." }] };
    }
    return { content: [{ type: 'text', text: `Error updating draft: ${error.message}` }] };
  }
}

module.exports = handleUpdateDraft;
