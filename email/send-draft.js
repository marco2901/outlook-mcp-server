/**
 * Send an existing draft by id — POST /me/messages/{id}/send.
 *
 * Completes the review workflow: draft-email / reply-email / forward-email
 * hand back a draft id, the user checks it in Outlook, then this sends it.
 * Threading headers created by the reply/forward endpoints are preserved.
 */
const { callGraphAPI } = require('../utils/graph-api');
const { ensureAuthenticated } = require('../auth');

async function handleSendDraft(args) {
  const draftId = args && args.id;

  if (!draftId) {
    return { content: [{ type: 'text', text: 'Draft id is required.' }] };
  }

  try {
    const accessToken = await ensureAuthenticated();

    // Fetch first so we can report what actually went out (and fail early
    // with a clear message if the id is not a draft).
    let subject = '(unknown)';
    let recipients = '';
    try {
      const draft = await callGraphAPI(
        accessToken,
        'GET',
        `me/messages/${encodeURIComponent(draftId)}`
      );
      if (draft) {
        subject = draft.subject || '(no subject)';
        recipients = (draft.toRecipients || [])
          .map((r) => r.emailAddress && r.emailAddress.address)
          .filter(Boolean)
          .join(', ');
        if (draft.isDraft === false) {
          return {
            content: [{
              type: 'text',
              text: `Message "${subject}" is not a draft — it has already been sent. Nothing to do.`
            }]
          };
        }
      }
    } catch {
      // Non-fatal: if the lookup fails we still attempt the send and let
      // Graph produce the authoritative error.
    }

    await callGraphAPI(accessToken, 'POST', `me/messages/${encodeURIComponent(draftId)}/send`);

    return {
      content: [{
        type: 'text',
        text: `Draft sent.\n\nSubject: ${subject}${recipients ? `\nTo:      ${recipients}` : ''}`
      }]
    };
  } catch (error) {
    if (error.message === 'Authentication required') {
      return { content: [{ type: 'text', text: "Authentication required. Please use the 'authenticate' tool first." }] };
    }
    return { content: [{ type: 'text', text: `Error sending draft: ${error.message}` }] };
  }
}

module.exports = handleSendDraft;
