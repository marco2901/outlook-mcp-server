/**
 * Reply / reply-all / forward on an existing message — thread-preserving and
 * one-draft-per-thread.
 *
 * Why a dedicated module: send-email and draft-email post a brand new message
 * object, so Outlook starts a NEW conversation. Only Graph's createReply /
 * createReplyAll / createForward endpoints set conversationId plus the
 * In-Reply-To / References headers that keep a mail inside its thread.
 *
 * Draft lifecycle (the part that matters for the user in Outlook):
 *   - If the thread already has a reply draft (or forward draft for
 *     forward-email), that draft is REVISED IN PLACE: same item id, so the
 *     draft Outlook shows in the conversation is always the current one.
 *   - Only when there is none (or newDraft=true) a fresh threaded draft is
 *     created via create{Reply|ReplyAll|Forward}.
 *   - Any further drafts of the same kind in that thread are superseded and
 *     moved to Deleted Items, so exactly one current draft remains.
 */
const { callGraphAPI } = require('../utils/graph-api');
const { ensureAuthenticated } = require('../auth');
const {
  FORWARD_PREFIX,
  toRecipientList,
  findDraftsInConversation,
  removeDrafts,
  updateDraftInPlace,
  recipientsOf
} = require('./draft-utils');

const MESSAGE_FIELDS = 'id,subject,conversationId,isDraft,from,toRecipients,ccRecipients,body';

async function getMessage(accessToken, id) {
  return callGraphAPI(accessToken, 'GET', `me/messages/${encodeURIComponent(id)}`, null, {
    $select: MESSAGE_FIELDS
  });
}

async function myAddress(accessToken) {
  try {
    const me = await callGraphAPI(accessToken, 'GET', 'me', null, { $select: 'mail,userPrincipalName' });
    return String((me && (me.mail || me.userPrincipalName)) || '').toLowerCase();
  } catch {
    return '';
  }
}

/**
 * Reply-all recipients for a draft that is being reused: original sender and
 * all original recipients, without ourselves.
 */
async function replyAllRecipients(accessToken, source) {
  const me = await myAddress(accessToken);
  const notMe = (r) => r && r.emailAddress && r.emailAddress.address &&
    r.emailAddress.address.toLowerCase() !== me;
  const to = [source.from, ...(source.toRecipients || [])].filter(notMe);
  const cc = (source.ccRecipients || []).filter(notMe);
  const uniq = (list) => {
    const seen = new Set();
    return list.filter((r) => {
      const k = r.emailAddress.address.toLowerCase();
      if (seen.has(k)) return false;
      seen.add(k);
      return true;
    });
  };
  return { to: uniq(to), cc: uniq(cc) };
}

/**
 * Shared implementation for reply / replyAll / forward.
 * @param {'createReply'|'createReplyAll'|'createForward'} action
 */
async function threadedDraft(args, action, verb) {
  const a = args || {};
  const kind = action === 'createForward' ? 'forward' : 'reply';

  if (!a.id) {
    return { content: [{ type: 'text', text: 'Email id is required (the message you are replying to / forwarding).' }] };
  }

  try {
    const accessToken = await ensureAuthenticated();
    const source = await getMessage(accessToken, a.id);
    if (!source || !source.id) {
      return { content: [{ type: 'text', text: `Message ${a.id} not found.` }] };
    }

    const existing = source.isDraft
      // The caller passed a draft id: revise exactly that draft.
      ? [source]
      : await findDraftsInConversation(accessToken, source.conversationId, kind);

    if (kind === 'forward' && !source.isDraft && existing.length === 0 && !a.to) {
      return { content: [{ type: 'text', text: "'to' is required when forwarding — specify at least one recipient." }] };
    }

    const changeArgs = { ...a };
    let draft;
    let reused = false;

    if (existing.length > 0 && a.newDraft !== true) {
      // Revise the current draft in place.
      draft = existing[0].body ? existing[0] : await getMessage(accessToken, existing[0].id);
      reused = true;
      if (action === 'createReplyAll' && a.to === undefined && a.cc === undefined && !source.isDraft) {
        const r = await replyAllRecipients(accessToken, source);
        changeArgs.to = r.to;
        changeArgs.cc = r.cc;
      }
    } else {
      // No draft in this thread yet (or a fresh one was requested).
      const threadSource = source.isDraft ? null : source.id;
      if (!threadSource) {
        return { content: [{ type: 'text', text: 'newDraft=true needs the id of the original message, not of a draft.' }] };
      }
      draft = await callGraphAPI(accessToken, 'POST', `me/messages/${encodeURIComponent(threadSource)}/${action}`);
      if (!draft || !draft.id) {
        return { content: [{ type: 'text', text: `Graph did not return a draft for ${verb}.` }] };
      }
    }

    // Recipient lists from the tool come as strings; keep explicit arrays.
    for (const f of ['to', 'cc', 'bcc']) {
      if (typeof changeArgs[f] === 'string') changeArgs[f] = toRecipientList(changeArgs[f]);
    }

    const { draft: current, notes } = await updateDraftInPlace(accessToken, draft, changeArgs);

    // Exactly one current draft per thread: supersede the rest.
    let removed = [];
    if (a.removeOtherDrafts !== false && !source.isDraft) {
      removed = await removeDrafts(accessToken, existing, draft.id);
    }

    const lines = [];
    lines.push(reused
      ? `${verb} draft revised in place (same draft, same thread — Outlook shows this one).`
      : `${verb} draft created in the original thread.`);
    lines.push('');
    lines.push(`Draft ID: ${draft.id}`);
    lines.push(`Subject:  ${(current && current.subject) || draft.subject}`);
    lines.push(`To:       ${recipientsOf(current) || recipientsOf(draft) || '(unchanged)'}`);
    if (removed.length) lines.push(`Superseded drafts moved to Deleted Items: ${removed.length}`);
    for (const n of notes) lines.push(n);

    if (a.send === true) {
      await callGraphAPI(accessToken, 'POST', `me/messages/${encodeURIComponent(draft.id)}/send`);
      lines[0] = `${verb} sent — stays in the original thread.`;
      return { content: [{ type: 'text', text: lines.join('\n') }] };
    }

    lines.push('');
    lines.push('Not sent. To change it again, call update-draft (or this tool again) — do not create a new draft.');
    return { content: [{ type: 'text', text: lines.join('\n') }] };
  } catch (error) {
    if (error.message === 'Authentication required') {
      return { content: [{ type: 'text', text: "Authentication required. Please use the 'authenticate' tool first." }] };
    }
    return { content: [{ type: 'text', text: `Error creating ${verb}: ${error.message}` }] };
  }
}

async function handleReplyEmail(args) {
  const replyAll = args && args.replyAll === true;
  return threadedDraft(args, replyAll ? 'createReplyAll' : 'createReply', replyAll ? 'Reply-all' : 'Reply');
}

async function handleForwardEmail(args) {
  return threadedDraft(args, 'createForward', 'Forward');
}

module.exports = { handleReplyEmail, handleForwardEmail, FORWARD_PREFIX };
