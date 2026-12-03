/**
 * Shared helpers for working with drafts in place.
 *
 * Background: revising a draft by creating a new one and deleting the old one
 * breaks Outlook for the user. Outlook keeps the draft that is open (or linked
 * from the conversation view) under its item id; a "revision" is a different
 * item, and if the old one is still open Outlook autosaves it back. So every
 * revision here PATCHes the existing draft — same id, same thread — and only
 * the caller's own text above the quoted original is replaced.
 */
const { callGraphAPI } = require('../utils/graph-api');
const { normalizeAttachments } = require('../utils/attachment-helpers');

const REPLY_PREFIX = /^\s*(re|aw|antw|sv|vs)\s*:/i;
const FORWARD_PREFIX = /^\s*(fw|fwd|wg)\s*:/i;

// Markers Exchange/Outlook put in front of the quoted original.
const QUOTE_MARKERS = [
  /<div[^>]*name=["']messageReplySection["'][^>]*>/i,
  /<div[^>]*id=["'](x_)?divRplyFwdMsg["'][^>]*>/i,
  /<div[^>]*id=["'](x_)?appendonsend["'][^>]*>/i
];

function toRecipientList(value) {
  if (value === undefined || value === null) return undefined;
  const raw = Array.isArray(value) ? value : String(value).split(/[,;]/);
  return raw
    .map((e) => (typeof e === 'string' ? e : (e && e.emailAddress && e.emailAddress.address) || ''))
    .map((e) => e.trim())
    .filter(Boolean)
    .map((address) => ({ emailAddress: { address } }));
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function textToHtml(text) {
  if (/<[a-z][\s\S]*>/i.test(text)) return text;
  return text
    .split(/\n{2,}/)
    .map((p) => `<div>${escapeHtml(p).replace(/\n/g, '<br>')}</div>`)
    .join('<div>&nbsp;</div>');
}

/**
 * Split an HTML body into
 *   prefix — everything up to and including the opening <body> tag
 *   own    — the writer's own text
 *   quote  — the quoted original incl. its header block (may be '')
 *   suffix — closing </body></html> (only when there is no quote)
 */
function splitHtmlBody(html) {
  const content = html || '';
  const bodyOpen = content.match(/<body[^>]*>/i);
  const ownStart = bodyOpen ? bodyOpen.index + bodyOpen[0].length : 0;

  let quoteStart = -1;
  for (const marker of QUOTE_MARKERS) {
    const m = content.slice(ownStart).match(marker);
    if (m) {
      let idx = ownStart + m.index;
      // Include an <hr> separator directly in front of divRplyFwdMsg.
      const before = content.slice(ownStart, idx);
      const hr = before.lastIndexOf('<hr');
      if (hr !== -1 && idx - (ownStart + hr) < 400) idx = ownStart + hr;
      if (quoteStart === -1 || idx < quoteStart) quoteStart = idx;
    }
  }

  if (quoteStart === -1) {
    const bodyClose = content.search(/<\/body>/i);
    const ownEnd = bodyClose === -1 ? content.length : bodyClose;
    return {
      prefix: content.slice(0, ownStart),
      own: content.slice(ownStart, ownEnd),
      quote: '',
      suffix: content.slice(ownEnd)
    };
  }
  return {
    prefix: content.slice(0, ownStart),
    own: content.slice(ownStart, quoteStart),
    quote: content.slice(quoteStart),
    suffix: ''
  };
}

/**
 * Replace the writer's own text, keeping the quoted original untouched.
 */
function replaceOwnText(draftBody, text, isHtml) {
  const type = ((draftBody && draftBody.contentType) || 'html').toLowerCase();
  const useHtml = isHtml === undefined ? type === 'html' : isHtml === true;

  if (type !== 'html') {
    // Plain-text drafts: Outlook separates the quote with a line of underscores
    // or a "From:"/"Von:" header line.
    const content = (draftBody && draftBody.content) || '';
    const m = content.match(/\n_{10,}|\n-{5,}\s*Original|\n(From|Von):\s/);
    const quote = m ? content.slice(m.index) : '';
    if (useHtml) {
      return { contentType: 'HTML', content: `${textToHtml(text)}${quote ? `<br><pre>${escapeHtml(quote)}</pre>` : ''}` };
    }
    return { contentType: 'Text', content: `${text}${quote ? `\n${quote}` : ''}` };
  }

  const parts = splitHtmlBody(draftBody.content);
  const own = useHtml ? textToHtml(text) : `<div>${escapeHtml(text).replace(/\n/g, '<br>')}</div>`;
  const spacer = parts.quote ? '<div>&nbsp;</div>' : '';
  return { contentType: 'HTML', content: `${parts.prefix}${own}${spacer}${parts.quote}${parts.suffix}` };
}

/**
 * Small textual edits ("ersetze X durch Y") inside the writer's own text.
 * Returns { body, applied, missing }.
 */
function applyReplacements(draftBody, replacements) {
  const type = ((draftBody && draftBody.contentType) || 'html').toLowerCase();
  const content = (draftBody && draftBody.content) || '';
  const applied = [];
  const missing = [];

  if (type !== 'html') {
    let text = content;
    for (const r of replacements) {
      if (r && typeof r.find === 'string' && text.includes(r.find)) {
        text = text.split(r.find).join(r.replace || '');
        applied.push(r.find);
      } else if (r) missing.push(r.find);
    }
    return { body: { contentType: 'Text', content: text }, applied, missing };
  }

  const parts = splitHtmlBody(content);
  let own = parts.own;
  for (const r of replacements) {
    if (!r || typeof r.find !== 'string' || r.find === '') continue;
    const repl = r.replace === undefined ? '' : String(r.replace);
    const candidates = [[r.find, repl], [escapeHtml(r.find), escapeHtml(repl)]];
    let done = false;
    for (const [find, rep] of candidates) {
      if (own.includes(find)) {
        own = own.split(find).join(rep);
        done = true;
        break;
      }
    }
    (done ? applied : missing).push(r.find);
  }
  return {
    body: { contentType: 'HTML', content: `${parts.prefix}${own}${parts.quote}${parts.suffix}` },
    applied,
    missing
  };
}

/**
 * Drafts that belong to the given conversation, newest first.
 * kind: 'reply' (anything that is not a forward) or 'forward'.
 */
async function findDraftsInConversation(accessToken, conversationId, kind) {
  if (!conversationId) return [];
  const safe = String(conversationId).replace(/'/g, "''");
  const response = await callGraphAPI(accessToken, 'GET', 'me/mailFolders/drafts/messages', null, {
    $filter: `conversationId eq '${safe}'`,
    $select: 'id,subject,conversationId,lastModifiedDateTime,createdDateTime,toRecipients,isDraft',
    $top: 25
  });
  const drafts = ((response && response.value) || []).filter((m) => m.isDraft !== false);
  const matching = drafts.filter((m) => {
    const isForward = FORWARD_PREFIX.test(m.subject || '');
    return kind === 'forward' ? isForward : !isForward;
  });
  matching.sort((a, b) => String(b.lastModifiedDateTime).localeCompare(String(a.lastModifiedDateTime)));
  return matching;
}

/**
 * Move superseded drafts to Deleted Items (recoverable), never the keeper.
 */
async function removeDrafts(accessToken, drafts, keepId) {
  const removed = [];
  for (const d of drafts) {
    if (!d || d.id === keepId) continue;
    try {
      await callGraphAPI(accessToken, 'POST', `me/messages/${encodeURIComponent(d.id)}/move`, {
        destinationId: 'deleteditems'
      });
      removed.push(d);
    } catch (e) {
      console.error(`Could not remove superseded draft ${d.id}: ${e.message}`);
    }
  }
  return removed;
}

/**
 * Apply a set of changes to an existing draft in place.
 * args: body, isHtml, replacements, to, cc, bcc, subject, importance,
 *       attachments, removeAttachments, replaceAttachments
 * Returns { draft, notes[] }.
 */
async function updateDraftInPlace(accessToken, draft, args) {
  const a = args || {};
  const notes = [];
  const patch = {};

  if (typeof a.body === 'string' && a.body.length > 0) {
    patch.body = replaceOwnText(draft.body, a.body, a.isHtml);
  } else if (Array.isArray(a.replacements) && a.replacements.length > 0) {
    const r = applyReplacements(draft.body, a.replacements);
    patch.body = r.body;
    if (r.missing.length) notes.push(`Not found, left unchanged: ${r.missing.map((x) => `"${x}"`).join(', ')}`);
  }

  for (const field of ['to', 'cc', 'bcc']) {
    if (a[field] !== undefined) {
      patch[`${field}Recipients`] = toRecipientList(a[field]) || [];
    }
  }
  if (a.subject !== undefined) patch.subject = a.subject;
  if (a.importance !== undefined) patch.importance = a.importance;

  let current = draft;
  if (Object.keys(patch).length > 0) {
    current = await callGraphAPI(accessToken, 'PATCH', `me/messages/${encodeURIComponent(draft.id)}`, patch);
  }

  // Attachments: remove first, then add.
  const removeNames = Array.isArray(a.removeAttachments) ? a.removeAttachments.map(String) : [];
  if (a.replaceAttachments === true || removeNames.length > 0) {
    const existing = await callGraphAPI(
      accessToken,
      'GET',
      `me/messages/${encodeURIComponent(draft.id)}/attachments`,
      null,
      { $select: 'id,name,isInline' }
    );
    for (const att of (existing && existing.value) || []) {
      const hit = a.replaceAttachments === true
        ? !att.isInline
        : removeNames.includes(att.name) || removeNames.includes(att.id);
      if (hit) {
        await callGraphAPI(
          accessToken,
          'DELETE',
          `me/messages/${encodeURIComponent(draft.id)}/attachments/${encodeURIComponent(att.id)}`
        );
        notes.push(`Removed attachment ${att.name}`);
      }
    }
  }

  const graphAttachments = await normalizeAttachments(accessToken, a.attachments);
  for (const attachment of graphAttachments) {
    await callGraphAPI(accessToken, 'POST', `me/messages/${encodeURIComponent(draft.id)}/attachments`, attachment);
    notes.push(`Added attachment ${attachment.name}`);
  }

  return { draft: current, changed: Object.keys(patch), notes };
}

function recipientsOf(message) {
  return ((message && message.toRecipients) || [])
    .map((r) => r.emailAddress && r.emailAddress.address)
    .filter(Boolean)
    .join(', ');
}

module.exports = {
  REPLY_PREFIX,
  FORWARD_PREFIX,
  toRecipientList,
  escapeHtml,
  textToHtml,
  splitHtmlBody,
  replaceOwnText,
  applyReplacements,
  findDraftsInConversation,
  removeDrafts,
  updateDraftInPlace,
  recipientsOf
};
