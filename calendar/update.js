/**
 * Update an existing calendar event via PATCH /me/events/{id}.
 *
 * Only fields the caller provides are sent — Graph only touches those.
 * Explicit removal is supported for optional fields via clearBody /
 * clearLocation / clearAttendees flags (analogous to tasks/update.js).
 */
const { callGraphAPI } = require('../utils/graph-api');
const { ensureAuthenticated } = require('../auth');
const { DEFAULT_TIMEZONE } = require('../config');

function buildDateTimeTZ(value) {
  if (value === undefined) return undefined;
  // Accepts raw ISO string OR { dateTime, timeZone } — same tolerance as create-event.
  return {
    dateTime: value.dateTime || value,
    timeZone: value.timeZone || DEFAULT_TIMEZONE
  };
}

async function handleUpdateEvent(args) {
  const a = args || {};
  const eventId = a.eventId;

  if (!eventId) {
    return {
      content: [{ type: 'text', text: 'eventId is required to update an event.' }]
    };
  }

  const payload = {};

  if (a.subject !== undefined) payload.subject = a.subject;
  if (a.importance !== undefined) payload.importance = a.importance;

  if (a.start !== undefined) payload.start = buildDateTimeTZ(a.start);
  if (a.end !== undefined) payload.end = buildDateTimeTZ(a.end);

  // Body — either update or clear
  if (a.clearBody) {
    payload.body = { contentType: 'HTML', content: '' };
  } else if (a.body !== undefined) {
    payload.body = { contentType: 'HTML', content: a.body };
  }

  // Location — either update or clear
  if (a.clearLocation) {
    payload.location = { displayName: '' };
  } else if (a.location !== undefined) {
    payload.location = { displayName: a.location };
  }

  // Attendees — either replace or clear. Graph treats attendees as a full
  // replace on PATCH (not merge), so passing an array overwrites the list.
  if (a.clearAttendees) {
    payload.attendees = [];
  } else if (Array.isArray(a.attendees)) {
    payload.attendees = a.attendees.map((email) => ({
      emailAddress: { address: email },
      type: 'required'
    }));
  }

  if (Object.keys(payload).length === 0) {
    return {
      content: [{ type: 'text', text: 'No fields to update. Provide at least one of: subject, start, end, body, location, attendees, importance (or clearBody/clearLocation/clearAttendees=true).' }]
    };
  }

  try {
    const accessToken = await ensureAuthenticated();
    const endpoint = `me/events/${encodeURIComponent(eventId)}`;
    const updated = await callGraphAPI(accessToken, 'PATCH', endpoint, payload);

    const changedFields = Object.keys(payload).join(', ');
    return {
      content: [{
        type: 'text',
        text:
          `Event updated (${changedFields}).\n\n` +
          `Subject: ${updated.subject || '(unchanged)'}\n` +
          `ID:      ${updated.id}` +
          (updated.start ? `\nStart:   ${updated.start.dateTime} (${updated.start.timeZone})` : '') +
          (updated.end ? `\nEnd:     ${updated.end.dateTime} (${updated.end.timeZone})` : '') +
          (updated.location && updated.location.displayName ? `\nLocation:${updated.location.displayName}` : '')
      }]
    };
  } catch (error) {
    if (error.message === 'Authentication required') {
      return {
        content: [{
          type: 'text',
          text: "Authentication required. Please use the 'authenticate' tool first."
        }]
      };
    }
    return {
      content: [{ type: 'text', text: `Error updating event: ${error.message}` }]
    };
  }
}

module.exports = handleUpdateEvent;
