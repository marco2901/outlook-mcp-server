/**
 * Calendar module for Outlook MCP server
 */
const handleListEvents = require('./list');
const handleDeclineEvent = require('./decline');
const handleAcceptEvent = require('./accept');
const handleCreateEvent = require('./create');
const handleUpdateEvent = require('./update');
const handleCancelEvent = require('./cancel');
const handleDeleteEvent = require('./delete');

// Calendar tool definitions
const calendarTools = [
  {
    name: "list-events",
    description: "Lists upcoming events from your calendar",
    inputSchema: {
      type: "object",
      properties: {
        count: {
          type: "number",
          description: "Number of events to retrieve (default: 10, max: 50)"
        },
        startDateTime: {
          type: "string",
          description: "ISO 8601 start date/time for the query range (default: now)"
        },
        endDateTime: {
          type: "string",
          description: "ISO 8601 end date/time for the query range (default: startDateTime + 30 days)"
        }
      },
      required: []
    },
    handler: handleListEvents
  },
  {
    name: "accept-event",
    description: "Accepts a calendar event (meeting invitation)",
    inputSchema: {
      type: "object",
      properties: {
        eventId: {
          type: "string",
          description: "The ID of the event to accept"
        },
        comment: {
          type: "string",
          description: "Optional comment sent to the organizer"
        }
      },
      required: ["eventId"]
    },
    handler: handleAcceptEvent
  },
  {
    name: "decline-event",
    description: "Declines a calendar event",
    inputSchema: {
      type: "object",
      properties: {
        eventId: {
          type: "string",
          description: "The ID of the event to decline"
        },
        comment: {
          type: "string",
          description: "Optional comment for declining the event"
        }
      },
      required: ["eventId"]
    },
    handler: handleDeclineEvent
  },
  {
    name: "create-event",
    description: "Creates a new calendar event",
    inputSchema: {
      type: "object",
      properties: {
        subject: {
          type: "string",
          description: "The subject of the event"
        },
        start: {
          type: "string",
          description: "The start time of the event in ISO 8601 format"
        },
        end: {
          type: "string",
          description: "The end time of the event in ISO 8601 format"
        },
        attendees: {
          type: "array",
          items: {
            type: "string"
          },
          description: "List of attendee email addresses"
        },
        body: {
          type: "string",
          description: "Optional body content for the event (HTML)."
        },
        location: {
          type: "string",
          description: "Optional location of the event (address, room name, meeting URL, …). Goes into the calendar entry's 'Location' field — do NOT smuggle the location into the body."
        }
      },
      required: ["subject", "start", "end"]
    },
    handler: handleCreateEvent
  },
  {
    name: "update-event",
    description:
      "Updates fields of an existing calendar event via PATCH. Only the fields you pass are changed. " +
      "Use this to reschedule (start/end), change subject/location/body/importance, or replace the attendee list. " +
      "To remove an optional field entirely pass clearBody=true, clearLocation=true, or clearAttendees=true.",
    inputSchema: {
      type: "object",
      properties: {
        eventId: {
          type: "string",
          description: "The ID of the event to update (from list-events)."
        },
        subject: { type: "string", description: "New subject." },
        start: { type: "string", description: "New start time (ISO 8601, or {dateTime,timeZone})." },
        end: { type: "string", description: "New end time (ISO 8601, or {dateTime,timeZone})." },
        body: { type: "string", description: "New body content (HTML)." },
        clearBody: { type: "boolean", description: "Remove the body entirely." },
        location: { type: "string", description: "New location (Location field, not body)." },
        clearLocation: { type: "boolean", description: "Remove the location entirely." },
        attendees: {
          type: "array",
          items: { type: "string" },
          description: "REPLACES the full attendee list with these email addresses (Graph treats attendees as full replace on PATCH)."
        },
        clearAttendees: { type: "boolean", description: "Remove all attendees." },
        importance: { type: "string", enum: ["low", "normal", "high"], description: "New importance." }
      },
      required: ["eventId"]
    },
    handler: handleUpdateEvent
  },
  {
    name: "cancel-event",
    description: "Cancels a calendar event",
    inputSchema: {
      type: "object",
      properties: {
        eventId: {
          type: "string",
          description: "The ID of the event to cancel"
        },
        comment: {
          type: "string",
          description: "Optional comment for cancelling the event"
        }
      },
      required: ["eventId"]
    },
    handler: handleCancelEvent
  },
  {
    name: "delete-event",
    description: "Deletes a calendar event",
    inputSchema: {
      type: "object",
      properties: {
        eventId: {
          type: "string",
          description: "The ID of the event to delete"
        }
      },
      required: ["eventId"]
    },
    handler: handleDeleteEvent
  }
];

module.exports = {
  calendarTools,
  handleListEvents,
  handleAcceptEvent,
  handleDeclineEvent,
  handleCreateEvent,
  handleUpdateEvent,
  handleCancelEvent,
  handleDeleteEvent
};
