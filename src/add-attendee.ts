import type { SweepGraph } from './sweep.js';

/**
 * The `--add-attendee` one-shot: adds ONE attendee to ONE single event, so Exchange mails that
 * person the invite from the signed-in user. It is not an MCP tool and no-attendees mode does
 * not apply to it: the caller (James's host) asks the user before every run.
 *
 * Narrow on purpose:
 * - one strictly shaped address; no name, comment, body or any other field is written;
 * - the PATCH carries `attendees` and nothing else;
 * - refused unless the user organizes the event, it is a single (non-recurring) event, it is
 *   not cancelled and nobody but the organizer is on it yet (an update would mail them too).
 */

export class AddAttendeeError extends Error {
  constructor(
    readonly code: 'invalid_arguments',
    message: string
  ) {
    super(message);
    this.name = 'AddAttendeeError';
  }
}

export type RefusalReason =
  | 'event_unreadable'
  | 'event_cancelled'
  | 'not_single_event'
  | 'not_organizer'
  | 'address_is_organizer'
  | 'event_has_attendees';

export interface AddAttendeeOptions {
  eventId: string;
  calendarId?: string;
  address: string;
  dryRun?: boolean;
}

export interface EventFacts {
  subject: string;
  start: string;
  end: string;
  location: string;
  organizer: string;
  body: string;
  hasAttachments: boolean;
}

export type AddAttendeeOutcome =
  | { status: 'added' | 'would_add' | 'already_there'; address: string; event: EventFacts }
  | {
      status: 'refused';
      reason: RefusalReason;
      message: string;
      address: string;
      event: EventFacts;
    };

export const DEFAULT_CALENDAR = 'default';

const ADDRESS_MAX = 254;
const ADDRESS_RE = /^[A-Za-z0-9._%+-]{1,64}@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+$/;
const ID_RE = /^[A-Za-z0-9_=+.][A-Za-z0-9_=+\-.]{0,511}$/;

export function parseAddress(value: unknown): string {
  if (typeof value !== 'string' || value.length > ADDRESS_MAX || !ADDRESS_RE.test(value)) {
    throw new AddAttendeeError(
      'invalid_arguments',
      'address must be one plain email address (letters, digits, . _ % + - before the @, a dotted host after it)'
    );
  }
  return value;
}

export function parseId(name: string, value: unknown): string {
  if (typeof value !== 'string' || !ID_RE.test(value)) {
    throw new AddAttendeeError('invalid_arguments', `${name} must be a Graph id`);
  }
  return value;
}

export function eventPath(eventId: string, calendarId?: string): string {
  const event = encodeURIComponent(eventId);
  return calendarId && calendarId !== DEFAULT_CALENDAR
    ? `/me/calendars/${encodeURIComponent(calendarId)}/events/${event}`
    : `/me/events/${event}`;
}

const SELECT =
  '$select=id,subject,start,end,location,organizer,attendees,isOrganizer,isCancelled,type,bodyPreview,hasAttachments';

type GraphAttendee = {
  emailAddress?: { address?: unknown; name?: unknown };
  type?: unknown;
};

type GraphEvent = {
  id?: unknown;
  subject?: unknown;
  start?: { dateTime?: unknown; timeZone?: unknown };
  end?: { dateTime?: unknown; timeZone?: unknown };
  location?: { displayName?: unknown };
  organizer?: { emailAddress?: { address?: unknown } };
  attendees?: GraphAttendee[];
  isOrganizer?: unknown;
  isCancelled?: unknown;
  type?: unknown;
  bodyPreview?: unknown;
  hasAttachments?: unknown;
};

const text = (value: unknown): string =>
  typeof value === 'string'
    ? // eslint-disable-next-line no-control-regex -- control characters are exactly what is removed
      value.replace(/[\u0000-\u001f\u007f\u2028\u2029]+/g, ' ')
    : '';
const BODY_MAX = 200;
const addressOf = (entry: GraphAttendee | undefined): string =>
  text(entry?.emailAddress?.address).trim().toLowerCase();

function moment(value: GraphEvent['start']): string {
  const dateTime = text(value?.dateTime);
  return dateTime ? `${dateTime} ${text(value?.timeZone)}`.trim() : '';
}

function factsOf(event: GraphEvent): EventFacts {
  return {
    subject: text(event.subject),
    start: moment(event.start),
    end: moment(event.end),
    location: text(event.location?.displayName),
    organizer: text(event.organizer?.emailAddress?.address),
    body: text(event.bodyPreview).trim().slice(0, BODY_MAX),
    hasAttachments: event.hasAttachments === true,
  };
}

function refuse(
  reason: RefusalReason,
  message: string,
  address: string,
  event: EventFacts
): AddAttendeeOutcome {
  return { status: 'refused', reason, message, address, event };
}

function attendeeEntry(entry: GraphAttendee): Record<string, unknown> {
  const name = text(entry.emailAddress?.name);
  return {
    emailAddress: { address: text(entry.emailAddress?.address), ...(name ? { name } : {}) },
    type: text(entry.type) || 'required',
  };
}

export async function runAddAttendee(
  graph: SweepGraph,
  options: AddAttendeeOptions
): Promise<AddAttendeeOutcome> {
  const address = parseAddress(options.address);
  const eventId = parseId('event', options.eventId);
  const calendarId =
    options.calendarId === undefined ? undefined : parseId('calendar', options.calendarId);
  const path = eventPath(eventId, calendarId);

  const event = (await graph.request(`${path}?${SELECT}`, { method: 'GET' })) as GraphEvent | null;
  if (!event || typeof event !== 'object' || text(event.id) === '') {
    return refuse('event_unreadable', 'The event could not be read.', address, factsOf({}));
  }
  const facts = factsOf(event);
  if (event.isCancelled === true) {
    return refuse('event_cancelled', 'The event is cancelled.', address, facts);
  }
  if (event.type !== 'singleInstance') {
    return refuse(
      'not_single_event',
      'The event is part of a recurring series: an invite would reach every occurrence.',
      address,
      facts
    );
  }
  if (event.isOrganizer !== true) {
    return refuse(
      'not_organizer',
      'Alec is not the organizer of this event: only the organizer can invite people to it.',
      address,
      facts
    );
  }
  const organizer = facts.organizer.trim().toLowerCase();
  const target = address.toLowerCase();
  if (target === organizer) {
    return refuse('address_is_organizer', 'The address is the organizer itself.', address, facts);
  }
  const attendees = Array.isArray(event.attendees) ? event.attendees : [];
  if (attendees.some((entry) => addressOf(entry) === target)) {
    return { status: 'already_there', address, event: facts };
  }
  if (attendees.some((entry) => addressOf(entry) !== organizer)) {
    return refuse(
      'event_has_attendees',
      'The event already has other attendees: an update would mail them too.',
      address,
      facts
    );
  }
  if (options.dryRun === true) {
    return { status: 'would_add', address, event: facts };
  }

  const body = {
    attendees: [...attendees.map(attendeeEntry), { emailAddress: { address }, type: 'required' }],
  };
  await graph.request(path, {
    method: 'PATCH',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body),
  });
  return { status: 'added', address, event: facts };
}

/** The lines James's host shows Alec on the approval: the event, who is invited, what happens. */
export function describeLines(outcome: AddAttendeeOutcome): string[] {
  const { event } = outcome;
  const lines = [`Invite: ${outcome.address}`];
  switch (outcome.status) {
    case 'would_add':
      lines.push(`Outlook will mail the invite to ${outcome.address} from Alec's account.`);
      break;
    case 'already_there':
      lines.push('Already an attendee: nothing would be sent.');
      break;
    case 'refused':
      lines.push(`Refused: ${outcome.message}`);
      break;
    case 'added':
      lines.push('Invite sent.');
      break;
  }
  lines.push(`Event: ${event.subject || '(no title)'}`);
  if (event.start || event.end) lines.push(`When: ${event.start} to ${event.end}`);
  if (event.location) lines.push(`Where: ${event.location}`);
  if (event.organizer) lines.push(`Organizer: ${event.organizer}`);
  lines.push(`Body (the invite carries all of it): ${event.body || '(empty)'}`);
  if (event.hasAttachments) lines.push('Attachments: yes, the invite carries them');
  return lines;
}
