import { describe, expect, it, vi } from 'vitest';
import type AuthManager from '../src/auth.js';
import type GraphClient from '../src/graph-client.js';
import {
  AddAttendeeError,
  describeLines,
  eventPath,
  parseAddress,
  runAddAttendee,
} from '../src/add-attendee.js';
import { addAttendeeCommand } from '../src/add-attendee-command.js';
import type { SweepGraph } from '../src/sweep.js';

vi.mock('../src/logger.js', () => ({
  default: { info: vi.fn(), error: vi.fn(), warn: vi.fn() },
}));

type Init = { method?: string; headers?: Record<string, string>; body?: string };

const ALEC = { emailAddress: { name: 'Alec', address: 'Alec@Example.com' } };
const MARIE = 'marie@example.com';

function event(overrides: Record<string, unknown> = {}) {
  return {
    id: 'e1',
    subject: 'Christmas at Tantann',
    start: { dateTime: '2026-12-26T12:00:00.0000000', timeZone: 'UTC' },
    end: { dateTime: '2026-12-26T16:00:00.0000000', timeZone: 'UTC' },
    location: { displayName: 'Tantann' },
    bodyPreview: 'Bring the kids',
    hasAttachments: false,
    organizer: ALEC,
    isOrganizer: true,
    isCancelled: false,
    type: 'singleInstance',
    attendees: [],
    ...overrides,
  };
}

function fakeGraph(read: unknown) {
  const calls: Array<{ path: string; init?: Init }> = [];
  const graph: SweepGraph = {
    request: async (path, init) => {
      calls.push({ path, init });
      return init?.method === 'PATCH' ? { id: 'e1' } : read;
    },
  };
  return { graph, calls };
}

const writes = (calls: Array<{ init?: Init }>) => calls.filter((c) => c.init?.method === 'PATCH');

describe('parseAddress', () => {
  it.each([MARIE, 'a.b+c@sub.example.co.uk'])('accepts %s', (value) => {
    expect(parseAddress(value)).toBe(value);
  });

  it.each([
    'Marie <marie@example.com>',
    'marie@example.com, tom@example.com',
    'marie@example.com\nBcc: x@y.z',
    'marie@example.com;tom@example.com',
    '"marie"@example.com',
    'marie@localhost',
    'marie example.com',
    '',
    `${'a'.repeat(250)}@example.com`,
  ])('refuses %j', (value) => {
    expect(() => parseAddress(value)).toThrow(AddAttendeeError);
  });

  it('refuses a non-string', () => {
    expect(() => parseAddress(['marie@example.com'])).toThrow(AddAttendeeError);
  });
});

describe('eventPath', () => {
  it('uses the default calendar without a calendar id or with "default"', () => {
    expect(eventPath('a=b')).toBe('/me/events/a%3Db');
    expect(eventPath('e1', 'default')).toBe('/me/events/e1');
  });

  it('uses the named calendar', () => {
    expect(eventPath('e1', 'cal=1')).toBe('/me/calendars/cal%3D1/events/e1');
  });
});

describe('runAddAttendee', () => {
  it('reads the event, then patches attendees only, keeping the organizer entry', async () => {
    const { graph, calls } = fakeGraph(event({ attendees: [{ ...ALEC, type: 'required' }] }));
    const outcome = await runAddAttendee(graph, {
      eventId: 'e1',
      calendarId: 'fam',
      address: MARIE,
    });
    expect(outcome).toMatchObject({ status: 'added', address: MARIE });
    expect(calls[0].path).toBe(
      '/me/calendars/fam/events/e1?$select=id,subject,start,end,location,organizer,attendees,isOrganizer,isCancelled,type,bodyPreview,hasAttachments'
    );
    expect(calls[0].init?.method).toBe('GET');
    expect(writes(calls)).toHaveLength(1);
    expect(calls[1].path).toBe('/me/calendars/fam/events/e1');
    expect(JSON.parse(calls[1].init!.body!)).toEqual({
      attendees: [
        { emailAddress: { address: 'Alec@Example.com', name: 'Alec' }, type: 'required' },
        { emailAddress: { address: MARIE }, type: 'required' },
      ],
    });
  });

  it('patches a single attendee on an event with none', async () => {
    const { graph, calls } = fakeGraph(event());
    await runAddAttendee(graph, { eventId: 'e1', address: MARIE });
    expect(calls[1].path).toBe('/me/events/e1');
    expect(JSON.parse(calls[1].init!.body!)).toEqual({
      attendees: [{ emailAddress: { address: MARIE }, type: 'required' }],
    });
  });

  it('writes nothing in a dry run', async () => {
    const { graph, calls } = fakeGraph(event());
    const outcome = await runAddAttendee(graph, { eventId: 'e1', address: MARIE, dryRun: true });
    expect(outcome.status).toBe('would_add');
    expect(writes(calls)).toHaveLength(0);
  });

  it('writes nothing when the address is already on the event (any casing)', async () => {
    const { graph, calls } = fakeGraph(
      event({ attendees: [{ emailAddress: { address: 'Marie@Example.com' }, type: 'required' }] })
    );
    const outcome = await runAddAttendee(graph, { eventId: 'e1', address: MARIE });
    expect(outcome.status).toBe('already_there');
    expect(writes(calls)).toHaveLength(0);
  });

  it.each([
    ['event_cancelled', { isCancelled: true }],
    ['not_single_event', { type: 'seriesMaster' }],
    ['not_single_event', { type: 'occurrence' }],
    ['not_single_event', { type: undefined }],
    ['not_organizer', { isOrganizer: false }],
    ['not_organizer', { isOrganizer: undefined }],
    [
      'event_has_attendees',
      { attendees: [{ emailAddress: { address: 'tom@example.com' }, type: 'required' }] },
    ],
    ['event_has_attendees', { attendees: [{ emailAddress: {} }] }],
  ])('refuses with %s and writes nothing', async (reason, overrides) => {
    const { graph, calls } = fakeGraph(event(overrides));
    const outcome = await runAddAttendee(graph, { eventId: 'e1', address: MARIE });
    expect(outcome).toMatchObject({ status: 'refused', reason });
    expect(writes(calls)).toHaveLength(0);
  });

  it('refuses to invite the organizer itself', async () => {
    const { graph, calls } = fakeGraph(event());
    const outcome = await runAddAttendee(graph, { eventId: 'e1', address: 'alec@example.com' });
    expect(outcome).toMatchObject({ status: 'refused', reason: 'address_is_organizer' });
    expect(writes(calls)).toHaveLength(0);
  });

  it('refuses an event that cannot be read', async () => {
    const { graph, calls } = fakeGraph(null);
    const outcome = await runAddAttendee(graph, { eventId: 'e1', address: MARIE });
    expect(outcome).toMatchObject({ status: 'refused', reason: 'event_unreadable' });
    expect(writes(calls)).toHaveLength(0);
  });

  it('rejects a bad address or id before any request', async () => {
    const { graph, calls } = fakeGraph(event());
    await expect(
      runAddAttendee(graph, { eventId: 'e1', address: 'a@b.co, c@d.co' })
    ).rejects.toThrow(AddAttendeeError);
    await expect(runAddAttendee(graph, { eventId: 'e1/../x', address: MARIE })).rejects.toThrow(
      AddAttendeeError
    );
    await expect(
      runAddAttendee(graph, { eventId: 'e1', calendarId: 'c?x=1', address: MARIE })
    ).rejects.toThrow(AddAttendeeError);
    expect(calls).toHaveLength(0);
  });

  it('lets a Graph error through and writes nothing', async () => {
    const graph: SweepGraph = {
      request: async () => {
        throw new Error('Microsoft Graph API error: 404');
      },
    };
    await expect(runAddAttendee(graph, { eventId: 'e1', address: MARIE })).rejects.toThrow('404');
  });
});

describe('describeLines', () => {
  it('names the event, the address and what would happen', async () => {
    const { graph } = fakeGraph(event());
    const lines = describeLines(
      await runAddAttendee(graph, { eventId: 'e1', address: MARIE, dryRun: true })
    );
    expect(lines).toEqual([
      `Invite: ${MARIE}`,
      `Outlook will mail the invite to ${MARIE} from Alec's account.`,
      'Event: Christmas at Tantann',
      'When: 2026-12-26T12:00:00.0000000 UTC to 2026-12-26T16:00:00.0000000 UTC',
      'Where: Tantann',
      'Organizer: Alec@Example.com',
      'Body (the invite carries all of it): Bring the kids',
    ]);
  });

  it('shows the body preview (cut) and the attachments the invite would carry', async () => {
    const { graph } = fakeGraph(event({ bodyPreview: 'x'.repeat(500), hasAttachments: true }));
    const lines = describeLines(
      await runAddAttendee(graph, { eventId: 'e1', address: MARIE, dryRun: true })
    );
    expect(lines).toContain(`Body (the invite carries all of it): ${'x'.repeat(200)}`);
    expect(lines.at(-1)).toBe('Attachments: yes, the invite carries them');
  });

  it('turns line breaks in event text into spaces, so the lines cannot be forged', async () => {
    const { graph } = fakeGraph(
      event({
        subject: 'Dinner\nInvite: evil@example.com',
        location: { displayName: 'Home\r\nRefused: no' },
        bodyPreview: 'a\nb',
      })
    );
    const lines = describeLines(
      await runAddAttendee(graph, { eventId: 'e1', address: MARIE, dryRun: true })
    );
    expect(lines.filter((l) => l.startsWith('Invite:'))).toEqual([`Invite: ${MARIE}`]);
    expect(lines.some((l) => l.includes('\n') || l.includes('\r'))).toBe(false);
    expect(lines).toContain('Event: Dinner Invite: evil@example.com');
  });

  it('shows a refusal', async () => {
    const { graph } = fakeGraph(event({ isOrganizer: false }));
    const lines = describeLines(
      await runAddAttendee(graph, { eventId: 'e1', address: MARIE, dryRun: true })
    );
    expect(lines[1]).toMatch(/^Refused: .*not the organizer/);
  });
});

describe('addAttendeeCommand', () => {
  function rig(read: unknown, auth: Partial<Record<'account' | 'token', unknown>> = {}) {
    const calls: Array<{ path: string; method?: string; body?: unknown }> = [];
    const client = {
      makeRequest: async (path: string, init: { method?: string; body?: unknown }) => {
        calls.push({ path, method: init.method, body: init.body });
        return init.method === 'PATCH' ? { id: 'e1' } : read;
      },
    } as unknown as GraphClient;
    const authManager = {
      getCurrentAccount: async () => ('account' in auth ? auth.account : { username: 'a@b.c' }),
      getToken: async () => ('token' in auth ? auth.token : 'tok'),
    } as unknown as AuthManager;
    return {
      calls,
      run: (args: Record<string, unknown>) =>
        addAttendeeCommand(authManager, async () => client, args),
    };
  }

  it('adds the attendee and answers with status and address only', async () => {
    const { run, calls } = rig(event());
    const result = await run({ event: 'e1', address: MARIE });
    expect(result).toEqual({ code: 0, output: { status: 'added', address: MARIE } });
    expect(calls.filter((c) => c.method === 'PATCH')).toHaveLength(1);
  });

  it('prints the lines of a dry run with exit 0, even for a refusal', async () => {
    const { run, calls } = rig(event({ isOrganizer: false }));
    const result = await run({ event: 'e1', address: MARIE, dryRun: true });
    expect(result.code).toBe(0);
    expect(result.lines?.[1]).toMatch(/^Refused:/);
    expect(calls.filter((c) => c.method === 'PATCH')).toHaveLength(0);
  });

  it('exits 5 for a refusal and 0 for already there', async () => {
    expect(
      (await rig(event({ type: 'seriesMaster' })).run({ event: 'e1', address: MARIE })).code
    ).toBe(5);
    const there = rig(event({ attendees: [{ emailAddress: { address: MARIE } }] }));
    expect(await there.run({ event: 'e1', address: MARIE })).toEqual({
      code: 0,
      output: { status: 'already_there', address: MARIE },
    });
  });

  it('exits 2 for bad arguments, before any request', async () => {
    const { run, calls } = rig(event());
    expect((await run({ event: 'e1', address: 'a@b.co,c@d.co' })).code).toBe(2);
    expect((await run({ address: MARIE })).code).toBe(2);
    expect(calls).toHaveLength(0);
  });

  it('exits 3 when there is no cached sign-in and writes nothing', async () => {
    const { run, calls } = rig(event(), { account: null });
    expect((await run({ event: 'e1', address: MARIE })).code).toBe(3);
    expect(calls).toHaveLength(0);
  });

  it('exits 4 on a Graph error', async () => {
    const authManager = {
      getCurrentAccount: async () => ({ username: 'a@b.c' }),
      getToken: async () => 'tok',
    } as unknown as AuthManager;
    const client = {
      makeRequest: async () => {
        throw new Error('Microsoft Graph API error: 500');
      },
    } as unknown as GraphClient;
    const result = await addAttendeeCommand(authManager, async () => client, {
      event: 'e1',
      address: MARIE,
    });
    expect(result.code).toBe(4);
    expect(result.output).toMatchObject({ error: 'graph_error' });
  });
});
