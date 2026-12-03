import type AuthManager from './auth.js';
import type GraphClient from './graph-client.js';
import {
  AddAttendeeError,
  describeLines,
  runAddAttendee,
  type AddAttendeeOptions,
} from './add-attendee.js';
import { cachedSignIn, graphClientAdapter, isSignInError, SWEEP_EXIT } from './sweep-command.js';

/** Exit codes of `--add-attendee`: those of `--sweep`, plus 5 when the event is refused. */
export const ADD_ATTENDEE_EXIT = { ...SWEEP_EXIT, refused: 5 } as const;

export interface AddAttendeeCommandArgs {
  event?: unknown;
  calendar?: unknown;
  address?: unknown;
  dryRun?: unknown;
}

export interface AddAttendeeCommandResult {
  code: number;
  /** printed as one JSON line, or as `lines` when set (a dry run, for a human) */
  output: Record<string, unknown>;
  lines?: string[];
}

/**
 * The `--add-attendee` one-shot: never throws, never prompts. A dry run (`--dry-run`) reads the
 * event, writes nothing and answers with the lines a person approves on; it exits 0 even when
 * the event would be refused, so the refusal is shown in the lines. A real run's JSON carries no
 * event text, only the status and the address.
 */
export async function addAttendeeCommand(
  authManager: AuthManager,
  makeGraphClient: () => Promise<GraphClient>,
  args: AddAttendeeCommandArgs
): Promise<AddAttendeeCommandResult> {
  const dryRun = args.dryRun === true;
  const options: AddAttendeeOptions = {
    eventId: args.event as string,
    ...(args.calendar !== undefined ? { calendarId: args.calendar as string } : {}),
    address: args.address as string,
    dryRun,
  };

  const signedIn = await cachedSignIn(authManager);
  if ('code' in signedIn) return signedIn;

  try {
    const graph = graphClientAdapter(await makeGraphClient(), signedIn.token);
    const outcome = await runAddAttendee(graph, options);
    if (dryRun) {
      return { code: ADD_ATTENDEE_EXIT.ok, output: {}, lines: describeLines(outcome) };
    }
    if (outcome.status === 'refused') {
      return {
        code: ADD_ATTENDEE_EXIT.refused,
        output: { status: 'refused', reason: outcome.reason, message: outcome.message },
      };
    }
    return {
      code: ADD_ATTENDEE_EXIT.ok,
      output: { status: outcome.status, address: outcome.address },
    };
  } catch (error) {
    if (error instanceof AddAttendeeError) {
      return {
        code: ADD_ATTENDEE_EXIT.invalidArguments,
        output: { error: 'invalid_arguments', message: error.message },
      };
    }
    if (isSignInError(error)) {
      return {
        code: ADD_ATTENDEE_EXIT.notSignedIn,
        output: { error: 'not_signed_in', message: (error as Error).message },
      };
    }
    return {
      code: ADD_ATTENDEE_EXIT.graphError,
      output: { error: 'graph_error', message: (error as Error).message },
    };
  }
}
