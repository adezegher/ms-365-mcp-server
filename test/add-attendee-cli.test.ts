import { describe, expect, it, vi } from 'vitest';

vi.mock('../src/logger.js', () => ({
  default: { info: vi.fn(), error: vi.fn(), warn: vi.fn() },
}));

describe('--add-attendee on the real command line', () => {
  it('reads the flags the host passes, in the --flag=value and the separate form', async () => {
    const argv = process.argv;
    try {
      process.argv = [
        'node',
        'ms-365-mcp-server',
        '--add-attendee',
        '--dry-run',
        '--event=e1',
        '--calendar',
        'default',
        '--address=a@b.co',
      ];
      vi.resetModules();
      const { parseArgs } = await import('../src/cli.js');
      expect(parseArgs()).toMatchObject({
        addAttendee: true,
        dryRun: true,
        event: 'e1',
        calendar: 'default',
        address: 'a@b.co',
      });
    } finally {
      process.argv = argv;
    }
  });
});
