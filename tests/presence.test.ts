import { describe, expect, it, vi } from 'vitest';
import { McpToolError } from '@chrischall/mcp-utils';
import { ChatServiceClient } from '../src/chatsvc.js';
import { DEFAULT_PRESENCE_REGION, parsePresenceResponse, presenceUrl, zoneOf } from '../src/presence.js';

// Invented people only: no real names, addresses, MRIs or tenant ids.
const A = '8:orgid:00000000-0000-0000-0000-00000000aaa1';
const B = '8:orgid:00000000-0000-0000-0000-00000000aaa2';
/** 2026-07-01T16:00:00Z — EDT (UTC-4) in New York. */
const NOW = Date.UTC(2026, 6, 1, 16, 0, 0);

function jwt(secondsFromNow = 3600): string {
  const b64 = (o: unknown) => Buffer.from(JSON.stringify(o)).toString('base64url');
  return `${b64({ alg: 'none' })}.${b64({ exp: Math.floor(Date.now() / 1000) + secondsFromNow, oid: 'x' })}.x`;
}

type FetchMock = ReturnType<typeof vi.fn<(input: RequestInfo | URL, init?: RequestInit) => Promise<Response>>>;

function client(fetchImpl: FetchMock, capture: () => Promise<string> = async () => jwt(), extraEnv: Record<string, string> = {}) {
  return new ChatServiceClient({
    env: { TEAMS_TOKEN_CACHE: 'false', ...extraEnv },
    captureToken: capture,
    fetchImpl: fetchImpl as unknown as typeof fetch,
  });
}

describe('presenceUrl', () => {
  it('is the unified presence service behind the New Teams host the chat token is already sent to', () => {
    expect(presenceUrl({})).toBe(`https://teams.cloud.microsoft/ups/${DEFAULT_PRESENCE_REGION}/v1/presence/getpresence/`);
  });

  it('follows the chat-service region (TEAMS_CHATSVC_REGION), encoded', () => {
    expect(DEFAULT_PRESENCE_REGION).toBe('amer');
    expect(presenceUrl({ TEAMS_CHATSVC_REGION: 'emea' })).toBe('https://teams.cloud.microsoft/ups/emea/v1/presence/getpresence/');
    expect(presenceUrl({ TEAMS_CHATSVC_REGION: 'a/b' })).toContain('/ups/a%2Fb/');
  });
});

describe('zoneOf', () => {
  it('accepts an IANA zone and maps common Windows zone names', () => {
    expect(zoneOf('Europe/London')).toBe('Europe/London');
    expect(zoneOf('Eastern Standard Time')).toBe('America/New_York');
    expect(zoneOf('Pacific Standard Time')).toBe('America/Los_Angeles');
    expect(zoneOf('Nowhere Standard Time')).toBeUndefined();
    expect(zoneOf(undefined)).toBeUndefined();
  });
});

describe('parsePresenceResponse', () => {
  it('reads availability, activity, last seen and the working-hours time zone, with the local time now', () => {
    const out = parsePresenceResponse(
      [
        {
          mri: A,
          presence: {
            availability: 'Away',
            activity: 'Away',
            lastActiveTime: '2026-07-01T14:30:00Z',
            calendarData: { workingHours: { timeZone: { name: 'Eastern Standard Time' } } },
          },
        },
        { mri: B, presence: { availability: 'Available', activity: 'Available' } },
      ],
      NOW,
    );
    expect(out).toEqual([
      {
        mri: A,
        availability: 'Away',
        activity: 'Away',
        lastSeen: '2026-07-01T14:30:00.000Z',
        timeZone: 'America/New_York',
        localTime: '2026-07-01T12:00:00.000-04:00',
      },
      { mri: B, availability: 'Available', activity: 'Available' },
    ]);
  });

  it('never throws on shape, and skips entries with no MRI', () => {
    expect(parsePresenceResponse(null, NOW)).toEqual([]);
    expect(parsePresenceResponse({ value: [{ presence: {} }, 3, { mri: A }] }, NOW)).toEqual([{ mri: A }]);
  });
});

describe('ChatServiceClient.getPresence', () => {
  it('POSTs the MRIs with the chat-service bearer to the presence URL, never following a redirect', async () => {
    const token = jwt();
    const fetchImpl: FetchMock = vi.fn(async () =>
      new Response(JSON.stringify([{ mri: A, presence: { availability: 'Busy' } }]), { status: 200 }),
    );
    const out = await client(fetchImpl, async () => token).getPresence([A]);
    expect(out).toEqual([{ mri: A, availability: 'Busy' }]);
    const [url, init] = fetchImpl.mock.calls[0];
    expect(String(url)).toBe(presenceUrl({}));
    expect(init?.method).toBe('POST');
    expect(init?.redirect).toBe('error');
    expect(new Headers(init?.headers).get('authorization')).toBe(`Bearer ${token}`);
    expect(JSON.parse(String(init?.body))).toEqual([{ mri: A }]);
  });

  it('asks nothing for no MRIs', async () => {
    const fetchImpl: FetchMock = vi.fn();
    await expect(client(fetchImpl).getPresence([])).resolves.toEqual([]);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('reports a refused token without re-capturing — a presence 401 says nothing about the chat token', async () => {
    const capture = vi.fn(async () => jwt());
    const fetchImpl: FetchMock = vi.fn(async () => new Response('no', { status: 401 }));
    const err = await client(fetchImpl, capture).getPresence([A]).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(McpToolError);
    expect((err as McpToolError).message).toMatch(/presence/i);
    expect((err as McpToolError).message).toContain('401');
    expect(capture).toHaveBeenCalledTimes(1);
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });
});
