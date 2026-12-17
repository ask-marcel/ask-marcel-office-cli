import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import type { BrowserAuthApi, BrowserAuthConfig, ContextLike } from './browser-auth.ts';
import { createBrowserAuthFromApi } from './browser-auth.ts';

// A computer with little free memory can need more than 15 s to start a browser.
// The launch limit is 60 s, for all the browsers that a launch tries, and
// Playwright gets it too: without it, Playwright let a late browser open after
// the capture gave up, and nothing closed that browser.

type Channel = 'msedge' | 'chrome' | 'bundled';
type Start = { readonly channel: Channel; readonly timeout: number | undefined };
type FakeLaunch = { readonly api: BrowserAuthApi; readonly starts: Start[] };

const fakeLaunch = (launch: (channel: Channel) => Promise<ContextLike>): FakeLaunch => {
  const starts: Start[] = [];
  const api: BrowserAuthApi = {
    launchPersistentContext: async (_profileDir, options) => {
      const channel = options.channel ?? 'bundled';
      starts.push({ channel, timeout: options.timeout });
      return launch(channel);
    },
  };
  return { api, starts };
};

const notInstalled = async (): Promise<ContextLike> => Promise.reject(new Error('the browser is not installed'));

const playwrightTimeout = (): Error => Object.assign(new Error('Timeout 60000ms exceeded.'), { name: 'TimeoutError' });

const after = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

const configWith = (overrides: Partial<BrowserAuthConfig> = {}): BrowserAuthConfig => ({
  logger: createLoggerFake(),
  fs: createFileSystemFake(),
  profileDir: '/virtual/profile',
  pollIntervalMs: 1,
  elevatedRecaptureTimeoutMs: 1,
  ...overrides,
});

const setLaunchVariable = (value: string | undefined): void => {
  if (value === undefined) delete process.env['ASKMARCEL_LAUNCH_TIMEOUT_MS'];
  else process.env['ASKMARCEL_LAUNCH_TIMEOUT_MS'] = value;
};

const withLaunchVariable = async (value: string | undefined, run: () => Promise<unknown>): Promise<void> => {
  const previous = process.env['ASKMARCEL_LAUNCH_TIMEOUT_MS'];
  setLaunchVariable(value);
  try {
    await run();
  } finally {
    setLaunchVariable(previous);
  }
};

describe('the launch limit of the browser', () => {
  it.each([
    ['no variable', undefined, 60_000],
    ['ASKMARCEL_LAUNCH_TIMEOUT_MS=90000', '90000', 90_000],
    ['a variable that is not a number', 'soon', 60_000],
    ['a variable of zero', '0', 60_000],
    ['a variable with no end', 'Infinity', 60_000],
  ] as const)('with %s, gives Playwright the limit', async (_name, value, limit) => {
    const { api, starts } = fakeLaunch(notInstalled);
    await withLaunchVariable(value, () =>
      createBrowserAuthFromApi(api, configWith())
        .acquireElevatedToken()
        .catch(() => undefined)
    );
    expect(starts.map((start) => start.channel)).toEqual(['msedge', 'chrome', 'bundled']);
    for (const start of starts) {
      expect(start.timeout).toBeLessThanOrEqual(limit);
      expect(start.timeout).toBeGreaterThan(limit - 5_000);
    }
  });

  it('gives a browser only the time that the missing browsers before it left', async () => {
    const { api, starts } = fakeLaunch(async () => {
      await after(20);
      return notInstalled();
    });
    await createBrowserAuthFromApi(api, configWith({ elevatedLaunchTimeoutMs: 5_000 }))
      .acquireElevatedToken()
      .catch(() => undefined);
    const [edge, chrome, bundled] = starts.map((start) => start.timeout ?? 0);
    expect(chrome).toBeLessThan(edge ?? 0);
    expect(bundled).toBeLessThan(chrome ?? 0);
  });

  it('never gives Playwright a limit of zero, which means no limit', async () => {
    const { api, starts } = fakeLaunch(async () => {
      await after(15);
      return notInstalled();
    });
    await createBrowserAuthFromApi(api, configWith({ elevatedLaunchTimeoutMs: 10 })).acquireElevatedToken();
    await after(80);
    expect(starts.at(-1)).toEqual({ channel: 'bundled', timeout: 1 });
  });

  it.each([
    ['msedge', ['msedge']],
    ['bundled', ['msedge', 'chrome', 'bundled']],
  ] as const)('reports a launch timeout when Playwright stops %s at the limit, and starts no other browser', async (slow, expected) => {
    const { api, starts } = fakeLaunch(async (channel) => (channel === slow ? Promise.reject(playwrightTimeout()) : notInstalled()));
    const result = await createBrowserAuthFromApi(api, configWith()).acquireElevatedToken();
    expect(result).toEqual({ ok: false, reason: 'launch_timeout' });
    expect(starts.map((start) => start.channel)).toEqual([...expected]);
  });
});

describe('a browser that opens after the launch limit', () => {
  // A launch that ends only when the test says so, after the capture gave up.
  const lateLaunch = async (end: (late: PromiseWithResolvers<ContextLike>) => void): Promise<unknown> => {
    const late = Promise.withResolvers<ContextLike>();
    const { api } = fakeLaunch(() => late.promise);
    const result = await createBrowserAuthFromApi(api, configWith({ elevatedLaunchTimeoutMs: 10 })).acquireElevatedToken();
    end(late);
    await after(5);
    return result;
  };
  const lateContext = (close: () => Promise<void>): ContextLike => ({
    newPage: async () => Promise.reject(new Error('no page opens in a late browser')),
    clearCookies: async () => Promise.reject(new Error('no cookie is cleared in a late browser')),
    close,
  });

  it('is closed, so it does not keep the browser profile', async () => {
    let closed = 0;
    const context = lateContext(async () => {
      closed += 1;
    });
    const result = await lateLaunch((late) => late.resolve(context));
    expect(result).toEqual({ ok: false, reason: 'launch_timeout' });
    expect(closed).toBe(1);
  });

  it.each([
    ['does not close', (late: PromiseWithResolvers<ContextLike>) => late.resolve(lateContext(async () => Promise.reject(new Error('close failed'))))],
    ['fails to open in the end', (late: PromiseWithResolvers<ContextLike>) => late.reject(playwrightTimeout())],
  ] as const)('causes no crash when it %s', async (_name, end) => {
    const unhandled: unknown[] = [];
    const record = (reason: unknown): void => {
      unhandled.push(reason);
    };
    process.on('unhandledRejection', record);
    try {
      expect(await lateLaunch(end)).toEqual({ ok: false, reason: 'launch_timeout' });
    } finally {
      process.off('unhandledRejection', record);
    }
    expect(unhandled).toEqual([]);
  });
});
