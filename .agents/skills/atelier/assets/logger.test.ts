/*
 * Test for the shipped Winston adapter. Copy it alongside logger.ts into src/infra/, whose coverage
 * tier an untested adapter fails.
 */
import { describe, expect, test } from 'bun:test';
import { Writable } from 'node:stream';
import { transports } from 'winston';
import type { Logger } from '../use-cases/ports/logger.ts';
import { createWinstonLogger } from './logger.ts';

type Written = { readonly logger: Logger; readonly lines: () => Promise<ReadonlyArray<Record<string, unknown>>> };

const loggerAt = (level: string): Written => {
  const chunks: string[] = [];
  const stream = new Writable({
    write: (chunk, _encoding, done) => {
      chunks.push(String(chunk));
      done();
    },
  });
  const lines = async (): Promise<ReadonlyArray<Record<string, unknown>>> => {
    await Bun.sleep(5);
    return chunks
      .join('')
      .split('\n')
      .filter((line) => line.trim() !== '')
      .map((line) => JSON.parse(line) as Record<string, unknown>);
  };
  return { logger: createWinstonLogger(level, [new transports.Stream({ stream })]), lines };
};

describe('the logger writes one JSON line per event', () => {
  test('each level reaches the sink with its event and its meta', async () => {
    const { logger, lines } = loggerAt('info');
    logger.info('order.placed', { orderId: 'o-1' });
    logger.warn('stock.low');
    logger.error('payment.failed');
    expect(await lines()).toEqual([
      { level: 'info', message: 'order.placed', orderId: 'o-1' },
      { level: 'warn', message: 'stock.low' },
      { level: 'error', message: 'payment.failed' },
    ]);
  });

  test('an event below the level is not written', async () => {
    const { logger, lines } = loggerAt('error');
    logger.info('order.placed');
    expect(await lines()).toEqual([]);
  });
});

describe('a secret or a personal field never reaches the sink', () => {
  test('it is redacted at any depth, in any case or separator, and in arrays', async () => {
    const { logger, lines } = loggerAt('info');
    logger.info('signup', { userEmail: 'ada@example.test', body: { pass_word: 'x', API_KEY: 'k', plan: 'pro' }, people: [{ name: 'Ada' }] });
    expect(await lines()).toEqual([
      {
        level: 'info',
        message: 'signup',
        userEmail: '[REDACTED]',
        body: { pass_word: '[REDACTED]', API_KEY: '[REDACTED]', plan: 'pro' },
        people: [{ name: '[REDACTED]' }],
      },
    ]);
  });

  test('the caller keeps its own object unchanged', async () => {
    const { logger, lines } = loggerAt('info');
    const meta = { body: { password: 'x' } };
    logger.info('signup', meta);
    await lines();
    expect(meta).toEqual({ body: { password: 'x' } });
  });

  test('a structure nested past the limit is cut, never written raw', async () => {
    const { logger, lines } = loggerAt('info');
    const deep = Array.from({ length: 12 }).reduce<unknown>((inner) => ({ inner }), 'leaf');
    logger.info('deep', { deep });
    expect(JSON.stringify(await lines())).toContain('[TRUNCATED]');
    expect(JSON.stringify(await lines())).not.toContain('leaf');
  });
});
