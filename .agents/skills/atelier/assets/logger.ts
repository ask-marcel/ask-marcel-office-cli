// src/infra/logger.ts: Winston-backed adapter, real for production
import type { LoggerOptions } from 'winston';
import { createLogger, format, transports } from 'winston';
import type { Logger } from '../use-cases/ports/logger.ts';

// A key is redacted when its last word is a secret or a natural identifier (rule 27), at any
// depth and in any case or separator: userEmail, email_address, body.password, recipients[0].email.
// A bare `name` key counts whole (filename and hostname pass); redacting a queue's name is the safe miss.
// Exact top-level keys only (until 2026-12-21) let { user } and privacy.md's { body: req.body } through.
const REDACTED_KEY = /^name$|(password|token|authorization|apikey|secret|email|phone|ssn|iban|card|dob|birthdate|address|firstname|lastname|fullname|displayname|surname)$/; // extend with the domain's own
const MAX_DEPTH = 8;

const isRedactedKey = (key: string): boolean => REDACTED_KEY.test(key.toLowerCase().replaceAll(/[_-]/g, ''));

// a copy, never the caller's object: the value logged is still in use after the call
const redactValue = (value: unknown, depth: number): unknown => {
  if (depth > MAX_DEPTH) return '[TRUNCATED]';
  if (Array.isArray(value)) return value.map((item) => redactValue(item, depth + 1));
  if (value === null || typeof value !== 'object' || value instanceof Error) return value;
  return Object.fromEntries(Object.entries(value).map(([key, inner]) => [key, isRedactedKey(key) ? '[REDACTED]' : redactValue(inner, depth + 1)]));
};

const redactFormat = format((info) => {
  for (const key of Object.keys(info)) {
    info[key] = isRedactedKey(key) ? '[REDACTED]' : redactValue(info[key], 1);
  }
  return info;
});

// The sinks are a parameter so a test reads what was written; production takes the console.
export const createWinstonLogger = (level: string, sinks: LoggerOptions['transports'] = [new transports.Console()]): Logger => {
  const winston = createLogger({ level, format: format.combine(redactFormat(), format.json()), transports: sinks });
  return {
    info: (event, meta) => winston.info(event, meta),
    warn: (event, meta) => winston.warn(event, meta),
    error: (event, meta) => winston.error(event, meta),
  };
};
