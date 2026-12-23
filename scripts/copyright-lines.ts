#!/usr/bin/env bun
/*
 * The holders that the copyright lines of a source file name.
 *
 *   bun scripts/copyright-lines.ts --selftest
 *
 * An author who copies a file of somebody else keeps its copyright line, and
 * the license file of the library often does not name that person. The release
 * check compares these holders with the license texts
 * (scripts/third-party-notices.ts).
 *
 * It reads one line at a time, and only looks for a name: code that was copied
 * with no copyright line is not found here.
 */

// The words that belong to the sign and not to the name: other signs, years, `by`.
const SIGN = /copyright|\(c\)|©/i;
const BEFORE_NAME = /^(?:[\s:,–-]|copyright|\(c\)|©|by\b|\d{4}\b|present\b)+/i;
const YEAR = /\d/;
const COMMENT_START = /^[\s/*#!@<>-]*(?:portions\s+)?$|\/\/|\/\*/i;
// `COPYRIGHT HOLDERS` and `Copyright Notice` are words of a license.
const LICENSE_WORD = /^(?:holders?|owners?|notices?|licen[cs]es?|law)\b/i;
// What can follow the name on its line: the end of the comment, another part, the license.
const AFTER_NAME = /\*\/|\s[|–-]+\s|;|\ball rights reserved\b|\b(?:released|licensed|distributed)\b|\b(?:MIT|ISC|BSD|Apache)\b/i;
const NOT_A_NAME = /\([^()]{0,80}\)|<[^<>]{0,80}>|https?:\S+|\b\d{4}(?:[\s–-]+present)?\b/gi;

// Words with one space around each: a short name is not found inside a longer word.
const wordsOf = (text: string): string => ` ${text.replaceAll(/[^\p{L}\p{N}]+/gu, ' ').toLowerCase()} `;

export const holderIn = (line: string): string | undefined => {
  const sign = SIGN.exec(line);
  if (sign === null) return undefined;
  const rest = line.slice(sign.index);
  const name = rest.replace(BEFORE_NAME, '');
  const before = rest.slice(0, rest.length - name.length);
  const isLine = YEAR.test(before) || (COMMENT_START.test(line.slice(0, sign.index)) && /^\p{Lu}/u.test(name) && !LICENSE_WORD.test(name));
  if (!isLine) return undefined;
  const holder = wordsOf(name.replaceAll(NOT_A_NAME, ' ').split(AFTER_NAME, 1).join('')).trim();
  return holder === '' ? undefined : holder;
};

// The holders of `code` that `texts` does not name.
export const missingHolders = (code: string, texts: string): ReadonlyArray<string> => {
  const known = wordsOf(texts);
  const holders = code.split('\n').flatMap((line) => holderIn(line) ?? []);
  return [...new Set(holders)].filter((holder) => !known.includes(` ${holder} `));
};

const selftest = (): number => {
  const holders: ReadonlyArray<readonly [string, string | undefined]> = [
    ['// Copyright (c) 2014 Ada Writer <ada@example.com>', 'ada writer'],
    [' * (C) 2010-2012 Ada Writer', 'ada writer'],
    ['/*! tool.js © 2011 Ada Writer */ const a = 1;', 'ada writer'],
    ['# Copyright Ada Writer. All rights reserved.', 'ada writer'],
    ['Copyright 2011 Ada Writer', 'ada writer'],
    ['// (c) Ada Writer', 'ada writer'],
    [' * © Ada Writer', 'ada writer'],
    [' * @copyright Ada Writer', 'ada writer'],
    ['// COPYRIGHT 2020 Ada Writer', 'ada writer'],
    ['// copyright 2020 ada writer', 'ada writer'],
    ['// Copyright by Ada Writer', 'ada writer'],
    ['// Copyright: Ada Writer', 'ada writer'],
    ['// Portions Copyright Ada Writer', 'ada writer'],
    ['// Copyright  2020  Ada Writer', 'ada writer'],
    [' - Copyright (c) Ada Writer (example.com)', 'ada writer'],
    ['x(); // Copyright Ada Writer', 'ada writer'],
    ['// Copyright 2020-present, Ada Writer', 'ada writer'],
    ['// (c) 2020 Ada Writer | MIT', 'ada writer'],
    ['// (c) 2020 Ada Writer, MIT License', 'ada writer'],
    ['// Copyright 2020, 2021 by Ada Writer', 'ada writer'],
    ['// (C) 2013-present Ada Writer -- https://example.com', 'ada writer'],
    ['// Copyright Ada Writer 2020 - present', 'ada writer'],
    ['/* Copyright (c) 2020 Ada Writer */ export const b = 2;', 'ada writer'],
    ['// Copyright 2020 Ada Writer; see LICENSE', 'ada writer'],
    ['// Copyright 2020 Ada Writer. Released under a license', 'ada writer'],
    ['// Copyright 2011 W3C', 'w3c'],
    ['// Copyright 2020 Ada Writer, All Rights Reserved.\r', 'ada writer'],
    [' * Portions  Copyright Ada Writer', 'ada writer'],
    ['// (c) 2020 Ada Writer -- the tool', 'ada writer'],
    ['// (c) 2020 Ada Writer |MITx', 'ada writer mitx'],
    ['// (c) 2020 Ada Writer | the tool', 'ada writer'],
    ['// (c) 2020 Ada Writer - the tool', 'ada writer'],
    ['// (c) 2020 Ada-Marie Writer', 'ada marie writer'],
    ['// Copyright 2020 http://example.com/ada Ada Writer', 'ada writer'],
    ['// Copyright Ada Writer 2020–present', 'ada writer'],
    ['// Copyright Big Notice Works', 'big notice works'],
    ['// the copyright of Ada', undefined],
    ['// Copyright Holder', undefined],
    ['// Copyright Owner', undefined],
    ['// Copyright Notices', undefined],
    ['// Copyright License', undefined],
    ['// Copyright Licences', undefined],
    ['// Copyright (c) 2020', undefined],
    ['// Copyright (c) 2020. All rights reserved.', undefined],
    ['list.map((c) => c.id);', undefined],
    ['(c) => c.id', undefined],
    ['c: ["©", "x"],', undefined],
    ['const text = "Copyright Ada Writer";', undefined],
    ['// The above copyright notice and this permission notice', undefined],
    ['// copyright notice, this list of conditions', undefined],
    ['// COPYRIGHT HOLDERS AND CONTRIBUTORS', undefined],
    ['// Copyright Notice', undefined],
    ['const year = 2020;', undefined],
  ];
  const code = '// Copyright 2014 Ada Writer\n// Copyright 2015 Bo Coder\n// (c) 2016 Ada Writer\n';
  const same = (found: ReadonlyArray<string>, expected: string): boolean => found.join(', ') === expected;
  const cases: ReadonlyArray<readonly [string, boolean]> = [
    ...holders.map(([line, holder]) => [`"${line}" names ${holder ?? 'nobody'}, not ${holderIn(line) ?? 'nobody'}`, holderIn(line) === holder] as const),
    ['each holder with no text is named one time', same(missingHolders(code, ''), 'ada writer, bo coder')],
    ['a holder that a text names is not missing, with other years', same(missingHolders(code, 'Copyright (c) 2001\nBo\n  Coder'), 'ada writer')],
    ['a short name is not found inside a longer word', same(missingHolders('// (c) 2011 W3C', 'the law3cases'), 'w3c')],
  ];
  const failed = cases.filter(([, ok]) => !ok);
  for (const [name] of failed) console.error(`copyright-lines: SELFTEST FAILED: ${name}`);
  if (failed.length === 0) console.log(`copyright-lines: selftest passed (${cases.length} cases).`);
  return failed.length === 0 ? 0 : 1;
};

if (import.meta.main) process.exit(selftest());
