import { describe, expect, it } from 'bun:test';
import { switchSetOf } from './command-switches.ts';
import { toggleSwitches } from './command-switch-toggle.ts';

// The edges of an answer to the numbered list: an item is a number only when it is all digits.
const SET = switchSetOf([
  { name: 'create-mail-draft', category: 'mail', effect: 'draft' },
  { name: 'move-mail-message', category: 'mail', effect: 'mail-state' },
]);

const toggled = (answer: string): unknown => {
  const result = toggleSwitches(SET, [], answer);
  return result.ok ? result.value : result.error;
};

const NOT_A_NAME = 'is not a command with a switch, not a group and not `all`.';

describe('an item of the answer that is not all digits', () => {
  it('is read as a name when letters follow the digits', () => {
    expect(toggled('1x')).toMatchObject({ type: 'unknown_name', message: expect.stringContaining(`\`1x\` ${NOT_A_NAME}`) });
  });

  it('is read as a name when letters come before the digits', () => {
    expect(toggled('x1')).toMatchObject({ type: 'unknown_name', message: expect.stringContaining(`\`x1\` ${NOT_A_NAME}`) });
  });
});

describe('an answer with separators around its items', () => {
  it('takes the items, and ignores the space before the first one and the comma after the last one', () => {
    expect(toggled(' 1, ')).toStrictEqual(['create-mail-draft']);
    expect(toggled(',2 ,, 1')).toStrictEqual(['create-mail-draft', 'move-mail-message']);
  });
});
