/**
 * A value from outside on a line of the tool: a mail, a file name or an error text can hold line breaks, and
 * a line such as `--- next:` or `hint:` after one of them would read as a line of the tool itself. Each run of
 * control characters and line or paragraph separators becomes one space; the other text stays as it is.
 */
const withoutLineBreaks = (value: string): string => value.replaceAll(/[\p{Cc}\u2028\u2029]+/gu, ' ');

export { withoutLineBreaks };
