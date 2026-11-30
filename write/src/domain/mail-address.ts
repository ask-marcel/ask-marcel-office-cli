/*
 * The form of a mail address that a draft takes as a recipient. Graph does not
 * check the address of a recipient of a draft, so a text with no "@" became a
 * recipient (live proof 2026-11-26). The check is on the form only: one "@"
 * with text before it, no white space, and after it parts of text with a dot
 * between them. It does not prove that the mailbox exists.
 */

const MAIL_ADDRESS = /^[^\s@]+@[^\s@.]+(?:\.[^\s@.]+)+$/;

/** Whether `text` has the form of a mail address. */
export const isMailAddress = (text: string): boolean => MAIL_ADDRESS.test(text);

/** The position, from 1, of the first item that has not the form of a mail address, or 0 when each item has it. */
export const badAddressAt = (items: ReadonlyArray<string>): number => items.findIndex((item) => !isMailAddress(item)) + 1;
