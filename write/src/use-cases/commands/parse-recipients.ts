import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { badAddressAt } from '../../domain/mail-address.ts';

// The addresses of a comma-separated list: each trimmed, the empty ones dropped.
const addressesOf = (csv: string): ReadonlyArray<string> =>
  csv
    .split(',')
    .map((s) => s.trim())
    .filter((s) => s.length > 0);

/**
 * Parse a comma-separated recipient string into Microsoft Graph address
 * objects. Shared by the mail-draft write commands (create-mail-draft,
 * update-mail-draft, create-forward-draft) so the split/trim/empty-drop
 * behaviour stays identical across all three. Whitespace around each address
 * is trimmed and empty segments (leading, trailing, or doubled commas) are
 * dropped, so `"a@x.com, , b@x.com,"` yields exactly two recipients.
 */
const parseRecipients = (csv: string): Array<{ emailAddress: { address: string } }> => addressesOf(csv).map((address) => ({ emailAddress: { address } }));

/**
 * The refusal of a list of addresses whose item is not a mail address, or
 * undefined when each item is one. `option` names the list. The text gives the
 * position of the item, from 1, and no address: an address is personal data.
 */
const refuseAddresses = (option: string, items: ReadonlyArray<string>): GraphError | undefined => {
  const position = badAddressAt(items);
  if (position === 0) return undefined;
  return {
    type: 'validation_error',
    code: 'invalid_recipient',
    message: `${option}: address ${position} is not a mail address. An address has one "@", no space, and a dot in the part after the "@", for example alice@example.com.`,
  };
};

/** What the docs of each option that takes addresses say of the check. */
const ADDRESS_RULE =
  'Each address must have the form of a mail address (one "@", no space, a dot in the part after the "@"): a different text is refused with `invalid_recipient` before any write.';

/** The recipient options of a mail draft command. A command that has no `--bcc-recipients` gives none. */
type RecipientParams = Readonly<Partial<Record<'toRecipients' | 'ccRecipients' | 'bccRecipients', string | undefined>>>;

/**
 * The refusal of the first bad address of the recipient options, in the order
 * to, cc, bcc, or undefined. It runs before the first Graph call of a command,
 * because Graph does not check the address of a draft. A list that is not
 * given or is empty has no bad address: an empty list clears the recipients.
 */
const refuseRecipients = (params: RecipientParams): GraphError | undefined =>
  refuseAddresses('--to-recipients', addressesOf(params.toRecipients ?? '')) ??
  refuseAddresses('--cc-recipients', addressesOf(params.ccRecipients ?? '')) ??
  refuseAddresses('--bcc-recipients', addressesOf(params.bccRecipients ?? ''));

export { ADDRESS_RULE, parseRecipients, refuseAddresses, refuseRecipients };
