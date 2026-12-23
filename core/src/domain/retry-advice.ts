/*
 * The advice "retry once" in the error of a request with no good answer. It is
 * right for a read. It is wrong after a request that creates something: the item
 * can be there, and a new try makes a second one. The caller that knows this
 * takes the advice away (`withoutRetryAdvice`) and gives its own.
 */

/** The end of the message of a network failure. */
export const NETWORK_RETRY_ADVICE = ' — transient; retry once before treating as permanent';

/** The advice in the message of an error that Graph gave with no text. */
export const EMPTY_ERROR_RETRY_ADVICE = '; retry once.';

export const withoutRetryAdvice = (message: string): string => message.replace(NETWORK_RETRY_ADVICE, '').replace(EMPTY_ERROR_RETRY_ADVICE, '.');
