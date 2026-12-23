import { describe, expect, it } from 'bun:test';
import { isNonNavigableSiteUrl } from './site-url-classifier.ts';

const ADD_IN_HOST = 'contoso-d870846bb167ac.sharepoint.com';

describe('an address that is no site a person can open', () => {
  it('is the host of an add-in, with a path, with a port or alone, and with http too', () => {
    for (const url of [`https://${ADD_IN_HOST}/sites/Apps`, `https://${ADD_IN_HOST}`, `https://${ADD_IN_HOST}:443/`, `http://${ADD_IN_HOST}/`]) {
      expect([url, isNonNavigableSiteUrl(url)]).toEqual([url, true]);
    }
  });

  it('is not a site that only names such a host in its address, or whose own name has a hyphen', () => {
    for (const url of [
      `https://contoso.sharepoint.com/sites/Team?from=https://${ADD_IN_HOST}/`,
      'https://contoso-group.sharepoint.com/sites/Team',
      `https://${ADD_IN_HOST}.example.com/`,
    ]) {
      expect([url, isNonNavigableSiteUrl(url)]).toEqual([url, false]);
    }
  });
});
