import { describe, expect, it } from 'bun:test';
import { parseSharePointHost, sharePointHostUnsafe } from './sharepoint-host.ts';

// The host becomes the scope of a refresh-token redemption and the destination
// of a SharePoint bearer, so only a plain SharePoint Online host gets through.

describe('a SharePoint host named by a caller', () => {
  it('accepts a OneDrive host and a team site host, and gives a mixed-case host back in lower case', () => {
    expect(parseSharePointHost('contoso-my.sharepoint.com')).toEqual({ ok: true, value: sharePointHostUnsafe('contoso-my.sharepoint.com') });
    expect(parseSharePointHost('contoso.sharepoint.com')).toEqual({ ok: true, value: sharePointHostUnsafe('contoso.sharepoint.com') });
    expect(parseSharePointHost('contoso365-my.sharepoint.com')).toEqual({ ok: true, value: sharePointHostUnsafe('contoso365-my.sharepoint.com') });
    expect(parseSharePointHost('Contoso-My.SharePoint.com')).toEqual({ ok: true, value: sharePointHostUnsafe('contoso-my.sharepoint.com') });
  });

  it('refuses anything that is not a plain SharePoint host, and never quotes what it was given', () => {
    const refused = [
      'contoso.sharepoint.com:8443',
      'contoso.sharepoint.com/sites/x',
      'user@contoso.sharepoint.com',
      'contoso.sharepoint.com.',
      'sharepoint.com.evil.example',
      '1drv.ms',
      'graph.microsoft.com',
      '',
    ];
    for (const raw of refused) {
      const result = parseSharePointHost(raw);
      expect(result).toEqual({ ok: false, error: { type: 'invalid_sharepoint_host' } });
      if (raw !== '') expect(JSON.stringify(result)).not.toContain(raw);
    }
  });
});
