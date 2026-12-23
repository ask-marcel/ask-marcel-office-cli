import { describe, expect, it } from 'bun:test';
import type { TeamsRegion } from './teams-region.ts';
import { teamsRegion } from './teams-region.ts';

describe('the region in the path of a Teams request', () => {
  it('is a name of small letters, digits and hyphens', () => {
    for (const region of ['emea', 'amer-02', 'de']) expect(teamsRegion(region)).toEqual({ ok: true, value: region as TeamsRegion });
  });

  it('is refused by name when it could change the path of the request', () => {
    for (const region of ['', 'emea/../admin', '..', 'emea?x=1', 'EMEA', 'emea ', 'emea%2F']) {
      expect([region, teamsRegion(region)]).toEqual([region, { ok: false, error: { type: 'invalid_teams_region' } }]);
    }
  });
});
