import { describe, expect, it } from 'bun:test';

// The guard of scripts/no-network-preload.ts. Without it this call only asks for a name that never exists.
describe('a test never reaches the network', () => {
  it('a fetch with no fake throws at once, and names its address', () => {
    expect(() => fetch('https://example.invalid/')).toThrow('[no-network] a test tried to fetch https://example.invalid/');
  });
});
