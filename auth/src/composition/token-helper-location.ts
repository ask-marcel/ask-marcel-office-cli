import { dirname, extname, join } from 'node:path';
import type { TokenHelperLocation } from './token-helper.ts';

// What the auth bin knows about itself when it starts: its runtime, the file
// of its own code, its version, and whether `bun build --compile` built it.
export type TokenHelperRuntime = { readonly execPath: string; readonly selfPath: string; readonly version: string; readonly compiled: boolean };

/*
 * A compiled bin is its own helper: the code of a compiled program is in the
 * virtual folder of Bun, so no token entry is on disk. A bin that runs from a
 * script has its token entry next to it, with the same extension (dist/token.js
 * next to dist/cli.js, src/token.ts next to src/main.ts).
 */
export const tokenHelperLocation = (runtime: TokenHelperRuntime): TokenHelperLocation => {
  const { execPath, selfPath, version } = runtime;
  if (runtime.compiled) return { execPath, compiled: true, version };
  return { execPath, entry: join(dirname(selfPath), `token${extname(selfPath)}`), version };
};
