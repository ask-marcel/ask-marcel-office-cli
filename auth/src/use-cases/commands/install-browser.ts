import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { BrowserInstaller, BrowserInstallError } from '../ports/browser-installer.ts';

type OtherVersion = { readonly name: string; readonly megabytes: number };
type Installed = {
  readonly status: 'installed';
  readonly folder: string;
  readonly otherVersions?: ReadonlyArray<OtherVersion>;
  readonly hint: string;
};

const HINT =
  'Run `{auth-bin} login` to sign in. Restart a program that stays open and signs in, for example your AI app: it finds the new browser only after that. Edge and Chrome still come first when they are installed.';
const OTHERS_HINT =
  ' The browsers in `otherVersions` are not used by this version, and nothing deletes them. You can delete their folders when no other Ask Marcel program on this computer uses them.';

const execute = async (install: BrowserInstaller, options: { readonly withDeps: boolean }): Promise<Result<Installed, BrowserInstallError>> => {
  const installed = await install(options);
  if (!installed.ok) return installed;
  const { folder, others } = installed.value;
  if (others.length === 0) return ok({ status: 'installed', folder, hint: HINT });
  const otherVersions = others.map(({ name, bytes }) => ({ name, megabytes: Math.ceil(bytes / 1_000_000) }));
  return ok({ status: 'installed', folder, otherVersions, hint: `${HINT}${OTHERS_HINT}` });
};

export { execute };
