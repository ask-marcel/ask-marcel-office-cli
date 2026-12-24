import type { Result } from '@ask-marcel/office-core/domain/result.ts';

export type BrowserInstallError = { readonly type: 'install_failed'; readonly message: string };

/** A browser of another version in the same folder. It is only named: another of our programs can still use it. */
export type OtherBrowser = { readonly name: string; readonly bytes: number };
export type InstalledBrowser = { readonly folder: string; readonly others: ReadonlyArray<OtherBrowser> };

/** Downloads the browser that this version of the program can start, and answers its folder. */
export type BrowserInstaller = (options: { readonly withDeps: boolean }) => Promise<Result<InstalledBrowser, BrowserInstallError>>;
