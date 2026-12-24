// The texts of a browser capture that failed but says nothing against the
// sign-in: the browser started too slowly, or the page gave no token in time.
// An agent with no person near it obeys them, so each one says first that the
// sign-in is kept. `logout` comes last, with its cost: it deletes the browser
// profile, and with it the 90-day "Stay signed in" cookie.

const launchTimeoutMessage = (what: string, limitMs: number): string =>
  [
    `${what} browser launch timed out after ${limitMs / 1000} s.`,
    'The sign-in is kept: the browser cookies, the browser profile and the token cache did not change.',
    `A computer that is slow or has little free memory can need more time: try again, or set \`ASKMARCEL_LAUNCH_TIMEOUT_MS\` to more than ${limitMs}.`,
    'If a browser opens but no page loads, endpoint-security / EDR software can block the local DevTools (CDP) connection that Playwright uses: run under Node and not under Bun (`npm i -g ask-marcel-office-cli`), or add a security exclusion.',
    '`ASKMARCEL_TRACE=1` names the browser that failed.',
    'Only if each try fails, the cause can be a corrupt persistent profile. Run `{auth-bin} logout`, then run `{auth-bin} login`: this deletes that profile, and then a password is necessary.',
  ].join(' ');

const ssoTimeoutMessage = (what: string, host: string, limit: string): string =>
  [
    `${what} token capture timed out: the silent sign-in at ${host} gave no token in ${limit}.`,
    'The sign-in is kept: the browser cookies did not change.',
    'A slow computer or a slow network can cause this: try again.',
    'If it fails again, the persistent browser-profile cookies are likely expired: run `{auth-bin} login` in a terminal, and sign in if the page asks for it.',
    'Only if that login fails too, run `{auth-bin} logout`, then run `{auth-bin} login`: this deletes the browser profile, and then a password is necessary.',
  ].join(' ');

// What the person must do before any browser can start. Playwright names its own
// command there, which installs into the folder that other projects clean.
const missingBrowser = (message: string): string | undefined => {
  if (message.includes("Executable doesn't exist"))
    return 'no browser is installed that this program can start. Run `{auth-bin} install-browser` in a terminal, or install Edge or Chrome, then try again. A program that stays open, for example your AI app, finds the new browser only after a restart.';
  if (message.includes('Host system is missing dependencies'))
    return 'the browser lacks libraries of this system. Run `{auth-bin} install-browser --with-deps` in a terminal, then try again.';
  return undefined;
};

export { launchTimeoutMessage, missingBrowser, ssoTimeoutMessage };
