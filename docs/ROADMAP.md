# Servers with no screen, and what comes later

## A computer with no browser

The sign-in drives a real browser, so it does not work in a sandbox with no
browser, such as a normal chat. A server with no screen can sign in through a
virtual screen ([auth usage guide](../auth/USAGE.md#a-linux-server-with-no-screen)),
and the read and write programs can take a token from `ASKMARCEL_TOKEN_BASIC` or
`ASKMARCEL_TOKEN_COMMAND`, with no browser.

## Later

- Long term, not started: a sign-in with the client id and the client secret of
  an app, with no browser. Each organization would register its own app, and an
  administrator would give it its rights. The app would then act as itself, not
  as you.
