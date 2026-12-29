# Security

## Report a problem in private

Please do not open a public issue for a security problem. Use the private form of
GitHub: [report a security problem](https://github.com/ask-marcel/ask-marcel-office-cli/security/advisories/new).
You need a GitHub account. Only you and the maintainers can read the report.

Please write:

- what somebody could do with the problem
- the steps that show it, with invented data
- the version (`npm ls -g ask-marcel-office-cli`) and your system

Never put a token, a file of `~/.ask-marcel` or a real mail in a report.

## Which version gets a repair

The newest version on npm. Repairs go into a new version, not into an old one.

## Good to know

- Your sign-in is in the folder `~/.ask-marcel` on your computer. A person who can
  read that folder can read your Microsoft 365 data. `ask-marcel-office-auth logout`
  removes the sign-in from the computer.
- Install only `ask-marcel-office-cli`. On npm, the names `@ask-marcel/office-auth`,
  `@ask-marcel/office-read` and `@ask-marcel/office-write` belong to somebody else.
