# 0007: One tag for the repository

- Status: accepted (2026-12-22)
- Date: 2026-12-22
- Changes: the versioning part of `docs/plans/2026-10-01-package-split.md` ("Build and publish"),
  which planned one tag and one GitHub release for each package (`office-auth-vX.Y.Z`,
  `office-read-vX.Y.Z` and `office-write-vX.Y.Z`); ADR 0005's sentence that the three packages
  "release alone"; and ADR 0003's reason for the split "releasing auth, read and write on their own
  schedules". The other reasons of ADR 0003 stay

## Context

The last tag, `v2.8.0`, is older than the split into packages: its tree has no `auth/`,
`read/` or `write/`. No tag of the split code exists yet.

Another product builds the three programs from the source of this repository, at one commit. With
one tag for each package, the three newest tags are on three commits, and no commit is "the last
version" of the repository. The three packages also share `core/`, which each bundle inlines, and CI
tests them together at one commit. So one commit is the thing that was tested and that a person can
name.

## Decision

- The repository has one form of tag: `vX.Y.Z`. A tag stands for auth, read, write and the facade
  together, at one commit of `main`.
- The number of the tag is the version of the facade `ask-marcel-office-cli` (`cli/package.json`). The
  next tag is `v3.0.0`.
- `auth/`, `read/` and `write/` keep their own version and their own `CHANGELOG.md`. The notes of
  each GitHub release give the version of each package at that tag.
- Each tag has one GitHub release.
- A release is a release of the whole set. A fix in one package gives that package a new version,
  the facade a new version, and the repository a new tag.
- From the first tag of this form, a product that builds from the source must pin a tagged commit.
  Until then it can only pin a commit with no tag.
- On npm, the facade is the package that gets a release. The scoped names of the three packages are
  held by somebody else there, so this record plans no separate npm release of them.
- The maintainer makes each tag and each release.

## Options considered

- **One tag for each package.** Rejected: three tags on three commits give no single last version,
  and a set of three tags can name a combination that no CI run tested.
- **One version number for all the packages.** Rejected: a fix in one package would then give a new
  version to packages that did not change, and the numbers of the changelogs would no longer tell
  what changed in each package.
- **No tag, and a pin at any commit of `main`.** Rejected: a user cannot tell from a commit which
  changelog entries he has.

## Consequences

- A package has no schedule of its own any more: its fix reaches a user with the next tag. A host
  can still install read without write.
- The version of a package tells its changes, and the tag tells the tested set. A bug report should
  give both.
- The tags up to `v2.8.0` have the same form, so tools that sort the tags continue to work. They
  name the package before the split.

## Reversal

Before the first tag of this form: remove this record. After it: the tags stay, and a later record
can add another form next to them.
