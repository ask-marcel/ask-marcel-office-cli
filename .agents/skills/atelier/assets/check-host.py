#!/usr/bin/env python3
"""Hard rule 38's host half: the settings git alone cannot hold, checked on GitHub.

Rule 38 lands a branch by rebase, deletes it the moment it lands, and lets nobody delete main,
force-push it or put a merge commit on it. Git enforces none of that; the host does once its owner
sets it, and a setting set by hand drifts unseen. This check reads the repository on GitHub and
fails on each finding:

  DEFAULT  the default branch is not main;
  RULE     main lacks an active rule of a type the ruleset file lists (host-ruleset.json as
           shipped: deletion, non_fast_forward, required_linear_history), or, with
           host-ruleset-checks.json copied in its place, does not require a status check it names;
  MERGE    merge commits or squash merges are allowed, rebase merges are not, or a merged head
           branch is not deleted automatically.

It needs read access only. GitHub's REST API hides the merge settings from a read-only token, so
they come from GraphQL, which shows them (probed 2026-10-15); a setting GitHub still does not show
is an error, never a pass. HOST_RULESET=unavailable is for a private repository on GitHub Free,
which cannot hold a ruleset: main's rules are then named as unchecked and never read, since GitHub
answers that read with a 403 there too (2026-10-18), so the check holds the default branch and the
merge settings alone; the opt-out itself fails on a repository that is not private.

--apply is the owner's one-time setup, with an admin token, in two steps. --apply alone reads the
host and prints each write it would make, and makes none: point the default branch at main
(renaming the current default when there is no main), set each merge setting that is not rebase-only
with head branches deleted, create or update the ruleset. --apply --yes makes those writes, then
checks; it is idempotent. The writes change the host's configuration, so an agent shows the owner the
plan and runs --apply --yes only on their yes, like a push (rule 25).

  python3 scripts/check-host.py             check (the shipped branches.yml runs it daily)
  python3 scripts/check-host.py --apply     print the writes, make none, then check
  python3 scripts/check-host.py --apply --yes   make the writes, then check (the owner, once)
  python3 scripts/check-host.py --selftest  prove it fails on each drift

Env: GITHUB_REPOSITORY (owner/name; default: gh repo view), GH_TOKEN (gh's own), RULESET (default:
host-ruleset.json beside this script), HOST_RULESET. Exit 0 passes, 1 is a finding, 2 is a host or
ruleset it could not read or write, never a pass. Needs python3 and gh.
"""
from __future__ import annotations

import contextlib
import io
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

RULE = "Hard rule 38 (references/workflow.md, Branch lifecycle)."
# Each merge setting: its REST name (what --apply writes), its GraphQL name (what the check reads)
# and the value rule 38 wants.
MERGE = {
    "allow_merge_commit": ("mergeCommitAllowed", False),
    "allow_squash_merge": ("squashMergeAllowed", False),
    "allow_rebase_merge": ("rebaseMergeAllowed", True),
    "delete_branch_on_merge": ("deleteBranchOnMerge", True),
}
FREE_PRIVATE = ("a private repository on GitHub Free cannot hold a ruleset: make it public, move it to a "
                "paid plan, or set HOST_RULESET: unavailable in branches.yml")


class HostError(Exception):
    """The host or the ruleset file could not be read or written: exit 2, never a pass."""


class NotFound(HostError):
    """HTTP 404: the branch is not there."""


class GitHub:
    """The repository as gh sees it. The selftest swaps in a fake with the same methods."""

    def __init__(self, repo: str) -> None:
        self.repo = repo

    def _api(self, *args: str, body: object = None) -> object:
        cmd = ["gh", "api", *args, *(["--input", "-"] if body is not None else [])]
        try:
            done = subprocess.run(cmd, input=None if body is None else json.dumps(body),
                                  capture_output=True, text=True, encoding="utf-8")
        except FileNotFoundError:
            raise HostError("gh is not on PATH (https://cli.github.com)") from None
        if done.returncode != 0:
            said = (done.stderr or done.stdout).strip()
            what = " ".join(args[:3]) if args[0] == "-X" else args[0]
            raise (NotFound if "(HTTP 404)" in said else HostError)(f"gh api {what}: {said}")
        return json.loads(done.stdout) if done.stdout.strip() else None

    def settings(self) -> dict:
        owner, name = self.repo.split("/", 1)
        fields = " ".join(graphql for graphql, _ in MERGE.values())
        query = ("query($owner: String!, $name: String!) { repository(owner: $owner, name: $name) "
                 f"{{ defaultBranchRef {{ name }} isPrivate {fields} }} }}")
        data = self._api("graphql", "-f", f"query={query}", "-f", f"owner={owner}", "-f", f"name={name}")
        repo = ((data or {}).get("data") or {}).get("repository") if isinstance(data, dict) else None
        if not repo:
            raise HostError(f"GitHub returned no repository {self.repo}: {json.dumps(data)[:200]}")
        return {"default": (repo.get("defaultBranchRef") or {}).get("name"), "private": repo.get("isPrivate"),
                **{rest: repo.get(graphql) for rest, (graphql, _) in MERGE.items()}}

    def rules_on_main(self) -> dict:
        """Each active rule's type, and the status checks it requires (none for every other type)."""
        active: dict = {}
        for rule in self._api(f"repos/{self.repo}/rules/branches/main") or []:
            active.setdefault(rule.get("type"), set()).update(contexts(rule))
        return active

    def branch_exists(self, branch: str) -> bool:
        try:
            self._api(f"repos/{self.repo}/branches/{branch}")
        except NotFound:
            return False
        return True

    def set_default(self, branch: str) -> None:
        self._api("-X", "PATCH", f"repos/{self.repo}", body={"default_branch": branch})

    def rename(self, old: str, new: str) -> None:
        self._api("-X", "POST", f"repos/{self.repo}/branches/{old}/rename", body={"new_name": new})

    def set_merge(self, values: dict) -> None:
        self._api("-X", "PATCH", f"repos/{self.repo}", body=values)

    def rulesets(self) -> list:
        """The repository's own rulesets; an organization's cannot be edited from here."""
        return list(self._api(f"repos/{self.repo}/rulesets?includes_parents=false") or [])

    def ruleset(self, ruleset_id: int) -> dict:
        """One ruleset in full: the list leaves out its bypass actors."""
        return dict(self._api(f"repos/{self.repo}/rulesets/{ruleset_id}") or {})

    def put_ruleset(self, ruleset_id: int, body: dict) -> None:
        self._api("-X", "PUT", f"repos/{self.repo}/rulesets/{ruleset_id}", body=body)

    def post_ruleset(self, body: dict) -> None:
        self._api("-X", "POST", f"repos/{self.repo}/rulesets", body=body)


def contexts(rule: dict) -> set:
    """The status checks a required_status_checks rule names."""
    return {one.get("context") for one in (rule.get("parameters") or {}).get("required_status_checks") or []}


def load_ruleset(path: Path) -> dict:
    """The ruleset main is held to. A file naming no rule would pass every repository: an error."""
    try:
        body = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as error:
        raise HostError(f"cannot read the ruleset {path}: {error}") from None
    rules = body.get("rules") if isinstance(body, dict) else None
    kinds = [rule.get("type") for rule in rules or [] if isinstance(rule, dict)]
    if not kinds or not body.get("name") or not all(isinstance(kind, str) and kind for kind in kinds):
        raise HostError(f"the ruleset {path} names no rule to hold main to")
    return body


def opted_out(value: str) -> bool:
    if value not in ("", "unavailable"):
        raise HostError(f"HOST_RULESET is {value!r}: unset, or unavailable for a private repository on GitHub Free")
    return value == "unavailable"


def check(host: GitHub, ruleset: dict, opt_out: bool) -> tuple[list, list]:
    """Findings, each failing the run, and notes, named but never failing (the opt-out's rules)."""
    seen = host.settings()
    findings, notes = [], []
    if seen["default"] != "main":
        findings.append(f"DEFAULT  the default branch is {seen['default']}, not main")
    kinds = [rule["type"] for rule in ruleset["rules"]]
    if opt_out:
        # A private repository on GitHub Free answers the rules read itself with a 403, so the
        # opt-out never asks: main's rules are named as unchecked, never failed.
        notes += [f"RULE  main's {kind} rule is not checked (rulesets need a public repository or a paid plan)"
                  for kind in kinds]
    else:
        try:
            active = host.rules_on_main()
        except HostError as error:
            raise HostError(f"{error}\n  {FREE_PRIVATE}" if seen["private"] else str(error)) from None
        findings += [f"RULE  main has no active {kind} rule" for kind in kinds if kind not in active]
        # the rule alone is not the promise: one that requires another job lets a red CI merge
        findings += [f"RULE  main does not require the {name} status check" for rule in ruleset["rules"]
                     if rule["type"] in active for name in sorted(contexts(rule) - active[rule["type"]])]
        # A bypass actor holds every rule above as optional (an admin role can force-push main), and
        # the rules read cannot show one: the ruleset itself is read (until 2026-12-21 never).
        mine = [own for own in host.rulesets() if own.get("name") == ruleset["name"]]
        if mine:
            allowed = len(ruleset.get("bypass_actors") or [])
            actors = host.ruleset(mine[0]["id"]).get("bypass_actors") or []
            if len(actors) > allowed:
                who = ", ".join(f"{a.get('actor_type')} {a.get('actor_id')}" for a in actors)
                findings.append(f"RULE  the ruleset {ruleset['name']} lets {len(actors)} actor(s) bypass it ({who}), "
                                f"the file allows {allowed}")
    if opt_out and seen["private"] is not True:
        findings.append("RULE  HOST_RULESET=unavailable on a repository that is not private, which can hold a ruleset")
    for rest, (graphql, wanted) in MERGE.items():
        if not isinstance(seen[rest], bool):
            raise HostError(f"GitHub did not show {graphql} to this token, so {rest} cannot be checked")
        if seen[rest] is not wanted:
            findings.append(f"MERGE  {rest} is {json.dumps(seen[rest])}, rule 38 wants {json.dumps(wanted)}")
    return findings, notes


def plan(host: GitHub, ruleset: dict, opt_out: bool) -> list:
    """The writes --apply would make: (what it will do, the write, what it did). Reads the host only.

    The plan is what the owner approves (2026-12-13, after a skills.sh Snyk audit named --apply as an
    admin-token change to the host): --apply prints it and writes nothing, --apply --yes writes it.
    A merge setting already at its value is not written."""
    seen = host.settings()
    default = seen["default"]
    if not default:
        raise HostError(f"{host.repo} has no default branch yet: push main first")
    steps = []
    if default != "main":
        if host.branch_exists("main"):
            steps.append((f"make main the default branch ({default} is now)", lambda: host.set_default("main"),
                          f"main is now the default branch ({default} was)"))
        else:
            steps.append((f"rename {default} to main, after which each clone renames its own branch",
                          lambda: host.rename(default, "main"),
                          f"renamed {default} to main; in each clone run\n  git branch -m {default} main && "
                          "git fetch origin && git branch -u origin/main main && git remote set-head origin -a"))
    wrong = {rest: wanted for rest, (_, wanted) in MERGE.items() if seen[rest] is not wanted}
    if wrong:
        said = ", ".join(f"{rest} to {json.dumps(wanted)} (now {json.dumps(seen[rest])})" for rest, wanted in wrong.items())
        steps.append((f"set {said}", lambda: host.set_merge(dict(wrong)),
                      "rebase merges only, head branches deleted on merge"))
    if opt_out:
        return steps
    kinds = ", ".join(rule["type"] for rule in ruleset["rules"])
    mine = [own for own in host.rulesets() if own.get("name") == ruleset["name"]]
    if mine:
        steps.append((f"update the ruleset {ruleset['name']} (id {mine[0]['id']}) to hold main to {kinds}",
                      lambda: host.put_ruleset(mine[0]["id"], ruleset), f"the ruleset {ruleset['name']} holds main to {kinds}"))
    else:
        def post() -> None:
            try:
                host.post_ruleset(ruleset)
            except HostError as error:
                raise HostError(f"{error}\n  {FREE_PRIVATE}" if seen["private"] else str(error)) from None
        steps.append((f"create the ruleset {ruleset['name']}, holding main to {kinds}", post,
                      f"the ruleset {ruleset['name']} holds main to {kinds}"))
    return steps


def apply(host: GitHub, ruleset: dict, opt_out: bool, write: bool) -> None:
    steps = plan(host, ruleset, opt_out)
    waived = "; no ruleset (HOST_RULESET=unavailable)" if opt_out else ""
    if not write:
        if not steps:
            print(f"check-host: --apply has nothing to write on {host.repo}{waived}")
            return
        print(f"check-host: --apply would make {len(steps)} write(s) to {host.repo}, and has made none{waived}:")
        for will, _, _ in steps:
            print(f"  - {will}")
        print("  The owner reads these, then runs: python3 scripts/check-host.py --apply --yes")
        return
    for _, write_it, did in steps:
        write_it()
        print(f"check-host: {did}")
    if opt_out:
        print("check-host: no ruleset written (HOST_RULESET=unavailable)")


def run(host: GitHub, ruleset: dict, opt_out: bool, mode: str = "check") -> int:
    """mode: check (read only), plan (--apply: print the writes, make none), apply (--apply --yes)."""
    if mode != "check":
        apply(host, ruleset, opt_out, write=mode == "apply")
    findings, notes = check(host, ruleset, opt_out)
    for note in notes:
        print(f"  · {note}, reported only (HOST_RULESET=unavailable)")
    if findings:
        for finding in findings:
            print(f"  ╳ {finding}", file=sys.stderr)
        print(f"\n  {len(findings)} finding(s) on {host.repo}: the owner runs python3 scripts/check-host.py "
              f"--apply to see the writes, then --apply --yes once, with an admin token.\n  {RULE}", file=sys.stderr)
        return 1
    held = "unprotected, by its owner's opt-out" if notes else "protected by the ruleset"
    print(f"check-host: {host.repo}: main is the default branch, {held}; rebase merges only, "
          "head branches deleted on merge")
    return 0


def current_repo() -> str:
    try:
        done = subprocess.run(["gh", "repo", "view", "--json", "nameWithOwner", "--jq", ".nameWithOwner"],
                              capture_output=True, text=True, encoding="utf-8")
    except FileNotFoundError:
        done = None
    if done is None or done.returncode != 0 or "/" not in done.stdout:
        raise HostError("cannot tell which repository to check: set GITHUB_REPOSITORY=owner/name")
    return done.stdout.strip()


def main(argv: list[str]) -> int:
    # The findings carry a box-drawing cross, which a cp1252 console cannot print (2026-10-09).
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            reconfigure(encoding="utf-8", errors="replace")
    if argv == ["--selftest"]:
        return selftest()
    if argv and argv[0] in ("-h", "--help"):
        print(__doc__)
        return 0
    modes = {(): "check", ("--apply",): "plan", ("--apply", "--yes"): "apply"}
    if tuple(argv) not in modes:
        print("usage: check-host.py [--apply [--yes] | --selftest]", file=sys.stderr)
        return 2
    try:
        opt_out = opted_out(os.environ.get("HOST_RULESET", ""))
        ruleset = load_ruleset(Path(os.environ.get("RULESET") or Path(__file__).resolve().parent / "host-ruleset.json"))
        host = GitHub(os.environ.get("GITHUB_REPOSITORY") or current_repo())
        return run(host, ruleset, opt_out, modes[tuple(argv)])
    except HostError as error:
        print(f"check-host: {error}", file=sys.stderr)
        return 2


class FakeGitHub:
    """A repository in memory. Its rules sit on the default branch, as the ruleset targets it."""

    def __init__(self, default: str = "main", branches: tuple = ("main",), private: bool = False,
                 paid: bool = True, rules: tuple | dict = (), merge: dict | None = None, rulesets: tuple = ()) -> None:
        self.repo, self.default, self.branches = "acme/widget", default, set(branches)
        self.private, self.paid = private, paid
        self.rules = dict(rules) if isinstance(rules, dict) else {kind: set() for kind in rules}
        self.merge = dict(merge if merge is not None else {rest: want for rest, (_, want) in MERGE.items()})
        self.own, self.writes = [dict(own) for own in rulesets], []

    def settings(self) -> dict:
        return {"default": self.default, "private": self.private, **self.merge}

    def rules_on_main(self) -> dict:
        if self.private and not self.paid:
            raise HostError("gh api repos/acme/widget/rules/branches/main: Upgrade to GitHub Pro or make this "
                            "repository public to enable this feature. (HTTP 403)")
        return dict(self.rules) if self.default == "main" else {}

    def branch_exists(self, branch: str) -> bool:
        return branch in self.branches

    def set_default(self, branch: str) -> None:
        self.writes.append(f"default {branch}")
        self.default = branch

    def rename(self, old: str, new: str) -> None:
        self.writes.append(f"rename {old} {new}")
        self.branches, self.default = (self.branches - {old}) | {new}, new if self.default == old else self.default

    def set_merge(self, values: dict) -> None:
        self.writes.append("merge")
        self.merge.update(values)

    def rulesets(self) -> list:
        return [{"id": own["id"], "name": own["name"]} for own in self.own]

    def ruleset(self, ruleset_id: int) -> dict:
        return next(dict(own) for own in self.own if own["id"] == ruleset_id)

    def put_ruleset(self, ruleset_id: int, body: dict) -> None:
        self.writes.append(f"put {ruleset_id}")
        self.rules = {rule["type"]: contexts(rule) for rule in body["rules"]}

    def post_ruleset(self, body: dict) -> None:
        if self.private and not self.paid:
            raise HostError("gh api -X POST repos/acme/widget/rulesets: Upgrade to GitHub Pro or make this "
                            "repository public to enable this feature. (HTTP 403)")
        self.writes.append("post")
        self.own.append({"id": 7, "name": body["name"]})
        self.rules = {rule["type"]: contexts(rule) for rule in body["rules"]}


def selftest() -> int:
    failures: list[str] = []
    ruleset = load_ruleset(Path(__file__).resolve().parent / "host-ruleset.json")
    kinds = [rule["type"] for rule in ruleset["rules"]]
    good = {rest: want for rest, (_, want) in MERGE.items()}

    def outcome(host: FakeGitHub, opt_out: bool = False, mode: str = "check", ruleset: dict = ruleset) -> tuple[int, str]:
        said = io.StringIO()
        with contextlib.redirect_stdout(said), contextlib.redirect_stderr(said):
            try:
                code = run(host, ruleset, opt_out, mode)
            except HostError as error:
                print(f"check-host: {error}")
                code = 2
        return code, said.getvalue()

    def expect(what: str, got: tuple[int, str], code: int, *held: str, absent: tuple = ()) -> None:
        if got[0] != code or any(text not in got[1] for text in held) or any(text in got[1] for text in absent):
            failures.append(f"{what}: exit {got[0]}, wanted {code}:\n{got[1]}")

    # Each drift fails for its own reason, and a setting GitHub does not show is an error, not a pass.
    expect("a held repository", outcome(FakeGitHub(rules=kinds)), 0, "protected by the ruleset")
    expect("master as the default", outcome(FakeGitHub("master", ("master",), rules=kinds)), 1,
           "DEFAULT  the default branch is master")
    expect("no ruleset", outcome(FakeGitHub()), 1, *(f"no active {kind} rule" for kind in kinds))
    admin = {"actor_id": 5, "actor_type": "RepositoryRole", "bypass_mode": "always"}
    expect("a ruleset an admin bypasses", outcome(FakeGitHub(rules=kinds, rulesets=(
        {"id": 3, "name": "main", "bypass_actors": [admin]},))), 1, "lets 1 actor(s) bypass it (RepositoryRole 5)")
    expect("the ruleset with no bypass", outcome(FakeGitHub(rules=kinds, rulesets=(
        {"id": 3, "name": "main", "bypass_actors": []},))), 0, "protected by the ruleset")
    for kind in kinds:
        expect(f"main without {kind}", outcome(FakeGitHub(rules=[k for k in kinds if k != kind])), 1,
               f"no active {kind} rule", absent=tuple(f"no active {k} rule" for k in kinds if k != kind))
    # The opt-in file that also requires CI (2026-12-22): the rule must name the same job.
    needs = {"type": "required_status_checks", "parameters": {"required_status_checks": [{"context": "gates"}]}}
    strict = {**ruleset, "rules": [*ruleset["rules"], needs]}
    held = {kind: set() for kind in kinds}
    expect("a required check that is held", outcome(FakeGitHub(rules={**held, needs["type"]: {"gates"}}), ruleset=strict),
           0, "protected by the ruleset")
    expect("no required check at all", outcome(FakeGitHub(rules=held), ruleset=strict), 1,
           "no active required_status_checks rule")
    expect("another job required instead", outcome(FakeGitHub(rules={**held, needs["type"]: {"lint"}}), ruleset=strict),
           1, "does not require the gates status check")
    expect("--apply with the opt-in file", outcome(FakeGitHub(), mode="apply", ruleset=strict), 0, "protected by the ruleset")
    for rest, (graphql, want) in MERGE.items():
        expect(f"{rest} flipped", outcome(FakeGitHub(rules=kinds, merge={**good, rest: not want})), 1,
               f"MERGE  {rest} is {json.dumps(not want)}")
        expect(f"{rest} not shown", outcome(FakeGitHub(rules=kinds, merge={**good, rest: None})), 2,
               f"did not show {graphql}")
    expect("the opt-out on a private repository", outcome(FakeGitHub(private=True), opt_out=True), 0,
           "reported only", "unprotected")
    expect("the opt-out on a public repository", outcome(FakeGitHub(), opt_out=True), 1, "not private")
    # GitHub Free answers the rules read of a private repository with a 403 (2026-10-18): under the
    # opt-out it is never read, so the morning check passes on the merge settings alone.
    expect("the opt-out on a private repository on GitHub Free", outcome(FakeGitHub(private=True, paid=False),
           opt_out=True), 0, "is not checked", "unprotected")
    expect("the opt-out on GitHub Free with a merge setting off",
           outcome(FakeGitHub(private=True, paid=False, merge={**good, "allow_squash_merge": True}), opt_out=True),
           1, "MERGE  allow_squash_merge")
    expect("no opt-out on a private repository on GitHub Free", outcome(FakeGitHub(private=True, paid=False)), 2,
           "Upgrade to GitHub Pro", "HOST_RULESET: unavailable")

    # --apply alone is the plan the owner approves: it names every write, makes none, and the check
    # that follows still fails. A setting already at its value is not in the plan.
    planned = FakeGitHub("master", ("master",), merge={**good, "allow_squash_merge": True})
    expect("--apply without --yes", outcome(planned, mode="plan"), 1, "would make 3 write(s)", "has made none",
           "rename master to main", "allow_squash_merge to false (now true)", "create the ruleset main",
           "--apply --yes", "DEFAULT  the default branch is master", absent=("delete_branch_on_merge to",))
    if planned.writes:
        failures.append(f"--apply without --yes wrote {planned.writes}")
    expect("--apply without --yes under the opt-out, nothing to write",
           outcome(FakeGitHub(private=True, paid=False), opt_out=True, mode="plan"), 0, "nothing to write")

    # --apply --yes sets what is missing, writes only through the host, and ends on a passing check.
    fresh = FakeGitHub("master", ("master",), merge={**good, "allow_squash_merge": True, "delete_branch_on_merge": False})
    expect("--apply on a repository with nothing set", outcome(fresh, mode="apply"), 0,
           "renamed master to main", "git branch -m master main", "protected by the ruleset")
    moved = FakeGitHub("develop", ("develop", "main"), rulesets=({"id": 3, "name": "main"},))
    expect("--apply where main and the ruleset exist", outcome(moved, mode="apply"), 0,
           "main is now the default branch (develop was)")
    free = FakeGitHub(private=True, paid=False)
    expect("--apply on a private repository on GitHub Free", outcome(free, mode="apply"), 2, "GitHub Free")
    waived = FakeGitHub(private=True, paid=False)
    expect("--apply under the opt-out", outcome(waived, opt_out=True, mode="apply"), 0, "no ruleset written")
    for host, wrote in ((fresh, ["rename master main", "merge", "post"]), (moved, ["default main", "put 3"]),
                        (waived, [])):
        if host.writes != wrote:
            failures.append(f"--apply wrote {host.writes}, wanted {wrote}")

    # The inputs: an opt-out value that means nothing, and ruleset files that hold main to nothing.
    try:
        opted_out("none")
        failures.append("HOST_RULESET=none was accepted")
    except HostError:
        pass
    with tempfile.TemporaryDirectory() as tmp:
        for text in ('{"name": "main", "rules": []}', '{"rules": [{"type": "deletion"}]}', "[]", "not json"):
            (Path(tmp) / "ruleset.json").write_text(text, encoding="utf-8")
            try:
                load_ruleset(Path(tmp) / "ruleset.json")
                failures.append(f"the ruleset {text!r} was accepted")
            except HostError:
                pass

    # The real class: the commands gh receives, with subprocess.run stubbed. The GraphQL answer is
    # the probe's for this skill's repository (2026-10-15): GitHub's defaults, three findings.
    calls: list = []
    answers = {
        "graphql": '{"data": {"repository": {"defaultBranchRef": {"name": "main"}, "isPrivate": false, '
                   '"rebaseMergeAllowed": true, "squashMergeAllowed": true, "mergeCommitAllowed": true, '
                   '"deleteBranchOnMerge": false}}}',
        "repos/acme/widget/rules/branches/main": '[{"type": "deletion"}, {"type": "required_status_checks", '
                                                 '"parameters": {"required_status_checks": [{"context": "gates"}]}}]',
        "repos/acme/widget/rulesets?includes_parents=false": '[{"id": 3, "name": "main"}]',
        "repos/acme/widget/rulesets/3": '{"id": 3, "name": "main", "bypass_actors": '
                                        '[{"actor_id": 5, "actor_type": "RepositoryRole", "bypass_mode": "always"}]}',
    }

    def stub(cmd: list, input: str | None = None, **_: object) -> subprocess.CompletedProcess:
        calls.append((cmd[2:], input))
        if cmd[2:] == ["repos/acme/widget/branches/main"]:
            return subprocess.CompletedProcess(cmd, 1, "", "gh: Not Found (HTTP 404)")
        if cmd[2:] == ["repos/acme/widget/branches/gone"]:
            return subprocess.CompletedProcess(cmd, 1, "", "gh: Resource not accessible by integration (HTTP 403)")
        return subprocess.CompletedProcess(cmd, 0, answers.get(cmd[2], ""), "")

    real, subprocess.run = subprocess.run, stub
    try:
        host = GitHub("acme/widget")
        seen = host.settings()
        if seen != {"default": "main", "private": False, **{rest: rest != "delete_branch_on_merge" for rest in MERGE}}:
            failures.append(f"the probe's GraphQL answer read as {seen}")
        findings, _ = check(host, ruleset, False)
        if len(findings) != 6:
            failures.append(f"the probe's answer gave {len(findings)} findings, wanted 6: {findings}")
        if contexts(needs) != {"gates"} or GitHub("acme/widget").rules_on_main().get(needs["type"]) != {"gates"}:
            failures.append("the required checks GitHub reports were not read")
        calls.pop()  # that extra read is not one of the documented calls below
        if host.branch_exists("main"):
            failures.append("a 404 read as a branch that exists")
        try:
            host.branch_exists("gone")
            failures.append("a 403 read as a branch that is not there, which --apply would rename over")
        except NotFound:
            failures.append("a 403 read as a 404")
        except HostError:
            pass
        host.set_default("main")
        host.rename("master", "main")
        host.set_merge(good)
        host.put_ruleset(host.rulesets()[0]["id"], ruleset)
        host.post_ruleset(ruleset)
    finally:
        subprocess.run = real
    sent = [(args[:4] if args[0] == "-X" else args[:1], json.loads(body) if body else None) for args, body in calls]
    wanted = [
        (["graphql"], None), (["graphql"], None), (["repos/acme/widget/rules/branches/main"], None),
        (["repos/acme/widget/rulesets?includes_parents=false"], None), (["repos/acme/widget/rulesets/3"], None),
        (["repos/acme/widget/branches/main"], None), (["repos/acme/widget/branches/gone"], None),
        (["-X", "PATCH", "repos/acme/widget", "--input"], {"default_branch": "main"}),
        (["-X", "POST", "repos/acme/widget/branches/master/rename", "--input"], {"new_name": "main"}),
        (["-X", "PATCH", "repos/acme/widget", "--input"], good),
        (["repos/acme/widget/rulesets?includes_parents=false"], None),
        (["-X", "PUT", "repos/acme/widget/rulesets/3", "--input"], ruleset),
        (["-X", "POST", "repos/acme/widget/rulesets", "--input"], ruleset),
    ]
    if sent != wanted:
        failures.append("gh received:\n" + "\n".join(map(str, sent)))
    # GitHub's names, spelled once more: the probe's answer is true for three of them, so a swap
    # between those would read the same.
    spelled = {"allow_merge_commit": "mergeCommitAllowed", "allow_squash_merge": "squashMergeAllowed",
               "allow_rebase_merge": "rebaseMergeAllowed", "delete_branch_on_merge": "deleteBranchOnMerge"}
    if {rest: graphql for rest, (graphql, _) in MERGE.items()} != spelled:
        failures.append(f"the merge settings map to {MERGE}, not GitHub's names")
    query = next(args for args, _ in calls if args[0] == "graphql")
    if not all(f"{graphql} " in query[2] for graphql, _ in MERGE.values()) or query[3:] != ["-f", "owner=acme", "-f", "name=widget"]:
        failures.append(f"the GraphQL call was {query}")

    for failure in failures:
        print(f"check-host.py --selftest: {failure}")
    if failures:
        return 1
    print("check-host.py --selftest: each drift fails for its own reason (the default branch, each rule, each "
          "merge setting), a setting GitHub does not show and a ruleset naming no rule are errors, the opt-out "
          "holds only on a private repository, --apply names its writes and makes none, --apply --yes renames or "
          "repoints, writes the merge settings that differ and "
          "creates or updates the ruleset, and gh receives the documented calls")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
