#!/usr/bin/env python3
"""The per-class mutation gate for atelier's PIT runs.

PIT's mutationThreshold judges the whole run's score, so a weak class passes beside strong ones
(found 2026-10-23, the same gap as Stryker's break). This reads the XML report the run just wrote
and holds each class to the same threshold, read from pom.xml. A nested class counts toward its
outer class, the unit pit-changed.sh targets.

  python3 scripts/check-pit-score.py             every class in target/pit-reports/mutations.xml
  python3 scripts/check-pit-score.py --targeted com.x.domain.UserId,...
                                                 pit-changed.sh's narrowed run: an empty report passes
                                                 when every targeted class compiled, so a change to a
                                                 logic-free record or sealed interface is not a red CI
  python3 scripts/check-pit-score.py --selftest  planted reports, no PIT

The pom must ask PIT for XML (outputFormats XML and HTML, references/java-quarkus.md). Exit 0
passes; 1 is a class below the threshold, or a report or threshold that is missing, unreadable or
empty, never a pass. The one exception is --targeted: a narrowed run over classes that all
compiled (target/classes holds each) and gave PIT nothing to mutate. Until 2026-12-21 a change
touching only such a class failed CI with no test able to fix it. The full sweep never passes it.
"""
from __future__ import annotations

import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

REPORT = Path("target/pit-reports/mutations.xml")
POM = Path("pom.xml")
CLASSES = Path("target/classes")


def uncompiled(targeted: list[str], classes_dir: Path) -> list[str]:
    """The targeted classes with no .class file: a typo or a stale path, never logic-free code."""
    return [cls for cls in targeted if not (classes_dir / (cls.replace(".", "/") + ".class")).is_file()]


def threshold_of(pom_text: str) -> int | None:
    match = re.search(r"<mutationThreshold>\s*(\d+)\s*</mutationThreshold>", pom_text)
    return int(match.group(1)) if match else None


def scores_of(report_xml: str) -> dict[str, tuple[int, int]]:
    """(detected, total) per outer class: PIT's own score, detected over every mutation."""
    scores: dict[str, tuple[int, int]] = {}
    for mutation in ET.fromstring(report_xml).iter("mutation"):
        cls = (mutation.findtext("mutatedClass") or "").split("$", 1)[0]
        detected, total = scores.get(cls, (0, 0))
        scores[cls] = (detected + (mutation.get("detected") == "true"), total + 1)
    return scores


def judge(report_xml: str, pom_text: str, missing: list[str] | None = None) -> tuple[list[str], list[str]]:
    """missing is None for the full sweep; for a --targeted run, the targeted classes that did not compile."""
    threshold = threshold_of(pom_text)
    if threshold is None:
        return [], ["pom.xml sets no <mutationThreshold>; atelier's is 90"]
    try:
        scores = scores_of(report_xml)
    except ET.ParseError as error:
        return [], [f"{REPORT} is not XML ({error})"]
    if not scores:
        if missing == []:
            return ["  every targeted class compiled and holds nothing to mutate (no logic)"], []
        if missing:
            return [], [f"{REPORT} holds no mutation and these targeted classes never compiled: {', '.join(missing)}"]
        return [], [f"{REPORT} holds no mutation: the run mutated nothing"]
    lines, failures = [], []
    for cls, (detected, total) in sorted(scores.items()):
        score = 100 * detected / total
        lines.append(f"  {cls}  {score:.2f}")
        if score < threshold:
            failures.append(f"{cls}  score={score:.2f}  required={threshold}")
    return lines, failures


def main(argv: list[str]) -> int:
    if not REPORT.is_file() or not POM.is_file():
        print(f"pit-score: needs {REPORT} and {POM}; the pom must ask PIT for XML and the run must have finished", file=sys.stderr)
        return 1
    missing = None
    if "--targeted" in argv:
        at = argv.index("--targeted")
        targeted = [c for c in (argv[at + 1] if at + 1 < len(argv) else "").split(",") if c and "$" not in c]
        if not targeted:
            print("pit-score: --targeted needs the comma-separated classes the run targeted", file=sys.stderr)
            return 1
        missing = uncompiled(targeted, CLASSES)
    lines, failures = judge(REPORT.read_text(encoding="utf-8"), POM.read_text(encoding="utf-8"), missing)
    print("pit-score: per-class scores")
    print("\n".join(lines))
    if not failures:
        print("pit-score: every class meets the mutation threshold.")
        return 0
    print("\npit-score: per-class gate violations:", file=sys.stderr)
    for failure in failures:
        print(f"  {failure}", file=sys.stderr)
    print("\npit-score: strengthen the tests that pin these classes, never lower the threshold.", file=sys.stderr)
    return 1


def _mutation(cls: str, detected: bool) -> str:
    return f"<mutation detected='{str(detected).lower()}'><mutatedClass>{cls}</mutatedClass></mutation>"


def selftest() -> int:
    pom = "<project><mutationThreshold>90</mutationThreshold></project>"
    strong = [_mutation("app.domain.Strong", True)] * 18 + [_mutation("app.domain.Strong", False)] * 2
    weak = [_mutation("app.domain.Weak$Rules", True)] + [_mutation("app.domain.Weak", False)] * 2
    report = "<mutations>" + "".join(strong + weak) + "</mutations>"
    checks = [
        (judge(report, pom)[1] == ["app.domain.Weak  score=33.33  required=90"],
         f"a weak class beside a strong one (the run totals 82.61) gave {judge(report, pom)[1]}, not Weak alone, nested folded in"),
        (judge("<mutations/>", pom)[1][0].endswith("mutated nothing"), "an empty report passed"),
        (judge("<mutations/>", pom, [])[1] == [], "a narrowed run over compiled logic-free classes failed"),
        ("never compiled: app.domain.Typo" in (judge("<mutations/>", pom, ["app.domain.Typo"])[1] or [""])[0],
         "a narrowed run over a class that never compiled passed"),
        (judge(report, pom, [])[1] == ["app.domain.Weak  score=33.33  required=90"], "a narrowed run let a weak class pass"),
        (judge(report, "<project/>")[1][0].startswith("pom.xml sets no"), "a pom with no threshold passed"),
        (judge("<mutations>", pom)[1][0].endswith(")") and "not XML" in judge("<mutations>", pom)[1][0], "a truncated report passed"),
    ]
    failed = [message for ok, message in checks if not ok]
    for message in failed:
        print(f"pit-score: selftest FAIL: {message}", file=sys.stderr)
    if failed:
        return 1
    print("pit-score: selftest OK: a weak class fails beside a strong one at the line, a nested class counts "
          "toward its outer one, an empty report, a pom with no threshold and a truncated report fail; a narrowed "
          "run passes an empty report only when every targeted class compiled, and still fails a weak class")
    return 0


if __name__ == "__main__":
    sys.exit(selftest() if "--selftest" in sys.argv[1:] else main(sys.argv[1:]))
