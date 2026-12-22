#!/usr/bin/env bash
#
# Block Maven version drift in every tracked pom.xml (Java variant, rule 19):
#
#   1. Version ranges, e.g. <version>[1.0,)</version> or (,2.0]:
#      Maven resolves them to whatever is newest that day, which is the
#      "latest" footgun with different syntax. Builds must be reproducible.
#      Read in <version> elements AND in version properties (<junit.version>),
#      where the canonical pom keeps every pin: a range in a property passed
#      until 2026-09-27.
#   2. -SNAPSHOT versions in <parent>, <dependencies>, <plugins>, or <extensions> blocks, or
#      in a version property: a snapshot is mutable upstream, so the same
#      commit builds differently over time. A single-module project's own
#      <version> may be a SNAPSHOT during development; in a multi-module repo a
#      child's <parent> is that SNAPSHOT and both this gate and the enforcer
#      reject it, so keep release versions there and bump them at release.
#   3. A mock library (rule 13): Mockito, EasyMock, PowerMock, JMockit, JMock
#      or the Quarkus mockito (both names) and panache-mock extensions, as a
#      <groupId> or an <artifactId>. Hand-written fakes implement the ports. The
#      enforcer's bannedDependencies is the build-time authority (it sees
#      transitives too); this is the fast echo that stops the declaration
#      before the commit.
#
#   4. An <app.package> with no source under src/main/java: the coverage tiers
#      and the mutation scope are written against it, so the sample's package
#      left in place matched no class and both gates passed (2026-12-22). A
#      module is judged on the value it inherits from its parent pom. Inert
#      without the property, without Java sources, and on a value this script
#      cannot resolve (a ${...} from a profile or the command line).
#
# The pom is read as XML (python3), so a comment, a value on its own line and a
# dependency on one line mean here what they mean to Maven.
#
# The maven-enforcer-plugin (requireReleaseDeps, banDynamicVersions,
# bannedDependencies) is the build-time authority; this hook is the fast
# pre-commit echo of it.
# See skills/atelier/references/java-quarkus.md (pom.xml conventions).

set -euo pipefail

# One line per finding: its kind, the pom, the detail.
scan() {
  python3 - <<'PY'
import os, re, subprocess, sys
import xml.etree.ElementTree as ET

sys.stdout.reconfigure(encoding="utf-8", newline="\n")  # Windows writes cp1252 and CRLF otherwise

MOCK_GROUP = re.compile(r"org\.(mockito|easymock|powermock|jmockit|jmock)")
MOCK_ARTIFACT = re.compile(
    r"mockito-[a-z0-9-]+|easymock|easymockclassextension|powermock-[a-z0-9-]+|jmockit"
    r"|jmock(-[a-z0-9-]+)?|quarkus-junit5?-mockito|quarkus-panache-mock")
VERSION_PROPERTY = re.compile(r"[A-Za-z0-9_.-]*[.-]version")
RESOLVED_BLOCKS = {"parent", "dependencies", "plugins", "extensions"}


def found(kind, pom, detail):
    print(kind, pom, " ".join(detail.split()), sep="\t")


def tag(node):
    return node.tag.rsplit("}", 1)[-1] if isinstance(node.tag, str) else ""


def child(node, name):
    return next((c for c in node if tag(c) == name), None) if node is not None else None


def text(node):
    return (node.text or "").strip() if node is not None else ""


def walk(node, above=()):
    """Every element with the names of the elements above it."""
    yield node, above
    for c in node:
        yield from walk(c, (*above, tag(node)))


def load(pom):
    try:
        return ET.parse(pom).getroot()
    except (ET.ParseError, OSError) as error:
        return error


def parent_pom(pom, root):
    """The parent's path when it is in this tree, as Maven looks for it: relativePath, default ../pom.xml."""
    parent = child(root, "parent")
    if parent is None:
        return None
    relative = child(parent, "relativePath")
    path = "../pom.xml" if relative is None else text(relative)
    if not path:
        return None
    path = os.path.normpath(os.path.join(os.path.dirname(pom), path))
    path = os.path.join(path, "pom.xml") if os.path.isdir(path) else path
    found = load(path) if os.path.isfile(path) else None
    if not isinstance(found, ET.Element):
        return None
    return path if text(child(found, "artifactId")) == text(child(parent, "artifactId")) else None


def properties(pom):
    """This pom's properties over the ones it inherits, and the pom that sets <app.package>."""
    chain = []
    while pom and pom not in chain:
        chain.append(pom)
        pom = parent_pom(pom, load(pom))
    values, setter = {}, None
    for path in reversed(chain):
        root = load(path)
        own = child(root, "properties")
        for node in own if own is not None else ():
            values[tag(node)] = text(node)
        if child(own, "app.package") is not None:
            setter = path
        group = text(child(root, "groupId")) or text(child(child(root, "parent"), "groupId"))
        if group:
            values["project.groupId"] = group
        values["project.artifactId"] = text(child(root, "artifactId"))
        values["project.parent.groupId"] = text(child(child(root, "parent"), "groupId"))
    return values, setter


def resolve(value, values):
    """The value with each ${name} replaced, or None when one is unknown or refers to itself."""
    for _ in range(10):
        if "${" not in value:
            return value
        value = re.sub(r"\$\{([^}]+)\}", lambda m: values.get(m[1]) or m[0], value)
    return None


def java_under(folder):
    return any(name.endswith(".java") and name != "module-info.java"
               for _, _, names in os.walk(folder) for name in names)


def check_package(pom):
    sources = os.path.join(os.path.dirname(pom), "src/main/java")
    if not java_under(sources):
        return
    values, setter = properties(pom)
    package = resolve(values.get("app.package", ""), values)
    if not package or java_under(os.path.join(sources, *package.split("."))):
        return
    where = "" if setter == pom else f" (inherited from {setter})"
    found("package", pom, f"{package}{where}, and {sources}")


def check(pom):
    root = load(pom)
    if not isinstance(root, ET.Element):
        # Under src/ it is a template or a fixture, which no build reads.
        if "src" not in pom.split("/"):
            found("xml", pom, str(root))
        return
    ranges, snapshots, mocks = [], [], []
    for node, above in walk(root):
        name, value = tag(node), text(node)
        shown = f"<{name}>{value}"
        version_property = VERSION_PROPERTY.fullmatch(name)
        if (name == "version" or version_property) and re.search(r"[][()]", value):
            ranges.append(shown)
        if "-SNAPSHOT" in value and (
                version_property or (name == "version" and RESOLVED_BLOCKS.intersection(above))):
            snapshots.append(shown)
        # An <exclusion> keeps a transitive mock library out, and an <exclude> of the enforcer's
        # ban list is not a declaration.
        pattern = {"groupId": MOCK_GROUP, "artifactId": MOCK_ARTIFACT}.get(name)
        if pattern and pattern.fullmatch(value) and "exclusions" not in above:
            mocks.append(shown)
    for kind, hits in ("range", ranges), ("snapshot", snapshots), ("mock", mocks):
        if hits:
            found(kind, pom, ", ".join(hits))
    check_package(pom)


# --others --exclude-standard: a brand-new pom is checked before its first commit too, not only
# once tracked.
listed = subprocess.run(
    ["git", "ls-files", "-z", "--cached", "--others", "--exclude-standard", "*pom.xml"],
    check=True, stdout=subprocess.PIPE).stdout.decode("utf-8")
for path in sorted(set(filter(None, listed.split("\0")))):
    if os.path.isfile(path):
        check(path)
PY
}

findings=$(scan)
[ -n "$findings" ] || exit 0

while IFS=$'\t' read -r kind pom detail; do
  case "$kind" in
  range)
    echo "  ╳ $pom declares a version range; pin an exact version (rule 19): $detail" >&2
    ;;
  snapshot)
    echo "  ╳ $pom pins a -SNAPSHOT dependency; use a released version (rule 19): $detail" >&2
    ;;
  mock)
    echo "  ╳ $pom declares a mock library; hand-written fakes implement the ports (rule 13): $detail" >&2
    ;;
  package)
    echo "  ╳ $pom: <app.package> is $detail has no such package, so the coverage and mutation gates judge nothing; set it to the root package of these sources" >&2
    ;;
  *)
    echo "  ╳ $pom does not parse as XML: $detail" >&2
    ;;
  esac
done <<<"$findings"
exit 1
