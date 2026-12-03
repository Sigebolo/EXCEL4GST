"""Repo guard for EXCEL4GST, run by the Kiro hooks in .kiro/hooks/ (and usable by hand).

Fails (exit 1, reason on stderr) when the public repo is about to carry something it must not:
  1. a credential: GitHub / OpenAI / Google / AWS / Slack token shapes, or a private key block;
  2. product code from the owner's commercial platform (its source paths);
  3. a missing /.kiro directory, or /.kiro listed in .gitignore (Kiroween disqualifies that);
  4. client data: a committed *.csv that is not a sample-*.csv, or any *.xlsm.

Only tracked and staged files are scanned (git ls-files), so build output in dist/ is ignored.
`python scripts/kiro_guard.py --selftest` proves every rule can still fire.
"""

import os
import re
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SELF = os.path.relpath(os.path.abspath(__file__), ROOT).replace("\\", "/")

SECRETS = [
    ("GitHub token", re.compile(r"\b(ghp|gho|ghs|ghu|github_pat)_[A-Za-z0-9_]{20,}")),
    ("OpenAI-style key", re.compile(r"\bsk-[A-Za-z0-9_\-]{20,}")),
    ("Google API key", re.compile(r"\bAIza[0-9A-Za-z_\-]{35}")),
    ("AWS access key", re.compile(r"\bAKIA[0-9A-Z]{16}\b")),
    ("Slack token", re.compile(r"\bxox[abprs]-[A-Za-z0-9\-]{10,}")),
    ("private key block", re.compile(r"-----BEGIN [A-Z ]*PRIVATE KEY-----")),
]
PRODUCT_PATHS = re.compile(r"\b(AI_CA_Web/|aixero/|AI_CA_II/)")
TEXT_EXT = {".py", ".bas", ".cls", ".md", ".json", ".ps1", ".txt", ".yml", ".yaml", ".toml",
            ".cfg", ".ini", ".gitignore", ""}


def tracked_files(root):
    out = subprocess.check_output(["git", "-C", root, "ls-files", "--cached",
                                   "--others", "--exclude-standard"])
    return [line for line in out.decode("utf-8").splitlines() if line]


def check(root, files):
    problems = []
    if not os.path.isdir(os.path.join(root, ".kiro")):
        problems.append("/.kiro is missing at the repo root")
    gitignore = os.path.join(root, ".gitignore")
    if os.path.exists(gitignore):
        with open(gitignore, encoding="utf-8", errors="replace") as handle:
            for number, line in enumerate(handle, 1):
                rule = line.strip()
                if rule and not rule.startswith("#") and ".kiro" in rule and not rule.startswith("!"):
                    problems.append(".gitignore:%d ignores .kiro (%r)" % (number, rule))
    for rel in files:
        lower = rel.lower()
        name = os.path.basename(lower)
        if lower.endswith(".xlsm"):
            problems.append("%s: workbooks with macros do not belong in git (ship as a Release)" % rel)
        if lower.endswith(".csv") and not name.startswith("sample-"):
            problems.append("%s: looks like client data (only sample-*.csv may be committed)" % rel)
        if rel == SELF or os.path.splitext(name)[1] not in TEXT_EXT:
            continue
        path = os.path.join(root, rel)
        if not os.path.isfile(path):
            continue
        with open(path, encoding="utf-8", errors="replace") as handle:
            for number, line in enumerate(handle, 1):
                for label, pattern in SECRETS:
                    if pattern.search(line):
                        problems.append("%s:%d: %s" % (rel, number, label))
                if PRODUCT_PATHS.search(line):
                    problems.append("%s:%d: product source path %r"
                                    % (rel, number, PRODUCT_PATHS.search(line).group(1)))
    return problems


def selftest():
    """Every rule must fire on a planted input; a guard that cannot fail proves nothing."""
    with tempfile.TemporaryDirectory() as tmp:
        planted = {
            "a.md": "token ghp_" + "A" * 36 + "\n",
            "b.py": "KEY = 'AIza" + "B" * 35 + "'\n",
            "c.bas": "' see AI_CA_Web/backend\n",
            "client.csv": "x\n",
            "book.xlsm": "",
            "sample-ok.csv": "x\n",
        }
        for rel, text in planted.items():
            with open(os.path.join(tmp, rel), "w", encoding="utf-8") as handle:
                handle.write(text)
        with open(os.path.join(tmp, ".gitignore"), "w", encoding="utf-8") as handle:
            handle.write("# .kiro must never be ignored\n.kiro/\n")
        found = "\n".join(check(tmp, list(planted)))
        expected = ["/.kiro is missing", "ignores .kiro", "GitHub token", "Google API key",
                    "product source path", "client.csv", "book.xlsm"]
        missing = [item for item in expected if item not in found]
        if "sample-ok.csv" in found:
            missing.append("sample-ok.csv was flagged but is allowed")
        if missing:
            print("SELFTEST FAILED, rules that did not fire: %s" % missing, file=sys.stderr)
            return 1
    print("selftest ok: %d rules fired on planted input" % len(expected))
    return 0


def main(argv):
    if "--selftest" in argv:
        return selftest()
    problems = check(ROOT, tracked_files(ROOT))
    if problems:
        print("kiro_guard: %d problem(s) - fix before committing:" % len(problems), file=sys.stderr)
        for problem in problems:
            print("  - " + problem, file=sys.stderr)
        return 1
    print("kiro_guard: clean")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
