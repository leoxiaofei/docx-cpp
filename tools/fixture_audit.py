#!/usr/bin/env python3
"""Fixture audit: does re-saving a document keep what was in it?

The round-trip *stability* check (`docx_roundtrip` twice and compare) only proves
the reader is idempotent -- a document can be perfectly stable while silently
losing content on the first pass (that is exactly what happened with floating
images, tracked changes and content controls). This audit measures the other
thing: for every fixture, is each feature marker still present after a read and
write?

Usage:
    python tools/fixture_audit.py --fixtures third_party/docx-rs/fixtures \
        --roundtrip build/tools/docx_roundtrip

    # accept the current losses as the baseline (review the diff first!)
    python tools/fixture_audit.py ... --update-baseline

Exit status is non-zero when a marker is lost more often than the baseline
allows, so CI catches a regression the moment it is introduced.
"""

import argparse
import json
import pathlib
import re
import subprocess
import sys
import tempfile
import zipfile

# Feature markers: name -> regex. Deliberately coarse: they answer "is this
# construct still in the package", not "is it byte-identical" (the separate
# stability check covers that).
MARKERS = [
    ("table", r"<w:tbl[ >]"),
    ("nested table", r"<w:tc>.*?<w:tbl[ >]"),
    ("table look", r"<w:tblLook[ >]"),
    ("gridBefore/gridAfter", r"<w:gridBefore[ >]|<w:gridAfter[ >]"),
    ("cell noWrap", r"<w:noWrap[ >/]"),
    ("cell fit text", r"<w:tcFitText[ >/]"),
    ("footnote settings", r"<w:footnotePr"),
    ("endnote settings", r"<w:endnotePr"),
    ("header/footer", r"<w:hdr[ >]|<w:ftr[ >]"),
    ("image", r"<w:drawing[ >]"),
    ("floating image", r"<wp:anchor[ >]"),
    ("vml pict", r"<w:pict[ >]"),
    ("text box / shape", r"<w:txbxContent|<wps:wsp"),
    ("content control", r"<w:sdt[ >]"),
    ("tracked insert", r"<w:ins[ >]"),
    ("tracked delete", r"<w:del[ >]"),
    ("field", r"<w:fldChar|<w:fldSimple[ >]"),
    ("field instruction", r"<w:instrText"),
    ("toc field", r"<w:instrText[^>]*>[^<]*\bTOC\b"),
    ("equation", r"<m:oMath[ >]"),
    ("embedded object", r"<w:object[ >]"),
    ("alternate content", r"<mc:AlternateContent"),
    ("comment", r"<w:comment[ >]"),
    ("modern comments", r"<w15:commentEx"),
    ("footnote", r"<w:footnote[ >]"),
    ("hyperlink", r"<w:hyperlink[ >]"),
    ("bullet numbering", r"<w:numPr"),
    ("custom doc property", r"<property[ >]"),
]

PART_SUFFIXES = (".xml",)
PART_PREFIXES = ("word/", "docProps/")

# Revision snapshots hold a *copy* of the properties as they were before an edit
# (`w:pPrChange` wraps an old `<w:pPr>`). They are history, not live content, so
# they are stripped before matching -- otherwise a dropped revision looks like a
# dropped feature. Self-closing and paired forms need separate patterns: a lazy
# `.*?` in one combined pattern stops at the first `<w:foo/>` inside the block.
_REVISION_NAMES = (
    r"pPrChange|rPrChange|sectPrChange|tblPrChange|tblGridChange|trPrChange|"
    r"tcPrChange|numberingChange|cellIns|cellDel|cellMerge")
REVISION_SELF_CLOSING = re.compile(r"<w:(?:" + _REVISION_NAMES + r")\b[^>]*/>")
REVISION_PAIRED = re.compile(
    r"<w:(?:" + _REVISION_NAMES + r")\b[^>]*>.*?</w:(?:" + _REVISION_NAMES + r")>",
    re.S)


def strip_revisions(text):
    return REVISION_PAIRED.sub("", REVISION_SELF_CLOSING.sub("", text))


def package_text(path):
    """Concatenate every XML part the audit looks at."""
    chunks = []
    with zipfile.ZipFile(path) as package:
        for name in package.namelist():
            if not name.startswith(PART_PREFIXES) or not name.endswith(PART_SUFFIXES):
                continue
            try:
                chunks.append(strip_revisions(package.read(name).decode("utf8", "ignore")))
            except Exception:
                continue
    return "\n".join(chunks)


def markers_present(text):
    return {name for name, pattern in MARKERS if re.search(pattern, text)}


def audit(fixtures, roundtrip, workdir):
    lost = {name: [] for name, _ in MARKERS}
    rejected = []
    total = 0
    seen = {name: 0 for name, _ in MARKERS}

    for path in sorted(fixtures.rglob("*.docx")):
        total += 1
        source = package_text(path)
        source_markers = markers_present(source)
        for name in source_markers:
            seen[name] += 1

        output = workdir / (path.stem + "_rt.docx")
        result = subprocess.run(
            [roundtrip, str(path), str(output)],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        if result.returncode != 0:
            rejected.append((path.name, result.stderr.decode("utf8", "ignore").strip()))
            continue
        if not output.exists():
            rejected.append((path.name, "no output produced"))
            continue

        kept = markers_present(package_text(output))
        for name in source_markers - kept:
            lost[name].append(path.name)

    return total, seen, lost, rejected


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--fixtures", required=True, type=pathlib.Path)
    parser.add_argument("--roundtrip", required=True, type=pathlib.Path)
    parser.add_argument("--baseline", type=pathlib.Path,
                        default=pathlib.Path(__file__).with_name("fixture_baseline.json"))
    parser.add_argument("--update-baseline", action="store_true")
    parser.add_argument("--workdir", type=pathlib.Path, default=pathlib.Path("build/fixture_audit"),
                        help="where the rebuilt packages are written (default: build/fixture_audit)")
    parser.add_argument("--quiet", action="store_true")
    args = parser.parse_args()

    allowed = {}
    if args.baseline.exists():
        with open(args.baseline, encoding="utf8") as handle:
            allowed = json.load(handle).get("allowed_marker_losses", {})

    args.workdir.mkdir(parents=True, exist_ok=True)
    total, seen, lost, rejected = audit(args.fixtures, str(args.roundtrip), args.workdir)

    if args.update_baseline:
        categories = {}
        if args.baseline.exists():
            with open(args.baseline, encoding="utf8") as handle:
                categories = json.load(handle).get("categories", {})
        payload = {
            "note": [
                "Known content losses when a fixture is read and written again, per marker.",
                "Produced by tools/fixture_audit.py; the counts are the number of the 71",
                "docx-rs fixtures whose source contains the marker but whose rebuilt package",
                "does not. Lower a number when a loss is fixed; adding or raising one needs a",
                "reviewed reason, because it means content a user can see stops surviving a",
                "save. Each entry maps to a phase in the roadmap.",
            ],
            "categories": categories,
            "allowed_marker_losses": {name: len(files) for name, files in lost.items() if files},
        }
        with open(args.baseline, "w", encoding="utf8") as handle:
            json.dump(payload, handle, indent=2, sort_keys=True)
            handle.write("\n")
        print("wrote", args.baseline)

    if not args.quiet:
        print(f"fixtures: {total}   rejected: {len(rejected)}")
        print()
        print(f"{'marker':<24}{'in source':>10}{'lost':>7}{'allowed':>9}  status")
        print("-" * 66)
    regressions = []
    fixed = []
    for name, _ in MARKERS:
        if seen[name] == 0:
            continue
        losses = len(lost[name])
        budget = allowed.get(name, 0)
        if losses > budget:
            status = "REGRESSION"
            regressions.append((name, losses, budget, lost[name]))
        elif losses < budget:
            status = "improved"
            fixed.append(name)
        else:
            status = "ok"
        if not args.quiet:
            print(f"{name:<24}{seen[name]:>10}{losses:>7}{budget:>9}  {status}")

    if rejected and not args.quiet:
        print()
        for name, reason in rejected:
            print(f"  rejected {name}: {reason}")

    if regressions:
        print()
        for name, losses, budget, files in regressions:
            print(f"REGRESSION: {name} lost in {losses} fixture(s), baseline allows {budget}:")
            for fixture in files[:10]:
                print(f"    {fixture}")
        return 1

    if fixed and not args.quiet:
        print()
        print("Improved markers (lower the baseline):", ", ".join(fixed))
    return 0


if __name__ == "__main__":
    sys.exit(main())
