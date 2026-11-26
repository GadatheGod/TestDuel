"""Compare two JUnit XML reports or two Excel XLSX workbooks."""
import argparse
from collections import Counter
from dataclasses import dataclass
import math
from pathlib import Path
import sys
import xml.etree.ElementTree as ET


@dataclass(frozen=True)
class TestResult:
    status: str
    seconds: float | None


def local_name(tag):
    return tag.rsplit("}", 1)[-1]


def read_report(path):
    root = ET.parse(path).getroot()
    if local_name(root.tag) not in {"testsuites", "testsuite"}:
        raise ValueError(f"{path}: expected a JUnit testsuite or testsuites root")

    results = {}

    def visit(suite, parents=()):
        for element in suite:
            tag = local_name(element.tag)
            if tag == "testsuite":
                visit(element, (*parents, element.get("name", "")))
            elif tag == "testcase":
                name = element.get("name")
                if not name:
                    raise ValueError(f"{path}: testcase is missing its name")
                classname = element.get("classname") or " / ".join(filter(None, parents))
                key = (classname, name)
                if key in results:
                    raise ValueError(f"{path}: duplicate testcase {display(key)!r}")
                children = {local_name(child.tag) for child in element}
                status = next(
                    (state for state in ("error", "failure", "skipped") if state in children),
                    "passed",
                )
                seconds = float(element.get("time")) if "time" in element.attrib else None
                if seconds is not None and (not math.isfinite(seconds) or seconds < 0):
                    raise ValueError(f"{path}: invalid duration for {display(key)!r}")
                results[key] = TestResult(status, seconds)

    visit(root, (root.get("name", ""),) if local_name(root.tag) == "testsuite" else ())
    return results


def display(key):
    return "::".join(filter(None, key))


def compare(before, after, minimum, ratio):
    failures = {"failure", "error"}
    for key in sorted(before.keys() | after.keys()):
        old, new = before.get(key), after.get(key)
        if old is None:
            yield "ADDED", key, new.status
        elif new is None:
            yield "REMOVED", key, old.status
        elif old.status != new.status:
            label = "CHANGED"
            if new.status in failures and old.status not in failures:
                label = "BROKE"
            elif old.status in failures and new.status == "passed":
                label = "FIXED"
            yield label, key, f"{old.status} -> {new.status}"
        elif old.status == "passed" and old.seconds is not None and new.seconds is not None:
            increase = new.seconds - old.seconds
            if increase > 0 and increase >= minimum and new.seconds >= old.seconds * ratio:
                yield "SLOWER", key, f"{old.seconds:.3f}s -> {new.seconds:.3f}s (+{increase:.3f}s)"


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before", help="baseline XML report or XLSX workbook")
    parser.add_argument("after", help="current XML report or XLSX workbook")
    parser.add_argument("--min-increase", type=float, metavar="SECONDS", help="JUnit minimum slowdown (default: 0.1)")
    parser.add_argument("--ratio", type=float, metavar="MULTIPLIER", help="JUnit slowdown ratio (default: 1.5)")
    parser.add_argument("--fail-on-regression", action="store_true",
                        help="JUnit only: exit 1 for new failures or errors, including in added tests")
    args = parser.parse_args(argv)
    before_xlsx, after_xlsx = (Path(path).suffix.lower() == ".xlsx"
                               for path in (args.before, args.after))
    if before_xlsx or after_xlsx:
        if not (before_xlsx and after_xlsx):
            parser.error("XLSX comparison requires two .xlsx files")
        if args.min_increase is not None or args.ratio is not None or args.fail_on_regression:
            parser.error("JUnit options cannot be used with XLSX workbooks")
        from workbook_diff import compare_workbooks

        try:
            return compare_workbooks(args.before, args.after)
        except (OSError, ValueError) as error:
            print(f"testduel: {error}", file=sys.stderr)
            return 2

    args.min_increase = 0.1 if args.min_increase is None else args.min_increase
    args.ratio = 1.5 if args.ratio is None else args.ratio
    if not math.isfinite(args.min_increase) or args.min_increase < 0:
        parser.error("--min-increase must be finite and at least 0")
    if not math.isfinite(args.ratio) or args.ratio < 1:
        parser.error("--ratio must be finite and at least 1")
    try:
        before, after = read_report(args.before), read_report(args.after)
    except (OSError, ET.ParseError, ValueError) as error:
        print(f"testduel: {error}", file=sys.stderr)
        return 2

    counts = Counter()
    regression = False
    for label, key, detail in compare(before, after, args.min_increase, args.ratio):
        counts[label] += 1
        regression |= label == "BROKE" or (label == "ADDED" and detail in {"error", "failure"})
        print(f"{label:7}  {display(key)}  ({detail})")
    summary = ", ".join(f"{count} {label.lower()}" for label, count in sorted(counts.items()))
    print(f"{len(before)} -> {len(after)} tests | {summary or 'no changes'}")
    return int(args.fail_on_regression and regression)


if __name__ == "__main__":
    raise SystemExit(main())
