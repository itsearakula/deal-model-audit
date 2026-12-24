"""Command-line interface: deal-model-audit model.xlsx"""
from __future__ import annotations

import argparse
import os
import sys

from . import __version__
from .audit import audit
from .checks import CHECK_INFO
from .findings import SEVERITIES, SEVERITY_RANK
from .report import to_html, to_json, to_markdown, to_terminal


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="deal-model-audit",
        description="Audit an Excel deal/financial model for hardcoded cells, broken formulas, "
        "inconsistent rows, circular references and balance sheets that don't balance.",
    )
    p.add_argument("workbook", nargs="?", help="path to an .xlsx/.xlsm file")
    p.add_argument("-f", "--format", default="md,html",
                   help="comma-separated report formats to write: md, html, json (default: md,html)")
    p.add_argument("-o", "--out", default=None,
                   help="output directory for reports (default: <workbook>-audit next to the file)")
    p.add_argument("--no-files", action="store_true", help="print findings only, write no report files")
    p.add_argument("--json", action="store_true", help="print JSON to stdout instead of the text summary")
    p.add_argument("--min-severity", choices=SEVERITIES, default="info",
                   help="only report findings at this severity or worse (default: info)")
    p.add_argument("--disable", default="", help="comma-separated check names to skip")
    p.add_argument("--fail-on", choices=SEVERITIES, default=None,
                   help="exit with code 1 if any finding is at this severity or worse (for CI)")
    p.add_argument("--no-color", action="store_true", help="disable coloured terminal output")
    p.add_argument("--list-checks", action="store_true", help="list checks and exit")
    p.add_argument("--version", action="version", version=f"deal-model-audit {__version__}")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if args.list_checks:
        for k, v in CHECK_INFO.items():
            print(f"{k:30} {v}")
        return 0
    if not args.workbook:
        build_parser().print_help()
        return 2
    if not os.path.isfile(args.workbook):
        print(f"error: file not found: {args.workbook}", file=sys.stderr)
        return 2
    disable = {d.strip() for d in args.disable.split(",") if d.strip()}
    unknown = disable - set(CHECK_INFO)
    if unknown:
        print(f"error: unknown check(s): {', '.join(sorted(unknown))}", file=sys.stderr)
        return 2
    try:
        result = audit(args.workbook, disable)
    except Exception as exc:  # bad zip, xls, etc.
        print(f"error: could not read {args.workbook}: {exc}", file=sys.stderr)
        return 2

    limit = SEVERITY_RANK[args.min_severity]
    result.findings = [f for f in result.findings if SEVERITY_RANK[f.severity] <= limit]

    if args.json:
        print(to_json(result), end="")
    else:
        color = not args.no_color and sys.stdout.isatty() and not os.environ.get("NO_COLOR")
        if os.environ.get("FORCE_COLOR"):
            color = not args.no_color
        print(to_terminal(result, color))

    if not args.no_files:
        out = args.out or os.path.splitext(args.workbook)[0] + "-audit"
        os.makedirs(out, exist_ok=True)
        stem = os.path.splitext(os.path.basename(args.workbook))[0]
        writers = {"md": (to_markdown, ".md"), "markdown": (to_markdown, ".md"),
                   "html": (to_html, ".html"), "json": (to_json, ".json")}
        written = []
        for fmt in [x.strip().lower() for x in args.format.split(",") if x.strip()]:
            if fmt not in writers:
                print(f"error: unknown format: {fmt}", file=sys.stderr)
                return 2
            fn, ext = writers[fmt]
            path = os.path.join(out, f"{stem}-audit{ext}")
            with open(path, "w", encoding="utf-8") as fh:
                fh.write(fn(result))
            written.append(path)
        if not args.json and written:
            print("Reports: " + ", ".join(written))

    if args.fail_on:
        worst = SEVERITY_RANK[args.fail_on]
        if any(SEVERITY_RANK[f.severity] <= worst for f in result.findings):
            return 1
    return 0


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
