from __future__ import annotations

import argparse
import json
from pathlib import Path

from .core import audit_workbook, render_markdown


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Audit an .xlsx workbook and write a handoff report.")
    parser.add_argument("workbook", type=Path, help="Path to an .xlsx workbook")
    parser.add_argument("--markdown", type=Path, help="Write Markdown report to this path")
    parser.add_argument("--json", type=Path, help="Write JSON evidence to this path")
    args = parser.parse_args(argv)

    audit = audit_workbook(args.workbook)

    if args.json:
        args.json.parent.mkdir(parents=True, exist_ok=True)
        args.json.write_text(json.dumps(audit, indent=2), encoding="utf-8")

    markdown = render_markdown(audit)
    if args.markdown:
        args.markdown.parent.mkdir(parents=True, exist_ok=True)
        args.markdown.write_text(markdown, encoding="utf-8")
    else:
        print(markdown)

    return 0
