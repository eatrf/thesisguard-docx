"""Command-line interface for ThesisGuard-Docx."""

from __future__ import annotations

import argparse
from pathlib import Path

from thesisguard_core.auditor import audit_thesis_docx
from thesisguard_core.fixer import export_fixed_and_annotated_docx
from thesisguard_core.models import AuditConfig
from thesisguard_core.reporter import render_json_report, render_markdown_report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="thesisguard",
        description="Pure-local Word (.docx) thesis pre-flight auditor & safe three-line table fixer.",
    )
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_chk = sub.add_parser("check", help="Audit a Word .docx thesis file locally")
    p_chk.add_argument("docx", type=Path, help="Path to thesis .docx file")
    p_chk.add_argument("--min-dpi", type=int, default=300, help="Minimum print DPI threshold (default: 300)")
    p_chk.add_argument("--report", type=Path, default=None, help="Save Markdown (.md) or JSON (.json) report")
    p_chk.add_argument("--fix-out", type=Path, default=None, help="Export non-destructive annotated & fixed .docx")
    p_chk.add_argument("--no-autofix", action="store_true", help="Only add Word comments without autofixing tables/shading")

    args = parser.parse_args(argv)
    if args.cmd == "check":
        cfg = AuditConfig(min_dpi=args.min_dpi)
        report = audit_thesis_docx(args.docx, config=cfg)
        print(
            f"[ThesisGuard] Audited {args.docx.name}: "
            f"{report.image_count} images, {report.table_count} tables, "
            f"{report.error_count} errors, {report.warning_count} warnings "
            f"({report.fixable_count} auto-fixable)."
        )
        if args.report:
            if args.report.suffix.lower() == ".json":
                args.report.write_text(render_json_report(report), encoding="utf-8")
            else:
                args.report.write_text(render_markdown_report(report), encoding="utf-8")
            print(f"[ThesisGuard] Report saved to: {args.report}")
        if args.fix_out:
            summary = export_fixed_and_annotated_docx(
                args.docx,
                report,
                output_path=args.fix_out,
                apply_autofix=not args.no_autofix,
                add_comments=True,
            )
            print(
                f"[ThesisGuard] Exported {summary.output_path} "
                f"(comments={summary.comments_added}, tables_fixed={summary.tables_fixed}, "
                f"shadings={summary.shadings_cleared}, puncts={summary.puncts_fixed}, blanks={summary.blanks_removed})"
            )
        return 0
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
