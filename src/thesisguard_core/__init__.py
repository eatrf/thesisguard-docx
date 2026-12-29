"""ThesisGuard-Docx: Pure-local Word (.docx) thesis pre-flight auditor & safe fixer."""

from thesisguard_core.auditor import audit_thesis_docx
from thesisguard_core.fixer import (
    FixExportSummary,
    convert_table_to_three_line,
    export_fixed_and_annotated_docx,
)
from thesisguard_core.models import (
    CATEGORY_LABELS_ZH,
    AuditConfig,
    CheckIssue,
    ImageMetric,
    IssueCategory,
    Severity,
    TableMetric,
    ThesisAuditReport,
)
from thesisguard_core.reporter import render_json_report, render_markdown_report

__all__ = [
    "AuditConfig",
    "CATEGORY_LABELS_ZH",
    "CheckIssue",
    "FixExportSummary",
    "ImageMetric",
    "IssueCategory",
    "Severity",
    "TableMetric",
    "ThesisAuditReport",
    "audit_thesis_docx",
    "convert_table_to_three_line",
    "export_fixed_and_annotated_docx",
    "render_json_report",
    "render_markdown_report",
]
