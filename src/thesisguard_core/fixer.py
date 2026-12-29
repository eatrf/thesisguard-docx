"""Non-destructive Word (.docx) safe autofixer and native comment annotator.

Always saves to a new file (never overwrites original), uses python-docx 1.2+ native
`doc.add_comment()` for guaranteed Microsoft Word XML validity, and strictly preserves
all OMML/MathType formulas, images, headers, footers, and section breaks.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from thesisguard_core.models import CheckIssue, ThesisAuditReport

HALF_TO_FULL = {
    ",": "，",
    ";": "；",
    ":": "：",
    "(": "（",
    ")": "）",
}
CJK_PUNCT_SUB_RE = re.compile(r"([\u4e00-\u9fff])([,;:\(\)])([\u4e00-\u9fff])")


@dataclass
class FixExportSummary:
    output_path: str
    comments_added: int
    tables_fixed: int
    shadings_cleared: int
    puncts_fixed: int
    blanks_removed: int
    trial_limited: bool


def _set_border(parent, side: str, val: str, sz: int = 0, color: str = "000000") -> None:
    el = parent.find(qn(f"w:{side}"))
    if el is None:
        el = OxmlElement(f"w:{side}")
        parent.append(el)
    el.set(qn("w:val"), val)
    if val in ("none", "nil"):
        for attr in ("w:sz", "w:space", "w:color"):
            if qn(attr) in el.attrib:
                del el.attrib[qn(attr)]
    else:
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)


def convert_table_to_three_line(table) -> None:
    """Convert a Word table in-place to standard academic three-line style (1.5pt top/bottom, 0.75pt header)."""
    if len(table.rows) == 0:
        return

    tbl_pr = table._tbl.find(qn("w:tblPr"))
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        table._tbl.insert(0, tbl_pr)

    # Clear table-level borders (remove gridlines & verticals; set 1.5pt top/bottom)
    tbl_borders = tbl_pr.find(qn("w:tblBorders"))
    if tbl_borders is None:
        tbl_borders = OxmlElement("w:tblBorders")
        tbl_pr.append(tbl_borders)

    _set_border(tbl_borders, "top", "single", sz=12, color="000000")       # 1.5 pt
    _set_border(tbl_borders, "bottom", "single", sz=12, color="000000")    # 1.5 pt
    _set_border(tbl_borders, "left", "none")
    _set_border(tbl_borders, "right", "none")
    _set_border(tbl_borders, "insideV", "none")
    _set_border(tbl_borders, "insideH", "none")

    n_rows = len(table.rows)
    for r_i, row in enumerate(table.rows):
        if r_i == 0:
            tr_pr = row._tr.find(qn("w:trPr"))
            if tr_pr is None:
                tr_pr = OxmlElement("w:trPr")
                row._tr.insert(0, tr_pr)
            if tr_pr.find(qn("w:tblHeader")) is None:
                tr_pr.append(OxmlElement("w:tblHeader"))

        for cell in row.cells:
            tc_pr = cell._tc.find(qn("w:tcPr"))
            if tc_pr is None:
                tc_pr = OxmlElement("w:tcPr")
                cell._tc.insert(0, tc_pr)
            tc_b = tc_pr.find(qn("w:tcBorders"))
            if tc_b is None:
                tc_b = OxmlElement("w:tcBorders")
                tc_pr.append(tc_b)
            _set_border(tc_b, "left", "none")
            _set_border(tc_b, "right", "none")
            if r_i == 0:
                _set_border(tc_b, "top", "single", sz=12, color="000000")
                _set_border(tc_b, "bottom", "single", sz=6, color="000000")  # 0.75 pt header rule
            elif r_i == n_rows - 1:
                _set_border(tc_b, "top", "none")
                _set_border(tc_b, "bottom", "single", sz=12, color="000000")
            else:
                _set_border(tc_b, "top", "none")
                _set_border(tc_b, "bottom", "none")


def _strip_run_shading(para) -> bool:
    changed = False
    for run in para.runs:
        rpr = run._r.find(qn("w:rPr"))
        if rpr is None:
            continue
        shd = rpr.find(qn("w:shd"))
        if shd is not None:
            fill = (shd.get(qn("w:fill")) or "").upper()
            if fill and fill not in ("AUTO", "FFFFFF", "NONE"):
                rpr.remove(shd)
                changed = True
    return changed


def _fix_cjk_punct_in_para(para) -> bool:
    """Safely replace CJK-flanked half-width punctuation run-by-run without destroying formulas/formatting."""
    changed = False
    for run in para.runs:
        if not run.text or "http://" in run.text or "https://" in run.text:
            continue
        new_txt = CJK_PUNCT_SUB_RE.sub(
            lambda m: f"{m.group(1)}{HALF_TO_FULL[m.group(2)]}{m.group(3)}",
            run.text,
        )
        if new_txt != run.text:
            run.text = new_txt
            changed = True
    return changed


def export_fixed_and_annotated_docx(
    source_path: str | Path,
    report: ThesisAuditReport,
    output_path: str | Path | None = None,
    selected_issue_ids: set[str] | None = None,
    apply_autofix: bool = True,
    add_comments: bool = True,
    max_comments: int | None = None,
    max_table_fixes: int | None = None,
) -> FixExportSummary:
    """Apply selected safe autofixes and native Word comments to a fresh copy of the thesis."""
    src = Path(source_path)
    out = Path(output_path) if output_path else src.with_name(f"{src.stem}_已体检批注.docx")
    doc = Document(str(src))

    issues_to_process: list[CheckIssue] = [
        it
        for it in report.issues
        if (selected_issue_ids is None or it.issue_id in selected_issue_ids)
    ]

    tables_fixed = 0
    shadings_cleared = 0
    puncts_fixed = 0
    blanks_to_delete: list[int] = []
    comments_added = 0
    trial_limited = False

    fixed_table_indices: set[int] = set()
    commented_keys: set[tuple[int, str]] = set()

    # Phase 1: Apply safe in-place fixes (except paragraph deletions, deferred to end so indices stay stable)
    if apply_autofix:
        for it in issues_to_process:
            if it.autofix_kind == "three_line_table" and it.table_index is not None:
                if it.table_index in fixed_table_indices:
                    continue
                if max_table_fixes is not None and tables_fixed >= max_table_fixes:
                    trial_limited = True
                    continue
                if 0 <= it.table_index < len(doc.tables):
                    convert_table_to_three_line(doc.tables[it.table_index])
                    fixed_table_indices.add(it.table_index)
                    tables_fixed += 1
            elif it.autofix_kind == "strip_shading" and it.paragraph_index is not None:
                if 0 <= it.paragraph_index < len(doc.paragraphs):
                    if _strip_run_shading(doc.paragraphs[it.paragraph_index]):
                        shadings_cleared += 1
            elif it.autofix_kind == "cjk_punct" and it.paragraph_index is not None:
                if 0 <= it.paragraph_index < len(doc.paragraphs):
                    if _fix_cjk_punct_in_para(doc.paragraphs[it.paragraph_index]):
                        puncts_fixed += 1
            elif it.autofix_kind == "collapse_blank" and it.paragraph_index is not None:
                blanks_to_delete.append(it.paragraph_index)

    # Phase 2: Add native Word comments on unfixed issues (or informational confirmations)
    if add_comments:
        for it in issues_to_process:
            if it.autofix_kind == "collapse_blank" and apply_autofix:
                continue
            if it.autofix_kind == "three_line_table" and it.table_index in fixed_table_indices:
                continue
            if it.paragraph_index is None or not (0 <= it.paragraph_index < len(doc.paragraphs)):
                continue
            if max_comments is not None and comments_added >= max_comments:
                trial_limited = True
                continue
            key = (it.paragraph_index, it.issue_id)
            if key in commented_keys:
                continue

            para = doc.paragraphs[it.paragraph_index]
            runs = [r for r in para.runs if r.text]
            if not runs:
                runs = list(para.runs)
            if not runs:
                continue

            comment_body = f"【ThesisGuard 体检】{it.title}\n说明：{it.detail}\n建议：{it.suggestion}"
            try:
                doc.add_comment(runs=runs, text=comment_body, author="ThesisGuard", initials="TG")
                commented_keys.add(key)
                comments_added += 1
            except Exception:
                continue

    # Phase 3: Remove flagged consecutive blank / empty heading paragraphs safely (reverse order)
    blanks_removed = 0
    if apply_autofix and blanks_to_delete:
        for p_idx in sorted(set(blanks_to_delete), reverse=True):
            if 0 <= p_idx < len(doc.paragraphs):
                p = doc.paragraphs[p_idx]
                if not p.text.strip():
                    p._element.getparent().remove(p._element)
                    blanks_removed += 1

    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    return FixExportSummary(
        output_path=str(out),
        comments_added=comments_added,
        tables_fixed=tables_fixed,
        shadings_cleared=shadings_cleared,
        puncts_fixed=puncts_fixed,
        blanks_removed=blanks_removed,
        trial_limited=trial_limited,
    )
