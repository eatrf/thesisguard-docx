"""Comprehensive unit & integration tests for ThesisGuard-Docx."""

from __future__ import annotations

import io
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm
from PIL import Image

from thesisguard_core.auditor import audit_thesis_docx
from thesisguard_core.fixer import export_fixed_and_annotated_docx
from thesisguard_core.models import AuditConfig
from thesisguard_core.reporter import render_json_report, render_markdown_report


def _make_png_bytes(width: int, height: int) -> io.BytesIO:
    buf = io.BytesIO()
    im = Image.new("RGB", (width, height), color=(45, 90, 140))
    im.save(buf, format="PNG")
    buf.seek(0)
    return buf


def _build_dirty_thesis(path: Path) -> Path:
    doc = Document()
    doc.add_heading("第一章 绪论", level=1)
    # Level jump: Heading 1 -> Heading 3
    doc.add_heading("1.1.1 直接跳三级标题", level=3)
    # Empty heading
    doc.add_heading("", level=2)

    # Body paragraph referencing existing Fig 1-1, broken Fig 1-9, and half-width CJK punct
    p1 = doc.add_paragraph("本章实验结果如图 1-1 所示,同时对比了图 1-9 与表 1-1 的趋势。")
    # Add leftover web shading to a run
    r_shd = p1.add_run("这段文字带有网页粘贴底纹。")
    rpr = r_shd._r.get_or_add_rPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), "F3F4F6")
    rpr.append(shd)

    # Consecutive blank paragraphs
    doc.add_paragraph("")
    doc.add_paragraph("")

    # Low-DPI blurry image (200x100 px displayed at 10cm x 5cm => ~50.8 DPI)
    p_img1 = doc.add_paragraph()
    p_img1.add_run().add_picture(_make_png_bytes(200, 100), width=Cm(10), height=Cm(5))
    doc.add_paragraph("图 1-1 低分辨率模糊曲线图")

    # High-DPI distorted image (1200x600 px natural 2:1, displayed at 10cm x 8cm => 1.25:1)
    p_img2 = doc.add_paragraph()
    p_img2.add_run().add_picture(_make_png_bytes(1200, 600), width=Cm(10), height=Cm(8))
    # Sequence gap: jumps from 图 1-1 to 图 1-3 (missing 1-2) + uncited
    doc.add_paragraph("图 1-3 跳号且正文未引用的高清但被拉扁的图")

    # Duplicate caption
    doc.add_paragraph("图 1-1 重复使用的图题注")

    # OMML equation inside paragraph with equation numbering
    p_eq = doc.add_paragraph()
    omath = parse_xml(
        '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        '<m:r><m:t>E=mc^2</m:t></m:r></m:oMath>'
    )
    p_eq._p.append(omath)
    p_eq.add_run("  (1-1)")

    # Grid table (not three-line) with caption mistakenly placed BELOW
    tbl = doc.add_table(rows=5, cols=3)
    tbl.style = "Table Grid"
    headers = ["模型", "准确率(%)", "耗时(ms)"]
    for c_i, h in enumerate(headers):
        tbl.cell(0, c_i).text = h
    for r_i in range(1, 5):
        tbl.cell(r_i, 0).text = f"方法 {r_i}"
        tbl.cell(r_i, 1).text = f"{90 + r_i}.5"
        tbl.cell(r_i, 2).text = f"{12 * r_i}"
    doc.add_paragraph("表 1-1 题注错放在表格下方的实验结果对比")

    doc.save(str(path))
    return path


def test_audit_detects_all_blind_review_defects(tmp_path: Path) -> None:
    src = _build_dirty_thesis(tmp_path / "dirty_thesis.docx")
    report = audit_thesis_docx(src, config=AuditConfig(min_dpi=300))

    codes = {it.rule_code for it in report.issues}
    assert "IMG_LOW_DPI_SEVERE" in codes
    assert "IMG_ASPECT_DISTORTION" in codes
    assert "FIG_SEQUENCE_GAP" in codes
    assert "FIG_DUPLICATE" in codes
    assert "FIG_BROKEN_REF" in codes
    assert "FIG_UNCITED" in codes
    assert "TAB_CAPTION_BELOW" in codes
    assert "TABLE_NOT_THREE_LINE" in codes
    assert "HEADING_LEVEL_JUMP" in codes
    assert "HEADING_EMPTY" in codes
    assert "WEB_PASTE_SHADING" in codes
    assert "CONSECUTIVE_BLANK_PARAS" in codes
    assert "CJK_HALFWIDTH_PUNCT" in codes

    md = render_markdown_report(report)
    assert "ThesisGuard" in md
    assert "DPI" in md
    js = render_json_report(report)
    assert "IMG_LOW_DPI_SEVERE" in js


def test_safe_fixer_preserves_omml_and_fixes_three_line_table(tmp_path: Path) -> None:
    src = _build_dirty_thesis(tmp_path / "dirty_thesis.docx")
    report = audit_thesis_docx(src)

    out = tmp_path / "fixed_thesis.docx"
    summary = export_fixed_and_annotated_docx(src, report, output_path=out, apply_autofix=True, add_comments=True)

    assert out.exists()
    assert summary.tables_fixed == 1
    assert summary.shadings_cleared == 1
    assert summary.puncts_fixed == 1
    assert summary.blanks_removed >= 1
    assert summary.comments_added >= 5
    assert not summary.trial_limited

    # Re-audit fixed output: three-line table, shading, and CJK punct errors must be gone!
    post = audit_thesis_docx(out)
    post_codes = {it.rule_code for it in post.issues}
    assert "TABLE_NOT_THREE_LINE" not in post_codes
    assert "TABLE_NO_REPEAT_HEADER" not in post_codes
    assert "WEB_PASTE_SHADING" not in post_codes
    assert "CJK_HALFWIDTH_PUNCT" not in post_codes

    # Verify OMML equation survived completely intact
    fixed_doc = Document(str(out))
    omaths = fixed_doc.element.body.xpath(".//*[local-name()='oMath']")
    assert len(omaths) == 1
    assert len(fixed_doc.comments) == summary.comments_added


def test_trial_limits_cap_comments_and_table_fixes(tmp_path: Path) -> None:
    src = _build_dirty_thesis(tmp_path / "dirty_trial.docx")
    report = audit_thesis_docx(src)
    out = tmp_path / "trial_out.docx"
    summary = export_fixed_and_annotated_docx(
        src,
        report,
        output_path=out,
        max_comments=3,
        max_table_fixes=1,
    )
    assert summary.comments_added <= 3
    assert summary.trial_limited is True


def test_clean_document_passes_with_zero_issues(tmp_path: Path) -> None:
    doc = Document()
    doc.add_heading("第一章 引言", level=1)
    doc.add_heading("1.1 研究背景", level=2)
    doc.add_paragraph("本节实验装置如图 1-1 所示，性能汇总如表 1-1 所示。")
    p_img = doc.add_paragraph()
    # 1200x600 px at 10cm x 5cm => 304.8 DPI, exact 2:1 aspect ratio
    p_img.add_run().add_picture(_make_png_bytes(1200, 600), width=Cm(10), height=Cm(5))
    doc.add_paragraph("图 1-1 高清规范实验装置图")
    doc.add_paragraph("表 1-1 规范三线表")
    tbl = doc.add_table(rows=3, cols=2)
    tbl.cell(0, 0).text = "指标"
    tbl.cell(0, 1).text = "数值"
    from thesisguard_core.fixer import convert_table_to_three_line

    convert_table_to_three_line(tbl)
    clean_path = tmp_path / "clean.docx"
    doc.save(str(clean_path))

    report = audit_thesis_docx(clean_path)
    assert len(report.issues) == 0
    assert report.image_count == 1
    assert report.images[0].effective_dpi >= 300
