"""Pure-local OOXML pre-flight auditor for Chinese & English academic Word (.docx) theses."""

from __future__ import annotations

import io
import re
from collections import defaultdict
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree
from PIL import Image

from thesisguard_core.models import (
    AuditConfig,
    CheckIssue,
    ImageMetric,
    IssueCategory,
    Severity,
    TableMetric,
    ThesisAuditReport,
)

EMU_PER_INCH = 914_400.0
CM_PER_INCH = 2.54

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
}

# Caption patterns (at paragraph start)
FIG_CAPTION_RE = re.compile(
    r"^\s*(?:图|Fig\.?|Figure)\s*(\d+(?:[\.\-－–]\d+)*)\b",
    re.IGNORECASE,
)
TAB_CAPTION_RE = re.compile(
    r"^\s*(?:表|Tab\.?|Table)\s*(\d+(?:[\.\-－–]\d+)*)\b",
    re.IGNORECASE,
)
EQ_END_RE = re.compile(
    r"(?:^|\s|式|公式)[\(（]\s*(\d+(?:[\.\-－–]\d+)*)\s*[\)）]\s*$"
)

# In-text cross-reference patterns
FIG_REF_RE = re.compile(
    r"(?:如图|见图|图|Fig\.?|Figure)\s*(\d+(?:[\.\-－–]\d+)*)(?![\.\-－–\d])",
    re.IGNORECASE,
)
TAB_REF_RE = re.compile(
    r"(?:如表|见表|表|Tab\.?|Table)\s*(\d+(?:[\.\-－–]\d+)*)(?![\.\-－–\d])",
    re.IGNORECASE,
)

# Conservative Chinese-sentence half-width punctuation check
CJK_HALF_PUNCT_RE = re.compile(r"[\u4e00-\u9fff][,;:\(\)][\u4e00-\u9fff]")
HEADING_STYLE_RE = re.compile(r"^(?:Heading|标题)\s*([1-9])$", re.IGNORECASE)
VECTOR_EXTS = {".svg", ".emf", ".wmf", ".eps"}


def _norm_num(raw: str) -> str:
    return re.sub(r"[－–]", "-", raw).replace(".", "-")


def _split_num_key(norm: str) -> tuple[str, int] | None:
    parts = norm.split("-")
    try:
        nums = [int(p) for p in parts]
    except ValueError:
        return None
    if len(nums) == 1:
        return ("", nums[0])
    return ("-".join(str(x) for x in nums[:-1]), nums[-1])


def _get_heading_level(para) -> int | None:
    style_name = (para.style.name or "").strip() if para.style else ""
    m = HEADING_STYLE_RE.match(style_name)
    if m:
        return int(m.group(1))
    ppr = para._p.find(qn("w:pPr"))
    if ppr is not None:
        ol = ppr.find(qn("w:outlineLvl"))
        if ol is not None:
            val = ol.get(qn("w:val"))
            if val is not None and val.isdigit():
                lvl = int(val) + 1
                if 1 <= lvl <= 6:
                    return lvl
    return None


def _border_is_visible(el) -> bool:
    if el is None:
        return False
    val = (el.get(qn("w:val")) or "").lower()
    if val in ("", "none", "nil"):
        return False
    sz = el.get(qn("w:sz"))
    if sz is not None and sz.isdigit() and int(sz) == 0:
        return False
    return True


def _border_sz_eighths(el) -> int:
    if el is None or not _border_is_visible(el):
        return 0
    sz = el.get(qn("w:sz"))
    return int(sz) if (sz and sz.isdigit()) else 4


def _body_block_order(doc: Document) -> list[tuple[str, int]]:
    """Return ordered list of ('p', p_idx) and ('tbl', t_idx) in document body."""
    body = doc.element.body
    p_idx = 0
    t_idx = 0
    items: list[tuple[str, int]] = []
    for child in body:
        tag = etree.QName(child).localname
        if tag == "p":
            items.append(("p", p_idx))
            p_idx += 1
        elif tag == "tbl":
            items.append(("tbl", t_idx))
            t_idx += 1
    return items


def _inspect_images(
    doc: Document,
    config: AuditConfig,
    issues: list[CheckIssue],
) -> list[ImageMetric]:
    metrics: list[ImageMetric] = []
    img_counter = 0

    for p_idx, para in enumerate(doc.paragraphs):
        drawings = para._p.xpath(".//wp:inline | .//wp:anchor")
        for drawing in drawings:
            extents = drawing.xpath("./wp:extent")
            blips = drawing.xpath(".//a:blip")
            if not extents or not blips:
                continue
            cx = int(extents[0].get("cx") or 0)
            cy = int(extents[0].get("cy") or 0)
            r_id = blips[0].get(f"{{{NS['r']}}}embed")
            if not r_id or r_id not in doc.part.related_parts:
                continue
            if cx <= 0 or cy <= 0:
                continue

            part = doc.part.related_parts[r_id]
            partname = str(getattr(part, "partname", "image"))
            filename = Path(partname).name
            ext = Path(filename).suffix.lower()

            w_in = cx / EMU_PER_INCH
            h_in = cy / EMU_PER_INCH
            w_cm = w_in * CM_PER_INCH
            h_cm = h_in * CM_PER_INCH
            img_counter += 1

            if ext in VECTOR_EXTS:
                metrics.append(
                    ImageMetric(
                        index=img_counter,
                        paragraph_index=p_idx,
                        filename=filename,
                        pixel_width=0,
                        pixel_height=0,
                        print_width_cm=round(w_cm, 2),
                        print_height_cm=round(h_cm, 2),
                        dpi_x=999.0,
                        dpi_y=999.0,
                        effective_dpi=999.0,
                        aspect_distortion=0.0,
                        is_vector=True,
                    )
                )
                continue

            try:
                with Image.open(io.BytesIO(part.blob)) as im:
                    px_w, px_h = im.size
            except Exception:
                continue

            dpi_x = px_w / w_in
            dpi_y = px_h / h_in
            eff_dpi = min(dpi_x, dpi_y)
            nat_ratio = px_w / max(px_h, 1)
            disp_ratio = w_in / max(h_in, 1e-6)
            distortion = abs(nat_ratio - disp_ratio) / max(nat_ratio, 1e-6)

            metric = ImageMetric(
                index=img_counter,
                paragraph_index=p_idx,
                filename=filename,
                pixel_width=px_w,
                pixel_height=px_h,
                print_width_cm=round(w_cm, 2),
                print_height_cm=round(h_cm, 2),
                dpi_x=round(dpi_x, 1),
                dpi_y=round(dpi_y, 1),
                effective_dpi=round(eff_dpi, 1),
                aspect_distortion=round(distortion, 3),
            )
            metrics.append(metric)

            if eff_dpi < config.severe_dpi:
                issues.append(
                    CheckIssue(
                        issue_id=f"IMG-DPI-{img_counter}",
                        category=IssueCategory.IMAGE_DPI,
                        severity=Severity.ERROR,
                        rule_code="IMG_LOW_DPI_SEVERE",
                        title=f"第 {img_counter} 张插图严重模糊（仅 {eff_dpi:.0f} DPI）",
                        detail=(
                            f"文件 {filename} 原图分辨率 {px_w}×{px_h} px，Word 中排版尺寸 "
                            f"{w_cm:.2f}×{h_cm:.2f} cm，实际印刷 DPI 仅 {eff_dpi:.0f}（远低于 {config.min_dpi} DPI 盲审/印刷要求）。"
                        ),
                        suggestion="建议重新导出 300–600 DPI 高清 PNG 或矢量 SVG/PDF 插图并替换，避免纸质打印发虚。",
                        location=f"第 {p_idx + 1} 段 · 插图 #{img_counter}",
                        paragraph_index=p_idx,
                        snippet=filename,
                    )
                )
            elif eff_dpi < config.min_dpi:
                issues.append(
                    CheckIssue(
                        issue_id=f"IMG-DPI-{img_counter}",
                        category=IssueCategory.IMAGE_DPI,
                        severity=Severity.WARNING,
                        rule_code="IMG_LOW_DPI",
                        title=f"第 {img_counter} 张插图低于 {config.min_dpi} DPI 标准（{eff_dpi:.0f} DPI）",
                        detail=(
                            f"文件 {filename} 原图 {px_w}×{px_h} px，排版尺寸 {w_cm:.2f}×{h_cm:.2f} cm，"
                            f"等效印刷分辨率 {eff_dpi:.0f} DPI。"
                        ),
                        suggestion=f"若用于正式盲审打印或期刊投稿，建议提升至 ≥{config.min_dpi} DPI（或略缩小页面显示宽度）。",
                        location=f"第 {p_idx + 1} 段 · 插图 #{img_counter}",
                        paragraph_index=p_idx,
                        snippet=filename,
                    )
                )

            if distortion > config.max_aspect_distortion:
                issues.append(
                    CheckIssue(
                        issue_id=f"IMG-ASP-{img_counter}",
                        category=IssueCategory.IMAGE_DPI,
                        severity=Severity.WARNING,
                        rule_code="IMG_ASPECT_DISTORTION",
                        title=f"第 {img_counter} 张插图存在非等比拉伸变形（偏差 {distortion * 100:.1f}%）",
                        detail=(
                            f"原图宽高比 {nat_ratio:.2f}，Word 中实际显示宽高比 {disp_ratio:.2f}，"
                            "可能导致坐标轴字体或圆弧被压扁/拉长。"
                        ),
                        suggestion="在 Word 中右键图片 →「大小和位置」勾选「锁定纵横比」并点击「重置」。",
                        location=f"第 {p_idx + 1} 段 · 插图 #{img_counter}",
                        paragraph_index=p_idx,
                        snippet=filename,
                    )
                )

    return metrics


def _inspect_captions_and_refs(
    doc: Document,
    block_order: list[tuple[str, int]],
    issues: list[CheckIssue],
) -> dict[int, str]:
    """Audit figure/table/equation numbering, sequence gaps, broken cross-refs, and table caption placement."""
    fig_caps: list[tuple[str, str, int]] = []  # (norm, raw_text, p_idx)
    tab_caps: list[tuple[str, str, int]] = []
    eq_caps: list[tuple[str, str, int]] = []

    fig_refs: list[tuple[str, int]] = []
    tab_refs: list[tuple[str, int]] = []

    caption_p_indices: set[int] = set()

    for p_idx, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            continue

        m_fig = FIG_CAPTION_RE.match(text)
        m_tab = TAB_CAPTION_RE.match(text)
        if m_fig and len(text) <= 120:
            fig_caps.append((_norm_num(m_fig.group(1)), text, p_idx))
            caption_p_indices.add(p_idx)
            continue
        if m_tab and len(text) <= 120:
            tab_caps.append((_norm_num(m_tab.group(1)), text, p_idx))
            caption_p_indices.add(p_idx)
            continue

        has_omath = bool(para._p.xpath(".//*[local-name()='oMath' or local-name()='oMathPara']"))
        m_eq = EQ_END_RE.search(text)
        if m_eq and (has_omath or len(text) <= 80):
            eq_caps.append((_norm_num(m_eq.group(1)), text, p_idx))

    # Extract body cross-references (skip caption paragraphs and TOC/reference lines)
    for p_idx, para in enumerate(doc.paragraphs):
        if p_idx in caption_p_indices:
            continue
        text = para.text.strip()
        if not text or re.match(r"^\[\d+\]", text):
            continue
        for m in FIG_REF_RE.finditer(text):
            fig_refs.append((_norm_num(m.group(1)), p_idx))
        for m in TAB_REF_RE.finditer(text):
            tab_refs.append((_norm_num(m.group(1)), p_idx))

    def _check_sequence(kind_label: str, code_prefix: str, items: list[tuple[str, str, int]]) -> None:
        seen: dict[str, int] = {}
        by_group: dict[str, list[tuple[int, str, int]]] = defaultdict(list)

        for norm, txt, p_idx in items:
            if norm in seen:
                issues.append(
                    CheckIssue(
                        issue_id=f"{code_prefix}-DUP-{norm}-{p_idx}",
                        category=IssueCategory.CAPTION_REF,
                        severity=Severity.ERROR,
                        rule_code=f"{code_prefix}_DUPLICATE",
                        title=f"{kind_label}编号重复：{kind_label} {norm}",
                        detail=f"第 {seen[norm] + 1} 段与第 {p_idx + 1} 段均使用了相同编号「{kind_label} {norm}」。",
                        suggestion="检查是否手动复制了题注，请改用 Word 自动题注或重新顺延编号。",
                        location=f"第 {p_idx + 1} 段",
                        paragraph_index=p_idx,
                        snippet=txt[:70],
                    )
                )
            else:
                seen[norm] = p_idx

            key = _split_num_key(norm)
            if key is not None:
                by_group[key[0]].append((key[1], norm, p_idx))

        for grp, seq_list in by_group.items():
            prev = 0
            for seq_num, norm, p_idx in seq_list:
                if seq_num > prev + 1:
                    missing_range = (
                        f"{grp}-{prev + 1}" if grp else f"{prev + 1}"
                    )
                    issues.append(
                        CheckIssue(
                            issue_id=f"{code_prefix}-GAP-{norm}-{p_idx}",
                            category=IssueCategory.CAPTION_REF,
                            severity=Severity.ERROR,
                            rule_code=f"{code_prefix}_SEQUENCE_GAP",
                            title=f"{kind_label}编号跳号：缺少 {kind_label} {missing_range}（跳至 {norm}）",
                            detail=(
                                f"在「{kind_label} {norm}」之前缺少连续序号（预期紧接 {prev + 1}），"
                                "通常由删图/删表后未刷新题注编号引起。"
                            ),
                            suggestion="请补全缺失编号或在 Word 中全选按 F9 更新域代码。",
                            location=f"第 {p_idx + 1} 段",
                            paragraph_index=p_idx,
                            snippet=f"{kind_label} {norm}",
                        )
                    )
                elif seq_num < prev:
                    issues.append(
                        CheckIssue(
                            issue_id=f"{code_prefix}-ORD-{norm}-{p_idx}",
                            category=IssueCategory.CAPTION_REF,
                            severity=Severity.WARNING,
                            rule_code=f"{code_prefix}_OUT_OF_ORDER",
                            title=f"{kind_label}编号倒序：{kind_label} {norm}",
                            detail=f"该编号小于前一条同类编号（{prev}），顺序存在错乱。",
                            suggestion="调整题注顺序并刷新全篇编号。",
                            location=f"第 {p_idx + 1} 段",
                            paragraph_index=p_idx,
                            snippet=f"{kind_label} {norm}",
                        )
                    )
                prev = max(prev, seq_num)

    _check_sequence("图", "FIG", fig_caps)
    _check_sequence("表", "TAB", tab_caps)
    _check_sequence("公式", "EQ", eq_caps)

    fig_cap_set = {x[0] for x in fig_caps}
    tab_cap_set = {x[0] for x in tab_caps}
    fig_ref_set = {x[0] for x in fig_refs}
    tab_ref_set = {x[0] for x in tab_refs}

    # Broken cross-references (referenced in text, caption missing)
    reported_broken_fig: set[str] = set()
    for norm, p_idx in fig_refs:
        if fig_cap_set and norm not in fig_cap_set and norm not in reported_broken_fig:
            reported_broken_fig.add(norm)
            issues.append(
                CheckIssue(
                    issue_id=f"FIG-BROKEN-{norm}",
                    category=IssueCategory.CAPTION_REF,
                    severity=Severity.ERROR,
                    rule_code="FIG_BROKEN_REF",
                    title=f"正文引用了不存在的图：图 {norm}",
                    detail=f"第 {p_idx + 1} 段正文提及「图 {norm}」，但全文未找到对应的图题注。",
                    suggestion="核对图片编号是否修改后漏改正文引用，避免盲审被批“图文脱节”。",
                    location=f"第 {p_idx + 1} 段",
                    paragraph_index=p_idx,
                    snippet=doc.paragraphs[p_idx].text.strip()[:70],
                )
            )

    reported_broken_tab: set[str] = set()
    for norm, p_idx in tab_refs:
        if tab_cap_set and norm not in tab_cap_set and norm not in reported_broken_tab:
            reported_broken_tab.add(norm)
            issues.append(
                CheckIssue(
                    issue_id=f"TAB-BROKEN-{norm}",
                    category=IssueCategory.CAPTION_REF,
                    severity=Severity.ERROR,
                    rule_code="TAB_BROKEN_REF",
                    title=f"正文引用了不存在的表：表 {norm}",
                    detail=f"第 {p_idx + 1} 段正文提及「表 {norm}」，但全文未找到对应的表题注。",
                    suggestion="核对表号并同步更新正文中的“如表 X 所示”。",
                    location=f"第 {p_idx + 1} 段",
                    paragraph_index=p_idx,
                    snippet=doc.paragraphs[p_idx].text.strip()[:70],
                )
            )

    # Uncited figures / tables (caption exists, never mentioned in body)
    for norm, txt, p_idx in fig_caps:
        if fig_ref_set and norm not in fig_ref_set:
            issues.append(
                CheckIssue(
                    issue_id=f"FIG-UNCITED-{norm}",
                    category=IssueCategory.CAPTION_REF,
                    severity=Severity.WARNING,
                    rule_code="FIG_UNCITED",
                    title=f"图 {norm} 在正文中从未被引用提及",
                    detail=f"检测到题注「{txt[:50]}」，但正文未检索到「图 {norm}」的交叉引用。",
                    suggestion="学术写作规范要求“先文后图、有图必引”，请在对应段落补充“如图 X 所示”。",
                    location=f"第 {p_idx + 1} 段",
                    paragraph_index=p_idx,
                    snippet=txt[:70],
                )
            )

    for norm, txt, p_idx in tab_caps:
        if tab_ref_set and norm not in tab_ref_set:
            issues.append(
                CheckIssue(
                    issue_id=f"TAB-UNCITED-{norm}",
                    category=IssueCategory.CAPTION_REF,
                    severity=Severity.WARNING,
                    rule_code="TAB_UNCITED",
                    title=f"表 {norm} 在正文中从未被引用提及",
                    detail=f"检测到题注「{txt[:50]}」，但正文未检索到「表 {norm}」的交叉引用。",
                    suggestion="请在表格上方正文补充“如表 X 所示”。",
                    location=f"第 {p_idx + 1} 段",
                    paragraph_index=p_idx,
                    snippet=txt[:70],
                )
            )

    # Check table caption placement (table caption should sit ABOVE table, not below)
    table_captions_map: dict[int, str] = {}
    for pos, (btype, idx) in enumerate(block_order):
        if btype != "tbl":
            continue
        prev_cap = ""
        for back in range(pos - 1, max(-1, pos - 4), -1):
            bt, bi = block_order[back]
            if bt == "tbl":
                break
            t = doc.paragraphs[bi].text.strip()
            if not t:
                continue
            if TAB_CAPTION_RE.match(t):
                prev_cap = t
            break

        if prev_cap:
            table_captions_map[idx] = prev_cap
            continue

        for fwd in range(pos + 1, min(len(block_order), pos + 4)):
            bt, bi = block_order[fwd]
            if bt == "tbl":
                break
            t = doc.paragraphs[bi].text.strip()
            if not t:
                continue
            if TAB_CAPTION_RE.match(t):
                table_captions_map[idx] = t
                issues.append(
                    CheckIssue(
                        issue_id=f"TAB-CAP-BELOW-{idx}",
                        category=IssueCategory.CAPTION_REF,
                        severity=Severity.WARNING,
                        rule_code="TAB_CAPTION_BELOW",
                        title=f"第 {idx + 1} 个表格的题注误放在了表格下方",
                        detail=f"在表格下方检测到表题注「{t[:50]}」。国标及高校论文规范统一要求“图题在下、表题在上”。",
                        suggestion="请将该表题注剪切移动至表格正上方并居中对齐。",
                        location=f"第 {bi + 1} 段 · 表格 #{idx + 1}",
                        paragraph_index=bi,
                        table_index=idx,
                        snippet=t[:70],
                    )
                )
            break

    return table_captions_map


def _inspect_tables(
    doc: Document,
    block_order: list[tuple[str, int]],
    table_captions_map: dict[int, str],
    issues: list[CheckIssue],
) -> list[TableMetric]:
    metrics: list[TableMetric] = []

    # Map each table index to nearest preceding paragraph index for Word comment anchoring
    tbl_anchor_para: dict[int, int | None] = {}
    last_p: int | None = None
    for bt, idx in block_order:
        if bt == "p":
            if doc.paragraphs[idx].text.strip():
                last_p = idx
        elif bt == "tbl":
            tbl_anchor_para[idx] = last_p

    for t_idx, table in enumerate(doc.tables):
        n_rows = len(table.rows)
        n_cols = len(table.columns) if n_rows > 0 else 0
        if n_rows < 2 or n_cols < 2:
            continue

        tbl_pr = table._tbl.find(qn("w:tblPr"))
        tbl_borders = tbl_pr.find(qn("w:tblBorders")) if tbl_pr is not None else None
        tbl_style_el = tbl_pr.find(qn("w:tblStyle")) if tbl_pr is not None else None
        tbl_style_val = (tbl_style_el.get(qn("w:val")) or "") if tbl_style_el is not None else ""

        # Default Word "TableGrid" style has full vertical + horizontal gridlines unless overridden
        is_grid_style = "grid" in tbl_style_val.lower() or "网格" in tbl_style_val

        has_vert = False
        has_data_inner_h = False
        top_sz = 0
        bot_sz = 0

        if tbl_borders is not None:
            left_el = tbl_borders.find(qn("w:left"))
            right_el = tbl_borders.find(qn("w:right"))
            ins_v = tbl_borders.find(qn("w:insideV"))
            ins_h = tbl_borders.find(qn("w:insideH"))
            top_el = tbl_borders.find(qn("w:top"))
            bot_el = tbl_borders.find(qn("w:bottom"))

            has_vert = any(_border_is_visible(x) for x in (left_el, right_el, ins_v))
            has_data_inner_h = _border_is_visible(ins_h)
            top_sz = _border_sz_eighths(top_el)
            bot_sz = _border_sz_eighths(bot_el)
        elif is_grid_style:
            has_vert = True
            has_data_inner_h = True
            top_sz = 4
            bot_sz = 4

        # Inspect cell-level overrides for vertical borders & thick top/bottom
        cell_vert_found = False
        cell_top_sz = top_sz
        cell_bot_sz = bot_sz
        for r_i, row in enumerate(table.rows):
            for cell in row.cells:
                tc_pr = cell._tc.find(qn("w:tcPr"))
                tc_b = tc_pr.find(qn("w:tcBorders")) if tc_pr is not None else None
                if tc_b is None:
                    continue
                if _border_is_visible(tc_b.find(qn("w:left"))) or _border_is_visible(
                    tc_b.find(qn("w:right"))
                ):
                    cell_vert_found = True
                if r_i == 0:
                    cell_top_sz = max(cell_top_sz, _border_sz_eighths(tc_b.find(qn("w:top"))))
                if r_i == n_rows - 1:
                    cell_bot_sz = max(cell_bot_sz, _border_sz_eighths(tc_b.find(qn("w:bottom"))))

        has_vert = has_vert or cell_vert_found
        has_thick_tb = cell_top_sz >= 10 and cell_bot_sz >= 10  # >=1.25pt (standard is 1.5pt=12)

        # Check repeat header row on row 0
        tr0_pr = table.rows[0]._tr.find(qn("w:trPr"))
        has_repeat_hdr = tr0_pr is not None and tr0_pr.find(qn("w:tblHeader")) is not None

        compliant = (not has_vert) and (not has_data_inner_h) and has_thick_tb
        anchor_p = tbl_anchor_para.get(t_idx)
        cap = table_captions_map.get(t_idx, f"第 {t_idx + 1} 个表格（{n_rows}行×{n_cols}列）")

        metrics.append(
            TableMetric(
                table_index=t_idx,
                rows=n_rows,
                cols=n_cols,
                has_vertical_borders=has_vert,
                has_data_inner_h_borders=has_data_inner_h,
                has_thick_top_bottom=has_thick_tb,
                has_repeat_header=has_repeat_hdr,
                is_three_line_compliant=compliant,
                caption_text=cap,
                anchor_paragraph_index=anchor_p,
            )
        )

        if not compliant:
            reasons: list[str] = []
            if has_vert:
                reasons.append("包含多余竖线")
            if has_data_inner_h:
                reasons.append("数据行之间存在内部横线")
            if not has_thick_tb:
                reasons.append("顶线/底线未设为 1.5pt 粗线")
            issues.append(
                CheckIssue(
                    issue_id=f"TBL-3LINE-{t_idx}",
                    category=IssueCategory.THREE_LINE_TABLE,
                    severity=Severity.WARNING,
                    rule_code="TABLE_NOT_THREE_LINE",
                    title=f"表格 #{t_idx + 1} 不符合学术三线表规范（{'、'.join(reasons)}）",
                    detail=f"对象「{cap[:45]}」（{n_rows}行×{n_cols}列）：{'；'.join(reasons)}。",
                    suggestion="可勾选本项由 ThesisGuard 一键无损转换为标准学术三线表（顶底 1.5pt、栏目线 0.75pt、去竖线、保留单元格内容与公式）。",
                    location=f"表格 #{t_idx + 1}",
                    paragraph_index=anchor_p,
                    table_index=t_idx,
                    autofix_kind="three_line_table",
                    snippet=cap[:60],
                )
            )
        elif n_rows >= 5 and not has_repeat_hdr:
            issues.append(
                CheckIssue(
                    issue_id=f"TBL-HDR-{t_idx}",
                    category=IssueCategory.THREE_LINE_TABLE,
                    severity=Severity.INFO,
                    rule_code="TABLE_NO_REPEAT_HEADER",
                    title=f"长表格 #{t_idx + 1} 未设置「跨页重复标题行」",
                    detail=f"表格「{cap[:45]}」共 {n_rows} 行，若排版跨页，下一页顶部不会自动重复表头。",
                    suggestion="可勾选本项一键为首行开启 Word「在各页顶端以标题行形式重复出现」。",
                    location=f"表格 #{t_idx + 1}",
                    paragraph_index=anchor_p,
                    table_index=t_idx,
                    autofix_kind="three_line_table",
                    snippet=cap[:60],
                )
            )

    return metrics


def _inspect_headings(doc: Document, issues: list[CheckIssue]) -> None:
    prev_level = 0
    for p_idx, para in enumerate(doc.paragraphs):
        lvl = _get_heading_level(para)
        if lvl is None:
            continue
        txt = para.text.strip()
        if not txt:
            issues.append(
                CheckIssue(
                    issue_id=f"HDG-EMPTY-{p_idx}",
                    category=IssueCategory.HEADING,
                    severity=Severity.WARNING,
                    rule_code="HEADING_EMPTY",
                    title=f"第 {p_idx + 1} 段为空白「标题 {lvl}」段落",
                    detail="该段落没有任何文字却套用了标题样式，会导致自动目录出现莫名空白行或多余页码。",
                    suggestion="请将该空段落样式改回「正文」或直接删除。",
                    location=f"第 {p_idx + 1} 段",
                    paragraph_index=p_idx,
                    autofix_kind="collapse_blank",
                    snippet=f"(空白 Heading {lvl})",
                )
            )
            continue
        if prev_level > 0 and lvl > prev_level + 1:
            issues.append(
                CheckIssue(
                    issue_id=f"HDG-JUMP-{p_idx}",
                    category=IssueCategory.HEADING,
                    severity=Severity.ERROR,
                    rule_code="HEADING_LEVEL_JUMP",
                    title=f"标题层级跳级：从 {prev_level} 级直接跳至 {lvl} 级",
                    detail=f"标题「{txt[:45]}」使用了 {lvl} 级标题，跳过了 {prev_level + 1} 级，会导致目录树和编号错乱。",
                    suggestion=f"建议将本标题调整为 {prev_level + 1} 级，或在之前补齐父级标题。",
                    location=f"第 {p_idx + 1} 段",
                    paragraph_index=p_idx,
                    snippet=txt[:70],
                )
            )
        prev_level = lvl


def _inspect_typography(doc: Document, issues: list[CheckIssue]) -> None:
    blank_streak = 0
    for p_idx, para in enumerate(doc.paragraphs):
        txt = para.text
        stripped = txt.strip()

        has_drawing = bool(para._p.xpath(".//wp:inline | .//wp:anchor"))
        has_omath = bool(para._p.xpath(".//*[local-name()='oMath' or local-name()='oMathPara']"))
        if not stripped and not has_drawing and not has_omath:
            blank_streak += 1
            if blank_streak == 2:
                issues.append(
                    CheckIssue(
                        issue_id=f"TYPO-BLANK-{p_idx}",
                        category=IssueCategory.TYPOGRAPHY,
                        severity=Severity.INFO,
                        rule_code="CONSECUTIVE_BLANK_PARAS",
                        title=f"第 {p_idx}–{p_idx + 1} 段存在多余连续空行",
                        detail="使用多个回车强行撑开间距或换页，容易在更换电脑/打印机时引发整章窜页。",
                        suggestion="可勾选一键清理多余连续空行（建议用「分页符」或段落间距控制版面）。",
                        location=f"第 {p_idx + 1} 段",
                        paragraph_index=p_idx,
                        autofix_kind="collapse_blank",
                        snippet="(连续空行)",
                    )
                )
            continue
        blank_streak = 0

        # Detect leftover web/ChatGPT paste shading (<w:shd w:fill="..."> not auto/FFFFFF)
        shd_found = False
        for run in para.runs:
            rpr = run._r.find(qn("w:rPr"))
            if rpr is None:
                continue
            shd = rpr.find(qn("w:shd"))
            if shd is not None:
                fill = (shd.get(qn("w:fill")) or "").upper()
                if fill and fill not in ("AUTO", "FFFFFF", "NONE"):
                    shd_found = True
                    break
        if shd_found:
            issues.append(
                CheckIssue(
                    issue_id=f"TYPO-SHD-{p_idx}",
                    category=IssueCategory.TYPOGRAPHY,
                    severity=Severity.WARNING,
                    rule_code="WEB_PASTE_SHADING",
                    title=f"第 {p_idx + 1} 段检测到疑似网页/AI 复制残留灰色文字底纹",
                    detail=f"段落「{stripped[:45]}」包含非白色字符底纹填充（常见于直接从网页或大模型对话框粘贴未选“仅保留文本”）。",
                    suggestion="可勾选一键无损清除字符残留底纹，不改变正文排版与公式。",
                    location=f"第 {p_idx + 1} 段",
                    paragraph_index=p_idx,
                    autofix_kind="strip_shading",
                    snippet=stripped[:70],
                )
            )

        # Conservative CJK half-width punctuation check (skip references & URLs)
        if (
            not re.match(r"^\[\d+\]", stripped)
            and "http://" not in stripped
            and "https://" not in stripped
            and CJK_HALF_PUNCT_RE.search(stripped)
        ):
            m = CJK_HALF_PUNCT_RE.search(stripped)
            match_str = m.group(0) if m else ""
            issues.append(
                CheckIssue(
                    issue_id=f"TYPO-PUNCT-{p_idx}",
                    category=IssueCategory.TYPOGRAPHY,
                    severity=Severity.WARNING,
                    rule_code="CJK_HALFWIDTH_PUNCT",
                    title=f"第 {p_idx + 1} 段中文正文混用了英文半角标点（如「{match_str}」）",
                    detail=f"中文语境中夹杂英文半角逗号/分号/括号（示例片段：{match_str}），盲审排版审查极易挑刺。",
                    suggestion="可勾选一键替换为规范中文全角标点（自动跳过英文词句、数字与公式）。",
                    location=f"第 {p_idx + 1} 段",
                    paragraph_index=p_idx,
                    autofix_kind="cjk_punct",
                    snippet=stripped[:70],
                )
            )


def audit_thesis_docx(docx_path: str | Path, config: AuditConfig | None = None) -> ThesisAuditReport:
    """Run a complete pure-local pre-flight audit on a Word (.docx) thesis."""
    cfg = config or AuditConfig()
    path = Path(docx_path)
    doc = Document(str(path))
    block_order = _body_block_order(doc)
    issues: list[CheckIssue] = []

    images = _inspect_images(doc, cfg, issues) if cfg.check_images else []
    table_caps = _inspect_captions_and_refs(doc, block_order, issues) if cfg.check_captions else {}
    tables = _inspect_tables(doc, block_order, table_caps, issues) if cfg.check_tables else []
    if cfg.check_headings:
        _inspect_headings(doc, issues)
    if cfg.check_typography:
        _inspect_typography(doc, issues)

    return ThesisAuditReport(
        source_path=str(path),
        paragraph_count=len(doc.paragraphs),
        table_count=len(doc.tables),
        image_count=len(images),
        images=images,
        tables=tables,
        issues=issues,
    )
