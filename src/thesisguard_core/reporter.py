"""Markdown and JSON report generators for ThesisGuard pre-flight audits."""

from __future__ import annotations

import json
from dataclasses import asdict

from thesisguard_core.models import CATEGORY_LABELS_ZH, Severity, ThesisAuditReport


def render_markdown_report(report: ThesisAuditReport) -> str:
    lines: list[str] = [
        "# ThesisGuard 毕业论文交稿前本地体检报告",
        "",
        f"- **源文件**：`{report.source_path}`",
        f"- **文档规模**：{report.paragraph_count} 段 · {report.image_count} 张插图 · {report.table_count} 个表格",
        f"- **体检汇总**：严重错误 **{report.error_count}** 项 · 警告 **{report.warning_count}** 项 · 支持一键修复 **{report.fixable_count}** 项",
        "",
    ]

    if report.images:
        lines.extend(
            [
                "## 一、全文插图印刷分辨率明细",
                "",
                "| 编号 | 位置 | 像素尺寸 | 排版尺寸 (cm) | 等效 DPI | 比例偏差 | 状态 |",
                "|---:|---|---|---|---:|---:|---|",
            ]
        )
        for im in report.images:
            if im.is_vector:
                lines.append(
                    f"| #{im.index} | 第 {im.paragraph_index + 1} 段 | 矢量图 | {im.print_width_cm}×{im.print_height_cm} | 无损 | 0% | 通过 |"
                )
            else:
                st = "通过" if im.effective_dpi >= 300 else ("模糊警告" if im.effective_dpi >= 200 else "严重模糊")
                lines.append(
                    f"| #{im.index} | 第 {im.paragraph_index + 1} 段 | {im.pixel_width}×{im.pixel_height} | "
                    f"{im.print_width_cm}×{im.print_height_cm} | {im.effective_dpi:.0f} | {im.aspect_distortion * 100:.1f}% | {st} |"
                )
        lines.append("")

    if not report.issues:
        lines.append("## 体检结果：未发现格式或规范问题，文档状态良好。")
        return "\n".join(lines)

    lines.extend(["## 二、问题清单与修改建议", ""])
    sev_tag = {Severity.ERROR: "严重", Severity.WARNING: "警告", Severity.INFO: "提示"}
    for idx, it in enumerate(report.issues, start=1):
        cat = CATEGORY_LABELS_ZH.get(it.category, it.category.value)
        fix_flag = "（支持一键自动修复）" if it.autofix_kind else ""
        lines.extend(
            [
                f"### {idx}. [{sev_tag[it.severity]}] {it.title}{fix_flag}",
                f"- **分类 / 位置**：{cat} · {it.location}",
                f"- **详情**：{it.detail}",
                f"- **建议**：{it.suggestion}",
                "",
            ]
        )
    return "\n".join(lines)


def render_json_report(report: ThesisAuditReport) -> str:
    payload = asdict(report)
    return json.dumps(payload, ensure_ascii=False, indent=2)
