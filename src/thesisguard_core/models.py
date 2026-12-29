"""Core data models for ThesisGuard Word (.docx) thesis pre-flight auditing."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum


class Severity(str, Enum):
    ERROR = "error"
    WARNING = "warning"
    INFO = "info"


class IssueCategory(str, Enum):
    IMAGE_DPI = "image_dpi"
    CAPTION_REF = "caption_ref"
    THREE_LINE_TABLE = "three_line_table"
    HEADING = "heading"
    TYPOGRAPHY = "typography"


CATEGORY_LABELS_ZH: dict[IssueCategory, str] = {
    IssueCategory.IMAGE_DPI: "图片分辨率与比例",
    IssueCategory.CAPTION_REF: "图表公式编号与引用",
    IssueCategory.THREE_LINE_TABLE: "学术三线表规范",
    IssueCategory.HEADING: "标题层级与目录",
    IssueCategory.TYPOGRAPHY: "标点底纹与排版细节",
}


@dataclass(frozen=True)
class AuditConfig:
    min_dpi: int = 300
    severe_dpi: int = 200
    max_aspect_distortion: float = 0.06
    check_images: bool = True
    check_captions: bool = True
    check_tables: bool = True
    check_headings: bool = True
    check_typography: bool = True


@dataclass
class ImageMetric:
    index: int
    paragraph_index: int
    filename: str
    pixel_width: int
    pixel_height: int
    print_width_cm: float
    print_height_cm: float
    dpi_x: float
    dpi_y: float
    effective_dpi: float
    aspect_distortion: float
    is_vector: bool = False


@dataclass
class TableMetric:
    table_index: int
    rows: int
    cols: int
    has_vertical_borders: bool
    has_data_inner_h_borders: bool
    has_thick_top_bottom: bool
    has_repeat_header: bool
    is_three_line_compliant: bool
    caption_text: str = ""
    anchor_paragraph_index: int | None = None


@dataclass
class CheckIssue:
    issue_id: str
    category: IssueCategory
    severity: Severity
    rule_code: str
    title: str
    detail: str
    suggestion: str
    location: str
    paragraph_index: int | None = None
    table_index: int | None = None
    autofix_kind: str | None = None  # "three_line_table" | "strip_shading" | "collapse_blank" | "cjk_punct"
    snippet: str = ""


@dataclass
class ThesisAuditReport:
    source_path: str
    paragraph_count: int
    table_count: int
    image_count: int
    images: list[ImageMetric] = field(default_factory=list)
    tables: list[TableMetric] = field(default_factory=list)
    issues: list[CheckIssue] = field(default_factory=list)

    @property
    def error_count(self) -> int:
        return sum(1 for x in self.issues if x.severity == Severity.ERROR)

    @property
    def warning_count(self) -> int:
        return sum(1 for x in self.issues if x.severity == Severity.WARNING)

    @property
    def fixable_count(self) -> int:
        return sum(1 for x in self.issues if x.autofix_kind is not None)
