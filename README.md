# ThesisGuard-Docx

**Pure-local Word (`.docx`) thesis pre-flight auditor: 300 DPI print resolution check, figure/table/equation cross-reference verification, lossless academic three-line table converter, and native Word comments.**

**纯本地运行的硕博/本科毕业论文 Word 交稿前防雷全检引擎（论文原文零上传、绝不破坏原稿与公式）。**

---

## 为什么做这个工具？

毕业交稿与盲审前，市面上常见的“一键自动排版”插件往往存在三大痛点：粗糙 VBA 宏一键把公式和目录改崩、要求将未发表论文上传到陌生云端、或者在导出时弹窗收取高额按篇解锁费。

**ThesisGuard** 采用克制的 **“纯本地零上传 + 非破坏性另存 + Word 原生批注定位 + 仅对高确定项无损修复”** 设计，专门核查肉眼最容易漏掉的 5 类盲审硬伤：

1. **插图 300 DPI 真实印刷分辨率 & 比例变形体检**：直接解析 `.docx` 内嵌图片原始像素与 Word `<wp:extent>` 实际打印厘米尺寸，精准揪出 `<300 DPI` 模糊图与非等比拉伸变形图。
2. **图 / 表 / 公式编号与正文交叉引用核验**：检测编号重复、跳号（如「图 2-1」直接跳到「图 2-3」）、正文引用不存在的图表、文中有图表但正文从未提及，以及表题注误放在表格下方。
3. **学术三线表规范检测 + 一键无损转换**：精准识别含多余竖线/数据行横线/未设顶底 1.5pt 粗线/跨页长表未设「重复标题行」的表格，支持勾选一键转换为标准学术三线表（完整保留单元格文本与公式）。
4. **标题层级跳级与目录隐患体检**：揪出 Heading 1 直接跳 Heading 3 与空白标题段落。
5. **网页/AI 粘贴残留底纹、连续空行与中英文标点混用清理**：精准识别并无损清除直接粘贴网页/对话留下的灰色字符底纹（`<w:shd>`）与中文正文混用的半角逗号/括号。

## 快速上手（开源 CLI）

```bash
pip install -e ".[dev]"

# 1. 本地全检并导出 Markdown 报告
thesisguard check thesis.docx --min-dpi 300 --report audit_report.md

# 2. 一键生成带 Word 原生批注与无损三线表修复的新文件（原稿绝不改动）
thesisguard check thesis.docx --fix-out thesis_已体检批注.docx

# 3. 运行自动化测试
pytest -v
```

## 开源 CLI 版 vs 桌面图形版（ThesisGuard-Studio）

| 功能特性 | `thesisguard-docx`（MIT 开源 CLI） | `ThesisGuard-Studio`（免配置 Windows 桌面版） |
|---|---|---|
| 300 DPI 插图分辨率 & 比例变形检测 | 支持 | 支持（可视化插图明细与一键筛选） |
| 图/表/公式编号顺序与正文交叉引用核验 | 支持 | 支持 |
| 学术三线表体检 + 一键无损修复 | 支持 | 支持（逐条勾选修复，绝不改动原稿） |
| 免配 Python 环境拖拽即用 GUI | 需自配环境 | **支持（绿色免安装，纯本地零上传）** |

> **获取免配置 Windows 桌面版 / 支持作者开发**：爱发电创作者主页（猪肉脯） [https://ifdian.net/a/eatrf](https://ifdian.net/a/eatrf)
>
> 同系列配套工具：[RefCheck-GB7714](https://github.com/eatrf/refcheck-gb7714)（GB/T 7714-2025/2015 参考文献与 AI 幻觉引文核验）

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。
