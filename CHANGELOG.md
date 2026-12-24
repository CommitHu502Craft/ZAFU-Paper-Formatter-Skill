# Changelog

本项目遵循语义化版本（SemVer）。当前处于 0.x 阶段，接口与输出细节仍可能调整。

## Unreleased

- Added an optional ScanSci PDF integration guide for post-formatting bibliography, DOI, metadata, and authorized CNKI verification.
- The skill now asks whether to install the optional extension after the formatted thesis is delivered. Installation and full-text retrieval remain opt-in.

## [0.1.0] - 2026-11-01

面向浙江农林大学（ZAFU）本科毕业论文，提供 Word / LaTeX 双路径排版与渲染核对。

### 新增

- **Word 排版**：标题层级与编号、中西文字体字号、固定 20 磅行距、页边距与页眉页脚、图表题注、三线表、公式（LaTeX 转 OMML）和交叉引用域。
- **前置页组合**：按内容哈希校验模板，原样插入模板封面与诚信承诺书；不填写、不改写模板字段；manifest 记录模板来源与 SHA256。
- **目录与分页**：建立真实 TOC 域，标记为需更新并启用“打开时更新域”；章节标题另起一页；无编号“引言/前言/绪论”作为一级标题进入目录，正文页码从该页起算。
- **LaTeX 路线**：从 Markdown / TXT 生成独立 TeX 工程，支持双语摘要、图表、公式与 `.bib` 著者—年份引文；使用固定版本的 ZAFU 外部文档类。
- **渲染与检查**：生成 PDF、总览缩略图和重点页高清图，输出缺项清单与检查报告；支持语义覆盖纠错。
- **资产保护**：保留原稿图片、表格、公式与前置页；原稿不覆盖，结果独立目录存放。

### 修复

- 独立的 `Abstract` 标签行与下一段摘要合并，不再被误判为英文题目；`Key words` 在任意位置均可识别。
- 裸标签（“摘要”“Abstract”单独成行）在角色识别与 ThesisIR 中正确配对正文。
- 摘要/关键词标签在全局字体归一化后仍保持黑体加粗。
- 目录正文行距改为固定 20 磅，目录由两页压缩为一页。
- 外文参考文献默认使用 Times New Roman，图/表题注使用 9 pt。
- 编号审计跳过无编号标题，避免后续章节全部误报序号不匹配。
- 空段落统计忽略模板前置页，不再误报“空段过多”。
- CLI 资产摘要不再无条件声称“与源文档一致”。

### 测试

- 110 个单元测试通过；新增前置页、章节分页、编号审计和样式口径的回归用例。

### 已知限制

- 只缺封面或只缺诚信页时，尚无通用单页插入接口，需要定向 OOXML 合并。
- 缺前置页时必须显式使用 `--allow-structural-rebuild --mode conservative-repair`；默认命令只做规范化。
- LaTeX 学校适配为草稿级，不代表学校格式认证；不支持 DOCX → LaTeX 无损转换。
- 不自动生成英文题目、作者信息或封面内容。
- 复杂扫描件、文本框和旧式公式可能保留原样并提示人工核对。
