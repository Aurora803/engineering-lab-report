# Changelog

## Claude Code 适配 — 2026-11-25

基于 2.0.1 内容，只做平台适配，未改动任何验收判断：

- `SKILL.md` 元数据改用 Claude Code 口径，description 增加中文触发词，并新增 Environment 一节说明依赖与缺失时的处理。
- `render-word.ps1` 修复 PowerShell 5.1 无法解析的哈希字面量 `if` 表达式；缺少 Poppler 时自动改用 PyMuPDF 栅格化（新增 `scripts/pdf_to_png.py`），控制台统一 UTF-8 输出。
- `smoke_test.py` 在没有 `pwsh` 时回退到 `powershell.exe`，按 UTF-8/GBK 解码子进程错误输出，并给 Word 渲染加 600 秒超时，避免导出不返回时无限挂起。
- 没有 Word 接收据时，`review.py` 允许用绑定了 DOCX 与输入哈希的 `manual.word_layout` 人工记录判定该项（复核人 + 逐页核对结果）；缺省仍为 `MANUAL_REQUIRED`。有收据时行为不变。
- `README.md` 安装、调用和依赖说明改为 Claude Code 口径，补上 matplotlib 与 PyMuPDF 的说明。
- `agents/openai.yaml` 保留，Claude Code 忽略，Codex 仍可用。

## 2.0.1 — 2026-11-25

- Make short report requests follow the full delivery workflow. Preserve the actual review output and relate implementation to observed evidence in the report.
- Require source-located course requirements and matching report passages on new reports. Flag changes in template sections and numbering for separate review. Existing local revision scope remains supported.

## 2.0.0 — 2026-11-24

- Added a delivery gate with DOCX structure, numeric citation, evidence, template provenance, edit scope, Word pagination and manual review checks.
- Bound review attestations to the DOCX and acceptance/evidence inputs. Bound Word receipts to the checks specification, final DOCX, PDF and page images. Record a failed Word page cap in the receipt.
- Unified numeric citation rendering, including table and figure captions. Detect unresolved internal relationship targets and flag ambiguous attached numeric markers for review.
- Protect declared course templates, scoped edits and existing output files. Preserve the numeric citation override for individual courses.
- Added regression coverage for stale evidence, blank review records, Word pagination, template inheritance and source-to-report consistency.
- Use UTF-8 for Python subprocesses in the regression suite, including when running from an extracted Windows path containing Chinese characters.

V2 manual attestations require both `reviewed_sha256` and `reviewed_inputs_sha256`. Reopen and recheck reports before binding a previous review to the new inputs.
