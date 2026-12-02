# Engineering Lab Report

当前版本 2.0.1。参见 [CHANGELOG](CHANGELOG.md)。

面向 DSP、嵌入式、电路、自动控制、PLC、传感器、机器人及机电等课程实验。根据实际要求编写、修订或审查报告，也可以独立生成需用的工程图和数据图。

## 安装与调用

克隆完整技能目录。以下命令安装到个人技能目录，选用你使用的工具对应的一行。

~~~powershell
# Codex
git clone https://github.com/Aurora803/engineering-lab-report.git "$env:USERPROFILE/.agents/skills/engineering-lab-report"

# Claude Code
git clone https://github.com/Aurora803/engineering-lab-report.git "$env:USERPROFILE/.claude/skills/engineering-lab-report"
~~~

也可以下载仓库 ZIP，将解压后的目录重命名为 `engineering-lab-report`，再放进对应的个人技能目录。安装后打开新会话，在 Codex 中用 `$engineering-lab-report`，在 Claude Code 中用 `/engineering-lab-report`。也可以直接描述任务，让工具匹配技能。参见 [Codex 技能安装文档](https://developers.openai.com/api/reference/cli) 和 [Claude Code 技能文档](https://code.claude.com/docs/en/skills)。

> 使用实验报告技能。按附件中的《一阶系统阶跃响应实验指导书》和评分表写实验报告。以模板 DOCX 为版式依据，用我提供的控制程序和采样 CSV 绘制流程图和响应曲线。请区分理论、仿真和测量，刷新目录并检查最终页面。

## 目录

- [SKILL.md](SKILL.md) 端到端流程和真实性规则
- [制作与审核规范](references/production.md) 绘图、计算、文献、版式及页面审核
- [已有 Word 的局部修订](references/word-revisions.md) 三线表、跨片段引用、分页、封面及修改前后对比
- [DSP 项目复盘](references/dsp-case.md) 真实制作过程、证据边界和回归案例
- [证据台账](templates/evidence-log.md) 目标、事实、来源和验收对应表
- [报告清单示例](templates/report.json) 可调整的 DOCX 起稿清单
- [脚本](scripts/) 绘图、报告生成、结构检查、Word 渲染和自检；`pdf_to_png.py` 是缺 Poppler 时的 PDF 栅格化后备

## 脚本环境

建议 Python 3.10+。依赖 `python-docx`、`Pillow>=10.1` 和 `lxml`；需要画 CSV 数据图时再装 `matplotlib`。画中文图时指定支持中文的字体文件 `--font`，脚本也会尝试本机常见中文字体。Windows 渲染脚本另需已安装的 Microsoft Word，以及 Poppler `pdftoppm` 或 PyMuPDF 之一（缺 Poppler 时脚本自动改用 `scripts/pdf_to_png.py` 走 PyMuPDF 栅格化），PowerShell 5.1 与 7 均可。其他平台可使用可用的 DOCX renderer，导出 PDF 后逐页查看。

安装基础依赖后可按工作需要安装绘图或 PDF 栅格化依赖。

~~~powershell
python -m pip install python-docx "Pillow>=10.1" lxml
python -m pip install matplotlib  # CSV 绘图及完整脚本自检
python -m pip install PyMuPDF     # Word 渲染缺少 Poppler 时使用
~~~

以下命令从 Skill 目录运行。将 `python` 替换为所在环境的解释器路径。

~~~powershell
python scripts/draw.py diagram reviewed-flow.json output/flow
python scripts/draw.py plot data.csv output/step --x time_s --y voltage_v --xlabel "t (s)" --ylabel "U (V)" --evidence measured --source "Bench run 2, channel CH1, raw data.csv"
python scripts/report.py build templates/report.json output/report.docx
python scripts/report.py audit output/report.docx
powershell -NoProfile -File scripts/render-word.ps1 -Docx output/report.docx -OutputDir output/word -MaxPages 10
python scripts/smoke_test.py output/self-test
~~~

`-MaxPages` 仅在课程有明确限制时传入。渲染目录须没有该文档的上次渲染输出。脚本更新副本、导出 PDF 和每页 PNG，并报告渲染页数。确认内容和页面后，可用副本作为最终文件。

只改封面等局部格式时，对修改前和修改后分别使用 `render-word.ps1 -PreserveFields`，以同一设置渲染到两个目录，再比对未涉及的页面。此模式只读打开副本，跳过目录和其他字段刷新。录像转录的 CSV 如需保留遮挡造成的缺测，可用 `draw.py plot ... --allow-missing-y`。纵值空白会在折线留出断点或从散点图省略，横坐标仍必须有效。

### DOCX 清单

表格可选 `rule_widths_pt`，按外侧横线、表头线的顺序指定磅值，默认 `[1.5, 0.75]`。

- 复制 `templates/report.json` 修改内容。可选 `template` 路径指向含单独一段 `{{REPORT_BODY}}` 的模板工作副本。已有复杂报告直接基于文档修改，避免以清单重建封面和章节。
- `layout` 支持 `toc`、`page_numbers`、`superscript_citations`，空白文档另外支持 `body_pt`、`latin`、`east_asia`；`labels` 定义目录、图、表和文献标题。模板已有目录或页码时保留原字段，避免重复添加。
- `blocks` 支持 `heading`（`text` 与可选 `level`）、`text`（可选 `keep_with_next`）、`figure`（`id`、`path`、`caption` 及可选 `width_mm`、`alt`）、`table`（`id`、`caption`、`header`、`rows`）、`equation`（`text` 或 `fraction: ["分子", "分母"]` 及可选 `prefix`）和 `page_break`。图片、模板路径相对清单文件；也支持绝对路径。
- `references` 为按编号排序的可追溯完整文献条目。在段落或单元格用 `{{cite:1}}`、`{{cite:1,2}}`、`{{fig:flow}}` 和 `{{tbl:settings}}` 引用。Word 刷新后 TOC、题注和交叉引用可随内容更新。若修改顺序，刷新后复核显示编号和跳转。
- `audit` 可直接审查现有 DOCX 的字段、公式、书签目标和关系，不写入文件。结构检查与渲染结果需要配合使用。

## 交付验收

1. 在原课程模板的工作副本中布置一个独立的 `{{REPORT_BODY}}` 段落。构建时使用 `--course-template 原模板.docx` 或清单内的 `course_template`，以及指向实际工作副本的 `template`。保留构建输出的 `sources` 路径与哈希。使用新输出名。`cover_fields` 可列出 `{"placeholder":"{{STUDENT}}","value":"学生姓名","center":true}`。占位符必须独占一个普通文本片段。单字段独占段落才支持自动居中。跨片段、带制表位和复杂封面按局部修订流程处理。模板缺少内置题注样式时，使用模板的正文样式生成居中题注，并在验收时核对课程样式要求。
2. 默认把数字引用生成成 Word 字符级上标。表格和图题的 `caption` 可用 `{{cite:1}}`。课程要求基线时显式设置 `layout.superscript_citations: false`，验证时使用 `--baseline-citations`。用 `report.py audit 待查.docx --bibliography-heading 参考文献` 核查普通编号标记和参考文献。已有 Word 中依靠样式继承、自动列表或专用域显示的引用，需要核对实际字符格式和映射。
3. 使用 `render-word.ps1 -Docx 草稿.docx -OutputDir 验收目录 -Checks word-checks.json`。生成结果中的 `UpdatedDocx` 是完成字段更新的文件。保留 `.word-checks.json`、PDF、逐页 PNG 和验收预期。检查页脚真实显示及每页版式。审查已经定版的文件或故意保留旧目录的测试时，使用 `-PreserveFields`。

~~~json
{
  "toc": true,
  "cover": {"page": 1, "contains": ["封面标题", "已填写的项目名称"], "date": "2026 年 11 月 24 日"},
  "body": {"heading": "实验目的", "physical": 3, "displayed": 1}
}
~~~

封面确实没有日期时提供 `cover.date_not_applicable` 原因。定位文字应匹配 Word 中的可见文本并在目录外唯一。目录使用 Word 的书签目标和目标段落的分节页码。脚本直接比较能解析为阿拉伯数字的目录页码和 Word 保存的条目。罗马数字、复杂编号或无法可靠匹配的标题会交由人工核对。可见页脚和页面版式始终需要逐页检查。

Word 的 COM 导出不可用时（例如 `ExportAsFixedFormat` 未返回），不要伪造收据：在 Word 里手工导出 PDF 并逐页核对，然后在交付 JSON 的 `manual.word_layout` 写入 `{"status": "PASS", "reviewer": "复核人", "detail": "逐页核对结果"}`。`review.py` 用这条人工记录判定 `word_layout`，仍然绑定 `reviewed_sha256` 和 `reviewed_inputs_sha256`；DOCX 或验收输入一变就必须重新核对。提供了 `word_checks` 和 `word_receipt` 时以收据为准，不看这条。

4. 建立交付 JSON。路径相对该 JSON 文件。用 `python scripts/review.py acceptance.json --fingerprints` 获取 DOCX 和验收输入哈希。在完成实际复核后填入 `reviewed_sha256`、`reviewed_inputs_sha256` 和人工记录，再运行 `python scripts/review.py acceptance.json`。修改验收规则、受检资料或收据后重新复核。用 `evidence_files` 明确列出参与判断的本地文件，包括未嵌入 DOCX 的原始证据和复核参考。网络资料须保存本地证据或记录可复核的版本与位置。

~~~json
{
  "mode": "new",
  "requirements": [
    {"requirement": "说明主要控制过程和运行结果", "sources": [
      {"file": "指导书.docx", "locator": "项目要求第2项"},
      {"file": "实验记录.csv", "locator": "第4至12行"}],
     "report_quote": "替换为正文中解释这一过程或说明实测局限的原句"}
  ],
  "docx": "验收目录/草稿.updated.docx",
  "citations": {"headings": ["参考文献"], "superscript": true},
  "word_checks": "word-checks.json",
  "word_receipt": "验收目录/草稿.word-checks.json",
  "reviewed_sha256": "实际交付文件的 SHA-256",
  "reviewed_inputs_sha256": "当前验收配置和证据的输入 SHA-256",
  "manual": {
    "visual": {"status": "PASS", "reviewer": "实际复核人", "detail": "页图定位和检查结果"},
    "evidence": {"status": "PASS", "reviewer": "实际复核人", "detail": "源码、原始数据、公式及图文对照记录"},
    "template": {"status": "PASS", "reviewer": "实际复核人", "detail": "覆盖的封面、原样式和分节检查"}
  }
}
~~~

- 每项课程目标填写一行。脚本核对资料哈希和原句存在性。复核人逐项对照指导书，核实覆盖是否完整、报告是否解释了实现和观测之间的关系。仅修改已有报告的局部格式时，沿用范围检查。
- 脚本比较原课程模板和交付件的分节数量、分节方式、页码格式与起始值、标准目录域的大纲级别范围。发现差异须恢复或在 `manual.layout_change` 具体记录允许变动的依据、各节变化和 Word 页面的核对结果。章节起页、目录层级和实际显示页码仍须对照模板与渲染结果。
- 有模板时将构建输出的 `sources` 放入 `template_sources`。手工排版也按相同结构记录 `course_template`、`template` 各自的 `path` 和 `sha256`。确实没有模板时，将 `manual.template.status` 设为 `NOT_APPLICABLE` 并填写原因。
- `facts` 每项包含 `claim`、`category`、`source`、`version`、`source_location`、`value`、`unit`、`count_basis`、`occurrences`。理论项还需 `formula`。类别为 `theory`、`simulation`、`implementation`、`measurement`、`proposal`、`user_observation` 或 `specification`。每个出现位置写明 `role`、`location`、`value`、`unit`。可用 `required_roles` 指定必须核对的位置，默认含 `body`。可用 `source_quote` 核实源码原句，用出现位置的 `quote` 核实 DOCX 文字或 `artifact` 指定的文本文件。图片内容及所选引文的含义由复核人判断。确实没有技术断言时，提供 `no_facts` 原因。
- `conflicts` 每项记录 `sources`（两项以上，各有 `source`、`version`、`locator`）、`basis`、`report_location`，及采用的 `adopted` 值。未采用时记录 `unresolved` 和 `material`，缺省按实质问题处理。Word 项目不适用时，在 `word_not_applicable` 按 `cover`、`body` 或 `toc` 写明原因。数字文献格式确实不适用时用 `citations.not_applicable` 说明。
- 局部修订使用 `mode: "revision"`。自动范围检查用 `scope.baseline` 和 `scope.fields`，其中每项写 `paragraph`（主正文 XML 中含表格段落的序号，从 1 起）、`before`、`after`、可选 `alignment`。提供同设置的 `scope.baseline_word_receipt` 和 `scope.allowed_pages` 比较其余页面。复杂 Word 操作用 `scope.method: "manual"`、`baseline`、`baseline_sha256`、`authorization`，在 `manual.scope` 给出实际差异与逐页比较结果。
- `findings` 记录尚未解决的问题，每项含 `severity` 和 `detail`。Word 提示 `MANUAL_REQUIRED` 时，可用对应的 `manual.word_toc`、`manual.word_cover` 或 `manual.word_body` 写入已完成的人工验收。自动检查的失败要修复并重跑。退出码 0 表示门禁通过，2 表示失败或仍待验收。
- 紧贴英文或标识符、又缺少明确样式的单个数字标记可能是引用或下标。核对实际段落后将结果写到 `manual.citation_context`。多级自动编号和专用文献域仍按课程要求核对。

## 自检与回归

~~~powershell
python scripts/smoke_test.py output/new-test-directory --word
~~~

Windows 的 `--word` 需 PowerShell（5.1 或 7，缺 `pwsh` 时回退 `powershell.exe`）、Word，以及 Poppler `pdftoppm` 或 PyMuPDF 之一。测试故意注入过期目录、分节编号错误和日期溢页，直接执行 Word 分页核对。不带该开关只执行结构、生成和技术记录测试。每次选一个新的输出目录。

`smoke_test.py` 生成一个明确标注为仿真的通用控制实验样例，运行中文流程图、系统框图、接线图、Matplotlib 曲线和 Word 生成、审查。它还试验缺分支和缺针脚输入。需要核对该 DSP 源码时，另加 `--dsp-project <工程路径>`，随后检查产出的 `dsp-key-scan.svg` 或 PNG。对输出的 Word 运行渲染脚本并检查各页，样例中的自动结构断言不会代替页面检查。

## 许可证

本仓库采用 [MIT 许可证](LICENSE)。
