# SUBMISSION — 学术 PPT 生成与编辑（ppt-6ad93034）

本提交包是 `editable-evidence-slides` Skill：从科研材料生成原生可编辑的学术演示稿，并支持带守卫的局部修改与可回退的多轮迭代。全部文件为 UTF-8 文本，不含二进制成品，不含凭证。

---

## 1. 好任务：它解决什么真实问题

组会、开题、中期、答辩、项目评审都要把论文变成演示稿。这件事真正的难点不在「生成页面」，而在三处反复出事的地方：

- **证据链断裂**：页面上的数字、图注、比较条件与原文对不上，或者把栅格图里读不出的数值「估」出来。
- **局部修改破坏全局**：改一页的措辞，顺手带坏了母版、其他页或图表数据；改完说不清改了哪几处。
- **导出崩版**：文本框里塞整段、标题压正文、图片被拉伸、页脚被覆盖，屏幕上看着还行，导成 PDF 才发现。

这三个问题都不是「文笔」问题，而是**流程缺少约束**的问题。这个 Skill 值得做的理由，就是把这三点变成可执行、可复核的约束，而不是写成一句「请注意不要出错」。

## 2. 好作品：怎么用、输入什么、输出什么

### 流水线

```
slides.py inspect  模板.pptx  template.json     # 先看清母版、布局、占位符、既有对象
slides.py build    plan.json  deck.pptx --template 模板.pptx
deckcheck.py       deck.pptx  输出目录 [--require-page-numbers]   # 读真 PPTX 的结构自检
slides.py render   deck.pptx  preview/          # 真实 PDF + 逐页 PNG
slides.py revise   起始.pptx  edits.json  新版本.pptx   # 局部修改，强制另存
check_result.py    case.json  result.json       # 校验结果是否守住原始契约
```

### 输入

一个 UTF-8 的 `plan.json`。每页至少要有 `title`，可选 `role`、`body`、`notes`、`seconds`、`evidence`（原文定位）、`layout_index`，以及一个 `visual`（`image`/`table`/`bar`/`line`，可带 `caption` 与英寸制 `box`）。顶级可选 `required_slides`、`page_numbers`（3 页以上默认开）、`audience`、`duration_seconds`、`evidence_map`、`qa`。完整字段表、编辑字段表与 `result.json` 校验规则见 `README.md`。

修改用 `edits.json`：`{page, type, ...}` 数组，支持 `replace_text`（跨 rich-text run 保留未涉及格式）、`table_cell`、`notes`、`chart_data`（要求精确 before 快照）、`add_table`、`add_bar`。

### 输出

原生 `.pptx`（图表、表格、图片都是真实 PPTX 对象，可在 PowerPoint 里继续编辑）、真实渲染的 PDF 与逐页 PNG、`build/revise` 的 `.report.json`（含 plan/模板/起始稿/成果的 SHA-256、每页最终视觉盒、是否画了页码、逐条改动 evidence 与 warnings）、`deck-audit.json` 结构审计（含主题字体/配色、显式字体、页码计数），以及用 `check_result.py` 校验过的 `result.json`。

### 关键方法

- **页账本先行**：动手排版前先写「目标页 → 主张 → 原文图/表/章节 → 精确数值与单位 → 视觉形式 → 讲稿 → 计划改动」。一页一个可辩护的主张，把版面让给决定性证据。
- **栅格图不许取数**：只有图片没有数值表时，引用图片并说明「轴向数值不可读」，绝不反推数字。缺证据与阴性结果要分开表述。
- **守卫式编辑**：选择器必须在单段内唯一命中，图表改动必须与起始稿快照逐字段一致，否则拒绝执行且不落盘半成品；修改强制写入新文件，起始稿保留即天然回退路径。
- **版式守卫在生成时就生效**：标题与正文按占位符实际可用宽高逐磅求最大可容纳字号（模板继承的字号放不下时才下调，并记入 `warnings`）；视觉元素落位前与所有有内容的形状做碰撞测试，重叠则平移到最近的空白位并记录移动前后坐标，无处可放则拒绝落盘；表格行高按内容预计算，避免 PowerPoint 事后撑高导致底边裁剪；布局多出来的空占位符会被清理。
- **版式规则落到细节**：模板布局只有 `SLIDE_NUMBER` 槽而 `add_slide` 不克隆它，`build` 就补一个右下角 10 pt 右对齐页码（封面不编，已有则不重复），并设为可关的 `page_numbers`；审计记录主题 major/minor 字体、配色方案、显式字体名与页码覆盖页数。
- **错误信息可操作**：`build` 先用 `validate_plan` 逐项校验（缺 `title`、未知 visual 类型、`series` 与 `categories` 长度不符、`box` 非四元组、`required_slides` 不符），失败报成 `slide 4: unknown visual type 'pie'; allowed: image, table, bar, line` 或 `slide 5 ("…"): image not found: … (resolved relative to …); fix "path" or add the file`；`revise` 报成 `edit chart_data on page 4 failed: …`；任何失败都不落盘。
- **结构自检读真文件**：不只信预览图，直接读 PPTX 报告形状越界、文本所需高度超出盒高、两个可见形状互相遮挡、字号下限、图片拉伸、表格行高不足、空占位符、标题槽缺失与页码覆盖；`--require-page-numbers` 可把缺页码升级为硬性缺陷。生成与审计共用同一套文本度量，audit 通过意味着渲染后应当仍在盒内。

### 适用边界

负责**学术页面生成、内容编辑、图表插入、演示稿迭代**。不做论文精读或综述、不做可视化算法本身、不做学术文字润色、不做 PPT 软件开发。不支持需要重排版式的图形绘制或组合对象改形——这类改动应用原生编辑器完成。

## 3. 好效果：目前的证据，以及没有的证据

**已做（真实执行，可复跑）**

- 五个入口 `inspect / build / revise / render / deckcheck` 在 Windows + Python 3.13 + python-pptx 1.0.2 上全部实跑通过。
- 从一份 6 页计划建出原生可编辑稿，渲染为 6 页 PDF + 6 张 PNG，PDF 页数与幻灯片数一致校验生效。
- 局部修改实测 4 条改动（跨 run 文本替换、图表数据、加表、备注）：**未涉及的页逐字节未变**，rich-text 未涉及 run 的格式保留。
- 守卫验证：故意篡改图表 `before_series` 后，脚本正确拒绝并**未写出任何半成品文件**。
- 图片插入做等比信箱适配，审计确认拉伸失真为 0。
- **版式守卫有前后对照**：同一份 6 页计划，旧版本自检给出 `ok:true`，新版本自检在旧稿上报出 11 条 hard defect（标题溢出、正文溢出、图注重叠等）；修复后重建的稿子 `ok:true` 且逐页渲染确认标题、正文、图表、图注互不遮挡；插入一张会压住正文的表时，脚本将其自动移到空白处并记录 `moved visual from ... to ...`；请求一张放不下的表时，脚本拒绝执行且不落盘。
- **契约与异常实测**：`check_result.py` 在正确样例上 `ok:true`，在改错 `case_id`、删去 `preview_png`、混入伪 token 的样例上报出 3 条 hard 并退出 1；`build` 在缺 `title`、未知 visual 类型、series/category 长度不符、缺图、缺模板五种情况下均以一句话指出页码与修法且不产出文件；带 `--require-page-numbers` 的审计在含 6 页的稿子上确认 5 页有页码（封面不编）并 `ok:true`。

**未做（不声称）**

- **没有做基础 Agent 与 Skill Agent 的正式 A/B 对照**，因此本包**不声称任何量化质量增益或效率增益**。赛题要求的固定案例由平台提供，本包不含其运行结果。
- 未在平台的 3 个正式案例上运行，科学正确性未在正式材料上验证。

**已知问题（如实列出）**

- 文本适配与溢出检测都基于字符宽度的估算（CJK 1 em、拉丁约 0.52 em、行高 1.25 倍），刻意偏保守；极端的字距、字号缩放或非拉丁文字仍可能估偏，交付前仍需人工通读渲染页。
- 页码是自绘的 10 pt 右对齐文本框，不继承模板里 `SLIDE_NUMBER` 占位符的对象级样式；要严格跟随模板页码样式时需在模板中预置该占位符（本工具不会克隆）。缺页码默认只是警告，需显式传 `--require-page-numbers` 才阻断。
- 只支持 `image` / `table` / `bar` / `line` 四类 visual，以及文本、单元格、备注、图表数据四类编辑；组合图形与需要改版式的重绘要走原生编辑器。
- 演示稿在 PowerPoint 下渲染验证；本机无 LibreOffice，其 PDF 导出路径未实测。

这些是本包当前的真实边界。

---

**文件清单**：`SKILL.md`、`README.md`、`slides.py`、`deckcheck.py`、`check_result.py`、`example.json`（示例数据为合成，仅演示接口）、`GITHUB_URL.txt`。
