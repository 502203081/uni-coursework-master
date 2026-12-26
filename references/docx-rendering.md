# Word 实现与验证

仅在生成或修订 `.docx` 时读取。生成前读 [排版规范表](formatting-spec.md#字体字号与段落)，完成后用 [自查表](review-checklist.md) 验收。内置样式源于工科报告，论文或常规实验报告仅在样式与课程要求相容时复用；按老师模板处理冲突，不把工科摘要或电赛约束套用给其他题型。

## 选择适用版式

先从实际任务书核对纸型和方向、页边距、封面或摘要位置、摘要计数、正文和附录计页、页码及匿名规则。两种内置版式均为 A4 纵向，上 30 mm、下 25 mm、左右各 25 mm，页码在右下。`course` 可填课程封面信息行；`contest` 不接收封面信息行，要求首页标题之后有单段摘要，内置上限是 300 个非空白字符（含标点和英数）。它不自动删除身份信息，也不核实最终分页。仅在适用规则与脚本行为相容时使用内置版式。要求单独封面、不同摘要位置、不同纸型、计数或匿名规则时，按实际课程或赛事模板编辑，并验收最终文件。

## 从 Markdown 生成 Word

符合内置版式的新稿可按下列约定直接起草，一步生成 Word。依赖 Python 3.10 或以上及 `python-docx`（会安装 `lxml`）。从技能目录运行：

```sh
python -m pip install "python-docx>=1.2,<2"
python scripts/render_docx.py examples/report-input.md demo.docx --mode course
```

[Markdown 示例](../examples/report-input.md)只用于试跑。输入为 UTF-8，段落、标题及各块顶格，段落间空一行，建议一个自然段写成一个源文件行。

| 内容 | 写法 |
| --- | --- |
| 标题和前置区 | 第一行 `# 报告标题`；可选 `## 封面`（课程信息一行一项）和 `## 摘要`（一个自然段）；之后以 `##` 正文章节结束前置区。 |
| 正文和章节 | `##` 章、`###` 一级节、`####` 二级节、`#####` 文内小标题；`## 附录…` 按附录标题样式。正文、题注和表格用纯文本。 |
| 图和表 | `![图1 理论幅频曲线](images/rc.png)` 独占一行；使用输入目录内的本地 PNG 或 JPEG。表题 `表1 理论参考值`，下一行紧跟竖线表格（含分隔行及至少一行数据）；单元格非空。 |
| 公式 | 两行独立的 `$$` 包住短式，式末用 `\tag{1}` 编号。支持普通字符、上下标、`\frac{…}{…}`、`\sqrt{…}` 及常见希腊字母、运算符命令；导出为可编辑公式。 |

这是用于导出的 Markdown 子集，不接收列表、行内公式、强调、链接、HTML 或复杂 LaTeX（如 `aligned`、矩阵）。复杂公式走以下 JSON／OMML 路径。特殊模板、复杂表头、长式折行、指定图宽或手动分页，可按下文选相应输入或在 Word 中处理。

## 从 JSON 生成 Word

同一脚本继续兼容旧的 UTF-8 JSON，不传 `--mode`。Markdown 和 JSON 均不覆盖已有文件，也不就地修改 Word。

```sh
python scripts/render_docx.py examples/report-input.json demo.docx
```

[JSON 示例](../examples/report-input.json)使用演示素材，只用于试跑。

| 字段或块类型 | 输入 |
| --- | --- |
| 顶层 | `mode`: `course` 或 `contest`；`title`: 标题；`blocks`: 正文块数组。`abstract` 为不换行的单段字符串；工科模式按四要素写。`course` 可不填；`contest` 必填且按非空白字符计数至多 300 字符。旧版四项数组仍可输入，会依序合为一段。`cover_lines` 仅课程模式可填。 |
| `paragraph`、`chapter`、`section`、`subsection`、`subheading`、`appendix` | `text`: 单段纯文本；章节号写入标题。 |
| `figure` | `number`、`caption`、`path`，可选 `width_mm`。图片用 JSON 同目录或其子目录中的 PNG／JPEG。 |
| `photo_collage` | `manifest` 指向输入目录内拼图脚本生成的 `.figure.json`，自动使用清单图号、尺寸及单行方向图题。 |
| `table` | `number`、`caption`、`rows`。各行等列，第一行为表头，单元格用字符串。`style` 默认 `three_line`，可选 `grid`（细深灰框，表头 `#F2F2F2`）；`caption_bold` 默认 `true`，可按老师要求设 `false`。多级表头在 Word 或模板中完成。 |
| `equation` | `number`、`omml`。传入一个已有、可独立解析的 `m:oMath`（含命名空间）；JSON 不直接接收 LaTeX 或公式截图。复杂式组先用可靠工具导出 OMML，再校对符号和折行。 |

`number` 写作 `"3.1"`、`"5-1"` 或 `"1"`，统一编号方案。普通新稿可设 `"page_break_before": true`，让图表及题注从下一页开始；模板格内不使用该选项。脚本写入图表同页设置，并用制表位放置居中公式和右侧编号；它不判断实际页数、分页、身份泄露或证据是否充分，也不删除待补项。

## 绘制真实插图

按本题资料写 UTF-8 JSON；宽度和标注设计应适合最终插入尺寸。用 [绘图脚本](../scripts/draw_diagram.py) 生成实际图片：

```sh
python -m pip install "matplotlib>=3.8,<4"
python scripts/draw_diagram.py examples/temperature-loop.json examples/temperature-loop.png
python scripts/draw_diagram.py examples/experiment-flowchart.json experiment-flowchart.png
python scripts/draw_diagram.py examples/system-architecture.json system-architecture.png
```

| `type` | 输入协议 |
| --- | --- |
| `closed_loop` | `setpoint`、`forward`（1–5 个矩形模块）、`feedback`；可选 `output`、`branch`、`branch_from`（默认 `feedback`，也可显式从 `output` 引出）。比较点标明正负端，反馈经过仪表回到比较点。[闭环样例](../examples/temperature-loop.json) |
| `flowchart` | `nodes` 每项含 `id`、`label`、网格 `at:[列,行]`，`kind` 取 `start`、`end`、`process` 或 `decision`。`edges` 含 `from`、`to`，可给 `via` 正交折点；判断框须向不同方向引出标为 `Y`、`N` 的两条边。[流程样例](../examples/experiment-flowchart.json) |
| `architecture` | 同样使用 `nodes`、`edges`，节点为矩形；可加 `groups`，每项含 `label`、`members` 节点 ID 列表；双向线用 `bidirectional:true`。[架构样例](../examples/system-architecture.json) |

网格按左上角起算，行、列均为整数 0–6；较长的矩形标签可用 JSON `\n` 两行显示。脚本按字符覆盖探测黑体、微软雅黑、宋体、Noto 等字体；缺字则报错，可指定 `--font 字体文件`。输出为 300 DPI 白底黑线 PNG，使用 Agg 后端，不需要系统绘图或 TeX 程序。调整走线后目审标签、箭头、分支及交叉处，再把 PNG 用 `figure`（或 Markdown 图语法）嵌入。图片不含 Word 题注，题注由渲染器排在图下。

## 并排拼版与自动图题

先读原图提取证据，再选 2–3 张按从左到右排序。参考[拼图输入样例](../examples/photo-collage.json)，照片路径相对于配置文件：

```sh
python -m pip install "Pillow>=10,<14"
python scripts/compose_photos.py photos.json photos-row.png
```

默认按 EXIF 转正后居中裁成等高面板，白底四周各 1.5 mm、面板间距 2 mm，输出 300 DPI 优化 PNG。`width_mm` 默认 125（50–155）；`panel_ratio` 是单面板宽高比，默认 1.35。可用 `focus:[x,y]` 在 0–1 内调整裁剪重心；波形时基、边缘型号等不可裁证据改用 `fit:"contain"`，面板仍等高，原图整体缩放，四周用白边补齐。低像素原图放大不会获得更多细节；嵌入后若证据不可读，应调整构图、增加细节图或保留更清楚的原图。

输出同目录的 `photos-row.figure.json` 与 PNG 一起保留。Word JSON 用 `{"type":"photo_collage","manifest":"photos-row.figure.json"}` 嵌入；脚本生成五号宋体、常规字重的居中图下题，双图用“左：…；右：…”，三图用“从左到右：…”。图题过长会要求缩短，最终仍须用 Word 核对是否为一行。配图位置改变时同步修改正文的图号与位置。

## 向学校固定表格模板注入

1. 从学校模板另存 `.docx` 副本，在目标内格放一个独立占位段，如 `[日志正文]`，沿用正文样式。脚本保留字号、字族，清理填入文字直接继承的颜色、底纹、高亮与隐藏属性；原有标签保留原样。已有的表头、签名栏和周边文字继续留在模板。
2. 用 [注入 JSON 样例](../examples/fault-comparison-template.json) 组织 `insertions`。每项有 `table`、`row`、`column`（正文顶层表和 `row.cells` 的零起始索引）、`marker`、`blocks`。合并单元格选其起始位置。只替换唯一匹配的占位段，块接收 `paragraph`、`figure`、`photo_collage`、`table`、`equation`。图片路径相对于注入 JSON。
3. 运行 `python scripts/render_docx.py examples/fault-comparison-template.json practice-log.docx --template school-template.docx`。目标行若锁死高度，默认拒绝，避免字头或表被裁切；学校允许增高时，显式在对应项设置 `allow_row_growth:true`，将固定值改为最小值。模板空间窄时可用 `available_width_mm` 为估算结果给更保守的上限。
4. 脚本按外层格优选宽度、合并网格及左右内边距估算可用宽度，子表取其 92% 并居中；宽度无法保住短词时会拒绝。三线表或网格表逐格留白：上下 90 dxa、左右 140 dxa，垂直居中，短分类和数值居中、长说明左对齐。实际 Word 渲染仍须核对外层表有无跳页或溢出。

图题固定五号常规、单倍、图下居中（段前 4 磅、段后 6 磅）；表题固定五号、单倍、表上居中（段前 6 磅、段后 4 磅）。图片段绑定图题，表题绑定表格，行属性 `cantSplit`。不改写输入模板，也不覆盖已有输出。

## 系列日志批量写入

1. 模板副本保留已有封面和 **一张**可复制的正文顶层日志样表。把各篇不同的表头值写为 `{{实践地点}}`、`{{实践日期}}` 等，把正文留为独立 `[日志正文]` 段。样表尺寸、边框、合并和周围内容原样保留；有图片、书签、自动字段等不可安全重复的对象先清理样表副本，照片用插图块加入。
2. 按[系列输入样例](../examples/practice-series.json)填 `series.prototype_table`（从 0 开始，只数正文顶层表）和有序 `series.entries`。每篇填 `fields`（每个标记有且仅有一个对应值）和 `insertions`，后者含 `row`、`column`、`marker`、`blocks`，不再写 `table`。`实践地点` 等字段推荐传数组；字符串中的顿号、逗号、分号、换行、连续空白和两个汉字间的单空格均视为分隔，统一用 `、`。多词名称含空格时用数组明确边界；不猜无分隔的粘连名称。
3. 运行 `python scripts/render_docx.py practice-series.json practice-collection.docx --template school-template.docx`。第一篇使用原样表，随后逐篇复制样表并各从新页开始，封面只保留一次；模板已有显式分页时不额外加空页。仅当第一篇起页由模板明确控制时，才考虑关闭首篇分页（`break_before_first:false`）。
4. 固定表格默认单次一页，先预算 **带图／表约 650–850 字、纯文字约 950–1100 字**。按实际栏宽、行距、图高、表头及签名区调整；图或表较高先从低端试版。脚本不截字、不自动缩字号，也不保证装满一页。最终用 Word 或 PDF 检查总页数、各篇起止、封面次数及有无空页；超页先删重复文字或减少图表。

## 局部修订与终稿检查

只改已有 Word 中的少量普通文字时，用 [patch_docx.py](../scripts/patch_docx.py) 另存。`edits.json` 如下，标题和原文须与原稿一致：

```json
[{"heading":"第四章 测试方案与测试结果","old":"本次测式","new":"本次测试"}]
```

```sh
python scripts/patch_docx.py original.docx edits.json revised.docx
python scripts/validate_docx.py revised.docx --final
```

`heading` 可省略，指定时须唯一匹配 Word 标题 1–9（含中文 `标题 1`–`标题 9`、大纲级别 1–9）或脚本章、节标题，范围到下一个同级或更高级标题之前。每项在范围内只能命中一次，支持正文、表格文字和静态题注。允许跨同段、相同字符格式的普通文字节点（自动忽略拼写检查标记与 `_GoBack` 光标书签）；不同格式、重复改写同一节点会拒绝。自动字段、公式、交叉引用书签等复杂段落及换图用 Word 副本处理。脚本复核结构数量，修订后另查目录、分页与引用。

新稿与模板默认做草稿检查。完整提交版在导出或修订命令后加 `--final`，已有文件单独运行 [validate_docx.py](../scripts/validate_docx.py)。电赛新稿用 `mode=contest`；模板注入、局部修订或独立检查电赛文件时加 `--contest`。`--contest` 检查常见身份字段，包括相邻单元格和表头下方的值，不会重设模板版式。预习指定实测留白用 `--profile prelab`。

- 明确占位符、图题同段或相邻段的明显箭头伪图、电赛常见实名字段、作者属性和批注／修订署名会阻止终稿写入。空格分隔的姓名标签也检查。默认检查仅提示，导出器始终拒绝明确的正文伪图。退出码 2 表示阻断项或处理失败。
- 段号按对应 XML 部件的段落顺序（含表格）计数，不是页码。全角数学符号、隐藏文字、疑似内部路径、图题与图片位置、图表编号及单项文献顺序提示人工复核。组合引用、多人合稿、分篇编号可能需手动判定。
- 通过检查不表示完成匿名审查。逐页检查封面、截图、浮动图、校徽、修订记录和文件属性，另核对字数、页数、数据与来源。脚本不自动删除身份信息。

## 题型检查与逐页预览

新建、修订、独立检查三个脚本都接受 `--profile`。按交付物选择，保持原有 `--mode` 版式参数。默认 `general` 用于普通文档、纯段落问答等。

| 专项 | 检查范围 |
| --- | --- |
| `workbook` | 查漏答、字数、答题格引注（排除 `[0, 1]` 等含 `0` 或紧跟“区间／范围”的数学区间）与脚注、参考列表标题和重复开头。默认识别左栏以“第1题”“二、”“（三）”等起头的双列表，解析“不少于100字”“100–150字”“300字以上”“200字以内”等。只有“答：”也算漏答；未定位答题格时阻止终稿。 |
| `prelab` | 只在标有实测、测量或读数的表格中放行独立的 `[实测填入]`（含全角方括号）。理论值、题目、普通段落不豁免。仅用于尚未开展实验的预习稿，实验完成后的报告改用 `general`；特殊表头先按指导书核准，不能与电赛模式合用。 |
| `practice` | 提醒不少于 35 个非空白字符的段落中，前 16 字完全相同的段落。仅提示，保留必要定义。 |
| `engineering` | 提醒核实正文中的下划线工程代号或变量名；和 `--contest` 一样，对比常见同名指标的带单位读数（含 `℃` 与 `°C`）。 |
| `paper` | 比对单项、组合及区间数字引文（如 `[1, 2]`、`[1–3]`）的首次出现顺序和文末编号；不自动判定文献真实。 |

复杂表式先按原册准备[答题格清单](../examples/workbook-tasks.json)，只列独立答案单元格；`id` 为题号，`table/row/column` 是顶层表、行和 `row.cells` 的零起始索引，合并格取起点。`min/max` 可省略；提供清单后只按清单检查，不再从题干推断限制。字数计非空白字符，含标点与英数；课程另有口径则另算。多问合一格时人工核对各分问。原题带方括号、参考资料栏时先区分模板与答案，不删除教师要求保留的内容。

```sh
python scripts/validate_docx.py workbook.docx --profile workbook --tasks examples/workbook-tasks.json --original original.docx --report review.json --final
python scripts/validate_docx.py report.docx --profile engineering --report metrics.json --final
python -m pip install pdfplumber pypdfium2 Pillow
python scripts/render_preview.py report.docx preview
python scripts/render_preview.py contest.pdf preview-contest --contest
```

独立检查时可用以下两个参数，均只读原文档：

- `--original`：仅用于 `workbook` 固定表式。按原册定位允许填写的独立答题格，对照顶层表格行列与合并关系、其他格（含题干和签名栏）、表外文字、页眉页脚的段落内容和图形数量。正文和封面有合法改动时，先用已核准的副本作基准。不能验证同数量图片替换、格式、浮动对象或视觉位置；不适用于增表的系列日志。
- `--report`：指定不存在的 JSON。`issues` 记录需修补的问题，`blocked` 表示本次是否因 `--final` 阻断，`review` 记录人工复核项。`answers` 按题统计，去掉开头“答：”等标签；`counts.groups` 分列正文、摘要、表格、题注、参考文献、附录和可识别的封面；`counts.chapters` 按章标题样式或“第几章”统计顶层正文。按非空白字符计，表格总量包含题干和答案，不能加到分题字数上。未套样式的标题、公式、文本框及复杂混排按课程口径另核。报告另存工作区，不附在作业中。

指标对照识别“响应时间为 35 ms”一类顶层文字和首行“响应时间/ms”式单层表头，覆盖常见时间、频率、电压、电流、长度、温度和百分数单位。比较前换算量纲，例如 `0.035 s` 与 `35 ms` 等值；若总结写 `3.5 ms`，回查原始数据。只按局部的空载、带载、仿真等字样初分条件，复杂表格、图片和跨段限定另按[指标对账](rubric-and-lecture.md#指标对账)复核。提示不等于数值错误，不据此自动改数。

[预览脚本](../scripts/render_preview.py)需要新目录。Windows 默认调用已安装的 Word，以只读方式导出副本 PDF；其他平台默认调用 LibreOffice，可用 `--engine libreoffice` 指定。直接提供 PDF 无需 Office。打开 `layout.txt` 和逐页 PNG，复核空白、稀疏页、标题落单、分离题注、裁切、孤字与图片清晰度。竞赛模式另提示非 A4 纵向和顶部标记距纸边不足约 30 mm 的页面。像素估计仅用于定位；实际页数、正文范围和留白仍按赛事要求实查。修订后重新渲染；不能渲染时报告未验证。

## 在课程模板或已有 Word 中处理

1. **设置页面和样式。** 从指定模板的副本开始。沿用电赛培训默认时，对所有分节设 A4（210 × 297 mm）纵向和上边距至少 3 cm，去掉顶端空白区内的页眉及浮动对象。页脚右对齐，插入 `PAGE` 字段，检查默认、首页不同及奇偶页设置。复用工科默认样式时，正文设置 12 磅和精确 22 磅；各级标题、题注、表格文本和图片段独立建样式，避免用全局 22 磅覆写嵌入内容。
2. **映射中文、英数和行单位。** `python-docx` 可用 `font.size = Pt(12)`、`paragraph_format.line_spacing = Pt(22)` 设置正文；XML 对应 `w:line="440"`、`w:lineRule="exact"`。分别设 `w:rFonts` 的 `w:eastAsia` 为对应宋体／黑体，`w:ascii`、`w:hAnsi` 为 `Times New Roman`，并检查等效主题字体和现有直接格式是否覆盖。章标题用 `w:beforeLines`、`w:afterLines` 各 `100`，节一级各 `50`，单位为 1/100 行；清理同款对应的自动段距。文内小标题两字符首行缩进用 `w:ind` 的 `w:firstLineChars="200"`，避免触发冲突的首行或悬挂缩进。
3. **把图片与题注绑定。** 通过专用段落的 run 放入内嵌图片（图库输出需确保目标 Word 支持）；居中，单倍行距（`WD_LINE_SPACING.SINGLE`；XML 为 `w:line="240"`、`w:lineRule="auto"`）。图片段设 `keep_with_next=True`，与下方题注相连；图片段和图题可以设 `keep_together=True`，图题末段不再盲目绑定下文。遇到源文件的 `wp:anchor` 浮动图，把需要保留的图转换为 `wp:inline` 并复查尺寸。
4. **把表题与可编辑表格绑定。** 表题段 `keep_with_next=True`；行属性 `w:cantSplit` 只能阻止单行拆页。要尝试整表同页，可将非末行的单元格段落与下文连续绑定，避免最后一行继续绑定表后正文；若渲染仍跨页，把表题作为分页起点后再次排版。表与表题超一页可用高度时，拆成几张各自完整编号的表，禁止将格式开关视为通过证据。不要依赖 Word 把整张超高表硬塞入页面。
5. **写入原生公式。** 用 Word 原生公式、MathType 或可靠转换流程生成 OMML。`python-docx` 普通文字段落不会把 LaTeX 自动变成可编辑公式；可导入经过验证的 OMML，或使用 Word 的公式插入能力。用中心与右对齐制表位摆放公式及编号，制表位无引导符；较高的式组用独立公式段，以不裁切为准。用 `SEQ`／`REF` 字段或统一的编号机制保证引用一致。
6. **用最终副本验证。** 保存后用 Word 或与交稿相同的渲染器打开并更新字段，需要时按打印设置导出 PDF；逐页检查图表同页、图片和公式无截断、字体、页宽、顶端留白和页码。竞赛使用提交副本清理文档与 PDF 属性，再检查一遍；DOCX 样式、缓存页数与 XML 只能作为结构证据，不能代替最终分页。

字体若在交稿环境中缺失、公式或 SVG 无法正确显示，先修复字体或使用经验证的图形格式，再重渲染。没有渲染器或只能交 Markdown 时，标出未验证项，不声称 Word 分页、三厘米留白或匿名检查已通过。
