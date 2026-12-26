# Uni Coursework Master

面向 Codex 及兼容 Agent Skills 工具的大学课程作业技能包。把课程 PPT、任务书、评分表和实测或现场素材交给 Agent，它会按对应题型完成起草、润色、模拟查漏，并按需生成可交稿的 Word 文档和配图。

实际使用时，以任课老师或赛事指定的模板和评分标准为最高优先级。缺少实测数据、现场细节或文献依据时，只标出待补项，不编造结果；模拟评分仅用于查漏，不代表最终成绩。

## 支持的作业类型

每次任务按最终交付物只加载一个题型模块，避免把论文、实验报告和竞赛规范混在一起：

| 题型 | 适用场景 | 规则入口 |
| --- | --- | --- |
| 工科课设与电赛 | 课程设计、工程项目总结、综合实验、电赛报告（含盲审与独立评分项展开） | [engineering-report.md](references/modes/engineering-report.md) |
| 课程论文 | 专题论文、文献综述、论点展开与引文核对 | [course-paper.md](references/modes/course-paper.md) |
| 实践日志 | 实习周记、认识实习与社会实践记录（支持学校固定表格模板与多篇合集） | [practice-log.md](references/modes/practice-log.md) |
| 课程问答 | 章节思考题、限字论述、课堂材料分析，含思政／通识实践报告册与作品赏析 | [course-qa.md](references/modes/course-qa.md) |
| 编程与数模 | 算法实现、数据分析、数学建模与结果复现 | [code-modeling.md](references/modes/code-modeling.md) |
| 汇报与翻转课堂 | 专题汇报、答辩 PPT 框架与配套讲稿 | [presentation-and-flipped.md](references/modes/presentation-and-flipped.md) |
| 实验预习与单次实验 | 实验预习理论估算、常规单次实验操作与记录分析 | [lab-pre-report.md](references/modes/lab-pre-report.md) |

## 安装与调用

只做文字起草、润色或审稿时，不需要安装任何 Python 依赖。

### 1. 安装到技能目录

在 Codex 中跨项目使用，将仓库克隆到用户全局技能目录：

```sh
git clone https://github.com/502203081/uni-coursework-master.git ~/.agents/skills/uni-coursework-master
```

只在单个项目中使用时，克隆到该项目的 `.agents/skills/uni-coursework-master`。

也可以直接下载仓库压缩包解压，保持目录名为 `uni-coursework-master`，并保留同级的 `SKILL.md`、`references/` 和 `scripts/`（不要只复制 `SKILL.md`）。安装完成后，应能找到 `uni-coursework-master/SKILL.md`。

### 2. 在对话中调用

- **Codex**：在输入框输入 `$`，选择 `uni-coursework-master` 并附上课程资料。如果列表未刷新，重启 Codex 后再试；也可以直接把 [SKILL.md](SKILL.md) 的路径发给它。
- **其他支持 Agent Skills 的工具**：直接加载完整技能目录。
- **仅支持附件的聊天工具**：上传 [SKILL.md](SKILL.md)、对应题型的参考文档和你的作业材料即可。

## 使用示例

直接附上对应材料，用自然语言说明任务和范围即可：

- **检查课设报告**：`$uni-coursework-master 按这份任务书、评分表和实测记录检查我的课设报告，把已验证指标和待补项分开列出，帮我核对工程伦理和经济分析有没有漏项。`
- **整理多篇实践日志**：`$uni-coursework-master 用学校的 Word 模板整理这三篇实践日志和现场照片。先核对展板图里的数字再拼图，保留一张封面，每篇从新页开始，缺的细节先标待补。`
- **填写思政实践报告册**：`$uni-coursework-master 按题号填写这份报告册。案例紧扣原文，辨析回到教材，赏析用可核查的作品细节。正文不加论文引注；缺本人线下经历时单列提醒。`
- **写实验预习报告**：`$uni-coursework-master 按这份实验指导书写预习报告，先用给定参数算出理论值，列出量程和接线检查项，实测栏留空。`
- **沿用旧稿文风改局部**：`$uni-coursework-master 参考我上次定稿的写法，只修改这份报告的测试分析部分，并帮我对一遍摘要、表格和总结里的数值与单位，有冲突的数据列出来给我确认。`

## Word 排版、配图与终稿检查

需要直接导出 `.docx`、绘制框图、拼排实拍图或检查终稿时，可按需运行 `scripts/` 下的工具（需 Python 3.10 及以上，以下命令均从仓库根目录执行）。

### 安装基础依赖并试跑

```sh
python -X utf8 scripts/check_env.py word
# 仅在检查提示依赖缺失时安装
python -m pip install "python-docx>=1.2,<2"
# 或一次装齐绘图、拼图和预览的全部依赖
python -m pip install -r requirements.txt
python scripts/render_docx.py examples/report-input.md demo.docx --mode course
```

电脑有多套 Python 时，先看检测输出第一行的解释器路径。后续用同一个解释器运行脚本。绘图、拼图及 PDF 预览可分别检查 `diagram`、`photos`、`preview`，例如 `python -X utf8 scripts/check_env.py word preview`。检查只导入依赖，不改系统设置。

### 常用脚本一览

| 脚本 | 用途 | 额外依赖 | 详细说明 |
| --- | --- | --- | --- |
| `scripts/render_docx.py` | 从 [Markdown](examples/report-input.md) 或 [JSON](examples/report-input.json) 生成 Word；支持 `--template` 注入学校固定表格与批量生成[系列日志](examples/practice-series.json) | `python-docx` | [Word 实现与模板注入](references/docx-rendering.md#向学校固定表格模板注入) / [系列日志批量写入](references/docx-rendering.md#系列日志批量写入) |
| `scripts/draw_diagram.py` | 生成闭环控制、流程或系统架构图，输出 300 DPI PNG | `matplotlib` | [绘制真实插图](references/docx-rendering.md#绘制真实插图) |
| `scripts/compose_photos.py` | 将 2 到 3 张现场照片等高并排，输出 300 DPI PNG 与图题清单，配合 `photo_collage` 自动生成方位图题 | `Pillow` | [并排拼版与自动图题](references/docx-rendering.md#并排拼版与自动图题) |
| `scripts/validate_docx.py` | 核对报告册答题格与原模板、预习留白、电赛身份、伪图和引文；可另存逐题字数与工程读数差异 | `python-docx` | [专项检查和独立报告](references/docx-rendering.md#题型检查与逐页预览) |
| `scripts/patch_docx.py` | 按唯一原文局部修订已有 Word 的普通文本，另存新文件，不覆盖原稿 | `python-docx` | [局部修订与终稿检查](references/docx-rendering.md#局部修订与终稿检查) |
| `scripts/render_preview.py` | 从 Word 或 PDF 生成逐页图片和版面复核提示 | `pdfplumber`、`pypdfium2`、`Pillow`，DOCX 另需 Word 或 LibreOffice | [预览与检查范围](references/docx-rendering.md#题型检查与逐页预览) |

### 终稿检查与局部修订命令

```sh
# 初稿检查（默认允许合理留空）
python scripts/validate_docx.py demo.docx

# 固定报告册：先按原册调整示例清单，original.docx 是原始空白表
python scripts/validate_docx.py workbook.docx --profile workbook --tasks examples/workbook-tasks.json --original original.docx --report workbook-check.json --final

# 实验预习：仅放行实测表格中单独的 [实测填入]
python scripts/validate_docx.py prelab.docx --profile prelab --final

# 工程报告：分章字数与同名指标的不同读数
python scripts/validate_docx.py demo.docx --profile engineering --report demo-check.json --final

# 输出到新目录，复核逐页 PNG 和 layout.txt
python scripts/render_preview.py report.pdf preview

# 电赛终稿检查（开启实名筛查与阻断校验）
python scripts/validate_docx.py contest.docx --contest --final

# 已有文档局部文字修订并另存
python scripts/patch_docx.py original.docx edits.json revised.docx
```

`render_docx.py`、`patch_docx.py` 和 `validate_docx.py` 均支持 `--final`：检出明确占位符等阻断项时会返回非零退出码，并阻止写入目标文件。电赛新稿使用 `--mode contest` 会自动开启身份筛查；检查已有文档或学校模板时加 `--contest`。

`--report` 和 `--original` 仅用于独立检查。即便终稿有阻断项，已完成检查的结果仍会写入指定的新 JSON，已有文件不会覆盖。`issues` 是待修问题，`review` 是人工复核项，`counts` 与 `answers` 分别记录文档和答题格统计。检查记录只留作自查，不随作业交给老师。

脚本可以自动处理题注、三线表、嵌入图片和基础校验，但不能替代人工验收。交稿前仍需用 Word 或导出的 PDF 核对分页、图片清晰度、空白栏位以及电赛匿名要求。

## 参考文档

多题作业先按[原题清单](references/task-decomposition.md)逐问验收。STM32 等工程报告可按[源码核对](references/engineering/source-code-analysis.md)区分配置、实际执行路径与实测证据。可选个人文风放在本地 `~/.agents/personal-writing-profile/`，使用 `general.md` 和题型同名文件，无需上传。

| 入口 | 内容 |
| --- | --- |
| [SKILL.md](SKILL.md) | 题型路由与写作、审查、导出全流程 |
| [references/modes/](references/modes/) | 七类作业的写作要点与专用终检 |
| [评分与课件对齐](references/rubric-and-lecture.md) / [交稿清单](references/review-checklist.md) | 拆解评分表、模拟批改与交付前自查 |
| [文风对齐](references/style-calibration.md) / [指标对账](references/rubric-and-lecture.md#指标对账) | 从个人定稿提取写法，复核跨章节数据一致性 |
| [排版规范](references/formatting-spec.md) / [Word 实现](references/docx-rendering.md) | 字体、图表与公式规范，以及脚本输入协议 |
| [对照评测](examples/evaluation.md) / [评测记录](examples/evaluation-results.md) | 可复用的测试题、验收点与模板检查，以及每轮得分记录 |

## 说明

- 原 `engineering-report-writer` 的工科报告功能已整合到本仓库中。本机若仍装有旧技能，请删除或停用，避免两个技能同时响应工科与电赛请求。
- `examples/` 下的素材仅供试跑脚本，个人课件、原始数据和报告样稿请单独存放。
- 维护者可运行 `python -m unittest discover -s tests -v` 执行导出、校验与图形预览测试（样稿会在临时目录中生成）；推送后 GitHub Actions 会在 Linux 与 Windows 上自动运行同一套测试。
- 修改规则后用[对照评测](examples/evaluation.md)复测，把得分和漏项记入[评测记录](examples/evaluation-results.md)。
