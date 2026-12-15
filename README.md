# Uni Coursework Master

根据讲义、任务书、评分表和真实素材，起草、修订或检查大学课程作业。每份交付物只读取对应题型的规则：**工科课设与电赛、课程论文、实践日志、课程问答、编程与数模、翻转课堂与答辩、单次实验与预习**。

老师或赛事指定的模板和评分标准优先。没有实测、经历或文献依据时标明待补；模拟评分用于查漏，不代表实际成绩。

## 安装与调用

1. 下载仓库并解压，把完整目录命名为 `uni-coursework-master`。保留同级的 `SKILL.md`、`references/` 和 `scripts/`，不要只复制入口文件。
2. 在 Codex 中跨项目使用，将目录放到用户的 `~/.agents/skills/`；只在一个项目用，则放到该项目的 `.agents/skills/`。安装后应能找到 `.agents/skills/uni-coursework-master/SKILL.md`。
3. 在 Codex 输入框键入 `$`，选择 `uni-coursework-master` 并附上材料。如果列表没刷新，重启 Codex 再试。还可以直接提供 [SKILL.md](SKILL.md) 的文件路径，请 Codex 按其中流程处理。

旧版 `engineering-report-writer` 的工科功能已包含在新版中。其他支持 Agent Skills 的工具可使用完整目录；仅支持聊天附件时，提供入口、本题适用的参考文件和作业材料。文字起草不需要安装以下排版脚本的依赖。

## 可以怎样用

> `$uni-coursework-master` 根据任务书和实测记录检查课设报告。先写清各阶段已验证的指标，再列剩余验证；按评分表独立展开工程伦理和经济决策，封面存疑项随交付件单列。

> `$uni-coursework-master` 按学校 Word 模板整理三篇实践日志。先核对展板原图中的数字和单位，再拼照片，正文注明“见图5-1左”；保留一张封面，每篇从新页起。缺少的现场细节标为待补。

> `$uni-coursework-master` 按实验指导书先写预习报告。用给定参数算理论值，列出量程和接线检查，实测栏先留空。

> `$uni-coursework-master` 参照我上次定稿的写法，只改本次报告的测试分析。核对摘要、表格与总结的单位、工况和数值。旧稿只借语气，冲突的数据单列给我确认。

## 工科报告与实践日志

- **工科课设与电赛**：按阶段和工况区分已验证成果与待验证项；评分表单列的高分项独立展开。常规元器件估价在 BOM 表下注明“国内电商公开参考价估算”，不把商品页、返利站或优惠券聚合站列入参考文献。控制类报告在实现章节配核心流程图。详见[工科模式](references/modes/engineering-report.md)。
- **实践日志**：用亲历细节组织正文，辨清照片、展板和波形里的信息由谁提供，正文引用与拼版方位对应。学校固定表格内可插实拍拼图或规范子表；系列日志可在同一封面下分页写入。详见[实践日志模式](references/modes/practice-log.md)。

## 生成 Word 和插图

以下命令从仓库根目录运行。脚本使用 Python 3.10 或更高版本，按需要安装依赖。用自带示例生成一份课程版 Word：

```sh
python -m pip install "python-docx>=1.2,<2"
python scripts/render_docx.py examples/report-input.md demo.docx --mode course
```

[Markdown 示例](examples/report-input.md)使用脚本支持的约定格式；也可用 [JSON 输入](examples/report-input.json)组织图、表和公式。已有学校表格时，用 [模板注入](references/docx-rendering.md#向学校固定表格模板注入)填写指定单元格；多篇日志用 [系列模板输入](examples/practice-series.json) 配合 [合集步骤](references/docx-rendering.md#系列日志批量写入)。

| 任务 | 工具与用法 |
| --- | --- |
| 制作闭环、流程或架构图 | `draw_diagram.py` + Matplotlib，输出 300 DPI PNG。参见[命令与示例](references/docx-rendering.md#绘制真实插图)。 |
| 将 2–3 张照片等高并排 | `compose_photos.py` + Pillow，输出 300 DPI PNG 和图题清单；通过 `photo_collage` 插入 Word，图题自动标明左右或从左到右。参见[拼版说明](references/docx-rendering.md#并排拼版与自动图题)。 |

脚本会应用题注、嵌入图片和三线表等排版设置。交稿前用 Word 或导出的 PDF 核对分页、图片可读性、空白字段及电赛匿名；脚本不能替代这些检查。

## 检查终稿或局部修订

```sh
python scripts/validate_docx.py demo.docx
python scripts/validate_docx.py contest.docx --contest --final
python scripts/patch_docx.py original.docx edits.json revised.docx
```

默认允许初稿留空，自带示例会提示待填项。`render_docx.py`、`patch_docx.py` 和 `validate_docx.py` 都支持 `--final`：发现明确占位符等阻断问题时返回非零状态，导出和修订不写入目标文件。电赛新稿按 `mode=contest` 自动检查常见实名字段和作者属性；已有文档和学校模板加 `--contest`。提示人工复核的项目仍须逐项检查。

局部修订按唯一原文另存，只处理简单文本，不覆盖原稿。见[修订示例与检查边界](references/docx-rendering.md#局部修订与终稿检查)。维护者可运行 `python -m unittest discover -s tests -v`，样稿在临时目录生成。

## 文档与示例

| 入口 | 内容 |
| --- | --- |
| [SKILL.md](SKILL.md) | 题型路由与写作、审查、导出流程 |
| [题型模块](references/modes/) | 七种交付物的写法与专用终检 |
| [评分与课件对齐](references/rubric-and-lecture.md) · [交稿清单](references/review-checklist.md) | 拆评分表、模拟批改、交付前核对 |
| [文风对齐](references/style-calibration.md) · [指标对账](references/rubric-and-lecture.md#指标对账) | 从个人定稿提取写法，按本题原始材料复核跨章节数据 |
| [排版规范](references/formatting-spec.md) · [Word 导出](references/docx-rendering.md) | 字体、图表与公式规则，脚本输入和模板用法 |
| [对照评测](examples/evaluation.md) | 可复用的试题、验收点和模板检查 |

仓库中的示例素材仅供试跑。原始培训 PPT、课程材料和报告样稿请单独保存。
