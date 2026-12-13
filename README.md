# Uni Coursework Master

按大学课程讲义、任务书、评分表和真实素材写作或审查作业。每份交付物选择一个题型：工科课设和电赛、课程论文、实践日志、课程问答、编程和数模、翻转课堂汇报、单次实验和预习。先按课程要求拆给分点，再起草、调整口吻和模拟批改。模拟分数用于诊断，实际成绩以任课老师评分为准。

## 使用

在 Codex 可识别的技能目录中使用 `uni-coursework-master/`，让 `SKILL.md` 与 `references/` 同级。也可在聊天中提供 [SKILL.md](SKILL.md) 的路径。旧版 `engineering-report-writer` 的使用者改用 `$uni-coursework-master`；新技能已涵盖旧版的工科入口，通常只需启用新版。

其他支持 Agent Skills 的工具可使用整个文件夹。只支持聊天附件时，提供入口、本题适用的参考文件和课程材料，保留原相对路径，并说明以哪份材料为作业要求。先试用以下指令，也可用[对照评测](examples/evaluation.md)检查路由与证据边界：

> 使用 `$uni-coursework-master`，按实验指导书先写预习报告。用已给参数预计算理论值，实测栏先留空，并给出上电前要核对的事项。

## 文件

```text
uni-coursework-master/
├─ SKILL.md                      单交付物路由与六步流程
├─ references/
│  ├─ modes/                     按需读取的七个题型
│  │  ├─ engineering-report.md         工科四章、摘要和竞赛模式
│  │  ├─ course-paper.md               论点、文献与引注
│  │  ├─ practice-log.md               真实行动与反思
│  │  ├─ course-qa.md                   拆题、讲义依据与限字答题
│  │  ├─ code-modeling.md               可复现计算、对照与局限
│  │  ├─ presentation-and-flipped.md    逐页要点、讲稿、控时、答疑
│  │  └─ lab-pre-report.md              理论预计算、操作与记录
│  ├─ rubric-and-lecture.md       课件对齐、给分表和模拟批改
│  ├─ student-tone-guide.md       七类语态、去套话与防幻觉
│  ├─ review-checklist.md         共用自查；专用终检在各题型末尾
│  ├─ formatting-spec.md         工科摘要、字体、图表、公式细则
│  ├─ docx-rendering.md          Word 渲染、模板与分页验证
│  └─ ppt-source-index.md         培训溯源，平时不加载
├─ scripts/
│  ├─ render_docx.py             Word 导出，支持约定格式 Markdown 和原 JSON
│  ├─ docx_visuals.py            题注、三线表、网格表与模板子表排版
│  ├─ draw_diagram.py            闭环、流程及架构框图的高清 PNG
│  ├─ compose_photos.py          2–3 张照片拼版及 Word 图题清单
│  ├─ template_series.py         同一封面下批量生成日志页
│  └─ markdown_input.py          Markdown 和短公式转换
├─ examples/                     评测、工科范段和渲染样例
├─ agents/openai.yaml             Codex 显示与调用信息
└─ .gitignore
```

课程或赛事明确指定的模板优先。适用内置版式时，可照 [Markdown 示例](examples/report-input.md)直接起草，按 [Word 导出说明](references/docx-rendering.md#从-markdown-生成-word)一条命令生成。生成后还需用实际提交环境核对分页、字体及竞赛匿名。原始培训 PPT 可在技能目录和公开仓库之外单独备份。

已有学校固定表格时，可用 [模板注入](references/docx-rendering.md#向学校固定表格模板注入) 把正文、嵌入式图片和可编辑表格填入指定单元格。自绘信号、流程或架构图使用 [绘图命令](references/docx-rendering.md#绘制真实插图)。

多张现场照可做[并排拼图](references/docx-rendering.md#并排拼版与自动图题)；多次实践可用[系列写入](references/docx-rendering.md#系列日志批量写入)一次生成同一封面的合集。
