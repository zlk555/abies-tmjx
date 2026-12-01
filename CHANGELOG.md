# Changelog

## 0.6.0 (2026-12-01)

- **公式排版**：题干、选项、解析、详解里的 `$...$` 转成 Word 原生公式（OMML），支持分数、根式、上下标、常见符号与 `\text`；不支持的写法回退纯文本，文档始终能打开。新增 `lib/omml-write.js`。
- **读图进文档**：`tmjx_write_analysis` / `tmjx_export_questions` / `tmjx_explain_question` 把原题里抽出的图片（`[图: imageN.png]`）真正嵌入 docx，不再只是占位文字；修复了读取带 `wp:docPr id` 的图片时解析失败的问题。
- **配图**：新增 `tmjx_make_figure`，用直线/箭头/矩形/圆/多边形/折线（函数曲线）与 ASCII 标注现画 PNG；写解析册、详解时可用 `figures[].draw` 现画或 `figures[].image` 引用图片，`caption` 作居中图注。
- 新增 `lib/figure.js`（零依赖 PNG 光栅化）与 `test/validate_rich.py`；回归测试覆盖公式/图片在解析册、白卷、详解之间的往返。

## 0.5.0 (2026-12-01)

- **自然语言入口**：模式指令改成「用户这么说 → 你就这么做」的意图路由表，覆盖读题、出解析、出白卷、单题详解、选题号、加答题横线、变式训练，以及一句话里多件事按顺序完成。
- **按关键词找题**：`tmjx_explain_question` 的 `no` 改为可选，新增 `question`（题干关键词，如“甲烷那道题”）；工具会去掉“那道/讲讲/一下”等口语词后匹配题干与选项，匹配到多题时返回候选题号，不硬猜。
- **口语题号**：`tmjx_export_questions` 的 `numbers` 现在也接受 “第3、5题”“3-5”“1,3” 这类写法（`parseNumberList`）。
- 四个工具的描述都补上了自然语言触发词，模型在闲聊式请求里也能选中对的工具。
- 新增 `matchQuestions` / `parseNumberList` 与自然语言回归用例（关键词找题、区间题号、逗号题号）。

## 0.4.0 (2026-12-01)

- **新增 `tmjx_export_questions`**：从原题目或已生成的解析稿导出「<原文件名>原题.docx」。解析稿会自动识别「逐题解析」区，剥离【答案】【解析】【知识点】【易错点】，并截断文末「参考答案」区；`numbers` 只导指定题号，`answerLines: true` 逐题加答题横线；图片以「［图：文件名］」占位并给出提示。
- **新增 `tmjx_explain_question`**：为某一道题生成「<原文件名>第N题详解.docx」，含题目原样、审题与思路、分步详细解答、参考答案、知识点、易错点，可选变式训练与方法小结；题干/答案缺省从原题或解析稿继承，扫描件用 `stem`/`options` 提供。
- **解析器**：样式化标题（Heading1）现在会结束当前题块，小节标题与汇总文字不再被粘到上一题题干。
- 模式指令补充两个新工具的触发条件与产出标准（原题卷不带答案、详解要写到“换个人照着能做”）。
- 新增 `lib/sheet.js`、`lib/detail.js` 与 `test/iterate-flow.mjs`；CI 增加迭代流程回归。

## 0.3.0 (2026-11-18)

- **可选 OCR 兜底**：支持 `mathpix` / `simpletex` / `custom` 三种 provider；配置写在 `~/.dsh/tmjx-ocr.json` 或用环境变量（`TMJX_OCR_PROVIDER`、`TMJX_OCR_KEY`、`TMJX_OCR_APP_ID`、`TMJX_OCR_ENDPOINT`），每次调用重新读取、无需重启。
- OCR 结果附在 `media[].ocr`（`text` / `latex`），渲染时直接展示；默认关闭，识别失败只记 warning，不影响读题；单次最多 12 张图。
- 新增 `lib/ocr.js`；模式指令补充“OCR 结果可参考，但公式仍以 `read_image` 复核为准”。

## 0.2.0 (2026-11-18)

- **扫描件**：`.docx` 里的图片（整页扫描、截图）抽取到 `<原文件名>.media/`，`tmjx_read_questions` 返回 `media` 路径与正文中的 `[图: image1.png]` 位置标记；模式指令要求逐张 `read_image` 看过后再转写作答。
- **直接读图片**：`sourcePath` 支持 `.png/.jpg/.jpeg/.webp/.bmp/.tif`，扫描件可直接作为题目输入；此时 `tmjx_write_analysis` 必须为每题提供 `stem`（和可选 `options`）来还原题干。
- **Word 公式**：解析 `m:oMath`（OMML），转成 `$...$` LaTeX 交给模型，支持分数、上下标、根式、括号、求和/积分、矩阵、重音等；无 LaTeX 输出时回退为纯文本。
- 输出文档里的公式转为可读纯文本（如 `x^(2)`、`(a)/(b)`），不再带 `$` 分隔符。
- 新增 `lib/xml.js`、`lib/omml.js`、`lib/media.js`；`tmjx_read_questions` 新增 `extractMedia` 参数与 `hasFormulas` 返回值。
- 不支持：EMF/WMF 矢量图直接识别（会提示先转 PNG）、扫描版 PDF 的自动分页渲染（需先转成图片或 Word）。

## 0.1.0 (2026-11-03)

首个版本。

- 「题目解析」agent preset（模式），新会话可选；
- `tmjx_read_questions`：读取 `.docx` / `.txt` / `.md` 题目，返回题号、题干、选项；
- `tmjx_write_analysis`：生成「<原题名>解析.docx」——答案速查表、逐题【答案】【解析】【知识点】【易错点】、知识点/易错点汇总；
- 零依赖：内置 zip 读写与 docx 解析/生成，样式对齐参考题库版式（黑体标题、楷体副标题、宋体正文、1.35 倍行距、首行缩进两字符、页码）；
- 缺题校验：未覆盖全部题号时报错并列出题号；
- 可在 dsh 插件管理器与插件市场（dshmarket）中管理。
