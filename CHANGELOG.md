# Changelog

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
