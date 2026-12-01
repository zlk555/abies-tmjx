# dsh-tmjx · 题目解析模式

把一份题目解出来，整理成配套的 Word 解析册：**答案速查表 + 逐题解析 + 知识点 + 易错点**。同一份题目还能导出**不带答案的原题卷**（打印练习、二刷），或对**某一道题**单独写一份详解。

版式对齐本机已有的参考样式（`题目.docx` → `题目及答案.docx`）：黑体标题、楷体副标题、宋体正文（1.35 倍行距、首行缩进两字符）、黑体一级标题、带框线答案表；正确选项在题目中加粗。

## 扫描件与公式（0.2.0）

- **扫描件 / 图片题**：`tmjx_read_questions` 会把 `.docx` 里的图片抽到 `<原文件名>.media/`，并在正文里标出 `[图: image1.png]` 的位置，返回 `media` 列表。模式指令要求模型逐张 `read_image` 看图，把题干、选项、公式转写出来再作答。
- **直接传图片**：`.png/.jpg/.jpeg/.webp/.bmp/.tif` 可以直接作为题目文件；`tmjx_write_analysis` 时每题要带 `stem`（题干）和可选的 `options`，因为图片没有文字可解析。
- **Word 公式**：文档里的 OMML 公式自动转成 `$...$` LaTeX（分数、上下标、根式、括号、求和/积分、矩阵等），模型可直接读；生成解析册时会转成 `x^(2)`、`(a)/(b)` 这样的可读文本。
- **限制**：EMF/WMF 矢量图会提示先转 PNG；扫描版 PDF 暂不自动分页渲染，请先转成图片或 Word 再喂给插件。

### OCR 兜底（可选）

视觉直读是默认路线；扫描件太糊、或模型没有视觉能力时，可开启 OCR。配置即时生效（每次调用重新读取），无需重启：

```jsonc
// ~/.dsh/tmjx-ocr.json
{
  "provider": "mathpix",   // mathpix | simpletex | custom
  "apiKey": "你的 key",
  "appId": "mathpix 的 app_id（仅 mathpix 需要）",
  "endpoint": "https://你的端点（仅 custom 需要）"
}
```

也可用环境变量：`TMJX_OCR_PROVIDER`、`TMJX_OCR_KEY`、`TMJX_OCR_APP_ID`、`TMJX_OCR_ENDPOINT`（配置文件优先）。

- `mathpix`：POST `https://api.mathpix.com/v3/text`，返回文字 + LaTeX；
- `simpletex`：POST `https://server.simpletex.cn/api/latex_ocr`（token 头 + multipart）；
- `custom`：POST 你的 `endpoint`，JSON `{filename, mime, imageBase64}`，返回 `{text}` 或 `{latex}`。

OCR 结果附在 `media[].ocr` 里（`text` / `latex`）；识别失败只记 warning、不影响读题；单次最多处理 12 张图。

## 原题卷与单题详解（0.4.0）

解析册之外，模式还提供两个产出。

### 导出不带答案的原题（`tmjx_export_questions`）

- 输入原题目或已生成的解析稿都可以。从解析稿导出时会自动识别「逐题解析」区，剥离【答案】【解析】【知识点】【易错点】，并截断文末「参考答案」区。
- `numbers` 只导出指定题号（如 `[3, 5, 8]`）；`answerLines: true` 给每题加一行答题横线，适合直接打印。
- 默认输出 `<原文件名>原题.docx`；筛选题号时为 `<原文件名>第2、3题原题.docx`。
- 图片/扫描件没有文字可剥离，需用 `questions` 传入转写好的 `no / stem / options`；正文里的图片以「［图：文件名］」占位（Word 里不嵌图）。

### 单题详解（`tmjx_explain_question`）

- 传 `no` 指定题号，题干与答案优先从原题（或解析稿里的【答案】）继承；扫描件用 `stem` / `options` 提供。
- 内容分节：题目 → 审题与思路 → 详细解答 → 参考答案 → 知识点 → 易错点 → 变式训练（可选）→ 方法小结（可选）。
- 默认输出 `<原文件名>第N题详解.docx`。

## 自然语言用法（0.5.0）

选「题目解析」模式后，直接用日常说法提要求，不用点名工具，也不用记参数：

- “看下这份题” → 读题（扫描件会先逐张看图）；
- “出解析 / 做一遍 / 整理成 Word” → 生成 `<原名>解析.docx`；
- “出白卷 / 空白卷 / 不带答案 / 打印练习 / 二刷 / 把答案去掉” → 导出 `<原名>原题.docx`；
- “第 3 题讲讲 / 这题展开说 / 为什么选 C / 这题我不会” → 生成第 3 题详解；
- “只要第 3、5 题”“3 到 5 题” → 只导出/只讲这几题（工具接受 `[3,5]`、“第3、5题”“3-5”等写法）；
- “留答题横线” → 每题加一行答题横线；
- “顺便来个变式 / 举一反三” → 详解里带变式训练。

一句话里有多件事（“先出解析，再给我一份空白卷，第 3 题单独讲讲”）会按顺序全部做完。只说“那道题”而不给题号时，工具会按题干关键词找题（`question: "甲烷那道题"`），匹配到多题会把候选题号列给你选，不硬猜。

## 公式与配图（0.6.0）

- **公式**：题目里的 `$x^{2}$`、`$\frac{a}{b}$`、`$\sqrt{x}$` 等会排成 Word 原生公式（分数、根式、上下标、常见符号）；超出支持范围的写法自动回退成纯文本。读 Word 时 OMML 公式会转回 `$...$`，读写往返不丢。
- **读图**：`.docx` 里的图片抽到 `<原名>.media/` 供模型 `read_image`；写解析册 / 原题卷 / 详解时，题干里的 `[图: image1.png]` 会替换成真实图片嵌入。
- **配图**：`tmjx_make_figure` 用图元现画简单示意图（几何图、函数曲线、流程图、柱状图），零依赖生成 PNG；确认后可在写文档时用 `figures[].image` 引用，或直接 `figures[].draw` 现场画，`caption` 生成居中图注。
- 画布上的文字标注只支持 ASCII；中文说明请写进 `caption`。

## 安装

### 从 GitHub Release 安装（推荐，大陆网络稳定）

每个 tag 都会由 `.github/workflows/release.yml` 自动打包并挂到 Release：

```bash
dsh plugin --profile <profile> add \
  https://github.com/zlk555/dsh-tmjx/releases/latest/download/dsh-tmjx.tgz
```

或让 agent 调用：

```text
plugin_manager { action: "install_bundle",
  target: "https://github.com/zlk555/dsh-tmjx/releases/latest/download/dsh-tmjx.tgz" }
```

### 从源码目录安装（开发用）

1. 侧边栏「插件」→ 添加 → 选择本目录；
2. 或 `plugin_manager { action: "install_bundle", target: "<本目录绝对路径>" }`。

安装后无需重启：新会话的「模式」控件里出现 **题目解析**。

### 从 npm 安装

```bash
dsh plugin --profile <profile> add dsh-tmjx --registry=https://registry.npmmirror.com
```

## 发布

1. 改版本号（`package.json` + `CHANGELOG.md`）；
2. 打 tag 并推送：

```bash
git tag v0.3.0 && git push origin v0.3.0
```

3. Actions 会跑契约自检与回归测试、`pnpm pack`，并把 `dsh-tmjx-<version>.tgz` 与固定名字 `dsh-tmjx.tgz` 作为 Release 附件；
4. 想同步上架插件市场，按 dsh-market 文档向 [awesome-dsh-plugin](https://github.com/awesome-dsh-plugin/awesome-dsh-plugin) 提 PR；
5. 需要发 npm 时：`pnpm publish --access public`（先完成 npm 注册与 2FA）。


## 使用

新建会话 → 模式选 **题目解析** → 把题目文件路径（或题干原文）交给它。它会：

1. `tmjx_read_questions` 读取题目，核对题号、题干、选项；
2. 逐题求解（选择题说明对错因，其他题型给完整步骤）；
3. `tmjx_write_analysis` 生成 `<原题名>解析.docx`，与原题目放在同一目录。
4. 需要空白卷或单题详解时，再调用 `tmjx_export_questions` / `tmjx_explain_question`（见上一节）。

输出结构：

| 章节 | 内容 |
| --- | --- |
| 一、答案速查 | 题号/答案 四列表格，顺序与原文一致 |
| 二、逐题解析与知识点 | 题干 + 选项（正确项加粗）+【答案】【解析】【知识点】【易错点】 |
| 三、知识点汇总 | 去重后按题号归并的知识点清单 |
| 四、易错点汇总 | 去重后按题号归并的易错点清单 |
| 五、生成提示 | 仅在解析时发现题号重复/缺题时出现 |

## 工具

| 工具 | 作用 |
| --- | --- |
| `tmjx_read_questions` | 读 `.docx` / `.txt` / `.md`，返回题号、题干、选项；源文件带【答案】时一并返回 |
| `tmjx_write_analysis` | 按原题目重建题干与选项，写入答案、解析、知识点、易错点；`$...$` 排成原生公式，`figures` 可配图；缺题会报错并列出题号（可用 `allowIncomplete: true` 出缺省版） |
| `tmjx_export_questions` | 导出不带答案的原题卷：剥离解析稿里的答案/解析/总结，支持选题目号与答题横线，保留原题图片与公式 |
| `tmjx_explain_question` | 为指定题号（或题干关键词）生成单题详解：思路、分步解答、答案、知识点、易错点、变式、配图与方法小结 |
| `tmjx_make_figure` | 用图元现画简单示意图并存成 PNG（先预览，再嵌入文档） |

## 在插件市场 / 插件管理器里管理

本包声明了 `dsh.bundle.patch`，安装后进入 profile 的 bundle 清单：

- **插件市场（dshmarket）**：出现在「已安装」里，可分组、备注、更新检查、两步确认卸载；开关热禁用时市场会往 profile 的 `cordis.patch.yml` 写入 `- id: preset-tmjx` + `disabled: true`，重启后仍保持；
- **官方插件管理器**：`plugin_manager` 的 `list_bundles` / `list_plugins` 可见，可启停。

## 限制

- 图片：原题抽出的 PNG/JPEG/GIF 会嵌入；EMF/WMF 等 Word 特殊格式仍以「［图：文件名］」占位；
- 公式：支持常见结构，超纲写法回退纯文本；答案速查表里的公式保持纯文本以保证表格对齐；
- 配图画布只支持 ASCII 标注，中文图注请写 `caption`；生成的是示意图，不是照片或复杂工程图；
- 文字版题目按「1．」「2．」题号切分；扫描件、图片题需要视觉模型先转写（或 OCR 兜底）再交给工具。

## 目录

```
dsh-tmjx/
├── package.json          # 包声明 + dsh.bundle.patch
├── cordis.patch.yml      # 插入 preset-tmjx（模式）行
├── icon.svg              # 插件图标
└── lib/
    ├── index.js          # 插件入口：五个工具 + 模式指令
    ├── questions.js      # 题目/选项/答案解析
    ├── analysis.js       # 合并作答、组装解析册章节块
    ├── sheet.js          # 剥离答案、组装原题卷
    ├── detail.js         # 组装单题详解
    ├── figure.js         # 零依赖图元光栅化 → PNG
    ├── omml-write.js     # LaTeX → Word 原生公式（OMML）
    ├── docx-read.js      # 读 .docx 段落
    ├── docx-write.js     # 生成 .docx（样式/表格/页码/公式/图片）
    └── zip.js            # 零依赖 zip 读写
```

## License

MIT
