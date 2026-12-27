# dsh-ppt-review

PPT 复习助手：DSH 本地插件，把 PPT、Word（.docx）、Markdown、TXT 等复习资料转成自测问答与复习卡。
PPT Review Assistant: a local DSH plugin that turns PPT, Word (.docx), Markdown, and TXT study materials into review notes and self-test questions.

> 状态：公开草稿（v0.1.0 未发布），仍待审查。 / Status: public draft (v0.1.0 unreleased), pending review.

## 中文

### DSH 前提

- 需要可加载本地插件的 DeepSeek Harness（DSH），并在 DSH 中配置好可用的默认模型。
- 插件复用 DSH 当前默认模型，不需要在插件内填写 API Key。

### 安装

1. 打开 DSH 的「插件」页。
2. 点「添加插件」→「安装第三方插件」。
3. 输入 Git 地址 `https://github.com/lingRx-97/dsh-ppt-review`（或先克隆仓库后填本地目录），安装并启用 `dsh-ppt-review`。
4. 按提示刷新或重启 DSH，左侧栏会出现「PPT 复习助手」。

### 上传方式

- 在左侧栏打开「PPT 复习助手」，点「上传资料」，支持 `.ppt`、`.pptx`、`.docx`、`.md`、`.markdown`、`.txt`（扩展名不区分大小写），可一次选择多份。
- 原文件原样保存，同名文件不覆盖。
- 选择一份资料，点「生成复习提纲和自测题」；生成后可在「继续追问」里提问。
- 在列表勾选多份资料，点「合并总结所选（N 份）」生成综合复习笔记。

### 支持格式

| 格式 | 扩展名 | 抽取与展示 |
|---|---|---|
| PPT | `.ppt` / `.pptx` | 本地解析幻灯片与备注，显示页数与字数 |
| Word | `.docx` | 本地解析 OOXML 正文段落与表格文字，显示字数、不伪造页数 |
| 文本 | `.md` / `.markdown` / `.txt` | 按 UTF-8（含 BOM）/UTF-16（带 BOM）/GBK/GB18030 解码，显示字数 |

不支持 `.doc`（旧版二进制）、`.docm`（含宏）、PDF、图片、加密文档和宏文档。

### 资料存放位置

- 默认保存在当前用户主目录下的 `DSH-PPT-Review`（如 `~/DSH-PPT-Review`）；也可用插件配置 `storeDir` 或界面保存值覆盖，优先级：界面保存值 > `storeDir` > 默认用户目录。
- 在资料库底部点「更改资料目录」，输入或选择本机绝对路径并保存；旧目录文件不会自动删除、移动或复制，新目录暂时看不到，切回旧目录可恢复原文件、笔记和问答。
- 原始资料与 `.review-assistant/` 下的笔记、批次结果都保存在当前资料目录。

### 隐私声明

- 原文件、抽取文字、生成的笔记与问答记录只保存在本机资料目录。
- 生成复习笔记、合并总结或继续追问时，选中资料的抽取文字和你的问题会发送给 DSH 当前默认模型提供方。
- 插件不收集遥测，不向其他服务上传文件。

### 已知限制

- 不支持 `.doc`（旧版二进制）、`.docm`（含宏）、PDF、图片、加密文档和宏文档；纯图片/扫描版或加密 PPT/PPTX/DOCX 无法抽取文字。
- Markdown/TXT 按纯文本解码，支持 UTF-8（含 BOM）、UTF-16LE/BE（带 BOM）、GBK/GB18030；编码无法识别、含非法字节或内容为空时会明确报错，不会把乱码送给模型。
- DOCX 只抽取正文段落与表格文字，不读取页眉页脚、批注、嵌入对象和外链；加密包、损坏/截断包、旧版 `.doc` 改名和伪装后缀会被明确拒绝。
- 超长资料会按预算节选（PPT 按页保留开头），可能不是全文。
- 首版仅支持 DSH 插件形态；模型输出可能有误，请自行核对。
- 取消或断连时，本次未完成的结果不会保存。

### 许可与仓库

- MIT License，详见 `LICENSE`。
- 仓库：https://github.com/lingRx-97/dsh-ppt-review

## English

### Prerequisites

- DeepSeek Harness (DSH) with local plugin support, plus a working default model configured in DSH.
- The plugin reuses DSH's current default model and does not ask for an API key.

### Install

1. Open DSH → Plugins.
2. Choose Add plugin → Install third-party plugin.
3. Enter the Git URL `https://github.com/lingRx-97/dsh-ppt-review` (or a local clone directory), then install and enable `dsh-ppt-review`.
4. Reload or restart DSH; open PPT Review Assistant in the left sidebar.

### Usage

- Open PPT Review Assistant in the left sidebar and click Upload materials (multiple files allowed); `.ppt`, `.pptx`, `.docx`, `.md`, `.markdown`, and `.txt` are supported (case-insensitive extensions).
- Originals are stored unchanged; existing files with the same name are not overwritten.
- Select a material → Generate review outline and self-test questions; then use Follow-up to ask questions.
- Select multiple materials in the list → Combine selected (N) to create a combined review note.

### Supported formats

| Format | Extensions | Extraction & display |
|---|---|---|
| Slides | `.ppt` / `.pptx` | Local slide and notes parsing; shows page and character counts |
| Word | `.docx` | Local OOXML body paragraphs and tables; shows characters, no fake page count |
| Text | `.md` / `.markdown` / `.txt` | Decoded as UTF-8 (with BOM), UTF-16 (with BOM), or GBK/GB18030; shows characters |

`.doc` (legacy binary), `.docm` (macro-enabled), PDF, images, encrypted documents, and macro documents are not supported.

### Storage

- Default location: `DSH-PPT-Review` under the current user's home directory (e.g. `~/DSH-PPT-Review`); override with the `storeDir` option or the saved UI setting (priority: saved UI setting > `storeDir` > default).
- At the bottom of the library, click Change store folder, enter or choose an absolute local path, and save; files in the old folder are not deleted, moved, or copied automatically and can be restored by switching back.
- Originals and notes/batch results under `.review-assistant/` stay in the current store folder.

### Privacy

- Originals, extracted text, notes, and Q&A records stay in the local store.
- Extracted text from selected materials and your questions are sent to the currently configured default DSH model provider when generating, combining, or asking.
- No telemetry; no uploads to other services.

### Known limitations

- `.doc` (legacy binary), `.docm` (macro-enabled), PDF, images, encrypted documents, and macro documents are not supported; scanned/image-only or encrypted PPT/PPTX/DOCX files cannot be text-extracted.
- Markdown/TXT are decoded as plain text: UTF-8 (with BOM), UTF-16LE/BE (with BOM), and GBK/GB18030 are supported; undecodable bytes, illegal byte sequences, or empty content fail with a clear error instead of sending garbled text to the model.
- DOCX extracts only body paragraphs and table text (no headers/footers, comments, embedded objects, or external links); encrypted packages, broken/truncated packages, renamed legacy `.doc` files, and spoofed extensions are rejected explicitly.
- Long materials are excerpted within the budget and may not be complete.
- First release is DSH-plugin-only; model output can be wrong, so verify it yourself.
- Cancelled or disconnected runs are not saved.

### License & repository

- MIT License — see `LICENSE`.
- Repository: https://github.com/lingRx-97/dsh-ppt-review
