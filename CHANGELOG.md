# Changelog

本项目遵循语义化版本。

## [0.1.0] - 未发布

- 导入 PPT 复习助手基线源码（13 个源文件）。
- 稳定包名与面板 ID：`dsh-ppt-review` / `dsh-ppt-review-panel`。
- 资料目录优先使用 `config.storeDir`，未配置时回退到用户主目录下的 `DSH-PPT-Review`。
- 新增资料目录持久化设置与 `POST /store-dir` 切换接口（界面保存值 > `config.storeDir` > 默认目录，旧资料不迁移）。
- 资料库底部新增「当前资料目录」回显与「更改资料目录」入口：可输入或选择本机绝对路径，保存后调用后端切换接口并刷新列表；旧资料不自动迁移，切回可恢复。
- 新增支持 `.docx` 资料（扩展名不区分大小写）：统一支持类型清单加入 `.docx`，上传白名单、目录过滤、抽取分派与前端 accept/提示保持一致；按 OOXML 校验 ZIP 内 `[Content_Types].xml` 与 `word/document.xml`，按序解析正文段落与表格文字（`method=docx`、不伪造页数、按字数显示），拒绝 `.doc`/`.docm`/损坏/截断/加密/OLE 改名/伪装后缀；收紧 ZIP 条目数与单部件上限；`pptx + docx + md` 等混选可一次生成综合笔记。
- 新增支持 `.md` / `.markdown` / `.txt` 资料（扩展名不区分大小写）：统一支持类型清单 `lib/formats.js`，上传白名单、目录过滤、抽取分派与前端 accept/提示保持一致；纯文本按 UTF-8（含 BOM）/UTF-16（带 BOM）/GBK/GB18030 解码，非法字节或空内容明确失败；不伪造页数，提示词与界面文案改为中性口径，`.doc`/`.docx`/PDF/图片/加密文档明确不支持。
- 新增 MIT LICENSE、package 发布元数据与 `.gitignore`。
