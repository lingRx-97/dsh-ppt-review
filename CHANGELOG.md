# Changelog

本项目遵循语义化版本。

## [0.1.0] - 未发布

- 导入 PPT 复习助手基线源码（13 个源文件）。
- 稳定包名与面板 ID：`dsh-ppt-review` / `dsh-ppt-review-panel`。
- 资料目录优先使用 `config.storeDir`，未配置时回退到用户主目录下的 `DSH-PPT-Review`。
- 新增资料目录持久化设置与 `POST /store-dir` 切换接口（界面保存值 > `config.storeDir` > 默认目录，旧资料不迁移）。
- 资料库底部新增「当前资料目录」回显与「更改资料目录」入口：可输入或选择本机绝对路径，保存后调用后端切换接口并刷新列表；旧资料不自动迁移，切回可恢复。
- 新增 MIT LICENSE、package 发布元数据与 `.gitignore`。
