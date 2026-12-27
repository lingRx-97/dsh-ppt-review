# Changelog

本项目遵循语义化版本。

## [0.1.0] - 未发布

- 导入 PPT 复习助手基线源码（13 个源文件）。
- 稳定包名与面板 ID：`dsh-ppt-review` / `dsh-ppt-review-panel`。
- 资料目录优先使用 `config.storeDir`，未配置时回退到用户主目录下的 `DSH-PPT-Review`。
- 新增资料目录持久化设置与 `POST /store-dir` 切换接口（界面保存值 > `config.storeDir` > 默认目录，旧资料不迁移）。
- 新增 MIT LICENSE、package 发布元数据与 `.gitignore`。
- 界面与文档显示名改为「复习助手」（英文 Review Assistant），包名 `dsh-ppt-review` 与接口路径不变。
