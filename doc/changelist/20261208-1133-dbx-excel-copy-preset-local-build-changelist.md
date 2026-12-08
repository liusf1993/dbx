# DBX 查询结果 Excel 复制预设及自用 ARM64 构建

## 变更
- 查询结果 Copy 菜单独立增加 Copy to Excel 与预设配置。预设绑定已执行查询的连接/命名空间、结果序号及有序输出列；首次配置、预览并成功复制后保存，后续同一布局直接使用。
- 仅在复制请求副本内清空用户明确配置的目标列，原查询及数据保持不变。由受限的用户模板生成同一行引用与 AND/OR 文本比较；其他数据通过既有后端安全保护与规范制表符分隔序列化，普通 TSV 默认行为不变。
- 校验列身份、规则、行列边界、持久化数据和异步会话。历史结果缺少执行 SQL 时不绑定未执行的编辑器文本。
- 独立自用构建分支复用 Intel macOS runner 的 ARM64 交叉构建参数，固定 push 提交并校验审核过的 desktop 子树；保持默认特性、只读权限、ad-hoc 签名、架构和产物校验，不生成 updater 或官方发布。

关键源码：`apps/desktop/src/components/grid/DataGridExcelCopyDialog.vue`、`DataGrid.vue`、`apps/desktop/src/composables/useDataGridExtractor.ts`、`apps/desktop/src/lib/dataGrid/spreadsheetCalculatedColumns.ts`、`spreadsheetCopyPresetStorage.ts`；构建配置：`.github/workflows/fork-local-macos-arm64.yml`。

## 审核和验证
- 固定基线 `b412b2197aaeba0dd4cf4960a1a4df278c12bb31`、审核暂存树 `3d80a0ffed47783ec7aa50b4be423b51daff0298`（19 个源码/测试/配置文件）、desktop 子树 `6b15b00f8266a567cd5ddd1147aeddf66618aaf7`、完整 patch SHA256 `78fcd72d64815e6aeadf79e8d10023d828ce1fbac0a903171fbdc77690ddc8c1`。
- Codex 正式审核 PASS；Claude Sonnet 5.5 真实独立静态审核 PASS，无未解决阻塞项（报告 SHA256 `ccf07872f0381367948ee50c5984c75aefaed5fbd5dc7028c16e8cf9d60c60db`）。审核前后 patch、manifest、19 个改动文件、12 个基线上下文以及暂存树一致。独立审核没有执行测试。
- 与上一版实际安装源码 `a52713f4bd6b6d42dd19ac78b7fccca92d62e144` 对比，无非 desktop 源码或指定构建工作流的意外变更。
- 20 套件 523 项测试、全量 Vue typecheck、lint（60 个既有告警）、格式、前端生产构建、工作流 YAML/bash 语法及 diff 检查通过。此前实际 WPS 合成 TSV 粘贴验证公式计算、普通公式样式文本保护及多行字段边界。
- 边界：精确查询和列布局变化需重配置；预设起始行须与粘贴位置一致；不可取回的截断字段、某些特殊行分隔字符和本地化公式语法仍有限制。Microsoft Excel 本体未验证。

## 交付状态
本提交用于个人 Fork 独立构建及本地安装，不修改官方 PR 分支，不发布官方版本。实际完整 native 构建和安装在本提交生成后执行，以实际 Actions 与安装验证记录为准。
