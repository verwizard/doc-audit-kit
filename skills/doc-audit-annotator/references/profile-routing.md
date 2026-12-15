# 多文体审校 Profile 路由与热插拔规范

本插件将“通用审校引擎”与“领域评审知识库”彻底解耦。审校开始前，按文档类型选择对应的 Profile 读取：

## 当前内置 Profile 路由表

| 文档类型特征 | 对应 Profile 文件 | 典型适用场景 |
| :--- | :--- | :--- |
| 科技部/基金委/省市科技厅项目申报书、任务书、课题实施方案 | [profiles/grant-proposal.md](./profiles/grant-proposal.md)（含附件时必配读 [profiles/grant-proposal-attachments.md](./profiles/grant-proposal-attachments.md)） | 国家科技重大专项、国家重点研发计划（含重大示范验证类）、国自然、省部级重点项目（46 条正文红线 + 38 条附件/财务/法务/检测验真红线 = 84 条） |
| 其余正式文档（招投标书、可研报告、规划方案、学术论文、汇报材料等） | [profiles/general-formal.md](./profiles/general-formal.md) | 通用政企/学术正式文本审校兜底基线 |

## 如何热插拔新文体 Profile（零代码改动）

当你需要深度覆盖新文体（例如 `bidding-doc.md` 招投标书、`feasibility-report.md` 可研报告、`academic-paper.md` 学术论文）时：
1. 在 `references/profiles/` 下新建 `<profile-name>.md`，按统一结构编写：
   - 形式审查与一票否决红线（对应 `CRITICAL`）
   - 逻辑一致性与工程/业务高危核查项（对应 `HIGH`）
   - 排版、引用与措辞提示项（对应 `INFO`）
   - 预留 `<!-- DEEP_RESEARCH_SLOT_START -->` ... `<!-- DEEP_RESEARCH_SLOT_END -->` 区块用于后续政策/行业标准调研热更新
2. 在本文件的路由表中追加一行映射即可生效，无需修改任何 Python/Node 脚本。
