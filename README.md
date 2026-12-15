# 正式文档审校与无损标黄旁注套件（`doc-audit-kit` v2.1）

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](./LICENSE)
[![Version](https://img.shields.io/badge/Version-2.1.0-blue.svg)](./CHANGELOG.md)

一套面向**国家级/省部级科技项目申报书、招投标书、可研报告、学术论文**等正式文档的 **Antigravity Plugin + 独立 CLI 核心引擎**。严格遵循**“只审不改、绝不覆写原文件、隐私全链路脱敏、正文零污染”**原则，支持 **PDF 与 Word (`.docx`) 双向无损标黄旁注/批注**。

<p align="center">
  <img src="./assets/demo-preview.png" alt="doc-audit-kit 标黄与分级右侧旁注效果演示（纯虚构合成样本）" width="880" />
</p>
<p align="center"><sub>▲ 由全合成虚构样例渲染的标黄与分级右侧旁注效果（红=致命 / 橙=高危 / 灰=提示），无任何真实业务数据</sub></p>

---

## 核心能力矩阵

| 模块 | 核心脚本 / 组件 | 核心特性 |
| :--- | :--- | :--- |
| **AI 残留硬扫描** | `scan-ai-residue.mjs` + `ai-residue-rules.json` | 零 npm 依赖，支持 `.pdf / .docx / .md / .txt / .tex / .rst / .html`；自动剔除 Word `<w:del>` 修订删除草稿、支持 PDF 跨页接缝扫描、跨规则去重、裸 Markdown（`R07`）与零宽字符（`W05`）拦截、`--profile` 过滤及 `--findings-out` 一键直出 |
| **确定性交叉核验** | `audit_crosscheck.py` | 同时支持 `.pdf`（表格结构化抽取）与 `.docx`：覆盖 17 项确定性核验规则（团队身份证校验位与查重、年龄与 2026 弹性退休、职称结构、人月上限、预算算术与配套比、法人/课题号跨章一致、国标/专利格式，以及非货币自筹、无偿志愿聘任、非法人公章与委托送检免责拦截）；**身份证号全链路强制脱敏**，默认仅导出高置信硬冲突进标黄层 |
| **PDF 体检与扫描件加速** | `pdf_inspect.py` | 自动跳过目录页（TOC）、精准绑定模板字数限制、输出总字数与估算纯正文字数、提取课题索引与非二维码大图；内置 `--render-scanned-sheets`（3×3 带红底页码接触表拼图）与 `--render-pages` 高清单页切片 |
| **PDF 无损标黄旁注** | `pdf_annotate.py` | 连续字符流精准匹配（支持中文折行与**跨页断句双向高亮**）、旋转页与非零原点兼容、基于真实字宽折行的**三级自适应防溢出排版**、宽表格柔化引导线、避让二维码的 `page_banner` 徽章、缺失字形净化（杜绝 `□` 豆腐块）、代码层硬禁覆写原文件 |
| **Word `.docx` 无损闭环** | `docx_inspect.py` + `docx_annotate.py` | 零 Office/LibreOffice 依赖的纯 ZIP+XML 无损引擎：排查未接受修订与遗留批注；跨 `<w:r>` 精准切分并保留原 `<w:rPr>` 格式，写入原生黄色高亮 + MS Word/WPS 双兼容批注气泡（`word/comments.xml`，兼容既有批注），内置 `python-docx` 往返自检 |
| **同源清单与知识库** | `render_report.py` + `references/profiles/` | 基于同一份 `findings.json`（Schema v1.1 / Draft-07）生成 Markdown 问题对照表；内置 2023–2026《国家级科技项目申报书红队知识库》共 **84 条权威红线**（正文 46 条 `F/C/E/A` + 附件财务/自筹/法务/检测验真 38 条 `FIN/FUND/LEGAL/TEST` + 8 大官方公开验真入口与自筹证明效力矩阵），支持热插拔新文体 Profile |
| **独立审校子代理** | `agents/doc-auditor.md` | 专职承接 50–300 页长文档端到端审校，在独立上下文中完成体检、拼图目视与出图，不授予 `edit_file` 权限，避免撑爆主对话窗口 |

---

## 环境依赖

- **Node.js 18+**（`scan-ai-residue.mjs` 零 npm 依赖，开箱即用）
- **Python 3.8+** 及以下轻量依赖：
  ```bash
  pip install pymupdf python-docx pillow jsonschema
  ```

---

## Antigravity 插件安装与开发同步

### 方式一：安装至 Antigravity 全局插件目录
将本仓库克隆至本地后，使用内置同步工具镜像安装到 `~/.gemini/config/plugins/doc-audit-kit`（自动校验 `ZERO_LEAKS` 与逐文件 SHA-256 一致性）：

```bash
git clone https://github.com/verwizard/doc-audit-kit.git
cd doc-audit-kit
python tools/sync_plugin.py --clean
```

安装完成后，Antigravity 会自动发现并加载 `doc-audit-kit` 插件（含 `doc-audit-annotator` Skill、`doc-auditor` 子代理及常驻防御规范 `rules/AGENTS.md`）。

### 方式二：运行内置 9 组全合成自动化回归测试
```bash
python tests/run_tests.py
```

---

## 独立 CLI 快速用法

所有核心脚本位于 `skills/doc-audit-annotator/scripts/`，脱离 Antigravity 亦可独立运行：

### 1. PDF 审校与标黄旁注工作流
```bash
# (1) PDF 结构体检 + 纯扫描附件 3x3 接触表拼图
python skills/doc-audit-annotator/scripts/pdf_inspect.py "申报书.pdf" --summary --render-scanned-sheets "./scanned_sheets"

# (2) 硬扫描并一键导出标准 findings.json (v1.1)
node skills/doc-audit-annotator/scripts/scan-ai-residue.mjs "申报书.pdf" --strict --profile grant-proposal --findings-out hard-findings.json

# (3) 确定性交叉核验（团队/预算/法人/课题/标准号，身份证全程脱敏）
python skills/doc-audit-annotator/scripts/audit_crosscheck.py "申报书.pdf" --ref-year 2026 --min-match-ratio 3.0 --findings-out xc-findings.json

# (4) 依据 findings.json 渲染无损标黄旁注版 PDF 与核验预览图（支持 default / highlight-only / severity-color）
python skills/doc-audit-annotator/scripts/pdf_annotate.py "申报书.pdf" "申报书_标黄旁注版.pdf" --findings findings.json --style default --render-previews ./previews

# (5) 生成同源 Markdown 审校问题清单
python skills/doc-audit-annotator/scripts/render_report.py --findings findings.json --output audit-checklist.md
```

### 2. Word (`.docx`) 无损标黄与原生批注工作流
```bash
# (1) Word 结构体检（净字数、未接受修订、遗留批注与嵌入大图）
python skills/doc-audit-annotator/scripts/docx_inspect.py "申报书.docx" --summary

# (2) 硬扫描（自动忽略 Word 修订删除草稿）并一键直通 Word 原生标黄批注
node skills/doc-audit-annotator/scripts/scan-ai-residue.mjs "申报书.docx" --strict --profile grant-proposal --findings-out docx-findings.json
python skills/doc-audit-annotator/scripts/docx_annotate.py "申报书.docx" "申报书_标黄批注版.docx" --findings docx-findings.json --style default
```

---

## 扩展与热更新

- **热更新政策与红线**：将最新政策/实务调研按表格合入 `skills/doc-audit-annotator/references/profiles/grant-proposal.md` 中的 `DEEP_RESEARCH_SLOT` 区块即可零代码生效。
- **新增文体 Profile**：在 `skills/doc-audit-annotator/references/profiles/` 下新增 `<profile>.md` 并在 `profile-routing.md` 中登记即可。

## License

[MIT](./LICENSE) © 2026 verwizard
