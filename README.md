# Paper Deep Analysis Skill (`paper-deep-analysis`)

> **面向 AI 智能体的学术论文全文翻译、公式/图表级深度解析与出版级 Word（`.docx`）自动生成 Skill**
>
> An Agent Skill that turns single or batch academic PDF papers into structured, publication-grade Chinese **Full-Text Translation & Deep Analysis** Word (`.docx`) reports — featuring **300-DPI cropped architecture figures**, **100% native editable Word OMML equations**, and **strict automated quality verification**.

---

## ✨ 核心特性（Highlights）

* **标准化 6 阶段精读流水线（6-Phase SOP）**：打通「PDF 解析 → 视觉核验与 300-DPI 精准裁图 → 13 模块忠实译文与深度剖析 → 多论文并行子智能体编排 → 原生 OMML Word 编译 → 严格完整性终检」全链路。
* **Fast-RUA 13 模块双轨阅读架构**：将 **忠实原文翻译**（浅蓝底横幅）与 **硬核工程解析**（浅绿底横幅 + `关键结论` 框）视觉解耦，配套完整原文译表、ASCII 架构/脉络/流程图、4 条深度技术审视与 3 条可落地的课题实操启发。
* **100% Word 原生可编辑公式（Native OMML）**：自动将块级 `$$...$$` 与行内 `$...$` LaTeX 公式编译为 Microsoft Word / WPS 原生可编辑的 `m:oMath` / `m:oMathPara` 对象，内置常见 `mathml2omml` 易错宏清洗与货币符号防碰撞机制，强制 `--strict` 零失败门控。
* **解决 PDF 矢量组合图碎片化痛点**：内置 300-DPI PDF 归一化坐标裁剪工具（自动去白边 + 留白对齐），彻底替代传统 PDF 解析器拆碎的矢量图残片。
* **支持大规模多论文并行处理**：内置多论文子智能体分波次（4–5 篇/波）上下文隔离规范，避免长论文挤爆上下文导致漏译或幻觉。
* **实战验证**：已在 9 篇 2026 年机器人与灵巧操作前沿论文（合计 163 页）上全量跑通，累计输出 **24 幅 300-DPI 高清图（缺图 = 0）** 与 **1,917 个原生 Word OMML 公式（失败 = 0）**。

---

## 📁 目录结构（Directory Structure）

```text
paper-deep-analysis/
├── SKILL.md                                     # 智能体核心 SOP 指令（含 YAML frontmatter）
├── README.md                                    # 项目说明文档
├── LICENSE                                      # MIT 开源许可
├── scripts/
│   └── paper_docx_tool.py                       # 统一 PEP-723 `uv run` CLI 工具（裁图/编译/校验）
├── references/
│   ├── fastrua_template_spec.md                 # 13 模块 Markdown 骨架、视觉色板与裁图配置规范
│   └── workflow_lessons_and_pitfalls.md         # PDF 解析、OMML 公式、Windows PowerShell 与多论文并发避坑手册
└── examples/
    └── case_study_DexRemo/                      # IEEE T-RO 2026 (DexRemo) 端到端完整参考案例
        ├── CASE_STUDY_NOTES.md                  # 逐步拆解说明与复现命令
        ├── crop_spec_DexRemo.json               # 300-DPI 归一化裁剪配置示例
        ├── output_DexRemo_analysis.md           # 完整 13 模块 Markdown 源文（约 2.77 万汉字）
        ├── output_DexRemo_analysis.docx         # 成品 Word 文档（278 原生 OMML，3 幅 300-DPI 图）
        └── figures/                             # 3 幅 300-DPI 裁剪架构与硬件图
```

---

## 🚀 安装与启用（Installation）

将整个 `paper-deep-analysis/` 文件夹复制到对应 Agent CLI 的标准 Skill 发现目录即可自动生效：

| Agent 平台 | 全局安装路径（所有项目生效） | 工作区本地安装路径 |
| :--- | :--- | :--- |
| **Antigravity** | `~/.gemini/config/skills/paper-deep-analysis/` | `.agents/skills/paper-deep-analysis/` |
| **Claude Code** | `~/.claude/skills/paper-deep-analysis/` | `.claude/skills/paper-deep-analysis/` |
| **Codex** | `~/.agents/skills/paper-deep-analysis/` | `.agents/skills/paper-deep-analysis/` |
| **Gemini CLI** | `~/.gemini/skills/paper-deep-analysis/` | `.gemini/skills/paper-deep-analysis/` |

### 前置依赖（Prerequisites）
* [uv](https://docs.astral.sh/uv/)（用于通过 `uv run` 自动拉起脚本的 PEP-723 独立环境，无需手动 `pip install`）
* 推荐配合 Scientific Literature 插件中的 **`paper-processing`**（PDF 结构化分解）与 **`literature-search-arxiv` / `paper-finder`**（论文下载）使用。

---

## 🛠️ 内置 CLI 工具用法（`scripts/paper_docx_tool.py`）

```bash
# 1. 按 JSON 配置从 PDF 指定页面裁剪 300-DPI 高清完整架构图
uv run scripts/paper_docx_tool.py crop-figures \
  --spec examples/case_study_DexRemo/crop_spec_DexRemo.json \
  --output crop_manifest.json

# 2. 将 13 模块 Markdown 编译为 Fast-RUA 风格 Word (.docx)，严格模式确保 0 公式失败与 0 缺图
uv run scripts/paper_docx_tool.py compile-docx \
  --md examples/case_study_DexRemo/output_DexRemo_analysis.md \
  --fig-dir examples/case_study_DexRemo/figures \
  --output output.docx \
  --strict

# 3. 批量核验 .docx 文件 XML 完整性、原生 OMML 数量及是否存在未解析的 Markdown/LaTeX 残留
uv run scripts/paper_docx_tool.py verify-docx \
  --target output.docx \
  --output verify_report.json \
  --strict
```

---

## 📖 端到端参考案例（Reference Case Study）

仓库 `examples/case_study_DexRemo/` 完整收录了 **DexRemo** (*IEEE Transactions on Robotics, 2026*, [arXiv:2611.15981](https://arxiv.org/abs/2611.15981)) 的实战精读产出，可直接作为模板参考或一键复现测试：

* **原文体量**：20 页 IEEE T-RO 论文（含 29 个编号公式、10 张核心表、61 个原始碎片图像）
* **编译产出**：`output_DexRemo_analysis.docx`（3.93 MB，355 段落，50 个表格/公式/框图块）
* **严格校验结果**：`all_clean = true` · `embedded_images = 3`（300 DPI，`missing_img = 0`）· `native_omml = 278`（`fail = 0`）· `raw_bold = 0` · `raw_dollar = 0`

---

## 💬 典型使用提示词（Example Prompts）

安装后，直接向智能体发出类似指令即可触发：
> “使用 `paper-deep-analysis` skill，将 `D:/Papers/` 目录下的所有 PDF 论文逐篇做全文翻译与公式/图表级深度解析，并在同一目录输出同名 `.docx`，同时结合我的「灵巧手操作 + VLA」课题给出实操借鉴。”

---

## 📄 开源许可（License）

本 Skill 的指令文档与 Python 脚本采用 **MIT License** 开源（参考案例中引用的学术论文图表与内容版权归原论文作者及出版方所有，仅作学术研究与格式示范用途）。
