# Fast-RUA 13-Part Paper Analysis Blueprint & Formatting Specification

This reference defines the exact Markdown syntax and 13-section architecture compiled by `scripts/paper_docx_tool.py compile-docx` into publication-grade Word (`.docx`) documents matching `FAST-RUAPost-Training a Real-Time Robot.docx`.

---

## 1. Visual Theme Mapping (Markdown -> Word Style)

| Markdown Pattern | Rendered Word Style | Visual Purpose |
| :--- | :--- | :--- |
| `# 论文全文翻译与详细解析：<Short> — <中文译题>` | `17.5 pt` Deep Navy (`#1B365D`) bold + thick bottom border | Document Title |
| `## <Section Title>` | `Heading 1`, `13.5 pt` Deep Navy (`#1B365D`) + subtle bottom rule | 13 Major Sections |
| `### <Subsection Title>` | `Heading 2`, `11.5 pt` Steel Blue (`#2B5B84`) | Method / Experiment Subsections |
| `#### 原文翻译` | `Heading 3`, `#2B5B84` text on `#EFF6FF` shaded banner + left accent bar | Faithful Translation Track |
| `#### 解析` | `Heading 3`, `#0F766E` teal text on `#ECFDF5` shaded banner + left accent bar | Expert Analysis Track |
| `![Fig X](filename.png)` | Centered 300-DPI image (auto-fit max `6.35 in × 4.75 in`, `keep_with_next`) | Embedded Paper Figures |
| `图 X（原文图注译文）：...` | `#EEF4FA` shaded caption box (`9.4 pt`) | Translated Figure Caption |
| `关键结论：...` | `#ECFDF5` mint box + `#0F766E` left bar (`9.8 pt`, bold prefix) | Section Takeaway Callout |
| `$$ ... \tag{Eq. X} $$` | Borderless `#F8FAFC` 2-col table: centered native Word OMML (`m:oMathPara`) + right-aligned tag | Display Equations |
| `$...$` | Native Word inline OMML (`m:oMath`, Cambria Math font) | Inline Symbols & Metrics |
| ` ``` ... ``` ` | `#F8FAFC` box + `#2B5B84` left bar (`8.4 pt` Consolas + 微软雅黑, tight line spacing `1.08`) | ASCII Architecture / Tree / Flowchart |
| `| Col 1 | Col 2 |` | `#1B365D` white-bold header (`tblHeader`), `#F8FAFC` zebra rows (`cantSplit`), auto font sizing | Original & Synthesis Tables |

---

## 2. Exact 13-Part Markdown Skeleton

```markdown
# 论文全文翻译与详细解析：<ShortName> — <简明中文译题>

## 论文基本信息

| 项目 | 详细信息 |
| :--- | :--- |
| 英文标题 | <Exact verbatim English title> |
| 中文译题 | <Accurate Chinese title> |
| 作者 | <All authors with equal-contribution * / corresponding marks> |
| 所属机构 | <Exact institutional affiliations> |
| 发布时间与编号 | <Submission/publication date, Venue, arXiv ID / DOI> |
| 论文字数与页数 | <Total pages, main vs. appendix breakdown, figure & table counts> |
| 官方与开源链接 | <arXiv/DOI URL, Project page, GitHub URL (or "论文未公开")> |
| 论文类型 | <e.g., 硬件平台创新 + 接触密集操作实证 / 算法框架 + 真机 RL 验证> |
| 关键词 | <5–8 bilingual English/Chinese core technical keywords> |

## 摘要

#### 原文翻译
<Complete, faithful sentence-by-sentence Chinese translation of the full Abstract.>

![Fig 1](<overview_figure.png>)

图 1（原文图注译文）：<Complete translated caption of the overview figure.>

#### 解析
- **核心问题**：<Root bottleneck in the field addressed by this paper>
- **解决方案**：<High-level summary of the proposed architecture/method>
- **关键创新**：
  1. <Innovation 1 with concrete mechanism & quantitative gain>
  2. <Innovation 2 ...>
  3. <Innovation 3 ...>
- **验证方式**：<Simulators, physical robot hardware, trial counts, baselines>
- **研究意义**：<Why this work shifts the paradigm>

关键结论：<One crisp, high-density takeaway sentence synthesizing the paper's core insight.>

## 一、引言（1. Introduction）

#### 原文翻译
<Faithful paragraph-by-paragraph Chinese translation of the full Introduction + bullet contributions.>

#### 解析
```text
<ASCII pain-point & breakthrough diagram contrasting prior methods vs. this paper>
```
<Deep engineering commentary on problem framing and hidden assumptions.>

关键结论：<One crisp takeaway sentence.>

## 二、相关工作（2. Related Works）
*(Note: If the paper integrates related work inside Section I without a standalone section, state that explicitly and organize the cited literature into a clean comparative positioning table without inventing nonexistent sections.)*

### 2.1 <Subsection Title>
#### 原文翻译
<Faithful translation>
#### 解析
| 技术路线 | 代表工作 | 优势 | 核心短板 | 与本文差异 |
| :--- | :--- | :--- | :--- | :--- |
| ... | ... | ... | ... | ... |

关键结论：<One crisp takeaway sentence.>

## 三、方法（3. Method）

### 3.1 <Method / Hardware Subsection>
#### 原文翻译
<Faithful translation including EVERY numbered/core equation verbatim:>

$$<LaTeX equation> \tag{Eq. 1}$$

![Fig 2](<architecture_figure.png>)

图 2（原文图注译文）：<Complete translated caption.>

#### 解析
```text
<ASCII architecture / data-flow diagram>
```
<Variable definitions, physical meaning, design trade-offs, and implementation details.>

关键结论：<One crisp takeaway sentence.>

## 四、实验（4. Experiments）

### 4.1 <Experiment / Ablation / Real-World Subsection>
#### 原文翻译
<Faithful translation including ALL exact original tables:>

#### 表 1（原文完整译表）：<Table Title>
| ... | ... |
| :--- | :---: |
| ... | **<Exact best number>** |

#### 解析
<Mechanistic analysis of why numbers behave this way, counter-intuitive ablations, and failure modes.>

关键结论：<One crisp takeaway sentence.>

## 五、结论、局限性与未来工作（5. Conclusion & Limitations）

#### 原文翻译
<Faithful translation of Conclusion & Limitations.>

#### 解析
<Synthesis of what is solved vs. what remains open.>

关键结论：<One crisp takeaway sentence.>

## 核心贡献与创新点总结

| 贡献维度 | 核心创新内容 | 相对既有范式的突破 |
| :--- | :--- | :--- |
| ... | ... | ... |

## 技术发展脉络图

```text
<ASCII tree showing prior branches -> this paper -> future convergence direction>
```

## 整体实验流程与关键结果汇总

### 实验验证全链路流程图
```text
<ASCII vertical pipeline from data/hardware -> training -> ablations -> real-world deployment>
```

### 核心实验数据总汇总表
| 实验类别 | 评估基准 / 指标 | 核心定量对比结果 | 来源位置 |
| :--- | :--- | :--- | :--- |
| ... | ... | ... | ... |

## 不足与未来改进方向

### 1. 原论文坦承的局限与领域视角深度审视
1. **<Critique 1>**：...
2. **<Critique 2>**：...
3. **<Critique 3>**：...
4. **<Critique 4>**：...

### 2. 对「<用户当前研究课题>」的 3 条实操借鉴启发
1. **<Actionable Recommendation 1>**（含架构/接口/伪代码级建议）
2. **<Actionable Recommendation 2>**
3. **<Actionable Recommendation 3>**

## 参考文献概览与关键研究团队

| 研究主题簇 | 代表文献（按原论文真实引文） | 核心团队与学术脉络 |
| :--- | :--- | :--- |
| ... | ... | ... |

## 核心作者与团队简介
- **<First Author / Project Lead>**：<Factual affiliation & research focus verified from paper/bios>
- **<Corresponding Author / PI>**：<Factual lab & research focus>
- **团队背景**：<Verified institutional background>
```

---

## 3. JSON Crop Spec Format for `crop-figures`

```json
{
  "dpi": 300,
  "pad_px": 16,
  "output_dir": "C:/path/to/figures_out",
  "crops": [
    {
      "pdf": "C:/path/to/paper.pdf",
      "page": 4,
      "box": [0.070, 0.062, 0.930, 0.566],
      "out_name": "01_DexRemo_Fig2_Architecture_Tasks.png"
    }
  ],
  "copies": [
    {
      "src": "C:/path/to/processed/paper_img2.png",
      "out_name": "03_HiFun_Fig2_Architecture.png"
    }
  ]
}
```
