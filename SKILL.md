---
name: paper-deep-analysis
description: >-
  Guides an AI agent through an end-to-end academic paper full-text translation,
  formula/figure/table deep analysis, and publication-grade Word (.docx) report
  generation workflow (Fast-RUA 13-part blueprint with 300-DPI cropped figures and
  native editable Word OMML equations). Use when the user asks to deeply analyze,
  translate, summarize, or compile single or multiple academic PDF papers into
  structured Word (.docx) study reports, or to replicate the Fast-RUA paper
  reading workflow.
---

# Academic Paper Full-Text Translation & Deep Analysis (`paper-deep-analysis`)

## Overview

This skill standardizes a proven, 6-phase workflow for turning one or more academic PDFs into publication-grade Chinese **Full-Text Translation & Deep Analysis** Microsoft Word (`.docx`) reports modeled on the **Fast-RUA 13-part blueprint**:

- **Zero-hallucination fidelity**: Every author, affiliation, equation, and table cell is verified directly against parsed PDF text and rendered page PNGs.
- **Crisp 300-DPI visual figures**: Automatically distinguishes clean embedded figures from fragmented PDF vector/composite figures and crops complete figures at 300 DPI.
- **100% Native Editable Word Equations (OMML)**: Converts both display (`$$...$$`) and inline (`$...$`) LaTeX math into native Word `m:oMath` / `m:oMathPara` XML objects (`OMML fail=0`).
- **Two-track reading layout**: Separates faithful Chinese translation (`原文翻译`, steel-blue shaded banner) from expert engineering analysis (`解析`, teal-mint shaded banner), paired with shaded figure captions, `关键结论` callouts, ASCII architecture/evolution/workflow diagrams, complete translated data tables, and actionable project takeaways.

---

## Dependencies

This skill delegates PDF acquisition and PDF decomposition to existing skills rather than reimplementing them:

1. **`uv`**: Required to run all Python helper scripts with isolated PEP-723 dependencies (`uv run`, never bare `python`).
2. **`paper-processing`** *(mandatory)*: Decomposes each `.pdf` into `<name>.txt`, `paper_manifest.json`, 150-PPI full-page PNGs (`*_page<N>.png`), and 300-PPI auto-cropped figures (`*_img<M>.png`). **Never open raw `.pdf` files directly with text tools.**
3. **`literature-search-arxiv` / `paper-finder`** *(optional)*: Use when target PDFs must first be downloaded from arXiv or academic repositories (respect API rate limits and license notices).

---

## Quick Start

1. **Preprocess the PDF** via `paper-processing`:
   ```powershell
   uv run <PAPER_PROCESSING_SKILL_DIR>/scripts/process_paper.py `
     --input_file "<path/to/paper.pdf>" `
     --output_dir "<scratch/processed/paper_key>"
   ```
2. **Crop composite figures at 300 DPI** (only when auto-cropped `*_img*.png` files are fragmented):
   ```powershell
   uv run ./scripts/paper_docx_tool.py crop-figures `
     --spec "<scratch/crops.json>" `
     --output "<scratch/crop_manifest.json>"
   ```
3. **Write the 13-part structured Markdown** (`<scratch/paper_key.md>`) following [references/fastrua_template_spec.md](./references/fastrua_template_spec.md) and the complete reference example in [examples/case_study_DexRemo/](./examples/case_study_DexRemo/).
4. **Compile Markdown to Fast-RUA-styled `.docx`**:
   ```powershell
   uv run ./scripts/paper_docx_tool.py compile-docx `
     --md "<scratch/paper_key.md>" `
     --fig-dir "<dir/with/300dpi_pngs>" `
     --output "<same_dir_as_pdf/paper.docx>"
   ```
5. **Verify output `.docx` integrity** (`missing_img=0`, `OMML fail=0`, zero unparsed `$` or `**`):
   ```powershell
   uv run ./scripts/paper_docx_tool.py verify-docx `
     --target "<dir_or_docx_path>" `
     --output "<scratch/verify_report.json>" `
     --strict
   ```

---

## Standard Operating Procedure (6-Phase Workflow)

### Phase 1: Paper Acquisition & Synchronous PDF Decomposition
- If PDFs are not yet local, download via `literature-search-arxiv` or `paper-finder` and verify non-empty `%PDF-` files.
- Run `paper-processing`'s `process_paper.py` on every target PDF into a clean **ASCII-only scratch directory** (e.g., `scratch/processed/01_DexRemo/`). Using ASCII folder names prevents Windows PowerShell wildcard glitches with brackets like `[01]`.
- Inspect `paper_manifest.json` to see total pages, extracted figure count, and auto-detected table count.
- **Note**: A `0 tables` count in `paper_manifest.json` does *not* mean the paper has no tables—compact IEEE/LaTeX tables often fail heuristic table detection and must be verified visually on `*_page<N>.png`.

### Phase 2: Visual Verification & 300-DPI Figure Curation
- Identify the 2–3 highest-value figures per paper (typically: **System/Benchmark Overview Fig. 1**, **Method/Network Architecture Diagram**, and **Hardware/Real-World Rollout Figure**).
- Visually inspect both the candidate `*_img<M>.png` and its host `*_page<N>.png`:
  - **If `*_img<M>.png` is complete and crisp**: copy it directly to your figures directory.
  - **If `*_img<M>.png` is fragmented** (extremely common for vector diagrams with embedded sub-photos, e.g., TikZ/Illustrator figures): determine the tight normalized bounding box `[x0, y0, x1, y1]` (in `0.0–1.0` page fractions) from `*_page<N>.png` and extract a crisp 300-DPI crop via `paper_docx_tool.py crop-figures`.
- **Mandatory visual spot-check**: Always inspect cropped PNGs with an image viewer tool before embedding to guarantee zero clipped labels and zero stray body text.

### Phase 3: Formula-, Table-, and Full-Text Deep Reading & Markdown Authoring
- Read the paper's full `<pdf>.txt` (main body + key appendix equations/tables). Whenever PDF-to-text extraction drops subscripts, Greek letters, matrices, or shifts table columns, visually inspect `*_page<N>.png` directly.
- Author the Markdown file strictly following the **13-part Fast-RUA blueprint** documented in [references/fastrua_template_spec.md](./references/fastrua_template_spec.md):
  1. `论文基本信息` (9-row metadata table: title EN/CN, authors, affiliations, date/arXiv/DOI, pages/chars/figures/tables count, official links, paper type, keywords)
  2. `摘要` (`#### 原文翻译` + Fig. 1 + `图 1（原文图注译文）：...` + `#### 解析` + `关键结论：...`)
  3. `一、引言` (`#### 原文翻译` + `#### 解析` with ASCII pain-point/breakthrough diagram + `关键结论：...`)
  4. `二、相关工作` (`#### 原文翻译` + `#### 解析` with multi-dimensional comparison table + `关键结论：...`)
  5. `三、方法` (per-subsection `#### 原文翻译` with ALL core `$$... \tag{Eq. X}$$` equations & architecture figure + `#### 解析` with ASCII pipeline diagram & physical/mathematical interpretation + `关键结论：...`)
  6. `四、实验` (per-subsection `#### 原文翻译` with ALL exact Markdown tables & hardware/result figures + `#### 解析` covering ablations & failure mechanisms + `关键结论：...`)
  7. `五、结论、局限性与未来工作` (`#### 原文翻译` + `#### 解析` + `关键结论：...`)
  8. `核心贡献与创新点总结` (structured 3-column table)
  9. `技术发展脉络图` (ASCII tree locating the paper in the field's lineage)
  10. `整体实验流程与关键结果汇总` (ASCII end-to-end flowchart + master quantitative summary table)
  11. `不足与未来改进方向` (`1. 原论文坦承的局限与领域视角深度审视` [4 critiques] + `2. 对用户当前研究课题的 3 条实操借鉴启发` — tailor directly to the user's stated research direction!)
  12. `参考文献概览与关键研究团队` (4–5 thematic clusters indexed from the paper's real References)
  13. `核心作者与团队简介` (verified factual bios only—never invent degrees, honors, or past papers)

### Phase 4: Parallel Subagent Orchestration (For Multi-Paper Batches ≥ 3 PDFs)
- **Do not** load 3+ full papers into a single conversation context; quality and translation completeness degrade rapidly under context pressure.
- Spawn **1 dedicated `self` subagent per paper** in waves of **4–5 concurrent subagents**.
- Give each subagent: (a) its exact `.txt` path, (b) its verified 300-DPI figure filenames, (c) its target `.md` and `.docx` paths, (d) the exact `compile-docx` command, and (e) a strict acceptance bar (`OMML fail=0`, `missing_img=0`, complete 13-part translation).

### Phase 5: Native-OMML Word Compilation
- Run `paper_docx_tool.py compile-docx`.
- Check the console output: **`OMML fail` MUST equal `0`**. If any LaTeX expression fails conversion, read the printed failing snippet, fix the LaTeX in `.md` (see [references/workflow_lessons_and_pitfalls.md](./references/workflow_lessons_and_pitfalls.md)), and recompile until `OMML fail=0`.
- Save the `.docx` in the **same directory as its source `.pdf`** with the **exact matching filename stem** (e.g., `PaperName.pdf` → `PaperName.docx`) unless the user specifies another location.

### Phase 6: Final Integrity Audit & Delivery
- Run `paper_docx_tool.py verify-docx --target <output_dir> --output <report.json> --strict`.
- Confirm:
  - 1-to-1 `.pdf` ↔ `.docx` pairing complete;
  - `missing_img == 0`, `raw_dollar == 0`, `raw_bold == 0`, `oMath > 0`;
  - Report a clean summary table with clickable `file:///` links to every `.docx`.

---

## Utility Scripts

All programmatic work is encapsulated in [scripts/paper_docx_tool.py](./scripts/paper_docx_tool.py) (PEP-723 self-contained; run via `uv run`):

| Subcommand | Purpose | Key Required Arguments |
| :--- | :--- | :--- |
| `crop-figures` | Render PDF pages at 300 DPI (`pypdfium2`), crop normalized boxes `[x0, y0, x1, y1]`, trim outer whitespace with 16 px padding, and copy already-clean figures. | `--spec <crops.json>`, `--output <manifest.json>` |
| `compile-docx` | Compile Fast-RUA-formatted Markdown into styled `.docx` with native Word OMML equations, shaded banners, ASCII diagram boxes, zebra tables, and auto-scaled 300-DPI figures. | `--md <input.md>`, `--output <output.docx>`, optional repeatable `--fig-dir <dir>` |
| `verify-docx` | Audit a single `.docx` or directory of `.docx` files for XML validity, embedded image count, missing-image markers, `m:oMath` count, and stray unparsed Markdown/LaTeX tokens. | `--target <path>`, `--output <report.json>`, optional `--strict` |

---

## Reference Case Study

Inspect the complete, end-to-end working example bundled in [examples/case_study_DexRemo/](./examples/case_study_DexRemo/):
- **Walkthrough notes**: [examples/case_study_DexRemo/CASE_STUDY_NOTES.md](./examples/case_study_DexRemo/CASE_STUDY_NOTES.md)
- **Input PDF**: `examples/case_study_DexRemo/input_DexRemo_arXiv2611.15981.pdf` (20-page IEEE T-RO 2026 paper)
- **Authored 13-part Markdown**: [examples/case_study_DexRemo/output_DexRemo_analysis.md](./examples/case_study_DexRemo/output_DexRemo_analysis.md) (~27,700 Chinese characters, 29 equations, 10 tables)
- **Compiled Word output**: `examples/case_study_DexRemo/output_DexRemo_analysis.docx` (3.93 MB, 355 paragraphs, 50 tables/boxes, 3×300-DPI figures, **278 native OMML equations, `fail=0`**)

---

## Common Mistakes & Hard-Won Pitfalls

See [references/workflow_lessons_and_pitfalls.md](./references/workflow_lessons_and_pitfalls.md) for the complete troubleshooting manual. Key rules to never violate:

1. **Never trust auto-cropped PDF figures blindly**: Vector architecture figures split into tiny sub-tiles in `*_img*.png`. Always inspect `*_page<N>.png` and use `crop-figures` at 300 DPI when fragmented.
2. **Avoid LaTeX macros that break `mathml2omml`**:
   - Use `\overline{x}` instead of `\bar{x}` (or let `paper_docx_tool.py` sanitize it).
   - Use `\left[ ... \right]^\top` instead of `\begin{bmatrix} ... \end{bmatrix}^\top`.
   - Use `\mathbf{1}` instead of `\mathbb{1}` or `\mathbb{I}`.
   - Never write bare currency like `$200 ... $170` in the same paragraph—write `USD 200` or `美元 200` so currency pairs never collide with inline `$...$` math parsing!
3. **Never pass complex Python one-liners with quotes/brackets inside Windows PowerShell 5.1**: PowerShell strips inner double quotes and treats `[01]` as wildcard brackets (`Test-Path` fails unless `-LiteralPath` is used). Always write a small `.py` script or invoke `scripts/paper_docx_tool.py`.
4. **Never summarize away sections**: The hallmark of this workflow is **section-by-section faithful translation (`原文翻译`) paired with deep analysis (`解析`)**—do not collapse Method or Experiments into a 3-bullet abstract.

---

## Installing / Activating This Skill

To make Antigravity (or another agent CLI) discover this skill automatically, copy the entire `paper-deep-analysis/` folder into one of the standard skill roots:

- **Antigravity (Global, all projects)**: `~/.gemini/config/skills/paper-deep-analysis/`
- **Antigravity (Project workspace)**: `<workspace>/.agents/skills/paper-deep-analysis/`
- **Claude Code**: `~/.claude/skills/paper-deep-analysis/` (global) or `.claude/skills/paper-deep-analysis/` (local)
- **Codex**: `~/.agents/skills/paper-deep-analysis/` (global) or `.agents/skills/paper-deep-analysis/` (local)
- **Gemini CLI**: `~/.gemini/skills/paper-deep-analysis/` (global) or `.gemini/skills/paper-deep-analysis/` (local)
