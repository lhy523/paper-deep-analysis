# Reference Case Study: DexRemo (IEEE T-RO 2026, arXiv:2611.15981)

This directory contains a **complete, end-to-end input-to-output gold-standard example** produced using the `paper-deep-analysis` skill.

## Included Files

| File | Role | Key Stats |
| :--- | :--- | :--- |
| `input_DexRemo_arXiv2611.15981.pdf` | Raw input PDF (20 pages, IEEE T-RO 2026) | 20.6 MB, 61 raw PDF image fragments, 14 tables |
| `crop_spec_DexRemo.json` | Exact JSON crop spec passed to `crop-figures` | Extracts 3 composite vector+photo figures at 300 DPI |
| `figures/01_DexRemo_Fig2_Architecture_Tasks.png` | Cropped Fig. 2 (9-task suite + wrist-aligned ACT + hardware) | `2159 × 1627 px` (300 DPI) |
| `figures/01_DexRemo_Fig3_Hand_Kinematics.png` | Cropped Fig. 3 (12-DoF 3-finger hand kinematics & prototype) | `1075 × 702 px` (300 DPI) |
| `figures/01_DexRemo_Fig5_Force_Sensor.png` | Cropped Fig. 5 (3-load-cell 3-axis fingertip force sensor) | `1072 × 634 px` (300 DPI) |
| `output_DexRemo_analysis.md` | Authored 13-part Fast-RUA Markdown source | 946 lines, ~27,700 Chinese characters |
| `output_DexRemo_analysis.docx` | Final compiled Microsoft Word document | 3.93 MB, 355 paragraphs, 50 tables/boxes, **278 native OMML equations (`fail=0`)**, **3 embedded 300-DPI figures (`missing_img=0`)** |

## Step-by-Step Walkthrough of Why This Case Illustrates Every Skill Rule

1. **Handling Fragmented Composite Figures (Phase 2)**:
   - `process_paper.py` extracted 61 small image fragments from DexRemo's PDF because Figs. 2, 3, and 5 combine vector block diagrams, math labels, and embedded photos.
   - Instead of embedding broken fragments, we inspected `page4.png`, `page5.png`, and `page6.png`, recorded the normalized `[x0, y0, x1, y1]` boxes in `crop_spec_DexRemo.json`, and ran `paper_docx_tool.py crop-figures` to obtain razor-sharp 300-DPI complete figures.
2. **Preventing Currency vs. Inline Math Collisions (Phase 3 & 5)**:
   - DexRemo reports hardware costs (`$200` hand, `$170` sensor, `$300,000` Shadow Hand) right beside mathematical equations (`$F_z$`, `$R^2 > 0.986$`). Writing `USD 200` / `200 美元` in prose and relying on the currency guard in `paper_docx_tool.py` prevented accidental inline-math parsing.
3. **Zero-Failure Native Word OMML Equations (Phase 5)**:
   - All 29 paper equations (Eqs. 1–29 + Appendix Eq. A1), including stacked 3-axis matrices (`Eq. 4`), FK rotation frame transforms (`Eq. 5/28/29`), CVAE-ACT KL loss (`Eq. 17`), piecewise force-impulse scoring (`Eq. 27` with `\overline{I}_{c,m}`), and 200+ inline variables compiled to **278 native Word OMML equations with `fail=0`**.
4. **Domain-Aligned Actionable Takeaways (Section 11.2)**:
   - Rather than generic conclusions, Section 11.2 explicitly maps DexRemo's deterministic wrist-frame force alignment (`44% -> 83%`, `+28 pp` over local-frame force) and mechanically decoupled quick-swap fingertip shells directly onto the user's thesis domain (cluttered disassembly/assembly with high-DoF tendon-driven dexterous hands + VLA/visuotactile RL).

## Reproducing the Compilation & Verification

```powershell
# 1. Recompile the .docx strictly (fails if any OMML equation or image fails)
uv run ../../scripts/paper_docx_tool.py compile-docx `
  --md ./output_DexRemo_analysis.md `
  --fig-dir ./figures `
  --output ./output_DexRemo_analysis.docx `
  --strict

# 2. Verify XML integrity, image count, OMML count, and zero stray syntax
uv run ../../scripts/paper_docx_tool.py verify-docx `
  --target ./output_DexRemo_analysis.docx `
  --output ./verify_report.json `
  --strict
```
