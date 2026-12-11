# Workflow Lessons, Pitfalls & Troubleshooting Manual

This document distills every real engineering issue encountered and solved while translating and compiling 9 full-length 2026 robotics PDFs (163 total pages, 24 embedded 300-DPI figures, 1,917 native Word OMML equations, 0 failures).

---

## 1. PDF Parsing & Figure Extraction Pitfalls

### Pitfall 1A: Auto-extracted `*_img<M>.png` are often fragmented tiles
- **Symptom**: `paper-processing`'s `process_paper.py` extracts raw raster XObjects from a PDF. For Illustrator/TikZ architecture figures combining vector arrows, text labels, and inset photos (e.g., DexRemo Fig. 2, DexMani Fig. 2, CONTACT Fig. 5, PACER Fig. 2), `*_img*.png` only contains tiny photo fragments without arrows or labels.
- **Fix**:
  1. Always inspect the full-page render `*_page<N>.png` first.
  2. Check if an auto-cropped `*_img<M>.png` already matches the full figure (works for rasterized single-image figures like HiFun Fig. 1/2, DexUnison Fig. 2/3, CHORD Fig. 1/2/8, DexTwist Fig. 1/5).
  3. Otherwise, measure the exact normalized `[x0, y0, x1, y1]` box on `*_page<N>.png` (excluding caption text below!) and extract a crisp 300-DPI PNG via `paper_docx_tool.py crop-figures`.
  4. Visually inspect the resulting cropped PNG before compiling the `.docx`.

### Pitfall 1B: `0 tables` in `paper_manifest.json` does NOT mean zero tables
- **Symptom**: Papers using compact `booktabs` LaTeX tables (e.g., DexTwist, CHORD) often register `0 tables` in automated PDF table extraction.
- **Fix**: Always scan `*_page<N>.png` in the Experiments and Appendix pages to transcribe every numeric table verbatim.

### Pitfall 1C: Garbled PDF math symbols in `.txt`
- **Symptom**: Subscripts, superscripts, Greek letters (`\theta`, `\tau`, `\eta`, `\sigma`), hats (`\hat{q}`), and overbars (`\bar{p}`) frequently drop or reorder in raw PDF text extraction.
- **Fix**: Cross-check EVERY method equation against `*_page<N>.png` before writing LaTeX into Markdown.

---

## 2. Native Word OMML Equation Pitfalls (`latex2mathml` + `mathml2omml`)

Every formula below caused a real OMML conversion failure until patched:

| Failing LaTeX | Why It Fails in `mathml2omml` | Guaranteed Clean Replacement |
| :--- | :--- | :--- |
| `\bar{a}`, `\bar{p}_t`, `\bar{\phi}` | `<mover>` macron accent variant unsupported | `\overline{a}`, `\overline{p}_t`, `\overline{\phi}` (auto-sanitized by `paper_docx_tool.py`) |
| `\begin{bmatrix} a & b \end{bmatrix}^\top` | Superscript attached directly after `bmatrix` environment | `\left[ a,\; b \right]^\top` (auto-sanitized for single-row vectors) |
| `\mathbb{1}`, `\mathbb{I}` | Blackboard digit `1` missing in MathML table | `\mathbf{1}` (auto-sanitized) |
| `\bigl(`, `\Bigl(` | Sizing macro not mapped cleanly | `\left(`, `\right)` (auto-sanitized) |
| `$200 ... $170` (currency in prose) | Regex sees two `$` signs and tries to parse `200 ... ` as math! | Write `USD 200` / `约 200 美元` in Chinese prose instead of bare `$`! |
| `\tag{Eq. 1}` inside inline math | `tag` only valid in display blocks | Put `\tag{Eq. 1}` ONLY at the end of `$$...$$` display blocks |

**Hard Rule**: Always pass `--strict` to `compile-docx` and `verify-docx`. Never deliver a `.docx` with `OMML fail > 0`.

---

## 3. Windows PowerShell 5.1 Traps

1. **Square brackets `[01]` break `Test-Path` / `Get-Item`**: PowerShell treats `[01]` as a character-class wildcard. Always use `-LiteralPath` (e.g., `Test-Path -LiteralPath $out`) or do file checks inside Python (`pathlib.Path`).
2. **Inline `python -c "..."` strips inner double quotes**: On Windows PowerShell 5.1, passing multi-line Python with nested double quotes to `uv run python -c` frequently corrupts string literals. Always put code in a `.py` script or invoke `scripts/paper_docx_tool.py`.
3. **Avoid `&&` chaining**: Windows PowerShell 5.1 does not support `&&`. Use `;` and check `$LASTEXITCODE` or write a dedicated subcommand.

---

## 4. Scaling & Quality Control Across Multi-Paper Batches

- **Context-Window Isolation**: Translating a 15–30 page paper verbatim + writing 13 analytical sections consumes ~40k–70k tokens of reading + generation. For batches of 3+ papers, always spawn **1 `self` subagent per paper** in waves of 4–5 concurrent workers.
- **Preventing Truncated Subagent Replies**: Subagent final messages over ~25 KB may truncate in the parent's inbox. Therefore, subagents MUST write their complete `.md` and `.docx` files directly to disk and return only a compact verification report (file path, byte size, `OMML ok/fail`, figure count, and section check).
- **Mandatory Domain Alignment**: Section 11.2 (`对「用户研究课题」的 3 条实操借鉴启发`) is the highest-value section for graduate thesis readers. Always ask or infer the user's hardware platform, task domain, and algorithm stack, and write concrete architectural/sensor/training recommendations rather than generic platitudes.
- **No Unverified Author Bios**: Only report author affiliations, roles, labs, and past papers explicitly verifiable from the paper text or confirmed search results. Never fabricate degrees, advisors, or awards.
