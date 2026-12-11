# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-docx",
#   "lxml",
#   "latex2mathml",
#   "mathml2omml",
#   "pillow",
#   "pypdfium2",
# ]
# ///
"""
Unified CLI helper for the `paper-deep-analysis` skill.

Subcommands:
  crop-figures  - Render PDF pages at 300 DPI and crop normalized [x0, y0, x1, y1] boxes (plus copy clean images).
  compile-docx  - Compile Fast-RUA 13-part Markdown into styled Word (.docx) with native OMML equations & 300-DPI figures.
  verify-docx   - Audit generated .docx files for XML validity, missing images, native OMML count, and stray syntax.
"""
import argparse
import json
import pathlib
import re
import shutil
import sys
from lxml import etree
import latex2mathml.converter
import mathml2omml
import pypdfium2 as pdfium
from PIL import Image
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# ---------------------------------------------------------------------------
# Fast-RUA Visual Theme Palette (matches FAST-RUA reference docx)
# ---------------------------------------------------------------------------
NAVY = RGBColor(0x1B, 0x36, 0x5D)
STEEL = RGBColor(0x2B, 0x5B, 0x84)
TEAL = RGBColor(0x0F, 0x76, 0x6E)
DARK_TEXT = RGBColor(0x1F, 0x29, 0x37)
MUTED_TEXT = RGBColor(0x4B, 0x55, 0x63)

HEX_NAVY = "1B365D"
HEX_STEEL = "2B5B84"
HEX_TEAL = "0F766E"
HEX_TRANS_BG = "EFF6FF"
HEX_PARSE_BG = "ECFDF5"
HEX_CAPTION_BG = "EEF4FA"
HEX_ZEBRA = "F8FAFC"
HEX_BORDER = "CBD5E0"

OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

INLINE_RE = re.compile(r"(\*\*[^*]+\*\*|`[^`]+`|\$(?!\s)[^$]+(?<!\s)\$)")


# ---------------------------------------------------------------------------
# Subcommand 1: crop-figures
# ---------------------------------------------------------------------------
def cmd_crop_figures(args):
    spec_path = pathlib.Path(args.spec)
    out_manifest = pathlib.Path(args.output)
    spec = json.loads(spec_path.read_text(encoding="utf-8"))

    out_dir = pathlib.Path(spec["output_dir"])
    out_dir.mkdir(parents=True, exist_ok=True)
    dpi = int(spec.get("dpi", 300))
    pad_px = int(spec.get("pad_px", 16))

    results = {"dpi": dpi, "output_dir": str(out_dir), "cropped": [], "copied": [], "errors": []}
    pdf_cache = {}

    try:
        for item in spec.get("crops", []):
            pdf_path = pathlib.Path(item["pdf"])
            page_num = int(item["page"])
            x0, y0, x1, y1 = [float(v) for v in item["box"]]
            out_name = item["out_name"]
            if not pdf_path.exists():
                results["errors"].append(f"PDF not found: {pdf_path}")
                continue
            key = str(pdf_path)
            if key not in pdf_cache:
                pdf_cache[key] = pdfium.PdfDocument(key)
            doc = pdf_cache[key]
            page = doc[page_num - 1]
            pil_img = page.render(scale=dpi / 72.0).to_pil()
            w, h = pil_img.size
            cropped = pil_img.crop((int(w * x0), int(h * y0), int(w * x1), int(h * y1)))

            gray = cropped.convert("L")
            inv = gray.point(lambda p: 255 if p < 248 else 0)
            bbox = inv.getbbox()
            if bbox:
                l = max(0, bbox[0] - pad_px)
                t = max(0, bbox[1] - pad_px)
                r = min(cropped.width, bbox[2] + pad_px)
                b = min(cropped.height, bbox[3] + pad_px)
                cropped = cropped.crop((l, t, r, b))

            dest = out_dir / out_name
            cropped.save(dest, dpi=(dpi, dpi))
            results["cropped"].append({
                "out_name": out_name,
                "path": str(dest),
                "size_px": list(cropped.size),
                "page": page_num,
                "box": [x0, y0, x1, y1],
            })

        for item in spec.get("copies", []):
            src = pathlib.Path(item["src"])
            out_name = item["out_name"]
            if not src.exists():
                results["errors"].append(f"Source image not found: {src}")
                continue
            dest = out_dir / out_name
            shutil.copy2(src, dest)
            with Image.open(dest) as im:
                sz = list(im.size)
            results["copied"].append({"out_name": out_name, "path": str(dest), "size_px": sz})
    finally:
        for doc in pdf_cache.values():
            doc.close()

    out_manifest.parent.mkdir(parents=True, exist_ok=True)
    out_manifest.write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"Success! Cropped={len(results['cropped'])}, Copied={len(results['copied'])}, Errors={len(results['errors'])} -> {out_manifest}")
    if results["errors"]:
        sys.exit(1)


# ---------------------------------------------------------------------------
# OMML Equation Helpers
# ---------------------------------------------------------------------------
class OmmlTracker:
    def __init__(self):
        self.ok = 0
        self.fail = 0
        self.failed_items = []

    @staticmethod
    def sanitize_latex(latex: str) -> str:
        s = latex.strip()
        s = s.replace(r"\!", "")
        s = s.replace(r"\;", r"\ ")
        s = s.replace(r"\,", r"\ ")
        s = s.replace(r"\bigl(", r"\left(").replace(r"\bigr)", r"\right)")
        s = s.replace(r"\Bigl(", r"\left(").replace(r"\Bigr)", r"\right)")
        s = s.replace(r"\bar{", r"\overline{")
        s = s.replace(r"\mathbb{I}", r"\mathbf{1}")
        s = s.replace(r"\mathbb{1}", r"\mathbf{1}")
        s = s.replace(r"\text{✉}", r"\ast")
        s = s.replace(r"\ominus", r"-")
        s = s.replace(r"\boldsymbol{", r"\mathbf{")
        s = s.replace(r"\mathrm{", r"\text{")
        s = s.replace(r"\operatorname{", r"\text{")
        s = s.replace(r"\arg\min", r"\text{argmin}")
        s = s.replace(r"\arg\max", r"\text{argmax}")
        s = re.sub(
            r"\\begin\{bmatrix\}([^\\]*?(?:\\[^e][^\\]*?)*)\\end\{bmatrix\}\^",
            lambda m: r"\left[" + m.group(1) + r"\right]^",
            s,
        )
        s = re.sub(r"\\tag\{[^}]*\}", "", s)
        return s.strip()

    def to_omml(self, latex: str, display: bool = False):
        cleaned = self.sanitize_latex(latex)
        try:
            mml = latex2mathml.converter.convert(cleaned)
            omml_str = mathml2omml.convert(mml)
            if "xmlns:m=" not in omml_str:
                omml_str = omml_str.replace(
                    "<m:oMath>",
                    f'<m:oMath xmlns:m="{OMML_NS}" xmlns:w="{W_NS}">',
                    1,
                )
            el = etree.fromstring(omml_str.encode("utf-8"))
            for r in el.findall(f".//{{{OMML_NS}}}r"):
                rPr = r.find(f"{{{W_NS}}}rPr")
                if rPr is None:
                    rPr = etree.Element(f"{{{W_NS}}}rPr")
                    r.insert(0, rPr)
                rFonts = etree.SubElement(rPr, f"{{{W_NS}}}rFonts")
                rFonts.set(f"{{{W_NS}}}ascii", "Cambria Math")
                rFonts.set(f"{{{W_NS}}}hAnsi", "Cambria Math")
            self.ok += 1
            if display:
                para_math = etree.Element(f"{{{OMML_NS}}}oMathPara")
                para_math.append(el)
                return para_math
            return el
        except Exception:
            self.fail += 1
            self.failed_items.append(latex[:100])
            return None


# ---------------------------------------------------------------------------
# Subcommand 2: compile-docx
# ---------------------------------------------------------------------------
def set_run_font(run, cn_font="微软雅黑", en_font="Calibri", size=10.2, bold=False, italic=False, color=DARK_TEXT):
    run.font.name = en_font
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)
    rFonts.set(qn("w:eastAsia"), cn_font)
    rFonts.set(qn("w:cs"), en_font)


def append_rich_runs(p, text: str, tracker: OmmlTracker, size: float = 10.2, color=DARK_TEXT, bold: bool = False):
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            set_run_font(r, size=size, bold=bold, color=color)
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            append_rich_runs(p, tok[2:-2], tracker, size=size, color=color, bold=True)
        elif tok.startswith("`") and tok.endswith("`"):
            r = p.add_run(tok[1:-1])
            set_run_font(r, cn_font="微软雅黑", en_font="Consolas", size=max(8.5, size - 0.6), bold=bold, color=STEEL)
        elif tok.startswith("$") and tok.endswith("$"):
            inner = tok[1:-1]
            if re.fullmatch(r"[0-9][0-9,\.]*[kKmM]?", inner):
                r = p.add_run(tok)
                set_run_font(r, size=size, bold=bold, color=color)
            else:
                omml = tracker.to_omml(inner, display=False)
                if omml is not None:
                    p._p.append(omml)
                else:
                    r = p.add_run(inner)
                    set_run_font(r, en_font="Cambria Math", size=size, italic=True, color=color)
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        set_run_font(r, size=size, bold=bold, color=color)


def shade_para(p, fill_hex: str, left_border_hex: str = None, pad_lr: int = 8):
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>'))
    if left_border_hex:
        pPr.append(parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:left w:val="single" w:sz="24" w:space="{pad_lr}" w:color="{left_border_hex}"/>'
            f'<w:top w:val="single" w:sz="4" w:space="4" w:color="{fill_hex}"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="4" w:color="{fill_hex}"/>'
            f'<w:right w:val="single" w:sz="4" w:space="4" w:color="{fill_hex}"/>'
            '</w:pBdr>'
        ))
    else:
        pPr.append(parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="4" w:space="4" w:color="{HEX_BORDER}"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="4" w:color="{HEX_BORDER}"/>'
            f'<w:left w:val="single" w:sz="4" w:space="6" w:color="{HEX_BORDER}"/>'
            f'<w:right w:val="single" w:sz="4" w:space="6" w:color="{HEX_BORDER}"/>'
            '</w:pBdr>'
        ))


def init_doc(header_title: str) -> Document:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(2.2)
        sec.bottom_margin = Cm(2.2)
        sec.left_margin = Cm(2.3)
        sec.right_margin = Cm(2.3)
        sec.different_first_page_header_footer = True

        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run(header_title)
        set_run_font(hr, size=8.5, color=MUTED_TEXT)
        hp._p.get_or_add_pPr().append(parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="4" w:color="{HEX_BORDER}"/></w:pBdr>'
        ))

        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("— 第 ")
        set_run_font(r1, size=8.5, color=MUTED_TEXT)
        f1 = OxmlElement("w:fldSimple")
        f1.set(qn("w:instr"), "PAGE")
        fp._p.append(f1)
        r2 = fp.add_run(" 页 / 共 ")
        set_run_font(r2, size=8.5, color=MUTED_TEXT)
        f2 = OxmlElement("w:fldSimple")
        f2.set(qn("w:instr"), "NUMPAGES")
        fp._p.append(f2)
        r3 = fp.add_run(" 页 —")
        set_run_font(r3, size=8.5, color=MUTED_TEXT)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.2)
    normal.font.color.rgb = DARK_TEXT
    rPr = normal.element.get_or_add_rPr()
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rFonts.set(qn("w:eastAsia"), "微软雅黑")
    rPr.insert(0, rFonts)
    return doc


def cmd_compile_docx(args):
    md_path = pathlib.Path(args.md)
    out_docx = pathlib.Path(args.output)
    fig_dirs = [md_path.parent] + [pathlib.Path(d) for d in (args.fig_dir or [])]
    tracker = OmmlTracker()
    missing_imgs = []

    lines = md_path.read_text(encoding="utf-8").splitlines()
    doc_title = md_path.stem
    for ln in lines[:10]:
        if ln.startswith("# "):
            doc_title = ln[2:].strip()
            break

    doc = init_doc(doc_title)
    i, n = 0, len(lines)

    while i < n:
        ln = lines[i]
        stripped = ln.strip()
        if not stripped or stripped in ("---", "***", "___"):
            i += 1
            continue

        # Code / ASCII diagram box
        if stripped.startswith("```"):
            code_lines = []
            i += 1
            while i < n and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            i += 1
            if code_lines:
                tbl = doc.add_table(rows=1, cols=1)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                cell = tbl.cell(0, 0)
                tcPr = cell._tc.get_or_add_tcPr()
                tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_ZEBRA}"/>'))
                tcPr.append(parse_xml(
                    f'<w:tcBorders {nsdecls("w")}>'
                    f'<w:left w:val="single" w:sz="16" w:space="0" w:color="{HEX_STEEL}"/>'
                    f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
                    f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
                    f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
                    '</w:tcBorders>'
                ))
                tcPr.append(parse_xml(
                    f'<w:tcMar {nsdecls("w")}>'
                    '<w:top w:w="100" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/>'
                    '<w:left w:w="140" w:type="dxa"/><w:right w:w="120" w:type="dxa"/>'
                    '</w:tcMar>'
                ))
                p = cell.paragraphs[0]
                p.paragraph_format.line_spacing = 1.08
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run("\n".join(code_lines))
                set_run_font(r, cn_font="微软雅黑", en_font="Consolas", size=8.4, color=DARK_TEXT)
                sp = doc.add_paragraph()
                sp.paragraph_format.space_after = Pt(4)
            continue

        # Display equation block $$...$$
        if stripped.startswith("$$"):
            if stripped.endswith("$$") and len(stripped) > 4:
                body = stripped[2:-2].strip()
                m_tag = re.search(r"\\tag\{([^}]+)\}\s*$", body)
                lbl = f"({m_tag.group(1)})" if m_tag else ""
                if m_tag:
                    body = body[:m_tag.start()].strip()
                i += 1
            else:
                eq_lines = [stripped[2:]]
                i += 1
                while i < n and "$$" not in lines[i]:
                    eq_lines.append(lines[i])
                    i += 1
                lbl = ""
                if i < n:
                    before, _, after = lines[i].strip().partition("$$")
                    if before.strip():
                        eq_lines.append(before.strip())
                    lbl = after.strip()
                    i += 1
                body = " ".join(x.strip() for x in eq_lines if x.strip())
                m_tag = re.search(r"\\tag\{([^}]+)\}\s*$", body)
                if m_tag and not lbl:
                    lbl = f"({m_tag.group(1)})"
                    body = body[:m_tag.start()].strip()

            tbl = doc.add_table(rows=1, cols=2)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.autofit = False
            tbl._tbl.tblPr.append(parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                '<w:top w:val="none"/><w:bottom w:val="none"/>'
                '<w:left w:val="none"/><w:right w:val="none"/>'
                '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
                '</w:tblBorders>'
            ))
            c_eq, c_lbl = tbl.cell(0, 0), tbl.cell(0, 1)
            c_eq.width, c_lbl.width = Inches(5.65), Inches(0.8)
            for c in (c_eq, c_lbl):
                tcPr = c._tc.get_or_add_tcPr()
                tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_ZEBRA}"/>'))
                tcPr.append(parse_xml(
                    f'<w:tcMar {nsdecls("w")}>'
                    '<w:top w:w="70" w:type="dxa"/><w:bottom w:w="70" w:type="dxa"/>'
                    '<w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/>'
                    '</w:tcMar>'
                ))
                c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            pe = c_eq.paragraphs[0]
            pe.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pe.paragraph_format.space_before = Pt(2)
            pe.paragraph_format.space_after = Pt(2)
            omml = tracker.to_omml(body, display=True)
            if omml is not None:
                pe._p.append(omml)
            else:
                r = pe.add_run(body)
                set_run_font(r, en_font="Cambria Math", size=10.0, italic=True, color=DARK_TEXT)
            pl = c_lbl.paragraphs[0]
            pl.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pl.paragraph_format.space_before = Pt(2)
            pl.paragraph_format.space_after = Pt(2)
            if lbl:
                rl = pl.add_run(lbl)
                set_run_font(rl, en_font="Cambria Math", size=9.5, color=MUTED_TEXT)
            sp = doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(3)
            continue

        # Markdown Table
        if stripped.startswith("|") and stripped.endswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|"):
            tlines = []
            while i < n and lines[i].strip().startswith("|"):
                tlines.append(lines[i])
                i += 1
            parsed = [[c.strip() for c in t.strip().strip("|").split("|")] for t in tlines]
            if len(parsed) >= 2:
                headers = parsed[0]
                start_idx = 2 if all(re.fullmatch(r":?-{2,}:?", c.replace(" ", "")) for c in parsed[1]) else 1
                rows = parsed[start_idx:]
                ncols = len(headers)
                if rows:
                    fsize = 7.6 if ncols >= 8 else (8.2 if ncols >= 6 else 8.9)
                    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    tbl.autofit = True
                    tbl._tbl.tblPr.append(parse_xml(
                        f'<w:tblBorders {nsdecls("w")}>'
                        f'<w:top w:val="single" w:sz="10" w:space="0" w:color="{HEX_NAVY}"/>'
                        f'<w:bottom w:val="single" w:sz="10" w:space="0" w:color="{HEX_NAVY}"/>'
                        '<w:left w:val="none"/><w:right w:val="none"/>'
                        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
                        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
                        '</w:tblBorders>'
                    ))
                    hrow = tbl.rows[0]
                    hrow._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
                    hrow._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
                    for j, htxt in enumerate(headers):
                        cell = hrow.cells[j]
                        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                        tcPr = cell._tc.get_or_add_tcPr()
                        tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_NAVY}"/>'))
                        tcPr.append(parse_xml(
                            f'<w:tcMar {nsdecls("w")}>'
                            '<w:top w:w="65" w:type="dxa"/><w:bottom w:w="65" w:type="dxa"/>'
                            '<w:left w:w="75" w:type="dxa"/><w:right w:w="75" w:type="dxa"/>'
                            '</w:tcMar>'
                        ))
                        p = cell.paragraphs[0]
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
                        p.paragraph_format.space_before = Pt(1)
                        p.paragraph_format.space_after = Pt(1)
                        append_rich_runs(p, htxt, tracker, size=fsize, color=RGBColor(0xFF, 0xFF, 0xFF), bold=True)
                    for r_i, rvals in enumerate(rows):
                        row = tbl.rows[r_i + 1]
                        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
                        bg = HEX_ZEBRA if r_i % 2 == 1 else "FFFFFF"
                        for j in range(ncols):
                            val = (rvals[j] if j < len(rvals) else "").replace("<br>", "\n")
                            cell = row.cells[j]
                            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                            tcPr = cell._tc.get_or_add_tcPr()
                            tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg}"/>'))
                            tcPr.append(parse_xml(
                                f'<w:tcMar {nsdecls("w")}>'
                                '<w:top w:w="50" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/>'
                                '<w:left w:w="75" w:type="dxa"/><w:right w:w="75" w:type="dxa"/>'
                                '</w:tcMar>'
                            ))
                            p = cell.paragraphs[0]
                            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (j == 0 or ncols <= 3) else WD_ALIGN_PARAGRAPH.CENTER
                            p.paragraph_format.space_before = Pt(1)
                            p.paragraph_format.space_after = Pt(1)
                            p.paragraph_format.line_spacing = 1.12
                            append_rich_runs(p, val, tracker, size=fsize, color=DARK_TEXT)
                    sp = doc.add_paragraph()
                    sp.paragraph_format.space_after = Pt(4)
            continue

        # Headings
        if stripped.startswith("# "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(10)
            p._p.get_or_add_pPr().append(parse_xml(
                f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="18" w:space="6" w:color="{HEX_NAVY}"/></w:pBdr>'
            ))
            set_run_font(p.add_run(stripped[2:].strip()), size=17.5, bold=True, color=NAVY)
            i += 1
            continue
        if stripped.startswith("## "):
            p = doc.add_paragraph(style="Heading 1")
            p.paragraph_format.space_before = Pt(14)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.keep_with_next = True
            p._p.get_or_add_pPr().append(parse_xml(
                f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="3" w:color="{HEX_BORDER}"/></w:pBdr>'
            ))
            set_run_font(p.add_run(stripped[3:].strip()), size=13.5, bold=True, color=NAVY)
            i += 1
            continue
        if stripped.startswith("### "):
            p = doc.add_paragraph(style="Heading 2")
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            set_run_font(p.add_run(stripped[4:].strip()), size=11.5, bold=True, color=STEEL)
            i += 1
            continue
        if stripped.startswith("#### "):
            t = stripped[5:].strip()
            p = doc.add_paragraph(style="Heading 3")
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(5)
            p.paragraph_format.keep_with_next = True
            if t.startswith("原文翻译"):
                shade_para(p, HEX_TRANS_BG, HEX_STEEL)
                set_run_font(p.add_run("  " + t), size=10.5, bold=True, color=STEEL)
            elif t.startswith("解析"):
                shade_para(p, HEX_PARSE_BG, HEX_TEAL)
                set_run_font(p.add_run("  " + t), size=10.5, bold=True, color=TEAL)
            else:
                set_run_font(p.add_run(t), size=10.2, bold=True, color=NAVY)
            i += 1
            continue

        # Image embed ![alt](path)
        m_img = re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", stripped)
        if m_img:
            img_ref = m_img.group(2).strip()
            img_path = pathlib.Path(img_ref)
            if not img_path.exists():
                for d in fig_dirs:
                    cand = d / img_ref
                    if cand.exists():
                        img_path = cand
                        break
            if not img_path.exists():
                missing_imgs.append(img_ref)
                p = doc.add_paragraph()
                set_run_font(p.add_run(f"[图像文件未找到: {img_ref}]"), size=9.5, color=RGBColor(0xB9, 0x1C, 0x1C))
            else:
                with Image.open(img_path) as im:
                    w, h = im.size
                aspect = h / float(w)
                width_in = 6.35
                height_in = width_in * aspect
                if height_in > 4.75:
                    height_in = 4.75
                    width_in = height_in / aspect
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.keep_with_next = True
                p.add_run().add_picture(str(img_path), width=Inches(width_in))
            i += 1
            continue

        # Shaded caption box
        if re.match(r"^图\s*\d+", stripped) and ("图注译文" in stripped or "（原文图注" in stripped):
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.18
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(7)
            shade_para(p, HEX_CAPTION_BG)
            append_rich_runs(p, stripped, tracker, size=9.4, color=DARK_TEXT)
            i += 1
            continue

        # Shaded Key Conclusion box
        if stripped.startswith(("关键结论：", "**关键结论**：", "> **关键结论**：", "> 关键结论：")):
            clean_c = re.sub(r"^>\s*", "", stripped)
            if not clean_c.startswith("**"):
                clean_c = "**关键结论**：" + clean_c.split("：", 1)[1]
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.2
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(7)
            shade_para(p, HEX_PARSE_BG, HEX_TEAL)
            append_rich_runs(p, clean_c, tracker, size=9.8, color=DARK_TEXT)
            i += 1
            continue

        # Blockquote
        if stripped.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.18
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(5)
            shade_para(p, HEX_CAPTION_BG, HEX_STEEL)
            append_rich_runs(p, stripped[2:].strip(), tracker, size=9.6, color=DARK_TEXT)
            i += 1
            continue

        # Bullets
        m_bul = re.match(r"^(\s*)(?:[-*•◦▪])\s+(.*)$", ln)
        if m_bul:
            level = 1 if len(m_bul.group(1)) >= 2 else 0
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.2
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3.5)
            p.paragraph_format.left_indent = Cm(0.65 + level * 0.55)
            p.paragraph_format.first_line_indent = Cm(-0.35)
            set_run_font(p.add_run("•  " if level == 0 else "◦  "), size=10.0, bold=True, color=STEEL if level == 0 else MUTED_TEXT)
            append_rich_runs(p, m_bul.group(2).strip(), tracker, size=10.0, color=DARK_TEXT)
            i += 1
            continue

        # Numbered list
        m_num = re.match(r"^(\s*)(\d+\.)\s+(.*)$", ln)
        if m_num:
            level = 1 if len(m_num.group(1)) >= 2 else 0
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.2
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3.5)
            p.paragraph_format.left_indent = Cm(0.75 + level * 0.55)
            p.paragraph_format.first_line_indent = Cm(-0.45)
            set_run_font(p.add_run(m_num.group(2) + " "), size=10.0, bold=True, color=STEEL)
            append_rich_runs(p, m_num.group(3).strip(), tracker, size=10.0, color=DARK_TEXT)
            i += 1
            continue

        # Standard paragraph
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.24
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5)
        append_rich_runs(p, stripped, tracker, size=10.2, color=DARK_TEXT)
        i += 1

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    print(f"Success! Compiled: {out_docx} ({out_docx.stat().st_size:,} B) | OMML ok={tracker.ok}, fail={tracker.fail}, missing_imgs={len(missing_imgs)}")
    if tracker.failed_items:
        print("FAILED OMML:", tracker.failed_items[:10], file=sys.stderr)
    if missing_imgs:
        print("MISSING IMAGES:", missing_imgs, file=sys.stderr)
    if args.strict and (tracker.fail > 0 or missing_imgs):
        sys.exit(1)


# ---------------------------------------------------------------------------
# Subcommand 3: verify-docx
# ---------------------------------------------------------------------------
def cmd_verify_docx(args):
    target = pathlib.Path(args.target)
    out_report = pathlib.Path(args.output)
    files = [target] if target.is_file() else sorted(target.glob("*.docx"))

    entries = []
    all_clean = True
    for f in files:
        d = Document(str(f))
        omml_cnt = len(d.element.findall(f".//{{{OMML_NS}}}oMath"))
        img_cnt = len(d.inline_shapes)
        all_texts = [p.text for p in d.paragraphs]
        for t in d.tables:
            for row in t.rows:
                for cell in row.cells:
                    all_texts.append(cell.text)
        missing_img = sum(1 for txt in all_texts if "图像文件未找到" in txt)
        raw_bold = sum(1 for txt in all_texts if "**" in txt)
        # Count suspicious unparsed math $ (exclude currency like $200 or $300,000)
        raw_dollar = sum(
            1 for txt in all_texts
            if re.search(r"\$(?![0-9])", txt)
        )
        ok = (missing_img == 0 and raw_bold == 0 and raw_dollar == 0)
        if not ok:
            all_clean = False
        entries.append({
            "file": f.name,
            "bytes": f.stat().st_size,
            "paragraphs": len(d.paragraphs),
            "tables": len(d.tables),
            "embedded_images": img_cnt,
            "native_omml": omml_cnt,
            "missing_img": missing_img,
            "raw_bold": raw_bold,
            "raw_dollar": raw_dollar,
            "clean": ok,
        })

    report = {
        "target": str(target),
        "total_files": len(entries),
        "all_clean": all_clean,
        "files": entries,
    }
    out_report.parent.mkdir(parents=True, exist_ok=True)
    out_report.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"Verified {len(entries)} file(s): all_clean={all_clean} -> {out_report}")
    if args.strict and not all_clean:
        sys.exit(1)


def main():
    ap = argparse.ArgumentParser(description="paper-deep-analysis CLI helper")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_crop = sub.add_parser("crop-figures", help="Crop 300-DPI figures from PDF pages via JSON spec")
    p_crop.add_argument("--spec", required=True, help="Path to JSON crop spec")
    p_crop.add_argument("--output", required=True, help="Path to write JSON manifest")
    p_crop.set_defaults(func=cmd_crop_figures)

    p_comp = sub.add_parser("compile-docx", help="Compile Fast-RUA Markdown to Word .docx")
    p_comp.add_argument("--md", required=True, help="Input Markdown file")
    p_comp.add_argument("--output", required=True, help="Output .docx path")
    p_comp.add_argument("--fig-dir", action="append", default=[], help="Extra figure search directory (repeatable)")
    p_comp.add_argument("--strict", action="store_true", help="Exit code 1 if any OMML failure or missing image")
    p_comp.set_defaults(func=cmd_compile_docx)

    p_ver = sub.add_parser("verify-docx", help="Verify generated .docx integrity & OMML counts")
    p_ver.add_argument("--target", required=True, help="Path to a .docx file or directory of .docx files")
    p_ver.add_argument("--output", required=True, help="Path to write JSON verification report")
    p_ver.add_argument("--strict", action="store_true", help="Exit code 1 if any document fails checks")
    p_ver.set_defaults(func=cmd_verify_docx)

    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
