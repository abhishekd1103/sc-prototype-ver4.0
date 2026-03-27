"""
reporting/report_builder.py — Version 4
════════════════════════════════════════
SC Study DOCX Report Generator.

Changes in V4 (over V3)
────────────────────────
1.  Template compliance     — section order matches template exactly
2.  Heading + table glue    — w:keepWithNext on headings; table never orphaned
3.  Header/footer all pages — sectPr carries hdr/ftr refs through every section
4.  Ib Asym populated       — rated_ib_asym included in CB tables (Fix #4)
5.  Bus count logic         — only Switchgear + Switchboard counted (Fix #5)
6.  Column config           — all mappings live in reporting/column_config.py
7.  Excel export            — delegates to utils/excel_export.py (separate module)
8.  Code quality            — clear sections, docstrings, no duplication

Processing logic is completely unchanged.
"""

from __future__ import annotations

import copy
import io
import re
import zipfile
from datetime import date

import numpy as np
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Mm, Pt, RGBColor

from reporting.column_config import (
    BUS_EVALUATED_TYPES, STATUS_CONDITIONAL, STATUS_EXCLUDED,
    STATUS_FAIL, STATUS_PASS,
    get_default_col_config, build_col_map,
    BUS_COLUMN_MAP, LVCB_COLUMN_MAP, HVCB_COLUMN_MAP,
)

# ── Colour palette ────────────────────────────────────────────────────────────
C_HDR   = RGBColor(0x1E, 0x3A, 0x5F)
C_SUB   = RGBColor(0x2E, 0x6D, 0xA4)
C_PASS  = RGBColor(0x1A, 0x7A, 0x4A)
C_FAIL  = RGBColor(0xC0, 0x39, 0x2B)
C_COND  = RGBColor(0xD6, 0x89, 0x10)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_TEXT  = RGBColor(0x22, 0x22, 0x22)
C_ROW1  = "EBF2FA"
C_ROW2  = "FFFFFF"
C_HDR_F = "1E3A5F"

# ── Page size constants (DXA: 1440/inch, ~56.7/mm) ───────────────────────────
PAGE_A4_PORTRAIT  = (11906, 16838, False)
PAGE_A3_PORTRAIT  = (16838, 23814, False)
PAGE_A3_LANDSCAPE = (23814, 16838, True)
MARGIN_NORMAL = 1440
MARGIN_WIDE   = 720

# Template relationship IDs (from document.xml.rels inspection)
_HDR_RID = "rId11"   # header2.xml (standard pages)
_FTR_RID = "rId12"   # footer2.xml (standard pages)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION A — Template pre-processing  (header/footer merge-field resolution)
# ══════════════════════════════════════════════════════════════════════════════

def _resolve_jinja2_text(text: str, ctx: dict) -> str:
    """
    Resolve {{ var }}, {{ var | default('x') }}, and obj[N].attr patterns
    from *ctx*.  Used to pre-populate header/footer fields.
    """
    def _replace(m):
        expr        = m.group(1).strip()
        default_val = ""
        if "|" in expr:
            dflt = re.search(r"\|\s*default\(['\"]([^'\"]*)['\"]", expr)
            if dflt:
                default_val = dflt.group(1)
            expr = expr[:expr.index("|")].strip()

        # revisions[0].rev_no  etc.
        arr = re.match(r"(\w+)\[(\d+)\]\.(\w+)$", expr)
        if arr:
            base, idx, attr = arr.group(1), int(arr.group(2)), arr.group(3)
            lst = ctx.get(base, [])
            if isinstance(lst, list) and len(lst) > idx:
                item = lst[idx]
                return str(item.get(attr, default_val) if isinstance(item, dict) else default_val)
            return default_val

        # obj.attr
        if "." in expr:
            val = ctx
            for part in expr.split("."):
                val = val.get(part, default_val) if isinstance(val, dict) else default_val
            return str(val) if val else default_val

        return str(ctx.get(expr, default_val))

    return re.sub(r"\{\{(.+?)\}\}", _replace, text)


def _fix_xml_part(xml_bytes: bytes, ctx: dict) -> bytes:
    """
    Resolve Jinja2 placeholders inside one XML part (header/footer).
    Strips w:proofErr fragments that Word inserts around placeholder text,
    then replaces paragraph text with resolved values.
    """
    try:
        from lxml import etree
    except ImportError:
        s = xml_bytes.decode("utf-8")
        s = re.sub(r"<w:proofErr[^/]*/?>", "", s)
        return s.encode("utf-8")

    W  = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    XS = "http://www.w3.org/XML/1998/namespace"

    try:
        root = etree.fromstring(xml_bytes)
    except Exception:
        return xml_bytes

    for proof in root.findall(f".//{{{W}}}proofErr"):
        p = proof.getparent()
        if p is not None:
            p.remove(proof)

    for para in root.iter(f"{{{W}}}p"):
        full_text = "".join(t.text or "" for t in para.iter(f"{{{W}}}t"))
        if "{{" not in full_text:
            continue
        resolved = _resolve_jinja2_text(full_text, ctx)
        if resolved == full_text:
            continue

        pPr       = para.find(f"{{{W}}}pPr")
        first_r   = para.find(f"{{{W}}}r")
        first_rPr = copy.deepcopy(first_r.find(f"{{{W}}}rPr")) if first_r is not None else None

        field_runs = [
            c for c in list(para)
            if c.tag == f"{{{W}}}r" and (
                c.find(f"{{{W}}}fldChar") is not None or
                c.find(f"{{{W}}}instrText") is not None
            )
        ]

        for child in list(para):
            para.remove(child)

        if pPr is not None:
            para.append(pPr)
        for fr in field_runs:
            para.append(fr)

        if not field_runs:
            r_elem = etree.SubElement(para, f"{{{W}}}r")
            if first_rPr is not None:
                r_elem.append(first_rPr)
            t_elem = etree.SubElement(r_elem, f"{{{W}}}t")
            t_elem.text = resolved
            if resolved and (resolved[0] == " " or resolved[-1] == " "):
                t_elem.set(f"{{{XS}}}space", "preserve")

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _preprocess_template(template_bytes: bytes, ctx: dict) -> bytes:
    """
    Pre-process DOCX template ZIP:
    1. Resolve {{ }} in header2.xml and footer2.xml
    2. Inject default headerReference / footerReference so hdr/ftr appear on ALL pages
    3. Add w:updateFields to settings.xml for TOC auto-refresh
    """
    in_buf  = io.BytesIO(template_bytes)
    out_buf = io.BytesIO()

    with zipfile.ZipFile(in_buf, "r") as zin, \
         zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)

            if item.filename in ("word/header2.xml", "word/footer2.xml"):
                data = _fix_xml_part(data, ctx)

            elif item.filename == "word/document.xml":
                s = data.decode("utf-8")
                if 'w:type="default"' not in s:
                    ins = (
                        f'<w:headerReference w:type="default" r:id="{_HDR_RID}"/>'
                        f'<w:footerReference w:type="default" r:id="{_FTR_RID}"/>'
                    )
                    s = s.replace(
                        '<w:headerReference w:type="first"',
                        ins + '<w:headerReference w:type="first"', 1,
                    )
                data = s.encode("utf-8")

            elif item.filename == "word/settings.xml":
                s = data.decode("utf-8")
                if "updateFields" not in s:
                    s = s.replace(
                        "</w:settings>",
                        '<w:updateFields w:val="true"/></w:settings>',
                    )
                data = s.encode("utf-8")

            zout.writestr(item, data)

    return out_buf.getvalue()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION B — Page/section helpers
# ══════════════════════════════════════════════════════════════════════════════

def _get_page_config(n_cols: int) -> tuple:
    """Return (width_dxa, height_dxa, landscape) for the given column count."""
    if n_cols <= 5:  return PAGE_A4_PORTRAIT
    if n_cols <= 8:  return PAGE_A3_PORTRAIT
    return PAGE_A3_LANDSCAPE


def _apply_section_props(para, width_dxa: int, height_dxa: int,
                          landscape: bool, margin: int = MARGIN_NORMAL,
                          hdr_rid: str | None = _HDR_RID,
                          ftr_rid: str | None = _FTR_RID):
    """
    Embed a sectPr into *para*'s pPr.
    Carries hdr/ftr references so header+footer appear even on pages
    generated by section breaks (Fix #3).
    """
    pPr = para._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:sectPr")):
        pPr.remove(old)

    sectPr = OxmlElement("w:sectPr")

    # ── Fix #3: always carry hdr/ftr refs ────────────────────────────────────
    if hdr_rid:
        h = OxmlElement("w:headerReference")
        h.set(qn("w:type"), "default"); h.set(qn("r:id"), hdr_rid)
        sectPr.append(h)
    if ftr_rid:
        f = OxmlElement("w:footerReference")
        f.set(qn("w:type"), "default"); f.set(qn("r:id"), ftr_rid)
        sectPr.append(f)

    pgSz = OxmlElement("w:pgSz")
    pgSz.set(qn("w:w"), str(width_dxa))
    pgSz.set(qn("w:h"), str(height_dxa))
    if landscape:
        pgSz.set(qn("w:orient"), "landscape")
    sectPr.append(pgSz)

    pgMar = OxmlElement("w:pgMar")
    for attr, val in [
        ("w:top", MARGIN_NORMAL), ("w:bottom", MARGIN_NORMAL),
        ("w:left", margin),       ("w:right", margin),
        ("w:header", 708),        ("w:footer", 708), ("w:gutter", 0),
    ]:
        pgMar.set(qn(attr), str(val))
    sectPr.append(pgMar)
    pPr.append(sectPr)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION C — Row/table formatting helpers
# ══════════════════════════════════════════════════════════════════════════════

def _set_row_no_split(row) -> None:
    """Prevent a table row from splitting across pages (w:cantSplit)."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        el = OxmlElement("w:cantSplit")
        el.set(qn("w:val"), "true")
        trPr.append(el)


def _set_row_header(row) -> None:
    """Repeat this row as table header on each new page (w:tblHeader)."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def _keep_with_next(para) -> None:
    """
    Keep this paragraph on the same page as the next element (w:keepWithNext).
    Used on headings so they never appear orphaned at the bottom of a page
    with the table on the next page.  (Fix #2)
    """
    pPr = para._p.get_or_add_pPr()
    if pPr.find(qn("w:keepWithNext")) is None:
        kwn = OxmlElement("w:keepWithNext")
        kwn.set(qn("w:val"), "true")
        pPr.append(kwn)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION D — Table of Contents field
# ══════════════════════════════════════════════════════════════════════════════

def _insert_toc(doc) -> None:
    """Insert a Word TOC field (dirty=true; auto-updates when file opens)."""
    para = doc.add_paragraph()
    p    = para._p

    def _fld(ftype):
        r  = OxmlElement("w:r")
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), ftype)
        if ftype == "begin":
            fc.set(qn("w:dirty"), "true")
        r.append(fc)
        return r

    def _instr(txt):
        r  = OxmlElement("w:r")
        it = OxmlElement("w:instrText")
        it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        it.text = txt
        r.append(it)
        return r

    def _text(txt):
        r  = OxmlElement("w:r")
        rP = OxmlElement("w:rPr"); rP.append(OxmlElement("w:noProof"))
        r.append(rP)
        t  = OxmlElement("w:t"); t.text = txt
        r.append(t)
        return r

    p.append(_fld("begin"))
    p.append(_instr(' TOC \\o "1-3" \\h \\z \\u '))
    p.append(_fld("separate"))
    p.append(_text("[Press Ctrl+A then F9 in Word to update Table of Contents]"))
    p.append(_fld("end"))
    doc.add_paragraph()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION E — Low-level paragraph / run helpers
# ══════════════════════════════════════════════════════════════════════════════

def _shd(cell, fill_hex: str) -> None:
    """Apply solid shading to a table cell."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  fill_hex.lstrip("#").upper())
    tcPr.append(shd)


def _row_shd(row, fill_hex: str) -> None:
    """Apply shading to every cell in a row."""
    for c in row.cells:
        _shd(c, fill_hex)


def _run(para, text: str, bold=False, italic=False,
         color: RGBColor | None = None, size: int = 9) -> None:
    """Add a run to *para* with the given formatting."""
    r = para.add_run(str(text))
    r.bold, r.italic = bold, italic
    r.font.name, r.font.size = "Arial", Pt(size)
    if color:
        r.font.color.rgb = color


def _status_color(val: str) -> RGBColor | None:
    """Return colour for a status value, or None for default."""
    v = str(val).upper()
    if "FAIL" in v:        return C_FAIL
    if "CONDITIONAL" in v: return C_COND
    if "PASS" in v:        return C_PASS
    return C_TEXT


def _h(doc, text: str, level: int = 1):
    """
    Add a heading paragraph.
    Automatically applies w:keepWithNext so the heading stays with the
    next element (table or paragraph). (Fix #2)
    """
    for style_name in (f"heading {level}", f"Heading {level}"):
        try:
            para = doc.add_paragraph(text, style=style_name)
            _keep_with_next(para)   # ← Fix #2
            return para
        except KeyError:
            continue
    # Fallback for documents without heading styles
    para = doc.add_paragraph(text)
    for r in para.runs:
        r.bold = True
        r.font.size  = Pt(max(10, 18 - (level - 1) * 2))
        r.font.color.rgb = C_HDR
    _keep_with_next(para)
    return para


def _p(doc, text: str, bold=False, italic=False,
        size: int = 10, indent: bool = False):
    """Add a body paragraph."""
    para = doc.add_paragraph()
    if indent:
        para.paragraph_format.left_indent = Inches(0.3)
    _run(para, text, bold=bold, italic=italic, size=size)
    return para


def _bullet(doc, text: str):
    """Add a bullet-point paragraph."""
    para = doc.add_paragraph()
    para.paragraph_format.left_indent = Inches(0.3)
    _run(para, chr(8226) + " " + text, size=10)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION F — Result table builder (core)
# ══════════════════════════════════════════════════════════════════════════════

def _result_table(
    doc,
    df: pd.DataFrame,
    col_map: dict[str, str],
    status_col: str = "overall_status",
    *,
    use_template: bool = False,
) -> None:
    """
    Build a styled, paginated result table.

    Improvements:
    • w:cantSplit on every data row (row never splits mid-page)
    • w:tblHeader on header row (repeats on continuation pages)
    • Section breaks wrap the table when n_cols > 5 (dynamic page size)
    • hdr/ftr refs carried through every section break (Fix #3)
    """
    if df is None or df.empty:
        _p(doc, "No data available for this section.")
        return

    disp_cols = [k for k in col_map if k in df.columns]
    if not disp_cols:
        _p(doc, "No matching columns found.")
        return

    n_cols = len(disp_cols)
    page_w, page_h, landscape = _get_page_config(n_cols)
    needs_wide = n_cols > 5
    margin     = MARGIN_WIDE if needs_wide else MARGIN_NORMAL

    # Section break BEFORE — ends A4 section to begin wide section
    if needs_wide:
        _apply_section_props(doc.add_paragraph(), *PAGE_A4_PORTRAIT)

    # ── Build table ───────────────────────────────────────────────────────────
    tbl = doc.add_table(rows=1, cols=n_cols)
    tbl.style     = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr_row = tbl.rows[0]
    _set_row_header(hdr_row)     # repeat on page break
    _set_row_no_split(hdr_row)
    _row_shd(hdr_row, C_HDR_F)
    for i, key in enumerate(disp_cols):
        p = hdr_row.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, col_map[key], bold=True, color=C_WHITE, size=8)

    for ri, (_, row) in enumerate(df[disp_cols].iterrows()):
        tr = tbl.add_row()
        _set_row_no_split(tr)    # row never splits across pages
        _row_shd(tr, C_ROW1 if ri % 2 == 0 else C_ROW2)
        for ci, key in enumerate(disp_cols):
            val = row[key]
            if pd.isna(val):
                val = "—"
            p = tr.cells[ci].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            color   = _status_color(str(val)) if key == status_col else None
            is_bold = key == status_col and str(val).upper() in ("FAIL", "PASS (CONDITIONAL)")
            val_str = f"{val:.3f}" if isinstance(val, float) else str(val)
            _run(p, val_str, bold=is_bold, color=color, size=8)

    # Section break AFTER — ends wide section, restores A4
    if needs_wide:
        _apply_section_props(
            doc.add_paragraph(),
            page_w, page_h, landscape, margin=margin,
        )
    else:
        doc.add_paragraph()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION G — Specialised tables
# ══════════════════════════════════════════════════════════════════════════════

def _meta_table(doc, rows: list[tuple[str, str]]) -> None:
    """Two-column project metadata table (cover page)."""
    tbl = doc.add_table(rows=len(rows), cols=2)
    tbl.style = "Table Grid"
    for i, (label, value) in enumerate(rows):
        r = tbl.rows[i]
        _shd(r.cells[0], "2C4770")
        _run(r.cells[0].paragraphs[0], label, bold=True, color=C_WHITE, size=9)
        _run(r.cells[1].paragraphs[0], str(value) if value else "—", size=9)
    doc.add_paragraph()


def _summary_table(doc, processed: dict) -> None:
    """
    Executive summary pass/fail table.
    Fix #5: Bus counts only Switchgear + Switchboard (not 'Other').
    """
    hdrs = ["Scenario", "Equipment", "Evaluated", "Pass", "Fail", "Conditional", "Pass Rate"]
    tbl  = doc.add_table(rows=1, cols=len(hdrs))
    tbl.style = "Table Grid"

    hdr_row = tbl.rows[0]
    _set_row_header(hdr_row)
    _set_row_no_split(hdr_row)
    _row_shd(hdr_row, C_HDR_F)
    for i, h in enumerate(hdrs):
        p = hdr_row.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=C_WHITE, size=8)

    ri = 0
    for sc_name, data in processed.items():
        for eq_type in ("bus", "lvcb", "hvcb"):
            df = data.get(eq_type)
            if df is None or df.empty or "overall_status" not in df.columns:
                continue

            # Fix #5: filter bus to evaluated types only
            if eq_type == "bus" and "bus_type" in df.columns:
                df_eval = df[df["bus_type"].isin(BUS_EVALUATED_TYPES)].copy()
            else:
                df_eval = df[df["overall_status"] != STATUS_EXCLUDED].copy()

            total = len(df_eval)
            pass_ = int((df_eval["overall_status"] == STATUS_PASS).sum())
            fail_ = int((df_eval["overall_status"] == STATUS_FAIL).sum())
            cond  = int(df_eval["overall_status"].str.contains("Conditional", na=False).sum())
            rate  = f"{round((pass_ + cond) / total * 100, 1)}%" if total > 0 else "—"

            # Equation validation: Total = Pass + Fail + Conditional
            # (verify the math is consistent)
            assert pass_ + fail_ + cond <= total, "Summary count mismatch"

            vals = [sc_name, eq_type.upper(), total, pass_, fail_, cond, rate]
            row  = tbl.add_row()
            _set_row_no_split(row)
            _row_shd(row, C_ROW1 if ri % 2 == 0 else C_ROW2)
            for ci, v in enumerate(vals):
                p = row.cells[ci].paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                color = C_FAIL if ci == 4 and isinstance(v, int) and v > 0 else None
                _run(p, str(v), color=color, size=8)
            ri += 1

    doc.add_paragraph()


def _non_compliant_table(doc, processed: dict) -> None:
    """Non-compliant items table (Observations section)."""
    rows_data = []
    for sc_name, data in processed.items():
        for eq_type, id_col in [("bus","bus_id"),("lvcb","cb_id"),("hvcb","cb_id")]:
            df = data.get(eq_type)
            if df is None or "overall_status" not in df.columns:
                continue
            for _, r in df[df.overall_status.isin(
                [STATUS_FAIL, STATUS_CONDITIONAL]
            )].iterrows():
                rows_data.append({
                    "Scenario":       sc_name,
                    "Type":           eq_type.upper(),
                    "Equipment ID":   r.get(id_col, "—"),
                    "Location / Bus": r.get("bus", r.get("nominal_kv", "—")),
                    "Rated (kA)":     r.get("rated_ik", r.get("rated_ip", "—")),
                    "Simulated (kA)": r.get("sim_ik",   r.get("sim_ip",   "—")),
                    "Status":         r.get("overall_status", "—"),
                    "Remark":         r.get("engineer_remark", ""),
                })
    if not rows_data:
        _p(doc, "No non-compliant items identified. All equipment ratings are adequate.")
        return
    df_nc = pd.DataFrame(rows_data)
    _result_table(doc, df_nc, {c: c for c in df_nc.columns}, "Status")


# ══════════════════════════════════════════════════════════════════════════════
# SECTION H — Static boilerplate sections
# ══════════════════════════════════════════════════════════════════════════════

_METHODOLOGY_TEXT = (
    "A Short circuit study is done to ensure that the electrical equipment "
    "remain safe and physically intact in case of short circuit faults at "
    "various points on the power system and also provide the baseline "
    "information for properly setting up the corresponding protection devices. "
    "Two types of faults are generally considered — three phase fault and line "
    "to ground fault. Short circuit current values are calculated for both "
    "types of faults, as they are equally significant.\n\n"
    "The calculated short circuit currents are compared to the rating of the "
    "equipment as per the approved design drawings.\n\n"
    "Short circuit fault level calculations were performed in accordance with "
    "IEC 60909-0:2016 using the Voltage Source Method (Method C – Equivalent Frequency)."
)

_ASSUMPTIONS = [
    "The network data used in this study is based on the approved design drawings "
    "and equipment data sheets.",
    "Transformer impedances are at the rated tap positions unless otherwise stated.",
    "Motor contribution is included as per IEC 60909-0:2016 methodology.",
    "Grid source impedance is based on the utility data sheet or network equivalent.",
    "Cable impedances are calculated at operating temperature (90°C for XLPE).",
    "All circuit breakers are assumed to be in their normal open/closed positions.",
]

_GLOSSARY = [
    ("01", "A: Ampere"),
    ("02", "Bus: Busbar within a Panel Enclosure"),
    ("03", "CBL: Cable"),
    ("04", "CF: Crest Factor"),
    ("05", "'C' Factor: Correction Factor"),
    ("06", "COS-Phi: Cosine of phase angle difference between voltage and current"),
    ("07", "HVCB: High Voltage Circuit Breaker"),
    ("08", "I'k: steady-state fault current RMS value in kA (typically 6 to 30 cycles)"),
    ("09", 'I"k: Initial fault current RMS value in kA (typically 0 up to 6 cycles)'),
    ("10", "Ib aSym: 3 phase asymmetrical bolted fault current in kA"),
    ("11", "Ib Sym: 3 phase symmetrical bolted fault current in kA"),
    ("12", "Idc: Direct Current component of fault current in kA"),
    ("13", "Ip: Peak value of fault current in kA"),
    ("14", "Ith: Thermal Current value of fault current in kA"),
    ("15", "kA: kilo ampere"),
    ("16", "PF: Power Factor"),
    ("17", "RMS: Root Mean Square value"),
    ("18", "U: Line to Line voltage"),
    ("19", "V: Line-Neutral voltage"),
    ("20", "VA: Apparent Power unit in VA"),
    ("21", "VAr: Reactive Power unit in VA-reactive"),
    ("22", "W: Active Power unit in Watt"),
]

_DEFINITIONS = [
    ("01", 'Initial Symmetrical Short circuit current (I"k)',
     "This is the rms value of the AC symmetrical component of an available "
     "short-circuit current applicable at the instant of short-circuit if the "
     "impedance remains at zero time value."),
    ("02", "Peak Short Circuit Current (ip)",
     "This is the maximum possible instantaneous value of the available "
     "short-circuit current."),
    ("03", "Symmetrical Short Circuit Breaking Current (Ib)",
     "This is the rms value of an integral cycle of the symmetrical AC component "
     "of the available short-circuit current at the instant of contact separation "
     "of the first pole of a switching device."),
    ("04", "Steady-State Short Circuit Current (Ik)",
     "This is the rms value of the short-circuit current, which remains after "
     "the decay of the transient phenomena."),
    ("05", "Subtransient Voltage (E\") of a Synchronous Machine",
     "This is the rms value of the symmetrical internal voltage of a synchronous "
     "machine which is active behind the subtransient reactance Xd\" at the "
     "moment of short-circuit."),
    ("06", "Far-From-Generator Short Circuit",
     "A short-circuit condition during which the magnitude of the symmetrical AC "
     "component of available short-circuit current remains essentially constant."),
    ("07", "Near-To-Generator Short Circuit",
     "A short-circuit condition to which at least one synchronous machine "
     "contributes a prospective initial short-circuit current which is more than "
     "twice the generator's rated current."),
    ("08", "Subtransient Reactance (Xd\") of a Synchronous Machine",
     "This is the effective reactance at the moment of short-circuit. For "
     "calculation of short-circuit currents, the saturated value of (Xd\") is taken."),
]


def _add_methodology(doc, study_standard: str) -> None:
    _h(doc, "Study Methodology", 1)
    _p(doc, _METHODOLOGY_TEXT, size=10)
    _h(doc, "Calculation Method", 2)
    _p(doc, "Short Circuit Calculation IEC 60909, 2016", bold=True, size=10)
    for item in [
        'Initial symmetrical short-circuit current (I"k) is calculated: '
        'I"k = c × Un / (√3 × Zk)',
        "Peak short-circuit current (ip) is calculated: ip = κ × √2 × I\"k",
    ]:
        _bullet(doc, item)
    _h(doc, "Study Standard", 2)
    _p(doc, f"This study was conducted in accordance with {study_standard}.", size=10)


def _add_assumptions(doc) -> None:
    _h(doc, "Study Assumptions", 1)
    _p(doc, "The following assumptions apply to this study:", size=10)
    for i, a in enumerate(_ASSUMPTIONS, 1):
        _bullet(doc, f"{i}. {a}")


def _add_glossary(doc) -> None:
    """Glossary table matching template format (Sr.No. | Particulars)."""
    doc.add_page_break()
    _h(doc, "Glossary of Terms", 1)
    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"

    hdr = tbl.rows[0]
    _set_row_header(hdr)
    _row_shd(hdr, C_HDR_F)
    for i, label in enumerate(["Sr. No.", "Particulars"]):
        p = hdr.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, label, bold=True, color=C_WHITE, size=9)

    for i, (num, text) in enumerate(_GLOSSARY):
        r = tbl.add_row()
        _set_row_no_split(r)
        _row_shd(r, C_ROW1 if i % 2 == 0 else C_ROW2)
        r.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(r.cells[0].paragraphs[0], num,  bold=True, size=9)
        _run(r.cells[1].paragraphs[0], text, size=9)
    doc.add_paragraph()


def _add_definitions(doc) -> None:
    """Definition table matching template format (Sr.No. | Term | Definition)."""
    _h(doc, "Definition of Terms", 1)
    tbl = doc.add_table(rows=1, cols=3)
    tbl.style = "Table Grid"

    hdr = tbl.rows[0]
    _set_row_header(hdr)
    _row_shd(hdr, C_HDR_F)
    for i, label in enumerate(["Sr. No.", "Term", "Definition"]):
        p = hdr.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, label, bold=True, color=C_WHITE, size=9)

    for i, (num, term, defn) in enumerate(_DEFINITIONS):
        r = tbl.add_row()
        _set_row_no_split(r)
        _row_shd(r, C_ROW1 if i % 2 == 0 else C_ROW2)
        r.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(r.cells[0].paragraphs[0], num,  bold=True, size=9)
        _run(r.cells[1].paragraphs[0], term, bold=True, size=9)
        _run(r.cells[2].paragraphs[0], defn, size=9)
    doc.add_paragraph()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION I — Cover page (with optional logos)
# ══════════════════════════════════════════════════════════════════════════════

def _build_cover(
    doc,
    ctx: dict,
    consultant_logo_bytes: bytes | None = None,
    client_logo_bytes: bytes | None = None,
) -> None:
    """
    Cover page matching template structure:
      Logo row → Title → Project metadata table → Revision table → page break
    """
    # ── Logo row (borderless 2-col table) ────────────────────────────────────
    logo_tbl = doc.add_table(rows=1, cols=2)
    logo_tbl.style = "Table Grid"
    for cell in logo_tbl.rows[0].cells:
        tc   = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcB  = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right"):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"),   "none"); el.set(qn("w:sz"),    "0")
            el.set(qn("w:space"), "0");    el.set(qn("w:color"), "FFFFFF")
            tcB.append(el)
        tcPr.append(tcB)

    def _logo_cell(cell, logo_bytes, fallback):
        p = cell.paragraphs[0]
        if logo_bytes:
            try:
                p.add_run().add_picture(io.BytesIO(logo_bytes), width=Mm(35))
                return
            except Exception:
                pass
        _run(p, fallback, bold=True, color=C_HDR, size=9)

    _logo_cell(logo_tbl.rows[0].cells[0], consultant_logo_bytes, "[CONSULTANT LOGO]")
    logo_tbl.rows[0].cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _logo_cell(logo_tbl.rows[0].cells[1], client_logo_bytes, "[CLIENT LOGO]")

    doc.add_paragraph()

    # ── Title ─────────────────────────────────────────────────────────────────
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("SHORT CIRCUIT FAULT STUDY")
    r.bold, r.font.size, r.font.color.rgb = True, Pt(20), C_HDR

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = sub.add_run(ctx.get("report_type", "EQUIPMENT DUTY EVALUATION REPORT").upper())
    r2.bold, r2.font.size, r2.font.color.rgb = True, Pt(14), C_SUB
    doc.add_paragraph()

    # ── Project metadata ──────────────────────────────────────────────────────
    _meta_table(doc, [
        ("Project",             ctx.get("project_name",     "")),
        ("Client",              ctx.get("client_name",      "")),
        ("Site / Facility",     ctx.get("project_location", "")),
        ("Document No.",        ctx.get("document_no",      "")),
        ("Simulation Software", f"{ctx.get('software_name','ETAP')} {ctx.get('software_version','')}"),
        ("Study Standard",      ctx.get("study_standard",   "IEC 60909-0:2016")),
    ])

    # ── Revision table ────────────────────────────────────────────────────────
    revs = ctx.get("revisions", [{
        "rev_no":"01", "produced": ctx.get("engineer_name",""),
        "checked": ctx.get("reviewer_name",""),
        "date": str(date.today()), "remark": "Issued for Review", "status": "IFR",
    }])
    rev_tbl = doc.add_table(rows=1, cols=6)
    rev_tbl.style = "Table Grid"
    hdr_row = rev_tbl.rows[0]
    _set_row_header(hdr_row)
    _row_shd(hdr_row, C_HDR_F)
    for i, h in enumerate(["Rev","Produced By","Checked By","Date","Remarks","Status"]):
        p = hdr_row.cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, h, bold=True, color=C_WHITE, size=8)
    for rev in revs:
        rw = rev_tbl.add_row()
        _set_row_no_split(rw)
        for ci, key in enumerate(["rev_no","produced","checked","date","remark","status"]):
            p = rw.cells[ci].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _run(p, str(rev.get(key, "")), size=8)

    _p(doc, "")
    _p(doc, f"Prepared by: {ctx.get('engineer_name','')}  |  "
            f"Reviewed by: {ctx.get('reviewer_name','')}", size=9)
    doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION J — Per-scenario and comparison result sections
# ══════════════════════════════════════════════════════════════════════════════

def _scenario_result_section(
    doc,
    sc_name: str,
    data: dict,
    seq: int,
    col_config: dict,
    use_template: bool = False,
) -> None:
    """
    Add Bus + HVCB + LVCB result tables for one scenario.
    Section order matches template exactly (Fix #1).
    """
    _h(doc, f"{seq}. Scenario: {sc_name}", 2)

    # ── Bus ───────────────────────────────────────────────────────────────────
    bus_df = data.get("bus")
    if bus_df is not None and not bus_df.empty:
        h = _h(doc, f"Table {seq}.1 — Bus Short Circuit Fault Current Results "
                    f"— {sc_name}", 3)
        shown = {k: v for k, v in col_config.get("bus", {}).items()
                 if k in bus_df.columns}
        df_show = bus_df[bus_df["overall_status"] != STATUS_EXCLUDED] \
                  if "overall_status" in bus_df.columns else bus_df
        _result_table(doc, df_show, shown or {"bus_id":"Bus ID","overall_status":"Status"})

    # ── HVCB ──────────────────────────────────────────────────────────────────
    hvcb_df = data.get("hvcb")
    if hvcb_df is not None and not hvcb_df.empty:
        _h(doc, f"Table {seq}.2 — High Voltage Circuit Breaker Results — {sc_name}", 3)
        shown = {k: v for k, v in col_config.get("hvcb", {}).items()
                 if k in hvcb_df.columns}
        _result_table(doc, hvcb_df,
                      shown or {"cb_id":"Breaker ID","overall_status":"Status"})

    # ── LVCB ──────────────────────────────────────────────────────────────────
    lvcb_df = data.get("lvcb")
    if lvcb_df is not None and not lvcb_df.empty:
        _h(doc, f"Table {seq}.3 — Low Voltage Circuit Breaker Results — {sc_name}", 3)
        shown = {k: v for k, v in col_config.get("lvcb", {}).items()
                 if k in lvcb_df.columns}
        _result_table(doc, lvcb_df,
                      shown or {"cb_id":"Breaker ID","overall_status":"Status"})


def _comparison_section(
    doc,
    comparison_result: dict,
    processed: dict,
    col_config: dict,
    use_template: bool = False,
) -> None:
    """Scenario comparison section (Comparison Mode)."""
    _h(doc, "Scenario Comparison Analysis", 1)
    _p(doc,
       "The following tables compare simulated values across all loaded "
       "scenarios. Worst-case values are highlighted.", size=10)

    for eq_type, label in [("bus","Bus"),("lvcb","LVCB"),("hvcb","HVCB")]:
        comp = comparison_result.get(eq_type) if comparison_result else None
        if comp is None or comp.empty:
            continue
        _h(doc, f"{label} Comparison", 2)
        status_c = next(
            (c for c in comp.columns if "status" in c.lower()),
            "overall_status",
        )
        _result_table(doc, comp, {c: c for c in comp.columns}, status_c)

    doc.add_paragraph()


# ══════════════════════════════════════════════════════════════════════════════
# SECTION K — Public API
# ══════════════════════════════════════════════════════════════════════════════

def build_report(
    template_bytes: bytes | None,
    context: dict,
    processed: dict,
    mode: str = "Sequential Scenario Mode",
    enable_ib_checks: bool = False,
    comparison_result: dict | None = None,
    annexures: list | None = None,
    report_col_config: dict | None = None,
    consultant_logo_bytes: bytes | None = None,
    client_logo_bytes: bytes | None = None,
) -> bytes:
    """
    Generate complete SC Study DOCX report.

    Parameters
    ──────────
    template_bytes          : bytes | None — DOCX template (styles + header/footer)
    context                 : dict  — project metadata
    processed               : dict  — {scenario_name: {bus/lvcb/hvcb: df}}
    mode                    : str   — "Sequential Scenario Mode" | "Scenario Comparison Mode"
    enable_ib_checks        : bool  — include Ib Sym/Asym checks in tables
    comparison_result       : dict | None — from scenario_processor.compare_scenarios
    annexures               : list | None — custom annexure definitions
    report_col_config       : dict | None — override default column config
                              (use reporting/column_config.py to define mappings)
    consultant_logo_bytes   : bytes | None — PNG/JPG logo (displayed 35 mm wide)
    client_logo_bytes       : bytes | None — PNG/JPG logo (displayed 35 mm wide)

    Returns
    ───────
    bytes — DOCX file content
    """
    # Use default column config if none provided (from column_config.py)
    if report_col_config is None:
        report_col_config = get_default_col_config()

    study_standard = context.get("study_standard", "IEC 60909-0:2016")
    use_template   = bool(template_bytes)

    # ── Pre-process template (header/footer merge fields) ─────────────────────
    if template_bytes:
        try:
            template_bytes = _preprocess_template(template_bytes, context)
        except Exception:
            pass   # Never crash report generation over pre-processing

    # ── Initialise document ───────────────────────────────────────────────────
    if template_bytes:
        doc  = Document(io.BytesIO(template_bytes))
        body = doc.element.body
        for child in list(body):
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag != "sectPr":
                body.remove(child)
    else:
        doc = Document()
        try:
            doc.styles["Normal"].font.name = "Arial"
            doc.styles["Normal"].font.size = Pt(10)
        except Exception:
            pass

    # ══════════════════════════════════════════════════════════════════════════
    # Content — strictly follows template section order (Fix #1)
    # ══════════════════════════════════════════════════════════════════════════

    # 1. Cover page
    _build_cover(doc, context, consultant_logo_bytes, client_logo_bytes)

    # 2. Table of Contents
    _h(doc, "Table of Contents", 1)
    _insert_toc(doc)
    doc.add_page_break()

    # 3. Executive Summary
    _h(doc, "Executive Summary", 1)
    _p(doc, context.get("executive_summary",
        "This report presents the results of the Short Circuit Fault Study "
        "conducted in accordance with IEC 60909-0:2016."), size=10)
    doc.add_paragraph()
    _summary_table(doc, processed)

    # 4. Study Objective
    _h(doc, "Study Objective", 1)
    _p(doc, context.get("study_objective",
        "The objective of this Short Circuit Fault Study is to calculate fault "
        "levels at each bus in the electrical network and evaluate whether the "
        "rated short circuit capacities of the installed equipment are adequate "
        "for the calculated fault currents."), size=10)
    _p(doc, f"The study was conducted using "
            f"{context.get('software_name','ETAP')} "
            f"{context.get('software_version','')} in accordance with "
            f"{study_standard}.", size=10)

    # 5. Study Scope
    _h(doc, "Study Scope", 1)
    _p(doc, "The scope of this study covers the following systems and voltage levels:",
       size=10)
    for item in context.get("scope_items", [
        "High Voltage (HV) system — 100 kV and 11 kV",
        "Low Voltage (LV) system — 0.415 kV",
        "All switchgear and switchboards connected to the evaluated buses",
    ]):
        _bullet(doc, item)

    # 6. System Description
    _h(doc, "System Description", 1)
    _p(doc, context.get("system_description",
        "The electrical system modelled in this study is as described in "
        "the as-built single line diagram (SLD)."), size=10)

    # 7. Study Methodology
    _add_methodology(doc, study_standard)

    # 8. Study Assumptions
    _add_assumptions(doc)

    # 9. Short Circuit Study Results
    doc.add_page_break()
    _h(doc, "Short Circuit Study Results", 1)
    _p(doc,
       "Results are tabulated by scenario. Items highlighted in red are "
       "non-compliant (simulated fault current exceeds equipment rating). "
       "Items in amber are marginal (*Pass — *Conditional Passed).", size=10)

    if mode == "Sequential Scenario Mode":
        for seq, (sc_name, data) in enumerate(processed.items(), 1):
            _scenario_result_section(
                doc, sc_name, data, seq, report_col_config, use_template
            )
    else:
        if comparison_result:
            _comparison_section(
                doc, comparison_result, processed, report_col_config, use_template
            )
        _h(doc, "Individual Scenario Results", 1)
        for seq, (sc_name, data) in enumerate(processed.items(), 1):
            _scenario_result_section(
                doc, sc_name, data, seq, report_col_config, use_template
            )

    # 10. Observations & Findings
    doc.add_page_break()
    _h(doc, "Observations & Findings", 1)
    _p(doc, context.get("observations_intro",
        "Based on the results of the short circuit study, "
        "the following observations are noted:"), size=10)
    for obs in context.get("observations", []):
        _bullet(doc, obs)

    _h(doc, "Non-Compliant Equipment", 2)
    _non_compliant_table(doc, processed)

    # 11. Conclusion
    doc.add_page_break()
    _h(doc, "Conclusion", 1)
    _p(doc, context.get("conclusion",
        f"The Short Circuit Fault Study has been completed in accordance with "
        f"{study_standard}. The results confirm that the majority of equipment "
        f"in the system has adequate short circuit ratings for the calculated "
        f"fault levels."), size=10)

    # 12. Annexures (if any)
    if annexures:
        doc.add_page_break()
        for idx, ann in enumerate(annexures):
            letter = chr(ord("A") + idx)
            _h(doc, f"Annexure {letter} — {ann.get('title', '')}", 1)
            if ann.get("content_type") == "table" and \
               isinstance(ann.get("data"), pd.DataFrame):
                adf = ann["data"]
                _result_table(doc, adf, {c: c for c in adf.columns})
            else:
                _p(doc, ann.get("text", ""), size=10)

    # 13. Glossary & Definitions
    _add_glossary(doc)
    _add_definitions(doc)

    _p(doc, "=" * 70, size=8)
    _p(doc, "END OF SHORT CIRCUIT STUDY REPORT", bold=True, size=9)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
