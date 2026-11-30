# -*- coding: utf-8 -*-
"""
Dermatology Pathology Reporting System - Word Document Generator & Updater
Implements robust Table-based layout for image placeholders and biopsy site alignment.
Handles:
- Exact 1-9 images layout
- For 3 images: 1 row of 3 images, subsequent sections shift up, signatures on Page 1, history on Page 2
- For 4-5 images: 2 rows of 3 images, extra blank placeholders removed, layout preserved
- For 6 images: 2 full rows of 3 images
- For 7-9 images: automatically adds 3rd row, compacts empty lines to ensure signatures stay on Page 1
- Exact alignment of biopsy site labels directly below each respective picture
- Guaranteed Page 1 for signatures and Page 2 for history
"""
import os
import re
import math
import uuid
import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from app.path_manager import backup_before_overwrite, _ensure_writable, atomic_replace_with_retry

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATES_DIR = os.path.join(BASE_DIR, "模板")
PLACEHOLDER_IMG = os.path.join(TEMPLATES_DIR, "placeholder.jpeg")

def count_visual_lines(text, chars_per_line=39.0):
    """Calculate the estimated visual lines of text at 12pt 宋体 on A4 page."""
    if not text or not text.strip():
        return 1
    eff_len = sum(1.0 if ord(c) > 127 else 0.55 for c in text.strip())
    return max(1, math.ceil(eff_len / chars_per_line))

def set_run_font(run, font_name="宋体", size_pt=12, bold=False):
    """Apply East Asian and Latin font formatting to a run."""
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold


def _estimate_sig_width_pt(text, font_size_pt=12.0):
    """Estimate rendered width in pt for CJK/ASCII signature text in 宋体."""
    return sum(font_size_pt * (1.0 if ord(c) > 127 else 0.52) for c in str(text))


def _format_signature_paragraph(doc, p_sig_elem, table0, rep_doc, rev_doc, rep_date):
    """
    Format 报告医生 / 审核医生 / 报告日期 on a single fixed-alignment line using
    Word tab stops so longer doctor names never push the date onto a wrapped line or next page.
    """
    p_sig_obj = docx.text.paragraph.Paragraph(p_sig_elem, doc)
    part1 = f"报告医生：{rep_doc}"
    part2 = f"审核医生：{rev_doc}"
    part3 = f"报告日期：{rep_date}"

    try:
        sec = doc.sections[0]
        printable_pt = (sec.page_width - sec.left_margin - sec.right_margin) / 12700.0
    except Exception:
        printable_pt = 523.3
    max_right_pt = max(420.0, printable_pt - 2.0)

    try:
        t0_width_pt = sum((c.width or 0) for c in table0.rows[0].cells) / 12700.0
    except Exception:
        t0_width_pt = 0.0
    base_right_pt = min(max_right_pt, t0_width_pt if t0_width_pt > 400.0 else 487.5)

    sig_font_pt = 12.0
    tab1_pt = 172.0
    tab2_pt = base_right_pt

    while True:
        w1 = _estimate_sig_width_pt(part1, sig_font_pt)
        w2 = _estimate_sig_width_pt(part2, sig_font_pt)
        w3 = _estimate_sig_width_pt(part3, sig_font_pt)
        tab1_pt = max(172.0, w1 + 14.0)
        needed_right = tab1_pt + w2 + 12.0 + w3
        if needed_right <= max_right_pt:
            tab2_pt = max(base_right_pt, needed_right)
            break
        # Try shifting tab1 left slightly if rep_doc was short before shrinking font
        compact_tab1 = w1 + 12.0
        compact_right = compact_tab1 + w2 + 12.0 + w3
        if compact_right <= max_right_pt:
            tab1_pt = compact_tab1
            tab2_pt = max(base_right_pt, compact_right)
            break
        if sig_font_pt <= 9.0:
            tab1_pt = compact_tab1
            tab2_pt = max_right_pt
            break
        sig_font_pt -= 0.5

    p_sig_obj.clear()
    sig_run = p_sig_obj.add_run(f"{part1}\t{part2}\t{part3}")
    set_run_font(sig_run, "宋体", sig_font_pt)

    pf = p_sig_obj.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.left_indent = Pt(0)
    pf.right_indent = Pt(0)
    pf.first_line_indent = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(15)
    pf.keep_together = True
    pf.widow_control = False
    pf.tab_stops.clear_all()
    pf.tab_stops.add_tab_stop(Pt(round(tab1_pt, 1)), WD_TAB_ALIGNMENT.LEFT)
    pf.tab_stops.add_tab_stop(Pt(round(tab2_pt, 1)), WD_TAB_ALIGNMENT.RIGHT)

def set_cell_margins(cell, top=30, bottom=30, left=30, right=30):
    """Set inner padding of a table cell in dxa (1 pt = 20 dxa)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def remove_extra_separator_above_table(doc, table0):
    """
    Remove floating VML lines (e.g. 直线 2) or borders in paragraphs above Table 0
    to ensure there is no duplicate separator line above the table.
    """
    for p in doc.paragraphs:
        p_elem = p._p
        # If paragraph is above or at table0
        pict_nodes = p_elem.findall('.//' + qn('w:pict'))
        for pict in pict_nodes:
            for child in pict.iter():
                if child.tag.endswith('line'):
                    parent = pict.getparent()
                    if parent is not None:
                        parent.remove(pict)
                    break
        if p_elem.pPr is not None:
            pBdr = p_elem.pPr.find(qn('w:pBdr'))
            if pBdr is not None:
                p_elem.pPr.remove(pBdr)

def set_table0_borders(table):
    """Ensure Table 0 has explicit top border and bottom border (three-line table style) with no duplicates."""
    tblPr = table._tbl.tblPr
    existing_bdr = tblPr.find(qn('w:tblBorders'))
    if existing_bdr is not None:
        tblPr.remove(existing_bdr)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>\n'
        f'  <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>\n'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>\n'
        f'  <w:left w:val="none"/>\n'
        f'  <w:right w:val="none"/>\n'
        f'  <w:insideH w:val="none"/>\n'
        f'  <w:insideV w:val="none"/>\n'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

    # Clean any conflicting cell-level borders on rows
    for row in table.rows:
        for c in row.cells:
            tcPr = c._tc.get_or_add_tcPr()
            tcBorders = tcPr.find(qn('w:tcBorders'))
            if tcBorders is not None:
                tcPr.remove(tcBorders)

def remove_table_borders(table):
    """Remove all grid borders from a table."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>\n'
        f'  <w:top w:val="none"/>\n'
        f'  <w:left w:val="none"/>\n'
        f'  <w:bottom w:val="none"/>\n'
        f'  <w:right w:val="none"/>\n'
        f'  <w:insideH w:val="none"/>\n'
        f'  <w:insideV w:val="none"/>\n'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def ensure_placeholder_image(templates_dir):
    """Ensure placeholder.jpeg exists in templates_dir."""
    target = os.path.join(templates_dir, "placeholder.jpeg")
    if not os.path.exists(target):
        for fn in ["图片数大于等于3.docx", "图片数等于1.docx", "图片数等于2.docx"]:
            p = os.path.join(templates_dir, fn)
            if os.path.exists(p):
                try:
                    d = docx.Document(p)
                    for r in d.part.rels.values():
                        if "image" in str(r.target_ref):
                            with open(target, "wb") as f:
                                f.write(r.target_part.blob)
                            return target
                except Exception:
                    pass
    return target

def generate_report_file(templates_dir, output_path, data):
    """
    Generate Word report docx file adhering strictly to layout specifications.
    """
    image_count = int(data.get("image_count", 1))
    placeholder_img = ensure_placeholder_image(templates_dir)

    # Base template
    if image_count == 1:
        base_tmpl = os.path.join(templates_dir, "图片数等于1.docx")
    elif image_count == 2:
        base_tmpl = os.path.join(templates_dir, "图片数等于2.docx")
    else:
        base_tmpl = os.path.join(templates_dir, "图片数大于等于3.docx")

    if not os.path.exists(base_tmpl):
        raise FileNotFoundError(f"未找到模板文件: {base_tmpl}")

    doc = docx.Document(base_tmpl)
    table0 = doc.tables[0]

    name = data.get("name", "")
    gender = data.get("gender", "")
    age = str(data.get("age", ""))
    if age and not age.endswith(("岁", "月", "日", "天")):
        age += "岁"
    pathology_no = data.get("pathology_no", "")
    sub_date = data.get("submission_date", "")
    inpatient_no = data.get("inpatient_no", "")
    outpatient_no = data.get("outpatient_no", "")
    ref_doc = data.get("referring_doctor", "")
    diag = data.get("clinical_diagnosis", "")

    def format_cell(cell, text):
        cell.text = text
        if cell.paragraphs and cell.paragraphs[0].runs:
            set_run_font(cell.paragraphs[0].runs[0], "宋体", 12)

    # Row 0: 姓名、性别、年龄、病理号
    format_cell(table0.rows[0].cells[0], f"姓名：{name}")
    format_cell(table0.rows[0].cells[1], f"性别：{gender}")
    format_cell(table0.rows[0].cells[2], f"年龄：{age}")
    format_cell(table0.rows[0].cells[3], f"病理号：{pathology_no}")

    # Row 1: 送检单位、科室、送检日期
    send_unit = str(data.get("send_unit") or "本院").strip() or "本院"
    department = str(data.get("department") or "皮肤科").strip() or "皮肤科"
    format_cell(table0.rows[1].cells[0], f"送检单位：{send_unit}")
    format_cell(table0.rows[1].cells[1], f"科室：{department}")
    format_cell(table0.rows[1].cells[2], f"送检日期：{sub_date}")
    if len(table0.rows[1].cells) > 3 and table0.rows[1].cells[3] != table0.rows[1].cells[2]:
        format_cell(table0.rows[1].cells[3], f"送检日期：{sub_date}")

    # Row 2: 住院号、门诊号、送检医生
    format_cell(table0.rows[2].cells[0], f"住院号：{inpatient_no}")
    format_cell(table0.rows[2].cells[1], f"门诊号：{outpatient_no}")
    format_cell(table0.rows[2].cells[2], f"送检医生：{ref_doc}")
    if len(table0.rows[2].cells) > 3 and table0.rows[2].cells[3] != table0.rows[2].cells[2]:
        format_cell(table0.rows[2].cells[3], f"送检医生：{ref_doc}")

    # Row 3: 临床诊断 & 送检部位 (仅1图时送检部位在表0)
    raw_sites = data.get("biopsy_sites", [])
    if isinstance(raw_sites, str):
        biopsy_sites = [s.strip() for s in raw_sites.split(";") if s.strip()]
    elif isinstance(raw_sites, list):
        biopsy_sites = [str(s).strip() for s in raw_sites if str(s).strip()]
    else:
        biopsy_sites = []

    if image_count == 1:
        single_site = biopsy_sites[0] if biopsy_sites else ""
        format_cell(table0.rows[3].cells[0], f"临床诊断：{diag}")
        if len(table0.rows[3].cells) > 1 and table0.rows[3].cells[1] != table0.rows[3].cells[0]:
            format_cell(table0.rows[3].cells[1], f"临床诊断：{diag}")
        format_cell(table0.rows[3].cells[2], f"送检部位：{single_site}")
        if len(table0.rows[3].cells) > 3 and table0.rows[3].cells[3] != table0.rows[3].cells[2]:
            format_cell(table0.rows[3].cells[3], f"送检部位：{single_site}")
    else:
        for c in table0.rows[3].cells:
            format_cell(c, f"临床诊断：{diag}")

    # Ensure Table 0 has top and bottom borders (three-line table style) and remove redundant lines above it
    remove_extra_separator_above_table(doc, table0)
    set_table0_borders(table0)

    # Locate key section paragraphs
    body = doc._body._element
    p_micro_elem = None
    p_diag_elem = None
    p_sig_elem = None
    p_hist_elem = None

    for p in doc.paragraphs:
        t = p.text.strip()
        if "镜下描述：" in t and p_micro_elem is None:
            p_micro_elem = p._p
        elif "病理诊断：" in t and p_diag_elem is None:
            p_diag_elem = p._p
        elif "报告医生：" in t and "审核医生：" in t and p_sig_elem is None:
            p_sig_elem = p._p
        elif t.startswith("病史：") and p_hist_elem is None:
            p_hist_elem = p._p

    # Remove legacy floating elements between Table 0 and "镜下描述："
    table0_elem = table0._tbl
    elements_to_remove = []
    found_table = False
    for child in list(body):
        if child == table0_elem:
            found_table = True
            continue
        if found_table:
            if child == p_micro_elem:
                break
            elements_to_remove.append(child)

    for elem in elements_to_remove:
        body.remove(elem)

    # Clean up empty paragraphs between sections
    for p in list(doc.paragraphs):
        elem = p._p
        if elem in [p_micro_elem, p_diag_elem, p_sig_elem, p_hist_elem]:
            continue
        if not p.text.strip():
            try:
                elem.getparent().remove(elem)
            except Exception:
                pass

    # Insert Image Section right before "镜下描述："
    selected_images = data.get("selected_images") or []
    # Normalize selected_images into a list of file paths indexed 0..image_count-1
    img_paths = [None] * image_count
    if isinstance(selected_images, list):
        for idx, item in enumerate(selected_images):
            if isinstance(item, dict):
                slot = item.get("slot", idx + 1) - 1
                p = item.get("path")
                if 0 <= slot < image_count:
                    img_paths[slot] = p
            elif isinstance(item, str) and idx < image_count:
                img_paths[idx] = item

    if image_count == 1:
        p_img = doc.add_paragraph()
        p_micro_elem.addprevious(p_img._p)
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(4)
        p_img.paragraph_format.space_after = Pt(2)
        r = p_img.add_run()
        img_to_insert = img_paths[0] if (img_paths and img_paths[0] and os.path.exists(img_paths[0])) else placeholder_img
        if os.path.exists(img_to_insert):
            r.add_picture(img_to_insert, width=Pt(185), height=Pt(139))
    else:
        # Table Layout: 2 columns for 2 images; 3 columns for 3 to 9 images
        cols = 2 if image_count == 2 else 3
        col_width_pt = 260 if cols == 2 else 174
        if cols == 2:
            img_w = 175
            img_h = 131
        elif image_count <= 6:
            img_w = 145
            img_h = 109
        else:
            # 7-9 images: compact height so 3 rows fit cleanly on Page 1
            img_w = 135
            img_h = 100

        num_rows_needed = (image_count + cols - 1) // cols

        img_table = doc.add_table(rows=0, cols=cols)
        p_micro_elem.addprevious(img_table._tbl)
        img_table.alignment = WD_TABLE_ALIGNMENT.CENTER
        remove_table_borders(img_table)

        for r_idx in range(num_rows_needed):
            img_row = img_table.add_row()
            lbl_row = img_table.add_row()

            for c_idx in range(cols):
                img_idx = r_idx * cols + c_idx + 1
                cell_img = img_row.cells[c_idx]
                cell_lbl = lbl_row.cells[c_idx]
                cell_img.width = Pt(col_width_pt)
                cell_lbl.width = Pt(col_width_pt)
                set_cell_margins(cell_img, top=10, bottom=4, left=8, right=8)
                set_cell_margins(cell_lbl, top=4, bottom=8, left=8, right=8)

                p_i = cell_img.paragraphs[0]
                p_i.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_i.paragraph_format.space_before = Pt(0)
                p_i.paragraph_format.space_after = Pt(0)
                p_i.paragraph_format.line_spacing = 1.0

                p_l = cell_lbl.paragraphs[0]
                p_l.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_l.paragraph_format.space_before = Pt(0)
                p_l.paragraph_format.space_after = Pt(2)
                p_l.paragraph_format.line_spacing = 1.0

                if img_idx <= image_count:
                    # Insert image (actual or placeholder)
                    run_i = p_i.add_run()
                    chosen_p = img_paths[img_idx - 1] if (img_idx - 1 < len(img_paths) and img_paths[img_idx - 1]) else None
                    img_to_insert = chosen_p if (chosen_p and os.path.exists(chosen_p)) else placeholder_img
                    if os.path.exists(img_to_insert):
                        run_i.add_picture(img_to_insert, width=Pt(img_w), height=Pt(img_h))

                    # Insert site label directly beneath
                    s_name = biopsy_sites[img_idx - 1] if len(biopsy_sites) >= img_idx else ""
                    label_str = f"{img_idx}. {s_name}" if s_name else f"{img_idx}."
                    run_l = p_l.add_run(label_str)
                    set_run_font(run_l, "宋体", 11)
                else:
                    # Omit placeholder for unused slots (e.g. slot 5, 6 when image_count=4)
                    pass

    # Ensure empty line between image section and "镜下描述：" (Requirement 1: 行距固定15磅，图片下固定为一行)
    p_img_spacer = doc.add_paragraph()
    p_micro_elem.addprevious(p_img_spacer._p)
    p_img_spacer.paragraph_format.space_before = Pt(0)
    p_img_spacer.paragraph_format.space_after = Pt(0)
    p_img_spacer.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p_img_spacer.paragraph_format.line_spacing = Pt(15)

    # Reference target lines per image specification:
    # 1.1. 单图: 镜下描述 15行 (含标题), 病理诊断 10行 (含标题)
    # 1.2. 双图: 镜下描述 14行 (含标题), 病理诊断 10行 (含标题)
    # 1.3. 三图: 镜下描述 15行 (含标题), 病理诊断 10行 (含标题)
    # 1.4. 4-6图 (两行): 镜下描述 10行 (含标题), 病理诊断 6行 (含标题)
    # 1.5. 7-9图 (三行): 镜下描述 5行 (含标题), 病理诊断 3行 (含标题)
    if image_count == 1:
        target_micro_lines, target_diag_lines = 15, 10
    elif image_count == 2:
        target_micro_lines, target_diag_lines = 14, 10
    elif image_count == 3:
        target_micro_lines, target_diag_lines = 15, 10
    elif image_count <= 6:
        target_micro_lines, target_diag_lines = 10, 6
    else:
        target_micro_lines, target_diag_lines = 5, 3

    # Format 镜下描述 paragraph
    p_micro_obj = docx.text.paragraph.Paragraph(p_micro_elem, doc)
    p_micro_obj.text = "镜下描述："
    p_micro_obj.paragraph_format.space_before = Pt(0)
    p_micro_obj.paragraph_format.space_after = Pt(0)
    p_micro_obj.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p_micro_obj.paragraph_format.line_spacing = Pt(15)
    if p_micro_obj.runs:
        set_run_font(p_micro_obj.runs[0], "宋体", 12)

    # Populate microscopic description content lines
    raw_micro = str(data.get("microscopic_desc") or "").strip()
    if raw_micro.startswith("镜下描述："):
        raw_micro = raw_micro[len("镜下描述："):].strip()
    elif raw_micro.startswith("镜下描述:"):
        raw_micro = raw_micro[len("镜下描述:"):].strip()

    desc_lines = [l.strip() for l in raw_micro.splitlines() if l.strip()]
    micro_content_visual_lines = 0
    for line in desc_lines:
        p_desc = doc.add_paragraph()
        p_diag_elem.addprevious(p_desc._p)
        p_desc.paragraph_format.space_before = Pt(0)
        p_desc.paragraph_format.space_after = Pt(0)
        p_desc.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_desc.paragraph_format.line_spacing = Pt(15)
        r = p_desc.add_run(line)
        set_run_font(r, "宋体", 12)
        micro_content_visual_lines += count_visual_lines(line)

    total_micro_lines = 1 + micro_content_visual_lines
    pad_micro_lines = max(0, target_micro_lines - total_micro_lines)
    for _ in range(pad_micro_lines):
        p_pad = doc.add_paragraph()
        p_diag_elem.addprevious(p_pad._p)
        p_pad.paragraph_format.space_before = Pt(0)
        p_pad.paragraph_format.space_after = Pt(0)
        p_pad.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_pad.paragraph_format.line_spacing = Pt(15)

    # Format 病理诊断 paragraph (Requirement 1: 换行后写诊断内容)
    p_diag_obj = docx.text.paragraph.Paragraph(p_diag_elem, doc)
    p_diag_obj.text = "病理诊断："
    p_diag_obj.paragraph_format.space_before = Pt(0)
    p_diag_obj.paragraph_format.space_after = Pt(0)
    p_diag_obj.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p_diag_obj.paragraph_format.line_spacing = Pt(15)
    if p_diag_obj.runs:
        set_run_font(p_diag_obj.runs[0], "宋体", 12)

    raw_diag = str(data.get("pathology_diag") or "").strip()
    if raw_diag.startswith("病理诊断："):
        raw_diag = raw_diag[len("病理诊断："):].strip()
    elif raw_diag.startswith("病理诊断:"):
        raw_diag = raw_diag[len("病理诊断:"):].strip()

    diag_lines = [l.strip() for l in raw_diag.splitlines() if l.strip()]
    if not diag_lines and raw_diag:
        diag_lines = [raw_diag]

    diag_content_visual_lines = 0
    for line in diag_lines:
        p_diag_line = doc.add_paragraph()
        p_sig_elem.addprevious(p_diag_line._p)
        p_diag_line.paragraph_format.space_before = Pt(0)
        p_diag_line.paragraph_format.space_after = Pt(0)
        p_diag_line.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_diag_line.paragraph_format.line_spacing = Pt(15)
        r = p_diag_line.add_run(line)
        set_run_font(r, "宋体", 12)
        diag_content_visual_lines += count_visual_lines(line)

    total_diag_lines = 1 + diag_content_visual_lines
    pad_diag_lines = max(0, target_diag_lines - total_diag_lines)
    for _ in range(pad_diag_lines):
        p_pad = doc.add_paragraph()
        p_sig_elem.addprevious(p_pad._p)
        p_pad.paragraph_format.space_before = Pt(0)
        p_pad.paragraph_format.space_after = Pt(0)
        p_pad.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_pad.paragraph_format.line_spacing = Pt(15)

    # Format 报告医生 / 审核医生 / 报告日期 signature paragraph on a single stable line
    rep_doc = data.get("report_doctor") or "张医生"
    rev_doc = data.get("review_doctor") or "李主任"
    rep_date = data.get("report_date")
    if not rep_date:
        import datetime
        rep_date = datetime.date.today().strftime("%Y年%m月%d日")
    _format_signature_paragraph(doc, p_sig_elem, table0, rep_doc, rev_doc, rep_date)

    # Format 病史 paragraph
    p_hist_obj = docx.text.paragraph.Paragraph(p_hist_elem, doc)
    med_hist = data.get("medical_history", "")
    p_hist_obj.text = f"病史：{med_hist}"
    p_hist_obj.paragraph_format.space_before = Pt(4)
    p_hist_obj.paragraph_format.space_after = Pt(4)
    if p_hist_obj.runs:
        set_run_font(p_hist_obj.runs[0], "宋体", 12)

    # Insert explicit page break before "病史：" to guarantee it is on Page 2
    p_pb = doc.add_paragraph()
    p_hist_elem.addprevious(p_pb._p)
    p_pb.paragraph_format.space_before = Pt(0)
    p_pb.paragraph_format.space_after = Pt(0)
    r_pb = p_pb.add_run()
    r_pb.add_break(docx.enum.text.WD_BREAK.PAGE)

    dir_p = os.path.dirname(os.path.abspath(output_path))
    if dir_p:
        os.makedirs(dir_p, exist_ok=True)

    _ensure_writable(output_path, lock_label="报告文件")
    tmp_path = os.path.join(dir_p, f".__derm_tmp_{uuid.uuid4().hex[:10]}.tmp")
    try:
        doc.save(tmp_path)
        if not os.path.isfile(tmp_path) or os.path.getsize(tmp_path) <= 0:
            raise OSError(f"生成报告临时文件为空: {os.path.basename(output_path)}")
        if os.path.exists(output_path):
            backup_before_overwrite(output_path, lock_label="报告文件")
        atomic_replace_with_retry(tmp_path, output_path)
    except (PermissionError, IOError) as pe:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass
        if isinstance(pe, PermissionError) and ("占用" in str(pe) or "正被" in str(pe)):
            raise
        raise PermissionError(
            f"保存报告文件失败（文件可能被 Word/WPS 打开占用或权限不足）: {os.path.basename(output_path)}"
        ) from pe
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass
        raise
    return output_path

def update_report_file(templates_dir, doc_path, data):
    """
    Update report file. Uses generate_report_file to ensure layout consistency.
    """
    return generate_report_file(templates_dir, doc_path, data)


def _set_paragraph_text_preserving_style(p_obj, new_text, default_font="宋体", default_size_pt=12):
    """Replace visible text of a paragraph while keeping existing run styling and non-text XML nodes (e.g. comments)."""
    runs = p_obj.runs
    if runs:
        runs[0].text = new_text
        for extra_r in runs[1:]:
            extra_r.text = ""
    else:
        r = p_obj.add_run(new_text)
        set_run_font(r, default_font, default_size_pt)


def _normalize_biopsy_sites_list(raw_sites):
    if isinstance(raw_sites, str):
        return [s.strip() for s in raw_sites.split(";") if s.strip()]
    if isinstance(raw_sites, list):
        return [str(s).strip() for s in raw_sites if str(s).strip()]
    return []


def _extract_existing_section_style(paras):
    """Capture representative font style from the first non-empty content paragraph in a section."""
    for p in paras:
        if p.runs:
            r0 = p.runs[0]
            return {
                "name": r0.font.name or "宋体",
                "size": r0.font.size or Pt(12),
                "bold": r0.bold,
                "italic": r0.italic,
                "color": r0.font.color.rgb if (r0.font.color and r0.font.color.rgb) else None,
            }
    return None


def _apply_captured_run_style(run, style_info):
    if not style_info:
        set_run_font(run, "宋体", 12)
        return
    run.font.name = style_info["name"]
    run._element.rPr.rFonts.set(qn("w:eastAsia"), style_info["name"])
    run.font.size = style_info["size"]
    if style_info["bold"] is not None:
        run.bold = style_info["bold"]
    if style_info["italic"] is not None:
        run.italic = style_info["italic"]
    if style_info["color"] is not None:
        run.font.color.rgb = style_info["color"]


def _replace_section_paragraphs_in_place(doc, header_p, next_header_p, lines, target_total_lines):
    """
    Replace section content lines between header_p and next_header_p while preserving
    existing paragraph formatting, run fonts/colors, and avoiding full template redraw.
    """
    section_ps = []
    started = False
    for p in list(doc.paragraphs):
        if p._p == header_p._p:
            started = True
            continue
        if started:
            if next_header_p is not None and p._p == next_header_p._p:
                break
            section_ps.append(p)

    style_info = _extract_existing_section_style([p for p in section_ps if p.text.strip()] + [header_p])
    non_empty_lines = [l.strip() for l in (lines or []) if str(l).strip()]
    visual_lines = sum(count_visual_lines(l) for l in non_empty_lines)
    pad_needed = max(0, target_total_lines - (1 + visual_lines))
    desired_texts = non_empty_lines + [""] * pad_needed

    # Update existing paragraphs in place first, then append/remove minimal delta before next_header_p
    for idx, txt in enumerate(desired_texts):
        if idx < len(section_ps):
            _set_paragraph_text_preserving_style(section_ps[idx], txt)
        else:
            new_p = doc.add_paragraph()
            next_header_p._p.addprevious(new_p._p)
            pf = new_p.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(15)
            if txt:
                r = new_p.add_run(txt)
                _apply_captured_run_style(r, style_info)

    for extra_p in section_ps[len(desired_texts):]:
        has_media = bool(
            extra_p._p.findall(".//" + qn("w:drawing"))
            or extra_p._p.findall(".//" + qn("w:pict"))
            or extra_p._p.findall(".//" + qn("w:commentRangeStart"))
        )
        if has_media:
            _set_paragraph_text_preserving_style(extra_p, "")
        else:
            parent = extra_p._p.getparent()
            if parent is not None:
                parent.remove(extra_p._p)


def update_docx_preserving_styles(
    doc_path,
    data,
    update_demographics=True,
    update_report_text=False,
    update_sites=True,
    update_signature=False,
):
    """
    Update specific text fields of an existing .docx in-place via python-docx without rebuilding
    from blank template, preserving external Word fonts, bolding, line spacing, and comments.
    Always calls backup_before_overwrite() before saving.
    """
    if not doc_path or not os.path.exists(doc_path):
        raise FileNotFoundError(f"未找到待更新的 Word 文件: {doc_path}")

    doc = docx.Document(doc_path)
    if not doc.tables:
        raise ValueError(f"Word 文档缺少基本信息表格，无法就地更新: {doc_path}")

    table0 = doc.tables[0]
    age_val = str(data.get("age", "")).strip()
    if age_val and not age_val.endswith(("岁", "月", "日", "天")):
        age_val += "岁"

    biopsy_sites = _normalize_biopsy_sites_list(data.get("biopsy_sites", []))
    image_count = int(data.get("image_count") or 1)

    if update_demographics:
        label_values = {
            "姓名": str(data.get("name", "") or "").strip(),
            "性别": str(data.get("gender", "") or "").strip(),
            "年龄": age_val,
            "病理号": str(data.get("pathology_no", "") or "").strip(),
            "送检单位": str(data.get("send_unit") or "本院").strip() or "本院",
            "科室": str(data.get("department") or "皮肤科").strip() or "皮肤科",
            "送检日期": str(data.get("submission_date", "") or "").strip(),
            "住院号": str(data.get("inpatient_no", "") or "").strip(),
            "门诊号": str(data.get("outpatient_no", "") or "").strip(),
            "送检医生": str(data.get("referring_doctor", "") or "").strip(),
            "临床诊断": str(data.get("clinical_diagnosis", "") or "").strip(),
        }
        if update_sites and image_count == 1:
            label_values["送检部位"] = biopsy_sites[0] if biopsy_sites else ""

        seen_tc = set()
        for row in table0.rows:
            for cell in row.cells:
                tc = cell._tc
                if tc in seen_tc:
                    continue
                seen_tc.add(tc)
                raw_txt = cell.text.strip()
                m = re.match(r"^([^：:]+?)[：:]", raw_txt)
                if not m:
                    continue
                lbl = m.group(1).strip()
                if lbl in label_values and cell.paragraphs:
                    _set_paragraph_text_preserving_style(cell.paragraphs[0], f"{lbl}：{label_values[lbl]}")
                    for extra_p in list(cell.paragraphs)[1:]:
                        parent = extra_p._p.getparent()
                        if parent is not None:
                            parent.remove(extra_p._p)

    if update_sites and len(doc.tables) >= 2:
        seen_tc = set()
        for tbl in doc.tables[1:]:
            for row in tbl.rows:
                for cell in row.cells:
                    tc = cell._tc
                    if tc in seen_tc:
                        continue
                    seen_tc.add(tc)
                    m_site = re.match(r"^(\d+)\s*[.、．]", cell.text.strip())
                    if m_site:
                        idx = int(m_site.group(1))
                        if 1 <= idx <= image_count and cell.paragraphs:
                            s_name = biopsy_sites[idx - 1] if len(biopsy_sites) >= idx else ""
                            label_str = f"{idx}. {s_name}" if s_name else f"{idx}."
                            _set_paragraph_text_preserving_style(cell.paragraphs[0], label_str, default_size_pt=11)

    p_micro = p_diag = p_sig = p_hist = None
    for p in doc.paragraphs:
        t = p.text.strip()
        if (t.startswith("镜下描述：") or t.startswith("镜下描述:")) and p_micro is None:
            p_micro = p
        elif (t.startswith("病理诊断：") or t.startswith("病理诊断:")) and p_diag is None:
            p_diag = p
        elif ("报告医生：" in t or "报告医生:" in t) and "审核医生" in t and p_sig is None:
            p_sig = p
        elif (t.startswith("病史：") or t.startswith("病史:")) and p_hist is None:
            p_hist = p

    if update_demographics and p_hist is not None:
        med_hist = str(data.get("medical_history", "") or "").strip()
        _set_paragraph_text_preserving_style(p_hist, f"病史：{med_hist}")
        # Clean extra plain paragraphs below history header if doctor only had plain trailing lines
        found_hist = False
        for p in list(doc.paragraphs):
            if p._p == p_hist._p:
                found_hist = True
                continue
            if found_hist:
                has_media = bool(
                    p._p.findall(".//" + qn("w:drawing"))
                    or p._p.findall(".//" + qn("w:pict"))
                    or p._p.findall(".//" + qn("w:commentRangeStart"))
                )
                if not has_media:
                    parent = p._p.getparent()
                    if parent is not None:
                        parent.remove(p._p)

    if update_report_text:
        if image_count == 1:
            t_micro, t_diag = 15, 10
        elif image_count == 2:
            t_micro, t_diag = 14, 10
        elif image_count == 3:
            t_micro, t_diag = 15, 10
        elif image_count <= 6:
            t_micro, t_diag = 10, 6
        else:
            t_micro, t_diag = 5, 3

        if p_micro is not None and p_diag is not None:
            _set_paragraph_text_preserving_style(p_micro, "镜下描述：")
            raw_micro = re.sub(r"^镜下描述[：:]\s*", "", str(data.get("microscopic_desc") or "").strip())
            _replace_section_paragraphs_in_place(doc, p_micro, p_diag, raw_micro.splitlines(), t_micro)

        if p_diag is not None and p_sig is not None:
            _set_paragraph_text_preserving_style(p_diag, "病理诊断：")
            raw_diag = re.sub(r"^病理诊断[：:]\s*", "", str(data.get("pathology_diag") or "").strip())
            _replace_section_paragraphs_in_place(doc, p_diag, p_sig, raw_diag.splitlines(), t_diag)

    if (update_report_text or update_signature) and p_sig is not None:
        rep_doc = data.get("report_doctor") or "张医生"
        rev_doc = data.get("review_doctor") or "李主任"
        rep_date = data.get("report_date")
        if not rep_date:
            import datetime
            rep_date = datetime.date.today().strftime("%Y年%m月%d日")
        _format_signature_paragraph(doc, p_sig._p, table0, rep_doc, rev_doc, rep_date)

    _ensure_writable(doc_path, lock_label="报告文件")
    dir_p = os.path.dirname(os.path.abspath(doc_path))
    tmp_path = os.path.join(dir_p, f".__derm_tmp_{uuid.uuid4().hex[:10]}.tmp")
    try:
        doc.save(tmp_path)
        if not os.path.isfile(tmp_path) or os.path.getsize(tmp_path) <= 0:
            raise OSError(f"保存报告临时文件为空: {os.path.basename(doc_path)}")
        backup_before_overwrite(doc_path, lock_label="报告文件")
        atomic_replace_with_retry(tmp_path, doc_path)
    except (PermissionError, IOError) as pe:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass
        if isinstance(pe, PermissionError) and ("占用" in str(pe) or "正被" in str(pe)):
            raise
        raise PermissionError(
            f"保存报告文件失败（文件可能被 Word/WPS 打开占用或权限不足）: {os.path.basename(doc_path)}"
        ) from pe
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass
        raise
    return doc_path
