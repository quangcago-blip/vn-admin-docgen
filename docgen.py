import argparse
import json
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt


def set_cell_no_border(cell):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tcBorders>"
    )
    tc_pr.append(tc_borders)


def add_run(paragraph, text, size=14, bold=False, italic=False):
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:eastAsia"), "Times New Roman")
    return run


def generate_document(data, output_path):
    doc = Document()

    # Configure A4 page & margins per Decree 30/2020/NĐ-CP
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(20)
    section.bottom_margin = Mm(20)
    section.left_margin = Mm(30)
    section.right_margin = Mm(15)

    # Header Table: Issuing Agency (Left) & National Motto (Right)
    header_table = doc.add_table(rows=1, cols=2)
    header_table.autofit = False
    header_table.columns[0].width = Mm(70)
    header_table.columns[1].width = Mm(95)

    left_cell = header_table.cell(0, 0)
    right_cell = header_table.cell(0, 1)
    set_cell_no_border(left_cell)
    set_cell_no_border(right_cell)

    p_parent = left_cell.paragraphs[0]
    p_parent.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_parent.paragraph_format.space_after = Pt(2)
    add_run(p_parent, data.get("parent_agency", "").upper(), size=12, bold=False)

    p_agency = left_cell.add_paragraph()
    p_agency.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_agency.paragraph_format.space_after = Pt(2)
    add_run(p_agency, data.get("issuing_agency", "").upper(), size=12, bold=True)

    p_line_l = left_cell.add_paragraph()
    p_line_l.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_line_l.paragraph_format.space_after = Pt(4)
    add_run(p_line_l, "──────────", size=10, bold=True)

    p_num = left_cell.add_paragraph()
    p_num.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p_num, f"Số: {data.get('doc_number', '.../...')}", size=13)

    p_motto1 = right_cell.paragraphs[0]
    p_motto1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_motto1.paragraph_format.space_after = Pt(2)
    add_run(p_motto1, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", size=12, bold=True)

    p_motto2 = right_cell.add_paragraph()
    p_motto2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_motto2.paragraph_format.space_after = Pt(2)
    add_run(p_motto2, "Độc lập - Tự do - Hạnh phúc", size=13, bold=True)

    p_line_r = right_cell.add_paragraph()
    p_line_r.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_line_r.paragraph_format.space_after = Pt(4)
    add_run(p_line_r, "────────────────────", size=10, bold=True)

    p_date = right_cell.add_paragraph()
    p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p_date, data.get("date_line", ""), size=13, italic=True)

    # Document Title / Subject
    if data.get("doc_type"):
        p_type = doc.add_paragraph()
        p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_type.paragraph_format.space_before = Pt(14)
        p_type.paragraph_format.space_after = Pt(4)
        add_run(p_type, data["doc_type"].upper(), size=14, bold=True)

    p_subj = doc.add_paragraph()
    p_subj.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_subj.paragraph_format.space_before = Pt(6)
    p_subj.paragraph_format.space_after = Pt(12)
    add_run(p_subj, data.get("subject", ""), size=14, bold=True)

    # Recipients (Kính gửi)
    if data.get("to"):
        p_to = doc.add_paragraph()
        p_to.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_to.paragraph_format.space_after = Pt(12)
        add_run(p_to, f"Kính gửi: {data['to']}", size=14)

    # Body Paragraphs
    for para_text in data.get("body", []):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Cm(1.27)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(6)
        add_run(p, para_text, size=14)

    # Footer Table: Nơi nhận (Left) & Signature Block (Right)
    footer_table = doc.add_table(rows=1, cols=2)
    footer_table.autofit = False
    footer_table.columns[0].width = Mm(85)
    footer_table.columns[1].width = Mm(80)

    f_left = footer_table.cell(0, 0)
    f_right = footer_table.cell(0, 1)
    set_cell_no_border(f_left)
    set_cell_no_border(f_right)

    p_rec_title = f_left.paragraphs[0]
    p_rec_title.paragraph_format.space_before = Pt(12)
    p_rec_title.paragraph_format.space_after = Pt(2)
    add_run(p_rec_title, "Nơi nhận:", size=12, bold=True, italic=True)

    for recipient in data.get("cc", []):
        p_rec = f_left.add_paragraph()
        p_rec.paragraph_format.space_after = Pt(1)
        add_run(p_rec, f"- {recipient};", size=11)

    p_role = f_right.paragraphs[0]
    p_role.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_role.paragraph_format.space_before = Pt(12)
    p_role.paragraph_format.space_after = Pt(48)
    add_run(p_role, data.get("signer_role", "").upper(), size=13, bold=True)

    p_signer = f_right.add_paragraph()
    p_signer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p_signer, data.get("signer_name", ""), size=14, bold=True)

    doc.save(output_path)
    print(f"Generated document saved to: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Vietnamese Administrative Docx Generator")
    parser.add_argument("--input", required=True, help="Path to input JSON file")
    parser.add_argument("--output", default="output.docx", help="Path to output DOCX file")
    args = parser.parse_args()

    with open(args.input, "r", encoding="utf-8") as f:
        payload = json.load(f)

    generate_document(payload, args.output)
