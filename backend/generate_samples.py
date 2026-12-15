from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUTPUT_DIR = Path(__file__).parent / "samples"


def add_field(paragraph, instruction, result=""):
    """Insert a native Word field, including its instruction and cached result."""
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    run._r.append(begin)

    instruction_run = paragraph.add_run()
    instruction_text = OxmlElement("w:instrText")
    instruction_text.set(qn("xml:space"), "preserve")
    instruction_text.text = f" {instruction} "
    instruction_run._r.append(instruction_text)

    separate_run = paragraph.add_run()
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    separate_run._r.append(separate)
    if result:
        paragraph.add_run(result)

    end_run = paragraph.add_run()
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    end_run._r.append(end)


def set_cell_shading(cell, fill):
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)
    properties.append(shading)


def set_cell_text(cell, text, *, bold=False, color=None):
    cell.text = ""
    paragraph = cell.paragraphs[0]
    run = paragraph.add_run(text)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_title(document, title, subtitle):
    heading = document.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = heading.add_run(title)
    run.bold = True
    run.font.size = Pt(24)
    run.font.color.rgb = RGBColor(31, 78, 121)

    subheading = document.add_paragraph()
    subheading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subheading.add_run(subtitle).italic = True


def add_running_header(document, text):
    for section in document.sections:
        paragraph = section.header.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = paragraph.add_run(text)
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(100, 116, 139)


def create_quote(path):
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    add_running_header(document, "NORTHSTAR SYSTEMS  |  CONFIDENTIAL")
    add_title(document, "ENTERPRISE SALES QUOTE", "Prepared exclusively for {{ACCOUNT_NAME}}")

    details = document.add_table(rows=3, cols=2)
    details.style = "Light Shading Accent 1"
    values = [
        ("Customer", "{{ACCOUNT_NAME}}"),
        ("Opportunity", "{{OPPORTUNITY_NAME}}"),
        ("Quote valid through", "{{QUOTE_EXPIRATION_DATE \\# \"MMMM d, yyyy\"}}"),
    ]
    for row, (label, value) in zip(details.rows, values):
        set_cell_text(row.cells[0], label, bold=True)
        set_cell_text(row.cells[1], value)

    document.add_paragraph()
    document.add_heading("Executive Summary", level=1)
    document.add_paragraph(
        "Northstar Systems is pleased to provide this proposal for "
        "{{ACCOUNT_NAME}}. The proposed investment is "
        "{{OPPORTUNITY_AMOUNT \\# Currency}} for an initial term of "
        "{{CONTRACT_TERM_MONTHS}} months."
    )

    document.add_heading("Proposed Solution", level=1)
    document.add_paragraph(
        "Our enterprise package combines a secure customer data platform, "
        "workflow automation, and dedicated onboarding support."
    )

    document.add_heading("Investment Detail", level=1)
    document.add_paragraph("{{TableStart:OppLineItems}}")
    line_items = document.add_table(rows=1, cols=4)
    line_items.style = "Table Grid"
    headers = ("Product / Service", "Quantity", "Unit Price", "Extended")
    for cell, label in zip(line_items.rows[0].cells, headers):
        set_cell_text(cell, label, bold=True, color=(255, 255, 255))
        set_cell_shading(cell, "1F4E79")

    item = line_items.add_row().cells
    set_cell_text(item[0], "{{PRODUCT_NAME}}")
    set_cell_text(item[1], "{{QUANTITY}}")
    set_cell_text(item[2], "{{UNIT_PRICE \\# Currency}}")
    set_cell_text(item[3], "{{LINE_TOTAL \\# Currency}}")
    document.add_paragraph("{{TableStart:Discounts}}")
    document.add_paragraph("Included discount: {{DISCOUNT_NAME}} — {{DISCOUNT_AMOUNT \\# Currency}}")
    document.add_paragraph("{{TableEnd:Discounts}}")
    document.add_paragraph("{{TableEnd:OppLineItems}}")

    document.add_heading("Commercial Terms", level=1)
    terms = document.add_paragraph()
    terms.add_run("Payment terms: ").bold = True
    terms.add_run("Net {{PAYMENT_TERMS_DAYS}} days from invoice date.")
    document.add_paragraph(
        "This quote is valid through {{QUOTE_EXPIRATION_DATE}} and is subject "
        "to the terms of the applicable Master Services Agreement."
    )

    document.add_heading("Approval", level=1)
    document.add_paragraph("{{TableStart:Approvers}}")
    document.add_paragraph("Customer signatory: {{SIGNER_NAME}} ({{SIGNER_TITLE}})")
    document.add_paragraph("{{TableEnd:Approvers}}")
    document.add_paragraph()
    document.add_paragraph("Authorized customer signature: __________________________")
    document.add_paragraph("Date: ____________________")

    native_clause = document.add_paragraph()
    native_clause.add_run("Renewal status: ")
    add_field(
        native_clause,
        'IF AUTO_RENEW = true "This agreement renews automatically." "This agreement does not auto-renew."',
        "This agreement renews automatically.",
    )
    document.save(path)


def create_msa(path):
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    add_running_header(document, "NORTHSTAR SYSTEMS  |  MASTER SERVICES AGREEMENT")
    add_title(document, "MASTER SERVICES AGREEMENT", "Effective {{EFFECTIVE_DATE}}")

    document.add_paragraph(
        "This Master Services Agreement (the “Agreement”) is entered into by "
        "Northstar Systems, Inc. (“Provider”) and {{ACCOUNT_NAME}} (“Customer”)."
    )
    document.add_heading("1. Services and Fees", level=1)
    document.add_paragraph(
        "Provider will make the services described in the applicable Order Form "
        "available to Customer. The initial annual fee is "
        "{{ANNUAL_FEE \\# Currency}}."
    )

    document.add_heading("2. Term and Renewal", level=1)
    document.add_paragraph(
        "The initial term begins on {{EFFECTIVE_DATE}} and continues for "
        "{{INITIAL_TERM_MONTHS}} months."
    )
    document.add_paragraph(
        '{{TableStart:RenewalTerms}}{{TableStart:AutoRenewal}}'
    )
    document.add_paragraph(
        "Unless either party gives at least {{NON_RENEWAL_NOTICE_DAYS}} days’ "
        "written notice, this Agreement will renew for successive "
        "{{RENEWAL_TERM_MONTHS}} month terms."
    )
    document.add_paragraph("{{TableEnd:AutoRenewal}}{{TableEnd:RenewalTerms}}")

    conditional = document.add_paragraph()
    conditional.add_run("Data processing: ")
    add_field(
        conditional,
        'IF PROCESSING_REGION = "EU" "The EU Data Processing Addendum applies." "The standard Data Processing Addendum applies."',
        "The standard Data Processing Addendum applies.",
    )

    document.add_heading("3. Confidentiality", level=1)
    document.add_paragraph(
        "Each party will protect the other party’s Confidential Information "
        "using reasonable safeguards and will use it only to perform under this Agreement."
    )
    document.add_heading("4. Limitation of Liability", level=1)
    document.add_paragraph(
        "Except for the exclusions stated below, each party’s aggregate "
        "liability will not exceed the fees paid or payable in the twelve months "
        "before the event giving rise to liability."
    )

    liability = document.add_paragraph()
    liability.add_run("Enhanced liability cap: ")
    add_field(
        liability,
        'IF HAS_ENHANCED_LIABILITY_CAP = true "The enhanced cap in the Order Form applies to Customer." "The standard liability cap applies."',
        "The standard liability cap applies.",
    )

    document.add_heading("5. Signatures", level=1)
    signature_table = document.add_table(rows=3, cols=2)
    signature_table.style = "Table Grid"
    rows = [
        ("PROVIDER", "CUSTOMER"),
        ("By: __________________________", "By: __________________________"),
        ("Name / Title: {{PROVIDER_SIGNER}}", "Name / Title: {{CUSTOMER_SIGNER}}"),
    ]
    for row_index, (row, labels) in enumerate(zip(signature_table.rows, rows)):
        for cell, label in zip(row.cells, labels):
            set_cell_text(cell, label, bold=(row_index == 0))
            if row_index == 0:
                set_cell_shading(cell, "D9EAF7")

    document.save(path)


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    quote_path = OUTPUT_DIR / "Enterprise_Sales_Quote.docx"
    msa_path = OUTPUT_DIR / "MSA_Contract.docx"
    create_quote(quote_path)
    create_msa(msa_path)
    print(f"Generated {quote_path}")
    print(f"Generated {msa_path}")


if __name__ == "__main__":
    main()
