\
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pathlib import Path
from datetime import datetime
import re
import uuid


def get_field(data: dict, *names, default=""):
    for name in names:
        if name in data and data[name] not in [None, ""]:
            return str(data[name]).strip()
    return default


def is_yes(value: str) -> bool:
    return str(value).strip().lower() in ["yes", "true", "y", "1"]


def parse_seller_form_text(raw_text: str) -> dict:
    known_fields = [
        "Subject", "Auto Score", "Risk Result", "Kill Switch Status", "System Recommendation",
        "Seller Company Name", "Contact Person Position", "Email Domain", "Phone Whatsapp",
        "Seller Cis Given", "Seller Cis File", "Declared Role", "Title Holder Name",
        "Products Claimed", "Physical Product Location", "Story Consistent",
        "Hesitation Basic Questions", "Identity Red Flag", "Identity Red Flag Explanation",
        "Product Type", "Quantity Available Now", "Specification Provided", "Product Status",
        "Terminal Name Specific", "Tank Storage Details", "Verification Access Offered",
        "Documents Seen", "Product Feels Real", "Terminal Verifiable", "Product Red Flag",
        "Product Red Flag Details", "Procedure Upload", "Procedure Text", "Procedure Summary",
        "Buyer Verify Timing", "Buyer Pay Timing", "Payment Method", "Payment Method Other",
        "Upfront Payments Required", "Upfront Payment Explanation", "Sgs Before Payment",
        "Tradable Procedure", "Balanced Risk", "Procedure Red Flag", "Procedure Red Flag Details",
        "Pop Documents Offered", "Documents Independently Verified", "Atv Addressable",
        "Documents Match", "Documents Credible", "Documents Red Flag", "Documents Red Flag Details",
        "Issuing Bank", "Receiving Bank", "Instrument Type", "Payment Trigger",
        "Partial Drawdowns Allowed", "Payment After Sgs", "Bank Reputable", "Structure Executable",
        "Banking Red Flag", "Banking Red Flag Details", "Loading Port", "Discharge Port",
        "Delivery Terms", "Estimated Timeline", "Logistics Contact Provided",
        "Vessel Shipping Clarity", "Operationally Realistic", "Execution Red Flag",
        "Execution Red Flag Details", "Kill Switches", "Management Final Decision", "Management Notes",
    ]

    lines = raw_text.splitlines()
    data = {}
    current_key = None
    buffer = []
    field_pattern = re.compile(r"^(.+?):\s*$")

    def save_current():
        nonlocal current_key, buffer
        if current_key:
            data[current_key] = "\n".join(buffer).strip()
        buffer = []

    for line in lines:
        stripped = line.strip()
        match = field_pattern.match(stripped)
        if match and match.group(1) in known_fields:
            save_current()
            current_key = match.group(1)
        else:
            if current_key:
                buffer.append(line)

    save_current()
    return data


def analyse_submission(data: dict) -> dict:
    high_risks = []
    medium_risks = []
    positives = []

    seller_cis = get_field(data, "Seller Cis Given")
    docs_seen = get_field(data, "Documents Seen")
    terminal_verifiable = get_field(data, "Terminal Verifiable")
    docs_verified = get_field(data, "Documents Independently Verified")
    atv_addressable = get_field(data, "Atv Addressable")
    docs_match = get_field(data, "Documents Match")
    tradable_procedure = get_field(data, "Tradable Procedure")
    balanced_risk = get_field(data, "Balanced Risk")
    structure_executable = get_field(data, "Structure Executable")
    upfront_payment = get_field(data, "Upfront Payments Required")
    kill_switches = get_field(data, "Kill Switches")
    logistics_contact = get_field(data, "Logistics Contact Provided")
    vessel_shipping = get_field(data, "Vessel Shipping Clarity")
    sgs_before_payment = get_field(data, "Sgs Before Payment")
    payment_method = get_field(data, "Payment Method")
    product_status = get_field(data, "Product Status")
    delivery_terms = get_field(data, "Delivery Terms")
    loading_port = get_field(data, "Loading Port")
    discharge_port = get_field(data, "Discharge Port")

    if is_yes(upfront_payment):
        high_risks.append("Upfront payment or pre-verification cost indicated.")

    if kill_switches and kill_switches.lower() not in ["none", "none triggered", "no kill switch triggered", "na", "n/a"]:
        high_risks.append(f"Kill switch issue recorded: {kill_switches}")

    if not is_yes(seller_cis):
        high_risks.append("Seller CIS has not been provided.")

    if docs_seen.lower() in ["none", "na", "n/a", ""]:
        high_risks.append("No seller/product documents have been seen.")

    if not is_yes(terminal_verifiable):
        high_risks.append("Terminal or storage position is not independently verifiable.")

    if not is_yes(docs_verified):
        high_risks.append("Documents have not been independently verified.")

    if not is_yes(structure_executable):
        high_risks.append("Transaction structure is not currently executable based on submitted information.")

    if not is_yes(atv_addressable):
        medium_risks.append("ATV/ATA is not currently addressable to buyer inspector, terminal or verification desk.")

    if not is_yes(docs_match):
        medium_risks.append("Documents do not currently match or have not been cross-checked.")

    if not is_yes(tradable_procedure):
        medium_risks.append("Procedure is not presently assessed as tradable.")

    if not is_yes(balanced_risk):
        medium_risks.append("Procedure is not balanced from a buyer-risk perspective.")

    if not is_yes(logistics_contact):
        medium_risks.append("No logistics contact has been provided.")

    if not is_yes(vessel_shipping):
        medium_risks.append("Vessel/shipping clarity has not been provided.")

    payment_upper = payment_method.upper()
    if ("MT760" in payment_upper or "SBLC" in payment_upper or "LC" in payment_upper) and not is_yes(sgs_before_payment):
        medium_risks.append("Financial instrument appears before full SGS/product verification.")

    if "cif" in product_status.lower() and ("ttt" in delivery_terms.lower() or "ttv" in delivery_terms.lower()):
        medium_risks.append("Commercial structure requires clarification: product status suggests CIF/in transit while delivery terms indicate TTT/TTV.")

    if loading_port and discharge_port and loading_port.lower() not in ["na", "n/a", "none"]:
        positives.append(f"Loading/discharge route declared: {loading_port} to {discharge_port}.")

    if not is_yes(upfront_payment):
        positives.append("No upfront payment was declared in the submission.")

    if is_yes(get_field(data, "Specification Provided")):
        positives.append("Product specification was declared as provided.")

    if is_yes(get_field(data, "Story Consistent")):
        positives.append("Initial commercial story was marked as consistent.")

    if len(high_risks) >= 3:
        decision = "HOLD / DD ONLY"
        risk_level = "HIGH"
    elif len(high_risks) >= 1:
        decision = "CONDITIONAL / REQUEST DOCUMENTS"
        risk_level = "MEDIUM-HIGH"
    elif len(medium_risks) >= 3:
        decision = "CONDITIONAL / REQUEST DOCUMENTS"
        risk_level = "MEDIUM"
    else:
        decision = "PASS / PROCEED TO SPA-DD"
        risk_level = "LOW-MEDIUM"

    if any("Upfront payment" in item for item in high_risks):
        decision = "STOP / REJECT"
        risk_level = "CRITICAL"

    return {
        "decision": decision,
        "risk_level": risk_level,
        "high_risks": high_risks,
        "medium_risks": medium_risks,
        "positives": positives,
    }


def add_heading(document, text, level=1):
    heading = document.add_heading(text, level=level)
    for run in heading.runs:
        run.font.name = "Arial"
        run.font.size = Pt(13 if level == 1 else 11)
        run.bold = True
    return heading


def add_paragraph(document, text):
    paragraph = document.add_paragraph()
    run = paragraph.add_run(str(text))
    run.font.name = "Arial"
    run.font.size = Pt(10)
    return paragraph


def add_table(document, rows):
    table = document.add_table(rows=1, cols=2)
    table.style = "Table Grid"

    table.rows[0].cells[0].text = "Item"
    table.rows[0].cells[1].text = "Details"

    for item, detail in rows:
        cells = table.add_row().cells
        cells[0].text = str(item or "")
        cells[1].text = str(detail or "")

    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = "Arial"
                    run.font.size = Pt(9)

    return table


def generate_seller_dd_report_docx(data: dict, output_dir: str) -> dict:
    analysis = analyse_submission(data)

    seller_name = get_field(data, "Seller Company Name", default="Unknown Seller")
    product_type = get_field(data, "Product Type", "Products Claimed", default="Not stated")
    quantity = get_field(data, "Quantity Available Now", default="Not stated")
    delivery_terms = get_field(data, "Delivery Terms", default="Not stated")
    terminal = get_field(data, "Terminal Name Specific", default="Not stated")
    report_id = str(uuid.uuid4())[:8].upper()
    today = datetime.utcnow().strftime("%d %B %Y")

    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)

    safe_seller = re.sub(r"[^A-Za-z0-9]+", "_", seller_name).strip("_")[:50] or "Seller"
    filename = f"Seller_DD_Report_{safe_seller}_{report_id}.docx"
    file_path = output_path / filename

    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("LANKOM PETROLEUM")
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(18)

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run("Seller Due Diligence Report")
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(14)

    document.add_paragraph("")

    add_table(document, [
        ("Report ID", report_id),
        ("Report Date", today),
        ("Seller", seller_name),
        ("Product", product_type),
        ("Quantity", quantity),
        ("Delivery Terms", delivery_terms),
        ("Declared Terminal / Location", terminal),
        ("DD Decision", analysis["decision"]),
        ("Risk Level", analysis["risk_level"]),
    ])

    add_heading(document, "1. Executive Summary")
    add_paragraph(
        document,
        f"Based on the information submitted, the seller file is assessed as {analysis['decision']} with an overall risk level of {analysis['risk_level']}. "
        "The file should not be treated as bankable or execution-ready until the outstanding verification items have been cleared."
    )

    if analysis["decision"] in ["HOLD / DD ONLY", "STOP / REJECT", "CONDITIONAL / REQUEST DOCUMENTS"]:
        add_paragraph(
            document,
            "No buyer-side ICPO, CIS, POF, BCL, SBLC, MT760, LC, TSA/CPA, bank coordinates or sensitive buyer documents should be released until seller authority, product position and verification access have been independently confirmed."
        )

    add_heading(document, "2. Seller Identity Review")
    add_table(document, [
        ("Seller Company Name", get_field(data, "Seller Company Name")),
        ("Contact / Position", get_field(data, "Contact Person Position")),
        ("Email / Domain", get_field(data, "Email Domain")),
        ("Phone / WhatsApp", get_field(data, "Phone Whatsapp")),
        ("Declared Role", get_field(data, "Declared Role")),
        ("Title Holder Name", get_field(data, "Title Holder Name")),
        ("Seller CIS Provided", get_field(data, "Seller Cis Given")),
        ("Identity Red Flag", get_field(data, "Identity Red Flag")),
    ])

    add_heading(document, "3. Product and Logistics Review")
    add_table(document, [
        ("Product Claimed", get_field(data, "Products Claimed")),
        ("Product Type", get_field(data, "Product Type")),
        ("Quantity Available Now", get_field(data, "Quantity Available Now")),
        ("Specification Provided", get_field(data, "Specification Provided")),
        ("Product Status", get_field(data, "Product Status")),
        ("Physical Product Location", get_field(data, "Physical Product Location")),
        ("Terminal Name", get_field(data, "Terminal Name Specific")),
        ("Tank Storage Details", get_field(data, "Tank Storage Details")),
        ("Loading Port", get_field(data, "Loading Port")),
        ("Discharge Port", get_field(data, "Discharge Port")),
        ("Estimated Timeline", get_field(data, "Estimated Timeline")),
        ("Logistics Contact Provided", get_field(data, "Logistics Contact Provided")),
        ("Vessel / Shipping Clarity", get_field(data, "Vessel Shipping Clarity")),
    ])

    add_heading(document, "4. Procedure and Payment Review")
    add_table(document, [
        ("Buyer Verification Timing", get_field(data, "Buyer Verify Timing")),
        ("Buyer Payment Timing", get_field(data, "Buyer Pay Timing")),
        ("Payment Method", get_field(data, "Payment Method")),
        ("Upfront Payments Required", get_field(data, "Upfront Payments Required")),
        ("SGS Before Payment", get_field(data, "Sgs Before Payment")),
        ("Tradable Procedure", get_field(data, "Tradable Procedure")),
        ("Balanced Risk", get_field(data, "Balanced Risk")),
        ("Structure Executable", get_field(data, "Structure Executable")),
        ("Payment After SGS", get_field(data, "Payment After Sgs")),
    ])

    procedure_text = get_field(data, "Procedure Text")
    if procedure_text:
        add_heading(document, "5. Submitted Procedure")
        add_paragraph(document, procedure_text)

    add_heading(document, "6. Positive Indicators")
    if analysis["positives"]:
        for item in analysis["positives"]:
            add_paragraph(document, f"• {item}")
    else:
        add_paragraph(document, "No material positive indicators were recorded beyond initial seller engagement.")

    add_heading(document, "7. High-Risk Findings")
    if analysis["high_risks"]:
        for item in analysis["high_risks"]:
            add_paragraph(document, f"• {item}")
    else:
        add_paragraph(document, "No high-risk findings were automatically identified.")

    add_heading(document, "8. Medium-Risk Findings")
    if analysis["medium_risks"]:
        for item in analysis["medium_risks"]:
            add_paragraph(document, f"• {item}")
    else:
        add_paragraph(document, "No medium-risk findings were automatically identified.")

    add_heading(document, "9. Required Documents Before Progression")
    required_docs = [
        "Seller CIS and full corporate profile.",
        "Fresh company registry extract and proof of registered office.",
        "Authorised signatory ID, board resolution or power of attorney.",
        "Mandate, allocation or title-holder authority confirming seller’s right to sell the product.",
        "Exact product status confirmation: in tank, in transit, on vessel, or pending allocation.",
        "Terminal name, tank/storage route, terminal verification path or vessel/Q88 details.",
        "ATV/ATA addressed to buyer-nominated SGS/Intertek or terminal verification desk.",
        "Recent SGS/Intertek Q&Q report, product passport/specification and certificate of origin.",
        "Clear payment sequence confirming no hard financial instrument before verifiable POP.",
        "Final SPA procedure aligned with terminal/vessel operational reality.",
    ]
    for item in required_docs:
        add_paragraph(document, f"• {item}")

    add_heading(document, "10. Internal Decision")
    add_paragraph(
        document,
        f"The internal DD decision is {analysis['decision']}. "
        "The seller may remain under review, but should not be presented to buyers as verified, bankable or execution-ready until the required documents and verification routes have been received and checked."
    )

    document.add_paragraph("")
    footer = document.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run("Prepared for internal commercial and compliance review.")
    run.italic = True
    run.font.name = "Arial"
    run.font.size = Pt(9)

    document.save(file_path)

    return {
        "filename": filename,
        "path": str(file_path),
        "decision": analysis["decision"],
        "risk_level": analysis["risk_level"],
        "high_risks": analysis["high_risks"],
        "medium_risks": analysis["medium_risks"],
    }
