
import os
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.units import inch


def generate_experience_letter(employee_name, employee_code, department, designation, joining_date):

    project_folder = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

    output_folder = os.path.join(
        project_folder,
        "storage",
        "generated_letters"
    )

    os.makedirs(output_folder, exist_ok=True)

    filename = f"{employee_code}_Experience_Letter.pdf"
    file_path = os.path.join(output_folder, filename)

    document = SimpleDocTemplate(
        file_path,
        pagesize=A4,
        rightMargin=60,
        leftMargin=60,
        topMargin=60,
        bottomMargin=60
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "LetterTitle",
        parent=styles["Title"],
        alignment=TA_CENTER,
        fontSize=18,
        spaceAfter=30
    )

    body_style = ParagraphStyle(
        "LetterBody",
        parent=styles["Normal"],
        fontSize=11,
        leading=20
    )

    content = []

    content.append(Paragraph("EXPERIENCE LETTER", title_style))
    content.append(Spacer(1, 20))

    content.append(Paragraph("To Whomsoever It May Concern,", body_style))
    content.append(Spacer(1, 20))

    letter_text = f"""
    This is to certify that <b>{employee_name}</b> (Employee ID:
    <b>{employee_code}</b>) worked in our organization in the
    <b>{department}</b> department as a <b>{designation}</b>.
    The employee joined our organization on <b>{joining_date}</b>.
    We wish them success in their future endeavors.
    """

    content.append(Paragraph(letter_text, body_style))
    content.append(Spacer(1, 40))

    content.append(Paragraph("Authorized Signatory", body_style))
    content.append(Paragraph("HR Department", body_style))

    document.build(content)

    return file_path
