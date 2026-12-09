
import os
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.units import mm

def generate_salary_slip(employee, salary):

    output_folder = "storage/generated_letters"
    os.makedirs(output_folder, exist_ok=True)

    employee_code = employee["EmployeeCode"]
    month = salary["SalaryMonth"]
    year = salary["SalaryYear"]

    file_path = os.path.join(
        output_folder,
        f"{employee_code}_Salary_Slip_{month}_{year}.pdf"
    )

    basic = float(salary["BasicSalary"])
    hra = float(salary["HRA"] or 0)
    allowances = float(salary["Allowances"] or 0)
    deductions = float(salary["Deductions"] or 0)

    gross_salary = basic + hra + allowances
    net_salary = gross_salary - deductions

    pdf = canvas.Canvas(file_path, pagesize=A4)
    width, height = A4

    y = height - 30 * mm

    pdf.setFont("Helvetica-Bold", 20)
    pdf.drawCentredString(width / 2, y, "SALARY SLIP")

    y -= 20 * mm
    pdf.setFont("Helvetica", 11)

    pdf.drawString(25 * mm, y, f"Employee Code: {employee_code}")
    y -= 8 * mm
    pdf.drawString(25 * mm, y, f"Employee Name: {employee['FirstName']} {employee['LastName']}")
    y -= 8 * mm
    pdf.drawString(25 * mm, y, f"Department: {employee['Department']}")
    y -= 8 * mm
    pdf.drawString(25 * mm, y, f"Designation: {employee['Designation']}")
    y -= 8 * mm
    pdf.drawString(25 * mm, y, f"Salary Month: {month}/{year}")

    y -= 15 * mm
    pdf.setFont("Helvetica-Bold", 12)
    pdf.drawString(25 * mm, y, "Earnings")
    pdf.drawString(115 * mm, y, "Amount (INR)")

    pdf.setFont("Helvetica", 11)
    y -= 9 * mm

    for label, amount in [
        ("Basic Salary", basic),
        ("HRA", hra),
        ("Allowances", allowances)
    ]:
        pdf.drawString(25 * mm, y, label)
        pdf.drawRightString(155 * mm, y, f"{amount:,.2f}")
        y -= 8 * mm

    pdf.drawString(25 * mm, y, "Gross Salary")
    pdf.drawRightString(155 * mm, y, f"{gross_salary:,.2f}")

    y -= 12 * mm
    pdf.drawString(25 * mm, y, "Deductions")
    pdf.drawRightString(155 * mm, y, f"{deductions:,.2f}")

    y -= 12 * mm
    pdf.setFont("Helvetica-Bold", 13)
    pdf.drawString(25 * mm, y, "Net Salary")
    pdf.drawRightString(155 * mm, y, f"{net_salary:,.2f}")

    pdf.save()

    return file_path
