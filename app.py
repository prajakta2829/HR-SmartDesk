
from flask import Flask, render_template, request, redirect, send_file, url_for
from services.salary_slip_generator import generate_salary_slip
from database.db_connection import get_connection
from services.letter_generator import generate_experience_letter
from openpyxl import Workbook
from io import BytesIO
import os
from werkzeug.utils import secure_filename

app = Flask(__name__)

# Document Upload Configuration
UPLOAD_FOLDER = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "storage",
    "employee_documents"
)

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

ALLOWED_EXTENSIONS = {"pdf", "jpg", "jpeg", "png", "docx"}

# Check Allowed Document Types
def allowed_file(filename):
    return (
        "." in filename
        and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS
    )


# 1. Dashboard
@app.route("/")
def home():

    total_employees = 0
    active_employees = 0
    new_joinings = 0
    pending_documents = 0
    pending_requests = 0
    exits_in_progress = 0
    department_data = []

    conn = get_connection()

    if conn:
        try:
            cursor = conn.cursor()

            # Total Employees
            cursor.execute("SELECT COUNT(*) FROM Employees")
            total_employees = cursor.fetchone()[0]

            # Active Employees
            cursor.execute("""
                SELECT COUNT(*) FROM Employees
                WHERE EmploymentStatus = 'Active'
            """)
            active_employees = cursor.fetchone()[0]

            # New Joinings This Month
            cursor.execute("""
                SELECT COUNT(*) FROM Employees
                WHERE MONTH(JoiningDate) = MONTH(GETDATE())
                AND YEAR(JoiningDate) = YEAR(GETDATE())
            """)
            new_joinings = cursor.fetchone()[0]

            # Department-wise Chart Data
            cursor.execute("""
                SELECT Department, COUNT(*)
                FROM Employees
                GROUP BY Department
            """)

            department_rows = cursor.fetchall()

            department_data = [
                {
                    "department": row[0] or "Not Assigned",
                    "total": row[1]
                }
                for row in department_rows
            ]

            # Pending Documents
            cursor.execute("""
                SELECT COUNT(*) FROM Documents
                WHERE VerificationStatus = 'Pending'
            """)
            pending_documents = cursor.fetchone()[0]

            # Pending Requests
            cursor.execute("""
                SELECT COUNT(*) FROM EmployeeRequests
                WHERE RequestStatus = 'Pending'
            """)
            pending_requests = cursor.fetchone()[0]

            # Exit In Progress
            cursor.execute("""
                SELECT COUNT(*) FROM ExitChecklist
                WHERE ExitStatus = 'In Progress'
            """)
            exits_in_progress = cursor.fetchone()[0]

            cursor.close()

        except Exception as e:
            return f"Dashboard Error: {e}"

        finally:
            conn.close()

    return render_template(
        "index.html",
        total_employees=total_employees,
        active_employees=active_employees,
        new_joinings=new_joinings,
        pending_documents=pending_documents,
        pending_requests=pending_requests,
        exits_in_progress=exits_in_progress,
        department_data=department_data
    )




@app.route("/employees")
def employees():

    employee_list = []
    search_term = request.args.get("search", "").strip()
    selected_department = request.args.get("department", "").strip()
    selected_status = request.args.get("status", "").strip()
    departments = []

    conn = get_connection()

    if conn:
        try:
            cursor = conn.cursor()

            # Get departments
            cursor.execute("""
                SELECT DISTINCT Department
                FROM Employees
                WHERE Department IS NOT NULL
                  AND Department <> ''
                ORDER BY Department
            """)

            departments = [row[0] for row in cursor.fetchall()]

            # Main employee query
            query = """
                SELECT EmployeeID, EmployeeCode, FirstName, LastName,
                       Email, Department, Designation,
                       EmploymentStatus
                FROM Employees
                WHERE 1=1
            """

            params = []

            # Search Filter
            if search_term:
                query += """
                    AND (
                        EmployeeCode LIKE ?
                        OR FirstName LIKE ?
                        OR LastName LIKE ?
                        OR Email LIKE ?
                    )
                """

                search_value = f"%{search_term}%"

                params.extend([
                    search_value,
                    search_value,
                    search_value,
                    search_value
                ])

            # Department Filter
            if selected_department:
                query += " AND Department = ?"
                params.append(selected_department)

            # Active / Inactive Filter
            if selected_status:
                query += " AND EmploymentStatus = ?"
                params.append(selected_status)

            query += " ORDER BY EmployeeID DESC"

            # Execute Query
            cursor.execute(query, params)
            employee_list = cursor.fetchall()

            # Debugging Output
            print("Selected Status:", selected_status)
            print("SQL Params:", params)
            print("Employees Found:", len(employee_list))

            cursor.close()

        except Exception as e:
            print("Employee Page Error:", e)

        finally:
            conn.close()

    return render_template(
        "employees.html",
        employees=employee_list,
        departments=departments,
        search_term=search_term,
        selected_department=selected_department,
        selected_status=selected_status
    )

@app.route("/update_employee_status/<int:employee_id>", methods=["POST"])
def update_employee_status(employee_id):

    new_status = request.form.get("status")

    if new_status not in ["Active", "Inactive"]:
        return redirect(url_for("employees"))

    conn = get_connection()

    if conn:
        try:
            cursor = conn.cursor()

            cursor.execute("""
                UPDATE Employees
                SET EmploymentStatus = ?
                WHERE EmployeeID = ?
            """, (new_status, employee_id))

            conn.commit()
            cursor.close()

            print("Employee Status Updated Successfully!")

        except Exception as e:
            print("Status Update Error:", e)

        finally:
            conn.close()

    return redirect(url_for("employees"))

# 3. Add New Employee
@app.route("/add_employee", methods=["GET", "POST"])
def add_employee():

    if request.method == "POST":

        employee_code = request.form.get("employee_code")
        first_name = request.form.get("first_name")
        last_name = request.form.get("last_name")
        email = request.form.get("email")
        phone = request.form.get("phone")
        department = request.form.get("department")
        designation = request.form.get("designation")
        joining_date = request.form.get("joining_date")

        conn = get_connection()

        if conn:
            try:
                cursor = conn.cursor()

                cursor.execute("""
                    INSERT INTO Employees
                    (
                        EmployeeCode,
                        FirstName,
                        LastName,
                        Email,
                        Phone,
                        Department,
                        Designation,
                        JoiningDate
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    employee_code,
                    first_name,
                    last_name,
                    email,
                    phone,
                    department,
                    designation,
                    joining_date
                ))

                conn.commit()
                cursor.close()

                return redirect("/employees")

            except Exception as e:
                conn.rollback()
                return f"Error saving employee: {e}"

            finally:
                conn.close()

        return "Database connection failed!"

    return render_template("add_employee.html")


# 4. Edit Employee
@app.route("/edit_employee/<int:employee_id>", methods=["GET", "POST"])
def edit_employee(employee_id):

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        if request.method == "POST":

            cursor.execute("""
                UPDATE Employees
                SET FirstName = ?,
                    LastName = ?,
                    Email = ?,
                    Phone = ?,
                    Department = ?,
                    Designation = ?
                WHERE EmployeeID = ?
            """, (
                request.form.get("first_name"),
                request.form.get("last_name"),
                request.form.get("email"),
                request.form.get("phone"),
                request.form.get("department"),
                request.form.get("designation"),
                employee_id
            ))

            conn.commit()
            return redirect("/employees")

        cursor.execute("""
            SELECT EmployeeCode, FirstName, LastName,
                   Email, Phone, Department, Designation
            FROM Employees
            WHERE EmployeeID = ?
        """, (employee_id,))

        employee = cursor.fetchone()

        if not employee:
            return "Employee not found!", 404

        return render_template(
            "edit_employee.html",
            employee=employee
        )

    except Exception as e:
        conn.rollback()
        return f"Error updating employee: {e}"

    finally:
        conn.close()


# 6. Employee Onboarding
@app.route("/onboarding", methods=["GET", "POST"])
def onboarding():

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        if request.method == "POST":

            employee_id = request.form.get("employee_id")
            joining_date = request.form.get("joining_date")
            onboarding_status = request.form.get("onboarding_status")
            document_status = request.form.get("document_status")

            cursor.execute("""
                INSERT INTO Onboarding
                (EmployeeID, JoiningDate, OnboardingStatus, DocumentStatus)
                VALUES (?, ?, ?, ?)
            """, (
                employee_id,
                joining_date,
                onboarding_status,
                document_status
            ))

            conn.commit()
            return redirect("/onboarding")

        cursor.execute("""
            SELECT EmployeeID, EmployeeCode, FirstName, LastName
            FROM Employees
            ORDER BY EmployeeID DESC
        """)
        employee_options = cursor.fetchall()

        cursor.execute("""
            SELECT O.OnboardingID,
                   E.EmployeeCode,
                   E.FirstName,
                   E.LastName,
                   O.JoiningDate,
                   O.OnboardingStatus,
                   O.DocumentStatus
            FROM Onboarding O
            INNER JOIN Employees E
            ON O.EmployeeID = E.EmployeeID
            ORDER BY O.OnboardingID DESC
        """)

        onboarding_list = cursor.fetchall()

        return render_template(
            "onboarding.html",
            onboarding_list=onboarding_list,
            employee_options=employee_options
        )

    except Exception as e:
        conn.rollback()
        return f"Onboarding Error: {e}"

    finally:
        conn.close()


# 7. Document Management
@app.route("/documents", methods=["GET", "POST"])
def documents():

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        if request.method == "POST":

            employee_id = request.form.get("employee_id")
            document_name = request.form.get("document_name")
            uploaded_file = request.files.get("document_file")

            if not employee_id or not document_name or not uploaded_file:
                return "Please fill all fields and select a file!"

            if uploaded_file.filename == "":
                return "Please select a file!"

            if not allowed_file(uploaded_file.filename):
                return "Only PDF, JPG, JPEG, PNG and DOCX files are allowed!"

            filename = secure_filename(uploaded_file.filename)

            os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)

            import uuid
            unique_filename = f"{employee_id}_{uuid.uuid4().hex}_{filename}"

            file_path = os.path.join(
                app.config["UPLOAD_FOLDER"],
                unique_filename
            )

            uploaded_file.save(file_path)

            cursor.execute("""
                INSERT INTO Documents
                (EmployeeID, DocumentName, FilePath, VerificationStatus)
                VALUES (?, ?, ?, 'Pending')
            """, (
                employee_id,
                document_name,
                file_path
            ))

            conn.commit()
            return redirect("/documents")

        cursor.execute("""
            SELECT EmployeeID, EmployeeCode, FirstName, LastName
            FROM Employees
            ORDER BY EmployeeID DESC
        """)
        employee_options = cursor.fetchall()

        cursor.execute("""
            SELECT D.DocumentID,
                   E.EmployeeCode,
                   E.FirstName,
                   E.LastName,
                   D.DocumentName,
                   D.UploadDate,
                   D.VerificationStatus
            FROM Documents D
            INNER JOIN Employees E
            ON D.EmployeeID = E.EmployeeID
            ORDER BY D.DocumentID DESC
        """)
        document_list = cursor.fetchall()

        return render_template(
            "documents.html",
            employee_options=employee_options,
            document_list=document_list
        )

    except Exception as e:
        conn.rollback()
        return f"Document Error: {e}"

    finally:
        conn.close()

    # 8. Document Verification
@app.route("/verify_document/<int:document_id>/<status>", methods=["POST"])
def verify_document(document_id, status):

    if status not in ["Verified", "Rejected"]:
        return "Invalid document status!", 400

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        cursor.execute("""
            UPDATE Documents
            SET VerificationStatus = ?
            WHERE DocumentID = ?
        """, (status, document_id))

        conn.commit()
        return redirect("/documents")

    except Exception as e:
        conn.rollback()
        return f"Verification Error: {e}"

    finally:
        conn.close()

# 9. Employee Self-Service Requests
@app.route("/requests", methods=["GET", "POST"])
def employee_requests():

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        if request.method == "POST":

            employee_id = request.form.get("employee_id")
            request_type = request.form.get("request_type")

            cursor.execute("""
                INSERT INTO EmployeeRequests
                (EmployeeID, RequestType)
                VALUES (?, ?)
            """, (employee_id, request_type))

            conn.commit()
            return redirect("/requests")

        cursor.execute("""
            SELECT EmployeeID, EmployeeCode, FirstName, LastName
            FROM Employees
            ORDER BY EmployeeID DESC
        """)
        employee_options = cursor.fetchall()

        cursor.execute("""
            SELECT R.RequestID,
                   E.EmployeeCode,
                   E.FirstName,
                   E.LastName,
                   R.RequestType,
                   R.RequestDate,
                   R.RequestStatus
            FROM EmployeeRequests R
            INNER JOIN Employees E
            ON R.EmployeeID = E.EmployeeID
            ORDER BY R.RequestID DESC
        """)
        request_list = cursor.fetchall()

        return render_template(
            "requests.html",
            employee_options=employee_options,
            request_list=request_list
        )

    except Exception as e:
        conn.rollback()
        return f"Request Error: {e}"

    finally:
        conn.close()



# 10. HR Request Approval + Experience Letter and Salary Slip Generation
@app.route("/process_request/<int:request_id>/<status>", methods=["POST"])
def process_request(request_id, status):

    if status not in ["Approved", "Rejected"]:
        return "Invalid request status!", 400

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        hr_remarks = request.form.get("hr_remarks", "").strip()

        cursor.execute("""
            SELECT
                R.RequestType,
                E.EmployeeCode,
                E.FirstName,
                E.LastName,
                E.Department,
                E.Designation,
                E.JoiningDate,
                E.EmployeeID
            FROM EmployeeRequests R
            INNER JOIN Employees E
                ON R.EmployeeID = E.EmployeeID
            WHERE R.RequestID = ?
              AND R.RequestStatus = 'Pending'
        """, (request_id,))

        request_data = cursor.fetchone()

        if not request_data:
            return "Request not found or already processed!", 404

        request_type = request_data[0]
        employee_code = request_data[1]
        employee_id = request_data[7]

        file_path = None

        # Experience Letter Generation
        if status == "Approved" and request_type == "Experience Letter":

            employee_name = f"{request_data[2]} {request_data[3]}"
            department = request_data[4]
            designation = request_data[5]
            joining_date = request_data[6]

            if not all([department, designation, joining_date]):
                conn.rollback()
                return "Employee details are missing!", 400

            file_path = generate_experience_letter(
                employee_name,
                employee_code,
                department,
                designation,
                joining_date
            )

        # Salary Slip Generation
        elif status == "Approved" and request_type == "Salary Slip":

            cursor.execute("""
                SELECT TOP 1
                    BasicSalary,
                    HRA,
                    Allowances,
                    Deductions,
                    SalaryMonth,
                    SalaryYear
                FROM EmployeeSalary
                WHERE EmployeeID = ?
                ORDER BY SalaryYear DESC, SalaryMonth DESC
            """, (employee_id,))

            salary_data = cursor.fetchone()

            if not salary_data:
                conn.rollback()
                return "Salary details not found for this employee!", 404

            employee = {
                "EmployeeCode": employee_code,
                "FirstName": request_data[2],
                "LastName": request_data[3],
                "Department": request_data[4],
                "Designation": request_data[5]
            }

            salary = {
                "BasicSalary": salary_data[0],
                "HRA": salary_data[1],
                "Allowances": salary_data[2],
                "Deductions": salary_data[3],
                "SalaryMonth": salary_data[4],
                "SalaryYear": salary_data[5]
            }

            file_path = generate_salary_slip(employee, salary)

        # Update request status
        cursor.execute("""
            UPDATE EmployeeRequests
            SET RequestStatus = ?,
                HRRemarks = ?,
                ProcessedDate = GETDATE()
            WHERE RequestID = ?
              AND RequestStatus = 'Pending'
        """, (status, hr_remarks, request_id))

        conn.commit()

        if status == "Approved" and file_path:
            return (
                f"Request approved successfully! "
                f"Document generated at: {file_path}"
            )

        return redirect("/requests")

    except Exception as e:
        conn.rollback()
        return f"Approval Error: {e}"

    finally:
        conn.close()

    
# Download Generated Experience Letter
from flask import send_file

@app.route("/download_letter/<employee_code>")
def download_letter(employee_code):

    filename = f"{employee_code}_Experience_Letter.pdf"

    project_folder = os.path.dirname(os.path.abspath(__file__))

    file_path = os.path.join(
        project_folder,
        "storage",
        "generated_letters",
        filename
    )

    if not os.path.exists(file_path):
        return "Experience Letter PDF not found!", 404

    return send_file(
        file_path,
        as_attachment=True
    )

# Download Generated Salary Slip
@app.route("/download_salary_slip/<employee_code>/<int:month>/<int:year>")
def download_salary_slip(employee_code, month, year):

    filename = f"{employee_code}_Salary_Slip_{month}_{year}.pdf"

    project_folder = os.path.dirname(os.path.abspath(__file__))

    file_path = os.path.join(
        project_folder,
        "storage",
        "generated_letters",
        filename
    )

    if not os.path.exists(file_path):
        return "Salary Slip PDF not found!", 404

    return send_file(
        file_path,
        as_attachment=True
    )


# Resignation Request Page
@app.route("/resignation")
def resignation():

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        cursor.execute("""
            SELECT EmployeeID, EmployeeCode, FirstName, LastName
            FROM Employees
        """)

        employees = cursor.fetchall()

        return render_template(
            "employee/resignation.html",
            employees=employees
        )

    except Exception as e:
        return f"Resignation Page Error: {e}"

    finally:
        conn.close()

# Submit Resignation Request
@app.route("/submit_resignation", methods=["POST"])
def submit_resignation():

    employee_id = request.form.get("employee_id")
    last_working_day = request.form.get("last_working_day")
    reason = request.form.get("reason", "").strip()

    if not employee_id or not last_working_day or not reason:
        return "Please fill all resignation details!", 400

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        cursor.execute("""
            INSERT INTO ResignationRequests
            (EmployeeID, ProposedLastWorkingDay, Reason)
            VALUES (?, ?, ?)
        """, (employee_id, last_working_day, reason))

        conn.commit()

        return """
            <h2>Resignation submitted successfully!</h2>
            <a href="/resignation">Submit another request</a>
        """

    except Exception as e:
        conn.rollback()
        return f"Resignation Submission Error: {e}"

    finally:
        conn.close()


# HR Resignation Management Page
@app.route("/hr_resignations")
def hr_resignations():

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        cursor.execute("""
            SELECT
                R.ResignationID,
                E.EmployeeCode,
                E.FirstName,
                E.LastName,
                R.ResignationDate,
                R.ProposedLastWorkingDay,
                R.Reason,
                R.RequestStatus
            FROM ResignationRequests R
            INNER JOIN Employees E
                ON R.EmployeeID = E.EmployeeID
            ORDER BY R.ResignationID DESC
        """)

        resignations = cursor.fetchall()

        return render_template(
            "admin/resignations.html",
            resignations=resignations
        )

    except Exception as e:
        return f"HR Resignation Page Error: {e}"

    finally:
        conn.close()

# HR Approve or Reject Resignation
@app.route("/process_resignation/<int:resignation_id>/<status>", methods=["POST"])
def process_resignation(resignation_id, status):

    if status not in ["Approved", "Rejected"]:
        return "Invalid resignation status!", 400

    hr_remarks = request.form.get("hr_remarks", "").strip()
    approved_date = request.form.get("approved_last_working_day", "").strip()

    if not hr_remarks:
        return "Please enter HR remarks!", 400

    if status == "Approved" and not approved_date:
        return "Please select the approved last working day!", 400

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        cursor.execute("""
            UPDATE ResignationRequests
            SET RequestStatus = ?,
                HRRemarks = ?,
                ApprovedLastWorkingDay = ?,
                ProcessedDate = GETDATE()
            WHERE ResignationID = ?
              AND RequestStatus = 'Pending'
        """, (
            status,
            hr_remarks,
            approved_date if status == "Approved" else None,
            resignation_id
        ))

        if cursor.rowcount == 0:
            conn.rollback()
            return "Request not found or already processed!", 404

        conn.commit()

        return redirect("/hr_resignations")

    except Exception as e:
        conn.rollback()
        return f"Resignation Approval Error: {e}"

    finally:
        conn.close()



# Employee Exit Checklist Page
@app.route("/exit_checklist")
def exit_checklist():

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        # Create checklist records for approved resignations
        cursor.execute("""
            INSERT INTO ExitChecklist (ResignationID)
            SELECT R.ResignationID
            FROM ResignationRequests R
            WHERE R.RequestStatus = 'Approved'
              AND NOT EXISTS (
                  SELECT 1
                  FROM ExitChecklist X
                  WHERE X.ResignationID = R.ResignationID
              )
        """)

        conn.commit()

        cursor.execute("""
            SELECT
                X.ExitID,
                X.ResignationID,
                E.EmployeeCode,
                E.FirstName,
                E.LastName,
                R.ApprovedLastWorkingDay,
                X.HandoverStatus,
                X.AssetReturnStatus,
                X.IDCardReturnStatus,
                X.AccessDeactivationStatus,
                X.HRClearanceStatus,
                X.ExitStatus
            FROM ExitChecklist X
            INNER JOIN ResignationRequests R
                ON X.ResignationID = R.ResignationID
            INNER JOIN Employees E
                ON R.EmployeeID = E.EmployeeID
            ORDER BY X.ExitID DESC
        """)

        exit_records = cursor.fetchall()

        return render_template(
            "admin/exit_checklist.html",
            exit_records=exit_records
        )

    except Exception as e:
        return f"Exit Checklist Error: {e}"

    finally:
        conn.close()


# Update Employee Exit Checklist
@app.route("/update_exit_checklist/<int:exit_id>", methods=["POST"])
def update_exit_checklist(exit_id):

    statuses = request.form.getlist("exit_statuses")

    if len(statuses) != 5:
        return "Please select all five exit checklist statuses!", 400

    if any(status not in ["Pending", "Completed"] for status in statuses):
        return "Invalid checklist status!", 400

    handover, asset, id_card, access, hr_clearance = statuses

    if all(status == "Completed" for status in statuses):
        exit_status = "Completed"
    else:
        exit_status = "In Progress"

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        cursor.execute("""
            UPDATE ExitChecklist
            SET HandoverStatus = ?,
                AssetReturnStatus = ?,
                IDCardReturnStatus = ?,
                AccessDeactivationStatus = ?,
                HRClearanceStatus = ?,
                ExitStatus = ?,
                CompletionDate = CASE
                    WHEN ? = 'Completed' THEN GETDATE()
                    ELSE NULL
                END
            WHERE ExitID = ?
        """, (
            handover,
            asset,
            id_card,
            access,
            hr_clearance,
            exit_status,
            exit_status,
            exit_id
        ))

        if cursor.rowcount == 0:
            conn.rollback()
            return "Exit checklist record not found!", 404

        conn.commit()

        return redirect("/exit_checklist")

    except Exception as e:
        conn.rollback()
        return f"Exit Checklist Update Error: {e}"

    finally:
        conn.close()

# Delete Employee Route
@app.route("/delete_employee/<int:employee_id>", methods=["POST"])
def delete_employee(employee_id):

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        cursor.execute("""
            SELECT
                CASE WHEN
                    EXISTS (SELECT 1 FROM Onboarding WHERE EmployeeID = ?)
                    OR EXISTS (SELECT 1 FROM Documents WHERE EmployeeID = ?)
                    OR EXISTS (SELECT 1 FROM EmployeeRequests WHERE EmployeeID = ?)
                    OR EXISTS (SELECT 1 FROM ResignationRequests WHERE EmployeeID = ?)
                THEN 1 ELSE 0 END
        """, (employee_id, employee_id, employee_id, employee_id))

        has_records = cursor.fetchone()[0]

        if has_records:
            return "Cannot delete employee: Related records exist!", 400

        cursor.execute("""
            DELETE FROM Employees
            WHERE EmployeeID = ?
        """, (employee_id,))

        if cursor.rowcount == 0:
            conn.rollback()
            return "Employee not found!", 404

        conn.commit()

        return redirect(url_for("employees"))

    except Exception as e:
        conn.rollback()
        return f"Error deleting employee: {e}"

    finally:
        conn.close()

# Settings Page
@app.route("/settings")
def settings():
    return render_template("settings.html")

# Export Department Report to Excel
@app.route("/export_employees")
def export_employees():

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        cursor.execute("""
            SELECT Department, COUNT(*) AS TotalEmployees
            FROM Employees
            GROUP BY Department
        """)

        data = cursor.fetchall()

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Department Report"

        sheet.append(["Department", "Total Employees"])

        for row in data:
            sheet.append([
                row[0] if row[0] else "Not Assigned",
                row[1]
            ])

        output = BytesIO()
        workbook.save(output)
        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="HR_Department_Report.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        return f"Excel Export Error: {e}"

    finally:
        conn.close()


# Export Employee Master Report with Search and Department Filter
@app.route("/export_employee_master")
def export_employee_master():

    search_term = request.args.get("search", "").strip()
    selected_department = request.args.get("department", "").strip()
    selected_status = request.args.get("status", "").strip()

    conn = get_connection()

    if not conn:
        return "Database connection failed!"

    try:
        cursor = conn.cursor()

        query = """
            SELECT
                EmployeeCode,
                FirstName,
                LastName,
                Email,
                Phone,
                Department,
                Designation,
                JoiningDate,
                EmploymentStatus
            FROM Employees
            WHERE 1=1
        """

        params = []

        if search_term:
            query += """
                AND (
                    EmployeeCode LIKE ?
                    OR FirstName LIKE ?
                    OR LastName LIKE ?
                    OR Email LIKE ?
                )
            """

            value = f"%{search_term}%"
            params.extend([value, value, value, value])

        if selected_department:
            query += " AND Department = ?"
            params.append(selected_department)

        if selected_status:
            query += " AND EmploymentStatus = ?"
            params.append(selected_status)

        query += " ORDER BY EmployeeID DESC"

        cursor.execute(query, params)
        data = cursor.fetchall()

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Employee Master"

        sheet.append([
            "Employee Code",
            "First Name",
            "Last Name",
            "Email",
            "Phone",
            "Department",
            "Designation",
            "Joining Date",
            "Employment Status"
        ])

        for row in data:
            sheet.append(list(row))

        # Auto-adjust column widths
        for column in sheet.columns:
            max_length = max(
                len(str(cell.value or "")) for cell in column
            )
            sheet.column_dimensions[
                column[0].column_letter
            ].width = max_length + 3

        output = BytesIO()
        workbook.save(output)
        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="HR_Employee_Master.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        return f"Employee Master Export Error: {e}"

    finally:
        conn.close()

if __name__ == "__main__":
    app.run(debug=True)
