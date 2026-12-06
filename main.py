import customtkinter as ctk
import sqlite3
from tkinter import messagebox, filedialog

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle,
    Paragraph, Spacer
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


# ================= DATABASE =================

conn = sqlite3.connect("students.db")
cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS students (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    roll TEXT UNIQUE NOT NULL,
    course TEXT NOT NULL,
    semester TEXT,
    phone TEXT,
    email TEXT
)
""")

conn.commit()

cursor.execute("PRAGMA table_info(students)")
columns = [row[1] for row in cursor.fetchall()]

if "semester" not in columns:
    cursor.execute("ALTER TABLE students ADD COLUMN semester TEXT")
    conn.commit()

STUDENT_COLUMNS = "id, name, roll, course, semester, phone, email"


# ================= APP SETTINGS =================

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


class StudentManagementApp(ctk.CTk):

    def __init__(self):
        super().__init__()

        self.title("Student Management System")
        self.geometry("1200x750")
        self.minsize(950, 650)
        self.configure(fg_color="#0F172A")

        self.sidebar = ctk.CTkFrame(
            self,
            width=245,
            fg_color="#111827",
            corner_radius=0
        )
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        self.main_area = ctk.CTkFrame(
            self,
            fg_color="#0F172A",
            corner_radius=0
        )
        self.main_area.pack(
            side="right", fill="both", expand=True
        )

        self.create_sidebar()
        self.show_dashboard()

        self.protocol("WM_DELETE_WINDOW", self.close_app)

    # ================= CLOSE APP =================

    def close_app(self):
        conn.commit()
        conn.close()
        self.destroy()

    # ================= SIDEBAR =================

    def create_sidebar(self):

        ctk.CTkLabel(
            self.sidebar,
            text="STUDENT\nMANAGEMENT",
            font=("Arial", 23, "bold"),
            text_color="#60A5FA",
            justify="center"
        ).pack(pady=(35, 40))

        self.create_menu_button("Dashboard", self.show_dashboard)
        self.create_menu_button("Add Student", self.add_student_page)
        self.create_menu_button("View Students", self.view_student_page)
        self.create_menu_button("Search Student", self.search_student_page)
        self.create_menu_button("Update Student", self.update_student_page)
        self.create_menu_button("Delete Student", self.delete_student_page)
        self.create_menu_button("Export Reports", self.export_reports_page)

        ctk.CTkLabel(
            self.sidebar,
            text="DESKTOP EDITION\nVersion 2.0",
            font=("Arial", 11),
            text_color="#9CA3AF"
        ).pack(side="bottom", pady=25)

    def create_menu_button(self, text, command):

        ctk.CTkButton(
            self.sidebar,
            text=text,
            height=45,
            font=("Arial", 14, "bold"),
            fg_color="transparent",
            hover_color="#374151",
            anchor="w",
            corner_radius=8,
            command=command
        ).pack(fill="x", padx=15, pady=6)

    # ================= MAIN AREA =================

    def clear_main(self):
        for widget in self.main_area.winfo_children():
            widget.destroy()

    def create_heading(self, title):
        ctk.CTkLabel(
            self.main_area,
            text=title,
            font=("Arial", 29, "bold"),
            text_color="#F9FAFB"
        ).pack(anchor="w", padx=30, pady=(28, 20))

    # ================= DASHBOARD =================

    def show_dashboard(self):

        self.clear_main()
        self.create_heading("Dashboard Overview")

        cursor.execute("SELECT COUNT(*) FROM students")
        total = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(DISTINCT course) FROM students")
        courses = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(DISTINCT semester) FROM students")
        semesters = cursor.fetchone()[0]

        cards = ctk.CTkFrame(
            self.main_area,
            fg_color="transparent"
        )
        cards.pack(fill="x", padx=20, pady=15)

        self.create_dashboard_card(cards, "Total Students", total, "#2563EB")
        self.create_dashboard_card(cards, "Total Courses", courses, "#059669")
        self.create_dashboard_card(cards, "Total Semesters", semesters, "#D97706")

        welcome = ctk.CTkFrame(
            self.main_area,
            fg_color="#1E293B",
            corner_radius=15
        )
        welcome.pack(fill="x", padx=30, pady=20)

        ctk.CTkLabel(
            welcome,
            text="Welcome to Student Management System",
            font=("Arial", 23, "bold"),
            text_color="#60A5FA"
        ).pack(pady=(25, 8))

        ctk.CTkLabel(
            welcome,
            text="Manage your student records easily and efficiently.",
            font=("Arial", 14),
            text_color="#CBD5E1"
        ).pack(pady=(5, 25))

        ctk.CTkLabel(
            self.main_area,
            text="Recent Students",
            font=("Arial", 21, "bold"),
            text_color="white"
        ).pack(anchor="w", padx=30, pady=(15, 8))

        recent = ctk.CTkScrollableFrame(
            self.main_area,
            fg_color="#1E293B",
            corner_radius=12
        )
        recent.pack(fill="both", expand=True, padx=30, pady=(0, 20))

        cursor.execute("""
            SELECT id, name, roll, course
            FROM students
            ORDER BY id ASC
            LIMIT 5
        """)

        records = cursor.fetchall()

        if not records:
            ctk.CTkLabel(
                recent,
                text="No student records available.",
                font=("Arial", 14),
                text_color="#9CA3AF"
            ).pack(pady=25)

        for student in records:
            ctk.CTkLabel(
                recent,
                text=f"  {student[1]} | Roll: {student[2]} | {student[3]}",
                font=("Arial", 14),
                anchor="w",
                text_color="#E5E7EB"
            ).pack(fill="x", padx=15, pady=9)

    def create_dashboard_card(self, parent, title, value, color):

        card = ctk.CTkFrame(
            parent,
            fg_color=color,
            corner_radius=15,
            width=200,
            height=125
        )
        card.pack(side="left", padx=10, expand=True, fill="x")
        card.pack_propagate(False)

        ctk.CTkLabel(
            card, text=title,
            font=("Arial", 15, "bold"),
            text_color="white"
        ).pack(pady=(22, 5))

        ctk.CTkLabel(
            card, text=str(value),
            font=("Arial", 30, "bold"),
            text_color="white"
        ).pack()

    # ================= ADD STUDENT =================

    def add_student_page(self):

        self.clear_main()
        self.create_heading("Add New Student")

        form = ctk.CTkFrame(
            self.main_area,
            fg_color="#1E293B",
            corner_radius=15
        )
        form.pack(padx=40, pady=10, fill="x")

        self.entries = {}

        fields = [
            "Student Name", "Roll Number", "Course",
            "Semester", "Phone Number", "Email"
        ]

        for field in fields:

            ctk.CTkLabel(
                form,
                text=field,
                font=("Arial", 13, "bold")
            ).pack(anchor="w", padx=25, pady=(10, 3))

            entry = ctk.CTkEntry(
                form,
                height=38,
                placeholder_text="Enter " + field
            )
            entry.pack(fill="x", padx=25)
            self.entries[field] = entry

        ctk.CTkButton(
            form,
            text="Register Student",
            height=43,
            font=("Arial", 15, "bold"),
            command=self.save_student
        ).pack(pady=22)

    def save_student(self):

        name = self.entries["Student Name"].get().strip()
        roll = self.entries["Roll Number"].get().strip()
        course = self.entries["Course"].get().strip()
        semester = self.entries["Semester"].get().strip()
        phone = self.entries["Phone Number"].get().strip()
        email = self.entries["Email"].get().strip()

        if not name or not roll or not course or not semester:
            messagebox.showwarning(
                "Missing Information",
                "Please fill all required fields."
            )
            return

        try:
            cursor.execute("""
                INSERT INTO students
                (name, roll, course, semester, phone, email)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (name, roll, course, semester, phone, email))

            conn.commit()

            messagebox.showinfo(
                "Success",
                "Student registered successfully!"
            )
            self.add_student_page()

        except sqlite3.IntegrityError:
            messagebox.showerror(
                "Error",
                "This Roll Number already exists!"
            )

    # ================= VIEW STUDENTS =================

    def view_student_page(self):

        self.clear_main()
        self.create_heading("All Students")

        self.student_list = ctk.CTkScrollableFrame(
            self.main_area,
            fg_color="#1E293B",
            corner_radius=12
        )
        self.student_list.pack(fill="both", expand=True, padx=25, pady=15)

        cursor.execute(
            f"SELECT {STUDENT_COLUMNS} FROM students ORDER BY id ASC"
        )
        students = cursor.fetchall()

        if not students:
            ctk.CTkLabel(
                self.student_list,
                text="No Students Found!",
                font=("Arial", 18, "bold")
            ).pack(pady=40)
            return

        for student in students:
            self.create_student_card(self.student_list, student)

    def create_student_card(self, parent, student):

        card = ctk.CTkFrame(
            parent,
            fg_color="#374151",
            corner_radius=12
        )
        card.pack(fill="x", padx=10, pady=8)

        info = (
            f"ID: {student[0]}     Name: {student[1]}\n"
            f"Roll: {student[2]}     Course: {student[3]}\n"
            f"Semester: {student[4]}     Phone: {student[5]}\n"
            f"Email: {student[6]}"
        )

        ctk.CTkLabel(
            card,
            text=info,
            justify="left",
            font=("Arial", 13),
            text_color="#F9FAFB"
        ).pack(anchor="w", padx=18, pady=15)

    # ================= SEARCH STUDENT =================

    def search_student_page(self):

        self.clear_main()
        self.create_heading("Search Student")

        self.search_entry = ctk.CTkEntry(
            self.main_area,
            height=45,
            width=400,
            placeholder_text="Enter Name, Roll Number or Course"
        )
        self.search_entry.pack(pady=10)

        ctk.CTkButton(
            self.main_area,
            text="Search Student",
            width=200,
            height=42,
            command=self.search_student
        ).pack(pady=10)

        self.search_entry.bind(
            "<Return>",
            lambda event: self.search_student()
        )

        self.search_results = ctk.CTkScrollableFrame(
            self.main_area,
            fg_color="#1E293B"
        )
        self.search_results.pack(fill="both", expand=True, padx=25, pady=15)

    def search_student(self):

        keyword = self.search_entry.get().strip()

        if not keyword:
            messagebox.showwarning(
                "Search",
                "Please enter a search value."
            )
            return

        for widget in self.search_results.winfo_children():
            widget.destroy()

        cursor.execute(f"""
            SELECT {STUDENT_COLUMNS}
            FROM students
            WHERE name LIKE ? OR roll LIKE ? OR course LIKE ?
            ORDER BY id ASC
        """, (f"%{keyword}%", f"%{keyword}%", f"%{keyword}%"))

        results = cursor.fetchall()

        if not results:
            ctk.CTkLabel(
                self.search_results,
                text="No Student Found!",
                font=("Arial", 18, "bold")
            ).pack(pady=30)
            return

        for student in results:
            self.create_student_card(self.search_results, student)

    # ================= DELETE STUDENT =================

    def delete_student_page(self):

        self.clear_main()
        self.create_heading("Delete Student")

        form = ctk.CTkFrame(
            self.main_area,
            fg_color="#1E293B",
            corner_radius=15
        )
        form.pack(padx=40, pady=40, fill="x")

        ctk.CTkLabel(
            form,
            text="Enter Student Roll Number",
            font=("Arial", 17, "bold")
        ).pack(pady=(30, 10))

        self.delete_entry = ctk.CTkEntry(
            form,
            height=42,
            width=350,
            placeholder_text="Enter Roll Number"
        )
        self.delete_entry.pack(pady=10)

        ctk.CTkButton(
            form,
            text="Delete Student",
            height=42,
            width=200,
            fg_color="#DC2626",
            hover_color="#991B1B",
            command=self.delete_student
        ).pack(pady=25)

    def delete_student(self):

        roll = self.delete_entry.get().strip()

        if not roll:
            messagebox.showwarning(
                "Missing Information",
                "Please enter Roll Number."
            )
            return

        cursor.execute(
            "SELECT id, name FROM students WHERE roll = ?",
            (roll,)
        )
        student = cursor.fetchone()

        if student is None:
            messagebox.showerror("Not Found", "Student not found!")
            return

        confirm = messagebox.askyesno(
            "Confirm Delete",
            f"Delete student {student[1]}?"
        )

        if confirm:
            cursor.execute(
                "DELETE FROM students WHERE roll = ?",
                (roll,)
            )
            conn.commit()

            messagebox.showinfo(
                "Success",
                "Student deleted successfully!"
            )
            self.delete_entry.delete(0, "end")

    # ================= UPDATE STUDENT =================

    def update_student_page(self):

        self.clear_main()
        self.create_heading("Update Student")

        form = ctk.CTkFrame(
            self.main_area,
            fg_color="#1E293B",
            corner_radius=15
        )
        form.pack(padx=40, pady=20, fill="x")

        ctk.CTkLabel(
            form,
            text="Enter Roll Number",
            font=("Arial", 15, "bold")
        ).pack(pady=(20, 5))

        self.update_roll = ctk.CTkEntry(
            form,
            height=40,
            width=350,
            placeholder_text="Enter Roll Number"
        )
        self.update_roll.pack(pady=10)

        ctk.CTkButton(
            form,
            text="Find Student",
            command=self.find_student_for_update
        ).pack(pady=15)

    def find_student_for_update(self):

        roll = self.update_roll.get().strip()

        if not roll:
            messagebox.showwarning("Warning", "Enter Roll Number")
            return

        cursor.execute(
            f"SELECT {STUDENT_COLUMNS} FROM students WHERE roll = ?",
            (roll,)
        )
        student = cursor.fetchone()

        if not student:
            messagebox.showerror("Error", "Student Not Found!")
            return

        self.current_student_id = student[0]

        self.clear_main()
        self.create_heading("Edit Student Details")

        form = ctk.CTkFrame(
            self.main_area,
            fg_color="#1E293B",
            corner_radius=15
        )
        form.pack(padx=40, pady=20, fill="x")

        self.update_entries = {}

        fields = [
            ("Student Name", student[1]),
            ("Roll Number", student[2]),
            ("Course", student[3]),
            ("Semester", student[4] or ""),
            ("Phone Number", student[5] or ""),
            ("Email", student[6] or "")
        ]

        for field, value in fields:

            ctk.CTkLabel(
                form,
                text=field,
                font=("Arial", 13, "bold")
            ).pack(anchor="w", padx=25, pady=(10, 3))

            entry = ctk.CTkEntry(form, height=38)
            entry.pack(fill="x", padx=25)
            entry.insert(0, value)

            self.update_entries[field] = entry

        ctk.CTkButton(
            form,
            text="Save Changes",
            height=42,
            command=self.save_updated_student
        ).pack(pady=25)

    def save_updated_student(self):

        name = self.update_entries["Student Name"].get().strip()
        roll = self.update_entries["Roll Number"].get().strip()
        course = self.update_entries["Course"].get().strip()
        semester = self.update_entries["Semester"].get().strip()
        phone = self.update_entries["Phone Number"].get().strip()
        email = self.update_entries["Email"].get().strip()

        if not name or not roll or not course or not semester:
            messagebox.showwarning(
                "Warning",
                "Please fill all required fields."
            )
            return

        try:
            cursor.execute("""
                UPDATE students
                SET name=?, roll=?, course=?,
                    semester=?, phone=?, email=?
                WHERE id=?
            """, (
                name, roll, course, semester,
                phone, email, self.current_student_id
            ))

            conn.commit()

            messagebox.showinfo(
                "Success",
                "Student updated successfully!"
            )
            self.show_dashboard()

        except sqlite3.IntegrityError:
            messagebox.showerror(
                "Error",
                "This Roll Number already exists!"
            )

    # ================= EXPORT REPORTS =================

    def export_reports_page(self):

        self.clear_main()
        self.create_heading("Export Student Reports")

        frame = ctk.CTkFrame(
            self.main_area,
            fg_color="#1E293B",
            corner_radius=15
        )
        frame.pack(fill="x", padx=40, pady=30)

        ctk.CTkLabel(
            frame,
            text="Download Student Records",
            font=("Arial", 23, "bold"),
            text_color="#60A5FA"
        ).pack(pady=(30, 10))

        ctk.CTkLabel(
            frame,
            text="Export all registered student records.",
            font=("Arial", 14),
            text_color="#CBD5E1"
        ).pack(pady=10)

        ctk.CTkButton(
            frame,
            text="Export to PDF",
            width=250,
            height=48,
            fg_color="#DC2626",
            hover_color="#991B1B",
            font=("Arial", 16, "bold"),
            command=self.export_pdf
        ).pack(pady=15)

        ctk.CTkButton(
            frame,
            text="Export to Excel",
            width=250,
            height=48,
            fg_color="#059669",
            hover_color="#047857",
            font=("Arial", 16, "bold"),
            command=self.export_excel
        ).pack(pady=15)

        ctk.CTkLabel(
            frame,
            text="PDF and Excel reports include all student details.",
            font=("Arial", 12),
            text_color="#9CA3AF"
        ).pack(pady=(10, 30))

    # ================= EXPORT PDF =================

    def export_pdf(self):

        cursor.execute(
            f"SELECT {STUDENT_COLUMNS} FROM students ORDER BY id ASC"
        )
        records = cursor.fetchall()

        if not records:
            messagebox.showwarning(
                "No Records",
                "No student records available!"
            )
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF Files", "*.pdf")],
            initialfile="Student_Report.pdf"
        )

        if not file_path:
            return

        try:
            styles = getSampleStyleSheet()

            title = Paragraph(
                "STUDENT MANAGEMENT SYSTEM",
                styles["Title"]
            )

            subtitle = Paragraph(
                "Complete Student Records Report",
                styles["Heading2"]
            )

            data = [[
                "ID", "Name", "Roll", "Course",
                "Semester", "Phone", "Email"
            ]]

            for student in records:
                data.append([
                    str(student[0]),
                    Paragraph(str(student[1] or ""), styles["Normal"]),
                    str(student[2] or ""),
                    Paragraph(str(student[3] or ""), styles["Normal"]),
                    str(student[4] or ""),
                    str(student[5] or ""),
                    Paragraph(str(student[6] or ""), styles["Normal"])
                ])

            pdf = SimpleDocTemplate(
                file_path,
                pagesize=landscape(A4),
                rightMargin=25,
                leftMargin=25,
                topMargin=30,
                bottomMargin=30
            )

            table = Table(
                data,
                colWidths=[30, 110, 65, 85, 65, 90, 145],
                repeatRows=1
            )

            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0),
                 colors.HexColor("#1E3A8A")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1),
                 [colors.white, colors.HexColor("#DBEAFE")]),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ]))

            elements = [
                title,
                Spacer(1, 10),
                subtitle,
                Spacer(1, 20),
                table
            ]

            pdf.build(elements)

            messagebox.showinfo(
                "PDF Exported",
                f"PDF report created successfully!\n\n{file_path}"
            )

        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    # ================= EXPORT EXCEL =================

    def export_excel(self):

        cursor.execute(
            f"SELECT {STUDENT_COLUMNS} FROM students ORDER BY id ASC"
        )
        records = cursor.fetchall()

        if not records:
            messagebox.showwarning(
                "No Records",
                "No student records available!"
            )
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
            initialfile="Student_Report.xlsx"
        )

        if not file_path:
            return

        try:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Student Records"

            headers = [
                "ID", "Student Name", "Roll Number",
                "Course", "Semester", "Phone", "Email"
            ]

            sheet.append(headers)

            for student in records:
                sheet.append(list(student))

            for cell in sheet[1]:
                cell.font = Font(
                    bold=True,
                    color="FFFFFF",
                    size=12
                )
                cell.fill = PatternFill(
                    start_color="1E3A8A",
                    end_color="1E3A8A",
                    fill_type="solid"
                )
                cell.alignment = Alignment(horizontal="center")

            widths = [10, 25, 18, 20, 15, 18, 30]

            for index, width in enumerate(widths, start=1):
                sheet.column_dimensions[
                    chr(64 + index)
                ].width = width

            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions

            workbook.save(file_path)

            messagebox.showinfo(
                "Excel Exported",
                f"Excel report created successfully!\n\n{file_path}"
            )

        except Exception as e:
            messagebox.showerror("Export Error", str(e))


# ================= RUN APP =================

if __name__ == "__main__":

    app = StudentManagementApp()
    app.mainloop()