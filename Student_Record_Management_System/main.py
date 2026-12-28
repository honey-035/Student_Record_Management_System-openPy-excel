import csv
import os
import shutil
import tkinter as tk
from datetime import datetime
from tkinter import ttk, messagebox, filedialog

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

FILE_NAME = "Student.xlsx"
STUDENT_SHEET = "Student_INFO"
RECORD_SHEET = "RECORD_INFO"
HEADERS = ["ROLLNO", "STUDENT_NAME", "CLASS", "CITY", "EMAIL", "PHONENO"]


class StudentDatabase:
    def __init__(self, filename=FILE_NAME):
        self.filename = filename
        self.workbook = None
        self.load_database()

    def load_database(self):
        if os.path.exists(self.filename):
            try:
                self.workbook = openpyxl.load_workbook(self.filename)
            except Exception as exc:
                raise RuntimeError(f"Unable to open the Excel database: {exc}")
        else:
            self.workbook = openpyxl.Workbook()
            student_sheet = self.workbook.active
            student_sheet.title = STUDENT_SHEET
            record_sheet = self.workbook.create_sheet(RECORD_SHEET)
            student_sheet.append(HEADERS)
            record_sheet.append(["Record_No"])
            self.save()

        if STUDENT_SHEET not in self.workbook.sheetnames:
            student_sheet = self.workbook.create_sheet(STUDENT_SHEET)
            student_sheet.append(HEADERS)
        if RECORD_SHEET not in self.workbook.sheetnames:
            record_sheet = self.workbook.create_sheet(RECORD_SHEET)
            record_sheet.append(["Record_No"])
        self.format_workbook()
        self.save()

    def format_workbook(self):
        for sheet_name in (STUDENT_SHEET, RECORD_SHEET):
            ws = self.workbook[sheet_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="263B63")
                cell.alignment = Alignment(horizontal="center")
        ws = self.workbook[STUDENT_SHEET]
        widths = [14, 26, 16, 20, 32, 18]
        for index, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(index)].width = width
        self.workbook[RECORD_SHEET].column_dimensions["A"].width = 18

    def save(self):
        self.workbook.save(self.filename)

    def next_record_id(self):
        ws = self.workbook[RECORD_SHEET]
        values = [cell.value for cell in ws["A"][1:] if isinstance(cell.value, int)]
        return max(values, default=1000) + 1

    def get_students(self):
        ws = self.workbook[STUDENT_SHEET]
        students = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(value is not None for value in row):
                values = list(row[:len(HEADERS)])
                values.extend([""] * (len(HEADERS) - len(values)))
                students.append(values)
        return students

    def add_student(self, data):
        ws = self.workbook[STUDENT_SHEET]
        roll = str(data[0]).strip().lower()
        if any(str(row[0]).strip().lower() == roll for row in self.get_students()):
            raise ValueError("This roll number already exists.")
        record_id = self.next_record_id()
        ws.append(data)
        self.workbook[RECORD_SHEET].append([record_id])
        self.save()
        return record_id

    def update_student(self, old_roll, data):
        ws = self.workbook[STUDENT_SHEET]
        old_key = str(old_roll).strip().lower()
        new_key = str(data[0]).strip().lower()
        for row in self.get_students():
            if str(row[0]).strip().lower() == new_key and new_key != old_key:
                raise ValueError("Another student already uses this roll number.")
        for row_number in range(2, ws.max_row + 1):
            current = ws.cell(row_number, 1).value
            if str(current).strip().lower() == old_key:
                for col, value in enumerate(data, start=1):
                    ws.cell(row_number, col).value = value
                self.save()
                return
        raise ValueError("Student record was not found.")

    def delete_student(self, roll):
        ws = self.workbook[STUDENT_SHEET]
        key = str(roll).strip().lower()
        for row_number in range(2, ws.max_row + 1):
            current = ws.cell(row_number, 1).value
            if str(current).strip().lower() == key:
                ws.delete_rows(row_number, 1)
                self.save()
                return
        raise ValueError("Student record was not found.")

    def export_csv(self, destination):
        with open(destination, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(HEADERS)
            writer.writerows(self.get_students())

    def backup(self, destination):
        self.save()
        shutil.copy2(self.filename, destination)


class StudentManagementApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Student Record Management System")
        self.root.geometry("1180x740")
        self.root.minsize(980, 650)
        self.root.configure(bg="#F3F6FB")
        self.database = StudentDatabase()
        self.selected_roll = None
        self.variables = {header: tk.StringVar() for header in HEADERS}
        self.search_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Ready")
        self.configure_style()
        self.build_interface()
        self.refresh_table()

    def configure_style(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", rowheight=30, font=("Segoe UI", 10), background="white", fieldbackground="white")
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), background="#263B63", foreground="white")
        style.map("Treeview", background=[("selected", "#DCE8FF")], foreground=[("selected", "#172B4D")])
        style.configure("TButton", font=("Segoe UI", 10, "bold"), padding=8)
        style.configure("TEntry", padding=7)

    def build_interface(self):
        header = tk.Frame(self.root, bg="#172B4D", height=92)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="STUDENT RECORD MANAGEMENT", bg="#172B4D", fg="white", font=("Segoe UI", 21, "bold")).pack(anchor="w", padx=28, pady=(17, 0))
        tk.Label(header, text="Excel-powered student information system", bg="#172B4D", fg="#C8D7F0", font=("Segoe UI", 10)).pack(anchor="w", padx=30)

        content = tk.Frame(self.root, bg="#F3F6FB")
        content.pack(fill="both", expand=True, padx=22, pady=18)

        form_card = tk.Frame(content, bg="white", highlightbackground="#DDE4EF", highlightthickness=1)
        form_card.pack(side="left", fill="y", padx=(0, 16))
        form_card.configure(width=330)
        form_card.pack_propagate(False)

        tk.Label(form_card, text="STUDENT DETAILS", bg="white", fg="#172B4D", font=("Segoe UI", 13, "bold")).pack(anchor="w", padx=18, pady=(18, 12))
        labels = ["Roll Number", "Student Name", "Class", "City", "Email", "Phone Number"]
        for header_name, label_text in zip(HEADERS, labels):
            group = tk.Frame(form_card, bg="white")
            group.pack(fill="x", padx=18, pady=5)
            tk.Label(group, text=label_text, bg="white", fg="#52627A", font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
            entry = ttk.Entry(group, textvariable=self.variables[header_name])
            entry.pack(fill="x")
            if header_name == "ROLLNO":
                self.roll_entry = entry

        button_area = tk.Frame(form_card, bg="white")
        button_area.pack(fill="x", padx=18, pady=(16, 8))
        self.make_button(button_area, "Add Student", "#2563EB", self.add_student).pack(fill="x", pady=4)
        self.make_button(button_area, "Update Selected", "#0F766E", self.update_student).pack(fill="x", pady=4)
        self.make_button(button_area, "Delete Selected", "#B42318", self.delete_student).pack(fill="x", pady=4)
        self.make_button(button_area, "Clear Form", "#64748B", self.clear_form).pack(fill="x", pady=4)

        right = tk.Frame(content, bg="#F3F6FB")
        right.pack(side="left", fill="both", expand=True)

        stats = tk.Frame(right, bg="#E7EEFA", height=76)
        stats.pack(fill="x", pady=(0, 14))
        stats.pack_propagate(False)
        self.count_label = tk.Label(stats, text="0", bg="#E7EEFA", fg="#172B4D", font=("Segoe UI", 22, "bold"))
        self.count_label.pack(anchor="w", padx=18, pady=(8, 0))
        tk.Label(stats, text="TOTAL REGISTERED STUDENTS", bg="#E7EEFA", fg="#52627A", font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=20)

        toolbar = tk.Frame(right, bg="#F3F6FB")
        toolbar.pack(fill="x", pady=(0, 10))
        search_box = ttk.Entry(toolbar, textvariable=self.search_var)
        search_box.pack(side="left", fill="x", expand=True, ipady=5)
        search_box.bind("<KeyRelease>", lambda event: self.refresh_table())
        self.make_button(toolbar, "Search", "#263B63", self.refresh_table).pack(side="left", padx=(8, 0))
        self.make_button(toolbar, "Reset", "#64748B", self.reset_search).pack(side="left", padx=(6, 0))

        table_frame = tk.Frame(right, bg="white", highlightbackground="#DDE4EF", highlightthickness=1)
        table_frame.pack(fill="both", expand=True)
        columns = HEADERS
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="browse")
        headings = ["Roll No.", "Student Name", "Class", "City", "Email", "Phone No."]
        widths = [90, 150, 90, 105, 190, 120]
        for column, heading, width in zip(columns, headings, widths):
            self.tree.heading(column, text=heading)
            self.tree.column(column, width=width, minwidth=65, anchor="center")
        vertical = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        horizontal = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)
        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.tree.bind("<Double-1>", self.on_select)

        footer = tk.Frame(right, bg="#F3F6FB")
        footer.pack(fill="x", pady=(12, 0))
        self.make_button(footer, "Export CSV", "#475569", self.export_csv).pack(side="left", padx=(0, 7))
        self.make_button(footer, "Backup Excel", "#475569", self.backup_excel).pack(side="left", padx=7)
        self.make_button(footer, "Open Data Folder", "#475569", self.open_data_folder).pack(side="left", padx=7)

        status = tk.Label(self.root, textvariable=self.status_var, anchor="w", bg="#E8EDF5", fg="#52627A", padx=15, pady=7, font=("Segoe UI", 9))
        status.pack(fill="x", side="bottom")

    def make_button(self, parent, text, color, command):
        return tk.Button(parent, text=text, command=command, bg=color, fg="white", activebackground=color, activeforeground="white", relief="flat", cursor="hand2", font=("Segoe UI", 9, "bold"), padx=10, pady=7)

    def collect_form(self):
        data = [self.variables[header].get().strip() for header in HEADERS]
        if any(not value for value in data):
            raise ValueError("Please fill in all student details.")
        if not data[0].isalnum():
            raise ValueError("Roll number must contain only letters and numbers.")
        if len(data[1]) < 2:
            raise ValueError("Please enter a valid student name.")
        if "@" not in data[4] or "." not in data[4].split("@")[-1]:
            raise ValueError("Please enter a valid email address.")
        if not data[5].isdigit() or len(data[5]) < 7 or len(data[5]) > 15:
            raise ValueError("Phone number must contain 7 to 15 digits.")
        return data

    def add_student(self):
        try:
            data = self.collect_form()
            record_id = self.database.add_student(data)
            self.refresh_table()
            self.clear_form()
            self.status_var.set(f"Student added successfully. Record ID: {record_id}")
            messagebox.showinfo("Success", f"Student registered successfully.\nRecord ID: {record_id}")
        except ValueError as exc:
            messagebox.showwarning("Validation", str(exc))
        except Exception as exc:
            messagebox.showerror("Error", str(exc))

    def update_student(self):
        if self.selected_roll is None:
            messagebox.showwarning("Select Student", "Select a student record from the table first.")
            return
        try:
            data = self.collect_form()
            self.database.update_student(self.selected_roll, data)
            self.refresh_table()
            self.clear_form()
            self.status_var.set("Student record updated successfully.")
            messagebox.showinfo("Success", "Student record updated successfully.")
        except ValueError as exc:
            messagebox.showwarning("Validation", str(exc))
        except Exception as exc:
            messagebox.showerror("Error", str(exc))

    def delete_student(self):
        if self.selected_roll is None:
            messagebox.showwarning("Select Student", "Select a student record from the table first.")
            return
        if not messagebox.askyesno("Confirm Delete", f"Delete student with roll number {self.selected_roll}?"):
            return
        try:
            self.database.delete_student(self.selected_roll)
            self.refresh_table()
            self.clear_form()
            self.status_var.set("Student record deleted.")
        except Exception as exc:
            messagebox.showerror("Error", str(exc))

    def clear_form(self):
        for variable in self.variables.values():
            variable.set("")
        self.selected_roll = None
        for item in self.tree.selection():
            self.tree.selection_remove(item)
        self.roll_entry.focus_set()

    def on_select(self, event=None):
        selected = self.tree.selection()
        if not selected:
            return
        values = self.tree.item(selected[0], "values")
        self.selected_roll = str(values[0])
        for header, value in zip(HEADERS, values):
            self.variables[header].set(value)

    def refresh_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        query = self.search_var.get().strip().lower()
        students = self.database.get_students()
        visible = 0
        for student in students:
            if query and not any(query in str(value).lower() for value in student):
                continue
            self.tree.insert("", "end", values=student)
            visible += 1
        self.count_label.config(text=str(len(students)))
        self.status_var.set(f"Showing {visible} of {len(students)} student records.")

    def reset_search(self):
        self.search_var.set("")
        self.refresh_table()

    def export_csv(self):
        destination = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV files", "*.csv")], initialfile="Student_Records.csv")
        if not destination:
            return
        try:
            self.database.export_csv(destination)
            messagebox.showinfo("Export Complete", f"Records exported to:\n{destination}")
            self.status_var.set("CSV export completed.")
        except Exception as exc:
            messagebox.showerror("Export Error", str(exc))

    def backup_excel(self):
        destination = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")], initialfile=f"Student_Backup_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        if not destination:
            return
        try:
            self.database.backup(destination)
            messagebox.showinfo("Backup Complete", f"Backup saved to:\n{destination}")
            self.status_var.set("Excel backup completed.")
        except Exception as exc:
            messagebox.showerror("Backup Error", str(exc))

    def open_data_folder(self):
        folder = os.path.abspath(os.getcwd())
        try:
            if os.name == "nt":
                os.startfile(folder)
            elif os.name == "posix":
                import subprocess
                subprocess.Popen(["xdg-open", folder])
            else:
                messagebox.showinfo("Data Folder", folder)
        except Exception:
            messagebox.showinfo("Data Folder", folder)


def main():
    root = tk.Tk()
    try:
        StudentManagementApp(root)
    except Exception as exc:
        messagebox.showerror("Startup Error", str(exc))
        root.destroy()
        return
    root.mainloop()


if __name__ == "__main__":
    main()
