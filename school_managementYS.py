"""
School Management System
GUI built with Python + CustomTkinter (Entry, ComboBox, Buttons, Treeview, Frames + Grid)
Data is stored in a local SQLite file (school.db) so records persist.

Features: student records, search, attendance, grades, export to CSV.
"""
import csv
import re
import sqlite3
from datetime import date, datetime
from pathlib import Path
import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

CLASSES = ["Grade 1", "Grade 2", "Grade 3", "Grade 4", "Grade 5", "Grade 6",
           "Grade 7", "Grade 8", "Grade 9", "Grade 10", "Grade 11", "Grade 12"]
GENDERS = ["Male", "Female"]
SUBJECTS = ["Mathematics", "English", "Science", "History", "Geography",
            "Physics", "Chemistry", "Biology", "ICT"]
COLUMNS = ("id", "name", "gender", "age", "class", "phone", "email")
HEADINGS = ("Student ID", "Full Name", "Gender", "Age", "Class", "Phone", "Email")
SEARCH_FIELDS = ["All", "Student ID", "Full Name", "Class"]
# keep the database next to this script, wherever it is run from
DB_PATH = Path(__file__).with_name("school.db")


# ---------------------------------------------------------------- helpers
def export_rows_to_csv(rows, headings, default_name, parent=None):
    """Ask where to save, then write headings + rows to a CSV file (Excel-friendly)."""
    if not rows:
        messagebox.showinfo("Export", "There is nothing to export.", parent=parent)
        return
    path = filedialog.asksaveasfilename(
        parent=parent, title="Export to CSV", defaultextension=".csv",
        initialfile=default_name, filetypes=[("CSV files", "*.csv")])
    if not path:
        return
    try:
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(headings)
            writer.writerows(rows)
    except OSError as err:
        messagebox.showerror("Export Failed", f"Could not save the file:\n{err}",
                             parent=parent)
        return
    messagebox.showinfo("Export", f"Saved {len(rows)} row(s) to:\n{path}", parent=parent)


def make_tree(parent, cols, heads, widths, selectmode="extended"):
    """Build a Treeview with a scrollbar inside a frame. Returns (frame, tree)."""
    frame = ctk.CTkFrame(parent, fg_color="transparent")
    frame.grid_columnconfigure(0, weight=1)
    frame.grid_rowconfigure(0, weight=1)
    tree = ttk.Treeview(frame, columns=cols, show="headings", selectmode=selectmode)
    for col, head, w in zip(cols, heads, widths):
        tree.heading(col, text=head)
        tree.column(col, width=w, anchor="w")
    tree.grid(row=0, column=0, sticky="nsew")
    sb = ctk.CTkScrollbar(frame, command=tree.yview)
    sb.grid(row=0, column=1, sticky="ns")
    tree.configure(yscrollcommand=sb.set)
    return frame, tree


def letter_grade(avg):
    if avg >= 80:
        return "A"
    if avg >= 70:
        return "B"
    if avg >= 60:
        return "C"
    if avg >= 50:
        return "D"
    return "F"


def bring_to_front(win):
    """CustomTkinter windows sometimes open behind the main one."""
    def _raise():
        if win.winfo_exists():
            win.lift()
            win.focus_force()
    win.after(200, _raise)


# ------------------------------------------------------- report window
class ReportWindow(ctk.CTkToplevel):
    """Read-only table with an Export CSV button."""

    def __init__(self, master, title, headings, rows, filename):
        super().__init__(master)
        self.title(title)
        self.geometry("720x480")
        self.transient(master)
        self.headings = headings
        self.rows = rows
        self.filename = filename
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        cols = tuple(f"c{i}" for i in range(len(headings)))
        widths = [110] + [150] + [90] * (len(headings) - 2)
        frame, tree = make_tree(self, cols, headings, widths)
        frame.grid(row=0, column=0, sticky="nsew", padx=15, pady=(15, 5))
        for r in rows:
            tree.insert("", "end", values=r)

        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.grid(row=1, column=0, sticky="ew", padx=15, pady=(5, 15))
        bar.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(bar, text=f"Rows: {len(rows)}").grid(row=0, column=0, sticky="w")
        ctk.CTkButton(bar, text="Export CSV", width=120,
                      command=lambda: export_rows_to_csv(
                          self.rows, self.headings, self.filename, self)
                      ).grid(row=0, column=1)
        bring_to_front(self)


# ------------------------------------------------------ attendance window
class AttendanceWindow(ctk.CTkToplevel):
    def __init__(self, master, conn):
        super().__init__(master)
        self.conn = conn
        self.title("Attendance")
        self.geometry("680x560")
        self.minsize(600, 480)
        self.transient(master)
        self.loaded = None      # (class, date) currently shown
        self.students = []      # [(id, name)] currently shown
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=15, pady=(15, 5))
        ctk.CTkLabel(top, text="Class").grid(row=0, column=0, padx=(0, 5))
        self.c_class = ctk.CTkComboBox(top, values=CLASSES, width=120, state="readonly")
        self.c_class.set(CLASSES[0])
        self.c_class.grid(row=0, column=1, padx=(0, 15))
        ctk.CTkLabel(top, text="Date").grid(row=0, column=2, padx=(0, 5))
        self.e_date = ctk.CTkEntry(top, width=120)
        self.e_date.insert(0, date.today().isoformat())
        self.e_date.grid(row=0, column=3, padx=(0, 15))
        ctk.CTkButton(top, text="Load", width=90, command=self.load
                      ).grid(row=0, column=4)

        frame, self.tree = make_tree(self, ("id", "name", "status"),
                                     ("Student ID", "Full Name", "Status"),
                                     (110, 280, 120))
        frame.grid(row=1, column=0, sticky="nsew", padx=15, pady=5)
        self.tree.tag_configure("Present", foreground="#1e7e34")
        self.tree.tag_configure("Absent", foreground="#c0392b")

        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.grid(row=2, column=0, sticky="ew", padx=15, pady=(5, 5))
        ctk.CTkButton(btns, text="Mark Present", width=110, fg_color="#2e8b57",
                      hover_color="#226b43", command=lambda: self.mark("Present")
                      ).grid(row=0, column=0, padx=(0, 6))
        ctk.CTkButton(btns, text="Mark Absent", width=110, fg_color="#c0392b",
                      hover_color="#992d22", command=lambda: self.mark("Absent")
                      ).grid(row=0, column=1, padx=6)
        ctk.CTkButton(btns, text="All Present", width=110, fg_color="gray50",
                      hover_color="gray35",
                      command=lambda: self.mark("Present", all_rows=True)
                      ).grid(row=0, column=2, padx=6)
        ctk.CTkButton(btns, text="Save", width=110, command=self.save
                      ).grid(row=0, column=3, padx=6)

        btns2 = ctk.CTkFrame(self, fg_color="transparent")
        btns2.grid(row=3, column=0, sticky="ew", padx=15, pady=(0, 15))
        self.lbl = ctk.CTkLabel(btns2, text="Choose a class and date, then click Load.")
        self.lbl.grid(row=0, column=0, sticky="w")
        btns2.grid_columnconfigure(0, weight=1)
        ctk.CTkButton(btns2, text="Class Summary", width=120, fg_color="gray50",
                      hover_color="gray35", command=self.summary
                      ).grid(row=0, column=1, padx=6)
        ctk.CTkButton(btns2, text="Export CSV", width=110, fg_color="gray50",
                      hover_color="gray35", command=self.export
                      ).grid(row=0, column=2)
        bring_to_front(self)

    def get_date(self):
        text = self.e_date.get().strip()
        try:
            return datetime.strptime(text, "%Y-%m-%d").date().isoformat()
        except ValueError:
            messagebox.showwarning("Invalid Date", "Use the format YYYY-MM-DD, "
                                   "for example 2026-12-18.", parent=self)
            return None

    def load(self):
        cls = self.c_class.get()
        day = self.get_date()
        if not cls or day is None:
            return
        self.students = self.conn.execute(
            "SELECT student_id, name FROM students WHERE class=? ORDER BY name",
            (cls,)).fetchall()
        marked = dict(self.conn.execute(
            "SELECT student_id, status FROM attendance WHERE att_date=?",
            (day,)).fetchall())
        self.tree.delete(*self.tree.get_children())
        for sid, name in self.students:
            status = marked.get(sid, "Not marked")
            self.tree.insert("", "end", iid=sid, values=(sid, name, status),
                             tags=(status,))
        self.loaded = (cls, day)
        self.lbl.configure(text=f"{cls} - {day} - {len(self.students)} student(s)")
        if not self.students:
            messagebox.showinfo("No Students", f"No students are registered in {cls}.",
                                parent=self)

    def mark(self, status, all_rows=False):
        ids = self.tree.get_children() if all_rows else self.tree.selection()
        if not ids:
            messagebox.showwarning("No Selection", "Load a class and select "
                                   "one or more students first.", parent=self)
            return
        for iid in ids:
            self.tree.set(iid, "status", status)
            self.tree.item(iid, tags=(status,))

    def save(self):
        if not self.loaded:
            messagebox.showwarning("Nothing Loaded", "Click Load first.", parent=self)
            return
        _cls, day = self.loaded
        saved = 0
        for sid, _name in self.students:
            status = self.tree.set(sid, "status")
            if status in ("Present", "Absent"):
                self.conn.execute(
                    "INSERT OR REPLACE INTO attendance (student_id, att_date, status) "
                    "VALUES (?,?,?)", (sid, day, status))
                saved += 1
        self.conn.commit()
        messagebox.showinfo("Saved", f"Attendance saved for {saved} student(s).\n"
                            "Students left as 'Not marked' were skipped.", parent=self)

    def export(self):
        if not self.loaded:
            messagebox.showwarning("Nothing Loaded", "Click Load first.", parent=self)
            return
        cls, day = self.loaded
        rows = [(sid, name, cls, day, self.tree.set(sid, "status"))
                for sid, name in self.students]
        export_rows_to_csv(rows, ("Student ID", "Full Name", "Class", "Date", "Status"),
                           f"attendance_{cls.replace(' ', '')}_{day}.csv", self)

    def summary(self):
        cls = self.c_class.get()
        data = self.conn.execute(
            "SELECT s.student_id, s.name, "
            "COALESCE(SUM(a.status='Present'),0), COALESCE(SUM(a.status='Absent'),0), "
            "COUNT(a.status) "
            "FROM students s LEFT JOIN attendance a ON a.student_id = s.student_id "
            "WHERE s.class=? GROUP BY s.student_id ORDER BY s.name", (cls,)).fetchall()
        rows = []
        for sid, name, present, absent, total in data:
            rate = f"{present / total * 100:.0f}%" if total else "-"
            rows.append((sid, name, present, absent, total, rate))
        ReportWindow(self, f"Attendance Summary - {cls}",
                     ("Student ID", "Full Name", "Present", "Absent", "Days", "Rate"),
                     rows, f"attendance_summary_{cls.replace(' ', '')}.csv")


# ---------------------------------------------------------- grades window
class GradesWindow(ctk.CTkToplevel):
    def __init__(self, master, conn):
        super().__init__(master)
        self.conn = conn
        self.title("Grades")
        self.geometry("680x580")
        self.minsize(600, 500)
        self.transient(master)
        self.loaded = None      # (class, subject) currently shown
        self.students = []
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=15, pady=(15, 5))
        ctk.CTkLabel(top, text="Class").grid(row=0, column=0, padx=(0, 5))
        self.c_class = ctk.CTkComboBox(top, values=CLASSES, width=120, state="readonly")
        self.c_class.set(CLASSES[0])
        self.c_class.grid(row=0, column=1, padx=(0, 15))
        ctk.CTkLabel(top, text="Subject").grid(row=0, column=2, padx=(0, 5))
        self.c_subject = ctk.CTkComboBox(top, values=SUBJECTS, width=160)
        self.c_subject.set(SUBJECTS[0])
        self.c_subject.grid(row=0, column=3, padx=(0, 15))
        ctk.CTkButton(top, text="Load", width=90, command=self.load
                      ).grid(row=0, column=4)

        frame, self.tree = make_tree(self, ("id", "name", "score"),
                                     ("Student ID", "Full Name", "Score (0-100)"),
                                     (110, 280, 120), selectmode="browse")
        frame.grid(row=1, column=0, sticky="nsew", padx=15, pady=5)
        self.tree.bind("<<TreeviewSelect>>", self.on_pick)

        entry_bar = ctk.CTkFrame(self, fg_color="transparent")
        entry_bar.grid(row=2, column=0, sticky="ew", padx=15, pady=5)
        ctk.CTkLabel(entry_bar, text="Score for selected student").grid(
            row=0, column=0, padx=(0, 8))
        self.e_score = ctk.CTkEntry(entry_bar, width=90, placeholder_text="0-100")
        self.e_score.grid(row=0, column=1, padx=(0, 8))
        self.e_score.bind("<Return>", lambda e: self.set_score())
        ctk.CTkButton(entry_bar, text="Set Score", width=100, command=self.set_score
                      ).grid(row=0, column=2, padx=(0, 8))
        ctk.CTkLabel(entry_bar, text="(Enter moves to the next student)",
                     text_color="gray40").grid(row=0, column=3)

        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.grid(row=3, column=0, sticky="ew", padx=15, pady=(5, 15))
        bottom.grid_columnconfigure(0, weight=1)
        self.lbl = ctk.CTkLabel(bottom, text="Choose a class and subject, then click Load.")
        self.lbl.grid(row=0, column=0, sticky="w")
        ctk.CTkButton(bottom, text="Save All", width=100, command=self.save
                      ).grid(row=0, column=1, padx=6)
        ctk.CTkButton(bottom, text="Class Report", width=110, fg_color="gray50",
                      hover_color="gray35", command=self.report
                      ).grid(row=0, column=2, padx=6)
        ctk.CTkButton(bottom, text="Export CSV", width=100, fg_color="gray50",
                      hover_color="gray35", command=self.export
                      ).grid(row=0, column=3)
        bring_to_front(self)

    def load(self):
        cls = self.c_class.get()
        subject = self.c_subject.get().strip()
        if not cls or not subject:
            messagebox.showwarning("Missing Data", "Choose a class and a subject.",
                                   parent=self)
            return
        self.students = self.conn.execute(
            "SELECT student_id, name FROM students WHERE class=? ORDER BY name",
            (cls,)).fetchall()
        scores = dict(self.conn.execute(
            "SELECT student_id, score FROM grades WHERE subject=?", (subject,)).fetchall())
        self.tree.delete(*self.tree.get_children())
        for sid, name in self.students:
            score = f"{scores[sid]:g}" if sid in scores else ""
            self.tree.insert("", "end", iid=sid, values=(sid, name, score))
        self.loaded = (cls, subject)
        self.lbl.configure(text=f"{cls} - {subject} - {len(self.students)} student(s)")
        if not self.students:
            messagebox.showinfo("No Students", f"No students are registered in {cls}.",
                                parent=self)

    def on_pick(self, _event=None):
        sel = self.tree.selection()
        if len(sel) == 1:
            self.e_score.delete(0, "end")
            self.e_score.insert(0, str(self.tree.set(sel[0], "score")))

    def set_score(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("No Selection", "Select a student first.", parent=self)
            return
        text = self.e_score.get().strip()
        if text:
            try:
                value = float(text)
            except ValueError:
                messagebox.showwarning("Invalid Score", "Score must be a number.",
                                       parent=self)
                return
            if not 0 <= value <= 100:
                messagebox.showwarning("Invalid Score", "Score must be between 0 and 100.",
                                       parent=self)
                return
            text = f"{value:g}"
        self.tree.set(sel[0], "score", text)
        nxt = self.tree.next(sel[0])
        self.e_score.delete(0, "end")
        if nxt:
            self.tree.selection_set(nxt)
            self.tree.see(nxt)

    def save(self):
        if not self.loaded:
            messagebox.showwarning("Nothing Loaded", "Click Load first.", parent=self)
            return
        _cls, subject = self.loaded
        saved = 0
        for sid, _name in self.students:
            text = str(self.tree.set(sid, "score")).strip()
            if text:
                self.conn.execute(
                    "INSERT OR REPLACE INTO grades (student_id, subject, score) "
                    "VALUES (?,?,?)", (sid, subject, float(text)))
                saved += 1
            else:
                self.conn.execute("DELETE FROM grades WHERE student_id=? AND subject=?",
                                  (sid, subject))
        self.conn.commit()
        messagebox.showinfo("Saved", f"Saved {saved} score(s) for {subject}.", parent=self)

    def export(self):
        if not self.loaded:
            messagebox.showwarning("Nothing Loaded", "Click Load first.", parent=self)
            return
        cls, subject = self.loaded
        rows = [(sid, name, cls, subject, self.tree.set(sid, "score"))
                for sid, name in self.students]
        export_rows_to_csv(rows, ("Student ID", "Full Name", "Class", "Subject", "Score"),
                           f"grades_{cls.replace(' ', '')}_{subject}.csv", self)

    def report(self):
        cls = self.c_class.get()
        data = self.conn.execute(
            "SELECT s.student_id, s.name, COUNT(g.score), COALESCE(SUM(g.score),0), "
            "AVG(g.score) "
            "FROM students s LEFT JOIN grades g ON g.student_id = s.student_id "
            "WHERE s.class=? GROUP BY s.student_id ORDER BY s.name", (cls,)).fetchall()
        rows = []
        for sid, name, count, total, avg in data:
            if count:
                rows.append((sid, name, count, f"{total:g}", f"{avg:.1f}",
                             letter_grade(avg)))
            else:
                rows.append((sid, name, 0, "-", "-", "-"))
        ReportWindow(self, f"Class Report - {cls}",
                     ("Student ID", "Full Name", "Subjects", "Total", "Average", "Grade"),
                     rows, f"report_{cls.replace(' ', '')}.csv")


# -------------------------------------------------------------- main app
class SchoolApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("School Management System")
        self.geometry("1200x700")
        self.minsize(1050, 640)
        self.shown_rows = []

        self.conn = sqlite3.connect(DB_PATH)
        self.conn.execute(
            """CREATE TABLE IF NOT EXISTS students (
                student_id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                gender TEXT NOT NULL,
                age INTEGER NOT NULL,
                class TEXT NOT NULL,
                phone TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE)"""
        )
        self.conn.execute(
            """CREATE TABLE IF NOT EXISTS attendance (
                student_id TEXT NOT NULL,
                att_date TEXT NOT NULL,
                status TEXT NOT NULL,
                PRIMARY KEY (student_id, att_date))"""
        )
        self.conn.execute(
            """CREATE TABLE IF NOT EXISTS grades (
                student_id TEXT NOT NULL,
                subject TEXT NOT NULL COLLATE NOCASE,
                score REAL NOT NULL,
                PRIMARY KEY (student_id, subject))"""
        )
        self.conn.commit()

        # main window grid: left = form, right = table
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self.build_header()
        self.build_form()
        self.build_table()
        self.load_records()

    # ------------------------------------------------------------------ UI
    def build_header(self):
        header = ctk.CTkFrame(self, fg_color="#1f4e79", corner_radius=0)
        header.grid(row=0, column=0, columnspan=2, sticky="ew")
        ctk.CTkLabel(header, text="\U0001F393 School Management System",
                     font=("Segoe UI", 26, "bold"), text_color="white"
                     ).grid(row=0, column=0, padx=20, pady=14)

    def build_form(self):
        form = ctk.CTkFrame(self, corner_radius=12)
        form.grid(row=1, column=0, sticky="ns", padx=(15, 8), pady=15)
        ctk.CTkLabel(form, text="Student Details", font=("Segoe UI", 18, "bold")
                     ).grid(row=0, column=0, columnspan=2, pady=(15, 10))

        self.e_id = ctk.CTkEntry(form, width=220, placeholder_text="e.g. S001")
        self.e_name = ctk.CTkEntry(form, width=220, placeholder_text="Full name")
        self.c_gender = ctk.CTkComboBox(form, width=220, values=GENDERS, state="readonly")
        self.e_age = ctk.CTkEntry(form, width=220, placeholder_text="e.g. 15")
        self.c_class = ctk.CTkComboBox(form, width=220, values=CLASSES, state="readonly")
        self.e_phone = ctk.CTkEntry(form, width=220, placeholder_text="Digits only")
        self.e_email = ctk.CTkEntry(form, width=220, placeholder_text="name@example.com")

        rows = [("Student ID *", self.e_id), ("Full Name *", self.e_name),
                ("Gender *", self.c_gender), ("Age *", self.e_age),
                ("Class *", self.c_class), ("Phone *", self.e_phone),
                ("Email *", self.e_email)]
        for i, (text, widget) in enumerate(rows, start=1):
            ctk.CTkLabel(form, text=text, anchor="w").grid(
                row=i, column=0, padx=(15, 5), pady=7, sticky="w")
            widget.grid(row=i, column=1, padx=(5, 15), pady=7)
        self.c_gender.set("")
        self.c_class.set("")

        # buttons (2 x 2 grid inside their own frame)
        btns = ctk.CTkFrame(form, fg_color="transparent")
        btns.grid(row=len(rows) + 1, column=0, columnspan=2, pady=(15, 5))
        ctk.CTkButton(btns, text="Register", width=110, command=self.add_student
                      ).grid(row=0, column=0, padx=6, pady=6)
        ctk.CTkButton(btns, text="Update", width=110, fg_color="#2e8b57",
                      hover_color="#226b43", command=self.update_student
                      ).grid(row=0, column=1, padx=6, pady=6)
        ctk.CTkButton(btns, text="Delete", width=110, fg_color="#c0392b",
                      hover_color="#992d22", command=self.delete_selected
                      ).grid(row=1, column=0, padx=6, pady=6)
        ctk.CTkButton(btns, text="Clear", width=110, fg_color="gray50",
                      hover_color="gray35", command=self.clear_form
                      ).grid(row=1, column=1, padx=6, pady=6)

        # attendance + grades
        extra = ctk.CTkFrame(form, fg_color="transparent")
        extra.grid(row=len(rows) + 2, column=0, columnspan=2, pady=(5, 15))
        ctk.CTkButton(extra, text="Attendance", width=110, fg_color="#8e44ad",
                      hover_color="#6c3483",
                      command=lambda: self.open_window("att_win", AttendanceWindow)
                      ).grid(row=0, column=0, padx=6, pady=6)
        ctk.CTkButton(extra, text="Grades", width=110, fg_color="#d68910",
                      hover_color="#b3730d",
                      command=lambda: self.open_window("grades_win", GradesWindow)
                      ).grid(row=0, column=1, padx=6, pady=6)

    def build_table(self):
        right = ctk.CTkFrame(self, corner_radius=12)
        right.grid(row=1, column=1, sticky="nsew", padx=(8, 15), pady=15)
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)

        # search bar
        bar = ctk.CTkFrame(right, fg_color="transparent")
        bar.grid(row=0, column=0, columnspan=2, sticky="ew", padx=10, pady=10)
        bar.grid_columnconfigure(1, weight=1)
        self.c_search = ctk.CTkComboBox(bar, values=SEARCH_FIELDS, width=130, state="readonly")
        self.c_search.set("All")
        self.c_search.grid(row=0, column=0, padx=(0, 8))
        self.e_search = ctk.CTkEntry(bar, placeholder_text="Search students...")
        self.e_search.grid(row=0, column=1, sticky="ew", padx=(0, 8))
        self.e_search.bind("<Return>", lambda e: self.search())
        ctk.CTkButton(bar, text="Search", width=90, command=self.search
                      ).grid(row=0, column=2, padx=(0, 8))
        ctk.CTkButton(bar, text="Show All", width=90, fg_color="gray50",
                      hover_color="gray35", command=self.show_all
                      ).grid(row=0, column=3)

        # Treeview (ttk) styled to match
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", rowheight=30, font=("Segoe UI", 10),
                        background="white", fieldbackground="white")
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"),
                        background="#1f4e79", foreground="white")
        style.map("Treeview", background=[("selected", "#3a7ebf")])

        self.tree = ttk.Treeview(right, columns=COLUMNS, show="headings",
                                 selectmode="extended")
        widths = (90, 190, 80, 55, 90, 110, 200)
        for col, head, w in zip(COLUMNS, HEADINGS, widths):
            self.tree.heading(col, text=head)
            self.tree.column(col, width=w, anchor="w")
        self.tree.grid(row=1, column=0, sticky="nsew", padx=(10, 0), pady=(0, 5))
        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        sb = ctk.CTkScrollbar(right, command=self.tree.yview)
        sb.grid(row=1, column=1, sticky="ns", padx=(0, 10), pady=(0, 5))
        self.tree.configure(yscrollcommand=sb.set)

        # footer
        foot = ctk.CTkFrame(right, fg_color="transparent")
        foot.grid(row=2, column=0, columnspan=2, sticky="ew", padx=10, pady=(0, 10))
        foot.grid_columnconfigure(0, weight=1)
        self.lbl_count = ctk.CTkLabel(foot, text="Total: 0")
        self.lbl_count.grid(row=0, column=0, sticky="w")
        ctk.CTkButton(foot, text="Export CSV", width=120, fg_color="#2e8b57",
                      hover_color="#226b43", command=self.export_csv
                      ).grid(row=0, column=1, padx=(0, 8))
        ctk.CTkButton(foot, text="Delete All Records", width=150, fg_color="#c0392b",
                      hover_color="#992d22", command=self.delete_all
                      ).grid(row=0, column=2)

    # ---------------------------------------------------------- helpers
    def open_window(self, attr, window_class):
        """Open a tool window, or bring the existing one to the front."""
        win = getattr(self, attr, None)
        if win is not None and win.winfo_exists():
            win.lift()
            win.focus_force()
            return
        setattr(self, attr, window_class(self, self.conn))

    def get_form(self):
        return (self.e_id.get().strip(), self.e_name.get().strip(),
                self.c_gender.get().strip(), self.e_age.get().strip(),
                self.c_class.get().strip(), self.e_phone.get().strip(),
                self.e_email.get().strip().lower())

    def validate(self, data):
        sid, name, gender, age, cls, phone, email = data
        if not all(data):
            messagebox.showwarning("Missing Data", "Please fill in all required fields.")
            return False
        if not re.fullmatch(r"[0-9]+", age) or not (3 <= int(age) <= 100):
            messagebox.showwarning("Invalid Age", "Age must be a number between 3 and 100.")
            return False
        if not re.fullmatch(r"[0-9]{7,15}", phone):
            messagebox.showwarning("Invalid Phone", "Phone must contain 7-15 digits only.")
            return False
        if not re.match(r"^[\w.+-]+@[\w-]+\.[\w.-]+$", email):
            messagebox.showwarning("Invalid Email", "Please enter a valid email address.")
            return False
        return True

    def clear_form(self):
        for e in (self.e_id, self.e_name, self.e_age, self.e_phone, self.e_email):
            e.delete(0, "end")
        self.c_gender.set("")
        self.c_class.set("")
        self.tree.selection_remove(self.tree.selection())

    def load_records(self, rows=None):
        self.tree.delete(*self.tree.get_children())
        if rows is None:
            rows = self.conn.execute(
                "SELECT student_id, name, gender, age, class, phone, email "
                "FROM students ORDER BY student_id").fetchall()
        for r in rows:
            self.tree.insert("", "end", iid=r[0], values=r)
        self.shown_rows = list(rows)
        self.lbl_count.configure(text=f"Total: {len(rows)}")

    def on_select(self, _event=None):
        sel = self.tree.selection()
        if len(sel) != 1:
            return
        v = self.conn.execute(
            "SELECT student_id, name, gender, age, class, phone, email "
            "FROM students WHERE student_id=?", (sel[0],)).fetchone()
        self.clear_fields_only()
        self.e_id.insert(0, v[0])
        self.e_name.insert(0, v[1])
        self.c_gender.set(v[2])
        self.e_age.insert(0, v[3])
        self.c_class.set(v[4])
        self.e_phone.insert(0, v[5])
        self.e_email.insert(0, v[6])

    def clear_fields_only(self):
        for e in (self.e_id, self.e_name, self.e_age, self.e_phone, self.e_email):
            e.delete(0, "end")

    # -------------------------------------------------------- operations
    def add_student(self):
        data = self.get_form()
        if not self.validate(data):
            return
        sid, email = data[0], data[6]
        if self.conn.execute("SELECT 1 FROM students WHERE student_id=?", (sid,)).fetchone():
            messagebox.showerror("Duplicate", f"Student ID '{sid}' already exists.")
            return
        if self.conn.execute("SELECT 1 FROM students WHERE lower(email)=?", (email,)).fetchone():
            messagebox.showerror("Duplicate", f"Email '{email}' is already registered.")
            return
        self.conn.execute("INSERT INTO students VALUES (?,?,?,?,?,?,?)", data)
        self.conn.commit()
        self.load_records()
        self.clear_form()
        messagebox.showinfo("Success", "Student registered successfully!")

    def update_student(self):
        data = self.get_form()
        if not self.validate(data):
            return
        sid, name, gender, age, cls, phone, email = data
        if self.tree.selection() != (sid,):
            messagebox.showerror("Cannot Update", "Select the student in the table first "
                                 "(Student ID cannot be changed).")
            return
        if self.conn.execute("SELECT 1 FROM students WHERE lower(email)=? AND student_id<>?",
                             (email, sid)).fetchone():
            messagebox.showerror("Duplicate", "That email belongs to another student.")
            return
        self.conn.execute(
            "UPDATE students SET name=?, gender=?, age=?, class=?, phone=?, email=? "
            "WHERE student_id=?", (name, gender, age, cls, phone, email, sid))
        self.conn.commit()
        self.load_records()
        self.clear_form()
        messagebox.showinfo("Success", "Student record updated successfully!")

    def delete_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("No Selection", "Select one or more records to delete.")
            return
        if not messagebox.askyesno("Confirm Delete",
                                   f"Delete {len(sel)} selected record(s)?\n"
                                   "Their attendance and grades will be deleted too."):
            return
        for sid in sel:  # each row id is the Student ID
            self.conn.execute("DELETE FROM students WHERE student_id=?", (sid,))
            self.conn.execute("DELETE FROM attendance WHERE student_id=?", (sid,))
            self.conn.execute("DELETE FROM grades WHERE student_id=?", (sid,))
        self.conn.commit()
        self.load_records()
        self.clear_form()
        messagebox.showinfo("Deleted", "Selected record(s) deleted.")

    def delete_all(self):
        count = self.conn.execute("SELECT COUNT(*) FROM students").fetchone()[0]
        if count == 0:
            messagebox.showinfo("Empty", "There are no records to delete.")
            return
        if not messagebox.askyesno("Confirm Delete All",
                                   f"Delete ALL {count} records, including all attendance "
                                   "and grades? This cannot be undone."):
            return
        self.conn.execute("DELETE FROM students")
        self.conn.execute("DELETE FROM attendance")
        self.conn.execute("DELETE FROM grades")
        self.conn.commit()
        self.load_records()
        self.clear_form()
        messagebox.showinfo("Deleted", "All records deleted.")

    def export_csv(self):
        """Export whatever the table is currently showing (all students or search results)."""
        export_rows_to_csv(self.shown_rows, HEADINGS, "students.csv", self)

    def search(self):
        term = self.e_search.get().strip()
        if not term:
            messagebox.showwarning("Search", "Type something to search for.")
            return
        field = self.c_search.get()
        like = f"%{term}%"
        base = "SELECT student_id, name, gender, age, class, phone, email FROM students WHERE "
        if field == "Student ID":
            rows = self.conn.execute(base + "student_id LIKE ?", (like,)).fetchall()
        elif field == "Full Name":
            rows = self.conn.execute(base + "name LIKE ?", (like,)).fetchall()
        elif field == "Class":
            rows = self.conn.execute(base + "class LIKE ?", (like,)).fetchall()
        else:
            rows = self.conn.execute(
                base + "student_id LIKE ? OR name LIKE ? OR class LIKE ?",
                (like, like, like)).fetchall()
        if not rows:
            messagebox.showinfo("No Results", f"No matching record found for '{term}'.")
            return
        self.load_records(rows)

    def show_all(self):
        self.e_search.delete(0, "end")
        self.load_records()


if __name__ == "__main__":
    SchoolApp().mainloop()
