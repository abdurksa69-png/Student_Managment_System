from tkinter import *
from tkinter import messagebox, simpledialog, filedialog
from datetime import datetime
import csv
import json
import re

import mysql.connector


ACCENT = "#7c3aed"
BG = "#f8fafc"
CARD = "#ffffff"
TEXT = "#1e293b"
MUTED = "#64748b"
DANGER = "#dc2626"
WARNING = "#d97706"
SUCCESS = "#059669"


def install_ai_extra_features(app, toolbar_parent):
    """Attach extra AI tools to an existing StudentManagementSystem instance."""
    app.open_ai_student_summary = _open_ai_student_summary.__get__(app)
    app.open_ai_attendance_risk = _open_ai_attendance_risk.__get__(app)
    app.open_ai_notice_writer = _open_ai_notice_writer.__get__(app)
    app.open_ai_data_fix_suggestions = _open_ai_data_fix_suggestions.__get__(app)
    app.open_ai_natural_filter = _open_ai_natural_filter.__get__(app)
    app.export_ai_snapshot = _export_ai_snapshot.__get__(app)

    menu_button = Menubutton(
        toolbar_parent,
        text="AI TOOLS v",
        font=("Segoe UI", 11, "bold"),
        bg=ACCENT,
        fg="white",
        relief="flat",
        cursor="hand2",
        activebackground="#6d28d9",
        activeforeground="white",
        height=2,
        width=11,
    )
    menu_button.pack(side=LEFT, padx=(0, 8), pady=10)

    menu = Menu(menu_button, tearoff=0, font=("Segoe UI", 10))
    menu.add_command(label="Student Summary", command=app.open_ai_student_summary)
    menu.add_command(label="Attendance Risk", command=app.open_ai_attendance_risk)
    menu.add_command(label="Notice Writer", command=app.open_ai_notice_writer)
    menu.add_separator()
    menu.add_command(label="Data Fix Suggestions", command=app.open_ai_data_fix_suggestions)
    menu.add_command(label="Natural Filter", command=app.open_ai_natural_filter)
    menu.add_command(label="Export AI Snapshot", command=app.export_ai_snapshot)
    menu_button.config(menu=menu)
    menu_button.bind("<Button-1>", lambda event: _show_menu(menu_button, menu))
    return menu_button


def _show_menu(button, menu):
    try:
        menu.tk_popup(button.winfo_rootx(), button.winfo_rooty() + button.winfo_height(), 0)
    finally:
        menu.grab_release()


def _db_rows(sql, params=(), dictionary=False):
    conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db")
    cursor = conn.cursor(dictionary=dictionary)
    cursor.execute(sql, params)
    rows = cursor.fetchall()
    cursor.close()
    conn.close()
    return rows


def _student_roster():
    return _db_rows(
        "SELECT ID, Name, Department, Phone, Email, Address, Gender, BloodGroup "
        "FROM students ORDER BY ID",
        dictionary=True,
    )


def _attendance_rows():
    return _db_rows(
        "SELECT s.ID, s.Name, s.Department, a.date, a.status "
        "FROM students s LEFT JOIN attendance a ON s.ID = a.student_id "
        "ORDER BY s.ID, a.date",
        dictionary=True,
    )


def _selected_students(app):
    selected = app.tree.selection()
    if not selected:
        return []
    ids = [str(app.tree.item(item)["values"][0]) for item in selected]
    placeholders = ",".join(["%s"] * len(ids))
    return _db_rows(
        "SELECT ID, Name, Department, Phone, Email, Address, Gender, BloodGroup "
        f"FROM students WHERE ID IN ({placeholders}) ORDER BY Name",
        tuple(ids),
        dictionary=True,
    )


def _ai_reply(app, prompt, student_data=None, fallback="AI provider is offline."):
    service = getattr(app, "ai_service", None)
    if service and service.is_online():
        try:
            return service.chat(prompt, student_data or [], [])
        except Exception as exc:
            return f"AI request failed: {exc}\n\n{fallback}"
    return fallback


def _popup(app, title, text, width=760, height=560):
    win = Toplevel(app.window)
    win.title(title)
    win.geometry(f"{width}x{height}")
    win.configure(bg=BG)
    win.transient(app.window)

    header = Frame(win, bg=ACCENT, height=58)
    header.pack(fill=X)
    header.pack_propagate(False)
    Label(header, text=title.upper(), font=("Segoe UI", 16, "bold"), bg=ACCENT, fg="white").pack(
        side=LEFT, padx=18, pady=12
    )
    Button(header, text="Close", font=("Segoe UI", 10, "bold"), bg=DANGER, fg="white",
           relief="flat", command=win.destroy).pack(side=RIGHT, padx=12, pady=12)

    frame = Frame(win, bg=CARD)
    frame.pack(fill=BOTH, expand=True, padx=18, pady=18)
    scroll = Scrollbar(frame)
    scroll.pack(side=RIGHT, fill=Y)
    box = Text(frame, font=("Segoe UI", 10), wrap="word", bg="white", fg=TEXT,
               padx=14, pady=14, yscrollcommand=scroll.set)
    box.insert("1.0", text)
    box.config(state="disabled")
    box.pack(fill=BOTH, expand=True)
    scroll.config(command=box.yview)
    return win


def _open_ai_student_summary(self):
    students = _selected_students(self)
    if not students:
        return messagebox.showwarning("AI Student Summary", "Select one or more students first.")

    fallback_lines = []
    for s in students:
        fallback_lines.append(
            f"{s.get('Name')} ({s.get('ID')})\n"
            f"Department: {s.get('Department') or 'N/A'}\n"
            f"Contact: {s.get('Phone') or 'N/A'} | {s.get('Email') or 'N/A'}\n"
            f"Profile note: Record has {sum(1 for v in s.values() if v)} filled fields.\n"
        )
    fallback = "\n".join(fallback_lines)

    prompt = (
        "Write a concise admin-facing summary for these selected students. "
        "Mention missing contact fields, useful grouping details, and any follow-up actions. "
        "Do not invent facts.\n\n"
        + json.dumps(students, default=str)
    )
    text = _ai_reply(self, prompt, students, fallback)
    _popup(self, "AI Student Summary", text)


def _open_ai_attendance_risk(self):
    students = _student_roster()
    attendance = _attendance_rows()
    if not students:
        return messagebox.showinfo("AI Attendance Risk", "No student data found.")

    stats = {}
    for s in students:
        stats[s["ID"]] = {
            "id": s["ID"],
            "name": s["Name"],
            "department": s.get("Department") or "N/A",
            "present": 0,
            "late": 0,
            "absent": 0,
            "excused": 0,
            "marked": 0,
        }

    for row in attendance:
        sid = row.get("ID")
        status = row.get("status")
        if sid not in stats or not status:
            continue
        key = str(status).lower()
        if key in stats[sid]:
            stats[sid][key] += 1
            stats[sid]["marked"] += 1

    risky = []
    for item in stats.values():
        marked = item["marked"]
        rate = ((item["present"] + item["late"]) / marked * 100) if marked else None
        item["attendance_rate"] = rate
        if marked >= 3 and rate is not None and rate < 75:
            risky.append(item)

    risky.sort(key=lambda x: (x["attendance_rate"], -x["absent"]))
    lines = ["Attendance Risk Report", f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}", ""]
    if risky:
        for item in risky[:30]:
            lines.append(
                f"{item['id']} - {item['name']} | {item['department']} | "
                f"{item['attendance_rate']:.1f}% attendance "
                f"({item['present']} present, {item['late']} late, {item['absent']} absent, {item['excused']} excused)"
            )
    else:
        lines.append("No high-risk students found using the local rule: at least 3 marked days and below 75%.")

    fallback = "\n".join(lines)
    prompt = (
        "Analyze this attendance risk data for a student management admin. "
        "Return a short ranked risk report with concrete follow-up actions. "
        "Do not invent records.\n\n"
        f"Risk data: {json.dumps(risky[:50], default=str)}"
    )
    text = _ai_reply(self, prompt, students, fallback)
    _popup(self, "AI Attendance Risk", text)


def _open_ai_notice_writer(self):
    students = _selected_students(self)
    if not students:
        return messagebox.showwarning("AI Notice Writer", "Select one or more students first.")

    topic = simpledialog.askstring(
        "AI Notice Writer",
        "What should the notice be about?",
        parent=self.window,
    )
    if not topic:
        return

    names = ", ".join(s.get("Name", "") for s in students[:8])
    if len(students) > 8:
        names += f", and {len(students) - 8} more"
    fallback = (
        f"Subject: {topic}\n\n"
        f"Dear {names},\n\n"
        f"This is a reminder about {topic}. Please review the details and contact the office if you have questions.\n\n"
        "Regards,\nAdministration"
    )
    prompt = (
        "Write a polished student notice or email. Keep it clear, respectful, and practical. "
        "Use the selected student names only if appropriate. Include a subject line.\n\n"
        f"Topic: {topic}\nSelected students: {json.dumps(students, default=str)}"
    )
    text = _ai_reply(self, prompt, students, fallback)
    _popup(self, "AI Notice Writer", text, width=720, height=520)


def _open_ai_data_fix_suggestions(self):
    students = _student_roster()
    if not students:
        return messagebox.showinfo("AI Data Fix Suggestions", "No student data found.")

    suggestions = []
    for s in students:
        issues = []
        email = str(s.get("Email") or "").strip()
        phone = str(s.get("Phone") or "").strip()
        name = str(s.get("Name") or "").strip()
        dept = str(s.get("Department") or "").strip()
        gender = str(s.get("Gender") or "").strip()
        blood = str(s.get("BloodGroup") or "").strip()

        if name and name == name.upper() and len(name) > 3:
            issues.append("Name appears to be all caps")
        if email and not re.match(r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$", email):
            issues.append("Email format looks invalid")
        if phone:
            digits = re.sub(r"[^0-9]", "", phone)
            if len(digits) < 10 or len(digits) > 15:
                issues.append(f"Phone length looks unusual ({len(digits)} digits)")
        if not dept:
            issues.append("Department is missing")
        if gender and gender not in ["Male", "Female", "Other"]:
            issues.append("Gender is not standardized")
        if blood and blood not in ["A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"]:
            issues.append("Blood group is not standardized")
        if issues:
            suggestions.append({"student": s, "issues": issues})

    fallback_lines = ["Data Fix Suggestions", ""]
    if suggestions:
        for item in suggestions[:80]:
            s = item["student"]
            fallback_lines.append(f"{s.get('ID')} - {s.get('Name')}: " + "; ".join(item["issues"]))
    else:
        fallback_lines.append("No obvious formatting or completeness issues found.")

    fallback = "\n".join(fallback_lines)
    prompt = (
        "Review these student data quality issues and suggest clean, practical fixes. "
        "Do not claim any value was changed; these are suggestions only.\n\n"
        + json.dumps(suggestions[:80], default=str)
    )
    text = _ai_reply(self, prompt, students, fallback)
    _popup(self, "AI Data Fix Suggestions", text)


def _open_ai_natural_filter(self):
    query = simpledialog.askstring(
        "AI Natural Filter",
        "Describe the students to show:",
        parent=self.window,
    )
    if not query:
        return

    students = _student_roster()
    q = query.lower()
    matched = []
    for s in students:
        blob = " ".join(str(v).lower() for v in s.values())
        if q in blob:
            matched.append(str(s.get("ID")))

    known_depts = {str(s.get("Department") or "").lower(): str(s.get("Department") or "") for s in students}
    for key, value in known_depts.items():
        if key and key in q:
            matched.extend(str(s.get("ID")) for s in students if str(s.get("Department") or "").lower() == key)
    for gender in ["male", "female", "other"]:
        if gender in q:
            matched.extend(str(s.get("ID")) for s in students if str(s.get("Gender") or "").lower() == gender)
    for blood in ["a+", "a-", "b+", "b-", "ab+", "ab-", "o+", "o-"]:
        if blood in q:
            matched.extend(str(s.get("ID")) for s in students if str(s.get("BloodGroup") or "").lower() == blood)

    if getattr(self, "ai_service", None) and self.ai_service.is_online():
        prompt = (
            "Return only a JSON array of student IDs matching this natural-language filter. "
            "Use partial matching for names and exact matching for department, gender, and blood group when stated.\n\n"
            f"Filter: {query}\nStudents: {json.dumps(students, default=str)}"
        )
        response = self.ai_service.chat(prompt, students, [])
        ai_ids = re.findall(r'["\']([A-Za-z0-9_\-]+)["\']', response or "")
        if ai_ids:
            matched = ai_ids

    ids = list(dict.fromkeys(matched))
    if ids:
        self._ai_filter_table_by_ids(ids)
        self.row_count_label.config(text=f"AI filter: {len(ids)} possible match(es)")
    else:
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.row_count_label.config(text="AI filter: 0 matches")
        messagebox.showinfo("AI Natural Filter", "No matching students found.")


def _export_ai_snapshot(self):
    students = _student_roster()
    if not students:
        return messagebox.showinfo("Export AI Snapshot", "No student data found.")

    filename = filedialog.asksaveasfilename(
        defaultextension=".csv",
        initialfile=f"ai_student_snapshot_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
        filetypes=[("CSV", "*.csv")],
    )
    if not filename:
        return

    fieldnames = [
        "ID",
        "Name",
        "Department",
        "Phone",
        "Email",
        "Address",
        "Gender",
        "BloodGroup",
        "AI_Completeness",
        "AI_Flags",
    ]
    with open(filename, "w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames)
        writer.writeheader()
        for s in students:
            filled = sum(1 for key in ["Name", "Department", "Phone", "Email", "Address", "Gender", "BloodGroup"] if s.get(key))
            flags = []
            if not s.get("Email"):
                flags.append("missing email")
            if not s.get("Phone"):
                flags.append("missing phone")
            if not s.get("Address"):
                flags.append("missing address")
            row = dict(s)
            row["AI_Completeness"] = f"{filled}/7"
            row["AI_Flags"] = ", ".join(flags) if flags else "ok"
            writer.writerow(row)

    messagebox.showinfo("Export AI Snapshot", f"Exported {len(students)} students.")
