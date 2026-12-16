# ============================================================
# STUDENT MANAGEMENT SYSTEM
# A full-featured desktop app built with Python Tkinter and MySQL.
# Supports: Add / Search / Update / Delete students, Attendance
# tracking, Analytics charts, PDF & Excel/CSV export-import,
# and a general-purpose AI Assistant tab.
#
# AI FEATURES:
#   - AI Chat tab (general-purpose assistant, multi-turn, Settings dialog
#     with provider selector + "Test" buttons)
#   - AI Smart Search (natural-language student search)
#   - AI duplicate detection when adding a student
#   - AI soft-validation warnings when adding a student
#   - AI data cleaning on Excel/CSV import
#   - AI Data Quality Check (duplicates + anomalies across the DB)
#   - AI Insights popup (quick stats + optional AI-written insight)
#
# FIXES IN THIS VERSION:
#   - All AI network calls now run in a background thread (UI no longer
#     freezes, "Thinking..." is actually displayed).
#   - Failed AI replies are no longer saved into the chat history.
#   - Smart Search / Insights use ai_service.ask() (clean one-off call,
#     real error handling, IDs validated against the database).
#   - Settings dialog: provider selector, Test buttons, no more
#     accidentally overriding your provider with an old key.
#   - Duplicate detection no longer flags everyone in the same department.
#   - Attendance: save_attendance() only saved the LAST row, and the live
#     stats only counted the last row (loop indentation bugs) - fixed.
#   - Student IDs such as "001" were turned into integers (lost leading
#     zeros) when read back from the table - fixed.
# ============================================================

from tkinter import *
from tkinter import ttk, filedialog, messagebox
import time
import threading
import difflib
import mysql.connector
import csv
from datetime import datetime
import re
import os
import json

# ==================== OPTIONAL LIBRARY SETUP ====================
# Each optional library is imported inside a try/except so the app
# can still launch even if some libraries are missing.

try:
    import matplotlib
    matplotlib.use('TkAgg')                          # Use the Tk-compatible backend
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    from matplotlib.figure import Figure
    MATPLOTLIB_AVAILABLE = True
except ImportError:
    MATPLOTLIB_AVAILABLE = False
    print("⚠️ matplotlib not found. Install: pip install matplotlib")

try:
    from reportlab.lib.pagesizes import A4, letter
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch, cm
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                    Paragraph, Spacer, HRFlowable,
                                    PageBreak, KeepTogether)
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False
    print("⚠️ reportlab not found. Install: pip install reportlab")

try:
    from tkcalendar import DateEntry, Calendar   # Provides a calendar date-picker widget
    TKCALENDAR_AVAILABLE = True
except ImportError:
    TKCALENDAR_AVAILABLE = False
    print("⚠️ tkcalendar not found. Install: pip install tkcalendar")

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False
    print("⚠️ openpyxl not found. Install: pip install openpyxl")

# ==================== COLOR PALETTE ====================
# Light-mode color tokens used throughout the UI.
COLORS = {
    'bg_primary': '#f8fafc', 'bg_secondary': '#ffffff',
    'bg_card': '#f1f5f9', 'accent_primary': '#3b82f6',
    'accent_success': '#10b981', 'accent_warning': '#f59e0b',
    'accent_danger': '#ef4444', 'accent_info': '#06b6d4',
    'text_primary': '#1e293b', 'text_secondary': '#475569',
    'text_muted': '#64748b', 'border': '#e2e8f0'
}

# Dark-mode color tokens — applied when the user toggles the theme.
DARK_COLORS = {
    'bg_primary': '#0f172a', 'bg_secondary': '#1e293b',
    'bg_card': '#334155', 'accent_primary': '#60a5fa',
    'accent_success': '#34d399', 'accent_warning': '#fbbf24',
    'accent_danger': '#f87171', 'accent_info': '#22d3ee',
    'text_primary': '#f1f5f9', 'text_secondary': '#cbd5e1',
    'text_muted': '#94a3b8', 'border': '#475569'
}

# Colors cycled through when drawing multiple chart segments/bars.
CHART_COLORS = [
    '#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#06b6d4',
    '#8b5cf6', '#ec4899', '#14b8a6', '#f97316', '#6366f1'
]

# ==================== COLUMN NAME ALIASES ====================
# Maps common raw column names (from Excel/CSV) to canonical names
# used internally. Allows flexible import headers like "mobile" → "Phone".
COLUMN_ALIASES = {
    'id': 'ID', 'student id': 'ID', 'studentid': 'ID',
    'student_id': 'ID', 'name': 'Name', 'full name': 'Name',
    'fullname': 'Name', 'student name': 'Name',
    'department': 'Department', 'dept': 'Department',
    'phone': 'Phone', 'mobile': 'Phone', 'phone no': 'Phone',
    'phonenumber': 'Phone', 'phone_number': 'Phone',
    'email': 'Email', 'e-mail': 'Email', 'emailid': 'Email',
    'address': 'Address', 'gender': 'Gender',
    'bloodgroup': 'BloodGroup', 'blood group': 'BloodGroup',
    'blood': 'BloodGroup', 'blood_type': 'BloodGroup',
    'blood type': 'BloodGroup',
}

# ═══ AI FEATURE ═══ Department abbreviation mapping used by AI import cleaning
DEPT_ABBREV_MAP = {
    'cs': 'CSE', 'cse': 'CSE', 'computer science': 'CSE',
    'computer science and engineering': 'CSE', 'comp sci': 'CSE',
    'computer sci': 'CSE', 'cs&e': 'CSE',
    'eee': 'EEE', 'electrical': 'EEE', 'ee': 'EEE',
    'electrical & electronic': 'EEE', 'electrical and electronic': 'EEE',
    'ece': 'ECE', 'electronics': 'ECE', 'electronics & communication': 'ECE',
    'electronics and communication': 'ECE',
    'mech': 'ME', 'mechanical': 'ME', 'mechanical engineering': 'ME',
    'civil': 'CE', 'civil engineering': 'CE',
    'it': 'IT', 'information technology': 'IT',
    'bba': 'BBA', 'mba': 'MBA', 'bca': 'BCA', 'mca': 'MCA',
    'bio': 'Biotechnology', 'biotech': 'Biotechnology',
    'chem': 'Chemistry', 'physics': 'Physics', 'math': 'Mathematics',
    'maths': 'Mathematics', 'english': 'English',
}


class StudentManagementSystem:
    """
    Main application class.
    Builds the entire Tkinter UI, manages DB connections, and
    implements all CRUD + attendance + analytics + report + AI features.
    """

    def __init__(self):
        self.window = Tk()
        self.dark_mode = False           # Tracks current theme state
        self.sort_reverse = False        # Direction flag for treeview column sort
        self.sort_column = None          # Currently sorted column name
        self.active_filters = {}         # Stores active filter values
        self.institution_name = "My Institution"   # Used in PDF report headers
        self.update_original_id = None   # Holds the original ID when editing a student
        self.ai_history = []             # Multi-turn conversation history for the AI chat tab
        self.ai_service = None           # Set by _init_ai_service()
        self._ai_busy = False            # True while a chat request is running
        self._ai_epoch = 0               # Incremented on "New Chat" to drop stale replies
        self.setup_window()
        self.create_widgets()
        self.connect_database()
        self.update_datetime()           # Start the live clock ticker

    def setup_window(self):
        """Configure the root window: title, size, minimum size, and keyboard shortcuts."""
        self.window.title("🎓 Student Management System")
        self.window.geometry("1600x900")
        self.window.minsize(1400, 800)
        self.window.configure(bg=COLORS['bg_primary'])
        # Keyboard shortcuts for quick access to common actions
        self.window.bind('<Control-n>', lambda e: self.add_id.focus())        # Focus Add-ID field
        self.window.bind('<Control-f>', lambda e: self.search_entry.focus())  # Focus Search box
        self.window.bind('<Control-r>', lambda e: self.connect_database())    # Refresh table
        self.window.bind('<Delete>', lambda e: self._on_delete_key(e))         # Delete selected
        self.window.bind('<F5>', lambda e: self.connect_database())            # Reload from DB
        self.window.bind('<Control-a>', lambda e: self.open_attendance_window())
        self.window.bind('<Control-e>', lambda e: self.show_export_menu(None))

    def _on_delete_key(self, event):
        """Delete key shortcut — ignored while typing in an Entry/Text box
        (otherwise pressing Delete in the AI chat box would delete students!)."""
        try:
            if isinstance(event.widget, (Entry, Text, ttk.Entry, ttk.Combobox)):
                return
        except Exception:
            pass
        self.delete_student()

    # ------------------------------------------------------------
    # Small helpers
    # ------------------------------------------------------------

    def _run_async(self, work, done):
        """
        Run work() in a background thread and call done(value, error) back on
        the Tk main thread. Keeps the UI responsive during network calls.
        """
        result = {}

        def runner():
            try:
                result['value'] = work()
            except Exception as ex:
                result['error'] = ex
            result['done'] = True

        threading.Thread(target=runner, daemon=True).start()

        def poll():
            if result.get('done'):
                try:
                    done(result.get('value'), result.get('error'))
                except TclError:
                    pass   # a widget was closed while waiting
            else:
                self.window.after(100, poll)

        self.window.after(100, poll)

    def _tree_id(self, item):
        """Return the Student ID of a main-table row as a STRING
        (tree.item()['values'] converts '001' into the integer 1)."""
        return str(self.tree.set(item, 'ID'))

    def create_widgets(self):
        """Top-level layout builder: header → main container → left panel → right panel."""
        self.create_header()
        self.create_main_container()
        self.create_left_panel()
        self.create_right_panel()

    def create_header(self):
        """
        Build the top header bar containing:
        - App title
        - Live clock and date
        - Dark/light mode toggle button
        """
        self.header = Frame(self.window, bg=COLORS['bg_secondary'], height=80)
        self.header.pack(fill=X, padx=20, pady=(20, 15))
        self.header.pack_propagate(False)   # Prevent the frame from shrinking to fit children
        Label(self.header, text="🎓 STUDENT MANAGEMENT SYSTEM",
              font=("Segoe UI", 26, "bold"), bg=COLORS['bg_secondary'],
              fg=COLORS['accent_primary']).pack(side=LEFT, pady=22)
        # Theme toggle: moon = switch to dark, sun = switch to light
        self.theme_btn = Button(self.header, text="🌙", font=("Segoe UI", 16),
                                bg=COLORS['bg_secondary'], fg=COLORS['text_primary'],
                                relief="flat", command=self.toggle_theme, cursor="hand2",
                                activebackground=COLORS['bg_card'])
        self.theme_btn.pack(side=RIGHT, padx=10, pady=18)
        # Date label — updated every second by update_datetime()
        self.date_label = Label(self.header, font=("Segoe UI", 12),
                                bg=COLORS['bg_secondary'], fg=COLORS['text_secondary'])
        self.date_label.pack(side=RIGHT, padx=(0, 15), pady=18)
        # Time label — updated every second
        self.time_label = Label(self.header, font=("Segoe UI", 12, "bold"),
                                bg=COLORS['bg_secondary'], fg=COLORS['accent_primary'])
        self.time_label.pack(side=RIGHT, pady=18)

    def create_main_container(self):
        """
        Create the two-column layout:
        - Left panel (fixed 460px wide): forms for AI Chat / Add / Search / Update / Delete
        - Right panel (expanding): stat cards, filters, toolbar, and the student table
        """
        self.main_container = Frame(self.window, bg=COLORS['bg_primary'])
        self.main_container.pack(fill=BOTH, expand=True, padx=20, pady=(0, 20))
        self.left_panel = Frame(self.main_container, bg=COLORS['bg_card'],
                                width=460, relief="flat", bd=1)
        self.left_panel.pack(side=LEFT, fill=Y, padx=(0, 20))
        self.left_panel.pack_propagate(False)   # Keep fixed width
        self.right_panel = Frame(self.main_container, bg=COLORS['bg_secondary'],
                                 relief="flat", bd=1)
        self.right_panel.pack(side=RIGHT, fill=BOTH, expand=True)

    def create_left_panel(self):
        """
        Build a tabbed notebook in the left panel with five tabs:
        🤖 AI Chat | ➕ Add New | 🔍 Search | ✏️ Update | 🗑️ Delete
        """
        style = ttk.Style()
        style.configure("Left.TNotebook", background=COLORS['bg_card'],
                        borderwidth=0, relief="flat")
        style.configure("Left.TNotebook.Tab", font=("Segoe UI", 11, "bold"),
                        padding=[20, 8], background=COLORS['bg_secondary'],
                        foreground=COLORS['text_muted'])
        style.map("Left.TNotebook.Tab",
                  background=[('selected', COLORS['accent_primary'])],
                  foreground=[('selected', 'white')])
        self.left_notebook = ttk.Notebook(self.left_panel, style="Left.TNotebook")
        self.left_notebook.pack(fill=BOTH, expand=True, padx=5, pady=5)

        # Create a Frame for each tab
        self.tab_ai = Frame(self.left_notebook, bg=COLORS['bg_card'])
        self.tab_add = Frame(self.left_notebook, bg=COLORS['bg_card'])
        self.tab_search = Frame(self.left_notebook, bg=COLORS['bg_card'])
        self.tab_update = Frame(self.left_notebook, bg=COLORS['bg_card'])
        self.tab_delete = Frame(self.left_notebook, bg=COLORS['bg_card'])

        # Add tabs to notebook (AI Chat first)
        self.left_notebook.add(self.tab_ai, text="  🤖 AI Chat  ")
        self.left_notebook.add(self.tab_add, text="  ➕ Add New  ")
        self.left_notebook.add(self.tab_search, text="  🔍 Search  ")
        self.left_notebook.add(self.tab_update, text="  ✏️ Update  ")
        self.left_notebook.add(self.tab_delete, text="  🗑️ Delete  ")

        # Populate each tab
        self.create_ai_chat_tab(self.tab_ai)
        self.create_add_section(self.tab_add)
        self.create_search_section(self.tab_search)
        self.create_update_section(self.tab_update)
        self.create_delete_section(self.tab_delete)

    def create_ai_chat_tab(self, parent):
        """
        Create the AI Chat tab in the left notebook.
        This is a full general-purpose AI assistant (not limited to student
        questions) backed by ai_service.py. Includes a provider status
        indicator, a ⚙️ Settings dialog for API keys, and a 🗑️ New Chat
        button to reset the conversation.
        """
        frame = Frame(parent, bg=COLORS['bg_card'])
        frame.pack(fill=BOTH, expand=True, padx=5, pady=5)

        # Header
        Label(frame, text="🤖 AI ASSISTANT", font=("Segoe UI", 15, "bold"),
              bg=COLORS['bg_card'], fg='#8b5cf6').pack(pady=(15, 5))

        # Provider indicator + controls row
        status_row = Frame(frame, bg=COLORS['bg_card'])
        status_row.pack(fill=X, padx=10, pady=(0, 10))
        self.ai_provider_label = Label(status_row, text="⏳ Loading AI...",
                                       font=("Segoe UI", 9), bg=COLORS['bg_card'],
                                       fg=COLORS['text_muted'])
        self.ai_provider_label.pack(side=LEFT)
        Button(status_row, text="⚙️ Settings", font=("Segoe UI", 8, "bold"),
               bg=COLORS['bg_secondary'], fg=COLORS['text_primary'], relief="flat",
               cursor="hand2", padx=6, pady=2,
               command=self._ai_open_settings).pack(side=RIGHT, padx=(4, 0))
        Button(status_row, text="🗑️ New Chat", font=("Segoe UI", 8, "bold"),
               bg=COLORS['bg_secondary'], fg=COLORS['text_primary'], relief="flat",
               cursor="hand2", padx=6, pady=2,
               command=self._ai_new_chat).pack(side=RIGHT, padx=(4, 0))

        # Chat display area (scrollable)
        chat_container = Frame(frame, bg='#e2e8f0', relief="solid", bd=1)
        chat_container.pack(fill=BOTH, expand=True, padx=10, pady=(0, 10))

        self.ai_chat_canvas = Canvas(chat_container, bg='#f8fafc', highlightthickness=0)
        chat_scrollbar = ttk.Scrollbar(chat_container, orient="vertical",
                                       command=self.ai_chat_canvas.yview)
        self.ai_chat_frame = Frame(self.ai_chat_canvas, bg='#f8fafc')

        self.ai_chat_frame.bind("<Configure>",
                                lambda e: self.ai_chat_canvas.configure(
                                    scrollregion=self.ai_chat_canvas.bbox("all")))

        self.ai_chat_canvas.create_window((0, 0), window=self.ai_chat_frame,
                                          anchor="nw", width=410)
        self.ai_chat_canvas.configure(yscrollcommand=chat_scrollbar.set)

        chat_scrollbar.pack(side=RIGHT, fill=Y)
        self.ai_chat_canvas.pack(side=LEFT, fill=BOTH, expand=True)

        # Mouse wheel for chat
        def _chat_mousewheel(event):
            self.ai_chat_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        self.ai_chat_canvas.bind("<Enter>",
                                 lambda e: self.ai_chat_canvas.bind_all("<MouseWheel>", _chat_mousewheel))
        self.ai_chat_canvas.bind("<Leave>",
                                 lambda e: self.ai_chat_canvas.unbind_all("<MouseWheel>"))

        # Quick action buttons — mix of data questions and general-assistant examples
        quick_frame = Frame(frame, bg=COLORS['bg_card'])
        quick_frame.pack(fill=X, padx=10, pady=(0, 5))

        quick_questions = [
            ("📊 Summary", "Give me a summary of all students"),
            ("🏢 Departments", "Show department breakdown"),
            ("🩸 Blood Groups", "Show blood group distribution"),
            ("✍️ Draft Email", "Write a short, friendly email reminding students about tomorrow's exam"),
        ]

        for text, question in quick_questions:
            btn = Button(quick_frame, text=text, font=("Segoe UI", 8, "bold"),
                         bg=COLORS['bg_secondary'], fg=COLORS['text_primary'],
                         relief="flat", cursor="hand2", padx=6, pady=3,
                         command=lambda q=question: self._ai_quick_ask(q))
            btn.pack(side=LEFT, padx=2)

        # Input area
        input_frame = Frame(frame, bg=COLORS['bg_card'])
        input_frame.pack(fill=X, padx=10, pady=(0, 10))

        self.ai_input = Entry(input_frame, font=("Segoe UI", 11), bg="white",
                              fg=COLORS['text_primary'], relief="solid", bd=1,
                              insertbackground='#8b5cf6', highlightthickness=2,
                              highlightcolor='#8b5cf6')
        self.ai_input.pack(side=LEFT, fill=X, expand=True, ipady=8, padx=(0, 8))
        self.ai_input.bind('<Return>', lambda e: self._ai_send_message())

        Button(input_frame, text="📤", font=("Segoe UI", 14), bg='#8b5cf6',
               fg="white", relief="flat", cursor="hand2", width=3,
               command=self._ai_send_message).pack(side=RIGHT, ipady=6)

        # Initialize AI service
        self._init_ai_service()

    def _init_ai_service(self):
        """Initialize the AI service and show a welcome message describing
        its full general-purpose capabilities."""
        try:
            from ai_service import get_ai_service
            self.ai_service = get_ai_service()
            self._refresh_ai_status_label()

            if self.ai_service.is_online():
                welcome = (
                    "👋 Hi! I'm your AI assistant — and I can help with pretty much "
                    "anything, not just student records:\n\n"
                    "• Answer questions about your students (\"How many in CS dept?\", "
                    "\"Show blood group distribution\", \"Find student named John\")\n"
                    "• Write or edit text (emails, notices, reports)\n"
                    "• Explain concepts, help with code, do math, brainstorm ideas\n"
                    "• Just chat about anything else too!\n\n"
                    "💡 Tip: Click the quick buttons below, or type your own question. "
                    "You can also try 🤖 AI Smart Search on the Search tab, or 🧠 AI CHECK "
                    "and 💡 AI Insight on the main toolbar."
                )
            else:
                welcome = (
                    "👋 Hello! I'm your AI assistant, currently running in offline mode "
                    "(no API key configured yet), so I can only answer a few basic "
                    "questions about your student data.\n\n"
                    "Click ⚙️ Settings above and add a free API key from Anthropic, "
                    "OpenAI, or Google Gemini to unlock full general-purpose AI — "
                    "writing, explanations, code help, and anything else you'd ask "
                    "a normal AI assistant."
                )

            self._ai_add_message("bot", welcome)

        except ImportError as e:
            self.ai_service = None
            self.ai_provider_label.config(text="❌ ai_service.py not found",
                                          fg=COLORS['accent_danger'])
            self._ai_add_message("bot",
                                 "❌ AI service could not be imported!\n\n"
                                 "Make sure 'ai_service.py' is in the same folder "
                                 "as this app, then restart.\n\n"
                                 f"Details: {e}")
        except Exception as e:
            # Any other error inside ai_service.py (syntax error, etc.)
            self.ai_service = None
            self.ai_provider_label.config(text="❌ AI service failed to load",
                                          fg=COLORS['accent_danger'])
            self._ai_add_message("bot", f"❌ AI service failed to load:\n\n{e}")

    def _refresh_ai_status_label(self):
        """Update the small provider status label based on current AI service state."""
        if not self.ai_service:
            return
        if self.ai_service.is_online():
            self.ai_provider_label.config(
                text=f"🟢 {self.ai_service.get_provider_name()}", fg=COLORS['accent_success'])
        else:
            self.ai_provider_label.config(
                text=f"🟡 {self.ai_service.get_provider_name()}", fg=COLORS['accent_warning'])

    def _ai_add_message(self, sender: str, text: str):
        """Add a message bubble to the chat"""
        bubble_frame = Frame(self.ai_chat_frame, bg='#f8fafc')
        bubble_frame.pack(fill=X, padx=8, pady=4)

        if sender == "user":
            # User message - right aligned
            Label(bubble_frame, text="You", font=("Segoe UI", 8, "bold"),
                  bg='#f8fafc', fg=COLORS['text_muted']).pack(anchor='e', padx=5)
            bubble = Label(bubble_frame, text=text, font=("Segoe UI", 10),
                           bg=COLORS['accent_primary'], fg="white",
                           wraplength=350, justify='left', padx=12, pady=8,
                           relief="flat")
            bubble.pack(anchor='e', ipady=2)
        else:
            # Bot message - left aligned
            Label(bubble_frame, text="🤖 AI", font=("Segoe UI", 8, "bold"),
                  bg='#f8fafc', fg='#8b5cf6').pack(anchor='w', padx=5)
            bubble = Label(bubble_frame, text=text, font=("Segoe UI", 10),
                           bg=COLORS['bg_secondary'], fg=COLORS['text_primary'],
                           wraplength=350, justify='left', padx=12, pady=8,
                           relief="flat", highlightbackground='#e2e8f0',
                           highlightthickness=1)
            bubble.pack(anchor='w', ipady=2)

        # Scroll to bottom
        self.ai_chat_canvas.update_idletasks()
        self.ai_chat_canvas.yview_moveto(1.0)

    def _ai_get_student_data(self) -> list:
        """Fetch all student data from database for AI context"""
        try:
            conn = mysql.connector.connect(host="localhost", user="root",
                                           password="", database="student_db")
            cursor = conn.cursor(dictionary=True)
            cursor.execute("SELECT ID, Name, Department, Phone, Email, Gender, BloodGroup, Address FROM students")
            data = cursor.fetchall()
            cursor.close()
            conn.close()
            return data
        except Exception as e:
            print(f"⚠️ Could not load student data for AI: {e}")
            return []

    def _ai_send_message(self):
        """Send user message and get the AI response (in a background thread),
        maintaining multi-turn history."""
        if not self.ai_service:
            self._ai_add_message("bot", "❌ AI service not initialized.")
            return

        if self._ai_busy:
            return   # a request is already running

        message = self.ai_input.get().strip()
        if not message:
            return

        self.ai_input.delete(0, END)
        self._ai_add_message("user", message)

        # Show typing indicator
        typing_label = Label(self.ai_chat_frame, text="🤔 Thinking...",
                             font=("Segoe UI", 10, "italic"), bg='#f8fafc',
                             fg=COLORS['text_muted'])
        typing_label.pack(anchor='w', padx=13, pady=2)
        self.ai_chat_canvas.update_idletasks()
        self.ai_chat_canvas.yview_moveto(1.0)

        self._ai_busy = True
        epoch = self._ai_epoch
        history_snapshot = list(self.ai_history)

        def work():
            student_data = self._ai_get_student_data()
            response = self.ai_service.chat(message, student_data, history_snapshot)
            return response, bool(self.ai_service.last_ok)

        def done(result, error):
            if epoch != self._ai_epoch:
                return   # user started a New Chat meanwhile; drop this reply
            self._ai_busy = False
            try:
                typing_label.destroy()
            except TclError:
                pass
            if error:
                self._ai_add_message("bot", f"⚠️ Unexpected error: {error}")
                return
            response, ok = result
            # Only real AI answers go into the conversation history —
            # error / offline messages would confuse later turns.
            if ok:
                self.ai_history.append({"role": "user", "content": message})
                self.ai_history.append({"role": "assistant", "content": response})
            self._ai_add_message("bot", response)

        self._run_async(work, done)

    def _ai_quick_ask(self, question: str):
        """Handle quick action button clicks"""
        self.ai_input.delete(0, END)
        self.ai_input.insert(0, question)
        self._ai_send_message()

    def _ai_new_chat(self):
        """Clear the AI conversation history and reset the chat display."""
        self._ai_epoch += 1
        self._ai_busy = False
        self.ai_history = []
        for w in self.ai_chat_frame.winfo_children():
            w.destroy()
        self._ai_add_message("bot", "👋 Started a new conversation. What can I help you with?")

    def _ai_open_settings(self):
        """
        Settings dialog: choose the provider, paste API keys, and TEST each
        key. Keys are saved to ai_config.json next to ai_service.py.
        If the chosen provider fails, the others with a key are tried
        automatically.
        """
        if not self.ai_service:
            return messagebox.showerror("❌", "AI service not available.")

        dlg = Toplevel(self.window)
        dlg.title("⚙️ AI Settings")
        dlg.configure(bg="white")
        dlg.resizable(False, False)
        dlg.transient(self.window)
        dlg.grab_set()
        dlg.geometry("520x700")
        dlg.update_idletasks()
        dlg.geometry(f"+{(dlg.winfo_screenwidth() // 2) - 260}+{max(10, (dlg.winfo_screenheight() // 2) - 350)}")

        Label(dlg, text="⚙️ AI PROVIDER SETTINGS", font=("Segoe UI", 16, "bold"),
              bg='#8b5cf6', fg="white", pady=15).pack(fill=X)

        body = Frame(dlg, bg="white", padx=25, pady=10)
        body.pack(fill=BOTH, expand=True)

        Label(body, text="Add an API key for at least ONE provider. Use the Test "
                         "button to check that a key really works.",
              font=("Segoe UI", 9), bg="white", fg=COLORS['text_muted'],
              wraplength=460, justify=LEFT).pack(anchor='w', pady=(0, 8))

        # --- Provider selector ---
        Label(body, text="Use provider:", font=("Segoe UI", 10, "bold"),
              bg="white", fg=COLORS['text_primary']).pack(anchor='w')
        provider_var = StringVar(value=self.ai_service.config.get("provider", "auto"))
        pr = Frame(body, bg="white")
        pr.pack(anchor='w', pady=(2, 6))
        for text, val in [("Auto", "auto"), ("Anthropic", "anthropic"),
                          ("OpenAI", "openai"), ("Gemini", "gemini")]:
            Radiobutton(pr, text=text, variable=provider_var, value=val,
                        bg="white", font=("Segoe UI", 10)).pack(side=LEFT, padx=(0, 10))

        keys = self.ai_service.get_active_keys()
        entries = {}
        status_labels = {}

        def make_test(provider):
            def _test():
                key = entries[provider].get().strip()
                lbl = status_labels[provider]
                if not key:
                    lbl.config(text="❌ Enter a key first", fg=COLORS['accent_danger'])
                    return
                lbl.config(text="⏳ Testing...", fg=COLORS['text_muted'])

                def work():
                    return self.ai_service.test_connection(provider, key)

                def done(result, error):
                    if error:
                        ok, msg = False, str(error)
                    else:
                        ok, msg = result
                    lbl.config(text=("✅ " if ok else "❌ ") + msg[:300],
                               fg=COLORS['accent_success'] if ok else COLORS['accent_danger'])

                self._run_async(work, done)
            return _test

        for label, provider, link in [
            ("🔮 Anthropic API Key", "anthropic", "console.anthropic.com"),
            ("🤖 OpenAI API Key", "openai", "platform.openai.com"),
            ("✨ Gemini API Key", "gemini", "aistudio.google.com"),
        ]:
            Label(body, text=f"{label}", font=("Segoe UI", 10, "bold"),
                  bg="white", fg=COLORS['text_primary']).pack(anchor='w', pady=(8, 0))
            Label(body, text=f"Get a key at {link}", font=("Segoe UI", 8),
                  bg="white", fg=COLORS['text_muted']).pack(anchor='w', pady=(0, 2))
            row = Frame(body, bg="white")
            row.pack(fill=X)
            ent = Entry(row, font=("Segoe UI", 10), show="•", relief="solid", bd=1)
            ent.insert(0, keys.get(provider, ""))
            ent.pack(side=LEFT, fill=X, expand=True, ipady=6)
            Button(row, text="Test", font=("Segoe UI", 9, "bold"), bg=COLORS['accent_info'],
                   fg="white", relief="flat", cursor="hand2", padx=10,
                   command=make_test(provider)).pack(side=LEFT, padx=(6, 0), ipady=3)
            entries[provider] = ent
            sl = Label(body, text="", font=("Segoe UI", 8), bg="white",
                       fg=COLORS['text_muted'], wraplength=460, justify=LEFT)
            sl.pack(anchor='w')
            status_labels[provider] = sl

        def _save():
            self.ai_service.save_settings(
                {p: e.get().strip() for p, e in entries.items()},
                provider_var.get())
            self._refresh_ai_status_label()
            messagebox.showinfo("✅", f"AI settings saved!\n\nActive: {self.ai_service.get_provider_name()}")
            dlg.destroy()

        Button(body, text="💾 SAVE", font=("Segoe UI", 12, "bold"), bg='#8b5cf6',
               fg="white", relief="flat", cursor="hand2", height=2,
               command=_save).pack(fill=X, pady=(14, 6))
        Button(body, text="Close", font=("Segoe UI", 10), bg=COLORS['text_muted'],
               fg="white", relief="flat", cursor="hand2",
               command=dlg.destroy).pack(fill=X)

    # ═══════════════════════════════════════════════════════════════
    # ═══ AI FEATURES ═══
    # ═══════════════════════════════════════════════════════════════

    def ai_smart_search(self):
        """
        AI Smart Search: lets the user type a natural-language query
        ("female CSE students", "blood group A+", "students named Ahmed")
        and have the AI pick matching student IDs. Falls back to a plain
        multi-field keyword search if the AI is offline/unavailable.
        """
        query = self.search_entry.get().strip()
        if not query:
            return self.connect_database()

        student_data = self._ai_get_student_data()

        if not (self.ai_service and self.ai_service.is_online() and student_data):
            return self._smart_search_fallback(query, student_data)

        valid_ids = {str(s.get('ID', '')) for s in student_data}
        compact = [{k: s.get(k) for k in
                    ('ID', 'Name', 'Department', 'Gender', 'BloodGroup', 'Phone', 'Email')}
                   for s in student_data]
        prompt = (
            "Student data (JSON): "
            + json.dumps(compact, default=str, ensure_ascii=False, separators=(",", ":"))
            + "\n\n"
            f"The user wants to search: \"{query}\"\n\n"
            "Return a JSON list of student IDs that match.\n"
            "If the query is a name fragment, match partially (case-insensitive).\n"
            "If the query mentions a department, return ALL students in that department.\n"
            "If the query mentions gender (male/female), return matching students.\n"
            "If the query mentions a blood group, return matching students.\n"
            "If ambiguous, return best matches.\n\n"
            "Return ONLY a JSON array of ID strings, nothing else.\n"
            'Example: ["STU001", "STU002"]\n'
            "If no matches, return []"
        )

        self.row_count_label.config(text="🤖 AI searching...", fg=COLORS['accent_warning'])

        def work():
            return self.ai_service.ask(prompt)

        def done(response, error):
            if error or not response:
                print(f"⚠️ AI Smart Search failed, using keyword search: {error}")
                return self._smart_search_fallback(query, student_data)
            ids = self._ai_parse_id_list(response, valid_ids)
            if ids:
                self._ai_filter_table_by_ids(ids)
            else:
                self._smart_search_fallback(query, student_data)

        self._run_async(work, done)

    @staticmethod
    def _ai_parse_id_list(text, valid_ids):
        """Extract a list of IDs from the AI answer and keep only IDs that
        really exist in the database (protects against invented IDs)."""
        ids = []
        match = re.search(r'\[.*?\]', text or "", re.DOTALL)
        if match:
            try:
                parsed = json.loads(match.group(0))
                ids = [str(x) for x in parsed]
            except ValueError:
                ids = re.findall(r'["\']([^"\']+)["\']', match.group(0))
        seen = set()
        result = []
        for i in ids:
            if i in valid_ids and i not in seen:
                seen.add(i)
                result.append(i)
        return result

    def _smart_search_fallback(self, query, student_data):
        """Plain multi-field keyword search used when the AI is offline/failed."""
        q = query.lower().strip()
        matched = []
        for s in (student_data or []):
            searchable = " ".join(str(v).lower() for v in s.values())
            if q in searchable:
                matched.append(str(s.get('ID', '')))
        if matched:
            return self._ai_filter_table_by_ids(matched)
        self.search_student()

    def _ai_filter_table_by_ids(self, id_list: list):
        """Repopulate the main treeview with only the given student IDs."""
        for item in self.tree.get_children():
            self.tree.delete(item)

        if not id_list:
            self.row_count_label.config(text="🤖 AI found: 0 students")
            return

        try:
            conn = mysql.connector.connect(host="localhost", user="root",
                                           password="", database="student_db")
            cursor = conn.cursor()
            placeholders = ','.join(['%s'] * len(id_list))
            cursor.execute(
                f"SELECT ID, Name, Department, Phone, Email, Gender, BloodGroup "
                f"FROM students WHERE ID IN ({placeholders}) ORDER BY ID",
                tuple(id_list))
            rows = cursor.fetchall()
            cursor.close()
            conn.close()

            for i, row in enumerate(rows):
                tag = 'oddrow' if i % 2 == 0 else 'evenrow'
                self.tree.insert('', END, values=row, tags=(tag,))

            self.row_count_label.config(text=f"🤖 AI found: {len(rows)} student(s)",
                                        fg=COLORS['accent_success'])
        except Exception as e:
            messagebox.showerror("❌ Error", str(e))

    def ai_check_duplicate_on_add(self, new_data: dict) -> list:
        """Check if a student with similar info already exists. Returns list of matching students.
        Same phone / same email / very similar name count as duplicates.
        Same department alone is NOT a duplicate signal (it is only added as
        supporting detail when another signal is already present)."""
        existing = self._ai_get_student_data()
        matches = []

        new_name = new_data.get('name', '').lower().strip()
        new_phone = new_data.get('phone', '').strip()
        new_email = new_data.get('email', '').lower().strip()
        new_dept = new_data.get('dept', '').lower().strip()

        for s in existing:
            reasons = []

            if new_name:
                name_sim = self._ai_name_similarity(
                    str(s.get('Name', '')).lower().strip(), new_name)
                if name_sim > 0.85:
                    reasons.append(f"Similar name ({name_sim:.0%} match)")

            if new_phone and str(s.get('Phone', '')).strip() == new_phone:
                reasons.append("Same phone number")

            if new_email and str(s.get('Email', '')).lower().strip() == new_email:
                reasons.append("Same email")

            if reasons and new_dept and str(s.get('Department', '')).lower().strip() == new_dept:
                reasons.append("Same department")

            if reasons:
                matches.append({'student': s, 'reasons': reasons})

        return matches

    @staticmethod
    def _ai_name_similarity(s1: str, s2: str) -> float:
        if s1 == s2:
            return 1.0
        if not s1 or not s2:
            return 0.0
        words1 = set(s1.split())
        words2 = set(s2.split())
        union = words1 | words2
        if not union:
            return 0.0
        jaccard = len(words1 & words2) / len(union)

        # One name fully contained in the other (e.g. "john smith" / "john smith jr")
        if s1 in s2 or s2 in s1:
            jaccard = max(jaccard, 0.8)

        # Typo-tolerant similarity
        ratio = difflib.SequenceMatcher(None, s1, s2).ratio()
        return max(jaccard, ratio)

    def ai_validate_student_data(self, data: dict) -> list:
        """
        Soft AI validation: returns a list of warning strings (prefixed with ⚠️)
        for things worth a heads-up but that shouldn't block saving (the existing
        validate_inputs() already blocks on hard errors like missing
        fields / malformed email / malformed phone / duplicate ID).
        """
        issues = []

        name = data.get('name', '').strip()
        if name:
            if any(c.isdigit() for c in name):
                issues.append("⚠️ Name contains numbers")
            elif name != name.title() and name == name.upper():
                issues.append("⚠️ Name is all caps — consider proper capitalization")

        phone = data.get('phone', '').strip()
        if phone and re.search(r'[a-zA-Z]{3,}', phone):
            issues.append("⚠️ Phone contains letters — might be invalid")

        return issues

    def ai_clean_import_row(self, row: dict) -> dict:
        """Clean and standardize a row of imported data (used during Excel/CSV import)."""
        cleaned = {}

        # Name: fix spacing and capitalization
        name = str(row.get('Name', '')).strip()
        if name:
            name = ' '.join(name.split())
            name = name.title()
        cleaned['Name'] = name

        # Department: standardize abbreviations
        dept = str(row.get('Department', '')).strip()
        if dept:
            dept_lower = dept.lower().strip()
            cleaned['Department'] = DEPT_ABBREV_MAP.get(dept_lower, dept.title())
        else:
            cleaned['Department'] = ''

        # Phone: keep only digits and +
        phone = str(row.get('Phone', ''))
        phone = ''.join(c for c in phone if c.isdigit() or c == '+')
        cleaned['Phone'] = phone

        # Email: lowercase, trim, remove spaces
        email = str(row.get('Email', '')).lower().strip()
        email = email.replace(' ', '')
        cleaned['Email'] = email

        # Gender: standardize
        gender = str(row.get('Gender', '')).strip().lower()
        gender_map = {'m': 'Male', 'male': 'Male', 'f': 'Female', 'female': 'Female',
                      'o': 'Other', 'other': 'Other'}
        cleaned['Gender'] = gender_map.get(gender, str(row.get('Gender', '')).strip().title())

        # Blood Group: standardize
        blood = str(row.get('BloodGroup', '')).strip().upper()
        valid_blood = ['A+', 'A-', 'B+', 'B-', 'AB+', 'AB-', 'O+', 'O-']
        if blood in valid_blood:
            cleaned['BloodGroup'] = blood
        else:
            cleaned['BloodGroup'] = str(row.get('BloodGroup', '')).strip()

        # Address: just trim
        cleaned['Address'] = str(row.get('Address', '')).strip()

        return cleaned

    def ai_detect_duplicates_and_anomalies(self):
        """Scan the whole student table for likely duplicates and data anomalies."""
        student_data = self._ai_get_student_data()
        if not student_data:
            return messagebox.showinfo("Info", "No student data to analyze.")

        duplicates = []
        anomalies = []

        # Duplicate detection
        seen = set()
        for i, s1 in enumerate(student_data):
            for j, s2 in enumerate(student_data):
                if i >= j:
                    continue
                key = tuple(sorted([str(s1.get('ID', '')), str(s2.get('ID', ''))]))
                if key in seen:
                    continue

                reasons = []
                n1 = str(s1.get('Name', '')).lower().strip()
                n2 = str(s2.get('Name', '')).lower().strip()

                if n1 and n2 and self._ai_name_similarity(n1, n2) > 0.85:
                    if (str(s1.get('Phone', '')) == str(s2.get('Phone', ''))
                            and str(s1.get('Phone', '')) != ''):
                        reasons.append("Similar name + same phone")
                    elif (str(s1.get('Email', '')).lower() == str(s2.get('Email', '')).lower()
                          and str(s1.get('Email', '')) != ''):
                        reasons.append("Similar name + same email")
                    elif (str(s1.get('Department', '')).lower() == str(s2.get('Department', '')).lower()
                          and str(s1.get('Department', '')) != ''):
                        reasons.append(f"Similar name + same dept ({s1.get('Department', '')})")

                if str(s1.get('Phone', '')) == str(s2.get('Phone', '')) and str(s1.get('Phone', '')) != '':
                    reasons.append("Identical phone number")
                if str(s1.get('Email', '')).lower() == str(s2.get('Email', '')).lower() and str(s1.get('Email', '')) != '':
                    reasons.append("Identical email")

                if reasons:
                    seen.add(key)
                    duplicates.append((s1, s2, reasons))

        # Anomaly detection
        for s in student_data:
            issues = []
            email = str(s.get('Email', '') or '')
            if email and '@' not in email:
                issues.append("Invalid email (no @)")
            elif email and '.' not in email.split('@')[-1]:
                issues.append("Invalid email (no domain dot)")

            phone = str(s.get('Phone', '') or '')
            if phone:
                digits = re.sub(r'[^0-9]', '', phone)
                if len(digits) < 7 or len(digits) > 15:
                    issues.append(f"Unusual phone length ({len(digits)} digits)")

            name = str(s.get('Name', '') or '')
            if name and len(name.strip()) < 2:
                issues.append("Name too short")

            if not s.get('Department'):
                issues.append("Missing department")

            if issues:
                anomalies.append((s, issues))

        self._show_detection_results(duplicates, anomalies)

    def _show_detection_results(self, duplicates, anomalies):
        """Popup window showing the AI Data Quality Check results (duplicates + anomalies)."""
        win = Toplevel(self.window)
        win.title("🔍 AI Data Quality Check")
        win.geometry("850x600")
        win.configure(bg=COLORS['bg_primary'])
        win.transient(self.window)

        header = Frame(win, bg='#f59e0b', height=60)
        header.pack(fill=X)
        header.pack_propagate(False)
        Label(header, text="🔍 AI DATA QUALITY ANALYSIS",
              font=("Segoe UI", 18, "bold"), bg='#f59e0b', fg="white").pack(
            side=LEFT, padx=20, pady=12)
        Button(header, text="✕", font=("Segoe UI", 14, "bold"), bg='#f59e0b',
               fg="white", relief="flat", command=win.destroy,
               cursor="hand2").pack(side=RIGHT, padx=15, pady=12)

        summary = Frame(win, bg=COLORS['bg_primary'])
        summary.pack(fill=X, padx=20, pady=15)
        Label(summary, text=f"🔴 Potential Duplicates: {len(duplicates)}",
              font=("Segoe UI", 14, "bold"), bg=COLORS['bg_primary'],
              fg='#dc2626').pack(side=LEFT, padx=20)
        Label(summary, text=f"🟡 Data Anomalies: {len(anomalies)}",
              font=("Segoe UI", 14, "bold"), bg=COLORS['bg_primary'],
              fg='#f59e0b').pack(side=LEFT, padx=20)

        nb = ttk.Notebook(win)
        nb.pack(fill=BOTH, expand=True, padx=20, pady=(0, 20))

        # Duplicates tab
        dup_frame = Frame(nb, bg='white')
        nb.add(dup_frame, text=f"  🔴 Duplicates ({len(duplicates)})  ")
        dup_text = Text(dup_frame, font=("Consolas", 11), bg='white',
                        wrap='word', padx=15, pady=15)
        dup_text.pack(fill=BOTH, expand=True)

        if duplicates:
            for s1, s2, reasons in duplicates:
                dup_text.insert(END, f"⚠️ {' | '.join(reasons)}\n", "warning")
                dup_text.insert(END,
                                f"   1. {s1.get('ID', '')} — {s1.get('Name', '')} | "
                                f"{s1.get('Phone', '')} | {s1.get('Email', '')}\n")
                dup_text.insert(END,
                                f"   2. {s2.get('ID', '')} — {s2.get('Name', '')} | "
                                f"{s2.get('Phone', '')} | {s2.get('Email', '')}\n\n")
            dup_text.tag_config("warning", foreground='#dc2626',
                                font=("Consolas", 11, "bold"))
        else:
            dup_text.insert(END, "✅ No duplicate records found!\n\n"
                                 "All students appear to have unique contact information.")
        dup_text.config(state='disabled')

        # Anomalies tab
        anom_frame = Frame(nb, bg='white')
        nb.add(anom_frame, text=f"  🟡 Anomalies ({len(anomalies)})  ")
        anom_text = Text(anom_frame, font=("Consolas", 11), bg='white',
                         wrap='word', padx=15, pady=15)
        anom_text.pack(fill=BOTH, expand=True)

        if anomalies:
            for student, issues in anomalies:
                anom_text.insert(END,
                                 f"📌 {student.get('ID', '')} — {student.get('Name', '')}\n",
                                 "header")
                for issue in issues:
                    anom_text.insert(END, f"   • {issue}\n")
                anom_text.insert(END, "\n")
            anom_text.tag_config("header", foreground='#f59e0b',
                                 font=("Consolas", 11, "bold"))
        else:
            anom_text.insert(END, "✅ No data anomalies found!\n\n"
                                  "All student records look clean.")
        anom_text.config(state='disabled')

    def _show_ai_insight_popup(self):
        """Quick statistical insights shown immediately, plus an AI-written
        2-sentence insight that is added when the AI answers (background thread)."""
        data = self._ai_get_student_data()
        if not data:
            return messagebox.showinfo("AI Insight", "No student data to analyze.")

        total = len(data)
        depts = {}
        genders = {}
        bloods = {}
        for s in data:
            d = s.get('Department', 'Unknown') or 'Unknown'
            g = str(s.get('Gender', 'Unknown') or 'Unknown')
            b = s.get('BloodGroup', 'Unknown') or 'Unknown'
            depts[d] = depts.get(d, 0) + 1
            genders[g] = genders.get(g, 0) + 1
            bloods[b] = bloods.get(b, 0) + 1

        top_dept = max(depts, key=depts.get) if depts else 'N/A'
        top_count = depts.get(top_dept, 0)
        imbalance = (top_count / total * 100) if total else 0
        male = genders.get('Male', 0)
        female = genders.get('Female', 0)
        unspecified_g = total - male - female

        insight = f"📊 Quick Insights ({total} students)\n\n"
        insight += f"🏢 Top dept: {top_dept} ({top_count} students, {imbalance:.0f}%)\n"
        if imbalance > 60:
            insight += f"   ⚠️ Heavily imbalanced — {top_dept} dominates\n"
        insight += f"\n⚧ Gender: {male}M / {female}F / {unspecified_g} unspecified\n"
        if total > 0 and (male == 0 or female == 0):
            insight += f"   ⚠️ No {'female' if female == 0 else 'male'} students!\n"

        # Show the popup right away
        win = Toplevel(self.window)
        win.title("💡 AI Insight")
        win.geometry("550x400")
        win.configure(bg=COLORS['bg_primary'])
        win.transient(self.window)
        win.resizable(False, False)

        hdr = Frame(win, bg='#8b5cf6', height=55)
        hdr.pack(fill=X)
        hdr.pack_propagate(False)
        Label(hdr, text="💡 AI INSIGHTS", font=("Segoe UI", 16, "bold"),
              bg='#8b5cf6', fg="white").pack(side=LEFT, padx=20, pady=10)
        Button(hdr, text="✕", font=("Segoe UI", 12, "bold"), bg='#8b5cf6',
               fg="white", relief="flat", command=win.destroy).pack(
            side=RIGHT, padx=15)

        text_widget = Text(win, font=("Segoe UI", 11), bg="white",
                           wrap='word', padx=20, pady=15, relief="flat")
        text_widget.pack(fill=BOTH, expand=True, padx=20, pady=15)
        text_widget.insert('1.0', insight)

        if not (self.ai_service and self.ai_service.is_online()):
            text_widget.insert(END, "\n🟡 Add an API key in ⚙️ Settings to get an AI-written analysis.")
            text_widget.config(state='disabled')
            return

        text_widget.insert(END, "\n🤖 AI Analysis: thinking...")
        text_widget.config(state='disabled')

        compact = [{k: s.get(k) for k in ('Department', 'Gender', 'BloodGroup')} for s in data]
        prompt = (
            "Student data (JSON): "
            + json.dumps(compact, default=str, ensure_ascii=False, separators=(",", ":"))
            + "\n\nAnalyze this student data. Give exactly 2 short, specific, "
              "actionable insights. Be concise. No bullet points, just 2 sentences."
        )

        def work():
            return self.ai_service.ask(prompt)

        def done(result, error):
            try:
                text_widget.config(state='normal')
                text_widget.delete('end-1l linestart', END)   # remove the "thinking..." line
                if error or not result:
                    text_widget.insert(END, f"\n⚠️ AI analysis unavailable:\n{error}")
                else:
                    text_widget.insert(END, f"\n🤖 AI Analysis:\n{result}")
                text_widget.config(state='disabled')
            except TclError:
                pass   # popup was closed

        self._run_async(work, done)

    # ═══ END OF AI FEATURES ═══════════════════════════════════════

    def _make_scrollable(self, parent):
        """
        Wrap a parent frame in a Canvas + Scrollbar to allow vertical scrolling.
        Returns the inner scroll_frame where child widgets should be placed.
        Mouse-wheel scrolling is bound only when the cursor is inside the canvas.
        """
        canvas = Canvas(parent, bg=COLORS['bg_card'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scroll_frame = Frame(canvas, bg=COLORS['bg_card'])
        # Recalculate scroll region whenever inner frame resizes
        scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scroll_frame, anchor="nw", width=420)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        # Bind/unbind mouse-wheel to avoid interfering with the treeview scroll
        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _on_mousewheel))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))
        return scroll_frame

    def create_add_section(self, parent):
        """
        Build the "Add New Student" form inside the scrollable left panel.
        """
        frame = self._make_scrollable(parent)
        Label(frame, text="➕ ADD NEW STUDENT", font=("Segoe UI", 15, "bold"),
              bg=COLORS['bg_card'], fg=COLORS['accent_success']).pack(pady=(20, 15))
        # --- Student ID row with an auto-generate button ---
        Label(frame, text="🆔 Student ID", bg=COLORS['bg_card'], fg=COLORS['text_primary'],
              font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(0, 5))
        id_frame = Frame(frame, bg=COLORS['bg_card'])
        id_frame.pack(fill=X, padx=15, pady=(0, 12))
        self.add_id = Entry(id_frame, font=("Consolas", 12), bg="white",
                            fg=COLORS['text_primary'], insertbackground=COLORS['accent_primary'],
                            relief="solid", bd=1, highlightthickness=2,
                            highlightcolor=COLORS['accent_success'])
        self.add_id.pack(side=LEFT, fill=X, expand=True, ipady=8)
        Button(id_frame, text="🎲 Auto", font=("Segoe UI", 9, "bold"),
               bg=COLORS['accent_info'], fg="white", relief="flat",
               command=self.generate_student_id, cursor="hand2",
               activebackground='#0891b2').pack(side=RIGHT, padx=(8, 0), ipady=8, ipadx=10)
        # --- Standard text-entry fields ---
        for text, attr in [("👤 Full Name", "add_name"), ("🏢 Department", "add_dept"),
                           ("📱 Phone", "add_phone"), ("✉️ Email", "add_email"),
                           ("🏠 Address", "add_address")]:
            Label(frame, text=text, bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                  font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(8, 5))
            entry = Entry(frame, font=("Segoe UI", 11), bg="white", fg=COLORS['text_primary'],
                          insertbackground=COLORS['accent_primary'], relief="solid", bd=1,
                          highlightthickness=2, highlightcolor=COLORS['accent_primary'])
            setattr(self, attr, entry)
            entry.pack(fill=X, padx=15, pady=(0, 10), ipady=7)
        # --- Gender dropdown ---
        Label(frame, text="⚧ Gender", bg=COLORS['bg_card'], fg=COLORS['text_primary'],
              font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(8, 5))
        self.add_gender = ttk.Combobox(frame, font=("Segoe UI", 11), state="readonly",
                                       values=["Male", "Female", "Other"], justify='center')
        self.add_gender.pack(fill=X, padx=15, pady=(0, 10), ipady=4)
        # --- Blood group dropdown ---
        Label(frame, text="🩸 Blood Group", bg=COLORS['bg_card'], fg=COLORS['text_primary'],
              font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(8, 5))
        self.add_blood_group = ttk.Combobox(frame, font=("Segoe UI", 11), state="readonly",
                                            values=["A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"], justify='center')
        self.add_blood_group.pack(fill=X, padx=15, pady=(0, 15), ipady=4)
        # Submit button
        Button(frame, text="✅ ADD STUDENT", font=("Segoe UI", 12, "bold"),
               bg=COLORS['accent_success'], fg="white", relief="flat", bd=0,
               activebackground='#059669', cursor="hand2",
               command=self.add_student, height=2).pack(fill=X, padx=15, pady=(5, 20))

    def create_search_section(self, parent):
        """Build the Search tab"""
        frame = Frame(parent, bg=COLORS['bg_card'])
        frame.pack(fill=BOTH, expand=True, pady=20)
        Label(frame, text="🔍 SEARCH STUDENTS", font=("Segoe UI", 15, "bold"),
              bg=COLORS['bg_card'], fg=COLORS['accent_warning']).pack(pady=(20, 15))
        self.search_entry = Entry(frame, font=("Segoe UI", 11), bg="white",
                                  fg=COLORS['text_primary'], relief="solid", bd=1,
                                  insertbackground=COLORS['accent_warning'], width=30,
                                  highlightthickness=2, highlightcolor=COLORS['accent_warning'])
        self.search_entry.pack(fill=X, padx=20, pady=(0, 20), ipady=10)
        self.search_entry.bind('<Return>', lambda e: self.search_student())
        btn_frame = Frame(frame, bg=COLORS['bg_card'])
        btn_frame.pack(fill=X, padx=20)
        Button(btn_frame, text="🔍 SEARCH", font=("Segoe UI", 11, "bold"),
               bg=COLORS['accent_warning'], fg="white", relief="flat",
               command=self.search_student, height=2, cursor="hand2",
               activebackground='#d97706').pack(side=LEFT, padx=(0, 10), fill=X, expand=True)
        Button(btn_frame, text="🔄 SHOW ALL", font=("Segoe UI", 11, "bold"),
               bg=COLORS['text_muted'], fg="white", relief="flat",
               command=self.connect_database, height=2, cursor="hand2",
               activebackground='#475569').pack(side=LEFT, fill=X, expand=True)

        # ═══ AI FEATURE: AI Smart Search button ═══
        Label(frame, text="", bg=COLORS['bg_card']).pack(pady=3)
        btn_frame2 = Frame(frame, bg=COLORS['bg_card'])
        btn_frame2.pack(fill=X, padx=20)
        Button(btn_frame2, text="🤖 AI Smart Search", font=("Segoe UI", 11, "bold"),
               bg='#8b5cf6', fg="white", relief="flat",
               command=self.ai_smart_search, height=2, cursor="hand2",
               activebackground='#7c3aed').pack(fill=X, expand=True)
        Label(frame, text='💡 Try: "female CSE students"\n"blood group A+"\n"students named Ahmed"',
              font=("Segoe UI", 9), bg=COLORS['bg_card'],
              fg=COLORS['text_muted'], justify=CENTER).pack(pady=(10, 0))

    def create_update_section(self, parent):
        """Build the Update tab"""
        frame = self._make_scrollable(parent)
        Label(frame, text="✏️ UPDATE STUDENT", font=("Segoe UI", 15, "bold"),
              bg=COLORS['bg_card'], fg=COLORS['accent_info']).pack(pady=(20, 5))
        Label(frame, text="Select from table → Edit fields → Save",
              font=("Segoe UI", 10), bg=COLORS['bg_card'], fg=COLORS['text_secondary']).pack(pady=(0, 15))
        for text, attr in [("🆔 Student ID (Editable)", "update_id"),
                           ("👤 Full Name", "update_name"), ("🏢 Department", "update_dept"),
                           ("📱 Phone", "update_phone"), ("✉️ Email", "update_email"),
                           ("🏠 Address", "update_address")]:
            Label(frame, text=text, bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                  font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(10, 5))
            entry = Entry(frame, font=("Segoe UI", 11), bg="white", fg=COLORS['text_primary'],
                          insertbackground=COLORS['accent_primary'], relief="solid", bd=1, highlightthickness=2)
            setattr(self, attr, entry)
            entry.pack(fill=X, padx=15, pady=(0, 10), ipady=7)
        Label(frame, text="⚧ Gender", bg=COLORS['bg_card'], fg=COLORS['text_primary'],
              font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(10, 5))
        self.update_gender = ttk.Combobox(frame, font=("Segoe UI", 11), state="readonly",
                                          values=["Male", "Female", "Other"])
        self.update_gender.pack(fill=X, padx=15, pady=(0, 10), ipady=4)
        Label(frame, text="🩸 Blood Group", bg=COLORS['bg_card'], fg=COLORS['text_primary'],
              font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(10, 5))
        self.update_blood_group = ttk.Combobox(frame, font=("Segoe UI", 11), state="readonly",
                                               values=["A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"])
        self.update_blood_group.pack(fill=X, padx=15, pady=(0, 15), ipady=4)
        btn_frame = Frame(frame, bg=COLORS['bg_card'])
        btn_frame.pack(fill=X, padx=15, pady=(5, 20))
        Button(btn_frame, text="📥 LOAD DATA", font=("Segoe UI", 11, "bold"),
               bg=COLORS['accent_info'], fg="white", relief="flat",
               command=self.update_student, height=2, cursor="hand2",
               activebackground='#0891b2').pack(side=LEFT, padx=(0, 10), fill=X, expand=True)
        Button(btn_frame, text="💾 SAVE CHANGES", font=("Segoe UI", 11, "bold"),
               bg=COLORS['accent_primary'], fg="white", relief="flat",
               command=self.save_update, height=2, cursor="hand2",
               activebackground='#2563eb').pack(side=LEFT, fill=X, expand=True)

    def create_delete_section(self, parent):
        """Build the Delete tab"""
        frame = Frame(parent, bg=COLORS['bg_card'])
        frame.pack(fill=BOTH, expand=True, pady=40)
        Label(frame, text="🗑️ DELETE STUDENT", font=("Segoe UI", 20, "bold"),
              bg=COLORS['bg_card'], fg=COLORS['accent_danger']).pack(pady=(30, 20))
        Label(frame,
              text="⚠️ Select student(s) from the table\nand click DELETE below.\n\n💡 Hold Ctrl / Shift for multiple selection.",
              font=("Segoe UI", 11), bg=COLORS['bg_card'], fg=COLORS['text_secondary'], justify=CENTER).pack(
            pady=(0, 40))
        Button(frame, text="🗑️ DELETE SELECTED", font=("Segoe UI", 14, "bold"),
               bg=COLORS['accent_danger'], fg="white", relief="flat", bd=0,
               activebackground='#dc2626', cursor="hand2",
               command=self.delete_student, height=2).pack(fill=X, padx=40)

    def create_right_panel(self):
        """
        Build the right panel containing (top to bottom):
        1. Stat cards row (+ 💡 AI Insight button)
        2. Filter bar: department, gender, blood group dropdowns + row count label
        3. Action toolbar: Import, Export, Attendance, Analytics, PDF, 🧠 AI CHECK, Exit
        4. Student treeview (sortable columns, alternating row colors, scrollbars)
        """
        # --- Stat cards ---
        self.cards_frame = Frame(self.right_panel, bg=COLORS['bg_secondary'])
        self.cards_frame.pack(fill=X, padx=20, pady=(20, 10))
        self.card_total = self._create_card(self.cards_frame, "👥 Total Students", "0", COLORS['accent_primary'], '#dbeafe')
        self.card_depts = self._create_card(self.cards_frame, "🏢 Departments", "0", COLORS['accent_success'], '#d1fae5')
        self.card_male = self._create_card(self.cards_frame, "👨 Male", "0", COLORS['accent_info'], '#cffafe')
        self.card_female = self._create_card(self.cards_frame, "👩 Female", "0", '#ec4899', '#fce7f3')
        self.card_attendance = self._create_card(self.cards_frame, "📅 Today Att.", "0%", '#0d9488', '#ccfbf1')
        self.card_top_dept = self._create_card(self.cards_frame, "🏆 Top Dept", "N/A", COLORS['accent_warning'], '#fef3c7')
        self.card_top_blood = self._create_card(self.cards_frame, "🩸 Top Blood", "N/A", COLORS['accent_danger'], '#fee2e2')

        # ═══ AI FEATURE: AI Insight button next to cards ═══
        Button(self.cards_frame, text="💡 AI\nInsight", font=("Segoe UI", 8, "bold"),
               bg='#8b5cf6', fg="white", relief="flat", cursor="hand2",
               command=self._show_ai_insight_popup, width=5
               ).pack(side=RIGHT, fill=Y, padx=4, ipady=4)

        # --- Filter bar ---
        self.filter_frame = Frame(self.right_panel, bg=COLORS['bg_card'], relief="flat", bd=1)
        self.filter_frame.pack(fill=X, padx=20, pady=(5, 10))
        filter_inner = Frame(self.filter_frame, bg=COLORS['bg_card'])
        filter_inner.pack(fill=X, padx=15, pady=12)
        Label(filter_inner, text="🔽 Filters:", font=("Segoe UI", 12, "bold"),
              bg=COLORS['bg_card'], fg=COLORS['text_primary']).pack(side=LEFT, padx=(0, 15))
        # Department filter — populated dynamically from DB
        Label(filter_inner, text="🏢", font=("Segoe UI", 12), bg=COLORS['bg_card']).pack(side=LEFT)
        self.filter_dept = ttk.Combobox(filter_inner, font=("Segoe UI", 10), state="readonly", width=15)
        self.filter_dept.pack(side=LEFT, padx=(5, 15), ipady=3)
        self.filter_dept.bind("<<ComboboxSelected>>", lambda e: self.apply_filters())
        # Gender filter
        Label(filter_inner, text="⚧", font=("Segoe UI", 12), bg=COLORS['bg_card']).pack(side=LEFT)
        self.filter_gender = ttk.Combobox(filter_inner, font=("Segoe UI", 10), state="readonly", width=12,
                                          values=["All Genders", "Male", "Female", "Other", "Not Specified"])
        self.filter_gender.set("All Genders")
        self.filter_gender.pack(side=LEFT, padx=(5, 15), ipady=3)
        self.filter_gender.bind("<<ComboboxSelected>>", lambda e: self.apply_filters())
        # Blood group filter
        Label(filter_inner, text="🩸", font=("Segoe UI", 12), bg=COLORS['bg_card']).pack(side=LEFT)
        self.filter_blood = ttk.Combobox(filter_inner, font=("Segoe UI", 10), state="readonly", width=14,
                                         values=["All Blood Groups", "A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-", "Not Specified"])
        self.filter_blood.set("All Blood Groups")
        self.filter_blood.pack(side=LEFT, padx=(5, 15), ipady=3)
        self.filter_blood.bind("<<ComboboxSelected>>", lambda e: self.apply_filters())
        # Clear all filters and reload full dataset
        Button(filter_inner, text="🧹 Clear", font=("Segoe UI", 10, "bold"),
               bg=COLORS['text_muted'], fg="white", relief="flat",
               command=self.clear_all_filters, cursor="hand2",
               activebackground='#475569').pack(side=LEFT, padx=(5, 0), ipady=5, ipadx=10)
        # Shows "Showing X / Y" count
        self.row_count_label = Label(filter_inner, text="📋 Showing: 0 / 0",
                                     font=("Segoe UI", 10, "bold"), bg=COLORS['bg_card'], fg=COLORS['accent_primary'])
        self.row_count_label.pack(side=RIGHT, padx=10)

        # --- Action toolbar buttons ---
        btn_frame = Frame(self.right_panel, bg=COLORS['bg_secondary'])
        btn_frame.pack(fill=X, padx=20, pady=(0, 10))

        # Import dropdown (Excel / CSV)
        self.import_btn = Menubutton(btn_frame, text="📂 IMPORT ▾", font=("Segoe UI", 11, "bold"),
                                     bg=COLORS['accent_info'], fg="white", relief="flat", cursor="hand2",
                                     activebackground='#0891b2', activeforeground="white", height=2, width=12)
        self.import_btn.pack(side=LEFT, padx=(0, 8), pady=10)
        self.import_menu = Menu(self.import_btn, tearoff=0, font=("Segoe UI", 11),
                                activebackground=COLORS['accent_info'], activeforeground="white")
        self.import_menu.add_command(label="📊 Import from Excel (.xlsx)", command=self.import_from_excel)
        self.import_menu.add_command(label="📄 Import from CSV (.csv)", command=self.import_from_csv)
        self.import_btn.config(menu=self.import_menu)
        self.import_btn.bind("<Button-1>", self.show_import_menu)
        # Export dropdown (Excel / CSV)
        self.export_btn = Menubutton(btn_frame, text="💾 EXPORT ▾", font=("Segoe UI", 11, "bold"),
                                     bg=COLORS['accent_success'], fg="white", relief="flat", cursor="hand2",
                                     activebackground='#059669', activeforeground="white", height=2, width=12)
        self.export_btn.pack(side=LEFT, padx=(0, 8), pady=10)
        self.export_menu = Menu(self.export_btn, tearoff=0, font=("Segoe UI", 11),
                                activebackground=COLORS['accent_success'], activeforeground="white")
        self.export_menu.add_command(label="📊 Export as Excel (.xlsx)", command=self.export_to_excel)
        self.export_menu.add_command(label="📄 Export as CSV (.csv)", command=self.export_to_csv)
        self.export_btn.config(menu=self.export_menu)
        self.export_btn.bind("<Button-1>", self.show_export_menu)
        Button(btn_frame, text="📋 ATTENDANCE", font=("Segoe UI", 11, "bold"),
               bg='#7c3aed', fg="white", relief="flat", command=self.open_attendance_window,
               cursor="hand2", height=2, activebackground='#6d28d9').pack(side=LEFT, padx=(0, 8), pady=10, ipadx=6)
        Button(btn_frame, text="📊 ANALYTICS", font=("Segoe UI", 11, "bold"),
               bg='#8b5cf6', fg="white", relief="flat", command=self.open_analytics_dashboard,
               cursor="hand2", height=2, activebackground='#7c3aed').pack(side=LEFT, padx=(0, 8), pady=10, ipadx=6)
        Button(btn_frame, text="📄 PDF REPORT", font=("Segoe UI", 11, "bold"),
               bg='#0f766e', fg="white", relief="flat", command=self.open_pdf_report_dialog,
               cursor="hand2", height=2, activebackground='#0d6460').pack(side=LEFT, padx=(0, 8), pady=10, ipadx=6)

        # ═══ AI FEATURE: AI Data Check button ═══
        Button(btn_frame, text="🧠 AI CHECK", font=("Segoe UI", 11, "bold"),
               bg='#a855f7', fg="white", relief="flat",
               command=self.ai_detect_duplicates_and_anomalies, cursor="hand2", height=2,
               activebackground='#9333ea').pack(side=LEFT, padx=(0, 8), pady=10, ipadx=6)

        # Optional extra AI tools module (silently skipped if the file is not present)
        try:
            from ai_extra_features import install_ai_extra_features
            self.ai_extra_tools_btn = install_ai_extra_features(self, btn_frame)
        except ImportError:
            pass   # ai_extra_features.py is optional
        except Exception as e:
            print(f"AI extra tools unavailable: {e}")

        Button(btn_frame, text="🚪 EXIT", font=("Segoe UI", 11, "bold"),
               bg=COLORS['accent_danger'], fg="white", relief="flat", command=self.exit_app,
               cursor="hand2", height=2, activebackground='#dc2626').pack(side=RIGHT, pady=10, ipadx=6)

        # --- Student data treeview ---
        self.table_frame = Frame(self.right_panel, bg=COLORS['bg_card'], relief="flat", bd=1)
        self.table_frame.pack(fill=BOTH, expand=True, padx=20, pady=(0, 20))
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("Treeview", background="white", foreground=COLORS['text_primary'],
                        fieldbackground="white", borderwidth=0, font=('Segoe UI', 11), rowheight=32)
        style.map("Treeview", background=[('selected', COLORS['accent_primary'])], foreground=[('selected', 'white')])
        style.configure("Treeview.Heading", background=COLORS['accent_primary'], foreground="white",
                        font=('Segoe UI', 11, 'bold'), relief="flat")
        style.map("Treeview.Heading", background=[('active', '#2563eb')])
        columns = ("ID", "Name", "Dept", "Phone", "Email", "Gender", "BloodGroup")
        # selectmode="extended" enables Ctrl+click / Shift+click for multi-select
        self.tree = ttk.Treeview(self.table_frame, columns=columns, show="headings", height=22, selectmode="extended")
        widths = [140, 150, 100, 120, 180, 80, 90]
        col_headers = {"ID": "🆔 ID", "Name": "👤 Name", "Dept": "🏢 Dept", "Phone": "📱 Phone",
                       "Email": "✉️ Email", "Gender": "⚧ Gender", "BloodGroup": "🩸 Blood"}
        for i, col in enumerate(columns):
            # Clicking a heading calls sort_treeview() for that column
            self.tree.heading(col, text=col_headers[col], command=lambda c=col: self.sort_treeview(c))
            self.tree.column(col, width=widths[i], minwidth=60, anchor='w', stretch=True)
        # Alternating row colors for readability
        self.tree.tag_configure('oddrow', background='#f8fafc')
        self.tree.tag_configure('evenrow', background='#ffffff')
        # Scrollbars
        v_sb = ttk.Scrollbar(self.table_frame, orient="vertical", command=self.tree.yview)
        h_sb = ttk.Scrollbar(self.table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_sb.set, xscrollcommand=h_sb.set)
        h_sb.pack(side=BOTTOM, fill=X)
        v_sb.pack(side=RIGHT, fill=Y)
        self.tree.pack(side=LEFT, fill=BOTH, expand=True)
        self.tree.bind("<MouseWheel>", self.on_tree_mousewheel)
        # Double-click a row to open the detailed student profile popup
        self.tree.bind("<Double-1>", self.show_student_details)

    def _create_card(self, parent, title, value, accent_color, bg_color):
        """
        Helper to build a single stat card widget.
        Returns a dict with references to the frame and value label so
        update_stat_cards() can refresh the displayed number.
        """
        card = Frame(parent, bg=bg_color, relief="flat", bd=0, highlightbackground=accent_color, highlightthickness=2)
        card.pack(side=LEFT, fill=X, expand=True, padx=4, ipady=6)
        title_lbl = Label(card, text=title, font=("Segoe UI", 8, "bold"), bg=bg_color, fg=COLORS['text_secondary'])
        title_lbl.pack(pady=(6, 2))
        value_lbl = Label(card, text=value, font=("Segoe UI", 15, "bold"), bg=bg_color, fg=accent_color)
        value_lbl.pack(pady=(0, 6))
        return {'frame': card, 'title': title_lbl, 'value': value_lbl, 'accent': accent_color, 'bg': bg_color}

    def show_export_menu(self, event):
        """Pop up the export dropdown menu below the Export button."""
        try:
            self.export_btn.tk_popup(self.export_btn.winfo_rootx(),
                                     self.export_btn.winfo_rooty() + self.export_btn.winfo_height(), 0)
        finally:
            self.export_menu.grab_release()

    def show_import_menu(self, event):
        """Pop up the import dropdown menu below the Import button."""
        try:
            self.import_btn.tk_popup(self.import_btn.winfo_rootx(),
                                     self.import_btn.winfo_rooty() + self.import_btn.winfo_height(), 0)
        finally:
            self.import_menu.grab_release()

    # ==================== COLUMN NAME NORMALIZATION ====================

    @staticmethod
    def _normalize_column_name(raw_name):
        """
        Convert a raw column header (from Excel or CSV) to a canonical name.
        """
        key = str(raw_name).strip().lower()
        for ch in ['🆔', '👤', '🏢', '📱', '✉️', '⚧', '🩸', '🏠']:
            key = key.replace(ch, '')
        key = key.strip()
        if key in COLUMN_ALIASES:
            return COLUMN_ALIASES[key]
        return str(raw_name).strip()

    @staticmethod
    def _find_header_row(all_rows):
        """
        Scan rows from the top of an Excel sheet to find the header row.
        A row is considered the header if it contains at least 'ID' and 'Name'
        after normalization. Returns (row_index, normalized_headers) or (-1, []).
        """
        for row_idx, row in enumerate(all_rows):
            if not row or all(c is None for c in row):
                continue    # Skip completely empty rows
            normalized = []
            for cell in row:
                if cell is None:
                    normalized.append("")
                else:
                    normalized.append(StudentManagementSystem._normalize_column_name(cell))
            norm_set = set(n for n in normalized if n)
            if {'ID', 'Name'}.issubset(norm_set):
                return row_idx, normalized
        return -1, []

    # ==================== SAFE CELL READER ====================

    @staticmethod
    def _safe_cell(row, col_map, canon_key):
        """
        Safely read a cell value from a row tuple by canonical column name.
        Returns an empty string for any missing/invalid value.
        """
        if canon_key not in col_map:
            return ""
        idx = col_map[canon_key]
        if idx >= len(row):
            return ""
        val = row[idx]
        if val is None:
            return ""
        s = str(val).strip()
        # Treat '*' and '**' as empty — these are common spreadsheet placeholders
        if s == '*' or s == '**' or s == '':
            return ""
        return s

    # ==================== IMPORT MODE DIALOG ====================

    def _ask_import_mode(self, filename, total_rows):
        """
        Show a modal dialog asking the user how to handle existing students during import.
        Returns one of: 'update', 'skip', 'replace', or None if cancelled.
        """
        dlg = Toplevel(self.window)
        dlg.title("📥 Import Mode")
        dlg.configure(bg="white")
        dlg.resizable(False, False)
        dlg.transient(self.window)
        dlg.grab_set()
        dlg.update_idletasks()
        # Center the dialog on screen
        dlg.geometry(f"480x420+"
                     f"{(dlg.winfo_screenwidth() // 2) - 240}+"
                     f"{(dlg.winfo_screenheight() // 2) - 210}")
        result = {'mode': None}
        Label(dlg, text="📥 IMPORT MODE", font=("Segoe UI", 18, "bold"),
              bg=COLORS['accent_primary'], fg="white", pady=15).pack(fill=X)
        Label(dlg, text=f"📂 {os.path.basename(filename)}",
              font=("Segoe UI", 10), bg="white", fg=COLORS['text_muted']).pack(pady=(15, 5))
        Label(dlg, text=f"Found {total_rows} data row(s)",
              font=("Segoe UI", 12, "bold"), bg="white").pack(pady=(0, 15))
        Label(dlg, text="How to handle students that already exist?",
              font=("Segoe UI", 11, "bold"), bg="white").pack(pady=(0, 10))
        # Three import strategy options
        modes = [
            ("🔄 Add New + Update Existing (Recommended)",
             "New students → INSERT\nExisting students → UPDATE with Excel data",
             "update", COLORS['accent_primary']),
            ("➕ Add New Only (Skip Existing)",
             "New students → INSERT\nExisting students → SKIP unchanged",
             "skip", COLORS['accent_warning']),
            ("♻️ Replace All (Delete + Re-insert)",
             "Delete ALL existing students\nThen insert from file",
             "replace", COLORS['accent_danger']),
        ]
        for text, desc, mode_val, color in modes:
            f = Frame(dlg, bg="white", cursor="hand2")
            f.pack(fill=X, padx=25, pady=3)
            btn = Button(f, text=text, font=("Segoe UI", 11, "bold"),
                         bg=color, fg="white", relief="flat", cursor="hand2",
                         activebackground=color, anchor="w", padx=15)
            btn.pack(fill=X, ipady=6)
            Label(f, text=desc, font=("Segoe UI", 9), bg="white",
                  fg=COLORS['text_muted'], anchor="w", padx=15).pack(fill=X)
            # Store chosen mode in result dict and close the dialog
            btn.config(command=lambda m=mode_val: (result.__setitem__('mode', m), dlg.destroy()))
        Button(dlg, text="❌ Cancel", font=("Segoe UI", 11), bg=COLORS['text_muted'],
               fg="white", relief="flat", command=dlg.destroy, cursor="hand2",
               height=1).pack(fill=X, padx=25, pady=(15, 15))
        dlg.wait_window()   # Block until the user closes the dialog
        return result['mode']

    # ==================== EXPORT ====================

    def export_to_excel(self):
        """
        Export all students to a formatted .xlsx file.
        Prompts user to open the file after saving.
        """
        if not OPENPYXL_AVAILABLE:
            messagebox.showerror("❌ Missing Library", "openpyxl required!\n\npip install openpyxl")
            return
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db")
            cursor = conn.cursor()
            cursor.execute("SELECT ID, Name, Department, Phone, Email, Gender, BloodGroup, Address FROM students ORDER BY ID")
            rows = cursor.fetchall()
            cursor.close(); conn.close()
            if not rows:
                return messagebox.showwarning("⚠️ No Data", "No students found!")
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                                    initialfile=f"students_{timestamp}.xlsx",
                                                    filetypes=[("Excel", "*.xlsx")])
            if not filename: return
            wb = Workbook(); ws = wb.active; ws.title = "Students"
            # Style definitions
            header_font = Font(name='Segoe UI', size=11, bold=True, color='FFFFFF')
            header_fill = PatternFill(start_color='3B82F6', end_color='3B82F6', fill_type='solid')
            thin_border = Border(left=Side(style='thin', color='D1D5DB'), right=Side(style='thin', color='D1D5DB'),
                                 top=Side(style='thin', color='D1D5DB'), bottom=Side(style='thin', color='D1D5DB'))
            even_fill = PatternFill(start_color='F8FAFC', end_color='F8FAFC', fill_type='solid')
            # Row 1: Institution banner
            ws.merge_cells('A1:H1')
            ws['A1'].value = self.institution_name + " — Student Data Export"
            ws['A1'].font = Font(name='Segoe UI', size=14, bold=True, color='1E293B')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].fill = PatternFill(start_color='DBEAFE', end_color='DBEAFE', fill_type='solid')
            ws.row_dimensions[1].height = 35
            # Row 2: Column headers
            headers_list = ['ID', 'Name', 'Department', 'Phone', 'Email', 'Gender', 'BloodGroup', 'Address']
            widths_list = [18, 25, 20, 18, 30, 12, 14, 35]
            for col_idx, (h, w) in enumerate(zip(headers_list, widths_list), 1):
                c = ws.cell(row=2, column=col_idx, value=h)
                c.font = header_font; c.fill = header_fill; c.border = thin_border
                c.alignment = Alignment(horizontal='center', vertical='center')
                ws.column_dimensions[get_column_letter(col_idx)].width = w
            # Data rows starting at row 3
            for r_idx, row in enumerate(rows, 3):
                fill = even_fill if r_idx % 2 == 0 else PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
                for c_idx, val in enumerate(row, 1):
                    c = ws.cell(row=r_idx, column=c_idx, value=str(val) if val else "")
                    c.font = Font(name='Segoe UI', size=10); c.border = thin_border; c.fill = fill
                    c.alignment = Alignment(vertical='center', wrap_text=True)
            ws.auto_filter.ref = f"A2:H{2 + len(rows)}"   # Enable column filter dropdowns
            ws.freeze_panes = 'A3'                          # Keep header visible when scrolling
            wb.save(filename)
            if os.path.exists(filename):
                if messagebox.askyesno("✅ Success", f"Exported {len(rows)} students.\n\nOpen file?"):
                    try: os.startfile(filename)
                    except: pass
        except Exception as e:
            messagebox.showerror("❌ Error", str(e))

    def export_to_csv(self):
        """
        Export all students to a UTF-8 CSV file (utf-8-sig so Excel opens it correctly).
        """
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db")
            cursor = conn.cursor()
            cursor.execute("SELECT ID, Name, Department, Phone, Email, Gender, BloodGroup, Address FROM students ORDER BY ID")
            rows = cursor.fetchall(); cursor.close(); conn.close()
            if not rows: return messagebox.showwarning("⚠️ No Data", "No students found!")
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = filedialog.asksaveasfilename(defaultextension=".csv",
                                                    initialfile=f"students_{timestamp}.csv",
                                                    filetypes=[("CSV", "*.csv")])
            if not filename: return
            with open(filename, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                writer.writerow(['ID', 'Name', 'Department', 'Phone', 'Email', 'Gender', 'BloodGroup', 'Address'])
                for row in rows: writer.writerow([str(c) if c else '' for c in row])
            if messagebox.askyesno("✅ Success", f"Exported {len(rows)} students.\n\nOpen file?"):
                try: os.startfile(filename)
                except: pass
        except Exception as e:
            messagebox.showerror("❌ Error", str(e))

    # ==================== IMPORT — UPSERT LOGIC ====================

    def _upsert_student(self, cursor, sid, name, dept, phone, email, address, gender, blood):
        """
        Insert a new student or update an existing one (upsert by ID).
        Returns: 'inserted' | 'updated'
        """
        cursor.execute("SELECT ID FROM students WHERE ID = %s", (sid,))
        exists = cursor.fetchone()
        if not exists:
            cursor.execute(
                "INSERT INTO students (ID, Name, Department, Phone, Email, Address, Gender, BloodGroup) "
                "VALUES (%s,%s,%s,%s,%s,%s,%s,%s)",
                (sid, name, dept, phone, email, address, gender, blood))
            return 'inserted'
        else:
            updates = []; params = []
            if name: updates.append("Name=%s"); params.append(name)
            if dept: updates.append("Department=%s"); params.append(dept)
            if phone: updates.append("Phone=%s"); params.append(phone)
            if email: updates.append("Email=%s"); params.append(email)
            if address: updates.append("Address=%s"); params.append(address)
            if gender: updates.append("Gender=%s"); params.append(gender)
            if blood: updates.append("BloodGroup=%s"); params.append(blood)
            if updates:
                sql = "UPDATE students SET " + ", ".join(updates) + " WHERE ID=%s"
                params.append(sid)
                cursor.execute(sql, tuple(params))
            return 'updated'

    def import_from_excel(self):
        """
        Import students from an .xlsx file (auto header detection, import modes,
        AI cleaning of every row via ai_clean_import_row()).
        """
        if not OPENPYXL_AVAILABLE:
            return messagebox.showerror("❌ Missing Library", "pip install openpyxl")
        filename = filedialog.askopenfilename(title="Select Excel", filetypes=[("Excel", "*.xlsx")])
        if not filename: return
        try:
            wb = openpyxl.load_workbook(filename, read_only=True)
            all_rows = list(wb.active.iter_rows(values_only=True))
            wb.close()
            if not all_rows: return messagebox.showerror("❌ Error", "Empty file!")

            # Detect which row is the header
            header_idx, normalized_headers = self._find_header_row(all_rows)
            if header_idx == -1:
                return messagebox.showerror("❌ Error",
                    "Could not find header row!\n\nMust have columns: ID, Name, Department")

            # Build col_map: canonical_name → column_index
            col_map = {}
            for col_idx, canon_name in enumerate(normalized_headers):
                if canon_name: col_map[canon_name] = col_idx

            required = {'ID', 'Name', 'Department'}
            missing = required - set(col_map.keys())
            if missing:
                return messagebox.showerror("❌ Error",
                    f"Missing required columns: {', '.join(missing)}\n\nFound: {', '.join(normalized_headers)}")

            # Skip header row; also skip completely empty rows
            data_rows = [r for r in all_rows[header_idx + 1:] if r and not all(c is None for c in r)]
            if not data_rows: return messagebox.showerror("❌ Error", "No data rows found!")

            mode = self._ask_import_mode(filename, len(data_rows))
            if mode is None: return   # User cancelled

            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db")
            cursor = conn.cursor()
            inserted = 0; updated = 0; skipped = 0; failed = 0
            failed_reasons = []

            if mode == "replace":
                # Warn before wiping all existing data
                if not messagebox.askyesno("⚠️ Confirm Replace",
                        "This will DELETE ALL existing students and attendance,\nthen re-insert from the file.\n\nAre you sure?"):
                    cursor.close(); conn.close(); return
                cursor.execute("DELETE FROM attendance")
                cursor.execute("DELETE FROM students")
                conn.commit()

            for row_idx, row in enumerate(data_rows, header_idx + 2):
                try:
                    sid = self._safe_cell(row, col_map, 'ID')
                    name = self._safe_cell(row, col_map, 'Name')
                    dept = self._safe_cell(row, col_map, 'Department')
                    if not sid or not name or not dept:
                        failed += 1
                        failed_reasons.append(f"Row {row_idx}: Missing ID/Name/Dept")
                        continue

                    phone = self._safe_cell(row, col_map, 'Phone')
                    email = self._safe_cell(row, col_map, 'Email')
                    address = self._safe_cell(row, col_map, 'Address')
                    gender = self._safe_cell(row, col_map, 'Gender')
                    blood = self._safe_cell(row, col_map, 'BloodGroup')

                    # ═══ AI FEATURE: Clean imported data ═══
                    raw_row = {'Name': name, 'Department': dept, 'Phone': phone,
                               'Email': email, 'Gender': gender,
                               'BloodGroup': blood, 'Address': address}
                    cleaned = self.ai_clean_import_row(raw_row)
                    name = cleaned['Name']
                    dept = cleaned['Department']
                    phone = cleaned['Phone']
                    email = cleaned['Email']
                    gender = cleaned['Gender']
                    blood = cleaned['BloodGroup']
                    address = cleaned['Address']
                    # ═══ END AI FEATURE ═══

                    if mode == "replace":
                        cursor.execute(
                            "INSERT INTO students (ID, Name, Department, Phone, Email, Address, Gender, BloodGroup) "
                            "VALUES (%s,%s,%s,%s,%s,%s,%s,%s)",
                            (sid, name, dept, phone, email, address, gender, blood))
                        inserted += 1
                    elif mode == "update":
                        result = self._upsert_student(cursor, sid, name, dept, phone, email, address, gender, blood)
                        if result == 'inserted': inserted += 1
                        elif result == 'updated': updated += 1
                        else: skipped += 1
                    elif mode == "skip":
                        cursor.execute("SELECT ID FROM students WHERE ID = %s", (sid,))
                        if cursor.fetchone(): skipped += 1
                        else:
                            cursor.execute(
                                "INSERT INTO students (ID, Name, Department, Phone, Email, Address, Gender, BloodGroup) "
                                "VALUES (%s,%s,%s,%s,%s,%s,%s,%s)",
                                (sid, name, dept, phone, email, address, gender, blood))
                            inserted += 1
                except Exception as ex:
                    failed += 1
                    failed_reasons.append(f"Row {row_idx}: {str(ex)[:60]}")

            conn.commit(); cursor.close(); conn.close()
            self.connect_database()   # Refresh the treeview

            msg = f"📥 Import Complete!\n\n"
            msg += f"✅ New Inserted: {inserted}\n"
            msg += f"🔄 Updated: {updated}\n"
            msg += f"⏭️ Skipped (already exist): {skipped}\n"
            msg += f"❌ Failed: {failed}\n"
            msg += f"📊 Total Processed: {inserted + updated + skipped + failed}"
            if failed_reasons:
                msg += f"\n\n⚠️ Failed reasons:\n" + "\n".join(failed_reasons[:10])
                if len(failed_reasons) > 10:
                    msg += f"\n... and {len(failed_reasons) - 10} more"
            messagebox.showinfo("📥 Import Results", msg)
        except Exception as e:
            messagebox.showerror("❌ Error", str(e))

    def import_from_csv(self):
        """
        Import students from a .csv file using csv.DictReader (same three import
        modes and AI row cleaning as the Excel import).
        """
        filename = filedialog.askopenfilename(title="Select CSV", filetypes=[("CSV", "*.csv")])
        if not filename: return
        try:
            with open(filename, 'r', newline='', encoding='utf-8-sig') as f:
                reader = csv.DictReader(f)
                if not reader.fieldnames:
                    return messagebox.showerror("❌ Error", "No headers in CSV!")
                # Map canonical names to original CSV field names
                field_map = {}
                for orig_key in reader.fieldnames:
                    canon = self._normalize_column_name(orig_key)
                    if canon: field_map[canon] = orig_key
                required = {'ID', 'Name', 'Department'}
                missing = required - set(field_map.keys())
                if missing:
                    return messagebox.showerror("❌ Error",
                        f"Missing required columns: {', '.join(missing)}\n\nFound: {', '.join(reader.fieldnames)}")
                all_data = list(reader)
            if not all_data: return messagebox.showerror("❌ Error", "No data rows in CSV!")

            mode = self._ask_import_mode(filename, len(all_data))
            if mode is None: return

            def _csv_cell(row_dict, canon_key):
                """Read a cell from a CSV DictReader row by canonical key."""
                if canon_key not in field_map: return ""
                val = row_dict.get(field_map[canon_key], '')
                if not val: return ""
                s = str(val).strip()
                if s == '*' or s == '**' or s == '': return ""
                return s

            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db")
            cursor = conn.cursor()
            inserted = 0; updated = 0; skipped = 0; failed = 0
            failed_reasons = []

            if mode == "replace":
                if not messagebox.askyesno("⚠️ Confirm Replace",
                        "This will DELETE ALL existing students and attendance,\nthen re-insert from the file.\n\nAre you sure?"):
                    cursor.close(); conn.close(); return
                cursor.execute("DELETE FROM attendance"); cursor.execute("DELETE FROM students"); conn.commit()

            for row in all_data:
                sid = ""
                try:
                    sid = _csv_cell(row, 'ID'); name = _csv_cell(row, 'Name'); dept = _csv_cell(row, 'Department')
                    if not sid or not name or not dept:
                        failed += 1; failed_reasons.append(f"ID={sid or '?'}: Missing required field"); continue
                    phone = _csv_cell(row, 'Phone'); email = _csv_cell(row, 'Email')
                    address = _csv_cell(row, 'Address'); gender = _csv_cell(row, 'Gender'); blood = _csv_cell(row, 'BloodGroup')

                    # ═══ AI FEATURE: Clean imported data ═══
                    raw_row = {'Name': name, 'Department': dept, 'Phone': phone,
                               'Email': email, 'Gender': gender,
                               'BloodGroup': blood, 'Address': address}
                    cleaned = self.ai_clean_import_row(raw_row)
                    name = cleaned['Name']
                    dept = cleaned['Department']
                    phone = cleaned['Phone']
                    email = cleaned['Email']
                    gender = cleaned['Gender']
                    blood = cleaned['BloodGroup']
                    address = cleaned['Address']
                    # ═══ END AI FEATURE ═══

                    if mode == "replace":
                        cursor.execute("INSERT INTO students (ID, Name, Department, Phone, Email, Address, Gender, BloodGroup) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)",
                            (sid, name, dept, phone, email, address, gender, blood)); inserted += 1
                    elif mode == "update":
                        result = self._upsert_student(cursor, sid, name, dept, phone, email, address, gender, blood)
                        if result == 'inserted': inserted += 1
                        elif result == 'updated': updated += 1
                        else: skipped += 1
                    elif mode == "skip":
                        cursor.execute("SELECT ID FROM students WHERE ID = %s", (sid,))
                        if cursor.fetchone(): skipped += 1
                        else:
                            cursor.execute("INSERT INTO students (ID, Name, Department, Phone, Email, Address, Gender, BloodGroup) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)",
                                (sid, name, dept, phone, email, address, gender, blood)); inserted += 1
                except Exception as ex:
                    failed += 1; failed_reasons.append(f"ID={sid or '?'}: {str(ex)[:50]}")

            conn.commit(); cursor.close(); conn.close(); self.connect_database()
            msg = f"📥 Import Complete!\n\n✅ New Inserted: {inserted}\n🔄 Updated: {updated}\n⏭️ Skipped: {skipped}\n❌ Failed: {failed}\n📊 Total: {inserted + updated + skipped + failed}"
            if failed_reasons: msg += f"\n\n⚠️ Failed reasons:\n" + "\n".join(failed_reasons[:10])
            messagebox.showinfo("📥 Import Results", msg)
        except Exception as e:
            messagebox.showerror("❌ Error", str(e))

    # ==================== ATTENDANCE MANAGEMENT ====================

    def open_attendance_window(self):
        """
        Open a full-screen Attendance Management window.
        Left: date picker, department filter, bulk mark buttons, save, reports.
        Right: treeview listing students with their attendance status.
        """
        self.att_win = Toplevel(self.window); self.att_win.title("📋 Attendance Management"); self.att_win.configure(bg=COLORS['bg_primary'])
        sw, sh = self.att_win.winfo_screenwidth(), self.att_win.winfo_screenheight()
        self.att_win.geometry(f"{sw}x{sh}+0+0")
        try: self.att_win.state('zoomed')   # Maximize on Windows
        except: pass
        header = Frame(self.att_win, bg='#7c3aed', height=70); header.pack(fill=X); header.pack_propagate(False)
        Label(header, text="📋 ATTENDANCE MANAGEMENT", font=("Segoe UI", 22, "bold"), bg='#7c3aed', fg="white").pack(side=LEFT, padx=30, pady=15)
        Button(header, text="✕ Close", font=("Segoe UI", 11, "bold"), bg='#ef4444', fg="white", relief="flat", command=self.att_win.destroy).pack(side=RIGHT, padx=20, pady=15, ipadx=15)
        main_frame = Frame(self.att_win, bg=COLORS['bg_primary']); main_frame.pack(fill=BOTH, expand=True, padx=20, pady=15)
        left_frame = Frame(main_frame, bg=COLORS['bg_card'], width=350); left_frame.pack(side=LEFT, fill=Y, padx=(0, 15)); left_frame.pack_propagate(False)
        right_frame = Frame(main_frame, bg=COLORS['bg_secondary']); right_frame.pack(side=RIGHT, fill=BOTH, expand=True)
        self._create_attendance_table(right_frame); self._create_attendance_controls(left_frame)
        # Defer loading until the window is fully rendered
        self.att_win.after(100, self.load_attendance_students)

    def _create_attendance_controls(self, parent):
        """Build the left-side controls panel for the attendance window."""
        Label(parent, text="SELECT DATE", font=("Segoe UI", 14, "bold"), bg=COLORS['bg_card'], fg='#7c3aed').pack(pady=(20, 15))
        date_frame = Frame(parent, bg=COLORS['bg_card']); date_frame.pack(fill=X, padx=20)
        # Use DateEntry widget if tkcalendar is available, else plain Entry
        if TKCALENDAR_AVAILABLE:
            self.att_date = DateEntry(date_frame, font=("Segoe UI", 12), width=18, background='#7c3aed', foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd'); self.att_date.pack(fill=X, ipady=8)
        else:
            self.att_date_var = StringVar(value=datetime.now().strftime('%Y-%m-%d')); self.att_date = Entry(date_frame, font=("Segoe UI", 12), textvariable=self.att_date_var, justify='center'); self.att_date.pack(fill=X, ipady=8)
        Button(date_frame, text="📅 Load Date", font=("Segoe UI", 10, "bold"), bg=COLORS['accent_primary'], fg="white", relief="flat", command=self.load_attendance_students).pack(fill=X, pady=(10, 0), ipady=5)
        Label(parent, text="DEPARTMENT", font=("Segoe UI", 12, "bold"), bg=COLORS['bg_card'], fg=COLORS['text_primary']).pack(pady=(25, 10), padx=20, anchor='w')
        self.att_dept = ttk.Combobox(parent, font=("Segoe UI", 11), state="readonly", width=25); self.att_dept.pack(fill=X, padx=20, ipady=5)
        self.att_dept.bind("<<ComboboxSelected>>", lambda e: self.load_attendance_students())
        self._load_departments_for_attendance()
        # Bulk mark buttons
        quick_frame = Frame(parent, bg=COLORS['bg_card']); quick_frame.pack(fill=X, padx=20, pady=(30, 0))
        Button(quick_frame, text="✅ All Present", font=("Segoe UI", 11, "bold"), bg=COLORS['accent_success'], fg="white", relief="flat", command=lambda: self._mark_all_attendance('Present'), height=2).pack(fill=X, pady=5)
        Button(quick_frame, text="❌ All Absent", font=("Segoe UI", 11, "bold"), bg=COLORS['accent_danger'], fg="white", relief="flat", command=lambda: self._mark_all_attendance('Absent'), height=2).pack(fill=X, pady=5)
        Button(quick_frame, text="🧹 Clear All", font=("Segoe UI", 11, "bold"), bg=COLORS['text_muted'], fg="white", relief="flat", command=self._clear_attendance_selection, height=2).pack(fill=X, pady=5)
        # Save to DB
        Button(parent, text="💾 SAVE ATTENDANCE", font=("Segoe UI", 13, "bold"), bg='#7c3aed', fg="white", relief="flat", command=self.save_attendance, height=2).pack(fill=X, padx=20, pady=(30, 0))
        # Live stats labels — updated whenever statuses change
        stats_frame = Frame(parent, bg=COLORS['bg_card']); stats_frame.pack(fill=X, padx=20, pady=(30, 0))
        self.att_present_label = Label(stats_frame, text="Present: 0", font=("Segoe UI", 11, "bold"), bg=COLORS['bg_card'], fg=COLORS['accent_success']); self.att_present_label.pack(anchor='w', pady=2)
        self.att_absent_label = Label(stats_frame, text="Absent: 0", font=("Segoe UI", 11, "bold"), bg=COLORS['bg_card'], fg=COLORS['accent_danger']); self.att_absent_label.pack(anchor='w', pady=2)
        self.att_percentage_label = Label(stats_frame, text="Attendance: 0%", font=("Segoe UI", 12, "bold"), bg=COLORS['bg_card'], fg='#7c3aed'); self.att_percentage_label.pack(anchor='w', pady=(10, 0))
        Button(parent, text="📊 View Reports", font=("Segoe UI", 11, "bold"), bg=COLORS['accent_info'], fg="white", relief="flat", command=self._open_attendance_reports, height=2).pack(fill=X, padx=20, pady=(30, 20))

    def _create_attendance_table(self, parent):
        """
        Build the student attendance treeview for the attendance window.
        Double-click cycles the status; right-click opens a context menu.
        """
        header_frame = Frame(parent, bg=COLORS['bg_secondary']); header_frame.pack(fill=X, pady=(0, 10))
        Label(header_frame, text="STUDENT ATTENDANCE", font=("Segoe UI", 16, "bold"), bg=COLORS['bg_secondary'], fg=COLORS['text_primary']).pack(side=LEFT)
        self.att_count_label = Label(header_frame, text="Students: 0", font=("Segoe UI", 11, "bold"), bg=COLORS['bg_secondary'], fg=COLORS['accent_primary']); self.att_count_label.pack(side=RIGHT)
        table_frame = Frame(parent, bg="white"); table_frame.pack(fill=BOTH, expand=True)
        self.att_tree = ttk.Treeview(table_frame, columns=("ID", "Name", "Department", "Status"), show="headings", selectmode="extended")
        for c, t in [("ID", "Student ID"), ("Name", "Name"), ("Department", "Department"), ("Status", "Status")]: self.att_tree.heading(c, text=t)
        self.att_tree.column("ID", width=150, anchor='center'); self.att_tree.column("Name", width=250, anchor='w')
        self.att_tree.column("Department", width=200, anchor='center'); self.att_tree.column("Status", width=150, anchor='center')
        # Color-code rows by attendance status
        self.att_tree.tag_configure('Present', background='#d1fae5', foreground='#065f46')
        self.att_tree.tag_configure('Absent', background='#fee2e2', foreground='#991b1b')
        self.att_tree.tag_configure('Late', background='#fef3c7', foreground='#92400e')
        self.att_tree.tag_configure('Excused', background='#dbeafe', foreground='#1e40af')
        self.att_tree.tag_configure('unmarked', background='#f8fafc')
        v_s = ttk.Scrollbar(table_frame, orient="vertical", command=self.att_tree.yview); h_s = ttk.Scrollbar(table_frame, orient="horizontal", command=self.att_tree.xview)
        self.att_tree.configure(yscrollcommand=v_s.set, xscrollcommand=h_s.set); h_s.pack(side=BOTTOM, fill=X); v_s.pack(side=RIGHT, fill=Y); self.att_tree.pack(fill=BOTH, expand=True)
        self.att_tree.bind("<Double-1>", self._toggle_attendance_status)   # Cycle status on double-click
        self.att_tree.bind("<Button-3>", self._show_attendance_context_menu)   # Right-click menu
        # Bottom quick-mark buttons for selected rows
        status_frame = Frame(parent, bg=COLORS['bg_secondary']); status_frame.pack(fill=X, pady=10)
        Label(status_frame, text="Mark selected as:", font=("Segoe UI", 11, "bold"), bg=COLORS['bg_secondary']).pack(side=LEFT, padx=(0, 15))
        for s, clr in [("Present", COLORS['accent_success']), ("Absent", COLORS['accent_danger']), ("Late", COLORS['accent_warning']), ("Excused", COLORS['accent_info'])]:
            Button(status_frame, text=s, font=("Segoe UI", 10, "bold"), bg=clr, fg="white", relief="flat", command=lambda st=s: self._mark_selected_attendance(st), cursor="hand2").pack(side=LEFT, padx=5, ipadx=15, ipady=5)

    def _att_vals(self, item):
        """Return (ID, Name, Department, Status) of an attendance row as STRINGS
        (tree.item()['values'] would turn an ID like '001' into the integer 1)."""
        return tuple(str(self.att_tree.set(item, c)) for c in ("ID", "Name", "Department", "Status"))

    def _load_departments_for_attendance(self):
        """Populate the department filter combobox in the attendance window from DB."""
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); cursor = conn.cursor()
            cursor.execute("SELECT DISTINCT Department FROM students WHERE Department IS NOT NULL AND Department != '' ORDER BY Department")
            self.att_dept['values'] = ["All Departments"] + [r[0] for r in cursor.fetchall()]; self.att_dept.set("All Departments"); cursor.close(); conn.close()
        except: self.att_dept['values'] = ["All Departments"]; self.att_dept.set("All Departments")

    def load_attendance_students(self):
        """
        Reload the attendance treeview for the selected date and department.
        Students with no record yet show '---' (unmarked).
        """
        if not hasattr(self, 'att_tree'): return
        dept = self.att_dept.get() if hasattr(self, 'att_dept') else "All Departments"
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); cursor = conn.cursor()
            if dept == "All Departments" or dept == "": cursor.execute("SELECT ID, Name, Department FROM students ORDER BY Department, Name")
            else: cursor.execute("SELECT ID, Name, Department FROM students WHERE Department = %s ORDER BY Name", (dept,))
            students = cursor.fetchall()
            for item in self.att_tree.get_children(): self.att_tree.delete(item)
            # Get selected date in YYYY-MM-DD format
            if TKCALENDAR_AVAILABLE and hasattr(self, 'att_date') and hasattr(self.att_date, 'get_date'): selected_date = self.att_date.get_date().strftime('%Y-%m-%d')
            elif hasattr(self, 'att_date_var'): selected_date = self.att_date_var.get()
            else: selected_date = datetime.now().strftime('%Y-%m-%d')
            for sid, sname, sdept in students:
                sdept = sdept if sdept else "N/A"
                cursor.execute("SELECT status FROM attendance WHERE student_id = %s AND date = %s", (sid, selected_date))
                res = cursor.fetchone(); status = res[0] if res else "---"
                tag = status if status in ['Present', 'Absent', 'Late', 'Excused'] else 'unmarked'
                self.att_tree.insert("", END, values=(sid, sname, sdept, status), tags=(tag,))
            self.att_count_label.config(text=f"Students: {len(students)}"); cursor.close(); conn.close(); self._update_attendance_stats()
        except mysql.connector.Error as e: messagebox.showerror("Error", str(e))

    def _toggle_attendance_status(self, event):
        """
        Cycle the double-clicked row's status through:
        --- → Present → Absent → Late → Excused → --- (wraps around)
        """
        sel = self.att_tree.selection()
        if not sel: return
        item = sel[0]; vals = self._att_vals(item); cur = vals[3]
        cycle = ['---', 'Present', 'Absent', 'Late', 'Excused']
        try: nxt = cycle[(cycle.index(cur) + 1) % len(cycle)]
        except ValueError: nxt = 'Present'
        tag = nxt if nxt in ['Present', 'Absent', 'Late', 'Excused'] else 'unmarked'
        self.att_tree.item(item, values=(vals[0], vals[1], vals[2], nxt), tags=(tag,)); self._update_attendance_stats()

    def _show_attendance_context_menu(self, event):
        """Show a right-click context menu with status options for the clicked row."""
        menu = Menu(self.att_win, tearoff=0)
        for s in ['Present', 'Absent', 'Late', 'Excused']: menu.add_command(label=f"Mark {s}", command=lambda st=s: self._mark_selected_attendance(st))
        menu.add_separator(); menu.add_command(label="Clear", command=lambda: self._mark_selected_attendance('---'))
        try: menu.tk_popup(event.x_root, event.y_root)
        finally: menu.grab_release()

    def _mark_selected_attendance(self, status):
        """Mark all currently selected attendance rows with the given status."""
        sel = self.att_tree.selection()
        if not sel: return messagebox.showwarning("⚠️", "Select students first!")
        tag = status if status in ['Present', 'Absent', 'Late', 'Excused'] else 'unmarked'
        for item in sel:
            vals = self._att_vals(item)
            self.att_tree.item(item, values=(vals[0], vals[1], vals[2], status), tags=(tag,))
        self._update_attendance_stats()

    def _mark_all_attendance(self, status):
        """Mark every student in the attendance treeview with the given status."""
        tag = status if status in ['Present', 'Absent', 'Late', 'Excused'] else 'unmarked'
        for item in self.att_tree.get_children():
            vals = self._att_vals(item)
            self.att_tree.item(item, values=(vals[0], vals[1], vals[2], status), tags=(tag,))
        self._update_attendance_stats()

    def _clear_attendance_selection(self):
        """Reset all rows to unmarked ('---') status."""
        for item in self.att_tree.get_children():
            vals = self._att_vals(item)
            self.att_tree.item(item, values=(vals[0], vals[1], vals[2], '---'), tags=('unmarked',))
        self._update_attendance_stats()

    def _update_attendance_stats(self):
        """Recalculate and display live Present / Absent counts and attendance percentage.
        (FIX: the counting `if` used to sit outside the loop, so only the last row counted.)"""
        p = a = l = t = 0
        for item in self.att_tree.get_children():
            s = self._att_vals(item)[3]
            t += 1
            if s == 'Present': p += 1
            elif s == 'Absent': a += 1
            elif s == 'Late': l += 1
        # Late students count as present for percentage calculation
        pct = (p + l) / t * 100 if t > 0 else 0
        if hasattr(self, 'att_present_label'): self.att_present_label.config(text=f"Present: {p}")
        if hasattr(self, 'att_absent_label'): self.att_absent_label.config(text=f"Absent: {a}")
        if hasattr(self, 'att_percentage_label'): self.att_percentage_label.config(text=f"Attendance: {pct:.1f}%")

    def save_attendance(self):
        """
        Save all marked attendance records to the DB for the selected date.
        Uses INSERT ... ON DUPLICATE KEY UPDATE so re-saving a date overwrites.
        Only rows with a real status (not '---') are saved.
        (FIX: the collection `if` used to sit outside the loop, so only the last row was saved.)
        """
        if TKCALENDAR_AVAILABLE and hasattr(self, 'att_date') and hasattr(self.att_date, 'get_date'): sel_date = self.att_date.get_date().strftime('%Y-%m-%d')
        elif hasattr(self, 'att_date_var'): sel_date = self.att_date_var.get()
        else: sel_date = datetime.now().strftime('%Y-%m-%d')
        try: datetime.strptime(sel_date, '%Y-%m-%d')
        except ValueError: return messagebox.showerror("Error", "Invalid date format!")
        data = []; unmarked = 0
        for item in self.att_tree.get_children():
            vals = self._att_vals(item); st = vals[3]
            if st in ['Present', 'Absent', 'Late', 'Excused']: data.append((vals[0], sel_date, st))
            else: unmarked += 1
        if not data: return messagebox.showwarning("⚠️", "No attendance marked!")
        if unmarked > 0 and not messagebox.askyesno("Confirm", f"{unmarked} unmarked. Save anyway?"): return
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); cursor = conn.cursor()
            # Upsert: insert new or update existing record for the same (student_id, date) pair
            sql = "INSERT INTO attendance (student_id, date, status, marked_at) VALUES (%s,%s,%s,NOW()) ON DUPLICATE KEY UPDATE status=VALUES(status), marked_at=NOW()"
            for sid, d, st in data: cursor.execute(sql, (sid, d, st))
            conn.commit(); cursor.close(); conn.close(); messagebox.showinfo("✅", f"Saved {len(data)} records!"); self.update_stat_cards()
        except Exception as e: messagebox.showerror("❌", str(e))

    def _open_attendance_reports(self):
        """Open a sub-window with three attendance report tabs: Daily, Per Student, Summary."""
        rw = Toplevel(self.att_win); rw.title("Attendance Reports"); rw.geometry("1000x700"); rw.configure(bg=COLORS['bg_primary'])
        nb = ttk.Notebook(rw); nb.pack(fill=BOTH, expand=True, padx=20, pady=15)
        for txt, func in [("Daily", self._create_daily_report_tab), ("Student", self._create_student_report_tab), ("Summary", self._create_summary_report_tab)]:
            f = Frame(nb, bg=COLORS['bg_primary']); nb.add(f, text=txt); func(f)

    def _create_daily_report_tab(self, p):
        """Build the Daily report tab with a date picker and load button."""
        cf = Frame(p, bg=COLORS['bg_card']); cf.pack(fill=X, padx=10, pady=10)
        if TKCALENDAR_AVAILABLE: self.daily_date = DateEntry(cf, font=("Segoe UI", 11), width=12, date_pattern='yyyy-mm-dd')
        else: self.daily_date_var2 = StringVar(value=datetime.now().strftime('%Y-%m-%d')); self.daily_date = Entry(cf, textvariable=self.daily_date_var2, font=("Segoe UI", 11), width=12)
        self.daily_date.pack(side=LEFT, padx=10, ipady=5)
        Button(cf, text="Load", font=("Segoe UI", 10, "bold"), bg=COLORS['accent_primary'], fg="white", relief="flat", command=lambda: self._load_daily_report(p)).pack(side=LEFT, padx=10, ipadx=15, ipady=5)
        self.daily_results_frame = Frame(p, bg="white"); self.daily_results_frame.pack(fill=BOTH, expand=True, padx=10, pady=10)

    def _load_daily_report(self, p):
        """
        Load attendance for all students on a given date using a LEFT JOIN so
        students with no record appear as 'Not Marked'.
        """
        if TKCALENDAR_AVAILABLE and hasattr(self, 'daily_date') and hasattr(self.daily_date, 'get_date'): d = self.daily_date.get_date().strftime('%Y-%m-%d')
        elif hasattr(self, 'daily_date_var2'): d = self.daily_date_var2.get()
        else: d = datetime.now().strftime('%Y-%m-%d')
        for w in self.daily_results_frame.winfo_children(): w.destroy()
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("SELECT s.ID, s.Name, s.Department, COALESCE(a.status, 'Not Marked') FROM students s LEFT JOIN attendance a ON s.ID = a.student_id AND a.date = %s ORDER BY s.Department, s.Name", (d,))
            recs = c.fetchall(); c.close(); conn.close()
            tr = ttk.Treeview(self.daily_results_frame, columns=("ID", "Name", "Dept", "Status"), show="headings", height=20)
            for col in ("ID", "Name", "Dept", "Status"): tr.heading(col, text=col); tr.column(col, width=150)
            tr.tag_configure('Present', background='#d1fae5'); tr.tag_configure('Absent', background='#fee2e2')
            for r in recs: tr.insert("", END, values=r, tags=(r[3],) if r[3] in ['Present', 'Absent', 'Late'] else ())
            tr.pack(fill=BOTH, expand=True)
        except Exception as e: Label(self.daily_results_frame, text=f"Error: {e}", fg="red").pack(pady=20)

    def _create_student_report_tab(self, p):
        """Build the per-student attendance history tab with a student selector."""
        cf = Frame(p, bg=COLORS['bg_card']); cf.pack(fill=X, padx=10, pady=10)
        self.student_report_combo = ttk.Combobox(cf, font=("Segoe UI", 11), state="readonly", width=35); self.student_report_combo.pack(side=LEFT, padx=10, ipady=5)
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor(); c.execute("SELECT ID, Name FROM students ORDER BY Name")
            self.student_report_combo['values'] = [f"{s[0]} - {s[1]}" for s in c.fetchall()]; c.close(); conn.close()
        except: pass
        Button(cf, text="Load", font=("Segoe UI", 10, "bold"), bg=COLORS['accent_primary'], fg="white", relief="flat", command=lambda: self._load_student_report(p)).pack(side=LEFT, padx=10, ipadx=15, ipady=5)
        self.student_results_frame = Frame(p, bg="white"); self.student_results_frame.pack(fill=BOTH, expand=True, padx=10, pady=10)

    def _load_student_report(self, p):
        """Load the full attendance history for a selected student, sorted by date descending."""
        sel = self.student_report_combo.get()
        if not sel: return
        sid = sel.split(" - ")[0]
        for w in self.student_results_frame.winfo_children(): w.destroy()
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("SELECT date, status FROM attendance WHERE student_id = %s ORDER BY date DESC", (sid,)); recs = c.fetchall(); c.close(); conn.close()
            tr = ttk.Treeview(self.student_results_frame, columns=("Date", "Day", "Status"), show="headings", height=15)
            for col in ("Date", "Day", "Status"): tr.heading(col, text=col); tr.column(col, width=150)
            for dt, st in recs:
                ds = dt.strftime('%Y-%m-%d') if hasattr(dt, 'strftime') else str(dt); day = dt.strftime('%A') if hasattr(dt, 'strftime') else ""
                tr.insert("", END, values=(ds, day, st), tags=(st,) if st in ['Present', 'Absent', 'Late'] else ())
            tr.pack(fill=BOTH, expand=True)
        except Exception as e: Label(self.student_results_frame, text=f"Error: {e}", fg="red").pack(pady=20)

    def _create_summary_report_tab(self, p):
        """Build the summary report tab (total present/absent per student)."""
        Button(p, text="Load Summary", font=("Segoe UI", 12, "bold"), bg=COLORS['accent_primary'], fg="white", relief="flat", command=lambda: self._load_summary_report(p)).pack(pady=20)
        self.summary_results_frame = Frame(p, bg="white"); self.summary_results_frame.pack(fill=BOTH, expand=True, padx=10, pady=10)

    def _load_summary_report(self, p):
        """
        Load a summary of each student's attendance: counts of Present, Absent,
        total days recorded, and attendance rate percentage.
        """
        for w in self.summary_results_frame.winfo_children(): w.destroy()
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("SELECT s.ID, s.Name, s.Department, SUM(CASE WHEN a.status='Present' THEN 1 ELSE 0 END) AS p, SUM(CASE WHEN a.status='Absent' THEN 1 ELSE 0 END) AS a, COUNT(a.id) AS t FROM students s LEFT JOIN attendance a ON s.ID=a.student_id GROUP BY s.ID, s.Name, s.Department ORDER BY s.Department, s.Name")
            recs = c.fetchall(); c.close(); conn.close()
            tr = ttk.Treeview(self.summary_results_frame, columns=("ID", "Name", "Dept", "Present", "Absent", "Total", "Rate"), show="headings", height=20)
            for i, col in enumerate(("ID", "Name", "Dept", "Present", "Absent", "Total", "Rate")): tr.heading(col, text=col); tr.column(col, width=[80, 150, 120, 70, 70, 70, 80][i])
            for r in recs: pr, ab, tot = r[3] or 0, r[4] or 0, r[5] or 0; tr.insert("", END, values=(r[0], r[1], r[2], pr, ab, tot, f"{pr / tot * 100:.1f}%" if tot else "0%"))
            tr.pack(fill=BOTH, expand=True)
        except Exception as e: Label(self.summary_results_frame, text=f"Error: {e}", fg="red").pack(pady=20)

    # ==================== FILTERS & STATS ====================

    def load_filter_options(self):
        """
        Populate the Department filter combobox from distinct departments in the DB.
        Preserves the current selection if it still exists after reload.
        """
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("SELECT DISTINCT Department FROM students WHERE Department IS NOT NULL AND Department != '' ORDER BY Department")
            d = ["All Departments"] + [r[0] for r in c.fetchall()]; self.filter_dept['values'] = d
            if self.filter_dept.get() not in d: self.filter_dept.set("All Departments")
            c.close(); conn.close()
        except: self.filter_dept['values'] = ["All Departments"]; self.filter_dept.set("All Departments")

    def apply_filters(self):
        """
        Re-query the DB using active filter values (Department, Gender, Blood Group)
        and repopulate the treeview.
        """
        dp, gn, bl = self.filter_dept.get(), self.filter_gender.get(), self.filter_blood.get()
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            sql = "SELECT ID, Name, Department, Phone, Email, Gender, BloodGroup FROM students WHERE 1=1"; params = []
            if dp and dp != "All Departments": sql += " AND Department = %s"; params.append(dp)
            if gn and gn != "All Genders":
                if gn == "Not Specified": sql += " AND (Gender IS NULL OR Gender = '')"
                else: sql += " AND Gender = %s"; params.append(gn)
            if bl and bl != "All Blood Groups":
                if bl == "Not Specified": sql += " AND (BloodGroup IS NULL OR BloodGroup = '')"
                else: sql += " AND BloodGroup = %s"; params.append(bl)
            sql += " ORDER BY ID"; c.execute(sql, tuple(params)); rows = c.fetchall()
            c.execute("SELECT COUNT(*) FROM students"); total = c.fetchone()[0]
            for i in self.tree.get_children(): self.tree.delete(i)
            for i, r in enumerate(rows): self.tree.insert("", END, values=r, tags=('evenrow' if i % 2 == 0 else 'oddrow',))
            # Show orange count when filtered, green when showing all
            self.row_count_label.config(text=f"📋 Showing: {len(rows)} / {total}", fg=COLORS['accent_success'] if len(rows) == total else COLORS['accent_warning'])
            c.close(); conn.close()
        except Exception as e: messagebox.showerror("Error", str(e))

    def clear_all_filters(self):
        """Reset all filters, clear the search box, and reload the full student list."""
        self.filter_dept.set("All Departments"); self.filter_gender.set("All Genders")
        self.filter_blood.set("All Blood Groups"); self.search_entry.delete(0, END); self.connect_database()

    def update_stat_cards(self):
        """
        Re-query DB aggregate stats and update the seven stat card values.
        """
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("SELECT COUNT(*) FROM students"); total = c.fetchone()[0]; self.card_total['value'].config(text=str(total))
            c.execute("SELECT COUNT(DISTINCT Department) FROM students WHERE Department IS NOT NULL AND Department != ''"); self.card_depts['value'].config(text=str(c.fetchone()[0]))
            c.execute("SELECT COUNT(*) FROM students WHERE Gender='Male'"); self.card_male['value'].config(text=str(c.fetchone()[0]))
            c.execute("SELECT COUNT(*) FROM students WHERE Gender='Female'"); self.card_female['value'].config(text=str(c.fetchone()[0]))
            today = datetime.now().strftime('%Y-%m-%d')
            c.execute("SELECT COUNT(*) FROM attendance WHERE date=%s AND status IN ('Present','Late')", (today,)); pt = c.fetchone()[0]
            c.execute("SELECT COUNT(*) FROM attendance WHERE date=%s", (today,)); tm = c.fetchone()[0]
            self.card_attendance['value'].config(text=f"{pt / tm * 100:.0f}%" if tm else "0%")
            c.execute("SELECT Department, COUNT(*) c FROM students WHERE Department IS NOT NULL GROUP BY Department ORDER BY c DESC LIMIT 1"); r = c.fetchone(); self.card_top_dept['value'].config(text=f"{r[0]} ({r[1]})" if r else "N/A")
            c.execute("SELECT BloodGroup, COUNT(*) c FROM students WHERE BloodGroup IS NOT NULL GROUP BY BloodGroup ORDER BY c DESC LIMIT 1"); r = c.fetchone(); self.card_top_blood['value'].config(text=f"{r[0]} ({r[1]})" if r else "N/A")
            self.row_count_label.config(text=f"📋 Showing: {len(self.tree.get_children())} / {total}", fg=COLORS['accent_success'])
            c.close(); conn.close()
        except: pass

    # ==================== PDF REPORTS ====================

    def open_pdf_report_dialog(self):
        """
        Open a modal dialog letting the user choose institution name, report type
        and page size. Then calls generate_pdf_report().
        """
        if not REPORTLAB_AVAILABLE: return messagebox.showerror("❌", "pip install reportlab")
        self.pdf_win = Toplevel(self.window); self.pdf_win.title("📄 PDF Report"); self.pdf_win.geometry("500x550")
        self.pdf_win.configure(bg="white"); self.pdf_win.transient(self.window); self.pdf_win.grab_set(); self.pdf_win.resizable(False, False)
        self.pdf_win.update_idletasks(); self.pdf_win.geometry(f"+{(self.pdf_win.winfo_screenwidth() // 2) - 250}+{(self.pdf_win.winfo_screenheight() // 2) - 275}")
        Label(self.pdf_win, text="📄 PDF REPORT GENERATOR", font=("Segoe UI", 18, "bold"), bg='#0f766e', fg="white", pady=20).pack(fill=X)
        ct = Frame(self.pdf_win, bg="white", padx=30, pady=20); ct.pack(fill=BOTH, expand=True)
        Label(ct, text="🏫 Institution Name:", bg="white", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(10, 5))
        self.inst_entry = Entry(ct, font=("Segoe UI", 11), relief="solid", bd=1); self.inst_entry.pack(fill=X, ipady=8, pady=(0, 20)); self.inst_entry.insert(0, self.institution_name)
        Label(ct, text="📋 Report Type:", bg="white", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(0, 10))
        self.report_type_var = StringVar(value="all")
        for t, v in [("📋 All Students", "all"), ("👤 Single Student", "single"), ("🏢 Department-wise", "department"), ("📊 Summary", "summary")]: Radiobutton(ct, text=t, variable=self.report_type_var, value=v, bg="white", font=("Segoe UI", 11), anchor="w").pack(fill=X, pady=3)
        Label(ct, text="📐 Page Size:", bg="white", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(20, 10))
        pf = Frame(ct, bg="white"); pf.pack(fill=X); self.page_size_var = StringVar(value="A4")
        Radiobutton(pf, text="A4", variable=self.page_size_var, value="A4", bg="white", font=("Segoe UI", 11)).pack(side=LEFT)
        Radiobutton(pf, text="Letter", variable=self.page_size_var, value="Letter", bg="white", font=("Segoe UI", 11)).pack(side=LEFT, padx=20)
        Button(ct, text="🚀 GENERATE PDF", font=("Segoe UI", 13, "bold"), bg='#0f766e', fg="white", relief="flat", command=self.generate_pdf_report, cursor="hand2", height=2).pack(fill=X, pady=(30, 10))
        Button(ct, text="❌ Cancel", font=("Segoe UI", 11), bg=COLORS['text_muted'], fg="white", relief="flat", command=self.pdf_win.destroy, cursor="hand2", height=2).pack(fill=X)

    def generate_pdf_report(self):
        """
        Dispatch to the appropriate PDF generator based on the selected report type.
        For 'single' report, the currently selected treeview row's ID is used.
        """
        rt = self.report_type_var.get(); self.institution_name = self.inst_entry.get().strip() or "My Institution"
        ps = A4 if self.page_size_var.get() == "A4" else letter
        if rt == "single" and not self.tree.selection(): return messagebox.showwarning("⚠️", "Select a student first!")
        ts = datetime.now().strftime("%Y%m%d_%H%M%S"); fn = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=f"report_{ts}.pdf", filetypes=[("PDF", "*.pdf")])
        if not fn: return
        try:
            if rt == "all": self._pdf_all_students(fn, ps)
            elif rt == "single": self._pdf_single_student(fn, ps, self._tree_id(self.tree.selection()[0]))
            elif rt == "department": self._pdf_department_report(fn, ps)
            elif rt == "summary": self._pdf_summary(fn, ps)
            self.pdf_win.destroy()
            if messagebox.askyesno("✅", "PDF saved! Open?"):
                try: os.startfile(fn)
                except: pass
        except Exception as e: messagebox.showerror("❌", str(e))

    def _pdf_all_students(self, path, ps):
        """Generate a PDF listing every student in a formatted table with alternating row fills."""
        doc = SimpleDocTemplate(path, pagesize=ps, rightMargin=0.75*inch, leftMargin=0.75*inch, topMargin=0.75*inch, bottomMargin=0.75*inch)
        styles = getSampleStyleSheet(); el = []
        el.append(Paragraph(self.institution_name, ParagraphStyle('CT', parent=styles['Title'], fontSize=24, textColor=colors.HexColor('#1e293b'))))
        el.append(Paragraph("All Students Report", styles['Heading2'])); el.append(Spacer(1, 20))
        conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
        c.execute("SELECT ID, Name, Department, Phone, Email, Gender, BloodGroup FROM students ORDER BY Name"); rows = c.fetchall(); c.close(); conn.close()
        # Build table data: header row + one row per student
        td = [["#", "ID", "Name", "Dept", "Phone", "Email", "Gender", "Blood"]]
        for i, r in enumerate(rows, 1): td.append([str(i), str(r[0]), str(r[1]), str(r[2] or "N/A"), str(r[3] or "N/A"), str(r[4] or "N/A"), str(r[5] or "N/A"), str(r[6] or "N/A")])
        t = Table(td, colWidths=[26, 52, 95, 70, 68, 88, 48, 40])
        t.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#3b82f6')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke), ('ALIGN', (0, 0), (-1, -1), 'CENTER'), ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'), ('FONTSIZE', (0, 0), (-1, 0), 8), ('FONTSIZE', (0, 1), (-1, -1), 6), ('GRID', (0, 0), (-1, -1), 0.5, colors.grey), ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#f8fafc')])]))
        el.append(t); el.append(Spacer(1, 30)); el.append(Paragraph(f"Total: {len(rows)}", styles['Normal'])); doc.build(el)

    def _pdf_single_student(self, path, ps, sid):
        """Generate a one-page profile PDF for a single student with a styled name banner."""
        doc = SimpleDocTemplate(path, pagesize=ps, rightMargin=inch, leftMargin=inch); styles = getSampleStyleSheet(); el = []
        conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
        c.execute("SELECT * FROM students WHERE ID=%s", (sid,)); s = c.fetchone(); c.close(); conn.close()
        if not s: return messagebox.showerror("Error", "Not found")
        el.append(Paragraph(self.institution_name, ParagraphStyle('CT', parent=styles['Title'], fontSize=24, textColor=colors.HexColor('#1e293b'))))
        el.append(Paragraph("Student Profile", styles['Heading2'])); el.append(Spacer(1, 20))
        # Blue banner with student's name
        nt = Table([[Paragraph(f"👤 {s[1]}", ParagraphStyle('NB', parent=styles['Heading1'], fontSize=20, textColor=colors.white, alignment=TA_CENTER))]], colWidths=[doc.width])
        nt.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#3b82f6')), ('TOPPADDING', (0, 0), (-1, -1), 15)]))
        el.append(nt); el.append(Spacer(1, 20))
        # Two-column detail table: Field | Value
        dd = [["Field", "Details"], ["ID", s[0]], ["Name", s[1]], ["Dept", s[2] or "—"], ["Phone", s[3] or "—"], ["Email", s[4] or "—"], ["Address", s[5] or "—"], ["Gender", s[6] or "—"], ["Blood", s[7] or "—"]]
        dt = Table(dd, colWidths=[150, 300])
        dt.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e293b')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white), ('BACKGROUND', (0, 1), (0, -1), colors.HexColor('#f1f5f9')), ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'), ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#e2e8f0')), ('PADDING', (0, 0), (-1, -1), 12)]))
        el.append(dt); doc.build(el)

    def _pdf_department_report(self, path, ps):
        """
        Generate a multi-section PDF: an overview table of all departments with
        student counts and percentages, followed by a detail table per department.
        """
        doc = SimpleDocTemplate(path, pagesize=ps, rightMargin=0.75*inch, leftMargin=0.75*inch); styles = getSampleStyleSheet(); el = []
        el.append(Paragraph(self.institution_name, ParagraphStyle('CT', parent=styles['Title'], fontSize=24, textColor=colors.HexColor('#1e293b'))))
        el.append(Paragraph("Department Report", styles['Heading2'])); el.append(Spacer(1, 20))
        conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
        c.execute("SELECT COUNT(*) FROM students"); total = c.fetchone()[0]
        c.execute("SELECT DISTINCT Department FROM students WHERE Department IS NOT NULL ORDER BY Department"); depts = [r[0] for r in c.fetchall()]
        sd = [["Department", "Count", "%"]]
        for d in depts: c.execute("SELECT COUNT(*) FROM students WHERE Department=%s", (d,)); cnt = c.fetchone()[0]; sd.append([d, str(cnt), f"{cnt/total*100:.1f}%"])
        st = Table(sd, colWidths=[200, 100, 100])
        st.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e293b')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white), ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'), ('ALIGN', (0, 0), (-1, -1), 'CENTER'), ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#e2e8f0'))]))
        el.append(st); el.append(Spacer(1, 30))
        # Per-department student listings
        for d in depts:
            c.execute("SELECT ID, Name, Phone FROM students WHERE Department=%s ORDER BY Name", (d,)); studs = c.fetchall()
            if not studs: continue
            el.append(Paragraph(f"🏢 {d}", styles['Heading3'])); el.append(Spacer(1, 10))
            t2 = Table([["#", "ID", "Name", "Phone"]] + [[str(i), s[0], s[1], s[2] or ""] for i, s in enumerate(studs, 1)], colWidths=[30, 80, 150, 120])
            t2.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#3b82f6')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white), ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'), ('FONTSIZE', (0, 0), (-1, -1), 9), ('GRID', (0, 0), (-1, -1), 0.5, colors.grey)]))
            el.append(t2); el.append(Spacer(1, 20))
        c.close(); conn.close(); doc.build(el)

    def _pdf_summary(self, path, ps):
        """Generate a high-level summary PDF: key metrics, department breakdown."""
        doc = SimpleDocTemplate(path, pagesize=ps, rightMargin=inch, leftMargin=inch); styles = getSampleStyleSheet(); el = []
        conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
        c.execute("SELECT COUNT(*) FROM students"); total = c.fetchone()[0]
        c.execute("SELECT COUNT(DISTINCT Department) FROM students"); dc = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM students WHERE Gender='Male'"); m = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM students WHERE Gender='Female'"); f_cnt = c.fetchone()[0]
        c.execute("SELECT Department, COUNT(*) c FROM students WHERE Department IS NOT NULL GROUP BY Department ORDER BY c DESC"); dd = c.fetchall()
        c.execute("SELECT BloodGroup, COUNT(*) c FROM students WHERE BloodGroup IS NOT NULL GROUP BY BloodGroup ORDER BY c DESC"); bd = c.fetchall()
        c.close(); conn.close()
        el.append(Paragraph(self.institution_name, ParagraphStyle('CT', parent=styles['Title'], fontSize=24, textColor=colors.HexColor('#1e293b'))))
        el.append(Paragraph("Summary Report", styles['Heading2'])); el.append(Spacer(1, 30))
        # Key metrics table
        t1 = Table([["Metric", "Value"], ["Total", str(total)], ["Depts", str(dc)], ["Male", str(m)], ["Female", str(f_cnt)]], colWidths=[200, 150])
        t1.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#3b82f6')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white), ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'), ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#e2e8f0'))]))
        el.append(t1); el.append(Spacer(1, 30))
        if dd:
            el.append(Paragraph("Departments", styles['Heading3'])); el.append(Spacer(1, 10))
            t2 = Table([["Dept", "Count", "%"]] + [[d, str(cnt), f"{cnt/total*100:.1f}%"] for d, cnt in dd], colWidths=[200, 80, 80])
            t2.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#10b981')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white), ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'), ('ALIGN', (1, 0), (-1, -1), 'CENTER'), ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#e2e8f0'))]))
            el.append(t2)
        doc.build(el)

    # ==================== ANALYTICS ====================

    def open_analytics_dashboard(self):
        """
        Open a full-screen Analytics Dashboard window with stat cards and four
        matplotlib charts. Requires matplotlib.
        """
        if not MATPLOTLIB_AVAILABLE: return messagebox.showerror("❌", "pip install matplotlib")
        data = self._fetch_analytics_data()
        if not data: return
        self.analytics_win = Toplevel(self.window); self.analytics_win.title("📊 Analytics"); self.analytics_win.geometry("1400x900"); self.analytics_win.configure(bg=COLORS['bg_primary'])
        self.analytics_win.transient(self.window); self.analytics_win.grab_set()
        try: self.analytics_win.state('zoomed')
        except: pass
        hdr = Frame(self.analytics_win, bg='#8b5cf6', height=70); hdr.pack(fill=X); hdr.pack_propagate(False)
        Label(hdr, text="📊 ANALYTICS DASHBOARD", font=("Segoe UI", 24, "bold"), bg='#8b5cf6', fg="white").pack(side=LEFT, padx=30, pady=15)
        Button(hdr, text="❌ Close", font=("Segoe UI", 11, "bold"), bg='#ef4444', fg="white", relief="flat", command=self.analytics_win.destroy).pack(side=RIGHT, padx=20, pady=15, ipadx=15)
        self._create_analytics_stat_cards(data)
        # Scrollable canvas for the chart grid
        mc = Canvas(self.analytics_win, bg=COLORS['bg_primary'], highlightthickness=0); sb = ttk.Scrollbar(self.analytics_win, orient="vertical", command=mc.yview)
        sf = Frame(mc, bg=COLORS['bg_primary']); sf.bind("<Configure>", lambda e: mc.configure(scrollregion=mc.bbox("all")))
        mc.create_window((0, 0), window=sf, anchor="nw"); mc.configure(yscrollcommand=sb.set)
        mc.pack(side="left", fill="both", expand=True, padx=20, pady=10); sb.pack(side="right", fill="y")
        mc.bind_all("<MouseWheel>", lambda e: mc.yview_scroll(int(-1 * (e.delta / 120)), "units"))
        # Remove the global mouse-wheel binding when the window closes (otherwise it errors afterwards)
        self.analytics_win.bind("<Destroy>", lambda e: self.window.unbind_all("<MouseWheel>") if e.widget is self.analytics_win else None)
        self._draw_all_charts(sf, data)

    def _fetch_analytics_data(self):
        """
        Query the DB for all analytics data in a single connection.
        Returns a dict or None on error.
        """
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor(); d = {}
            c.execute("SELECT COUNT(*) FROM students"); d['total'] = c.fetchone()[0]
            if d['total'] == 0: messagebox.showwarning("No Data", "No students!"); c.close(); conn.close(); return None
            c.execute("SELECT Department, COUNT(*) FROM students WHERE Department IS NOT NULL GROUP BY Department ORDER BY COUNT(*) DESC"); d['departments'] = c.fetchall()
            c.execute("SELECT COALESCE(NULLIF(Gender,''),'Not Specified'), COUNT(*) FROM students GROUP BY 1 ORDER BY COUNT(*) DESC"); d['genders'] = c.fetchall()
            c.execute("SELECT COALESCE(NULLIF(BloodGroup,''),'Not Specified'), COUNT(*) FROM students GROUP BY 1 ORDER BY COUNT(*) DESC"); d['blood_groups'] = c.fetchall()
            c.execute("SELECT Department, COUNT(*) c FROM students WHERE Department IS NOT NULL GROUP BY Department ORDER BY c DESC LIMIT 1"); r = c.fetchone(); d['top_dept'] = r if r else ("N/A", 0)
            c.execute("SELECT COUNT(DISTINCT Department) FROM students WHERE Department IS NOT NULL"); d['dept_count'] = c.fetchone()[0]
            c.execute("SELECT COUNT(*) FROM students WHERE Gender='Male'"); d['male_count'] = c.fetchone()[0]
            c.execute("SELECT COUNT(*) FROM students WHERE Gender='Female'"); d['female_count'] = c.fetchone()[0]
            c.close(); conn.close(); return d
        except Exception as e: messagebox.showerror("Error", str(e)); return None

    def _create_analytics_stat_cards(self, d):
        """Build the row of summary stat cards at the top of the analytics window."""
        cf = Frame(self.analytics_win, bg=COLORS['bg_primary']); cf.pack(fill=X, padx=20, pady=(10, 5))
        for t, v, a, b in [("Total", str(d['total']), COLORS['accent_primary'], '#dbeafe'), ("Depts", str(d['dept_count']), COLORS['accent_success'], '#d1fae5'), ("Top Dept", f"{d['top_dept'][0]}", COLORS['accent_warning'], '#fef3c7'), ("Male", str(d['male_count']), COLORS['accent_info'], '#cffafe'), ("Female", str(d['female_count']), '#ec4899', '#fce7f3')]:
            cd = Frame(cf, bg=b, highlightbackground=a, highlightthickness=2); cd.pack(side=LEFT, fill=X, expand=True, padx=8, ipady=12)
            Label(cd, text=t, font=("Segoe UI", 10, "bold"), bg=b, fg=COLORS['text_secondary']).pack(pady=(8, 2)); Label(cd, text=v, font=("Segoe UI", 20, "bold"), bg=b, fg=a).pack(pady=(0, 8))

    def _draw_all_charts(self, ct, d):
        """Lay out all four charts in a 2×2 grid inside two row frames."""
        plt.close('all')    # Free all existing figure objects
        for w in ct.winfo_children(): w.destroy()
        r1 = Frame(ct, bg=COLORS['bg_primary']); r1.pack(fill=BOTH, expand=True, pady=10)
        self._draw_dept_pie(r1, d)      # Department distribution pie chart
        self._draw_gender_bar(r1, d)    # Gender distribution bar chart
        r2 = Frame(ct, bg=COLORS['bg_primary']); r2.pack(fill=BOTH, expand=True, pady=10)
        self._draw_blood_bar(r2, d)     # Blood group horizontal bar chart
        self._draw_dept_bar(r2, d)      # Department comparison vertical bar chart

    def _draw_dept_pie(self, p, d):
        """Draw a pie chart of student distribution by department (top 7 + 'Others')."""
        cf = Frame(p, bg="white", highlightbackground=COLORS['border'], highlightthickness=1); cf.pack(side=LEFT, fill=BOTH, expand=True, padx=(0, 10))
        Label(cf, text="🏢 By Department", font=("Segoe UI", 14, "bold"), bg="white").pack(pady=(10, 0))
        if not d['departments']: Label(cf, text="No data", bg="white").pack(expand=True); return
        fig = Figure(figsize=(5, 3.5), dpi=100, facecolor='white'); ax = fig.add_subplot(111)
        labels = [x[0] for x in d['departments']]; sizes = [x[1] for x in d['departments']]
        # Collapse small slices into "Others" if more than 8 departments
        if len(labels) > 8: labels = labels[:7] + ["Others"]; sizes = sizes[:7] + [sum(sizes[7:])]
        ax.pie(sizes, labels=labels, autopct='%1.1f%%', colors=CHART_COLORS[:len(labels)], startangle=90, textprops={'fontsize': 8})
        fig.tight_layout(); FigureCanvasTkAgg(fig, cf).get_tk_widget().pack(fill=BOTH, expand=True, padx=10, pady=10)

    def _draw_gender_bar(self, p, d):
        """Draw a vertical bar chart of student counts per gender with percentage labels."""
        cf = Frame(p, bg="white", highlightbackground=COLORS['border'], highlightthickness=1); cf.pack(side=LEFT, fill=BOTH, expand=True, padx=(10, 0))
        Label(cf, text="⚧ Gender", font=("Segoe UI", 14, "bold"), bg="white").pack(pady=(10, 0))
        if not d['genders']: Label(cf, text="No data", bg="white").pack(expand=True); return
        fig = Figure(figsize=(5, 3.5), dpi=100, facecolor='white'); ax = fig.add_subplot(111)
        labels = [x[0] for x in d['genders']]; counts = [x[1] for x in d['genders']]
        gc = {'Male': '#3b82f6', 'Female': '#ec4899', 'Other': '#06b6d4', 'Not Specified': '#94a3b8'}
        bars = ax.bar(labels, counts, color=[gc.get(x, '#64748b') for x in labels], width=0.5)
        for b, cnt in zip(bars, counts): ax.text(b.get_x() + b.get_width() / 2., b.get_height() + 0.2, f'{cnt}\n({cnt/d["total"]*100:.1f}%)', ha='center', fontsize=9, fontweight='bold')
        ax.set_ylim(0, max(counts) * 1.35); ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
        fig.tight_layout(); FigureCanvasTkAgg(fig, cf).get_tk_widget().pack(fill=BOTH, expand=True, padx=10, pady=10)

    def _draw_blood_bar(self, p, d):
        """Draw a horizontal bar chart of blood group distribution, sorted by count (highest at top)."""
        cf = Frame(p, bg="white", highlightbackground=COLORS['border'], highlightthickness=1); cf.pack(side=LEFT, fill=BOTH, expand=True, padx=(0, 10))
        Label(cf, text="🩸 Blood Groups", font=("Segoe UI", 14, "bold"), bg="white").pack(pady=(10, 0))
        if not d['blood_groups']: Label(cf, text="No data", bg="white").pack(expand=True); return
        fig = Figure(figsize=(5, 3.5), dpi=100, facecolor='white'); ax = fig.add_subplot(111)
        labels = [x[0] for x in d['blood_groups']]; counts = [x[1] for x in d['blood_groups']]
        bcm = {'A+': '#ef4444', 'A-': '#f87171', 'B+': '#3b82f6', 'B-': '#60a5fa', 'AB+': '#8b5cf6', 'AB-': '#a78bfa', 'O+': '#10b981', 'O-': '#34d399', 'Not Specified': '#94a3b8'}
        bars = ax.barh(labels, counts, color=[bcm.get(x, '#64748b') for x in labels], height=0.5)
        for b, cnt in zip(bars, counts): ax.text(b.get_width() + 0.15, b.get_y() + b.get_height() / 2., f'{cnt} ({cnt/d["total"]*100:.1f}%)', ha='left', va='center', fontsize=9, fontweight='bold')
        ax.set_xlim(0, max(counts) * 1.45); ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
        ax.invert_yaxis(); fig.tight_layout(); FigureCanvasTkAgg(fig, cf).get_tk_widget().pack(fill=BOTH, expand=True, padx=10, pady=10)

    def _draw_dept_bar(self, p, d):
        """Draw a vertical bar chart comparing student counts across departments (top 10 max)."""
        cf = Frame(p, bg="white", highlightbackground=COLORS['border'], highlightthickness=1); cf.pack(side=LEFT, fill=BOTH, expand=True, padx=(10, 0))
        Label(cf, text="🏢 Dept Comparison", font=("Segoe UI", 14, "bold"), bg="white").pack(pady=(10, 0))
        if not d['departments']: Label(cf, text="No data", bg="white").pack(expand=True); return
        fig = Figure(figsize=(5, 3.5), dpi=100, facecolor='white'); ax = fig.add_subplot(111)
        dd = d['departments'][:10]   # Cap at top 10 departments for readability
        labels = [x[0] for x in dd]; counts = [x[1] for x in dd]
        bars = ax.bar(range(len(labels)), counts, color=CHART_COLORS[:len(labels)], width=0.6)
        for b, cnt in zip(bars, counts): ax.text(b.get_x() + b.get_width() / 2., b.get_height() + 0.15, str(cnt), ha='center', fontsize=10, fontweight='bold')
        ax.set_xticks(range(len(labels)))
        # Truncate long department names to avoid label overlap
        ax.set_xticklabels([x[:10]+'..' if len(x) > 12 else x for x in labels], rotation=30, ha='right', fontsize=8)
        ax.set_ylim(0, max(counts) * 1.25); ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
        fig.tight_layout(); FigureCanvasTkAgg(fig, cf).get_tk_widget().pack(fill=BOTH, expand=True, padx=10, pady=10)

    # ==================== CORE CRUD ====================

    def generate_student_id(self):
        """
        Auto-generate the next student ID by incrementing the numeric suffix
        of the last ID (e.g. STD009 → STD010). Falls back to 'STD001'.
        """
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); cursor = conn.cursor()
            cursor.execute("SELECT ID FROM students ORDER BY ID DESC LIMIT 1"); result = cursor.fetchone(); cursor.close(); conn.close()
            if result:
                last_id = str(result[0]); match = re.search(r'(\d+)$', last_id)
                if match:
                    num_str = match.group(1); prefix = last_id[:match.start()]
                    num = int(num_str) + 1
                    new_id = f"{prefix}{str(num).zfill(len(num_str))}"   # Preserve zero-padding
                else: new_id = f"{last_id}001"
            else: new_id = "STD001"
            self.add_id.delete(0, END); self.add_id.insert(0, new_id); messagebox.showinfo("Generated", f"Generated ID: {new_id}")
        except Exception as e: messagebox.showerror("Error", str(e))

    def validate_inputs(self, sid, name, dept, phone, email, check_dup=True):
        """
        Validate form inputs before inserting/updating a student.
        Returns a list of error message strings (empty = valid).
        """
        errs = []
        if not sid.strip(): errs.append("ID required!")
        if not name.strip(): errs.append("Name required!")
        if not dept.strip(): errs.append("Department required!")
        if email.strip() and not re.match(r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$', email): errs.append("Invalid email!")
        if phone.strip():
            pc = re.sub(r'[\s\-\(\)]', '', phone)   # Strip formatting characters
            if not (pc.isdigit() and len(pc) >= 10): errs.append("Phone needs 10+ digits!")
        if check_dup and sid.strip():
            try:
                conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
                c.execute("SELECT ID FROM students WHERE ID = %s", (sid,))
                if c.fetchone(): errs.append(f"ID '{sid}' already exists!")
                c.close(); conn.close()
            except: pass
        return errs

    def show_validation_error(self, errs):
        """Show a formatted error dialog listing all validation failures."""
        messagebox.showerror("❌ Error", "Please fix:\n• " + "\n• ".join(errs))

    def sort_treeview(self, col):
        """
        Sort the treeview by the clicked column heading (toggles asc/desc).
        Tries numeric sort first; falls back to case-insensitive string sort.
        """
        data = [(self.tree.set(c, col), c) for c in self.tree.get_children('')]
        try: data.sort(key=lambda x: float(x[0]) if x[0] else 0, reverse=self.sort_reverse)
        except ValueError: data.sort(key=lambda x: x[0].lower() if x[0] else '', reverse=self.sort_reverse)
        for i, (v, c) in enumerate(data): self.tree.move(c, '', i); self.tree.item(c, tags=('evenrow' if i % 2 == 0 else 'oddrow',))
        self.sort_reverse = not self.sort_reverse
        h = {"ID": "🆔 ID", "Name": "👤 Name", "Dept": "🏢 Dept", "Phone": "📱 Phone", "Email": "✉️ Email", "Gender": "⚧ Gender", "BloodGroup": "🩸 Blood"}
        for c in self.tree["columns"]: t = h.get(c, c); self.tree.heading(c, text=t + (" 🔽" if self.sort_reverse and c == col else " 🔼" if not self.sort_reverse and c == col else ""))

    def show_student_details(self, event=None):
        """
        Open a popup with full student details on double-click (view mode + edit mode).
        """
        sel = self.tree.selection()
        if not sel: return
        sid = self._tree_id(sel[0])
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("SELECT ID, Name, Department, Phone, Email, Address, Gender, BloodGroup FROM students WHERE ID = %s", (sid,)); fd = c.fetchone(); c.close(); conn.close()
        except Exception as e: messagebox.showerror("❌ DB Error", str(e)); return
        if not fd: return
        pop = Toplevel(self.window); pop.title(f"Student: {fd[1]}"); pop.geometry("580x720"); pop.configure(bg=COLORS['bg_primary']); pop.transient(self.window); pop.grab_set(); pop.resizable(False, False)
        pop.update_idletasks(); pop.geometry(f"+{(pop.winfo_screenwidth() // 2) - 290}+{(pop.winfo_screenheight() // 2) - 360}")
        # Blue header banner with avatar emoji and student name
        hdr = Frame(pop, bg=COLORS['accent_primary'], height=110); hdr.pack(fill=X); hdr.pack_propagate(False)
        Label(hdr, text="👤", font=("Segoe UI", 44), bg=COLORS['accent_primary'], fg="white").pack(pady=(10, 2))
        Label(hdr, text=fd[1], font=("Segoe UI", 18, "bold"), bg=COLORS['accent_primary'], fg="white").pack()
        ct = Frame(pop, bg=COLORS['bg_primary'], padx=25, pady=10); ct.pack(fill=BOTH, expand=True)
        # --- View mode frame ---
        view_frame = Frame(ct, bg=COLORS['bg_primary']); view_frame.pack(fill=BOTH, expand=True)
        for lbl, val in [("🆔 ID", str(fd[0])), ("🏢 Dept", fd[2] or "N/A"), ("📱 Phone", fd[3] or "N/A"), ("✉️ Email", fd[4] or "N/A"), ("⚧ Gender", fd[6] or "N/A"), ("🩸 Blood", fd[7] or "N/A"), ("🏠 Address", fd[5] or "N/A")]:
            r = Frame(view_frame, bg=COLORS['bg_primary']); r.pack(fill=X, pady=5)
            Label(r, text=lbl, font=("Segoe UI", 11, "bold"), bg=COLORS['bg_primary'], fg=COLORS['text_secondary'], width=13, anchor="w").pack(side=LEFT)
            Label(r, text=val, font=("Segoe UI", 11), bg=COLORS['bg_primary'], fg=COLORS['text_primary'], wraplength=320, justify=LEFT).pack(side=LEFT, padx=10)
        # --- Edit mode frame (hidden until user clicks Edit) ---
        edit_frame = Frame(ct, bg=COLORS['bg_primary']); edit_widgets = {}
        def build_edit_frame():
            """Dynamically build edit widgets pre-filled with current student data."""
            for w in edit_frame.winfo_children(): w.destroy()
            for lbl, key, val in [("🆔 Student ID", "id", fd[0]), ("👤 Full Name", "name", fd[1]), ("🏢 Department", "dept", fd[2] or ""), ("📱 Phone", "phone", fd[3] or ""), ("✉️ Email", "email", fd[4] or ""), ("🏠 Address", "address", fd[5] or "")]:
                r = Frame(edit_frame, bg=COLORS['bg_primary']); r.pack(fill=X, pady=4)
                Label(r, text=lbl, font=("Segoe UI", 10, "bold"), bg=COLORS['bg_primary'], fg=COLORS['text_secondary'], width=14, anchor="w").pack(side=LEFT)
                ent = Entry(r, font=("Segoe UI", 11), bg="white", fg=COLORS['text_primary'], relief="solid", bd=1, highlightthickness=1, highlightcolor=COLORS['accent_primary'])
                ent.insert(0, str(val)); ent.pack(side=LEFT, fill=X, expand=True, ipady=5, padx=(5, 0)); edit_widgets[key] = ent
            # Gender combobox
            rg = Frame(edit_frame, bg=COLORS['bg_primary']); rg.pack(fill=X, pady=4)
            Label(rg, text="⚧ Gender", font=("Segoe UI", 10, "bold"), bg=COLORS['bg_primary'], fg=COLORS['text_secondary'], width=14, anchor="w").pack(side=LEFT)
            cb_gender = ttk.Combobox(rg, font=("Segoe UI", 11), state="readonly", values=["", "Male", "Female", "Other"])
            cb_gender.set(fd[6] if fd[6] else ""); cb_gender.pack(side=LEFT, fill=X, expand=True, ipady=4, padx=(5, 0)); edit_widgets['gender'] = cb_gender
            # Blood group combobox
            rb = Frame(edit_frame, bg=COLORS['bg_primary']); rb.pack(fill=X, pady=4)
            Label(rb, text="🩸 Blood Group", font=("Segoe UI", 10, "bold"), bg=COLORS['bg_primary'], fg=COLORS['text_secondary'], width=14, anchor="w").pack(side=LEFT)
            cb_blood = ttk.Combobox(rb, font=("Segoe UI", 11), state="readonly", values=["", "A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"])
            cb_blood.set(fd[7] if fd[7] else ""); cb_blood.pack(side=LEFT, fill=X, expand=True, ipady=4, padx=(5, 0)); edit_widgets['blood'] = cb_blood
        def switch_to_edit():
            """Switch from view mode to edit mode."""
            view_frame.pack_forget(); build_edit_frame(); edit_frame.pack(fill=BOTH, expand=True)
            btn_edit.config(text="👁 View Mode", command=switch_to_view, bg=COLORS['text_muted'], activebackground='#475569')
            btn_save.pack(side=LEFT, fill=X, expand=True, padx=(0, 8))
        def switch_to_view():
            """Switch back from edit mode to view mode."""
            edit_frame.pack_forget(); view_frame.pack(fill=BOTH, expand=True)
            btn_edit.config(text="✏️ Edit", command=switch_to_edit, bg=COLORS['accent_info'], activebackground='#0891b2'); btn_save.pack_forget()
        def save_from_popup():
            """
            Validate and save changes made in edit mode.
            Allows changing the student ID; if changed, checks for duplicates.
            """
            new_id = edit_widgets['id'].get().strip(); name = edit_widgets['name'].get().strip(); dept = edit_widgets['dept'].get().strip()
            phone = edit_widgets['phone'].get().strip(); email = edit_widgets['email'].get().strip(); address = edit_widgets['address'].get().strip()
            gender = edit_widgets['gender'].get(); blood = edit_widgets['blood'].get()
            old_id = str(fd[0]); check_dup = (new_id != old_id)   # Only check dup if ID actually changed
            errs = self.validate_inputs(new_id, name, dept, phone, email, check_dup=check_dup)
            if errs: return self.show_validation_error(errs)
            try:
                conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); cur = conn.cursor()
                cur.execute("UPDATE students SET ID=%s, Name=%s, Department=%s, Phone=%s, Email=%s, Address=%s, Gender=%s, BloodGroup=%s WHERE ID=%s", (new_id, name, dept, phone, email, address, gender, blood, old_id))
                conn.commit(); cur.close(); conn.close(); messagebox.showinfo("✅ Saved", f"Student updated!\nID: {new_id}"); self.connect_database(); pop.destroy()
            except mysql.connector.Error as e: messagebox.showerror("❌ DB Error", str(e))
        # Bottom action buttons
        bf = Frame(ct, bg=COLORS['bg_primary']); bf.pack(fill=X, pady=(12, 8))
        btn_save = Button(bf, text="💾 Save Changes", font=("Segoe UI", 12, "bold"), bg=COLORS['accent_success'], fg="white", relief="flat", command=save_from_popup, cursor="hand2", height=2, activebackground='#059669')
        btn_edit = Button(bf, text="✏️ Edit", font=("Segoe UI", 12, "bold"), bg=COLORS['accent_info'], fg="white", relief="flat", command=switch_to_edit, cursor="hand2", height=2, activebackground='#0891b2')
        btn_edit.pack(side=LEFT, fill=X, expand=True, padx=(0, 8))
        Button(bf, text="❌ Close", font=("Segoe UI", 12, "bold"), bg=COLORS['text_muted'], fg="white", relief="flat", command=pop.destroy, cursor="hand2", height=2, activebackground='#475569').pack(side=LEFT, fill=X, expand=True)

    def toggle_theme(self):
        """
        Switch between light and dark mode by replacing the global COLORS dict
        and calling _refresh_colors() to apply changes to all major containers.
        """
        global COLORS
        self.dark_mode = not self.dark_mode
        if self.dark_mode: COLORS = DARK_COLORS.copy(); self.theme_btn.config(text="☀️")
        else: COLORS = {'bg_primary': '#f8fafc', 'bg_secondary': '#ffffff', 'bg_card': '#f1f5f9', 'accent_primary': '#3b82f6', 'accent_success': '#10b981', 'accent_warning': '#f59e0b', 'accent_danger': '#ef4444', 'accent_info': '#06b6d4', 'text_primary': '#1e293b', 'text_secondary': '#475569', 'text_muted': '#64748b', 'border': '#e2e8f0'}; self.theme_btn.config(text="🌙")
        self._refresh_colors()

    def _refresh_colors(self):
        """
        Re-apply COLORS to top-level containers after a theme switch.
        Note: Deep widget refresh would require recursion; only major frames are updated here.
        """
        self.window.configure(bg=COLORS['bg_primary']); self.header.config(bg=COLORS['bg_secondary']); self.main_container.config(bg=COLORS['bg_primary'])
        self.left_panel.config(bg=COLORS['bg_card']); self.right_panel.config(bg=COLORS['bg_secondary'])
        style = ttk.Style(); style.configure("Left.TNotebook", background=COLORS['bg_card'])
        style.configure("Left.TNotebook.Tab", background=COLORS['bg_secondary'], foreground=COLORS['text_muted'])
        style.map("Left.TNotebook.Tab", background=[('selected', COLORS['accent_primary'])], foreground=[('selected', 'white')])
        for tab in [self.tab_ai, self.tab_add, self.tab_search, self.tab_update, self.tab_delete]: tab.config(bg=COLORS['bg_card'])

    def connect_database(self):
        """
        Load all students from the DB into the treeview.
        Also refreshes stat cards and filter options.
        """
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("SELECT ID, Name, Department, Phone, Email, Gender, BloodGroup FROM students ORDER BY ID"); rows = c.fetchall()
            for i in self.tree.get_children(): self.tree.delete(i)
            for i, r in enumerate(rows): self.tree.insert("", END, values=r, tags=('evenrow' if i % 2 == 0 else 'oddrow',))
            c.close(); conn.close(); self.update_stat_cards(); self.load_filter_options()
        except mysql.connector.Error as e: messagebox.showerror("❌ DB Error", str(e))

    def update_datetime(self):
        """
        Update the header clock and date labels every second.
        """
        self.time_label.config(text=f"🕐 {time.strftime('%H:%M:%S')}")
        self.date_label.config(text=f"📅 {time.strftime('%d %B %Y')}")
        self.window.after(1000, self.update_datetime)

    def add_student(self):
        """
        Read all Add form fields, validate them, then INSERT a new student.
        1. Hard validation (validate_inputs) blocks on real errors.
        2. AI soft-warnings (ai_validate_student_data) can be accepted/declined.
        3. AI duplicate detection (ai_check_duplicate_on_add) asks for confirmation.
        """
        vals = (self.add_id.get().strip(), self.add_name.get().strip(), self.add_dept.get().strip(),
                self.add_phone.get().strip(), self.add_email.get().strip(),
                self.add_address.get().strip(), self.add_gender.get(), self.add_blood_group.get())
        errs = self.validate_inputs(vals[0], vals[1], vals[2], vals[3], vals[4], check_dup=True)
        if errs: return self.show_validation_error(errs)

        # ═══ AI FEATURE: soft-validation warnings ═══
        ai_warnings = self.ai_validate_student_data({
            'name': vals[1], 'dept': vals[2], 'phone': vals[3], 'email': vals[4]
        })
        if ai_warnings:
            if not messagebox.askyesno("⚠️ AI Warnings",
                                       "The AI noticed a few things worth checking:\n\n"
                                       + "\n".join(ai_warnings)
                                       + "\n\nContinue anyway?"):
                return

        # ═══ AI FEATURE: duplicate detection ═══
        dup_matches = self.ai_check_duplicate_on_add({
            'name': vals[1], 'phone': vals[3], 'email': vals[4], 'dept': vals[2]
        })
        if dup_matches:
            match_info = "\n".join(
                [f"• {m['student'].get('ID', '')} — {m['student'].get('Name', '')} "
                 f"({', '.join(m['reasons'])})"
                 for m in dup_matches[:3]])
            if not messagebox.askyesno(
                    "⚠️ Possible Duplicate",
                    f"Found {len(dup_matches)} similar student(s):\n\n"
                    f"{match_info}\n\nAdd anyway?"):
                return

        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("INSERT INTO students (ID, Name, Department, Phone, Email, Address, Gender, BloodGroup) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)", vals)
            conn.commit(); messagebox.showinfo("✅ Success", f"Added!\nID: {vals[0]}\nName: {vals[1]}"); c.close(); conn.close(); self.connect_database(); self._clear_add_fields()
        except mysql.connector.Error as e: messagebox.showerror("❌ Error", str(e))

    def _clear_add_fields(self):
        """Clear all fields in the Add New Student form after a successful insert."""
        for a in ['add_id', 'add_name', 'add_dept', 'add_phone', 'add_email', 'add_address']: getattr(self, a).delete(0, END)
        self.add_gender.set(""); self.add_blood_group.set("")

    def delete_student(self):
        """
        Delete all currently selected student rows from the DB (and their attendance).
        Shows a confirmation dialog before deletion.
        """
        sel = self.tree.selection()
        if not sel: return messagebox.showwarning("⚠️", "Select student(s)!")
        cnt = len(sel); sids = [self._tree_id(i) for i in sel]
        if not messagebox.askyesno("🗑️ Confirm", f"Delete {cnt} student(s)?"): return
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            for sid in sids:
                c.execute("DELETE FROM attendance WHERE student_id=%s", (sid,))   # Clean up attendance first
                c.execute("DELETE FROM students WHERE ID=%s", (sid,))
            conn.commit(); c.close(); conn.close(); self.connect_database(); messagebox.showinfo("✅", f"Deleted {cnt}.")
        except Exception as e: messagebox.showerror("❌", str(e))

    def search_student(self):
        """
        Search all student fields for the typed term using LIKE %term%.
        Calling with an empty search term reloads all students.
        """
        term = self.search_entry.get().strip().lower()
        if not term: return self.connect_database()
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            sql = ("SELECT ID, Name, Department, Phone, Email, Gender, BloodGroup FROM students "
                   "WHERE LOWER(ID) LIKE %s OR LOWER(Name) LIKE %s OR LOWER(Department) LIKE %s "
                   "OR LOWER(Phone) LIKE %s OR LOWER(Email) LIKE %s OR LOWER(Address) LIKE %s "
                   "OR LOWER(Gender) LIKE %s OR LOWER(BloodGroup) LIKE %s")
            st = f"%{term}%"; c.execute(sql, (st,) * 8); rows = c.fetchall()
            c.execute("SELECT COUNT(*) FROM students"); total = c.fetchone()[0]
            for i in self.tree.get_children(): self.tree.delete(i)
            for i, r in enumerate(rows): self.tree.insert("", END, values=r, tags=('evenrow' if i % 2 == 0 else 'oddrow',))
            c.close(); conn.close()
            self.row_count_label.config(text=f"🔍 Found: {len(rows)} / {total}", fg=COLORS['accent_warning'])
            if not rows: messagebox.showinfo("Result", f"No match for '{term}'")
        except Exception as e: messagebox.showerror("Error", str(e))

    def update_student(self):
        """
        Load the selected student's data into the Update tab form fields.
        Stores the original ID so save_update() can handle ID changes.
        """
        sel = self.tree.selection()
        if not sel: return messagebox.showwarning("⚠️", "Select a student first!")
        sid = self._tree_id(sel[0]); self.update_original_id = sid
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("SELECT ID, Name, Department, Phone, Email, Address, Gender, BloodGroup FROM students WHERE ID=%s", (sid,)); fd = c.fetchone(); c.close(); conn.close()
            if not fd: return messagebox.showerror("Error", "Not found")
            for w, v in [(self.update_id, fd[0]), (self.update_name, fd[1]), (self.update_dept, fd[2]),
                         (self.update_phone, fd[3]), (self.update_email, fd[4]), (self.update_address, fd[5])]:
                w.delete(0, END); w.insert(0, v if v else "")
            self.update_gender.set(fd[6] if fd[6] else ""); self.update_blood_group.set(fd[7] if fd[7] else "")
            messagebox.showinfo("📥 Loaded", "Data loaded. Edit and click SAVE.")
        except Exception as e: messagebox.showerror("Error", str(e))

    def save_update(self):
        """
        Validate and persist changes from the Update tab to the DB.
        """
        old_id = self.update_original_id; new_id = self.update_id.get().strip()
        if old_id is None: return messagebox.showwarning("Warning", "Load a student first (select a row → LOAD DATA)!")
        if not new_id: return messagebox.showwarning("Warning", "ID is required!")
        name, dept, phone, email = self.update_name.get().strip(), self.update_dept.get().strip(), self.update_phone.get().strip(), self.update_email.get().strip()
        address, gender, bg = self.update_address.get().strip(), self.update_gender.get(), self.update_blood_group.get()
        check_dup = (new_id != str(old_id))   # Only check for duplicate ID if it was changed
        errs = self.validate_inputs(new_id, name, dept, phone, email, check_dup=check_dup)
        if errs: return self.show_validation_error(errs)
        try:
            conn = mysql.connector.connect(host="localhost", user="root", password="", database="student_db"); c = conn.cursor()
            c.execute("UPDATE students SET ID=%s, Name=%s, Department=%s, Phone=%s, Email=%s, Address=%s, Gender=%s, BloodGroup=%s WHERE ID=%s",
                      (new_id, name, dept, phone, email, address, gender, bg, old_id))
            conn.commit(); messagebox.showinfo("✅ Success", f"Updated!\nOld ID: {old_id}\nNew ID: {new_id}"); c.close(); conn.close(); self.connect_database(); self._clear_update_fields()
        except mysql.connector.Error as e: messagebox.showerror("❌ Error", str(e))

    def _clear_update_fields(self):
        """Clear all Update tab fields and reset the stored original ID."""
        for a in ['update_id', 'update_name', 'update_dept', 'update_phone', 'update_email', 'update_address']: getattr(self, a).delete(0, END)
        self.update_gender.set(""); self.update_blood_group.set(""); self.update_original_id = None

    def exit_app(self):
        """Confirm with the user before destroying the main window and quitting."""
        if messagebox.askyesno("🚪 Exit", "Exit?"): self.window.quit(); self.window.destroy()

    def on_tree_mousewheel(self, event):
        """
        Handle mouse-wheel scrolling over the student treeview.
        Returns "break" to stop the event from propagating to the canvas scrollbars.
        """
        self.tree.yview_scroll(int(-1 * (event.delta / 120)), "units"); return "break"

    def run(self):
        """Start the Tkinter main event loop."""
        self.window.mainloop()


def setup_database():
    """
    Ensure the MySQL database and tables exist before launching the app.
    Creates: database student_db, table students (adds missing columns via ALTER),
    table attendance (UNIQUE on student_id + date).
    """
    try:
        conn = mysql.connector.connect(host="localhost", user="root", password="")
        c = conn.cursor()
        c.execute("CREATE DATABASE IF NOT EXISTS student_db")
        c.execute("USE student_db")
        # Core students table
        c.execute("""CREATE TABLE IF NOT EXISTS students (
            ID VARCHAR(50) PRIMARY KEY,
            Name VARCHAR(100) NOT NULL,
            Department VARCHAR(100) NOT NULL,
            Phone VARCHAR(20),
            Email VARCHAR(100)
        )""")
        # Add optional columns if they don't exist yet (idempotent migration)
        for sql in ["ALTER TABLE students ADD COLUMN Address TEXT",
                    "ALTER TABLE students ADD COLUMN Gender VARCHAR(20)",
                    "ALTER TABLE students ADD COLUMN BloodGroup VARCHAR(10)"]:
            try: c.execute(sql)
            except mysql.connector.Error: pass   # Column already exists — skip silently
        # Attendance table with UNIQUE key to prevent duplicate records per student per day
        c.execute("""CREATE TABLE IF NOT EXISTS attendance (
            id INT AUTO_INCREMENT PRIMARY KEY,
            student_id VARCHAR(50) NOT NULL,
            date DATE NOT NULL,
            status ENUM('Present','Absent','Late','Excused') NOT NULL,
            marked_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            UNIQUE KEY unique_attendance (student_id, date)
        )""")
        conn.commit(); c.close(); conn.close(); print("✅ DB Ready!")
    except Exception as e: print(f"❌ DB Error: {e}")


if __name__ == "__main__":
    setup_database()          # Initialize DB schema before launching UI
    app = StudentManagementSystem()
    app.run()
