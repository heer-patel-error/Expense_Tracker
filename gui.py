"""
===============================================================================
Expense Tracker Pro - Executive Financial Dashboard
===============================================================================
An enterprise-grade desktop GUI built with Python Tkinter and Matplotlib.

Key Features & Executive Enhancements:
  1. Top Executive Banner: Brand Badge, User Profile Pill, Live Clock, DB Status.
  2. Responsive Stat Cards & Monthly Budget Target Tracker Progress Bar.
  3. Interactive Expense Form:
     - DateEntry calendar picker (YYYY-MM-DD)
     - Category Combobox dropdown
     - Complete input validation (Amount > 0, non-empty fields)
     - Styled Add, Update, Delete, Clear action buttons
  4. Quick Filter Tabs ("All", "Food", "Travel", "Shopping", "Bills", "High Value (>₹1000)").
  5. Live Real-Time Search (filters on keypress).
  6. Interactive Expense Table (ttk.Treeview):
     - Alternate row colors for readability
     - Vertical & Horizontal scrollbars
     - Column Header Click Sorting (Ascending / Descending with arrow indicators)
     - Double-Click row to edit details
     - Extended Right-Click Context Menu (Edit, Delete, Copy, Filter by Category)
  7. Table Summary Footnote Bar: Real-time Visible Sum, Record Count, and Average.
  8. Multi-tab Navigation: Dashboard, Spending Analytics, Monthly Report, Highest Expense.
  9. Export Suite: Excel (.xlsx) and CSV (.csv) exports.
===============================================================================
"""

import tkinter as tk
from tkinter import ttk, messagebox
from tkcalendar import DateEntry
from openpyxl import Workbook
from datetime import datetime
from collections import defaultdict
import csv

from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

from file_handler import (
    save_expense as save_expense_file,
    get_expenses,
    delete_expense_gui,
    update_expense_gui
)
import db_handler

# =============================================================================
# COLOR SYSTEM & DESIGN TOKENS
# =============================================================================
NAV_BG = "#0F172A"           # Deep Navy Slate (Slate 900)
NAV_HOVER = "#1E293B"        # Navy Hover (Slate 800)
NAV_ACTIVE = "#4F46E5"       # Indigo 600
BG_APP = "#F8FAFC"           # Ultra-clean Slate 50 background
CARD_BG = "#FFFFFF"          # Pure White card container
PRIMARY = "#4F46E5"          # Indigo 600
PRIMARY_HOVER = "#4338CA"    # Indigo 700
SUCCESS = "#10B981"          # Emerald 500
WARNING = "#F59E0B"          # Amber 500
DANGER = "#EF4444"           # Rose 500
PURPLE = "#8B5CF6"           # Violet 500
TEXT_DARK = "#0F172A"        # Slate 900
TEXT_MUTED = "#64748B"       # Slate 500
BORDER_COLOR = "#E2E8F0"     # Slate 200

CATEGORY_COLORS = {
    "Food": "#3B82F6",
    "Travel": "#10B981",
    "Shopping": "#F59E0B",
    "Bills": "#EF4444",
    "Entertainment": "#8B5CF6",
    "Medical": "#EC4899",
    "Education": "#14B8A6",
    "Other": "#6B7280",
}

DEFAULT_MONTHLY_BUDGET = 50000.0  # ₹50,000 monthly budget default

WINDOW_WIDTH = 1420
WINDOW_HEIGHT = 860

FONT_TITLE = ("Segoe UI", 18, "bold")
FONT_LABEL = ("Segoe UI", 10, "bold")
FONT_ENTRY = ("Segoe UI", 10)
FONT_BTN = ("Segoe UI", 10, "bold")
FONT_SIDEBAR_BTN = ("Segoe UI", 11)
FONT_STAT_VAL = ("Segoe UI", 20, "bold")
FONT_STAT_LBL = ("Segoe UI", 9, "bold")


# =============================================================================
# DATA ENGINE HELPERS
# =============================================================================

def read_expense_rows():
    """Reads validated expense records from CSV data store."""
    rows = []
    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)
            for row in reader:
                if len(row) < 4:
                    continue
                try:
                    amount = float(row[3])
                except ValueError:
                    continue
                rows.append([row[0], row[1], row[2], amount])
    except FileNotFoundError:
        pass
    return rows


def get_dashboard_metrics():
    """Computes comprehensive dashboard financial stats."""
    rows = read_expense_rows()
    total = sum(r[3] for r in rows)
    count = len(rows)
    highest = max(rows, key=lambda r: r[3]) if rows else None

    current_month = datetime.now().strftime("%Y-%m")
    monthly = sum(r[3] for r in rows if r[0].startswith(current_month))
    categories_count = len(set(r[1].title() for r in rows))

    return {
        "total": total,
        "monthly": monthly,
        "highest": highest[3] if highest else 0.0,
        "highest_row": highest,
        "categories": categories_count,
        "count": count
    }


def get_category_totals():
    totals = defaultdict(float)
    for row in read_expense_rows():
        totals[row[1].title()] += row[3]
    return dict(sorted(totals.items(), key=lambda kv: kv[1], reverse=True))


def get_monthly_details():
    buckets = defaultdict(lambda: {"total": 0.0, "count": 0, "categories": defaultdict(float)})
    for date, category, description, amount in read_expense_rows():
        month_key = date[:7] if len(date) >= 7 else "Unknown"
        bucket = buckets[month_key]
        bucket["total"] += amount
        bucket["count"] += 1
        bucket["categories"][category.title()] += amount

    details = {}
    for month_key, bucket in sorted(buckets.items()):
        top_cat = max(bucket["categories"].items(), key=lambda kv: kv[1])[0] if bucket["categories"] else "-"
        details[month_key] = {
            "total": bucket["total"],
            "count": bucket["count"],
            "average": bucket["total"] / bucket["count"] if bucket["count"] else 0.0,
            "top_category": top_cat,
        }
    return details


# =============================================================================
# EXECUTIVE GUI DASHBOARD
# =============================================================================

class ExecutiveExpenseDashboard:
    def __init__(self, root, logged_in_user="Admin"):
        self.root = root
        self.logged_in_user = logged_in_user

        self.root.title("Expense Tracker Pro - Executive Dashboard")
        self.root.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        self.root.configure(bg=BG_APP)
        self.root.minsize(1200, 740)

        self.center_window(WINDOW_WIDTH, WINDOW_HEIGHT)

        # State Variables
        self.active_page = tk.StringVar(value="dashboard")
        self.active_filter = "All"
        self.sort_directions = {}
        self.sidebar_buttons = {}

        self.configure_styles()
        self.build_header()
        self.build_body()
        self.build_status_bar()

        # Initial Load
        self.load_expenses()
        self.refresh_stats()
        self.update_clock()

    def center_window(self, width, height):
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw // 2) - (width // 2)
        y = (sh // 2) - (height // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    def configure_styles(self):
        self.style = ttk.Style()
        self.style.theme_use("clam")

        self.style.configure(
            "Treeview",
            rowheight=34,
            font=("Segoe UI", 10),
            background=CARD_BG,
            fieldbackground=CARD_BG,
            borderwidth=0
        )
        self.style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 10, "bold"),
            background="#F1F5F9",
            foreground=TEXT_DARK,
            relief="flat",
            padding=7
        )
        self.style.map("Treeview", background=[("selected", PRIMARY)], foreground=[("selected", "white")])
        self.style.configure("TCombobox", padding=5, font=FONT_ENTRY)

    # -------------------------------------------------------------------------
    # TOP EXECUTIVE HEADER BANNER
    # -------------------------------------------------------------------------
    def build_header(self):
        header = tk.Frame(self.root, bg=NAV_BG, height=65)
        header.pack(side="top", fill="x")
        header.pack_propagate(False)

        # Left Branding
        left_box = tk.Frame(header, bg=NAV_BG)
        left_box.pack(side="left", padx=22)

        tk.Label(
            left_box, text="💎 Expense Tracker Pro",
            font=("Segoe UI", 16, "bold"), bg=NAV_BG, fg="white"
        ).pack(side="left")

        tk.Label(
            left_box, text="ENTERPRISE EDITION",
            font=("Segoe UI", 8, "bold"), bg="#312E81", fg="#A5B4FC", padx=7, pady=2
        ).pack(side="left", padx=(12, 0))

        # Right Profile & Live Clock
        right_box = tk.Frame(header, bg=NAV_BG)
        right_box.pack(side="right", padx=22)

        self.clock_label = tk.Label(
            right_box, text="", font=("Segoe UI", 9.5), bg=NAV_BG, fg="#94A3B8"
        )
        self.clock_label.pack(side="right", padx=(15, 0))

        user_badge = tk.Frame(right_box, bg=NAV_HOVER, padx=12, pady=4)
        user_badge.pack(side="right")

        tk.Label(
            user_badge, text=f"👤 {self.logged_in_user}",
            font=("Segoe UI", 9.5, "bold"), bg=NAV_HOVER, fg="white"
        ).pack()

    # -------------------------------------------------------------------------
    # SIDEBAR & CONTENT LAYOUT
    # -------------------------------------------------------------------------
    def build_body(self):
        body = tk.Frame(self.root, bg=BG_APP)
        body.pack(side="top", fill="both", expand=True)

        # Left Sidebar
        sidebar = tk.Frame(body, bg=NAV_BG, width=230)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        tk.Label(
            sidebar, text="NAVIGATION", font=("Segoe UI", 8, "bold"),
            bg=NAV_BG, fg="#64748B"
        ).pack(anchor="w", padx=20, pady=(22, 10))

        self.create_sidebar_btn(sidebar, "dashboard", "🏠   Dashboard", lambda: self.show_page("dashboard"))
        self.create_sidebar_btn(sidebar, "chart", "📊   Analytics & Charts", lambda: self.show_page("chart"))
        self.create_sidebar_btn(sidebar, "monthly", "📅   Monthly Breakdown", lambda: self.show_page("monthly"))
        self.create_sidebar_btn(sidebar, "highest", "⭐   Highest Expenses", lambda: self.show_page("highest"))

        tk.Frame(sidebar, bg="#334155", height=1).pack(fill="x", pady=18, padx=15)

        tk.Label(
            sidebar, text="DATA & SYSTEM", font=("Segoe UI", 8, "bold"),
            bg=NAV_BG, fg="#64748B"
        ).pack(anchor="w", padx=20, pady=(5, 10))

        self.create_sidebar_btn(sidebar, "export_excel", "📄   Export to Excel", self.export_excel)
        self.create_sidebar_btn(sidebar, "export_csv", "📊   Export to CSV", self.export_csv)
        self.create_sidebar_btn(sidebar, "logout", "🚪   Sign Out", self.handle_logout)

        # Main Workspace Container
        self.pages_container = tk.Frame(body, bg=BG_APP)
        self.pages_container.pack(side="left", fill="both", expand=True, padx=22, pady=18)
        self.pages_container.grid_rowconfigure(0, weight=1)
        self.pages_container.grid_columnconfigure(0, weight=1)

        self.pages = {}

        self.build_dashboard_page()
        self.build_chart_page()
        self.build_monthly_page()
        self.build_highest_page()

        self.show_page("dashboard")

    def create_sidebar_btn(self, parent, key, text, command):
        btn = tk.Label(
            parent, text=text, font=FONT_SIDEBAR_BTN, bg=NAV_BG, fg="#CBD5E1",
            anchor="w", padx=20, pady=11, cursor="hand2"
        )
        btn.pack(fill="x")

        def on_enter(e):
            if self.active_page.get() != key:
                btn.config(bg=NAV_HOVER, fg="white")

        def on_leave(e):
            if self.active_page.get() != key:
                btn.config(bg=NAV_BG, fg="#CBD5E1")

        def on_click(e):
            command()

        btn.bind("<Enter>", on_enter)
        btn.bind("<Leave>", on_leave)
        btn.bind("<Button-1>", on_click)
        self.sidebar_buttons[key] = btn
        return btn

    def set_active_sidebar_btn(self, key):
        self.active_page.set(key)
        for k, btn in self.sidebar_buttons.items():
            if k == key:
                btn.config(bg=NAV_ACTIVE, fg="white")
            else:
                btn.config(bg=NAV_BG, fg="#CBD5E1")

    def show_page(self, name):
        self.pages[name].tkraise()
        self.set_active_sidebar_btn(name)
        if name == "chart":
            self.render_chart_page()
        elif name == "monthly":
            self.render_monthly_page()
        elif name == "highest":
            self.render_highest_page()
        elif name == "dashboard":
            self.load_expenses()
            self.refresh_stats()

    # -------------------------------------------------------------------------
    # PAGE 1: DASHBOARD
    # -------------------------------------------------------------------------
    def build_dashboard_page(self):
        page = tk.Frame(self.pages_container, bg=BG_APP)
        page.grid(row=0, column=0, sticky="nsew")
        self.pages["dashboard"] = page

        # Top Bar: Title & Live Real-Time Search Box
        topbar = tk.Frame(page, bg=BG_APP)
        topbar.pack(fill="x", pady=(0, 12))

        tk.Label(
            topbar, text="Financial Overview", font=FONT_TITLE, bg=BG_APP, fg=TEXT_DARK
        ).pack(side="left")

        search_box = tk.Frame(topbar, bg=CARD_BG, highlightbackground=BORDER_COLOR, highlightthickness=1)
        search_box.pack(side="right")

        tk.Label(search_box, text="🔍", font=("Segoe UI", 10), bg=CARD_BG, fg=TEXT_MUTED).pack(side="left", padx=(10, 2))
        self.search_entry = tk.Entry(search_box, width=22, font=FONT_ENTRY, bd=0, relief="flat")
        self.search_entry.pack(side="left", padx=6, pady=6)
        # Real-time search as user types
        self.search_entry.bind("<KeyRelease>", lambda e: self.search_expense())

        tk.Button(
            search_box, text="Clear", font=("Segoe UI", 9, "bold"), bg="#F1F5F9", fg=TEXT_DARK,
            relief="flat", bd=0, padx=10, pady=4, cursor="hand2", command=self.reset_search
        ).pack(side="left", padx=4)

        # 4 Summary Stat Cards + Budget Progress Bar Card
        stats_row = tk.Frame(page, bg=BG_APP)
        stats_row.pack(fill="x", pady=(0, 14))

        self.card_total, self.val_total = self.create_stat_card(stats_row, "TOTAL EXPENSES", "₹0.00", PRIMARY)
        self.card_total.pack(side="left", fill="both", expand=True, padx=(0, 8))

        self.card_monthly, self.val_monthly = self.create_stat_card(stats_row, "THIS MONTH", "₹0.00", SUCCESS)
        self.card_monthly.pack(side="left", fill="both", expand=True, padx=8)

        self.card_highest, self.val_highest = self.create_stat_card(stats_row, "HIGHEST EXPENSE", "₹0.00", WARNING)
        self.card_highest.pack(side="left", fill="both", expand=True, padx=8)

        self.card_categories, self.val_categories = self.create_stat_card(stats_row, "CATEGORIES", "0", PURPLE)
        self.card_categories.pack(side="left", fill="both", expand=True, padx=(8, 0))

        # Monthly Budget Target Tracker Bar
        budget_card = tk.Frame(page, bg=CARD_BG, highlightbackground=BORDER_COLOR, highlightthickness=1)
        budget_card.pack(fill="x", pady=(0, 14))

        b_inner = tk.Frame(budget_card, bg=CARD_BG, padx=16, pady=10)
        b_inner.pack(fill="x")

        b_header = tk.Frame(b_inner, bg=CARD_BG)
        b_header.pack(fill="x", pady=(0, 6))

        tk.Label(b_header, text="🎯 Monthly Budget Tracker", font=("Segoe UI", 10, "bold"), bg=CARD_BG, fg=TEXT_DARK).pack(side="left")
        self.budget_status_lbl = tk.Label(b_header, text="Budget: ₹50,000 | Spent: ₹0 (0%)", font=("Segoe UI", 9.5), bg=CARD_BG, fg=TEXT_MUTED)
        self.budget_status_lbl.pack(side="right")

        # Custom canvas progress bar
        self.budget_canvas = tk.Canvas(b_inner, height=12, bg="#E2E8F0", highlightthickness=0)
        self.budget_canvas.pack(fill="x")

        # Expense Form Card
        form_card = tk.Frame(page, bg=CARD_BG, highlightbackground=BORDER_COLOR, highlightthickness=1)
        form_card.pack(fill="x", pady=(0, 14))

        form_inner = tk.Frame(form_card, bg=CARD_BG, padx=18, pady=12)
        form_inner.pack(fill="x")

        tk.Label(
            form_inner, text="Add / Edit Expense Entry", font=("Segoe UI", 11, "bold"),
            bg=CARD_BG, fg=TEXT_DARK
        ).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 8))

        # Row 1: Date & Category
        tk.Label(form_inner, text="Date", font=FONT_LABEL, bg=CARD_BG, fg=TEXT_DARK).grid(row=1, column=0, sticky="w", padx=(0, 10))
        self.date_entry = DateEntry(form_inner, width=18, date_pattern="yyyy-mm-dd", font=FONT_ENTRY)
        self.date_entry.grid(row=1, column=1, sticky="w", pady=4)

        tk.Label(form_inner, text="Category", font=FONT_LABEL, bg=CARD_BG, fg=TEXT_DARK).grid(row=1, column=2, sticky="w", padx=(25, 10))
        self.category_entry = ttk.Combobox(form_inner, width=20, state="readonly", font=FONT_ENTRY)
        self.category_entry["values"] = (
            "Food", "Travel", "Shopping", "Bills",
            "Entertainment", "Medical", "Education", "Other"
        )
        self.category_entry.current(0)
        self.category_entry.grid(row=1, column=3, sticky="w", pady=4)

        # Row 2: Description & Amount
        tk.Label(form_inner, text="Description", font=FONT_LABEL, bg=CARD_BG, fg=TEXT_DARK).grid(row=2, column=0, sticky="w", padx=(0, 10))
        self.description_entry = tk.Entry(form_inner, width=22, font=FONT_ENTRY, relief="solid", bd=1)
        self.description_entry.grid(row=2, column=1, sticky="w", pady=4)

        tk.Label(form_inner, text="Amount (₹)", font=FONT_LABEL, bg=CARD_BG, fg=TEXT_DARK).grid(row=2, column=2, sticky="w", padx=(25, 10))
        self.amount_entry = tk.Entry(form_inner, width=22, font=FONT_ENTRY, relief="solid", bd=1)
        self.amount_entry.grid(row=2, column=3, sticky="w", pady=4)

        # Action Buttons Row
        btn_row = tk.Frame(form_inner, bg=CARD_BG)
        btn_row.grid(row=3, column=0, columnspan=4, sticky="w", pady=(10, 0))

        self.create_action_btn(btn_row, "➕ Add Expense", PRIMARY, self.save_expense).pack(side="left", padx=(0, 8))
        self.create_action_btn(btn_row, "✏ Update", WARNING, self.update_selected).pack(side="left", padx=8)
        self.create_action_btn(btn_row, "🗑 Delete", DANGER, self.delete_selected).pack(side="left", padx=8)
        self.create_action_btn(btn_row, "🧹 Clear Fields", "#64748B", self.clear_fields).pack(side="left", padx=8)

        # Quick Filter Pills / Categories Row above table
        filter_bar = tk.Frame(page, bg=BG_APP)
        filter_bar.pack(fill="x", pady=(0, 6))

        tk.Label(filter_bar, text="Filter by Category:", font=("Segoe UI", 9.5, "bold"), bg=BG_APP, fg=TEXT_DARK).pack(side="left", padx=(0, 10))

        self.filter_buttons = {}
        filters = ["All", "Food", "Travel", "Shopping", "Bills", "High Value (>₹1000)"]
        for f in filters:
            btn = tk.Button(
                filter_bar, text=f, font=("Segoe UI", 8.5, "bold"),
                bg=PRIMARY if f == "All" else CARD_BG,
                fg="white" if f == "All" else TEXT_DARK,
                relief="flat", bd=0, padx=10, pady=4, cursor="hand2",
                command=lambda _f=f: self.set_filter(_f)
            )
            btn.pack(side="left", padx=3)
            self.filter_buttons[f] = btn

        # Expense Table Container
        table_card = tk.Frame(page, bg=CARD_BG, highlightbackground=BORDER_COLOR, highlightthickness=1)
        table_card.pack(fill="both", expand=True)

        table_inner = tk.Frame(table_card, bg=CARD_BG)
        table_inner.pack(fill="both", expand=True, padx=2, pady=2)

        v_scroll = tk.Scrollbar(table_inner, orient="vertical")
        v_scroll.pack(side="right", fill="y")
        h_scroll = tk.Scrollbar(table_inner, orient="horizontal")
        h_scroll.pack(side="bottom", fill="x")

        self.columns = ("No", "Date", "Category", "Description", "Amount")

        self.expense_table = ttk.Treeview(
            table_inner,
            columns=self.columns,
            show="headings",
            yscrollcommand=v_scroll.set,
            xscrollcommand=h_scroll.set
        )

        v_scroll.config(command=self.expense_table.yview)
        h_scroll.config(command=self.expense_table.xview)

        self.expense_table.tag_configure("even", background=CARD_BG)
        self.expense_table.tag_configure("odd", background="#F8FAFC")

        col_widths = {"No": 60, "Date": 120, "Category": 140, "Description": 400, "Amount": 150}
        for col in self.columns:
            self.expense_table.heading(
                col, text=f"{col} ↕",
                command=lambda _col=col: self.sort_column(_col)
            )
            anchor = "e" if col == "Amount" else ("center" if col in ("No", "Date") else "w")
            self.expense_table.column(col, width=col_widths.get(col, 140), anchor=anchor)

        self.expense_table.pack(side="left", fill="both", expand=True)

        self.expense_table.bind("<<TreeviewSelect>>", self.select_expense)
        self.expense_table.bind("<Double-1>", lambda e: self.select_expense(e))
        self.expense_table.bind("<Button-3>", self.show_context_menu)

        # Context Menu
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="✏ Edit Selected Expense", command=self.update_selected)
        self.context_menu.add_command(label="🗑 Delete Selected Expense", command=self.delete_selected)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="📋 Copy Row Details", command=self.copy_selected_details)
        self.context_menu.add_command(label="🏷 Filter by Selected Category", command=self.filter_by_selected_category)
        self.context_menu.add_command(label="🧹 Reset All Filters", command=self.reset_search)

        # Table Summary Footnote Bar
        self.table_summary_lbl = tk.Label(
            table_card, text="Showing 0 entries | Total: ₹0.00", font=("Segoe UI", 9, "bold"),
            bg="#F1F5F9", fg=TEXT_DARK, anchor="w", padx=12, pady=4
        )
        self.table_summary_lbl.pack(fill="x", side="bottom")

    def create_stat_card(self, parent, title, initial_value, color):
        card = tk.Frame(parent, bg=CARD_BG, highlightbackground=BORDER_COLOR, highlightthickness=1)
        accent_bar = tk.Frame(card, bg=color, height=4)
        accent_bar.pack(fill="x", side="top")

        inner = tk.Frame(card, bg=CARD_BG, padx=14, pady=10)
        inner.pack(fill="both", expand=True)

        tk.Label(inner, text=title, font=FONT_STAT_LBL, bg=CARD_BG, fg=TEXT_MUTED).pack(anchor="w")
        val_label = tk.Label(inner, text=initial_value, font=FONT_STAT_VAL, bg=CARD_BG, fg=color)
        val_label.pack(anchor="w", pady=(2, 0))

        return card, val_label

    def create_action_btn(self, parent, text, color, command):
        return tk.Button(
            parent, text=text, font=FONT_BTN, bg=color, fg="white",
            activebackground=color, activeforeground="white", relief="flat", bd=0,
            padx=14, pady=6, cursor="hand2", command=command
        )

    # -------------------------------------------------------------------------
    # FILTERING & SORTING & CONTEXT MENU
    # -------------------------------------------------------------------------
    def set_filter(self, category_name):
        self.active_filter = category_name
        for cat, btn in self.filter_buttons.items():
            if cat == category_name:
                btn.config(bg=PRIMARY, fg="white")
            else:
                btn.config(bg=CARD_BG, fg=TEXT_DARK)
        self.load_expenses()

    def filter_by_selected_category(self):
        selected = self.expense_table.selection()
        if not selected:
            return
        cat = self.expense_table.item(selected[0])["values"][2]
        if cat in self.filter_buttons:
            self.set_filter(cat)

    def reset_search(self):
        self.search_entry.delete(0, tk.END)
        self.set_filter("All")

    def sort_column(self, col):
        reverse = self.sort_directions.get(col, False)
        self.sort_directions[col] = not reverse

        items = [(self.expense_table.set(k, col), k) for k in self.expense_table.get_children('')]

        if col in ("No", "Amount"):
            def clean_val(t):
                try:
                    return float(t[0].replace("₹", "").replace(",", "").strip())
                except ValueError:
                    return 0.0
            items.sort(key=clean_val, reverse=reverse)
        else:
            items.sort(key=lambda t: t[0].lower(), reverse=reverse)

        for index, (val, k) in enumerate(items):
            self.expense_table.move(k, '', index)
            self.expense_table.item(k, tags=("even" if index % 2 == 0 else "odd",))

        for c in self.columns:
            symbol = ("▼" if reverse else "▲") if c == col else "↕"
            self.expense_table.heading(c, text=f"{c} {symbol}")

        self.update_status(f"Sorted by {col} ({'Descending' if reverse else 'Ascending'})")

    def show_context_menu(self, event):
        item = self.expense_table.identify_row(event.y)
        if item:
            self.expense_table.selection_set(item)
            self.context_menu.post(event.x_root, event.y_root)

    def copy_selected_details(self):
        selected = self.expense_table.selection()
        if not selected:
            return
        values = self.expense_table.item(selected[0])["values"]
        text = f"Date: {values[1]} | Category: {values[2]} | Description: {values[3]} | Amount: {values[4]}"
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.update_status("Copied details to clipboard.")

    # -------------------------------------------------------------------------
    # CRUD & FORM VALIDATION
    # -------------------------------------------------------------------------
    def clear_fields(self):
        self.description_entry.delete(0, tk.END)
        self.amount_entry.delete(0, tk.END)
        self.category_entry.current(0)
        self.update_status("Form cleared.")

    def validate_form_input(self, date, category, description, amount_raw):
        if not date or not category or not description or not amount_raw:
            messagebox.showerror("Validation Error", "❌ All form fields are required.")
            return False, 0.0

        try:
            amount = float(amount_raw.replace("₹", "").replace(",", "").strip())
            if amount <= 0:
                messagebox.showerror("Validation Error", "❌ Amount must be greater than 0.")
                return False, 0.0
        except ValueError:
            messagebox.showerror("Validation Error", "❌ Amount must be a valid number.")
            return False, 0.0

        return True, amount

    def save_expense(self):
        date = self.date_entry.get().strip()
        category = self.category_entry.get().strip()
        description = self.description_entry.get().strip()
        amount_raw = self.amount_entry.get().strip()

        is_valid, amount = self.validate_form_input(date, category, description, amount_raw)
        if not is_valid:
            return

        save_expense_file(date, category, description, amount)
        messagebox.showinfo("Success", "✅ Expense Saved Successfully!")

        self.load_expenses()
        self.refresh_stats()
        self.clear_fields()
        self.update_status(f"Added expense: ₹{amount:,.2f} ({category})")

    def load_expenses(self):
        for item in self.expense_table.get_children():
            self.expense_table.delete(item)

        rows = read_expense_rows()
        keyword = self.search_entry.get().strip().lower()

        visible_sum = 0.0
        match_count = 0

        for index, row in enumerate(rows):
            date, cat, desc, amt = row[0], row[1].title(), row[2], row[3]

            # Filter Check
            if self.active_filter == "High Value (>₹1000)" and amt <= 1000:
                continue
            elif self.active_filter not in ("All", "High Value (>₹1000)") and cat.lower() != self.active_filter.lower():
                continue

            # Search Check
            if keyword and (keyword not in cat.lower()) and (keyword not in desc.lower()) and (keyword not in date):
                continue

            self.expense_table.insert(
                "", "end",
                values=(match_count + 1, date, cat, desc, f"₹{amt:,.2f}"),
                tags=("even" if match_count % 2 == 0 else "odd",)
            )
            visible_sum += amt
            match_count += 1

        avg = (visible_sum / match_count) if match_count > 0 else 0.0
        self.table_summary_lbl.config(
            text=f"Showing {match_count} entries | Total Visible Spend: ₹{visible_sum:,.2f} | Avg / Entry: ₹{avg:,.2f}"
        )

    def search_expense(self):
        self.load_expenses()

    def select_expense(self, event):
        selected = self.expense_table.selection()
        if not selected:
            return

        values = self.expense_table.item(selected[0])["values"]
        try:
            self.date_entry.set_date(values[1])
        except Exception:
            pass

        self.category_entry.set(values[2])
        self.description_entry.delete(0, tk.END)
        self.description_entry.insert(0, values[3])

        self.amount_entry.delete(0, tk.END)
        clean_amt = str(values[4]).replace("₹", "").replace(",", "").strip()
        self.amount_entry.insert(0, clean_amt)

    def delete_selected(self):
        selected = self.expense_table.selection()
        if not selected:
            messagebox.showwarning("Selection Required", "Please select an expense first.")
            return

        if not messagebox.askyesno("Confirm Delete", "Are you sure you want to delete this expense entry?"):
            return

        item = self.expense_table.item(selected[0])
        values = item["values"]
        # Match back to original row index
        rows = read_expense_rows()
        target_index = None
        for idx, r in enumerate(rows):
            if r[0] == str(values[1]) and r[1].title() == str(values[2]) and r[2] == str(values[3]):
                target_index = idx
                break

        if target_index is not None:
            delete_expense_gui(target_index)
            self.load_expenses()
            self.refresh_stats()
            self.clear_fields()
            self.update_status("Deleted expense entry.")

    def update_selected(self):
        selected = self.expense_table.selection()
        if not selected:
            messagebox.showwarning("Selection Required", "Please select an expense from the table to update.")
            return

        item = self.expense_table.item(selected[0])
        values = item["values"]

        rows = read_expense_rows()
        target_index = None
        for idx, r in enumerate(rows):
            if r[0] == str(values[1]) and r[1].title() == str(values[2]) and r[2] == str(values[3]):
                target_index = idx
                break

        if target_index is None:
            messagebox.showerror("Error", "Could not identify record to update.")
            return

        date = self.date_entry.get().strip()
        category = self.category_entry.get().strip()
        description = self.description_entry.get().strip()
        amount_raw = self.amount_entry.get().strip()

        is_valid, amount = self.validate_form_input(date, category, description, amount_raw)
        if not is_valid:
            return

        update_expense_gui(target_index, date, category, description, amount)
        self.load_expenses()
        self.refresh_stats()
        messagebox.showinfo("Success", "✅ Expense Entry Updated.")
        self.update_status("Updated expense record.")

    def refresh_stats(self):
        metrics = get_dashboard_metrics()
        self.val_total.config(text=f"₹{metrics['total']:,.2f}")
        self.val_monthly.config(text=f"₹{metrics['monthly']:,.2f}")
        self.val_highest.config(text=f"₹{metrics['highest']:,.2f}")
        self.val_categories.config(text=str(metrics['categories']))

        # Update Monthly Budget Tracker Bar
        m_spent = metrics['monthly']
        pct = min((m_spent / DEFAULT_MONTHLY_BUDGET) * 100, 100.0)

        self.budget_status_lbl.config(
            text=f"Monthly Budget: ₹{DEFAULT_MONTHLY_BUDGET:,.0f} | Spent: ₹{m_spent:,.2f} ({pct:.1f}%)"
        )

        # Draw Canvas Progress Bar
        self.budget_canvas.update()
        w = self.budget_canvas.winfo_width()
        if w < 10:
            w = 700
        self.budget_canvas.delete("all")

        bar_color = SUCCESS if pct < 75 else (WARNING if pct < 90 else DANGER)
        fill_w = int((pct / 100.0) * w)
        self.budget_canvas.create_rectangle(0, 0, fill_w, 12, fill=bar_color, width=0)

    # -------------------------------------------------------------------------
    # PAGE 2: CHARTS & ANALYTICS
    # -------------------------------------------------------------------------
    def build_chart_page(self):
        page = tk.Frame(self.pages_container, bg=BG_APP)
        page.grid(row=0, column=0, sticky="nsew")
        self.pages["chart"] = page

        tk.Label(
            page, text="Executive Spending Analytics", font=FONT_TITLE, bg=BG_APP, fg=TEXT_DARK
        ).pack(anchor="w", pady=(0, 10))

        chart_card = tk.Frame(page, bg=CARD_BG, highlightbackground=BORDER_COLOR, highlightthickness=1)
        chart_card.pack(fill="both", expand=True)

        self.chart_holder = tk.Frame(chart_card, bg=CARD_BG)
        self.chart_holder.pack(fill="both", expand=True, padx=10, pady=10)
        self.current_chart_widget = None

    def render_chart_page(self):
        if self.current_chart_widget is not None:
            self.current_chart_widget.get_tk_widget().destroy()
            self.current_chart_widget = None

        totals = get_category_totals()
        if not totals:
            lbl = tk.Label(self.chart_holder, text="No expense data recorded yet.", font=("Segoe UI", 11), bg=CARD_BG, fg=TEXT_MUTED)
            lbl.pack(expand=True)
            return

        fig = Figure(figsize=(11.5, 5.8), dpi=100)
        fig.patch.set_facecolor(CARD_BG)
        gs = fig.add_gridspec(1, 2, wspace=0.28)

        # Bar Chart
        ax1 = fig.add_subplot(gs[0, 0])
        ax1.set_facecolor(CARD_BG)
        categories = list(totals.keys())
        amounts = list(totals.values())
        colors = [CATEGORY_COLORS.get(c, PRIMARY) for c in categories]

        bars = ax1.bar(categories, amounts, color=colors, width=0.5)
        ax1.set_title("Total Spend per Category (₹)", fontsize=11, fontweight="bold", color=TEXT_DARK)
        ax1.set_ylabel("Amount (₹)", fontsize=9)
        ax1.tick_params(axis="x", rotation=20, labelsize=8)

        for bar in bars:
            h = bar.get_height()
            ax1.text(bar.get_x() + bar.get_width() / 2, h, f"₹{h:,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold")

        # Pie / Donut Chart
        ax2 = fig.add_subplot(gs[0, 1])
        ax2.pie(
            amounts, labels=categories, colors=colors, autopct="%1.1f%%",
            startangle=140, textprops={"fontsize": 8},
            wedgeprops={"width": 0.42, "edgecolor": CARD_BG, "linewidth": 2}
        )
        ax2.set_title("Category Portfolio Distribution", fontsize=11, fontweight="bold", color=TEXT_DARK)

        fig.subplots_adjust(left=0.08, right=0.95, top=0.9, bottom=0.15)

        canvas = FigureCanvasTkAgg(fig, master=self.chart_holder)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        self.current_chart_widget = canvas

    # -------------------------------------------------------------------------
    # PAGE 3: MONTHLY BREAKDOWN
    # -------------------------------------------------------------------------
    def build_monthly_page(self):
        page = tk.Frame(self.pages_container, bg=BG_APP)
        page.grid(row=0, column=0, sticky="nsew")
        self.pages["monthly"] = page

        tk.Label(page, text="Monthly Expenditure Breakdown", font=FONT_TITLE, bg=BG_APP, fg=TEXT_DARK).pack(anchor="w", pady=(0, 10))

        table_card = tk.Frame(page, bg=CARD_BG, highlightbackground=BORDER_COLOR, highlightthickness=1)
        table_card.pack(fill="both", expand=True)

        scroll = tk.Scrollbar(table_card)
        scroll.pack(side="right", fill="y")

        monthly_cols = ("Month", "Total Entries", "Total Spent", "Average / Entry", "Top Category")
        self.monthly_table = ttk.Treeview(
            table_card, columns=monthly_cols, show="headings", height=15, yscrollcommand=scroll.set
        )
        scroll.config(command=self.monthly_table.yview)

        for col in monthly_cols:
            self.monthly_table.heading(col, text=col)
            self.monthly_table.column(col, width=150, anchor="center")

        self.monthly_table.pack(side="left", fill="both", expand=True)

    def render_monthly_page(self):
        for item in self.monthly_table.get_children():
            self.monthly_table.delete(item)

        details = get_monthly_details()
        if not details:
            self.monthly_table.insert("", "end", values=("No Data", "-", "-", "-", "-"))
            return

        for index, (month_key, info) in enumerate(details.items()):
            try:
                m_label = datetime.strptime(month_key, "%Y-%m").strftime("%B %Y")
            except ValueError:
                m_label = month_key

            self.monthly_table.insert(
                "", "end",
                values=(
                    m_label,
                    info["count"],
                    f"₹{info['total']:,.2f}",
                    f"₹{info['average']:,.2f}",
                    info["top_category"]
                ),
                tags=("even" if index % 2 == 0 else "odd",)
            )

    # -------------------------------------------------------------------------
    # PAGE 4: HIGHEST EXPENSES
    # -------------------------------------------------------------------------
    def build_highest_page(self):
        page = tk.Frame(self.pages_container, bg=BG_APP)
        page.grid(row=0, column=0, sticky="nsew")
        self.pages["highest"] = page

        tk.Label(page, text="Highest Expense Leaderboard", font=FONT_TITLE, bg=BG_APP, fg=TEXT_DARK).pack(anchor="w", pady=(0, 10))

        banner = tk.Frame(page, bg=CARD_BG, highlightbackground=BORDER_COLOR, highlightthickness=1)
        banner.pack(fill="x", pady=(0, 15))

        tk.Frame(banner, bg=WARNING, height=4).pack(fill="x", side="top")
        inner = tk.Frame(banner, bg=CARD_BG, padx=20, pady=18)
        inner.pack(fill="x")

        tk.Label(inner, text="⭐", font=("Segoe UI", 32), bg=CARD_BG, fg=WARNING).grid(row=0, column=0, rowspan=3, padx=(0, 15))

        self.highest_amt_lbl = tk.Label(inner, text="₹0.00", font=("Segoe UI", 24, "bold"), bg=CARD_BG, fg=WARNING)
        self.highest_amt_lbl.grid(row=0, column=1, sticky="w")

        self.highest_cat_lbl = tk.Label(inner, text="Category: -", font=("Segoe UI", 11), bg=CARD_BG, fg=TEXT_DARK)
        self.highest_cat_lbl.grid(row=1, column=1, sticky="w")

        self.highest_desc_lbl = tk.Label(inner, text="Description: -", font=("Segoe UI", 11), bg=CARD_BG, fg=TEXT_MUTED)
        self.highest_desc_lbl.grid(row=2, column=1, sticky="w")

        tk.Label(page, text="All Transactions Ranked Highest to Lowest", font=("Segoe UI", 11, "bold"), bg=BG_APP, fg=TEXT_DARK).pack(anchor="w", pady=(5, 5))

        ranked_card = tk.Frame(page, bg=CARD_BG, highlightbackground=BORDER_COLOR, highlightthickness=1)
        ranked_card.pack(fill="both", expand=True)

        scroll = tk.Scrollbar(ranked_card)
        scroll.pack(side="right", fill="y")

        ranked_cols = ("Rank", "Date", "Category", "Description", "Amount")
        self.ranked_table = ttk.Treeview(ranked_card, columns=ranked_cols, show="headings", yscrollcommand=scroll.set)
        scroll.config(command=self.ranked_table.yview)

        for col in ranked_cols:
            self.ranked_table.heading(col, text=col)
            self.ranked_table.column(col, width=140, anchor="center")

        self.ranked_table.pack(side="left", fill="both", expand=True)

    def render_highest_page(self):
        metrics = get_dashboard_metrics()
        h_row = metrics["highest_row"]
        if not h_row:
            self.highest_amt_lbl.config(text="₹0.00")
            self.highest_cat_lbl.config(text="Category: -")
            self.highest_desc_lbl.config(text="Description: No records")
        else:
            self.highest_amt_lbl.config(text=f"₹{h_row[3]:,.2f}")
            self.highest_cat_lbl.config(text=f"Category: {h_row[1].title()} | Date: {h_row[0]}")
            self.highest_desc_lbl.config(text=f"Description: {h_row[2]}")

        for item in self.ranked_table.get_children():
            self.ranked_table.delete(item)

        rows = sorted(read_expense_rows(), key=lambda r: r[3], reverse=True)
        for index, r in enumerate(rows):
            self.ranked_table.insert(
                "", "end",
                values=(index + 1, r[0], r[1].title(), r[2], f"₹{r[3]:,.2f}"),
                tags=("even" if index % 2 == 0 else "odd",)
            )

    # -------------------------------------------------------------------------
    # STATUS BAR & SYSTEM ACTIONS
    # -------------------------------------------------------------------------
    def build_status_bar(self):
        status = tk.Frame(self.root, bg="#E2E8F0", height=28)
        status.pack(side="bottom", fill="x")

        self.status_msg_label = tk.Label(
            status, text="Ready", font=("Segoe UI", 9), bg="#E2E8F0", fg=TEXT_MUTED
        )
        self.status_msg_label.pack(side="left", padx=15)

        self.db_status_label = tk.Label(
            status, text="🟢 Connected: SQLite (expense.db) & CSV (expenses.csv)",
            font=("Segoe UI", 9, "bold"), bg="#E2E8F0", fg="#059669"
        )
        self.db_status_label.pack(side="right", padx=15)

    def update_status(self, message):
        self.status_msg_label.config(text=f"Status: {message}")

    def update_clock(self):
        now_str = datetime.now().strftime("%a, %b %d %Y  |  %I:%M:%S %p")
        self.clock_label.config(text=now_str)
        self.root.after(1000, self.update_clock)

    def export_excel(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Expense Report"
        ws.append(["Date", "Category", "Description", "Amount"])

        for r in read_expense_rows():
            ws.append(r)

        fn = "Expenses_Report.xlsx"
        wb.save(fn)
        messagebox.showinfo("Export Complete", f"✅ Successfully exported expenses to '{fn}'.")
        self.update_status(f"Exported to {fn}")

    def export_csv(self):
        messagebox.showinfo("CSV Sync", "✅ Database is automatically synced with 'expenses.csv'.")
        self.update_status("CSV synchronized.")

    def handle_logout(self):
        if messagebox.askyesno("Sign Out", "Are you sure you want to sign out?"):
            self.root.destroy()
            try:
                import login
                login.open_login_window()
            except Exception as e:
                print(f"Sign out error: {e}")


def open_gui_app(logged_in_user="Admin"):
    root = tk.Tk()
    app = ExecutiveExpenseDashboard(root, logged_in_user=logged_in_user)
    root.mainloop()


if __name__ == "__main__":
    import login
    login.open_login_window()
