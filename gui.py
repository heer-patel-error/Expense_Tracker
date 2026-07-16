import tkinter as tk
from tkcalendar import DateEntry
from openpyxl import Workbook
from tkinter import messagebox, ttk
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

# ==================================================
# Theme
# ==================================================

SIDEBAR = "#1E2A38"
SIDEBAR_HOVER = "#28374A"
SIDEBAR_ACTIVE = "#3B4C63"
ACCENT = "#3B82F6"
SUCCESS = "#10B981"
WARNING = "#F59E0B"
DANGER = "#EF4444"
PURPLE = "#8B5CF6"
BACKGROUND = "#F1F4F9"
CARD = "#FFFFFF"
TEXT = "#1F2937"
MUTED = "#6B7280"
BORDER = "#E5E7EB"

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

WINDOW_WIDTH = 1360
WINDOW_HEIGHT = 800

TITLE_FONT = ("Segoe UI", 20, "bold")
SUBTITLE_FONT = ("Segoe UI", 10)
LABEL_FONT = ("Segoe UI", 10, "bold")
ENTRY_FONT = ("Segoe UI", 10)
BUTTON_FONT = ("Segoe UI", 10, "bold")
SIDEBAR_BTN_FONT = ("Segoe UI", 11)
STAT_VALUE_FONT = ("Segoe UI", 20, "bold")
STAT_LABEL_FONT = ("Segoe UI", 10)


# ==================================================
# Data helpers
# ==================================================

def read_expense_rows():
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


def get_total_and_count():
    rows = read_expense_rows()
    total = sum(r[3] for r in rows)
    return total, len(rows)


def get_highest_row():
    rows = read_expense_rows()
    if not rows:
        return None
    return max(rows, key=lambda r: r[3])


def get_category_totals():
    totals = defaultdict(float)
    for row in read_expense_rows():
        totals[row[1].title()] += row[3]
    return dict(sorted(totals.items(), key=lambda kv: kv[1], reverse=True))


def get_monthly_totals():
    totals = defaultdict(float)
    counts = defaultdict(int)
    for row in read_expense_rows():
        month_key = row[0][:7] if len(row[0]) >= 7 else "Unknown"
        totals[month_key] += row[3]
        counts[month_key] += 1
    return dict(sorted(totals.items())), counts


def get_monthly_details():
    """Per-month total, entry count, average, and top category, sorted chronologically."""
    buckets = defaultdict(lambda: {"total": 0.0, "count": 0, "categories": defaultdict(float)})

    for date, category, description, amount in read_expense_rows():
        month_key = date[:7] if len(date) >= 7 else "Unknown"
        bucket = buckets[month_key]
        bucket["total"] += amount
        bucket["count"] += 1
        bucket["categories"][category.title()] += amount

    details = {}
    for month_key, bucket in sorted(buckets.items()):
        top_category = max(bucket["categories"].items(), key=lambda kv: kv[1])[0] if bucket["categories"] else "-"
        details[month_key] = {
            "total": bucket["total"],
            "count": bucket["count"],
            "average": bucket["total"] / bucket["count"] if bucket["count"] else 0.0,
            "top_category": top_category,
        }
    return details


def refresh_stats():
    total, count = get_total_and_count()
    highest = get_highest_row()

    total_value_label.config(text=f"₹{total:,.2f}")
    count_value_label.config(text=str(count))
    highest_value_label.config(
        text=f"₹{highest[3]:,.2f}" if highest else "₹0.00"
    )


# ==================================================
# Actions
# ==================================================

def clear_fields():
    date_entry.delete(0, tk.END)
    description_entry.delete(0, tk.END)
    amount_entry.delete(0, tk.END)
    category_entry.current(0)


def export_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Expenses"
    ws.append(["Date", "Category", "Description", "Amount"])

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)
            for row in reader:
                if len(row) < 4:
                    continue
                ws.append(row)

        wb.save("Expenses_Report.xlsx")
        messagebox.showinfo("Success", "✅ Report exported to Expenses_Report.xlsx")

    except FileNotFoundError:
        messagebox.showerror("Error", "No Expense File Found!")


def save_expense():
    date = date_entry.get().strip()
    category = category_entry.get().strip()
    description = description_entry.get().strip()
    amount = amount_entry.get().strip()

    if date == "" or category == "" or description == "" or amount == "":
        messagebox.showerror("Error", "Please fill all fields!")
        return

    try:
        amount = float(amount)
    except ValueError:
        messagebox.showerror("Error", "Amount must be a valid number!")
        return

    save_expense_file(date, category, description, amount)
    messagebox.showinfo("Success", "Expense Added Successfully!")

    load_expenses()
    refresh_stats()
    clear_fields()


def load_expenses():
    for item in expense_table.get_children():
        expense_table.delete(item)

    data = get_expenses()

    for index, row in enumerate(data):
        if len(row) < 4:
            continue
        if row[3].strip() == "":
            continue
        try:
            amount = float(row[3])
        except ValueError:
            continue

        expense_table.insert(
            "",
            "end",
            values=(
                index + 1,
                row[0],
                row[1].title(),
                row[2],
                f"₹{amount:,.2f}"
            ),
            tags=("even",) if index % 2 == 0 else ("odd",)
        )


def search_expense():
    category = search_entry.get().strip().lower()

    for item in expense_table.get_children():
        expense_table.delete(item)

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)
            count = 1
            for row in reader:
                if len(row) < 4:
                    continue
                if category in row[1].lower():
                    expense_table.insert(
                        "",
                        "end",
                        values=(count, row[0], row[1], row[2], row[3]),
                        tags=("even",) if count % 2 == 0 else ("odd",)
                    )
                    count += 1
    except FileNotFoundError:
        pass


def select_expense(event):
    selected = expense_table.selection()
    if not selected:
        return

    values = expense_table.item(selected[0])["values"]

    date_entry.delete(0, tk.END)
    date_entry.insert(0, values[1])

    category_entry.set(values[2])

    description_entry.delete(0, tk.END)
    description_entry.insert(0, values[3])

    amount_entry.delete(0, tk.END)
    amount_entry.insert(0, values[4])


def delete_selected():
    selected = expense_table.selection()
    if not selected:
        messagebox.showwarning("Selection Required", "Please select an expense first.")
        return

    item = expense_table.item(selected)
    values = item["values"]
    expense_number = values[0] - 1

    delete_expense_gui(expense_number)
    load_expenses()
    refresh_stats()


def update_selected():
    selected = expense_table.selection()
    if not selected:
        messagebox.showwarning("Warning", "Please select an expense.")
        return

    item = expense_table.item(selected[0])
    values = item["values"]
    expense_index = int(values[0]) - 1

    amount = amount_entry.get().replace("₹", "").replace(",", "")

    update_expense_gui(
        expense_index,
        date_entry.get(),
        category_entry.get(),
        description_entry.get(),
        amount
    )

    load_expenses()
    refresh_stats()
    messagebox.showinfo("Success", "✅ Expense Updated Successfully.")


# ==================================================
# Reusable widget builders
# ==================================================

sidebar_buttons = {}


def create_sidebar_button(parent, key, text, command):
    btn = tk.Label(
        parent,
        text=text,
        font=SIDEBAR_BTN_FONT,
        bg=SIDEBAR,
        fg="#D1D9E6",
        anchor="w",
        padx=24,
        pady=12,
        cursor="hand2"
    )
    btn.pack(fill="x")

    def on_enter(e):
        if active_page.get() != key:
            btn.config(bg=SIDEBAR_HOVER, fg="white")

    def on_leave(e):
        if active_page.get() != key:
            btn.config(bg=SIDEBAR, fg="#D1D9E6")

    def on_click(e):
        command()

    btn.bind("<Enter>", on_enter)
    btn.bind("<Leave>", on_leave)
    btn.bind("<Button-1>", on_click)

    sidebar_buttons[key] = btn
    return btn


def set_active_sidebar_button(key):
    active_page.set(key)
    for k, btn in sidebar_buttons.items():
        if k == key:
            btn.config(bg=SIDEBAR_ACTIVE, fg="white")
        else:
            btn.config(bg=SIDEBAR, fg="#D1D9E6")


def create_action_button(parent, text, color, command):
    btn = tk.Button(
        parent,
        text=text,
        font=BUTTON_FONT,
        bg=color,
        fg="white",
        activebackground=color,
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=18,
        pady=9,
        cursor="hand2",
        command=command
    )
    return btn


def create_stat_card(parent, title, initial_value, color):
    card = tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1)

    accent_bar = tk.Frame(card, bg=color, height=4)
    accent_bar.pack(fill="x", side="top")

    inner = tk.Frame(card, bg=CARD)
    inner.pack(fill="both", expand=True, padx=18, pady=14)

    tk.Label(inner, text=title, font=STAT_LABEL_FONT, bg=CARD, fg=MUTED).pack(anchor="w")

    value_label = tk.Label(inner, text=initial_value, font=STAT_VALUE_FONT, bg=CARD, fg=color)
    value_label.pack(anchor="w", pady=(4, 0))

    return card, value_label


def create_field(parent, row, label_text, widget):
    tk.Label(
        parent, text=label_text, font=LABEL_FONT, bg=CARD, fg=TEXT
    ).grid(row=row, column=0, padx=(0, 14), pady=10, sticky="w")
    widget.grid(row=row, column=1, pady=10, sticky="ew")


def page_header(parent, title, subtitle):
    header = tk.Frame(parent, bg=BACKGROUND)
    header.pack(fill="x", pady=(0, 16))

    tk.Label(header, text=title, font=TITLE_FONT, bg=BACKGROUND, fg=TEXT).pack(anchor="w")
    tk.Label(header, text=subtitle, font=SUBTITLE_FONT, bg=BACKGROUND, fg=MUTED).pack(anchor="w")

    return header


# ==================================================
# Root window
# ==================================================

root = tk.Tk()
root.title("Expense Tracker Pro")
root.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
root.configure(bg=BACKGROUND)
root.minsize(1200, 720)
root.resizable(True, True)

active_page = tk.StringVar(value="dashboard")

style = ttk.Style()
style.theme_use("clam")

style.configure(
    "Treeview",
    rowheight=32,
    font=("Segoe UI", 10),
    background=CARD,
    fieldbackground=CARD,
    borderwidth=0
)
style.configure(
    "Treeview.Heading",
    font=("Segoe UI", 10, "bold"),
    background="#EEF2F7",
    foreground=TEXT,
    relief="flat"
)
style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "white")])

style.configure("TCombobox", padding=6)

# ==================================================
# Sidebar
# ==================================================

sidebar = tk.Frame(root, bg=SIDEBAR, width=220)
sidebar.pack(side="left", fill="y")
sidebar.pack_propagate(False)

brand = tk.Frame(sidebar, bg=SIDEBAR)
brand.pack(fill="x", pady=(28, 10))

tk.Label(
    brand, text="💰 Expense Tracker", font=("Segoe UI", 15, "bold"),
    bg=SIDEBAR, fg="white"
).pack(anchor="w", padx=24)

tk.Label(
    brand, text="Manage your daily spending", font=SUBTITLE_FONT,
    bg=SIDEBAR, fg="#8FA0B8"
).pack(anchor="w", padx=24, pady=(2, 0))

tk.Frame(sidebar, bg=SIDEBAR_HOVER, height=1).pack(fill="x", pady=18)

# (button commands are wired further down, once show_page/pages exist)
nav_dashboard = create_sidebar_button(sidebar, "dashboard", "🏠   Dashboard", lambda: show_page("dashboard"))
nav_chart = create_sidebar_button(sidebar, "chart", "📊   Chart", lambda: show_page("chart"))
nav_monthly = create_sidebar_button(sidebar, "monthly", "📅   Monthly Report", lambda: show_page("monthly"))
nav_highest = create_sidebar_button(sidebar, "highest", "⭐   Highest Expense", lambda: show_page("highest"))

tk.Frame(sidebar, bg=SIDEBAR_HOVER, height=1).pack(fill="x", pady=18)

create_sidebar_button(sidebar, "export", "📄   Export to Excel", export_excel)

tk.Frame(sidebar, bg=SIDEBAR_HOVER, height=1).pack(fill="x", pady=18)

clock_frame = tk.Frame(sidebar, bg=SIDEBAR)
clock_frame.pack(side="bottom", fill="x", pady=24)

date_label = tk.Label(
    clock_frame, font=("Segoe UI", 10, "bold"), bg=SIDEBAR, fg="white"
)
date_label.pack(anchor="w", padx=24)

time_label = tk.Label(
    clock_frame, font=("Segoe UI", 10), bg=SIDEBAR, fg="#8FA0B8"
)
time_label.pack(anchor="w", padx=24, pady=(2, 0))

date_label.config(text=datetime.now().strftime("%d %B %Y"))


def update_clock():
    time_label.config(text=datetime.now().strftime("%I:%M:%S %p"))
    root.after(1000, update_clock)


# ==================================================
# Main content area + page container
# ==================================================

main_area = tk.Frame(root, bg=BACKGROUND)
main_area.pack(side="left", fill="both", expand=True)

pages_container = tk.Frame(main_area, bg=BACKGROUND)
pages_container.pack(fill="both", expand=True, padx=28, pady=24)
pages_container.grid_rowconfigure(0, weight=1)
pages_container.grid_columnconfigure(0, weight=1)

pages = {}


def show_page(name):
    pages[name].tkraise()
    set_active_sidebar_button(name)
    if name == "chart":
        render_chart_page()
    elif name == "monthly":
        render_monthly_page()
    elif name == "highest":
        render_highest_page()
    elif name == "dashboard":
        load_expenses()
        refresh_stats()


# --------------------------------------------------
# PAGE 1: Dashboard
# --------------------------------------------------

dashboard_page = tk.Frame(pages_container, bg=BACKGROUND)
dashboard_page.grid(row=0, column=0, sticky="nsew")
pages["dashboard"] = dashboard_page

topbar = tk.Frame(dashboard_page, bg=BACKGROUND)
topbar.pack(fill="x")

tk.Label(
    topbar, text="Dashboard", font=TITLE_FONT, bg=BACKGROUND, fg=TEXT
).pack(side="left")

search_box = tk.Frame(topbar, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
search_box.pack(side="right")

search_entry = tk.Entry(search_box, width=22, font=ENTRY_FONT, relief="flat", bd=0)
search_entry.pack(side="left", padx=(12, 4), pady=8)

tk.Button(
    search_box, text="Search", font=BUTTON_FONT, bg=ACCENT, fg="white",
    relief="flat", bd=0, padx=14, pady=6, cursor="hand2", command=search_expense
).pack(side="left", padx=(0, 6), pady=4)

stats_row = tk.Frame(dashboard_page, bg=BACKGROUND)
stats_row.pack(fill="x", pady=(20, 0))

total_card, total_value_label = create_stat_card(stats_row, "Total Expenses", "₹0.00", ACCENT)
total_card.pack(side="left", fill="both", expand=True, padx=(0, 12))

count_card, count_value_label = create_stat_card(stats_row, "Total Entries", "0", SUCCESS)
count_card.pack(side="left", fill="both", expand=True, padx=12)

highest_card, highest_value_label = create_stat_card(stats_row, "Highest Expense", "₹0.00", WARNING)
highest_card.pack(side="left", fill="both", expand=True, padx=(12, 0))

form_card = tk.Frame(dashboard_page, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
form_card.pack(fill="x", pady=20)

form_inner = tk.Frame(form_card, bg=CARD)
form_inner.pack(fill="x", padx=22, pady=18)

tk.Label(
    form_inner, text="Add / Edit Expense", font=("Segoe UI", 12, "bold"), bg=CARD, fg=TEXT
).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 12))

date_entry = DateEntry(form_inner, width=22, date_pattern="yyyy-mm-dd", font=ENTRY_FONT)
create_field(form_inner, 1, "Date", date_entry)

category_entry = ttk.Combobox(form_inner, width=24, state="readonly", font=ENTRY_FONT)
category_entry["values"] = (
    "Food", "Travel", "Shopping", "Bills",
    "Entertainment", "Medical", "Education", "Other"
)
category_entry.current(0)
tk.Label(form_inner, text="Category", font=LABEL_FONT, bg=CARD, fg=TEXT).grid(
    row=1, column=2, padx=(30, 14), pady=10, sticky="w"
)
category_entry.grid(row=1, column=3, pady=10, sticky="ew")

description_entry = tk.Entry(form_inner, width=25, font=ENTRY_FONT, relief="solid", bd=1)
create_field(form_inner, 2, "Description", description_entry)

amount_entry = tk.Entry(form_inner, width=25, font=ENTRY_FONT, relief="solid", bd=1)
tk.Label(form_inner, text="Amount", font=LABEL_FONT, bg=CARD, fg=TEXT).grid(
    row=2, column=2, padx=(30, 14), pady=10, sticky="w"
)
amount_entry.grid(row=2, column=3, pady=10, sticky="ew")

button_row = tk.Frame(form_inner, bg=CARD)
button_row.grid(row=3, column=0, columnspan=4, sticky="w", pady=(14, 0))

create_action_button(button_row, "➕ Add", ACCENT, save_expense).pack(side="left", padx=(0, 8))
create_action_button(button_row, "✏ Update", WARNING, update_selected).pack(side="left", padx=8)
create_action_button(button_row, "🗑 Delete", DANGER, delete_selected).pack(side="left", padx=8)
create_action_button(button_row, "🧹 Clear", "#6B7280", clear_fields).pack(side="left", padx=8)

table_card = tk.Frame(dashboard_page, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
table_card.pack(fill="both", expand=True)

table_inner = tk.Frame(table_card, bg=CARD)
table_inner.pack(fill="both", expand=True, padx=4, pady=4)

scroll = tk.Scrollbar(table_inner)
scroll.pack(side="right", fill="y")

columns = ("No", "Date", "Category", "Description", "Amount")

expense_table = ttk.Treeview(
    table_inner,
    columns=columns,
    show="headings",
    height=10,
    yscrollcommand=scroll.set
)

expense_table.tag_configure("even", background=CARD)
expense_table.tag_configure("odd", background="#F7F9FC")

col_widths = {"No": 60, "Date": 130, "Category": 150, "Description": 340, "Amount": 150}
for col in columns:
    expense_table.heading(col, text=col)
    expense_table.column(col, width=col_widths.get(col, 150), anchor="center")

expense_table.column("Description", anchor="w")

expense_table.pack(side="left", fill="both", expand=True)
scroll.config(command=expense_table.yview)

expense_table.bind("<<TreeviewSelect>>", select_expense)

# --------------------------------------------------
# PAGE 2: Chart
# --------------------------------------------------

chart_page = tk.Frame(pages_container, bg=BACKGROUND)
chart_page.grid(row=0, column=0, sticky="nsew")
pages["chart"] = chart_page

page_header(chart_page, "Spending Insights", "Category breakdown, share, monthly trend, and top expenses at a glance")

chart_card = tk.Frame(chart_page, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
chart_card.pack(fill="both", expand=True)

chart_scroll_canvas = tk.Canvas(chart_card, bg=CARD, highlightthickness=0)
chart_scrollbar = tk.Scrollbar(chart_card, orient="vertical", command=chart_scroll_canvas.yview)
chart_scroll_canvas.configure(yscrollcommand=chart_scrollbar.set)

chart_scrollbar.pack(side="right", fill="y")
chart_scroll_canvas.pack(side="left", fill="both", expand=True, padx=16, pady=16)

chart_canvas_holder = tk.Frame(chart_scroll_canvas, bg=CARD)
chart_holder_window = chart_scroll_canvas.create_window((0, 0), window=chart_canvas_holder, anchor="nw")


def _on_chart_holder_configure(event):
    chart_scroll_canvas.configure(scrollregion=chart_scroll_canvas.bbox("all"))


def _on_chart_canvas_resize(event):
    chart_scroll_canvas.itemconfig(chart_holder_window, width=event.width)


chart_canvas_holder.bind("<Configure>", _on_chart_holder_configure)
chart_scroll_canvas.bind("<Configure>", _on_chart_canvas_resize)

chart_empty_label = tk.Label(
    chart_canvas_holder, text="No expenses yet — add one from the Dashboard.",
    font=("Segoe UI", 11), bg=CARD, fg=MUTED
)

current_chart_canvas = {"widget": None}


def render_chart_page():
    if current_chart_canvas["widget"] is not None:
        current_chart_canvas["widget"].get_tk_widget().destroy()
        current_chart_canvas["widget"] = None
    chart_empty_label.pack_forget()

    totals = get_category_totals()

    if not totals:
        chart_empty_label.pack(expand=True)
        return

    categories = list(totals.keys())
    amounts = list(totals.values())
    colors = [CATEGORY_COLORS.get(c, "#3B82F6") for c in categories]

    monthly_totals, _ = get_monthly_totals()
    month_labels = []
    for m in monthly_totals.keys():
        try:
            month_labels.append(datetime.strptime(m, "%Y-%m").strftime("%b %Y"))
        except ValueError:
            month_labels.append(m)
    month_values = list(monthly_totals.values())

    top_rows = sorted(read_expense_rows(), key=lambda r: r[3], reverse=True)[:5]
    top_labels = [f"{r[2][:16]}{'…' if len(r[2]) > 16 else ''}" for r in top_rows]
    top_values = [r[3] for r in top_rows]
    top_colors = [CATEGORY_COLORS.get(r[1].title(), ACCENT) for r in top_rows]

    fig = Figure(figsize=(11, 9), dpi=100)
    fig.patch.set_facecolor(CARD)
    gs = fig.add_gridspec(2, 2, hspace=0.55, wspace=0.35)

    # ---- Bar chart: total spend per category ----
    ax1 = fig.add_subplot(gs[0, 0])
    ax1.set_facecolor(CARD)
    bars = ax1.bar(categories, amounts, color=colors, width=0.6)
    ax1.set_title("Total Spend per Category", fontsize=11, color=TEXT, fontweight="bold")
    ax1.set_ylabel("Amount (₹)", fontsize=9, color=TEXT)
    ax1.tick_params(axis="x", labelrotation=25, labelsize=8, colors=TEXT)
    ax1.tick_params(axis="y", labelsize=8, colors=TEXT)
    for spine in ("top", "right"):
        ax1.spines[spine].set_visible(False)
    for spine in ("left", "bottom"):
        ax1.spines[spine].set_color(BORDER)
    for bar, amount in zip(bars, amounts):
        ax1.text(
            bar.get_x() + bar.get_width() / 2, bar.get_height(),
            f"₹{amount:,.0f}", ha="center", va="bottom", fontsize=7, color=TEXT
        )

    # ---- Pie chart: category share ----
    ax2 = fig.add_subplot(gs[0, 1])
    ax2.pie(
        amounts,
        labels=categories,
        colors=colors,
        autopct="%1.1f%%",
        startangle=90,
        textprops={"fontsize": 8, "color": TEXT},
        wedgeprops={"linewidth": 1, "edgecolor": CARD}
    )
    ax2.set_title("Category Share", fontsize=11, color=TEXT, fontweight="bold")

    # ---- Line chart: monthly trend ----
    ax3 = fig.add_subplot(gs[1, 0])
    ax3.set_facecolor(CARD)
    if month_values:
        ax3.plot(month_labels, month_values, marker="o", color=ACCENT, linewidth=2)
        ax3.fill_between(range(len(month_labels)), month_values, color=ACCENT, alpha=0.12)
    ax3.set_title("Monthly Spending Trend", fontsize=11, color=TEXT, fontweight="bold")
    ax3.set_ylabel("Amount (₹)", fontsize=9, color=TEXT)
    ax3.tick_params(axis="x", labelrotation=25, labelsize=8, colors=TEXT)
    ax3.tick_params(axis="y", labelsize=8, colors=TEXT)
    for spine in ("top", "right"):
        ax3.spines[spine].set_visible(False)
    for spine in ("left", "bottom"):
        ax3.spines[spine].set_color(BORDER)

    # ---- Horizontal bar: top 5 individual expenses ----
    ax4 = fig.add_subplot(gs[1, 1])
    ax4.set_facecolor(CARD)
    if top_values:
        y_pos = range(len(top_labels))
        ax4.barh(list(y_pos), top_values, color=top_colors, height=0.55)
        ax4.set_yticks(list(y_pos))
        ax4.set_yticklabels(top_labels, fontsize=8, color=TEXT)
        ax4.invert_yaxis()
        for i, value in enumerate(top_values):
            ax4.text(value, i, f" ₹{value:,.0f}", va="center", fontsize=7, color=TEXT)
    ax4.set_title("Top 5 Individual Expenses", fontsize=11, color=TEXT, fontweight="bold")
    ax4.tick_params(axis="x", labelsize=8, colors=TEXT)
    for spine in ("top", "right"):
        ax4.spines[spine].set_visible(False)
    for spine in ("left", "bottom"):
        ax4.spines[spine].set_color(BORDER)

    fig.subplots_adjust(left=0.08, right=0.96, top=0.94, bottom=0.06)

    canvas = FigureCanvasTkAgg(fig, master=chart_canvas_holder)
    canvas.draw()
    canvas.get_tk_widget().configure(height=850)
    canvas.get_tk_widget().pack(fill="both", expand=True)
    current_chart_canvas["widget"] = canvas


# --------------------------------------------------
# PAGE 3: Monthly Report
# --------------------------------------------------

monthly_page = tk.Frame(pages_container, bg=BACKGROUND)
monthly_page.grid(row=0, column=0, sticky="nsew")
pages["monthly"] = monthly_page

page_header(monthly_page, "Monthly Report", "Totals, averages, and trends grouped by month")

monthly_stats_row = tk.Frame(monthly_page, bg=BACKGROUND)
monthly_stats_row.pack(fill="x", pady=(0, 16))

months_card, months_value_label = create_stat_card(monthly_stats_row, "Months Tracked", "0", PURPLE)
months_card.pack(side="left", fill="both", expand=True, padx=(0, 12))

avg_month_card, avg_month_value_label = create_stat_card(monthly_stats_row, "Avg per Month", "₹0.00", ACCENT)
avg_month_card.pack(side="left", fill="both", expand=True, padx=12)

best_month_card, best_month_value_label = create_stat_card(monthly_stats_row, "Highest Month", "-", DANGER)
best_month_card.pack(side="left", fill="both", expand=True, padx=12)

lowest_month_card, lowest_month_value_label = create_stat_card(monthly_stats_row, "Lowest Month", "-", SUCCESS)
lowest_month_card.pack(side="left", fill="both", expand=True, padx=(12, 0))

monthly_table_card = tk.Frame(monthly_page, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
monthly_table_card.pack(fill="both", expand=True)

monthly_table_inner = tk.Frame(monthly_table_card, bg=CARD)
monthly_table_inner.pack(fill="both", expand=True, padx=4, pady=4)

monthly_scroll = tk.Scrollbar(monthly_table_inner)
monthly_scroll.pack(side="right", fill="y")

monthly_columns = ("Month", "Entries", "Total Spent", "Avg / Entry", "Top Category", "vs Prev Month")

monthly_table = ttk.Treeview(
    monthly_table_inner,
    columns=monthly_columns,
    show="headings",
    height=14,
    yscrollcommand=monthly_scroll.set
)

monthly_table.tag_configure("even", background=CARD)
monthly_table.tag_configure("odd", background="#F7F9FC")
monthly_table.tag_configure("increase", foreground=DANGER)
monthly_table.tag_configure("decrease", foreground=SUCCESS)
monthly_table.tag_configure("neutral", foreground=MUTED)

monthly_col_widths = {
    "Month": 140, "Entries": 90, "Total Spent": 150,
    "Avg / Entry": 130, "Top Category": 150, "vs Prev Month": 140
}
for col in monthly_columns:
    monthly_table.heading(col, text=col)
    monthly_table.column(col, width=monthly_col_widths.get(col, 130), anchor="center")

monthly_table.pack(side="left", fill="both", expand=True)
monthly_scroll.config(command=monthly_table.yview)


def render_monthly_page():
    for item in monthly_table.get_children():
        monthly_table.delete(item)

    details = get_monthly_details()

    if not details:
        monthly_table.insert("", "end", values=("No data", "-", "-", "-", "-", "-"))
        months_value_label.config(text="0")
        avg_month_value_label.config(text="₹0.00")
        best_month_value_label.config(text="-")
        lowest_month_value_label.config(text="-")
        return

    def month_label(key):
        try:
            return datetime.strptime(key, "%Y-%m").strftime("%B %Y")
        except ValueError:
            return key

    month_keys = list(details.keys())
    all_totals = [details[m]["total"] for m in month_keys]

    # ---- Summary cards ----
    months_value_label.config(text=str(len(month_keys)))
    avg_month_value_label.config(text=f"₹{sum(all_totals) / len(all_totals):,.2f}")

    best_key = max(month_keys, key=lambda m: details[m]["total"])
    lowest_key = min(month_keys, key=lambda m: details[m]["total"])
    best_month_value_label.config(text=month_label(best_key))
    lowest_month_value_label.config(text=month_label(lowest_key))

    # ---- Table rows ----
    previous_total = None
    for index, month in enumerate(month_keys):
        info = details[month]
        label = month_label(month)

        if previous_total is None or previous_total == 0:
            change_text = "—"
            trend_tag = "neutral"
        else:
            change_pct = ((info["total"] - previous_total) / previous_total) * 100
            arrow = "▲" if change_pct > 0 else ("▼" if change_pct < 0 else "→")
            change_text = f"{arrow} {abs(change_pct):.1f}%"
            trend_tag = "increase" if change_pct > 0 else ("decrease" if change_pct < 0 else "neutral")

        bg_tag = "even" if index % 2 == 0 else "odd"

        monthly_table.insert(
            "",
            "end",
            values=(
                label,
                info["count"],
                f"₹{info['total']:,.2f}",
                f"₹{info['average']:,.2f}",
                info["top_category"],
                change_text
            ),
            tags=(bg_tag, trend_tag)
        )

        previous_total = info["total"]


# --------------------------------------------------
# PAGE 4: Highest Expense
# --------------------------------------------------

highest_page = tk.Frame(pages_container, bg=BACKGROUND)
highest_page.grid(row=0, column=0, sticky="nsew")
pages["highest"] = highest_page

page_header(highest_page, "Highest Expense", "Your biggest expense, plus every expense ranked highest to lowest")

highest_card_wrap = tk.Frame(highest_page, bg=BACKGROUND)
highest_card_wrap.pack(fill="both", expand=True)

highest_detail_card = tk.Frame(
    highest_card_wrap, bg=CARD, highlightbackground=BORDER, highlightthickness=1
)
highest_detail_card.pack(pady=10, padx=4, fill="x")

highest_accent = tk.Frame(highest_detail_card, bg=WARNING, height=5)
highest_accent.pack(fill="x")

highest_detail_inner = tk.Frame(highest_detail_card, bg=CARD)
highest_detail_inner.pack(fill="x", padx=30, pady=26)

highest_icon_label = tk.Label(
    highest_detail_inner, text="⭐", font=("Segoe UI", 34), bg=CARD, fg=WARNING
)
highest_icon_label.grid(row=0, column=0, rowspan=4, padx=(0, 24), sticky="n")

highest_amount_label = tk.Label(
    highest_detail_inner, text="₹0.00", font=("Segoe UI", 28, "bold"), bg=CARD, fg=WARNING
)
highest_amount_label.grid(row=0, column=1, sticky="w")

highest_category_label = tk.Label(
    highest_detail_inner, text="Category: -", font=("Segoe UI", 12), bg=CARD, fg=TEXT
)
highest_category_label.grid(row=1, column=1, sticky="w", pady=(8, 2))

highest_date_label = tk.Label(
    highest_detail_inner, text="Date: -", font=("Segoe UI", 12), bg=CARD, fg=TEXT
)
highest_date_label.grid(row=2, column=1, sticky="w", pady=2)

highest_desc_label = tk.Label(
    highest_detail_inner, text="Description: -", font=("Segoe UI", 12), bg=CARD, fg=MUTED,
    wraplength=700, justify="left"
)
highest_desc_label.grid(row=3, column=1, sticky="w", pady=(2, 0))

# ---- Full ranked list, highest to lowest ----

tk.Label(
    highest_card_wrap, text="All Expenses, Highest to Lowest",
    font=("Segoe UI", 12, "bold"), bg=BACKGROUND, fg=TEXT
).pack(anchor="w", pady=(20, 8), padx=4)

ranked_table_card = tk.Frame(
    highest_card_wrap, bg=CARD, highlightbackground=BORDER, highlightthickness=1
)
ranked_table_card.pack(fill="both", expand=True, padx=4)

ranked_table_inner = tk.Frame(ranked_table_card, bg=CARD)
ranked_table_inner.pack(fill="both", expand=True, padx=4, pady=4)

ranked_scroll = tk.Scrollbar(ranked_table_inner)
ranked_scroll.pack(side="right", fill="y")

ranked_columns = ("Rank", "Date", "Category", "Description", "Amount")

ranked_table = ttk.Treeview(
    ranked_table_inner,
    columns=ranked_columns,
    show="headings",
    height=12,
    yscrollcommand=ranked_scroll.set
)

ranked_table.tag_configure("even", background=CARD)
ranked_table.tag_configure("odd", background="#F7F9FC")
ranked_table.tag_configure("top", background="#FEF3C7")

ranked_col_widths = {"Rank": 70, "Date": 130, "Category": 150, "Description": 340, "Amount": 150}
for col in ranked_columns:
    ranked_table.heading(col, text=col)
    ranked_table.column(col, width=ranked_col_widths.get(col, 150), anchor="center")
ranked_table.column("Description", anchor="w")

ranked_table.pack(side="left", fill="both", expand=True)
ranked_scroll.config(command=ranked_table.yview)


def render_highest_page():
    highest = get_highest_row()

    if not highest:
        highest_amount_label.config(text="₹0.00")
        highest_category_label.config(text="Category: -")
        highest_date_label.config(text="Date: -")
        highest_desc_label.config(text="No expenses recorded yet.")
    else:
        date, category, description, amount = highest
        highest_amount_label.config(text=f"₹{amount:,.2f}")
        highest_category_label.config(text=f"Category: {category.title()}")
        highest_date_label.config(text=f"Date: {date}")
        highest_desc_label.config(text=f"Description: {description}")

    for item in ranked_table.get_children():
        ranked_table.delete(item)

    ranked_rows = sorted(read_expense_rows(), key=lambda r: r[3], reverse=True)

    if not ranked_rows:
        ranked_table.insert("", "end", values=("-", "No data", "-", "-", "-"))
        return

    for index, (date, category, description, amount) in enumerate(ranked_rows):
        if index == 0:
            tag = "top"
        elif index % 2 == 0:
            tag = "even"
        else:
            tag = "odd"

        ranked_table.insert(
            "",
            "end",
            values=(index + 1, date, category.title(), description, f"₹{amount:,.2f}"),
            tags=(tag,)
        )


# ==================================================
# Launch
# ==================================================

load_expenses()
refresh_stats()
update_clock()
show_page("dashboard")

root.mainloop()
