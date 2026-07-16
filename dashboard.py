import tkinter as tk
from tkinter import ttk, messagebox
from tkcalendar import DateEntry
from openpyxl import Workbook
from datetime import datetime
import csv
import sqlite3
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

from charts import show_chart
from report import monthly_report
from file_handler import (
    save_expense as save_expense_file,
    get_expenses,
    delete_expense_gui,
    update_expense_gui,
    view_expenses
)

# ==================================================
#                COLOR THEME
# ==================================================

PRIMARY = "#2563EB"
SECONDARY = "#1E293B"

SUCCESS = "#10B981"
WARNING = "#F59E0B"
DANGER = "#EF4444"

BACKGROUND = "#F4F6F9"
CARD = "#FFFFFF"

TEXT = "#1F2937"
TEXT_LIGHT = "#6B7280"

BORDER = "#D1D5DB"

# ==================================================
#                     FONTS
# ==================================================

TITLE_FONT = ("Segoe UI", 24, "bold")
HEADER_FONT = ("Segoe UI", 18, "bold")
LABEL_FONT = ("Segoe UI", 11)
BUTTON_FONT = ("Segoe UI", 11, "bold")
TABLE_FONT = ("Segoe UI", 10)
SMALL_FONT = ("Segoe UI", 9)

WINDOW_WIDTH = 1300
WINDOW_HEIGHT = 760

conn = sqlite3.connect("expense.db")
cursor = conn.cursor()

root = tk.Tk()
root.title("Expense Tracker Dashboard")
root.geometry("1500x900")
root.configure(bg="#F4F6F9")

# ================= HEADER ===================
header = tk.Frame(root, bg="#2563EB", height=70)
header.pack(fill="x")

title = tk.Label(
    header,
    text="Expense Tracker Dashboard",
    font=("Segoe UI", 22, "bold"),
    bg="#2563EB",
    fg="white"
)
title.pack(side="left", padx=20)

profile = tk.Label(
    header,
    text="👤 Heer Patel",
    font=("Segoe UI", 12),
    bg="#2563EB",
    fg="white"
)
profile.pack(side="right", padx=20)

# ================= BODY ===================
body = tk.Frame(root, bg="#F4F6F9")
body.pack(fill="both", expand=True)

# Left Sidebar
sidebar = tk.Frame(body, bg="#1E293B", width=220)
sidebar.pack(side="left", fill="y")

# Main Area
main = tk.Frame(body, bg="#F4F6F9")
main.pack(side="right", fill="both", expand=True)

menu = [
    "🏠 Dashboard",
    "💰 Add Expense",
    "📋 View Expenses",
    "📊 Reports",
    "📈 Charts",
    "⚙ Settings",
    "🚪 Logout"
]
for item in menu:
    tk.Button(
        sidebar,
        text=item,
        bg="#1E293B",
        fg="white",
        relief="flat",
        anchor="w",
        padx=20,
        font=("Segoe UI",12),
        activebackground="#2563EB",
        activeforeground="white"
    ).pack(fill="x", pady=3, ipady=10)

# Cards Frame
cards = tk.Frame(main, bg="#F4F6F9")
cards.pack(fill="x", pady=20)

cursor.execute("SELECT SUM(amount) FROM expenses")
total = cursor.fetchone()[0] or 0

cursor.execute("SELECT MAX(amount) FROM expenses")
highest = cursor.fetchone()[0] or 0

cursor.execute("SELECT COUNT(DISTINCT category) FROM expenses")
categories = cursor.fetchone()[0]

cursor.execute("""
SELECT SUM(amount)
FROM expenses
WHERE strftime('%m', date)=strftime('%m','now')
""")

monthly = cursor.fetchone()[0] or 0

def create_card(parent, title, value, color):
    frame = tk.Frame(parent, bg="white", width=250, height=120)
    frame.pack(side="left", padx=15)
    frame.pack_propagate(False)

    tk.Label(
        frame,
        text=value,
        font=("Segoe UI",22,"bold"),
        fg=color,
        bg="white"
    ).pack(anchor="w", padx=20, pady=(20,0))

    tk.Label(
        frame,
        text=title,
        font=("Segoe UI",11),
        bg="white",
        fg="gray"
    ).pack(anchor="w", padx=20)

    tk.Frame(frame, bg=color, height=5).pack(fill="x", side="bottom")

create_card(cards, "Total Expense", f"₹{total:.2f}", "#2563EB")
create_card(cards, "Monthly Expense", f"₹{monthly:.2f}", "#14B8A6")
create_card(cards, "Highest Expense", f"₹{highest:.2f}", "#EF4444")
create_card(cards, "Categories", str(categories), "#06B6D4")

report_frame = tk.Frame(main, bg="#F4F6F9")
report_frame.pack(fill="both", expand=True, padx=15, pady=10)

left_report = tk.Frame(report_frame, bg="white")
left_report.pack(side="left", fill="both", expand=True, padx=10)

right_report = tk.Frame(report_frame, bg="white", width=450)
right_report.pack(side="right", fill="both", padx=10)
right_report.pack_propagate(False)

tk.Label(
    right_report,
    text="Expense Report",
    bg="white",
    font=("Segoe UI",15,"bold")
).pack(pady=10)

cursor.execute("""
SELECT strftime('%m', date), SUM(amount)
FROM expenses
GROUP BY strftime('%m', date)
ORDER BY strftime('%m', date)
""")

rows = cursor.fetchall()

months = []
expense = []

month_names = {
    "01":"Jan","02":"Feb","03":"Mar","04":"Apr",
    "05":"May","06":"Jun","07":"Jul","08":"Aug",
    "09":"Sep","10":"Oct","11":"Nov","12":"Dec"
}

for month, total in rows:
    months.append(month_names.get(month, month))
    expense.append(total)

fig = plt.Figure(figsize=(5,3), dpi=100)
ax = fig.add_subplot(111)

ax.bar(months, expense)

ax.set_title("Monthly Expenses")
ax.set_ylabel("Amount (₹)")

canvas = FigureCanvasTkAgg(fig, master=right_report)
canvas.draw()
canvas.get_tk_widget().pack(fill="both", padx=10)

tk.Label(
    right_report,
    text="Category Report",
    bg="white",
    font=("Segoe UI",15,"bold")
).pack(pady=10)

cursor.execute("""
SELECT category, SUM(amount)
FROM expenses
GROUP BY category
""")

rows = cursor.fetchall()

categories = []
amount = []

for category, total in rows:
    categories.append(category)
    amount.append(total)

fig2 = plt.Figure(figsize=(5,3), dpi=100)

ax2 = fig2.add_subplot(111)

if sum(amount) > 0:
    ax2.pie(
        amount,
        labels=categories,
        autopct="%1.1f%%",
        startangle=90
    )
else:
    ax2.text(
        0.5,
        0.5,
        "No Expense Data",
        ha="center",
        va="center",
        fontsize=14
    )

canvas2 = FigureCanvasTkAgg(fig2, master=right_report)
canvas2.draw()
canvas2.get_tk_widget().pack(fill="both", padx=10, pady=10)

tk.Label(
    left_report,
    text="Recent Expenses",
    bg="white",
    font=("Segoe UI",15,"bold")
).pack(anchor="w", padx=10, pady=10)



columns=("ID","Date","Category","Description","Amount")


def load_expenses():

    # Table clear
    for item in tree.get_children():
        tree.delete(item)

    # Database mathi data
    data = view_expenses()
    print(data)

    # Table ma insert
    for row in data:
        tree.insert("", tk.END, values=row)

def search_expenses():

    keyword = search_entry.get().strip()

    # Clear old rows
    for item in tree.get_children():
        tree.delete(item)

    conn = sqlite3.connect("expense.db")
    cursor = conn.cursor()

    cursor.execute("""
        SELECT id, date, category, description, amount
        FROM expenses
        WHERE category LIKE ?
           OR description LIKE ?
           OR date LIKE ?
    """, (
        f"%{keyword}%",
        f"%{keyword}%",
        f"%{keyword}%"
    ))

    rows = cursor.fetchall()
    conn.close()

    for row in rows:
        tree.insert("", tk.END, values=row)

        # ================= Search Bar =================

search_frame = tk.Frame(left_report, bg="white")
search_frame.pack(fill="x", padx=10, pady=5)

search_entry = tk.Entry(
    search_frame,
    width=30,
    font=("Segoe UI",11),
    relief="solid",
    bd=1
)

search_entry.pack(side="left")

search_btn = tk.Button(
    search_frame,
    text="🔍 Search",
    bg="#2563EB",
    fg="white",
    command=search_expenses
)

search_btn.pack(side="left", padx=5)

refresh_btn = tk.Button(
    search_frame,
    text="🔄 Refresh",
    bg="#10B981",
    fg="white",
    command=load_expenses
)
refresh_btn.pack(side="left", padx=5)

tree=ttk.Treeview(
    left_report,
    columns=columns,
    show="headings",
    height=20
)

for col in columns:
    tree.heading(col,text=col)
    tree.column(col,width=150)

tree.pack(fill="both", expand=True, padx=10, pady=10)

search_button = tk.Button(

    search_frame,

    text="Search",

    font=BUTTON_FONT,

    bg=PRIMARY,

    fg="white",

    relief="flat",

    cursor="hand2",

    padx=18,

    command=search_expenses

)

search_button.pack(side="left", padx=10)


load_expenses()
search_expenses()
root.mainloop()