import csv
from datetime import datetime


# ---------------- TOTAL EXPENSE ----------------
def total_expense():
    total = 0

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)

            for row in reader:
                if len(row) < 4:
                    continue
                total += float(row[3])

        print(f"\nTotal Expense: ₹{total}")

    except FileNotFoundError:
        print("No expense file found!")


# ---------------- SEARCH BY CATEGORY ----------------
def search_by_category():
    category = input("Enter Category to Search: ")
    found = False

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)

            print("\nDate\t\tCategory\tDescription\tAmount")
            print("-" * 60)

            for row in reader:
                if len(row) < 4:
                    continue

                if row[1].lower() == category.lower():
                    print(f"{row[0]}\t{row[1]}\t\t{row[2]}\t\t{row[3]}")
                    found = True

        if not found:
            print("No Expense Found!")

    except FileNotFoundError:
        print("No expense file found!")


# ---------------- CATEGORY REPORT ----------------
def category_report():
    data = {}

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)

            for row in reader:
                if len(row) < 4:
                    continue

                category = row[1]
                amount = float(row[3])

                if category in data:
                    data[category] += amount
                else:
                    data[category] = amount

        print("\n----- Category Report -----")

        for k, v in data.items():
            print(k, "=", "₹", v)

    except FileNotFoundError:
        print("No expense file found!")


# ---------------- MONTHLY REPORT ----------------
import csv
from datetime import datetime
from tkinter import messagebox

def monthly_report():

    monthly_data = {}

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:

            reader = csv.reader(file)
            next(reader, None)

            for row in reader:

                if len(row) < 4:
                    continue

                date = row[0]
                amount = float(row[3])

                month = datetime.strptime(
                    date,
                    "%Y-%m-%d"
                ).strftime("%B %Y")

                if month in monthly_data:
                    monthly_data[month] += amount
                else:
                    monthly_data[month] = amount

        if not monthly_data:
            messagebox.showinfo(
                "Monthly Report",
                "No expenses found!"
            )
            return

        report = ""

        for month, total in sorted(monthly_data.items()):
            report += f"{month} : ₹{total:.2f}\n"

        messagebox.showinfo(
            "Monthly Expense Report",
            report
        )

    except FileNotFoundError:
        messagebox.showerror(
            "Error",
            "expenses.csv not found!"
        )


# ---------------- HIGHEST EXPENSE ----------------
def highest_expense():
    max_amount = 0
    max_row = None

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)

            for row in reader:
                if len(row) < 4:
                    continue

                amount = float(row[3])

                if amount > max_amount:
                    max_amount = amount
                    max_row = row

        if max_row:
            print("\n----- Highest Expense -----")
            print(f"Date: {max_row[0]}")
            print(f"Category: {max_row[1]}")
            print(f"Description: {max_row[2]}")
            print(f"Amount: ₹{max_row[3]}")
        else:
            print("No expenses found!")

    except FileNotFoundError:
        print("No expense file found!")