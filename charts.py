import csv
import matplotlib.pyplot as plt
from tkinter import messagebox
from datetime import datetime


def show_chart():

    category_data = {}

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:

            reader = csv.reader(file)

            # Skip header row
            next(reader, None)

            for row in reader:

                if len(row) < 4:
                    continue

                # CSV structure:
                # ID, Category, Description, Amount, Date

                category = row[1]
                amount = float(row[3])


                if category in category_data:
                    category_data[category] += amount
                else:
                    category_data[category] = amount


        if not category_data:
            messagebox.showinfo(
                "Info",
                "No expenses found."
            )
            return


        categories = list(category_data.keys())
        amounts = list(category_data.values())


        plt.figure(figsize=(6,6))


        plt.pie(
            amounts,
            labels=categories,
            autopct="%1.1f%%",
            startangle=90,
            wedgeprops={
                "width":0.4,
                "edgecolor":"white"
            }
        )


        plt.title("Expense Category Analysis")


        plt.show()


    except FileNotFoundError:

        messagebox.showerror(
            "Error",
            "expenses.csv not found."
        )

def monthly_chart():
    pass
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
            messagebox.showinfo("Monthly Report", "No expenses found!")
            return

        report = ""

        for month, total in monthly_data.items():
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

    except Exception as e:
        messagebox.showerror(
            "Error",
            str(e)
        )



