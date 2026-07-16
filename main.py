from datetime import datetime
from  dashboard import open_dashboard

from report import (
    total_expense,
    search_by_category,
    category_report,
    monthly_report,
    highest_expense
)

from file_handler import (
    save_expense,
    view_expenses,
    delete_expense,
    update_expense
)


while True:
    print("\n========== Expense Tracker ==========")
    print("1. Add Expense")
    print("2. View Expenses")
    print("3. Total Expense")
    print("4. Search by Category")
    print("5. Delete Expense")
    print("6. Update Expense")
    print("7. Category Report")
    print("8. Monthly Report")
    print("9. Highest Expense")
    print("10. Dashboard")
    print("11. Exit")

    choice = input("Enter your choice: ")

    # ---------------- ADD EXPENSE ----------------
    if choice == "1":
        print("\n----- Add New Expense -----")

        # Date Validation
        while True:
            date = input("Enter Date (YYYY-MM-DD): ")

            try:
                datetime.strptime(date, "%Y-%m-%d")
                break
            except ValueError:
                print("❌ Invalid Date! Please use YYYY-MM-DD")

        # Category Validation
        while True:
            category = input("Enter Category: ").strip()
            if category == "":
                print("❌ Category cannot be empty.")
            else:
                break

        # Description Validation
        while True:
            description = input("Enter Description: ").strip()
            if description == "":
                print("❌ Description cannot be empty.")
            else:
                break

        # Amount Validation
        while True:
            try:
                amount = float(input("Enter Amount: ₹"))

                if amount <= 0:
                    print("❌ Amount must be greater than 0.")
                    continue

                break

            except ValueError:
                print("❌ Please enter a valid number.")

        save_expense(date, category, description, amount)
        print("\n✅ Expense Added Successfully!")

    # ---------------- VIEW ----------------
    elif choice == "2":
        print("\n----- All Expenses -----")
        view_expenses()

    # ---------------- TOTAL ----------------
    elif choice == "3":
        total_expense()

    # ---------------- SEARCH ----------------
    elif choice == "4":
        search_by_category()

    # ---------------- DELETE ----------------
    elif choice == "5":
        print("\n----- Delete Expense -----")
        view_expenses()

        try:
            expense_number = int(input("\nEnter Expense Number to Delete: "))
            delete_expense(expense_number)
        except ValueError:
            print("❌ Please enter a valid number.")

    # ---------------- UPDATE ----------------
    elif choice == "6":
        print("\n----- Update Expense -----")
        view_expenses()

        try:
            expense_number = int(input("\nEnter Expense Number to Update: "))
            update_expense(expense_number)
        except ValueError:
            print("❌ Please enter a valid number.")

    # ---------------- CATEGORY REPORT ----------------
    elif choice == "7":
        category_report()

    # ---------------- MONTHLY REPORT ----------------
    elif choice == "8":
        monthly_report()

    # ---------------- HIGHEST EXPENSE ----------------
    elif choice == "9":
        highest_expense()

# ---------------- DASHBOARD ----------------
    elif choice == "10":
         open_dashboard()

    # ---------------- EXIT ----------------
    elif choice == "11":
        print("\n👋 Thank you for using Expense Tracker!")
        break

    # ---------------- INVALID ----------------
    else:
        print("❌ Invalid Choice! Please Try Again.")

        