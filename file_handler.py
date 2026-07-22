"""
===============================================================================
Expense Tracker - File Handler Module (CSV & SQLite Parity)
===============================================================================
This module manages CSV file storage ('expenses.csv') for CLI and GUI modes.
Every modification automatically synchronizes with the SQLite database.
===============================================================================
"""

import csv
import os
import db_handler

CSV_FILE = "expenses.csv"


def ensure_csv_exists():
    """Creates expenses.csv with proper headers if it does not exist."""
    if not os.path.exists(CSV_FILE):
        with open(CSV_FILE, "w", newline="", encoding="utf-8") as file:
            writer = csv.writer(file)
            writer.writerow(["Date", "Category", "Description", "Amount"])


def save_expense(date, category, description, amount):
    """Saves a new expense record to CSV and syncs with SQLite."""
    ensure_csv_exists()
    with open(CSV_FILE, "a", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow([date, category, description, amount])
    
    # Sync with SQLite database
    db_handler.sync_csv_with_db()


def view_expenses():
    """Prints and returns all expenses from CSV for CLI."""
    ensure_csv_exists()
    expenses = []

    with open(CSV_FILE, "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)
        header = next(reader, None)

        print("\n{:<5} {:<15} {:<15} {:<25} {:<10}".format(
            "No", "Date", "Category", "Description", "Amount"
        ))
        print("-" * 80)

        count = 1
        for row in reader:
            if len(row) < 4:
                continue
            print("{:<5} {:<15} {:<15} {:<25} {:<10}".format(
                count, row[0], row[1], row[2], row[3]
            ))
            expenses.append(row)
            count += 1

    return expenses


def delete_expense(expense_number):
    """Deletes an expense record by 1-based index (CLI mode)."""
    ensure_csv_exists()
    with open(CSV_FILE, "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)
        header = next(reader, None)
        expenses = list(reader)

    if expense_number < 1 or expense_number > len(expenses):
        print("❌ Invalid Expense Number!")
        return

    expenses.pop(expense_number - 1)

    with open(CSV_FILE, "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        if header:
            writer.writerow(header)
        writer.writerows(expenses)

    db_handler.sync_csv_with_db()
    print("✅ Expense Deleted Successfully!")


def update_expense(expense_number):
    """Updates an expense record by 1-based index (CLI mode)."""
    ensure_csv_exists()
    with open(CSV_FILE, "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)
        header = next(reader, None)
        expenses = list(reader)

    if expense_number < 1 or expense_number > len(expenses):
        print("❌ Invalid Expense Number!")
        return

    print("\nEnter New Details")
    date = input("Enter Date (YYYY-MM-DD): ").strip()
    category = input("Enter Category: ").strip()
    description = input("Enter Description: ").strip()

    while True:
        try:
            amount = float(input("Enter Amount: ₹"))
            if amount <= 0:
                print("❌ Amount must be greater than 0.")
                continue
            break
        except ValueError:
            print("❌ Please enter a valid amount.")

    expenses[expense_number - 1] = [date, category, description, amount]

    with open(CSV_FILE, "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        if header:
            writer.writerow(header)
        writer.writerows(expenses)

    db_handler.sync_csv_with_db()
    print("\n✅ Expense Updated Successfully!")


def delete_expense_gui(expense_index):
    """Deletes an expense record by 0-based index (GUI mode)."""
    ensure_csv_exists()
    with open(CSV_FILE, "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)
        header = next(reader, None)
        expenses = list(reader)

    if 0 <= expense_index < len(expenses):
        expenses.pop(expense_index)

    with open(CSV_FILE, "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        if header:
            writer.writerow(header)
        writer.writerows(expenses)

    db_handler.sync_csv_with_db()


def update_expense_gui(expense_index, date, category, description, amount):
    """Updates an expense record by 0-based index (GUI mode)."""
    ensure_csv_exists()
    with open(CSV_FILE, "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)
        header = next(reader, None)
        expenses = list(reader)

    if 0 <= expense_index < len(expenses):
        expenses[expense_index] = [date, category, description, amount]

    with open(CSV_FILE, "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        if header:
            writer.writerow(header)
        writer.writerows(expenses)

    db_handler.sync_csv_with_db()


def get_expenses():
    """Retrieves all expenses from CSV for GUI mode."""
    ensure_csv_exists()
    expenses = []
    try:
        with open(CSV_FILE, "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)  # Skip header
            for row in reader:
                if len(row) >= 4:
                    expenses.append(row)
    except FileNotFoundError:
        pass
    return expenses


# Ensure CSV exists on import
ensure_csv_exists()