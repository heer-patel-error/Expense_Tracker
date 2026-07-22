"""
===============================================================================
Expense Tracker - Database Handler Module (SQLite & CSV Sync)
===============================================================================
This module handles SQLite database operations for expense records.
It maintains full synchronization between SQLite ('expense.db') and CSV ('expenses.csv').
===============================================================================
"""

import sqlite3
import csv
import os

DB_NAME = "expense.db"
CSV_NAME = "expenses.csv"


def init_db():
    """Ensures SQLite table exists and is populated if empty."""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS expenses(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT,
            category TEXT,
            description TEXT,
            amount REAL
        )
    """)
    conn.commit()
    conn.close()


def add_expense(date, category, description, amount):
    """Inserts a new expense into the SQLite database."""
    init_db()
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO expenses (date, category, description, amount)
        VALUES (?, ?, ?, ?)
    """, (date, category, description, float(amount)))
    conn.commit()
    conn.close()


def view_expenses():
    """Retrieves all expenses ordered by date descending."""
    init_db()
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
        SELECT id, date, category, description, amount
        FROM expenses
        ORDER BY id ASC
    """)
    data = cursor.fetchall()
    conn.close()
    return data


def delete_expense(expense_id):
    """Deletes an expense by its database ID."""
    init_db()
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("DELETE FROM expenses WHERE id = ?", (expense_id,))
    conn.commit()
    conn.close()


def update_expense(expense_id, date, category, description, amount):
    """Updates an existing expense record by ID."""
    init_db()
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
        UPDATE expenses
        SET date = ?, category = ?, description = ?, amount = ?
        WHERE id = ?
    """, (date, category, description, float(amount), expense_id))
    conn.commit()
    conn.close()


def search_expenses(keyword):
    """Searches expenses by keyword in category or description or date."""
    init_db()
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    pattern = f"%{keyword}%"
    cursor.execute("""
        SELECT id, date, category, description, amount
        FROM expenses
        WHERE category LIKE ? OR description LIKE ? OR date LIKE ?
        ORDER BY id ASC
    """, (pattern, pattern, pattern))
    rows = cursor.fetchall()
    conn.close()
    return rows


def sync_csv_with_db():
    """Synchronizes CSV records into SQLite table if SQLite is empty or behind."""
    init_db()
    if not os.path.exists(CSV_NAME):
        return

    try:
        with open(CSV_NAME, "r", newline="", encoding="utf-8") as f:
            reader = csv.reader(f)
            header = next(reader, None)

            conn = sqlite3.connect(DB_NAME)
            cursor = conn.cursor()

            # Clear and rebuild from CSV to keep 1-to-1 parity
            cursor.execute("DELETE FROM expenses")
            for row in reader:
                if len(row) >= 4:
                    try:
                        cursor.execute("""
                            INSERT INTO expenses (date, category, description, amount)
                            VALUES (?, ?, ?, ?)
                        """, (row[0], row[1], row[2], float(row[3])))
                    except ValueError:
                        continue

            conn.commit()
            conn.close()
    except Exception as e:
        print(f"Sync error: {e}")


# Initialize database and sync on module import
init_db()
sync_csv_with_db()