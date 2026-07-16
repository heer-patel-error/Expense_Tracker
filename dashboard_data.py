import sqlite3

DB_NAME = "expense.db"


def get_dashboard_data():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    # Total Expense
    cursor.execute("SELECT IFNULL(SUM(amount),0) FROM expenses")
    total = cursor.fetchone()[0]

    # Highest Expense
    cursor.execute("SELECT IFNULL(MAX(amount),0) FROM expenses")
    highest = cursor.fetchone()[0]

    # Total Categories
    cursor.execute("SELECT COUNT(DISTINCT category) FROM expenses")
    categories = cursor.fetchone()[0]

    # Current Month
    cursor.execute("""
        SELECT IFNULL(SUM(amount),0)
        FROM expenses
        WHERE strftime('%Y-%m', date)=strftime('%Y-%m','now')
    """)
    monthly = cursor.fetchone()[0]

    conn.close()

    return {
        "total": total,
        "monthly": monthly,
        "highest": highest,
        "categories": categories
    }