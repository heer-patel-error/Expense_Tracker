import sqlite3

def add_expense(date, category, description, amount):

    conn = sqlite3.connect("expense.db")

    cursor = conn.cursor()

    cursor.execute("""
        INSERT INTO expenses(date,category,description,amount)
        VALUES(?,?,?,?)
    """, (date, category, description, amount))

    conn.commit()
    conn.close()

    # -----view fuction ------
    import sqlite3

def view_expenses():

    conn = sqlite3.connect("expense.db")
    cursor = conn.cursor()

    cursor.execute("""
        SELECT id, date, category, description, amount
        FROM expenses
    """)

    data = cursor.fetchall()

    conn.close()

    return data