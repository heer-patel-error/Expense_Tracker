import csv


def save_expense(date, category, description, amount):
    with open("expenses.csv", "a", newline="",encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow([date, category, description, amount])

def view_expenses():
    import csv

    expenses = []

    with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)

        header = next(reader, None)

        print("\n{:<5} {:<15} {:<15} {:<25} {:<10}".format(
            "No", "Date", "Category", "Description", "Amount"
        ))
        print("-" * 80)

        count = 1

        for row in reader:
            print("{:<5} {:<15} {:<15} {:<25} {:<10}".format(
                count,
                row[0],
                row[1],
                row[2],
                row[3]
            ))
            expenses.append(row)
            count += 1

    return expenses

def delete_expense(expense_number):
    import csv

    expenses = []

    with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)

        header = next(reader)
        expenses = list(reader)

    if expense_number < 1 or expense_number > len(expenses):
        print("Invalid Expense Number!")
        return

    expenses.pop(expense_number - 1)

    with open("expenses.csv", "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)

        writer.writerow(header)
        writer.writerows(expenses)

    print("Expense Deleted Successfully!") 

def update_expense(expense_number):
    import csv

    with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)
        header = next(reader)
        expenses = list(reader)

    if expense_number < 1 or expense_number > len(expenses):
        print("Invalid Expense Number!")
        return

    print("\nEnter New Details")

    date = input("Enter Date (YYYY-MM-DD): ")
    category = input("Enter Category: ")
    description = input("Enter Description: ")
    
    while True:
        try:
            amount = float(input("Enter Amount: ₹"))

            if amount <= 0:
              print("Amount must be greater than 0.")
              continue

            break

        except ValueError:
            print("Please enter a valid amount.")

    expenses[expense_number - 1] = [date, category, description, amount]

    with open("expenses.csv", "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(header)
        writer.writerows(expenses)

    print("\nExpense Updated Successfully!")

    import csv

def delete_expense_gui(expense_number):
    with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)
        header = next(reader)
        expenses = list(reader)

    if 0 <= expense_number < len(expenses):
        expenses.pop(expense_number)

    with open("expenses.csv", "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(header)
        writer.writerows(expenses)

def update_expense_gui(expense_index, date, category, description, amount):
    import csv

    with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
        reader = csv.reader(file)
        header = next(reader)
        expenses = list(reader)

    if 0 <= expense_index < len(expenses):
        expenses[expense_index] = [date, category, description, amount]

    with open("expenses.csv", "w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(header)
        writer.writerows(expenses)
     

def get_expenses():
    import csv

    expenses = []

    try:
        with open("expenses.csv", "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)

            next(reader, None)   # Skip header

            for row in reader:
                expenses.append(row)

    except FileNotFoundError:
        pass

    return expenses   