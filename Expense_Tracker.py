
# Expense Tracker Project
from openpyxl import Workbook, load_workbook
import os

expenses = []

FILE_NAME = "expenses.xlsx"

# Function 1: Add Expense
def add_expense():
    date = input("Enter date (DD-MM-YYYY): ")
    category = input("Enter category: ")

    try:
        amount = float(input("Enter amount: "))

        if amount <= 0:
            print("Amount must be greater than zero!")
            return

        expense = {
            "date": date,
            "category": category,
            "amount": amount
        }

        expenses.append(expense)

        save_expenses()

        print("Expense added successfully!")

    except ValueError:
        print("Please enter a valid amount!")


# Function 2: View Expenses
def view_expenses():
    if not expenses:
        print("No expenses found!")
    else:
        print("\n===== ALL EXPENSES =====")

        for expense in expenses:
            print("Date:", expense["date"])
            print("Category:", expense["category"])
            print("Amount: ₹", expense["amount"])
            print("----------------------")

# Function 3: Calculate Total Expenses
def calculate_total():
    if not expenses:
        print("No expenses available!")
    else:
        total = 0

        for expense in expenses:
            total = total + expense["amount"]

        print("Total Expenses: ₹", total)

# Function 4: Search Expense
def search_expense():
    search_category = input("Enter category to search: ").lower()

    found = False

    for expense in expenses:
        if expense["category"].lower() == search_category:
            print("\nExpense Found!")
            print("Date:", expense["date"])
            print("Category:", expense["category"])
            print("Amount: ₹", expense["amount"])
            found = True

    if not found:
        print("No expense found in this category!")

# Function 5: Update Expense
def update_expense():
    search_category = input("Enter category to update: ").lower()

    found = False

    for expense in expenses:
        if expense["category"].lower() == search_category:

            print("Current Amount:", expense["amount"])

            try:
                new_amount = float(input("Enter new amount: "))

                if new_amount <= 0:
                    print("Amount must be greater than zero!")
                    return

                expense["amount"] = new_amount

                save_expenses()

                print("Expense updated successfully!")
                found = True
                break

            except ValueError:
                print("Please enter a valid amount!")
                return

    if not found:
        print("Expense not found!")

# Function 6: Delete Expense
def delete_expense():
    search_category = input("Enter category to delete: ").lower()

    for expense in expenses:
        if expense["category"].lower() == search_category:
            expenses.remove(expense)
            save_expenses()
            print("Expense deleted successfully!")
            return

    print("Expense not found!")


# Function : Save Expenses to Excel
def save_expenses():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Expenses"

    sheet.append(["Date", "Category", "Amount"])

    for expense in expenses:
        sheet.append([
            expense["date"],
            expense["category"],
            expense["amount"]
        ])

    workbook.save(FILE_NAME)
    print("Expenses saved successfully in Excel!")



# Function 7: Load Expenses from Excel
def load_expenses():
    global expenses
    expenses = []

    if os.path.exists(FILE_NAME):
        workbook = load_workbook(FILE_NAME)
        sheet = workbook.active

        for row in sheet.iter_rows(min_row=2, values_only=True):
            if row[0] is not None:
                expenses.append({
                    "date": str(row[0]),
                    "category": str(row[1]),
                    "amount": float(row[2])
                })

        print("Expenses loaded from Excel!")

    else:
        save_expenses()
        print("New Excel file created!")



# Function 8: Monthly Expense Report
def monthly_report():
    month = input("Enter month (MM): ")
    year = input("Enter year (YYYY): ")

    total = 0

    for expense in expenses:
        date = expense["date"]

        parts = date.split("-")

        if len(parts) == 3:
            if parts[1] == month and parts[2] == year:
                total += expense["amount"]

    print("\n===== MONTHLY REPORT =====")
    print("Month:", month)
    print("Year:", year)
    print("Total Spending: ₹", total)


# Function 9: Category-wise Analysis
def category_analysis():
    if not expenses:
        print("No expenses available!")
        return

    category_totals = {}

    for expense in expenses:
        category = expense["category"]
        amount = expense["amount"]

        if category in category_totals:
            category_totals[category] += amount
        else:
            category_totals[category] = amount

    print("\n===== CATEGORY-WISE ANALYSIS =====")

    for category, total in category_totals.items():
        print(category, ": ₹", total)


# Function 11: Main Menu
def main_menu():
    while True:
        print("\n===== EXPENSE TRACKER =====")
        print("1. Add Expense")
        print("2. View Expenses")
        print("3. Calculate Total Expenses")
        print("4. Search Expense")
        print("5. Update Expense")
        print("6. Delete Expense")
        print("7. Monthly Expense Report")
        print("8. Category-wise Analysis")
        print("9. Exit")

        choice = input("Enter your choice: ")

        if choice == "1":
            add_expense()

        elif choice == "2":
            view_expenses()

        elif choice == "3":
            calculate_total()

        elif choice == "4":
            search_expense()
            
        elif choice == "5":
            update_expense()

        elif choice == "6":
            delete_expense()

        elif choice == "7":
            monthly_report()

        elif choice == "8":
            category_analysis()

        elif choice == "9":
            print("Thank you for using Expense Tracker!")
            break

# Start Program
load_expenses()
main_menu()

