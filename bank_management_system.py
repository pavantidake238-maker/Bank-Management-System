"""
BANK MANAGEMENT SYSTEM (BMS)
Technology: Python
Database: Microsoft Excel (.xlsx)
Library: OpenPyXL

Run:
    pip install -r requirements.txt
    python bank_management_system.py
"""

from pathlib import Path
from openpyxl import Workbook, load_workbook

DATABASE_FILE = Path(__file__).with_name("bank_database.xlsx")
SHEET_NAME = "Customers"
HEADERS = ["Account Number", "Customer Name", "Contact Number", "Address", "Balance"]


def initialize_database():
    """Create the Excel database and worksheet if they do not already exist."""
    if not DATABASE_FILE.exists():
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = SHEET_NAME
        sheet.append(HEADERS)
        workbook.save(DATABASE_FILE)
        return

    workbook = load_workbook(DATABASE_FILE)
    if SHEET_NAME not in workbook.sheetnames:
        sheet = workbook.create_sheet(SHEET_NAME)
        sheet.append(HEADERS)
        workbook.save(DATABASE_FILE)
    else:
        sheet = workbook[SHEET_NAME]
        if sheet.max_row == 1 and all(sheet.cell(1, col).value is None for col in range(1, 6)):
            for col, heading in enumerate(HEADERS, start=1):
                sheet.cell(1, col, heading)
            workbook.save(DATABASE_FILE)


def open_database():
    initialize_database()
    workbook = load_workbook(DATABASE_FILE)
    return workbook, workbook[SHEET_NAME]


def find_customer_by_contact(contact):
    """Return (row_number, customer_data) when contact exists, else (None, None)."""
    workbook, sheet = open_database()
    for row in range(2, sheet.max_row + 1):
        saved_contact = sheet.cell(row, 3).value
        if str(saved_contact).strip() == contact:
            customer = {
                "account": sheet.cell(row, 1).value,
                "name": sheet.cell(row, 2).value,
                "contact": str(saved_contact),
                "address": sheet.cell(row, 4).value,
                "balance": float(sheet.cell(row, 5).value or 0),
            }
            workbook.close()
            return row, customer
    workbook.close()
    return None, None


def next_account_number(sheet):
    """Generate a unique account number, starting at 1001."""
    numbers = []
    for row in range(2, sheet.max_row + 1):
        value = sheet.cell(row, 1).value
        if isinstance(value, int):
            numbers.append(value)
    return max(numbers, default=1000) + 1


def read_positive_amount(prompt, allow_zero=False):
    while True:
        try:
            amount = float(input(prompt))
            if amount < 0 or (amount == 0 and not allow_zero):
                print("Amount must be greater than zero.")
                continue
            return round(amount, 2)
        except ValueError:
            print("Please enter a valid numeric amount.")


def create_account():
    print("\n--- CREATE NEW ACCOUNT ---")
    name = input("Enter customer name: ").strip()
    if not name:
        print("Customer name cannot be empty.")
        return

    contact = input("Enter 10-digit contact number: ").strip()
    if not (contact.isdigit() and len(contact) == 10):
        print("Invalid contact number. Enter exactly 10 digits.")
        return

    _, existing = find_customer_by_contact(contact)
    if existing:
        print("This contact number is already registered.")
        return

    address = input("Enter address: ").strip()
    if not address:
        print("Address cannot be empty.")
        return

    initial_balance = read_positive_amount("Enter initial balance (0 allowed): ₹", allow_zero=True)

    workbook, sheet = open_database()
    account_number = next_account_number(sheet)
    sheet.append([account_number, name, contact, address, initial_balance])
    workbook.save(DATABASE_FILE)
    workbook.close()

    print("\nAccount created successfully!")
    print(f"Account Number : {account_number}")
    print(f"Customer Name  : {name}")
    print(f"Available Balance: ₹{initial_balance:.2f}")


def deposit_money():
    print("\n--- DEPOSIT MONEY ---")
    contact = input("Enter registered contact number: ").strip()
    row, customer = find_customer_by_contact(contact)
    if customer is None:
        print("Customer not found. Please check the contact number.")
        return

    amount = read_positive_amount("Enter deposit amount: ₹")
    workbook, sheet = open_database()
    old_balance = float(sheet.cell(row, 5).value or 0)
    new_balance = round(old_balance + amount, 2)
    sheet.cell(row, 5, new_balance)
    workbook.save(DATABASE_FILE)
    workbook.close()

    print(f"₹{amount:.2f} deposited successfully.")
    print(f"Updated Balance: ₹{new_balance:.2f}")


def withdraw_money():
    print("\n--- WITHDRAW MONEY ---")
    contact = input("Enter registered contact number: ").strip()
    row, customer = find_customer_by_contact(contact)
    if customer is None:
        print("Customer not found. Please check the contact number.")
        return

    amount = read_positive_amount("Enter withdrawal amount: ₹")
    workbook, sheet = open_database()
    old_balance = float(sheet.cell(row, 5).value or 0)

    if amount > old_balance:
        workbook.close()
        print("Insufficient balance. Withdrawal cancelled.")
        print(f"Available Balance: ₹{old_balance:.2f}")
        return

    new_balance = round(old_balance - amount, 2)
    sheet.cell(row, 5, new_balance)
    workbook.save(DATABASE_FILE)
    workbook.close()

    print(f"₹{amount:.2f} withdrawn successfully.")
    print(f"Remaining Balance: ₹{new_balance:.2f}")


def view_balance():
    print("\n--- VIEW ACCOUNT DETAILS ---")
    contact = input("Enter registered contact number: ").strip()
    _, customer = find_customer_by_contact(contact)
    if customer is None:
        print("Customer not found. Please check the contact number.")
        return

    print("\n========== ACCOUNT DETAILS ==========")
    print(f"Account Number : {customer['account']}")
    print(f"Customer Name  : {customer['name']}")
    print(f"Contact Number : {customer['contact']}")
    print(f"Address        : {customer['address']}")
    print(f"Available Balance: ₹{customer['balance']:.2f}")
    print("=====================================")


def display_menu():
    print("\n" + "=" * 42)
    print("          BANK MANAGEMENT SYSTEM")
    print("=" * 42)
    print("1. Create New Account")
    print("2. Deposit Money")
    print("3. Withdraw Money")
    print("4. View Account Balance")
    print("5. Exit")
    print("=" * 42)


def main():
    initialize_database()
    print("Welcome to Bank Management System!")
    while True:
        display_menu()
        choice = input("Enter your choice (1-5): ").strip()

        if choice == "1":
            create_account()
        elif choice == "2":
            deposit_money()
        elif choice == "3":
            withdraw_money()
        elif choice == "4":
            view_balance()
        elif choice == "5":
            print("\nThank you for using Bank Management System!")
            print("Have a nice day.")
            break
        else:
            print("Invalid choice. Please select a number from 1 to 5.")


if __name__ == "__main__":
    main()
