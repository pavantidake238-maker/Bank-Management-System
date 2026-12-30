# Bank Management System (BMS)

A menu-driven Python mini project that stores customer accounts and balances in an Excel workbook using OpenPyXL.

## Features
- Create an account with name, 10-digit contact number, address and initial balance
- Prevent duplicate contact numbers
- Automatically generate unique account numbers
- Deposit money and update the Excel balance
- Withdraw money with insufficient-balance protection
- View customer and account details using the contact number
- Validate menu choices and monetary inputs
- Keep records in Excel after the application is closed

## Requirements
- Python 3.9 or later
- OpenPyXL

## How to run
1. Extract the project ZIP.
2. Open the extracted `Bank_Management_System` folder in VS Code or Command Prompt.
3. Install the required library:
   ```bash
   pip install -r requirements.txt
   ```
4. Run:
   ```bash
   python bank_management_system.py
   ```

## Excel database
The project uses `bank_database.xlsx`, with these columns:
`Account Number`, `Customer Name`, `Contact Number`, `Address`, `Balance`.

The workbook supplied with the project includes the sample records from the provided database. New accounts and balance changes are saved to this same workbook.

## Demo test data
The supplied workbook contains:
- Rahul Patil — contact `9876543210` — balance ₹5000
- Priya Sharma — contact `9876543211` — balance ₹8000

Try option 4 with either contact number to view the account. Try a deposit or withdrawal to see the Excel balance update.

## Important
This is an educational mini project, not a real banking system. It does not implement authentication, encryption, transaction history, or production-grade security.
