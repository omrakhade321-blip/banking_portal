from openpyxl import Workbook, load_workbook
import os

FILE_NAME = "banking_info.xlsx"


def create_file():
    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.append(["Name", "Contact", "Email", "Balance"])
        wb.save(FILE_NAME)


def add_customer():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    name = input("Enter Name: ")
    contact = input("Enter Contact Number: ")
    email = input("Enter Email: ")
    amount = float(input("Enter Opening Balance: "))

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] == contact:
            print("Customer already exists!")
            wb.close()
            return

    ws.append([name, contact, email, amount])
    wb.save(FILE_NAME)
    wb.close()
    print("Customer Added Successfully!")


def deposit_money():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    contact = input("Enter Contact Number: ")
    deposit = float(input("Enter Deposit Amount: "))

    for row in ws.iter_rows(min_row=2):
        if row[1].value == contact:
            row[3].value += deposit
            wb.save(FILE_NAME)
            wb.close()
            print("Amount Deposited Successfully!")
            print("Updated Balance:", row[3].value)
            return

    wb.close()
    print("Customer not found!")


def view_balance():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    contact = input("Enter Contact Number: ")

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] == contact:
            print("Current Balance:", row[3])
            wb.close()
            return

    wb.close()
    print("Customer not found!")


def view_details():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    contact = input("Enter Contact Number: ")

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] == contact:
            print("\n----- Customer Details -----")
            print("Name:", row[0])
            print("Contact:", row[1])
            print("Email:", row[2])
            print("Balance:", row[3])
            wb.close()
            return

    wb.close()
    print("Customer not found!")


def menu():
    create_file()

    while True:
        print("\n----- ONLINE BANKING PORTAL -----")
        print("1. Add Customer")
        print("2. Deposit Money")
        print("3. View Balance")
        print("4. View Details")
        print("5. Exit")

        choice = input("Enter Your Choice: ")

        if choice == "1":
            add_customer()
        if choice == "2":
            deposit_money()
        if choice == "3":
            view_balance()
        if choice == "4":
            view_details()
        if choice == "5":
            print("Thank you for using Banking Portal!")

menu()
