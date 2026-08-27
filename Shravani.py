from openpyxl import Workbook, load_workbook
import os

FILE = "students.xlsx"

# Create Excel file if it doesn't exist
if not os.path.exists(FILE):
    wb = Workbook()
    ws = wb.active
    ws.title = "Students"
    ws.append(["Roll No", "Name", "Branch", "Marks"])
    wb.save(FILE)


def add_student():
    roll = input("Enter Roll No: ")
    name = input("Enter Name: ")
    branch = input("Enter Branch: ")
    marks = input("Enter Marks: ")

    wb = load_workbook(FILE)
    ws = wb["Students"]

    ws.append([roll, name, branch, marks])
    wb.save(FILE)

    print("Student added successfully!")


def view_students():
    wb = load_workbook(FILE)
    ws = wb["Students"]

    for row in ws.iter_rows(values_only=True):
        print(row)


while True:
    print("\n--- STUDENT MANAGEMENT SYSTEM ---")
    print("1. Add Student")
    print("2. View Students")
    print("3. Exit")

    choice = input("Enter your choice: ")

    if choice == "1":
        add_student()

    elif choice == "2":
        view_students()

    elif choice == "3":
        print("Thank you!")
        break

    else:
        print("Invalid choice!")
