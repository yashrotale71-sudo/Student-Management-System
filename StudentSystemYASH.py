PS D:\Mini Project 1> git status
git : The term 'git' is not recognized as the name of a cmdlet, 
function, script file, or operable program. Check the spelling of 
the name, or if a path was included, verify that the path is correct 
and try again.
At line:1 char:1
+ git status
+ ~~~
    + CategoryInfo          : ObjectNotFound: (git:String) [], Comma 
   ndNotFoundException
    + FullyQualifiedErrorId : CommandNotFoundException
 
PS D:\Mini Project 1> import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

FILE_NAME = "students.xlsx"
HEADERS = ["Roll No", "Name", "Age", "Course", "Phone"]

students = []   # each student is a dictionary: {"roll": ..., "name": ..., "age": ..., "course": ..., "phone": ...}


# ---------- Excel functions ----------

def load_from_excel():
   # read all students from the Excel file when the program starts
   if not os.path.exists(FILE_NAME):
      return
   wb = load_workbook(FILE_NAME)
   ws = wb.active
   for row in ws.iter_rows(min_row=2, values_only=True):   # skip header row
      if row[0] is None:
         continue
      # older files have no Phone column, so use "" if it is missing
      phone = str(row[4]) if len(row) > 4 and row[4] is not None else ""
      students.append({"roll": str(row[0]), "name": str(row[1]),
                       "age": str(row[2]), "course": str(row[3]),
                       "phone": phone})


def save_to_excel():
   # write the whole students list into the Excel file
   wb = Workbook()
   ws = wb.active
   ws.title = "Students"
   ws.append(HEADERS)
   for cell in ws[1]:
      cell.font = Font(name="Arial", bold=True)
   for s in students:
      ws.append([s["roll"], s["name"], s["age"], s["course"], s["phone"]])
   for row in ws.iter_rows(min_row=2):
      for cell in row:
         cell.font = Font(name="Arial")
   ws.column_dimensions["A"].width = 10
   ws.column_dimensions["B"].width = 25
   ws.column_dimensions["C"].width = 8
   ws.column_dimensions["D"].width = 20
   ws.column_dimensions["E"].width = 15
   try:
      wb.save(FILE_NAME)
   except PermissionError:
      print("could not save! close students.xlsx in Excel and try again.")


def open_excel():
   # open students.xlsx in Excel; create a blank one with headers if needed
   if not os.path.exists(FILE_NAME):
      save_to_excel()   # students list is empty, so this saves only the headers
   try:
      os.startfile(FILE_NAME)
      print("opening students.xlsx in Excel...")
   except OSError:
      print("could not open Excel. is it installed?")


# ---------- SMS functions ----------

def find_student(roll):
   for s in students:
      if s["roll"] == roll:
         return s
   return None


def add():
   print("\n--- Add New Student ---")
   roll = input("enter roll number: ")
   if find_student(roll) is not None:
      print("a student with this roll number already exists!")
      return
   name = input("enter name: ")
   age = input("enter age: ")
   course = input("enter course: ")
   phone = input("enter phone number: ")
   if not phone.isdigit() or len(phone) != 10:
      print("phone number must be 10 digits!")
      return
   students.append({"roll": roll, "name": name, "age": age, "course": course, "phone": phone})
   save_to_excel()
   print("student added and saved to Excel!")


def update():
   print("\n--- Update Student ---")
   roll = input("enter roll number to update: ")
   s = find_student(roll)
   if s is None:
      print("student not found!")
      return
   print("press Enter to keep the old value")
   name = input(f"new name ({s['name']}): ")
   age = input(f"new age ({s['age']}): ")
   course = input(f"new course ({s['course']}): ")
   phone = input(f"new phone ({s['phone']}): ")
   if name:
      s["name"] = name
   if age:
      s["age"] = age
   if course:
      s["course"] = course
   if phone:
      if phone.isdigit() and len(phone) == 10:
         s["phone"] = phone
      else:
         print("phone number must be 10 digits, kept the old one.")
   save_to_excel()
   print("student updated in Excel!")


def view():
   print("\n--- All Students ---")
   if len(students) == 0:
      print("no students to show.")
      open_excel()
      return
   print(f"{'Roll':<10}{'Name':<20}{'Age':<6}{'Course':<15}{'Phone':<12}")
   print("-" * 63)
   for s in students:
      print(f"{s['roll']:<10}{s['name']:<20}{s['age']:<6}{s['course']:<15}{s['phone']:<12}")
   open_excel()


def delete():
   print("\n--- Delete Student ---")
   roll = input("enter roll number to delete: ")
   s = find_student(roll)
   if s is None:
      print("student not found!")
      return
   students.remove(s)
   save_to_excel()
   print("student deleted from Excel!")


def menu():
   while True:
      print("\n=====WELCOME TO SMS=====")
      print("1. Add new student")
      print("2. Update student")
      print("3. View students")
      print("4. Delete student")
      print("5. Exit")

      try:
         ch = int(input("enter your choice(1 to 5): "))
      except ValueError:
         print("please enter a number")
         continue

      if ch == 1:
         add()
      elif ch == 2:
         update()
      elif ch == 3:
         view()
      elif ch == 4:
         delete()
      elif ch == 5:
         print("thank you...")
         break
      else:
         print("enter valid choice")


load_from_excel()
menu()
