import tkinter as tk
from tkinter import messagebox
import openpyxl
from openpyxl import Workbook

def save_to_excel(Id,Name,Branch,Age,Grade,Email,Phoneno,Address):
    try:
        # Load or create an Excel workbook
        wb = openpyxl.load_workbook('student_info.xlsx')
    except FileNotFoundError:
        wb = Workbook()

    # Select the default sheet
    sheet = wb.active

    # Append new data to the sheet
    sheet.append([Id, Name, Branch, Age, Grade, Email, Phoneno, Address])

    # Save the workbook
    wb.save('student_info.xlsx')
    messagebox.showinfo("Success", "Student information saved successfully!")

def submit_form():
    Id = Id_entry.get()
    Name = Name_entry.get()
    Branch = Branch_entry.get()
    Age = Age_entry.get()
    Grade = Grade_entry.get()
    Email = Email_entry.get()
    Phoneno = Phoneno_entry.get()
    Address = Address_entry.get()

    if not Id or not Name or not Branch or not Age or not Grade or not Email or not Phoneno or not Address:
        messagebox.showwarning("Warning", "Please fill in all fields.")
        return

    save_to_excel(Id,Name,Branch,Age,Grade,Email,Phoneno,Address)

    # Clear the form after submission
    Id_entry.delete(0, tk.END)
    Name_entry.delete(0, tk.END)
    Branch_entry.delete(0, tk.END)
    Age_entry.delete(0, tk.END)
    Grade_entry.delete(0, tk.END)
    Email_entry.delete(0, tk.END)
    Phoneno_entry.delete(0, tk.END)
    Address_entry.delete(0, tk.END)

# Create the main window
root = tk.Tk()
root.title("Student Information Collection")

# Create labels and entry fields
Id_label = tk.Label(root, text="Id:")
Id_label.grid(row=0, column=0, padx=10, pady=10)
Id_entry = tk.Entry(root)
Id_entry.grid(row=0, column=1, padx=10, pady=10)

Name_label = tk.Label(root, text="Name:")
Name_label.grid(row=1, column=0, padx=10, pady=10)
Name_entry = tk.Entry(root)
Name_entry.grid(row=1, column=1, padx=10, pady=10)

Branch_label = tk.Label(root, text="Branch:")
Branch_label.grid(row=2, column=0, padx=10, pady=10)
Branch_entry = tk.Entry(root)
Branch_entry.grid(row=2, column=1, padx=10, pady=10)

Age_label = tk.Label(root, text="Age:")
Age_label.grid(row=3, column=0, padx=10, pady=10)
Age_entry = tk.Entry(root)
Age_entry.grid(row=3, column=1, padx=10, pady=10)

Grade_label = tk.Label(root, text="Grade:")
Grade_label.grid(row=4, column=0, padx=10, pady=10)
Grade_entry = tk.Entry(root)
Grade_entry.grid(row=4, column=1, padx=10, pady=10)

Email_label = tk.Label(root, text="Email:")
Email_label.grid(row=5, column=0, padx=10, pady=10)
Email_entry = tk.Entry(root)
Email_entry.grid(row=5, column=1, padx=10, pady=10)

Phoneno_label = tk.Label(root, text="Phoneno:")
Phoneno_label.grid(row=6, column=0, padx=10, pady=10)
Phoneno_entry = tk.Entry(root)
Phoneno_entry.grid(row=6, column=1, padx=10, pady=10)

Address_label = tk.Label(root, text="Address:")
Address_label.grid(row=7, column=0, padx=10, pady=10)
Address_entry = tk.Entry(root)
Address_entry.grid(row=7, column=1, padx=10, pady=10)

# Create submit button
submit_button = tk.Button(root, text="Submit", command=submit_form)
submit_button.grid(row=8, column=0, columnspan=2, pady=10)

# Start the Tkinter event loop
root.mainloop()
