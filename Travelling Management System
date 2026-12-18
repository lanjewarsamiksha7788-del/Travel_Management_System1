import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import Workbook, load_workbook
import os
from datetime import datetime

FILE = "travel_records.xlsx"

# Create Excel File
if not os.path.exists(FILE):
    wb = Workbook()
    ws = wb.active
    ws.title = "Bookings"
    ws.append([
        "Customer Name",
        "Destination",
        "Travel Date",
        "Amount"
    ])
    wb.save(FILE)


# Main Window
root = tk.Tk()
root.title("Travel Booking Management System")
root.geometry("800x600")
root.configure(bg="#EAF2F8")


# Heading
tk.Label(
    root,
    text="TRAVEL BOOKING MANAGEMENT SYSTEM",
    font=("Arial", 18, "bold"),
    bg="#1B4F72",
    fg="white",
    pady=15
).pack(fill="x")


# Input Frame
frame = tk.LabelFrame(
    root,
    text="Booking Details",
    font=("Arial", 13, "bold"),
    bg="white",
    padx=15,
    pady=15
)
frame.pack(fill="x", padx=20, pady=15)


# Labels and Entry Fields
tk.Label(frame, text="Customer Name:", bg="white").grid(
    row=0, column=0, padx=10, pady=10
)
name_entry = tk.Entry(frame, width=25)
name_entry.grid(row=0, column=1)

tk.Label(frame, text="Destination:", bg="white").grid(
    row=0, column=2, padx=10, pady=10
)
destination_entry = tk.Entry(frame, width=25)
destination_entry.grid(row=0, column=3)

tk.Label(frame, text="Travel Date:", bg="white").grid(
    row=1, column=0, padx=10, pady=10
)
date_entry = tk.Entry(frame, width=25)
date_entry.grid(row=1, column=1)

tk.Label(frame, text="Amount:", bg="white").grid(
    row=1, column=2, padx=10, pady=10
)
amount_entry = tk.Entry(frame, width=25)
amount_entry.grid(row=1, column=3)


# Get Data
def get_data():
    name = name_entry.get().strip()
    destination = destination_entry.get().strip()
    date = date_entry.get().strip()
    amount = amount_entry.get().strip()

    if not name or not destination or not date or not amount:
        messagebox.showwarning("Warning", "Fill all fields!")
        return None

    try:
        datetime.strptime(date, "%d-%m-%Y")
        amount = float(amount)

        if amount <= 0:
            raise ValueError

    except ValueError:
        messagebox.showerror(
            "Error",
            "Enter valid date (DD-MM-YYYY) and amount!"
        )
        return None

    return [name, destination, date, amount]


# Clear Fields
def clear_fields():
    name_entry.delete(0, tk.END)
    destination_entry.delete(0, tk.END)
    date_entry.delete(0, tk.END)
    amount_entry.delete(0, tk.END)
    search_entry.delete(0, tk.END)
    tree.selection_remove(tree.selection())
    view_records()


# Add Record
def add_record():
    data = get_data()

    if data is None:
        return

    wb = load_workbook(FILE)
    ws = wb.active
    ws.append(data)
    wb.save(FILE)
    wb.close()

    messagebox.showinfo("Success", "Record Added Successfully!")
    clear_fields()


# View Records
def view_records():
    for item in tree.get_children():
        tree.delete(item)

    wb = load_workbook(FILE)
    ws = wb.active

    for row_no, row in enumerate(
        ws.iter_rows(min_row=2, values_only=True), start=2
    ):
        tree.insert(
            "",
            "end",
            iid=str(row_no),
            values=row
        )

    wb.close()


# Search Record
def search_record():
    search = search_entry.get().strip().lower()

    for item in tree.get_children():
        tree.delete(item)

    wb = load_workbook(FILE)
    ws = wb.active

    for row_no, row in enumerate(
        ws.iter_rows(min_row=2, values_only=True), start=2
    ):
        if any(search in str(value).lower() for value in row):
            tree.insert(
                "",
                "end",
                iid=str(row_no),
                values=row
            )

    wb.close()


# Select Record
def select_record(event):
    selected = tree.selection()

    if selected:
        values = tree.item(selected[0], "values")

        name_entry.delete(0, tk.END)
        destination_entry.delete(0, tk.END)
        date_entry.delete(0, tk.END)
        amount_entry.delete(0, tk.END)

        name_entry.insert(0, values[0])
        destination_entry.insert(0, values[1])
        date_entry.insert(0, values[2])
        amount_entry.insert(0, values[3])


# Update Record
def update_record():
    selected = tree.selection()

    if not selected:
        messagebox.showwarning("Warning", "Select a record!")
        return

    data = get_data()

    if data is None:
        return

    row_no = int(selected[0])

    wb = load_workbook(FILE)
    ws = wb.active

    for col, value in enumerate(data, start=1):
        ws.cell(row=row_no, column=col, value=value)

    wb.save(FILE)
    wb.close()

    messagebox.showinfo("Success", "Record Updated!")
    clear_fields()


# Delete Record
def delete_record():
    selected = tree.selection()

    if not selected:
        messagebox.showwarning("Warning", "Select a record!")
        return

    confirm = messagebox.askyesno(
        "Confirm", "Delete this record?"
    )

    if confirm:
        row_no = int(selected[0])

        wb = load_workbook(FILE)
        ws = wb.active

        ws.delete_rows(row_no, 1)

        wb.save(FILE)
        wb.close()

        messagebox.showinfo("Success", "Record Deleted!")
        clear_fields()


# Button Frame
button_frame = tk.Frame(root, bg="#EAF2F8")
button_frame.pack(pady=10)


tk.Button(
    button_frame, text="Add Record",
    command=add_record, bg="green", fg="white",
    width=13
).grid(row=0, column=0, padx=5)

tk.Button(
    button_frame, text="View Records",
    command=view_records, bg="blue", fg="white",
    width=13
).grid(row=0, column=1, padx=5)

tk.Button(
    button_frame, text="Update Record",
    command=update_record, bg="orange", fg="white",
    width=13
).grid(row=0, column=2, padx=5)

tk.Button(
    button_frame, text="Delete Record",
    command=delete_record, bg="red", fg="white",
    width=13
).grid(row=0, column=3, padx=5)

tk.Button(
    button_frame, text="Clear Fields",
    command=clear_fields, bg="gray", fg="white",
    width=13
).grid(row=0, column=4, padx=5)


# Search Frame
search_frame = tk.Frame(root, bg="#EAF2F8")
search_frame.pack(pady=10)

tk.Label(
    search_frame,
    text="Search:",
    font=("Arial", 12, "bold"),
    bg="#EAF2F8"
).pack(side="left", padx=5)

search_entry = tk.Entry(search_frame, width=30)
search_entry.pack(side="left", padx=5)

tk.Button(
    search_frame,
    text="Search Record",
    command=search_record,
    bg="#2874A6",
    fg="white"
).pack(side="left", padx=5)


# Treeview Table
table_frame = tk.Frame(root)
table_frame.pack(fill="both", expand=True, padx=20, pady=15)

columns = (
    "Customer Name",
    "Destination",
    "Travel Date",
    "Amount"
)

tree = ttk.Treeview(
    table_frame,
    columns=columns,
    show="headings"
)

for col in columns:
    tree.heading(col, text=col)
    tree.column(col, width=170, anchor="center")

tree.pack(fill="both", expand=True)

tree.bind("<<TreeviewSelect>>", select_record)


# Display Records
view_records()

# Run Application
root.mainloop()
