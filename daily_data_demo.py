import tkinter as tk
from tkinter import messagebox, ttk
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
import os

FILE_NAME = "data.xlsx"

# ----------------- Initialize Excel file -----------------
def initialize_excel():
    if not os.path.exists(FILE_NAME):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        ws.append(["Serial", "Name", "Amount", "Date", "Location"])
        for col in ['A', 'B', 'C', 'D', 'E']:
            ws.column_dimensions[col].width = 20
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        wb.save(FILE_NAME)

initialize_excel()

# ----------------- Save Data Function -----------------
def save_data():
    serial = entry_serial.get()
    name = entry_name.get()
    amount = entry_amount.get()
    date = entry_date.get()
    location = entry_location.get()

    if not (serial and name and amount and date and location):
        messagebox.showerror("Error", "All fields are required!")
        return

    try:
        serial = int(serial)
    except ValueError:
        messagebox.showerror("Error", "Serial Number must be an integer!")
        return

    wb = openpyxl.load_workbook(FILE_NAME)
    ws = wb["Data"]

    existing_serials = [row[0].value for row in ws.iter_rows(min_row=2)]
    if serial in existing_serials:
        messagebox.showwarning("Warning", f"Serial Number {serial} already exists!")
        return

    ws.append([serial, name, amount, date, location])

    wb.save(FILE_NAME)
    messagebox.showinfo("Success", f"Data saved successfully with Serial {serial}!")

    for entry in [entry_serial, entry_name, entry_amount, entry_date, entry_location]:
        entry.delete(0, tk.END)
    entry_serial.focus_set()

# ----------------- Rewrite Data Function -----------------
def rewrite_data():
    serial_to_rewrite = entry_rewrite_serial.get()
    if not serial_to_rewrite:
        messagebox.showerror("Error", "Please enter a serial number to rewrite!")
        return

    try:
        serial_to_rewrite = int(serial_to_rewrite)
    except ValueError:
        messagebox.showerror("Error", "Serial Number must be an integer!")
        return

    wb = openpyxl.load_workbook(FILE_NAME)
    ws = wb["Data"]
    
    found_row = None
    for row in ws.iter_rows(min_row=2):
        if row[0].value == serial_to_rewrite:
            found_row = row
            break
            
    if found_row:
        # Load data into entry fields
        entry_rewrite_serial.delete(0, tk.END)
        entry_rewrite_name.delete(0, tk.END)
        entry_rewrite_amount.delete(0, tk.END)
        entry_rewrite_date.delete(0, tk.END)
        entry_rewrite_location.delete(0, tk.END)
        
        entry_rewrite_serial.insert(0, found_row[0].value)
        entry_rewrite_name.insert(0, found_row[1].value)
        entry_rewrite_amount.insert(0, found_row[2].value)
        entry_rewrite_date.insert(0, found_row[3].value)
        entry_rewrite_location.insert(0, found_row[4].value)

        messagebox.showinfo("Found", "Data loaded for editing. Please make your changes.")
    else:
        messagebox.showerror("Not Found", f"Serial number {serial_to_rewrite} not found.")

def save_rewritten_data():
    serial = entry_rewrite_serial.get()
    name = entry_rewrite_name.get()
    amount = entry_rewrite_amount.get()
    date = entry_rewrite_date.get()
    location = entry_rewrite_location.get()

    if not (serial and name and amount and date and location):
        messagebox.showerror("Error", "All fields are required!")
        return
    
    try:
        serial = int(serial)
    except ValueError:
        messagebox.showerror("Error", "Serial Number must be an integer!")
        return

    wb = openpyxl.load_workbook(FILE_NAME)
    ws = wb["Data"]
    
    for row in ws.iter_rows(min_row=2):
        if row[0].value == serial:
            row[1].value = name
            row[2].value = amount
            row[3].value = date
            row[4].value = location
            break
            
    wb.save(FILE_NAME)
    messagebox.showinfo("Success", f"Data for Serial {serial} successfully updated!")
    
    # Clear fields after saving
    for entry in [entry_rewrite_serial, entry_rewrite_name, entry_rewrite_amount, entry_rewrite_date, entry_rewrite_location]:
        entry.delete(0, tk.END)

# ----------------- Read/Search Data Functions -----------------
def display_data(title, data_rows):
    if not data_rows:
        messagebox.showinfo("No Data", "No data to display.")
        return

    display_window = tk.Toplevel(root)
    display_window.title(title)
    display_window.geometry("800x600")
    
    tree = ttk.Treeview(display_window, columns=("Serial", "Name", "Amount", "Date", "Location"), show="headings")
    tree.pack(fill="both", expand=True, padx=10, pady=10)
    
    tree.heading("Serial", text="Serial")
    tree.heading("Name", text="Name")
    tree.heading("Amount", text="Amount")
    tree.heading("Date", text="Date")
    tree.heading("Location", text="Location")
    
    # Set column widths
    tree.column("Serial", width=80)
    tree.column("Name", width=150)
    tree.column("Amount", width=100)
    tree.column("Date", width=120)
    tree.column("Location", width=150)
    
    for row in data_rows:
        tree.insert("", "end", values=row)

    scrollbar = ttk.Scrollbar(tree, orient=tk.VERTICAL, command=tree.yview)
    tree.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side="right", fill="y")
    
def read_all_data():
    if not os.path.exists(FILE_NAME):
        messagebox.showerror("Error", "Data file not found!")
        return
    
    wb = openpyxl.load_workbook(FILE_NAME)
    ws = wb["Data"]
    
    data = [row for row in ws.iter_rows(min_row=2, values_only=True)]
    if data:
        display_data("All Daily Data", data)
    else:
        messagebox.showinfo("Empty File", "The Excel file is currently empty.")

def search_data():
    serial_to_search = entry_search.get()
    if not serial_to_search:
        messagebox.showerror("Error", "Please enter a serial number to search!")
        return
    
    try:
        serial_to_search = int(serial_to_search)
    except ValueError:
        messagebox.showerror("Error", "Serial Number must be an integer!")
        return
    
    if not os.path.exists(FILE_NAME):
        messagebox.showerror("Error", "Data file not found!")
        return
        
    wb = openpyxl.load_workbook(FILE_NAME)
    ws = wb["Data"]
    
    found_row = None
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == serial_to_search:
            found_row = row
            break
            
    if found_row:
        display_data(f"Search Result for Serial {serial_to_search}", [found_row])
    else:
        messagebox.showinfo("Not Found", f"Serial number {serial_to_search} was not found.")
        
# ----------------- GUI Functions to switch frames -----------------
def show_frame(frame_name):
    frame_dict = {
        "main": main_frame,
        "entry": entry_frame,
        "rewrite": rewrite_frame,
        "search": search_frame,
    }
    for frame in frame_dict.values():
        frame.pack_forget()
    frame_dict[frame_name].pack(fill="both", expand=True)

# ----------------- Main GUI Setup -----------------
root = tk.Tk()
root.title("Daily Data Management System")
root.geometry("800x650")
root.configure(bg="#f0f8ff")

# Font styles
title_font = ("Arial", 24, "bold")
label_font = ("Verdana", 12, "bold")
entry_font = ("Verdana", 11)
button_font = ("Arial", 14, "bold")

# Main frame container
main_frame_container = tk.Frame(root, bg="#f0f8ff")
main_frame_container.pack(fill="both", expand=True, padx=20, pady=20)

# --- Main Menu Frame ---
main_frame = tk.Frame(main_frame_container, bg="white", relief="raised", bd=3)
tk.Label(main_frame, text="📊 Main Menu", font=title_font, bg="white", fg="#0078D7", pady=20).pack(pady=20)

btn_entry = tk.Button(main_frame, text="1. 📝 Data Entry", font=button_font, command=lambda: show_frame("entry"), width=30, height=2, bg="#5cb85c", fg="white", bd=0)
btn_read = tk.Button(main_frame, text="2. 📖 Read All Data", font=button_font, command=read_all_data, width=30, height=2, bg="#337ab7", fg="white", bd=0)
btn_rewrite = tk.Button(main_frame, text="3. ✏️ Rewrite Data", font=button_font, command=lambda: show_frame("rewrite"), width=30, height=2, bg="#f0ad4e", fg="white", bd=0)
btn_search = tk.Button(main_frame, text="4. 🔍 Search Data", font=button_font, command=lambda: show_frame("search"), width=30, height=2, bg="#5bc0de", fg="white", bd=0)
btn_exit = tk.Button(main_frame, text="5. ❌ Exit", font=button_font, command=root.destroy, width=30, height=2, bg="#d9534f", fg="white", bd=0)

btn_entry.pack(pady=10)
btn_read.pack(pady=10)
btn_rewrite.pack(pady=10)
btn_search.pack(pady=10)
btn_exit.pack(pady=10)

# --- Data Entry Frame ---
entry_frame = tk.Frame(main_frame_container, bg="white", relief="raised", bd=3)
tk.Label(entry_frame, text="📝 New Data Entry", font=title_font, bg="white", fg="#0078D7", pady=20).pack(pady=10)
entry_serial = tk.Entry(entry_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_name = tk.Entry(entry_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_amount = tk.Entry(entry_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_date = tk.Entry(entry_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_location = tk.Entry(entry_frame, font=entry_font, justify='left', bd=2, relief="sunken")

tk.Label(entry_frame, text="Serial Number:", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_serial.pack(pady=(0, 10))
tk.Label(entry_frame, text="Name:", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_name.pack(pady=(0, 10))
tk.Label(entry_frame, text="Amount:", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_amount.pack(pady=(0, 10))
tk.Label(entry_frame, text="Date (YYYY-MM-DD):", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_date.pack(pady=(0, 10))
tk.Label(entry_frame, text="Location:", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_location.pack(pady=(0, 10))

save_btn_entry = tk.Button(entry_frame, text="💾 Save Data", command=save_data, font=button_font, width=20, bg="#F39C12", fg="white")
save_btn_entry.pack(pady=20)
tk.Button(entry_frame, text="⬅️ Back to Menu", command=lambda: show_frame("main"), font=button_font, width=20).pack(pady=5)


# --- Rewrite Data Frame ---
rewrite_frame = tk.Frame(main_frame_container, bg="white", relief="raised", bd=3)
tk.Label(rewrite_frame, text="✏️ Rewrite Existing Data", font=title_font, bg="white", fg="#0078D7", pady=20).pack(pady=10)

tk.Label(rewrite_frame, text="Enter Serial Number to Edit:", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_rewrite_serial = tk.Entry(rewrite_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_rewrite_serial.pack(pady=(0, 10))

btn_load = tk.Button(rewrite_frame, text="Load Data", command=rewrite_data, font=("Arial", 12, "bold"), width=15, bg="#337ab7", fg="white")
btn_load.pack(pady=10)

tk.Label(rewrite_frame, text="Name:", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_rewrite_name = tk.Entry(rewrite_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_rewrite_name.pack(pady=(0, 10))

tk.Label(rewrite_frame, text="Amount:", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_rewrite_amount = tk.Entry(rewrite_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_rewrite_amount.pack(pady=(0, 10))

tk.Label(rewrite_frame, text="Date (YYYY-MM-DD):", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_rewrite_date = tk.Entry(rewrite_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_rewrite_date.pack(pady=(0, 10))

tk.Label(rewrite_frame, text="Location:", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_rewrite_location = tk.Entry(rewrite_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_rewrite_location.pack(pady=(0, 10))

btn_save_rewrite = tk.Button(rewrite_frame, text="✅ Save Changes", command=save_rewritten_data, font=button_font, width=20, bg="#5cb85c", fg="white")
btn_save_rewrite.pack(pady=20)
tk.Button(rewrite_frame, text="⬅️ Back to Menu", command=lambda: show_frame("main"), font=button_font, width=20).pack(pady=5)

# --- Search Frame ---
search_frame = tk.Frame(main_frame_container, bg="white", relief="raised", bd=3)
tk.Label(search_frame, text="🔍 Search Data", font=title_font, bg="white", fg="#0078D7", pady=20).pack(pady=10)
tk.Label(search_frame, text="Enter Serial Number to Search:", bg="white", font=label_font, fg="#2E86C1").pack(pady=(10, 0))
entry_search = tk.Entry(search_frame, font=entry_font, justify='left', bd=2, relief="sunken")
entry_search.pack(pady=(0, 10))

btn_search_data = tk.Button(search_frame, text="Search", command=search_data, font=button_font, width=20, bg="#5bc0de", fg="white")
btn_search_data.pack(pady=20)
tk.Button(search_frame, text="⬅️ Back to Menu", command=lambda: show_frame("main"), font=button_font, width=20).pack(pady=5)

# Start with main menu frame
show_frame("main")

root.mainloop()