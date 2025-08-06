import shutil
import tkinter as tk
from tkinter import simpledialog, messagebox
import os

def copy_data_with_date():
    root = tk.Tk()
    root.withdraw()  # Hide the root window

    # Prompt user for date input
    date_str = simpledialog.askstring("Input Date", "Enter date (YYYYMMDD):")
    if not date_str or not date_str.isdigit() or len(date_str) != 8:
        messagebox.showerror("Invalid Input", "Please enter the date in YYYYMMDD format.")
        return

    src_file = 'data.xlsx'
    dest_file = f'mouse_history_{date_str}.xlsx'

    if not os.path.exists(src_file):
        messagebox.showerror("Error", f"Source file '{src_file}' not found.")
        return
    if os.path.exists(dest_file):
        messagebox.showerror("Error", f"File '{dest_file}' already exists.")
        return

    shutil.copy2(src_file, dest_file)
    messagebox.showinfo("Success", f"Copied '{src_file}' to '{dest_file}'.")

if __name__ == '__main__':
    copy_data_with_date()