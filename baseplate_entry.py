import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook

EXCEL_FILE = 'data.xlsx'
MINISCOPE_SHEET = 'df16 miniscope'

class BaseplateEntryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Baseplate Data Entry")
        self.root.geometry("600x500")
        
        # Initialize data structures
        self.experimental_ids = []
        self.selected_mice = []
        self.current_mouse_index = 0
        self.baseplate_data = {}
        
        # Load experimental IDs
        self.load_experimental_ids()
        
        # Setup notebook interface
        self.notebook = ttk.Notebook(root)
        self.selection_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.selection_tab, text="Select Animals")
        self.notebook.pack(fill='both', expand=True)
        
        self.setup_selection_tab()
    
    def load_experimental_ids(self):
        """Load experimental IDs from Excel file"""
        try:
            wb = load_workbook(EXCEL_FILE)
            if MINISCOPE_SHEET not in wb.sheetnames:
                messagebox.showerror("Error", f"'{MINISCOPE_SHEET}' sheet not found!")
                return
            
            sheet = wb[MINISCOPE_SHEET]
            headers = [str(cell.value).lower() for cell in sheet[1] if cell.value]
            
            if 'experimental_id' not in headers:
                messagebox.showerror("Error", "experimental_id column not found!")
                return
            
            exp_id_idx = headers.index('experimental_id')
            self.experimental_ids = [row[exp_id_idx] for row in sheet.iter_rows(
                min_row=2, values_only=True) if row and len(row) > exp_id_idx and row[exp_id_idx]
            ]
            
        except Exception as e:
            messagebox.showerror("Error", f"Error loading data: {e}")
    
    def setup_selection_tab(self):
        """Setup animal selection interface"""
        ttk.Label(self.selection_tab, 
                 text="Select Animals for Baseplate Entry (Ctrl+Click for multiple):",
                 font=("Arial", 10, "bold")).grid(row=0, column=0, columnspan=3, pady=10)
        
        # Listbox with scrollbar
        list_frame = ttk.Frame(self.selection_tab)
        list_frame.grid(row=1, column=0, columnspan=3, padx=10, pady=5, sticky="nsew")
        
        self.mice_listbox = tk.Listbox(list_frame, selectmode="extended", height=15, width=50)
        self.mice_listbox.pack(side="left", fill="both", expand=True)
        
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.mice_listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.mice_listbox.config(yscrollcommand=scrollbar.set)
        
        # Populate listbox
        for exp_id in self.experimental_ids:
            self.mice_listbox.insert(tk.END, exp_id)
        
        # Start button
        ttk.Button(self.selection_tab, text="Start Baseplate Entry", 
                  command=self.start_baseplate_entry).grid(row=2, column=1, pady=15)
    
    def start_baseplate_entry(self):
        """Begin entry process for selected mice"""
        selected_indices = self.mice_listbox.curselection()
        if not selected_indices:
            messagebox.showerror("Error", "Please select at least one animal!")
            return
        
        self.selected_mice = [self.experimental_ids[i] for i in selected_indices]
        self.current_mouse_index = 0
        self.baseplate_data = {}
        self.show_baseplate_form()
    
    def show_baseplate_form(self):
        """Show form for current mouse"""
        # Clear previous tabs
        for widget in self.notebook.winfo_children():
            if widget != self.selection_tab:
                widget.destroy()
        
        current_mouse = self.selected_mice[self.current_mouse_index]
        self.baseplate_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.baseplate_tab, 
                         text=f"Baseplate: {current_mouse} ({self.current_mouse_index+1}/{len(self.selected_mice)})")
        self.notebook.select(self.baseplate_tab)
        
        # Header
        ttk.Label(self.baseplate_tab, 
                 text=f"Baseplate Data for: {current_mouse}",
                 font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=3, pady=10)
        
        # Date field
        ttk.Label(self.baseplate_tab, text="Date:").grid(row=1, column=0, padx=10, pady=5, sticky="e")
        self.date_entry = ttk.Entry(self.baseplate_tab, width=15)
        self.date_entry.grid(row=1, column=1, padx=10, pady=5, sticky="w")
        
        # DV field
        ttk.Label(self.baseplate_tab, text="DV:").grid(row=2, column=0, padx=10, pady=5, sticky="e")
        self.dv_entry = ttk.Entry(self.baseplate_tab, width=15)
        self.dv_entry.grid(row=2, column=1, padx=10, pady=5, sticky="w")
        
        # Signal slider
        ttk.Label(self.baseplate_tab, text="Signal (0-4):").grid(row=3, column=0, padx=10, pady=5, sticky="e")
        signal_frame = ttk.Frame(self.baseplate_tab)
        signal_frame.grid(row=3, column=1, padx=10, pady=5, sticky="w")
        
        self.signal_var = tk.DoubleVar(value=0.0)
        self.signal_scale = tk.Scale(signal_frame, from_=0, to=4, resolution=0.5, 
                                    orient="horizontal", variable=self.signal_var,
                                    length=200, showvalue=0)
        self.signal_scale.pack(side="left")
        ttk.Label(signal_frame, textvariable=self.signal_var, width=3).pack(side="left", padx=5)
        
        # Miniscope buttons
        ttk.Label(self.baseplate_tab, text="Miniscope:").grid(row=4, column=0, padx=10, pady=5, sticky="e")
        miniscope_frame = ttk.Frame(self.baseplate_tab)
        miniscope_frame.grid(row=4, column=1, padx=10, pady=5, sticky="w")
        
        self.miniscope_var = tk.StringVar()
        ttk.Button(miniscope_frame, text="1", width=3, 
                  command=lambda: self.miniscope_var.set("1")).pack(side="left", padx=2)
        ttk.Button(miniscope_frame, text="2", width=3, 
                  command=lambda: self.miniscope_var.set("2")).pack(side="left", padx=2)
        ttk.Label(miniscope_frame, textvariable=self.miniscope_var, width=3).pack(side="left", padx=5)
        
        # Notes (large text area)
        ttk.Label(self.baseplate_tab, text="Notes:").grid(row=5, column=0, padx=10, pady=5, sticky="ne")
        self.notes_text = tk.Text(self.baseplate_tab, height=6, width=40)
        self.notes_text.grid(row=5, column=1, columnspan=2, padx=10, pady=5, sticky="nsew")
        
        # Navigation buttons
        button_frame = ttk.Frame(self.baseplate_tab)
        button_frame.grid(row=6, column=0, columnspan=3, pady=20)
        
        if self.current_mouse_index > 0:
            ttk.Button(button_frame, text="← Previous", 
                      command=self.previous_mouse).pack(side="left", padx=10)
        
        btn_text = "Save & Next" if self.current_mouse_index < len(self.selected_mice)-1 else "Save & Finish"
        ttk.Button(button_frame, text=btn_text, 
                  command=self.save_and_next).pack(side="left", padx=10)
        
        ttk.Button(button_frame, text="Cancel", 
                  command=self.cancel_entry).pack(side="left", padx=10)
        
        # Load existing data if available
        if current_mouse in self.baseplate_data:
            data = self.baseplate_data[current_mouse]
            self.date_entry.delete(0, tk.END)
            self.date_entry.insert(0, data.get('baseplate_date', ''))
            self.dv_entry.delete(0, tk.END)
            self.dv_entry.insert(0, data.get('baseplate_dv', ''))
            self.signal_var.set(float(data.get('baseplate_signal', 0)))
            self.miniscope_var.set(data.get('baseplate_miniscope', ''))
            self.notes_text.delete("1.0", tk.END)
            self.notes_text.insert("1.0", data.get('baseplate_notes', ''))
    
    def save_and_next(self):
        """Save data and proceed to next mouse"""
        current_mouse = self.selected_mice[self.current_mouse_index]
        
        # Validate required fields
        if not self.date_entry.get():
            messagebox.showerror("Error", "Date is required!")
            return
        
        # Save data
        self.baseplate_data[current_mouse] = {
            'baseplate_date': self.date_entry.get(),
            'baseplate_dv': self.dv_entry.get(),
            'baseplate_signal': str(self.signal_var.get()),
            'baseplate_miniscope': self.miniscope_var.get(),
            'baseplate_notes': self.notes_text.get("1.0", tk.END).strip()
        }
        
        # Move to next mouse or finish
        self.current_mouse_index += 1
        if self.current_mouse_index < len(self.selected_mice):
            self.show_baseplate_form()
        else:
            self.finish_entry()
    
    def previous_mouse(self):
        """Return to previous mouse"""
        if self.current_mouse_index > 0:
            # Save current data
            current_mouse = self.selected_mice[self.current_mouse_index]
            self.baseplate_data[current_mouse] = {
                'baseplate_date': self.date_entry.get(),
                'baseplate_dv': self.dv_entry.get(),
                'baseplate_signal': str(self.signal_var.get()),
                'baseplate_miniscope': self.miniscope_var.get(),
                'baseplate_notes': self.notes_text.get("1.0", tk.END).strip()
            }
            
            # Go to previous mouse
            self.current_mouse_index -= 1
            self.show_baseplate_form()
    

    def cancel_entry(self):
        """Cancel entry process immediately and return to selection screen."""
        self.current_mouse_index = 0
        self.baseplate_data = {}
        self.selected_mice = []
        for widget in self.notebook.winfo_children():
            if widget != self.selection_tab:
                widget.destroy()
        self.notebook.select(self.selection_tab)
    
    def finish_entry(self):
        """Save all data to Excel"""
        try:
            wb = load_workbook(EXCEL_FILE)
            sheet = wb[MINISCOPE_SHEET]
            headers = [str(cell.value).lower() for cell in sheet[1] if cell.value]
            
            # Prepare column indices
            fields = ['baseplate_date', 'baseplate_dv', 'baseplate_signal', 
                     'baseplate_miniscope', 'baseplate_notes']
            col_indices = {}
            
            for field in fields:
                if field in headers:
                    col_indices[field] = headers.index(field)
                else:
                    # Add new column
                    new_col = len(headers) + 1
                    sheet.cell(row=1, column=new_col, value=field)
                    col_indices[field] = new_col - 1  # 0-based index
                    headers.append(field)
            
            # Update data
            for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
                exp_id = row[headers.index('experimental_id')] if row else None
                if exp_id in self.baseplate_data:
                    data = self.baseplate_data[exp_id]
                    for field, value in data.items():
                        if field in col_indices:
                            sheet.cell(row=row_idx, column=col_indices[field]+1, value=value)
            
            wb.save(EXCEL_FILE)
            messagebox.showinfo("Success", "Baseplate data saved successfully!")
            self.cancel_entry()  # Return to selection screen
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save data: {e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = BaseplateEntryApp(root)
    root.mainloop()
