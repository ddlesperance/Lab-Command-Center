import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook, Workbook

EXCEL_FILE = 'data.xlsx'
MINISCOPE_SHEET = 'df16 miniscope'

class InjectionEntryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Injection Data Entry")
        
        # Load existing experimental IDs
        self.experimental_ids = []
        self.load_experimental_ids()
        
        self.notebook = ttk.Notebook(root)
        self.injection_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.injection_tab, text="Injection Entry")
        self.notebook.pack(fill='both', expand=True)
        
        self.setup_injection_tab()
    
    def load_experimental_ids(self):
        """Load all experimental IDs from df16 miniscope sheet"""
        try:
            wb = load_workbook(EXCEL_FILE)
            if MINISCOPE_SHEET not in wb.sheetnames:
                messagebox.showerror("Error", f"'{MINISCOPE_SHEET}' sheet not found!")
                return
            
            sheet = wb[MINISCOPE_SHEET]
            headers = [str(cell.value) for cell in sheet[1] if cell.value]
            
            if 'experimental_id' not in headers:
                messagebox.showerror("Error", "experimental_id column not found!")
                return
            
            exp_id_idx = headers.index('experimental_id')
            
            self.experimental_ids = []
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if row and len(row) > exp_id_idx and row[exp_id_idx]:
                    self.experimental_ids.append(row[exp_id_idx])
                    
        except FileNotFoundError:
            messagebox.showerror("Error", f"Excel file '{EXCEL_FILE}' not found!")
        except Exception as e:
            messagebox.showerror("Error", f"Error loading experimental IDs: {e}")
    
    def setup_injection_tab(self):
        # Injection data entry fields
        ttk.Label(self.injection_tab, text="Injection Date:").grid(row=0, column=0, sticky="e", padx=5, pady=5)
        self.date_entry = ttk.Entry(self.injection_tab)
        self.date_entry.grid(row=0, column=1, padx=5, pady=5)
        
        ttk.Label(self.injection_tab, text="Location:").grid(row=1, column=0, sticky="e", padx=5, pady=5)
        self.location_entry = ttk.Entry(self.injection_tab)
        self.location_entry.grid(row=1, column=1, padx=5, pady=5)
        
        ttk.Label(self.injection_tab, text="AP:").grid(row=2, column=0, sticky="e", padx=5, pady=5)
        self.ap_entry = ttk.Entry(self.injection_tab)
        self.ap_entry.grid(row=2, column=1, padx=5, pady=5)
        
        ttk.Label(self.injection_tab, text="ML:").grid(row=3, column=0, sticky="e", padx=5, pady=5)
        self.ml_entry = ttk.Entry(self.injection_tab)
        self.ml_entry.grid(row=3, column=1, padx=5, pady=5)
        
        ttk.Label(self.injection_tab, text="DV:").grid(row=4, column=0, sticky="e", padx=5, pady=5)
        self.dv_entry = ttk.Entry(self.injection_tab)
        self.dv_entry.grid(row=4, column=1, padx=5, pady=5)
        
        ttk.Label(self.injection_tab, text="Virus:").grid(row=5, column=0, sticky="e", padx=5, pady=5)
        self.virus_entry = ttk.Entry(self.injection_tab)
        self.virus_entry.grid(row=5, column=1, padx=5, pady=5)
        
        ttk.Label(self.injection_tab, text="Volume:").grid(row=6, column=0, sticky="e", padx=5, pady=5)
        self.volume_entry = ttk.Entry(self.injection_tab)
        self.volume_entry.grid(row=6, column=1, padx=5, pady=5)
        
        ttk.Label(self.injection_tab, text="Notes:").grid(row=7, column=0, sticky="e", padx=5, pady=5)
        self.notes_entry = ttk.Entry(self.injection_tab)
        self.notes_entry.grid(row=7, column=1, padx=5, pady=5)
        
        # Default button
        ttk.Button(self.injection_tab, text="Default", command=self.set_default_values).grid(row=8, column=0, columnspan=2, pady=10)
        
        # Mouse selection
        ttk.Label(self.injection_tab, text="Select Mice by Experimental ID (hold Ctrl for multiple):").grid(row=9, column=0, columnspan=2, pady=5)
        
        # Listbox for selecting multiple mice
        self.mice_listbox = tk.Listbox(self.injection_tab, selectmode="multiple", height=10)
        self.mice_listbox.grid(row=10, column=0, columnspan=2, padx=5, pady=5, sticky="ew")
        
        # Scrollbar for listbox
        scrollbar = ttk.Scrollbar(self.injection_tab, orient="vertical", command=self.mice_listbox.yview)
        scrollbar.grid(row=10, column=2, sticky="ns", pady=5)
        self.mice_listbox.configure(yscrollcommand=scrollbar.set)
        
        # Populate listbox with experimental IDs
        for exp_id in self.experimental_ids:
            self.mice_listbox.insert(tk.END, exp_id)
        
        # Submit button
        ttk.Button(self.injection_tab, text="Submit Injection Data", command=self.submit_injection_data).grid(row=11, column=0, columnspan=2, pady=10)
    
    def set_default_values(self):
        """Set default values for injection data"""
        self.location_entry.delete(0, tk.END)
        self.location_entry.insert(0, "dCA2")
        
        self.ap_entry.delete(0, tk.END)
        self.ap_entry.insert(0, "2.1")
        
        self.ml_entry.delete(0, tk.END)
        self.ml_entry.insert(0, "2.2")
        
        self.dv_entry.delete(0, tk.END)
        self.dv_entry.insert(0, "1.8")
        
        self.virus_entry.delete(0, tk.END)
        self.virus_entry.insert(0, "GCaMP6f")
        
        self.volume_entry.delete(0, tk.END)
        self.volume_entry.insert(0, "368")
    
    def submit_injection_data(self):
        # Get injection data
        injection_data = {
            'injection_date': self.date_entry.get(),
            'injection_location': self.location_entry.get(),
            'injection_ap': self.ap_entry.get(),
            'injection_ml': self.ml_entry.get(),
            'injection_dv': self.dv_entry.get(),
            'injection_virus': self.virus_entry.get(),
            'injection_volume': self.volume_entry.get(),
            'injection_notes': self.notes_entry.get()
        }
        
        # Validate required fields
        if not injection_data['injection_date']:
            messagebox.showerror("Error", "Injection date is required!")
            return
        
        # Get selected mice
        selected_indices = self.mice_listbox.curselection()
        if not selected_indices:
            messagebox.showerror("Error", "Please select at least one mouse!")
            return
        
        selected_mice = [self.experimental_ids[i] for i in selected_indices]
        
        # Update Excel
        if self.update_injection_data(selected_mice, injection_data):
            messagebox.showinfo("Success", f"Injection data added for {len(selected_mice)} mice!")
            # Clear form
            self.clear_form()
    
    def update_injection_data(self, selected_mice, injection_data):
        """Update the Excel sheet with injection data for selected mice"""
        try:
            wb = load_workbook(EXCEL_FILE)
            sheet = wb[MINISCOPE_SHEET]
            headers = [str(cell.value) for cell in sheet[1] if cell.value]
            
            exp_id_idx = headers.index('experimental_id')
            
            # Find injection column indices, create if they don't exist
            injection_columns = {}
            for field in injection_data.keys():
                if field in headers:
                    injection_columns[field] = headers.index(field)
                else:
                    # Add new column
                    new_col_idx = len(headers)
                    sheet.cell(row=1, column=new_col_idx + 1, value=field)
                    headers.append(field)
                    injection_columns[field] = new_col_idx
            
            # Update rows for selected mice
            updated_count = 0
            for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
                if row and len(row) > exp_id_idx and row[exp_id_idx] in selected_mice:
                    for field, value in injection_data.items():
                        col_idx = injection_columns[field] + 1  # 1-based for openpyxl
                        sheet.cell(row=row_idx, column=col_idx, value=value)
                    updated_count += 1
            
            wb.save(EXCEL_FILE)
            return True
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to update Excel: {e}")
            return False
    
    def clear_form(self):
        """Clear all entry fields"""
        self.date_entry.delete(0, tk.END)
        self.location_entry.delete(0, tk.END)
        self.ap_entry.delete(0, tk.END)
        self.ml_entry.delete(0, tk.END)
        self.dv_entry.delete(0, tk.END)
        self.virus_entry.delete(0, tk.END)
        self.volume_entry.delete(0, tk.END)
        self.notes_entry.delete(0, tk.END)
        self.mice_listbox.selection_clear(0, tk.END)

root = tk.Tk()
app = InjectionEntryApp(root)
root.mainloop()