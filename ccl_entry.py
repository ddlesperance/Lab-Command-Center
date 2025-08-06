import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook

EXCEL_FILE = 'data.xlsx'
MINISCOPE_SHEET = 'df16 miniscope'

class CCLEntryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Consecutive Cups-Littermate Data Entry")
        self.root.geometry("900x800")
        
        self.experimental_ids = []
        self.filtered_ids = []
        self.selected_mouse = None
        self.current_day = None
        
        self.load_experimental_ids()
        self.setup_main_interface()
    
    def load_experimental_ids(self):
        """Load experimental IDs from Excel file"""
        try:
            wb = load_workbook(EXCEL_FILE)
            if MINISCOPE_SHEET not in wb.sheetnames:
                messagebox.showerror("Error", f"'{MINISCOPE_SHEET}' sheet not found!")
                return
            sheet = wb[MINISCOPE_SHEET]
            exp_id_col = None
            for col_idx, cell in enumerate(sheet[1], 1):
                if cell.value and str(cell.value).strip().lower() == 'experimental_id':
                    exp_id_col = col_idx
                    break
            if exp_id_col is None:
                messagebox.showerror("Error", "experimental_id column not found!")
                return
            self.experimental_ids = []
            for row in range(2, sheet.max_row + 1):
                exp_id = sheet.cell(row=row, column=exp_id_col).value
                if exp_id:
                    self.experimental_ids.append(str(exp_id))
            self.filtered_ids = self.experimental_ids.copy()
        except Exception as e:
            messagebox.showerror("Error", f"Error loading data: {e}")
    
    def setup_main_interface(self):
        """Setup main notebook interface"""
        self.notebook = ttk.Notebook(self.root)
        self.selection_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.selection_frame, text="Select Mouse")
        self.day_frame = ttk.Frame(self.notebook)
        self.notebook.pack(fill='both', expand=True)
        self.setup_selection_interface()
    
    def setup_selection_interface(self):
        """Setup mouse selection interface with search"""
        ttk.Label(self.selection_frame, 
                 text="Consecutive Cups-Littermate - Select Mouse",
                 font=("Arial", 14, "bold")).grid(row=0, column=0, columnspan=2, pady=10)
        
        # Search functionality
        ttk.Label(self.selection_frame, text="Search:").grid(row=1, column=0, padx=10, pady=5, sticky="e")
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", self.filter_mice)
        search_entry = ttk.Entry(self.selection_frame, textvariable=self.search_var, width=30)
        search_entry.grid(row=1, column=1, padx=10, pady=5, sticky="w")
        
        # Listbox with scrollbar
        list_frame = ttk.Frame(self.selection_frame)
        list_frame.grid(row=2, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")
        self.mice_listbox = tk.Listbox(list_frame, height=20, width=60)
        self.mice_listbox.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.mice_listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.mice_listbox.config(yscrollcommand=scrollbar.set)
        self.update_listbox()
        
        # Select button
        ttk.Button(self.selection_frame, text="Select Mouse", 
                  command=self.select_mouse).grid(row=3, column=0, columnspan=2, pady=15)
        
        self.selection_frame.grid_rowconfigure(2, weight=1)
        self.selection_frame.grid_columnconfigure(1, weight=1)
    
    def filter_mice(self, *args):
        """Filter mice based on search text"""
        search_text = self.search_var.get().lower()
        if search_text:
            self.filtered_ids = [exp_id for exp_id in self.experimental_ids 
                               if search_text in exp_id.lower()]
        else:
            self.filtered_ids = self.experimental_ids.copy()
        self.update_listbox()
    
    def update_listbox(self):
        """Update listbox with filtered results"""
        self.mice_listbox.delete(0, tk.END)
        for exp_id in self.filtered_ids:
            self.mice_listbox.insert(tk.END, exp_id)
    
    def select_mouse(self):
        """Select mouse and show day selection"""
        selection = self.mice_listbox.curselection()
        if not selection:
            messagebox.showerror("Error", "Please select a mouse!")
            return
        self.selected_mouse = self.filtered_ids[selection[0]]
        self.setup_day_selection()
        self.notebook.add(self.day_frame, text="Select Day")
        self.notebook.select(self.day_frame)
    
    def setup_day_selection(self):
        """Setup day selection interface"""
        for widget in self.day_frame.winfo_children():
            widget.destroy()
        
        ttk.Label(self.day_frame, 
                 text=f"Select Day for Mouse: {self.selected_mouse}",
                 font=("Arial", 14, "bold")).grid(row=0, column=0, columnspan=5, pady=20)
        
        # Create day buttons
        for day in range(1, 6):
            ttk.Button(self.day_frame, text=f"Day {day}", width=10,
                      command=lambda d=day: self.start_day_entry(d)).grid(row=1, column=day-1, padx=10, pady=10)
        
        # Back to mouse selection
        ttk.Button(self.day_frame, text="Back to Mouse Selection", 
                  command=self.back_to_mouse_selection).grid(row=2, column=0, columnspan=5, pady=20)
    
    def start_day_entry(self, day):
        """Start data entry for specific day"""
        self.current_day = day
        self.setup_entry_interface()
        # Remove old entry frame if exists
        for tab in self.notebook.tabs():
            if "Day" in self.notebook.tab(tab, "text") and self.selected_mouse in self.notebook.tab(tab, "text"):
                self.notebook.forget(tab)
        self.notebook.add(self.entry_frame, text=f"Day {day}: {self.selected_mouse}")
        self.notebook.select(self.entry_frame)
    
    def setup_entry_interface(self):
        """Setup data entry form for current day"""
        # Create new entry frame
        if hasattr(self, 'entry_frame'):
            self.entry_frame.destroy()
        self.entry_frame = ttk.Frame(self.notebook)
        
        # Header
        ttk.Label(self.entry_frame, 
                 text=f"Day {self.current_day} - {self.selected_mouse}",
                 font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=4, pady=10)
        
        # Experiment field (editable) - different format based on day
        if self.current_day == 1:
            exp_prefix = f"{self.selected_mouse}_t#_CCL"
        else:
            exp_prefix = f"{self.selected_mouse}_t#_d{self.current_day}_CCL"
        
        ttk.Label(self.entry_frame, text="Experiment:").grid(row=1, column=0, padx=10, pady=5, sticky="e")
        self.experiment_var = tk.StringVar(value=exp_prefix)
        ttk.Entry(self.entry_frame, textvariable=self.experiment_var, width=30).grid(row=1, column=1, padx=10, pady=5, sticky="w")
        
        # Date field
        ttk.Label(self.entry_frame, text="Date:").grid(row=2, column=0, padx=10, pady=5, sticky="e")
        self.date_entry = ttk.Entry(self.entry_frame, width=20)
        self.date_entry.grid(row=2, column=1, padx=10, pady=5, sticky="w")
        
        # Littermate fields
        ttk.Label(self.entry_frame, text="Littermate 1:").grid(row=3, column=0, padx=10, pady=5, sticky="e")
        self.l1_var = tk.StringVar()
        ttk.Entry(self.entry_frame, textvariable=self.l1_var, width=20).grid(row=3, column=1, padx=10, pady=5, sticky="w")
        
        ttk.Label(self.entry_frame, text="Littermate 2:").grid(row=4, column=0, padx=10, pady=5, sticky="e")
        self.l2_var = tk.StringVar()
        ttk.Entry(self.entry_frame, textvariable=self.l2_var, width=20).grid(row=4, column=1, padx=10, pady=5, sticky="w")
        
        # Trial orientation buttons
        ttk.Label(self.entry_frame, text="Trial Orientation:").grid(row=5, column=0, padx=10, pady=5, sticky="e")
        orientation_frame = ttk.Frame(self.entry_frame)
        orientation_frame.grid(row=5, column=1, padx=10, pady=5, sticky="w")
        ttk.Button(orientation_frame, text="Default", command=self.set_default_trials).pack(side="left", padx=2)
        ttk.Button(orientation_frame, text="Reverse", command=self.set_reverse_trials).pack(side="left", padx=2)
        
        # Trial fields - different count for Day 1 vs other days
        self.trial_vars = {}
        num_trials = 7 if self.current_day == 1 else 5
        
        for i in range(1, num_trials + 1):
            ttk.Label(self.entry_frame, text=f"Trial {i}:").grid(row=5+i, column=0, padx=10, pady=5, sticky="e")
            self.trial_vars[i] = tk.StringVar()
            ttk.Entry(self.entry_frame, textvariable=self.trial_vars[i], width=20).grid(row=5+i, column=1, padx=10, pady=5, sticky="w")
        
        # Room selection (with auto-population)
        current_row = 6 + num_trials
        ttk.Label(self.entry_frame, text="Room:").grid(row=current_row, column=0, padx=10, pady=5, sticky="e")
        room_frame = ttk.Frame(self.entry_frame)
        room_frame.grid(row=current_row, column=1, padx=10, pady=5, sticky="w")
        self.room_var = tk.StringVar()
        self.room_var.trace_add("write", self.update_room_equipment)
        ttk.Button(room_frame, text="A", width=3, command=lambda: self.room_var.set("A")).pack(side="left", padx=2)
        ttk.Button(room_frame, text="B", width=3, command=lambda: self.room_var.set("B")).pack(side="left", padx=2)
        ttk.Label(room_frame, textvariable=self.room_var, width=3).pack(side="left", padx=5)
        
        # Equipment fields (auto-populated by room)
        current_row += 1
        ttk.Label(self.entry_frame, text="Miniscope:").grid(row=current_row, column=0, padx=10, pady=5, sticky="e")
        miniscope_frame = ttk.Frame(self.entry_frame)
        miniscope_frame.grid(row=current_row, column=1, padx=10, pady=5, sticky="w")
        self.miniscope_var = tk.StringVar()
        ttk.Button(miniscope_frame, text="1", width=3, command=lambda: self.miniscope_var.set("1")).pack(side="left", padx=2)
        ttk.Button(miniscope_frame, text="2", width=3, command=lambda: self.miniscope_var.set("2")).pack(side="left", padx=2)
        ttk.Label(miniscope_frame, textvariable=self.miniscope_var, width=3).pack(side="left", padx=5)
        
        current_row += 1
        ttk.Label(self.entry_frame, text="nVista:").grid(row=current_row, column=0, padx=10, pady=5, sticky="e")
        nvista_frame = ttk.Frame(self.entry_frame)
        nvista_frame.grid(row=current_row, column=1, padx=10, pady=5, sticky="w")
        self.nvista_var = tk.StringVar()
        ttk.Button(nvista_frame, text="1", width=3, command=lambda: self.nvista_var.set("1")).pack(side="left", padx=2)
        ttk.Button(nvista_frame, text="2", width=3, command=lambda: self.nvista_var.set("2")).pack(side="left", padx=2)
        ttk.Label(nvista_frame, textvariable=self.nvista_var, width=3).pack(side="left", padx=5)
        
        current_row += 1
        ttk.Label(self.entry_frame, text="nVision:").grid(row=current_row, column=0, padx=10, pady=5, sticky="e")
        nvision_frame = ttk.Frame(self.entry_frame)
        nvision_frame.grid(row=current_row, column=1, padx=10, pady=5, sticky="w")
        self.nvision_var = tk.StringVar()
        ttk.Button(nvision_frame, text="1", width=3, command=lambda: self.nvision_var.set("1")).pack(side="left", padx=2)
        ttk.Button(nvision_frame, text="2", width=3, command=lambda: self.nvision_var.set("2")).pack(side="left", padx=2)
        ttk.Label(nvision_frame, textvariable=self.nvision_var, width=3).pack(side="left", padx=5)
        
        # Notes field
        current_row += 1
        ttk.Label(self.entry_frame, text="Notes:").grid(row=current_row, column=0, padx=10, pady=5, sticky="ne")
        self.notes_text = tk.Text(self.entry_frame, height=5, width=40)
        self.notes_text.grid(row=current_row, column=1, columnspan=2, padx=10, pady=5, sticky="nsew")
        
        # Submit and cancel buttons
        current_row += 1
        button_frame = ttk.Frame(self.entry_frame)
        button_frame.grid(row=current_row, column=0, columnspan=4, pady=20)
        ttk.Button(button_frame, text="Submit", command=self.submit_data).pack(side="left", padx=10)
        ttk.Button(button_frame, text="Cancel", command=self.cancel_entry).pack(side="left", padx=10)
        ttk.Button(button_frame, text="Back to Day Selection", command=self.back_to_day_selection).pack(side="left", padx=10)
    
    def set_default_trials(self):
        """Set default trial orientation based on day"""
        if self.current_day == 1:
            # Day 1: 7 trials
            self.trial_vars[1].set("ea")
            self.trial_vars[2].set("C1 C2")
            self.trial_vars[3].set("C2 C1")
            self.trial_vars[4].set("L1 L2")
            self.trial_vars[5].set("L2 L1")
            self.trial_vars[6].set("L1 L2")
            self.trial_vars[7].set("L1 L2")
        else:
            # Days 2-5: 5 trials
            self.trial_vars[1].set("ec")
            self.trial_vars[2].set("L1 L2")
            self.trial_vars[3].set("L2 L1")
            self.trial_vars[4].set("L1 L2")
            self.trial_vars[5].set("L2 L1")
    
    def set_reverse_trials(self):
        """Set reverse trial orientation based on day"""
        if self.current_day == 1:
            # Day 1: 7 trials
            self.trial_vars[1].set("ea")
            self.trial_vars[2].set("C2 C1")
            self.trial_vars[3].set("C1 C2")
            self.trial_vars[4].set("L2 N1")
            self.trial_vars[5].set("L1 L2")
            self.trial_vars[6].set("L2 L1")
            self.trial_vars[7].set("L1 L2")
        else:
            # Days 2-5: 5 trials
            self.trial_vars[1].set("ec")
            self.trial_vars[2].set("L2 L1")
            self.trial_vars[3].set("L1 L2")
            self.trial_vars[4].set("L2 L1")
            self.trial_vars[5].set("L1 L2")
    
    def update_room_equipment(self, *args):
        """Auto-populate equipment based on room selection"""
        room = self.room_var.get()
        if room == "A":
            self.miniscope_var.set("1")
            self.nvista_var.set("1")
            self.nvision_var.set("1")
        elif room == "B":
            self.miniscope_var.set("2")
            self.nvista_var.set("2")
            self.nvision_var.set("2")
    
    def submit_data(self):
        """Submit data to Excel"""
        if not self.date_entry.get():
            messagebox.showerror("Error", "Date is required!")
            return
        try:
            wb = load_workbook(EXCEL_FILE)
            sheet = wb[MINISCOPE_SHEET]
            column_map = {}
            for col_idx, cell in enumerate(sheet[1], 1):
                if cell.value:
                    header_name = str(cell.value).strip().lower()
                    column_map[header_name] = col_idx
            
            exp_id_col = column_map.get('experimental_id')
            if exp_id_col is None:
                messagebox.showerror("Error", "experimental_id column not found!")
                return
            
            target_row = None
            for row_idx in range(2, sheet.max_row + 1):
                exp_id_cell = sheet.cell(row=row_idx, column=exp_id_col)
                if str(exp_id_cell.value) == self.selected_mouse:
                    target_row = row_idx
                    break
            if target_row is None:
                messagebox.showerror("Error", f"Mouse {self.selected_mouse} not found in Excel!")
                return
            
            # Determine column prefix based on day
            if self.current_day == 1:
                prefix = "ccl_"
            else:
                prefix = f"ccl_d{self.current_day}_"
            
            # Data mapping with day-specific prefixes
            data_map = {
                f'{prefix}experiment': self.experiment_var.get(),
                f'{prefix}date': self.date_entry.get(),
                f'{prefix}l1': self.l1_var.get(),
                f'{prefix}l2': self.l2_var.get(),
                f'{prefix}miniscope': self.miniscope_var.get(),
                f'{prefix}nvista': self.nvista_var.get(),
                f'{prefix}nvision': self.nvision_var.get(),
                f'{prefix}room': self.room_var.get(),
                f'{prefix}notes': self.notes_text.get("1.0", tk.END).strip()
            }
            
            # Add trial data
            for i in range(1, len(self.trial_vars) + 1):
                data_map[f'{prefix}{i}'] = self.trial_vars[i].get()
            
            # Write data to Excel
            for field_name, value in data_map.items():
                if field_name in column_map:
                    col_idx = column_map[field_name]
                    sheet.cell(row=target_row, column=col_idx, value=value)
            
            wb.save(EXCEL_FILE)
            messagebox.showinfo("Success", f"Day {self.current_day} data saved for {self.selected_mouse}!")
            self.back_to_day_selection()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save data: {e}")
    
    def back_to_day_selection(self):
        """Return to day selection screen"""
        if hasattr(self, 'entry_frame'):
            try:
                self.notebook.forget(self.entry_frame)
            except:
                pass
        self.notebook.select(self.day_frame)
    
    def back_to_mouse_selection(self):
        """Return to mouse selection screen"""
        try:
            self.notebook.forget(self.day_frame)
            if hasattr(self, 'entry_frame'):
                self.notebook.forget(self.entry_frame)
        except:
            pass
        self.notebook.select(self.selection_frame)
        self.selected_mouse = None
        self.current_day = None
        self.search_var.set("")
        self.mice_listbox.selection_clear(0, tk.END)
    
    def cancel_entry(self):
        """Cancel entry and return to day selection"""
        self.back_to_day_selection()

if __name__ == "__main__":
    root = tk.Tk()
    app = CCLEntryApp(root)
    root.mainloop()
