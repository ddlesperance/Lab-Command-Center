import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook

EXCEL_FILE = 'data.xlsx'
MINISCOPE_SHEET = 'df16 miniscope'

class NNEntryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Novel-Novel Data Entry")
        self.root.geometry("900x800")
        
        self.experimental_ids = []
        self.filtered_ids = []
        self.selected_mouse = None
        
        self.load_experimental_ids()
        self.setup_main_interface()
    
    def load_experimental_ids(self):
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
        self.notebook = ttk.Notebook(self.root)
        self.selection_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.selection_frame, text="Select Mouse")
        self.entry_frame = ttk.Frame(self.notebook)
        self.notebook.pack(fill='both', expand=True)
        self.setup_selection_interface()
    
    def setup_selection_interface(self):
        ttk.Label(self.selection_frame, 
                 text="Novel-Novel - Select Mouse",
                 font=("Arial", 14, "bold")).grid(row=0, column=0, columnspan=2, pady=10)
        ttk.Label(self.selection_frame, text="Search:").grid(row=1, column=0, padx=10, pady=5, sticky="e")
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", self.filter_mice)
        search_entry = ttk.Entry(self.selection_frame, textvariable=self.search_var, width=30)
        search_entry.grid(row=1, column=1, padx=10, pady=5, sticky="w")
        list_frame = ttk.Frame(self.selection_frame)
        list_frame.grid(row=2, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")
        self.mice_listbox = tk.Listbox(list_frame, height=20, width=60)
        self.mice_listbox.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.mice_listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.update_listbox()
        ttk.Button(self.selection_frame, text="Select Mouse", 
                  command=self.select_mouse).grid(row=3, column=0, columnspan=2, pady=15)
        self.selection_frame.grid_rowconfigure(2, weight=1)
        self.selection_frame.grid_columnconfigure(1, weight=1)
    
    def filter_mice(self, *args):
        search_text = self.search_var.get().lower()
        if search_text:
            self.filtered_ids = [exp_id for exp_id in self.experimental_ids 
                               if search_text in exp_id.lower()]
        else:
            self.filtered_ids = self.experimental_ids.copy()
        self.update_listbox()
    
    def update_listbox(self):
        self.mice_listbox.delete(0, tk.END)
        for exp_id in self.filtered_ids:
            self.mice_listbox.insert(tk.END, exp_id)
    
    def select_mouse(self):
        selection = self.mice_listbox.curselection()
        if not selection:
            messagebox.showerror("Error", "Please select a mouse!")
            return
        self.selected_mouse = self.filtered_ids[selection[0]]
        self.setup_entry_interface()
        self.notebook.add(self.entry_frame, text=f"NN: {self.selected_mouse}")
        self.notebook.select(self.entry_frame)
    
    def setup_entry_interface(self):
        for widget in self.entry_frame.winfo_children():
            widget.destroy()
        
        ttk.Label(self.entry_frame, 
                 text=f"Novel-Novel - {self.selected_mouse}",
                 font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=4, pady=10)
        
        # Experiment field (editable)
        ttk.Label(self.entry_frame, text="Experiment:").grid(row=1, column=0, padx=10, pady=5, sticky="e")
        self.experiment_var = tk.StringVar(value=f"{self.selected_mouse}_t#_NN")
        ttk.Entry(self.entry_frame, textvariable=self.experiment_var, width=20).grid(row=1, column=1, padx=10, pady=5, sticky="w")
        
        # Date field
        ttk.Label(self.entry_frame, text="Date:").grid(row=2, column=0, padx=10, pady=5, sticky="e")
        self.date_entry = ttk.Entry(self.entry_frame, width=20)
        self.date_entry.grid(row=2, column=1, padx=10, pady=5, sticky="w")
        
        # Novel fields
        ttk.Label(self.entry_frame, text="Novel 1:").grid(row=3, column=0, padx=10, pady=5, sticky="e")
        self.n1_var = tk.StringVar()
        ttk.Entry(self.entry_frame, textvariable=self.n1_var, width=20).grid(row=3, column=1, padx=10, pady=5, sticky="w")
        
        ttk.Label(self.entry_frame, text="Novel 2:").grid(row=4, column=0, padx=10, pady=5, sticky="e")
        self.n2_var = tk.StringVar()
        ttk.Entry(self.entry_frame, textvariable=self.n2_var, width=20).grid(row=4, column=1, padx=10, pady=5, sticky="w")
        
        ttk.Label(self.entry_frame, text="Novel 3:").grid(row=5, column=0, padx=10, pady=5, sticky="e")
        self.n3_var = tk.StringVar()
        ttk.Entry(self.entry_frame, textvariable=self.n3_var, width=20).grid(row=5, column=1, padx=10, pady=5, sticky="w")
        
        # Trial orientation buttons
        ttk.Label(self.entry_frame, text="Trial Orientation:").grid(row=6, column=0, padx=10, pady=5, sticky="e")
        orientation_frame = ttk.Frame(self.entry_frame)
        orientation_frame.grid(row=6, column=1, padx=10, pady=5, sticky="w")
        ttk.Button(orientation_frame, text="Default", command=self.set_default_trials).pack(side="left", padx=2)
        ttk.Button(orientation_frame, text="Reverse", command=self.set_reverse_trials).pack(side="left", padx=2)
        
        # Trial fields (7 trials)
        self.trial_vars = {}
        for i in range(1, 8):
            ttk.Label(self.entry_frame, text=f"Trial {i}:").grid(row=6+i, column=0, padx=10, pady=5, sticky="e")
            self.trial_vars[i] = tk.StringVar()
            ttk.Entry(self.entry_frame, textvariable=self.trial_vars[i], width=20).grid(row=6+i, column=1, padx=10, pady=5, sticky="w")
        
        # Room selection (with auto-population)
        ttk.Label(self.entry_frame, text="Room:").grid(row=14, column=0, padx=10, pady=5, sticky="e")
        room_frame = ttk.Frame(self.entry_frame)
        room_frame.grid(row=14, column=1, padx=10, pady=5, sticky="w")
        self.room_var = tk.StringVar()
        self.room_var.trace_add("write", self.update_room_equipment)
        ttk.Button(room_frame, text="A", width=3, command=lambda: self.room_var.set("A")).pack(side="left", padx=2)
        ttk.Button(room_frame, text="B", width=3, command=lambda: self.room_var.set("B")).pack(side="left", padx=2)
        ttk.Label(room_frame, textvariable=self.room_var, width=3).pack(side="left", padx=5)
        
        # Equipment fields (auto-populated by room)
        ttk.Label(self.entry_frame, text="Miniscope:").grid(row=15, column=0, padx=10, pady=5, sticky="e")
        miniscope_frame = ttk.Frame(self.entry_frame)
        miniscope_frame.grid(row=15, column=1, padx=10, pady=5, sticky="w")
        self.miniscope_var = tk.StringVar()
        ttk.Button(miniscope_frame, text="1", width=3, command=lambda: self.miniscope_var.set("1")).pack(side="left", padx=2)
        ttk.Button(miniscope_frame, text="2", width=3, command=lambda: self.miniscope_var.set("2")).pack(side="left", padx=2)
        ttk.Label(miniscope_frame, textvariable=self.miniscope_var, width=3).pack(side="left", padx=5)
        
        ttk.Label(self.entry_frame, text="nVista:").grid(row=16, column=0, padx=10, pady=5, sticky="e")
        nvista_frame = ttk.Frame(self.entry_frame)
        nvista_frame.grid(row=16, column=1, padx=10, pady=5, sticky="w")
        self.nvista_var = tk.StringVar()
        ttk.Button(nvista_frame, text="1", width=3, command=lambda: self.nvista_var.set("1")).pack(side="left", padx=2)
        ttk.Button(nvista_frame, text="2", width=3, command=lambda: self.nvista_var.set("2")).pack(side="left", padx=2)
        ttk.Label(nvista_frame, textvariable=self.nvista_var, width=3).pack(side="left", padx=5)
        
        ttk.Label(self.entry_frame, text="nVision:").grid(row=17, column=0, padx=10, pady=5, sticky="e")
        nvision_frame = ttk.Frame(self.entry_frame)
        nvision_frame.grid(row=17, column=1, padx=10, pady=5, sticky="w")
        self.nvision_var = tk.StringVar()
        ttk.Button(nvision_frame, text="1", width=3, command=lambda: self.nvision_var.set("1")).pack(side="left", padx=2)
        ttk.Button(nvision_frame, text="2", width=3, command=lambda: self.nvision_var.set("2")).pack(side="left", padx=2)
        ttk.Label(nvision_frame, textvariable=self.nvision_var, width=3).pack(side="left", padx=5)
        
        # Notes field
        ttk.Label(self.entry_frame, text="Notes:").grid(row=18, column=0, padx=10, pady=5, sticky="ne")
        self.notes_text = tk.Text(self.entry_frame, height=5, width=40)
        self.notes_text.grid(row=18, column=1, columnspan=2, padx=10, pady=5, sticky="nsew")
        
        # Submit and cancel buttons
        button_frame = ttk.Frame(self.entry_frame)
        button_frame.grid(row=19, column=0, columnspan=4, pady=20)
        ttk.Button(button_frame, text="Submit", command=self.submit_data).pack(side="left", padx=10)
        ttk.Button(button_frame, text="Cancel", command=self.cancel_entry).pack(side="left", padx=10)
        ttk.Button(button_frame, text="Select Different Mouse", command=self.select_different_mouse).pack(side="left", padx=10)
    
    def set_default_trials(self):
        self.trial_vars[1].set("ea")
        self.trial_vars[2].set("C1 C2")
        self.trial_vars[3].set("N1 N2")
        self.trial_vars[4].set("N2 N1")
        self.trial_vars[5].set("C2 C1")
        self.trial_vars[6].set("N1 N3")
        self.trial_vars[7].set("N3 N1")
    
    def set_reverse_trials(self):
        self.trial_vars[1].set("ea")
        self.trial_vars[2].set("C2 C1")
        self.trial_vars[3].set("N2 N1")
        self.trial_vars[4].set("N1 N2")
        self.trial_vars[5].set("C1 C2")
        self.trial_vars[6].set("N3 N1")
        self.trial_vars[7].set("N1 N3")
    
    def update_room_equipment(self, *args):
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
            
            # Data mapping for NN experiment
            data_map = {
                'nn_experiment': self.experiment_var.get(),
                'nn_date': self.date_entry.get(),
                'nn_n1': self.n1_var.get(),
                'nn_n2': self.n2_var.get(),
                'nn_n3': self.n3_var.get(),
                'nn_1': self.trial_vars[1].get(),
                'nn_2': self.trial_vars[2].get(),
                'nn_3': self.trial_vars[3].get(),
                'nn_4': self.trial_vars[4].get(),
                'nn_5': self.trial_vars[5].get(),
                'nn_6': self.trial_vars[6].get(),
                'nn_7': self.trial_vars[7].get(),
                'nn_miniscope': self.miniscope_var.get(),
                'nn_nvista': self.nvista_var.get(),
                'nn_nvision': self.nvision_var.get(),
                'nn_room': self.room_var.get(),
                'nn_notes': self.notes_text.get("1.0", tk.END).strip()
            }
            
            for field_name, value in data_map.items():
                if field_name in column_map:
                    col_idx = column_map[field_name]
                    sheet.cell(row=target_row, column=col_idx, value=value)
            
            wb.save(EXCEL_FILE)
            messagebox.showinfo("Success", f"NN data saved for {self.selected_mouse}!")
            self.select_different_mouse()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save data: {e}")
    
    def cancel_entry(self):
        self.select_different_mouse()
    
    def select_different_mouse(self):
        try:
            self.notebook.forget(self.entry_frame)
        except:
            pass
        self.notebook.select(self.selection_frame)
        self.selected_mouse = None
        self.search_var.set("")
        self.mice_listbox.selection_clear(0, tk.END)

if __name__ == "__main__":
    root = tk.Tk()
    app = NNEntryApp(root)
    root.mainloop()
