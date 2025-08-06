import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook, Workbook

EXCEL_FILE = 'data.xlsx'
BREEDING_SHEET = 'breeding progeny'
MINISCOPE_SHEET = 'df16 miniscope'
MINISCOPE_HEADERS = ['progeny_id', 'sex', 'genotype', 'notes', 'group', 'experimental_id']

class MiniscopeEntryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DF16 Miniscope Entry")
        self.mice_data = []
        self.current_cage = 0
        self.num_cages = 0
        self.breeding_mice = {}  # Dict to store breeding progeny data
        self.cages = []
        self.cage_tab = None
        self.progeny_combos = []  # Store combobox widgets for each mouse

        # Load breeding progeny data
        self.load_breeding_data()

        self.notebook = ttk.Notebook(root)
        self.add_cages_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.add_cages_tab, text="Add Cages")
        self.notebook.pack(fill='both', expand=True)

        self.setup_cages_tab()

    def load_breeding_data(self):
        """Load all mice from breeding progeny sheet"""
        try:
            wb = load_workbook(EXCEL_FILE)
            if BREEDING_SHEET not in wb.sheetnames:
                messagebox.showerror("Error", f"'{BREEDING_SHEET}' sheet not found!")
                return
            
            sheet = wb[BREEDING_SHEET]
            headers = [str(cell.value) for cell in sheet[1] if cell.value]
            
            if 'progeny_id' not in headers or 'sex' not in headers or 'genotype' not in headers:
                messagebox.showerror("Error", "Required columns (progeny_id, sex, genotype) not found in breeding sheet!")
                return

            progeny_idx = headers.index('progeny_id')
            sex_idx = headers.index('sex')
            genotype_idx = headers.index('genotype')

            self.breeding_mice = {}
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if row and len(row) > max(progeny_idx, sex_idx, genotype_idx):
                    progeny_id = row[progeny_idx]
                    sex = row[sex_idx]
                    genotype = row[genotype_idx]
                    if progeny_id:  # Only add if progeny_id exists
                        self.breeding_mice[progeny_id] = {
                            'sex': sex,
                            'genotype': genotype
                        }
        except FileNotFoundError:
            messagebox.showerror("Error", f"Excel file '{EXCEL_FILE}' not found!")
        except Exception as e:
            messagebox.showerror("Error", f"Error loading breeding data: {e}")

    def setup_cages_tab(self):
        ttk.Label(self.add_cages_tab, text="Number of Cages:").grid(row=0, column=0, sticky="e", padx=5, pady=5)
        self.num_cages_var = tk.IntVar(value=1)
        ttk.Spinbox(self.add_cages_tab, from_=1, to=20, textvariable=self.num_cages_var).grid(row=0, column=1, padx=5, pady=5)

        ttk.Button(self.add_cages_tab, text="Next", command=self.start_cage_entry).grid(row=1, column=0, columnspan=2, pady=10)

    def start_cage_entry(self):
        self.num_cages = self.num_cages_var.get()
        if self.num_cages < 1:
            messagebox.showerror("Error", "Number of cages is required!")
            return
        if not self.breeding_mice:
            messagebox.showerror("Error", "No breeding mice data found!")
            return
        
        self.cages = []
        self.current_cage = 0
        self.show_cage_entry()

    def show_cage_entry(self):
        # Clear previous tabs except "Add Cages"
        for widget in self.notebook.winfo_children():
            if widget != self.add_cages_tab:
                widget.destroy()
        
        self.cage_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.cage_tab, text=f"Cage {self.current_cage + 1}/{self.num_cages}")
        self.notebook.select(self.cage_tab)

        ttk.Label(self.cage_tab, text="Cage Name:").grid(row=0, column=0, sticky="e", padx=5, pady=5)
        self.cage_name_entry = ttk.Entry(self.cage_tab)
        self.cage_name_entry.grid(row=0, column=1, padx=5, pady=5)
        ttk.Label(self.cage_tab, text="Number of Mice:").grid(row=1, column=0, sticky="e", padx=5, pady=5)
        self.num_mice_var = tk.IntVar(value=1)
        ttk.Spinbox(self.cage_tab, from_=1, to=20, textvariable=self.num_mice_var).grid(row=1, column=1, padx=5, pady=5)

        ttk.Button(self.cage_tab, text="Next", command=self.show_mice_in_cage).grid(row=2, column=0, columnspan=2, pady=10)

    def show_mice_in_cage(self):
        cage_name = self.cage_name_entry.get()
        num_mice = self.num_mice_var.get()
        if not cage_name or num_mice < 1:
            messagebox.showerror("Error", "Cage name and number of mice are required!")
            return

        # Clear previous tabs except "Add Cages"
        for widget in self.notebook.winfo_children():
            if widget != self.add_cages_tab:
                widget.destroy()
        
        self.cage_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.cage_tab, text=f"Cage {self.current_cage + 1} - Mice")
        self.notebook.select(self.cage_tab)

        # Available progeny IDs for dropdown
        available_progeny = list(self.breeding_mice.keys())
        
        self.progeny_combos = []
        self.selected_progeny_vars = []

        for i in range(num_mice):
            frame = ttk.Frame(self.cage_tab)
            frame.grid(row=i, column=0, columnspan=3, sticky="ew", padx=5, pady=2)

            experimental_id = f"m{i+1}{cage_name}"
            ttk.Label(frame, text=f"Mouse {i+1}: {experimental_id}").pack(side="left", padx=5)

            ttk.Label(frame, text="Select Progeny ID:").pack(side="left", padx=5)
            
            progeny_var = tk.StringVar()
            self.selected_progeny_vars.append(progeny_var)
            
            combo = ttk.Combobox(frame, textvariable=progeny_var, values=available_progeny, width=15)
            combo.pack(side="left", padx=5)
            self.progeny_combos.append(combo)

            # --- Add filter-on-type functionality ---
            def filter_combobox(event, combo=combo, all_values=available_progeny):
                value = combo.get()
                if value == "" or value == " ":
                    combo['values'] = all_values
                else:
                    filtered = [item for item in all_values if value.lower() in str(item).lower()]
                    combo['values'] = filtered

            combo.bind('<KeyRelease>', filter_combobox)

            # Display selected mouse info
            info_label = ttk.Label(frame, text="", width=30)
            info_label.pack(side="left", padx=5)
            combo.bind('<<ComboboxSelected>>', lambda event, lbl=info_label, var=progeny_var: self.update_mouse_info(lbl, var))

        ttk.Button(self.cage_tab, text="Add Cage", command=lambda: self.save_cage(cage_name, num_mice)).grid(
            row=num_mice, column=0, columnspan=3, pady=10)

    def update_mouse_info(self, label, progeny_var):
        """Update the info label when a progeny is selected"""
        progeny_id = progeny_var.get()
        if progeny_id in self.breeding_mice:
            mouse_data = self.breeding_mice[progeny_id]
            info_text = f"Sex: {mouse_data['sex']}, Genotype: {mouse_data['genotype']}"
            label.config(text=info_text)
        else:
            label.config(text="")

    def save_cage(self, cage_name, num_mice):
        # Validate all mice have been selected
        for i in range(num_mice):
            progeny_id = self.selected_progeny_vars[i].get()
            if not progeny_id or progeny_id not in self.breeding_mice:
                messagebox.showerror("Error", f"Please select a valid progeny ID for mouse {i+1}!")
                return

        # Save all mice in this cage
        for i in range(num_mice):
            experimental_id = f"m{i+1}{cage_name}"
            progeny_id = self.selected_progeny_vars[i].get()
            mouse_data = self.breeding_mice[progeny_id]
            
            self.mice_data.append({
                'progeny_id': progeny_id,
                'sex': mouse_data['sex'],
                'genotype': mouse_data['genotype'],
                'notes': '',  # Leave empty
                'group': '',  # Leave empty
                'experimental_id': experimental_id
            })
        self.current_cage += 1
        if self.current_cage < self.num_cages:
            self.show_cage_entry()
        else:
            self.save_to_excel()

    def save_to_excel(self):
        try:
            wb = load_workbook(EXCEL_FILE)
        except FileNotFoundError:
            wb = Workbook()

        # Create or get miniscope sheet
        if MINISCOPE_SHEET not in wb.sheetnames:
            sheet = wb.create_sheet(MINISCOPE_SHEET)
            sheet.append(MINISCOPE_HEADERS)
        else:
            sheet = wb[MINISCOPE_SHEET]

        # Add all mice data
        for mouse in self.mice_data:
            sheet.append([mouse[h] for h in MINISCOPE_HEADERS])
        
        wb.save(EXCEL_FILE)
        messagebox.showinfo("Success", f"{len(self.mice_data)} mice added to {MINISCOPE_SHEET} sheet!")
        
        # Reset and close extra tabs
        self.mice_data = []
        self.current_cage = 0
        while self.notebook.index("end") > 1:
            self.notebook.forget(1)
        self.notebook.select(0)

root = tk.Tk()
app = MiniscopeEntryApp(root)
root.mainloop()
