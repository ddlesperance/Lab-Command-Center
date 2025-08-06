import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook, Workbook

EXCEL_FILE = 'data.xlsx'
SHEET_NAME = 'breeding progeny'
HEADERS = [
    'progeny_id', 'sex', 'dob', 'cob', 'genotype', 'strain',
    'batch_number', 'tail_sample_date', 'tail_sample_number', 'notes', 'project'
]

class BatchEntryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Mouse Batch Entry")
        self.mice_data = []
        self.current_cage = 0
        self.batch_number = ""
        self.num_cages = 0
        self.tail_sample_date = ""
        self.strain = ""
        self.cages = []
        self.cage_tab = None
        self.mouse_frames = []
        self.dob_entries = []
        self.cob_entries = []
        self.genotype_vars = []
        self.tail_entries = []
        self.notes_entries = []
        self.project_entries = []

        self.notebook = ttk.Notebook(root)
        self.add_batch_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.add_batch_tab, text="Add Batch")
        self.notebook.pack(fill='both', expand=True)

        self.setup_batch_tab()

    def setup_batch_tab(self):
        ttk.Label(self.add_batch_tab, text="Batch Number:").grid(row=0, column=0, sticky="e", padx=5, pady=5)
        self.batch_number_entry = ttk.Entry(self.add_batch_tab)
        self.batch_number_entry.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(self.add_batch_tab, text="Number of Cages:").grid(row=1, column=0, sticky="e", padx=5, pady=5)
        self.num_cages_var = tk.IntVar(value=1)
        ttk.Spinbox(self.add_batch_tab, from_=1, to=20, textvariable=self.num_cages_var).grid(row=1, column=1, padx=5, pady=5)

        ttk.Label(self.add_batch_tab, text="Tail Sample Date:").grid(row=2, column=0, sticky="e", padx=5, pady=5)
        self.tail_sample_date_entry = ttk.Entry(self.add_batch_tab)
        self.tail_sample_date_entry.grid(row=2, column=1, padx=5, pady=5)

        ttk.Label(self.add_batch_tab, text="Strain:").grid(row=3, column=0, sticky="e", padx=5, pady=5)
        self.strain_entry = ttk.Entry(self.add_batch_tab)
        self.strain_entry.grid(row=3, column=1, padx=5, pady=5)
        ttk.Button(self.add_batch_tab, text="c57", command=self.set_c57_strain).grid(row=3, column=2, padx=5, pady=5)

        ttk.Button(self.add_batch_tab, text="Next", command=self.start_cage_entry).grid(row=4, column=0, columnspan=2, pady=10)

    def set_c57_strain(self):
        """Set strain to 'c57bl/6j' when c57 button is clicked"""
        self.strain_entry.delete(0, tk.END)
        self.strain_entry.insert(0, "c57bl/6j")

    def start_cage_entry(self):
        self.batch_number = self.batch_number_entry.get()
        self.num_cages = self.num_cages_var.get()
        self.tail_sample_date = self.tail_sample_date_entry.get()
        self.strain = self.strain_entry.get()
        if not self.batch_number or self.num_cages < 1 or not self.tail_sample_date or not self.strain:
            messagebox.showerror("Error", "Batch number, number of cages, tail sample date, and strain are required!")
            return
        self.cages = []
        self.current_cage = 0
        self.show_cage_entry()

    def show_cage_entry(self):
        for widget in self.notebook.winfo_children():
            if widget != self.add_batch_tab:
                widget.destroy()
        self.cage_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.cage_tab, text=f"Cage {self.current_cage + 1}/{self.num_cages}")
        self.notebook.select(self.cage_tab)

        ttk.Label(self.cage_tab, text="Cage ID:").grid(row=0, column=0, sticky="e", padx=5, pady=5)
        self.cage_id_entry = ttk.Entry(self.cage_tab)
        self.cage_id_entry.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(self.cage_tab, text="Sex (for all mice):").grid(row=1, column=0, sticky="e", padx=5, pady=5)
        self.sex_var = tk.StringVar()
        self.male_btn = tk.Button(self.cage_tab, text="♂", command=lambda: self.sex_var.set('m'))
        self.male_btn.grid(row=1, column=1, sticky="w", padx=2)
        self.female_btn = tk.Button(self.cage_tab, text="♀", command=lambda: self.sex_var.set('f'))
        self.female_btn.grid(row=1, column=1, sticky="e", padx=2)
        ttk.Label(self.cage_tab, textvariable=self.sex_var, width=2).grid(row=1, column=1, sticky="e", padx=40)

        ttk.Label(self.cage_tab, text="Number of Mice:").grid(row=2, column=0, sticky="e", padx=5, pady=5)
        self.num_mice_var = tk.IntVar(value=1)
        ttk.Spinbox(self.cage_tab, from_=1, to=20, textvariable=self.num_mice_var).grid(row=2, column=1, padx=5, pady=5)

        ttk.Button(self.cage_tab, text="Next", command=self.show_mice_in_cage).grid(row=3, column=0, columnspan=2, pady=10)

    def show_mice_in_cage(self):
        cage_id = self.cage_id_entry.get()
        num_mice = self.num_mice_var.get()
        sex = self.sex_var.get()
        if not cage_id or num_mice < 1 or not sex:
            messagebox.showerror("Error", "Cage ID, number of mice, and sex are required!")
            return

        for widget in self.notebook.winfo_children():
            if widget != self.add_batch_tab:
                widget.destroy()
        self.cage_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.cage_tab, text=f"Cage {self.current_cage + 1}/{self.num_cages} - Mice")
        self.notebook.select(self.cage_tab)

        self.mouse_frames = []
        self.dob_entries = []
        self.cob_entries = []
        self.genotype_vars = []
        self.tail_entries = []
        self.notes_entries = []
        self.project_entries = []

        for i in range(num_mice):
            frame = ttk.Frame(self.cage_tab)
            frame.grid(row=i, column=0, columnspan=2, sticky="ew", padx=5, pady=2)
            self.mouse_frames.append(frame)

            mouse_id = f"m{i+1}{cage_id}"
            ttk.Label(frame, text=f"Mouse {i+1}: {mouse_id}").pack(side="left", padx=5)
            ttk.Label(frame, text=f"Sex: {sex}").pack(side="left", padx=5)

            ttk.Label(frame, text="DOB:").pack(side="left", padx=5)
            dob_entry = ttk.Entry(frame, width=10)
            dob_entry.pack(side="left", padx=5)
            self.dob_entries.append(dob_entry)

            ttk.Label(frame, text="COB:").pack(side="left", padx=5)
            cob_entry = ttk.Entry(frame, width=10)
            cob_entry.pack(side="left", padx=5)
            self.cob_entries.append(cob_entry)

            ttk.Label(frame, text="Genotype:").pack(side="left", padx=5)
            genotype_var = tk.StringVar()
            self.genotype_vars.append(genotype_var)
            ttk.Button(frame, text="+/+", command=lambda v=genotype_var: v.set('wt')).pack(side="left", padx=2)
            ttk.Button(frame, text="+/-", command=lambda v=genotype_var: v.set('mt')).pack(side="left", padx=2)
            ttk.Label(frame, textvariable=genotype_var, width=3).pack(side="left", padx=2)

            ttk.Label(frame, text="Tail Sample #:").pack(side="left", padx=5)
            tail_entry = ttk.Entry(frame, width=10)
            tail_entry.pack(side="left", padx=5)
            self.tail_entries.append(tail_entry)

            ttk.Label(frame, text="Notes:").pack(side="left", padx=5)
            notes_entry = ttk.Entry(frame, width=20)
            notes_entry.pack(side="left", padx=5)
            self.notes_entries.append(notes_entry)

            ttk.Label(frame, text="Project:").pack(side="left", padx=5)
            project_entry = ttk.Entry(frame, width=20)
            project_entry.pack(side="left", padx=5)
            self.project_entries.append(project_entry)

        ttk.Button(self.cage_tab, text="Add Cage", command=lambda: self.save_cage(cage_id, num_mice, sex)).grid(
            row=num_mice, column=0, columnspan=2, pady=10)

    def save_cage(self, cage_id, num_mice, sex):
        for i in range(num_mice):
            genotype = self.genotype_vars[i].get()
            if not genotype:
                messagebox.showerror("Error", f"Genotype is required for mouse {i+1}!")
                return
            if not self.dob_entries[i].get() or not self.cob_entries[i].get() or not self.project_entries[i].get():
                messagebox.showerror("Error", f"DOB, COB, and project are required for mouse {i+1}!")
                return

        for i in range(num_mice):
            mouse_id = f"m{i+1}{cage_id}"
            self.mice_data.append({
                'progeny_id': mouse_id,
                'sex': sex,
                'dob': self.dob_entries[i].get(),
                'cob': self.cob_entries[i].get(),
                'genotype': self.genotype_vars[i].get(),
                'strain': self.strain,
                'batch_number': self.batch_number,
                'tail_sample_date': self.tail_sample_date,
                'tail_sample_number': self.tail_entries[i].get(),
                'notes': self.notes_entries[i].get(),
                'project': self.project_entries[i].get()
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
            sheet = wb.active
            sheet.title = SHEET_NAME
            sheet.append(HEADERS)
        else:
            if SHEET_NAME not in wb.sheetnames:
                sheet = wb.create_sheet(SHEET_NAME)
                sheet.append(HEADERS)
            else:
                sheet = wb[SHEET_NAME]

        for mouse in self.mice_data:
            sheet.append([mouse[h] for h in HEADERS])
        wb.save(EXCEL_FILE)
        messagebox.showinfo("Success", f"{len(self.mice_data)} mice added to {EXCEL_FILE}!")
        self.mice_data = []
        self.current_cage = 0

        # Close all extra tabs except "Add Batch"
        while self.notebook.index("end") > 1:
            self.notebook.forget(1)
        self.notebook.select(0)

root = tk.Tk()
app = BatchEntryApp(root)
root.mainloop()