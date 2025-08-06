import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook, Workbook

EXCEL_FILE = 'data.xlsx'
MINISCOPE_SHEET = 'df16 miniscope'

class ImplantEntryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Implant Data Entry")
        
        # Load existing experimental IDs
        self.experimental_ids = []
        self.selected_mice = []
        self.current_mouse_index = 0
        self.implant_data = {}
        
        self.load_experimental_ids()
        
        self.notebook = ttk.Notebook(root)
        self.selection_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.selection_tab, text="Select Animals")
        self.notebook.pack(fill='both', expand=True)
        
        self.setup_selection_tab()
    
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
    
    def setup_selection_tab(self):
        """Setup the animal selection interface"""
        ttk.Label(self.selection_tab, text="Select Animals for Implant (hold Ctrl for multiple):").grid(row=0, column=0, columnspan=2, pady=5)
        
        # Listbox for selecting multiple mice
        self.mice_listbox = tk.Listbox(self.selection_tab, selectmode="multiple", height=15)
        self.mice_listbox.grid(row=1, column=0, columnspan=2, padx=5, pady=5, sticky="ew")
        
        # Scrollbar for listbox
        scrollbar = ttk.Scrollbar(self.selection_tab, orient="vertical", command=self.mice_listbox.yview)
        scrollbar.grid(row=1, column=2, sticky="ns", pady=5)
        self.mice_listbox.configure(yscrollcommand=scrollbar.set)
        
        # Populate listbox with experimental IDs
        for exp_id in self.experimental_ids:
            self.mice_listbox.insert(tk.END, exp_id)
        
        # Start entry button
        ttk.Button(self.selection_tab, text="Start Implant Entry", command=self.start_implant_entry).grid(row=2, column=0, columnspan=2, pady=10)
    
    def start_implant_entry(self):
        """Start the implant entry process for selected mice"""
        selected_indices = self.mice_listbox.curselection()
        if not selected_indices:
            messagebox.showerror("Error", "Please select at least one animal!")
            return
        
        self.selected_mice = [self.experimental_ids[i] for i in selected_indices]
        self.current_mouse_index = 0
        self.implant_data = {}
        
        self.show_implant_form()
    
    def show_implant_form(self):
        """Show implant form for current mouse"""
        # Clear previous tabs except selection
        for widget in self.notebook.winfo_children():
            if widget != self.selection_tab:
                widget.destroy()
        
        current_mouse = self.selected_mice[self.current_mouse_index]
        
        self.implant_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.implant_tab, text=f"Implant: {current_mouse} ({self.current_mouse_index + 1}/{len(self.selected_mice)})")
        self.notebook.select(self.implant_tab)
        
        # Mouse info
        ttk.Label(self.implant_tab, text=f"Entering implant data for: {current_mouse}", font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=3, pady=10)
        
        # Date
        ttk.Label(self.implant_tab, text="Date:").grid(row=1, column=0, sticky="e", padx=5, pady=5)
        self.date_entry = ttk.Entry(self.implant_tab)
        self.date_entry.grid(row=1, column=1, padx=5, pady=5)
        
        # Location (buttons)
        ttk.Label(self.implant_tab, text="Location:").grid(row=2, column=0, sticky="e", padx=5, pady=5)
        location_frame = ttk.Frame(self.implant_tab)
        location_frame.grid(row=2, column=1, sticky="w", padx=5, pady=5)

        # --- Begin MODIFICATION: Location variable and trace ---
        self.location_var = tk.StringVar()
        self.location_var.trace_add("write", self.update_coordinates)  # <-- Add trace to auto-update coordinates
        # --- End MODIFICATION ---
        
        ttk.Button(location_frame, text="LEC", command=lambda: self.location_var.set("lec")).pack(side="left", padx=2)
        ttk.Button(location_frame, text="MEC", command=lambda: self.location_var.set("mec")).pack(side="left", padx=2)
        ttk.Label(location_frame, textvariable=self.location_var, width=5).pack(side="left", padx=5)
        
        # AP
        ttk.Label(self.implant_tab, text="AP:").grid(row=3, column=0, sticky="e", padx=5, pady=5)
        self.ap_entry = ttk.Entry(self.implant_tab)
        self.ap_entry.grid(row=3, column=1, padx=5, pady=5)
        
        # ML
        ttk.Label(self.implant_tab, text="ML:").grid(row=4, column=0, sticky="e", padx=5, pady=5)
        self.ml_entry = ttk.Entry(self.implant_tab)
        self.ml_entry.grid(row=4, column=1, padx=5, pady=5)
        
        # DV
        ttk.Label(self.implant_tab, text="DV:").grid(row=5, column=0, sticky="e", padx=5, pady=5)
        self.dv_entry = ttk.Entry(self.implant_tab)
        self.dv_entry.grid(row=5, column=1, padx=5, pady=5)
        
        # Lens
        ttk.Label(self.implant_tab, text="Lens:").grid(row=6, column=0, sticky="e", padx=5, pady=5)
        self.lens_entry = ttk.Entry(self.implant_tab)
        self.lens_entry.grid(row=6, column=1, padx=5, pady=5)
        
        # Miniscope (buttons)
        ttk.Label(self.implant_tab, text="Miniscope:").grid(row=7, column=0, sticky="e", padx=5, pady=5)
        self.miniscope_var = tk.StringVar()
        miniscope_frame = ttk.Frame(self.implant_tab)
        miniscope_frame.grid(row=7, column=1, sticky="w", padx=5, pady=5)
        
        ttk.Button(miniscope_frame, text="1", command=lambda: self.miniscope_var.set("1")).pack(side="left", padx=2)
        ttk.Button(miniscope_frame, text="2", command=lambda: self.miniscope_var.set("2")).pack(side="left", padx=2)
        ttk.Label(miniscope_frame, textvariable=self.miniscope_var, width=5).pack(side="left", padx=5)
        
        # Signal (slider)
        ttk.Label(self.implant_tab, text="Signal (0-4):").grid(row=8, column=0, sticky="e", padx=5, pady=5)
        signal_frame = ttk.Frame(self.implant_tab)
        signal_frame.grid(row=8, column=1, sticky="w", padx=5, pady=5)
        
        self.signal_var = tk.DoubleVar()
        self.signal_scale = tk.Scale(signal_frame, from_=0, to=4, resolution=0.5, orient="horizontal", variable=self.signal_var, length=200)
        self.signal_scale.pack(side="left")
        ttk.Label(signal_frame, textvariable=self.signal_var, width=5).pack(side="left", padx=5)
        
        # Notes (larger text area)
        ttk.Label(self.implant_tab, text="Notes:").grid(row=9, column=0, sticky="ne", padx=5, pady=5)
        self.notes_text = tk.Text(self.implant_tab, height=4, width=40)
        self.notes_text.grid(row=9, column=1, padx=5, pady=5)
        
        # Buttons
        button_frame = ttk.Frame(self.implant_tab)
        button_frame.grid(row=10, column=0, columnspan=3, pady=20)
        
        if self.current_mouse_index > 0:
            ttk.Button(button_frame, text="Previous", command=self.previous_mouse).pack(side="left", padx=5)
        
        ttk.Button(button_frame, text="Save & Next" if self.current_mouse_index < len(self.selected_mice) - 1 else "Save & Finish", 
                  command=self.save_and_next).pack(side="left", padx=5)
        
        ttk.Button(button_frame, text="Cancel", command=self.cancel_entry).pack(side="left", padx=5)
        
        # Load previous data if it exists...
        if current_mouse in self.implant_data:
            data = self.implant_data[current_mouse]
            self.date_entry.delete(0, tk.END)
            self.date_entry.insert(0, data.get('implant_date', ''))
            self.location_var.set(data.get('implant_location', ''))
            self.ap_entry.delete(0, tk.END)
            self.ap_entry.insert(0, data.get('implant_ap', ''))
            self.ml_entry.delete(0, tk.END)
            self.ml_entry.insert(0, data.get('implant_ml', ''))
            self.dv_entry.delete(0, tk.END)
            self.dv_entry.insert(0, data.get('implant_dv', ''))
            self.lens_entry.delete(0, tk.END)
            self.lens_entry.insert(0, data.get('implant_lens', ''))
            self.miniscope_var.set(data.get('implant_miniscope', ''))
            self.signal_var.set(float(data.get('implant_signal', '0')))
            self.notes_text.delete("1.0", tk.END)
            self.notes_text.insert("1.0", data.get('implant_notes', ''))

    # --- Begin MODIFICATION: Add update_coordinates method ---
    def update_coordinates(self, *args):
        location = self.location_var.get()
        if location == "lec":
            self.ap_entry.delete(0, tk.END)
            self.ap_entry.insert(0, "3.2")
            self.ml_entry.delete(0, tk.END)
            self.ml_entry.insert(0, "4.5")
            self.dv_entry.delete(0, tk.END)
            self.dv_entry.insert(0, "2.5")
        elif location == "mec":
            self.ap_entry.delete(0, tk.END)
            self.ap_entry.insert(0, "5.0")
            self.ml_entry.delete(0, tk.END)
            self.ml_entry.insert(0, "3.2")
            self.dv_entry.delete(0, tk.END)
            self.dv_entry.insert(0, "2.3")
    # --- End MODIFICATION ---

    def save_and_next(self):
        """Save current mouse data and move to next mouse or finish"""
        current_mouse = self.selected_mice[self.current_mouse_index]
        
        # Validate required fields
        if not self.date_entry.get():
            messagebox.showerror("Error", "Date is required!")
            return
        
        # Collect data
        self.implant_data[current_mouse] = {
            'implant_date': self.date_entry.get(),
            'implant_location': self.location_var.get(),
            'implant_ap': self.ap_entry.get(),
            'implant_ml': self.ml_entry.get(),
            'implant_dv': self.dv_entry.get(),
            'implant_lens': self.lens_entry.get(),
            'implant_miniscope': self.miniscope_var.get(),
            'implant_signal': str(self.signal_var.get()),
            'implant_notes': self.notes_text.get("1.0", tk.END).strip()
        }
        
        # Move to next mouse or finish
        self.current_mouse_index += 1
        if self.current_mouse_index < len(self.selected_mice):
            self.show_implant_form()
        else:
            self.finish_entry()
    
    def previous_mouse(self):
        """Go back to previous mouse"""
        if self.current_mouse_index > 0:
            # Save current data first
            current_mouse = self.selected_mice[self.current_mouse_index]
            self.implant_data[current_mouse] = {
                'implant_date': self.date_entry.get(),
                'implant_location': self.location_var.get(),
                'implant_ap': self.ap_entry.get(),
                'implant_ml': self.ml_entry.get(),
                'implant_dv': self.dv_entry.get(),
                'implant_lens': self.lens_entry.get(),
                'implant_miniscope': self.miniscope_var.get(),
                'implant_signal': str(self.signal_var.get()),
                'implant_notes': self.notes_text.get("1.0", tk.END).strip()
            }
            
            self.current_mouse_index -= 1
            self.show_implant_form()
            
            # Load previous data if it exists
            current_mouse = self.selected_mice[self.current_mouse_index]
            if current_mouse in self.implant_data:
                data = self.implant_data[current_mouse]
                self.date_entry.delete(0, tk.END)
                self.date_entry.insert(0, data.get('implant_date', ''))
                self.location_var.set(data.get('implant_location', ''))
                self.ap_entry.delete(0, tk.END)
                self.ap_entry.insert(0, data.get('implant_ap', ''))
                self.ml_entry.delete(0, tk.END)
                self.ml_entry.insert(0, data.get('implant_ml', ''))
                self.dv_entry.delete(0, tk.END)
                self.dv_entry.insert(0, data.get('implant_dv', ''))
                self.lens_entry.delete(0, tk.END)
                self.lens_entry.insert(0, data.get('implant_lens', ''))
                self.miniscope_var.set(data.get('implant_miniscope', ''))
                self.signal_var.set(float(data.get('implant_signal', '0')))
                self.notes_text.delete("1.0", tk.END)
                self.notes_text.insert("1.0", data.get('implant_notes', ''))
    
    def cancel_entry(self):
        """Cancel the entry process and return to selection"""
        if messagebox.askyesno("Cancel", "Are you sure you want to cancel? All unsaved data will be lost."):
            self.current_mouse_index = 0
            self.implant_data = {}
            self.selected_mice = []
            
            # Remove implant tab and return to selection
            for widget in self.notebook.winfo_children():
                if widget != self.selection_tab:
                    widget.destroy()
            self.notebook.select(self.selection_tab)
    
    def finish_entry(self):
        """Save all data to Excel and finish"""
        if self.update_excel():
            messagebox.showinfo("Success", f"Implant data saved for {len(self.selected_mice)} mice!")
            
            # Reset and return to selection
            self.current_mouse_index = 0
            self.implant_data = {}
            self.selected_mice = []
            
            for widget in self.notebook.winfo_children():
                if widget != self.selection_tab:
                    widget.destroy()
            self.notebook.select(self.selection_tab)
            self.mice_listbox.selection_clear(0, tk.END)
    
    def update_excel(self):
        """Update Excel with all implant data"""
        try:
            wb = load_workbook(EXCEL_FILE)
            sheet = wb[MINISCOPE_SHEET]
            headers = [str(cell.value) for cell in sheet[1] if cell.value]
            
            exp_id_idx = headers.index('experimental_id')
            
            # Find or create implant column indices
            implant_fields = ['implant_date', 'implant_location', 'implant_ap', 'implant_ml', 'implant_dv', 
                            'implant_lens', 'implant_miniscope', 'implant_signal', 'implant_notes']
            
            implant_columns = {}
            for field in implant_fields:
                if field in headers:
                    implant_columns[field] = headers.index(field)
                else:
                    # Add new column
                    new_col_idx = len(headers)
                    sheet.cell(row=1, column=new_col_idx + 1, value=field)
                    headers.append(field)
                    implant_columns[field] = new_col_idx
            
            # Update rows for each mouse
            for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
                if row and len(row) > exp_id_idx and row[exp_id_idx] in self.implant_data:
                    mouse_data = self.implant_data[row[exp_id_idx]]
                    for field, value in mouse_data.items():
                        if field in implant_columns:
                            col_idx = implant_columns[field] + 1  # 1-based for openpyxl
                            sheet.cell(row=row_idx, column=col_idx, value=value)
            
            wb.save(EXCEL_FILE)
            return True
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to update Excel: {e}")
            return False

root = tk.Tk()
app = ImplantEntryApp(root)
root.mainloop()
