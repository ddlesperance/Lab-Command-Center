import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook

EXCEL_FILE = 'data.xlsx'
MINISCOPE_SHEET = 'df16 miniscope'

class ParameterEntryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Parameter Data Entry")
        self.root.geometry("800x700")
        
        # Initialize data structures
        self.experimental_ids = []
        self.selected_mice = []
        self.current_mouse_index = 0
        self.parameter_data = {}
        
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
            
            # Find experimental_id column
            exp_id_col = None
            for col_idx, cell in enumerate(sheet[1], 1):
                if cell.value and str(cell.value).strip().lower() == 'experimental_id':
                    exp_id_col = col_idx
                    break
            
            if exp_id_col is None:
                messagebox.showerror("Error", "experimental_id column not found!")
                return
            
            # Get all experimental IDs
            self.experimental_ids = []
            for row in range(2, sheet.max_row + 1):
                exp_id = sheet.cell(row=row, column=exp_id_col).value
                if exp_id:
                    self.experimental_ids.append(str(exp_id))
                    
        except Exception as e:
            messagebox.showerror("Error", f"Error loading data: {e}")
    
    def setup_selection_tab(self):
        """Setup animal selection interface"""
        ttk.Label(self.selection_tab, 
                 text="Select Animals for Parameter Entry (Ctrl+Click for multiple):",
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
        ttk.Button(self.selection_tab, text="Start Parameter Entry", 
                  command=self.start_parameter_entry).grid(row=2, column=1, pady=15)
    
    def start_parameter_entry(self):
        """Begin entry process for selected mice"""
        selected_indices = self.mice_listbox.curselection()
        if not selected_indices:
            messagebox.showerror("Error", "Please select at least one animal!")
            return
        
        self.selected_mice = [self.experimental_ids[i] for i in selected_indices]
        self.current_mouse_index = 0
        self.parameter_data = {}
        self.show_parameter_form()
    
    def show_parameter_form(self):
        """Show form for current mouse"""
        # Clear previous tabs
        for widget in self.notebook.winfo_children():
            if widget != self.selection_tab:
                widget.destroy()
        
        current_mouse = self.selected_mice[self.current_mouse_index]
        self.parameter_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.parameter_tab, 
                         text=f"Parameters: {current_mouse} ({self.current_mouse_index+1}/{len(self.selected_mice)})")
        self.notebook.select(self.parameter_tab)
        
        # Header
        ttk.Label(self.parameter_tab, 
                 text=f"Parameter Data for: {current_mouse}",
                 font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=4, pady=10)
        
        # Date field
        ttk.Label(self.parameter_tab, text="Date:").grid(row=1, column=0, padx=10, pady=5, sticky="e")
        self.date_entry = ttk.Entry(self.parameter_tab, width=15)
        self.date_entry.grid(row=1, column=1, padx=10, pady=5, sticky="w")
        
        # Miniscope buttons with auto-population
        ttk.Label(self.parameter_tab, text="Miniscope:").grid(row=2, column=0, padx=10, pady=5, sticky="e")
        miniscope_frame = ttk.Frame(self.parameter_tab)
        miniscope_frame.grid(row=2, column=1, padx=10, pady=5, sticky="w")
        
        self.miniscope_var = tk.StringVar()
        self.miniscope_var.trace_add("write", self.update_miniscope_defaults)
        ttk.Button(miniscope_frame, text="1", width=3, 
                  command=lambda: self.miniscope_var.set("1")).pack(side="left", padx=2)
        ttk.Button(miniscope_frame, text="2", width=3, 
                  command=lambda: self.miniscope_var.set("2")).pack(side="left", padx=2)
        ttk.Label(miniscope_frame, textvariable=self.miniscope_var, width=3).pack(side="left", padx=5)
        
        # Room buttons
        ttk.Label(self.parameter_tab, text="Room:").grid(row=3, column=0, padx=10, pady=5, sticky="e")
        room_frame = ttk.Frame(self.parameter_tab)
        room_frame.grid(row=3, column=1, padx=10, pady=5, sticky="w")
        
        self.room_var = tk.StringVar()
        ttk.Button(room_frame, text="A", width=3, 
                  command=lambda: self.room_var.set("A")).pack(side="left", padx=2)
        ttk.Button(room_frame, text="B", width=3, 
                  command=lambda: self.room_var.set("B")).pack(side="left", padx=2)
        ttk.Label(room_frame, textvariable=self.room_var, width=3).pack(side="left", padx=5)
        
        # Gain (Entry + Slider: 0-8, step 0.1)
        ttk.Label(self.parameter_tab, text="Gain:").grid(row=4, column=0, padx=10, pady=5, sticky="e")
        gain_frame = ttk.Frame(self.parameter_tab)
        gain_frame.grid(row=4, column=1, columnspan=2, padx=10, pady=5, sticky="w")
        
        self.gain_var = tk.DoubleVar(value=0.0)
        self.gain_entry = ttk.Entry(gain_frame, textvariable=self.gain_var, width=8)
        self.gain_entry.pack(side="left", padx=2)
        self.gain_scale = tk.Scale(gain_frame, from_=0, to=8, resolution=0.1, 
                                  orient="horizontal", variable=self.gain_var, 
                                  length=200, showvalue=0)
        self.gain_scale.pack(side="left", padx=5)
        
        # LED (Entry + Slider: 0-2, step 0.1)
        ttk.Label(self.parameter_tab, text="LED:").grid(row=5, column=0, padx=10, pady=5, sticky="e")
        led_frame = ttk.Frame(self.parameter_tab)
        led_frame.grid(row=5, column=1, columnspan=2, padx=10, pady=5, sticky="w")
        
        self.led_var = tk.DoubleVar(value=0.0)
        self.led_entry = ttk.Entry(led_frame, textvariable=self.led_var, width=8)
        self.led_entry.pack(side="left", padx=2)
        self.led_scale = tk.Scale(led_frame, from_=0, to=2, resolution=0.1, 
                                 orient="horizontal", variable=self.led_var, 
                                 length=200, showvalue=0)
        self.led_scale.pack(side="left", padx=5)
        
        # Focus (Entry + Slider: 0-1000, step 1)
        ttk.Label(self.parameter_tab, text="Focus:").grid(row=6, column=0, padx=10, pady=5, sticky="e")
        focus_frame = ttk.Frame(self.parameter_tab)
        focus_frame.grid(row=6, column=1, columnspan=2, padx=10, pady=5, sticky="w")
        
        self.focus_var = tk.IntVar(value=0)
        self.focus_entry = ttk.Entry(focus_frame, textvariable=self.focus_var, width=8)
        self.focus_entry.pack(side="left", padx=2)
        self.focus_scale = tk.Scale(focus_frame, from_=0, to=1000, resolution=1, 
                                   orient="horizontal", variable=self.focus_var, 
                                   length=200, showvalue=0)
        self.focus_scale.pack(side="left", padx=5)
        
        # Signal (Entry + Slider: 0-4, step 0.5)
        ttk.Label(self.parameter_tab, text="Signal:").grid(row=7, column=0, padx=10, pady=5, sticky="e")
        signal_frame = ttk.Frame(self.parameter_tab)
        signal_frame.grid(row=7, column=1, columnspan=2, padx=10, pady=5, sticky="w")
        
        self.signal_var = tk.DoubleVar(value=0.0)
        self.signal_entry = ttk.Entry(signal_frame, textvariable=self.signal_var, width=8)
        self.signal_entry.pack(side="left", padx=2)
        self.signal_scale = tk.Scale(signal_frame, from_=0, to=4, resolution=0.5, 
                                    orient="horizontal", variable=self.signal_var, 
                                    length=200, showvalue=0)
        self.signal_scale.pack(side="left", padx=5)
        
        # Notes (large text area)
        ttk.Label(self.parameter_tab, text="Notes:").grid(row=8, column=0, padx=10, pady=5, sticky="ne")
        self.notes_text = tk.Text(self.parameter_tab, height=6, width=50)
        self.notes_text.grid(row=8, column=1, columnspan=3, padx=10, pady=5, sticky="nsew")
        
        # Navigation buttons
        button_frame = ttk.Frame(self.parameter_tab)
        button_frame.grid(row=9, column=0, columnspan=4, pady=20)
        
        if self.current_mouse_index > 0:
            ttk.Button(button_frame, text="← Previous", 
                      command=self.previous_mouse).pack(side="left", padx=10)
        
        btn_text = "Save & Next" if self.current_mouse_index < len(self.selected_mice)-1 else "Save & Finish"
        ttk.Button(button_frame, text=btn_text, 
                  command=self.save_and_next).pack(side="left", padx=10)
        
        ttk.Button(button_frame, text="Cancel", 
                  command=self.cancel_entry).pack(side="left", padx=10)
        
        # Load existing data if available
        if current_mouse in self.parameter_data:
            self.load_existing_data(current_mouse)
    
    def update_miniscope_defaults(self, *args):
        """Auto-populate fields when miniscope is selected"""
        miniscope = self.miniscope_var.get()
        if miniscope == "1":
            self.room_var.set("A")
            self.gain_var.set(8.0)
            self.led_var.set(0.3)
            self.focus_var.set(500)
        elif miniscope == "2":
            self.room_var.set("B")
            self.gain_var.set(8.0)
            self.led_var.set(0.3)
            self.focus_var.set(500)
    
    def load_existing_data(self, mouse_id):
        """Load previously entered data"""
        data = self.parameter_data[mouse_id]
        self.date_entry.delete(0, tk.END)
        self.date_entry.insert(0, data.get('parameter_date', ''))
        self.miniscope_var.set(data.get('parameter_miniscope', ''))
        self.room_var.set(data.get('parameter_room', ''))
        self.gain_var.set(float(data.get('parameter_gain', 0.0)))
        self.led_var.set(float(data.get('parameter_led', 0.0)))
        self.focus_var.set(int(data.get('parameter_focus', 0)))
        self.signal_var.set(float(data.get('parameter_signal', 0.0)))
        self.notes_text.delete("1.0", tk.END)
        self.notes_text.insert("1.0", data.get('parameter_notes', ''))
    
    def save_and_next(self):
        """Save data and proceed to next mouse"""
        current_mouse = self.selected_mice[self.current_mouse_index]
        
        # Validate required fields
        if not self.date_entry.get():
            messagebox.showerror("Error", "Date is required!")
            return
        
        # Save data
        self.parameter_data[current_mouse] = {
            'parameter_date': self.date_entry.get(),
            'parameter_miniscope': self.miniscope_var.get(),
            'parameter_room': self.room_var.get(),
            'parameter_gain': str(self.gain_var.get()),
            'parameter_led': str(self.led_var.get()),
            'parameter_focus': str(self.focus_var.get()),
            'parameter_signal': str(self.signal_var.get()),
            'parameter_notes': self.notes_text.get("1.0", tk.END).strip()
        }
        
        # Move to next mouse or finish
        self.current_mouse_index += 1
        if self.current_mouse_index < len(self.selected_mice):
            self.show_parameter_form()
        else:
            self.finish_entry()
    
    def previous_mouse(self):
        """Return to previous mouse"""
        if self.current_mouse_index > 0:
            # Save current data
            current_mouse = self.selected_mice[self.current_mouse_index]
            self.parameter_data[current_mouse] = {
                'parameter_date': self.date_entry.get(),
                'parameter_miniscope': self.miniscope_var.get(),
                'parameter_room': self.room_var.get(),
                'parameter_gain': str(self.gain_var.get()),
                'parameter_led': str(self.led_var.get()),
                'parameter_focus': str(self.focus_var.get()),
                'parameter_signal': str(self.signal_var.get()),
                'parameter_notes': self.notes_text.get("1.0", tk.END).strip()
            }
            
            # Go to previous mouse
            self.current_mouse_index -= 1
            self.show_parameter_form()
    
    def cancel_entry(self):
        """Cancel entry process"""
        self.current_mouse_index = 0
        self.parameter_data = {}
        self.selected_mice = []
        for widget in self.notebook.winfo_children():
            if widget != self.selection_tab:
                widget.destroy()
        self.notebook.select(self.selection_tab)
    
    def finish_entry(self):
        """Save all data to Excel, only to existing columns."""
        try:
            wb = load_workbook(EXCEL_FILE)
            sheet = wb[MINISCOPE_SHEET]
            
            # Find column indices by scanning the header row
            column_map = {}
            for col_idx, cell in enumerate(sheet[1], 1):
                if cell.value:
                    header_name = str(cell.value).strip().lower()
                    column_map[header_name] = col_idx
            
            # Check required columns exist
            required_columns = ['experimental_id', 'parameter_date', 'parameter_miniscope', 
                              'parameter_room', 'parameter_gain', 'parameter_led', 
                              'parameter_focus', 'parameter_signal', 'parameter_notes']
            
            missing_columns = [col for col in required_columns if col not in column_map]
            if missing_columns:
                messagebox.showerror("Error", f"Missing columns: {', '.join(missing_columns)}")
                return
            
            # Update data for each selected mouse
            for row_idx in range(2, sheet.max_row + 1):
                exp_id_cell = sheet.cell(row=row_idx, column=column_map['experimental_id'])
                exp_id = str(exp_id_cell.value) if exp_id_cell.value else ""
                
                if exp_id in self.parameter_data:
                    data = self.parameter_data[exp_id]
                    for field_name, value in data.items():
                        if field_name in column_map:
                            col_idx = column_map[field_name]
                            sheet.cell(row=row_idx, column=col_idx, value=value)
            
            wb.save(EXCEL_FILE)
            messagebox.showinfo("Success", f"Parameter data saved for {len(self.parameter_data)} mice!")
            self.cancel_entry()  # Return to selection screen
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save data: {e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = ParameterEntryApp(root)
    root.mainloop()
