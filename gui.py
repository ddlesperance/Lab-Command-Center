import tkinter as tk
from tkinter import ttk
import subprocess
import sys

# List script names here
SCRIPTS = [
    ("Batch Entry", "batch_entry.py"),
    ("Df16 Miniscope Project Entry", "df16_ms_entry.py"),
    ("Injection Entry", "injection_entry.py"),
    ("Implant Entry", "implant_entry.py"),
    ("Baseplate Entry", "baseplate_entry.py"),
    ("Parameter Entry", "parameter_entry.py"),
    ("NOR Entry", "nor_entry.py"),
    ("LL Entry", "ll_entry.py"),
    ("NN Entry", "nn_entry.py"),
    ("SIP Entry", "sip_entry.py"),
    ("LN Entry", "ln_entry.py"),
    ("CCL Entry", "ccl_entry.py"),
    ("CCN Entry", "ccn_entry.py"),
    ("Behavior Summary", "behavior_summary.py"),
    ("Behavior Summary Graphs", "behavior_summary_graphs.py"),
    ("Data Backup", "data_backup.py"),
    ("Breeding Productivity", "breeding_productivity.py"),
    ("Breeding Productivity History", "breeding_productivity_history.py"),
    # Add more as needed
]

def run_script(script):
    subprocess.Popen([sys.executable, script])

root = tk.Tk()
root.title("Lab Command Center Launcher")
root.geometry("400x600")

ttk.Label(root, text="Select a Function to Run:", font=("Arial", 14, "bold")).pack(pady=20)

for label, script in SCRIPTS:
    ttk.Button(root, text=label, command=lambda s=script: run_script(s), width=30).pack(pady=8)

ttk.Label(root, text="Close this window when done.", font=("Arial", 10)).pack(side="bottom", pady=10)

root.mainloop()