import pandas as pd
import tkinter as tk
from tkinter import scrolledtext, messagebox
import re

def natural_key(s):
    # Splits the string by digits for human-like sorting (b1, b2, ..., b10)
    return [int(text) if text.isdigit() else text.lower() for text in re.split('(\d+)', str(s))]

def show_breeding_history():
    try:
        progeny = pd.read_excel('data.xlsx', sheet_name='breeding progeny')
    except Exception as e:
        messagebox.showerror("File Error", f"Could not read sheet: {e}")
        return

    # Natural-sort cage identifiers (b1, b2, ... b10, ...)
    cages = sorted(progeny['cob'].dropna().unique(), key=natural_key)

    txt_lines = []
    for cage in cages:
        pups = progeny[progeny['cob'] == cage]
        n_litters = pups['dob'].nunique()
        n_pups = len(pups)
        n_mutants = (pups['genotype'].astype(str).str.lower() == 'mt').sum()
        txt_lines.append(f"Cage: {cage}")
        txt_lines.append(f"  Litters: {n_litters}")
        txt_lines.append(f"  Pups:    {n_pups}")
        txt_lines.append(f"  Mutants: {n_mutants}")
        txt_lines.append("-" * 30)

    summary_text = "\n".join(txt_lines) if txt_lines else "No cages found."

    win = tk.Tk()
    win.title("Colony Breeding History")
    stxt = scrolledtext.ScrolledText(win, width=40, height=28, font=('Consolas', 11))
    stxt.insert('1.0', summary_text)
    stxt.config(state='disabled')
    stxt.pack(fill=tk.BOTH, expand=1)
    tk.Button(win, text="Close", command=win.destroy).pack(pady=4)
    win.mainloop()

if __name__ == "__main__":
    show_breeding_history()