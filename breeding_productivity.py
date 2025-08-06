import pandas as pd
import tkinter as tk
from tkinter import scrolledtext, messagebox

def summarize_breeding_colony():
    # Read data
    try:
        pairs = pd.read_excel('data.xlsx', sheet_name='breeding pairs')
        progeny = pd.read_excel('data.xlsx', sheet_name='breeding progeny')
    except Exception as e:
        messagebox.showerror("File Error", f"Could not read sheets:\n{e}")
        return

    txt_lines = []
    cages = sorted(pairs['cage'].dropna().unique(), key=str)

    for cage in cages:
        # Breeder info
        breeders = pairs[pairs['cage'] == cage].copy()
        breeders = breeders.sort_values(['sex', 'genotype', 'breeder_id'])
        breeders_info = []
        for idx, row in breeders.iterrows():
            breeders_info.append(
                f"  {row['sex']:1}  {row['genotype']:2}  {str(row['breeder_id']):8}  {str(row['dob'])}"
            )
        # Progeny info for cage
        pups = progeny[progeny['cob'] == cage]
        n_litters = pups['dob'].nunique()
        n_pups = len(pups)
        n_mutants = (pups['genotype'].astype(str).str.lower() == "mt").sum()

        txt_lines.append(f"Cage: {cage}")
        txt_lines.append("  sex genotype  id        dob")
        for line in breeders_info:
            txt_lines.append(line)
        txt_lines.append(f"  Litters: {n_litters}")
        txt_lines.append(f"  Pups:    {n_pups}")
        txt_lines.append(f"  Mutants: {n_mutants}")
        txt_lines.append("-" * 35)

    summary_text = "\n".join(txt_lines) if txt_lines else "No cages found."

    # Tkinter plain text popup
    win = tk.Tk()
    win.title("Breeding Colony Summary")
    stxt = scrolledtext.ScrolledText(win, width=54, height=28, font=('Consolas', 11))
    stxt.insert('1.0', summary_text)
    stxt.config(state='disabled')
    stxt.pack(fill=tk.BOTH, expand=1)
    tk.Button(win, text="Close", command=win.destroy).pack(pady=4)
    win.mainloop()

if __name__ == '__main__':
    summarize_breeding_colony()