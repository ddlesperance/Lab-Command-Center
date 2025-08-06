import pandas as pd
import tkinter as tk
from tkinter import simpledialog, messagebox

EXPERIMENTS = {
    'LL':  ('ll_9', 'll_experiment'),
    'NN':  ('nn_7', 'nn_experiment'),
    'NOR': ('nor_6', 'nor_experiment'),
    'LN':  ('ln_6', 'ln_experiment'),
    'SIP': ('sip_n1', 'sip_experiment'),
}

GROUPS = [
    'lec male wt', 'lec male mt', 'lec female wt', 'lec female mt',
    'mec male wt', 'mec male mt', 'mec female wt', 'mec female mt'
]

def get_group(implant, sex, genotype):
    sex_str = 'male' if str(sex).lower().strip() == 'm' else 'female'
    return f"{str(implant).lower().strip()} {sex_str} {str(genotype).lower().strip()}"

def process_experiment(df, last_trial_col, exp_col):
    group_data = {group: [] for group in GROUPS}
    for _, row in df.iterrows():
        if (
            last_trial_col in row and pd.notna(row[last_trial_col]) and str(row[last_trial_col]).strip() != "" and
            exp_col in row and pd.notna(row[exp_col]) and str(row[exp_col]).strip() != ""
        ):
            group = get_group(row['implant_location'], row['sex'], row['genotype'])
            if group in group_data:
                exp = str(row[exp_col])
                sig = row.get("parameter_signal", "")
                if pd.isna(sig): sig = ""
                group_data[group].append((exp, sig))
    max_n = max([len(x) for x in group_data.values()]+[0])
    table = {}
    for group in GROUPS:
        exp_entries = group_data[group]
        table[group] = [len(exp_entries)] + [exp for exp, _ in exp_entries] + [""] * (max_n - len(exp_entries))
        table[group+"_signal"] = [""] + [sig for _, sig in exp_entries] + [""] * (max_n - len(exp_entries))
    ordered_cols = []
    export_headers = []
    for group in GROUPS:
        ordered_cols.append(group)
        ordered_cols.append(group+"_signal")
        export_headers.append(group)
        export_headers.append("signal")
    df_out = pd.DataFrame({col: table[col] for col in ordered_cols})
    df_out.columns = export_headers
    return df_out

if __name__ == '__main__':
    root = tk.Tk()
    root.withdraw()
    date_str = simpledialog.askstring("Date Entry", "Enter date (YYYYMMDD):")
    if not date_str or not date_str.isdigit() or len(date_str) != 8:
        messagebox.showerror("Invalid input", "Please enter the date in YYYYMMDD format.")
        exit()
    infile = 'data.xlsx'
    mastersheet = 'df16 miniscope'
    outfile = f'behavior_summary_{date_str}.xlsx'
    df = pd.read_excel(infile, sheet_name=mastersheet)
    with pd.ExcelWriter(outfile, engine='openpyxl') as writer:
        for exp, (last_col, exp_col) in EXPERIMENTS.items():
            df_summary = process_experiment(df, last_col, exp_col)
            df_summary.to_excel(writer, sheet_name=exp, index=False)
    messagebox.showinfo("Complete", f'Behavior summary written to "{outfile}"')