import tkinter as tk
from tkinter import ttk
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import pandas as pd
import matplotlib.pyplot as plt

EXPERIMENTS = {
    'LL':  ('ll_9', 'll_experiment'),
    'NN':  ('nn_7', 'nn_experiment'),
    'NOR': ('nor_6', 'nor_experiment'),
    'LN':  ('ln_6', 'ln_experiment'),
    'SIP': ('sip_n1', 'sip_experiment'),
}

ROIS = ['lec', 'mec']
GROUPS_ORDER = [('male wt', 'm', 'wt'), ('male mt', 'm', 'mt'), ('female wt', 'f', 'wt'), ('female mt', 'f', 'mt')]
BAR_COLORS = ['lightgreen', 'green', 'violet', 'purple']

def get_group_count(df, roi, sex, genotype, last_trial_col, exp_col):
    return (
        (df['implant_location'].str.lower() == roi) &
        (df['sex'].str.lower() == sex) &
        (df['genotype'].str.lower() == genotype) &
        (df[last_trial_col].notna()) &
        (df[exp_col].notna()) &
        (df[last_trial_col].astype(str).str.strip() != '') &
        (df[exp_col].astype(str).str.strip() != '')
    ).sum()

def show_graphs():
    df = pd.read_excel('data.xlsx', sheet_name='df16 miniscope')
    
    n_row = len(EXPERIMENTS)
    n_col = len(ROIS)
    fig, axes = plt.subplots(n_row, n_col, figsize=(n_col*5, n_row*4), squeeze=False)

    for i, (exp, (last_col, exp_col)) in enumerate(EXPERIMENTS.items()):
        for j, roi in enumerate(ROIS):
            values = []
            for _, sex, geno in GROUPS_ORDER:
                count = get_group_count(df, roi, sex, geno, last_col, exp_col)
                values.append(count)
            ax = axes[i, j]
            bars = ax.bar([label for label, _, _ in GROUPS_ORDER], values, color=BAR_COLORS)
            ax.set_title(f"{exp} - {roi.upper()}")
            ax.set_ylabel("Experiments completed")
            ax.set_ylim(0, max(values)+2 if (values and max(values)>0) else 5)
            for bar, val in zip(bars, values):
                ax.text(bar.get_x() + bar.get_width()/2, val+0.1, str(val), ha='center', va='bottom')
            ax.set_xticklabels([label for label, _, _ in GROUPS_ORDER], rotation=45, ha='right')
    fig.tight_layout()

    win = tk.Tk()
    win.title("Experiment Completion Graphs")
    canvas = FigureCanvasTkAgg(fig, master=win)
    canvas.draw()
    canvas.get_tk_widget().pack(fill=tk.BOTH, expand=1)

    win.mainloop()

if __name__ == '__main__':
    show_graphs()