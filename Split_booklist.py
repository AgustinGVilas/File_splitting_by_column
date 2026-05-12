import re
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pandas as pd


COLUMN_NAME = "temp School"


def safe_filename(value: str) -> str:
    value = str(value).strip()
    value = re.sub(r"[^\w\-. ]+", "_", value)
    value = re.sub(r"\s+", "_", value)
    return value[:150] if value else "blank"


def create_loading_window(total):
    win = tk.Tk()
    win.title("Processing")
    win.geometry("350x120")
    win.resizable(False, False)

    label = tk.Label(win, text="Starting...", anchor="w")
    label.pack(pady=10, padx=10, fill="x")

    progress = ttk.Progressbar(win, orient="horizontal", length=300, mode="determinate")
    progress.pack(pady=10)
    progress["maximum"] = total

    return win, label, progress


def main():
    root = tk.Tk()
    root.withdraw()

    input_file = filedialog.askopenfilename(
        title="Select the Excel file",
        filetypes=[("Excel files", "*.xlsx *.xlsm *.xls")],
    )
    if not input_file:
        return

    output_dir = filedialog.askdirectory(title="Select the folder to save the files")
    if not output_dir:
        return

    input_path = Path(input_file)
    output_path = Path(output_dir)

    try:
        df = pd.read_excel(input_path)
    except Exception as e:
        messagebox.showerror("Error", f"Could not read the Excel file:\n{e}")
        return

    matched_column = None
    for col in df.columns:
        if str(col).strip().lower() == COLUMN_NAME.lower():
            matched_column = col
            break

    if matched_column is None:
        messagebox.showerror("Error", f"Column '{COLUMN_NAME}' not found.")
        return

    groups = df[matched_column].dropna().astype(str).str.strip().unique()

    if len(groups) == 0:
        messagebox.showinfo("Info", f"No values found in '{COLUMN_NAME}'.")
        return

    # Create loading window
    load_win, label, progress = create_loading_window(len(groups))
    load_win.update()

    created_files = 0

    for i, group in enumerate(groups, start=1):
        label.config(text=f"Processing: {group} ({i}/{len(groups)})")
        progress["value"] = i
        load_win.update_idletasks()

        group_df = df[df[matched_column].astype(str).str.strip() == group].copy()
        group_df.drop(columns=[matched_column], inplace=True)

        filename = f"{safe_filename(group)}.xlsx"
        out_file = output_path / filename

        counter = 2
        while out_file.exists():
            out_file = output_path / f"{safe_filename(group)}_{counter}.xlsx"
            counter += 1

        try:
            group_df.to_excel(out_file, index=False)
            created_files += 1
        except Exception as e:
            load_win.destroy()
            messagebox.showerror("Error", f"Error saving '{group}':\n{e}")
            return

    load_win.destroy()

    messagebox.showinfo(
        "Done",
        f"Created {created_files} file(s) in:\n{output_path}",
    )


if __name__ == "__main__":
    main()