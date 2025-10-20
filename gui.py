import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import threading
import os
import csv
import replace
from tksheet import Sheet

def choose_folder():
    path = filedialog.askdirectory(initialdir=os.getcwd())
    if path:
        folder_var.set(path)

def populate_table(rows):
    # rows: list of (old, new)
    try:
        sheet.set_sheet_data([[old, new] for old, new in rows], reset_col_positions=True)
    except Exception as e:
        # fallback: if sheet isn't available, keep behavior safe
        print("populate_table", e)
        pass
    mappings_count_var.set(f"{len(rows)} mappings loaded")

def load_csv():
    path = filedialog.askopenfilename(
        title="Select CSV with replacements",
        filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
    )
    if not path:
        return
    try:
        rows = []
        with open(path, 'r', encoding='utf-8-sig', newline='') as f:
            reader = csv.reader(f)
            for row in reader:
                if not row:
                    continue
                old = row[0].strip() if len(row) > 0 else ''
                new = row[1].strip() if len(row) > 1 else ''
                if old:
                    rows.append((old, new))
        if not rows:
            messagebox.showwarning("CSV", "No valid mappings found in CSV (first column must be old text).")
            return
        populate_table(rows)
    except Exception as e:
        messagebox.showerror("Error loading CSV", str(e))

def save_csv():
    path = filedialog.asksaveasfilename(defaultextension=".csv",
                                        filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
    if not path:
        return
    try:
        rows = get_mappings_from_table()
        with open(path, 'w', encoding='utf-8', newline='') as f:
            writer = csv.writer(f)
            for old, new in rows:
                writer.writerow([old, new])
        messagebox.showinfo("Saved", f"Saved {len(rows)} mappings to {path}")
    except Exception as e:
        messagebox.showerror("Error saving CSV", str(e))

def add_row():
    try:
        sheet.insert_row(row=["", ""], idx=sheet.get_total_rows())
    except Exception as e:
        # fallback if sheet missing
        print("add_row", e)
        pass
    try:
        rows = sheet.get_sheet_data()
        mappings_count_var.set(f"{len(rows)} mappings loaded")
    except Exception:
        pass

def delete_selected():
    try:
        sel_rows = sheet.get_selected_rows()
        if not sel_rows:
            return
        # delete from bottom to top to keep indices stable
        sheet.delete_rows(sel_rows)
        # for r in sorted(sel_rows, reverse=True):
        rows = sheet.get_sheet_data()
        mappings_count_var.set(f"{len(rows)} mappings loaded")
    except Exception as e:
        print("delete_selected", e)
        pass

def get_mappings_from_table():
    rows = []
    try:
        data = sheet.get_sheet_data()
    except Exception as e:
        print("get_mappings_from_table", e)
        data = []
    for r in data:
        old = r[0].strip() if len(r) > 0 and r[0] is not None else ''
        new = r[1].strip() if len(r) > 1 and r[1] is not None else ''
        if old:
            rows.append((old, new))
    return rows

def run_replace():
    folder = folder_var.get() or os.getcwd()
    recursive = include_subfolders_var.get()
    mappings = get_mappings_from_table()
    if not mappings:
        messagebox.showwarning("No mappings", "Please load or enter mappings first.")
        return

    start_btn.config(state="disabled")
    status_var.set("Running...")

    def worker():
        # collect .docx files
        docx_paths = []
        if recursive:
            for root_dir, dirs, files in os.walk(folder):
                for name in files:
                    if name.lower().endswith('.docx'):
                        docx_paths.append(os.path.join(root_dir, name))
        else:
            for name in os.listdir(folder):
                if name.lower().endswith('.docx'):
                    docx_paths.append(os.path.join(folder, name))

        total = len(docx_paths)
        changed_files = []

        for idx, path in enumerate(docx_paths, start=1):
            root.after(0, status_var.set, f"Processing {idx}/{total}: {os.path.basename(path)}")
            try:
                file_modified = False
                for old, new in mappings:
                    try:
                        modified = replace.replace_text_in_docx(path, old, new)
                        if modified:
                            file_modified = True
                    except Exception:
                        pass
                if file_modified:
                    changed_files.append(path)
            except Exception:
                pass

        def on_done():
            status_var.set("Idle")
            start_btn.config(state="normal")
            messagebox.showinfo("Done", f"Processed {total} .docx files.\nModified: {len(changed_files)}\n\n" +
                                    ("\n".join(changed_files) if changed_files else "No files modified."))
        root.after(0, on_done)

    threading.Thread(target=worker, daemon=True).start()

# UI
root = tk.Tk()
root.title("DOCX Replace - CSV Table")

frm = tk.Frame(root, padx=10, pady=10)
frm.pack(fill="both", expand=True)

tk.Label(frm, text="Folder:").grid(row=0, column=0, sticky="w")
folder_var = tk.StringVar(value=os.getcwd())
tk.Entry(frm, textvariable=folder_var, width=50).grid(row=0, column=1, padx=5)
tk.Button(frm, text="Browse...", command=choose_folder).grid(row=0, column=2)

tk.Button(frm, text="Load CSV", command=load_csv).grid(row=0, column=3, padx=(8,0))
tk.Button(frm, text="Save CSV", command=save_csv).grid(row=0, column=4, padx=(8,0))
tk.Button(frm, text="Add Row", command=add_row).grid(row=0, column=5, padx=(8,0))
tk.Button(frm, text="Delete Selected", command=delete_selected).grid(row=0, column=6, padx=(8,0))
mappings_count_var = tk.StringVar(value="0 mappings loaded")
tk.Label(frm, textvariable=mappings_count_var).grid(row=0, column=7, sticky="w", padx=(8,0))

include_subfolders_var = tk.BooleanVar(value=True)
tk.Checkbutton(frm, text="Include subfolders", variable=include_subfolders_var).grid(row=1, column=0, columnspan=2, sticky="w", pady=(8,0))

# Table container so we can overlay a Canvas for gridlines
table_frame = tk.Frame(frm)
table_frame.grid(row=2, column=0, columnspan=8, pady=(8,0), sticky='nsew')
table_frame.grid_rowconfigure(0, weight=1)
table_frame.grid_columnconfigure(0, weight=1)

# Use tksheet.Sheet when available for a spreadsheet-like table; otherwise fall back to ttk.Treeview
sheet = None
try:
    sheet = Sheet(table_frame, headers=['Old text', 'New text'], column_width=300)
    sheet.grid(row=0, column=0, sticky='nsew')
    # allow column resizing and in-place editing
    sheet.enable_bindings(("single_select", "row_select", "column_width_resize", "arrowkeys", "edit_cell"))
except Exception:
    sheet = None

# ensure the table expands with the frame

start_btn = tk.Button(frm, text="Start Replace", command=run_replace)
start_btn.grid(row=3, column=0, columnspan=2, pady=(12,0))

status_var = tk.StringVar(value="Idle")
tk.Label(frm, textvariable=status_var).grid(row=3, column=2, columnspan=6, pady=(12,0), sticky='w')

root.mainloop()