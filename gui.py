import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import threading
import os
import csv
import replace

def choose_folder():
    path = filedialog.askdirectory(initialdir=os.getcwd())
    if path:
        folder_var.set(path)

def populate_table(rows):
    for i in table.get_children():
        table.delete(i)
    for old, new in rows:
        table.insert('', 'end', values=(old, new))
    mappings_count_var.set(f"{len(rows)} mappings loaded")
    # redraw gridlines to reflect new content
    try:
        schedule_redraw()
    except Exception:
        pass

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
    table.insert('', 'end', values=("", ""))
    mappings_count_var.set(f"{len(table.get_children())} mappings loaded")
    try:
        schedule_redraw()
    except Exception:
        pass

def delete_selected():
    sel = table.selection()
    if not sel:
        return
    for s in sel:
        table.delete(s)
    mappings_count_var.set(f"{len(table.get_children())} mappings loaded")
    try:
        schedule_redraw()
    except Exception:
        pass

def get_mappings_from_table():
    rows = []
    for iid in table.get_children():
        v = table.item(iid, 'values')
        old = v[0].strip() if len(v) > 0 else ''
        new = v[1].strip() if len(v) > 1 else ''
        if old:
            rows.append((old, new))
    return rows

def on_cell_double_click(event):
    # identify row/column
    region = table.identify("region", event.x, event.y)
    if region != "cell":
        return
    row = table.identify_row(event.y)
    col = table.identify_column(event.x)
    if not row or not col:
        return
    x, y, width, height = table.bbox(row, col)
    value = table.set(row, column=col)
    # Use a borderless Toplevel positioned over the cell so it receives input
    # compute absolute position for the editor; if bbox is invalid, abort
    try:
        abs_x = table.winfo_rootx() + x
        abs_y = table.winfo_rooty() + y
    except Exception:
        return

    # enforce minimal sensible size
    min_w, min_h = 60, 20
    w = max(min_w, width)
    h = max(min_h, height)

    editor = tk.Toplevel(root)
    editor.overrideredirect(True)
    # place as topmost briefly so it appears above other windows
    try:
        editor.attributes('-topmost', True)
    except Exception:
        pass
    editor.geometry(f"{w}x{h}+{abs_x}+{abs_y}")
    try:
        editor.lift()
    except Exception:
        pass

    entry = tk.Entry(editor)
    entry.pack(fill='both', expand=True)
    entry.insert(0, value)
    try:
        entry.focus_force()
    except Exception:
        try:
            entry.focus_set()
        except Exception:
            pass

    # ensure the editor receives keyboard events
    try:
        editor.grab_set()
    except Exception:
        pass

    # after a short delay remove topmost so it doesn't stay above other apps
    def clear_topmost():
        try:
            editor.attributes('-topmost', False)
        except Exception:
            pass
    editor.after(200, clear_topmost)

    def save_edit(event=None):
        try:
            newval = entry.get()
            cid = int(col.replace('#','')) - 1
            vals = list(table.item(row, 'values'))
            vals[cid] = newval
            table.item(row, values=vals)
            mappings_count_var.set(f"{len(table.get_children())} mappings loaded")
        finally:
            try:
                editor.grab_release()
            except Exception:
                pass
            try:
                editor.destroy()
            except Exception:
                pass
            try:
                schedule_redraw()
            except Exception:
                pass

    def cancel_edit(event=None):
        try:
            editor.grab_release()
        except Exception:
            pass
        try:
            editor.destroy()
        except Exception:
            pass
        try:
            schedule_redraw()
        except Exception:
            pass

    entry.bind('<Return>', save_edit)
    entry.bind('<FocusOut>', save_edit)
    entry.bind('<Escape>', cancel_edit)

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

# Treeview (the actual table)
table = ttk.Treeview(table_frame, columns=('old','new'), show='headings', height=12)
table.heading('old', text='Old text')
table.heading('new', text='New text')
table.column('old', width=300)
table.column('new', width=300)
table.grid(row=0, column=0, sticky='nsew')
table.bind('<Double-1>', on_cell_double_click)

# optional vertical scrollbar
vsb = ttk.Scrollbar(table_frame, orient='vertical', command=table.yview)
table.configure(yscroll=vsb.set)
vsb.grid(row=0, column=1, sticky='ns')

# Canvas overlay for gridlines (on top so lines are visible)
# use the frame's background color instead of empty string
grid_canvas = tk.Canvas(table_frame, highlightthickness=0, bd=0, bg=table_frame.cget('bg'))
grid_canvas.place(in_=table_frame, relx=0, rely=0, relwidth=1, relheight=1)
# canvas created after the Treeview, so it is already stacked above; no lift() call needed

def draw_gridlines():
    grid_canvas.delete('gridline')
    # ensure geometry is calculated
    try:
        table.update_idletasks()
    except Exception:
        pass

    # table widget offset inside the frame (canvas coords are frame-relative)
    tx = table.winfo_x()
    ty = table.winfo_y()
    t_w = table.winfo_width()
    t_h = table.winfo_height()

    # if geometry not ready yet, try again shortly
    if t_w <= 1 or t_h <= 1:
        table_frame.after(100, draw_gridlines)
        return

    # column vertical positions (relative to tree)
    cols = ('old','new')
    x = 0
    col_x = []
    for c in cols:
        try:
            w = int(table.column(c, option='width'))
        except Exception:
            w = 100
        col_x.append(x)
        x += w
    col_x.append(x)  # right edge

    # draw vertical lines (offset by table x)
    for cx in col_x:
        grid_canvas.create_line(tx + cx, ty, tx + cx, ty + t_h, fill='#888888', width=1, tags='gridline')

    # draw horizontal lines per visible row
    for iid in table.get_children():
        try:
            bx = table.bbox(iid)
            if not bx:
                continue
            _, y, _, h = bx
            grid_canvas.create_line(tx, ty + y + h, tx + t_w, ty + y + h, fill='#bbbbbb', width=1, tags='gridline')
        except tk.TclError:
            continue

    # draw a border around the table to make alignment obvious
    grid_canvas.create_rectangle(tx, ty, tx + t_w, ty + t_h, outline='#666666', tags='gridline')

    # try to ensure canvas is above (ignore errors)
    try:
        grid_canvas.tkraise()
    except Exception:
        try:
            grid_canvas.lift()
        except Exception:
            pass

# redraw when layout changes or content updates
def schedule_redraw(event=None):
    # small delay to allow widths to settle
    table_frame.after(50, draw_gridlines)

# bindings to keep gridlines in sync
table.bind('<Configure>', schedule_redraw)
table.bind('<Motion>', schedule_redraw)
table.bind('<<TreeviewOpen>>', schedule_redraw)
table.bind('<<TreeviewClose>>', schedule_redraw)
table.bind('<Button-1>', schedule_redraw)
table.bind('<MouseWheel>', schedule_redraw)

# forward relevant mouse events from canvas to tree so click/edit still works
def _forward(ev, seq):
    try:
        # convert canvas coordinates to table-local coordinates
        local_x = ev.x - table.winfo_x()
        local_y = ev.y - table.winfo_y()
        table.event_generate(seq, x=local_x, y=local_y)
    except Exception:
        pass

grid_canvas.bind('<Button-1>', lambda e: _forward(e, '<Button-1>'))
grid_canvas.bind('<Double-1>', lambda e: _forward(e, '<Double-1>'))
grid_canvas.bind('<ButtonRelease-1>', lambda e: _forward(e, '<ButtonRelease-1>'))
grid_canvas.bind('<B1-Motion>', lambda e: _forward(e, '<B1-Motion>'))
grid_canvas.bind('<Button-2>', lambda e: _forward(e, '<Button-2>'))
grid_canvas.bind('<Button-3>', lambda e: _forward(e, '<Button-3>'))

# ensure gridlines drawn after startup / after populate_table
frm.after(200, draw_gridlines)

start_btn = tk.Button(frm, text="Start Replace", command=run_replace)
start_btn.grid(row=3, column=0, columnspan=2, pady=(12,0))

status_var = tk.StringVar(value="Idle")
tk.Label(frm, textvariable=status_var).grid(row=3, column=2, columnspan=6, pady=(12,0), sticky='w')

root.mainloop()