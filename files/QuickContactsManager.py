import tkinter as tk
import ttkbootstrap as ttk
from tkinter import messagebox
from tkinter import filedialog, messagebox
import pandas as pd
import shutil
from pathlib import Path
import json

def save_theme(theme_name):
    with open(CONFIG_FILE, "w") as f:
        json.dump({"theme": theme_name}, f)
def load_theme():
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, "r") as f:
            config = json.load(f)
            return config.get("theme", "darkly")
    return "darkly"
def center_main_window(window, width, height):
    def _center():
        screen_width = window.winfo_screenwidth()
        screen_height = window.winfo_screenheight()
        x = (screen_width // 2) - (width // 2)
        y = (screen_height // 2) - (height // 2)
        window.geometry(f"{width}x{height}+{x}+{y}")
    window.after(10, _center)


# Load Files
BASE_DIR = Path(__file__).parent
SPREADSHEET_DIR = BASE_DIR / "spreadsheet"
ICON_DIR = BASE_DIR / "icon"
CONFIG_DIR = BASE_DIR / "config"
FILENAME = SPREADSHEET_DIR / "Contacts_MasterList.xlsx"
ICON = ICON_DIR / "QuickContacts_icon.ico"
CONFIG_FILE = CONFIG_DIR / "config.json"

try:
    df = pd.read_excel(FILENAME)
except FileNotFoundError:
    df = pd.DataFrame(columns=[
        "Organization", "Type", "Email", "Phone", "Address", "Country", "ContactName", "ContactEmail", "ContactPhone", "Website", "SocialMedia", "Contacted", "Interested"])

### Main Window ###
last_theme = load_theme()
root = ttk.Window(themename=last_theme)
style = ttk.Style()
root.title("QuickContacts")
root.iconbitmap(ICON)

# Screen
app_width = 1500
app_height = 800
center_main_window(root, app_width, app_height)
screen_width = root.winfo_screenwidth()
screen_height = root.winfo_screenheight()
x = (screen_width // 2) - (app_width // 2)
y = (screen_height // 2) - (app_height // 2)
root.geometry(f"{app_width}x{app_height}+{x}+{y}")

# Menu
menubar = tk.Menu(root)
root.config(menu=menubar)
# Theme changer
theme_menu = tk.Menu(menubar, tearoff=0)
menubar.add_cascade(label="Themes", menu=theme_menu)
# Import list
file_menu = tk.Menu(menubar, tearoff=0)
menubar.add_cascade(label="Import", menu=file_menu)
active_theme = tk.StringVar(value=last_theme) # Track theme

def change_theme(theme_name):
    style.theme_use(theme_name)
    active_theme.set(theme_name)
    save_theme(theme_name)
    update_checkmarks()

def update_checkmarks():
    for i in range(theme_menu.index("end") + 1):
        label = theme_menu.entrycget(i, "label")
        theme_menu.entryconfig(i, label=label.replace(" ✓",""))
    for i in range(theme_menu.index("end") + 1):
        if theme_menu.entrycget(i, "label") == active_theme.get():
            theme_menu.entryconfig(i, label=f"{active_theme.get()} ✓")
for theme in style.theme_names():
    theme_menu.add_command(
        label=theme,
        command=lambda t=theme: change_theme(t)
    )
update_checkmarks()

def import_file():
    messagebox.showinfo("Import Data", "Select a master list to import.\n\n⚠️ This will replace your current contact list.")
    filepath = filedialog.askopenfilename(
        title="Select Excel File", filetypes=[("Excel files", "*.xlsx *.xls")])
    if not filepath:
        return
    confirm = messagebox.askyesno("Confirm Import", "Are you sure you want to replace the current list with this file?")
    if not confirm:
        return
    try:
        global df
        df = pd.read_excel(filepath)
        df.to_excel(FILENAME, index=False)
        refresh_view()
        messagebox.showinfo("Import Successful", "The contact list has been updated.")
    except Exception as e:
        messagebox.showerror("Import Failed", f"An error occurred:\n{e}")
file_menu.add_command(label="Import", command=import_file)

# Selection tabs
notebook = ttk.Notebook(root)
notebook.pack(expand=True, fill='both')
tab_view = ttk.Frame(notebook)
tab_search = ttk.Frame(notebook)
tab_edit = ttk.Frame(notebook)
notebook.add(tab_view, text="📋 All Records")
notebook.add(tab_search, text="🔍 Advanced Search")
notebook.add(tab_edit, text="✏️ Update Records")


### All Records Tab ###

# Search Bar
search_frame = ttk.Frame(tab_view)
search_frame.pack(fill='x', pady=5, padx=5)
search_label = ttk.Label(search_frame, text="Search:")
search_label.pack(side='left')
search_var = tk.StringVar()
search_entry = ttk.Entry(search_frame, textvariable=search_var)
search_entry.pack(side='left', fill='x', expand=True, padx=5)
search_entry.bind("<Return>", lambda event: filter_view())

def export_to_downloads():
    downloads_folder = Path.home() / "Downloads"
    destination = downloads_folder / FILENAME.name
    try:
        shutil.copy(FILENAME, destination)
        tk.messagebox.showinfo("Export Successful", f"File saved to:\n{destination}")
    except Exception as e:
        tk.messagebox.showerror("Export Failed", f"An error occurred:\n{e}")
def filter_view():
    query = search_var.get().lower()
    if query:
        filtered_df = df[df.apply(lambda row: row.astype(str).str.lower().str.contains(query).any(), axis=1)]
    else:
        filtered_df = df
    sorted_df = filtered_df.sort_values(by='Organization', key=lambda col: col.str.lower()) # List by alphabetical order
    for row in tree.get_children():
        tree.delete(row)
    for _, row in sorted_df.iterrows():
        clean_row = ["" if pd.isna(val) else val for val in row]
        tree.insert('', 'end', values=clean_row)

# Buttons
search_button = ttk.Button(search_frame, text="Search", command=filter_view)
search_button.pack(side='left', padx=5)
clear_button = ttk.Button(search_frame, text="Clear", command=lambda: [search_var.set(''), refresh_view()])
clear_button.pack(side='left')
export_button = ttk.Button(search_frame, text="Export", command=export_to_downloads)
export_button.pack(side='left', padx=5)

# Viewscreen
view_frame = ttk.Frame(tab_view)
view_frame.pack(expand=True, fill='both')
vsb = ttk.Scrollbar(view_frame, orient="vertical")
hsb = ttk.Scrollbar(view_frame, orient="horizontal")
tree = ttk.Treeview(view_frame, columns=list(df.columns), show='headings', yscrollcommand=vsb.set, xscrollcommand=hsb.set)
vsb.config(command=tree.yview)
hsb.config(command=tree.xview)
vsb.pack(side='right', fill='y')
hsb.pack(side='bottom', fill='x')
tree.pack(expand=True, fill='both')

def on_row_double_click(event):
    selected_item = tree.selection()
    if selected_item:
        item_values = tree.item(selected_item[0], 'values')
        open_detail_window(item_values)

tree.bind("<Double-1>", on_row_double_click)
for col in df.columns:
    if col.lower() == "name":
        tree.column(col, anchor='w', width=200)
    elif col.lower() == "company" or col.lower() == "organization":
        tree.column(col, anchor='w', width=180)
    elif col.lower() == "email":
        tree.column(col, anchor='w', width=220)
    else:
        tree.column(col, anchor='center', width=120)
    tree.heading(col, text=col)
def refresh_view():
    for row in tree.get_children():
        tree.delete(row)
    sorted_df = df.sort_values(by='Organization', key=lambda col: col.str.lower())
    for _, row in sorted_df.iterrows():
        clean_row = ["" if pd.isna(val) else val for val in row]
        tree.insert('', 'end', values=clean_row)
refresh_button = ttk.Button(tab_view, text="Refresh", command=refresh_view)
refresh_button.pack(pady=5)
refresh_view()

def open_detail_window(values):
    detail_win = tk.Toplevel()
    detail_win.title("Contact Details")

    # Adjust link colors based upon theme
    current_theme = style.theme_use()
    dark_themes = ["darkly", "superhero", "cyborg", "solar", "vapor"]
    link_color = "#00ffff" if current_theme in dark_themes else "#0000ee"
    for idx, col in enumerate(df.columns):
        label = ttk.Label(detail_win, text=f"{col}:", font=('Arial', 10, 'bold'))
        label.grid(row=idx, column=0, sticky='nw', padx=10, pady=5)
        val = str(values[idx])
        text = tk.Text(detail_win, height=1, wrap='word', font=('Arial', 10))
        text.insert(tk.END, val)
        text.config(state='disabled', bg=detail_win.cget('bg'), relief='flat', cursor='arrow')
        text.grid(row=idx, column=1, sticky='nw', padx=10, pady=5)
        if col.lower() in ['email', 'contactemail']:
            link = f"mailto:{val}"
        elif col.lower() in ['website', 'socialmedia']:
            link = val if val.startswith('http') else f"http://{val}"
        else:
            link = None
        if link:
            def callback(event, url=link):
                import webbrowser
                webbrowser.open_new(url)
            text.config(state='normal')
            text.delete("1.0", tk.END)
            text.insert(tk.END, val)
            text.tag_add("link", "1.0", "end")
            text.tag_config("link", foreground=link_color, underline=True)
            text.tag_bind("link", "<Button-1>", callback)
            text.config(state='disabled')

    def center_window():
        detail_win.update_idletasks()
        w = detail_win.winfo_width()
        h = detail_win.winfo_height()
        screen_w = detail_win.winfo_screenwidth()
        screen_h = detail_win.winfo_screenheight()
        x = (screen_w // 2) - (w // 2)
        y = (screen_h // 2) - (h // 2)
        detail_win.geometry(f"{w}x{h}+{x}+{y}")
    detail_win.after(10, center_window)


### Advanced Search Tab ###

search_columns = ["Organization", "Type", "ContactName", "Address", "Country", "Contacted", "Interested"]

# Dropdown
dropdown_options = {
    "Contacted": ["", "Yes", "No"],
    "Interested": ["", "Yes", "No", "Maybe", "Later", "n/a"],
    "Type": ["", "Association", "Committee", "Company", "Consultant", "Extension", "Government", "Media", "NGO", "Research Station", "University"]
}
filter_frame = ttk.Frame(tab_search)
filter_frame.pack(pady=10, padx=10, fill='x')
filter_entries = []

def create_filter_row(parent, row):
    col_var = tk.StringVar()
    col_menu = ttk.Combobox(parent, textvariable=col_var, values=search_columns, state='readonly', width=15)
    col_menu.grid(row=row, column=0, padx=5, pady=2)
    val_var = tk.StringVar()
    val_entry = ttk.Entry(parent, textvariable=val_var, width=30)
    val_entry.grid(row=row, column=1, padx=5)

    def update_value_widget(event=None):
        col = col_var.get()
        val_entry.grid_forget()
        if col in dropdown_options:
            val_menu = ttk.Combobox(parent, textvariable=val_var, values=dropdown_options[col], state='readonly', width=28)
            val_menu.grid(row=row, column=1, padx=5)
            filter_entries[row - 1]["val_widget"] = val_menu
        else:
            val_entry.grid(row=row, column=1, padx=5)
            filter_entries[row - 1]["val_widget"] = val_entry

    col_menu.bind("<<ComboboxSelected>>", update_value_widget)
    filter_entries.append({"col_var": col_var, "val_var": val_var, "val_widget": val_entry})

# Filter Rows (4 in total)
for i in range(4):
    create_filter_row(filter_frame, i + 1)

search_frame = ttk.Frame(tab_search)
search_frame.pack(expand=True, fill='both', padx=10, pady=10)
vsb = ttk.Scrollbar(search_frame, orient="vertical")
hsb = ttk.Scrollbar(search_frame, orient="horizontal")
search_tree = ttk.Treeview(
    search_frame,
    columns=list(df.columns), show='headings', yscrollcommand=vsb.set, xscrollcommand=hsb.set)
vsb.config(command=search_tree.yview)
hsb.config(command=search_tree.xview)
vsb.pack(side='right', fill='y')
hsb.pack(side='bottom', fill='x')
search_tree.pack(expand=True, fill='both')

for col in df.columns:
    if col.lower() == "name":
        search_tree.column(col, anchor='w', width=200)
    elif col.lower() in ["company", "organization"]:
        search_tree.column(col, anchor='w', width=180)
    elif col.lower() == "email":
        search_tree.column(col, anchor='w', width=220)
    else:
        search_tree.column(col, anchor='center', width=120)
    search_tree.heading(col, text=col)
def advanced_search():
    filtered_df = df.copy()
    for entry in filter_entries:
        col = entry["col_var"].get()
        val = entry["val_var"].get().strip()
        if col and val:
            if col in dropdown_options:
                if val.lower() == "n/a":
                    filtered_df = filtered_df[filtered_df[col].isna()]
                else:
                    filtered_df = filtered_df[filtered_df[col].astype(str) == val]
            else:
                filtered_df = filtered_df[filtered_df[col].astype(str).str.lower().str.contains(val.lower(), na=False)] # Non-sensitive partial match

    for row in search_tree.get_children():
        search_tree.delete(row)
    for _, row in filtered_df.iterrows():
        clean_row = ["" if pd.isna(val) else val for val in row]
        search_tree.insert('', 'end', values=clean_row)

# Search button
search_button = ttk.Button(tab_search, text="Search", command=advanced_search)
search_button.pack(pady=5)

def on_search_tree_double_click(event):
    selected_item = search_tree.focus()
    if selected_item:
        values = search_tree.item(selected_item, 'values')
        open_detail_window(values)
search_tree.bind("<Double-1>", on_search_tree_double_click)

def open_detail_window(values):
    detail_win = tk.Toplevel()
    detail_win.title("Contact Details")

    # Adjust link colors based upon theme
    current_theme = style.theme_use()
    dark_themes = ["darkly", "superhero", "cyborg", "solar", "vapor"]
    link_color = "#00ffff" if current_theme in dark_themes else "#0000ee"

    for idx, col in enumerate(df.columns):
        label = ttk.Label(detail_win, text=f"{col}:", font=('Arial', 10, 'bold'))
        label.grid(row=idx, column=0, sticky='nw', padx=10, pady=5)
        val = str(values[idx])
        text = tk.Text(detail_win, height=1, wrap='word', font=('Arial', 10))
        text.insert(tk.END, val)
        text.config(state='disabled', bg=detail_win.cget('bg'), relief='flat', cursor='arrow')
        text.grid(row=idx, column=1, sticky='nw', padx=10, pady=5)
        if col.lower() in ['email', 'contactemail']:
            link = f"mailto:{val}"
        elif col.lower() in ['website', 'socialmedia']:
            link = val if val.startswith('http') else f"http://{val}"
        else:
            link = None
        if link:
            def callback(event, url=link):
                import webbrowser
                webbrowser.open_new(url)
            text.config(state='normal')
            text.delete("1.0", tk.END)
            text.insert(tk.END, val)
            text.tag_add("link", "1.0", "end")
            text.tag_config("link", foreground=link_color, underline=True)
            text.tag_bind("link", "<Button-1>", callback)
            text.config(state='disabled')

    def center_window():
        detail_win.update_idletasks()
        w = detail_win.winfo_width()
        h = detail_win.winfo_height()
        screen_w = detail_win.winfo_screenwidth()
        screen_h = detail_win.winfo_screenheight()
        x = (screen_w // 2) - (w // 2)
        y = (screen_h // 2) - (h // 2)
        detail_win.geometry(f"{w}x{h}+{x}+{y}")
    detail_win.after(10, center_window)


### Update Records Tab ###
ttk.Label(tab_edit, text="Add, Edit, or Delete entries").pack(pady=20)
btn_frame = ttk.Frame(tab_edit)
btn_frame.pack(pady=20)

def center_window(window, width, height):
    window.update_idletasks()
    screen_width = window.winfo_screenwidth()
    screen_height = window.winfo_screenheight()
    x = (screen_width // 2) - (width // 2)
    y = (screen_height // 2) - (height // 2)
    window.geometry(f"{width}x{height}+{x}+{y}")

def open_add_window():
    add_win = tk.Toplevel()
    add_win.title("Add New Record")
    window_width = 400
    window_height = 595
    center_window(add_win, window_width, window_height)
    fields = ["Organization", "Type", "Email", "Phone", "Address", "Country", "ContactName", "ContactEmail", "ContactPhone", "Website", "SocialMedia", "Contacted", "Interested"]
    vars_dict = {}

    for i, field in enumerate(fields):
        ttk.Label(add_win, text=field + ":").grid(row=i, column=0, sticky='w', padx=10, pady=5)
        var = tk.StringVar()
        vars_dict[field] = var
        if field in dropdown_options:
            entry = ttk.Combobox(add_win, textvariable=var, values=dropdown_options[field], state='readonly')
        else:
            entry = ttk.Entry(add_win, textvariable=var)
        entry.grid(row=i, column=1, padx=10, pady=5, sticky='ew')
    add_win.columnconfigure(1, weight=1)

    def add_record():
        new_data = {field: vars_dict[field].get() for field in fields}
        global df
        df = pd.concat([df, pd.DataFrame([new_data])], ignore_index=True)
        df.to_excel(FILENAME, index=False)
        refresh_view()  # Refresh main table
        add_win.destroy()

    add_btn = ttk.Button(add_win, text="Add Record", command=add_record)
    add_btn.grid(row=len(fields), column=0, columnspan=2, pady=10)
    add_win.columnconfigure(1, weight=1)

def open_delete_window():
    delete_win = tk.Toplevel()
    delete_win.title("Delete Record")
    window_width = 1000
    window_height = 500
    center_window(delete_win, window_width, window_height)
    search_var = tk.StringVar()

    # Search bar
    search_frame = ttk.Frame(delete_win)
    search_frame.pack(fill='x', padx=10, pady=5)
    ttk.Label(search_frame, text="Search:").pack(side='left')
    search_entry = ttk.Entry(search_frame, textvariable=search_var)
    search_entry.pack(side='left', fill='x', expand=True, padx=5)

    # Treeview
    tree_frame = ttk.Frame(delete_win)
    tree_frame.pack(expand=True, fill='both', padx=10, pady=10)
    vsb = ttk.Scrollbar(tree_frame, orient="vertical")
    hsb = ttk.Scrollbar(tree_frame, orient="horizontal")

    delete_tree = ttk.Treeview(
        tree_frame,
        columns=list(df.columns), show='headings', yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    vsb.config(command=delete_tree.yview)
    hsb.config(command=delete_tree.xview)
    vsb.pack(side='right', fill='y')
    hsb.pack(side='bottom', fill='x')
    delete_tree.pack(expand=True, fill='both')

    for col in df.columns:
        delete_tree.heading(col, text=col)
        delete_tree.column(col, width=120, anchor='w')

    # Refresh
    def refresh_delete_tree():
        query = search_var.get().lower()
        filtered_df = df[df.apply(lambda row: row.astype(str).str.lower().str.contains(query).any(), axis=1)] if query else df
        delete_tree.delete(*delete_tree.get_children())
        for i, row in filtered_df.iterrows():
            clean_values = ["" if pd.isna(val) else str(val) for val in row]
            delete_tree.insert('', 'end', iid=str(i), values=clean_values)

    # update tree
    search_entry.bind("<KeyRelease>", lambda e: refresh_delete_tree())
    refresh_delete_tree()

    # Delete button
    def delete_selected():
        selected = delete_tree.selection()
        if not selected:
            tk.messagebox.showwarning("No Selection", "Please select a row to delete.")
            return
        confirm = tk.messagebox.askyesno("Confirm Delete", "Are you sure you want to delete the selected record?")
        if confirm:
            global df
            for item in selected:
                df.drop(index=int(item), inplace=True)
            df.reset_index(drop=True, inplace=True)
            df.to_excel(FILENAME, index=False)
            delete_win.destroy()
            refresh_view()
    delete_btn = ttk.Button(delete_win, text="Delete Selected", command=delete_selected)
    delete_btn.pack(pady=5)

def open_edit_window():
    edit_win = tk.Toplevel()
    edit_win.title("Edit Record")
    window_width = 1000
    window_height = 430
    center_window(edit_win, window_width, window_height)
    search_var = tk.StringVar()

    # Search bar
    search_frame = ttk.Frame(edit_win)
    search_frame.pack(fill='x', padx=10, pady=5)
    ttk.Label(search_frame, text="Search:").pack(side='left')
    search_entry = ttk.Entry(search_frame, textvariable=search_var)
    search_entry.pack(side='left', fill='x', expand=True, padx=5)

    tree_frame = ttk.Frame(edit_win)
    tree_frame.pack(expand=True, fill='both', padx=10, pady=5)
    tree_scroll_y = ttk.Scrollbar(tree_frame, orient="vertical")
    tree_scroll_x = ttk.Scrollbar(tree_frame, orient="horizontal")

    edit_tree = ttk.Treeview(
        tree_frame,
        columns=list(df.columns), show='headings', yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set)

    tree_scroll_y.config(command=edit_tree.yview)
    tree_scroll_x.config(command=edit_tree.xview)
    tree_scroll_y.pack(side='right', fill='y')
    tree_scroll_x.pack(side='bottom', fill='x')
    edit_tree.pack(expand=True, fill='both')

    for col in df.columns:
        edit_tree.heading(col, text=col)
        edit_tree.column(col, width=120, anchor='w')

    def refresh_edit_tree():
        query = search_var.get().lower()
        filtered_df = df[df.apply(lambda row: row.astype(str).str.lower().str.contains(query).any(), axis=1)] if query else df
        edit_tree.delete(*edit_tree.get_children())
        for i, row in filtered_df.iterrows():
            clean_row = ["" if pd.isna(val) else val for val in row]
            edit_tree.insert('', 'end', iid=str(i), values=clean_row)
    search_entry.bind("<KeyRelease>", lambda e: refresh_edit_tree())

    def open_row_editor(event):
        item_id = edit_tree.focus()
        if not item_id:
            return
        row_index = int(item_id)
        row_data = df.loc[row_index]
        editor = tk.Toplevel(edit_win)
        editor.title("Edit Row")
        vars_dict = {}
        for i, field in enumerate(df.columns):
            ttk.Label(editor, text=field + ":").grid(row=i, column=0, sticky='w', padx=10, pady=8)
            var = tk.StringVar(value=row_data[field])
            vars_dict[field] = var
            if field in dropdown_options:
                widget = ttk.Combobox(editor, textvariable=var, values=dropdown_options[field], state='readonly')
            else:
                widget = ttk.Entry(editor, textvariable=var)
            widget.grid(row=i, column=1, padx=10, pady=8, sticky='ew')
        editor.columnconfigure(1, weight=1)
        editor.update_idletasks()
        width = editor.winfo_width()
        height = max(editor.winfo_height(), 680)
        center_window(editor, width, height)

        def save_changes():
            for field in df.columns:
                df.at[row_index, field] = vars_dict[field].get()
            df.to_excel(FILENAME, index=False)
            refresh_view()
            refresh_edit_tree()
            editor.destroy()
        ttk.Button(editor, text="Save Changes", command=save_changes).grid(row=len(df.columns), column=0, columnspan=2, pady=10)
        editor.columnconfigure(1, weight=1)
    edit_tree.bind("<Double-1>", open_row_editor)
    refresh_edit_tree()

# Selection Buttons
add_btn = ttk.Button(btn_frame, text="Add", command=open_add_window)
add_btn.pack(side='left', padx=10)

edit_btn = ttk.Button(btn_frame, text="Edit", command=open_edit_window)
edit_btn.pack(side='left', padx=10)

delete_btn = ttk.Button(btn_frame, text="Delete", command=open_delete_window)
delete_btn.pack(side='left', padx=10)

edit_btn.config(state='normal', command=open_edit_window)

###  Run ####
root.mainloop()
