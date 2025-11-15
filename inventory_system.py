import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import pandas as pd

# ---------- Database Setup ----------
conn = sqlite3.connect('inventory.db')
cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS products (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    supplier TEXT NOT NULL,
    quantity INTEGER NOT NULL,
    price REAL NOT NULL
)
""")
conn.commit()

# ---------- Functions ----------
def add_product():
    name = entry_name.get()
    supplier = entry_supplier.get()
    quantity = entry_quantity.get()
    price = entry_price.get()
    
    if not name or not supplier or not quantity or not price:
        messagebox.showwarning("Input Error", "All fields are required!")
        return
    
    try:
        quantity = int(quantity)
        price = float(price)
    except ValueError:
        messagebox.showerror("Input Error", "Quantity must be integer and price must be numeric")
        return
    
    cursor.execute("INSERT INTO products (name, supplier, quantity, price) VALUES (?, ?, ?, ?)",
                   (name, supplier, quantity, price))
    conn.commit()
    messagebox.showinfo("Success", f"Product '{name}' added!")
    clear_entries()
    load_products()

def update_product():
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Selection Error", "Select a product to update")
        return
    
    product_id = tree.item(selected[0])['values'][0]
    name = entry_name.get()
    supplier = entry_supplier.get()
    quantity = entry_quantity.get()
    price = entry_price.get()
    
    try:
        quantity = int(quantity)
        price = float(price)
    except ValueError:
        messagebox.showerror("Input Error", "Quantity must be integer and price must be numeric")
        return
    
    cursor.execute("""
        UPDATE products
        SET name=?, supplier=?, quantity=?, price=?
        WHERE id=?
    """, (name, supplier, quantity, price, product_id))
    conn.commit()
    messagebox.showinfo("Success", "Product updated!")
    clear_entries()
    load_products()

def delete_product():
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Selection Error", "Select a product to delete")
        return
    product_id = tree.item(selected[0])['values'][0]
    cursor.execute("DELETE FROM products WHERE id=?", (product_id,))
    conn.commit()
    messagebox.showinfo("Deleted", "Product deleted!")
    load_products()

def load_products():
    for item in tree.get_children():
        tree.delete(item)
    cursor.execute("SELECT * FROM products")
    for i, row in enumerate(cursor.fetchall()):
        # Add striped row effect
        if i % 2 == 0:
            tree.insert('', tk.END, values=row, tags=('evenrow',))
        else:
            tree.insert('', tk.END, values=row, tags=('oddrow',))
    check_low_stock()

def clear_entries():
    entry_name.delete(0, tk.END)
    entry_supplier.delete(0, tk.END)
    entry_quantity.delete(0, tk.END)
    entry_price.delete(0, tk.END)

def on_tree_select(event):
    selected = tree.selection()
    if selected:
        values = tree.item(selected[0])['values']
        entry_name.delete(0, tk.END)
        entry_name.insert(0, values[1])
        entry_supplier.delete(0, tk.END)
        entry_supplier.insert(0, values[2])
        entry_quantity.delete(0, tk.END)
        entry_quantity.insert(0, values[3])
        entry_price.delete(0, tk.END)
        entry_price.insert(0, values[4])

def check_low_stock():
    low_stock_items = []
    for item in tree.get_children():
        quantity = tree.item(item)['values'][3]
        if quantity < 5:  # threshold for low stock
            low_stock_items.append(tree.item(item)['values'][1])
    if low_stock_items:
        lbl_low_stock.config(text="Low Stock Alert: " + ", ".join(low_stock_items))
    else:
        lbl_low_stock.config(text="")

def export_to_excel():
    cursor.execute("SELECT * FROM products")
    rows = cursor.fetchall()
    if not rows:
        messagebox.showinfo("No Data", "No products to export")
        return
    df = pd.DataFrame(rows, columns=["ID", "Name", "Supplier", "Quantity", "Price"])
    file_path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                             filetypes=[("Excel files", "*.xlsx")])
    if file_path:
        df.to_excel(file_path, index=False)
        messagebox.showinfo("Exported", f"Data exported to {file_path}")

# ---------- GUI ----------
root = tk.Tk()
root.title("Inventory Management System")
root.geometry("900x550")
root.config(bg="#f5f5f5")

# Styles
style = ttk.Style(root)
style.theme_use('clam')
style.configure("Treeview", 
                background="#ffffff",
                foreground="#000000",
                rowheight=25,
                fieldbackground="#ffffff",
                font=('Helvetica', 11))
style.map('Treeview', background=[('selected', '#ffa500')], foreground=[('selected', 'white')])
style.configure("Treeview.Heading", font=('Helvetica', 12, 'bold'), background="#ffa500", foreground="white")

# Striped rows tags
style.configure("evenrow", background="#f2f2f2")
style.configure("oddrow", background="#ffffff")

# Input Frame
frame_input = tk.Frame(root, bg="#f5f5f5")
frame_input.pack(pady=15)

label_font = ('Helvetica', 11, 'bold')
entry_font = ('Helvetica', 11)

tk.Label(frame_input, text="Product Name", bg="#f5f5f5", font=label_font).grid(row=0, column=0, padx=5, pady=5)
entry_name = tk.Entry(frame_input, font=entry_font, bg="#ffffff", relief='solid', bd=1)
entry_name.grid(row=0, column=1, padx=5, pady=5)

tk.Label(frame_input, text="Supplier", bg="#f5f5f5", font=label_font).grid(row=0, column=2, padx=5, pady=5)
entry_supplier = tk.Entry(frame_input, font=entry_font, bg="#ffffff", relief='solid', bd=1)
entry_supplier.grid(row=0, column=3, padx=5, pady=5)

tk.Label(frame_input, text="Quantity", bg="#f5f5f5", font=label_font).grid(row=1, column=0, padx=5, pady=5)
entry_quantity = tk.Entry(frame_input, font=entry_font, bg="#ffffff", relief='solid', bd=1)
entry_quantity.grid(row=1, column=1, padx=5, pady=5)

tk.Label(frame_input, text="Price", bg="#f5f5f5", font=label_font).grid(row=1, column=2, padx=5, pady=5)
entry_price = tk.Entry(frame_input, font=entry_font, bg="#ffffff", relief='solid', bd=1)
entry_price.grid(row=1, column=3, padx=5, pady=5)

# Buttons
frame_buttons = tk.Frame(root, bg="#f5f5f5")
frame_buttons.pack(pady=10)

def on_enter(e):
    e.widget['background'] = '#ffb84d'

def on_leave(e):
    e.widget['background'] = '#ffa500'

btn_style = {'bg': '#ffa500', 'fg': 'white', 'font': ('Helvetica', 11, 'bold'), 'bd': 0, 'width':15, 'activebackground':'#ffb84d'}

btn_add = tk.Button(frame_buttons, text="Add Product", command=add_product, **btn_style)
btn_add.grid(row=0, column=0, padx=5)
btn_add.bind("<Enter>", on_enter)
btn_add.bind("<Leave>", on_leave)

btn_update = tk.Button(frame_buttons, text="Update Product", command=update_product, **btn_style)
btn_update.grid(row=0, column=1, padx=5)
btn_update.bind("<Enter>", on_enter)
btn_update.bind("<Leave>", on_leave)

btn_delete = tk.Button(frame_buttons, text="Delete Product", command=delete_product, **btn_style)
btn_delete.grid(row=0, column=2, padx=5)
btn_delete.bind("<Enter>", on_enter)
btn_delete.bind("<Leave>", on_leave)

btn_export = tk.Button(frame_buttons, text="Export to Excel", command=export_to_excel, **btn_style)
btn_export.grid(row=0, column=3, padx=5)
btn_export.bind("<Enter>", on_enter)
btn_export.bind("<Leave>", on_leave)

# Treeview (Product List)
columns = ("ID", "Name", "Supplier", "Quantity", "Price")
tree = ttk.Treeview(root, columns=columns, show="headings")
for col in columns:
    tree.heading(col, text=col)
    tree.column(col, width=150)
tree.pack(fill=tk.BOTH, expand=True, pady=15, padx=10)
tree.bind("<<TreeviewSelect>>", on_tree_select)

# Low Stock Label
lbl_low_stock = tk.Label(root, text="", fg="red", font=("Helvetica", 12, "bold"), bg="#f5f5f5")
lbl_low_stock.pack(pady=5)

load_products()
root.mainloop()
