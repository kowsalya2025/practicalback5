import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import pandas as pd
import os

# -----------------------------
# Database setup
# -----------------------------
conn = sqlite3.connect("database.db")
c = conn.cursor()

c.execute('''
CREATE TABLE IF NOT EXISTS suppliers(
    supplier_id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    contact TEXT
)
''')

c.execute('''
CREATE TABLE IF NOT EXISTS products(
    product_id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    supplier_id INTEGER,
    stock INTEGER,
    price REAL,
    FOREIGN KEY(supplier_id) REFERENCES suppliers(supplier_id)
)
''')

c.execute('''
CREATE TABLE IF NOT EXISTS purchase_orders(
    order_id INTEGER PRIMARY KEY AUTOINCREMENT,
    product_id INTEGER,
    quantity INTEGER,
    order_date TEXT,
    FOREIGN KEY(product_id) REFERENCES products(product_id)
)
''')

conn.commit()

# -----------------------------
# Tkinter App
# -----------------------------
class InventoryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Inventory Management System")
        self.root.geometry("950x600")
        self.root.resizable(False, False)

        # Notebook tabs
        self.tabControl = ttk.Notebook(root)
        self.tab_products = ttk.Frame(self.tabControl)
        self.tab_suppliers = ttk.Frame(self.tabControl)
        self.tab_orders = ttk.Frame(self.tabControl)
        self.tabControl.add(self.tab_products, text='Products')
        self.tabControl.add(self.tab_suppliers, text='Suppliers')
        self.tabControl.add(self.tab_orders, text='Purchase Orders')
        self.tabControl.pack(expand=1, fill="both")

        self.create_product_tab()
        self.create_supplier_tab()
        self.create_order_tab()

    # -----------------------------
    # Products Tab
    # -----------------------------
    def create_product_tab(self):
        frame = self.tab_products

        # Treeview for products
        columns = ("ID", "Name", "Supplier", "Stock", "Price")
        self.tree_products = ttk.Treeview(frame, columns=columns, show='headings')
        for col in columns:
            self.tree_products.heading(col, text=col)
            self.tree_products.column(col, width=150)
        self.tree_products.pack(fill=tk.BOTH, expand=True, pady=10)
        self.load_products()

        # Buttons
        btn_frame = tk.Frame(frame)
        btn_frame.pack(pady=5)

        tk.Button(btn_frame, text="Add Product", command=self.add_product).grid(row=0, column=0, padx=5)
        tk.Button(btn_frame, text="Update Product", command=self.update_product).grid(row=0, column=1, padx=5)
        tk.Button(btn_frame, text="Delete Product", command=self.delete_product).grid(row=0, column=2, padx=5)
        tk.Button(btn_frame, text="Export to Excel", command=self.export_products).grid(row=0, column=3, padx=5)

    def load_products(self):
        for row in self.tree_products.get_children():
            self.tree_products.delete(row)
        query = '''
        SELECT p.product_id, p.name, s.name, p.stock, p.price
        FROM products p LEFT JOIN suppliers s ON p.supplier_id = s.supplier_id
        '''
        for row in c.execute(query):
            self.tree_products.insert('', tk.END, values=row)
            if row[3] <= 5:  # Low-stock alert threshold
                messagebox.showwarning("Low Stock Alert", f"Product '{row[1]}' is low in stock ({row[3]} units)")

    def add_product(self):
        self.product_window(mode="add")

    def update_product(self):
        selected = self.tree_products.focus()
        if not selected:
            messagebox.showerror("Error", "Select a product to update")
            return
        values = self.tree_products.item(selected)['values']
        self.product_window(mode="update", product_data=values)

    def delete_product(self):
        selected = self.tree_products.focus()
        if not selected:
            messagebox.showerror("Error", "Select a product to delete")
            return
        values = self.tree_products.item(selected)['values']
        if messagebox.askyesno("Confirm Delete", f"Delete product '{values[1]}'?"):
            c.execute("DELETE FROM products WHERE product_id=?", (values[0],))
            conn.commit()
            self.load_products()

    def export_products(self):
        df = pd.read_sql_query("SELECT * FROM products", conn)
        if not os.path.exists("reports"):
            os.makedirs("reports")
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialdir="reports", filetypes=[("Excel files","*.xlsx")])
        if file_path:
            df.to_excel(file_path, index=False)
            messagebox.showinfo("Exported", f"Products exported to {file_path}")

    def product_window(self, mode="add", product_data=None):
        win = tk.Toplevel()
        win.title("Product")
        win.geometry("350x300")
        tk.Label(win, text="Name").pack(pady=5)
        name_var = tk.StringVar(value=product_data[1] if product_data else "")
        tk.Entry(win, textvariable=name_var).pack(pady=5)
        tk.Label(win, text="Supplier ID").pack(pady=5)
        supplier_var = tk.StringVar(value=product_data[2] if product_data else "")
        tk.Entry(win, textvariable=supplier_var).pack(pady=5)
        tk.Label(win, text="Stock").pack(pady=5)
        stock_var = tk.IntVar(value=product_data[3] if product_data else 0)
        tk.Entry(win, textvariable=stock_var).pack(pady=5)
        tk.Label(win, text="Price").pack(pady=5)
        price_var = tk.DoubleVar(value=product_data[4] if product_data else 0.0)
        tk.Entry(win, textvariable=price_var).pack(pady=5)

        def save():
            name = name_var.get()
            supplier_id = supplier_var.get() or None
            stock = stock_var.get()
            price = price_var.get()
            if mode=="add":
                c.execute("INSERT INTO products(name,supplier_id,stock,price) VALUES(?,?,?,?)", (name,supplier_id,stock,price))
            else:
                c.execute("UPDATE products SET name=?, supplier_id=?, stock=?, price=? WHERE product_id=?", (name,supplier_id,stock,price,product_data[0]))
            conn.commit()
            self.load_products()
            win.destroy()

        tk.Button(win, text="Save", command=save).pack(pady=10)

    # -----------------------------
    # Suppliers Tab
    # -----------------------------
    def create_supplier_tab(self):
        frame = self.tab_suppliers
        columns = ("ID", "Name", "Contact")
        self.tree_suppliers = ttk.Treeview(frame, columns=columns, show='headings')
        for col in columns:
            self.tree_suppliers.heading(col, text=col)
            self.tree_suppliers.column(col, width=200)
        self.tree_suppliers.pack(fill=tk.BOTH, expand=True, pady=10)
        self.load_suppliers()

        btn_frame = tk.Frame(frame)
        btn_frame.pack(pady=5)
        tk.Button(btn_frame, text="Add Supplier", command=self.add_supplier).grid(row=0, column=0, padx=5)
        tk.Button(btn_frame, text="Update Supplier", command=self.update_supplier).grid(row=0, column=1, padx=5)
        tk.Button(btn_frame, text="Delete Supplier", command=self.delete_supplier).grid(row=0, column=2, padx=5)
        tk.Button(btn_frame, text="Export to Excel", command=self.export_suppliers).grid(row=0, column=3, padx=5)

    def load_suppliers(self):
        for row in self.tree_suppliers.get_children():
            self.tree_suppliers.delete(row)
        for row in c.execute("SELECT * FROM suppliers"):
            self.tree_suppliers.insert('', tk.END, values=row)

    def add_supplier(self):
        self.supplier_window(mode="add")

    def update_supplier(self):
        selected = self.tree_suppliers.focus()
        if not selected:
            messagebox.showerror("Error", "Select a supplier to update")
            return
        values = self.tree_suppliers.item(selected)['values']
        self.supplier_window(mode="update", supplier_data=values)

    def delete_supplier(self):
        selected = self.tree_suppliers.focus()
        if not selected:
            messagebox.showerror("Error", "Select a supplier to delete")
            return
        values = self.tree_suppliers.item(selected)['values']
        if messagebox.askyesno("Confirm Delete", f"Delete supplier '{values[1]}'?"):
            c.execute("DELETE FROM suppliers WHERE supplier_id=?", (values[0],))
            conn.commit()
            self.load_suppliers()

    def export_suppliers(self):
        df = pd.read_sql_query("SELECT * FROM suppliers", conn)
        if not os.path.exists("reports"):
            os.makedirs("reports")
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialdir="reports", filetypes=[("Excel files","*.xlsx")])
        if file_path:
            df.to_excel(file_path, index=False)
            messagebox.showinfo("Exported", f"Suppliers exported to {file_path}")

    def supplier_window(self, mode="add", supplier_data=None):
        win = tk.Toplevel()
        win.title("Supplier")
        win.geometry("300x200")
        tk.Label(win, text="Name").pack(pady=5)
        name_var = tk.StringVar(value=supplier_data[1] if supplier_data else "")
        tk.Entry(win, textvariable=name_var).pack(pady=5)
        tk.Label(win, text="Contact").pack(pady=5)
        contact_var = tk.StringVar(value=supplier_data[2] if supplier_data else "")
        tk.Entry(win, textvariable=contact_var).pack(pady=5)

        def save():
            name = name_var.get()
            contact = contact_var.get()
            if mode=="add":
                c.execute("INSERT INTO suppliers(name,contact) VALUES(?,?)", (name,contact))
            else:
                c.execute("UPDATE suppliers SET name=?, contact=? WHERE supplier_id=?", (name,contact,supplier_data[0]))
            conn.commit()
            self.load_suppliers()
            win.destroy()

        tk.Button(win, text="Save", command=save).pack(pady=10)

    # -----------------------------
    # Purchase Orders Tab
    # -----------------------------
    def create_order_tab(self):
        frame = self.tab_orders
        columns = ("Order ID", "Product", "Quantity", "Order Date")
        self.tree_orders = ttk.Treeview(frame, columns=columns, show='headings')
        for col in columns:
            self.tree_orders.heading(col, text=col)
            self.tree_orders.column(col, width=200)
        self.tree_orders.pack(fill=tk.BOTH, expand=True, pady=10)
        self.load_orders()

        btn_frame = tk.Frame(frame)
        btn_frame.pack(pady=5)
        tk.Button(btn_frame, text="Add Order", command=self.add_order).grid(row=0, column=0, padx=5)
        tk.Button(btn_frame, text="Export to Excel", command=self.export_orders).grid(row=0, column=1, padx=5)

    def load_orders(self):
        for row in self.tree_orders.get_children():
            self.tree_orders.delete(row)
        query = '''
        SELECT o.order_id, p.name, o.quantity, o.order_date
        FROM purchase_orders o LEFT JOIN products p ON o.product_id = p.product_id
        '''
        for row in c.execute(query):
            self.tree_orders.insert('', tk.END, values=row)

    def add_order(self):
        win = tk.Toplevel()
        win.title("Purchase Order")
        win.geometry("300x250")
        tk.Label(win, text="Product ID").pack(pady=5)
        product_var = tk.IntVar()
        tk.Entry(win, textvariable=product_var).pack(pady=5)
        tk.Label(win, text="Quantity").pack(pady=5)
        qty_var = tk.IntVar()
        tk.Entry(win, textvariable=qty_var).pack(pady=5)
        tk.Label(win, text="Order Date (YYYY-MM-DD)").pack(pady=5)
        date_var = tk.StringVar()
        tk.Entry(win, textvariable=date_var).pack(pady=5)

        def save():
            product_id = product_var.get()
            quantity = qty_var.get()
            order_date = date_var.get()
            c.execute("INSERT INTO purchase_orders(product_id,quantity,order_date) VALUES(?,?,?)", (product_id,quantity,order_date))
            c.execute("UPDATE products SET stock = stock + ? WHERE product_id=?", (quantity,product_id))
            conn.commit()
            self.load_orders()
            self.load_products()
            win.destroy()

        tk.Button(win, text="Save", command=save).pack(pady=10)

    def export_orders(self):
        df = pd.read_sql_query("SELECT * FROM purchase_orders", conn)
        if not os.path.exists("reports"):
            os.makedirs("reports")
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialdir="reports", filetypes=[("Excel files","*.xlsx")])
        if file_path:
            df.to_excel(file_path, index=False)
            messagebox.showinfo("Exported", f"Orders exported to {file_path}")

# -----------------------------
# Run App
# -----------------------------
if __name__ == "__main__":
    root = tk.Tk()
    app = InventoryApp(root)
    root.mainloop()

