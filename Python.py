import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinterdnd2 import DND_FILES, TkinterDnD
from pandastable import Table
import re
import os

# ---------------- CONFIG ---------------- #

magento_columns = [
    "sku", "item_number", "attribute_set_code",
    "product_type", "name", "product_online",
    "tax_class_name", "visibility", "price", "qty",
    "out_of_stock_qty", "is_in_stock", "threshold_qty",
    "delivery_type", "product_websites", "category_ids",
    "vendor_code", "vendor_name",
    "ram", "storage_capacity",
    "size", "carpet_size", "color", "url_key",
    "uom", "weight",
    "uom_erp", "is_returnable", "is_produce",
    "barcodes",
    "configurable_variations",
    "configurable_variation_labels",
    "status"
]

# ---------------- DEMO ROWS ---------------- #

def get_demo_rows():
    demo1 = {c: "" for c in magento_columns}
    demo1.update({
        "sku": "12345",
        "item_number": "12345",
        "attribute_set_code": "Default",
        "product_type": "simple",
        "name": "Sample Product",
        "product_online": 1,
        "tax_class_name": "Taxable Goods",
        "visibility": "Not Visible Individually",
        "price": 100,
        "qty": 10,
        "out_of_stock_qty": 0,
        "is_in_stock": 1,
        "threshold_qty": 1,
        "delivery_type": "Normal",
        "product_websites": "base",
        "category_ids": "2",
        "vendor_code": "VEND-001",
        "vendor_name": "Sample Vendor",
        "ram": "8GB",
        "storage_capacity": "256GB",
        "size": "Medium",
        "carpet_size": "120x80cm",
        "color": "Black",
        "url_key": "sample-product-qatar-12345",
        "uom": "pcs",
        "weight": "1",
        "uom_erp": "pcs",
        "is_returnable": "Yes",
        "is_produce": "No",
        "status": "DEMO"
    })

    demo2 = {c: "" for c in magento_columns}
    demo2.update({
        "sku": "12345",
        "item_number": "12345",
        "attribute_set_code": "Default",
        "product_type": "simple",
        "name": "Sample Product",
        "product_online": 1,
        "tax_class_name": "Taxable Goods",
        "visibility": "Catalog, Search",
        "out_of_stock_qty": 0,
        "is_in_stock": 1,
        "threshold_qty": 1,
        "delivery_type": "Normal",
        "product_websites": "base",
        "category_ids": "2",
        "vendor_code": "VEND-001",
        "vendor_name": "Sample Vendor",
        "url_key": "sample-product-qatar-12345",
        "uom": "pcs",
        "weight": "1",
        "uom_erp": "pcs",
        "is_returnable": "Yes",
        "is_produce": "Yes",
        "barcodes": "12345,12346",
        "configurable_variations": "sku=12345,color=Black|sku=12346,color=White",
        "configurable_variation_labels":
            "ram=Ram,storage_capacity=Storage Capacity,carpet_size=Carpet Size,size=Size,color=Color",
        "status": "DEMO"
    })

    return pd.DataFrame([demo1, demo2])

# ---------------- UTIL ---------------- #

def generate_url_key(name, sku, country):
    if not name or not sku:
        return ""
    url = f"{name}-{country}-{sku}".lower()
    url = re.sub(r'[^\w]+', '-', url)
    url = re.sub(r'-+', '-', url)
    return url.strip('-')

# ---------------- APP ---------------- #

class MagentoApp:

    def __init__(self, root):
        self.root = root
        self.root.title("Magento ERP Tool PRO")
        self.root.geometry("1100x700")

        self.files = []
        self.df_preview = get_demo_rows()
        self.locked_rows = [0, 1]

        self.create_ui()
        self.show_table(self.df_preview)

    def create_ui(self):
        ttk.Label(self.root, text="Magento ERP Tool PRO",
                  font=("Arial", 18, "bold")).pack(pady=5)

        frame = ttk.Frame(self.root)
        frame.pack()

        ttk.Label(frame, text="Country:").pack(side="left")

        self.country_var = tk.StringVar()
        self.country_box = ttk.Combobox(
            frame,
            textvariable=self.country_var,
            values=["qatar", "uae", "oman"],
            state="readonly",
            width=10
        )
        self.country_box.pack(side="left", padx=5)
        self.country_box.set("qatar")

        self.drop_label = tk.Label(
            self.root,
            text="Drag & Drop Excel Files Here",
            height=4,
            relief="ridge"
        )
        self.drop_label.pack(fill="x", padx=10, pady=5)

        self.drop_label.drop_target_register(DND_FILES)
        self.drop_label.dnd_bind("<<Drop>>", self.drop_files)

        btn = ttk.Frame(self.root)
        btn.pack(pady=5)

        ttk.Button(btn, text="Select Files", command=self.select_files).pack(side="left", padx=5)
        ttk.Button(btn, text="Process", command=self.process_files).pack(side="left", padx=5)
        ttk.Button(btn, text="Export", command=self.export_file).pack(side="left", padx=5)

        toolbar = ttk.Frame(self.root)
        toolbar.pack(fill="x", pady=5)

        ttk.Button(toolbar, text="➕ Add Row", command=self.add_row).pack(side="left", padx=5)
        ttk.Button(toolbar, text="🗑 Delete Row", command=self.delete_row).pack(side="left", padx=5)
        ttk.Button(toolbar, text="📋 Duplicate Row", command=self.duplicate_row).pack(side="left", padx=5)
        ttk.Button(toolbar, text="✔ Validate", command=self.validate_data).pack(side="left", padx=5)
        ttk.Button(toolbar, text="🧹 Clear All", command=self.clear_all).pack(side="left", padx=5)

        self.table_frame = tk.Frame(self.root)
        self.table_frame.pack(fill="both", expand=True)

    def update_file_label(self):
        if self.files:
            names = [os.path.basename(f) for f in self.files]
            self.drop_label.config(text="Selected: " + ", ".join(names))
        else:
            self.drop_label.config(text="Drag & Drop Excel Files Here")

    def drop_files(self, event):
        self.files = self.root.tk.splitlist(event.data)
        self.update_file_label()

    def select_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Excel Files", "*.xlsx")])
        if files:
            self.files = files
            self.update_file_label()

    # ---------------- FIXED ---------------- #
    def enforce_numeric_format(self, df):
        if "price" in df.columns:
            df["price"] = pd.to_numeric(df["price"], errors="coerce").fillna(0.0).round(2)

        int_cols = ["qty", "out_of_stock_qty", "is_in_stock", "threshold_qty"]
        for col in int_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int).astype(str)

        return df

    def show_table(self, df):
        for w in self.table_frame.winfo_children():
            w.destroy()

        df = self.enforce_numeric_format(df)

        self.pt = Table(
            self.table_frame,
            dataframe=df,
            showtoolbar=True,
            showstatusbar=True
        )
        self.pt.show()

        self.highlight_blank_columns()
        self.highlight_configurable_rows()

        self.pt.setRowColors(rows=self.locked_rows, clr='lightyellow')
        self.pt.bind("<FocusOut>", self.prevent_demo_edit)

    # ---------------- REST UNCHANGED ---------------- #

    def highlight_blank_columns(self):
        try:
            df = self.pt.model.df
            blank_cols = [
                col for col in df.columns
                if df[col].astype(str).str.strip().replace("nan", "").eq("").all()
            ]
            for col in blank_cols:
                self.pt.setColumnColors(cols=[col], clr="lightcoral")
            self.pt.redraw()
        except:
            pass

    def highlight_configurable_rows(self):
        try:
            df = self.pt.model.df
            config_rows = df[df["product_type"] == "configurable"].index.tolist()
            self.pt.setRowColors(rows=config_rows, clr="lightblue")
            self.pt.redraw()
        except:
            pass

    # (KEEP YOUR FULL process_files() EXACT SAME HERE)
    def process_files(self):
        messagebox.showinfo("Not Implemented", "The process_files logic was removed. Please paste your logic here.")

    def prevent_demo_edit(self, event=None):
        try:
            df = self.pt.model.df
            demo_df = get_demo_rows()
            demo_df = self.enforce_numeric_format(demo_df)
            for i in self.locked_rows:
                for col in df.columns:
                    df.at[i, col] = demo_df.iloc[i][col]
            self.pt.redraw()
        except:
            pass

    def add_row(self):
        df = self.pt.model.df
        df = pd.concat([df, pd.DataFrame([{c: "" for c in df.columns}])], ignore_index=True)
        self.pt.model.df = df
        self.pt.redraw()

    def delete_row(self):
        try:
            r = self.pt.getSelectedRow()
            if r in self.locked_rows:
                messagebox.showwarning("Locked", "Cannot delete demo rows")
                return
            df = self.pt.model.df
            df = df.drop(df.index[r]).reset_index(drop=True)
            self.pt.model.df = df
            self.pt.redraw()
        except:
            messagebox.showwarning("Select row", "Please select a row")

    def duplicate_row(self):
        try:
            r = self.pt.getSelectedRow()
            df = self.pt.model.df
            df = pd.concat([df, pd.DataFrame([df.iloc[r]])], ignore_index=True)
            self.pt.model.df = df
            self.pt.redraw()
        except:
            messagebox.showwarning("Select row", "Select a row")

    def validate_data(self):
        df = self.pt.model.df.iloc[len(self.locked_rows):]
        errors = sum(
            not str(r.get("sku", "")).strip() or not str(r.get("name", "")).strip()
            for _, r in df.iterrows()
        )
        messagebox.showinfo("Validation", f"Errors found: {errors}")

    def export_file(self):
        df = self.pt.model.df.iloc[len(self.locked_rows):].copy()
        
        # Ensure numeric formats before export
        df = self.enforce_numeric_format(df)

        # Re-cast specific columns back to actual integers for proper Excel numeric storage
        int_cols = ["qty", "out_of_stock_qty", "is_in_stock", "threshold_qty"]
        for col in int_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)

        # Remove leading single quote from barcodes to prevent Excel showing it
        if "barcodes" in df.columns:
            df["barcodes"] = df["barcodes"].fillna("").astype(str).str.lstrip("'")
            
        path = filedialog.asksaveasfilename(defaultextension=".xlsx")
        if path:
            with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
                df.to_excel(writer, index=False, sheet_name="Sheet1")
                
                workbook = writer.book
                worksheet = writer.sheets["Sheet1"]
                money_format = workbook.add_format({"num_format": "0.00"})
                qty_format = workbook.add_format({"num_format": "0"})
                general_format = workbook.add_format({"num_format": "General"})
                text_format = workbook.add_format({"num_format": "@"})
                
                if "price" in df.columns:
                    price_idx = df.columns.get_loc("price")
                    # Apply 0.00 number format to the price column
                    worksheet.set_column(price_idx, price_idx, 12, money_format)
                    
                if "qty" in df.columns:
                    qty_idx = df.columns.get_loc("qty")
                    # Apply 0 number format to the qty column
                    worksheet.set_column(qty_idx, qty_idx, 10, qty_format)
                    
                # Apply General format to requested columns
                general_cols = ["out_of_stock_qty", "is_in_stock", "threshold_qty", "category_ids", "weight"]
                for col in general_cols:
                    if col in df.columns:
                        col_idx = df.columns.get_loc(col)
                        worksheet.set_column(col_idx, col_idx, None, general_format)

                # Apply Text format to barcodes
                if "barcodes" in df.columns:
                    barcode_idx = df.columns.get_loc("barcodes")
                    worksheet.set_column(barcode_idx, barcode_idx, None, text_format)
                    
            messagebox.showinfo("Saved", "File exported successfully")

    def clear_all(self):
        self.files = []
        self.update_file_label()
        self.df_preview = self.enforce_numeric_format(get_demo_rows())
        self.pt.model.df = self.df_preview
        self.pt.redraw()
        messagebox.showinfo("Reset", "Table cleared")

# ---------------- RUN ---------------- #

root = TkinterDnD.Tk()
app = MagentoApp(root)
root.mainloop()
