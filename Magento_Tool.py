import os
import re
import datetime
import logging
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
from pandastable import Table

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    messagebox.showerror("Dependency Error", "tkinterdnd2 is not installed. Please install it using 'pip install tkinterdnd2'.")
    exit()

# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# ================= TAB 1: MAGENTO EDITOR DATA ================= #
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

def get_editor_demo_rows():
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


# ================= TAB 2: FASHION GENERATOR DATA ================= #
def get_generator_demo_rows():
    demo_cols = [
        "sku", "product_type", "name", "description", 
        "price", "qty", "visibility", 
        "color", "size", 
        "configurable_attributes", "configurable_variations"
    ]
    demo_data = [
        {
            "sku": "10001",
            "product_type": "configurable",
            "name": "TSHIRT1",
            "description": "Cotton Tee",
            "price": "",
            "qty": "",
            "visibility": "Catalog, Search",
            "color": "",
            "size": "",
            "configurable_attributes": "color,size",
            "configurable_variations": "sku=10001-Red-XL,color=Red,size=XL|sku=10001-Red-L,color=Red,size=L"
        },
        {
            "sku": "10001-Red-XL",
            "product_type": "simple",
            "name": "TSHIRT1 Red XL",
            "description": "",
            "price": "99.99",
            "qty": "15",
            "visibility": "Not Visible Individually",
            "color": "Red",
            "size": "XL",
            "configurable_attributes": "",
            "configurable_variations": ""
        },
        {
            "sku": "10001-Red-L",
            "product_type": "simple",
            "name": "TSHIRT1 Red L",
            "description": "",
            "price": "99.99",
            "qty": "12",
            "visibility": "Not Visible Individually",
            "color": "Red",
            "size": "L",
            "configurable_attributes": "",
            "configurable_variations": ""
        }
    ]
    return pd.DataFrame(demo_data, columns=demo_cols)


# ================= TAB 1: MAGENTO EDITOR UI ================= #
class MagentoEditorTab:
    def __init__(self, parent_frame, root):
        self.frame = parent_frame
        self.root = root  
        
        self.files = []
        self.df_preview = get_editor_demo_rows()
        self.locked_rows = [0, 1]

        self.create_ui()
        self.show_table(self.df_preview)

    def create_ui(self):
        ttk.Label(self.frame, text="Magento ERP Data Editor",
                  font=("Arial", 18, "bold")).pack(pady=5)

        top_frame = ttk.Frame(self.frame)
        top_frame.pack()

        ttk.Label(top_frame, text="Country:").pack(side="left")

        self.country_var = tk.StringVar()
        self.country_box = ttk.Combobox(
            top_frame,
            textvariable=self.country_var,
            values=["qatar", "uae", "oman"],
            state="readonly",
            width=10
        )
        self.country_box.pack(side="left", padx=5)
        self.country_box.set("qatar")

        self.drop_label = tk.Label(
            self.frame,
            text="Drag & Drop Excel Files Here",
            height=4,
            relief="ridge"
        )
        self.drop_label.pack(fill="x", padx=10, pady=5)

        self.drop_label.drop_target_register(DND_FILES)
        self.drop_label.dnd_bind("<<Drop>>", self.drop_files)

        btn = ttk.Frame(self.frame)
        btn.pack(pady=5)

        ttk.Button(btn, text="Select Files", command=self.select_files).pack(side="left", padx=5)
        ttk.Button(btn, text="Process", command=self.process_files).pack(side="left", padx=5)
        ttk.Button(btn, text="Export", command=self.export_file).pack(side="left", padx=5)

        toolbar = ttk.Frame(self.frame)
        toolbar.pack(fill="x", pady=5)

        ttk.Button(toolbar, text="➕ Add Row", command=self.add_row).pack(side="left", padx=5)
        ttk.Button(toolbar, text="🗑 Delete Row", command=self.delete_row).pack(side="left", padx=5)
        ttk.Button(toolbar, text="📋 Duplicate Row", command=self.duplicate_row).pack(side="left", padx=5)
        ttk.Button(toolbar, text="✔ Validate", command=self.validate_data).pack(side="left", padx=5)
        ttk.Button(toolbar, text="🧹 Clear All", command=self.clear_all).pack(side="left", padx=5)

        self.table_frame = tk.Frame(self.frame)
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

    def process_files(self):
        messagebox.showinfo("Not Implemented", "The process_files logic was removed. Please paste your logic here.")

    def prevent_demo_edit(self, event=None):
        try:
            df = self.pt.model.df
            demo_df = get_editor_demo_rows()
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
        
        df = self.enforce_numeric_format(df)

        int_cols = ["qty", "out_of_stock_qty", "is_in_stock", "threshold_qty"]
        for col in int_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)

        if "barcodes" in df.columns:
            df["barcodes"] = df["barcodes"].fillna("").astype(str).str.lstrip("'")
            
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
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
                    worksheet.set_column(price_idx, price_idx, 12, money_format)
                    
                if "qty" in df.columns:
                    qty_idx = df.columns.get_loc("qty")
                    worksheet.set_column(qty_idx, qty_idx, 10, qty_format)
                    
                general_cols = ["out_of_stock_qty", "is_in_stock", "threshold_qty", "category_ids", "weight"]
                for col in general_cols:
                    if col in df.columns:
                        col_idx = df.columns.get_loc(col)
                        worksheet.set_column(col_idx, col_idx, None, general_format)

                if "barcodes" in df.columns:
                    barcode_idx = df.columns.get_loc("barcodes")
                    worksheet.set_column(barcode_idx, barcode_idx, None, text_format)
                    
            messagebox.showinfo("Saved", "File exported successfully")

    def clear_all(self):
        self.files = []
        self.update_file_label()
        self.df_preview = self.enforce_numeric_format(get_editor_demo_rows())
        self.pt.model.df = self.df_preview
        self.pt.redraw()
        messagebox.showinfo("Reset", "Table cleared")


# ================= TAB 2: FASHION GENERATOR UI ================= #
class MagentoGeneratorTab:
    def __init__(self, parent_frame, root):
        self.frame = parent_frame
        self.root = root
        
        self.selected_file = None
        self.is_processing = False
        self.final_df = None
        self.pt = None

        self.create_ui()
        self.display_table(get_generator_demo_rows(), show_msg=False)

    def create_ui(self):
        header_frame = ttk.Frame(self.frame, padding=10)
        header_frame.pack(fill="x")
        ttk.Label(header_frame, text="Fashion Configurable Product Generator", 
                  font=("Segoe UI", 16, "bold")).pack()
        ttk.Label(header_frame, text="Optimized for 50k+ rows", 
                  font=("Segoe UI", 10)).pack()

        file_frame = ttk.Frame(self.frame, padding=10)
        file_frame.pack(fill="x", padx=10)

        self.btn_select = ttk.Button(file_frame, text="Select Excel File", command=self.select_file, width=20)
        self.btn_select.pack(side="left", padx=10)

        self.lbl_file = ttk.Label(file_frame, text="No file selected", foreground="gray", wraplength=400)
        self.lbl_file.pack(side="left", fill="x", expand=True)

        action_frame = ttk.Frame(self.frame, padding=15)
        action_frame.pack(fill="x", padx=10)

        self.btn_generate = ttk.Button(action_frame, text="Process Data", 
                                       command=self.start_processing, state="disabled", width=20)
        self.btn_generate.pack(side="left", padx=5)

        self.btn_export = ttk.Button(action_frame, text="Export Excel", 
                                       command=self.export_file, state="disabled", width=20)
        self.btn_export.pack(side="left", padx=5)

        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(action_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(side="left", fill="x", expand=True, padx=20)

        log_frame = ttk.LabelFrame(self.frame, text="Processing Log", padding=10)
        log_frame.pack(fill="x", padx=20, pady=5)
        
        self.txt_log = tk.Text(log_frame, height=6, state="disabled", bg="#f5f5f5", font=("Consolas", 9))
        self.txt_log.pack(fill="x")

        self.table_frame = tk.Frame(self.frame)
        self.table_frame.pack(fill="both", expand=True, padx=20, pady=10)

    def log(self, message):
        logging.info(message)
        self.txt_log.config(state="normal")
        self.txt_log.insert(tk.END, f"{datetime.datetime.now().strftime('%H:%M:%S')} - {message}\n")
        self.txt_log.see(tk.END)
        self.txt_log.config(state="disabled")
        self.root.update_idletasks()

    def set_progress(self, value):
        self.progress_var.set(value)
        self.root.update_idletasks()

    def select_file(self):
        file_path = filedialog.askopenfilename(
            title="Select Source Excel",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if file_path:
            self.selected_file = file_path
            self.lbl_file.config(text=os.path.basename(file_path), foreground="black")
            self.btn_generate.config(state="normal")
            self.log(f"Selected file: {file_path}")

    def start_processing(self):
        if not self.selected_file or self.is_processing:
            return

        self.is_processing = True
        self.btn_generate.config(state="disabled")
        self.btn_select.config(state="disabled")
        if hasattr(self, 'btn_export'):
            self.btn_export.config(state="disabled")
        self.progress_var.set(0)
        
        self.txt_log.config(state="normal")
        self.txt_log.delete(1.0, tk.END)
        self.txt_log.config(state="disabled")

        self.log("Starting processing thread...")
        
        thread = threading.Thread(target=self.process_data_task, args=(self.selected_file,))
        thread.daemon = True
        thread.start()

    def process_data_task(self, file_path):
        try:
            self.log("Loading Excel data (this might take a moment)...")
            self.set_progress(10)
            
            df_variants = pd.read_excel(file_path, sheet_name=0, dtype=str)
            df_info = pd.read_excel(file_path, sheet_name=1, dtype=str)
            
            self.log(f"Loaded {len(df_variants)} variants and {len(df_info)} product infos.")
            self.set_progress(20)

            df_variants.columns = df_variants.columns.str.strip().str.lower()
            df_info.columns = df_info.columns.str.strip().str.lower()

            self.log("Cleaning data and normalizing whitespace...")
            for col in df_variants.columns:
                df_variants[col] = df_variants[col].str.strip()
            for col in df_info.columns:
                df_info[col] = df_info[col].str.strip()

            if 'qty' not in df_variants.columns:
                df_variants['qty'] = ""
            if 'price' not in df_variants.columns:
                df_variants['price'] = ""

            self.set_progress(30)
            self.log("Validating data...")

            missing_mask = df_variants['barcode'].isna() | (df_variants['barcode'] == '') | \
                           df_variants['color'].isna() | (df_variants['color'] == '') | \
                           df_variants['size'].isna() | (df_variants['size'] == '')
            
            df_missing = df_variants[missing_mask].copy()
            df_missing['error_reason'] = "Missing barcode, color, or size"

            df_valid_variants = df_variants[~missing_mask].copy()
            duplicate_mask = df_valid_variants.duplicated(subset=['barcode', 'color', 'size'], keep=False)
            df_duplicates = df_valid_variants[duplicate_mask].copy()
            df_duplicates['error_reason'] = "Duplicate barcode+color+size combination"

            df_clean_variants = df_valid_variants.drop_duplicates(subset=['barcode', 'color', 'size'], keep='first')

            info_barcodes = set(df_info['barcode'].dropna().unique())
            unmapped_mask = ~df_clean_variants['barcode'].isin(info_barcodes)
            df_unmapped = df_clean_variants[unmapped_mask].copy()
            df_unmapped['error_reason'] = "Barcode not found in Sheet 2 (Product Info)"

            df_final_variants = df_clean_variants[~unmapped_mask]
            
            self.set_progress(45)

            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            output_dir = os.path.dirname(file_path)
            report_path = os.path.join(output_dir, f"Validation_Report_{timestamp}.xlsx")
            
            self.log(f"Exporting Validation Report...")
            with pd.ExcelWriter(report_path, engine='xlsxwriter') as writer:
                df_missing.to_excel(writer, sheet_name="Missing Data", index=False)
                df_duplicates.to_excel(writer, sheet_name="Duplicate Variants", index=False)
                df_unmapped.to_excel(writer, sheet_name="Missing Mapping", index=False)
            
            self.set_progress(55)

            self.log("Generating simple and configurable products...")
            
            df_merged = df_final_variants.merge(df_info, on="barcode", how="inner")
            
            df_merged['color'] = df_merged['color'].astype('category')
            df_merged['size'] = df_merged['size'].astype('category')

            simple_df = df_merged.copy()
            simple_df["sku"] = simple_df["barcode"] + "-" + simple_df["color"].astype(str) + "-" + simple_df["size"].astype(str)
            simple_df["name"] = simple_df["item_no"] + " " + simple_df["color"].astype(str) + " " + simple_df["size"].astype(str)
            simple_df["product_type"] = "simple"
            simple_df["visibility"] = "Not Visible Individually"
            
            self.set_progress(70)

            simple_df['variation_item'] = "sku=" + simple_df['sku'] + ",color=" + simple_df['color'].astype(str) + ",size=" + simple_df['size'].astype(str)
            
            variations_series = simple_df.groupby('barcode', observed=True)['variation_item'].apply(lambda x: '|'.join(x)).reset_index()
            variations_series.rename(columns={'variation_item': 'configurable_variations'}, inplace=True)
            
            config_df = df_info[df_info['barcode'].isin(simple_df['barcode'])].copy()
            config_df['sku'] = config_df['barcode']
            config_df['name'] = config_df['item_no']
            config_df['product_type'] = 'configurable'
            config_df['configurable_attributes'] = 'color,size'
            config_df['visibility'] = 'Catalog, Search'
            
            config_df = config_df.merge(variations_series, on='barcode', how='left')

            self.set_progress(85)
            self.log("Compiling final output file...")

            output_cols = [
                "sku", "product_type", "name", "description", 
                "price", "qty", "visibility", 
                "color", "size", 
                "configurable_attributes", "configurable_variations"
            ]

            for col in output_cols:
                if col not in simple_df.columns:
                    simple_df[col] = ""
                if col not in config_df.columns:
                    config_df[col] = ""

            final_df = pd.concat([config_df[output_cols], simple_df[output_cols]], ignore_index=True)

            for col in final_df.columns:
                final_df[col] = final_df[col].astype(str).replace('nan', '')

            self.set_progress(100)
            
            self.log("\n================ SUMMARY ================")
            self.log(f"Total Configurable Products: {len(config_df)}")
            self.log(f"Total Simple Products: {len(simple_df)}")
            self.log(f"Invalid Rows Skipped: {len(df_missing) + len(df_unmapped)}")
            self.log(f"Duplicate Variants Skipped: {len(df_duplicates)}")
            self.log("=======================================")
            self.log("SUCCESS: Data processed. Ready for review.")

            self.root.after(0, self.display_table, final_df)

        except Exception as e:
            logging.error(f"Error during processing: {str(e)}")
            self.log(f"ERROR: {str(e)}")
            messagebox.showerror("Processing Error", f"An error occurred:\n{str(e)}")
            self.is_processing = False
            self.btn_generate.config(state="normal")
            self.btn_select.config(state="normal")

    def display_table(self, df, show_msg=True):
        self.final_df = df
        
        for w in self.table_frame.winfo_children():
            w.destroy()

        self.pt = Table(
            self.table_frame,
            dataframe=self.final_df,
            showtoolbar=True,
            showstatusbar=True
        )
        self.pt.show()
        
        self.is_processing = False
        self.btn_generate.config(state="normal")
        self.btn_select.config(state="normal")
        
        if show_msg:
            self.btn_export.config(state="normal")
            messagebox.showinfo("Processing Complete", "Data processed successfully!\nReview the table and click 'Export Excel' to save.")
        else:
            if hasattr(self, 'btn_export'):
                self.btn_export.config(state="disabled")

    def export_file(self):
        if self.final_df is None:
            return
            
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = f"Magento_Import_{timestamp}.xlsx"
        
        output_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=default_name,
            title="Save Magento Import File",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        
        if not output_path:
            return
            
        try:
            self.log(f"Exporting final data to {output_path}...")
            df_to_export = self.pt.model.df.copy()
            
            with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
                df_to_export.to_excel(writer, index=False, sheet_name="Products")
                
                workbook = writer.book
                worksheet = writer.sheets["Products"]
                text_format = workbook.add_format({'num_format': '@'})
                
                if "sku" in df_to_export.columns:
                    sku_idx = df_to_export.columns.get_loc("sku")
                    worksheet.set_column(sku_idx, sku_idx, 20, text_format)
                    
            self.log("Export complete.")
            messagebox.showinfo("Export Complete", f"File saved successfully to:\n{output_path}")
        except Exception as e:
            self.log(f"Export error: {str(e)}")
            messagebox.showerror("Export Error", f"Could not save file:\n{str(e)}")

# ================= MAIN APPLICATION ================= #
class MainApplication:
    def __init__(self, root):
        self.root = root
        self.root.title("Magento Master Tool")
        self.root.geometry("1100x800")
        
        # Create Notebook for Tabs
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill='both', expand=True, padx=5, pady=5)
        
        self.tab1 = ttk.Frame(self.notebook)
        self.tab2 = ttk.Frame(self.notebook)
        
        self.notebook.add(self.tab1, text="Magento Editor (Drag & Drop)")
        self.notebook.add(self.tab2, text="Fashion Generator (Advanced)")
        
        # Initialize Tabs
        self.editor_app = MagentoEditorTab(self.tab1, self.root)
        self.generator_app = MagentoGeneratorTab(self.tab2, self.root)

if __name__ == "__main__":
    root = TkinterDnD.Tk()
    app = MainApplication(root)
    root.mainloop()
