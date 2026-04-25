import os
import datetime
import logging
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
from pandastable import Table

def get_demo_rows():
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

# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

class MagentoFashionApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Magento Fashion Product Generator PRO")
        self.root.geometry("1000x750")
        self.root.minsize(800, 600)
        
        self.selected_file = None
        self.is_processing = False
        self.final_df = None
        self.pt = None

        self.create_ui()
        self.display_table(get_demo_rows(), show_msg=False)

    def create_ui(self):
        # Header
        header_frame = ttk.Frame(self.root, padding=10)
        header_frame.pack(fill="x")
        ttk.Label(header_frame, text="Magento Configurable Product Generator", 
                  font=("Segoe UI", 16, "bold")).pack()
        ttk.Label(header_frame, text="Optimized for 50k+ rows", 
                  font=("Segoe UI", 10)).pack()

        # File Selection Frame
        file_frame = ttk.Frame(self.root, padding=10)
        file_frame.pack(fill="x", padx=10)

        self.btn_select = ttk.Button(file_frame, text="Select Excel File", command=self.select_file, width=20)
        self.btn_select.pack(side="left", padx=10)

        self.lbl_file = ttk.Label(file_frame, text="No file selected", foreground="gray", wraplength=400)
        self.lbl_file.pack(side="left", fill="x", expand=True)

        # Actions Frame
        action_frame = ttk.Frame(self.root, padding=15)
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

        # Log Text Area
        log_frame = ttk.LabelFrame(self.root, text="Processing Log", padding=10)
        log_frame.pack(fill="x", padx=20, pady=5)
        
        self.txt_log = tk.Text(log_frame, height=6, state="disabled", bg="#f5f5f5", font=("Consolas", 9))
        self.txt_log.pack(fill="x")

        # Table Frame
        self.table_frame = tk.Frame(self.root)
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
        
        # Clear log
        self.txt_log.config(state="normal")
        self.txt_log.delete(1.0, tk.END)
        self.txt_log.config(state="disabled")

        self.log("Starting processing thread...")
        
        # Run in thread to keep UI responsive
        thread = threading.Thread(target=self.process_data_task, args=(self.selected_file,))
        thread.daemon = True
        thread.start()

    def process_data_task(self, file_path):
        try:
            self.log("Loading Excel data (this might take a moment)...")
            self.set_progress(10)
            
            # Read sheets, treating all as string to avoid dropping leading zeros
            df_variants = pd.read_excel(file_path, sheet_name=0, dtype=str)
            df_info = pd.read_excel(file_path, sheet_name=1, dtype=str)
            
            self.log(f"Loaded {len(df_variants)} variants and {len(df_info)} product infos.")
            self.set_progress(20)

            # Clean column names
            df_variants.columns = df_variants.columns.str.strip().str.lower()
            df_info.columns = df_info.columns.str.strip().str.lower()

            # Clean string data
            self.log("Cleaning data and normalizing whitespace...")
            for col in df_variants.columns:
                df_variants[col] = df_variants[col].str.strip()
            for col in df_info.columns:
                df_info[col] = df_info[col].str.strip()

            # Ensure price and qty exist in df_variants
            if 'qty' not in df_variants.columns:
                df_variants['qty'] = ""
            if 'price' not in df_variants.columns:
                df_variants['price'] = ""

            self.set_progress(30)
            self.log("Validating data...")

            # Validation 1: Missing Data
            # Needs barcode, color, size
            missing_mask = df_variants['barcode'].isna() | (df_variants['barcode'] == '') | \
                           df_variants['color'].isna() | (df_variants['color'] == '') | \
                           df_variants['size'].isna() | (df_variants['size'] == '')
            
            df_missing = df_variants[missing_mask].copy()
            df_missing['error_reason'] = "Missing barcode, color, or size"

            # Validation 2: Duplicates
            df_valid_variants = df_variants[~missing_mask].copy()
            duplicate_mask = df_valid_variants.duplicated(subset=['barcode', 'color', 'size'], keep=False)
            df_duplicates = df_valid_variants[duplicate_mask].copy()
            df_duplicates['error_reason'] = "Duplicate barcode+color+size combination"

            # Remove duplicates for processing (keep first)
            df_clean_variants = df_valid_variants.drop_duplicates(subset=['barcode', 'color', 'size'], keep='first')

            # Validation 3: Missing Mapping
            info_barcodes = set(df_info['barcode'].dropna().unique())
            unmapped_mask = ~df_clean_variants['barcode'].isin(info_barcodes)
            df_unmapped = df_clean_variants[unmapped_mask].copy()
            df_unmapped['error_reason'] = "Barcode not found in Sheet 2 (Product Info)"

            # Drop unmapped from processing
            df_final_variants = df_clean_variants[~unmapped_mask]
            
            self.set_progress(45)

            # Generate Validation Report
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            output_dir = os.path.dirname(file_path)
            report_path = os.path.join(output_dir, f"Validation_Report_{timestamp}.xlsx")
            
            self.log(f"Exporting Validation Report...")
            with pd.ExcelWriter(report_path, engine='xlsxwriter') as writer:
                df_missing.to_excel(writer, sheet_name="Missing Data", index=False)
                df_duplicates.to_excel(writer, sheet_name="Duplicate Variants", index=False)
                df_unmapped.to_excel(writer, sheet_name="Missing Mapping", index=False)
            
            self.set_progress(55)

            # Process Products
            self.log("Generating simple and configurable products...")
            
            # Efficient Merge
            df_merged = df_final_variants.merge(df_info, on="barcode", how="inner")
            
            # Memory optimization: Convert color and size to categorical
            df_merged['color'] = df_merged['color'].astype('category')
            df_merged['size'] = df_merged['size'].astype('category')

            # Build Simple Products (Vectorized)
            simple_df = df_merged.copy()
            simple_df["sku"] = simple_df["barcode"] + "-" + simple_df["color"].astype(str) + "-" + simple_df["size"].astype(str)
            simple_df["name"] = simple_df["item_no"] + " " + simple_df["color"].astype(str) + " " + simple_df["size"].astype(str)
            simple_df["product_type"] = "simple"
            simple_df["visibility"] = "Not Visible Individually"
            
            self.set_progress(70)

            # Build Configurable Products
            # Fast vectorized variation string generation
            simple_df['variation_item'] = "sku=" + simple_df['sku'] + ",color=" + simple_df['color'].astype(str) + ",size=" + simple_df['size'].astype(str)
            
            # Groupby barcode and join variations
            variations_series = simple_df.groupby('barcode', observed=True)['variation_item'].apply(lambda x: '|'.join(x)).reset_index()
            variations_series.rename(columns={'variation_item': 'configurable_variations'}, inplace=True)
            
            # Create Configurable DataFrame
            config_df = df_info[df_info['barcode'].isin(simple_df['barcode'])].copy()
            config_df['sku'] = config_df['barcode']
            config_df['name'] = config_df['item_no']
            config_df['product_type'] = 'configurable'
            config_df['configurable_attributes'] = 'color,size'
            config_df['visibility'] = 'Catalog, Search'
            
            # Merge the aggregated variations
            config_df = config_df.merge(variations_series, on='barcode', how='left')

            self.set_progress(85)
            self.log("Compiling final output file...")

            # Output columns
            output_cols = [
                "sku", "product_type", "name", "description", 
                "price", "qty", "visibility", 
                "color", "size", 
                "configurable_attributes", "configurable_variations"
            ]

            # Ensure columns exist
            for col in output_cols:
                if col not in simple_df.columns:
                    simple_df[col] = ""
                if col not in config_df.columns:
                    config_df[col] = ""

            # Combine Configurable and Simple
            final_df = pd.concat([config_df[output_cols], simple_df[output_cols]], ignore_index=True)

            # Format text explicitly to avoid scientific notation
            # We enforce string typing for output
            for col in final_df.columns:
                final_df[col] = final_df[col].astype(str).replace('nan', '')

            # Save Final File logic removed here, passed to UI instead
            self.set_progress(100)
            
            # Summary
            self.log("\n================ SUMMARY ================")
            self.log(f"Total Configurable Products: {len(config_df)}")
            self.log(f"Total Simple Products: {len(simple_df)}")
            self.log(f"Invalid Rows Skipped: {len(df_missing) + len(df_unmapped)}")
            self.log(f"Duplicate Variants Skipped: {len(df_duplicates)}")
            self.log("=======================================")
            self.log("SUCCESS: Data processed. Ready for review.")

            # Pass the dataframe back to the main thread safely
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
        
        # Clear existing table if any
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
            # We get the dataframe from the pandastable model in case the user edited it!
            df_to_export = self.pt.model.df.copy()
            
            with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
                df_to_export.to_excel(writer, index=False, sheet_name="Products")
                
                workbook = writer.book
                worksheet = writer.sheets["Products"]
                text_format = workbook.add_format({'num_format': '@'})
                
                # Apply text format to SKU to prevent leading zero dropping
                if "sku" in df_to_export.columns:
                    sku_idx = df_to_export.columns.get_loc("sku")
                    worksheet.set_column(sku_idx, sku_idx, 20, text_format)
                    
            self.log("Export complete.")
            messagebox.showinfo("Export Complete", f"File saved successfully to:\n{output_path}")
        except Exception as e:
            self.log(f"Export error: {str(e)}")
            messagebox.showerror("Export Error", f"Could not save file:\n{str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = MagentoFashionApp(root)
    root.mainloop()
