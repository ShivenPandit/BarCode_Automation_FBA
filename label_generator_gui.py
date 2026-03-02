"""
Anthrilo FBA Barcode Label Generator
Standalone Desktop Application
Generates FBA barcode labels from Excel/CSV data with fixed specifications:
- Label Size: 5cm x 9.5cm (590 x 1122 pixels at 300 DPI)
- Barcode Source: FNSKU Code
- Output: PDF with all labels
"""

import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import barcode
from barcode.writer import ImageWriter
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
import tempfile
import sys
from datetime import datetime


class LabelGeneratorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Anthrilo FBA Barcode Label Generator")
        self.root.geometry("700x500")
        self.root.configure(bg="#f0f0f0")

        self.excel_path = None
        self.output_dir = None

        # Title
        title_label = tk.Label(
            root,
            text="Anthrilo FBA Label Generator",
            font=("Arial", 18, "bold"),
            bg="#f0f0f0",
            fg="#333"
        )
        title_label.pack(pady=20)

        # Subtitle
        subtitle = tk.Label(
            root,
            text="Generate FBA barcode labels (FNSKU) from Excel/CSV data",
            font=("Arial", 10),
            bg="#f0f0f0",
            fg="#666"
        )
        subtitle.pack(pady=5)

        # Frame for file selection
        file_frame = tk.Frame(root, bg="#f0f0f0")
        file_frame.pack(pady=15, padx=20, fill="x")

        tk.Label(
            file_frame,
            text="Excel/CSV File:",
            font=("Arial", 11),
            bg="#f0f0f0",
            width=15,
            anchor="w"
        ).grid(row=0, column=0, padx=5, pady=8)

        self.file_label = tk.Label(
            file_frame,
            text="No file selected",
            font=("Arial", 10),
            bg="white",
            relief="sunken",
            anchor="w"
        )
        self.file_label.grid(row=0, column=1, padx=5, pady=8, sticky="ew")

        tk.Button(
            file_frame,
            text="Browse",
            command=self.browse_file,
            bg="#4CAF50",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=15
        ).grid(row=0, column=2, padx=5, pady=8)

        file_frame.columnconfigure(1, weight=1)

        # Frame for output directory
        output_frame = tk.Frame(root, bg="#f0f0f0")
        output_frame.pack(pady=15, padx=20, fill="x")

        tk.Label(
            output_frame,
            text="Output Folder:",
            font=("Arial", 11),
            bg="#f0f0f0",
            width=15,
            anchor="w"
        ).grid(row=0, column=0, padx=5, pady=8)

        self.output_label = tk.Label(
            output_frame,
            text="No folder selected",
            font=("Arial", 10),
            bg="white",
            relief="sunken",
            anchor="w"
        )
        self.output_label.grid(row=0, column=1, padx=5, pady=8, sticky="ew")

        tk.Button(
            output_frame,
            text="Browse",
            command=self.browse_output,
            bg="#2196F3",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=15
        ).grid(row=0, column=2, padx=5, pady=8)

        output_frame.columnconfigure(1, weight=1)

        # Progress bar
        self.progress = ttk.Progressbar(
            root,
            orient="horizontal",
            length=400,
            mode="determinate"
        )
        self.progress.pack(pady=20)

        # Status label
        self.status_label = tk.Label(
            root,
            text="Ready",
            font=("Arial", 10),
            bg="#f0f0f0",
            fg="#666"
        )
        self.status_label.pack(pady=5)

        # Generate button
        self.generate_btn = tk.Button(
            root,
            text="Generate Labels",
            command=self.generate_labels,
            bg="#FF9800",
            fg="white",
            font=("Arial", 14, "bold"),
            padx=40,
            pady=12,
            state="disabled"
        )
        self.generate_btn.pack(pady=20)

    def browse_file(self):
        filename = filedialog.askopenfilename(
            title="Select Excel or CSV file",
            filetypes=[
                ("Excel files", "*.xlsx *.xls"),
                ("CSV files", "*.csv"),
                ("All files", "*.*")
            ]
        )
        if filename:
            self.excel_path = filename
            self.file_label.config(text=Path(filename).name)
            self.check_ready()

    def browse_output(self):
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            self.output_dir = folder
            self.output_label.config(text=folder)
            self.check_ready()

    def check_ready(self):
        if self.excel_path and self.output_dir:
            self.generate_btn.config(state="normal")
        else:
            self.generate_btn.config(state="disabled")

    def generate_barcode(self, fnsku_code, label_counter):
        """Generate barcode image from FNSKU Code"""
        try:
            barcode_value = str(fnsku_code).strip()
            if not barcode_value or barcode_value.lower() == 'nan':
                return None

            writer = ImageWriter()
            writer_options = {
                'module_width': 0.40,
                'module_height': 20.0,
                'quiet_zone': 5.0,
                'write_text': False,
                'dpi': 300,
                'foreground': 'black',
            }

            code128 = barcode.get("code128", barcode_value, writer=writer)

            with tempfile.TemporaryDirectory() as tmpdir:
                barcode_path = os.path.join(tmpdir, f"bar_{label_counter}")
                code128.save(barcode_path, options=writer_options)
                barcode_img = Image.open(barcode_path + ".png")
                return barcode_img.copy()

        except Exception as e:
            print(f"Barcode generation failed for FNSKU {fnsku_code}: {e}")
            return None

    def generate_labels(self):
        """Generate FBA labels from Excel/CSV data"""
        try:
            self.generate_btn.config(state="disabled")
            self.status_label.config(text="Loading data...", fg="#2196F3")
            self.root.update()

            # ===== COLUMN MAPPING =====
            column_mapping = {
                # Product Name
                'VENDOR ARTICLE NAME': 'PRODUCT_NAME',
                'VENDOR_ARTICLE_NAME': 'PRODUCT_NAME',
                'PRODUCT NAME': 'PRODUCT_NAME',
                'PRODUCT_NAME': 'PRODUCT_NAME',
                'NAME': 'PRODUCT_NAME',

                # Size
                'SIZE': 'SIZE',
                'SIZES': 'SIZE',

                # Brand
                'BRAND NAME': 'BRAND_NAME',
                'BRAND_NAME': 'BRAND_NAME',
                'BRAND': 'BRAND_NAME',

                # SKU (displayed as Style Code on label)
                'SKU': 'SKU',
                'SKU CODE': 'SKU',
                'SKU_CODE': 'SKU',
                'SKUCODE': 'SKU',
                'STYLE CODE': 'SKU',
                'STYLE_CODE': 'SKU',
                'VENDOR ARTICLE NO': 'SKU',
                'VENDOR_ARTICLE_NO': 'SKU',

                # ASIN
                'ASIN': 'ASIN',
                'ASIN CODE': 'ASIN',
                'ASIN_CODE': 'ASIN',

                # FNSKU (FOR BARCODE GENERATION)
                'FNSKU': 'FNSKU',
                'FNSKU CODE': 'FNSKU',
                'FNSKU_CODE': 'FNSKU',

                # Quantity (number of label copies)
                'QUANTITY': 'QUANTITY',
                'QTY': 'QUANTITY',
                'QUAN': 'QUANTITY',
            }

            # Try to load and parse file
            df = None
            header_row = None

            for skip_rows in range(0, 20):
                try:
                    if self.excel_path.endswith('.csv'):
                        temp_df = pd.read_csv(self.excel_path, skiprows=skip_rows)
                    else:
                        temp_df = pd.read_excel(self.excel_path, skiprows=skip_rows)

                    temp_df.columns = temp_df.columns.astype(str).str.strip().str.upper()
                    found_cols = [col for col in column_mapping.keys() if col in temp_df.columns]

                    if len(set([column_mapping[col] for col in found_cols])) >= 4:
                        df = temp_df
                        header_row = skip_rows
                        break
                except:
                    continue

            if df is None:
                messagebox.showerror(
                    "Error",
                    "Could not find required columns.\n\n"
                    "Required columns:\n"
                    "- Product Name\n"
                    "- Size\n"
                    "- SKU (Style Code)\n"
                    "- ASIN\n"
                    "- FNSKU (for barcode)\n"
                    "- Quantity"
                )
                self.status_label.config(text="Error: Missing columns", fg="#f44336")
                self.generate_btn.config(state="normal")
                return

            df = df.rename(columns=column_mapping)

            required_cols = ['PRODUCT_NAME', 'SIZE', 'SKU', 'ASIN', 'FNSKU']
            missing_cols = [col for col in required_cols if col not in df.columns]

            if missing_cols:
                messagebox.showerror(
                    "Error",
                    f"Missing required columns: {', '.join(missing_cols)}\n\n"
                    "Your file must have these columns:\n"
                    "Product Name, Size, SKU, ASIN, FNSKU, Quantity"
                )
                self.status_label.config(text="Error: Missing columns", fg="#f44336")
                self.generate_btn.config(state="normal")
                return

            self.status_label.config(
                text=f"Found headers at row {header_row + 1}. Processing...",
                fg="#2196F3"
            )
            self.root.update()

            os.makedirs(self.output_dir, exist_ok=True)

            # Get current date for manufacture date
            current_date = datetime.now()
            manufacture_date = f"{current_date.month:02d}/{current_date.year}"

            # Label dimensions (5cm x 9.5cm at 300 DPI)
            LABEL_WIDTH = 590
            LABEL_HEIGHT = 1122
            MARGIN = 28

            total_labels = len(df)
            self.progress["maximum"] = total_labels

            # Load fonts
            try:
                font_header = ImageFont.truetype("arial.ttf", 52)
                font_text = ImageFont.truetype("arial.ttf", 42)
                font_small = ImageFont.truetype("arial.ttf", 32)
            except:
                try:
                    font_header = ImageFont.truetype("C:\\Windows\\Fonts\\arial.ttf", 52)
                    font_text = ImageFont.truetype("C:\\Windows\\Fonts\\arial.ttf", 42)
                    font_small = ImageFont.truetype("C:\\Windows\\Fonts\\arial.ttf", 32)
                except:
                    font_header = ImageFont.load_default()
                    font_text = ImageFont.load_default()
                    font_small = ImageFont.load_default()

            # Helper functions
            def wrap_text(text, font, max_width, draw_obj):
                words = str(text).split()
                lines = []
                current_line = []
                for word in words:
                    test_line = ' '.join(current_line + [word])
                    bbox = draw_obj.textbbox((0, 0), test_line, font=font)
                    width = bbox[2] - bbox[0]
                    if width <= max_width:
                        current_line.append(word)
                    else:
                        if current_line:
                            lines.append(' '.join(current_line))
                        current_line = [word]
                if current_line:
                    lines.append(' '.join(current_line))
                return lines

            def get_safe_value(row, key, default=""):
                val = row.get(key, default)
                return str(val) if pd.notna(val) else default

            # Generate labels
            all_labels = []
            label_counter = 0
            rows_skipped = 0

            for i, row in df.iterrows():
                product_name = get_safe_value(row, 'PRODUCT_NAME', 'N/A')
                size = get_safe_value(row, 'SIZE', 'N/A')
                brand = get_safe_value(row, 'BRAND_NAME', 'ANTHRILO')
                sku = get_safe_value(row, 'SKU', 'N/A')
                asin = get_safe_value(row, 'ASIN', '')
                fnsku = get_safe_value(row, 'FNSKU', '')
                qty_str = get_safe_value(row, 'QUANTITY', '1')

                try:
                    quantity = int(float(qty_str))
                    quantity = max(1, quantity)
                except:
                    quantity = 1

                # CRITICAL: Check for FNSKU
                if not fnsku or fnsku.lower() == 'nan' or fnsku.strip() == '':
                    print(f"Row {i+1}: Skipping - FNSKU is missing")
                    rows_skipped += 1
                    continue

                # Generate labels for each quantity
                for qty_num in range(quantity):
                    label_counter += 1
                    self.status_label.config(
                        text=f"Generating label {label_counter}...",
                        fg="#2196F3"
                    )
                    self.progress["value"] = label_counter
                    self.root.update()

                    # Create label image
                    img = Image.new("RGB", (LABEL_WIDTH, LABEL_HEIGHT), "white")
                    draw = ImageDraw.Draw(img)
                    current_y = MARGIN

                    # ===== SECTION 1: Product Name (CENTER ALIGNED) =====
                    header_lines = wrap_text(
                        product_name, font_header,
                        LABEL_WIDTH - 2 * MARGIN, draw
                    )
                    for line in header_lines:
                        bbox = draw.textbbox((0, 0), line, font=font_header)
                        text_width = bbox[2] - bbox[0]
                        x = (LABEL_WIDTH - text_width) // 2
                        draw.text((x, current_y), line, font=font_header, fill="black")
                        current_y += 54

                    current_y += 8

                    # ===== SECTION 2: Brand, Style Code (SKU), Size =====
                    dynamic_fields = [
                        "Brand : ANTHRILO",
                        f"Style code : {sku}",
                        f"Size : {size}"
                    ]
                    for field in dynamic_fields:
                        draw.text((MARGIN, current_y), field, font=font_text, fill="black")
                        current_y += 50

                    current_y += 8

                    # ===== SECTION 3: Static Info =====
                    static_lines = [
                        f"Month/Year of Manufacture: {manufacture_date}",
                        "Marketed by : Anthrilo Design House",
                        "KH400/414 Rahon Road, Punjab 141007",
                        "customercare@anthrilo.com",
                        "+919888264040"
                    ]
                    for line in static_lines:
                        wrapped_lines = wrap_text(line, font_small, LABEL_WIDTH - 2 * MARGIN, draw)
                        for wrapped_line in wrapped_lines:
                            draw.text((MARGIN, current_y), wrapped_line, font=font_small, fill="black")
                            current_y += 38

                    current_y += 10

                    # ===== SECTION 4: ASIN CODE =====
                    asin_text = f"ASIN CODE - {asin}"
                    bbox = draw.textbbox((0, 0), asin_text, font=font_text)
                    text_width = bbox[2] - bbox[0]
                    asin_x = (LABEL_WIDTH - text_width) // 2
                    draw.text((asin_x, current_y), asin_text, font=font_text, fill="black")
                    current_y += 55

                    # ===== SECTION 5: FNSKU Barcode =====
                    current_y += 15
                    barcode_img = self.generate_barcode(fnsku, label_counter)

                    if barcode_img:
                        bottom_reservation = 78
                        remaining_height = LABEL_HEIGHT - current_y - bottom_reservation

                        if remaining_height > 80:
                            new_height = min(remaining_height, barcode_img.height)
                            scale = new_height / barcode_img.height
                            new_width = int(barcode_img.width * scale * 1.40)

                            max_barcode_width = LABEL_WIDTH - (MARGIN * 2)
                            if new_width > max_barcode_width:
                                scale_down = max_barcode_width / new_width
                                new_width = max_barcode_width
                                new_height = int(new_height * scale_down)

                            barcode_img = barcode_img.resize((new_width, new_height), Image.Resampling.LANCZOS)

                        barcode_x = (LABEL_WIDTH - barcode_img.width) // 2
                        img.paste(barcode_img, (barcode_x, current_y))
                        current_y += barcode_img.height

                        # FNSKU text below barcode
                        current_y += 10
                        fnsku_display = f"{fnsku}"
                        bbox = draw.textbbox((0, 0), fnsku_display, font=font_small)
                        text_width = bbox[2] - bbox[0]
                        text_x = (LABEL_WIDTH - text_width) // 2
                        draw.text((text_x, current_y), fnsku_display, font=font_small, fill="black")

                    all_labels.append(img.copy())

                    if label_counter % 100 == 0:
                        import gc
                        gc.collect()

            # Save to PDF
            if all_labels:
                pdf_path = os.path.join(self.output_dir, "labels.pdf")

                if len(all_labels) > 1000:
                    self.status_label.config(
                        text=f"Saving {len(all_labels)} labels to PDF (this may take a moment)...",
                        fg="#2196F3"
                    )
                    self.root.update()

                all_labels[0].save(
                    pdf_path,
                    save_all=True,
                    append_images=all_labels[1:],
                    resolution=300.0
                )

                msg = f"Successfully generated {label_counter} labels!"
                if rows_skipped > 0:
                    msg += f"\n(Skipped {rows_skipped} rows with missing FNSKU)"
                msg += f"\n\nSaved to: {pdf_path}"

                self.status_label.config(
                    text=f"Success! Generated {label_counter} labels",
                    fg="#4CAF50"
                )
                messagebox.showinfo("Success", msg)
            else:
                messagebox.showerror(
                    "Error",
                    f"No labels generated.\nAll {rows_skipped} rows were skipped due to missing FNSKU."
                )
                self.status_label.config(text="Error: No valid labels", fg="#f44336")

        except Exception as e:
            self.status_label.config(text=f"Error: {str(e)}", fg="#f44336")
            messagebox.showerror("Error", f"An error occurred:\n\n{str(e)}")
            import traceback
            traceback.print_exc()

        finally:
            self.generate_btn.config(state="normal")
            self.progress["value"] = 0


def main():
    root = tk.Tk()
    app = LabelGeneratorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
