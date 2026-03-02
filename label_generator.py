"""
Anthrilo FBA Barcode Label Generator - Core Script
Generates FBA barcode labels from Excel/CSV data
Label Size: 5cm x 9.5cm (590 x 1122 pixels at 300 DPI)
Barcode Source: FNSKU Code
"""

import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import barcode
from barcode.writer import ImageWriter
import os
import tempfile
import logging
import sys
from datetime import datetime

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s: %(message)s'
)
logger = logging.getLogger(__name__)


class AnthriloLabelGenerator:
    """Generate FBA barcode labels for Anthrilo Design House"""
    
    # Label dimensions (5cm x 9.5cm at 300 DPI)
    LABEL_WIDTH = 590
    LABEL_HEIGHT = 1122
    MARGIN = 28

    # Column mapping
    COLUMN_MAPPING = {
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

    def __init__(self, excel_path, output_dir="generated_labels"):
        self.excel_path = excel_path
        self.output_dir = output_dir
        os.makedirs(output_dir, exist_ok=True)
        self.fonts = self._load_fonts()
        logger.info(f"Initialized generator with file: {excel_path}")

    def _load_fonts(self):
        fonts = {}
        font_sizes = {
            'header': 52,
            'text': 42,
            'small': 32
        }
        font_paths = [
            "arial.ttf",
            "C:\\Windows\\Fonts\\arial.ttf"
        ]
        for name, size in font_sizes.items():
            fonts[name] = ImageFont.load_default()
            for path in font_paths:
                try:
                    fonts[name] = ImageFont.truetype(path, size)
                    break
                except:
                    continue
        return fonts

    def _get_safe_value(self, row, key, default=""):
        val = row.get(key, default)
        return str(val) if pd.notna(val) else default

    def _wrap_text(self, text, font, max_width, draw_obj):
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

    def _generate_barcode(self, fnsku_code, label_counter):
        """Generate barcode from FNSKU Code"""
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
            logger.error(f"Barcode generation failed for FNSKU {fnsku_code}: {e}")
            return None

    def _load_and_validate_data(self):
        logger.info(f"Loading data from {self.excel_path}...")
        df = None
        header_row = None

        for skip_rows in range(0, 20):
            try:
                if self.excel_path.lower().endswith('.csv'):
                    temp_df = pd.read_csv(self.excel_path, skiprows=skip_rows)
                else:
                    temp_df = pd.read_excel(self.excel_path, skiprows=skip_rows)

                temp_df.columns = temp_df.columns.astype(str).str.strip().str.upper()
                found_cols = [col for col in self.COLUMN_MAPPING.keys() if col in temp_df.columns]

                if len(set([self.COLUMN_MAPPING[col] for col in found_cols])) >= 4:
                    df = temp_df
                    header_row = skip_rows
                    break
            except Exception:
                continue

        if df is None:
            logger.error("Could not find required columns in file")
            return None

        logger.info(f"Found headers at row {header_row + 1}")
        df = df.rename(columns=self.COLUMN_MAPPING)

        required_cols = ['PRODUCT_NAME', 'SIZE', 'SKU', 'ASIN', 'FNSKU']
        missing_cols = [col for col in required_cols if col not in df.columns]

        if missing_cols:
            logger.error(f"Missing required columns: {missing_cols}")
            return None

        logger.info(f"Loaded {len(df)} rows")
        return df

    def generate(self):
        """Generate all FBA labels"""
        df = self._load_and_validate_data()
        if df is None:
            logger.error("Failed to load and validate data")
            return False

        current_date = datetime.now()
        manufacture_date = f"{current_date.month:02d}/{current_date.year}"

        all_labels = []
        label_counter = 0
        rows_skipped = 0

        logger.info("Starting FBA label generation...")

        for i, row in df.iterrows():
            product_name = self._get_safe_value(row, 'PRODUCT_NAME', 'N/A')
            size = self._get_safe_value(row, 'SIZE', 'N/A')
            brand = self._get_safe_value(row, 'BRAND_NAME', 'ANTHRILO')
            sku = self._get_safe_value(row, 'SKU', 'N/A')
            asin = self._get_safe_value(row, 'ASIN', '')
            fnsku = self._get_safe_value(row, 'FNSKU', '')
            qty_str = self._get_safe_value(row, 'QUANTITY', '1')

            try:
                quantity = int(float(qty_str))
                quantity = max(1, quantity)
            except:
                quantity = 1

            if not fnsku or fnsku.lower() == 'nan' or fnsku.strip() == '':
                logger.warning(f"Row {i+1}: Skipping - FNSKU is missing")
                rows_skipped += 1
                continue

            for qty_num in range(quantity):
                label_counter += 1
                img = Image.new("RGB", (self.LABEL_WIDTH, self.LABEL_HEIGHT), "white")
                draw = ImageDraw.Draw(img)
                current_y = self.MARGIN

                # ===== SECTION 1: Product Name (CENTER ALIGNED) =====
                header_lines = self._wrap_text(
                    product_name, self.fonts['header'],
                    self.LABEL_WIDTH - 2 * self.MARGIN, draw
                )
                for line in header_lines:
                    bbox = draw.textbbox((0, 0), line, font=self.fonts['header'])
                    text_width = bbox[2] - bbox[0]
                    x = (self.LABEL_WIDTH - text_width) // 2
                    draw.text((x, current_y), line, font=self.fonts['header'], fill="black")
                    current_y += 54

                current_y += 8

                # ===== SECTION 2: Brand, Style Code (SKU), Size =====
                dynamic_fields = [
                    "Brand : ANTHRILO",
                    f"Style code : {sku}",
                    f"Size : {size}"
                ]
                for field in dynamic_fields:
                    draw.text((self.MARGIN, current_y), field, font=self.fonts['text'], fill="black")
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
                    wrapped = self._wrap_text(line, self.fonts['small'], self.LABEL_WIDTH - 2 * self.MARGIN, draw)
                    for wl in wrapped:
                        draw.text((self.MARGIN, current_y), wl, font=self.fonts['small'], fill="black")
                        current_y += 38

                current_y += 10

                # ===== SECTION 4: ASIN CODE =====
                asin_text = f"ASIN CODE - {asin}"
                bbox = draw.textbbox((0, 0), asin_text, font=self.fonts['text'])
                text_width = bbox[2] - bbox[0]
                asin_x = (self.LABEL_WIDTH - text_width) // 2
                draw.text((asin_x, current_y), asin_text, font=self.fonts['text'], fill="black")
                current_y += 55

                # ===== SECTION 5: FNSKU Barcode =====
                current_y += 15
                barcode_img = self._generate_barcode(fnsku, label_counter)

                if barcode_img:
                    bottom_reservation = 78
                    remaining_height = self.LABEL_HEIGHT - current_y - bottom_reservation

                    if remaining_height > 80:
                        new_height = min(remaining_height, barcode_img.height)
                        scale = new_height / barcode_img.height
                        new_width = int(barcode_img.width * scale * 1.40)

                        max_barcode_width = self.LABEL_WIDTH - (self.MARGIN * 2)
                        if new_width > max_barcode_width:
                            scale_down = max_barcode_width / new_width
                            new_width = max_barcode_width
                            new_height = int(new_height * scale_down)

                        barcode_img = barcode_img.resize((new_width, new_height), Image.Resampling.LANCZOS)

                    barcode_x = (self.LABEL_WIDTH - barcode_img.width) // 2
                    img.paste(barcode_img, (barcode_x, current_y))
                    current_y += barcode_img.height

                    # FNSKU text below barcode
                    current_y += 10
                    bbox = draw.textbbox((0, 0), fnsku, font=self.fonts['small'])
                    text_width = bbox[2] - bbox[0]
                    text_x = (self.LABEL_WIDTH - text_width) // 2
                    draw.text((text_x, current_y), fnsku, font=self.fonts['small'], fill="black")

                all_labels.append(img.copy())
                logger.info(f"Generated label {label_counter}: {product_name[:40]}... (FNSKU: {fnsku})")

                if label_counter % 100 == 0:
                    import gc
                    gc.collect()

        # Save to PDF
        if all_labels:
            pdf_path = os.path.join(self.output_dir, "labels.pdf")

            if len(all_labels) > 1000:
                logger.info(f"Saving {len(all_labels)} labels to PDF...")

            all_labels[0].save(
                pdf_path,
                save_all=True,
                append_images=all_labels[1:],
                resolution=300.0
            )

            logger.info(f"[OK] Successfully generated {label_counter} labels")
            logger.info(f"[OK] Output file: {pdf_path}")

            if rows_skipped > 0:
                logger.warning(f"[WARNING] Skipped {rows_skipped} rows with missing FNSKU")

            return True
        else:
            logger.error(f"No labels generated - all {rows_skipped} rows were skipped")
            return False


def main():
    if len(sys.argv) < 2:
        print("Usage: python label_generator.py <excel_file> [output_dir]")
        print("Example: python label_generator.py data.xlsx ./labels")
        sys.exit(1)

    excel_file = sys.argv[1]
    output_dir = sys.argv[2] if len(sys.argv) > 2 else "generated_labels"

    if not os.path.exists(excel_file):
        logger.error(f"File not found: {excel_file}")
        sys.exit(1)

    generator = AnthriloLabelGenerator(excel_file, output_dir)
    success = generator.generate()
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
