import os
import barcode
from barcode.writer import ImageWriter
from openpyxl import Workbook

def calculate_check_digit(number: str) -> str:
    """GS1 Mod-10 check digit calculation."""
    digits = [int(d) for d in number]
    weighted_sum = sum((d if (i % 2 == 0) else d * 3) for i, d in enumerate(reversed(digits)))
    return str((10 - (weighted_sum % 10)) % 10)

products = [
    {"name": "35PT Top Loader (pack of 25)", "sku": "TPL-35PT-P25"},
    {"name": "55PT Top Loader (pack of 25)", "sku": "TPL-55PT-P25"},
    {"name": "75PT Top Loader (pack of 25)", "sku": "TPL-75PT-P25"},
    {"name": "100PT Top Loader (pack of 25)", "sku": "TPL-100PT-P25"},
    {"name": "130PT Top Loader (pack of 10)", "sku": "TPL-130PT-P10"},
    {"name": "180PT Top Loader (pack of 10)", "sku": "TPL-180PT-P10"},
    {"name": "260PT Top Loader (pack of 10)", "sku": "TPL-260PT-P10"},
    {"name": "360PT Top Loader (pack of 5)", "sku": "TPL-360PT-P05"},
    {"name": "Penny Sleeves 67.5x94mm (100pcs)", "sku": "SLV-67x94-P100"},
    {"name": "Sleeves 71x95.5mm (100pcs)", "sku": "SLV-71x95-P100"},
    {"name": "Sleeves 74x97mm (100pcs)", "sku": "SLV-74x97-P100"},
    {"name": "Pokemon Perfect Fit 65x90mm (100pcs)", "sku": "SLV-65x90-P100"},
    {"name": "PSA Sleeve (87x179) (100pcs)", "sku": "SLV-87x179-P100"},
    {"name": "Magnetic Case 35pt", "sku": "MAG-35PT"},
    {"name": "Magnetic Case 55pt", "sku": "MAG-55PT"},
    {"name": "Magnetic Case 75pt", "sku": "MAG-75PT"},
    {"name": "Magnetic Case 100pt", "sku": "MAG-100PT"},
    {"name": "Magnetic Case 130pt", "sku": "MAG-130PT"},
    {"name": "Magnetic Case 180pt", "sku": "MAG-180PT"},
    {"name": "Magnetic Case 260pt", "sku": "MAG-260PT"},
    {"name": "Magnetic Case 360pt", "sku": "MAG-360PT"},
    {"name": "Team Bag (86x152)", "sku": "TBG-86x152"},
    {"name": "Team Bag (96x170)", "sku": "TBG-96x170"},
    {"name": "Magnetic Case Vertical Booklet", "sku": "MAG-BOOK-VERT"},
    {"name": "Magnetic Case Horizontal Booklet", "sku": "MAG-BOOK-HORIZ"},
]

company_code = "47296"
start_code = 80000
output_dir = "generated_barcodes"
os.makedirs(output_dir, exist_ok=True)

ean13 = barcode.get_barcode_class('ean13')

# Create Excel file
wb = Workbook()
ws = wb.active
ws.title = "Product SKUs"
ws.append(["Product Name", "Human-Readable SKU", "Barcode Number", "Barcode Image Path"])

for idx, product in enumerate(products):
    product_code = str(start_code + idx)
    core_number = f"29{company_code}{product_code}"
    check_digit = calculate_check_digit(core_number)
    full_barcode = f"{core_number}{check_digit}"

    # Generate barcode image
    barcode_img = ean13(core_number, writer=ImageWriter())
    file_path = os.path.join(output_dir, f"{product_code}")
    barcode_img.save(file_path, options={
        "write_text": True,
        "font_size": 14,
        "text_distance": 6,
        "module_height": 25,
        "quiet_zone": 6
    })

    # Add row to Excel
    ws.append([product["name"], product["sku"], full_barcode, file_path])

    print(f"✅ {product['name']} | SKU: {product['sku']} | Barcode: {full_barcode}")

excel_path = os.path.join(output_dir, "product_skus.xlsx")
wb.save(excel_path)

print("\n✅ Excel file generated:", os.path.abspath(excel_path))
print("✅ All barcodes saved in:", os.path.abspath(output_dir))

