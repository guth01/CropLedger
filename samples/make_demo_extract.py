"""Build a harder farmer extract that exercises every matching path.

    python samples/make_demo_extract.py
    python update_catalogue.py --farmer samples/demo_farmer_extract.xlsx --out-dir output/demo
"""
from pathlib import Path

import openpyxl

HEADERS = ["Product name", "Product Category", "Ordered Quantity", "Delivered Qnty", "Unit",
           "Cost Price", "Pack Size", "Count of Pack", "Sale Price", "MRP"]

# name, category, ordered, delivered, unit, cost, pack size, sale, mrp   # what it demonstrates
ROWS = [
    ("Shimla Mirch Peeli", "Vegetables", 2, 2, "kg", 150, 0.25, 58, 60),       # Hindi name + colour -> LLM
    ("Yelow Capsicum", "Vegetables", 1, 1, "kg", 140, 0.5, 120, 130),          # typo, 500 g variant
    ("Spinach Palak", "Leafy Vegetables", 20, 20, "Bundle", 24, 1, 29, 30),    # word order + synonym
    ("Kela Kaccha", "Vegetables", 10, 10, "Piece", 15, 1, 24, 25),             # Hindi, reversed order
    ("Papita", "Fruits", 4, 4, "kg", 40, 1, 55, 55),                           # Hindi name
    ("Tamatar Desi", "Vegetables", 10, 10, "kg", 30, 1, 48, 50),               # Hindi name
    ("Dhaniya Patta", "Leafy Vegetables", 1, 1, "kg", 300, 0.1, 70, 70),       # synonym, 100 g packs
    ("Malabar Spinach", "Leafy Vegetables", 10, 10, "Bundle", 20, 1, 27, 29),  # spelling variant
    ("A2 Cow Milk", "Dairy", 10, 10, "ltr", 90, 1, 120, 120),                  # two near-duplicate listings
    ("Banana", "Fruits", 5, 5, "kg", 40, 0.5, 59, 65),                         # generic: several varieties
    ("Red Capsicum", "Vegetables", 1, 1, "kg", 160, 0.25, 70, 65),             # sale price above MRP
    ("Broccoli", "Vegetables", 2, 2, "kg", 120, 0.25, 60, 60),                 # not in catalogue
    ("Beetroot Ooty", "Vegetables", 1.5, 1.5, "kg", 90, 0.5, 59, 60),          # must not match Kanji drink
]


def main() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Product Orders"
    ws.append(HEADERS)
    for i, (name, cat, ordered, delivered, unit, cost, pack, sale, mrp) in enumerate(ROWS, start=2):
        ws.append([name, cat, ordered, delivered, unit, cost, pack, f"=D{i}/G{i}", sale, mrp])
    out = Path(__file__).with_name("demo_farmer_extract.xlsx")
    wb.save(out)
    print(f"Wrote {out}")


if __name__ == "__main__":
    main()
