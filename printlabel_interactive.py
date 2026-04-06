#!/usr/bin/env python
"""
printlabel_interactive.py (menu-based)

Features:
- Menu UI
- Enter product name OR barcode (numeric)
  - If barcode found: ask for stock count (instead of print count) and log to print_ledger.
    Optionally update DB countInStock for that financial variant.
  - If barcode not found: collect manual product details (one financial variant) and insert product.
- If name entered: regular brand/financial selection and printing flow (only prints for MANAKIRANA).
- Uses product_crud module (expects product_crud.py in same folder).
"""
import sys
import re
import datetime
import argparse
from pymongo import MongoClient
from bson import ObjectId
import pandas as pd


# try importing win32print; if not available, we'll fallback to writing PRN to file
try:
    import win32print
    WIN32_AVAILABLE = True
except Exception:
    WIN32_AVAILABLE = False

# Import your CRUD module
import product_crud

import firebase_admin
from firebase_admin import credentials, storage
import os
import uuid

# Initialize Firebase once
if not firebase_admin._apps:
    cred = credentials.Certificate("mk-firebase-key.json")
    firebase_admin.initialize_app(cred, {
        "storageBucket": "manakirana-988b3.appspot.com"   # your bucket name
    })

bucket = storage.bucket()

# def upload_image_get_url(local_path: str):
#     """
#     Uploads image to Firebase Storage and returns the public download URL.
#     """
#     if not os.path.exists(local_path):
#         print("❌ Image file not found:", local_path)
#         return None
#
#     file_extension = os.path.splitext(local_path)[1]
#     blob_name = f"products/{uuid.uuid4().hex}{file_extension}"
#
#     blob = bucket.blob(blob_name)
#     blob.upload_from_filename(local_path)
#     blob.make_public()
#
#     print(f"✔ Uploaded to Firebase: {blob.public_url}")
#     return blob.public_url
def upload_image_get_url(local_path: str):
    if not os.path.exists(local_path):
        print("File not found:", local_path)
        return None

    file_extension = os.path.splitext(local_path)[1]
    blob_name = f"products/{uuid.uuid4().hex}{file_extension}"

    blob = bucket.blob(blob_name)

    blob.upload_from_filename(local_path)

    # IMPORTANT → makes token-based URL
    blob.make_public()

    print("Uploaded:", blob.public_url)   # includes token
    return blob.public_url



# --- Mongo Setup ---
# Put your Mongo URI here or leave blank to use local default
client = MongoClient("mongodb+srv://venky916:Siddu916Venkatesh@cluster0.cuipacn.mongodb.net/ManaKiranaDB?retryWrites=true&w=majority&appName=Cluster0")  # <-- set your URI
db = client["ManaKiranaDB"]
products_col = db["products"]
print_ledger = db["print_ledger"]

# make product_crud use same collection
product_crud.set_collection(products_col)

# --- Printer Setup ---
PRINTER_NAME = "TE244"  # change to your printer name if needed

def normalize_name(name: str) -> str:
    return re.sub(r"\(.*?\)", "", name).strip().upper()

def generate_label_text(product_name: str,
                        financial: dict,
                        label_for: str,
                        include_label_for: bool = True) -> str:
    # keep a compact PRN generator similar to your previous implementation
    if "(" in product_name:
        product_name = product_name.split("(")[0].strip()

    qty = financial.get("quantity", "N/A")
    units = financial.get("units", "")
    dprice = financial.get("dprice", "N/A")
    barcode = (financial.get("barcode") or [""])[0]

    try:
        qty_val = float(qty)
        if isinstance(units, str) and units.lower().startswith("kg"):
            qty_in_grams = qty_val * 1000
        else:
            qty_in_grams = qty_val
        per_unit_price = round(float(dprice) / qty_in_grams, 2)
    except Exception:
        per_unit_price = "N/A"

    today = datetime.date.today()
    pkd = today.strftime("%d-%m-%Y")
    exp = (today + datetime.timedelta(days=90)).strftime("%d-%m-%Y")

    prn = f"""
SIZE 57.5 mm, 40 mm
DIRECTION 0,0
REFERENCE 0,0
OFFSET 0 mm
SET PEEL OFF
SET CUTTER OFF
SET PARTIAL_CUTTER OFF
SET TEAR ON
CLS

TEXT 350,180,"0",180,10,10,"{product_name[:20]}"
TEXT 400,140,"0",180,12,12,"Rs {dprice}"
TEXT 400,100,"0",180,12,12,"{qty}{units}"

TEXT 200,170,"0",180,6,8,"PerGm Rs: {per_unit_price}"
TEXT 200,140,"0",180,6,8,"PkdDt {pkd}"
TEXT 200,110,"0",180,6,8,"ExpDt {exp}"

BARCODE 350,40,"128",30,0,180,2,2,"{barcode}"

PRINT 1,1
"""
    return prn

def send_to_printer(prn_data: str, packcount: int):
    """Send PRN to TSC / Windows printer packcount times. If win32print missing, save to last_prn.txt"""
    if WIN32_AVAILABLE:
        hPrinter = win32print.OpenPrinter(PRINTER_NAME)
        try:
            hJob = win32print.StartDocPrinter(hPrinter, 1, ("Label Job", None, "RAW"))
            win32print.StartPagePrinter(hPrinter)
            for _ in range(packcount):
                win32print.WritePrinter(hPrinter, prn_data.encode("utf-8"))
            win32print.EndPagePrinter(hPrinter)
            win32print.EndDocPrinter(hPrinter)
        finally:
            win32print.ClosePrinter(hPrinter)
    else:
        # fallback: write to file for testing
        with open("last_prn.txt", "w", encoding="utf-8") as f:
            f.write(prn_data)
        print("WIN32 not available — wrote PRN to last_prn.txt")

def log_print_to_ledger(product_doc: dict,
                        financial: dict,
                        category: str,
                        packcount: int,
                        location_text: str,
                        printed: bool,
                        extra: dict = None):
    """
    Save print or attempted print or stock entry record to MongoDB print_ledger.
    extra: optional dict to store additional metadata (like action type or error).
    """
    entry = {
        "productId": product_doc.get("_id") if product_doc else None,
        "productName": product_doc.get("name", "") if product_doc else "",
        "category": category,
        "brand": financial.get("_brand_name", "") if financial else "",
        "quantity": financial.get("quantity", "") if financial else "",
        "units": financial.get("units", "") if financial else "",
        "dprice": financial.get("dprice", "") if financial else "",
        "barcode": (financial.get("barcode") or [""])[0] if financial else "",
        "packcount": packcount,
        "location": location_text,
        "printed": bool(printed),
        "printedAt": datetime.datetime.now(),
    }
    if extra:
        entry.update(extra)
    print_ledger.insert_one(entry)

def pretty_list_matches(matches):
    for i, doc in enumerate(matches, start=1):
        name = doc.get("name", "")
        cat = doc.get("category", "")
        print(f"{i}. {name}   [{cat}]")

def select_index(prompt: str, max_index: int) -> int:
    while True:
        val = input(prompt).strip()
        if not val:
            print("Please enter a number.")
            continue
        if not val.isdigit():
            print("Enter a valid numeric selection.")
            continue
        idx = int(val)
        if idx < 1 or idx > max_index:
            print(f"Enter a number between 1 and {max_index}.")
            continue
        return idx - 1

# ----- Helper functions for barcode lookup and updates -----
def find_product_by_barcode(barcode: str):
    """
    Returns tuple (product_doc, detail_obj, financial_obj) if found, else (None, None, None)
    """
    prod = products_col.find_one({"details.financials.barcode": barcode})
    if not prod:
        return None, None, None

    # find matching detail and financial
    for d in prod.get("details", []):
        for f in d.get("financials", []):
            if barcode in f.get("barcode", []):
                return prod, d, f
    return prod, None, None

def update_financial_stock_by_ids(detail_id, financial_id, new_stock):
    """
    Update nested financial's countInStock using arrayFilters
    """
    result = products_col.update_one(
        {"_id": {"$exists": True}},  # dummy root — arrayFilters will target proper nested items
        {"$set": {"details.$[d].financials.$[f].countInStock": int(new_stock)}},
        array_filters=[{"d._id": detail_id}, {"f._id": financial_id}]
    )
    return result.modified_count

# ----- Menu flows -----
def handle_barcode_flow(barcode: str):
    prod, detail, fin = find_product_by_barcode(barcode)
    if prod and fin:
        print("\n✅ Barcode found:")
        print(f"Product: {prod.get('name')} | Category: {prod.get('category')}")
        print(f"Brand: {detail.get('brand')}")
        print(f"Variant: {fin.get('quantity')} {fin.get('units')} | DPrice: {fin.get('dprice')} | Stock: {fin.get('countInStock')}")
        # ask for stock count (instead of print count)
        while True:
            sc = input("\nEnter stock count to record for this barcode (integer): ").strip()
            if not sc:
                print("Please enter a number.")
                continue
            try:
                sc_int = int(sc)
                break
            except ValueError:
                print("Enter valid integer.")
        # log to ledger with action stock_count_entry
        extra = {"action": "stock_count_entry", "stockCount": sc_int}
        log_print_to_ledger(prod, {**fin, "_brand_name": detail.get("brand", "")}, prod.get("category", ""), 0, "", False, extra=extra)
        print("✅ Stock count recorded in print_ledger (printed=False).")

        # ask if they want to update DB stock for that financial variant
        upd = input("Update the product's countInStock to this value? (y/N): ").strip().lower()
        if upd == "y":
            # prefer using _id references if present
            detail_id = detail.get("_id")
            fin_id = fin.get("_id")
            if detail_id and fin_id:
                modified = update_financial_stock_by_ids(detail_id, fin_id, sc_int)
                if modified:
                    print("✅ Database updated with new stock value.")
                else:
                    # fallback: update by barcode match
                    res = products_col.update_one(
                        {"details.financials.barcode": barcode},
                        {"$set": {"details.$[].financials.$[f].countInStock": sc_int}},
                        array_filters=[{"f.barcode": barcode}]
                    )
                    if res.modified_count:
                        print("✅ Database updated with new stock value (fallback).")
                    else:
                        print("⚠️ Could not update DB automatically. You can update manually.")
            else:
                # fallback: update by barcode using arrayFilters on f.barcode
                res = products_col.update_one(
                    {"details.financials.barcode": barcode},
                    {"$set": {"details.$[].financials.$[f].countInStock": sc_int}},
                    array_filters=[{"f.barcode": barcode}]
                )
                if res.modified_count:
                    print("✅ Database updated with new stock value (fallback).")
                else:
                    print("⚠️ Could not update DB automatically. You can update manually.")
        return

    # If we get here, barcode not found
    print(f"\n❌ No product found with barcode {barcode}.")
    # Manual insert as per your request (Q1 = manual)
    create_now = input("Do you want to create this product now? (Y/n): ").strip().lower()
    if create_now == "n":
        print("Skipped creation.")
        return

    print("\n--- Enter product details (manual insert) ---")
    name = input("Product name: ").strip()
    slug = input("Slug (short-unique): ").strip() or name.lower().replace(" ", "-")
    category = input("Category: ").strip()
    brand = input("Brand: ").strip()
    # image = input("Image URL (optional): ").strip() or ""

    image_path = input("Enter image file path (or press Enter to skip): ").strip()
    image_url = None

    if image_path:
        image_url = upload_image_get_url(image_path)
    else:
        print("⚠ No image provided.")

    # financial variant (one only as Q2=One)
    while True:
        qty = input("Quantity (e.g., 500, 1): ").strip()
        try:
            float(qty)
            break
        except:
            print("Enter numeric quantity.")
    units = input("Units (e.g., Gms, Kgs, Qty): ").strip() or "Qty"
    while True:
        price = input("Price: ").strip()
        try:
            float(price)
            break
        except:
            print("Enter numeric price.")
    while True:
        dprice = input("Discounted price: ").strip()
        try:
            float(dprice)
            break
        except:
            print("Enter numeric discounted price.")
    stock = input("CountInStock (integer): ").strip()
    try:
        stock_int = int(stock)
    except:
        stock_int = 0
    # use the barcode user already entered
    barcode_val = barcode

    # product_crud.insert_product_cli expects financial_str: qty,units,price,dprice,barcode,countInStock
    financial_str = f"{qty},{units},{price},{dprice},{barcode_val},{stock_int}"
    # call the crud insert
    product_crud.insert_product_cli(name=name, slug=slug, category=category, brand=brand, image=image_url, financial_str=financial_str)
    print("✅ Manual product insertion attempted. You can search to verify.")

def handle_name_flow(name_input: str):
    # search (regex) for name
    regex = re.compile(re.escape(name_input), re.IGNORECASE)
    matches = list(products_col.find({"name": {"$regex": regex}}))
    if not matches:
        print(f"No products found matching '{name_input}'.")
        create = input("Create new product manually? (Y/n): ").strip().lower()
        if create == "n":
            return
        # else delegate to manual insertion (reuse barcode flow by asking for barcode)
        barcode_for_new = input("Enter barcode for the new product: ").strip()
        handle_barcode_flow(barcode_for_new)
        return

    print("\nMatching products:")
    pretty_list_matches(matches)
    prod_idx = select_index(f"\nSelect product (1-{len(matches)}): ", len(matches))
    product_doc = matches[prod_idx]
    product_name = product_doc.get("name", "")
    product_category = product_doc.get("category", "")

    print(f"\nSelected Product: {product_name}")
    print(f"Category: {product_category}")

    details = product_doc.get("details", []) or []
    if not details:
        print("No brand details available for this product.")
        create_brand = input("Add a brand to this product now? (Y/n): ").strip().lower()
        if create_brand != "n":
            product_crud.insert_brand(product_name)
        return

    print("\nAvailable Brands for this product:")
    for i, d in enumerate(details, start=1):
        brand_name = d.get("brand", "") or "<NO BRAND>"
        print(f"{i}. {brand_name}")

    brand_idx = select_index(f"\nSelect brand (1-{len(details)}): ", len(details))
    brand_detail = details[brand_idx]
    brand_name = brand_detail.get("brand", "").upper()

    financials = brand_detail.get("financials", []) or []
    if not financials:
        print("No financial variants for this brand.")
        add_fin = input("Add financial variant now? (Y/n): ").strip().lower()
        if add_fin != "n":
            # call product_crud.insert_financial with product name and brand
            product_crud.insert_financial(product_name, product_category, brand_detail.get("brand", ""))
        return

    print(f"\nAvailable financial variants for brand '{brand_name}':")
    for i, fin in enumerate(financials, start=1):
        qty = fin.get("quantity", "N/A")
        units = fin.get("units", "")
        dprice = fin.get("dprice", "N/A")
        stock = fin.get("countInStock", "N/A")
        print(f"{i}. {qty} {units} | Rs {dprice} | Stock: {stock}")

    fin_idx = select_index(f"\nSelect variant (1-{len(financials)}): ", len(financials))
    selected_fin = financials[fin_idx]
    selected_fin["_brand_name"] = brand_name

    # Ask pack count (for printing)
    while True:
        packcount_in = input("\nEnter pack count to print (default 1): ").strip()
        if not packcount_in:
            packcount = 1
            break
        try:
            packcount = int(packcount_in)
            if packcount < 1:
                print("Pack count must be positive.")
                continue
            break
        except ValueError:
            print("Enter a valid integer for pack count.")

    label_for = input("\nEnter 'Label For' text (optional): ").strip() or ""

    # If brand not MANAKIRANA and only MANAKIRANA allowed → log attempt and exit
    if brand_name != "MANAKIRANA":
        log_print_to_ledger(product_doc, selected_fin, product_category, packcount, label_for, printed=False, extra={"action":"blocked_print_non_manakirana"})
        print(f"\n❌ Printing blocked: brand '{brand_name}' is not allowed to print. Logged attempt in print_ledger.")
        return

    # Generate PRN and send to printer
    prn = generate_label_text(product_name, selected_fin, label_for, include_label_for=True)
    print("\n--- PRN Content Preview ---")
    print(prn)
    confirm = input("Proceed to print? (Y/n): ").strip().lower()
    if confirm == "n":
        print("Printing cancelled.")
        return

    try:
        send_to_printer(prn, packcount)
        log_print_to_ledger(product_doc, selected_fin, product_category, packcount, label_for, printed=True)
        print(f"\n✅ Printed {packcount} label(s) for '{product_name}' ({selected_fin.get('quantity')} {selected_fin.get('units')})")
    except Exception as e:
        # Log failure with error
        log_entry = {
            "productId": product_doc.get("_id"),
            "productName": product_doc.get("name", ""),
            "category": product_category,
            "brand": selected_fin.get("_brand_name", ""),
            "quantity": selected_fin.get("quantity", ""),
            "units": selected_fin.get("units", ""),
            "dprice": selected_fin.get("dprice", ""),
            "barcode": (selected_fin.get("barcode") or [""])[0],
            "packcount": packcount,
            "location": label_for,
            "printed": False,
            "printedAt": datetime.datetime.now(),
            "error": str(e),
            "action": "printer_error"
        }
        print_ledger.insert_one(log_entry)
        print(f"\n❌ Printing failed: {e}. Logged attempt.")

def handle_add_product_image():
    pname = input("Enter product name (partial allowed): ").strip()
    if not pname:
        print("Product name required.")
        return

    regex = re.compile(re.escape(pname), re.IGNORECASE)
    matches = list(products_col.find({"name": {"$regex": regex}}))

    if not matches:
        print("❌ No matching products found.")
        return

    print("\nMatching products:")
    pretty_list_matches(matches)

    pidx = select_index(f"\nSelect product (1-{len(matches)}): ", len(matches))
    product = matches[pidx]

    details = product.get("details", [])
    if not details:
        print("❌ No brands found for this product.")
        return

    print("\nAvailable Brands:")
    for i, d in enumerate(details, start=1):
        brand = d.get("brand", "")
        img_count = len(d.get("images", []))
        print(f"{i}. {brand} (Images: {img_count})")

    bidx = select_index(f"\nSelect brand (1-{len(details)}): ", len(details))
    brand_detail = details[bidx]

    image_path = input("\nEnter image file path to upload: ").strip()
    if not image_path:
        print("Image path required.")
        return

    image_url = upload_image_get_url(image_path)
    if not image_url:
        print("❌ Upload failed.")
        return

    image_doc = {
        "_id": ObjectId(),
        "image": image_url
    }

    result = products_col.update_one(
        {"_id": product["_id"], "details._id": brand_detail["_id"]},
        {"$push": {"details.$.images": image_doc}}
    )

    if result.modified_count:
        print("✅ Image added successfully.")
    else:
        print("⚠️ Image upload succeeded, but DB update failed.")


def handle_bulk_file_print():
    path = input("Enter CSV / Excel file path: ").strip()

    if not os.path.exists(path):
        print("❌ File not found")
        return

    # Load file
    try:
        if path.lower().endswith(".csv"):
            df = pd.read_csv(path)
        elif path.lower().endswith(".xlsx"):
            df = pd.read_excel(path, sheet_name=0)
        else:
            print("❌ Only CSV or XLSX supported")
            return
    except Exception as e:
        print("❌ Failed to read file:", e)
        return

    # ✅ REQUIRED COLUMNS
    required_cols = {
        "Productname", "CategoryName", "BrandName",
        "quantity", "Units", "packcount", "label_for"
    }

    if not required_cols.issubset(df.columns):
        print("❌ Missing required columns")
        print("Required:", required_cols)
        print("Found:", set(df.columns))
        return

    print(f"\n📄 Loaded {len(df)} rows for bulk printing")

    for idx, row in df.iterrows():
        try:
            print(f"\n--- Row {idx + 1} ---")

            pname = str(row["Productname"]).strip()
            category = str(row["CategoryName"]).strip()
            brand = str(row["BrandName"]).strip().upper()
            qty = float(row["quantity"])
            units = str(row["Units"]).strip()
            label_for = str(row.get("label_for", "")).strip()

            # 🔴 PACKCOUNT VALIDATION
            raw_pack = row.get("packcount")

            if raw_pack is None or str(raw_pack).strip() == "" or str(raw_pack).lower() == "nan":
                print("⚠ packcount empty → skipping row")
                continue

            try:
                packcount = int(raw_pack)
                if packcount <= 0:
                    print("⚠ packcount <= 0 → skipping row")
                    continue
            except ValueError:
                print("⚠ invalid packcount → skipping row")
                continue
            # 🔴 END PACKCOUNT VALIDATION

            # 🔍 FIND PRODUCT (NAME + CATEGORY)
            prod = products_col.find_one({
                "name": {"$regex": f"^{re.escape(pname)}$", "$options": "i"},
                "category": {"$regex": f"^{re.escape(category)}$", "$options": "i"}
            })

            if not prod:
                print(f"⚠ Product not found: {pname} ({category})")
                continue

            # 🔍 FIND BRAND
            brand_detail = next(
                (d for d in prod.get("details", [])
                 if d.get("brand", "").upper() == brand),
                None
            )

            if not brand_detail:
                print(f"⚠ Brand not found: {brand}")
                continue

            # 🔍 FIND FINANCIAL VARIANT (QTY + UNITS ONLY)
            fin = next(
                (
                    f for f in brand_detail.get("financials", [])
                    if abs(float(f.get("quantity", 0)) - qty) < 0.001
                       and f.get("units", "").strip().lower().replace(".", "") ==
                       units.strip().lower().replace(".", "")
                ),
                None
            )

            if not fin:
                print(f"⚠ Variant not found: {qty} {units}")
                continue

            fin["_brand_name"] = brand

            # 🚫 BLOCK NON-MANAKIRANA
            if brand != "MANAKIRANA":
                log_print_to_ledger(
                    prod, fin, category,
                    packcount, label_for, False,
                    extra={"action": "blocked_bulk_non_manakirana"}
                )
                print("❌ Skipped (non-MANAKIRANA)")
                continue

            # 🖨 PRINT
            prn = generate_label_text(
                prod.get("name", ""),
                fin,
                label_for,
                include_label_for=True
            )

            send_to_printer(prn, packcount)

            log_print_to_ledger(
                prod, fin, category,
                packcount, label_for, True,
                extra={"action": "bulk_print"}
            )

            print(f"✅ Printed {packcount} labels")

        except Exception as e:
            print(f"❌ Error in row {idx + 1}: {e}")

def handle_wrong_prices():
    print("\n🔍 Checking for wrong prices...")

    pipeline = [
        {"$unwind": "$details"},
        {"$unwind": "$details.financials"},
        {
            "$group": {
                "_id": {
                    "product": "$name",
                    "brand": "$details.brand"
                },
                "variants": {
                    "$push": {
                        "qty": "$details.financials.quantity",
                        "units": "$details.financials.units",
                        "price": "$details.financials.dprice"
                    }
                }
            }
        }
    ]

    results = list(products_col.aggregate(pipeline))

    wrong_data = []

    for item in results:
        variants = item["variants"]

        # find 1kg price
        kg_price = None
        for v in variants:
            if str(v["units"]).lower().startswith("kg") and float(v["qty"]) == 1:
                kg_price = float(v["price"])
                break

        if not kg_price:
            continue

        for v in variants:
            qty = float(v["qty"])
            units = str(v["units"]).lower()

            if units.startswith("kg"):
                expected = (kg_price * qty) + 2
            else:
                expected = (kg_price * (qty / 1000)) + 2

            actual = float(v["price"])

            if abs(expected - actual) > 2:
                wrong_data.append({
                    "Product": item["_id"]["product"],
                    "Brand": item["_id"]["brand"],
                    "Quantity": qty,
                    "Units": units,
                    "Actual Price": actual,
                    "Expected Price": round(expected, 2),
                    "Difference": round(actual - expected, 2)
                })

    if not wrong_data:
        print("✅ No wrong prices found.")
        return

    # 📄 EXPORT TO EXCEL
    df = pd.DataFrame(wrong_data)

    file_name = "wrong_prices_report.xlsx"
    df.to_excel(file_name, index=False)

    print(f"\n❌ Wrong prices found: {len(df)}")
    print(f"📄 Excel file created: {file_name}")

def menu():
    while True:
        print("\n===== PRINT LABEL MENU =====")
        print("1. Enter Product Name / Barcode")
        print("2. Insert New Product (manual)")
        print("3. Add Financial Variant to an existing product")
        print("4. Add Brand to an existing product")
        print("5. Search Product")
        print("6. Bulk Print from File")
        print("7. Add / Update Product Image")
        print("8. Exit")
        print("9. Find Wrong Prices")
        choice = input("Enter your choice: ").strip()

        if choice == "1":
            user_in = input("Enter product name OR barcode: ").strip()
            if not user_in:
                print("No input provided.")
                continue
            # treat purely numeric input as barcode
            if user_in.isdigit():
                handle_barcode_flow(user_in)
            else:
                handle_name_flow(user_in)

        elif choice == "2":
            # manual insertion (re-uses barcode flow to create a new product)
            barcode = input("Enter barcode for new product: ").strip()
            if not barcode:
                print("Barcode required for manual insert.")
                continue
            handle_barcode_flow(barcode)

        elif choice == "3":
            # Add financial variant to existing product via CRUD interactive function
            pname = input("Enter (partial) product name to add financial variant to: ").strip()
            category = input("Enter category (exact): ").strip()
            brand = input("Enter brand (exact): ").strip()
            if not (pname and category and brand):
                print("Provide product name, category and brand.")
                continue
            product_crud.insert_financial(pname, category, brand)

        elif choice == "4":
            pname = input("Enter (partial) product name to add brand to: ").strip()
            if not pname:
                print("Provide product name.")
                continue
            product_crud.insert_brand(pname)

        elif choice == "5":
            q = input("Enter product name (>=3 chars) to search: ").strip()
            if not q or len(q) < 3:
                print("Enter at least 3 characters.")
                continue
            product_crud.select_product(q)


        elif choice == "6":

            handle_bulk_file_print()


        elif choice == "7":

            handle_add_product_image()



        elif choice == "8":

            print("Exiting.")

            break


        elif choice == "9":

            handle_wrong_prices()

            break
    else:
            print("Invalid choice. Try again.")

def main():
    parser = argparse.ArgumentParser(description="Interactive label printing script (menu-based)")
    parser.add_argument("-v", "--version", action="version", version="printlabel_interactive 1.1")
    args = parser.parse_args()
    menu()

if __name__ == "__main__":
    main()
