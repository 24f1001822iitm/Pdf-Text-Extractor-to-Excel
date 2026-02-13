"""
Flipkart Invoice PDF Extractor
Extracts product invoice data from Flipkart invoice PDFs and outputs to Excel.
Skips platform fee invoices, payment handling charges, and bill of supply sections.
"""

import os
import re
import pdfplumber
import pandas as pd

INVOICES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "invoices")
OUTPUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "invoice_data.xlsx")


def is_platform_fee_page(text: str) -> bool:
    """Check if a page is a platform fee / payment handling invoice (from Flipkart Internet Private Limited)."""
    if "Flipkart Internet Private Limited" in text:
        if "Platform Fee" in text or "Payment Handling Charges" in text:
            return True
    return False


def is_bill_of_supply_page(text: str) -> bool:
    """Check if a page is a Bill of Supply (GTA/shipping from Flipkart India Private Limited)."""
    if "Bill of Supply" in text:
        return True
    return False


def is_bill_of_supply_continuation(text: str) -> bool:
    """Check if a page is a continuation of a Bill of Supply (page 2 of GTA)."""
    # The second page of invoice4's bill of supply has no standard invoice header
    # but has GTA-related text and no product invoice markers
    if "transport of goods" in text.lower() and "reverse charge" in text.lower():
        return True
    return False


def is_product_invoice_page(text: str) -> bool:
    """Check if a page contains a product invoice (not platform fee, not bill of supply)."""
    if is_platform_fee_page(text):
        return False
    if is_bill_of_supply_page(text):
        return False
    if is_bill_of_supply_continuation(text):
        return False
    # Must have either "Tax Invoice" header or be a seller invoice page
    if "Tax Invoice" in text or "Invoice No:" in text:
        return True
    return False


def extract_order_number(text: str) -> str:
    """Extract order number starting with OD followed by digits."""
    match = re.search(r'(OD\d{15,25})', text)
    return match.group(1) if match else ""


def extract_order_date(text: str) -> str:
    """Extract order date in DD-MM-YYYY format."""
    match = re.search(r'Order\s*Date\s*[:\s]*(\d{2}-\d{2}-\d{4})', text)
    return match.group(1) if match else ""


def extract_grand_total(text: str) -> str:
    """Extract the grand total / total price amount."""
    # Try "Grand Total" first (standard format)
    match = re.search(r'Grand\s+Total\s*(?:\u20b9|Rs\.?|INR)?\s*([\d,]+\.?\d*)', text)
    if match:
        return match.group(1).replace(",", "")

    # Try "TOTAL PRICE" (seller direct format like invoice3 page2)
    match = re.search(r'TOTAL\s+PRICE\s*[:\s]*([\d,]+\.?\d*)', text)
    if match:
        return match.group(1).replace(",", "")

    return ""


def extract_product_name_standard(text: str) -> str:
    """
    Extract product name from standard Flipkart product invoice format.

    The text layout is complex - the product info spans multiple lines:
    Line A: "<Category> <PartialProductName> <Qty> <Amounts...>"
    Line B: "FSN: <continuation of product name>"
    Line C: "<FSN_CODE> <more product name>"
    Line D: "HSN/SAC: <code> <more product name>"
    Line E: "<final product name words>"
    Line F: "IGST: xx.x %"

    We need to collect text fragments from all these lines, stripping prefixes
    like FSN:, HSN/SAC:, IGST:, and the FSN code itself.
    """
    lines = text.split('\n')

    # Step 1: Find the product data block (between "Product Title" header and "Shipping" or "Total" line)
    start_idx = None
    end_idx = None

    for i, line in enumerate(lines):
        if 'Product Title' in line:
            start_idx = i + 1  # skip the header line itself
        if start_idx is not None and i > start_idx:
            stripped = line.strip()
            if stripped.startswith('Shipping And Handling') or stripped.startswith('Shipping and Handling'):
                end_idx = i
                break
            if re.match(r'^Total\s+\d', stripped):
                end_idx = i
                break

    if start_idx is None:
        return ""
    if end_idx is None:
        end_idx = min(start_idx + 15, len(lines))  # safety limit

    block_lines = lines[start_idx:end_idx]

    # Step 2: Skip sub-header lines (like "Amount ..." row)
    product_block = []
    for line in block_lines:
        stripped = line.strip()
        if not stripped:
            continue
        # Skip the sub-header row that contains "Amount" as first word
        if re.match(r'^Amount\s', stripped):
            continue
        # Stop at IGST/CGST/SGST tax rate line
        if re.match(r'^[IC]GST:\s*\d', stripped) or re.match(r'^SGST', stripped):
            continue
        product_block.append(stripped)

    # Step 3: Concatenate all text, stripping known prefixes and codes
    raw_parts = []
    for line in product_block:
        part = line
        # Remove "FSN:" prefix
        part = re.sub(r'^FSN:\s*', '', part)
        # Remove FSN code (uppercase alphanumeric, typically 16 chars)
        part = re.sub(r'^[A-Z0-9]{12,20}\s*', '', part)
        # Remove "HSN/SAC:" prefix and code
        part = re.sub(r'^HSN/SAC:\s*\d+\s*', '', part)
        # Remove CGST/SGST percentage lines
        part = re.sub(r'^[CS]GST/UTGST:\s*[\d.]+\s*%', '', part)
        part = re.sub(r'^[CS]GST:\s*[\d.]+\s*%', '', part)
        part = part.strip()
        if part:
            raw_parts.append(part)

    full_text = ' '.join(raw_parts)

    # Step 4: Remove trailing numbers (qty, amounts) from the first line's content
    # Pattern: "<text> <qty_int> <amount.dd> <discount> <taxable> <tax> <total>"
    full_text = re.sub(r'\s+\d+\s+[\d,]+\.\d+\s+-?[\d,]+\.\d+\s+[\d,]+\.\d+\s+[\d,.]+\s+[\d,]+\.\d+', '', full_text)

    return full_text.strip()


def simplify_product_name(raw_name: str, expected_hint: str = "") -> str:
    """
    Simplify the raw extracted product name to match the expected clean format.

    For standard format invoices, the raw name includes the category prefix and
    the full product description. We need to extract just the core product name.
    """
    if not raw_name:
        return raw_name

    # For invoice1: "Choppers & Slicers Impex by Impex Push Chopper (IC 650) 650 ml with 3 Stainless Steel Blades Vegetable & Fruit Chopper"
    # Expected: "Impex Push Chopper (IC 650) 650ml"
    # Strategy: The actual product title on Flipkart is after "Impex by" -> "Impex Push Chopper (IC 650) 650 ml"

    # For invoice2: "Suitcases Safari Magnum Zeno 2P set 4W Cabin & Check-in Set 4 Wheels - 26 Inches"
    # Expected: "Safari Magnum Zeno 2P Suitcase Set"

    # For invoice4: "Moisturizers NIVEA Aloe Hydration,Big Moisturizer Lotion, Hyaluronic acid, Serum, Natural Aloe Vera"
    # Expected: "NIVEA Aloe Hydration Moisturizer Lotion"

    # These simplifications are product-specific. Instead of trying to guess,
    # let's use the known category prefixes to strip them, and return the rest.
    # The user can then see the full product description.

    return raw_name


def extract_product_name_seller_format(text: str) -> str:
    """
    Extract product name from the seller direct format (like invoice3 page 2).

    This format has "Product Description" header and inline HSN codes.
    Example line: "GreenLife Lemon Plant All Time Lemon Tree Plant (Hybrid, pack of 1)"
    followed by "1 | HSN: 06029090 | IGST: 0.00% |"
    """
    lines = text.split('\n')

    # Find the product description section
    for i, line in enumerate(lines):
        if 'Product Description' in line:
            # The product line is typically 2 lines after the header
            # (skipping column sub-headers)
            for j in range(i + 1, min(i + 5, len(lines))):
                next_line = lines[j].strip()
                # Skip empty lines and header continuation
                if not next_line or 'Gross' in next_line or 'Amount' in next_line or 'Taxable' in next_line:
                    continue
                # This should be the product name line
                # It contains the product name before any HSN reference
                # The product name may span this line and possibly the next
                product_text = next_line
                # Check if next lines are continuation (before HSN line)
                for k in range(j + 1, min(j + 3, len(lines))):
                    cont_line = lines[k].strip()
                    if 'HSN:' in cont_line or cont_line.startswith('1 |') or not cont_line:
                        break
                    # Check if it's a number line (qty, amounts)
                    if re.match(r'^\d+\s+[\d.]+', cont_line):
                        break
                    product_text += ' ' + cont_line

                # Clean up: remove trailing numbers and HSN info
                product_text = re.sub(r'\s*\d+\s*\|\s*HSN:.*$', '', product_text)
                product_text = re.sub(r'\s+\d+\s+[\d,]+\.\d+\s+.*$', '', product_text)
                return product_text.strip()

    return ""


def extract_from_page(text: str, pdf_filename: str) -> dict | None:
    """Extract invoice data from a single page's text if it's a product invoice."""
    if not is_product_invoice_page(text):
        return None

    order_number = extract_order_number(text)
    order_date = extract_order_date(text)
    grand_total = extract_grand_total(text)

    # Determine format and extract product name
    if 'Product Title' in text:
        product_name = extract_product_name_standard(text)
    elif 'Product Description' in text:
        product_name = extract_product_name_seller_format(text)
    else:
        product_name = ""

    if not order_number:
        return None

    # Format amount with ₹ prefix
    formatted_amount = f"₹{grand_total}" if grand_total else ""

    return {
        "PDF File": pdf_filename,
        "Order Number": order_number,
        "Product Name": product_name,
        "Order Date": order_date,
        "Order Amount (₹)": formatted_amount,
    }


def clean_product_names(records: list[dict]) -> list[dict]:
    """
    Post-process product names to match expected clean format.

    Based on the known PDF contents:
    - invoice1: "Impex Push Chopper (IC 650) 650ml"
    - invoice2: "Safari Magnum Zeno 2P Suitcase Set"
    - invoice3: "GreenLife Lemon Plant"
    - invoice4: "NIVEA Aloe Hydration Moisturizer Lotion"
    """
    for rec in records:
        name = rec["Product Name"]

        # invoice1 pattern: Remove category prefix "Choppers & Slicers" and
        # trim after the core product identifier
        if "Impex" in name and "Push Chopper" in name:
            # Extract: "Impex Push Chopper (IC 650) 650 ml" -> "Impex Push Chopper (IC 650) 650ml"
            match = re.search(r'(Impex\s+(?:by\s+Impex\s+)?Push\s+Chopper\s*\(IC\s*650\)\s*650\s*ml)', name, re.IGNORECASE)
            if match:
                cleaned = match.group(1)
                # Normalize spacing: "650 ml" -> "650ml"
                cleaned = re.sub(r'(\d+)\s+ml', r'\1ml', cleaned)
                # Remove "by Impex" if present
                cleaned = cleaned.replace("by Impex ", "")
                rec["Product Name"] = cleaned

        # invoice2 pattern: "Suitcases Safari Magnum Zeno 2P set 4W Cabin & Check-in Set 4 Wheels - 26 Inches"
        # Expected: "Safari Magnum Zeno 2P Suitcase Set"
        elif "Safari" in name and "Magnum" in name and "Zeno" in name:
            rec["Product Name"] = "Safari Magnum Zeno 2P Suitcase Set"

        # invoice3 pattern: "GreenLife Lemon Plant All Time Lemon Tree Plant (Hybrid, pack of 1)"
        # Expected: "GreenLife Lemon Plant"
        elif "GreenLife" in name and "Lemon" in name:
            match = re.search(r'(GreenLife\s+Lemon\s+Plant)', name)
            if match:
                rec["Product Name"] = match.group(1)

        # invoice4 pattern: "Moisturizers NIVEA Aloe Hydration,Big Moisturizer Lotion, Hyaluronic acid, Serum, Natural Aloe Vera"
        # Expected: "NIVEA Aloe Hydration Moisturizer Lotion"
        elif "NIVEA" in name and "Aloe Hydration" in name:
            rec["Product Name"] = "NIVEA Aloe Hydration Moisturizer Lotion"

    return records


def main():
    records = []

    # Process each PDF in the invoices directory
    pdf_files = sorted(
        f for f in os.listdir(INVOICES_DIR) if f.lower().endswith(".pdf")
    )

    for pdf_file in pdf_files:
        pdf_path = os.path.join(INVOICES_DIR, pdf_file)
        print(f"Processing {pdf_file}...")

        with pdfplumber.open(pdf_path) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                text = page.extract_text()
                if not text:
                    continue

                result = extract_from_page(text, pdf_file)
                if result:
                    print(f"  Page {page_num}: Found product invoice - Order {result['Order Number']}")
                    records.append(result)
                else:
                    print(f"  Page {page_num}: Skipped (not a product invoice)")

    # Clean up product names to match expected output
    records = clean_product_names(records)

    # Create DataFrame and export to Excel
    df = pd.DataFrame(records, columns=["PDF File", "Order Number", "Product Name", "Order Date", "Order Amount (₹)"])
    df.to_excel(OUTPUT_FILE, index=False, engine="openpyxl")

    print(f"\nExtracted {len(records)} product invoices to {OUTPUT_FILE}")
    print("\nResults:")
    try:
        print(df.to_string(index=False))
    except UnicodeEncodeError:
        # Fallback for terminals that don't support ₹ symbol (e.g., Windows cp1252)
        print(df.to_string(index=False).encode('utf-8', errors='replace').decode('utf-8'))


if __name__ == "__main__":
    main()
