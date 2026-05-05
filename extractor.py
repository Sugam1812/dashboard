import re
import os
import hashlib
import pdfplumber
from datetime import datetime


def file_hash(filepath):
    h = hashlib.md5()
    with open(filepath, "rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()


def extract_text_from_pdf(filepath):
    pages_text = []
    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                pages_text.append(text)
    return "\n\n".join(pages_text), len(pages_text)


def parse_date(date_str):
    date_str = date_str.strip().rstrip(".")
    formats = [
        "%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y",
        "%d.%m.%y", "%d/%m/%y", "%d-%m-%y",
        "%Y-%m-%d", "%d %b %Y", "%d %B %Y",
    ]
    for fmt in formats:
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    return None


def determine_financial_year(dt):
    if dt is None:
        return None
    if dt.month >= 4:
        return f"{dt.year}-{dt.year + 1}"
    return f"{dt.year - 1}-{dt.year}"


def extract_po_data(text, filepath):
    data = {
        "po_number": None,
        "order_number": None,
        "document_date": None,
        "month": None,
        "year": None,
        "financial_year": None,
        "supplier_name": None,
        "supplier_address": None,
        "supplier_gstin": None,
        "consignee_name": None,
        "consignee_address": None,
        "consignee_city": None,
        "consignee_state": None,
        "consignee_gstin": None,
        "freight_terms": None,
        "payment_terms": None,
        "delivery_terms": None,
        "business_type": "Supply",
        "items": [],
        "subtotal": 0,
        "gst_amount": 0,
        "total_amount": 0,
        "source_file": os.path.basename(filepath),
        "source_folder": os.path.basename(os.path.dirname(filepath)),
    }

    lines = text.split("\n")

    # --- PO / Order Number ---
    for line in lines:
        m = re.search(r'(?:P\.?O\.?\s*No\.?|Order\s*No\.?)\s*[:\s]*([A-Z0-9/\-]+)', line, re.IGNORECASE)
        if m:
            data["po_number"] = m.group(1).strip()
            data["order_number"] = data["po_number"]
            break

    # --- Date ---
    for line in lines:
        m = re.search(r'Date\s*[:\s]*(\d{1,2}[./\-]\d{1,2}[./\-]\d{2,4})', line, re.IGNORECASE)
        if m:
            dt = parse_date(m.group(1))
            if dt:
                data["document_date"] = dt.strftime("%Y-%m-%d")
                data["month"] = dt.month
                data["year"] = dt.year
                data["financial_year"] = determine_financial_year(dt)
            break

    if not data["document_date"]:
        fname = os.path.basename(filepath)
        m = re.search(r'(\d{2})[./](\d{2})[./](\d{2,4})', fname)
        if m:
            day, month, yr = m.groups()
            if len(yr) == 2:
                yr = "20" + yr
            dt = parse_date(f"{day}.{month}.{yr}")
            if dt:
                data["document_date"] = dt.strftime("%Y-%m-%d")
                data["month"] = dt.month
                data["year"] = dt.year
                data["financial_year"] = determine_financial_year(dt)

    if not data["financial_year"]:
        folder = data["source_folder"]
        if re.match(r'\d{4}-\d{4}', folder):
            data["financial_year"] = folder

    # --- Supplier (M/s.) ---
    supplier_lines = []
    capture = False
    for i, line in enumerate(lines):
        if re.search(r'M/s\.?', line) and not re.search(r'M\.?S\.?\s*ENTERPRISES', line, re.IGNORECASE):
            rest = re.sub(r'^.*M/s\.?\s*', '', line).strip()
            if rest:
                supplier_lines.append(rest)
            capture = True
            continue
        if capture:
            if re.search(r'(GSTIN|Email|S\.?No|Sr\.?No|PARTICULARS|QTY|Description)', line, re.IGNORECASE):
                capture = False
                continue
            if re.search(r'(Consignee|Order\s*No|Date\s*\d|Your Offer)', line, re.IGNORECASE):
                capture = False
                continue
            stripped = line.strip()
            if stripped and len(stripped) > 2:
                supplier_lines.append(stripped)

    if supplier_lines:
        data["supplier_name"] = supplier_lines[0].strip().rstrip(",")
        if len(supplier_lines) > 1:
            data["supplier_address"] = ", ".join(supplier_lines[1:])

    # --- Supplier GSTIN ---
    for line in lines:
        if data["supplier_name"] and "GSTIN" in line.upper():
            if "27ACAPS9522K" not in line:
                m = re.search(r'GSTIN\s*[:\s]*(\d{2}[A-Z0-9]{11,13})', line, re.IGNORECASE)
                if m:
                    data["supplier_gstin"] = m.group(1)
                    break

    # --- Consignee ---
    consignee_lines = []
    capture = False
    for i, line in enumerate(lines):
        if re.search(r'Consignee\s*Address', line, re.IGNORECASE):
            rest = re.sub(r'.*Consignee\s*Address\s*[:\s]*', '', line, flags=re.IGNORECASE).strip()
            if rest:
                consignee_lines.append(rest)
            capture = True
            continue
        if capture:
            if re.search(r'(GSTIN|S\.?No|Sr\.?No|PARTICULARS|QTY|Description|Kind Atten)', line, re.IGNORECASE):
                capture = False
                continue
            stripped = line.strip()
            if stripped and len(stripped) > 2:
                consignee_lines.append(stripped)

    if consignee_lines:
        data["consignee_name"] = consignee_lines[0].strip()
        if len(consignee_lines) > 1:
            data["consignee_address"] = ", ".join(consignee_lines)

    # Consignee GSTIN
    found_consignee_section = False
    for line in lines:
        if re.search(r'Consignee', line, re.IGNORECASE):
            found_consignee_section = True
        if found_consignee_section and "GSTIN" in line.upper() and "27ACAPS9522K" not in line:
            m = re.search(r'GSTIN\s*[:\s]*(\d{2}[A-Z0-9]{11,13})', line, re.IGNORECASE)
            if m:
                val = m.group(1)
                if val != data.get("supplier_gstin"):
                    data["consignee_gstin"] = val
                    break

    # --- Extract State from consignee address ---
    _extract_state(data, consignee_lines, lines)

    # --- Terms ---
    for line in lines:
        if re.search(r'(Freight|F\.?O\.?B)', line, re.IGNORECASE):
            data["freight_terms"] = line.strip()
        if re.search(r'Payment', line, re.IGNORECASE) and not re.search(r'(PARTICULARS|Description)', line, re.IGNORECASE):
            data["payment_terms"] = line.strip()
        if re.search(r'Deliv', line, re.IGNORECASE) and not re.search(r'(PARTICULARS|Description|Unit)', line, re.IGNORECASE):
            data["delivery_terms"] = line.strip()

    # --- Line Items ---
    _extract_items(data, text, lines)

    # --- Totals ---
    _extract_totals(data, lines)

    # --- Business type from filename ---
    fname_lower = os.path.basename(filepath).lower()
    if "application" in fname_lower and "supply" in fname_lower:
        data["business_type"] = "Supply + Application"
    elif "application" in fname_lower:
        data["business_type"] = "Application"
    else:
        data["business_type"] = "Supply"

    return data


INDIAN_STATES = {
    "andhra pradesh": "Andhra Pradesh", "ap": "Andhra Pradesh",
    "arunachal pradesh": "Arunachal Pradesh",
    "assam": "Assam",
    "bihar": "Bihar",
    "chhattisgarh": "Chhattisgarh", "chattisgarh": "Chhattisgarh", "chhatisgarh": "Chhattisgarh",
    "goa": "Goa",
    "gujarat": "Gujarat",
    "haryana": "Haryana",
    "himachal pradesh": "Himachal Pradesh",
    "jharkhand": "Jharkhand", "jh": "Jharkhand",
    "karnataka": "Karnataka",
    "kerala": "Kerala",
    "madhya pradesh": "Madhya Pradesh", "mp": "Madhya Pradesh",
    "maharashtra": "Maharashtra",
    "manipur": "Manipur",
    "meghalaya": "Meghalaya",
    "mizoram": "Mizoram",
    "nagaland": "Nagaland",
    "odisha": "Odisha", "orissa": "Odisha",
    "punjab": "Punjab",
    "rajasthan": "Rajasthan",
    "sikkim": "Sikkim",
    "tamil nadu": "Tamil Nadu", "tamilnadu": "Tamil Nadu",
    "telangana": "Telangana",
    "tripura": "Tripura",
    "uttar pradesh": "Uttar Pradesh", "up": "Uttar Pradesh",
    "uttarakhand": "Uttarakhand",
    "west bengal": "West Bengal",
    "delhi": "Delhi", "new delhi": "Delhi",
}

GSTIN_STATE_CODES = {
    "01": "Jammu & Kashmir", "02": "Himachal Pradesh", "03": "Punjab",
    "04": "Chandigarh", "05": "Uttarakhand", "06": "Haryana",
    "07": "Delhi", "08": "Rajasthan", "09": "Uttar Pradesh",
    "10": "Bihar", "11": "Sikkim", "12": "Arunachal Pradesh",
    "13": "Nagaland", "14": "Manipur", "15": "Mizoram",
    "16": "Tripura", "17": "Meghalaya", "18": "Assam",
    "19": "West Bengal", "20": "Jharkhand", "21": "Odisha",
    "22": "Chhattisgarh", "23": "Madhya Pradesh", "24": "Gujarat",
    "26": "Dadra & Nagar Haveli", "27": "Maharashtra",
    "29": "Karnataka", "30": "Goa", "32": "Kerala",
    "33": "Tamil Nadu", "34": "Puducherry", "36": "Telangana",
    "37": "Andhra Pradesh",
}

CITY_TO_STATE = {
    "nagpur": "Maharashtra", "mumbai": "Maharashtra", "pune": "Maharashtra",
    "gondia": "Maharashtra", "tiroda": "Maharashtra", "tirora": "Maharashtra",
    "chandrapur": "Maharashtra", "bhandara": "Maharashtra", "wardha": "Maharashtra",
    "koradi": "Maharashtra", "khaperkheda": "Maharashtra", "butibori": "Maharashtra",
    "kolkata": "West Bengal", "howrah": "West Bengal", "konnagar": "West Bengal",
    "hoogly": "West Bengal", "durgapur": "West Bengal",
    "raipur": "Chhattisgarh", "bhilai": "Chhattisgarh", "bilaspur": "Chhattisgarh",
    "raigarh": "Chhattisgarh", "tamnar": "Chhattisgarh", "tilda": "Chhattisgarh",
    "janjgir": "Chhattisgarh", "korba": "Chhattisgarh",
    "ramgarh": "Jharkhand", "jamshedpur": "Jharkhand", "bokaro": "Jharkhand",
    "angul": "Odisha", "jharsuguda": "Odisha", "rourkela": "Odisha",
    "bhubaneswar": "Odisha", "kalinganagar": "Odisha",
    "vizag": "Andhra Pradesh", "visakhapatnam": "Andhra Pradesh",
    "hyderabad": "Telangana",
    "ghatampur": "Uttar Pradesh", "kanpur": "Uttar Pradesh",
    "garhwa": "Jharkhand", "rehla": "Jharkhand", "palamu": "Jharkhand",
    "kawai": "Rajasthan", "baran": "Rajasthan",
    "secunderabad": "Telangana",
    "bhopal": "Madhya Pradesh", "indore": "Madhya Pradesh",
    "chennai": "Tamil Nadu",
    "bangalore": "Karnataka", "bengaluru": "Karnataka",
    "ahmedabad": "Gujarat", "surat": "Gujarat",
    "pussore": "Chhattisgarh",
}


def _extract_state(data, consignee_lines, lines):
    full_text = " ".join(consignee_lines).lower() if consignee_lines else ""

    for state_key, state_val in INDIAN_STATES.items():
        if state_key in full_text:
            data["consignee_state"] = state_val
            return

    for city_key, state_val in CITY_TO_STATE.items():
        if city_key in full_text:
            data["consignee_state"] = state_val
            data["consignee_city"] = city_key.title()
            return

    if data.get("consignee_gstin"):
        code = data["consignee_gstin"][:2]
        if code in GSTIN_STATE_CODES:
            data["consignee_state"] = GSTIN_STATE_CODES[code]
            return

    all_text = " ".join(lines).lower()
    for line in lines:
        ll = line.lower()
        if "price" in ll and "ex" in ll:
            for city_key, state_val in CITY_TO_STATE.items():
                if city_key in ll:
                    data["consignee_state"] = state_val
                    data["consignee_city"] = city_key.title()
                    return

    for city_key, state_val in CITY_TO_STATE.items():
        if city_key in all_text:
            data["consignee_state"] = state_val
            data["consignee_city"] = city_key.title()
            return


def _extract_items(data, text, lines):
    items = []

    header_idx = None
    for i, line in enumerate(lines):
        if re.search(r'(S\.?No\.?|Sr\.?No\.?)\s+(PARTICULARS|Description)', line, re.IGNORECASE):
            header_idx = i
            break

    if header_idx is not None:
        for i in range(header_idx + 1, len(lines)):
            line = lines[i].strip()
            if not line:
                continue
            if re.search(r'(GSTIN|TERMS|Amount\s*in\s*Wor|FOR\s*M\s*S|Authorized|Total\s*$|^GST\s|^IGST\s|^TOTAL)', line, re.IGNORECASE):
                break

            m = re.match(
                r'(\d+)\s+(.+?)\s+(\d+[\.,]?\d*)\s+(MT|Ton|Kg\.?|EA|Nos?|Bags?|Set|Pcs?|Ltr|Drum|Rolls?|Mtr|RM|Sqm|Sqft|Pkt|Box)\s+(\d+[\.,]?\d*)\s+(?:MT|Ton|Kg\.?|EA|Nos?|Bags?|Set|Pcs?|Ltr|Drum|Rolls?|Mtr|RM|Sqm|Sqft|Pkt|Box)\s+([\d,]+\.?\d*)',
                line, re.IGNORECASE
            )
            if m:
                items.append({
                    "sr_no": int(m.group(1)),
                    "description": m.group(2).strip(),
                    "quantity": float(m.group(3).replace(",", "")),
                    "unit": m.group(4).strip().upper().rstrip("."),
                    "rate": float(m.group(5).replace(",", "")),
                    "amount": float(m.group(6).replace(",", "")),
                })
                continue

            m2 = re.match(
                r'(\d+)\s+(.+?)\s+(\d+[\.,]?\d*)\s+(MT|Ton|Kg\.?|EA|Nos?|Bags?|Set|Pcs?|Ltr|Drum|Rolls?|Mtr|RM|Sqm|Sqft|Pkt|Box)\s+(\d+[\.,]?\d*)',
                line, re.IGNORECASE
            )
            if m2:
                qty = float(m2.group(3).replace(",", ""))
                rate = float(m2.group(5).replace(",", ""))
                items.append({
                    "sr_no": int(m2.group(1)),
                    "description": m2.group(2).strip(),
                    "quantity": qty,
                    "unit": m2.group(4).strip().upper().rstrip("."),
                    "rate": rate,
                    "amount": qty * rate,
                })
                continue

            amount_at_end = re.search(r'([\d,]+\.\d{2})\s*$', line)
            if amount_at_end and re.match(r'^\d+\s+', line):
                m3 = re.match(r'(\d+)\s+(.+?)\s+([\d,]+\.\d{2})\s*$', line)
                if m3:
                    items.append({
                        "sr_no": int(m3.group(1)),
                        "description": m3.group(2).strip(),
                        "quantity": 0,
                        "unit": "",
                        "rate": 0,
                        "amount": float(m3.group(3).replace(",", "")),
                    })

    if not items:
        for line in lines:
            m = re.match(
                r'(\d+)\s+(.+?)\s+(\d+[\.,]?\d*)\s+(MT|Ton|Kg\.?|EA|Nos?|Bags?|Set|Pcs?|Ltr|Drum|Rolls?|Mtr|RM|Sqm|Sqft|Pkt|Box)\s+(\d+[\.,]?\d*)\s+(?:MT|Ton|Kg\.?|EA|Nos?|Bags?|Set|Pcs?|Ltr|Drum|Rolls?|Mtr|RM|Sqm|Sqft|Pkt|Box)\s+([\d,]+\.?\d*)',
                line.strip(), re.IGNORECASE
            )
            if m:
                items.append({
                    "sr_no": int(m.group(1)),
                    "description": m.group(2).strip(),
                    "quantity": float(m.group(3).replace(",", "")),
                    "unit": m.group(4).strip().upper().rstrip("."),
                    "rate": float(m.group(5).replace(",", "")),
                    "amount": float(m.group(6).replace(",", "")),
                })

    data["items"] = items


def _extract_totals(data, lines):
    for line in lines:
        m = re.search(r'GST\s*(?:EXTRA\s*)?@?\s*\d+%?\s*[:\s]*([\d,]+\.?\d*)', line, re.IGNORECASE)
        if not m:
            m = re.search(r'(?:I?GST|IGST)\s*[:\s]*([\d,]+\.?\d*)', line, re.IGNORECASE)
        if m:
            try:
                val = float(m.group(1).replace(",", ""))
                if val > 0:
                    data["gst_amount"] = val
            except ValueError:
                pass

    for line in reversed(lines):
        m = re.search(r'TOTAL\s*[:\s]*([\d,]+\.?\d+)', line, re.IGNORECASE)
        if m:
            try:
                data["total_amount"] = float(m.group(1).replace(",", ""))
            except ValueError:
                pass
            break

    if data["items"]:
        data["subtotal"] = sum(it.get("amount", 0) for it in data["items"])

    if data["total_amount"] == 0 and data["subtotal"] > 0:
        data["total_amount"] = data["subtotal"]
        if data["gst_amount"] > 0:
            data["total_amount"] += data["gst_amount"]
