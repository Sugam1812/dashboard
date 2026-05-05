"""
Post-processing fix: clean consignee names, fix states, fix supplier names.
The PDF two-column layout causes supplier address to bleed into consignee names.
"""
import sqlite3
import re
import os
import pdfplumber

DB_PATH = os.path.join(os.path.dirname(__file__), "ms_enterprises.db")

# Patterns to strip from consignee_name (supplier address bleed)
STRIP_PREFIXES = [
    r"Distt-?\s*Ramgarh,?\s*Jharkhand-?\s*829117\s*",
    r"Industrial\s*Area\s*Ramgarh.*?829117\s*",
    r"P\.?O\.?-?\s*Marar\s*",
    r"GSTIN\s*:\s*\d{2}[A-Z0-9]+\s*",
    r"Email:.*?\s+",
    r"M-\d+.*?\s+",
]

# Consignee name to actual company + state mapping (from PO filenames & content)
CONSIGNEE_MAP = {
    "adani power maharashtra": ("Adani Power Maharashtra Ltd (Tiroda)", "Maharashtra"),
    "adani power rajasthan": ("Adani Power Rajasthan Ltd (Kawai)", "Rajasthan"),
    "adani power tiroda": ("Adani Power Maharashtra Ltd (Tiroda)", "Maharashtra"),
    "adani power ltd": ("Adani Power Ltd", None),
    "adani power td": ("Adani Power Ltd (Raigarh)", "Chhattisgarh"),
    "raipur energen": ("Raipur Energen Ltd (Tilda)", "Chhattisgarh"),
    "mahan energy": ("Mahan Energy Ltd (Singrauli)", "Madhya Pradesh"),
    "mahan energen": ("Mahan Energy Ltd (Singrauli)", "Madhya Pradesh"),
    "jindal power": ("Jindal Power Ltd (Tamnar)", "Chhattisgarh"),
    "jindal india thermal": ("Jindal India Thermal Power Ltd (Angul)", "Odisha"),
    "jitpl": ("Jindal India Thermal Power Ltd (Angul)", "Odisha"),
    "jspl": ("Jindal Steel & Power Ltd", "Odisha"),
    "opgcl": ("OPGCL (Jharsuguda)", "Odisha"),
    "opgc": ("OPGCL (Jharsuguda)", "Odisha"),
    "aghm-ahp": ("OPGCL (Jharsuguda)", "Odisha"),
    "agm-ahp": ("OPGCL (Jharsuguda)", "Odisha"),
    "agm store": ("OPGCL (Jharsuguda)", "Odisha"),
    "executive engineer, m": ("Mahagenco (Koradi/Khaperkheda)", "Maharashtra"),
    "executive engineer": ("Mahagenco", "Maharashtra"),
    "cipla": ("CIPLA Ltd", "Maharashtra"),
    "paras tps": ("Paras TPS", "Chhattisgarh"),
    "rattanindia": ("RattanIndia Power Ltd (Amravati)", "Maharashtra"),
    "lanco": ("Lanco Infratech", "Andhra Pradesh"),
    "smc": ("SMC Power Generation", "Chhattisgarh"),
    "bgr energy": ("BGR Energy Systems", "Andhra Pradesh"),
    "m s enterprises": ("MS Enterprises Godown (Nagpur)", "Maharashtra"),
    "our godown": ("MS Enterprises Godown (Nagpur)", "Maharashtra"),
    "ms enterprises": ("MS Enterprises Godown (Nagpur)", "Maharashtra"),
    "plot no.12a": ("MS Enterprises Godown (Nagpur)", "Maharashtra"),
    "grasim": ("Grasim Industries Ltd", "Jharkhand"),
    "ideal energy": ("Ideal Energy Projects", "Maharashtra"),
    "sunflag": ("Sunflag Iron & Steel", "Maharashtra"),
    "sadguru": ("Sadguru Cement", "Chhattisgarh"),
    "koradi": ("Koradi TPS (Mahagenco)", "Maharashtra"),
    "khaperkheda": ("Khaperkheda TPS (Mahagenco)", "Maharashtra"),
    "mouda": ("Mouda TPS (Mahagenco)", "Maharashtra"),
    "central store": ("Jindal Power Ltd (Tamnar)", "Chhattisgarh"),
    "main store": ("Jindal Power Ltd (Tamnar)", "Chhattisgarh"),
    "btps": ("BTPS (Bhusawal TPS)", "Maharashtra"),
    "ghatampur": ("THDC Ghatampur", "Uttar Pradesh"),
    "udipi": ("Udipi Power Corp", "Karnataka"),
    "godda": ("Adani Power (Godda)", "Jharkhand"),
}

# Filename-based state hints
FILENAME_STATE_MAP = {
    "tiroda": "Maharashtra", "tirora": "Maharashtra",
    "kawai": "Rajasthan",
    "singrauli": "Madhya Pradesh",
    "tamnar": "Chhattisgarh", "tilda": "Chhattisgarh",
    "raigarh": "Chhattisgarh", "raigharh": "Chhattisgarh",
    "angul": "Odisha",
    "opgcl": "Odisha", "opgc": "Odisha",
    "mouda": "Maharashtra", "koradi": "Maharashtra", "khaperkheda": "Maharashtra",
    "cipla": "Maharashtra",
    "mahan": "Madhya Pradesh",
    "lanco": "Andhra Pradesh",
    "rattanindia": "Maharashtra", "rattainida": "Maharashtra",
    "paras": "Chhattisgarh",
    "ghatampur": "Uttar Pradesh",
    "godown": "Maharashtra",
    "jitpl": "Odisha",
    "jspl": "Odisha",
    "grasim": "Jharkhand",
    "sunflag": "Maharashtra",
    "ideal": "Maharashtra",
    "smc": "Chhattisgarh",
    "sadguru": "Chhattisgarh",
    "godda": "Jharkhand",
    "btps": "Maharashtra",
    "udipi": "Karnataka",
    "adani_raigarh": "Chhattisgarh",
    "adani_kawai": "Rajasthan",
    "adani_tiroda": "Maharashtra",
    "adani_tirora": "Maharashtra",
}

FILENAME_CONSIGNEE_MAP = {
    "tiroda": "Adani Power Maharashtra Ltd (Tiroda)",
    "tirora": "Adani Power Maharashtra Ltd (Tiroda)",
    "kawai": "Adani Power Rajasthan Ltd (Kawai)",
    "singrauli": "Mahan Energy Ltd (Singrauli)",
    "tamnar": "Jindal Power Ltd (Tamnar)",
    "tilda": "Raipur Energen Ltd (Tilda)",
    "raigarh": "Adani Power Ltd (Raigarh)",
    "raigharh": "Adani Power Ltd (Raigarh)",
    "angul": "Jindal India Thermal Power Ltd (Angul)",
    "opgcl": "OPGCL (Jharsuguda)",
    "mouda": "Mouda TPS (Mahagenco)",
    "koradi": "Koradi TPS (Mahagenco)",
    "khaperkheda": "Khaperkheda TPS (Mahagenco)",
    "cipla": "CIPLA Ltd",
    "mahan": "Mahan Energy Ltd (Singrauli)",
    "lanco": "Lanco Infratech",
    "rattanindia": "RattanIndia Power Ltd (Amravati)",
    "rattainida": "RattanIndia Power Ltd (Amravati)",
    "paras": "Paras TPS (Chhattisgarh)",
    "ghatampur": "THDC Ghatampur",
    "godown": "MS Enterprises Godown (Nagpur)",
    "jitpl": "Jindal India Thermal Power Ltd (Angul)",
    "jspl": "Jindal Steel & Power Ltd",
    "grasim": "Grasim Industries Ltd",
    "sunflag": "Sunflag Iron & Steel",
    "ideal": "Ideal Energy Projects",
    "smc": "SMC Power Generation",
    "sadguru": "Sadguru Cement",
    "godda": "Adani Power (Godda)",
    "btps": "BTPS (Bhusawal TPS)",
    "udipi": "Udipi Power Corp",
}


def clean_consignee_name(raw_name):
    if not raw_name:
        return None
    cleaned = raw_name
    for pattern in STRIP_PREFIXES:
        cleaned = re.sub(pattern, "", cleaned, flags=re.IGNORECASE).strip()
    cleaned = re.sub(r'^[,\s]+', '', cleaned).strip()
    return cleaned if cleaned else None


def resolve_consignee_and_state(consignee_name, source_file, price_ex_text=None):
    """Resolve actual customer name and state from consignee + filename hints."""
    best_name = consignee_name
    best_state = None

    # Try consignee name matching
    if consignee_name:
        cn_lower = consignee_name.lower()
        for key, (name, state) in CONSIGNEE_MAP.items():
            if key in cn_lower:
                best_name = name
                best_state = state
                break

    # Try filename matching for state
    fname_lower = source_file.lower() if source_file else ""
    if not best_state:
        for key, state in FILENAME_STATE_MAP.items():
            if key in fname_lower:
                best_state = state
                break

    # Try filename for consignee name if still raw
    if best_name == consignee_name or not best_name:
        for key, name in FILENAME_CONSIGNEE_MAP.items():
            if key in fname_lower:
                best_name = name
                break

    return best_name, best_state


def get_price_ex_state(filepath):
    """Extract state from 'Price Ex-' line in PDF."""
    try:
        with pdfplumber.open(filepath) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if not text:
                    continue
                for line in text.split("\n"):
                    if re.search(r'Price\s*Ex', line, re.IGNORECASE):
                        ll = line.lower()
                        from extractor import CITY_TO_STATE
                        for city, state in CITY_TO_STATE.items():
                            if city in ll:
                                return state, city.title()
    except:
        pass
    return None, None


def fix_supplier_names():
    """Fix supplier names - most orders are TO Progressive Refractories."""
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    # All POs issued by MS Enterprises are mostly TO Progressive Refractories or other suppliers
    # The M/s. line has the supplier name
    c.execute("SELECT id, source_file, supplier_name FROM orders")
    rows = c.fetchall()

    for row in rows:
        order_id, source_file, current_name = row
        fname_lower = source_file.lower() if source_file else ""

        if current_name and current_name != "Unknown" and not current_name.startswith("Date "):
            continue

        # Derive from filename
        new_name = "Unknown"
        if "progressive" in fname_lower:
            new_name = "Progressive Refractories & Monolithics Pvt Ltd"
        elif "thermocare" in fname_lower or "thermcoare" in fname_lower or "thermocol" in fname_lower:
            new_name = "Thermocare Engineers"
        elif "trisha" in fname_lower:
            new_name = "Trisha Engineering"
        elif "ashok" in fname_lower:
            new_name = "Ashok Engineering & Construction Co."
        elif "gemini" in fname_lower:
            new_name = "Gemini Power Hydraulics"
        elif "hazra" in fname_lower:
            new_name = "Hazra Enterprises"
        elif "spd" in fname_lower:
            new_name = "SPD Packing"
        elif "pledge" in fname_lower:
            new_name = "Pledge International"
        elif "vnm" in fname_lower:
            new_name = "VNM Hydrotek"
        elif "simond" in fname_lower:
            new_name = "Simond Enterprises"
        elif "capricorn" in fname_lower:
            new_name = "Capricorn Food Products"
        elif "dimond" in fname_lower or "diamond" in fname_lower:
            new_name = "Diamond Enterprises"
        elif "shubham" in fname_lower:
            new_name = "Shubham Engineers"
        elif "chino" in fname_lower:
            new_name = "Chino Industries"
        elif "balaji" in fname_lower:
            new_name = "Balaji Trading Co."
        elif "mehta" in fname_lower:
            new_name = "Mehta Brothers"
        elif "hm_portable" in fname_lower or "hm portable" in fname_lower:
            new_name = "HM Portable"

        c.execute("UPDATE orders SET supplier_name=? WHERE id=?", (new_name, order_id))

    conn.commit()
    conn.close()


def fix_all():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    PO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

    c.execute("SELECT id, consignee_name, consignee_state, source_file, source_folder FROM orders")
    rows = c.fetchall()

    fixed_count = 0
    for row in rows:
        order_id, raw_consignee, current_state, source_file, source_folder = row

        # Clean consignee name
        cleaned_name = clean_consignee_name(raw_consignee)

        # Resolve actual name + state
        resolved_name, resolved_state = resolve_consignee_and_state(cleaned_name, source_file)

        # If still no state, try Price Ex- from PDF
        if not resolved_state:
            filepath = os.path.join(PO_ROOT, source_folder, source_file) if source_folder else None
            if filepath and os.path.exists(filepath):
                price_state, price_city = get_price_ex_state(filepath)
                if price_state:
                    resolved_state = price_state

        # Update if we have improvements
        updates = []
        params = []

        if resolved_name and resolved_name != raw_consignee:
            updates.append("consignee_name=?")
            params.append(resolved_name)

        if resolved_state and resolved_state != current_state:
            updates.append("consignee_state=?")
            params.append(resolved_state)

        if updates:
            params.append(order_id)
            c.execute(f"UPDATE orders SET {', '.join(updates)} WHERE id=?", params)
            fixed_count += 1

    conn.commit()
    conn.close()
    print(f"Fixed {fixed_count} orders")


def remove_godown_orders():
    """Remove internal godown/test purchase orders."""
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("DELETE FROM order_items WHERE order_id IN (SELECT id FROM orders WHERE consignee_name LIKE '%Godown%' OR consignee_name LIKE '%godown%')")
    c.execute("DELETE FROM orders WHERE consignee_name LIKE '%Godown%' OR consignee_name LIKE '%godown%'")
    deleted = c.rowcount
    conn.commit()
    conn.close()
    print(f"Removed {deleted} godown/internal orders")


if __name__ == "__main__":
    print("Fixing supplier names...")
    fix_supplier_names()
    print("Fixing consignee names and states...")
    fix_all()
    print("Removing godown/internal test orders...")
    remove_godown_orders()

    # Verify
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    print("\n=== FIXED STATE DISTRIBUTION ===")
    c.execute("SELECT consignee_state, COUNT(*) cnt, SUM(total_amount) FROM orders GROUP BY consignee_state ORDER BY cnt DESC")
    for r in c.fetchall():
        amt = r[2] or 0
        print(f"  {r[0]}: {r[1]} orders, Rs.{amt:,.0f}")

    print("\n=== FIXED CONSIGNEE NAMES (top 15) ===")
    c.execute("SELECT consignee_name, COUNT(*) cnt, SUM(total_amount) FROM orders GROUP BY consignee_name ORDER BY SUM(total_amount) DESC LIMIT 15")
    for r in c.fetchall():
        amt = r[2] or 0
        print(f"  {r[0]}: {r[1]} orders, Rs.{amt:,.0f}")

    print("\n=== SUPPLIER NAMES ===")
    c.execute("SELECT supplier_name, COUNT(*) FROM orders GROUP BY supplier_name ORDER BY COUNT(*) DESC LIMIT 10")
    for r in c.fetchall():
        print(f"  {r[0]}: {r[1]} orders")

    conn.close()
