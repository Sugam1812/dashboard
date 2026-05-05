import re

MATERIAL_ALIASES = {
    "plastic refractory": "Plastic Refractory",
    "plastic ref": "Plastic Refractory",
    "plastic refrac": "Plastic Refractory",
    "plastic refractory chemical bonded": "Plastic Refractory (Chemical Bonded)",
    "plastic refractory 90": "Plastic Refractory 90%",
    "plastic refractory 90 %": "Plastic Refractory 90%",
    "plastic refractory 90%": "Plastic Refractory 90%",
    "low cement castable": "Low Cement Castable",
    "lcc": "Low Cement Castable",
    "lc cast": "Low Cement Castable",
    "lc castable": "Low Cement Castable",
    "castable spl grade": "Castable Special Grade",
    "castable special grade": "Castable Special Grade",
    "castable spl grade refractory": "Castable Special Grade",
    "insulation castable": "Insulation Castable",
    "insulating castable": "Insulation Castable",
    "dense castable": "Dense Castable",
    "fire bricks": "Fire Bricks",
    "fire brick": "Fire Bricks",
    "firebrick": "Fire Bricks",
    "mortar": "Refractory Mortar",
    "refractory mortar": "Refractory Mortar",
    "ceramic fiber": "Ceramic Fiber",
    "ceramic fibre": "Ceramic Fiber",
    "ceramic fiber blanket": "Ceramic Fiber Blanket",
    "ceramic fibre blanket": "Ceramic Fiber Blanket",
    "liquid binder": "Liquid Binder",
    "binder liquid": "Liquid Binder",
    "liquid binder for plastic": "Liquid Binder",
    "liquid binder for plastic refractory": "Liquid Binder",
    "gunning mass": "Gunning Mass",
    "gunniting mass": "Gunning Mass",
    "gunning castable": "Gunning Castable",
    "ramming mass": "Ramming Mass",
    "acid resistant bricks": "Acid Resistant Bricks",
    "acid proof bricks": "Acid Resistant Bricks",
    "high alumina bricks": "High Alumina Bricks",
    "high alumina brick": "High Alumina Bricks",
    "magnesia bricks": "Magnesia Bricks",
    "sillimanite bricks": "Sillimanite Bricks",
    "progcast": "PROGCAST Castable",
    "progcast -45": "PROGCAST-45 Castable",
    "progcast-45": "PROGCAST-45 Castable",
    "progplast": "PROGPLAST Plastic Refractory",
    "gk-91": "GK-91 Plastic Refractory",
    "gk 91": "GK-91 Plastic Refractory",
    "pneumatic gunniting machine": "Pneumatic Gunniting Machine",
}

MATERIAL_CATEGORIES = {
    "Plastic Refractory": "Monolithics",
    "Plastic Refractory 90%": "Monolithics",
    "Plastic Refractory (Chemical Bonded)": "Monolithics",
    "Low Cement Castable": "Castables",
    "Castable Special Grade": "Castables",
    "Insulation Castable": "Castables",
    "Dense Castable": "Castables",
    "PROGCAST Castable": "Castables",
    "PROGCAST-45 Castable": "Castables",
    "Gunning Castable": "Castables",
    "Fire Bricks": "Bricks",
    "High Alumina Bricks": "Bricks",
    "Acid Resistant Bricks": "Bricks",
    "Magnesia Bricks": "Bricks",
    "Sillimanite Bricks": "Bricks",
    "Refractory Mortar": "Mortars",
    "Ceramic Fiber": "Insulation",
    "Ceramic Fiber Blanket": "Insulation",
    "Liquid Binder": "Chemicals",
    "Gunning Mass": "Monolithics",
    "Ramming Mass": "Monolithics",
    "PROGPLAST Plastic Refractory": "Monolithics",
    "GK-91 Plastic Refractory": "Monolithics",
    "Pneumatic Gunniting Machine": "Equipment",
}

CLIENT_ALIASES = {
    "progressive refractories & monolithics pvt ltd": "Progressive Refractories & Monolithics Pvt Ltd",
    "progressive refractories": "Progressive Refractories & Monolithics Pvt Ltd",
    "progressive ref": "Progressive Refractories & Monolithics Pvt Ltd",
    "thermocare engineers": "Thermocare Engineers",
    "thermocare": "Thermocare Engineers",
    "ashok engineering": "Ashok Engineering & Construction Co.",
    "ashok engineering & construction co": "Ashok Engineering & Construction Co.",
    "ashok engg": "Ashok Engineering & Construction Co.",
    "annapurna enterprise": "Annapurna Enterprise",
    "annpurna enterprise": "Annapurna Enterprise",
    "capricorn": "Capricorn Food Products",
    "dimond enterprises": "Diamond Enterprises",
    "diamond enterprises": "Diamond Enterprises",
    "trisha": "Trisha Engineering",
    "gemini power": "Gemini Power Hydraulics",
    "llyod insulation": "Lloyd Insulation",
    "lloyd insulation": "Lloyd Insulation",
    "lords incorporation": "Lords Incorporation",
    "mahesh trading": "Mahesh Trading Co.",
    "banaraswala": "Banaraswala Metal Crafts",
    "chino": "Chino Industries",
    "aditya agency": "Aditya Agency",
    "armour hardware": "Armour Hardware",
}

UNIT_STANDARDIZATION = {
    "mt": "MT",
    "ton": "MT",
    "tons": "MT",
    "tonne": "MT",
    "tonnes": "MT",
    "kg": "KG",
    "kg.": "KG",
    "kgs": "KG",
    "ea": "EA",
    "nos": "NOS",
    "no": "NOS",
    "bags": "BAGS",
    "bag": "BAGS",
    "set": "SET",
    "sets": "SET",
    "pcs": "PCS",
    "pc": "PCS",
    "ltr": "LTR",
    "drum": "DRUM",
    "drums": "DRUM",
    "rolls": "ROLLS",
    "roll": "ROLLS",
    "mtr": "MTR",
    "rm": "RM",
    "sqm": "SQM",
    "sqft": "SQFT",
    "pkt": "PKT",
    "box": "BOX",
}


def standardize_material(name):
    if not name:
        return name, "Other", "Other"
    clean = re.sub(r'\s+', ' ', name.strip()).lower()
    clean = re.sub(r'[,\.\(\)]', ' ', clean).strip()
    clean = re.sub(r'\s+', ' ', clean)

    for alias, std in MATERIAL_ALIASES.items():
        if alias in clean or clean.startswith(alias.split()[0]) and len(clean.split()) <= len(alias.split()) + 5:
            cat = MATERIAL_CATEGORIES.get(std, "Other")
            return std, cat, "Refractory" if cat != "Equipment" else "Equipment"

    for alias, std in MATERIAL_ALIASES.items():
        alias_words = set(alias.split())
        clean_words = set(clean.split())
        if len(alias_words & clean_words) >= max(2, len(alias_words) - 1):
            cat = MATERIAL_CATEGORIES.get(std, "Other")
            return std, cat, "Refractory" if cat != "Equipment" else "Equipment"

    if "castable" in clean or "cast" in clean:
        return name.strip().title(), "Castables", "Refractory"
    if "plastic" in clean and "refrac" in clean:
        return name.strip().title(), "Monolithics", "Refractory"
    if "brick" in clean:
        return name.strip().title(), "Bricks", "Refractory"
    if "mortar" in clean:
        return name.strip().title(), "Mortars", "Refractory"
    if "ceramic" in clean and ("fiber" in clean or "fibre" in clean):
        return name.strip().title(), "Insulation", "Refractory"
    if "binder" in clean or "liquid" in clean:
        return name.strip().title(), "Chemicals", "Refractory"
    if "gunning" in clean or "ramming" in clean:
        return name.strip().title(), "Monolithics", "Refractory"

    return name.strip().title(), "Other", "Other"


def standardize_client(name):
    if not name:
        return name
    clean = re.sub(r'\s+', ' ', name.strip()).lower()
    for alias, std in CLIENT_ALIASES.items():
        if alias in clean:
            return std
    return name.strip()


def standardize_unit(unit):
    if not unit:
        return unit
    return UNIT_STANDARDIZATION.get(unit.lower().strip().rstrip("."), unit.upper())


def standardize_state(state):
    if not state:
        return state
    from extractor import INDIAN_STATES
    clean = state.strip().lower()
    if clean in INDIAN_STATES:
        return INDIAN_STATES[clean]
    return state.strip().title()
