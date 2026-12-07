"""
Configuration module for the Automated Product Catalogue Updater.

All file paths, column synonym mappings, matching thresholds, scoring weights,
unit conversion tables, and text normalization rules are centralized here.
"""

from pathlib import Path

# Base paths (resolved relative to this config file so execution works from any cwd)
BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
LOG_FILE = BASE_DIR / "execution.log"
TRANSACTION_LEDGER_FILE = OUTPUT_DIR / ".processed_transactions.json"

# Default input & output filenames
DEFAULT_CATALOGUE_FILE = "Product Details XL.xls"
DEFAULT_FARMER_FILE = "Farmer Extract XL.xls"
UPDATED_CATALOGUE_FILE = "Updated_Product_Catalogue.xlsx"
MATCHING_REPORT_FILE = "Matching_Report.xlsx"

# Confidence thresholds (0 - 100 scale)
HIGH_CONFIDENCE_THRESHOLD = 95.0   # >= 95: Automatic match & update
MEDIUM_CONFIDENCE_THRESHOLD = 85.0  # 85 - 94.99: Flag for manual review; < 85: Unmatched

# Ambiguity detection threshold
# If (best_score - second_best_score) < AMBIGUITY_MARGIN and both are viable candidates,
# flag as ambiguous and route to Manual_Review rather than auto-updating.
AMBIGUITY_MARGIN = 4.0

# Attribute validation penalties & bonuses
PACK_SIZE_EXACT_BONUS = 2.0
PACK_SIZE_TOLERANCE_RATIO = 0.12        # +/- 12% treated as compatible (e.g., 950-1050gm vs 1kg)
PACK_SIZE_MISMATCH_MODERATE_PENALTY = 12.0   # ratio between 1.15x and 2.5x
PACK_SIZE_MISMATCH_SEVERE_PENALTY = 25.0     # ratio > 2.5x or incompatible unit family
CATEGORY_MATCH_BONUS = 2.0
CATEGORY_MISMATCH_PENALTY = 18.0
MISSING_CORE_TOKEN_PENALTY = 25.0       # per unmatched distinguishing token (capped)
PROCESSED_FORM_MISMATCH_PENALTY = 25.0  # e.g., fresh vegetable vs drink/pickle/powder/oil

# Rerun protection & stock update policy
ENABLE_RERUN_PROTECTION = True
# Business formula: Updated Stock Quantity = Existing Stock Quantity + Delivered Quantity
STOCK_INCREMENT_FIELD = "delivered_qty"

# Column synonym mappings for schema-agnostic Excel loading (all lowercase)
CATALOGUE_COLUMN_SYNONYMS = {
    "product_id": ["product_id", "product id", "id", "sku_id"],
    "parent_product_name": [
        "parent_product_name", "parent product name", "product name",
        "product_name", "item name", "name", "title",
    ],
    "child_product_name": [
        "child_product_name", "child product name", "variant_name",
        "variant", "pack_description", "sub_name",
    ],
    "item_code": ["item_code", "item code", "sku", "product_code", "code"],
    "price": ["price", "sale price", "sale_price", "selling price", "selling_price"],
    "mrp_price": ["mrp_price", "mrp price", "mrp", "max retail price", "list price"],
    "stock": ["stock", "stock quantity", "stock_quantity", "qty_in_stock", "inventory"],
    "quantity": ["quantity", "pack quantity", "pack_quantity", "net_qty", "weight"],
    "unit": ["unit", "uom", "unit_of_measure", "pack_unit"],
    "type": ["type", "product_type"],
    "category": ["category", "product_category", "main_category"],
    "sub_category": ["sub-category", "sub_category", "subcategory", "sub category"],
    "brand": ["brand", "brand_name", "manufacturer"],
    "status": ["status", "is_active", "active"],
}

FARMER_COLUMN_SYNONYMS = {
    "product_name": [
        "product name", "product_name", "item name", "item_name",
        "farmer product name", "name", "produce",
    ],
    "category": ["product category", "product_category", "category", "sub-category"],
    "ordered_qty": ["ordered quantity", "ordered_quantity", "ordered qty", "order qty"],
    "delivered_qty": [
        "delivered qnty", "delivered qty", "delivered quantity",
        "delivered_quantity", "delivered_qnty", "qty delivered", "received qty",
    ],
    "unit": ["unit", "uom", "unit of measure"],
    "cost_price": ["cost price", "cost_price", "purchase price", "farmer price"],
    "pack_size": ["pack size", "pack_size", "pack weight", "size"],
    "count_of_pack": ["count of pack", "count_of_pack", "pack count", "packs"],
    "sale_price": ["sale price", "sale_price", "selling price", "price"],
    "mrp": ["mrp", "mrp_price", "mrp price", "max retail price"],
}

# Required canonical columns for validation
REQUIRED_CATALOGUE_COLUMNS = ["parent_product_name", "price", "mrp_price", "stock"]
REQUIRED_FARMER_COLUMNS = ["product_name", "delivered_qty", "sale_price", "mrp"]

# Unit normalization & base conversion factors
UNIT_SYNONYMS = {
    "g": "gm",
    "gm": "gm",
    "gms": "gm",
    "gram": "gm",
    "grams": "gm",
    "kg": "kg",
    "kgs": "kg",
    "kilo": "kg",
    "kilogram": "kg",
    "kilograms": "kg",
    "ml": "ml",
    "milliliter": "ml",
    "millilitre": "ml",
    "l": "ltr",
    "lt": "ltr",
    "ltr": "ltr",
    "ltrs": "ltr",
    "liter": "ltr",
    "liters": "ltr",
    "litre": "ltr",
    "litres": "ltr",
    "pc": "piece",
    "pcs": "piece",
    "piece": "piece",
    "pieces": "piece",
    "unit": "piece",
    "nos": "piece",
    "bundle": "bundle",
    "bundles": "bundle",
    "bunch": "bundle",
    "punnet": "punnet",
    "punnets": "punnet",
    "pack": "pack",
    "packs": "pack",
    "pkt": "pack",
    "box": "box",
    "dozen": "dozen",
}

# Conversion to canonical base family: (family, multiplier_to_base)
UNIT_BASE_CONVERSION = {
    "gm": ("weight", 1.0),
    "kg": ("weight", 1000.0),
    "ml": ("volume", 1.0),
    "ltr": ("volume", 1000.0),
    "piece": ("count", 1.0),
    "dozen": ("count", 12.0),
    "bundle": ("bundle", 1.0),
    "punnet": ("punnet", 1.0),
    "pack": ("pack", 1.0),
    "box": ("box", 1.0),
}

# Common spelling variants & abbreviations in produce/grocery catalogues
SPELLING_NORMALIZATION = {
    "daal": "dal",
    "dals": "dal",
    "daals": "dal",
    "alphanso": "alphonso",
    "alphanzo": "alphonso",
    "hafoos": "alphonso",
    "orageno": "oregano",
    "pickel": "pickle",
    "ingradients": "ingredient",
    "ingredients": "ingredient",
    "traditonal": "traditional",
    "tradional": "traditional",
    "grrown": "grown",
    "naural": "natural",
    "naak": "nakh",
    "chilli": "chili",
    "chillies": "chili",
    "chilis": "chili",
    "tomatoes": "tomato",
    "potatoes": "potato",
    "mangoes": "mango",
    "bananas": "banana",
    "berries": "berry",
    "leaves": "leaf",
    "seeds": "seed",
    "peanuts": "peanut",
    "beans": "bean",
    "apples": "apple",
    "grapes": "grape",
    "onions": "onion",
    "carrots": "carrot",
    "cucumbers": "cucumber",
    "laddoo": "laddu",
    "laddoos": "laddu",
    "laddus": "laddu",
    "chura": "poha",
    "gud": "jaggery",
    "bella": "jaggery",
    "gehun": "wheat",
    "godi": "wheat",
    "atta": "flour",
    "veges": "vegetable",
    "veggies": "vegetable",
    "vegetables": "vegetable",
    "fruits": "fruit",
    "salads": "salad",
    "desahri": "dasheri",
    "dasahri": "dasheri",
    "malbar": "malabar",
    "anarsa": "anarsa",
    "bhopla": "pumpkin",
    "kaddu": "pumpkin",
    "lauki": "gourd",
    "indryani": "indrayani",
    "jhingi": "jhingi",
    "shavige": "vermicelli",
    "sevai": "vermicelli",
    "til": "sesame",
    "tisi": "flaxseed",
    "khand": "khand",
    "kanji": "kanji",
}

# Safe marketing/delivery/packaging/process noise words removed during name normalization
SAFE_NOISE_WORDS = {
    "natural", "naturally", "grown", "organic", "certified", "fresh", "freshly",
    "discounted", "heavy", "offer", "copy", "weekly", "monthly",
    "tue", "tues", "fri", "mon", "thur", "thurs", "wed", "sat", "sun",
    "onwards", "delivery", "day", "after", "pre", "order", "till", "night",
    "from", "for", "with", "without", "no", "in", "on", "of", "and", "the",
    "rs", "refund", "return", "returned", "glass", "jar", "plastic", "cover", "mud", "pot",
    "approx", "approximately", "regular", "use", "special", "all", "varieties",
    "traditional", "traditionally", "made", "homemade", "house", "style",
    "pure", "premium", "extra", "bit", "good", "best", "new",
    "pc", "pcs", "piece", "pack", "pkt", "box", "just",
    # Provenance / processing / certification modifiers common in Sudh Desi catalogue
    "homa", "agnihotra", "wooden", "cold", "press", "pressed", "sun", "dried",
    "semi", "polished", "unpolished", "hand", "pounded", "stone", "fermented",
    "lightly", "zero", "residue", "low", "gluten", "high", "folic", "acid",
    "himalayan", "ranges", "native", "gi", "tag", "subscribe",
    "d", "f", "g", "m",  # trailing single-letter artifacts seen in catalogue names
}

# Number/unit words stripped when extracting variant keywords from child_product_name
CHILD_NUMBER_NOISE_WORDS = {
    "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten",
    "half", "quarter", "fifty", "twofifty", "hundred", "dozen", "each",
    "liter", "litre", "kilo", "gram", "gm", "kg", "ml", "ltr",
}

# Words indicating distinct product forms (used to prevent raw produce matching processed goods)
PROCESSED_FORM_KEYWORDS = {
    "powder", "oil", "pickle", "achar", "candy", "drink", "kanji", "lassi",
    "jam", "murabba", "laddu", "burfi", "barfi", "peda", "milkcake", "rabdi",
    "rabri", "halwa", "soap", "batter", "noodle", "noodles", "pasta", "vermicelli",
    "papad", "badi", "chikki", "flakes", "cake", "flour",
    "podi", "paste", "sprout", "sprouts", "paneer", "curd", "dahi",
    "ghee", "butter", "buttermilk", "cheese", "khova", "mawa", "honey",
}

# Hindi quantity phrases commonly found in child_product_name
HINDI_WEIGHT_PHRASES = {
    "आधा किलो": (500.0, "gm"),
    "एक किलो": (1000.0, "gm"),
    "दो किलो": (2000.0, "gm"),
    "तीन किलो": (3000.0, "gm"),
    "पांच किलो": (5000.0, "gm"),
    "पाँच किलो": (5000.0, "gm"),
    "दस किलो": (10000.0, "gm"),
    "पच्चीस किलो": (25000.0, "gm"),
    "ढाई सौ": (250.0, "gm"),
    "दो सौ पचास": (250.0, "gm"),
    "दो सौ": (200.0, "gm"),
    "साढ़े सात सौ": (750.0, "gm"),
    "सात सौ": (700.0, "gm"),
    "चार सौ": (400.0, "gm"),
    "तीन सौ": (300.0, "gm"),
    "डेढ़ सौ": (150.0, "gm"),
    "सौ": (100.0, "gm"),
    "पचास": (50.0, "gm"),
    "बीस": (20.0, "gm"),
    "तीस": (30.0, "gm"),
    "चालिश": (40.0, "gm"),
    "आधा लीटर": (500.0, "ml"),
    "एक लीटर": (1000.0, "ml"),
    "सवा लीटर": (1250.0, "ml"),
    "पौने लीटर": (750.0, "ml"),
    "डेढ़": (1500.0, "ml"),
    "ढाई लीटर": (2500.0, "ml"),
    "दो लीटर": (2000.0, "ml"),
    "तीन लीटर": (3000.0, "ml"),
    "पांच लीटर": (5000.0, "ml"),
    "पाँच लीटर": (5000.0, "ml"),
    "दस लीटर": (10000.0, "ml"),
}
