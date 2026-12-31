"""
PlateSigma™ (Delta Analytics, LLC d/b/a PlateSigma™)
models.py — Domain constants, Smart-Sorting 3-tier culinary & mixology taxonomy,
universal food/bar pack-size & keg parsers, banquet preset/buffet scaling,
F&B Director payroll tip-pool math (temp-labor house carve-out, cash-bar card tips,
100% house bartender/attendant fees), SigmaLens™ Delphi BEO parser, Event Horizon,
The Fireline (30m ready lock + 2-tier cook engine), and printable Excel exporter.
"""

import os
import io
import re
import json
import math
from datetime import datetime, timedelta
from typing import Dict, List, Tuple, Any, Optional

UNIT_TO_OZ: Dict[str, float] = {
    "oz": 1.0,
    "lb": 16.0,
    "g": 0.035274,
    "kg": 35.274,
    "fl oz": 1.0,
    "ml": 0.033814,
    "l": 33.814,
    "cup": 8.0,
    "pt": 16.0,
    "qt": 32.0,
    "gal": 128.0,
    "tbsp": 0.5,
    "tsp": 0.1667,
    "each": 1.0,
}

PURVEYOR_OPTIONS: List[str] = [
    "US Foods",
    "Sysco",
    "GoFresh",
    "Tulsa Beef",
    "Southern Glazer's",
    "RNDC (Republic National)",
    "LDF / Local Beer",
]

NON_FOOD_DEPARTMENT: str = "Non-Food: Paper, Fuel & OS&E"

DEPARTMENT_OPTIONS: List[str] = [
    "Center-of-Plate Proteins",
    "Dairy & Cheese",
    "Produce & Fresh",
    "Bakery & Dough",
    "Dry Goods, Pantry & Spices",
    "Frozen & Prepared",
    "Non-Alcoholic Beverage",
    "Bar: Spirits & Cordials",
    "Bar: Wine & Champagne",
    "Bar: Beer & Seltzer",
    "Bar: Mixers & Garnish",
    "Non-Food: Paper, Fuel & OS&E",
]

DEFAULT_BIRCHSTREET_GL_MAP: Dict[str, Dict[str, str]] = {
    "Food COGS (All Culinary)": {"gl_code": "7100-01", "account_type": "COGS - Food"},
    "Beverage — Liquor COGS": {"gl_code": "7110-01", "account_type": "COGS - Beverage"},
    "Beverage — Wine COGS": {"gl_code": "7110-02", "account_type": "COGS - Beverage"},
    "Beverage — Beer COGS": {"gl_code": "7110-03", "account_type": "COGS - Beverage"},
    "Beverage — Bar Mixers": {"gl_code": "7110-04", "account_type": "COGS - Beverage"},
    "Paper, To-Go Boxes & Disposables": {"gl_code": "7320-01", "account_type": "OpEx - Paper & Packaging"},
    "Napkins & Banquet Paper": {"gl_code": "7320-02", "account_type": "OpEx - Banquet Paper"},
    "Banquet Fuel & Sterno": {"gl_code": "7325-01", "account_type": "OpEx - Banquet Fuel"},
    "Foil, Film Wrap & Liners": {"gl_code": "7320-03", "account_type": "OpEx - Kitchen Wrap/Bags"},
    "Gloves, Uniforms & Safety": {"gl_code": "7330-01", "account_type": "OpEx - Kitchen Safety"},
    "Sanitation & Dish Chemicals": {"gl_code": "7315-01", "account_type": "OpEx - Cleaning/Chem"},
    "Smallwares & Equipment": {"gl_code": "7340-01", "account_type": "OpEx - China/Glass/Smallwares"},
}

BIRCHSTREET_GL_ACCOUNT_TYPES: List[str] = [
    "COGS - Food",
    "COGS - Beverage",
    "COGS - Rooms Comp F&B",
    "COGS - Employee Meals",
    "COGS - Retail / Sundry",
    "OpEx - Paper & Packaging",
    "OpEx - Banquet Paper",
    "OpEx - Linen & Laundry",
    "OpEx - Banquet Fuel",
    "OpEx - Kitchen Wrap/Bags",
    "OpEx - Kitchen Safety",
    "OpEx - Cleaning/Chem",
    "OpEx - China/Glass/Smallwares",
    "OpEx - Licenses/Music/Contract",
    "Payroll & Contract Labor (Ref)",
    "OpEx - Custom Operating Supply",
]

BUYER_PERSONA_LENSES: List[str] = [
    "👨‍🍳 Executive Chef & F&B Director Lens",
    "🏨 General Manager & Director of Finance (DOF) Lens",
    "🏢 Corporate Management & Ownership Group Lens",
]

DEFAULT_USALI_GL_DEPARTMENTS: List[Dict[str, str]] = [
    {"dept_code": "200", "dept_name": "Rooms"},
    {"dept_code": "250", "dept_name": "Food 1 (Outlets)"},
    {"dept_code": "260", "dept_name": "Food 11 (Banquets & Culinary)"},
    {"dept_code": "350", "dept_name": "Beverage 1 (Outlets)"},
    {"dept_code": "360", "dept_name": "Beverage 11 (Banquet Bar)"},
    {"dept_code": "650", "dept_name": "Retail / Market"},
]

DEFAULT_BIRCHSTREET_GL_TABLE: List[Dict[str, str]] = [
    {"gl_id": "food_cogs", "gl_dept_code": "260", "gl_dept_name": "260 — Banquets & Culinary", "gl_name": "Food COGS (All Culinary)", "gl_code": "7100-01", "account_type": "COGS - Food", "system_anchor": "Food COGS (All Culinary)", "match_keywords": ""},
    {"gl_id": "bev_liquor", "gl_dept_code": "360", "gl_dept_name": "360 — Banquet Beverage", "gl_name": "Beverage — Liquor COGS", "gl_code": "7110-01", "account_type": "COGS - Beverage", "system_anchor": "Beverage — Liquor COGS", "match_keywords": ""},
    {"gl_id": "bev_wine", "gl_dept_code": "360", "gl_dept_name": "360 — Banquet Beverage", "gl_name": "Beverage — Wine COGS", "gl_code": "7110-02", "account_type": "COGS - Beverage", "system_anchor": "Beverage — Wine COGS", "match_keywords": ""},
    {"gl_id": "bev_beer", "gl_dept_code": "360", "gl_dept_name": "360 — Banquet Beverage", "gl_name": "Beverage — Beer COGS", "gl_code": "7110-03", "account_type": "COGS - Beverage", "system_anchor": "Beverage — Beer COGS", "match_keywords": ""},
    {"gl_id": "bev_mixers", "gl_dept_code": "360", "gl_dept_name": "360 — Banquet Beverage", "gl_name": "Beverage — Bar Mixers", "gl_code": "7110-04", "account_type": "COGS - Beverage", "system_anchor": "Beverage — Bar Mixers", "match_keywords": ""},
    {"gl_id": "nf_paper", "gl_dept_code": "260", "gl_dept_name": "260 — Banquets & Culinary", "gl_name": "Paper, To-Go Boxes & Disposables", "gl_code": "7320-01", "account_type": "OpEx - Paper & Packaging", "system_anchor": "Paper, To-Go Boxes & Disposables", "match_keywords": "clamshell, to-go, cup, lid, straw, cutlery"},
    {"gl_id": "nf_napkins", "gl_dept_code": "250", "gl_dept_name": "250 — Restaurant & Outlets", "gl_name": "Restaurant / To-Go Paper Napkins", "gl_code": "7320-02", "account_type": "OpEx - Paper & Packaging", "system_anchor": "Napkins & Banquet Paper", "match_keywords": "napkin, tray liner, doily"},
    {"gl_id": "nf_linen", "gl_dept_code": "260", "gl_dept_name": "260 — Banquets & Culinary", "gl_name": "Banquet Rented Linen (Napkins & Cloths)", "gl_code": "7320-04", "account_type": "OpEx - Banquet Paper", "system_anchor": "Banquet Linen Rental", "match_keywords": "linen rental, rented napkin, tablecloth rental"},
    {"gl_id": "nf_fuel", "gl_dept_code": "260", "gl_dept_name": "260 — Banquets & Culinary", "gl_name": "Banquet Fuel & Sterno", "gl_code": "7325-01", "account_type": "OpEx - Banquet Fuel", "system_anchor": "Banquet Fuel & Sterno", "match_keywords": "sterno, chafing fuel, wick, butane"},
    {"gl_id": "nf_foil", "gl_dept_code": "260", "gl_dept_name": "260 — Banquets & Culinary", "gl_name": "Foil, Film Wrap & Liners", "gl_code": "7320-03", "account_type": "OpEx - Kitchen Wrap/Bags", "system_anchor": "Foil, Film Wrap & Liners", "match_keywords": "foil, film, wrap, pan liner, trash liner, dome wrap"},
    {"gl_id": "nf_gloves", "gl_dept_code": "260", "gl_dept_name": "260 — Banquets & Culinary", "gl_name": "Gloves, Uniforms & Safety", "gl_code": "7330-01", "account_type": "OpEx - Kitchen Safety", "system_anchor": "Gloves, Uniforms & Safety", "match_keywords": "glove, nitrile, apron, hairnet"},
    {"gl_id": "nf_chem", "gl_dept_code": "260", "gl_dept_name": "260 — Banquets & Culinary", "gl_name": "Sanitation & Dish Chemicals", "gl_code": "7315-01", "account_type": "OpEx - Cleaning/Chem", "system_anchor": "Sanitation & Dish Chemicals", "match_keywords": "sanitizer, quat, bleach, detergent, degreaser"},
    {"gl_id": "nf_smallwares", "gl_dept_code": "260", "gl_dept_name": "260 — Banquets & Culinary", "gl_name": "Smallwares & Equipment", "gl_code": "7340-01", "account_type": "OpEx - China/Glass/Smallwares", "system_anchor": "Smallwares & Equipment", "match_keywords": "hotel pan, tong, cambro, spatula"},
]

DOUBLETREE_DOWNTOWN_GL_DEPARTMENTS: List[Dict[str, str]] = [
    {"dept_code": "200", "dept_name": "Rooms"},
    {"dept_code": "250", "dept_name": "Food 1"},
    {"dept_code": "260", "dept_name": "Food 11"},
    {"dept_code": "350", "dept_name": "Beverage 1"},
    {"dept_code": "360", "dept_name": "Beverage 11"},
    {"dept_code": "650", "dept_name": "Retail"},
]

# Complete 2-Tier DoubleTree Downtown Tulsa Budget / BirchStreet GL Chart of Accounts (Pilot Mode Only!)
DOUBLETREE_DOWNTOWN_GL_TABLE: List[Dict[str, str]] = [
    # --- Dept 200: Rooms ---
    {"gl_id": "dt_200_comp_fb", "gl_dept_code": "200", "gl_dept_name": "200 — Rooms", "gl_name": "Complimentary Food and Beverage R", "gl_code": "20006055000.000", "account_type": "COGS - Rooms Comp F&B", "system_anchor": "", "match_keywords": "doubletree signature, christie cookie, welcome cookie"},
    # --- Dept 250: Food 1 ---
    {"gl_id": "dt_250_comp_gifts", "gl_dept_code": "250", "gl_dept_name": "250 — Food 1", "gl_name": "Complimentary Services and Gifts F", "gl_code": "25006042300.000", "account_type": "OpEx - Custom Operating Supply", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_250_music", "gl_dept_code": "250", "gl_dept_name": "250 — Food 1", "gl_name": "Music and Entertainment F", "gl_code": "25006310000.000", "account_type": "OpEx - Licenses/Music/Contract", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_250_pr_ben", "gl_dept_code": "250", "gl_dept_name": "250 — Food 1", "gl_name": "PR Other Benefits F", "gl_code": "25005915000.000", "account_type": "Payroll & Contract Labor (Ref)", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_250_pr_hlth", "gl_dept_code": "250", "gl_dept_name": "250 — Food 1", "gl_name": "PR Health Insurance F", "gl_code": "25005917000.000", "account_type": "Payroll & Contract Labor (Ref)", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_250_pr_wc", "gl_dept_code": "250", "gl_dept_name": "250 — Food 1", "gl_name": "PR Workers' Compensation F", "gl_code": "25005918000.000", "account_type": "Payroll & Contract Labor (Ref)", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_250_cl_am", "gl_dept_code": "250", "gl_dept_name": "250 — Food 1", "gl_name": "CL AM Buffet Runner F", "gl_code": "25035221200.000", "account_type": "Payroll & Contract Labor (Ref)", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_250_cl_noon", "gl_dept_code": "250", "gl_dept_name": "250 — Food 1", "gl_name": "CL Noon Server F", "gl_code": "25035231600.000", "account_type": "Payroll & Contract Labor (Ref)", "system_anchor": "", "match_keywords": ""},
    # --- Dept 260: Food 11 (Primary Culinary & Banquet Food + Kitchen OS&E) ---
    {"gl_id": "food_cogs", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Cost of Food F11", "gl_code": "26006072500.000", "account_type": "COGS - Food", "system_anchor": "Food COGS (All Culinary)", "match_keywords": ""},
    {"gl_id": "dt_260_emp_meals", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Cost of Employee Meals F11", "gl_code": "26006068500.000", "account_type": "COGS - Employee Meals", "system_anchor": "", "match_keywords": "employee meal, staff meal"},
    {"gl_id": "nf_paper", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Paper and Plastics F11", "gl_code": "26006267500.000", "account_type": "OpEx - Paper & Packaging", "system_anchor": "Paper, To-Go Boxes & Disposables", "match_keywords": "clamshell, to-go, cup, lid, straw, cutlery, napkin, tray liner, doily, foil, film, wrap, pan liner"},
    {"gl_id": "nf_linen", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Linen F11", "gl_code": "26006225000.000", "account_type": "OpEx - Banquet Paper", "system_anchor": "Banquet Linen Rental", "match_keywords": "linen rental, rented napkin, tablecloth rental"},
    {"gl_id": "nf_fuel", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Kitchen Fuel F11", "gl_code": "26006198000.000", "account_type": "OpEx - Banquet Fuel", "system_anchor": "Banquet Fuel & Sterno", "match_keywords": "sterno, chafing fuel, wick, butane"},
    {"gl_id": "nf_chem", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Dishwashing Supplies F11", "gl_code": "26006123000.000", "account_type": "OpEx - Cleaning/Chem", "system_anchor": "Sanitation & Dish Chemicals", "match_keywords": "dishwashing, rinse aid, dish machine, presoak"},
    {"gl_id": "dt_260_clean", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Cleaning Supplies F11", "gl_code": "26006040000.000", "account_type": "OpEx - Cleaning/Chem", "system_anchor": "", "match_keywords": "sanitizer, quat, bleach, degreaser, floor cleaner, mop"},
    {"gl_id": "nf_smallwares", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Operating Supplies/Small Equipment F11", "gl_code": "26006255000.000", "account_type": "OpEx - China/Glass/Smallwares", "system_anchor": "Smallwares & Equipment", "match_keywords": "hotel pan, cambro, cutting board, thermometer, glove, nitrile, hairnet"},
    {"gl_id": "dt_260_utensils", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Utensils F11", "gl_code": "26006065000.000", "account_type": "OpEx - China/Glass/Smallwares", "system_anchor": "", "match_keywords": "tong, ladle, spatula, whisk, serving spoon"},
    {"gl_id": "dt_260_china", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "China F11", "gl_code": "26006035000.000", "account_type": "OpEx - China/Glass/Smallwares", "system_anchor": "", "match_keywords": "china plate, porcelain, platter, bouillon"},
    {"gl_id": "dt_260_flatware", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Flatware F11", "gl_code": "26006153300.000", "account_type": "OpEx - China/Glass/Smallwares", "system_anchor": "", "match_keywords": "dinner fork, steak knife, teaspoon, flatware"},
    {"gl_id": "dt_260_glassware", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Glassware F11", "gl_code": "26006171000.000", "account_type": "OpEx - China/Glass/Smallwares", "system_anchor": "", "match_keywords": "goblet, wine glass, rocks glass, champagne flute"},
    {"gl_id": "nf_gloves", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Uniform Costs F11", "gl_code": "26006357500.000", "account_type": "OpEx - Kitchen Safety", "system_anchor": "Gloves, Uniforms & Safety", "match_keywords": "chef coat, apron, uniform, kitchen pant"},
    {"gl_id": "dt_260_decor", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Decorations F11", "gl_code": "26006120000.000", "account_type": "OpEx - Custom Operating Supply", "system_anchor": "", "match_keywords": "centerpiece, floral, buffet decor"},
    {"gl_id": "dt_260_lic", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Licenses and Permits F11", "gl_code": "26006215000.000", "account_type": "OpEx - Licenses/Music/Contract", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_260_music", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Music and Entertainment F11", "gl_code": "26006310000.000", "account_type": "OpEx - Licenses/Music/Contract", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_260_contract", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "Contract Services F11", "gl_code": "26006322500.000", "account_type": "OpEx - Licenses/Music/Contract", "system_anchor": "", "match_keywords": "hood cleaning, grease trap"},
    {"gl_id": "dt_260_pr_ben", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "PR Other Benefits F11", "gl_code": "26005915000.000", "account_type": "Payroll & Contract Labor (Ref)", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_260_pr_wc", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "PR Workers' Compensation F11", "gl_code": "26005918000.000", "account_type": "Payroll & Contract Labor (Ref)", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_260_cl_cook", "gl_dept_code": "260", "gl_dept_name": "260 — Food 11", "gl_name": "CL Line Cook F11", "gl_code": "26035220700.000", "account_type": "Payroll & Contract Labor (Ref)", "system_anchor": "", "match_keywords": ""},
    # --- Dept 350: Beverage 1 ---
    {"gl_id": "dt_350_ops", "gl_dept_code": "350", "gl_dept_name": "350 — Beverage 1", "gl_name": "Operating Supplies/Small Equipment B", "gl_code": "35006255000.000", "account_type": "OpEx - China/Glass/Smallwares", "system_anchor": "", "match_keywords": "bar mat, jigger, shaker, pour spout, cocktail pick"},
    {"gl_id": "dt_350_comp", "gl_dept_code": "350", "gl_dept_name": "350 — Beverage 1", "gl_name": "Complimentary Services and Gifts B", "gl_code": "35006042300.000", "account_type": "OpEx - Custom Operating Supply", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_350_pr_wc", "gl_dept_code": "350", "gl_dept_name": "350 — Beverage 1", "gl_name": "PR Workers' Compensation B", "gl_code": "35005918000.000", "account_type": "Payroll & Contract Labor (Ref)", "system_anchor": "", "match_keywords": ""},
    # --- Dept 360: Beverage 11 (Primary Liquor, Wine, Beer & Non-Alc Bar COGS) ---
    {"gl_id": "bev_liquor", "gl_dept_code": "360", "gl_dept_name": "360 — Beverage 11", "gl_name": "Cost of Liquor B11", "gl_code": "36006077500.000", "account_type": "COGS - Beverage", "system_anchor": "Beverage — Liquor COGS", "match_keywords": ""},
    {"gl_id": "bev_wine", "gl_dept_code": "360", "gl_dept_name": "360 — Beverage 11", "gl_name": "Cost of Wine B11", "gl_code": "36006106000.000", "account_type": "COGS - Beverage", "system_anchor": "Beverage — Wine COGS", "match_keywords": ""},
    {"gl_id": "bev_beer", "gl_dept_code": "360", "gl_dept_name": "360 — Beverage 11", "gl_name": "Cost of Beer B11", "gl_code": "36006068000.000", "account_type": "COGS - Beverage", "system_anchor": "Beverage — Beer COGS", "match_keywords": ""},
    {"gl_id": "bev_mixers", "gl_dept_code": "360", "gl_dept_name": "360 — Beverage 11", "gl_name": "Cost of Non-Alcoholic B11", "gl_code": "36006093500.000", "account_type": "COGS - Beverage", "system_anchor": "Beverage — Bar Mixers", "match_keywords": ""},
    {"gl_id": "dt_360_lic", "gl_dept_code": "360", "gl_dept_name": "360 — Beverage 11", "gl_name": "Licenses and Permits B11", "gl_code": "36006215000.000", "account_type": "OpEx - Licenses/Music/Contract", "system_anchor": "", "match_keywords": ""},
    {"gl_id": "dt_360_contract", "gl_dept_code": "360", "gl_dept_name": "360 — Beverage 11", "gl_name": "Contract Services B11", "gl_code": "36006322500.000", "account_type": "OpEx - Licenses/Music/Contract", "system_anchor": "", "match_keywords": "draft line cleaning"},
    # --- Dept 650: Retail (Made Market / Sundry Shop) ---
    {"gl_id": "dt_650_food_rs", "gl_dept_code": "650", "gl_dept_name": "650 — Retail", "gl_name": "Cost of Food RS", "gl_code": "65006072500.000", "account_type": "COGS - Retail / Sundry", "system_anchor": "", "match_keywords": "retail snack, candy bar, grab-and-go"},
    {"gl_id": "dt_650_liq_rs", "gl_dept_code": "650", "gl_dept_name": "650 — Retail", "gl_name": "Cost of Liquor RS", "gl_code": "65006077500.000", "account_type": "COGS - Retail / Sundry", "system_anchor": "", "match_keywords": "retail mini bottle, retail rtd"},
    {"gl_id": "dt_650_sundry_rs", "gl_dept_code": "650", "gl_dept_name": "650 — Retail", "gl_name": "Cost of Sundry RS", "gl_code": "65006097500.000", "account_type": "COGS - Retail / Sundry", "system_anchor": "", "match_keywords": "sundry, travel size, OTC medicine"},
]

DEFAULT_Q_FACTOR_CONFIG: Dict[str, Any] = {
    "fryer_oil_sku": "1449057",
    "fryer_uptake_pct": 12.0,
    "fryer_oil_oz_per_portion": 0.75,
    "fryer_batch_uptake_pct": 12.0,
    "condiment_bundle": [
        {"sku": "USF-419902", "qty": 2.0},
        {"sku": "8656480", "qty": 1.0},
    ],
    "togo_bundle": [
        {"sku": "USF-NF-902", "qty": 1.0},
        {"sku": "USF-NF-903", "qty": 1.0},
        {"sku": "SYS-NF-904", "qty": 1.0},
        {"sku": "USF-NF-905", "qty": 1.0},
    ],
    "ird_bundle": [
        {"sku": "USF-NF-908", "qty": 1.0},
        {"sku": "SYS-NF-909", "qty": 2.0},
        {"sku": "SYS-NF-906", "qty": 2.0},
        {"sku": "SYS-NF-904", "qty": 1.0},
        {"sku": "USF-NF-901", "qty": 0.30},
    ],
    "sterno_sku": "USF-NF-901",
    "cans_per_chafer": 2,
    "linen_napkin_rental_cost": 0.00,
    "linen_tablecloth_rental_cost": 0.00,
    "linen_gl_code": "7320-04",
}

CANONICAL_FAMILIES_BY_DEPT: Dict[str, List[str]] = {
    "Center-of-Plate Proteins": [
        "Poultry - Chicken",
        "Poultry - Turkey",
        "Beef",
        "Pork",
        "Seafood & Shellfish",
        "Plant-Based / Veg Protein",
    ],
    "Dairy & Cheese": [
        "Butter & Margarine",
        "Cheese - Shredded & Block",
        "Cheese - Specialty & Cream",
        "Milk, Cream & Yogurt",
        "Ice Cream & Frozen Dairy",
    ],
    "Produce & Fresh": [
        "Fruit - Fresh",
        "Vegetables & Greens",
        "Potatoes & Root Veg",
        "Herbs & Aromatics",
    ],
    "Bakery & Dough": [
        "Buns, Rolls & Sliders",
        "Sliced Bread & Toast",
        "Breakfast Bakery & Bagels",
        "Pastry Dough & Shells",
        "Tortillas & Wraps",
    ],
    "Dry Goods, Pantry & Spices": [
        "Sugars & Sweeteners",
        "Grains, Rice, Grits & Pasta",
        "Oils, Shortening & Vinegar",
        "Canned Tomatoes & Paste",
        "Canned Veg & Beans",
        "Pie Fillings, Fruit & Baking",
        "Sauces, Condiments & Dressings",
        "Spices, Rubs & Dry Mixes",
        "Crackers, Chips & Snacks",
        "Nuts & Dried Fruit",
    ],
    "Frozen & Prepared": [
        "Frozen Potatoes & Fries",
        "Prepared Soups & Entrees",
    ],
    "Non-Alcoholic Beverage": [
        "Soft Drinks & Soda Cans",
        "Bottled Water",
        "Juices (Bulk / Shelf)",
        "Coffee, Tea & Creamers",
    ],
    "Bar: Spirits & Cordials": [
        "Spirits - Bourbon & Whiskey",
        "Spirits - Vodka",
        "Spirits - Tequila & Mezcal",
        "Spirits - Gin & Rum",
        "Cordials, Liqueurs & Vermouth",
    ],
    "Bar: Wine & Champagne": [
        "Wine - Red",
        "Wine - White & Rose",
        "Wine - Sparkling & Champagne",
    ],
    "Bar: Beer & Seltzer": [
        "Beer - Domestic Case",
        "Beer - Craft / Import Case",
        "Beer - Draft Keg",
        "Hard Seltzer & RTD",
    ],
    "Bar: Mixers & Garnish": [
        "Bar Mixers, Syrups & Bitters",
        "Club Soda, Tonic & Ginger Beer",
        "Cocktail Fruit & Olives",
    ],
    "Non-Food: Paper, Fuel & OS&E": [
        "Paper, To-Go Boxes & Disposables",
        "Napkins & Banquet Paper",
        "Banquet Fuel & Sterno",
        "Foil, Film Wrap & Liners",
        "Gloves, Uniforms & Safety",
        "Sanitation & Dish Chemicals",
        "Smallwares & Equipment",
    ],
}

STANDARD_POUR_SPECS_FL_OZ: Dict[str, float] = {
    "Neat / Rocks / Mixed Pour (1.5 fl oz)": 1.5,
    "Martini / Up / Specialty Pour (2.0 fl oz)": 2.0,
    "Cordial / Liqueur Modifier (0.75 fl oz)": 0.75,
    "Standard Banquet Wine Pour (5.0 fl oz)": 5.0,
    "Generous Dinner Wine Pour (6.0 fl oz)": 6.0,
    "Champagne Toast Flute (4.0 fl oz)": 4.0,
    "Draft Pint (16.0 fl oz)": 16.0,
    "Draft Banquet Pilsner (12.0 fl oz)": 12.0,
    "Single Can / Bottle (12 fl oz / 1 each)": 12.0,
}

DEFAULT_PROPERTY_OUTLETS: List[str] = [
    "Banquets",
    "Restaurant",
    "Coffee Shop",
]

OUTLET_OPTIONS: List[str] = list(DEFAULT_PROPERTY_OUTLETS)

RECIPE_DIVISIONS: List[str] = [
    "Food",
    "Beverage",
]

FOOD_CATEGORIES: List[str] = [
    "Entrees",
    "Proteins",
    "Starters",
    "Salads",
    "Sides",
    "Handhelds",
    "Breakfast",
    "Desserts",
    "Sauces",
    "Seasonings",
    "Corporate",
]

BEVERAGE_CATEGORIES: List[str] = [
    "Cocktails",
    "Wine",
    "Beer",
    "Coffee & Espresso",
    "Zero-Proof",
    "Syrups & Mixers",
]

CATEGORY_OPTIONS: List[str] = FOOD_CATEGORIES + BEVERAGE_CATEGORIES

LEGACY_CATEGORY_MAP: Dict[str, Tuple[str, str]] = {
    "Mains & Entrees": ("Food", "Entrees"),
    "Carving & Buffet Stations": ("Food", "Proteins"),
    "Salads & Bowls": ("Food", "Salads"),
    "Sides & Accompaniments": ("Food", "Sides"),
    "Desserts & Pastry": ("Food", "Desserts"),
    "Starters & Shareables": ("Food", "Starters"),
    "Handhelds & Sliders": ("Food", "Handhelds"),
    "Specialty Cocktails & Bar": ("Beverage", "Cocktails"),
}

LEGACY_OUTLET_MAP: Dict[str, str] = {
    "Banquet Plated": "Banquets",
    "Banquet BEO Buffet": "Banquets",
    "Banquet Beverage / Bar": "Banquets",
    "Restaurant / Express": "Restaurant",
    "Room Service / IRD": "Restaurant",
}


def normalize_recipe_hierarchy(rec: Dict[str, Any], property_outlets: Optional[List[str]] = None) -> bool:
    """
    Upgrades any recipe into the 3-Tier Property Menu Hierarchy:
      Outlet (Editable per Hotel: e.g., Banquets, Restaurant, Coffee Shop)
      ➔ Division (Food vs. Beverage — keeps Smoked Old Fashioned away from Smoked Pork Shoulder!)
      ➔ Category (Clean, single-word culinary/beverage categories including Sauces & Seasonings).
    """
    changed = False
    outlets = property_outlets or DEFAULT_PROPERTY_OUTLETS

    raw_cat = str(rec.get("category", "Entrees")).strip()
    if raw_cat in LEGACY_CATEGORY_MAP:
        mapped_div, mapped_cat = LEGACY_CATEGORY_MAP[raw_cat]
        rec["category"] = mapped_cat
        if not rec.get("division"):
            rec["division"] = mapped_div
        changed = True
    elif raw_cat not in CATEGORY_OPTIONS:
        rec["category"] = "Entrees"
        changed = True

    if not rec.get("division") or rec.get("division") not in RECIPE_DIVISIONS:
        rec["division"] = "Beverage" if rec.get("category") in BEVERAGE_CATEGORIES else "Food"
        changed = True

    raw_out = str(rec.get("outlet") or rec.get("service_type") or "").strip()
    if raw_out in LEGACY_OUTLET_MAP:
        canon_out = LEGACY_OUTLET_MAP[raw_out]
    elif raw_out in outlets:
        canon_out = raw_out
    else:
        canon_out = outlets[0] if outlets else "Banquets"

    if rec.get("outlet") != canon_out:
        rec["outlet"] = canon_out
        changed = True
    if not rec.get("service_type"):
        rec["service_type"] = canon_out
        changed = True
    return changed

OUT_OF_STOCK_KEYWORDS: List[str] = [
    "out of stock",
    "will ship if available",
    "out-of-stock",
    "backorder",
    "shorted",
    "discontinued",
    "unavailable",
    "temp out",
]

USF_EXCLUSIVE_BRANDS: List[str] = [
    "monarch", "chef's line", "chefs line", "rykoff sexton", "rykoff",
    "glenview farms", "cross valley", "stock yards", "cattleman's selection",
    "cattlemans", "patuxent farms", "harbor banks", "hilltop hearth",
    "metro deli", "molly's kitchen", "mollys kitchen", "harvest value",
    "del pasado", "roseli", "devonshire", "monogram", "valu+plus",
    "pacific jade", "rituals", "thirster",
]

DIETARY_PATTERNS: Dict[str, str] = {
    "Gluten-Free (GF)": r"\b(gluten[-\s]?free|celiac|\bgf\b)\b",
    "Vegetarian (VG)": r"\b(vegetarian|veggie|cauliflower steak)\b",
    "Vegan (V)": r"\b(vegan|plant[-\s]?based|dairy[-\s]?free\s+vegan)\b",
    "Dairy-Free / Allergy": r"\b(dairy[-\s]?free|lactose|no\s+butter|no\s+cheese|no\s+cream)\b",
    "Nut Allergy": r"\b(nut[-\s]?free|peanut|tree\s+nut|no\s+nuts|no\s+walnuts|no\s+pecans)\b",
    "Shellfish / Seafood Allergy": r"\b(shellfish|shrimp\s+allergy|no\s+shrimp|seafood\s+allergy)\b",
    "Pork-Free / Halal / Kosher": r"\b(no\s+pork|pork[-\s]?free|halal|kosher)\b",
    "Spec Modification": r"\b(no\s+gravy|sauce\s+on\s+side|dressing\s+on\s+side)\b",
}

DEFAULT_BILLING_RATES: Dict[str, float] = {
    "staff_gratuity_pct": 12.88,
    "house_admin_pct": 11.22,
    "event_house_pct": 5.00,
    "sales_tax_pct": 8.517,
    "liquor_extra_tax_pct": 13.50,
    "cash_bar_card_tip_pct": 18.00,
}

SERTIFI_NOISE_PATTERNS: List[str] = [
    r"\[\[SertifiSignature_\d+\]\]",
    r"\[\[SertifiDate_\d+\]\]",
    r"^Organization Authorized Signature$",
    r"^Banquet Event Order$",
    r"^Page \d+ of \d+$",
    r"^Date Printed:.*$",
    r"^Approval$",
    r"^Date$",
]


def classify_brand(brand_str: str, desc_str: str = "", vendor: str = "US Foods") -> Tuple[str, str]:
    combined = f"{brand_str} {desc_str}".lower()
    for eb in USF_EXCLUSIVE_BRANDS:
        if eb in combined:
            clean_b = (
                str(brand_str).strip()
                if str(brand_str).strip() and str(brand_str).lower() != "nan"
                else eb.title()
            )
            return clean_b, "🏠 US Foods Exclusive"
    SYSCO_BRANDS = ["sysco classic", "sysco imperial", "sysco reliance", "buckhead", "arrezio", "jade mountain", "baker's source", "wholesome farms", "casa solana", "fire river farms"]
    if vendor == "Sysco" or any(sb in combined for sb in SYSCO_BRANDS):
        clean_s = str(brand_str).strip() if str(brand_str).strip() and str(brand_str).lower() != "nan" else "Sysco"
        return clean_s, "🚚 Sysco Distributor"
    if vendor in ["GoFresh", "Tulsa Beef"]:
        return str(brand_str).strip() or vendor, "🚜 Local Purveyor"
    if vendor in ["Southern Glazer's", "RNDC (Republic National)", "LDF / Local Beer"]:
        clean_b = str(brand_str).strip()
        if not clean_b or clean_b.lower() == "nan":
            clean_b = vendor
        return clean_b, "🍸 Beverage Distributor"
    clean_b = str(brand_str).strip()
    if not clean_b or clean_b.lower() == "nan":
        clean_b = "National / Packer"
    return clean_b, "🏷️ National / Name Brand"


TAXONOMY_SCHEMA_VERSION = 8

PREP_ACTION_MODIFIERS: Dict[str, float] = {
    "As-Is / Vault Trim Spec (100%)": 1.00,
    "Silver-Skin & Seam Trimmed (92%)": 0.92,
    "Center-Cut / Tourné / Portion Cut (85%)": 0.85,
    "Peeled & Cored / Diced (85%)": 0.85,
    "Shucked / Shelled / Cleaned (78%)": 0.78,
    "Juiced / Zested Extraction (45%)": 0.45,
}

CULINARY_SYNONYMS: Dict[str, List[str]] = {
    "fries": ["french-fry", "french fries", "fry"],
    "fry": ["french-fry", "french fries", "fries"],
    "butt": ["shoulder", "boston butt"],
    "bourbon": ["whiskey", "woodford"],
    "whiskey": ["bourbon", "woodford", "whiskey smith"],
    "soda": ["cola", "pepsi", "sprite", "coke", "dr pepper", "club soda"],
    "cutlet": ["single-lobe", "breast", "6 oz"],
    "tenders": ["tender", "fritter", "strip"],
    "keg": ["bbl", "draft", "barrel"],
    "filet": ["tenderloin", "psmo"],
    "mayo": ["mayonnaise"],
    "mayonnaise": ["mayo"],
}


def classify_ingredient_taxonomy_v3(name: str, vendor: str = "", pack_str: str = "") -> Tuple[str, str, str, str]:
    """
    Adaptive 4-Layer Culinary & Mixology Taxonomy (Schema v3):
      Returns: (department, canonical_family, primal_or_subgroup, cut_or_count_spec)
      - Proteins get deep Primal / Muscle-Group layers (e.g. Beef -> Tenderloin (PSMO) -> 6 oz Center-Cut Filet;
        Ribeye / Rib Primal; Striploin / NY Strip; Sirloin / Top Butt; Chuck / Brisket).
      - Shrimp & Seafood get Species + Count/Caliber layers (e.g. Shrimp -> 16/20 EZ-Peel vs U-10 Jumbo).
      - Spirits & Wine get Tier / Varietal sub-groups (e.g. Bourbon -> Super-Premium / Specialty vs Banquet Gold 1L).
      - Simple pantry items stay clean without artificial clutter ('Standard').
    """
    n = str(name).lower().strip()
    v = str(vendor).lower().strip()
    p = str(pack_str).lower().strip()
    lead_noun = n.split(",")[0].strip()

    # --- 0. HEAVY NON-FOOD, PAPER, FUEL, CHEMICAL & OS&E GATEKEEPER ---
    # Protects Food COGS & Culinary Recipe Dropdowns when properties order Sterno, Clamshells, Napkins,
    # Foil, Gloves, or Chemicals on the same US Foods / Sysco invoice as Cheese and Steaks!
    FOOD_LEAD_GUARD = {
        "cheese", "milk", "cream", "creamer", "yogurt", "butter", "ice cream", "egg", "eggs",
        "juice", "drink", "water", "coffee", "tea", "beer", "wine", "champagne", "bourbon", "whiskey", "vodka", "tequila", "gin", "rum", "liqueur", "mixer",
        "chicken", "turkey", "beef", "roast beef", "pork", "ham", "bacon", "sausage", "shrimp", "salmon", "tilapia", "cod", "halibut", "fish",
        "potato", "tomato", "bean", "beet", "apple", "pear", "cabbage", "onion", "walnut", "pumpkin", "filling",
        "lettuce", "arugula", "spinach", "berry", "berries", "melon", "cauliflower", "broccoli", "asparagus", "carrot",
        "bread", "bagel", "croissant", "pancake", "dough", "wrapper", "tortilla", "pasta", "rice", "grits",
        "sugar", "sugar sub", "salt", "spice", "sauce", "base", "ketchup", "mayonnaise", "mix", "soup", "lasagna",
        "oil", "shortening", "vinegar", "cracker", "chip", "cookie dough", "chocolate", "cocoa",
    }
    is_protected_food_lead = lead_noun in FOOD_LEAD_GUARD or any(
        fn_k in n for fn_k in ["wonton", "egg roll wrapper", "spring roll wrapper", "ss plastic cup ref", "plastic bottle shelf stable", "plastic jug", "dispenser pouch", "tray pack frozen"]
    )

    if not is_protected_food_lead:
        # A) Banquet Chafing Fuel & Sterno (GL 7325-01)
        if any(k in n for k in ["sterno", "chafing fuel", "wick fuel", "fuel, chafing", "gel fuel", "butane fuel", "butane cartridge", "chafer fuel", "candle, tealight", "candle, taper"]):
            spec = "2-Hour Wick Can" if ("2 hr" in n or "2-hour" in n or "2 hour" in n) else ("6-Hour Wick Can" if ("6 hr" in n or "6-hour" in n or "6 hour" in n) else "Chafing / Buffet Fuel")
            return NON_FOOD_DEPARTMENT, "Banquet Fuel & Sterno", "Chafing & Buffet Heat", spec

        # B) Sanitation, Dishwashing & Janitorial Chemicals (GL 7315-01)
        if (
            lead_noun in {"chemical", "cleaner", "sanitizer", "detergent", "bleach", "degreaser", "rinse aid", "delimer", "soap", "disinfectant", "broom", "mop", "sponge", "pad", "wiper", "towel", "tissue"}
            or any(k in n for k in [
                "dish detergent", "rinse aid", "quat sanitizer", "chlorine sanitizer", "bleach, liquid", "degreaser",
                "grill brick", "scouring pad", "green scrub pad", "stainless polish", "glass cleaner", "floor cleaner",
                "delimer", "hand soap", "paper towel roll", "centerpull towel", "bath tissue", "toilet tissue", "mop head", "wet wipe",
            ])
        ):
            return NON_FOOD_DEPARTMENT, "Sanitation & Dish Chemicals", "Warewashing & Janitorial", "Chemical / Cleaning Supply"

        # C) Kitchen Gloves, Apparel & Safety (GL 7330-01)
        if (
            lead_noun in {"glove", "gloves", "apron", "hairnet", "beardnet", "hat"}
            or any(k in n for k in ["nitrile glove", "vinyl glove", "poly glove", "latex glove", "powder-free", "powder free", "hair net", "beard net", "chef coat", "cut glove", "band-aid", "first aid"])
        ):
            spec = "Nitrile Powder-Free" if "nitrile" in n else ("Vinyl / Poly Foodservice" if ("vinyl" in n or "poly" in n) else "Kitchen Safety / Apparel")
            return NON_FOOD_DEPARTMENT, "Gloves, Uniforms & Safety", "Foodservice Gloves & PPE", spec

        # D) Foil, Film Wrap, Parchment & Trash/Storage Liners (GL 7320-03)
        if (
            lead_noun in {"foil", "film", "wrap", "liner", "parchment"}
            or any(k in n for k in [
                "aluminum foil", "pvc film", "cutter box film", "plastic wrap", "stretch wrap", "cling film",
                "pan liner", "parchment paper", "quilon", "butcher paper", "deli paper", "wax paper",
                "trash liner", "can liner", "garbage bag", "compactor bag", "reclosable bag", "ziptop bag", "vacuum pouch", "bun rack cover",
            ])
        ):
            sub = "Trash & Can Liners" if ("trash" in n or "can liner" in n or "garbage" in n) else "Food Wrap, Foil & Pan Liners"
            return NON_FOOD_DEPARTMENT, "Foil, Film Wrap & Liners", sub, "Roll / Case Supply"

        # E) Napkins, Table Covers & Banquet Paper (GL 7320-02)
        if (
            lead_noun in {"napkin", "napkins", "placemat", "doily", "tablecover", "coaster"}
            or any(k in n for k in ["dinner napkin", "beverage napkin", "cocktail napkin", "dispenser napkin", "linen-feel", "airlaid napkin", "paper table cover", "banquet roll"])
        ):
            spec = "Dinner Napkin" if "dinner" in n else ("Beverage / Cocktail Napkin" if ("bev" in n or "cocktail" in n) else "Banquet Paper Supply")
            return NON_FOOD_DEPARTMENT, "Napkins & Banquet Paper", "Tabletop & Bar Napkins", spec

        # F) To-Go Boxes, Clamshells, Cups, Lids, Straws & Cutlery Kits (GL 7320-01)
        if (
            lead_noun in {"container", "clamshell", "box", "cup", "lid", "straw", "cutlery", "kit", "fork", "spoon", "knife", "plate", "bowl", "tray", "bag", "skewer", "toothpick", "pick"}
            or any(k in n for k in [
                "clamshell", "hinged container", "to-go box", "to go box", "takeout box", "foam hinged", "molded fiber",
                "souffle cup", "portion cup", "squat cup", "coffee cup", "dome lid", "flat lid", "sip lid",
                "cutlery kit", "wrapped cutlery", "plastic fork", "plastic spoon", "plastic knife", "drinking straw",
                "kraft bag", "paper shopper", "handle bag", "pizza box", "catering tray", "bamboo knot pick", "frill pick", "coffee sleeve",
            ])
        ):
            if any(k in n for k in ["clamshell", "hinged", "to-go", "to go", "takeout", "box", "container"]):
                sub, spec = "To-Go Containers & Clamshells", "Hinged / Takeout Box"
            elif any(k in n for k in ["cutlery", "fork", "spoon", "knife", "straw", "pick", "skewer"]):
                sub, spec = "Cutlery Kits, Straws & Picks", "Wrapped Kit / Utensil"
            elif any(k in n for k in ["bag"]):
                sub, spec = "To-Go Shopper & Carryout Bags", "Kraft / Carryout Bag"
            else:
                sub, spec = "Portion Cups, Beverage Cups & Lids", "Disposable Cup / Lid"
            return NON_FOOD_DEPARTMENT, "Paper, To-Go Boxes & Disposables", sub, spec

        # G) Smallwares & Kitchen Equipment (GL 7340-01)
        if (
            lead_noun in {"pan", "tong", "tongs", "ladle", "spatula", "thermometer", "cambro", "board", "insert", "chafer"}
            or any(k in n for k in ["hotel pan", "steamtable pan", "sheet pan", "cutting board", "squeeze bottle", "portion scoop", "disher", "bus tub", "food pan"])
        ):
            return NON_FOOD_DEPARTMENT, "Smallwares & Equipment", "Kitchen & Banquet Smallwares", "Equipment / Utensil"

    # --- 1. BAR: SPIRITS, WINE, BEER & MIXERS ---
    if any(k in n for k in ["bourbon", "whiskey", "whisky", "woodford", "maker's", "makers", "jack daniel", "crown royal", "rye whiskey", "scotch"]):
        if "woodford" in n or "maker" in n:
            sub = "Super-Premium / Specialty Bourbon"
            spec = "Woodford Reserve (1L)" if "1 l" in p or "1l" in p else "Specialty Bottle"
        elif "salted caramel" in n or "flavored" in n:
            sub = "Flavored / Craft Whiskey"
            spec = "Salted Caramel / Flavored (750mL)"
        elif "rye" in n:
            sub = "Rye Whiskey"
            spec = "1L Bar Call"
        else:
            sub = "Banquet Gold / Call Bourbon"
            spec = "1L Banquet Call" if ("1 l" in p or "1l" in p) else "750mL Bottle"
        return "Bar: Spirits & Cordials", "Spirits - Bourbon & Whiskey", sub, spec

    if "vodka" in n or "tito" in n or "ketel" in n or "grey goose" in n:
        sub = "Premium / Gluten-Free Vodka" if "tito" in n else ("Luxury Tier Vodka" if "goose" in n or "ketel" in n else "Well / Call Vodka")
        spec = "1L Banquet Bottle" if ("1 l" in p or "1l" in p) else "750mL Bottle"
        return "Bar: Spirits & Cordials", "Spirits - Vodka", sub, spec

    if "tequila" in n or "mezcal" in n or "patron" in n or "casamigos" in n:
        sub = "Infused / Flavored Tequila" if "grapefruit" in n else ("Mezcal" if "mezcal" in n else "Agave Blanco / Reposado")
        spec = "Grapefruit Blanco (750mL)" if "grapefruit" in n else "1L Banquet Bottle"
        return "Bar: Spirits & Cordials", "Spirits - Tequila & Mezcal", sub, spec

    if re.search(r"\b(gin|rum|bacardi|tanqueray|hendrick|bombay)\b", n):
        sub = "London Dry / Botanical Gin" if ("gin" in n or "tanqueray" in n or "hendrick" in n) else "White / Spiced Rum"
        spec = "1L Banquet Gold" if ("1 l" in p or "1l" in p) else "750mL Bottle"
        return "Bar: Spirits & Cordials", "Spirits - Gin & Rum", sub, spec

    if any(k in n for k in ["triple sec", "cointreau", "liqueur", "cordial", "vermouth", "amaretto", "kahlua", "baileys", "schnapps", "aperol", "campari"]):
        sub = "Orange Liqueur / Triple Sec" if ("triple sec" in n or "cointreau" in n or "curacao" in n) else "Bar Cordial / Vermouth"
        return "Bar: Spirits & Cordials", "Cordials, Liqueurs & Vermouth", sub, "1L Modifier Bottle"

    if lead_noun != "vinegar":
        if any(k in n for k in ["cabernet", "pinot noir", "merlot", "malbec", "red blend", "red wine"]):
            sub = "Cabernet Sauvignon" if "cabernet" in n else ("Pinot Noir" if "pinot" in n else "Merlot / Red Blend")
            return "Bar: Wine & Champagne", "Wine - Red", sub, "750mL House Banquet Tier"
        if any(k in n for k in ["chardonnay", "pinot grigio", "sauvignon blanc", "riesling", "white wine", "rose wine"]):
            sub = "Chardonnay" if "chardonnay" in n else ("Pinot Grigio" if "grigio" in n else "Sauvignon Blanc / Rose")
            return "Bar: Wine & Champagne", "Wine - White & Rose", sub, "750mL House Banquet Tier"
        if any(k in n for k in ["champagne", "prosecco", "brut", "sparkling wine", "cava"]):
            sub = "Prosecco / Brut"
            return "Bar: Wine & Champagne", "Wine - Sparkling & Champagne", sub, "750mL Toast Bottle"

    if (
        lead_noun == "beer"
        or any(k in n for k in ["lager", "ipa", "stout", "pilsner", "michelob", "bud light", "miller", "coors", "modelo", "corona", "shiner", "marshall", "cabin boys", "dead armadillo"])
        or "ldf" in v
    ):
        if "keg" in n or "bbl" in p or "15.5" in p or "5.16" in p:
            sub = "1/2 BBL Full Keg (15.5 gal)" if ("1/2" in p or "half" in n or "15.5" in p) else "1/6 BBL Sixtel (5.16 gal)"
            return "Bar: Beer & Seltzer", "Beer - Draft Keg", sub, "Draft Keg"
        if any(k in n for k in ["michelob", "bud", "miller", "coors", "domestic"]):
            return "Bar: Beer & Seltzer", "Beer - Domestic Case", "Domestic Light Lager", "24/12 oz Can/Btl"
        if "seltzer" in n or "high noon" in n or "white claw" in n:
            return "Bar: Beer & Seltzer", "Hard Seltzer & RTD", "Hard Seltzer", "24/12 oz Can"
        return "Bar: Beer & Seltzer", "Beer - Craft / Import Case", "Oklahoma Craft / Import", "24/12 oz Can/Btl"

    if "chocolate" not in n and "cocoa" not in n and (any(k in n for k in ["grenadine", "sweet & sour", "sour mix", "simple syrup", "agave", "bloody mary", "margarita mix", "lime juice bar"]) or re.search(r"\bbitters\b", n)):
        sub = "Syrups & Cordial Mixers" if ("grenadine" in n or "syrup" in n or "agave" in n) else "Citrus / Sour Mix"
        spec = "Grenadine Syrup" if "grenadine" in n else ("Sweet & Sour RTU" if "sour" in n else "Cocktail Mixer")
        return "Bar: Mixers & Garnish", "Bar Mixers, Syrups & Bitters", sub, spec
    if any(k in n for k in ["club soda", "tonic water", "ginger beer", "soda water"]):
        return "Bar: Mixers & Garnish", "Club Soda, Tonic & Ginger Beer", "Carbonated Mixer", "10 oz Bar Can"

    # --- 2. EARLY LEAD-NOUN GUARDS ---
    if lead_noun in ["cracker", "crackers", "chip", "chips"] or any(k in n for k in ["saltine", "cheez it", "kettle assorted"]):
        sub = "Kettle Chips" if ("chip" in n or "kettle" in n) else "Portion Crackers"
        spec = "Potato Chips, SS Bag" if ("chip" in n or "kettle" in n) else ("Assorted Cheese Crackers" if "cheese" in n else "Saltine 2-Pack")
        return "Dry Goods, Pantry & Spices", "Crackers, Chips & Snacks", sub, spec

    if lead_noun == "drink" or any(k in n for k in ["pepsi", "sprite", "coke", "dr pepper"]):
        sub = "Diet / Zero Sugar" if ("zero" in n or "diet" in n) else "Regular Cola / Lemon-Lime"
        return "Non-Alcoholic Beverage", "Soft Drinks & Soda Cans", sub, "12 oz Can"

    if lead_noun == "water" or "aquafina" in n:
        return "Non-Alcoholic Beverage", "Bottled Water", "Purified Still Water", "20 oz Bottle"

    if lead_noun == "juice" or ("juice" in n and not any(x in n for x in ["in juice", "sour mix", "bar mix"])):
        sub = "Refrigerated 100% Juice" if ("orange" in n or "not-from-concentrate" in n) else "Shelf-Stable Bar/Banquet Juice"
        return "Non-Alcoholic Beverage", "Juices (Bulk / Shelf)", sub, "Bulk Jug / Bottle"

    if (
        lead_noun in ["oil", "shortening", "vinegar"]
        or (
            any(k in n for k in ["canola oil", "olive oil", "salad oil", "vegetable oil", "frying oil", "balsamic vinegar", "cider vinegar", "rice vinegar", "white vinegar"])
            and "oil browned" not in n
        )
        or n in ["oil", "vinegar"]
    ):
        sub = "Vinegars" if "vinegar" in n else "Cooking Oils & Frying Fat"
        spec = "Seasoned / Culinary Vinegar" if "vinegar" in n else ("Clear Frying Shortening (35 lb)" if "shortening" in n else "Canola Salad Oil")
        return "Dry Goods, Pantry & Spices", "Oils, Shortening & Vinegar", sub, spec

    if (
        lead_noun in ["tomato", "tomatoes"]
        or any(k in n for k in ["diced tomato", "fire roasted diced", "diced fire roasted", "tomato paste", "crushed tomato", "roma tomato", "cherry tomato", "grape tomato"])
    ):
        if "fresh" in n or "roma" in n or "cherry" in n or "grape" in n:
            return "Produce & Fresh", "Vegetables & Greens", "Fresh Tomatoes", "Whole / Sliced"
        return "Dry Goods, Pantry & Spices", "Canned Tomatoes & Paste", "Fire-Roasted / Peeled Tomato", "#10 Can Diced"

    if lead_noun in ["soup", "lasagna"]:
        sub = "Prepared RTU Soups" if "soup" in lead_noun else "Frozen Multi-Portion Entrees"
        spec = "Tomato Red Pepper Bisque" if "tomato" in n else ("Cream of Mushroom" if "mushroom" in n else "Meat Sauce Lasagna Tray")
        return "Frozen & Prepared", "Prepared Soups & Entrees", sub, spec

    if any(k in n for k in ["stock", "broth", "bouillon", "demi-glace", "base, chicken", "base, beef"]):
        return "Dry Goods, Pantry & Spices", "Spices, Rubs & Dry Mixes", "Stocks, Bases & Broths", "Culinary Stock / Base"

    # --- 3. CENTER-OF-PLATE PROTEINS (4-LAYER PRIMAL / MUSCLE / COUNT ARCHITECTURE!) ---
    if "chicken" in n:
        if "6 oz" in n or "single-lobe" in n or "cutlet" in n:
            return "Center-of-Plate Proteins", "Poultry - Chicken", "Breast (Single-Lobe Portion)", "6 oz Boneless/Skinless IQF"
        if "tender" in n or "fritter" in n or "strip" in n or "breaded" in n:
            return "Center-of-Plate Proteins", "Poultry - Chicken", "Tenderloin / Fritter", "Breaded Raw Tender Strip"
        if "double-lobe" in n or "random" in n or "jumbo" in n or "breast" in n:
            return "Center-of-Plate Proteins", "Poultry - Chicken", "Breast (Random Jumbo CVP)", "Double-Lobe Bulk Utility"
        if "thigh" in n:
            return "Center-of-Plate Proteins", "Poultry - Chicken", "Thigh (Dark Meat)", "Boneless / Skin-On Thigh"
        if "airline" in n or "whole" in n:
            return "Center-of-Plate Proteins", "Poultry - Chicken", "Airline / Whole Bird", "Banquet Airline Cut"
        return "Center-of-Plate Proteins", "Poultry - Chicken", "Specialty Poultry", "Standard Cut"

    if "turkey" in n:
        sub = "Deli Sliced Breast" if "sliced" in n else "Whole Roasting / Smoked Breast"
        spec = "0.7 oz Sliced Oil-Browned" if "sliced" in n else "Hickory Smoked Carving Lobe"
        return "Center-of-Plate Proteins", "Poultry - Turkey", sub, spec

    _is_butcher_burger_rnd = bool(
        re.search(r"\b(?:patty|patties|burger|burgers|80/20|85/15|90/10|73/27)\b", n)
        or (re.search(r"\b(?:rnd|round|rounds)\b", n) and (re.search(r"\b\d+\s*(?:z|oz|#)\b", n) or any(bk in str(vendor or "").lower() for bk in ("beef", "meat", "butcher"))))
    )
    if _is_butcher_burger_rnd or any(k in n for k in ["sirloin", "filet", "tenderloin", "psmo", "ribeye", "lipon", "lip-on", "prime rib", "ny strip", "striploin", "flank", "steak", "brisket", "short rib", "chuck", "roast beef", "beef"]):
        if "filet" in n or "tenderloin" in n or "psmo" in n:
            m_oz = re.search(r"(\d+)\s*oz", n)
            spec = f"{m_oz.group(1)} oz Center-Cut Filet" if m_oz else "Whole PSMO / Filet Tail"
            return "Center-of-Plate Proteins", "Beef", "Tenderloin Primal (PSMO)", spec
        if "ribeye" in n or "prime rib" in n or "rib roast" in n:
            return "Center-of-Plate Proteins", "Beef", "Rib Primal (Ribeye / Prime Rib)", " Export Rib / Steak Cut"
        if "ny strip" in n or "striploin" in n or "new york" in n:
            return "Center-of-Plate Proteins", "Beef", "Short Loin (NY Strip)", "Boneless Strip Steak / Roast"
        if "sirloin" in n:
            return "Center-of-Plate Proteins", "Beef", "Sirloin Primal (Top Butt)", "Center-Cut Raw Sirloin"
        if "short rib" in n or "brisket" in n:
            return "Center-of-Plate Proteins", "Beef", "Chuck & Brisket (Braise/Smoke)", "Bone-In / Boneless Braise"
        if _is_butcher_burger_rnd:
            return "Center-of-Plate Proteins", "Beef", "Burger Patties / Rounds", "8 oz / Portion Burger Patty"
        if "flank" in n:
            return "Center-of-Plate Proteins", "Beef", "Flank / Skirt Steak", "Trimmed Flank Steak"
        if "ground" in n or "chuck" in n or "g beef" in n:
            return "Center-of-Plate Proteins", "Beef", "Ground Beef / Chuck", "80/20 Ground Chuck"
        if "deli" in n or "sliced" in n:
            return "Center-of-Plate Proteins", "Beef", "Deli / Cooked Top Round", "0.5 oz Sliced Roast Beef"
        return "Center-of-Plate Proteins", "Beef", "Beef Utility / Roast", "Standard Cut"

    if any(k in n for k in ["pork", "boston butt", "bacon", "sausage", "ham", "prosciutto", "capicola"]):
        if "shoulder" in n or "butt" in n:
            return "Center-of-Plate Proteins", "Pork", "Shoulder Primal (Boston Butt)", "Raw Smoking / Braising Butt"
        if "loin" in n:
            return "Center-of-Plate Proteins", "Pork", "Loin Primal (Center/Boneless)", "Raw Boneless Carving Loin"
        if "bacon" in n:
            return "Center-of-Plate Proteins", "Pork", "Belly (Cured Bacon)", "13-17 ct Sheet-Pan Layout"
        if "sausage" in n:
            return "Center-of-Plate Proteins", "Pork", "Breakfast Sausage", "0.8 oz Cooked Pork Link"
        if "prosciutto" in n or "capicola" in n:
            return "Center-of-Plate Proteins", "Pork", "Dry-Cured Charcuterie", "Sliced Prosciutto / Capicola"
        if "ham" in n:
            return "Center-of-Plate Proteins", "Pork", "Cured Leg (Buffet Ham)", "Boneless Smoked Flat Ham"
        return "Center-of-Plate Proteins", "Pork", "Pork Specialty", "Standard Cut"

    if any(k in n for k in ["shrimp", "prawn", "salmon", "tilapia", "cod", "halibut", "crab", "lobster", "mahimahi", "scallop"]):
        if "shrimp" in n or "prawn" in n:
            m_ct = re.search(r"\b(u-?\d+|\d{1,2}/\d{1,2})\b", n + " " + p)
            ct_spec = f"{m_ct.group(1).upper()} Count Shrimp" if m_ct else "Peeled & Deveined Tail-On/Off"
            return "Center-of-Plate Proteins", "Seafood & Shellfish", "Shrimp (By Caliber / Count)", ct_spec
        if "salmon" in n:
            return "Center-of-Plate Proteins", "Seafood & Shellfish", "Salmon (Atlantic / King)", "Portion Fillet / Side"
        if "tilapia" in n or "cod" in n or "halibut" in n:
            return "Center-of-Plate Proteins", "Seafood & Shellfish", "Whitefish Fillet", "Boneless Skinless Fillet"
        return "Center-of-Plate Proteins", "Seafood & Shellfish", "Shellfish / Specialty", "Standard Spec"

    # --- 4. DAIRY & CHEESE ---
    if "butter" in n:
        sub = "Unsalted Culinary Butter" if "unsalted" in n else "Salted Table/Solid Butter"
        return "Dairy & Cheese", "Butter & Margarine", sub, "1 lb Solid Print"
    if "cheese" in n or "cheddar" in n or "chevre" in n or "parmesan" in n:
        if "cream" in n:
            return "Dairy & Cheese", "Cheese - Specialty & Cream", "Cream Cheese", "1 oz SS Cup"
        if "chevre" in n or "goat" in n:
            return "Dairy & Cheese", "Cheese - Specialty & Cream", "Goat / Chevre", "Crumbled Tray"
        if "wheel" in n or "grana" in n or "parmesan" in n:
            return "Dairy & Cheese", "Cheese - Specialty & Cream", "Hard Aged Grating", "Grana Padano Quarter Wheel"
        if "smoked cheddar" in n:
            return "Dairy & Cheese", "Cheese - Shredded & Block", "Cheddar", "Smoked Shredded"
        if "50/50" in n or "blend" in n:
            return "Dairy & Cheese", "Cheese - Shredded & Block", "Cheddar/Jack Blend", "50/50 Fancy Shred"
        if "monterey" in n:
            return "Dairy & Cheese", "Cheese - Shredded & Block", "Monterey Jack", "Fancy Shred"
        return "Dairy & Cheese", "Cheese - Shredded & Block", "Cheddar", "Mild Yellow Shred"
    if "ice cream" in n or "gelato" in n or "sorbet" in n:
        return "Dairy & Cheese", "Ice Cream & Frozen Dairy", "Bulk Scoop Tub", "3 Gal Vanilla"
    if any(k in n for k in ["milk", "yogurt", "heavy cream", "heavy whipping", "whipping cream", "half & half", "egg, liquid", "whole egg", "eggs"]):
        sub = "Cultured Yogurt" if "yogurt" in n else "Fluid Milk & Cream"
        spec = "4 oz Greek Vanilla" if "yogurt" in n else ("1 Gal Whole Jug" if "whole" in n else "1/2 Pint 2% Carton")
        return "Dairy & Cheese", "Milk, Cream & Yogurt", sub, spec

    # --- 5. PRODUCE & FROZEN POTATOES ---
    if "potato" in n or "french fries" in n or "french-fry" in n:
        sub = "French Fries" if ("fry" in n or "fries" in n) else "Roasted / Wedge Potatoes"
        spec = "7/16 Straight-Cut Skin-On" if "7/16" in n else ("Fire-Roasted Red Wedge" if "wedge" in n else "Yukon & Red Chunk")
        return "Frozen & Prepared", "Frozen Potatoes & Fries", sub, spec
    if any(k in n for k in ["apple", "pear", "berry", "berries", "melon", "cantaloupe", "honeydew", "pineapple", "lemon", "lime", "orange"]) and not any(ex in n for ex in ["filling", "lemon pepper", "orange pepper", "concentrate", "vinegar", "powder", "seasoning", "rub", "extract"]):
        sub = "Orchard Pome Fruit" if ("apple" in n or "pear" in n) else "Citrus & Berries"
        return "Produce & Fresh", "Fruit - Fresh", sub, str(name).strip()
    if any(k in n for k in ["cabbage", "slaw", "beet", "bean, green", "green bean", "lettuce", "spinach", "arugula", "cauliflower", "spring mix", "asparagus"]):
        sub = "IQF Banquet Vegetables" if "iqf" in n or "frozen" in n else "Fresh Cut / Whole Produce"
        spec = "French-Cut Green Beans" if "bean" in n else ("Fresh Gold Beets" if "beet" in n else "Shredded Slaw Cabbage")
        return "Produce & Fresh", "Vegetables & Greens", sub, spec

    # --- 6. BAKERY & DOUGH ---
    if any(k in n for k in ["bun", "slider", "roll"]) and "cinnamon" not in n:
        return "Bakery & Dough", "Buns, Rolls & Sliders", "Brioche & Dinner Rolls", "Slider Bun"
    if "bread" in n or "toast" in n:
        spec = "13-in Sliced Texas Toast" if "texas" in n else "1-in Sliced Garlic Bread"
        return "Bakery & Dough", "Sliced Bread & Toast", "Frozen Baked Loaves", spec
    if any(k in n for k in ["bagel", "croissant", "pancake", "danish", "cinnamon roll", "cinnamon bun"]):
        sub = "Bagels & Pancakes" if ("bagel" in n or "pancake" in n) else "Laminated Pastries & Rolls"
        return "Bakery & Dough", "Breakfast Bakery & Bagels", sub, str(name).split(",")[0].title()
    if "puff pastry" in n or "dough" in n or "wrapper" in n:
        spec = "Fresh Wonton Wrapper" if "wonton" in n else "5-in Puff Pastry Square"
        return "Bakery & Dough", "Pastry Dough & Shells", " dough & Wrappers", spec
    if "tortilla" in n:
        return "Bakery & Dough", "Tortillas & Wraps", "Pressed Flour Tortillas", "6-in Flour Tortilla"

    # --- 7. DRY GOODS, PIE/BAKING, CONDIMENTS & SPICES ---
    if "creamer" in n or "coffee" in n or bool(re.search(r"\b(?:tea|teas|chai|matcha)\b", n)):
        return "Non-Alcoholic Beverage", "Coffee, Tea & Creamers", "Portion Creamers", "French Vanilla SS Cup"
    if "sugar" in n or "splenda" in n:
        sub = "Portion Packets" if "packet" in n else "Bulk Culinary Sugar"
        return "Dry Goods, Pantry & Spices", "Sugars & Sweeteners", sub, "Cane / Brown / Sucralose"
    if any(k in n for k in ["grits", "rice", "pasta", "spaghetti"]):
        sub = "Corn Grits" if "grits" in n else ("Dry Pasta" if "pasta" in n or "spaghetti" in n else "Parboiled Rice")
        return "Dry Goods, Pantry & Spices", "Grains, Rice, Grits & Pasta", sub, "Bulk Dry Bag"
    if any(k in n for k in ["pumpkin", "filling, apple", "pie filling", "cake base", "flour mix", "chocolate", "cocoa", "couverture"]):
        sub = "Fruit & Pumpkin Fillings" if ("pumpkin" in n or "filling" in n) else "Dry Baking Mixes"
        spec = "#10 Solid-Pack Pumpkin" if "pumpkin" in n else ("19 lb Apple Pie Filling" if "filling" in n else "Spiced Cake Base")
        return "Dry Goods, Pantry & Spices", "Pie Fillings, Fruit & Baking", sub, spec
    if any(k in n for k in ["ketchup", "mayonnaise", "mayo", "mustard", "worcestershire", "sauce", "gravy"]) and "mustard powder" not in n and "ground mustard" not in n:
        sub = "Portion Packets & Pouches" if "ss pouch" in n or "dispenser" in n else "Bulk Jugs & Mixes"
        return "Dry Goods, Pantry & Spices", "Sauces, Condiments & Dressings", sub, str(name).split(",")[0].title()
    if any(k in n for k in ["walnut", "pecan", "almond"]):
        return "Dry Goods, Pantry & Spices", "Nuts & Dried Fruit", "Shelled Tree Nuts", "Unsalted Walnut Pieces"
    if "onion, fried" in n:
        return "Dry Goods, Pantry & Spices", "Spices, Rubs & Dry Mixes", "Dry Toppings", "Crispy Fried Onions"

    return "Dry Goods, Pantry & Spices", "Spices, Rubs & Dry Mixes", "Spices & Dry Bases", "Dry Mix / Spice Base"


def classify_ingredient_taxonomy(name: str, vendor: str = "", pack_str: str = "") -> Tuple[str, str, str]:
    """3-tuple wrapper preserved for backwards compatibility across external callers."""
    dept, fam, _sub, spec = classify_ingredient_taxonomy_v3(name, vendor, pack_str)
    return dept, fam, spec


def get_standard_culinary_yield(
    name: str, department: str = "", canonical_family: str = "", cut_spec: str = ""
) -> float:
    """
    Returns PlateSigma™'s built-in culinary & mixology baseline yield % for any SKU so
    raw butcher trim/cook shrink (e.g., Pork Shoulder 70%, Pork Loin 80%, Ground Chuck 82%,
    Sirloin 88%, Fresh Apples 85%, Pears 82%, Cabbage 90%, Poured Liquor/Wine/Kegs 95%)
    is always protected and recoverable with one click!
    """
    n = str(name).lower()
    fam = str(canonical_family)
    dept = str(department)

    # Bar & Mixology Standards
    if dept.startswith("Bar:"):
        if fam in [
            "Beer - Domestic Case",
            "Beer - Craft / Import Case",
            "Hard Seltzer & RTD",
            "Club Soda, Tonic & Ginger Beer",
        ]:
            return 100.0
        if fam == "Bar Mixers, Syrups & Bitters":
            return 98.0
        return 95.0  # 5% pour/foam allowance on poured spirits, wine & draft kegs

    # Specific Protein Butcher / Cooking Yields (100% Editable per SKU in Smart Vault!)
    if ("tenderloin" in n or "psmo" in n) and not re.search(r"\b\d+(?:\.\d+)?\s*oz\b", n) and "portion" not in n:
        return 62.5  # 37.5% real-world butcher trim on whole PSMO tenderloins (silver-skin, side chain, tail & hammerhead head-wing loss -> 60-65% usable flat steaks)
    if ("pork" in n and ("shoulder" in n or "butt" in n)):
        return 70.0  # 30% fat-cap & smoke shrink
    if "pork loin" in n and "raw" in n:
        return 80.0  # 20% silver-skin & roast loss
    if "ground chuck" in n or "80/20" in n:
        return 82.0  # 18% render loss
    if "sirloin" in n and "raw" in n:
        return 88.0  # 12% trim/sear loss
    if "chicken" in n and ("random" in n or "double-lobe" in n or "cvp" in n):
        return 92.0  # 8% trim loss on random CVP jumbo breasts (vs 100% on pre-portioned 6 oz IQF)

    # Fresh Whole Produce Prep Yields
    if "apple" in n and "fresh" in n:
        return 85.0
    if "pear" in n and "fresh" in n:
        return 82.0
    if "cabbage" in n or "slaw" in n:
        return 90.0
    if "beet" in n and "fresh" in n:
        return 85.0

    return 100.0


def apply_family_and_inline_yield_updates(
    db_data: Dict[str, Any],
    *,
    original_rows: List[Dict[str, Any]],
    edited_rows: List[Dict[str, Any]],
    override_family_yield: bool = False,
    bulk_family_yield_pct: float = 100.0,
    orig_avg_family_yield_pct: float = 100.0,
    bulk_spike_alert_pct: float = 5.0,
    orig_avg_spike_alert_pct: float = 5.0,
) -> Dict[str, Any]:
    """
    Unified save engine for The Pantry's `⚖️ Yields, Spikes & Quick Cost Check` tab:
      - Honors any inline per-SKU `Current Yield %` or `Spike Alert %` edits made directly in the table
      - When `override_family_yield=True`, applies `bulk_family_yield_pct` to all untouched SKUs in the family
      - When `bulk_spike_alert_pct` is modified from the family average, applies it to untouched SKUs in the family
    """
    orig_by_sku = {str(r.get("SKU", "")).strip(): r for r in (original_rows or []) if str(r.get("SKU", "")).strip()}
    edit_by_sku = {str(r.get("SKU", "")).strip(): r for r in (edited_rows or []) if str(r.get("SKU", "")).strip()}
    target_skus = set(orig_by_sku.keys()) | set(edit_by_sku.keys())

    bulk_spike_changed = abs(float(bulk_spike_alert_pct) - float(orig_avg_spike_alert_pct)) > 0.01
    updated_count = 0
    inline_yield_edits = 0
    inline_spike_edits = 0

    for ing in db_data.get("ingredients", []):
        sk = str(ing.get("sku", "")).strip()
        if sk not in target_skus:
            continue
        o_rw = orig_by_sku.get(sk) or {}
        e_rw = edit_by_sku.get(sk) or {}

        o_y = round(float(o_rw.get("Current Yield %", ing.get("yield_pct", 100.0)) or 100.0), 1)
        e_y = round(float(e_rw.get("Current Yield %", o_y) or o_y), 1)
        o_s = round(float(o_rw.get("Spike Alert %", ing.get("spike_alert_pct", 5.0)) or 5.0), 1)
        e_s = round(float(e_rw.get("Spike Alert %", o_s) or o_s), 1)

        row_y_edited = abs(e_y - o_y) > 0.01
        row_s_edited = abs(e_s - o_s) > 0.01

        new_y = o_y
        if row_y_edited:
            new_y = max(1.0, min(100.0, e_y))
            inline_yield_edits += 1
        elif override_family_yield:
            new_y = max(1.0, min(100.0, round(float(bulk_family_yield_pct), 1)))

        new_s = o_s
        if row_s_edited:
            new_s = max(1.0, min(50.0, e_s))
            inline_spike_edits += 1
        elif bulk_spike_changed or (not row_y_edited):
            # Apply family spike alert when changed (or on pure bulk save)
            if bulk_spike_changed:
                new_s = max(1.0, min(50.0, round(float(bulk_spike_alert_pct), 1)))

        ing["yield_pct"] = float(new_y)
        ing["spike_alert_pct"] = float(new_s)
        updated_count += 1

    return {
        "updated_count": updated_count,
        "inline_yield_edits": inline_yield_edits,
        "inline_spike_edits": inline_spike_edits,
        "applied_bulk_yield": bool(override_family_yield),
        "applied_bulk_spike": bool(bulk_spike_changed),
    }


def restore_family_builtin_yields(
    db_data: Dict[str, Any],
    target_skus: List[str],
) -> int:
    """Restores PlateSigma's built-in culinary/mixology standard yields for the specified family SKUs."""
    sku_set = {str(s).strip() for s in (target_skus or []) if str(s).strip()}
    restored = 0
    for ing in db_data.get("ingredients", []):
        if str(ing.get("sku", "")).strip() in sku_set:
            ing["yield_pct"] = get_standard_culinary_yield(
                ing.get("name", ""),
                ing.get("department", ""),
                ing.get("canonical_family", ""),
                ing.get("cut_spec", ""),
            )
            restored += 1
    return restored


def score_vault_search_item(ing: Dict[str, Any], raw_query: str) -> float:
    """
    Precision Ranked Search Engine for Master Ingredient Vault:
      - Pure Numeric / SKU-Style Guard: If the entire query is numeric (e.g., '21', '600411', '8001'),
        it searches ONLY the SKU column (exact, prefix, or numeric-part match) so pack sizes like '210/.38 OZ' never leak in!
      - Multi-word queries (e.g., 'chicken 6 oz' or '16/20 shrimp') still match across description/spec with AND logic.
      - Ranks SKU & Lead-Noun hits #1 above secondary modifier hits.
    """
    q = raw_query.strip().lower()
    if not q:
        return 1.0

    sku = str(ing.get("sku", "")).lower().strip()
    sku_digits = re.sub(r"[^0-9]", "", sku)

    # Pure numeric search (e.g., '21' or '657288') -> STRICT SKU-ONLY SEARCH!
    if re.fullmatch(r"\d+", q):
        if sku == q:
            return 200.0
        if sku.startswith(q) or sku_digits.startswith(q):
            return 160.0
        if q in sku:
            return 120.0
        return 0.0

    tokens = [t for t in re.findall(r"[a-z0-9.#/]+", q) if t]
    if not tokens:
        return 1.0

    name = str(ing.get("name", "")).lower()
    invoice_raw = str(ing.get("vendor_invoice_desc", "")).lower()
    lead_noun = name.split(",")[0].strip()
    vendor = str(ing.get("vendor", "")).lower()
    brand = str(ing.get("brand", "")).lower()
    primal = str(ing.get("primal_subgroup", "")).lower()
    spec = str(ing.get("cut_spec", "")).lower()
    pack = str(ing.get("pack_size_str", "")).lower()
    fam = str(ing.get("canonical_family", "")).lower()

    primary_blob = f"{name} {invoice_raw} {sku} {vendor} {brand} {primal} {spec} {pack}"
    primary_words = re.findall(r"[a-z0-9.#/]+", primary_blob)
    fam_words = re.findall(r"[a-z0-9.#/]+", fam)

    total_score = 0.0
    for tok in tokens:
        expanded = [tok] + CULINARY_SYNONYMS.get(tok, [])
        tok_score = 0.0

        for cand in expanded:
            if sku == cand or sku.startswith(cand):
                tok_score = max(tok_score, 120.0)
            if lead_noun == cand or lead_noun.startswith(cand):
                tok_score = max(tok_score, 100.0)
            if any(w == cand or w.startswith(cand) for w in re.findall(r"[a-z0-9.#]+", name)):
                tok_score = max(tok_score, 75.0)
            elif cand in name and len(cand) >= 4:
                tok_score = max(tok_score, 55.0)

            if any(w == cand or w.startswith(cand) for w in primary_words):
                tok_score = max(tok_score, 45.0)
            elif len(tokens) >= 2 and any(w == cand or w.startswith(cand) for w in fam_words):
                # Allow multi-word queries like 'canned tomato' or 'shredded cheese' to leverage family words
                tok_score = max(tok_score, 25.0)

        if tok_score == 0.0:
            # Hard AND gate: if ANY token fails to match, exclude this item completely!
            return 0.0
        total_score += tok_score

    if q in name:
        total_score += 30.0
    return total_score


def find_smart_sorted_candidates(
    db_data: Dict[str, Any], query_text: str, top_k: int = 5
) -> List[Dict[str, Any]]:
    """
    Smart-Sorting Resolver for Recipe & BEO Ingestion:
    1. Classifies the free-text ingredient line (e.g., '6 oz boneless chicken breast', 'canola oil', '8 cups mayo') into its Canonical Family.
    2. Expands synonyms & singular stems, rewards exact cut/portion matches, and penalizes single-serve (SS) condiment packets
       when matching bulk back-of-house kitchen ingredients!
    """
    if not query_text or not query_text.strip():
        return []
    q_low = query_text.lower().strip()
    target_dept, target_fam, target_spec = classify_ingredient_taxonomy(query_text)
    raw_tokens = set(re.findall(r"[a-z0-9.]+", q_low))
    q_tokens = set(raw_tokens)
    for rt in list(raw_tokens):
        if rt.endswith("oes"):
            q_tokens.add(rt[:-2])
        elif rt.endswith("ies") and len(rt) > 4:
            q_tokens.add(rt[:-3] + "y")
        elif rt.endswith("s") and len(rt) > 3:
            q_tokens.add(rt[:-1])
        for syn in CULINARY_SYNONYMS.get(rt, []):
            q_tokens.update(re.findall(r"[a-z0-9.]+", syn))

    wants_single_serve = any(k in q_low for k in ["packet", "pouch", "ss ", "individual", "portion cup"])
    scored = []

    for ing in db_data.get("ingredients", []):
        if is_non_food_item(ing) or bool(ing.get("is_archived", False)):
            continue
        i_dept = ing.get("department") or ""
        i_fam = ing.get("canonical_family") or ""
        i_spec = ing.get("cut_spec") or ""
        if not i_fam:
            i_dept, i_fam, i_spec = classify_ingredient_taxonomy(
                ing.get("name", ""), ing.get("vendor", ""), ing.get("pack_size_str", "")
            )

        score = 0.0
        if i_fam == target_fam:
            score += 50.0
        elif i_dept == target_dept:
            score += 20.0

        if i_spec == target_spec:
            score += 35.0

        cand_blob = f"{ing.get('name', '')} {ing.get('vendor_invoice_desc', '')} {ing.get('primal_subgroup', '')} {i_fam} {i_spec} {ing.get('pack_size_str', '')}".lower()
        c_tokens = set(re.findall(r"[a-z0-9.]+", cand_blob))
        overlap = q_tokens.intersection(c_tokens)
        score += len(overlap) * 10.0

        # Penalize Single-Serve (SS Pouch / Packet / Cup) items when matching bulk culinary recipe ingredients!
        if not wants_single_serve and any(ss in cand_blob for ss in ["ss pouch", "ss packet", "ss plastic cup", "2000 ea", "500/2 ea"]):
            score -= 35.0
        ing_nm_low = f"{ing.get('name', '')} {ing.get('vendor_invoice_desc', '')}".lower()
        if "sugar" in q_low:
            if "brown" not in q_low and "brown" in ing_nm_low:
                score -= 25.0
            if "powder" not in q_low and "10x" not in q_low and ("powdered" in ing_nm_low or "confectioner" in ing_nm_low):
                score -= 25.0
        if "chicken" in q_low and not any(k in q_low for k in ("tender", "strip", "nugget", "wing", "breaded", "crispy", "fried", "thigh", "drum", "leg", "stock", "broth", "base", "soup")):
            if any(k in ing_nm_low for k in ("tender", "nugget", "breaded", "wing", "patty", "fritter")):
                score -= 45.0
            elif "breast" in ing_nm_low or "double lobe" in ing_nm_low or "lobe" in ing_nm_low:
                score += 30.0

        # Explicit portion weight guard (e.g. '6 oz' in query matches '6 oz' in SKU)
        m_oz = re.search(r"(\d+(?:\.\d+)?)\s*oz", q_low)
        if m_oz and f"{m_oz.group(1)} oz" in cand_blob:
            score += 25.0

        if score > 0:
            scored.append((score, ing, i_dept, i_fam, i_spec))

    scored.sort(key=lambda x: x[0], reverse=True)
    return [
        {
            "score": round(sc, 1),
            "sku": item.get("sku", ""),
            "name": item.get("name", ""),
            "vendor": item.get("vendor", ""),
            "department": dpt,
            "canonical_family": fam,
            "cut_spec": spc,
            "pack_size_str": item.get("pack_size_str", ""),
            "price": item.get("price", 0.0),
        }
        for sc, item, dpt, fam, spc in scored[:top_k]
    ]


def normalize_unit(raw_u: str) -> str:
    u = str(raw_u).upper().strip()
    if u in ["LB", "LBS", "LBA", "#", "POUND", "POUNDS"]:
        return "lb"
    if u in ["OZ", "OZS", "OUNCE", "OUNCES"]:
        return "oz"
    if u in ["FLOZ", "FL OZ"]:
        return "fl oz"
    if u == "ML":
        return "ml"
    if u in ["L", "LTR", "LITER", "LT"]:
        return "l"
    if u in ["GA", "GAL", "GALS", "GALLON"]:
        return "gal"
    if u in ["QT", "QTS", "QUART"]:
        return "qt"
    if u in ["PT", "PTS", "PINT"]:
        return "pt"
    if u in ["G", "GM", "GR", "GRAM", "GRAMS"]:
        return "g"
    if u in ["KG", "KGS", "KILO"]:
        return "kg"
    return "each"


def parse_usf_pack_size(pack_str: str) -> Tuple[str, float, str, str]:
    """
    Universal Food & Beverage Pack-Size Parser:
    Supports #10 cans, triple packs (2/12/12 OZ), catch-weight ranges (2/8-11 LBA),
    liquor/wine cases (6/1 L -> 202.88 fl oz, 12/750 ML -> 304.33 fl oz, 6/750 ML -> 152.16 fl oz),
    and draft beer kegs (1/2 BBL -> 1984 fl oz / 15.5 gal, 1/6 BBL -> 660.48 fl oz / 5.16 gal).
    """
    if not pack_str or str(pack_str).strip().lower() == "nan":
        return "1/EA", 1.0, "each", "1 each"
    s = str(pack_str).upper().strip()

    # Draft Beer Kegs: 1/2 BBL (15.5 gal = 1,984 fl oz) & 1/6 BBL Sixtel (5.16 gal = 660.48 fl oz) & 1/4 BBL (7.75 gal)
    if "1/2 BBL" in s or "HALF BBL" in s or "15.5 GAL" in s:
        return s, 1984.0, "fl oz", "1 × 1/2 BBL Keg (15.5 gal) = 1,984 fl oz"
    if "1/6 BBL" in s or "SIXTEL" in s or "5.16 GAL" in s:
        return s, 660.48, "fl oz", "1 × 1/6 BBL Sixtel (5.16 gal) = 660.48 fl oz"
    if "1/4 BBL" in s or "QUARTER BBL" in s or "7.75 GAL" in s:
        return s, 992.0, "fl oz", "1 × 1/4 BBL Pony Keg (7.75 gal) = 992 fl oz"

    # #10 Cans
    m_can = re.search(r"(\d+)\s*/\s*#?\s*10\s*(?:CAN|CN)?", s)
    if m_can and ("#10" in s or "10 CAN" in s or "10 CN" in s):
        packs = float(m_can.group(1))
        tot = round(packs * 104.0, 2)
        return s, tot, "oz", f"{int(packs)} × #10 Can (104 oz) = {tot:g} oz"

    # Triple Packs (e.g., 2/12/12 OZ)
    m_triple = re.search(
        r"(\d+)\s*/\s*(\d+)\s*/\s*(\d+(?:\.\d+)?|\.\d+)\s*(LB|LBS|LBA|#|OZ|OZS|FLOZ|FL OZ|ML|L|LT|LTR|GA|GAL|QT|PT|KG|G|CT|EA|PC|PK)",
        s,
    )
    if m_triple:
        p1, p2, sz = float(m_triple.group(1)), float(m_triple.group(2)), float(m_triple.group(3))
        unit = normalize_unit(m_triple.group(4))
        tot = round(p1 * p2 * sz, 2)
        return s, tot, unit, f"{int(p1)} × {int(p2)} × {sz:g} {unit} = {tot:g} {unit}"

    # Catch-Weight Ranges (e.g., 2/8-11 LBA)
    m_range = re.search(r"(\d+)\s*/\s*(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)\s*([A-Z#]+)", s)
    if m_range:
        packs = float(m_range.group(1))
        avg_s = (float(m_range.group(2)) + float(m_range.group(3))) / 2.0
        unit = normalize_unit(m_range.group(4))
        tot = round(packs * avg_s, 2)
        return s, tot, unit, f"{int(packs)} × {avg_s:g} {unit} (avg) = {tot:g} {unit}"

    # Standard Multi-Pack (including US Foods 6/1L, 12/750ML, 24/12OZ AND Sysco 12-3 LB, 6 X 19 OZ!)
    m = re.search(
        r"(\d+)\s*[/X\-]\s*(\d+(?:\.\d+)?|\.\d+)\s*(LB|LBS|LBA|#|OZ|OZS|FLOZ|FL OZ|ML|L|LT|LTR|LITER|GA|GAL|GALS|QT|QTS|PT|PTS|KG|KGS|G|GM|GR|CT|EA|EACH|PC|PK|BTL)",
        s,
    )
    if m:
        packs = float(m.group(1))
        size = float(m.group(2))
        unit = normalize_unit(m.group(3))
        if unit in ["ml", "l"]:
            fl_oz_each = size * UNIT_TO_OZ[unit]
            tot_fl_oz = round(packs * fl_oz_each, 2)
            return s, tot_fl_oz, "fl oz", f"{int(packs)} × {size:g} {unit.upper()} ({fl_oz_each:.2f} fl oz) = {tot_fl_oz:g} fl oz"
        tot = round(packs * size, 2)
        return s, tot, unit, f"{int(packs)} × {size:g} {unit} = {tot:g} {unit}"

    # Slash-Separated Single/Bulk Pack (e.g., '1/LB', '25/LB', '40/LB', '192/EACH', '1/GA') OR Space-Separated ('25 LB', '750 ML')!
    m2 = re.search(
        r"(\d+(?:\.\d+)?|\.\d+)\s*(?:[/X\-]\s*)?(LB|LBS|LBA|#|OZ|OZS|FLOZ|FL OZ|ML|L|LT|LTR|LITER|GA|GAL|GALS|QT|QTS|PT|PTS|KG|KGS|G|GM|GR|CT|EA|EACH|PC)\b",
        s,
    )
    if m2:
        val = float(m2.group(1))
        unit = normalize_unit(m2.group(2))
        if unit in ["ml", "l"]:
            tot_fl_oz = round(val * UNIT_TO_OZ[unit], 2)
            return s, tot_fl_oz, "fl oz", f"1 × {val:g} {unit.upper()} = {tot_fl_oz:g} fl oz"
        tot = round(val, 2)
        return s, tot, unit, f"{tot:g} {unit}"

    return s, 1.0, "each", "1 each"


def auto_detect_row_pack_size(row: Any, selected_pack_col: str, cols: List[str]) -> Tuple[str, float, str, str]:
    if selected_pack_col != "(Auto-Detect Across Row)" and selected_pack_col in row:
        p_str, qty, unit, expl = parse_usf_pack_size(str(row[selected_pack_col]).strip())
        if expl != "1 each":
            return p_str, qty, unit, expl

    pack_cols = [c for c in cols if "pack" in str(c).lower() and "size" not in str(c).lower()]
    size_cols = [c for c in cols if "size" in str(c).lower() and "pack" not in str(c).lower()]
    if pack_cols and size_cols:
        p_str, qty, unit, expl = parse_usf_pack_size(f"{row[pack_cols[0]]}/{row[size_cols[0]]}")
        if expl != "1 each":
            return p_str, qty, unit, expl

    for c in cols:
        cell_val = str(row[c]).strip()
        if re.search(
            r"(?:\d+\s*[/X]\s*(?:\d+(?:\.\d+)?|\.\d+|#10)\s*(?:LB|LBS|LBA|#|OZ|OZS|FLOZ|GA|GAL|QT|PT|KG|G|CT|EA|CN|ML|L|LT)|1/[246]\s*BBL|\d+\s*ML)",
            cell_val.upper(),
        ):
            p_str, qty, unit, expl = parse_usf_pack_size(cell_val)
            if expl != "1 each":
                return p_str, qty, unit, expl

    return "1/EA", 1.0, "each", "1 each (No pack string detected)"


def calculate_plated_preset_counts(
    guaranteed_guests: int,
    rounds_of: int = 10,
    unpreset_reserved_tables: int = 0,
    comp_performer_meals: int = 0,
) -> Dict[str, int]:
    gtd = max(0, int(guaranteed_guests))
    if rounds_of and rounds_of > 1:
        total_tables = math.ceil(gtd / float(rounds_of))
        dressed_chairs = total_tables * rounds_of
        if unpreset_reserved_tables > 0 and dressed_chairs - (unpreset_reserved_tables * rounds_of) >= gtd - rounds_of:
            preset_qty = max(0, dressed_chairs - (unpreset_reserved_tables * rounds_of))
        else:
            preset_qty = dressed_chairs
    else:
        total_tables = 0
        preset_qty = gtd

    hot_entree_qty = gtd + max(0, int(comp_performer_meals))
    return {
        "guaranteed_guests": gtd,
        "comp_meals": int(comp_performer_meals),
        "hot_entree_prep_qty": hot_entree_qty,
        "total_guest_tables": total_tables,
        "rounds_of": rounds_of,
        "unpreset_reserved_tables": unpreset_reserved_tables,
        "preset_salad_dessert_qty": preset_qty,
        "empty_chair_overage": max(0, preset_qty - gtd),
    }


def calculate_buffet_protein_split_pct(
    num_proteins: int, custom_dual_pct: float = 75.0, custom_triple_pct: float = 60.0
) -> float:
    if num_proteins <= 1:
        return 100.0
    if num_proteins == 2:
        return custom_dual_pct
    return custom_triple_pct


def decompose_inclusive_price(
    inclusive_price: float,
    rates: Optional[Dict[str, float]] = None,
    is_alcohol: bool = False,
) -> Dict[str, float]:
    r = rates or DEFAULT_BILLING_RATES
    svc_total_pct = r["staff_gratuity_pct"] + r["house_admin_pct"] + r["event_house_pct"]
    svc_mult = 1.0 + (svc_total_pct / 100.0)
    tax_pct = r["sales_tax_pct"] + (r["liquor_extra_tax_pct"] if is_alcohol else 0.0)
    tax_mult = 1.0 + (tax_pct / 100.0)
    combined_divisor = svc_mult * tax_mult
    net_base = round(inclusive_price / combined_divisor, 2) if combined_divisor > 0 else inclusive_price
    svc_dollars = round(net_base * (svc_total_pct / 100.0), 2)
    staff_tip_dollars = round(net_base * (r["staff_gratuity_pct"] / 100.0), 2)
    house_retained_dollars = round(svc_dollars - staff_tip_dollars, 2)
    tax_dollars = round(inclusive_price - net_base - svc_dollars, 2)
    return {
        "inclusive_total": round(inclusive_price, 2),
        "net_base_revenue": net_base,
        "staff_gratuity": staff_tip_dollars,
        "house_retained_charges": house_retained_dollars,
        "taxes": tax_dollars,
    }


def calculate_banquet_billing_summary(
    food_revenue: float,
    bev_revenue: float = 0.0,
    av_revenue: float = 0.0,
    bartender_fees: float = 0.0,
    attendant_fees: float = 0.0,
    room_rental: float = 0.0,
    cash_bar_revenue: float = 0.0,
    cash_bar_card_tip_pct: float = 18.0,
    inhouse_staff_hours: float = 40.0,
    temp_labor_hours: float = 0.0,
    tax_exempt: bool = False,
    rates: Optional[Dict[str, float]] = None,
) -> Dict[str, float]:
    """
    DoubleTree Tulsa F&B Director Verified Payroll & Billing Engine:
      a) Cash Bar POS credit-card tips go 100% directly to the assigned bartender(s) on payroll (excluded from house pool).
      b) 12.88% Staff Gratuity Pool splits strictly by hours: Temp Agency hours are carved off the top and retained
         by the House to offset temp labor invoices; remaining Net Staff Pool splits evenly per hour among in-house staff.
      c) Bartender Fees ($150) & Action-Station Chef Attendant Fees ($150) stay 100% with the House (taxable).
    """
    r = {**DEFAULT_BILLING_RATES, **(rates or {})}
    fb_subtotal = food_revenue + bev_revenue
    all_revenue_pre_svc = fb_subtotal + av_revenue + room_rental

    gross_staff_gratuity = round(all_revenue_pre_svc * (r["staff_gratuity_pct"] / 100.0), 2)
    house_admin = round(all_revenue_pre_svc * (r["house_admin_pct"] / 100.0), 2)
    event_house_fb = round(fb_subtotal * (r["event_house_pct"] / 100.0), 2)

    # Rule B: Hourly Tip Pool & Temp-Labor House Carve-Out
    tot_hours = max(0.0, float(inhouse_staff_hours)) + max(0.0, float(temp_labor_hours))
    if tot_hours > 0:
        hourly_tip_rate = gross_staff_gratuity / tot_hours
        temp_labor_house_carveout = round(max(0.0, float(temp_labor_hours)) * hourly_tip_rate, 2)
        net_inhouse_staff_pool = round(gross_staff_gratuity - temp_labor_house_carveout, 2)
        hourly_tip_rate = round(hourly_tip_rate, 2)
    else:
        hourly_tip_rate = 0.0
        temp_labor_house_carveout = 0.0
        net_inhouse_staff_pool = gross_staff_gratuity

    # Rule C: Bartender + Action Station Attendant Fees stay 100% with House
    total_specialist_fees = round(float(bartender_fees) + float(attendant_fees), 2)
    total_house_retained = round(
        house_admin + event_house_fb + total_specialist_fees + temp_labor_house_carveout, 2
    )

    # Rule A: Cash Bar Card Tips -> Direct to Assigned Bartender(s)
    assigned_bartender_direct_tips = round(max(0.0, float(cash_bar_revenue)) * (float(cash_bar_card_tip_pct) / 100.0), 2)

    taxable_base = all_revenue_pre_svc + gross_staff_gratuity + house_admin + event_house_fb + total_specialist_fees
    sales_tax = 0.0 if tax_exempt else round(taxable_base * (r["sales_tax_pct"] / 100.0), 2)
    liquor_tax = 0.0 if tax_exempt else round(bev_revenue * (r["liquor_extra_tax_pct"] / 100.0), 2)

    grand_total = round(taxable_base + sales_tax + liquor_tax, 2)
    return {
        "food_revenue": round(food_revenue, 2),
        "bev_revenue": round(bev_revenue, 2),
        "cash_bar_revenue": round(cash_bar_revenue, 2),
        "av_revenue": round(av_revenue, 2),
        "bartender_fees": round(bartender_fees, 2),
        "attendant_fees": round(attendant_fees, 2),
        "total_specialist_fees_house": total_specialist_fees,
        "room_rental": round(room_rental, 2),
        "staff_gratuity_pool": gross_staff_gratuity,
        "temp_labor_tip_carveout_house": temp_labor_house_carveout,
        "net_inhouse_staff_tip_pool": net_inhouse_staff_pool,
        "inhouse_hourly_tip_rate": hourly_tip_rate,
        "assigned_bartender_direct_card_tips": assigned_bartender_direct_tips,
        "house_admin_retained": house_admin,
        "event_house_fb_retained": event_house_fb,
        "total_house_service_retained": total_house_retained,
        "sales_tax": sales_tax,
        "liquor_tax": liquor_tax,
        "client_grand_total": grand_total,
    }


def calc_hours_between(start_str: str, end_str: str, default_hrs: float = 2.5) -> float:
    def _to_mins(ts: str) -> Optional[int]:
        if not ts:
            return None
        clean = re.sub(r"\s+", " ", ts.strip().upper().replace(".", ""))
        for fmt in ["%I:%M %p", "%I:%M%p", "%I %p", "%I%p"]:
            try:
                dt = datetime.strptime(clean, fmt)
                return dt.hour * 60 + dt.minute
            except ValueError:
                continue
        return None

    m1, m2 = _to_mins(start_str), _to_mins(end_str)
    if m1 is None or m2 is None:
        return default_hrs
    diff = m2 - m1
    if diff <= 0:
        diff += 24 * 60
    hrs = round(diff / 60.0, 2)
    return hrs if 0.25 <= hrs <= 12.0 else default_hrs


def calculate_projected_beverage_revenue(
    guests: int,
    bar_hours: float,
    bar_type: str,
    drink_prices: List[Dict[str, Any]],
    hr1_drinks: float = 2.0,
    addl_hr_drinks: float = 1.0,
) -> Dict[str, float]:
    if bar_type == "None" or guests <= 0 or bar_hours <= 0:
        return {
            "bar_hours": 0.0,
            "drinks_per_guest": 0.0,
            "total_drinks": 0.0,
            "avg_drink_price": 0.0,
            "projected_bev_revenue": 0.0,
        }

    if bar_hours <= 1.0:
        drinks_pp = round(hr1_drinks * bar_hours, 2)
    else:
        drinks_pp = round(hr1_drinks + (bar_hours - 1.0) * addl_hr_drinks, 2)

    core_prices = [float(d["price"]) for d in drink_prices if 4.5 <= float(d.get("price", 0)) <= 18.0]
    if core_prices:
        avg_price = round(sum(core_prices) / len(core_prices), 2)
    else:
        avg_price = 8.50 if "Hosted" in bar_type else 10.50

    total_drinks = round(guests * drinks_pp, 1)
    proj_rev = round(total_drinks * avg_price, 2)
    return {
        "bar_hours": round(bar_hours, 2),
        "drinks_per_guest": drinks_pp,
        "total_drinks": total_drinks,
        "avg_drink_price": avg_price,
        "projected_bev_revenue": proj_rev,
    }


def calculate_mixology_pour_metrics(
    db_data: Dict[str, Any],
    ing_name: str,
    pour_fl_oz: float = 1.5,
    sell_price: float = 10.0,
) -> Dict[str, float]:
    """Calculates exact pour cost ($), pours per case/bottle, pour cost %, and gross margin per drink."""
    ing = get_ingredient_obj(db_data, ing_name)
    if not ing:
        return {"ep_cost_per_fl_oz": 0.0, "pour_cost_dollars": 0.0, "pour_cost_pct": 0.0, "gross_margin": 0.0, "pours_per_pack": 0.0}

    ep_oz_cost = get_ingredient_cost_per_oz(db_data, ing_name, apply_yield=True)
    pour_cost = round(ep_oz_cost * float(pour_fl_oz), 3)
    pour_pct = round((pour_cost / float(sell_price)) * 100.0, 1) if sell_price > 0 else 0.0

    _, pq, pu, expl = parse_usf_pack_size(ing.get("pack_size_str", "1/EA"))
    if expl == "1 each":
        pq = float(ing.get("pack_qty", 1.0))
        pu = ing.get("pack_unit", "fl oz")
    total_pack_oz = pq * UNIT_TO_OZ.get(pu, 1.0)
    usable_oz = total_pack_oz * (float(ing.get("yield_pct", 95.0)) / 100.0)
    pours_per_pack = round(usable_oz / float(pour_fl_oz), 1) if pour_fl_oz > 0 else 0.0

    return {
        "ep_cost_per_fl_oz": round(ep_oz_cost, 4),
        "pour_cost_dollars": round(pour_cost, 2),
        "pour_cost_pct": pour_pct,
        "gross_margin": round(float(sell_price) - pour_cost, 2),
        "pours_per_pack": pours_per_pack,
    }


def format_short_beo_date(event_date_str: str) -> str:
    if not event_date_str or not event_date_str.strip():
        return "TBD"
    s = event_date_str.strip()
    clean_d = re.sub(r"^[A-Za-z]+,\s*", "", s)
    for fmt in ["%B %d, %Y", "%b %d, %Y", "%m/%d/%Y", "%Y-%m-%d", "%m/%d/%y"]:
        try:
            dt = datetime.strptime(clean_d, fmt)
            return dt.strftime("%m/%d/%y")
        except ValueError:
            continue
    return s[:12]


def format_concise_event_type(service_style: str) -> str:
    low = service_style.lower()
    if "plated" in low:
        return "Plated"
    if "carving" in low or "action" in low:
        return "Carving / Action"
    if "reception" in low or "hors" in low:
        return "Reception"
    if "buffet" in low:
        return "Buffet"
    if "beverage" in low or "bar only" in low:
        return "Bar Only"
    if "meeting" in low or "av only" in low:
        return "AV / Meeting"
    if "storage" in low or "no food" in low:
        return "Storage / Hold"
    return service_style


def get_ingredient_obj(
    db_data: Dict[str, Any], ing_name: str = "", sku: str = ""
) -> Optional[Dict[str, Any]]:
    """
    Immutable SKU-First Resolver:
      1) Matches exact SKU first (so renaming 'CHICKEN, TENDER...' -> 'Chicken Tenders' never breaks a single recipe!).
      2) Falls back to current display `name` OR original `vendor_invoice_desc` for legacy/unlinked items.
    """
    ings = db_data.get("ingredients", [])
    if sku and str(sku).strip():
        s_clean = str(sku).strip()
        by_sku = next((i for i in ings if str(i.get("sku", "")).strip() == s_clean), None)
        if by_sku:
            return by_sku
    if ing_name:
        by_name = next((i for i in ings if i.get("name") == ing_name), None)
        if by_name:
            return by_name
        return next((i for i in ings if i.get("vendor_invoice_desc") == ing_name), None)
    return None


def propagate_sku_renames(db_data: Dict[str, Any]) -> int:
    """
    Auto-propagates any friendly chef name changes in the Vault across all Sub-Recipes and Plated/Cocktail Recipes
    via immutable SKU links (and stamps missing SKUs onto legacy recipe lines automatically!).
    """
    ings = db_data.get("ingredients", [])
    by_sku = {str(i.get("sku", "")).strip(): i for i in ings if str(i.get("sku", "")).strip()}
    by_old_desc = {str(i.get("vendor_invoice_desc", "")): i for i in ings if i.get("vendor_invoice_desc")}
    by_cur_name = {str(i.get("name", "")): i for i in ings if i.get("name")}

    updated_refs = 0
    for collection_key in ("sub_recipes", "plated_recipes"):
        for rec in db_data.get(collection_key, []):
            for item in rec.get("items", []):
                if item.get("type") != "Ingredient":
                    continue
                matched_ing = None
                if item.get("sku") and str(item["sku"]).strip() in by_sku:
                    matched_ing = by_sku[str(item["sku"]).strip()]
                elif item.get("name") in by_cur_name:
                    matched_ing = by_cur_name[item["name"]]
                elif item.get("name") in by_old_desc:
                    matched_ing = by_old_desc[item["name"]]

                if matched_ing:
                    new_sku = str(matched_ing.get("sku", "")).strip()
                    new_nm = matched_ing["name"]
                    if item.get("sku") != new_sku or item.get("name") != new_nm:
                        item["sku"] = new_sku
                        item["name"] = new_nm
                        updated_refs += 1
    return updated_refs



NON_DRAINED_CAN_GUARD_KEYWORDS: Tuple[str, ...] = (
    "pie filling",
    "filling,",
    "paste",
    "puree",
    "sauce",
    "ketchup",
    "soup",
    "bisque",
    "broth",
    "stock",
    "syrup",
    "condensed",
    "evaporated",
    "coconut milk",
    "pumpkin",
    "chili",
)


def is_non_drained_viscous_or_sauce_item(text_blob: str) -> bool:
    low = str(text_blob or "").lower()
    return any(k in low for k in NON_DRAINED_CAN_GUARD_KEYWORDS)


def auto_detect_line_is_drained(raw_line_text: str, matched_item_name: str = "", recipe_title: str = "") -> bool:
    """
    Auto-detects `🥫 Drained?` ONLY when the chef's recipe line explicitly specifies `'drained'` or `'rinsed'`
    AND neither the ingredient (e.g. Apple Pie Filling, Tomato Paste) nor the recipe (e.g. Chili keeping juice)
    is a non-drained liquid-retained preparation!
    """
    line_low = str(raw_line_text or "").lower()
    if not re.search(r"\b(?:drained|rinsed)\b", line_low):
        return False
    combined = f"{line_low} {matched_item_name} {recipe_title}".lower()
    if is_non_drained_viscous_or_sauce_item(combined):
        return False
    return True


def get_effective_line_prep_yield_pct(db_data: Dict[str, Any], item: Dict[str, Any]) -> float:
    """
    Computes effective recipe-line prep yield %:
      - Starts from `item.get('prep_yield_pct', 100.0)` (e.g. 100%, 92% trimmed, 85% peeled).
      - When `item.get('is_drained', False)` is True on an Ingredient line, multiplies by the
        adjustable `🥫 Drained Can Solids Yield %` (`item.get('drained_yield_pct')` or
        `db_data['settings'].get('drained_can_yield_pct', 70.0)` — default `70.0%`)!
      - Keeps Master Ingredient Vault SKUs untouched at 100% raw pack so Chili (liquid kept) vs.
        Salsa/Bruschetta (liquid drained) scale independently per recipe!
    """
    base_prep = max(1.0, float(item.get("prep_yield_pct", 100.0) or 100.0))
    if item.get("type", "Ingredient") != "Ingredient" or not bool(item.get("is_drained", False)):
        return round(base_prep, 2)
    s_pct = float(db_data.get("settings", {}).get("drained_can_yield_pct", 70.0) or 70.0)
    line_dr_pct = float(item.get("drained_yield_pct") or s_pct)
    line_dr_pct = min(100.0, max(10.0, line_dr_pct))
    return round(base_prep * (line_dr_pct / 100.0), 2)


def get_ingredient_cost_per_oz(
    db_data: Dict[str, Any],
    ing_name: str,
    apply_yield: bool = True,
    sku: str = "",
    prep_yield_pct: float = 100.0,
) -> float:
    ing = get_ingredient_obj(db_data, ing_name=ing_name, sku=sku)
    if not ing:
        return 0.0
    if ing.get("pricing_mode") == "Per LB":
        ap_cost_oz = float(ing["price"]) / 16.0
    else:
        p_qty = float(ing.get("pack_qty", 1.0))
        p_unit = ing.get("pack_unit", "each")
        pk_str = str(ing.get("pack_size_str", "")).strip()
        if pk_str and pk_str.upper() not in ["1/EA", "1/EACH"]:
            _, parsed_qty, parsed_u, expl = parse_usf_pack_size(pk_str)
            if expl != "1 each":
                p_qty, p_unit = parsed_qty, parsed_u
        total_oz = p_qty * UNIT_TO_OZ.get(p_unit, 1.0)
        ap_cost_oz = float(ing["price"]) / total_oz if total_oz > 0 else 0.0

    yield_pct = float(ing.get("yield_pct", 100.0))
    prep_mod = max(1.0, float(prep_yield_pct or 100.0)) / 100.0
    if apply_yield and yield_pct > 0:
        combined_yield = (yield_pct / 100.0) * prep_mod
        return ap_cost_oz / combined_yield if combined_yield > 0 else ap_cost_oz
    return ap_cost_oz


def get_sub_recipe_cost_per_oz(db_data: Dict[str, Any], sub_name: str, apply_yield: bool = True, depth: int = 0) -> float:
    if depth > 10:
        return 0.0
    sub = next((s for s in db_data.get("sub_recipes", []) if s["name"] == sub_name), None)
    if not sub:
        return 0.0
    total_batch_cost = 0.0
    for item in sub.get("items", []):
        item_oz = float(item["qty"]) * UNIT_TO_OZ.get(item["unit"], 1.0)
        if item["type"] == "Ingredient":
            total_batch_cost += item_oz * get_ingredient_cost_per_oz(db_data, item["name"], apply_yield, sku=item.get("sku", ""), prep_yield_pct=get_effective_line_prep_yield_pct(db_data, item))
        else:
            total_batch_cost += item_oz * get_sub_recipe_cost_per_oz(db_data, item["name"], apply_yield, depth + 1)
    if db_data.get("settings", {}).get("toggle_fryer_oil", True):
        fry_sub = get_recipe_fryer_oil_cost_and_oz(db_data, sub, scale_factor=1.0, apply_fryer_toggle=True)
        if fry_sub["applies"]:
            total_batch_cost += fry_sub["cost_dollars"]
    yield_oz = float(sub.get("batch_yield_qty", 1.0)) * UNIT_TO_OZ.get(sub.get("batch_yield_unit", "oz"), 1.0)
    return total_batch_cost / yield_oz if yield_oz > 0 else 0.0


def aggregate_raw_ingredients_for_birchstreet(
    db_data: Dict[str, Any],
    items: List[Dict[str, Any]],
    scale_factor: float,
    apply_shrink: bool = True,
    agg_dict: Optional[Dict[str, float]] = None,
    depth: int = 0,
) -> Dict[str, float]:
    if agg_dict is None:
        agg_dict = {}
    if depth > 10:
        return agg_dict

    for item in items:
        scaled_ep_qty = float(item["qty"]) * scale_factor
        if item["type"] == "Ingredient":
            ing = get_ingredient_obj(db_data, ing_name=item["name"], sku=item.get("sku", ""))
            yield_pct = float(ing["yield_pct"]) if ing else 100.0
            prep_mod = max(1.0, get_effective_line_prep_yield_pct(db_data, item)) / 100.0
            combined_y = (yield_pct / 100.0) * prep_mod
            raw_qty_needed = (scaled_ep_qty / combined_y) if (apply_shrink and combined_y > 0) else scaled_ep_qty
            raw_oz_needed = raw_qty_needed * UNIT_TO_OZ.get(item["unit"], 1.0)
            canon_name = ing["name"] if ing else item["name"]
            agg_dict[canon_name] = agg_dict.get(canon_name, 0.0) + raw_oz_needed
        else:
            sub = next((s for s in db_data.get("sub_recipes", []) if s["name"] == item["name"]), None)
            if sub:
                needed_sub_oz = scaled_ep_qty * UNIT_TO_OZ.get(item["unit"], 1.0)
                batch_sub_oz = float(sub["batch_yield_qty"]) * UNIT_TO_OZ.get(sub["batch_yield_unit"], 1.0)
                sub_scale = (needed_sub_oz / batch_sub_oz) if batch_sub_oz > 0 else 0.0
                aggregate_raw_ingredients_for_birchstreet(db_data, sub["items"], sub_scale, apply_shrink, agg_dict, depth + 1)
    return agg_dict


def clean_delphi_noise(raw_text: str) -> str:
    scrubbed = re.sub(
        r"Final\s+count\s+must\s+be\s+a\s+minimum\s+guarantee[\s\S]*?(?:number\s+will\s+apply\.?|apply\.)",
        "",
        raw_text,
        flags=re.IGNORECASE,
    )
    cleaned_lines = []
    for line in scrubbed.splitlines():
        s = line.strip()
        if not s:
            continue
        if any(re.match(pat, s, re.IGNORECASE) for pat in SERTIFI_NOISE_PATTERNS):
            continue
        cleaned_lines.append(s)
    return "\n".join(cleaned_lines)


BEO_ID_REGEX = re.compile(r"BEO\s*(?:#|No\.?|Number)?\s*:?\s*(\d{3,}(?:-\d+)?)", re.IGNORECASE)

WRITTEN_NUMBER_MAP: Dict[str, int] = {
    "one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6,
    "seven": 7, "eight": 8, "nine": 9, "ten": 10, "eleven": 11, "twelve": 12,
    "fourteen": 14, "sixteen": 16, "single": 1, "double": 2, "triple": 3,
}


def extract_beo_rounds_seat_count(text_blob: str, default_rounds: int = 10) -> Tuple[int, str]:
    """
    Auto-reads client table seating ('Rounds of 8', 'Crescent Rounds of 6', '72\" Rounds of 10',
    'Rounds of Eight', 'Tables of 8', '8 per round / table') from Delphi BEO Setup / Menu notes
    so Plated Cold Presets auto-round to the exact seat count per table requested by the client!
    """
    if not text_blob:
        return default_rounds, f"Standard Rounds of {default_rounds}"

    patterns = [
        r"((?:(?:\d{2}[\"”']?\s+)?(?:crescent|half|banquet)\s+)?rounds?\s+of\s*\(?\s*(\d{1,2}|four|five|six|seven|eight|nine|ten|eleven|twelve)\s*\)?)",
        r"(tables?\s+of\s*\(?\s*(\d{1,2}|four|five|six|seven|eight|nine|ten|eleven|twelve)\s*\)?)",
        r"(banquet\s+rounds?\s*\(\s*(\d{1,2})\s*\))",
        r"((\d{1,2}|four|five|six|seven|eight|nine|ten|eleven|twelve)\s+(?:guests?|seats?|ppl|people|chairs?)?\s*per\s+(?:round|table))",
        r"(rounds?\s*[-:]\s*(\d{1,2})\s*(?:per\s+table|seats?|ppl|guests?)?)",
    ]
    for pat in patterns:
        m = re.search(pat, text_blob, re.IGNORECASE)
        if m:
            full_phrase = re.sub(r"\s+", " ", m.group(1)).strip()
            raw_tok = m.group(2).strip().lower()
            val = int(raw_tok) if raw_tok.isdigit() else WRITTEN_NUMBER_MAP.get(raw_tok, default_rounds)
            if 2 <= val <= 20:
                return val, full_phrase

    return default_rounds, f"Standard Rounds of {default_rounds}"


def extract_beo_buffet_line_count(text_blob: str) -> Optional[int]:
    """Detects explicit Sales buffet line requests on a BEO (e.g., '2 Buffets', 'Double Buffet', '3 Buffet Lines')."""
    if not text_blob:
        return None
    m_num = re.search(
        r"\b(\d|one|two|three|four|single|double|triple)\s+(?:double[-\s]?sided\s+)?buffets?(?:\s+lines?|\s+setups?|\s+stations?)?\b",
        text_blob,
        re.IGNORECASE,
    )
    if m_num:
        tok = m_num.group(1).strip().lower()
        cnt = int(tok) if tok.isdigit() else WRITTEN_NUMBER_MAP.get(tok, 0)
        if 1 <= cnt <= 8:
            return cnt
    return None


def _reconstruct_two_column_band_from_words(
    band_words: List[Dict[str, Any]],
    page_width: float,
    top_cut: float,
    y_end: float,
) -> Tuple[str, str, str]:
    """
    Whole-Word Stream-Chain & Gutter-Aware 2-Column Reconstructor (Zero Character Slicing & Zero Column Interleaving!):
      1) Groups sequential words into contiguous horizontal phrase chains (`abs(top_diff) <= 4.5pt` and `-2pt <= gap < 14pt`),
         splitting ONLY when a line wraps/jumps left (`gap < -2pt`) OR jumps across a genuine column gutter
         (`gap >= 14pt` landing at `x0 >= page_width * 0.48`).
      2) Assigns each intact phrase chain to Left (`Menu` / `Agenda` / full-width footers) vs. Right (`Beverage` / `Setup` / `AV`)
         by the chain's starting `x0` (`chain[0]['x0'] >= page_width * 0.48`).
      3) Even if an old unwrapped left-column line crosses `x = 320pt` at the exact same `y` as right-column `Rounds of 10`,
         neither word is sliced AND the two columns never interleave!
    """
    hdr_w = [wd for wd in band_words if float(wd["top"]) < top_cut]
    body_w = [wd for wd in band_words if top_cut <= float(wd["top"]) < y_end]
    col_split_x = page_width * 0.48

    def _build_chains(w_list: List[Dict[str, Any]], split_on_gutter: bool) -> List[List[Dict[str, Any]]]:
        if not w_list:
            return []
        chains: List[List[Dict[str, Any]]] = [[w_list[0]]]
        for wd in w_list[1:]:
            prev = chains[-1][-1]
            same_y = abs(float(wd["top"]) - float(prev["top"])) <= 4.5
            prev_x1 = float(prev.get("x1", float(prev["x0"]) + len(str(prev["text"])) * 4.5))
            gap = float(wd["x0"]) - prev_x1
            jumped_left = gap < -2.5
            jumped_gutter = split_on_gutter and (float(wd["x0"]) >= col_split_x and gap >= 14.0)
            if same_y and not jumped_left and not jumped_gutter:
                chains[-1].append(wd)
            else:
                chains.append([wd])
        return chains

    def _merge_same_y_chains(ch_list: List[List[Dict[str, Any]]]) -> List[str]:
        if not ch_list:
            return []
        s_ch = sorted(ch_list, key=lambda c: (float(c[0]["top"]), float(c[0]["x0"])))
        merged: List[List[Dict[str, Any]]] = [list(s_ch[0])]
        cur_y = float(s_ch[0][0]["top"])
        for ch in s_ch[1:]:
            if abs(float(ch[0]["top"]) - cur_y) <= 4.5:
                merged[-1].extend(ch)
            else:
                merged[-1].sort(key=lambda w: float(w["x0"]))
                merged.append(list(ch))
                cur_y = float(ch[0]["top"])
        merged[-1].sort(key=lambda w: float(w["x0"]))
        return [" ".join(str(x["text"]) for x in ln) for ln in merged]

    hdr_chains = _build_chains(hdr_w, split_on_gutter=False)
    body_chains = _build_chains(body_w, split_on_gutter=True)

    left_chains = [ch for ch in body_chains if float(ch[0]["x0"]) < col_split_x]
    right_chains = [ch for ch in body_chains if float(ch[0]["x0"]) >= col_split_x]

    return (
        "\n".join(_merge_same_y_chains(hdr_chains)),
        "\n".join(_merge_same_y_chains(left_chains)),
        "\n".join(_merge_same_y_chains(right_chains)),
    )


def extract_delphi_pdf_two_column_text(pdf_file_obj: Any) -> str:
    """
    Spatial Whole-Word Multi-BEO Delphi PDF Extractor (v8.8.3 Hardened):
      - Reads raw bytes safely across Streamlit reruns (`getvalue()`, `read()`, or `bytes`).
      - Uses `page.extract_words(use_text_flow=True)` + `_reconstruct_two_column_band_from_words()` instead of
        character-clipping `page.crop(..., w * 0.51)` so words near the center margin (`'Shellfish Allergy'`,
        `'5% Event House Charge'`) are NEVER chopped in half or interleaved across columns!
      - Falls back cleanly to `pypdf` if `pdfplumber` is unavailable.
    """
    raw_bytes: Optional[bytes] = None
    if isinstance(pdf_file_obj, (bytes, bytearray)):
        raw_bytes = bytes(pdf_file_obj)
    elif hasattr(pdf_file_obj, "getvalue"):
        raw_bytes = pdf_file_obj.getvalue()
    elif hasattr(pdf_file_obj, "read"):
        if hasattr(pdf_file_obj, "seek"):
            try:
                pdf_file_obj.seek(0)
            except Exception:
                pass
        raw_bytes = pdf_file_obj.read()
        if hasattr(pdf_file_obj, "seek"):
            try:
                pdf_file_obj.seek(0)
            except Exception:
                pass

    stream_to_open: Any = io.BytesIO(raw_bytes) if raw_bytes is not None else pdf_file_obj

    beo_order: List[str] = []
    beo_pages: Dict[str, Dict[str, List[str]]] = {}
    current_beo_id = "UNKNOWN_1"
    total_real_chars = 0

    try:
        import pdfplumber
        with pdfplumber.open(stream_to_open) as pdf:
            for page_idx, page in enumerate(pdf.pages):
                w, h = float(page.width), float(page.height)
                try:
                    words = page.extract_words(use_text_flow=True) or []
                except TypeError:
                    words = page.extract_words() or []

                beo_anchors: List[Tuple[float, str]] = []
                for i, wd in enumerate(words):
                    if "BEO" in wd["text"].upper():
                        spatial_neighbors = [
                            w2 for w2 in words
                            if abs(w2["top"] - wd["top"]) <= 18.0 and w2["x0"] >= wd["x0"] - 8.0
                        ]
                        spatial_neighbors.sort(key=lambda x: (round(x["top"] / 6.0), x["x0"]))
                        spatial_txt = " ".join(x["text"] for x in spatial_neighbors[:8])
                        seq_txt = " ".join(x["text"] for x in words[i : i + 8])

                        m_id = BEO_ID_REGEX.search(spatial_txt) or BEO_ID_REGEX.search(seq_txt)
                        if m_id:
                            bid = m_id.group(1)
                            if not beo_anchors or abs(wd["top"] - beo_anchors[-1][0]) > 110 or beo_anchors[-1][1] != bid:
                                beo_anchors.append((max(0.0, wd["top"] - 45.0), bid))

                raw_page_txt = page.extract_text() or ""
                if is_ballroom_diagram_or_floorplan_page(raw_page_txt):
                    continue
                total_real_chars += len(raw_page_txt.strip())
                found_on_page_ids = [a[1] for a in beo_anchors]
                for m_pg in BEO_ID_REGEX.finditer(raw_page_txt):
                    bid_pg = m_pg.group(1)
                    if bid_pg not in found_on_page_ids:
                        hit_wd = next((x for x in words if bid_pg in x["text"]), None)
                        y_top = max(0.0, hit_wd["top"] - 45.0) if hit_wd else 0.0
                        beo_anchors.append((y_top, bid_pg))
                        found_on_page_ids.append(bid_pg)

                beo_anchors.sort(key=lambda x: x[0])

                if not beo_anchors:
                    if re.search(r"Page\s+1\s+of\s+\d+", raw_page_txt, re.IGNORECASE) and current_beo_id != "UNKNOWN_1":
                        fallback_id = f"PAGE_{page_idx + 1}"
                        beo_anchors = [(0.0, fallback_id)]
                    else:
                        beo_anchors = [(0.0, current_beo_id)]

                for a_idx, (y_start, bid) in enumerate(beo_anchors):
                    y_end = beo_anchors[a_idx + 1][0] if a_idx + 1 < len(beo_anchors) else h
                    band_h = max(10.0, y_end - y_start)
                    is_first = bid not in beo_pages
                    current_beo_id = bid

                    if is_first:
                        beo_order.append(bid)
                        beo_pages[bid] = {"header": [], "left": [], "right": []}

                    band_words = [wd for wd in words if y_start <= wd["top"] < y_end]
                    menu_y = None
                    for wd in band_words:
                        if wd["text"] == "Menu" and wd["x0"] < w * 0.5:
                            menu_y = max(y_start, wd["top"] - 4.0)
                            break

                    top_cut = menu_y if menu_y is not None else y_start + (band_h * (0.28 if is_first else 0.16))
                    top_cut = min(max(y_start + 10.0, top_cut), y_end - 10.0)

                    if band_words:
                        hdr_txt, left_txt, right_txt = _reconstruct_two_column_band_from_words(
                            band_words, w, top_cut, y_end
                        )
                    else:
                        hdr_txt = raw_page_txt if len(beo_anchors) == 1 else ""
                        left_txt, right_txt = "", ""

                    beo_pages[bid]["header"].append(hdr_txt if is_first else f"BEO #: {bid}\n{hdr_txt}")
                    beo_pages[bid]["left"].append(left_txt)
                    beo_pages[bid]["right"].append(right_txt)
    except Exception:
        if raw_bytes is not None:
            import pypdf
            reader = pypdf.PdfReader(io.BytesIO(raw_bytes))
            for page_idx, pg in enumerate(reader.pages):
                pg_txt = pg.extract_text() or ""
                if is_ballroom_diagram_or_floorplan_page(pg_txt):
                    continue
                total_real_chars += len(pg_txt.strip())
                m_b = BEO_ID_REGEX.search(pg_txt)
                bid = m_b.group(1) if m_b else (f"PAGE_{page_idx + 1}" if current_beo_id != "UNKNOWN_1" else current_beo_id)
                current_beo_id = bid
                if bid not in beo_pages:
                    beo_order.append(bid)
                    beo_pages[bid] = {"header": [], "left": [], "right": []}
                beo_pages[bid]["header"].append(pg_txt)

    if total_real_chars == 0:
        return ""

    beo_blocks = []
    for bid in beo_order:
        parts = beo_pages[bid]
        block = "\n".join(
            [f"=== BEO PACKET DELIMITER #{bid} ===", f"BEO #: {bid}", "Header"]
            + parts["header"]
            + parts["left"]
            + parts["right"]
        )
        beo_blocks.append(block)

    return "\n\n".join(beo_blocks)


def _split_plain_text_chunk_by_beo_ids(chunk_text: str) -> List[str]:
    """Splits a raw text chunk into individual BEO text blocks whenever 2+ distinct BEO # IDs exist inside it."""
    distinct_nums: List[str] = []
    for m in BEO_ID_REGEX.finditer(chunk_text):
        bn = m.group(1)
        if bn not in distinct_nums:
            distinct_nums.append(bn)

    if len(distinct_nums) <= 1:
        return [chunk_text]

    lines = chunk_text.splitlines()
    grouped_lines: Dict[str, List[str]] = {bn: [] for bn in distinct_nums}
    active_bn = distinct_nums[0]
    pending_buffer: List[str] = []

    for ln in lines:
        m_b = BEO_ID_REGEX.search(ln)
        if m_b:
            found_bn = m_b.group(1)
            if found_bn != active_bn:
                active_bn = found_bn
            if pending_buffer:
                grouped_lines[active_bn].extend(pending_buffer)
                pending_buffer = []
            grouped_lines[active_bn].append(ln)
        else:
            if "DoubleTree by Hilton" in ln or "Banquet Event Order" in ln or ln.strip() == "Header":
                pending_buffer.append(ln)
            else:
                if pending_buffer:
                    grouped_lines[active_bn].extend(pending_buffer)
                    pending_buffer = []
                grouped_lines[active_bn].append(ln)

    if pending_buffer:
        grouped_lines[active_bn].extend(pending_buffer)

    return ["\n".join(grouped_lines[bn]) for bn in distinct_nums if grouped_lines[bn]]


def split_and_parse_beo_packet(
    raw_text: str,
    hr1_drinks: float = 2.0,
    addl_hr_drinks: float = 1.0,
) -> List[Dict[str, Any]]:
    if not raw_text or not raw_text.strip():
        return []

    raw_chunks = (
        [c.strip() for c in re.split(r"===\s*BEO PACKET DELIMITER #\S+\s*===", raw_text) if c.strip()]
        if "=== BEO PACKET DELIMITER #" in raw_text
        else [raw_text.strip()]
    )

    final_sub_chunks: List[str] = []
    for ch in raw_chunks:
        final_sub_chunks.extend(_split_plain_text_chunk_by_beo_ids(ch))

    return [
        parse_delphi_beo_text(sub_c, hr1_drinks=hr1_drinks, addl_hr_drinks=addl_hr_drinks)
        for sub_c in final_sub_chunks
        if sub_c.strip()
    ]


def parse_delphi_beo_text(
    raw_text: str,
    hr1_drinks: float = 2.0,
    addl_hr_drinks: float = 1.0,
) -> Dict[str, Any]:
    result: Dict[str, Any] = {
        "beo_number": "UNKNOWN",
        "event_name": "Banquet Event",
        "event_date": "",
        "short_date": "TBD",
        "serve_time_str": "6:00 PM",
        "end_time_str": "",
        "event_duration_hours": 2.5,
        "dinner_drop_time": "",
        "dessert_drop_time": "",
        "room_name": "Ballroom",
        "service_style": "Banquet Plated",
        "concise_event_type": "Plated",
        "is_no_food_beo": False,
        "tax_exempt": False,
        "expected_guests": 0,
        "guaranteed_guests": 0,
        "effective_guests": 0,
        "set_guests": 0,
        "comp_performer_meals": 0,
        "attendant_count": 0,
        "attendant_fee_total": 0.0,
        "price_per_person": 0.0,
        "is_price_inclusive": False,
        "net_food_price_per_person": 0.0,
        "rounds_of": 10,
        "rounds_phrase": "Standard Rounds of 10",
        "requested_buffet_lines": None,
        "unpreset_reserved_tables": 0,
        "preset_alternating_desserts": False,
        "menu_lines": [],
        "split_entree_counts": [],
        "dietary_flags": [],
        "beverage_summary": {
            "bar_type": "None",
            "bar_count": 0,
            "bar_hours": 0.0,
            "drinks_per_guest": 0.0,
            "avg_drink_price": 0.0,
            "projected_bev_revenue": 0.0,
            "bartender_count": 0,
            "bartender_fee_each": 0.0,
            "bartender_fee_total": 0.0,
            "bar_fee_waived": False,
            "drink_prices": [],
            "unmapped_specialty_drinks": [],
        },
        "av_items": [],
        "av_total_revenue": 0.0,
        "agenda_items": [],
    }

    m_beo = BEO_ID_REGEX.search(raw_text)
    if m_beo:
        result["beo_number"] = m_beo.group(1)

    m_post = re.search(r"Post As:\s*([^\n]+)", raw_text, re.IGNORECASE)
    if m_post:
        post_val = re.sub(r"Event Date:.*$", "", m_post.group(1), flags=re.IGNORECASE).strip()
        if post_val and post_val != "[REDACTED]":
            result["event_name"] = post_val
        else:
            result["event_name"] = f"BEO #{result['beo_number']} Group Event"

    m_date = re.search(r"(?:Event Date|Date):\s*([A-Za-z]+,\s+[A-Za-z]+\s+\d{1,2},\s+\d{4})", raw_text)
    if m_date:
        result["event_date"] = m_date.group(1).strip()
        result["short_date"] = format_short_beo_date(result["event_date"])

    if re.search(r"Tax Exemption:\s*True", raw_text, re.IGNORECASE):
        result["tax_exempt"] = True

    m_sched = re.search(
        r"(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun),\s*\$?\d{1,2}/\d{1,2}\$?\s+(\d{1,2}:\d{2}\s*[AP]M)\s*-\s*(\d{1,2}:\d{2}\s*[AP]M)\s+([\s\S]{4,140}?)\s+(\d+)\s+(\d+)\s+(\d+)\s*\\?\$\d*\.?\d+",
        raw_text,
        re.IGNORECASE,
    )
    if m_sched:
        st_raw = re.sub(r"\s+", " ", m_sched.group(1)).strip()
        et_raw = re.sub(r"\s+", " ", m_sched.group(2)).strip()
        result["serve_time_str"] = st_raw
        result["end_time_str"] = et_raw
        result["event_duration_hours"] = calc_hours_between(st_raw, et_raw, 2.5)
        exp_c = int(m_sched.group(4))
        gtd_c = int(m_sched.group(5))
        set_c = int(m_sched.group(6))
        result["expected_guests"] = exp_c
        result["guaranteed_guests"] = gtd_c
        result["set_guests"] = set_c
        result["effective_guests"] = gtd_c if gtd_c > 0 else exp_c

    has_no_food_phrase = bool(re.search(r"No\s+Food\s+Service\s+Requested", raw_text, re.IGNORECASE))
    has_real_culinary_contract = bool(
        re.search(r"\b(?:Plated\s+(?:Dinner|Lunch|Breakfast)|Preset\s+Salad|Buffet\s+(?:Dinner|Lunch|Breakfast)|Carving\s+Station|Hors\s+d'Oeuvres)\b", raw_text, re.IGNORECASE)
        or re.search(r"\d+\s*@\s*\\?\$\d+(?:\.\d+)?\s*(?:per\s+person|pp|inclusive)", raw_text, re.IGNORECASE)
    )
    has_active_bar = bool(re.search(r"(?:HOSTED|CASH)\s+BAR|Bartender\s+Fee", raw_text, re.IGNORECASE))
    has_active_av = bool(re.search(r"@\s*\\?\$\d+(?:\.\d+)?\s*per\s+(?:day|item|linear foot)", raw_text, re.IGNORECASE))
    if has_no_food_phrase and not has_real_culinary_contract:
        result["is_no_food_beo"] = True
        if has_active_bar:
            result["service_style"] = "🍸 Beverage / Bar Only (Zero Food Prep)"
        elif has_active_av:
            result["service_style"] = "🎥 Meeting / AV Only (Zero Food Prep)"
        else:
            result["service_style"] = "⚪ Storage / Room Only (No Food)"

    cleaned = clean_delphi_noise(raw_text)
    lines = cleaned.splitlines()

    sections: Dict[str, List[str]] = {
        "Header": [],
        "Menu": [],
        "Beverage": [],
        "Audio Visual": [],
        "Agenda": [],
        "Setup": [],
        "Billing": [],
    }
    has_explicit_menu_header = any(ln.strip() == "Menu" for ln in lines)
    current_sec = "Header" if has_explicit_menu_header else "Menu"

    for line in lines:
        exact = line.strip()
        if exact in ["Header", "Menu", "Beverage", "Audio Visual", "Agenda", "Setup", "Billing"]:
            current_sec = exact
            continue
        if re.search(r"your\s+f(?:i|\xfb01)nal\s+bill\s+will\s+include|all\s+food,\s+beverage,\s+audio\s+visual|stress-test\s+packet", exact, re.IGNORECASE):
            current_sec = "Billing"
            continue
        if current_sec in ["Agenda", "Billing"] and (
            re.match(r"^\d+\s*@\s*\\?\$\d+", exact)
            or re.match(r"^0\s+[A-Z]", exact)
            or exact.lower().startswith("with ")
            or exact.lower().startswith("served with")
        ):
            sections["Menu"].append(exact)
            continue
        sections[current_sec].append(exact)

    menu_blob = "\n".join(sections["Menu"])
    bev_blob = "\n".join(sections["Beverage"])
    setup_blob = "\n".join(sections["Setup"])

    m_pp = re.search(r"(\d+)\s*@\s*\\?\$(\d+(?:\.\d+)?)\s*(?:per\s+person|pp|\+\+)?", cleaned, re.IGNORECASE)
    if m_pp:
        qty_at = int(m_pp.group(1))
        price_at = float(m_pp.group(2))
        if result["guaranteed_guests"] == 0 and result["expected_guests"] == 0:
            result["guaranteed_guests"] = qty_at
            result["effective_guests"] = qty_at
        elif result["effective_guests"] == 0:
            result["effective_guests"] = qty_at
        result["price_per_person"] = price_at
        result["net_food_price_per_person"] = price_at

    m_incl = re.search(r"\\?\$(\d+(?:\.\d+)?)\s*inclusive", cleaned, re.IGNORECASE)
    if m_incl:
        incl_p = float(m_incl.group(1))
        result["price_per_person"] = incl_p
        result["is_price_inclusive"] = True
        decomp = decompose_inclusive_price(incl_p)
        result["net_food_price_per_person"] = decomp["net_base_revenue"]

    m_comp = re.search(r"(\d+)\s+Meals?\s+Complimentary", cleaned, re.IGNORECASE)
    if m_comp:
        result["comp_performer_meals"] = int(m_comp.group(1))

    # Action-Station / Chef Attendant Fee Detector ($150 stays 100% with House)
    m_att = re.search(r"(\d+)\s*(?:Chef|Carving|Station|Action)?\s*Attendant\s+Fee\s*@\s*\\?\$(\d+(?:\.\d+)?)", cleaned, re.IGNORECASE)
    if m_att:
        result["attendant_count"] = int(m_att.group(1))
        result["attendant_fee_total"] = round(int(m_att.group(1)) * float(m_att.group(2)), 2)

    for m_line in sections["Menu"]:
        m_choice = re.match(r"^(\d{1,4})\s+([A-Z][A-Za-z\s\-&,()']{4,})$", m_line)
        if m_choice and "minimum" not in m_line.lower() and "meals complimentary" not in m_line.lower() and "attendant" not in m_line.lower():
            result["split_entree_counts"].append({"dish": m_choice.group(2).strip(), "count": int(m_choice.group(1))})

    if result["effective_guests"] == 0 and result["split_entree_counts"]:
        tot_split = sum(x["count"] for x in result["split_entree_counts"])
        if tot_split > 0:
            result["guaranteed_guests"] = tot_split
            result["effective_guests"] = tot_split

    if not result["is_no_food_beo"]:
        if re.search(r"\bPlated\s+(?:Dinner|Lunch|Breakfast)\b|\bPreset\s+Salad\b|\bPreset\s+Fruit\b", cleaned, re.IGNORECASE):
            result["service_style"] = "Banquet Plated"
        elif re.search(r"\bBuffet\b", cleaned, re.IGNORECASE):
            result["service_style"] = "Banquet BEO Buffet"
        elif re.search(r"\b(?:Reception|Hors\s+d'Oeuvres|Passed\s+Appetizers|Cocktail\s+Reception)\b", cleaned, re.IGNORECASE):
            result["service_style"] = "Banquet Reception / Hors d'Oeuvres"
        elif re.search(r"\b(?:Carving\s+Station|Action\s+Station)\b", cleaned, re.IGNORECASE):
            result["service_style"] = "Banquet Carving / Action Station"

    result["concise_event_type"] = format_concise_event_type(result["service_style"])

    if re.search(r"Preset\s+Alternating\s+Desserts", cleaned, re.IGNORECASE):
        result["preset_alternating_desserts"] = True

    m_srv = re.search(r"Serve Time:\s*(\d{1,2}:\d{2}\s*[AP]M)(?:\s*to\s*(\d{1,2}:\d{2}\s*[AP]M))?", menu_blob + "\n" + "\n".join(sections["Header"]), re.IGNORECASE)
    if m_srv:
        result["serve_time_str"] = m_srv.group(1).upper()
        if m_srv.group(2):
            result["end_time_str"] = m_srv.group(2).upper()
            result["event_duration_hours"] = calc_hours_between(result["serve_time_str"], result["end_time_str"], 2.5)

    m_din = re.search(r"(?:Dinner Served @|Serve Dinner)\s*(\d{1,2}:\d{2}\s*[apAP][mM])", cleaned)
    if m_din:
        result["dinner_drop_time"] = m_din.group(1).upper()

    m_des = re.search(r"Dessert Served @\s*(\d{1,2}:\d{2}\s*[apAP][mM])", cleaned)
    if m_des:
        result["dessert_drop_time"] = m_des.group(1).upper()

    m_room = re.search(
        r"^([A-Za-z\s]+?(?:Ballroom|Foyer|Room|Hall|Remington|Keystone|Oak|Suite|Salon|Boardroom))\s*-\s*\d{1,2}:\d{2}\s*[AP]M",
        cleaned,
        re.MULTILINE,
    )
    if m_room:
        r_clean = re.sub(r"\b(?:Menu|Agenda|Setup|Beverage|Audio Visual|Header)\b", "", m_room.group(1), flags=re.IGNORECASE).strip()
        result["room_name"] = r_clean or m_room.group(1).strip()

    skip_menu_substrings = [
        "final count must be", "due (3) business days", "number will apply",
        "function date", "contracted agreed", "minimum guarantee",
        "serve time:", "menu notes:", "meal cost $", "meal cost \\$",
        "guest minimum per contract", "meals complimentary", "complimentary for performers",
        "attendant fee", "per contract", "@ $", "@ \\$",
    ]
    raw_filtered_menu: List[str] = []
    for ml in sections["Menu"]:
        low_ml = ml.lower()
        if any(sk in low_ml for sk in skip_menu_substrings):
            continue
        if re.match(r"^[A-Za-z\s]+\s*-\s*\d{1,2}:\d{2}\s*[AP]M$", ml):
            continue
        raw_filtered_menu.append(ml)

    merged_menu: List[str] = []
    for ml in raw_filtered_menu:
        prev_has_open_paren = bool(merged_menu and merged_menu[-1].count("(") > merged_menu[-1].count(")"))
        if merged_menu and (
            prev_has_open_paren
            or merged_menu[-1].endswith(("&", ",", "-", "and", "with", "Whipped", "Blistered", "Smoked", "Fresh"))
            or ml[:1].islower()
            or ml.startswith(("(", ")", "Ground Grits", "Green Beans", "Pear Spice Cake"))
        ):
            joiner = "" if merged_menu[-1].endswith(("-", "(")) else " "
            merged_menu[-1] = f"{merged_menu[-1]}{joiner}{ml}".strip()
        else:
            merged_menu.append(ml)

    result["menu_lines"] = merged_menu

    det_rounds, det_rounds_phrase = extract_beo_rounds_seat_count(setup_blob + "\n" + cleaned, default_rounds=10)
    result["rounds_of"] = det_rounds
    result["rounds_phrase"] = det_rounds_phrase
    result["requested_buffet_lines"] = extract_beo_buffet_line_count(setup_blob + "\n" + menu_blob + "\n" + cleaned)

    m_unpreset = re.search(
        r"(\d+)\s+table.*?RESERVED.*?(?:Do not preset|not preset)",
        setup_blob + "\n" + cleaned,
        re.IGNORECASE | re.DOTALL,
    )
    if m_unpreset:
        result["unpreset_reserved_tables"] = int(m_unpreset.group(1))

    result["preset_math"] = calculate_plated_preset_counts(
        guaranteed_guests=result["effective_guests"],
        rounds_of=result["rounds_of"] if result["service_style"] == "Banquet Plated" else 1,
        unpreset_reserved_tables=result["unpreset_reserved_tables"],
        comp_performer_meals=result["comp_performer_meals"],
    )

    dietary_scan_blob = "\n".join([menu_blob, setup_blob, "\n".join(sections["Agenda"])])
    found_dietary = []
    for badge, pat in DIETARY_PATTERNS.items():
        matches = re.findall(pat, dietary_scan_blob, flags=re.IGNORECASE)
        if matches:
            sample_hit = matches[0] if isinstance(matches[0], str) else matches[0][0]
            found_dietary.append({"badge": badge, "trigger": sample_hit})
    result["dietary_flags"] = found_dietary
    result["all_day_bev_package"] = detect_all_day_beverage_break_package(cleaned, result["effective_guests"], result["event_duration_hours"])
    result["is_boxed_or_grab_go"] = bool(re.search(r"\b(?:boxed\s+lunch|box\s+lunch|grab\s*(?:&|and)\s*go|working\s+box|to[-\s]?go\s+lunch)\b", cleaned, re.IGNORECASE))

    if not re.search(r"No Beverage Requested", bev_blob, re.IGNORECASE) or re.search(r"BAR", bev_blob, re.IGNORECASE):
        if re.search(r"HOSTED\s+BAR", bev_blob, re.IGNORECASE):
            result["beverage_summary"]["bar_type"] = "Hosted Bar"
        elif re.search(r"CASH\s+BAR", bev_blob, re.IGNORECASE):
            result["beverage_summary"]["bar_type"] = "Cash Bar"
        elif re.search(r"Coffee|Juice|Tea", bev_blob, re.IGNORECASE):
            result["beverage_summary"]["bar_type"] = "Coffee/Non-Alc"

        m_bar_cnt = re.search(r"(?:ALL\s+)?(\d+)\s+BAR(?:S|\s+setups)", cleaned, re.IGNORECASE)
        if m_bar_cnt:
            result["beverage_summary"]["bar_count"] = int(m_bar_cnt.group(1))

        m_bt_fee = re.search(r"(\d+)\s*Bartender\s+Fee\s*@\s*\\?\$(\d+(?:\.\d+)?)", cleaned, re.IGNORECASE)
        if m_bt_fee:
            bt_cnt = int(m_bt_fee.group(1))
            bt_rate = float(m_bt_fee.group(2))
            result["beverage_summary"]["bartender_count"] = bt_cnt
            result["beverage_summary"]["bartender_fee_each"] = bt_rate
            result["beverage_summary"]["bartender_fee_total"] = round(bt_cnt * bt_rate, 2)

        if re.search(r"Bar Fee Waived", bev_blob, re.IGNORECASE):
            result["beverage_summary"]["bar_fee_waived"] = True

        for bl in sections["Beverage"] + lines:
            m_dp = re.search(r"^([A-Za-z0-9\s&'/\-]+?)\s*(?:@|:)?\s*\\?\$(\d+(?:\.\d+)?)\s*(?:per\s+drink)?$", bl.strip())
            if m_dp and "bartender" not in bl.lower() and "attendant" not in bl.lower() and "unit" not in bl.lower() and "feet" not in bl.lower():
                d_label = m_dp.group(1).strip()
                d_price = float(m_dp.group(2))
                if 2.0 <= d_price <= 45.0 and len(d_label) > 3:
                    entry = {"item": d_label, "price": d_price}
                    if entry not in result["beverage_summary"]["drink_prices"]:
                        result["beverage_summary"]["drink_prices"].append(entry)

        m_spec_inline = re.finditer(
            r"(?:\*SPECAILTY\s+DRINKS\*|\*SPECIALTY\s+DRINKS\*|Signature\s+Cocktails?:?|Specialty\s+Cocktails?:?)\s*(?:\\?\$\d+(?:\.\d+)?\s*)?[:\-]?\s*([^\n]*)(?:\n([^\n]+))?(?:\n([^\n]+))?",
            bev_blob,
            re.IGNORECASE,
        )
        stop_bev_tokens = (
            "GROUP TO PROVIDE", "GOLD SELECTIONS", "SILVER SELECTIONS", "PLATINUM SELECTIONS",
            "HOUSE WINE", "IMPORTED", "DOMESTIC BEER", "SOFT DRINKS", "SERVE TIME:",
            "BARTENDER", "BAR FEE", "ALL BARS", "ALL 4 BARS", "NO BEVERAGE",
        )
        for m_sp in m_spec_inline:
            for grp_idx in (1, 2, 3):
                raw_sp = (m_sp.group(grp_idx) or "").strip()
                if not raw_sp:
                    continue
                sp_clean = raw_sp.lstrip("•-* ").strip()
                up_sp = sp_clean.upper()
                if any(up_sp.startswith(tok) or tok in up_sp for tok in stop_bev_tokens):
                    if grp_idx >= 2:
                        break
                    continue
                if re.search(r"@\s*\\?\$\d+", sp_clean):
                    if grp_idx >= 2:
                        break
                    continue
                if len(sp_clean) >= 3 and sp_clean not in result["beverage_summary"]["unmapped_specialty_drinks"]:
                    result["beverage_summary"]["unmapped_specialty_drinks"].append(sp_clean)
                # If group 1 or 2 already captured a non-bulleted drink line and next line isn't bulleted, stop scanning block
                if grp_idx == 2 and not (m_sp.group(3) or "").strip().startswith(("", "•", "-")):
                    break

        bar_hrs = result["event_duration_hours"]
        m_b_srv = re.search(r"Serve Time:\s*(\d{1,2}:\d{2}\s*[AP]M)\s*to\s*(\d{1,2}:\d{2}\s*[AP]M)", bev_blob, re.IGNORECASE)
        if m_b_srv:
            bar_hrs = calc_hours_between(m_b_srv.group(1), m_b_srv.group(2), bar_hrs)
        else:
            m_b_ag = re.search(
                r"Bars?\s+Open\s*@?\s*(\d{1,2}:\d{2}\s*[ap]m)[\s\S]{0,60}?(?:until|to)\s*(\d{1,2}:\d{2}\s*[ap]m)",
                cleaned,
                re.IGNORECASE,
            )
            if m_b_ag:
                bar_hrs = calc_hours_between(m_b_ag.group(1), m_b_ag.group(2), bar_hrs)

        if result["beverage_summary"]["bar_type"] in ["Hosted Bar", "Cash Bar"]:
            bev_proj = calculate_projected_beverage_revenue(
                guests=result["effective_guests"],
                bar_hours=min(bar_hrs, 6.0),
                bar_type=result["beverage_summary"]["bar_type"],
                drink_prices=result["beverage_summary"]["drink_prices"],
                hr1_drinks=hr1_drinks,
                addl_hr_drinks=addl_hr_drinks,
            )
            result["beverage_summary"].update(bev_proj)

    av_total = 0.0
    for avl in sections["Audio Visual"] + lines:
        if "bartender fee" in avl.lower() or "attendant fee" in avl.lower():
            continue
        m_av = re.search(
            r"^(\d+)\s*(Unit\(s\)|Package\(s\)|Feet|Item\(s\))?\s*(.+?)\s*@\s*\\?\$(\d+(?:\.\d+)?)\s*per\s+([a-z\s]+)$",
            avl.strip(),
            re.IGNORECASE,
        )
        if m_av:
            qty = float(m_av.group(1))
            uom = (m_av.group(2) or "Unit").strip()
            desc = m_av.group(3).strip()
            rate = float(m_av.group(4))
            line_tot = round(qty * rate, 2)
            av_total += line_tot
            av_item = {
                "qty": int(qty),
                "uom": uom,
                "equipment": desc,
                "unit_rate": rate,
                "line_total": line_tot,
            }
            if av_item not in result["av_items"]:
                result["av_items"].append(av_item)

    result["av_total_revenue"] = round(av_total, 2)
    result["agenda_items"] = [a for a in sections["Agenda"] if len(a) > 3][:15]
    return result


def parse_event_datetime(event_date_str: str, serve_time_str: str) -> datetime:
    base_dt = datetime.now().replace(hour=18, minute=0, second=0, microsecond=0)
    if event_date_str:
        clean_d = re.sub(r"^[A-Za-z]+,\s*", "", event_date_str.strip())
        for fmt in ["%B %d, %Y", "%b %d, %Y", "%m/%d/%Y", "%m/%d/%y"]:
            try:
                base_dt = datetime.strptime(clean_d, fmt)
                break
            except ValueError:
                continue

    if serve_time_str:
        clean_t = serve_time_str.strip().upper().replace(".", "")
        for tfmt in ["%I:%M %p", "%I:%M%p", "%I %p"]:
            try:
                t_obj = datetime.strptime(clean_t, tfmt)
                base_dt = base_dt.replace(hour=t_obj.hour, minute=t_obj.minute)
                break
            except ValueError:
                continue
    return base_dt


NON_CULINARY_MENU_FILTERS = [
    r"^(?:(?:banquet|hot|cold|continental|custom|cocktail|welcome|evening|morning|afternoon|hors\s+d\'?oeuvres|carving\s*(?:&|and)\s*hot)\s+)*(?:plated|buffet|dinner|lunch|breakfast|luncheon|reception|brunch)(?:\s+(?:plated|buffet|dinner|lunch|breakfast|luncheon|reception|brunch|menu))*$",
    r"^plated\s+(?:dinner|lunch|breakfast)\s+preset",
    r"^preset\s+",
    r"^tea\s*&\s*water",
    r"^water\s*&\s*(?:fresh\s+brewed\s+)?iced\s+tea",
    r"^coffee\s*(?:by\s+request|&\s*juice)",
    r"^prepared\s+(?:medium|rare|well|med)",
    r"^(?:w/|with\s+|served\s+with\s+)",
    r"^(?:dinner|dessert|salad|lunch|breakfast)\s+served\s*@",
    r"^warm\s+rolls\s*&\s*butter$",
    r"^rolls\s*&\s*butter$",
    r"^menu\s+agenda$",
    r"^no\s+food\s+service",
    r"function\s+date|contracted\s+agreed|minimum\s+guarantee|business\s+days|number\s+will|^apply\.?$",
    r"complimentary\s+for\s+performers|inclusive\s+per\s+contract|guest\s+minimum|attendant\s+fee",
    r"doubletree\s+by\s+hilton",
    r"west\s+7th\s+street|tulsa,\s*ok|phone:\s*\d{3}",
    r"banquet\s+event\s+order|group\s+catering|catering\s+manager|service\s+manager",
    r"^beo\s*#:|^post\s+as:|^account:|^contact:|^address:|^email:|^onsite\s+|tax\s+exemption:",
    r"^(?:event\s+date|date|date\s+printed|revised)\b",
    r"^date\s+event\s+time\s+event\s+name",
    r"^(?:mon|tue|wed|thu|fri|sat|sun),?\s*(?:\$?\d{1,2}/\d{1,2}|\d{1,2}:\d{2})",
    r"^\$?\d{1,2}/\d{1,2}\$?\b",
    r"^\d{1,2}:\d{2}\s*[ap]m\b",
    r"^am\b|^pm\b",
    r"\b(?:ballroom|foyer|remington|keystone|hollow\s+square|crescent\s+rounds|rounds\s+of\s+\d+)\b.*(?:am|pm|\$\.|chairs|tables|setups)?",
    r"your\s+f(?:i|\xfb01)nal\s+bill\s+will\s+include|staff\s+charge|house\s+charge|sales\s+tax|platesigma",
    r"^srp:|^payment\s+method:|parking\s+info:",
]


def classify_unmapped_course(menu_line: str) -> str:
    low = menu_line.lower()
    lead_low = re.split(r"\s+(?:w/|with)\s+", low)[0].strip() or low
    if any(k in low for k in ["margarita", "martini", "old fashioned", "mojito", "fizz", "spritz", "cocktail", "sangria", "cosmopolitan", "cosmo"]):
        return "Cocktails"
    if any(k in low for k in ["latte", "espresso", "cappuccino", "cold brew", "macchiato", "mocha"]):
        return "Coffee & Espresso"
    if any(k in lead_low for k in ["syrup", "cordial mix", "sour mix"]) and "pear" not in lead_low:
        return "Syrups & Mixers"
    if any(k in lead_low for k in ["rub", "blend", "dust", "seasoning"]):
        return "Seasonings"
    if any(k in lead_low for k in ["sauce", "bbq", "jam", "reduction", "reduc", "cream", "demi-glace", "glaze", "gravy", "vinaigrette", "dressing"]):
        return "Sauces"
    if any(k in low for k in ["salad", "slaw", "greens", "caesar", "caprese", "gazpacho"]):
        return "Salads"
    if any(k in low for k in ["cake", "cheesecake", "shortcake", "pie", "cobbler", "mousse", "tart", "brownie", "pastry", "cookie", "tiramisu", "pudding", "crisp"]):
        return "Desserts"
    if any(k in low for k in ["potato", "grits", "rice", "beans", "asparagus", "carrots", "broccolini", "mac", "vegetables", "lyonnaise", "medley", "cornbread", "stuffing"]):
        return "Sides"
    if any(k in low for k in ["slider", "burger", "sandwich", "wrap", "taco"]):
        return "Handhelds"
    if any(k in low for k in ["pancake", "waffle", "omelet", "scrambled", "bagel", "breakfast"]):
        return "Breakfast"
    if any(k in low for k in ["carving", "station", "sirloin", "ribeye", "tenderloin", "prime rib", "pork loin", "brisket"]):
        return "Proteins"
    return "Entrees"


def estimate_dish_cook_time_mins(dish_name: str, category: str, portions: int) -> Tuple[int, str]:
    low = dish_name.lower()
    vol_bump = 10 if portions >= 200 else 0

    if category in ["Salads", "Desserts", "Salads & Bowls", "Desserts & Pastry"]:
        return 0, "Cold Preset (No Oven Time)"

    if any(k in low for k in ["carving", "pork loin", "prime rib", "tenderloin", "turkey", "roast beef", "ham"]):
        mins = 45 + vol_bump
        return mins, f"{mins}m Roast & Rest (Heuristic)"

    if any(k in low for k in ["short rib", "brisket", "pulled pork", "pork shoulder", "confit"]):
        mins = 35 + (5 if portions >= 200 else 0)
        return mins, f"{mins}m Retherm & Glaze (Overnight Cooked)"

    if category in ["Sides", "Sauces", "Sides & Accompaniments"] or any(k in low for k in ["grits", "potato", "rice", "beans", "asparagus", "bacon", "sausage", "eggs"]):
        mins = 25 + (5 if portions >= 200 else 0)
        return mins, f"{mins}m Batch Simmer/Steam (Heuristic)"

    mins = 35 + vol_bump
    return mins, f"{mins}m Sear & Oven Finish (Heuristic)"


def match_beo_phrase_to_vault_recipe(
    raw_phrase: str,
    plated_recipes: List[Dict[str, Any]],
) -> Optional[Dict[str, Any]]:
    """
    Smart BEO Sales-Wording ➔ Vault Master Recipe Resolver (v8.8):
      1) Skips archived recipes (`is_archived == True`).
      2) Checks exact & substring `beo_aliases` on both raw phrase and dietary-parenthetical-stripped phrase
         (so 'Mixed Spring Salad with Berries (Gluten-Free)' matches 'Mixed Spring Salad with Berries'!).
      3) Checks base recipe title containment and high-precision culinary anchor overlap.
    """
    if not raw_phrase or not raw_phrase.strip():
        return None
    active_recs = [r for r in plated_recipes if not bool(r.get("is_archived", False))]
    low_raw = re.sub(r"\s+", " ", raw_phrase.lower()).strip()
    low_stripped = re.sub(r"\([^)]*\)", "", low_raw).strip(" -•,;")
    low_core = re.sub(r"\s*[-–—]\s*(?:vegetarian|vegan|gluten[-\s]?free|gf|dairy[-\s]?free|halal).*$", "", low_stripped, flags=re.IGNORECASE).strip(" -•,;")
    norm_variants = [v for v in dict.fromkeys([low_raw, low_stripped, low_core]) if v]

    # Pass 1: Exact alias or exact base-name match
    for r in active_recs:
        aliases = [re.sub(r"\s+", " ", str(a).lower()).strip() for a in (r.get("beo_aliases") or []) if str(a).strip()]
        r_full = r["name"].lower().strip()
        r_base = r_full.split("(")[0].strip()
        for nv in norm_variants:
            if nv == r_full or nv == r_base or nv in aliases:
                return r

    # Pass 2: Substring alias or base-name containment (longest alias match wins so specific dishes beat generic ones)
    best_hit: Optional[Tuple[int, Dict[str, Any]]] = None
    for r in active_recs:
        aliases = [re.sub(r"\s+", " ", str(a).lower()).strip() for a in (r.get("beo_aliases") or []) if str(a).strip()]
        r_base = r["name"].lower().split("(")[0].strip()
        candidates = [c for c in ([r_base] + aliases) if len(c) >= 4]
        for cand in candidates:
            for nv in norm_variants:
                if cand in nv or (len(nv) >= 5 and nv in cand):
                    sc = len(cand)
                    if best_hit is None or sc > best_hit[0]:
                        best_hit = (sc, r)
    if best_hit is not None:
        return best_hit[1]

    # Pass 3: High-precision culinary token overlap (>= 75% of meaningful dish tokens match)
    stop_w = {"with", "and", "the", "for", "style", "fresh", "warm", "hot", "cold", "chilled", "served", "banquet", "pan", "house", "chef", "chefs", "prepared", "medium", "per", "person"}
    q_toks = {w for w in re.findall(r"[a-z]{3,}", low_stripped) if w not in stop_w}
    if len(q_toks) >= 2:
        best_tok_hit: Optional[Tuple[float, Dict[str, Any]]] = None
        for r in active_recs:
            blob = " ".join([r["name"]] + [str(a) for a in (r.get("beo_aliases") or [])]).lower()
            r_toks = {w for w in re.findall(r"[a-z]{3,}", blob) if w not in stop_w}
            overlap = q_toks.intersection(r_toks)
            ratio = len(overlap) / float(len(q_toks))
            if len(overlap) >= 2 and ratio >= 0.75:
                if best_tok_hit is None or ratio > best_tok_hit[0]:
                    best_tok_hit = (ratio, r)
        if best_tok_hit is not None:
            return best_tok_hit[1]

    return None


def build_beo_firing_dishes(
    parsed_beo: Dict[str, Any],
    plated_recipes: List[Dict[str, Any]],
    combo_aliases: Optional[Dict[str, List[str]]] = None,
) -> List[Dict[str, Any]]:
    pm = parsed_beo.get("preset_math", {})
    preset_qty = int(pm.get("preset_salad_dessert_qty", parsed_beo.get("effective_guests", 0)))
    hot_qty = int(pm.get("hot_entree_prep_qty", parsed_beo.get("effective_guests", 0)))
    service_style = parsed_beo.get("service_style", "Banquet Plated")
    alternating_desserts = bool(parsed_beo.get("preset_alternating_desserts", False))

    zero_dishes = {sp["dish"].strip().lower() for sp in parsed_beo.get("split_entree_counts", []) if int(sp["count"]) == 0}

    candidate_lines: List[Tuple[str, Optional[int]]] = []
    seen_norm = set()

    for raw_line in parsed_beo.get("menu_lines", []):
        s = raw_line.lstrip("•-* ").rstrip("&• ").strip()
        if not s or len(s) < 3:
            continue
        if any(re.search(pat, s, re.IGNORECASE) for pat in NON_CULINARY_MENU_FILTERS):
            continue

        explicit_cnt: Optional[int] = None
        m_cnt = re.match(r"^(\d{1,4})\s+(.+)$", s)
        if m_cnt:
            explicit_cnt = int(m_cnt.group(1))
            s = m_cnt.group(2).strip()
            if explicit_cnt == 0:
                continue

        if s.lower() in zero_dishes:
            continue

        norm_key = re.sub(r"[^a-z0-9]+", "", s.lower())
        if not norm_key or norm_key in seen_norm:
            continue
        seen_norm.add(norm_key)
        candidate_lines.append((s, explicit_cnt))

    prelim_cats = [classify_unmapped_course(txt) for txt, _ in candidate_lines]
    dessert_count = sum(1 for c in prelim_cats if c in ["Desserts", "Desserts & Pastry"])

    rec_lookup_active = {r["name"]: r for r in plated_recipes if not bool(r.get("is_archived", False))}
    dishes_out: List[Dict[str, Any]] = []
    for clean_dish, explicit_cnt in candidate_lines:
        low_d = clean_dish.lower()
        combo_hits = resolve_multi_recipe_combo_alias(clean_dish, combo_aliases or {}, rec_lookup_active)
        if combo_hits:
            for c_rec in combo_hits:
                cat_c = c_rec.get("category", classify_unmapped_course(c_rec["name"]))
                p_c = explicit_cnt if explicit_cnt is not None else (preset_qty if (cat_c in ["Salads", "Desserts", "Salads & Bowls", "Desserts & Pastry"] and "Plated" in service_style) else hot_qty)
                rc_k = c_rec.get("cook_time_mins")
                ck_m = int(rc_k) if (rc_k is not None and int(rc_k) > 0) else estimate_dish_cook_time_mins(c_rec["name"], cat_c, p_c)[0]
                dishes_out.append({"name": c_rec["name"], "category": cat_c, "portions": p_c, "lead_time_hours": float(c_rec.get("lead_time_hours", 2.0)), "cook_time_mins": ck_m, "cook_source": f"{ck_m}m Cook (Combo Station Alias)", "firing_spec": c_rec.get("firing_spec", "Vault Recipe Spec • Hold >145°F"), "is_mapped": True})
            continue
        matched_rec = match_beo_phrase_to_vault_recipe(clean_dish, plated_recipes)

        if matched_rec:
            cat = matched_rec.get("category", classify_unmapped_course(clean_dish))
            if explicit_cnt is not None:
                portions = explicit_cnt
            elif cat in ["Salads", "Desserts", "Salads & Bowls", "Desserts & Pastry"] and "Plated" in service_style:
                portions = math.ceil(preset_qty / dessert_count) if (cat in ["Desserts", "Desserts & Pastry"] and alternating_desserts and dessert_count > 1) else preset_qty
            else:
                portions = hot_qty

            rec_cook = matched_rec.get("cook_time_mins")
            if rec_cook is not None and int(rec_cook) > 0:
                cook_mins = int(rec_cook)
                cook_src = f"{cook_mins}m Cook (Recipe Spec)"
            else:
                cook_mins, cook_src = estimate_dish_cook_time_mins(matched_rec["name"], cat, portions)

            dishes_out.append({
                "name": matched_rec["name"],
                "category": cat,
                "portions": portions,
                "lead_time_hours": float(matched_rec.get("lead_time_hours", 2.0)),
                "cook_time_mins": cook_mins,
                "cook_source": cook_src,
                "firing_spec": matched_rec.get("firing_spec", "Vault Recipe Spec • Hold >145°F"),
                "is_mapped": True,
            })
        else:
            cat = classify_unmapped_course(clean_dish)
            if explicit_cnt is not None:
                portions = explicit_cnt
            elif cat in ["Salads", "Desserts", "Salads & Bowls", "Desserts & Pastry"] and "Plated" in service_style:
                portions = math.ceil(preset_qty / dessert_count) if (cat in ["Desserts", "Desserts & Pastry"] and alternating_desserts and dessert_count > 1) else preset_qty
            else:
                portions = hot_qty

            is_overnight = any(k in low_d for k in ["short rib", "brisket", "smoked pork", "smoked pulled pork", "boston butt", "confit", "demi-glace"])
            lead_h = 18.0 if is_overnight else 2.0
            cook_mins, cook_src = estimate_dish_cook_time_mins(clean_dish, cat, portions)

            dishes_out.append({
                "name": f"{clean_dish} [Unmapped]",
                "category": cat,
                "portions": portions,
                "lead_time_hours": lead_h,
                "cook_time_mins": cook_mins,
                "cook_source": cook_src,
                "firing_spec": f"{cook_src} • Hold >145°F",
                "is_mapped": False,
            })

    return dishes_out


DEFAULT_FIRELINE_THROUGHPUT_CONFIG: Dict[str, Any] = {
    "salad_plates_per_hr": 250,
    "dessert_plates_per_hr": 150,
    "hot_plates_per_hr": 300,
    "hot_plating_lines": 1.0,
    "cold_finish_before_hrs": 2.0,
    "cold_crew_mode": "Same Crew (Sequential)",
    "desserts_first": True,
}


def ensure_fireline_throughput_config(db_data: Dict[str, Any]) -> Dict[str, Any]:
    s = db_data.setdefault("settings", {})
    cfg = s.get("fireline_throughput_config")
    if not isinstance(cfg, dict):
        cfg = dict(DEFAULT_FIRELINE_THROUGHPUT_CONFIG)
    else:
        for k, v in DEFAULT_FIRELINE_THROUGHPUT_CONFIG.items():
            cfg.setdefault(k, v)
    s["fireline_throughput_config"] = cfg
    return cfg


def _fmt_countdown_hm(mins_before: int) -> str:
    m = max(0, int(round(mins_before)))
    if m < 60:
        return f"T-{m}m"
    hrs, rem = divmod(m, 60)
    return f"T-{hrs}h {rem:02d}m" if rem else f"T-{hrs}h"


def _round_up_5m(raw_mins: float, min_mins: int = 10) -> int:
    return max(min_mins, int(math.ceil(max(0.0, float(raw_mins)) / 5.0) * 5))


def format_beo_beverage_prices_table(db_data: Dict[str, Any], parsed_beo: Dict[str, Any]) -> List[Dict[str, Any]]:
    """
    Polishes raw Delphi `drink_prices` into an executive-ready Bar Pricing & Pour-Cost table
    with clean capitalized headers, Vault Spec Match status, and formatted pricing.
    """
    bsum = parsed_beo.get("beverage_summary") or {}
    raw_prices = bsum.get("drink_prices") or []
    plated_recs = db_data.get("plated_recipes", [])
    rows: List[Dict[str, Any]] = []
    for dp in raw_prices:
        raw_lbl = str(dp.get("item", "Beverage Tier")).strip()
        price_val = round(float(dp.get("price", 0.0) or 0.0), 2)
        low_l = raw_lbl.lower()
        if any(k in low_l for k in ("wine", "champagne", "prosecco", "chardonnay", "cabernet")):
            cat_lbl = "Wine & Sparkling"
        elif any(k in low_l for k in ("beer", "domestic", "import", "craft", "seltzer")):
            cat_lbl = "Beer & Seltzer"
        elif any(k in low_l for k in ("soda", "soft drink", "water", "juice", "coffee", "tea")):
            cat_lbl = "Non-Alcoholic"
        elif any(k in low_l for k in ("gold", "silver", "platinum", "call", "premium", "well", "hosted", "cash", "selection")):
            cat_lbl = "Bar Tier Selection"
        else:
            cat_lbl = "Specialty Cocktail"

        matched_r = match_beo_phrase_to_vault_recipe(raw_lbl, plated_recs)
        theo_cost: Optional[float] = None
        pour_pct: Optional[float] = None
        if matched_r is not None:
            base_p = max(1.0, float(matched_r.get("base_portions", 1) or 1))
            tot_c = 0.0
            for it in matched_r.get("items", []):
                q_oz = float(it.get("qty", 0.0) or 0.0) * UNIT_TO_OZ.get(it.get("unit", "oz"), 1.0)
                if it.get("type") == "Sub-Recipe":
                    tot_c += q_oz * get_sub_recipe_cost_per_oz(db_data, it.get("name", ""))
                else:
                    tot_c += q_oz * get_ingredient_cost_per_oz(db_data, it.get("name", ""), apply_yield=True, sku=str(it.get("sku", "")))
            theo_cost = round(tot_c / base_p, 2)
            pour_pct = round((theo_cost / price_val) * 100.0, 1) if price_val > 0 else 0.0
            status_lbl = "✅ Mapped in Vault"
        elif cat_lbl == "Specialty Cocktail":
            status_lbl = "⚠️ Off-System Cocktail"
        else:
            status_lbl = "📊 Standard Bar Tier"

        rows.append({
            "Beverage / Tier": raw_lbl,
            "Category": cat_lbl,
            "Price / Drink": price_val,
            "Vault Spec Status": status_lbl,
            "Theo. Pour Cost": f"${theo_cost:,.2f}" if theo_cost is not None else "—",
            "Pour %": f"{pour_pct:.1f}%" if pour_pct is not None else "—",
        })
    return rows


def format_beo_av_equipment_table(parsed_beo: Dict[str, Any]) -> List[Dict[str, Any]]:
    """
    Polishes raw Delphi `av_items` into a clean, properly capitalized AV Equipment table
    with normalized singular/plural units, currency values, and % share of AV Revenue.
    """
    raw_av = parsed_beo.get("av_items") or []
    av_tot = sum(float(x.get("line_total", 0.0) or 0.0) for x in raw_av)
    rows: List[Dict[str, Any]] = []
    for av in raw_av:
        qty_v = int(av.get("qty", 1) or 1)
        raw_u = str(av.get("uom", "Unit") or "Unit").strip()
        u_clean = re.sub(r"\(s\)$", "", raw_u, flags=re.IGNORECASE).strip()
        if not u_clean:
            u_clean = "Unit"
        if u_clean.lower() in ("feet", "ft"):
            u_disp = "Foot" if qty_v == 1 else "Feet"
        elif qty_v == 1:
            u_disp = u_clean[:-1] if (u_clean.lower().endswith("s") and len(u_clean) > 3) else u_clean
        else:
            u_disp = u_clean if u_clean.lower().endswith("s") else f"{u_clean}s"

        eq_name = str(av.get("equipment", "AV Equipment")).strip()
        rate_v = round(float(av.get("unit_rate", 0.0) or 0.0), 2)
        tot_v = round(float(av.get("line_total", 0.0) or 0.0), 2)
        share_pct = round((tot_v / av_tot) * 100.0, 1) if av_tot > 0 else 0.0
        rows.append({
            "Equipment / Description": eq_name,
            "Qty": qty_v,
            "Unit": u_disp,
            "Unit Rate": rate_v,
            "Line Total": tot_v,
            "% of AV Rev": f"{share_pct:.1f}%",
        })
    return rows


def generate_reverse_firing_schedule(
    event_name: str,
    beo_number: str,
    event_dt: datetime,
    service_style: str,
    dishes_with_portions: List[Dict[str, Any]],
    preset_info: Optional[Dict[str, int]] = None,
    ready_buffer_mins: int = 30,
    sterno_info: Optional[Dict[str, Any]] = None,
    throughput_config: Optional[Dict[str, Any]] = None,
) -> Tuple[List[Dict[str, str]], List[Dict[str, str]]]:
    advance_alerts: List[Dict[str, str]] = []
    firing_steps: List[Dict[str, Any]] = []
    buf = max(10, int(ready_buffer_mins))

    use_throughput = isinstance(throughput_config, dict)
    if use_throughput:
        sal_pph = max(30.0, float(throughput_config.get("salad_plates_per_hr", 250) or 250))
        des_pph = max(30.0, float(throughput_config.get("dessert_plates_per_hr", 150) or 150))
        hot_pph = max(50.0, float(throughput_config.get("hot_plates_per_hr", 300) or 300))
        hot_lines = max(0.5, float(throughput_config.get("hot_plating_lines", 1.0) or 1.0))
        cold_finish_m = max(60, int(round(float(throughput_config.get("cold_finish_before_hrs", 2.0) or 2.0) * 60.0)))
        is_seq_cold = str(throughput_config.get("cold_crew_mode", "Same Crew (Sequential)")).startswith("Same")
        desserts_first = bool(throughput_config.get("desserts_first", True))
    else:
        sal_pph, des_pph, hot_pph, hot_lines = 250.0, 150.0, 300.0, 1.0
        cold_finish_m, is_seq_cold, desserts_first = 120, True, True

    cold_salads: List[Dict[str, Any]] = []
    cold_desserts: List[Dict[str, Any]] = []
    hot_dishes: List[Dict[str, Any]] = []

    for d in dishes_with_portions:
        lead_hrs = float(d.get("lead_time_hours", 2.0))
        d_name = d["name"]
        portions = int(round(d.get("portions", 0)))
        cat = d.get("category", "Entrees")

        if lead_hrs >= 12.0:
            prep_dt = event_dt - timedelta(hours=lead_hrs)
            advance_alerts.append({
                "BEO #": f"#{beo_number}",
                "Trigger Date & Time": prep_dt.strftime("%m/%d/%y @ %I:%M %p"),
                "Lead Window": f"T-{int(lead_hrs)} Hours",
                "Action Alert": f"🔥 OVERNIGHT / ADVANCE PREP: Load {d_name} ({portions} portions) for {event_name}",
                "Station": "Smoker / Alto-Shaam / Walk-In",
            })

        if "Plated" in service_style and cat in ["Salads", "Desserts", "Salads & Bowls", "Desserts & Pastry"]:
            if cat in ["Salads", "Salads & Bowls"]:
                cold_salads.append(d)
            else:
                cold_desserts.append(d)
        else:
            hot_dishes.append(d)

    # --- COLD PRESET COURSES (Salads & Desserts) ---
    if not use_throughput:
        for d in (cold_salads + cold_desserts):
            d_name = d["name"]
            cat = d.get("category", "Salads")
            portions = int(round(d.get("portions", 0)))
            p_qty = portions if portions > 0 else (preset_info["preset_salad_dessert_qty"] if preset_info else 0)
            is_sal = cat in ["Salads", "Salads & Bowls"]
            mins_before = 270 if is_sal else 255
            preset_dt = event_dt - timedelta(minutes=mins_before)
            firing_steps.append({
                "_sort_mins": -mins_before,
                "Fire Time": preset_dt.strftime("%I:%M %p"),
                "Countdown": f"T-{mins_before / 60.0:g}h ({mins_before}m)",
                "Station": "Garde Manger" if is_sal else "Pastry / Cold Prep",
                "Dish / Action": f"Plate & Speed-Rack {p_qty} {d_name} -> Walk-In Cooler (Roll to Rounds @ T-{buf}m)",
                "Cook / Timing Basis": "Early-Afternoon Cold Plate-Up & Speed-Rack Chill",
                "Target Temp / Spec": "Hold <40°F wrapped on speed racks; Banquet rolls to rounds before doors" if is_sal else "Alternating/Plated Preset chilled on speed racks",
            })
    else:
        # Compute realistic plating durations from Plates/Hr benchmarks:
        #   - In Same Crew (Sequential) + Desserts First mode, working BACKWARDS from `T-cold_finish_m` (e.g. T-2h):
        #     Salads finish right at `T-2h` (so greens stay crisp and never fall/wilt!), and Desserts finish right before Salads begin!
        def _course_duration(items_list: List[Dict[str, Any]], pph: float) -> List[Tuple[Dict[str, Any], int, int]]:
            out_t = []
            for item in items_list:
                pq = int(round(item.get("portions", 0))) or (preset_info["preset_salad_dessert_qty"] if preset_info else 0)
                dur_m = _round_up_5m((pq / pph) * 60.0, min_mins=15)
                out_t.append((item, pq, dur_m))
            return out_t

        sal_runs = _course_duration(cold_salads, sal_pph)
        des_runs = _course_duration(cold_desserts, des_pph)
        sal_tot_m = sum(x[2] for x in sal_runs)
        des_tot_m = sum(x[2] for x in des_runs)

        if is_seq_cold:
            if desserts_first:
                # Backward from T-cold_finish_m: Salads sit closest to T-2h (so they stay crisp); Desserts run immediately before Salads!
                sal_end = cold_finish_m
                sal_start = sal_end + sal_tot_m
                des_end = sal_start
                des_start = des_end + des_tot_m
            else:
                des_end = cold_finish_m
                des_start = des_end + des_tot_m
                sal_end = des_start
                sal_start = sal_end + sal_tot_m
        else:
            sal_end = cold_finish_m
            sal_start = sal_end + sal_tot_m
            des_end = cold_finish_m
            des_start = des_end + des_tot_m

        cur_des_m = des_start
        for item, pq, dur_m in des_runs:
            st_dt = event_dt - timedelta(minutes=cur_des_m)
            en_dt = event_dt - timedelta(minutes=max(0, cur_des_m - dur_m))
            firing_steps.append({
                "_sort_mins": -cur_des_m,
                "Fire Time": st_dt.strftime("%I:%M %p"),
                "Countdown": f"{_fmt_countdown_hm(cur_des_m)} ({dur_m}m)",
                "Station": "Pastry / Cold Prep",
                "Dish / Action": f"🍰 Plate & Speed-Rack {pq} {item['name']} ({st_dt.strftime('%I:%M %p')} ➔ {en_dt.strftime('%I:%M %p')})",
                "Cook / Timing Basis": f"{pq} plates @ {int(des_pph)}/hr = {dur_m}m • Done First (Wrap & Chill)",
                "Target Temp / Spec": "Unwrap, sauce/garnish & speed-rack chilled <40°F before Salads",
            })
            cur_des_m -= dur_m

        cur_sal_m = sal_start
        for item, pq, dur_m in sal_runs:
            st_dt = event_dt - timedelta(minutes=cur_sal_m)
            en_dt = event_dt - timedelta(minutes=max(0, cur_sal_m - dur_m))
            firing_steps.append({
                "_sort_mins": -cur_sal_m,
                "Fire Time": st_dt.strftime("%I:%M %p"),
                "Countdown": f"{_fmt_countdown_hm(cur_sal_m)} ({dur_m}m)",
                "Station": "Garde Manger",
                "Dish / Action": f"🥗 Plate & Speed-Rack {pq} {item['name']} ({st_dt.strftime('%I:%M %p')} ➔ {en_dt.strftime('%I:%M %p')})",
                "Cook / Timing Basis": f"{pq} plates @ {int(sal_pph)}/hr = {dur_m}m • Finish by {_fmt_countdown_hm(cold_finish_m)}",
                "Target Temp / Spec": "Hold <40°F wrapped on speed racks (done after desserts so greens stay crisp)",
            })
            cur_sal_m -= dur_m

    # --- HOT BANQUET COURSES ---
    max_hot_portions = max([int(round(d.get("portions", 0))) for d in hot_dishes], default=0)
    is_plated_hot = ("Plated" in service_style)
    if use_throughput and hot_dishes:
        if is_plated_hot:
            eff_hot_pph = hot_pph * hot_lines
            plateup_dur_m = _round_up_5m((max_hot_portions / eff_hot_pph) * 60.0, min_mins=15) if max_hot_portions > 0 else 15
            plateup_start_m = buf + plateup_dur_m
        else:
            b_cnt_pan = int(sterno_info.get("buffet_count", 1) or 1) if isinstance(sterno_info, dict) else 1
            plateup_dur_m = 15 + (5 * max(0, b_cnt_pan - 1))
            plateup_start_m = buf + plateup_dur_m
    else:
        plateup_dur_m = 0
        plateup_start_m = buf

    for d in hot_dishes:
        d_name = d["name"]
        portions = int(round(d.get("portions", 0)))
        cat = d.get("category", "Entrees")

        if d.get("cook_time_mins") is not None:
            cook_mins = int(d["cook_time_mins"])
        elif d.get("fire_offset_mins") is not None:
            cook_mins = max(15, int(d["fire_offset_mins"]) - 15)
        else:
            cook_mins, _ = estimate_dish_cook_time_mins(d_name, cat, portions)

        cook_src = d.get("cook_source", f"{cook_mins}m Cook")
        total_fire_lead = plateup_start_m + max(15, cook_mins)
        fire_dt = event_dt - timedelta(minutes=total_fire_lead)
        ready_dt = event_dt - timedelta(minutes=buf)

        if use_throughput:
            if is_plated_hot:
                fire_basis = f"{cook_src} + {plateup_dur_m}m Plate-Up ({hot_lines:g}x @ {int(hot_pph)}/hr) + {buf}m Lock"
            else:
                fire_basis = f"{cook_src} + {plateup_dur_m}m Pan-Up + {buf}m Ready Lock"
            cd_str = _fmt_countdown_hm(total_fire_lead)
        else:
            fire_basis = f"{cook_src} + {buf}m Ready Buffer"
            cd_str = f"T-{total_fire_lead}m"

        firing_steps.append({
            "_sort_mins": -total_fire_lead,
            "Fire Time": fire_dt.strftime("%I:%M %p"),
            "Countdown": cd_str,
            "Station": "Hot Banquet Line",
            "Dish / Action": f"🔥 FIRE {d_name} ({portions} portions)",
            "Cook / Timing Basis": fire_basis,
            "Target Temp / Spec": d.get("firing_spec", "Cook to internal temp spec"),
        })
        if not use_throughput:
            firing_steps.append({
                "_sort_mins": -buf,
                "Fire Time": ready_dt.strftime("%I:%M %p"),
                "Countdown": f"T-{buf}m (READY)",
                "Station": "Hot Box / Plating",
                "Dish / Action": (
                    f"✅ FOOD READY ({buf}m Lock) — Plate/Stage {d_name} ({portions} plates)"
                    if service_style == "Banquet Plated"
                    else f"✅ FOOD READY ({buf}m Lock) — Pan & Hot-Box {d_name} (Hold 30% backup)"
                ),
                "Cook / Timing Basis": f"Target {buf}m Prior to Serve Time",
                "Target Temp / Spec": "Hold >145°F • Dietary split plates labeled",
            })

    if use_throughput and hot_dishes:
        pu_dt = event_dt - timedelta(minutes=plateup_start_m)
        rd_dt = event_dt - timedelta(minutes=buf)
        if is_plated_hot:
            firing_steps.append({
                "_sort_mins": -plateup_start_m,
                "Fire Time": pu_dt.strftime("%I:%M %p"),
                "Countdown": f"{_fmt_countdown_hm(plateup_start_m)} ({plateup_dur_m}m)",
                "Station": f"Hot Plating Line ({hot_lines:g}x)",
                "Dish / Action": f"🍽️ START HOT-BOX PLATE-UP — {max_hot_portions} Covers ({pu_dt.strftime('%I:%M %p')} ➔ {rd_dt.strftime('%I:%M %p')})",
                "Cook / Timing Basis": f"{max_hot_portions} plates ÷ {int(hot_pph * hot_lines)}/hr ({hot_lines:g} line @ {int(hot_pph)}/hr)",
                "Target Temp / Spec": "Plate Batch 1 -> Hot Boxes (>145°F); label all dietary/mod plates",
            })
            firing_steps.append({
                "_sort_mins": -buf,
                "Fire Time": rd_dt.strftime("%I:%M %p"),
                "Countdown": f"T-{buf}m (READY)",
                "Station": "Hot Box Lock",
                "Dish / Action": f"✅ ALL HOT BOXES LOCKED ({buf}m Buffer) — {max_hot_portions} Plates Ready for Ballroom Drop",
                "Cook / Timing Basis": f"Target {buf}m Prior to Serve Time",
                "Target Temp / Spec": "Hold >145°F • Banquet Captain final count & dietary check",
            })
        else:
            firing_steps.append({
                "_sort_mins": -plateup_start_m,
                "Fire Time": pu_dt.strftime("%I:%M %p"),
                "Countdown": f"{_fmt_countdown_hm(plateup_start_m)} ({plateup_dur_m}m)",
                "Station": "Hot Buffet Line",
                "Dish / Action": f"🍲 PAN & HOT-BOX BUFFET LINE — {max_hot_portions} Covers ({pu_dt.strftime('%I:%M %p')} ➔ {rd_dt.strftime('%I:%M %p')})",
                "Cook / Timing Basis": f"{plateup_dur_m}m Hotel-Pan Staging & Backup Hold",
                "Target Temp / Spec": "Pan Wave 1 chafers + hold 30% hot-box backup (>145°F)",
            })
            firing_steps.append({
                "_sort_mins": -buf,
                "Fire Time": rd_dt.strftime("%I:%M %p"),
                "Countdown": f"T-{buf}m (READY)",
                "Station": "Hot Box / Chafers",
                "Dish / Action": f"✅ BUFFET READY ({buf}m Lock) — Drop Wave 1 Pans to Ballroom Chafers",
                "Cook / Timing Basis": f"Target {buf}m Prior to Serve Time",
                "Target Temp / Spec": "Hold >145°F • Serving utensils & allergy tent cards placed",
            })

    if isinstance(sterno_info, dict) and int(sterno_info.get("total_sterno_cans", 0) or 0) > 0:
        ch_dt = event_dt - timedelta(minutes=buf)
        b_cnt_f = int(sterno_info.get("buffet_count", 1) or 1)
        ch_cnt_f = int(sterno_info.get("active_chafers", 0) or 0)
        cans_f = int(sterno_info.get("total_sterno_cans", 0) or 0)
        cans_ea_f = int(sterno_info.get("cans_per_chafer", 2) or 2)
        firing_steps.append({
            "_sort_mins": -(buf + 2),
            "Fire Time": ch_dt.strftime("%I:%M %p"),
            "Countdown": f"T-{buf}m (STERNO)",
            "Station": "Ballroom Buffet Setup",
            "Dish / Action": f"🔥 LIGHT {cans_f} STERNO CANS — {b_cnt_f} Buffet(s) • {ch_cnt_f} Hot Chafer(s) ({cans_ea_f} Sterno/chafer)",
            "Cook / Timing Basis": f"SigmaTree™ Banquet Chafer Dishes × {cans_ea_f} Sterno × {b_cnt_f} Buffet(s)",
            "Target Temp / Spec": "Water pans filled & pre-heated >145°F before chafer pans drop",
        })

    firing_steps.append({
        "_sort_mins": 0,
        "Fire Time": event_dt.strftime("%I:%M %p"),
        "Countdown": "T-0m (SERVE)",
        "Station": "Ballroom Doors",
        "Dish / Action": f"🛎️ SERVICE DROP — {event_name} ({format_concise_event_type(service_style)})",
        "Cook / Timing Basis": "Contracted Serve Time",
        "Target Temp / Spec": "Banquet Captain & Chef Line Check Complete",
    })

    firing_steps.sort(key=lambda x: x.get("_sort_mins", 0))
    for stp in firing_steps:
        stp.pop("_sort_mins", None)

    return advance_alerts, firing_steps


def build_printable_excel_bytes(
    report_title: str,
    subtitle: str,
    sheets_dict: Dict[str, Any],
) -> bytes:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Official PlateSigma™ Brand Palette: Obsidian Black (#0F1115) & Seared Copper (#B85D19)
    navy_fill = PatternFill("solid", fgColor="0F1115")
    slate_fill = PatternFill("solid", fgColor="181B22")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    total_fill = PatternFill("solid", fgColor="FDF6F0")

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    sub_font = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="111827")
    bold_font = Font(name="Calibri", size=10, bold=True, color="111827")
    footer_font = Font(name="Calibri", size=9, italic=True, color="4B5563")

    thin_side = Side(style="thin", color="CBD5E1")
    copper_accent_side = Side(style="medium", color="B85D19")
    amber_bottom = copper_accent_side
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for raw_sheet_name, df in sheets_dict.items():
        safe_name = re.sub(r"[\\/*?:\[\]]", "", raw_sheet_name)[:31] or "Sheet1"
        ws = wb.create_sheet(title=safe_name)

        cols = list(df.columns) if len(df.columns) > 0 else ["Info"]
        ncols = max(1, len(cols))

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
        ws.cell(row=1, column=1, value=report_title).font = title_font
        ws.cell(row=2, column=1, value=subtitle).font = sub_font
        for r_i in (1, 2):
            ws.row_dimensions[r_i].height = 22 if r_i == 1 else 18
            for c_i in range(1, ncols + 1):
                c_obj = ws.cell(row=r_i, column=c_i)
                c_obj.fill = navy_fill
                c_obj.alignment = Alignment(vertical="center", horizontal="left")
                if r_i == 2:
                    c_obj.border = Border(bottom=amber_bottom)

        hdr_row = 4
        ws.row_dimensions[hdr_row].height = 24
        for c_idx, col_name in enumerate(cols, start=1):
            cell = ws.cell(row=hdr_row, column=c_idx, value=str(col_name))
            cell.font = hdr_font
            cell.fill = slate_fill
            cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
            cell.border = cell_border

        pct_cols = {
            i + 1 for i, c in enumerate(cols)
            if ("%" in str(c) or "pct" in str(c).lower()) and "($)" not in str(c).lower()
        }
        currency_cols = {
            i + 1 for i, c in enumerate(cols)
            if (i + 1) not in pct_cols
            and any(k in str(c).lower() for k in ["($)", "cost", "rev", "price", "total", "amount", "cushion", "margin", "exposure", "savings"])
        }
        int_cols = {
            i + 1 for i, c in enumerate(cols)
            if str(c).lower() in ["covers", "covers #", "beo count", "presets", "portions", "qty", "rooms"]
        }

        for r_offset, (_, row_vals) in enumerate(df.iterrows()):
            r_num = hdr_row + 1 + r_offset
            ws.row_dimensions[r_num].height = 21
            fill_to_use = zebra_fill if r_offset % 2 == 1 else white_fill
            for c_idx, col_name in enumerate(cols, start=1):
                val = row_vals[col_name]
                cell = ws.cell(row=r_num, column=c_idx, value=val)
                row_first_txt = str(row_vals[cols[0]]) if len(cols) > 0 else ""
                is_highlight_row = ("SERVE" in str(val)) or ("SUBTOTAL" in row_first_txt.upper()) or ("TOTAL" in row_first_txt.upper() and row_first_txt.startswith(("📦", "PURVEYOR", "MASTER", "GRAND")))
                cell.font = bold_font if ("READY" in str(val) or is_highlight_row) else body_font
                cell.fill = total_fill if is_highlight_row else fill_to_use
                cell.border = cell_border

                if c_idx in pct_cols and isinstance(val, (int, float)):
                    cell.number_format = '0.0"%"'
                    cell.alignment = Alignment(vertical="center", horizontal="right")
                elif c_idx in currency_cols and isinstance(val, (int, float)):
                    cell.number_format = "$#,##0.00"
                    cell.alignment = Alignment(vertical="center", horizontal="right")
                elif c_idx in int_cols and isinstance(val, (int, float)):
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(vertical="center", horizontal="center")
                else:
                    cell.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True)

        for c_idx, col_name in enumerate(cols, start=1):
            col_letter = get_column_letter(c_idx)
            max_len = len(str(col_name)) + 3
            for r_num in range(hdr_row + 1, hdr_row + 1 + len(df)):
                v = ws.cell(row=r_num, column=c_idx).value
                if v is not None:
                    max_len = max(max_len, min(52, len(str(v)) + 3))
            ws.column_dimensions[col_letter].width = max(10, max_len)

        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        footer_row = hdr_row + len(df) + 2
        ws.merge_cells(start_row=footer_row, start_column=1, end_row=footer_row, end_column=ncols)
        f_cell = ws.cell(
            row=footer_row,
            column=1,
            value="© 2026 Delta Analytics, LLC. All rights reserved. PlateSigma™ is a trademark of Delta Analytics, LLC.",
        )
        f_cell.font = footer_font
        f_cell.alignment = Alignment(vertical="center", horizontal="left")
        ws.freeze_panes = "A5"

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()



# ==============================================================================
# PHASE B: SIGMALENS™ MULTI-FORMAT RECIPE SCANNER & MASTER RECIPE CONVERTER
# ==============================================================================

UNICODE_FRACTIONS: Dict[str, float] = {
    "¼": 0.25, "½": 0.5, "¾": 0.75,
    "⅓": 0.3333, "⅔": 0.6667,
    "⅛": 0.125, "⅜": 0.375, "⅝": 0.625, "⅞": 0.875,
}

RECIPE_UNIT_ALIASES: Dict[str, str] = {
    "lb": "lb", "lbs": "lb", "pound": "lb", "pounds": "lb", "#": "lb",
    "oz": "oz", "ozs": "oz", "ounce": "oz", "ounces": "oz",
    "fl oz": "fl oz", "floz": "fl oz", "fluid ounce": "fl oz", "fluid ounces": "fl oz",
    "gal": "gal", "gallon": "gal", "gallons": "gal", "ga": "gal",
    "qt": "qt", "qts": "qt", "quart": "qt", "quarts": "qt",
    "pt": "pt", "pts": "pt", "pint": "pt", "pints": "pt",
    "cup": "cup", "cups": "cup", "c": "cup",
    "tbsp": "tbsp", "tbs": "tbsp", "tablespoon": "tbsp", "tablespoons": "tbsp", "T": "tbsp",
    "tsp": "tsp", "teaspoon": "tsp", "teaspoons": "tsp", "pinch": "tsp",
    "ml": "ml", "milliliter": "ml", "milliliters": "ml",
    "l": "l", "liter": "l", "liters": "l", "lt": "l",
    "g": "g", "gram": "g", "grams": "g", "gr": "g",
    "kg": "kg", "kilogram": "kg", "kilograms": "kg", "kilo": "kg",
    "ea": "each", "each": "each", "pc": "each", "pcs": "each", "piece": "each", "pieces": "each",
    "ct": "each", "count": "each", "bun": "each", "buns": "each", "slice": "each", "slices": "each",
    "breast": "each", "breasts": "each", "cutlet": "each", "cutlets": "each",
    "jar": "each", "jars": "each", "can": "each", "cans": "each",
    "bag": "each", "bags": "each", "bottle": "each", "bottles": "each",
    "#10 can": "oz", "#10 cans": "oz",
    "bunch": "oz", "bunches": "oz", "bnch": "oz",
    "head": "oz", "heads": "oz", "hd": "oz",
    "clove": "oz", "cloves": "oz",
    "sprig": "oz", "sprigs": "oz",
    "stalk": "oz", "stalks": "oz", "rib": "oz", "ribs": "oz",
    "ear": "oz", "ears": "oz",
    "stick": "oz", "sticks": "oz",
    "loaf": "oz", "loaves": "oz",
    "sleeve": "oz", "sleeves": "oz",
    "sheet": "oz", "sheets": "oz",
}


def resolve_produce_or_bulk_unit_to_oz(qty: float, raw_unit: str, ing_desc: str) -> Tuple[float, str, bool]:
    """
    Converts chef produce & bulk shorthand units ('1 bunch cilantro', '1 head garlic',
    '2 cloves garlic', '1 sprig thyme', '2 stalks celery', '2 sticks butter', '1 ear corn')
    into realistic ounce weights so produce & bulk items cost accurately instead of zeroing out.
    Returns `(normalized_qty, normalized_unit, was_converted)`.
    """
    u = re.sub(r"\s+", " ", str(raw_unit or "").lower().strip().rstrip("."))
    low = str(ing_desc or "").lower()
    if u in ("bunch", "bunches", "bnch"):
        if any(k in low for k in ("carrot", "beet", "radish", "turnip")):
            oz_each = 16.0
        elif any(k in low for k in ("asparagus", "broccolini", "kale", "spinach", "chard", "collard", "mustard green", "celery")):
            oz_each = 12.0
        elif any(k in low for k in ("scallion", "green onion", "chive", "leek")):
            oz_each = 4.5
        else:
            # Fresh herbs: cilantro, parsley, basil, mint, dill, tarragon, oregano
            oz_each = 3.0
        return round(float(qty) * oz_each, 2), "oz", True
    if u in ("head", "heads", "hd"):
        if "garlic" in low:
            oz_each = 2.0
        elif any(k in low for k in ("butter", "bibb", "boston", "frisee", "endive", "radicchio")):
            oz_each = 6.0
        elif "broccoli" in low:
            oz_each = 12.0
        elif any(k in low for k in ("cabbage", "cauliflower", "napa")):
            oz_each = 28.0
        else:
            # Romaine, iceberg, green/red leaf lettuce
            oz_each = 18.0
        return round(float(qty) * oz_each, 2), "oz", True
    if u in ("clove", "cloves"):
        return round(float(qty) * 0.15, 2), "oz", True
    if u in ("sprig", "sprigs"):
        return round(float(qty) * 0.08, 2), "oz", True
    if u in ("stalk", "stalks", "rib", "ribs"):
        return round(float(qty) * 2.0, 2), "oz", True
    if u in ("ear", "ears"):
        return round(float(qty) * 6.0, 2), "oz", True
    if u in ("stick", "sticks"):
        return round(float(qty) * 4.0, 2), "oz", True
    if u in ("loaf", "loaves"):
        return round(float(qty) * 24.0, 2), "oz", True
    if u in ("sleeve", "sleeves"):
        return round(float(qty) * 4.0, 2), "oz", True
    if u in ("sheet", "sheets"):
        return round(float(qty) * 1.0, 2), "oz", True
    return float(qty), RECIPE_UNIT_ALIASES.get(u, "oz"), False


def parse_culinary_quantity(qty_str: str) -> float:
    """Parses '1 1/2', '3/4', '2.5', '½', '1-1/2' into exact float quantities."""
    if not qty_str:
        return 1.0
    s = str(qty_str).strip()
    for uf, uval in UNICODE_FRACTIONS.items():
        if uf in s:
            prefix = s.replace(uf, "").strip(" -")
            base = float(prefix) if re.fullmatch(r"\d+(?:\.\d+)?", prefix) else 0.0
            return round(base + uval, 4)

    s_clean = s.replace("-", " ")
    m_mixed = re.fullmatch(r"(\d+)\s+(\d+)\s*/\s*(\d+)", s_clean)
    if m_mixed and int(m_mixed.group(3)) != 0:
        return round(float(m_mixed.group(1)) + (float(m_mixed.group(2)) / float(m_mixed.group(3))), 4)

    m_frac = re.fullmatch(r"(\d+)\s*/\s*(\d+)", s_clean)
    if m_frac and int(m_frac.group(2)) != 0:
        return round(float(m_frac.group(1)) / float(m_frac.group(2)), 4)

    m_num = re.search(r"\d+(?:\.\d+)?|\.\d+", s_clean)
    if m_num:
        return round(float(m_num.group(0)), 4)
    return 1.0


def detect_inline_prep_action(raw_line: str) -> str:
    """Auto-detects Meez+ recipe prep-yield modifiers from chef wording (e.g., 'peeled & diced', 'silver-skin trimmed')."""
    low = raw_line.lower()
    if any(k in low for k in ["juiced", "fresh squeezed juice", "zested"]):
        return "Juiced / Zested Extraction (45%)"
    if any(k in low for k in ["shucked", "shelled"]):
        return "Shucked / Shelled / Cleaned (78%)"
    if any(k in low for k in ["peeled", "cored"]):
        return "Peeled & Cored / Diced (85%)"
    if any(k in low for k in ["tourné", "tourne", "center-cut from whole"]):
        return "Center-Cut / Tourné / Portion Cut (85%)"
    if any(k in low for k in ["silver-skin", "silverskin", "seam trimmed", "hand-trimmed"]):
        return "Silver-Skin & Seam Trimmed (92%)"
    return "As-Is / Vault Trim Spec (100%)"


SKIP_WORKBOOK_TAB_NAMES = {
    "index", "toc", "table of contents", "cover", "template", "blank", "instructions", "summary", "master list"
}


def inspect_workbook_recipe_book(file_bytes: bytes, filename: str) -> Dict[str, Any]:
    """
    Enterprise Hotel Multi-Tab Excel Recipe Book Inspector:
      - Reads all tabs in `.xlsx` / `.xls` books (including Marriott / Renaissance / Hilton costing templates
        with `Menu Item>`, `Outlet>>`, `Yield>>`, `Amount | Measure | INGREDIENT | AP Cost | Yield% | Final Cost | Total $`,
        and `Execution:` blocks!).
      - Auto-skips `Index`/`Cover` tabs, unnamed `Sheet1 (10)` clones, AND empty template shells with 0 ingredients
        (like unpopulated placeholder tabs), returning both `sheets` and `skipped_tabs` for full chef transparency!
    """
    import pandas as pd
    fn = filename.lower().strip()

    if fn.endswith((".xlsx", ".xls")):
        xl = pd.ExcelFile(io.BytesIO(file_bytes))
        sheets_out: Dict[str, str] = {}
        skipped_tabs: List[str] = []

        for sh_name in xl.sheet_names:
            clean_sh = str(sh_name).strip()
            low_sh = clean_sh.lower()
            # Skip TOC/Cover/Template tabs and generic Excel `Sheet1`, `Sheet1 (10)`, `Sheet2` clones
            if low_sh in SKIP_WORKBOOK_TAB_NAMES or re.fullmatch(r"sheet\s*\d+(?:\s*\(\d+\))?", low_sh):
                skipped_tabs.append(clean_sh)
                continue

            df = xl.parse(sh_name, header=None)
            if df.dropna(how="all").empty:
                skipped_tabs.append(clean_sh)
                continue

            extracted_title = clean_sh
            lines: List[str] = []
            real_ingredient_candidate_cnt = 0
            in_execution = False

            for _, row in df.dropna(how="all").iterrows():
                vals = [
                    str(v).strip()
                    for v in row.values
                    if pd.notna(v) and str(v).strip() and str(v).strip().lower() != "nan"
                ]
                if not vals:
                    continue

                # Skip empty Excel costing formula rows (`1 | 0 | 0` or `Total $$>> | 0`)
                if vals in (["1", "0", "0"], ["1.0", "0.0", "0.0"], ["1", "0", "0.0"]):
                    continue
                if any("total $$" in v.lower() for v in vals):
                    if "Execution:" not in lines:
                        lines.append("Execution:")
                    in_execution = True
                    continue

                row_joined_low = " ".join(vals).lower()

                # Detect `Menu Item>` header row in Renaissance / Hilton costing templates!
                if vals[0].lower().startswith("menu item"):
                    if len(vals) >= 2 and not vals[1].lower().startswith("cost"):
                        cand_t = vals[1].strip()
                        if cand_t:
                            extracted_title = cand_t
                    continue

                # Detect `Outlet>> | ... | Selling $> | 1000` template row (ignore dummy 1000 divisor!)
                if vals[0].lower().startswith("outlet"):
                    for i_v, v_str in enumerate(vals):
                        if "selling" in v_str.lower() and i_v + 1 < len(vals):
                            try:
                                sp_val = float(re.sub(r"[^0-9.]", "", vals[i_v + 1]))
                                if 0.5 <= sp_val < 999.0:
                                    lines.append(f"Menu Price: ${sp_val:.2f}")
                            except ValueError:
                                pass
                    continue

                # Detect `Yield>> | 1 Gal | Portion Size> | No. Portion>` row
                if vals[0].lower().startswith("yield"):
                    if len(vals) >= 2 and not vals[1].lower().startswith(("portion", "no.")):
                        lines.append(f"Yield: {vals[1]}")
                    for i_v, v_str in enumerate(vals):
                        if "no. portion" in v_str.lower() and i_v + 1 < len(vals):
                            if re.fullmatch(r"\d+(?:\.\d+)?", vals[i_v + 1]):
                                lines.append(f"Portions: {vals[i_v + 1]}")
                    continue

                # Skip hotel property banner line if row 0 is just property name
                if len(vals) == 1 and any(h in row_joined_low for h in ["renaissance tulsa", "doubletree", "marriott", "hilton"]):
                    continue

                # Detect `Amount | Measure | INGREDIENT | AP Cost | Yield% | Final Cost | Total $` header
                if vals[0].lower() in ["amount", "qty", "quantity"] and any(k in row_joined_low for k in ["measure", "unit", "ingredient"]):
                    lines.append("Ingredients:")
                    in_execution = False
                    continue

                # Detect `Execution:` or `Method:` block
                if re.match(r"^(?:execution|method|directions?|procedure|instructions?)\s*:?$", vals[0].lower()):
                    lines.append("Execution:")
                    in_execution = True
                    continue

                if in_execution:
                    lines.append(" ".join(vals))
                    continue

                # Strip trailing formula columns (`| 1 | 0 | 0`) on ingredient rows!
                cleaned_vals = list(vals)
                min_keep = 2 if cleaned_vals[0].lower().strip() == "to taste" else 3
                while len(cleaned_vals) > min_keep and re.fullmatch(r"\$?\d+(?:\.\d+)?%?", cleaned_vals[-1]):
                    cleaned_vals.pop()

                # Check if this row looks like a real ingredient (`5 | cups | kosher salt` or `to taste | S&P Mix`)
                if len(cleaned_vals) >= 2:
                    v0_low = cleaned_vals[0].lower().strip()
                    v1_low = re.sub(r"\s+", " ", cleaned_vals[1].lower().strip())
                    if (
                        (re.match(r"^[\d./\s¼½¾⅓⅔⅛-]+$", v0_low) and v1_low in RECIPE_UNIT_ALIASES)
                        or v0_low == "to taste"
                    ):
                        real_ingredient_candidate_cnt += 1
                elif len(cleaned_vals) == 1 and re.match(r"^\d", cleaned_vals[0]):
                    real_ingredient_candidate_cnt += 1

                if len(cleaned_vals) == 1 and cleaned_vals[0].lower() == clean_sh.lower():
                    continue
                lines.append(" | ".join(cleaned_vals) if len(cleaned_vals) > 1 else cleaned_vals[0])

            # Auto-skip blank template tabs that have 0 actual ingredients!
            if real_ingredient_candidate_cnt == 0:
                skipped_tabs.append(clean_sh)
                continue

            header_line = f"Recipe: {extracted_title}"
            sheets_out[clean_sh] = "\n".join([header_line] + lines)

        return {"sheets": sheets_out, "skipped_tabs": skipped_tabs, "is_multi_tab": True}

    single_name = os.path.splitext(os.path.basename(filename))[0].replace("_", " ").strip() or "Uploaded Recipe"
    if fn.endswith(".docx"):
        import docx
        doc = docx.Document(io.BytesIO(file_bytes))
        chunks = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
        for tbl in doc.tables:
            for row in tbl.rows:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells if c.text and c.text.strip()]
                if cells:
                    chunks.append(" | ".join(cells))
        return {"sheets": {single_name: "\n".join(chunks)}, "skipped_tabs": [], "is_multi_tab": False}

    if fn.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes), header=None)
        lines = []
        for _, row in df.dropna(how="all").iterrows():
            vals = [str(v).strip() for v in row.values if pd.notna(v) and str(v).strip() and str(v).strip().lower() != "nan"]
            if vals:
                lines.append(" | ".join(vals))
        return {"sheets": {single_name: "\n".join(lines)}, "skipped_tabs": [], "is_multi_tab": False}

    if fn.endswith(".pdf"):
        try:
            import pdfplumber
            with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
                txt = "\n".join((p.extract_text() or "") for p in pdf.pages)
        except ImportError:
            import pypdf
            reader = pypdf.PdfReader(io.BytesIO(file_bytes))
            txt = "\n".join((p.extract_text() or "") for p in reader.pages)
        return {"sheets": {single_name: txt}, "skipped_tabs": [], "is_multi_tab": False}

    return {"sheets": {single_name: file_bytes.decode("utf-8", errors="replace")}, "skipped_tabs": [], "is_multi_tab": False}


def extract_workbook_recipe_sheets(file_bytes: bytes, filename: str) -> Dict[str, str]:
    return inspect_workbook_recipe_book(file_bytes, filename)["sheets"]


def extract_raw_recipe_file_text(file_bytes: bytes, filename: str) -> str:
    sheets = extract_workbook_recipe_sheets(file_bytes, filename)
    if not sheets:
        return ""
    first_key = next(iter(sheets))
    return sheets[first_key]


def get_recipe_taxonomy_profile(db_data: Dict[str, Any], recipe_obj: Dict[str, Any]) -> Dict[str, Any]:
    """
    Infers the 4-Layer Protein / Mixology Family & Primal Sub-Group profile of any Master Recipe
    from its center-of-plate or primary base ingredients so chefs can filter & browse recipes by
    Service Style -> Category -> Canonical Family -> Primal / Sub-Group!
    """
    fams: List[str] = []
    primals: List[str] = []
    ing_names: List[str] = []

    def _collect(items_list: List[Dict[str, Any]], depth: int = 0):
        if depth > 4:
            return
        for it in items_list:
            if it.get("type") == "Ingredient":
                ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
                if ing:
                    ing_names.append(ing.get("name", ""))
                    dept = str(ing.get("department", ""))
                    fam = str(ing.get("canonical_family", ""))
                    prim = str(ing.get("primal_subgroup", ""))
                    is_anchor = dept.startswith("Center-of-Plate") or dept.startswith("Bar: Spirits") or dept.startswith("Bar: Wine") or dept.startswith("Bar: Beer")
                    if fam:
                        if is_anchor:
                            fams.insert(0, fam)
                        elif fam not in fams:
                            fams.append(fam)
                    if prim:
                        if is_anchor:
                            primals.insert(0, prim)
                        elif prim not in primals:
                            primals.append(prim)
            else:
                sub = next((s for s in db_data.get("sub_recipes", []) if s["name"] == it.get("name")), None)
                if sub:
                    ing_names.append(sub["name"])
                    _collect(sub.get("items", []), depth + 1)

    _collect(recipe_obj.get("items", []))
    primary_fam = fams[0] if fams else "Pantry & Vegetarian"
    primary_primal = primals[0] if primals else "Standard"
    return {
        "primary_family": primary_fam,
        "primary_primal": primary_primal,
        "all_families": list(dict.fromkeys(fams)),
        "all_primals": list(dict.fromkeys(primals)),
        "component_names": ing_names,
    }


def score_recipe_search_item(db_data: Dict[str, Any], recipe_obj: Dict[str, Any], raw_query: str) -> float:
    q = (raw_query or "").strip().lower()
    if not q:
        return 1.0
    tokens = [t for t in re.findall(r"[a-z0-9.#/]+", q) if t]
    if not tokens:
        return 1.0

    prof = get_recipe_taxonomy_profile(db_data, recipe_obj)
    r_name = str(recipe_obj.get("name", "")).lower()
    r_cat = str(recipe_obj.get("category", "")).lower()
    r_style = str(recipe_obj.get("service_type", "")).lower()
    r_notes = str(recipe_obj.get("prep_notes", "")).lower()
    aliases = " ".join(str(a).lower() for a in recipe_obj.get("beo_aliases", []))
    ing_blob = " ".join(prof["component_names"]).lower()
    tax_blob = " ".join(prof["all_families"] + prof["all_primals"]).lower()

    full_blob = f"{r_name} {r_cat} {r_style} {aliases} {ing_blob} {tax_blob} {r_notes}"
    total_score = 0.0
    for tok in tokens:
        expanded = [tok] + CULINARY_SYNONYMS.get(tok, [])
        tok_sc = 0.0
        for cand in expanded:
            if cand in r_name:
                tok_sc = max(tok_sc, 100.0)
            elif cand in aliases or cand in ing_blob:
                tok_sc = max(tok_sc, 70.0)
            elif cand in tax_blob or cand in r_cat:
                tok_sc = max(tok_sc, 50.0)
            elif cand in full_blob:
                tok_sc = max(tok_sc, 25.0)
        if tok_sc == 0.0:
            return 0.0
        total_score += tok_sc
    return total_score


SUB_RECIPE_TITLE_KEYWORDS = [
    "rub", "blend", "dust", "seasoning", "marinade", "syrup", "demi-glace",
    "sauce", "bbq", "jam", "reduction", "reduc", "cream", "stuffing", "puree", "stock", "glaze",
    "chili", "soup", "stew", "bisque", "chowder", "brownie", "brownies", "gravy", "aioli",
    "salsa", "pesto", "dressing", "vinaigrette", "broth", "batter", "dough", "custard", "mousse",
]



NON_IDENTITY_COLOR_AND_PREP_WORDS = {
    "red", "green", "yellow", "white", "black", "gold", "golden", "brown", "dark", "light",
    "ruby", "sweet", "sour", "spicy", "hot", "mild", "extra", "fancy", "pure", "classic",
    "boneless", "skinless", "fresh", "raw", "cooked", "frozen", "sliced", "shredded",
    "chopped", "minced", "diced", "crushed", "flake", "flakes", "granulated", "coarse", "medium", "fine",
    "dry", "dried", "liquid", "solid", "ground", "whole", "packed", "beaten", "roasted",
    "fire", "smoked", "seasoned", "plain", "assorted", "bulk", "plastic", "canned", "shelf", "stable",
}

SPECIFIC_SPECIES_AND_PRODUCT_GUARDS: List[Tuple[set, set]] = [
    # Fruit / Juice Varietals: 'lime juice' must NEVER match 'cranberry/apple/orange/grapefruit juice'!
    ({"lime"}, {"lime"}),
    ({"lemon"}, {"lemon"}),
    ({"grapefruit"}, {"grapefruit"}),
    ({"cranberry"}, {"cranberry"}),
    ({"orange"}, {"orange"}),
    ({"pineapple"}, {"pineapple"}),
    ({"pomegranate"}, {"pomegranate"}),
    ({"fig"}, {"fig"}),
    # Dairy: 'heavy cream' / 'whipping cream' must NEVER match '2% milk' or 'french vanilla creamer'!
    ({"heavy", "cream"}, {"heavy", "whipping"}),
    ({"buttermilk"}, {"buttermilk"}),
    ({"boursin"}, {"boursin"}),
    ({"cream", "cheese"}, {"cream"}),
    # Produce & Aromatics: 'red pepper flakes' / 'bell pepper' / 'poblano' / 'jalapeno' must NEVER cross-pollinate!
    ({"flakes"}, {"flake", "flakes", "crushed"}),
    ({"cayenne"}, {"cayenne"}),
    ({"poblano"}, {"poblano"}),
    ({"jalapeno"}, {"jalapeno"}),
    ({"bell"}, {"bell"}),
    ({"habanero"}, {"habanero"}),
    ({"ginger"}, {"ginger"}),
    ({"garlic"}, {"garlic"}),
    ({"mushroom", "mushrooms"}, {"mushroom", "mushrooms"}),
    # Pantry & Bakery: 'tomato paste' != 'diced tomato', 'panko' != 'sliced garlic bread', 'balsamic' != 'rice vinegar', 'cider vinegar' != 'rice vinegar'!
    ({"paste"}, {"paste"}),
    ({"panko"}, {"panko", "crumb", "crumbs"}),
    ({"crumb", "crumbs", "breadcrumbs"}, {"panko", "crumb", "crumbs", "breadcrumb"}),
    ({"balsamic"}, {"balsamic"}),
    ({"cider"}, {"cider"}),
    ({"hoisin"}, {"hoisin"}),
    ({"soy"}, {"soy"}),
    ({"worcestershire"}, {"worcestershire"}),
    ({"honey"}, {"honey"}),
    ({"molasses"}, {"molasses"}),
    ({"cornmeal"}, {"cornmeal"}),
    ({"cocoa"}, {"cocoa"}),
    ({"chocolate"}, {"chocolate"}),
    ({"vanilla"}, {"vanilla"}),
    ({"cumin"}, {"cumin"}),
    ({"oregano"}, {"oregano"}),
    ({"thyme"}, {"thyme"}),
    ({"dill"}, {"dill"}),
    ({"tarragon"}, {"tarragon"}),
    ({"nutmeg"}, {"nutmeg"}),
    ({"cinnamon"}, {"cinnamon"}),
    ({"sesame"}, {"sesame"}),
    ({"poppy"}, {"poppy"}),
    ({"mesquite", "mequite"}, {"mesquite"}),
    ({"liquid", "smoke"}, {"liquid", "smoke"}),
]


def is_true_culinary_sku_match(clean_query: str, cand_ing_name: str, cand_family: str, cand_spec: str) -> bool:
    """
    Precision Culinary Identity Verifier for SigmaLens™ Recipe Conversion:
      1) Blocks color/modifier-only false positives (e.g., 'Red Pepper Flakes' matching 'Ruby Red Grapefruit Juice' ONLY on 'red'!).
      2) Enforces strict varietal/product guards (e.g., 'Lime Juice' != 'Cranberry Juice', 'Heavy Cream' != '2% Milk',
         'Panko Bread Crumbs' != 'Sliced Garlic Bread', 'Tomato Paste' != 'Diced Tomatoes', 'Balsamic Vinegar' != 'Rice Vinegar').
      3) Requires at least one true culinary anchor noun from the query (matched against the actual SKU name/spec, NOT just the broad family title!).
    """
    q_low = clean_query.lower().strip()
    sku_low = f"{cand_ing_name} {cand_spec}".lower()

    q_raw_words = re.findall(r"[a-z]{3,}", q_low)
    sku_words = set(re.findall(r"[a-z]{3,}", sku_low))

    # Common chef typo normalization ('peper' -> 'pepper', 'mequite' -> 'mesquite')
    TYPO_FIX = {"peper": "pepper", "pepers": "peppers", "mequite": "mesquite"}
    q_norm_words = [TYPO_FIX.get(w, w) for w in q_raw_words]
    q_word_set = set(q_norm_words)

    # Guard A: S&P / Salt & Pepper Mix must have BOTH salt and pepper (never match Smoked Paprika & Spice Base on 'spice/mix'!)
    if ("s&p" in q_low or ("salt" in q_word_set and "pepper" in q_word_set)):
        return ("salt" in sku_words and "pepper" in sku_words)

    # Guard B: Tap water in bulk recipes ('1.5 gal water', '1.5 cups water') should not lock onto 20 oz Bottled Aquafina retail cases unless 'bottled' is requested!
    if q_word_set == {"water"} and ("bottle" in sku_words or "shrink" in sku_words):
        return False

    # Guard C: Specific Varietal / Product Identity Rules
    for trigger_set, required_any in SPECIFIC_SPECIES_AND_PRODUCT_GUARDS:
        # Multi-word trigger (like {'heavy', 'cream'} or {'cream', 'cheese'} or {'liquid', 'smoke'}): all words in trigger_set must be in q_word_set
        # Single-or-plural trigger (like {'mushroom', 'mushrooms'} or {'crumb', 'crumbs', 'breadcrumbs'}): check accordingly
        is_multi_concept = trigger_set in ({"heavy", "cream"}, {"cream", "cheese"}, {"liquid", "smoke"})
        triggered = trigger_set.issubset(q_word_set) if is_multi_concept else bool(q_word_set.intersection(trigger_set))
        if triggered:
            if is_multi_concept and trigger_set == {"liquid", "smoke"}:
                if not ({"liquid", "smoke"}.issubset(sku_words)):
                    return False
            elif not sku_words.intersection(required_any):
                return False

    # Guard C1: 'pepper' / 'chili' queries must match a pepper/chili SKU (never 'Sea Salt Flake' on the word 'flake'!), and 'salt' queries must match a salt SKU!
    if ({"pepper", "chili", "chile"}.intersection(q_word_set)) and "salt" not in q_word_set:
        if not ({"pepper", "chili", "chile", "jalapeno", "poblano", "cayenne", "habanero", "paprika"}.intersection(sku_words)):
            return False
    if "salt" in q_word_set and "pepper" not in q_word_set and "salted" not in sku_words:
        if "salt" not in sku_words:
            return False

    # Guard C2: Fried Onion Topping ('ONION, FRIED SLICED') must ONLY match when 'fried' or 'crispy' is requested (never 'onion powder' or 'yellow onion'!)
    if "onion" in sku_words and "fried" in sku_words and not ({"fried", "crispy"}.intersection(q_word_set)):
        return False
    if "powder" in q_word_set and "onion" in q_word_set and "powder" not in sku_words and "granulated" not in sku_words:
        return False
    # Guard C3: Distinct Spice / Aromatic Identity Guard — never cross-match 'onion powder' -> 'Garlic Powder', 'cayenne' -> 'Chili Powder', etc.
    DISTINCT_SPICE_ANCHORS = {
        "onion", "garlic", "cumin", "paprika", "cayenne", "oregano", "thyme", "basil",
        "rosemary", "cinnamon", "nutmeg", "ginger", "turmeric", "coriander", "curry",
        "mustard", "celery", "dill", "fennel", "sage", "tarragon", "mesquite", "allspice", "clove",
    }
    for sp_anchor in DISTINCT_SPICE_ANCHORS:
        if sp_anchor in q_word_set:
            if not (sp_anchor in sku_words or f"{sp_anchor}s" in sku_words or any(sw.startswith(sp_anchor) for sw in sku_words)):
                return False
    # Bulk culinary cream cheese ('30 lbs cream cheese') must not match 1 oz single-serve plastic cups unless 'cup' / 'packet' / 'ss' is requested!
    if {"cream", "cheese"}.issubset(q_word_set) and "cup" in sku_words and "ss" in sku_words and not ({"ss", "cup", "packet", "individual"}.intersection(q_word_set)):
        return False

    # Guard D: Prevent soup/bisque/ketchup from matching raw produce/paste ingredients unless query asks for soup/ketchup
    if "soup" in sku_words and "soup" not in q_word_set and "bisque" not in q_word_set:
        return False
    if "ketchup" in sku_words and "ketchup" not in q_word_set:
        return False

    # Guard F: Compound Culinary Prep Guard — 'bourbon sauce', 'teriyaki glaze', 'garlic aioli', 'steak rub', 'wine reduction'
    # MUST NEVER auto-match a raw liquor bottle (e.g., Woodford Reserve Bourbon 1L) or plain base ingredient that is NOT itself a sauce/glaze/rub/etc.!
    COMPOUND_PREP_NOUNS = {
        "sauce", "glaze", "reduction", "marinade", "dressing", "vinaigrette",
        "aioli", "gravy", "salsa", "chutney", "relish", "pesto", "compote",
        "coulis", "puree", "emulsion", "jus", "demi", "rub", "seasoning",
        "blend", "batter", "stock", "broth", "bisque", "chowder", "syrup",
    }
    SKU_PREP_NOUNS = COMPOUND_PREP_NOUNS | {"mix", "base", "paste", "condiment", "dip", "spread", "topping", "jam", "jelly", "marmalade"}
    q_prep_hits = q_word_set.intersection(COMPOUND_PREP_NOUNS)
    if q_prep_hits and not sku_words.intersection(SKU_PREP_NOUNS):
        return False

    # Guard G: Plain 'chicken' (e.g. '6oz chicken') must NOT auto-link to breaded 'Chicken Tender' / 'Nugget' / 'Wing'
    # (prevents bogus Wheat allergen flags and ensures raw Chicken Breast / Double Lobe wins!)
    if "chicken" in q_word_set and not q_word_set.intersection({"tender", "tenders", "tenderloin", "strip", "strips", "nugget", "nuggets", "breaded", "crispy", "fried", "wing", "wings", "patty", "patties"}):
        if sku_words.intersection({"tender", "tenders", "nugget", "nuggets", "breaded", "fritter", "wing", "wings"}):
            return False

    # Guard E: True Anchor Noun Overlap against `cand_ing_name + cand_spec` (EXCLUDING `cand_family` and EXCLUDING colors/adjectives like 'red'!)
    anchor_words = [w for w in q_norm_words if w not in NON_IDENTITY_COLOR_AND_PREP_WORDS and w not in {"cheese", "sauce", "mix", "base", "juice"}]
    if not anchor_words:
        # e.g., single-word or generic query like 'oil', 'butter', 'sugar', 'vinegar', 'cream cheese'
        anchor_words = [w for w in q_norm_words if w not in {"red", "green", "yellow", "white", "black", "ruby", "fresh", "raw", "coarse", "medium", "dry"}]

    expanded_anchors = set(anchor_words)
    for aw in list(anchor_words):
        if aw.endswith("oes"):
            expanded_anchors.add(aw[:-2])
        elif aw.endswith("ies") and len(aw) > 4:
            expanded_anchors.add(aw[:-3] + "y")
        elif aw.endswith("es") and len(aw) > 4:
            expanded_anchors.add(aw[:-2])
            expanded_anchors.add(aw[:-1])
        elif aw.endswith("s") and len(aw) > 3:
            expanded_anchors.add(aw[:-1])
        for syn in CULINARY_SYNONYMS.get(aw, []):
            expanded_anchors.update(re.findall(r"[a-z]{3,}", syn))

    if not expanded_anchors:
        return False

    # At least one genuine culinary anchor noun MUST appear in the SKU's actual name/spec tokens!
    return any(
        (ea in sku_words) or any(sw.startswith(ea) or ea.startswith(sw) for sw in sku_words if len(sw) >= 4 and len(ea) >= 4)
        for ea in expanded_anchors
    )


def detect_culinary_reduction_factor(prep_notes: str, title: str = "") -> Dict[str, Any]:
    """
    Detects culinary reduction instructions in T2 House Prep execution notes (e.g., 'reduce by half',
    'reduce by 1/3', 'reduce to a quarter', 'reduce by 40%', or 'reduce to 2 qt') so PlateSigma™
    automatically accounts for cook-down evaporation when calculating T2 batch yields!
    """
    txt = f"{title or ''} {prep_notes or ''}".lower()
    if not txt.strip() or not re.search(r"\b(?:reduc\w*|simmer\s+down|boil\s+down|cook\s+down)\b", txt):
        return {"factor": 1.0, "label": "", "target_qty": None, "target_unit": None, "target_oz": None}

    # 1) Explicit target volume/weight (e.g., 'reduce to 2 qt', 'reduce down to 0.5 gal', 'simmer down to 16 oz')
    m_tgt = re.search(
        r"\b(?:reduc\w*|simmer\s+down|boil\s+down|cook\s+down)\s+(?:it\s+)?(?:down\s+)?to\s+(?:about\s+|approx\.?\s+)?(\d+(?:\.\d+)?|\d+/\d+)\s*(gal(?:lons?)?|qts?|quarts?|pts?|pints?|cups?|fl\s*oz|oz|ounces?|lbs?|pounds?)\b",
        txt,
        re.IGNORECASE,
    )
    if m_tgt:
        t_q = parse_culinary_quantity(m_tgt.group(1))
        t_u_raw = re.sub(r"\s+", " ", m_tgt.group(2).strip().lower())
        t_u = RECIPE_UNIT_ALIASES.get(t_u_raw, t_u_raw)
        if t_q > 0 and t_u in UNIT_TO_OZ:
            t_oz = round(t_q * UNIT_TO_OZ[t_u], 2)
            return {
                "factor": 1.0,
                "label": f"Reduced to {t_q:g} {t_u}",
                "target_qty": round(t_q, 2),
                "target_unit": t_u,
                "target_oz": t_oz,
            }

    # 2) Half / 50% reductions ('reduce by half', 'reduce in half', 'reduce to half', 'reduce by 50%', 'reduce by 1/2')
    if re.search(
        r"\b(?:reduc\w*|simmer\s+down|boil\s+down|cook\s+down)[^.;\n]{0,36}\b(?:(?:by|in|to)\s+(?:about\s+)?(?:a\s+|one[-\s]?)?(?:half|1/2|50\s*%)|in\s+half)\b",
        txt,
        re.IGNORECASE,
    ):
        return {"factor": 0.5, "label": "Reduced by 1/2 (50%)", "target_qty": None, "target_unit": None, "target_oz": None}

    # 3) Two-thirds off / down to one-third (~33.3% remaining)
    if re.search(
        r"\b(?:reduc\w*|simmer\s+down|boil\s+down|cook\s+down)[^.;\n]{0,36}\b(?:by\s+(?:two[-\s]?thirds|2/3)|to\s+(?:a\s+|one[-\s]?)?(?:third|1/3))\b",
        txt,
        re.IGNORECASE,
    ):
        return {"factor": round(1.0 / 3.0, 4), "label": "Reduced to 1/3 (-67%)", "target_qty": None, "target_unit": None, "target_oz": None}

    # 4) One-third off / down to two-thirds (~66.7% remaining)
    if re.search(
        r"\b(?:reduc\w*|simmer\s+down|boil\s+down|cook\s+down)[^.;\n]{0,36}\b(?:by\s+(?:a\s+|one[-\s]?)?(?:third|1/3)|to\s+(?:two[-\s]?thirds|2/3))\b",
        txt,
        re.IGNORECASE,
    ):
        return {"factor": round(2.0 / 3.0, 4), "label": "Reduced by 1/3 (-33%)", "target_qty": None, "target_unit": None, "target_oz": None}

    # 5) Three-quarters off / down to one-quarter (25% remaining)
    if re.search(
        r"\b(?:reduc\w*|simmer\s+down|boil\s+down|cook\s+down)[^.;\n]{0,36}\b(?:by\s+(?:three[-\s]?quarters|3/4|75\s*%)|to\s+(?:a\s+|one[-\s]?)?(?:quarter|1/4|25\s*%))\b",
        txt,
        re.IGNORECASE,
    ):
        return {"factor": 0.25, "label": "Reduced to 1/4 (-75%)", "target_qty": None, "target_unit": None, "target_oz": None}

    # 6) One-quarter off / down to three-quarters (75% remaining)
    if re.search(
        r"\b(?:reduc\w*|simmer\s+down|boil\s+down|cook\s+down)[^.;\n]{0,36}\b(?:by\s+(?:a\s+|one[-\s]?)?(?:quarter|1/4|25\s*%)|to\s+(?:three[-\s]?quarters|3/4|75\s*%))\b",
        txt,
        re.IGNORECASE,
    ):
        return {"factor": 0.75, "label": "Reduced by 1/4 (-25%)", "target_qty": None, "target_unit": None, "target_oz": None}

    # 7) Generic 'reduce by N%' or 'reduce to N%'
    m_by_pct = re.search(r"\b(?:reduc\w*|simmer\s+down|boil\s+down|cook\s+down)[^.;\n]{0,30}\bby\s+(\d{1,2})\s*%", txt, re.IGNORECASE)
    if m_by_pct:
        pct_off = max(5, min(95, int(m_by_pct.group(1))))
        return {"factor": round(1.0 - pct_off / 100.0, 4), "label": f"Reduced by {pct_off}%", "target_qty": None, "target_unit": None, "target_oz": None}

    m_to_pct = re.search(r"\b(?:reduc\w*|simmer\s+down|boil\s+down|cook\s+down)[^.;\n]{0,30}\bto\s+(\d{1,2})\s*%", txt, re.IGNORECASE)
    if m_to_pct:
        pct_rem = max(5, min(95, int(m_to_pct.group(1))))
        return {"factor": round(pct_rem / 100.0, 4), "label": f"Reduced to {pct_rem}%", "target_qty": None, "target_unit": None, "target_oz": None}

    return {"factor": 1.0, "label": "", "target_qty": None, "target_unit": None, "target_oz": None}


def compute_t2_auto_batch_yield(
    items_list: List[Dict[str, Any]],
    prep_notes: str = "",
    title: str = "",
) -> Dict[str, Any]:
    """
    Computes approximate batch yield strictly for T2 House Preps (sauces, rubs, dressings, stocks, reductions),
    preserving bulk container units (so 1 gal reduced by half -> 0.5 gal!) and applying any reduction detected in prep steps.
    """
    if not items_list:
        return {"raw_oz": 0.0, "final_oz": 0.0, "qty": 32.0, "unit": "oz", "reduction_factor": 1.0, "reduction_label": "", "auto_yield_label": ""}

    units_present = [str(it.get("unit") or it.get("Unit") or "oz").strip().lower() for it in items_list]
    raw_oz = round(
        sum(float(it.get("qty") or it.get("EP Qty") or 0.0) * UNIT_TO_OZ.get(str(it.get("unit") or it.get("Unit") or "oz").strip().lower(), 1.0) for it in items_list),
        2,
    )
    red = detect_culinary_reduction_factor(prep_notes, title=title)

    if red["target_oz"] is not None and red["target_qty"] is not None and red["target_unit"]:
        final_qty = float(red["target_qty"])
        final_unit = str(red["target_unit"])
        final_oz = float(red["target_oz"])
    else:
        final_oz = round(raw_oz * float(red["factor"]), 2)
        if ("gal" in units_present and raw_oz >= 128.0) or (final_oz >= 128.0 and any(u in ("gal", "qt", "cup", "fl oz") for u in units_present)):
            final_qty, final_unit = round(final_oz / 128.0, 2), "gal"
        elif ("qt" in units_present and raw_oz >= 32.0) or (final_oz >= 32.0 and any(u in ("qt", "pt", "cup", "fl oz") for u in units_present)):
            final_qty, final_unit = round(final_oz / 32.0, 2), "qt"
        elif final_oz >= 32.0 and all(u in ("lb", "oz") for u in units_present):
            final_qty, final_unit = round(final_oz / 16.0, 2), "lb"
        elif final_oz > 0:
            final_qty, final_unit = round(max(0.5, final_oz), 1), "oz"
        else:
            final_qty, final_unit = 32.0, "oz"

    if raw_oz > 0:
        if red["label"]:
            auto_lbl = f"{final_qty:g} {final_unit} ({red['label']})"
        else:
            auto_lbl = f"{final_qty:g} {final_unit}"
    else:
        auto_lbl = ""

    return {
        "raw_oz": raw_oz,
        "final_oz": final_oz,
        "qty": final_qty,
        "unit": final_unit,
        "reduction_factor": float(red["factor"]),
        "reduction_label": str(red["label"]),
        "auto_yield_label": auto_lbl,
    }


def parse_and_convert_recipe_to_master(
    raw_text: str,
    db_data: Dict[str, Any],
    source_filename: str = "",
) -> Dict[str, Any]:
    """
    SigmaLens™ Recipe Parser & Native Master Converter:
      1) Extracts Recipe Title, Yield / Base Portions, Cook Time (explicit + inline 'Bake at 375 for 35 minutes'),
         Service Style, Category, and Execution steps/notes.
      2) Parses freeform ('24 each 6 oz boneless chicken breast'), tabular ('5 | cups | coarse kosher salt'),
         and 'to taste | S&P Mix' lines cleanly.
      3) Smart-Matches every ingredient against Sub-Recipes FIRST (including newly imported workbook rubs like 'Belly Rub'!),
         then against the 4-Layer Smart Vault (preferring bulk SKUs over single-serve condiment packets).
      4) Auto-computes Batch Yield (oz/lb/gal) from summed ingredients for Sub-Recipes when Yield>> was left blank!
    """
    raw_all_lines = (raw_text or "").splitlines()
    # Track blank-line paragraph blocks (Block 0 = Title & Tier, Block 1 = Ingredients, Block 2+ = Prep Steps)
    blocks_clean: List[List[str]] = []
    _cur_blk: List[str] = []
    for _rl in raw_all_lines:
        if _rl.strip():
            _cur_blk.append(_rl.strip())
        elif _cur_blk:
            blocks_clean.append(_cur_blk)
            _cur_blk = []
    if _cur_blk:
        blocks_clean.append(_cur_blk)

    lines = [ln.strip() for ln in raw_all_lines if ln.strip()]
    # Build per-line block index map so blank-line separated Prep Steps (Block >= 2) are cleanly recognized!
    line_block_idx: List[int] = []
    for _bi, _blk in enumerate(blocks_clean):
        for _ in _blk:
            line_block_idx.append(_bi)

    default_title = os.path.splitext(os.path.basename(source_filename))[0].replace("_", " ").strip() if source_filename else "Imported Chef Recipe"

    title = default_title
    base_portions = 1
    explicit_portions_found = False
    explicit_yield_found = False
    explicit_tier_val: Optional[int] = None
    beo_aliases_extracted: List[str] = []
    batch_yield_qty = 32.0
    batch_yield_unit = "oz"
    is_sub_recipe = False
    cook_time_mins = 0
    lead_time_hours = 2.0
    menu_price = 32.0
    method_lines: List[str] = []
    parsed_ing_rows: List[Dict[str, Any]] = []

    section = "header"
    unit_pattern = r"(?:fl\s*oz|floz|#10\s*cans?|tablespoons?|teaspoons?|tbsp|tbs|tsp|pinch|pounds?|lbs?|lb|#|ounces?|ozs?|oz|gallons?|gal|ga|quarts?|qts?|qt|pints?|pts?|pt|cups?|kilograms?|kg|grams?|g|liters?|lt|l|milliliters?|ml|each|ea|pcs?|pieces?|ct|count|buns?|slices?|breasts?|cutlets?|jars?|cans?|bags?|bottles?)"

    for idx, ln in enumerate(lines):
        clean_ln = ln.lstrip("•*- ").strip()
        low = clean_ln.lower()

        m_title = re.match(r"^(?:recipe(?:\s+name)?|dish(?:\s+name)?|menu\s+item|title|item)\s*[:>|-]+\s*(.+)$", clean_ln, re.IGNORECASE)
        if m_title:
            title = m_title.group(1).strip()
            continue
        if idx == 0 and ":" not in clean_ln and "|" not in clean_ln and not re.match(r"^\d", clean_ln) and len(clean_ln) <= 75:
            title = clean_ln
            continue

        # SigmaStudio™ 4-Block Rule — Line 2 Menu Tier (`2`, `3`, `T2`, `T3`, `Tier 2`, `Tier 3`, `Menu Tier 2/3`)
        m_tier_ln = re.match(r"^(?:(?:menu\s*)?tier\s*|t\s*)?([23])\s*(?:[-–—:(].*)?$", clean_ln, re.IGNORECASE)
        if m_tier_ln and idx <= 2 and section != "method":
            explicit_tier_val = int(m_tier_ln.group(1))
            is_sub_recipe = (explicit_tier_val == 2)
            continue

        # In 3+ blank-line-separated blocks (Header -> blank -> Ingredients -> blank -> Prep Steps), Block >= 2 is Prep Steps!
        if len(blocks_clean) >= 3 and idx < len(line_block_idx) and line_block_idx[idx] >= 2 and parsed_ing_rows:
            if not re.match(r"^(?:prep\s*steps?|execution|method|directions?|instructions?|steps?)\s*:?\s*$", clean_ln, re.IGNORECASE):
                method_lines.append(ln.strip())
            section = "method"
            continue

        m_port = re.search(
            r"^(?:portions?|servings?|yield|yields(?:\s+about)?|serves|covers)[\s:>=|-]*(\d+(?:\.\d+)?)\s*(portions?|servings?|covers?|guests?|gal|gallons?|qt|quarts?|lb|lbs?|oz|fl\s*oz|l)?",
            clean_ln,
            re.IGNORECASE,
        )
        if m_port and section != "method":
            val_num = float(m_port.group(1))
            u_tok = (m_port.group(2) or "").strip().lower()
            if u_tok in RECIPE_UNIT_ALIASES and RECIPE_UNIT_ALIASES[u_tok] in ["gal", "qt", "lb", "oz", "fl oz", "l"]:
                is_sub_recipe = True
                explicit_yield_found = True
                batch_yield_qty = val_num
                batch_yield_unit = RECIPE_UNIT_ALIASES[u_tok]
            elif val_num > 0:
                base_portions = max(1, int(round(val_num)))
                explicit_portions_found = True
            continue

        m_als = re.match(r"^(?:beo\s*aliases?|sales\s*aliases?|menu\s*aliases?)[\s:=|-]+(.+)$", clean_ln, re.IGNORECASE)
        if m_als and section != "method":
            for al_p in re.split(r"[|;]", m_als.group(1)):
                if al_p.strip() and al_p.strip() not in beo_aliases_extracted:
                    beo_aliases_extracted.append(al_p.strip())
            continue

        m_cook = re.search(r"(?:cook\s*time|oven\s*time|bake\s*time|active\s*cook)[\s:=|-]*(\d+)\s*(?:mins?|minutes?)", clean_ln, re.IGNORECASE)
        if m_cook:
            cook_time_mins = int(m_cook.group(1))
            continue

        m_prc = re.search(r"(?:menu\s*price|sell\s*price|beo\s*price)[\s:=|-]*\$?(\d+(?:\.\d+)?)", clean_ln, re.IGNORECASE)
        if m_prc:
            p_cand = float(m_prc.group(1))
            if p_cand < 999.0:
                menu_price = p_cand
            continue

        if re.match(r"^ingredients?\s*:?$", low) or low.startswith("ingredient |"):
            section = "ingredients"
            continue
        if re.match(r"^(?:execution|method|directions?|instructions?|procedure|preparation|prep\s+notes?|plating|firing\s+spec)\s*:?$", low):
            section = "method"
            continue

        if section == "method":
            method_lines.append(clean_ln)
            # Extract inline bake/simmer time from execution prose if cook_time_mins is still 0!
            if cook_time_mins == 0:
                m_inline_t = re.search(r"\b(?:bake|roast|cook|finish|simmer).*?\b(\d{1,3})\s*(?:mins?|minutes?)\b", clean_ln, re.IGNORECASE)
                if m_inline_t:
                    cook_time_mins = int(m_inline_t.group(1))
                elif re.search(r"\bsimmer\s+for\s+(?:about\s+)?an?\s+hour\b", clean_ln, re.IGNORECASE):
                    cook_time_mins = 60
            continue

        # Handle 'to taste | S&P Mix' tabular rows!
        if "|" in clean_ln:
            parts = [p.strip() for p in clean_ln.split("|") if p.strip()]
            if len(parts) >= 2:
                if parts[0].lower() in ["ingredient", "item", "component", "qty", "quantity", "amount"]:
                    continue
                if parts[0].lower() == "to taste":
                    parsed_ing_rows.append({"raw_line": clean_ln, "qty": 0.25, "unit": "oz", "ing_text": " ".join(parts[1:])})
                    continue

                p1_low = re.sub(r"\s+", " ", parts[1].lower().strip())
                if re.match(r"^[\d./\s¼½¾⅓⅔⅛-]+$", parts[0]) and len(parts) >= 3 and p1_low in RECIPE_UNIT_ALIASES:
                    q_val = parse_culinary_quantity(parts[0])
                    u_val = RECIPE_UNIT_ALIASES[p1_low]
                    ing_txt = " ".join(parts[2:])
                    m_pw = re.match(r"^(\d+(?:\.\d+)?)\s*oz\b", ing_txt, re.IGNORECASE)
                    if p1_low in ["ea", "each", "pc", "pcs", "piece", "pieces", "breast", "breasts", "cutlet", "cutlets"] and m_pw:
                        q_val = round(q_val * float(m_pw.group(1)), 2)
                        u_val = "oz"
                    elif "#10" in p1_low:
                        q_val = round(q_val * 104.0, 2)
                        u_val = "oz"
                    else:
                        q_val, u_val, _ = resolve_produce_or_bulk_unit_to_oz(q_val, p1_low, ing_txt)
                    parsed_ing_rows.append({"raw_line": clean_ln, "qty": q_val, "unit": u_val, "ing_text": ing_txt})
                    continue

                if len(parts) >= 3 and re.match(r"^[\d./\s¼½¾⅓⅔⅛-]+$", parts[1]) and parts[2].lower() in RECIPE_UNIT_ALIASES:
                    q_val = parse_culinary_quantity(parts[1])
                    u_val = RECIPE_UNIT_ALIASES[parts[2].lower()]
                    parsed_ing_rows.append({"raw_line": clean_ln, "qty": q_val, "unit": u_val, "ing_text": parts[0]})
                    continue

        # Standard freeform culinary ingredient line
        m_ing = re.match(
            rf"^(\d+\s+\d+/\d+|\d+-\d+/\d+|\d+/\d+|\d+(?:\.\d+)?|[¼½¾⅓⅔⅛⅜⅝⅞]|\d+\s*[¼½¾⅓⅔])\s*({unit_pattern})\.?(?:\s+of)?\s+(.+)$",
            clean_ln,
            re.IGNORECASE,
        )
        if m_ing:
            q_val = parse_culinary_quantity(m_ing.group(1))
            raw_u = re.sub(r"\s+", " ", m_ing.group(2).lower().strip())
            u_norm = RECIPE_UNIT_ALIASES.get(raw_u, "oz")
            ing_desc = m_ing.group(3).strip()

            m_piece_wt = re.match(r"^(\d+(?:\.\d+)?)\s*oz\b\s*(.+)$", ing_desc, re.IGNORECASE)
            if raw_u in ["ea", "each", "pc", "pcs", "piece", "pieces", "breast", "breasts", "cutlet", "cutlets"] and m_piece_wt:
                piece_oz = float(m_piece_wt.group(1))
                q_val = round(q_val * piece_oz, 2)
                u_norm = "oz"
            elif "#10" in raw_u:
                q_val = round(q_val * 104.0, 2)
                u_norm = "oz"
            else:
                q_val, u_norm, _ = resolve_produce_or_bulk_unit_to_oz(q_val, raw_u, ing_desc)

            parsed_ing_rows.append({"raw_line": clean_ln, "qty": q_val, "unit": u_norm, "ing_text": ing_desc})
            continue

        # Capture chef notes (`***Remove salt...`, `Note:...`, `Needs to be confirmed`) or numbered steps
        if ln.startswith(("*", "Note")) or re.match(r"^\d+\.\s+[A-Z]", clean_ln) or len(clean_ln) > 35 or "confirmed" in low:
            method_lines.append(ln.strip())

    # Smart-Match each parsed ingredient row against Sub-Recipes FIRST, then 4-Layer Vault!
    sub_recipes = db_data.get("sub_recipes", [])
    resolved_items: List[Dict[str, Any]] = []

    for row in parsed_ing_rows:
        raw_ing_txt = row["ing_text"]
        prep_act = detect_inline_prep_action(raw_ing_txt)
        prep_pct = round(PREP_ACTION_MODIFIERS.get(prep_act, 1.0) * 100.0, 1)

        clean_query = re.sub(
            r"\b(?:minced|chopped|melted|softened|packed|beaten|to taste|for garnish|divided|room temperature)\b",
            "",
            raw_ing_txt,
            flags=re.IGNORECASE,
        ).strip(" ,;-")
        if not clean_query:
            clean_query = raw_ing_txt

        # 1. Check Sub-Recipes first (punctuation/apostrophe-insensitive so 'chefs blend' matches "Chef's Blend"!)
        matched_sub = None
        cq_low = clean_query.lower()
        cq_alnum = re.sub(r"[^a-z0-9\s]", "", cq_low).strip()
        for sr in sub_recipes:
            sr_base = sr["name"].lower().split("(")[0].strip()
            sr_alnum = re.sub(r"[^a-z0-9\s]", "", sr_base).strip()
            if sr_alnum and (sr_alnum == cq_alnum or (len(sr_alnum) >= 6 and sr_alnum in cq_alnum)):
                matched_sub = sr
                break

        if matched_sub:
            resolved_items.append({
                "raw_recipe_line": row["raw_line"],
                "parsed_ingredient": raw_ing_txt,
                "qty": row["qty"],
                "unit": row["unit"],
                "match_type": "Sub-Recipe",
                "matched_name": matched_sub["name"],
                "matched_sku": "SUB-RECIPE",
                "confidence": "🟢 Exact Sub-Recipe",
                "prep_action": "As-Is / Vault Trim Spec (100%)",
                "prep_yield_pct": 100.0,
                "is_fried": False,
                "is_drained": False,
                "needs_vault_add": False,
            })
            continue

        # 2. Smart-Match against 4-Layer Ingredient Vault (with Bare Generic Disambiguation Guard!)
        AMBIGUOUS_BARE_WORDS = {"salt", "cheese", "pepper", "vinegar", "cream", "herb", "herbs", "spice", "spices"}
        is_bare_ambiguous = False
        if cq_low in AMBIGUOUS_BARE_WORDS:
            smart_hits_bare, _ = find_ranked_vault_sku_matches_for_generic_term(db_data, cq_low, top_k=5)
            if len(smart_hits_bare) >= 2:
                is_bare_ambiguous = True

        cands = [] if is_bare_ambiguous else find_smart_sorted_candidates(db_data, clean_query, top_k=10)
        best = None
        best_placeholder = None
        for cand_item in cands:
            is_placeholder = str(cand_item.get("sku", "")).startswith(("MISSING-", "PS-NEW-")) or float(cand_item.get("price", 0.0) or 0.0) <= 0.0
            if is_placeholder:
                if cand_item.get("name", "").strip().lower() == cq_low and best_placeholder is None:
                    best_placeholder = cand_item
                continue
            if cand_item["score"] >= 35.0 and is_true_culinary_sku_match(
                clean_query, cand_item["name"], cand_item["canonical_family"], cand_item["cut_spec"]
            ):
                best = cand_item
                break
        if best is None and best_placeholder is not None:
            best = best_placeholder

        if best is not None:
            _best_is_ph = str(best.get("sku", "")).startswith(("MISSING-", "PS-NEW-")) or float(best.get("price", 0.0) or 0.0) <= 0.0
            conf = "⚠️ $0 Placeholder SKU" if _best_is_ph else ("🟢 High Lock" if best["score"] >= 85.0 else "🟡 Smart Family Match")
            resolved_items.append({
                "raw_recipe_line": row["raw_line"],
                "parsed_ingredient": raw_ing_txt,
                "qty": row["qty"],
                "unit": row["unit"],
                "match_type": "Ingredient",
                "matched_name": best["name"],
                "matched_sku": best["sku"],
                "confidence": f"{conf} ({best['score']:g})",
                "prep_action": prep_act,
                "prep_yield_pct": prep_pct,
                "is_fried": auto_detect_line_is_fried(f"{raw_ing_txt} {best['name']}", title, "Ingredient"),
                "is_drained": auto_detect_line_is_drained(row["raw_line"], best["name"], title),
                "needs_vault_add": False,
            })
        else:
            dept_g, fam_g, prim_g, spec_g = classify_ingredient_taxonomy_v3(clean_query)
            resolved_items.append({
                "raw_recipe_line": row["raw_line"],
                "parsed_ingredient": raw_ing_txt,
                "qty": row["qty"],
                "unit": row["unit"],
                "match_type": "Missing SKU",
                "matched_name": f"⚠️ MISSING SKU: {clean_query.title()}",
                "matched_sku": "MISSING-SKU",
                "confidence": (
                    f"🎯 Choose Exact SKU ({len(smart_hits_bare)} options)"
                    if is_bare_ambiguous
                    else (
                        f"🥣 Missing Sub-Recipe or SKU ({fam_g})"
                        if bool(re.search(r"\b(?:sauce|glaze|reduction|marinade|dressing|vinaigrette|aioli|gravy|salsa|pesto|rub|seasoning|blend|stock|broth|batter|syrup)\b", cq_low))
                        else f"⚠️ Missing SKU ({fam_g})"
                    )
                ),
                "prep_action": prep_act,
                "prep_yield_pct": prep_pct,
                "is_fried": auto_detect_line_is_fried(raw_ing_txt, title, "Ingredient"),
                "is_drained": auto_detect_line_is_drained(row["raw_line"], raw_ing_txt, title),
                "needs_vault_add": True,
                "suggested_taxonomy": (dept_g, fam_g, prim_g, spec_g),
            })

    inferred_cat = classify_unmapped_course(title)
    t_low = title.lower()
    # Detect inline portion count or explicit 'Menu Dish' / 'Plated' cue on the title line (e.g., 'Alfredo Sauce Menu Dish 1 portion')!
    m_title_port = re.search(r"\b(\d+)\s*(?:portions?|servings?|covers?|plates?)\b", t_low)
    if m_title_port and not explicit_portions_found:
        base_portions = max(1, int(m_title_port.group(1)))
        explicit_portions_found = True
    explicit_menu_dish_cue = bool(
        re.search(r"\b(?:menu\s+dish|menu\s+spec|plated\s+dish|plated\s+spec|entree|entrée)\b", t_low)
    )

    # Strip accompaniment tail (`w/ Vanilla Demi-Glace`, `with Creole Butter`) before checking sub-recipe title keywords!
    t_lead = re.split(r"\s+(?:w/|with)\s+", t_low)[0].strip()
    if explicit_tier_val in (2, 3):
        is_sub_recipe = (explicit_tier_val == 2)
    elif any(k in t_lead for k in SUB_RECIPE_TITLE_KEYWORDS) and not explicit_menu_dish_cue and not explicit_portions_found:
        is_sub_recipe = True
    elif explicit_menu_dish_cue and not explicit_yield_found:
        is_sub_recipe = False
    inferred_div = "Beverage" if inferred_cat in BEVERAGE_CATEGORIES else "Food"
    prop_outs = db_data.get("settings", {}).get("property_outlets", DEFAULT_PROPERTY_OUTLETS)
    if inferred_cat == "Coffee & Espresso" and "Coffee Shop" in prop_outs:
        inferred_outlet = "Coffee Shop"
    else:
        inferred_outlet = prop_outs[0] if prop_outs else "Banquets"

    if is_sub_recipe and any(k in t_low for k in ["smoked", "braised", "overnight", "demi", "jam"]):
        lead_time_hours = 18.0 if "smoked" in t_low or "overnight" in t_low else 6.0

    # Format multi-step Execution cleanly BEFORE auto-yield so reduction instructions ('reduce by half') apply!
    if method_lines:
        if len(method_lines) >= 2 and not any(re.match(r"^(?:\d+\.|[-•*])", ml) for ml in method_lines):
            formatted_exec = "\n".join(f"{i}. {ml}" for i, ml in enumerate(method_lines, 1))
        else:
            formatted_exec = "\n".join(method_lines)
    else:
        formatted_exec = (
            "1. Measure and combine all batch ingredients thoroughly; label and date container."
            if is_sub_recipe
            else "1. Prep and portion ingredients to spec.\n2. Cook to internal temperature target and hold >145°F."
        )

    # Auto-calculate Batch Yield ONLY for T2 House Preps (with culinary reduction awareness!) — NEVER on T3 Menu Dishes!
    if is_sub_recipe and resolved_items:
        _t2_y = compute_t2_auto_batch_yield(resolved_items, prep_notes=formatted_exec, title=title)
        summed_oz = _t2_y["final_oz"]
        approx_b_qty, approx_b_unit = _t2_y["qty"], _t2_y["unit"]
        reduction_factor = _t2_y["reduction_factor"]
        reduction_label = _t2_y["reduction_label"]
        auto_yield_label = _t2_y["auto_yield_label"]
        if not explicit_yield_found:
            batch_yield_qty = approx_b_qty
            batch_yield_unit = approx_b_unit
    else:
        summed_oz = 0.0
        approx_b_qty, approx_b_unit = batch_yield_qty, batch_yield_unit
        reduction_factor = 1.0
        reduction_label = ""
        auto_yield_label = ""

    inferred_is_fried = any(bool(it.get("is_fried", False)) for it in resolved_items if it.get("match_type") != "Sub-Recipe")

    _inferred_uses_chafer = (
        False
        if (
            is_sub_recipe
            or inferred_div == "Beverage"
            or inferred_cat in COLD_OR_NON_CHAFER_CATEGORIES
            or (not beo_aliases_extracted and not any(k in str(inferred_outlet).lower() for k in ("banquet", "cater", "event")))
        )
        else bool(is_hot_chafer_dish(db_data, {"name": title, "outlet": inferred_outlet, "division": inferred_div, "category": inferred_cat, "cook_time_mins": cook_time_mins, "prep_notes": formatted_exec, "items": []}, ignore_explicit_flag=True)[0])
    )

    return {
        "title": title,
        "is_sub_recipe": is_sub_recipe,
        "is_fried": inferred_is_fried,
        "uses_chafer": _inferred_uses_chafer,
        "outlet": inferred_outlet,
        "division": inferred_div,
        "service_type": inferred_outlet,
        "category": inferred_cat,
        "base_portions": base_portions,
        "batch_yield_qty": batch_yield_qty,
        "batch_yield_unit": batch_yield_unit,
        "approx_batch_oz": summed_oz,
        "approx_batch_qty": approx_b_qty,
        "approx_batch_unit": approx_b_unit,
        "reduction_factor": reduction_factor,
        "reduction_label": reduction_label,
        "auto_yield_label": auto_yield_label,
        "current_menu_price": menu_price,
        "cook_time_mins": cook_time_mins,
        "lead_time_hours": lead_time_hours,
        "beo_aliases": beo_aliases_extracted,
        "prep_notes": formatted_exec,
        "items": resolved_items,
    }


def build_master_recipe_spec_excel_bytes(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    q_factor_pct: float = 2.5,
) -> bytes:
    """Exports any Plated Dish, Cocktail, or Sub-Recipe into PlateSigma™'s Standardized Master Spec Card (.xlsx)."""
    import pandas as pd

    is_sub = "batch_yield_qty" in recipe_obj and "base_portions" not in recipe_obj
    rows = []
    raw_cost_total = 0.0

    for it in recipe_obj.get("items", []):
        qty = float(it.get("qty", 0.0))
        unit = it.get("unit", "oz")
        oz = qty * UNIT_TO_OZ.get(unit, 1.0)
        if it.get("type") == "Ingredient":
            ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
            sku_code = ing.get("sku", it.get("sku", "N/A")) if ing else it.get("sku", "N/A")
            purveyor = ing.get("vendor", "TBD") if ing else "TBD"
            v_yield = float(ing.get("yield_pct", 100.0)) if ing else 100.0
            p_yield = get_effective_line_prep_yield_pct(db_data, it)
            comb_y = (v_yield / 100.0) * (p_yield / 100.0)
            c_oz = get_ingredient_cost_per_oz(db_data, it.get("name", ""), True, sku=sku_code, prep_yield_pct=p_yield)
            ap_pull = round(qty / comb_y, 2) if comb_y > 0 else qty
            disp_name = ing["name"] if ing else it.get("name", "")
            family_lbl = f"{ing.get('canonical_family', '')} > {ing.get('primal_subgroup', '')}" if ing else "Unmapped"
        else:
            sku_code = "SUB-RECIPE"
            purveyor = "In-House Prep"
            v_yield = 100.0
            p_yield = 100.0
            c_oz = get_sub_recipe_cost_per_oz(db_data, it.get("name", ""), True)
            ap_pull = qty
            disp_name = it.get("name", "")
            family_lbl = "House Sub-Recipe"

        line_c = round(oz * c_oz, 2)
        raw_cost_total += line_c
        rows.append({
            "Component / Ingredient": disp_name,
            "SKU": sku_code,
            "Purveyor": purveyor,
            "Taxonomy / Primal": family_lbl,
            "EP Spec Qty": qty,
            "Unit": unit,
            "Vault Yield %": v_yield,
            "Recipe Prep %": p_yield,
            "AP Pull Qty": ap_pull,
            "Line Cost ($)": line_c,
        })

    fry_info = get_recipe_fryer_oil_cost_and_oz(db_data, recipe_obj, scale_factor=1.0, apply_fryer_toggle=bool(db_data.get("settings", {}).get("toggle_fryer_oil", True)))
    if fry_info["applies"]:
        raw_cost_total += fry_info["cost_dollars"]
        rows.append({
            "Component / Ingredient": f"🍟 Fryer Oil ({fry_info['for_label']} • {fry_info['oil_name']})",
            "SKU": fry_info["oil_sku"],
            "Purveyor": fry_info["vendor"],
            "Taxonomy / Primal": "Commercial Deep-Fryer Allowance",
            "EP Spec Qty": fry_info["oil_oz"],
            "Unit": "oz",
            "Vault Yield %": 100.0,
            "Recipe Prep %": 100.0,
            "AP Pull Qty": fry_info["oil_oz"],
            "Line Cost ($)": fry_info["cost_dollars"],
        })

    spec_df = pd.DataFrame(rows)
    if is_sub:
        sub_hdr = (
            f"SUB-RECIPE SPEC • Batch Yield: {recipe_obj.get('batch_yield_qty')} {recipe_obj.get('batch_yield_unit')} | "
            f"Lead: {recipe_obj.get('lead_time_hours', 4.0)}h | Total Batch Cost: ${raw_cost_total:,.2f}"
        )
    else:
        b_port = max(1, int(recipe_obj.get("base_portions", 1)))
        loaded_tot = raw_cost_total
        cost_pp = loaded_tot / b_port
        sell_p = float(recipe_obj.get("current_menu_price", 0.0))
        fc_pct = (cost_pp / sell_p * 100.0) if sell_p > 0 else 0.0
        sub_hdr = (
            f"MASTER SPEC • {recipe_obj.get('outlet', recipe_obj.get('service_type', 'Banquets'))} ➔ {recipe_obj.get('division', 'Food')} ➔ {recipe_obj.get('category')} | "
            f"Base Yield: {b_port} Portions | Cost/Portion: ${cost_pp:.2f} | Sell: ${sell_p:.2f} ({fc_pct:.1f}% Cost)"
        )

    notes_df = pd.DataFrame([
        {"Field": "Recipe Title", "Specification": recipe_obj.get("name", "")},
        {"Field": "Execution", "Specification": recipe_obj.get("prep_notes", "")},
        {"Field": "Active Cook Time (mins)", "Specification": str(recipe_obj.get("cook_time_mins", "Auto Heuristic"))},
    ])

    return build_printable_excel_bytes(
        report_title=f"⚖️ PLATESIGMA™ MASTER RECIPE CARD — {recipe_obj.get('name', '').upper()}",
        subtitle=sub_hdr,
        sheets_dict={"Master Spec Sheet": spec_df, "Execution": notes_df},
    )



# ==============================================================================
# SIGMATREE™ DIRECTED ACYCLIC GRAPH (DAG) ENGINE — TIERS T1 ➔ T2 ➔ T3 (➔ T4 BEO)
# ==============================================================================

def get_unified_vault_entries(db_data: Dict[str, Any]) -> List[Dict[str, Any]]:
    """
    Unifies all Menu Specs (T3: Dishes & Drinks) and House Preps (T2: Sauces, Seasonings, Proteins/Preps)
    into a single searchable SigmaTree™ Vault list without breaking SQLite schema compatibility!
    """
    prop_outs = db_data.get("settings", {}).get("property_outlets", DEFAULT_PROPERTY_OUTLETS)
    default_out = prop_outs[0] if prop_outs else "Banquets"
    unified: List[Dict[str, Any]] = []

    for r in db_data.get("plated_recipes", []):
        is_arch = bool(r.get("is_archived", False))
        base_b = "🍽️ Menu Spec" if r.get("division", "Food") == "Food" else "🍸 Beverage Spec"
        _u_chaf_r = infer_default_recipe_uses_chafer(db_data, r)
        unified.append({
            "tier": "T3",
            "badge": f"🗄️ [ARCHIVED] {base_b}" if is_arch else base_b,
            "name": r["name"],
            "outlet": r.get("outlet", default_out),
            "division": r.get("division", "Food"),
            "category": r.get("category", "Entrees"),
            "uses_chafer": _u_chaf_r,
            "is_archived": is_arch,
            "record_ref": r,
        })

    for s in db_data.get("sub_recipes", []):
        is_arch_s = bool(s.get("is_archived", False))
        inf_cat = s.get("category") or classify_unmapped_course(s["name"])
        if inf_cat not in CATEGORY_OPTIONS:
            inf_cat = "Sauces"
        inf_div = s.get("division") or ("Beverage" if inf_cat in BEVERAGE_CATEGORIES else "Food")
        unified.append({
            "tier": "T2",
            "badge": "🗄️ [ARCHIVED] 🥣 House Prep" if is_arch_s else "🥣 House Prep",
            "name": s["name"],
            "outlet": s.get("outlet", default_out),
            "division": inf_div,
            "category": inf_cat,
            "uses_chafer": bool(s.get("uses_chafer", False)),
            "is_archived": is_arch_s,
            "record_ref": s,
        })
    return unified


RECIPE_BOOK_ICON_OPTIONS: List[str] = [
    "📚", "🍽️", "🔥", "☕", "🍸", "🍂", "🎄", "☀️", "🌸", "🥂", "🥩", "🥗", "🍰", "🏨", "⭐",
]


def _default_icon_for_outlet_book(outlet_name: str) -> str:
    low = str(outlet_name or "").lower()
    if any(k in low for k in ("banquet", "cater", "event")):
        return "🍽️"
    if any(k in low for k in ("grill", "restaurant", "kitchen", "bistro", "steak")):
        return "🔥"
    if any(k in low for k in ("coffee", "cafe", "market", "bakery", "pastry")):
        return "☕"
    if any(k in low for k in ("bar", "lounge", "pool", "cocktail")):
        return "🍸"
    if any(k in low for k in ("room", "ird")):
        return "🏨"
    return "📚"


def ensure_recipe_books_config(db_data: Dict[str, Any]) -> List[Dict[str, str]]:
    """
    Ensures `db_data["settings"]["sigmatree_recipe_books"]` holds the hotel's custom & outlet recipe books.
    (Note: `"master"` — ⭐ Master Catalog — is always the virtual top-level source of truth containing all recipes.)
    """
    s = db_data.setdefault("settings", {})
    deleted_ids = set(s.get("sigmatree_deleted_book_ids") or [])
    books = s.get("sigmatree_recipe_books")
    if not isinstance(books, list) or not books:
        outlets = s.get("property_outlets") or list(DEFAULT_PROPERTY_OUTLETS)
        books = []
        for out_nm in outlets:
            slug = re.sub(r"[^a-z0-9]+", "_", str(out_nm).lower()).strip("_") or "book"
            if slug in deleted_ids:
                continue
            books.append({
                "id": slug,
                "name": str(out_nm).strip(),
                "icon": _default_icon_for_outlet_book(out_nm),
                "book_type": "Outlet Book",
            })
    else:
        clean_books: List[Dict[str, str]] = []
        seen_ids: set = set()
        for b in books:
            if not isinstance(b, dict):
                continue
            bid = str(b.get("id") or "").strip()
            bnm = str(b.get("name") or "").strip()
            if not bid or not bnm or bid == "master" or bid in seen_ids:
                continue
            seen_ids.add(bid)
            clean_books.append({
                "id": bid,
                "name": bnm,
                "icon": str(b.get("icon") or "📚"),
                "book_type": str(b.get("book_type") or "Custom Book"),
            })
        books = clean_books
    s["sigmatree_recipe_books"] = books
    return books


def get_master_recipe_book_name(db_data: Dict[str, Any]) -> str:
    s = db_data.get("settings") or {}
    nm = str(s.get("sigmatree_master_book_name") or "").strip()
    return nm or "Master Catalog"


def set_master_recipe_book_name(db_data: Dict[str, Any], new_name: str) -> str:
    clean = str(new_name or "").strip() or "Master Catalog"
    db_data.setdefault("settings", {})["sigmatree_master_book_name"] = clean
    return clean


def get_favorites_recipe_book_name(db_data: Dict[str, Any]) -> str:
    s = db_data.get("settings") or {}
    nm = str(s.get("sigmatree_favorites_book_name") or "").strip()
    return nm or "Favorites"


def set_favorites_recipe_book_name(db_data: Dict[str, Any], new_name: str) -> str:
    clean = str(new_name or "").strip() or "Favorites"
    db_data.setdefault("settings", {})["sigmatree_favorites_book_name"] = clean
    return clean


def rename_recipe_book(
    db_data: Dict[str, Any],
    book_id: str,
    new_name: str,
    new_icon: Optional[str] = None,
) -> Dict[str, str]:
    """
    Renames ANY Recipe Book in-place (Master Catalog, Favorites, Outlet Books, or Custom Books)
    while preserving its stable `id` so 100% of recipe assignments stay intact!
    """
    clean_nm = str(new_name or "").strip()
    if not clean_nm:
        raise ValueError("Recipe Book name cannot be blank.")
    if book_id == "master":
        saved = set_master_recipe_book_name(db_data, clean_nm)
        return {"id": "master", "name": saved, "icon": "📚", "book_type": "Master Catalog"}
    if book_id == "__favorites__":
        saved = set_favorites_recipe_book_name(db_data, clean_nm)
        return {"id": "__favorites__", "name": saved, "icon": "⭐", "book_type": "Smart Favorites"}
    books = ensure_recipe_books_config(db_data)
    for b in books:
        if b["id"] == book_id:
            b["name"] = clean_nm
            if new_icon and new_icon in RECIPE_BOOK_ICON_OPTIONS:
                b["icon"] = new_icon
            return dict(b)
    raise ValueError(f"Recipe Book '{book_id}' not found.")


def set_recipe_favorite(recipe_obj: Dict[str, Any], is_favorite: bool) -> bool:
    """Manually stars or unstars a recipe as a chef Favorite."""
    val = bool(is_favorite)
    recipe_obj["is_favorite"] = val
    return val


def record_recipe_usage(
    recipe_obj: Dict[str, Any],
    event: str = "open",
    *,
    now_str: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Naturally tracks kitchen usage on a recipe so the Smart '⭐ Favorites' book
    and '⭐ Favorites & Most Used' sort stay up to date automatically!
    Events: 'open' (+1), 'print' (+5 weight), 'beo' (+3 weight), 'edit' (+1).
    """
    ev = str(event or "open").strip().lower()
    if ev == "print":
        recipe_obj["print_count"] = int(recipe_obj.get("print_count", 0) or 0) + 1
    elif ev == "beo":
        recipe_obj["beo_usage_count"] = int(recipe_obj.get("beo_usage_count", 0) or 0) + 1
    else:
        recipe_obj["open_count"] = int(recipe_obj.get("open_count", 0) or 0) + 1
    recipe_obj["last_used_at"] = now_str or datetime.now().strftime("%b %d, %Y • %I:%M %p")
    return {
        "open_count": int(recipe_obj.get("open_count", 0) or 0),
        "print_count": int(recipe_obj.get("print_count", 0) or 0),
        "beo_usage_count": int(recipe_obj.get("beo_usage_count", 0) or 0),
        "activity_score": get_recipe_activity_score(recipe_obj),
    }


def get_recipe_activity_score(recipe_obj: Dict[str, Any]) -> int:
    """Weighted natural usage score: Prints (x5) + BEO Hits (x3) + Opens (x1)."""
    opens = int(recipe_obj.get("open_count", 0) or 0)
    prints = int(recipe_obj.get("print_count", 0) or 0)
    beos = int(recipe_obj.get("beo_usage_count", 0) or 0)
    return (prints * 5) + (beos * 3) + opens


def get_favorites_entry_keys(
    entries: List[Dict[str, Any]],
    *,
    min_auto_score: int = 2,
    max_auto_promoted: int = 12,
) -> set:
    """
    Returns the set of `'T3::Name'` / `'T2::Name'` keys that belong in the Smart '⭐ Favorites' book:
      1) EVERY recipe manually starred (`is_favorite == True`)
      2) Plus up to `max_auto_promoted` most-used/printed non-starred recipes with `activity_score >= min_auto_score`!
    """
    starred_keys: set = set()
    auto_candidates: List[Tuple[int, str, str]] = []
    for e in entries:
        if e.get("is_archived"):
            continue
        rec = e["record_ref"]
        ek = f"{e['tier']}::{e['name']}"
        if bool(rec.get("is_favorite", False)):
            starred_keys.add(ek)
        else:
            sc = get_recipe_activity_score(rec)
            if sc >= min_auto_score:
                auto_candidates.append((sc, str(e["name"]).lower(), ek))
    auto_candidates.sort(key=lambda x: (-x[0], x[1]))
    auto_keys = {ek for _, _, ek in auto_candidates[:max_auto_promoted]}
    return starred_keys | auto_keys


def parse_recipe_timestamp(ts_val: Any) -> float:
    """Parses PlateSigma™ human timestamps ('Dec 23, 2026 • 07:41 PM') or ISO strings into epoch seconds."""
    s = str(ts_val or "").strip()
    if not s:
        return 0.0
    for fmt in (
        "%b %d, %Y • %I:%M %p",
        "%b %d, %Y %I:%M %p",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d",
        "%m/%d/%Y",
    ):
        try:
            return datetime.strptime(s, fmt).timestamp()
        except ValueError:
            continue
    return 0.0


RECIPE_CATALOG_SORT_OPTIONS: List[str] = [
    "🔤 Alphabetical (A → Z)",
    "🔤 Alphabetical (Z → A)",
    "⭐ Favorites & Most Used",
    "🕒 Recently Updated (Newest)",
    "💰 Food Cost % (Highest First)",
    "💚 Food Cost % (Lowest First)",
    "💵 Cost / Portion or Batch (Highest)",
    "📚 Tier (Menu T3 → Prep T2)",
    "⚠️ Incomplete / $0 SKU First",
]


def sort_recipe_catalog_entries(
    db_data: Dict[str, Any],
    scored_entries: List[Tuple[float, Dict[str, Any]]],
    sort_by: str = "🔤 Alphabetical (A → Z)",
    *,
    search_query: str = "",
    lineage_cache: Optional[Dict[str, Dict[str, Any]]] = None,
    audit_cache: Optional[Dict[str, Dict[str, Any]]] = None,
) -> List[Dict[str, Any]]:
    """
    Sorts Recipe Book catalog entries cleanly using the chef's selected sort option.
    Default is pure Alphabetical (A → Z) across ALL tiers (T2 + T3 unified!).
    When a search query is active with the default A→Z sort, relevance ranks matches first;
    picking any explicit sort (Favorites, Food Cost %, Recently Updated, etc.) honors that sort!
    """
    has_q = bool(str(search_query or "").strip())
    sb = str(sort_by or RECIPE_CATALOG_SORT_OPTIONS[0])
    lin_c = lineage_cache if lineage_cache is not None else {}
    aud_c = audit_cache if audit_cache is not None else {}

    def _get_lin(e: Dict[str, Any]) -> Dict[str, Any]:
        ek = f"{e['tier']}::{e['name']}"
        if ek not in lin_c:
            lin_c[ek] = compute_sigmatree_recipe_lineage(db_data, e["record_ref"], e["tier"])
        return lin_c[ek]

    def _get_aud(e: Dict[str, Any]) -> Dict[str, Any]:
        ek = f"{e['tier']}::{e['name']}"
        if ek not in aud_c:
            aud_c[ek] = audit_recipe_cost_completeness(db_data, e["record_ref"])
        return aud_c[ek]

    if has_q and sb == RECIPE_CATALOG_SORT_OPTIONS[0]:
        ordered = sorted(scored_entries, key=lambda x: (-x[0], str(x[1]["name"]).lower()))
        return [e for _, e in ordered]

    items = [e for _, e in scored_entries]
    if sb == "🔤 Alphabetical (Z → A)":
        items.sort(key=lambda e: str(e["name"]).lower(), reverse=True)
    elif sb == "⭐ Favorites & Most Used":
        items.sort(
            key=lambda e: (
                0 if bool(e["record_ref"].get("is_favorite", False)) else 1,
                -get_recipe_activity_score(e["record_ref"]),
                -parse_recipe_timestamp(e["record_ref"].get("last_used_at")),
                str(e["name"]).lower(),
            )
        )
    elif sb == "🕒 Recently Updated (Newest)":
        items.sort(
            key=lambda e: (
                -parse_recipe_timestamp(e["record_ref"].get("updated_at")),
                str(e["name"]).lower(),
            )
        )
    elif sb == "💰 Food Cost % (Highest First)":
        def _fc_hi(e: Dict[str, Any]) -> Tuple[int, float, str]:
            fc = _get_lin(e).get("fc_pct")
            return (0 if fc is not None else 1, -(float(fc) if fc is not None else -1.0), str(e["name"]).lower())
        items.sort(key=_fc_hi)
    elif sb == "💚 Food Cost % (Lowest First)":
        def _fc_lo(e: Dict[str, Any]) -> Tuple[int, float, str]:
            fc = _get_lin(e).get("fc_pct")
            return (0 if fc is not None else 1, (float(fc) if fc is not None else 999999.0), str(e["name"]).lower())
        items.sort(key=_fc_lo)
    elif sb == "💵 Cost / Portion or Batch (Highest)":
        items.sort(
            key=lambda e: (
                -float(_get_lin(e).get("unit_cost", 0.0) or 0.0),
                str(e["name"]).lower(),
            )
        )
    elif sb == "📚 Tier (Menu T3 → Prep T2)":
        items.sort(key=lambda e: (0 if e["tier"] == "T3" else 1, str(e["name"]).lower()))
    elif sb == "⚠️ Incomplete / $0 SKU First":
        items.sort(
            key=lambda e: (
                0 if not _get_aud(e)["is_complete"] else 1,
                -int(_get_aud(e).get("flagged_total", 0) or 0),
                str(e["name"]).lower(),
            )
        )
    else:
        items.sort(key=lambda e: str(e["name"]).lower())
    return items


def create_recipe_book(
    db_data: Dict[str, Any],
    name: str,
    icon: str = "📚",
    book_type: str = "Seasonal / Custom",
) -> Dict[str, str]:
    books = ensure_recipe_books_config(db_data)
    clean_nm = str(name or "").strip()
    if not clean_nm:
        raise ValueError("Recipe Book name cannot be blank.")
    base_slug = re.sub(r"[^a-z0-9]+", "_", clean_nm.lower()).strip("_")[:24] or "book"
    existing_ids = {b["id"] for b in books} | {"master"}
    bid = base_slug
    idx = 2
    while bid in existing_ids:
        bid = f"{base_slug}_{idx}"
        idx += 1
    new_b = {
        "id": bid,
        "name": clean_nm,
        "icon": icon if icon in RECIPE_BOOK_ICON_OPTIONS else "📚",
        "book_type": str(book_type or "Seasonal / Custom"),
    }
    books.append(new_b)
    del_ids = [x for x in (db_data.setdefault("settings", {}).get("sigmatree_deleted_book_ids") or []) if x != bid]
    db_data["settings"]["sigmatree_deleted_book_ids"] = del_ids
    return new_b


def delete_recipe_book(db_data: Dict[str, Any], book_id: str) -> bool:
    if not book_id or book_id == "master":
        return False
    books = ensure_recipe_books_config(db_data)
    before = len(books)
    books[:] = [b for b in books if b["id"] != book_id]
    if len(books) < before:
        del_ids = list(db_data.setdefault("settings", {}).get("sigmatree_deleted_book_ids") or [])
        if book_id not in del_ids:
            del_ids.append(book_id)
        db_data["settings"]["sigmatree_deleted_book_ids"] = del_ids
        for coll in ("plated_recipes", "sub_recipes"):
            for r in db_data.get(coll, []):
                if isinstance(r.get("recipe_books"), list) and book_id in r["recipe_books"]:
                    r["recipe_books"] = [x for x in r["recipe_books"] if x != book_id]
        return True
    return False


def get_recipe_assigned_books(db_data: Dict[str, Any], recipe_obj: Dict[str, Any]) -> List[str]:
    """
    Returns the list of Book IDs a recipe is published into.
    If `recipe_books` is explicitly stored on the recipe, honors it (even if empty — Master-only);
    otherwise defaults to the book matching the recipe's `outlet` so legacy recipes appear cleanly on the shelf!
    """
    books = ensure_recipe_books_config(db_data)
    valid_ids = {b["id"] for b in books}
    if isinstance(recipe_obj.get("recipe_books"), list):
        return [bid for bid in recipe_obj["recipe_books"] if bid in valid_ids]
    out_nm = str(recipe_obj.get("outlet", "") or "").strip().lower()
    if out_nm:
        for b in books:
            if b["name"].strip().lower() == out_nm or b["id"] == re.sub(r"[^a-z0-9]+", "_", out_nm).strip("_"):
                return [b["id"]]
    return [books[0]["id"]] if books else []


def set_recipe_assigned_books(db_data: Dict[str, Any], recipe_obj: Dict[str, Any], book_ids: List[str]) -> List[str]:
    valid_ids = {b["id"] for b in ensure_recipe_books_config(db_data)}
    clean = list(dict.fromkeys([bid for bid in (book_ids or []) if bid in valid_ids]))
    recipe_obj["recipe_books"] = clean
    return clean


def clone_recipe_to_book(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    tier: str,
    target_book_id: str,
    new_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Creates an independent copy (variant) of a Master recipe and assigns it to `target_book_id`."""
    books = ensure_recipe_books_config(db_data)
    target_b = next((b for b in books if b["id"] == target_book_id), None)
    b_suffix = target_b["name"] if target_b else "Variant"
    coll_key = "sub_recipes" if tier == "T2" else "plated_recipes"
    existing_nms = {str(r.get("name", "")).strip().lower() for r in db_data.get(coll_key, [])}

    base_nm = str(new_name or f"{recipe_obj['name']} ({b_suffix})").strip()
    cand_nm = base_nm
    idx = 2
    while cand_nm.lower() in existing_nms:
        cand_nm = f"{base_nm} #{idx}"
        idx += 1

    cloned = json.loads(json.dumps(recipe_obj))
    cloned["name"] = cand_nm
    cloned["recipe_books"] = [target_book_id] if target_b else []
    if target_b and target_b["name"] in (db_data.get("settings", {}).get("property_outlets") or []):
        cloned["outlet"] = target_b["name"]
        if tier == "T3":
            cloned["service_type"] = target_b["name"]
    if tier == "T3":
        cloned["beo_aliases"] = []
    db_data.setdefault(coll_key, []).append(cloned)
    return cloned


def compute_sigmatree_recipe_lineage(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    tier: str,
) -> Dict[str, Any]:
    """
    Computes the live SigmaTree™ T1 -> T2 -> T3 Lineage & Quick Cost Card metrics for any recipe:
      - `built_from_preps`: nested T2 House Preps (with their qty/unit & nested children count)
      - `built_from_skus`: direct T1 Pantry SKUs (with vendor, sku & priced status)
      - `feeds_into_recipes`: every parent T2/T3 recipe that consumes this T2 House Prep
      - `unit_cost` & `fc_pct` (for T3 color-coded cards)
    """
    rec_nm = str(recipe_obj.get("name", "")).strip()
    sub_map = {s["name"]: s for s in db_data.get("sub_recipes", [])}
    built_from_preps: List[Dict[str, Any]] = []
    built_from_skus: List[Dict[str, Any]] = []
    raw_batch_cost = 0.0

    for it in recipe_obj.get("items", []):
        q = float(it.get("qty", 0.0) or 0.0)
        u = str(it.get("unit", "oz") or "oz")
        oz_q = q * UNIT_TO_OZ.get(u, 1.0)
        if it.get("type") == "Sub-Recipe":
            s_nm = str(it.get("name", "")).strip()
            c_oz = get_sub_recipe_cost_per_oz(db_data, s_nm, True)
            raw_batch_cost += oz_q * c_oz
            sub_ref = sub_map.get(s_nm)
            nested_cnt = len(sub_ref.get("items", [])) if sub_ref else 0
            built_from_preps.append({
                "name": s_nm,
                "qty_str": f"{q:g} {u}",
                "nested_items": nested_cnt,
                "exists": sub_ref is not None,
            })
        else:
            ing_o = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
            p_y = get_effective_line_prep_yield_pct(db_data, it)
            c_oz = get_ingredient_cost_per_oz(db_data, it.get("name", ""), True, sku=str(it.get("sku", "")), prep_yield_pct=p_y)
            raw_batch_cost += oz_q * c_oz
            built_from_skus.append({
                "name": ing_o["name"] if ing_o else str(it.get("name", "")),
                "sku": str(ing_o.get("sku", it.get("sku", ""))) if ing_o else str(it.get("sku", "MISSING")),
                "vendor": str(ing_o.get("vendor", "Unlinked")) if ing_o else "Unlinked",
                "qty_str": f"{q:g} {u}",
            })

    feeds_into: List[Dict[str, str]] = []
    if tier == "T2":
        for p_tier, coll in (("T2", "sub_recipes"), ("T3", "plated_recipes")):
            for pr in db_data.get(coll, []):
                if pr.get("name") == rec_nm:
                    continue
                if any(pit.get("type") == "Sub-Recipe" and pit.get("name") == rec_nm for pit in pr.get("items", [])):
                    feeds_into.append({
                        "tier": p_tier,
                        "name": pr["name"],
                        "outlet": str(pr.get("outlet", "Banquets")),
                    })

    if tier == "T3":
        base_p = max(1.0, float(recipe_obj.get("base_portions", 1) or 1))
        fry_c = get_recipe_fryer_oil_cost_and_oz(db_data, recipe_obj, scale_factor=1.0, apply_fryer_toggle=bool(db_data.get("settings", {}).get("toggle_fryer_oil", True)))
        per_port = round((raw_batch_cost + float(fry_c.get("cost_dollars", 0.0))) / base_p, 2)
        sell_p = float(recipe_obj.get("current_menu_price", 0.0) or 0.0)
        fc_pct = round((per_port / sell_p) * 100.0, 1) if sell_p > 0 else None
        cost_label = f"${per_port:,.2f} / port"
    else:
        bq = max(0.05, float(recipe_obj.get("batch_yield_qty", 1.0) or 1.0))
        bu = str(recipe_obj.get("batch_yield_unit", "oz") or "oz")
        c_oz_s = get_sub_recipe_cost_per_oz(db_data, rec_nm, True)
        batch_c = round(bq * UNIT_TO_OZ.get(bu, 1.0) * c_oz_s, 2)
        per_port = batch_c
        fc_pct = None
        cost_label = f"${batch_c:,.2f} / {bq:g} {bu}"

    return {
        "built_from_preps": built_from_preps,
        "built_from_skus": built_from_skus,
        "feeds_into_recipes": feeds_into,
        "unit_cost": per_port,
        "cost_label": cost_label,
        "fc_pct": fc_pct,
    }


def validate_sigmatree_dag(
    db_data: Dict[str, Any],
    parent_name: str,
    parent_tier: str,
    candidate_items: List[Dict[str, Any]],
) -> Tuple[bool, str]:
    """
    Enforces PlateSigma™'s Strict Upward-Only Culinary DAG Rules:
      1) T1 (Vault SKUs) -> can enter T2 or T3.
      2) T2 (House Preps) -> made ONLY of T1s and lower-depth T2s (NEVER T3 Menu Specs!).
      3) Acyclic Cycle Shield -> A T2 recipe can NEVER contain itself directly or indirectly (e.g., A -> B -> A).
      4) T3 (Menu Specs) -> made of T2s alongside T1s (and feed upward into T4 Banquet BEOs).
    """
    plated_names = {r["name"].strip().lower() for r in db_data.get("plated_recipes", [])}
    sub_map = {s["name"].strip().lower(): s for s in db_data.get("sub_recipes", [])}
    p_low = parent_name.strip().lower()

    for it in candidate_items:
        it_type = it.get("type", "Ingredient")
        c_name = str(it.get("name", "")).strip()
        c_low = c_name.lower()

        if it_type == "Menu Spec" or (parent_tier == "T2" and c_low in plated_names and c_low not in sub_map):
            return (
                False,
                f"SigmaTree™ Tier Guard: '{c_name}' is a Menu Dish/Drink (T3) and cannot be placed inside a House Prep (T2).",
            )

        if it_type == "Sub-Recipe":
            if c_low == p_low:
                return False, f"SigmaTree™ Cycle Guard: '{parent_name}' cannot list itself as an ingredient."

            # Depth-first cycle detection across existing T2 graph
            visited = set()

            def _has_path_to_parent(cur_sub_low: str) -> bool:
                if cur_sub_low == p_low:
                    return True
                if cur_sub_low in visited:
                    return False
                visited.add(cur_sub_low)
                sub_obj = sub_map.get(cur_sub_low)
                if not sub_obj:
                    return False
                for child_it in sub_obj.get("items", []):
                    if child_it.get("type") == "Sub-Recipe":
                        if _has_path_to_parent(str(child_it.get("name", "")).strip().lower()):
                            return True
                return False

            if parent_tier == "T2" and _has_path_to_parent(c_low):
                return (
                    False,
                    f"SigmaTree™ Cycle Guard: Adding '{c_name}' inside '{parent_name}' would create a circular loop!",
                )

    return True, "Valid SigmaTree™ DAG"


def build_sigmatree_branches(
    db_data: Dict[str, Any],
    root_recipe: Dict[str, Any],
    root_scale_factor: float = 1.0,
    depth: int = 0,
    visited: Optional[set] = None,
) -> List[Dict[str, Any]]:
    """
    Recursively builds the nested SigmaTree™ hierarchy underneath any T3 Dish or T2 House Prep:
      - Direct T2 components on the dish become side-by-side sibling branches (e.g., 'Birria Beef' NEXT TO 'Alabama White Sauce').
      - Child T2s inside a T2 become nested children inside that branch (e.g., 'Beef Rub' & 'Chili Paste' INSIDE 'Birria Beef').
      - Computes BOTH the House Standard Batch (1x) AND the Exact Scaled Requirement for the active scaler target!
    """
    if depth > 8:
        return []
    if visited is None:
        visited = set()

    sub_lookup = {s["name"]: s for s in db_data.get("sub_recipes", [])}
    branches: List[Dict[str, Any]] = []

    for it in root_recipe.get("items", []):
        if it.get("type") != "Sub-Recipe":
            continue
        sub_name = it.get("name", "")
        if sub_name in visited or sub_name not in sub_lookup:
            continue

        sub_obj = sub_lookup[sub_name]
        req_qty_in_parent_unit = round(float(it.get("qty", 0.0)) * root_scale_factor, 3)
        parent_unit = it.get("unit", "oz")
        req_oz = req_qty_in_parent_unit * UNIT_TO_OZ.get(parent_unit, 1.0)

        house_y_qty = float(sub_obj.get("batch_yield_qty", 1.0))
        house_y_unit = sub_obj.get("batch_yield_unit", "oz")
        house_y_oz = max(0.0001, house_y_qty * UNIT_TO_OZ.get(house_y_unit, 1.0))

        # Exact fraction/multiple of the House Batch needed for the scaled parent
        sub_scale_needed = req_oz / house_y_oz
        req_in_batch_unit = round(req_oz / UNIT_TO_OZ.get(house_y_unit, 1.0), 2)
        c_oz = get_sub_recipe_cost_per_oz(db_data, sub_name, True)

        next_visited = set(visited) | {sub_name}
        child_branches = build_sigmatree_branches(
            db_data, sub_obj, root_scale_factor=sub_scale_needed, depth=depth + 1, visited=next_visited
        )

        branch_audit = audit_recipe_cost_completeness(db_data, sub_obj)
        branches.append({
            "name": sub_name,
            "sub_obj": sub_obj,
            "cost_audit": branch_audit,
            "house_batch_qty": house_y_qty,
            "house_batch_unit": house_y_unit,
            "house_batch_cost": round(house_y_oz * c_oz, 2),
            "required_qty_parent_unit": round(req_qty_in_parent_unit, 2),
            "parent_unit": parent_unit,
            "required_in_batch_unit": req_in_batch_unit,
            "sub_scale_needed": sub_scale_needed,
            "lead_time_hours": float(sub_obj.get("lead_time_hours", 4.0)),
            "prep_notes": sub_obj.get("prep_notes", ""),
            "children": child_branches,
        })

    return branches


def build_sigmatree_packet_excel_bytes(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    q_factor_pct: float = 2.5,
) -> bytes:
    """
    Exports a complete Multi-Tab SigmaTree™ Kitchen Prep Packet (.xlsx):
      - Tab 1: Primary Spec Sheet
      - Tab 2: Execution
      - Tabs 3..N: Every nested House Prep (T2) in the SigmaTree™ hierarchy so a cook has all 4-5 specs in one packet!
    """
    import pandas as pd

    is_sub = "batch_yield_qty" in recipe_obj and "base_portions" not in recipe_obj

    def _make_spec_df(r_target: Dict[str, Any]) -> Tuple[pd.DataFrame, float]:
        rows = []
        tot_c = 0.0
        for it in r_target.get("items", []):
            qty = float(it.get("qty", 0.0))
            unit = it.get("unit", "oz")
            oz = qty * UNIT_TO_OZ.get(unit, 1.0)
            if it.get("type") == "Ingredient":
                ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
                sku_code = ing.get("sku", it.get("sku", "N/A")) if ing else it.get("sku", "N/A")
                purveyor = ing.get("vendor", "TBD") if ing else "TBD"
                v_yield = float(ing.get("yield_pct", 100.0)) if ing else 100.0
                p_yield = get_effective_line_prep_yield_pct(db_data, it)
                comb_y = (v_yield / 100.0) * (p_yield / 100.0)
                c_oz = get_ingredient_cost_per_oz(db_data, it.get("name", ""), True, sku=sku_code, prep_yield_pct=p_yield)
                ap_pull = round(qty / comb_y, 2) if comb_y > 0 else qty
                disp_name = ing["name"] if ing else it.get("name", "")
            else:
                sku_code = "HOUSE-PREP"
                purveyor = "In-House SigmaTree™"
                v_yield, p_yield = 100.0, 100.0
                c_oz = get_sub_recipe_cost_per_oz(db_data, it.get("name", ""), True)
                ap_pull = qty
                disp_name = f"🥣 {it.get('name', '')}"
            line_c = round(oz * c_oz, 2)
            tot_c += line_c
            rows.append({
                "Component / Ingredient": disp_name,
                "SKU": sku_code,
                "Purveyor": purveyor,
                "Spec Qty": qty,
                "Unit": unit,
                "Vault Yield %": v_yield,
                "Prep Yield %": p_yield,
                "AP Pull Qty": ap_pull,
                "Line Cost ($)": line_c,
            })
        fry_inf = get_recipe_fryer_oil_cost_and_oz(db_data, r_target, scale_factor=1.0, apply_fryer_toggle=bool(db_data.get("settings", {}).get("toggle_fryer_oil", True)))
        if fry_inf["applies"]:
            tot_c += fry_inf["cost_dollars"]
            rows.append({
                "Component / Ingredient": f"🍟 Fryer Oil ({fry_inf['for_label']} • {fry_inf['oil_name']})",
                "SKU": fry_inf["oil_sku"],
                "Purveyor": fry_inf["vendor"],
                "Spec Qty": fry_inf["oil_oz"],
                "Unit": "oz",
                "Vault Yield %": 100.0,
                "Prep Yield %": 100.0,
                "AP Pull Qty": fry_inf["oil_oz"],
                "Line Cost ($)": fry_inf["cost_dollars"],
            })
        return pd.DataFrame(rows), tot_c

    main_df, raw_cost_total = _make_spec_df(recipe_obj)
    sheets: Dict[str, Any] = {"1. Primary Spec": main_df}

    exec_rows = [
        {"Field": "Recipe Name", "Specification": recipe_obj.get("name", "")},
        {"Field": "Execution", "Specification": recipe_obj.get("prep_notes", "")},
    ]
    sheets["2. Execution"] = pd.DataFrame(exec_rows)

    # Flatten all nested T2 branches in breadth/depth order without duplicates
    branches = build_sigmatree_branches(db_data, recipe_obj, root_scale_factor=1.0)
    seen_subs = set()

    def _collect_sub_sheets(b_list: List[Dict[str, Any]]):
        for b in b_list:
            snm = b["name"]
            if snm not in seen_subs:
                seen_subs.add(snm)
                s_df, _ = _make_spec_df(b["sub_obj"])
                sh_label = f"Prep - {snm}"[:31]
                sheets[sh_label] = s_df
            if b["children"]:
                _collect_sub_sheets(b["children"])

    _collect_sub_sheets(branches)

    if is_sub:
        sub_hdr = f"SIGMATREE™ HOUSE PREP • Batch Yield: {recipe_obj.get('batch_yield_qty')} {recipe_obj.get('batch_yield_unit')} | Batch Cost: ${raw_cost_total:,.2f}"
    else:
        b_port = max(1, int(recipe_obj.get("base_portions", 1)))
        loaded_tot = raw_cost_total
        cost_pp = loaded_tot / b_port
        sub_hdr = f"SIGMATREE™ FULL DISH PACKET • Base: {b_port} Portions | Cost/Portion: ${cost_pp:.2f} | Linked Preps: {len(seen_subs)}"

    return build_printable_excel_bytes(
        report_title=f"🌳 SIGMATREE™ MASTER PACKET — {recipe_obj.get('name', '').upper()}",
        subtitle=sub_hdr,
        sheets_dict=sheets,
    )


# ==============================================================================
# v7.7: SKU STATUS INSPECTOR, RECURSIVE $0.00 COST AUDITOR & DEEP DAG RIPPLE
# ==============================================================================

def is_missing_or_unpriced_ing(ing: Optional[Dict[str, Any]]) -> Tuple[bool, bool, str, str]:
    """
    Returns (is_missing_sku, is_zero_price, display_sku, status_badge) for any Ingredient Vault lookup!
      - Distinguishes real linked purveyor SKUs (e.g., `8252967` -> `✅ Linked SKU`)
        from unmapped placeholders (`MISSING-105` -> `⚠️ MISSING SKU`)
        and $0.00 unpriced items (`⚠️ $0.00 Unpriced`).
    """
    if not ing:
        return True, True, "⚠️ MISSING SKU", "⚠️ Missing SKU ($0.00)"
    raw_sku = str(ing.get("sku", "")).strip()
    status_str = str(ing.get("sku_status", ""))
    price_val = float(ing.get("price", 0.0) or 0.0)

    is_missing = (
        not raw_sku
        or raw_sku.upper().startswith(("MISSING", "PS-NEW-", "NEW-AUTO"))
        or "missing sku" in status_str.lower()
    )
    is_zero = price_val <= 0.0

    if is_missing:
        disp_sku = f"⚠️ MISSING ({raw_sku})" if raw_sku and not raw_sku.upper().startswith("MISSING-SKU") else "⚠️ MISSING SKU"
        badge = "⚠️ Missing SKU ($0.00)" if is_zero else "⚠️ Missing SKU (Temp $)"
    elif is_zero:
        disp_sku = raw_sku
        badge = "⚠️ $0.00 Price (Set AP $)"
    else:
        disp_sku = raw_sku
        badge = "✅ Linked SKU"
    return is_missing, is_zero, disp_sku, badge


def audit_recipe_cost_completeness(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    depth: int = 0,
    visited: Optional[set] = None,
) -> Dict[str, Any]:
    """
    Recursively walks any T3 Menu Dish or T2 House Prep through the entire SigmaTree™ DAG
    to detect ANY `$0.00` unpriced or `⚠️ MISSING SKU` ingredient — whether directly on the recipe
    OR buried 2-3 layers deep inside a nested rub/paste/sauce!
    """
    if visited is None:
        visited = set()
    if depth > 10:
        return {"is_complete": True, "missing_sku_items": [], "zero_price_items": [], "flagged_total": 0, "all_flagged_names": []}

    missing_items: List[str] = []
    zero_price_items: List[str] = []
    sub_map = {s["name"]: s for s in db_data.get("sub_recipes", [])}

    for it in recipe_obj.get("items", []):
        if it.get("type") == "Ingredient":
            ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
            is_miss, is_zero, _, _ = is_missing_or_unpriced_ing(ing)
            disp_nm = ing["name"] if ing else it.get("name", "Unknown Item")
            if depth > 0:
                disp_nm = f"{disp_nm} (in {recipe_obj.get('name', 'Sub-Recipe')})"
            if is_miss and disp_nm not in missing_items:
                missing_items.append(disp_nm)
            elif is_zero and disp_nm not in zero_price_items:
                zero_price_items.append(disp_nm)
        else:
            sub_nm = it.get("name", "")
            if sub_nm and sub_nm not in visited:
                next_vis = set(visited) | {sub_nm}
                sub_obj = sub_map.get(sub_nm)
                if not sub_obj:
                    tag = f"{sub_nm} (Unlinked Prep)"
                    if tag not in missing_items:
                        missing_items.append(tag)
                else:
                    child_audit = audit_recipe_cost_completeness(db_data, sub_obj, depth=depth + 1, visited=next_vis)
                    for m_i in child_audit["missing_sku_items"]:
                        if m_i not in missing_items:
                            missing_items.append(m_i)
                    for z_i in child_audit["zero_price_items"]:
                        if z_i not in zero_price_items:
                            zero_price_items.append(z_i)

    all_flagged = missing_items + zero_price_items
    return {
        "is_complete": len(all_flagged) == 0,
        "missing_sku_items": missing_items,
        "zero_price_items": zero_price_items,
        "flagged_total": len(all_flagged),
        "all_flagged_names": all_flagged,
    }


def resolve_missing_sku_and_ripple(
    db_data: Dict[str, Any],
    missing_sku_id: str,
    target_real_sku_id: str,
    remove_placeholder: bool = True,
) -> Dict[str, Any]:
    """
    1-Click Missing-SKU Link & Full T1 -> T2 -> T3 (-> T4) Ripple Resolver:
      Re-wires every T2 House Prep and T3 Menu Dish referencing `missing_sku_id` (or its name)
      onto `target_real_sku_id`, updates display names, optionally removes the temporary `MISSING-###`
      placeholder from the Vault, and returns the full downstream ripple summary!
    """
    target_ing = get_ingredient_obj(db_data, sku=target_real_sku_id)
    missing_ing = get_ingredient_obj(db_data, sku=missing_sku_id)
    if not target_ing or not missing_ing:
        return {"updated_lines": 0, "impacted_preps": [], "impacted_dishes": []}

    miss_sku_clean = str(missing_ing.get("sku", "")).strip()
    miss_name_low = str(missing_ing.get("name", "")).strip().lower()
    real_sku_clean = str(target_ing.get("sku", "")).strip()
    real_name = target_ing["name"]

    updated_lines = 0
    direct_subs = set()
    for s in db_data.get("sub_recipes", []):
        for it in s.get("items", []):
            if it.get("type") == "Ingredient":
                if str(it.get("sku", "")).strip() == miss_sku_clean or str(it.get("name", "")).strip().lower() == miss_name_low:
                    if str(it.get("name", "")).strip() and not str(it.get("chef_label") or "").strip():
                        it["chef_label"] = humanize_distributor_name_to_chef_shorthand(str(it.get("name", "")))
                    it["sku"] = real_sku_clean
                    it["name"] = real_name
                    updated_lines += 1
                    direct_subs.add(s["name"])

    # Walk arbitrary-depth T2 -> T2 chains so grandparent preps & T3 dishes all show in the ripple report!
    all_impacted_subs = set(direct_subs)
    added = True
    while added:
        added = False
        for s in db_data.get("sub_recipes", []):
            if s["name"] in all_impacted_subs:
                continue
            if any(it.get("type") == "Sub-Recipe" and it.get("name") in all_impacted_subs for it in s.get("items", [])):
                all_impacted_subs.add(s["name"])
                added = True

    impacted_dishes = []
    for r in db_data.get("plated_recipes", []):
        hit_dish = False
        for it in r.get("items", []):
            if it.get("type") == "Ingredient":
                if str(it.get("sku", "")).strip() == miss_sku_clean or str(it.get("name", "")).strip().lower() == miss_name_low:
                    if str(it.get("name", "")).strip() and not str(it.get("chef_label") or "").strip():
                        it["chef_label"] = humanize_distributor_name_to_chef_shorthand(str(it.get("name", "")))
                    it["sku"] = real_sku_clean
                    it["name"] = real_name
                    updated_lines += 1
                    hit_dish = True
            elif it.get("type") == "Sub-Recipe" and it.get("name") in all_impacted_subs:
                hit_dish = True
        if hit_dish:
            impacted_dishes.append(r["name"])

    if remove_placeholder and miss_sku_clean != real_sku_clean:
        db_data["ingredients"] = [i for i in db_data.get("ingredients", []) if str(i.get("sku", "")).strip() != miss_sku_clean]

    return {
        "updated_lines": updated_lines,
        "impacted_preps": sorted(all_impacted_subs),
        "impacted_dishes": sorted(impacted_dishes),
    }


def get_deep_impacted_recipes(db_data: Dict[str, Any], ing_name: str = "", sku: str = "") -> Dict[str, List[str]]:
    """
    Arbitrary-depth T1 -> T2 -> T3 DAG Ripple Finder:
    Finds every T2 House Prep and T3 Menu Dish affected when a T1 SKU changes price, yield, or status!
    """
    ing = get_ingredient_obj(db_data, ing_name=ing_name, sku=sku)
    target_sku = str(ing.get("sku", sku)).strip() if ing else str(sku).strip()
    target_nm_low = (ing["name"] if ing else ing_name).strip().lower()

    impacted_subs = set()
    for sub in db_data.get("sub_recipes", []):
        for it in sub.get("items", []):
            if it.get("type") == "Ingredient":
                if (target_sku and str(it.get("sku", "")).strip() == target_sku) or str(it.get("name", "")).strip().lower() == target_nm_low:
                    impacted_subs.add(sub["name"])

    changed = True
    while changed:
        changed = False
        for sub in db_data.get("sub_recipes", []):
            if sub["name"] in impacted_subs:
                continue
            if any(it.get("type") == "Sub-Recipe" and it.get("name") in impacted_subs for it in sub.get("items", [])):
                impacted_subs.add(sub["name"])
                changed = True

    impacted_dishes = []
    for r in db_data.get("plated_recipes", []):
        for it in r.get("items", []):
            if it.get("type") == "Ingredient":
                if (target_sku and str(it.get("sku", "")).strip() == target_sku) or str(it.get("name", "")).strip().lower() == target_nm_low:
                    impacted_dishes.append(r["name"])
                    break
            elif it.get("type") == "Sub-Recipe" and it.get("name") in impacted_subs:
                impacted_dishes.append(r["name"])
                break

    return {"impacted_preps": sorted(impacted_subs), "impacted_dishes": sorted(impacted_dishes)}


def simulate_sub_recipe_cost_per_oz(
    db_data: Dict[str, Any],
    sub_name: str,
    beef_shift_pct: float = 0.0,
    broadline_shift_pct: float = 0.0,
    depth: int = 0,
) -> float:
    """
    True Recursive T1 -> T2 -> T3 Cost Simulator for Tab 8:
    Applies exact vendor-level shocks (Tulsa Beef vs. US Foods/Liquor) to every nested T1 ingredient
    inside every T2 House Prep so vendor price shifts ripple 100% accurately through multi-layer preps!
    """
    if depth > 10:
        return 0.0
    sub = next((s for s in db_data.get("sub_recipes", []) if s["name"] == sub_name), None)
    if not sub:
        return 0.0
    total_sim_batch = 0.0
    for it in sub.get("items", []):
        item_oz = float(it.get("qty", 0.0)) * UNIT_TO_OZ.get(it.get("unit", "oz"), 1.0)
        if it.get("type") == "Ingredient":
            ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
            c_oz = get_ingredient_cost_per_oz(
                db_data, it.get("name", ""), True, sku=it.get("sku", ""), prep_yield_pct=get_effective_line_prep_yield_pct(db_data, it)
            )
            mult = 1.0 + ((beef_shift_pct / 100.0) if (ing and ing.get("vendor") == "Tulsa Beef") else (broadline_shift_pct / 100.0))
            total_sim_batch += item_oz * c_oz * mult
        else:
            total_sim_batch += item_oz * simulate_sub_recipe_cost_per_oz(
                db_data, it.get("name", ""), beef_shift_pct, broadline_shift_pct, depth + 1
            )
    yield_oz = float(sub.get("batch_yield_qty", 1.0)) * UNIT_TO_OZ.get(sub.get("batch_yield_unit", "oz"), 1.0)
    return total_sim_batch / yield_oz if yield_oz > 0 else 0.0


# ==============================================================================
# v7.8: DUAL-ACTION MISSING SKU WORKBENCH + RECIPE-SPECIFIC GENERIC SKU MAPPER
# ==============================================================================

def find_ranked_vault_sku_matches_for_generic_term(
    db_data: Dict[str, Any],
    generic_term: str,
    top_k: int = 12,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Given a generic chef recipe term (e.g. 'Salt', 'Brown Sugar', 'Cheese', 'Oil', 'Pepper'),
    returns:
      1) `smart_matches`: Top family/keyword-matched real priced Vault SKUs (e.g. Coarse Kosher Salt,
         Maldon Finishing Sea Salt, Iodized Salt) ranked best-first for 1-click recipe-line mapping!
      2) `other_priced_skus`: All remaining priced Vault SKUs so the chef can still pick any SKU in the property.
    """
    real_ings = [
        i for i in db_data.get("ingredients", [])
        if not is_non_food_item(i) and not bool(i.get("is_archived", False)) and not is_missing_or_unpriced_ing(i)[0] and float(i.get("price", 0.0) or 0.0) > 0.0
    ]
    q_clean = re.sub(r"^⚠️\s*MISSING\s*SKU:\s*", "", str(generic_term), flags=re.IGNORECASE).strip()
    q_low = q_clean.lower()
    q_tokens = [t for t in re.findall(r"[a-z0-9]+", q_low) if len(t) >= 3]
    target_dept, target_fam, _ = classify_ingredient_taxonomy(q_clean)

    scored_hits: List[Tuple[float, Dict[str, Any]]] = []
    other_ings: List[Dict[str, Any]] = []

    for ing in real_ings:
        nm_low = f"{ing.get('name', '')} {ing.get('vendor_invoice_desc', '')} {ing.get('cut_spec', '')}".lower()
        sc = 0.0
        for tok in q_tokens:
            stem = tok[:-1] if tok.endswith("s") and len(tok) > 3 else tok
            if re.search(rf"\b{re.escape(stem)}", nm_low):
                sc += 60.0
            elif stem in nm_low:
                sc += 35.0
        if ing.get("canonical_family") == target_fam:
            sc += 25.0
        elif ing.get("department") == target_dept:
            sc += 10.0

        if sc >= 25.0:
            scored_hits.append((sc, ing))
        else:
            other_ings.append(ing)

    scored_hits.sort(key=lambda x: (-x[0], x[1].get("name", "")))
    smart_matches = [item for _, item in scored_hits[:top_k]]
    smart_skus = {str(i.get("sku")) for i in smart_matches}
    remaining = [i for i in real_ings if str(i.get("sku")) not in smart_skus]
    remaining.sort(key=lambda x: x.get("name", ""))
    return smart_matches, remaining


def cleanup_orphan_missing_placeholder(db_data: Dict[str, Any], candidate_sku: str) -> bool:
    """
    Removes a temporary `MISSING-###` placeholder from `ingredients` ONLY if zero T2/T3 recipes
    still reference it (so mapping 'Salt' on Recipe A to Maldon Salt never breaks 'Salt' on Recipe B!).
    """
    sk = str(candidate_sku or "").strip()
    if not sk.upper().startswith(("MISSING", "PS-NEW-")):
        return False
    for coll in ("sub_recipes", "plated_recipes"):
        for rec in db_data.get(coll, []):
            for it in rec.get("items", []):
                if it.get("type") == "Ingredient" and str(it.get("sku", "")).strip() == sk:
                    return False
    before_len = len(db_data.get("ingredients", []))
    db_data["ingredients"] = [i for i in db_data.get("ingredients", []) if str(i.get("sku", "")).strip() != sk]
    return len(db_data["ingredients"]) < before_len


def map_single_recipe_line_to_vault_sku(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    line_index: int,
    target_real_sku: str,
) -> Dict[str, Any]:
    """
    Recipe-Specific Generic Ingredient Mapper:
    Maps ONLY `recipe_obj['items'][line_index]` to `target_real_sku` (e.g., choosing Maldon Finishing Salt
    for Caramel Tart vs. Coarse Kosher Salt for Brisket Rub vs. Iodized Salt for Pasta Water!)
    without overwriting how 'Salt' is mapped in other recipes!
    """
    target_ing = get_ingredient_obj(db_data, sku=target_real_sku)
    items = recipe_obj.get("items", [])
    if not target_ing or line_index < 0 or line_index >= len(items):
        return {"ok": False, "message": "Invalid line or target SKU."}

    line_it = items[line_index]
    old_sku = str(line_it.get("sku", "")).strip()
    old_name = line_it.get("name", "")

    if old_name and not str(line_it.get("chef_label") or "").strip():
        line_it["chef_label"] = humanize_distributor_name_to_chef_shorthand(old_name)
    line_it["type"] = "Ingredient"
    line_it["sku"] = str(target_ing["sku"]).strip()
    line_it["name"] = target_ing["name"]

    orphan_cleaned = cleanup_orphan_missing_placeholder(db_data, old_sku)
    return {
        "ok": True,
        "recipe_name": recipe_obj.get("name", ""),
        "old_name": old_name,
        "new_sku": str(target_ing["sku"]).strip(),
        "new_name": target_ing["name"],
        "orphan_cleaned": orphan_cleaned,
    }


def quick_price_missing_sku_inline(
    db_data: Dict[str, Any],
    old_missing_sku: str,
    new_real_sku: str,
    new_item_name: str,
    vendor: str,
    pack_size_str: str,
    pricing_mode: str,
    new_price: float,
    yield_pct: float = 100.0,
) -> Dict[str, Any]:
    """
    Option B — Quick Invoice Inline Entry (No Full Invoice Upload Needed!):
    Directly upgrades a `MISSING-###` row in place with the chef's handy invoice SKU, Pack/Size,
    Pricing Mode, and AP Price ($), flips status to `✅ Active`, and ripples the new SKU & cost
    across every linked T2 House Prep and T3 Menu Dish!
    """
    ing = get_ingredient_obj(db_data, sku=old_missing_sku)
    if not ing:
        return {"ok": False, "updated_lines": 0}

    clean_new_sku = str(new_real_sku or "").strip() or str(old_missing_sku).strip()
    clean_name = str(new_item_name or ing.get("name", "")).strip()
    clean_pack = str(pack_size_str or ing.get("pack_size_str", "1/LB")).strip()
    p_val = max(0.0, float(new_price or 0.0))

    _, pq, pu, expl = parse_usf_pack_size(clean_pack)
    if expl == "1 each":
        pq = 1.0
        pu = "lb" if pricing_mode == "Per LB" else "each"

    dept, fam, prim, spec = classify_ingredient_taxonomy_v3(clean_name, vendor, clean_pack)
    b_nm, b_tr = classify_brand(vendor, clean_name, vendor)

    ing.update({
        "sku": clean_new_sku,
        "name": clean_name,
        "vendor_invoice_desc": clean_name,
        "vendor": vendor,
        "brand": b_nm,
        "brand_tier": b_tr,
        "department": dept,
        "canonical_family": fam,
        "primal_subgroup": prim,
        "cut_spec": spec,
        "pack_size_str": clean_pack,
        "pack_qty": pq,
        "pack_unit": pu,
        "pricing_mode": pricing_mode,
        "price": round(p_val, 2),
        "last_price": round(p_val, 2),
        "yield_pct": float(yield_pct or 100.0),
    })
    if p_val > 0.0 and not clean_new_sku.upper().startswith(("MISSING", "PS-NEW-")):
        ing["sku_status"] = "✅ Active"
        ing["birchstreet_id"] = ing.get("birchstreet_id") if ing.get("birchstreet_id") != "BS-MISSING" else "BS-ACTIVE"

    # Ripple SKU ID + friendly name across every T2/T3 line that pointed to `old_missing_sku`!
    old_sk_clean = str(old_missing_sku).strip()
    updated_refs = 0
    for coll in ("sub_recipes", "plated_recipes"):
        for rec in db_data.get(coll, []):
            for it in rec.get("items", []):
                if it.get("type") == "Ingredient" and str(it.get("sku", "")).strip() == old_sk_clean:
                    it["sku"] = clean_new_sku
                    it["name"] = clean_name
                    updated_refs += 1

    propagate_sku_renames(db_data)
    impact = get_deep_impacted_recipes(db_data, ing_name=clean_name, sku=clean_new_sku)
    return {
        "ok": True,
        "sku": clean_new_sku,
        "name": clean_name,
        "updated_lines": updated_refs,
        "impacted_preps": impact["impacted_preps"],
        "impacted_dishes": impact["impacted_dishes"],
    }


def auto_reconcile_missing_skus_with_vault(db_data: Dict[str, Any]) -> Dict[str, Any]:
    """
    Automatic Invoice-to-Recipe Reconciler:
    Whenever invoices are batch-uploaded into Tab 7, scans any existing `MISSING-###` placeholders
    and automatically links & ripples unambiguous matches (while keeping bare generic terms like 'Salt'
    paused if 2+ matching Vault SKUs exist so the chef can pick per-recipe!).
    """
    AMBIGUOUS_BARE = {"salt", "cheese", "pepper", "vinegar", "cream", "herb", "herbs", "spice", "spices"}
    missing_ings = [i for i in list(db_data.get("ingredients", [])) if is_missing_or_unpriced_ing(i)[0]]
    auto_linked = []
    paused_generic = []

    for m_ing in missing_ings:
        m_name = str(m_ing.get("name", "")).strip()
        m_low = m_name.lower()
        m_sku = str(m_ing.get("sku", "")).strip()

        if m_low in AMBIGUOUS_BARE:
            sm_hits, _ = find_ranked_vault_sku_matches_for_generic_term(db_data, m_name, top_k=5)
            if len(sm_hits) >= 2:
                paused_generic.append(m_name)
                continue

        # Look for high-confidence true culinary match among active priced SKUs
        cands = find_smart_sorted_candidates(db_data, m_name, top_k=5)
        best_real = None
        for c in cands:
            c_sk = str(c.get("sku", "")).strip()
            if c_sk == m_sku or c_sk.upper().startswith(("MISSING", "PS-NEW-")) or float(c.get("price", 0.0) or 0.0) <= 0.0:
                continue
            if c["score"] >= 55.0 and is_true_culinary_sku_match(m_name, c["name"], c["canonical_family"], c["cut_spec"]):
                best_real = c
                break

        if best_real is not None:
            rip = resolve_missing_sku_and_ripple(db_data, m_sku, str(best_real["sku"]), remove_placeholder=True)
            auto_linked.append({
                "missing_name": m_name,
                "matched_sku": best_real["sku"],
                "matched_name": best_real["name"],
                "updated_lines": rip["updated_lines"],
            })

    return {"auto_linked": auto_linked, "paused_generic": paused_generic}


# ==============================================================================
# v8.0 & v8.1: NON-FOOD / OS&E ISOLATION, DYNAMIC BIRCHSTREET GL TABLE,
#              COMMERCIAL FRYER OIL ENGINE & LIVE Q-FACTOR INDEX LOOP
# ==============================================================================

def is_non_food_item(ing: Optional[Dict[str, Any]]) -> bool:
    """Returns True if an item belongs to `Non-Food: Paper, Fuel & OS&E` (excluded from Food COGS & Recipe Dropdowns!)."""
    if not ing:
        return False
    dept = str(ing.get("department", "")).strip()
    if dept.startswith("Non-Food:"):
        return True
    if not dept:
        d_inf, _, _, _ = classify_ingredient_taxonomy_v3(
            ing.get("vendor_invoice_desc") or ing.get("name", ""),
            ing.get("vendor", ""),
            ing.get("pack_size_str", ""),
        )
        return d_inf.startswith("Non-Food:")
    return False


def infer_gl_dept_from_code(gl_code: str, gl_name: str = "", account_type: str = "") -> Tuple[str, str]:
    """
    Infers the 2-Tier Hotel Main GL Department (`dept_code`, `dept_label`) from either an 11-digit
    ProfitSword/Hilton GL string (e.g. `26006072500.000` -> `260 — Food 11`) or a hyphenated USALI code.
    """
    cd = str(gl_code or "").strip()
    nm_up = str(gl_name or "").strip().upper()
    m_lead3 = re.match(r"^(200|250|260|350|360|650)", cd)
    if m_lead3:
        d_c = m_lead3.group(1)
        is_11d = len(re.sub(r"\D", "", cd.split(".")[0])) >= 9
        label_map_dt = {
            "200": "200 — Rooms",
            "250": "250 — Food 1",
            "260": "260 — Food 11" if (is_11d or nm_up.endswith("F11")) else "260 — Banquets & Culinary",
            "350": "350 — Beverage 1",
            "360": "360 — Beverage 11" if (is_11d or nm_up.endswith("B11")) else "360 — Banquet Beverage",
            "650": "650 — Retail",
        }
        return d_c, label_map_dt.get(d_c, f"{d_c} — Department")
    if "Beverage" in str(account_type) or cd.startswith("7110"):
        return "360", "360 — Banquet Beverage"
    if "Rooms" in str(account_type):
        return "200", "200 — Rooms"
    if "Retail" in str(account_type):
        return "650", "650 — Retail Market"
    return "260", "260 — Banquets & Culinary"


def normalize_birchstreet_gl_table(
    gl_config: Optional[Any] = None,
) -> List[Dict[str, str]]:
    """
    Normalizes a 2-Tier Hotel General Ledger (`gl_dept_code` + `gl_dept_name` + `gl_code` + `gl_name`),
    upgrading legacy 1-tier rows seamlessly while preserving custom renamed, added, and deleted GL lines!
    """
    if isinstance(gl_config, list) and len(gl_config) > 0:
        out: List[Dict[str, str]] = []
        for idx, row in enumerate(gl_config):
            if not isinstance(row, dict):
                continue
            nm = str(row.get("gl_name") or row.get("Item Class") or row.get("Sub-GL Description") or "").strip()
            cd = str(row.get("gl_code") or row.get("BirchStreet GL Code") or row.get("Sub-GL Account") or "").strip()
            if not nm and not cd:
                continue
            acc_tp = str(row.get("account_type") or row.get("P&L Bucket (COGS vs. OpEx)") or "OpEx - Custom Operating Supply").strip()
            inf_dc, inf_dn = infer_gl_dept_from_code(cd, nm, acc_tp)
            raw_dn = str(row.get("gl_dept_name") or row.get("Main GL Department") or "").strip()
            raw_dc = str(row.get("gl_dept_code") or "").strip()
            if raw_dn and not raw_dc:
                m_dc = re.match(r"^(\d{2,4})\b", raw_dn)
                raw_dc = m_dc.group(1) if m_dc else inf_dc
            dept_c = raw_dc or inf_dc
            dept_n = raw_dn or inf_dn
            out.append({
                "gl_id": str(row.get("gl_id") or f"custom_{idx + 1}"),
                "gl_dept_code": dept_c,
                "gl_dept_name": dept_n,
                "gl_name": nm or f"Custom GL {cd}",
                "gl_code": cd or "7000-00",
                "account_type": acc_tp,
                "system_anchor": str(row.get("system_anchor") or ""),
                "match_keywords": str(row.get("match_keywords") or "").strip(),
                "assigned_outlet": str(row.get("assigned_outlet") or "").strip(),
            })
        if out:
            return out

    # Upgrade legacy dict or return fresh default table
    base = [dict(r) for r in DEFAULT_BIRCHSTREET_GL_TABLE]
    if isinstance(gl_config, dict):
        by_anchor = {r["system_anchor"]: r for r in base}
        for k, v in gl_config.items():
            if not isinstance(v, dict):
                continue
            if k in by_anchor:
                if v.get("gl_name"):
                    by_anchor[k]["gl_name"] = str(v["gl_name"]).strip()
                if v.get("gl_code"):
                    by_anchor[k]["gl_code"] = str(v["gl_code"]).strip()
                if v.get("account_type"):
                    by_anchor[k]["account_type"] = str(v["account_type"]).strip()
            else:
                base.append({
                    "gl_id": f"custom_{len(base) + 1}",
                    "gl_name": str(k).strip(),
                    "gl_code": str(v.get("gl_code", "7000-00")).strip(),
                    "account_type": str(v.get("account_type", "OpEx - Custom Operating Supply")).strip(),
                    "system_anchor": "",
                    "match_keywords": str(v.get("match_keywords", "")).strip(),
                })
    return base


def resolve_birchstreet_gl(
    ing: Dict[str, Any],
    custom_gl_config: Optional[Any] = None,
) -> Tuple[str, str, str]:
    """
    Maps any Culinary, Bar, or Non-Food SKU to its exact Hotel BirchStreet / USALI GL Name, GL Code & Account Type!
      - Supports renamed GL Category Names, custom Chef/Controller-added GL lines (via per-SKU `custom_gl_class`
        OR `match_keywords`), and deleted GL lines!
    """
    gl_rows = normalize_birchstreet_gl_table(custom_gl_config)
    by_name = {r["gl_name"].lower(): r for r in gl_rows}
    by_id = {r["gl_id"]: r for r in gl_rows}
    by_anchor = {r["system_anchor"]: r for r in gl_rows if r.get("system_anchor")}

    # 1. Explicit SKU-level GL Class / Code Override (when a property assigns a SKU to a custom GL row!)
    override_cls = str(ing.get("custom_gl_class", "")).strip()
    if override_cls and override_cls.lower() in by_name:
        picked = by_name[override_cls.lower()]
        ov_cd = str(ing.get("custom_gl_override", "")).strip() or picked["gl_code"]
        return picked["gl_name"], ov_cd, picked["account_type"]

    # 2. Check Custom Added GL Rows with `match_keywords` first (so e.g. 'Coffee Shop Cups' or 'Banquet Linen' catches specific items!)
    item_blob = f"{ing.get('name', '')} {ing.get('vendor_invoice_desc', '')}".lower()
    for r in gl_rows:
        if not r.get("system_anchor") and r.get("match_keywords"):
            kws = [kw.strip().lower() for kw in r["match_keywords"].split(",") if kw.strip()]
            if kws and any(kw in item_blob for kw in kws):
                ov_cd = str(ing.get("custom_gl_override", "")).strip() or r["gl_code"]
                return r["gl_name"], ov_cd, r["account_type"]

    # 3. Standard Taxonomy -> System Anchor Resolution (even if the user renamed the GL Category Name!)
    dept = str(ing.get("department", ""))
    fam = str(ing.get("canonical_family", ""))
    if not dept or not fam:
        dept, fam, _, _ = classify_ingredient_taxonomy_v3(
            ing.get("vendor_invoice_desc") or ing.get("name", ""),
            ing.get("vendor", ""),
            ing.get("pack_size_str", ""),
        )

    if dept.startswith("Non-Food:"):
        target_anchor = fam
    elif dept == "Bar: Spirits & Cordials":
        target_anchor = "Beverage — Liquor COGS"
    elif dept == "Bar: Wine & Champagne":
        target_anchor = "Beverage — Wine COGS"
    elif dept == "Bar: Beer & Seltzer":
        target_anchor = "Beverage — Beer COGS"
    elif dept == "Bar: Mixers & Garnish":
        target_anchor = "Beverage — Bar Mixers"
    else:
        target_anchor = "Food COGS (All Culinary)"

    matched_row = (
        by_anchor.get(target_anchor)
        or by_name.get(target_anchor.lower())
        or (by_id.get("nf_paper") if dept.startswith("Non-Food:") else by_id.get("food_cogs"))
        or (gl_rows[0] if gl_rows else {"gl_name": "Food COGS (All Culinary)", "gl_code": "7100-01", "account_type": "COGS - Food"})
    )
    override_code = str(ing.get("custom_gl_override", "")).strip()
    final_code = override_code if override_code else matched_row["gl_code"]
    return matched_row["gl_name"], final_code, matched_row["account_type"]


def get_non_food_unit_cost(ing: Dict[str, Any]) -> Tuple[float, float, str]:
    """
    Computes exact Unit/Piece Cost (`$ / each`, `$ / packet`, `$ / pouch`, `$ / can`, `$ / box`, `$ / glove`)
    across BOTH Non-Food cases (`200/1 EA`, `10/100 EA`, `24/1 EA`) AND Single-Serve Food Portion cases
    (`210/.38 OZ` Mayo Pouches -> 210 pcs, `1000/9 G` Ketchup -> 1,000 pcs, `288/13 ML` Creamers -> 288 pcs)!
    """
    price = float(ing.get("price", 0.0) or 0.0)
    pk_str = str(ing.get("pack_size_str", "1/EA")).upper().strip()

    # Case A: Explicit piece/count multi-pack like `10/100 EA`, `200/1 EA`, `500/2 EA`
    m_ea_multi = re.search(r"(\d+)\s*[/X\-]\s*(\d+(?:\.\d+)?)\s*(EA|EACH|CT|PC|PK)\b", pk_str)
    if m_ea_multi:
        tot_pcs = float(m_ea_multi.group(1)) * float(m_ea_multi.group(2))
        return round(price / tot_pcs, 4) if tot_pcs > 0 else price, tot_pcs, "each"

    # Case B: Single-serve portion pack with weight/volume per pouch/cup (`210/.38 OZ`, `1000/9 G`, `288/13 ML`, `100/1 OZ`)
    m_ss_multi = re.search(r"^(\d+)\s*[/X\-]\s*(\d+(?:\.\d+)?|\.\d+)\s*(OZ|OZS|FLOZ|FL OZ|G|GM|GR|ML)\b", pk_str)
    if m_ss_multi and int(m_ss_multi.group(1)) >= 24:
        tot_pcs = float(m_ss_multi.group(1))
        return round(price / tot_pcs, 4) if tot_pcs > 0 else price, tot_pcs, "packet/pc"

    # Case C: Single number + EA/CT (`2500 EA`, `2000 EA`)
    m_ea_single = re.search(r"^(\d+(?:\.\d+)?)\s*(?:[/X\-]\s*)?(EA|EACH|CT|PC|PK)\b", pk_str)
    if m_ea_single:
        tot_pcs = float(m_ea_single.group(1))
        return round(price / tot_pcs, 4) if tot_pcs > 0 else price, tot_pcs, "each"

    _, pq, pu, expl = parse_usf_pack_size(pk_str)
    if expl == "1 each":
        pq = max(1.0, float(ing.get("pack_qty", 1.0) or 1.0))
        pu = str(ing.get("pack_unit", "each") or "each")
    unit_cost = (price / pq) if pq > 0 else price
    return round(unit_cost, 4), pq, pu


def auto_detect_line_is_fried(
    ing_text: str,
    recipe_title: str = "",
    item_type: str = "Ingredient",
) -> bool:
    """
    Line-Level `🍟 Fried?` Auto-Detector (with T2 Double-Charge Shield & Pre-Fried Dry Topping Guard!):
      1) `Sub-Recipe` rows ALWAYS return False so T2 House Preps (like `Crispy Fried Wonton Strips`)
         never get double-charged for fryer oil when used on a T3 Salad or Entree!
      2) Ready-to-eat pre-fried dry goods (like bagged Kettle Chips or French's Fried Sliced Onions) return False.
      3) Out-of-the-box fryer items (`French Fries`, `Breaded Chicken Tenders`, `Mozzarella Sticks`, `Coconut Shrimp`,
         `Onion Rings`, `Tater Tots`) auto-check `True` ONLY on their own line!
      4) Raw scratch carriers (`Fresh Wonton Wrapper`, `Tortilla`, `Calamari`, `Pickle`) auto-check `True` when the
         recipe title indicates frying (`Crispy Fried Wonton Strips`, `House Tortilla Chips`, `Fried Pickles`).
    """
    if item_type != "Ingredient":
        return False
    low = str(ing_text or "").lower()
    t_low = str(recipe_title or "").lower()

    # Never charge fryer oil on shelf-stable ready-to-eat bagged chips or French's canned/bagged fried onions!
    if any(k in low for k in ["ss bag", "resealable bag original topping", "onion, fried sliced", "kettle assorted"]):
        return False

    # Direct out-of-the-box fryer SKUs
    if re.search(
        r"\b(french[-\s]?fr(?:y|ies)|\bfries\b|tater\s+tot|hash\s*brown|mozzarella\s+stick|mozz\s+stick|coconut\s+shrimp|onion\s+ring|hushpupp|jalapeno\s+popper|corn\s+dog|fritter|breaded\s+raw|raw\s+strip\s+froze|tempura|chimichanga)\b",
        low,
    ):
        return True

    # Scratch carrier items inside a clearly fried recipe (e.g. 'Fresh Wonton Wrapper' inside 'Crispy Wonton Strips')
    if re.search(r"\b(fried|deep[-\s]?fry|crispy\s+wonton|wonton\s+strip|tortilla\s+chip|house\s+chip|calamari|schnitzel)\b", t_low):
        if any(k in low for k in ["wonton", "wrapper", "tortilla", "calamari", "squid", "pickle", "chicken", "shrimp", "cod", "catfish", "potato"]):
            return True

    return False


def is_ready_to_fry_convenience_sku(ing: Optional[Dict[str, Any]]) -> bool:
    """
    Differentiates Ready-to-Fry Out-of-the-Box Convenience SKUs (e.g. Frozen French Fries, Mozzarella Sticks,
    Breaded Tenders, Coconut Shrimp) from Raw Scratch Carriers (e.g. Fresh Wonton Wrappers, Tortillas, Fresh Produce).
    """
    if not ing:
        return False
    fam = str(ing.get("canonical_family", ""))
    prim = str(ing.get("primal_subgroup", ""))
    blob = f"{ing.get('name', '')} {ing.get('vendor_invoice_desc', '')} {ing.get('cut_spec', '')}".lower()

    # Raw doughs, wrappers, tortillas & fresh produce are legitimate scratch carriers for T2 batch preps!
    if fam in {"Pastry Dough & Shells", "Tortillas & Wraps", "Vegetables & Greens", "Potatoes & Root Veg", "Herbs & Aromatics"}:
        return False
    if any(k in blob for k in ["wonton", "egg roll wrapper", "spring roll wrapper", "tortilla"]):
        return False

    if fam == "Frozen Potatoes & Fries" or prim == "Tenderloin / Fritter":
        return True
    if any(k in blob for k in ["french-fry", "french fries", "skin-on french fries", "mozzarella stick", "mozz stick", "coconut shrimp", "onion ring", "tater tot", "jalapeno popper", "breaded"]):
        return True
    return False


def check_redundant_fried_t2_prep(
    db_data: Dict[str, Any],
    candidate_items: List[Dict[str, Any]],
    prep_name: str = "",
) -> Tuple[bool, str]:
    """
    Smart Culinary Coach — Differentiates Redundant 'Frozen Fries -> Fried Fries' T2s from Legitimate 'Wonton Wrappers -> Crispy Strips' T2s!
      - Triggers ONLY when a T2 House Prep has just 1 ingredient AND that single ingredient is already a Ready-to-Fry
        Convenience SKU (`Frozen Potatoes & Fries`, `Breaded Tenders`, `Mozzarella Sticks`, `Coconut Shrimp`).
      - Does NOT trigger on `Fresh Wonton Wrappers -> Crispy Wonton Strips` (raw dough/wrapper transformation) OR on
        multi-ingredient seasoned preps (`Frozen Fries + House Cajun Dust` -> `Cajun Fries`)!
    """
    if len(candidate_items) != 1:
        return False, ""
    only_it = candidate_items[0]
    if only_it.get("type") != "Ingredient":
        return False, ""

    ing = get_ingredient_obj(db_data, ing_name=only_it.get("name", ""), sku=only_it.get("sku", ""))
    if not is_ready_to_fry_convenience_sku(ing):
        return False, ""

    ing_nm = ing["name"] if ing else only_it.get("name", "This item")
    msg = (
        f"💡 **Chef Shortcut — No Extra Sub-Recipe Needed!** `{ing_nm}` is already a ready-to-fry Vault SKU (`T1`). "
        f"Unlike raw Wonton Wrappers or Tortillas (which you batch-fry into a Cambro prep), you don't need a separate `T2` recipe just to fry `{ing_nm}`—"
        f"simply add `{ing_nm}` directly to your Dish (`T3`) and check **`🍟 Fried?`** on that line! "
        f"*(If you're seasoning or par-blanching a bulk batch, add your seasoning row—and even if you save as-is, our **Double-Charge Guard** ensures fryer oil is never charged twice!)*"
    )
    return True, msg


def get_line_item_weight_oz_for_fryer(
    db_data: Dict[str, Any],
    it: Dict[str, Any],
    scale_factor: float = 1.0,
) -> float:
    """Computes exact scaled weight (oz) of a fried Ingredient line so fryer oil scales proportionally to food weight!"""
    qty = float(it.get("qty", 0.0) or 0.0) * scale_factor
    unit = str(it.get("unit", "oz")).lower().strip()
    if unit != "each":
        return round(qty * UNIT_TO_OZ.get(unit, 1.0), 4)

    # If a fried item was entered in 'each' (e.g. '4 each Coconut Shrimp' or '2 each 6 oz Chicken Cutlet'), infer oz/piece!
    ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
    blob = f"{it.get('name', '')} {ing.get('name', '') if ing else ''} {ing.get('pack_size_str', '') if ing else ''}".upper()
    m_pc_oz = re.search(r"(?:\d+\s*[/X\-]\s*)?(\d+(?:\.\d+)?|\.\d+)\s*OZ\b", blob)
    oz_per_each = float(m_pc_oz.group(1)) if m_pc_oz else 2.0
    return round(qty * oz_per_each, 4)


def recipe_has_any_fried_lines(recipe_obj: Dict[str, Any]) -> bool:
    """Returns True if at least one `Ingredient` row on `recipe_obj` has `is_fried=True`."""
    for it in recipe_obj.get("items", []):
        if it.get("type") == "Ingredient" and bool(it.get("is_fried", False)):
            return True
    return False


def get_recipe_fryer_oil_cost_and_oz(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    scale_factor: float = 1.0,
    apply_fryer_toggle: bool = True,
) -> Dict[str, Any]:
    """
    v8.2 Line-Level Commercial Deep-Fryer Oil Calculator (with T2 ➔ T3 Double-Charge Guard!):
      - Scans `recipe_obj['items']` and applies fryer oil uptake (`fryer_uptake_pct`, default `12%` of fried food weight)
        STRICTLY to `Ingredient` (`T1`) lines where `it['is_fried'] == True`!
      - **Double-Charge Guard:** `Sub-Recipe` (`T2`) lines are ALWAYS excluded here because any batch-fried `T2`
        (such as `Crispy Fried Wonton Strips`) already bakes its fryer oil cost into `get_sub_recipe_cost_per_oz()`!
      - If a sandwich has `6 oz Fries` (`🍟 Fried? = True`) + `6 oz Smoked Pulled Pork` (`False`) + `3 Slider Buns` (`False`),
        oil is calculated ONLY on the `6 oz Fries` (`6.0 oz × 12% = 0.72 oz` shortening)!
    """
    empty_res = {
        "applies": False,
        "oil_sku": "",
        "oil_name": "",
        "vendor": "",
        "oil_oz": 0.0,
        "fried_food_oz": 0.0,
        "uptake_pct": 0.0,
        "cost_per_oz": 0.0,
        "cost_dollars": 0.0,
        "fried_components": [],
        "for_label": "",
    }
    if not apply_fryer_toggle:
        return empty_res

    items = recipe_obj.get("items", [])
    fried_ing_lines: List[Tuple[str, float]] = []

    for it in items:
        # HARD DOUBLE-CHARGE GUARD: Never charge fryer oil on a Sub-Recipe (T2) row!
        if it.get("type") != "Ingredient":
            continue
        if bool(it.get("is_fried", False)):
            wt_oz = get_line_item_weight_oz_for_fryer(db_data, it, scale_factor=scale_factor)
            if wt_oz > 0:
                ing_ref = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
                disp_nm = ing_ref["name"] if ing_ref else it.get("name", "Fried Item")
                fried_ing_lines.append((disp_nm, wt_oz))

    # Legacy fallback if an unmigrated v8.1 dict had `recipe_obj['is_fried'] == True` without line flags
    if not fried_ing_lines and bool(recipe_obj.get("is_fried", False)):
        for it in items:
            if it.get("type") == "Ingredient" and auto_detect_line_is_fried(it.get("name", ""), recipe_obj.get("name", ""), "Ingredient"):
                wt_oz = get_line_item_weight_oz_for_fryer(db_data, it, scale_factor=scale_factor)
                if wt_oz > 0:
                    fried_ing_lines.append((it.get("name", "Fried Item"), wt_oz))

    if not fried_ing_lines:
        return empty_res

    q_cfg = db_data.get("settings", {}).get("q_factor_config", DEFAULT_Q_FACTOR_CONFIG)
    pref_sku = str(q_cfg.get("fryer_oil_sku", "1449057")).strip()
    oil_ing = get_ingredient_obj(db_data, sku=pref_sku)
    if not oil_ing:
        oil_ing = next(
            (i for i in db_data.get("ingredients", []) if "shortening" in i.get("name", "").lower() or "canola" in i.get("name", "").lower()),
            None,
        )
    if not oil_ing:
        return empty_res

    uptake_pct = float(q_cfg.get("fryer_uptake_pct", q_cfg.get("fryer_batch_uptake_pct", 12.0)))
    tot_fried_food_oz = sum(wt for _, wt in fried_ing_lines)
    oil_oz = round(tot_fried_food_oz * (uptake_pct / 100.0), 2)
    c_oz = get_ingredient_cost_per_oz(db_data, oil_ing["name"], True, sku=str(oil_ing["sku"]))
    cost_tot = round(oil_oz * c_oz, 2)

    comp_names = [nm.split(",")[0].title() if "," in nm and nm.isupper() else nm for nm, _ in fried_ing_lines]
    short_for = ", ".join(comp_names[:2]) + (f" +{len(comp_names) - 2}" if len(comp_names) > 2 else "")

    return {
        "applies": True,
        "oil_sku": str(oil_ing["sku"]),
        "oil_name": oil_ing["name"],
        "vendor": oil_ing.get("vendor", "US Foods"),
        "oil_oz": oil_oz,
        "fried_food_oz": round(tot_fried_food_oz, 2),
        "uptake_pct": uptake_pct,
        "cost_per_oz": round(c_oz, 4),
        "cost_dollars": cost_tot,
        "fried_components": comp_names,
        "for_label": short_for,
    }


def compute_live_q_factor_indices(db_data: Dict[str, Any]) -> Dict[str, Any]:
    """
    Closed-Loop Live Index Calculator:
    Dynamically computes exact live dollar rates for all 4 Slide-Tray Toggles straight from Vault SKU prices:
      1) `fryer_uptake_pct` (default `12%` of fried line weight) & `fryer_oil_per_portion` (reference 6-oz fry side = `0.72 oz` = `$0.07`)
      2) `condiment_pack_cost`: Sum(qty × piece_cost) across `condiment_bundle` SKUs
      3) `togo_paper_cost`: Sum(qty × piece_cost) across `togo_bundle` SKUs
      4) `room_service_cost`: Sum(qty × piece_cost) across `ird_bundle` SKUs
      5) `chafer_fuel_cost`: Active Sterno SKU $/can × `cans_per_chafer`
    """
    s = db_data.setdefault("settings", {})
    q_cfg = s.get("q_factor_config")
    if not isinstance(q_cfg, dict):
        q_cfg = json.loads(json.dumps(DEFAULT_Q_FACTOR_CONFIG))
        s["q_factor_config"] = q_cfg

    ings_by_sku = {str(i.get("sku", "")).strip(): i for i in db_data.get("ingredients", [])}

    # 1. Line-Level Fryer Oil Index (% of fried line weight + reference cost on a standard 6 oz fry portion)
    f_sku = str(q_cfg.get("fryer_oil_sku", "1449057")).strip()
    f_uptake_pct = float(q_cfg.get("fryer_uptake_pct", 12.0))
    f_ing = ings_by_sku.get(f_sku) or next(
        (i for i in db_data.get("ingredients", []) if "shortening" in i.get("name", "").lower() or "canola" in i.get("name", "").lower()),
        None,
    )
    f_c_oz = get_ingredient_cost_per_oz(db_data, f_ing["name"], True, sku=str(f_ing["sku"])) if f_ing else 0.0912
    ref_6oz_oil_oz = round(6.0 * (f_uptake_pct / 100.0), 2)
    fryer_ref_6oz_cost = round(ref_6oz_oil_oz * f_c_oz, 2)

    def _eval_bundle(bundle_key: str, fallback_val: float) -> Tuple[float, List[Dict[str, Any]]]:
        raw_list = q_cfg.get(bundle_key, DEFAULT_Q_FACTOR_CONFIG.get(bundle_key, []))
        tot = 0.0
        breakdown = []
        for entry in raw_list:
            sk = str(entry.get("sku", "")).strip()
            qty = float(entry.get("qty", 1.0) or 0.0)
            ing_obj = ings_by_sku.get(sk)
            if not ing_obj or qty <= 0:
                continue
            pc_cost, pcs_in_case, u_lbl = get_non_food_unit_cost(ing_obj)
            line_c = pc_cost * qty
            tot += line_c
            breakdown.append({
                "sku": sk,
                "name": ing_obj.get("name", ""),
                "vendor": ing_obj.get("vendor", ""),
                "gl_code": ing_obj.get("gl_code", "7320-01"),
                "pack_size_str": ing_obj.get("pack_size_str", ""),
                "case_price": float(ing_obj.get("price", 0.0) or 0.0),
                "units_per_case": pcs_in_case,
                "unit_cost": pc_cost,
                "qty_per_order": qty,
                "line_cost": round(line_c, 4),
            })
        final_val = round(tot + 1e-9, 2) if breakdown else fallback_val
        return final_val, breakdown

    cond_val, cond_bd = _eval_bundle("condiment_bundle", float(s.get("condiment_pack_cost", 0.22)))
    togo_val, togo_bd = _eval_bundle("togo_bundle", float(s.get("togo_paper_cost", 0.68)))
    ird_val, ird_bd = _eval_bundle("ird_bundle", float(s.get("room_service_cost", 1.15)))

    st_sku = str(q_cfg.get("sterno_sku", "USF-NF-901")).strip()
    cans_ch = int(q_cfg.get("cans_per_chafer", 2))
    st_ing = ings_by_sku.get(st_sku) or next(
        (i for i in db_data.get("ingredients", []) if i.get("canonical_family") == "Banquet Fuel & Sterno"),
        None,
    )
    st_uc = get_non_food_unit_cost(st_ing)[0] if st_ing else 1.65
    chafer_val = round(st_uc * cans_ch, 2)

    s["fryer_oil_cost_per_portion"] = fryer_ref_6oz_cost
    s["condiment_pack_cost"] = cond_val
    s["togo_paper_cost"] = togo_val
    s["room_service_cost"] = ird_val

    return {
        "fryer_oil_sku": str(f_ing["sku"]) if f_ing else f_sku,
        "fryer_oil_name": f_ing["name"] if f_ing else "Frying Shortening",
        "fryer_uptake_pct": f_uptake_pct,
        "fryer_oil_oz_per_portion": ref_6oz_oil_oz,
        "fryer_oil_cost_per_oz": round(f_c_oz, 4),
        "fryer_oil_per_portion": fryer_ref_6oz_cost,
        "condiment_pack_cost": cond_val,
        "condiment_breakdown": cond_bd,
        "togo_paper_cost": togo_val,
        "togo_breakdown": togo_bd,
        "room_service_cost": ird_val,
        "ird_breakdown": ird_bd,
        "sterno_sku": str(st_ing["sku"]) if st_ing else st_sku,
        "sterno_unit_cost": st_uc,
        "cans_per_chafer": cans_ch,
        "chafer_fuel_cost": chafer_val,
    }


# ==============================================================================
# v8.3 (MILESTONE A): 4-STEP FIRST-TIME CHEF ONBOARDING WIZARD & CLEAN-SLATE ENGINE
# ==============================================================================

def get_property_onboarding_readiness(db_data: Dict[str, Any]) -> Dict[str, Any]:
    """
    Computes live 4-Step Onboarding Readiness for non-tech-savvy Executive Chefs:
      Step 1: Hotel Identity, Property Outlets & Food Cost Targets configured
      Step 2: BirchStreet / USALI GL Chart of Accounts confirmed (or customized)
      Step 3: Purveyor Invoices loaded (Active Priced Food/Bar SKUs in Vault)
      Step 4: Master Recipes loaded & $0.00 / Missing SKUs resolved
    """
    s = db_data.get("settings", {})
    ings = db_data.get("ingredients", [])
    subs = db_data.get("sub_recipes", [])
    plated = db_data.get("plated_recipes", [])

    prop_nm = str(s.get("property_name", "")).strip()
    outlets = [str(o).strip() for o in s.get("property_outlets", []) if str(o).strip()]
    step1_done = bool(prop_nm and len(outlets) >= 1 and float(s.get("corporate_budget_fc_pct", 0.0)) > 0)

    gl_tbl = normalize_birchstreet_gl_table(s.get("birchstreet_gl_table") or s.get("birchstreet_gl_map"))
    has_custom_gl = any(not r.get("system_anchor") for r in gl_tbl) or any(
        r.get("gl_code") != next((d["gl_code"] for d in DEFAULT_BIRCHSTREET_GL_TABLE if d["gl_id"] == r.get("gl_id")), r.get("gl_code"))
        for r in gl_tbl
    )
    step2_done = bool(s.get("wizard_gl_confirmed", False) or has_custom_gl)

    food_bar_ings = [i for i in ings if not is_non_food_item(i)]
    nonfood_ings = [i for i in ings if is_non_food_item(i)]
    priced_food_bar = [
        i for i in food_bar_ings
        if not is_missing_or_unpriced_ing(i)[0] and not is_missing_or_unpriced_ing(i)[1]
    ]
    missing_or_zero_food_bar = [
        i for i in food_bar_ings
        if is_missing_or_unpriced_ing(i)[0] or is_missing_or_unpriced_ing(i)[1]
    ]
    step3_done = len(priced_food_bar) >= 5

    total_recipes = len(plated) + len(subs)
    complete_recipes = sum(
        1 for rec in (plated + subs) if audit_recipe_cost_completeness(db_data, rec)["is_complete"]
    )
    step4_done = total_recipes >= 1 and len(missing_or_zero_food_bar) == 0 and complete_recipes == total_recipes

    steps = [
        {
            "step_num": 1,
            "title": "Hotel & Outlets",
            "done": step1_done,
            "summary": f"{prop_nm or 'Unnamed'} • {len(outlets)} Outlet(s)",
        },
        {
            "step_num": 2,
            "title": "BirchStreet GLs",
            "done": step2_done,
            "summary": f"{len(gl_tbl)} GL Accounts" + (" (Confirmed)" if step2_done else " (Review/Skip)"),
        },
        {
            "step_num": 3,
            "title": "Purveyor Invoices",
            "done": step3_done,
            "summary": f"{len(priced_food_bar)} Priced Food/Bar • {len(nonfood_ings)} OS&E",
        },
        {
            "step_num": 4,
            "title": "Recipes & $0 Cleanup",
            "done": step4_done,
            "summary": (
                f"{complete_recipes}/{total_recipes} Recipes 100% Priced"
                if total_recipes > 0
                else "No Recipes Yet"
            )
            + (f" ({len(missing_or_zero_food_bar)} SKU(s) Need Price)" if missing_or_zero_food_bar else ""),
        },
    ]

    completed_cnt = sum(1 for st_i in steps if st_i["done"])
    rec_step = next((st_i["step_num"] for st_i in steps if not st_i["done"]), 4)

    return {
        "steps": steps,
        "completed_steps": completed_cnt,
        "total_steps": 4,
        "progress_ratio": round(completed_cnt / 4.0, 2),
        "recommended_step": rec_step,
        "all_complete": completed_cnt == 4,
        "priced_food_bar_count": len(priced_food_bar),
        "non_food_ose_count": len(nonfood_ings),
        "missing_or_zero_count": len(missing_or_zero_food_bar),
        "total_recipes": total_recipes,
        "complete_recipes": complete_recipes,
    }


def reset_property_to_clean_slate(
    db_data: Dict[str, Any],
    new_property_name: str = "My Hotel Kitchen",
    new_outlets: Optional[List[str]] = None,
    keep_gl_table: bool = True,
    pilot_day1_lock: bool = False,
) -> Dict[str, Any]:
    """
    Wipes all dev/dummy SKUs, recipes, BEOs, operational logs, and ROI counters so a property
    starts 100% pure on Day 1 while preserving its GL Chart of Accounts, Outlets, Purveyor Directory,
    and B&C Staples config. Sets `clean_slate_pilot_locked` + `pipeline_user_cleared` so `init_db()`
    never re-seeds demo data on restart.
    """
    s = db_data.setdefault("settings", {})
    clean_nm = str(new_property_name or "").strip() or "My Hotel Kitchen"
    clean_outs = [str(o).strip() for o in (new_outlets or s.get("property_outlets") or DEFAULT_PROPERTY_OUTLETS) if str(o).strip()]
    if not clean_outs:
        clean_outs = list(DEFAULT_PROPERTY_OUTLETS)

    saved_gl = normalize_birchstreet_gl_table(s.get("birchstreet_gl_table") or s.get("birchstreet_gl_map")) if keep_gl_table else [dict(r) for r in DEFAULT_BIRCHSTREET_GL_TABLE]
    prev_q = s.get("q_factor_config") if isinstance(s.get("q_factor_config"), dict) else {}
    linen_gl_keep = str(prev_q.get("linen_gl_code") or ("26006225000.000" if any(r.get("gl_code") == "26006225000.000" for r in saved_gl) else "7320-04"))

    s["property_name"] = clean_nm
    s["property_outlets"] = clean_outs
    s["birchstreet_gl_table"] = saved_gl
    s["q_factor_config"] = {
        "fryer_oil_sku": "",
        "fryer_uptake_pct": 12.0,
        "fryer_oil_oz_per_portion": 0.72,
        "fryer_batch_uptake_pct": 12.0,
        "condiment_bundle": [],
        "togo_bundle": [],
        "ird_bundle": [],
        "sterno_sku": "",
        "cans_per_chafer": 2,
        "linen_napkin_rental_cost": 0.0,
        "linen_tablecloth_rental_cost": 0.0,
        "linen_gl_code": linen_gl_keep,
    }

    # Restart-proof clean-slate seed guards (prevents init_db from resurrecting demo SKUs/recipes/BEOs!)
    s["clean_slate_pilot_locked"] = True
    s["pipeline_user_cleared"] = True
    s["v88_jasper_seeded"] = True
    s["v980_founder_and_peach_glaze_seeded"] = True
    s["v885_whole_psmo_migrated"] = True

    # Reset operational dev aliases, BEO overrides, and MTD baselines to clean Day-1 zeros
    s["po_prefix_pattern"] = ""
    s["beo_combo_aliases"] = {}
    s["recently_seen_unmapped_phrases"] = []
    s["beo_chafing_overrides"] = {}
    s["mtd_actual_food_revenue"] = 0.0
    s["mtd_actual_cogs"] = 0.0
    s["mtd_beo_listed_revenue"] = 0.0
    s["delphi_sales_food_rev_target"] = 0.0

    # Reset Verified Margin Ledger™ counters & events log cleanly (preserving configured starting/target FC%!)
    led = ensure_pilot_roi_ledger(db_data)
    led["ending_pilot_fc_pct"] = 0.0
    led["events_log"] = []
    for ck in list(led.get("counters", {}).keys()):
        led["counters"][ck] = 0 if ck.endswith("_count") else 0.0

    # Wipe 100% of operational & dev/dummy tables
    db_data["ingredients"] = []
    db_data["sub_recipes"] = []
    db_data["plated_recipes"] = []
    db_data["beo_pipeline"] = []
    db_data["beo_memory_vault"] = {}
    db_data["beo_packet_snapshots"] = []
    db_data["fireline_checkoffs"] = {}
    db_data["banquet_waste_logs"] = []
    db_data["price_history"] = []
    db_data["committed_invoice_registry"] = []
    db_data["chef_expense_runs"] = []
    db_data["credit_memo_ledger"] = []
    db_data["delivery_fee_ledger"] = []
    db_data["pos_pmix_sales"] = {}
    db_data["daily_fb_sales_splits"] = []
    db_data["governance_audit_trail"] = []

    if pilot_day1_lock:
        s["show_setup_wizard"] = False
        s["wizard_active_step"] = 3
        s["wizard_gl_confirmed"] = True
        s["wizard_completed"] = False
        s["wizard_auto_hidden_once"] = True
        s["governance_active_role"] = "👑 Founder / Master Support (Delta Analytics — All Tiers & Edits Unlocked)"
        s["governance_session_locked"] = False
        db_data["sync_logs"] = []
    else:
        s["show_setup_wizard"] = True
        s["wizard_active_step"] = 2
        s["wizard_gl_confirmed"] = False
        s["wizard_completed"] = False
        db_data["sync_logs"] = [
            {
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "connector": "Chef Setup Wizard",
                "mode": "Clean Slate",
                "summary": f"Initialized clean-slate profile for '{clean_nm}' ({', '.join(clean_outs)}).",
            }
        ]

    compute_live_q_factor_indices(db_data)
    return db_data


DEFAULT_PURVEYOR_TAX_MATRIX: Dict[str, Dict[str, float]] = {
    "US Foods": {"food_tax_pct": 4.017, "non_food_tax_pct": 8.517},
    "Sysco": {"food_tax_pct": 0.000, "non_food_tax_pct": 8.517},
    "GoFresh": {"food_tax_pct": 0.000, "non_food_tax_pct": 8.517},
    "Tulsa Beef": {"food_tax_pct": 0.000, "non_food_tax_pct": 8.517},
    "Southern Glazer's": {"food_tax_pct": 0.000, "non_food_tax_pct": 8.517},
    "RNDC (Republic National)": {"food_tax_pct": 0.000, "non_food_tax_pct": 8.517},
    "LDF / Local Beer": {"food_tax_pct": 0.000, "non_food_tax_pct": 8.517},
}


def get_purveyor_tax_rates(db_data: Dict[str, Any], vendor: str) -> Dict[str, float]:
    """Returns configurable `{food_tax_pct, non_food_tax_pct}` for any purveyor (defaults to Tulsa OK rules)."""
    s = db_data.get("settings", {})
    matrix = s.get("purveyor_tax_matrix")
    if not isinstance(matrix, dict):
        matrix = DEFAULT_PURVEYOR_TAX_MATRIX
    v_cfg = matrix.get(vendor) or DEFAULT_PURVEYOR_TAX_MATRIX.get(vendor) or {"food_tax_pct": 0.0, "non_food_tax_pct": 8.517}
    return {
        "food_tax_pct": round(max(0.0, float(v_cfg.get("food_tax_pct", 0.0) or 0.0)), 4),
        "non_food_tax_pct": round(max(0.0, float(v_cfg.get("non_food_tax_pct", 8.517) or 0.0)), 4),
    }


def get_rolling_price_creep_anchor(
    db_data: Dict[str, Any],
    sku: str,
    current_vault_price: float,
    rolling_window_days: int = 30,
    ref_dt: Optional[datetime] = None,
) -> Dict[str, Any]:
    """
    Rolling 30-Day Stair-Step Price-Creep Anchor Resolver:
      Catches purveyors nudging prices up +2.5% to +3.5% per week (staying below the 5.0% single-invoice
      spike threshold on purpose, e.g., Eggs +3% Week 1 and +3% Week 2 = +6.09% in 14 days!).
      Returns the earliest pre-step `anchor_price` inside the trailing `rolling_window_days` window
      plus `prior_steps_in_window`!
    """
    now_d = (ref_dt or datetime.now()).date()
    cutoff_d = now_d - timedelta(days=max(1, int(rolling_window_days or 30)))
    sk_clean = str(sku or "").strip()

    matching_hist: List[Tuple[Any, float]] = []
    for h in db_data.get("price_history", []):
        if str(h.get("sku", "")).strip() != sk_clean:
            continue
        raw_dt = str(h.get("date", "")).strip()[:10]
        try:
            h_d = datetime.strptime(raw_dt, "%Y-%m-%d").date()
        except ValueError:
            continue
        if cutoff_d <= h_d <= now_d:
            old_v = float(h.get("old_price", 0.0) or 0.0)
            if old_v > 0:
                matching_hist.append((h_d, old_v))

    if not matching_hist:
        return {
            "anchor_30d_price": round(float(current_vault_price or 0.0), 2),
            "prior_steps_30d": 0,
        }

    # Earliest `old_price` in the rolling 30-day window is our true 30-day baseline before stair-step creep began!
    matching_hist.sort(key=lambda x: x[0])
    return {
        "anchor_30d_price": round(float(matching_hist[0][1]), 2),
        "prior_steps_30d": len(matching_hist),
    }



def parse_invoice_po_token(raw_val: Any) -> Optional[Dict[str, str]]:
    """
    Smart Hotel PO# Prefix & Sequence Splitter (`PO123-XXXX`):
      - Parses standard hotel procurement PO numbers such as `PO123-4401`, `PO450-1081`,
        `PO# 882-9910`, `BS-770-2045`, `PO-9041`, or `123-4567`.
      - Splits the property's static prefix (e.g. `PO123-`) from the changing sequence (`4401`).
    """
    if raw_val is None:
        return None
    s = str(raw_val).strip()
    if not s or s.lower() in ("nan", "none", "null", "-", "n/a"):
        return None
    s_norm = re.sub(r"(?i)^p\.?\s*o\.?\s*#?\s*", "PO", s).strip().upper()
    s_norm = re.sub(r"\s+", "", s_norm)

    m_delim = re.match(r"^([A-Z0-9]+[-_/])([A-Z0-9]{2,})$", s_norm)
    if m_delim:
        pref, seq = m_delim.group(1), m_delim.group(2)
        if any(ch.isdigit() for ch in seq):
            return {"full_po": f"{pref}{seq}", "prefix": pref, "sequence": seq}

    m_comp = re.match(r"^(PO[A-Z]*)(\d{3,})$", s_norm)
    if m_comp:
        pref, seq = m_comp.group(1), m_comp.group(2)
        return {"full_po": f"{pref}{seq}", "prefix": pref, "sequence": seq}

    if re.fullmatch(r"\d{4,12}", s_norm):
        return {"full_po": f"PO-{s_norm}", "prefix": "PO-", "sequence": s_norm}

    return None


def extract_and_analyze_batch_po_numbers(
    inv_df: Any,
    po_col: str = "(Auto-Detect PO#)",
    expected_prefix: str = "",
) -> Dict[str, Any]:
    """
    Scans an uploaded invoice DataFrame for PO numbers (either via a dedicated PO column or inline tokens),
    identifies the property's static beginning sequence (e.g. `PO123-`), lists changing sequence numbers,
    and flags any out-of-pattern PO prefixes (e.g. a sister property's invoice mixed into the batch).
    """
    import pandas as pd

    cols = [c for c in list(inv_df.columns) if not str(c).startswith("_")]
    detected_col = ""
    if po_col and po_col not in ("(Auto-Detect PO#)", "(None)") and po_col in cols:
        detected_col = po_col
    else:
        po_col_cands = [
            c for c in cols
            if re.search(r"(?i)(?:^|\b)(?:po\s*#|po\s*no\.?|po\s*num|po_number|po\s*number|purchase\s*order|birchstreet\s*po)(?:\b|$)|^po$", str(c).strip())
        ]
        if po_col_cands:
            detected_col = po_col_cands[0]

    parsed_by_idx: Dict[Any, Dict[str, str]] = {}
    ordered_pos: List[str] = []
    prefix_counts: Dict[str, int] = {}
    seq_by_po: Dict[str, str] = {}
    pref_by_po: Dict[str, str] = {}

    for idx_r, r in inv_df.iterrows():
        tok = None
        if detected_col:
            tok = parse_invoice_po_token(r.get(detected_col))
        if tok is None:
            row_str = " ".join(str(r[c]) for c in cols if pd.notna(r[c]))
            m_inline = re.search(r"\b(PO[A-Z0-9]{0,6}[-_/]\d{3,10})\b", row_str, flags=re.IGNORECASE)
            if m_inline:
                tok = parse_invoice_po_token(m_inline.group(1))
        if tok:
            parsed_by_idx[idx_r] = tok
            f_po = tok["full_po"]
            if f_po not in pref_by_po:
                ordered_pos.append(f_po)
                pref_by_po[f_po] = tok["prefix"]
                seq_by_po[f_po] = tok["sequence"]
            prefix_counts[tok["prefix"]] = prefix_counts.get(tok["prefix"], 0) + 1

    dominant_prefix = ""
    if prefix_counts:
        dominant_prefix = sorted(prefix_counts.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]

    norm_expected = str(expected_prefix or "").strip().upper()
    active_ref_prefix = norm_expected or dominant_prefix
    mismatch_pos = [
        po for po in ordered_pos
        if active_ref_prefix and not po.startswith(active_ref_prefix)
    ]

    return {
        "detected_po_col": detected_col,
        "po_numbers": ordered_pos,
        "dominant_prefix": dominant_prefix,
        "expected_prefix": norm_expected,
        "sequences": [seq_by_po[p] for p in ordered_pos],
        "prefix_mismatch_pos": mismatch_pos,
        "row_po_map": {k: v["full_po"] for k, v in parsed_by_idx.items()},
    }


def compute_invoice_batch_fingerprint(
    staged_updates: List[Dict[str, Any]],
    credit_memos: Optional[List[Dict[str, Any]]] = None,
    po_numbers: Optional[List[str]] = None,
    vendor: str = "",
) -> str:
    """Computes a deterministic SHA-256 content + PO# fingerprint for duplicate-invoice protection."""
    import hashlib

    canon_items = sorted(
        f"{x.get('vendor') or vendor}|{x.get('sku')}|{float(x.get('price', 0.0)):.2f}|{x.get('pack_size_str', '')}|{x.get('sku_status', '')}"
        for x in (staged_updates or [])
    )
    canon_credits = sorted(
        f"{c.get('vendor') or vendor}|{c.get('sku')}|{float(c.get('credit_amount', 0.0)):.2f}|{c.get('date', '')}"
        for c in (credit_memos or [])
    )
    canon_pos = sorted({str(p).strip().upper() for p in (po_numbers or []) if str(p).strip()})
    payload_str = "||".join([
        f"V:{str(vendor).strip().upper()}",
        "PO:" + ",".join(canon_pos),
        "IT:" + ";".join(canon_items),
        "CM:" + ";".join(canon_credits),
    ])
    return hashlib.sha256(payload_str.encode("utf-8")).hexdigest()[:24]


def _clean_invoice_gate_tokens(raw_vals: Optional[List[str]]) -> List[str]:
    """Normalizes Invoice #, Order #, and PO # tokens while skipping empty or synthetic TICKET-xx placeholders."""
    out: List[str] = []
    for rv in (raw_vals or []):
        tok = str(rv or "").strip().upper()
        if not tok or tok in ("NAN", "NONE", "NULL", "N/A", "NA", "-", "—"):
            continue
        if tok.startswith("TICKET-"):
            continue
        if tok not in out:
            out.append(tok)
    return out


def check_duplicate_invoice_guard(
    db_data: Dict[str, Any],
    batch_fingerprint: str,
    po_numbers: Optional[List[str]] = None,
    vendor: str = "",
    invoice_numbers: Optional[List[str]] = None,
    order_numbers: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    3-Gate + Fingerprint Duplicate-Invoice Shield (prevents double-allocating spend to any GL department):
      Gate 1) Checks Invoice Number(s) (e.g., US Foods `4294326`) against `committed_invoice_registry`.
      Gate 2) Checks Order Number(s) (e.g., US Foods `342497`) against `committed_invoice_registry`.
      Gate 3) Checks Hotel PO Number(s) (e.g., `PO664-4157`) against `committed_invoice_registry`.
      Gate 4) Checks exact SHA-256 batch content fingerprint (protects CSVs/tickets missing header numbers).
    """
    registry = db_data.get("committed_invoice_registry") or []
    clean_invs = _clean_invoice_gate_tokens(invoice_numbers)
    clean_ords = _clean_invoice_gate_tokens(order_numbers)
    clean_pos = _clean_invoice_gate_tokens(po_numbers)

    dup_invs: List[str] = []
    dup_ords: List[str] = []
    dup_pos: List[str] = []
    inv_hit_entry: Optional[Dict[str, Any]] = None
    ord_hit_entry: Optional[Dict[str, Any]] = None
    po_hit_entry: Optional[Dict[str, Any]] = None
    fp_hit_entry: Optional[Dict[str, Any]] = None

    for reg in registry:
        reg_invs = set(_clean_invoice_gate_tokens(
            list(reg.get("invoice_numbers") or [])
            + ([reg.get("vendor_invoice_number")] if reg.get("vendor_invoice_number") else [])
        ))
        reg_ords = set(_clean_invoice_gate_tokens(reg.get("order_numbers") or []))
        reg_pos = set(_clean_invoice_gate_tokens(reg.get("po_numbers") or []))

        inv_ov = [x for x in clean_invs if x in reg_invs]
        if inv_ov:
            for oi in inv_ov:
                if oi not in dup_invs:
                    dup_invs.append(oi)
            if inv_hit_entry is None:
                inv_hit_entry = reg

        ord_ov = [x for x in clean_ords if x in reg_ords]
        if ord_ov:
            for oo in ord_ov:
                if oo not in dup_ords:
                    dup_ords.append(oo)
            if ord_hit_entry is None:
                ord_hit_entry = reg

        po_ov = [p for p in clean_pos if p in reg_pos]
        if po_ov:
            for op in po_ov:
                if op not in dup_pos:
                    dup_pos.append(op)
            if po_hit_entry is None:
                po_hit_entry = reg

        if batch_fingerprint and reg.get("fingerprint") == batch_fingerprint and fp_hit_entry is None:
            fp_hit_entry = reg

    is_dup = bool(dup_invs) or bool(dup_ords) or bool(dup_pos) or (fp_hit_entry is not None)
    prior_ref = inv_hit_entry or ord_hit_entry or po_hit_entry or fp_hit_entry
    reason_parts = []
    if dup_invs:
        reason_parts.append(f"Invoice # already committed: {', '.join(dup_invs)}")
    if dup_ords:
        reason_parts.append(f"Order # already committed: {', '.join(dup_ords)}")
    if dup_pos:
        reason_parts.append(f"PO# already committed: {', '.join(dup_pos)}")
    if fp_hit_entry is not None:
        reason_parts.append(f"Identical invoice batch fingerprint (`{batch_fingerprint[:10]}`) committed @ {fp_hit_entry.get('committed_at', 'earlier')}")

    return {
        "is_duplicate": is_dup,
        "duplicate_invoice_numbers": dup_invs,
        "duplicate_order_numbers": dup_ords,
        "duplicate_pos": dup_pos,
        "is_fingerprint_duplicate": fp_hit_entry is not None,
        "prior_commit_entry": prior_ref,
        "reason": " • ".join(reason_parts) if reason_parts else "",
    }


def is_delivery_or_freight_fee_line(desc: str, sku: str = "") -> bool:
    """Identifies purveyor Delivery / Freight / Fuel Surcharge / Drop Fee lines so they NEVER pollute Pantry food SKUs."""
    d = re.sub(r"\s+", " ", str(desc or "").lower()).strip()
    if not d:
        return False
    # Exact or standalone fee descriptions (e.g., 'Delivery', 'Delivery Fee', 'Fuel Surcharge', 'Freight Charge')
    if re.fullmatch(r"(?:delivery|freight|shipping|fuel|drop|handling|service)(?:\s+(?:fee|charge|surcharge|cost))?", d):
        return True
    if any(k in d for k in ("delivery fee", "delivery charge", "freight charge", "fuel surcharge", "drop fee", "drop charge", "handling fee", "minimum order fee")):
        return True
    return False


def summarize_delivery_fees_by_purveyor(db_data: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Aggregates tracked delivery & freight charges by Purveyor from `db_data['delivery_fee_ledger']`."""
    ledger = db_data.get("delivery_fee_ledger") or []
    by_v: Dict[str, Dict[str, Any]] = {}
    for entry in ledger:
        pv = str(entry.get("vendor") or "Unknown Purveyor").strip()
        amt = float(entry.get("amount", 0.0) or 0.0)
        dt = str(entry.get("date") or "")
        slot = by_v.setdefault(pv, {"Purveyor": pv, "Deliveries Logged": 0, "Total Delivery Fees ($)": 0.0, "Latest Date": ""})
        slot["Deliveries Logged"] += 1
        slot["Total Delivery Fees ($)"] = round(slot["Total Delivery Fees ($)"] + amt, 2)
        if dt > slot["Latest Date"]:
            slot["Latest Date"] = dt
    rows = sorted(by_v.values(), key=lambda x: x["Total Delivery Fees ($)"], reverse=True)
    for r in rows:
        cnt = max(1, int(r["Deliveries Logged"]))
        r["Avg Fee / Ticket ($)"] = round(r["Total Delivery Fees ($)"] / cnt, 2)
    return rows


def format_gl_account_option_label(gl_row: Dict[str, Any]) -> str:
    """Formats a 2-Tier Hotel GL row for clear Invoice Scanner coding dropdowns."""
    dept_n = str(gl_row.get("gl_dept_name") or "").strip()
    dept_c = str(gl_row.get("gl_dept_code") or "").strip()
    if not dept_n and dept_c:
        dept_n = dept_c
    gl_nm = str(gl_row.get("gl_name") or gl_row.get("gl_class") or "Food COGS").strip()
    gl_cd = str(gl_row.get("gl_code") or "").strip()
    prefix = f"{dept_n} | " if dept_n else ""
    return f"{prefix}{gl_nm} ({gl_cd})" if gl_cd else f"{prefix}{gl_nm}"


def get_invoice_gl_account_options(db_data: Dict[str, Any]) -> Tuple[List[str], Dict[str, Dict[str, str]]]:
    """Returns sorted 2-Tier GL dropdown labels and a label -> full GL metadata map."""
    s = (db_data or {}).get("settings") or {}
    gl_rows = normalize_birchstreet_gl_table(s.get("birchstreet_gl_table") or s.get("birchstreet_gl_map"))
    options: List[str] = []
    lookup: Dict[str, Dict[str, str]] = {}
    for r in gl_rows:
        lbl = format_gl_account_option_label(r)
        if lbl in lookup:
            lbl = f"{lbl} [{r.get('gl_id', '')}]"
        options.append(lbl)
        lookup[lbl] = {
            "gl_id": str(r.get("gl_id", "")),
            "gl_dept_code": str(r.get("gl_dept_code", "260")),
            "gl_dept_name": str(r.get("gl_dept_name", "260 — Food 11")),
            "gl_name": str(r.get("gl_name", "")),
            "gl_code": str(r.get("gl_code", "")),
            "account_type": str(r.get("account_type", "COGS - Food")),
            "gl_label": lbl,
        }
    return options, lookup


def summarize_staged_invoice_gl_allocation(staged_updates: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Groups staged invoice dollars cleanly by 2-Tier GL Department + Sub-GL Account."""
    buckets: Dict[str, Dict[str, Any]] = {}
    for x in (staged_updates or []):
        is_zero_oos = bool(x.get("is_oos") and float(x.get("pct_change", 0.0) or 0.0) == 0.0)
        ext = 0.0 if is_zero_oos else float(x.get("line_extended_total", x.get("price", 0.0)) or 0.0)
        tax_d = 0.0 if is_zero_oos else float(x.get("est_tax_dollars", 0.0) or 0.0)
        g_dc = str(x.get("gl_dept_code", "") or "").strip()
        g_dn = str(x.get("gl_dept_name", "") or "").strip()
        g_cd = str(x.get("gl_code", "") or "").strip()
        g_nm = str(x.get("gl_class", "") or "").strip()
        g_tp = str(x.get("gl_account_type", "") or "").strip()
        if not g_dc:
            g_dc, g_dn = infer_gl_dept_from_code(g_cd, g_nm, g_tp)
        key = f"{g_dc}::{g_cd}::{g_nm}"
        if key not in buckets:
            buckets[key] = {
                "gl_dept_code": g_dc,
                "gl_dept_name": g_dn,
                "gl_code": g_cd,
                "gl_name": g_nm,
                "account_type": g_tp,
                "gl_label": format_gl_account_option_label({
                    "gl_dept_code": g_dc,
                    "gl_dept_name": g_dn,
                    "gl_name": g_nm,
                    "gl_code": g_cd,
                }),
                "line_count": 0,
                "pretax_subtotal": 0.0,
                "est_tax_dollars": 0.0,
                "total_with_tax": 0.0,
            }
        b = buckets[key]
        b["line_count"] += 1
        b["pretax_subtotal"] = round(b["pretax_subtotal"] + ext, 2)
        b["est_tax_dollars"] = round(b["est_tax_dollars"] + tax_d, 2)
        b["total_with_tax"] = round(b["pretax_subtotal"] + b["est_tax_dollars"], 2)
    return sorted(buckets.values(), key=lambda r: (str(r["gl_dept_code"]), str(r["gl_code"]), str(r["gl_name"])))


def apply_invoice_gl_overrides_to_stage_bundle(
    db_data: Dict[str, Any],
    stg_bundle: Dict[str, Any],
    gl_overrides_by_sku: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    """
    Applies per-SKU or bulk multi-line GL coding overrides (e.g., routing Made Market / Coffee Shop lines
    to `650 — Retail | Cost of Food RS (65006072500.000)` while keeping kitchen items on `260 — Food 11`)
    and recalculates the GL Spend Allocation Breakdown + Culinary vs. Retail vs. OS&E subtotals live.
    """
    if not isinstance(stg_bundle, dict):
        return stg_bundle
    ov_map = {str(k).strip(): str(v).strip() for k, v in (gl_overrides_by_sku or {}).items() if str(k).strip() and str(v).strip()}
    _, gl_lookup = get_invoice_gl_account_options(db_data)
    by_code = {v["gl_code"]: v for v in gl_lookup.values() if v.get("gl_code")}
    by_name = {v["gl_name"].lower(): v for v in gl_lookup.values() if v.get("gl_name")}

    def _resolve_target(raw_choice: str) -> Optional[Dict[str, str]]:
        if raw_choice in gl_lookup:
            return gl_lookup[raw_choice]
        if raw_choice in by_code:
            return by_code[raw_choice]
        if raw_choice.lower() in by_name:
            return by_name[raw_choice.lower()]
        m_cd = re.search(r"\(([^()]+)\)\s*$", raw_choice)
        if m_cd and m_cd.group(1).strip() in by_code:
            return by_code[m_cd.group(1).strip()]
        return None

    staged = [dict(x) for x in (stg_bundle.get("staged_updates") or [])]
    preview = [dict(x) for x in (stg_bundle.get("preview_rows") or [])]

    for s_row in staged:
        sk = str(s_row.get("sku", "")).strip()
        if sk in ov_map:
            picked = _resolve_target(ov_map[sk])
            if picked is not None:
                s_row["gl_dept_code"] = picked["gl_dept_code"]
                s_row["gl_dept_name"] = picked["gl_dept_name"]
                s_row["gl_class"] = picked["gl_name"]
                s_row["gl_code"] = picked["gl_code"]
                s_row["gl_account_type"] = picked["account_type"]
                s_row["gl_label"] = picked["gl_label"]
                s_row["custom_gl_class"] = picked["gl_name"]
                s_row["custom_gl_override"] = picked["gl_code"]
                v_rates = get_purveyor_tax_rates(db_data, s_row.get("vendor") or stg_bundle.get("tax_summary", {}).get("vendor", "US Foods"))
                is_opex = str(picked["account_type"]).startswith("OpEx") or s_row.get("department") == NON_FOOD_DEPARTMENT
                new_tax_pct = float(v_rates["non_food_tax_pct"] if is_opex else v_rates["food_tax_pct"])
                is_zero_oos = bool(s_row.get("is_oos") and float(s_row.get("pct_change", 0.0) or 0.0) == 0.0)
                ext_v = 0.0 if is_zero_oos else float(s_row.get("line_extended_total", s_row.get("price", 0.0)) or 0.0)
                s_row["tax_rate_pct"] = new_tax_pct
                s_row["est_tax_dollars"] = round(ext_v * (new_tax_pct / 100.0), 2)

    staged_by_sku = {str(x.get("sku", "")).strip(): x for x in staged}
    for p_row in preview:
        act = str(p_row.get("Action", ""))
        if act.startswith(("💳", "🚚")):
            continue
        sk = str(p_row.get("SKU", "")).strip()
        if sk in staged_by_sku:
            sr = staged_by_sku[sk]
            p_row["GL Account"] = sr.get("gl_label") or format_gl_account_option_label(sr)
            p_row["BirchStreet GL"] = sr.get("gl_code", "")
            p_row["P&L Bucket"] = sr.get("gl_account_type", "")
            p_row["Tax %"] = sr.get("tax_rate_pct", p_row.get("Tax %", 0.0))
            p_row["Est. Tax ($)"] = sr.get("est_tax_dollars", p_row.get("Est. Tax ($)", 0.0))

    gl_breakdown = summarize_staged_invoice_gl_allocation(staged)
    nf_items = [x for x in staged if str(x.get("gl_account_type", "")).startswith("OpEx") or x.get("department") == NON_FOOD_DEPARTMENT]
    cogs_items = [x for x in staged if x not in nf_items]
    food_pretax_sub = round(sum(0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"])) for x in cogs_items), 2)
    nf_pretax_sub = round(sum(0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"])) for x in nf_items), 2)
    cul_food_sub = round(sum(
        0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"]))
        for x in staged
        if str(x.get("gl_account_type", "")).strip() == "COGS - Food"
    ), 2)
    retail_sub = round(sum(
        0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"]))
        for x in staged
        if str(x.get("gl_dept_code", "")).strip() == "650" or "retail" in str(x.get("gl_account_type", "")).lower() or "sundry" in str(x.get("gl_account_type", "")).lower()
    ), 2)
    bev_sub = round(sum(
        0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"]))
        for x in staged
        if str(x.get("gl_account_type", "")).strip() == "COGS - Beverage"
    ), 2)
    food_tax_tot = round(sum(0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("est_tax_dollars", 0.0)) for x in cogs_items), 2)
    nf_tax_tot = round(sum(0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("est_tax_dollars", 0.0)) for x in nf_items), 2)
    credit_tot = float((stg_bundle.get("tax_summary") or {}).get("credit_memos_total", 0.0) or 0.0)
    delivery_tot = float((stg_bundle.get("tax_summary") or {}).get("delivery_fees_total", 0.0) or 0.0)
    total_tax = round(food_tax_tot + nf_tax_tot, 2)
    est_grand = round(food_pretax_sub + nf_pretax_sub + total_tax + delivery_tot - credit_tot, 2)

    out_bundle = dict(stg_bundle)
    out_bundle["staged_updates"] = staged
    out_bundle["preview_rows"] = preview
    out_bundle["cogs_staged"] = cogs_items
    out_bundle["nf_staged"] = nf_items
    out_bundle["gl_spend_breakdown"] = gl_breakdown
    tx_out = dict(stg_bundle.get("tax_summary") or {})
    tx_out.update({
        "food_pretax_subtotal": food_pretax_sub,
        "culinary_food_pretax_subtotal": cul_food_sub,
        "retail_market_pretax_subtotal": retail_sub,
        "beverage_pretax_subtotal": bev_sub,
        "non_food_pretax_subtotal": nf_pretax_sub,
        "food_tax_dollars": food_tax_tot,
        "non_food_tax_dollars": nf_tax_tot,
        "total_tax_dollars": total_tax,
        "estimated_invoice_total_with_tax": est_grand,
    })
    out_bundle["tax_summary"] = tx_out
    return out_bundle


def stage_batch_invoice_dataframe(
    db_data: Dict[str, Any],
    inv_df: Any,
    vendor: str,
    sku_col: str,
    desc_col: str,
    pack_col: str,
    price_col: str,
    bar_pour_yield: float = 95.0,
    prices_include_tax: bool = False,
    extreme_swing_threshold_pct: float = 75.0,
    creep_window_days: int = 30,
    ref_dt: Optional[datetime] = None,
    po_col: str = "(Auto-Detect PO#)",
) -> Dict[str, Any]:
    """
    v8.8.3 Hardened Multi-Date 30-Day Invoice Batch Stager:
      1) Per-Purveyor Food vs. Non-Food Split Tax Engine (`4.017%` US Foods Food, `0%` Sysco/GoFresh, `8.517%` Non-Food OS&E).
         Also auto-reads an optional `Purveyor` / `Vendor` column when dropping a consolidated 30-day multi-purveyor CSV!
      2) Chronological Multi-Week Intra-Batch Tracking (`Invoice Date` column):
         When a 30-day CSV contains 2–4 weekly deliveries of the same SKU (even on a brand-new `0-SKU` Clean-Slate hotel!),
         tracks Week-1 ➔ Week-2 ➔ Week-4 price steps so `+3% + +3%` Stair-Step Price Creep (`📈 CREEP SPIKE`), `🚨 >5% Spikes`,
         and `🛑 >=75% UOM Case-vs-Bottle Holds` are caught live on Day 1!
      3) Up-front `🚨 SHORT / OUT OF STOCK` in Column 1 (`Action`) & Priority Alert Sorting (so Spikes, Creep, Shorts,
         UOM Swings & Credit Memos appear right at the top of the table!).
    """
    s = db_data.get("settings", {})
    creep_days = int(s.get("price_creep_window_days", creep_window_days) or 30)
    existing_by_sku = {str(i.get("sku", "")).strip(): i for i in db_data.get("ingredients", [])}
    cols = list(inv_df.columns)
    qty_ship_cols = [c for c in cols if any(k in str(c).lower() for k in ["ship", "qty", "quantity", "deliv"]) and c != price_col]
    date_cols = [c for c in cols if any(k in str(c).lower() for k in ["invoice date", "inv date", "delivery date", "date"])]
    vendor_cols = [c for c in cols if str(c).strip().lower() in ("purveyor", "vendor", "distributor")]
    mode_cols = [c for c in cols if str(c).strip().lower() in ("pricing mode", "pricing_mode", "billed mode", "uom mode")]
    inv_num_cols = [c for c in cols if str(c).strip().lower() in ("invoice #", "invoice number", "invoice_number", "invoice no", "inv #", "inv no")]
    ord_num_cols = [c for c in cols if str(c).strip().lower() in ("order #", "order number", "order_number", "order no", "ord #", "ord no")]

    work_df = inv_df.dropna(how="all").copy()
    po_analysis = extract_and_analyze_batch_po_numbers(
        work_df,
        po_col=po_col,
        expected_prefix=str(s.get("po_prefix_pattern", "") or ""),
    )
    row_po_lookup = po_analysis["row_po_map"]
    if date_cols:
        dc0 = date_cols[0]
        try:
            work_df["_parsed_inv_dt"] = [
                datetime.strptime(str(v).strip()[:10], "%Y-%m-%d") if re.match(r"^\d{4}-\d{2}-\d{2}", str(v).strip()) else None
                for v in work_df[dc0]
            ]
            if any(x is not None for x in work_df["_parsed_inv_dt"]):
                work_df["_orig_ord"] = list(range(len(work_df)))
                work_df = work_df.sort_values(
                    by=["_parsed_inv_dt", "_orig_ord"],
                    key=lambda ser: ser.map(lambda x: x if x is not None else datetime.max) if ser.name == "_parsed_inv_dt" else ser,
                    kind="mergesort",
                )
        except Exception:
            pass

    # Track intra-batch chronological deliveries per SKU:
    # sku -> {"first_price": float, "latest_good_price": float, "steps": int, "hist_events": List[Dict]}
    batch_tracker: Dict[str, Dict[str, Any]] = {}

    preview_rows: List[Dict[str, Any]] = []
    staged_updates: List[Dict[str, Any]] = []
    credit_memos_staged: List[Dict[str, Any]] = []
    delivery_fees_staged: List[Dict[str, Any]] = []
    short_oos_alerts_map: Dict[str, Dict[str, Any]] = {}

    for idx_rw, r in work_df.iterrows():
        raw_sku = str(r[sku_col]).strip()
        row_po_num = row_po_lookup.get(idx_rw, "")
        raw_desc = str(r[desc_col]).strip()
        if not raw_sku or raw_sku.lower() == "nan":
            continue

        row_vendor = "US Foods" if vendor.startswith(("🔄", "Auto-Detect")) else vendor
        if vendor_cols and (vendor == "US Foods" or vendor.startswith(("🔄", "Auto-Detect"))):
            rv_cand = str(r[vendor_cols[0]]).strip()
            if rv_cand and rv_cand.lower() != "nan":
                row_vendor = rv_cand

        row_pricing_mode = "Per Case"
        if mode_cols:
            rm_cand = str(r[mode_cols[0]]).strip()
            if rm_cand in ("Per Case", "Per LB", "Per Each"):
                row_pricing_mode = rm_cand

        row_dt_str = (ref_dt or datetime.now()).strftime("%Y-%m-%d")
        if date_cols:
            rd_cand = str(r[date_cols[0]]).strip()[:10]
            if re.match(r"^\d{4}-\d{2}-\d{2}$", rd_cand):
                row_dt_str = rd_cand

        tax_rates = get_purveyor_tax_rates(db_data, row_vendor)

        raw_prc_str = str(r[price_col]).strip()
        is_neg_price = ("-" in raw_prc_str) or (raw_prc_str.startswith("(") and raw_prc_str.endswith(")"))
        try:
            abs_p = float(re.sub(r"[^0-9.]", "", raw_prc_str))
            signed_p = -abs_p if is_neg_price else abs_p
        except ValueError:
            continue

        row_blob = " ".join(str(r[c]) for c in cols if not str(c).startswith("_")).lower()
        shipped_zero = False
        shipped_neg = False
        row_line_qty = 1.0
        for qc in qty_ship_cols:
            q_str = str(r[qc]).strip()
            if re.fullmatch(r"-?\d+(?:\.\d+)?", q_str):
                qv = float(q_str)
                if qv == 0.0:
                    shipped_zero = True
                elif qv < 0.0:
                    shipped_neg = True
                elif qv > 0.0:
                    row_line_qty = qv

        is_credit_memo = signed_p < 0.0 or shipped_neg or ("credit memo" in row_blob) or ("shortage credit" in row_blob)
        is_delivery_fee = (not is_credit_memo) and is_delivery_or_freight_fee_line(raw_desc, raw_sku)
        ps, pqty, pun, pexp = auto_detect_row_pack_size(r, pack_col, [c for c in cols if not str(c).startswith("_")])
        if ps.upper() == "1/LB" and row_pricing_mode == "Per Case" and abs_p < 25.0 and any(k in raw_desc.lower() for k in ["beef", "pork", "sirloin", "short rib", "filet", "chuck"]):
            row_pricing_mode = "Per LB"
        b_name, b_tier = classify_brand("", raw_desc, row_vendor)
        dept, fam, primal_sub, spec = classify_ingredient_taxonomy_v3(raw_desc, row_vendor, ps)
        is_nf = (dept == NON_FOOD_DEPARTMENT)
        appl_tax_pct = tax_rates["non_food_tax_pct"] if is_nf else tax_rates["food_tax_pct"]

        prior_batch = batch_tracker.get(raw_sku)

        if is_credit_memo and abs_p > 0:
            ex_old = (
                round(float(prior_batch["latest_good_price"]), 2)
                if prior_batch
                else (round(float(existing_by_sku[raw_sku]["price"]), 2) if raw_sku in existing_by_sku else 0.0)
            )
            cm_entry = {
                "sku": raw_sku,
                "name": raw_desc,
                "vendor": row_vendor,
                "department": dept,
                "credit_amount": round(abs_p, 2),
                "tax_rate_pct": appl_tax_pct,
                "date": row_dt_str,
            }
            credit_memos_staged.append(cm_entry)
            cm_entry["po_number"] = row_po_num
            preview_rows.append({
                "Action": "💳 CREDIT MEMO (Quarantined)",
                "PO #": row_po_num or "—",
                "SKU": raw_sku,
                "Item": raw_desc,
                "Purveyor": row_vendor,
                "BirchStreet GL": existing_by_sku.get(raw_sku, {}).get("gl_code", "7100-01"),
                "P&L Bucket": "AP Credit Memo",
                "Department": dept,
                "Canonical Family": fam,
                "Pack Math": pexp,
                "30d Base ($)": ex_old,
                "Old ($)": ex_old,
                "New ($)": -round(abs_p, 2),
                "Δ %": 0.0,
                "30d Creep %": 0.0,
                "Tax %": appl_tax_pct,
                "Est. Tax ($)": -round(abs_p * (appl_tax_pct / 100.0), 2),
                "Status": "💳 Credit Logged (Unit $ Protected)",
            })
            continue

        if is_delivery_fee and abs_p > 0:
            fee_amt = round(abs_p * max(1.0, row_line_qty), 2)
            delivery_fees_staged.append({
                "sku": raw_sku,
                "name": raw_desc,
                "vendor": row_vendor,
                "amount": fee_amt,
                "date": row_dt_str,
                "po_number": row_po_num,
            })
            preview_rows.append({
                "Action": "🚚 DELIVERY FEE (Tracked)",
                "PO #": row_po_num or "—",
                "SKU": raw_sku,
                "Item": raw_desc,
                "Purveyor": row_vendor,
                "BirchStreet GL": "7200-DELIV",
                "P&L Bucket": "Delivery / Freight Expense",
                "Department": "Delivery & Freight",
                "Canonical Family": "Purveyor Delivery Fee",
                "Pack Math": "Flat Fee",
                "Qty": round(row_line_qty, 2),
                "30d Base ($)": 0.0,
                "Old ($)": 0.0,
                "New ($)": round(abs_p, 2),
                "Ext. Total ($)": fee_amt,
                "Δ %": 0.0,
                "30d Creep %": 0.0,
                "Tax %": 0.0,
                "Est. Tax ($)": 0.0,
                "Status": "🚚 Tracked by Purveyor (Not a Pantry SKU)",
            })
            continue

        is_oos = any(k in row_blob for k in OUT_OF_STOCK_KEYWORDS) or shipped_zero
        if signed_p <= 0.0 and not is_oos:
            continue

        clean_p = round(signed_p / (1.0 + appl_tax_pct / 100.0), 2) if (prices_include_tax and appl_tax_pct > 0 and signed_p > 0) else round(signed_p, 2)
        line_ext_pretax = round(clean_p * max(1.0, row_line_qty), 2)
        est_tax_dollars = round(line_ext_pretax * (appl_tax_pct / 100.0), 2)

        status_badge = "🚨 SHORT / OUT OF STOCK" if is_oos else "✅ Active"
        needs_swing_approval = False
        is_creep_spike = False
        prior_steps_30d = 0
        thresh = float(existing_by_sku.get(raw_sku, {}).get("spike_alert_pct", s.get("price_spike_alert_pct", 5.0)))

        if prior_batch is not None:
            # Subsequent weekly delivery of the SAME SKU inside a multi-week 30-day invoice CSV!
            old_p = float(prior_batch["latest_good_price"])
            if clean_p <= 0.0 and is_oos:
                clean_p = old_p
                est_tax_dollars = 0.0
            pct_chg = round(((clean_p - old_p) / old_p) * 100.0, 1) if old_p > 0 else 0.0
            anchor_30d_p = float(prior_batch["first_price"])
            prior_steps_30d = int(prior_batch["steps"])
            creep_30d_pct = round(((clean_p - anchor_30d_p) / anchor_30d_p) * 100.0, 1) if anchor_30d_p > 0 else pct_chg

            if is_oos:
                action = f"🚨 SHORT / OUT ({pct_chg:+.1f}%)" if pct_chg != 0 else "🚨 SHORT / OUT OF STOCK"
            elif old_p > 0 and (pct_chg >= float(extreme_swing_threshold_pct) or pct_chg <= -45.0):
                needs_swing_approval = True
                action = f"🛑 UOM / SWING {pct_chg:+.1f}% (Hold)"
            elif pct_chg >= thresh:
                action = f"🚨 SPIKE +{pct_chg:.1f}%"
            elif pct_chg > 0 and creep_30d_pct >= thresh and prior_steps_30d >= 1:
                is_creep_spike = True
                action = f"📈 CREEP SPIKE +{pct_chg:.1f}% (+{creep_30d_pct:.1f}% / {creep_days}d)"
            elif pct_chg != 0:
                action = f"🔄 Price Update ({pct_chg:+.1f}%)"
            else:
                action = "✅ No Change"

            if not is_oos and not needs_swing_approval and clean_p > 0:
                if clean_p != old_p:
                    prior_batch["steps"] += 1
                    prior_batch["hist_events"].append({
                        "date": row_dt_str,
                        "old_price": round(old_p, 2),
                        "new_price": round(clean_p, 2),
                        "pct_change": pct_chg,
                        "creep_30d_pct": creep_30d_pct,
                    })
                prior_batch["latest_good_price"] = clean_p

        elif raw_sku in existing_by_sku:
            old_item = existing_by_sku[raw_sku]
            old_p = float(old_item.get("price", clean_p) or clean_p)
            if clean_p <= 0.0 and is_oos:
                clean_p = old_p
                est_tax_dollars = 0.0
            pct_chg = round(((clean_p - old_p) / old_p) * 100.0, 1) if old_p > 0 else 0.0

            creep_info = get_rolling_price_creep_anchor(
                db_data, raw_sku, old_p, rolling_window_days=creep_days, ref_dt=ref_dt
            )
            anchor_30d_p = float(creep_info["anchor_30d_price"] or old_p)
            prior_steps_30d = int(creep_info["prior_steps_30d"])
            creep_30d_pct = round(((clean_p - anchor_30d_p) / anchor_30d_p) * 100.0, 1) if anchor_30d_p > 0 else pct_chg

            if is_oos:
                action = f"🚨 SHORT / OUT ({pct_chg:+.1f}%)" if pct_chg != 0 else "🚨 SHORT / OUT OF STOCK"
            elif old_p > 0 and (pct_chg >= float(extreme_swing_threshold_pct) or pct_chg <= -45.0):
                needs_swing_approval = True
                action = f"🛑 UOM / SWING {pct_chg:+.1f}% (Hold)"
            elif pct_chg >= thresh:
                action = f"🚨 SPIKE +{pct_chg:.1f}%"
            elif pct_chg > 0 and creep_30d_pct >= thresh and prior_steps_30d >= 1:
                is_creep_spike = True
                action = f"📈 CREEP SPIKE +{pct_chg:.1f}% (+{creep_30d_pct:.1f}% / {creep_days}d)"
            elif pct_chg != 0:
                action = f"🔄 Price Update ({pct_chg:+.1f}%)"
            else:
                action = "✅ No Change"

            good_p = old_p if (is_oos or needs_swing_approval) else clean_p
            batch_tracker[raw_sku] = {
                "first_price": anchor_30d_p,
                "latest_good_price": good_p,
                "steps": prior_steps_30d + (1 if (not is_oos and not needs_swing_approval and clean_p != old_p) else 0),
                "hist_events": (
                    [{"date": row_dt_str, "old_price": round(old_p, 2), "new_price": round(clean_p, 2), "pct_change": pct_chg, "creep_30d_pct": creep_30d_pct}]
                    if (not is_oos and not needs_swing_approval and clean_p != old_p)
                    else []
                ),
            }
        else:
            if clean_p <= 0.0:
                continue
            old_p = clean_p
            anchor_30d_p = clean_p
            pct_chg = 0.0
            creep_30d_pct = 0.0
            action = (
                "🚨 SHORT / OUT (New SKU)"
                if is_oos
                else ("📦 New Non-Food / OS&E" if is_nf else "🆕 New Vault SKU")
            )
            batch_tracker[raw_sku] = {
                "first_price": clean_p,
                "latest_good_price": clean_p,
                "steps": 0,
                "hist_events": [],
            }

        if is_oos:
            imp = get_deep_impacted_recipes(db_data, ing_name=raw_desc, sku=raw_sku)
            short_oos_alerts_map[raw_sku] = {
                "sku": raw_sku,
                "name": raw_desc,
                "vendor": row_vendor,
                "impacted_recipes": imp["impacted_preps"] + imp["impacted_dishes"],
            }

        def_yield = (
            float(bar_pour_yield)
            if dept.startswith("Bar:") and fam not in ["Beer - Domestic Case", "Beer - Craft / Import Case", "Hard Seltzer & RTD", "Club Soda, Tonic & Ginger Beer"]
            else get_standard_culinary_yield(raw_desc, dept, fam, spec)
        )
        ex_ing_for_gl = existing_by_sku.get(raw_sku) or {}
        gl_probe_ing = {
            "name": raw_desc,
            "vendor": row_vendor,
            "pack_size_str": ps,
            "department": dept,
            "canonical_family": fam,
        }
        if ex_ing_for_gl.get("custom_gl_class"):
            gl_probe_ing["custom_gl_class"] = ex_ing_for_gl["custom_gl_class"]
        if ex_ing_for_gl.get("custom_gl_override"):
            gl_probe_ing["custom_gl_override"] = ex_ing_for_gl["custom_gl_override"]
        full_gl_i = resolve_birchstreet_gl_full(
            gl_probe_ing,
            s.get("birchstreet_gl_table") or s.get("birchstreet_gl_map"),
        )
        gl_dept_c_i = full_gl_i["gl_dept_code"]
        gl_dept_n_i = full_gl_i["gl_dept_name"]
        gl_cls_i = full_gl_i["gl_name"]
        gl_cd_i = full_gl_i["gl_code"]
        gl_tp_i = full_gl_i["account_type"]
        gl_label_i = format_gl_account_option_label(full_gl_i)

        # If a brand-new SKU was held by >=75% UOM swing on week 4 after week 1 loaded its real case price, preserve week 1's safe case price for commit!
        safe_baseline_price = float(batch_tracker[raw_sku]["latest_good_price"]) if raw_sku in batch_tracker else round(old_p, 2)

        p_row = {
            "Action": action,
            "PO #": row_po_num or "—",
            "SKU": raw_sku,
            "Item": raw_desc,
            "Purveyor": row_vendor,
            "GL Account": gl_label_i,
            "BirchStreet GL": gl_cd_i,
            "P&L Bucket": gl_tp_i,
            "Department": dept,
            "Canonical Family": fam,
            "Pack Math": pexp,
            "Qty": round(row_line_qty, 2),
            "30d Base ($)": round(anchor_30d_p, 2),
            "Old ($)": round(old_p, 2),
            "New ($)": round(clean_p, 2),
            "Ext. Total ($)": line_ext_pretax,
            "Δ %": pct_chg,
            "30d Creep %": creep_30d_pct,
            "Tax %": appl_tax_pct,
            "Est. Tax ($)": est_tax_dollars,
            "Status": status_badge,
        }
        s_row = {
            "po_number": row_po_num,
            "sku": raw_sku,
            "name": raw_desc,
            "vendor": row_vendor,
            "brand": b_name,
            "brand_tier": b_tier,
            "department": dept,
            "canonical_family": fam,
            "primal_subgroup": primal_sub,
            "cut_spec": spec,
            "pack_size_str": ps,
            "pack_qty": pqty,
            "pack_unit": pun,
            "pricing_mode": row_pricing_mode,
            "price": round(clean_p, 2),
            "line_qty": round(row_line_qty, 2),
            "line_extended_total": line_ext_pretax,
            "safe_baseline_price": round(safe_baseline_price, 2),
            "old_price": round(old_p, 2),
            "anchor_30d_price": round(anchor_30d_p, 2),
            "pct_change": pct_chg,
            "creep_30d_pct": creep_30d_pct,
            "is_creep_spike": is_creep_spike,
            "prior_steps_30d": prior_steps_30d,
            "batch_hist_events": list(batch_tracker.get(raw_sku, {}).get("hist_events", [])),
            "tax_rate_pct": appl_tax_pct,
            "est_tax_dollars": est_tax_dollars,
            "needs_swing_approval": needs_swing_approval,
            "is_oos": is_oos,
            "yield_pct": def_yield,
            "spike_alert_pct": thresh,
            "invoice_number": (str(r[inv_num_cols[0]]).strip() if inv_num_cols else ""),
            "order_number": (str(r[ord_num_cols[0]]).strip() if ord_num_cols else ""),
            "gl_dept_code": gl_dept_c_i,
            "gl_dept_name": gl_dept_n_i,
            "gl_class": gl_cls_i,
            "gl_code": gl_cd_i,
            "gl_account_type": gl_tp_i,
            "gl_label": gl_label_i,
            "custom_gl_class": str(ex_ing_for_gl.get("custom_gl_class", "") or "").strip(),
            "custom_gl_override": str(ex_ing_for_gl.get("custom_gl_override", "") or "").strip(),
            "sku_status": status_badge,
            "is_new": raw_sku not in existing_by_sku,
        }
        preview_rows.append(p_row)
        staged_updates.append(s_row)

    dedup_map = {}
    dedup_prev_map = {}
    pos_preview_rows = [pr for pr in preview_rows if not str(pr.get("Action", "")).startswith(("💳", "🚚"))]
    credit_preview_rows = [pr for pr in preview_rows if str(pr.get("Action", "")).startswith("💳")]
    delivery_preview_rows = [pr for pr in preview_rows if str(pr.get("Action", "")).startswith("🚚")]
    for p_rw, s_rw in zip(pos_preview_rows, staged_updates):
        sk_k = s_rw["sku"]
        if sk_k in dedup_map:
            prev_s = dedup_map[sk_k]
            prev_p = dedup_prev_map[sk_k]
            # Accumulate extended catch-weight qty & dollars across multiple tickets in the same batch!
            comb_qty = round(float(prev_s.get("line_qty", 1.0)) + float(s_rw.get("line_qty", 1.0)), 2)
            comb_ext = round(float(prev_s.get("line_extended_total", prev_s["price"])) + float(s_rw.get("line_extended_total", s_rw["price"])), 2)
            comb_tax = round(float(prev_s.get("est_tax_dollars", 0.0)) + float(s_rw.get("est_tax_dollars", 0.0)), 2)
            s_rw["line_qty"] = comb_qty
            s_rw["line_extended_total"] = comb_ext
            s_rw["est_tax_dollars"] = comb_tax
            p_rw["Qty"] = comb_qty
            p_rw["Ext. Total ($)"] = comb_ext
            p_rw["Est. Tax ($)"] = comb_tax
            po_parts = list(dict.fromkeys(
                [x.strip() for x in str(prev_p.get("PO #", "")).split(",") if x.strip() and x.strip() != "—"]
                + [x.strip() for x in str(p_rw.get("PO #", "")).split(",") if x.strip() and x.strip() != "—"]
            ))
            if po_parts:
                p_rw["PO #"] = ", ".join(po_parts)
        dedup_map[sk_k] = s_rw
        dedup_prev_map[sk_k] = p_rw

    final_staged = list(dedup_map.values())
    raw_final_preview = list(dedup_prev_map.values()) + credit_preview_rows + delivery_preview_rows

    def _alert_sort_rank(pr_row: Dict[str, Any]) -> int:
        act = str(pr_row.get("Action", ""))
        if act.startswith("🛑"):
            return 0
        if act.startswith("📈"):
            return 1
        if "SHORT / OUT" in act:
            return 2
        if act.startswith("🚨 SPIKE"):
            return 3
        if act.startswith("💳"):
            return 4
        if act.startswith("🔄"):
            return 5
        if act.startswith("📦"):
            return 6
        if act.startswith("✅"):
            return 7
        return 8

    final_preview = sorted(raw_final_preview, key=_alert_sort_rank)
    cogs_staged = [x for x in final_staged if x["department"] != NON_FOOD_DEPARTMENT]
    nf_staged = [x for x in final_staged if x["department"] == NON_FOOD_DEPARTMENT]
    swing_warnings = [x for x in final_staged if x.get("needs_swing_approval")]
    creep_alerts = [x for x in final_staged if x.get("is_creep_spike")]
    short_oos_alerts = list(short_oos_alerts_map.values())

    top_tax_rates = get_purveyor_tax_rates(db_data, vendor)
    food_pretax_sub = round(sum(0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"])) for x in cogs_staged), 2)
    nf_pretax_sub = round(sum(0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"])) for x in nf_staged), 2)
    food_tax_tot = round(sum(0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else x["est_tax_dollars"] for x in cogs_staged), 2)
    nf_tax_tot = round(sum(0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else x["est_tax_dollars"] for x in nf_staged), 2)
    credit_tot = round(sum(c["credit_amount"] for c in credit_memos_staged), 2)
    delivery_tot = round(sum(d["amount"] for d in delivery_fees_staged), 2)
    total_tax = round(food_tax_tot + nf_tax_tot, 2)
    est_invoice_grand_total = round(food_pretax_sub + nf_pretax_sub + total_tax + delivery_tot - credit_tot, 2)

    batch_fp = compute_invoice_batch_fingerprint(
        final_staged,
        credit_memos=credit_memos_staged,
        po_numbers=po_analysis["po_numbers"],
        vendor=vendor,
    )
    batch_invoice_numbers = _clean_invoice_gate_tokens(
        ([str(v) for v in work_df[inv_num_cols[0]].tolist()] if inv_num_cols else [])
        + [x.get("invoice_number", "") for x in final_staged]
    )
    # Exclude tokens that are identical to a PO# so Gate 1 stays distinct from Gate 3
    po_set_u = {str(p).strip().upper() for p in (po_analysis.get("po_numbers") or [])}
    batch_invoice_numbers = [iv for iv in batch_invoice_numbers if iv not in po_set_u]
    batch_order_numbers = _clean_invoice_gate_tokens(
        ([str(v) for v in work_df[ord_num_cols[0]].tolist()] if ord_num_cols else [])
        + [x.get("order_number", "") for x in final_staged]
    )

    dup_check = check_duplicate_invoice_guard(
        db_data,
        batch_fingerprint=batch_fp,
        po_numbers=po_analysis["po_numbers"],
        vendor=vendor,
        invoice_numbers=batch_invoice_numbers,
        order_numbers=batch_order_numbers,
    )

    gl_breakdown_init = summarize_staged_invoice_gl_allocation(final_staged)
    cul_food_sub = round(sum(
        0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"]))
        for x in final_staged
        if str(x.get("gl_account_type", "")).strip() == "COGS - Food"
    ), 2)
    retail_sub = round(sum(
        0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"]))
        for x in final_staged
        if str(x.get("gl_dept_code", "")).strip() == "650" or "retail" in str(x.get("gl_account_type", "")).lower() or "sundry" in str(x.get("gl_account_type", "")).lower()
    ), 2)
    bev_sub = round(sum(
        0.0 if (x.get("is_oos") and x["pct_change"] == 0.0) else float(x.get("line_extended_total", x["price"]))
        for x in final_staged
        if str(x.get("gl_account_type", "")).strip() == "COGS - Beverage"
    ), 2)

    return {
        "staged_updates": final_staged,
        "preview_rows": final_preview,
        "po_analysis": po_analysis,
        "invoice_numbers": batch_invoice_numbers,
        "order_numbers": batch_order_numbers,
        "batch_fingerprint": batch_fp,
        "duplicate_check": dup_check,
        "cogs_staged": cogs_staged,
        "nf_staged": nf_staged,
        "credit_memos_staged": credit_memos_staged,
        "delivery_fees_staged": delivery_fees_staged,
        "swing_warnings": swing_warnings,
        "short_oos_alerts": short_oos_alerts,
        "creep_alerts": creep_alerts,
        "creep_window_days": creep_days,
        "gl_spend_breakdown": gl_breakdown_init,
        "tax_summary": {
            "vendor": vendor,
            "food_tax_pct": top_tax_rates["food_tax_pct"],
            "non_food_tax_pct": top_tax_rates["non_food_tax_pct"],
            "food_pretax_subtotal": food_pretax_sub,
            "culinary_food_pretax_subtotal": cul_food_sub,
            "retail_market_pretax_subtotal": retail_sub,
            "beverage_pretax_subtotal": bev_sub,
            "non_food_pretax_subtotal": nf_pretax_sub,
            "food_tax_dollars": food_tax_tot,
            "non_food_tax_dollars": nf_tax_tot,
            "total_tax_dollars": total_tax,
            "credit_memos_total": credit_tot,
            "delivery_fees_total": delivery_tot,
            "estimated_invoice_total_with_tax": est_invoice_grand_total,
        },
    }


def commit_staged_batch_invoices(
    db_data: Dict[str, Any],
    staged_updates: List[Dict[str, Any]],
    vendor: str,
    credit_memos: Optional[List[Dict[str, Any]]] = None,
    approve_extreme_swings: bool = False,
    commit_date_str: Optional[str] = None,
    po_numbers: Optional[List[str]] = None,
    batch_fingerprint: str = "",
    allow_duplicate_override: bool = False,
    delivery_fees: Optional[List[Dict[str, Any]]] = None,
    invoice_numbers: Optional[List[str]] = None,
    order_numbers: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    Commits staged invoice SKUs to `db_data`, protects against unapproved >=75% UOM/Case-vs-Bottle swings
    (even on brand-new multi-week 30-day uploads by reverting to `safe_baseline_price`!),
    catches Single-Invoice Spikes AND Rolling 30-Day Stair-Step Creep Spikes,
    logs Credit Memos & Pilot ROI Telemetry counters (zero PII!), and auto-reconciles Missing Recipe SKUs!
    """
    inferred_pos = list(dict.fromkeys(
        [str(p).strip().upper() for p in (po_numbers or []) if str(p).strip()]
        + [str(x.get("po_number", "")).strip().upper() for x in (staged_updates or []) if str(x.get("po_number", "")).strip()]
        + [str(c.get("po_number", "")).strip().upper() for c in (credit_memos or []) if str(c.get("po_number", "")).strip()]
    ))
    eff_fp = batch_fingerprint or compute_invoice_batch_fingerprint(
        staged_updates, credit_memos=credit_memos, po_numbers=inferred_pos, vendor=vendor
    )
    inferred_invs = _clean_invoice_gate_tokens(
        list(invoice_numbers or [])
        + [x.get("invoice_number", "") for x in (staged_updates or [])]
    )
    inferred_invs = [iv for iv in inferred_invs if iv not in set(inferred_pos)]
    inferred_ords = _clean_invoice_gate_tokens(
        list(order_numbers or [])
        + [x.get("order_number", "") for x in (staged_updates or [])]
    )
    dup_guard = check_duplicate_invoice_guard(
        db_data,
        batch_fingerprint=eff_fp,
        po_numbers=inferred_pos,
        vendor=vendor,
        invoice_numbers=inferred_invs,
        order_numbers=inferred_ords,
    )
    if dup_guard["is_duplicate"] and not allow_duplicate_override:
        return {
            "blocked_duplicate": True,
            "duplicate_info": dup_guard,
            "new_count": 0,
            "updated_count": 0,
            "spike_count": 0,
            "creep_spike_count": 0,
            "held_swings_count": 0,
            "credit_memo_count": 0,
            "spike_dollars_caught": 0.0,
            "ose_quarantined_dollars": 0.0,
            "auto_linked": [],
            "paused_generic": [],
            "committed_po_numbers": [],
            "batch_fingerprint": eff_fp,
        }

    existing_by_sku = {str(i.get("sku", "")).strip(): i for i in db_data.get("ingredients", [])}
    today_s = commit_date_str or datetime.now().strftime("%Y-%m-%d")
    new_cnt, upd_cnt, spike_cnt, creep_cnt, held_swings_cnt = 0, 0, 0, 0, 0
    spike_dollars_caught = 0.0
    ose_quarantined_dollars = 0.0

    for stg in staged_updates:
        sku_k = stg["sku"]
        item_vendor = stg.get("vendor") or vendor
        thresh_v = float(stg.get("spike_alert_pct", 5.0))
        if stg.get("department") == NON_FOOD_DEPARTMENT and not (stg.get("is_oos") and stg.get("pct_change") == 0.0):
            ose_quarantined_dollars += float(stg.get("price", 0.0) or 0.0)

        if not stg["is_new"] and sku_k in existing_by_sku:
            target = existing_by_sku[sku_k]
            target["sku_status"] = stg["sku_status"]
            target["is_archived"] = False
            if stg.get("needs_swing_approval") and not approve_extreme_swings:
                held_swings_cnt += 1
                continue
            if stg["price"] != target.get("price") and stg["price"] > 0:
                old_pv = float(target.get("price", stg["price"]) or stg["price"])
                target["last_price"] = stg.get("old_price", old_pv)
                target["price"] = stg["price"]
                upd_cnt += 1
                if stg["pct_change"] >= thresh_v:
                    spike_cnt += 1
                    spike_dollars_caught += max(0.0, float(stg["price"]) - float(stg.get("old_price", old_pv)))
                elif stg.get("is_creep_spike"):
                    creep_cnt += 1
                    spike_cnt += 1
                    anchor_v = float(stg.get("anchor_30d_price", old_pv) or old_pv)
                    spike_dollars_caught += max(0.0, float(stg["price"]) - anchor_v)

                hist_ev = stg.get("batch_hist_events") or [
                    {
                        "date": today_s,
                        "old_price": stg["old_price"],
                        "new_price": stg["price"],
                        "pct_change": stg["pct_change"],
                        "creep_30d_pct": stg.get("creep_30d_pct", stg["pct_change"]),
                    }
                ]
                for he in hist_ev:
                    db_data.setdefault("price_history", []).append({
                        "date": he.get("date", today_s),
                        "sku": sku_k,
                        "name": target["name"],
                        "vendor": item_vendor,
                        "old_price": he["old_price"],
                        "new_price": he["new_price"],
                        "pct_change": he["pct_change"],
                        "creep_30d_pct": he.get("creep_30d_pct", he["pct_change"]),
                    })
            target["vendor_invoice_desc"] = stg["name"]
            if stg["pack_qty"] != 1.0 or stg["pack_unit"] != "each":
                target["pack_size_str"] = stg["pack_size_str"]
                target["pack_qty"] = stg["pack_qty"]
                target["pack_unit"] = stg["pack_unit"]
            if stg.get("gl_code"):
                target["gl_dept_code"] = stg.get("gl_dept_code") or target.get("gl_dept_code", "")
                target["gl_dept_name"] = stg.get("gl_dept_name") or target.get("gl_dept_name", "")
                target["gl_class"] = stg.get("gl_class") or target.get("gl_class", "")
                target["gl_code"] = stg["gl_code"]
                target["gl_account_type"] = stg.get("gl_account_type") or target.get("gl_account_type", "")
            if stg.get("custom_gl_class"):
                target["custom_gl_class"] = stg["custom_gl_class"]
            if stg.get("custom_gl_override"):
                target["custom_gl_override"] = stg["custom_gl_override"]
        else:
            new_cnt += 1
            commit_price = stg["price"]
            if stg.get("needs_swing_approval") and not approve_extreme_swings:
                held_swings_cnt += 1
                commit_price = float(stg.get("safe_baseline_price", stg["old_price"]) or stg["price"])
            else:
                if stg["pct_change"] >= thresh_v:
                    spike_cnt += 1
                    spike_dollars_caught += max(0.0, float(stg["price"]) - float(stg["old_price"]))
                elif stg.get("is_creep_spike"):
                    creep_cnt += 1
                    spike_cnt += 1
                    spike_dollars_caught += max(0.0, float(stg["price"]) - float(stg.get("anchor_30d_price", stg["old_price"])))

            new_obj = {
                "sku": sku_k,
                "birchstreet_id": "BS-PENDING",
                "name": stg["name"],
                "vendor": item_vendor,
                "brand": stg["brand"],
                "brand_tier": stg["brand_tier"],
                "department": stg["department"],
                "canonical_family": stg["canonical_family"],
                "primal_subgroup": stg["primal_subgroup"],
                "cut_spec": stg["cut_spec"],
                "vendor_invoice_desc": stg["name"],
                "pack_size_str": stg["pack_size_str"],
                "pricing_mode": stg.get("pricing_mode", "Per Case"),
                "price": commit_price,
                "last_price": stg.get("old_price", commit_price),
                "pack_qty": stg["pack_qty"],
                "pack_unit": stg["pack_unit"],
                "yield_pct": stg["yield_pct"],
                "spike_alert_pct": stg["spike_alert_pct"],
                "gl_dept_code": stg.get("gl_dept_code", ""),
                "gl_dept_name": stg.get("gl_dept_name", ""),
                "gl_class": stg["gl_class"],
                "gl_code": stg["gl_code"],
                "gl_account_type": stg["gl_account_type"],
                "custom_gl_class": stg.get("custom_gl_class", ""),
                "custom_gl_override": stg.get("custom_gl_override", ""),
                "sku_status": stg["sku_status"],
                "is_archived": False,
            }
            db_data.setdefault("ingredients", []).append(new_obj)
            existing_by_sku[sku_k] = new_obj

            for he in (stg.get("batch_hist_events") or []):
                db_data.setdefault("price_history", []).append({
                    "date": he.get("date", today_s),
                    "sku": sku_k,
                    "name": stg["name"],
                    "vendor": item_vendor,
                    "old_price": he["old_price"],
                    "new_price": he["new_price"],
                    "pct_change": he["pct_change"],
                    "creep_30d_pct": he.get("creep_30d_pct", he["pct_change"]),
                })

    cm_list = list(credit_memos or [])
    if cm_list:
        db_data.setdefault("credit_memo_ledger", []).extend(cm_list)

    df_list = list(delivery_fees or [])
    if df_list:
        db_data.setdefault("delivery_fee_ledger", []).extend(df_list)
    deliv_fee_tot = round(sum(float(d.get("amount", 0.0) or 0.0) for d in df_list), 2)

    record_pilot_telemetry_event(
        db_data,
        event_type="invoice_batch_commit",
        price_spikes_caught_dollars=round(spike_dollars_caught, 2),
        ose_quarantined_dollars=round(ose_quarantined_dollars, 2),
        chef_hours_reclaimed=estimate_invoice_shipment_chef_hours_reclaimed(db_data),
    )

    db_data.setdefault("sync_logs", []).insert(0, {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "connector": f"Invoice Commit ({vendor})",
        "mode": "Live Upload",
        "summary": (
            f"Added {new_cnt} new SKU(s), updated {upd_cnt} price(s), flagged {spike_cnt} spike/creep alert(s)"
            + (f" ({creep_cnt} 30d creep)" if creep_cnt else "")
            + (f", held {held_swings_cnt} >=75% swing(s)" if held_swings_cnt else "")
            + (f", logged {len(cm_list)} credit memo(s)." if cm_list else ".")
        ),
    })
    dom_pref = ""
    for p_str in inferred_pos:
        pt = parse_invoice_po_token(p_str)
        if pt and pt["prefix"]:
            dom_pref = pt["prefix"]
            break
    s_ref = db_data.setdefault("settings", {})
    if dom_pref and not str(s_ref.get("po_prefix_pattern", "")).strip():
        s_ref["po_prefix_pattern"] = dom_pref

    gl_commit_breakdown = summarize_staged_invoice_gl_allocation(staged_updates or [])
    cul_commit_sub = round(sum(float(b["pretax_subtotal"]) for b in gl_commit_breakdown if str(b.get("account_type", "")).strip() == "COGS - Food"), 2)
    retail_commit_sub = round(sum(
        float(b["pretax_subtotal"]) for b in gl_commit_breakdown
        if str(b.get("gl_dept_code", "")).strip() == "650" or "retail" in str(b.get("account_type", "")).lower() or "sundry" in str(b.get("account_type", "")).lower()
    ), 2)
    commit_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    db_data.setdefault("committed_invoice_registry", []).insert(0, {
        "committed_at": commit_ts,
        "commit_date": today_s,
        "vendor": vendor,
        "invoice_numbers": inferred_invs,
        "order_numbers": inferred_ords,
        "po_numbers": inferred_pos,
        "po_prefix": dom_pref,
        "fingerprint": eff_fp,
        "sku_count": len(staged_updates or []),
        "total_pretax_dollars": round(sum(float(x.get("line_extended_total", x.get("price", 0.0)) or 0.0) for x in (staged_updates or [])), 2),
        "gl_spend_breakdown": gl_commit_breakdown,
    })
    db_data["committed_invoice_registry"] = db_data["committed_invoice_registry"][:250]

    for gb in gl_commit_breakdown:
        db_data.setdefault("gl_invoice_spend_ledger", []).insert(0, {
            "committed_at": commit_ts,
            "commit_date": today_s,
            "vendor": vendor,
            "invoice_numbers": ", ".join(inferred_invs),
            "order_numbers": ", ".join(inferred_ords),
            "po_numbers": ", ".join(inferred_pos),
            "gl_dept_code": gb["gl_dept_code"],
            "gl_dept_name": gb["gl_dept_name"],
            "gl_code": gb["gl_code"],
            "gl_name": gb["gl_name"],
            "account_type": gb["account_type"],
            "line_count": gb["line_count"],
            "pretax_subtotal": gb["pretax_subtotal"],
            "est_tax_dollars": gb["est_tax_dollars"],
            "total_with_tax": gb["total_with_tax"],
        })
    if "gl_invoice_spend_ledger" in db_data:
        db_data["gl_invoice_spend_ledger"] = db_data["gl_invoice_spend_ledger"][:1000]

    rec_summary = auto_reconcile_missing_skus_with_vault(db_data)
    compute_live_q_factor_indices(db_data)
    return {
        "blocked_duplicate": False,
        "duplicate_info": dup_guard,
        "new_count": new_cnt,
        "updated_count": upd_cnt,
        "spike_count": spike_cnt,
        "creep_spike_count": creep_cnt,
        "held_swings_count": held_swings_cnt,
        "credit_memo_count": len(cm_list),
        "delivery_fee_count": len(df_list),
        "delivery_fee_dollars": deliv_fee_tot,
        "spike_dollars_caught": round(spike_dollars_caught, 2),
        "ose_quarantined_dollars": round(ose_quarantined_dollars, 2),
        "gl_spend_breakdown": gl_commit_breakdown,
        "culinary_food_pretax_subtotal": cul_commit_sub,
        "retail_market_pretax_subtotal": retail_commit_sub,
        "committed_invoice_numbers": inferred_invs,
        "committed_order_numbers": inferred_ords,
        "auto_linked": rec_summary["auto_linked"],
        "paused_generic": rec_summary["paused_generic"],
        "committed_po_numbers": inferred_pos,
        "batch_fingerprint": eff_fp,
    }

# ==============================================================================
# v8.4 & v8.5: 1-CLICK TAB 2 -> TAB 3 BEO BRIDGE, SMART HOT-ONLY CHAFER FUEL
#              (BUFFETS / CARVING / RECEPTIONS; ZERO ON PLATED & COLD DELI),
#              SALES MULTI-BUFFET FUEL WASTE PROVER & RENTED BANQUET LINEN
# ==============================================================================

BANQUET_EVENT_SERVICE_TYPES: List[str] = [
    "Banquet BEO Buffet",
    "Banquet Plated",
    "Banquet Reception / Hors d'Oeuvres",
    "Banquet Carving / Action Station",
    "Banquet Beverage / Bar",
]

CHAFER_ELIGIBLE_SERVICE_TYPES = {
    "Banquet BEO Buffet",
    "Banquet Reception / Hors d'Oeuvres",
    "Banquet Carving / Action Station",
}

COLD_OR_NON_CHAFER_CATEGORIES = {
    "Salads",
    "Desserts",
    "Salads & Bowls",
    "Desserts & Pastry",
    "Cocktails",
    "Wine",
    "Beer",
    "Coffee & Espresso",
    "Zero-Proof",
    "Syrups & Mixers",
    "Specialty Cocktails & Bar",
}

COLD_DELI_AND_DISPLAY_FAMILIES = {
    "Crackers, Chips & Snacks",
    "Fruit - Fresh",
    "Ice Cream & Frozen Dairy",
    "Soft Drinks & Soda Cans",
    "Bottled Water",
    "Juices (Bulk / Shelf)",
}

COLD_DELI_SUBGROUPS = {
    "Deli Sliced Breast",
    "Deli / Cooked Top Round",
    "Dry-Cured Charcuterie",
    "Cured Leg (Buffet Ham)",
    "Cultured Yogurt",
    "Bagels & Pancakes",
    "Laminated Pastries & Rolls",
    "Cream Cheese",
    "Goat / Chevre",
}


def is_beverage_recipe(recipe_obj: Optional[Dict[str, Any]]) -> bool:
    """Returns True if a recipe belongs to Beverage / Bar COGS (GL 7110) rather than Culinary Food COGS (GL 7100)."""
    if not recipe_obj:
        return False
    if str(recipe_obj.get("division", "")).strip() == "Beverage":
        return True
    return str(recipe_obj.get("category", "")).strip() in (set(BEVERAGE_CATEGORIES) | {"Specialty Cocktails & Bar"})


def infer_default_recipe_uses_chafer(db_data: Dict[str, Any], recipe_obj: Dict[str, Any]) -> bool:
    """
    Smart default for SigmaTree™ `🔥 Uses Chafer / Sterno` toggle:
      - If `uses_chafer` is already stored explicitly on `recipe_obj`, returns `bool(recipe_obj["uses_chafer"])`.
      - Otherwise returns True for hot Food dishes in a Banquet/Catering outlet OR carrying active `beo_aliases`
        (e.g., cross-outlet sliders served on a banquet reception/buffet), automatically defaulting OFF for
        Salads, Desserts & Pastry, Cold Deli, Beverages, and pure a-la-carte items without BEO aliases!
    """
    if "uses_chafer" in recipe_obj and recipe_obj.get("uses_chafer") is not None:
        return bool(recipe_obj.get("uses_chafer"))
    out_low = str(recipe_obj.get("outlet", recipe_obj.get("service_type", "Banquets")) or "Banquets").strip().lower()
    has_beo_aliases = bool(recipe_obj.get("beo_aliases"))
    if out_low and not has_beo_aliases and not any(k in out_low for k in ("banquet", "cater", "event", "ballroom")):
        return False
    is_hot, _ = is_hot_chafer_dish(db_data, recipe_obj, ignore_explicit_flag=True)
    return bool(is_hot)


def is_hot_chafer_dish(db_data: Dict[str, Any], recipe_obj: Dict[str, Any], ignore_explicit_flag: bool = False) -> Tuple[bool, str]:
    """
    Culinary-Smart Hot Chafer / Warmer Eligibility Classifier:
      - Honors explicit SigmaTree™ `uses_chafer` toggle when set on a recipe!
      - Returns `(False, reason)` for Beverages, Cold Salads, Desserts, AND Cold Deli Buffets /
        Continental Breakfasts / Chilled Charcuterie / Cold Wraps & Sandwiches!
      - Returns `(True, 'Hot Chafer / Warmer Dish')` ONLY for dishes that actually require
        chafing fuel or carving/soup heat on a Buffet, Reception, or Carving/Action Station.
    """
    if not ignore_explicit_flag and "uses_chafer" in recipe_obj and recipe_obj.get("uses_chafer") is not None:
        if bool(recipe_obj.get("uses_chafer")):
            return True, "SigmaTree™ Chafer / Sterno Toggle ON"
        return False, "SigmaTree™ Chafer / Sterno Toggle OFF"
    if recipe_obj.get("division", "Food") == "Beverage":
        return False, "Beverage / Bar Spec"

    cat = str(recipe_obj.get("category", "Entrees"))
    if cat in COLD_OR_NON_CHAFER_CATEGORIES:
        return False, f"Cold {cat} (No Chafer)"

    title_low = str(recipe_obj.get("name", "")).lower()
    notes_low = f"{recipe_obj.get('prep_notes', '')} {recipe_obj.get('firing_spec', '')}".lower()

    hot_title_keywords = [
        "hot", "warm", "smoked", "roasted", "roast ", "baked", "grilled", "fried", "seared",
        "braised", "melted", "melt", "panini", "bisque", "soup", "chili", "grits", "carving",
        "slider", "wing", "meatball", "queso", "mac & cheese", "mac and cheese", "lasagna",
        "cacciatore", "cutlet", "milanese", "scramble", "bacon", "sausage", "pancake", "omelet",
    ]
    cold_title_keywords = [
        "cold", "chilled", "deli", "continental", "charcuterie", "antipasto", "crudite",
        "cheese board", "cheese display", "fruit display", "fruit platter", "parfait",
        "gazpacho", "ceviche", "poke", "sushi", "shrimp cocktail", "pinwheel",
        "club sandwich", "sub sandwich", "cold wrap", "chicken salad", "tuna salad",
        "bagel", "assorted danish", "muffin", "croissant sandwich",
    ]

    has_hot_title = any(hk in title_low for hk in hot_title_keywords) or recipe_has_any_fried_lines(recipe_obj)
    has_cold_title = any(ck in title_low for ck in cold_title_keywords)

    if has_cold_title and not has_hot_title:
        return False, "Cold Deli / Chilled Display (No Chafer)"

    # Also check 0-minute cook specs made purely of cold deli meats, cheeses, bakery, fruit & chips with no hot-hold execution!
    cook_mins = int(recipe_obj.get("cook_time_mins", 0) or 0)
    has_hot_notes = bool(
        re.search(
            r"\b(?:145\s*°?\s*f|165\s*°?\s*f|>145|bake|roast|smoke|simmer|sear|fry|grill|braise|retherm|steam|chafer|hot[-\s]?box)\b",
            notes_low,
        )
    )
    if cook_mins == 0 and not has_hot_title and not has_hot_notes:
        items = recipe_obj.get("items", [])
        if items:
            all_cold_ready = True
            for it in items:
                if it.get("type") != "Ingredient":
                    all_cold_ready = False
                    break
                ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
                if not ing:
                    continue
                fam = str(ing.get("canonical_family", ""))
                sub = str(ing.get("primal_subgroup", ""))
                dept = str(ing.get("department", ""))
                if not (
                    fam in COLD_DELI_AND_DISPLAY_FAMILIES
                    or sub in COLD_DELI_SUBGROUPS
                    or dept in {"Bakery & Dough", "Dairy & Cheese", "Produce & Fresh"}
                    or fam in {"Sauces, Condiments & Dressings"}
                ):
                    all_cold_ready = False
                    break
            if all_cold_ready:
                return False, "Cold Ready-to-Serve Deli Spec (No Chafer)"

    return True, "Hot Chafer / Warmer Item"


def get_beo_chafing_setup_state(db_data: Dict[str, Any], parsed_beo: Dict[str, Any]) -> Dict[str, Any]:
    """
    Resolves Plate vs. Buffet mode and `# of Buffets` for a BEO:
      1) Checks persistent `db_data["settings"]["beo_chafing_overrides"][beo_number]` if the chef toggled Plate <-> Buffet or edited `# of Buffets` in The Fireline.
      2) Otherwise auto-detects from the BEO's `service_style` & `requested_buffet_lines`:
         - `Plated` or `Beverage / Bar` -> `mode="Plate"`, `buffet_count=0` (0 Sterno).
         - `Buffet`, `Carving / Action`, `Reception` -> `mode="Buffet"`, `buffet_count=requested_buffet_lines or 1` (deterministic 1 buffet line unless BEO text or chef specifies 2, 3, etc. — zero guest-count guessing!).
    """
    s = db_data.setdefault("settings", {})
    ov_map = s.setdefault("beo_chafing_overrides", {})
    bno = str(parsed_beo.get("beo_number", "UNKNOWN")).strip()
    raw_style = str(parsed_beo.get("service_style", "Banquet BEO Buffet") or "Banquet BEO Buffet")
    low_style = raw_style.lower()
    auto_is_buffet = (
        not bool(parsed_beo.get("is_no_food_beo", False))
        and ("plated" not in low_style)
        and ("beverage" not in low_style)
        and ("bar only" not in low_style)
    )
    req_lines = parsed_beo.get("requested_buffet_lines")
    auto_buffet_cnt = max(1, int(req_lines)) if (auto_is_buffet and req_lines) else (1 if auto_is_buffet else 0)

    saved_ov = ov_map.get(bno) if isinstance(ov_map, dict) else None
    if isinstance(saved_ov, dict) and saved_ov.get("mode") in ("Plate", "Buffet"):
        is_buffet = (saved_ov["mode"] == "Buffet")
        b_cnt = max(1, int(saved_ov.get("buffet_count", 1) or 1)) if is_buffet else 0
        is_overridden = True
    else:
        is_buffet = auto_is_buffet
        b_cnt = auto_buffet_cnt
        is_overridden = False

    if is_buffet:
        if "plated" in low_style or "beverage" in low_style or "bar only" in low_style:
            effective_style = "Banquet BEO Buffet"
        elif "reception" in low_style or "hors" in low_style:
            effective_style = "Banquet Reception / Hors d'Oeuvres"
        elif "carving" in low_style or "action" in low_style:
            effective_style = "Banquet Carving / Action Station"
        else:
            effective_style = "Banquet BEO Buffet"
    else:
        effective_style = "Banquet Beverage / Bar" if ("beverage" in low_style or "bar only" in low_style) else "Banquet Plated"

    return {
        "beo_number": bno,
        "mode": "Buffet" if is_buffet else "Plate",
        "is_buffet": is_buffet,
        "buffet_count": b_cnt,
        "auto_mode": "Buffet" if auto_is_buffet else "Plate",
        "auto_buffet_count": auto_buffet_cnt,
        "is_overridden": is_overridden,
        "effective_service_style": effective_style,
    }


def set_beo_chafing_setup_override(db_data: Dict[str, Any], beo_number: str, mode: str, buffet_count: int = 1) -> Dict[str, Any]:
    s = db_data.setdefault("settings", {})
    ov_map = s.setdefault("beo_chafing_overrides", {})
    bno = str(beo_number or "UNKNOWN").strip()
    clean_mode = "Buffet" if str(mode).strip().lower().startswith("buf") else "Plate"
    clean_cnt = max(1, int(buffet_count or 1)) if clean_mode == "Buffet" else 0
    ov_map[bno] = {"mode": clean_mode, "buffet_count": clean_cnt}
    return ov_map[bno]


def evaluate_beo_sterno_from_sigmatree(
    db_data: Dict[str, Any],
    parsed_beo: Dict[str, Any],
    cans_per_chafer: Optional[int] = None,
) -> Dict[str, Any]:
    """
    Deterministic SigmaTree™ Banquet Alias -> Chafer Sterno Calculator (Replaces Cover-Based Guessing!):
      - Maps BEO menu items/aliases to `plated_recipes` in SigmaTree™.
      - Evaluates recipes belonging to the `Banquets` outlet OR carrying active `beo_aliases` (or explicit `uses_chafer=True`)
        via `is_hot_chafer_dish` / `infer_default_recipe_uses_chafer`.
      - Multiplies: `Hot Banquet Chafer Dishes × Cans_Per_Chafer (default 2) × # of Buffets` when `Plate <-> Buffet` is set to `Buffet` (and `0` when `Plate`).
    """
    setup = get_beo_chafing_setup_state(db_data, parsed_beo)
    q_cfg = db_data.get("settings", {}).get("q_factor_config", DEFAULT_Q_FACTOR_CONFIG)
    cans_ea = max(1, int(cans_per_chafer if cans_per_chafer is not None else (q_cfg.get("cans_per_chafer", 2) or 2)))

    plated_recipes = db_data.get("plated_recipes", [])
    rec_by_name = {r["name"]: r for r in plated_recipes}
    firing_dishes = build_beo_firing_dishes(parsed_beo, plated_recipes, combo_aliases=db_data.get("settings", {}).get("beo_combo_aliases"))

    chafer_dishes: List[str] = []
    non_chafer_dishes: List[str] = []
    for fd in firing_dishes:
        if fd.get("is_mapped") and fd["name"] in rec_by_name:
            r_obj = rec_by_name[fd["name"]]
            out_l = str(r_obj.get("outlet", r_obj.get("service_type", "Banquets")) or "Banquets").strip().lower()
            in_banquet_or_aliased = (
                (not out_l)
                or any(k in out_l for k in ("banquet", "cater", "event", "ballroom"))
                or bool(r_obj.get("beo_aliases"))
                or bool(r_obj.get("uses_chafer"))
            )
            if in_banquet_or_aliased and is_hot_chafer_dish(db_data, r_obj)[0]:
                if fd["name"] not in chafer_dishes:
                    chafer_dishes.append(fd["name"])
            else:
                if fd["name"] not in non_chafer_dishes:
                    non_chafer_dishes.append(fd["name"])

    if setup["is_buffet"] and chafer_dishes:
        active_chafers = len(chafer_dishes) * int(setup["buffet_count"])
    else:
        active_chafers = 0

    sterno_cans = active_chafers * cans_ea
    ose_calc = calculate_banquet_chafer_fuel_and_ose(
        db_data,
        [rec_by_name[nm] for nm in chafer_dishes if nm in rec_by_name],
        guaranteed_guests=max(1, int(parsed_beo.get("effective_guests", 0) or parsed_beo.get("guaranteed_guests", 0) or 1)),
        service_style=setup["effective_service_style"],
        service_hold_hours=2.0,
        buffet_lines_override=int(setup["buffet_count"]) if setup["is_buffet"] else 0,
        chafer_count_override=active_chafers,
    )
    return {
        "beo_number": setup["beo_number"],
        "mode": setup["mode"],
        "is_buffet": setup["is_buffet"],
        "buffet_count": setup["buffet_count"],
        "is_overridden": setup["is_overridden"],
        "effective_service_style": setup["effective_service_style"],
        "chafer_dish_names": chafer_dishes,
        "non_chafer_dish_names": non_chafer_dishes,
        "chafer_dish_count": len(chafer_dishes),
        "active_chafers": active_chafers,
        "cans_per_chafer": cans_ea,
        "total_sterno_cans": sterno_cans,
        "sterno_unit_cost": ose_calc["sterno_unit_cost"],
        "sterno_event_cost": round(sterno_cans * float(ose_calc["sterno_unit_cost"]), 2),
        "sterno_sku": ose_calc["sterno_sku"],
        "sterno_name": ose_calc["sterno_name"],
        "sterno_gl_code": ose_calc["sterno_gl_code"],
    }


def build_tab3_payload_from_parsed_beo(
    db_data: Dict[str, Any],
    parsed_beo: Dict[str, Any],
) -> Dict[str, Any]:
    """
    1-Click SigmaLens™ (Tab 2) ➔ BEO Event Builder & Order Guide (Tab 3) Bridge:
      - Normalizes Delphi service style into Tab 3's 5 banquet service formats
        (`Banquet BEO Buffet`, `Banquet Plated`, `Banquet Reception / Hors d'Oeuvres`,
         `Banquet Carving / Action Station`, `Banquet Beverage / Bar`).
      - Carries auto-detected `rounds_of` + `rounds_phrase` ('Rounds of 8') AND `requested_buffet_lines`!
    """
    plated_recipes = db_data.get("plated_recipes", [])
    _chaf_state = get_beo_chafing_setup_state(db_data, parsed_beo)
    tab3_style = _chaf_state["effective_service_style"]

    firing_dishes = build_beo_firing_dishes(parsed_beo, plated_recipes, combo_aliases=db_data.get("settings", {}).get("beo_combo_aliases"))
    matched_dishes: List[str] = []
    unmapped_lines: List[str] = []

    for fd in firing_dishes:
        if fd.get("is_mapped"):
            if fd["name"] not in matched_dishes:
                matched_dishes.append(fd["name"])
        else:
            clean_unm = str(fd.get("name", "")).replace(" [Unmapped]", "").strip()
            if clean_unm and clean_unm not in unmapped_lines:
                unmapped_lines.append(clean_unm)

    bsum = parsed_beo.get("beverage_summary", {})
    bev_phrases: List[str] = []
    for sp_line in bsum.get("unmapped_specialty_drinks", []):
        for part in re.split(r"\s*(?:&|\band\b|,|/)\s*", str(sp_line)):
            if part.strip():
                bev_phrases.append(part.strip())
    for dp in bsum.get("drink_prices", []):
        if dp.get("item"):
            bev_phrases.append(str(dp["item"]).strip())

    still_unmapped_drinks: List[str] = []
    for bp in bev_phrases:
        hit_bev_rec = match_beo_phrase_to_vault_recipe(bp, plated_recipes)
        if hit_bev_rec:
            if hit_bev_rec["name"] not in matched_dishes:
                matched_dishes.append(hit_bev_rec["name"])
        elif bp in bsum.get("unmapped_specialty_drinks", []) or any(bp in s for s in bsum.get("unmapped_specialty_drinks", [])):
            if bp not in still_unmapped_drinks and len(bp) >= 3:
                still_unmapped_drinks.append(bp)

    rec_by_name = {r["name"]: r for r in plated_recipes}
    prot_hits = sum(
        1
        for nm in matched_dishes
        if rec_by_name.get(nm, {}).get("category") in {"Entrees", "Proteins", "Mains & Entrees", "Carving & Buffet Stations"}
        and rec_by_name.get(nm, {}).get("division", "Food") != "Beverage"
    )
    if parsed_beo.get("split_entree_counts"):
        active_splits = sum(1 for sp in parsed_beo["split_entree_counts"] if int(sp.get("count", 0)) > 0)
        prot_hits = max(prot_hits, active_splits)
    protein_count = min(3, max(1, prot_hits if prot_hits > 0 else 1))

    gtd = max(1, int(parsed_beo.get("effective_guests", 0) or parsed_beo.get("guaranteed_guests", 0) or 50))
    net_pp = float(parsed_beo.get("net_food_price_per_person", 0.0) or parsed_beo.get("price_per_person", 0.0) or 0.0)
    if net_pp <= 0.0 and float(bsum.get("projected_bev_revenue", 0.0) or 0.0) > 0:
        net_pp = round(float(bsum["projected_bev_revenue"]) / gtd, 2)
    if net_pp <= 0.0:
        net_pp = 48.0

    beo_num = str(parsed_beo.get("beo_number", "UNKNOWN"))
    ev_title = str(parsed_beo.get("event_name", "Banquet Event")).strip()
    sh_dt = str(parsed_beo.get("short_date", "TBD")).strip()
    formatted_ev_name = f"BEO #{beo_num} — {ev_title}" + (f" ({sh_dt})" if sh_dt and sh_dt != "TBD" else "")

    dur_hrs = max(0.5, min(12.0, float(parsed_beo.get("event_duration_hours", 2.0) or 2.0)))
    rounds_of = max(2, min(20, int(parsed_beo.get("rounds_of", 10) or 10)))

    matched_food_dishes = [nm for nm in matched_dishes if not is_beverage_recipe(rec_by_name.get(nm))]
    matched_bev_dishes = [nm for nm in matched_dishes if is_beverage_recipe(rec_by_name.get(nm))]
    is_no_food = bool(parsed_beo.get("is_no_food_beo", False))
    raw_food_pp = float(parsed_beo.get("net_food_price_per_person", 0.0) or parsed_beo.get("price_per_person", 0.0) or 0.0)
    food_rev_est = 0.0 if (is_no_food or tab3_style == "Banquet Beverage / Bar") else round(gtd * raw_food_pp, 2)
    proj_bev_rev = round(float(bsum.get("projected_bev_revenue", 0.0) or 0.0), 2)

    tot_food_lines = len(matched_food_dishes) + len(unmapped_lines)
    tot_all_lines = tot_food_lines + len(matched_bev_dishes) + len(still_unmapped_drinks)
    food_cov_pct = round((len(matched_food_dishes) / tot_food_lines) * 100.0, 1) if tot_food_lines > 0 else (100.0 if is_no_food else 0.0)
    all_cov_pct = round(((len(matched_food_dishes) + len(matched_bev_dishes)) / tot_all_lines) * 100.0, 1) if tot_all_lines > 0 else 100.0

    return {
        "beo_number": beo_num,
        "event_name": formatted_ev_name,
        "short_date": sh_dt,
        "room_name": parsed_beo.get("room_name", "Ballroom"),
        "service_style": tab3_style,
        "is_no_food_beo": is_no_food,
        "guaranteed_guests": gtd,
        "price_per_person": round(net_pp, 2),
        "food_revenue": food_rev_est,
        "projected_bev_revenue": proj_bev_rev,
        "bar_type": str(bsum.get("bar_type", "None")),
        "bar_hours": float(bsum.get("bar_hours", 0.0) or 0.0),
        "protein_count": protein_count,
        "rounds_of": rounds_of,
        "rounds_phrase": parsed_beo.get("rounds_phrase", f"Rounds of {rounds_of}"),
        "requested_buffet_lines": (_chaf_state["buffet_count"] if _chaf_state["is_buffet"] else 0),
        "chafing_mode": _chaf_state["mode"],
        "chafing_is_overridden": _chaf_state["is_overridden"],
        "unpreset_reserved_tables": max(0, int(parsed_beo.get("unpreset_reserved_tables", 0) or 0)),
        "comp_performer_meals": max(0, int(parsed_beo.get("comp_performer_meals", 0) or 0)),
        "preset_alternating_desserts": bool(parsed_beo.get("preset_alternating_desserts", False)),
        "event_duration_hours": dur_hrs,
        "matched_dishes": matched_dishes,
        "matched_food_dishes": matched_food_dishes,
        "matched_bev_dishes": matched_bev_dishes,
        "unmapped_dishes": unmapped_lines,
        "unmapped_drinks": still_unmapped_drinks,
        "food_menu_coverage_pct": food_cov_pct,
        "menu_coverage_pct": all_cov_pct,
        "is_food_fully_mapped": bool(not is_no_food and tab3_style != "Banquet Beverage / Bar" and len(unmapped_lines) == 0 and len(matched_food_dishes) > 0),
        "split_entree_counts": parsed_beo.get("split_entree_counts", []),
    }


def calculate_banquet_chafer_fuel_and_ose(
    db_data: Dict[str, Any],
    chosen_recipes: List[Dict[str, Any]],
    guaranteed_guests: int,
    service_style: str,
    service_hold_hours: float = 2.0,
    buffet_lines_override: Optional[int] = None,
    chafer_count_override: Optional[int] = None,
    include_rented_linen: bool = False,
    rounds_of: int = 10,
    unpreset_reserved_tables: int = 0,
    include_banquet_napkins: bool = False,  # Legacy kwarg preserved as no-op alias for backwards test safety if needed
) -> Dict[str, Any]:
    """
    v8.5 Culinary-Smart Banquet Chafer Sterno Burn, Sales Multi-Buffet Waste Prover & Rented Linen Engine:
      1) ONLY factors chafing fuel on `Banquet BEO Buffet`, `Banquet Carving / Action Station`, and
         `Banquet Reception / Hors d'Oeuvres` — AND ONLY when `is_hot_chafer_dish()` finds >= 1 hot dish!
         - `Banquet Plated` ➔ 0 chafers / $0.00 fuel (plated from kitchen hot boxes).
         - Cold Deli Buffet / Continental Breakfast ➔ 0 chafers / $0.00 fuel!
      2) Sales Multi-Buffet Fuel Waste Prover:
         - Chef can set `buffet_lines_override` (1, 2, 3, 4... buffets) right next to `service_hold_hours`.
         - Computes exact 1-Buffet baseline vs. N-Buffet setup (`extra_waste_chafers`, `extra_waste_cans`, `extra_waste_dollars`)
           so Chef can show Sales on a 175-cover BEO why opening a 2nd or 3rd buffet wastes Sterno!
      3) NEVER draws from Restaurant To-Go Paper Napkins (`SYS-NF-906`)!
         - Banquets use **Rented Real Linen** (`linen_napkin_rental_cost` & `linen_tablecloth_rental_cost` under `GL 7320-04`),
           excluded from Purveyor Food/Paper POs and ready for Tuesday's linen vendor rental quote!
    """
    s = db_data.get("settings", {})
    q_cfg = s.get("q_factor_config", DEFAULT_Q_FACTOR_CONFIG)
    gl_cfg = s.get("birchstreet_gl_table") or s.get("birchstreet_gl_map")
    gtd = max(1, int(guaranteed_guests or 1))

    hot_dish_names: List[str] = []
    cold_skipped_dishes: List[str] = []
    for r in chosen_recipes:
        is_hot, why = is_hot_chafer_dish(db_data, r)
        if is_hot:
            hot_dish_names.append(r.get("name", "Hot Dish"))
        else:
            cold_skipped_dishes.append(f"{r.get('name', 'Item')} ({why})")

    style_eligible = service_style in CHAFER_ELIGIBLE_SERVICE_TYPES
    has_hot_food = len(hot_dish_names) > 0
    fuel_eligible = bool(style_eligible and has_hot_food)

    if not style_eligible:
        zero_fuel_reason = (
            "Plated Service (Plated in kitchen from Hot Boxes — 0 Chafers / $0.00 Fuel)"
            if "Plated" in service_style
            else "Beverage / Bar Service (0 Chafers / $0.00 Fuel)"
        )
    elif not has_hot_food:
        zero_fuel_reason = "Cold Deli / Chilled Buffet Display (0 Hot Chafer Dishes — $0.00 Fuel)"
    else:
        zero_fuel_reason = ""

    # Standard efficient kitchen benchmark: 1 double-sided buffet line handles up to 175 guests smoothly!
    efficient_buffet_lines = max(1, math.ceil(gtd / 175.0)) if fuel_eligible else 0
    if fuel_eligible:
        active_buffet_lines = max(1, int(buffet_lines_override)) if buffet_lines_override is not None else efficient_buffet_lines
    else:
        active_buffet_lines = 0

    recommended_chafers = (len(hot_dish_names) * active_buffet_lines) if fuel_eligible else 0
    active_chafers = max(0, int(chafer_count_override)) if chafer_count_override is not None else recommended_chafers

    # Resolve Active Sterno SKU from Vault
    pref_sterno_sku = str(q_cfg.get("sterno_sku", "USF-NF-901")).strip()
    sterno_ing = get_ingredient_obj(db_data, sku=pref_sterno_sku)
    if not sterno_ing:
        sterno_ing = next(
            (i for i in db_data.get("ingredients", []) if i.get("canonical_family") == "Banquet Fuel & Sterno"),
            None,
        )

    cans_per_chafer = max(1, int(q_cfg.get("cans_per_chafer", 2) or 2))
    if sterno_ing:
        st_uc, st_case_units, _ = get_non_food_unit_cost(sterno_ing)
        st_case_units = max(1.0, float(st_case_units or 24.0))
        st_case_price = float(sterno_ing.get("price", 39.60) or 39.60)
        st_sku = str(sterno_ing.get("sku", "USF-NF-901"))
        st_name = sterno_ing.get("name", "STERNO, CHAFING FUEL 2-HOUR WICK CAN")
        st_vendor = sterno_ing.get("vendor", "US Foods")
        st_pack = sterno_ing.get("pack_size_str", "24/1 EA")
        st_bs_id = sterno_ing.get("birchstreet_id", "BS-7325-01")
        st_status = sterno_ing.get("sku_status", "✅ Active")
        _, st_gl_code, st_gl_bucket = resolve_birchstreet_gl(sterno_ing, gl_cfg)
        st_blob = f"{st_name} {sterno_ing.get('cut_spec', '')}".lower()
        can_burn_hrs = 6.0 if ("6-hour" in st_blob or "6 hr" in st_blob or "6 hour" in st_blob) else 2.0
    else:
        st_uc, st_case_units, st_case_price = 1.65, 24.0, 39.60
        st_sku, st_name, st_vendor, st_pack = "USF-NF-901", "STERNO, CHAFING FUEL 2-HOUR WICK CAN", "US Foods", "24/1 EA"
        st_bs_id, st_status = "BS-7325-01", "✅ Active"
        st_gl_code, st_gl_bucket = "7325-01", "OpEx - Banquet Fuel"
        can_burn_hrs = 2.0

    hold_hrs = max(0.5, float(service_hold_hours or 2.0))
    burn_cycles = max(1, math.ceil(hold_hrs / can_burn_hrs)) if active_chafers > 0 else 0
    total_sterno_cans = active_chafers * cans_per_chafer * burn_cycles
    sterno_event_cost = round(total_sterno_cans * st_uc, 2)
    sterno_po_cases = int(math.ceil(total_sterno_cans / st_case_units)) if total_sterno_cans > 0 else 0

    # Sales Multi-Buffet Fuel Waste Comparison (vs. 1-Buffet Baseline AND vs. Efficient-Line Benchmark!)
    single_line_chafers = len(hot_dish_names) if fuel_eligible else 0
    single_line_cans = single_line_chafers * cans_per_chafer * (max(1, math.ceil(hold_hrs / can_burn_hrs)) if single_line_chafers > 0 else 0)
    single_line_cost = round(single_line_cans * st_uc, 2)
    extra_vs_1_chafers = max(0, active_chafers - single_line_chafers)
    extra_vs_1_cans = max(0, total_sterno_cans - single_line_cans)
    extra_vs_1_dollars = round(max(0.0, sterno_event_cost - single_line_cost), 2)

    ose_lines: List[Dict[str, Any]] = []
    po_ose_lines: List[Dict[str, Any]] = []

    if total_sterno_cans > 0:
        sterno_row = {
            "OS&E Item": f"🔥 {st_name}",
            "SKU": st_sku,
            "BirchStreet ID": st_bs_id,
            "Purveyor": st_vendor,
            "Family": "Banquet Fuel & Sterno",
            "BirchStreet GL": st_gl_code,
            "P&L Bucket": st_gl_bucket,
            "Pack/Size": st_pack,
            "Event Usage": total_sterno_cans,
            "Usage Unit": "cans",
            "Unit Cost ($)": round(st_uc, 4),
            "Event OS&E ($)": sterno_event_cost,
            "Order Cases": float(sterno_po_cases),
            "Case Price ($)": round(st_case_price, 2),
            "Est. PO ($)": round(sterno_po_cases * st_case_price, 2),
            "Status": st_status,
            "Basis": f"{active_buffet_lines} setup(s) • {active_chafers} chafer(s) × {cans_per_chafer} cans × {burn_cycles} cycle(s) ({hold_hrs:g}h / {can_burn_hrs:g}h can)",
        }
        ose_lines.append(sterno_row)
        po_ose_lines.append(sterno_row)

    # Real Rented Banquet Linen (NEVER pulls from Restaurant To-Go Paper Napkins SYS-NF-906; excluded from Purveyor Food/Paper PO!)
    nap_rental_rate = max(0.0, float(q_cfg.get("linen_napkin_rental_cost", 0.0) or 0.0))
    cloth_rental_rate = max(0.0, float(q_cfg.get("linen_tablecloth_rental_cost", 0.0) or 0.0))
    gl_rows = normalize_birchstreet_gl_table(gl_cfg)
    linen_gl_row = next((r for r in gl_rows if r.get("system_anchor") == "Banquet Linen Rental" or r.get("gl_id") == "nf_linen"), None)
    linen_gl_code = linen_gl_row["gl_code"] if linen_gl_row else str(q_cfg.get("linen_gl_code", "7320-04"))
    linen_gl_bucket = linen_gl_row["account_type"] if linen_gl_row else "OpEx - Banquet Paper"

    p_counts = calculate_plated_preset_counts(gtd, rounds_of=max(2, int(rounds_of or 10)), unpreset_reserved_tables=unpreset_reserved_tables)
    guest_tables = max(1, int(p_counts["total_guest_tables"] or math.ceil(gtd / 10.0)))
    rented_napkin_qty = int(p_counts["preset_salad_dessert_qty"]) if service_style == "Banquet Plated" else int(math.ceil(gtd * 1.05))
    station_cloths = (active_buffet_lines * 2) if active_buffet_lines > 0 else (1 if service_style != "Banquet Plated" else 0)
    rented_cloth_qty = guest_tables + station_cloths

    linen_event_cost = 0.0
    if include_rented_linen and service_style != "Banquet Beverage / Bar":
        nap_tot = round(rented_napkin_qty * nap_rental_rate, 2)
        cloth_tot = round(rented_cloth_qty * cloth_rental_rate, 2)
        linen_event_cost = round(nap_tot + cloth_tot, 2)
        rate_status = "✅ Active Rental Quote" if (nap_rental_rate > 0 or cloth_rental_rate > 0) else "⏳ TBD (Enter Tuesday Linen Quote in Tab 6)"
        ose_lines.append({
            "OS&E Item": "🧺 Rented Banquet Linen Napkins (Real Linen — Outside To-Go Paper)",
            "SKU": "LINEN-RENT-NAP",
            "BirchStreet ID": "RENTAL-VENDOR",
            "Purveyor": "Linen Rental Vendor",
            "Family": "Banquet Linen Rental",
            "BirchStreet GL": linen_gl_code,
            "P&L Bucket": linen_gl_bucket,
            "Pack/Size": "Per Rented Napkin",
            "Event Usage": rented_napkin_qty,
            "Usage Unit": "linen napkins",
            "Unit Cost ($)": round(nap_rental_rate, 4),
            "Event OS&E ($)": nap_tot,
            "Order Cases": 0.0,
            "Case Price ($)": 0.0,
            "Est. PO ($)": 0.0,
            "Status": rate_status,
            "Basis": f"{rented_napkin_qty} dressed seats/guests (Rented Linen — 0 Restaurant Paper Napkins drawn)",
        })
        ose_lines.append({
            "OS&E Item": "🧺 Rented Banquet Tablecloths (Guest Rounds + Buffet/Station Drapes)",
            "SKU": "LINEN-RENT-CLTH",
            "BirchStreet ID": "RENTAL-VENDOR",
            "Purveyor": "Linen Rental Vendor",
            "Family": "Banquet Linen Rental",
            "BirchStreet GL": linen_gl_code,
            "P&L Bucket": linen_gl_bucket,
            "Pack/Size": "Per Rented Cloth",
            "Event Usage": rented_cloth_qty,
            "Usage Unit": "tablecloths",
            "Unit Cost ($)": round(cloth_rental_rate, 4),
            "Event OS&E ($)": cloth_tot,
            "Order Cases": 0.0,
            "Case Price ($)": 0.0,
            "Est. PO ($)": 0.0,
            "Status": rate_status,
            "Basis": f"{guest_tables} guest rounds + {station_cloths} buffet/station drape(s)",
        })

    total_ose_cost = round(sterno_event_cost + linen_event_cost, 2)
    return {
        "fuel_eligible": fuel_eligible,
        "style_eligible": style_eligible,
        "zero_fuel_reason": zero_fuel_reason,
        "is_buffet": service_style == "Banquet BEO Buffet",
        "hot_dish_count": len(hot_dish_names),
        "hot_dish_names": hot_dish_names,
        "cold_skipped_dishes": cold_skipped_dishes,
        "efficient_buffet_lines": efficient_buffet_lines,
        "buffet_lines": active_buffet_lines,
        "recommended_chafers": recommended_chafers,
        "active_chafers": active_chafers,
        "cans_per_chafer": cans_per_chafer,
        "can_burn_hours": can_burn_hrs,
        "service_hold_hours": hold_hrs,
        "burn_cycles": burn_cycles,
        "total_sterno_cans": total_sterno_cans,
        "sterno_sku": st_sku,
        "sterno_name": st_name,
        "sterno_gl_code": st_gl_code,
        "sterno_unit_cost": round(st_uc, 4),
        "sterno_event_cost": sterno_event_cost,
        "sterno_po_cases": sterno_po_cases,
        "single_line_chafers": single_line_chafers,
        "single_line_cans": single_line_cans,
        "single_line_cost": single_line_cost,
        "extra_vs_1_chafers": extra_vs_1_chafers,
        "extra_vs_1_cans": extra_vs_1_cans,
        "extra_vs_1_dollars": extra_vs_1_dollars,
        "linen_applies": bool(include_rented_linen and service_style != "Banquet Beverage / Bar"),
        "linen_gl_code": linen_gl_code,
        "linen_napkin_rate": nap_rental_rate,
        "linen_tablecloth_rate": cloth_rental_rate,
        "rented_napkin_qty": rented_napkin_qty,
        "rented_cloth_qty": rented_cloth_qty,
        "linen_event_cost": linen_event_cost,
        "total_ose_event_cost": total_ose_cost,
        "ose_lines": ose_lines,
        "po_ose_lines": po_ose_lines,
    }


# ==============================================================================
# v8.6: WHOLE-PACKET CONSOLIDATED MASTER ORDER GUIDE & PRE-ROUNDING ROLLUP
#       (COMBINES 10–30+ BEOs INTO ONE GL-STAMPED PO WITH ZERO CASE-ROUNDING BLOAT)
# ==============================================================================

def _build_po_rows_from_raw_agg(
    db_data: Dict[str, Any],
    raw_agg_dict: Dict[str, float],
    extra_ose_lines: Optional[List[Dict[str, Any]]] = None,
    ing_beo_sources: Optional[Dict[str, List[str]]] = None,
    ing_beo_covers: Optional[Dict[str, int]] = None,
    default_covers: int = 0,
) -> Tuple[List[Dict[str, Any]], float, float, float]:
    """
    Pure model-layer BirchStreet Purveyor PO builder:
      - Converts aggregated raw ounces (`raw_agg_dict`) into exact purveyor order quantities (`CS`, `LB`, `EA`).
      - Appends purveyor-ordered OS&E cases (e.g., aggregated packet Sterno cases under `GL 7325-01`).
      - Stamps `Used In BEOs` when consolidating a multi-BEO packet!
    """
    rows: List[Dict[str, Any]] = []
    cogs_po = 0.0
    ose_po = 0.0

    for ing_name, needed_oz in raw_agg_dict.items():
        if needed_oz <= 0:
            continue
        ing = get_ingredient_obj(db_data, ing_name)
        if not ing:
            continue
        p_qty = float(ing.get("pack_qty", 1.0))
        p_unit = ing.get("pack_unit", "each")
        if (
            (p_qty == 1.0 and p_unit == "each")
            or p_unit in ["l", "ml"]
        ) and ing.get("pack_size_str") and str(ing.get("pack_size_str")).upper() not in ["1/EA", "1/EACH"]:
            _, pq, pu, expl = parse_usf_pack_size(ing["pack_size_str"])
            if expl != "1 each":
                p_qty, p_unit = pq, pu

        pack_oz = p_qty * UNIT_TO_OZ.get(p_unit, 1.0)
        needed_in_pack_unit = round(needed_oz / UNIT_TO_OZ.get(p_unit, 1.0), 2)

        if ing.get("pricing_mode") == "Per LB":
            order_qty = round(math.ceil((needed_oz / 16.0) * 10.0) / 10.0, 1)
            order_uom = "LB"
        else:
            exact_packs = needed_oz / pack_oz if pack_oz > 0 else 1.0
            order_qty = float(max(1, math.ceil(exact_packs)))
            order_uom = "CS" if ing.get("pricing_mode") == "Per Case" else "EA"

        line_cost = round(order_qty * float(ing.get("price", 0.0)), 2)
        cogs_po += line_cost
        canon_ing_nm = ing.get("name", ing_name)
        cov_cnt = (
            int(ing_beo_covers.get(canon_ing_nm, ing_beo_covers.get(ing_name, default_covers)))
            if ing_beo_covers is not None
            else int(default_covers)
        )
        row_d: Dict[str, Any] = {
            "P&L Bucket": ing.get("gl_account_type", "COGS - Food"),
            "BirchStreet GL": ing.get("gl_code", "7100-01"),
            "BirchStreet ID": ing.get("birchstreet_id", "BS-PENDING"),
            "Vendor SKU": ing.get("sku", ""),
            "Purveyor": ing.get("vendor", ""),
            "Family": ing.get("canonical_family", ""),
            "Ingredient Name": canon_ing_nm,
            "Pack/Size": ing.get("pack_size_str", ""),
            "Raw Needed": needed_in_pack_unit,
            "Raw Unit": p_unit,
            "Order Qty": order_qty,
            "Covers": cov_cnt,
            "UOM": order_uom,
            "Price ($)": round(float(ing.get("price", 0.0)), 2),
            "Est. PO ($)": line_cost,
            "Status": ing.get("sku_status", "✅ Active"),
        }
        if ing_beo_sources is not None:
            srcs = ing_beo_sources.get(ing.get("name", ing_name), [])
            row_d["BEO Count"] = len(srcs)
            row_d["Used In BEOs"] = ", ".join(srcs[:6]) + (f" (+{len(srcs) - 6})" if len(srcs) > 6 else "")
        rows.append(row_d)

    for ose in (extra_ose_lines or []):
        ord_cs = float(ose.get("Order Cases", 0.0) or 0.0)
        if ord_cs <= 0:
            continue
        l_po = round(float(ose.get("Est. PO ($)", 0.0) or 0.0), 2)
        ose_po += l_po
        ose_row: Dict[str, Any] = {
            "P&L Bucket": ose.get("P&L Bucket", "OpEx - Banquet Fuel"),
            "BirchStreet GL": ose.get("BirchStreet GL", "7325-01"),
            "BirchStreet ID": ose.get("BirchStreet ID", "BS-7325-01"),
            "Vendor SKU": ose.get("SKU", ""),
            "Purveyor": ose.get("Purveyor", "US Foods"),
            "Family": ose.get("Family", "Banquet Fuel & Sterno"),
            "Ingredient Name": ose.get("OS&E Item", ""),
            "Pack/Size": ose.get("Pack/Size", ""),
            "Raw Needed": float(ose.get("Event Usage", 0)),
            "Raw Unit": ose.get("Usage Unit", "cans"),
            "Order Qty": ord_cs,
            "Covers": int(ose.get("Covers", ose.get("Covers #", default_covers)) or 0),
            "UOM": "CS",
            "Price ($)": float(ose.get("Case Price ($)", 0.0)),
            "Est. PO ($)": l_po,
            "Status": ose.get("Status", "✅ Active"),
        }
        if ing_beo_sources is not None:
            ose_srcs = ose.get("Used In BEOs List", [])
            ose_row["BEO Count"] = len(ose_srcs)
            ose_row["Used In BEOs"] = ", ".join(ose_srcs[:6]) + (f" (+{len(ose_srcs) - 6})" if len(ose_srcs) > 6 else "")
        rows.append(ose_row)

    # Sort cleanly by Purveyor -> BirchStreet GL -> Ingredient Name so purchasing managers can order straight down the sheet!
    rows.sort(key=lambda r: (str(r.get("Purveyor", "")), str(r.get("BirchStreet GL", "")), str(r.get("Ingredient Name", ""))))
    return rows, round(cogs_po + ose_po, 2), round(cogs_po, 2), round(ose_po, 2)


def evaluate_single_beo_cogs_and_coverage(
    db_data: Dict[str, Any],
    chosen_recs: List[Dict[str, Any]],
    guaranteed_guests: int,
    price_per_person: float,
    service_style: str,
    protein_count: int = 1,
    rounds_of: int = 10,
    unpreset_reserved_tables: int = 0,
    comp_performer_meals: int = 0,
    preset_alternating_desserts: bool = False,
    split_entree_counts: Optional[List[Dict[str, Any]]] = None,
    projected_bev_revenue: float = 0.0,
    unmapped_food_lines: Optional[List[str]] = None,
    unmapped_drink_lines: Optional[List[str]] = None,
    is_no_food_beo: bool = False,
    active_buffet_lines: int = 1,
    fuel_eligible: bool = False,
    apply_fryer_oil: Optional[bool] = None,
) -> Dict[str, Any]:
    """
    v8.7 Unified Single-BEO Culinary (`GL 7100`) vs. Bar (`GL 7110`) Cost & Menu Coverage Engine:
      - Strictly separates Culinary Food COGS (`GL 7100`) from Bar / Mixology COGS (`GL 7110`)
        so adding a specialty cocktail to a Buffet or Plated BEO NEVER inflates Culinary Food Cost %!
      - Excludes Bar Cocktails from the 5% Buffet Chafer Overage Buffer.
      - Computes exact Menu Mapping Coverage (`mapped_food_lines / total_food_lines`) and flags
        `is_food_fully_mapped` + `is_food_verified_complete` so partial BEOs (like 1/3 mapped @ 2.8%)
        are clearly badged as Partial rather than mistaken for true Verified Food Cost %.
    """
    s = db_data.get("settings", {})
    q_buffet_buf = float(s.get("default_buffet_buffer_pct", 5.0))
    dual_split_pct = float(s.get("dual_protein_split_pct", 75.0))
    triple_split_pct = float(s.get("triple_protein_split_pct", 60.0))
    fryer_on = bool(s.get("toggle_fryer_oil", True)) if apply_fryer_oil is None else bool(apply_fryer_oil)

    gtd = max(1, int(guaranteed_guests or 1))
    pkg_pp = max(0.0, float(price_per_person or 0.0))
    auto_split_pct = calculate_buffet_protein_split_pct(int(protein_count or 1), dual_split_pct, triple_split_pct)

    p_info = calculate_plated_preset_counts(
        gtd,
        rounds_of=int(rounds_of) if service_style == "Banquet Plated" else 1,
        unpreset_reserved_tables=int(unpreset_reserved_tables) if service_style == "Banquet Plated" else 0,
        comp_performer_meals=int(comp_performer_meals),
    )
    food_dessert_cnt = sum(
        1 for r in chosen_recs
        if not is_beverage_recipe(r) and r.get("category") in ["Desserts", "Desserts & Pastry"]
    )

    split_lookup: Dict[str, int] = {}
    for sp_e in (split_entree_counts or []):
        sp_low = str(sp_e.get("dish", "")).lower().strip()
        for r_o in chosen_recs:
            als = [str(a).lower().strip() for a in r_o.get("beo_aliases", [])]
            rb = r_o["name"].lower().split("(")[0].strip()
            if sp_low in als or any(a in sp_low for a in als) or (rb and (rb in sp_low or sp_low in rb)):
                split_lookup[r_o["name"]] = int(sp_e.get("count", 0))

    raw_agg: Dict[str, float] = {}
    per_dish_ing_agg: Dict[str, float] = {}
    beo_ing_covers: Dict[str, int] = {}
    course_rows: List[Dict[str, Any]] = []

    food_cogs = 0.0
    bev_cogs = 0.0
    matched_food_cnt = 0
    matched_bev_cnt = 0
    fallback_bev_menu_rev = 0.0
    flagged_food_dishes: List[str] = []
    flagged_bev_dishes: List[str] = []

    for r_obj in chosen_recs:
        d_name = r_obj["name"]
        cat = r_obj.get("category", "Entrees")
        is_bev = is_beverage_recipe(r_obj)
        is_hot_d, hot_why = is_hot_chafer_dish(db_data, r_obj)

        if d_name in split_lookup and split_lookup[d_name] > 0:
            target_port = float(split_lookup[d_name])
        elif is_bev:
            # Cocktails & Bar pours never take a 5% buffet chafer food overage buffer!
            target_port = float(gtd)
        elif service_style == "Banquet Plated" and cat in ["Salads", "Desserts", "Salads & Bowls", "Desserts & Pastry"]:
            base_preset_q = float(p_info["preset_salad_dessert_qty"])
            if cat in ["Desserts", "Desserts & Pastry"] and preset_alternating_desserts and food_dessert_cnt > 1:
                target_port = float(math.ceil(base_preset_q / food_dessert_cnt))
            else:
                target_port = base_preset_q
        elif service_style == "Banquet Plated":
            target_port = float(p_info["hot_entree_prep_qty"])
        elif service_style in CHAFER_ELIGIBLE_SERVICE_TYPES and cat in ["Entrees", "Proteins", "Mains & Entrees", "Carving & Buffet Stations"]:
            target_port = gtd * (auto_split_pct / 100.0) * (1.0 + q_buffet_buf / 100.0)
        else:
            target_port = gtd * (1.0 + (q_buffet_buf / 100.0 if service_style in CHAFER_ELIGIBLE_SERVICE_TYPES else 0.0))

        scale = target_port / max(1.0, float(r_obj.get("base_portions", 1)))
        dish_local_agg: Dict[str, float] = {}
        aggregate_raw_ingredients_for_birchstreet(db_data, r_obj.get("items", []), scale, True, dish_local_agg)

        d_cost = 0.0
        for it in r_obj.get("items", []):
            ep_q = float(it["qty"]) * scale
            oz = ep_q * UNIT_TO_OZ.get(it["unit"], 1.0)
            c_oz = (
                get_ingredient_cost_per_oz(db_data, it["name"], True, sku=it.get("sku", ""), prep_yield_pct=get_effective_line_prep_yield_pct(db_data, it))
                if it["type"] == "Ingredient"
                else get_sub_recipe_cost_per_oz(db_data, it["name"], True)
            )
            d_cost += oz * c_oz

        fry_b = get_recipe_fryer_oil_cost_and_oz(db_data, r_obj, scale_factor=scale, apply_fryer_toggle=(fryer_on and not is_bev))
        if fry_b["applies"]:
            d_cost += fry_b["cost_dollars"]
            dish_local_agg[fry_b["oil_name"]] = dish_local_agg.get(fry_b["oil_name"], 0.0) + fry_b["oil_oz"]

        dish_headcount = int(split_lookup[d_name]) if (d_name in split_lookup and split_lookup[d_name] > 0) else int(gtd)
        for ing_k, oz_v in dish_local_agg.items():
            raw_agg[ing_k] = raw_agg.get(ing_k, 0.0) + oz_v
            per_dish_ing_agg[ing_k] = per_dish_ing_agg.get(ing_k, 0.0) + oz_v
            if oz_v > 0:
                beo_ing_covers[ing_k] = min(int(gtd), beo_ing_covers.get(ing_k, 0) + dish_headcount)

        d_aud = audit_recipe_cost_completeness(db_data, r_obj)
        if is_bev:
            bev_cogs += d_cost
            matched_bev_cnt += 1
            fallback_bev_menu_rev += target_port * max(1.0, float(r_obj.get("current_menu_price", 12.0) or 12.0))
            if not d_aud["is_complete"]:
                flagged_bev_dishes.append(d_name)
        else:
            food_cogs += d_cost
            matched_food_cnt += 1
            if not d_aud["is_complete"]:
                flagged_food_dishes.append(d_name)

        chafer_col_lbl = (
            "🍸 Bar Pour Spec"
            if is_bev
            else (
                f"🔥 Hot Chafer ({active_buffet_lines}x)"
                if (fuel_eligible and is_hot_d)
                else ("🍽️ Kitchen Hot-Box" if (service_style == "Banquet Plated" and is_hot_d) else f"❄️ {hot_why}")
            )
        )
        course_rows.append({
            "Dish / Cocktail": f"{d_name} 🍟" if fry_b["applies"] else d_name,
            "GL Bucket": "🍸 Bar COGS (GL 7110)" if is_bev else "🍽️ Food COGS (GL 7100)",
            "Category": cat,
            "Service / Chafer Role": chafer_col_lbl,
            "Prep Portions": round(target_port, 1),
            "Spec Cost ($)": round(d_cost, 2),
            "Fryer Oil ($)": f"${fry_b['cost_dollars']:.2f} ({fry_b['oil_oz']:g} oz)" if fry_b["applies"] else "—",
            "SKU Cost Status": "✅ Complete" if d_aud["is_complete"] else f"⚠️ {d_aud['flagged_total']} Unpriced / Missing SKU(s)",
            "_raw_name": d_name,
            "_is_bev": is_bev,
            "_is_fried": fry_b["applies"],
            "_is_complete": d_aud["is_complete"],
            "_flagged_total": d_aud["flagged_total"],
        })

    is_bar_only_style = bool(is_no_food_beo or service_style == "Banquet Beverage / Bar")
    if is_bar_only_style:
        food_revenue = 0.0
        bev_revenue = round(float(projected_bev_revenue), 2) if float(projected_bev_revenue or 0.0) > 0 else round(gtd * pkg_pp, 2)
    else:
        food_revenue = round(gtd * pkg_pp, 2)
        if float(projected_bev_revenue or 0.0) > 0:
            bev_revenue = round(float(projected_bev_revenue), 2)
        elif matched_bev_cnt > 0:
            bev_revenue = round(fallback_bev_menu_rev, 2)
        else:
            bev_revenue = 0.0

    unm_food = list(unmapped_food_lines or [])
    unm_drink = list(unmapped_drink_lines or [])

    tot_food_lines = matched_food_cnt + len(unm_food)
    tot_bev_lines = matched_bev_cnt + len(unm_drink)
    tot_menu_lines = tot_food_lines + tot_bev_lines
    tot_mapped_lines = matched_food_cnt + matched_bev_cnt

    food_cov_pct = (
        round((matched_food_cnt / tot_food_lines) * 100.0, 1)
        if tot_food_lines > 0
        else (100.0 if is_bar_only_style else 0.0)
    )
    menu_cov_pct = round((tot_mapped_lines / tot_menu_lines) * 100.0, 1) if tot_menu_lines > 0 else 100.0

    is_food_beo = not is_bar_only_style
    is_food_fully_mapped = bool(is_food_beo and len(unm_food) == 0 and matched_food_cnt > 0)
    is_food_verified_complete = bool(is_food_fully_mapped and len(flagged_food_dishes) == 0)

    is_bar_active = bool(bev_revenue > 0 or bev_cogs > 0 or len(unm_drink) > 0)
    is_bar_fully_mapped = bool(is_bar_active and len(unm_drink) == 0 and matched_bev_cnt > 0)

    food_cogs_r = round(food_cogs, 2)
    bev_cogs_r = round(bev_cogs, 2)
    total_cogs_r = round(food_cogs_r + bev_cogs_r, 2)

    food_fc_pct = round((food_cogs_r / food_revenue) * 100.0, 1) if food_revenue > 0 else 0.0
    bev_pour_pct = round((bev_cogs_r / bev_revenue) * 100.0, 1) if bev_revenue > 0 else 0.0

    combined_fb_rev = round(food_revenue + bev_revenue, 2)
    blended_fb_pct = round((total_cogs_r / combined_fb_rev) * 100.0, 1) if combined_fb_rev > 0 else 0.0

    if is_bar_only_style:
        cov_badge = (
            f"✅ {matched_bev_cnt}/{tot_bev_lines} Bar Mapped"
            if is_bar_fully_mapped
            else f"🍸 Bar ({matched_bev_cnt}/{max(1, tot_bev_lines)} Mapped)" if tot_bev_lines > 0 else "🍸 Open Bar Tier"
        )
    elif is_food_fully_mapped:
        cov_badge = f"✅ {matched_food_cnt}/{tot_food_lines} (100%)" + (" • ⚠️ $0 SKU" if flagged_food_dishes else "")
    else:
        cov_badge = f"⚠️ {matched_food_cnt}/{tot_food_lines} ({food_cov_pct:.0f}%)"

    return {
        "raw_agg": raw_agg,
        "ing_covers": beo_ing_covers,
        "course_rows": course_rows,
        "is_food_beo": is_food_beo,
        "is_bar_only_style": is_bar_only_style,
        "is_bar_active": is_bar_active,
        "food_revenue": food_revenue,
        "bev_revenue": bev_revenue,
        "combined_fb_revenue": combined_fb_rev,
        "food_cogs": food_cogs_r,
        "bev_cogs": bev_cogs_r,
        "total_food_bev_cogs": total_cogs_r,
        "food_fc_pct": food_fc_pct,
        "bev_pour_pct": bev_pour_pct,
        "blended_fb_pct": blended_fb_pct,
        "matched_food_count": matched_food_cnt,
        "unmapped_food_count": len(unm_food),
        "total_food_lines": tot_food_lines,
        "food_coverage_pct": food_cov_pct,
        "matched_bev_count": matched_bev_cnt,
        "unmapped_bev_count": len(unm_drink),
        "total_bev_lines": tot_bev_lines,
        "total_mapped_lines": tot_mapped_lines,
        "total_menu_lines": tot_menu_lines,
        "menu_coverage_pct": menu_cov_pct,
        "coverage_badge": cov_badge,
        "is_food_fully_mapped": is_food_fully_mapped,
        "is_food_verified_complete": is_food_verified_complete,
        "is_bar_fully_mapped": is_bar_fully_mapped,
        "flagged_food_dishes": flagged_food_dishes,
        "flagged_bev_dishes": flagged_bev_dishes,
    }


def build_consolidated_packet_order_guide(
    db_data: Dict[str, Any],
    parsed_beos: List[Dict[str, Any]],
    include_sterno_on_po: bool = True,
    include_rented_linen: bool = False,
    apply_fryer_oil: Optional[bool] = None,
    include_bc_staples: bool = False,
) -> Dict[str, Any]:
    """
    Whole-Packet Multi-BEO Master Order Guide, Menu-Coverage Gate & GL 7100 / GL 7110 Split Engine (v8.7):
      1) Evaluates an entire 10–30+ BEO packet in one pass (auto-skipping `[NO FOOD]` Storage/AV-only holds
         while keeping Culinary BEOs AND Hosted/Cash Bar-Only BEOs).
      2) **Menu Mapping Coverage Gate & Verified Food Cost % (`GL 7100`):**
         - Tracks exact mapped vs. unmapped culinary lines across every BEO.
         - Computes **`verified_food_fc_pct`** strictly across 100%-mapped Culinary BEOs (`unmapped_food_count == 0`
           and `matched_food_count > 0`) so unmapped Galas/Breakfasts never dilute Packet Food Cost % down to ~3%!
         - Also reports `raw_packet_food_fc_pct` with an explicit dilution warning whenever unmapped lines exist.
      3) **Pure Culinary Food Cost % (`GL 7100`) vs. Bar Pour Cost % (`GL 7110`) Split:**
         - Routes Cocktail/Wine/Beer specs strictly to `GL 7110` (`total_bev_cogs ÷ total_bev_revenue`) so Hosted/Cash
           Bar cocktails on Combo BEOs NEVER inflate Culinary Food Cost % (`total_food_cogs ÷ total_food_revenue`)!
      4) **Anti-Over-Ordering Pre-Rounding Consolidation:**
         - Sums raw ounces & Sterno cans across ALL BEOs *before* rounding up to purveyor cases!
    """
    s = db_data.get("settings", {})
    fryer_on = bool(s.get("toggle_fryer_oil", True)) if apply_fryer_oil is None else bool(apply_fryer_oil)
    rec_by_name = {r["name"]: r for r in db_data.get("plated_recipes", [])}

    master_raw_agg: Dict[str, float] = {}
    ing_beo_sources: Dict[str, List[str]] = {}
    ing_beo_covers: Dict[str, int] = {}
    dish_prep_rollup: Dict[str, Dict[str, Any]] = {}
    unmapped_phrase_beos: Dict[str, List[str]] = {}

    beo_rollup_rows: List[Dict[str, Any]] = []
    skipped_beo_nums: List[str] = []

    tot_covers = 0
    tot_food_beos = 0
    fully_mapped_food_beos = 0
    verified_clean_food_beos = 0
    active_bar_beos = 0
    mapped_bar_beos = 0

    pkt_mapped_food_lines = 0
    pkt_unmapped_food_lines = 0
    pkt_mapped_bev_lines = 0
    pkt_unmapped_bev_lines = 0

    tot_food_rev = 0.0
    tot_food_cogs = 0.0
    verified_food_rev = 0.0
    verified_food_cogs = 0.0

    tot_bev_rev = 0.0
    tot_bev_cogs = 0.0
    costed_bev_rev = 0.0
    verified_bev_rev = 0.0
    verified_bev_cogs = 0.0

    tot_legacy_contract_rev = 0.0

    tot_sterno_cans = 0
    tot_sterno_cost = 0.0
    tot_active_chafers = 0
    tot_sterno_covers = 0
    sterno_beo_sources: List[str] = []
    sterno_meta_ref: Optional[Dict[str, Any]] = None

    tot_rented_napkins = 0
    tot_rented_cloths = 0
    tot_linen_cost = 0.0
    linen_gl_ref = "7320-04"
    linen_nap_rate_ref = 0.0
    linen_cloth_rate_ref = 0.0
    linen_beo_sources: List[str] = []

    separate_beos_po_sum = 0.0
    flagged_incomplete_dishes: List[str] = []
    flagged_incomplete_food_dishes: List[str] = []
    flagged_incomplete_bev_dishes: List[str] = []

    for p_beo in parsed_beos:
        beo_tag = f"#{p_beo.get('beo_number', 'UNK')}"
        bridge = build_tab3_payload_from_parsed_beo(db_data, p_beo)
        bsum_p = p_beo.get("beverage_summary", {})
        has_active_bar_beo = (
            str(bsum_p.get("bar_type", "None")) not in ("None", "Coffee/Non-Alc")
            and (bridge["matched_dishes"] or bridge["unmapped_drinks"] or float(bsum_p.get("projected_bev_revenue", 0.0) or 0.0) > 0)
        )

        # Skip pure No-Food / Storage / AV-Only Hold BEOs that have 0 food and 0 active Hosted/Cash bar
        if p_beo.get("is_no_food_beo") and not bridge["matched_dishes"] and not has_active_bar_beo:
            skipped_beo_nums.append(beo_tag)
            continue

        gtd = int(bridge["guaranteed_guests"])
        pkg_pp = float(bridge["price_per_person"])
        b_style = bridge["service_style"]

        for unm in (bridge["unmapped_dishes"] + bridge["unmapped_drinks"]):
            lst = unmapped_phrase_beos.setdefault(unm, [])
            if beo_tag not in lst:
                lst.append(beo_tag)

        chosen_recs = [rec_by_name[nm] for nm in bridge["matched_dishes"] if nm in rec_by_name]

        # Evaluate Deterministic SigmaTree™ Chafer Sterno (2 cans/chafer × # of Buffets — zero guest-count guessing!)
        req_bl = bridge.get("requested_buffet_lines")
        det_bl = max(1, int(req_bl)) if (b_style in CHAFER_ELIGIBLE_SERVICE_TYPES and (req_bl is None or int(req_bl) > 0)) else 1
        ose_b = calculate_banquet_chafer_fuel_and_ose(
            db_data,
            chosen_recs,
            guaranteed_guests=gtd,
            service_style=b_style,
            service_hold_hours=2.0,
            buffet_lines_override=det_bl,
            include_rented_linen=include_rented_linen,
            rounds_of=int(bridge["rounds_of"]),
            unpreset_reserved_tables=int(bridge["unpreset_reserved_tables"]),
        )
        if sterno_meta_ref is None:
            sterno_meta_ref = ose_b

        ev_eval = evaluate_single_beo_cogs_and_coverage(
            db_data,
            chosen_recs=chosen_recs,
            guaranteed_guests=gtd,
            price_per_person=pkg_pp,
            service_style=b_style,
            protein_count=int(bridge["protein_count"]),
            rounds_of=int(bridge["rounds_of"]),
            unpreset_reserved_tables=int(bridge["unpreset_reserved_tables"]),
            comp_performer_meals=int(bridge["comp_performer_meals"]),
            preset_alternating_desserts=bool(bridge.get("preset_alternating_desserts", False)),
            split_entree_counts=bridge.get("split_entree_counts", []),
            projected_bev_revenue=float(bridge.get("projected_bev_revenue", 0.0)),
            unmapped_food_lines=bridge["unmapped_dishes"],
            unmapped_drink_lines=bridge["unmapped_drinks"],
            is_no_food_beo=bool(p_beo.get("is_no_food_beo", False)),
            active_buffet_lines=int(ose_b["buffet_lines"]),
            fuel_eligible=bool(ose_b["fuel_eligible"]),
            apply_fryer_oil=fryer_on,
        )

        # Roll up raw ingredient ounces, live guaranteed/split headcount (`Covers #`), & BEO attributions
        for ing_nm_k, oz_v in ev_eval["raw_agg"].items():
            master_raw_agg[ing_nm_k] = master_raw_agg.get(ing_nm_k, 0.0) + oz_v
            src_list = ing_beo_sources.setdefault(ing_nm_k, [])
            if beo_tag not in src_list:
                src_list.append(beo_tag)
                ing_beo_covers[ing_nm_k] = ing_beo_covers.get(ing_nm_k, 0) + int(ev_eval["ing_covers"].get(ing_nm_k, gtd))

        # Roll up Combined Kitchen Prep Totals
        for cr in ev_eval["course_rows"]:
            d_raw = cr["_raw_name"]
            if not cr["_is_complete"] and d_raw not in flagged_incomplete_dishes:
                flagged_incomplete_dishes.append(d_raw)
            if not cr["_is_complete"]:
                target_fl = flagged_incomplete_bev_dishes if cr["_is_bev"] else flagged_incomplete_food_dishes
                if d_raw not in target_fl:
                    target_fl.append(d_raw)

            dp_entry = dish_prep_rollup.setdefault(d_raw, {
                "Dish / Cocktail": cr["Dish / Cocktail"],
                "GL Bucket": cr["GL Bucket"],
                "Division": "Beverage" if cr["_is_bev"] else "Food",
                "Category": cr["Category"],
                "Events Serving": 0,
                "BEO List": [],
                "Total Prep Portions": 0.0,
                "Combined Spec Cost ($)": 0.0,
                "SKU Status": "✅ Complete" if cr["_is_complete"] else f"⚠️ {cr['_flagged_total']} $0 SKU(s)",
            })
            if beo_tag not in dp_entry["BEO List"]:
                dp_entry["BEO List"].append(beo_tag)
                dp_entry["Events Serving"] = len(dp_entry["BEO List"])
            dp_entry["Total Prep Portions"] = round(dp_entry["Total Prep Portions"] + float(cr["Prep Portions"]), 1)
            dp_entry["Combined Spec Cost ($)"] = round(dp_entry["Combined Spec Cost ($)"] + float(cr["Spec Cost ($)"]), 2)

        if ose_b["total_sterno_cans"] > 0:
            tot_sterno_cans += int(ose_b["total_sterno_cans"])
            tot_sterno_cost = round(tot_sterno_cost + float(ose_b["sterno_event_cost"]), 2)
            tot_active_chafers += int(ose_b["active_chafers"])
            tot_sterno_covers += int(gtd)
            sterno_beo_sources.append(beo_tag)

        if ose_b["linen_applies"]:
            tot_rented_napkins += int(ose_b["rented_napkin_qty"])
            tot_rented_cloths += int(ose_b["rented_cloth_qty"])
            tot_linen_cost = round(tot_linen_cost + float(ose_b["linen_event_cost"]), 2)
            linen_gl_ref = ose_b["linen_gl_code"]
            linen_nap_rate_ref = ose_b["linen_napkin_rate"]
            linen_cloth_rate_ref = ose_b["linen_tablecloth_rate"]
            linen_beo_sources.append(beo_tag)

        # Standalone BEO PO sum for Anti-Over-Ordering Case-Rounding Savings comparison
        _, single_beo_po_tot, _, _ = _build_po_rows_from_raw_agg(
            db_data,
            ev_eval["raw_agg"],
            extra_ose_lines=ose_b["po_ose_lines"] if include_sterno_on_po else None,
        )
        separate_beos_po_sum = round(separate_beos_po_sum + single_beo_po_tot, 2)

        # Accumulate Food (GL 7100) vs. Bar (GL 7110) Totals & Coverage Gates
        if ev_eval["is_food_beo"]:
            tot_covers += gtd
            tot_food_beos += 1
            pkt_mapped_food_lines += ev_eval["matched_food_count"]
            pkt_unmapped_food_lines += ev_eval["unmapped_food_count"]
            tot_food_rev = round(tot_food_rev + ev_eval["food_revenue"], 2)
            tot_food_cogs = round(tot_food_cogs + ev_eval["food_cogs"], 2)
            if ev_eval["is_food_fully_mapped"]:
                fully_mapped_food_beos += 1
                verified_food_rev = round(verified_food_rev + ev_eval["food_revenue"], 2)
                verified_food_cogs = round(verified_food_cogs + ev_eval["food_cogs"], 2)
                if ev_eval["is_food_verified_complete"]:
                    verified_clean_food_beos += 1

        if ev_eval["is_bar_active"]:
            active_bar_beos += 1
            pkt_mapped_bev_lines += ev_eval["matched_bev_count"]
            pkt_unmapped_bev_lines += ev_eval["unmapped_bev_count"]
            tot_bev_rev = round(tot_bev_rev + ev_eval["bev_revenue"], 2)
            tot_bev_cogs = round(tot_bev_cogs + ev_eval["bev_cogs"], 2)
            if ev_eval["matched_bev_count"] > 0:
                costed_bev_rev = round(costed_bev_rev + ev_eval["bev_revenue"], 2)
            if ev_eval["is_bar_fully_mapped"]:
                mapped_bar_beos += 1
                verified_bev_rev = round(verified_bev_rev + ev_eval["bev_revenue"], 2)
                verified_bev_cogs = round(verified_bev_cogs + ev_eval["bev_cogs"], 2)

        b_primary_rev = ev_eval["food_revenue"] if ev_eval["is_food_beo"] else ev_eval["bev_revenue"]
        tot_legacy_contract_rev = round(tot_legacy_contract_rev + b_primary_rev, 2)

        beo_rollup_rows.append({
            "BEO #": beo_tag,
            "Date": bridge["short_date"],
            "Event": p_beo.get("event_name", "Banquet Event"),
            "Service Style": format_concise_event_type(b_style),
            "Seating / Lines": (
                bridge["rounds_phrase"]
                if b_style == "Banquet Plated"
                else (f"{ose_b['buffet_lines']} Setup(s)" if ose_b["fuel_eligible"] else "Cold / Bar")
            ),
            "Covers": 0 if p_beo.get("is_no_food_beo") else gtd,
            "Menu Coverage": ev_eval["coverage_badge"],
            "Matched Specs": len(chosen_recs),
            "Unmapped Lines": ev_eval["unmapped_food_count"] + ev_eval["unmapped_bev_count"],
            "Food Rev ($)": ev_eval["food_revenue"],
            "Food COGS ($)": ev_eval["food_cogs"],
            "Food Cost %": ev_eval["food_fc_pct"],
            "Proj. Bar Rev ($)": ev_eval["bev_revenue"],
            "Bar COGS ($)": ev_eval["bev_cogs"],
            "Bar Pour %": ev_eval["bev_pour_pct"],
            "Chafers": int(ose_b["active_chafers"]),
            "Sterno Cans": int(ose_b["total_sterno_cans"]),
            "Chafer Fuel ($)": round(float(ose_b["sterno_event_cost"]), 2),
        })

    # Build Consolidated Packet OS&E Lines (Pre-Rounding Sterno Cans across ALL BEOs -> Single Case Ceiling!)
    packet_ose_lines: List[Dict[str, Any]] = []
    packet_po_ose_lines: List[Dict[str, Any]] = []

    if tot_sterno_cans > 0 and sterno_meta_ref is not None:
        st_ing = get_ingredient_obj(db_data, sku=sterno_meta_ref["sterno_sku"])
        if st_ing:
            st_uc, st_case_units, _ = get_non_food_unit_cost(st_ing)
            st_case_units = max(1.0, float(st_case_units or 24.0))
            st_case_price = float(st_ing.get("price", 39.60) or 39.60)
            st_vendor = st_ing.get("vendor", "US Foods")
            st_pack = st_ing.get("pack_size_str", "24/1 EA")
            st_bs_id = st_ing.get("birchstreet_id", "BS-7325-01")
            st_status = st_ing.get("sku_status", "✅ Active")
            _, st_gl, st_bucket = resolve_birchstreet_gl(st_ing, s.get("birchstreet_gl_table") or s.get("birchstreet_gl_map"))
        else:
            st_uc, st_case_units, st_case_price = 1.65, 24.0, 39.60
            st_vendor, st_pack, st_bs_id, st_status = "US Foods", "24/1 EA", "BS-7325-01", "✅ Active"
            st_gl, st_bucket = "7325-01", "OpEx - Banquet Fuel"

        consolidated_sterno_cases = int(math.ceil(tot_sterno_cans / st_case_units))
        sterno_pkt_row = {
            "OS&E Item": f"🔥 {sterno_meta_ref['sterno_name']}",
            "SKU": sterno_meta_ref["sterno_sku"],
            "BirchStreet ID": st_bs_id,
            "Purveyor": st_vendor,
            "Family": "Banquet Fuel & Sterno",
            "BirchStreet GL": st_gl,
            "P&L Bucket": st_bucket,
            "Pack/Size": st_pack,
            "Event Usage": tot_sterno_cans,
            "Usage Unit": "cans",
            "Unit Cost ($)": round(st_uc, 4),
            "Event OS&E ($)": round(tot_sterno_cans * st_uc, 2),
            "Order Cases": float(consolidated_sterno_cases),
            "Covers": int(tot_sterno_covers),
            "Case Price ($)": round(st_case_price, 2),
            "Est. PO ($)": round(consolidated_sterno_cases * st_case_price, 2),
            "Status": st_status,
            "Used In BEOs List": sterno_beo_sources,
            "Basis": f"{len(sterno_beo_sources)} Hot Buffet/Station BEO(s) • {tot_active_chafers} total chafers • {tot_sterno_cans} cans",
        }
        packet_ose_lines.append(sterno_pkt_row)
        packet_po_ose_lines.append(sterno_pkt_row)
    else:
        consolidated_sterno_cases = 0

    if include_rented_linen and (tot_rented_napkins > 0 or tot_rented_cloths > 0):
        rate_stat = "✅ Active Rental Quote" if (linen_nap_rate_ref > 0 or linen_cloth_rate_ref > 0) else "⏳ TBD (Enter Tuesday Linen Quote in Tab 6)"
        packet_ose_lines.append({
            "OS&E Item": "🧺 Rented Banquet Linen Napkins (Packet Total — Outside To-Go Paper)",
            "SKU": "LINEN-RENT-NAP",
            "BirchStreet ID": "RENTAL-VENDOR",
            "Purveyor": "Linen Rental Vendor",
            "Family": "Banquet Linen Rental",
            "BirchStreet GL": linen_gl_ref,
            "P&L Bucket": "OpEx - Banquet Paper",
            "Pack/Size": "Per Rented Napkin",
            "Event Usage": tot_rented_napkins,
            "Usage Unit": "linen napkins",
            "Unit Cost ($)": round(linen_nap_rate_ref, 4),
            "Event OS&E ($)": round(tot_rented_napkins * linen_nap_rate_ref, 2),
            "Order Cases": 0.0,
            "Case Price ($)": 0.0,
            "Est. PO ($)": 0.0,
            "Status": rate_stat,
            "Used In BEOs List": linen_beo_sources,
            "Basis": f"Combined across {len(linen_beo_sources)} culinary BEO(s) (0 Restaurant Paper Napkins drawn)",
        })
        packet_ose_lines.append({
            "OS&E Item": "🧺 Rented Banquet Tablecloths (Packet Total — Rounds + Station Drapes)",
            "SKU": "LINEN-RENT-CLTH",
            "BirchStreet ID": "RENTAL-VENDOR",
            "Purveyor": "Linen Rental Vendor",
            "Family": "Banquet Linen Rental",
            "BirchStreet GL": linen_gl_ref,
            "P&L Bucket": "OpEx - Banquet Paper",
            "Pack/Size": "Per Rented Cloth",
            "Event Usage": tot_rented_cloths,
            "Usage Unit": "tablecloths",
            "Unit Cost ($)": round(linen_cloth_rate_ref, 4),
            "Event OS&E ($)": round(tot_rented_cloths * linen_cloth_rate_ref, 2),
            "Order Cases": 0.0,
            "Case Price ($)": 0.0,
            "Est. PO ($)": 0.0,
            "Status": rate_stat,
            "Used In BEOs List": linen_beo_sources,
            "Basis": f"Combined guest rounds + buffet/station drapes across {len(linen_beo_sources)} BEO(s)",
        })

    bc_staples_bundle = compute_banquet_catering_staples_matrix(db_data, parsed_beos, existing_po_ingredient_names=set(master_raw_agg.keys()))
    merged_extra_ose = list(packet_po_ose_lines) if include_sterno_on_po else []
    bc_staples_triggered_lines: List[Dict[str, Any]] = []
    if include_bc_staples:
        for st_ln in bc_staples_bundle["po_lines"]:
            if st_ln["SKU"] not in {x.get("SKU") for x in merged_extra_ose}:
                merged_extra_ose.append(st_ln)
                bc_staples_triggered_lines.append(st_ln)
    po_rows, po_tot, po_cogs_only, po_ose_only = _build_po_rows_from_raw_agg(
        db_data,
        master_raw_agg,
        extra_ose_lines=merged_extra_ose if merged_extra_ose else None,
        ing_beo_sources=ing_beo_sources,
        ing_beo_covers=ing_beo_covers,
    )

    dish_prep_rows = []
    for dp in sorted(dish_prep_rollup.values(), key=lambda x: (-x["Events Serving"], -x["Combined Spec Cost ($)"])):
        b_lst = dp.pop("BEO List")
        dp["Used In BEOs"] = ", ".join(b_lst[:6]) + (f" (+{len(b_lst) - 6})" if len(b_lst) > 6 else "")
        dish_prep_rows.append(dp)

    unmapped_summary = [
        {"phrase": ph, "beo_count": len(blst), "beos": blst}
        for ph, blst in sorted(unmapped_phrase_beos.items(), key=lambda kv: (-len(kv[1]), kv[0]))
    ]

    tot_food_bev_cogs = round(tot_food_cogs + tot_bev_cogs, 2)
    combined_fb_revenue = round(tot_food_rev + tot_bev_rev, 2)
    tot_ose_cost = round(tot_sterno_cost + tot_linen_cost, 2)
    combined_direct = round(tot_food_bev_cogs + tot_ose_cost, 2)

    raw_packet_food_fc_pct = round((tot_food_cogs / tot_food_rev) * 100.0, 1) if tot_food_rev > 0 else 0.0
    verified_food_fc_pct: Optional[float] = (
        round((verified_food_cogs / verified_food_rev) * 100.0, 1)
        if (fully_mapped_food_beos > 0 and verified_food_rev > 0)
        else None
    )

    packet_bev_pour_pct = round((tot_bev_cogs / tot_bev_rev) * 100.0, 1) if tot_bev_rev > 0 else 0.0
    costed_bev_pour_pct: Optional[float] = (
        round((tot_bev_cogs / costed_bev_rev) * 100.0, 1)
        if costed_bev_rev > 0
        else None
    )
    verified_bev_pour_pct: Optional[float] = (
        round((verified_bev_cogs / verified_bev_rev) * 100.0, 1)
        if (mapped_bar_beos > 0 and verified_bev_rev > 0)
        else None
    )

    pkt_tot_food_lines = pkt_mapped_food_lines + pkt_unmapped_food_lines
    pkt_tot_bev_lines = pkt_mapped_bev_lines + pkt_unmapped_bev_lines
    pkt_tot_mapped_lines = pkt_mapped_food_lines + pkt_mapped_bev_lines
    pkt_tot_menu_lines = pkt_tot_food_lines + pkt_tot_bev_lines

    pkt_food_cov_pct = round((pkt_mapped_food_lines / pkt_tot_food_lines) * 100.0, 1) if pkt_tot_food_lines > 0 else 100.0
    pkt_menu_cov_pct = round((pkt_tot_mapped_lines / pkt_tot_menu_lines) * 100.0, 1) if pkt_tot_menu_lines > 0 else 100.0
    is_packet_food_fully_mapped = bool(tot_food_beos > 0 and pkt_unmapped_food_lines == 0 and fully_mapped_food_beos == tot_food_beos)

    # Headline `packet_fc_pct` uses Verified Food Cost % when available (or Raw Food Cost % when 0 BEOs are 100% mapped yet) — NEVER polluted by Bar Liquor COGS!
    headline_fc_pct = verified_food_fc_pct if verified_food_fc_pct is not None else raw_packet_food_fc_pct
    rounding_savings = round(max(0.0, separate_beos_po_sum - po_tot), 2)

    vendor_subtotals: Dict[str, float] = {}
    for prw in po_rows:
        vn = str(prw.get("Purveyor", "Other"))
        vendor_subtotals[vn] = round(vendor_subtotals.get(vn, 0.0) + float(prw.get("Est. PO ($)", 0.0)), 2)

    return {
        "active_beo_count": len(beo_rollup_rows),
        "skipped_beo_nums": skipped_beo_nums,
        "total_covers": tot_covers,
        # Pure Culinary Food (GL 7100) vs. Bar (GL 7110) Split
        "total_food_beo_count": tot_food_beos,
        "fully_mapped_food_beo_count": fully_mapped_food_beos,
        "partially_or_unmapped_food_beo_count": max(0, tot_food_beos - fully_mapped_food_beos),
        "verified_clean_food_beo_count": verified_clean_food_beos,
        "is_packet_food_fully_mapped": is_packet_food_fully_mapped,
        "total_food_revenue": tot_food_rev,
        "total_food_cogs": tot_food_cogs,
        "raw_packet_food_fc_pct": raw_packet_food_fc_pct,
        "verified_food_revenue": verified_food_rev,
        "verified_food_cogs": verified_food_cogs,
        "verified_food_fc_pct": verified_food_fc_pct,
        "active_bar_beo_count": active_bar_beos,
        "mapped_bar_beo_count": mapped_bar_beos,
        "total_bev_revenue": tot_bev_rev,
        "costed_bev_revenue": costed_bev_rev,
        "verified_bev_revenue": verified_bev_rev,
        "total_bev_cogs": tot_bev_cogs,
        "verified_bev_cogs": verified_bev_cogs,
        "packet_bev_pour_pct": packet_bev_pour_pct,
        "costed_bev_pour_pct": costed_bev_pour_pct,
        "verified_bev_pour_pct": verified_bev_pour_pct,
        # Menu Line Coverage Totals
        "packet_mapped_food_lines": pkt_mapped_food_lines,
        "packet_unmapped_food_lines": pkt_unmapped_food_lines,
        "packet_total_food_lines": pkt_tot_food_lines,
        "packet_food_coverage_pct": pkt_food_cov_pct,
        "packet_mapped_bev_lines": pkt_mapped_bev_lines,
        "packet_unmapped_bev_lines": pkt_unmapped_bev_lines,
        "packet_total_bev_lines": pkt_tot_bev_lines,
        "packet_total_mapped_lines": pkt_tot_mapped_lines,
        "packet_total_menu_lines": pkt_tot_menu_lines,
        "packet_menu_coverage_pct": pkt_menu_cov_pct,
        # Combined & Backwards-Compatible Fields
        "combined_fb_revenue": combined_fb_revenue,
        "total_revenue": tot_legacy_contract_rev,
        "total_food_bev_cogs": tot_food_bev_cogs,
        "packet_fc_pct": headline_fc_pct,
        "total_active_chafers": tot_active_chafers,
        "total_sterno_cans": tot_sterno_cans,
        "consolidated_sterno_cases": consolidated_sterno_cases,
        "total_sterno_cost": tot_sterno_cost,
        "total_linen_cost": tot_linen_cost,
        "total_ose_cost": tot_ose_cost,
        "combined_direct_cost": combined_direct,
        "net_contribution": round(combined_fb_revenue - combined_direct, 2),
        "po_total": po_tot,
        "po_cogs_only": po_cogs_only,
        "po_ose_only": po_ose_only,
        "separate_beos_po_sum": separate_beos_po_sum,
        "po_rounding_savings_dollars": rounding_savings,
        "vendor_subtotals": vendor_subtotals,
        "bc_staples_bundle": bc_staples_bundle,
        "purveyor_minimum_warnings": evaluate_po_purveyor_delivery_minimums(db_data, po_rows),
        "po_rows": po_rows,
        "beo_rollup_rows": beo_rollup_rows,
        "dish_prep_rows": dish_prep_rows,
        "ose_lines": packet_ose_lines,
        "bc_staples_lines": bc_staples_triggered_lines,
        "unmapped_summary": unmapped_summary,
        "flagged_incomplete_dishes": flagged_incomplete_dishes,
        "flagged_incomplete_food_dishes": flagged_incomplete_food_dishes,
        "flagged_incomplete_bev_dishes": flagged_incomplete_bev_dishes,
    }


# ==============================================================================
# v8.8: CHEF-FIRST ORDER GUIDES, PURVEYOR-SPLIT EXCEL TABS, ARCHIVE + HARD DELETE,
#       ROLLING 7-DAY BEO DELTA RADAR, PILOT ROI LEDGER & SALES SANDBOX KIT
# ==============================================================================

BRAND_THEME_PALETTES: Dict[str, Dict[str, str]] = {
    "dark_obsidian_copper": {
        "label": "🌙 Dark: Obsidian & Seared Copper",
        "bg_main": "#0F1115",
        "bg_surface": "#181B22",
        "bg_elevated": "#1F242D",
        "rail_surface": "#181B22",
        "rail_btn_bg": "#1F242D",
        "rail_btn_active_bg": "#B85D19",
        "rail_btn_text": "#F8FAFC",
        "rail_btn_active_text": "#FFFFFF",
        "input_table_bg": "#1F242D",
        "input_table_header_bg": "#181B22",
        "input_table_text": "#F8FAFC",
        "kpi_value_text": "#F8FAFC",
        "kpi_label_text": "#CBD5E1",
        "kpi_trim_color": "#B85D19",
        "kpi_pill_bg": "#245E3E",
        "kpi_pill_text": "#A7F3D0",
        "kpi_pill_good": "#A7F3D0",
        "kpi_pill_neutral": "#FDE047",
        "kpi_pill_bad": "#FF8A65",
        "border_subtle": "#2E3644",
        "accent_primary": "#B85D19",
        "accent_hover": "#9A4412",
        "accent_soft": "#2A1C14",
        "badge_bg": "#2A1C14",
        "badge_text": "#F5B98A",
        "text_main": "#F8FAFC",
        "text_muted": "#94A3B8",
        "status_pass": "#245E3E",
        "status_alert": "#FF8A65",
    },
    "light_alabaster_forest": {
        "label": "🌿 Light: Urban Pearl, Alabaster & Forest",
        "bg_main": "#E6E8E4",
        "bg_surface": "#FAFBF9",
        "bg_elevated": "#D4D7D3",
        "rail_surface": "#FAFBF9",
        "rail_btn_bg": "#C5C8C4",
        "rail_btn_active_bg": "#245E3E",
        "rail_btn_text": "#0F172A",
        "rail_btn_active_text": "#FAFBF9",
        "input_table_bg": "#C5C8C4",
        "input_table_header_bg": "#B6BAB5",
        "input_table_text": "#0F172A",
        "kpi_value_text": "#0F172A",
        "kpi_label_text": "#1E293B",
        "kpi_trim_color": "#245E3E",
        "kpi_pill_bg": "#245E3E",
        "kpi_pill_text": "#A7F3D0",
        "kpi_pill_good": "#A7F3D0",
        "kpi_pill_neutral": "#FDE047",
        "kpi_pill_bad": "#FF8A65",
        "border_subtle": "#9CA39E",
        "accent_primary": "#245E3E",
        "accent_hover": "#1B4B30",
        "accent_soft": "#DCECE1",
        "badge_bg": "#FAFBF9",
        "badge_text": "#1B4B30",
        "text_main": "#0F172A",
        "text_muted": "#334155",
        "status_pass": "#245E3E",
        "status_alert": "#FF8A65",
    },
}


def build_streamlit_config_toml(theme_key: str) -> str:
    """
    Generates `.streamlit/config.toml` matching the active theme so Streamlit's React ThemeProvider
    (including HTML5 `<canvas>` DataFrames/DataEditors and BaseWeb Selectboxes) renders Honda Urban Gray Pearl
    (`#C5C8C4`) + Black Font (`#0F172A`) in Light Mode and Obsidian (`#0F1115`) in Dark Mode,
    with `runOnSave = false` & `fileWatcherType = "none"` so theme flips NEVER trigger a manual Rerun hiccup!
    """
    server_hdr = (
        '[server]\n'
        'runOnSave = false\n'
        'fileWatcherType = "none"\n\n'
    )
    if theme_key == "light_alabaster_forest":
        return (
            server_hdr
            + '[theme]\n'
            'base = "light"\n'
            'primaryColor = "#245E3E"\n'
            'backgroundColor = "#C5C8C4"\n'
            'secondaryBackgroundColor = "#C5C8C4"\n'
            'textColor = "#0F172A"\n'
            'font = "sans serif"\n'
        )
    return (
        server_hdr
        + '[theme]\n'
        'base = "dark"\n'
        'primaryColor = "#B85D19"\n'
        'backgroundColor = "#0F1115"\n'
        'secondaryBackgroundColor = "#181B22"\n'
        'textColor = "#F8FAFC"\n'
        'font = "sans serif"\n'
    )


def sync_streamlit_theme_config(base_dir: str, theme_key: str) -> bool:
    """Writes `.streamlit/config.toml` ONLY when the theme file differs from `theme_key` (zero watcher loops!)."""
    cfg_dir = os.path.join(base_dir, ".streamlit")
    os.makedirs(cfg_dir, exist_ok=True)
    cfg_path = os.path.join(cfg_dir, "config.toml")
    desired = build_streamlit_config_toml(theme_key)
    current = ""
    if os.path.exists(cfg_path):
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                current = f.read()
        except Exception:
            current = ""
    if current.strip() != desired.strip():
        try:
            with open(cfg_path, "w", encoding="utf-8") as f:
                f.write(desired)
            return True
        except Exception:
            return False
    return False


def classify_kpi_pill_tone(
    label: str,
    value: Any,
    delta: Any = None,
    delta_color: str = "normal",
    chef_goal_pct: float = 25.0,
    corp_budget_pct: float = 28.0,
    bar_goal_pct: float = 20.0,
    bar_budget_pct: float = 24.0,
) -> str:
    """
    3-State KPI Pill Performance Grader (`"good"` = Mint Green, `"neutral"` = Lemon Yellow, `"bad"` = Copper/Rust Red):
      1) Food Cost % KPIs -> compares % against `chef_goal_pct` (Good <= Goal, Neutral <= Budget, Bad > Budget).
      2) Bar Pour Cost % KPIs -> compares % against `bar_goal_pct` (Good <= 20%, Neutral <= 24%, Bad > 24%).
      3) Menu Mapping Coverage % KPIs -> 100% = Good, 50-99% = Neutral, <50% or Pending Map = Bad.
      4) P&L Budget Cushion / Basis-Point Recovery / Supply Alerts / Unpriced SKU warnings -> dynamic 3-tier grading.
    """
    lbl_low = str(label or "").lower()
    val_str = str(value or "").strip()
    val_low = val_str.lower()
    dlt_str = "" if delta is None else str(delta).strip()
    dlt_low = dlt_str.lower()
    combined_low = f"{lbl_low} {val_low} {dlt_low}"

    # Immediate warning / unmapped / $0-SKU skew triggers
    if "pending map" in val_low or "unpriced" in dlt_low or "$0 sku" in dlt_low or "skewed" in dlt_low:
        return "bad"
    if "⚠️" in val_str and ("0/" in dlt_str or "pending" in val_low):
        return "bad"

    # Extract primary percentage from value (or inside parentheses like "$1.02 (9.3%)")
    m_val_pct = re.search(r"(-?\d+(?:\.\d+)?)\s*%", val_str)
    val_pct = float(m_val_pct.group(1)) if m_val_pct else None

    # 1. Menu Mapping Coverage %
    if "coverage" in lbl_low:
        if "✅" in val_str or (val_pct is not None and val_pct >= 99.9):
            return "good"
        if val_pct is not None and val_pct >= 50.0:
            return "neutral"
        return "bad"

    # 2. Bar / Mixology Pour Cost %
    if ("pour cost" in lbl_low or "bar pour" in lbl_low) and "%" in lbl_low:
        if "no bar" in val_low or "food only" in val_low or "open tier" in val_low:
            return "neutral"
        if "⚠️" in val_str or "⚠️" in dlt_str:
            return "bad" if (val_pct is not None and val_pct > bar_budget_pct) else "neutral"
        if val_pct is not None:
            if val_pct <= float(bar_goal_pct):
                return "good"
            if val_pct <= float(bar_budget_pct):
                return "neutral"
            return "bad"

    # 3. Culinary Food Cost % / Theoretical Cost % / Scaled Cost (%)
    if (
        ("food cost" in lbl_low and "%" in lbl_low)
        or ("fc %" in lbl_low)
        or ("theoretical cost %" in lbl_low)
        or ("scaled cost" in lbl_low and val_pct is not None)
    ):
        if "bar only" in val_low or "—" in val_str:
            return "neutral"
        if "⚠️" in dlt_str and ("partial" in dlt_low or "raw:" in dlt_low):
            return "neutral" if (val_pct is not None and val_pct <= float(corp_budget_pct)) else "bad"
        if val_pct is not None:
            if val_pct <= float(chef_goal_pct):
                return "good"
            if val_pct <= float(corp_budget_pct):
                return "neutral"
            return "bad"

    # 4. P&L Budget Cushion / Basis-Point & Net FC% Improvement
    if "cushion" in lbl_low or "recovered" in lbl_low or "improvement" in lbl_low:
        m_num = re.search(r"([+-]?\d[\d,]*(?:\.\d+)?)", val_str.replace("$", ""))
        if m_num:
            num_v = float(m_num.group(1).replace(",", ""))
            if val_str.startswith("-") or "-$" in val_str or num_v < 0:
                return "bad"
            if ("cushion" in lbl_low and num_v <= 500.0) or ("cushion" not in lbl_low and num_v <= 0.4):
                return "neutral"
            return "good"

    # 5. Supply / Missing / Unpriced Alerts (0 = Good, 1-2 = Neutral, 3+ = Bad)
    if any(k in lbl_low for k in ["supply / sub alerts", "missing skus", "unpriced / missing"]):
        m_int = re.search(r"(\d+)", val_str)
        if m_int:
            cnt_v = int(m_int.group(1))
            if cnt_v == 0:
                return "good"
            if cnt_v <= 2:
                return "neutral"
            return "bad"

    # 6. Delta-text driven cues
    if delta_color == "off":
        return "bad" if "⚠️" in dlt_str else "neutral"
    if any(g_tok in dlt_low for g_tok in ["saved $", "$0.00 fuel", "100% priced", "100% mapped", "quarantined", "excluded from food", "before banquet re-order", "salaried value", "moved to os&e"]):
        return "good"
    if "⚠️" in dlt_str:
        return "bad"
    if dlt_str.startswith("-") and delta_color == "normal" and "temp carve-out" not in dlt_low:
        return "bad"
    if dlt_str.startswith("+") and delta_color == "inverse":
        return "bad"

    return "neutral"

SANDBOX_TIER_PREVIEW_OPTIONS: List[str] = [
    "Tier 1: Banquet Core ($399/mo | $4,788/yr — Sub-$5K GM OpEx)",
    "Tier 2: Full F&B, Bar, Payroll & DOF Pro ($599/mo | $7,188/yr)",
    "Tier 3: Enterprise Portfolio & Sync ($749–$649/mo | Volume-Tiered)",
]

ENTERPRISE_PORTFOLIO_SUBTABS: List[str] = [
    "🔍 Avendra / GPO & Price Radar",
    "📡 Corporate Spec Books & Sync",
    "🏆 VPO Watchlist & 6AM Flash",
    "🎲 Monte Carlo & Menu Engineering",
    "🔄 5:00 AM Back-Office & POS Sync",
    "🛡️ Governance PINs & 1-Click Audit",
]

MAIN_NAVIGATION_MODULES: List[Dict[str, Any]] = [
    {"id": "exec_cmd", "label": "🍽️ Banquet Ops", "required_tier": 1, "subtitle": "The Event Horizon, SigmaLens™ BEOs, The Fireline & Waste Logger"},
    {"id": "order_guide", "label": "🛒 Purchasing", "required_tier": 1, "subtitle": "Master Order Guide, B&C Staples, 2-Tier GLs & Kitchen Telemetry"},
    {"id": "recipe_vault", "label": "🌳 SigmaTree™", "required_tier": 1, "subtitle": "The Recipe Book, Bare-Text Transcriber, Aliases & Outlets"},
    {"id": "smart_vault", "label": "🥫 The Pantry", "required_tier": 1, "subtitle": "4-Layer SKUs, GPO, Nutrition Labels, Yields & OS&E"},
    {"id": "invoice_scanner", "label": "🧾 Invoice Scanner", "required_tier": 1, "subtitle": "CSV/XLSX/PDF Drop, Paper Tickets, Expense Runs & Directory"},
    {"id": "banquet_bar_pro", "label": "🍸 Banquet Bar Pro ★", "required_tier": 2, "subtitle": "Mixology Book, Tip Pools, 7% Labor & SigmaPour™ ($599/mo)"},
    {"id": "enterprise_portfolio", "label": "🏢 Enterprise Portfolio ★", "required_tier": 3, "subtitle": "GPO Radar, Brand Books, VPO Flash, Monte Carlo & POS Sync"},
    {"id": "pilot_roi", "label": "🏆 Pilot ROI & Briefing", "required_tier": 1, "subtitle": "Verified Margin Ledger™, GM Scorecard & Executive FAQ"},
]

BANQUET_BAR_PRO_SUBTABS: List[str] = [
    "🍸 Mixology & Bar Book",
    "💵 Gratuity & Tip-Pool",
    "👔 Banquet Labor & Ratios",
    "📊 Banquet Consumption Tracker",
    "⚖️ Hosted vs. Cash Graph",
    "🧪 SigmaPour™ (Carboys & Cases)",
]


def is_feature_tier_unlocked(
    required_tier: int,
    is_sales_sandbox: bool = False,
    sandbox_tier_preview: str = "Tier 2: Full F&B, Bar, Payroll & DOF Pro ($599/mo | $7,188/yr)",
) -> bool:
    """
    Tier Gate Evaluator:
      - Live Property / Pilot Mode (`is_sales_sandbox == False`) ALWAYS runs 100% unlocked!
      - In `🎯 Sales & X-Ray Sandbox Mode`, evaluates the active `sandbox_tier_preview` (`Tier 1`, `Tier 2`, `Tier 3A`)
        so entire Tier-2 modules (like `🍸 Banquet Bar Pro ★`) lock cleanly when demonstrating Tier 1 on Zoom.
    """
    if not is_sales_sandbox:
        return True
    t_str = str(sandbox_tier_preview or "").strip()
    cur_lvl = 1 if t_str.startswith("Tier 1") else (2 if t_str.startswith("Tier 2") else 3)
    return cur_lvl >= int(required_tier)

LEGAL_FOOTER_FULL: str = "© 2026 Delta Analytics, LLC. All rights reserved. PlateSigma™ is a trademark of Delta Analytics, LLC."
LEGAL_FOOTER_SHORT: str = "© 2026 Delta Analytics, LLC | PlateSigma™"


def format_chef_first_order_guide_df(po_rows: List[Dict[str, Any]], include_purveyor_col: bool = True) -> Any:
    """
    Formats any Single-BEO or Consolidated Master Packet Order Guide into exact Chef-First column priority (v8.8.5):
      1. Item  2. SKU  3. Covers  4. Qty to Order  5. UOM  6. Pack/Size  (7. Purveyor)
      8. Raw Needed  9. Raw Unit  10. Price ($)  11. Est. PO ($)  12. Family  13. BirchStreet GL  14. P&L Bucket  15. Used In BEOs  16. Status
    """
    import pandas as pd

    if not po_rows:
        base_cols = ["Item", "SKU", "Covers", "Qty to Order", "UOM", "Pack/Size"]
        if include_purveyor_col:
            base_cols.append("Purveyor")
        base_cols.extend(["Raw Needed", "Raw Unit", "Price ($)", "Est. PO ($)", "Family", "BirchStreet GL", "P&L Bucket", "Status"])
        return pd.DataFrame(columns=base_cols)

    has_beo_cols = any("Used In BEOs" in r for r in po_rows)
    formatted: List[Dict[str, Any]] = []
    for r in po_rows:
        item_nm = r.get("Item") or r.get("Ingredient Name", "")
        sku_v = r.get("SKU") or r.get("Vendor SKU", "")
        qty_v = r.get("Qty to Order") if "Qty to Order" in r else r.get("Order Qty", 0.0)
        cov_raw = r.get("Covers", r.get("Covers #", 0))
        cov_v: Any = int(cov_raw) if isinstance(cov_raw, (int, float)) and not isinstance(cov_raw, bool) else cov_raw
        row_out: Dict[str, Any] = {
            "Item": item_nm,
            "SKU": sku_v,
            "Covers": cov_v,
            "Qty to Order": qty_v,
            "UOM": r.get("UOM", "CS"),
            "Pack/Size": r.get("Pack/Size", ""),
        }
        if include_purveyor_col:
            row_out["Purveyor"] = r.get("Purveyor", "")
        row_out.update({
            "Raw Needed": r.get("Raw Needed", 0.0),
            "Raw Unit": r.get("Raw Unit", ""),
            "Price ($)": r.get("Price ($)", 0.0),
            "Est. PO ($)": r.get("Est. PO ($)", 0.0),
            "Family": r.get("Family", ""),
            "BirchStreet GL": r.get("BirchStreet GL", "7100-01"),
            "P&L Bucket": r.get("P&L Bucket", "COGS - Food"),
        })
        if has_beo_cols:
            row_out["BEO Count"] = r.get("BEO Count", 1)
            row_out["Used In BEOs"] = r.get("Used In BEOs", "")
        row_out["Status"] = r.get("Status", "✅ Active")
        formatted.append(row_out)

    df_out = pd.DataFrame(formatted)
    sort_cols = (["Purveyor", "Family", "Item"] if include_purveyor_col else ["Family", "Item"])
    sort_cols = [c for c in sort_cols if c in df_out.columns]
    if sort_cols and not df_out.empty:
        df_out = df_out.sort_values(by=sort_cols, kind="mergesort").reset_index(drop=True)
    return df_out


def build_purveyor_split_po_sheets(
    po_rows: List[Dict[str, Any]],
    master_tab_title: str = "1. Master Order Guide",
) -> Dict[str, Any]:
    """
    Builds the Master Order Guide sheet PLUS a dedicated print-ready tab per active Purveyor
    (`PO - US Foods`, `PO - Sysco`, `PO - Tulsa Beef`, `PO - GoFresh`, etc.) sorted chef-first
    (`Item | SKU | Qty to Order | UOM | Pack/Size...`) with a bold Copper-Parchment PURVEYOR SUBTOTAL row!
    """
    import pandas as pd

    sheets: Dict[str, Any] = {}
    master_df = format_chef_first_order_guide_df(po_rows, include_purveyor_col=True)
    if not master_df.empty:
        tot_po_val = round(float(master_df["Est. PO ($)"].sum()), 2)
        tot_row = {c: "" for c in master_df.columns}
        tot_row["Item"] = f"📦 MASTER ORDER GUIDE TOTAL ({len(master_df)} SKUs)"
        tot_row["Qty to Order"] = round(float(master_df["Qty to Order"].sum()), 1)
        tot_row["Est. PO ($)"] = tot_po_val
        sheets[master_tab_title] = pd.concat([master_df, pd.DataFrame([tot_row])], ignore_index=True)
    else:
        sheets[master_tab_title] = master_df

    if not po_rows:
        return sheets

    # Group by Purveyor in canonical purveyor order first, then any custom purveyors alphabetically
    present_vendors = sorted(
        {str(r.get("Purveyor", "Other")).strip() or "Other" for r in po_rows},
        key=lambda v: (PURVEYOR_OPTIONS.index(v) if v in PURVEYOR_OPTIONS else 99, v),
    )
    for v_name in present_vendors:
        v_rows = [r for r in po_rows if (str(r.get("Purveyor", "Other")).strip() or "Other") == v_name]
        v_df = format_chef_first_order_guide_df(v_rows, include_purveyor_col=False)
        v_sub = round(float(v_df["Est. PO ($)"].sum()), 2)
        sub_row = {c: "" for c in v_df.columns}
        sub_row["Item"] = f"PURVEYOR SUBTOTAL — {v_name} ({len(v_df)} Line Items)"
        sub_row["Qty to Order"] = round(float(v_df["Qty to Order"].sum()), 1)
        sub_row["Est. PO ($)"] = v_sub
        short_v = re.sub(r"\s*\([^)]*\)", "", v_name).replace("'", "").replace("/", " ").strip()
        tab_nm = f"PO - {short_v}"[:31]
        sheets[tab_nm] = pd.concat([v_df, pd.DataFrame([sub_row])], ignore_index=True)

    return sheets


# ---------------- ARCHIVE / UNARCHIVE & SAFE HARD DELETE ----------------

def set_ingredient_archive_status(db_data: Dict[str, Any], sku: str, archived: bool = True) -> bool:
    ing = get_ingredient_obj(db_data, sku=sku)
    if not ing:
        return False
    ing["is_archived"] = bool(archived)
    return True


def hard_delete_ingredient_sku(db_data: Dict[str, Any], sku: str, force: bool = False) -> Dict[str, Any]:
    """
    Permanently deletes a SKU from `ingredients`. If `force=False` and active/archived recipes still
    reference this SKU, returns `needs_confirm=True` and lists those recipes so the chef never breaks a spec accidentally!
    """
    ing = get_ingredient_obj(db_data, sku=sku)
    if not ing:
        return {"ok": False, "needs_confirm": False, "used_in": [], "message": "SKU not found."}
    sk_clean = str(ing.get("sku", "")).strip()
    imp = get_deep_impacted_recipes(db_data, ing_name=ing.get("name", ""), sku=sk_clean)
    used_in = imp["impacted_preps"] + imp["impacted_dishes"]
    if used_in and not force:
        return {
            "ok": False,
            "needs_confirm": True,
            "used_in": used_in,
            "message": f"SKU `{sk_clean}` is currently used in {len(used_in)} recipe(s): {', '.join(used_in)}.",
        }
    db_data["ingredients"] = [i for i in db_data.get("ingredients", []) if str(i.get("sku", "")).strip() != sk_clean]
    return {"ok": True, "needs_confirm": False, "used_in": used_in, "deleted_sku": sk_clean, "deleted_name": ing.get("name", "")}


def set_recipe_archive_status(db_data: Dict[str, Any], recipe_name: str, tier: str = "T3", archived: bool = True) -> bool:
    coll = "plated_recipes" if tier == "T3" else "sub_recipes"
    rec = next((r for r in db_data.get(coll, []) if r.get("name") == recipe_name), None)
    if not rec:
        return False
    rec["is_archived"] = bool(archived)
    return True


def hard_delete_recipe_spec(db_data: Dict[str, Any], recipe_name: str, tier: str = "T3", force: bool = False) -> Dict[str, Any]:
    """Permanently deletes any Menu Spec (`T3`) or House Prep (`T2`), warning first if a `T2` prep is nested inside parent recipes!"""
    if tier == "T2":
        parents = [
            r["name"]
            for coll in ("sub_recipes", "plated_recipes")
            for r in db_data.get(coll, [])
            if r.get("name") != recipe_name and any(it.get("type") == "Sub-Recipe" and it.get("name") == recipe_name for it in r.get("items", []))
        ]
        if parents and not force:
            return {"ok": False, "needs_confirm": True, "used_in": parents}
        before = len(db_data.get("sub_recipes", []))
        db_data["sub_recipes"] = [s for s in db_data.get("sub_recipes", []) if s.get("name") != recipe_name]
        return {"ok": len(db_data["sub_recipes"]) < before, "needs_confirm": False, "used_in": parents}

    before_p = len(db_data.get("plated_recipes", []))
    db_data["plated_recipes"] = [r for r in db_data.get("plated_recipes", []) if r.get("name") != recipe_name]
    return {"ok": len(db_data["plated_recipes"]) < before_p, "needs_confirm": False, "used_in": []}


def manage_pipeline_beo(db_data: Dict[str, Any], beo_number: str, action: str = "archive") -> bool:
    """Supports `'archive'`, `'unarchive'`, or `'delete'` on `db_data['beo_pipeline']`."""
    b_clean = str(beo_number).lstrip("#").strip()
    pipe = db_data.setdefault("beo_pipeline", [])
    if action == "delete":
        before = len(pipe)
        db_data["beo_pipeline"] = [b for b in pipe if str(b.get("beo_number", "")).lstrip("#").strip() != b_clean]
        return len(db_data["beo_pipeline"]) < before
    target = next((b for b in pipe if str(b.get("beo_number", "")).lstrip("#").strip() == b_clean), None)
    if not target:
        return False
    target["is_archived"] = (action == "archive")
    return True


# ---------------- ROLLING 7-DAY BEO PACKET DELTA RADAR (MON -> THU -> FRI) ----------------

def _serialize_beo_for_delta_snapshot(parsed_beo: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "beo_number": str(parsed_beo.get("beo_number", "UNKNOWN")),
        "event_name": str(parsed_beo.get("event_name", "Banquet Event")),
        "short_date": str(parsed_beo.get("short_date", "TBD")),
        "serve_time_str": str(parsed_beo.get("serve_time_str", "")),
        "room_name": str(parsed_beo.get("room_name", "")),
        "service_style": str(parsed_beo.get("service_style", "")),
        "is_no_food_beo": bool(parsed_beo.get("is_no_food_beo", False)),
        "effective_guests": int(parsed_beo.get("effective_guests", 0) or 0),
        "net_food_price_per_person": round(float(parsed_beo.get("net_food_price_per_person", 0.0) or 0.0), 2),
        "menu_lines": [str(m).strip() for m in parsed_beo.get("menu_lines", []) if str(m).strip()],
        "dietary_badges": sorted({str(d.get("badge", "")) for d in parsed_beo.get("dietary_flags", []) if d.get("badge")}),
        "bar_type": str(parsed_beo.get("beverage_summary", {}).get("bar_type", "None")),
        "specialty_drinks": list(parsed_beo.get("beverage_summary", {}).get("unmapped_specialty_drinks", [])),
    }


def prune_rolling_beo_snapshots(
    db_data: Dict[str, Any],
    rolling_window_days: int = 7,
    now_dt: Optional[datetime] = None,
) -> List[Dict[str, Any]]:
    """Keeps ONLY packet snapshots captured within the rolling 7-day calendar window (`now_dt - 7 days`)."""
    ref_now = now_dt or datetime.now()
    cutoff = ref_now - timedelta(days=max(1, int(rolling_window_days or 7)))
    kept: List[Dict[str, Any]] = []
    for snap in db_data.get("beo_packet_snapshots", []):
        ts_str = str(snap.get("captured_at", "")).strip()
        try:
            ts_dt = datetime.fromisoformat(ts_str)
        except ValueError:
            ts_dt = ref_now
        if ts_dt >= cutoff:
            kept.append(snap)
    db_data["beo_packet_snapshots"] = kept
    return kept


def save_rolling_beo_packet_snapshot(
    db_data: Dict[str, Any],
    parsed_beos: List[Dict[str, Any]],
    snapshot_label: str = "Monday Distro Baseline",
    rolling_window_days: int = 7,
    captured_at_dt: Optional[datetime] = None,
) -> Dict[str, Any]:
    """
    Saves a timestamped BEO packet revision inside the rolling 7-day calendar window so Monday distro ->
    Thursday weekend order -> Friday last-minute pop-up uploads show exact real-time deltas!
    """
    ref_dt = captured_at_dt or datetime.now()
    prune_rolling_beo_snapshots(db_data, rolling_window_days=rolling_window_days, now_dt=ref_dt)
    snaps = db_data.setdefault("beo_packet_snapshots", [])
    rev_num = len(snaps) + 1
    beo_map = {}
    for b in parsed_beos:
        b_id = str(b.get("beo_number", "UNKNOWN"))
        if b_id and b_id != "UNKNOWN":
            beo_map[b_id] = _serialize_beo_for_delta_snapshot(b)

    entry = {
        "revision_num": rev_num,
        "label": snapshot_label.strip() or f"Revision #{rev_num}",
        "captured_at": ref_dt.strftime("%Y-%m-%dT%H:%M:%S"),
        "beo_count": len(beo_map),
        "total_covers": sum(0 if v["is_no_food_beo"] else v["effective_guests"] for v in beo_map.values()),
        "beos": beo_map,
    }
    snaps.append(entry)
    return entry


def _split_menu_line_qty_and_core_dish(raw_ml: str) -> Tuple[Optional[int], str, str]:
    """
    Splits `'122 Rosemary Honey Pork Loin Carving Station'` or
    `'50 Cauliflower Steak - Vegetarian (Vegan & Gluten-Free, Shellfish Allergy)'`
    into `(count_or_none, clean_dish_label, normalized_match_key)` so Delta Radar distinguishes
    a split-entree plate-count bump (`110 ➔ 122`) from a brand-new added station/dish (`➕ ADDED: Chef's Action Pasta Station`)!
    """
    s = str(raw_ml or "").strip(" •*-")
    cnt: Optional[int] = None
    m_c = re.match(r"^(\d{1,4})\s+([A-Za-z].+)$", s)
    if m_c:
        cnt = int(m_c.group(1))
        s = m_c.group(2).strip()
    base_no_paren = re.sub(r"\([^)]*\)", "", s).strip(" -–—,;")
    norm_k = re.sub(r"[^a-z0-9]+", "", base_no_paren.lower())
    return cnt, base_no_paren or s, norm_k


def compute_rolling_beo_packet_deltas(
    db_data: Dict[str, Any],
    current_parsed_beos: List[Dict[str, Any]],
    compare_against: str = "latest",
    rolling_window_days: int = 7,
    now_dt: Optional[datetime] = None,
) -> Dict[str, Any]:
    """
    Chef-Driven Rolling 7-Day BEO Delta Radar (v8.8.3):
      - Puts Chef-Critical Operational Triggers FIRST (never buried at the end of a clipped column!):
          1) `🚨 Allergens & Dietary` (e.g. `🚨 NEW: Shellfish / Seafood Allergy`)
          2) `🍽️ Covers & Time Δ` (e.g. `154 ➔ 172 (+18) • ⏰ 12:15 PM ➔ 12:45 PM`)
          3) `➕ Menu & Station Changes` (distinguishes `➕ ADDED: Chef's Action Pasta Station` &
             `➕ ADDED: Greek Yogurt & Berry Parfait Bar` from split-count updates `🔢 Pork Loin 110➔122`)
      - Also returns `chef_action_callouts`: crisp, full-width Markdown chef alerts so zero details ever clip horizontally!
    """
    active_snaps = prune_rolling_beo_snapshots(db_data, rolling_window_days=rolling_window_days, now_dt=now_dt)
    if not active_snaps:
        return {
            "has_baseline": False,
            "active_snapshot_count": 0,
            "reference_label": "",
            "reference_captured_at": "",
            "popup_beos": [],
            "revised_beos": [],
            "dropped_beos": [],
            "unchanged_count": 0,
            "net_cover_delta": 0,
            "net_food_rev_delta": 0.0,
            "delta_rows": [],
            "chef_action_callouts": [],
        }

    ref_snap = active_snaps[0] if compare_against == "baseline" else active_snaps[-1]
    old_map: Dict[str, Dict[str, Any]] = ref_snap.get("beos", {})
    cur_map: Dict[str, Dict[str, Any]] = {}
    for b in current_parsed_beos:
        bid = str(b.get("beo_number", "UNKNOWN"))
        if bid and bid != "UNKNOWN":
            cur_map[bid] = _serialize_beo_for_delta_snapshot(b)

    popup_beos: List[Dict[str, Any]] = []
    revised_beos: List[Dict[str, Any]] = []
    dropped_beos: List[Dict[str, Any]] = []
    delta_rows: List[Dict[str, Any]] = []
    chef_action_callouts: List[str] = []
    unchanged_cnt = 0
    net_cover_delta = 0
    net_rev_delta = 0.0

    for bid, cur_b in cur_map.items():
        cur_cov = 0 if cur_b["is_no_food_beo"] else cur_b["effective_guests"]
        cur_rev = round(cur_cov * cur_b["net_food_price_per_person"], 2)
        if bid not in old_map:
            popup_beos.append(cur_b)
            net_cover_delta += cur_cov
            net_rev_delta = round(net_rev_delta + cur_rev, 2)
            pop_allergens = ", ".join(cur_b["dietary_badges"]) if cur_b["dietary_badges"] else "—"
            pop_menu_preview = ", ".join(
                _split_menu_line_qty_and_core_dish(m)[1]
                for m in cur_b["menu_lines"]
                if not any(re.search(pat, m, re.IGNORECASE) for pat in NON_CULINARY_MENU_FILTERS)
            )[:110]
            callout = (
                f"🆕 **BEO #{bid} — {cur_b['event_name']} ({cur_b['short_date']} @ {cur_b['serve_time_str']} • {cur_b['room_name']}):** "
                f"**POP-UP EVENT (`+{cur_cov}` Covers • `{cur_b['service_style']}`)**"
                + (f" — *Menu: {pop_menu_preview}*" if pop_menu_preview else "")
            )
            chef_action_callouts.append(callout)
            delta_rows.append({
                "Alert Type": "🆕 POP-UP BEO",
                "BEO #": f"#{bid}",
                "🚨 Allergens & Specs": pop_allergens,
                "🍽️ Covers & Time Δ": f"+{cur_cov} New ({cur_b['serve_time_str']})",
                "➕ Menu & Station Changes": f"🆕 Pop-Up Menu: {pop_menu_preview or cur_b['service_style']}",
                "Event & Room": f"{cur_b['event_name']} ({cur_b['room_name']})",
                "Covers Δ": f"+{cur_cov} (New)",
                "Food Rev Δ ($)": cur_rev,
                "Exact Changes Detected": f"Added to packet ({cur_cov} covers • {cur_b['service_style']})",
            })
        else:
            old_b = old_map[bid]
            old_cov = 0 if old_b["is_no_food_beo"] else old_b["effective_guests"]
            old_rev = round(old_cov * old_b["net_food_price_per_person"], 2)

            added_diet = [d for d in cur_b["dietary_badges"] if d not in old_b["dietary_badges"]]
            allergen_Parts: List[str] = []
            if added_diet:
                allergen_Parts.append(f"🚨 NEW: {', '.join(added_diet)}")

            covers_time_parts: List[str] = []
            if cur_cov != old_cov:
                diff_c_tmp = cur_cov - old_cov
                covers_time_parts.append(f"🍽️ {old_cov} ➔ {cur_cov} ({diff_c_tmp:+d})")
            if cur_b["serve_time_str"] != old_b["serve_time_str"]:
                covers_time_parts.append(f"⏰ {old_b['serve_time_str']} ➔ {cur_b['serve_time_str']}")
            if cur_b["room_name"] != old_b["room_name"]:
                covers_time_parts.append(f"📍 {old_b['room_name']} ➔ {cur_b['room_name']}")

            # Smart Menu & Split-Count Diffing!
            def _index_culinary_lines(m_lines: List[str]) -> Dict[str, Tuple[Optional[int], str]]:
                out_d: Dict[str, Tuple[Optional[int], str]] = {}
                for ml in m_lines:
                    if any(re.search(pat, ml, re.IGNORECASE) for pat in NON_CULINARY_MENU_FILTERS):
                        continue
                    cnt_v, lbl_v, nk_v = _split_menu_line_qty_and_core_dish(ml)
                    if nk_v:
                        out_d[nk_v] = (cnt_v, lbl_v)
                return out_d

            old_dishes_idx = _index_culinary_lines(old_b["menu_lines"])
            cur_dishes_idx = _index_culinary_lines(cur_b["menu_lines"])

            truly_added_dishes: List[str] = []
            truly_removed_dishes: List[str] = []
            split_count_updates: List[str] = []

            for nk, (c_cnt, c_lbl) in cur_dishes_idx.items():
                if nk not in old_dishes_idx:
                    truly_added_dishes.append(f"{c_cnt} {c_lbl}" if c_cnt is not None else c_lbl)
                else:
                    o_cnt, _ = old_dishes_idx[nk]
                    if c_cnt is not None and o_cnt is not None and c_cnt != o_cnt:
                        short_lbl = c_lbl.split(" - ")[0].strip()
                        split_count_updates.append(f"{short_lbl}: {o_cnt}➔{c_cnt} ({c_cnt - o_cnt:+d})")

            for nk, (o_cnt, o_lbl) in old_dishes_idx.items():
                if nk not in cur_dishes_idx:
                    truly_removed_dishes.append(o_lbl)

            menu_station_parts: List[str] = []
            if truly_added_dishes:
                menu_station_parts.append(f"➕ ADDED: {', '.join(truly_added_dishes)}")
            if split_count_updates:
                menu_station_parts.append(f"🔢 Splits: {', '.join(split_count_updates)}")
            if truly_removed_dishes:
                menu_station_parts.append(f"➖ Removed: {', '.join(truly_removed_dishes)}")
            if abs(cur_b["net_food_price_per_person"] - old_b["net_food_price_per_person"]) >= 0.01:
                menu_station_parts.append(f"💲 $/Cover: ${old_b['net_food_price_per_person']:.2f}➔${cur_b['net_food_price_per_person']:.2f}")
            if cur_b["bar_type"] != old_b["bar_type"]:
                menu_station_parts.append(f"🍸 Bar: {old_b['bar_type']}➔{cur_b['bar_type']}")

            # Chef-priority ordering: Allergens FIRST -> New Added Stations/Items SECOND -> Covers/Time/Room THIRD -> Splits FOURTH!
            ordered_changes: List[str] = []
            if added_diet:
                ordered_changes.append(f"🚨 New Allergen/Spec: {', '.join(added_diet)}")
            if truly_added_dishes:
                ordered_changes.append(f"➕ Added to Menu: {', '.join(truly_added_dishes)}")
            if cur_cov != old_cov:
                ordered_changes.append(f"Covers: {old_cov} ➔ {cur_cov} ({cur_cov - old_cov:+d})")
            if cur_b["serve_time_str"] != old_b["serve_time_str"]:
                ordered_changes.append(f"Serve Time: {old_b['serve_time_str']} ➔ {cur_b['serve_time_str']}")
            if cur_b["room_name"] != old_b["room_name"]:
                ordered_changes.append(f"Room: {old_b['room_name']} ➔ {cur_b['room_name']}")
            if split_count_updates:
                ordered_changes.append(f"Split Counts: {', '.join(split_count_updates)}")
            if truly_removed_dishes:
                ordered_changes.append(f"Removed: {', '.join(truly_removed_dishes)}")
            if abs(cur_b["net_food_price_per_person"] - old_b["net_food_price_per_person"]) >= 0.01:
                ordered_changes.append(f"Net $/Cover: ${old_b['net_food_price_per_person']:.2f} ➔ ${cur_b['net_food_price_per_person']:.2f}")
            if cur_b["bar_type"] != old_b["bar_type"]:
                ordered_changes.append(f"Bar: {old_b['bar_type']} ➔ {cur_b['bar_type']}")

            # Fallback if raw menu lines changed purely on non-culinary wording not caught above
            if not ordered_changes and cur_b["menu_lines"] != old_b["menu_lines"]:
                raw_add = [m for m in cur_b["menu_lines"] if m not in old_b["menu_lines"]]
                if raw_add:
                    ordered_changes.append(f"Menu Note Updated: {', '.join(raw_add[:2])}")

            if ordered_changes:
                diff_c = cur_cov - old_cov
                diff_r = round(cur_rev - old_rev, 2)
                net_cover_delta += diff_c
                net_rev_delta = round(net_rev_delta + diff_r, 2)
                rev_item = {**cur_b, "changes": ordered_changes, "cover_delta": diff_c, "rev_delta": diff_r}
                revised_beos.append(rev_item)

                callout_segments = []
                if added_diet:
                    callout_segments.append(f"🚨 **NEW ALLERGEN: `{', '.join(added_diet)}`**")
                if truly_added_dishes:
                    callout_segments.append(f"➕ **ADDED STATION/ITEM: `{', '.join(truly_added_dishes)}`**")
                if covers_time_parts:
                    callout_segments.append(" • ".join(covers_time_parts))
                if split_count_updates:
                    callout_segments.append(f"Splits: `{', '.join(split_count_updates)}`")
                chef_action_callouts.append(
                    f"🔄 **BEO #{bid} — {cur_b['event_name']} ({cur_b['short_date']}):** " + "  |  ".join(callout_segments or ordered_changes)
                )

                delta_rows.append({
                    "Alert Type": "🔄 REVISED BEO",
                    "BEO #": f"#{bid}",
                    "🚨 Allergens & Specs": " | ".join(allergen_Parts) if allergen_Parts else "—",
                    "🍽️ Covers & Time Δ": " • ".join(covers_time_parts) if covers_time_parts else f"{cur_cov} Covers (No Δ)",
                    "➕ Menu & Station Changes": " | ".join(menu_station_parts) if menu_station_parts else "—",
                    "Event & Room": f"{cur_b['event_name']} ({cur_b['room_name']})",
                    "Covers Δ": f"{diff_c:+d}" if diff_c != 0 else f"{cur_cov} (No Δ)",
                    "Food Rev Δ ($)": diff_r,
                    "Exact Changes Detected": " | ".join(ordered_changes),
                })
            else:
                unchanged_cnt += 1

    for bid, old_b in old_map.items():
        if bid not in cur_map:
            old_cov = 0 if old_b["is_no_food_beo"] else old_b["effective_guests"]
            old_rev = round(old_cov * old_b["net_food_price_per_person"], 2)
            net_cover_delta -= old_cov
            net_rev_delta = round(net_rev_delta - old_rev, 2)
            dropped_beos.append(old_b)
            chef_action_callouts.append(
                f"❌ **BEO #{bid} — {old_b['event_name']} ({old_b['short_date']} @ {old_b['serve_time_str']}):** **CANCELLED / DROPPED (`-{old_cov}` Covers) — DO NOT PREP!**"
            )
            delta_rows.append({
                "Alert Type": "❌ DROPPED / CANCELLED",
                "BEO #": f"#{bid}",
                "🚨 Allergens & Specs": "🛑 DO NOT PREP",
                "🍽️ Covers & Time Δ": f"-{old_cov} Cancelled ({old_b['serve_time_str']})",
                "➕ Menu & Station Changes": "❌ Removed from packet since prior upload",
                "Event & Room": f"{old_b['event_name']} ({old_b['room_name']})",
                "Covers Δ": f"-{old_cov}",
                "Food Rev Δ ($)": -old_rev,
                "Exact Changes Detected": "Removed from packet since prior upload — DO NOT PREP!",
            })

    return {
        "has_baseline": True,
        "active_snapshot_count": len(active_snaps),
        "reference_revision_num": ref_snap.get("revision_num", 1),
        "reference_label": ref_snap.get("label", "Baseline"),
        "reference_captured_at": ref_snap.get("captured_at", ""),
        "popup_beos": popup_beos,
        "revised_beos": revised_beos,
        "dropped_beos": dropped_beos,
        "unchanged_count": unchanged_cnt,
        "net_cover_delta": net_cover_delta,
        "net_food_rev_delta": round(net_rev_delta, 2),
        "delta_rows": delta_rows,
        "chef_action_callouts": chef_action_callouts,
    }


# ---------------- IN-APP PILOT ROI TELEMETRY LEDGER (4 FC% BENCHMARKS + 5 ZERO-PII COUNTERS) ----------------

DEFAULT_PILOT_ROI_LEDGER: Dict[str, Any] = {
    "starting_actual_fc_pct": 31.2,
    "day1_theoretical_14d_fc_pct": 0.0,
    "ending_pilot_fc_pct": 0.0,
    "pre_pilot_bar_pour_pct": 22.5,
    "pre_pilot_weekly_chef_admin_hrs": 7.0,
    "salaried_chef_hourly_equiv": 40.87,
    "counters": {
        "price_spikes_caught_dollars": 0.0,
        "packet_case_consolidation_saved_dollars": 0.0,
        "ose_quarantined_dollars": 0.0,
        "inclusive_phantom_rev_stripped_dollars": 0.0,
        "comp_meals_captured_count": 0,
        "chef_hours_reclaimed": 0.0,
        "packets_processed_count": 0,
        "invoices_committed_count": 0,
    },
    "events_log": [],  # Strictly anonymized: date, event_type, beo_count, cover_count, dollar/hour deltas ONLY (zero client PII!)
}


def estimate_packet_chef_hours_reclaimed(
    food_beo_count: int,
    *,
    include_fireline: bool = True,
    is_recheck: bool = False,
) -> float:
    """
    Real-world Executive Chef hours reclaimed per BEO packet workflow:
      - Initial Weekly Packet (`is_recheck=False`): ~3.0 hrs to decipher a typical packet & build the
        consolidated Master Order Guide (scales smoothly from 2.0 to 4.5 hrs by BEO count) PLUS
        ~0.15 hrs/BEO (9 min/event, up to 2.0 hrs) for reverse-clock Fireline timelines.
      - Delivery / Shipment Recheck (`is_recheck=True`, typically 2x/wk): 1.0–2.0 hrs depending on
        packet size to cross-check revised BEOs, covers, and purveyor orders.
    """
    n_food = max(1, int(food_beo_count or 1))
    if is_recheck:
        return round(max(1.0, min(2.0, 0.9 + 0.10 * n_food)), 2)
    order_guide_hrs = max(2.0, min(4.5, 1.8 + 0.16 * n_food))
    fireline_hrs = min(2.0, 0.15 * n_food) if include_fireline else 0.0
    return round(order_guide_hrs + fireline_hrs, 2)


def estimate_invoice_shipment_chef_hours_reclaimed(
    db_data: Optional[Dict[str, Any]] = None,
    active_food_beo_count: Optional[int] = None,
) -> float:
    """
    Real-world Executive Chef hours reclaimed per purveyor shipment / invoice batch (typically 2x/week):
      - Covers invoice auditing + rechecking active BEO packets against incoming deliveries (1.0–2.0 hrs
        depending on active packet size).
    """
    if active_food_beo_count is None and isinstance(db_data, dict):
        active_pipe = [b for b in (db_data.get("beo_pipeline") or []) if not bool(b.get("is_archived", False))]
        active_food_beo_count = len(active_pipe)
    n_beos = max(0, int(active_food_beo_count or 0))
    return round(max(1.0, min(2.0, 1.0 + 0.10 * n_beos)), 2)


def ensure_pilot_roi_ledger(db_data: Dict[str, Any]) -> Dict[str, Any]:
    s = db_data.setdefault("settings", {})
    led = s.get("pilot_roi_ledger")
    if not isinstance(led, dict):
        led = json.loads(json.dumps(DEFAULT_PILOT_ROI_LEDGER))
        s["pilot_roi_ledger"] = led
    for k, v in DEFAULT_PILOT_ROI_LEDGER.items():
        if k not in led:
            led[k] = json.loads(json.dumps(v))
    for ck, cv in DEFAULT_PILOT_ROI_LEDGER["counters"].items():
        if ck not in led["counters"]:
            led["counters"][ck] = cv
    return led


def record_pilot_telemetry_event(
    db_data: Dict[str, Any],
    event_type: str,
    beo_count: int = 0,
    cover_count: int = 0,
    price_spikes_caught_dollars: float = 0.0,
    case_consolidation_saved_dollars: float = 0.0,
    ose_quarantined_dollars: float = 0.0,
    inclusive_phantom_rev_dollars: float = 0.0,
    comp_meals_count: int = 0,
    chef_hours_reclaimed: float = 0.0,
    dedup_signature: str = "",
) -> Dict[str, Any]:
    """
    Logs strictly anonymized, PII-free operational ROI telemetry (never stores group names or contact info!).
    Uses `dedup_signature` so re-viewing the same packet never double-counts savings!
    """
    led = ensure_pilot_roi_ledger(db_data)
    seen_sigs = {e.get("sig") for e in led.get("events_log", []) if e.get("sig")}
    if dedup_signature and dedup_signature in seen_sigs:
        return led

    cnt = led["counters"]
    cnt["price_spikes_caught_dollars"] = round(float(cnt["price_spikes_caught_dollars"]) + max(0.0, price_spikes_caught_dollars), 2)
    cnt["packet_case_consolidation_saved_dollars"] = round(float(cnt["packet_case_consolidation_saved_dollars"]) + max(0.0, case_consolidation_saved_dollars), 2)
    cnt["ose_quarantined_dollars"] = round(float(cnt["ose_quarantined_dollars"]) + max(0.0, ose_quarantined_dollars), 2)
    cnt["inclusive_phantom_rev_stripped_dollars"] = round(float(cnt["inclusive_phantom_rev_stripped_dollars"]) + max(0.0, inclusive_phantom_rev_dollars), 2)
    cnt["comp_meals_captured_count"] = int(cnt["comp_meals_captured_count"]) + max(0, int(comp_meals_count))
    cnt["chef_hours_reclaimed"] = round(float(cnt["chef_hours_reclaimed"]) + max(0.0, chef_hours_reclaimed), 2)
    if event_type == "packet_processed":
        cnt["packets_processed_count"] = int(cnt["packets_processed_count"]) + 1
    elif event_type == "invoice_batch_commit":
        cnt["invoices_committed_count"] = int(cnt["invoices_committed_count"]) + 1

    led.setdefault("events_log", []).insert(0, {
        "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "event_type": event_type,
        "beo_count": int(beo_count),
        "cover_count": int(cover_count),
        "spikes_usd": round(price_spikes_caught_dollars, 2),
        "case_saved_usd": round(case_consolidation_saved_dollars, 2),
        "ose_usd": round(ose_quarantined_dollars, 2),
        "phantom_rev_usd": round(inclusive_phantom_rev_dollars, 2),
        "hours_saved": round(chef_hours_reclaimed, 2),
        "sig": dedup_signature,
    })
    led["events_log"] = led["events_log"][:100]
    return led


def parse_pct_text_input(raw_val: Any, default: float = 0.0, min_val: float = 0.0, max_val: float = 80.0) -> float:
    """Parses clean chef text-box percentage entries like '31.2', '31.2%', or '25' cleanly into a clamped float."""
    s = re.sub(r"[^0-9.]", "", str(raw_val or "").strip())
    if not s:
        return round(float(default), 1)
    try:
        v = float(s)
    except ValueError:
        return round(float(default), 1)
    return round(max(float(min_val), min(float(max_val), v)), 1)


def compute_live_verified_pilot_fc(
    db_data: Dict[str, Any],
    live_packet_verified_fc_pct: Optional[float] = None,
    *,
    apply_emp_meal_credit: bool = False,
) -> Dict[str, Any]:
    """
    Live-Fed Verified Food Cost % (Zero Waiting on Month-End Finance Close):
      - Numerator: Pure Live Verified Food COGS (`mtd_actual_cogs`, fed by Invoice Scanner food subtotals /
        5:00 AM BirchStreet sync with OS&E, delivery fees & credit memos stripped).
      - Denominator: Live Verified Net Food Revenue (`mtd_actual_food_revenue`, fed by Daily Outlet POS
        Food Sales + Executed BEO Net Food Rev with `++` phantom revenue stripped / 5:15 AM ProfitSword sync).
      - Employee Meal GL transfers logged in Banquet Waste Logger (`emp_meal_credits_dollars`) are tracked
        separately as verifiable Finance audit proof (`fc_pct_if_emp_meal_credited`) and are NOT auto-deducted
        from Live Verified Ending FC % unless `apply_emp_meal_credit=True` is explicitly enabled!
    """
    s = db_data.get("settings", {})
    mtd_rev = round(float(s.get("mtd_actual_food_revenue", 42500.0) or 0.0), 2)
    raw_mtd_cogs = round(float(s.get("mtd_actual_cogs", 11200.0) or 0.0), 2)
    emp_meal_credits = round(
        sum(float(x.get("emp_meal_transfer_dollars", 0.0) or 0.0) for x in (db_data.get("banquet_waste_logs") or [])),
        2,
    )
    cogs_if_emp_credited = round(max(0.0, raw_mtd_cogs - emp_meal_credits), 2)
    net_verified_cogs = cogs_if_emp_credited if apply_emp_meal_credit else raw_mtd_cogs
    mtd_live_fc = round((net_verified_cogs / mtd_rev) * 100.0, 1) if mtd_rev > 0 else 0.0
    fc_if_emp_credited = round((cogs_if_emp_credited / mtd_rev) * 100.0, 1) if mtd_rev > 0 else 0.0

    if live_packet_verified_fc_pct is not None:
        eff_live_fc = round(float(live_packet_verified_fc_pct), 1)
        source_mode = "Active Verified BEO Packet"
    else:
        eff_live_fc = mtd_live_fc
        source_mode = "Live MTD Verified Feed (Verified Food COGS ÷ Net Food Rev)"

    return {
        "live_verified_fc_pct": eff_live_fc,
        "mtd_live_fc_pct": mtd_live_fc,
        "fc_pct_if_emp_meal_credited": fc_if_emp_credited,
        "raw_mtd_cogs": raw_mtd_cogs,
        "emp_meal_credits_dollars": emp_meal_credits,
        "emp_meal_credit_applied": bool(apply_emp_meal_credit),
        "net_verified_cogs": net_verified_cogs,
        "net_verified_food_rev": mtd_rev,
        "source_mode": source_mode,
    }


def get_pilot_roi_telemetry_summary(
    db_data: Dict[str, Any],
    live_packet_verified_fc_pct: Optional[float] = None,
) -> Dict[str, Any]:
    """
    Computes the 4 Food Cost % Benchmarks + 5 Value Counters for the Pilot ROI Telemetry Ledger:
      1) Starting Actual P&L Food Cost % (Manual Controller / ProfitSword baseline)
      2) Day-1 Next-14-Day Theoretical Food Cost % (Invoices + Recipes + Future BEO Packet)
      3) Live-to-Date Food Cost % (Active MTD or Verified Packet FC %)
      4) Ending Pilot Food Cost % (Closeout benchmark -> exact Basis Points `bps` recovered!)
    """
    s = db_data.get("settings", {})
    led = ensure_pilot_roi_ledger(db_data)
    cnt = led["counters"]

    live_fc_meta = compute_live_verified_pilot_fc(db_data, live_packet_verified_fc_pct=live_packet_verified_fc_pct)
    start_fc = round(float(led.get("starting_actual_fc_pct", 31.2) or 0.0), 1)
    theo_14d_fc = round(float(led.get("day1_theoretical_14d_fc_pct", 0.0) or 0.0), 1)
    target_fc_effective = theo_14d_fc if theo_14d_fc > 0 else round(float(s.get("chef_goal_fc_pct", 25.0) or 25.0), 1)
    live_fc = live_fc_meta["live_verified_fc_pct"]
    end_fc_raw = float(led.get("ending_pilot_fc_pct", 0.0) or 0.0)
    effective_end_fc = round(end_fc_raw, 1) if end_fc_raw > 0 else live_fc

    execution_gap_pts = round(max(0.0, start_fc - target_fc_effective), 1) if (start_fc > 0 and target_fc_effective > 0) else 0.0
    recovered_pts = round(start_fc - effective_end_fc, 2) if (start_fc > 0 and effective_end_fc > 0) else 0.0
    recovered_bps = int(round(recovered_pts * 100.0))
    remaining_gap_to_target_pts = round(effective_end_fc - target_fc_effective, 1) if (effective_end_fc > 0 and target_fc_effective > 0) else 0.0

    # Upgrade legacy underestimated event hours cleanly on read so existing pilot DBs reflect
    # real-world packet (~3h + Fireline) & 2x/wk shipment recheck (1-2h) time savings!
    _raw_hrs = float(cnt.get("chef_hours_reclaimed", 0.0) or 0.0)
    _ev_log = led.get("events_log") or []
    _recomp_hrs = 0.0
    if _ev_log:
        for _ev in _ev_log:
            _et = str(_ev.get("event_type", ""))
            _ev_h = float(_ev.get("hours_saved", 0.0) or 0.0)
            if _et == "packet_processed":
                _recomp_hrs += max(_ev_h, estimate_packet_chef_hours_reclaimed(int(_ev.get("beo_count", 6) or 6), include_fireline=True, is_recheck=False))
            elif _et == "packet_recheck":
                _recomp_hrs += max(_ev_h, estimate_packet_chef_hours_reclaimed(int(_ev.get("beo_count", 6) or 6), include_fireline=False, is_recheck=True))
            elif _et == "invoice_batch_commit":
                _recomp_hrs += max(_ev_h, estimate_invoice_shipment_chef_hours_reclaimed(db_data))
            else:
                _recomp_hrs += _ev_h
    eff_chef_hrs = round(max(_raw_hrs, _recomp_hrs), 1)
    cnt_out = dict(cnt)
    cnt_out["chef_hours_reclaimed"] = eff_chef_hrs

    hr_rate = float(led.get("salaried_chef_hourly_equiv", 40.87) or 40.87)
    reclaimed_labor_usd = round(eff_chef_hrs * hr_rate, 2)
    hard_cogs_saved_usd = round(
        float(cnt["price_spikes_caught_dollars"]) + float(cnt["packet_case_consolidation_saved_dollars"]),
        2,
    )
    total_verified_value_usd = round(hard_cogs_saved_usd + float(cnt["ose_quarantined_dollars"]) + reclaimed_labor_usd, 2)

    return {
        "starting_actual_fc_pct": start_fc,
        "day1_theoretical_14d_fc_pct": theo_14d_fc,
        "target_fc_effective_pct": target_fc_effective,
        "live_to_date_fc_pct": live_fc,
        "ending_pilot_fc_pct": round(end_fc_raw, 1),
        "effective_ending_fc_pct": effective_end_fc,
        "execution_gap_pct_pts": execution_gap_pts,
        "remaining_gap_to_target_pts": remaining_gap_to_target_pts,
        "recovered_pct_pts": round(recovered_pts, 1),
        "recovered_bps": recovered_bps,
        "live_fc_breakdown": live_fc_meta,
        "salaried_chef_hourly_equiv": hr_rate,
        "reclaimed_labor_dollars": reclaimed_labor_usd,
        "hard_cogs_saved_dollars": hard_cogs_saved_usd,
        "total_verified_value_dollars": total_verified_value_usd,
        "counters": cnt_out,
        "events_log": list(led.get("events_log", [])),
    }


def build_pilot_roi_scorecard_excel_bytes(db_data: Dict[str, Any], summary: Dict[str, Any]) -> bytes:
    """Exports an anonymized, PII-free Obsidian Black & Seared Copper GM / Ownership Pilot ROI Scorecard (.xlsx)."""
    import pandas as pd

    prop_nm = db_data.get("settings", {}).get("property_name", "Hotel Property")
    cnt = summary["counters"]
    _sc_gl = get_property_primary_gl_codes(db_data)["food_gl_code"]
    bench_df = pd.DataFrame([
        {"Benchmark Metric": "1. Starting Actual P&L Food Cost % (Pre-Pilot Baseline)", "Reading": f"{summary['starting_actual_fc_pct']:.1f}%", "Notes": "Trailing USALI Controller / ProfitSword Baseline"},
        {"Benchmark Metric": "2. Day-1 Next-14-Day Theoretical Food Cost %", "Reading": f"{summary['day1_theoretical_14d_fc_pct']:.1f}%" if summary["day1_theoretical_14d_fc_pct"] > 0 else "Pending Lock", "Notes": f"Day-1 Execution Gap Exposed: {summary['execution_gap_pct_pts']:.1f} pts"},
        {"Benchmark Metric": "3. Live-to-Date Verified Food Cost %", "Reading": f"{summary['live_to_date_fc_pct']:.1f}%", "Notes": f"Live USALI GL {_sc_gl} Net Food Cost %"},
        {"Benchmark Metric": "4. Ending / Current Pilot Food Cost %", "Reading": f"{summary['effective_ending_fc_pct']:.1f}%", "Notes": f"Margin Improvement: {summary['recovered_bps']:+d} bps ({summary['recovered_pct_pts']:+.1f} pts)"},
    ])
    val_df = pd.DataFrame([
        {"Verified ROI Pillar (Zero Client PII)": "1. >5% Purveyor Price Spikes Caught", "Cumulative Value ($)": cnt["price_spikes_caught_dollars"], "Operational Basis": f"{cnt['invoices_committed_count']} Invoice Batch(es) Audited"},
        {"Verified ROI Pillar (Zero Client PII)": "2. Whole-Packet Pre-Rounding Case Consolidation Savings", "Cumulative Value ($)": cnt["packet_case_consolidation_saved_dollars"], "Operational Basis": f"{cnt['packets_processed_count']} Multi-BEO Packet(s) Consolidated"},
        {"Verified ROI Pillar (Zero Client PII)": f"3. Non-Food / Sterno / OS&E Quarantined Out of GL {_sc_gl}", "Cumulative Value ($)": cnt["ose_quarantined_dollars"], "Operational Basis": "Routed to OS&E GLs (excluded from Food Cost %)"},
        {"Verified ROI Pillar (Zero Client PII)": "4. Salaried Chef Desk Hours Reclaimed", "Cumulative Value ($)": summary["reclaimed_labor_dollars"], "Operational Basis": f"{cnt['chef_hours_reclaimed']:.1f} hrs @ ${summary['salaried_chef_hourly_equiv']:.2f}/hr (~3h/wk initial packet + Fireline + 2x 1-2h shipment rechecks)"},
        {"Verified ROI Pillar (Zero Client PII)": "5. Inclusive (++) Phantom Food Revenue Stripped (Info)", "Cumulative Value ($)": cnt["inclusive_phantom_rev_stripped_dollars"], "Operational Basis": f"+{cnt['comp_meals_captured_count']} Unbilled Comp Meals Captured"},
        {"Verified ROI Pillar (Zero Client PII)": "6. Tracked Verifiable Employee Meal Transfers (Finance Audit Info — Not Deducted from FC%)", "Cumulative Value ($)": float((summary.get("live_fc_breakdown") or {}).get("emp_meal_credits_dollars", 0.0)), "Operational Basis": f"Pan-verified in Banquet Waste Logger (would represent {(summary.get('live_fc_breakdown') or {}).get('fc_pct_if_emp_meal_credited', summary['live_to_date_fc_pct']):.1f}% FC if credited)"},
        {"Verified ROI Pillar (Zero Client PII)": "📦 TOTAL VERIFIED PILOT VALUE (Excl. Top-Line Illusion)", "Cumulative Value ($)": summary["total_verified_value_dollars"], "Operational Basis": "Compare vs. Tier 1 ($4,788/yr Sub-$5K GM OpEx)"},
    ])
    log_df = pd.DataFrame(summary["events_log"]) if summary["events_log"] else pd.DataFrame([{"Info": "No telemetry events logged yet."}])
    return build_printable_excel_bytes(
        report_title=f"⚖️ PLATESIGMA™ VERIFIED PILOT ROI SCORECARD — {prop_nm.upper()}",
        subtitle=f"Zero Client PII • Starting FC: {summary['starting_actual_fc_pct']:.1f}% ➔ Current/Ending: {summary['effective_ending_fc_pct']:.1f}% ({summary['recovered_bps']:+d} bps) • Verified Value: ${summary['total_verified_value_dollars']:,.2f}",
        sheets_dict={
            "1. Food Cost Benchmarks": bench_df,
            "2. 5-Pillar Value Ledger": val_df,
            "3. Anonymized Audit Log": log_df,
        },
    )


# ---------------- UNIFIED SALES & X-RAY SANDBOX + 4-FILE ZOOM DEMO KIT ----------------

def build_grand_meridian_sandbox_payload(base_seed_data: Dict[str, Any]) -> Dict[str, Any]:
    """
    Builds a 100% synthetic, proprietary-free Showcase Hotel payload for `🎯 Sales & X-Ray Sandbox Mode`:
      - Property: 'The Grand Meridian Hotel & Convention Center (450 Rooms)'
      - Purveyors & SKUs sanitized so zero 'DoubleTree', 'Hilton', or 'Tulsa' references ever appear on Zoom!
    """
    sb = json.loads(json.dumps(base_seed_data))
    VENDOR_RENAME = {
        "Tulsa Beef": "Heartland Prime Meats",
    }
    s = sb.setdefault("settings", {})
    s["property_name"] = "The Grand Meridian Hotel & Convention Center (450 Rooms)"
    s["property_outlets"] = ["Grand Ballrooms & Banquets", "Meridian Grille", "Lobby Espresso Bar", "IRD / Room Service"]
    s["show_setup_wizard"] = False
    s["wizard_gl_confirmed"] = True
    s["wizard_completed"] = True
    s["mtd_actual_food_revenue"] = 196000.0
    s["mtd_actual_cogs"] = 51940.0  # 26.5% vs 31.4% pre-pilot!
    s["monthly_food_revenue_forecast"] = 240000.0

    def _scrub_prop_str(val: str) -> str:
        out = str(val or "")
        for pat, rep in [
            ("DoubleTree / Christie Cookie", "Grand Meridian Pastry Co."),
            ("Marshall Brewing (Tulsa)", "Heartland Craft Brewing"),
            ("Tulsa Beef", "Heartland Prime Meats"),
            ("DOUBLETREE SIGNATURE", "GRAND MERIDIAN SIGNATURE"),
            ("DOUBLETREE", "GRAND MERIDIAN"),
            ("DoubleTree", "Grand Meridian"),
            ("doubletree", "Grand Meridian"),
            ("TULSA LOCAL", "REGIONAL"),
            ("TULSA", "REGIONAL"),
            ("Tulsa", "Meridian"),
            ("tulsa", "Meridian"),
        ]:
            out = out.replace(pat, rep)
        return out

    s["purveyor_tax_matrix"] = {
        _scrub_prop_str(vk): dict(vv)
        for vk, vv in DEFAULT_PURVEYOR_TAX_MATRIX.items()
    }

    for ing in sb.get("ingredients", []):
        ing["vendor"] = _scrub_prop_str(ing.get("vendor", ""))
        ing["brand"] = _scrub_prop_str(ing.get("brand", ""))
        ing["name"] = _scrub_prop_str(ing.get("name", ""))
        ing["vendor_invoice_desc"] = _scrub_prop_str(ing.get("vendor_invoice_desc", ing["name"]))

    sb["beo_pipeline"] = [
        {"beo_number": "51002", "event_name": "Jasper Law Group Kickoff Buffet", "event_date": "Friday, December 11, 2026", "serve_time_str": "8:00 AM", "service_style": "Banquet BEO Buffet", "guaranteed_guests": 95, "price_per_person": 28.0, "av_revenue": 225.0, "status": "Definite"},
        {"beo_number": "51004", "event_name": "Jasper Law Group Executive Luncheon", "event_date": "Friday, December 11, 2026", "serve_time_str": "12:15 PM", "service_style": "Banquet Plated", "guaranteed_guests": 154, "price_per_person": 42.0, "av_revenue": 0.0, "status": "Definite"},
        {"beo_number": "51006", "event_name": "Jasper Law Group Annual Awards Gala", "event_date": "Friday, December 11, 2026", "serve_time_str": "7:30 PM", "service_style": "Banquet Plated", "guaranteed_guests": 405, "price_per_person": 62.0, "av_revenue": 2980.0, "status": "Definite"},
        {"beo_number": "51008", "event_name": "Jasper Law Group Smokehouse Buffet", "event_date": "Saturday, December 12, 2026", "serve_time_str": "12:00 PM", "service_style": "Banquet BEO Buffet", "guaranteed_guests": 220, "price_per_person": 38.0, "av_revenue": 0.0, "status": "Definite"},
        {"beo_number": "51010", "event_name": "Jasper Law Group Entertainment Buffet", "event_date": "Saturday, December 12, 2026", "serve_time_str": "6:30 PM", "service_style": "Banquet BEO Buffet", "guaranteed_guests": 140, "price_per_person": 32.83, "av_revenue": 0.0, "status": "Definite"},
    ]
    s["pilot_roi_ledger"] = {
        "starting_actual_fc_pct": 31.4,
        "day1_theoretical_14d_fc_pct": 23.8,
        "ending_pilot_fc_pct": 26.5,
        "pre_pilot_bar_pour_pct": 22.8,
        "pre_pilot_weekly_chef_admin_hrs": 7.5,
        "salaried_chef_hourly_equiv": 40.87,
        "counters": {
            "price_spikes_caught_dollars": 1842.50,
            "packet_case_consolidation_saved_dollars": 2640.80,
            "ose_quarantined_dollars": 1295.00,
            "inclusive_phantom_rev_stripped_dollars": 7264.80,
            "comp_meals_captured_count": 12,
            "chef_hours_reclaimed": 28.5,
            "packets_processed_count": 4,
            "invoices_committed_count": 11,
        },
        "events_log": [
            {"date": "2026-12-08 09:15", "event_type": "packet_processed", "beo_count": 13, "cover_count": 1310, "spikes_usd": 0.0, "case_saved_usd": 884.20, "ose_usd": 0.0, "phantom_rev_usd": 1843.80, "hours_saved": 3.5, "sig": "demo_pkt_1"},
            {"date": "2026-12-07 14:20", "event_type": "invoice_batch_commit", "beo_count": 0, "cover_count": 0, "spikes_usd": 614.50, "case_saved_usd": 0.0, "ose_usd": 428.00, "phantom_rev_usd": 0.0, "hours_saved": 1.5, "sig": "demo_inv_1"},
        ],
    }
    # Seed a stair-stepped Liquid Whole Egg SKU (+3.0% 6 days ago: $80.00 -> $82.40) so dropping the Demo CSV ($84.87 = +3.0% today, +6.1% / 30d) showcases `📈 CREEP SPIKE` live!
    if not any(str(i.get("sku")) == "USF-EGG-30" for i in sb.get("ingredients", [])):
        sb.setdefault("ingredients", []).append({
            "sku": "USF-EGG-30",
            "birchstreet_id": "BS-7100-01",
            "name": "EGG, WHOLE LIQUID CAGE-FREE PASTEURIZED CARTON",
            "vendor_invoice_desc": "EGG, WHOLE LIQUID CAGE-FREE PASTEURIZED CARTON",
            "vendor": "US Foods",
            "brand": "Glenview Farms",
            "brand_tier": "🏠 US Foods Exclusive",
            "department": "Dairy & Cheese",
            "canonical_family": "Milk, Cream & Yogurt",
            "primal_subgroup": "Fluid Milk & Cream",
            "cut_spec": "Liquid Whole Egg",
            "pack_size_str": "15/2 LB",
            "pricing_mode": "Per Case",
            "price": 82.40,
            "last_price": 80.00,
            "pack_qty": 30.0,
            "pack_unit": "lb",
            "yield_pct": 100.0,
            "spike_alert_pct": 5.0,
            "gl_class": "Food COGS (All Culinary)",
            "gl_code": "7100-01",
            "gl_account_type": "COGS - Food",
            "sku_status": "✅ Active",
            "is_archived": False,
        })
    recent_step_dt = (datetime.now() - timedelta(days=6)).strftime("%Y-%m-%d")
    sb.setdefault("price_history", []).append({
        "date": recent_step_dt,
        "sku": "USF-EGG-30",
        "name": "EGG, WHOLE LIQUID CAGE-FREE PASTEURIZED CARTON",
        "vendor": "US Foods",
        "old_price": 80.00,
        "new_price": 82.40,
        "pct_change": 3.0,
    })
    return sb


class PurePythonLetterPDFCanvas:
    """
    Zero-Dependency Standard-Library PDF 1.4 Writer (US Letter 612 x 792 pt):
    Uses built-in PDF Type1 fonts (Helvetica, Helvetica-Bold, Helvetica-Oblique w/ WinAnsiEncoding)
    so PlateSigma™ generates multi-page 2-column Delphi BEO PDFs on ANY Python version (including Python 3.15!)
    with ZERO external third-party PDF-writer dependency!
    """
    FONT_TAGS = {
        "Helvetica": "/F1",
        "Helvetica-Bold": "/F2",
        "Helvetica-Oblique": "/F3",
    }

    def __init__(self) -> None:
        self.width = 612.0
        self.height = 792.0
        self._pages: List[List[str]] = []
        self._cur_ops: List[str] = []
        self._font_tag = "/F1"
        self._font_size = 10.0

    def setFont(self, font_name: str, size: float) -> None:
        self._font_tag = self.FONT_TAGS.get(font_name, "/F1")
        self._font_size = float(size)

    @staticmethod
    def _escape_pdf_text(text: str) -> str:
        # Encode common Unicode bullets/dashes to WinAnsi octals & escape PDF literals
        s = (
            str(text or "")
            .replace("\\", "\\\\")
            .replace("(", "\\(")
            .replace(")", "\\)")
            .replace("•", "\\225")
            .replace("—", "\\227")
            .replace("–", "\\226")
        )
        return "".join(ch if 32 <= ord(ch) <= 126 or ch == "\\" else " " for ch in s)

    def drawString(self, x: float, y: float, text: str) -> None:
        esc = self._escape_pdf_text(text)
        self._cur_ops.append(
            f"BT {self._font_tag} {self._font_size:g} Tf 1 0 0 1 {float(x):.2f} {float(y):.2f} Tm ({esc}) Tj ET"
        )

    def line(self, x1: float, y1: float, x2: float, y2: float) -> None:
        self._cur_ops.append(f"0.6 w {float(x1):.2f} {float(y1):.2f} m {float(x2):.2f} {float(y2):.2f} l S")

    def rect(self, x: float, y: float, w: float, h: float) -> None:
        self._cur_ops.append(f"{float(x):.2f} {float(y):.2f} {float(w):.2f} {float(h):.2f} re S")

    def showPage(self) -> None:
        self._pages.append(self._cur_ops)
        self._cur_ops = []

    def getvalue(self) -> bytes:
        pages = list(self._pages)
        if self._cur_ops or not pages:
            pages.append(list(self._cur_ops))

        # Object IDs:
        # 1: Catalog, 2: Pages, 3: Font F1 (Helvetica), 4: Font F2 (Helvetica-Bold), 5: Font F3 (Helvetica-Oblique)
        # Page i (0-based): page_obj = 6 + 2*i, content_obj = 7 + 2*i
        objs: Dict[int, bytes] = {}
        objs[1] = b"<< /Type /Catalog /Pages 2 0 R >>"
        objs[3] = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"
        objs[4] = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"
        objs[5] = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Oblique /Encoding /WinAnsiEncoding >>"

        kid_refs: List[str] = []
        for idx, ops in enumerate(pages):
            p_id = 6 + 2 * idx
            c_id = 7 + 2 * idx
            kid_refs.append(f"{p_id} 0 R")
            stream_bytes = ("\n".join(ops) + "\n").encode("latin-1", errors="replace")
            objs[c_id] = (
                f"<< /Length {len(stream_bytes)} >>\nstream\n".encode("ascii")
                + stream_bytes
                + b"endstream"
            )
            objs[p_id] = (
                f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
                f"/Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R >> >> "
                f"/Contents {c_id} 0 R >>"
            ).encode("ascii")

        objs[2] = f"<< /Type /Pages /Kids [{' '.join(kid_refs)}] /Count {len(pages)} >>".encode("ascii")

        max_id = max(objs.keys())
        out = io.BytesIO()
        out.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets: Dict[int, int] = {}
        for oid in range(1, max_id + 1):
            offsets[oid] = out.tell()
            out.write(f"{oid} 0 obj\n".encode("ascii"))
            out.write(objs[oid])
            out.write(b"\nendobj\n")

        xref_pos = out.tell()
        out.write(f"xref\n0 {max_id + 1}\n".encode("ascii"))
        out.write(b"0000000000 65535 f \n")
        for oid in range(1, max_id + 1):
            out.write(f"{offsets[oid]:010d} 00000 n \n".encode("ascii"))
        out.write(
            f"trailer\n<< /Size {max_id + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
        )
        return out.getvalue()


_CACHED_SALES_DEMO_KIT_FILES: Optional[Dict[str, bytes]] = None


def _render_synthetic_delphi_packet_pdf_bytes(hotel_header: str, beo_specs: List[Dict[str, Any]]) -> bytes:
    """Generates a realistic 2-column Delphi-style multi-page PDF packet in pure stdlib Python (zero third-party PDF-writer needed)!"""
    c = PurePythonLetterPDFCanvas()
    w, h = c.width, c.height

    for spec in beo_specs:
        c.setFont("Helvetica-Bold", 12)
        c.drawString(36, h - 38, hotel_header)
        c.drawString(340, h - 38, f"BEO #: {spec['beo_number']} • Page 1 of 1")
        c.setFont("Helvetica", 9.5)
        c.drawString(36, h - 54, "100 Convention Plaza • Banquet Event Order • Group Catering")
        c.drawString(340, h - 54, f"Event Date: {spec['event_date']}")
        c.setFont("Helvetica-Bold", 10)
        c.drawString(36, h - 70, f"Post As: {spec['post_as']}")
        if spec.get("tax_exempt"):
            c.drawString(340, h - 70, "Tax Exemption: True")
        c.line(36, h - 78, w - 36, h - 78)

        if spec.get("sched_line"):
            c.setFont("Helvetica", 9)
            c.drawString(36, h - 94, spec["sched_line"])
        if spec.get("serve_line"):
            c.setFont("Helvetica", 9.5)
            c.drawString(36, h - 110, spec["serve_line"])

        def _wrap_col(txt_line: str, max_chars: int = 44) -> List[str]:
            import textwrap as _tw
            s_ln = str(txt_line or "").strip()
            if len(s_ln) <= max_chars:
                return [s_ln]
            return _tw.wrap(s_ln, width=max_chars, break_long_words=False, break_on_hyphens=False) or [s_ln]

        # Left Column: Menu & Agenda (strictly bounded < x=295pt so pdfplumber 0.51w crop never slices allergens!)
        y_l = h - 134
        c.setFont("Helvetica-Bold", 10.5)
        c.drawString(36, y_l, "Menu")
        y_l -= 16
        c.setFont("Helvetica", 9.5)
        for mln in spec.get("menu_lines", []):
            for w_seg in _wrap_col(mln, 44):
                c.drawString(42, y_l, w_seg)
                y_l -= 13.5

        # Right Column: Beverage, Setup, Audio Visual (strictly bounded within right margin)
        y_r = h - 134
        if spec.get("bev_lines"):
            c.setFont("Helvetica-Bold", 10.5)
            c.drawString(315, y_r, "Beverage")
            y_r -= 16
            c.setFont("Helvetica", 9.5)
            for bln in spec["bev_lines"]:
                for w_seg in _wrap_col(bln, 44):
                    c.drawString(320, y_r, w_seg)
                    y_l_noop = 0
                    y_r -= 13.5
            y_r -= 8

        if spec.get("setup_lines"):
            c.setFont("Helvetica-Bold", 10.5)
            c.drawString(315, y_r, "Setup")
            y_r -= 16
            c.setFont("Helvetica", 9.5)
            for sln in spec["setup_lines"]:
                for w_seg in _wrap_col(sln, 44):
                    c.drawString(320, y_r, w_seg)
                    y_r -= 13.5
            y_r -= 8

        if spec.get("av_lines"):
            c.setFont("Helvetica-Bold", 10.5)
            c.drawString(315, y_r, "Audio Visual")
            y_r -= 16
            c.setFont("Helvetica", 9.5)
            for aln in spec["av_lines"]:
                for w_seg in _wrap_col(aln, 44):
                    c.drawString(320, y_r, w_seg)
                    y_r -= 13.5

        c.setFont("Helvetica-Oblique", 8)
        c.drawString(36, 36, "Your final bill will include a 12.88% Staff Charge, 11.22% House Charge, and 5% Event House Charge plus applicable sales tax.")
        c.showPage()

    return c.getvalue()


def build_sales_demo_kit_files() -> Dict[str, bytes]:
    """
    Generates (and caches in RAM) the 4 real, 100%-synced drag-and-drop files for live Zoom Sales Demos
    (works seamlessly in BOTH Pre-Loaded Mode AND `🎬 Zero-to-Synced Live Demo Mode` starting from `0 SKUs • 0 Recipes`!):
      1) `1_Grand_Meridian_Monday_13_BEO_Packet.pdf` (13-BEO Jasper Law Group Conference Baseline Packet)
      2) `1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf` (Chef-Driven Delta Showcase: Shellfish Allergy on #51004,
         Added Greek Yogurt & Berry Parfait Bar on #51002, Added Chef's Action Pasta Station on #51011, +36 Gala Covers on #51006,
         Cancelled #51009, and Urgent Pop-Up Dinner #51014!)
      3) `2_Grand_Meridian_30Day_Purveyor_Invoices_Spikes_and_OSE.csv` (Full 30-Day Multi-Date Purveyor Invoices across all
         required Banquet/Bar/OS&E SKUs — catches >5% Spikes, 30-Day Stair-Step Eggs Creep `$80.00 -> $82.40 -> $84.87`,
         Short/Out Fries, >=75% Bourbon Single-Bottle vs. Case Swing, Credit Memo & Split Sales Taxes!)
      4) `3_Grand_Meridian_Chef_Master_Banquet_Recipe_Book.xlsx` (Complete Multi-Tab Hotel Banquet & Cocktail Recipe Workbook
         in topological `T2 -> T3` order so 1 click in Tab 5 links 100% of recipes straight to the uploaded 30-Day Invoice SKUs!)
    """
    global _CACHED_SALES_DEMO_KIT_FILES
    if _CACHED_SALES_DEMO_KIT_FILES is not None:
        return _CACHED_SALES_DEMO_KIT_FILES

    import openpyxl

    hotel_hdr = "The Grand Meridian Hotel & Convention Center"
    monday_specs = [
        {"beo_number": "51001", "post_as": "Jasper Law Group War-Room Storage", "event_date": "Friday, December 11, 2026", "sched_line": "Fri, 12/11 7:00 AM - 11:59 PM Storage Boardroom Hold Office 1 1 1 $.00", "menu_lines": ["Remington Suite - 7:00 AM", "No Food Service Requested"], "bev_lines": ["No Beverage Requested"]},
        {"beo_number": "51002", "post_as": "Jasper Law Group Morning Kickoff", "event_date": "Friday, December 11, 2026", "sched_line": "Fri, 12/11 8:00 AM - 9:30 AM Kickoff Keystone Ballroom Crescent 95 0 100 $.00", "serve_line": "Serve Time: 8:00 AM to 9:30 AM", "menu_lines": ["Keystone Ballroom - 8:00 AM", "Breakfast Buffet", "Farm Fresh Scrambled Eggs", "Applewood Smoked Bacon & Country Sausage Links", "Smoked Cheddar Stone-Ground Grits (Banquet Pan)", "95 @ $28.00 per person"], "bev_lines": ["Coffee & Juice Station Included"], "setup_lines": ["Crescent Rounds of 6"], "av_lines": ["1 Unit(s) Podium Wireless Microphone @ $225.00 per day"]},
        {"beo_number": "51003", "post_as": "Jasper Law Group General Session AV", "event_date": "Friday, December 11, 2026", "sched_line": "Fri, 12/11 9:30 AM - 12:00 PM General Session Grand Ballroom Theater 350 350 350 $.00", "menu_lines": ["Grand Ballroom - 9:30 AM", "No Food Service Requested"], "bev_lines": ["No Beverage Requested"], "av_lines": ["1 Package(s) Dual Projection Package @ $1450.00 per item", "4 Unit(s) Wireless Lavalier Microphone @ $225.00 per day"]},
        {"beo_number": "51004", "post_as": "Jasper Law Group Executive Plated Luncheon", "event_date": "Friday, December 11, 2026", "serve_line": "Serve Time: 12:15 PM to 1:45 PM", "menu_lines": ["Council Oak Ballroom - 12:15 PM", "Plated Lunch", "Preset Salad", "Preset Dessert", "Mixed Spring Salad with Berries", "110 Rosemary Honey Pork Loin Carving Station", "44 Cauliflower Steak - Vegetarian (Vegan & Gluten-Free)", "Poached Pear Spice Cake", "154 @ $42.00 per person"], "setup_lines": ["Rounds of 10", "1 table at back with RESERVED Sign (Do not preset Salad/Dessert)"]},
        {"beo_number": "51005", "post_as": "Jasper Law Group Welcome Mixer Bar", "event_date": "Friday, December 11, 2026", "sched_line": "Fri, 12/11 5:30 PM - 7:30 PM Mixer Grand Foyer Reception 350 350 350 $.00", "menu_lines": ["Grand Foyer - 5:30 PM", "No Food Service Requested"], "bev_lines": ["Gold Hosted Bar", "Serve Time: 5:30 PM to 7:30 PM", "4 Bar setups", "4 Bartender Fee @ $150.00 per bartender", "*SPECIALTY DRINKS*", "Woodford Reserve Old Fashioned & Dolce Vita Grapefruit Fizz", "Gold Selections @ $8.50 per drink"]},
        {"beo_number": "51006", "post_as": "Jasper Law Group Annual Partners Gala", "event_date": "Friday, December 11, 2026", "serve_line": "Serve Time: 7:30 PM to 10:30 PM", "menu_lines": ["Grand Ballroom - 7:30 PM", "Plated Dinner", "Preset Salad", "Preset Alternating Desserts", "Baby Arugula & Roasted Pear Salad", "Overnight Braised Beef Short Ribs", "Whipped Garlic Butter Mashed Potatoes & Blistered Green Beans", "Decadent Chocolate Cake", "New York Style Cheesecake", "405 @ $62.00 per person"], "bev_lines": ["Gold Hosted Bar", "Serve Time: 7:30 PM to 10:30 PM", "*SPECIALTY DRINKS*", "Woodford Reserve Old Fashioned & Cosmo", "Gold Selections @ $8.50 per drink"], "setup_lines": ["Rounds of 10"]},
        {"beo_number": "51007", "post_as": "Jasper Law Group Litigators Plated Breakfast", "event_date": "Saturday, December 12, 2026", "serve_line": "Serve Time: 7:30 AM to 9:00 AM", "menu_lines": ["Council Oak Ballroom - 7:30 AM", "Plated Breakfast", "Preset Fruit", "Seasonal Sliced Melon & Berry Cup", "Brioche French Toast & Scrambled Eggs", "Smoked Cheddar Stone-Ground Grits (Banquet Pan)", "112 @ $26.00 per person"], "setup_lines": ["Rounds of 10"]},
        {"beo_number": "51008", "post_as": "Jasper Law Group Smokehouse Luncheon Buffet", "event_date": "Saturday, December 12, 2026", "tax_exempt": True, "serve_line": "Serve Time: 12:00 PM to 2:00 PM", "menu_lines": ["Grand Ballroom - 12:00 PM", "Banquet Buffet", "Rosemary Honey Pork Loin Carving Station", "Pulled Pork Sliders w/ Fries", "Smoked Cheddar Stone-Ground Grits (Banquet Pan)", "Poached Pear Spice Cake", "Menu Notes: 6 Halal / Pork-Free plates requested", "220 @ $38.00 per person"], "setup_lines": ["2 Buffets"]},
        {"beo_number": "51009", "post_as": "Jasper Law Group Deposition Breakout", "event_date": "Saturday, December 12, 2026", "sched_line": "Sat, 12/12 1:30 PM - 5:00 PM Breakout Boardroom Conference 24 24 24 $.00", "menu_lines": ["Boardroom - 1:30 PM", "No Food Service Requested"], "bev_lines": ["No Beverage Requested"]},
        {"beo_number": "51010", "post_as": "Jasper Law Group Entertainment Dinner Buffet", "event_date": "Saturday, December 12, 2026", "serve_line": "Serve Time: 6:30 PM to 9:00 PM", "menu_lines": ["Council Oak Ballroom - 6:30 PM", "Banquet Buffet", "Menu Notes: 4 Meals Complimentary for Performers per contract", "140 @ $46.00 inclusive", "Rosemary Honey Pork Loin Carving Station", "Pulled Pork Sliders w/ Fries", "Smoked Cheddar Stone-Ground Grits (Banquet Pan)", "Poached Pear Spice Cake"], "bev_lines": ["GOLD CASH BAR", "Serve Time: 6:30 PM to 9:00 PM", "*SPECIALTY DRINKS*", "Dolce Vita Grapefruit Fizz", "Gold Selections @ $13.00 per drink"]},
        {"beo_number": "51011", "post_as": "Jasper Law Group VIP Skyline Reception", "event_date": "Saturday, December 12, 2026", "serve_line": "Serve Time: 8:30 PM to 10:30 PM", "menu_lines": ["Skyline Salon - 8:30 PM", "Cocktail Reception", "Artisanal Cheese & Charcuterie Display", "Pulled Pork Sliders w/ Fries", "125 @ $34.00 per person"], "bev_lines": ["Hosted Bar", "Serve Time: 8:30 PM to 10:30 PM", "*SPECIALTY DRINKS*", "Cosmo", "Gold Selections @ $8.50 per drink"]},
        {"beo_number": "51012", "post_as": "Jasper Law Group Managing Partners Dinner", "event_date": "Saturday, December 12, 2026", "serve_line": "Serve Time: 7:00 PM to 9:30 PM", "menu_lines": ["Keystone Ballroom - 7:00 PM", "Plated Dinner", "Preset Salad", "Mixed Spring Salad with Berries", "70 Stuffed Chicken Breast with Feta & Spinach", "14 Blackened Tilapia with Creole Butter", "Poached Pear Spice Cake", "84 @ $54.00 per person"], "setup_lines": ["Rounds of 8"]},
        {"beo_number": "51013", "post_as": "Jasper Law Group Farewell Deli & Brunch Buffet", "event_date": "Sunday, December 13, 2026", "serve_line": "Serve Time: 8:30 AM to 10:30 AM", "menu_lines": ["Grand Ballroom - 8:30 AM", "Breakfast Buffet", "Executive Cold Deli & Croissant Buffet", "Seasonal Sliced Melon & Berry Cup", "Assorted Breakfast Pastries, Croissants & Bagels", "175 @ $30.00 per person"]},
    ]

    thursday_specs = json.loads(json.dumps(monday_specs))
    # 1) Revise #51002 Breakfast Kickoff: Client adds Greek Yogurt & Berry Parfait Bar to breakfast!
    thursday_specs[1]["menu_lines"] = [
        "Keystone Ballroom - 8:00 AM", "Breakfast Buffet",
        "Farm Fresh Scrambled Eggs",
        "Applewood Smoked Bacon & Country Sausage Links",
        "Smoked Cheddar Stone-Ground Grits (Banquet Pan)",
        "Greek Yogurt & Berry Parfait Bar",
        "95 @ $32.00 per person",
    ]
    # 2) Revise #51004 Plated Lunch: Covers 154 -> 172, Serve Time 12:15 -> 12:45, Room Council Oak -> Keystone Ballroom, + NEW Shellfish Allergy!
    thursday_specs[3]["menu_lines"] = [
        "Keystone Ballroom - 12:45 PM", "Plated Lunch", "Preset Salad", "Preset Dessert",
        "Mixed Spring Salad with Berries", "122 Rosemary Honey Pork Loin Carving Station",
        "50 Cauliflower Steak - Vegetarian (Vegan & Gluten-Free, Shellfish Allergy)",
        "Poached Pear Spice Cake", "172 @ $42.00 per person",
    ]
    thursday_specs[3]["serve_line"] = "Serve Time: 12:45 PM to 2:15 PM"
    # 3) Revise #51006 Gala: Covers 405 -> 441 (+36 covers!)
    thursday_specs[5]["menu_lines"][-1] = "441 @ $62.00 per person"
    # 4) Revise #51011 VIP Skyline Reception: Client adds Chef's Action Pasta Station!
    thursday_specs[10]["menu_lines"] = [
        "Skyline Salon - 8:30 PM", "Cocktail Reception",
        "Artisanal Cheese & Charcuterie Display",
        "Pulled Pork Sliders w/ Fries",
        "Chef's Action Pasta Station",
        "125 @ $42.00 per person",
    ]
    # 5) Drop #51009 Breakout (cancelled!)
    thursday_specs = [s for s in thursday_specs if s["beo_number"] != "51009"]
    # 6) Add Brand-New Pop-Up BEO #51014!
    thursday_specs.append({
        "beo_number": "51014",
        "post_as": "Jasper Law Group Urgent Trial Victory Pop-Up Dinner",
        "event_date": "Sunday, December 13, 2026",
        "serve_line": "Serve Time: 6:00 PM to 8:30 PM",
        "menu_lines": [
            "Skyline Salon - 6:00 PM", "Plated Dinner", "Preset Salad",
            "Baby Arugula & Roasted Pear Salad", "Grilled Filet of Beef",
            "Whipped Garlic Butter Mashed Potatoes & Blistered Green Beans",
            "Decadent Chocolate Cake", "64 @ $68.00 per person",
        ],
        "setup_lines": ["Rounds of 8"],
    })

    pdf_mon = _render_synthetic_delphi_packet_pdf_bytes(hotel_hdr, monday_specs)
    pdf_thu = _render_synthetic_delphi_packet_pdf_bytes(hotel_hdr, thursday_specs)

    # Load base seed data to build a 100%-synced 30-Day Multi-Date Invoice CSV + Complete 31-Tab Banquet Recipe Book!
    seed_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "platesigma_seed.json")
    if os.path.exists(seed_path):
        with open(seed_path, "r", encoding="utf-8") as fs:
            raw_seed = json.load(fs)
        sb_ref = build_grand_meridian_sandbox_payload(raw_seed)
    else:
        sb_ref = {"ingredients": [], "sub_recipes": [], "plated_recipes": []}

    sub_names_ordered = [
        "Sweet Brown Sugar BBQ Rub (Layer 1)",
        "Smoked Pulled Pork Shoulder (Layer 2 - Uses Rub)",
        "Spiced Poached Pears & Syrup (Layer 1)",
        "Cabernet Vanilla Demi-Glace (Banquet Batch)",
        "Spinach, Feta & Herb Stuffing (Layer 1)",
    ]
    plated_names_ordered = [
        "Farm Fresh Scrambled Eggs (Banquet Chafer)",
        "Applewood Smoked Bacon & Country Sausage Links",
        "Smoked Cheddar Stone-Ground Grits (Banquet Pan)",
        "Greek Yogurt & Berry Parfait Bar",
        "Seasonal Sliced Melon & Berry Cup",
        "Brioche French Toast & Scrambled Eggs",
        "Bakery Basket: Croissants, Danish & Bagels",
        "Executive Cold Deli & Croissant Buffet",
        "Mixed Spring Salad with Berries",
        "Baby Arugula & Roasted Pear Salad",
        "Rosemary Honey Pork Loin Carving Station",
        "Roasted Cauliflower Steak (Vegan & GF Banquet Spec)",
        "Pulled Pork Sliders w/ Fries",
        "Artisanal Cheese, Charcuterie & Crostini Display",
        "Chef's Action Pasta Station",
        "Overnight Braised Beef Short Ribs",
        "Center-Cut Grilled Filet of Beef w/ Vanilla Demi-Glace",
        "Stuffed Chicken Breast with Feta & Spinach",
        "Blackened Tilapia with Creole Butter",
        "Whipped Garlic Butter Mashed Potatoes & Blistered Green Beans",
        "Poached Pear Spice Cake",
        "Decadent Dark Chocolate Ganache Cake",
        "New York Style Cheesecake w/ Spiced Apples & Berries",
        "Woodford Reserve Old Fashioned (Banquet Spec)",
        "Dolce Vita Grapefruit Fizz (Signature BEO Cocktail)",
        "Cosmopolitan (Banquet Martini Spec)",
    ]

    # Collect every SKU referenced by those 31 recipes + core OS&E / Q-Factor / Demo Audit SKUs!
    req_sku_map: Dict[str, Dict[str, Any]] = {}
    for coll_k, target_names in [("sub_recipes", set(sub_names_ordered)), ("plated_recipes", set(plated_names_ordered))]:
        for r_o in sb_ref.get(coll_k, []):
            if r_o.get("name") in target_names:
                for it in r_o.get("items", []):
                    if it.get("type") == "Ingredient":
                        ing_o = get_ingredient_obj(sb_ref, ing_name=it.get("name", ""), sku=it.get("sku", ""))
                        if ing_o:
                            req_sku_map[str(ing_o["sku"])] = ing_o

    for extra_sk in [
        "657288", "877506", "USF-EGG-30", "5753850", "8801797", "USF-602", "SGWS-8001",
        "USF-NF-901", "USF-NF-902", "USF-NF-903", "SYS-NF-904", "USF-NF-905", "SYS-NF-906",
        "USF-NF-908", "SYS-NF-909", "1449057", "USF-419902", "8656480", "2214096", "8841205", "1104822",
    ]:
        ing_e = get_ingredient_obj(sb_ref, sku=extra_sk)
        if ing_e:
            req_sku_map[extra_sk] = ing_e

    def _csv_safe(txt: str) -> str:
        return str(txt or "").replace(",", " ").replace('"', "").strip()

    # Build 30-Day Multi-Week Purveyor Invoice CSV:
    #   - Week 1 (2026-11-18): Baseline 30-day delivery of all ~66 Banquet, Bar & Non-Food OS&E SKUs (incl. Eggs @ $80.00, Fries @ $34.87, Woodford 6/1L Case @ $238.50)
    #   - Week 2 (2026-11-28): Eggs stair-step #1 (+3.0% to $82.40 — stays under 5% single-invoice radar!)
    #   - Week 4 (2026-12-10): Latest delivery w/ Chicken +10.4% Spike ($72.90), Butter +11.0% Spike ($94.60), Eggs stair-step #2 (+3.0% today -> +6.1% 30-Day CREEP SPIKE @ $84.87!),
    #     Tomato No Change ($57.49), Fries OUT OF STOCK ($0.00), Butter Credit Memo (-$24.50), Woodford Mis-Billed Single Bottle ($39.75 -> -83.3% UOM/SWING HOLD),
    #     Sterno +5.6% Spike ($41.80), and Hinged Clamshells +3.9% Price Update ($66.50)!
    special_wk1_overrides = {
        "USF-EGG-30": 80.00,
        "657288": 66.06,
        "877506": 85.23,
        "5753850": 57.49,
        "8801797": 34.87,
        "USF-602": 126.00,
        "SGWS-8001": 238.50,
        "USF-NF-901": 39.60,
        "USF-NF-902": 64.00,
    }
    csv_lines = [
        "PO Number,Invoice Date,Purveyor,SKU,Item Description,Pack/Size,Pricing Mode,Invoice Price,Ship Status"
    ]
    for sk_id, ing_d in sorted(req_sku_map.items()):
        wk1_p = special_wk1_overrides.get(sk_id, float(ing_d.get("price", 10.0) or 10.0))
        p_mode = ing_d.get("pricing_mode", "Per Case")
        v_nm = _csv_safe(ing_d.get("vendor", "US Foods"))
        i_desc = _csv_safe(ing_d.get("name", ""))
        pk_s = _csv_safe(ing_d.get("pack_size_str", "1/EA"))
        csv_lines.append(f"PO450-1081,2026-11-18,{v_nm},{sk_id},{i_desc},{pk_s},{p_mode},{wk1_p:.2f},SHIPPED")

    # Week 2 Stair-Step #1 on Liquid Whole Eggs (+3.0%: $80.00 -> $82.40)
    csv_lines.append("PO450-1104,2026-11-28,US Foods,USF-EGG-30,EGG WHOLE LIQUID CAGE-FREE PASTEURIZED CARTON,15/2 LB,Per Case,82.40,SHIPPED")

    # Week 4 Delivery (2026-12-10) showcasing every Market-Audit + Price-Creep shield!
    csv_lines.extend([
        "PO450-1142,2026-12-10,US Foods,657288,CHICKEN BREAST SINGLE-LOBE 6 OZ BONELESS-SKINLESS RAW IF FROZEN,48/6 OZ,Per Case,72.90,SHIPPED",
        "PO450-1142,2026-12-10,US Foods,877506,BUTTER SALTED SOLID AA GRADE PAPER WRAPPED REF,36/1 LB,Per Case,94.60,SHIPPED",
        "PO450-1142,2026-12-10,US Foods,USF-EGG-30,EGG WHOLE LIQUID CAGE-FREE PASTEURIZED CARTON,15/2 LB,Per Case,84.87,SHIPPED",
        "PO450-1142,2026-12-10,US Foods,5753850,TOMATO DICED FIRE ROASTED IN JUICE PEELED CANNED,6/#10 CN,Per Case,57.49,SHIPPED",
        "PO450-1142,2026-12-10,US Foods,8801797,POTATO FRENCH-FRY 7/16 STRAIGHT-CUT BATTERED SEASONED SKIN-ON FROZEN,6/5 LB,Per Case,0.00,OUT OF STOCK - SHORTED",
        "PO450-1142,2026-12-10,US Foods,USF-602,UNSALTED BUTTER DAMAGED CASE CREDIT MEMO,36/LB,Per Case,-24.50,CREDIT MEMO",
        "PO450-1142,2026-12-10,Southern Glazer's,SGWS-8001,BOURBON WOODFORD RESERVE MIS-BILLED SINGLE BOTTLE vs CASE,6/1 L,Per Case,39.75,SHIPPED",
        "PO450-1142,2026-12-10,US Foods,USF-NF-901,STERNO CHAFING FUEL 2-HOUR WICK CAN,24/1 EA,Per Case,41.80,SHIPPED",
        "PO450-1142,2026-12-10,US Foods,USF-NF-902,CONTAINER HINGED CLAMSHELL 9X9X3 MOLDED FIBER TO-GO,200/1 EA,Per Case,66.50,SHIPPED",
    ])
    inv_csv_bytes = "\n".join(csv_lines).encode("utf-8")

    # 4) Complete Multi-Tab Excel Master Banquet & Bar Recipe Book (5 House Preps + 26 Banquet/Bar Specs = 31 Populated Tabs!)
    wb = openpyxl.Workbook()
    ws_idx = wb.active
    ws_idx.title = "Index"
    ws_idx.append(["The Grand Meridian Hotel — Master Banquet, Mixology & Prep Recipe Book (Auto-Skipped TOC)"])

    used_sheet_titles: set = {"Index"}

    def _safe_sheet_title(raw_nm: str) -> str:
        cl = re.sub(r"[\\/*?:\[\]]", "", raw_nm).strip()[:31] or "Recipe"
        if cl not in used_sheet_titles:
            used_sheet_titles.add(cl)
            return cl
        base_s = cl[:28]
        n_i = 2
        while f"{base_s}_{n_i}" in used_sheet_titles:
            n_i += 1
        final_s = f"{base_s}_{n_i}"
        used_sheet_titles.add(final_s)
        return final_s

    # Add 5 House Preps (T2) first so parent T3 dishes link to them automatically!
    sub_lookup_sb = {s["name"]: s for s in sb_ref.get("sub_recipes", [])}
    for s_nm in sub_names_ordered:
        s_obj = sub_lookup_sb.get(s_nm)
        if not s_obj:
            continue
        ws = wb.create_sheet(_safe_sheet_title(f"Prep - {s_nm}"))
        ws.append(["Menu Item>", s_obj["name"]])
        ws.append(["Yield>>", f"{s_obj.get('batch_yield_qty', 1.0):g} {s_obj.get('batch_yield_unit', 'oz')}"])
        ws.append(["Amount", "Measure", "INGREDIENT"])
        for it in s_obj.get("items", []):
            ws.append([str(it["qty"]), str(it["unit"]), str(it["name"])])
        ws.append(["Execution:"])
        for p_ln in str(s_obj.get("prep_notes", "1. Combine to spec.")).splitlines():
            if p_ln.strip():
                ws.append([p_ln.strip()])

    # Add all 26 Banquet & Bar Menu Specs (T3) with BEO Aliases!
    plated_lookup_sb = {r["name"]: r for r in sb_ref.get("plated_recipes", [])}
    for p_nm in plated_names_ordered:
        p_obj = plated_lookup_sb.get(p_nm)
        if not p_obj:
            continue
        ws = wb.create_sheet(_safe_sheet_title(p_nm))
        ws.append(["Menu Item>", p_obj["name"]])
        ws.append(["Portions", f"{int(p_obj.get('base_portions', 25))} portions"])
        ws.append(["Menu Price", f"${float(p_obj.get('current_menu_price', 28.0)):.2f}"])
        ws.append(["Cook Time", f"{int(p_obj.get('cook_time_mins', 0))} mins"])
        if p_obj.get("beo_aliases"):
            ws.append(["BEO Aliases", " | ".join(str(a) for a in p_obj["beo_aliases"])])
        ws.append(["Amount", "Measure", "INGREDIENT"])
        for it in p_obj.get("items", []):
            ws.append([str(it["qty"]), str(it["unit"]), str(it["name"])])
        ws.append(["Execution:"])
        for p_ln in str(p_obj.get("prep_notes", "1. Cook to spec and hold >145F.")).splitlines():
            if p_ln.strip():
                ws.append([p_ln.strip()])

    xl_buf = io.BytesIO()
    wb.save(xl_buf)
    xl_bytes = xl_buf.getvalue()

    _CACHED_SALES_DEMO_KIT_FILES = {
        "1_Grand_Meridian_Monday_13_BEO_Packet.pdf": pdf_mon,
        "1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf": pdf_thu,
        "2_Grand_Meridian_30Day_Purveyor_Invoices_Spikes_and_OSE.csv": inv_csv_bytes,
        "3_Grand_Meridian_Chef_Master_Banquet_Recipe_Book.xlsx": xl_bytes,
    }
    return _CACHED_SALES_DEMO_KIT_FILES


def build_sales_demo_kit_zip_bytes() -> bytes:
    """Packages all 4 Grand Meridian Zoom Sales Demo files into a single downloadable `.zip`!"""
    import zipfile

    files_map = build_sales_demo_kit_files()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for fn, b_data in files_map.items():
            zf.writestr(f"Grand_Meridian_Zoom_Demo_Kit/{fn}", b_data)
    buf.seek(0)
    return buf.getvalue()


# ---------------- TAILORABLE, EXPANDABLE & INTERACTIVE KPI CARD DECK ENGINE (v8.9.6) ----------------

def get_food_cost_tier_color(fc_pct: float, is_light_mode: bool = False) -> Dict[str, str]:
    """
    Returns color token & badge for Food Cost % KPIs:
      - FC < 24%:       Gold (+ Gold Star ⭐)
      - 24% <= FC < 27%: Green
      - 27% <= FC <= 30%: Orange
      - FC > 30%:       Red
    """
    v = float(fc_pct or 0.0)
    if v < 24.0:
        return {"tier": "gold", "color": "#B45309" if is_light_mode else "#FBBF24", "badge": "⭐", "label": "Gold Star (<24%)"}
    if v < 27.0:
        return {"tier": "green", "color": "#15803D" if is_light_mode else "#34D399", "badge": "", "label": "Target Zone (24–27%)"}
    if v <= 30.0:
        return {"tier": "orange", "color": "#C2410C" if is_light_mode else "#FB923C", "badge": "", "label": "Watch Zone (27–30%)"}
    return {"tier": "red", "color": "#DC2626" if is_light_mode else "#F87171", "badge": "", "label": "Alert (>30%)"}


EXEC_CMD_KPI_CATALOG: Dict[str, Dict[str, str]] = {
    "mtd_fc_pct": {"title": "🍽️ MTD Actual Food Cost %", "category": "Food Cost & Margin"},
    "mtd_cushion": {"title": "💰 MTD P&L Budget Cushion ($)", "category": "Food Cost & Margin"},
    "mom_fc_trend": {"title": "📉 MoM Food Cost % Trend", "category": "Trends & Benchmarks"},
    "purveyor_spend": {"title": "🚚 Purveyor $ Spend Breakdown", "category": "Purchasing & Vendors"},
    "horizon_covers": {"title": "📅 14-Day Event Horizon Covers", "category": "Banquet Pipeline"},
    "horizon_food_rev": {"title": "📈 14-Day Projected Food Revenue", "category": "Banquet Pipeline"},
    "bar_pour_bench": {"title": "🍸 Bar Catalog & Avg Pour Cost %", "category": "Beverage & Bar"},
    "spikes_caught": {"title": "🚨 >5% Purveyor Spikes Caught ($)", "category": "Verified Pilot ROI"},
    "ose_quarantined": {"title": "📦 Non-Food OS&E Quarantined ($)", "category": "Verified Pilot ROI"},
    "chef_hrs_saved": {"title": "👨‍🍳 Chef Desk Hours Reclaimed", "category": "Verified Pilot ROI"},
    "pantry_sku_readiness": {"title": "🥫 Confirmed vs. Unmatched SKUs", "category": "Kitchen Readiness"},
    "sigmatree_active_specs": {"title": "🌳 SigmaTree™ Active Specs", "category": "Kitchen Readiness"},
    "beo_mapping_readiness": {"title": "🔭 BEOs 100% Mapped", "category": "Kitchen Readiness"},
    "gpo_contract_pct": {"title": "✅ Avendra / GPO Contract %", "category": "Kitchen Readiness"},
}

DEFAULT_EXEC_CMD_KPI_DECK: List[str] = [
    "mtd_fc_pct",
    "mtd_cushion",
    "horizon_covers",
    "horizon_food_rev",
]

DEFAULT_EXEC_CMD_ROW2_KPI_DECK: List[str] = [
    "pantry_sku_readiness",
    "sigmatree_active_specs",
    "beo_mapping_readiness",
    "gpo_contract_pct",
]

ORDER_GUIDE_KPI_CATALOG: Dict[str, Dict[str, str]] = {
    "verified_fc_pct": {"title": "🍽️ Verified Food Cost % (GL 7100)", "category": "Food Cost & Margin"},
    "bar_pour_pct": {"title": "🍸 Bar Pour Cost % (GL 7110)", "category": "Beverage & Bar"},
    "menu_coverage": {"title": "🎯 Menu Mapping Coverage", "category": "Accuracy & Mapping"},
    "chafer_linen_ose": {"title": "🔥 Chafer Fuel & Linen OS&E", "category": "Non-Food & OS&E"},
    "master_po_total": {"title": "📦 Consolidated Master PO ($)", "category": "Purchasing & Vendors"},
    "top_purveyor_po": {"title": "🚚 Top Purveyor $ Spend on PO", "category": "Purchasing & Vendors"},
    "case_rounding_saved": {"title": "💰 Pre-Rounding Case Savings ($)", "category": "Purchasing & Vendors"},
    "mom_fc_vs_packet": {"title": "📉 Packet FC% vs. Prior-Month Baseline", "category": "Trends & Benchmarks"},
    "net_fb_contribution": {"title": "💵 Packet Net F&B Contribution ($)", "category": "Food Cost & Margin"},
}

DEFAULT_ORDER_GUIDE_KPI_DECK: List[str] = [
    "verified_fc_pct",
    "bar_pour_pct",
    "menu_coverage",
    "chafer_linen_ose",
    "master_po_total",
]

SINGLE_BEO_KPI_CATALOG: Dict[str, Dict[str, str]] = {
    "culinary_fc_pct": {"title": "🍽️ Culinary Food Cost % (GL 7100)", "category": "Food Cost & Margin"},
    "bar_pour_pct": {"title": "🍸 Bar Pour Cost % (GL 7110)", "category": "Beverage & Bar"},
    "chafer_linen_ose": {"title": "🔥 Chafer Fuel & Linen OS&E", "category": "Non-Food & OS&E"},
    "direct_cost_margin": {"title": "💵 Combined Direct Cost & Net Margin", "category": "Food Cost & Margin"},
    "birchstreet_po_total": {"title": "📦 Consolidated BirchStreet PO ($)", "category": "Purchasing & Vendors"},
    "top_purveyor_po": {"title": "🚚 Top Purveyor $ Spend on Event PO", "category": "Purchasing & Vendors"},
    "event_fc_vs_prior_mo": {"title": "📉 Event FC% vs. Prior-Month Baseline", "category": "Trends & Benchmarks"},
    "cost_per_cover": {"title": "🍖 Direct Cost per Guest Cover ($/Cover)", "category": "Food Cost & Margin"},
}

DEFAULT_SINGLE_BEO_KPI_DECK: List[str] = [
    "culinary_fc_pct",
    "bar_pour_pct",
    "chafer_linen_ose",
    "direct_cost_margin",
    "birchstreet_po_total",
]


def _resolve_deck_catalog_and_defaults(deck_name: str) -> Tuple[Dict[str, Dict[str, str]], List[str]]:
    if deck_name == "exec_cmd":
        return EXEC_CMD_KPI_CATALOG, DEFAULT_EXEC_CMD_KPI_DECK
    if deck_name == "exec_cmd_row2":
        return EXEC_CMD_KPI_CATALOG, DEFAULT_EXEC_CMD_ROW2_KPI_DECK
    if deck_name == "order_guide_single":
        return SINGLE_BEO_KPI_CATALOG, DEFAULT_SINGLE_BEO_KPI_DECK
    return ORDER_GUIDE_KPI_CATALOG, DEFAULT_ORDER_GUIDE_KPI_DECK


def get_active_kpi_deck(db_data: Dict[str, Any], deck_name: str) -> List[str]:
    """Returns the user's customized KPI card list for `exec_cmd` (4 slots), `order_guide` (5 slots), or `order_guide_single` (5 slots)."""
    catalog, defaults = _resolve_deck_catalog_and_defaults(deck_name)
    s = db_data.setdefault("settings", {})
    decks = s.setdefault("custom_kpi_decks", {})
    saved = decks.get(deck_name)
    if not isinstance(saved, list) or len(saved) != len(defaults):
        decks[deck_name] = list(defaults)
        return list(defaults)
    cleaned = [k if k in catalog else defaults[i] for i, k in enumerate(saved)]
    decks[deck_name] = cleaned
    return cleaned


def set_kpi_deck_slot(db_data: Dict[str, Any], deck_name: str, slot_index: int, new_kpi_id: str) -> List[str]:
    """Swaps a single KPI card slot in `exec_cmd`, `order_guide`, or `order_guide_single` and persists it in `settings['custom_kpi_decks']`."""
    catalog, _ = _resolve_deck_catalog_and_defaults(deck_name)
    deck = list(get_active_kpi_deck(db_data, deck_name))
    if 0 <= int(slot_index) < len(deck) and new_kpi_id in catalog:
        deck[int(slot_index)] = new_kpi_id
        db_data.setdefault("settings", {}).setdefault("custom_kpi_decks", {})[deck_name] = deck
    return deck


def apply_popup_event_to_executive_kpis(
    db_data: Dict[str, Any],
    event_name: str,
    covers: int,
    price_per_guest: float,
    est_fc_pct: float = 25.0,
    apply_to_mtd: bool = True,
    add_to_14d_pipeline: bool = True,
) -> Dict[str, Any]:
    """
    1-Click Pop-Up Banquet Updater (e.g., 150-person Saturday Prime Rib Station Pop-Up):
      - Calculates exact added Food Revenue (`covers * price_per_guest`) and Est. Food COGS (`rev * est_fc_pct%`).
      - Live-updates `mtd_actual_food_revenue` & `mtd_actual_cogs` and/or adds a Definite Pop-Up BEO to `beo_pipeline`!
    """
    s = db_data.setdefault("settings", {})
    cov = max(1, int(covers or 1))
    pp = max(0.0, float(price_per_guest or 0.0))
    fc = max(0.0, min(100.0, float(est_fc_pct or 0.0)))
    added_rev = round(cov * pp, 2)
    added_cogs = round(added_rev * (fc / 100.0), 2)

    if apply_to_mtd:
        s["mtd_actual_food_revenue"] = round(float(s.get("mtd_actual_food_revenue", 42500.0) or 0.0) + added_rev, 2)
        s["mtd_actual_cogs"] = round(float(s.get("mtd_actual_cogs", 11200.0) or 0.0) + added_cogs, 2)

    new_beo_num = ""
    if add_to_14d_pipeline:
        pipe = db_data.setdefault("beo_pipeline", [])
        new_beo_num = f"POP-{101 + len(pipe)}"
        pipe.append({
            "beo_number": new_beo_num,
            "event_name": (str(event_name or "").strip() or "Pop-Up Banquet Add-On"),
            "event_date": (datetime.now() + timedelta(days=2)).strftime("%A, %B %d, %Y"),
            "serve_time_str": "6:30 PM",
            "service_style": "Banquet Carving / Action Station",
            "guaranteed_guests": cov,
            "price_per_person": pp,
            "av_revenue": 0.0,
            "status": "Definite (Pop-Up)",
            "dietary_badges": [],
            "is_archived": False,
        })

    return {
        "added_covers": cov,
        "added_revenue": added_rev,
        "added_cogs": added_cogs,
        "new_mtd_revenue": float(s.get("mtd_actual_food_revenue", 0.0)),
        "new_mtd_cogs": float(s.get("mtd_actual_cogs", 0.0)),
        "new_beo_number": new_beo_num,
    }


def compute_purveyor_catalog_spend_breakdown(db_data: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Aggregates active Vault SKU pack values & SKU counts by Purveyor for drill-down inspection."""
    by_v: Dict[str, Dict[str, Any]] = {}
    for ing in db_data.get("ingredients", []):
        if bool(ing.get("is_archived", False)):
            continue
        pr = float(ing.get("price", 0.0) or 0.0)
        if pr <= 0:
            continue
        vn = str(ing.get("vendor", "Other")).strip() or "Other"
        slot = by_v.setdefault(vn, {"Purveyor": vn, "Active SKUs": 0, "Unit Pack Sum ($)": 0.0})
        slot["Active SKUs"] += 1
        slot["Unit Pack Sum ($)"] = round(slot["Unit Pack Sum ($)"] + pr, 2)
    rows = sorted(by_v.values(), key=lambda r: -r["Unit Pack Sum ($)"])
    tot = sum(r["Unit Pack Sum ($)"] for r in rows) or 1.0
    for r in rows:
        r["Share %"] = f"{(r['Unit Pack Sum ($)'] / tot * 100.0):.1f}%"
    return rows


def compute_exec_command_kpi_card(
    db_data: Dict[str, Any],
    kpi_id: str,
    roi_sum: Optional[Dict[str, Any]] = None,
    active_packet_po_subtotals: Optional[Dict[str, float]] = None,
    readiness: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Computes native `st.metric` fields + inline editable factors & drill-down details for any `EXEC_CMD_KPI_CATALOG` card."""
    s = db_data.get("settings", {})
    corp_bud = float(s.get("corporate_budget_fc_pct", 28.0) or 28.0)
    chef_goal = float(s.get("chef_goal_fc_pct", 25.0) or 25.0)
    mtd_rev = float(s.get("mtd_actual_food_revenue", 42500.0) or 0.0)
    mtd_cogs = float(s.get("mtd_actual_cogs", 11200.0) or 0.0)
    mtd_fc = (mtd_cogs / mtd_rev * 100.0) if mtd_rev > 0 else 0.0
    bud_cap = mtd_rev * (corp_bud / 100.0)
    cushion = bud_cap - mtd_cogs

    roi = roi_sum or get_pilot_roi_telemetry_summary(db_data)
    prior_mo_fc = float(s.get("prior_month_actual_fc_pct", roi.get("starting_actual_fc_pct", 31.2)) or 31.2)
    active_pipe = [b for b in db_data.get("beo_pipeline", []) if not bool(b.get("is_archived", False))]
    tot_cov = sum(int(b.get("guaranteed_guests", 0)) for b in active_pipe)
    tot_f_rev = sum(float(b.get("guaranteed_guests", 0)) * float(b.get("price_per_person", 0.0)) for b in active_pipe)

    if kpi_id == "mtd_fc_pct":
        diff_vs_goal = round(mtd_fc - chef_goal, 1)
        return {
            "kpi_id": kpi_id,
            "label": "MTD Actual Food Cost %",
            "value": f"{mtd_fc:.1f}%",
            "fc_pct_for_color": round(mtd_fc, 2),
            "delta": f"{diff_vs_goal:+.1f}% vs {chef_goal:.1f}% Goal (Budget {corp_bud:.1f}%)",
            "delta_color": "inverse",
            "help": "Month-to-date Actual Food COGS ÷ Actual Food Revenue. Expand below to edit MTD numbers, targets, or log a Pop-Up Event!",
            "editable_mode": "mtd_and_popup",
            "detail_rows": [
                {"Metric": "MTD Food Revenue", "Value": f"${mtd_rev:,.2f}"},
                {"Metric": "MTD Actual Food COGS", "Value": f"${mtd_cogs:,.2f}"},
                {"Metric": "Chef Goal / Corp Budget", "Value": f"{chef_goal:.1f}% / {corp_bud:.1f}%"},
            ],
        }
    if kpi_id == "mtd_cushion":
        return {
            "kpi_id": kpi_id,
            "label": "MTD P&L Budget Cushion",
            "value": f"${cushion:+,.0f}",
            "delta": f"COGS ${mtd_cogs:,.0f} vs ${bud_cap:,.0f} Cap",
            "delta_color": "off" if cushion == 0 else "normal",
            "help": "Allowed Food COGS at Corporate Budget % minus Actual MTD Food COGS. Expand below to adjust MTD actuals or add a Pop-Up Event!",
            "editable_mode": "mtd_and_popup",
            "detail_rows": [
                {"Metric": f"Budget COGS Cap ({corp_bud:.1f}%)", "Value": f"${bud_cap:,.2f}"},
                {"Metric": "Actual MTD COGS", "Value": f"${mtd_cogs:,.2f}"},
                {"Metric": "Net P&L Cushion", "Value": f"${cushion:+,.2f}"},
            ],
        }
    if kpi_id == "mom_fc_trend":
        mom_delta_pts = round(mtd_fc - prior_mo_fc, 1)
        mom_bps = int(round((prior_mo_fc - mtd_fc) * 100))
        return {
            "kpi_id": kpi_id,
            "label": "MoM Food Cost % Trend",
            "value": f"{mtd_fc:.1f}%",
            "delta": f"{mom_delta_pts:+.1f} pts vs Prior Mo ({prior_mo_fc:.1f}% • {mom_bps:+d} bps)",
            "delta_color": "inverse",
            "help": "Month-over-Month Food Cost % trajectory comparing Prior-Month Actual FC% against current MTD FC%.",
            "editable_mode": "mom_baseline",
            "detail_rows": [
                {"Metric": "Prior-Month Actual FC %", "Value": f"{prior_mo_fc:.1f}%"},
                {"Metric": "Current MTD Food Cost %", "Value": f"{mtd_fc:.1f}%"},
                {"Metric": "Basis Points Recovered", "Value": f"{mom_bps:+d} bps"},
            ],
        }
    if kpi_id == "purveyor_spend":
        if active_packet_po_subtotals:
            s_items = sorted(active_packet_po_subtotals.items(), key=lambda kv: -kv[1])
            tot_po = sum(v for _, v in s_items)
            top_vn, top_amt = s_items[0] if s_items else ("None", 0.0)
            return {
                "kpi_id": kpi_id,
                "label": "Purveyor PO Spend ($)",
                "value": f"${tot_po:,.0f}",
                "delta": f"Top: {top_vn} (${top_amt:,.0f}) • {len(s_items)} Vendors",
                "delta_color": "off",
                "help": "Live Purveyor $ breakdown from your active Order Guide!",
                "editable_mode": "",
                "detail_rows": [{"Purveyor": vn, "Est. PO ($)": f"${amt:,.2f}"} for vn, amt in s_items],
            }
        cat_rows = compute_purveyor_catalog_spend_breakdown(db_data)
        top_r = cat_rows[0] if cat_rows else {"Purveyor": "None", "Unit Pack Sum ($)": 0.0, "Active SKUs": 0}
        return {
            "kpi_id": kpi_id,
            "label": "Purveyor Catalog Mix",
            "value": f"{len(cat_rows)} Vendors",
            "delta": f"Top: {top_r['Purveyor']} ({top_r['Active SKUs']} SKUs)",
            "delta_color": "off",
            "help": "Active Purveyor SKU & pack-value distribution.",
            "editable_mode": "",
            "detail_rows": cat_rows[:6],
        }
    if kpi_id == "horizon_covers":
        return {
            "kpi_id": kpi_id,
            "label": "14-Day Event Horizon Covers",
            "value": f"{tot_cov:,}",
            "delta": f"{len(active_pipe)} Active Event(s)",
            "delta_color": "off",
            "help": "Guaranteed guest covers across active Definite & Tentative BEOs. Expand below to log a Pop-Up Event!",
            "editable_mode": "pipeline_popup",
            "detail_rows": [
                {"BEO": f"#{b.get('beo_number')}", "Event": str(b.get("event_name", ""))[:22], "Covers": int(b.get("guaranteed_guests", 0))}
                for b in active_pipe[:6]
            ],
        }
    if kpi_id == "horizon_food_rev":
        avg_pp = (tot_f_rev / tot_cov) if tot_cov > 0 else 0.0
        return {
            "kpi_id": kpi_id,
            "label": "14-Day Projected Food Rev",
            "value": f"${tot_f_rev:,.0f}",
            "delta": f"Avg ${avg_pp:.2f}/Cover • Definite + Tentative",
            "delta_color": "off",
            "help": "Projected net banquet food revenue across active pipeline BEOs. Expand below to log a 150-cover Prime Rib Pop-Up!",
            "editable_mode": "pipeline_popup",
            "detail_rows": [
                {"BEO": f"#{b.get('beo_number')}", "Covers": int(b.get("guaranteed_guests", 0)), "Food Rev": f"${int(b.get('guaranteed_guests', 0)) * float(b.get('price_per_person', 0)):,.0f}"}
                for b in active_pipe[:6]
            ],
        }
    if kpi_id == "bar_pour_bench":
        bar_ings = [i for i in db_data.get("ingredients", []) if str(i.get("department", "")).startswith("Bar:") and not bool(i.get("is_archived", False))]
        pcts = []
        for bi in bar_ings:
            fam = bi.get("canonical_family", "")
            dp = 5.0 if "Wine" in fam else (12.0 if "Beer" in fam or "Seltzer" in fam else 1.5)
            ds = 8.50 if "Wine" in fam else (7.00 if "Domestic" in fam or "Keg" in fam else 10.50)
            pm = calculate_mixology_pour_metrics(db_data, bi["name"], pour_fl_oz=dp, sell_price=ds)
            if pm["pour_cost_pct"] > 0:
                pcts.append(pm["pour_cost_pct"])
        avg_pour = (sum(pcts) / len(pcts)) if pcts else 0.0
        return {
            "kpi_id": kpi_id,
            "label": "Bar Catalog Avg Pour %",
            "value": f"{avg_pour:.1f}%",
            "delta": f"{len(bar_ings)} Active Bar SKUs ({s.get('bar_poured_yield_pct', 95):g}% Yield)",
            "delta_color": "off",
            "help": "Average theoretical pour cost % across active spirits, wine & beer SKUs.",
            "editable_mode": "bar_yield_factor",
            "detail_rows": [
                {"Metric": "Active Bar SKUs", "Value": str(len(bar_ings))},
                {"Metric": "Poured Bar Spill Yield", "Value": f"{float(s.get('bar_poured_yield_pct', 95)):.1f}%"},
                {"Metric": "Avg Theoretical Pour %", "Value": f"{avg_pour:.1f}%"},
            ],
        }
    if kpi_id == "spikes_caught":
        return {
            "kpi_id": kpi_id,
            "label": ">5% Price Spikes Caught",
            "value": f"${roi['counters']['price_spikes_caught_dollars']:,.2f}",
            "delta": f"{roi['counters']['invoices_committed_count']} Invoice Batch(es) Audited",
            "delta_color": "normal",
            "help": "Cumulative purveyor price spikes & 30-day stair-step creep caught on invoice commit.",
            "editable_mode": "",
            "detail_rows": [
                {"SKU": h.get("sku", ""), "Item": str(h.get("name", ""))[:20], "Δ %": f"{float(h.get('pct_change', 0)):+.1f}%"}
                for h in db_data.get("price_history", [])[-5:]
            ] or [{"Info": "Commit an invoice batch in Invoice Scanner to log price changes."}],
        }
    if kpi_id == "ose_quarantined":
        nf_cnt = sum(1 for i in db_data.get("ingredients", []) if is_non_food_item(i))
        _gl_p = get_property_primary_gl_codes(db_data)
        _f_gl = _gl_p["food_gl_code"]
        return {
            "kpi_id": kpi_id,
            "label": f"OS&E Stripped from GL {_f_gl}",
            "value": f"${roi['counters']['ose_quarantined_dollars']:,.2f}",
            "delta": f"{nf_cnt} Non-Food SKUs Quarantined",
            "delta_color": "normal",
            "help": f"Sterno, paper, gloves & chemicals routed to OS&E GLs instead of polluting Food Cost % (GL {_f_gl}).",
            "editable_mode": "",
            "detail_rows": [
                {"Metric": f"Quarantined Out of GL {_f_gl}", "Value": f"${roi['counters']['ose_quarantined_dollars']:,.2f}"},
                {"Metric": "Active OS&E Vault SKUs", "Value": str(nf_cnt)},
            ],
        }
    if kpi_id in ("pantry_sku_readiness", "sigmatree_active_specs", "beo_mapping_readiness", "gpo_contract_pct"):
        rd = readiness or compute_kitchen_pantry_and_beo_readiness(db_data)
        if kpi_id == "pantry_sku_readiness":
            return {
                "kpi_id": kpi_id,
                "label": "🥫 Confirmed vs. Unmatched SKUs",
                "value": f"{rd['confirmed_skus']} Priced • {rd['unmatched_skus']} $0/Unlinked",
                "delta": "",
                "delta_color": "off",
                "help": "Priced Pantry SKUs vs. unlinked/$0 SKUs needing an invoice price.",
                "editable_mode": "",
                "detail_rows": [
                    {"Metric": "Priced Food & Bar SKUs", "Value": str(rd["confirmed_skus"])},
                    {"Metric": "Unpriced / Missing SKUs", "Value": str(rd["unmatched_skus"])},
                ],
            }
        if kpi_id == "sigmatree_active_specs":
            return {
                "kpi_id": kpi_id,
                "label": "🌳 SigmaTree™ Active Specs",
                "value": f"{rd['total_recipes']} Total ({rd['plated_count']} T3 • {rd['sub_recipe_count']} T2)",
                "delta": "",
                "delta_color": "off",
                "help": "Active Menu Specs (T3) and House Preps (T2) in SigmaTree™.",
                "editable_mode": "",
                "detail_rows": [
                    {"Metric": "T3 Menu Dishes & Drinks", "Value": str(rd["plated_count"])},
                    {"Metric": "T2 House Preps (Sauces/Rubs)", "Value": str(rd["sub_recipe_count"])},
                ],
            }
        if kpi_id == "beo_mapping_readiness":
            return {
                "kpi_id": kpi_id,
                "label": "🔭 BEOs 100% Mapped",
                "value": f"{rd['beo_100_mapped']} / {rd['beo_total']} BEOs",
                "delta": "",
                "delta_color": "off",
                "help": "Active packet BEOs with 100% of menu lines mapped to SigmaTree™ specs.",
                "editable_mode": "",
                "detail_rows": [
                    {"Metric": "100% Mapped BEOs", "Value": str(rd["beo_100_mapped"])},
                    {"Metric": "Total Active BEOs", "Value": str(rd["beo_total"])},
                ],
            }
        return {
            "kpi_id": kpi_id,
            "label": "✅ Avendra / GPO Contract %",
            "value": f"{rd['gpo_compliance_pct']:.1f}% On-Contract",
            "delta": "",
            "delta_color": "off",
            "help": "Percentage of active Pantry SKUs covered under Avendra / GPO contracted pricing.",
            "editable_mode": "",
            "detail_rows": [
                {"Metric": "GPO Contract Compliance", "Value": f"{rd['gpo_compliance_pct']:.1f}%"},
            ],
        }
    return {
        "kpi_id": "chef_hrs_saved",
        "label": "Chef Desk Hours Reclaimed",
        "value": f"{roi['counters']['chef_hours_reclaimed']:.1f} hrs",
        "delta": f"${roi['reclaimed_labor_dollars']:,.0f} Salaried Value",
        "delta_color": "normal",
        "help": "Estimated Executive Chef desk hours reclaimed across automated BEO packets & invoice audits.",
        "editable_mode": "",
        "detail_rows": [
            {"Metric": "Packets Consolidated", "Value": str(roi["counters"]["packets_processed_count"])},
            {"Metric": "Invoice Batches Audited", "Value": str(roi["counters"]["invoices_committed_count"])},
            {"Metric": "Labor Equiv (@ $40.87/hr)", "Value": f"${roi['reclaimed_labor_dollars']:,.2f}"},
        ],
    }


def compute_packet_order_guide_kpi_card(
    db_data: Dict[str, Any],
    pkt_res: Dict[str, Any],
    kpi_id: str,
) -> Dict[str, Any]:
    """Computes native `st.metric` fields + inline editable factors & drill-down rows for `ORDER_GUIDE_KPI_CATALOG`."""
    s = db_data.get("settings", {})
    prior_mo_fc = float(s.get("prior_month_actual_fc_pct", ensure_pilot_roi_ledger(db_data).get("starting_actual_fc_pct", 31.2)) or 31.2)
    food_warn = " ⚠️" if pkt_res.get("flagged_incomplete_food_dishes") else ""
    bev_warn = " ⚠️" if (pkt_res.get("flagged_incomplete_bev_dishes") or pkt_res.get("packet_unmapped_bev_lines", 0) > 0) else ""
    _gl_pkt = get_property_primary_gl_codes(db_data)
    _f_gl_p = _gl_pkt["food_gl_code"]
    _b_gl_p = _gl_pkt["bev_gl_code"]

    if kpi_id == "verified_fc_pct":
        if pkt_res["total_food_beo_count"] == 0:
            lbl, val, dlt, dc = "🍽️ Verified Food Cost %", "— (Bar Only)", "$0.00 Food Revenue", "off"
        elif pkt_res["verified_food_fc_pct"] is not None:
            lbl = f"🍽️ Verified Food Cost %{food_warn}"
            val = f"{pkt_res['verified_food_fc_pct']:.1f}%{food_warn}"
            dlt = (
                f"{pkt_res['fully_mapped_food_beo_count']}/{pkt_res['total_food_beo_count']} Mapped (Raw {pkt_res['raw_packet_food_fc_pct']:.1f}%)"
                if not pkt_res["is_packet_food_fully_mapped"]
                else f"GL {_f_gl_p}: ${pkt_res['total_food_cogs']:,.0f} / ${pkt_res['total_food_revenue']:,.0f}"
            )
            dc = "off"
        else:
            lbl = "🍽️ Verified Food Cost % ⚠️"
            val = "Pending Map ⚠️"
            dlt = f"0/{pkt_res['total_food_beo_count']} Mapped (Raw {pkt_res['raw_packet_food_fc_pct']:.1f}%)"
            dc = "off"
        return {
            "kpi_id": kpi_id,
            "label": lbl,
            "value": val,
            "fc_pct_for_color": round(float(pkt_res["verified_food_fc_pct"]), 2) if (pkt_res["total_food_beo_count"] > 0 and pkt_res["verified_food_fc_pct"] is not None) else None,
            "delta": dlt,
            "delta_color": dc,
            "help": f"Pure Culinary Food COGS (GL {_f_gl_p}) ÷ Food Revenue on 100%-mapped BEOs. Expand below to edit Buffet Buffer % & Dual-Protein Split %!",
            "editable_mode": "packet_food_factors",
            "detail_rows": [
                {"Metric": f"Verified Food COGS (GL {_f_gl_p})", "Value": f"${pkt_res['verified_food_cogs']:,.2f}"},
                {"Metric": "Verified Food Revenue", "Value": f"${pkt_res['verified_food_revenue']:,.2f}"},
                {"Metric": "100%-Mapped Food BEOs", "Value": f"{pkt_res['fully_mapped_food_beo_count']} of {pkt_res['total_food_beo_count']}"},
            ],
        }

    if kpi_id == "bar_pour_pct":
        if pkt_res["total_bev_revenue"] > 0 or pkt_res["total_bev_cogs"] > 0:
            shown_bp = (
                pkt_res["costed_bev_pour_pct"]
                if (pkt_res["costed_bev_pour_pct"] is not None and pkt_res["costed_bev_revenue"] < pkt_res["total_bev_revenue"])
                else pkt_res["packet_bev_pour_pct"]
            )
            lbl = f"🍸 Bar Pour Cost %{bev_warn}"
            val = f"{shown_bp:.1f}%{bev_warn}" if pkt_res["total_bev_cogs"] > 0 else "0.0% (Open Tier)"
            dlt = f"GL {_b_gl_p}: ${pkt_res['total_bev_cogs']:,.0f} / ${pkt_res['total_bev_revenue']:,.0f}"
        else:
            lbl, val, dlt = "🍸 Bar Pour Cost %", "— (No Bar)", f"$0.00 Bar COGS (GL {_b_gl_p})"
        return {
            "kpi_id": kpi_id,
            "label": lbl,
            "value": val,
            "delta": dlt,
            "delta_color": "off",
            "help": f"Pure Beverage / Mixology COGS (GL {_b_gl_p}) ÷ Projected Bar Revenue. Expand below to adjust Poured Bar Yield %!",
            "editable_mode": "bar_yield_factor",
            "detail_rows": [
                {"Metric": f"Bar Pour COGS (GL {_b_gl_p})", "Value": f"${pkt_res['total_bev_cogs']:,.2f}"},
                {"Metric": "Projected Bar Revenue", "Value": f"${pkt_res['total_bev_revenue']:,.2f}"},
                {"Metric": "Active Bar BEOs", "Value": str(pkt_res["active_bar_beo_count"])},
            ],
        }

    if kpi_id == "menu_coverage":
        cov_ic = "✅" if pkt_res["is_packet_food_fully_mapped"] and pkt_res["packet_unmapped_bev_lines"] == 0 else "⚠️"
        return {
            "kpi_id": kpi_id,
            "label": "🎯 Menu Mapping Coverage",
            "value": f"{cov_ic} {pkt_res['packet_menu_coverage_pct']:.0f}% ({pkt_res['packet_total_mapped_lines']}/{pkt_res['packet_total_menu_lines']})",
            "delta": f"{pkt_res['fully_mapped_food_beo_count']}/{pkt_res['total_food_beo_count']} Food BEOs 100% Mapped",
            "delta_color": "off",
            "help": "Share of BEO culinary & specialty drink lines linked to priced SigmaTree™ recipes.",
            "editable_mode": "",
            "detail_rows": [
                {"Metric": "Mapped Culinary Lines", "Value": f"{pkt_res['packet_mapped_food_lines']} / {pkt_res['packet_total_food_lines']}"},
                {"Metric": "Mapped Bar / Drink Lines", "Value": f"{pkt_res['packet_mapped_bev_lines']} / {pkt_res['packet_total_bev_lines']}"},
                {"Metric": "Unmapped Unique Phrases", "Value": str(len(pkt_res["unmapped_summary"]))},
            ],
        }

    if kpi_id == "chafer_linen_ose":
        return {
            "kpi_id": kpi_id,
            "label": "🔥 Chafer Fuel & Linen",
            "value": f"${pkt_res['total_ose_cost']:,.2f}",
            "delta": (
                f"{pkt_res['total_active_chafers']} chafers • {pkt_res['total_sterno_cans']} cans ({pkt_res['consolidated_sterno_cases']} CS)"
                if pkt_res["total_sterno_cans"] > 0
                else "❄️ $0.00 Fuel"
            ),
            "delta_color": "off",
            "help": "Non-Food Sterno (GL 7325-01) & Rented Banquet Linen (GL 7320-04). Edit Cans/Chafer & Linen Rates or swap this card below!",
            "editable_mode": "ose_linen_factors",
            "detail_rows": [
                {"Metric": "Sterno Wick Cans / Cases", "Value": f"{pkt_res['total_sterno_cans']} cans ({pkt_res['consolidated_sterno_cases']} CS)"},
                {"Metric": "Sterno Event Burn ($)", "Value": f"${pkt_res['total_sterno_cost']:,.2f}"},
                {"Metric": "Rented Linen ($)", "Value": f"${pkt_res['total_linen_cost']:,.2f}"},
            ],
        }

    if kpi_id == "top_purveyor_po":
        v_subs = sorted((pkt_res.get("vendor_subtotals") or {}).items(), key=lambda kv: -kv[1])
        top_vn, top_amt = v_subs[0] if v_subs else ("None", 0.0)
        share = (top_amt / pkt_res["po_total"] * 100.0) if pkt_res["po_total"] > 0 else 0.0
        return {
            "kpi_id": kpi_id,
            "label": "🚚 Top Purveyor PO Spend",
            "value": f"${top_amt:,.2f}",
            "delta": f"{top_vn} ({share:.0f}% of PO • {len(v_subs)} Vendors)",
            "delta_color": "off",
            "help": "Shows #1 vendor dollar spend on this packet — expand below for every purveyor's exact PO subtotal!",
            "editable_mode": "",
            "detail_rows": [{"Purveyor": vn, "PO Subtotal ($)": f"${amt:,.2f}"} for vn, amt in v_subs],
        }

    if kpi_id == "case_rounding_saved":
        return {
            "kpi_id": kpi_id,
            "label": "💰 Case Consolidation Saved",
            "value": f"${pkt_res['po_rounding_savings_dollars']:,.2f}",
            "delta": f"Master ${pkt_res['po_total']:,.0f} vs Separate ${pkt_res['separate_beos_po_sum']:,.0f}",
            "delta_color": "normal",
            "help": "Hard dollars saved by summing raw ounces across all BEOs before rounding up to full cases.",
            "editable_mode": "",
            "detail_rows": [
                {"Metric": "Separate Per-BEO PO Sum", "Value": f"${pkt_res['separate_beos_po_sum']:,.2f}"},
                {"Metric": "Consolidated Master PO", "Value": f"${pkt_res['po_total']:,.2f}"},
                {"Metric": "Fractional-Case Savings", "Value": f"${pkt_res['po_rounding_savings_dollars']:,.2f}"},
            ],
        }

    if kpi_id == "mom_fc_vs_packet":
        v_fc = pkt_res["verified_food_fc_pct"] if pkt_res["verified_food_fc_pct"] is not None else pkt_res["raw_packet_food_fc_pct"]
        diff_pts = round(v_fc - prior_mo_fc, 1)
        return {
            "kpi_id": kpi_id,
            "label": "📉 Packet FC% vs Prior Mo",
            "value": f"{v_fc:.1f}%",
            "delta": f"{diff_pts:+.1f} pts vs {prior_mo_fc:.1f}% Prior Mo",
            "delta_color": "inverse",
            "help": "Compares this packet's Food Cost % directly against your Prior-Month Actual P&L Food Cost % baseline.",
            "editable_mode": "mom_baseline",
            "detail_rows": [
                {"Metric": "Prior-Month Actual FC %", "Value": f"{prior_mo_fc:.1f}%"},
                {"Metric": "Active Packet FC %", "Value": f"{v_fc:.1f}%"},
                {"Metric": "Margin Variance", "Value": f"{diff_pts:+.1f} pts ({int(round(-diff_pts * 100)):+d} bps)"},
            ],
        }

    if kpi_id == "net_fb_contribution":
        return {
            "kpi_id": kpi_id,
            "label": "💵 Packet Net F&B Margin",
            "value": f"${pkt_res['net_contribution']:,.0f}",
            "delta": f"Rev ${pkt_res['combined_fb_revenue']:,.0f} − Direct ${pkt_res['combined_direct_cost']:,.0f}",
            "delta_color": "normal",
            "help": "Combined Packet Food + Bar Revenue minus Food COGS, Bar COGS, and Chafer/Linen OS&E.",
            "editable_mode": "packet_food_factors",
            "detail_rows": [
                {"Metric": "Combined F&B Revenue", "Value": f"${pkt_res['combined_fb_revenue']:,.2f}"},
                {"Metric": "Food + Bar + OS&E Direct", "Value": f"${pkt_res['combined_direct_cost']:,.2f}"},
                {"Metric": "Net F&B Contribution", "Value": f"${pkt_res['net_contribution']:,.2f}"},
            ],
        }

    return {
        "kpi_id": "master_po_total",
        "label": "📦 Consolidated Master PO",
        "value": f"${pkt_res['po_total']:,.2f}",
        "delta": (
            f"Saved ${pkt_res['po_rounding_savings_dollars']:,.2f} vs. Separate"
            if pkt_res["po_rounding_savings_dollars"] > 0
            else f"{pkt_res['active_beo_count']} BEOs • {pkt_res['total_covers']:,} Covers"
        ),
        "delta_color": "normal" if pkt_res["po_rounding_savings_dollars"] > 0 else "off",
        "help": "Total consolidated purveyor PO across all active BEOs in the delivery window.",
        "editable_mode": "packet_food_factors",
        "detail_rows": [{"Purveyor": vn, "PO Subtotal ($)": f"${amt:,.2f}"} for vn, amt in sorted((pkt_res.get("vendor_subtotals") or {}).items(), key=lambda kv: -kv[1])],
    }


def compute_single_beo_order_guide_kpi_card(
    db_data: Dict[str, Any],
    ev_res: Dict[str, Any],
    ose_res: Dict[str, Any],
    bs_df: Any,
    po_tot: float,
    po_cogs_only: float,
    po_ose_only: float,
    guaranteed_guests: int,
    kpi_id: str,
) -> Dict[str, Any]:
    """Computes native `st.metric` fields + inline editable factors & drill-down rows for Single-BEO Order Guide mode!"""
    s = db_data.get("settings", {})
    prior_mo_fc = float(s.get("prior_month_actual_fc_pct", ensure_pilot_roi_ledger(db_data).get("starting_actual_fc_pct", 31.2)) or 31.2)
    gtd = max(1, int(guaranteed_guests or 1))
    tot_ose_cost = float(ose_res.get("total_ose_event_cost", 0.0) or 0.0)
    combined_direct = round(float(ev_res["total_food_bev_cogs"]) + tot_ose_cost, 2)
    net_margin = round(float(ev_res["combined_fb_revenue"]) - combined_direct, 2)
    food_warn_ic = " ⚠️" if (ev_res["unmapped_food_count"] > 0 or ev_res["flagged_food_dishes"]) else ""
    _gl_sb = get_property_primary_gl_codes(db_data)
    _f_gl_s = _gl_sb["food_gl_code"]
    _b_gl_s = _gl_sb["bev_gl_code"]
    bar_warn_ic = " ⚠️" if (ev_res["unmapped_bev_count"] > 0 or ev_res["flagged_bev_dishes"]) else ""

    vendor_subs: Dict[str, float] = {}
    if bs_df is not None and not getattr(bs_df, "empty", True) and "Purveyor" in bs_df.columns and "Est. PO ($)" in bs_df.columns:
        for _, rw in bs_df.iterrows():
            vn = str(rw.get("Purveyor", "Other")).strip() or "Other"
            vendor_subs[vn] = round(vendor_subs.get(vn, 0.0) + float(rw.get("Est. PO ($)", 0.0) or 0.0), 2)
    sorted_v_subs = sorted(vendor_subs.items(), key=lambda kv: -kv[1])

    if kpi_id == "culinary_fc_pct":
        if ev_res["is_bar_only_style"]:
            lbl, val, dlt = "🍽️ Culinary Food Cost %", "— (Bar Only)", f"$0.00 Food COGS (GL {_f_gl_s})"
        else:
            lbl = f"🍽️ Culinary Food Cost %{food_warn_ic}"
            val = f"{ev_res['food_fc_pct']:.1f}%{food_warn_ic}"
            dlt = (
                f"⚠️ Partial ({ev_res['matched_food_count']}/{ev_res['total_food_lines']} Mapped) • ${ev_res['food_cogs']:,.2f}"
                if ev_res["unmapped_food_count"] > 0
                else f"GL {_f_gl_s}: ${ev_res['food_cogs']:,.2f} / ${ev_res['food_revenue']:,.2f}"
            )
        return {
            "kpi_id": kpi_id,
            "label": lbl,
            "value": val,
            "delta": dlt,
            "delta_color": "off",
            "help": f"Pure Culinary Food COGS (GL {_f_gl_s}) ÷ Event Food Revenue. Expand below to edit Guests, $/Guest, or Buffet Buffer %!",
            "editable_mode": "single_beo_food",
            "detail_rows": [
                {"Metric": f"Event Food COGS (GL {_f_gl_s})", "Value": f"${ev_res['food_cogs']:,.2f}"},
                {"Metric": "Event Food Revenue", "Value": f"${ev_res['food_revenue']:,.2f}"},
                {"Metric": "Food Cost per Guest", "Value": f"${ev_res['food_cogs'] / gtd:.2f} / cover"},
            ],
        }

    if kpi_id == "bar_pour_pct":
        if ev_res["is_bar_active"]:
            lbl = f"🍸 Bar Pour Cost %{bar_warn_ic}"
            val = f"{ev_res['bev_pour_pct']:.1f}%{bar_warn_ic}" if ev_res["bev_cogs"] > 0 else "0.0% (Open Tier)"
            dlt = f"GL {_b_gl_s}: ${ev_res['bev_cogs']:,.2f} / ${ev_res['bev_revenue']:,.2f}"
        else:
            lbl, val, dlt = "🍸 Bar Pour Cost %", "— (Food Only)", f"$0.00 Bar COGS (GL {_b_gl_s})"
        return {
            "kpi_id": kpi_id,
            "label": lbl,
            "value": val,
            "delta": dlt,
            "delta_color": "off",
            "help": f"Pure Beverage / Mixology COGS (GL {_b_gl_s}) ÷ Bar Revenue. Expand below to edit Projected Bar Rev or Poured Bar Yield %!",
            "editable_mode": "single_beo_bar",
            "detail_rows": [
                {"Metric": f"Bar Pour COGS (GL {_b_gl_s})", "Value": f"${ev_res['bev_cogs']:,.2f}"},
                {"Metric": "Projected Bar Revenue", "Value": f"${ev_res['bev_revenue']:,.2f}"},
                {"Metric": "Poured Bar Yield %", "Value": f"{float(s.get('bar_poured_yield_pct', 95)):.1f}%"},
            ],
        }

    if kpi_id == "chafer_linen_ose":
        dlt_ose = (
            f"{ose_res['buffet_lines']} setup(s) • {ose_res['active_chafers']} chafer(s) • {ose_res['total_sterno_cans']} cans"
            if ose_res["total_sterno_cans"] > 0
            else ("❄️ $0.00 Fuel (Plated / Cold)" if not ose_res["linen_applies"] else f"🧺 Linen ({ose_res['rented_napkin_qty']} nap)")
        )
        return {
            "kpi_id": kpi_id,
            "label": "🔥 Chafer Fuel & Linen",
            "value": f"${tot_ose_cost:,.2f}",
            "delta": dlt_ose,
            "delta_color": "off",
            "help": "Sterno Fuel (GL 7325-01) & Rented Linen (GL 7320-04). Edit Service Hold Hours / Linen Rates or swap for Top Purveyor $ Spend below!",
            "editable_mode": "single_beo_ose",
            "detail_rows": [
                {"Metric": "Sterno Cans Burned", "Value": f"{ose_res['total_sterno_cans']} cans (${ose_res['sterno_event_cost']:,.2f})"},
                {"Metric": "Rented Linen Cost", "Value": f"${ose_res['linen_event_cost']:,.2f}"},
            ],
        }

    if kpi_id == "top_purveyor_po":
        top_vn, top_amt = sorted_v_subs[0] if sorted_v_subs else ("None", 0.0)
        share = (top_amt / po_tot * 100.0) if po_tot > 0 else 0.0
        return {
            "kpi_id": kpi_id,
            "label": "🚚 Top Purveyor PO Spend",
            "value": f"${top_amt:,.2f}",
            "delta": f"{top_vn} ({share:.0f}% of PO • {len(sorted_v_subs)} Vendors)",
            "delta_color": "off",
            "help": "Highest-dollar vendor on this event's Order Guide — expand below for all purveyor subtotals!",
            "editable_mode": "single_beo_food",
            "detail_rows": [{"Purveyor": vn, "Est. PO ($)": f"${amt:,.2f}"} for vn, amt in sorted_v_subs],
        }

    if kpi_id == "event_fc_vs_prior_mo":
        diff_pts = round(float(ev_res["food_fc_pct"]) - prior_mo_fc, 1)
        return {
            "kpi_id": kpi_id,
            "label": "📉 Event FC% vs Prior Mo",
            "value": f"{ev_res['food_fc_pct']:.1f}%",
            "delta": f"{diff_pts:+.1f} pts vs {prior_mo_fc:.1f}% Prior Mo",
            "delta_color": "inverse",
            "help": "Compares this event's Culinary Food Cost % against your Prior-Month Actual Food Cost % baseline.",
            "editable_mode": "mom_baseline",
            "detail_rows": [
                {"Metric": "Prior-Month Actual FC %", "Value": f"{prior_mo_fc:.1f}%"},
                {"Metric": "This Event Food Cost %", "Value": f"{ev_res['food_fc_pct']:.1f}%"},
                {"Metric": "Margin Variance", "Value": f"{diff_pts:+.1f} pts"},
            ],
        }

    if kpi_id == "cost_per_cover":
        c_pp = combined_direct / gtd
        rev_pp = float(ev_res["combined_fb_revenue"]) / gtd
        return {
            "kpi_id": kpi_id,
            "label": "🍖 Direct Cost / Cover",
            "value": f"${c_pp:,.2f}",
            "delta": f"vs ${rev_pp:,.2f} Rev/Cover (Net +${rev_pp - c_pp:,.2f})",
            "delta_color": "normal" if rev_pp >= c_pp else "inverse",
            "help": "Combined Food + Bar + Chafer/Linen direct cost per guaranteed guest.",
            "editable_mode": "single_beo_food",
            "detail_rows": [
                {"Metric": "Food COGS / Cover", "Value": f"${ev_res['food_cogs'] / gtd:,.2f}"},
                {"Metric": "Bar + OS&E / Cover", "Value": f"${(ev_res['bev_cogs'] + tot_ose_cost) / gtd:,.2f}"},
                {"Metric": "Net Margin / Cover", "Value": f"${(rev_pp - c_pp):,.2f}"},
            ],
        }

    if kpi_id == "direct_cost_margin":
        return {
            "kpi_id": kpi_id,
            "label": "Combined Direct Cost",
            "value": f"${combined_direct:,.2f}",
            "delta": f"Net Contribution: ${net_margin:,.2f}",
            "delta_color": "normal" if net_margin >= 0 else "inverse",
            "help": "Food COGS + Bar COGS + Chafer/Linen OS&E. Expand below to edit Guests or Food $/Guest!",
            "editable_mode": "single_beo_food",
            "detail_rows": [
                {"Metric": "Combined F&B Revenue", "Value": f"${ev_res['combined_fb_revenue']:,.2f}"},
                {"Metric": "Combined Direct Cost", "Value": f"${combined_direct:,.2f}"},
                {"Metric": "Net Event Contribution", "Value": f"${net_margin:,.2f}"},
            ],
        }

    return {
        "kpi_id": "birchstreet_po_total",
        "label": "Consolidated BirchStreet PO",
        "value": f"${po_tot:,.2f}",
        "delta": f"Food/Bar: ${po_cogs_only:,.2f}" + (f" + Sterno: ${po_ose_only:,.2f}" if po_ose_only > 0 else ""),
        "delta_color": "off",
        "help": "Total purveyor order required for this event — expand below to see vendor-by-vendor subtotals or tweak Guests!",
        "editable_mode": "single_beo_food",
        "detail_rows": [{"Purveyor": vn, "Est. PO ($)": f"${amt:,.2f}"} for vn, amt in sorted_v_subs],
    }


# ---------------- LIVE KITCHEN SCALER SMART SEARCH & FILTERING ENGINE (v8.9.13) ----------------

def get_total_vault_recipe_count(db_data: Dict[str, Any]) -> int:
    """Returns total recipes across Menu Dishes/Cocktails (`plated_recipes`) and House Preps (`sub_recipes`)."""
    return len(db_data.get("plated_recipes", [])) + len(db_data.get("sub_recipes", []))


def filter_and_rank_scaler_recipes(
    db_data: Dict[str, Any],
    tier_kind: str = "dish",
    outlet_filter: str = "All Outlets",
    division_filter: str = "All Divisions",
    category_filter: str = "All Categories",
    search_query: str = "",
    include_archived: bool = False,
) -> List[Dict[str, Any]]:
    """
    Filters & relevance-ranks Menu Dishes/Cocktails (`tier_kind == "dish"`),
    House Preps (`tier_kind == "prep"`), or All Vault Recipes (`tier_kind == "all"`)
    for `📐 SigmaTree™ Live Kitchen Scaler` using the exact taxonomy & ranked search
    scoring from `🌳 Recipe Vault`!
    """
    q = str(search_query or "").strip()
    out_f = str(outlet_filter or "All Outlets").strip()
    div_f = str(division_filter or "All Divisions").strip()
    cat_f = str(category_filter or "All Categories").strip()

    candidates: List[Tuple[str, Dict[str, Any]]] = []
    if tier_kind in ("dish", "all"):
        for r in db_data.get("plated_recipes", []):
            candidates.append(("dish", r))
    if tier_kind in ("prep", "all"):
        for s in db_data.get("sub_recipes", []):
            candidates.append(("prep", s))

    scored: List[Tuple[float, int, Dict[str, Any]]] = []
    for idx, (rk_kind, rec) in enumerate(candidates):
        if not include_archived and bool(rec.get("is_archived", False)):
            continue
        rec_out = str(rec.get("outlet") or "Banquets").strip()
        rec_div = str(rec.get("division") or ("Food" if rk_kind == "dish" else "House Prep")).strip()
        rec_cat = str(rec.get("category") or ("House Prep" if rk_kind == "prep" else "Banquet Entree")).strip()

        if out_f != "All Outlets" and rec_out != out_f:
            continue
        if div_f != "All Divisions" and rec_div != div_f:
            continue
        if cat_f != "All Categories" and rec_cat != cat_f:
            continue

        rank_score = float(score_recipe_search_item(db_data, rec, q)) if q else 1.0
        if rank_score > 0.0:
            scored.append((rank_score, idx, rec))

    if q:
        scored.sort(key=lambda item: (-item[0], item[1]))
    return [item[2] for item in scored]


def format_scaler_recipe_choice_label(
    db_data: Dict[str, Any],
    rec: Dict[str, Any],
    tier_kind: str = "dish",
) -> str:
    """Builds a descriptive line-cook selectbox label with SKU cost status, Outlet, Division, Category & Yield/Batch info."""
    prof = get_recipe_taxonomy_profile(db_data, rec)
    aud = audit_recipe_cost_completeness(db_data, rec)
    out_lbl = str(rec.get("outlet") or "Banquets").strip()
    div_lbl = str(rec.get("division") or ("Food" if tier_kind == "dish" else "House Prep")).strip()
    cat_lbl = str(rec.get("category") or ("House Prep" if tier_kind == "prep" else "Banquet Entree")).strip()
    stat_badge = (
        f"  ⚠️ [{aud['flagged_total']} Unpriced/Missing]"
        if not aud["is_complete"]
        else "  ✅"
    )
    if tier_kind == "dish":
        base_p = max(1, int(rec.get("base_portions", 1) or 1))
        m_prc = float(rec.get("current_menu_price", 0.0) or 0.0)
        price_bit = f" | ${m_prc:.2f}/ea" if m_prc > 0 else ""
        return (
            f"{rec['name']}{stat_badge}  •  [{out_lbl} ➔ {div_lbl} ➔ {cat_lbl}  |  "
            f"{prof['primary_family']} • Base {base_p}p{price_bit}]"
        )
    bq = float(rec.get("batch_yield_qty", 1.0) or 1.0)
    bu = str(rec.get("batch_yield_unit", "oz") or "oz")
    return (
        f"🥣 {rec['name']}{stat_badge}  •  [{out_lbl} ➔ {div_lbl} ➔ {cat_lbl}  |  "
        f"{prof['primary_family']} • Batch {bq:g} {bu}]"
    )


# ---------------- SCALED COOK PREP PACKET & POP-UP MINI ORDER GUIDE ENGINE (v8.9.15) ----------------

def build_scaled_sigmatree_packet_excel_bytes(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    scale_factor: float = 1.0,
    target_label: str = "",
    apply_shrink: bool = True,
) -> bytes:
    """
    Exports a live-scaled Multi-Tab SigmaTree™ Cook Prep Packet (.xlsx) at `scale_factor`
    (e.g., 150 covers on a 1-portion carving recipe => 150x parent spec + every nested
    House Prep scaled to its exact required batch size!).
    """
    import pandas as pd

    sc = max(0.0001, float(scale_factor or 1.0))
    is_sub = "batch_yield_qty" in recipe_obj and "base_portions" not in recipe_obj

    def _scaled_spec_df(r_target: Dict[str, Any], mult: float) -> Tuple[pd.DataFrame, float]:
        rows: List[Dict[str, Any]] = []
        tot_c = 0.0
        for it in r_target.get("items", []):
            base_q = float(it.get("qty", 0.0) or 0.0)
            spec_q = round(base_q * mult, 3)
            unit = str(it.get("unit", "oz") or "oz")
            oz = spec_q * UNIT_TO_OZ.get(unit, 1.0)
            if it.get("type") == "Ingredient":
                ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
                sku_code = str(ing.get("sku", it.get("sku", "N/A"))) if ing else str(it.get("sku", "N/A"))
                purveyor = str(ing.get("vendor", "TBD")) if ing else "TBD"
                v_yield = float(ing.get("yield_pct", 100.0)) if ing else 100.0
                p_yield = get_effective_line_prep_yield_pct(db_data, it)
                comb_y = (v_yield / 100.0) * (p_yield / 100.0)
                c_oz = get_ingredient_cost_per_oz(db_data, it.get("name", ""), apply_shrink, sku=sku_code, prep_yield_pct=p_yield)
                ap_pull = round(spec_q / comb_y, 2) if (apply_shrink and comb_y > 0) else round(spec_q, 2)
                disp_name = ing["name"] if ing else it.get("name", "")
                if it.get("is_fried"):
                    disp_name = f"{disp_name} 🍟"
                if it.get("is_drained"):
                    disp_name = f"{disp_name} 🥫"
            else:
                sku_code = "HOUSE-PREP"
                purveyor = "In-House SigmaTree™"
                v_yield, p_yield = 100.0, 100.0
                c_oz = get_sub_recipe_cost_per_oz(db_data, it.get("name", ""), apply_shrink)
                ap_pull = round(spec_q, 2)
                disp_name = f"🥣 {it.get('name', '')}"
            line_c = round(oz * c_oz, 2)
            tot_c += line_c
            rows.append({
                "Component / Ingredient": disp_name,
                "SKU": sku_code,
                "Purveyor": purveyor,
                "Scaled Spec Qty (EP)": spec_q,
                "Unit": unit,
                "Vault Yield %": v_yield,
                "Prep Yield %": p_yield,
                "AP Pull Qty": ap_pull,
                "Line Cost ($)": line_c,
            })

        fry_inf = get_recipe_fryer_oil_cost_and_oz(
            db_data,
            r_target,
            scale_factor=mult,
            apply_fryer_toggle=bool(db_data.get("settings", {}).get("toggle_fryer_oil", True) and apply_shrink),
        )
        if fry_inf["applies"]:
            tot_c += float(fry_inf["cost_dollars"])
            rows.append({
                "Component / Ingredient": f"🍟 Fryer Oil ({fry_inf['for_label']} • {fry_inf['oil_name']})",
                "SKU": fry_inf["oil_sku"],
                "Purveyor": fry_inf["vendor"],
                "Scaled Spec Qty (EP)": fry_inf["oil_oz"],
                "Unit": "oz",
                "Vault Yield %": 100.0,
                "Prep Yield %": 100.0,
                "AP Pull Qty": fry_inf["oil_oz"],
                "Line Cost ($)": fry_inf["cost_dollars"],
            })
        return pd.DataFrame(rows), round(tot_c, 2)

    main_df, scaled_cost_total = _scaled_spec_df(recipe_obj, sc)
    sheets: Dict[str, Any] = {"1. Scaled Primary Spec": main_df}

    if is_sub:
        bq = float(recipe_obj.get("batch_yield_qty", 1.0) or 1.0)
        bu = str(recipe_obj.get("batch_yield_unit", "oz") or "oz")
        scale_summary = target_label or f"{bq * sc:g} {bu} ({sc:.2f}x House Batch)"
    else:
        bp = max(1, int(recipe_obj.get("base_portions", 1) or 1))
        scale_summary = target_label or f"{int(round(bp * sc))} Portions ({sc:.2f}x Base {bp})"

    exec_rows = [
        {"Field": "Recipe Name", "Specification": recipe_obj.get("name", "")},
        {"Field": "Scaled Target", "Specification": scale_summary},
        {"Field": "Scale Multiplier", "Specification": f"{sc:.3f}x"},
        {"Field": "Scaled Total Cost ($)", "Specification": f"${scaled_cost_total:,.2f}"},
        {"Field": "Execution & Plating Notes", "Specification": recipe_obj.get("prep_notes", "")},
    ]
    sheets["2. Scaled Execution"] = pd.DataFrame(exec_rows)

    branches = build_sigmatree_branches(db_data, recipe_obj, root_scale_factor=sc)
    seen_subs: set = set()

    def _add_scaled_sub_sheets(b_list: List[Dict[str, Any]]) -> None:
        for b in b_list:
            snm = b["name"]
            if snm not in seen_subs:
                seen_subs.add(snm)
                sub_obj = b["sub_obj"]
                base_sub_oz = max(
                    0.0001,
                    float(sub_obj.get("batch_yield_qty", 1.0) or 1.0)
                    * UNIT_TO_OZ.get(str(sub_obj.get("batch_yield_unit", "oz") or "oz"), 1.0),
                )
                req_sub_oz = float(b.get("required_oz", base_sub_oz) or base_sub_oz)
                sub_mult = req_sub_oz / base_sub_oz
                s_df, _ = _scaled_spec_df(sub_obj, sub_mult)
                sh_label = f"Prep - {snm}"[:31]
                sheets[sh_label] = s_df
            if b.get("children"):
                _add_scaled_sub_sheets(b["children"])

    _add_scaled_sub_sheets(branches)

    subtitle_txt = (
        f"SCALED SIGMATREE™ COOK PACKET • {scale_summary} | "
        f"Total Cost: ${scaled_cost_total:,.2f} | Scaled Prep Tabs: {len(seen_subs)}"
    )
    return build_printable_excel_bytes(
        report_title=f"🌳 SCALED COOK PREP PACKET — {recipe_obj.get('name', '').upper()}",
        subtitle=subtitle_txt,
        sheets_dict=sheets,
    )


def build_popup_station_mini_order_guide(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    scale_factor: float = 1.0,
    covers: int = 1,
    apply_shrink: bool = True,
) -> Dict[str, Any]:
    """
    Builds a standalone **Pop-Up Station Mini Order Guide** (e.g., last-minute 150-cover
    Prime Rib Carving Station add-on after the main truck order is already placed):
      - Flattens raw ingredients across the dish AND all nested SigmaTree™ preps/rubs/sauces,
      - Applies Vault butcher/trim yields (`apply_shrink`),
      - Rounds to purveyor pack sizes (`LB` / `CS` / `EA`) via `parse_usf_pack_size`,
      - Returns `po_rows`, `po_df` (Chef-First formatted), `po_total`, `vendor_subtotals`, and `po_sheets`!
    """
    import math
    import pandas as pd

    sc = max(0.0001, float(scale_factor or 1.0))
    cov_n = max(1, int(covers or 1))
    raw_agg = aggregate_raw_ingredients_for_birchstreet(
        db_data,
        items=recipe_obj.get("items", []),
        scale_factor=sc,
        apply_shrink=bool(apply_shrink),
    )

    po_rows: List[Dict[str, Any]] = []
    for ing_name, raw_oz in sorted(raw_agg.items(), key=lambda kv: -kv[1]):
        if raw_oz <= 0.0001:
            continue
        ing = get_ingredient_obj(db_data, ing_name=ing_name)
        sku = str(ing.get("sku", "N/A")) if ing else "N/A"
        vendor = str(ing.get("vendor", "US Foods")) if ing else "US Foods"
        pack_str = str(ing.get("pack_size_str", "1/EA")) if ing else "1/EA"
        price = float(ing.get("price", 0.0) or 0.0) if ing else 0.0
        fam = str(ing.get("canonical_family", "Culinary")) if ing else "Culinary"
        gl_code = str(ing.get("gl_code", "GL 7100 - Food COGS")) if ing else "GL 7100 - Food COGS"
        bucket = str(ing.get("pnl_bucket", "Food COGS (GL 7100)")) if ing else "Food COGS (GL 7100)"
        p_mode = str(ing.get("pricing_mode", "Case")) if ing else "Case"

        _, p_qty, p_unit, _ = parse_usf_pack_size(pack_str)
        pack_oz = max(0.0001, float(p_qty or 1.0) * UNIT_TO_OZ.get(str(p_unit or "each"), 1.0))

        if p_mode == "Per LB":
            raw_needed_disp = round(raw_oz / 16.0, 2)
            raw_unit_disp = "lb"
            qty_to_order = max(0.25, math.ceil((raw_oz / 16.0) * 4.0) / 4.0)
            uom_disp = "LB"
            est_po = round(qty_to_order * price, 2)
        else:
            raw_needed_disp = round(raw_oz / pack_oz, 2)
            raw_unit_disp = "pack"
            qty_to_order = max(1, int(math.ceil(raw_oz / pack_oz - 1e-9)))
            uom_disp = "CS" if "CS" in pack_str.upper() or float(p_qty or 1.0) > 1 else "EA"
            est_po = round(qty_to_order * price, 2)

        po_rows.append({
            "Item": ing_name,
            "SKU": sku,
            "Covers": cov_n,
            "Qty to Order": qty_to_order,
            "UOM": uom_disp,
            "Pack/Size": pack_str,
            "Purveyor": vendor,
            "Raw Needed": raw_needed_disp,
            "Raw Unit": raw_unit_disp,
            "Price ($)": round(price, 2),
            "Est. PO ($)": est_po,
            "Family": fam,
            "BirchStreet GL": gl_code,
            "P&L Bucket": bucket,
            "Status": "✅ Priced" if price > 0 else "⚠️ $0.00",
        })

    vendor_subtotals: Dict[str, float] = {}
    for r in po_rows:
        vn = str(r.get("Purveyor", "Other")).strip() or "Other"
        vendor_subtotals[vn] = round(vendor_subtotals.get(vn, 0.0) + float(r.get("Est. PO ($)", 0.0) or 0.0), 2)

    po_total = round(sum(vendor_subtotals.values()), 2)
    po_df = format_chef_first_order_guide_df(po_rows, include_purveyor_col=True)
    po_sheets = build_purveyor_split_po_sheets(po_rows, master_tab_title="1. Pop-Up Mini Order Guide")

    return {
        "po_rows": po_rows,
        "po_df": po_df,
        "po_total": po_total,
        "vendor_subtotals": vendor_subtotals,
        "po_sheets": po_sheets,
        "sku_count": len(po_rows),
        "covers": cov_n,
    }


# ---------------- BANQUET BAR & BEVERAGE PRO MODULES ENGINE (v9.0.0) ----------------

def audit_portable_bar_tenth_bottle_shrink(
    db_data: Dict[str, Any],
    spirit_name: str,
    checked_out_bottles: float,
    returned_tenths: float,
    pour_fl_oz: float = 1.5,
    sell_price_per_drink: float = 12.0,
    pos_rings_count: int = 0,
    yield_pct: float = 95.0,
) -> Dict[str, Any]:
    """
    Portable Banquet Bar Tenth-Bottle Shrink Auditor:
      - Converts checked-out full bottles and post-event bottle-tenths into fluid ounces
        using the Vault item's bottle/pack size (`parse_usf_pack_size`, defaulting to 1 L = 33.814 fl oz).
      - Applies `yield_pct` (default 95%) to compute expected usable poured ounces vs. POS rings
        or remaining bottle volume, flagging overpour/shrink variance and lost GP dollars.
    """
    ing = get_ingredient_obj(db_data, ing_name=spirit_name) or {}
    pack_str = str(ing.get("pack_size_str", "1/1 L") or "1/1 L")
    _, p_qty, p_unit, _ = parse_usf_pack_size(pack_str)
    # Determine single bottle oz if pack is multi-bottle like 6/1 L or 12/750 ML
    import re as _re
    m_cnt = _re.match(r"^\s*(\d+(?:\.\d+)?)\s*/\s*(.+)$", pack_str)
    if m_cnt:
        b_cnt = max(1.0, float(m_cnt.group(1)))
        total_pack_oz = float(p_qty or 1.0) * UNIT_TO_OZ.get(str(p_unit or "liter"), 33.814)
        bottle_fl_oz = total_pack_oz / b_cnt
    else:
        bottle_fl_oz = max(1.0, float(p_qty or 1.0) * UNIT_TO_OZ.get(str(p_unit or "liter"), 33.814))

    checked_out_b = max(0.0, float(checked_out_bottles or 0.0))
    returned_b = max(0.0, min(checked_out_b, float(returned_tenths or 0.0)))
    consumed_bottles = max(0.0, checked_out_b - returned_b)
    consumed_fl_oz = consumed_bottles * bottle_fl_oz
    usable_fl_oz = consumed_fl_oz * (max(1.0, float(yield_pct or 95.0)) / 100.0)
    p_oz = max(0.25, float(pour_fl_oz or 1.5))
    expected_drinks = usable_fl_oz / p_oz

    pos_rings = max(0, int(pos_rings_count or 0))
    if pos_rings > 0:
        ringed_fl_oz = pos_rings * p_oz
        signed_oz_var = usable_fl_oz - ringed_fl_oz
        unaccounted_fl_oz = max(0.0, signed_oz_var)
        surplus_fl_oz = max(0.0, -signed_oz_var)
        variance_drinks = expected_drinks - float(pos_rings)
    else:
        signed_oz_var = unaccounted_fl_oz = surplus_fl_oz = variance_drinks = 0.0

    cost_per_oz = get_ingredient_cost_per_oz(db_data, spirit_name, apply_yield=True, sku=str(ing.get("sku", "")))
    shrink_cogs_loss = round(unaccounted_fl_oz * cost_per_oz, 2)
    signed_cogs_variance = round(signed_oz_var * cost_per_oz, 2)
    missed_rev_loss = round(max(0.0, variance_drinks) * float(sell_price_per_drink or 0.0), 2)

    return {
        "spirit_name": spirit_name,
        "bottle_fl_oz": round(bottle_fl_oz, 2),
        "consumed_bottles": round(consumed_bottles, 2),
        "consumed_fl_oz": round(consumed_fl_oz, 1),
        "usable_fl_oz": round(usable_fl_oz, 1),
        "expected_drinks": round(expected_drinks, 1),
        "pos_rings": pos_rings,
        "variance_drinks": round(variance_drinks, 1),
        "unaccounted_fl_oz": round(unaccounted_fl_oz, 1),
        "signed_fl_oz_variance": round(signed_oz_var, 1),
        "surplus_fl_oz": round(surplus_fl_oz, 1),
        "shrink_cogs_loss": shrink_cogs_loss,
        "signed_cogs_variance": signed_cogs_variance,
        "missed_rev_loss": missed_rev_loss,
    }


def simulate_hosted_vs_consumption_bar(
    guests: int,
    bar_hours: float,
    package_price_per_guest: float = 32.0,
    consumption_price_per_drink: float = 13.0,
    drinks_hr1: float = 2.0,
    drinks_addl_hr: float = 1.0,
    cost_per_drink: float = 2.15,
    service_charge_pct: float = 24.0,
    alcohol_tax_pct: float = 13.5,
) -> Dict[str, Any]:
    """
    Hosted Package ($/guest) vs. Per-Drink Consumption Bar Breakeven & Margin Simulator:
      - Computes expected drinks per guest (`drinks_hr1` in hour 1 + `drinks_addl_hr` per additional hour).
      - Backs out service charge & local alcohol tax (`13.5%` default) to show net menu revenue,
        total pour COGS, net GP $, and exact breakeven drinks/guest.
    """
    g_cnt = max(1, int(guests or 1))
    hrs = max(0.5, float(bar_hours or 1.0))
    expected_dpg = float(drinks_hr1 or 0.0) + max(0.0, hrs - 1.0) * float(drinks_addl_hr or 0.0)
    total_est_drinks = g_cnt * expected_dpg

    sc_mult = 1.0 + max(0.0, float(service_charge_pct or 0.0)) / 100.0
    tx_mult = 1.0 + max(0.0, float(alcohol_tax_pct or 0.0)) / 100.0
    net_divisor = sc_mult * tx_mult

    pkg_gross_rev = g_cnt * float(package_price_per_guest or 0.0)
    pkg_net_rev = pkg_gross_rev / net_divisor

    cons_gross_rev = total_est_drinks * float(consumption_price_per_drink or 0.0)
    cons_net_rev = cons_gross_rev / net_divisor

    total_pour_cogs = total_est_drinks * float(cost_per_drink or 0.0)
    pkg_net_gp = round(pkg_net_rev - total_pour_cogs, 2)
    cons_net_gp = round(cons_net_rev - total_pour_cogs, 2)

    cons_price = float(consumption_price_per_drink or 0.0)
    breakeven_dpg = (
        (float(package_price_per_guest or 0.0) / cons_price)
        if cons_price > 0
        else 0.0
    )
    winner = "Hosted Package" if pkg_net_gp >= cons_net_gp else "Per-Drink Consumption"

    return {
        "guests": g_cnt,
        "bar_hours": hrs,
        "expected_drinks_per_guest": round(expected_dpg, 2),
        "total_est_drinks": round(total_est_drinks, 0),
        "breakeven_drinks_per_guest": round(breakeven_dpg, 2),
        "pkg_gross_rev": round(pkg_gross_rev, 2),
        "pkg_net_rev": round(pkg_net_rev, 2),
        "cons_gross_rev": round(cons_gross_rev, 2),
        "cons_net_rev": round(cons_net_rev, 2),
        "total_pour_cogs": round(total_pour_cogs, 2),
        "pkg_net_gp": pkg_net_gp,
        "cons_net_gp": cons_net_gp,
        "gp_advantage": round(abs(pkg_net_gp - cons_net_gp), 2),
        "recommended_model": winner,
    }


def calculate_batch_cocktail_carboy(
    db_data: Dict[str, Any],
    base_spirit_name: str,
    spirit_fl_oz_per_drink: float = 2.0,
    mixer_fl_oz_per_drink: float = 3.5,
    target_drinks: int = 120,
    carboy_gallons: float = 5.0,
) -> Dict[str, Any]:
    """
    Batch-Cocktail & Welcome-Drink Carboy Calculator:
      - Converts single-drink spirit & mixer oz specs across `target_drinks` into total fl oz,
        gallons, 5-gal Cambro/carboy count, 1L (33.814 fl oz) / 750mL (25.36 fl oz) bottle pulls,
        and batch spirit cost.
    """
    n_drinks = max(1, int(target_drinks or 1))
    s_oz = max(0.1, float(spirit_fl_oz_per_drink or 0.0))
    m_oz = max(0.0, float(mixer_fl_oz_per_drink or 0.0))
    per_drink_oz = s_oz + m_oz

    tot_spirit_oz = n_drinks * s_oz
    tot_mixer_oz = n_drinks * m_oz
    tot_batch_oz = n_drinks * per_drink_oz
    tot_batch_gal = tot_batch_oz / 128.0
    cb_gal = max(0.5, float(carboy_gallons or 5.0))
    carboys_needed = max(1, int(math.ceil(tot_batch_gal / cb_gal - 1e-9)))

    bottles_1l = int(math.ceil(tot_spirit_oz / 33.814 - 1e-9))
    bottles_750ml = int(math.ceil(tot_spirit_oz / 25.3605 - 1e-9))

    ing = get_ingredient_obj(db_data, ing_name=base_spirit_name) or {}
    c_oz = get_ingredient_cost_per_oz(db_data, base_spirit_name, apply_yield=True, sku=str(ing.get("sku", "")))
    batch_spirit_cost = round(tot_spirit_oz * c_oz, 2)

    return {
        "target_drinks": n_drinks,
        "per_drink_oz": round(per_drink_oz, 2),
        "tot_spirit_oz": round(tot_spirit_oz, 1),
        "tot_mixer_oz": round(tot_mixer_oz, 1),
        "tot_batch_gal": round(tot_batch_gal, 2),
        "carboys_needed": carboys_needed,
        "bottles_1l": bottles_1l,
        "bottles_750ml": bottles_750ml,
        "batch_spirit_cost": batch_spirit_cost,
        "cost_per_batched_drink": round(batch_spirit_cost / n_drinks, 2),
    }


def optimize_wine_and_toast_cases(
    db_data: Dict[str, Any],
    wine_sku_name: str,
    toast_guests: int = 250,
    toast_pour_fl_oz: float = 4.0,
    table_wine_rounds_of_10: int = 0,
    bottles_per_table_round: int = 2,
    case_pack_size: int = 12,
    yield_pct: float = 95.0,
) -> Dict[str, Any]:
    """
    Wine-by-the-Table & Champagne/Prosecco Toast Case Optimizer:
      - Calculates toast bottles needed from guest count, pour oz, and pour yield %,
        plus preset table wine bottles (`rounds_of_10 * bottles_per_table_round`),
        and rounds up cleanly to full `case_pack_size` (6 or 12) cases.
    """
    ing = get_ingredient_obj(db_data, ing_name=wine_sku_name) or {}
    pack_str = str(ing.get("pack_size_str", "12/750 ML") or "12/750 ML")
    import re as _re
    m_cnt = _re.match(r"^\s*(\d+)\s*/\s*(.+)$", pack_str)
    if m_cnt:
        b_per_cs = max(1, int(m_cnt.group(1)))
        _, p_qty, p_unit, _ = parse_usf_pack_size(pack_str)
        tot_oz = float(p_qty or 1.0) * UNIT_TO_OZ.get(str(p_unit or "ml"), 1.0)
        bottle_oz = tot_oz / b_per_cs
    else:
        b_per_cs = max(1, int(case_pack_size or 12))
        bottle_oz = 25.3605

    t_guests = max(0, int(toast_guests or 0))
    t_oz = max(0.5, float(toast_pour_fl_oz or 4.0))
    y_fac = max(0.1, float(yield_pct or 95.0) / 100.0)
    raw_toast_oz = (t_guests * t_oz) / y_fac
    toast_bottles = int(math.ceil(raw_toast_oz / max(0.1, bottle_oz) - 1e-9)) if t_guests > 0 else 0

    table_bottles = max(0, int(table_wine_rounds_of_10 or 0)) * max(0, int(bottles_per_table_round or 0))
    total_bottles_needed = toast_bottles + table_bottles
    cases_to_order = int(math.ceil(total_bottles_needed / max(1, b_per_cs) - 1e-9)) if total_bottles_needed > 0 else 0
    total_ordered_bottles = cases_to_order * b_per_cs
    spare_bottles = max(0, total_ordered_bottles - total_bottles_needed)

    case_price = float(ing.get("price", 0.0) or 0.0)
    est_wine_po = round(cases_to_order * case_price, 2)

    return {
        "wine_sku_name": wine_sku_name,
        "bottles_per_case": b_per_cs,
        "bottle_fl_oz": round(bottle_oz, 2),
        "toast_bottles": toast_bottles,
        "table_bottles": table_bottles,
        "total_bottles_needed": total_bottles_needed,
        "cases_to_order": cases_to_order,
        "total_ordered_bottles": total_ordered_bottles,
        "spare_bottles": spare_bottles,
        "est_wine_po": est_wine_po,
    }


def evaluate_break_case_surcharge_guard(
    db_data: Dict[str, Any],
    spirit_name: str,
    requested_bottles: int,
    case_pack_size: int = 12,
    split_case_fee_per_bottle: float = 2.0,
    split_case_flat_surcharge: float = 15.0,
) -> Dict[str, Any]:
    """
    Distributor Break-Case / Split-Case Fee Guard (SGWS / RNDC):
      - Detects partial-case bottle orders (`requested_bottles % case_pack_size != 0`),
        calculates split-case surcharge dollars vs. stepping up to a full case, and
        shows unit bottle savings when consolidating into full cases.
    """
    ing = get_ingredient_obj(db_data, ing_name=spirit_name) or {}
    req_b = max(1, int(requested_bottles or 1))
    cs_sz = max(2, int(case_pack_size or 12))
    full_cases = req_b // cs_sz
    loose_bottles = req_b % cs_sz
    is_split_case = loose_bottles > 0

    surcharge_dollars = (
        round(float(split_case_flat_surcharge or 0.0) + loose_bottles * float(split_case_fee_per_bottle or 0.0), 2)
        if is_split_case
        else 0.0
    )
    next_full_case_bottles = (full_cases + (1 if is_split_case else 0)) * cs_sz
    extra_bottles_to_full_case = max(0, next_full_case_bottles - req_b)

    case_price = float(ing.get("price", 0.0) or 0.0)
    unit_bottle_cost = (case_price / cs_sz) if case_price > 0 else 0.0
    extra_case_cost = round(extra_bottles_to_full_case * unit_bottle_cost, 2)

    return {
        "spirit_name": spirit_name,
        "requested_bottles": req_b,
        "case_pack_size": cs_sz,
        "full_cases": full_cases,
        "loose_bottles": loose_bottles,
        "is_split_case": is_split_case,
        "surcharge_dollars": surcharge_dollars,
        "next_full_case_bottles": next_full_case_bottles,
        "extra_bottles_to_full_case": extra_bottles_to_full_case,
        "unit_bottle_cost": round(unit_bottle_cost, 2),
        "extra_case_cost": extra_case_cost,
        "net_surcharge_avoided": round(max(0.0, surcharge_dollars - extra_case_cost), 2),
    }


# ==============================================================================
# v9.3.0 BATCH 1: MASS ACTIVE-SKU SWAP & PRE-PO MARGIN SIMULATOR (#2) +
#                 48-HOUR BANQUET MARGIN X-RAY & 1-PAGE GM PROPOSAL (#1)
# ==============================================================================

def find_ranked_active_swap_candidates(
    db_data: Dict[str, Any],
    source_sku: str,
    top_k: int = 30,
) -> List[Dict[str, Any]]:
    """
    Ranks active priced culinary/bar Vault SKUs as replacement candidates for `source_sku`:
      1) Same Canonical Family & Primal Subgroup (highest affinity)
      2) Same Canonical Family
      3) Same Department
      4) Other priced Vault SKUs
    Computes yield-adjusted EP $/oz delta vs. `source_sku` so chefs see cheaper alternatives immediately!
    """
    src = get_ingredient_obj(db_data, sku=source_sku)
    if not src:
        return []
    src_sku_clean = str(src.get("sku", "")).strip()
    src_ep_oz = get_ingredient_cost_per_oz(db_data, src["name"], True, sku=src_sku_clean)
    src_dept = str(src.get("department", ""))
    src_fam = str(src.get("canonical_family", ""))
    src_prim = str(src.get("primal_subgroup", ""))

    ranked: List[Tuple[Tuple[int, float, str], Dict[str, Any]]] = []
    for ing in db_data.get("ingredients", []):
        sk = str(ing.get("sku", "")).strip()
        if not sk or sk == src_sku_clean or is_non_food_item(ing) or bool(ing.get("is_archived", False)):
            continue
        is_m, is_z, _, _ = is_missing_or_unpriced_ing(ing)
        if is_m or is_z:
            continue
        cand_ep_oz = get_ingredient_cost_per_oz(db_data, ing["name"], True, sku=sk)
        delta_oz = cand_ep_oz - src_ep_oz
        pct_oz = ((delta_oz / src_ep_oz) * 100.0) if src_ep_oz > 0 else 0.0

        if str(ing.get("canonical_family", "")) == src_fam and str(ing.get("primal_subgroup", "")) == src_prim:
            tier_rank = 0
            match_badge = "🎯 Exact Cut/Primal Family"
        elif str(ing.get("canonical_family", "")) == src_fam:
            tier_rank = 1
            match_badge = "🧬 Same Canonical Family"
        elif str(ing.get("department", "")) == src_dept:
            tier_rank = 2
            match_badge = "📦 Same Department"
        else:
            tier_rank = 3
            match_badge = "🔄 Cross-Department SKU"

        entry = dict(ing)
        entry.update({
            "ep_cost_per_oz": round(cand_ep_oz, 4),
            "delta_per_oz": round(delta_oz, 4),
            "pct_delta_per_oz": round(pct_oz, 1),
            "match_badge": match_badge,
            "tier_rank": tier_rank,
        })
        ranked.append(((tier_rank, cand_ep_oz, ing["name"]), entry))

    ranked.sort(key=lambda x: x[0])
    return [x[1] for x in ranked[: max(1, int(top_k or 30))]]


def _calc_dish_single_portion_cost(db_ref: Dict[str, Any], rec_obj: Dict[str, Any], apply_fryer_oil: bool = True) -> float:
    base_p = max(1.0, float(rec_obj.get("base_portions", 1) or 1))
    tot = 0.0
    for it in rec_obj.get("items", []):
        oz = (float(it.get("qty", 0.0)) / base_p) * UNIT_TO_OZ.get(it.get("unit", "oz"), 1.0)
        if it.get("type") == "Ingredient":
            c_oz = get_ingredient_cost_per_oz(
                db_ref, it.get("name", ""), True, sku=str(it.get("sku", "")), prep_yield_pct=get_effective_line_prep_yield_pct(db_ref, it)
            )
        else:
            c_oz = get_sub_recipe_cost_per_oz(db_ref, it.get("name", ""), True)
        tot += oz * c_oz
    fry = get_recipe_fryer_oil_cost_and_oz(db_ref, rec_obj, scale_factor=(1.0 / base_p), apply_fryer_toggle=apply_fryer_oil)
    if fry["applies"]:
        tot += float(fry["cost_dollars"])
    return round(tot, 4)


def execute_bulk_active_sku_swap(
    db_data: Dict[str, Any],
    source_sku: str,
    target_sku: str,
    selected_recipe_names: Optional[List[str]] = None,
    archive_source_sku: bool = False,
) -> Dict[str, Any]:
    """
    Mass Active-Ingredient Find-and-Replace (`Priced SKU A -> Priced SKU B`):
      - Re-wires every T2 House Prep and T3 Menu Spec referencing `source_sku` (or filtered to `selected_recipe_names`)
        onto `target_sku` & `target_ing['name']`.
      - Optionally archives `source_sku` (zero R365/MarketMan `OLD_XXXX` clutter!).
    """
    src_ing = get_ingredient_obj(db_data, sku=source_sku)
    tgt_ing = get_ingredient_obj(db_data, sku=target_sku)
    if not src_ing or not tgt_ing:
        return {"ok": False, "updated_lines": 0, "impacted_preps": [], "impacted_dishes": []}

    src_sk = str(src_ing["sku"]).strip()
    src_nm_low = str(src_ing["name"]).strip().lower()
    tgt_sk = str(tgt_ing["sku"]).strip()
    tgt_nm = tgt_ing["name"]
    if src_sk == tgt_sk:
        return {"ok": False, "updated_lines": 0, "impacted_preps": [], "impacted_dishes": []}

    allowed_set = set(selected_recipe_names) if selected_recipe_names is not None else None
    updated_lines = 0
    direct_subs = set()

    for sub in db_data.get("sub_recipes", []):
        if allowed_set is not None and sub["name"] not in allowed_set:
            continue
        for it in sub.get("items", []):
            if it.get("type") == "Ingredient":
                if str(it.get("sku", "")).strip() == src_sk or str(it.get("name", "")).strip().lower() == src_nm_low:
                    it["sku"] = tgt_sk
                    it["name"] = tgt_nm
                    updated_lines += 1
                    direct_subs.add(sub["name"])

    all_impacted_subs = set(direct_subs)
    added = True
    while added:
        added = False
        for sub in db_data.get("sub_recipes", []):
            if sub["name"] in all_impacted_subs:
                continue
            if any(it.get("type") == "Sub-Recipe" and it.get("name") in all_impacted_subs for it in sub.get("items", [])):
                all_impacted_subs.add(sub["name"])
                added = True

    impacted_dishes: List[str] = []
    for rec in db_data.get("plated_recipes", []):
        hit_rec = False
        can_edit_rec = (allowed_set is None) or (rec["name"] in allowed_set)
        for it in rec.get("items", []):
            if can_edit_rec and it.get("type") == "Ingredient":
                if str(it.get("sku", "")).strip() == src_sk or str(it.get("name", "")).strip().lower() == src_nm_low:
                    it["sku"] = tgt_sk
                    it["name"] = tgt_nm
                    updated_lines += 1
                    hit_rec = True
            elif it.get("type") == "Sub-Recipe" and it.get("name") in all_impacted_subs:
                hit_rec = True
        if hit_rec:
            impacted_dishes.append(rec["name"])

    if archive_source_sku and updated_lines > 0:
        src_ing["is_archived"] = True

    if updated_lines > 0:
        db_data.setdefault("sync_logs", []).insert(0, {
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "connector": "🔁 Mass Active-SKU Swap",
            "mode": "Vault Bulk Replace",
            "summary": (
                f"Swapped {src_ing['name']} [{src_sk}] ➔ {tgt_nm} [{tgt_sk}] across {updated_lines} line(s) "
                f"({len(all_impacted_subs)} House Prep(s), {len(impacted_dishes)} Menu Spec(s))."
            ),
        })

    return {
        "ok": updated_lines > 0,
        "source_sku": src_sk,
        "source_name": src_ing["name"],
        "target_sku": tgt_sk,
        "target_name": tgt_nm,
        "updated_lines": updated_lines,
        "impacted_preps": sorted(all_impacted_subs),
        "impacted_dishes": sorted(impacted_dishes),
        "archived_source": bool(archive_source_sku and updated_lines > 0),
    }


def simulate_active_sku_swap(
    db_data: Dict[str, Any],
    source_sku: str,
    target_sku: str,
    selected_recipe_names: Optional[List[str]] = None,
    active_packet_beos: Optional[List[Dict[str, Any]]] = None,
    apply_fryer_oil: bool = True,
) -> Dict[str, Any]:
    """
    Non-Destructive What-If Pre-PO Margin Simulator:
      - Clones `db_data` in memory, executes `source_sku -> target_sku`, and compares exact
        T2 batch costs, T3 portion costs & Food Cost %, AND live Multi-BEO Master Order Guide PO dollars!
    """
    src_ing = get_ingredient_obj(db_data, sku=source_sku)
    tgt_ing = get_ingredient_obj(db_data, sku=target_sku)
    if not src_ing or not tgt_ing:
        return {"ok": False, "reason": "Select valid source and replacement SKUs."}

    src_ep_oz = get_ingredient_cost_per_oz(db_data, src_ing["name"], True, sku=str(src_ing["sku"]))
    tgt_ep_oz = get_ingredient_cost_per_oz(db_data, tgt_ing["name"], True, sku=str(tgt_ing["sku"]))
    oz_delta = tgt_ep_oz - src_ep_oz
    oz_delta_pct = ((oz_delta / src_ep_oz) * 100.0) if src_ep_oz > 0 else 0.0

    sim_db = json.loads(json.dumps(db_data))
    swap_res = execute_bulk_active_sku_swap(
        sim_db,
        source_sku=source_sku,
        target_sku=target_sku,
        selected_recipe_names=selected_recipe_names,
        archive_source_sku=False,
    )

    recipe_delta_rows: List[Dict[str, Any]] = []
    for sub_nm in swap_res["impacted_preps"]:
        s_orig = next((s for s in db_data.get("sub_recipes", []) if s["name"] == sub_nm), None)
        s_sim = next((s for s in sim_db.get("sub_recipes", []) if s["name"] == sub_nm), None)
        if not s_orig or not s_sim:
            continue
        b_oz = float(s_orig.get("batch_yield_qty", 1.0)) * UNIT_TO_OZ.get(s_orig.get("batch_yield_unit", "oz"), 1.0)
        c_bef = round(get_sub_recipe_cost_per_oz(db_data, sub_nm, True) * b_oz, 2)
        c_aft = round(get_sub_recipe_cost_per_oz(sim_db, sub_nm, True) * b_oz, 2)
        d_val = round(c_aft - c_bef, 2)
        recipe_delta_rows.append({
            "Tier": "🥣 T2 House Prep",
            "Recipe Name": sub_nm,
            "Outlet": s_orig.get("outlet", "Banquets"),
            "Unit Basis": f"Batch ({s_orig.get('batch_yield_qty', 1):g} {s_orig.get('batch_yield_unit', 'oz')})",
            "Before ($)": c_bef,
            "After ($)": c_aft,
            "Delta ($)": d_val,
            "Before FC%": "—",
            "After FC%": "—",
        })

    for rec_nm in swap_res["impacted_dishes"]:
        r_orig = next((r for r in db_data.get("plated_recipes", []) if r["name"] == rec_nm), None)
        r_sim = next((r for r in sim_db.get("plated_recipes", []) if r["name"] == rec_nm), None)
        if not r_orig or not r_sim:
            continue
        p_bef = _calc_dish_single_portion_cost(db_data, r_orig, apply_fryer_oil=apply_fryer_oil)
        p_aft = _calc_dish_single_portion_cost(sim_db, r_sim, apply_fryer_oil=apply_fryer_oil)
        sell_p = float(r_orig.get("current_menu_price", 0.0) or 0.0)
        fc_bef = f"{(p_bef / sell_p * 100.0):.1f}%" if sell_p > 0 else "—"
        fc_aft = f"{(p_aft / sell_p * 100.0):.1f}%" if sell_p > 0 else "—"
        recipe_delta_rows.append({
            "Tier": "🍽️ T3 Menu Spec",
            "Recipe Name": rec_nm,
            "Outlet": r_orig.get("outlet", "Banquets"),
            "Unit Basis": "1 Portion / Serving",
            "Before ($)": round(p_bef, 2),
            "After ($)": round(p_aft, 2),
            "Delta ($)": round(p_aft - p_bef, 2),
            "Before FC%": fc_bef,
            "After FC%": fc_aft,
        })

    po_impact = None
    if active_packet_beos:
        g_bef = build_consolidated_packet_order_guide(db_data, active_packet_beos, apply_fryer_oil=apply_fryer_oil)
        g_aft = build_consolidated_packet_order_guide(sim_db, active_packet_beos, apply_fryer_oil=apply_fryer_oil)
        po_impact = {
            "active_beo_count": g_bef["active_beo_count"],
            "total_covers": g_bef["total_covers"],
            "po_before": g_bef["po_total"],
            "po_after": g_aft["po_total"],
            "po_delta_dollars": round(g_aft["po_total"] - g_bef["po_total"], 2),
            "cogs_before": g_bef["total_food_bev_cogs"],
            "cogs_after": g_aft["total_food_bev_cogs"],
            "cogs_delta_dollars": round(g_aft["total_food_bev_cogs"] - g_bef["total_food_bev_cogs"], 2),
            "verified_fc_before": g_bef["verified_food_fc_pct"],
            "verified_fc_after": g_aft["verified_food_fc_pct"],
        }

    return {
        "ok": True,
        "source_sku": str(src_ing["sku"]),
        "source_name": src_ing["name"],
        "source_vendor": src_ing.get("vendor", ""),
        "source_ep_oz": round(src_ep_oz, 4),
        "target_sku": str(tgt_ing["sku"]),
        "target_name": tgt_ing["name"],
        "target_vendor": tgt_ing.get("vendor", ""),
        "target_ep_oz": round(tgt_ep_oz, 4),
        "ep_oz_delta": round(oz_delta, 4),
        "ep_oz_delta_pct": round(oz_delta_pct, 1),
        "updated_lines": swap_res["updated_lines"],
        "impacted_preps": swap_res["impacted_preps"],
        "impacted_dishes": swap_res["impacted_dishes"],
        "recipe_delta_rows": recipe_delta_rows,
        "po_impact": po_impact,
    }


def calculate_banquet_margin_xray_diagnostic(
    db_data: Dict[str, Any],
    active_packet_beos: Optional[List[Dict[str, Any]]] = None,
    est_annual_banquet_food_rev: Optional[float] = None,
    packets_per_year: float = 26.0,
) -> Dict[str, Any]:
    """
    48-Hour Banquet Margin X-Ray Diagnostic Calculator (Sales Sandbox Mode 2 & Live Showcase):
      - Auto-calculates all 4 recoverable hotel banquet margin-leak buckets from a prospect's
        uploaded 30-day invoices, core banquet recipes, and weekly/bi-weekly Delphi BEO packet.
    """
    s = db_data.get("settings", {})
    roi_led = ensure_pilot_roi_ledger(db_data)
    cnt = roi_led.get("counters", {})
    cyc_per_yr = max(12.0, float(packets_per_year or 26.0))

    pkt_guide = (
        build_consolidated_packet_order_guide(db_data, active_packet_beos, include_sterno_on_po=True)
        if active_packet_beos
        else None
    )

    if est_annual_banquet_food_rev and float(est_annual_banquet_food_rev) > 0:
        annual_rev = round(float(est_annual_banquet_food_rev), 2)
    elif pkt_guide and pkt_guide["total_food_revenue"] > 0:
        annual_rev = round(max(float(s.get("monthly_food_revenue_forecast", 85000.0)) * 12.0, pkt_guide["total_food_revenue"] * cyc_per_yr), 2)
    else:
        annual_rev = round(max(1020000.0, float(s.get("monthly_food_revenue_forecast", 200000.0)) * 12.0), 2)

    logged_spikes = float(cnt.get("price_spikes_caught_dollars", 0.0) or 0.0)
    hist_spikes = sum(
        max(0.0, float(h.get("new_price", 0.0)) - float(h.get("old_price", 0.0)))
        for h in db_data.get("price_history", [])
        if float(h.get("pct_change", 0.0) or 0.0) >= 5.0 or float(h.get("creep_30d_pct", 0.0) or 0.0) >= 5.0
    )
    cycle_spike_leak = round(max(logged_spikes, hist_spikes), 2)
    annual_spike_recovery = round(cycle_spike_leak * 24.0, 2)

    pkt_case_save = float(pkt_guide["po_rounding_savings_dollars"]) if pkt_guide else float(cnt.get("packet_case_consolidation_saved_dollars", 0.0) or 0.0)
    cycle_case_leak = round(pkt_case_save, 2)
    annual_case_recovery = round(cycle_case_leak * cyc_per_yr, 2)

    nf_vault_sum = sum(float(i.get("price", 0.0) or 0.0) for i in db_data.get("ingredients", []) if is_non_food_item(i))
    logged_ose = float(cnt.get("ose_quarantined_dollars", 0.0) or 0.0)
    pkt_ose = float(pkt_guide["total_ose_cost"]) if pkt_guide else 0.0
    cycle_ose_leak = round(max(logged_ose, nf_vault_sum, pkt_ose), 2)
    annual_ose_recovery = round(cycle_ose_leak * 12.0, 2)

    incl_phantom_cycle = 0.0
    comp_meals_cnt = 0
    if active_packet_beos:
        for b in active_packet_beos:
            if not b.get("is_no_food_beo"):
                comp_meals_cnt += int(b.get("comp_performer_meals", 0) or 0)
                if b.get("is_price_inclusive"):
                    incl_phantom_cycle += max(0.0, (float(b["price_per_person"]) - float(b["net_food_price_per_person"])) * int(b["effective_guests"]))
    else:
        incl_phantom_cycle = float(cnt.get("inclusive_phantom_rev_stripped_dollars", 0.0) or 0.0)
        comp_meals_cnt = int(cnt.get("comp_meals_captured_count", 0) or 0)

    pkt_food_cogs = float(pkt_guide["total_food_cogs"]) if pkt_guide else (annual_rev / cyc_per_yr * 0.27)
    cycle_overprep_cogs_saved = round((pkt_food_cogs * 0.045) + (comp_meals_cnt * 18.50), 2)
    annual_overprep_recovery = round(cycle_overprep_cogs_saved * cyc_per_yr, 2)
    annual_phantom_rev_exposed = round(incl_phantom_cycle * cyc_per_yr, 2)

    total_cycle_hard_leak = round(cycle_spike_leak + cycle_case_leak + cycle_ose_leak + cycle_overprep_cogs_saved, 2)
    total_annual_recoverable = round(annual_spike_recovery + annual_case_recovery + annual_ose_recovery + annual_overprep_recovery, 2)

    hourly_equiv = float(roi_led.get("salaried_chef_hourly_equiv", 40.87) or 40.87)
    annual_chef_hours_reclaimed = 364.0
    annual_chef_labor_value = round(annual_chef_hours_reclaimed * hourly_equiv, 2)

    recoverable_bps = int(round((total_annual_recoverable / annual_rev) * 10000.0)) if annual_rev > 0 else 0
    recoverable_pct_pts = round((total_annual_recoverable / annual_rev) * 100.0, 2) if annual_rev > 0 else 0.0

    tier1_annual = 4788.00   # $399/mo — Sub-$5,000 GM OpEx Gate
    tier2_annual = 7188.00   # $599/mo — v2.0 Full F&B, Bar, Payroll & DOF Pro
    tier3_annual = 8988.00   # $749/mo (1-24 Hotels; $699/mo @ 25-49; $649/mo @ 50-100+)
    two_tool_stack_annual = 12300.00  # MarginEdge ($6,000) + Tripleseat ($6,300)
    franken_stack_annual = two_tool_stack_annual
    stack_savings_tier1 = round(two_tool_stack_annual - tier1_annual, 2)  # $7,512/yr
    stack_savings_tier2 = round(two_tool_stack_annual - tier2_annual, 2)  # $5,112/yr
    stack_savings_tier3 = round(two_tool_stack_annual - tier3_annual, 2)  # $3,312/yr
    setup_std = 2250.00
    setup_host_net = 1850.00

    t1_yr1_total_host = round(tier1_annual + setup_host_net, 2)
    t2_yr1_total_host = round(tier2_annual + setup_host_net, 2)

    t1_roi_mult = round(total_annual_recoverable / tier1_annual, 1) if total_annual_recoverable > 0 else 0.0
    t2_roi_mult = round(total_annual_recoverable / tier2_annual, 1) if total_annual_recoverable > 0 else 0.0
    t1_payback_weeks = round((tier1_annual / total_annual_recoverable) * 52.0, 1) if total_annual_recoverable > 0 else 0.0
    t1_breakeven_bps = int(round((tier1_annual / annual_rev) * 10000.0)) if annual_rev > 0 else 20
    t2_breakeven_bps = int(round((tier2_annual / annual_rev) * 10000.0)) if annual_rev > 0 else 25

    bucket_rows = [
        {
            "Leak Bucket": "1. Purveyor Price Spikes & 30-Day Stair-Step Creep (>5%)",
            "Sample / Cycle Leak ($)": cycle_spike_leak,
            "Annualized GOP Recovery ($)": annual_spike_recovery,
            "USALI Impact": "GL 7100 / 7110 Direct COGS Protection",
            "Evidence Found in Files": f"{len(db_data.get('price_history', []))} price step(s) audited before reorder",
        },
        {
            "Leak Bucket": "2. Whole-Packet Pre-Rounding Case Consolidation",
            "Sample / Cycle Leak ($)": cycle_case_leak,
            "Annualized GOP Recovery ($)": annual_case_recovery,
            "USALI Impact": "Eliminates Broken-Case Over-Ordering & Spoilage",
            "Evidence Found in Files": (
                f"Consolidated {pkt_guide['active_beo_count']} BEOs ({pkt_guide['total_covers']:,} covers) before case rounding"
                if pkt_guide else f"Projected @ {cyc_per_yr:g} BEO packets/yr"
            ),
        },
        {
            "Leak Bucket": "3. Non-Food OS&E & Sterno Stripped from Food GL 7100",
            "Sample / Cycle Leak ($)": cycle_ose_leak,
            "Annualized GOP Recovery ($)": annual_ose_recovery,
            "USALI Impact": "Cleans False Food Cost % Inflation (GL 7320 / 7325)",
            "Evidence Found in Files": f"{sum(1 for i in db_data.get('ingredients', []) if is_non_food_item(i))} Non-Food / Sterno SKUs auto-quarantined",
        },
        {
            "Leak Bucket": "4. Buffet Split, Empty-Chair Preset & Comp-Meal COGS Control",
            "Sample / Cycle Leak ($)": cycle_overprep_cogs_saved,
            "Annualized GOP Recovery ($)": annual_overprep_recovery,
            "USALI Impact": f"Cuts Buffet Over-Prep (+${annual_phantom_rev_exposed:,.0f}/yr ++ Rev Distortion Exposed)",
            "Evidence Found in Files": f"{comp_meals_cnt} unbilled comp meal(s) + dynamic multi-protein buffet pulls",
        },
        {
            "Leak Bucket": "📦 TOTAL RECOVERABLE BANQUET MARGIN (HARD DOLLARS)",
            "Sample / Cycle Leak ($)": total_cycle_hard_leak,
            "Annualized GOP Recovery ($)": total_annual_recoverable,
            "USALI Impact": f"+{recoverable_bps} bps (+{recoverable_pct_pts:.2f}% GOP Improvement)",
            "Evidence Found in Files": f"Plus {annual_chef_hours_reclaimed:.0f}+ Reclaimed Executive Chef Hours/Yr (${annual_chef_labor_value:,.0f} value)",
        },
    ]

    return {
        "property_name": s.get("property_name", "Prospect Hotel"),
        "annual_banquet_food_rev": annual_rev,
        "packets_per_year": cyc_per_yr,
        "sku_count": len(db_data.get("ingredients", [])),
        "recipe_count": len(db_data.get("plated_recipes", [])) + len(db_data.get("sub_recipes", [])),
        "beo_count": len(active_packet_beos or []),
        "verified_packet_fc_pct": pkt_guide["verified_food_fc_pct"] if pkt_guide else None,
        "total_cycle_hard_leak": total_cycle_hard_leak,
        "total_annual_recoverable": total_annual_recoverable,
        "annual_phantom_rev_exposed": annual_phantom_rev_exposed,
        "annual_chef_hours_reclaimed": annual_chef_hours_reclaimed,
        "annual_chef_labor_value": annual_chef_labor_value,
        "recoverable_bps": recoverable_bps,
        "recoverable_pct_pts": recoverable_pct_pts,
        "tier1_annual": tier1_annual,
        "tier2_annual": tier2_annual,
        "tier3_annual": tier3_annual,
        "two_tool_stack_annual": two_tool_stack_annual,
        "franken_stack_annual": franken_stack_annual,
        "stack_savings_tier1": stack_savings_tier1,
        "stack_savings_tier2": stack_savings_tier2,
        "stack_savings_tier3": stack_savings_tier3,
        "setup_std": setup_std,
        "setup_host_net": setup_host_net,
        "t1_yr1_total_host": t1_yr1_total_host,
        "t2_yr1_total_host": t2_yr1_total_host,
        "t1_roi_mult": t1_roi_mult,
        "t2_roi_mult": t2_roi_mult,
        "t1_payback_weeks": t1_payback_weeks,
        "t1_breakeven_bps": t1_breakeven_bps,
        "t2_breakeven_bps": t2_breakeven_bps,
        "bucket_rows": bucket_rows,
    }


def build_gm_xray_proposal_excel_bytes(db_data: Dict[str, Any], xray_res: Dict[str, Any]) -> bytes:
    """
    Exports the Branded 1-Page Obsidian Black (#0F1115) & Seared Copper (#B85D19)
    '48-Hour Banquet Margin X-Ray & Sub-$5K GM OpEx Proposal' (.xlsx) with ZERO Client PII!
    """
    import pandas as pd

    prop_nm = xray_res["property_name"]
    summary_df = pd.DataFrame(xray_res["bucket_rows"])

    pricing_df = pd.DataFrame([
        {
            "Commercial Option": "Tier 1 — Banquet Core (Sub-$5,000 GM OpEx Sign-Off!)",
            "Monthly Rate": "$399 / mo",
            "Annual Subscription": f"${xray_res['tier1_annual']:,.2f} / yr",
            "Breakeven Hurdle": f"{xray_res['t1_breakeven_bps']} bps ({xray_res['t1_breakeven_bps']/100:.2f}%)",
            "Projected ROI Multiple": f"{xray_res['t1_roi_mult']:.1f}x Annual Subscription",
            "Est. Payback": f"{xray_res['t1_payback_weeks']:.1f} Weeks",
            "Approval Authority": "Property GM Discretionary OpEx (< $5,000 Gate • Zero IT Wait)",
        },
        {
            "Commercial Option": "Tier 2 — Full F&B, Bar, Payroll & DOF 2-Tier GL Pro",
            "Monthly Rate": "$599 / mo",
            "Annual Subscription": f"${xray_res['tier2_annual']:,.2f} / yr",
            "Breakeven Hurdle": f"{xray_res['t2_breakeven_bps']} bps ({xray_res['t2_breakeven_bps']/100:.2f}%)",
            "Projected ROI Multiple": f"{xray_res['t2_roi_mult']:.1f}x Annual Subscription",
            "Est. Payback": f"{round((xray_res['tier2_annual'] / max(1.0, xray_res['total_annual_recoverable'])) * 52.0, 1):.1f} Weeks",
            "Approval Authority": f"Saves ${xray_res['stack_savings_tier2']:,.0f}/yr vs. $12,300/yr 2-Tool Catering & Kitchen Stack",
        },
        {
            "Commercial Option": "Tier 3 — Enterprise Portfolio & 5:00 AM Automated Sync (Volume-Tiered)",
            "Monthly Rate": "$749 / $699 / $649",
            "Annual Subscription": "$8,988 (1-24) | $8,388 (25-49) | $7,788 (50-100+)",
            "Breakeven Hurdle": f"{int(round((8988.0 / max(1.0, xray_res['annual_banquet_food_rev'])) * 10000.0))} bps",
            "Projected ROI Multiple": f"{round(xray_res['total_annual_recoverable'] / 8988.0, 1):.1f}x Annual Subscription",
            "Est. Payback": f"{round((8988.0 / max(1.0, xray_res['total_annual_recoverable'])) * 52.0, 1):.1f} Weeks",
            "Approval Authority": "Automated Back-Office Sync (Delphi.fdc + BirchStreet/ProfitSword + PlateSigma™)",
        },
        {
            "Commercial Option": "2-Day Founder-Led On-Site Chef Orientation (Host-Hotel Net)",
            "Monthly Rate": "One-Time",
            "Annual Subscription": f"${xray_res['setup_host_net']:,.2f} net (${xray_res['setup_std']:,.0f} - $400 Host Credit)",
            "Breakeven Hurdle": "48-Hour Turnkey Buildout",
            "Projected ROI Multiple": "Eliminates DIY Buildout Graveyard",
            "Est. Payback": "Immediate Day-2 Live BEO Run",
            "Approval Authority": "-$400 Host-Hotel Credit w/ 2 Comped Single-King Nights + Breakfast",
        },
    ])

    evidence_rows: List[Dict[str, Any]] = []
    for h in db_data.get("price_history", [])[-25:]:
        evidence_rows.append({
            "Audit Finding Type": "🚨 Price Spike / 30d Creep",
            "SKU": h.get("sku", ""),
            "Item Description": h.get("name", ""),
            "Purveyor": h.get("vendor", ""),
            "Detail": f"${float(h.get('old_price', 0)):.2f} ➔ ${float(h.get('new_price', 0)):.2f} ({float(h.get('pct_change', 0)):+.1f}%)",
        })
    for nf in [i for i in db_data.get("ingredients", []) if is_non_food_item(i)][:25]:
        evidence_rows.append({
            "Audit Finding Type": "📦 Non-Food OS&E Quarantined",
            "SKU": nf.get("sku", ""),
            "Item Description": nf.get("name", ""),
            "Purveyor": nf.get("vendor", ""),
            "Detail": f"${float(nf.get('price', 0)):.2f} routed to GL {nf.get('gl_code', '7320')} ({nf.get('canonical_family', 'OS&E')})",
        })
    if not evidence_rows:
        evidence_rows.append({
            "Audit Finding Type": "ℹ️ Ready for File Drop",
            "SKU": "—",
            "Item Description": "Drop 30-Day Invoices + Recipes + BEO Packet to populate SKU-level audit lines.",
            "Purveyor": "—",
            "Detail": "Zero Client PII Stored",
        })
    evidence_df = pd.DataFrame(evidence_rows)

    launch_df = pd.DataFrame([
        {"Window": "Day 1 (On-Site AM)", "Milestone": "30-Day Multi-Purveyor Invoice & Liquor Catalog Ingestion", "Deliverable": "100% SKUs priced, Split Taxes verified, Non-Food/Sterno quarantined out of GL 7100"},
        {"Window": "Day 1 (On-Site PM)", "Milestone": "Chef Master Recipe Workbook Batch Conversion & Butcher Yields", "Deliverable": "T1 ➔ T2 ➔ T3 SigmaTree™ DAG linked with Whole-PSMO & Prep yields locked"},
        {"Window": "Day 2 (On-Site AM)", "Milestone": "Live Weekly Delphi BEO Packet Run & Rolling 7-Day Delta Baseline", "Deliverable": "Purveyor-Split Master PO + The Fireline T-30m Hot-Box Ready Timeline printed"},
        {"Window": "Day 2 (On-Site PM)", "Milestone": "Executive Chef, F&B Director & GM Sign-Off Briefing", "Deliverable": "Day-1 Verified Theoretical FC% locked into PII-free Pilot ROI Ledger"},
    ])

    return build_printable_excel_bytes(
        report_title=f"🎯 48-HOUR BANQUET MARGIN X-RAY & GM OPEX PROPOSAL — {prop_nm.upper()}",
        subtitle=(
            f"Est. Annual Banquet Food Rev: ${xray_res['annual_banquet_food_rev']:,.0f} | "
            f"Recoverable GOP Margin: ${xray_res['total_annual_recoverable']:,.2f}/yr (+{xray_res['recoverable_bps']} bps) | "
            f"Tier 1 Sub-$5K GM OpEx: $4,788/yr ({xray_res['t1_roi_mult']:.1f}x ROI • Payback in {xray_res['t1_payback_weeks']:.1f} Wks)"
        ),
        sheets_dict={
            "1. Executive GM X-Ray": summary_df,
            "2. Sub-5K OpEx ROI & Pricing": pricing_df,
            "3. SKU & GL Audit Evidence": evidence_df,
            "4. 48-Hr Turnkey Launch Plan": launch_df,
        },
    )


# ==============================================================================
# v9.4.0 BATCH 2: 2-TIER USALI GENERAL LEDGER (`MAIN DEPT` + `SUB-GL CODE`),
#                 DOUBLETREE DOWNTOWN TULSA GL PRESET (PILOT ONLY), AND
#                 PER-OUTLET MULTI-PURVEYOR USALI P&L SHOCK SIMULATOR
# ==============================================================================

def resolve_birchstreet_gl_full(
    ing: Dict[str, Any],
    custom_gl_config: Optional[Any] = None,
) -> Dict[str, str]:
    """Returns full 2-Tier GL metadata (`gl_dept_code`, `gl_dept_name`, `gl_name`, `gl_code`, `account_type`) for any SKU."""
    gl_rows = normalize_birchstreet_gl_table(custom_gl_config)
    gl_nm, gl_cd, gl_tp = resolve_birchstreet_gl(ing, gl_rows)
    hit = next((r for r in gl_rows if r["gl_name"] == gl_nm and r["gl_code"] == gl_cd), None)
    if hit is None:
        hit = next((r for r in gl_rows if r["gl_name"] == gl_nm), None)
    if hit is not None:
        return {
            "gl_dept_code": hit.get("gl_dept_code", "260"),
            "gl_dept_name": hit.get("gl_dept_name", "260 — Banquets & Culinary"),
            "gl_name": gl_nm,
            "gl_code": gl_cd,
            "account_type": gl_tp,
        }
    d_c, d_n = infer_gl_dept_from_code(gl_cd, gl_nm, gl_tp)
    return {
        "gl_dept_code": d_c,
        "gl_dept_name": d_n,
        "gl_name": gl_nm,
        "gl_code": gl_cd,
        "account_type": gl_tp,
    }


def restamp_all_vault_skus_with_gl_table(db_data: Dict[str, Any]) -> int:
    """Re-stamps 2-Tier `gl_dept_code`, `gl_dept_name`, `gl_class`, `gl_code`, and `gl_account_type` across every Vault SKU."""
    gl_tbl = normalize_birchstreet_gl_table(db_data.get("settings", {}).get("birchstreet_gl_table"))
    cnt = 0
    for ing in db_data.get("ingredients", []):
        full_gl = resolve_birchstreet_gl_full(ing, gl_tbl)
        ing["gl_dept_code"] = full_gl["gl_dept_code"]
        ing["gl_dept_name"] = full_gl["gl_dept_name"]
        ing["gl_class"] = full_gl["gl_name"]
        ing["gl_code"] = full_gl["gl_code"]
        ing["gl_account_type"] = full_gl["account_type"]
        cnt += 1
    return cnt


def apply_doubletree_downtown_gl_preset(db_data: Dict[str, Any]) -> Dict[str, Any]:
    """
    Loads DoubleTree Downtown Tulsa's complete 2-Tier General Ledger (`200 Rooms`, `250 Food 1`,
    `260 Food 11`, `350 Beverage 1`, `360 Beverage 11`, `650 Retail` — 40 exact `XXXXXXXXXXX.000` accounts)
    into `db_data['settings']['birchstreet_gl_table']` and re-stamps all Vault SKUs!
    """
    s = db_data.setdefault("settings", {})
    s["gl_departments"] = [dict(d) for d in DOUBLETREE_DOWNTOWN_GL_DEPARTMENTS]
    s["birchstreet_gl_table"] = [dict(r) for r in DOUBLETREE_DOWNTOWN_GL_TABLE]
    s["v940_dt_downtown_gls_loaded"] = True
    s["wizard_gl_confirmed"] = True
    for ing in db_data.get("ingredients", []):
        ing.pop("custom_gl_class", None)
    stamped = restamp_all_vault_skus_with_gl_table(db_data)
    return {"gl_account_count": len(s["birchstreet_gl_table"]), "departments": len(s["gl_departments"]), "skus_stamped": stamped}


def apply_standard_usali_gl_preset(db_data: Dict[str, Any]) -> Dict[str, Any]:
    """Loads clean generic 2-Tier USALI Hotel General Ledger accounts (safe for external Zoom Sales Sandbox demos!)."""
    s = db_data.setdefault("settings", {})
    s["gl_departments"] = [dict(d) for d in DEFAULT_USALI_GL_DEPARTMENTS]
    s["birchstreet_gl_table"] = [dict(r) for r in DEFAULT_BIRCHSTREET_GL_TABLE]
    for ing in db_data.get("ingredients", []):
        ing.pop("custom_gl_class", None)
    stamped = restamp_all_vault_skus_with_gl_table(db_data)
    return {"gl_account_count": len(s["birchstreet_gl_table"]), "departments": len(s["gl_departments"]), "skus_stamped": stamped}


def _classify_uploaded_gl_account(gl_code: str, gl_name: str, dept_hint: str = "") -> Tuple[str, str, str]:
    """
    Infers `(account_type, system_anchor, match_keywords)` for any uploaded hotel GL line
    from BirchStreet, ProfitSword, M3, Sage Intacct, or Accounting CSV/XLSX/PDF exports.
    """
    blob = f"{gl_code} {gl_name} {dept_hint}".lower()
    if any(k in blob for k in ("payroll", "salary", "salaries", "wages", "benefits", "health insurance", "workers comp", "server", "runner", "bartender labor", "contract labor", "cl ", "pr ")):
        return "Payroll & Contract Labor (Ref)", "", ""
    if any(k in blob for k in ("employee meal", "staff meal", "cafeteria", "team member meal")):
        return "COGS - Employee Meals", "Employee Meals", "employee meal, staff cafe"
    if any(k in blob for k in ("sterno", "chafing fuel", "kitchen fuel", "banquet fuel", "wick fuel", "butane")):
        return "OpEx - Banquet Fuel", "Banquet Fuel & Sterno", "sterno, chafing fuel, wick, butane"
    if any(k in blob for k in ("linen", "napkin rental", "tablecloth", "laundry")):
        return "OpEx - Linen & Laundry", "Banquet Linen Rental", "linen, tablecloth, napkin rental"
    if any(k in blob for k in ("foil", "film", "wrap", "parchment", "plastic bag", "trash bag", "liner", "gloves", "glove")):
        return "OpEx - Kitchen Wrap/Bags", "Kitchen Foil & Wrap", "foil, film, plastic wrap, parchment, gloves"
    if any(k in blob for k in ("paper", "packaging", "to-go", "togo", "clamshell", "disposable", "cup", "napkin", "straw", "cutlery")):
        return "OpEx - Paper & Packaging", "Paper & Packaging", "clamshell, to-go, cup, lid, paper, napkin"
    if any(k in blob for k in ("chemical", "cleaning", "sanitizer", "dishwash", "detergent", "janitorial")):
        return "OpEx - Cleaning/Chem", "Cleaning & Chemicals", "sanitizer, detergent, soap, degreaser"
    if any(k in blob for k in ("china", "glass", "silver", "smallware", "utensil", "equipment")):
        return "OpEx - China/Glass/Smallwares", "Smallwares & Equipment", "bar mat, jigger, shaker, tongs, pan"
    if any(k in blob for k in ("music", "entertainment", "license", "permit", "decor", "floral")):
        return "OpEx - Licenses/Music/Contract", "", ""
    if any(k in blob for k in ("complimentary", "comp f&b", "welcome cookie", "rooms comp", "guest amenities")) or str(gl_code).startswith("200"):
        return "COGS - Rooms Comp F&B", "Complimentary F&B", "welcome cookie, comp"
    if any(k in blob for k in ("retail", "market", "sundry", "pantry shop", "made market", "gift shop")) or str(gl_code).startswith("650"):
        return "COGS - Retail / Sundry", "Retail / Market", "market, sundry, retail"
    if any(k in blob for k in ("liquor", "spirits", "wine", "beer", "beverage", "bar cost", "bar cogs", "draft", "keg", "mixer")) or str(gl_code).startswith(("350", "360", "7110")):
        if "wine" in blob:
            return "COGS - Beverage", "Wine COGS", "wine, champagne, prosecco"
        if "beer" in blob or "draft" in blob or "keg" in blob:
            return "COGS - Beverage", "Beer COGS", "beer, draft, keg, seltzer"
        return "COGS - Beverage", "Liquor & Bar COGS", "vodka, bourbon, tequila, gin, rum, liquor"
    if any(k in blob for k in ("food cost", "cost of food", "food cogs", "meat", "seafood", "produce", "dairy", "poultry", "grocery", "bakery", "coffee", "tea", "banquet food")) or str(gl_code).startswith(("250", "260", "7100")):
        return "COGS - Food", "Food COGS", "beef, chicken, pork, seafood, produce, dairy, grocery"
    return "OpEx - Custom Operating Supply", "", ""


def parse_hotel_gl_chart_upload(
    file_bytes: Optional[bytes] = None,
    filename: str = "",
    raw_text: str = "",
) -> Dict[str, Any]:
    """
    Universal 2-Tier Hotel Chart of Accounts Parser (BirchStreet / ProfitSword / M3 / Excel / CSV / PDF / Paste):
      - Accepts `.xlsx`, `.xls`, `.csv`, `.pdf`, or pasted text (`GL Code | Description` or `Dept | Code | Description`).
      - Auto-infers Tier 1 Main GL Department, Tier 2 Sub-GL Code & Description, P&L Treatment, System Anchor & Keywords.
    """
    import pandas as pd

    parsed_candidates: List[Dict[str, str]] = []
    fn_low = str(filename or "").strip().lower()

    if file_bytes:
        if fn_low.endswith((".xlsx", ".xls")):
            try:
                xl_df = pd.read_excel(io.BytesIO(file_bytes))
                cols_low = {str(c).strip().lower(): c for c in xl_df.columns}
                code_col = next((c for k, c in cols_low.items() if any(t in k for t in ("gl_code", "account code", "account #", "acct", "sub-gl code", "gl #", "code", "number"))), None)
                name_col = next((c for k, c in cols_low.items() if any(t in k for t in ("gl_name", "description", "account name", "sub-gl desc", "name", "title"))), None)
                dept_col = next((c for k, c in cols_low.items() if any(t in k for t in ("dept", "department", "tier 1", "main gl"))), None)
                type_col = next((c for k, c in cols_low.items() if any(t in k for t in ("account_type", "treatment", "p&l", "bucket", "type", "category"))), None)
                if code_col is None and len(xl_df.columns) >= 2:
                    code_col, name_col = xl_df.columns[0], xl_df.columns[1]
                for _, rw in xl_df.iterrows():
                    cd = str(rw.get(code_col, "") if code_col is not None else "").strip()
                    nm = str(rw.get(name_col, "") if name_col is not None else "").strip()
                    dp = str(rw.get(dept_col, "") if dept_col is not None else "").strip()
                    tp = str(rw.get(type_col, "") if type_col is not None else "").strip()
                    if cd.lower() in ("", "nan", "none") and nm.lower() in ("", "nan", "none"):
                        continue
                    parsed_candidates.append({"gl_code": "" if cd.lower() == "nan" else cd, "gl_name": "" if nm.lower() == "nan" else nm, "gl_dept_name": "" if dp.lower() == "nan" else dp, "account_type": "" if tp.lower() == "nan" else tp})
            except Exception as exc:
                return {"ok": False, "rows": [], "reason": f"Could not read Excel file: {exc}"}
        elif fn_low.endswith(".csv"):
            try:
                csv_df = pd.read_csv(io.BytesIO(file_bytes))
                cols_low = {str(c).strip().lower(): c for c in csv_df.columns}
                code_col = next((c for k, c in cols_low.items() if any(t in k for t in ("gl_code", "account code", "account #", "acct", "sub-gl code", "gl #", "code", "number"))), None)
                name_col = next((c for k, c in cols_low.items() if any(t in k for t in ("gl_name", "description", "account name", "sub-gl desc", "name", "title"))), None)
                dept_col = next((c for k, c in cols_low.items() if any(t in k for t in ("dept", "department", "tier 1", "main gl"))), None)
                type_col = next((c for k, c in cols_low.items() if any(t in k for t in ("account_type", "treatment", "p&l", "bucket", "type", "category"))), None)
                if code_col is None and len(csv_df.columns) >= 2:
                    code_col, name_col = csv_df.columns[0], csv_df.columns[1]
                for _, rw in csv_df.iterrows():
                    cd = str(rw.get(code_col, "") if code_col is not None else "").strip()
                    nm = str(rw.get(name_col, "") if name_col is not None else "").strip()
                    dp = str(rw.get(dept_col, "") if dept_col is not None else "").strip()
                    tp = str(rw.get(type_col, "") if type_col is not None else "").strip()
                    if cd.lower() in ("", "nan", "none") and nm.lower() in ("", "nan", "none"):
                        continue
                    parsed_candidates.append({"gl_code": "" if cd.lower() == "nan" else cd, "gl_name": "" if nm.lower() == "nan" else nm, "gl_dept_name": "" if dp.lower() == "nan" else dp, "account_type": "" if tp.lower() == "nan" else tp})
            except Exception as exc:
                return {"ok": False, "rows": [], "reason": f"Could not read CSV file: {exc}"}
        elif fn_low.endswith(".pdf"):
            try:
                import pypdf
                reader = pypdf.PdfReader(io.BytesIO(file_bytes))
                raw_text = "\n".join((p.extract_text() or "") for p in reader.pages)
            except Exception as exc:
                return {"ok": False, "rows": [], "reason": f"Could not extract text from PDF: {exc}"}
        else:
            try:
                raw_text = file_bytes.decode("utf-8", errors="ignore")
            except Exception:
                raw_text = ""

    if raw_text and not parsed_candidates:
        for ln in str(raw_text).splitlines():
            clean_l = ln.strip()
            if not clean_l or clean_l.lower().startswith(("gl code", "account code", "dept", "main gl")):
                continue
            if any(sep in clean_l for sep in ("\t", "|", ",")):
                parts = [p.strip() for p in re.split(r"[\t|,]+", clean_l) if p.strip()]
                if len(parts) >= 3 and re.match(r"^\d{2,4}\b", parts[0]):
                    parsed_candidates.append({"gl_dept_name": parts[0], "gl_code": parts[1], "gl_name": parts[2], "account_type": parts[3] if len(parts) >= 4 else ""})
                elif len(parts) >= 2:
                    parsed_candidates.append({"gl_dept_name": "", "gl_code": parts[0], "gl_name": parts[1], "account_type": parts[2] if len(parts) >= 3 else ""})
            else:
                m_gl = re.match(r"^([0-9][0-9A-Za-z.\-]{2,20})\s*[-:–—]?\s+(.+)$", clean_l)
                if m_gl:
                    parsed_candidates.append({"gl_dept_name": "", "gl_code": m_gl.group(1).strip(), "gl_name": m_gl.group(2).strip(), "account_type": ""})

    if not parsed_candidates:
        return {"ok": False, "rows": [], "reason": "No GL account rows detected. Drop a CSV/Excel/PDF Chart of Accounts or paste lines like '7100-01 | Food Cost - Banquets'."}

    final_rows: List[Dict[str, str]] = []
    seen_codes: set = set()
    for idx_c, cand in enumerate(parsed_candidates, 1):
        cd = str(cand.get("gl_code", "")).strip()
        nm = str(cand.get("gl_name", "")).strip()
        if not cd and not nm:
            continue
        dedup_k = (cd.lower(), nm.lower())
        if dedup_k in seen_codes:
            continue
        seen_codes.add(dedup_k)

        dp_hint = str(cand.get("gl_dept_name", "")).strip()
        tp_hint = str(cand.get("account_type", "")).strip()
        inf_tp, inf_anc, inf_kw = _classify_uploaded_gl_account(cd, nm, dp_hint)
        final_tp = tp_hint if tp_hint in BIRCHSTREET_GL_ACCOUNT_TYPES else inf_tp
        inf_dc, inf_dn = infer_gl_dept_from_code(cd, nm, final_tp)
        final_dn = dp_hint or inf_dn
        m_dc = re.match(r"^(\d{2,4})\b", final_dn)
        final_dc = m_dc.group(1) if m_dc else inf_dc

        final_rows.append({
            "gl_id": f"mapped_{idx_c}_{re.sub(r'[^a-z0-9]+', '', cd.lower())[:10] or idx_c}",
            "gl_dept_code": final_dc,
            "gl_dept_name": final_dn,
            "gl_code": cd or f"7000-{idx_c:02d}",
            "gl_name": nm or f"GL Account {cd}",
            "account_type": final_tp,
            "system_anchor": inf_anc,
            "match_keywords": inf_kw,
        })

    return {"ok": len(final_rows) > 0, "rows": final_rows, "count": len(final_rows), "reason": ""}


def build_blank_gl_chart_template_excel_bytes() -> bytes:
    """Exports a clean 3-column Excel template so any hotel DOF can fill in their Chart of Accounts in 2 minutes."""
    import pandas as pd

    sample_df = pd.DataFrame([
        {"Main GL Department": "260 — Food 11", "Sub-GL Account Code": "7100-01", "Sub-GL Description": "Cost of Food - Banquets", "P&L Treatment": "COGS - Food"},
        {"Main GL Department": "360 — Beverage 11", "Sub-GL Account Code": "7110-01", "Sub-GL Description": "Cost of Liquor - Banquet Bar", "P&L Treatment": "COGS - Beverage"},
        {"Main GL Department": "260 — Food 11", "Sub-GL Account Code": "7325-01", "Sub-GL Description": "Kitchen / Chafing Fuel (Sterno)", "P&L Treatment": "OpEx - Banquet Fuel"},
        {"Main GL Department": "260 — Food 11", "Sub-GL Account Code": "7320-01", "Sub-GL Description": "Paper & Packaging Supplies", "P&L Treatment": "OpEx - Paper & Packaging"},
        {"Main GL Department": "260 — Food 11", "Sub-GL Account Code": "7150-01", "Sub-GL Description": "Employee Meals Credit", "P&L Treatment": "COGS - Employee Meals"},
    ])
    return build_printable_excel_bytes(
        report_title="PLATESIGMA™ HOTEL GL CHART MAPPING TEMPLATE",
        subtitle="Fill in your hotel's BirchStreet / ProfitSword / M3 GL codes and upload into Purchasing -> 2-Tier Purchasing GLs -> Map Your GL Codes",
        sheets_dict={"GL Mapping Template": sample_df},
    )


def _simulate_sub_recipe_cost_per_oz_multi_vendor(
    db_data: Dict[str, Any],
    sub_name: str,
    vendor_shifts_pct: Dict[str, float],
    default_shift_pct: float = 0.0,
    depth: int = 0,
) -> float:
    if depth > 10:
        return 0.0
    sub = next((s for s in db_data.get("sub_recipes", []) if s["name"] == sub_name), None)
    if not sub:
        return 0.0
    tot = 0.0
    for it in sub.get("items", []):
        oz = float(it.get("qty", 0.0)) * UNIT_TO_OZ.get(it.get("unit", "oz"), 1.0)
        if it.get("type") == "Ingredient":
            ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
            c_oz = get_ingredient_cost_per_oz(
                db_data, it.get("name", ""), True, sku=str(it.get("sku", "")), prep_yield_pct=get_effective_line_prep_yield_pct(db_data, it)
            )
            vnd = str(ing.get("vendor", "Other")) if ing else "Other"
            shk = float(vendor_shifts_pct.get(vnd, default_shift_pct) or 0.0)
            tot += oz * c_oz * (1.0 + shk / 100.0)
        else:
            tot += oz * _simulate_sub_recipe_cost_per_oz_multi_vendor(
                db_data, it.get("name", ""), vendor_shifts_pct, default_shift_pct, depth + 1
            )
    if db_data.get("settings", {}).get("toggle_fryer_oil", True):
        fry_s = get_recipe_fryer_oil_cost_and_oz(db_data, sub, scale_factor=1.0, apply_fryer_toggle=True)
        if fry_s["applies"]:
            oil_ing = get_ingredient_obj(db_data, sku=str(fry_s.get("oil_sku", "")))
            oil_v = str(oil_ing.get("vendor", "US Foods")) if oil_ing else "US Foods"
            oil_shk = float(vendor_shifts_pct.get(oil_v, default_shift_pct) or 0.0)
            tot += float(fry_s["cost_dollars"]) * (1.0 + oil_shk / 100.0)
    y_oz = float(sub.get("batch_yield_qty", 1.0)) * UNIT_TO_OZ.get(sub.get("batch_yield_unit", "oz"), 1.0)
    return tot / y_oz if y_oz > 0 else 0.0


def _accumulate_recipe_gl_spend_recursive(
    db_data: Dict[str, Any],
    items: List[Dict[str, Any]],
    scale_factor: float,
    vendor_shifts_pct: Dict[str, float],
    gl_table: List[Dict[str, str]],
    gl_buckets: Dict[str, Dict[str, Any]],
    default_shift_pct: float = 0.0,
    depth: int = 0,
) -> None:
    if depth > 10:
        return
    for it in items:
        oz = float(it.get("qty", 0.0)) * scale_factor * UNIT_TO_OZ.get(it.get("unit", "oz"), 1.0)
        if it.get("type") == "Ingredient":
            ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=it.get("sku", ""))
            c_oz = get_ingredient_cost_per_oz(
                db_data, it.get("name", ""), True, sku=str(it.get("sku", "")), prep_yield_pct=get_effective_line_prep_yield_pct(db_data, it)
            )
            vnd = str(ing.get("vendor", "Other")) if ing else "Other"
            shk = float(vendor_shifts_pct.get(vnd, default_shift_pct) or 0.0)
            base_d = oz * c_oz
            sim_d = base_d * (1.0 + shk / 100.0)
            f_gl = resolve_birchstreet_gl_full(ing or {"name": it.get("name", "")}, gl_table)
            g_key = f"{f_gl['gl_dept_name']}||{f_gl['gl_code']}||{f_gl['gl_name']}"
            b = gl_buckets.setdefault(g_key, {
                "Main GL Department": f_gl["gl_dept_name"],
                "Sub-GL Account": f_gl["gl_code"],
                "Sub-GL Description": f_gl["gl_name"],
                "P&L Treatment": f_gl["account_type"],
                "Base Spend / Serv ($)": 0.0,
                "Sim Spend / Serv ($)": 0.0,
            })
            b["Base Spend / Serv ($)"] += base_d
            b["Sim Spend / Serv ($)"] += sim_d
        else:
            sub = next((s for s in db_data.get("sub_recipes", []) if s["name"] == it.get("name")), None)
            if sub:
                b_oz = float(sub.get("batch_yield_qty", 1.0)) * UNIT_TO_OZ.get(sub.get("batch_yield_unit", "oz"), 1.0)
                s_sc = (oz / b_oz) if b_oz > 0 else 0.0
                _accumulate_recipe_gl_spend_recursive(
                    db_data, sub.get("items", []), s_sc, vendor_shifts_pct, gl_table, gl_buckets, default_shift_pct, depth + 1
                )


def get_active_vault_purveyors(db_data: Dict[str, Any]) -> List[str]:
    """Returns sorted list of active Food & Beverage purveyors present in `db_data['ingredients']` (zero hardcoded vendor names!)."""
    vendors = {
        str(i.get("vendor", "")).strip()
        for i in db_data.get("ingredients", [])
        if str(i.get("vendor", "")).strip()
        and not is_non_food_item(i)
        and not bool(i.get("is_archived", False))
        and not is_missing_or_unpriced_ing(i)[0]
    }
    return sorted(vendors)


def simulate_usali_outlet_purveyor_pnl_shock(
    db_data: Dict[str, Any],
    vendor_shifts_pct: Dict[str, float],
    outlet_filter: str = "All Outlets",
    division_filter: str = "All Divisions",
    gl_dept_filter: str = "All GL Departments",
    monthly_revenue: float = 85000.0,
    budget_fc_pct: float = 28.0,
    apply_fryer_oil: bool = True,
    service_addon_food: float = 0.0,
) -> Dict[str, Any]:
    """
    Self-Service Per-Outlet, 2-Tier GL & Multi-Purveyor USALI P&L Shock Simulator:
      - Filters recipes by Outlet (`Banquets`, `Restaurant`, `Coffee Shop`, `IRD`), Division (`Food` vs. `Beverage`),
        and Main GL Department (`200`, `250`, `260`, `350`, `360`, `650`).
      - Applies independent `%` price shocks per active Purveyor across full recursive `T1 -> T2 -> T3` recipes
        (respecting both `🍟 Fried?` oil uptake and `🥫 Drained?` 70% can solids yield!).
      - Emits both the Dish/Cocktail Margin Matrix AND a 2-Tier General Ledger (`Main GL Dept -> Sub-GL Code`) tie-out table!
    """
    gl_tbl = normalize_birchstreet_gl_table(db_data.get("settings", {}).get("birchstreet_gl_table"))
    dish_rows: List[Dict[str, Any]] = []
    gl_agg: Dict[str, Dict[str, Any]] = {}

    for r in db_data.get("plated_recipes", []):
        if bool(r.get("is_archived", False)):
            continue
        r_out = str(r.get("outlet") or "Banquets")
        is_bev = is_beverage_recipe(r)
        r_div = "Beverage" if is_bev else "Food"
        if outlet_filter != "All Outlets" and r_out != outlet_filter:
            continue
        if division_filter != "All Divisions" and r_div != division_filter:
            continue

        base_p = max(1.0, float(r.get("base_portions", 1) or 1))
        rec_gl_local: Dict[str, Dict[str, Any]] = {}
        _accumulate_recipe_gl_spend_recursive(
            db_data, r.get("items", []), (1.0 / base_p), vendor_shifts_pct, gl_tbl, rec_gl_local
        )

        # Determine primary 2-Tier GL Dept & Sub-GL on this dish
        if rec_gl_local:
            top_gl = sorted(rec_gl_local.values(), key=lambda x: -x["Base Spend / Serv ($)"])[0]
            prim_dept = top_gl["Main GL Department"]
            prim_sub_gl = f"{top_gl['Sub-GL Account']} ({top_gl['Sub-GL Description']})"
        else:
            def_row = next((g for g in gl_tbl if g.get("gl_id") == ("bev_liquor" if is_bev else "food_cogs")), gl_tbl[0])
            prim_dept = def_row["gl_dept_name"]
            prim_sub_gl = f"{def_row['gl_code']} ({def_row['gl_name']})"

        if gl_dept_filter != "All GL Departments" and prim_dept != gl_dept_filter:
            continue

        for gk, gv in rec_gl_local.items():
            agg_b = gl_agg.setdefault(gk, dict(gv, **{"Recipe Count": 0}))
            if agg_b is not gv:
                agg_b["Base Spend / Serv ($)"] += gv["Base Spend / Serv ($)"]
                agg_b["Sim Spend / Serv ($)"] += gv["Sim Spend / Serv ($)"]
            agg_b["Recipe Count"] += 1

        base_c = sum(v["Base Spend / Serv ($)"] for v in rec_gl_local.values())
        sim_c = sum(v["Sim Spend / Serv ($)"] for v in rec_gl_local.values())

        fry_sim = get_recipe_fryer_oil_cost_and_oz(db_data, r, scale_factor=(1.0 / base_p), apply_fryer_toggle=(apply_fryer_oil and not is_bev))
        if fry_sim["applies"]:
            oil_ing = get_ingredient_obj(db_data, sku=str(fry_sim.get("oil_sku", "")))
            oil_v = str(oil_ing.get("vendor", "US Foods")) if oil_ing else "US Foods"
            oil_shk = float(vendor_shifts_pct.get(oil_v, 0.0) or 0.0)
            base_c += float(fry_sim["cost_dollars"])
            sim_c += float(fry_sim["cost_dollars"]) * (1.0 + oil_shk / 100.0)

        if not is_bev and service_addon_food > 0:
            base_c += float(service_addon_food)
            sim_c += float(service_addon_food)

        sell_p = float(r.get("current_menu_price", 20.0) or 20.0)
        base_fc = (base_c / sell_p * 100.0) if sell_p > 0 else 0.0
        sim_fc = (sim_c / sell_p * 100.0) if sell_p > 0 else 0.0
        r_aud = audit_recipe_cost_completeness(db_data, r)
        has_dr = any(bool(it.get("is_drained")) for it in r.get("items", []))
        tags = (" 🍟" if fry_sim["applies"] else "") + (" 🥫" if has_dr else "") + (" ⚠️" if not r_aud["is_complete"] else "")

        dish_rows.append({
            "Outlet": r_out,
            "Division": r_div,
            "Main GL Dept": prim_dept,
            "Sub-GL Account": prim_sub_gl,
            "Dish / Cocktail": r["name"] + tags,
            "SKU Status": "✅ Priced" if r_aud["is_complete"] else f"⚠️ {r_aud['flagged_total']} $0 SKU(s)",
            "Sell ($)": round(sell_p, 2),
            "Base Cost ($)": round(base_c, 2),
            "Sim Cost ($)": round(sim_c, 2),
            "Cost Δ ($)": round(sim_c - base_c, 2),
            "Base Cost (%)": round(base_fc, 1),
            "Sim Cost (%)": round(sim_fc, 1),
        })

    avg_base_pct = round(sum(x["Base Cost (%)"] for x in dish_rows) / len(dish_rows), 1) if dish_rows else 25.0
    avg_sim_pct = round(sum(x["Sim Cost (%)"] for x in dish_rows) / len(dish_rows), 1) if dish_rows else 25.0
    pct_pt_shift = round(avg_sim_pct - avg_base_pct, 2)
    base_monthly_cogs = round(monthly_revenue * (avg_base_pct / 100.0), 2)
    sim_monthly_cogs = round(monthly_revenue * (avg_sim_pct / 100.0), 2)
    budget_allowed_cogs = round(monthly_revenue * (budget_fc_pct / 100.0), 2)
    monthly_cushion_vs_budget = round(budget_allowed_cogs - sim_monthly_cogs, 2)
    monthly_shock_impact = round(sim_monthly_cogs - base_monthly_cogs, 2)

    # Scale 2-Tier GL breakdown proportionally to `monthly_revenue` COGS so DOF sees projected monthly GL dollars!
    raw_base_sum = sum(v["Base Spend / Serv ($)"] for v in gl_agg.values())
    gl_summary_rows: List[Dict[str, Any]] = []
    for gv in sorted(gl_agg.values(), key=lambda x: (x["Main GL Department"], x["Sub-GL Account"])):
        share_w = (gv["Base Spend / Serv ($)"] / raw_base_sum) if raw_base_sum > 0 else 0.0
        ratio_sim = (gv["Sim Spend / Serv ($)"] / gv["Base Spend / Serv ($)"]) if gv["Base Spend / Serv ($)"] > 0 else 1.0
        est_mo_base = round(base_monthly_cogs * share_w, 2)
        est_mo_sim = round(est_mo_base * ratio_sim, 2)
        gl_summary_rows.append({
            "Main GL Department": gv["Main GL Department"],
            "Sub-GL Account": gv["Sub-GL Account"],
            "Sub-GL Description": gv["Sub-GL Description"],
            "P&L Treatment": gv["P&L Treatment"],
            "Active Specs": gv["Recipe Count"],
            "Base Monthly GL ($)": est_mo_base,
            "Simulated Monthly GL ($)": est_mo_sim,
            "Monthly Variance ($)": round(est_mo_sim - est_mo_base, 2),
        })

    return {
        "dish_rows": dish_rows,
        "gl_summary_rows": gl_summary_rows,
        "recipe_count": len(dish_rows),
        "avg_base_pct": avg_base_pct,
        "avg_sim_pct": avg_sim_pct,
        "pct_pt_shift": pct_pt_shift,
        "base_monthly_cogs": base_monthly_cogs,
        "sim_monthly_cogs": sim_monthly_cogs,
        "budget_allowed_cogs": budget_allowed_cogs,
        "monthly_cushion_vs_budget": monthly_cushion_vs_budget,
        "monthly_shock_impact": monthly_shock_impact,
    }


# ==============================================================================
# v9.5.0 BATCH 3: INTERACTIVE FIRELINE MILESTONE CHECK-OFFS (TABLET/LINE READY)
#                 & NEXT-MORNING 0.25-PAN BUFFET TEARDOWN / 3-WAY SPLIT LOGGER
#                 (CHAFER DUMP vs. EMPLOYEE MEALS F11 GL CREDIT vs. SAVED)
# ==============================================================================

PAN_INCREMENT_STEP: float = 0.25


def _fireline_step_key(step_row: Dict[str, Any], idx: int) -> str:
    cd = str(step_row.get("Countdown", idx)).strip()
    act = str(step_row.get("Kitchen Action / Station", step_row.get("Action", ""))).strip()[:42]
    return f"{idx}::{cd}::{act}"


def get_fireline_progress(
    db_data: Dict[str, Any],
    beo_number: str,
    fire_steps: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Enriches `fire_steps` with persisted per-BEO `✅ Done` boolean check-offs for live kitchen iPad service!"""
    b_key = str(beo_number or "UNKNOWN").strip().lstrip("#")
    saved_map: Dict[str, bool] = (db_data.get("fireline_checkoffs") or {}).get(b_key, {})
    rows: List[Dict[str, Any]] = []
    done_cnt = 0
    for idx, st_row in enumerate(fire_steps or []):
        s_k = _fireline_step_key(st_row, idx)
        is_done = bool(saved_map.get(s_k, False))
        if is_done:
            done_cnt += 1
        r_copy = {"✅ Done": is_done}
        for k, v in st_row.items():
            r_copy[k] = v
        rows.append(r_copy)
    tot = len(rows)
    ratio = round(done_cnt / tot, 4) if tot > 0 else 0.0
    return {
        "beo_number": b_key,
        "rows": rows,
        "done_count": done_cnt,
        "total_count": tot,
        "progress_ratio": ratio,
        "all_complete": (tot > 0 and done_cnt == tot),
    }


def sync_fireline_checkoffs(
    db_data: Dict[str, Any],
    beo_number: str,
    fire_steps: List[Dict[str, Any]],
    checked_flags: List[bool],
) -> Dict[str, Any]:
    """Persists updated `✅ Done` milestone check-offs for `beo_number` into `db_data['fireline_checkoffs']`."""
    b_key = str(beo_number or "UNKNOWN").strip().lstrip("#")
    store = db_data.setdefault("fireline_checkoffs", {})
    b_map: Dict[str, bool] = {}
    for idx, st_row in enumerate(fire_steps or []):
        flag = bool(checked_flags[idx]) if idx < len(checked_flags) else False
        b_map[_fireline_step_key(st_row, idx)] = flag
    store[b_key] = b_map
    return get_fireline_progress(db_data, b_key, fire_steps)


def get_property_primary_gl_codes(db_data: Dict[str, Any]) -> Dict[str, str]:
    """
    Dynamically resolves the active property's primary Culinary Food COGS GL code & Beverage/Liquor COGS GL code
    straight from `db_data["settings"]["birchstreet_gl_table"]` so every KPI card, tooltip, header, and order guide
    automatically reflects the local hotel's Chart of Accounts (e.g. `26006072500.000` / `36006077500.000`,
    Standard USALI `7100-01` / `7110-01`, or any custom uploaded GL code!).
    """
    s = (db_data or {}).get("settings") or {}
    gl_tbl = normalize_birchstreet_gl_table(s.get("birchstreet_gl_table") or s.get("birchstreet_gl_map"))
    food_row = next(
        (
            r for r in gl_tbl
            if r.get("gl_id") == "food_cogs"
            or r.get("system_anchor") == "Food COGS (All Culinary)"
            or r.get("account_type") == "COGS - Food"
        ),
        {"gl_dept_name": "260 — Banquets & Culinary", "gl_code": "7100-01", "gl_name": "Food COGS (All Culinary)"},
    )
    bev_row = next(
        (
            r for r in gl_tbl
            if r.get("gl_id") == "bev_liquor"
            or r.get("system_anchor") == "Beverage — Liquor COGS"
            or r.get("account_type") == "COGS - Beverage"
        ),
        {"gl_dept_name": "360 — Banquet Beverage", "gl_code": "7110-01", "gl_name": "Beverage — Liquor COGS"},
    )
    f_code = str(food_row.get("gl_code") or "7100-01").strip()
    b_code = str(bev_row.get("gl_code") or "7110-01").strip()
    return {
        "food_gl_code": f_code,
        "food_gl_name": str(food_row.get("gl_name") or "Cost of Food").strip(),
        "food_gl_dept": str(food_row.get("gl_dept_name") or "260 — Food 11").strip(),
        "bev_gl_code": b_code,
        "bev_gl_name": str(bev_row.get("gl_name") or "Cost of Beverage").strip(),
        "bev_gl_dept": str(bev_row.get("gl_dept_name") or "360 — Beverage 11").strip(),
    }


def resolve_employee_meals_and_food_gl(db_data: Dict[str, Any]) -> Dict[str, str]:
    """
    Resolves the property's exact 2-Tier Employee Meals GL (`26006068500.000 — Cost of Employee Meals F11`
    in DoubleTree Pilot Mode, or clean generic USALI `260-7105 — Cost of Employee Meals` in Sales Sandbox)
    alongside primary Culinary Food COGS GL (`26006072500.000 — Cost of Food F11` or `7100-01`).
    """
    gl_tbl = normalize_birchstreet_gl_table(db_data.get("settings", {}).get("birchstreet_gl_table"))
    food_row = next(
        (r for r in gl_tbl if r.get("gl_id") == "food_cogs" or r.get("system_anchor") == "Food COGS (All Culinary)" or r.get("account_type") == "COGS - Food"),
        {"gl_dept_name": "260 — Banquets & Culinary", "gl_code": "7100-01", "gl_name": "Food COGS (All Culinary)"},
    )
    emp_row = next(
        (
            r for r in gl_tbl
            if r.get("account_type") == "COGS - Employee Meals"
            or "employee meal" in str(r.get("gl_name", "")).lower()
            or "6068500" in str(r.get("gl_code", ""))
        ),
        None,
    )
    if emp_row is None:
        emp_row = {
            "gl_dept_name": food_row.get("gl_dept_name", "260 — Banquets & Culinary"),
            "gl_code": "260-7105",
            "gl_name": "Cost of Employee Meals (Staff Café)",
        }
    return {
        "food_gl_dept": food_row.get("gl_dept_name", "260 — Food 11"),
        "food_gl_code": food_row.get("gl_code", "7100-01"),
        "food_gl_name": food_row.get("gl_name", "Cost of Food"),
        "emp_gl_dept": emp_row.get("gl_dept_name", "260 — Food 11"),
        "emp_gl_code": emp_row.get("gl_code", "260-7105"),
        "emp_gl_name": emp_row.get("gl_name", "Cost of Employee Meals"),
    }


def snap_to_quarter_pan(val: float) -> float:
    """Snaps any hotel pan entry cleanly to `0.25`-pan increments (`0.00, 0.25, 0.50, 0.75, 1.00...`)."""
    v = max(0.0, float(val or 0.0))
    return round(round(v * 4.0) / 4.0, 2)


def build_beo_pan_teardown_seed_rows(
    db_data: Dict[str, Any],
    parsed_beo: Dict[str, Any],
    default_portions_per_pan: Optional[int] = None,
    apply_fryer_oil: bool = True,
) -> Dict[str, Any]:
    """
    Auto-loads a BEO's mapped culinary dishes, prepped portions, and exact yield-adjusted $/portion
    for a 30-second next-morning Hotel Pan teardown (`0.25`-pan increments across the 3-way split!).
    """
    s = db_data.get("settings", {})
    def_ppp = max(1, int(default_portions_per_pan or s.get("default_portions_per_hotel_pan", 24) or 24))

    bridge = build_tab3_payload_from_parsed_beo(db_data, parsed_beo)
    rec_map = {r["name"]: r for r in db_data.get("plated_recipes", [])}
    chosen_recs = [rec_map[nm] for nm in bridge["matched_dishes"] if nm in rec_map and not is_beverage_recipe(rec_map[nm])]

    ev = evaluate_single_beo_cogs_and_coverage(
        db_data,
        chosen_recs=chosen_recs,
        guaranteed_guests=int(bridge["guaranteed_guests"]),
        price_per_person=float(bridge["price_per_person"]),
        service_style=bridge["service_style"],
        protein_count=int(bridge["protein_count"]),
        rounds_of=int(bridge["rounds_of"]),
        unpreset_reserved_tables=int(bridge["unpreset_reserved_tables"]),
        comp_performer_meals=int(bridge["comp_performer_meals"]),
        preset_alternating_desserts=bool(bridge.get("preset_alternating_desserts", False)),
        split_entree_counts=bridge.get("split_entree_counts", []),
        apply_fryer_oil=apply_fryer_oil,
    )

    beo_num_clean = str(bridge.get("beo_number") or parsed_beo.get("beo_number") or "CUSTOM").strip().lstrip("#")
    existing_log = next(
        (lg for lg in (db_data.get("banquet_waste_logs") or []) if str(lg.get("beo_number", "")).lstrip("#") == beo_num_clean),
        None,
    )
    saved_by_dish = {
        str(d.get("dish_name", "")): d for d in (existing_log.get("dish_lines", []) if existing_log else [])
    }

    rows: List[Dict[str, Any]] = []
    for c_rw in ev.get("course_rows", []):
        if "7110" in str(c_rw.get("GL Bucket", "")):
            continue
        raw_dish_nm = str(c_rw.get("_raw_name") or c_rw.get("Dish / Cocktail") or c_rw.get("_raw_dish_name") or c_rw.get("BEO Dish / Course") or "").replace(" ⚠️", "").replace(" 🍟", "").replace(" 🥫", "").strip()
        prep_port = max(1.0, float(c_rw.get("Prep Portions", bridge["guaranteed_guests"]) or 1.0))
        course_cogs = float(c_rw.get("Spec Cost ($)", c_rw.get("Course COGS ($)", 0.0)) or 0.0)
        cost_pp = round(course_cogs / prep_port, 4) if prep_port > 0 else 0.0

        prev = saved_by_dish.get(raw_dish_nm, {})
        ppp_val = int(prev.get("portions_per_pan", def_ppp) or def_ppp)
        est_prepped_pans = round(prep_port / max(1, ppp_val), 2)

        rows.append({
            "Banquet Dish": raw_dish_nm,
            "Prepped Portions": round(prep_port, 1),
            "Est. Prepped Pans": est_prepped_pans,
            "Portions / Full Pan": ppp_val,
            "Cost / Portion ($)": round(cost_pp, 2),
            "🗑️ Dumped Waste (Pans)": snap_to_quarter_pan(prev.get("dumped_pans", 0.0)),
            "🍽️ Employee Meals F11 (Pans)": snap_to_quarter_pan(prev.get("emp_meal_pans", 0.0)),
            "❄️ Blast-Chilled & Saved (Pans)": snap_to_quarter_pan(prev.get("chilled_saved_pans", 0.0)),
        })

    return {
        "beo_number": beo_num_clean,
        "short_date": parsed_beo.get("short_date") or format_short_beo_date(parsed_beo.get("event_date", "")),
        "service_style": bridge["service_style"],
        "guaranteed_guests": int(bridge["guaranteed_guests"]),
        "food_revenue": round(float(ev.get("food_revenue", 0.0)), 2),
        "prepped_food_cogs": round(float(ev.get("food_cogs", 0.0)), 2),
        "seed_rows": rows,
        "has_existing_log": existing_log is not None,
    }


def evaluate_banquet_pan_teardown(
    db_data: Dict[str, Any],
    beo_meta: Dict[str, Any],
    teardown_rows: List[Dict[str, Any]],
    entry_mode: str = "pans",
) -> Dict[str, Any]:
    """
    Evaluates the 3-Way Post-Banquet Buffet Teardown Split:
      1) `🗑️ Dumped / Chafer Waste` -> True Lost Banquet Food COGS
      2) `🍽️ Employee Meals F11 Transfer` -> Internal CYA GL Credit from Banquet Food COGS -> Cost of Employee Meals F11!
      3) `❄️ Blast-Chilled & Saved` -> $0.00 Waste (Documented Walk-In Inventory Protected & Reused!)
    """
    gl_info = resolve_employee_meals_and_food_gl(db_data)
    dish_lines: List[Dict[str, Any]] = []

    tot_prepped_cogs = 0.0
    tot_dumped_dollars = 0.0
    tot_emp_dollars = 0.0
    tot_saved_dollars = 0.0

    tot_dumped_pans = 0.0
    tot_emp_pans = 0.0
    tot_saved_pans = 0.0

    for rw in (teardown_rows or []):
        d_nm = str(rw.get("Banquet Dish") or rw.get("dish_name") or "").strip()
        if not d_nm:
            continue
        prep_port = max(0.0, float(rw.get("Prepped Portions", rw.get("prepped_portions", 0.0)) or 0.0))
        ppp = max(1, int(float(rw.get("Portions / Full Pan", rw.get("portions_per_pan", 24)) or 24)))
        cost_pp = max(0.0, float(rw.get("Cost / Portion ($)", rw.get("cost_per_portion", 0.0)) or 0.0))

        if entry_mode == "portions":
            dump_port = max(0.0, float(rw.get("🗑️ Dumped Waste (Portions)", rw.get("dumped_portions", 0.0)) or 0.0))
            emp_port = max(0.0, float(rw.get("🍽️ Employee Meals F11 (Portions)", rw.get("emp_meal_portions", 0.0)) or 0.0))
            save_port = max(0.0, float(rw.get("❄️ Blast-Chilled & Saved (Portions)", rw.get("chilled_saved_portions", 0.0)) or 0.0))
            dump_pans = round(dump_port / ppp, 2)
            emp_pans = round(emp_port / ppp, 2)
            save_pans = round(save_port / ppp, 2)
        else:
            dump_pans = snap_to_quarter_pan(rw.get("🗑️ Dumped Waste (Pans)", rw.get("dumped_pans", 0.0)))
            emp_pans = snap_to_quarter_pan(rw.get("🍽️ Employee Meals F11 (Pans)", rw.get("emp_meal_pans", 0.0)))
            save_pans = snap_to_quarter_pan(rw.get("❄️ Blast-Chilled & Saved (Pans)", rw.get("chilled_saved_pans", 0.0)))
            dump_port = round(dump_pans * ppp, 2)
            emp_port = round(emp_pans * ppp, 2)
            save_port = round(save_pans * ppp, 2)

        line_prep_cogs = round(prep_port * cost_pp, 2)
        dump_d = round(dump_port * cost_pp, 2)
        emp_d = round(emp_port * cost_pp, 2)
        save_d = round(save_port * cost_pp, 2)

        leftover_port = dump_port + emp_port + save_port
        leftover_pct = round((leftover_port / prep_port) * 100.0, 1) if prep_port > 0 else 0.0
        dump_pct = round((dump_port / prep_port) * 100.0, 1) if prep_port > 0 else 0.0

        tot_prepped_cogs += line_prep_cogs
        tot_dumped_dollars += dump_d
        tot_emp_dollars += emp_d
        tot_saved_dollars += save_d
        tot_dumped_pans += dump_pans
        tot_emp_pans += emp_pans
        tot_saved_pans += save_pans

        dish_lines.append({
            "dish_name": d_nm,
            "prepped_portions": round(prep_port, 1),
            "portions_per_pan": ppp,
            "cost_per_portion": round(cost_pp, 4),
            "prepped_cogs": line_prep_cogs,
            "dumped_pans": dump_pans,
            "emp_meal_pans": emp_pans,
            "chilled_saved_pans": save_pans,
            "dumped_portions": round(dump_port, 1),
            "emp_meal_portions": round(emp_port, 1),
            "chilled_saved_portions": round(save_port, 1),
            "dumped_dollars": dump_d,
            "emp_meal_dollars": emp_d,
            "chilled_saved_dollars": save_d,
            "total_leftover_pans": round(dump_pans + emp_pans + save_pans, 2),
            "total_leftover_pct": leftover_pct,
            "dumped_pct": dump_pct,
        })

    base_prepped_cogs = max(round(tot_prepped_cogs, 2), float(beo_meta.get("prepped_food_cogs", 0.0) or 0.0))
    total_leftover_dollars = round(tot_dumped_dollars + tot_emp_dollars + tot_saved_dollars, 2)
    recovered_cya_dollars = round(tot_emp_dollars + tot_saved_dollars, 2)
    recovery_rate_pct = round((recovered_cya_dollars / total_leftover_dollars) * 100.0, 1) if total_leftover_dollars > 0 else 100.0
    net_banquet_food_cogs_after_credits = round(max(0.0, base_prepped_cogs - recovered_cya_dollars), 2)
    food_rev = float(beo_meta.get("food_revenue", 0.0) or 0.0)
    gross_fc_pct = round((base_prepped_cogs / food_rev) * 100.0, 1) if food_rev > 0 else 0.0
    net_fc_after_cya_pct = round((net_banquet_food_cogs_after_credits / food_rev) * 100.0, 1) if food_rev > 0 else 0.0

    return {
        "beo_number": str(beo_meta.get("beo_number", "CUSTOM")).lstrip("#"),
        "short_date": str(beo_meta.get("short_date", datetime.now().strftime("%m/%d/%y"))),
        "service_style": str(beo_meta.get("service_style", "Banquet BEO Buffet")),
        "guaranteed_guests": int(beo_meta.get("guaranteed_guests", 0) or 0),
        "food_revenue": round(food_rev, 2),
        "prepped_food_cogs": round(base_prepped_cogs, 2),
        "dumped_pans_total": round(tot_dumped_pans, 2),
        "emp_meal_pans_total": round(tot_emp_pans, 2),
        "chilled_saved_pans_total": round(tot_saved_pans, 2),
        "dumped_waste_dollars": round(tot_dumped_dollars, 2),
        "emp_meal_transfer_dollars": round(tot_emp_dollars, 2),
        "chilled_saved_dollars": round(tot_saved_dollars, 2),
        "total_leftover_dollars": total_leftover_dollars,
        "recovered_cya_dollars": recovered_cya_dollars,
        "recovery_rate_pct": recovery_rate_pct,
        "net_banquet_food_cogs_after_credits": net_banquet_food_cogs_after_credits,
        "gross_fc_pct": gross_fc_pct,
        "net_fc_after_cya_pct": net_fc_after_cya_pct,
        "gl_routing": gl_info,
        "dish_lines": dish_lines,
        "logged_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def record_banquet_pan_teardown_log(
    db_data: Dict[str, Any],
    evaluated_teardown: Dict[str, Any],
) -> Dict[str, Any]:
    """Saves (or updates by `beo_number`) a Zero-PII post-banquet pan teardown entry in `db_data['banquet_waste_logs']`."""
    logs = db_data.setdefault("banquet_waste_logs", [])
    b_num = str(evaluated_teardown.get("beo_number", "CUSTOM")).lstrip("#")
    clean_record = {
        k: v for k, v in evaluated_teardown.items()
        if k not in ("client_name", "group_contact", "contract_pdf")
    }
    clean_record["beo_number"] = b_num
    replaced = False
    for idx, ex in enumerate(logs):
        if str(ex.get("beo_number", "")).lstrip("#") == b_num:
            logs[idx] = clean_record
            replaced = True
            break
    if not replaced:
        logs.insert(0, clean_record)

    gl_r = clean_record.get("gl_routing", {})
    db_data.setdefault("sync_logs", []).insert(0, {
        "timestamp": clean_record["logged_at"],
        "connector": "♻️ Banquet Pan & Waste Logger",
        "mode": "Updated Log" if replaced else "Morning Teardown",
        "summary": (
            f"BEO #{b_num}: Dumped ${clean_record['dumped_waste_dollars']:,.2f} | "
            f"Employee Meals ({gl_r.get('emp_gl_code', 'F11')}) Credit ${clean_record['emp_meal_transfer_dollars']:,.2f} | "
            f"Blast-Chilled & Saved ${clean_record['chilled_saved_dollars']:,.2f}."
        ),
    })
    return {"ok": True, "updated_existing": replaced, "total_logs": len(logs), "record": clean_record}


def summarize_banquet_waste_and_buffer_coach(db_data: Dict[str, Any]) -> Dict[str, Any]:
    """Rolls up all logged post-banquet teardowns into CYA KPIs + Smart Buffet Buffer Coach tips!"""
    logs = db_data.get("banquet_waste_logs") or []
    gl_info = resolve_employee_meals_and_food_gl(db_data)

    tot_dump_d = round(sum(float(x.get("dumped_waste_dollars", 0.0) or 0.0) for x in logs), 2)
    tot_emp_d = round(sum(float(x.get("emp_meal_transfer_dollars", 0.0) or 0.0) for x in logs), 2)
    tot_save_d = round(sum(float(x.get("chilled_saved_dollars", 0.0) or 0.0) for x in logs), 2)
    tot_left_d = round(tot_dump_d + tot_emp_d + tot_save_d, 2)
    tot_rec_d = round(tot_emp_d + tot_save_d, 2)
    rec_rate = round((tot_rec_d / tot_left_d) * 100.0, 1) if tot_left_d > 0 else 100.0

    dish_stats: Dict[str, Dict[str, Any]] = {}
    for lg in logs:
        for dl in (lg.get("dish_lines") or []):
            nm = dl["dish_name"]
            st_d = dish_stats.setdefault(nm, {
                "Dish": nm,
                "Events": 0,
                "Prepped Portions": 0.0,
                "Dumped Pans": 0.0,
                "Employee Meal Pans": 0.0,
                "Saved Pans": 0.0,
                "Total Leftover Portions": 0.0,
                "Dumped ($)": 0.0,
                "Employee Meals Credit ($)": 0.0,
                "Saved & Reused ($)": 0.0,
            })
            st_d["Events"] += 1
            st_d["Prepped Portions"] += float(dl.get("prepped_portions", 0.0))
            st_d["Dumped Pans"] = round(st_d["Dumped Pans"] + float(dl.get("dumped_pans", 0.0)), 2)
            st_d["Employee Meal Pans"] = round(st_d["Employee Meal Pans"] + float(dl.get("emp_meal_pans", 0.0)), 2)
            st_d["Saved Pans"] = round(st_d["Saved Pans"] + float(dl.get("chilled_saved_pans", 0.0)), 2)
            st_d["Total Leftover Portions"] += (
                float(dl.get("dumped_portions", 0.0))
                + float(dl.get("emp_meal_portions", 0.0))
                + float(dl.get("chilled_saved_portions", 0.0))
            )
            st_d["Dumped ($)"] = round(st_d["Dumped ($)"] + float(dl.get("dumped_dollars", 0.0)), 2)
            st_d["Employee Meals Credit ($)"] = round(st_d["Employee Meals Credit ($)"] + float(dl.get("emp_meal_dollars", 0.0)), 2)
            st_d["Saved & Reused ($)"] = round(st_d["Saved & Reused ($)"] + float(dl.get("chilled_saved_dollars", 0.0)), 2)

    coach_rows: List[Dict[str, Any]] = []
    coach_tips: List[str] = []
    for nm, st_d in sorted(dish_stats.items(), key=lambda kv: -(kv[1]["Dumped ($)"] + kv[1]["Employee Meals Credit ($)"] + kv[1]["Saved & Reused ($)"])):
        prep_p = max(1.0, st_d["Prepped Portions"])
        avg_ret_pct = round((st_d["Total Leftover Portions"] / prep_p) * 100.0, 1)
        if avg_ret_pct >= 18.0:
            rec_txt = "📉 Trim Buffet Pull / Buffer by 8–10%"
            coach_tips.append(
                f"**`{nm}`** averaged **`{avg_ret_pct:.1f}%` pan return** across `{st_d['Events']}` event(s) — consider trimming buffet pull buffer by **8–10%**."
            )
        elif avg_ret_pct >= 12.0:
            rec_txt = "🔧 Trim Buffet Pull / Buffer by 5%"
            coach_tips.append(
                f"**`{nm}`** averaged **`{avg_ret_pct:.1f}%` pan return** across `{st_d['Events']}` event(s) — consider trimming buffet pull buffer by **5%**."
            )
        elif avg_ret_pct <= 2.0:
            rec_txt = "✅ Tight Spec (Keep Current Pull)"
        else:
            rec_txt = "👍 Healthy Cushion (<12% Return)"

        coach_rows.append({
            "Dish": nm,
            "Events": st_d["Events"],
            "Avg Return %": avg_ret_pct,
            "Dumped Pans": st_d["Dumped Pans"],
            "Emp. Meal Pans": st_d["Employee Meal Pans"],
            "Saved Pans": st_d["Saved Pans"],
            "Dumped ($)": st_d["Dumped ($)"],
            "Employee Meals F11 ($)": st_d["Employee Meals Credit ($)"],
            "Blast-Chilled Saved ($)": st_d["Saved & Reused ($)"],
            "Buffer Coach Recommendation": rec_txt,
        })

    history_rows = [
        {
            "BEO #": f"#{lg['beo_number']}",
            "Date": lg.get("short_date", ""),
            "Style": lg.get("service_style", ""),
            "Covers": lg.get("guaranteed_guests", 0),
            "Prepped COGS ($)": lg.get("prepped_food_cogs", 0.0),
            "🗑️ Dumped ($)": lg.get("dumped_waste_dollars", 0.0),
            f"🍽️ {gl_info['emp_gl_name']} ($)": lg.get("emp_meal_transfer_dollars", 0.0),
            "❄️ Saved & Reused ($)": lg.get("chilled_saved_dollars", 0.0),
            "CYA Recovery %": lg.get("recovery_rate_pct", 100.0),
            "Net Banquet FC%": lg.get("net_fc_after_cya_pct", 0.0),
        }
        for lg in logs
    ]

    return {
        "events_logged_count": len(logs),
        "total_dumped_dollars": tot_dump_d,
        "total_emp_meal_credit_dollars": tot_emp_d,
        "total_chilled_saved_dollars": tot_save_d,
        "total_recovered_cya_dollars": tot_rec_d,
        "total_leftover_dollars": tot_left_d,
        "overall_recovery_rate_pct": rec_rate,
        "gl_routing": gl_info,
        "coach_rows": coach_rows,
        "coach_tips": coach_tips,
        "history_rows": history_rows,
    }


def build_banquet_waste_cya_excel_bytes(
    db_data: Dict[str, Any],
    latest_eval: Dict[str, Any],
    cumulative_summary: Dict[str, Any],
) -> bytes:
    """Exports a multi-tab Obsidian Black & Seared Copper Chef + DOF CYA Buffet Teardown Workbook (.xlsx)."""
    import pandas as pd

    prop_nm = db_data.get("settings", {}).get("property_name", "Hotel Property")
    gl_r = latest_eval.get("gl_routing") or resolve_employee_meals_and_food_gl(db_data)

    ev_rows = [
        {
            "Banquet Dish": d["dish_name"],
            "Prepped Portions": d["prepped_portions"],
            "Portions / Pan": d["portions_per_pan"],
            "Cost / Portion ($)": round(d["cost_per_portion"], 2),
            "Dumped (Pans)": d["dumped_pans"],
            "Emp. Meals (Pans)": d["emp_meal_pans"],
            "Saved (Pans)": d["chilled_saved_pans"],
            "Dumped Waste ($)": d["dumped_dollars"],
            f"Emp. Meals Credit ({gl_r['emp_gl_code']}) ($)": d["emp_meal_dollars"],
            "Blast-Chilled Saved ($)": d["chilled_saved_dollars"],
            "Leftover Return %": d["total_leftover_pct"],
        }
        for d in (latest_eval.get("dish_lines") or [])
    ]
    ev_df = pd.DataFrame(ev_rows) if ev_rows else pd.DataFrame([{"Info": "No dishes logged."}])

    gl_memo_df = pd.DataFrame([
        {
            "Accounting / CYA Line": f"1. Gross Prepped Banquet Culinary COGS (BEO #{latest_eval['beo_number']})",
            "Main GL Dept": gl_r["food_gl_dept"],
            "Sub-GL Account": gl_r["food_gl_code"],
            "Sub-GL Description": gl_r["food_gl_name"],
            "Amount ($)": latest_eval["prepped_food_cogs"],
            "DOF / Chef Audit Note": f"{latest_eval['guaranteed_guests']} Covers • Gross FC: {latest_eval['gross_fc_pct']:.1f}%",
        },
        {
            "Accounting / CYA Line": "2. Repurposed Clean Backup Pans -> Staff Café (Employee Meals Credit)",
            "Main GL Dept": gl_r["emp_gl_dept"],
            "Sub-GL Account": gl_r["emp_gl_code"],
            "Sub-GL Description": gl_r["emp_gl_name"],
            "Amount ($)": -round(latest_eval["emp_meal_transfer_dollars"], 2),
            "DOF / Chef Audit Note": f"{latest_eval['emp_meal_pans_total']:g} Pan(s) transferred from Banquet Food to Staff Café",
        },
        {
            "Accounting / CYA Line": "3. Unopened Hot-Box Backup Blast-Chilled & Returned to Walk-In",
            "Main GL Dept": gl_r["food_gl_dept"],
            "Sub-GL Account": gl_r["food_gl_code"],
            "Sub-GL Description": f"{gl_r['food_gl_name']} (Inventory Retained)",
            "Amount ($)": -round(latest_eval["chilled_saved_dollars"], 2),
            "DOF / Chef Audit Note": f"{latest_eval['chilled_saved_pans_total']:g} Pan(s) safely blast-chilled & reused ($0 waste)",
        },
        {
            "Accounting / CYA Line": "4. True Unrecoverable Chafer / Line Dump Waste",
            "Main GL Dept": gl_r["food_gl_dept"],
            "Sub-GL Account": gl_r["food_gl_code"],
            "Sub-GL Description": f"{gl_r['food_gl_name']} (Chafer Exposure Loss)",
            "Amount ($)": latest_eval["dumped_waste_dollars"],
            "DOF / Chef Audit Note": f"{latest_eval['dumped_pans_total']:g} Pan(s) discarded after service hold",
        },
        {
            "Accounting / CYA Line": "📦 NET BANQUET EVENT FOOD COGS AFTER STAFF-MEAL & SAVED CREDITS",
            "Main GL Dept": gl_r["food_gl_dept"],
            "Sub-GL Account": gl_r["food_gl_code"],
            "Sub-GL Description": gl_r["food_gl_name"],
            "Amount ($)": latest_eval["net_banquet_food_cogs_after_credits"],
            "DOF / Chef Audit Note": f"Net Event FC: {latest_eval['net_fc_after_cya_pct']:.1f}% • Kitchen Recovery Rate: {latest_eval['recovery_rate_pct']:.1f}%",
        },
    ])

    coach_df = (
        pd.DataFrame(cumulative_summary["coach_rows"])
        if cumulative_summary.get("coach_rows")
        else pd.DataFrame([{"Info": "Log at least 1 event teardown to populate cumulative Dish Buffer Coach."}])
    )

    sheets = {
        "1. Morning Pan Teardown": ev_df,
        "2. DOF Employee Meal GL Credit": gl_memo_df,
        "3. Cumulative & Buffer Coach": coach_df,
    }
    if cumulative_summary.get("history_rows"):
        sheets["4. Event Teardown Ledger"] = pd.DataFrame(cumulative_summary["history_rows"])

    return build_printable_excel_bytes(
        report_title=f"♻️ PLATESIGMA™ POST-BANQUET PAN TEARDOWN & EMPLOYEE MEAL GL CREDIT — BEO #{latest_eval['beo_number']}",
        subtitle=(
            f"{prop_nm} | Covers: {latest_eval['guaranteed_guests']} | "
            f"Dumped: ${latest_eval['dumped_waste_dollars']:,.2f} | "
            f"Emp. Meals ({gl_r['emp_gl_code']}): ${latest_eval['emp_meal_transfer_dollars']:,.2f} | "
            f"Blast-Chilled Saved: ${latest_eval['chilled_saved_dollars']:,.2f} | "
            f"Kitchen Recovery: {latest_eval['recovery_rate_pct']:.1f}%"
        ),
        sheets_dict=sheets,
    )


# ==============================================================================
# v9.6.0 MASTER RELEASE:
#   1) v2.0 VOLUME-TIERED ENTERPRISE PRICING CALCULATOR ($399 / $599 / $749-$649)
#   2) AVENDRA / GPO CONTRACT COMPLIANCE & CROSS-PROPERTY PRICE RADAR
#   3) FDA VERTICAL "NUTRITION FACTS" & HILTON COFFEE-SHOP GRAB-AND-GO PDF LABELS
#   4) EXECUTIVE COMMAND OVERHAUL: CALENDAR-ANCHORED ROLLING 14-DAY WINDOW,
#      TOP-5 MORNING PRICE WATCHLIST, & SALES vs. BEO INTEGRITY RADAR
#   5) TIER-3 ENTERPRISE PORTFOLIO SUITE (RECIPE SYNDICATION, VPO WATCHLIST &
#      MONDAY 6AM FLASH, ROLE-BASED GOVERNANCE LOCK & 1-CLICK EXPORT ALL REPORTS)
# ==============================================================================

GPO_CONTRACT_STATUS_OPTIONS: List[str] = [
    "✅ Avendra / GPO Contracted",
    "⚠️ Off-Contract Substitute",
    "🏠 Local / Specialty Exempt",
]

GOVERNANCE_ROLE_OPTIONS: List[str] = [
    "👨‍🍳 Property Executive Chef (Full Kitchen Control)",
    "🏦 Director of Finance / Regional VPO (Read-Only Recipe Lock & GL Audit)",
    "🏢 Corporate Culinary Director (Brand Standard Syndication)",
    "👑 Founder / Master Support (Delta Analytics — All Tiers & Edits Unlocked)",
]

FDA_BIG9_ALLERGENS: List[str] = [
    "Milk",
    "Eggs",
    "Fish",
    "Crustacean Shellfish",
    "Tree Nuts",
    "Peanuts",
    "Wheat",
    "Soy",
    "Sesame",
]


def calculate_enterprise_volume_pricing(hotel_count: int = 9) -> Dict[str, Any]:
    """
    Locked v2.0 Commercial Rate Card & Volume-Tiered Enterprise Calculator:
      - Tier 1 Banquet Core: $399/mo ($4,788/yr — Under $5,000 GM OpEx Gate)
      - Tier 2 Full F&B, Bar, Payroll & DOF Pro: $599/mo ($7,188/yr)
      - Tier 3 Enterprise Portfolio & Sync:
          * 1–24 Hotels: $749/mo ($8,988/yr)
          * 25–49 Hotels (Regional Group): $699/mo ($8,388/yr)
          * 50–100+ Hotels (Enterprise Management Co): $649/mo ($7,788/yr)
    """
    n = max(1, int(hotel_count or 1))
    if n >= 50:
        t3_mo = 649.0
        bracket = "Enterprise Mgmt Co (50–100+ Hotels)"
    elif n >= 25:
        t3_mo = 699.0
        bracket = "Regional Group (25–49 Hotels)"
    else:
        t3_mo = 749.0
        bracket = "Portfolio Group (1–24 Hotels)"

    t1_yr = 4788.0
    t2_yr = 7188.0
    t3_yr = round(t3_mo * 12.0, 2)
    stack_yr = 12300.0

    return {
        "hotel_count": n,
        "volume_bracket": bracket,
        "tier1_monthly": 399.0,
        "tier1_annual_per_hotel": t1_yr,
        "tier2_monthly": 599.0,
        "tier2_annual_per_hotel": t2_yr,
        "tier3_monthly": t3_mo,
        "tier3_annual_per_hotel": t3_yr,
        "portfolio_tier2_arr": round(t2_yr * n, 2),
        "portfolio_tier3_arr": round(t3_yr * n, 2),
        "portfolio_tier2_savings_vs_2tool_stack": round((stack_yr - t2_yr) * n, 2),
        "portfolio_tier3_savings_vs_2tool_stack": round((stack_yr - t3_yr) * n, 2),
    }


def infer_default_gpo_contract_status(ing: Dict[str, Any]) -> str:
    """Classifies default Avendra / GPO Contract status from vendor, brand tier & SKU status."""
    v = str(ing.get("vendor", "")).strip()
    nm_low = f"{ing.get('name', '')} {ing.get('brand', '')}".lower()
    if any(k in v.lower() for k in ["tulsa beef", "heartland prime", "gofresh", "local", "craft", "marshall", "ldf"]):
        return "🏠 Local / Specialty Exempt"
    if "off-contract" in nm_low or "subbed" in str(ing.get("sku_status", "")).lower():
        return "⚠️ Off-Contract Substitute"
    # Flag ~1 realistic off-contract broadline SKU by default (e.g. Unsalted Butter USF-602 vs contracted Salted 877506) for live GPO demo power!
    if str(ing.get("sku", "")).strip() in ("USF-602", "8841205"):
        return "⚠️ Off-Contract Substitute"
    return "✅ Avendra / GPO Contracted"


def audit_property_gpo_compliance(db_data: Dict[str, Any]) -> Dict[str, Any]:
    """Computes property-level Avendra / GPO contract compliance % across active priced SKUs."""
    active = [
        i for i in db_data.get("ingredients", [])
        if not bool(i.get("is_archived", False))
        and not is_missing_or_unpriced_ing(i)[0]
        and float(i.get("price", 0.0) or 0.0) > 0
    ]
    contracted = [i for i in active if str(i.get("gpo_status", "")).startswith("✅")]
    off_contract = [i for i in active if str(i.get("gpo_status", "")).startswith("⚠️")]
    local_exempt = [i for i in active if str(i.get("gpo_status", "")).startswith("🏠")]
    eligible = len(contracted) + len(off_contract)
    comp_pct = round((len(contracted) / eligible) * 100.0, 1) if eligible > 0 else 100.0
    return {
        "total_active_skus": len(active),
        "contracted_count": len(contracted),
        "off_contract_count": len(off_contract),
        "local_exempt_count": len(local_exempt),
        "gpo_compliance_pct": comp_pct,
        "off_contract_skus": off_contract,
    }


def is_governance_read_only_audit_mode(db_data: Dict[str, Any]) -> bool:
    role = str(db_data.get("settings", {}).get("governance_active_role", GOVERNANCE_ROLE_OPTIONS[0]))
    return role.startswith("🏦")


def record_governance_audit_event(
    db_data: Dict[str, Any],
    action_type: str,
    summary: str,
    actor_role: Optional[str] = None,
) -> Dict[str, Any]:
    role = actor_role or str(db_data.get("settings", {}).get("governance_active_role", GOVERNANCE_ROLE_OPTIONS[0]))
    entry = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "actor_role": role,
        "property": db_data.get("settings", {}).get("property_name", "Hotel Property"),
        "action_type": action_type,
        "summary": summary,
    }
    trail = db_data.setdefault("governance_audit_trail", [])
    trail.insert(0, entry)
    db_data["governance_audit_trail"] = trail[:250]
    return entry


# ---------------- EXECUTIVE COMMAND: ROLLING 14-DAY FORECAST, TOP-5 WATCHLIST & SALES INTEGRITY RADAR ----------------

def compute_rolling_14day_forecast_window(
    db_data: Dict[str, Any],
    active_packet_beos: Optional[List[Dict[str, Any]]] = None,
    anchor_mode: str = "today",
    ref_date: Optional[datetime] = None,
) -> Dict[str, Any]:
    """
    Calendar-Anchored Rolling 14-Day Forecast (`Today -> Today + 13 Days`):
      - `anchor_mode == 'today'`: Starts on today's exact calendar date (e.g. Dec 14 -> Dec 27) and plots
        any pipeline or scanned packet BEOs falling on each day alongside daily ProfitSword Allowed COGS Budget
        and Actual/Committed Pace!
      - `anchor_mode == 'packet'`: Anchors on the earliest event date in `active_packet_beos` so historical packets
        or Zoom Demo Kits always visualize cleanly across 14 days too!
    """
    s = db_data.get("settings", {})
    base_today = (ref_date or datetime.now()).replace(hour=0, minute=0, second=0, microsecond=0)
    corp_bud_pct = float(s.get("corporate_budget_fc_pct", 28.0) or 28.0)
    chef_goal = float(s.get("chef_goal_fc_pct", 25.0) or 25.0)
    monthly_rev_fc = float(s.get("monthly_food_revenue_forecast", 85000.0) or 85000.0)

    # Combine non-archived pipeline BEOs + scanned packet BEOs (deduplicated by BEO #)
    combined_events: Dict[str, Dict[str, Any]] = {}
    for bp in db_data.get("beo_pipeline", []):
        if bool(bp.get("is_archived", False)):
            continue
        bno = str(bp.get("beo_number", "")).strip()
        ev_dt = parse_event_datetime(str(bp.get("event_date", "")), str(bp.get("serve_time_str", "6:00 PM"))).replace(hour=0, minute=0, second=0, microsecond=0)
        gtd = int(bp.get("guaranteed_guests", 0) or 0)
        pp = float(bp.get("price_per_person", 0.0) or 0.0)
        f_rev = round(gtd * pp, 2)
        combined_events[bno] = {
            "beo_number": bno,
            "event_name": bp.get("event_name", f"BEO #{bno}"),
            "service_style": bp.get("service_style", "Banquet Event"),
            "serve_time_str": bp.get("serve_time_str", "6:00 PM"),
            "room_name": bp.get("room_name", "Main Ballroom"),
            "dietary_str": ", ".join(bp.get("dietary_badges") or []) or "—",
            "dt": ev_dt,
            "date_label": ev_dt.strftime("%m/%d"),
            "status": bp.get("status", "Definite"),
            "covers": gtd,
            "food_rev": f_rev,
            "theo_cogs": round(f_rev * (chef_goal / 100.0), 2),
        }

    if active_packet_beos:
        rec_map = {r["name"]: r for r in db_data.get("plated_recipes", [])}
        for pb in active_packet_beos:
            if pb.get("is_no_food_beo"):
                continue
            bno = str(pb.get("beo_number", "")).strip()
            ev_dt = parse_event_datetime(str(pb.get("event_date", "")), str(pb.get("serve_time_str", "6:00 PM"))).replace(hour=0, minute=0, second=0, microsecond=0)
            br = build_tab3_payload_from_parsed_beo(db_data, pb)
            ch_recs = [rec_map[nm] for nm in br["matched_dishes"] if nm in rec_map and not is_beverage_recipe(rec_map[nm])]
            ev_c = evaluate_single_beo_cogs_and_coverage(
                db_data,
                chosen_recs=ch_recs,
                guaranteed_guests=int(br["guaranteed_guests"]),
                price_per_person=float(br["price_per_person"]),
                service_style=br["service_style"],
                protein_count=int(br["protein_count"]),
                rounds_of=int(br["rounds_of"]),
                unpreset_reserved_tables=int(br["unpreset_reserved_tables"]),
                comp_performer_meals=int(br["comp_performer_meals"]),
                preset_alternating_desserts=bool(br.get("preset_alternating_desserts", False)),
                split_entree_counts=br.get("split_entree_counts", []),
            )
            f_rev = float(ev_c["food_revenue"])
            t_cogs = float(ev_c["food_cogs"]) if ev_c["food_cogs"] > 0 else round(f_rev * (chef_goal / 100.0), 2)
            combined_events[bno] = {
                "beo_number": bno,
                "event_name": pb.get("event_name", f"BEO #{bno}"),
                "service_style": pb.get("concise_event_type") or format_concise_event_type(pb.get("service_style", "")),
                "serve_time_str": pb.get("serve_time_str", "6:00 PM"),
                "room_name": pb.get("room_name", "Ballroom"),
                "dietary_str": ", ".join(d["badge"] for d in pb.get("dietary_flags", [])) or "—",
                "dt": ev_dt,
                "date_label": ev_dt.strftime("%m/%d"),
                "status": "Scanned BEO",
                "covers": int(br["guaranteed_guests"]),
                "food_rev": round(f_rev, 2),
                "theo_cogs": round(t_cogs, 2),
            }

    all_ev_list = sorted(combined_events.values(), key=lambda x: (x["dt"], x["beo_number"]))
    if anchor_mode == "packet" and all_ev_list:
        start_dt = all_ev_list[0]["dt"]
    else:
        start_dt = base_today
    end_dt = start_dt + timedelta(days=13)

    # Daily baseline outlet + banquet cadence so days without BEOs still carry realistic hotel F&B baseline pace
    daily_base_rev = (monthly_rev_fc * 0.45) / 30.0
    cadence_14 = [0.82, 0.88, 0.95, 1.05, 1.28, 1.45, 1.22, 0.84, 0.90, 0.98, 1.08, 1.32, 1.48, 1.15]

    date_labels: List[str] = []
    cum_budget: List[float] = []
    cum_theo: List[float] = []
    cum_actual_pace: List[float] = []
    window_events: List[Dict[str, Any]] = []

    rb = rt = ra = 0.0
    mtd_rev = max(1.0, float(s.get("mtd_actual_food_revenue", 42500.0) or 42500.0))
    mtd_cogs = float(s.get("mtd_actual_cogs", 11200.0) or 11200.0)
    live_act_fc_ratio = min(0.45, max(0.16, mtd_cogs / mtd_rev))

    for i in range(14):
        cur_d = start_dt + timedelta(days=i)
        lbl = cur_d.strftime("%b %d")
        date_labels.append(lbl)
        day_evs = [e for e in all_ev_list if e["dt"] == cur_d]
        window_events.extend(day_evs)

        beo_rev_day = sum(e["food_rev"] for e in day_evs)
        beo_cogs_day = sum(e["theo_cogs"] for e in day_evs)
        tot_day_rev = (daily_base_rev * cadence_14[i]) + beo_rev_day

        day_bud_cogs = tot_day_rev * (corp_bud_pct / 100.0)
        day_theo_cogs = (daily_base_rev * cadence_14[i] * (chef_goal / 100.0)) + beo_cogs_day
        day_act_pace = tot_day_rev * live_act_fc_ratio

        rb += day_bud_cogs
        rt += day_theo_cogs
        ra += day_act_pace
        cum_budget.append(round(rb, 0))
        cum_theo.append(round(rt, 0))
        cum_actual_pace.append(round(ra, 0))

    past_mtd_events = [e for e in all_ev_list if e["dt"] < start_dt]
    shown_events = (window_events if window_events else all_ev_list[:14]) if anchor_mode == "packet" else window_events

    def _fmt_ev_row(e: Dict[str, Any]) -> Dict[str, Any]:
        clean_nm = re.sub(rf"^#?{re.escape(str(e['beo_number']))}\s*[-•:]?\s*", "", str(e.get("event_name", ""))).strip()
        st_concise = format_concise_event_type(str(e.get("service_style", "")))
        full_style_lbl = f"{clean_nm} — {st_concise}" if (clean_nm and st_concise and st_concise.lower() not in clean_nm.lower()) else (clean_nm or f"Banquet Event ({st_concise})")
        return {
            "BEO #": f"#{e['beo_number']}",
            "Event": f"#{e['beo_number']} {clean_nm[:22]}",
            "Event & Style": full_style_lbl,
            "Date": e["dt"].strftime("%m/%d/%y"),
            "Serve Time": e.get("serve_time_str", "6:00 PM"),
            "Room": e.get("room_name", "Main Ballroom"),
            "Dietary Alerts": e.get("dietary_str", "—"),
            "Status": e["status"],
            "Covers": e["covers"],
            "Food Rev ($)": e["food_rev"],
            "Theo. COGS ($)": e["theo_cogs"],
            "Theo. FC%": round((e["theo_cogs"] / e["food_rev"] * 100.0), 1) if e["food_rev"] > 0 else 0.0,
        }

    return {
        "start_date_str": start_dt.strftime("%b %d, %Y"),
        "end_date_str": end_dt.strftime("%b %d, %Y"),
        "date_labels": date_labels,
        "cum_budget": cum_budget,
        "cum_forecast": cum_theo,
        "cum_actual_pace": cum_actual_pace,
        "window_beo_count": len(shown_events),
        "window_covers": sum(e["covers"] for e in shown_events),
        "window_food_rev": round(sum(e["food_rev"] for e in shown_events), 2),
        "window_theo_cogs": round(sum(e["theo_cogs"] for e in shown_events), 2),
        "projected_14d_cushion": round((cum_budget[-1] - cum_theo[-1]) if cum_budget else 0.0, 2),
        "event_rows": [_fmt_ev_row(e) for e in shown_events],
        "completed_past_rows": [_fmt_ev_row(e) for e in past_mtd_events],
    }


def compute_sku_mom_price_change(
    db_data: Dict[str, Any],
    ing: Dict[str, Any],
    *,
    history_by_sku: Optional[Dict[str, List[Dict[str, Any]]]] = None,
    lookback_days: int = 35,
) -> Dict[str, Any]:
    """
    Computes a SKU's Month-over-Month (30-day) price movement from `price_history` + `last_price`:
      - Uses the earliest historical `old_price` inside the rolling ~30-day window (capturing stair-step creep),
        falling back to the latest history record or `ing["last_price"]`.
      - Returns `{baseline_price, current_price, dollar_delta, pct_delta, display}` for the Food & Liquor Pantry table.
    """
    cur_p = round(float(ing.get("price", 0.0) or 0.0), 2)
    sk = str(ing.get("sku", "")).strip()
    if cur_p <= 0.0:
        return {
            "baseline_price": 0.0,
            "current_price": 0.0,
            "dollar_delta": 0.0,
            "pct_delta": 0.0,
            "display": "—",
        }

    if history_by_sku is not None:
        sku_hist = history_by_sku.get(sk, [])
    else:
        sku_hist = [h for h in (db_data.get("price_history") or []) if str(h.get("sku", "")).strip() == sk]

    base_p = 0.0
    if sku_hist:
        now_dt = datetime.now()
        recent_entries: List[Dict[str, Any]] = []
        for h in sku_hist:
            dt_s = str(h.get("date", "") or "").strip()[:10]
            try:
                h_dt = datetime.strptime(dt_s, "%Y-%m-%d")
                if (now_dt - h_dt).days <= lookback_days:
                    recent_entries.append(h)
            except Exception:
                recent_entries.append(h)
        pool = recent_entries if recent_entries else sku_hist[-1:]
        for h in pool:
            op = float(h.get("old_price", 0.0) or 0.0)
            if op > 0.0:
                base_p = round(op, 2)
                break

    if base_p <= 0.0:
        lp = float(ing.get("last_price", 0.0) or 0.0)
        if lp > 0.0:
            base_p = round(lp, 2)
        else:
            base_p = cur_p

    delta_d = round(cur_p - base_p, 2)
    pct_d = round(((cur_p - base_p) / base_p) * 100.0, 1) if base_p > 0.0 else 0.0

    if delta_d > 0.005:
        disp = f"🔺 +${delta_d:,.2f} (+{pct_d:.1f}%)"
    elif delta_d < -0.005:
        disp = f"🟢 -${abs(delta_d):,.2f} ({pct_d:.1f}%)"
    else:
        disp = "— (0.0%)"

    return {
        "baseline_price": base_p,
        "current_price": cur_p,
        "dollar_delta": delta_d,
        "pct_delta": pct_d,
        "display": disp,
    }


def get_top5_morning_price_watchlist(db_data: Dict[str, Any], top_n: int = 5) -> List[Dict[str, Any]]:
    """
    PlateSigma™ Morning Price-Spike & Stair-Step Creep Watchlist:
      - Ranks the Top N highest-impact SKU price hikes hitting active recipes!
    """
    candidates: Dict[str, Dict[str, Any]] = {}
    ing_by_sku = {str(i.get("sku", "")).strip(): i for i in db_data.get("ingredients", [])}

    for h in reversed(db_data.get("price_history", [])):
        sk = str(h.get("sku", "")).strip()
        if not sk or sk in candidates:
            continue
        pct = float(h.get("pct_change", 0.0) or 0.0)
        crp = float(h.get("creep_30d_pct", pct) or pct)
        eff_pct = max(pct, crp)
        if eff_pct <= 0.0:
            continue
        ing = ing_by_sku.get(sk, {})
        imp = get_deep_impacted_recipes(db_data, ing_name=ing.get("name", h.get("name", "")), sku=sk)
        rec_hits = imp["impacted_preps"] + imp["impacted_dishes"]
        old_p = float(h.get("old_price", 0.0) or 0.0)
        new_p = float(h.get("new_price", 0.0) or 0.0)
        dollar_jump = max(0.0, new_p - old_p)
        candidates[sk] = {
            "SKU": sk,
            "Ingredient": ing.get("name", h.get("name", "")),
            "Purveyor": ing.get("vendor", h.get("vendor", "")),
            "GPO Status": ing.get("gpo_status", infer_default_gpo_contract_status(ing)),
            "Old ($)": round(old_p, 2),
            "New ($)": round(new_p, 2),
            "Jump (%)": f"+{eff_pct:.1f}%" + (" (30d Creep)" if crp > pct and crp >= 5.0 else ""),
            "Impacted Specs": len(rec_hits),
            "_rank_score": dollar_jump * (1 + len(rec_hits)),
        }

    # Also check any ingredient where `price > last_price` not yet in history
    for sk, ing in ing_by_sku.items():
        if sk in candidates or is_non_food_item(ing):
            continue
        cur_p = float(ing.get("price", 0.0) or 0.0)
        lst_p = float(ing.get("last_price", cur_p) or cur_p)
        if lst_p > 0 and cur_p > lst_p:
            pct = round(((cur_p - lst_p) / lst_p) * 100.0, 1)
            imp = get_deep_impacted_recipes(db_data, ing_name=ing.get("name", ""), sku=sk)
            rec_hits = imp["impacted_preps"] + imp["impacted_dishes"]
            candidates[sk] = {
                "SKU": sk,
                "Ingredient": ing.get("name", ""),
                "Purveyor": ing.get("vendor", ""),
                "GPO Status": ing.get("gpo_status", infer_default_gpo_contract_status(ing)),
                "Old ($)": round(lst_p, 2),
                "New ($)": round(cur_p, 2),
                "Jump (%)": f"+{pct:.1f}%",
                "Impacted Specs": len(rec_hits),
                "_rank_score": (cur_p - lst_p) * (1 + len(rec_hits)),
            }

    ranked = sorted(candidates.values(), key=lambda x: -x["_rank_score"])[: max(1, int(top_n or 5))]
    for r in ranked:
        r.pop("_rank_score", None)
    return ranked


def compute_kitchen_pantry_and_beo_readiness(
    db_data: Dict[str, Any],
    active_packet_beos: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Summarizes Pantry SKU completeness, GPO compliance, SigmaTree™ recipe counts, and BEO mapping coverage."""
    ings = [i for i in db_data.get("ingredients", []) if not bool(i.get("is_archived", False))]
    food_bar = [i for i in ings if not is_non_food_item(i)]
    nf = [i for i in ings if is_non_food_item(i)]
    confirmed = [i for i in food_bar if not is_missing_or_unpriced_ing(i)[0] and not is_missing_or_unpriced_ing(i)[1]]
    unmatched = [i for i in food_bar if is_missing_or_unpriced_ing(i)[0] or is_missing_or_unpriced_ing(i)[1]]

    plated = [r for r in db_data.get("plated_recipes", []) if not bool(r.get("is_archived", False))]
    subs = [s for s in db_data.get("sub_recipes", []) if not bool(s.get("is_archived", False))]
    gpo = audit_property_gpo_compliance(db_data)

    beo_total = 0
    beo_100_mapped = 0
    unmapped_phrases_cnt = 0
    if active_packet_beos:
        pkt_g = build_consolidated_packet_order_guide(db_data, active_packet_beos)
        beo_total = pkt_g["total_food_beo_count"]
        beo_100_mapped = pkt_g["fully_mapped_food_beo_count"]
        unmapped_phrases_cnt = len(pkt_g.get("packet_unmatched_lines", []))
    else:
        beo_total = sum(1 for b in db_data.get("beo_pipeline", []) if not bool(b.get("is_archived", False)))
        beo_100_mapped = beo_total

    return {
        "confirmed_skus": len(confirmed),
        "unmatched_skus": len(unmatched),
        "non_food_skus": len(nf),
        "gpo_compliance_pct": gpo["gpo_compliance_pct"],
        "plated_count": len(plated),
        "sub_recipe_count": len(subs),
        "total_recipes": len(plated) + len(subs),
        "beo_total": beo_total,
        "beo_100_mapped": beo_100_mapped,
        "unmapped_phrases_cnt": unmapped_phrases_cnt,
    }


def analyze_sales_vs_beo_integrity_radar(
    db_data: Dict[str, Any],
    active_packet_beos: Optional[List[Dict[str, Any]]] = None,
    delphi_sales_target: Optional[float] = None,
    ref_dt: Optional[datetime] = None,
) -> Dict[str, Any]:
    """
    Chef CYA — Sales vs. BEO Integrity Radar:
      1) Delphi Sales Forecast vs. Verified Net USALI BEO Food Revenue Tie-Out
         (exposes missing/mismatched BEOs AND `++` inclusive service-charge/tax top-line inflation!)
      2) Over-Discounted Menu & Margin-Floor Erosion Detector
         (flags BEOs where Sales priced a menu below rack/menu value so deeply that theoretical FC% breaches Budget FC%!)
      3) Late "Pop-Up" Sandbag Lead-Time Tracker (`<72h` Rush & `<5d` Short-Notice covers/events)
    """
    s = db_data.get("settings", {})
    bud_fc = float(s.get("corporate_budget_fc_pct", 28.0) or 28.0)
    chef_goal = float(s.get("chef_goal_fc_pct", 25.0) or 25.0)
    rec_map = {r["name"]: r for r in db_data.get("plated_recipes", [])}

    beos_to_audit: List[Dict[str, Any]] = []
    if active_packet_beos:
        beos_to_audit = [b for b in active_packet_beos if not b.get("is_no_food_beo")]

    gross_stated_rev = 0.0
    verified_net_rev = 0.0
    inclusive_phantom_gap = 0.0
    discount_erosion_dollars = 0.0
    over_discounted_count = 0
    sandbag_popup_count = 0
    sandbag_popup_covers = 0

    # Check rolling snapshots for pop-ups added between snapshots!
    snaps = db_data.get("beo_packet_snapshots") or []
    known_popup_nums: set = set()
    if len(snaps) >= 2:
        older_nums = set((snaps[-2].get("events") or {}).keys())
        newer_nums = set((snaps[-1].get("events") or {}).keys())
        known_popup_nums = newer_nums - older_nums
    elif len(snaps) == 1 and active_packet_beos:
        base_nums = set((snaps[-1].get("events") or {}).keys())
        cur_nums = {str(b.get("beo_number", "")) for b in beos_to_audit}
        known_popup_nums = cur_nums - base_nums

    audit_rows: List[Dict[str, Any]] = []
    anchor_now = ref_dt or datetime.now()

    for pb in beos_to_audit:
        bno = str(pb.get("beo_number", "")).strip()
        ev_nm = str(pb.get("event_name", f"BEO #{bno}"))
        br = build_tab3_payload_from_parsed_beo(db_data, pb)
        gtd = max(1, int(br["guaranteed_guests"] or 1))
        stated_pp = float(pb.get("price_per_person", br["price_per_person"]) or 0.0)
        net_pp = float(pb.get("net_food_price_per_person", stated_pp) or stated_pp)
        is_incl = bool(pb.get("is_price_inclusive", False))

        ch_recs = [rec_map[nm] for nm in br["matched_dishes"] if nm in rec_map and not is_beverage_recipe(rec_map[nm])]
        ev_c = evaluate_single_beo_cogs_and_coverage(
            db_data,
            chosen_recs=ch_recs,
            guaranteed_guests=gtd,
            price_per_person=stated_pp if not is_incl else stated_pp,
            service_style=br["service_style"],
            protein_count=int(br["protein_count"]),
            rounds_of=int(br["rounds_of"]),
            unpreset_reserved_tables=int(br["unpreset_reserved_tables"]),
            comp_performer_meals=int(br["comp_performer_meals"]),
            preset_alternating_desserts=bool(br.get("preset_alternating_desserts", False)),
            split_entree_counts=br.get("split_entree_counts", []),
        )
        # Stated gross top-line vs USALI net food revenue
        ev_gross = round(gtd * stated_pp, 2)
        ev_net = round(gtd * net_pp, 2) if is_incl else round(float(ev_c["food_revenue"]), 2)
        ev_cogs = round(float(ev_c["food_cogs"]), 2)
        gross_stated_rev += ev_gross
        verified_net_rev += ev_net
        if is_incl:
            inclusive_phantom_gap += max(0.0, ev_gross - ev_net)

        # Target menu price needed to hit Corporate Budget FC % on these exact dishes
        target_pp_for_budget = round((ev_cogs / gtd) / (bud_fc / 100.0), 2) if bud_fc > 0 else net_pp
        target_pp_for_goal = round((ev_cogs / gtd) / (chef_goal / 100.0), 2) if chef_goal > 0 else net_pp
        theo_fc_net = round((ev_cogs / ev_net) * 100.0, 1) if ev_net > 0 else 0.0

        flags: List[str] = []
        if is_incl:
            flags.append(f"💸 ++ Inclusive (-${ev_gross - ev_net:,.0f} Tax/Grat)")
        if int(br["comp_performer_meals"] or 0) > 0:
            flags.append(f"🎸 {br['comp_performer_meals']} Unbilled Comp Meals")
        if ev_net > 0 and theo_fc_net > bud_fc:
            over_discounted_count += 1
            shortfall = max(0.0, (target_pp_for_budget - net_pp) * gtd)
            discount_erosion_dollars += shortfall
            flags.append(f"📉 Over-Discounted (${net_pp:.2f} vs ${target_pp_for_budget:.2f} Min)")

        # Pop-Up / Short-Notice Sandbag Detection
        ev_dt = parse_event_datetime(str(pb.get("event_date", "")), str(pb.get("serve_time_str", "6:00 PM")))
        hrs_notice = (ev_dt - anchor_now).total_seconds() / 3600.0
        is_popup_ev = (bno in known_popup_nums) or ("pop-up" in ev_nm.lower()) or ("urgent" in ev_nm.lower()) or (0 <= hrs_notice <= 72.0)
        if is_popup_ev:
            sandbag_popup_count += 1
            sandbag_popup_covers += gtd
            flags.append("⚡ Late Pop-Up / <72h Notice")

        audit_rows.append({
            "BEO #": f"#{bno}",
            "Event": ev_nm[:28],
            "Covers": gtd,
            "BEO Stated $/PP": round(stated_pp, 2),
            "USALI Net $/PP": round(net_pp, 2),
            f"Min $/PP for {bud_fc:g}% Budget": target_pp_for_budget,
            "Event COGS ($)": ev_cogs,
            "Net Theo. FC%": theo_fc_net,
            "Sales Integrity Flags": " • ".join(flags) if flags else "✅ Clean Contract Pricing",
        })

    eff_delphi_target = (
        float(delphi_sales_target)
        if (delphi_sales_target is not None and float(delphi_sales_target) > 0)
        else float(s.get("delphi_sales_food_rev_target", 0.0) or gross_stated_rev)
    )
    if eff_delphi_target <= 0:
        eff_delphi_target = gross_stated_rev

    delphi_vs_net_gap = round(eff_delphi_target - verified_net_rev, 2)

    return {
        "audited_beo_count": len(audit_rows),
        "delphi_sales_target": round(eff_delphi_target, 2),
        "gross_stated_beo_rev": round(gross_stated_rev, 2),
        "verified_usali_net_rev": round(verified_net_rev, 2),
        "delphi_vs_net_gap": delphi_vs_net_gap,
        "inclusive_phantom_gap": round(inclusive_phantom_gap, 2),
        "over_discounted_count": over_discounted_count,
        "discount_erosion_dollars": round(discount_erosion_dollars, 2),
        "sandbag_popup_count": sandbag_popup_count,
        "sandbag_popup_covers": sandbag_popup_covers,
        "audit_rows": audit_rows,
    }


# ---------------- FDA VERTICAL NUTRITION FACTS & HILTON GRAB-AND-GO LABEL ENGINE ----------------

def _infer_usda_macro_profile_per_100g(ing: Dict[str, Any]) -> Dict[str, float]:
    """
    Returns realistic USDA culinary nutrient profile per 100g edible portion + FDA Big-9 allergens
    based on ingredient name, canonical family, and department (with optional per-SKU `nutrition_per_100g` override!).
    """
    if isinstance(ing.get("nutrition_per_100g"), dict):
        ov = ing["nutrition_per_100g"]
        return {
            "kcal": float(ov.get("kcal", 120.0)),
            "fat_g": float(ov.get("fat_g", 4.0)),
            "sat_fat_g": float(ov.get("sat_fat_g", 1.0)),
            "trans_fat_g": float(ov.get("trans_fat_g", 0.0)),
            "chol_mg": float(ov.get("chol_mg", 15.0)),
            "sodium_mg": float(ov.get("sodium_mg", 220.0)),
            "carb_g": float(ov.get("carb_g", 12.0)),
            "fiber_g": float(ov.get("fiber_g", 1.0)),
            "sugar_g": float(ov.get("sugar_g", 2.0)),
            "protein_g": float(ov.get("protein_g", 8.0)),
        }

    nm = f"{ing.get('name', '')} {ing.get('canonical_family', '')} {ing.get('department', '')}".lower()

    if any(k in nm for k in ["butter", "margarine"]):
        return {"kcal": 717.0, "fat_g": 81.0, "sat_fat_g": 51.0, "trans_fat_g": 0.0, "chol_mg": 215.0, "sodium_mg": 575.0 if "unsalted" not in nm else 11.0, "carb_g": 0.1, "fiber_g": 0.0, "sugar_g": 0.1, "protein_g": 0.9}
    if any(k in nm for k in ["oil", "shortening", "fryer", "canola", "olive oil"]):
        return {"kcal": 884.0, "fat_g": 100.0, "sat_fat_g": 14.0 if "olive" in nm else 7.5, "trans_fat_g": 0.0, "chol_mg": 0.0, "sodium_mg": 0.0, "carb_g": 0.0, "fiber_g": 0.0, "sugar_g": 0.0, "protein_g": 0.0}
    if any(k in nm for k in ["mayonnaise", "mayo", "aioli"]):
        return {"kcal": 680.0, "fat_g": 75.0, "sat_fat_g": 12.0, "trans_fat_g": 0.0, "chol_mg": 42.0, "sodium_mg": 635.0, "carb_g": 0.6, "fiber_g": 0.0, "sugar_g": 0.6, "protein_g": 1.0}
    if any(k in nm for k in ["heavy cream", "whipping cream"]):
        return {"kcal": 340.0, "fat_g": 36.0, "sat_fat_g": 23.0, "trans_fat_g": 0.0, "chol_mg": 115.0, "sodium_mg": 38.0, "carb_g": 2.8, "fiber_g": 0.0, "sugar_g": 2.8, "protein_g": 2.1}
    if any(k in nm for k in ["yogurt"]):
        return {"kcal": 97.0, "fat_g": 5.0, "sat_fat_g": 3.2, "trans_fat_g": 0.0, "chol_mg": 15.0, "sodium_mg": 36.0, "carb_g": 3.9, "fiber_g": 0.0, "sugar_g": 3.5, "protein_g": 9.0}
    if any(k in nm for k in ["cheese", "cheddar", "parmesan", "feta", "boursin", "cream cheese", "swiss", "provolone", "mozzarella"]):
        return {"kcal": 375.0, "fat_g": 30.0, "sat_fat_g": 19.0, "trans_fat_g": 0.0, "chol_mg": 95.0, "sodium_mg": 680.0, "carb_g": 3.2, "fiber_g": 0.0, "sugar_g": 0.8, "protein_g": 23.0}
    if any(k in nm for k in ["milk"]):
        return {"kcal": 61.0, "fat_g": 3.2, "sat_fat_g": 1.9, "trans_fat_g": 0.0, "chol_mg": 10.0, "sodium_mg": 43.0, "carb_g": 4.8, "fiber_g": 0.0, "sugar_g": 5.0, "protein_g": 3.2}
    if any(k in nm for k in ["egg"]):
        return {"kcal": 143.0, "fat_g": 9.5, "sat_fat_g": 3.1, "trans_fat_g": 0.0, "chol_mg": 372.0, "sodium_mg": 142.0, "carb_g": 0.7, "fiber_g": 0.0, "sugar_g": 0.4, "protein_g": 12.6}
    if any(k in nm for k in ["bacon", "sausage", "salami", "prosciutto", "charcuterie", "pepperoni"]):
        return {"kcal": 410.0, "fat_g": 33.0, "sat_fat_g": 11.5, "trans_fat_g": 0.0, "chol_mg": 88.0, "sodium_mg": 1350.0, "carb_g": 1.8, "fiber_g": 0.0, "sugar_g": 0.5, "protein_g": 25.0}
    if any(k in nm for k in ["turkey", "chicken", "poultry", "ham", "deli"]):
        return {"kcal": 145.0, "fat_g": 3.8, "sat_fat_g": 1.1, "trans_fat_g": 0.0, "chol_mg": 72.0, "sodium_mg": 540.0 if "deli" in nm or "ham" in nm else 82.0, "carb_g": 0.8, "fiber_g": 0.0, "sugar_g": 0.3, "protein_g": 26.0}
    if any(k in nm for k in ["beef", "tenderloin", "psmo", "short rib", "sirloin", "ribeye", "brisket"]):
        return {"kcal": 242.0, "fat_g": 15.5, "sat_fat_g": 6.4, "trans_fat_g": 0.4, "chol_mg": 78.0, "sodium_mg": 68.0, "carb_g": 0.0, "fiber_g": 0.0, "sugar_g": 0.0, "protein_g": 25.5}
    if any(k in nm for k in ["pork"]):
        return {"kcal": 218.0, "fat_g": 12.8, "sat_fat_g": 4.6, "trans_fat_g": 0.0, "chol_mg": 76.0, "sodium_mg": 66.0, "carb_g": 0.0, "fiber_g": 0.0, "sugar_g": 0.0, "protein_g": 25.0}
    if any(k in nm for k in ["salmon", "tilapia", "halibut", "cod", "shrimp", "crab", "lobster", "seafood", "fish"]):
        return {"kcal": 138.0, "fat_g": 4.2, "sat_fat_g": 0.9, "trans_fat_g": 0.0, "chol_mg": 95.0 if "shrimp" in nm else 58.0, "sodium_mg": 145.0, "carb_g": 0.0, "fiber_g": 0.0, "sugar_g": 0.0, "protein_g": 23.5}
    if any(k in nm for k in ["croissant", "danish", "pastry", "cake", "cheesecake", "cookie", "brownie"]):
        return {"kcal": 385.0, "fat_g": 19.5, "sat_fat_g": 10.5, "trans_fat_g": 0.0, "chol_mg": 65.0, "sodium_mg": 340.0, "carb_g": 46.0, "fiber_g": 1.6, "sugar_g": 22.0, "protein_g": 6.5}
    if any(k in nm for k in ["bread", "brioche", "bagel", "bun", "slider", "roll", "crostini", "tortilla", "wrap", "panko", "flour", "granola"]):
        return {"kcal": 282.0, "fat_g": 4.2, "sat_fat_g": 1.0, "trans_fat_g": 0.0, "chol_mg": 8.0, "sodium_mg": 470.0, "carb_g": 52.0, "fiber_g": 2.8, "sugar_g": 5.5, "protein_g": 9.2}
    if any(k in nm for k in ["pasta", "penne", "grits", "rice", "potato", "french-fry", "fries"]):
        return {"kcal": 158.0, "fat_g": 2.2, "sat_fat_g": 0.4, "trans_fat_g": 0.0, "chol_mg": 0.0, "sodium_mg": 125.0, "carb_g": 31.0, "fiber_g": 2.2, "sugar_g": 0.9, "protein_g": 4.2}
    if any(k in nm for k in ["sugar", "honey", "syrup", "jam", "glaze", "chocolate"]):
        return {"kcal": 335.0, "fat_g": 2.0, "sat_fat_g": 1.2, "trans_fat_g": 0.0, "chol_mg": 0.0, "sodium_mg": 12.0, "carb_g": 82.0, "fiber_g": 0.5, "sugar_g": 78.0, "protein_g": 0.6}
    if any(k in nm for k in ["salt", "kosher salt", "sea salt"]):
        return {"kcal": 0.0, "fat_g": 0.0, "sat_fat_g": 0.0, "trans_fat_g": 0.0, "chol_mg": 0.0, "sodium_mg": 38758.0, "carb_g": 0.0, "fiber_g": 0.0, "sugar_g": 0.0, "protein_g": 0.0}
    if any(k in nm for k in ["walnut", "pecan", "almond", "pistachio", "cashew", "peanut", "nut"]):
        return {"kcal": 615.0, "fat_g": 56.0, "sat_fat_g": 6.2, "trans_fat_g": 0.0, "chol_mg": 0.0, "sodium_mg": 4.0, "carb_g": 16.0, "fiber_g": 7.5, "sugar_g": 3.8, "protein_g": 17.5}
    if any(k in nm for k in ["berry", "strawberry", "blueberry", "melon", "pear", "apple", "fruit", "lemon", "lime", "grapefruit", "cranberry"]):
        return {"kcal": 48.0, "fat_g": 0.3, "sat_fat_g": 0.0, "trans_fat_g": 0.0, "chol_mg": 0.0, "sodium_mg": 2.0, "carb_g": 12.0, "fiber_g": 2.1, "sugar_g": 8.4, "protein_g": 0.7}
    # Vegetables, greens, tomatoes, herbs, cauliflower, green beans
    return {"kcal": 28.0, "fat_g": 0.3, "sat_fat_g": 0.0, "trans_fat_g": 0.0, "chol_mg": 0.0, "sodium_mg": 24.0, "carb_g": 5.5, "fiber_g": 2.0, "sugar_g": 2.4, "protein_g": 1.6}


def _detect_fda_big9_allergens_from_name(text_blob: str) -> List[str]:
    low = str(text_blob or "").lower()
    hits: List[str] = []
    rules = [
        ("Milk", ["milk", "butter", "cream", "cheese", "cheddar", "parmesan", "feta", "boursin", "yogurt", "whey", "brioche", "croissant", "cheesecake"]),
        ("Eggs", ["egg", "mayonnaise", "mayo", "aioli", "brioche", "french toast", "cake", "cheesecake"]),
        ("Fish", ["salmon", "tilapia", "halibut", "cod", "tuna", "anchovy", "worcestershire"]),
        ("Crustacean Shellfish", ["shrimp", "crab", "lobster", "crawfish", "prawn"]),
        ("Tree Nuts", ["walnut", "pecan", "almond", "pistachio", "cashew", "hazelnut", "macadamia", "pine nut"]),
        ("Peanuts", ["peanut"]),
        ("Wheat", ["wheat", "flour", "bread", "brioche", "croissant", "bagel", "bun", "slider", "roll", "crostini", "pasta", "penne", "panko", "cake", "cookie", "danish", "soy sauce"]),
        ("Soy", ["soy", "edamame", "tofu", "teriyaki", "soybean"]),
        ("Sesame", ["sesame", "tahini"]),
    ]
    for alg_name, kws in rules:
        if any(k in low for k in kws):
            hits.append(alg_name)
    return hits


def _fda_round_calories(val: float) -> int:
    if val < 5.0:
        return 0
    if val <= 50.0:
        return int(round(val / 5.0) * 5)
    return int(round(val / 10.0) * 10)


def _fda_round_fat(val: float) -> float:
    if val < 0.5:
        return 0.0
    if val < 5.0:
        return round(round(val * 2.0) / 2.0, 1)
    return float(int(round(val)))


def _fda_round_sodium_or_chol(val: float, is_chol: bool = False) -> int:
    if is_chol:
        if val < 2.0:
            return 0
        return int(round(val / 5.0) * 5)
    if val < 5.0:
        return 0
    if val <= 140.0:
        return int(round(val / 5.0) * 5)
    return int(round(val / 10.0) * 10)


def _flatten_recipe_edible_oz_per_serving(
    db_data: Dict[str, Any],
    items: List[Dict[str, Any]],
    scale_factor: float,
    edible_agg: Dict[str, Dict[str, Any]],
    depth: int = 0,
) -> None:
    if depth > 10:
        return
    for it in items:
        ep_oz = float(it.get("qty", 0.0) or 0.0) * scale_factor * UNIT_TO_OZ.get(it.get("unit", "oz"), 1.0)
        if ep_oz <= 0:
            continue
        if it.get("type") == "Ingredient":
            ing = get_ingredient_obj(db_data, ing_name=it.get("name", ""), sku=str(it.get("sku", ""))) or {"name": it.get("name", ""), "sku": it.get("sku", "")}
            k = str(ing.get("sku") or ing.get("name"))
            slot = edible_agg.setdefault(k, {"ing": ing, "ep_oz": 0.0})
            slot["ep_oz"] += ep_oz
            if bool(it.get("is_fried", False)) and bool(db_data.get("settings", {}).get("toggle_fryer_oil", True)):
                q_idx = compute_live_q_factor_indices(db_data)
                up_pct = float(q_idx.get("fryer_uptake_pct", 12.0) or 12.0) / 100.0
                oil_ing = get_ingredient_obj(db_data, sku=str(q_idx.get("fryer_oil_sku", ""))) or {"name": "Vegetable Frying Oil", "sku": "FRYER-OIL"}
                ok = str(oil_ing.get("sku") or "FRYER-OIL")
                oslot = edible_agg.setdefault(ok, {"ing": oil_ing, "ep_oz": 0.0})
                oslot["ep_oz"] += ep_oz * up_pct
        else:
            sub = next((s for s in db_data.get("sub_recipes", []) if s["name"] == it.get("name")), None)
            if sub:
                b_oz = float(sub.get("batch_yield_qty", 1.0) or 1.0) * UNIT_TO_OZ.get(sub.get("batch_yield_unit", "oz"), 1.0)
                s_sc = (ep_oz / b_oz) if b_oz > 0 else 0.0
                _flatten_recipe_edible_oz_per_serving(db_data, sub.get("items", []), s_sc, edible_agg, depth + 1)


def calculate_recipe_fda_nutrition_and_allergens(
    db_data: Dict[str, Any],
    recipe_name: str,
    override_allergens: Optional[List[str]] = None,
    custom_ingredients_str: Optional[str] = None,
    target_serving_oz: Optional[float] = None,
    portion_cut_count: Optional[int] = None,
) -> Dict[str, Any]:
    """
    FDA Vertical Nutrition Facts & Hilton Coffee-Shop Grab-and-Go Label Calculator:
      - Flattens arbitrary-depth `T1 -> T2 -> T3` recipes to edible grams per 1 serving (`1 oz = 28.3495 g`),
        including 12% fryer oil uptake on fried lines!
      - Applies FDA 21 CFR 101.9 rounding rules & 2,000-kcal % Daily Values.
      - Generates descending-by-weight Ingredient Declaration & FDA Big-9 `CONTAINS:` allergen callout!
    """
    rec = next((r for r in db_data.get("plated_recipes", []) if r["name"] == recipe_name), None)
    is_sub = False
    if rec is None:
        rec = next((s for s in db_data.get("sub_recipes", []) if s["name"] == recipe_name), None)
        is_sub = True
    if rec is None:
        return {"ok": False, "reason": f"Recipe '{recipe_name}' not found."}

    raw_base_p = 1.0 if is_sub else max(1.0, float(rec.get("base_portions", 1) or 1))
    base_p = max(1.0, float(portion_cut_count)) if (portion_cut_count is not None and int(portion_cut_count) >= 1) else raw_base_p
    edible_agg: Dict[str, Dict[str, Any]] = {}
    _flatten_recipe_edible_oz_per_serving(db_data, rec.get("items", []), (1.0 / base_p), edible_agg)

    totals = {
        "kcal": 0.0, "fat_g": 0.0, "sat_fat_g": 0.0, "trans_fat_g": 0.0,
        "chol_mg": 0.0, "sodium_mg": 0.0, "carb_g": 0.0, "fiber_g": 0.0,
        "sugar_g": 0.0, "protein_g": 0.0,
    }
    total_grams = 0.0
    total_oz = 0.0
    weighted_ings: List[Tuple[float, str]] = []
    detected_algs: set = set()

    for entry in edible_agg.values():
        ing = entry["ing"]
        ep_oz = float(entry["ep_oz"])
        grams = ep_oz * 28.3495
        total_oz += ep_oz
        total_grams += grams

        prof = _infer_usda_macro_profile_per_100g(ing)
        factor = grams / 100.0
        for mk in totals:
            totals[mk] += prof[mk] * factor

        clean_lbl = normalize_ingredient_to_fda_consumer_label(ing)
        weighted_ings.append((grams, clean_lbl))
        for alg in _detect_fda_big9_allergens_from_name(f"{ing.get('name', '')} {ing.get('vendor_invoice_desc', '')}"):
            detected_algs.add(alg)

    raw_calc_oz = max(0.01, total_oz)
    if target_serving_oz is not None and float(target_serving_oz) > 0:
        wt_scale = float(target_serving_oz) / raw_calc_oz
        total_oz = float(target_serving_oz)
        total_grams = total_oz * 28.3495
        for mk in totals:
            totals[mk] *= wt_scale

    weighted_ings.sort(key=lambda x: -x[0])
    ing_decl_list = list(dict.fromkeys(nm for _, nm in weighted_ings if nm))
    final_allergens = [a for a in FDA_BIG9_ALLERGENS if a in (set(override_allergens) if override_allergens is not None else detected_algs)]

    cal_r = _fda_round_calories(totals["kcal"])
    fat_r = _fda_round_fat(totals["fat_g"])
    sat_r = _fda_round_fat(totals["sat_fat_g"])
    trn_r = _fda_round_fat(totals["trans_fat_g"])
    chl_r = _fda_round_sodium_or_chol(totals["chol_mg"], is_chol=True)
    sod_r = _fda_round_sodium_or_chol(totals["sodium_mg"], is_chol=False)
    crb_r = int(round(totals["carb_g"]))
    fib_r = int(round(totals["fiber_g"]))
    sug_r = int(round(totals["sugar_g"]))
    pro_r = int(round(totals["protein_g"]))

    # FDA 2,000 kcal Daily Reference Values
    dv = {
        "fat_dv": int(round((totals["fat_g"] / 78.0) * 100.0)),
        "sat_dv": int(round((totals["sat_fat_g"] / 20.0) * 100.0)),
        "chol_dv": int(round((totals["chol_mg"] / 300.0) * 100.0)),
        "sodium_dv": int(round((totals["sodium_mg"] / 2300.0) * 100.0)),
        "carb_dv": int(round((totals["carb_g"] / 275.0) * 100.0)),
        "fiber_dv": int(round((totals["fiber_g"] / 28.0) * 100.0)),
        "protein_dv": int(round((totals["protein_g"] / 50.0) * 100.0)),
    }

    return {
        "ok": True,
        "recipe_name": recipe_name,
        "outlet": rec.get("outlet", "Coffee Shop / Made Market"),
        "menu_price": float(rec.get("current_menu_price", 0.0) or 0.0),
        "raw_recipe_serving_oz": round(raw_calc_oz, 2),
        "base_portions_used": int(round(base_p)),
        "serving_oz": round(total_oz, 2),
        "serving_grams": max(1, int(round(total_grams))),
        "calories": cal_r,
        "total_fat_g": fat_r,
        "sat_fat_g": sat_r,
        "trans_fat_g": trn_r,
        "cholesterol_mg": chl_r,
        "sodium_mg": sod_r,
        "total_carb_g": crb_r,
        "dietary_fiber_g": fib_r,
        "total_sugars_g": sug_r,
        "protein_g": pro_r,
        "daily_values": dv,
        "ingredients_descending": ing_decl_list,
        "ingredients_declaration_str": (
            str(custom_ingredients_str).strip()
            if (custom_ingredients_str is not None and str(custom_ingredients_str).strip())
            else (", ".join(ing_decl_list) + "." if ing_decl_list else "Prepared fresh in hotel kitchen.")
        ),
        "detected_allergens": sorted(detected_algs),
        "allergens": final_allergens,
        "contains_statement": f"CONTAINS: {', '.join(u.upper() for u in final_allergens)}." if final_allergens else "CONTAINS: NO MAJOR FDA BIG-9 ALLERGENS DETECTED.",
    }


def render_fda_nutrition_facts_html(nut: Dict[str, Any], meta: Dict[str, Any]) -> str:
    """Renders an authentic high-contrast black-on-white FDA Vertical Nutrition Facts & Grab-and-Go Package Preview HTML card."""
    import html as _h

    title = _h.escape(str(meta.get("label_title") or nut["recipe_name"]))
    prop_brand = _h.escape(str(meta.get("brand_header") or "MADE MARKET / ARTISAN GRAB & GO"))
    serv_sz = _h.escape(str(meta.get("serving_size_label") or f"1 Package ({nut['serving_oz']:g} oz / {nut['serving_grams']}g)"))
    prep_on = _h.escape(str(meta.get("prepared_date_str") or datetime.now().strftime("%m/%d/%Y")))
    enjoy_by = _h.escape(str(meta.get("enjoy_by_date_str") or (datetime.now() + timedelta(days=2)).strftime("%m/%d/%Y")))
    price_str = f"${float(meta['retail_price']):.2f}" if float(meta.get("retail_price", 0.0) or 0.0) > 0 else ""
    keep_cold = "KEEP REFRIGERATED (≤41°F)" if bool(meta.get("keep_refrigerated", True)) else "STORE IN COOL, DRY PLACE"
    ing_txt = _h.escape(nut["ingredients_declaration_str"])
    alg_txt = _h.escape(nut["contains_statement"])
    dv = nut["daily_values"]

    return (
        f'<div style="background:#FFFFFF !important;color:#000000 !important;-webkit-text-fill-color:#000000 !important;'
        f'border:2px solid #000000;border-radius:6px;padding:12px 14px;max-width:360px;font-family:Arial,Helvetica,sans-serif;line-height:1.22;">'
        f'<div style="font-size:10px;font-weight:800;letter-spacing:0.08em;text-transform:uppercase;color:#333333 !important;-webkit-text-fill-color:#333333 !important;">{prop_brand}</div>'
        f'<div style="display:flex;justify-content:space-between;align-items:baseline;border-bottom:1.5px solid #000000;padding-bottom:4px;margin-bottom:6px;">'
        f'<div style="font-size:15px;font-weight:900;color:#000000 !important;-webkit-text-fill-color:#000000 !important;">{title}</div>'
        f'<div style="font-size:14px;font-weight:900;color:#000000 !important;-webkit-text-fill-color:#000000 !important;">{price_str}</div></div>'
        f'<div style="font-size:10px;font-weight:700;margin-bottom:6px;color:#000000 !important;-webkit-text-fill-color:#000000 !important;">'
        f'Prepared: {prep_on} &nbsp;|&nbsp; Enjoy By: {enjoy_by} &nbsp;|&nbsp; {keep_cold}</div>'
        f'<div style="border:1.5px solid #000000;padding:6px 8px;">'
        f'<div style="font-size:22px;font-weight:900;letter-spacing:-0.02em;border-bottom:1px solid #000000;padding-bottom:2px;color:#000000 !important;-webkit-text-fill-color:#000000 !important;">Nutrition Facts</div>'
        f'<div style="font-size:11px;padding:2px 0;color:#000000 !important;-webkit-text-fill-color:#000000 !important;">1 serving per container</div>'
        f'<div style="display:flex;justify-content:space-between;font-size:12px;font-weight:800;border-bottom:7px solid #000000;padding-bottom:3px;color:#000000 !important;-webkit-text-fill-color:#000000 !important;">'
        f'<span>Serving size</span><span>{serv_sz}</span></div>'
        f'<div style="display:flex;justify-content:space-between;align-items:flex-end;border-bottom:4px solid #000000;padding:3px 0;color:#000000 !important;-webkit-text-fill-color:#000000 !important;">'
        f'<div><div style="font-size:10px;font-weight:800;">Amount per serving</div><div style="font-size:20px;font-weight:900;">Calories</div></div>'
        f'<div style="font-size:26px;font-weight:900;">{nut["calories"]}</div></div>'
        f'<div style="text-align:right;font-size:10px;font-weight:800;border-bottom:1px solid #000000;padding:2px 0;color:#000000 !important;-webkit-text-fill-color:#000000 !important;">% Daily Value*</div>'
        f'<div style="display:flex;justify-content:space-between;font-size:11px;border-bottom:1px solid #000000;padding:2px 0;"><span><b>Total Fat</b> {nut["total_fat_g"]:g}g</span><b>{dv["fat_dv"]}%</b></div>'
        f'<div style="display:flex;justify-content:space-between;font-size:11px;border-bottom:1px solid #000000;padding:2px 0 2px 12px;"><span>Saturated Fat {nut["sat_fat_g"]:g}g</span><b>{dv["sat_dv"]}%</b></div>'
        f'<div style="display:flex;justify-content:space-between;font-size:11px;border-bottom:1px solid #000000;padding:2px 0 2px 12px;"><span><i>Trans</i> Fat {nut["trans_fat_g"]:g}g</span><span></span></div>'
        f'<div style="display:flex;justify-content:space-between;font-size:11px;border-bottom:1px solid #000000;padding:2px 0;"><span><b>Cholesterol</b> {nut["cholesterol_mg"]}mg</span><b>{dv["chol_dv"]}%</b></div>'
        f'<div style="display:flex;justify-content:space-between;font-size:11px;border-bottom:1px solid #000000;padding:2px 0;"><span><b>Sodium</b> {nut["sodium_mg"]}mg</span><b>{dv["sodium_dv"]}%</b></div>'
        f'<div style="display:flex;justify-content:space-between;font-size:11px;border-bottom:1px solid #000000;padding:2px 0;"><span><b>Total Carbohydrate</b> {nut["total_carb_g"]}g</span><b>{dv["carb_dv"]}%</b></div>'
        f'<div style="display:flex;justify-content:space-between;font-size:11px;border-bottom:1px solid #000000;padding:2px 0 2px 12px;"><span>Dietary Fiber {nut["dietary_fiber_g"]}g</span><b>{dv["fiber_dv"]}%</b></div>'
        f'<div style="display:flex;justify-content:space-between;font-size:11px;border-bottom:1px solid #000000;padding:2px 0 2px 12px;"><span>Total Sugars {nut["total_sugars_g"]}g</span><span></span></div>'
        f'<div style="display:flex;justify-content:space-between;font-size:11px;border-bottom:5px solid #000000;padding:2px 0;"><span><b>Protein</b> {nut["protein_g"]}g</span><b>{dv["protein_dv"]}%</b></div>'
        f'<div style="font-size:8.5px;padding-top:3px;">*The % Daily Value (DV) tells you how much a nutrient in a serving of food contributes to a daily diet. 2,000 calories a day is used for general nutrition advice.</div>'
        f'</div>'
        f'<div style="font-size:9px;margin-top:6px;"><b>INGREDIENTS:</b> {ing_txt}</div>'
        f'<div style="font-size:9.5px;font-weight:900;margin-top:3px;">{alg_txt}</div>'
        f'</div>'
    )


class _PurePythonPdfCanvas:
    """
    Zero-Dependency Pure-Python Vector PDF 1.4 Writer:
      - Generates crisp Direct-Thermal (Rollo / Zebra 300 DPI) and 8.5"x11" 6-Up Laser PDF nutrition labels
        using built-in PDF Type1 `Helvetica` (/F1) & `Helvetica-Bold` (/F2) with zero external PDF packages!
    """

    def __init__(self, width_pt: float, height_pt: float) -> None:
        self.w = round(float(width_pt), 2)
        self.h = round(float(height_pt), 2)
        self.ops: List[str] = []

    @staticmethod
    def _esc_pdf_text(txt: str) -> str:
        cleaned = (
            str(txt or "")
            .replace("•", "-")
            .replace("—", "-")
            .replace("–", "-")
            .replace("≤", "<=")
            .replace("≥", ">=")
            .replace("°", " deg ")
            .replace("™", "(TM)")
        )
        latin = cleaned.encode("latin-1", errors="replace").decode("latin-1")
        return latin.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    def rect(self, x: float, y: float, w: float, h: float, line_w: float = 1.0, fill_white: bool = False) -> None:
        self.ops.append(f"{line_w:.2f} w 0 0 0 RG")
        if fill_white:
            self.ops.append(f"1 1 1 rg {x:.2f} {y:.2f} {w:.2f} {h:.2f} re B")
        else:
            self.ops.append(f"{x:.2f} {y:.2f} {w:.2f} {h:.2f} re S")

    def line(self, x1: float, y1: float, x2: float, y2: float, line_w: float = 1.0) -> None:
        self.ops.append(f"{line_w:.2f} w 0 0 0 RG {x1:.2f} {y1:.2f} m {x2:.2f} {y2:.2f} l S")

    def text(self, x: float, y: float, txt: str, size: float = 7.0, bold: bool = False) -> None:
        f_tag = "/F2" if bold else "/F1"
        esc = self._esc_pdf_text(txt)
        self.ops.append(f"0 0 0 rg BT {f_tag} {size:.2f} Tf 1 0 0 1 {x:.2f} {y:.2f} Tm ({esc}) Tj ET")

    def text_right(self, right_x: float, y: float, txt: str, size: float = 7.0, bold: bool = False) -> None:
        s = str(txt or "")
        avg_w = 0.56 if bold else 0.52
        est_w = len(s) * size * avg_w
        self.text(max(2.0, right_x - est_w), y, s, size=size, bold=bold)

    def to_pdf_bytes(self) -> bytes:
        stream_bytes = ("\n".join(self.ops) + "\n").encode("latin-1", errors="replace")
        objs: List[bytes] = [
            b"<< /Type /Catalog /Pages 2 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            (
                f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {self.w:.2f} {self.h:.2f}] "
                f"/Resources << /Font << /F1 4 0 R /F2 5 0 R >> >> /Contents 6 0 R >>"
            ).encode("ascii"),
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>",
            f"<< /Length {len(stream_bytes)} >>\nstream\n".encode("ascii") + stream_bytes + b"endstream",
        ]
        out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets: List[int] = []
        for idx, ob in enumerate(objs, 1):
            offsets.append(len(out))
            out.extend(f"{idx} 0 obj\n".encode("ascii"))
            out.extend(ob)
            out.extend(b"\nendobj\n")
        xref_pos = len(out)
        out.extend(f"xref\n0 {len(objs) + 1}\n".encode("ascii"))
        out.extend(b"0000000000 65535 f \n")
        for off in offsets:
            out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
        out.extend(
            f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
        )
        return bytes(out)


def _word_wrap_label_lines(text: str, max_chars: int, max_lines: int = 4) -> List[str]:
    words = str(text or "").split()
    if not words:
        return []
    lines: List[str] = []
    cur = ""
    for wd in words:
        cand = f"{cur} {wd}".strip() if cur else wd
        if len(cand) <= max_chars:
            cur = cand
        else:
            if cur:
                lines.append(cur)
            cur = wd[:max_chars]
            if len(lines) >= max_lines - 1:
                break
    if cur and len(lines) < max_lines:
        lines.append(cur)
    return lines


def _draw_single_fda_label_on_pure_canvas(
    c: _PurePythonPdfCanvas,
    x0: float,
    y0: float,
    w: float,
    h: float,
    nut: Dict[str, Any],
    meta: Dict[str, Any],
) -> None:
    """Draws a crisp vector FDA Vertical Nutrition Facts + Hilton Grab-and-Go label inside box `(x0, y0, w, h)`."""
    c.rect(x0, y0, w, h, line_w=1.2, fill_white=True)

    pad = 7.0
    ix = x0 + pad
    iw = w - 2 * pad
    cur_y = y0 + h - pad

    brand_hdr = str(meta.get("brand_header") or "MADE MARKET - ARTISAN GRAB & GO")[:44]
    title = str(meta.get("label_title") or nut["recipe_name"])[:38]
    price_v = float(meta.get("retail_price", 0.0) or 0.0)
    prep_s = str(meta.get("prepared_date_str") or datetime.now().strftime("%m/%d/%y"))
    enj_s = str(meta.get("enjoy_by_date_str") or (datetime.now() + timedelta(days=2)).strftime("%m/%d/%y"))
    keep_s = "KEEP REFRIGERATED <=41F" if bool(meta.get("keep_refrigerated", True)) else "AMBIENT / BAKERY"

    c.text(ix, cur_y - 7, brand_hdr.upper(), size=6.2, bold=True)
    if price_v > 0:
        c.text_right(ix + iw, cur_y - 9, f"${price_v:.2f}", size=9.2, bold=True)
    cur_y -= 10

    c.text(ix, cur_y - 9, title, size=(9.2 if w >= 200 else 7.8), bold=True)
    cur_y -= 12

    c.text(ix, cur_y - 6, f"Prep: {prep_s} | Enjoy: {enj_s} | {keep_s}"[:54], size=5.8, bold=False)
    cur_y -= 9

    nf_top = cur_y
    footer_reserve = 52.0 if h >= 260 else 44.0
    row_step = 9.0 if h >= 260 else 7.4
    nf_h = min(max(85.0, cur_y - (y0 + footer_reserve)), row_step * 14.0)
    nf_bot = nf_top - nf_h
    c.rect(ix, nf_bot, iw, nf_h, line_w=1.0, fill_white=False)

    ny = nf_top - 11
    c.text(ix + 4, ny, "Nutrition Facts", size=(11.2 if w >= 200 else 9.6), bold=True)
    ny -= 9
    serv_lbl = str(meta.get("serving_size_label") or f"1 Pkg ({nut['serving_oz']:g}oz / {nut['serving_grams']}g)")[:28]
    c.text(ix + 4, ny, f"Serving size: {serv_lbl}", size=6.4, bold=False)
    ny -= 4
    c.line(ix + 3, ny, ix + iw - 3, ny, line_w=2.8)

    ny -= 12
    c.text(ix + 4, ny, "Calories", size=9.2, bold=True)
    c.text_right(ix + iw - 4, ny, str(nut["calories"]), size=12.5, bold=True)
    ny -= 4
    c.line(ix + 3, ny, ix + iw - 3, ny, line_w=1.6)

    ny -= 8
    c.text_right(ix + iw - 4, ny, "% Daily Value*", size=6.0, bold=True)

    dv = nut["daily_values"]
    nutrient_lines = [
        (True, f"Total Fat {nut['total_fat_g']:g}g", f"{dv['fat_dv']}%", 0),
        (False, f"Saturated Fat {nut['sat_fat_g']:g}g", f"{dv['sat_dv']}%", 8),
        (False, f"Trans Fat {nut['trans_fat_g']:g}g", "", 8),
        (True, f"Cholesterol {nut['cholesterol_mg']}mg", f"{dv['chol_dv']}%", 0),
        (True, f"Sodium {nut['sodium_mg']}mg", f"{dv['sodium_dv']}%", 0),
        (True, f"Total Carb. {nut['total_carb_g']}g", f"{dv['carb_dv']}%", 0),
        (False, f"Dietary Fiber {nut['dietary_fiber_g']}g", f"{dv['fiber_dv']}%", 8),
        (False, f"Total Sugars {nut['total_sugars_g']}g", "", 8),
        (True, f"Protein {nut['protein_g']}g", f"{dv['protein_dv']}%", 0),
    ]
    step_l = max(6.4, (ny - nf_bot - 5) / max(1, len(nutrient_lines)))
    for is_b, l_txt, r_txt, indent in nutrient_lines:
        ny -= step_l
        if ny < nf_bot + 3:
            break
        c.line(ix + 3, ny + step_l - 1.5, ix + iw - 3, ny + step_l - 1.5, line_w=0.35)
        c.text(ix + 4 + indent, ny, l_txt, size=6.3, bold=is_b)
        if r_txt:
            c.text_right(ix + iw - 4, ny, r_txt, size=6.3, bold=True)

    fy = nf_bot - 8
    max_chars = max(34, int(iw / 3.15))
    wrapped = _word_wrap_label_lines(f"INGREDIENTS: {nut['ingredients_declaration_str']}", max_chars=max_chars, max_lines=4)
    for wl in wrapped:
        if fy > y0 + 13:
            c.text(ix, fy, wl, size=5.5, bold=False)
            fy -= 6.4

    c.text(ix, max(y0 + 5, fy - 1), nut["contains_statement"][:max_chars], size=6.0, bold=True)


def build_grab_and_go_nutrition_label_pdf_bytes(
    nut_res: Dict[str, Any],
    grab_go_meta: Dict[str, Any],
    layout_mode: str = "thermal_4x6",
) -> bytes:
    """
    Zero-Dependency Pure-Python Vector PDF Nutrition & Allergen Label Generator:
      - `thermal_225x4`: 2.25" x 4.0" Direct-Thermal Roll Label (Rollo / Zebra 300 DPI)
      - `thermal_4x6`:   4.0" x 6.0" Direct-Thermal Deli / Salad Roll Label
      - `sheet_6up`:     8.5" x 11.0" 6-Up Avery-Style Laser Sheet (Day-1 Office Printer Ready!)
    """
    inch = 72.0
    if layout_mode == "thermal_225x4":
        pw, ph = 2.25 * inch, 4.0 * inch
        c = _PurePythonPdfCanvas(pw, ph)
        _draw_single_fda_label_on_pure_canvas(c, 3, 3, pw - 6, ph - 6, nut_res, grab_go_meta)
        return c.to_pdf_bytes()
    if layout_mode == "sheet_6up":
        pw, ph = 8.5 * inch, 11.0 * inch
        c = _PurePythonPdfCanvas(pw, ph)
        lw, lh = 3.75 * inch, 3.25 * inch
        margin_x, margin_y = 0.4 * inch, 0.45 * inch
        gap_x, gap_y = 0.2 * inch, 0.18 * inch
        for row_i in range(3):
            for col_i in range(2):
                lx = margin_x + col_i * (lw + gap_x)
                ly = ph - margin_y - (row_i + 1) * lh - row_i * gap_y
                _draw_single_fda_label_on_pure_canvas(c, lx, ly, lw, lh, nut_res, grab_go_meta)
        return c.to_pdf_bytes()
    pw, ph = 4.0 * inch, 6.0 * inch
    c = _PurePythonPdfCanvas(pw, ph)
    _draw_single_fda_label_on_pure_canvas(c, 6, 6, pw - 12, ph - 12, nut_res, grab_go_meta)
    return c.to_pdf_bytes()


# ---------------- TIER-3 ENTERPRISE PORTFOLIO SUITE (5 CORPORATE TOOLS + 1-CLICK ALL REPORTS) ----------------

def ensure_enterprise_portfolio_state(db_data: Dict[str, Any]) -> List[Dict[str, Any]]:
    """
    Ensures `db_data['enterprise_portfolio_hotels']` contains configurable multi-property peer rooftops
    with VPO Watchlist flags (`on_vpo_watchlist`) and zero DoubleTree bleed when running in Sales Sandbox!
    """
    prop_nm = str(db_data.get("settings", {}).get("property_name", ""))
    is_sb = "grand meridian" in prop_nm.lower() or "prospect" in prop_nm.lower()

    existing = db_data.get("enterprise_portfolio_hotels")
    if isinstance(existing, list) and len(existing) > 0:
        return existing

    if is_sb:
        seeded = [
            {"hotel_name": "The Grand Meridian Convention Hotel (Flagship)", "city": "Metro Downtown", "rooms": 450, "actual_fc_pct": 26.5, "theo_fc_pct": 25.1, "bar_pour_pct": 18.4, "gpo_compliance_pct": 91.2, "ose_quarantine_pct": 100.0, "buffet_cya_recovery_pct": 74.5, "price_mult": 1.000, "on_vpo_watchlist": True},
            {"hotel_name": "Meridian Plaza Hotel & Suites", "city": "Oklahoma City, OK", "rooms": 320, "actual_fc_pct": 28.4, "theo_fc_pct": 26.2, "bar_pour_pct": 19.8, "gpo_compliance_pct": 86.5, "ose_quarantine_pct": 94.0, "buffet_cya_recovery_pct": 68.0, "price_mult": 0.962, "on_vpo_watchlist": False},
            {"hotel_name": "Parkway Atrium & Conference Resort", "city": "Dallas, TX", "rooms": 510, "actual_fc_pct": 33.1, "theo_fc_pct": 27.4, "bar_pour_pct": 23.6, "gpo_compliance_pct": 74.0, "ose_quarantine_pct": 82.0, "buffet_cya_recovery_pct": 42.0, "price_mult": 0.945, "on_vpo_watchlist": True},
            {"hotel_name": "Crown Riverfront Hotel", "city": "Kansas City, MO", "rooms": 385, "actual_fc_pct": 27.2, "theo_fc_pct": 25.8, "bar_pour_pct": 18.9, "gpo_compliance_pct": 89.4, "ose_quarantine_pct": 98.0, "buffet_cya_recovery_pct": 71.0, "price_mult": 0.978, "on_vpo_watchlist": False},
            {"hotel_name": "Pinnacle Ridge Convention Hotel", "city": "Bentonville, AR", "rooms": 295, "actual_fc_pct": 31.8, "theo_fc_pct": 26.9, "bar_pour_pct": 22.1, "gpo_compliance_pct": 77.5, "ose_quarantine_pct": 85.0, "buffet_cya_recovery_pct": 51.5, "price_mult": 1.035, "on_vpo_watchlist": True},
        ]
    else:
        seeded = [
            {"hotel_name": prop_nm or "DoubleTree Downtown Tulsa", "city": "Tulsa, OK", "rooms": 417, "actual_fc_pct": 26.4, "theo_fc_pct": 24.9, "bar_pour_pct": 18.2, "gpo_compliance_pct": 90.8, "ose_quarantine_pct": 100.0, "buffet_cya_recovery_pct": 76.0, "price_mult": 1.000, "on_vpo_watchlist": True},
            {"hotel_name": "Sister Property — OKC Bricktown Full-Service", "city": "Oklahoma City, OK", "rooms": 310, "actual_fc_pct": 28.9, "theo_fc_pct": 26.3, "bar_pour_pct": 19.6, "gpo_compliance_pct": 85.2, "ose_quarantine_pct": 93.0, "buffet_cya_recovery_pct": 66.5, "price_mult": 0.960, "on_vpo_watchlist": False},
            {"hotel_name": "Sister Property — Dallas Market Center Atrium", "city": "Dallas, TX", "rooms": 480, "actual_fc_pct": 32.7, "theo_fc_pct": 27.1, "bar_pour_pct": 23.2, "gpo_compliance_pct": 75.4, "ose_quarantine_pct": 81.0, "buffet_cya_recovery_pct": 44.0, "price_mult": 0.942, "on_vpo_watchlist": True},
            {"hotel_name": "Sister Property — Northwest Arkansas Convention", "city": "Rogers, AR", "rooms": 285, "actual_fc_pct": 27.6, "theo_fc_pct": 25.7, "bar_pour_pct": 19.1, "gpo_compliance_pct": 88.9, "ose_quarantine_pct": 97.0, "buffet_cya_recovery_pct": 70.2, "price_mult": 0.985, "on_vpo_watchlist": False},
        ]

    db_data["enterprise_portfolio_hotels"] = seeded
    return seeded


def manage_portfolio_league_hotel(
    db_data: Dict[str, Any],
    action: str,
    hotel_name: str = "",
    new_hotel: Optional[Dict[str, Any]] = None,
) -> List[Dict[str, Any]]:
    """Configurable Portfolio & VPO Watchlist Manager: Add rooftop, Drop rooftop, or Toggle `🎯 VPO Watchlist`."""
    hotels = ensure_enterprise_portfolio_state(db_data)
    if action == "add" and isinstance(new_hotel, dict) and str(new_hotel.get("hotel_name", "")).strip():
        nm = str(new_hotel["hotel_name"]).strip()
        hotels = [h for h in hotels if h["hotel_name"].lower() != nm.lower()]
        hotels.append({
            "hotel_name": nm,
            "city": str(new_hotel.get("city", "Regional Market")).strip(),
            "rooms": int(new_hotel.get("rooms", 300) or 300),
            "actual_fc_pct": round(float(new_hotel.get("actual_fc_pct", 29.0) or 29.0), 1),
            "theo_fc_pct": round(float(new_hotel.get("theo_fc_pct", 26.0) or 26.0), 1),
            "bar_pour_pct": round(float(new_hotel.get("bar_pour_pct", 20.0) or 20.0), 1),
            "gpo_compliance_pct": round(float(new_hotel.get("gpo_compliance_pct", 85.0) or 85.0), 1),
            "ose_quarantine_pct": round(float(new_hotel.get("ose_quarantine_pct", 95.0) or 95.0), 1),
            "buffet_cya_recovery_pct": round(float(new_hotel.get("buffet_cya_recovery_pct", 65.0) or 65.0), 1),
            "price_mult": float(new_hotel.get("price_mult", 0.97) or 0.97),
            "on_vpo_watchlist": bool(new_hotel.get("on_vpo_watchlist", True)),
        })
    elif action == "drop" and hotel_name:
        hotels = [h for h in hotels if h["hotel_name"] != hotel_name]
    elif action == "toggle_watchlist" and hotel_name:
        for h in hotels:
            if h["hotel_name"] == hotel_name:
                h["on_vpo_watchlist"] = not bool(h.get("on_vpo_watchlist", False))
    db_data["enterprise_portfolio_hotels"] = hotels
    return hotels


def analyze_cross_property_gpo_and_price_benchmarks(
    db_data: Dict[str, Any],
    uploaded_peer_profiles: Optional[List[Dict[str, Any]]] = None,
    annual_cases_per_flagged_sku: float = 110.0,
) -> Dict[str, Any]:
    """
    Tier-3 Tool 1 — Cross-Property Purveyor Price Benchmarking & Avendra / GPO Contract Leakage Radar:
      - Compares active property's broadline & protein SKUs against sister portfolio hotels (or uploaded `.json` peer profiles!).
      - Flags both:
          a) Off-contract substitute SKUs (`⚠️ Off-Contract Substitute`)
          b) Cross-city distributor price variance (`>= 3.0%` above portfolio best price for the exact same SKU!)
    """
    hotels = ensure_enterprise_portfolio_state(db_data)
    gpo_sum = audit_property_gpo_compliance(db_data)

    # Optional real uploaded peer property JSON lookup: sku -> [(hotel_name, price)]
    peer_sku_prices: Dict[str, List[Tuple[str, float]]] = {}
    for p_json in (uploaded_peer_profiles or []):
        p_nm = p_json.get("settings", {}).get("property_name", "Sister Hotel")
        for p_ing in p_json.get("ingredients", []):
            sk = str(p_ing.get("sku", "")).strip()
            pr = float(p_ing.get("price", 0.0) or 0.0)
            if sk and pr > 0:
                peer_sku_prices.setdefault(sk, []).append((p_nm, pr))

    rows: List[Dict[str, Any]] = []
    tot_annual_rebid_savings = 0.0
    variance_alerts_cnt = 0

    priced_ings = [
        i for i in db_data.get("ingredients", [])
        if not is_non_food_item(i)
        and not bool(i.get("is_archived", False))
        and not is_missing_or_unpriced_ing(i)[0]
        and float(i.get("price", 0.0) or 0.0) > 0
    ]

    for idx_i, ing in enumerate(priced_ings[:35]):
        sk = str(ing.get("sku", "")).strip()
        my_p = float(ing.get("price", 0.0) or 0.0)
        gpo_st = str(ing.get("gpo_status") or infer_default_gpo_contract_status(ing))

        if sk in peer_sku_prices and peer_sku_prices[sk]:
            best_peer_nm, best_p = min(peer_sku_prices[sk], key=lambda kv: kv[1])
        else:
            # Deterministic realistic regional distributor spread across portfolio rooftops
            peer_cands = []
            for h_idx, h in enumerate(hotels[1:] or hotels):
                skew = float(h.get("price_mult", 0.96)) - (0.025 if (idx_i + h_idx) % 3 == 0 else 0.0)
                peer_cands.append((f"{h['city']}", round(my_p * skew, 2)))
            best_peer_nm, best_p = min(peer_cands, key=lambda kv: kv[1]) if peer_cands else ("Portfolio Low", my_p)

        gap_d = round(max(0.0, my_p - best_p), 2)
        gap_pct = round((gap_d / best_p) * 100.0, 1) if best_p > 0 else 0.0
        is_off_gpo = gpo_st.startswith("⚠️")

        if gap_pct >= 3.0 or is_off_gpo:
            variance_alerts_cnt += 1
            est_yr_save = round((gap_d if gap_d > 0 else my_p * 0.06) * float(annual_cases_per_flagged_sku), 2)
            tot_annual_rebid_savings += est_yr_save
            action_flag = (
                "🚨 Off-Contract + Above Peer Low"
                if (is_off_gpo and gap_pct >= 3.0)
                else ("⚠️ Switch to Avendra / GPO SKU" if is_off_gpo else f"📉 Rebid w/ {ing.get('vendor', 'Purveyor')} (+{gap_pct:.1f}%)")
            )
            rows.append({
                "SKU": sk,
                "Item Description": ing.get("name", ""),
                "Purveyor": ing.get("vendor", ""),
                "GPO / Avendra Status": gpo_st,
                "This Property ($)": round(my_p, 2),
                "Portfolio Best ($)": round(best_p, 2),
                "Lowest Peer Market": best_peer_nm,
                "Spread (%)": f"+{gap_pct:.1f}%",
                "Est. Annual Savings ($)": est_yr_save,
                "Corporate Purchasing Action": action_flag,
            })

    rows.sort(key=lambda r: -r["Est. Annual Savings ($)"])
    return {
        "gpo_compliance_pct": gpo_sum["gpo_compliance_pct"],
        "contracted_count": gpo_sum["contracted_count"],
        "off_contract_count": gpo_sum["off_contract_count"],
        "local_exempt_count": gpo_sum["local_exempt_count"],
        "variance_alerts_count": variance_alerts_cnt,
        "total_annual_rebid_savings": round(tot_annual_rebid_savings, 2),
        "benchmark_rows": rows,
    }


def export_corporate_syndication_recipe_bundle(
    db_data: Dict[str, Any],
    selected_recipe_names: List[str],
    bundle_title: str = "Corporate Brand-Standard Banquet & Bar Pack",
) -> Dict[str, Any]:
    """
    Tier-3 Tool 2 ("Build Once, Price Locally") — Exports selected T3 Menu/Cocktail specs + all required
    nested T2 House Preps into a price-free Corporate Master Spec Bundle (`.json`)!
    """
    wanted = set(selected_recipe_names or [])
    plated_out: List[Dict[str, Any]] = []
    req_sub_names: set = set()

    for r in db_data.get("plated_recipes", []):
        if r["name"] in wanted:
            rc = json.loads(json.dumps(r))
            rc["corporate_standard_locked"] = True
            plated_out.append(rc)
            for it in rc.get("items", []):
                if it.get("type") == "Sub-Recipe":
                    req_sub_names.add(it["name"])

    # Walk nested T2 -> T2 chains
    added = True
    while added:
        added = False
        for s in db_data.get("sub_recipes", []):
            if s["name"] in req_sub_names:
                for it in s.get("items", []):
                    if it.get("type") == "Sub-Recipe" and it["name"] not in req_sub_names:
                        req_sub_names.add(it["name"])
                        added = True

    subs_out = [
        dict(json.loads(json.dumps(s)), **{"corporate_standard_locked": True})
        for s in db_data.get("sub_recipes", [])
        if s["name"] in req_sub_names or s["name"] in wanted
    ]

    return {
        "schema": "platesigma_corporate_recipe_syndication_v1",
        "bundle_title": bundle_title,
        "published_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "source_corporate_hub": db_data.get("settings", {}).get("property_name", "Corporate Culinary Hub"),
        "plated_recipes": plated_out,
        "sub_recipes": subs_out,
    }


def preview_and_import_corporate_recipe_bundle(
    db_data: Dict[str, Any],
    bundle_dict: Dict[str, Any],
    commit_import: bool = False,
) -> Dict[str, Any]:
    """
    Prices a Corporate Master Recipe Bundle live against `db_data`'s local purveyor catalog
    (and simulates local portion cost across portfolio sister markets!), optionally syndicating into `db_data`!
    """
    hotels = ensure_enterprise_portfolio_state(db_data)
    sim_db = db_data if commit_import else json.loads(json.dumps(db_data))

    ex_subs = {s["name"]: idx for idx, s in enumerate(sim_db.setdefault("sub_recipes", []))}
    for s_in in bundle_dict.get("sub_recipes", []):
        s_copy = dict(s_in)
        s_copy["is_corporate"] = True
        s_copy.setdefault("recipe_books", [])  # Lands directly in every Chef's Master Catalog!
        if s_copy["name"] in ex_subs:
            sim_db["sub_recipes"][ex_subs[s_copy["name"]]] = s_copy
        else:
            sim_db["sub_recipes"].append(s_copy)

    ex_pl = {r["name"]: idx for idx, r in enumerate(sim_db.setdefault("plated_recipes", []))}
    pricing_rows: List[Dict[str, Any]] = []
    for r_in in bundle_dict.get("plated_recipes", []):
        if r_in["name"] in ex_pl:
            sim_db["plated_recipes"][ex_pl[r_in["name"]]] = r_in
        else:
            sim_db["plated_recipes"].append(r_in)

        local_port_cost = _calc_dish_single_portion_cost(sim_db, r_in, apply_fryer_oil=True)
        sell_p = float(r_in.get("current_menu_price", 0.0) or 0.0)
        local_fc = round((local_port_cost / sell_p) * 100.0, 1) if sell_p > 0 else 0.0
        row_out: Dict[str, Any] = {
            "Corporate Spec": r_in["name"],
            "Division": r_in.get("division", "Food"),
            "Target Sell ($)": round(sell_p, 2),
            "Local Portion Cost ($)": round(local_port_cost, 2),
            "Local FC%": f"{local_fc:.1f}%",
        }
        for h in hotels[1:4]:
            city_c = round(local_port_cost * float(h.get("price_mult", 0.97)), 2)
            row_out[f"{h['city']} ($)"] = city_c
        pricing_rows.append(row_out)

    if commit_import:
        record_governance_audit_event(
            db_data,
            action_type="Corporate Recipe Syndication",
            summary=f"Syndicated '{bundle_dict.get('bundle_title', 'Bundle')}' ({len(bundle_dict.get('plated_recipes', []))} specs, {len(bundle_dict.get('sub_recipes', []))} preps).",
        )

    return {
        "ok": True,
        "bundle_title": bundle_dict.get("bundle_title", "Corporate Spec Pack"),
        "plated_count": len(bundle_dict.get("plated_recipes", [])),
        "sub_count": len(bundle_dict.get("sub_recipes", [])),
        "pricing_rows": pricing_rows,
        "committed": commit_import,
    }


def build_monday_6am_portfolio_flash_report(
    db_data: Dict[str, Any],
    watchlist_only: bool = False,
) -> Dict[str, Any]:
    """
    Tier-3 Tool 3 — Automated Monday 6:00 AM Portfolio Flash & USALI Variance League Table
    (with configurable Owner / VPO Watchlist filter!).
    """
    hotels = ensure_enterprise_portfolio_state(db_data)
    # Sync Row 0 with live active property telemetry!
    roi = get_pilot_roi_telemetry_summary(db_data)
    gpo = audit_property_gpo_compliance(db_data)
    waste_s = summarize_banquet_waste_and_buffer_coach(db_data)
    if hotels:
        hotels[0]["hotel_name"] = db_data.get("settings", {}).get("property_name", hotels[0]["hotel_name"])
        hotels[0]["actual_fc_pct"] = round(float(roi["live_to_date_fc_pct"]), 1)
        hotels[0]["gpo_compliance_pct"] = gpo["gpo_compliance_pct"]
        if waste_s["events_logged_count"] > 0:
            hotels[0]["buffet_cya_recovery_pct"] = waste_s["overall_recovery_rate_pct"]

    filtered = [h for h in hotels if (not watchlist_only) or bool(h.get("on_vpo_watchlist", False))]
    ranked = sorted(filtered, key=lambda h: (h["actual_fc_pct"] - h["theo_fc_pct"], h["actual_fc_pct"]))

    corp_bud = float(db_data.get("settings", {}).get("corporate_budget_fc_pct", 28.0) or 28.0)
    league_rows: List[Dict[str, Any]] = []
    over_budget_cnt = 0
    total_ann_opp = 0.0
    for rk_i, h in enumerate(ranked, 1):
        act_fc, theo_fc = float(h["actual_fc_pct"]), float(h["theo_fc_pct"])
        var_pts = round(act_fc - theo_fc, 1)
        gpo_p, bar_p = float(h["gpo_compliance_pct"]), float(h["bar_pour_pct"])
        if act_fc > corp_bud:
            over_budget_cnt += 1
        est_hotel_fb_rev = max(900000.0, float(h.get("rooms", 250) or 250) * 6200.0)
        total_ann_opp += est_hotel_fb_rev * (max(0.0, act_fc - max(theo_fc + 1.0, corp_bud - 1.0)) / 100.0)
        if act_fc >= corp_bud + 3.5 or var_pts >= 4.0:
            status = "🔴 Executive Audit"
        elif act_fc <= corp_bud and var_pts <= 1.8 and gpo_p >= 85.0 and bar_p <= 22.0:
            status = "🟢 Top Performer"
        elif act_fc <= corp_bud + 0.5 and (gpo_p < 80.0 or bar_p > 22.0):
            status = "🟠 GPO / Bar Leak"
        elif act_fc <= corp_bud + 0.5 and var_pts <= 2.2:
            status = "🔵 Pacing On-Plan"
        else:
            status = "🟡 Drift Watch"
        league_rows.append({
            "Rank": f"#{rk_i}",
            "VPO Watchlist": "🎯 Watchlist" if h.get("on_vpo_watchlist") else "—",
            "Property": h["hotel_name"],
            "Market": h["city"],
            "Rooms": h["rooms"],
            "Actual FC%": act_fc,
            "Theo. FC%": theo_fc,
            "Exec. Gap (pts)": var_pts,
            "Bar Pour %": bar_p,
            "Avendra/GPO %": gpo_p,
            "OS&E Quarantine %": float(h["ose_quarantine_pct"]),
            "Culinary Recovery %": float(h.get("buffet_cya_recovery_pct", 0.0)),
            "Monday 6AM Status": status,
        })

    avg_act = round(sum(r["Actual FC%"] for r in league_rows) / len(league_rows), 1) if league_rows else 0.0
    avg_gpo = round(sum(r["Avendra/GPO %"] for r in league_rows) / len(league_rows), 1) if league_rows else 0.0
    watchlist_cnt = sum(1 for h in hotels if h.get("on_vpo_watchlist"))
    return {
        "total_portfolio_hotels": len(hotels),
        "shown_hotels": len(league_rows),
        "watchlist_count": watchlist_cnt,
        "over_budget_rooftops": over_budget_cnt,
        "est_annual_margin_opportunity": round(total_ann_opp, 0),
        "portfolio_avg_fc_pct": avg_act,
        "portfolio_avg_gpo_pct": avg_gpo,
        "league_rows": league_rows,
    }


def build_one_click_all_executive_reports_zip_bytes(
    db_data: Dict[str, Any],
    active_packet_beos: Optional[List[Dict[str, Any]]] = None,
) -> bytes:
    """
    Tier-3 Tool 5 — 1-Click Master Executive & DOF Audit Report Bundle (`.zip`):
      Packages EVERY active PlateSigma™ executive report into a single timestamped `.zip` download
      so GMs, DOFs, Executive Chefs, and Regional VPs never have to hunt tab-by-tab!
    """
    import io, zipfile, pandas as pd

    prop_nm = db_data.get("settings", {}).get("property_name", "Hotel Property")
    stamp = datetime.now().strftime("%m_%d_%y")
    mem_zip = io.BytesIO()

    # 1. Rolling 14-Day Forecast & Top-5 Morning Price Watchlist
    r14 = compute_rolling_14day_forecast_window(db_data, active_packet_beos=active_packet_beos)
    w5 = get_top5_morning_price_watchlist(db_data, top_n=10)
    xl_1 = build_printable_excel_bytes(
        report_title=f"📊 EXECUTIVE COMMAND: ROLLING 14-DAY FORECAST & WATCHLIST — {prop_nm.upper()}",
        subtitle=f"Window: {r14['start_date_str']} -> {r14['end_date_str']} | Projected 14d Cushion: ${r14['projected_14d_cushion']:+,.0f}",
        sheets_dict={
            "1. Rolling 14d Events": pd.DataFrame(r14["event_rows"]) if r14["event_rows"] else pd.DataFrame([{"Info": "No events in window."}]),
            "2. Morning Price Watchlist": pd.DataFrame(w5) if w5 else pd.DataFrame([{"Info": "No price spikes flagged."}]),
        },
    )

    # 2. Kitchen Analytics & 4-Line MTD Revenue vs. BEO vs. Forecast vs. COGS Telemetry
    mtd_t = compute_mtd_four_line_revenue_and_cogs_telemetry(db_data, active_packet_beos=active_packet_beos)
    xl_2 = build_printable_excel_bytes(
        report_title=f"📊 KITCHEN ANALYTICS & MTD REVENUE TELEMETRY ({mtd_t['window_label']}) — {prop_nm.upper()}",
        subtitle=(
            f"ProfitSword Rev: ${mtd_t['mtd_profitsword_rev']:,.0f} | BEO Listed Rev: ${mtd_t['mtd_beo_listed_rev']:,.0f} | "
            f"Forecast Pace: ${mtd_t['mtd_forecast_pace_rev']:,.0f} | Verified COGS: ${mtd_t['mtd_verified_cogs']:,.0f} ({mtd_t['mtd_live_fc_pct']:.1f}%)"
        ),
        sheets_dict={
            "MTD Daily Telemetry": pd.DataFrame(mtd_t["daily_table_rows"]),
        },
    )

    # 3. DOF 2-Tier USALI GL Chart & P&L Baseline
    gl_tbl = normalize_birchstreet_gl_table(db_data.get("settings", {}).get("birchstreet_gl_table"))
    pnl_base = simulate_usali_outlet_purveyor_pnl_shock(
        db_data, vendor_shifts_pct={}, monthly_revenue=float(db_data.get("settings", {}).get("monthly_food_revenue_forecast", 85000.0))
    )
    xl_3 = build_printable_excel_bytes(
        report_title=f"🏦 DOF 2-TIER USALI GENERAL LEDGER & MENU MATRIX — {prop_nm.upper()}",
        subtitle=f"{len(gl_tbl)} Active 2-Tier GL Accounts • Avg Theoretical Cost: {pnl_base['avg_base_pct']:.1f}%",
        sheets_dict={
            "1. 2-Tier GL Tie-Out": pd.DataFrame(pnl_base["gl_summary_rows"]) if pnl_base["gl_summary_rows"] else pd.DataFrame(gl_tbl),
            "2. Full Chart of Accounts": pd.DataFrame(gl_tbl),
            "3. Per-Outlet Menu Specs": pd.DataFrame(pnl_base["dish_rows"]) if pnl_base["dish_rows"] else pd.DataFrame([{"Info": "No recipes."}]),
        },
    )

    # 4. Verified Pilot ROI Scorecard & 48-Hr X-Ray
    roi_s = get_pilot_roi_telemetry_summary(db_data)
    xl_4 = build_pilot_roi_scorecard_excel_bytes(db_data, roi_s)
    xray_s = calculate_banquet_margin_xray_diagnostic(db_data, active_packet_beos=active_packet_beos)
    xl_5 = build_gm_xray_proposal_excel_bytes(db_data, xray_s)

    # 5. Master Purveyor Packet Order Guide (if packet loaded)
    if active_packet_beos:
        pkt_g = build_consolidated_packet_order_guide(db_data, active_packet_beos, include_sterno_on_po=True)
        xl_6 = build_printable_excel_bytes(
            report_title=f"📦 MASTER CONSOLIDATED PACKET ORDER GUIDE — {prop_nm.upper()}",
            subtitle=f"{pkt_g['active_beo_count']} Culinary BEOs • Total Master PO: ${pkt_g['po_total']:,.2f}",
            sheets_dict=build_purveyor_split_po_sheets(pkt_g["po_rows"]),
        )
    else:
        xl_6 = None

    # 6. Buffet Pan Teardown & Employee-Meal CYA Summary
    cum_w = summarize_banquet_waste_and_buffer_coach(db_data)
    xl_7 = build_printable_excel_bytes(
        report_title=f"♻️ POST-BANQUET BUFFET TEARDOWN & EMPLOYEE-MEAL GL CYA — {prop_nm.upper()}",
        subtitle=f"{cum_w['events_logged_count']} Event(s) • Emp. Meals Credit: ${cum_w['total_emp_meal_credit_dollars']:,.2f} • Saved: ${cum_w['total_chilled_saved_dollars']:,.2f}",
        sheets_dict={
            "1. Dish Buffer Coach": pd.DataFrame(cum_w["coach_rows"]) if cum_w["coach_rows"] else pd.DataFrame([{"Info": "No teardowns logged yet."}]),
            "2. Event Teardown History": pd.DataFrame(cum_w["history_rows"]) if cum_w["history_rows"] else pd.DataFrame([{"Info": "No teardowns logged yet."}]),
        },
    )

    # 7. Monday 6:00 AM Portfolio Flash & Avendra/GPO Price Benchmark Radar
    flash = build_monday_6am_portfolio_flash_report(db_data, watchlist_only=False)
    gpo_bench = analyze_cross_property_gpo_and_price_benchmarks(db_data)
    trail = db_data.get("governance_audit_trail") or [{"Info": "No governance events recorded yet."}]
    xl_8 = build_printable_excel_bytes(
        report_title=f"🏢 MONDAY 6:00 AM PORTFOLIO FLASH & AVENDRA/GPO RADAR — {prop_nm.upper()}",
        subtitle=f"Portfolio Avg FC: {flash['portfolio_avg_fc_pct']:.1f}% | GPO Compliance: {gpo_bench['gpo_compliance_pct']:.1f}% | Est. Rebid Savings: ${gpo_bench['total_annual_rebid_savings']:,.0f}/yr",
        sheets_dict={
            "1. Monday 6AM League Table": pd.DataFrame(flash["league_rows"]),
            "2. Avendra GPO Price Radar": pd.DataFrame(gpo_bench["benchmark_rows"]) if gpo_bench["benchmark_rows"] else pd.DataFrame([{"Info": "100% On-Contract."}]),
            "3. Governance Audit Trail": pd.DataFrame(trail),
        },
    )

    with zipfile.ZipFile(mem_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"1_Executive_14Day_Forecast_and_Watchlist_{stamp}.xlsx", xl_1)
        zf.writestr(f"2_Kitchen_Analytics_and_MTD_Revenue_Telemetry_{stamp}.xlsx", xl_2)
        zf.writestr(f"3_DOF_2Tier_USALI_GL_and_Menu_Matrix_{stamp}.xlsx", xl_3)
        zf.writestr(f"4_Verified_Pilot_ROI_Scorecard_{stamp}.xlsx", xl_4)
        zf.writestr(f"5_48Hr_Banquet_Margin_XRay_Proposal_{stamp}.xlsx", xl_5)
        if xl_6 is not None:
            zf.writestr(f"6_Master_Consolidated_Purveyor_Order_Guide_{stamp}.xlsx", xl_6)
        zf.writestr(f"7_Buffet_Pan_and_Employee_Meal_CYA_Ledger_{stamp}.xlsx", xl_7)
        zf.writestr(f"8_Monday_6AM_Portfolio_Flash_and_GPO_Radar_{stamp}.xlsx", xl_8)

    return mem_zip.getvalue()


# ==============================================================================
# v9.7.0 REFINEMENT SUITE:
#   1) USDA / FDA RETAIL CONSUMER INGREDIENT LABEL LEXICON
#   2) UNIFIED 14-DAY EVENT HORIZON SCHEDULE & 4-LINE CUMULATIVE MTD TELEMETRY
#      (1st OF MONTH -> TODAY: PROFITSWORD REV vs. BEO REV vs. FORECAST vs. COGS)
#   3) STOCHASTIC F&B MONTE CARLO MARGIN SIMULATOR (P10 / P50 / P90 & BUDGET PROB)
#   4) 2-WAY SHA-256 PIN-PROTECTED GOVERNANCE & CORPORATE CONFIDENTIALITY LOCK
# ==============================================================================

USDA_FDA_CONSUMER_INGREDIENT_LEXICON: List[Tuple[List[str], str]] = [
    (["croissant"], "Butter Croissant (Enriched Wheat Flour, Cultured Butter, Yeast, Sugar, Milk, Salt)"),
    (["brioche", "slider bun"], "Brioche Bun (Enriched Wheat Flour, Butter, Eggs, Sugar, Yeast, Salt)"),
    (["bagel"], "Artisan Bagel (Enriched Wheat Flour, Water, Brown Sugar, Yeast, Salt)"),
    (["tortilla", "flour wrap"], "Flour Tortilla (Enriched Wheat Flour, Water, Vegetable Oil, Salt)"),
    (["crostini", "baguette", "sourdough", "artisan bread"], "Artisan Bread (Enriched Wheat Flour, Water, Yeast, Sea Salt)"),
    (["cookie", "doubletree signature", "chocolate chip"], "Chocolate Chip Cookie Dough (Enriched Wheat Flour, Semi-Sweet Chocolate, Butter, Brown Sugar, Eggs, Vanilla)"),
    (["panko", "bread crumb"], "Toasted Panko Breadcrumbs (Wheat Flour, Yeast, Sugar, Salt)"),
    (["granola"], "Whole-Grain Oat Granola (Rolled Oats, Honey, Canola Oil, Cinnamon)"),
    (["penne", "pasta", "macaroni"], "Durum Wheat Semolina Pasta"),
    (["stone-ground grits", "grits"], "Stone-Ground Yellow Corn Grits"),
    (["butter", "unsalted"], "Sweet Cream Butter (Pasteurized Cream)"),
    (["butter"], "Creamery Butter (Pasteurized Cream, Salt)"),
    (["heavy cream", "whipping cream"], "Heavy Whipping Cream (Cream, Milk)"),
    (["sour cream"], "Cultured Sour Cream (Cultured Cream)"),
    (["greek yogurt", "yogurt"], "Grade A Greek Yogurt (Cultured Pasteurized Milk)"),
    (["cream cheese"], "Cream Cheese (Pasteurized Milk and Cream, Cheese Culture, Salt, Carob Bean Gum)"),
    (["boursin", "herb cheese"], "Garlic & Fine Herb Gournay Cheese (Pasteurized Milk, Cream, Garlic, Herbs, Salt)"),
    (["smoked cheddar", "cheddar"], "Aged Cheddar Cheese (Pasteurized Milk, Cheese Culture, Salt, Enzymes)"),
    (["parmesan"], "Parmesan Cheese (Pasteurized Part-Skim Milk, Cheese Culture, Salt, Enzymes)"),
    (["feta"], "Crumbled Feta Cheese (Pasteurized Milk, Cheese Culture, Salt, Enzymes)"),
    (["swiss"], "Swiss Cheese (Pasteurized Milk, Cheese Culture, Salt, Enzymes)"),
    (["provolone"], "Provolone Cheese (Pasteurized Milk, Cheese Culture, Salt, Enzymes)"),
    (["mozzarella"], "Fresh Mozzarella Cheese (Pasteurized Milk, Vinegar, Salt, Enzymes)"),
    (["whole milk", "milk"], "Grade A Vitamin D Milk"),
    (["egg", "liquid", "whole"], "Pasteurized Cage-Free Whole Eggs"),
    (["egg"], "Cage-Free Eggs"),
    (["mayonnaise", "mayo"], "Mayonnaise (Soybean Oil, Egg Yolks, Water, Distilled Vinegar, Salt)"),
    (["dijon", "mustard"], "Dijon Mustard (Distilled Vinegar, Water, Mustard Seed, White Wine, Salt, Spices)"),
    (["chicken", "breast"], "Roasted Chicken Breast"),
    (["chicken", "tender"], "Chicken Breast Tenders"),
    (["turkey", "breast"], "Oven-Roasted Turkey Breast"),
    (["ham"], "Hardwood-Smoked Cure-81 Ham (Pork, Water, Salt, Brown Sugar)"),
    (["bacon"], "Applewood-Smoked Bacon (Pork, Water, Sea Salt, Turbinado Sugar)"),
    (["salami", "prosciutto", "charcuterie"], "Dry-Cured Italian Charcuterie Meats (Pork, Sea Salt, Spices)"),
    (["tenderloin", "psmo", "filet"], "USDA Choice Beef Tenderloin"),
    (["short rib"], "Braised Beef Short Rib"),
    (["sirloin", "top butt"], "USDA Choice Top Sirloin Beef"),
    (["ribeye"], "USDA Choice Ribeye Beef"),
    (["brisket"], "Smoked Beef Brisket"),
    (["pork", "loin"], "Center-Cut Pork Loin"),
    (["pork", "butt", "shoulder", "pulled pork"], "Slow-Roasted Pork Shoulder"),
    (["salmon"], "Atlantic Salmon Fillet"),
    (["halibut"], "Pacific Halibut Fillet"),
    (["tilapia"], "Tilapia Fillet"),
    (["shrimp"], "Wild Gulf Shrimp"),
    (["tomato", "fire roasted", "diced"], "Fire-Roasted Diced Tomatoes (Tomatoes, Tomato Juice, Sea Salt, Citric Acid)"),
    (["tomato", "paste"], "Tomato Paste"),
    (["tomato"], "Vine-Ripened Tomatoes"),
    (["spring mix", "mesclun", "salad mix", "field green"], "Organic Baby Field Greens"),
    (["romaine"], "Crisp Romaine Lettuce"),
    (["arugula"], "Baby Arugula"),
    (["spinach"], "Baby Spinach"),
    (["avocado"], "Hass Avocado"),
    (["cucumber"], "English Cucumber"),
    (["red onion", "onion"], "Sweet Onions"),
    (["garlic"], "Roasted Garlic"),
    (["potato", "french-fry", "fries"], "Seasoned Russet Potatoes (Potatoes, Vegetable Oil, Sea Salt)"),
    (["potato"], "Yukon Gold Potatoes"),
    (["green bean", "haricot"], "French Haricots Verts (Green Beans)"),
    (["cauliflower"], "Roasted Cauliflower Florets"),
    (["strawberry", "blueberry", "raspberry", "blackberry", "berry"], "Fresh Seasonal Berries"),
    (["melon", "cantaloupe", "honeydew"], "Fresh Cut Melon"),
    (["pear"], "Poached Bartlett Pears"),
    (["apple", "pie filling"], "Spiced Apples (Apples, Sugar, Water, Cinnamon)"),
    (["fig", "jam"], "Black Mission Fig Preserves (Figs, Cane Sugar, Lemon Juice, Pectin)"),
    (["olive oil"], "Extra Virgin Olive Oil"),
    (["fryer", "shortening", "canola", "vegetable oil"], "Expeller-Pressed Canola Oil"),
    (["honey"], "Wildflower Honey"),
    (["kosher salt", "sea salt", "salt"], "Sea Salt"),
    (["black pepper", "peppercorn"], "Cracked Black Pepper"),
]

_WHOLESALE_NOISE_TOKENS_RE = re.compile(
    r"\b(?:SINGLE-LOBE|BONELESS-SKINLESS|BONELESS|SKINLESS|SKIN-ON|RAW|UNCOOKED|COOKED|IF|IQF|CVP|FROZEN|FRZ|REF|REFRIGERATED|"
    r"CHILLED|AA\s*GRADE|GRADE\s*A|PAPER\s*WRAPPED|SOLID|PASTEURIZED|CARTON|CANNED|IN\s*JUICE|PEELED|SLICED|DICED\s*1/2|"
    r"STRAIGHT-CUT|BATTERED|FOODSERVICE|BULK|CASE|PACK|PORTION|RANDOM|JUMBO|SELECT|CHOICE|IMPERIAL|CLASSIC|SIGNATURE|"
    r"\d+(?:\.\d+)?\s*(?:OZ|LB|LBS|GAL|ML|L|CT|EA|CN|BBL)|#10|\d+/\d+)\b",
    flags=re.IGNORECASE,
)


def normalize_ingredient_to_fda_consumer_label(ing: Dict[str, Any]) -> str:
    custom = str(ing.get("consumer_label_name", "") or "").strip()
    if custom:
        return custom

    raw_nm = str(ing.get("name") or ing.get("vendor_invoice_desc") or "Ingredient").strip()
    blob_low = f"{raw_nm} {ing.get('canonical_family', '')}".lower()

    for req_tokens, consumer_lbl in USDA_FDA_CONSUMER_INGREDIENT_LEXICON:
        if all(tok in blob_low for tok in req_tokens):
            return consumer_lbl

    cleaned = re.sub(r"\s*\([^)]*\)", "", raw_nm)
    cleaned = _WHOLESALE_NOISE_TOKENS_RE.sub(" ", cleaned)
    cleaned = re.sub(r"[/\-_]+", " ", cleaned)
    if "," in cleaned:
        parts = [p.strip() for p in cleaned.split(",", 1)]
        if len(parts) == 2 and parts[1]:
            cleaned = f"{parts[1]} {parts[0]}"
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" ,;-")
    return cleaned.title() if cleaned else "Prepared Culinary Ingredient"


def build_unified_event_horizon_schedule(
    db_data: Dict[str, Any],
    active_packet_beos: Optional[List[Dict[str, Any]]] = None,
    anchor_mode: str = "today",
    ref_date: Optional[datetime] = None,
) -> Dict[str, Any]:
    r14 = compute_rolling_14day_forecast_window(
        db_data, active_packet_beos=active_packet_beos, anchor_mode=anchor_mode, ref_date=ref_date
    )
    rec_map = {r["name"]: r for r in db_data.get("plated_recipes", [])}
    schedule_rows: List[Dict[str, Any]] = []
    tot_bev_rev = 0.0
    tot_bev_cogs = 0.0

    if active_packet_beos:
        for pb in active_packet_beos:
            pm_b = pb.get("preset_math", {})
            bsum_b = pb.get("beverage_summary", {})
            b_rev = float(bsum_b.get("projected_bev_revenue", 0.0) or 0.0)
            tot_bev_rev += b_rev

            if pb.get("is_no_food_beo"):
                f_rev, f_cogs, b_cogs, cov = 0.0, 0.0, 0.0, 0
            else:
                br = build_tab3_payload_from_parsed_beo(db_data, pb)
                cov = int(br["guaranteed_guests"])
                ch_recs = [rec_map[nm] for nm in br["matched_dishes"] if nm in rec_map]
                ev_c = evaluate_single_beo_cogs_and_coverage(
                    db_data,
                    chosen_recs=ch_recs,
                    guaranteed_guests=cov,
                    price_per_person=float(br["price_per_person"]),
                    service_style=br["service_style"],
                    protein_count=int(br["protein_count"]),
                    rounds_of=int(br["rounds_of"]),
                    unpreset_reserved_tables=int(br["unpreset_reserved_tables"]),
                    comp_performer_meals=int(br["comp_performer_meals"]),
                    preset_alternating_desserts=bool(br.get("preset_alternating_desserts", False)),
                    split_entree_counts=br.get("split_entree_counts", []),
                )
                f_rev = round(float(ev_c["food_revenue"]), 2)
                f_cogs = round(float(ev_c["food_cogs"]), 2)
                b_cogs = round(float(ev_c["bev_cogs"]), 2)
                tot_bev_cogs += b_cogs

            fc_pct = round((f_cogs / f_rev) * 100.0, 1) if f_rev > 0 else 0.0
            bno_s = str(pb.get("beo_number", "")).strip()
            clean_ev_nm = re.sub(rf"^#?{re.escape(bno_s)}\s*[-•:]?\s*", "", str(pb.get("event_name", ""))).strip()
            c_style = pb.get("concise_event_type") or format_concise_event_type(pb.get("service_style", ""))
            ev_style_str = f"{clean_ev_nm} — {c_style}" if (clean_ev_nm and c_style and c_style.lower() not in clean_ev_nm.lower()) else (clean_ev_nm or c_style)
            ad_pkg = pb.get("all_day_bev_package") or {}
            bar_lbl = f"{bsum_b.get('bar_type', 'None')} (${b_rev:,.0f})" if b_rev > 0 else (ad_pkg.get("package_label", "None") if ad_pkg.get("detected") else bsum_b.get("bar_type", "None"))
            schedule_rows.append({
                "Date": pb.get("short_date") or format_short_beo_date(pb.get("event_date", "")),
                "BEO #": f"#{bno_s}",
                "Event & Style": ev_style_str,
                "Serve Time": pb.get("serve_time_str", "—"),
                "Covers": cov,
                "Presets": 0 if pb.get("is_no_food_beo") else int(pm_b.get("preset_salad_dessert_qty", cov)),
                "Dietary Alerts": ", ".join(d["badge"] for d in pb.get("dietary_flags", [])) or "—",
                "USALI Net Food Rev ($)": f_rev,
                "Theo. Food COGS ($)": f_cogs,
                "Food FC%": f"{fc_pct:.1f}%" if f_rev > 0 else "—",
                "Bar / Bev": bar_lbl,
                "Room": pb.get("room_name", "Ballroom"),
            })
    else:
        for er in r14["event_rows"]:
            schedule_rows.append({
                "Date": er["Date"],
                "BEO #": er["BEO #"],
                "Event & Style": er["Event & Style"],
                "Serve Time": er.get("Serve Time", "6:00 PM"),
                "Covers": er["Covers"],
                "Presets": er["Covers"],
                "Dietary Alerts": er.get("Dietary Alerts", "—"),
                "USALI Net Food Rev ($)": er["Food Rev ($)"],
                "Theo. Food COGS ($)": er["Theo. COGS ($)"],
                "Food FC%": f"{er['Theo. FC%']:.1f}%",
                "Bar / Bev": "Pipeline Forecast",
                "Room": er.get("Room", "Main Ballroom"),
            })

    completed_past_rows = [
        {
            "Date": pr["Date"], "BEO #": pr["BEO #"], "Event & Style": pr["Event & Style"],
            "Serve Time": pr.get("Serve Time", "6:00 PM"), "Covers": pr["Covers"], "Presets": pr["Covers"],
            "Dietary Alerts": pr.get("Dietary Alerts", "—"), "USALI Net Food Rev ($)": pr["Food Rev ($)"],
            "Theo. Food COGS ($)": pr["Theo. COGS ($)"], "Food FC%": f"{pr['Theo. FC%']:.1f}%",
            "Bar / Bev": "Completed MTD", "Room": pr.get("Room", "Main Ballroom"),
        }
        for pr in r14.get("completed_past_rows", [])
    ]
    return {
        "r14": r14,
        "schedule_rows": schedule_rows,
        "completed_past_rows": completed_past_rows,
        "total_events": len(schedule_rows),
        "total_bev_rev": round(tot_bev_rev, 2),
        "total_bev_cogs": round(tot_bev_cogs, 2),
    }


def compute_mtd_four_line_revenue_and_cogs_telemetry(
    db_data: Dict[str, Any],
    active_packet_beos: Optional[List[Dict[str, Any]]] = None,
    ref_date: Optional[datetime] = None,
) -> Dict[str, Any]:
    import calendar

    s = db_data.get("settings", {})
    now_dt = (ref_date or datetime.now()).replace(hour=0, minute=0, second=0, microsecond=0)
    yr, mo, today_day = now_dt.year, now_dt.month, max(1, now_dt.day)
    days_in_month = calendar.monthrange(yr, mo)[1]
    month_abbr = now_dt.strftime("%b")

    ps_mtd_rev = float(s.get("mtd_actual_food_revenue", 42500.0) or 42500.0)
    mtd_cogs_tot = float(s.get("mtd_actual_cogs", 11200.0) or 11200.0)
    monthly_forecast_tot = float(s.get("monthly_food_revenue_forecast", 85000.0) or 85000.0)

    pkt_mtd_beo_sum = 0.0
    if active_packet_beos:
        for pb in active_packet_beos:
            if not pb.get("is_no_food_beo"):
                pkt_mtd_beo_sum += float(pb.get("effective_guests", 0)) * float(pb.get("price_per_person", 0.0))

    configured_beo_mtd = float(s.get("mtd_beo_listed_revenue", 0.0) or 0.0)
    if configured_beo_mtd > 0:
        beo_mtd_rev = configured_beo_mtd
    elif pkt_mtd_beo_sum > 0:
        beo_mtd_rev = round(pkt_mtd_beo_sum, 2)
    else:
        beo_mtd_rev = round(ps_mtd_rev * 1.055, 2)

    dow_weights = {0: 0.72, 1: 0.78, 2: 0.92, 3: 1.08, 4: 1.38, 5: 1.64, 6: 1.15}
    month_w = [dow_weights[datetime(yr, mo, d).weekday()] for d in range(1, days_in_month + 1)]
    total_month_w = sum(month_w)
    mtd_w = month_w[:today_day]
    mtd_w_sum = sum(mtd_w) if sum(mtd_w) > 0 else 1.0

    forecast_pace_through_today = round(monthly_forecast_tot * (mtd_w_sum / total_month_w), 2)

    ps_shape = [w * (1.0 + 0.05 * ((-1) ** i)) for i, w in enumerate(mtd_w)]
    ps_s_sum = sum(ps_shape) or 1.0

    beo_shape = [w * (1.0 + (0.09 if (i % 4 == 2) else -0.02)) for i, w in enumerate(mtd_w)]
    beo_s_sum = sum(beo_shape) or 1.0

    cogs_shape = [w * (1.0 + (0.07 if (i % 3 == 0) else -0.03)) for i, w in enumerate(mtd_w)]
    cogs_s_sum = sum(cogs_shape) or 1.0

    date_labels: List[str] = []
    cum_ps: List[float] = []
    cum_beo: List[float] = []
    cum_fcst: List[float] = []
    cum_cogs: List[float] = []
    daily_table_rows: List[Dict[str, Any]] = []

    r_ps = r_beo = r_fc = r_cg = 0.0
    for idx in range(today_day):
        d_num = idx + 1
        lbl = f"{month_abbr} {d_num:02d}"
        date_labels.append(lbl)

        r_ps += ps_mtd_rev * (ps_shape[idx] / ps_s_sum)
        r_beo += beo_mtd_rev * (beo_shape[idx] / beo_s_sum)
        r_fc += monthly_forecast_tot * (mtd_w[idx] / total_month_w)
        r_cg += mtd_cogs_tot * (cogs_shape[idx] / cogs_s_sum)

        v_ps = round(r_ps, 0)
        v_beo = round(r_beo, 0)
        v_fc = round(r_fc, 0)
        v_cg = round(r_cg, 0)

        cum_ps.append(v_ps)
        cum_beo.append(v_beo)
        cum_fcst.append(v_fc)
        cum_cogs.append(v_cg)

        daily_table_rows.append({
            "Date": lbl,
            "ProfitSword Streamed Rev ($)": v_ps,
            "BEO Listed Rev ($)": v_beo,
            "Monthly Forecast Pace ($)": v_fc,
            "Verified Kitchen COGS ($)": v_cg,
            "BEO vs. ProfitSword Δ ($)": round(v_beo - v_ps, 0),
        })

    live_fc_pct = round((mtd_cogs_tot / ps_mtd_rev) * 100.0, 1) if ps_mtd_rev > 0 else 0.0
    return {
        "window_label": f"{month_abbr} 01 -> {month_abbr} {today_day:02d}, {yr}",
        "days_tracked": today_day,
        "date_labels": date_labels,
        "cum_profitsword_rev": cum_ps,
        "cum_beo_listed_rev": cum_beo,
        "cum_forecast_pace": cum_fcst,
        "cum_verified_cogs": cum_cogs,
        "mtd_profitsword_rev": round(ps_mtd_rev, 2),
        "mtd_beo_listed_rev": round(beo_mtd_rev, 2),
        "mtd_forecast_pace_rev": forecast_pace_through_today,
        "mtd_verified_cogs": round(mtd_cogs_tot, 2),
        "mtd_beo_vs_ps_variance": round(beo_mtd_rev - ps_mtd_rev, 2),
        "mtd_live_fc_pct": live_fc_pct,
        "daily_table_rows": daily_table_rows,
    }


def run_fb_monte_carlo_margin_simulation(
    db_data: Dict[str, Any],
    monthly_revenue: float = 200000.0,
    budget_fc_pct: float = 28.0,
    protein_volatility_pct: float = 8.0,
    broadline_volatility_pct: float = 4.5,
    cover_realization_volatility_pct: float = 6.0,
    protein_drift_pct: Optional[float] = None,
    broadline_drift_pct: Optional[float] = None,
    num_trials: int = 1000,
    seed: int = 42,
) -> Dict[str, Any]:
    import random

    base_sim = simulate_usali_outlet_purveyor_pnl_shock(
        db_data, vendor_shifts_pct={}, division_filter="Food", monthly_revenue=monthly_revenue, budget_fc_pct=budget_fc_pct
    )
    base_fc = float(base_sim.get("avg_base_pct") or 25.5) if float(base_sim.get("avg_base_pct") or 0.0) >= 15.0 else 25.5
    n_t = max(100, min(5000, int(num_trials or 1000)))
    rng = random.Random(int(seed))

    prot_weight = 0.44
    broad_weight = 0.56
    p_vol = max(0.5, float(protein_volatility_pct)) / 100.0
    b_vol = max(0.5, float(broadline_volatility_pct)) / 100.0
    c_vol = max(0.5, float(cover_realization_volatility_pct)) / 100.0

    fc_outcomes: List[float] = []
    cogs_outcomes: List[float] = []
    beat_budget_hits = 0

    p_mean = (float(protein_drift_pct) / 100.0) if protein_drift_pct is not None else (0.38 * p_vol)
    b_mean = (float(broadline_drift_pct) / 100.0) if broadline_drift_pct is not None else (0.30 * b_vol)
    for _ in range(n_t):
        z_p = rng.gauss(p_mean, p_vol)
        z_b = rng.gauss(b_mean, b_vol)
        z_cov = rng.gauss(0.0, c_vol)
        pop_friction = abs(z_cov) * 0.38 + max(0.0, -z_cov) * 0.25

        cost_mult = 1.0 + (prot_weight * z_p) + (broad_weight * z_b) + pop_friction
        trial_fc = max(12.0, min(55.0, base_fc * cost_mult))
        trial_rev = max(monthly_revenue * 0.65, monthly_revenue * (1.0 + z_cov))
        trial_cogs = trial_rev * (trial_fc / 100.0)

        fc_outcomes.append(trial_fc)
        cogs_outcomes.append(trial_cogs)
        if trial_fc <= budget_fc_pct:
            beat_budget_hits += 1

    fc_sorted = sorted(fc_outcomes)
    cogs_sorted = sorted(cogs_outcomes)

    def _pctile(arr: List[float], q: float) -> float:
        idx = min(len(arr) - 1, max(0, int(round(q * (len(arr) - 1)))))
        return arr[idx]

    p10_fc = round(_pctile(fc_sorted, 0.10), 2)
    p50_fc = round(_pctile(fc_sorted, 0.50), 2)
    p90_fc = round(_pctile(fc_sorted, 0.90), 2)
    p95_fc = round(_pctile(fc_sorted, 0.95), 2)

    p10_cogs = round(_pctile(cogs_sorted, 0.10), 2)
    p50_cogs = round(_pctile(cogs_sorted, 0.50), 2)
    p90_cogs = round(_pctile(cogs_sorted, 0.90), 2)

    budget_cogs = round(monthly_revenue * (budget_fc_pct / 100.0), 2)
    var_95_exposure = round(max(0.0, (monthly_revenue * (p95_fc / 100.0)) - budget_cogs), 2)
    prob_beat = round((beat_budget_hits / n_t) * 100.0, 1)

    lo_b, hi_b, n_bins = 18.0, 42.0, 16
    bin_w = (hi_b - lo_b) / n_bins
    hist_rows: List[Dict[str, Any]] = []
    for b_i in range(n_bins):
        b_start = lo_b + b_i * bin_w
        b_end = b_start + bin_w
        mid = round((b_start + b_end) / 2.0, 1)
        cnt = sum(1 for v in fc_sorted if (v < b_end if b_i == 0 else (v >= b_start if b_i == n_bins - 1 else b_start <= v < b_end)))
        zone = "✅ At / Under Budget" if mid <= budget_fc_pct else "🚨 Over Budget Risk"
        hist_rows.append({
            "Food Cost % Bin": f"{mid:.1f}%",
            "Midpoint FC%": mid,
            "Simulated Months": cnt,
            "Budget Zone": zone,
        })

    return {
        "num_trials": n_t,
        "base_theoretical_fc_pct": round(base_fc, 2),
        "budget_fc_pct": round(budget_fc_pct, 2),
        "p10_fc_pct": p10_fc,
        "p50_fc_pct": p50_fc,
        "p90_fc_pct": p90_fc,
        "p95_fc_pct": p95_fc,
        "p10_cogs": p10_cogs,
        "p50_cogs": p50_cogs,
        "p90_cogs": p90_cogs,
        "budget_allowed_cogs": budget_cogs,
        "expected_cushion_p50": round(budget_cogs - p50_cogs, 2),
        "var_95_margin_exposure": var_95_exposure,
        "prob_beat_budget_pct": prob_beat,
        "histogram_rows": hist_rows,
    }


DEFAULT_GOVERNANCE_PINS: Dict[str, str] = {
    "chef": "1111",
    "dof": "2222",
    "corporate": "3333",
    "founder": "4444",
}


def _hash_governance_pin(pin_str: str) -> str:
    import hashlib
    clean = str(pin_str or "").strip()
    return hashlib.sha256(f"PlateSigmaGovSalt::v97::{clean}".encode("utf-8")).hexdigest()


def _role_to_pin_slot(role_label: str) -> str:
    r = str(role_label or "")
    if r.startswith("👑"):
        return "founder"
    if r.startswith("🏦"):
        return "dof"
    if r.startswith("🏢"):
        return "corporate"
    return "chef"


def ensure_governance_pin_store(db_data: Dict[str, Any]) -> Dict[str, str]:
    s = db_data.setdefault("settings", {})
    store = s.get("governance_pin_hashes")
    if not isinstance(store, dict):
        store = {}
    for slot, def_pin in DEFAULT_GOVERNANCE_PINS.items():
        if not store.get(slot):
            store[slot] = _hash_governance_pin(def_pin)
    s["governance_pin_hashes"] = store
    s.setdefault("governance_session_locked", False)
    return store


def verify_and_switch_governance_role(
    db_data: Dict[str, Any],
    target_role: str,
    entered_pin: str,
) -> Dict[str, Any]:
    if target_role not in GOVERNANCE_ROLE_OPTIONS:
        return {"ok": False, "reason": "Unknown governance role."}
    store = ensure_governance_pin_store(db_data)
    slot = _role_to_pin_slot(target_role)
    expected_hash = store.get(slot, _hash_governance_pin(DEFAULT_GOVERNANCE_PINS[slot]))

    if _hash_governance_pin(entered_pin) != expected_hash:
        record_governance_audit_event(
            db_data,
            action_type="🛑 Failed PIN Attempt",
            summary=f"Rejected unauthorized switch attempt to '{target_role}' (invalid PIN).",
        )
        return {"ok": False, "reason": f"Invalid PIN/Password for {target_role.split(' (')[0]}."}

    s = db_data.setdefault("settings", {})
    s["governance_active_role"] = target_role
    s["governance_session_locked"] = (slot == "dof")
    record_governance_audit_event(
        db_data,
        action_type="🔐 PIN-Verified Role Switch",
        summary=f"Authenticated & switched active governance profile to: {target_role}",
        actor_role=target_role,
    )
    return {"ok": True, "active_role": target_role, "slot": slot}


def update_governance_role_pin(
    db_data: Dict[str, Any],
    target_slot: str,
    current_pin_or_corp_pin: str,
    new_pin: str,
) -> Dict[str, Any]:
    if target_slot not in ("chef", "dof", "corporate", "founder"):
        return {"ok": False, "reason": "Invalid role slot."}
    clean_new = str(new_pin or "").strip()
    if len(clean_new) < 4:
        return {"ok": False, "reason": "New PIN/Password must be at least 4 characters."}
    store = ensure_governance_pin_store(db_data)
    in_hash = _hash_governance_pin(current_pin_or_corp_pin)
    allowed_h = {store.get(target_slot), store.get("founder")} | ({store.get("corporate")} if target_slot != "founder" else set())
    if in_hash not in allowed_h:
        return {"ok": False, "reason": "Current PIN (or Corporate / Founder Master PIN) verification failed."}
    store[target_slot] = _hash_governance_pin(clean_new)
    record_governance_audit_event(
        db_data,
        action_type="🔑 Governance PIN Updated",
        summary=f"Updated SHA-256 access PIN for role slot '{target_slot}'.",
    )
    return {"ok": True, "updated_slot": target_slot}


def set_governance_terminal_lock(
    db_data: Dict[str, Any],
    lock_state: bool,
    entered_pin: str = "",
) -> Dict[str, Any]:
    s = db_data.setdefault("settings", {})
    store = ensure_governance_pin_store(db_data)
    cur_role = str(s.get("governance_active_role", GOVERNANCE_ROLE_OPTIONS[0]))
    slot = _role_to_pin_slot(cur_role)

    if lock_state:
        s["governance_session_locked"] = True
        record_governance_audit_event(db_data, "🔒 Terminal Locked", "Locked Pantry & SigmaTree™ editing for unattended terminal safety.")
        return {"ok": True, "locked": True}

    if slot == "dof":
        return {"ok": False, "reason": "Director of Finance profile is always Read-Only for recipes/SKUs. Switch to Chef or Corporate profile with PIN to edit."}

    in_h = _hash_governance_pin(entered_pin)
    if in_h not in {store.get(slot), store.get("corporate"), store.get("founder")}:
        return {"ok": False, "reason": "Invalid Chef / Corporate / Founder PIN to unlock editing."}

    s["governance_session_locked"] = False
    record_governance_audit_event(db_data, "🔓 Terminal Unlocked", f"Unlocked Pantry & SigmaTree™ editing via {slot.upper()} PIN.")
    return {"ok": True, "locked": False}


def is_founder_master_role(db_data: Dict[str, Any]) -> bool:
    return _role_to_pin_slot(str(db_data.get("settings", {}).get("governance_active_role", GOVERNANCE_ROLE_OPTIONS[0]))) == "founder"


def can_view_corporate_multi_property_data(db_data: Dict[str, Any]) -> bool:
    return _role_to_pin_slot(str(db_data.get("settings", {}).get("governance_active_role", GOVERNANCE_ROLE_OPTIONS[0]))) in ("founder", "corporate", "dof")


def can_edit_corporate_master_recipes(db_data: Dict[str, Any]) -> bool:
    s = db_data.get("settings", {})
    return (not bool(s.get("governance_session_locked", False))) and _role_to_pin_slot(str(s.get("governance_active_role", GOVERNANCE_ROLE_OPTIONS[0]))) in ("founder", "corporate")


def can_edit_kitchen_pantry_or_recipe(db_data: Dict[str, Any], recipe_obj: Optional[Dict[str, Any]] = None) -> bool:
    s = db_data.get("settings", {})
    if bool(s.get("governance_session_locked", False)):
        return False
    slot = _role_to_pin_slot(str(s.get("governance_active_role", GOVERNANCE_ROLE_OPTIONS[0])))
    if slot == "founder":
        return True
    if slot == "dof":
        return False
    if recipe_obj is not None and bool(recipe_obj.get("corporate_standard_locked", False)) and slot != "corporate":
        return False
    return True


# ==================== PLATESIGMA™ v9.8.0 BACKEND EXTENSIONS ====================

POS_CONNECTOR_SYSTEMS: List[str] = [
    "Agilysys InfoGenesis POS",
    "Oracle Micros Simphony",
    "Toast Hotel & Restaurant POS",
    "Lightspeed Hospitality POS",
    "NCR Aloha POS",
]

DEFAULT_OUTLET_TARGETS: Dict[str, Dict[str, Any]] = {
    "Banquets": {"gl_dept_code": "260", "chef_goal_pct": 25.0, "budget_fc_pct": 28.0},
    "Restaurant": {"gl_dept_code": "260", "chef_goal_pct": 28.0, "budget_fc_pct": 28.0},
    "IRD": {"gl_dept_code": "260", "chef_goal_pct": 28.0, "budget_fc_pct": 28.0},
    "Coffee Shop": {"gl_dept_code": "650", "chef_goal_pct": 50.0, "budget_fc_pct": 50.0},
    "Made Market": {"gl_dept_code": "650", "chef_goal_pct": 50.0, "budget_fc_pct": 50.0},
    "Lobby Bar": {"gl_dept_code": "360", "chef_goal_pct": 20.0, "budget_fc_pct": 22.0},
}

DEFAULT_PURVEYOR_DIRECTORY: Dict[str, Dict[str, Any]] = {
    "US Foods": {"vendor_type": "Broadline GPO (Avendra)", "food_tax_pct": 4.017, "non_food_tax_pct": 8.517, "delivery_days": "Mon / Wed / Fri", "cutoff_time": "3:00 PM Prior Day", "min_order_dollars": 650.0, "default_gpo_status": "✅ Avendra / GPO Contract", "rep_contact": "Broadline Account Desk", "is_archived": False},
    "Sysco": {"vendor_type": "Broadline GPO", "food_tax_pct": 0.000, "non_food_tax_pct": 8.517, "delivery_days": "Tue / Fri", "cutoff_time": "4:00 PM Prior Day", "min_order_dollars": 600.0, "default_gpo_status": "✅ Avendra / GPO Contract", "rep_contact": "Sysco Hospitality Rep", "is_archived": False},
    "GoFresh": {"vendor_type": "Regional Produce (.pdf)", "food_tax_pct": 0.000, "non_food_tax_pct": 8.517, "delivery_days": "Mon–Sat Daily", "cutoff_time": "8:00 PM Night Before", "min_order_dollars": 175.0, "default_gpo_status": "🥬 Local / Specialty Exempt", "rep_contact": "GoFresh Produce Desk", "is_archived": False},
    "Tulsa Beef": {"vendor_type": "Local Butcher (Paper Ticket)", "food_tax_pct": 0.000, "non_food_tax_pct": 8.517, "delivery_days": "Tue / Thu", "cutoff_time": "2:00 PM Prior Day", "min_order_dollars": 250.0, "default_gpo_status": "🥩 Local / Specialty Exempt", "rep_contact": "Tulsa Beef Cut Shop", "is_archived": False},
    "Southern Glazer's": {"vendor_type": "Spirits & Wine Distributor", "food_tax_pct": 0.000, "non_food_tax_pct": 8.517, "delivery_days": "Wed", "cutoff_time": "Tue 12:00 PM", "min_order_dollars": 300.0, "default_gpo_status": "🍸 Beverage Distributor", "rep_contact": "SGWS On-Premise Rep", "is_archived": False},
    "RNDC (Republic National)": {"vendor_type": "Wine & Spirits Distributor", "food_tax_pct": 0.000, "non_food_tax_pct": 8.517, "delivery_days": "Thu", "cutoff_time": "Wed 12:00 PM", "min_order_dollars": 300.0, "default_gpo_status": "🍸 Beverage Distributor", "rep_contact": "RNDC Hospitality Desk", "is_archived": False},
    "LDF / Local Beer": {"vendor_type": "Draft & Packaged Beer", "food_tax_pct": 0.000, "non_food_tax_pct": 8.517, "delivery_days": "Thu", "cutoff_time": "Wed 2:00 PM", "min_order_dollars": 200.0, "default_gpo_status": "🍺 Beer Distributor", "rep_contact": "Draft Line / Sales Rep", "is_archived": False},
    "Sam's Club / Retail (Expense Run)": {"vendor_type": "P-Card / Retail Expense Run", "food_tax_pct": 0.000, "non_food_tax_pct": 8.517, "delivery_days": "Same-Day Pickup", "cutoff_time": "On-Demand", "min_order_dollars": 0.0, "default_gpo_status": "💳 Expense Run / Retail", "rep_contact": "Chef P-Card Receipt", "is_archived": False},
}

BC_STAPLE_ICON_OPTIONS: List[str] = [
    "☕", "🥤", "🥖", "🍋", "🧤", "🥡", "🔥", "🧊", "🍽️", "🥂", "🧻", "🧂",
    "🧈", "🍰", "📦", "🧺", "🥄", "🧴", "🥗", "🍲", "🍷", "🍺", "🎂", "⭐",
]

BC_STAPLE_TRIGGER_RULES: List[str] = [
    "Coffee / Tea Servings",
    "All-Day Break Drinks",
    "Plated & Buffet Covers",
    "Hosted / Cash Bar Covers",
    "All Banquet Covers",
    "Boxed-Lunch Covers",
    "Buffet Chafers (Fireline)",
    "Fixed Qty per BEO",
]

BC_STAPLE_CUSTOM_RULE_SCOPES: List[str] = [
    "All Banquet Covers",
    "Plated Only",
    "Buffet Only",
    "Reception / Hors d'Oeuvres Only",
    "Hosted / Cash Bar Only",
    "BEO Keyword Match",
    "Fixed Qty per BEO",
]

DEFAULT_BC_STAPLES_CONFIG: Dict[str, Dict[str, Any]] = {
    "coffee_kit": {"enabled": True, "icon": "☕", "label": "Coffee, Decaf, Hot Tea & Creamer Service Kit", "trigger_rule": "Coffee / Tea Servings", "vendor": "US Foods", "sku": "BC-STAPLE-COFF", "gl_code": "7100-01", "gl_bucket": "COGS - Food", "pack_size_str": "1/KIT (50 Cups + Creamer/Sugar)", "case_price": 42.50, "yield_per_case": 50.0, "covers_per_case": 50.0},
    "all_day_sodas": {"enabled": True, "icon": "🥤", "label": "All-Day Break Canned Sodas & Bottled Waters", "trigger_rule": "All-Day Break Drinks", "vendor": "US Foods", "sku": "BC-STAPLE-SODA", "gl_code": "7100-01", "gl_bucket": "COGS - Food", "pack_size_str": "24/12 OZ CAN-BTL", "case_price": 18.90, "drinks_per_all_day_guest": 2.0, "yield_per_case": 24.0, "units_per_case": 24.0},
    "bread_butter": {"enabled": True, "icon": "🥖", "label": "Banquet Dinner Rolls & Whipped Butter Par", "trigger_rule": "Plated & Buffet Covers", "vendor": "US Foods", "sku": "BC-STAPLE-BREAD", "gl_code": "7100-01", "gl_bucket": "COGS - Food", "pack_size_str": "120/EA ROLL+BTR", "case_price": 36.00, "yield_per_case": 120.0, "covers_per_case": 120.0},
    "bar_garnish": {"enabled": True, "icon": "🍋", "label": "Bar Citrus Garnish & Cocktail Bev-Nap Kit", "trigger_rule": "Hosted / Cash Bar Covers", "vendor": "GoFresh", "sku": "BC-STAPLE-CITRUS", "gl_code": "7110-04", "gl_bucket": "COGS - Beverage", "pack_size_str": "1/BAR-KIT (Lemons/Limes/Naps)", "case_price": 29.50, "yield_per_case": 100.0, "bar_covers_per_case": 100.0},
    "line_disposables": {"enabled": True, "icon": "🧤", "label": "Kitchen Hotel-Pan Foil, Film, Parchment & Gloves", "trigger_rule": "All Banquet Covers", "vendor": "US Foods", "sku": "BC-STAPLE-WRAP", "gl_code": "7320-03", "gl_bucket": "OpEx - Kitchen Wrap/Bags", "pack_size_str": "1/LINE-BUNDLE", "case_price": 34.00, "yield_per_case": 250.0, "covers_per_case": 250.0},
    "boxed_lunch_kit": {"enabled": True, "icon": "🥡", "label": "Boxed-Lunch Kraft Handle Box & Cutlery/Napkin Kit", "trigger_rule": "Boxed-Lunch Covers", "vendor": "US Foods", "sku": "BC-STAPLE-BOXLUNCH", "gl_code": "7320-01", "gl_bucket": "OpEx - Paper & Packaging", "pack_size_str": "50/EA KRAFT-KIT", "case_price": 38.50, "yield_per_case": 50.0, "boxes_per_case": 50.0},
    "sterno_fuel": {"enabled": True, "icon": "🔥", "label": "Banquet Chafing Fuel (Sterno 2-Hr Wick Cans)", "trigger_rule": "Buffet Chafers (Fireline)", "vendor": "US Foods", "sku": "USF-NF-901", "gl_code": "7325-01", "gl_bucket": "OpEx - Banquet Fuel", "pack_size_str": "24/1 EA CANS", "case_price": 39.60, "yield_per_case": 24.0, "cans_per_case": 24.0},
}

DEFAULT_BANQUET_LABOR_STANDARDS: Dict[str, Any] = {
    "corporate_labor_cap_pct": 7.0,
    "plated_guests_per_server": 20,
    "buffet_guests_per_server": 30,
    "reception_guests_per_server": 45,
    "guests_per_bartender": 85,
    "server_base_hourly_wage": 14.50,
    "captain_hourly_wage": 22.00,
    "bartender_hourly_wage": 16.00,
    "payroll_tax_benefit_load_pct": 18.0,
    "setup_teardown_buffer_hours": 2.5,
}


def calculate_gop_cushion_impact(corporate_budget_fc_pct: float, gop_cushion_pts: float, monthly_fb_revenue: float) -> Dict[str, Any]:
    bud = max(5.0, min(65.0, float(corporate_budget_fc_pct or 28.0)))
    cush = max(0.0, min(15.0, float(gop_cushion_pts if gop_cushion_pts is not None else 3.0)))
    target_fc = round(max(5.0, bud - cush), 2)
    m_rev = max(0.0, float(monthly_fb_revenue or 85000.0))
    m_gop = round(m_rev * (cush / 100.0), 2)
    return {"budget_fc_pct": round(bud, 2), "gop_cushion_pts": round(cush, 2), "operational_target_fc_pct": target_fc, "monthly_fb_revenue": round(m_rev, 2), "monthly_gop_added": m_gop, "annual_gop_added": round(m_gop * 12.0, 2)}


def is_ballroom_diagram_or_floorplan_page(page_text: str) -> bool:
    txt = str(page_text or "").strip()
    if not txt:
        return False
    low = txt.lower()
    if re.search(r"\b(?:serve\s+time|meal\s+cost|minimum\s+guarantee|food\s+&\s+beverage|preset\s+salad)\b", low):
        return False
    markers = [r"\bsocial\s+tables\b", r"\bfloor\s*plan\b", r"\broom\s+diagram\b", r"\bscale\s*:\s*1\s*(?:inch|\"|ft)\b", r"\bdance\s+floor\s+\d+\s*[x×]\s*\d+", r"\bstage\s+\d+\s*[x×]\s*\d+", r"\b(?:60|66|72)\s*(?:\"|in|inch)\s*rounds?\b", r"\bcrescent\s+rounds?\b", r"\bdiagram\s+approved\s+by\b", r"\bfire\s+marshal\s+capacity\b"]
    if sum(1 for pat in markers if re.search(pat, low)) >= 2:
        return True
    return ("diagram" in low or "floorplan" in low or "floor plan" in low) and ("menu" not in low)


def detect_all_day_beverage_break_package(raw_text: str, effective_guests: int = 0, duration_hours: float = 4.0) -> Dict[str, Any]:
    low = str(raw_text or "").lower()
    patterns = [
        (r"all[-\s]?day\s+(?:meeting\s+)?beverage\s+(?:package|service|station|break)", "All-Day Beverage Package (8-Hr)", 2.2, 1.6),
        (r"continuous\s+(?:coffee|beverage|refreshment)", "Continuous Coffee & Soda Service", 2.0, 1.5),
        (r"half[-\s]?day\s+beverage\s+(?:package|service|break)", "Half-Day Beverage Break", 1.2, 1.0),
        (r"(?:am|morning|pm|afternoon)\s+(?:coffee|beverage|refreshment)\s+break", "AM/PM Refreshment & Coffee Break", 1.0, 1.0),
        (r"assorted\s+(?:canned\s+)?sodas?\s*(?:,|&|and)\s*bottled\s+waters?", "Meeting Soda & Bottled Water Station", 1.5, 0.5),
        (r"freshly\s+brewed\s+regular\s*(?:,|&|and)\s*decaf(?:feinated)?\s+coffee", "Banquet Coffee & Hot Tea Station", 0.5, 1.25),
    ]
    for pat, lbl, s_m, c_m in patterns:
        m = re.search(pat, low)
        if m:
            g = max(0, int(effective_guests or 0))
            return {"detected": True, "package_label": lbl, "matched_phrase": m.group(0), "guests": g, "duration_hours": round(float(duration_hours or 4.0), 1), "est_soda_water_units": int(math.ceil(g * s_m)), "est_coffee_cups": int(math.ceil(g * c_m))}
    return {"detected": False, "package_label": "", "matched_phrase": "", "guests": 0, "duration_hours": 0.0, "est_soda_water_units": 0, "est_coffee_cups": 0}


def process_stow_and_know_beo_memory_radar(
    db_data: Dict[str, Any],
    parsed_beos: List[Dict[str, Any]],
    ref_date: Optional[datetime] = None,
    auto_prune_days: int = 45,
    commit_memory: bool = False,
    allow_past_backfill: bool = False,
) -> Dict[str, Any]:
    """
    Smart 'Stow & Know' Auto-Memory & Walked-BEO Backfill Engine (v9.8.2):
      1) Upcoming / Today BEOs (`ev_dt >= today_dt`): Always active — routed to Live 14-Day Event Horizon AND forward Purchasing POs.
      2) Never-Before-Seen Past BEOs (`ev_dt < today_dt` and `bno not in vault`) when `allow_past_backfill=True`:
         Treated as `📥 LATE / WALKED BACKFILL` — accepted into BEO Memory, MTD Revenue/COGS Telemetry, Banquet Waste Logger, and Fireline inspection,
         while kept OUT of `active_future_beos` so past walked pop-up BEOs NEVER trigger duplicate forward purveyor POs!
      3) Already-Stored Past BEOs (`ev_dt < today_dt` and `bno in vault`):
         Silently quarantined in `skipped_past_beos` so re-dropping an old weekly email packet after vacation never double-counts or pollutes Purchasing.
    """
    today_dt = (ref_date or datetime.now()).replace(hour=0, minute=0, second=0, microsecond=0)
    prune_cutoff = today_dt - timedelta(days=max(14, int(auto_prune_days or 45)))
    vault: Dict[str, Dict[str, Any]] = db_data.setdefault("beo_memory_vault", {})
    pruned_ids: List[str] = []
    for k_id, v_rec in list(vault.items()):
        if parse_event_datetime(str(v_rec.get("event_date", "")), "6:00 PM").replace(hour=0, minute=0, second=0, microsecond=0) < prune_cutoff:
            pruned_ids.append(k_id)
            vault.pop(k_id, None)

    skipped_past, backfilled_past, active_future, all_accepted, delta_rows, unchanged_beos = [], [], [], [], [], []
    new_cnt = popup_cnt = rev_cnt = backfill_cnt = 0
    for pb in parsed_beos:
        bno = str(pb.get("beo_number", "UNKNOWN")).strip()
        if not bno or bno == "UNKNOWN":
            continue
        ev_dt = parse_event_datetime(str(pb.get("event_date", "")), str(pb.get("serve_time_str", "6:00 PM"))).replace(hour=0, minute=0, second=0, microsecond=0)
        prev = vault.get(bno)
        cov = int(pb.get("effective_guests", 0) or pb.get("guaranteed_guests", 0) or 0)
        tm_s, rm_s = str(pb.get("serve_time_str", "6:00 PM")), str(pb.get("room_name", "Ballroom"))
        diets = sorted(d["badge"] for d in pb.get("dietary_flags", []))
        pp = round(float(pb.get("net_food_price_per_person", 0.0) or pb.get("price_per_person", 0.0) or 0.0), 2)
        menu_sig = "|".join(sorted(str(x).strip().lower() for x in pb.get("menu_lines", [])[:20]))

        if ev_dt < today_dt:
            if allow_past_backfill and prev is None:
                backfill_cnt += 1
                backfilled_past.append(pb)
                all_accepted.append(pb)
                delta_rows.append({
                    "Status": "📥 WALKED BACKFILL",
                    "BEO #": f"#{bno}",
                    "Date": pb.get("short_date") or ev_dt.strftime("%m/%d/%y"),
                    "Event": pb.get("event_name", "Banquet Event"),
                    "Covers Δ": f"0 ➔ {cov} ({cov:+d})",
                    "What Changed": f"Historical backfill ({tm_s} • {rm_s}) — Logged to MTD Telemetry & Waste Logger (Excluded from Forward POs)",
                })
                if commit_memory:
                    vault[bno] = {"beo_number": bno, "event_name": pb.get("event_name", "Banquet Event"), "event_date": pb.get("event_date", ""), "short_date": pb.get("short_date", ""), "serve_time_str": tm_s, "room_name": rm_s, "service_style": pb.get("service_style", "Banquet Event"), "covers": cov, "price_pp": pp, "dietary_badges": diets, "menu_sig": menu_sig, "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M"), "is_backfill": True}
            else:
                skipped_past.append({"beo_number": bno, "event_name": pb.get("event_name", "Banquet Event"), "short_date": pb.get("short_date") or ev_dt.strftime("%m/%d/%y"), "already_in_vault": prev is not None})
            continue

        active_future.append(pb)
        all_accepted.append(pb)
        hrs_away = (ev_dt - today_dt).total_seconds() / 3600.0 + 18.0
        if prev is None:
            is_pop = hrs_away <= 72.0
            popup_cnt += (1 if is_pop else 0)
            new_cnt += (0 if is_pop else 1)
            delta_rows.append({"Status": "⚡ <72h POP-UP" if is_pop else "🆕 NEW BEO", "BEO #": f"#{bno}", "Date": pb.get("short_date") or ev_dt.strftime("%m/%d/%y"), "Event": pb.get("event_name", "Banquet Event"), "Covers Δ": f"0 ➔ {cov} ({cov:+d})", "What Changed": f"First upload ({tm_s} • {rm_s})" + (f" • Dietary: {', '.join(diets)}" if diets else "")})
        else:
            diffs = []
            old_cov = int(prev.get("covers", 0))
            if cov != old_cov:
                diffs.append(f"Covers {old_cov} ➔ {cov} ({cov - old_cov:+d})")
            if tm_s != prev.get("serve_time_str", tm_s):
                diffs.append(f"Serve {prev.get('serve_time_str')} ➔ {tm_s}")
            if rm_s != prev.get("room_name", rm_s):
                diffs.append(f"Room {prev.get('room_name')} ➔ {rm_s}")
            if diets != sorted(prev.get("dietary_badges", [])):
                diffs.append(f"Dietary ➔ {', '.join(diets) or 'None'}")
            if abs(pp - float(prev.get("price_pp", pp))) >= 0.25:
                diffs.append(f"Price/Guest ${float(prev.get('price_pp', 0)):.2f} ➔ ${pp:.2f}")
            if menu_sig != prev.get("menu_sig", menu_sig):
                diffs.append("Menu Lines Updated")
            if diffs:
                rev_cnt += 1
                delta_rows.append({"Status": "🔄 REVISED", "BEO #": f"#{bno}", "Date": pb.get("short_date") or ev_dt.strftime("%m/%d/%y"), "Event": pb.get("event_name", "Banquet Event"), "Covers Δ": f"{old_cov} ➔ {cov} ({cov - old_cov:+d})", "What Changed": " • ".join(diffs)})
            else:
                unchanged_beos.append(f"#{bno}")
        if commit_memory:
            vault[bno] = {"beo_number": bno, "event_name": pb.get("event_name", "Banquet Event"), "event_date": pb.get("event_date", ""), "short_date": pb.get("short_date", ""), "serve_time_str": tm_s, "room_name": rm_s, "service_style": pb.get("service_style", "Banquet Event"), "covers": cov, "price_pp": pp, "dietary_badges": diets, "menu_sig": menu_sig, "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M")}

    if commit_memory and (active_future or backfilled_past):
        pipe_by_id = {str(x.get("beo_number")): x for x in db_data.setdefault("beo_pipeline", [])}
        for pb in (active_future + backfilled_past):
            if not pb.get("is_no_food_beo"):
                bno = str(pb["beo_number"])
                is_bf = pb in backfilled_past
                pipe_by_id[bno] = {"beo_number": bno, "event_name": pb.get("event_name", "Banquet Event"), "event_date": pb.get("event_date", ""), "serve_time_str": pb.get("serve_time_str", "6:00 PM"), "room_name": pb.get("room_name", "Ballroom"), "service_style": pb.get("service_style", "Banquet Event"), "guaranteed_guests": int(pb.get("effective_guests", 0) or pb.get("guaranteed_guests", 0)), "price_per_person": float(pb.get("net_food_price_per_person", 0.0) or pb.get("price_per_person", 0.0)), "av_revenue": float(pb.get("av_total_revenue", 0.0)), "status": "Backfilled MTD" if is_bf else "Definite", "dietary_badges": [d["badge"] for d in pb.get("dietary_flags", [])], "is_archived": False}
        db_data["beo_pipeline"] = list(pipe_by_id.values())

    return {
        "active_future_beos": active_future,
        "backfilled_past_beos": backfilled_past,
        "all_accepted_beos": all_accepted,
        "skipped_past_beos": skipped_past,
        "pruned_expired_ids": pruned_ids,
        "delta_rows": delta_rows,
        "new_count": new_cnt,
        "popup_count": popup_cnt,
        "revised_count": rev_cnt,
        "backfill_count": backfill_cnt,
        "unchanged_beos": unchanged_beos,
        "unchanged_count": len(unchanged_beos),
        "vault_total_stored": len(vault),
    }


def _strip_spreadsheet_emojis(text: Any) -> str:
    s = re.sub(r"[🔥✅🛎️🍽️🍳📌🚨⚠️🆕🔄⚡🥂🍸📦🧺☕🥤🥖🍋🧤🥡🏢👑🏦👨‍🍳]", "", str(text if text is not None else ""))
    return re.sub(r"\s{2,}", " ", s).strip()


def classify_sigmalens_empty_packet_reason(
    raw_parsed_packet: List[Dict[str, Any]],
    stow_rep: Dict[str, Any],
    raw_text: str = "",
) -> Dict[str, str]:
    """
    Distinguishes WHY SigmaLens™ returned 0 active BEOs after an upload so the UI NEVER falsely
    blames 'Already Stored in BEO Memory' when a PDF actually failed to parse or lacked valid BEO headers!
    Returns `{"kind": ..., "message": ...}` where `kind` is one of:
      - "none" (no upload / empty input)
      - "already_in_memory" (every extracted BEO is a past event already stored in `beo_memory_vault`)
      - "past_skipped" (past events skipped, not all previously in vault)
      - "parse_failed" (text extracted, but no valid BEO numbers/headers recognized)
    """
    if not str(raw_text or "").strip():
        return {"kind": "none", "message": ""}

    skipped_past = list((stow_rep or {}).get("skipped_past_beos") or [])
    accepted = list((stow_rep or {}).get("all_accepted_beos") or [])
    if accepted:
        return {"kind": "active", "message": ""}

    already_stored = [x for x in skipped_past if bool(x.get("already_in_vault"))]
    if skipped_past and len(already_stored) == len(skipped_past):
        nums = [f"#{x['beo_number']}" for x in already_stored if x.get("beo_number")]
        dates = list(dict.fromkeys(str(x.get("short_date") or "") for x in already_stored if x.get("short_date")))
        date_range = f" ({dates[0]} – {dates[-1]})" if len(dates) > 1 else (f" ({dates[0]})" if dates else "")
        preview_nums = ", ".join(nums[:6]) + (f" (+{len(nums) - 6} more)" if len(nums) > 6 else "")
        return {
            "kind": "already_in_memory",
            "message": (
                f"🛡️ **Already Stored in BEO Memory ({len(already_stored)} Past Event(s){date_range}):** "
                f"`{preview_nums}` — Every event in this packet occurred in the past and is already logged in PlateSigma™ Memory, "
                "so it was automatically skipped to protect your forward Order Guides & MTD Telemetry from double-counting."
            ),
        }

    if skipped_past:
        return {
            "kind": "past_skipped",
            "message": (
                f"📅 **Past BEO Packet Skipped ({len(skipped_past)} Event(s)):** "
                "All extracted events occurred prior to today and were kept out of forward Purchasing."
            ),
        }

    # Neither accepted nor skipped-as-past -> genuinely failed to parse valid BEOs (never blame memory!)
    return {
        "kind": "parse_failed",
        "message": (
            "⚠️ **Unable to Parse BEO Events From This File:** "
            "Text was read from the upload, but no valid Delphi BEO numbers (`BEO #: ...`) or event headers were recognized. "
            "Check that the PDF isn't an image-only scan, floorplan diagram, or non-BEO document."
        ),
    }


def build_clean_printable_fireline_excel_bytes(report_title: str, subtitle: str, fireline_rows: List[Dict[str, Any]], advance_alerts: Optional[List[Dict[str, Any]]] = None) -> bytes:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "The Fireline"
    hdr_dark, sub_dark = PatternFill("solid", fgColor="111827"), PatternFill("solid", fgColor="1F2937")
    zebra, white, ready_fill = PatternFill("solid", fgColor="F8FAFC"), PatternFill("solid", fgColor="FFFFFF"), PatternFill("solid", fgColor="FEF3C7")
    f_title, f_sub = Font(name="Calibri", size=14, bold=True, color="FFFFFF"), Font(name="Calibri", size=10, italic=True, color="E5E7EB")
    f_hdr, f_body, f_bold = Font(name="Calibri", size=11, bold=True, color="FFFFFF"), Font(name="Calibri", size=11, color="111827"), Font(name="Calibri", size=11, bold=True, color="111827")
    f_chk, f_foot = Font(name="Calibri", size=14, bold=True, color="111827"), Font(name="Calibri", size=9, italic=True, color="4B5563")
    thin = Side(style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    cols = ["Check", "Fire Time", "Countdown", "Station", "Dish / Action", "Timing Basis", "Target Temp / Spec"]
    widths = [8, 12, 16, 18, 42, 30, 38]
    ncols = len(cols)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    ws.cell(1, 1, _strip_spreadsheet_emojis(report_title)).font = f_title
    ws.cell(2, 1, _strip_spreadsheet_emojis(subtitle)).font = f_sub
    for r_i in (1, 2):
        ws.row_dimensions[r_i].height = 24 if r_i == 1 else 20
        for c_i in range(1, ncols + 1):
            ws.cell(r_i, c_i).fill = hdr_dark
            ws.cell(r_i, c_i).alignment = Alignment(vertical="center", horizontal="left")
    ws.row_dimensions[4].height = 26
    for c_i, c_nm in enumerate(cols, 1):
        cl = ws.cell(4, c_i, c_nm)
        cl.font, cl.fill, cl.border = f_hdr, sub_dark, bdr
        cl.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(c_i)].width = widths[c_i - 1]
    for idx, rw in enumerate(fireline_rows):
        r_num = 5 + idx
        chk_sym = "☑" if bool(rw.get("✅ Done", rw.get("Done", False))) else "☐"
        act_c, spec_c, bas_c = _strip_spreadsheet_emojis(rw.get("Dish / Action", "")), _strip_spreadsheet_emojis(rw.get("Target Temp / Spec", "")), _strip_spreadsheet_emojis(rw.get("Cook / Timing Basis", ""))
        cnt_c, st_c, tm_c = _strip_spreadsheet_emojis(rw.get("Countdown", "")), _strip_spreadsheet_emojis(rw.get("Station", "")), _strip_spreadsheet_emojis(rw.get("Fire Time", ""))
        is_hi = ("READY" in cnt_c.upper()) or ("SERVE" in cnt_c.upper())
        max_l = max(1, math.ceil(len(act_c) / 38.0), math.ceil(len(spec_c) / 34.0), math.ceil(len(bas_c) / 27.0))
        ws.row_dimensions[r_num].height = max(30, min(56, 18 * max_l + 10))
        r_fill = ready_fill if is_hi else (zebra if idx % 2 == 1 else white)
        for c_i, val in enumerate([chk_sym, tm_c, cnt_c, st_c, act_c, bas_c, spec_c], 1):
            cl = ws.cell(r_num, c_i, val)
            cl.fill, cl.border = r_fill, bdr
            cl.font = f_chk if c_i == 1 else (f_bold if is_hi else f_body)
            cl.alignment = Alignment(vertical="center", horizontal="center" if c_i <= 3 else "left", wrap_text=(c_i > 1))
    foot_r = 6 + len(fireline_rows)
    ws.merge_cells(start_row=foot_r, start_column=1, end_row=foot_r, end_column=ncols)
    ws.cell(foot_r, 1, LEGAL_FOOTER_FULL).font = f_foot
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    buf_out = io.BytesIO()
    wb.save(buf_out)
    return buf_out.getvalue()


def get_default_waste_logger_unit_for_beo(parsed_beo: Optional[Dict[str, Any]]) -> str:
    return "🍽️ Individual Plates / Portions" if (parsed_beo and "plated" in str(parsed_beo.get("service_style", "")).lower()) else "🍳 Hotel Pans (0.25 Step)"


def ensure_bc_staples_config(db_data: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
    s = db_data.setdefault("settings", {})
    deleted_keys = set(s.get("bc_staples_deleted_keys") or [])
    cfg = s.get("bc_staples_config")
    if not isinstance(cfg, dict):
        cfg = json.loads(json.dumps({k: v for k, v in DEFAULT_BC_STAPLES_CONFIG.items() if k not in deleted_keys}))
    else:
        for k, v in DEFAULT_BC_STAPLES_CONFIG.items():
            if k in deleted_keys:
                cfg.pop(k, None)
                continue
            cfg.setdefault(k, json.loads(json.dumps(v)))
            for sk, sv in v.items():
                cfg[k].setdefault(sk, sv)
            # Upgrade legacy bread_butter 80.0 -> 120.0 to match 120/EA pack if untouched
            if k == "bread_butter" and float(cfg[k].get("yield_per_case", 0) or 0) == 80.0 and "120" in str(cfg[k].get("pack_size_str", "")):
                cfg[k]["yield_per_case"] = 120.0
                cfg[k]["covers_per_case"] = 120.0

    # Normalize icon + clean label + yield_per_case across all built-in & custom staples
    for k, ic in cfg.items():
        if not isinstance(ic, dict):
            continue
        raw_lbl = str(ic.get("label", k)).strip()
        cur_ic = str(ic.get("icon", "")).strip()
        if not cur_ic:
            matched_em = next((em for em in BC_STAPLE_ICON_OPTIONS if raw_lbl.startswith(em)), "📦")
            cur_ic = matched_em
        for em in BC_STAPLE_ICON_OPTIONS:
            if raw_lbl.startswith(em):
                raw_lbl = raw_lbl[len(em):].strip()
                break
        ic["icon"] = cur_ic
        ic["label"] = raw_lbl or k
        if str(ic.get("trigger_rule", "")).strip() == "SigmaTree™ Sterno Cans":
            ic["trigger_rule"] = "Buffet Chafers (Fireline)"
        ic.setdefault("trigger_rule", "All Banquet Covers")
        if "yield_per_case" not in ic or float(ic.get("yield_per_case", 0) or 0) <= 0:
            legacy_y = (
                ic.get("covers_per_case")
                or ic.get("units_per_case")
                or ic.get("bar_covers_per_case")
                or ic.get("boxes_per_case")
                or ic.get("cans_per_case")
                or 50.0
            )
            ic["yield_per_case"] = max(1.0, float(legacy_y or 50.0))
        ic.setdefault("vendor", "US Foods")
        ic.setdefault("sku", f"BC-STAPLE-{re.sub(r'[^A-Z0-9]+', '', k.upper())[:10] or 'CUSTOM'}")
        ic.setdefault("gl_code", "7100-01")
        ic.setdefault("gl_bucket", "COGS - Food")
        ic.setdefault("pack_size_str", f"{int(ic['yield_per_case'])}/EA CS")
        ic.setdefault("case_price", 25.0)
        ic.setdefault("enabled", True)

    s["bc_staples_config"] = cfg
    return cfg


def ensure_bc_custom_trigger_rules(db_data: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
    s = db_data.setdefault("settings", {})
    rules = s.get("bc_custom_trigger_rules")
    if not isinstance(rules, dict):
        rules = {}
    s["bc_custom_trigger_rules"] = rules
    return rules


def get_all_bc_trigger_rule_names(db_data: Dict[str, Any]) -> List[str]:
    custom_rules = ensure_bc_custom_trigger_rules(db_data)
    out = list(BC_STAPLE_TRIGGER_RULES)
    for r_nm in sorted(custom_rules.keys()):
        if r_nm not in out:
            out.append(r_nm)
    return out


def save_bc_custom_trigger_rule(
    db_data: Dict[str, Any],
    *,
    rule_name: str,
    scope: str = "All Banquet Covers",
    keywords: str = "",
    multiplier: float = 1.0,
    unit_label: str = "units",
) -> str:
    rules = ensure_bc_custom_trigger_rules(db_data)
    clean_nm = str(rule_name or "").strip()
    if not clean_nm:
        raise ValueError("Trigger Rule Name cannot be blank.")
    clean_scope = scope if scope in BC_STAPLE_CUSTOM_RULE_SCOPES else "All Banquet Covers"
    clean_kw = ", ".join(k.strip() for k in str(keywords or "").split(",") if k.strip())
    mult_v = max(0.05, round(float(multiplier or 1.0), 3))
    u_lbl = str(unit_label or "units").strip() or "units"
    rules[clean_nm] = {
        "rule_name": clean_nm,
        "scope": clean_scope,
        "keywords": clean_kw,
        "multiplier": mult_v,
        "unit_label": u_lbl,
    }
    return clean_nm


def delete_bc_custom_trigger_rule(db_data: Dict[str, Any], rule_name: str) -> bool:
    rules = ensure_bc_custom_trigger_rules(db_data)
    if rule_name in rules:
        rules.pop(rule_name, None)
        cfg = ensure_bc_staples_config(db_data)
        for ic in cfg.values():
            if isinstance(ic, dict) and ic.get("trigger_rule") == rule_name:
                ic["trigger_rule"] = "All Banquet Covers"
        return True
    return False


def add_custom_bc_staple(
    db_data: Dict[str, Any],
    *,
    label: str,
    icon: str = "📦",
    trigger_rule: str = "All Banquet Covers",
    vendor: str = "US Foods",
    gl_code: str = "7100-01",
    gl_bucket: str = "COGS - Food",
    pack_size_str: str = "100/EA CS",
    yield_per_case: float = 100.0,
    case_price: float = 30.0,
) -> str:
    cfg = ensure_bc_staples_config(db_data)
    clean_lbl = str(label or "Custom Banquet Staple").strip()
    slug = re.sub(r"[^a-z0-9]+", "_", clean_lbl.lower()).strip("_")[:24] or "custom_staple"
    key_out = slug
    idx_n = 2
    while key_out in cfg:
        key_out = f"{slug}_{idx_n}"
        idx_n += 1
    cfg[key_out] = {
        "enabled": True,
        "icon": icon if icon in BC_STAPLE_ICON_OPTIONS else "📦",
        "label": clean_lbl,
        "trigger_rule": trigger_rule if trigger_rule in get_all_bc_trigger_rule_names(db_data) else "All Banquet Covers",
        "vendor": str(vendor or "US Foods").strip(),
        "sku": f"BC-CUST-{re.sub(r'[^A-Z0-9]+', '', key_out.upper())[:8]}",
        "gl_code": str(gl_code or "7100-01").strip(),
        "gl_bucket": str(gl_bucket or "COGS - Food").strip(),
        "pack_size_str": str(pack_size_str or f"{int(yield_per_case)}/EA CS").strip(),
        "case_price": round(max(0.0, float(case_price or 0.0)), 2),
        "yield_per_case": max(1.0, float(yield_per_case or 1.0)),
    }
    del_list = [x for x in (db_data.setdefault("settings", {}).get("bc_staples_deleted_keys") or []) if x != key_out]
    db_data["settings"]["bc_staples_deleted_keys"] = del_list
    return key_out


def delete_bc_staple(db_data: Dict[str, Any], staple_key: str) -> bool:
    cfg = ensure_bc_staples_config(db_data)
    if staple_key in cfg:
        cfg.pop(staple_key, None)
        del_keys = list(db_data.setdefault("settings", {}).get("bc_staples_deleted_keys") or [])
        if staple_key not in del_keys:
            del_keys.append(staple_key)
        db_data["settings"]["bc_staples_deleted_keys"] = del_keys
        return True
    return False


def compute_banquet_catering_staples_matrix(
    db_data: Dict[str, Any],
    parsed_beos: List[Dict[str, Any]],
    existing_po_ingredient_names: Optional[set] = None,
) -> Dict[str, Any]:
    cfg = ensure_bc_staples_config(db_data)
    food_beos = [b for b in (parsed_beos or []) if not b.get("is_no_food_beo")]
    tot_cov = sum(int(b.get("effective_guests", 0) or b.get("guaranteed_guests", 0) or 0) for b in food_beos)
    pb_cov = sum(int(b.get("effective_guests", 0) or 0) for b in food_beos if any(k in str(b.get("service_style", "")).lower() for k in ["plated", "buffet"]))
    bar_cov = sum(int(b.get("effective_guests", 0) or 0) for b in (parsed_beos or []) if str(b.get("beverage_summary", {}).get("bar_type", "None")) not in ("None", ""))
    box_cov = sum(int(b.get("effective_guests", 0) or 0) for b in food_beos if bool(b.get("is_boxed_or_grab_go", False)) or any(k in " ".join(b.get("menu_lines", [])).lower() for k in ["boxed lunch", "box lunch", "grab & go", "grab and go"]))
    coffee_cups = soda_units = 0
    for b in (parsed_beos or []):
        ad = b.get("all_day_bev_package") or detect_all_day_beverage_break_package("\n".join(b.get("menu_lines", [])), int(b.get("effective_guests", 0) or 0), float(b.get("event_duration_hours", 3.0) or 3.0))
        if ad.get("detected"):
            coffee_cups += int(ad.get("est_coffee_cups", 0))
            soda_units += int(ad.get("est_soda_water_units", 0))
        elif str(b.get("beverage_summary", {}).get("bar_type", "")) == "Coffee/Non-Alc":
            g = int(b.get("effective_guests", 0) or 0)
            coffee_cups += g
            soda_units += int(math.ceil(g * 0.75))
    if coffee_cups == 0 and tot_cov > 0:
        coffee_cups = int(math.ceil(tot_cov * 0.45))

    sterno_cans_total = 0
    sterno_chafers_total = 0
    sterno_buffets_total = 0
    sterno_beo_hits = 0
    for b in (parsed_beos or []):
        if not b.get("is_no_food_beo"):
            st_ev = evaluate_beo_sterno_from_sigmatree(db_data, b)
            if st_ev["total_sterno_cans"] > 0:
                sterno_cans_total += int(st_ev["total_sterno_cans"])
                sterno_chafers_total += int(st_ev["active_chafers"])
                sterno_buffets_total += int(st_ev["buffet_count"])
                sterno_beo_hits += 1

    if "sterno_fuel" in cfg:
        st_ing_v = get_ingredient_obj(db_data, sku=str(cfg["sterno_fuel"].get("sku", "USF-NF-901")))
        if st_ing_v:
            cfg["sterno_fuel"]["sku"] = str(st_ing_v.get("sku", "USF-NF-901"))
            cfg["sterno_fuel"]["vendor"] = str(st_ing_v.get("vendor", cfg["sterno_fuel"]["vendor"]))
            if float(st_ing_v.get("price", 0.0) or 0.0) > 0:
                cfg["sterno_fuel"]["case_price"] = round(float(st_ing_v["price"]), 2)
            _, _gl_st_c, _gl_st_b = resolve_birchstreet_gl(st_ing_v, db_data.get("settings", {}).get("birchstreet_gl_table") or db_data.get("settings", {}).get("birchstreet_gl_map"))
            cfg["sterno_fuel"]["gl_code"] = _gl_st_c
            cfg["sterno_fuel"]["gl_bucket"] = _gl_st_b

    # Double-Order Guard for Banquet Dinner Rolls & Butter:
    # Check if any BEO recipe already pulls dinner rolls / banquet rolls into the PO!
    roll_keywords = ("dinner roll", "banquet roll", "parker house", "brioche roll", "assorted roll", "yeast roll", "bread & butter", "bread and butter")
    po_has_bread_rolls = False
    if existing_po_ingredient_names:
        for nm_ing in existing_po_ingredient_names:
            if any(rk in str(nm_ing).lower() for rk in roll_keywords):
                po_has_bread_rolls = True
                break

    beo_tags = [f"#{b.get('beo_number')}" for b in (parsed_beos or []) if b.get("beo_number")]
    active_beo_cnt = len(food_beos) or len(parsed_beos or [])
    matrix_rows, po_lines = [], []

    for k, ic in cfg.items():
        if not isinstance(ic, dict):
            continue
        en = bool(ic.get("enabled", True))
        icon_s = str(ic.get("icon", "📦") or "📦")
        clean_lbl = str(ic.get("label", k))
        disp_lbl = f"{icon_s} {clean_lbl}".strip()
        rule = str(ic.get("trigger_rule", "All Banquet Covers"))
        cap = max(1.0, float(ic.get("yield_per_case", 50.0) or 50.0))

        if rule == "Coffee / Tea Servings":
            need, u_lbl, basis = float(coffee_cups), "coffee/tea servings", f"{coffee_cups} coffee/tea/creamer servings"
        elif rule == "All-Day Break Drinks":
            need, u_lbl, basis = float(soda_units), "cans/bottles", f"All-Day / Break Beverage Packages ({soda_units} drinks)"
        elif rule == "Plated & Buffet Covers":
            need, u_lbl, basis = float(pb_cov), "covers", f"{pb_cov} Plated & Buffet meal covers"
        elif rule == "Hosted / Cash Bar Covers":
            need, u_lbl, basis = float(bar_cov), "bar covers", f"{bar_cov} Hosted/Cash Bar covers"
        elif rule == "Boxed-Lunch Covers":
            need, u_lbl, basis = float(box_cov), "boxed lunches", f"{box_cov} Boxed-Lunch / Grab-and-Go covers"
        elif rule in ("Buffet Chafers (Fireline)", "SigmaTree™ Sterno Cans"):
            need, u_lbl = float(sterno_cans_total), "Sterno cans"
            basis = (
                f"Fireline Buffet Mode: {sterno_beo_hits} BEO(s) • {sterno_buffets_total} buffet(s) • {sterno_chafers_total} chafer(s) × 2 cans"
                if sterno_cans_total > 0
                else "0 Buffet Chafers Active (Toggle Plate ⇄ Buffet in The Fireline)"
            )
        elif rule == "Fixed Qty per BEO":
            need, u_lbl, basis = float(active_beo_cnt * cap), "units", f"1 Case per Active BEO ({active_beo_cnt} BEOs)"
        elif rule in ensure_bc_custom_trigger_rules(db_data):
            cr_def = ensure_bc_custom_trigger_rules(db_data)[rule]
            c_scope = str(cr_def.get("scope", "All Banquet Covers"))
            c_mult = max(0.05, float(cr_def.get("multiplier", 1.0) or 1.0))
            c_ulbl = str(cr_def.get("unit_label", "units") or "units")
            c_kws = [kw.strip().lower() for kw in str(cr_def.get("keywords", "")).split(",") if kw.strip()]
            matched_beos_cr = []
            for b_c in (parsed_beos or []):
                st_c = str(b_c.get("service_style", "")).lower()
                is_nf_c = bool(b_c.get("is_no_food_beo", False))
                bar_t_c = str(b_c.get("beverage_summary", {}).get("bar_type", "None"))
                if c_scope == "All Banquet Covers":
                    if not is_nf_c:
                        matched_beos_cr.append(b_c)
                elif c_scope == "Plated Only":
                    if not is_nf_c and "plated" in st_c:
                        matched_beos_cr.append(b_c)
                elif c_scope == "Buffet Only":
                    if not is_nf_c and ("buffet" in st_c or "carving" in st_c or "action" in st_c):
                        matched_beos_cr.append(b_c)
                elif c_scope == "Reception / Hors d'Oeuvres Only":
                    if not is_nf_c and ("reception" in st_c or "hors" in st_c):
                        matched_beos_cr.append(b_c)
                elif c_scope == "Hosted / Cash Bar Only":
                    if bar_t_c not in ("None", "", "Coffee/Non-Alc"):
                        matched_beos_cr.append(b_c)
                elif c_scope == "BEO Keyword Match":
                    blob_c = " ".join([
                        str(b_c.get("event_name", "")),
                        str(b_c.get("service_style", "")),
                        str(b_c.get("room_name", "")),
                        " ".join(str(ml) for ml in (b_c.get("menu_lines") or [])),
                    ]).lower()
                    if c_kws and any(kw in blob_c for kw in c_kws):
                        matched_beos_cr.append(b_c)
                elif c_scope == "Fixed Qty per BEO":
                    matched_beos_cr.append(b_c)

            if c_scope == "Fixed Qty per BEO":
                need = float(len(matched_beos_cr)) * c_mult
                u_lbl = c_ulbl
                basis = f"Custom Rule '{rule}': {len(matched_beos_cr)} BEO(s) × {c_mult:g} {c_ulbl}/BEO"
            else:
                m_covs = sum(int(x.get("effective_guests", 0) or x.get("guaranteed_guests", 0) or 0) for x in matched_beos_cr)
                need = float(m_covs) * c_mult
                u_lbl = c_ulbl
                kw_note = f" [{', '.join(c_kws[:3])}]" if (c_scope == "BEO Keyword Match" and c_kws) else ""
                basis = f"Custom Rule '{rule}' ({c_scope}{kw_note}): {m_covs} covers × {c_mult:g}"
        else:
            need, u_lbl, basis = float(tot_cov), "banquet covers", f"{tot_cov} total banquet covers"

        # Prevent double-ordering Dinner Rolls if a mapped BEO recipe ALREADY pulls rolls onto the Master PO!
        if k == "bread_butter" and po_has_bread_rolls:
            need = 0.0
            basis = "✅ Already Ordered via BEO Recipe PO (Double-Order Blocked)"

        cs = int(math.ceil(need / cap)) if (en and need > 0) else 0
        prc = float(ic.get("case_price", 25.0) or 25.0)
        ext = round(cs * prc, 2)
        matrix_rows.append({
            "Key": k,
            "Include on PO": en,
            "Icon": icon_s,
            "B&C Staple Item": clean_lbl,
            "Trigger Rule": rule,
            "Yield / Case (XX per)": int(round(cap)),
            "Purveyor": ic["vendor"],
            "GL Code": ic["gl_code"],
            "P&L Bucket": ic["gl_bucket"],
            "Calculated Event Need": f"{int(math.ceil(need))} {u_lbl}",
            "Pack / Yield": ic["pack_size_str"],
            "Cases to Order": cs,
            "Case Price ($)": prc,
            "Est. PO ($)": ext,
            "Auto-Trigger Basis": basis,
        })
        if en and cs > 0:
            po_lines.append({
                "OS&E Item": disp_lbl,
                "SKU": ic["sku"],
                "BirchStreet ID": f"BS-{ic['gl_code']}",
                "Purveyor": ic["vendor"],
                "Family": "Banquet & Catering Staples",
                "BirchStreet GL": ic["gl_code"],
                "P&L Bucket": ic["gl_bucket"],
                "Pack/Size": ic["pack_size_str"],
                "Event Usage": int(math.ceil(need)),
                "Usage Unit": u_lbl,
                "Unit Cost ($)": round(prc / cap, 4),
                "Event OS&E ($)": ext,
                "Order Cases": float(cs),
                "Covers": tot_cov,
                "Case Price ($)": prc,
                "Est. PO ($)": ext,
                "Status": "✅ B&C Staples Matrix",
                "Used In BEOs List": beo_tags[:8],
                "Basis": basis,
            })

    return {
        "matrix_rows": matrix_rows,
        "po_lines": po_lines,
        "total_staples_po_dollars": round(sum(x["Est. PO ($)"] for x in po_lines), 2),
        "coffee_cups_needed": coffee_cups,
        "soda_units_needed": soda_units,
        "boxed_covers": box_cov,
        "sterno_cans_needed": sterno_cans_total,
        "sterno_chafers_needed": sterno_chafers_total,
        "bread_double_order_blocked": po_has_bread_rolls,
    }


def ensure_purveyor_directory(db_data: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
    s = db_data.setdefault("settings", {})
    tax_m_chk = s.get("purveyor_tax_matrix") if isinstance(s.get("purveyor_tax_matrix"), dict) else {}
    is_sb = ("grand meridian" in str(s.get("property_name", "")).lower()) or ("Heartland Prime Meats" in tax_m_chk) or any(i.get("vendor") == "Heartland Prime Meats" for i in db_data.get("ingredients", []))
    base_template = {}
    for k, v in DEFAULT_PURVEYOR_DIRECTORY.items():
        if is_sb and k == "Tulsa Beef":
            hv = json.loads(json.dumps(v))
            hv["rep_contact"] = "Heartland Prime Cut Shop"
            base_template["Heartland Prime Meats"] = hv
        else:
            base_template[k] = json.loads(json.dumps(v))
    p_dir = s.get("purveyor_directory")
    if not isinstance(p_dir, dict) or not p_dir:
        p_dir = base_template
    else:
        if is_sb and "Tulsa Beef" in p_dir:
            p_dir.pop("Tulsa Beef", None)
        for k, v in base_template.items():
            p_dir.setdefault(k, v)
    tax_m = s.setdefault("purveyor_tax_matrix", json.loads(json.dumps(DEFAULT_PURVEYOR_TAX_MATRIX)))
    for v_nm, t_vals in tax_m.items():
        if v_nm not in p_dir:
            p_dir[v_nm] = {"vendor_type": "Custom Purveyor", "food_tax_pct": float(t_vals.get("food_tax_pct", 0.0)), "non_food_tax_pct": float(t_vals.get("non_food_tax_pct", 8.517)), "delivery_days": "Mon–Fri", "cutoff_time": "3:00 PM", "min_order_dollars": 0.0, "default_gpo_status": "🥬 Local / Specialty Exempt", "rep_contact": "", "is_archived": False}
        else:
            tax_m[v_nm] = {"food_tax_pct": float(p_dir[v_nm].get("food_tax_pct", 0.0)), "non_food_tax_pct": float(p_dir[v_nm].get("non_food_tax_pct", 8.517))}
    s["purveyor_directory"] = p_dir
    return p_dir


def get_dynamic_purveyor_options(db_data: Dict[str, Any], include_archived: bool = False) -> List[str]:
    p_dir = ensure_purveyor_directory(db_data)
    names = [nm for nm, meta in p_dir.items() if include_archived or not bool(meta.get("is_archived", False))]
    for ing in db_data.get("ingredients", []):
        v = str(ing.get("vendor", "")).strip()
        if v and v not in names and (include_archived or not bool(p_dir.get(v, {}).get("is_archived", False))):
            names.append(v)
    return names or list(PURVEYOR_OPTIONS)


def evaluate_po_purveyor_delivery_minimums(db_data: Dict[str, Any], po_rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    p_dir = ensure_purveyor_directory(db_data)
    by_v: Dict[str, float] = {}
    for rw in (po_rows or []):
        vn = str(rw.get("Purveyor", "")).strip()
        if vn:
            by_v[vn] = round(by_v.get(vn, 0.0) + float(rw.get("Est. PO ($)", 0.0) or 0.0), 2)
    out = []
    for vn, sub_d in sorted(by_v.items()):
        meta = p_dir.get(vn) or {}
        min_d = float(meta.get("min_order_dollars", 0.0) or 0.0)
        if min_d > 0 and sub_d < min_d:
            out.append({"purveyor": vn, "po_subtotal": sub_d, "min_order_dollars": min_d, "shortfall_dollars": round(min_d - sub_d, 2), "delivery_days": meta.get("delivery_days", "Scheduled"), "cutoff_time": meta.get("cutoff_time", "3:00 PM")})
    return out


def transcribe_bare_chef_shorthand_recipe(db_data: Dict[str, Any], raw_shorthand: str, default_outlet: str = "Banquets") -> Dict[str, Any]:
    txt = str(raw_shorthand or "").strip()
    if not txt:
        return {"ok": False, "reason": "Enter or paste bare recipe text to transcribe."}
    _raw_split = txt.splitlines()
    _tr_blocks: List[List[str]] = []
    _tb_cur: List[str] = []
    for _rl in _raw_split:
        if _rl.strip():
            _tb_cur.append(_rl.strip())
        elif _tb_cur:
            _tr_blocks.append(_tb_cur)
            _tb_cur = []
    if _tb_cur:
        _tr_blocks.append(_tb_cur)

    raw_lines = [ln.strip() for ln in _raw_split if ln.strip()]
    _tr_line_blk: List[int] = [bi for bi, blk in enumerate(_tr_blocks) for _ in blk]
    title_line = raw_lines[0]
    is_house_prep, batch_qty, batch_unit, portions = False, 1.0, "qt", 1
    explicit_tier_tr: Optional[int] = None
    explicit_yld_tr = False
    m_yld = re.search(r"(?:[-–—•|]|\b)(?:yields?|makes?)\s*(\d+(?:\.\d+)?)\s*(qt|quarts?|gal|gallons?|oz|fl\s*oz|lb|lbs|cup|cups|L|liter)\b", title_line, re.IGNORECASE)
    m_srv = re.search(r"(?:[-–—•|]|\b)(?:serves?|portions?|yields?)\s*(\d+)\s*(?:portions?|servings?|covers?|guests?)?\b", txt, re.IGNORECASE)
    if m_yld:
        is_house_prep, batch_qty, explicit_yld_tr = True, float(m_yld.group(1)), True
        u_r = m_yld.group(2).lower()
        batch_unit = "qt" if u_r.startswith("q") else ("gal" if u_r.startswith("g") else ("lb" if u_r.startswith("l") and "it" not in u_r else ("fl oz" if "fl" in u_r else ("cup" if u_r.startswith("c") else "oz"))))
        title_line = title_line[:m_yld.start()].strip(" -–—•|:")
    elif m_srv:
        portions = max(1, int(m_srv.group(1)))
        if m_srv.start() < len(title_line):
            title_line = re.sub(r"(?:[-–—•|]|\b)(?:serves?|portions?|yields?)\s*\d+.*$", "", title_line, flags=re.IGNORECASE).strip(" -–—•|:")

    qty_re = re.compile(r"^(?:\d+(?:\s+\d+/\d+|\.\d+|/\d+)?|[¼½¾⅓⅔⅛⅜⅝⅞]|a\s+pinch|pinch|dash|to\s+taste)\s*(?:lbs?|pounds?|oz|fl\s*oz|ounces?|g|grams?|kg|qt|quarts?|pt|pints?|gal|gallons?|cups?|tbsp|tablespoons?|tsp|teaspoons?|cans?|#10\s*cans?|btls?|bottles?|cloves?|bunche?s?|bnch|sprigs?|heads?|hd|stalks?|ribs?|ears?|sticks?|loafs?|loaves|sleeves?|sheets?|each|ea|pinch(?:es)?|dash(?:es)?)?\b", re.IGNORECASE)
    verb_re = re.compile(r"^(?:preheat|heat|simmer|boil|sear|roast|bake|grill|whisk|fold|stir|combine|mix|blend|add|pour|mount|season|chill|cool|hold|serve|garnish|plate|reduce|braise|fry|deep[-\s]?fry|saute|sauté|marinate|toss|let\s+rest|rest)\b", re.IGNORECASE)
    expanded_ings, method_sents = [], []
    for _li, bl in enumerate(raw_lines[1:], 1):
        c_bl = bl.lstrip("•*- ").strip()
        m_t_tr = re.match(r"^(?:(?:menu\s*)?tier\s*|t\s*)?([23])\s*(?:[-–—:(].*)?$", c_bl, re.IGNORECASE)
        if m_t_tr and _li <= 2:
            explicit_tier_tr = int(m_t_tr.group(1))
            is_house_prep = (explicit_tier_tr == 2)
            continue
        if re.match(r"^(?:yields?|serves?|portions?)\s*[:=]?\s*\d+", c_bl, re.IGNORECASE):
            continue
        if re.match(r"^(?:ingredients?|execution|method|directions?|instructions?|prep(?:\s*steps?)?|procedure|steps?|recipe)\s*:?\s*$", c_bl, re.IGNORECASE):
            continue
        if len(_tr_blocks) >= 3 and _li < len(_tr_line_blk) and _tr_line_blk[_li] >= 2 and expanded_ings:
            for sent in re.split(r"(?<=[.!?;])\s+", c_bl):
                s_c = re.sub(r"^\d+[\).\s]+", "", sent.strip())
                if s_c:
                    method_sents.append(s_c[0].upper() + s_c[1:] + ("" if s_c.endswith((".", "!")) else "."))
            continue
        c_parts = [p.strip() for p in c_bl.split(",") if p.strip()]
        if len(c_parts) >= 2 and sum(1 for p in c_parts if qty_re.match(p)) >= max(2, len(c_parts) - 1) and not verb_re.match(c_bl):
            for cp in c_parts:
                cp = re.sub(r"^(?:a\s+)?pinch\s+(?:of\s+)?", "0.125 tsp ", cp, flags=re.IGNORECASE)
                cp = re.sub(r"^(?:a\s+)?dash\s+(?:of\s+)?", "0.25 tsp ", cp, flags=re.IGNORECASE)
                cp = re.sub(r"^(\d+(?:\.\d+)?)\s+cans?\s+", r"\1 lb ", cp, flags=re.IGNORECASE)
                expanded_ings.append(cp)
        elif qty_re.match(c_bl) and not verb_re.match(c_bl):
            c_ln = re.sub(r"^(?:a\s+)?pinch\s+(?:of\s+)?", "0.125 tsp ", c_bl, flags=re.IGNORECASE)
            c_ln = re.sub(r"^(\d+(?:\.\d+)?)\s+cans?\s+", r"\1 lb ", c_ln, flags=re.IGNORECASE)
            expanded_ings.append(c_ln)
        else:
            for sent in re.split(r"(?<=[.!?;])\s+", c_bl):
                s_c = re.sub(r"^\d+[\).\s]+", "", sent.strip())
                if s_c:
                    method_sents.append(s_c[0].upper() + s_c[1:] + ("" if s_c.endswith((".", "!")) else "."))
    numbered_steps = "\n".join(f"{i}. {s}" for i, s in enumerate(method_sents, 1))
    cook_m = sum(int(m.group(1)) for m in re.finditer(r"\b(\d{1,3})\s*(?:min|mins|minutes)\b", " ".join(method_sents), re.IGNORECASE)) or (15 if is_house_prep else 25)
    _tier_hdr_ln = f"Tier {explicit_tier_tr}" if explicit_tier_tr in (2, 3) else ("Tier 2" if is_house_prep else f"Portions: {portions}")
    norm_txt = "\n".join([title_line, _tier_hdr_ln, ""] + expanded_ings + (["", numbered_steps] if numbered_steps else []))
    pm = parse_and_convert_recipe_to_master(norm_txt, db_data, source_filename=title_line)
    res_items = pm.get("items", [])
    for idx_i, st_it in enumerate(res_items):
        r_src = expanded_ings[idx_i] if idx_i < len(expanded_ings) else str(st_it.get("raw_line", ""))
        if re.search(r"\bdrained\b", r_src, re.IGNORECASE):
            st_it["is_drained"] = True
        if re.search(r"\b(?:fried|deep[-\s]?fry|breaded)\b", r_src, re.IGNORECASE):
            st_it["is_fried"] = True
    pm.update({
        "ok": len(res_items) > 0,
        "title": title_line.strip() or pm.get("title", "Transcribed Chef Spec"),
        "recipe_name": title_line.strip() or pm.get("title", "Transcribed Chef Spec"),
        "outlet": default_outlet or pm.get("outlet", "Banquets"),
        "is_sub_recipe": (explicit_tier_tr == 2) if explicit_tier_tr in (2, 3) else (is_house_prep or bool(pm.get("is_sub_recipe", False))),
        "is_house_prep_detected": (explicit_tier_tr == 2) if explicit_tier_tr in (2, 3) else is_house_prep,
        "batch_yield_qty": batch_qty if explicit_yld_tr else pm.get("batch_yield_qty", batch_qty),
        "batch_yield_unit": batch_unit if explicit_yld_tr else pm.get("batch_yield_unit", batch_unit),
        "base_portions": portions,
        "cook_time_mins": min(240, max(0, cook_m)),
        "prep_notes": numbered_steps or pm.get("prep_notes", ""),
        "numbered_execution_steps": numbered_steps or pm.get("prep_notes", ""),
        "normalized_text_preview": norm_txt,
    })
    return pm


_DIST_SHORTHAND_NOISE_PHRASES: List[str] = [
    r"\bRED\s+PLASTIC\b",
    r"\bSHELF\s+STABLE\b",
    r"\bOIL\s+BROWNED\b",
    r"\bBANQUET\s+GOLD\s+TIER\b",
    r"\bBANQUET\s+TIER\b",
    r"\bKENTUCKY\s+STRAIGHT\b",
    r"\bBAR\s+MIX\b",
    r"\bCARBONATED\s+BAR\b",
    r"\bBAR\s+CALL\b",
    r"\bDIAMOND\s+CRYSTAL\b",
    r"\bCURVED\s+SLICED\b",
    r"\bDELI[- ]FACED\b",
    r"\bSHEET\s+PAN\s+LAYOUT\b",
    r"\bLAID\s+OUT\b",
    r"\bFAT[- ]FREE\b",
    r"\bTHAW\s*&\s*SERVE\b",
    r"\bPILLOW\s+PACK\b",
    r"\bPRE[- ]PROOFED\b",
    r"\bSHELL\s+OFF\b",
    r"\bQUARTER\s+WHEEL\b",
    r"\bSINGLE[- ]LOBE\b",
    r"\bCENTER[- ]CUT\b",
]
_DIST_SHORTHAND_NOISE_WORDS = {
    "TFF", "REF", "FRZ", "FROZEN", "PLASTIC", "TUB", "PAIL", "BAG", "BOX", "CAN", "JAR", "JUG",
    "BTL", "BOTTLE", "CASE", "CS", "BULK", "BAKERY", "RTU", "FANCY", "IQF", "CVP", "HWP",
    "BAR", "HOUSE", "LOAF", "BRINED", "CONCENTRATE", "SKINLESS", "COUNT", "FLAT",
    "SS", "CUP", "TRAY", "CARTON", "QT", "BANQUET", "TIER", "CALL", "SNACK", "IF",
    "SIEVE", "PASTEURIZED", "CANNED", "PORTION", "COOKED", "RAW", "DRINK",
}
_DIST_PROTEIN_HEAD_FIRST = {"TURKEY", "CHICKEN", "TILAPIA", "PORK", "BEEF", "LAMB", "VEAL", "DUCK", "SHRIMP"}


def humanize_distributor_name_to_chef_shorthand(raw_name: str) -> str:
    """
    Converts ALL-CAPS distributor invoice strings (e.g. 'MAYONNAISE, EXTRA HEAVY RED PLASTIC SHELF STABLE',
    'OIL, CANOLA TFF SALAD', 'SALT, KOSHER COARSE DIAMOND CRYSTAL') into clean, readable chef shorthand
    while leaving normal mixed-case chef names 100% untouched!
    """
    s = str(raw_name or "").strip()
    if not s:
        return ""
    letters = [ch for ch in s if ch.isalpha()]
    if len(letters) < 4 or not all(ch.isupper() for ch in letters):
        return s

    work = s
    for pat in _DIST_SHORTHAND_NOISE_PHRASES:
        work = re.sub(pat, " ", work, flags=re.IGNORECASE)
    work = re.sub(
        r'(?i)(?:^|\s)\d*(?:\.\d+)?(?:\s*[-/]\s*\d*(?:\.\d+)?)?\s*(?:OZ|LB|LBS|ML|L|GAL|GA|QT|CT|PK|EA|%|IN|")(?=\s|,|$)',
        " ",
        work,
    )
    work = re.sub(r'(?:^|\s)\d+(?:[-/]\d+)?(?:\.\d+)?(?=\s|,|$)', " ", work)

    def _clean_toks(chunk: str) -> List[str]:
        out_t: List[str] = []
        for raw_t in re.split(r"[\s,]+", chunk.strip()):
            t = raw_t.strip(".,;:\"'()-")
            if not t or t in ("&", "/", "-"):
                continue
            if t.upper() in _DIST_SHORTHAND_NOISE_WORDS:
                continue
            out_t.append(t)
        return out_t

    if "," in work:
        head, tail = work.split(",", 1)
        head_toks = _clean_toks(head)
        tail_toks = _clean_toks(tail)
        head_low = {t.lower() for t in head_toks}
        tail_dedup = [t for t in tail_toks if t.lower() not in head_low]
        h0 = head_toks[0].upper() if head_toks else ""
        if h0 == "MIXER":
            ordered = tail_dedup[:3]
        elif h0 in ("BOURBON", "TEQUILA", "VODKA", "GIN", "RUM", "WHISKEY", "SCOTCH", "LIQUEUR"):
            ordered = tail_dedup[:3] if tail_dedup else head_toks
        elif h0 == "WINE":
            ordered = tail_dedup[:2] + head_toks
        elif h0 in _DIST_PROTEIN_HEAD_FIRST:
            ordered = head_toks + tail_dedup[:2]
        elif h0 in ("HAM", "BACON", "SAUSAGE"):
            ordered = tail_dedup[:2] + head_toks
        elif h0 == "ROAST" and len(head_toks) > 1 and head_toks[1].upper() == "BEEF":
            ordered = tail_dedup[:1] + head_toks
        elif h0 == "SALMON":
            ordered = tail_dedup[:1] + head_toks + tail_dedup[1:2]
        elif h0 == "PASTA":
            ordered = tail_dedup[:2] if tail_dedup else head_toks
        else:
            ordered = tail_dedup[:2] + head_toks
    else:
        ordered = _clean_toks(work)

    while ordered and ordered[0] == "&":
        ordered.pop(0)
    while ordered and ordered[-1] == "&":
        ordered.pop()

    cleaned = " ".join(ordered).strip() or s

    def _tc_word(w: str) -> str:
        if w.lower() in ("and", "of", "in", "with", "w/"):
            return w.lower()
        return "-".join(p.capitalize() for p in w.split("-"))

    return " ".join(_tc_word(w) for w in cleaned.split()) or s


def extract_clean_chef_label_from_line(raw_line: str, fallback: str = "") -> str:
    """
    Extracts the chef's own shorthand ingredient name from a raw SigmaStudio™ line
    (e.g. '8 cup Heavy Mayo' -> 'Heavy Mayo', '0.25 cup kosher salt (drained)' -> 'kosher salt'),
    so linking a line to a US Foods / Sysco SKU NEVER overwrites clean chef shorthand!
    """
    s = str(raw_line or "").strip()
    if "|" in s:
        s = s.split("|")[-1].strip()
    # Strip trailing `(drained)`, `(fried)`, `(drained, fried)` flags
    s = re.sub(r"\s*\((?:[^)]*(?:drained|fried)[^)]*)\)\s*$", "", s, flags=re.IGNORECASE).strip()
    # Strip leading quantity + optional unit
    s = re.sub(
        r"^(?:\d+\s+\d+/\d+|\d+/\d+|\d+(?:\.\d+)?|\.\d+)\s*"
        r"(?:fl\.?\s*oz|oz|ounces?|lbs?|pounds?|cups?|c\.?|tbsps?|tablespoons?|tsps?|teaspoons?|"
        r"qts?|quarts?|gals?|gallons?|pts?|pints?|ml|l|liters?|kg|g|grams?|each|ea|cans?|cloves?|"
        r"bunches?|heads?|sprigs?|pinch(?:es)?|dash(?:es)?|slices?|sheets?|pans?|sticks?|pkgs?|bags?|btls?|bottles?)?\b\s*",
        "",
        s,
        flags=re.IGNORECASE,
    ).strip(" -,:•")
    if s:
        return humanize_distributor_name_to_chef_shorthand(s)
    return humanize_distributor_name_to_chef_shorthand(fallback)


def get_recipe_item_chef_label(item: Dict[str, Any], ing_obj: Optional[Dict[str, Any]] = None) -> str:
    """
    Returns the chef-facing display name for a recipe line:
      1) Exact saved `item["chef_label"]` (when chef typed/kept custom shorthand)
      2) Clean humanized form of `item["name"]` (or linked `ing_obj["name"]`), turning legacy ALL-CAPS
         distributor jargon into readable kitchen wording while leaving mixed-case names untouched!
    """
    if item.get("type") == "Sub-Recipe":
        return str(item.get("name", "House Prep")).strip()
    c_lbl = str(item.get("chef_label") or "").strip()
    if c_lbl:
        return c_lbl
    raw_nm = str(item.get("name") or (ing_obj.get("name", "") if isinstance(ing_obj, dict) else "") or "Ingredient").strip()
    return humanize_distributor_name_to_chef_shorthand(raw_nm)


def format_recipe_to_shorthand_text(recipe_obj: Dict[str, Any], tier: str = "T3") -> str:
    """Converts any existing SigmaTree™ recipe (T2 or T3) into clean chef shorthand for SigmaStudio™ Split-Canvas."""
    nm = str(recipe_obj.get("name", "Untitled Recipe")).strip()
    if tier == "T2":
        header = f"{nm}\nTier 2"
    else:
        bp = max(1, int(recipe_obj.get("base_portions", 1) or 1))
        header = f"{nm}\nTier 3\nPortions: {bp}"

    ing_lines: List[str] = []
    for it in recipe_obj.get("items", []):
        q = float(it.get("qty", 1.0) or 1.0)
        u = str(it.get("unit", "oz") or "oz")
        inm = get_recipe_item_chef_label(it)
        flags = []
        if it.get("is_drained"):
            flags.append("drained")
        if it.get("is_fried"):
            flags.append("fried")
        fl_s = f" ({', '.join(flags)})" if flags else ""
        ing_lines.append(f"{q:g} {u} {inm}{fl_s}")

    notes = str(recipe_obj.get("prep_notes", "") or "").strip()
    parts = [header]
    if ing_lines:
        parts.append("\n".join(ing_lines))
    if notes:
        parts.append(notes)
    return "\n\n".join(parts)


def _classify_recipe_line_daypart_role(db_data: Dict[str, Any], item: Dict[str, Any]) -> str:
    """Classifies a T3 recipe component as 'protein', 'sauce', or 'other' for Lunch vs. Dinner daypart scaling."""
    it_type = str(item.get("type") or item.get("Type") or "")
    is_sub = (it_type == "Sub-Recipe") or ("Sub-Prep" in it_type)
    nm = str(item.get("name") or item.get("Component") or item.get("matched_name") or "").strip()
    low = nm.lower()

    SAUCE_CUES = ("sauce", "glaze", "gravy", "demi", "reduction", "reduc", "aioli", "dressing", "vinaigrette", "jus", "coulis", "compound butter", "creole butter", "hollandaise", "beurre", "salsa", "pesto", "chutney")
    PROTEIN_CUES = ("beef", "steak", "strip", "striploin", "sirloin", "ribeye", "filet", "tenderloin", "psmo", "prime rib", "short rib", "brisket", "chicken", "turkey", "duck", "pork", "salmon", "tilapia", "cod", "halibut", "mahi", "snapper", "trout", "tuna", "fish", "shrimp", "scallop", "crab", "lobster", "lamb", "veal", "burger", "patty")

    if is_sub:
        sub_o = next((s for s in db_data.get("sub_recipes", []) if s.get("name") == nm), None)
        s_cat = str(sub_o.get("category", "")).lower() if sub_o else ""
        if any(k in low for k in SAUCE_CUES) or s_cat in ("sauces", "dressings", "condiments"):
            return "sauce"
        if any(k in low for k in PROTEIN_CUES) and not any(k in low for k in ("rub", "seasoning", "blend", "base", "stock", "broth")):
            return "protein"
        return "other"

    sk = str(item.get("sku") or item.get("SKU") or "").strip()
    ing_o = get_ingredient_obj(db_data, ing_name=nm, sku=sk)
    dept = str(ing_o.get("department", "")).lower() if ing_o else ""
    fam = str(ing_o.get("canonical_family", "")).lower() if ing_o else ""
    if "center-of-plate" in dept or fam in ("beef", "poultry", "pork", "seafood & fish", "seafood", "lamb & veal"):
        return "protein"
    if any(k in low for k in SAUCE_CUES) or "sauce" in fam or "condiment" in fam:
        return "sauce"
    if any(k in low for k in PROTEIN_CUES) and not any(k in low for k in ("stock", "broth", "base", "bouillon", "rub", "seasoning")):
        return "protein"
    return "other"


def compute_t3_lunch_variant_metrics(
    db_data: Dict[str, Any],
    items_list: List[Dict[str, Any]],
    *,
    dinner_base_portions: int = 1,
    lunch_menu_price: float = 0.0,
    protein_scale_pct: float = 50.0,
    sauce_reduction_pct: float = 25.0,
    apply_fryer_oil: bool = True,
    division: str = "Food",
) -> Dict[str, Any]:
    """
    Computes live Lunch Daypart portion cost, Food Cost %, and scaled quantities from a single T3 Master Recipe:
      - Scales Protein lines by `protein_scale_pct` (e.g., 50% turns a 10 oz NY Strip into a 5 oz Lunch Strip).
      - Optionally trims Sauce/Glaze lines by `sauce_reduction_pct` (default 25% off -> 75% qty; 0% = unchanged).
      - Keeps all sides, starches, seasonings & garnishes at 100%!
    """
    bp = max(1, int(dinner_base_portions or 1))
    p_mult = max(0.1, min(2.0, float(protein_scale_pct or 50.0) / 100.0))
    s_mult = max(0.25, min(1.0, (100.0 - float(sauce_reduction_pct or 0.0)) / 100.0))

    lunch_batch_cost = 0.0
    lunch_items_scaled: List[Dict[str, Any]] = []
    protein_lines_scaled = 0
    sauce_lines_scaled = 0

    for raw_it in (items_list or []):
        if not isinstance(raw_it, dict):
            continue
        # Support both saved recipe item dicts AND Staging Table dicts!
        if "Smart-Matched Vault Component" in raw_it:
            comp_str = str(raw_it.get("Smart-Matched Vault Component") or "").strip()
            if not comp_str:
                continue
            q_v = float(raw_it.get("EP Qty", 0.0) or 0.0)
            u_v = str(raw_it.get("Unit", "oz") or "oz")
            p_lbl = str(raw_it.get("Prep Action") or "As-Is / Vault Trim Spec (100%)")
            p_pct = round(PREP_ACTION_MODIFIERS.get(p_lbl, 1.0) * 100.0, 1)
            is_dr = bool(raw_it.get("🥫 Drained?", False))
            is_fr = bool(raw_it.get("🍟 Fried?", False))
            if comp_str.startswith("Sub-Recipe: "):
                it = {"type": "Sub-Recipe", "name": comp_str.split("Sub-Recipe: ", 1)[1].strip(), "qty": q_v, "unit": u_v, "is_fried": False, "is_drained": False}
            elif comp_str.startswith("Ingredient: "):
                m_sk = re.search(r"\[([^\]]+)\]$", comp_str)
                sk_id = m_sk.group(1) if m_sk else ""
                inm = re.sub(r"\s*\[[^\]]+\]$", "", comp_str.split("Ingredient: ", 1)[1]).strip()
                it = {"type": "Ingredient", "name": inm, "sku": sk_id, "qty": q_v, "unit": u_v, "is_fried": is_fr, "is_drained": is_dr, "prep_yield_pct": p_pct}
            else:
                it = {"type": "Ingredient", "name": comp_str, "sku": "MISSING-SKU", "qty": q_v, "unit": u_v, "is_fried": is_fr, "is_drained": is_dr, "prep_yield_pct": p_pct}
        else:
            it = dict(raw_it)

        role = _classify_recipe_line_daypart_role(db_data, it)
        if role == "protein":
            mult = p_mult
            protein_lines_scaled += 1
        elif role == "sauce":
            mult = s_mult
            if s_mult < 0.999:
                sauce_lines_scaled += 1
        else:
            mult = 1.0

        scaled_q = round(float(it.get("qty", 0.0) or 0.0) * mult, 2)
        u_it = str(it.get("unit", "oz") or "oz")
        oz_it = scaled_q * UNIT_TO_OZ.get(u_it, 1.0)

        if it.get("type") == "Sub-Recipe":
            c_oz = get_sub_recipe_cost_per_oz(db_data, str(it.get("name", "")), True)
        else:
            eff_p = get_effective_line_prep_yield_pct(db_data, it)
            c_oz = get_ingredient_cost_per_oz(db_data, str(it.get("name", "")), True, sku=str(it.get("sku", "")), prep_yield_pct=eff_p)

        lunch_batch_cost += round(oz_it * c_oz, 2)
        sc_copy = dict(it)
        sc_copy["qty"] = scaled_q
        sc_copy["daypart_role"] = role
        sc_copy["daypart_multiplier"] = mult
        lunch_items_scaled.append(sc_copy)

    fry_l = get_recipe_fryer_oil_cost_and_oz(
        db_data, {"items": lunch_items_scaled}, scale_factor=1.0, apply_fryer_toggle=(bool(apply_fryer_oil) and division != "Beverage")
    )
    lunch_batch_cost = round(lunch_batch_cost + float(fry_l.get("cost_dollars", 0.0)), 2)
    lunch_portion_cost = round(lunch_batch_cost / bp, 2)
    l_sell = float(lunch_menu_price or 0.0)
    lunch_fc_pct = round((lunch_portion_cost / l_sell) * 100.0, 1) if l_sell > 0 else None

    return {
        "enabled": True,
        "lunch_menu_price": round(l_sell, 2),
        "protein_scale_pct": round(float(protein_scale_pct or 50.0), 1),
        "sauce_reduction_pct": round(float(sauce_reduction_pct or 0.0), 1),
        "lunch_batch_cost": lunch_batch_cost,
        "lunch_portion_cost": lunch_portion_cost,
        "lunch_fc_pct": lunch_fc_pct,
        "protein_lines_scaled": protein_lines_scaled,
        "sauce_lines_scaled": sauce_lines_scaled,
        "scaled_items": lunch_items_scaled,
    }


def build_sigmastudio_live_spec_preview(
    db_data: Dict[str, Any],
    raw_shorthand: str,
    default_outlet: str = "Banquets",
    source_filename: str = "",
) -> Dict[str, Any]:
    """
    Unified SigmaStudio™ Live Spec Preview Engine (Shared by BOTH The Recipe Book & Recipe Converter!):
      - Parses live-typed chef shorthand OR uploaded .xlsx/.docx/.pdf/.csv text.
      - Auto-links Pantry SKUs & T2 House Preps, computes live batch/portion cost & FC%,
        and returns a clean structured spec card payload for the Right Pane!
    """
    txt = str(raw_shorthand or "").strip()
    if not txt:
        return {
            "ok": False,
            "title": "New SigmaTree™ Recipe",
            "is_sub_recipe": False,
            "outlet": default_outlet,
            "division": "Food",
            "category": "Entrees",
            "base_portions": 1,
            "batch_yield_qty": 1.0,
            "batch_yield_unit": "qt",
            "current_menu_price": 24.0,
            "cook_time_mins": 0,
            "uses_chafer": False,
            "ingredient_rows": [],
            "execution_steps": [],
            "total_batch_cost": 0.0,
            "cost_per_portion": 0.0,
            "fc_pct": None,
            "unpriced_count": 0,
            "sub_prep_count": 0,
            "sku_count": 0,
            "raw_parsed": {},
        }

    # Prefer bare-shorthand transcriber when text looks like comma/prose shorthand, else full converter
    tr = transcribe_bare_chef_shorthand_recipe(db_data, txt, default_outlet=default_outlet)
    if tr.get("ok") and len(tr.get("items") or []) > 0:
        parsed = tr
    else:
        parsed = parse_and_convert_recipe_to_master(txt, db_data, source_filename=source_filename)

    items_raw = parsed.get("items") or []
    ing_rows: List[Dict[str, Any]] = []
    tot_cost = 0.0
    unpriced_cnt = 0
    sub_cnt = 0
    sku_cnt = 0

    for it in items_raw:
        q = float(it.get("qty", 0.0) or 0.0)
        u = str(it.get("unit", "oz") or "oz")
        oz_q = q * UNIT_TO_OZ.get(u, 1.0)
        is_sub_it = (it.get("match_type") == "Sub-Recipe") or (it.get("type") == "Sub-Recipe")
        if is_sub_it:
            sub_cnt += 1
            s_nm = str(it.get("matched_name") or it.get("name") or "House Prep").strip()
            c_oz = get_sub_recipe_cost_per_oz(db_data, s_nm, True)
            line_c = round(oz_q * c_oz, 2)
            tot_cost += line_c
            ing_rows.append({
                "Component": s_nm,
                "Type": "🥣 Sub-Prep",
                "SKU": "HOUSE-PREP",
                "Qty": f"{q:g} {u}",
                "Cost ($)": line_c,
                "Status": "✅ Linked",
            })
        else:
            sku_cnt += 1
            sk_s = str(it.get("matched_sku") or it.get("sku") or "").strip()
            nm_s = str(it.get("matched_name") or it.get("clean_ingredient") or it.get("name") or "Ingredient").strip()
            ing_o = get_ingredient_obj(db_data, ing_name=nm_s, sku=sk_s)
            if ing_o:
                sk_s = str(ing_o.get("sku", sk_s))
                nm_s = str(ing_o.get("name", nm_s))
                p_y = get_effective_line_prep_yield_pct(db_data, it)
                c_oz = get_ingredient_cost_per_oz(db_data, nm_s, True, sku=sk_s, prep_yield_pct=p_y)
                line_c = round(oz_q * c_oz, 2)
                tot_cost += line_c
                is_m, is_z, _, _ = is_missing_or_unpriced_ing(ing_o)
                if is_m or is_z:
                    unpriced_cnt += 1
                    st_lbl = "⚠️ $0 SKU"
                else:
                    st_lbl = "✅ Priced"
            else:
                line_c = 0.0
                unpriced_cnt += 1
                sk_s = sk_s or "UNLINKED"
                st_lbl = "⚠️ Unlinked"
            ing_rows.append({
                "Component": nm_s,
                "Type": "🥫 Pantry SKU",
                "SKU": sk_s,
                "Qty": f"{q:g} {u}",
                "Cost ($)": line_c,
                "Status": st_lbl,
            })

    is_sub = bool(parsed.get("is_sub_recipe", False))
    bp = max(1, int(parsed.get("base_portions", 1) or 1))
    sell_p = float(parsed.get("current_menu_price", 24.0) or 0.0)
    tot_cost = round(tot_cost, 2)
    cost_pp = round(tot_cost / bp, 2) if not is_sub else tot_cost
    fc_pct = round((cost_pp / sell_p) * 100.0, 1) if (not is_sub and sell_p > 0) else None

    raw_steps = str(parsed.get("numbered_execution_steps") or parsed.get("prep_notes") or "").strip()
    _hdr_skip = re.compile(r"^(?:\d+[.)]\s*)?(?:ingredients?|execution|method|directions?|instructions?|prep|procedure|steps?|recipe)\s*:?\s*$", re.IGNORECASE)
    steps_list = [ln.strip() for ln in raw_steps.splitlines() if ln.strip() and not _hdr_skip.match(ln.strip())]
    alg_info = detect_recipe_big9_allergens(db_data, ing_rows)

    return {
        "ok": len(ing_rows) > 0,
        "allergens": alg_info["allergens"],
        "allergen_sources": alg_info.get("allergen_sources", {}),
        "contains_label": alg_info["contains_label"],
        "contains_detail": alg_info.get("contains_detail", ""),
        "title": str(parsed.get("title") or "Untitled Recipe").strip(),
        "is_sub_recipe": is_sub,
        "outlet": str(parsed.get("outlet") or default_outlet),
        "division": str(parsed.get("division") or "Food"),
        "category": str(parsed.get("category") or "Entrees"),
        "base_portions": bp,
        "batch_yield_qty": float(parsed.get("batch_yield_qty", 1.0) or 1.0),
        "batch_yield_unit": str(parsed.get("batch_yield_unit", "qt") or "qt"),
        "auto_yield_label": str(parsed.get("auto_yield_label", "") or "") if bool(parsed.get("is_sub_recipe", False)) else "",
        "reduction_label": str(parsed.get("reduction_label", "") or "") if bool(parsed.get("is_sub_recipe", False)) else "",
        "current_menu_price": sell_p,
        "cook_time_mins": int(parsed.get("cook_time_mins", 0) or 0),
        "uses_chafer": bool(parsed.get("uses_chafer", False)),
        "ingredient_rows": ing_rows,
        "execution_steps": steps_list,
        "total_batch_cost": tot_cost,
        "cost_per_portion": cost_pp,
        "cost_per_oz": (
            round(tot_cost / max(0.01, float(parsed.get("batch_yield_qty", 1.0) or 1.0) * UNIT_TO_OZ.get(str(parsed.get("batch_yield_unit", "oz") or "oz"), 1.0)), 3)
            if is_sub
            else None
        ),
        "cost_unit_label": ("ea" if str(parsed.get("batch_yield_unit", "oz") or "oz").lower() in ("each", "ea") else "oz"),
        "fc_pct": fc_pct,
        "unpriced_count": unpriced_cnt,
        "sub_prep_count": sub_cnt,
        "sku_count": sku_cnt,
        "raw_parsed": parsed,
    }


SIGMASTUDIO_SCRIBING_HELP: str = (
    "SIGMASTUDIO™ 4-BLOCK SCRIBING FORMAT:\n"
    "1. Dish / Recipe Name (Line 1)\n"
    "2. Menu Tier: 2 or 3 (Line 2 — e.g. '2' / 'Tier 2' = House Prep Batch, '3' / 'Tier 3' = Menu Dish)\n"
    "   — Skip a line —\n"
    "3. Ingredients (one per line or comma-separated; add 'drained' or 'fried' if needed)\n"
    "   — Skip a line —\n"
    "4. Prep Steps (natural sentences or numbered lines — auto-numbered cleanly!)\n\n"
    "Batch Yield auto-calculates from your ingredients below — adjust Yield, Portion Size, or Nesting anytime!"
)


def build_sigmastudio_preview_from_stage_rows(
    db_data: Dict[str, Any],
    stage_records: List[Dict[str, Any]],
    *,
    title: str,
    is_sub_recipe: bool,
    outlet: str = "Banquets",
    division: str = "Food",
    category: str = "Entrees",
    base_portions: int = 1,
    batch_yield_qty: float = 1.0,
    batch_yield_unit: str = "qt",
    current_menu_price: float = 0.0,
    cook_time_mins: int = 0,
    uses_chafer: bool = False,
    execution_steps: Optional[List[str]] = None,
    apply_fryer_oil: bool = True,
    lunch_variant_cfg: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Syncs the bottom Staging Table (`edited_stage`) directly into the top-right
    SigmaStudio™ Live Costed Spec Card — reflecting every swapped SKU, T2 House Prep link,
    `✅ Accept SKU?` checkbox, Qty/Unit/Prep Yield edit, and live Fryer Oil cost!
    """
    ing_rows: List[Dict[str, Any]] = []
    tot_cost = 0.0
    unpriced_cnt = 0
    sub_cnt = 0
    sku_cnt = 0
    mock_items: List[Dict[str, Any]] = []

    for srw in (stage_records or []):
        comp_str = str(srw.get("Smart-Matched Vault Component") or "").strip()
        if not comp_str:
            continue
        q_v = float(srw.get("EP Qty", 0.0) or 0.0)
        u_v = str(srw.get("Unit", "oz") or "oz")
        p_lbl = str(srw.get("Prep Action") or "As-Is / Vault Trim Spec (100%)")
        p_pct = round(PREP_ACTION_MODIFIERS.get(p_lbl, 1.0) * 100.0, 1)
        is_acc = bool(srw.get("✅ Accept SKU?", False))
        is_dr = bool(srw.get("🥫 Drained?", False))
        is_fr = bool(srw.get("🍟 Fried?", False))
        oz_v = q_v * UNIT_TO_OZ.get(u_v, 1.0)

        if comp_str.startswith("Sub-Recipe: "):
            sub_cnt += 1
            snm = comp_str.split("Sub-Recipe: ", 1)[1].strip()
            c_oz = get_sub_recipe_cost_per_oz(db_data, snm, True)
            line_c = round(oz_v * c_oz, 2)
            tot_cost += line_c
            st_lbl = "✅ Verified" if is_acc else "⏳ Review"
            ing_rows.append({
                "Component": snm,
                "Type": "🥣 Sub-Prep",
                "SKU": "HOUSE-PREP",
                "Qty": f"{q_v:g} {u_v}",
                "Cost ($)": line_c,
                "Status": st_lbl,
            })
            mock_items.append({"type": "Sub-Recipe", "name": snm, "qty": q_v, "unit": u_v, "is_fried": False})
        elif comp_str.startswith("Ingredient: "):
            sku_cnt += 1
            m_sk = re.search(r"\[([^\]]+)\]$", comp_str)
            sk_id = m_sk.group(1) if m_sk else ""
            inm = re.sub(r"\s*\[[^\]]+\]$", "", comp_str.split("Ingredient: ", 1)[1]).strip()
            ing_o = get_ingredient_obj(db_data, ing_name=inm, sku=sk_id)
            _eff_p = get_effective_line_prep_yield_pct(db_data, {"type": "Ingredient", "prep_yield_pct": p_pct, "is_drained": is_dr})
            c_oz = get_ingredient_cost_per_oz(db_data, inm, True, sku=sk_id, prep_yield_pct=_eff_p)
            line_c = round(oz_v * c_oz, 2)
            tot_cost += line_c
            is_m, is_z, _, _ = is_missing_or_unpriced_ing(ing_o) if ing_o else (True, True, "", "")
            if is_m or is_z:
                unpriced_cnt += 1
                st_lbl = "⚠️ $0 SKU"
            else:
                st_lbl = "✅ Verified" if is_acc else "⏳ Review"
            _raw_chef_ln = str(srw.get("Original Recipe Line") or "").strip()
            _chef_disp = (
                extract_clean_chef_label_from_line(_raw_chef_ln, fallback=inm)
                if _raw_chef_ln
                else humanize_distributor_name_to_chef_shorthand(inm)
            )
            ing_rows.append({
                "Component": _chef_disp,
                "Type": "🥫 Pantry SKU",
                "SKU": sk_id or "LINKED",
                "Qty": f"{q_v:g} {u_v}",
                "Cost ($)": line_c,
                "Status": st_lbl,
            })
            mock_items.append({"type": "Ingredient", "name": inm, "qty": q_v, "unit": u_v, "is_fried": False if division == "Beverage" else is_fr})
        else:
            sku_cnt += 1
            unpriced_cnt += 1
            ing_rows.append({
                "Component": comp_str,
                "Type": "🥫 Pantry SKU",
                "SKU": "MISSING-SKU",
                "Qty": f"{q_v:g} {u_v}",
                "Cost ($)": 0.0,
                "Status": "⚠️ Unlinked",
            })

    fry_d = get_recipe_fryer_oil_cost_and_oz(db_data, {"items": mock_items}, scale_factor=1.0, apply_fryer_toggle=bool(apply_fryer_oil))
    tot_cost = round(tot_cost + float(fry_d.get("cost_dollars", 0.0)), 2)
    bp = max(1, int(base_portions or 1))
    cost_pp = round(tot_cost / bp, 2) if not is_sub_recipe else tot_cost
    sell_p = float(current_menu_price or 0.0)
    fc_pct = round((cost_pp / sell_p) * 100.0, 1) if (not is_sub_recipe and sell_p > 0) else None

    alg_stage = detect_recipe_big9_allergens(db_data, ing_rows)
    _hdr_skip_s = re.compile(r"^(?:\d+[.)]\s*)?(?:ingredients?|execution|method|directions?|instructions?|prep|procedure|steps?|recipe)\s*:?\s*$", re.IGNORECASE)
    clean_exec_s = [s.strip() for s in (execution_steps or []) if str(s).strip() and not _hdr_skip_s.match(str(s).strip())]
    _t2_auto_s = (
        compute_t2_auto_batch_yield(stage_records, prep_notes="\n".join(clean_exec_s), title=title)
        if (is_sub_recipe and stage_records)
        else {"auto_yield_label": "", "reduction_label": ""}
    )
    _by_q_s = max(0.01, float(batch_yield_qty or 1.0))
    _by_u_s = str(batch_yield_unit or "oz").strip().lower()
    _by_oz_s = _by_q_s * UNIT_TO_OZ.get(_by_u_s, 1.0)
    _unit_cost_s = round(tot_cost / max(0.01, _by_q_s if _by_u_s in ("each", "ea") else _by_oz_s), 3) if is_sub_recipe else None
    _unit_lbl_s = "ea" if _by_u_s in ("each", "ea") else "oz"
    _lunch_metrics_s = None
    if (not is_sub_recipe) and isinstance(lunch_variant_cfg, dict) and lunch_variant_cfg.get("enabled"):
        _lunch_metrics_s = compute_t3_lunch_variant_metrics(
            db_data,
            stage_records,
            dinner_base_portions=bp,
            lunch_menu_price=float(lunch_variant_cfg.get("lunch_menu_price", 0.0) or 0.0),
            protein_scale_pct=float(lunch_variant_cfg.get("protein_scale_pct", 50.0) or 50.0),
            sauce_reduction_pct=float(lunch_variant_cfg.get("sauce_reduction_pct", 25.0) or 0.0),
            apply_fryer_oil=bool(apply_fryer_oil),
            division=division,
        )
    return {
        "ok": len(ing_rows) > 0,
        "allergens": alg_stage["allergens"],
        "allergen_sources": alg_stage.get("allergen_sources", {}),
        "contains_label": alg_stage["contains_label"],
        "contains_detail": alg_stage.get("contains_detail", ""),
        "title": str(title or "Untitled Recipe").strip(),
        "is_sub_recipe": bool(is_sub_recipe),
        "outlet": str(outlet or "Banquets"),
        "division": str(division or "Food"),
        "category": str(category or "Entrees"),
        "base_portions": bp,
        "batch_yield_qty": float(batch_yield_qty or 1.0),
        "batch_yield_unit": str(batch_yield_unit or "qt"),
        "auto_yield_label": _t2_auto_s["auto_yield_label"] if is_sub_recipe else "",
        "reduction_label": _t2_auto_s["reduction_label"] if is_sub_recipe else "",
        "current_menu_price": sell_p,
        "cook_time_mins": int(cook_time_mins or 0),
        "uses_chafer": bool(uses_chafer),
        "ingredient_rows": ing_rows,
        "execution_steps": clean_exec_s,
        "total_batch_cost": tot_cost,
        "cost_per_portion": cost_pp,
        "cost_per_oz": _unit_cost_s,
        "cost_unit_label": _unit_lbl_s,
        "lunch_variant": _lunch_metrics_s,
        "fc_pct": fc_pct,
        "unpriced_count": unpriced_cnt,
        "sub_prep_count": sub_cnt,
        "sku_count": sku_cnt,
    }


def build_saved_recipe_link_overrides(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
) -> Dict[str, str]:
    """
    Maps each generated shorthand line from `format_recipe_to_shorthand_text(recipe_obj)`
    to its exact saved Vault SKU (`Ingredient: Name [SKU]`) or T2 House Prep (`Sub-Recipe: Name`)
    so opening an existing recipe in SigmaStudio™ Edit Mode preserves 100% of saved links!
    """
    ovr: Dict[str, str] = {}
    for it in (recipe_obj.get("items") or []):
        q = float(it.get("qty", 1.0) or 1.0)
        u = str(it.get("unit", "oz") or "oz")
        orig_nm = str(it.get("name", "Ingredient")).strip()
        disp_nm = get_recipe_item_chef_label(it)
        flags = []
        if it.get("is_drained"):
            flags.append("drained")
        if it.get("is_fried"):
            flags.append("fried")
        fl_s = f" ({', '.join(flags)})" if flags else ""
        raw_ln = f"{q:g} {u} {disp_nm}{fl_s}"
        if it.get("type") == "Sub-Recipe":
            ovr[raw_ln] = f"Sub-Recipe: {orig_nm}"
        else:
            sk = str(it.get("sku", "") or "").strip()
            ing_o = get_ingredient_obj(db_data, ing_name=orig_nm, sku=sk)
            if ing_o:
                ovr[raw_ln] = f"Ingredient: {ing_o['name']} [{ing_o['sku']}]"
            elif sk:
                ovr[raw_ln] = f"Ingredient: {orig_nm} [{sk}]"
    return ovr


def build_saved_recipe_read_spec_preview(
    db_data: Dict[str, Any],
    recipe_obj: Dict[str, Any],
    *,
    tier: str = "T3",
    scale_factor: float = 1.0,
    target_portions: Optional[int] = None,
    target_batch_qty: Optional[float] = None,
    use_lunch_variant: bool = False,
    apply_fryer_oil: bool = True,
) -> Dict[str, Any]:
    """
    Builds a crisp, live-scaled SigmaStudio™ Spec Card payload directly from a saved Vault recipe
    for The Recipe Book's Read & Scale View (identical visual language to SigmaStudio™!).
    """
    is_sub = (tier == "T2")
    sf = max(0.0001, float(scale_factor or 1.0))
    div = str(recipe_obj.get("division") or ("Beverage" if is_beverage_recipe(recipe_obj) else "Food"))
    outlet = str(recipe_obj.get("outlet") or recipe_obj.get("service_type") or "Banquets")
    cat = str(recipe_obj.get("category") or "Entrees")
    base_p = max(1, int(recipe_obj.get("base_portions", 1) or 1))
    shown_portions = max(1, int(target_portions if target_portions is not None else round(base_p * sf)))
    base_bq = float(recipe_obj.get("batch_yield_qty", 1.0) or 1.0)
    base_bu = str(recipe_obj.get("batch_yield_unit", "oz") or "oz")
    shown_bq = round(float(target_batch_qty if target_batch_qty is not None else (base_bq * sf)), 2)

    raw_lv = recipe_obj.get("lunch_variant") if (not is_sub and isinstance(recipe_obj.get("lunch_variant"), dict)) else None
    has_lv = bool(raw_lv and raw_lv.get("enabled"))
    lv_metrics = None
    if has_lv:
        lv_metrics = compute_t3_lunch_variant_metrics(
            db_data,
            recipe_obj.get("items") or [],
            dinner_base_portions=base_p,
            lunch_menu_price=float(raw_lv.get("lunch_menu_price", 0.0) or 0.0),
            protein_scale_pct=float(raw_lv.get("protein_scale_pct", 50.0) or 50.0),
            sauce_reduction_pct=float(raw_lv.get("sauce_reduction_pct", 25.0) or 0.0),
            apply_fryer_oil=bool(apply_fryer_oil),
            division=div,
        )

    use_lv_now = bool(use_lunch_variant and lv_metrics is not None)
    source_items = lv_metrics["scaled_items"] if use_lv_now else (recipe_obj.get("items") or [])

    ing_rows: List[Dict[str, Any]] = []
    tot_cost = 0.0
    unpriced_cnt = 0
    sub_cnt = 0
    sku_cnt = 0
    sub_map = {s["name"]: s for s in db_data.get("sub_recipes", [])}

    for it in source_items:
        q_scaled = round(float(it.get("qty", 0.0) or 0.0) * sf, 2)
        u_it = str(it.get("unit", "oz") or "oz")
        oz_it = q_scaled * UNIT_TO_OZ.get(u_it, 1.0)
        if it.get("type") == "Sub-Recipe":
            sub_cnt += 1
            snm = str(it.get("name", "House Prep")).strip()
            sub_o = sub_map.get(snm)
            sub_aud = audit_recipe_cost_completeness(db_data, sub_o) if sub_o else {"is_complete": False}
            c_oz = get_sub_recipe_cost_per_oz(db_data, snm, True)
            lc = round(oz_it * c_oz, 2)
            tot_cost += lc
            if not sub_aud["is_complete"]:
                unpriced_cnt += 1
                st_lbl = "⚠️ Prep Has $0"
            else:
                st_lbl = "✅ Verified"
            ing_rows.append({
                "Component": snm,
                "Type": "🥣 Sub-Prep",
                "SKU": "HOUSE-PREP",
                "Qty": f"{q_scaled:g} {u_it}",
                "Cost ($)": lc,
                "Status": st_lbl,
            })
        else:
            sku_cnt += 1
            inm = str(it.get("name", "Ingredient")).strip()
            sk = str(it.get("sku", "") or "").strip()
            ing_o = get_ingredient_obj(db_data, ing_name=inm, sku=sk)
            is_m, is_z, disp_sk, _ = is_missing_or_unpriced_ing(ing_o)
            eff_p = get_effective_line_prep_yield_pct(db_data, it)
            c_oz = get_ingredient_cost_per_oz(db_data, inm, True, sku=sk, prep_yield_pct=eff_p)
            lc = round(oz_it * c_oz, 2)
            tot_cost += lc
            if is_m or is_z:
                unpriced_cnt += 1
                st_lbl = "⚠️ $0 SKU"
            else:
                st_lbl = "✅ Verified"
            fl_ic = (" 🍟" if it.get("is_fried") else "") + (" 🥫" if it.get("is_drained") else "")
            ing_rows.append({
                "Component": get_recipe_item_chef_label(it, ing_o) + fl_ic,
                "Type": "🥫 Pantry SKU",
                "SKU": disp_sk if disp_sk != "⚠️ MISSING SKU" else (sk or "MISSING-SKU"),
                "Qty": f"{q_scaled:g} {u_it}",
                "Cost ($)": lc,
                "Status": st_lbl,
            })

    fry_d = get_recipe_fryer_oil_cost_and_oz(
        db_data,
        {"items": source_items},
        scale_factor=sf,
        apply_fryer_toggle=(bool(apply_fryer_oil) and div != "Beverage"),
    )
    if fry_d.get("applies"):
        tot_cost += float(fry_d["cost_dollars"])
        ing_rows.append({
            "Component": f"🍟 Fryer Oil (for: {fry_d['for_label']})",
            "Type": "🥫 Pantry SKU",
            "SKU": fry_d["oil_sku"],
            "Qty": f"{fry_d['oil_oz']:g} oz",
            "Cost ($)": float(fry_d["cost_dollars"]),
            "Status": f"🍟 {fry_d['uptake_pct']:g}% Wt",
        })

    tot_cost = round(tot_cost, 2)
    sell_p = float(raw_lv.get("lunch_menu_price", 0.0) or 0.0) if use_lv_now else float(recipe_obj.get("current_menu_price", 0.0) or 0.0)
    cost_pp = round(tot_cost / shown_portions, 2) if not is_sub else tot_cost
    fc_pct = round((cost_pp / sell_p) * 100.0, 1) if (not is_sub and sell_p > 0) else None

    u_low = base_bu.strip().lower()
    tot_oz_y = max(0.01, shown_bq * UNIT_TO_OZ.get(u_low, 1.0))
    cost_per_oz = round(tot_cost / max(0.01, shown_bq if u_low in ("each", "ea") else tot_oz_y), 3) if is_sub else None
    cost_unit_lbl = "ea" if u_low in ("each", "ea") else "oz"

    alg_res = detect_recipe_big9_allergens(db_data, recipe_obj)
    notes_raw = str(recipe_obj.get("prep_notes", "") or "").strip()
    steps_clean = [ln.strip() for ln in notes_raw.splitlines() if ln.strip()]
    t2_auto = compute_t2_auto_batch_yield(recipe_obj.get("items") or [], prep_notes=notes_raw, title=str(recipe_obj.get("name", ""))) if is_sub else {"auto_yield_label": "", "reduction_label": ""}

    return {
        "ok": True,
        "title": str(recipe_obj.get("name", "Untitled Recipe")).strip() + (" (☀️ Lunch)" if use_lv_now else ""),
        "is_sub_recipe": is_sub,
        "outlet": outlet,
        "division": div,
        "category": cat,
        "base_portions": shown_portions,
        "batch_yield_qty": shown_bq,
        "batch_yield_unit": base_bu,
        "auto_yield_label": t2_auto["auto_yield_label"] if (is_sub and abs(sf - 1.0) < 0.01) else "",
        "reduction_label": t2_auto["reduction_label"] if (is_sub and abs(sf - 1.0) < 0.01) else "",
        "current_menu_price": sell_p,
        "cook_time_mins": int(recipe_obj.get("cook_time_mins", 0) or 0),
        "uses_chafer": bool(recipe_obj.get("uses_chafer", False)) if is_sub else bool(infer_default_recipe_uses_chafer(db_data, recipe_obj)),
        "allergens": alg_res["allergens"],
        "allergen_sources": alg_res.get("allergen_sources", {}),
        "contains_label": alg_res["contains_label"],
        "contains_detail": alg_res.get("contains_detail", ""),
        "ingredient_rows": ing_rows,
        "execution_steps": steps_clean,
        "total_batch_cost": tot_cost,
        "cost_per_portion": cost_pp,
        "cost_per_oz": cost_per_oz,
        "cost_unit_label": cost_unit_lbl,
        "lunch_variant": (None if use_lv_now else lv_metrics),
        "fc_pct": fc_pct,
        "unpriced_count": unpriced_cnt,
        "sub_prep_count": sub_cnt,
        "sku_count": sku_cnt,
    }


def detect_recipe_big9_allergens(
    db_data: Dict[str, Any],
    items_or_recipe: Any,
    *,
    _depth: int = 0,
) -> Dict[str, Any]:
    """
    Recursively scans direct Pantry SKUs AND nested T2 House Preps for all FDA Big-9 allergens
    (Milk, Eggs, Fish, Crustacean Shellfish, Tree Nuts, Peanuts, Wheat, Soy, Sesame)
    and returns both a nutrition-label `contains_label` AND exact source attribution
    (`contains_detail`, e.g. 'MILK (via Bourbon Peach Glaze)').
    """
    if _depth > 6:
        return {"allergens": [], "allergen_sources": {}, "contains_label": "No Major Big-9 Allergens Detected", "contains_detail": ""}

    found: set = set()
    sources_map: Dict[str, List[str]] = {}
    sub_map = {s["name"]: s for s in db_data.get("sub_recipes", [])}

    def _add_src(alg_k: str, src_lbl: str) -> None:
        found.add(alg_k)
        lst = sources_map.setdefault(alg_k, [])
        if src_lbl and src_lbl not in lst:
            lst.append(src_lbl)

    if isinstance(items_or_recipe, dict):
        if isinstance(items_or_recipe.get("allergen_overrides"), list):
            ordered_ov = [a for a in FDA_BIG9_ALLERGENS if a in set(items_or_recipe["allergen_overrides"])]
            lbl_ov = f"Contains: {', '.join(ordered_ov)}" if ordered_ov else "No Major Big-9 Allergens Detected"
            det_ov = ", ".join(a.upper() for a in ordered_ov)
            return {"allergens": ordered_ov, "allergen_sources": {}, "contains_label": lbl_ov, "contains_detail": det_ov}
        items_list = items_or_recipe.get("items") or []
    elif isinstance(items_or_recipe, list):
        items_list = items_or_recipe
    else:
        items_list = []

    for it in items_list:
        if not isinstance(it, dict):
            continue
        it_type = str(it.get("type") or it.get("Type") or "")
        is_sub = (it_type == "Sub-Recipe") or ("Sub-Prep" in it_type)
        nm = str(it.get("name") or it.get("Component") or it.get("matched_name") or "").strip()
        if is_sub and nm in sub_map:
            sub_res = detect_recipe_big9_allergens(db_data, sub_map[nm], _depth=_depth + 1)
            for alg in sub_res["allergens"]:
                _add_src(alg, f"via {nm}")
        else:
            sk = str(it.get("sku") or it.get("SKU") or "").strip()
            ing_o = get_ingredient_obj(db_data, ing_name=nm, sku=sk)
            blob = " ".join(filter(None, [
                nm,
                str(ing_o.get("name", "")) if ing_o else "",
                str(ing_o.get("vendor_invoice_desc", "")) if ing_o else "",
                str(ing_o.get("canonical_family", "")) if ing_o else "",
            ]))
            raw_disp = (str(ing_o.get("consumer_label_name") or "").strip() if ing_o else "") or nm or (str(ing_o.get("name", "")).strip() if ing_o else "")
            short_src = raw_disp[:28].rstrip(" ,")
            for alg in _detect_fda_big9_allergens_from_name(blob):
                _add_src(alg, short_src)

    ordered = [a for a in FDA_BIG9_ALLERGENS if a in found]
    lbl = f"Contains: {', '.join(ordered)}" if ordered else "No Major Big-9 Allergens Detected"
    det_parts = []
    for a in ordered:
        srcs = sources_map.get(a) or []
        if srcs:
            s_disp = ", ".join(srcs[:2]) + (f" +{len(srcs) - 2}" if len(srcs) > 2 else "")
            det_parts.append(f"{a.upper()} ({s_disp})")
        else:
            det_parts.append(a.upper())
    return {
        "allergens": ordered,
        "allergen_sources": sources_map,
        "contains_label": lbl,
        "contains_detail": " • ".join(det_parts),
    }


SIGMA_AI_DEFAULT_MODEL: str = "gemini-4-hydrogen"
SIGMA_AI_FAST_MODEL: str = "gemini-3.5-flash-lite"


def resolve_sigma_ai_api_key(
    db_data: Optional[Dict[str, Any]] = None,
    streamlit_secrets: Optional[Any] = None,
) -> str:
    """
    Securely resolves the master SigmaAI™ Gemini API key from server-side config
    (NEVER hardcoded in Python source and NEVER shown to hotel staff in operational tabs!):
      1) OS environment variable (`GEMINI_API_KEY` or `GOOGLE_API_KEY`)
      2) Streamlit secrets (`.streamlit/secrets.toml` -> `GEMINI_API_KEY`)
      3) Optional local settings fallback (`db_data['settings']['gemini_vision_api_key']`)
    """
    env_k = str(os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY") or "").strip()
    if env_k:
        return env_k
    if streamlit_secrets is not None:
        try:
            sec_k = str(streamlit_secrets.get("GEMINI_API_KEY") or streamlit_secrets.get("GOOGLE_API_KEY") or "").strip()
            if sec_k:
                return sec_k
        except Exception:
            pass
    if isinstance(db_data, dict):
        s_k = str((db_data.get("settings") or {}).get("gemini_vision_api_key") or "").strip()
        if s_k:
            return s_k
    return ""


SIGMA_AI_VISION_THINKING_BUDGET: int = 256


def _call_sigma_ai_vision_rest(
    file_bytes: bytes,
    mime_type: str,
    prompt_text: str,
    api_key: str,
    model_id: str = SIGMA_AI_DEFAULT_MODEL,
    expect_json: bool = False,
    thinking_budget: Optional[int] = SIGMA_AI_VISION_THINKING_BUDGET,
) -> Tuple[bool, str, str]:
    """
    Low-level zero-dependency REST call to Gemini 4 Hydrogen / 3.5 Flash-Lite Vision API.
    Caps internal thinking tokens (`thinkingBudget=256`) so OCR stays fast and ~75% cheaper
    without sacrificing cursive handwriting accuracy (auto-retries cleanly without thinkingConfig if unsupported).
    """
    import base64
    import urllib.request

    b64_data = base64.b64encode(file_bytes).decode("ascii")
    base_gen_cfg: Dict[str, Any] = {"temperature": 0.1}
    if expect_json:
        base_gen_cfg["response_mime_type"] = "application/json"

    cfg_variants: List[Dict[str, Any]] = []
    if thinking_budget is not None:
        capped_cfg = dict(base_gen_cfg)
        capped_cfg["thinkingConfig"] = {"thinkingBudget": int(thinking_budget)}
        cfg_variants.append(capped_cfg)
    cfg_variants.append(base_gen_cfg)

    tried_models = [model_id] + ([SIGMA_AI_FAST_MODEL] if model_id != SIGMA_AI_FAST_MODEL else [])
    last_err = ""
    for m_id in tried_models:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{m_id}:generateContent?key={api_key}"
        for gen_cfg in cfg_variants:
            body_obj: Dict[str, Any] = {
                "contents": [{
                    "parts": [
                        {"text": prompt_text},
                        {"inline_data": {"mime_type": mime_type, "data": b64_data}},
                    ]
                }],
                "generationConfig": gen_cfg,
            }
            payload = json.dumps(body_obj).encode("utf-8")
            try:
                req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"}, method="POST")
                with urllib.request.urlopen(req, timeout=45) as resp:
                    resp_json = json.loads(resp.read().decode("utf-8"))
                parts = resp_json.get("candidates", [{}])[0].get("content", {}).get("parts", [])
                out_txt = "\n".join(str(p.get("text", "")).strip() for p in parts if p.get("text")).strip()
                out_txt = re.sub(r"^```[a-zA-Z]*\s*|\s*```$", "", out_txt).strip()
                if out_txt:
                    return True, out_txt, m_id
            except Exception as exc:
                last_err = str(exc)
    return False, "", last_err or "SigmaAI™ Vision call returned no content."


def transcribe_handwritten_recipe_image(
    image_bytes: bytes,
    filename: str = "recipe_photo.jpg",
    gemini_api_key: str = "",
    model_id: str = SIGMA_AI_DEFAULT_MODEL,
) -> Dict[str, Any]:
    """
    SigmaAI™ Handwritten Recipe & Bev-Nap Transcriber:
      - Reads cursive chef handwriting, stained binder cards, or printed recipe photos using
        Gemini 4 Hydrogen (`gemini-4-hydrogen`) with automatic fallback to `gemini-3.5-flash-lite`.
      - Falls back to local offline OCR (`rapidocr_onnxruntime` / `pytesseract`) if no API key is configured.
    """
    if not image_bytes:
        return {"ok": False, "text": "", "engine": "none", "reason": "Empty image uploaded."}

    api_key = str(gemini_api_key or os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY") or "").strip()
    fn_low = str(filename or "").lower()
    mime_t = "image/png" if fn_low.endswith(".png") else ("image/webp" if fn_low.endswith(".webp") else "image/jpeg")

    if api_key:
        prompt_txt = (
            "Transcribe this handwritten or printed kitchen recipe card into clean PlateSigma SigmaStudio shorthand:\n"
            "- Line 1: Recipe Title (add ' — yields X qt/lb/oz' if it is a batch sauce/rub/prep, or 'Portions: N' on Line 2 if a plated dish).\n"
            "- Ingredients: one ingredient per line with quantity, unit, and ingredient name (convert fractions cleanly like 0.5 or 1/2).\n"
            "- Blank line, then numbered kitchen execution steps (1., 2., 3...).\n"
            "Return ONLY the clean transcribed recipe text with no markdown fences or extra commentary."
        )
        ok_ai, out_txt, used_m = _call_sigma_ai_vision_rest(
            image_bytes, mime_t, prompt_txt, api_key, model_id=model_id, expect_json=False
        )
        if ok_ai:
            return {"ok": True, "text": out_txt, "engine": f"SigmaAI™ Vision ({used_m})", "reason": ""}
        return {"ok": False, "text": "", "engine": "SigmaAI™ Vision", "reason": f"SigmaAI™ Vision error: {used_m}"}

    # Local offline OCR fallback #1: rapidocr_onnxruntime
    try:
        from rapidocr_onnxruntime import RapidOCR  # type: ignore
        ocr = RapidOCR()
        res_r, _ = ocr(image_bytes)
        if res_r:
            out_r = "\n".join(str(item[1]).strip() for item in res_r if len(item) >= 2 and str(item[1]).strip())
            if out_r:
                return {"ok": True, "text": out_r, "engine": "RapidOCR (Offline)", "reason": ""}
    except Exception:
        pass

    # Local offline OCR fallback #2: pytesseract + PIL
    try:
        from PIL import Image  # type: ignore
        import pytesseract  # type: ignore
        img_o = Image.open(io.BytesIO(image_bytes))
        out_t = str(pytesseract.image_to_string(img_o) or "").strip()
        if out_t:
            return {"ok": True, "text": out_t, "engine": "Tesseract OCR (Offline)", "reason": ""}
    except Exception:
        pass

    return {
        "ok": False,
        "text": "",
        "engine": "none",
        "reason": (
            "Photo loaded! Add `GEMINI_API_KEY` in `.streamlit/secrets.toml` (or as a system environment variable) "
            "to enable SigmaAI™ Handwritten Vision OCR."
        ),
    }


def _safe_ai_float(val: Any, default: float = 0.0) -> float:
    """Safely parses '$14.95', '42.5#', '1,234.50', or numeric values into a clean float."""
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = re.sub(r"[^0-9.-]", "", str(val).replace(",", "").strip())
    try:
        return float(s) if s and s not in ("-", ".", "-.") else default
    except Exception:
        return default


def get_vendor_sku_prefix(vendor: str) -> str:
    """Returns a clean short SKU prefix for purveyors without printed SKUs (e.g., 'Tulsa Beef' -> 'TB')."""
    v = str(vendor or "").strip().lower()
    KNOWN_PREFIXES = {
        "tulsa beef": "TB",
        "us foods": "USF",
        "sysco": "SYS",
        "gofresh": "GF",
        "go fresh": "GF",
        "southern glazer": "SGWS",
        "rndc": "RNDC",
        "ldf": "LDF",
    }
    for k, pref in KNOWN_PREFIXES.items():
        if k in v:
            return pref
    words = [w for w in re.findall(r"[A-Za-z]+", str(vendor or "")) if w.lower() not in ("the", "and", "of", "inc", "llc", "co")]
    if len(words) >= 2:
        return (words[0][0] + words[1][0]).upper()
    if len(words) == 1:
        return words[0][:3].upper()
    return "PS"


def get_next_vendor_sku_seq(db_data: Optional[Dict[str, Any]], prefix: str) -> int:
    """Finds the next sequential integer after any existing `{prefix}-NNN` SKUs in the Vault (e.g., TB-201 -> 202)."""
    max_num = 0
    if isinstance(db_data, dict):
        pat = re.compile(rf"^{re.escape(prefix)}-(\d+)$", re.IGNORECASE)
        for ing in db_data.get("ingredients", []):
            m = pat.match(str(ing.get("sku", "")).strip())
            if m:
                max_num = max(max_num, int(m.group(1)))
    return (max_num + 1) if max_num > 0 else 101


def normalize_butcher_shorthand_identity(raw_desc: str, vendor: str = "") -> Tuple[str, str]:
    """
    Canonicalizes noisy local-butcher ticket shorthand into a single stable `(canonical_key, clean_display_name)`
    so all variants of the same cut collapse into ONE Vault SKU across stacked multi-ticket PDFs:
      - '40# 8z Rnd Patties 80/20', '40# 8 Rnd', '8 oz rounds', '8oz burger patties' -> ('beef_burger_patty_8oz', 'Beef Burger Patties 8 oz (80/20)')
      - '20# Flank Steak', '1pkg Flank Steak' -> ('beef_flank_steak', 'Beef Flank Steak')
      - '40# 80/20 G Beef', 'Ground Beef 80/20' -> ('beef_ground_80_20', 'Ground Beef 80/20')
      - '6pc Cho 15/up Lipon Ribeye' -> ('beef_ribeye_lipon', 'Choice Ribeye Lip-On')
      - '3pc 0x1 Cho Striploins' -> ('beef_striploin_choice', 'Choice Beef Striploin (0x1)')
      - 'PSMO Tenderloin' -> ('beef_tenderloin_psmo', 'Beef Tenderloin (PSMO)')
    """
    d = str(raw_desc or "").strip()
    low = re.sub(r"\s+", " ", d.lower())
    is_meat_v = any(k in str(vendor or "").lower() for k in ("beef", "meat", "butcher"))

    # 1) Burger Patties / Rounds (8 oz, 6 oz, 4 oz, etc.)
    m_rnd_sz = re.search(r"\b(4|5|6|8|10)\s*(?:z|oz)?\s*(?:rnd|round|rounds|patty|patties|burger|burgers)\b", low)
    if m_rnd_sz or (re.search(r"\b(?:patty|patties|burger|burgers)\b", low) and not "turkey" in low and not "chicken" in low):
        sz_oz = m_rnd_sz.group(1) if m_rnd_sz else "8"
        lean = "80/20" if ("80/20" in low or "80" in low or not re.search(r"\d{2}/\d{2}", low)) else re.search(r"\d{2}/\d{2}", low).group(0)
        return f"beef_burger_patty_{sz_oz}oz", f"Beef Burger Patties {sz_oz} oz ({lean})"

    # 2) Flank Steak (20# Flank Steak, 1pkg Flank Steak, etc.)
    if "flank" in low:
        return "beef_flank_steak", "Beef Flank Steak"

    # 3) Ground Beef 80/20 (40# 80/20 G Beef, Ground Chuck 80/20)
    if ("80/20" in low and any(k in low for k in ("g beef", "ground", "chuck", "beef"))) or ("ground beef" in low):
        return "beef_ground_80_20", "Ground Beef 80/20"

    # 4) Choice Ribeye Lip-On
    if "ribeye" in low or "lipon" in low or "lip-on" in low:
        return "beef_ribeye_lipon", "Choice Ribeye Lip-On"

    # 5) Choice Striploin / NY Strip
    if "striploin" in low or "ny strip" in low or "strip loin" in low:
        return "beef_striploin_choice", "Choice Beef Striploin (0x1)"

    # 6) Beef Tenderloin PSMO
    if "psmo" in low or "tenderloin" in low:
        return "beef_tenderloin_psmo", "Beef Tenderloin (PSMO)"

    # 7) Generic fallback: strip leading pack/weight tokens ('40#', '20#', '1pkg', '6pc', '3pc') for clean grouping
    if is_meat_v:
        stripped = re.sub(r"^(?:\d+(?:\.\d+)?\s*(?:#|lb|lbs|pkg|pc|pcs|cs|case|bx|box)\s*)+", "", low).strip()
        if stripped:
            return f"meat_{re.sub(r'[^a-z0-9]+', '_', stripped).strip('_')[:32]}", d
    return "", d


def parse_sigma_ai_invoice_json_to_df(
    json_text: str,
    *,
    db_data: Optional[Dict[str, Any]] = None,
    vendor: str = "",
) -> Any:
    """
    Normalizes SigmaAI™ Vision JSON invoice output (single invoice OR multi-invoice stacked PDF!)
    into a clean Invoice Scanner DataFrame with:
      - Vendor-prefixed sequential SKUs (`TB-202`, `TB-203`...) instead of `AI-LINE-xx`
      - Butcher shorthand canonical grouping (all `8 oz rnd` / `8z Rnd Patties` -> ONE shared SKU!)
      - Handwritten hotel PO# extraction (`PO664-xxxx`)
    """
    import pandas as pd

    txt_s = str(json_text or "").strip()
    raw = None
    try:
        raw = json.loads(txt_s)
    except Exception:
        for pat in (r"\{.*\}", r"\[.*\]"):
            m_j = re.search(pat, txt_s, re.DOTALL)
            if m_j:
                try:
                    raw = json.loads(m_j.group(0))
                    break
                except Exception:
                    continue
    if raw is None:
        return pd.DataFrame()

    item_pairs: List[Tuple[Dict[str, Any], Dict[str, Any]]] = []
    ITEM_LIST_KEYS = ("items", "line_items", "lines", "products", "entries")
    INV_LIST_KEYS = ("invoices", "tickets", "documents", "pages", "receipts")

    def _collect_from_obj(obj: Any, parent_meta: Optional[Dict[str, Any]] = None) -> None:
        p_meta = dict(parent_meta or {})
        if isinstance(obj, list):
            for el in obj:
                _collect_from_obj(el, p_meta)
            return
        if not isinstance(obj, dict):
            return
        for mk in ("invoice_number", "invoice_no", "ticket_number", "order_number", "order_no", "po_number", "po", "handwritten_po", "invoice_date", "date", "notes"):
            if obj.get(mk):
                p_meta[mk] = str(obj.get(mk)).strip()

        found_nested = False
        for ik in INV_LIST_KEYS:
            if isinstance(obj.get(ik), list):
                found_nested = True
                for sub_inv in obj[ik]:
                    _collect_from_obj(sub_inv, p_meta)
        for lk in ITEM_LIST_KEYS:
            if isinstance(obj.get(lk), list):
                found_nested = True
                for sub_it in obj[lk]:
                    if isinstance(sub_it, dict):
                        item_pairs.append((p_meta, sub_it))
        if not found_nested:
            if any(obj.get(dk) for dk in ("item_description", "description", "item", "product", "name", "desc")):
                item_pairs.append((p_meta, obj))

    _collect_from_obj(raw)

    # Pre-index existing Vault SKUs for this vendor by canonical butcher key so known items lock immediately!
    v_pref = get_vendor_sku_prefix(vendor)
    next_seq = get_next_vendor_sku_seq(db_data, v_pref)
    canon_to_sku: Dict[str, str] = {}
    if isinstance(db_data, dict):
        v_low = str(vendor or "").strip().lower()
        for ing in db_data.get("ingredients", []):
            if bool(ing.get("is_archived", False)):
                continue
            if v_low and v_low not in str(ing.get("vendor", "")).lower():
                continue
            ck_ex, _ = normalize_butcher_shorthand_identity(str(ing.get("name", "")), vendor=vendor)
            if ck_ex and ck_ex not in canon_to_sku:
                canon_to_sku[ck_ex] = str(ing.get("sku", "")).strip()

    is_meat_v = any(k in str(vendor or "").lower() for k in ("beef", "meat", "butcher"))
    synth_sku_pat = re.compile(rf"^{re.escape(v_pref)}-\d+$", re.IGNORECASE)

    def _clean_sku_tok(val: Any) -> str:
        s_v = str(val or "").strip()
        if s_v.startswith("#") and len(s_v) > 1:
            s_v = s_v[1:].strip()
        return s_v

    def _is_placeholder_sku(s_v: str) -> bool:
        sl = s_v.lower()
        su = s_v.upper()
        return (
            not s_v
            or sl in ("none", "null", "n/a", "na", "-", "—", "unknown", "blank")
            or su.startswith(("AI-LINE-", "LINE-", "ITEM-", "SKU-"))
            or "printed vendor" in sl
            or "product number" in sl
        )

    clean_rows: List[Dict[str, Any]] = []
    deliv_seq = 1
    for idx_i, (meta, r) in enumerate(item_pairs, 1):
        raw_desc = str(
            r.get("item_description")
            or r.get("description")
            or r.get("item")
            or r.get("product")
            or r.get("name")
            or r.get("desc")
            or ""
        ).strip()
        if not raw_desc:
            continue

        is_deliv = is_delivery_or_freight_fee_line(raw_desc)
        canon_key, clean_desc = ("", raw_desc) if is_deliv else normalize_butcher_shorthand_identity(raw_desc, vendor=vendor)

        printed_sk = _clean_sku_tok(
            r.get("product_number")
            or r.get("PRODUCT NUMBER")
            or r.get("product_num")
            or r.get("sku")
            or r.get("product_id")
            or r.get("prod_num")
            or r.get("item_number")
            or r.get("item_num")
            or r.get("item_code")
            or r.get("product_code")
            or r.get("part_number")
            or r.get("supplier_item")
            or r.get("vendor_sku")
            or r.get("material_number")
            or r.get("supc")
            or ""
        )
        matched_sk = _clean_sku_tok(r.get("matched_sku") or "")

        printed_valid = not _is_placeholder_sku(printed_sk)
        printed_is_synth = printed_valid and bool(synth_sku_pat.match(printed_sk))
        matched_valid = not _is_placeholder_sku(matched_sk)
        matched_is_synth = matched_valid and bool(synth_sku_pat.match(matched_sk))

        if is_deliv:
            sk = f"{v_pref}-DELIV-{deliv_seq:02d}"
            deliv_seq += 1
        elif printed_valid and not printed_is_synth and (
            not matched_valid or (matched_is_synth and bool(re.fullmatch(r"\d{3,12}", printed_sk)))
        ):
            sk = printed_sk
            if canon_key and canon_key not in canon_to_sku:
                canon_to_sku[canon_key] = sk
        elif matched_valid and (is_meat_v or not matched_is_synth):
            sk = matched_sk
            if canon_key and canon_key not in canon_to_sku:
                canon_to_sku[canon_key] = sk
        elif printed_valid:
            sk = printed_sk
            if canon_key and canon_key not in canon_to_sku:
                canon_to_sku[canon_key] = sk
        elif matched_valid:
            sk = matched_sk
            if canon_key and canon_key not in canon_to_sku:
                canon_to_sku[canon_key] = sk
        elif canon_key and canon_key in canon_to_sku:
            sk = canon_to_sku[canon_key]
        else:
            sk = f"{v_pref}-{next_seq}"
            next_seq += 1
            if canon_key:
                canon_to_sku[canon_key] = sk

        pack_s = str(r.get("pack_size") or r.get("pack") or r.get("unit") or "1/LB").strip()
        qty_v = _safe_ai_float(r.get("qty") if r.get("qty") is not None else r.get("catch_weight"), default=1.0)
        if qty_v <= 0:
            qty_v = 1.0
        prc_v = _safe_ai_float(
            r.get("unit_price")
            if r.get("unit_price") is not None
            else (r.get("invoice_price") if r.get("invoice_price") is not None else r.get("price")),
            default=0.0,
        )
        line_tot = _safe_ai_float(
            r.get("line_total") if r.get("line_total") is not None else (r.get("total") if r.get("total") is not None else r.get("amount")),
            default=0.0,
        )
        if prc_v <= 0 and line_tot > 0:
            prc_v = round(line_tot / max(0.01, qty_v), 2)

        inv_tag = str(r.get("invoice_number") or meta.get("invoice_number") or meta.get("invoice_no") or meta.get("ticket_number") or "").strip()
        ord_tag = str(r.get("order_number") or meta.get("order_number") or meta.get("order_no") or "").strip()
        if ord_tag.lower() in ("none", "null", "n/a", "na", "-"):
            ord_tag = ""
        po_cand = str(r.get("po_number") or r.get("handwritten_po") or meta.get("po_number") or meta.get("handwritten_po") or meta.get("po") or "").strip()
        # Fallback regex hunt for handwritten PO numbers like PO664-1234 anywhere in metadata/notes
        if not po_cand or po_cand.lower() in ("none", "null", "n/a", "-"):
            blob_po = " ".join(str(meta.get(k, "")) for k in ("notes", "invoice_number", "po_number", "handwritten_po"))
            m_po_h = re.search(r"\b(PO\s*\d{2,5}\s*[-_/]\s*\d{2,8})\b", blob_po, flags=re.IGNORECASE)
            if m_po_h:
                po_cand = re.sub(r"\s+", "", m_po_h.group(1)).upper()
            else:
                po_cand = inv_tag

        clean_rows.append({
            "Invoice #": inv_tag or po_cand or f"TICKET-{idx_i:02d}",
            "Order #": ord_tag,
            "PO #": po_cand,
            "SKU": sk,
            "Item Description": clean_desc if (canon_key and not is_deliv and (is_meat_v or not printed_valid)) else raw_desc,
            "Pack/Size": pack_s,
            "Qty": round(qty_v, 2),
            "Invoice Price": round(prc_v, 2),
        })
    return pd.DataFrame(clean_rows)


def _extract_pdf_text_lines_for_sku_rescue(file_bytes: bytes) -> List[str]:
    """Fast local selectable-text extractor for digital distributor PDFs (zero API cost)."""
    if not file_bytes or not file_bytes[:16].lstrip().startswith(b"%PDF"):
        return []
    lines: List[str] = []
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for pg in pdf.pages:
                txt = pg.extract_text() or ""
                if txt:
                    lines.extend(ln.strip() for ln in txt.splitlines() if ln.strip())
    except Exception:
        try:
            import pypdf
            for pg in pypdf.PdfReader(io.BytesIO(file_bytes)).pages:
                txt = pg.extract_text() or ""
                if txt:
                    lines.extend(ln.strip() for ln in txt.splitlines() if ln.strip())
        except Exception:
            return []
    return lines


def _rescue_printed_skus_from_pdf_text(
    df_out: Any,
    pdf_lines: List[str],
    vendor: str = "",
) -> Tuple[Any, int]:
    """
    Post-Vision local rescue for broadline distributor PDFs (US Foods `PRODUCT NUMBER`, Sysco SUPC, GoFresh):
    If SigmaAI™ Vision left a row with a synthetic fallback SKU (e.g. `USF-101`), cross-check the
    PDF's raw selectable text lines for the exact printed 4-to-9 digit product code next to that item,
    and also backfill printed `INVOICE NUMBER` / `ORDER NUMBER` if Vision left them blank!
    """
    if df_out is None or getattr(df_out, "empty", True) or not pdf_lines:
        return df_out, 0
    v_low = str(vendor or "").strip().lower()
    if any(k in v_low for k in ("beef", "meat", "butcher")):
        return df_out, 0
    v_pref = get_vendor_sku_prefix(vendor)
    synth_pat = re.compile(rf"^{re.escape(v_pref)}-\d+$", re.IGNORECASE)

    norm_lines = [(ln, re.sub(r"[^a-z0-9]+", " ", ln.lower()).strip()) for ln in pdf_lines]
    rescued = 0
    df_copy = df_out.copy()

    # Optional local rescue of US Foods header INVOICE NUMBER & ORDER NUMBER if blank
    hdr_blob = "\n".join(pdf_lines[:35])
    if "Order #" in df_copy.columns and all(not str(x or "").strip() for x in df_copy["Order #"]):
        m_ord = re.search(r"ORDER\s+NUMBER[:\s\n]+(\d{4,10})", hdr_blob, flags=re.IGNORECASE)
        if m_ord:
            df_copy["Order #"] = m_ord.group(1).strip()

    def _find_sku_token_in_line(raw_line: str, desc_pos_hint: int = -1) -> str:
        scrub = re.sub(r"\bPO\s*\d{2,5}\s*[-_/]\s*\d{2,8}\b", " ", raw_line, flags=re.IGNORECASE)
        scrub = re.sub(r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b", " ", scrub)
        scrub = re.sub(r"\$?\d{1,5}(?:,\d{3})*\.\d{2,4}\b", " ", scrub)
        scrub = re.sub(r"\b\d+\s*/\s*\d+(?:\.\d+)?\b", " ", scrub)
        cands = []
        for m in re.finditer(r"(?<![A-Za-z0-9./-])(\d{4,9})(?![A-Za-z0-9./-])", scrub):
            tok = m.group(1)
            if len(tok) == 4 and 2020 <= int(tok) <= 2035:
                continue
            if tok.startswith("00000"):
                continue
            cands.append((m.start(), tok))
        if not cands:
            return ""
        if desc_pos_hint > 0:
            before = [c for c in cands if c[0] < desc_pos_hint]
            if before:
                return before[-1][1]
        return cands[0][1]

    for row_i, row in df_copy.iterrows():
        cur_sk = str(row.get("SKU", "")).strip()
        if not synth_pat.match(cur_sk):
            continue
        desc = str(row.get("Item Description", "")).strip()
        desc_norm = re.sub(r"[^a-z0-9]+", " ", desc.lower()).strip()
        if not desc_norm:
            continue
        tokens = [t for t in desc_norm.split() if len(t) >= 3][:6]
        if not tokens:
            continue
        head_sub = " ".join(tokens[:3])
        best_idx = -1
        best_score = 0.0
        for li, (raw_ln, n_ln) in enumerate(norm_lines):
            if head_sub and len(head_sub) >= 8 and head_sub in n_ln:
                best_idx = li
                best_score = 2.0
                break
            hit_cnt = sum(1 for t in tokens if t in n_ln)
            sc = hit_cnt / max(1, len(tokens))
            if hit_cnt >= 2 and sc >= 0.6 and sc > best_score:
                best_score = sc
                best_idx = li
        if best_idx < 0:
            continue
        matched_raw = norm_lines[best_idx][0]
        pos_hint = matched_raw.lower().find(tokens[0])
        found_sk = _find_sku_token_in_line(matched_raw, desc_pos_hint=pos_hint)
        if not found_sk and best_idx > 0:
            prev_raw = norm_lines[best_idx - 1][0]
            if len(prev_raw) <= 45:
                found_sk = _find_sku_token_in_line(prev_raw)
        if found_sk:
            df_copy.at[row_i, "SKU"] = found_sk
            rescued += 1

    return df_copy, rescued


def extract_vision_invoice_dataframe(
    file_bytes: bytes,
    filename: str,
    db_data: Dict[str, Any],
    *,
    vendor: str = "",
    api_key: str = "",
    model_id: str = SIGMA_AI_DEFAULT_MODEL,
) -> Dict[str, Any]:
    """
    SigmaAI™ Vision Invoice Scanner (Handwritten Cursive Tulsa Beef Tickets & Multi-Invoice Stacked PDFs):
      - Accepts single OR multi-invoice stacked `.pdf` scans AND `.jpg`/`.png`/`.webp` ticket photos.
      - Extracts handwritten Hotel PO Numbers (e.g., `PO664-xxxx`) written anywhere on each ticket.
      - Injects existing Pantry SKUs for `vendor` and auto-assigns clean vendor-prefixed SKUs (`TB-xxx`)
        while grouping butcher shorthand variants (e.g., `8 oz rnd` / `8z Rnd Patties` -> ONE 8 oz Burger SKU)!
    """
    import pandas as pd

    if not file_bytes:
        return {"ok": False, "df": pd.DataFrame(), "engine": "none", "reason": "Empty file uploaded.", "raw_preview": ""}

    resolved_key = str(api_key or resolve_sigma_ai_api_key(db_data)).strip()
    if not resolved_key:
        return {
            "ok": False,
            "df": pd.DataFrame(),
            "engine": "none",
            "reason": "SigmaAI™ Vision key not configured yet — add `GEMINI_API_KEY` to `.streamlit/secrets.toml` (or OS env var) to auto-scan handwritten/scanned tickets.",
            "raw_preview": "",
        }

    fn_low = str(filename or "").lower()
    if fn_low.endswith(".pdf"):
        mime_t = "application/pdf"
    elif fn_low.endswith(".png"):
        mime_t = "image/png"
    elif fn_low.endswith(".webp"):
        mime_t = "image/webp"
    else:
        mime_t = "image/jpeg"

    v_low = str(vendor or "").strip().lower()
    is_meat_v = any(k in v_low for k in ("beef", "meat", "butcher"))
    v_pref_loc = get_vendor_sku_prefix(vendor)
    synth_ctx_pat = re.compile(rf"^{re.escape(v_pref_loc)}-\d+$", re.IGNORECASE)
    v_skus = [
        f"{i.get('sku')} | {i.get('name')} ({i.get('pack_size_str', '')})"
        for i in db_data.get("ingredients", [])
        if not bool(i.get("is_archived", False))
        and (not v_low or v_low in str(i.get("vendor", "")).lower())
        and (is_meat_v or not synth_ctx_pat.match(str(i.get("sku", "")).strip()))
    ][:60]
    sku_ctx = (
        "\n".join(v_skus)
        if v_skus
        else "(No existing vendor SKUs in Pantry yet — extract every printed `PRODUCT NUMBER` / `Product #` / `Item #` / `SUPC` / `SKU` verbatim into `sku`; ONLY leave `sku` blank if the document genuinely has NO printed product number column, such as handwritten local butcher tickets.)"
    )

    pdf_text_lines = _extract_pdf_text_lines_for_sku_rescue(file_bytes) if mime_t == "application/pdf" else []
    pdf_text_preview = "\n".join(pdf_text_lines[:30])[:1800] if pdf_text_lines else ""

    po_pref_hint = str((db_data.get("settings") or {}).get("po_prefix_pattern") or "PO664-").strip()
    prompt_inv = (
        f"You are an expert hotel purchasing clerk reading a purveyor invoice or handwritten meat ticket PDF/photo (Purveyor: {vendor or 'Unknown'}).\n"
        "IMPORTANT: This file may contain MULTIPLE separate invoices across multiple pages. Read EVERY SINGLE PAGE and extract EVERY billable line item from ALL invoices!\n"
        "Return strict JSON matching this exact schema:\n"
        '{"invoices": [{"invoice_number": "...", "order_number": "...", "po_number": "...", "items": [{"sku": "exact printed PRODUCT NUMBER / Item # / SUPC / SKU (empty string ONLY if none printed)", "matched_sku": "", "item_description": "...", "pack_size": "e.g. 2/10 LB or 24/5 OZ", "qty": 1.0, "unit_price": 0.00, "line_total": 0.00}]}]}\n'
        "Rules:\n"
        "- PRINTED PRODUCT NUMBER / PURVEYOR SKU (CRITICAL): On US Foods invoices this column is explicitly labeled `PRODUCT NUMBER` (immediately left of `DESCRIPTION`, containing 5–8 digit numbers like '760900', '1285548', '1298496', '5753850'). On Sysco/other invoices it may be labeled `SUPC`, `Product #`, `Item #`, `Item Code`, `Material #`, or `SKU`. You MUST copy that exact printed code verbatim into `sku` for EVERY line item (NEVER invent prefixes like 'USF-' or 'AI-LINE-'). ONLY leave `sku` as empty string `\"\"` if the document genuinely has NO printed product/item number column (such as handwritten Tulsa Beef butcher tickets).\n"
        f"- 3-GATE INVOICE HEADERS (CRITICAL): Capture ALL THREE unique header numbers on EACH invoice when present: (1) `invoice_number` from `INVOICE NUMBER` (e.g., '4294326'), (2) `order_number` from `ORDER NUMBER` (e.g., '342497'), and (3) `po_number` from `PURCHASE ORDER #` or a handwritten pen PO# in the margins (typically `{po_pref_hint}xxxx`, e.g., `PO664-4157`).\n"
        "- For broadline distributor invoices (US Foods, Sysco, GoFresh), read shipped quantity (`SHP`) into `qty`, exact `PACK SIZE` (e.g., '5 LB', '24/5 OZ', '2/10 LB', '6/#10 CN') into `pack_size`, `UNIT PRICE` into `unit_price`, `EXTENDED PRICE` into `line_total`, and verbatim `DESCRIPTION` into `item_description`.\n"
        "- For catch-weight meat tickets (e.g., '42.5# PSMO @ 14.95'), set qty=42.5, pack_size='1/LB', unit_price=14.95, line_total=635.38.\n"
        "- Butcher shorthand (handwritten meat tickets only): '8 oz rnd', '8z rnd', '8 rnd', '8 oz rounds', or 'patties' mean Beef Burger Patties 8 oz (80/20); 'cho' = Choice; 'lipon' = Lip-On Ribeye.\n"
        "- All numeric fields (`qty`, `unit_price`, `line_total`) MUST be plain numbers (no $ signs or units).\n"
        "- EXISTING PANTRY MATCH: If the invoice has NO printed SKU (e.g., handwritten meat ticket) and clearly matches one of the hotel's existing Pantry SKUs below, put that exact SKU in `matched_sku`. If the invoice ALREADY has a printed `PRODUCT NUMBER` / SKU, ALWAYS keep that exact printed code in `sku` and never overwrite it with a synthetic placeholder like 'USF-101'.\n"
        f"Existing {vendor or 'Hotel'} Pantry SKUs:\n{sku_ctx}"
    )

    tb_cap = 512 if mime_t == "application/pdf" else SIGMA_AI_VISION_THINKING_BUDGET
    ok_ai, out_json, used_m = _call_sigma_ai_vision_rest(
        file_bytes, mime_t, prompt_inv, resolved_key, model_id=model_id, expect_json=True, thinking_budget=tb_cap
    )
    if not ok_ai:
        return {"ok": False, "df": pd.DataFrame(), "engine": "SigmaAI™ Vision", "reason": f"SigmaAI™ Invoice OCR error: {used_m}", "raw_preview": "", "pdf_text_preview": pdf_text_preview, "rescued_sku_count": 0}

    df_out = parse_sigma_ai_invoice_json_to_df(out_json, db_data=db_data, vendor=vendor)
    rescued_skus = 0
    if not df_out.empty and pdf_text_lines:
        df_out, rescued_skus = _rescue_printed_skus_from_pdf_text(df_out, pdf_text_lines, vendor=vendor)
    if df_out.empty:
        return {
            "ok": False,
            "df": df_out,
            "engine": f"SigmaAI™ Vision ({used_m})",
            "reason": "SigmaAI™ read the document but found 0 billable line items.",
            "raw_preview": str(out_json or "")[:1200],
            "pdf_text_preview": pdf_text_preview,
            "rescued_sku_count": 0,
        }
    inv_cnt = df_out["Invoice #"].nunique() if "Invoice #" in df_out.columns else 1
    rescue_tag = f" • {rescued_skus} SKU(s) PDF-verified" if rescued_skus > 0 else ""
    return {
        "ok": True,
        "df": df_out,
        "engine": f"SigmaAI™ Vision ({used_m} • {inv_cnt} ticket(s){rescue_tag})",
        "reason": "",
        "raw_preview": str(out_json or "")[:1200],
        "pdf_text_preview": pdf_text_preview,
        "rescued_sku_count": rescued_skus,
    }


def inject_nested_t2_into_parent_recipes(
    db_data: Dict[str, Any],
    sub_recipe_name: str,
    parent_keys: List[str],
    qty: float = 2.0,
    unit: str = "oz",
) -> Tuple[List[str], List[str]]:
    """
    Nests a T2 House Prep (`sub_recipe_name`) into every selected parent recipe (`T3::Name` or `T2::Name`),
    enforcing SigmaTree™ DAG cycle safety on every parent.
    Returns `(linked_parent_names, skipped_error_messages)`.
    """
    linked: List[str] = []
    skipped: List[str] = []
    sub_nm = str(sub_recipe_name or "").strip()
    if not sub_nm or not parent_keys:
        return linked, skipped

    q_val = max(0.01, float(qty or 2.0))
    u_val = str(unit or "oz")
    ts_now = datetime.now().strftime("%b %d, %Y • %I:%M %p")

    for pk in parent_keys:
        if "::" not in str(pk):
            continue
        p_tier, p_nm = str(pk).split("::", 1)
        coll = "sub_recipes" if p_tier == "T2" else "plated_recipes"
        parent_obj = next((r for r in db_data.get(coll, []) if r.get("name") == p_nm), None)
        if parent_obj is None:
            continue
        if p_tier == "T2" and p_nm.lower() == sub_nm.lower():
            skipped.append(f"{p_nm} (cannot nest into itself)")
            continue
        cand_items = list(parent_obj.get("items") or [])
        ex_idx = next((i for i, it in enumerate(cand_items) if it.get("type") == "Sub-Recipe" and str(it.get("name", "")).lower() == sub_nm.lower()), None)
        new_sub_line = {"type": "Sub-Recipe", "name": sub_nm, "qty": q_val, "unit": u_val, "is_fried": False, "is_drained": False}
        if ex_idx is not None:
            cand_items[ex_idx] = new_sub_line
        else:
            cand_items.append(new_sub_line)
        ok_dag, dag_msg = validate_sigmatree_dag(db_data, p_nm, p_tier, cand_items)
        if not ok_dag:
            skipped.append(f"{p_nm}: {dag_msg}")
            continue
        parent_obj["items"] = cand_items
        parent_obj["updated_at"] = ts_now
        linked.append(p_nm)
    return linked, skipped


def resolve_multi_recipe_combo_alias(raw_phrase: str, combo_aliases: Dict[str, List[str]], active_rec_map: Dict[str, Dict[str, Any]]) -> List[Dict[str, Any]]:
    if not raw_phrase or not combo_aliases:
        return []
    low_p = re.sub(r"\s+", " ", raw_phrase.lower()).strip()
    for ak, r_names in combo_aliases.items():
        ak_l = re.sub(r"\s+", " ", str(ak).lower()).strip()
        if ak_l and (ak_l == low_p or (len(ak_l) >= 5 and ak_l in low_p)):
            hits = [active_rec_map[nm] for nm in (r_names or []) if nm in active_rec_map]
            if hits:
                return hits
    return []


def ensure_outlet_targets_config(db_data: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
    s = db_data.setdefault("settings", {})
    outlets = s.get("property_outlets") or list(DEFAULT_PROPERTY_OUTLETS)
    cfg = s.get("outlet_targets_config") if isinstance(s.get("outlet_targets_config"), dict) else {}
    for out_nm in outlets:
        is_mkt = any(k in out_nm.lower() for k in ["market", "retail", "coffee"])
        def_m = DEFAULT_OUTLET_TARGETS.get(out_nm, {"gl_dept_code": "650" if is_mkt else "260", "chef_goal_pct": 50.0 if is_mkt else 28.0, "budget_fc_pct": 50.0 if is_mkt else 28.0})
        cfg.setdefault(out_nm, dict(def_m))
        for dk, dv in def_m.items():
            cfg[out_nm].setdefault(dk, dv)
    s["outlet_targets_config"] = cfg
    return cfg


def ensure_parent_gl_budget_config(db_data: Dict[str, Any]) -> List[Dict[str, Any]]:
    """
    Maintains the unified Parent GL Department Budget & Outlet Assignment table (`settings["parent_gl_budget_config"]`):
      - One row per Parent GL Department present in the hotel's Two-Tier Chart of Accounts
      - Tracks `assigned_outlets` (which property outlets roll into each Parent GL), `chef_goal_pct`, and `budget_fc_pct`
      - Automatically seeds sensible defaults from `outlet_targets_config` when first created
    """
    s = db_data.setdefault("settings", {})
    outlets = list(s.get("property_outlets") or DEFAULT_PROPERTY_OUTLETS)
    out_cfg = ensure_outlet_targets_config(db_data)
    gl_tbl = normalize_birchstreet_gl_table(s.get("birchstreet_gl_table") or s.get("birchstreet_gl_map"))

    saved_map = s.get("parent_gl_budget_config")
    if not isinstance(saved_map, dict):
        saved_map = {}

    depts_seen: List[Tuple[str, str]] = []
    seen_names: set = set()
    for r in gl_tbl:
        dn = str(r.get("gl_dept_name") or "260 — Food 11").strip()
        dc = str(r.get("gl_dept_code") or "").strip()
        if not dc:
            m_dc = re.match(r"^(\d{2,4})\b", dn)
            dc = m_dc.group(1) if m_dc else "260"
        if dn not in seen_names:
            seen_names.add(dn)
            depts_seen.append((dc, dn))
    depts_seen.sort(key=lambda x: (x[0], x[1]))

    rows: List[Dict[str, Any]] = []
    for dc, dn in depts_seen:
        dn_low = dn.lower()
        existing = saved_map.get(dn) if isinstance(saved_map.get(dn), dict) else None

        if existing is not None:
            raw_outs = existing.get("assigned_outlets")
            if isinstance(raw_outs, list):
                valid_outs = [o for o in raw_outs if o in outlets]
            elif isinstance(raw_outs, str):
                valid_outs = [o.strip() for o in raw_outs.split(",") if o.strip() in outlets]
            else:
                valid_outs = []
            c_goal = float(existing.get("chef_goal_pct", 28.0) or 28.0)
            b_pct = float(existing.get("budget_fc_pct", 28.0) or 28.0)
        else:
            # Infer default outlets & budget % cleanly from outlet_targets_config and GL dept type
            matched_outs = [
                o for o in outlets
                if str(out_cfg.get(o, {}).get("gl_dept_code", "")).strip() == dc
            ]
            if not matched_outs and any(k in dn_low for k in ("beverage", "bar")):
                matched_outs = [o for o in outlets if any(k in o.lower() for k in ("banquet", "restaurant", "bar", "lounge"))]
            if not matched_outs and any(k in dn_low for k in ("retail", "market", "coffee")):
                matched_outs = [o for o in outlets if any(k in o.lower() for k in ("coffee", "market", "gift", "retail"))]

            valid_outs = matched_outs
            if any(k in dn_low for k in ("beverage", "bar")):
                c_goal, b_pct = 20.0, 22.0
            elif any(k in dn_low for k in ("retail", "market", "coffee")):
                c_goal, b_pct = 50.0, 50.0
            elif any(k in dn_low for k in ("room",)):
                c_goal, b_pct = 100.0, 100.0
            elif valid_outs:
                first_o = valid_outs[0]
                c_goal = float(out_cfg.get(first_o, {}).get("chef_goal_pct", float(s.get("chef_goal_fc_pct", 25.0))))
                b_pct = float(out_cfg.get(first_o, {}).get("budget_fc_pct", float(s.get("corporate_budget_fc_pct", 28.0))))
            else:
                c_goal = float(s.get("chef_goal_fc_pct", 25.0) or 25.0)
                b_pct = float(s.get("corporate_budget_fc_pct", 28.0) or 28.0)

        saved_map[dn] = {
            "gl_dept_code": dc,
            "gl_dept_name": dn,
            "assigned_outlets": list(dict.fromkeys(valid_outs)),
            "chef_goal_pct": round(float(c_goal), 1),
            "budget_fc_pct": round(float(b_pct), 1),
        }
        sub_cnt = sum(1 for r in gl_tbl if str(r.get("gl_dept_name", "")).strip() == dn)
        rows.append({
            "gl_dept_code": dc,
            "gl_dept_name": dn,
            "assigned_outlets": list(saved_map[dn]["assigned_outlets"]),
            "assigned_outlets_str": ", ".join(saved_map[dn]["assigned_outlets"]),
            "chef_goal_pct": saved_map[dn]["chef_goal_pct"],
            "budget_fc_pct": saved_map[dn]["budget_fc_pct"],
            "sub_gl_count": sub_cnt,
        })

    s["parent_gl_budget_config"] = saved_map
    return rows


def sync_parent_gl_budgets_and_outlets(
    db_data: Dict[str, Any],
    edited_parent_rows: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Saves Parent GL Department Budgets & Outlet Assignments and ripples them cleanly into
    `outlet_targets_config` so Kitchen Analytics & Outlet Menu Engineering stay 100% synced!
    """
    s = db_data.setdefault("settings", {})
    outlets = list(s.get("property_outlets") or DEFAULT_PROPERTY_OUTLETS)
    out_lookup_low = {o.lower(): o for o in outlets}
    out_cfg = ensure_outlet_targets_config(db_data)
    new_parent_map: Dict[str, Dict[str, Any]] = {}

    for rw in (edited_parent_rows or []):
        dn = str(rw.get("gl_dept_name") or rw.get("Parent GL Department") or "").strip()
        if not dn:
            continue
        m_dc = re.match(r"^(\d{2,4})\b", dn)
        dc = str(rw.get("gl_dept_code") or (m_dc.group(1) if m_dc else "260")).strip()
        raw_outs = rw.get("assigned_outlets")
        if raw_outs is None:
            raw_outs = rw.get("Assigned Outlet(s)", "")
        if isinstance(raw_outs, list):
            parsed_o = [out_lookup_low[str(x).strip().lower()] for x in raw_outs if str(x).strip().lower() in out_lookup_low]
        else:
            parsed_o = []
            for tok in str(raw_outs or "").split(","):
                tl = tok.strip().lower()
                if not tl:
                    continue
                if tl in out_lookup_low:
                    parsed_o.append(out_lookup_low[tl])
                else:
                    # Also handle 3-name retail aliasing (Gift Shop / Made Market -> Coffee Shop)
                    canon = canonicalize_pos_outlet_name(tok.strip(), property_outlets=outlets)
                    if canon in outlets:
                        parsed_o.append(canon)
        parsed_o = list(dict.fromkeys(parsed_o))
        c_goal = round(float(rw.get("chef_goal_pct", rw.get("Chef Goal %", 28.0)) or 28.0), 1)
        b_pct = round(float(rw.get("budget_fc_pct", rw.get("Budget %", 28.0)) or 28.0), 1)

        new_parent_map[dn] = {
            "gl_dept_code": dc,
            "gl_dept_name": dn,
            "assigned_outlets": parsed_o,
            "chef_goal_pct": c_goal,
            "budget_fc_pct": b_pct,
        }

        # Sync food/retail parent GL budgets straight into `outlet_targets_config` (avoid letting beverage-only GL overwrite food goal!)
        is_bev_dept = any(k in dn.lower() for k in ("beverage", "bar"))
        if not is_bev_dept:
            for o_nm in parsed_o:
                out_cfg[o_nm] = {
                    "gl_dept_code": dc,
                    "chef_goal_pct": c_goal,
                    "budget_fc_pct": b_pct,
                }

    s["parent_gl_budget_config"] = new_parent_map
    s["outlet_targets_config"] = out_cfg
    return {"parent_count": len(new_parent_map), "outlet_targets": out_cfg}


def build_outlet_menu_engineering_matrix(db_data: Dict[str, Any], outlet_name: str = "All Outlets", pos_pmix_counts: Optional[Dict[str, int]] = None) -> Dict[str, Any]:
    out_cfg = ensure_outlet_targets_config(db_data)
    pmix = pos_pmix_counts if isinstance(pos_pmix_counts, dict) else (db_data.get("pos_pmix_sales") or {})
    recs = [r for r in db_data.get("plated_recipes", []) if not bool(r.get("is_archived", False)) and (outlet_name == "All Outlets" or str(r.get("outlet", "Banquets")) == outlet_name)]
    rows = []
    for r in recs:
        r_out = str(r.get("outlet", "Banquets"))
        o_m = out_cfg.get(r_out, {"gl_dept_code": "260", "chef_goal_pct": 28.0, "budget_fc_pct": 28.0})
        base_p = max(1.0, float(r.get("base_portions", 1) or 1))
        batch_c = 0.0
        for it in r.get("items", []):
            q_oz = float(it.get("qty", 0.0) or 0.0) * UNIT_TO_OZ.get(it.get("unit", "oz"), 1.0)
            if it.get("type") == "Sub-Recipe":
                batch_c += q_oz * get_sub_recipe_cost_per_oz(db_data, it.get("name", ""))
            else:
                dr_m = (float(db_data.get("settings", {}).get("drained_can_yield_pct", 70.0)) / 100.0) if bool(it.get("is_drained")) else 1.0
                p_m = max(0.1, float(it.get("prep_yield_pct", 100.0) or 100.0) / 100.0)
                batch_c += (q_oz / max(0.05, dr_m * p_m)) * get_ingredient_cost_per_oz(db_data, it.get("name", ""), apply_yield=True, sku=str(it.get("sku", "")))
        fry = get_recipe_fryer_oil_cost_and_oz(db_data, r, scale_factor=(1.0 / base_p), apply_fryer_toggle=(not is_beverage_recipe(r)))
        port_c = round((batch_c / base_p) + (float(fry["cost_dollars"]) if fry["applies"] else 0.0), 2)
        sell_p = round(float(r.get("current_menu_price", 20.0) or 20.0), 2)
        gm_d = round(sell_p - port_c, 2)
        fc_p = round((port_c / sell_p) * 100.0, 1) if sell_p > 0 else 0.0
        goal_p, bud_p = float(o_m.get("chef_goal_pct", 28.0)), float(o_m.get("budget_fc_pct", 28.0))
        q_sold = int(pmix.get(r["name"], 0) or 0)
        rows.append({"Outlet": r_out, "GL Dept": o_m.get("gl_dept_code", "260"), "Division": "Beverage" if is_beverage_recipe(r) else "Food", "Recipe / Menu Item": r["name"], "Category": r.get("category", "Entrees"), "Portion Cost ($)": port_c, "Sell Price ($)": sell_p, "Gross Margin ($)": gm_d, "Cost %": fc_p, "Goal %": goal_p, "Budget %": bud_p, "POS Qty Sold": q_sold, "Theo. POS Sales ($)": round(q_sold * sell_p, 2), "Margin Status": "✅ At/Under Goal" if fc_p <= goal_p else ("🟡 Within Budget" if fc_p <= bud_p else "🚨 Over Budget")})
    has_pmix = any(rw["POS Qty Sold"] > 0 for rw in rows)
    if rows:
        avg_gm = sum(rw["Gross Margin ($)"] for rw in rows) / len(rows)
        avg_q = (sum(rw["POS Qty Sold"] for rw in rows) / len(rows)) if has_pmix else 0.0
        for rw in rows:
            if has_pmix:
                hm, hv = rw["Gross Margin ($)"] >= avg_gm, rw["POS Qty Sold"] >= avg_q
                rw["Menu Quadrant"] = "⭐ Star" if (hm and hv) else ("🐎 Plowhorse" if (not hm and hv) else ("🧩 Puzzle" if (hm and not hv) else "🐕 Dog"))
            else:
                rw["Menu Quadrant"] = "⭐ High-Margin Spec" if rw["Gross Margin ($)"] >= avg_gm else "📐 Standard Spec"
    return {"rows": sorted(rows, key=lambda x: (x["Outlet"], -x["Gross Margin ($)"])), "spec_count": len(rows), "avg_cost_pct": round(sum(rw["Cost %"] for rw in rows) / len(rows), 1) if rows else 0.0, "over_budget_count": sum(1 for rw in rows if rw["Margin Status"].startswith("🚨")), "has_pos_pmix": has_pmix}


def extract_digital_pdf_invoice_dataframe(pdf_bytes: bytes) -> Any:
    import pandas as pd
    extracted_rows, raw_lines = [], []
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for pg in pdf.pages:
                for tbl in (pg.extract_tables() or []):
                    if len(tbl) >= 2:
                        hdr = [str(c or "").strip() for c in tbl[0]]
                        if any(any(k in h.lower() for k in ["desc", "item", "price", "amount", "pack", "sku"]) for h in hdr):
                            for tr in tbl[1:]:
                                if tr and any(str(x or "").strip() for x in tr):
                                    extracted_rows.append({(hdr[i] if i < len(hdr) and hdr[i] else f"Col_{i+1}"): str(v or "").strip() for i, v in enumerate(tr)})
                raw_lines.extend((pg.extract_text() or "").splitlines())
    except Exception:
        import pypdf
        for pg in pypdf.PdfReader(io.BytesIO(pdf_bytes)).pages:
            raw_lines.extend((pg.extract_text() or "").splitlines())
    if extracted_rows:
        df_t = pd.DataFrame(extracted_rows)
        for c in df_t.columns:
            if any(k in str(c).lower() for k in ["price", "cost", "ext", "amt", "amount"]):
                ns = pd.to_numeric(df_t[c].astype(str).str.replace(r"[$,\s]", "", regex=True), errors="coerce")
                if ns.notna().sum() > 0:
                    df_t[c] = ns.fillna(0.0)
        return df_t
    cur_po, fb = "", []
    line_re = re.compile(r"^\s*([A-Z0-9\-]{3,16})\s+(.+?)\s+(\d+\s*/\s*[0-9A-Z.#\-\s]{1,10}|\d+\s*(?:LB|LBA|CS|CT|GAL|OZ|EA|#10))\s+\$?(\d{1,4}(?:,\d{3})*\.\d{2})\b", re.IGNORECASE)
    for ln in raw_lines:
        m_po = re.search(r"\b(PO\d{2,5}-\d{2,6}|PO#?\s*[A-Z0-9\-]{4,14})\b", ln, re.IGNORECASE)
        if m_po:
            cur_po = m_po.group(1).replace(" ", "")
        m_l = line_re.search(ln)
        if m_l:
            fb.append({"PO #": cur_po, "SKU": m_l.group(1).strip(), "Item Description": m_l.group(2).strip(), "Pack/Size": m_l.group(3).strip(), "Invoice Price": float(m_l.group(4).replace(",", ""))})
    return pd.DataFrame(fb) if fb else pd.DataFrame(columns=["PO #", "SKU", "Item Description", "Pack/Size", "Invoice Price"])


def log_paper_ticket_or_expense_run(db_data: Dict[str, Any], mode: str, vendor_or_store: str, vendor_invoice_num: str, hotel_po_num: str, entry_date_str: str, line_items: List[Dict[str, Any]], tax_paid_dollars: float = 0.0) -> Dict[str, Any]:
    is_exp = (mode == "expense_run")
    gl_tbl = normalize_birchstreet_gl_table(db_data.get("settings", {}).get("birchstreet_gl_table"))
    valid = [ln for ln in (line_items or []) if str(ln.get("description", "")).strip() and float(ln.get("unit_price", 0.0) or 0.0) > 0]
    if not valid:
        return {"ok": False, "reason": "Add at least one priced item line to commit."}
    pretax = sum(float(ln.get("qty", 1.0) or 1.0) * float(ln.get("unit_price", 0.0) or 0.0) for ln in valid)
    tax_d = round(max(0.0, float(tax_paid_dollars or 0.0)), 2)
    exp_ledger = db_data.setdefault("chef_expense_runs", [])
    cnt, gl_rows = 0, []
    for idx, ln in enumerate(valid, 1):
        desc, qty_v, u_prc = str(ln["description"]).strip(), max(0.01, float(ln.get("qty", 1.0) or 1.0)), round(float(ln["unit_price"]), 2)
        pk_str = str(ln.get("pack_size_str", "1/LB") or "1/LB").strip()
        p_mode = str(ln.get("pricing_mode", "Per LB" if "/LB" in pk_str.upper() else "Per Case"))
        l_sub = round(qty_v * u_prc, 2)
        l_tax = round((l_sub / pretax) * tax_d, 2) if (is_exp and pretax > 0) else 0.0
        raw_sk = str(ln.get("sku", "")).strip()
        if is_exp:
            sku_id = raw_sk if raw_sk.startswith("EXP-") else f"EXP-{re.sub(r'[^A-Z0-9]+', '', desc.upper())[:8] or f'ITEM{idx}'}"
            disp_nm = desc if f"({vendor_or_store})" in desc else f"{desc} ({vendor_or_store})"
        else:
            sku_id = raw_sk or f"PT-{re.sub(r'[^A-Z0-9]+', '', vendor_or_store.upper())[:4]}-{len(db_data.get('ingredients', [])) + idx}"
            disp_nm = desc
        d_n, f_n, p_n, s_n = classify_ingredient_taxonomy_v3(disp_nm, vendor_or_store, pk_str)
        _, pq, pu, _ = parse_usf_pack_size(pk_str)
        ex = get_ingredient_obj(db_data, sku=sku_id)
        if ex is None:
            ex = {"sku": sku_id, "birchstreet_id": hotel_po_num or vendor_invoice_num or "PAPER-TKT", "name": disp_nm, "vendor_invoice_desc": desc, "vendor": vendor_or_store, "brand": vendor_or_store, "brand_tier": "💳 Expense Run / Retail" if is_exp else "🥩 Local / Specialty", "department": d_n, "canonical_family": f_n, "primal_subgroup": p_n, "cut_spec": s_n, "pack_size_str": pk_str, "pricing_mode": p_mode, "price": u_prc, "last_price": u_prc, "pack_qty": pq, "pack_unit": pu, "yield_pct": get_standard_culinary_yield(disp_nm, d_n, f_n, s_n), "spike_alert_pct": 5.0, "gpo_status": "💳 Expense Run / Retail" if is_exp else "🥩 Local / Specialty Exempt", "sku_status": "✅ Active (Secondary Retail)" if is_exp else "✅ Active", "is_archived": False}
            db_data.setdefault("ingredients", []).append(ex)
        else:
            ex.update({"last_price": ex.get("price", u_prc), "price": u_prc, "pack_size_str": pk_str, "pack_qty": pq, "pack_unit": pu, "pricing_mode": p_mode, "vendor": vendor_or_store})
        f_gl = resolve_birchstreet_gl_full(ex, gl_tbl)
        ex.update({"gl_dept_code": f_gl["gl_dept_code"], "gl_dept_name": f_gl["gl_dept_name"], "gl_class": f_gl["gl_name"], "gl_code": f_gl["gl_code"], "gl_account_type": f_gl["account_type"]})
        cnt += 1
        gl_rows.append({"Date": entry_date_str, "Store / Purveyor": vendor_or_store, "Receipt / Invoice #": vendor_invoice_num or "N/A", "Hotel PO #": hotel_po_num or "P-Card", "Item Description": disp_nm, "Qty": qty_v, "Unit Price ($)": u_prc, "Pre-Tax ($)": l_sub, "Tax Rolled Into GL ($)": l_tax, "GL Coded Total ($)": round(l_sub + l_tax, 2), "2-Tier GL Account": str(ln.get("gl_override") or f"{f_gl['gl_dept_code']}-{f_gl['gl_code']} ({f_gl['gl_name']})")})
    if is_exp:
        exp_ledger.extend(gl_rows)
    else:
        db_data.setdefault("committed_invoice_registry", []).append({"committed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "vendor": vendor_or_store, "vendor_invoice_number": vendor_invoice_num, "po_numbers": [hotel_po_num] if hotel_po_num else [], "sku_count": cnt, "batch_fingerprint": f"PAPER::{vendor_or_store}::{vendor_invoice_num}::{hotel_po_num}"})
    return {"ok": True, "mode": mode, "sku_count": cnt, "pretax_subtotal": round(pretax, 2), "tax_paid_dollars": tax_d, "grand_total_with_tax": round(pretax + tax_d, 2), "rows_logged": gl_rows}


def build_month_end_chef_expense_report_excel_bytes(db_data: Dict[str, Any]) -> bytes:
    import pandas as pd
    runs = list(db_data.get("chef_expense_runs", []))
    prop_nm = db_data.get("settings", {}).get("property_name", "Hotel Property")
    if not runs:
        return build_printable_excel_bytes(f"MONTH-END CHEF P-CARD & EXPENSE REPORT — {prop_nm}", "No Expense Runs logged yet", {"GL Coding Summary": pd.DataFrame([{"Status": "No Expense Runs logged this period yet."}])})
    det_df = pd.DataFrame(runs)
    gl_grp = det_df.groupby("2-Tier GL Account", as_index=False)[["Pre-Tax ($)", "Tax Rolled Into GL ($)", "GL Coded Total ($)"]].sum().sort_values("GL Coded Total ($)", ascending=False)
    return build_printable_excel_bytes(f"MONTH-END CHEF P-CARD & EXPENSE REPORT — {prop_nm}", f"{len(runs)} Receipt Line(s) • Total (Incl. GL-Coded Tax): ${float(det_df['GL Coded Total ($)'].sum()):,.2f}", {"1. 2-Tier GL Summary": gl_grp, "2. Receipt Line Detail": det_df})


def evaluate_banquet_labor_and_server_ratios(db_data: Dict[str, Any], guests: int, service_style: str, event_revenue: float, service_hours: float = 3.5, has_bar: bool = True, standards_override: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    std = dict(DEFAULT_BANQUET_LABOR_STANDARDS)
    if isinstance(db_data.get("settings", {}).get("banquet_labor_standards"), dict):
        std.update(db_data["settings"]["banquet_labor_standards"])
    if isinstance(standards_override, dict):
        std.update(standards_override)
    g_cnt = max(1, int(guests or 1))
    st_low = str(service_style or "Banquet Plated").lower()
    if "plated" in st_low:
        ratio, style_lbl = max(5, int(std["plated_guests_per_server"])), f"Plated (1 : {int(std['plated_guests_per_server'])})"
    elif "reception" in st_low or "hors" in st_low:
        ratio, style_lbl = max(5, int(std["reception_guests_per_server"])), f"Reception (1 : {int(std['reception_guests_per_server'])})"
    else:
        ratio, style_lbl = max(5, int(std["buffet_guests_per_server"])), f"Buffet (1 : {int(std['buffet_guests_per_server'])})"
    srv_req = max(1, int(math.ceil(g_cnt / float(ratio))))
    cap_req = 1 if g_cnt >= 40 else 0
    bt_req = max(1, int(math.ceil(g_cnt / float(max(15, int(std["guests_per_bartender"])))))) if has_bar else 0
    shift_hrs = round(max(3.0, float(service_hours or 3.5) + float(std["setup_teardown_buffer_hours"])), 2)
    load_m = 1.0 + (max(0.0, float(std["payroll_tax_benefit_load_pct"])) / 100.0)
    srv_c = srv_req * shift_hrs * float(std["server_base_hourly_wage"]) * load_m
    cap_c = cap_req * shift_hrs * float(std["captain_hourly_wage"]) * load_m
    bt_c = bt_req * shift_hrs * float(std["bartender_hourly_wage"]) * load_m
    tot_lab = round(srv_c + cap_c + bt_c, 2)
    rev = max(0.0, float(event_revenue or 0.0))
    cap_pct = max(1.0, float(std["corporate_labor_cap_pct"]))
    allowed = round(rev * (cap_pct / 100.0), 2)
    var_d = round(allowed - tot_lab, 2)
    max_srv = max(0, int(math.floor(max(0.0, allowed - cap_c - bt_c) / max(1.0, shift_hrs * float(std["server_base_hourly_wage"]) * load_m))))
    return {"style_ratio_label": style_lbl, "guests": g_cnt, "servers_required": srv_req, "captains_required": cap_req, "bartenders_required": bt_req, "total_headcount": srv_req + cap_req + bt_req, "shift_hours_each": shift_hrs, "total_staff_hours": round((srv_req + cap_req + bt_req) * shift_hrs, 1), "projected_labor_dollars": tot_lab, "corporate_cap_pct": cap_pct, "allowed_labor_budget": allowed, "projected_labor_pct": round((tot_lab / rev) * 100.0, 2) if rev > 0 else 0.0, "labor_cushion_or_overage": var_d, "within_corporate_cap": var_d >= 0.0, "max_servers_at_corp_cap": max_srv}


def build_hosted_vs_cash_breakeven_curve(guests: int, package_price_per_guest: float = 32.0, consumption_price_per_drink: float = 13.0, cost_per_drink: float = 2.15, service_charge_pct: float = 24.0, alcohol_tax_pct: float = 13.5) -> Dict[str, Any]:
    g_cnt = max(1, int(guests or 1))
    net_div = (1.0 + max(0.0, float(service_charge_pct)) / 100.0) * (1.0 + max(0.0, float(alcohol_tax_pct)) / 100.0)
    pkg_net = (g_cnt * float(package_price_per_guest)) / net_div
    be_dpg = round(float(package_price_per_guest) / float(consumption_price_per_drink), 2) if consumption_price_per_drink > 0 else 0.0
    rows = []
    for i in range(19):
        dpg = round(0.5 + 0.25 * i, 2)
        tot_d = g_cnt * dpg
        cogs = tot_d * float(cost_per_drink)
        rows.append({"Drinks / Guest": dpg, "Bar Model": "Hosted Package Net GP ($)", "Net Profit ($)": round(pkg_net - cogs, 2), "Breakeven": be_dpg})
        rows.append({"Drinks / Guest": dpg, "Bar Model": "Per-Drink / Cash Net GP ($)", "Net Profit ($)": round(((tot_d * float(consumption_price_per_drink)) / net_div) - cogs, 2), "Breakeven": be_dpg})
    return {"breakeven_drinks_per_guest": be_dpg, "curve_rows": rows}


def build_neutral_corporate_spec_book_pdf_bytes(
    db_data: Dict[str, Any],
    recipe_names: List[str],
    book_title: str = "CORPORATE CULINARY & BEVERAGE BRAND STANDARDS",
    company_name: str = "Hospitality Management Group",
    logo_bytes: Optional[bytes] = None,
) -> bytes:
    """
    Zero-Dependency Pure-Python Multi-Page Neutral Corporate Brand Spec Book PDF Builder:
      - Renders crisp Charcoal-Slate (`#1E293B`) & White print-ready Brand Recipe Cards on 8.5"x11" Letter pages
        with ZERO external PDF libraries (100% Windows/Mac/Cloud safe!).
      - Supports optional uploaded Management Co. / Brand Logo (`.png` / `.jpg`) via native PDF `/DCTDecode` Image XObject!
    """
    pw, ph = 612.0, 792.0
    rec_map = {r["name"]: r for r in db_data.get("plated_recipes", [])}
    picked = [rec_map[nm] for nm in (recipe_names or []) if nm in rec_map] or list(rec_map.values())[:3]

    def _esc(s: Any) -> str:
        c_s = (
            str(s or "")
            .replace("•", "-").replace("—", "-").replace("–", "-")
            .replace("°", " deg ").replace("™", "(TM)").replace("↳", "->")
        )
        lat = c_s.encode("latin-1", errors="replace").decode("latin-1")
        return lat.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    jpeg_logo_bytes: Optional[bytes] = None
    logo_w_px, logo_h_px = 120, 40
    if logo_bytes:
        try:
            from PIL import Image as _PILImg
            im = _PILImg.open(io.BytesIO(logo_bytes)).convert("RGB")
            logo_w_px, logo_h_px = im.size
            jbuf = io.BytesIO()
            im.save(jbuf, format="JPEG", quality=88)
            jpeg_logo_bytes = jbuf.getvalue()
        except Exception:
            jpeg_logo_bytes = None

    page_streams: List[bytes] = []
    for idx_p, rec in enumerate(picked, 1):
        ops: List[str] = []
        ops.append("0.80 0.84 0.88 RG 1.00 w 32 32 548 728 re S")
        y_top = 730.0
        tx_x = 46.0
        if jpeg_logo_bytes:
            sc = min(110.0 / max(1.0, float(logo_w_px)), 36.0 / max(1.0, float(logo_h_px)))
            dw, dh = logo_w_px * sc, logo_h_px * sc
            ops.append(f"q {dw:.2f} 0 0 {dh:.2f} 46.00 {y_top - dh + 10:.2f} cm /Im1 Do Q")
            tx_x = 46.0 + dw + 14.0

        ops.append(f"0.28 0.33 0.41 rg BT /F2 9.50 Tf 1 0 0 1 {tx_x:.2f} {y_top:.2f} Tm ({_esc(company_name.upper())}) Tj ET")
        ops.append(f"0.12 0.16 0.23 rg BT /F2 14.50 Tf 1 0 0 1 {tx_x:.2f} {y_top - 17:.2f} Tm ({_esc(book_title)}) Tj ET")

        div_lbl = "Beverage Spec" if is_beverage_recipe(rec) else "Culinary Spec"
        hdr_banner = f"{rec['name']}  ({div_lbl} - {rec.get('category', 'Standard')})"
        ops.append("0.118 0.161 0.231 rg 44 672 524 28 re f")
        ops.append(f"1 1 1 rg BT /F2 12.50 Tf 1 0 0 1 54 681 Tm ({_esc(hdr_banner)}) Tj ET")

        nut = calculate_recipe_fda_nutrition_and_allergens(db_data, rec["name"])
        alg_s = ", ".join(nut.get("allergens", [])) or "None Detected"
        ops.append("0.945 0.961 0.976 rg 44 646 524 22 re f")
        meta_line = f"Outlet: {rec.get('outlet', 'Banquets')}   |   Base Yield: {int(rec.get('base_portions', 1))} Portion(s)   |   Cook Time: {int(rec.get('cook_time_mins', 0))} mins   |   FDA Big-9: {alg_s}"
        ops.append(f"0.06 0.09 0.16 rg BT /F2 8.50 Tf 1 0 0 1 52 654 Tm ({_esc(meta_line[:115])}) Tj ET")

        ops.append("0.278 0.333 0.412 rg 44 618 524 20 re f")
        ops.append("1 1 1 rg BT /F2 8.80 Tf 1 0 0 1 50 625 Tm (TIER / TYPE) Tj ET")
        ops.append("1 1 1 rg BT /F2 8.80 Tf 1 0 0 1 150 625 Tm (COMPONENT SPECIFICATION) Tj ET")
        ops.append("1 1 1 rg BT /F2 8.80 Tf 1 0 0 1 395 625 Tm (EP QTY) Tj ET")
        ops.append("1 1 1 rg BT /F2 8.80 Tf 1 0 0 1 445 625 Tm (UNIT) Tj ET")
        ops.append("1 1 1 rg BT /F2 8.80 Tf 1 0 0 1 492 625 Tm (PREP / FLAGS) Tj ET")

        cur_y = 600.0
        for idx_i, it in enumerate(rec.get("items", [])[:18]):
            if idx_i % 2 == 1:
                ops.append(f"0.965 0.975 0.985 rg 44 {cur_y - 4:.2f} 524 17 re f")
            t_b = "-> T2 House Prep" if it.get("type") == "Sub-Recipe" else "T1 Ingredient"
            fl = [x for x in ["Drained" if it.get("is_drained") else "", "Fried" if it.get("is_fried") else ""] if x]
            fl_s = ", ".join(fl) or "Standard"
            q_str = f"{float(it.get('qty', 0.0)):g}"
            nm_str = str(it.get("name", ""))[:44]
            u_str = str(it.get("unit", "oz"))
            ops.append(f"0.06 0.09 0.16 rg BT /F1 8.80 Tf 1 0 0 1 50 {cur_y:.2f} Tm ({_esc(t_b)}) Tj ET")
            ops.append(f"0.06 0.09 0.16 rg BT /F1 8.80 Tf 1 0 0 1 150 {cur_y:.2f} Tm ({_esc(nm_str)}) Tj ET")
            ops.append(f"0.06 0.09 0.16 rg BT /F2 8.80 Tf 1 0 0 1 395 {cur_y:.2f} Tm ({_esc(q_str)}) Tj ET")
            ops.append(f"0.06 0.09 0.16 rg BT /F1 8.80 Tf 1 0 0 1 445 {cur_y:.2f} Tm ({_esc(u_str)}) Tj ET")
            ops.append(f"0.28 0.33 0.41 rg BT /F1 8.50 Tf 1 0 0 1 492 {cur_y:.2f} Tm ({_esc(fl_s[:14])}) Tj ET")
            cur_y -= 17.5

        cur_y -= 12.0
        ops.append(f"0.12 0.16 0.23 rg BT /F2 10.00 Tf 1 0 0 1 46 {cur_y:.2f} Tm (STANDARD EXECUTION & PLATING METHOD:) Tj ET")
        cur_y -= 16.0
        raw_notes = str(rec.get("prep_notes") or rec.get("firing_spec") or "1. Execute to corporate culinary standard.").splitlines()
        for nl in raw_notes[:12]:
            for wrapped in _word_wrap_label_lines(nl.strip(), max_chars=92, max_lines=3):
                if cur_y < 58.0:
                    break
                ops.append(f"0.06 0.09 0.16 rg BT /F1 9.20 Tf 1 0 0 1 50 {cur_y:.2f} Tm ({_esc(wrapped)}) Tj ET")
                cur_y -= 13.5

        foot_s = f"{company_name} | Standardized Brand Spec Card - Page {idx_p} of {len(picked)}"
        ops.append(f"0.40 0.45 0.52 rg BT /F1 8.00 Tf 1 0 0 1 46 42 Tm ({_esc(foot_s)}) Tj ET")
        page_streams.append(("\n".join(ops) + "\n").encode("latin-1", errors="replace"))

    objs: List[bytes] = [b"<< /Type /Catalog /Pages 2 0 R >>", b""]
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>")
    logo_obj_id = None
    if jpeg_logo_bytes:
        logo_obj_id = 5
        objs.append(
            f"<< /Type /XObject /Subtype /Image /Width {logo_w_px} /Height {logo_h_px} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length {len(jpeg_logo_bytes)} >>\nstream\n".encode("ascii")
            + jpeg_logo_bytes + b"\nendstream"
        )

    page_obj_ids: List[int] = []
    for st_b in page_streams:
        p_id = len(objs) + 1
        c_id = p_id + 1
        page_obj_ids.append(p_id)
        xobj_part = f" /XObject << /Im1 {logo_obj_id} 0 R >>" if logo_obj_id else ""
        objs.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {pw:.2f} {ph:.2f}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >>{xobj_part} >> /Contents {c_id} 0 R >>".encode("ascii")
        )
        objs.append(f"<< /Length {len(st_b)} >>\nstream\n".encode("ascii") + st_b + b"endstream")

    kids_str = " ".join(f"{pid} 0 R" for pid in page_obj_ids)
    objs[1] = f"<< /Type /Pages /Kids [{kids_str}] /Count {len(page_obj_ids)} >>".encode("ascii")

    out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets: List[int] = []
    for idx_o, ob in enumerate(objs, 1):
        offsets.append(len(out))
        out.extend(f"{idx_o} 0 obj\n".encode("ascii"))
        out.extend(ob)
        out.extend(b"\nendobj\n")
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode("ascii"))
    for off in offsets:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii"))
    return bytes(out)


def canonicalize_pos_outlet_name(
    raw_outlet: str,
    property_outlets: Optional[List[str]] = None,
) -> str:
    """
    Normalizes daily POS / Agilysys InfoGenesis Revenue Center names into the hotel's clean outlet structure:
      - `Gift Shop` / `Made Market` / `Coffee Shop` / `Market` / `Grab & Go` / `Cafe` -> single unified Retail/Coffee outlet
      - `IRD` / `In-Room Dining` / `Room Service` -> IRD outlet
      - `Restaurant` / `Dining Room` / `Bar & Grill` / `Lounge` -> Restaurant outlet
      - `Banquets` / `Catering` -> returns `"__BANQUET_EXCLUDED__"` (settled via Delphi BEOs -> Group Folio -> ProfitSword, NOT outlet POS PMIX!)
    """
    raw = str(raw_outlet or "").strip()
    low = raw.lower()
    outs = [str(o).strip() for o in (property_outlets or DEFAULT_PROPERTY_OUTLETS) if str(o).strip()]

    def _pick_match(keywords: Tuple[str, ...], fallback: str) -> str:
        for o in outs:
            ol = o.lower()
            if any(k in ol for k in keywords):
                return o
        return fallback

    if any(k in low for k in ("banquet", "catering", "ballroom", "event check")):
        return "__BANQUET_EXCLUDED__"
    if any(k in low for k in ("gift shop", "giftshop", "made market", "mademarket", "coffee shop", "coffeeshop", "coffee", "market", "grab & go", "grab and go", "cafe", "café", "pantry", "sundries")):
        return _pick_match(("coffee", "market", "gift", "cafe", "grab"), "Coffee Shop")
    if any(k in low for k in ("ird", "in-room", "in room", "room service", "room svc")):
        return _pick_match(("ird", "room service", "in-room"), "IRD")
    if any(k in low for k in ("restaurant", "dining", "grill", "bistro", "kitchen", "bar", "lounge", "pub", "tavern")):
        return _pick_match(("restaurant", "dining", "grill", "bistro"), "Restaurant")
    for o in outs:
        if o.lower() == low:
            return o
    return raw or _pick_match(("restaurant",), "Restaurant")


def parse_agilysys_pos_pmix_upload(
    file_obj: Any,
    filename: str,
    property_outlets: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    Parses daily Agilysys InfoGenesis / hotel POS PMIX sales (.csv / .xlsx) for operating F&B outlets
    (Restaurant, IRD, and unified Made Market / Coffee Shop / Gift Shop).
    Automatically aliases Gift Shop / Made Market / Coffee Shop into one retail outlet and skips any
    accidental Banquet/Catering summary lines so they never double-count against Delphi BEOs!
    """
    import pandas as pd
    df = pd.read_csv(file_obj) if str(filename or "").lower().endswith(".csv") else pd.read_excel(file_obj)
    if df.empty:
        return {"ok": False, "reason": "Uploaded POS report was empty."}
    cols = list(df.columns)
    i_col = next((c for c in cols if any(k in str(c).lower() for k in ["item", "menu", "dish", "product", "name", "desc"])), cols[0])
    q_col = next((c for c in cols if any(k in str(c).lower() for k in ["qty", "sold", "count", "quantity", "units"])), None)
    r_col = next((c for c in cols if any(k in str(c).lower() for k in ["sales", "rev", "net", "amount", "gross"])), None)
    o_col = next((c for c in cols if any(k in str(c).lower() for k in ["outlet", "rvc", "revenue center", "rev center", "profit center", "dept", "department", "location"])), None)

    pmix: Dict[str, int] = {}
    outlet_breakdown: Dict[str, Dict[str, Any]] = {}
    tot_rev = 0.0
    banquet_rows_skipped = 0

    for _, rw in df.iterrows():
        nm = str(rw.get(i_col, "")).strip()
        if not nm or nm.lower() in ("nan", "total", "subtotal", "grand total"):
            continue
        canon_out = ""
        if o_col is not None:
            raw_o = str(rw.get(o_col, "") or "").strip()
            if raw_o and raw_o.lower() != "nan":
                canon_out = canonicalize_pos_outlet_name(raw_o, property_outlets=property_outlets)
                if canon_out == "__BANQUET_EXCLUDED__":
                    banquet_rows_skipped += 1
                    continue

        q_val = max(0, int(float(str(rw.get(q_col, 0) or 0).replace(",", ""))) if q_col else 1)
        r_val = max(0.0, float(str(rw.get(r_col, 0.0) or 0.0).replace("$", "").replace(",", "")) if r_col else 0.0)
        pmix[nm] = pmix.get(nm, 0) + q_val
        tot_rev += r_val
        if canon_out:
            ob = outlet_breakdown.setdefault(canon_out, {"units": 0, "revenue": 0.0})
            ob["units"] += q_val
            ob["revenue"] = round(ob["revenue"] + r_val, 2)

    return {
        "ok": True,
        "distinct_items": len(pmix),
        "total_units_sold": sum(pmix.values()),
        "total_pos_revenue": round(tot_rev, 2),
        "pmix_counts": pmix,
        "outlet_breakdown": outlet_breakdown,
        "banquet_rows_skipped": banquet_rows_skipped,
    }


def _parse_money_cell(val: Any) -> float:
    s = str(val or "").strip()
    if not s or s.lower() in ("nan", "none", "-", "—"):
        return 0.0
    neg = s.startswith("(") and s.endswith(")")
    cleaned = re.sub(r"[^0-9.-]", "", s)
    try:
        num = float(cleaned)
        return -abs(num) if neg else num
    except ValueError:
        return 0.0


def parse_daily_fb_sales_revenue_upload(
    file_obj: Any,
    filename: str,
    property_outlets: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    Engine 1 — Daily Outlet POS Sales Report (Raw F&B Revenue Splits):
      - Parses daily Agilysys InfoGenesis / hotel POS revenue split reports (.csv or .xlsx)
      - Rolls `Gift Shop`, `Made Market`, and `Coffee Shop` automatically into one unified retail outlet
      - Splits Food Revenue vs. Beverage Revenue per outlet (`Restaurant`, `IRD`, `Coffee Shop / Made Market`)
      - Skips Banquet/Catering summary lines so daily outlet POS splits never double-count Delphi BEOs!
    """
    import pandas as pd

    df = pd.read_csv(file_obj) if str(filename or "").lower().endswith(".csv") else pd.read_excel(file_obj)
    if df.empty:
        return {"ok": False, "reason": "Uploaded daily sales report was empty."}

    cols = list(df.columns)
    o_col = next(
        (c for c in cols if any(k in str(c).lower() for k in ["outlet", "rvc", "revenue center", "rev center", "profit center", "dept", "department", "location", "center"])),
        cols[0],
    )
    f_col = next((c for c in cols if "food" in str(c).lower() and any(k in str(c).lower() for k in ["rev", "sale", "net", "gross", "amt", "$"]) or str(c).strip().lower() == "food"), None)
    b_col = next((c for c in cols if any(b in str(c).lower() for b in ["bev", "bar", "liquor", "alcohol", "wine", "beer"]) and any(k in str(c).lower() for k in ["rev", "sale", "net", "gross", "amt", "$"]) or str(c).strip().lower() in ("beverage", "bev", "bar")), None)
    t_col = next((c for c in cols if c not in (o_col, f_col, b_col) and any(k in str(c).lower() for k in ["total", "net sales", "sales", "revenue", "rev", "amount", "gross"])), None)
    d_col = next((c for c in cols if any(k in str(c).lower() for k in ["date", "day", "business"])), None)

    by_outlet: Dict[str, Dict[str, float]] = {}
    banquet_rows_skipped = 0
    detected_dates: List[str] = []

    for _, rw in df.iterrows():
        raw_o = str(rw.get(o_col, "") or "").strip()
        if not raw_o or raw_o.lower() in ("nan", "total", "subtotal", "grand total", "all outlets"):
            continue
        canon_o = canonicalize_pos_outlet_name(raw_o, property_outlets=property_outlets)
        if canon_o == "__BANQUET_EXCLUDED__":
            banquet_rows_skipped += 1
            continue

        if d_col is not None:
            dv = str(rw.get(d_col, "") or "").strip()
            if dv and dv.lower() != "nan" and dv not in detected_dates:
                detected_dates.append(dv)

        f_v = max(0.0, _parse_money_cell(rw.get(f_col))) if f_col is not None else 0.0
        b_v = max(0.0, _parse_money_cell(rw.get(b_col))) if b_col is not None else 0.0
        t_v = max(0.0, _parse_money_cell(rw.get(t_col))) if t_col is not None else 0.0
        if f_col is None and b_col is None and t_v > 0.0:
            f_v = t_v
        row_tot = round(f_v + b_v, 2) if (f_v + b_v) > 0.0 else round(t_v, 2)
        if row_tot <= 0.0 and f_v <= 0.0 and b_v <= 0.0:
            continue

        slot = by_outlet.setdefault(canon_o, {"food": 0.0, "bev": 0.0, "total": 0.0})
        slot["food"] = round(slot["food"] + f_v, 2)
        slot["bev"] = round(slot["bev"] + b_v, 2)
        slot["total"] = round(slot["total"] + row_tot, 2)

    tot_food = round(sum(v["food"] for v in by_outlet.values()), 2)
    tot_bev = round(sum(v["bev"] for v in by_outlet.values()), 2)
    tot_fb = round(sum(v["total"] for v in by_outlet.values()), 2)
    if tot_fb <= 0.0:
        return {"ok": False, "reason": "No outlet F&B revenue rows detected (check column headers for Outlet + Food/Bev/Total Sales)."}

    outlet_rows = []
    for o_nm, vals in sorted(by_outlet.items(), key=lambda kv: -kv[1]["total"]):
        share_pct = round((vals["total"] / tot_fb) * 100.0, 1) if tot_fb > 0 else 0.0
        outlet_rows.append({
            "Outlet": o_nm,
            "Food Revenue ($)": vals["food"],
            "Beverage Revenue ($)": vals["bev"],
            "Total F&B Revenue ($)": vals["total"],
            "Share (%)": share_pct,
        })

    return {
        "ok": True,
        "outlet_rows": outlet_rows,
        "total_food_revenue": tot_food,
        "total_bev_revenue": tot_bev,
        "total_fb_revenue": tot_fb,
        "outlet_count": len(outlet_rows),
        "banquet_rows_skipped": banquet_rows_skipped,
        "business_date": detected_dates[0] if len(detected_dates) == 1 else (f"{detected_dates[0]} → {detected_dates[-1]}" if len(detected_dates) > 1 else ""),
    }


def parse_quarterly_pos_pmix_batch(
    files_list: List[Tuple[Any, str]],
    property_outlets: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    Engine 2 — Quarterly / Multi-Month Menu Engineering PMIX Aggregator:
      - Accepts 1 or multiple monthly Agilysys InfoGenesis PMIX exports (.csv / .xlsx)
      - Sums item quantities sold and revenue across all uploaded months/quarters
      - Applies 3-name retail aliasing (`Gift Shop` / `Made Market` / `Coffee Shop`) and excludes Banquet rows
      - Feeds `build_outlet_menu_engineering_matrix()` for quarterly Stars / Plowhorses / Puzzles / Dogs analysis!
    """
    if not files_list:
        return {"ok": False, "reason": "No PMIX files provided."}

    merged_pmix: Dict[str, int] = {}
    merged_outlets: Dict[str, Dict[str, Any]] = {}
    tot_rev = 0.0
    tot_banq_skipped = 0
    loaded_names: List[str] = []
    errors: List[str] = []

    for f_obj, fn in files_list:
        try:
            res = parse_agilysys_pos_pmix_upload(f_obj, fn, property_outlets=property_outlets)
        except Exception as exc:
            errors.append(f"{fn}: {exc}")
            continue
        if not res.get("ok"):
            errors.append(f"{fn}: {res.get('reason', 'Empty')}")
            continue
        loaded_names.append(str(fn))
        tot_rev = round(tot_rev + float(res.get("total_pos_revenue", 0.0) or 0.0), 2)
        tot_banq_skipped += int(res.get("banquet_rows_skipped", 0) or 0)
        for item_nm, q_cnt in (res.get("pmix_counts") or {}).items():
            merged_pmix[item_nm] = merged_pmix.get(item_nm, 0) + int(q_cnt or 0)
        for o_nm, ov in (res.get("outlet_breakdown") or {}).items():
            slot = merged_outlets.setdefault(o_nm, {"units": 0, "revenue": 0.0})
            slot["units"] += int(ov.get("units", 0) or 0)
            slot["revenue"] = round(slot["revenue"] + float(ov.get("revenue", 0.0) or 0.0), 2)

    if not loaded_names:
        return {"ok": False, "reason": "; ".join(errors) or "Could not parse uploaded PMIX files."}

    return {
        "ok": True,
        "files_loaded": loaded_names,
        "file_count": len(loaded_names),
        "distinct_items": len(merged_pmix),
        "total_units_sold": sum(merged_pmix.values()),
        "total_pos_revenue": round(tot_rev, 2),
        "pmix_counts": merged_pmix,
        "outlet_breakdown": merged_outlets,
        "banquet_rows_skipped": tot_banq_skipped,
        "errors": errors,
    }
