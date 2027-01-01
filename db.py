"""
PlateSigma™ (Delta Analytics, LLC d/b/a PlateSigma™)
db.py — SQLite persistence layer (`platesigma.db` + isolated `platesigma_sales_sandbox.db` for
Zoom Sales & 48-Hour Banquet Margin X-Ray Demos), non-destructive v8.8 Jasper Law Group Master
Recipe & SKU auto-enrichment, Per-Purveyor Split Tax Matrix, Pilot ROI Telemetry Ledger,
JSON Property Profile Import/Export, and 5:00 AM BirchStreet Watcher.
"""

import os
import json
import sqlite3
from datetime import datetime, timedelta
from typing import Dict, Any, List, Optional, Tuple

from models import (
    TAXONOMY_SCHEMA_VERSION,
    classify_brand,
    classify_ingredient_taxonomy,
    classify_ingredient_taxonomy_v3,
    propagate_sku_renames,
    parse_usf_pack_size,
    DEFAULT_BILLING_RATES,
    DEFAULT_BIRCHSTREET_GL_MAP,
    DEFAULT_BIRCHSTREET_GL_TABLE,
    DEFAULT_Q_FACTOR_CONFIG,
    DEFAULT_PURVEYOR_TAX_MATRIX,
    ensure_pilot_roi_ledger,
    build_grand_meridian_sandbox_payload,
    reset_property_to_clean_slate,
    normalize_birchstreet_gl_table,
    resolve_birchstreet_gl,
    resolve_birchstreet_gl_full,
    apply_doubletree_downtown_gl_preset,
    infer_default_gpo_contract_status,
    normalize_ingredient_to_fda_consumer_label,
    ensure_governance_pin_store,
    ensure_enterprise_portfolio_state,
    compute_live_q_factor_indices,
    auto_detect_line_is_fried,
    recipe_has_any_fried_lines,
    DEFAULT_PROPERTY_OUTLETS,
    normalize_recipe_hierarchy,
    ensure_purveyor_directory,
    ensure_outlet_targets_config,
    ensure_bc_staples_config,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("PLATESIGMA_DATA_DIR", BASE_DIR).strip() or BASE_DIR
os.makedirs(DATA_DIR, exist_ok=True)
DB_PATH = os.path.join(DATA_DIR, "platesigma.db")
SANDBOX_DB_PATH = os.path.join(DATA_DIR, "platesigma_sales_sandbox.db")
SEED_JSON_PATH = os.path.join(BASE_DIR, "platesigma_seed.json")
CLEAN_SLATE_BOOTSTRAP_PATH = os.path.join(BASE_DIR, "day1_clean_slate_bootstrap.json")
INBOX_WATCH_DIR = os.path.join(DATA_DIR, "birchstreet_inbox")


def _heal_mismatched_placeholder_links(data: Dict[str, Any]) -> bool:
    """
    Non-destructive self-healer:
    Repairs legacy imported recipes (Boursin Stuffing, Sticky Asian Sauce) and fixes any saved
    ingredient where `pack_size_str='1/LB'` had `pack_unit='each'`.
    """
    from models import classify_ingredient_taxonomy_v3, get_standard_culinary_yield

    changed = False
    ing_by_sku = {str(i.get("sku", "")): i for i in data.get("ingredients", [])}
    ing_by_name_low = {str(i.get("name", "")).strip().lower(): i for i in data.get("ingredients", [])}

    def _ensure_missing_sku(clean_nm: str) -> Tuple[str, str]:
        low_k = clean_nm.strip().lower()
        if low_k in ing_by_name_low:
            ex = ing_by_name_low[low_k]
            return str(ex["sku"]), ex["name"]
        new_sk = f"MISSING-{len(data['ingredients']) + 101}"
        d_n, f_n, p_n, s_n = classify_ingredient_taxonomy_v3(clean_nm)
        new_obj = {
            "sku": new_sk,
            "birchstreet_id": "BS-MISSING",
            "name": clean_nm,
            "vendor_invoice_desc": clean_nm,
            "vendor": "US Foods",
            "brand": "Missing SKU (Link Invoice)",
            "brand_tier": "🏷️ National / Name Brand",
            "department": d_n,
            "canonical_family": f_n,
            "primal_subgroup": p_n,
            "cut_spec": s_n,
            "pack_size_str": "1/LB",
            "pricing_mode": "Per LB",
            "price": 0.0,
            "last_price": 0.0,
            "pack_qty": 1.0,
            "pack_unit": "lb",
            "yield_pct": get_standard_culinary_yield(clean_nm, d_n, f_n, s_n),
            "spike_alert_pct": 5.0,
            "sku_status": "⚠️ Missing SKU (Link in Vault)",
            "is_archived": False,
        }
        data["ingredients"].append(new_obj)
        ing_by_sku[new_sk] = new_obj
        ing_by_name_low[low_k] = new_obj
        return new_sk, clean_nm

    for coll in ("sub_recipes", "plated_recipes"):
        for rec in data.get(coll, []):
            r_nm_low = rec.get("name", "").lower()
            if "boursin" in r_nm_low and "stuffing" in r_nm_low:
                for it in rec.get("items", []):
                    inm_low = it.get("name", "").lower()
                    if "ss plastic cup" in inm_low and float(it.get("qty", 0)) == 30.0:
                        sk_cc, nm_cc = _ensure_missing_sku("Bulk Cream Cheese")
                        it["sku"], it["name"] = sk_cc, nm_cc
                        changed = True
                    elif "bread, garlic" in inm_low and float(it.get("qty", 0)) == 16.0:
                        sk_pk, nm_pk = _ensure_missing_sku("Panko Bread Crumbs")
                        it["sku"], it["name"] = sk_pk, nm_pk
                        changed = True
            elif "sticky" in r_nm_low and "sauce" in r_nm_low:
                for it in rec.get("items", []):
                    inm_low = it.get("name", "").lower()
                    if "grapefruit" in inm_low and float(it.get("qty", 0)) == 0.25:
                        sk_f, nm_f = _ensure_missing_sku("Red Pepper Flakes")
                        it["sku"], it["name"] = sk_f, nm_f
                        changed = True
                    elif "cranberry" in inm_low and float(it.get("qty", 0)) == 21.0:
                        sk_l, nm_l = _ensure_missing_sku("Lime Juice")
                        it["sku"], it["name"] = sk_l, nm_l
                        changed = True

    for ing in data.get("ingredients", []):
        pk_s = str(ing.get("pack_size_str", "")).strip()
        if pk_s and pk_s.upper() not in ["1/EA", "1/EACH"]:
            _, pq_new, pu_new, expl_new = parse_usf_pack_size(pk_s)
            if expl_new != "1 each" and (ing.get("pack_unit") == "each" and pu_new != "each"):
                ing["pack_qty"] = pq_new
                ing["pack_unit"] = pu_new
                changed = True
    return changed


def _enrich_and_migrate_payload(data: Dict[str, Any], allow_seed_merge: bool = True) -> Tuple[Dict[str, Any], bool]:
    """
    Non-destructively enriches existing or freshly seeded DB payloads with:
      1) v8.8 Theme Mode (`dark_obsidian_copper` / `light_alabaster_forest`), Per-Purveyor Split Tax Matrix,
         and 4-Benchmark Pilot ROI Telemetry Ledger.
      2) One-time v8.8 Jasper Law Group Master Recipes, Sub-Recipes, Vault SKUs & BEO Aliases merge
         (guarded by `v88_jasper_seeded` so Hard-Deleting items later never resurrects them on restart!).
      3) 4-Layer Smart-Sorting taxonomy & BirchStreet GL stamping on every SKU.
    """
    changed = False
    data.setdefault("settings", {})
    s = data["settings"]
    is_clean_slate_locked = bool(s.get("clean_slate_pilot_locked", False))
    if is_clean_slate_locked:
        allow_seed_merge = False
        for _lock_k in ("pipeline_user_cleared", "v88_jasper_seeded", "v980_founder_and_peach_glaze_seeded", "v885_whole_psmo_migrated"):
            if not bool(s.get(_lock_k, False)):
                s[_lock_k] = True
                changed = True

    defaults = {
        "property_name": "DoubleTree Tulsa (Flagship)",
        "property_outlets": list(DEFAULT_PROPERTY_OUTLETS),
        "ui_theme_mode": "dark_obsidian_copper",
        "license_tier": "pilot_full_throttle",
        "corporate_budget_fc_pct": 28.0,
        "chef_goal_fc_pct": 25.0,
        "condiment_pack_cost": 0.22,
        "togo_paper_cost": 0.68,
        "room_service_cost": 1.15,
        "fryer_oil_cost_per_portion": 0.07,
        "toggle_fryer_oil": True,
        "toggle_condiment_pack": False,
        "toggle_togo_supplies": False,
        "toggle_ird_standard": False,
        "show_setup_wizard": True,
        "wizard_active_step": 1,
        "wizard_gl_confirmed": False,
        "wizard_completed": False,
        "default_buffet_buffer_pct": 5.0,
        "dual_protein_split_pct": 75.0,
        "triple_protein_split_pct": 60.0,
        "ready_before_serve_mins": 30,
        "bev_drinks_hr1": 2.0,
        "bev_drinks_addl_hr": 1.0,
        "bar_poured_yield_pct": 95.0,
        "cash_bar_card_tip_pct": 18.0,
        "price_spike_alert_pct": 5.0,
        "monthly_food_revenue_forecast": 85000.0,
        "mtd_actual_cogs": 11200.0,
        "mtd_actual_food_revenue": 42500.0,
        "po_prefix_pattern": "",
        "drained_can_yield_pct": 70.0,
        "default_portions_per_hotel_pan": 24,
        "governance_active_role": "👑 Founder / Master Support (Delta Analytics — All Tiers & Edits Unlocked)" if allow_seed_merge else "👨‍🍳 Property Executive Chef (Full Kitchen Control)",
        "governance_session_locked": False,
        "gop_cushion_pts": 3.0,
        "selected_pos_system": "Agilysys InfoGenesis POS",
        "beo_combo_aliases": {},
        "delphi_sales_food_rev_target": 0.0,
        "mtd_beo_listed_revenue": 44800.0,
    }
    for k, v in defaults.items():
        if k not in s:
            s[k] = v
            changed = True

    s.setdefault("billing_rates", dict(DEFAULT_BILLING_RATES))
    for bk, bv in DEFAULT_BILLING_RATES.items():
        if bk not in s["billing_rates"]:
            s["billing_rates"][bk] = bv
            changed = True

    if "purveyor_tax_matrix" not in s or not isinstance(s["purveyor_tax_matrix"], dict):
        s["purveyor_tax_matrix"] = json.loads(json.dumps(DEFAULT_PURVEYOR_TAX_MATRIX))
        changed = True
    elif allow_seed_merge:
        for vk, vv in DEFAULT_PURVEYOR_TAX_MATRIX.items():
            if vk not in s["purveyor_tax_matrix"]:
                s["purveyor_tax_matrix"][vk] = dict(vv)
                changed = True

    ensure_pilot_roi_ledger(data)

    if "birchstreet_gl_table" not in s or not isinstance(s["birchstreet_gl_table"], list) or len(s["birchstreet_gl_table"]) == 0:
        s["birchstreet_gl_table"] = normalize_birchstreet_gl_table(s.get("birchstreet_gl_map"))
        changed = True
    else:
        existing_gl_ids = {r.get("gl_id") for r in s["birchstreet_gl_table"] if isinstance(r, dict)}
        if "nf_linen" not in existing_gl_ids:
            s["birchstreet_gl_table"].append({
                "gl_id": "nf_linen",
                "gl_name": "Banquet Rented Linen (Napkins & Cloths)",
                "gl_code": "7320-04",
                "account_type": "OpEx - Banquet Paper",
                "system_anchor": "Banquet Linen Rental",
                "match_keywords": "linen rental, rented napkin, tablecloth rental",
            })
            changed = True

    if "q_factor_config" not in s or not isinstance(s["q_factor_config"], dict):
        s["q_factor_config"] = json.loads(json.dumps(DEFAULT_Q_FACTOR_CONFIG))
        changed = True
    else:
        for qk, qv in DEFAULT_Q_FACTOR_CONFIG.items():
            if qk not in s["q_factor_config"]:
                s["q_factor_config"][qk] = json.loads(json.dumps(qv))
                changed = True

    data.setdefault("ingredients", [])
    data.setdefault("sub_recipes", [])
    data.setdefault("plated_recipes", [])
    data.setdefault("price_history", [])
    data.setdefault("sku_purchase_ledger", [])
    data.setdefault("credit_memo_ledger", [])
    data.setdefault("beo_pipeline", [])
    data.setdefault("beo_packet_snapshots", [])
    data.setdefault("sync_logs", [])
    data.setdefault("committed_invoice_registry", [])
    data.setdefault("fireline_checkoffs", {})
    data.setdefault("banquet_waste_logs", [])
    data.setdefault("governance_audit_trail", [])
    data.setdefault("beo_memory_vault", {})
    data.setdefault("chef_expense_runs", [])
    data.setdefault("pos_pmix_sales", {})
    data.setdefault("delivery_fee_ledger", [])
    data.setdefault("daily_fb_sales_splits", [])
    ensure_governance_pin_store(data)
    ensure_enterprise_portfolio_state(data)
    ensure_purveyor_directory(data)
    ensure_outlet_targets_config(data)
    ensure_bc_staples_config(data)

    if allow_seed_merge and not bool(s.get("v980_founder_and_peach_glaze_seeded", False)):
        s["governance_active_role"] = "👑 Founder / Master Support (Delta Analytics — All Tiers & Edits Unlocked)"
        if "USF-PEACH-10" not in {str(i.get("sku", "")) for i in data.get("ingredients", [])}:
            data["ingredients"].append({
                "sku": "USF-PEACH-10", "birchstreet_id": "BS-PEACH-10",
                "name": "Peach, Sliced Yellow Cling in Juice Canned (#10)",
                "vendor_invoice_desc": "PEACH, SLICED YELLOW CLING IN LIGHT SYRUP CANNED",
                "vendor": "US Foods", "brand": "Monarch", "brand_tier": "🏠 US Foods Exclusive",
                "department": "Dry Goods, Pantry & Spices", "canonical_family": "Pie Fillings, Fruit & Baking",
                "primal_subgroup": "Fruit & Pumpkin Fillings", "cut_spec": "#10 Sliced Peaches",
                "pack_size_str": "6/#10 CN", "pricing_mode": "Per Case", "price": 46.80, "last_price": 46.80,
                "pack_qty": 624.0, "pack_unit": "oz", "yield_pct": 100.0, "spike_alert_pct": 5.0,
                "sku_status": "✅ Active", "is_archived": False,
            })
        if "bourbon peach glaze" not in {str(sr.get("name", "")).strip().lower() for sr in data.get("sub_recipes", [])}:
            data["sub_recipes"].append({
                "name": "Bourbon Peach Glaze", "outlet": "Banquets", "division": "Food", "category": "Sauces",
                "batch_yield_qty": 2.0, "batch_yield_unit": "qt", "lead_time_hours": 4.0, "is_fried": False, "is_archived": False,
                "prep_notes": "1. Simmer Kentucky straight bourbon and dark brown sugar 10 min until syrupy.\n2. Fold in drained sliced peaches and simmer 5 min.\n3. Mount with cold unsalted butter and kosher salt off heat, chill <40°F, and label.",
                "items": [
                    {"type": "Ingredient", "name": "Dark Brown Sugar", "sku": "USF-401", "qty": 32.0, "unit": "oz", "is_fried": False, "is_drained": False, "prep_action": "As-Is / Vault Trim Spec (100%)", "prep_yield_pct": 100.0},
                    {"type": "Ingredient", "name": "BOURBON, WOODFORD RESERVE KENTUCKY STRAIGHT 1L", "sku": "SGWS-8001", "qty": 16.0, "unit": "fl oz", "is_fried": False, "is_drained": False, "prep_action": "As-Is / Vault Trim Spec (100%)", "prep_yield_pct": 100.0},
                    {"type": "Ingredient", "name": "Peach, Sliced Yellow Cling in Juice Canned (#10)", "sku": "USF-PEACH-10", "qty": 48.0, "unit": "oz", "is_fried": False, "is_drained": True, "prep_action": "As-Is / Vault Trim Spec (100%)", "prep_yield_pct": 100.0},
                    {"type": "Ingredient", "name": "Unsalted Butter", "sku": "USF-602", "qty": 2.0, "unit": "oz", "is_fried": False, "is_drained": False, "prep_action": "As-Is / Vault Trim Spec (100%)", "prep_yield_pct": 100.0},
                    {"type": "Ingredient", "name": "SALT, KOSHER COARSE DIAMOND CRYSTAL", "sku": "2214096", "qty": 0.25, "unit": "oz", "is_fried": False, "is_drained": False, "prep_action": "As-Is / Vault Trim Spec (100%)", "prep_yield_pct": 100.0},
                ],
            })
        s["v980_founder_and_peach_glaze_seeded"] = True
        changed = True

    # One-time v8.8 Jasper Law Group Seed & Alias Merge (respects subsequent Hard Deletes!)
    if allow_seed_merge and not bool(s.get("v88_jasper_seeded", False)) and os.path.exists(SEED_JSON_PATH):
        try:
            with open(SEED_JSON_PATH, "r", encoding="utf-8") as f:
                seed_disk = json.load(f)
            existing_skus = {str(i.get("sku")) for i in data["ingredients"]}
            for s_ing in seed_disk.get("ingredients", []):
                if str(s_ing.get("sku")) not in existing_skus:
                    data["ingredients"].append(s_ing)
                    changed = True
            existing_subs_db = {sr.get("name"): sr for sr in data["sub_recipes"]}
            for s_sub in seed_disk.get("sub_recipes", []):
                if s_sub.get("name") not in existing_subs_db:
                    data["sub_recipes"].append(s_sub)
                    changed = True
            existing_recs_map = {r.get("name"): r for r in data["plated_recipes"]}
            for s_rec in seed_disk.get("plated_recipes", []):
                r_nm = s_rec.get("name")
                if r_nm not in existing_recs_map:
                    data["plated_recipes"].append(s_rec)
                    changed = True
                else:
                    # Merge newly added BEO aliases onto existing recipes without wiping chef custom aliases
                    ex_r = existing_recs_map[r_nm]
                    cur_als = ex_r.setdefault("beo_aliases", [])
                    for al in (s_rec.get("beo_aliases") or []):
                        if al not in cur_als:
                            cur_als.append(al)
                            changed = True
            s["v88_jasper_seeded"] = True
            changed = True
        except Exception:
            pass

    for ing in data["ingredients"]:
        ing.setdefault("is_archived", False)
        if not ing.get("gpo_status"):
            ing["gpo_status"] = infer_default_gpo_contract_status(ing)
            changed = True
        if not ing.get("consumer_label_name"):
            ing["consumer_label_name"] = normalize_ingredient_to_fda_consumer_label(ing)
            changed = True
        ing.setdefault("last_price", ing.get("price", 0.0))
        ing.setdefault("prior_wow_price", ing.get("price", 0.0))
        b_name, b_tier = classify_brand(ing.get("brand", ""), ing.get("name", ""), ing.get("vendor", "US Foods"))
        if ing.get("brand") != b_name or ing.get("brand_tier") != b_tier:
            ing["brand"] = b_name
            ing["brand_tier"] = b_tier
            changed = True

        if "pack_size_str" not in ing or not ing["pack_size_str"]:
            ing["pack_size_str"] = f"{int(ing.get('pack_qty', 1))}/{ing.get('pack_unit', 'lb').upper()}"
            changed = True

        if not ing.get("vendor_invoice_desc"):
            ing["vendor_invoice_desc"] = ing.get("name", "")
            changed = True

        src_desc = ing.get("vendor_invoice_desc") or ing.get("name", "")
        dept, fam, primal_sub, spec = classify_ingredient_taxonomy_v3(
            src_desc, ing.get("vendor", ""), ing.get("pack_size_str", "")
        )
        needs_reclass = int(s.get("taxonomy_schema_version", 1)) < TAXONOMY_SCHEMA_VERSION
        if (
            needs_reclass
            or not ing.get("department")
            or not ing.get("canonical_family")
            or not ing.get("primal_subgroup")
            or not ing.get("cut_spec")
        ):
            ing["department"] = dept
            ing["canonical_family"] = fam
            ing["primal_subgroup"] = primal_sub
            ing["cut_spec"] = spec
            changed = True

        if "spike_alert_pct" not in ing:
            ing["spike_alert_pct"] = float(s.get("price_spike_alert_pct", 5.0))
            changed = True

        f_gl = resolve_birchstreet_gl_full(ing, s.get("birchstreet_gl_table") or s.get("birchstreet_gl_map"))
        if (
            ing.get("gl_class") != f_gl["gl_name"]
            or ing.get("gl_code") != f_gl["gl_code"]
            or ing.get("gl_account_type") != f_gl["account_type"]
            or ing.get("gl_dept_code") != f_gl["gl_dept_code"]
            or ing.get("gl_dept_name") != f_gl["gl_dept_name"]
        ):
            ing["gl_dept_code"] = f_gl["gl_dept_code"]
            ing["gl_dept_name"] = f_gl["gl_dept_name"]
            ing["gl_class"] = f_gl["gl_name"]
            ing["gl_code"] = f_gl["gl_code"]
            ing["gl_account_type"] = f_gl["account_type"]
            changed = True

    for r in data["plated_recipes"]:
        r.setdefault("is_archived", False)
        if normalize_recipe_hierarchy(r, s.get("property_outlets", DEFAULT_PROPERTY_OUTLETS)):
            changed = True
        r.setdefault("lead_time_hours", 2.0)
        r.setdefault("cook_time_mins", 35 if r.get("division") != "Beverage" else 0)
        r.setdefault("fire_offset_mins", 45)
        r.setdefault("firing_spec", "Cook to internal temp spec; hold hot >145°F")
        r.setdefault("beo_aliases", [])
        for it in r.get("items", []):
            it.setdefault("is_drained", False)
            if it.get("type") != "Ingredient":
                it["is_drained"] = False
                if it.get("is_fried"):
                    it["is_fried"] = False
                    changed = True
                else:
                    it.setdefault("is_fried", False)
            elif "is_fried" not in it:
                it["is_fried"] = auto_detect_line_is_fried(it.get("name", ""), r.get("name", ""), "Ingredient")
                changed = True
        has_fr_line = recipe_has_any_fried_lines(r)
        if r.get("is_fried") != has_fr_line:
            r["is_fried"] = has_fr_line
            changed = True

    from models import classify_unmapped_course, BEVERAGE_CATEGORIES, CATEGORY_OPTIONS
    prop_outs_list = s.get("property_outlets", list(DEFAULT_PROPERTY_OUTLETS))
    def_out = prop_outs_list[0] if prop_outs_list else "Banquets"
    for sub in data["sub_recipes"]:
        sub.setdefault("is_archived", False)
        sub.setdefault("lead_time_hours", 18.0 if "Smoked" in sub.get("name", "") or "Rub" in sub.get("name", "") else 4.0)
        if not sub.get("category") or sub.get("category") not in CATEGORY_OPTIONS:
            sub["category"] = classify_unmapped_course(sub.get("name", ""))
            changed = True
        if not sub.get("division"):
            sub["division"] = "Beverage" if sub["category"] in BEVERAGE_CATEGORIES else "Food"
            changed = True
        for it in sub.get("items", []):
            it.setdefault("is_drained", False)
            if it.get("type") != "Ingredient":
                it["is_fried"] = False
                it["is_drained"] = False
            elif "is_fried" not in it:
                it["is_fried"] = auto_detect_line_is_fried(it.get("name", ""), sub.get("name", ""), "Ingredient")
                changed = True
        sub["is_fried"] = recipe_has_any_fried_lines(sub)
        if not sub.get("outlet"):
            sub["outlet"] = def_out
            changed = True

    if not data["beo_pipeline"] and not bool(s.get("pipeline_user_cleared", False)):
        today = datetime.now().replace(hour=18, minute=30, second=0, microsecond=0)
        sample_beos = [
            ("43930", "Annual Awards Gala", (today + timedelta(days=2)).strftime("%A, %B %d, %Y"), "7:00 PM", "International Ballroom", "Banquet Plated", 381, 60.0, 27470.0, "Definite", ["Spec Modification"]),
            ("43899", "Saturday Evening Showcase", (today + timedelta(days=3)).strftime("%A, %B %d, %Y"), "6:45 PM", "Keystone Salon", "Banquet Plated", 60, 24.01, 0.0, "Definite", ["Vegetarian (VG)"]),
            ("44012", "Midwest Energy Summit Buffet", (today + timedelta(days=6)).strftime("%A, %B %d, %Y"), "12:00 PM", "Grand Ballroom AB", "Banquet BEO Buffet", 140, 38.0, 1200.0, "Definite", ["Gluten-Free (GF)", "Dairy-Free / Allergy"]),
            ("44058", "Green Country Healthcare Luncheon", (today + timedelta(days=10)).strftime("%A, %B %d, %Y"), "11:30 AM", "Remington Hall", "Banquet BEO Buffet", 210, 34.0, 650.0, "Tentative", ["Nut Allergy"]),
        ]
        for bno, ev, dt_s, tm_s, rm_s, st, gtd, prc, av_r, status, diags in sample_beos:
            data["beo_pipeline"].append({
                "beo_number": bno,
                "event_name": ev,
                "event_date": dt_s,
                "serve_time_str": tm_s,
                "room_name": rm_s,
                "service_style": st,
                "guaranteed_guests": gtd,
                "price_per_person": prc,
                "av_revenue": av_r,
                "status": status,
                "dietary_badges": diags,
                "is_archived": False,
            })
        changed = True

    for bp_item in data["beo_pipeline"]:
        bp_item.setdefault("is_archived", False)

    if not data["sync_logs"] and not is_clean_slate_locked:
        now_s = datetime.now().strftime("%Y-%m-%d %H:%M")
        data["sync_logs"] = [
            {"timestamp": now_s, "connector": "BirchStreet 5:00 AM Watcher", "mode": "Seed / Ready", "summary": f"Verified {len(data['ingredients'])} SKUs & {len(data['plated_recipes'])} Master Recipes."},
            {"timestamp": now_s, "connector": "SigmaLens™ Event Horizon", "mode": "Seed / Ready", "summary": "7-Day Rolling BEO Delta Radar & Purveyor-Split PO Exporter online."},
        ]
        changed = True

    # v8.8.5 Auto-Upgrade: Migrate legacy `TB-204` ('Beef Tenderloin Filet 7 oz Center-Cut (PSMO)')
    # on existing `platesigma.db` & `platesigma_sales_sandbox.db` files to Whole PSMO Untrimmed (62.5% butcher yield, $13.85/lb)
    # and 175.0 oz / 25 portions (7.0 oz EP/cover) without wiping any custom chef recipes or edits!
    if not bool(s.get("v885_whole_psmo_migrated", False)):
        is_sb_prop = "grand meridian" in str(s.get("property_name", "")).lower() or any(
            i.get("vendor") == "Heartland Prime Meats" for i in data.get("ingredients", [])
        )
        for ing_p in data.get("ingredients", []):
            if str(ing_p.get("sku", "")).strip() == "TB-204" and "7 oz" in str(ing_p.get("name", "")).lower():
                ing_p["name"] = "Beef Tenderloin, Whole PSMO (Raw, Untrimmed)"
                ing_p["vendor_invoice_desc"] = "BEEF, TENDERLOIN WHOLE PSMO CHOICE RAW UNTRIMMED"
                ing_p["cut_spec"] = "Whole PSMO (Untrimmed)"
                ing_p["vendor"] = "Heartland Prime Meats" if is_sb_prop else ing_p.get("vendor", "Tulsa Beef")
                ing_p["brand"] = "Heartland Prime Meats" if is_sb_prop else ing_p.get("brand", "Tulsa Beef")
                if abs(float(ing_p.get("price", 0.0) or 0.0) - 17.80) < 0.05:
                    ing_p["price"] = 13.85
                    ing_p["last_price"] = 13.85
                if float(ing_p.get("yield_pct", 100.0) or 100.0) >= 90.0:
                    ing_p["yield_pct"] = 62.5
                changed = True
        for rec_p in data.get("plated_recipes", []):
            if "Filet of Beef" in str(rec_p.get("name", "")):
                for it_p in rec_p.get("items", []):
                    if str(it_p.get("sku", "")).strip() == "TB-204" or "7 oz Center-Cut" in str(it_p.get("name", "")):
                        it_p["sku"] = "TB-204"
                        it_p["name"] = "Beef Tenderloin, Whole PSMO (Raw, Untrimmed)"
                        if float(it_p.get("qty", 0.0) or 0.0) == 11.0 and str(it_p.get("unit", "")).lower() == "lb":
                            it_p["qty"] = 175.0
                            it_p["unit"] = "oz"
                        changed = True
        s["v885_whole_psmo_migrated"] = True
        changed = True

    if _heal_mismatched_placeholder_links(data):
        changed = True
    if propagate_sku_renames(data) > 0:
        changed = True
    compute_live_q_factor_indices(data)
    if int(s.get("taxonomy_schema_version", 1)) < TAXONOMY_SCHEMA_VERSION:
        s["taxonomy_schema_version"] = TAXONOMY_SCHEMA_VERSION
        changed = True
    return data, changed


def _default_db_payload(sandbox_mode: bool = False) -> Dict[str, Any]:
    if os.path.exists(SEED_JSON_PATH):
        with open(SEED_JSON_PATH, "r", encoding="utf-8") as f:
            base_data = json.load(f)
    else:
        base_data = {"settings": {}, "ingredients": [], "sub_recipes": [], "plated_recipes": [], "price_history": []}

    if sandbox_mode:
        sb_raw = build_grand_meridian_sandbox_payload(base_data)
        sb_raw.setdefault("settings", {})["v88_jasper_seeded"] = True
        enriched, _ = _enrich_and_migrate_payload(sb_raw, allow_seed_merge=False)
        return enriched

    enriched, _ = _enrich_and_migrate_payload(base_data, allow_seed_merge=True)
    return enriched


def get_active_data_dir() -> str:
    d = os.environ.get("PLATESIGMA_DATA_DIR", "").strip()
    if d:
        os.makedirs(d, exist_ok=True)
        return d
    return DATA_DIR


def _resolve_db_path(sandbox_mode: bool = False, db_path: Optional[str] = None) -> str:
    if db_path:
        return db_path
    active_dir = get_active_data_dir()
    fname = "platesigma_sales_sandbox.db" if sandbox_mode else "platesigma.db"
    return os.path.join(active_dir, fname)


def _get_conn(sandbox_mode: bool = False, db_path: Optional[str] = None) -> sqlite3.Connection:
    target_path = _resolve_db_path(sandbox_mode=sandbox_mode, db_path=db_path)
    conn = sqlite3.connect(target_path, check_same_thread=False)
    conn.execute(
        "CREATE TABLE IF NOT EXISTS state_store (id INTEGER PRIMARY KEY CHECK (id = 1), payload_json TEXT NOT NULL, updated_at TEXT NOT NULL)"
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS undo_checkpoints (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            action_label TEXT NOT NULL,
            payload_json TEXT NOT NULL,
            created_at TEXT NOT NULL
        )
        """
    )
    conn.commit()
    return conn


def init_db(sandbox_mode: bool = False, db_path: Optional[str] = None) -> Dict[str, Any]:
    conn = _get_conn(sandbox_mode=sandbox_mode, db_path=db_path)
    cur = conn.cursor()
    cur.execute("SELECT payload_json FROM state_store WHERE id = 1")
    row = cur.fetchone()
    if row is None:
        clean_boot_env = os.environ.get("PLATESIGMA_CLEAN_SLATE_BOOT", "").strip().lower() in ("1", "true", "yes")
        if (not sandbox_mode) and clean_boot_env:
            if os.path.exists(CLEAN_SLATE_BOOTSTRAP_PATH):
                with open(CLEAN_SLATE_BOOTSTRAP_PATH, "r", encoding="utf-8") as fb:
                    boot_raw = json.load(fb)
                boot_raw.setdefault("settings", {})["clean_slate_pilot_locked"] = True
                payload, _ = _enrich_and_migrate_payload(boot_raw, allow_seed_merge=False)
            else:
                payload = {"settings": {}, "ingredients": [], "sub_recipes": [], "plated_recipes": [], "price_history": []}
                apply_doubletree_downtown_gl_preset(payload)
                reset_property_to_clean_slate(
                    payload,
                    new_property_name="DoubleTree Tulsa (Flagship)",
                    new_outlets=["Banquets", "Restaurant", "Coffee Shop", "IRD"],
                    keep_gl_table=True,
                    pilot_day1_lock=True,
                )
                payload, _ = _enrich_and_migrate_payload(payload, allow_seed_merge=False)
        else:
            payload = _default_db_payload(sandbox_mode=sandbox_mode)
            if not sandbox_mode and db_path is None:
                apply_doubletree_downtown_gl_preset(payload)
        save_db(payload, conn=conn, sandbox_mode=sandbox_mode, db_path=db_path)
        conn.close()
        return payload
    conn.close()
    loaded = load_db(sandbox_mode=sandbox_mode, db_path=db_path)
    migrated, did_change = _enrich_and_migrate_payload(loaded, allow_seed_merge=(not sandbox_mode))
    if not sandbox_mode and db_path is None and not bool(migrated.get("settings", {}).get("v940_dt_downtown_gls_loaded", False)):
        apply_doubletree_downtown_gl_preset(migrated)
        did_change = True
    if did_change:
        save_db(migrated, sandbox_mode=sandbox_mode, db_path=db_path)
    return migrated


def load_db(sandbox_mode: bool = False, db_path: Optional[str] = None) -> Dict[str, Any]:
    conn = _get_conn(sandbox_mode=sandbox_mode, db_path=db_path)
    cur = conn.cursor()
    cur.execute("SELECT payload_json FROM state_store WHERE id = 1")
    row = cur.fetchone()
    conn.close()
    if row is None:
        return _default_db_payload(sandbox_mode=sandbox_mode)
    return json.loads(row[0])


def save_db(
    data: Dict[str, Any],
    conn: Optional[sqlite3.Connection] = None,
    sandbox_mode: bool = False,
    db_path: Optional[str] = None,
) -> None:
    own_conn = conn is None
    c = conn or _get_conn(sandbox_mode=sandbox_mode, db_path=db_path)
    c.execute(
        """
        INSERT INTO state_store (id, payload_json, updated_at)
        VALUES (1, ?, ?)
        ON CONFLICT(id) DO UPDATE SET
            payload_json = excluded.payload_json,
            updated_at = excluded.updated_at
        """,
        (json.dumps(data, indent=2), datetime.now().isoformat()),
    )
    c.commit()
    if own_conn:
        c.close()


def clear_undo_checkpoints(sandbox_mode: bool = False, db_path: Optional[str] = None) -> None:
    """Clears the rolling 5-checkpoint undo stack for the specified isolated database."""
    conn = _get_conn(sandbox_mode=sandbox_mode, db_path=db_path)
    conn.execute("DELETE FROM undo_checkpoints")
    conn.commit()
    conn.close()


def push_undo_checkpoint(
    data: Dict[str, Any],
    action_label: str,
    max_checkpoints: int = 5,
    sandbox_mode: bool = False,
    db_path: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Snapshots `data` BEFORE a bulk mutation (invoice commit, workbook import, mass SKU swap,
    hard delete, or clean-slate reset) into a rolling 5-checkpoint SQLite table.
    """
    cap = max(1, int(max_checkpoints or 5))
    now_iso = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lbl = str(action_label or "Database Update").strip()
    conn = _get_conn(sandbox_mode=sandbox_mode, db_path=db_path)
    cur = conn.cursor()
    cur.execute(
        "INSERT INTO undo_checkpoints (action_label, payload_json, created_at) VALUES (?, ?, ?)",
        (lbl, json.dumps(data), now_iso),
    )
    new_id = int(cur.lastrowid or 0)
    cur.execute(
        """
        DELETE FROM undo_checkpoints
        WHERE id NOT IN (
            SELECT id FROM undo_checkpoints ORDER BY id DESC LIMIT ?
        )
        """,
        (cap,),
    )
    conn.commit()
    cur.execute("SELECT COUNT(*) FROM undo_checkpoints")
    remaining = int(cur.fetchone()[0])
    conn.close()
    return {"id": new_id, "action_label": lbl, "created_at": now_iso, "stack_depth": remaining}


def list_undo_checkpoints(sandbox_mode: bool = False, db_path: Optional[str] = None) -> List[Dict[str, Any]]:
    """Lists available undo checkpoints newest-first without loading full JSON blobs."""
    conn = _get_conn(sandbox_mode=sandbox_mode, db_path=db_path)
    cur = conn.cursor()
    cur.execute("SELECT id, action_label, created_at FROM undo_checkpoints ORDER BY id DESC")
    rows = [{"id": int(r[0]), "action_label": str(r[1]), "created_at": str(r[2])} for r in cur.fetchall()]
    conn.close()
    return rows


def restore_latest_undo_checkpoint(
    sandbox_mode: bool = False,
    db_path: Optional[str] = None,
    checkpoint_id: Optional[int] = None,
) -> Dict[str, Any]:
    """
    Restores the latest (or chosen `checkpoint_id`) SQLite snapshot back into `state_store`,
    prunes the consumed checkpoint(s), and returns the restored dictionary!
    """
    conn = _get_conn(sandbox_mode=sandbox_mode, db_path=db_path)
    cur = conn.cursor()
    if checkpoint_id is not None:
        cur.execute(
            "SELECT id, action_label, payload_json, created_at FROM undo_checkpoints WHERE id = ?",
            (int(checkpoint_id),),
        )
    else:
        cur.execute(
            "SELECT id, action_label, payload_json, created_at FROM undo_checkpoints ORDER BY id DESC LIMIT 1"
        )
    row = cur.fetchone()
    if row is None:
        conn.close()
        return {"ok": False, "reason": "No undo checkpoints available."}

    cp_id, cp_lbl, cp_json, cp_at = int(row[0]), str(row[1]), str(row[2]), str(row[3])
    restored_data = json.loads(cp_json)
    restored_data.setdefault("sync_logs", []).insert(0, {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "connector": "⏪ SQLite Undo Rollback",
        "mode": "1-Click Restore",
        "summary": f"Rolled back prior to: {cp_lbl} (snapshot @ {cp_at}).",
    })
    save_db(restored_data, conn=conn, sandbox_mode=sandbox_mode, db_path=db_path)
    cur.execute("DELETE FROM undo_checkpoints WHERE id >= ?", (cp_id,))
    conn.commit()
    cur.execute("SELECT COUNT(*) FROM undo_checkpoints")
    rem_cnt = int(cur.fetchone()[0])
    conn.close()
    return {
        "ok": True,
        "restored_id": cp_id,
        "restored_label": cp_lbl,
        "restored_at": cp_at,
        "remaining_checkpoints": rem_cnt,
        "payload": restored_data,
    }


def reset_sales_sandbox_db(db_path: Optional[str] = None) -> Dict[str, Any]:
    """2-Second Showcase Reset: Restores 'The Grand Meridian Hotel & Convention Center (450 Rooms)' cleanly between Zoom calls!"""
    fresh = _default_db_payload(sandbox_mode=True)
    clear_undo_checkpoints(sandbox_mode=True, db_path=db_path)
    save_db(fresh, sandbox_mode=True, db_path=db_path)
    return fresh


def wipe_sales_sandbox_for_prospect(
    prospect_hotel_name: str = "Prospect Hotel — 48-Hour Margin X-Ray",
    db_path: Optional[str] = None,
) -> Dict[str, Any]:
    """Wipes ONLY the isolated Sales Sandbox DB so the founder can drop a live prospect's 3 files without touching `platesigma.db`!"""
    fresh = _default_db_payload(sandbox_mode=True)
    reset_property_to_clean_slate(
        fresh,
        new_property_name=prospect_hotel_name,
        new_outlets=["Banquets", "Restaurant", "Bar / Lounge", "IRD"],
        keep_gl_table=True,
    )
    fresh["settings"]["v88_jasper_seeded"] = True
    fresh["settings"]["pipeline_user_cleared"] = True
    fresh["settings"]["show_setup_wizard"] = False
    fresh["committed_invoice_registry"] = []
    clear_undo_checkpoints(sandbox_mode=True, db_path=db_path)
    save_db(fresh, sandbox_mode=True, db_path=db_path)
    return fresh


def export_property_json(data: Dict[str, Any]) -> str:
    return json.dumps(data, indent=2)


def import_property_json(json_str: str, sandbox_mode: bool = False) -> Dict[str, Any]:
    parsed = json.loads(json_str)
    if not isinstance(parsed, dict) or "ingredients" not in parsed:
        raise ValueError("Invalid PlateSigma property JSON: missing 'ingredients'.")
    migrated, _ = _enrich_and_migrate_payload(parsed, allow_seed_merge=False)
    if bool((migrated.get("settings") or {}).get("clean_slate_pilot_locked", False)):
        clear_undo_checkpoints(sandbox_mode=sandbox_mode)
    save_db(migrated, sandbox_mode=sandbox_mode)
    return migrated


def run_birchstreet_inbox_watcher(
    data: Dict[str, Any],
    spike_threshold_pct: float = 5.0,
    sandbox_mode: bool = False,
) -> Dict[str, Any]:
    os.makedirs(INBOX_WATCH_DIR, exist_ok=True)
    processed_files = []
    spike_alerts = []
    today_str = datetime.now().strftime("%Y-%m-%d")

    for fname in sorted(os.listdir(INBOX_WATCH_DIR)):
        fpath = os.path.join(INBOX_WATCH_DIR, fname)
        if not os.path.isfile(fpath) or fname.startswith("PROCESSED_"):
            continue
        if fname.lower().endswith(".csv"):
            import pandas as pd
            df = pd.read_csv(fpath)
            for _, r in df.iterrows():
                sku = str(r.get("sku", "")).strip()
                new_p = float(r.get("price", 0.0))
                if not sku or new_p <= 0:
                    continue
                for ing in data.get("ingredients", []):
                    if str(ing.get("sku", "")).strip() == sku:
                        old_p = float(ing.get("price", new_p))
                        item_thresh = float(ing.get("spike_alert_pct", spike_threshold_pct))
                        if old_p > 0 and abs(new_p - old_p) != 0:
                            pct = ((new_p - old_p) / old_p) * 100.0
                            ing["last_price"] = old_p
                            ing["price"] = new_p
                            data["price_history"].append({
                                "date": today_str,
                                "sku": sku,
                                "name": ing["name"],
                                "vendor": ing.get("vendor", "BirchStreet"),
                                "old_price": old_p,
                                "new_price": new_p,
                                "pct_change": round(pct, 1),
                            })
                            if pct >= item_thresh:
                                spike_alerts.append(f"{ing['name']} ({sku}): +{pct:.1f}% (${old_p:.2f} -> ${new_p:.2f})")
            processed_files.append(fname)

    log_entry = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "connector": "BirchStreet 5:00 AM Watcher",
        "mode": "Inbox Scan",
        "summary": f"Processed {len(processed_files)} file(s); {len(spike_alerts)} spike(s) flagged.",
    }
    data.setdefault("sync_logs", []).insert(0, log_entry)
    save_db(data, sandbox_mode=sandbox_mode)
    return {"processed_files": processed_files, "spike_alerts": spike_alerts}


def simulate_enterprise_sandbox_sync(
    data: Dict[str, Any],
    connector: str = "All Connectors",
    sandbox_mode: bool = False,
) -> Dict[str, Any]:
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    spikes = []

    if connector in ["All Connectors", "BirchStreet API"]:
        for ing in data.get("ingredients", []):
            if ing.get("sku") in ["TB-201", "SGWS-8001", "USF-602"]:
                old_p = float(ing.get("price", 1.0))
                bumped = round(old_p * 1.065, 2)
                ing["last_price"] = old_p
                ing["price"] = bumped
                spikes.append(f"{ing['name']} +6.5% (${old_p:.2f} -> ${bumped:.2f})")
                data["price_history"].append({
                    "date": datetime.now().strftime("%Y-%m-%d"),
                    "sku": ing["sku"],
                    "name": ing["name"],
                    "vendor": ing.get("vendor", "BirchStreet"),
                    "old_price": old_p,
                    "new_price": bumped,
                    "pct_change": 6.5,
                })
                break

    if connector in ["All Connectors", "ProfitSword API"]:
        s = data.setdefault("settings", {})
        s["mtd_actual_food_revenue"] = round(float(s.get("mtd_actual_food_revenue", 42500.0)) + 9400.0, 2)
        s["mtd_actual_cogs"] = round(float(s.get("mtd_actual_cogs", 11200.0)) + 2380.0, 2)

    data.setdefault("sync_logs", []).insert(0, {
        "timestamp": now_str,
        "connector": connector,
        "mode": "Sandbox Simulator",
        "summary": f"Sandbox sync completed. Spikes flagged: {len(spikes)}.",
    })
    save_db(data, sandbox_mode=sandbox_mode)
    return {"spikes": spikes, "timestamp": now_str}
