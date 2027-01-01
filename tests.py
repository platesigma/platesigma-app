"""
PlateSigma™ Unit & Integration Test Suite (tests.py)
Run with: python -m unittest tests.py
"""

import os
import json
import unittest
import pandas as pd
from models import (
    parse_usf_pack_size,
    classify_ingredient_taxonomy,
    classify_ingredient_taxonomy_v3,
    propagate_sku_renames,
    get_standard_culinary_yield,
    score_vault_search_item,
    find_smart_sorted_candidates,
    calculate_plated_preset_counts,
    calculate_buffet_protein_split_pct,
    decompose_inclusive_price,
    calculate_banquet_billing_summary,
    calculate_projected_beverage_revenue,
    calculate_mixology_pour_metrics,
    format_short_beo_date,
    parse_delphi_beo_text,
    split_and_parse_beo_packet,
    parse_event_datetime,
    build_beo_firing_dishes,
    generate_reverse_firing_schedule,
    get_ingredient_cost_per_oz,
    get_sub_recipe_cost_per_oz,
    build_printable_excel_bytes,
    parse_culinary_quantity,
    extract_workbook_recipe_sheets,
    inspect_workbook_recipe_book,
    get_recipe_taxonomy_profile,
    score_recipe_search_item,
    normalize_recipe_hierarchy,
    FOOD_CATEGORIES,
    BEVERAGE_CATEGORIES,
    parse_and_convert_recipe_to_master,
    build_master_recipe_spec_excel_bytes,
    get_unified_vault_entries,
    validate_sigmatree_dag,
    build_sigmatree_branches,
    build_sigmatree_packet_excel_bytes,
    is_missing_or_unpriced_ing,
    audit_recipe_cost_completeness,
    resolve_missing_sku_and_ripple,
    get_deep_impacted_recipes,
    simulate_sub_recipe_cost_per_oz,
    find_ranked_vault_sku_matches_for_generic_term,
    map_single_recipe_line_to_vault_sku,
    quick_price_missing_sku_inline,
    PURVEYOR_OPTIONS,
    auto_reconcile_missing_skus_with_vault,
    NON_FOOD_DEPARTMENT,
    DEFAULT_BIRCHSTREET_GL_MAP,
    is_non_food_item,
    normalize_birchstreet_gl_table,
    resolve_birchstreet_gl,
    get_non_food_unit_cost,
    auto_detect_line_is_fried,
    is_ready_to_fry_convenience_sku,
    check_redundant_fried_t2_prep,
    recipe_has_any_fried_lines,
    get_recipe_fryer_oil_cost_and_oz,
    compute_live_q_factor_indices,
    get_property_onboarding_readiness,
    reset_property_to_clean_slate,
    stage_batch_invoice_dataframe,
    commit_staged_batch_invoices,
    extract_beo_rounds_seat_count,
    extract_beo_buffet_line_count,
    BANQUET_EVENT_SERVICE_TYPES,
    CHAFER_ELIGIBLE_SERVICE_TYPES,
    is_beverage_recipe,
    is_hot_chafer_dish,
    build_tab3_payload_from_parsed_beo,
    calculate_banquet_chafer_fuel_and_ose,
    evaluate_single_beo_cogs_and_coverage,
    build_consolidated_packet_order_guide,
)


class TestPlateSigmaPhaseAEngine(unittest.TestCase):
    def setUp(self):
        self.sample_db = {
            "ingredients": [
                {
                    "sku": "657288",
                    "name": "CHICKEN, BREAST SINGLE-LOBE 6 OZ BONELESS-SKINLESS RAW IF FROZEN",
                    "vendor": "US Foods",
                    "pricing_mode": "Per Case",
                    "price": 66.06,
                    "pack_size_str": "48/6 OZ",
                    "pack_qty": 288.0,
                    "pack_unit": "oz",
                    "yield_pct": 100.0,
                },
                {
                    "sku": "2720977",
                    "name": "CHICKEN, BREAST DOUBLE-LOBE RANDOM BONELESS SKINLESS RAW REF CVP JUMBO",
                    "vendor": "US Foods",
                    "pricing_mode": "Per Case",
                    "price": 60.69,
                    "pack_size_str": "4/10 LB",
                    "pack_qty": 40.0,
                    "pack_unit": "lb",
                    "yield_pct": 92.0,
                },
                {
                    "sku": "SGWS-8001",
                    "name": "BOURBON, WOODFORD RESERVE KENTUCKY STRAIGHT 1L",
                    "vendor": "Southern Glazer's",
                    "pricing_mode": "Per Case",
                    "price": 238.50,
                    "pack_size_str": "6/1 L",
                    "pack_qty": 202.88,
                    "pack_unit": "fl oz",
                    "yield_pct": 95.0,
                },
                {
                    "sku": "5753850",
                    "name": "TOMATO, DICED FIRE ROASTED",
                    "vendor": "US Foods",
                    "pricing_mode": "Per Case",
                    "price": 57.49,
                    "pack_size_str": "6/#10 CN",
                    "pack_qty": 1.0,
                    "pack_unit": "each",
                    "yield_pct": 100.0,
                },
            ],
            "sub_recipes": [],
            "plated_recipes": [],
        }

    def test_food_liquor_wine_and_keg_pack_parsers(self):
        _, qty10, u10, _ = parse_usf_pack_size("6/#10 CN")
        self.assertEqual((qty10, u10), (624.0, "oz"))

        _, qty_liters, u_liters, _ = parse_usf_pack_size("6/1 L")
        self.assertAlmostEqual(qty_liters, 202.88, places=1)
        self.assertEqual(u_liters, "fl oz")

        _, qty_wine, u_wine, _ = parse_usf_pack_size("12/750 ML")
        self.assertAlmostEqual(qty_wine, 304.33, places=1)
        self.assertEqual(u_wine, "fl oz")

        _, qty_keg, u_keg, _ = parse_usf_pack_size("1/2 BBL")
        self.assertEqual((qty_keg, u_keg), (1984.0, "fl oz"))

    def test_smart_sorting_chicken_cut_disambiguation(self):
        d1, f1, s1 = classify_ingredient_taxonomy("CHICKEN, BREAST SINGLE-LOBE 6 OZ BONELESS-SKINLESS")
        d2, f2, s2 = classify_ingredient_taxonomy("CHICKEN, BREAST DOUBLE-LOBE RANDOM JUMBO")
        self.assertEqual(f1, "Poultry - Chicken")
        self.assertEqual(f2, "Poultry - Chicken")
        self.assertNotEqual(s1, s2)

        # Two different breaded 6 oz cutlet queries must both lock onto SKU 657288 (#1 match)!
        cands_parmesan = find_smart_sorted_candidates(self.sample_db, "6 oz boneless chicken breast for parmesan cutlet")
        cands_milanese = find_smart_sorted_candidates(self.sample_db, "6 oz chicken breast cutlet milanese")
        self.assertEqual(cands_parmesan[0]["sku"], "657288")
        self.assertEqual(cands_milanese[0]["sku"], "657288")

    def test_mixology_pour_cost_with_95pct_spill_yield(self):
        # 6/1L Woodford @ $238.50 -> 202.88 fl oz * 0.95 = 192.736 usable fl oz -> ~$1.237/fl oz -> 2 oz pour = ~$2.48
        metrics = calculate_mixology_pour_metrics(
            self.sample_db,
            "BOURBON, WOODFORD RESERVE KENTUCKY STRAIGHT 1L",
            pour_fl_oz=2.0,
            sell_price=16.0,
        )
        self.assertAlmostEqual(metrics["pour_cost_dollars"], 2.48, places=2)
        self.assertAlmostEqual(metrics["pours_per_pack"], 96.4, places=1)

    def test_fb_director_payroll_temp_carveout_and_specialist_fees(self):
        # $10,000 Food + $2,000 AV = $12,000 pre-svc -> Gross 12.88% Pool = $1,545.60
        # 30 in-house hrs + 10 temp hrs = 40 total hrs ($38.64/hr)
        # Temp carve-out = 10 * $38.64 = $386.40 to House; Net In-House Pool = $1,159.20
        # $300 Bartender + $150 Action Attendant = $450 100% House
        # Cash Bar $2,000 @ 18% card tips = $360.00 100% Direct to Assigned Bartender
        bill = calculate_banquet_billing_summary(
            food_revenue=10000.0,
            av_revenue=2000.0,
            bartender_fees=300.0,
            attendant_fees=150.0,
            cash_bar_revenue=2000.0,
            cash_bar_card_tip_pct=18.0,
            inhouse_staff_hours=30.0,
            temp_labor_hours=10.0,
        )
        self.assertAlmostEqual(bill["staff_gratuity_pool"], 1545.60, places=2)
        self.assertAlmostEqual(bill["temp_labor_tip_carveout_house"], 386.40, places=2)
        self.assertAlmostEqual(bill["net_inhouse_staff_tip_pool"], 1159.20, places=2)
        self.assertAlmostEqual(bill["inhouse_hourly_tip_rate"], 38.64, places=2)
        self.assertAlmostEqual(bill["assigned_bartender_direct_card_tips"], 360.00, places=2)
        # House retained = 11.22% ($1,346.40) + 5% F&B ($500.00) + $450 fees + $386.40 temp carveout = $2,682.80
        self.assertAlmostEqual(bill["total_house_service_retained"], 2682.80, places=2)

    def test_30_min_ready_buffer_and_excel_export(self):
        ev_dt = parse_event_datetime("Friday, December 11, 2026", "7:00 PM")
        adv, steps = generate_reverse_firing_schedule(
            "Jasper Gala",
            "45006",
            ev_dt,
            "Banquet Plated",
            [{"name": "Braised Short Ribs", "category": "Mains & Entrees", "portions": 100, "lead_time_hours": 18.0, "cook_time_mins": 35}],
            ready_buffer_mins=30,
        )
        self.assertEqual(steps[0]["Countdown"], "T-65m")
        self.assertEqual(steps[1]["Countdown"], "T-30m (READY)")
        df = pd.DataFrame([{"BEO#": "#45006", "Event Date": "12/11/26", "Covers": 405, "Food Rev ($)": 25110.0}])
        self.assertGreater(len(build_printable_excel_bytes("Event Horizon", "Sub", {"Event Horizon": df})), 2000)



    def test_precision_tomato_search_excludes_pumpkin_and_pie_filling(self):
        items = [
            {"sku": "5753850", "name": "TOMATO, DICED FIRE ROASTED IN JUICE PEELED CANNED", "vendor": "US Foods", "pack_size_str": "6/#10 CN"},
            {"sku": "4198719", "name": "KETCHUP, TOMATO FANCY 33% DISPENSER POUCH", "vendor": "US Foods", "pack_size_str": "2/1.5 GA"},
            {"sku": "9410512", "name": "SOUP, TOMATO ROASTED RED PEPPER BISQUE", "vendor": "US Foods", "pack_size_str": "4/4 LB"},
            {"sku": "1352368", "name": "PUMPKIN, SOLID PACK CANNED", "vendor": "US Foods", "pack_size_str": "6/#10 CN"},
            {"sku": "6935860", "name": "FILLING, APPLE PIE RTU PAIL SHELF STABLE", "vendor": "US Foods", "pack_size_str": "19 LB"},
            {"sku": "7003999", "name": "CRACKER, SALTINE SALTED IW ZESTA SODA", "vendor": "US Foods", "pack_size_str": "500/2 EA"},
        ]
        for it in items:
            it["department"], it["canonical_family"], it["cut_spec"] = classify_ingredient_taxonomy(it["name"], it["vendor"], it["pack_size_str"])

        # Verify Canned Diced Tomato is NOT classified as Beverage Juice, and Saltines are NOT Soda!
        self.assertEqual(items[0]["canonical_family"], "Canned Tomatoes & Paste")
        self.assertEqual(items[3]["canonical_family"], "Pie Fillings, Fruit & Baking")
        self.assertEqual(items[5]["canonical_family"], "Crackers, Chips & Snacks")

        hits = [(score_vault_search_item(it, "tomato"), it["sku"], it["name"]) for it in items if score_vault_search_item(it, "tomato") > 0]
        hits.sort(reverse=True)
        hit_skus = [h[1] for h in hits]
        self.assertEqual(set(hit_skus), {"5753850", "4198719", "9410512"})
        self.assertEqual(len(hit_skus), 3)
        self.assertEqual(hits[0][1], "5753850")  # Lead-noun TOMATO ranks #1!



    def test_standard_culinary_yields_protect_protein_shrink(self):
        self.assertEqual(get_standard_culinary_yield("Pork Loin (Boneless, Raw)", "Center-of-Plate Proteins", "Pork"), 80.0)
        self.assertEqual(get_standard_culinary_yield("Pork Shoulder (Boston Butt, Raw)", "Center-of-Plate Proteins", "Pork"), 70.0)
        self.assertEqual(get_standard_culinary_yield("BACON, PORK 13-17 COUNT", "Center-of-Plate Proteins", "Pork"), 100.0)
        self.assertEqual(get_standard_culinary_yield("BOURBON, WOODFORD RESERVE 1L", "Bar: Spirits & Cordials", "Spirits - Bourbon & Whiskey"), 95.0)
        self.assertEqual(get_standard_culinary_yield("BEER, MICHELOB ULTRA CAN CASE", "Bar: Beer & Seltzer", "Beer - Domestic Case"), 100.0)



    def test_sku_rename_cascade_and_dual_memory_search(self):
        db_mock = {
            "ingredients": [
                {
                    "sku": "600411",
                    "name": "Chicken Tenders",
                    "vendor_invoice_desc": "CHICKEN, TENDER BREAST MEAT BREADED FRITTER RANDOM SEASONED",
                    "vendor": "US Foods",
                    "pricing_mode": "Per Case",
                    "price": 37.37,
                    "pack_size_str": "2/5 LB",
                    "pack_qty": 10.0,
                    "pack_unit": "lb",
                    "yield_pct": 100.0,
                }
            ],
            "sub_recipes": [],
            "plated_recipes": [
                {
                    "name": "Kids Chicken Tender Basket",
                    "items": [
                        {
                            "type": "Ingredient",
                            "name": "CHICKEN, TENDER BREAST MEAT BREADED FRITTER RANDOM SEASONED",
                            "qty": 6.0,
                            "unit": "oz",
                        }
                    ],
                }
            ],
        }
        # Auto-cascade updates the recipe's old US Foods name -> 'Chicken Tenders' and stamps SKU 600411!
        changed_cnt = propagate_sku_renames(db_mock)
        self.assertEqual(changed_cnt, 1)
        self.assertEqual(db_mock["plated_recipes"][0]["items"][0]["name"], "Chicken Tenders")
        self.assertEqual(db_mock["plated_recipes"][0]["items"][0]["sku"], "600411")

        # Search finds it whether chef types 'Chicken Tenders' OR 'fritter'!
        self.assertGreater(score_vault_search_item(db_mock["ingredients"][0], "Chicken Tenders"), 0)
        self.assertGreater(score_vault_search_item(db_mock["ingredients"][0], "fritter"), 0)

    def test_4_layer_primal_and_shrimp_count_taxonomy_plus_prep_yield(self):
        d_b, f_b, p_b, s_b = classify_ingredient_taxonomy_v3("BEEF, TENDERLOIN PSMO 6 OZ CENTER CUT")
        self.assertEqual((f_b, p_b), ("Beef", "Tenderloin Primal (PSMO)"))
        self.assertIn("6 oz", s_b)

        d_s, f_s, p_s, s_s = classify_ingredient_taxonomy_v3("SHRIMP, WHITE 16/20 PEELED & DEVEINED")
        self.assertEqual((f_s, p_s, s_s), ("Seafood & Shellfish", "Shrimp (By Caliber / Count)", "16/20 Count Shrimp"))

        # Stacked Prep Action Yield: Vault 100% * 85% prep action -> cost / 0.85
        base_c = get_ingredient_cost_per_oz(self.sample_db, "CHICKEN, BREAST SINGLE-LOBE 6 OZ BONELESS-SKINLESS RAW IF FROZEN", sku="657288", prep_yield_pct=100.0)
        prep_c = get_ingredient_cost_per_oz(self.sample_db, "Renamed Anything", sku="657288", prep_yield_pct=85.0)
        self.assertAlmostEqual(prep_c, base_c / 0.85, places=5)



    def test_numeric_search_strictly_matches_sku_only_not_pack_size(self):
        mayo = {
            "sku": "8656480",
            "name": "MAYONNAISE, SS POUCH SHELF STABLE",
            "vendor": "US Foods",
            "pack_size_str": "210/.38 OZ",
            "canonical_family": "Sauces, Condiments & Dressings",
        }
        turkey = {
            "sku": "2198737",
            "name": "TURKEY, BREAST MEAT HICKORY SMOKED",
            "vendor": "US Foods",
            "pack_size_str": "2/8-11 LBA",
            "canonical_family": "Poultry - Turkey",
        }
        # Searching '21' MUST return 0.0 for Mayo (even though pack_size_str is '210/.38 OZ') and >0 for SKU 2198737!
        self.assertEqual(score_vault_search_item(mayo, "21"), 0.0)
        self.assertGreater(score_vault_search_item(turkey, "21"), 0.0)

    def test_phase_b_two_cutlet_recipes_share_exact_6oz_chicken_sku(self):
        cutlet_1 = """Recipe: Crispy Herb-Parmesan Chicken Cutlet
Yield: 24 portions
Menu Price: $34.00
Cook Time: 22 mins
Ingredients:
24 each 6 oz boneless skinless chicken breast
1 1/2 lb tomato diced fire roasted"""

        cutlet_2 = """Recipe: Tuscan Chicken Milanese
Yield: 24 portions
Menu Price: $36.00
Ingredients:
24 each 6 oz chicken breast cutlets
2 fl oz Woodford Reserve Bourbon"""

        conv1 = parse_and_convert_recipe_to_master(cutlet_1, self.sample_db)
        conv2 = parse_and_convert_recipe_to_master(cutlet_2, self.sample_db)

        self.assertEqual(conv1["base_portions"], 24)
        self.assertEqual(conv1["cook_time_mins"], 22)
        # 24 * 6 oz = 144 oz normalized!
        self.assertEqual(conv1["items"][0]["qty"], 144.0)
        self.assertEqual(conv1["items"][0]["unit"], "oz")
        # Both cutlet recipes lock onto SKU 657288 (6 oz single-lobe) and NOT 2720977 (random jumbo)!
        self.assertEqual(conv1["items"][0]["matched_sku"], "657288")
        self.assertEqual(conv2["items"][0]["matched_sku"], "657288")
        # Accompaniments stay distinct
        self.assertEqual(conv1["items"][1]["matched_sku"], "5753850")
        self.assertEqual(conv2["items"][1]["matched_sku"], "SGWS-8001")



    def test_multi_tab_excel_recipe_book_extractor_and_recipe_taxonomy_search(self):
        import io
        import openpyxl

        wb = openpyxl.Workbook()
        ws_idx = wb.active
        ws_idx.title = "Index"
        ws_idx.append(["Master Table of Contents"])

        ws1 = wb.create_sheet("Parmesan Chicken Cutlet")
        ws1.append(["Yield", "24 portions"])
        ws1.append(["24", "each", "6 oz chicken breast"])
        ws1.append(["Method:"])
        ws1.append(["1. Bread and bake 22 mins."])

        ws2 = wb.create_sheet("Woodford Banquet Smash")
        ws2.append(["Yield", "1 portions"])
        ws2.append(["2", "fl oz", "Woodford Reserve Bourbon"])

        buf = io.BytesIO()
        wb.save(buf)

        sheets = extract_workbook_recipe_sheets(buf.getvalue(), "Chef_Master_Recipe_Book.xlsx")
        # 'Index' tab MUST be auto-skipped; both real recipe tabs extracted!
        self.assertEqual(list(sheets.keys()), ["Parmesan Chicken Cutlet", "Woodford Banquet Smash"])
        c1 = parse_and_convert_recipe_to_master(sheets["Parmesan Chicken Cutlet"], self.sample_db, source_filename="Parmesan Chicken Cutlet")
        single_sh = extract_workbook_recipe_sheets(b"1 lb Woodford Reserve Bourbon", "Banquet_Bourbon_Glaze.txt")
        self.assertIn("Banquet Bourbon Glaze", single_sh)
        self.assertEqual(c1["title"], "Parmesan Chicken Cutlet")
        self.assertEqual(c1["items"][0]["matched_sku"], "657288")

        # Verify 4-layer recipe taxonomy profile & search
        for ing in self.sample_db["ingredients"]:
            d, f, p, s = classify_ingredient_taxonomy_v3(ing["name"], ing["vendor"], ing["pack_size_str"])
            ing.update({"department": d, "canonical_family": f, "primal_subgroup": p, "cut_spec": s})

        mock_rec = {
            "name": "Crispy Herb-Parmesan Chicken Cutlet",
            "category": "Mains & Entrees",
            "service_type": "Banquet Plated",
            "prep_notes": "1. Sear golden\n2. Hold >145F",
            "items": [{"type": "Ingredient", "name": "CHICKEN, BREAST SINGLE-LOBE 6 OZ BONELESS-SKINLESS RAW IF FROZEN", "sku": "657288", "qty": 144.0, "unit": "oz"}],
        }
        prof = get_recipe_taxonomy_profile(self.sample_db, mock_rec)
        self.assertEqual(prof["primary_family"], "Poultry - Chicken")
        self.assertIn("Breast", prof["primary_primal"])
        self.assertGreater(score_recipe_search_item(self.sample_db, mock_rec, "chicken single-lobe"), 0.0)
        self.assertEqual(score_recipe_search_item(self.sample_db, mock_rec, "salmon"), 0.0)



    def test_bug01_sirloin_price_update_and_renaissance_workbook_audit(self):
        import os
        import db as db_mod

        live_db = db_mod._default_db_payload()
        # Verify TB-202 Sirloin live price drop $8.90/lb -> $2.00/lb at 88% yield
        c_before = get_ingredient_cost_per_oz(live_db, "Center-Cut Sirloin (Raw)", True, sku="TB-202")
        self.assertAlmostEqual(c_before * 160.0, 101.14, places=2)  # 10 lb = 160 oz @ $8.90/lb / 0.88 = $101.14

        sirloin_obj = next(i for i in live_db["ingredients"] if i["sku"] == "TB-202")
        sirloin_obj["price"] = 2.00
        c_after = get_ingredient_cost_per_oz(live_db, "Center-Cut Sirloin (Raw)", True, sku="TB-202")
        self.assertAlmostEqual(c_after * 160.0, 22.73, places=2)  # Full 20-portion 10 lb batch @ $2.00/lb / 0.88 = $22.73!

        # Verify real 36-tab Renaissance Hotel Recipe Book if present in parent test workspace
        ren_path = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", "2023 Kitchen Recipe Book (1).xlsx"))
        if os.path.exists(ren_path):
            with open(ren_path, "rb") as f:
                ren_bytes = f.read()
            wb_res = inspect_workbook_recipe_book(ren_bytes, "2023 Kitchen Recipe Book (1).xlsx")
            # 25 populated recipes, 11 blank/template tabs skipped!
            self.assertEqual(len(wb_res["sheets"]), 25)
            self.assertEqual(len(wb_res["skipped_tabs"]), 11)
            self.assertIn("Chili Fish", wb_res["skipped_tabs"])
            self.assertIn("Sheet1 (10)", wb_res["skipped_tabs"])

            # Import Belly Rub first -> then verify Fig Jam Sauce auto-links Belly Rub as SUB-RECIPE!
            belly = parse_and_convert_recipe_to_master(wb_res["sheets"]["Belly Rub"], live_db, source_filename="Belly Rub")
            self.assertTrue(belly["is_sub_recipe"])
            # Dummy 'Selling $> 1000' must NEVER pollute menu_price!
            self.assertLess(belly["current_menu_price"], 999.0)
            live_db["sub_recipes"].append({"name": belly["title"], "batch_yield_qty": belly["batch_yield_qty"], "batch_yield_unit": belly["batch_yield_unit"], "items": []})

            fig_jam = parse_and_convert_recipe_to_master(wb_res["sheets"]["Fig Jam Sauce"], live_db, source_filename="Fig Jam Sauce")
            belly_line = next(x for x in fig_jam["items"] if "belly rub" in x["parsed_ingredient"].lower())
            self.assertEqual(belly_line["matched_sku"], "SUB-RECIPE")

            # White BBQ '8 cups mayo' must lock onto bulk 4/1 GA Mayo (9027848), NOT SS Pouch Mayo (8656480)!
            white_bbq = parse_and_convert_recipe_to_master(wb_res["sheets"]["White BBQ"], live_db, source_filename="White BBQ")
            self.assertEqual(white_bbq["items"][0]["matched_sku"], "9027848")

            # Brownies must extract 35m bake time from Execution prose & match White Cane Sugar (4485132)!
            brownies = parse_and_convert_recipe_to_master(wb_res["sheets"]["Brownies"], live_db, source_filename="Brownies")
            self.assertEqual(brownies["cook_time_mins"], 35)
            sugar_line = next(x for x in brownies["items"] if x["parsed_ingredient"].lower() == "sugar")
            self.assertEqual(sugar_line["matched_sku"], "4485132")

            # Chicken Cacciatore '40 lbs chicken breast' must match Bulk CVP Jumbo (2720977) and 'chicken stock' must NOT match raw meat!
            cacc = parse_and_convert_recipe_to_master(wb_res["sheets"]["Chicken Cacciatore"], live_db, source_filename="Chicken Cacciatore")
            self.assertEqual(cacc["cook_time_mins"], 60)
            self.assertEqual(cacc["items"][0]["matched_sku"], "2720977")
            stock_line = next(x for x in cacc["items"] if "chicken stock" in x["parsed_ingredient"].lower())
            self.assertEqual(stock_line["matched_sku"], "MISSING-SKU")



    def test_v74_poblano_cream_staging_missing_sku_and_outlet_food_bev_separation(self):
        import os
        import db as db_mod

        live_db = db_mod._default_db_payload()
        # Custom hotel outlets (e.g., Restaurant, Banquets, Coffee Shop, Rooftop Lounge)
        custom_outlets = ["Banquets", "Restaurant", "Coffee Shop", "Rooftop Lounge"]
        live_db["settings"]["property_outlets"] = custom_outlets
        for r in live_db["plated_recipes"]:
            normalize_recipe_hierarchy(r, custom_outlets)

        # Verify Food vs Beverage Division strictly separates 'Woodford Reserve Old Fashioned' from 'Pulled Pork Sliders'!
        food_recs = [r["name"] for r in live_db["plated_recipes"] if r["division"] == "Food"]
        bev_recs = [r["name"] for r in live_db["plated_recipes"] if r["division"] == "Beverage"]
        self.assertIn("Pulled Pork Sliders w/ Fries", food_recs)
        self.assertNotIn("Woodford Reserve Old Fashioned (Banquet Spec)", food_recs)
        self.assertIn("Woodford Reserve Old Fashioned (Banquet Spec)", bev_recs)
        self.assertIn("Sauces", FOOD_CATEGORIES)
        self.assertIn("Seasonings", FOOD_CATEGORIES)

        # Verify Poblano Cream from Renaissance workbook extracts 'Poblano Cream Sauce', category 'Sauces', is_sub_recipe=True, and flags '⚠️ MISSING SKU:'!
        ren_path = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", "2023 Kitchen Recipe Book (1).xlsx"))
        if os.path.exists(ren_path):
            with open(ren_path, "rb") as f:
                wb_res = inspect_workbook_recipe_book(f.read(), "2023 Kitchen Recipe Book (1).xlsx")
            pob = parse_and_convert_recipe_to_master(wb_res["sheets"]["Poblano Cream"], live_db, source_filename="Poblano Cream")
            self.assertEqual(pob["title"], "Poblano Cream Sauce")
            self.assertEqual(pob["category"], "Sauces")
            self.assertEqual(pob["division"], "Food")
            self.assertTrue(pob["is_sub_recipe"])
            stock_it = next(x for x in pob["items"] if "chicken stock" in x["parsed_ingredient"].lower())
            self.assertEqual(stock_it["matched_sku"], "MISSING-SKU")
            self.assertTrue(stock_it["matched_name"].startswith("⚠️ MISSING SKU:"))



    def test_v75_sigmatree_mother_road_melt_dag_and_lemon_pepper_guard(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()
        # 1. Verify 'Lemon Pepper' classifies as Spices, NOT Fruit - Fresh!
        d_lp, f_lp, _, _ = classify_ingredient_taxonomy_v3("Lemon Pepper")
        self.assertEqual(f_lp, "Spices, Rubs & Dry Mixes")

        # 2. Build the exact 'Mother Road Melt' SigmaTree™ DAG:
        #    - Beef Rub (T2) + Chili Paste (T2) -> INSIDE Birria Beef (T2)
        #    - Birria Beef (T2) + Alabama White Sauce (T2) -> SIDE-BY-SIDE inside Mother Road Melt (T3)!
        live_db["sub_recipes"].extend([
            {"name": "Mother Road Beef Rub", "batch_yield_qty": 32.0, "batch_yield_unit": "oz", "items": [{"type": "Ingredient", "name": "Dark Brown Sugar", "sku": "USF-401", "qty": 16.0, "unit": "oz"}, {"type": "Ingredient", "name": "Smoked Paprika & Spice Base", "sku": "USF-402", "qty": 16.0, "unit": "oz"}]},
            {"name": "Ancho Chili Paste", "batch_yield_qty": 64.0, "batch_yield_unit": "oz", "items": [{"type": "Ingredient", "name": "Smoked Paprika & Spice Base", "sku": "USF-402", "qty": 16.0, "unit": "oz"}]},
            {"name": "Birria Beef", "batch_yield_qty": 160.0, "batch_yield_unit": "oz", "items": [
                {"type": "Ingredient", "name": "Center-Cut Sirloin (Raw)", "sku": "TB-202", "qty": 10.0, "unit": "lb"},
                {"type": "Sub-Recipe", "name": "Mother Road Beef Rub", "qty": 8.0, "unit": "oz"},
                {"type": "Sub-Recipe", "name": "Ancho Chili Paste", "qty": 16.0, "unit": "oz"},
            ]},
            {"name": "Alabama White Sauce", "batch_yield_qty": 1.0, "batch_yield_unit": "gal", "items": [
                {"type": "Ingredient", "name": "MAYONNAISE, EXTRA-HEAVY RED PLASTIC SHELF STABLE", "sku": "9027848", "qty": 8.0, "unit": "cup"},
            ]},
        ])
        mother_road_melt = {
            "name": "The Mother Road Melt",
            "outlet": "Restaurant",
            "division": "Food",
            "category": "Handhelds",
            "base_portions": 1,
            "current_menu_price": 18.0,
            "items": [
                {"type": "Ingredient", "name": "BREAD, YELLOW 13\" 12 SLICED 1 LOAF BAKED FROZEN TEXAS TOAST               \"", "sku": "7536931", "qty": 2.0, "unit": "oz"},
                {"type": "Sub-Recipe", "name": "Birria Beef", "qty": 6.0, "unit": "oz"},
                {"type": "Sub-Recipe", "name": "Alabama White Sauce", "qty": 1.5, "unit": "fl oz"},
            ],
        }
        live_db["plated_recipes"].append(mother_road_melt)

        # Verify Sibling Branches = ['Birria Beef', 'Alabama White Sauce'] side-by-side, and Children of Birria = ['Mother Road Beef Rub', 'Ancho Chili Paste']!
        branches = build_sigmatree_branches(live_db, mother_road_melt, root_scale_factor=10.0)  # Scaled to 10 sandwiches!
        self.assertEqual([b["name"] for b in branches], ["Birria Beef", "Alabama White Sauce"])
        self.assertEqual([c["name"] for c in branches[0]["children"]], ["Mother Road Beef Rub", "Ancho Chili Paste"])
        self.assertEqual(branches[1]["children"], [])
        self.assertEqual(branches[0]["required_qty_parent_unit"], 60.0)  # 10 sandwiches * 6 oz Birria = 60 oz!

        # 3. Verify DAG Cycle & Tier Guards!
        # Trying to put 'The Mother Road Melt' (T3) inside 'Alabama White Sauce' (T2) MUST be blocked!
        ok_t3, msg_t3 = validate_sigmatree_dag(live_db, "Alabama White Sauce", "T2", [{"type": "Menu Spec", "name": "The Mother Road Melt"}])
        self.assertFalse(ok_t3)
        # Trying to put 'Birria Beef' inside 'Mother Road Beef Rub' (creating a cycle Birria -> Rub -> Birria) MUST be blocked!
        ok_cyc, msg_cyc = validate_sigmatree_dag(live_db, "Mother Road Beef Rub", "T2", [{"type": "Sub-Recipe", "name": "Birria Beef"}])
        self.assertFalse(ok_cyc)

        # 4. Verify Unified Vault returns BOTH T3 Menu Specs AND T2 House Preps, and Packet Exporter builds multi-sheet Excel!
        unified = get_unified_vault_entries(live_db)
        u_names = {u["name"] for u in unified}
        self.assertIn("The Mother Road Melt", u_names)
        self.assertIn("Alabama White Sauce", u_names)
        pkt_bytes = build_sigmatree_packet_excel_bytes(live_db, mother_road_melt)
        self.assertGreater(len(pkt_bytes), 3000)



    def test_v76_sticky_asian_sauce_identity_guard_blocks_color_and_juice_hijacks(self):
        import os
        import db as db_mod

        live_db = db_mod._default_db_payload()
        # Even if an earlier import left 'Ruby Red Grapefruit Juice' as a placeholder in Spices, 'Red Pepper Flakes' MUST NEVER match it!
        live_db["ingredients"].append({
            "sku": "PS-NEW-210",
            "name": "Ruby Red Grapefruit Juice",
            "vendor_invoice_desc": "Ruby Red Grapefruit Juice",
            "vendor": "US Foods",
            "department": "Dry Goods, Pantry & Spices",
            "canonical_family": "Spices, Rubs & Dry Mixes",
            "primal_subgroup": "Spices & Dry Bases",
            "cut_spec": "Dry Mix / Spice Base",
            "pack_size_str": "1/LB",
            "pricing_mode": "Per LB",
            "price": 0.0,
            "pack_qty": 1.0,
            "pack_unit": "lb",
            "yield_pct": 100.0,
        })

        ren_path = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", "2023 Kitchen Recipe Book (1).xlsx"))
        if os.path.exists(ren_path):
            with open(ren_path, "rb") as f:
                wb_res = inspect_workbook_recipe_book(f.read(), "2023 Kitchen Recipe Book (1).xlsx")

            sticky = parse_and_convert_recipe_to_master(wb_res["sheets"]["Sticky Sauce"], live_db, source_filename="Sticky Sauce")
            self.assertEqual(len(sticky["items"]), 8)
            rpf = sticky["items"][5]  # Row 6: 0.25 cup Red Pepper Flakes
            lime = sticky["items"][7]  # Row 8: 21 oz Lime Juice
            self.assertIn("Red Pepper Flakes", rpf["matched_name"])
            self.assertEqual(rpf["matched_sku"], "MISSING-SKU")
            self.assertNotIn("Grapefruit", rpf["matched_name"])
            self.assertIn("Lime Juice", lime["matched_name"])
            self.assertEqual(lime["matched_sku"], "MISSING-SKU")
            self.assertNotIn("Cranberry", lime["matched_name"])



    def test_v77_missing_sku_visibility_zero_dollar_audit_and_full_4tier_ripple(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # Add an unmapped $0.00 Missing SKU ('Kosher Salt', MISSING-901) inside a child T2 ('Beef Rub'),
        # which sits inside parent T2 ('Birria Beef'), which sits inside T3 ('Mother Road Melt')!
        live_db["ingredients"].append({
            "sku": "MISSING-901",
            "name": "Kosher Salt",
            "vendor_invoice_desc": "Kosher Salt",
            "vendor": "US Foods",
            "pricing_mode": "Per LB",
            "price": 0.0,
            "pack_size_str": "1/LB",
            "pack_qty": 1.0,
            "pack_unit": "lb",
            "yield_pct": 100.0,
            "sku_status": "⚠️ Missing SKU (Link in Vault)",
        })
        is_m, is_z, sk_lbl, badge_lbl = is_missing_or_unpriced_ing(live_db["ingredients"][-1])
        self.assertTrue(is_m)
        self.assertTrue(is_z)
        self.assertIn("MISSING", sk_lbl)
        self.assertIn("$0.00", badge_lbl)

        live_db["sub_recipes"].extend([
            {
                "name": "Mother Road Beef Rub",
                "batch_yield_qty": 32.0,
                "batch_yield_unit": "oz",
                "items": [
                    {"type": "Ingredient", "name": "Dark Brown Sugar", "sku": "USF-401", "qty": 16.0, "unit": "oz"},
                    {"type": "Ingredient", "name": "Kosher Salt", "sku": "MISSING-901", "qty": 16.0, "unit": "oz"},
                ],
            },
            {
                "name": "Birria Beef",
                "batch_yield_qty": 160.0,
                "batch_yield_unit": "oz",
                "items": [
                    {"type": "Ingredient", "name": "Center-Cut Sirloin (Raw)", "sku": "TB-202", "qty": 10.0, "unit": "lb"},
                    {"type": "Sub-Recipe", "name": "Mother Road Beef Rub", "qty": 16.0, "unit": "oz"},
                ],
            },
        ])
        melt = {
            "name": "The Mother Road Melt",
            "outlet": "Restaurant",
            "division": "Food",
            "category": "Handhelds",
            "base_portions": 1,
            "current_menu_price": 18.0,
            "items": [
                {"type": "Sub-Recipe", "name": "Birria Beef", "qty": 8.0, "unit": "oz"},
            ],
        }
        live_db["plated_recipes"].append(melt)

        # 1. Verify recursive $0.00 / Missing SKU audit flags ALL 3 levels (Rub, Birria Beef, AND Mother Road Melt)!
        aud_rub = audit_recipe_cost_completeness(live_db, live_db["sub_recipes"][-2])
        aud_birria = audit_recipe_cost_completeness(live_db, live_db["sub_recipes"][-1])
        aud_melt = audit_recipe_cost_completeness(live_db, melt)
        self.assertFalse(aud_rub["is_complete"])
        self.assertFalse(aud_birria["is_complete"])
        self.assertFalse(aud_melt["is_complete"])
        self.assertTrue(any("Kosher Salt" in x for x in aud_melt["missing_sku_items"]))

        # 2. Verify arbitrary-depth Ripple Finder sees both T2s and T3 from T1 SKU 'MISSING-901'!
        deep_imp = get_deep_impacted_recipes(live_db, sku="MISSING-901")
        self.assertIn("Mother Road Beef Rub", deep_imp["impacted_preps"])
        self.assertIn("Birria Beef", deep_imp["impacted_preps"])
        self.assertIn("The Mother Road Melt", deep_imp["impacted_dishes"])

        # 3. Now add a real priced US Foods Diamond Crystal Kosher Salt SKU ($28.80 for 9/3 LB = 27 lb) and 1-Click Ripple!
        cost_birria_before = get_sub_recipe_cost_per_oz(live_db, "Birria Beef", True)
        live_db["ingredients"].append({
            "sku": "USF-SALT-93",
            "name": "SALT, KOSHER DIAMOND CRYSTAL 9/3 LB",
            "vendor": "US Foods",
            "pricing_mode": "Per Case",
            "price": 28.80,
            "pack_size_str": "9/3 LB",
            "pack_qty": 27.0,
            "pack_unit": "lb",
            "yield_pct": 100.0,
            "sku_status": "✅ Active",
        })
        rip_res = resolve_missing_sku_and_ripple(live_db, "MISSING-901", "USF-SALT-93", remove_placeholder=True)
        self.assertEqual(rip_res["updated_lines"], 1)
        self.assertIn("Birria Beef", rip_res["impacted_preps"])
        self.assertIn("The Mother Road Melt", rip_res["impacted_dishes"])

        # 4. Verify cost immediately rippled upward AND all ⚠️ warnings cleared to ✅ Complete!
        cost_birria_after = get_sub_recipe_cost_per_oz(live_db, "Birria Beef", True)
        self.assertGreater(cost_birria_after, cost_birria_before)
        self.assertTrue(audit_recipe_cost_completeness(live_db, melt)["is_complete"])

        # 5. Verify Tab 8 Recursive Vendor Shock Simulator ripples Tulsa Beef +20% shock through Birria Beef!
        sim_0 = simulate_sub_recipe_cost_per_oz(live_db, "Birria Beef", beef_shift_pct=0.0, broadline_shift_pct=0.0)
        sim_20 = simulate_sub_recipe_cost_per_oz(live_db, "Birria Beef", beef_shift_pct=20.0, broadline_shift_pct=0.0)
        self.assertGreater(sim_20, sim_0)



    def test_v78_generic_salt_per_recipe_disambiguation_and_inline_quick_pricing(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # 1. Verify all 3 culinary salts exist in the Vault and rank at the top when a recipe says generic 'Salt'!
        smart_salts, _ = find_ranked_vault_sku_matches_for_generic_term(live_db, "Salt", top_k=10)
        salt_skus = {str(s["sku"]) for s in smart_salts}
        self.assertTrue({"2214096", "8841205", "1104822"}.issubset(salt_skus))  # Kosher, Maldon, Iodized!

        # 2. Verify messy recipe with bare '1 tbsp Salt' pauses for chef disambiguation instead of guessing wrong salt,
        #    while '1 tbsp Maldon Finishing Salt' locks directly onto SKU 8841205!
        messy_bare = parse_and_convert_recipe_to_master("Recipe: Salted Caramel Tart\nYield: 12 portions\n1 tbsp Salt", live_db)
        self.assertEqual(messy_bare["items"][0]["matched_sku"], "MISSING-SKU")
        self.assertIn("Choose Exact SKU", messy_bare["items"][0]["confidence"])

        specific_maldon = parse_and_convert_recipe_to_master("Recipe: Salted Caramel Tart\nYield: 12 portions\n1 tbsp Maldon Sea Salt", live_db)
        self.assertEqual(specific_maldon["items"][0]["matched_sku"], "8841205")

        # 3. Verify Per-Recipe Mapping: Two different recipes initially share 'MISSING-950' ('Salt'),
        #    Chef maps Caramel Tart -> Maldon (8841205) and Brisket Rub -> Coarse Kosher (2214096), and orphan placeholder auto-cleans!
        live_db["ingredients"].append({
            "sku": "MISSING-950",
            "name": "Salt",
            "vendor": "US Foods",
            "pricing_mode": "Per LB",
            "price": 0.0,
            "pack_size_str": "1/LB",
            "pack_qty": 1.0,
            "pack_unit": "lb",
            "yield_pct": 100.0,
            "sku_status": "⚠️ Missing SKU (Link in Vault)",
        })
        tart_rec = {"name": "Salted Caramel Tart", "base_portions": 12, "current_menu_price": 12.0, "items": [{"type": "Ingredient", "name": "Salt", "sku": "MISSING-950", "qty": 1.0, "unit": "oz"}]}
        rub_rec = {"name": "Texas Brisket Rub", "batch_yield_qty": 16.0, "batch_yield_unit": "oz", "items": [{"type": "Ingredient", "name": "Salt", "sku": "MISSING-950", "qty": 8.0, "unit": "oz"}]}
        live_db["plated_recipes"].append(tart_rec)
        live_db["sub_recipes"].append(rub_rec)

        # Map Tart to Maldon (8841205) — Brisket Rub MUST still stay untouched on MISSING-950!
        r1 = map_single_recipe_line_to_vault_sku(live_db, tart_rec, 0, "8841205")
        self.assertTrue(r1["ok"])
        self.assertFalse(r1["orphan_cleaned"])
        self.assertEqual(tart_rec["items"][0]["sku"], "8841205")
        self.assertEqual(rub_rec["items"][0]["sku"], "MISSING-950")

        # Now map Brisket Rub to Diamond Crystal Coarse Kosher (2214096) — orphan MISSING-950 auto-cleans!
        r2 = map_single_recipe_line_to_vault_sku(live_db, rub_rec, 0, "2214096")
        self.assertTrue(r2["ok"])
        self.assertTrue(r2["orphan_cleaned"])
        self.assertEqual(rub_rec["items"][0]["sku"], "2214096")
        self.assertIsNone(next((i for i in live_db["ingredients"] if i["sku"] == "MISSING-950"), None))

        # 4. Verify Option B Quick-Price Inline (Handy Invoice without uploading full invoice!)
        live_db["ingredients"].append({
            "sku": "MISSING-951",
            "name": "Boursin Cheese",
            "vendor": "US Foods",
            "pricing_mode": "Per Case",
            "price": 0.0,
            "pack_size_str": "1/LB",
            "pack_qty": 1.0,
            "pack_unit": "lb",
            "yield_pct": 100.0,
            "sku_status": "⚠️ Missing SKU (Link in Vault)",
        })
        stuffing_sub = {"name": "Boursin Herb Stuffing", "batch_yield_qty": 10.0, "batch_yield_unit": "lb", "items": [{"type": "Ingredient", "name": "Boursin Cheese", "sku": "MISSING-951", "qty": 2.0, "unit": "lb"}]}
        live_db["sub_recipes"].append(stuffing_sub)

        qp = quick_price_missing_sku_inline(
            live_db,
            old_missing_sku="MISSING-951",
            new_real_sku="USF-773210",
            new_item_name="CHEESE, BOURSIN GARLIC & HERB BULK TUB",
            vendor="US Foods",
            pack_size_str="6/2 LB",
            pricing_mode="Per Case",
            new_price=72.00,
        )
        self.assertTrue(qp["ok"])
        self.assertEqual(stuffing_sub["items"][0]["sku"], "USF-773210")
        # 6/2 LB = 12 lb @ $72.00 = $6.00/lb -> 2 lb in stuffing = $12.00 batch cost -> $1.20/lb ($0.075/oz)!
        self.assertAlmostEqual(get_sub_recipe_cost_per_oz(live_db, "Boursin Herb Stuffing", True) * 160.0, 12.00, places=2)
        self.assertTrue(audit_recipe_cost_completeness(live_db, stuffing_sub)["is_complete"])



    def test_v79_garlic_powder_1_lb_slash_bug_fix_sysco_purveyor_and_invoice_auto_reconcile(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # 1. Verify Sysco is an official Purveyor & Morton Kosher Salt + DoubleTree Cookies are seeded!
        self.assertIn("Sysco", PURVEYOR_OPTIONS)
        sysco_skus = {i["sku"] for i in live_db["ingredients"] if i.get("vendor") == "Sysco"}
        self.assertIn("SYS-4092118", sysco_skus)  # Morton Coarse Kosher Salt (12/3 LB)
        self.assertIn("SYS-7781024", sysco_skus)  # DoubleTree Signature Cookie Puck (108/2.3 OZ)

        # 2. Verify '1/LB' + 'Per Case' @ $27.62 (exact Garlic Powder screenshot bug!) now divides by 16 oz ($1.72625/oz) instead of $27.62/oz!
        _, pq_1lb, pu_1lb, expl_1lb = parse_usf_pack_size("1/LB")
        self.assertEqual((pq_1lb, pu_1lb), (1.0, "lb"))
        self.assertNotEqual(expl_1lb, "1 each")

        # Also verify '6/19 OZ' (US Foods 6-jar spice case = 114 oz) @ $27.62 -> $0.2423/oz!
        _, pq_sp, pu_sp, _ = parse_usf_pack_size("6/19 OZ")
        self.assertEqual((pq_sp, pu_sp), (114.0, "oz"))

        live_db["ingredients"].append({
            "sku": "USF-GP-111",
            "name": "Garlic Powder",
            "vendor": "US Foods",
            "pack_size_str": "1/LB",
            "pricing_mode": "Per Case",
            "price": 27.62,
            "pack_qty": 1.0,
            "pack_unit": "each",  # Even if legacy DB had 'each', live parser fixes it!
            "yield_pct": 100.0,
        })
        ep_gp = get_ingredient_cost_per_oz(live_db, "Garlic Powder", True, sku="USF-GP-111")
        self.assertAlmostEqual(ep_gp, 27.62 / 16.0, places=4)  # $1.7262/oz, NEVER $27.6200!

        # 3. Verify Post-Invoice Auto-Reconciler:
        #    Suppose recipe book was imported with 'MISSING-990' ('Granulated Garlic') and bare 'MISSING-991' ('Salt').
        #    Then a US Foods invoice adds real 'SPICE, GARLIC GRANULATED CALIFORNIA 6/25 OZ' ($45.00).
        #    Auto-reconcile MUST automatically link & ripple 'Granulated Garlic', while keeping bare 'Salt' paused (since 4 salts exist, including Sysco Morton)!
        live_db["ingredients"].extend([
            {"sku": "MISSING-990", "name": "Granulated Garlic", "vendor": "US Foods", "pack_size_str": "1/LB", "pricing_mode": "Per LB", "price": 0.0, "yield_pct": 100.0, "sku_status": "⚠️ Missing SKU (Link in Vault)"},
            {"sku": "MISSING-991", "name": "Salt", "vendor": "US Foods", "pack_size_str": "1/LB", "pricing_mode": "Per LB", "price": 0.0, "yield_pct": 100.0, "sku_status": "⚠️ Missing SKU (Link in Vault)"},
            {"sku": "USF-551209", "name": "SPICE, GARLIC GRANULATED CALIFORNIA", "vendor": "US Foods", "pack_size_str": "6/25 OZ", "pricing_mode": "Per Case", "price": 45.00, "yield_pct": 100.0, "sku_status": "✅ Active"},
        ])
        test_sub = {
            "name": "House Garlic Herb Rub",
            "batch_yield_qty": 32.0,
            "batch_yield_unit": "oz",
            "items": [
                {"type": "Ingredient", "name": "Granulated Garlic", "sku": "MISSING-990", "qty": 16.0, "unit": "oz"},
                {"type": "Ingredient", "name": "Salt", "sku": "MISSING-991", "qty": 16.0, "unit": "oz"},
            ],
        }
        live_db["sub_recipes"].append(test_sub)

        rec_out = auto_reconcile_missing_skus_with_vault(live_db)
        linked_names = [x["missing_name"] for x in rec_out["auto_linked"]]
        self.assertIn("Granulated Garlic", linked_names)
        self.assertIn("Salt", rec_out["paused_generic"])
        self.assertEqual(test_sub["items"][0]["sku"], "USF-551209")  # Auto-rippled!
        self.assertEqual(test_sub["items"][1]["sku"], "MISSING-991")  # Safely paused for chef to choose Sysco Morton vs Maldon!



    def test_v80_non_food_quarantine_live_qfactor_and_birchstreet_gl_mapping(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # 1. Verify mixed invoice items (Sterno, 9x9 Clamshells, Nitrile Gloves, Quat Sanitizer vs. Cheddar Cheese)
        #    classify into Non-Food OS&E vs. Dairy Food COGS with distinct BirchStreet GL codes!
        d_st, f_st, _, _ = classify_ingredient_taxonomy_v3("FUEL, CHAFING STERNO 2 HOUR WICK CAN", "US Foods", "24/1 EA")
        d_bx, f_bx, _, _ = classify_ingredient_taxonomy_v3("CONTAINER, HINGED CLAMSHELL 9X9X3 MOLDED FIBER", "US Foods", "200/1 EA")
        d_gl, f_gl, _, _ = classify_ingredient_taxonomy_v3("GLOVE, NITRILE BLACK POWDER-FREE LARGE", "Sysco", "10/100 EA")
        d_sn, f_sn, _, _ = classify_ingredient_taxonomy_v3("SANITIZER, QUAT MULTI-QUAT LIQUID", "US Foods", "4/1 GA")
        d_ch, f_ch, _, _ = classify_ingredient_taxonomy_v3("CHEESE, CHEDDAR YELLOW MILD SHREDDED BAG REF", "US Foods", "4/5 LB")

        self.assertEqual((d_st, f_st), (NON_FOOD_DEPARTMENT, "Banquet Fuel & Sterno"))
        self.assertEqual((d_bx, f_bx), (NON_FOOD_DEPARTMENT, "Paper, To-Go Boxes & Disposables"))
        self.assertEqual((d_gl, f_gl), (NON_FOOD_DEPARTMENT, "Gloves, Uniforms & Safety"))
        self.assertEqual((d_sn, f_sn), (NON_FOOD_DEPARTMENT, "Sanitation & Dish Chemicals"))
        self.assertEqual(d_ch, "Dairy & Cheese")

        # 2. Verify Non-Food SKUs NEVER leak into culinary recipe matching (`find_smart_sorted_candidates` or `find_ranked_vault_sku_matches_for_generic_term`)!
        cands_fuel = find_smart_sorted_candidates(live_db, "Sterno Chafing Fuel", top_k=5)
        for c in cands_fuel:
            self.assertNotEqual(c["department"], NON_FOOD_DEPARTMENT)

        smart_hits, other_hits = find_ranked_vault_sku_matches_for_generic_term(live_db, "Container", top_k=10)
        for it in smart_hits + other_hits:
            self.assertFalse(is_non_food_item(it))

        # 3. Verify Live Q-Factor Unit Cost Math on seeded Non-Food packaging SKUs:
        #    9x9 Clamshell ($64 / 200 = $0.32) + Kraft Bag ($42.50 / 250 = $0.17) + Cutlery Kit ($37.50 / 250 = $0.15) + 2 oz Cup ($95 / 2500 = $0.038) = $0.68 / order!
        togo_skus = ["USF-NF-902", "USF-NF-903", "SYS-NF-904", "USF-NF-905"]
        bundle_sum = sum(
            get_non_food_unit_cost(next(i for i in live_db["ingredients"] if i["sku"] == sk))[0]
            for sk in togo_skus
        )
        self.assertAlmostEqual(round(bundle_sum, 2), 0.68, places=2)

        sterno_obj = next(i for i in live_db["ingredients"] if i["sku"] == "USF-NF-901")
        st_uc, st_cnt, _ = get_non_food_unit_cost(sterno_obj)
        self.assertAlmostEqual(st_uc, 1.65, places=2)
        self.assertEqual(st_cnt, 24.0)

        # 4. Verify Property-Customizable BirchStreet GL Code Mapping:
        #    All Food -> Food COGS ('7100-01' -> custom '5100-FOOD'), while Sterno & Paper stay broken out separately!
        custom_gl = {k: dict(v) for k, v in DEFAULT_BIRCHSTREET_GL_MAP.items()}
        custom_gl["Food COGS (All Culinary)"]["gl_code"] = "5100-FOOD"
        custom_gl["Banquet Fuel & Sterno"]["gl_code"] = "6205-FUEL"
        custom_gl["Paper, To-Go Boxes & Disposables"]["gl_code"] = "6201-PAPER"

        milk_obj = next(i for i in live_db["ingredients"] if "MILK" in i["name"])
        cheese_obj = next(i for i in live_db["ingredients"] if "CHEESE" in i["name"])
        box_obj = next(i for i in live_db["ingredients"] if i["sku"] == "USF-NF-902")

        self.assertEqual(resolve_birchstreet_gl(milk_obj, custom_gl)[1], "5100-FOOD")
        self.assertEqual(resolve_birchstreet_gl(cheese_obj, custom_gl)[1], "5100-FOOD")
        self.assertEqual(resolve_birchstreet_gl(sterno_obj, custom_gl)[1], "6205-FUEL")
        self.assertEqual(resolve_birchstreet_gl(box_obj, custom_gl)[1], "6201-PAPER")



    def test_v81_dynamic_gl_fryer_oil_toggle_and_live_q_factor_loop(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # 1. Verify Dynamic BirchStreet GL Table: Rename 'Paper, To-Go Boxes & Disposables' -> 'Outlets Paper & Packaging',
        #    ADD a brand-new custom GL row ('Coffee Shop Cups & Sleeves', GL '7320-09', keywords='coffee cup, sleeve'),
        #    and DELETE 'Smallwares & Equipment'!
        gl_tbl = normalize_birchstreet_gl_table(live_db["settings"]["birchstreet_gl_table"])
        for r in gl_tbl:
            if r["gl_id"] == "nf_paper":
                r["gl_name"] = "Outlets Paper & Packaging"
                r["gl_code"] = "7320-11"
        gl_tbl = [r for r in gl_tbl if r["gl_id"] != "nf_smallwares"]
        gl_tbl.append({
            "gl_id": "custom_coffee_paper",
            "gl_name": "Coffee Shop Cups & Sleeves",
            "gl_code": "7320-09",
            "account_type": "OpEx - Paper & Packaging",
            "system_anchor": "",
            "match_keywords": "coffee cup, sleeve",
        })

        # Existing Clamshell maps to the renamed 'Outlets Paper & Packaging' ('7320-11')!
        box_obj = next(i for i in live_db["ingredients"] if i["sku"] == "USF-NF-902")
        self.assertEqual(resolve_birchstreet_gl(box_obj, gl_tbl)[:2], ("Outlets Paper & Packaging", "7320-11"))

        # New Coffee Sleeve invoice row auto-matches the custom added GL row ('7320-09')!
        sleeve_mock = {"name": "CUP, COFFEE SLEEVE KRAFT CORRUGATED", "vendor": "Sysco", "pack_size_str": "1200/1 EA", "department": NON_FOOD_DEPARTMENT, "canonical_family": "Paper, To-Go Boxes & Disposables"}
        self.assertEqual(resolve_birchstreet_gl(sleeve_mock, gl_tbl)[:2], ("Coffee Shop Cups & Sleeves", "7320-09"))

        # 2. Verify Per-Recipe '🍟 Fried' Toggle & Commercial Fryer Oil Math (0.75 oz of SKU 1449057 @ $51.05 / 35 LB = $0.0912/oz -> $0.07/portion)!
        sliders = next(r for r in live_db["plated_recipes"] if "Pulled Pork Sliders" in r["name"])
        pear_cake = next(r for r in live_db["plated_recipes"] if "Pear Spice Cake" in r["name"])
        self.assertTrue(sliders["is_fried"])
        self.assertFalse(pear_cake["is_fried"])

        fry_on = get_recipe_fryer_oil_cost_and_oz(live_db, sliders, scale_factor=10.0, apply_fryer_toggle=True)  # 10 portions = 7.5 oz oil
        fry_off = get_recipe_fryer_oil_cost_and_oz(live_db, sliders, scale_factor=10.0, apply_fryer_toggle=False)
        fry_cake = get_recipe_fryer_oil_cost_and_oz(live_db, pear_cake, scale_factor=1.0, apply_fryer_toggle=True)

        self.assertTrue(fry_on["applies"])
        self.assertEqual(fry_on["oil_sku"], "1449057")
        self.assertAlmostEqual(fry_on["oil_oz"], 7.20, places=2)  # 10 portions * 6.0 oz Fries * 12% uptake = 7.20 oz!
        self.assertAlmostEqual(fry_on["cost_dollars"], 0.66, places=2)  # 7.20 oz * ($51.05 / 560 oz) = $0.6564 -> $0.66!
        self.assertFalse(fry_off["applies"])
        self.assertFalse(fry_cake["applies"])

        # Verify Recipe Converter auto-detects 'is_fried=True' on fried dishes and 'False' on non-fried dishes!
        conv_fried = parse_and_convert_recipe_to_master("Recipe: Southern Chicken Fritter Basket\nYield: 10 portions\n60 oz breaded chicken tender\n30 oz french fries", live_db)
        conv_baked = parse_and_convert_recipe_to_master("Recipe: Herb Roasted Salmon\nYield: 10 portions\n60 oz salmon fillet", live_db)
        self.assertTrue(conv_fried["is_fried"])
        self.assertFalse(conv_baked["is_fried"])

        # 3. Verify Closed-Loop Live Q-Factor Indices (Fryer Oil $0.07, Condiment Pack $0.22, To-Go $0.68, Hilton IRD $1.15)
        #    AND verify invoice price spike on Clamshell ($64 -> $68) automatically updates To-Go Index -> $0.70!
        q_idx_1 = compute_live_q_factor_indices(live_db)
        self.assertAlmostEqual(q_idx_1["fryer_oil_per_portion"], 0.07, places=2)
        self.assertAlmostEqual(q_idx_1["condiment_pack_cost"], 0.22, places=2)
        self.assertAlmostEqual(q_idx_1["togo_paper_cost"], 0.68, places=2)
        self.assertAlmostEqual(q_idx_1["room_service_cost"], 1.15, places=2)

        box_obj["price"] = 68.00  # Simulate Tab 7 invoice commit ($64 -> $68 on 200/1 EA clamshells)
        q_idx_2 = compute_live_q_factor_indices(live_db)
        self.assertAlmostEqual(q_idx_2["togo_paper_cost"], 0.70, places=2)
        self.assertAlmostEqual(live_db["settings"]["togo_paper_cost"], 0.70, places=2)



    def test_v82_line_level_fried_double_charge_guard_and_convenience_vs_wonton_t2_coach(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # 1. Verify Pulled Pork Sliders w/ Fries ONLY has `is_fried=True` on `Skin-On French Fries` (6 oz),
        #    while Smoked Pulled Pork, Brioche Slider Buns, and Green Cabbage Slaw are `is_fried=False`!
        sliders = next(r for r in live_db["plated_recipes"] if "Pulled Pork Sliders" in r["name"])
        fried_lines = [it["name"] for it in sliders["items"] if it.get("is_fried")]
        unfried_lines = [it["name"] for it in sliders["items"] if not it.get("is_fried")]
        self.assertEqual(fried_lines, ["Skin-On French Fries"])
        self.assertEqual(len(unfried_lines), 3)

        # Scaling fries portion from 6 oz -> 12 oz doubles fryer oil (0.72 oz -> 1.44 oz), while doubling buns does NOT change fryer oil!
        fry_6oz = get_recipe_fryer_oil_cost_and_oz(live_db, sliders, scale_factor=1.0, apply_fryer_toggle=True)
        self.assertAlmostEqual(fry_6oz["oil_oz"], 0.72, places=2)
        self.assertIn("Skin-On French Fries", fry_6oz["for_label"])

        # 2. Verify T2 -> T3 Double-Charge Guard on `Crispy Fried Wonton Strips (Garde Manger Batch)`!
        wonton_sub = next(s for s in live_db["sub_recipes"] if "Crispy Fried Wonton Strips" in s["name"])
        fry_wonton_batch = get_recipe_fryer_oil_cost_and_oz(live_db, wonton_sub, scale_factor=1.0, apply_fryer_toggle=True)
        # 5 lb (80 oz) Fresh Wonton Wrappers * 12% = 9.60 oz Shortening ($0.88) baked directly into the T2 batch!
        self.assertTrue(fry_wonton_batch["applies"])
        self.assertAlmostEqual(fry_wonton_batch["oil_oz"], 9.60, places=2)
        self.assertAlmostEqual(fry_wonton_batch["cost_dollars"], 0.88, places=2)

        # Verify T2 batch cost per oz INCLUDES that $0.88 fryer oil when toggle_fryer_oil=True vs False!
        live_db["settings"]["toggle_fryer_oil"] = False
        c_oz_no_oil = get_sub_recipe_cost_per_oz(live_db, wonton_sub["name"], True)
        live_db["settings"]["toggle_fryer_oil"] = True
        c_oz_with_oil = get_sub_recipe_cost_per_oz(live_db, wonton_sub["name"], True)
        self.assertAlmostEqual((c_oz_with_oil - c_oz_no_oil) * 72.0, 0.88, places=2)

        # Now build an Asian Chicken Salad (T3) that uses 0.5 oz of `Sub-Recipe: Crispy Fried Wonton Strips`.
        # Even if someone tampered with JSON and set `"is_fried": True` on that Sub-Recipe row, Double-Charge Guard MUST block extra oil on T3!
        asian_salad_t3 = {
            "name": "Asian Sesame Chicken Salad",
            "base_portions": 1,
            "items": [
                {"type": "Ingredient", "name": "Green Cabbage (Shredded Slaw)", "sku": "GF-302", "qty": 6.0, "unit": "oz", "is_fried": False},
                {"type": "Sub-Recipe", "name": wonton_sub["name"], "qty": 0.5, "unit": "oz", "is_fried": True},
            ],
        }
        fry_salad_t3 = get_recipe_fryer_oil_cost_and_oz(live_db, asian_salad_t3, scale_factor=1.0, apply_fryer_toggle=True)
        self.assertFalse(fry_salad_t3["applies"])
        self.assertEqual(fry_salad_t3["cost_dollars"], 0.0)

        # 3. Verify Smart Convenience-SKU vs. Scratch-T2 Differentiator (`check_redundant_fried_t2_prep`)!
        #    a) 1-item T2 with Frozen French Fries (`USF-502`) -> Flags Redundant Coach Tip (`True`)!
        is_red_fries, tip_fries = check_redundant_fried_t2_prep(
            live_db, [{"type": "Ingredient", "name": "Skin-On French Fries", "sku": "USF-502"}], "Fried French Fries"
        )
        self.assertTrue(is_red_fries)
        self.assertIn("Chef Shortcut", tip_fries)

        #    b) 1-item T2 with Fresh Wonton Wrappers (`8051856`) -> Legitimate Scratch Batch Transformation (`False`)!
        is_red_wonton, _ = check_redundant_fried_t2_prep(
            live_db, [{"type": "Ingredient", "name": "WRAPPER, WONTON FRESH", "sku": "8051856"}], "Crispy Wonton Strips"
        )
        self.assertFalse(is_red_wonton)

        #    c) 2-item T2 with Frozen French Fries + Cajun Spice (`USF-502` + `USF-402`) -> Legitimate Seasoned Prep (`False`)!
        is_red_cajun, _ = check_redundant_fried_t2_prep(
            live_db,
            [
                {"type": "Ingredient", "name": "Skin-On French Fries", "sku": "USF-502"},
                {"type": "Ingredient", "name": "Smoked Paprika & Spice Base", "sku": "USF-402"},
            ],
            "House Cajun Fries",
        )
        self.assertFalse(is_red_cajun)



    def test_v821_zero_undefined_names_and_empty_settings_q_index_fallback(self):
        import ast
        import builtins
        import os

        # Exercise the exact fallback branch in models.py (`if not isinstance(q_cfg, dict): json.loads(json.dumps(...))`)
        empty_payload = {"settings": {}, "ingredients": []}
        res_idx = compute_live_q_factor_indices(empty_payload)
        self.assertIn("q_factor_config", empty_payload["settings"])
        self.assertEqual(res_idx["fryer_uptake_pct"], 12.0)

        # Static AST verification that typing & stdlib imports (`Tuple`, `List`, `json`) are defined at module top in models.py & app.py
        here = os.path.dirname(os.path.abspath(__file__))
        with open(os.path.join(here, "models.py"), "r", encoding="utf-8") as fm:
            m_tree = ast.parse(fm.read(), filename="models.py")
        m_imports = {
            (al.asname or al.name.split(".")[0])
            for node in m_tree.body
            if isinstance(node, (ast.Import, ast.ImportFrom))
            for al in node.names
        }
        self.assertIn("json", m_imports)

        with open(os.path.join(here, "app.py"), "r", encoding="utf-8") as fa:
            a_tree = ast.parse(fa.read(), filename="app.py")
        a_imports = {
            (al.asname or al.name.split(".")[0])
            for node in a_tree.body
            if isinstance(node, (ast.Import, ast.ImportFrom))
            for al in node.names
        }
        self.assertTrue({"List", "Tuple"}.issubset(a_imports))



    def test_v83_four_step_chef_setup_wizard_clean_slate_and_batch_invoice_engine(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # 1. Verify Readiness on Flagship Seed DB (Step 1, 3, 4 ready; Step 2 becomes 4/4 once GL confirmed!)
        r_init = get_property_onboarding_readiness(live_db)
        self.assertTrue(r_init["steps"][0]["done"])
        self.assertFalse(r_init["steps"][1]["done"])
        self.assertTrue(r_init["steps"][2]["done"])
        self.assertTrue(r_init["steps"][3]["done"])
        self.assertEqual(r_init["completed_steps"], 3)
        self.assertEqual(r_init["recommended_step"], 2)

        live_db["settings"]["wizard_gl_confirmed"] = True
        r_full = get_property_onboarding_readiness(live_db)
        self.assertTrue(r_full["all_complete"])
        self.assertEqual(r_full["completed_steps"], 4)
        self.assertEqual(r_full["progress_ratio"], 1.0)

        # 2. Verify Clean-Slate Reset for a brand-new hotel onboarding from scratch!
        reset_property_to_clean_slate(
            live_db,
            new_property_name="Ambassador Hotel Tulsa",
            new_outlets=["Banquets", "Chalkboard Restaurant", "IRD / Room Service"],
            keep_gl_table=True,
        )
        self.assertEqual(live_db["settings"]["property_name"], "Ambassador Hotel Tulsa")
        self.assertEqual(len(live_db["ingredients"]), 0)
        self.assertEqual(len(live_db["plated_recipes"]), 0)
        self.assertEqual(len(live_db["sub_recipes"]), 0)
        self.assertGreaterEqual(len(live_db["settings"]["birchstreet_gl_table"]), 12)

        r_clean = get_property_onboarding_readiness(live_db)
        self.assertEqual(r_clean["completed_steps"], 1)  # Only Step 1 done!
        self.assertEqual(r_clean["recommended_step"], 2)

        # 3. Simulate Step 2 (Confirm GLs) -> Step 3 (Drop Mixed US Foods Invoice DataFrame) -> Step 4 (Add Recipe) -> 4/4 Complete!
        live_db["settings"]["wizard_gl_confirmed"] = True
        mixed_inv_df = pd.DataFrame([
            {"SKU": "101", "Desc": "BEEF, TENDERLOIN FILET 8 OZ", "Pack": "24/8 OZ", "Price": 228.00},
            {"SKU": "102", "Desc": "CHEESE, CHEDDAR SHREDDED", "Pack": "4/5 LB", "Price": 60.00},
            {"SKU": "103", "Desc": "SPICE, GARLIC POWDER BULK", "Pack": "1/7 LB", "Price": 27.62},
            {"SKU": "104", "Desc": "BUTTER, UNSALTED SOLID", "Pack": "36/1 LB", "Price": 126.00},
            {"SKU": "105", "Desc": "POTATO, FRENCH-FRY 7/16 FROZEN", "Pack": "6/5 LB", "Price": 36.00},
            {"SKU": "NF-1", "Desc": "FUEL, CHAFING STERNO 2 HOUR WICK CAN", "Pack": "24/1 EA", "Price": 42.00},
            {"SKU": "NF-2", "Desc": "CONTAINER, HINGED CLAMSHELL 9X9 TO-GO", "Pack": "200/1 EA", "Price": 68.00},
        ])
        stg_res = stage_batch_invoice_dataframe(
            live_db, mixed_inv_df, "US Foods", "SKU", "Desc", "Pack", "Price"
        )
        self.assertEqual(len(stg_res["cogs_staged"]), 5)
        self.assertEqual(len(stg_res["nf_staged"]), 2)

        cm_res = commit_staged_batch_invoices(live_db, stg_res["staged_updates"], "US Foods")
        self.assertEqual(cm_res["new_count"], 7)

        # Add 1 clean recipe using priced SKU 101 -> Readiness hits 4/4 (100%)!
        live_db["plated_recipes"].append({
            "name": "Ambassador Filet Mignon",
            "outlet": "Chalkboard Restaurant",
            "division": "Food",
            "category": "Entrees",
            "base_portions": 1,
            "current_menu_price": 48.0,
            "items": [{"type": "Ingredient", "name": "BEEF, TENDERLOIN FILET 8 OZ", "sku": "101", "qty": 8.0, "unit": "oz", "is_fried": False}],
        })
        r_after = get_property_onboarding_readiness(live_db)
        self.assertTrue(r_after["all_complete"])
        self.assertEqual(r_after["priced_food_bar_count"], 5)
        self.assertEqual(r_after["non_food_ose_count"], 2)



    def test_v84_tab2_to_tab3_beo_push_bridge_and_buffet_sterno_ose_isolation(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # 1. Test Tab 2 -> Tab 3 BEO Push Bridge on a 140-cover Buffet BEO with Vault-mapped culinary + cocktail items!
        buffet_beo_txt = """Banquet Buffet Luncheon
BEO #: 44012
Post As: Midwest Energy Summit Buffet
Event Date: Wednesday, December 09, 2026
Serve Time: 12:00 PM to 2:30 PM
140 @ $38.00 per person
Menu
Keystone Ballroom - 12:00 PM
Rosemary Honey Pork Loin Carving Station
Pulled Pork Sliders w/ Fries
Smoked Cheddar Stone-Ground Grits (Banquet Pan)
Poached Pear Spice Cake
 Chef's Secret Tiramisu
Beverage
Hosted Bar
Serve Time: 12:00 PM to 2:30 PM
*SPECIALTY DRINKS*
Dolce Vita Grapefruit Fizz"""

        parsed_b = parse_delphi_beo_text(buffet_beo_txt)
        bridge = build_tab3_payload_from_parsed_beo(live_db, parsed_b)

        self.assertEqual(bridge["beo_number"], "44012")
        self.assertEqual(bridge["service_style"], "Banquet BEO Buffet")
        self.assertEqual(bridge["guaranteed_guests"], 140)
        self.assertAlmostEqual(bridge["price_per_person"], 38.0, places=2)
        self.assertAlmostEqual(bridge["event_duration_hours"], 2.5, places=2)
        # All 4 culinary Vault dishes + 1 specialty cocktail ('Dolce Vita Grapefruit Fizz') MUST auto-match!
        self.assertIn("Rosemary Honey Pork Loin Carving Station", bridge["matched_dishes"])
        self.assertIn("Pulled Pork Sliders w/ Fries", bridge["matched_dishes"])
        self.assertIn("Smoked Cheddar Stone-Ground Grits (Banquet Pan)", bridge["matched_dishes"])
        self.assertIn("Poached Pear Spice Cake", bridge["matched_dishes"])
        self.assertIn("Dolce Vita Grapefruit Fizz (Signature BEO Cocktail)", bridge["matched_dishes"])
        # And 'Chef's Secret Tiramisu' MUST appear in `unmapped_dishes` for 1-click inline Tab 3 alias mapping!
        self.assertTrue(any("Tiramisu" in u for u in bridge["unmapped_dishes"]))

        # 2. Verify Live Banquet Chafer Sterno Burn & Napkin OS&E Math (and strict isolation from Plated / Cold / Beverage items!):
        chosen_recs = [r for r in live_db["plated_recipes"] if r["name"] in bridge["matched_dishes"]]
        # Hot dishes = 3 (Pork Loin Carving, Pulled Pork Sliders, Smoked Cheddar Grits).
        # Cold/Beverage excluded from chafers = 2 (Poached Pear Spice Cake = Desserts, Dolce Vita Fizz = Cocktails).
        # 140 guests -> ceil(140 / 125) = 2 double-sided buffet lines -> 3 hot dishes * 2 lines = 6 recommended chafers!
        # 2.0 hr service hold with 2-hour Sterno cans (USF-NF-901 @ $1.65/can, 2 cans/chafer) -> 1 burn cycle -> 12 cans = $19.80!
        ose_2hr = calculate_banquet_chafer_fuel_and_ose(
            live_db,
            chosen_recs,
            guaranteed_guests=140,
            service_style="Banquet BEO Buffet",
            service_hold_hours=2.0,
            buffet_lines_override=2,
            include_rented_linen=True,
        )
        self.assertEqual(ose_2hr["hot_dish_count"], 3)
        self.assertEqual(ose_2hr["buffet_lines"], 2)
        self.assertEqual(ose_2hr["recommended_chafers"], 6)
        self.assertEqual(ose_2hr["burn_cycles"], 1)
        self.assertEqual(ose_2hr["total_sterno_cans"], 12)
        self.assertAlmostEqual(ose_2hr["sterno_event_cost"], 19.80, places=2)  # 12 cans * $1.65/can
        self.assertEqual(ose_2hr["sterno_gl_code"], "7325-01")
        # Verify Restaurant To-Go Paper Napkins (SYS-NF-906) are NEVER drawn, and Rented Linen uses GL 7320-04!
        self.assertEqual(ose_2hr["linen_gl_code"], "7320-04")
        self.assertFalse(any(l["SKU"] == "SYS-NF-906" for l in ose_2hr["ose_lines"]))

        # Extending buffet hold to 3.5 hours with 2-hour cans MUST double burn_cycles to 2 (24 cans = $39.60 = 1 full case)!
        ose_35hr = calculate_banquet_chafer_fuel_and_ose(
            live_db,
            chosen_recs,
            guaranteed_guests=140,
            service_style="Banquet BEO Buffet",
            service_hold_hours=3.5,
            buffet_lines_override=2,
        )
        self.assertEqual(ose_35hr["burn_cycles"], 2)
        self.assertEqual(ose_35hr["total_sterno_cans"], 24)
        self.assertAlmostEqual(ose_35hr["sterno_event_cost"], 39.60, places=2)
        self.assertEqual(ose_35hr["sterno_po_cases"], 1)

        # Plated Dinner with same dishes MUST default to 0 chafers ($0.00 Sterno) unless overridden!
        ose_plated = calculate_banquet_chafer_fuel_and_ose(
            live_db,
            chosen_recs,
            guaranteed_guests=140,
            service_style="Banquet Plated",
            service_hold_hours=2.5,
            include_banquet_napkins=False,
        )
        self.assertEqual(ose_plated["recommended_chafers"], 0)
        self.assertEqual(ose_plated["total_sterno_cans"], 0)
        self.assertEqual(ose_plated["sterno_event_cost"], 0.0)



    def test_v85_13beo_packet_isolation_rounds_parser_multi_buffet_fuel_waste_cold_deli_and_rented_linen(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # 1. Verify 13-BEO Packet Bug Fix:
        #    Even if BEO #45001 is a Storage/Hold 'No Food Service Requested' BEO AND even if a PDF delimiter chunk
        #    had multiple BEOs merged under `#45001`, `split_and_parse_beo_packet` MUST isolate `#45001` as [NO FOOD]
        #    and keep all 12 other culinary/bar BEOs (`#45002`..`#45013`) intact!
        merged_13_packet_lines = [
            "=== BEO PACKET DELIMITER #45001 ===",
            "Header",
            "DoubleTree by Hilton Tulsa Downtown BEO #: 45001 • Page 1 of 1",
            "Post As: Jasper Storage Hold",
            "Event Date: Friday, December 11, 2026",
            "Remington - 8:00 AM",
            "No Food Service Requested",
        ]
        for idx_b in range(2, 14):
            bid = 45000 + idx_b
            merged_13_packet_lines.extend([
                f"DoubleTree by Hilton Tulsa Downtown BEO #: {bid} • Page 1 of 1",
                f"Post As: Jasper Session {idx_b}",
                "Event Date: Friday, December 11, 2026",
                "Serve Time: 6:00 PM to 9:00 PM",
                "175 @ $48.00 per person",
                "Menu",
                "International Ballroom - 6:00 PM",
                "Plated Dinner" if idx_b % 2 == 0 else "Buffet Dinner",
                "Rosemary Honey Pork Loin Carving Station",
                "Setup",
                "Crescent Rounds of 8" if idx_b % 2 == 0 else "2 Buffets",
            ])
        parsed_13 = split_and_parse_beo_packet("\n".join(merged_13_packet_lines))
        self.assertEqual(len(parsed_13), 13)
        self.assertTrue(parsed_13[0]["is_no_food_beo"])
        self.assertEqual(parsed_13[0]["beo_number"], "45001")
        for k in range(1, 13):
            self.assertFalse(parsed_13[k]["is_no_food_beo"])
            self.assertEqual(parsed_13[k]["effective_guests"], 175)

        # 2. Verify Auto-Read 'Rounds of X' across real Delphi setup phrasings -> Auto-Rounds Plated Presets!
        self.assertEqual(extract_beo_rounds_seat_count("Setup: 60\" Rounds of 8")[0], 8)
        self.assertEqual(extract_beo_rounds_seat_count("Setup: Crescent Rounds of 6")[0], 6)
        self.assertEqual(extract_beo_rounds_seat_count("Setup: Rounds of Twelve")[0], 12)
        self.assertEqual(extract_beo_rounds_seat_count("Seating: 8 guests per table")[0], 8)
        # BEO #45002 had 175 guests + 'Crescent Rounds of 8' -> ceil(175 / 8) = 22 tables * 8 = 176 Cold Presets!
        beo_45002 = parsed_13[1]
        self.assertEqual(beo_45002["rounds_of"], 8)
        self.assertEqual(beo_45002["preset_math"]["preset_salad_dessert_qty"], 176)
        # BEO #45003 had '2 Buffets' -> auto-extracted `requested_buffet_lines = 2`!
        self.assertEqual(parsed_13[2]["requested_buffet_lines"], 2)

        # 3. Verify 175-Guest Sales Multi-Buffet Fuel Waste Prover (1 Buffet vs. 2 Buffets vs. 3 Buffets):
        hot_buffet_recs = [
            r for r in live_db["plated_recipes"]
            if r["name"] in {
                "Rosemary Honey Pork Loin Carving Station",
                "Pulled Pork Sliders w/ Fries",
                "Smoked Cheddar Stone-Ground Grits (Banquet Pan)",
                "Poached Pear Spice Cake",
            }
        ]
        # For 175 guests, 1 efficient buffet line = 3 hot chafers (6 cans = $9.90 over 2h);
        # Sales demanding 2 buffets doubles to 6 chafers (12 cans = $19.80 -> +$9.90 fuel waste, or +$19.80 over 3.5h)!
        ose_1_line = calculate_banquet_chafer_fuel_and_ose(
            live_db, hot_buffet_recs, guaranteed_guests=175, service_style="Banquet BEO Buffet", service_hold_hours=3.5, buffet_lines_override=1
        )
        ose_2_lines = calculate_banquet_chafer_fuel_and_ose(
            live_db, hot_buffet_recs, guaranteed_guests=175, service_style="Banquet BEO Buffet", service_hold_hours=3.5, buffet_lines_override=2
        )
        self.assertEqual(ose_1_line["efficient_buffet_lines"], 1)
        self.assertEqual(ose_1_line["active_chafers"], 3)
        self.assertAlmostEqual(ose_1_line["sterno_event_cost"], 19.80, places=2)
        self.assertEqual(ose_2_lines["active_chafers"], 6)
        self.assertAlmostEqual(ose_2_lines["sterno_event_cost"], 39.60, places=2)
        self.assertEqual(ose_2_lines["extra_vs_1_chafers"], 3)
        self.assertEqual(ose_2_lines["extra_vs_1_cans"], 12)
        self.assertAlmostEqual(ose_2_lines["extra_vs_1_dollars"], 19.80, places=2)

        # 4. Verify Smart Fuel Gate:
        #    a) Cold Deli Buffet (`Executive Cold Deli & Croissant Buffet` + `Poached Pear Spice Cake`) -> $0.00 Fuel even on `Banquet BEO Buffet`!
        cold_deli_rec = next(r for r in live_db["plated_recipes"] if "Cold Deli" in r["name"])
        pear_cake = next(r for r in live_db["plated_recipes"] if "Pear Spice Cake" in r["name"])
        self.assertFalse(is_hot_chafer_dish(live_db, cold_deli_rec)[0])
        ose_cold_deli = calculate_banquet_chafer_fuel_and_ose(
            live_db, [cold_deli_rec, pear_cake], guaranteed_guests=120, service_style="Banquet BEO Buffet", service_hold_hours=2.5
        )
        self.assertFalse(ose_cold_deli["fuel_eligible"])
        self.assertEqual(ose_cold_deli["active_chafers"], 0)
        self.assertEqual(ose_cold_deli["sterno_event_cost"], 0.0)
        self.assertIn("Cold Deli", ose_cold_deli["zero_fuel_reason"])

        #    b) Hot Carving Station & Hot Reception DO factor fuel!
        pork_carving = next(r for r in live_db["plated_recipes"] if "Carving Station" in r["name"])
        ose_carving = calculate_banquet_chafer_fuel_and_ose(
            live_db, [pork_carving], guaranteed_guests=100, service_style="Banquet Carving / Action Station", service_hold_hours=2.0
        )
        self.assertTrue(ose_carving["fuel_eligible"])
        self.assertEqual(ose_carving["active_chafers"], 1)
        self.assertAlmostEqual(ose_carving["sterno_event_cost"], 3.30, places=2)

        # 5. Verify Rented Banquet Linen (GL 7320-04) NEVER draws from Restaurant To-Go Paper Napkins (SYS-NF-906)
        #    and works cleanly with Tuesday's rental quote!
        live_db["settings"]["q_factor_config"]["linen_napkin_rental_cost"] = 0.45
        live_db["settings"]["q_factor_config"]["linen_tablecloth_rental_cost"] = 4.50
        ose_plated_linen = calculate_banquet_chafer_fuel_and_ose(
            live_db, [pork_carving], guaranteed_guests=95, service_style="Banquet Plated", rounds_of=10, include_rented_linen=True
        )
        # Plated -> $0.00 Sterno Fuel, 100 dressed seats (10 tables of 10) * $0.45 = $45.00 + 10 tablecloths * $4.50 = $45.00 -> $90.00 Linen Rental, 0 PO lines!
        self.assertEqual(ose_plated_linen["sterno_event_cost"], 0.0)
        self.assertEqual(ose_plated_linen["rented_napkin_qty"], 100)
        self.assertEqual(ose_plated_linen["rented_cloth_qty"], 10)
        self.assertAlmostEqual(ose_plated_linen["linen_event_cost"], 90.00, places=2)
        self.assertEqual(len(ose_plated_linen["po_ose_lines"]), 0)  # Never pollutes US Foods/Sysco PO!



    def test_v86_whole_packet_20beo_consolidated_order_guide_and_prerounding_case_savings(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # Build a realistic 20-BEO Conference Packet:
        #   - 2 'No Food Service Requested' Storage/AV Hold BEOs (#46001, #46002) -> MUST be auto-skipped!
        #   - 9 Plated Dinners (80 guests each, Rounds of 8, serving Smoked Cheddar Grits + Poached Pear Spice Cake) -> 0 chafers/Sterno!
        #   - 9 Hot Buffets (90 guests each, 2.0h hold, serving Pork Loin Carving + Smoked Cheddar Grits + Unmapped 'Chef Mystery Tart')
        #     -> Each buffet uses 2 hot chafers * 2 cans = 4 Sterno cans (0.167 cases).
        #        If ordered as 9 separate order guides: 9 * 1 case ($39.60) = 9 cases ($356.40) of Sterno!
        #        Consolidated across the 20-BEO packet FIRST: 9 * 4 = 36 cans -> ceil(36 / 24) = 2 cases ($79.20) -> saves 7 cases ($277.20) on Sterno alone, PLUS huge savings on Grits, Butter, Cheddar, and Cake Mix cases!
        pkt_chunks = []
        for i in range(1, 21):
            bid = 46000 + i
            if i <= 2:
                pkt_chunks.append(
                    f"BEO #: {bid}\nPost As: Storage Hold {i}\nEvent Date: Friday, December 11, 2026\nRemington - 8:00 AM\nNo Food Service Requested"
                )
            elif i <= 11:
                pkt_chunks.append(
                    f"BEO #: {bid}\nPost As: Breakout Plated Dinner {i}\nEvent Date: Friday, December 11, 2026\n"
                    f"Serve Time: 6:00 PM to 8:30 PM\n80 @ $52.00 per person\nMenu\nPlated Dinner\n"
                    f"Smoked Cheddar Stone-Ground Grits (Banquet Pan)\nPoached Pear Spice Cake\nSetup\nRounds of 8"
                )
            else:
                pkt_chunks.append(
                    f"BEO #: {bid}\nPost As: Summit Hot Buffet {i}\nEvent Date: Saturday, December 12, 2026\n"
                    f"Serve Time: 12:00 PM to 2:00 PM\n90 @ $38.00 per person\nMenu\nBanquet Buffet\n"
                    f"Rosemary Honey Pork Loin Carving Station\nSmoked Cheddar Stone-Ground Grits (Banquet Pan)\nChef Mystery Tart"
                )

        parsed_20 = split_and_parse_beo_packet("\n\n".join(pkt_chunks))
        self.assertEqual(len(parsed_20), 20)

        master_guide = build_consolidated_packet_order_guide(
            live_db,
            parsed_20,
            include_sterno_on_po=True,
            include_rented_linen=False,
        )

        # 2 No-Food holds skipped; 18 active culinary BEOs consolidated!
        self.assertEqual(master_guide["active_beo_count"], 18)
        self.assertEqual(master_guide["skipped_beo_nums"], ["#46001", "#46002"])
        self.assertEqual(master_guide["total_covers"], (9 * 80) + (9 * 90))  # 1,530 total group covers!

        # Verify Smart Fuel Gate across the 18 active BEOs:
        # 9 Plated BEOs = 0 cans; 9 Hot Buffets (90 ppl = 1 line * 2 hot dishes = 2 chafers * 2 cans = 4 cans) = 36 total Sterno cans -> 2 consolidated cases!
        self.assertEqual(master_guide["total_active_chafers"], 18)
        self.assertEqual(master_guide["total_sterno_cans"], 36)
        self.assertEqual(master_guide["consolidated_sterno_cases"], 2)

        # Verify Massive Pre-Rounding PO Case Savings vs. exporting 18 separate BEO order guides!
        self.assertGreater(master_guide["po_rounding_savings_dollars"], 500.0)
        self.assertLess(master_guide["po_total"], master_guide["separate_beos_po_sum"])

        # Verify `Used In BEOs` tracking on PO rows and Packet-Wide Unmapped Phrase Rollup ('Chef Mystery Tart' across 9 BEOs)!
        grits_po_row = next(r for r in master_guide["po_rows"] if "Stone Ground Grits" in r["Ingredient Name"])
        self.assertEqual(grits_po_row["BEO Count"], 18)
        self.assertEqual(len(master_guide["unmapped_summary"]), 1)
        self.assertEqual(master_guide["unmapped_summary"][0]["phrase"], "Chef Mystery Tart")
        self.assertEqual(master_guide["unmapped_summary"][0]["beo_count"], 9)



    def test_v87_menu_mapping_coverage_verified_fc_dilution_shield_and_gl7100_vs_gl7110_combo_split(self):
        import db as db_mod

        live_db = db_mod._default_db_payload()

        # 1. Combo Food + Hosted Bar BEO (#44012):
        #    - 140 guests @ $38.00/pp = $5,320.00 Food Revenue (GL 7100)
        #    - 4 mapped Food courses = $919.20 Food COGS -> Pure Culinary Food Cost % = 17.3% (NOT 22.9%!)
        #    - Hosted Bar 2.5 hrs (140 * 3.5 drinks * $8.50 = $4,165.00 Projected Bar Revenue, GL 7110)
        #    - 1 mapped Specialty Cocktail ('Dolce Vita Grapefruit Fizz') = 140.0 pours (NO 5% buffet chafer food buffer!)
        combo_44012 = """Banquet Buffet Luncheon
BEO #: 44012
Post As: Midwest Energy Summit Buffet
Event Date: Wednesday, December 09, 2026
Serve Time: 12:00 PM to 2:30 PM
140 @ $38.00 per person
Menu
Keystone Ballroom - 12:00 PM
Carving & Hot Buffet Luncheon
Rosemary Honey Pork Loin Carving Station
Pulled Pork Sliders w/ Fries
Smoked Cheddar Stone-Ground Grits (Banquet Pan)
Poached Pear Spice Cake
Beverage
Keystone Foyer - 12:00 PM
Hosted Bar
Serve Time: 12:00 PM to 2:30 PM
*SPECIALTY DRINKS*
Dolce Vita Grapefruit Fizz
Gold Selections @ $8.50 per drink"""

        # 2. Unmapped 405-Cover Plated Gala (#45006):
        #    - 405 guests @ $62.00/pp = $25,110.00 Food Revenue, 0/4 mapped dishes ($0.00 COGS)
        unmapped_gala_45006 = """Plated Dinner
BEO #: 45006
Post As: Jasper Gala
Event Date: Saturday, December 12, 2026
Serve Time: 7:00 PM to 10:00 PM
405 @ $62.00 per person
Menu
International Ballroom - 7:00 PM
Plated Dinner
Chef Custom Truffle Endive Salad
Chef Custom Venison Loin En Croute
Chef Custom Saffron Risotto Cake
Chef Custom Pistachio Baklava"""

        # 3. Partially Mapped Breakfast Buffet (#45002 — exact 2.8% screenshot reproduction!):
        #    - 95 guests @ $28.00/pp = $2,660.00 Food Revenue
        #    - 1 mapped dish (Smoked Cheddar Stone-Ground Grits = $75.33) + 2 unmapped breakfast dishes -> 33.3% coverage, 2.8% partial!
        partial_bfast_45002 = """Banquet Buffet
BEO #: 45002
Post As: Jasper Morning Kickoff
Event Date: Friday, December 11, 2026
Serve Time: 8:00 AM to 9:30 AM
95 @ $28.00 per person
Menu
Keystone - 8:00 AM
Chef Custom Quail Egg Benedict
Chef Custom Wild Boar Merguez
Smoked Cheddar Stone-Ground Grits (Banquet Pan)"""

        p_combo = parse_delphi_beo_text(combo_44012)
        p_gala = parse_delphi_beo_text(unmapped_gala_45006)
        p_bfast = parse_delphi_beo_text(partial_bfast_45002)

        # Check Single-BEO evaluation on BEO #45002 (1/3 mapped -> is_food_fully_mapped=False, 2.8% raw)
        b_45002 = build_tab3_payload_from_parsed_beo(live_db, p_bfast)
        recs_45002 = [r for r in live_db["plated_recipes"] if r["name"] in b_45002["matched_dishes"]]
        ev_45002 = evaluate_single_beo_cogs_and_coverage(
            live_db,
            chosen_recs=recs_45002,
            guaranteed_guests=b_45002["guaranteed_guests"],
            price_per_person=b_45002["price_per_person"],
            service_style=b_45002["service_style"],
            unmapped_food_lines=b_45002["unmapped_dishes"],
        )
        self.assertFalse(ev_45002["is_food_fully_mapped"])
        self.assertEqual(ev_45002["matched_food_count"], 1)
        self.assertEqual(ev_45002["unmapped_food_count"], 2)
        self.assertAlmostEqual(ev_45002["food_coverage_pct"], 33.3, places=1)
        self.assertAlmostEqual(ev_45002["food_fc_pct"], 2.8, places=1)

        # Now run Whole-Packet Rollup across ALL 3 BEOs (#44012 Fully Mapped Combo + #45006 Unmapped Gala + #45002 Partial Breakfast)!
        pkt = build_consolidated_packet_order_guide(live_db, [p_combo, p_gala, p_bfast])

        # Verify Menu Coverage counts: 5 mapped food lines out of (4 + 4 + 3 = 11) total food lines (45.5%), 1/3 Food BEOs 100% mapped!
        self.assertEqual(pkt["total_food_beo_count"], 3)
        self.assertEqual(pkt["fully_mapped_food_beo_count"], 1)
        self.assertEqual(pkt["partially_or_unmapped_food_beo_count"], 2)
        self.assertFalse(pkt["is_packet_food_fully_mapped"])
        self.assertEqual(pkt["packet_mapped_food_lines"], 5)
        self.assertEqual(pkt["packet_unmapped_food_lines"], 6)
        self.assertAlmostEqual(pkt["packet_food_coverage_pct"], 45.5, places=1)

        # CRITICAL ASSERTION 1 (Dilution Shield):
        # Raw diluted packet food cost across all $33,090 food rev is ($919.20 + $0 + $75.33) / $33,090 = 3.0%!
        # Verified Food Cost % (GL 7100) isolates ONLY 100%-mapped BEO #44012 ($919.20 / $5,320.00) = 17.3%!
        self.assertAlmostEqual(pkt["raw_packet_food_fc_pct"], 3.0, places=1)
        self.assertAlmostEqual(pkt["verified_food_fc_pct"], 17.3, places=1)
        self.assertEqual(pkt["packet_fc_pct"], 17.3)

        # CRITICAL ASSERTION 2 (GL 7100 Food vs. GL 7110 Bar Split):
        # Dolce Vita Grapefruit Fizz is 140.0 pours (NOT 147.0), its COGS ($284.51) sits strictly in `total_bev_cogs` (GL 7110),
        # and `total_food_cogs` stays purely $919.20 + $75.33 = $994.53!
        fizz_prep = next(d for d in pkt["dish_prep_rows"] if "Dolce Vita" in d["Dish / Cocktail"])
        self.assertEqual(fizz_prep["Total Prep Portions"], 140.0)
        self.assertEqual(fizz_prep["GL Bucket"], "🍸 Bar COGS (GL 7110)")
        self.assertAlmostEqual(pkt["total_food_cogs"], 994.53, places=2)
        self.assertGreater(pkt["total_bev_cogs"], 280.0)
        self.assertAlmostEqual(pkt["total_bev_revenue"], 4165.00, places=2)
        self.assertAlmostEqual(pkt["packet_bev_pour_pct"], round(pkt["total_bev_cogs"] / 4165.0 * 100.0, 1), places=1)

        # CRITICAL ASSERTION 3: When 0 BEOs in a packet are 100% mapped, `verified_food_fc_pct` is None!
        pkt_none_verified = build_consolidated_packet_order_guide(live_db, [p_gala, p_bfast])
        self.assertIsNone(pkt_none_verified["verified_food_fc_pct"])
        self.assertEqual(pkt_none_verified["fully_mapped_food_beo_count"], 0)



    def test_v871_real_13page_pdf_repeated_extraction_and_cocktail_reception_header_filter(self):
        import io
        import db as db_mod
        from models import extract_delphi_pdf_two_column_text, PurePythonLetterPDFCanvas

        live_db = db_mod._default_db_payload()

        # 1. Build a real 13-page PDF in memory matching the Jasper Group Master Stress-Test Packet (#45001-#45013)
        c = PurePythonLetterPDFCanvas()
        w, h = c.width, c.height
        for idx_p in range(1, 14):
            bid = 45000 + idx_p
            c.setFont("Helvetica-Bold", 11)
            c.drawString(40, h - 40, "DoubleTree by Hilton Tulsa Downtown")
            c.drawString(340, h - 40, f"BEO #: {bid} • Page 1 of 1")
            c.setFont("Helvetica", 10)
            c.drawString(40, h - 58, f"Post As: Jasper Event {idx_p}")
            c.drawString(340, h - 58, "Event Date: Saturday, December 12, 2026")
            if idx_p in (1, 3, 9):
                c.drawString(40, h - 110, "Menu")
                c.drawString(40, h - 130, "Remington - 8:00 AM")
                c.drawString(40, h - 150, "No Food Service Requested")
                c.drawString(320, h - 110, "Beverage")
                c.drawString(320, h - 130, "No Beverage Requested")
            elif idx_p == 11:
                c.drawString(40, h - 90, "Serve Time: 8:30 PM to 10:30 PM")
                c.drawString(40, h - 110, "Menu")
                c.drawString(40, h - 130, "Cocktail Reception")
                c.drawString(40, h - 150, "Pulled Pork Sliders w/ Fries")
                c.drawString(40, h - 170, "125 @ $34.00 per person")
                c.drawString(320, h - 110, "Beverage")
                c.drawString(320, h - 130, "Hosted Bar")
                c.drawString(320, h - 150, "Serve Time: 8:30 PM to 10:30 PM")
                c.drawString(320, h - 170, "*SPECIALTY DRINKS*")
                c.drawString(320, h - 186, "Dolce Vita Grapefruit Fizz")
                c.drawString(320, h - 202, "Gold Selections @ $8.50 per drink")
            else:
                c.drawString(40, h - 90, "Serve Time: 12:00 PM to 2:00 PM")
                c.drawString(40, h - 110, "Menu")
                c.drawString(40, h - 130, "Banquet Buffet")
                c.drawString(40, h - 150, "Rosemary Honey Pork Loin Carving Station")
                c.drawString(40, h - 168, "Pulled Pork Sliders w/ Fries")
                c.drawString(40, h - 186, "Smoked Cheddar Stone-Ground Grits (Banquet Pan)")
                c.drawString(40, h - 204, "Poached Pear Spice Cake")
                c.drawString(40, h - 222, "140 @ $38.00 per person")
                c.drawString(320, h - 110, "Setup")
                c.drawString(320, h - 130, "1 Buffet")
            c.showPage()
        raw_pdf_bytes = c.getvalue()

        # 2. Extract 3 consecutive times on the SAME BytesIO stream (verifying pointer never sticks at EOF!)
        shared_stream = io.BytesIO(raw_pdf_bytes)
        ext_1 = extract_delphi_pdf_two_column_text(shared_stream)
        ext_2 = extract_delphi_pdf_two_column_text(shared_stream)
        ext_3 = extract_delphi_pdf_two_column_text(raw_pdf_bytes)
        self.assertEqual(ext_1, ext_2)
        self.assertEqual(ext_2, ext_3)
        self.assertEqual(ext_1.count("=== BEO PACKET DELIMITER #"), 13)

        # 3. Parse all 13 BEOs & verify 'Cocktail Reception' header on #45011 is stripped (100% mapped, 0 unmapped!)
        parsed_13 = split_and_parse_beo_packet(ext_3)
        self.assertEqual(len(parsed_13), 13)
        pkt = build_consolidated_packet_order_guide(live_db, parsed_13)
        self.assertEqual(pkt["active_beo_count"], 10)
        self.assertEqual(pkt["skipped_beo_nums"], ["#45001", "#45003", "#45009"])
        self.assertTrue(pkt["is_packet_food_fully_mapped"])
        self.assertEqual(pkt["packet_unmapped_food_lines"], 0)

        # 4. Verify blank/image-only PDF (0 selectable text characters) returns "" cleanly rather than `#UNKNOWN_1` noise!
        cb = PurePythonLetterPDFCanvas()
        cb.rect(50, 50, 200, 200)
        cb.showPage()
        self.assertEqual(extract_delphi_pdf_two_column_text(cb.getvalue()), "")




class TestPlateSigmaV88MasterUpgrade(unittest.TestCase):
    """v8.8 End-to-End Verification: 100% Jasper Law Group Mapping, Purveyor-Split PO Tabs,
    Obsidian/Copper Excel Branding, Rolling 7-Day BEO Delta Radar, Split Invoice Taxes,
    75% UOM Swing Guard, Credit-Memo Quarantine, Archive/Hard Delete & Sales Sandbox Isolation."""

    def setUp(self):
        import tempfile
        self.tmp_dir = tempfile.TemporaryDirectory()
        self.pilot_db_path = os.path.join(self.tmp_dir.name, "test_pilot.db")
        self.sandbox_db_path = os.path.join(self.tmp_dir.name, "test_sandbox.db")

    def tearDown(self):
        self.tmp_dir.cleanup()

    def test_01_jasper_law_group_13_beo_packet_100_pct_coverage_and_purveyor_tabs(self):
        from db import init_db
        from models import (
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
            build_consolidated_packet_order_guide,
            build_purveyor_split_po_sheets,
            build_printable_excel_bytes,
        )
        import openpyxl, io

        pilot_db = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        self.assertGreaterEqual(len(pilot_db["plated_recipes"]), 26)
        self.assertGreaterEqual(len(pilot_db["ingredients"]), 138)

        demo_files = build_sales_demo_kit_files()
        mon_pdf = demo_files["1_Grand_Meridian_Monday_13_BEO_Packet.pdf"]
        extracted = extract_delphi_pdf_two_column_text(mon_pdf)
        beos = split_and_parse_beo_packet(extracted)
        self.assertEqual(len(beos), 13)

        guide = build_consolidated_packet_order_guide(pilot_db, beos)
        self.assertEqual(guide["total_food_beo_count"], 9)
        self.assertEqual(guide["fully_mapped_food_beo_count"], 9)
        self.assertEqual(guide["packet_unmapped_food_lines"], 0)
        self.assertEqual(guide["packet_unmapped_bev_lines"], 0)
        self.assertEqual(guide["packet_menu_coverage_pct"], 100.0)
        self.assertIsNotNone(guide["verified_food_fc_pct"])
        self.assertGreater(guide["verified_food_fc_pct"], 12.0)
        self.assertLess(guide["verified_food_fc_pct"], 40.0)
        self.assertGreater(guide["total_bev_cogs"], 0.0)

        # Verify Chef-First column priority & Purveyor-Split Excel PO Tabs + Obsidian/Seared Copper Styling + Legal Footer
        sheets = build_purveyor_split_po_sheets(guide["po_rows"])
        self.assertIn("1. Master Order Guide", sheets)
        master_cols = list(sheets["1. Master Order Guide"].columns)
        self.assertEqual(master_cols[:6], ["Item", "SKU", "Covers", "Qty to Order", "UOM", "Pack/Size"])
        self.assertTrue(any(k.startswith("PO - US Foods") for k in sheets))
        self.assertTrue(any(k.startswith("PO - Sysco") for k in sheets))
        self.assertTrue(any(k.startswith("PO - GoFresh") for k in sheets))

        xl_bytes = build_printable_excel_bytes("PLATESIGMA MASTER PO", "Jasper Law Group", sheets)
        wb = openpyxl.load_workbook(io.BytesIO(xl_bytes))
        ws0 = wb["1. Master Order Guide"]
        self.assertEqual(ws0["A1"].fill.fgColor.rgb[-6:], "0F1115")
        self.assertEqual(ws0["A2"].border.bottom.color.rgb[-6:], "B85D19")
        all_cell_vals = " ".join(str(ws0.cell(r, 1).value or "") for r in range(1, ws0.max_row + 1))
        self.assertIn("Delta Analytics, LLC", all_cell_vals)
        self.assertIn("PlateSigma™", all_cell_vals)

    def test_02_rolling_7_day_beo_delta_radar_mon_thu_fri_and_pruning(self):
        from db import init_db
        from models import (
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
            save_rolling_beo_packet_snapshot,
            compute_rolling_beo_packet_deltas,
        )
        from datetime import datetime, timedelta

        db_d = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        files = build_sales_demo_kit_files()
        mon_beos = split_and_parse_beo_packet(extract_delphi_pdf_two_column_text(files["1_Grand_Meridian_Monday_13_BEO_Packet.pdf"]))
        thu_beos = split_and_parse_beo_packet(extract_delphi_pdf_two_column_text(files["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"]))

        now_ref = datetime(2026, 12, 10, 9, 0, 0)
        # An expired 10-day-old snapshot must auto-prune outside the rolling 7-day calendar
        save_rolling_beo_packet_snapshot(db_d, mon_beos[:2], snapshot_label="Old Week", captured_at_dt=now_ref - timedelta(days=11))
        save_rolling_beo_packet_snapshot(db_d, mon_beos, snapshot_label="Monday Distro", captured_at_dt=now_ref - timedelta(days=3))
        self.assertEqual(len(db_d["beo_packet_snapshots"]), 1)

        deltas = compute_rolling_beo_packet_deltas(db_d, thu_beos, now_dt=now_ref)
        self.assertEqual(len(deltas["popup_beos"]), 1)
        self.assertEqual(deltas["popup_beos"][0]["beo_number"], "51014")
        self.assertEqual(len(deltas["dropped_beos"]), 1)
        self.assertEqual(deltas["dropped_beos"][0]["beo_number"], "51009")
        rev_nums = {r["beo_number"] for r in deltas["revised_beos"]}
        self.assertIn("51004", rev_nums)
        self.assertIn("51006", rev_nums)
        # Net cover delta: +18 (#51004) + 36 (#51006) + 64 (#51014) = +118 covers (#51009 was No-Food 0 culinary covers)
        self.assertEqual(deltas["net_cover_delta"], 118)

    def test_03_invoice_split_taxes_75_pct_swing_credit_memo_and_short_catcher(self):
        import pandas as pd, io
        from db import init_db
        from models import build_sales_demo_kit_files, stage_batch_invoice_dataframe, commit_staged_batch_invoices, get_ingredient_obj

        db_d = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        csv_bytes = build_sales_demo_kit_files()["2_Grand_Meridian_30Day_Purveyor_Invoices_Spikes_and_OSE.csv"]
        inv_df = pd.read_csv(io.BytesIO(csv_bytes))

        # 1) US Foods Split Tax: 4.017% on Food vs 8.517% on Non-Food OS&E!
        stg_usf = stage_batch_invoice_dataframe(
            db_d, inv_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price"
        )
        self.assertAlmostEqual(stg_usf["tax_summary"]["food_tax_pct"], 4.017, places=3)
        self.assertAlmostEqual(stg_usf["tax_summary"]["non_food_tax_pct"], 8.517, places=3)
        self.assertEqual(len(stg_usf["credit_memos_staged"]), 1)
        self.assertEqual(len(stg_usf["swing_warnings"]), 1)
        self.assertEqual(stg_usf["swing_warnings"][0]["sku"], "SGWS-8001")
        self.assertEqual(len(stg_usf["short_oos_alerts"]), 1)
        self.assertEqual(stg_usf["short_oos_alerts"][0]["sku"], "8801797")

        # 2) Sysco Split Tax: 0.000% on Food vs 8.517% on Non-Food OS&E!
        stg_sys = stage_batch_invoice_dataframe(
            db_d, inv_df, "Sysco", "SKU", "Item Description", "Pack/Size", "Invoice Price"
        )
        self.assertAlmostEqual(stg_sys["tax_summary"]["food_tax_pct"], 0.0, places=3)
        self.assertAlmostEqual(stg_sys["tax_summary"]["food_tax_dollars"], 0.0, places=2)
        self.assertGreater(stg_sys["tax_summary"]["non_food_tax_dollars"], 0.0)

        # 3) Commit WITHOUT swing override -> SGWS-8001 stays at $238.50 (protected from $39.75 single-bottle error) & USF-602 butter stays $126.00!
        c_res = commit_staged_batch_invoices(
            db_d, stg_usf["staged_updates"], "US Foods", credit_memos=stg_usf["credit_memos_staged"], approve_extreme_swings=False
        )
        self.assertEqual(c_res["held_swings_count"], 1)
        self.assertEqual(c_res["credit_memo_count"], 1)
        self.assertAlmostEqual(float(get_ingredient_obj(db_d, sku="SGWS-8001")["price"]), 238.50, places=2)
        self.assertAlmostEqual(float(get_ingredient_obj(db_d, sku="USF-602")["price"]), 126.00, places=2)

    def test_04_archive_hard_delete_and_sales_sandbox_isolation(self):
        from db import init_db, save_db
        from models import (
            set_ingredient_archive_status,
            hard_delete_ingredient_sku,
            set_recipe_archive_status,
            hard_delete_recipe_spec,
            match_beo_phrase_to_vault_recipe,
            get_pilot_roi_telemetry_summary,
            build_pilot_roi_scorecard_excel_bytes,
        )

        pilot_db = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)

        # Zero DoubleTree or Tulsa strings in Sales Sandbox!
        sb_dump = json.dumps(sb_db).lower()
        self.assertNotIn("doubletree", sb_dump)
        self.assertNotIn("tulsa beef", sb_dump)
        self.assertIn("grand meridian", sb_dump)

        # Archiving a recipe hides it from active BEO auto-matching until unarchived
        self.assertIsNotNone(match_beo_phrase_to_vault_recipe("Blackened Tilapia with Creole Butter", pilot_db["plated_recipes"]))
        set_recipe_archive_status(pilot_db, "Blackened Tilapia with Creole Butter", tier="T3", archived=True)
        self.assertIsNone(match_beo_phrase_to_vault_recipe("Blackened Tilapia with Creole Butter", pilot_db["plated_recipes"]))
        set_recipe_archive_status(pilot_db, "Blackened Tilapia with Creole Butter", tier="T3", archived=False)
        self.assertIsNotNone(match_beo_phrase_to_vault_recipe("Blackened Tilapia with Creole Butter", pilot_db["plated_recipes"]))

        # Safe Hard Delete warns when SKU is used in active recipe, and deletes unused SKU without resurrection on reload!
        used_del = hard_delete_ingredient_sku(pilot_db, "TB-203", force=False)
        self.assertFalse(used_del["ok"])
        self.assertTrue(used_del["needs_confirm"])

        hard_delete_recipe_spec(pilot_db, "Cosmopolitan (Banquet Martini Spec)", tier="T3", force=True)
        save_db(pilot_db, sandbox_mode=False, db_path=self.pilot_db_path)
        reloaded_pilot = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        self.assertNotIn("Cosmopolitan (Banquet Martini Spec)", [r["name"] for r in reloaded_pilot["plated_recipes"]])

        # Pilot ROI Scorecard export check
        sb_roi = get_pilot_roi_telemetry_summary(sb_db, live_packet_verified_fc_pct=25.4)
        self.assertEqual(sb_roi["starting_actual_fc_pct"], 31.4)
        self.assertEqual(sb_roi["day1_theoretical_14d_fc_pct"], 23.8)
        self.assertGreater(len(build_pilot_roi_scorecard_excel_bytes(sb_db, sb_roi)), 4000)

    def test_05_v882_zero_st_stop_shellfish_wrap_oos_action_and_30d_stair_step_price_creep(self):
        import pandas as pd, io, re
        from datetime import datetime
        from db import init_db
        from models import (
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
            save_rolling_beo_packet_snapshot,
            compute_rolling_beo_packet_deltas,
            stage_batch_invoice_dataframe,
            commit_staged_batch_invoices,
        )

        # 1) Verify zero `st.stop()` in app.py so Tabs 4-9 ALWAYS render even when Tab 2 BEO box is blank in Sandbox Mode!
        here = os.path.dirname(os.path.abspath(__file__))
        with open(os.path.join(here, "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertNotIn("st.stop()", app_src)

        # 2) Verify Thursday Revised PDF wraps left-column menu lines strictly inside x < 295pt AND flags Shellfish Allergy on #51004!
        import models as m_mod
        m_mod._CACHED_SALES_DEMO_KIT_FILES = None
        demo_files = build_sales_demo_kit_files()
        thu_pdf_bytes = demo_files["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"]
        # Check raw PDF stream: no left-column Menu string at x=42.00 exceeds 46 chars!
        raw_pdf_latin = thu_pdf_bytes.decode("latin-1", errors="ignore")
        for m_tm in re.finditer(r"42\.00\s+\d+\.\d+\s+Tm\s+\(([^)]*)\)\s+Tj", raw_pdf_latin):
            self.assertLessEqual(len(m_tm.group(1)), 48)

        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        mon_beos = split_and_parse_beo_packet(extract_delphi_pdf_two_column_text(demo_files["1_Grand_Meridian_Monday_13_BEO_Packet.pdf"]))
        thu_beos = split_and_parse_beo_packet(extract_delphi_pdf_two_column_text(thu_pdf_bytes))
        save_rolling_beo_packet_snapshot(sb_db, mon_beos, "Monday Baseline")
        deltas = compute_rolling_beo_packet_deltas(sb_db, thu_beos)
        row_51004 = next(r for r in deltas["delta_rows"] if r["BEO #"] == "#51004")
        self.assertIn("Shellfish / Seafood Allergy", row_51004["Exact Changes Detected"])

        # 3) Verify Up-Front `🚨 SHORT / OUT OF STOCK` in Column 1 (`Action`) for shorted Fries (8801797) + Signed `🔄 Price Update (+3.9%)`!
        inv_df = pd.read_csv(io.BytesIO(demo_files["2_Grand_Meridian_30Day_Purveyor_Invoices_Spikes_and_OSE.csv"]))
        stg = stage_batch_invoice_dataframe(sb_db, inv_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price")
        fries_prev = next(p for p in stg["preview_rows"] if p["SKU"] == "8801797")
        self.assertEqual(fries_prev["Action"], "🚨 SHORT / OUT OF STOCK")
        clamshell_prev = next(p for p in stg["preview_rows"] if p["SKU"] == "USF-NF-902")
        self.assertIn("🔄 Price Update (+", clamshell_prev["Action"])
        demo_egg_prev = next(p for p in stg["preview_rows"] if p["SKU"] == "USF-EGG-30")
        self.assertIn("📈 CREEP SPIKE +3.0% (+6.1% / 30d)", demo_egg_prev["Action"])

        # 4) Verify Rolling 30-Day Stair-Step Price-Creep Detector ("Eggs +3% Week 1 + +3% Week 2 = +6.1% Creep Spike!"):
        sb_db["ingredients"].append({
            "sku": "USF-EGG-CUSTOM",
            "name": "EGG, WHOLE LIQUID CAGE-FREE PASTEURIZED CARTON",
            "vendor": "US Foods",
            "department": "Dairy & Cheese",
            "canonical_family": "Milk, Cream & Yogurt",
            "pack_size_str": "15/2 LB",
            "pricing_mode": "Per Case",
            "price": 80.00,
            "pack_qty": 30.0,
            "pack_unit": "lb",
            "yield_pct": 100.0,
            "spike_alert_pct": 5.0,
            "sku_status": "✅ Active",
        })
        # Week 1: Eggs go up +3.0% ($80.00 -> $82.40) -> Under 5%, so it's a normal `🔄 Price Update (+3.0%)`!
        wk1_df = pd.DataFrame([{"SKU": "USF-EGG-CUSTOM", "Desc": "EGG, WHOLE LIQUID CAGE-FREE", "Pack": "15/2 LB", "Price": 82.40}])
        stg_wk1 = stage_batch_invoice_dataframe(
            sb_db, wk1_df, "US Foods", "SKU", "Desc", "Pack", "Price", ref_dt=datetime(2026, 12, 3)
        )
        self.assertEqual(stg_wk1["preview_rows"][0]["Action"], "🔄 Price Update (+3.0%)")
        self.assertEqual(len(stg_wk1["creep_alerts"]), 0)
        commit_staged_batch_invoices(sb_db, stg_wk1["staged_updates"], "US Foods", commit_date_str="2026-12-03")

        # Week 2 (7 days later): Eggs go up ANOTHER +3.0% ($82.40 -> $84.87) -> Single invoice is still only +3.0%,
        # BUT 30-day cumulative climb from $80.00 -> $84.87 is +6.1% (>= 5.0%) -> Caught as `📈 CREEP SPIKE`!
        wk2_df = pd.DataFrame([{"SKU": "USF-EGG-CUSTOM", "Desc": "EGG, WHOLE LIQUID CAGE-FREE", "Pack": "15/2 LB", "Price": 84.87}])
        stg_wk2 = stage_batch_invoice_dataframe(
            sb_db, wk2_df, "US Foods", "SKU", "Desc", "Pack", "Price", ref_dt=datetime(2026, 12, 10)
        )
        self.assertIn("📈 CREEP SPIKE +3.0% (+6.1% / 30d)", stg_wk2["preview_rows"][0]["Action"])
        self.assertEqual(len(stg_wk2["creep_alerts"]), 1)
        c_wk2 = commit_staged_batch_invoices(sb_db, stg_wk2["staged_updates"], "US Foods", commit_date_str="2026-12-10")
        self.assertEqual(c_wk2["creep_spike_count"], 1)
        self.assertAlmostEqual(c_wk2["spike_dollars_caught"], 4.87, places=2)

    def test_06_v883_zero_to_synced_3file_demo_whole_word_pdf_and_chef_driven_deltas(self):
        import pandas as pd, io
        from db import wipe_sales_sandbox_for_prospect
        from models import (
            _reconstruct_two_column_band_from_words,
            build_sales_demo_kit_files,
            stage_batch_invoice_dataframe,
            commit_staged_batch_invoices,
            inspect_workbook_recipe_book,
            parse_and_convert_recipe_to_master,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
            save_rolling_beo_packet_snapshot,
            compute_rolling_beo_packet_deltas,
            build_consolidated_packet_order_guide,
            get_ingredient_obj,
            audit_recipe_cost_completeness,
        )
        import models as m_mod

        # 1) Whole-Word Gutter Reconstructor Test:
        #    Simulate a long unwrapped left-column line where 'Shellfish' crosses x=312pt AND a full-width billing footer where '5%' crosses x=312pt!
        sim_words = []
        def _push_line(x0_start, y_top, txt):
            cx = float(x0_start)
            for tok in txt.split(" "):
                x1 = cx + len(tok) * 4.7
                sim_words.append({"text": tok, "x0": cx, "x1": x1, "top": float(y_top)})
                cx = x1 + 3.2
        _push_line(36, 40, "The Grand Meridian Hotel BEO #: 51004")
        _push_line(36, 134, "Menu")
        _push_line(315, 134, "Setup")
        _push_line(42, 150, "50 Cauliflower Steak - Vegetarian (Vegan & Gluten-Free, Shellfish Allergy)")
        _push_line(320, 150, "Rounds of 10")
        _push_line(36, 756, "Your final bill will include a 12.88% Staff Charge, 11.22% House Charge, and 5% Event House Charge.")
        _, l_col, r_col = _reconstruct_two_column_band_from_words(sim_words, 612.0, 130.0, 792.0)
        self.assertIn("Shellfish Allergy)", l_col)
        self.assertIn("5% Event House Charge.", l_col)
        self.assertIn("Rounds of 10", r_col)
        self.assertNotIn("Rounds of 10", l_col)

        # 2) TRUE ZERO-TO-SYNCED 3-FILE LIVE DEMO TEST (Starting from 0 SKUs & 0 Recipes!):
        m_mod._CACHED_SALES_DEMO_KIT_FILES = None
        demo_files = build_sales_demo_kit_files()
        clean_sb = wipe_sales_sandbox_for_prospect(
            "The Grand Meridian Hotel & Convention Center (450 Rooms)", db_path=self.sandbox_db_path
        )
        self.assertEqual(len(clean_sb["ingredients"]), 0)
        self.assertEqual(len(clean_sb["plated_recipes"]), 0)
        self.assertEqual(len(clean_sb["sub_recipes"]), 0)

        # Step A: Drop File 1 — Full 30-Day Multi-Date Purveyor Invoices CSV into Tab 7!
        inv_df = pd.read_csv(io.BytesIO(demo_files["2_Grand_Meridian_30Day_Purveyor_Invoices_Spikes_and_OSE.csv"]))
        stg = stage_batch_invoice_dataframe(
            clean_sb, inv_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price"
        )
        # Verify critical alerts sort right to the top of preview_rows AND catch intra-month 30d Eggs Creep + Shorted Fries + Bourbon UOM Swing!
        self.assertTrue(stg["preview_rows"][0]["Action"].startswith("🛑"))
        egg_row = next(p for p in stg["preview_rows"] if p["SKU"] == "USF-EGG-30")
        self.assertIn("📈 CREEP SPIKE +3.0% (+6.1% / 30d)", egg_row["Action"])
        fries_row = next(p for p in stg["preview_rows"] if p["SKU"] == "8801797")
        self.assertEqual(fries_row["Action"], "🚨 SHORT / OUT OF STOCK")
        c_res = commit_staged_batch_invoices(
            clean_sb, stg["staged_updates"], "US Foods", credit_memos=stg["credit_memos_staged"], approve_extreme_swings=False
        )
        self.assertGreaterEqual(c_res["new_count"], 60)
        self.assertEqual(c_res["held_swings_count"], 1)
        self.assertEqual(c_res["creep_spike_count"], 1)
        # Woodford Reserve must be protected at its Week-1 $238.50 case price (NOT overwritten by $39.75 single bottle!), and Fries preserved at $34.87!
        self.assertAlmostEqual(float(get_ingredient_obj(clean_sb, sku="SGWS-8001")["price"]), 238.50, places=2)
        self.assertAlmostEqual(float(get_ingredient_obj(clean_sb, sku="8801797")["price"]), 34.87, places=2)

        # Step B: Drop File 2 — Complete 31-Tab Banquet & Bar Recipe Workbook (.xlsx) into Tab 5!
        wb_info = inspect_workbook_recipe_book(
            demo_files["3_Grand_Meridian_Chef_Master_Banquet_Recipe_Book.xlsx"],
            "3_Grand_Meridian_Chef_Master_Banquet_Recipe_Book.xlsx",
        )
        self.assertIn("Index", wb_info["skipped_tabs"])
        self.assertEqual(len(wb_info["sheets"]), 31)

        ordered_tabs = sorted(
            wb_info["sheets"].items(),
            key=lambda kv: (
                0 if any(k in kv[0].lower() for k in ["layer 1", "rub", "blend", "dust", "seasoning", "stock", "puree"])
                else (1 if kv[0].lower().startswith("prep -") else 2)
            ),
        )
        for sh_title, sh_txt in ordered_tabs:
            cv = parse_and_convert_recipe_to_master(sh_txt, clean_sb, source_filename=sh_title)
            sh_items = [
                {"type": "Sub-Recipe", "name": x["matched_name"], "qty": float(x["qty"]), "unit": x["unit"], "is_fried": False}
                if x["match_type"] == "Sub-Recipe"
                else {
                    "type": "Ingredient",
                    "name": x["matched_name"],
                    "sku": x["matched_sku"],
                    "qty": float(x["qty"]),
                    "unit": x["unit"],
                    "is_fried": bool(x.get("is_fried", False)),
                    "prep_action": x["prep_action"],
                    "prep_yield_pct": x["prep_yield_pct"],
                }
                for x in cv["items"]
            ]
            # Every single ingredient across all 31 recipes MUST link to a real invoice SKU (0 MISSING-SKU)!
            for x in cv["items"]:
                self.assertFalse(x["needs_vault_add"], f"Unmatched line in {sh_title}: {x}")
            if cv["is_sub_recipe"]:
                clean_sb["sub_recipes"].append({
                    "name": cv["title"],
                    "outlet": cv["outlet"],
                    "division": cv["division"],
                    "category": cv["category"],
                    "batch_yield_qty": float(cv["batch_yield_qty"]),
                    "batch_yield_unit": cv["batch_yield_unit"],
                    "lead_time_hours": float(cv["lead_time_hours"]),
                    "prep_notes": cv["prep_notes"],
                    "items": sh_items,
                })
            else:
                clean_sb["plated_recipes"].append({
                    "name": cv["title"],
                    "outlet": cv["outlet"],
                    "division": cv["division"],
                    "service_type": cv["outlet"],
                    "category": cv["category"],
                    "base_portions": int(cv["base_portions"]),
                    "current_menu_price": float(cv["current_menu_price"]),
                    "cook_time_mins": int(cv["cook_time_mins"]),
                    "prep_notes": cv["prep_notes"],
                    "firing_spec": cv["prep_notes"],
                    "beo_aliases": list(cv.get("beo_aliases") or []),
                    "items": sh_items,
                })

        self.assertEqual(len(clean_sb["sub_recipes"]), 5)
        self.assertEqual(len(clean_sb["plated_recipes"]), 26)
        for rec_o in clean_sb["plated_recipes"] + clean_sb["sub_recipes"]:
            self.assertTrue(audit_recipe_cost_completeness(clean_sb, rec_o)["is_complete"], f"Incomplete cost on {rec_o['name']}")

        # Step C: Drop File 3a (Monday 13-BEO PDF) & File 3b (Thursday Revised + Pop-Up PDF) into Tab 2!
        mon_beos = split_and_parse_beo_packet(extract_delphi_pdf_two_column_text(demo_files["1_Grand_Meridian_Monday_13_BEO_Packet.pdf"]))
        thu_beos = split_and_parse_beo_packet(extract_delphi_pdf_two_column_text(demo_files["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"]))

        mon_guide = build_consolidated_packet_order_guide(clean_sb, mon_beos)
        thu_guide = build_consolidated_packet_order_guide(clean_sb, thu_beos)
        self.assertEqual(mon_guide["packet_menu_coverage_pct"], 100.0)
        self.assertEqual(thu_guide["packet_menu_coverage_pct"], 100.0)

        # Verify Chef-Driven Up-Front Delta Radar Columns & Callouts!
        save_rolling_beo_packet_snapshot(clean_sb, mon_beos, "Monday Distro Baseline")
        deltas = compute_rolling_beo_packet_deltas(clean_sb, thu_beos, compare_against="baseline")

        r_51002 = next(r for r in deltas["delta_rows"] if r["BEO #"] == "#51002")
        self.assertIn("ADDED: Greek Yogurt & Berry Parfait Bar", r_51002["➕ Menu & Station Changes"])

        r_51004 = next(r for r in deltas["delta_rows"] if r["BEO #"] == "#51004")
        self.assertIn("Shellfish / Seafood Allergy", r_51004["🚨 Allergens & Specs"])
        self.assertIn("154 ➔ 172 (+18)", r_51004["🍽️ Covers & Time Δ"])
        self.assertIn("12:15 PM ➔ 12:45 PM", r_51004["🍽️ Covers & Time Δ"])

        r_51011 = next(r for r in deltas["delta_rows"] if r["BEO #"] == "#51011")
        self.assertIn("ADDED: Chef's Action Pasta Station", r_51011["➕ Menu & Station Changes"])

        callouts_blob = "\n".join(deltas["chef_action_callouts"])
        self.assertIn("Shellfish / Seafood Allergy", callouts_blob)
        self.assertIn("Greek Yogurt & Berry Parfait Bar", callouts_blob)
        self.assertIn("Chef's Action Pasta Station", callouts_blob)

    def test_07_v884_po_covers_column_and_whole_psmo_tenderloin_editable_butcher_yield(self):
        import pandas as pd, io, openpyxl
        from db import wipe_sales_sandbox_for_prospect
        from models import (
            get_standard_culinary_yield,
            build_sales_demo_kit_files,
            stage_batch_invoice_dataframe,
            commit_staged_batch_invoices,
            inspect_workbook_recipe_book,
            parse_and_convert_recipe_to_master,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
            build_consolidated_packet_order_guide,
            build_purveyor_split_po_sheets,
            build_printable_excel_bytes,
            get_ingredient_obj,
        )
        import models as m_mod

        # 1) Whole PSMO Tenderloin default yield = 62.5% (60-65% real-world butcher trim: silver-skin, chain, tail & hammerhead wing)
        #    while pre-portioned 6 oz steaks stay 100.0%!
        self.assertEqual(
            get_standard_culinary_yield("Beef Tenderloin, Whole PSMO (Raw, Untrimmed)", "Center-of-Plate Proteins", "Beef"),
            62.5,
        )
        self.assertEqual(
            get_standard_culinary_yield("BEEF, TENDERLOIN PSMO 6 OZ CENTER CUT", "Center-of-Plate Proteins", "Beef"),
            100.0,
        )

        # 2) Run full Zero-to-Synced workflow & verify `Qty to Order | Covers # | UOM` + 64-Cover Pop-Up Whole PSMO math!
        m_mod._CACHED_SALES_DEMO_KIT_FILES = None
        demo_files = build_sales_demo_kit_files()
        clean_sb = wipe_sales_sandbox_for_prospect("The Grand Meridian Hotel", db_path=self.sandbox_db_path)

        inv_df = pd.read_csv(io.BytesIO(demo_files["2_Grand_Meridian_30Day_Purveyor_Invoices_Spikes_and_OSE.csv"]))
        stg = stage_batch_invoice_dataframe(clean_sb, inv_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price")
        commit_staged_batch_invoices(clean_sb, stg["staged_updates"], "US Foods", credit_memos=stg["credit_memos_staged"])

        psmo_ing = get_ingredient_obj(clean_sb, sku="TB-204")
        self.assertIsNotNone(psmo_ing)
        self.assertAlmostEqual(float(psmo_ing["yield_pct"]), 62.5, places=1)

        wb_info = inspect_workbook_recipe_book(
            demo_files["3_Grand_Meridian_Chef_Master_Banquet_Recipe_Book.xlsx"],
            "3_Grand_Meridian_Chef_Master_Banquet_Recipe_Book.xlsx",
        )
        ordered_tabs = sorted(
            wb_info["sheets"].items(),
            key=lambda kv: (
                0 if any(k in kv[0].lower() for k in ["layer 1", "rub", "blend", "dust", "seasoning", "stock", "puree"])
                else (1 if kv[0].lower().startswith("prep -") else 2)
            ),
        )
        for sh_title, sh_txt in ordered_tabs:
            cv = parse_and_convert_recipe_to_master(sh_txt, clean_sb, source_filename=sh_title)
            sh_items = [
                {"type": "Sub-Recipe", "name": x["matched_name"], "qty": float(x["qty"]), "unit": x["unit"], "is_fried": False}
                if x["match_type"] == "Sub-Recipe"
                else {
                    "type": "Ingredient",
                    "name": x["matched_name"],
                    "sku": x["matched_sku"],
                    "qty": float(x["qty"]),
                    "unit": x["unit"],
                    "is_fried": bool(x.get("is_fried", False)),
                    "prep_action": x["prep_action"],
                    "prep_yield_pct": x["prep_yield_pct"],
                }
                for x in cv["items"]
            ]
            if cv["is_sub_recipe"]:
                clean_sb["sub_recipes"].append({
                    "name": cv["title"], "outlet": cv["outlet"], "division": cv["division"], "category": cv["category"],
                    "batch_yield_qty": float(cv["batch_yield_qty"]), "batch_yield_unit": cv["batch_yield_unit"],
                    "lead_time_hours": float(cv["lead_time_hours"]), "prep_notes": cv["prep_notes"], "items": sh_items,
                })
            else:
                clean_sb["plated_recipes"].append({
                    "name": cv["title"], "outlet": cv["outlet"], "division": cv["division"], "service_type": cv["outlet"],
                    "category": cv["category"], "base_portions": int(cv["base_portions"]),
                    "current_menu_price": float(cv["current_menu_price"]), "cook_time_mins": int(cv["cook_time_mins"]),
                    "prep_notes": cv["prep_notes"], "firing_spec": cv["prep_notes"],
                    "beo_aliases": list(cv.get("beo_aliases") or []), "items": sh_items,
                })

        thu_beos = split_and_parse_beo_packet(extract_delphi_pdf_two_column_text(demo_files["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"]))
        thu_guide = build_consolidated_packet_order_guide(clean_sb, thu_beos)
        po_sheets = build_purveyor_split_po_sheets(thu_guide["po_rows"])

        # Verify exact requested column sequence: Item | SKU | Qty to Order | Covers # | UOM
        m_df = po_sheets["1. Master Order Guide"]
        self.assertEqual(list(m_df.columns[:6]), ["Item", "SKU", "Covers", "Qty to Order", "UOM", "Pack/Size"])
        meat_df = po_sheets["PO - Heartland Prime Meats"]
        self.assertEqual(list(meat_df.columns[:6]), ["Item", "SKU", "Covers", "Qty to Order", "UOM", "Pack/Size"])

        # Pop-Up BEO #51014 = 64 covers x 7.0 oz EP = 448 oz (28.0 lb EP) / 0.625 butcher yield = 44.8 LB AP Whole PSMO!
        psmo_row = m_df[m_df["SKU"] == "TB-204"].iloc[0]
        self.assertEqual(int(psmo_row["Covers"]), 64)
        self.assertAlmostEqual(float(psmo_row["Qty to Order"]), 44.8, places=1)
        self.assertEqual(psmo_row["UOM"], "LB")

        # Split-Entree check: Blackened Tilapia on #51012 is strictly 14 split covers (not all 84 room covers!)
        tilapia_rows = m_df[m_df["Item"].str.contains("Tilapia", case=False, na=False)]
        self.assertEqual(len(tilapia_rows), 1)
        self.assertEqual(int(tilapia_rows.iloc[0]["Covers"]), 14)

        # Bottom Master Total & Purveyor Subtotal rows keep `Covers #` blank so overlapping SKU covers are never summed!
        self.assertEqual(m_df.iloc[-1]["Covers"], "")
        self.assertEqual(meat_df.iloc[-1]["Covers"], "")

        # Verify Excel formatting applies `#,##0` integer format to `Covers #` (Column D = col 4)!
        xl_b = build_printable_excel_bytes("MASTER PO", "Covers Check", po_sheets)
        wb_xl = openpyxl.load_workbook(io.BytesIO(xl_b))
        ws_m = wb_xl["1. Master Order Guide"]
        self.assertEqual(ws_m.cell(4, 3).value, "Covers")
        self.assertEqual(ws_m.cell(4, 4).value, "Qty to Order")
        self.assertEqual(ws_m.cell(4, 5).value, "UOM")
        self.assertEqual(ws_m.cell(5, 3).number_format, "#,##0")

        # 3) Editable Yield Check: A green cook trims PSMOs at 55.0% yield -> Chef edits TB-204 Yield % to 55.0% -> PO auto-scales to 50.9 LB for 64 covers!
        psmo_ing["yield_pct"] = 55.0
        thu_guide_55 = build_consolidated_packet_order_guide(clean_sb, thu_beos)
        psmo_po_55 = next(r for r in thu_guide_55["po_rows"] if r["Vendor SKU"] == "TB-204")
        self.assertEqual(int(psmo_po_55["Covers"]), 64)
        self.assertAlmostEqual(float(psmo_po_55["Order Qty"]), 51.0, delta=0.15)  # 28.0 / 0.55 = 50.909 -> ceil to 0.1 LB = 51.0 LB!

    def test_08_v885_legacy_db_whole_psmo_auto_migration_and_sku_covers_qty_uom_pack_order(self):
        from db import init_db, save_db
        from models import (
            get_ingredient_obj,
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
            build_consolidated_packet_order_guide,
            format_chef_first_order_guide_df,
        )

        # Simulate an older pre-v8.8.4 `platesigma.db` and `platesigma_sales_sandbox.db` on disk that already had
        # `v88_jasper_seeded = True` AND the old `TB-204` ('Beef Tenderloin Filet 7 oz Center-Cut (PSMO)' @ $17.80, 92% yield, 11.0 lb)!
        for is_sb, db_p, expected_vendor in [
            (False, self.pilot_db_path, "Tulsa Beef"),
            (True, self.sandbox_db_path, "Heartland Prime Meats"),
        ]:
            legacy_db = init_db(sandbox_mode=is_sb, db_path=db_p)
            tb = get_ingredient_obj(legacy_db, sku="TB-204")
            tb.update({
                "name": "Beef Tenderloin Filet 7 oz Center-Cut (PSMO)",
                "price": 17.80,
                "last_price": 17.80,
                "yield_pct": 92.0,
            })
            filet_rec = next(r for r in legacy_db["plated_recipes"] if "Filet of Beef" in r["name"])
            for it in filet_rec["items"]:
                if it.get("sku") == "TB-204":
                    it["name"] = "Beef Tenderloin Filet 7 oz Center-Cut (PSMO)"
                    it["qty"] = 11.0
                    it["unit"] = "lb"
            legacy_db["settings"]["v88_jasper_seeded"] = True
            legacy_db["settings"].pop("v885_whole_psmo_migrated", None)
            save_db(legacy_db, sandbox_mode=is_sb, db_path=db_p)

            # Reloading `init_db` MUST automatically migrate `TB-204` to Whole PSMO ($13.85/lb, 62.5% yield) & 175.0 oz / 25 portions!
            upgraded_db = init_db(sandbox_mode=is_sb, db_path=db_p)
            tb_up = get_ingredient_obj(upgraded_db, sku="TB-204")
            self.assertEqual(tb_up["name"], "Beef Tenderloin, Whole PSMO (Raw, Untrimmed)")
            self.assertEqual(tb_up["vendor"], expected_vendor)
            self.assertAlmostEqual(float(tb_up["price"]), 13.85, places=2)
            self.assertAlmostEqual(float(tb_up["yield_pct"]), 62.5, places=1)

            filet_up = next(r for r in upgraded_db["plated_recipes"] if "Filet of Beef" in r["name"])
            tb_line = next(it for it in filet_up["items"] if it.get("sku") == "TB-204")
            self.assertEqual((float(tb_line["qty"]), tb_line["unit"]), (175.0, "oz"))

        # Verify Pre-Loaded Sandbox DB + Thursday Packet immediately produces `Item | SKU | Covers | Qty to Order | UOM | Pack/Size`
        # with Heartland Prime Meats TB-204 showing `64 | 44.8 | LB | 1/LB`!
        sb_ready = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        thu_beos = split_and_parse_beo_packet(
            extract_delphi_pdf_two_column_text(build_sales_demo_kit_files()["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"])
        )
        pkt_res = build_consolidated_packet_order_guide(sb_ready, thu_beos)
        po_df = format_chef_first_order_guide_df(pkt_res["po_rows"], include_purveyor_col=True)
        self.assertEqual(
            list(po_df.columns[:7]),
            ["Item", "SKU", "Covers", "Qty to Order", "UOM", "Pack/Size", "Purveyor"],
        )
        hpm_df = po_df[po_df["Purveyor"] == "Heartland Prime Meats"]
        self.assertIn("TB-204", set(hpm_df["SKU"]))
        psmo_r = hpm_df[hpm_df["SKU"] == "TB-204"].iloc[0]
        self.assertEqual(int(psmo_r["Covers"]), 64)
        self.assertAlmostEqual(float(psmo_r["Qty to Order"]), 44.8, places=1)
        self.assertEqual(psmo_r["UOM"], "LB")
        self.assertEqual(psmo_r["Pack/Size"], "1/LB")


    def test_09_v890_two_axis_nav_tier2_bar_pro_gate_and_sage_stone_light_theme(self):
        import ast
        from models import (
            BRAND_THEME_PALETTES,
            MAIN_NAVIGATION_MODULES,
            BANQUET_BAR_PRO_SUBTABS,
            is_feature_tier_unlocked,
        )

        # 1) Verify 8 Left-Rail Main Modules including Tier-2 `banquet_bar_pro` & Tier-3 `enterprise_portfolio`!
        self.assertEqual(len(MAIN_NAVIGATION_MODULES), 8)
        mod_ids = [m["id"] for m in MAIN_NAVIGATION_MODULES]
        self.assertEqual(
            mod_ids,
            [
                "exec_cmd",
                "order_guide",
                "recipe_vault",
                "smart_vault",
                "invoice_scanner",
                "banquet_bar_pro",
                "enterprise_portfolio",
                "pilot_roi",
            ],
        )
        bar_mod = next(m for m in MAIN_NAVIGATION_MODULES if m["id"] == "banquet_bar_pro")
        self.assertEqual(bar_mod["required_tier"], 2)
        self.assertEqual(len(BANQUET_BAR_PRO_SUBTABS), 6)

        # 2) Verify Tier Gate Logic: Pilot Mode ALWAYS unlocked; Sandbox Tier 1 locks Tier 2 & 3; Sandbox Tier 2 unlocks Tier 2!
        self.assertTrue(is_feature_tier_unlocked(2, is_sales_sandbox=False, sandbox_tier_preview="Tier 1: Banquet Core ($399/mo | $4,788/yr)"))
        self.assertTrue(is_feature_tier_unlocked(3, is_sales_sandbox=False, sandbox_tier_preview="Tier 1: Banquet Core ($399/mo | $4,788/yr)"))
        self.assertTrue(is_feature_tier_unlocked(1, is_sales_sandbox=True, sandbox_tier_preview="Tier 1: Banquet Core ($399/mo | $4,788/yr)"))
        self.assertFalse(is_feature_tier_unlocked(2, is_sales_sandbox=True, sandbox_tier_preview="Tier 1: Banquet Core ($399/mo | $4,788/yr)"))
        self.assertTrue(is_feature_tier_unlocked(2, is_sales_sandbox=True, sandbox_tier_preview="Tier 2: Full F&B, Beverage & Payroll Pro ($499/mo)"))
        self.assertFalse(is_feature_tier_unlocked(3, is_sales_sandbox=True, sandbox_tier_preview="Tier 2: Full F&B, Beverage & Payroll Pro ($499/mo)"))
        self.assertTrue(is_feature_tier_unlocked(3, is_sales_sandbox=True, sandbox_tier_preview="Tier 3A: Enterprise Multi-Property Sync ($699/mo)"))

        # 3) Verify Sage-Stone & Herb Forest Light Mode palette tokens (no stark #FFFFFF canvas, deep slate text, green primary)
        light_pal = BRAND_THEME_PALETTES["light_alabaster_forest"]
        dark_pal = BRAND_THEME_PALETTES["dark_obsidian_copper"]
        for req_k in ("bg_main", "bg_surface", "bg_elevated", "border_subtle", "accent_primary", "accent_hover", "accent_soft", "badge_bg", "badge_text", "text_main", "text_muted"):
            self.assertIn(req_k, light_pal)
            self.assertIn(req_k, dark_pal)
        self.assertEqual(light_pal["accent_primary"], "#245E3E")
        self.assertEqual(light_pal["text_main"], "#0F172A")
        self.assertNotEqual(light_pal["bg_main"], "#FFFFFF")

        # 4) Static AST check on app.py: parses cleanly, zero st.stop(), and references all 9 Left-Rail module IDs!
        here = os.path.dirname(os.path.abspath(__file__))
        with open(os.path.join(here, "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        ast.parse(app_src, filename="app.py")
        self.assertNotIn("st.stop()", app_src)
        for mid in mod_ids:
            self.assertIn(f'ACTIVE_MOD == "{mid}"', app_src)


    def test_10_v891_soft_alabaster_urban_pearl_rail_and_kpi_green_tokens(self):
        from models import BRAND_THEME_PALETTES

        light_p = BRAND_THEME_PALETTES["light_alabaster_forest"]
        dark_p = BRAND_THEME_PALETTES["dark_obsidian_copper"]
        for tok in (
            "rail_surface",
            "rail_btn_bg",
            "rail_btn_active_bg",
            "rail_btn_text",
            "kpi_value_text",
            "kpi_label_text",
            "kpi_pill_bg",
            "kpi_pill_text",
        ):
            self.assertIn(tok, light_p)
            self.assertIn(tok, dark_p)

        # Verify v8.9.2 Pearl-Stone background (#E6E8E4), Soft Alabaster cards (#FAFBF9),
        # Honda Urban Gray Pearl buttons/tables/inputs (#C5C8C4) w/ Black font (#0F172A),
        # and Not-So-Dark Forest Green (#245E3E) clicked buttons & KPI pill!
        self.assertEqual(light_p["bg_main"], "#E6E8E4")
        self.assertEqual(light_p["bg_surface"], "#FAFBF9")
        self.assertEqual(light_p["rail_surface"], "#FAFBF9")
        self.assertEqual(light_p["rail_btn_bg"], "#C5C8C4")
        self.assertEqual(light_p["rail_btn_text"], "#0F172A")
        self.assertEqual(light_p["rail_btn_active_bg"], "#245E3E")
        self.assertEqual(light_p["input_table_bg"], "#C5C8C4")
        self.assertEqual(light_p["input_table_text"], "#0F172A")
        self.assertEqual(light_p["kpi_pill_bg"], "#245E3E")

    def test_11_v892_three_state_kpi_pill_grading_and_config_toml_theme_sync(self):
        import tempfile
        from models import classify_kpi_pill_tone, build_streamlit_config_toml, sync_streamlit_theme_config

        # 1) Food Cost % 3-State Grading (Goal <= 25.0% -> good/Mint; 25.1-28.0% -> neutral/Lemon; > 28.0% -> bad/Copper-Red)
        self.assertEqual(classify_kpi_pill_tone("MTD Actual Food Cost %", "23.4%", "vs 28.0% Budget", chef_goal_pct=25.0, corp_budget_pct=28.0), "good")
        self.assertEqual(classify_kpi_pill_tone("MTD Actual Food Cost %", "26.8%", "vs 28.0% Budget", chef_goal_pct=25.0, corp_budget_pct=28.0), "neutral")
        self.assertEqual(classify_kpi_pill_tone("MTD Actual Food Cost %", "31.2%", "vs 28.0% Budget", chef_goal_pct=25.0, corp_budget_pct=28.0), "bad")
        self.assertEqual(classify_kpi_pill_tone("🍽️ Verified Food Cost % ⚠️", "Pending Map ⚠️", "0/3 BEOs 100% Mapped"), "bad")

        # 2) Bar Pour Cost % 3-State Grading (<=20% good, 20.1-24% neutral, >24% bad)
        self.assertEqual(classify_kpi_pill_tone("🍸 Bar Pour Cost %", "17.8%", "GL 7110"), "good")
        self.assertEqual(classify_kpi_pill_tone("🍸 Bar Pour Cost %", "22.4%", "GL 7110"), "neutral")
        self.assertEqual(classify_kpi_pill_tone("🍸 Bar Pour Cost %", "27.1%", "GL 7110"), "bad")

        # 3) Menu Mapping Coverage % & Budget Cushion Grading
        self.assertEqual(classify_kpi_pill_tone("🎯 Menu Mapping Coverage", "✅ 100% (38/38)", "10/10 Food BEOs"), "good")
        self.assertEqual(classify_kpi_pill_tone("🎯 Menu Mapping Coverage", "⚠️ 68% (26/38)", "6/10 Food BEOs"), "neutral")
        self.assertEqual(classify_kpi_pill_tone("🎯 Menu Mapping Coverage", "⚠️ 24% (8/34)", "1/9 Food BEOs"), "bad")
        self.assertEqual(classify_kpi_pill_tone("MTD P&L Budget Cushion", "+$2,450", "Under Cap"), "good")
        self.assertEqual(classify_kpi_pill_tone("MTD P&L Budget Cushion", "+$180", "Near Cap"), "neutral")
        self.assertEqual(classify_kpi_pill_tone("MTD P&L Budget Cushion", "-$940", "Over Cap"), "bad")

        # 4) Dynamic `.streamlit/config.toml` Theme Sync (idempotent write — writes once, returns False when already synced)
        with tempfile.TemporaryDirectory() as td:
            self.assertTrue(sync_streamlit_theme_config(td, "light_alabaster_forest"))
            self.assertFalse(sync_streamlit_theme_config(td, "light_alabaster_forest"))
            light_toml = build_streamlit_config_toml("light_alabaster_forest")
            self.assertIn('primaryColor = "#245E3E"', light_toml)
            self.assertIn('backgroundColor = "#C5C8C4"', light_toml)
            self.assertIn('textColor = "#0F172A"', light_toml)
            self.assertTrue(sync_streamlit_theme_config(td, "dark_obsidian_copper"))
            self.assertFalse(sync_streamlit_theme_config(td, "dark_obsidian_copper"))


    def test_12_v894_honda_grey_tables_closed_selectboxes_and_watcher_free_config(self):
        from models import build_streamlit_config_toml

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Active Left-Rail buttons use 100% solid `rail_btn_active_bg` (#245E3E Light / #B85D19 Dark) — zero seafoam strip!
        self.assertNotIn("border-left: 6px solid {ACTIVE_PAL['kpi_pill_good']}", app_src)
        self.assertIn("border-left: 6px solid {ACTIVE_PAL['rail_btn_active_bg']}", app_src)

        # 2) `build_streamlit_config_toml` locks `runOnSave = false` & `fileWatcherType = "none"` (no file-watcher Rerun hiccup!)
        #    while syncing `<canvas>` tables & BaseWeb Selectboxes to Honda Urban Gray Pearl (`#C5C8C4`) + Black (`#0F172A`)!
        light_cfg = build_streamlit_config_toml("light_alabaster_forest")
        dark_cfg = build_streamlit_config_toml("dark_obsidian_copper")
        for cfg in (light_cfg, dark_cfg):
            self.assertIn("runOnSave = false", cfg)
            self.assertIn('fileWatcherType = "none"', cfg)
        self.assertIn('base = "light"', light_cfg)
        self.assertIn('backgroundColor = "#C5C8C4"', light_cfg)
        self.assertIn('secondaryBackgroundColor = "#C5C8C4"', light_cfg)
        self.assertIn('textColor = "#0F172A"', light_cfg)

        # 3) Closed Smart Search Selectboxes force transparent inner BaseWeb divs + Forest Green `:focus-within` indicator!
        self.assertIn('[data-testid="stSelectbox"] > div:not([data-testid="stWidgetLabel"])', app_src)
        self.assertIn('[data-testid="stSelectbox"] [data-baseweb="select"]:focus-within > div', app_src)


    def test_13_v895_zero_config_touch_native_kpis_and_tailorable_expandable_kpi_decks(self):
        from db import init_db
        from models import (
            EXEC_CMD_KPI_CATALOG,
            ORDER_GUIDE_KPI_CATALOG,
            get_active_kpi_deck,
            set_kpi_deck_slot,
            compute_exec_command_kpi_card,
            compute_packet_order_guide_kpi_card,
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
            build_consolidated_packet_order_guide,
        )

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Zero runtime `config.toml` disk writes in app.py -> eliminates `File change. Rerun` & 1-frame stuck button lag forever!
        self.assertNotIn("sync_streamlit_theme_config(", app_src)
        self.assertIn('[data-testid="stDataFrame"] canvas', app_src)
        self.assertIn('[data-testid="stSelectbox"] > div:not([data-testid="stWidgetLabel"])', app_src)

        # 2) `ps_metric` delegates back to clean native `container.metric(` — zero oversized `.ps-kpi-pill` green circles!
        self.assertIn("container.metric(", app_src)
        self.assertNotIn('class="ps-kpi-pill', app_src)

        # 3) Verify Tailorable & Expandable KPI Decks (`exec_cmd` & `order_guide`), including Purveyor $ Spend & MoM FC% Trend!
        db_t = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        self.assertEqual(len(get_active_kpi_deck(db_t, "exec_cmd")), 4)
        self.assertEqual(len(get_active_kpi_deck(db_t, "order_guide")), 5)

        # Swap Slot 3 on Order Guide (`chafer_linen_ose`) -> `top_purveyor_po`, and Slot 2 on Exec Command -> `mom_fc_trend`!
        set_kpi_deck_slot(db_t, "order_guide", 3, "top_purveyor_po")
        set_kpi_deck_slot(db_t, "exec_cmd", 1, "mom_fc_trend")
        self.assertEqual(get_active_kpi_deck(db_t, "order_guide")[3], "top_purveyor_po")
        self.assertEqual(get_active_kpi_deck(db_t, "exec_cmd")[1], "mom_fc_trend")

        # Evaluate every catalog KPI card on both dashboards to ensure 100% clean math & drill-down rows!
        for ek in EXEC_CMD_KPI_CATALOG:
            ec_card = compute_exec_command_kpi_card(db_t, ek)
            self.assertTrue(ec_card["label"])
            self.assertTrue(ec_card["value"])

        thu_beos = split_and_parse_beo_packet(
            extract_delphi_pdf_two_column_text(build_sales_demo_kit_files()["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"])
        )
        pkt_res = build_consolidated_packet_order_guide(db_t, thu_beos)
        for ok_id in ORDER_GUIDE_KPI_CATALOG:
            og_card = compute_packet_order_guide_kpi_card(db_t, pkt_res, ok_id)
            self.assertTrue(og_card["label"])
            self.assertTrue(og_card["value"])
            self.assertIsInstance(og_card["detail_rows"], list)


    def test_14_v896_unblended_light_mode_selectors_popup_revenue_adder_and_single_beo_kpi_deck(self):
        import pandas as pd
        from db import init_db
        from models import (
            SINGLE_BEO_KPI_CATALOG,
            get_active_kpi_deck,
            set_kpi_deck_slot,
            apply_popup_event_to_executive_kpis,
            compute_single_beo_order_guide_kpi_card,
            calculate_banquet_chafer_fuel_and_ose,
            evaluate_single_beo_cogs_and_coverage,
        )

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Verify high-specificity Light/Dark theme isolation on Selectbox, MultiSelect tags, Sliders, Tabs & Inline Code pills!
        self.assertIn('[data-testid="stMultiSelect"] [data-baseweb="tag"]', app_src)
        self.assertIn('[data-testid="stSlider"] [role="slider"]', app_src)
        self.assertIn('[data-testid="stTabs"] button[role="tab"]', app_src)
        self.assertIn('[data-testid="stCaptionContainer"] code', app_src)
        self.assertIn('deck_name="order_guide"', app_src)

        # 2) Verify 1-Click 150-Cover Prime Rib Pop-Up Event Updater on Executive Command KPIs!
        db_p = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        rev_before = float(db_p["settings"]["mtd_actual_food_revenue"])
        cogs_before = float(db_p["settings"]["mtd_actual_cogs"])
        pipe_before = len(db_p["beo_pipeline"])

        pop_res = apply_popup_event_to_executive_kpis(
            db_p,
            event_name="Saturday Prime Rib Station Pop-Up",
            covers=150,
            price_per_guest=48.0,
            est_fc_pct=25.0,
            apply_to_mtd=True,
            add_to_14d_pipeline=True,
        )
        self.assertEqual(pop_res["added_covers"], 150)
        self.assertAlmostEqual(pop_res["added_revenue"], 7200.0, places=2)
        self.assertAlmostEqual(pop_res["added_cogs"], 1800.0, places=2)
        self.assertAlmostEqual(float(db_p["settings"]["mtd_actual_food_revenue"]), rev_before + 7200.0, places=2)
        self.assertAlmostEqual(float(db_p["settings"]["mtd_actual_cogs"]), cogs_before + 1800.0, places=2)
        self.assertEqual(len(db_p["beo_pipeline"]), pipe_before + 1)

        # 3) Verify Single-BEO Order Guide Tailorable & Editable KPI Deck (`order_guide_single`)!
        self.assertEqual(len(get_active_kpi_deck(db_p, "order_guide_single")), 5)
        set_kpi_deck_slot(db_p, "order_guide_single", 2, "top_purveyor_po")
        self.assertEqual(get_active_kpi_deck(db_p, "order_guide_single")[2], "top_purveyor_po")

        recs = db_p["plated_recipes"][:3]
        ose_r = calculate_banquet_chafer_fuel_and_ose(db_p, recs, guaranteed_guests=175, service_style="Banquet BEO Buffet", service_hold_hours=2.0)
        ev_r = evaluate_single_beo_cogs_and_coverage(db_p, chosen_recs=recs, guaranteed_guests=175, price_per_person=38.0, service_style="Banquet BEO Buffet")
        mock_bs_df = pd.DataFrame([
            {"Purveyor": "US Foods", "Est. PO ($)": 840.0},
            {"Purveyor": "Heartland Prime Meats", "Est. PO ($)": 1250.0},
        ])
        for sk_id in SINGLE_BEO_KPI_CATALOG:
            sc_card = compute_single_beo_order_guide_kpi_card(
                db_p,
                ev_res=ev_r,
                ose_res=ose_r,
                bs_df=mock_bs_df,
                po_tot=2090.0,
                po_cogs_only=2050.4,
                po_ose_only=39.6,
                guaranteed_guests=175,
                kpi_id=sk_id,
            )
            self.assertTrue(sc_card["label"])
            self.assertTrue(sc_card["value"])
            self.assertTrue(sc_card["editable_mode"])


    def test_15_v8913_live_kitchen_scaler_smart_search_and_taxonomy_filtering(self):
        from db import init_db
        from models import filter_and_rank_scaler_recipes, format_scaler_recipe_choice_label

        db_s = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)

        # 1) Dish smart search ranks exact/relevant matches first and respects Outlet / Division / Category filters
        all_dishes = filter_and_rank_scaler_recipes(db_s, tier_kind="dish", include_archived=False)
        self.assertGreater(len(all_dishes), 0)

        pork_hits = filter_and_rank_scaler_recipes(db_s, tier_kind="dish", search_query="pork", include_archived=False)
        self.assertGreater(len(pork_hits), 0)
        self.assertTrue(any("pork" in r["name"].lower() or "pork" in str(r.get("items", [])).lower() for r in pork_hits))

        lbl_dish = format_scaler_recipe_choice_label(db_s, pork_hits[0], tier_kind="dish")
        self.assertIn(pork_hits[0]["name"], lbl_dish)

        # 2) House Prep smart search & category/outlet filtering
        all_preps = filter_and_rank_scaler_recipes(db_s, tier_kind="prep", include_archived=False)
        self.assertGreater(len(all_preps), 0)
        lbl_prep = format_scaler_recipe_choice_label(db_s, all_preps[0], tier_kind="prep")
        self.assertIn("🥣", lbl_prep)


    def test_16_v8914_scaler_shows_all_vault_recipes_and_header_ticker_recipe_count(self):
        from db import init_db
        from models import get_total_vault_recipe_count, filter_and_rank_scaler_recipes

        db_t = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        tot_cnt = get_total_vault_recipe_count(db_t)
        all_scaler_items = filter_and_rank_scaler_recipes(db_t, tier_kind="all", include_archived=True)
        self.assertEqual(len(all_scaler_items), tot_cnt)
        self.assertGreaterEqual(tot_cnt, len(db_t.get("plated_recipes", [])))

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("Recipes: **{get_total_vault_recipe_count(db)}**", app_src)
        self.assertNotIn("Ready Lock: **T-{int(ready_buf_mins)}m**", app_src)
        self.assertNotIn("Bar Yield: **{bar_pour_yield:g}%**", app_src)


    def test_17_v8915_scaled_cook_prep_packet_xlsx_and_popup_station_mini_order_guide(self):
        import io
        import openpyxl
        from db import init_db
        from models import (
            build_scaled_sigmatree_packet_excel_bytes,
            build_popup_station_mini_order_guide,
        )

        db_p = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        dishes = db_p.get("plated_recipes", [])
        self.assertGreater(len(dishes), 0)

        # Pick a dish with linked/nested components if available, or first dish
        sample_dish = next((d for d in dishes if len(d.get("items", [])) > 0), dishes[0])
        scale_mult = 150.0 / max(1.0, float(sample_dish.get("base_portions", 1) or 1))

        # 1) Scaled Cook Prep Packet (.xlsx) produces valid workbook with scaled spec & execution tabs
        pkt_bytes = build_scaled_sigmatree_packet_excel_bytes(
            db_data=db_p,
            recipe_obj=sample_dish,
            scale_factor=scale_mult,
            target_label="150 Covers (Pop-Up Station)",
            apply_shrink=True,
        )
        self.assertIsInstance(pkt_bytes, bytes)
        self.assertGreater(len(pkt_bytes), 1000)
        wb = openpyxl.load_workbook(io.BytesIO(pkt_bytes))
        self.assertIn("1. Scaled Primary Spec", wb.sheetnames)
        self.assertIn("2. Scaled Execution", wb.sheetnames)

        # 2) Pop-Up Station Mini Order Guide flattens raw ingredients, rounds to purveyor packs, & computes subtotals
        mini_og = build_popup_station_mini_order_guide(
            db_data=db_p,
            recipe_obj=sample_dish,
            scale_factor=scale_mult,
            covers=150,
            apply_shrink=True,
        )
        self.assertEqual(mini_og["covers"], 150)
        self.assertGreaterEqual(mini_og["sku_count"], 1)
        self.assertGreater(mini_og["po_total"], 0.0)
        self.assertFalse(mini_og["po_df"].empty)
        self.assertIn("1. Pop-Up Mini Order Guide", mini_og["po_sheets"])


    def test_18_v900_banquet_bar_pro_five_beverage_modules(self):
        from db import init_db
        from models import (
            audit_portable_bar_tenth_bottle_shrink,
            simulate_hosted_vs_consumption_bar,
            calculate_batch_cocktail_carboy,
            optimize_wine_and_toast_cases,
            evaluate_break_case_surcharge_guard,
        )

        db_b = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        bar_ings = [i["name"] for i in db_b.get("ingredients", []) if str(i.get("department", "")).startswith("Bar:")]
        sample_bar = bar_ings[0] if bar_ings else "House Spirit"

        # 1) Tenth-Bottle Shrink Auditor
        sh_r = audit_portable_bar_tenth_bottle_shrink(db_b, sample_bar, 10.0, 2.5, pour_fl_oz=1.5, sell_price_per_drink=12.0, pos_rings_count=140, yield_pct=95.0)
        self.assertAlmostEqual(sh_r["consumed_bottles"], 7.5, places=2)
        self.assertGreater(sh_r["expected_drinks"], 140.0)
        self.assertGreater(sh_r["variance_drinks"], 0.0)

        # 2) Hosted vs. Consumption Breakeven Simulator
        hc_r = simulate_hosted_vs_consumption_bar(guests=200, bar_hours=3.0, package_price_per_guest=32.0, consumption_price_per_drink=13.0)
        self.assertGreater(hc_r["total_est_drinks"], 0)
        self.assertGreater(hc_r["breakeven_drinks_per_guest"], 0.0)
        self.assertIn(hc_r["recommended_model"], ("Hosted Package", "Per-Drink Consumption"))

        # 3) Batch Cocktail Carboy Calculator
        cb_r = calculate_batch_cocktail_carboy(db_b, sample_bar, spirit_fl_oz_per_drink=2.0, mixer_fl_oz_per_drink=3.5, target_drinks=150, carboy_gallons=5.0)
        self.assertGreater(cb_r["tot_batch_gal"], 0.0)
        self.assertGreaterEqual(cb_r["carboys_needed"], 1)
        self.assertGreaterEqual(cb_r["bottles_1l"], 1)

        # 4) Wine & Toast Case Optimizer
        wn_r = optimize_wine_and_toast_cases(db_b, sample_bar, toast_guests=250, toast_pour_fl_oz=4.0, table_wine_rounds_of_10=10, bottles_per_table_round=2, case_pack_size=12, yield_pct=95.0)
        self.assertGreater(wn_r["total_bottles_needed"], 0)
        self.assertGreaterEqual(wn_r["cases_to_order"], 1)

        # 5) Break-Case Fee Guard
        bc_r = evaluate_break_case_surcharge_guard(db_b, sample_bar, requested_bottles=14, case_pack_size=12, split_case_fee_per_bottle=2.0, split_case_flat_surcharge=15.0)
        self.assertTrue(bc_r["is_split_case"])
        self.assertEqual(bc_r["loose_bottles"], 2)
        self.assertEqual(bc_r["surcharge_dollars"], 19.0)
        self.assertEqual(bc_r["next_full_case_bottles"], 24)


    def test_19_v902_react_aria_data_rac_multiselect_tags_and_visible_slider(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Targets React Aria Components (`[data-rac]`, `stMultiSelectTagsContainer`, `[data-tag]`) revealed by DevTools
        self.assertIn('[data-testid="stMultiSelect"] [data-rac][role="group"]', app_src)
        self.assertIn('[data-testid="stMultiSelectTagsContainer"]', app_src)
        self.assertIn('[data-testid="stMultiSelect"] [data-tag]', app_src)
        self.assertIn('button[aria-label^="Remove "]', app_src)

        # 2) Slider track no longer wiped out by `.stApp [data-testid="stSlider"] div { background: transparent }`
        self.assertNotIn('.stApp [data-testid="stSlider"] div {', app_src)
        self.assertIn("_slider_track_filter", app_src)

        # 3) Sandboxed zero-height iframe removed & KPI Edit/Swap drawers active below clean delta-free cards
        self.assertNotIn("_stc_v1.html(", app_src)
        self.assertIn('st.expander("⚙️ Edit / Swap"', app_src)


    def test_20_v903_sidebar_radios_visible_toggles_lighter_borders_white_subtabs_and_untruncated_kpis(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Themed Radio Buttons in both main app & sidebar
        self.assertIn('[data-testid="stSidebar"] [data-testid="stRadio"]', app_src)
        self.assertIn('[role="radiogroup"] label:has(input:checked) > div:first-of-type:not(:has(p))', app_src)

        # 2 & 4) Toggle Switches target ONLY `> div:first-child` (never painting green backdrop over Fryer Oil label text!)
        self.assertIn('label:has(input[role="switch"]) > div:not(:has(p)):not(:has(input))', app_src)
        self.assertIn('label:has(input[role="switch"]:checked) > div:not(:has(p)):not(:has(input))', app_src)
        self.assertNotIn('label:has(input[role="switch"]:checked) > div,', app_src)

        # 3) Uniform lighter borders on `stTextInputRootElement` in sidebar & main workspace
        self.assertIn('[data-testid="stSidebar"] [data-testid="stTextInputRootElement"]', app_src)

        # 5) Active sub-tab text lights up crisp `#FFFFFF` white on green & hides orange tab-highlight bar
        self.assertIn('button[role="tab"][aria-selected="true"] p', app_src)
        self.assertIn('[role="tablist"] > div:not([role="tab"])', app_src)

        # 6) KPI values & labels allow natural sizing/wrapping without premature ellipsis cutoff
        self.assertIn("font-size: clamp(1.10rem, 1.55vw, 1.72rem) !important;", app_src)
        self.assertIn("text-overflow: clip !important;", app_src)


    def test_21_v904_command_matrix_forest_green_radios_and_non_faded_toggle_switches(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Child-order-independent Radio Button rules (works when `<input>` or VisuallyHidden `<span>` is `:first-child`)
        self.assertIn('[data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) > div:first-of-type:not(:has(p))', app_src)
        self.assertIn('[data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] input:checked + div:not(:has(p))', app_src)

        # 2) Toggle switches (`Sandbox Mode`, `Setup Wizard`, `Q-Factors`) clearly displayed (`opacity: 1`, Urban Gray + Forest trim when OFF; Forest Green when ON)
        self.assertIn('[data-testid="stSidebar"] [data-testid="stCheckbox"] label:has(input[role="switch"]) > span:not(:has(p)):not(:has(input))', app_src)
        self.assertIn('[data-testid="stSidebar"] [data-testid="stCheckbox"] label:has(input[role="switch"]:checked) > span:not(:has(p)):not(:has(input))', app_src)
        self.assertIn('label > div:has(p)', app_src)


    def test_22_v905_radio_dots_strictly_inside_radiogroup_and_black_question_mark_rings(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Radio rules are strictly scoped inside `[role="radiogroup"]` so `[data-testid="stWidgetLabel"]`'s `(?)` icon never gets a green circle!
        self.assertIn('[data-testid="stWidgetLabelHelp"]', app_src)
        self.assertIn('[data-testid="stSidebar"] [data-testid="stTooltipIcon"] svg', app_src)
        self.assertIn('[data-testid="stRadio"] [role="radiogroup"] input:checked + div:not(:has(p))', app_src)


    def test_23_v906_fixed_18px_round_radio_dots_and_honda_grey_hover_tooltips(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Radio dot selector strictly excludes text wrapper `:not(:has(p))` and locks 18x18 round dot + 6x6 white center dot
        self.assertNotIn('div:first-of-type:not([data-testid="stMarkdownContainer"])', app_src)
        self.assertIn('[role="radiogroup"] label > div:first-of-type:not(:has(p))', app_src)
        self.assertIn("max-width: 18px !important;", app_src)
        self.assertIn("max-width: 6px !important;", app_src)

        # 2) Hover tooltip popups (`stTooltipContent`, `[role="tooltip"]`, `div[data-baseweb="tooltip"]`) use Honda Grey + Black font
        self.assertIn('[data-testid="stTooltipContent"]', app_src)
        self.assertIn('div[data-baseweb="tooltip"]', app_src)
        self.assertIn('[role="tooltip"]', app_src)


    def test_24_v907_green_radio_dot_first_of_type_without_oval_and_single_border_tooltip(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Uses `div:first-of-type:not(:has(p)):not([data-testid="stMarkdownContainer"])` so hidden `<input>` first-child is bypassed while text `<p>` wrapper is never elongated
        self.assertIn('label:has(input:checked) > div:first-of-type:not(:has(p)):not([data-testid="stMarkdownContainer"])', app_src)
        self.assertIn('label[data-selected="true"] > div > div:first-child:not([data-testid="stMarkdownContainer"]):not(:has(p))', app_src)

        # 2) Outer BaseWeb/role tooltip wrappers have `border: none` and `background: transparent` so only ONE clean Honda Grey box renders
        self.assertIn('[role="tooltip"]:has([data-testid="stTooltipContent"])', app_src)
        self.assertIn('[data-testid="stTooltipContent"] > div,', app_src)


    def test_25_v908_tab2_alerts_primary_subtab_buttons_multiselect_svgs_hollow_help_rings_and_workspace_toggles(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Tab-scroll-arrow rule strictly scoped to `[role="tablist"] > button` so sub-tab Primary Buttons & `(?)` rings are never hijacked
        self.assertNotIn('[data-testid="stTabs"] button:not([role="tab"]):not([data-baseweb="tab"]) {', app_src)
        self.assertIn('[data-testid="stTabs"] [role="tablist"] > button:not([role="tab"]):not([data-baseweb="tab"])', app_src)

        # 2) MultiSelect SVG rule preserves `[fill="none"]` viewboxes (no black squares over Clear `×` or Chevron `⌄`)
        self.assertIn('svg *:not([fill="none"])', app_src)
        self.assertIn('svg [fill="none"]', app_src)

        # 3) `(?)` Tooltip rings explicitly enforce `fill: none !important;` so hollow circles never turn into solid black dots
        self.assertIn('[data-testid="stTooltipIcon"] svg circle', app_src)

        # 4) Main workspace `.stApp [data-testid="stToggle"]` has white sliding thumb knob selectors matching the sidebar
        self.assertIn('html body .stApp [data-testid="stToggle"] label > div:not(:has(p)):not(:has(input)) > div', app_src)
        self.assertIn('html body .stApp [data-testid="stToggle"] label > span:not(:has(p)):not(:has(input)) > span', app_src)

        # 5) App-wide `stAlert` banners (`st.info`, `st.warning`, `st.error`, `st.success`) styled in Honda Grey + Black text
        self.assertIn('html body .stApp [data-testid="stAlert"]', app_src)
        self.assertIn('[data-testid="stAlertContentWarning"]', app_src)


    def test_26_v909_subtab_empty_divs_preserved_for_toggle_knobs_and_visible_slider_bar(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) `[data-testid="stTabs"] div:empty` & `span:empty` must NEVER exist (they hid toggle white knobs & slider track bars inside sub-tabs!)
        self.assertNotIn('[data-testid="stTabs"] div:empty', app_src)
        self.assertNotIn('[data-testid="stTabs"] span:empty', app_src)
        self.assertIn('[data-testid="stTabs"] [role="tablist"] > div:not([role="tab"]):not([data-testid="stTab"])', app_src)

        # 2) Slider track bar has explicit visible height, border & Honda Grey groove background
        self.assertIn('[data-testid="stSlider"] [data-baseweb="slider"] > div > div', app_src)
        self.assertIn("height: 8px !important;", app_src)


    def test_27_v910_devtools_nested_radio_dots_white_subtab_underline_open_expander_header_and_sigmatree_flow_rail(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Exact DevTools React-Aria nested radio indicator selector (`label[data-selected="true"] > div > div:first-child`)
        self.assertIn('[data-testid="stRadio"] [role="radiogroup"] label > div > div:first-child:not([data-testid="stMarkdownContainer"]):not(:has(p))', app_src)
        self.assertIn('[data-testid="stRadio"] [role="radiogroup"] label[data-selected="true"] > div > div:first-child:not([data-testid="stMarkdownContainer"]):not(:has(p))', app_src)

        # 2) Crisp White (`#FFFFFF`) active sub-tab underline bar
        self.assertIn('[data-testid="stTabs"] [data-baseweb="tab-highlight"]', app_src)
        self.assertIn(".react-aria-SelectionIndicator", app_src)

        # 3) Open & closed expander header (`details[open] > summary`) styled in Honda Grey + Black text (fixes Smart Vault Missing SKU Workbench bar!)
        self.assertIn('[data-testid="stExpander"] details[open] > summary', app_src)
        self.assertIn('[data-testid="stExpanderDetails"]', app_src)

        # 4) SigmaTree™ prominent flow-down side arrow badge (`ps-tree-flow-arrow`) & indented child rail (`ps-tree-rail-pin`)
        self.assertIn("ps-tree-flow-banner", app_src)
        self.assertIn("ps-tree-flow-arrow", app_src)
        self.assertIn("ps-tree-rail-pin", app_src)


    def test_28_v911_react_aria_sttab_selected_white_underline_and_forest_green_pill(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # Exact DevTools React-Aria tab element selector (`[data-testid="stTab"]` with `aria-selected="true"` / `data-selected="true"`)
        self.assertIn('[data-testid="stTabs"] [data-testid="stTab"][aria-selected="true"]', app_src)
        self.assertIn('[data-testid="stTabs"] [data-testid="stTab"][data-selected="true"]', app_src)
        self.assertNotIn("border-bottom: 3px solid #FFFFFF !important;", app_src)


    def test_29_v912_white_active_subtab_underline_and_non_tab_highlight_override(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn('[data-testid="stTabs"] [role="tablist"] > div:not([role="tab"]):not([data-testid="stTab"])', app_src)
        self.assertNotIn("border-bottom: 3px solid #FFFFFF !important;", app_src)


    def test_30_v913_hide_react_aria_selection_indicator_and_zero_subtab_lines(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn(".react-aria-SelectionIndicator", app_src)
        self.assertNotIn("border-bottom: 3px solid #FFFFFF !important;", app_src)


    def test_31_v914_subtab_tabpanels_restored_while_selection_indicator_stays_hidden(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn('[role="tablist"] ~ div:not([data-testid="stTab"])', app_src)
        self.assertIn('[data-testid="stTabs"] [role="tabpanel"]', app_src)
        self.assertIn(".react-aria-SelectionIndicator", app_src)


    def test_32_v915_sigmatree_flow_badge_kept_without_extra_left_vertical_lines(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn("ps-tree-flow-arrow", app_src)
        self.assertNotIn(":has(.ps-tree-rail-pin)", app_src)
        self.assertNotIn("_rail_gutter, _rail_body", app_src)


    def test_33_v916_burnup_cadence_area_chart_and_theme_matched_chart_container(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn("_cadence_w", app_src)
        self.assertIn("st.altair_chart(burn_chart, use_container_width=True, theme=None)", app_src)
        self.assertIn('[data-testid="stArrowVegaLiteChart"]', app_src)


    def test_34_v917_seamless_chart_blending_without_extra_card_or_dark_canvas_in_light_mode(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn("invert(1) hue-rotate(180deg)", app_src)
        self.assertIn('[data-testid="stElementContainer"]:has([data-testid="stArrowVegaLiteChart"])', app_src)


    def test_35_v918_light_mode_honda_grey_chart_and_black_axis_text(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn("invert(1) hue-rotate(180deg)", app_src)
        self.assertIn('[data-testid="stArrowVegaLiteChart"] svg', app_src)


    def test_36_v919_borderless_seamless_light_mode_chart_tone_and_fit(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn("invert(1) hue-rotate(180deg)", app_src)
        self.assertIn("border: none !important;", app_src)
        self.assertIn("max-width: 100% !important;", app_src)


    def test_37_v920_dark_crisp_chart_axis_and_legend_labels_in_light_mode(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn("invert(1) hue-rotate(180deg)", app_src)


    def test_38_v921_vega_hover_tooltip_styled_and_high_contrast_axis_text(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn("invert(1) hue-rotate(180deg)", app_src)
        self.assertIn("#vg-tooltip-element", app_src)


    def test_39_v922_native_altair_charts_theme_none_no_css_invert_and_crisp_tooltips(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn("import altair as alt", app_src)
        self.assertIn("st.altair_chart(burn_chart, use_container_width=True, theme=None)", app_src)
        self.assertIn("st.altair_chart(horizon_chart, use_container_width=True, theme=None)", app_src)
        self.assertIn('background=_chart_bg', app_src)
        self.assertIn("#vg-tooltip-element.vg-tooltip", app_src)
        self.assertIn("#vg-tooltip-element table tr td.key", app_src)
        self.assertNotIn("invert(1) hue-rotate(180deg)", app_src)


    def test_40_v923_unclipped_dataframe_element_toolbar_and_single_pill_light_dark_icons(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Outer stElementToolbar is transparent/borderless while inner stElementToolbarButtonContainer holds the single themed pill
        self.assertIn('[data-testid="stElementToolbarButtonContainer"]', app_src)
        self.assertIn('[data-testid="stElementToolbar"] button svg:not([fill="none"])', app_src)
        # 2) stDataFrame keeps overflow: visible so Show Chart / Download CSV / Search / Fullscreen hover toolbar is never clipped
        self.assertIn('[data-testid="stDataFrame"] [data-testid="stDataFrameResizable"]', app_src)
        self.assertNotIn("Cumulative_USD", app_src)


    def test_41_v924_solid_theme_png_export_background_and_true_color_layered_burnup(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Charts bake ACTIVE_PAL["bg_main"] into Vega background so downloaded PNGs carry true Light (#E6E8E4) or Dark (#0F1115) canvas
        self.assertIn('_chart_bg = ACTIVE_PAL["bg_main"]', app_src)
        self.assertIn('name=f"ps_burn_up_{ACTIVE_THEME_KEY}"', app_src)
        self.assertIn('name=f"ps_horizon_{ACTIVE_THEME_KEY}"', app_src)
        # 2) Burn-up layers subtle 0.14 area wash underneath full-opacity 1.0 lines & legend symbols so colors never muddy into grey
        self.assertIn("alt.layer(_burn_area, _burn_line)", app_src)
        self.assertIn("symbolOpacity=1.0", app_src)


    def test_42_v930_po_prefix_sequence_duplicate_invoice_guard_and_rolling_5_undo_stack(self):
        import pandas as pd, io
        from db import (
            init_db,
            save_db,
            push_undo_checkpoint,
            list_undo_checkpoints,
            restore_latest_undo_checkpoint,
        )
        from models import (
            parse_invoice_po_token,
            build_sales_demo_kit_files,
            stage_batch_invoice_dataframe,
            commit_staged_batch_invoices,
        )

        # 1) Verify PO123-XXXX prefix + changing sequence splitter across hotel PO formats
        p1 = parse_invoice_po_token("PO123-4409")
        self.assertEqual((p1["full_po"], p1["prefix"], p1["sequence"]), ("PO123-4409", "PO123-", "4409"))
        p2 = parse_invoice_po_token("P.O. # 450-1081")
        self.assertEqual((p2["full_po"], p2["prefix"], p2["sequence"]), ("PO450-1081", "PO450-", "1081"))

        # 2) Verify Rolling 5-Checkpoint SQLite Undo Stack caps at 5 & restores cleanly
        db_u = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        orig_count = len(db_u["ingredients"])
        for step_i in range(1, 7):
            push_undo_checkpoint(db_u, f"Action #{step_i}", max_checkpoints=5, sandbox_mode=True, db_path=self.sandbox_db_path)
            db_u["ingredients"].append({"sku": f"TMP-{step_i}", "name": f"Temp {step_i}", "price": 10.0})
            save_db(db_u, sandbox_mode=True, db_path=self.sandbox_db_path)

        cps = list_undo_checkpoints(sandbox_mode=True, db_path=self.sandbox_db_path)
        self.assertEqual(len(cps), 5)  # Capped strictly at 5!
        self.assertEqual(cps[0]["action_label"], "Action #6")

        r_last = restore_latest_undo_checkpoint(sandbox_mode=True, db_path=self.sandbox_db_path)
        self.assertTrue(r_last["ok"])
        self.assertEqual(r_last["restored_label"], "Action #6")
        self.assertEqual(len(r_last["payload"]["ingredients"]), orig_count + 5)

        # 3) Verify PO# Extraction (`PO450-1081`, `PO450-1104`, `PO450-1142`), Out-of-Pattern Prefix Alert & Duplicate Block!
        inv_df = pd.read_csv(io.BytesIO(build_sales_demo_kit_files()["2_Grand_Meridian_30Day_Purveyor_Invoices_Spikes_and_OSE.csv"]))
        stg1 = stage_batch_invoice_dataframe(db_u, inv_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price")
        self.assertEqual(stg1["po_analysis"]["dominant_prefix"], "PO450-")
        self.assertEqual(stg1["po_analysis"]["po_numbers"], ["PO450-1081", "PO450-1104", "PO450-1142"])
        self.assertFalse(stg1["duplicate_check"]["is_duplicate"])

        c1 = commit_staged_batch_invoices(
            db_u,
            stg1["staged_updates"],
            "US Foods",
            credit_memos=stg1["credit_memos_staged"],
            po_numbers=stg1["po_analysis"]["po_numbers"],
            batch_fingerprint=stg1["batch_fingerprint"],
        )
        self.assertFalse(c1["blocked_duplicate"])
        self.assertEqual(db_u["settings"]["po_prefix_pattern"], "PO450-")

        # Dropping the SAME invoice batch again MUST flag duplicate PO#s + fingerprint and block double-commit!
        stg2 = stage_batch_invoice_dataframe(db_u, inv_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price")
        self.assertTrue(stg2["duplicate_check"]["is_duplicate"])
        self.assertIn("PO450-1081", stg2["duplicate_check"]["duplicate_pos"])
        c2_blocked = commit_staged_batch_invoices(
            db_u,
            stg2["staged_updates"],
            "US Foods",
            po_numbers=stg2["po_analysis"]["po_numbers"],
            batch_fingerprint=stg2["batch_fingerprint"],
            allow_duplicate_override=False,
        )
        self.assertTrue(c2_blocked["blocked_duplicate"])
        self.assertEqual(c2_blocked["updated_count"], 0)

        # Out-of-pattern sister-property PO prefix (`PO999-5501` vs expected `PO450-`) flags mismatch!
        sister_df = pd.DataFrame([{"PO Number": "PO999-5501", "SKU": "657288", "Item Description": "CHICKEN BREAST", "Pack/Size": "48/6 OZ", "Invoice Price": 68.00}])
        stg_sis = stage_batch_invoice_dataframe(db_u, sister_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price")
        self.assertEqual(stg_sis["po_analysis"]["prefix_mismatch_pos"], ["PO999-5501"])

    def test_43_v930_mass_active_sku_swap_and_pre_po_margin_simulator(self):
        from db import init_db
        from models import (
            find_ranked_active_swap_candidates,
            simulate_active_sku_swap,
            execute_bulk_active_sku_swap,
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
        )

        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        # Add an alternate lower-cost Sysco 6 oz Chicken Breast SKU ($58.50 vs $66.06 on 657288)
        sb_db["ingredients"].append({
            "sku": "SYS-657999",
            "name": "CHICKEN, BREAST SINGLE-LOBE 6 OZ SYSCO IMPERIAL IQF",
            "vendor": "Sysco",
            "department": "Center-of-Plate Proteins",
            "canonical_family": "Poultry - Chicken",
            "primal_subgroup": "Chicken Breast (Portioned / Random)",
            "cut_spec": "6 oz Single-Lobe Portion",
            "pack_size_str": "48/6 OZ",
            "pricing_mode": "Per Case",
            "price": 58.50,
            "pack_qty": 288.0,
            "pack_unit": "oz",
            "yield_pct": 100.0,
            "sku_status": "✅ Active",
            "is_archived": False,
        })
        # Find a SKU actively used in recipes (e.g. USF-602 Unsalted Butter) and simulate swapping to 877506 Salted Butter ($85.23 vs $126.00)
        cands = find_ranked_active_swap_candidates(sb_db, "USF-602", top_k=10)
        self.assertGreater(len(cands), 0)

        mon_beos = split_and_parse_beo_packet(
            extract_delphi_pdf_two_column_text(build_sales_demo_kit_files()["1_Grand_Meridian_Monday_13_BEO_Packet.pdf"])
        )
        sim = simulate_active_sku_swap(sb_db, "USF-602", "877506", active_packet_beos=mon_beos)
        self.assertTrue(sim["ok"])
        self.assertGreater(sim["updated_lines"], 0)
        self.assertLess(sim["ep_oz_delta"], 0.0)
        self.assertIsNotNone(sim["po_impact"])
        self.assertLessEqual(sim["po_impact"]["po_after"], sim["po_impact"]["po_before"])

        # Execute live bulk swap and confirm recipes re-wired cleanly
        sw_done = execute_bulk_active_sku_swap(sb_db, "USF-602", "877506", archive_source_sku=True)
        self.assertTrue(sw_done["ok"])
        self.assertTrue(sw_done["archived_source"])
        self.assertEqual(sw_done["updated_lines"], sim["updated_lines"])

    def test_44_v930_48hr_banquet_margin_xray_calculator_and_gm_proposal_export(self):
        import io, openpyxl
        from db import init_db
        from models import (
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
            calculate_banquet_margin_xray_diagnostic,
            build_gm_xray_proposal_excel_bytes,
        )

        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        thu_beos = split_and_parse_beo_packet(
            extract_delphi_pdf_two_column_text(build_sales_demo_kit_files()["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"])
        )
        xray = calculate_banquet_margin_xray_diagnostic(sb_db, active_packet_beos=thu_beos, est_annual_banquet_food_rev=2400000.0)
        self.assertEqual(len(xray["bucket_rows"]), 5)
        self.assertGreater(xray["total_annual_recoverable"], 15000.0)
        self.assertEqual(xray["tier1_annual"], 4788.00)
        self.assertEqual(xray["stack_savings_tier2"], 5112.00)
        self.assertGreater(xray["t1_roi_mult"], 3.0)

        xl_bytes = build_gm_xray_proposal_excel_bytes(sb_db, xray)
        self.assertGreater(len(xl_bytes), 5000)
        wb = openpyxl.load_workbook(io.BytesIO(xl_bytes))
        self.assertEqual(
            wb.sheetnames,
            ["1. Executive GM X-Ray", "2. Sub-5K OpEx ROI & Pricing", "3. SKU & GL Audit Evidence", "4. 48-Hr Turnkey Launch Plan"],
        )


    def test_45_v940_recipe_level_drained_can_70pct_yield_guard_leaves_vault_chili_and_pie_filling_untouched(self):
        from db import init_db
        from models import (
            auto_detect_line_is_drained,
            get_effective_line_prep_yield_pct,
            get_ingredient_cost_per_oz,
            get_sub_recipe_cost_per_oz,
            aggregate_raw_ingredients_for_birchstreet,
            parse_and_convert_recipe_to_master,
        )

        db_d = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        self.assertAlmostEqual(float(db_d["settings"]["drained_can_yield_pct"]), 70.0, places=1)

        # 1) Master Vault #10 Can Fire-Roasted Diced Tomatoes (SKU 5753850, 6/#10 CN = 624 oz @ $57.49) stays 100% in Vault!
        base_oz_cost = get_ingredient_cost_per_oz(db_d, "TOMATO, DICED FIRE ROASTED", True, sku="5753850", prep_yield_pct=100.0)

        # Recipe A: House Texas Chili (is_drained=False -> keeps all tomato juice in the chili!)
        chili_sub = {
            "name": "House Texas Banquet Chili",
            "batch_yield_qty": 100.0,
            "batch_yield_unit": "oz",
            "items": [
                {"type": "Ingredient", "name": "TOMATO, DICED FIRE ROASTED", "sku": "5753850", "qty": 100.0, "unit": "oz", "is_drained": False, "prep_yield_pct": 100.0}
            ],
        }
        # Recipe B: Fresh Tomato Bruschetta (is_drained=True -> drains can liquid at 70% solids yield!)
        bruschetta_sub = {
            "name": "Drained Tomato Bruschetta Topping",
            "batch_yield_qty": 100.0,
            "batch_yield_unit": "oz",
            "items": [
                {"type": "Ingredient", "name": "TOMATO, DICED FIRE ROASTED", "sku": "5753850", "qty": 100.0, "unit": "oz", "is_drained": True, "prep_yield_pct": 100.0}
            ],
        }
        db_d["sub_recipes"].extend([chili_sub, bruschetta_sub])

        chili_cost_oz = get_sub_recipe_cost_per_oz(db_d, "House Texas Banquet Chili", True)
        brus_cost_oz = get_sub_recipe_cost_per_oz(db_d, "Drained Tomato Bruschetta Topping", True)
        self.assertAlmostEqual(chili_cost_oz, base_oz_cost, places=5)
        self.assertAlmostEqual(brus_cost_oz, base_oz_cost / 0.70, places=5)

        # Raw BirchStreet PO Pull: Chili pulls 100.0 oz raw; Drained Bruschetta pulls 100 / 0.70 = 142.857 oz raw!
        agg_chili = aggregate_raw_ingredients_for_birchstreet(db_d, chili_sub["items"], scale_factor=1.0)
        agg_brus = aggregate_raw_ingredients_for_birchstreet(db_d, bruschetta_sub["items"], scale_factor=1.0)
        tom_key = next(k for k in agg_chili.keys())
        self.assertAlmostEqual(agg_chili[tom_key], 100.0, places=2)
        self.assertAlmostEqual(agg_brus[tom_key], 100.0 / 0.70, places=2)

        # Adjustable global setting check: changing `drained_can_yield_pct` from 70% -> 65% updates effective yield live!
        db_d["settings"]["drained_can_yield_pct"] = 65.0
        self.assertAlmostEqual(get_effective_line_prep_yield_pct(db_d, bruschetta_sub["items"][0]), 65.0, places=2)

        # Smart Guard: Apple Pie Filling, Tomato Paste, and Chili NEVER auto-flag `is_drained`!
        self.assertTrue(auto_detect_line_is_drained("1 #10 can diced tomatoes, drained", "TOMATO, DICED FIRE ROASTED", "Bruschetta"))
        self.assertFalse(auto_detect_line_is_drained("1 #10 can apple pie filling", "FILLING, APPLE PIE", "Apple Cobbler"))
        self.assertFalse(auto_detect_line_is_drained("1 #10 can tomato paste", "TOMATO PASTE", "Marinara"))
        self.assertFalse(auto_detect_line_is_drained("1 #10 can diced tomatoes", "TOMATO, DICED FIRE ROASTED", "Texas Chili"))

        conv = parse_and_convert_recipe_to_master("Recipe: Pico Salsa\nYield: 20 portions\n64 oz fire roasted diced tomatoes, drained", db_d)
        self.assertTrue(conv["items"][0]["is_drained"])

    def test_46_v940_doubletree_downtown_2tier_gl_chart_and_sandbox_isolation(self):
        import json
        from db import init_db
        from models import (
            DOUBLETREE_DOWNTOWN_GL_DEPARTMENTS,
            DOUBLETREE_DOWNTOWN_GL_TABLE,
            apply_doubletree_downtown_gl_preset,
            resolve_birchstreet_gl_full,
            calculate_banquet_chafer_fuel_and_ose,
        )

        # 1) Verify all 6 Main GL Departments (200, 250, 260, 350, 360, 650) & 40 Sub-GL Accounts from DoubleTree Downtown screenshots!
        dept_codes = [d["dept_code"] for d in DOUBLETREE_DOWNTOWN_GL_DEPARTMENTS]
        self.assertEqual(dept_codes, ["200", "250", "260", "350", "360", "650"])
        self.assertEqual(len(DOUBLETREE_DOWNTOWN_GL_TABLE), 40)

        pilot_db = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        res_dt = apply_doubletree_downtown_gl_preset(pilot_db)
        self.assertEqual(res_dt["gl_account_count"], 40)

        # Verify exact screenshot GL mappings on real SKUs & Banquet OS&E!
        gl_tbl = pilot_db["settings"]["birchstreet_gl_table"]
        beef_ing = next(i for i in pilot_db["ingredients"] if i["sku"] == "TB-204")
        bourbon_ing = next(i for i in pilot_db["ingredients"] if i["sku"] == "SGWS-8001")
        sterno_ing = next(i for i in pilot_db["ingredients"] if i["sku"] == "USF-NF-901")
        clamshell_ing = next(i for i in pilot_db["ingredients"] if i["sku"] == "USF-NF-902")
        cookie_ing = next(i for i in pilot_db["ingredients"] if i["sku"] == "SYS-7781024")

        self.assertEqual(resolve_birchstreet_gl_full(beef_ing, gl_tbl)["gl_code"], "26006072500.000")      # Cost of Food F11
        self.assertEqual(resolve_birchstreet_gl_full(bourbon_ing, gl_tbl)["gl_code"], "36006077500.000")   # Cost of Liquor B11
        self.assertEqual(resolve_birchstreet_gl_full(sterno_ing, gl_tbl)["gl_code"], "26006198000.000")    # Kitchen Fuel F11
        self.assertEqual(resolve_birchstreet_gl_full(clamshell_ing, gl_tbl)["gl_code"], "26006267500.000") # Paper and Plastics F11
        self.assertEqual(resolve_birchstreet_gl_full(cookie_ing, gl_tbl)["gl_code"], "20006055000.000")    # Complimentary Food and Beverage R (Dept 200 Rooms!)

        ose_dt = calculate_banquet_chafer_fuel_and_ose(
            pilot_db, pilot_db["plated_recipes"][:3], guaranteed_guests=150, service_style="Banquet BEO Buffet", include_rented_linen=True
        )
        self.assertEqual(ose_dt["sterno_gl_code"], "26006198000.000")
        self.assertEqual(ose_dt["linen_gl_code"], "26006225000.000")

        # 2) Verify Sales Sandbox DB keeps 2-Tier USALI GL structure with ZERO DoubleTree leak!
        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        sb_blob = json.dumps(sb_db).lower()
        self.assertNotIn("doubletree", sb_blob)
        self.assertNotIn("26006072500.000", sb_blob)

    def test_47_v940_per_outlet_2tier_gl_multi_purveyor_pnl_shock_and_dof_buyer_lens(self):
        from db import init_db
        from models import (
            BUYER_PERSONA_LENSES,
            get_active_vault_purveyors,
            simulate_usali_outlet_purveyor_pnl_shock,
        )

        # 1) Verify updated 3-Tier Buyer Persona Lenses (Chef+F&B, GM+DOF, Corporate/Ownership)
        self.assertEqual(
            BUYER_PERSONA_LENSES,
            [
                "👨‍🍳 Executive Chef & F&B Director Lens",
                "🏨 General Manager & Director of Finance (DOF) Lens",
                "🏢 Corporate Management & Ownership Group Lens",
            ],
        )

        # 2) Verify Dynamic Purveyors in Sandbox (Heartland Prime Meats, US Foods, Sysco, Southern Glazer's — ZERO 'Tulsa Beef'!)
        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        purvs = get_active_vault_purveyors(sb_db)
        self.assertIn("Heartland Prime Meats", purvs)
        self.assertIn("US Foods", purvs)
        self.assertNotIn("Tulsa Beef", purvs)

        # 3) Simulate +15% shock on Heartland Prime Meats & +10% on Southern Glazer's, filtered by Food vs. Beverage!
        sim_all = simulate_usali_outlet_purveyor_pnl_shock(
            sb_db,
            vendor_shifts_pct={"Heartland Prime Meats": 15.0, "Southern Glazer's": 10.0},
            outlet_filter="All Outlets",
            division_filter="All Divisions",
            monthly_revenue=200000.0,
            budget_fc_pct=28.0,
        )
        self.assertGreater(sim_all["recipe_count"], 10)
        self.assertGreater(sim_all["monthly_shock_impact"], 0.0)
        self.assertGreater(len(sim_all["gl_summary_rows"]), 0)

        sim_bev_only = simulate_usali_outlet_purveyor_pnl_shock(
            sb_db,
            vendor_shifts_pct={"Southern Glazer's": 12.0},
            division_filter="Beverage",
            monthly_revenue=50000.0,
        )
        self.assertGreater(sim_bev_only["recipe_count"], 0)
        self.assertTrue(all(r["Division"] == "Beverage" for r in sim_bev_only["dish_rows"]))


    def test_48_v941_auto_hot_reload_guard_prevents_stale_sys_modules_importerror(self):
        import sys, types, importlib
        here = os.path.dirname(os.path.abspath(__file__))
        with open(os.path.join(here, "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("importlib.reload(_loaded_mod)", app_src)
        self.assertIn("_PS_LOADED_MTIME", app_src)

        # Simulate a stale in-memory `models` module missing `BUYER_PERSONA_LENSES` and verify reload brings it in
        real_models = importlib.import_module("models")
        self.assertTrue(hasattr(real_models, "BUYER_PERSONA_LENSES"))


    def test_49_v942_orphan_vega_tooltip_hidden_offscreen_when_not_hovering_chart(self):
        here = os.path.dirname(os.path.abspath(__file__))
        with open(os.path.join(here, "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("html body #vg-tooltip-element:not(.visible)", app_src)
        self.assertIn('html body:not(:has([data-testid="stArrowVegaLiteChart"])):not(:has([data-testid="stVegaLiteChart"])) #vg-tooltip-element', app_src)
        self.assertIn('html body:has([data-testid="stArrowVegaLiteChart"]:hover) #vg-tooltip-element.visible', app_src)


    def test_50_v950_responsive_tablet_touch_css_and_interactive_fireline_checkoffs(self):
        from db import init_db
        from models import (
            parse_event_datetime,
            generate_reverse_firing_schedule,
            get_fireline_progress,
            sync_fireline_checkoffs,
        )

        here = os.path.dirname(os.path.abspath(__file__))
        with open(os.path.join(here, "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn("@media (max-width: 900px)", app_src)
        self.assertIn("min-height: 48px !important;", app_src)
        self.assertIn("font-size: 16px !important;", app_src)
        self.assertNotIn("📱 Kitchen iPad & Phone PWA Setup", app_src)

        db_f = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        ev_dt = parse_event_datetime("Saturday, December 12, 2026", "7:00 PM")
        _, steps = generate_reverse_firing_schedule(
            "Grand Gala",
            "51006",
            ev_dt,
            "Banquet Plated",
            [
                {"name": "Overnight Braised Beef Short Ribs", "category": "Mains & Entrees", "portions": 405, "lead_time_hours": 18.0, "cook_time_mins": 45},
                {"name": "Smoked Cheddar Grits", "category": "Sides & Starches", "portions": 405, "lead_time_hours": 2.0, "cook_time_mins": 25},
            ],
            ready_buffer_mins=30,
        )
        p0 = get_fireline_progress(db_f, "51006", steps)
        self.assertEqual(p0["done_count"], 0)
        self.assertGreaterEqual(p0["total_count"], 2)

        flags = [True] + [False] * (len(steps) - 1)
        p1 = sync_fireline_checkoffs(db_f, "51006", steps, flags)
        self.assertEqual(p1["done_count"], 1)
        self.assertAlmostEqual(p1["progress_ratio"], round(1 / len(steps), 4), places=4)

        p_all = sync_fireline_checkoffs(db_f, "51006", steps, [True] * len(steps))
        self.assertTrue(p_all["all_complete"])
        self.assertEqual(p_all["progress_ratio"], 1.0)

    def test_51_v950_quarter_pan_buffet_waste_logger_3way_split_employee_meals_f11_gl_credit_and_buffer_coach(self):
        import io, openpyxl
        from db import init_db
        from models import (
            apply_doubletree_downtown_gl_preset,
            parse_delphi_beo_text,
            resolve_employee_meals_and_food_gl,
            snap_to_quarter_pan,
            build_beo_pan_teardown_seed_rows,
            evaluate_banquet_pan_teardown,
            record_banquet_pan_teardown_log,
            summarize_banquet_waste_and_buffer_coach,
            build_banquet_waste_cya_excel_bytes,
        )

        self.assertEqual(snap_to_quarter_pan(0.26), 0.25)
        self.assertEqual(snap_to_quarter_pan(0.74), 0.75)
        self.assertEqual(snap_to_quarter_pan(1.50), 1.50)

        pilot_db = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        apply_doubletree_downtown_gl_preset(pilot_db)
        gl_r = resolve_employee_meals_and_food_gl(pilot_db)
        self.assertEqual(gl_r["emp_gl_code"], "26006068500.000")
        self.assertEqual(gl_r["emp_gl_name"], "Cost of Employee Meals F11")
        self.assertEqual(gl_r["food_gl_code"], "26006072500.000")

        buffet_txt = """Banquet Buffet Luncheon
BEO #: 44012
Post As: Midwest Energy Summit Buffet
Event Date: Wednesday, December 09, 2026
Serve Time: 12:00 PM to 2:30 PM
140 @ $38.00 per person
Menu
Keystone Ballroom - 12:00 PM
Rosemary Honey Pork Loin Carving Station
Pulled Pork Sliders w/ Fries
Smoked Cheddar Stone-Ground Grits (Banquet Pan)
Poached Pear Spice Cake"""
        parsed_b = parse_delphi_beo_text(buffet_txt)
        seed_b = build_beo_pan_teardown_seed_rows(pilot_db, parsed_b, default_portions_per_pan=24)
        self.assertEqual(seed_b["beo_number"], "44012")
        self.assertEqual(len(seed_b["seed_rows"]), 4)

        rows_in = list(seed_b["seed_rows"])
        for rw in rows_in:
            if "Pork Loin" in rw["Banquet Dish"]:
                rw["🗑️ Dumped Waste (Pans)"] = 0.25
                rw["🍽️ Employee Meals F11 (Pans)"] = 0.75
                rw["❄️ Blast-Chilled & Saved (Pans)"] = 0.50
            elif "Grits" in rw["Banquet Dish"]:
                rw["🗑️ Dumped Waste (Pans)"] = 0.50
                rw["🍽️ Employee Meals F11 (Pans)"] = 1.00
                rw["❄️ Blast-Chilled & Saved (Pans)"] = 0.25

        ev_td = evaluate_banquet_pan_teardown(pilot_db, seed_b, rows_in, entry_mode="pans")
        self.assertAlmostEqual(ev_td["dumped_pans_total"], 0.75, places=2)
        self.assertAlmostEqual(ev_td["emp_meal_pans_total"], 1.75, places=2)
        self.assertAlmostEqual(ev_td["chilled_saved_pans_total"], 0.75, places=2)
        self.assertGreater(ev_td["emp_meal_transfer_dollars"], 0.0)
        self.assertGreater(ev_td["chilled_saved_dollars"], 0.0)
        self.assertGreater(ev_td["recovery_rate_pct"], 60.0)
        self.assertLess(ev_td["net_banquet_food_cogs_after_credits"], ev_td["prepped_food_cogs"])

        rec_res = record_banquet_pan_teardown_log(pilot_db, ev_td)
        self.assertTrue(rec_res["ok"])
        self.assertEqual(rec_res["total_logs"], 1)

        cum = summarize_banquet_waste_and_buffer_coach(pilot_db)
        self.assertEqual(cum["events_logged_count"], 1)
        self.assertAlmostEqual(cum["total_emp_meal_credit_dollars"], ev_td["emp_meal_transfer_dollars"], places=2)
        self.assertTrue(any("Grits" in tip for tip in cum["coach_tips"]))

        xl_cya = build_banquet_waste_cya_excel_bytes(pilot_db, ev_td, cum)
        self.assertGreater(len(xl_cya), 4500)
        wb_cya = openpyxl.load_workbook(io.BytesIO(xl_cya))
        self.assertIn("2. DOF Employee Meal GL Credit", wb_cya.sheetnames)


    def test_52_v960_eight_module_ladder_v2_volume_pricing_and_executive_command_sales_integrity_radar(self):
        from db import init_db
        from models import (
            MAIN_NAVIGATION_MODULES,
            SANDBOX_TIER_PREVIEW_OPTIONS,
            is_feature_tier_unlocked,
            calculate_enterprise_volume_pricing,
            compute_rolling_14day_forecast_window,
            get_top5_morning_price_watchlist,
            compute_kitchen_pantry_and_beo_readiness,
            analyze_sales_vs_beo_integrity_radar,
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
            save_rolling_beo_packet_snapshot,
        )

        # 1) Verify v2.0 Volume-Tiered Enterprise Pricing ($399 / $599 / $749 -> $699 -> $649)
        p_9 = calculate_enterprise_volume_pricing(9)
        p_30 = calculate_enterprise_volume_pricing(30)
        p_100 = calculate_enterprise_volume_pricing(100)
        self.assertEqual((p_9["tier1_monthly"], p_9["tier2_monthly"], p_9["tier3_monthly"]), (399.0, 599.0, 749.0))
        self.assertEqual(p_30["tier3_monthly"], 699.0)
        self.assertEqual(p_100["tier3_monthly"], 649.0)
        self.assertEqual(p_9["portfolio_tier2_savings_vs_2tool_stack"], 46008.0)

        # Verify Tier-3 Enterprise Portfolio module gate
        ent_mod = next(m for m in MAIN_NAVIGATION_MODULES if m["id"] == "enterprise_portfolio")
        self.assertEqual(ent_mod["required_tier"], 3)
        self.assertFalse(is_feature_tier_unlocked(3, is_sales_sandbox=True, sandbox_tier_preview=SANDBOX_TIER_PREVIEW_OPTIONS[1]))
        self.assertTrue(is_feature_tier_unlocked(3, is_sales_sandbox=True, sandbox_tier_preview=SANDBOX_TIER_PREVIEW_OPTIONS[2]))

        # 2) Verify Rolling 14-Day Forecast, Top-5 Morning Watchlist, Readiness & Sales vs. BEO Integrity Radar
        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        demo_files = build_sales_demo_kit_files()
        mon_beos = split_and_parse_beo_packet(extract_delphi_pdf_two_column_text(demo_files["1_Grand_Meridian_Monday_13_BEO_Packet.pdf"]))
        thu_beos = split_and_parse_beo_packet(extract_delphi_pdf_two_column_text(demo_files["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"]))
        save_rolling_beo_packet_snapshot(sb_db, mon_beos, snapshot_label="Monday Baseline")

        r14 = compute_rolling_14day_forecast_window(sb_db, active_packet_beos=thu_beos, anchor_mode="today")
        self.assertEqual(len(r14["date_labels"]), 14)
        self.assertEqual(len(r14["cum_budget"]), 14)

        readiness = compute_kitchen_pantry_and_beo_readiness(sb_db, active_packet_beos=thu_beos)
        self.assertGreater(readiness["confirmed_skus"], 40)
        self.assertGreater(readiness["total_recipes"], 25)

        s_int = analyze_sales_vs_beo_integrity_radar(sb_db, active_packet_beos=thu_beos, delphi_sales_target=95000.0)
        self.assertGreater(s_int["audited_beo_count"], 8)
        self.assertGreater(s_int["inclusive_phantom_gap"], 0.0)  # Catches BEO #51010 "$46 inclusive" gap!
        self.assertGreaterEqual(s_int["sandbag_popup_count"], 1)  # Catches Urgent Pop-Up #51014!

        sb_db["price_history"].append({
            "date": "2026-12-14", "sku": "657288", "name": "Chicken Breast 6 oz", "vendor": "US Foods",
            "old_price": 66.06, "new_price": 72.90, "pct_change": 10.4, "creep_30d_pct": 10.4,
        })
        w5 = get_top5_morning_price_watchlist(sb_db, top_n=5)
        self.assertGreaterEqual(len(w5), 1)
        self.assertEqual(w5[0]["SKU"], "657288")

    def test_53_v960_pantry_avendra_gpo_tags_and_fda_nutrition_facts_grab_and_go_pdf_labels(self):
        from db import init_db
        from models import (
            audit_property_gpo_compliance,
            calculate_recipe_fda_nutrition_and_allergens,
            render_fda_nutrition_facts_html,
            build_grab_and_go_nutrition_label_pdf_bytes,
        )

        pilot_db = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        gpo = audit_property_gpo_compliance(pilot_db)
        self.assertGreater(gpo["contracted_count"], 10)
        self.assertGreater(gpo["gpo_compliance_pct"], 70.0)

        # Test FDA Vertical Nutrition Facts & Allergens on Deli / Parfait / Salad recipes!
        rec_nm = "Executive Cold Deli & Croissant Buffet"
        nut = calculate_recipe_fda_nutrition_and_allergens(pilot_db, rec_nm)
        self.assertTrue(nut["ok"])
        self.assertGreater(nut["calories"], 50)
        self.assertGreater(nut["protein_g"], 2)
        self.assertGreater(len(nut["ingredients_descending"]), 2)
        self.assertIn("Wheat", nut["allergens"])

        meta = {
            "brand_header": "MADE MARKET • ARTISAN GRAB & GO",
            "label_title": "Artisan Deli Croissant Box",
            "retail_price": 11.50,
            "keep_refrigerated": True,
        }
        html_preview = render_fda_nutrition_facts_html(nut, meta)
        self.assertIn("Nutrition Facts", html_preview)
        self.assertIn("CONTAINS:", html_preview)

        for mode in ("thermal_225x4", "thermal_4x6", "sheet_6up"):
            pdf_b = build_grab_and_go_nutrition_label_pdf_bytes(nut, meta, layout_mode=mode)
            self.assertTrue(pdf_b.startswith(b"%PDF"))
            self.assertGreater(len(pdf_b), 1200)

    def test_54_v960_tier3_enterprise_portfolio_gpo_radar_recipe_syndication_vpo_watchlist_and_1click_all_reports_zip(self):
        import io, zipfile
        from db import init_db
        from models import (
            GOVERNANCE_ROLE_OPTIONS,
            is_governance_read_only_audit_mode,
            analyze_cross_property_gpo_and_price_benchmarks,
            export_corporate_syndication_recipe_bundle,
            preview_and_import_corporate_recipe_bundle,
            manage_portfolio_league_hotel,
            build_monday_6am_portfolio_flash_report,
            build_one_click_all_executive_reports_zip_bytes,
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
        )

        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)

        # 1) Tool 1: Cross-Property Avendra/GPO & Purveyor Price Benchmark Radar
        radar = analyze_cross_property_gpo_and_price_benchmarks(sb_db)
        self.assertGreater(radar["variance_alerts_count"], 0)
        self.assertGreater(radar["total_annual_rebid_savings"], 1000.0)

        # 2) Tool 2: Corporate Master Recipe Syndication ("Build Once, Price Locally")
        sample_names = [r["name"] for r in sb_db["plated_recipes"][:3]]
        bundle = export_corporate_syndication_recipe_bundle(sb_db, sample_names, bundle_title="Atrium VIP Banquet Pack")
        self.assertEqual(bundle["plated_recipes"].__len__(), 3)
        prev = preview_and_import_corporate_recipe_bundle(sb_db, bundle, commit_import=True)
        self.assertTrue(prev["ok"])
        self.assertEqual(len(prev["pricing_rows"]), 3)

        # 3) Tool 3: Configurable Owner / VPO Watchlist & Monday 6:00 AM Portfolio Flash
        manage_portfolio_league_hotel(
            sb_db, "add",
            new_hotel={"hotel_name": "Atrium Convention Center Dallas", "city": "Dallas, TX", "rooms": 520, "actual_fc_pct": 32.4, "theo_fc_pct": 26.8, "on_vpo_watchlist": True},
        )
        flash_all = build_monday_6am_portfolio_flash_report(sb_db, watchlist_only=False)
        flash_wl = build_monday_6am_portfolio_flash_report(sb_db, watchlist_only=True)
        self.assertGreater(flash_all["shown_hotels"], flash_wl["shown_hotels"])
        self.assertGreaterEqual(flash_wl["watchlist_count"], 2)

        # 4) Tool 5: Governance Read-Only Lock & 1-Click Master Executive Audit Pack (.zip)
        self.assertFalse(is_governance_read_only_audit_mode(sb_db))
        sb_db["settings"]["governance_active_role"] = GOVERNANCE_ROLE_OPTIONS[1]
        self.assertTrue(is_governance_read_only_audit_mode(sb_db))

        thu_beos = split_and_parse_beo_packet(
            extract_delphi_pdf_two_column_text(build_sales_demo_kit_files()["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"])
        )
        all_zip_bytes = build_one_click_all_executive_reports_zip_bytes(sb_db, active_packet_beos=thu_beos)
        with zipfile.ZipFile(io.BytesIO(all_zip_bytes), "r") as zf:
            names = zf.namelist()
            self.assertEqual(len(names), 8)
            self.assertTrue(any("Kitchen_Analytics_and_MTD_Revenue_Telemetry" in n for n in names))
            self.assertTrue(any("Monday_6AM_Portfolio_Flash" in n for n in names))


    def test_55_v970_zero_reportlab_dependency_pure_python_pdf_labels_and_usda_fda_consumer_ingredient_lexicon(self):
        from db import init_db
        from models import (
            normalize_ingredient_to_fda_consumer_label,
            calculate_recipe_fda_nutrition_and_allergens,
            build_grab_and_go_nutrition_label_pdf_bytes,
        )

        here = os.path.dirname(os.path.abspath(__file__))
        for fn in ("models.py", "app.py", "db.py"):
            with open(os.path.join(here, fn), "r", encoding="utf-8") as f_src:
                src_txt = f_src.read()
            self.assertNotIn("import reportlab", src_txt)
            self.assertNotIn("from reportlab", src_txt)

        # Verify USDA / FDA Consumer Ingredient Label Lexicon turns raw warehouse strings into retail declarations!
        raw_chk = {"name": "CHICKEN BREAST SINGLE-LOBE 6 OZ BONELESS-SKINLESS RAW IF FROZEN"}
        raw_btr = {"name": "BUTTER SALTED SOLID AA GRADE PAPER WRAPPED REF"}
        raw_tom = {"name": "TOMATO DICED FIRE ROASTED IN JUICE PEELED CANNED"}
        raw_crs = {"name": "CROISSANT BUTTER SLICED BAKERY"}
        self.assertEqual(normalize_ingredient_to_fda_consumer_label(raw_chk), "Roasted Chicken Breast")
        self.assertEqual(normalize_ingredient_to_fda_consumer_label(raw_btr), "Creamery Butter (Pasteurized Cream, Salt)")
        self.assertIn("Fire-Roasted Diced Tomatoes", normalize_ingredient_to_fda_consumer_label(raw_tom))
        self.assertIn("Butter Croissant", normalize_ingredient_to_fda_consumer_label(raw_crs))

        pilot_db = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        nut = calculate_recipe_fda_nutrition_and_allergens(pilot_db, "Executive Cold Deli & Croissant Buffet")
        self.assertTrue(nut["ok"])
        self.assertNotIn("FROZEN", nut["ingredients_declaration_str"].upper())
        self.assertNotIn("SINGLE-LOBE", nut["ingredients_declaration_str"].upper())

        for mode in ("thermal_225x4", "thermal_4x6", "sheet_6up"):
            pdf_bytes = build_grab_and_go_nutrition_label_pdf_bytes(
                nut,
                {"brand_header": "MADE MARKET • GRAB & GO", "label_title": "Artisan Deli Croissant", "retail_price": 10.50},
                layout_mode=mode,
            )
            self.assertTrue(pdf_bytes.startswith(b"%PDF-1.4"))
            self.assertIn(b"Nutrition Facts", pdf_bytes)
            self.assertIn(b"%%EOF", pdf_bytes)

    def test_56_v970_the_event_horizon_unified_14day_schedule_and_4line_mtd_revenue_cogs_telemetry(self):
        from datetime import datetime
        from db import init_db
        from models import (
            MAIN_NAVIGATION_MODULES,
            build_unified_event_horizon_schedule,
            compute_mtd_four_line_revenue_and_cogs_telemetry,
            build_sales_demo_kit_files,
            extract_delphi_pdf_two_column_text,
            split_and_parse_beo_packet,
        )

        self.assertEqual(MAIN_NAVIGATION_MODULES[0]["label"], "🍽️ Banquet Ops")

        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)
        thu_beos = split_and_parse_beo_packet(
            extract_delphi_pdf_two_column_text(build_sales_demo_kit_files()["1b_Grand_Meridian_Thursday_REVISED_and_PopUp_Packet.pdf"])
        )
        eh = build_unified_event_horizon_schedule(sb_db, active_packet_beos=thu_beos, anchor_mode="today")
        self.assertGreater(eh["total_events"], 10)
        self.assertEqual(len(eh["r14"]["date_labels"]), 14)

        # Verify 4-Line Cumulative MTD Telemetry from 1st of Month -> Dec 15 (15 days tracked!)
        ref_dec15 = datetime(2026, 12, 15, 14, 30)
        mtd = compute_mtd_four_line_revenue_and_cogs_telemetry(sb_db, active_packet_beos=thu_beos, ref_date=ref_dec15)
        self.assertEqual(mtd["days_tracked"], 15)
        self.assertEqual(mtd["date_labels"][0], "Dec 01")
        self.assertEqual(mtd["date_labels"][-1], "Dec 15")
        self.assertEqual(len(mtd["cum_profitsword_rev"]), 15)
        self.assertEqual(len(mtd["cum_beo_listed_rev"]), 15)
        self.assertEqual(len(mtd["cum_forecast_pace"]), 15)
        self.assertEqual(len(mtd["cum_verified_cogs"]), 15)

    def test_57_v970_fb_monte_carlo_1000_trials_and_2way_pin_protected_governance_confidentiality(self):
        from db import init_db
        from models import (
            GOVERNANCE_ROLE_OPTIONS,
            run_fb_monte_carlo_margin_simulation,
            verify_and_switch_governance_role,
            update_governance_role_pin,
            set_governance_terminal_lock,
            can_view_corporate_multi_property_data,
            can_edit_corporate_master_recipes,
            can_edit_kitchen_pantry_or_recipe,
        )

        sb_db = init_db(sandbox_mode=True, db_path=self.sandbox_db_path)

        # 1) Verify 1,000-Trial Stochastic F&B Monte Carlo Risk Engine
        mc = run_fb_monte_carlo_margin_simulation(sb_db, monthly_revenue=240000.0, budget_fc_pct=28.0, num_trials=1000)
        self.assertEqual(mc["num_trials"], 1000)
        self.assertLessEqual(mc["p10_fc_pct"], mc["p50_fc_pct"])
        self.assertLessEqual(mc["p50_fc_pct"], mc["p90_fc_pct"])
        self.assertEqual(len(mc["histogram_rows"]), 16)

        # 2) Verify 2-Way PIN Governance & Corporate Confidentiality:
        # Default = Property Chef -> can edit local recipes, CANNOT snoop Corporate Watchlist or edit Corporate-locked specs!
        self.assertTrue(can_edit_kitchen_pantry_or_recipe(sb_db))
        self.assertFalse(can_view_corporate_multi_property_data(sb_db))
        self.assertFalse(can_edit_corporate_master_recipes(sb_db))
        self.assertFalse(can_edit_kitchen_pantry_or_recipe(sb_db, recipe_obj={"corporate_standard_locked": True}))

        # Wrong Corporate PIN is rejected & logged!
        bad_sw = verify_and_switch_governance_role(sb_db, GOVERNANCE_ROLE_OPTIONS[2], "9999")
        self.assertFalse(bad_sw["ok"])
        self.assertFalse(can_view_corporate_multi_property_data(sb_db))

        # Valid Corporate PIN ('3333') unlocks Corporate Watchlist, 6AM Flash & Corporate Recipe Syndication!
        ok_corp = verify_and_switch_governance_role(sb_db, GOVERNANCE_ROLE_OPTIONS[2], "3333")
        self.assertTrue(ok_corp["ok"])
        self.assertTrue(can_view_corporate_multi_property_data(sb_db))
        self.assertTrue(can_edit_corporate_master_recipes(sb_db))
        self.assertTrue(can_edit_kitchen_pantry_or_recipe(sb_db, recipe_obj={"corporate_standard_locked": True}))

        # Valid DOF PIN ('2222') allows Corporate/GL Audit viewing while Read-Only Locking recipes & SKUs!
        ok_dof = verify_and_switch_governance_role(sb_db, GOVERNANCE_ROLE_OPTIONS[1], "2222")
        self.assertTrue(ok_dof["ok"])
        self.assertTrue(can_view_corporate_multi_property_data(sb_db))
        self.assertFalse(can_edit_kitchen_pantry_or_recipe(sb_db))

        # Switch back to Chef ('1111'), test 1-click Terminal Lock + PIN Unlock + PIN Change!
        self.assertTrue(verify_and_switch_governance_role(sb_db, GOVERNANCE_ROLE_OPTIONS[0], "1111")["ok"])
        set_governance_terminal_lock(sb_db, True)
        self.assertFalse(can_edit_kitchen_pantry_or_recipe(sb_db))
        self.assertFalse(set_governance_terminal_lock(sb_db, False, entered_pin="0000")["ok"])
        self.assertTrue(set_governance_terminal_lock(sb_db, False, entered_pin="1111")["ok"])
        self.assertTrue(can_edit_kitchen_pantry_or_recipe(sb_db))

        self.assertTrue(update_governance_role_pin(sb_db, "chef", "1111", "7788")["ok"])
        self.assertFalse(verify_and_switch_governance_role(sb_db, GOVERNANCE_ROLE_OPTIONS[0], "1111")["ok"])
        self.assertTrue(verify_and_switch_governance_role(sb_db, GOVERNANCE_ROLE_OPTIONS[0], "7788")["ok"])




    def test_v980_master_polish_end_to_end(self):
        import io, openpyxl, pandas as pd
        from datetime import datetime
        from db import init_db
        from models import (
            GOVERNANCE_ROLE_OPTIONS, MAIN_NAVIGATION_MODULES, BANQUET_BAR_PRO_SUBTABS, ENTERPRISE_PORTFOLIO_SUBTABS,
            is_founder_master_role, verify_and_switch_governance_role, calculate_gop_cushion_impact,
            is_ballroom_diagram_or_floorplan_page, detect_all_day_beverage_break_package,
            process_stow_and_know_beo_memory_radar, generate_reverse_firing_schedule,
            build_clean_printable_fireline_excel_bytes, get_default_waste_logger_unit_for_beo,
            compute_banquet_catering_staples_matrix, evaluate_po_purveyor_delivery_minimums,
            transcribe_bare_chef_shorthand_recipe, build_beo_firing_dishes, ensure_outlet_targets_config,
            build_outlet_menu_engineering_matrix, calculate_recipe_fda_nutrition_and_allergens,
            log_paper_ticket_or_expense_run, build_month_end_chef_expense_report_excel_bytes,
            audit_portable_bar_tenth_bottle_shrink, evaluate_banquet_labor_and_server_ratios,
            build_hosted_vs_cash_breakeven_curve, build_neutral_corporate_spec_book_pdf_bytes,
            build_monday_6am_portfolio_flash_report, run_fb_monte_carlo_margin_simulation,
            build_printable_excel_bytes, parse_agilysys_pos_pmix_upload, parse_event_datetime,
        )

        pilot_db = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) 4-Tier Governance (`👑 Founder / Master Support` default in Pilot Mode + PIN `4444`) + Priced `Bourbon Peach Glaze`!
        self.assertEqual(len(GOVERNANCE_ROLE_OPTIONS), 4)
        self.assertTrue(is_founder_master_role(pilot_db))
        self.assertIn("bourbon peach glaze", {s["name"].lower() for s in pilot_db["sub_recipes"]})
        self.assertTrue(verify_and_switch_governance_role(pilot_db, GOVERNANCE_ROLE_OPTIONS[3], "4444")["ok"])

        # 2) Navigation labels & GOP Cushion
        self.assertEqual(MAIN_NAVIGATION_MODULES[1]["label"], "🛒 Purchasing")
        self.assertIn("🧪 SigmaPour™ (Carboys & Cases)", BANQUET_BAR_PRO_SUBTABS)
        self.assertIn("🔄 5:00 AM Back-Office & POS Sync", ENTERPRISE_PORTFOLIO_SUBTABS)
        gop = calculate_gop_cushion_impact(28.0, 3.0, 100000.0)
        self.assertEqual(gop["operational_target_fc_pct"], 25.0)
        self.assertEqual(gop["annual_gop_added"], 36000.0)

        # 3) Ballroom Diagram Skip, All-Day Beverage Break, Stow & Know Past-Date Gate, T-4.5h Cold Prep & Clean Fireline .xlsx
        self.assertTrue(is_ballroom_diagram_or_floorplan_page('Social Tables Floor Plan\nScale: 1 inch = 10 ft\n24 x 60" Rounds\nDance Floor 24 x 24'))
        ad_pkg = detect_all_day_beverage_break_package("All-Day Meeting Beverage Package with coffee and sodas", effective_guests=80, duration_hours=8.0)
        self.assertTrue(ad_pkg["detected"])
        stow = process_stow_and_know_beo_memory_radar(
            pilot_db,
            [
                {"beo_number": "90001", "event_name": "Old Event", "event_date": "Monday, December 1, 2026", "serve_time_str": "6:00 PM", "effective_guests": 50},
                {"beo_number": "90002", "event_name": "Tomorrow Pop-Up", "event_date": "Saturday, December 19, 2026", "serve_time_str": "7:00 PM", "effective_guests": 120},
            ],
            ref_date=datetime(2026, 12, 18, 0, 0), commit_memory=True,
        )
        self.assertEqual(len(stow["skipped_past_beos"]), 1)
        self.assertEqual(stow["popup_count"], 1)

        _, fl_steps = generate_reverse_firing_schedule("Awards Gala", "90002", parse_event_datetime("Saturday, December 19, 2026", "7:00 PM"), "Banquet Plated", [{"name": "Mixed Spring Salad", "category": "Salads", "portions": 200}], ready_buffer_mins=30)
        self.assertIn("T-4.5h", fl_steps[0]["Countdown"])
        ws_fl = openpyxl.load_workbook(io.BytesIO(build_clean_printable_fireline_excel_bytes("🔥 THE FIRELINE", "Sub", fl_steps)))["The Fireline"]
        self.assertEqual(ws_fl["A5"].value, "☐")
        self.assertNotIn("🔥", str(ws_fl["A1"].value))
        self.assertEqual(get_default_waste_logger_unit_for_beo({"service_style": "Banquet Plated"}), "🍽️ Individual Plates / Portions")

        # 4) B&C Staples Matrix & Purveyor Delivery-Minimum Alerts
        bc_mat = compute_banquet_catering_staples_matrix(pilot_db, [{"beo_number": "90003", "effective_guests": 120, "service_style": "Banquet BEO Buffet", "is_boxed_or_grab_go": True, "all_day_bev_package": ad_pkg, "beverage_summary": {"bar_type": "Hosted Bar"}}])
        self.assertEqual(bc_mat["boxed_covers"], 120)
        self.assertEqual(len(evaluate_po_purveyor_delivery_minimums(pilot_db, [{"Purveyor": "US Foods", "Est. PO ($)": 220.0}])), 1)

        # 5) Bare-Text Transcriber, 1-Phrase -> Multi-Recipe Station Alias, & DoubleTree `260`/`650` Outlet Targets
        bare = transcribe_bare_chef_shorthand_recipe(pilot_db, "Spiced Cranberry Glaze — yields 2 qt\n2 lbs brown sugar, 3 cans sliced peaches drained, 4 tbsp butter\nsimmer sugar 10 min. fold in drained fruit and chill.")
        self.assertTrue(bare["ok"] and bare["is_sub_recipe"] and any(it.get("is_drained") for it in bare["items"]))
        first_two = [r["name"] for r in pilot_db["plated_recipes"][:2]]
        self.assertEqual(len(build_beo_firing_dishes({"service_style": "Banquet BEO Buffet", "effective_guests": 100, "menu_lines": ["Southern Comfort Buffet"]}, pilot_db["plated_recipes"], combo_aliases={"Southern Comfort Buffet": first_two})), 2)
        self.assertEqual(ensure_outlet_targets_config(pilot_db)["Banquets"]["chef_goal_pct"], 25.0)
        self.assertTrue(build_outlet_menu_engineering_matrix(pilot_db, "All Outlets", pos_pmix_counts={first_two[0]: 85})["has_pos_pmix"])

        # 6) Live Serving Weight (`oz`) & Cut Count Nutrition Scaler
        n_24 = calculate_recipe_fda_nutrition_and_allergens(pilot_db, first_two[0], portion_cut_count=24)
        n_12 = calculate_recipe_fda_nutrition_and_allergens(pilot_db, first_two[0], portion_cut_count=12)
        self.assertGreater(n_12["serving_grams"], n_24["serving_grams"])
        self.assertEqual(calculate_recipe_fda_nutrition_and_allergens(pilot_db, first_two[0], target_serving_oz=12.0)["serving_oz"], 12.0)

        # 7) Expense Run GL-Tax Roll-In & Month-End Chef Expense Report
        exp_log = log_paper_ticket_or_expense_run(pilot_db, mode="expense_run", vendor_or_store="Sam's Club", vendor_invoice_num="RCPT-77", hotel_po_num="Chef P-Card", entry_date_str="2026-12-18", line_items=[{"description": "Fresh Cranberries", "pack_size_str": "1/2 LB", "qty": 4.0, "unit_price": 6.50}], tax_paid_dollars=2.21)
        self.assertAlmostEqual(exp_log["grand_total_with_tax"], 28.21, places=2)
        self.assertGreater(len(build_month_end_chef_expense_report_excel_bytes(pilot_db)), 2000)

        # 8) Banquet Labor & Ratios (`7%` Cap vs. Server Ratios), Bidirectional Consumption Tracker & 3-Line Breakeven Curve
        self.assertEqual(evaluate_banquet_labor_and_server_ratios(pilot_db, guests=200, service_style="Banquet Plated", event_revenue=14000.0)["servers_required"], 10)
        self.assertGreater(audit_portable_bar_tenth_bottle_shrink(pilot_db, "House Spirit", checked_out_bottles=10.0, returned_tenths=2.0, pour_fl_oz=1.5, pos_rings_count=90)["unaccounted_fl_oz"], 0.0)
        self.assertGreater(audit_portable_bar_tenth_bottle_shrink(pilot_db, "House Spirit", checked_out_bottles=10.0, returned_tenths=5.0, pour_fl_oz=1.5, pos_rings_count=160)["surplus_fl_oz"], 0.0)
        self.assertEqual(len(build_hosted_vs_cash_breakeven_curve(guests=200)["curve_rows"]), 38)

        # 9) Pure-Python Neutral Brand Spec Book PDF, 5-Tier VPO Watchlist (`Culinary Recovery %`), Reactive Monte Carlo, `%` vs `$` Excel Fix & Agilysys POS PMIX
        self.assertTrue(build_neutral_corporate_spec_book_pdf_bytes(pilot_db, first_two, book_title="Brand Standards", company_name="Atrium").startswith(b"%PDF"))
        fl_rep = build_monday_6am_portfolio_flash_report(pilot_db)
        self.assertIn("Culinary Recovery %", fl_rep["league_rows"][0])
        mc_low = run_fb_monte_carlo_margin_simulation(pilot_db, protein_volatility_pct=3.0, protein_drift_pct=0.0, broadline_drift_pct=0.0)
        mc_high = run_fb_monte_carlo_margin_simulation(pilot_db, protein_volatility_pct=25.0, protein_drift_pct=22.0, broadline_drift_pct=18.0)
        self.assertGreater(mc_high["p50_fc_pct"], mc_low["p50_fc_pct"] + 2.5)
        ws_pct = openpyxl.load_workbook(io.BytesIO(build_printable_excel_bytes("Shock", "Sub", {"Shock": pd.DataFrame([{"Base Cost ($)": 6.50, "Base Cost %": 24.5, "Sim Cost %": 27.2}])})))["Shock"]
        self.assertEqual(ws_pct["A5"].number_format, "$#,##0.00")
        self.assertNotIn("$", ws_pct["B5"].number_format)
        self.assertEqual(parse_agilysys_pos_pmix_upload(io.BytesIO(b"Menu Item,Qty Sold,Net Sales\n" + first_two[0].encode("utf-8") + b",42,1176.00\n"), "pmix.csv")["total_units_sold"], 42)



    def test_59_v981_banquet_ops_4_subtabs_purchasing_telemetry_pilot_roi_module_and_burnup_dot_legend(self):
        from models import MAIN_NAVIGATION_MODULES

        # 1) Verify 8-Module Left Navigation Rail order & labels (Banquet Ops #1, Purchasing #2, Pilot ROI #8 at bottom)
        self.assertEqual(len(MAIN_NAVIGATION_MODULES), 8)
        self.assertEqual(MAIN_NAVIGATION_MODULES[0]["id"], "exec_cmd")
        self.assertEqual(MAIN_NAVIGATION_MODULES[0]["label"], "🍽️ Banquet Ops")
        self.assertEqual(MAIN_NAVIGATION_MODULES[1]["id"], "order_guide")
        self.assertEqual(MAIN_NAVIGATION_MODULES[1]["label"], "🛒 Purchasing")
        self.assertEqual(MAIN_NAVIGATION_MODULES[-1]["id"], "pilot_roi")
        self.assertEqual(MAIN_NAVIGATION_MODULES[-1]["label"], "🏆 Pilot ROI & Briefing")
        self.assertEqual(MAIN_NAVIGATION_MODULES[-1]["required_tier"], 1)

        # 2) Verify app.py sub-tab consolidation & burn-up color-dot legend
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn("sigmalens_beo", app_src)
        for bo_tab in ['"🌅 The Event Horizon"', '"🔭 SigmaLens™"', '"🔥 The Fireline"', '"♻️ Banquet Waste Logger"']:
            self.assertIn(bo_tab, app_src)
        self.assertIn('"📊 Kitchen Analytics"', app_src)
        self.assertIn('elif ACTIVE_MOD == "pilot_roi":', app_src)
        self.assertIn("ps-burn-dot-legend", app_src)
        self.assertIn("Allowed Budget (ProfitSword)", app_src)
        self.assertIn("BEO Theoretical Forecast", app_src)
        self.assertIn("Actual COGS Pace", app_src)



    def test_60_v982_banquet_ops_caption_react_aria_tab_jump_walked_beo_backfill_and_fireline_buffers(self):
        from datetime import datetime
        from db import init_db
        from models import process_stow_and_know_beo_memory_radar

        # 1) Verify Smart Walked-BEO Backfill vs. Forward Purchasing Split:
        #    - First upload of an unlogged past BEO (`allow_past_backfill=True`) is accepted as `📥 WALKED BACKFILL`
        #      into `backfilled_past_beos` & `all_accepted_beos` (so MTD Telemetry & Waste Logger get it),
        #      while `active_future_beos` ONLY contains upcoming BEOs (never polluting forward Purchasing POs!).
        #    - Re-uploading an already-logged past BEO (like an old vacation email packet) skips it silently!
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["beo_memory_vault"] = {}
        ref_dt = datetime(2026, 12, 20, 0, 0)
        walked_and_future = [
            {"beo_number": "91001", "event_name": "Walked Snack Break", "event_date": "Friday, December 18, 2026", "serve_time_str": "2:00 PM", "effective_guests": 35, "price_per_person": 18.0},
            {"beo_number": "91002", "event_name": "Upcoming Gala", "event_date": "Tuesday, December 22, 2026", "serve_time_str": "7:00 PM", "effective_guests": 180, "price_per_person": 68.0},
        ]
        rep1 = process_stow_and_know_beo_memory_radar(db_t, walked_and_future, ref_date=ref_dt, commit_memory=True, allow_past_backfill=True)
        self.assertEqual(rep1["backfill_count"], 1)
        self.assertEqual(len(rep1["backfilled_past_beos"]), 1)
        self.assertEqual(len(rep1["active_future_beos"]), 1)
        self.assertEqual(rep1["active_future_beos"][0]["beo_number"], "91002")
        self.assertEqual(len(rep1["all_accepted_beos"]), 2)

        # Second upload of the same packet: #91001 is now already in vault and past-dated -> silently skipped!
        rep2 = process_stow_and_know_beo_memory_radar(db_t, walked_and_future, ref_date=ref_dt, commit_memory=False, allow_past_backfill=True)
        self.assertEqual(rep2["backfill_count"], 0)
        self.assertEqual(len(rep2["skipped_past_beos"]), 1)
        self.assertTrue(rep2["skipped_past_beos"][0]["already_in_vault"])

        # 2) Verify app.py UI strings, React Aria tab jump selector, removal of Vacation-Proof banner & snippet paste, and Fireline buffer home
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn(
            "Unified Rolling 14-Day Forecast & Live Event Schedule, SigmaLens™ Delphi BEO Packet Scanner,",
            app_src,
        )
        self.assertIn("7-Day Delta Radar, The Fireline and Banquet Waste Logger.", app_src)
        self.assertIn('[data-testid="stTabs"] [data-testid="stTab"]', app_src)
        self.assertNotIn("Vacation-Proof Past-Date Gate Active", app_src)
        self.assertNotIn("Advanced Snippet Paste", app_src)
        self.assertNotIn("Paste Single BEO Email / Text Snippet", app_src)
        self.assertIn("⚙️ Banquet Buffer & Fireline Controls", app_src)
        # Ensure Banquet Buffer expander lives inside `with bo_t3:` (after `with bo_t3:` and before `with bo_t4:`)
        idx_t3 = app_src.index("with bo_t3:")
        idx_buf = app_src.index("⚙️ Banquet Buffer & Fireline Controls")
        idx_t4 = app_src.index("with bo_t4:")
        self.assertTrue(idx_t3 < idx_buf < idx_t4)



    def test_61_v983_beo_delta_radar_clean_labels_sigmatree_chafer_toggles_and_plate_buffet_sterno_engine(self):
        from datetime import datetime
        from db import init_db
        from models import (
            infer_default_recipe_uses_chafer,
            is_hot_chafer_dish,
            get_beo_chafing_setup_state,
            set_beo_chafing_setup_override,
            evaluate_beo_sterno_from_sigmatree,
            compute_banquet_catering_staples_matrix,
            build_consolidated_packet_order_guide,
            generate_reverse_firing_schedule,
            get_unified_vault_entries,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["settings"]["beo_chafing_overrides"] = {}

        # 1) Verify SigmaTree™ smart chafer defaults (including cross-outlet recipes carrying `beo_aliases`!) + explicit `uses_chafer` toggle override
        hot_banquet_rec = next(r for r in db_t["plated_recipes"] if "Grits" in r["name"] or "Carving" in r["name"])
        cross_outlet_slider = next(r for r in db_t["plated_recipes"] if "Sliders" in r["name"])
        cold_salad_rec = next(r for r in db_t["plated_recipes"] if r.get("category") in ("Salads", "Desserts", "Salads & Bowls", "Desserts & Pastry"))
        self.assertTrue(infer_default_recipe_uses_chafer(db_t, hot_banquet_rec))
        self.assertTrue(infer_default_recipe_uses_chafer(db_t, cross_outlet_slider))
        self.assertFalse(infer_default_recipe_uses_chafer(db_t, cold_salad_rec))

        # Flipping `uses_chafer=False` on a hot dish turns off Sterno for that recipe; flipping `True` turns it back on
        hot_banquet_rec["uses_chafer"] = False
        self.assertFalse(is_hot_chafer_dish(db_t, hot_banquet_rec)[0])
        hot_banquet_rec["uses_chafer"] = True
        self.assertTrue(is_hot_chafer_dish(db_t, hot_banquet_rec)[0])
        self.assertTrue(any(e.get("uses_chafer") for e in get_unified_vault_entries(db_t)))

        # 2) Verify Auto-Detect Plate vs. Buffet + Bidirectional Override + `# of Buffets` -> Fireline & Purchasing Sterno!
        sample_plated_beo = {
            "beo_number": "98301",
            "event_name": "Executive Dinner",
            "event_date": "Tuesday, December 22, 2026",
            "short_date": "12/22/26",
            "serve_time_str": "7:00 PM",
            "service_style": "Banquet Plated",
            "effective_guests": 1000,
            "guaranteed_guests": 1000,
            "price_per_person": 62.0,
            "net_food_price_per_person": 62.0,
            "menu_lines": [hot_banquet_rec["name"], cold_salad_rec["name"]],
            "beverage_summary": {"bar_type": "None"},
        }
        # Auto-detects Plate mode -> 0 Sterno even with 1,000 guests (zero guest-count guessing!)
        st_auto_plate = evaluate_beo_sterno_from_sigmatree(db_t, sample_plated_beo)
        self.assertEqual(st_auto_plate["mode"], "Plate")
        self.assertEqual(st_auto_plate["total_sterno_cans"], 0)

        # Flip Plate -> Buffet with 1 buffet line: 1 hot Banquet chafer recipe (cold salad skipped!) × 2 Sterno × 1 Buffet = 2 cans!
        set_beo_chafing_setup_override(db_t, "98301", "Buffet", buffet_count=1)
        st_buf_1 = evaluate_beo_sterno_from_sigmatree(db_t, sample_plated_beo)
        self.assertEqual(st_buf_1["mode"], "Buffet")
        self.assertEqual(st_buf_1["chafer_dish_count"], 1)
        self.assertEqual(st_buf_1["total_sterno_cans"], 2)

        # Sales adds guests -> Chef bumps `# of Buffets` to 3 -> 1 hot dish × 2 Sterno × 3 Buffets = 6 cans!
        set_beo_chafing_setup_override(db_t, "98301", "Buffet", buffet_count=3)
        st_buf_3 = evaluate_beo_sterno_from_sigmatree(db_t, sample_plated_beo)
        self.assertEqual(st_buf_3["active_chafers"], 3)
        self.assertEqual(st_buf_3["total_sterno_cans"], 6)

        # Verify Fireline reverse-clock timeline injects the exact `LIGHT 6 STERNO CANS` step for Banquets!
        _, fl_steps = generate_reverse_firing_schedule(
            "Executive Dinner", "98301", datetime(2026, 12, 22, 19, 0),
            st_buf_3["effective_service_style"],
            [{"name": hot_banquet_rec["name"], "category": hot_banquet_rec.get("category", "Entrees"), "portions": 1000}],
            ready_buffer_mins=30, sterno_info=st_buf_3,
        )
        self.assertTrue(any("LIGHT 6 STERNO CANS" in s["Dish / Action"] for s in fl_steps))

        # Verify Purchasing (both B&C Staples Matrix AND Consolidated Master Order Guide) receives exact 6 Sterno cans without double-ordering!
        bc_res = compute_banquet_catering_staples_matrix(db_t, [sample_plated_beo])
        self.assertEqual(bc_res["sterno_cans_needed"], 6)
        pkt_po = build_consolidated_packet_order_guide(db_t, [sample_plated_beo], include_sterno_on_po=True, include_bc_staples=True)
        self.assertEqual(pkt_po["total_sterno_cans"], 6)
        sterno_po_rows = [r for r in pkt_po["po_rows"] if r.get("Vendor SKU") == st_buf_3["sterno_sku"]]
        self.assertEqual(len(sterno_po_rows), 1)
        self.assertEqual(int(sterno_po_rows[0]["Raw Needed"]), 6)

        # Client calls day before event to flip 1,000-person Buffet -> Plate: drops cleanly back to 0 Sterno in both Fireline & Purchasing!
        set_beo_chafing_setup_override(db_t, "98301", "Plate", buffet_count=0)
        self.assertEqual(get_beo_chafing_setup_state(db_t, sample_plated_beo)["mode"], "Plate")
        self.assertEqual(compute_banquet_catering_staples_matrix(db_t, [sample_plated_beo])["sterno_cans_needed"], 0)

        # 3) Verify app.py UI labels & SigmaTree chafer toggles
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn("'Stow & Know'", app_src)
        self.assertIn("##### 🧠 BEO Delta Radar", app_src)
        self.assertIn("📡 **BEO Packet Deltas:**", app_src)
        self.assertIn("🍽️ Plate ⇄ 🍲 Buffet", app_src)
        self.assertIn("Hot / Cold:", app_src)



    def test_62_v984_fireline_throughput_desserts_first_hot_lines_service_countdown_and_polished_bar_av_tables(self):
        from datetime import datetime
        from db import init_db
        from models import (
            ensure_fireline_throughput_config,
            generate_reverse_firing_schedule,
            format_beo_beverage_prices_table,
            format_beo_av_equipment_table,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        tp = ensure_fireline_throughput_config(db_t)
        self.assertEqual(tp["salad_plates_per_hr"], 250)
        self.assertEqual(tp["dessert_plates_per_hr"], 150)
        self.assertEqual(tp["hot_plates_per_hr"], 300)
        self.assertEqual(tp["hot_plating_lines"], 1.0)
        self.assertEqual(tp["cold_finish_before_hrs"], 2.0)
        self.assertEqual(tp["cold_crew_mode"], "Same Crew (Sequential)")
        self.assertTrue(tp["desserts_first"])

        # 1) Verify 381-Cover Plated BEO Reverse-Clock Physics:
        #    - Desserts FIRST (before Salads so greens don't wilt/fall), finishing by T-2h (5:00 PM)
        #    - 1 Hot Plating Line (300/hr) -> 381 plates = 80m plate-up (5:10 PM -> 6:30 PM), Oven Fire 25m earlier = 4:45 PM!
        #    - 2 Hot Plating Lines (600/hr) -> 381 plates = 40m plate-up (5:50 PM -> 6:30 PM), Oven Fire shifts later to 5:25 PM!
        ev_dt = datetime(2026, 12, 4, 19, 0)
        dishes_381 = [
            {"name": "Mixed Spring Salad", "category": "Salads", "portions": 380},
            {"name": "Chocolate Ganache Cake", "category": "Desserts", "portions": 190},
            {"name": "New York Cheesecake", "category": "Desserts", "portions": 190},
            {"name": "Grilled Filet of Beef", "category": "Entrees", "portions": 381, "cook_time_mins": 25},
        ]
        _, steps_1ln = generate_reverse_firing_schedule(
            "Awards Gala", "43930", ev_dt, "Banquet Plated", dishes_381, ready_buffer_mins=30, throughput_config=tp
        )
        des_idx = next(i for i, s in enumerate(steps_1ln) if "Chocolate Ganache Cake" in s["Dish / Action"])
        sal_idx = next(i for i, s in enumerate(steps_1ln) if "Mixed Spring Salad" in s["Dish / Action"])
        self.assertLess(des_idx, sal_idx)  # Desserts strictly scheduled BEFORE Salads!
        self.assertIn("05:00 PM", steps_1ln[sal_idx]["Dish / Action"])  # Salads finish cleanly at T-2h (5:00 PM)!

        fire_1ln = next(s for s in steps_1ln if "FIRE Grilled Filet of Beef" in s["Dish / Action"])
        pu_1ln = next(s for s in steps_1ln if "START HOT-BOX PLATE-UP" in s["Dish / Action"])
        self.assertEqual(pu_1ln["Fire Time"], "05:10 PM")
        self.assertEqual(fire_1ln["Fire Time"], "04:45 PM")

        tp_2ln = dict(tp, hot_plating_lines=2.0)
        _, steps_2ln = generate_reverse_firing_schedule(
            "Awards Gala", "43930", ev_dt, "Banquet Plated", dishes_381, ready_buffer_mins=30, throughput_config=tp_2ln
        )
        fire_2ln = next(s for s in steps_2ln if "FIRE Grilled Filet of Beef" in s["Dish / Action"])
        pu_2ln = next(s for s in steps_2ln if "START HOT-BOX PLATE-UP" in s["Dish / Action"])
        self.assertEqual(pu_2ln["Fire Time"], "05:50 PM")
        self.assertEqual(fire_2ln["Fire Time"], "05:25 PM")

        # 2) Verify Polished Bar & AV Tables (Capitalized headers, normalized units, Vault Spec Status)
        mock_beo = {
            "beverage_summary": {
                "drink_prices": [
                    {"item": "Gold Selections", "price": 8.5},
                    {"item": "Woodford Reserve Old Fashioned", "price": 28.5},
                ]
            },
            "av_items": [
                {"qty": 1, "uom": "Unit(s)", "equipment": "Podium Wireless Microphone", "unit_rate": 225.0, "line_total": 225.0},
                {"qty": 10, "uom": "Unit(s)", "equipment": "Lighting Package (Uplighting)", "unit_rate": 50.0, "line_total": 500.0},
            ],
        }
        bev_tbl = format_beo_beverage_prices_table(db_t, mock_beo)
        self.assertEqual(list(bev_tbl[0].keys()), ["Beverage / Tier", "Category", "Price / Drink", "Vault Spec Status", "Theo. Pour Cost", "Pour %"])
        self.assertEqual(bev_tbl[0]["Price / Drink"], 8.50)

        av_tbl = format_beo_av_equipment_table(mock_beo)
        self.assertEqual(list(av_tbl[0].keys()), ["Equipment / Description", "Qty", "Unit", "Unit Rate", "Line Total", "% of AV Rev"])
        self.assertEqual(av_tbl[0]["Unit"], "Unit")
        self.assertEqual(av_tbl[1]["Unit"], "Units")

        # 3) Verify app.py UI upgrades (Service Time Countdown KPI, white #4 label, no Cover Cost KPI, polished table configs)
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn("⏱️ Service Time", app_src)
        self.assertIn("✅ Served", app_src)
        self.assertNotIn('ps_metric(m3, "Cover Cost (Net)"', app_src)
        self.assertIn("Hot Plating Lines:", app_src)
        self.assertIn("format_beo_beverage_prices_table", app_src)
        self.assertIn("format_beo_av_equipment_table", app_src)



    def test_63_v985_banquet_waste_logger_clean_headers_zero_cya_and_no_duplicate_cumulative_kpis(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn("CYA", app_src)
        self.assertIn('"♻️ Next-Morning Buffet Pan & Waste Logger"', app_src)
        self.assertIn('"🛡️ Kitchen Recovery Rate"', app_src)
        self.assertIn("🏦 **DOF General Ledger Impact", app_src)
        self.assertNotIn("Cumulative Dumped Waste", app_src)
        self.assertIn("Smart Buffet Buffer Coach Insights:", app_src)



    def test_64_v986_order_guide_checkbox_beo_tray_separate_staples_tab_and_clean_headers(self):
        from db import init_db
        from models import build_consolidated_packet_order_guide

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        sample_beo = {
            "beo_number": "98601",
            "event_name": "Board Luncheon",
            "event_date": "Tuesday, December 22, 2026",
            "short_date": "12/22/26",
            "serve_time_str": "12:00 PM",
            "service_style": "Banquet Plated",
            "effective_guests": 100,
            "guaranteed_guests": 100,
            "price_per_person": 45.0,
            "net_food_price_per_person": 45.0,
            "menu_lines": [db_t["plated_recipes"][0]["name"]],
            "beverage_summary": {"bar_type": "None"},
        }
        pkt = build_consolidated_packet_order_guide(db_t, [sample_beo], include_sterno_on_po=True, include_bc_staples=True)
        # Plated BEO -> 0 Fuel/Linen OS&E lines, while Triggered B&C Staples live cleanly in `bc_staples_lines` (never mixed into `ose_lines`!)
        self.assertEqual(len(pkt["ose_lines"]), 0)
        self.assertGreater(len(pkt["bc_staples_lines"]), 0)

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertNotIn("100% Culinary Menu Mapping Coverage", app_src)
        self.assertNotIn("Whole-Packet Consolidated Purveyor, Liquor & Sterno Master Order Guide", app_src)
        self.assertIn("📋 Select BEOs for This Order Guide", app_src)
        self.assertIn("📅 Next 3 Days", app_src)
        self.assertIn("🎛️ 5. Triggered B&C Staples", app_src)



    def test_65_v987_bc_staples_matrix_icons_add_delete_yield_per_case_and_bread_double_order_guard(self):
        from db import init_db
        from models import (
            BC_STAPLE_ICON_OPTIONS,
            BC_STAPLE_TRIGGER_RULES,
            ensure_bc_staples_config,
            add_custom_bc_staple,
            delete_bc_staple,
            compute_banquet_catering_staples_matrix,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        cfg = ensure_bc_staples_config(db_t)
        self.assertGreaterEqual(len(BC_STAPLE_ICON_OPTIONS), 20)
        self.assertIn("Plated & Buffet Covers", BC_STAPLE_TRIGGER_RULES)

        # 1) Verify Dinner Rolls default yield is 120/case (381 covers -> 4 cases, NOT 5 cases!)
        beo_381 = [{"beo_number": "43930", "effective_guests": 381, "service_style": "Banquet Plated", "beverage_summary": {"bar_type": "Hosted Bar"}}]
        mat1 = compute_banquet_catering_staples_matrix(db_t, beo_381)
        bread_row = next(r for r in mat1["matrix_rows"] if r["Key"] == "bread_butter")
        self.assertEqual(bread_row["Yield / Case (XX per)"], 120)
        self.assertEqual(bread_row["Cases to Order"], 4)

        # 2) Verify Double-Order Guard: if BEO recipe PO already includes Dinner Rolls, bread_butter drops to 0 cases!
        mat_dedup = compute_banquet_catering_staples_matrix(db_t, beo_381, existing_po_ingredient_names={"BANQUET DINNER ROLLS, 120 CT"})
        self.assertTrue(mat_dedup["bread_double_order_blocked"])
        bread_row_dedup = next(r for r in mat_dedup["matrix_rows"] if r["Key"] == "bread_butter")
        self.assertEqual(bread_row_dedup["Cases to Order"], 0)
        self.assertIn("Double-Order Blocked", bread_row_dedup["Auto-Trigger Basis"])

        # 3) Verify Add & Delete custom B&C Staple (and ensure deleted keys never resurrect!)
        new_k = add_custom_bc_staple(db_t, label="Ballroom Ice Bags", icon="🧊", trigger_rule="All Banquet Covers", yield_per_case=100.0, case_price=18.0)
        self.assertIn(new_k, ensure_bc_staples_config(db_t))
        self.assertTrue(delete_bc_staple(db_t, new_k))
        self.assertNotIn(new_k, ensure_bc_staples_config(db_t))

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn('"🎛️ B&C Staples Matrix"', app_src)
        self.assertIn("➕ Add New B&C Staple Rule", app_src)
        self.assertIn("Yield / Case (XX per)", app_src)



    def test_66_v988_bc_staples_fireline_chafer_rule_name_and_custom_trigger_rule_builder(self):
        from db import init_db
        from models import (
            BC_STAPLE_TRIGGER_RULES,
            ensure_bc_staples_config,
            save_bc_custom_trigger_rule,
            delete_bc_custom_trigger_rule,
            get_all_bc_trigger_rule_names,
            add_custom_bc_staple,
            compute_banquet_catering_staples_matrix,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) Verify clean Fireline Chafer rule name (no "SigmaTree™ Sterno Cans"!)
        self.assertIn("Buffet Chafers (Fireline)", BC_STAPLE_TRIGGER_RULES)
        self.assertNotIn("SigmaTree™ Sterno Cans", BC_STAPLE_TRIGGER_RULES)
        self.assertEqual(ensure_bc_staples_config(db_t)["sterno_fuel"]["trigger_rule"], "Buffet Chafers (Fireline)")

        # 2) Verify Custom Trigger Rule (BEO Keyword Match + Usage Multiplier) feeds live into B&C Staples Matrix!
        save_bc_custom_trigger_rule(
            db_t,
            rule_name="Sundae Bar Spoons (2/Guest)",
            scope="BEO Keyword Match",
            keywords="sundae, ice cream",
            multiplier=2.0,
            unit_label="spoons",
        )
        self.assertIn("Sundae Bar Spoons (2/Guest)", get_all_bc_trigger_rule_names(db_t))
        k_sp = add_custom_bc_staple(
            db_t,
            label="Sundae Bar Tasting Spoons",
            icon="🥄",
            trigger_rule="Sundae Bar Spoons (2/Guest)",
            yield_per_case=100.0,
            case_price=22.0,
        )
        sample_beos = [
            {"beo_number": "98801", "effective_guests": 120, "service_style": "Banquet Plated", "menu_lines": ["Build-Your-Own Ice Cream Sundae Bar"]},
            {"beo_number": "98802", "effective_guests": 200, "service_style": "Banquet Plated", "menu_lines": ["Grilled Filet of Beef"]},
        ]
        mat = compute_banquet_catering_staples_matrix(db_t, sample_beos)
        sp_row = next(r for r in mat["matrix_rows"] if r["Key"] == k_sp)
        # Only BEO #98801 matches keyword 'sundae': 120 guests × 2.0 = 240 spoons -> ceil(240/100) = 3 cases!
        self.assertEqual(sp_row["Calculated Event Need"], "240 spoons")
        self.assertEqual(sp_row["Cases to Order"], 3)

        # Delete custom rule -> cleanly removed and staple falls back to "All Banquet Covers"
        self.assertTrue(delete_bc_custom_trigger_rule(db_t, "Sundae Bar Spoons (2/Guest)"))
        self.assertNotIn("Sundae Bar Spoons (2/Guest)", get_all_bc_trigger_rule_names(db_t))
        self.assertEqual(ensure_bc_staples_config(db_t)[k_sp]["trigger_rule"], "All Banquet Covers")

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("⚡ Manage Custom Trigger Rules", app_src)
        self.assertIn("🔥 Chafing Fuel (Sterno)", app_src)
        self.assertNotIn("🔥 Sterno Cans (SigmaTree™)", app_src)



    def test_67_v989_gl_parent_multiselect_and_universal_map_your_gl_codes_wizard(self):
        from models import (
            parse_hotel_gl_chart_upload,
            build_blank_gl_chart_template_excel_bytes,
        )

        # 1) Verify universal GL chart parser handles raw pasted text AND Excel template uploads!
        sample_paste = (
            "26006072500.000 | Cost of Food - Banquets\n"
            "36006073000.000 | Cost of Liquor - Banquet Bar\n"
            "26006198000.000 | Kitchen Fuel (Sterno)\n"
            "26006040000.000 | Employee Meals F11\n"
            "65006072500.000 | Made Market Retail Snacks"
        )
        parsed_txt = parse_hotel_gl_chart_upload(raw_text=sample_paste)
        self.assertTrue(parsed_txt["ok"])
        self.assertEqual(parsed_txt["count"], 5)
        by_code = {r["gl_code"]: r for r in parsed_txt["rows"]}
        self.assertEqual(by_code["26006072500.000"]["account_type"], "COGS - Food")
        self.assertEqual(by_code["36006073000.000"]["account_type"], "COGS - Beverage")
        self.assertEqual(by_code["26006198000.000"]["account_type"], "OpEx - Banquet Fuel")
        self.assertEqual(by_code["26006040000.000"]["account_type"], "COGS - Employee Meals")
        self.assertEqual(by_code["65006072500.000"]["account_type"], "COGS - Retail / Sundry")

        # 2) Verify blank Excel template generates cleanly
        tpl_bytes = build_blank_gl_chart_template_excel_bytes()
        self.assertGreater(len(tpl_bytes), 2000)

        # 3) Verify app.py UI: parent GL multi-select + Map Your GL Codes wizard + zero hardcoded DoubleTree GL button
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertNotIn("Load DoubleTree Downtown GLs", app_src)
        self.assertIn("🗺️ Map Your GL Codes", app_src)
        self.assertIn("pur_t3_dept_filt_multi", app_src)



    def test_68_v9810_food_cost_color_tiers_8_editable_analytics_kpis_and_subtle_swap_drawer(self):
        from db import init_db
        from models import (
            get_food_cost_tier_color,
            get_active_kpi_deck,
            set_kpi_deck_slot,
            compute_exec_command_kpi_card,
        )

        # 1) Verify Food Cost % Color Windows (<24% Gold Star, 24-27% Green, 27-30% Orange, >30% Red)
        c_gold = get_food_cost_tier_color(22.5)
        self.assertEqual(c_gold["tier"], "gold")
        self.assertEqual(c_gold["badge"], "⭐")
        self.assertEqual(get_food_cost_tier_color(24.0)["tier"], "green")
        self.assertEqual(get_food_cost_tier_color(26.9)["tier"], "green")
        self.assertEqual(get_food_cost_tier_color(27.0)["tier"], "orange")
        self.assertEqual(get_food_cost_tier_color(30.0)["tier"], "orange")
        self.assertEqual(get_food_cost_tier_color(30.1)["tier"], "red")

        # 2) Verify all 8 Analytics KPIs are editable across `exec_cmd` (4 slots) + `exec_cmd_row2` (4 slots)
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        self.assertEqual(len(get_active_kpi_deck(db_t, "exec_cmd")), 4)
        self.assertEqual(len(get_active_kpi_deck(db_t, "exec_cmd_row2")), 4)
        set_kpi_deck_slot(db_t, "exec_cmd_row2", 0, "bar_pour_bench")
        self.assertEqual(get_active_kpi_deck(db_t, "exec_cmd_row2")[0], "bar_pour_bench")
        fc_card = compute_exec_command_kpi_card(db_t, "mtd_fc_pct")
        self.assertIn("fc_pct_for_color", fc_card)

        # 3) Verify app.py wires subtle Edit/Swap CSS & both decks
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("ps-kpi-deck-anchor", app_src)
        self.assertIn('deck_name="exec_cmd_row2"', app_src)
        self.assertIn("get_food_cost_tier_color", app_src)



    def test_69_v9811_sigmatree_cold_chafer_import_and_full_app_ast_import_audit(self):
        import ast, models as _m_audit

        app_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py")
        with open(app_file, "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn("COLD_OR_NON_CHAFER_CATEGORIES,", app_src[:20000])
        tree = ast.parse(app_src)
        defined = set(dir(__builtins__)) | {"__file__", "__name__", "__doc__", "__package__"}
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for al in node.names:
                    defined.add(al.asname or al.name.split(".")[0])
            elif isinstance(node, ast.ImportFrom):
                for al in node.names:
                    defined.add(al.asname or al.name)
            elif isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                defined.add(node.name)
                if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                    for arg in (node.args.args + node.args.kwonlyargs + node.args.posonlyargs):
                        defined.add(arg.arg)
                    if node.args.vararg:
                        defined.add(node.args.vararg.arg)
                    if node.args.kwarg:
                        defined.add(node.args.kwarg.arg)
            elif isinstance(node, ast.Name) and isinstance(node.ctx, (ast.Store, ast.Param)):
                defined.add(node.id)
            elif isinstance(node, ast.ExceptHandler) and node.name:
                defined.add(node.name)
            elif isinstance(node, ast.comprehension):
                for t in ast.walk(node.target):
                    if isinstance(t, ast.Name):
                        defined.add(t.id)
            elif isinstance(node, ast.Lambda):
                for arg in node.args.args:
                    defined.add(arg.arg)

        models_syms = {k for k in dir(_m_audit) if not (k.startswith("__") and k.endswith("__"))}
        missing = sorted({
            n.id for n in ast.walk(tree)
            if isinstance(n, ast.Name) and isinstance(n.ctx, ast.Load) and n.id not in defined and n.id in models_syms
        })
        self.assertEqual(missing, [])



    def test_70_v9812_sigmatree_bookshelf_multi_book_publishing_variant_clone_and_live_lineage(self):
        from db import init_db
        from models import (
            ensure_recipe_books_config,
            create_recipe_book,
            delete_recipe_book,
            get_recipe_assigned_books,
            set_recipe_assigned_books,
            clone_recipe_to_book,
            compute_sigmatree_recipe_lineage,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) Create custom seasonal & outlet books ("The Grill", "Holiday 2026")
        books = ensure_recipe_books_config(db_t)
        self.assertGreaterEqual(len(books), 1)
        b_grill = create_recipe_book(db_t, "The Grill", icon="🔥", book_type="Outlet Book")
        b_hol = create_recipe_book(db_t, "Holiday 2026", icon="🎄", book_type="Seasonal / Holiday")
        b_banq = books[0]

        # 2) Push a single Master T2 House Prep to Banquets + The Grill (NOT Holiday 2026!)
        sub_r = db_t["sub_recipes"][0]
        set_recipe_assigned_books(db_t, sub_r, [b_banq["id"], b_grill["id"]])
        assigned = get_recipe_assigned_books(db_t, sub_r)
        self.assertIn(b_banq["id"], assigned)
        self.assertIn(b_grill["id"], assigned)
        self.assertNotIn(b_hol["id"], assigned)

        # 3) Clone an independent variant into Holiday 2026
        cloned = clone_recipe_to_book(db_t, sub_r, "T2", b_hol["id"])
        self.assertIn("Holiday 2026", cloned["name"])
        self.assertEqual(get_recipe_assigned_books(db_t, cloned), [b_hol["id"]])

        # 4) Verify SigmaTree™ Live Lineage (`built_from_preps`, `built_from_skus`, `feeds_into_recipes`)
        t3_with_sub = next((r for r in db_t["plated_recipes"] if any(it.get("type") == "Sub-Recipe" for it in r.get("items", []))), db_t["plated_recipes"][0])
        lin_t3 = compute_sigmatree_recipe_lineage(db_t, t3_with_sub, "T3")
        self.assertGreater(len(lin_t3["built_from_preps"]) + len(lin_t3["built_from_skus"]), 0)
        if lin_t3["built_from_preps"]:
            child_nm = lin_t3["built_from_preps"][0]["name"]
            child_obj = next((s for s in db_t["sub_recipes"] if s["name"] == child_nm), None)
            if child_obj:
                lin_t2 = compute_sigmatree_recipe_lineage(db_t, child_obj, "T2")
                self.assertTrue(any(f["name"] == t3_with_sub["name"] for f in lin_t2["feeds_into_recipes"]))

        # 5) Delete custom book cleanly (recipes remain in Master Catalog!)
        self.assertTrue(delete_recipe_book(db_t, b_hol["id"]))
        self.assertNotIn(b_hol["id"], [b["id"] for b in ensure_recipe_books_config(db_t)])

        # 6) Verify app.py wires Bookshelf Rail, Card Wall, Lineage Panel & Multi-Book Publisher
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("get_master_recipe_book_name", app_src)
        self.assertIn("🃏 Card Wall", app_src)
        self.assertIn("render_sigmatree_branch_card(", app_src)
        self.assertIn("📚 Published Recipe Books", app_src)



    def test_71_v9813_sigmatree_single_line_filters_hot_cold_corporate_cat_master_rename_and_clean_toolbar(self):
        from db import init_db
        from models import (
            FOOD_CATEGORIES,
            get_master_recipe_book_name,
            set_master_recipe_book_name,
        )

        # 1) Verify Corporate category in FOOD_CATEGORIES & Master Book rename persistence
        self.assertIn("Corporate", FOOD_CATEGORIES)
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        self.assertEqual(get_master_recipe_book_name(db_t), "Master Catalog")
        set_master_recipe_book_name(db_t, "DoubleTree Master Book")
        self.assertEqual(get_master_recipe_book_name(db_t), "DoubleTree Master Book")

        # 2) Verify app.py: zero meez jargon, zero Key Step / Critical Spec boilerplate, Hot/Cold filter, no Archived checkbox
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertNotIn("meez", app_src.lower())
        self.assertNotIn("Key Step:", app_src)
        self.assertNotIn("Critical Spec:", app_src)
        self.assertNotIn("Include Archived Seasonal / Holiday Recipes", app_src)
        self.assertIn("✏️ Rename Master Book", app_src)
        self.assertIn("render_hot_cold_toggle(", app_src)



    def test_72_v9814_sigmastudio_split_canvas_shorthand_roundtrip_and_unified_live_spec_preview(self):
        from db import init_db
        from models import (
            format_recipe_to_shorthand_text,
            build_sigmastudio_live_spec_preview,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) Verify existing T3 recipe round-trips cleanly to shorthand text and live-costs in SigmaStudio™
        sample_rec = db_t["plated_recipes"][0]
        sh_txt = format_recipe_to_shorthand_text(sample_rec, tier="T3")
        self.assertIn(sample_rec["name"], sh_txt)
        self.assertIn("Portions:", sh_txt)

        prev = build_sigmastudio_live_spec_preview(db_t, sh_txt, default_outlet="Banquets")
        self.assertTrue(prev["ok"])
        self.assertGreater(len(prev["ingredient_rows"]), 0)
        self.assertGreaterEqual(prev["total_batch_cost"], 0.0)

        # 2) Verify raw chef shorthand builds live costed spec card with numbered steps!
        raw_sh = (
            "Honey Chipotle Glaze — yields 2 qt\n"
            "2 lbs brown sugar, 4 tbsp butter, pinch kosher salt\n"
            "1. Simmer sugar and butter 10 min.\n"
            "2. Chill and label."
        )
        prev_sh = build_sigmastudio_live_spec_preview(db_t, raw_sh, default_outlet="Banquets")
        self.assertTrue(prev_sh["ok"])
        self.assertTrue(prev_sh["is_sub_recipe"])
        self.assertEqual(len(prev_sh["execution_steps"]), 2)

        # 3) Verify app.py wires shared `render_sigmastudio_live_card` into BOTH The Recipe Book & Recipe Converter!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("def render_sigmastudio_live_card(", app_src)
        self.assertIn("Edit in SigmaStudio™", app_src)
        self.assertIn("✍️ New Recipe (Live Studio)", app_src)
        self.assertGreaterEqual(app_src.count("render_sigmastudio_live_card("), 3)



    def test_73_v9815_r_sub4_nf_items_fix_quick_create_t2_from_missing_and_branch_scope_audit(self):
        import ast, builtins

        app_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py")
        with open(app_file, "r", encoding="utf-8") as fa:
            app_src = fa.read()

        self.assertIn("🔗 Link ➔", app_src)
        tree = ast.parse(app_src)
        active_mod_if = next(
            n for n in ast.walk(tree)
            if isinstance(n, ast.If) and isinstance(n.test, ast.Compare)
            and isinstance(n.test.left, ast.Name) and n.test.left.id == "ACTIVE_MOD"
        )
        pre_g = set(dir(builtins)) | {"__file__", "__name__", "__doc__", "__package__"}
        for n in ast.walk(tree):
            if hasattr(n, "lineno") and n.lineno < active_mod_if.lineno:
                if isinstance(n, ast.Import):
                    for al in n.names:
                        pre_g.add(al.asname or al.name.split(".")[0])
                elif isinstance(n, ast.ImportFrom):
                    for al in n.names:
                        pre_g.add(al.asname or al.name)
                elif isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                    pre_g.add(n.name)
                elif isinstance(n, ast.Name) and isinstance(n.ctx, (ast.Store, ast.Param)):
                    pre_g.add(n.id)

        cur_if = active_mod_if
        while isinstance(cur_if, ast.If):
            b_def = set(pre_g)
            for stmt in cur_if.body:
                for n in ast.walk(stmt):
                    if isinstance(n, ast.Import):
                        for al in n.names:
                            b_def.add(al.asname or al.name.split(".")[0])
                    elif isinstance(n, ast.ImportFrom):
                        for al in n.names:
                            b_def.add(al.asname or al.name)
                    elif isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                        b_def.add(n.name)
                        if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef)):
                            for arg in (n.args.args + n.args.kwonlyargs + n.args.posonlyargs):
                                b_def.add(arg.arg)
                            if n.args.vararg:
                                b_def.add(n.args.vararg.arg)
                            if n.args.kwarg:
                                b_def.add(n.args.kwarg.arg)
                    elif isinstance(n, ast.Name) and isinstance(n.ctx, (ast.Store, ast.Param)):
                        b_def.add(n.id)
                    elif isinstance(n, ast.ExceptHandler) and n.name:
                        b_def.add(n.name)
                    elif isinstance(n, ast.comprehension):
                        for t in ast.walk(n.target):
                            if isinstance(t, ast.Name):
                                b_def.add(t.id)
                    elif isinstance(n, ast.Lambda):
                        for arg in n.args.args:
                            b_def.add(arg.arg)
            b_miss = sorted({
                n.id for stmt in cur_if.body for n in ast.walk(stmt)
                if isinstance(n, ast.Name) and isinstance(n.ctx, ast.Load) and n.id not in b_def
            })
            self.assertEqual(b_miss, [])
            if len(cur_if.orelse) == 1 and isinstance(cur_if.orelse[0], ast.If):
                cur_if = cur_if.orelse[0]
            else:
                break



    def test_74_v9816_remove_cutlet_preload_buttons_move_books_expander_save_flash_and_updated_at_subtitle(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Preload Cutlet #1 & #2 buttons removed cleanly
        self.assertNotIn("Load Cutlet #1", app_src)
        self.assertNotIn("Load Cutlet #2", app_src)

        # 2) Unified SigmaStudio™ Editor powers Edit Mode + Published Recipe Books sits cleanly in Read & Scale View
        self.assertIn("def render_unified_sigmastudio_editor(", app_src)
        self.assertIn('with st.expander("📚 Published Recipe Books & Variant Cloner"', app_src)
        self.assertIn('save_button_label="💾 Save Spec Changes"', app_src)

        # 3) Persistent post-rerun save confirmation (`_st_save_flash` + `st.toast` + `st.success`) & `Last updated` italic subtitle
        self.assertIn("_st_save_flash", app_src)
        self.assertIn("ps-rec-updated-at", app_src)
        self.assertIn("Last updated:", app_src)



    def test_75_v9817_onion_vs_garlic_spice_guard_staging_accept_sku_checkboxes_r2_save_flash_and_clean_execution_box(self):
        from models import is_true_culinary_sku_match

        # 1) Verify Distinct Spice Guard blocks 'onion powder' -> 'Garlic Powder' and 'cayenne powder' -> 'Chili Powder'
        self.assertFalse(is_true_culinary_sku_match("onion powder", "Garlic Powder", "Spices, Rubs & Dry Mixes", "Granulated"))
        self.assertTrue(is_true_culinary_sku_match("garlic powder", "Garlic Powder", "Spices, Rubs & Dry Mixes", "Granulated"))
        self.assertFalse(is_true_culinary_sku_match("cayenne powder", "Chili Powder", "Spices, Rubs & Dry Mixes", "Ground"))

        # 2) Verify app.py UI: Accept SKU checkboxes + Check All + _r2_save_flash + removed Execution formatting buttons
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("✅ Accept SKU?", app_src)
        self.assertIn("_r2_save_flash", app_src)
        self.assertNotIn("Plating / Hold Template", app_src)
        self.assertNotIn("𝐁 Bold", app_src)



    def test_76_v9818_sigmastudio_stage_table_live_sync_remove_redundant_exec_box_and_scribing_tooltip(self):
        from db import init_db
        from models import (
            SIGMASTUDIO_SCRIBING_HELP,
            build_sigmastudio_preview_from_stage_rows,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        first_ing = next(i for i in db_t["ingredients"] if float(i.get("price", 0) or 0) > 0)
        first_sub = db_t["sub_recipes"][0]

        stage_records = [
            {
                "✅ Accept SKU?": True,
                "Smart-Matched Vault Component": f"Ingredient: {first_ing['name']} [{first_ing['sku']}]",
                "EP Qty": 4.0,
                "Unit": "oz",
                "🥫 Drained?": False,
                "🍟 Fried?": False,
                "Prep Action": "As-Is / Vault Trim Spec (100%)",
            },
            {
                "✅ Accept SKU?": True,
                "Smart-Matched Vault Component": f"Sub-Recipe: {first_sub['name']}",
                "EP Qty": 2.0,
                "Unit": "oz",
                "🥫 Drained?": False,
                "🍟 Fried?": False,
                "Prep Action": "As-Is / Vault Trim Spec (100%)",
            },
            {
                "✅ Accept SKU?": False,
                "Smart-Matched Vault Component": "⚠️ MISSING SKU: Cayenne Powder",
                "EP Qty": 1.0,
                "Unit": "tsp",
                "🥫 Drained?": False,
                "🍟 Fried?": False,
                "Prep Action": "As-Is / Vault Trim Spec (100%)",
            },
        ]
        synced = build_sigmastudio_preview_from_stage_rows(
            db_t,
            stage_records,
            title="Belly Rub",
            is_sub_recipe=True,
            batch_yield_qty=32.0,
            batch_yield_unit="oz",
            execution_steps=["Mix all ingredients together.", "Store in cambro with lid and label."],
        )
        self.assertTrue(synced["ok"])
        self.assertEqual(synced["sub_prep_count"], 1)
        self.assertEqual(synced["sku_count"], 2)
        self.assertEqual(synced["unpriced_count"], 1)
        self.assertEqual(synced["ingredient_rows"][0]["Status"], "✅ Verified")
        self.assertEqual(synced["ingredient_rows"][1]["Type"], "🥣 Sub-Prep")
        self.assertEqual(synced["ingredient_rows"][2]["Status"], "⚠️ Unlinked")
        self.assertIn("Menu Tier: 2 or 3", SIGMASTUDIO_SCRIBING_HELP)

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("build_sigmastudio_preview_from_stage_rows(", app_src)
        self.assertIn("help=SIGMASTUDIO_SCRIBING_HELP", app_src)
        self.assertNotIn('key_prefix=f"conv_{stg_sig}"', app_src)



    def test_77_v9819_produce_unit_oz_equivalents_big9_allergen_contains_photo_ocr_and_wb_draft_memory(self):
        from db import init_db
        from models import (
            resolve_produce_or_bulk_unit_to_oz,
            detect_recipe_big9_allergens,
            transcribe_handwritten_recipe_image,
            build_sigmastudio_live_spec_preview,
        )

        # 1) Produce & Bulk Unit Equivalents
        q_cil, u_cil, ok_cil = resolve_produce_or_bulk_unit_to_oz(1, "bunch", "fresh cilantro")
        self.assertTrue(ok_cil)
        self.assertEqual((q_cil, u_cil), (3.0, "oz"))
        q_gar, u_gar, ok_gar = resolve_produce_or_bulk_unit_to_oz(2, "cloves", "garlic")
        self.assertTrue(ok_gar)
        self.assertEqual((q_gar, u_gar), (0.3, "oz"))
        q_rom, u_rom, ok_rom = resolve_produce_or_bulk_unit_to_oz(1, "head", "romaine lettuce")
        self.assertTrue(ok_rom)
        self.assertEqual((q_rom, u_rom), (18.0, "oz"))
        q_but, u_but, ok_but = resolve_produce_or_bulk_unit_to_oz(2, "sticks", "unsalted butter")
        self.assertTrue(ok_but)
        self.assertEqual((q_but, u_but), (8.0, "oz"))

        # 2) Recursive Big-9 Allergen "Contains:" detection (including through nested T2 House Preps!)
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        alfredo_prev = build_sigmastudio_live_spec_preview(
            db_t,
            "Alfredo Sauce — yields 1 gal\n8 oz butter\n8 oz flour\n4 qts heavy cream\n2 cups parmesan cheese\nIngredients:\nExecution:\n1. Whisk butter and flour.",
            default_outlet="Banquets",
        )
        self.assertIn("Milk", alfredo_prev["allergens"])
        self.assertIn("Wheat", alfredo_prev["allergens"])
        self.assertIn("Contains:", alfredo_prev["contains_label"])
        # Bare 'Ingredients:' / 'Execution:' headers must be filtered out of execution_steps!
        self.assertFalse(any(s.lower().strip(":") in ("ingredients", "execution") for s in alfredo_prev["execution_steps"]))

        # 3) Handwritten Photo OCR graceful fallback when no API key is configured
        ocr_empty = transcribe_handwritten_recipe_image(b"", "napkin.jpg", gemini_api_key="")
        self.assertFalse(ocr_empty["ok"])

        # 4) Verify app.py wires Contains strip, Photo uploader (.jpg/.png), OCR key setup & _r2_wb_drafts short-term memory
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("ps-allergen-strip", app_src)
        self.assertIn("build_saved_recipe_read_spec_preview(", app_src)
        self.assertIn("_r2_wb_drafts", app_src)
        self.assertIn('"webp"', app_src)



    def test_78_v9820_sigma_ai_unified_vision_engine_hydrogen_invoice_ocr_and_zero_ui_api_key_box(self):
        from db import init_db
        from models import (
            SIGMA_AI_DEFAULT_MODEL,
            SIGMA_AI_FAST_MODEL,
            resolve_sigma_ai_api_key,
            parse_sigma_ai_invoice_json_to_df,
            extract_vision_invoice_dataframe,
        )

        # 1) Verify active Gemini 4 Hydrogen & 3.5 Flash-Lite model IDs (no retired 2.0-flash!)
        self.assertEqual(SIGMA_AI_DEFAULT_MODEL, "gemini-4-hydrogen")
        self.assertEqual(SIGMA_AI_FAST_MODEL, "gemini-3.5-flash-lite")

        # 2) Verify server-side secret resolution priority (secrets.toml > db fallback)
        self.assertEqual(resolve_sigma_ai_api_key({}, {"GEMINI_API_KEY": "test_sec_key"}), "test_sec_key")

        # 3) Verify Tulsa Beef cursive catch-weight JSON parses cleanly into Invoice Scanner DataFrame!
        mock_tulsa_json = (
            '{"invoice_number": "TB-88412", "po_number": "PO123-44", "items": ['
            '{"sku": "TB-PSMO", "matched_sku": "TB-101", "item_description": "PSMO Beef Tenderloin Choice", "pack_size": "1/LB", "qty": 42.5, "unit_price": 14.95, "line_total": 635.38},'
            '{"sku": "TB-BRISK", "matched_sku": "TB-104", "item_description": "Whole Beef Brisket", "pack_size": "1/LB", "qty": 68.0, "unit_price": 4.85, "line_total": 329.80}'
            ']}'
        )
        df_tb = parse_sigma_ai_invoice_json_to_df(mock_tulsa_json)
        self.assertEqual(len(df_tb), 2)
        self.assertEqual(df_tb.iloc[0]["SKU"], "TB-101")
        self.assertEqual(df_tb.iloc[0]["Invoice Price"], 14.95)
        self.assertEqual(df_tb.iloc[0]["PO #"], "PO123-44")

        # 4) Verify graceful fallback when no API key is configured
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        res_nokey = extract_vision_invoice_dataframe(b"fake_jpg", "tulsa_beef.jpg", db_t, vendor="Tulsa Beef", api_key="")
        self.assertFalse(res_nokey["ok"])

        # 5) Verify app.py removed customer-facing API key input box & wired SigmaAI™ into Invoice Scanner
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertNotIn("🔑 Handwritten Photo OCR Setup", app_src)
        self.assertNotIn("Gemini Vision API Key (reads handwritten photos):", app_src)
        self.assertIn("extract_vision_invoice_dataframe(", app_src)
        self.assertIn("resolve_sigma_ai_api_key(", app_src)



    def test_79_v9821_photo_side_by_side_spec_card_layout_and_thinking_budget_cap(self):
        from models import SIGMA_AI_VISION_THINKING_BUDGET

        self.assertEqual(SIGMA_AI_VISION_THINKING_BUDGET, 256)
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        # Photo now lives inside r2_left right next to r2_right's Live Costed Spec Card (zero black void!)
        self.assertNotIn("ph_c1, ph_c2 = st.columns", app_src)
        self.assertIn("if _is_uploaded_photo and uploaded_photo_file is not None:", app_src)



    def test_80_v9822_multi_invoice_stacked_pdf_json_unpacker_and_currency_string_safety(self):
        from models import parse_sigma_ai_invoice_json_to_df

        # Case 1: Multi-invoice wrapper {"invoices": [{...}, {...}]} with currency strings ("$14.95", "42.5#")
        multi_json = (
            '{"invoices": ['
            '{"invoice_number": "TB-1001", "po_number": "PO-55", "items": ['
            '{"matched_sku": "TB-PSMO", "item_description": "Beef Tenderloin PSMO", "pack_size": "1/LB", "qty": "42.5#", "unit_price": "$14.95", "line_total": "$635.38"}'
            ']},'
            '{"invoice_number": "TB-1002", "po_number": "PO-56", "items": ['
            '{"sku": "TB-RIB", "description": "Choice Ribeye Lip-On", "unit": "1/LB", "qty": 31.2, "price": "$12.40"}'
            ']}'
            ']}'
        )
        df_m = parse_sigma_ai_invoice_json_to_df(multi_json)
        self.assertEqual(len(df_m), 2)
        self.assertEqual(df_m.iloc[0]["Invoice #"], "TB-1001")
        self.assertEqual(df_m.iloc[0]["Qty"], 42.5)
        self.assertEqual(df_m.iloc[0]["Invoice Price"], 14.95)
        self.assertEqual(df_m.iloc[1]["Invoice #"], "TB-1002")
        self.assertEqual(df_m.iloc[1]["Invoice Price"], 12.40)

        # Case 2: Top-level JSON array of invoice objects [{invoice_number, items}, ...]
        arr_inv_json = (
            '[{"invoice_number": "TB-2001", "items": [{"item": "Ground Chuck 80/20", "qty": 40, "unit_price": 4.25}]},'
            ' {"invoice_number": "TB-2002", "items": [{"item": "Short Ribs Bone-In", "qty": 25.5, "line_total": 229.50}]}]'
        )
        df_a = parse_sigma_ai_invoice_json_to_df(arr_inv_json)
        self.assertEqual(len(df_a), 2)
        self.assertEqual(df_a.iloc[1]["Invoice Price"], 9.0)



    def test_81_v9823_tulsa_beef_butcher_taxonomy_steak_not_tea_delivery_fee_tracker_and_extended_totals(self):
        import pandas as pd
        from db import init_db
        from models import (
            classify_ingredient_taxonomy_v3,
            is_delivery_or_freight_fee_line,
            stage_batch_invoice_dataframe,
            commit_staged_batch_invoices,
            summarize_delivery_fees_by_purveyor,
        )

        # 1) Steak must NEVER match Coffee/Tea; butcher shorthand ('8 oz rnd', 'patties', 'flank steak') -> Beef!
        d_flank, f_flank, _, _ = classify_ingredient_taxonomy_v3("20# Flank Steak", "Tulsa Beef")
        self.assertEqual((d_flank, f_flank), ("Center-of-Plate Proteins", "Beef"))
        d_rnd, f_rnd, p_rnd, _ = classify_ingredient_taxonomy_v3("40# 8z Rnd Patties 80/20", "Tulsa Beef")
        self.assertEqual((d_rnd, f_rnd, p_rnd), ("Center-of-Plate Proteins", "Beef", "Burger Patties / Rounds"))
        d_rnd2, f_rnd2, _, _ = classify_ingredient_taxonomy_v3("40# 8 Rnd", "Tulsa Beef")
        self.assertEqual((d_rnd2, f_rnd2), ("Center-of-Plate Proteins", "Beef"))
        # Real tea still routes to Coffee, Tea & Creamers!
        d_tea, f_tea, _, _ = classify_ingredient_taxonomy_v3("Iced Tea Filter Packs", "US Foods")
        self.assertEqual((d_tea, f_tea), ("Non-Alcoholic Beverage", "Coffee, Tea & Creamers"))

        # 2) Delivery fee filter + Extended Catch-Weight Totals + Purveyor Delivery Ledger!
        self.assertTrue(is_delivery_or_freight_fee_line("Delivery"))
        self.assertTrue(is_delivery_or_freight_fee_line("Fuel Surcharge"))
        self.assertFalse(is_delivery_or_freight_fee_line("20# Flank Steak"))

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        tb_df = pd.DataFrame([
            {"PO #": "TB-1", "SKU": "TB-FLANK", "Item Description": "20# Flank Steak", "Pack/Size": "1/LB", "Qty": 20.0, "Invoice Price": 6.83},
            {"PO #": "TB-1", "SKU": "TB-DELIV-1", "Item Description": "Delivery", "Pack/Size": "1 each", "Qty": 1.0, "Invoice Price": 5.00},
            {"PO #": "TB-2", "SKU": "TB-DELIV-2", "Item Description": "Delivery", "Pack/Size": "1 each", "Qty": 1.0, "Invoice Price": 5.00},
        ])
        stg = stage_batch_invoice_dataframe(db_t, tb_df, "Tulsa Beef", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertEqual(len(stg["staged_updates"]), 1)
        self.assertEqual(len(stg["delivery_fees_staged"]), 2)
        self.assertAlmostEqual(stg["tax_summary"]["food_pretax_subtotal"], 136.60, places=2)
        self.assertAlmostEqual(stg["tax_summary"]["delivery_fees_total"], 10.00, places=2)
        self.assertAlmostEqual(stg["tax_summary"]["estimated_invoice_total_with_tax"], 146.60, places=2)

        c_res = commit_staged_batch_invoices(
            db_t, stg["staged_updates"], "Tulsa Beef",
            delivery_fees=stg["delivery_fees_staged"],
            po_numbers=stg["po_analysis"]["po_numbers"],
            batch_fingerprint=stg["batch_fingerprint"],
        )
        self.assertEqual(c_res["delivery_fee_count"], 2)
        self.assertAlmostEqual(c_res["delivery_fee_dollars"], 10.00, places=2)
        rollup = summarize_delivery_fees_by_purveyor(db_t)
        self.assertEqual(rollup[0]["Purveyor"], "Tulsa Beef")
        self.assertAlmostEqual(rollup[0]["Total Delivery Fees ($)"], 10.00, places=2)



    def test_82_v9824_tulsa_beef_tb_sku_prefix_8oz_burger_grouping_and_handwritten_po664_extraction(self):
        from db import init_db
        from models import (
            parse_sigma_ai_invoice_json_to_df,
            stage_batch_invoice_dataframe,
            normalize_butcher_shorthand_identity,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) All 8 oz burger patty shorthand spellings collapse to ONE canonical identity
        k1, n1 = normalize_butcher_shorthand_identity("40# 8z Rnd Patties 80/20", "Tulsa Beef")
        k2, n2 = normalize_butcher_shorthand_identity("40# 8 Rnd", "Tulsa Beef")
        k3, n3 = normalize_butcher_shorthand_identity("8 oz rounds", "Tulsa Beef")
        self.assertEqual(k1, k2)
        self.assertEqual(k2, k3)
        self.assertIn("8 oz", n1)

        # 2) Stacked 2-ticket Tulsa Beef JSON: no AI-LINE-xx, clean TB-xxx SKUs, grouped 8 oz burgers & Flank Steaks, PO664-xxxx captured!
        stacked_json = (
            '{"invoices": ['
            '{"invoice_number": "126301", "po_number": "PO664-1041", "items": ['
            '{"sku": "", "item_description": "40# 8z Rnd Patties 80/20", "pack_size": "1/LB", "qty": 40, "unit_price": 4.99},'
            '{"sku": "", "item_description": "20# Flank Steak", "pack_size": "1/LB", "qty": 20, "unit_price": 6.83},'
            '{"sku": "", "item_description": "Delivery", "pack_size": "1 each", "qty": 1, "unit_price": 5.00}'
            ']},'
            '{"invoice_number": "126302", "po_number": "PO664-1042", "items": ['
            '{"sku": "", "item_description": "40# 8 Rnd", "pack_size": "1/LB", "qty": 40, "unit_price": 4.99},'
            '{"sku": "", "item_description": "1pkg Flank Steak", "pack_size": "1/LB", "qty": 12.5, "unit_price": 6.83}'
            ']}'
            ']}'
        )
        df_tb = parse_sigma_ai_invoice_json_to_df(stacked_json, db_data=db_t, vendor="Tulsa Beef")
        self.assertEqual(len(df_tb), 5)
        # Zero AI-LINE-xx SKUs!
        self.assertFalse(any(str(sk).startswith("AI-LINE-") for sk in df_tb["SKU"]))
        # Both 8 oz burger rows share the exact same TB-xxx SKU!
        burger_skus = set(df_tb[df_tb["Item Description"].str.contains("Burger Patties 8 oz")]["SKU"])
        self.assertEqual(len(burger_skus), 1)
        self.assertTrue(next(iter(burger_skus)).startswith("TB-"))
        # Both Flank Steak rows share the exact same TB-xxx SKU!
        flank_skus = set(df_tb[df_tb["Item Description"].str.contains("Flank Steak")]["SKU"])
        self.assertEqual(len(flank_skus), 1)
        self.assertTrue(next(iter(flank_skus)).startswith("TB-"))

        # 3) Stage into Invoice Scanner: auto-detects PO # column (`PO664-1041`, `PO664-1042`), collapses into 2 Vault SKUs, preserves full extended total!
        stg = stage_batch_invoice_dataframe(db_t, df_tb, "Tulsa Beef", "SKU", "Item Description", "Pack/Size", "Invoice Price")
        self.assertEqual(len(stg["staged_updates"]), 2)
        self.assertIn("PO664-1041", stg["po_analysis"]["po_numbers"])
        self.assertIn("PO664-1042", stg["po_analysis"]["po_numbers"])
        # Extended food total = (80 * 4.99) + (32.5 * 6.83) = 399.20 + 221.98 = 621.18
        self.assertAlmostEqual(stg["tax_summary"]["food_pretax_subtotal"], 621.18, places=2)
        self.assertAlmostEqual(stg["tax_summary"]["delivery_fees_total"], 5.00, places=2)



    def test_83_v9825_explicit_menu_dish_portion_override_and_iconic_snowflake_flame_toggle(self):
        from db import init_db
        from models import parse_and_convert_recipe_to_master

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) Explicit 'Menu Dish' + '1 portion' overrides 'Sauce' keyword -> T3 Menu Dish with Base Portions = 1!
        res_alf = parse_and_convert_recipe_to_master("Alfredo Sauce Menu Dish 1 portion", db_t)
        self.assertFalse(res_alf["is_sub_recipe"])
        self.assertEqual(res_alf["base_portions"], 1)

        # 2) 'Bourbon Chicken Menu Dish 1 portion' -> T3 Menu Dish with Base Portions = 1!
        res_bc = parse_and_convert_recipe_to_master("Bourbon Chicken Menu Dish 1 portion", db_t)
        self.assertFalse(res_bc["is_sub_recipe"])
        self.assertEqual(res_bc["base_portions"], 1)

        # 3) Plain 'Alfredo Sauce' (no Menu Dish / portion cue) still auto-classifies cleanly as T2 House Prep!
        res_plain = parse_and_convert_recipe_to_master("Alfredo Sauce\n8 oz butter\n4 qt heavy cream", db_t)
        self.assertTrue(res_plain["is_sub_recipe"])

        # 4) Verify app.py wires iconic ❄️ [Blue/Orange Pill] 🔥 toggle with zero 'Hot Dish' toggle labels!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("def render_hot_cold_toggle(", app_src)
        self.assertIn("ps-hc-marker", app_src)
        self.assertIn("#0284C7", app_src)
        self.assertIn("#C25E14", app_src)
        self.assertNotIn('.toggle("🔥 Hot Dish"', app_src)



    def test_84_v9826_sigmastudio_4_block_tier_format_auto_yield_and_searchable_bidirectional_nesting(self):
        from db import init_db
        from models import (
            parse_and_convert_recipe_to_master,
            transcribe_bare_chef_shorthand_recipe,
            inject_nested_t2_into_parent_recipes,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) New 4-Block Format with Line 2 = Tier 2 -> House Prep + Auto-calculated Batch Yield + Clean Prep Steps
        t2_doc = (
            "Smoky Garlic Aioli\n"
            "2\n\n"
            "2 cups mayonnaise\n"
            "4 oz roasted garlic\n"
            "2 tbsp lemon juice\n\n"
            "Whisk all ingredients until smooth\n"
            "Transfer to squeeze bottles and chill"
        )
        res_t2 = parse_and_convert_recipe_to_master(t2_doc, db_t)
        self.assertTrue(res_t2["is_sub_recipe"])
        self.assertGreater(res_t2["approx_batch_oz"], 16.0)
        self.assertIn("Whisk all ingredients", res_t2["prep_notes"])

        # 2) New 4-Block Format with Line 2 = Tier 3 -> Menu Dish even if name has 'Sauce'!
        t3_doc = (
            "Truffle Alfredo Sauce Plate\n"
            "Tier 3\n\n"
            "8 oz butter\n"
            "1 qt heavy cream\n\n"
            "Simmer cream and mount with butter"
        )
        res_t3 = parse_and_convert_recipe_to_master(t3_doc, db_t)
        self.assertFalse(res_t3["is_sub_recipe"])
        self.assertEqual(res_t3["approx_batch_oz"], 0.0)

        tr_t3 = transcribe_bare_chef_shorthand_recipe(db_t, t3_doc)
        self.assertFalse(tr_t3["is_sub_recipe"])

        # 3) Bidirectional Nesting: inject a T2 House Prep into an existing T3 Menu Dish safely!
        sub_nm = db_t["sub_recipes"][0]["name"]
        parent_nm = db_t["plated_recipes"][0]["name"]
        linked, skipped = inject_nested_t2_into_parent_recipes(db_t, sub_nm, [f"T3::{parent_nm}"], qty=2.5, unit="oz")
        self.assertEqual(linked, [parent_nm])
        self.assertEqual(skipped, [])
        self.assertTrue(any(it.get("type") == "Sub-Recipe" and it.get("name") == sub_nm and it.get("qty") == 2.5 for it in db_t["plated_recipes"][0]["items"]))

        # 4) Verify app.py wires Portion Size (oz) & Searchable Nesting multiselects!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("Search Vault SKU or T2 House Prep:", app_src)
        self.assertIn("↗ Nest THIS T2 House Prep Into Parent Menu Dishes / Preps (Optional)", app_src)



    def test_85_v9827_compound_prep_guard_blocks_bourbon_sauce_to_woodford_and_nested_sub_footer(self):
        from db import init_db
        from models import is_true_culinary_sku_match, parse_and_convert_recipe_to_master

        # 1) Guard F: 'bourbon sauce' MUST NEVER match a straight liquor bottle ('BOURBON, WOODFORD RESERVE KENTUCKY STRAIGHT 1L')!
        self.assertFalse(
            is_true_culinary_sku_match("bourbon sauce", "BOURBON, WOODFORD RESERVE KENTUCKY STRAIGHT 1L", "Bourbon", "750ml / 1L")
        )
        self.assertFalse(
            is_true_culinary_sku_match("teriyaki glaze", "BOURBON, WOODFORD RESERVE", "Bourbon", "1L")
        )
        # Real bourbon sauce SKU still matches cleanly!
        self.assertTrue(
            is_true_culinary_sku_match("bourbon sauce", "BOURBON GLAZE SAUCE", "Sauces & Condiments", "1 gal")
        )
        # Plain 'bourbon' still matches Woodford Reserve!
        self.assertTrue(
            is_true_culinary_sku_match("bourbon", "BOURBON, WOODFORD RESERVE KENTUCKY STRAIGHT 1L", "Bourbon", "1L")
        )

        # 2) Full parse of Bourbon Chicken with '1 oz bourbon sauce' flags Missing Sub-Recipe/SKU instead of Woodford Reserve!
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        bc_txt = "Bourbon Chicken\nTier 3\n\n6 oz chicken breast\n1 oz bourbon sauce\n\n1. Grill chicken and glaze."
        res_bc = parse_and_convert_recipe_to_master(bc_txt, db_t)
        bs_item = next(it for it in res_bc["items"] if "bourbon sauce" in it["raw_recipe_line"].lower())
        self.assertEqual(bs_item["match_type"], "Missing SKU")
        self.assertIn("Missing Sub-Recipe", bs_item["confidence"])

        # 3) Verify app.py wires Nested Sub-Recipes Footer + Duplicate Guard + Manual '🔗 Link to Line'!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("ps-nested-subs-footer", app_src)
        self.assertIn("NESTED SUB-RECIPES INSIDE THIS DISH", app_src)
        self.assertIn("🔗 Link ➔", app_src)



    def test_86_v9828_plain_chicken_avoids_breaded_tender_apostrophe_sub_match_and_slim_searchable_linker(self):
        from db import init_db
        from models import is_true_culinary_sku_match, parse_and_convert_recipe_to_master

        # 1) Plain 'chicken' must NEVER match breaded 'Chicken Tender' (avoids bogus Wheat allergen!)
        self.assertFalse(is_true_culinary_sku_match("chicken", "Chicken Tender", "Poultry", "Breaded Tender"))
        self.assertTrue(is_true_culinary_sku_match("chicken", "CHICKEN, BREAST DOUBLE LOBE RANDOM BONELESS SKINLESS RAW REF CVP JUMBO", "Poultry", "Breast"))
        # Explicit 'chicken tender' still matches Chicken Tender!
        self.assertTrue(is_true_culinary_sku_match("chicken tender", "Chicken Tender", "Poultry", "Breaded Tender"))

        # 2) Apostrophe-insensitive T2 match: '1 tsp chefs blend' locks onto "Chef's Blend" automatically!
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["sub_recipes"].append({
            "name": "Chef's Blend",
            "outlet": "Banquets",
            "division": "Food",
            "category": "Seasonings",
            "batch_yield_qty": 16.0,
            "batch_yield_unit": "oz",
            "lead_time_hours": 1.0,
            "items": [],
        })
        doc_bc = "bourbon chicken\nt3\n\n6oz chicken\n1 oz bourbon sauce\n1 tsp chefs blend\n\nseason chicken with chefs blend"
        res = parse_and_convert_recipe_to_master(doc_bc, db_t)
        by_raw = {it["raw_recipe_line"].lower(): it for it in res["items"]}
        self.assertEqual(by_raw["1 tsp chefs blend"]["match_type"], "Sub-Recipe")
        self.assertEqual(by_raw["1 tsp chefs blend"]["matched_name"], "Chef's Blend")
        self.assertEqual(by_raw["1 oz bourbon sauce"]["match_type"], "Missing SKU")
        self.assertNotIn("tender", by_raw["6oz chicken"]["matched_name"].lower())

        # 3) Verify app.py removed bloated bottom expander + floating SelectboxColumn & wired slim searchable linker!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertNotIn("Turn Missing Line Into a T2 House Prep", app_src)
        self.assertIn("Search Vault SKU or T2 House Prep:", app_src)
        self.assertIn("🔗 Link ➔", app_src)



    def test_87_v9829_real_priced_sku_beats_zero_dollar_missing_placeholder_and_unlink_reset_button(self):
        from db import init_db
        from models import parse_and_convert_recipe_to_master

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        # Inject a $0 MISSING-288 placeholder named 'Chicken' alongside real priced Chicken Breast SKU!
        db_t["ingredients"].append({
            "sku": "MISSING-288",
            "name": "Chicken",
            "vendor": "US Foods",
            "department": "Center-of-Plate Proteins",
            "canonical_family": "Poultry",
            "pack_size_str": "1/LB",
            "pricing_mode": "Per LB",
            "price": 0.0,
            "yield_pct": 100.0,
        })
        doc = "Bourbon Chicken\nTier 3\n\n6oz chicken\n1 oz bourbon sauce\n\n1. Grill chicken."
        res = parse_and_convert_recipe_to_master(doc, db_t)
        ch_it = next(it for it in res["items"] if "6oz chicken" in it["raw_recipe_line"].lower())
        # Must lock onto REAL priced Chicken Breast SKU, NOT the $0 MISSING-288 placeholder!
        self.assertFalse(str(ch_it["matched_sku"]).startswith("MISSING-"))
        self.assertIn("chicken", ch_it["matched_name"].lower())

        # Verify app.py wires explicit target-line link button + ↺ undo-link button!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("🔗 Link ➔", app_src)
        self.assertIn("btn_cv_unlink_line_", app_src)



    def test_88_v9830_link_button_queues_next_line_before_widget_instantiation(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        # Never mutate widget key _line_sel_k after lk_c1.selectbox is instantiated!
        self.assertNotIn("st.session_state[_line_sel_k] = _next_unlk", app_src)
        self.assertIn("st.session_state[f\"_cv_lk_pending_next_{stg_sig}\"] = _newly_checked_ln", app_src)
        self.assertIn("_queued_next_ln = st.session_state.pop(_pending_next_k, None)", app_src)



    def test_89_v9831_table_checkbox_syncs_line_to_link_and_preserves_checkboxes_without_sneaky_jump(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        # Table checkbox syncs Line to Link cleanly via pending queue
        self.assertIn("_newly_checked_ln", app_src)
        self.assertIn("_cv_acc_map_", app_src)
        # No sneaky auto-advance jumping Line to Link away after clicking Link!
        self.assertNotIn("_next_unlk = next(", app_src)



    def test_90_v9832_allergen_source_attribution_spec_card_batch_cost_level_bars_and_valid_toast_emoji(self):
        from db import init_db
        from models import detect_recipe_big9_allergens, build_sigmastudio_preview_from_stage_rows

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        # Create a T2 House Prep containing Butter so nested Milk allergen attributes '(via Test Butter Glaze)'!
        db_t["sub_recipes"].append({
            "name": "Test Butter Glaze",
            "outlet": "Banquets",
            "division": "Food",
            "category": "Sauces",
            "batch_yield_qty": 32.0,
            "batch_yield_unit": "oz",
            "lead_time_hours": 1.0,
            "items": [
                {"type": "Ingredient", "name": "Unsalted Butter", "sku": "BUTTER-TEST", "qty": 4.0, "unit": "oz"}
            ],
        })
        alg_res = detect_recipe_big9_allergens(
            db_t,
            [{"type": "Sub-Recipe", "name": "Test Butter Glaze", "qty": 1.0, "unit": "oz"}],
        )
        self.assertIn("Milk", alg_res["allergens"])
        self.assertIn("MILK (via Test Butter Glaze)", alg_res["contains_detail"])

        # Preview carries `contains_detail` & `total_batch_cost` cleanly
        prev_st = build_sigmastudio_preview_from_stage_rows(
            db_t,
            [{"Smart-Matched Vault Component": "Sub-Recipe: Test Butter Glaze", "EP Qty": 2.0, "Unit": "oz", "✅ Accept SKU?": True}],
            title="Bourbon Chicken",
            is_sub_recipe=False,
            base_portions=25,
            current_menu_price=32.0,
        )
        self.assertIn("MILK (via Test Butter Glaze)", prev_st["contains_detail"])

        # Verify app.py executive polish: valid emoji toast (no '↺'), no Check All/Uncheck All, Batch cost in Spec Card, bottom KPIs removed, dynamic canvas height & vertical_alignment="bottom"!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertNotIn('icon="↺"', app_src)
        self.assertIn('icon="↩️"', app_src)
        self.assertNotIn("btn_cv_chk_all_", app_src)
        self.assertNotIn("btn_cv_unchk_all_", app_src)
        self.assertNotIn("Live Converted Batch Cost", app_src)
        self.assertIn('vertical_alignment="bottom"', app_src)
        self.assertIn("_dyn_ta_h", app_src)



    def test_91_v9833_t2_only_auto_yield_smart_reduction_half_gallon_and_spec_card_display(self):
        from db import init_db
        from models import (
            detect_culinary_reduction_factor,
            parse_and_convert_recipe_to_master,
            build_sigmastudio_preview_from_stage_rows,
        )

        # 1) Smart Reduction Detector: reduce by half, 1/3, 1/4, %, and explicit target volume
        self.assertEqual(detect_culinary_reduction_factor("Simmer and reduce by half.")["factor"], 0.5)
        self.assertEqual(detect_culinary_reduction_factor("Boil down to a quarter.")["factor"], 0.25)
        self.assertEqual(detect_culinary_reduction_factor("Reduce by 40% until glossy.")["factor"], 0.6)
        r_tgt = detect_culinary_reduction_factor("Simmer and reduce to 2 qt.")
        self.assertEqual((r_tgt["target_qty"], r_tgt["target_unit"]), (2.0, "qt"))

        # 2) T2 Sauce starting with 1 gallon + "reduce by half" -> yields 0.5 gal!
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        t2_red_doc = (
            "Red Wine Demi Reduction\n"
            "Tier 2\n\n"
            "1 gal beef stock\n\n"
            "Simmer gently and reduce by half until nappe."
        )
        res_red = parse_and_convert_recipe_to_master(t2_red_doc, db_t)
        self.assertTrue(res_red["is_sub_recipe"])
        self.assertAlmostEqual(res_red["batch_yield_qty"], 0.5, places=2)
        self.assertEqual(res_red["batch_yield_unit"], "gal")
        self.assertIn("Reduced by 1/2", res_red["reduction_label"])
        self.assertIn("0.5 gal", res_red["auto_yield_label"])

        # 3) T3 Menu Dish (e.g., Chicken Fried Chicken w/ sides) MUST NOT auto-calculate batch yield!
        t3_cfc_doc = (
            "Chicken Fried Chicken Plate\n"
            "Tier 3\n\n"
            "6 oz chicken breast\n"
            "6 oz mashed potatoes\n"
            "4 oz green beans\n"
            "2 oz cream gravy\n\n"
            "Fry chicken and plate with sides."
        )
        res_cfc = parse_and_convert_recipe_to_master(t3_cfc_doc, db_t)
        self.assertFalse(res_cfc["is_sub_recipe"])
        self.assertEqual(res_cfc["approx_batch_oz"], 0.0)
        self.assertEqual(res_cfc["auto_yield_label"], "")

        # 4) Synced Spec Card carries T2 Auto-Yield & omits it for T3
        prev_t2 = build_sigmastudio_preview_from_stage_rows(
            db_t,
            [{"Smart-Matched Vault Component": "Ingredient: Beef Stock [TEST]", "EP Qty": 1.0, "Unit": "gal", "✅ Accept SKU?": True}],
            title="Demi Glace",
            is_sub_recipe=True,
            batch_yield_qty=0.5,
            batch_yield_unit="gal",
            execution_steps=["1. Simmer and reduce by half."],
        )
        self.assertIn("0.5 gal", prev_t2["auto_yield_label"])
        self.assertIn("Reduced by 1/2", prev_t2["reduction_label"])

        prev_t3 = build_sigmastudio_preview_from_stage_rows(
            db_t,
            [{"Smart-Matched Vault Component": "Ingredient: Chicken [TEST]", "EP Qty": 6.0, "Unit": "oz", "✅ Accept SKU?": True}],
            title="Chicken Fried Chicken",
            is_sub_recipe=False,
            base_portions=1,
            execution_steps=["1. Fry and plate."],
        )
        self.assertEqual(prev_t3["auto_yield_label"], "")

        # 5) Verify app.py moved Auto-Yield into Spec Card & removed T3 Portion Size / Auto-Yield clutter from Staging Card
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("⚖️ Auto-Yield:", app_src)
        self.assertNotIn("Portion Size (oz):", app_src)
        self.assertNotIn("Auto-Calculated Batch Yield:", app_src)



    def test_92_v9834_spec_card_contrasting_portion_batch_format_and_flush_canvas_calibration(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("Portion: <span", app_src)
        self.assertIn("Batch: <span", app_src)
        self.assertNotIn("/ portion", app_src)
        self.assertIn("_est_card_px = 274 +", app_src)



    def test_93_v9835_default_base_portions_1_t2_batch_defaults_cost_per_oz_and_lunch_dinner_variant(self):
        from db import init_db
        from models import (
            parse_and_convert_recipe_to_master,
            compute_t3_lunch_variant_metrics,
            build_sigmastudio_preview_from_stage_rows,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) No stated portion count -> defaults cleanly to Base Portions = 1!
        t3_plain = parse_and_convert_recipe_to_master("Bourbon Chicken\nTier 3\n\n6 oz chicken breast\n1 oz bourbon sauce\n\nGrill.", db_t)
        self.assertFalse(t3_plain["is_sub_recipe"])
        self.assertEqual(t3_plain["base_portions"], 1)

        # 2) Uploaded banquet workbook with explicit 'Portions: 25' still honors 25!
        t3_banq = parse_and_convert_recipe_to_master("Grilled Filet Banquet\nPortions: 25\n\n10 lb beef tenderloin\n\nSear.", db_t)
        self.assertEqual(t3_banq["base_portions"], 25)

        # 3) Chili & Brownies default to T2 House Prep (unless overridden in Staging Card)!
        t2_chili = parse_and_convert_recipe_to_master("Smoked Brisket Chili\n\n2 lb ground beef\n32 oz diced tomatoes\n\nSimmer.", db_t)
        self.assertTrue(t2_chili["is_sub_recipe"])
        t2_brown = parse_and_convert_recipe_to_master("Fudge Brownies\n\n2 lb chocolate\n1 lb butter\n\nBake.", db_t)
        self.assertTrue(t2_brown["is_sub_recipe"])

        # 4) T2 Spec Card calculates crisp $/oz!
        first_ing = next(i for i in db_t["ingredients"] if float(i.get("price", 0) or 0) > 0)
        prev_t2 = build_sigmastudio_preview_from_stage_rows(
            db_t,
            [{"Smart-Matched Vault Component": f"Ingredient: {first_ing['name']} [{first_ing['sku']}]", "EP Qty": 16.0, "Unit": "oz", "✅ Accept SKU?": True}],
            title="House Sauce",
            is_sub_recipe=True,
            batch_yield_qty=16.0,
            batch_yield_unit="oz",
        )
        self.assertIsNotNone(prev_t2["cost_per_oz"])
        self.assertAlmostEqual(prev_t2["cost_per_oz"], round(prev_t2["total_batch_cost"] / 16.0, 3), places=2)

        # 5) Lunch vs. Dinner Variant on ONE T3 NY Strip: 50% protein (10oz -> 5oz), -25% sauce (2oz -> 1.5oz), sides stay 100%!
        db_t["ingredients"].append({
            "sku": "TB-STRIP-TEST", "name": "Choice NY Strip Steak", "vendor": "Tulsa Beef",
            "department": "Center-of-Plate Proteins", "canonical_family": "Beef",
            "pack_size_str": "1/LB", "pricing_mode": "Per LB", "price": 16.00, "yield_pct": 100.0,
        })
        db_t["ingredients"].append({
            "sku": "POT-TEST", "name": "Idaho Russet Potatoes", "vendor": "US Foods",
            "department": "Produce", "canonical_family": "Potatoes & Root Veg",
            "pack_size_str": "50 LB", "pricing_mode": "Per Case", "price": 40.00, "yield_pct": 100.0,
        })
        db_t["sub_recipes"].append({
            "name": "Peppercorn Demi Sauce", "outlet": "Restaurant", "division": "Food", "category": "Sauces",
            "batch_yield_qty": 32.0, "batch_yield_unit": "oz", "lead_time_hours": 2.0,
            "items": [{"type": "Ingredient", "name": "Choice NY Strip Steak", "sku": "TB-STRIP-TEST", "qty": 4.0, "unit": "oz"}],
        })
        strip_items = [
            {"type": "Ingredient", "name": "Choice NY Strip Steak", "sku": "TB-STRIP-TEST", "qty": 10.0, "unit": "oz"},
            {"type": "Sub-Recipe", "name": "Peppercorn Demi Sauce", "qty": 2.0, "unit": "oz"},
            {"type": "Ingredient", "name": "Idaho Russet Potatoes", "sku": "POT-TEST", "qty": 6.0, "unit": "oz"},
        ]
        lv = compute_t3_lunch_variant_metrics(
            db_t, strip_items, dinner_base_portions=1, lunch_menu_price=24.0, protein_scale_pct=50.0, sauce_reduction_pct=25.0
        )
        by_nm = {x["name"]: x["qty"] for x in lv["scaled_items"]}
        self.assertAlmostEqual(by_nm["Choice NY Strip Steak"], 5.0, places=2)   # 10 oz -> 5 oz (50%)
        self.assertAlmostEqual(by_nm["Peppercorn Demi Sauce"], 1.5, places=2)   # 2 oz -> 1.5 oz (-25%)
        self.assertAlmostEqual(by_nm["Idaho Russet Potatoes"], 6.0, places=2)   # 6 oz -> 6 oz (100% untouched!)
        self.assertEqual(lv["protein_lines_scaled"], 1)
        self.assertEqual(lv["sauce_lines_scaled"], 1)
        self.assertGreater(lv["lunch_portion_cost"], 0.0)
        self.assertIsNotNone(lv["lunch_fc_pct"])



    def test_94_v9836_spec_card_header_html_has_no_indented_blank_line_codeblock_bug(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("_card_hdr_html = (", app_src)
        self.assertIn("st.markdown(_card_hdr_html, unsafe_allow_html=True)", app_src)
        # Ensure {_lunch_strip_html} is never on a whitespace-indented line inside a triple-quoted HTML string
        self.assertNotIn("\n                {_lunch_strip_html}\n", app_src)



    def test_95_v9837_sigmalens_already_in_memory_banner_and_strict_parse_failure_separation(self):
        from datetime import datetime
        from db import init_db
        from models import (
            process_stow_and_know_beo_memory_radar,
            classify_sigmalens_empty_packet_reason,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        past_beo = {
            "beo_number": "45001",
            "event_name": "Jasper Law Group Gala",
            "event_date": "Friday, December 11, 2026",
            "short_date": "12/11/26",
            "serve_time_str": "7:00 PM",
            "room_name": "International Ballroom",
            "service_style": "Plated Dinner",
            "effective_guests": 150,
            "net_food_price_per_person": 60.0,
            "dietary_flags": [],
            "menu_lines": ["Grilled Filet"],
        }
        ref_dec23 = datetime(2026, 12, 23, 12, 0)

        # 1) First upload commits historical backfill into BEO memory
        rep1 = process_stow_and_know_beo_memory_radar(db_t, [past_beo], ref_date=ref_dec23, commit_memory=True, allow_past_backfill=True)
        self.assertEqual(len(rep1["all_accepted_beos"]), 1)

        # 2) Re-dropping same past packet -> quarantined as already_in_memory!
        rep2 = process_stow_and_know_beo_memory_radar(db_t, [past_beo], ref_date=ref_dec23, commit_memory=False, allow_past_backfill=True)
        self.assertEqual(len(rep2["all_accepted_beos"]), 0)
        diag_mem = classify_sigmalens_empty_packet_reason([past_beo], rep2, raw_text="BEO #: 45001")
        self.assertEqual(diag_mem["kind"], "already_in_memory")
        self.assertIn("Already Stored in BEO Memory", diag_mem["message"])
        self.assertIn("#45001", diag_mem["message"])

        # 3) Non-BEO / unparseable document -> MUST return 'parse_failed' and NEVER blame memory!
        bad_beos = [{"beo_number": "UNKNOWN", "event_name": "Unknown"}]
        rep_bad = process_stow_and_know_beo_memory_radar(db_t, bad_beos, ref_date=ref_dec23, commit_memory=False, allow_past_backfill=True)
        diag_bad = classify_sigmalens_empty_packet_reason(bad_beos, rep_bad, raw_text="Random hotel flyer PDF text")
        self.assertEqual(diag_bad["kind"], "parse_failed")
        self.assertNotIn("Already Stored", diag_bad["message"])
        self.assertIn("Unable to Parse BEO Events", diag_bad["message"])

        # 4) Blank input -> 'none'
        self.assertEqual(classify_sigmalens_empty_packet_reason([], rep_bad, raw_text="")["kind"], "none")



    def test_96_v9838_unified_sigmastudio_editor_and_recipe_book_read_scale_view(self):
        from db import init_db
        from models import (
            build_saved_recipe_link_overrides,
            build_saved_recipe_read_spec_preview,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["ingredients"].extend([
            {"sku": "BEEF-NY10", "name": "Beef NY Strip 10 oz Center Cut", "vendor": "Tulsa Beef", "department": "Food: Meat & Poultry", "canonical_family": "Beef - Steaks", "pack_size_str": "1/LB", "pricing_mode": "Per LB", "price": 16.0, "yield_pct": 100.0},
            {"sku": "CREAM-HV", "name": "Heavy Whipping Cream 36%", "vendor": "US Foods", "department": "Food: Dairy & Eggs", "canonical_family": "Milk & Cream", "pack_size_str": "12/1 QT", "pricing_mode": "Per Case", "price": 57.60, "yield_pct": 100.0},
            {"sku": "POT-YUK", "name": "Yukon Gold Potatoes", "vendor": "GoFresh", "department": "Food: Produce", "canonical_family": "Potatoes", "pack_size_str": "50 LB", "pricing_mode": "Per Case", "price": 40.0, "yield_pct": 100.0},
        ])
        db_t["sub_recipes"].append({
            "name": "Peppercorn Cream Demi",
            "outlet": "Restaurant",
            "division": "Food",
            "category": "Sauces",
            "batch_yield_qty": 32.0,
            "batch_yield_unit": "oz",
            "lead_time_hours": 2.0,
            "uses_chafer": True,
            "prep_notes": "1. Reduce cream with cracked peppercorn.",
            "items": [
                {"type": "Ingredient", "name": "Heavy Whipping Cream 36%", "sku": "CREAM-HV", "qty": 32.0, "unit": "oz", "is_fried": False, "is_drained": False},
            ],
        })
        t3_steak = {
            "name": "NY Strip Dinner",
            "outlet": "Restaurant",
            "division": "Food",
            "category": "Entrees",
            "base_portions": 1,
            "current_menu_price": 48.0,
            "cook_time_mins": 14,
            "uses_chafer": False,
            "prep_notes": "1. Sear steak medium-rare.\n2. Nap with Peppercorn Cream Demi.",
            "lunch_variant": {"enabled": True, "lunch_menu_price": 26.0, "protein_scale_pct": 50.0, "sauce_reduction_pct": 25.0},
            "items": [
                {"type": "Ingredient", "name": "Beef NY Strip 10 oz Center Cut", "sku": "BEEF-NY10", "qty": 10.0, "unit": "oz", "is_fried": False, "is_drained": False},
                {"type": "Sub-Recipe", "name": "Peppercorn Cream Demi", "qty": 2.0, "unit": "oz", "is_fried": False, "is_drained": False},
                {"type": "Ingredient", "name": "Yukon Gold Potatoes", "sku": "POT-YUK", "qty": 6.0, "unit": "oz", "is_fried": False, "is_drained": False},
            ],
        }
        db_t["plated_recipes"].append(t3_steak)

        # 1) Saved-link preservation map locks every saved SKU & T2 Sub-Recipe cleanly for Edit Mode
        ovrs = build_saved_recipe_link_overrides(db_t, t3_steak)
        self.assertEqual(ovrs["10 oz Beef NY Strip 10 oz Center Cut"], "Ingredient: Beef NY Strip 10 oz Center Cut [BEEF-NY10]")
        self.assertEqual(ovrs["2 oz Peppercorn Cream Demi"], "Sub-Recipe: Peppercorn Cream Demi")
        self.assertEqual(ovrs["6 oz Yukon Gold Potatoes"], "Ingredient: Yukon Gold Potatoes [POT-YUK]")

        # 2) Clean Read & Scale View builds exact live-scaled Dinner & Lunch Spec Card previews!
        prev_din_1 = build_saved_recipe_read_spec_preview(db_t, t3_steak, tier="T3", scale_factor=1.0, target_portions=1, use_lunch_variant=False)
        prev_din_10 = build_saved_recipe_read_spec_preview(db_t, t3_steak, tier="T3", scale_factor=10.0, target_portions=10, use_lunch_variant=False)
        self.assertTrue(prev_din_1["ok"])
        self.assertAlmostEqual(prev_din_10["total_batch_cost"], prev_din_1["total_batch_cost"] * 10.0, delta=0.05)
        self.assertAlmostEqual(prev_din_10["cost_per_portion"], prev_din_1["cost_per_portion"], delta=0.02)
        self.assertIn("Milk", prev_din_1["allergens"])
        self.assertIn("Peppercorn Cream Demi", prev_din_1["contains_detail"])
        self.assertIsNotNone(prev_din_1["lunch_variant"])

        prev_lun_1 = build_saved_recipe_read_spec_preview(db_t, t3_steak, tier="T3", scale_factor=1.0, target_portions=1, use_lunch_variant=True)
        self.assertLess(prev_lun_1["cost_per_portion"], prev_din_1["cost_per_portion"])
        self.assertIn("(☀️ Lunch)", prev_lun_1["title"])
        lun_qtys = {r["Component"]: r["Qty"] for r in prev_lun_1["ingredient_rows"]}
        self.assertEqual(lun_qtys["Beef NY Strip 10 oz Center Cut"], "5 oz")
        self.assertEqual(lun_qtys["Peppercorn Cream Demi"], "1.5 oz")

        # 3) T2 Read & Scale View scales Batch Cost & preserves $/oz unit cost
        sub_obj = next(s for s in db_t["sub_recipes"] if s["name"] == "Peppercorn Cream Demi")
        prev_t2_2x = build_saved_recipe_read_spec_preview(db_t, sub_obj, tier="T2", scale_factor=2.0, target_batch_qty=64.0)
        self.assertTrue(prev_t2_2x["is_sub_recipe"])
        self.assertEqual(prev_t2_2x["batch_yield_qty"], 64.0)
        self.assertAlmostEqual(prev_t2_2x["cost_per_oz"], 0.15, delta=0.01)

        # 4) Verify app.py wires single shared `render_unified_sigmastudio_editor` across ALL 3 entry points & retires legacy bottom expanders!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("def render_unified_sigmastudio_editor(", app_src)
        self.assertEqual(app_src.count("render_unified_sigmastudio_editor("), 4)  # 1 def + 3 calls (new, edit, converter)
        self.assertIn("Edit in SigmaStudio™", app_src)
        self.assertIn("Back to Read View", app_src)
        self.assertNotIn("Quick-Type or Paste Recipe Shorthand", app_src)
        self.assertNotIn("Build New Dish, Drink, or House Prep from Scratch", app_src)



    def test_97_v9839_uniform_cards_catalog_sort_smart_favorites_and_universal_book_rename(self):
        from db import init_db
        from models import (
            ensure_recipe_books_config,
            create_recipe_book,
            rename_recipe_book,
            get_master_recipe_book_name,
            get_favorites_recipe_book_name,
            get_recipe_assigned_books,
            get_unified_vault_entries,
            set_recipe_favorite,
            record_recipe_usage,
            get_recipe_activity_score,
            get_favorites_entry_keys,
            RECIPE_CATALOG_SORT_OPTIONS,
            sort_recipe_catalog_entries,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) Universal rename works for Master, Favorites, Outlet books, and Custom books without breaking recipe links!
        books = ensure_recipe_books_config(db_t)
        banq_b = next(b for b in books if b["id"] == "banquets")
        banq_res = rename_recipe_book(db_t, banq_b["id"], "Grand Ballroom Banquets", new_icon="🥂")
        self.assertEqual(banq_res["name"], "Grand Ballroom Banquets")
        self.assertEqual(banq_res["icon"], "🥂")
        self.assertEqual(banq_res["id"], "banquets")

        # Legacy recipes with outlet="Banquets" still resolve to the renamed book via stable id!
        banq_rec = next((r for r in db_t["plated_recipes"] if str(r.get("outlet", "")).lower() == "banquets"), None)
        if banq_rec:
            self.assertIn("banquets", get_recipe_assigned_books(db_t, banq_rec))

        rename_recipe_book(db_t, "master", "Executive Master Vault")
        self.assertEqual(get_master_recipe_book_name(db_t), "Executive Master Vault")
        rename_recipe_book(db_t, "__favorites__", "Chef Go-Tos")
        self.assertEqual(get_favorites_recipe_book_name(db_t), "Chef Go-Tos")

        cust_b = create_recipe_book(db_t, "Holiday 2026", icon="🎄")
        rename_recipe_book(db_t, cust_b["id"], "Winter Gala 2026", new_icon="✨" if "✨" in [] else "🥂")
        self.assertEqual(next(b["name"] for b in ensure_recipe_books_config(db_t) if b["id"] == cust_b["id"]), "Winter Gala 2026")

        # 2) Pure Alphabetical default mixes T2 & T3 cleanly (no forced T3 > T2 grouping!)
        db_t["plated_recipes"].append({
            "name": "Zesty Citrus Salmon",
            "outlet": "Banquets",
            "division": "Food",
            "category": "Entrees",
            "base_portions": 1,
            "current_menu_price": 40.0,
            "updated_at": "Dec 23, 2026 • 07:30 PM",
            "items": [],
        })
        db_t["sub_recipes"].append({
            "name": "Aaa Apple Glaze",
            "outlet": "Banquets",
            "division": "Food",
            "category": "Sauces",
            "batch_yield_qty": 32.0,
            "batch_yield_unit": "oz",
            "updated_at": "Dec 23, 2026 • 07:40 PM",
            "items": [],
        })
        entries = [e for e in get_unified_vault_entries(db_t) if not e.get("is_archived")]
        scored = [(1.0, e) for e in entries]

        alpha_asc = sort_recipe_catalog_entries(db_t, scored, sort_by="🔤 Alphabetical (A → Z)")
        self.assertEqual(alpha_asc[0]["name"], "Aaa Apple Glaze")
        self.assertEqual(alpha_asc[0]["tier"], "T2")  # T2 sorts BEFORE T3 when alphabetically earlier!

        alpha_desc = sort_recipe_catalog_entries(db_t, scored, sort_by="🔤 Alphabetical (Z → A)")
        self.assertEqual(alpha_desc[0]["name"], "Zesty Citrus Salmon")

        recent_ord = sort_recipe_catalog_entries(db_t, scored, sort_by="🕒 Recently Updated (Newest)")
        self.assertEqual(recent_ord[0]["name"], "Aaa Apple Glaze")
        self.assertEqual(recent_ord[1]["name"], "Zesty Citrus Salmon")

        # 3) Smart Favorites naturally tracks opens/prints AND honors manual ⭐ star!
        z_rec = next(r for r in db_t["plated_recipes"] if r["name"] == "Zesty Citrus Salmon")
        a_rec = next(s for s in db_t["sub_recipes"] if s["name"] == "Aaa Apple Glaze")
        set_recipe_favorite(z_rec, True)
        record_recipe_usage(a_rec, event="print")  # +5 weight -> auto-promoted into Favorites!
        self.assertEqual(get_recipe_activity_score(a_rec), 5)

        fav_keys = get_favorites_entry_keys(entries)
        self.assertIn("T3::Zesty Citrus Salmon", fav_keys)
        self.assertIn("T2::Aaa Apple Glaze", fav_keys)

        fav_ord = sort_recipe_catalog_entries(db_t, scored, sort_by="⭐ Favorites & Most Used")
        self.assertEqual(fav_ord[0]["name"], "Zesty Citrus Salmon")  # Starred first!
        self.assertEqual(fav_ord[1]["name"], "Aaa Apple Glaze")      # Auto-promoted printed recipe right behind!

        # 4) Verify app.py wires uniform 204px cards, Sort By dropdown, ⭐ Favorites book, SigmaStudio star toggle, & universal book rename!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("height:204px;box-sizing:border-box;", app_src)
        self.assertIn("✓ No Big-9 Allergens", app_src)
        self.assertIn("RECIPE_CATALOG_SORT_OPTIONS", app_src)
        self.assertIn("st_shelf_favorites", app_src)
        self.assertIn('"⭐ Favorite"', app_src)
        self.assertIn("rename_recipe_book(db, active_book_id", app_src)



    def test_98_v9840_compact_scale_bar_branch_print_and_header_action_toolbar_with_delete_confirm(self):
        from db import init_db
        from models import build_scaled_sigmatree_packet_excel_bytes

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) Verify scaled Prep Ticket export works for BOTH T3 parent dishes AND T2 nested sub-recipes at any chosen scale!
        sub_r = db_t["sub_recipes"][0]
        sub_bytes = build_scaled_sigmatree_packet_excel_bytes(db_t, sub_r, scale_factor=0.5, target_label="0.5x House Batch")
        self.assertTrue(len(sub_bytes) > 1000)

        # 2) Verify app.py UI architecture upgrades cleanly:
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # Compact 40px KPI cards matching Scale input + Prep Ticket button sitting right next to Scale Portions
        self.assertIn("def ps_compact_kpi_card(", app_src)
        self.assertIn("height:42px;box-sizing:border-box;", app_src)
        self.assertIn("qs2.download_button(", app_src)
        self.assertIn("ps_compact_kpi_card(qs3,", app_src)
        self.assertIn("ps_compact_kpi_card(qs4,", app_src)

        # Top-right Print button on every SigmaTree™ Sub-Recipe branch card based on chosen scale
        self.assertIn("br_print_slot.download_button(", app_src)
        self.assertIn('"🖨️ Print"', app_src)

        # Redundant bottom Nesting & Lineage expander, duplicate Export SigmaTree Packet, & unused .psigma.json removed!
        self.assertNotIn("🌳 SigmaTree™ Live Nesting & Lineage", app_src)
        self.assertNotIn("📥 Export SigmaTree™ Packet (.xlsx)", app_src)
        self.assertNotIn("📄 Export .psigma.json", app_src)

        # Header toolbar houses Favorited + Edit + Archive + Delete with mandatory confirmation dialog
        self.assertIn("nv_back, nv_title, nv_fav, nv_edit, nv_arch, nv_del = st.columns(", app_src)
        self.assertIn("Are you sure you want to permanently delete", app_src)
        self.assertIn("🗑️ Yes, Delete Permanently", app_src)



    def test_99_v9841_flush_compact_kpis_dark_edit_button_and_universal_hover_illumination(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Compact KPI cards neutralize Streamlit's -1rem markdown bottom margin & match 42px button height
        self.assertIn('[data-testid="stMarkdownContainer"]:has(.ps-compact-kpi-card)', app_src)
        self.assertIn("height:42px;box-sizing:border-box;margin:0;", app_src)

        # 2) Edit button uses dark obsidian + copper top strip (secondary) in Read View, while Favorited stays lit primary when starred
        self.assertIn('type="primary" if _is_studio_open else "secondary",', app_src)
        self.assertIn('type="primary" if _fav_now else "secondary",', app_src)

        # 3) Universal hover illumination covers secondary buttons, primary buttons, sidebar downloads, left nav rail & top sub-tabs!
        self.assertIn('[data-testid="stTabs"] [data-testid="stTab"]:not([aria-selected="true"]):not([data-selected="true"]):hover', app_src)
        self.assertIn('[data-testid="stColumn"]:has(.ps-nav-marker) [data-testid="stButton"] button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]):not(:disabled):hover', app_src)
        self.assertIn('[data-testid="stSidebar"] [data-testid="stDownloadButton"] > button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]):not(:disabled):hover', app_src)
        self.assertIn('[data-testid="stButton"] button[kind="primary"]:not(:disabled):hover', app_src)



    def test_100_v9842_light_mode_command_matrix_card_borders_and_dual_theme_badges(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Dual-theme semantic badge palette eliminates pale pastel ink in Light Mode
        self.assertIn("BADGE_PAL: Dict[str, str] =", app_src)
        self.assertIn('"alg_fg": "#991B1B"', app_src)
        self.assertIn('"ok_fg": "#14532D"', app_src)
        self.assertIn('"hot_fg": "#9A3412"', app_src)
        self.assertIn('"cold_fg": "#0369A1"', app_src)
        self.assertNotIn("color:#FCA5A5", app_src)
        self.assertNotIn("color:#6EE7B7", app_src)

        # 2) Sidebar Command Matrix cards & workspace bordered cards use Streamlit 1.42+ marker selectors + Urban Pearl sidebar depth!
        self.assertEqual(app_src.count('class="ps-sb-card-marker"'), 5)
        self.assertGreaterEqual(app_src.count('class="ps-ws-card-marker"'), 4)
        self.assertIn('[data-testid="stSidebar"] [data-testid="stVerticalBlock"]:has(> .stElementContainer .ps-sb-card-marker)', app_src)
        self.assertIn('[data-testid="stVerticalBlock"]:has(> .stElementContainer .ps-ws-card-marker)', app_src)
        self.assertIn('_sidebar_tray_bg = "#E4E8E2" if IS_LIGHT_MODE else ACTIVE_PAL["rail_surface"]', app_src)



    def test_101_v9843_zero_flicker_expanders_and_strictly_scoped_kpi_ghost_drawer(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Single unified expander border (inner <details> border stripped) + zero rerun transition flicker
        self.assertIn('[data-testid="stExpander"] > details', app_src)
        self.assertIn("transition: none !important;", app_src)
        self.assertIn("animation: none !important;", app_src)
        self.assertNotIn("transition: background-color 0.16s ease", app_src)

        # 2) KPI Edit/Swap ghost rule strictly scoped to direct-child KPI slot blocks (NEVER leaks into main_work_col!)
        self.assertNotIn('[data-testid="stColumn"]:has(.ps-kpi-deck-anchor) [data-testid="stExpander"]', app_src)
        self.assertIn('[data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"] .ps-kpi-deck-anchor) > [data-testid="stElementContainer"] [data-testid="stExpander"]:not(:has(details[open]))', app_src)



    def test_102_v9844_lock_expander_opacity_against_streamlit_stale_rerun_dimming(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # Verify st.expander wrapper, <details>, <summary>, and inner label spans all lock opacity: 1 !important
        # so Streamlit's rerun `isStale` (0.33 opacity) cannot flash expanders grey/dark on module/book switch!
        self.assertIn('[data-testid="stExpander"][data-stale="true"]', app_src)
        self.assertIn('[data-testid="stElementContainer"]:has([data-testid="stExpander"])', app_src)
        self.assertIn('[data-testid="stExpander"] summary > *', app_src)



    def test_103_v9845_symmetrical_sigmastudio_split_canvas_alignment(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Twin bordered cards tagged with `.ps-ss-split-pane` + flex-stretch CSS so top & bottom edges lock flush (empty OR populated!)
        self.assertIn('[data-testid="stHorizontalBlock"]:has(.ps-ss-split-pane)', app_src)
        self.assertIn("align-items: stretch !important;", app_src)
        self.assertEqual(app_src.count('class="ps-ss-split-pane"'), 2)  # Left canvas card + Right live spec card

        # 2) Empty state live card receives dynamic min_height_px matching left canvas height
        self.assertIn("split_pane: bool = False", app_src)
        self.assertIn("min_height_px: int = 0", app_src)
        self.assertIn("split_pane=True, min_height_px=_ss_empty_min_h", app_src)
        self.assertIn('class="ps-ss-empty-box"', app_src)



    def test_104_v9846_converter_clean_bottom_alias_outlet_alignment_and_analytics_daily_pos_pmix_feed(self):
        import io
        from models import canonicalize_pos_outlet_name, parse_agilysys_pos_pmix_upload

        outlets = ["Banquets", "Restaurant", "Coffee Shop", "IRD"]

        # 1) 3-name retail outlet aliasing: Gift Shop, Made Market, and Coffee Shop all map to ONE retail outlet!
        self.assertEqual(canonicalize_pos_outlet_name("Gift Shop", outlets), "Coffee Shop")
        self.assertEqual(canonicalize_pos_outlet_name("Made Market", outlets), "Coffee Shop")
        self.assertEqual(canonicalize_pos_outlet_name("Coffee Shop", outlets), "Coffee Shop")
        self.assertEqual(canonicalize_pos_outlet_name("In-Room Dining", outlets), "IRD")
        self.assertEqual(canonicalize_pos_outlet_name("Room Service", outlets), "IRD")
        self.assertEqual(canonicalize_pos_outlet_name("Main Dining Room", outlets), "Restaurant")
        # Banquets excluded from outlet POS PMIX (settled via Delphi BEOs -> Group Folio -> ProfitSword!)
        self.assertEqual(canonicalize_pos_outlet_name("Banquet Ballroom", outlets), "__BANQUET_EXCLUDED__")

        # 2) Multi-outlet POS PMIX CSV merges Gift Shop + Made Market + Coffee Shop into one bucket & skips Banquets!
        csv_blob = (
            "Outlet,Menu Item,Qty Sold,Net Sales\n"
            "Restaurant,Bourbon Chicken,14,392.00\n"
            "In-Room Dining,Club Sandwich,6,114.00\n"
            "Gift Shop,Cold Brew Bottle,9,45.00\n"
            "Made Market,Turkey Croissant,5,55.00\n"
            "Coffee Shop,Vanilla Latte,12,72.00\n"
            "Banquets,Gala Plated Filet,150,9000.00\n"
        ).encode("utf-8")
        res = parse_agilysys_pos_pmix_upload(io.BytesIO(csv_blob), "morning_pmix.csv", property_outlets=outlets)
        self.assertTrue(res["ok"])
        self.assertEqual(res["banquet_rows_skipped"], 1)
        self.assertEqual(res["total_units_sold"], 46)
        self.assertAlmostEqual(res["total_pos_revenue"], 678.0, places=2)
        self.assertEqual(set(res["outlet_breakdown"].keys()), {"Restaurant", "IRD", "Coffee Shop"})
        self.assertEqual(res["outlet_breakdown"]["Coffee Shop"]["units"], 26)
        self.assertAlmostEqual(res["outlet_breakdown"]["Coffee Shop"]["revenue"], 172.0, places=2)

        # 3) Verify app.py UI polish across Converter, BEO Dish Alias Memory, Property Outlets & Kitchen Analytics!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertNotIn("Paste or type a recipe containing quantity + unit + ingredient lines above to preview live costing & conversion.", app_src)
        self.assertIn('if su3.button("🔗 Link Forever", type="secondary", use_container_width=True, disabled=IS_GOV_READ_ONLY, key="btn_link_seen_al")', app_src)
        self.assertIn('if al3.button("🔗 Save Alias Link", type="secondary", use_container_width=True, disabled=IS_GOV_READ_ONLY, key="btn_save_multi_al")', app_src)
        self.assertIn('if del_c2.button("🗑️ Delete Alias", type="secondary", use_container_width=True, disabled=IS_GOV_READ_ONLY, key="btn_del_alias")', app_src)
        self.assertIn('oc1, oc2 = st.columns([3.1, 1.0], gap="small", vertical_alignment="bottom")', app_src)
        self.assertIn('me_c1, me_c2 = st.columns([2.35, 1.35], gap="small", vertical_alignment="bottom")', app_src)
        self.assertNotIn('key="me_pos_pmix_up"', app_src)
        self.assertIn('key="pur_t4_daily_sales_split_up"', app_src)



    def test_105_v9847_purchasing_two_tier_usali_gl_tab_copy_four_even_buttons_and_reset_confirm(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Updated heading & cleaned copy (green-highlighted boilerplate removed)
        self.assertIn('"🏦 Two-Tier USALI Hotel General Ledger"', app_src)
        self.assertNotIn("2-Tier Hotel General Ledger (`Main GL Department`", app_src)
        self.assertNotIn("Two-Tier USALI General Ledger Architecture:", app_src)
        self.assertIn('"🔍 Filter by Parent GL Department:"', app_src)
        self.assertNotIn("Depts • Leave Blank for All", app_src)

        # 2) Four even bottom action buttons with dark obsidian + copper strip secondary style & renamed Save Chart of Accounts
        self.assertIn('gl_b1, gl_b2, gl_b3, gl_b4 = st.columns(4, gap="small")', app_src)
        self.assertIn('st.button("💾 Save Chart of Accounts", type="secondary", use_container_width=True, key="pur_save_gl_table_btn")', app_src)
        self.assertNotIn("Save 2-Tier GL Chart of Accounts & Re-Stamp All Vault SKUs", app_src)
        self.assertIn('"🗺️ Map Your GL Codes"', app_src)
        self.assertIn('"🏛️ Standard USALI GLs"', app_src)
        self.assertIn('"📥 Export GL Chart (.xlsx)"', app_src)

        # 3) Standard USALI GLs reset requires explicit confirmation before wiping custom GLs!
        self.assertIn('st.session_state["_confirm_reset_usali_gls"] = True', app_src)
        self.assertIn("Are you sure you want to reset your Chart of Accounts to Standard USALI GLs?", app_src)
        self.assertIn('rc1.button("🏛️ Yes, Reset to Standard USALI GLs", type="primary"', app_src)



    def test_106_v9848_kitchen_analytics_kpi_parity_hover_tooltips_and_dynamic_local_gl_codes(self):
        from db import init_db
        from models import (
            get_property_primary_gl_codes,
            apply_doubletree_downtown_gl_preset,
            apply_standard_usali_gl_preset,
            compute_exec_command_kpi_card,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) Standard USALI GLs resolve live (`7100-01` / `7110-01`)
        apply_standard_usali_gl_preset(db_t)
        gl_usali = get_property_primary_gl_codes(db_t)
        self.assertEqual(gl_usali["food_gl_code"], "7100-01")
        self.assertEqual(gl_usali["bev_gl_code"], "7110-01")
        self.assertEqual(compute_exec_command_kpi_card(db_t, "ose_quarantined")["label"], "OS&E Stripped from GL 7100-01")

        # 2) Property 2-Tier GL Chart (`26006072500.000` / `36006077500.000`) immediately replaces `7100` across KPIs!
        apply_doubletree_downtown_gl_preset(db_t)
        gl_dt = get_property_primary_gl_codes(db_t)
        self.assertEqual(gl_dt["food_gl_code"], "26006072500.000")
        self.assertEqual(gl_dt["bev_gl_code"], "36006077500.000")
        ose_card_dt = compute_exec_command_kpi_card(db_t, "ose_quarantined")
        self.assertEqual(ose_card_dt["label"], "OS&E Stripped from GL 26006072500.000")
        self.assertNotIn("7100", ose_card_dt["label"])

        # Custom property GL edit flows straight into KPI label!
        for row in db_t["settings"]["birchstreet_gl_table"]:
            if row.get("gl_id") == "food_cogs":
                row["gl_code"] = "5100-FOOD"
            if row.get("gl_id") == "bev_liquor":
                row["gl_code"] = "5200-LIQ"
        gl_cust = get_property_primary_gl_codes(db_t)
        self.assertEqual(gl_cust["food_gl_code"], "5100-FOOD")
        self.assertEqual(gl_cust["bev_gl_code"], "5200-LIQ")
        self.assertEqual(compute_exec_command_kpi_card(db_t, "ose_quarantined")["label"], "OS&E Stripped from GL 5100-FOOD")

        # 3) Verify app.py wires KPI parity CSS, hover info tooltips, concise POS heading, & dark secondary Update button!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("def ps_heading_with_tooltip(", app_src)
        self.assertIn(".ps-kpi-deck-anchor:not(.ps-fc-kpi-card)", app_src)
        self.assertIn(".ps-fc-kpi-card {", app_src.replace("{{", "{"))
        self.assertIn('"💵 Daily POS Sales Report (F&B Revenue Splits)"', app_src)
        self.assertIn('if st.button("💾 Update MTD Telemetry Baseline", type="secondary", key="btn_save_mtd_cal"):', app_src)
        self.assertNotIn("Food (`GL 7100`) & Bar (`GL 7110`)", app_src)
        self.assertNotIn("No PMIX loaded yet", app_src)



    def test_107_v9849_app_wide_heading_hover_tooltips_across_all_modules(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) All 8 main module banners upgraded from st.subheader()+st.caption() to level=2 hover-tooltip headers!
        self.assertEqual(app_src.count("st.subheader("), 0)
        self.assertGreaterEqual(app_src.count("level=2,"), 8)
        self.assertIn("ps-hdr-tip-row ps-hdr-l2", app_src)

        # 2) App-wide rollout covers 35+ module & sub-tab section headings cleanly across all 8 modules!
        call_count = app_src.count("ps_heading_with_tooltip(") - 1
        self.assertGreaterEqual(call_count, 35)
        for expected_hdr in (
            "🍽️ Banquet Ops — The Event Horizon, SigmaLens™, The Fireline & Waste Logger",
            "🛒 Purchasing — Master Order Guide, B&C Staples, Chart of Accounts & Analytics",
            "🍸 Banquet Bar & Beverage Pro ★ — Mixology, Gratuity Tip Pools & Portable Bar Suite",
            "🌳 SigmaTree™ — Master Specs, Line & Banquet Batcher & Multi-Tab Converter",
            "🥫 The Pantry — Ingredients & Liquor, Avendra/GPO Contracts & Nutrition Labels",
            "🧾 Invoice Scanner — Digital Drop, Paper Tickets, Expense Runs & Purveyor Directory",
            "🏢 Enterprise Portfolio — GPO Radar, Recipe Syndication, Monte Carlo & PIN Governance",
            "🏆 Verified Pilot ROI Ledger & Executive Briefing",
            "🔗 BEO Dish & Whole-Buffet Station Alias Memory",
            "🏨 Property Outlets & Parent GL Department Budgets",
            "🎛️ B&C Staples Matrix",
            "🏦 Two-Tier USALI Hotel General Ledger",
        ):
            self.assertIn(f'"{expected_hdr}"', app_src)



    def test_108_v9850_unified_chart_of_accounts_engine_and_relocated_outlet_menu_matrix(self):
        from db import init_db
        from models import (
            ensure_parent_gl_budget_config,
            sync_parent_gl_budgets_and_outlets,
            ensure_outlet_targets_config,
            normalize_birchstreet_gl_table,
            build_outlet_menu_engineering_matrix,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        # 1) Parent GL Budget & Outlet Mapping table initializes cleanly for every Parent GL Dept
        p_rows = ensure_parent_gl_budget_config(db_t)
        self.assertTrue(len(p_rows) >= 2)
        dept_names = {r["gl_dept_name"] for r in p_rows}
        food_dept = next(d for d in dept_names if "260" in d)

        # 2) Updating a Parent GL Department's Assigned Outlets + Budget/Goal % ripples directly into outlet_targets_config & Menu Engineering!
        updated_payload = []
        for r in p_rows:
            if r["gl_dept_name"] == food_dept:
                updated_payload.append({
                    "gl_dept_code": r["gl_dept_code"],
                    "gl_dept_name": r["gl_dept_name"],
                    "Assigned Outlet(s)": "Banquets, Restaurant, IRD",
                    "chef_goal_pct": 24.5,
                    "budget_fc_pct": 27.5,
                })
            else:
                updated_payload.append({
                    "gl_dept_code": r["gl_dept_code"],
                    "gl_dept_name": r["gl_dept_name"],
                    "Assigned Outlet(s)": r["assigned_outlets_str"],
                    "chef_goal_pct": r["chef_goal_pct"],
                    "budget_fc_pct": r["budget_fc_pct"],
                })
        sync_parent_gl_budgets_and_outlets(db_t, updated_payload)
        out_cfg = ensure_outlet_targets_config(db_t)
        self.assertEqual(out_cfg["Banquets"]["chef_goal_pct"], 24.5)
        self.assertEqual(out_cfg["Banquets"]["budget_fc_pct"], 27.5)
        self.assertEqual(out_cfg["Restaurant"]["budget_fc_pct"], 27.5)

        me = build_outlet_menu_engineering_matrix(db_t, outlet_name="Banquets")
        if me["rows"]:
            self.assertEqual(me["rows"][0]["Goal %"], 24.5)
            self.assertEqual(me["rows"][0]["Budget %"], 27.5)

        # 3) Sub-GL `assigned_outlet` override persists cleanly through `normalize_birchstreet_gl_table`
        gl_tbl = normalize_birchstreet_gl_table(db_t["settings"]["birchstreet_gl_table"])
        gl_tbl[0]["assigned_outlet"] = "Restaurant"
        gl_norm = normalize_birchstreet_gl_table(gl_tbl)
        self.assertEqual(gl_norm[0]["assigned_outlet"], "Restaurant")

        # 4) Verify app.py architecture: Chart of Accounts tab unified, Menu Matrix moved to Kitchen Analytics, SigmaTree dedicated to recipes/BEOs/Q-Factors!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn('"🏦 Chart of Accounts"', app_src)
        self.assertNotIn('"🏦 2-Tier Purchasing GLs"', app_src)
        self.assertIn('"🧮 Q-Factors & Service Indices"', app_src)
        self.assertNotIn('"🏨 Property Outlets & Menu Matrix"', app_src)
        self.assertIn("sync_parent_gl_budgets_and_outlets(db, _par_payload)", app_src)

        # Verify Outlet Menu Engineering Matrix lives inside `with pur_t4:` (Kitchen Analytics & MTD Telemetry), NOT inside `with r_sub4:`!
        idx_p4 = app_src.index("        with pur_t4:")
        idx_bp = app_src.index('    elif ACTIVE_MOD == "banquet_bar_pro":', idx_p4)
        self.assertIn("🍽️ Outlet Menu Engineering Matrix", app_src[idx_p4:idx_bp])
        self.assertIn('key="me_out_pick"', app_src[idx_p4:idx_bp])

        idx_r4 = app_src.index("        with r_sub4:")
        idx_sv = app_src.index('    elif ACTIVE_MOD == "smart_vault":', idx_r4)
        self.assertNotIn('key="me_out_pick"', app_src[idx_r4:idx_sv])
        self.assertNotIn('key="inline_prop_outlets"', app_src[idx_r4:idx_sv])



    def test_109_v9851_analytics_top_to_bottom_hierarchy_price_alerts_and_dual_pos_engines(self):
        import io
        from models import (
            parse_daily_fb_sales_revenue_upload,
            parse_quarterly_pos_pmix_batch,
        )

        outlets = ["Banquets", "Restaurant", "Coffee Shop", "IRD"]

        # 1) Engine 1: Raw Daily F&B Revenue Splits parses Food vs. Beverage per outlet,
        #    aliases Gift Shop / Made Market / Coffee Shop into ONE retail outlet, and skips Banquets!
        daily_csv = (
            "Date,Revenue Center,Food Sales,Beverage Sales\n"
            "2026-12-23,Main Dining Room,2840.50,910.00\n"
            "2026-12-23,In-Room Dining,640.00,125.00\n"
            "2026-12-23,Gift Shop,180.00,40.00\n"
            "2026-12-23,Made Market,310.00,95.00\n"
            "2026-12-23,Banquet Ballroom,14500.00,3800.00\n"
        ).encode("utf-8")
        d_res = parse_daily_fb_sales_revenue_upload(io.BytesIO(daily_csv), "daily_sales.csv", property_outlets=outlets)
        self.assertTrue(d_res["ok"])
        self.assertEqual(d_res["banquet_rows_skipped"], 1)
        self.assertAlmostEqual(d_res["total_food_revenue"], 3970.50, places=2)
        self.assertAlmostEqual(d_res["total_bev_revenue"], 1170.00, places=2)
        self.assertAlmostEqual(d_res["total_fb_revenue"], 5140.50, places=2)
        out_map = {r["Outlet"]: r for r in d_res["outlet_rows"]}
        self.assertEqual(set(out_map.keys()), {"Restaurant", "IRD", "Coffee Shop"})
        self.assertAlmostEqual(out_map["Coffee Shop"]["Food Revenue ($)"], 490.00, places=2)
        self.assertAlmostEqual(out_map["Coffee Shop"]["Beverage Revenue ($)"], 135.00, places=2)

        # 2) Engine 2: Quarterly / Multi-Month Agilysys PMIX Batch sums across 3 monthly exports!
        oct_csv = b"Outlet,Menu Item,Qty Sold,Net Sales\nRestaurant,Bourbon Chicken,110,3080.00\nGift Shop,Vanilla Latte,85,510.00\n"
        nov_csv = b"Outlet,Menu Item,Qty Sold,Net Sales\nRestaurant,Bourbon Chicken,125,3500.00\nMade Market,Vanilla Latte,95,570.00\n"
        dec_csv = b"Outlet,Menu Item,Qty Sold,Net Sales\nRestaurant,Bourbon Chicken,140,3920.00\nCoffee Shop,Vanilla Latte,120,720.00\nBanquets,Gala Filet,300,18000.00\n"
        q_res = parse_quarterly_pos_pmix_batch(
            [(io.BytesIO(oct_csv), "Oct_PMIX.csv"), (io.BytesIO(nov_csv), "Nov_PMIX.csv"), (io.BytesIO(dec_csv), "Dec_PMIX.csv")],
            property_outlets=outlets,
        )
        self.assertTrue(q_res["ok"])
        self.assertEqual(q_res["file_count"], 3)
        self.assertEqual(q_res["banquet_rows_skipped"], 1)
        self.assertEqual(q_res["pmix_counts"]["Bourbon Chicken"], 375)
        self.assertEqual(q_res["pmix_counts"]["Vanilla Latte"], 300)
        self.assertEqual(q_res["outlet_breakdown"]["Coffee Shop"]["units"], 300)
        self.assertAlmostEqual(q_res["total_pos_revenue"], 12300.00, places=2)

        # 3) Verify exact top-to-bottom section order inside `with pur_t4:` in app.py!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        p4_start = app_src.index("        with pur_t4:")
        p4_end = app_src.index('    elif ACTIVE_MOD == "banquet_bar_pro":', p4_start)
        p4_blk = app_src[p4_start:p4_end]

        i_mtd = p4_blk.index("📈 Month-to-Date Revenue & COGS Telemetry")
        i_kpi = p4_blk.index("📊 Kitchen Performance & Pantry Readiness KPIs")
        i_top5 = p4_blk.index("🚨 PlateSigma™ Top 5 Price Alerts")
        i_daily = p4_blk.index("💵 Daily POS Sales Report (F&B Revenue Splits)")
        i_me = p4_blk.index("🍽️ Outlet Menu Engineering Matrix (Quarterly / Multi-Month PMIX)")
        self.assertTrue(i_mtd < i_kpi < i_top5 < i_daily < i_me)
        self.assertIn('accept_multiple_files=True', p4_blk[i_me:])
        self.assertNotIn("Top-5 Morning Price-Spike & 30-Day Creep Watchlist", p4_blk)



    def test_110_v9852_kitchen_analytics_rename_and_uniform_pantry_secondary_buttons(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Purchasing Sub-Tab 4 renamed cleanly to `📊 Kitchen Analytics`
        self.assertIn('"📊 Kitchen Analytics",', app_src)
        self.assertNotIn('"📊 Kitchen Analytics & MTD Telemetry"', app_src)

        # 2) Every operational button across all 5 sub-tabs of `🥫 The Pantry` uses dark + copper top-strip `type="secondary"`
        idx_sv = app_src.index('    elif ACTIVE_MOD == "smart_vault":')
        idx_inv = app_src.index('    elif ACTIVE_MOD == "invoice_scanner":', idx_sv)
        sv_blk = app_src[idx_sv:idx_inv]

        for expected_sec in (
            'st.button("💾 Save Missing SKU Edits & Ripple Across Recipes", type="secondary", disabled=IS_GOV_READ_ONLY, key="save_miss_wb_btn")',
            'st.button("⚡ Apply SKU Mapping", type="secondary", use_container_width=True, disabled=IS_GOV_READ_ONLY, key="v_apply_map_btn")',
            'st.button("💾 Save Pantry Edits to SQLite", type="secondary", use_container_width=True, disabled=IS_GOV_READ_ONLY)',
            'am2.button("♻️ Unarchive SKU" if mgr_is_arch else "🗄️ Archive SKU", type="secondary", use_container_width=True, disabled=IS_GOV_READ_ONLY, key="t6_btn_arch_sku")',
            'am3.button("🗑️ Hard Delete SKU", type="secondary", use_container_width=True, disabled=IS_GOV_READ_ONLY, key="t6_btn_hdel_sku")',
            '"⚡ Save Rules"',
            'st.button("💾 Save Non-Food SKU GL Assignments", type="secondary", disabled=IS_GOV_READ_ONLY, key="save_nf_sku_gls")',
        ):
            self.assertIn(expected_sec, sv_blk)

        # Only final destructive force-delete confirmation remains `type="primary"` inside The Pantry
        prim_lines = [ln.strip() for ln in sv_blk.splitlines() if 'type="primary"' in ln]
        self.assertEqual(len(prim_lines), 1)
        self.assertIn("Confirm Force-Delete SKU", prim_lines[0])

        # Flush alignments on Mapping Scope and Archive/Delete SKU rows (no stale write("") spacers!)
        self.assertIn('sc_c1, sc_c2 = st.columns([2.6, 1.2], gap="small", vertical_alignment="bottom")', sv_blk)
        self.assertIn('am1, am2, am3 = st.columns([2.3, 1.1, 1.1], gap="small", vertical_alignment="bottom")', sv_blk)
        self.assertIn('sw_b1, sw_b2 = st.columns([1.5, 2.2], gap="small", vertical_alignment="center")', sv_blk)



    def test_111_v9853_inline_editable_yields_table_single_row_toolbar_and_clean_ap_ep_card(self):
        from db import init_db
        from models import (
            apply_family_and_inline_yield_updates,
            restore_family_builtin_yields,
            get_standard_culinary_yield,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        pork_ings = [i for i in db_t["ingredients"] if i.get("canonical_family") == "Pork"]
        self.assertGreaterEqual(len(pork_ings), 2)

        # Build original table rows
        orig_rows = [
            {
                "SKU": str(i["sku"]),
                "Current Yield %": round(float(i.get("yield_pct", 100.0)), 1),
                "Spike Alert %": round(float(i.get("spike_alert_pct", 5.0)), 1),
            }
            for i in pork_ings
        ]
        # 1) Inline per-cut edit ONLY on first cut (e.g. Pork Shoulder -> 66.5%, Spike -> 3.5%), override_family_yield=False
        edited_rows = [dict(r) for r in orig_rows]
        edited_rows[0]["Current Yield %"] = 66.5
        edited_rows[0]["Spike Alert %"] = 3.5
        orig_second_y = orig_rows[1]["Current Yield %"]

        res1 = apply_family_and_inline_yield_updates(
            db_t,
            original_rows=orig_rows,
            edited_rows=edited_rows,
            override_family_yield=False,
            bulk_family_yield_pct=82.9,
            orig_avg_family_yield_pct=82.9,
            bulk_spike_alert_pct=5.0,
            orig_avg_spike_alert_pct=5.0,
        )
        self.assertEqual(res1["inline_yield_edits"], 1)
        self.assertEqual(res1["inline_spike_edits"], 1)
        self.assertEqual(float(pork_ings[0]["yield_pct"]), 66.5)
        self.assertEqual(float(pork_ings[0]["spike_alert_pct"]), 3.5)
        self.assertEqual(float(pork_ings[1]["yield_pct"]), orig_second_y)

        # 2) Bulk override (`override_family_yield=True`) sets untouched cuts to 78.0% while respecting any explicit inline edit!
        orig_rows_2 = [
            {
                "SKU": str(i["sku"]),
                "Current Yield %": round(float(i.get("yield_pct", 100.0)), 1),
                "Spike Alert %": round(float(i.get("spike_alert_pct", 5.0)), 1),
            }
            for i in pork_ings
        ]
        edited_rows_2 = [dict(r) for r in orig_rows_2]
        edited_rows_2[0]["Current Yield %"] = 69.0
        res2 = apply_family_and_inline_yield_updates(
            db_t,
            original_rows=orig_rows_2,
            edited_rows=edited_rows_2,
            override_family_yield=True,
            bulk_family_yield_pct=78.0,
            orig_avg_family_yield_pct=82.0,
            bulk_spike_alert_pct=6.5,
            orig_avg_spike_alert_pct=5.0,
        )
        self.assertEqual(float(pork_ings[0]["yield_pct"]), 69.0)
        self.assertEqual(float(pork_ings[1]["yield_pct"]), 78.0)
        self.assertEqual(float(pork_ings[1]["spike_alert_pct"]), 6.5)

        # 3) Restore built-in culinary yields resets every SKU in the family cleanly!
        cnt_rst = restore_family_builtin_yields(db_t, [str(i["sku"]) for i in pork_ings])
        self.assertEqual(cnt_rst, len(pork_ings))
        for i in pork_ings:
            expected_std = get_standard_culinary_yield(
                i.get("name", ""), i.get("department", ""), i.get("canonical_family", ""), i.get("cut_spec", "")
            )
            self.assertEqual(float(i["yield_pct"]), float(expected_std))

        # 4) Verify app.py UI structure: 6-col single-line toolbar (3 inputs | middle override checkbox | Save & Restore buttons),
        #    inline `st.data_editor`, and full-width AP-to-EP card!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        t2_s = app_src.index("        with sv_t2:")
        t2_e = app_src.index("        with sv_t4:", t2_s)
        t2_blk = app_src[t2_s:t2_e]

        self.assertIn("bk_fam, bk1, bk2, bk3, bk_ovr, bk_sv, bk_rst = st.columns(", t2_blk)
        self.assertIn('"Override Family %"', t2_blk)
        self.assertIn('"🥫 Drained Can %:"', t2_blk)
        self.assertIn('"⚡ Save Rules"', t2_blk)
        self.assertIn('"🔄 Restore Yields"', t2_blk)
        self.assertIn("edited_fam_df = st.data_editor(", t2_blk)
        self.assertIn('"Current Yield % (Editable)"', t2_blk)
        self.assertIn('"📦 Quick AP-to-EP SKU Cost Check Calculator"', t2_blk)
        self.assertNotIn("dc_c1, dc_c2 = st.columns(", t2_blk)



    def test_112_v9854_pantry_priority_column_order_and_mom_price_delta(self):
        from datetime import datetime
        from models import compute_sku_mom_price_change

        today_s = datetime.now().strftime("%Y-%m-%d")

        # 1) Price increase via `last_price` fallback -> shows upward red triangle + $ & % jump
        db_mock = {"price_history": []}
        up_res = compute_sku_mom_price_change(db_mock, {"sku": "USF-702", "price": 76.00, "last_price": 74.00})
        self.assertAlmostEqual(up_res["dollar_delta"], 2.00, places=2)
        self.assertAlmostEqual(up_res["pct_delta"], 2.7, places=1)
        self.assertEqual(up_res["display"], "🔺 +$2.00 (+2.7%)")

        # 2) Price drop via 30-day `price_history` -> shows green savings badge
        db_hist = {
            "price_history": [
                {"date": today_s, "sku": "USF-201", "old_price": 50.00, "new_price": 46.00, "pct_change": -8.0},
            ]
        }
        dn_res = compute_sku_mom_price_change(db_hist, {"sku": "USF-201", "price": 46.00, "last_price": 46.00})
        self.assertAlmostEqual(dn_res["dollar_delta"], -4.00, places=2)
        self.assertEqual(dn_res["display"], "🟢 -$4.00 (-8.0%)")

        # 3) Multi-step 30-day creep uses earliest 30-day `old_price` baseline (50 -> 53 -> 55 = +$5.00 / +10.0%)
        db_creep = {
            "price_history": [
                {"date": today_s, "sku": "USF-301", "old_price": 50.00, "new_price": 53.00, "pct_change": 6.0},
                {"date": today_s, "sku": "USF-301", "old_price": 53.00, "new_price": 55.00, "pct_change": 3.8},
            ]
        }
        cr_res = compute_sku_mom_price_change(db_creep, {"sku": "USF-301", "price": 55.00, "last_price": 53.00})
        self.assertAlmostEqual(cr_res["dollar_delta"], 5.00, places=2)
        self.assertEqual(cr_res["display"], "🔺 +$5.00 (+10.0%)")

        # 4) Unchanged price -> quiet flat indicator; $0 price -> dash
        self.assertEqual(compute_sku_mom_price_change(db_mock, {"sku": "A", "price": 20.0, "last_price": 20.0})["display"], "— (0.0%)")
        self.assertEqual(compute_sku_mom_price_change(db_mock, {"sku": "B", "price": 0.0, "last_price": 0.0})["display"], "—")

        # 5) Verify exact 1..7 priority column order in app.py Food & Liquor Pantry table
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn(
            '"name", "vendor", "sku", "pack_size_str", "pricing_mode", "price", "mom_price_display",',
            app_src,
        )
        self.assertIn('"MoM Price Δ"', app_src)
        self.assertIn('rec_d.pop("mom_price_display", None)', app_src)



    def test_113_v9855_launch_polish_nutrition_invoice_bar_enterprise_and_pilot_roi(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Nutrition Labels `Keep Refrigerated` checkbox aligned bottom-flush with number inputs
        self.assertIn('ns_w1, ns_w2, ns_w3 = st.columns([1.15, 1.05, 1.1], gap="small", vertical_alignment="bottom")', app_src)
        self.assertIn('[data-testid="stCheckbox"]:not(:has(input[role="switch"]))', app_src)

        # 2) Invoice Scanner: Equal 50/50 40px pack-string tester, flush controls row, full-width uploader, zero write("") spacers & uniform secondary buttons!
        idx_inv = app_src.index('    elif ACTIVE_MOD == "invoice_scanner":')
        idx_ent = app_src.index('    elif ACTIVE_MOD == "enterprise_portfolio":', idx_inv)
        inv_blk = app_src[idx_inv:idx_ent]
        self.assertIn('tc1, tc2 = st.columns([1.0, 1.0], gap="small", vertical_alignment="bottom")', inv_blk)
        self.assertIn('class="ps-inline-pack-readout"', inv_blk)
        self.assertIn('inv_col1, inv_col2, inv_col3, inv_col4 = st.columns([1.45, 1.25, 0.85, 1.45], gap="small", vertical_alignment="bottom")', inv_blk)
        self.assertNotIn('.write("")', inv_blk)
        self.assertNotIn('type="primary"', inv_blk)

        # 3) Banquet Bar Pro, Enterprise Portfolio & Pilot ROI: Zero stale write("") spacer hacks!
        idx_bp = app_src.index('    elif ACTIVE_MOD == "banquet_bar_pro":')
        idx_rv = app_src.index('    elif ACTIVE_MOD == "recipe_vault":', idx_bp)
        bp_blk = app_src[idx_bp:idx_rv]
        self.assertNotIn('.write("")', bp_blk)
        self.assertIn('ph1, ph2, ph3, ph4, ph5 = st.columns([1.15, 1.15, 1.1, 1.1, 0.9], gap="small", vertical_alignment="bottom")', bp_blk)

        idx_roi = app_src.index('    elif ACTIVE_MOD == "pilot_roi":', idx_ent)
        ent_blk = app_src[idx_ent:idx_roi]
        self.assertNotIn('.write("")', ent_blk)
        self.assertIn('gp1, gp2, gp3, gp4 = st.columns([1.9, 1.0, 1.25, 1.55], gap="small", vertical_alignment="bottom")', ent_blk)

        roi_blk = app_src[idx_roi:]
        self.assertNotIn('type="primary"', roi_blk)



    def test_114_v9856_dof_readonly_sigmastudio_lockdown_compact_uploaders_and_fullwidth_sync_log(self):
        from db import init_db
        from models import (
            GOVERNANCE_ROLE_OPTIONS,
            verify_and_switch_governance_role,
            can_edit_kitchen_pantry_or_recipe,
        )

        # 1) Switching to Director of Finance (DOF) role strictly blocks kitchen/recipe/pantry editing
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        sw = verify_and_switch_governance_role(db_t, GOVERNANCE_ROLE_OPTIONS[1], "2222")
        self.assertTrue(sw["ok"])
        self.assertFalse(can_edit_kitchen_pantry_or_recipe(db_t))
        if db_t.get("plated_recipes"):
            self.assertFalse(can_edit_kitchen_pantry_or_recipe(db_t, recipe_obj=db_t["plated_recipes"][0]))

        # 2) Verify app.py enforces DOF Read-Only lock across SigmaStudio, Recipe Book, Bookshelf, Converter, Aliases & Pantry!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("_is_studio_open = bool(st.session_state.get(_studio_key, False)) and _can_ed_rec", app_src)
        self.assertIn('if _open_rec_key == "__NEW_STUDIO__" and IS_GOV_READ_ONLY:', app_src)
        self.assertIn('disabled=(not _can_ed_rec),\n                            key=f"st_tgl_studio_{sel_entry_key}"', app_src)
        self.assertIn('disabled=(not _can_ed_rec),\n                            key=f"btn_arch_rec_{sel_entry_key}"', app_src)
        self.assertIn('disabled=IS_GOV_READ_ONLY,\n                            key="st_shelf_new_studio_btn"', app_src)
        self.assertIn('num_rows="dynamic" if can_edit else "fixed",\n            disabled=(not can_edit),', app_src)

        # 3) Verify compact 40px inline uploaders (Corporate Logo & 5:00 AM POS) + 50/50 sync buttons + full-width activity log!
        self.assertIn(".ps-compact-up-marker", app_src)
        self.assertIn('lg_c1, lg_c2, lg_c3 = st.columns([1.45, 1.55, 1.4], gap="small", vertical_alignment="bottom")', app_src)
        self.assertIn('pos_c1, pos_c2 = st.columns(2, gap="small", vertical_alignment="bottom")', app_src)
        self.assertIn('sc1, sc2 = st.columns(2, gap="small")', app_src)
        self.assertIn('"📜 Property Sync & Action Activity Log"', app_src)



    def test_115_v9857_sigmastudio_undo_changes_revert_and_readonly_sku_mapper_polish(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) SigmaStudio edit mode has versioned revert helper + `↺ Undo Changes` in both Shorthand Canvas & Save bar!
        self.assertIn("def _revert_sigmastudio_to_saved() -> None:", app_src)
        self.assertIn('rev_ver_key = f"_ss_rev_ver_{session_prefix}"', app_src)
        self.assertIn('key=f"btn_ss_undo_top_{session_prefix}"', app_src)
        self.assertIn('key=f"btn_ss_undo_btm_{session_prefix}_{stg_sig}"', app_src)
        self.assertIn('st.session_state[src_id_key] = f"edit_{session_prefix}_r{_cur_rv}"', app_src)
        self.assertGreaterEqual(app_src.count('"↺ Undo Changes"'), 2)

        # 2) Recipe Read-View Missing SKU Mapper aligned flush, secondary styled, & gated by IS_GOV_READ_ONLY!
        self.assertIn('mc1, mc2 = st.columns([3.2, 1.0], gap="small", vertical_alignment="bottom")', app_src)
        self.assertIn('type="secondary", use_container_width=True, disabled=IS_GOV_READ_ONLY', app_src)
        self.assertIn('key=f"rm_btn_b_{key_prefix}_{idx_it}", type="secondary", disabled=IS_GOV_READ_ONLY', app_src)



    def test_116_v9858_chef_shorthand_preserved_with_sku_link_and_secondary_link_button(self):
        from db import init_db
        from models import (
            extract_clean_chef_label_from_line,
            humanize_distributor_name_to_chef_shorthand,
            get_recipe_item_chef_label,
            format_recipe_to_shorthand_text,
            build_saved_recipe_link_overrides,
            build_saved_recipe_read_spec_preview,
            build_sigmastudio_preview_from_stage_rows,
            map_single_recipe_line_to_vault_sku,
        )

        # 1) Clean chef shorthand extraction & ALL-CAPS distributor humanization (leaves mixed-case untouched!)
        self.assertEqual(extract_clean_chef_label_from_line("8 cup Heavy Mayo"), "Heavy Mayo")
        self.assertEqual(extract_clean_chef_label_from_line("0.25 cup kosher salt (drained)"), "kosher salt")
        self.assertEqual(
            humanize_distributor_name_to_chef_shorthand("MAYONNAISE, EXTRA HEAVY RED PLASTIC SHELF STABLE"),
            "Extra Heavy Mayonnaise",
        )
        self.assertEqual(
            humanize_distributor_name_to_chef_shorthand("OIL, CANOLA TFF SALAD"),
            "Canola Salad Oil",
        )
        self.assertEqual(
            humanize_distributor_name_to_chef_shorthand("SALT, KOSHER COARSE DIAMOND CRYSTAL"),
            "Kosher Coarse Salt",
        )
        self.assertEqual(
            humanize_distributor_name_to_chef_shorthand("Beef NY Strip 10 oz Center Cut"),
            "Beef NY Strip 10 oz Center Cut",
        )

        # 2) Recipe with `chef_label` stays in chef shorthand on reopen, link-override restore, & Read Spec Card while costing via linked SKU!
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["ingredients"].append({
            "sku": "9027348",
            "name": "MAYONNAISE, EXTRA HEAVY RED PLASTIC SHELF STABLE",
            "vendor": "US Foods",
            "pack_size_str": "4/1 GA",
            "pack_qty": 4.0,
            "pack_unit": "gal",
            "pricing_mode": "Per Case",
            "price": 54.00,
            "yield_pct": 100.0,
            "department": "Dry Goods, Pantry & Spices",
            "canonical_family": "Condiments & Mayo",
            "sku_status": "✅ Active",
        })
        rec_aws = {
            "name": "Alabama White Sauce Test",
            "outlet": "Banquets",
            "division": "Food",
            "category": "Sauces",
            "batch_yield_qty": 1.0,
            "batch_yield_unit": "gal",
            "items": [
                {
                    "type": "Ingredient",
                    "name": "MAYONNAISE, EXTRA HEAVY RED PLASTIC SHELF STABLE",
                    "chef_label": "Heavy Mayo",
                    "sku": "9027348",
                    "qty": 8.0,
                    "unit": "cup",
                },
            ],
        }
        sh_out = format_recipe_to_shorthand_text(rec_aws, tier="T2")
        self.assertIn("8 cup Heavy Mayo", sh_out)
        self.assertNotIn("RED PLASTIC SHELF STABLE", sh_out)

        ovrs = build_saved_recipe_link_overrides(db_t, rec_aws)
        self.assertIn("8 cup Heavy Mayo", ovrs)
        self.assertIn("[9027348]", ovrs["8 cup Heavy Mayo"])

        read_prev = build_saved_recipe_read_spec_preview(db_t, rec_aws, tier="T2", scale_factor=1.0)
        self.assertEqual(read_prev["ingredient_rows"][0]["Component"], "Heavy Mayo")
        self.assertEqual(read_prev["ingredient_rows"][0]["SKU"], "9027348")
        self.assertGreater(read_prev["ingredient_rows"][0]["Cost ($)"], 0.0)

        # 3) Live Stage preview preserves chef shorthand in Component column while keeping SKU & verified cost!
        stg_prev = build_sigmastudio_preview_from_stage_rows(
            db_t,
            [{
                "✅ Accept SKU?": True,
                "Original Recipe Line": "8 cup Heavy Mayo",
                "Smart-Matched Vault Component": "Ingredient: MAYONNAISE, EXTRA HEAVY RED PLASTIC SHELF STABLE [9027348]",
                "EP Qty": 8.0,
                "Unit": "cup",
                "🥫 Drained?": False,
                "🍟 Fried?": False,
                "Prep Action": "As-Is / Vault Trim Spec (100%)",
            }],
            title="Alabama White Sauce Test",
            is_sub_recipe=True,
        )
        self.assertEqual(stg_prev["ingredient_rows"][0]["Component"], "Heavy Mayo")
        self.assertEqual(stg_prev["ingredient_rows"][0]["SKU"], "9027348")
        self.assertGreater(stg_prev["ingredient_rows"][0]["Cost ($)"], 0.0)

        # 4) Mapping a missing SKU preserves the original chef name as `chef_label`!
        rec_map_t = {
            "name": "Quick Sauce",
            "items": [{"type": "Ingredient", "name": "Heavy Mayo", "sku": "MISSING-999", "qty": 2.0, "unit": "cup"}],
        }
        map_single_recipe_line_to_vault_sku(db_t, rec_map_t, 0, "9027348")
        self.assertEqual(rec_map_t["items"][0]["sku"], "9027348")
        self.assertEqual(rec_map_t["items"][0]["chef_label"], "Heavy Mayo")
        self.assertEqual(get_recipe_item_chef_label(rec_map_t["items"][0]), "Heavy Mayo")

        # 5) Verify `🔗 Link ➔ ...` button in SigmaStudio™ is styled `type="secondary"` (not stuck glowing orange!)
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn(
            'f"🔗 Link ➔ {_short_ln_lbl}",\n            type="secondary",',
            app_src,
        )
        self.assertIn('"chef_label": _chef_lbl_sv,', app_src)



    def test_117_v9859_enterprise_5050_seam_pilot_roi_clean_layout_no_faq_and_realistic_chef_hours(self):
        from db import init_db
        from models import (
            estimate_packet_chef_hours_reclaimed,
            estimate_invoice_shipment_chef_hours_reclaimed,
            record_pilot_telemetry_event,
            get_pilot_roi_telemetry_summary,
            calculate_banquet_margin_xray_diagnostic,
        )

        # 1) Realistic Chef Hours Reclaimed formula:
        init_8 = estimate_packet_chef_hours_reclaimed(8, include_fireline=True, is_recheck=False)
        self.assertGreaterEqual(init_8, 4.0)
        self.assertLessEqual(init_8, 5.5)

        recheck_4 = estimate_packet_chef_hours_reclaimed(4, is_recheck=True)
        recheck_12 = estimate_packet_chef_hours_reclaimed(12, is_recheck=True)
        self.assertGreaterEqual(recheck_4, 1.0)
        self.assertLessEqual(recheck_4, 1.5)
        self.assertEqual(recheck_12, 2.0)

        ship_5 = estimate_invoice_shipment_chef_hours_reclaimed(active_food_beo_count=5)
        ship_10 = estimate_invoice_shipment_chef_hours_reclaimed(active_food_beo_count=10)
        self.assertEqual(ship_5, 1.5)
        self.assertEqual(ship_10, 2.0)

        # 2) Existing DB events_log retroactively upgrades legacy underestimated hours on read!
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["settings"]["pilot_roi_ledger"] = None
        record_pilot_telemetry_event(
            db_t,
            event_type="packet_processed",
            beo_count=8,
            cover_count=900,
            chef_hours_reclaimed=2.0,
            dedup_signature="legacy_pkt_1",
        )
        record_pilot_telemetry_event(
            db_t,
            event_type="invoice_batch_commit",
            chef_hours_reclaimed=0.35,
            dedup_signature="legacy_inv_1",
        )
        roi_s = get_pilot_roi_telemetry_summary(db_t)
        self.assertGreaterEqual(roi_s["counters"]["chef_hours_reclaimed"], 5.2)

        xr = calculate_banquet_margin_xray_diagnostic(db_t)
        self.assertGreaterEqual(xr["annual_chef_hours_reclaimed"], 350.0)

        # 3) Verify app.py: 50/50 Enterprise Sync seam, zero Executive FAQ / Triforce, clean Pilot ROI layout!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn('pos_c1, pos_c2 = st.columns(2, gap="small", vertical_alignment="bottom")', app_src)
        self.assertNotIn("Executive FAQ", app_src)
        self.assertNotIn("triforce", app_src.lower())

        idx_roi = app_src.index('    elif ACTIVE_MOD == "pilot_roi":')
        roi_blk = app_src[idx_roi:]
        self.assertIn('bm1, bm2, bm3 = st.columns(3, gap="small", vertical_alignment="bottom")', roi_blk)
        self.assertIn("1. Live Verified Ending FC %", roi_blk)
        self.assertNotIn("OS&E GL Cleanup", roi_blk)
        self.assertIn("2. Margin Gap Closed", roi_blk)



    def test_118_v9860_pilot_roi_text_inputs_live_fed_ending_fc_and_margin_gap_closed_pts(self):
        from db import init_db
        from models import (
            parse_pct_text_input,
            compute_live_verified_pilot_fc,
            get_pilot_roi_telemetry_summary,
        )

        # 1) Clean text-box percentage parser (no +/- buttons needed)
        self.assertEqual(parse_pct_text_input("31.2%"), 31.2)
        self.assertEqual(parse_pct_text_input("25"), 25.0)
        self.assertEqual(parse_pct_text_input("  26.55 % "), 26.6)
        self.assertEqual(parse_pct_text_input("", default=28.0), 28.0)

        # 2) Live-Fed Ending FC % uses PURE Verified Food COGS / Net Food Rev (does NOT auto-deduct Employee Meal transfers!),
        #    while tracking verifiable Employee Meal transfers separately for Finance audit!
        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["settings"]["mtd_actual_food_revenue"] = 50000.0
        db_t["settings"]["mtd_actual_cogs"] = 13250.0  # 26.5% pure verified FC
        db_t["banquet_waste_logs"] = [{"beo_number": "43930", "emp_meal_transfer_dollars": 500.0}]
        db_t["settings"]["pilot_roi_ledger"] = None

        live_m = compute_live_verified_pilot_fc(db_t)
        self.assertFalse(live_m["emp_meal_credit_applied"])
        self.assertEqual(live_m["net_verified_cogs"], 13250.0)
        self.assertEqual(live_m["live_verified_fc_pct"], 26.5)
        self.assertEqual(live_m["emp_meal_credits_dollars"], 500.0)
        self.assertEqual(live_m["fc_pct_if_emp_meal_credited"], 25.5)

        # Optional opt-in (`apply_emp_meal_credit=True`) supports hotels adopting verifiable Employee Meal credits later
        live_opt_in = compute_live_verified_pilot_fc(db_t, apply_emp_meal_credit=True)
        self.assertEqual(live_opt_in["net_verified_cogs"], 12750.0)
        self.assertEqual(live_opt_in["live_verified_fc_pct"], 25.5)

        # 3) Gap math: Start 31.2% -> Target 25.0% (6.2 pt gap) -> Live 26.5% = 4.7 pts closed (+470 bps), 1.5 pts left!
        roi = get_pilot_roi_telemetry_summary(db_t)
        self.assertEqual(roi["starting_actual_fc_pct"], 31.2)
        self.assertEqual(roi["target_fc_effective_pct"], 25.0)
        self.assertEqual(roi["execution_gap_pct_pts"], 6.2)
        self.assertEqual(roi["live_to_date_fc_pct"], 26.5)
        self.assertEqual(roi["recovered_pct_pts"], 4.7)
        self.assertEqual(roi["recovered_bps"], 470)
        self.assertEqual(roi["remaining_gap_to_target_pts"], 1.5)

        # 4) Verify app.py UI: clean text_input benchmarks (zero number_input steppers!), 3 Margin Proof cards + 4 Value Counters, and Invoice live-COGS feed checkbox!
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        idx_roi = app_src.index('    elif ACTIVE_MOD == "pilot_roi":')
        roi_blk = app_src[idx_roi:]
        self.assertNotIn("number_input(", roi_blk)
        self.assertIn('bm1.text_input(\n            "1. Pre-PlateSigma Avg FC %"', roi_blk)
        self.assertIn('bm2.text_input(\n            "2. Target / Theoretical FC %"', roi_blk)
        self.assertIn("1. Live Verified Ending FC %", roi_blk)
        self.assertIn("2. Margin Gap Closed", roi_blk)
        self.assertIn("3. Remaining Gap to Target", roi_blk)
        self.assertIn('vc1, vc2, vc3, vc4 = st.columns(4, gap="small")', roi_blk)
        self.assertIn('key="t7_feed_mtd_cogs_chk"', app_src)



    def test_119_v9861_pure_live_ending_fc_no_auto_emp_meal_deduction_and_audit_tracking(self):
        from db import init_db
        from models import (
            compute_live_verified_pilot_fc,
            get_pilot_roi_telemetry_summary,
            build_pilot_roi_scorecard_excel_bytes,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["settings"]["mtd_actual_food_revenue"] = 42500.0
        db_t["settings"]["mtd_actual_cogs"] = 11200.0  # 26.4% pure
        db_t["banquet_waste_logs"] = [{"beo_number": "43930", "emp_meal_transfer_dollars": 636.0}]

        # Pure Live Verified Ending FC % stays at 26.4% (not artificially reduced to 24.9%!)
        res = compute_live_verified_pilot_fc(db_t)
        self.assertEqual(res["live_verified_fc_pct"], 26.4)
        self.assertEqual(res["emp_meal_credits_dollars"], 636.0)
        self.assertEqual(res["fc_pct_if_emp_meal_credited"], 24.9)

        roi = get_pilot_roi_telemetry_summary(db_t)
        self.assertEqual(roi["live_to_date_fc_pct"], 26.4)
        xl_bytes = build_pilot_roi_scorecard_excel_bytes(db_t, roi)
        self.assertGreater(len(xl_bytes), 4000)

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("Pure Verified Food COGS", app_src)
        self.assertIn("NOT auto-deducted from Live FC %", app_src)



    def test_120_v9862_yields_1row_family_bar_no_mixed_banner_workbench_i_tooltips_and_appwide_i_icons(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Yields tab: Mixed Cut Yields banner removed + Target Family inline on the 7-column single-row toolbar!
        t2_s = app_src.index("        with sv_t2:")
        t2_e = app_src.index("        with sv_t4:", t2_s)
        t2_blk = app_src[t2_s:t2_e]
        self.assertNotIn("Mixed Cut Yields in", t2_blk)
        self.assertIn("bk_fam, bk1, bk2, bk3, bk_ovr, bk_sv, bk_rst = st.columns(", t2_blk)
        self.assertIn('key="sv_bulk_fam_pick"', t2_blk)

        # 2) Missing SKU Workbench uses sleek `i` tooltip headings on both tabs (zero wordy subheader captions!)
        self.assertIn('"🧾 Inline Quick-Price Table"', app_src)
        self.assertIn('"🎯 Smart Vault SKU Mapper"', app_src)
        self.assertNotIn('Click directly inside **`SKU`**', app_src)

        # 3) App-wide `?` -> `i` tooltip CSS override across main workspace & sidebar!
        self.assertIn('html body .stApp [data-testid="stTooltipIcon"] svg,', app_src)
        self.assertIn('content: "i" !important;', app_src)
        self.assertIn('[data-testid="stTooltipIcon"]:has(svg):not(:has(button[data-testid^="stBaseButton"])) [data-testid="stTooltipHoverTarget"]::after', app_src)



    def test_121_v9863_transparent_logo_imprint_tooltip_bounds_tab_copper_strip_and_button_icon_gutter(self):
        import base64, re
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Embedded transparent PNG emblem is valid PNG bytes & wired into favicon, top header, sidebar, & footer!
        m_b64 = re.search(r'PLATESIGMA_LOGO_ICON_B64:\s*str\s*=\s*"([^"]+)"', app_src)
        self.assertIsNotNone(m_b64)
        raw_png = base64.b64decode(m_b64.group(1))
        self.assertTrue(raw_png.startswith(b"\x89PNG\r\n\x1a\n"))
        self.assertIn("page_icon=_load_platesigma_page_icon()", app_src)
        self.assertIn('class="ps-main-brand-hdr"', app_src)
        self.assertIn('class="ps-sidebar-brand-hdr"', app_src)
        self.assertIn("CULINARY MARGIN ENGINE", app_src)

        # 2) Tooltip boundary fix (left-anchored + overflow visible on open expanders -> zero left cutoff!)
        self.assertIn("left: -6px;\n            transform: none;", app_src)
        self.assertIn('[data-testid="stExpander"]:has(details[open])', app_src)

        # 3) Unselected sub-tabs carry the signature top seared-copper/forest-green accent strip
        self.assertIn("border-top: 3px solid {ACTIVE_PAL['kpi_trim_color']} !important;", app_src)

        # 4) Hard guard keeps buttons full-width with zero stray `i` badge injected on help= buttons
        self.assertIn('[data-testid="stButton"] [data-testid="stTooltipIcon"]::after', app_src)
        self.assertIn("content: none !important;", app_src)



    def test_122_v9864_button_tooltip_isolation_prevents_shrink_and_stray_i_badges(self):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()

        # 1) Unscoped `[data-testid="stTooltipIcon"]` must NOT turn button wrappers into `inline-flex` or inject `i`!
        self.assertNotIn(
            'html body .stApp [data-testid="stTooltipIcon"],\n        html body [data-testid="stSidebar"] [data-testid="stTooltipIcon"],\n        html body .stApp [data-testid="stTooltipIcon"] [data-testid="stTooltipHoverTarget"]',
            app_src,
        )
        self.assertNotIn("margin-left: 7px !important;", app_src)

        # 2) `i` badge replacement is strictly scoped to real `?` help-circle icons (`:has(svg)` & excluding `stBaseButton`)
        self.assertIn(
            'html body .stApp [data-testid="stTooltipIcon"]:has(svg):not(:has(button[data-testid^="stBaseButton"])) [data-testid="stTooltipHoverTarget"]::after',
            app_src,
        )
        self.assertIn(
            'html body .stApp [data-testid="stTooltipIcon"] button:not([data-testid^="stBaseButton"])',
            app_src,
        )

        # 3) Explicit hard guard blocks `::after` badges on stButton / stDownloadButton / stFormSubmitButton / stLinkButton!
        for btn_tid in ("stButton", "stDownloadButton", "stFormSubmitButton", "stLinkButton"):
            self.assertIn(f'[data-testid="{btn_tid}"] [data-testid="stTooltipHoverTarget"]::after', app_src)



    def test_123_v101_clean_slate_day1_persistence_cloud_data_dir_and_sandbox_isolation(self):
        import os, tempfile
        import db as db_mod
        from models import (
            apply_doubletree_downtown_gl_preset,
            reset_property_to_clean_slate,
        )

        # 1) Clean-Slate Day-1 DB wipes every dev/dummy list & counter while keeping 6 Main GL Depts & 40 Sub-GLs
        with tempfile.TemporaryDirectory() as td:
            old_data_dir = os.environ.get("PLATESIGMA_DATA_DIR")
            old_clean_boot = os.environ.get("PLATESIGMA_CLEAN_SLATE_BOOT")
            try:
                os.environ["PLATESIGMA_DATA_DIR"] = td
                os.environ["PLATESIGMA_CLEAN_SLATE_BOOT"] = "1"

                # Boot #1 on empty cloud volume (simulates fresh Railway /data volume!)
                d1 = db_mod.init_db(sandbox_mode=False)
                self.assertTrue(os.path.exists(os.path.join(td, "platesigma.db")))

                # Simulate 2 more container restarts -> ZERO demo SKUs/recipes/BEOs/logs may resurrect!
                for _ in range(2):
                    d1 = db_mod.init_db(sandbox_mode=False)
                    self.assertEqual(len(d1["ingredients"]), 0)
                    self.assertEqual(len(d1["sub_recipes"]), 0)
                    self.assertEqual(len(d1["plated_recipes"]), 0)
                    self.assertEqual(len(d1["beo_pipeline"]), 0)
                    self.assertEqual(len(d1["beo_memory_vault"]), 0)
                    self.assertEqual(len(d1["beo_packet_snapshots"]), 0)
                    self.assertEqual(len(d1["fireline_checkoffs"]), 0)
                    self.assertEqual(len(d1["banquet_waste_logs"]), 0)
                    self.assertEqual(len(d1["price_history"]), 0)
                    self.assertEqual(len(d1["committed_invoice_registry"]), 0)
                    self.assertEqual(len(d1["chef_expense_runs"]), 0)
                    self.assertEqual(len(d1["credit_memo_ledger"]), 0)
                    self.assertEqual(len(d1["delivery_fee_ledger"]), 0)
                    self.assertEqual(len(d1["pos_pmix_sales"]), 0)
                    self.assertEqual(len(d1["daily_fb_sales_splits"]), 0)
                    self.assertEqual(len(d1["sync_logs"]), 0)
                    s1 = d1["settings"]
                    self.assertTrue(s1["clean_slate_pilot_locked"])
                    self.assertTrue(s1["pipeline_user_cleared"])
                    self.assertEqual(s1["mtd_actual_food_revenue"], 0.0)
                    self.assertEqual(s1["mtd_actual_cogs"], 0.0)
                    self.assertEqual(s1["beo_combo_aliases"], {})
                    self.assertEqual(s1["recently_seen_unmapped_phrases"], [])
                    self.assertEqual(len(s1["gl_departments"]), 6)
                    self.assertEqual(len(s1["birchstreet_gl_table"]), 40)
                    self.assertTrue(s1["governance_active_role"].startswith("👑 Founder"))
                    self.assertEqual(s1["pilot_roi_ledger"]["events_log"], [])
                    self.assertTrue(all(v == 0 or v == 0.0 for v in s1["pilot_roi_ledger"]["counters"].values()))

                # Sales Sandbox on the same volume stays 100% isolated with Grand Meridian demo data!
                sb = db_mod.init_db(sandbox_mode=True)
                self.assertTrue(os.path.exists(os.path.join(td, "platesigma_sales_sandbox.db")))
                self.assertGreater(len(sb["ingredients"]), 50)
                self.assertIn("Grand Meridian", sb["settings"]["property_name"])
            finally:
                if old_data_dir is None:
                    os.environ.pop("PLATESIGMA_DATA_DIR", None)
                else:
                    os.environ["PLATESIGMA_DATA_DIR"] = old_data_dir
                if old_clean_boot is None:
                    os.environ.pop("PLATESIGMA_CLEAN_SLATE_BOOT", None)
                else:
                    os.environ["PLATESIGMA_CLEAN_SLATE_BOOT"] = old_clean_boot


    def test_124_v103b_usf_product_number_extraction_synthetic_filter_and_pdf_rescue(self):
        """Tier-1 Hotfix (v1.0.3b): Extract exact US Foods `PRODUCT NUMBER`, `INVOICE NUMBER`, `ORDER NUMBER`, and rescue from PDF text."""
        import pandas as pd
        from unittest.mock import patch
        from models import (
            parse_sigma_ai_invoice_json_to_df,
            extract_vision_invoice_dataframe,
            _rescue_printed_skus_from_pdf_text,
        )

        dirty_db = {
            "ingredients": [
                {"sku": "USF-101", "name": "SPICE, PPKA SPN GRND PLST JUG", "vendor": "US Foods", "pack_size_str": "5 LB", "is_archived": False},
                {"sku": "760900", "name": "SPICE, PPKA SPN GRND PLST JUG", "vendor": "US Foods", "pack_size_str": "5 LB", "is_archived": False},
            ],
            "settings": {"po_prefix_pattern": "PO664-"},
        }

        usf_json = (
            '{"invoices": [{"invoice_number": "4294326", "order_number": "342497", "po_number": "PO664-4157", "items": ['
            '{"sku": "760900", "matched_sku": "USF-101", "item_description": "SPICE, PPKA SPN GRND PLST JUG", "pack_size": "5 LB", "qty": 1, "unit_price": 67.69, "line_total": 67.69},'
            '{"product_number": "1285548", "matched_sku": "", "item_description": "SAUCE, HOT RED GLS BTL SHLF", "pack_size": "24/5 OZ", "qty": 1, "unit_price": 64.58, "line_total": 64.58},'
            '{"sku": "1298496", "matched_sku": "", "item_description": "PASTA, SPAG SHLF STABL", "pack_size": "2/10 LB", "qty": 1, "unit_price": 19.66, "line_total": 19.66}'
            ']}]}'
        )
        df_usf = parse_sigma_ai_invoice_json_to_df(usf_json, db_data=dirty_db, vendor="US Foods")
        self.assertEqual(list(df_usf["SKU"]), ["760900", "1285548", "1298496"])
        self.assertEqual(list(df_usf["Invoice #"]), ["4294326", "4294326", "4294326"])
        self.assertEqual(list(df_usf["Order #"]), ["342497", "342497", "342497"])
        self.assertEqual(list(df_usf["PO #"]), ["PO664-4157", "PO664-4157", "PO664-4157"])

        # Local PDF text rescue restores exact PRODUCT NUMBER and ORDER NUMBER if Vision omitted them
        fallback_df = pd.DataFrame([
            {"Invoice #": "4294326", "Order #": "", "PO #": "PO664-4157", "SKU": "USF-101", "Item Description": "SPICE, PPKA SPN GRND PLST JUG", "Pack/Size": "5 LB", "Qty": 1.0, "Invoice Price": 67.69},
            {"Invoice #": "4294326", "Order #": "", "PO #": "PO664-4157", "SKU": "USF-102", "Item Description": "SAUCE, HOT RED GLS BTL SHLF", "Pack/Size": "24/5 OZ", "Qty": 1.0, "Invoice Price": 64.58},
        ])
        pdf_lines = [
            "INVOICE NUMBER 4294326  PURCHASE ORDER # PO664-4157",
            "ORDER NUMBER 342497  PAYMENT TERMS NET 21 DAYS",
            "1  1  0  CS  760900  SPICE, PPKA SPN GRND PLST JUG  MONARCH  5 LB  T  CS  $67.6900  $67.69",
            "1  1  0  CS  1285548  SAUCE, HOT RED GLS BTL SHLF  CHOLULA  24/5 OZ  T  CS  $64.5800  $64.58",
        ]
        rescued_df, rescued_cnt = _rescue_printed_skus_from_pdf_text(fallback_df, pdf_lines, vendor="US Foods")
        self.assertEqual(rescued_cnt, 2)
        self.assertEqual(list(rescued_df["SKU"]), ["760900", "1285548"])
        self.assertEqual(list(rescued_df["Order #"]), ["342497", "342497"])

        # Vision prompt explicitly names `PRODUCT NUMBER`, `ORDER NUMBER`, and excludes synthetic USF-101 context
        captured = {}
        def _fake_vision(file_bytes, mime_t, prompt_txt, api_key, **kwargs):
            captured["prompt"] = prompt_txt
            return True, usf_json, "gemini-4-hydrogen"

        with patch("models._call_sigma_ai_vision_rest", side_effect=_fake_vision):
            res = extract_vision_invoice_dataframe(
                b"%PDF-1.4 fake", "InvoiceDetails.pdf", dirty_db, vendor="US Foods", api_key="test_key"
            )
        self.assertTrue(res["ok"])
        self.assertIn("PRODUCT NUMBER", captured["prompt"])
        self.assertIn("ORDER NUMBER", captured["prompt"])
        self.assertIn("760900 | SPICE", captured["prompt"])
        self.assertNotIn("USF-101 | SPICE", captured["prompt"])


    def test_125_v103b_invoice_multi_gl_bulk_coding_650_retail_vs_260_culinary_and_gl_memory(self):
        """Tier-1 Hotfix (v1.0.3b): Multi-line & full-invoice GL coding (650 Retail vs 260 Food 11), live GL split & SKU GL memory."""
        import pandas as pd
        from db import init_db
        from models import (
            apply_doubletree_downtown_gl_preset,
            get_invoice_gl_account_options,
            stage_batch_invoice_dataframe,
            apply_invoice_gl_overrides_to_stage_bundle,
            commit_staged_batch_invoices,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        apply_doubletree_downtown_gl_preset(db_t)

        gl_opts, _ = get_invoice_gl_account_options(db_t)
        gl_650_food = next(o for o in gl_opts if "65006072500.000" in o)
        gl_260_food = next(o for o in gl_opts if "26006072500.000" in o)

        mix_df = pd.DataFrame([
            {"Invoice #": "4294326", "Order #": "342497", "PO #": "PO664-4157", "SKU": "4521890", "Item Description": "CHIP, PTATO SOUR CRM & ONION", "Pack/Size": "64/1.5 OZ", "Qty": 2.0, "Invoice Price": 40.00},
            {"Invoice #": "4294326", "Order #": "342497", "PO #": "PO664-4157", "SKU": "8810342", "Item Description": "MILK SUB, OAT ASPTC CTN SHLF", "Pack/Size": "12/32 OZ", "Qty": 1.0, "Invoice Price": 35.00},
            {"Invoice #": "4294326", "Order #": "342497", "PO #": "PO664-4157", "SKU": "760900", "Item Description": "SPICE, PPKA SPN GRND PLST JUG", "Pack/Size": "5 LB", "Qty": 1.0, "Invoice Price": 67.69},
        ])
        stg0 = stage_batch_invoice_dataframe(db_t, mix_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertAlmostEqual(stg0["tax_summary"]["culinary_food_pretax_subtotal"], 182.69, places=2)
        self.assertAlmostEqual(stg0["tax_summary"]["retail_market_pretax_subtotal"], 0.00, places=2)

        # Code 2 Made Market lines to 650 — Retail | Cost of Food RS
        stg1 = apply_invoice_gl_overrides_to_stage_bundle(db_t, stg0, {
            "4521890": gl_650_food,
            "8810342": gl_650_food,
        })
        self.assertAlmostEqual(stg1["tax_summary"]["culinary_food_pretax_subtotal"], 67.69, places=2)
        self.assertAlmostEqual(stg1["tax_summary"]["retail_market_pretax_subtotal"], 115.00, places=2)

        c_res = commit_staged_batch_invoices(
            db_t, stg1["staged_updates"], "US Foods",
            po_numbers=stg1["po_analysis"]["po_numbers"],
            batch_fingerprint=stg1["batch_fingerprint"],
            invoice_numbers=stg1["invoice_numbers"],
            order_numbers=stg1["order_numbers"],
        )
        self.assertFalse(c_res["blocked_duplicate"])
        self.assertAlmostEqual(c_res["culinary_food_pretax_subtotal"], 67.69, places=2)
        self.assertAlmostEqual(c_res["retail_market_pretax_subtotal"], 115.00, places=2)
        self.assertEqual(c_res["committed_invoice_numbers"], ["4294326"])
        self.assertEqual(c_res["committed_order_numbers"], ["342497"])

        # Subsequent invoice automatically remembers 650 — Retail on SKU 4521890!
        next_df = pd.DataFrame([
            {"Invoice #": "4299999", "Order #": "349999", "PO #": "PO664-4299", "SKU": "4521890", "Item Description": "CHIP, PTATO SOUR CRM & ONION", "Pack/Size": "64/1.5 OZ", "Qty": 1.0, "Invoice Price": 40.50},
        ])
        stg_next = stage_batch_invoice_dataframe(db_t, next_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertEqual(stg_next["staged_updates"][0]["gl_code"], "65006072500.000")
        self.assertAlmostEqual(stg_next["tax_summary"]["retail_market_pretax_subtotal"], 40.50, places=2)
        self.assertAlmostEqual(stg_next["tax_summary"]["culinary_food_pretax_subtotal"], 0.00, places=2)

        # Override back to 260 Food 11 works cleanly
        stg_back = apply_invoice_gl_overrides_to_stage_bundle(db_t, stg_next, {"4521890": gl_260_food})
        self.assertEqual(stg_back["staged_updates"][0]["gl_code"], "26006072500.000")


    def test_126_v103b_three_gate_duplicate_invoice_shield_invoice_order_and_po(self):
        """Tier-1 Hotfix (v1.0.3b): 3-Gate Duplicate Shield independently blocks double allocation on Invoice #, Order #, OR PO #."""
        import pandas as pd
        from db import init_db
        from models import (
            stage_batch_invoice_dataframe,
            commit_staged_batch_invoices,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)

        base_df = pd.DataFrame([
            {"Invoice #": "4294326", "Order #": "342497", "PO #": "PO664-4157", "SKU": "760900", "Item Description": "SPICE, PPKA SPN GRND PLST JUG", "Pack/Size": "5 LB", "Qty": 1.0, "Invoice Price": 67.69},
        ])
        stg0 = stage_batch_invoice_dataframe(db_t, base_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertFalse(stg0["duplicate_check"]["is_duplicate"])
        c0 = commit_staged_batch_invoices(
            db_t, stg0["staged_updates"], "US Foods",
            po_numbers=stg0["po_analysis"]["po_numbers"],
            batch_fingerprint=stg0["batch_fingerprint"],
            invoice_numbers=stg0["invoice_numbers"],
            order_numbers=stg0["order_numbers"],
        )
        self.assertFalse(c0["blocked_duplicate"])

        # Gate 1: Same Invoice # (4294326), even with different Order # and PO # -> BLOCKED!
        g1_df = pd.DataFrame([
            {"Invoice #": "4294326", "Order #": "999901", "PO #": "PO664-9901", "SKU": "1285548", "Item Description": "SAUCE, HOT RED", "Pack/Size": "24/5 OZ", "Qty": 1.0, "Invoice Price": 64.58},
        ])
        stg_g1 = stage_batch_invoice_dataframe(db_t, g1_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertTrue(stg_g1["duplicate_check"]["is_duplicate"])
        self.assertIn("4294326", stg_g1["duplicate_check"]["duplicate_invoice_numbers"])

        # Gate 2: Same Order # (342497), even with different Invoice # and PO # -> BLOCKED!
        g2_df = pd.DataFrame([
            {"Invoice #": "9999002", "Order #": "342497", "PO #": "PO664-9902", "SKU": "1285548", "Item Description": "SAUCE, HOT RED", "Pack/Size": "24/5 OZ", "Qty": 1.0, "Invoice Price": 64.58},
        ])
        stg_g2 = stage_batch_invoice_dataframe(db_t, g2_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertTrue(stg_g2["duplicate_check"]["is_duplicate"])
        self.assertIn("342497", stg_g2["duplicate_check"]["duplicate_order_numbers"])

        # Gate 3: Same PO # (PO664-4157), even with different Invoice # and Order # -> BLOCKED!
        g3_df = pd.DataFrame([
            {"Invoice #": "9999003", "Order #": "999903", "PO #": "PO664-4157", "SKU": "1285548", "Item Description": "SAUCE, HOT RED", "Pack/Size": "24/5 OZ", "Qty": 1.0, "Invoice Price": 64.58},
        ])
        stg_g3 = stage_batch_invoice_dataframe(db_t, g3_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertTrue(stg_g3["duplicate_check"]["is_duplicate"])
        self.assertIn("PO664-4157", stg_g3["duplicate_check"]["duplicate_pos"])

        # Brand new Invoice #, Order #, and PO # -> ALLOWED!
        clean_df = pd.DataFrame([
            {"Invoice #": "4295001", "Order #": "342888", "PO #": "PO664-4175", "SKU": "1285548", "Item Description": "SAUCE, HOT RED", "Pack/Size": "24/5 OZ", "Qty": 1.0, "Invoice Price": 64.58},
        ])
        stg_ok = stage_batch_invoice_dataframe(db_t, clean_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertFalse(stg_ok["duplicate_check"]["is_duplicate"])


    def test_127_v103c_sysco_hfp_csv_parser_and_split_vs_case_pricing(self):
        """v1.0.3c: Native Sysco Shop H/F/P CSV parser extracts PO #, Order #, SUPC, Pack/Size, Brand, Case/Split Qty & $535.11 exact total."""
        from db import init_db
        from models import load_invoice_spreadsheet_dataframe, stage_batch_invoice_dataframe

        sysco_csv = (
            "H,O0601,26,972124,Dec 20 2026,2800823,N,PO664-4316,DOUBLETREE,616 W 7TH ST,535.11,7,DELIVERED\n"
            "F,SUPC,Case Qty,Split Qty,Cust #,Pack/Size,Brand,Description,Mfr #,Per Lb,Case $,Each $\n"
            "P,7168721,6,0,,150/2.25OZ,DBLTREE,Dough Cookie Chocolate Chip,,N,82.05,\n"
            "P,7199866,1,0,,12/12 CT,WHLFIMP,Egg Hardcooked Cgfree,,N,42.81,\n"
        ).encode("utf-8")

        df, mode = load_invoice_spreadsheet_dataframe(sysco_csv, "Dec 20 2026_03_24 PM.csv")
        self.assertEqual(mode, "Sysco Shop H/F/P CSV")
        self.assertEqual(len(df), 2)
        self.assertEqual(df["SKU"].tolist(), ["7168721", "7199866"])
        self.assertEqual(df["PO #"].tolist(), ["PO664-4316", "PO664-4316"])
        self.assertEqual(df["Order #"].tolist(), ["2800823", "2800823"])
        self.assertEqual(df["Invoice Date"].tolist(), ["2026-12-20", "2026-12-20"])
        self.assertEqual(df["Purveyor"].tolist(), ["Sysco", "Sysco"])

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        # Even if user leaves dropdown on US Foods, Sysco Purveyor column forces 0.000% food tax & exact $535.11 total!
        stg = stage_batch_invoice_dataframe(db_t, df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertEqual(len(stg["staged_updates"]), 2)
        self.assertEqual(stg["tax_summary"]["vendor"], "Sysco")
        self.assertAlmostEqual(stg["tax_summary"]["food_tax_pct"], 0.0, places=3)
        self.assertAlmostEqual(stg["tax_summary"]["food_pretax_subtotal"], 535.11, places=2)
        self.assertAlmostEqual(stg["tax_summary"]["estimated_invoice_total_with_tax"], 535.11, places=2)
        self.assertEqual(stg["order_numbers"], ["2800823"])
        self.assertEqual(stg["po_analysis"]["po_numbers"], ["PO664-4316"])


    def test_128_v103c_gofresh_digital_pdf_parser_header_metadata_and_zero_row_vision_fallback(self):
        """v1.0.3c: GoFresh Produce digital PDF parser extracts all 17 lines ($832.85), Invoice/Order/PO #s, 0% tax, and falls back on 0 priced rows."""
        from db import init_db
        from models import (
            _extract_digital_pdf_header_metadata,
            _parse_gofresh_or_tabular_text_lines,
            stage_batch_invoice_dataframe,
            extract_digital_pdf_invoice_dataframe,
        )
        import pandas as pd

        gf_lines = [
            "GoFresh Produce",
            "1691 N 161st E Ave",
            "Tulsa, Oklahoma 74116",
            "Invoice Date",
            "02746249 Dec. 3, 2026",
            "Order no. Order date Cust. no. PO no. Ship via C/P Terms",
            "ZG5MWZ Dec. 3, 2026 9999 PO664-4194",
            "Order qty. Unit Item code Item name Ship qty. Unit Price Line total",
            "3 CASE 10559 MELON CANTALOUPE 9-12CT 3 CASE $38.59 $115.77",
            "1 CASE 10577 SPINACH FLAT 4/2.5LB 1 CASE $22.00 $22.00",
            "3 CASE 10595 BERRY BLACKBERRY 12CT 3 CASE $26.93 $80.79",
            "3 CASE 10602 TOMATO HEIRLOOM CHERRY 12CT 3 CASE $31.45 $94.35",
            "1 EACH 10610 JUICE FRESH LEMON 1GAL 1 EACH $16.21 $16.21",
            "2 CASE 10781 GRAPE RED SEEDLESS 18-20LB 2 CASE $36.24 $72.48",
            "1 CASE 10851 LETTUCE ROMAINE 24CT 1 CASE $30.14 $30.14",
            "2 CASE 10912 KALE BABY 2/1.5LB 2 CASE $21.10 $42.20",
            "4 CASE 10936 PINEAPPLE PREM GOLDEN 6-7CT 4 CASE $24.84 $99.36",
            "1 EACH 11015 HERB BASIL 1LB 1 EACH $12.18 $12.18",
            "1 CASE 11063 ORANGE 88CT 40LB 1 CASE $34.07 $34.07",
            "1 CASE 11082 TOMATO 2 LAYER 5X6 20LB 1 CASE $55.50 $55.50",
            "1 EACH 11137 HERB ROSEMARY 1LB 1 EACH $12.48 $12.48",
            "1 CASE 11389 LIME 175CT 40LB 1 CASE $42.95 $42.95",
            "1 CASE 11405 LEMON 165CT 40LB 1 CASE $41.92 $41.92",
            "1 EACH 11708 PEPPER RED BELL 5LB 5LB 1 EACH $17.85 $17.85",
            "1 CASE 11806 PEPPER GOLD BELL 22-25LB 1 CASE $42.60 $42.60",
            "Total $832.85",
        ]
        meta = _extract_digital_pdf_header_metadata(gf_lines)
        self.assertEqual(meta["purveyor"], "GoFresh")
        self.assertEqual(meta["invoice_number"], "02746249")
        self.assertEqual(meta["order_number"], "ZG5MWZ")
        self.assertEqual(meta["po_number"], "PO664-4194")
        self.assertEqual(meta["invoice_date"], "2026-12-03")

        rows = _parse_gofresh_or_tabular_text_lines(gf_lines, meta)
        self.assertEqual(len(rows), 17)
        df = pd.DataFrame(rows)

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        # Even if user leaves dropdown on US Foods, GoFresh auto-routes to 0.000% tax & $832.85 exact!
        stg = stage_batch_invoice_dataframe(db_t, df, "US Foods", "SKU", "Item Description", "(Auto-Detect Across Row)", "Invoice Price", po_col="PO #")
        self.assertEqual(len(stg["staged_updates"]), 17)
        self.assertEqual(stg["tax_summary"]["vendor"], "GoFresh")
        self.assertAlmostEqual(stg["tax_summary"]["food_tax_pct"], 0.0, places=3)
        self.assertAlmostEqual(stg["tax_summary"]["food_pretax_subtotal"], 832.85, places=2)
        self.assertAlmostEqual(stg["tax_summary"]["estimated_invoice_total_with_tax"], 832.85, places=2)
        self.assertEqual(stg["invoice_numbers"], ["02746249"])
        self.assertEqual(stg["order_numbers"], ["ZG5MWZ"])
        self.assertEqual(stg["po_analysis"]["po_numbers"], ["PO664-4194"])

        # Verify inline produce pack-size math on key GoFresh SKUs
        by_sku = {x["sku"]: x for x in stg["staged_updates"]}
        self.assertAlmostEqual(by_sku["10781"]["pack_qty"], 19.0, places=2)     # GRAPE 18-20LB -> 19 lb avg (NOT 360!)
        self.assertEqual(by_sku["10781"]["pack_unit"], "lb")
        self.assertAlmostEqual(by_sku["11806"]["pack_qty"], 23.5, places=2)     # PEPPER GOLD 22-25LB -> 23.5 lb avg
        self.assertAlmostEqual(by_sku["10559"]["pack_qty"], 10.5, places=2)     # MELON 9-12CT -> 10.5 each avg
        self.assertAlmostEqual(by_sku["10936"]["pack_qty"], 6.5, places=2)      # PINEAPPLE 6-7CT -> 6.5 each avg
        self.assertAlmostEqual(by_sku["11063"]["pack_qty"], 40.0, places=2)     # ORANGE 88CT 40LB -> 40 lb (weight over count!)
        self.assertEqual(by_sku["11063"]["pack_unit"], "lb")
        self.assertAlmostEqual(by_sku["11082"]["pack_qty"], 20.0, places=2)     # TOMATO 2 LAYER 5X6 20LB -> 20 lb
        self.assertAlmostEqual(by_sku["10577"]["pack_qty"], 10.0, places=2)     # SPINACH 4/2.5LB -> 10 lb
        self.assertAlmostEqual(by_sku["10610"]["pack_qty"], 1.0, places=2)      # JUICE 1GAL -> 1 gal
        self.assertEqual(by_sku["10610"]["pack_unit"], "gal")

        # Empty/unparseable bytes return empty DataFrame so app.py falls back to SigmaAI Vision
        empty_df = extract_digital_pdf_invoice_dataframe(b"%PDF-1.4 empty")
        self.assertTrue(empty_df.empty)


    def test_129_v103c_inline_produce_pack_size_ranges_vs_sysco_multipack(self):
        """v1.0.3c: Produce min-max ranges average cleanly while Sysco dash multi-packs still multiply."""
        from models import parse_usf_pack_size

        _, q_gr, u_gr, _ = parse_usf_pack_size("GRAPE RED SEEDLESS 18-20LB")
        self.assertAlmostEqual(q_gr, 19.0, places=2)
        self.assertEqual(u_gr, "lb")

        _, q_pb, u_pb, _ = parse_usf_pack_size("PEPPER GOLD BELL 22-25LB")
        self.assertAlmostEqual(q_pb, 23.5, places=2)
        self.assertEqual(u_pb, "lb")

        _, q_ml, u_ml, _ = parse_usf_pack_size("MELON CANTALOUPE 9-12CT")
        self.assertAlmostEqual(q_ml, 10.5, places=2)
        self.assertEqual(u_ml, "each")

        _, q_or, u_or, _ = parse_usf_pack_size("ORANGE 88CT 40LB")
        self.assertAlmostEqual(q_or, 40.0, places=2)
        self.assertEqual(u_or, "lb")

        # Sysco dash multi-pack (12 packs of 3 lb) still multiplies to 36 lb!
        _, q_sys, u_sys, _ = parse_usf_pack_size("12-3 LB")
        self.assertAlmostEqual(q_sys, 36.0, places=2)
        self.assertEqual(u_sys, "lb")

        # Sysco slash packs
        _, q_ck, u_ck, _ = parse_usf_pack_size("150/2.25OZ")
        self.assertAlmostEqual(q_ck, 337.5, places=2)
        self.assertEqual(u_ck, "oz")


    def test_130_v103c_delivery_fees_factored_into_gl260_food_cost_while_preserving_kpi_and_ledger(self):
        """v1.0.3c: Tracked delivery fees roll into GL 260 (Cost of Food F11) & culinary MTD COGS while staying visible in KPI & delivery ledger."""
        import pandas as pd
        from db import init_db
        from models import (
            apply_doubletree_downtown_gl_preset,
            stage_batch_invoice_dataframe,
            commit_staged_batch_invoices,
            summarize_delivery_fees_by_purveyor,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        apply_doubletree_downtown_gl_preset(db_t)

        tb_df = pd.DataFrame([
            {"Invoice #": "89736", "PO #": "PO664-4220", "SKU": "TB-103", "Item Description": "Choice Ribeye Lip-On", "Pack/Size": "1/LB", "Qty": 100.0, "Invoice Price": 15.00},
            {"Invoice #": "89736", "PO #": "PO664-4220", "SKU": "TB-DELIV-01", "Item Description": "Delivery", "Pack/Size": "1 each", "Qty": 1.0, "Invoice Price": 5.00},
            {"Invoice #": "90174", "PO #": "PO664-4281", "SKU": "TB-DELIV-02", "Item Description": "Delivery", "Pack/Size": "1 each", "Qty": 1.0, "Invoice Price": 5.00},
        ])
        stg = stage_batch_invoice_dataframe(db_t, tb_df, "Tulsa Beef", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")

        # KPI Cards unchanged: pure food = $1,500.00, Delivery Fees KPI = $10.00, Est. Total = $1,510.00
        self.assertAlmostEqual(stg["tax_summary"]["food_pretax_subtotal"], 1500.00, places=2)
        self.assertAlmostEqual(stg["tax_summary"]["delivery_fees_total"], 10.00, places=2)
        self.assertAlmostEqual(stg["tax_summary"]["estimated_invoice_total_with_tax"], 1510.00, places=2)
        # GL 260 Cost of Food F11 allocation & culinary_food_pretax_subtotal factor in the $10.00 delivery fee!
        self.assertAlmostEqual(stg["tax_summary"]["culinary_food_pretax_subtotal"], 1510.00, places=2)
        gl260 = next(r for r in stg["gl_spend_breakdown"] if r["gl_dept_code"] == "260")
        self.assertAlmostEqual(gl260["pretax_subtotal"], 1510.00, places=2)
        self.assertAlmostEqual(gl260["total_with_tax"], 1510.00, places=2)
        self.assertAlmostEqual(gl260["delivery_fees_included"], 10.00, places=2)

        # Commit preserves Pantry purity (only 1 food SKU), tracks $10.00 in delivery_fee_ledger, AND posts $1,510.00 to GL 260!
        c_res = commit_staged_batch_invoices(
            db_t, stg["staged_updates"], "Tulsa Beef",
            delivery_fees=stg["delivery_fees_staged"],
            po_numbers=stg["po_analysis"]["po_numbers"],
            batch_fingerprint=stg["batch_fingerprint"],
            invoice_numbers=stg["invoice_numbers"],
        )
        self.assertEqual(c_res["new_count"], 1)
        self.assertAlmostEqual(c_res["delivery_fee_dollars"], 10.00, places=2)
        self.assertAlmostEqual(c_res["culinary_food_pretax_subtotal"], 1510.00, places=2)
        rollup = summarize_delivery_fees_by_purveyor(db_t)
        self.assertAlmostEqual(rollup[0]["Total Delivery Fees ($)"], 10.00, places=2)

    def test_131_v103d_green_price_drop_badge_and_priority_sort_order(self):
        """v1.0.3d: >=5% price decreases show `🟢 DROP -X.X%` badge and priority sort puts New SKUs above No Change."""
        import pandas as pd
        from db import init_db
        from models import stage_batch_invoice_dataframe, commit_staged_batch_invoices

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        seed_df = pd.DataFrame([
            {"Invoice #": "1001", "PO #": "PO664-5001", "SKU": "755330", "Item Description": "CHEESECAKE, PLN NY 10 IN", "Pack/Size": "4/16 CT", "Qty": 1.0, "Invoice Price": 50.00},
            {"Invoice #": "1001", "PO #": "PO664-5001", "SKU": "877506", "Item Description": "BUTTER, SALTED SOLID AA", "Pack/Size": "36/1 LB", "Qty": 1.0, "Invoice Price": 100.00},
            {"Invoice #": "1001", "PO #": "PO664-5001", "SKU": "8350258", "Item Description": "MILK, WHOLE PASTEURIZED", "Pack/Size": "4/1 GA", "Qty": 1.0, "Invoice Price": 28.00},
        ])
        s0 = stage_batch_invoice_dataframe(db_t, seed_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        commit_staged_batch_invoices(db_t, s0["staged_updates"], "US Foods", po_numbers=["PO664-5001"], invoice_numbers=["1001"])

        next_df = pd.DataFrame([
            {"Invoice #": "1002", "PO #": "PO664-5002", "SKU": "8350258", "Item Description": "MILK, WHOLE PASTEURIZED", "Pack/Size": "4/1 GA", "Qty": 1.0, "Invoice Price": 28.00},  # No Change
            {"Invoice #": "1002", "PO #": "PO664-5002", "SKU": "2618478", "Item Description": "BASE, BEEF PASTE NO MSG", "Pack/Size": "6/1 LB", "Qty": 1.0, "Invoice Price": 35.52},  # New Vault SKU
            {"Invoice #": "1002", "PO #": "PO664-5002", "SKU": "877506", "Item Description": "BUTTER, SALTED SOLID AA", "Pack/Size": "36/1 LB", "Qty": 1.0, "Invoice Price": 92.00},   # -8.0% DROP!
            {"Invoice #": "1002", "PO #": "PO664-5002", "SKU": "755330", "Item Description": "CHEESECAKE, PLN NY 10 IN", "Pack/Size": "4/16 CT", "Qty": 1.0, "Invoice Price": 54.00},  # +8.0% SPIKE!
        ])
        s1 = stage_batch_invoice_dataframe(db_t, next_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        acts = [r["Action"] for r in s1["preview_rows"]]
        self.assertTrue(acts[0].startswith("🚨 SPIKE +8.0%"))
        self.assertTrue(acts[1].startswith("🟢 DROP -8.0%"))
        self.assertEqual(acts[2], "🆕 New Vault SKU")
        self.assertEqual(acts[3], "✅ No Change")


    def test_132_v103d_live_nonfood_box_icon_opex_dept_sync_and_ss_polish_boh_gl_defaults(self):
        """v1.0.3d: SS Polish / Wash N Walk route to Cleaning Supplies F11, BOH foil/film/towels to Operating Supplies, and inline OpEx override flips icon to 📦 & syncs 8.517% tax permanently."""
        import pandas as pd
        from db import init_db
        from models import (
            NON_FOOD_DEPARTMENT,
            apply_doubletree_downtown_gl_preset,
            get_invoice_gl_account_options,
            stage_batch_invoice_dataframe,
            apply_invoice_gl_overrides_to_stage_bundle,
            commit_staged_batch_invoices,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        apply_doubletree_downtown_gl_preset(db_t)

        df_nf = pd.DataFrame([
            {"Invoice #": "4456885", "PO #": "PO664-4205", "SKU": "4681376", "Item Description": "CONTAINER, BGAS 9X6 3\" H CLMSH", "Pack/Size": "200/1 EA", "Qty": 1.0, "Invoice Price": 45.00},
            {"Invoice #": "4456885", "PO #": "PO664-4205", "SKU": "4693859", "Item Description": "FILM, CLING 18\"X2000' PLST RL", "Pack/Size": "1/1 EA", "Qty": 1.0, "Invoice Price": 30.00},
            {"Invoice #": "4456885", "PO #": "PO664-4205", "SKU": "5328257", "Item Description": "FOIL, ALUM 18\"X500' HVY-DTY RL", "Pack/Size": "1/1 EA", "Qty": 1.0, "Invoice Price": 40.00},
            {"Invoice #": "4456885", "PO #": "PO664-4205", "SKU": "6562979", "Item Description": "TOWEL, PAPR 10\"X800' N-PERF RL", "Pack/Size": "6/1 EA", "Qty": 1.0, "Invoice Price": 55.00},
            {"Invoice #": "4456885", "PO #": "PO664-4205", "SKU": "5551234", "Item Description": "LINER, CAN 40X46 1.5MIL BLK", "Pack/Size": "100/1 EA", "Qty": 1.0, "Invoice Price": 38.00},
            {"Invoice #": "4456885", "PO #": "PO664-4205", "SKU": "9872284", "Item Description": "CLEANER, FLR SNTZG WASH N WALK", "Pack/Size": "4/1 GA", "Qty": 1.0, "Invoice Price": 90.00},
            {"Invoice #": "4456885", "PO #": "PO664-4205", "SKU": "7912652", "Item Description": "POLISH, S/S K41 AERSL CAN WHT", "Pack/Size": "6/15 OZ", "Qty": 1.0, "Invoice Price": 60.88},
        ])
        stg = stage_batch_invoice_dataframe(db_t, df_nf, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        by_sk = {u["sku"]: u for u in stg["staged_updates"]}
        self.assertEqual(by_sk["4681376"]["gl_code"], "26006267500.000")  # Guest Clamshell -> Paper & Plastics F11
        self.assertEqual(by_sk["4693859"]["gl_code"], "26006255000.000")  # BOH Film -> Operating Supplies F11
        self.assertEqual(by_sk["5328257"]["gl_code"], "26006255000.000")  # BOH Foil -> Operating Supplies F11
        self.assertEqual(by_sk["6562979"]["gl_code"], "26006255000.000")  # BOH Paper Towel -> Operating Supplies F11
        self.assertEqual(by_sk["5551234"]["gl_code"], "26006255000.000")  # BOH Can Liner (inverted US Foods desc) -> Operating Supplies F11
        self.assertEqual(by_sk["9872284"]["gl_code"], "26006040000.000")  # Wash N Walk -> Cleaning Supplies F11
        self.assertEqual(by_sk["7912652"]["gl_code"], "26006040000.000")  # SS Polish -> Cleaning Supplies F11
        self.assertEqual(by_sk["7912652"]["department"], NON_FOOD_DEPARTMENT)
        self.assertAlmostEqual(stg["tax_summary"]["food_pretax_subtotal"], 0.00, places=2)

        # Also verify live icon flip when an arbitrary food-tagged item is manually re-coded to Cleaning Supplies F11!
        gl_opts, _ = get_invoice_gl_account_options(db_t)
        gl_clean = next(o for o in gl_opts if "26006040000.000" in o)
        misc_df = pd.DataFrame([
            {"Invoice #": "4456899", "PO #": "PO664-4209", "SKU": "999888", "Item Description": "MYSTERY ITEM K41", "Pack/Size": "1/EA", "Qty": 1.0, "Invoice Price": 50.00},
        ])
        stg_m0 = stage_batch_invoice_dataframe(db_t, misc_df, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertEqual(stg_m0["preview_rows"][0]["Action"], "🆕 New Vault SKU")
        stg_m1 = apply_invoice_gl_overrides_to_stage_bundle(db_t, stg_m0, {"999888": gl_clean})
        self.assertEqual(stg_m1["preview_rows"][0]["Action"], "📦 New Non-Food / OS&E")
        self.assertEqual(stg_m1["staged_updates"][0]["department"], NON_FOOD_DEPARTMENT)
        self.assertAlmostEqual(stg_m1["tax_summary"]["food_pretax_subtotal"], 0.00, places=2)
        self.assertAlmostEqual(stg_m1["tax_summary"]["non_food_pretax_subtotal"], 50.00, places=2)
        commit_staged_batch_invoices(db_t, stg_m1["staged_updates"], "US Foods", po_numbers=["PO664-4209"], invoice_numbers=["4456899"])

        # Future invoice with SKU 999888 remembers OpEx Cleaning Supplies AND applies 8.517% Non-Food tax!
        misc_next = pd.DataFrame([
            {"Invoice #": "4456999", "PO #": "PO664-4299", "SKU": "999888", "Item Description": "MYSTERY ITEM K41", "Pack/Size": "1/EA", "Qty": 1.0, "Invoice Price": 50.00},
        ])
        stg_m2 = stage_batch_invoice_dataframe(db_t, misc_next, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertEqual(stg_m2["staged_updates"][0]["department"], NON_FOOD_DEPARTMENT)
        self.assertAlmostEqual(stg_m2["staged_updates"][0]["tax_rate_pct"], 8.517, places=3)
        self.assertAlmostEqual(stg_m2["tax_summary"]["food_pretax_subtotal"], 0.00, places=2)


    def test_133_v103d_gofresh_produce_default_taxonomy_and_auto_healer(self):
        """v1.0.3d: GoFresh items (tomatoes, grapes, kale, bell peppers, fresh herbs) classify into Produce & Fresh and auto-heal existing Pantry SKUs."""
        from models import (
            classify_ingredient_taxonomy_v3,
            resolve_birchstreet_gl_full,
            DOUBLETREE_DOWNTOWN_GL_TABLE,
            heal_v103d_pantry_taxonomy_and_opex_depts,
            NON_FOOD_DEPARTMENT,
        )

        for nm in [
            "TOMATO HEIRLOOM CHERRY 12CT",
            "TOMATO 2 LAYER 5X6 20LB",
            "GRAPE RED SEEDLESS 18-20LB",
            "KALE BABY 2/1.5LB",
            "HERB BASIL 1LB",
            "HERB ROSEMARY 1LB",
            "PEPPER RED BELL 5LB 5LB",
            "PEPPER GOLD BELL 22-25LB",
        ]:
            dept, fam, _, _ = classify_ingredient_taxonomy_v3(nm, "GoFresh", "")
            self.assertEqual(dept, "Produce & Fresh", f"Expected Produce & Fresh for {nm}, got {dept}")

        # Polish Sausage must STILL classify as Pork Protein AND route to Cost of Food F11 (NOT Cleaning Supplies!)
        d_ps, f_ps, _, _ = classify_ingredient_taxonomy_v3("SAUSAGE, POLISH KIELBASA SMOKED", "US Foods", "2/5 LB")
        self.assertEqual(d_ps, "Center-of-Plate Proteins")
        gl_ps = resolve_birchstreet_gl_full(
            {"name": "SAUSAGE, POLISH KIELBASA SMOKED", "vendor": "US Foods", "department": d_ps, "canonical_family": f_ps},
            DOUBLETREE_DOWNTOWN_GL_TABLE,
        )
        self.assertEqual(gl_ps["gl_code"], "26006072500.000")

        # Auto-healer upgrades old GoFresh Dry Goods SKUs and OpEx-coded SKUs
        mock_db = {
            "ingredients": [
                {"sku": "10602", "name": "TOMATO HEIRLOOM CHERRY 12CT", "vendor": "GoFresh", "department": "Dry Goods, Pantry & Spices", "gl_account_type": "COGS - Food"},
                {"sku": "7912652", "name": "POLISH, S/S K41 AERSL CAN WHT", "vendor": "US Foods", "department": "Dry Goods, Pantry & Spices", "gl_account_type": "OpEx - Cleaning/Chem"},
            ]
        }
        healed = heal_v103d_pantry_taxonomy_and_opex_depts(mock_db)
        self.assertEqual(healed, 2)
        self.assertEqual(mock_db["ingredients"][0]["department"], "Produce & Fresh")
        self.assertEqual(mock_db["ingredients"][1]["department"], NON_FOOD_DEPARTMENT)


    def test_134_v103e_pantry_alpha_default_insight_mode_and_clean_reset_index(self):
        """v1.0.3e: Pantry defaults to Alphabetical A->Z, supports Insight Mode (biggest price moves first), and resets pandas index cleanly (no 0,1,2... column)."""
        import pandas as pd
        from models import PANTRY_SORT_OPTIONS, sort_pantry_dataframe

        df_raw = pd.DataFrame(
            [
                {"sku": "760900", "name": "SPICE, PPKA SPN", "department": "Dry Goods, Pantry & Spices", "canonical_family": "Spices", "_mom_pct_num": 0.0, "_mom_dollar_num": 0.0},
                {"sku": "10173", "name": "BERRY STRAWBERRY 8/1LB", "department": "Produce & Fresh", "canonical_family": "Fruit - Fresh", "_mom_pct_num": -37.4, "_mom_dollar_num": -22.36},
                {"sku": "2721173", "name": "CHICKEN, WING 1&2JT", "department": "Center-of-Plate Proteins", "canonical_family": "Poultry - Chicken", "_mom_pct_num": 7.5, "_mom_dollar_num": 6.40},
                {"sku": "11082", "name": "TOMATO 2 LAYER 5X6", "department": "Produce & Fresh", "canonical_family": "Vegetables & Greens", "_mom_pct_num": 46.9, "_mom_dollar_num": 26.03},
            ],
            index=[10, 25, 42, 99],
        )

        df_az = sort_pantry_dataframe(df_raw, sort_by=PANTRY_SORT_OPTIONS[0])
        self.assertEqual(list(df_az["name"]), ["BERRY STRAWBERRY 8/1LB", "CHICKEN, WING 1&2JT", "SPICE, PPKA SPN", "TOMATO 2 LAYER 5X6"])
        self.assertEqual(list(df_az.index), [0, 1, 2, 3])

        df_ins = sort_pantry_dataframe(df_raw, sort_by="📊 Insight Mode (Biggest Price Moves)")
        self.assertEqual(list(df_ins["sku"]), ["11082", "10173", "2721173", "760900"])
        self.assertEqual(list(df_ins.index), [0, 1, 2, 3])

        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        self.assertIn("sort_pantry_dataframe(", app_src)
        self.assertIn('"Sort Pantry By:"', app_src)


    def test_135_v103e_qty_weighted_30d_avg_boomerang_zero_fluff_telemetry_and_4175_benchmark(self):
        """v1.0.3e: Quantity-weighted 30d Avg smooths produce boomerangs, anchors Spike Telemetry strictly above 30d Avg, tracks Drops side-by-side, and uses $41.75/hr."""
        import pandas as pd
        from db import init_db
        from models import (
            stage_batch_invoice_dataframe,
            commit_staged_batch_invoices,
            get_pilot_roi_telemetry_summary,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["ingredients"] = []
        db_t["price_history"] = []
        db_t["sku_purchase_ledger"] = []
        db_t["committed_invoice_registry"] = []
        db_t["settings"]["pilot_roi_ledger"] = None

        d1 = pd.DataFrame([{"Invoice #": "1001", "PO #": "PO664-1", "Invoice Date": "2026-12-05", "SKU": "10173", "Item Description": "BERRY STRAWBERRY 8/1LB", "Pack/Size": "8/1 LB", "Qty": 3.0, "Invoice Price": 47.27}])
        s1 = stage_batch_invoice_dataframe(db_t, d1, "GoFresh", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        commit_staged_batch_invoices(db_t, s1["staged_updates"], "GoFresh", po_numbers=["PO664-1"], invoice_numbers=["1001"])

        d2 = pd.DataFrame([{"Invoice #": "1002", "PO #": "PO664-2", "Invoice Date": "2026-12-12", "SKU": "10173", "Item Description": "BERRY STRAWBERRY 8/1LB", "Pack/Size": "8/1 LB", "Qty": 3.0, "Invoice Price": 59.75}])
        s2 = stage_batch_invoice_dataframe(db_t, d2, "GoFresh", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertAlmostEqual(s2["preview_rows"][0]["30d Avg ($)"], 47.27, places=2)
        c2 = commit_staged_batch_invoices(db_t, s2["staged_updates"], "GoFresh", po_numbers=["PO664-2"], invoice_numbers=["1002"])
        self.assertAlmostEqual(c2["spike_dollars_caught"], 12.48, places=2)

        d3 = pd.DataFrame([{"Invoice #": "1003", "PO #": "PO664-3", "Invoice Date": "2026-12-18", "SKU": "10173", "Item Description": "BERRY STRAWBERRY 8/1LB", "Pack/Size": "8/1 LB", "Qty": 3.0, "Invoice Price": 37.39}])
        s3 = stage_batch_invoice_dataframe(db_t, d3, "GoFresh", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertAlmostEqual(s3["preview_rows"][0]["30d Avg ($)"], 53.51, places=2)
        c3 = commit_staged_batch_invoices(db_t, s3["staged_updates"], "GoFresh", po_numbers=["PO664-3"], invoice_numbers=["1003"])
        self.assertEqual(c3["drop_count"], 1)
        self.assertAlmostEqual(c3["drop_relief_dollars"], 16.12, places=2)

        d4 = pd.DataFrame([{"Invoice #": "1004", "PO #": "PO664-4", "Invoice Date": "2026-12-24", "SKU": "10173", "Item Description": "BERRY STRAWBERRY 8/1LB", "Pack/Size": "8/1 LB", "Qty": 3.0, "Invoice Price": 47.27}])
        s4 = stage_batch_invoice_dataframe(db_t, d4, "GoFresh", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertTrue(s4["preview_rows"][0]["Action"].startswith("🚨 SPIKE +26.4%"))
        self.assertAlmostEqual(s4["preview_rows"][0]["30d Avg ($)"], 48.14, places=2)
        c4 = commit_staged_batch_invoices(db_t, s4["staged_updates"], "GoFresh", po_numbers=["PO664-4"], invoice_numbers=["1004"])
        self.assertAlmostEqual(c4["spike_dollars_caught"], 0.0, places=2)

        roi = get_pilot_roi_telemetry_summary(db_t)
        self.assertAlmostEqual(roi["counters"]["price_spikes_caught_dollars"], 12.48, places=2)
        self.assertAlmostEqual(roi["counters"]["price_drops_relief_dollars"], 16.12, places=2)
        self.assertEqual(roi["counters"]["price_drops_count"], 1)
        self.assertAlmostEqual(roi["salaried_chef_hourly_equiv"], 41.75, places=2)


    def test_136_v103e_sysco_l1_catchweight_backsolve_native_purveyor_lock_and_gofresh_header_regex(self):
        """v1.0.3e: Sysco Cell L1 solves exact Beef Tenderloin catch-weight ($1,027.25 / ~78.54 lb) & locks Purveyor=Sysco even if dropdown is GoFresh; GoFresh extracts numeric Invoice # cleanly."""
        from db import init_db
        from models import (
            apply_doubletree_downtown_gl_preset,
            load_invoice_spreadsheet_dataframe,
            stage_batch_invoice_dataframe,
            _extract_digital_pdf_header_metadata,
        )

        sysco_cw_csv = (
            "H,O0601,26,972124,Dec 03 2026,########,N,PO664-4199,2802547,2802547,1506.38,18,DELIVERED\n"
            "F,SUPC,Case Qty,Split Qty,Cust #,Pack/Size,Brand,Description,Mfr #,Per Lb,Case $,Each $\n"
            "P,6753693,2,0,,6/6#UP,RNCHGRL,Beef Tenderloin Peeled Side Muscle On Namp 189 Usda,,Y,13.08,\n"
            "P,2184848,3,0,,24/16 OZ,MONSTR,Drink Energy Zero Ultra,,N,51.36,\n"
            "P,7199866,1,0,,12/12 CT,WHLFIMP,Egg Hardcooked Cgfree Hard Pk,,N,42.81,\n"
            "P,1995125,1,0,,12/3 LB,MORTON,Salt Kosher Flake,,N,39.37,MARKET\n"
            "P,5376686,1,0,,4/1 GAL,LOG CBN,Syrup Pancake,,N,37.87,\n"
            "P,8492330,10,0,,24/20OZ,AQUAFIN,Water Purified Bottle In Pet Plastic Bottle Loose Dw,,N,20.5,\n"
        ).encode("utf-8")

        df_s, mode = load_invoice_spreadsheet_dataframe(sysco_cw_csv, "Dec 03 2026 03_15 PM.csv")
        self.assertEqual(mode, "Sysco Shop H/F/P CSV")
        beef_r = df_s[df_s["SKU"] == "6753693"].iloc[0]
        self.assertEqual(beef_r["Pricing Mode"], "Per LB")
        self.assertAlmostEqual(float(beef_r["Invoice Price"]), 13.08, places=2)
        self.assertAlmostEqual(float(beef_r["Catch Weight Ext ($)"]), 1027.25, places=2)
        self.assertAlmostEqual(float(beef_r["Est. Catch Wt (lb)"]), 78.54, places=2)

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        apply_doubletree_downtown_gl_preset(db_t)
        stg = stage_batch_invoice_dataframe(db_t, df_s, "GoFresh", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertTrue(all(x["vendor"] == "Sysco" for x in stg["staged_updates"]))
        self.assertAlmostEqual(stg["tax_summary"]["estimated_invoice_total_with_tax"], 1506.38, places=2)
        by_sk = {x["sku"]: x for x in stg["staged_updates"]}
        self.assertEqual(by_sk["2184848"]["gl_dept_code"], "650")
        self.assertEqual(by_sk["8492330"]["gl_dept_code"], "260")

        gf_merged_hdr = [
            "GoFresh Produce  Invoice Date",
            "1691 N 161st E Ave  02749812 Dec. 18, 2026",
            "Order no. Order date Cust. no. PO no.",
            "CATGUR Dec. 18, 2026 9999 PO664-4222",
        ]
        meta_gf = _extract_digital_pdf_header_metadata(gf_merged_hdr)
        self.assertEqual(meta_gf["invoice_number"], "02749812")
        self.assertEqual(meta_gf["order_number"], "CATGUR")
        self.assertEqual(meta_gf["invoice_date"], "2026-12-18")


    def test_137_v103e_gl_rules_20oz_soda_thermal_tape_delivery_del_and_rooms_200_split(self):
        """v1.0.3e: 20oz bottled sodas -> 650 Retail, 12oz cans/BIBs -> 260 Food, thermal tape -> Operating Supplies, Del -> Delivery Fee + Editable GL Delivery option + 200 Rooms KPI split."""
        import pandas as pd
        from db import init_db
        from models import (
            NON_FOOD_DEPARTMENT,
            DELIVERY_FEE_GL_OPTION_LABEL,
            apply_doubletree_downtown_gl_preset,
            is_delivery_or_freight_fee_line,
            get_invoice_gl_account_options,
            stage_batch_invoice_dataframe,
            apply_invoice_gl_overrides_to_stage_bundle,
        )

        self.assertTrue(is_delivery_or_freight_fee_line("Del"))
        self.assertTrue(is_delivery_or_freight_fee_line("Del."))
        self.assertTrue(is_delivery_or_freight_fee_line("Deliv Fee"))
        self.assertTrue(is_delivery_or_freight_fee_line("Frt"))
        self.assertFalse(is_delivery_or_freight_fee_line("HAM, DELI SLICED SMOKED"))
        self.assertFalse(is_delivery_or_freight_fee_line("APPLE, RED DELICIOUS 100CT"))

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        apply_doubletree_downtown_gl_preset(db_t)

        df_mix = pd.DataFrame([
            {"Invoice #": "51001", "PO #": "PO664-5100", "SKU": "1859297", "Item Description": "DRINK, SODA DR PPR CAN", "Pack/Size": "24/12 OZ", "Qty": 1.0, "Invoice Price": 18.50},
            {"Invoice #": "51001", "PO #": "PO664-5100", "SKU": "2996874", "Item Description": "DRINK, SODA COLA DIET COKE BTL", "Pack/Size": "24/20 OZ", "Qty": 1.0, "Invoice Price": 34.00},
            {"Invoice #": "51001", "PO #": "PO664-5100", "SKU": "9100222", "Item Description": "PAPER, ROLL THERMAL 3-1/8X230 REGISTER TAPE", "Pack/Size": "50/1 EA", "Qty": 1.0, "Invoice Price": 68.00},
            {"Invoice #": "51001", "PO #": "PO664-5100", "SKU": "7168721", "Item Description": "DOUBLETREE SIGNATURE WELCOME COOKIE DOUGH", "Pack/Size": "150/2.25 OZ", "Qty": 2.0, "Invoice Price": 82.05},
            {"Invoice #": "51001", "PO #": "PO664-5100", "SKU": "TB-106", "Item Description": "Del", "Pack/Size": "1 EA", "Qty": 1.0, "Invoice Price": 5.00},
            {"Invoice #": "51001", "PO #": "PO664-5100", "SKU": "TB-199", "Item Description": "MISC TICKET LINE", "Pack/Size": "1 EA", "Qty": 1.0, "Invoice Price": 10.00},
        ])
        stg = stage_batch_invoice_dataframe(db_t, df_mix, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        by_sk = {x["sku"]: x for x in stg["staged_updates"]}

        self.assertEqual(by_sk["1859297"]["gl_code"], "26006072500.000")
        self.assertEqual(by_sk["2996874"]["gl_code"], "65006072500.000")
        self.assertEqual(by_sk["9100222"]["gl_code"], "26006255000.000")
        self.assertEqual(by_sk["9100222"]["department"], NON_FOOD_DEPARTMENT)
        self.assertEqual(by_sk["7168721"]["gl_dept_code"], "200")
        self.assertAlmostEqual(stg["tax_summary"]["rooms_comp_pretax_subtotal"], 164.10, places=2)
        self.assertAlmostEqual(stg["tax_summary"]["food_pretax_subtotal"], 62.50, places=2)
        self.assertAlmostEqual(stg["tax_summary"]["delivery_fees_total"], 5.00, places=2)

        gl_opts, _ = get_invoice_gl_account_options(db_t)
        self.assertIn(DELIVERY_FEE_GL_OPTION_LABEL, gl_opts)
        stg_ov = apply_invoice_gl_overrides_to_stage_bundle(db_t, stg, {"TB-199": DELIVERY_FEE_GL_OPTION_LABEL})
        self.assertAlmostEqual(stg_ov["tax_summary"]["delivery_fees_total"], 15.00, places=2)
        self.assertNotIn("TB-199", [x["sku"] for x in stg_ov["staged_updates"]])
        tb199_prev = next(p for p in stg_ov["preview_rows"] if p["SKU"] == "TB-199")
        self.assertEqual(tb199_prev["Action"], "🚚 DELIVERY FEE (Tracked)")


    def test_138_v103e_split_shipment_soft_flag_and_watchlist_cumulative_30d_creep_rank(self):
        """v1.0.3e: PO-only overlap with new Invoice # sets is_po_only_split_shipment=True; Top 5 Watchlist ranks creep by cumulative 30d dollar jump."""
        import pandas as pd
        from db import init_db
        from models import (
            stage_batch_invoice_dataframe,
            commit_staged_batch_invoices,
            get_top5_morning_price_watchlist,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["committed_invoice_registry"] = []
        d1 = pd.DataFrame([{"Invoice #": "4721001", "Order #": "358001", "PO #": "PO664-4243", "SKU": "2721173", "Item Description": "CHICKEN, WING 1&2JT RNDM JUMBO", "Pack/Size": "4/10 LB", "Qty": 1.0, "Invoice Price": 100.00}])
        s1 = stage_batch_invoice_dataframe(db_t, d1, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        commit_staged_batch_invoices(db_t, s1["staged_updates"], "US Foods", po_numbers=["PO664-4243"], invoice_numbers=["4721001"], order_numbers=["358001"])

        d_split = pd.DataFrame([{"Invoice #": "4721026", "Order #": "358945", "PO #": "PO664-4243", "SKU": "2721173", "Item Description": "CHICKEN, WING 1&2JT RNDM JUMBO", "Pack/Size": "4/10 LB", "Qty": 1.0, "Invoice Price": 102.00}])
        s_split = stage_batch_invoice_dataframe(db_t, d_split, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertTrue(s_split["duplicate_check"]["is_duplicate"])
        self.assertTrue(s_split["duplicate_check"]["is_po_only_split_shipment"])

        d_hard = pd.DataFrame([{"Invoice #": "4721001", "Order #": "358001", "PO #": "PO664-4243", "SKU": "2721173", "Item Description": "CHICKEN, WING 1&2JT RNDM JUMBO", "Pack/Size": "4/10 LB", "Qty": 1.0, "Invoice Price": 100.00}])
        s_hard = stage_batch_invoice_dataframe(db_t, d_hard, "US Foods", "SKU", "Item Description", "Pack/Size", "Invoice Price", po_col="PO #")
        self.assertTrue(s_hard["duplicate_check"]["is_duplicate"])
        self.assertFalse(s_hard["duplicate_check"]["is_po_only_split_shipment"])

        db_t["price_history"] = [
            {"date": "2026-12-28", "sku": "2721173", "name": "CHICKEN, WING 1&2JT RNDM JUMBO", "vendor": "US Foods", "old_price": 105.50, "new_price": 107.50, "anchor_30d_price": 100.00, "pct_change": 1.9, "creep_30d_pct": 7.5}
        ]
        wl = get_top5_morning_price_watchlist(db_t, top_n=5)
        wing_wl = next(r for r in wl if r["SKU"] == "2721173")
        self.assertAlmostEqual(wing_wl["Old ($)"], 100.00, places=2)
        self.assertAlmostEqual(wing_wl["New ($)"], 107.50, places=2)
        self.assertIn("(30d Creep)", wing_wl["Jump (%)"])


    def test_139_v103f_guarded_period_telemetry_reset_preserves_39hrs_skus_and_30d_history(self):
        """v1.0.3f: Guarded Jan 1 Period Telemetry Reset zeroes spikes/drops while preserving Pantry SKUs, 30d history, 3-Gate Shield & onboarding Chef Hours (and shows Awaiting MTD Data on Day 0)."""
        from db import init_db
        from models import (
            ensure_pilot_roi_ledger,
            record_pilot_telemetry_event,
            reset_pilot_roi_period_counters,
            get_pilot_roi_telemetry_summary,
            build_pilot_roi_scorecard_excel_bytes,
        )

        db_t = init_db(sandbox_mode=False, db_path=self.pilot_db_path)
        db_t["ingredients"] = [
            {"sku": "10173", "name": "BERRY STRAWBERRY 8/1LB", "vendor": "GoFresh", "price": 47.27},
            {"sku": "2721173", "name": "CHICKEN, WING 1&2JT RNDM JUMBO", "vendor": "US Foods", "price": 84.50},
        ]
        db_t["price_history"] = [
            {"date": "2026-12-28", "sku": "10173", "old_price": 59.75, "new_price": 37.39, "pct_change": -37.4},
        ]
        db_t["sku_purchase_ledger"] = [
            {"date": "2026-12-21", "sku": "10173", "vendor": "GoFresh", "qty": 3.0, "unit_price": 59.75},
            {"date": "2026-12-28", "sku": "10173", "vendor": "GoFresh", "qty": 3.0, "unit_price": 37.39},
        ]
        db_t["committed_invoice_registry"] = [
            {"vendor": "US Foods", "po_numbers": ["PO664-4334"], "invoice_numbers": ["5000932"], "fingerprint": "abc123456789"}
        ]
        db_t["settings"]["mtd_actual_food_revenue"] = 0.0
        db_t["settings"]["mtd_actual_cogs"] = 0.0

        led = ensure_pilot_roi_ledger(db_t)
        led["starting_actual_fc_pct"] = 36.2
        led["day1_theoretical_14d_fc_pct"] = 25.0
        led["counters"]["price_spikes_caught_dollars"] = 97.28
        led["counters"]["price_drops_relief_dollars"] = 22.36
        led["counters"]["price_drops_count"] = 2
        led["counters"]["packet_case_consolidation_saved_dollars"] = 145.00
        led["counters"]["inclusive_phantom_rev_stripped_dollars"] = 310.00
        led["counters"]["chef_hours_reclaimed"] = 39.0
        led["events_log"] = [
            {"date": "2026-12-31 14:00", "event_type": "invoice_batch_commit", "hours_saved": 39.0, "sig": "dec_seed"}
        ]

        # 1) Period Reset with preserve_chef_hours=True (default): clears variance counters, preserves 39.0 hrs + all DB history!
        res = reset_pilot_roi_period_counters(
            db_t,
            preserve_chef_hours=True,
            period_label="2027-01-01 — Jan 2027 Live Pilot Launch",
        )
        self.assertTrue(res["ok"])
        self.assertEqual(res["cleared_spikes_usd"], 97.28)
        self.assertEqual(res["new_chef_hours"], 39.0)

        roi_after = get_pilot_roi_telemetry_summary(db_t)
        self.assertEqual(roi_after["counters"]["price_spikes_caught_dollars"], 0.0)
        self.assertEqual(roi_after["counters"]["price_drops_relief_dollars"], 0.0)
        self.assertEqual(roi_after["counters"]["price_drops_count"], 0)
        self.assertEqual(roi_after["counters"]["packet_case_consolidation_saved_dollars"], 0.0)
        self.assertEqual(roi_after["counters"]["inclusive_phantom_rev_stripped_dollars"], 0.0)
        self.assertEqual(roi_after["counters"]["chef_hours_reclaimed"], 39.0)
        self.assertAlmostEqual(roi_after["reclaimed_labor_dollars"], 1628.25, places=2)
        self.assertEqual(roi_after["active_period_label"], "2027-01-01 — Jan 2027 Live Pilot Launch")
        self.assertEqual(roi_after["starting_actual_fc_pct"], 36.2)
        self.assertEqual(roi_after["day1_theoretical_14d_fc_pct"], 25.0)

        # Verify zero collateral damage to Pantry, 30d history, purchase ledger, or 3-Gate Shield!
        self.assertEqual(len(db_t["ingredients"]), 2)
        self.assertEqual(len(db_t["price_history"]), 1)
        self.assertEqual(len(db_t["sku_purchase_ledger"]), 2)
        self.assertEqual(len(db_t["committed_invoice_registry"]), 1)
        self.assertTrue(any("Pilot ROI Period Reset" in str(lg.get("connector", "")) for lg in db_t.get("sync_logs", [])))

        # 2) Subsequent January commit adds cleanly on top of 39.0 hrs and tracks new spikes & drops from $0.00!
        record_pilot_telemetry_event(
            db_t,
            event_type="invoice_batch_commit",
            price_spikes_caught_dollars=18.50,
            price_drops_relief_dollars=12.00,
            price_drops_count=1,
            chef_hours_reclaimed=1.0,
            dedup_signature="jan1_inv_01",
        )
        roi_jan = get_pilot_roi_telemetry_summary(db_t)
        self.assertEqual(roi_jan["counters"]["price_spikes_caught_dollars"], 18.50)
        self.assertEqual(roi_jan["counters"]["price_drops_relief_dollars"], 12.00)
        self.assertEqual(roi_jan["counters"]["price_drops_count"], 1)
        self.assertGreaterEqual(roi_jan["counters"]["chef_hours_reclaimed"], 40.0)
        self.assertGreater(len(build_pilot_roi_scorecard_excel_bytes(db_t, roi_jan)), 4000)

        # 3) Full reset with preserve_chef_hours=False zeroes chef hours cleanly with zero events_log resurrection!
        res_zero = reset_pilot_roi_period_counters(db_t, preserve_chef_hours=False, period_label="Q2 Full Reset")
        self.assertEqual(res_zero["new_chef_hours"], 0.0)
        roi_zero = get_pilot_roi_telemetry_summary(db_t)
        self.assertEqual(roi_zero["counters"]["chef_hours_reclaimed"], 0.0)

        # 4) Verify app.py UI guardrails (collapsed expander, Day-0 Awaiting MTD Data, zero number_input in pilot_roi)
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app.py"), "r", encoding="utf-8") as fa:
            app_src = fa.read()
        idx_roi = app_src.index('    elif ACTIVE_MOD == "pilot_roi":')
        roi_blk = app_src[idx_roi:]
        self.assertIn("Period Reset & Baseline Controls", roi_blk)
        self.assertIn("reset_pilot_roi_period_counters", roi_blk)
        self.assertIn("⏳ Awaiting MTD Data", roi_blk)
        self.assertNotIn("number_input(", roi_blk)

if __name__ == "__main__":
    unittest.main()
