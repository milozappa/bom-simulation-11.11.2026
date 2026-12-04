"""
BOM & Logistics Simulation - Database Setup Script
This script reads the Excel file and creates a SQLite database with all necessary tables.

NEW STRUCTURE:
- Production_lines (Main Building): New structure with Stator Wickeln, Buchsenzelle, WT, RoVoMo, FI-D, FI-E, FI-G, Matrix214, Packaging
- JTEKT_Production_lines: JTEKT Building production lines
- JTEKT_Production_data: JTEKT production data (may be empty)
- BOM&Inbound: Added Production_line_RM column for logistics optimization
"""

import pandas as pd
import sqlite3
import os
import sys
import re

# ============================================================
# COLUMN MAPPINGS
# ============================================================

# BOM&Inbound COLUMN MAPPING (0-indexed) - UPDATED with Production_line_RM
BOM_COLUMNS = {
    0: "Group_ABC",
    1: "Buy_or_make",
    2: "BOM_Level",
    3: "Position",
    4: "Part_nr",
    5: "Part_name",
    6: "Parts_per_product",
    7: "Measure_unit",
    8: "Take_rate",
    9: "Parts_per_day_total",
    10: "supplier_name",
    11: "City_Code",
    12: "City",
    13: "Country",
    14: "Distance_km",
    15: "name_of_packaging",
    16: "Packaging_Description",
    17: "Length_mm",
    18: "Width_mm",
    19: "Height_mm",
    20: "Content_per_box",
    21: "Tare_weight_kg",
    22: "weight_per_part_kg",
    23: "weight_brutto_per_box_kg",
    24: "Name_of_packaging_LU",
    25: "Type_Of_Packaging_OW_or_RT_or_Special_Box",
    26: "Length_mm_LU",
    27: "Width_mm_LU",
    28: "Height_mm_LU",
    29: "height_collapsed_mm",
    30: "number_of_boxes_per_LU",
    31: "number_of_parts_per_LU",
    32: "Tare_weight_kg_per_LU",
    33: "Tare_weight_total_kg",
    34: "weight_brutto_per_load_unit_kg",
    35: "Safety_Stock_Inbound_in_days",
    36: "load_units_per_day",
    37: "weight_brutto_per_day",
    38: "tare_weight_empty_per_day",
    39: "Vol_per_HU_full",
    40: "Vol_per_HU_empty",
    41: "Vol_per_Day",
    42: "Vol_per_Product",
    43: "weight_per_Car",
    44: "delivery_frequence_all_x_days",
    45: "delivery_frequency_per_week",
    46: "Safety_Stock_Outbound_days",
    47: "Load_units_per_delivery",
    48: "Vol_per_delivery",
    49: "brutto_weight_per_delivery",
    50: "tare_weight_per_delivery_empty_boxes",
    51: "Mode_of_Transport",
    52: "Country",
    53: "Continent",
    54: "Distance",
    55: "Safety_Stock_Inbound",
    56: "Parts_per_Day",
    57: "HU_per_Day",
    58: "HU_on_Safety_Stock",
    59: "HU_on_Safety_Stock_on_Hand_Calc",
    60: "Delivery_lot",
    61: "Delivery_lot_on_Hand_Calc",
    62: "HU_on_Hand",
    63: "HU_on_Hand_Calc",
    64: "Transit_time",
    65: "Days_on_Hand_Calc",
    66: "m2_per_HU",
    67: "WH_strategy",
    68: "m2_net",
    69: "stacking_factor",
    70: "Customer",
    71: "Customer_Location",
    72: "Customer_delivery_frequency",
    73: "Safety_Stock_Outbound",
    74: "Recommendations_Comments",
    75: "Drawing_received_Y_or_N",
    76: "Data_Sheet_Y_or_N",
    77: "Production_line_RM",  # Which production line uses this raw material
    78: "Intermediate_bin_location",  # Internal logistics staging point
    79: "Intermediate_bin_location_time",  # Dwell time in hours
}

# OUTBOUND COLUMN MAPPING
OUTBOUND_COLUMNS = {
    0: "Product_Group",
    1: "Part_nr",
    2: "Part_name",
    3: "Customer",
    4: "Customer_Location",
    5: "Name_of_packaging_Handling_Unit",
    6: "Type_Of_Packaging_OW_or_RT_or_Special_Box",
    7: "Length_mm_HU_road",
    8: "Width_mm_HU_road",
    9: "Height_mm_HU_road",
    10: "Length_mm_HU_air",
    11: "Width_mm_HU_air",
    12: "Height_mm_HU_air",
    13: "Length_mm_HU_freight",
    14: "Width_mm_HU_freight",
    15: "Height_mm_HU_freight",
    16: "Length_mm_HU_train",
    17: "Width_mm_HU_train",
    18: "Height_mm_HU_train",
    19: "height_collapsed_mm",
    20: "Parts_per_Handling_Unit_road",
    21: "Parts_per_Handling_Unit_air",
    22: "Parts_per_Handling_Unit_freight",
    23: "Parts_per_Handling_Unit_train",
    24: "Weigh_kg_per_product",
    25: "Tare_weight_total_kg",
    26: "weight_brutto_per_load_unit_kg",
    27: "Stacking_factor",
    28: "Safety_Stock_Outbound_days",
    29: "Customer_delivery_frequency_days",
    30: "Incoterm",
    31: "Avg_weekly_demand_pcs",
    32: "Type_of_truck_delivery",
    33: "Replenishment_lead_time_days",
    34: "Utilization_percent",
}

# PRODUCTION DATA COLUMN MAPPING
PRODUCTION_COLUMNS = {
    0: "Product_group",
    1: "Product_Partnr",
    2: "Brand",
    3: "Part_nr",
    4: "Product_Name",
    5: "Station_name",
    6: "parallel_prod_lines_tact_time_min_WT",
    7: "tact_time_min_WT",
    8: "parallel_prod_lines_tact_time_min_VoMo",
    9: "tact_time_min_VoMo",
    10: "parallel_prod_line_FI_D",
    11: "tact_time_min_FI_D",
    12: "Rzeit_min",
    13: "nr_shift",
    14: "Aver_parts_AW",
}

# ============================================================
# NEW PRODUCTION LINES COLUMN MAPPING (Main Building)
# ============================================================
PRODUCTION_LINES_COLUMNS = {
    0: "Product_group",
    1: "Product_Partnr",
    2: "Line_Type_Stator_wickeln",
    3: "Line_ID",
    4: "Stator_wickeln_min",
    5: "Parallel_Lines_Stator_wickeln",
    6: "Stator_wickeln_WT_capa_hour",
    7: "Line_Type_Buchsenzelle",
    8: "Buchsenzelle_min",
    9: "Buchsenzelle_1_0_1_8_WT_capa_hour",
    10: "Steuereinheitmontage_4kW_8kW_min",
    11: "Steuereinheitmontage_4kW_8kW_capa_hour",
    12: "Schutzgitterfertigung_min",
    13: "Schutzgitterfertigung_capa_hour",
    14: "WT_min",
    15: "Parallel_Lines_WT",
    16: "WT_capa_hour",
    17: "RoVoMo_min",
    18: "Parallel_Lines_RoVoMo",
    19: "RotVoMo_capa_hour",
    20: "FI_D_min",
    21: "Parallel_Lines_FI_D",
    22: "FI_D_capa_hour",
    23: "FI_E_min",
    24: "Parallel_Lines_FI_E",
    25: "FI_E_capa_hour",
    26: "FI_G_min",
    27: "Parallel_Lines_FI_G",
    28: "FI_G_capa_hour",
    29: "Veregelung_min",
    30: "Veregelung_capa_hour",
    31: "Matrix214_min",
    32: "Matrix214_capa_hour",
    33: "Packing_time_min",
    34: "Parallel_Lines_packaging",
    35: "Packaging_capa_hour",
    36: "Change_tool_min",
}

# ============================================================
# JTEKT PRODUCTION LINES COLUMN MAPPING
# ============================================================
JTEKT_PRODUCTION_LINES_COLUMNS = {
    0: "Part_nr_JTEKT",
    1: "Type_JTEKT",
    2: "injection_min",
    3: "injection_capa",
    4: "Schutzgitter_schweissen_min",
    5: "Schutzgitter_schweissen_capa",
    6: "Ringsatzanlage_min",
    7: "Ringsatzanlage_capa",
    8: "Strebenbiegeanlage_Line",
    9: "Strebenbiegeanlage1_min",
    10: "Strebenbiegeanlage1_capa",
    11: "Strebenbiegeanlage2_min",
    12: "Strebenbiegeanlage2_capa",
    13: "Strebenbiegeanlage3_min",
    14: "Strebenbiegeanlage3_capa",
    15: "Strebenbiegeanlage4_min",
    16: "Strebenbiegeanlage4_capa",
    17: "Rotor_schweissen_min",
    18: "Rotor_schweissen_capa",
    19: "Rotor_Drehen1_min",
    20: "Rotor_Drehen1_capa",
    21: "Rotor_Drehen2_min",
    22: "Rotor_Drehen2_capa",
    23: "Rotor_Drehen3_min",
    24: "Rotor_Drehen3_capa",
    25: "Rotor_Drehen4_min",
    26: "Rotor_Drehen4_capa",
    27: "KTL_Lackieren_min",
    28: "KTL_Lackieren_capa",
    29: "Metall_Wandringfertigung1_min",
    30: "Metall_Wandringfertigung1_capa",
    31: "Metall_Wandringfertigung2_min",
    32: "Metall_Wandringfertigung2_capa",
    33: "Metall_Wandringfertigung3_min",
    34: "Metall_Wandringfertigung3_capa",
}

# ============================================================
# JTEKT PRODUCTION DATA COLUMN MAPPING
# ============================================================
JTEKT_PRODUCTION_DATA_COLUMNS = {
    0: "Type_JTEKT",
    1: "Part_nr_JTEKT",
    2: "Product_Name_JTEKT",
    3: "Aver_parts_AW_JTEKT",
}

# OTHER LOGISTICS DATA COLUMN MAPPING
OTHER_LOGISTICS_COLUMNS = {
    0: "Rack_cat",
    1: "Stander_high_mm",
    2: "tray_mm",
    3: "depth_mm",
    4: "levels",
    5: "compartment_heights_mm",
    6: "pallets_per_compartment",
    7: "distance_rack_left_mm",
    8: "distance_rack_right_mm",
    9: "walking_area_mm",
}

# ============================================================
# HELPER FUNCTIONS
# ============================================================


def safe_float_convert(val):
    """Safely convert a value to float, handling various formats."""
    if pd.isna(val) or val == "" or val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        val = val.replace(",", "").replace(" ", "").strip()
        if val == "" or val == "-":
            return None
        try:
            return float(val)
        except:
            return None
    return None


def clean_column_name(col):
    """Clean column name for SQLite."""
    if isinstance(col, str):
        col = re.sub(r"[^a-zA-Z0-9_]", "_", col)
        col = re.sub(r"_+", "_", col)
        col = col.strip("_")
        return col
    return str(col)


def find_header_row(df, search_terms):
    """Find the header row containing any of the search terms."""
    for idx, row in df.iterrows():
        row_str = " ".join([str(v) for v in row.values if pd.notna(v)])
        for term in search_terms:
            if term in row_str:
                return idx
    return None


def normalize_column_name(col):
    """Normalize a column name for fuzzy matching."""
    if pd.isna(col):
        return ""
    col = str(col).strip().lower()
    col = col.replace(" ", "").replace("_", "").replace("-", "").replace(".", "")
    col = (
        col.replace("ä", "ae").replace("ö", "oe").replace("ü", "ue").replace("ß", "ss")
    )
    return col


# ============================================================
# PROCESS METADATA
# ============================================================


def process_metadata(df, production_df=None):
    """Process Metadata sheet - extract key-value pairs and calculate derived values."""
    metadata_dict = {}

    print("[METADATA] Processing metadata sheet...")
    print(f"[METADATA] DataFrame shape: {df.shape}")

    # Method 1: Scan all rows for key-value pairs
    for idx, row in df.iterrows():
        if len(row) >= 2:
            key = str(row.iloc[0]).strip()
            if key and key != "nan" and key != "" and not key.startswith("_"):
                value = str(row.iloc[1]).strip()
                if value and value != "nan" and value != "":
                    try:
                        if "." in value:
                            float_val = float(value)
                            if float_val.is_integer():
                                value = str(int(float_val))
                            else:
                                value = str(float_val)
                    except:
                        pass
                    metadata_dict[key] = value

    # Method 2: Look specifically for "Project Name"
    if "Project Name" not in metadata_dict:
        for idx, row in df.iterrows():
            row_str = " ".join(str(v) for v in row.values)
            if (
                "Project Name" in row_str
                or "Project_Name" in row_str
                or "Project" in row_str
            ):
                for col_idx in range(len(row)):
                    cell_value = str(row.iloc[col_idx]).strip()
                    if "Project" in cell_value and "Name" in cell_value:
                        if col_idx + 1 < len(row):
                            val = str(row.iloc[col_idx + 1]).strip()
                            if val and val != "nan" and val != "":
                                metadata_dict["Project Name"] = val
                                break
                if "Project Name" in metadata_dict:
                    break

    # Method 3: Pattern match for project name
    if "Project Name" not in metadata_dict:
        for idx in range(min(5, len(df))):
            row = df.iloc[idx]
            for col_idx in range(len(row)):
                cell_value = str(row.iloc[col_idx]).strip()
                if cell_value and cell_value != "nan":
                    if (
                        "IFAO" in cell_value
                        or "ebm" in cell_value.lower()
                        or "papst" in cell_value.lower()
                        or "Telford" in cell_value
                    ):
                        metadata_dict["Project Name"] = cell_value
                        break
            if "Project Name" in metadata_dict:
                break

    if "Project Name" not in metadata_dict:
        metadata_dict["Project Name"] = "IFAO ebm papst Telford"

    # Calculate derived values from production data
    if production_df is not None and not production_df.empty:
        if "Aver_parts_AW" in production_df.columns:
            prod_week_avg = pd.to_numeric(
                production_df["Aver_parts_AW"], errors="coerce"
            ).sum()
            if prod_week_avg > 0:
                metadata_dict["Prod_week_avg"] = str(prod_week_avg)

        working_weeks = float(metadata_dict.get("Working weeks", 48))
        if "Prod_week_avg" in metadata_dict:
            prod_week_avg_val = float(metadata_dict["Prod_week_avg"])
            product_total = prod_week_avg_val * working_weeks
            metadata_dict["Product_total"] = str(product_total)
            metadata_dict["Total_per_week"] = metadata_dict["Prod_week_avg"]

    if metadata_dict:
        result_df = pd.DataFrame(
            [{"Key": k, "Value": v} for k, v in metadata_dict.items()]
        )
        print(f"[METADATA] Extracted {len(result_df)} entries")
        return result_df

    return pd.DataFrame()


# ============================================================
# PROCESS BOM&INBOUND
# ============================================================


def process_bom_inbound(df, sheet_name):
    """Process BOM&Inbound sheet with Production_line_RM column."""
    if df.empty:
        return pd.DataFrame()

    # Find the actual data start (skip header rows)
    header_row_idx = None
    for idx, row in df.iterrows():
        row_str = " ".join(str(v) for v in row.values)
        if "Part_nr" in row_str or "Teile_nummer" in row_str:
            header_row_idx = idx
            break

    if header_row_idx is None:
        return pd.DataFrame()

    # Get headers and data
    headers = df.iloc[header_row_idx].values.tolist()
    data_df = df.iloc[header_row_idx + 1 :].copy()

    # Clean headers
    clean_headers = []
    for h in headers:
        if pd.isna(h) or str(h).strip() == "":
            clean_headers.append(f"col_{len(clean_headers)}")
        else:
            clean_headers.append(str(h).strip())

    data_df.columns = clean_headers

    print(f"[BOM] Headers found: {clean_headers}")

    # Define column mappings - INCLUDING Production_line_RM
    column_mapping = {
        "Group_ABC": ["Group_ABC", "Gruppe_ABC", "ABC", "ABC_Class"],
        "Position": ["Position", "Pos"],
        "Buy_or_make": ["Buy_or_make", "Buy/Make", "Make/Buy"],
        "BOM_Level": ["BOM_Level", "BOM Level", "Level"],
        "Part_nr": ["Part_nr", "Teile_nummer", "Part Number", "Part No"],
        "Part_name": ["Part_name", "Bezeichnung Teil", "Part Name", "Description"],
        "Parts_per_product": [
            "Parts_per_product",
            "Parts_per_product",
            "Anzahl Teile pro FT",
            "Qty",
            "Quantity",
        ],
        "Measure_unit": ["Measure_unit", "Unit"],
        "Take_rate": ["Take_rate", "Verbau-rate", "Usage"],
        "Parts_per_day_total": [
            "Parts_per_day_total",
            "Anzahl Teile pro AT",
            "Parts/Day",
        ],
        "supplier_name": ["supplier_name", "Name (Unternehmen)", "Supplier", "Vendor"],
        "City_Code": ["City_Code", "PLZ"],
        "City": ["City", "Stadt"],
        "Country": ["Country", "Land"],
        "Distance_km": ["Distance_km", "Entfernung", "Distance"],
        "name_of_packaging": ["name_of_packaging", "Bezeichnung", "Packaging Name"],
        "Packaging_Description": ["Packaging_Description", "Verpackung Beschreibung"],
        "Length_mm": ["Length_ mm", "Length_mm", "L1"],
        "Width_mm": ["Width_mm", "B1"],
        "Height_mm": ["Height_mm", "H1"],
        "Content_per_box": ["Content_per_box", "Inhalt"],
        "Tare_weight_kg": ["Tare_weight_kg", "Tara 1"],
        "weight_per_part_kg": ["weight_per_part_kg", "Teilegewicht"],
        "weight_brutto_per_box_kg": [
            "weight brutto per box kg",
            "Brutto-gewicht pro Beh.",
        ],
        "Name_of_packaging_LU": ["Name_of_packaging LU", "Name Verpackung"],
        "Type_Of_Packaging_OW_or_RT_or_Special_Box": [
            "Type_Of_Packaging_OW_or_RT_or_Special_Box",
            "Art Verpackung MW/EW",
        ],
        "Length_mm_LU": ["Length_mm_LU", "L2"],
        "Width_mm_LU": ["Width_mm_LU", "B2"],
        "Height_mm_LU": ["Height_mm_LU", "H2"],
        "height_collapsed_mm": ["height_collapsed_mm", "Höhe verdichtet"],
        "number_of_boxes_per_LU": ["number_of_boxes_per_LU", "Anzahl Behälter pro LE"],
        "number_of_parts_per_LU": ["number_of_parts_per_LU", "Anzahl Teile pro LE"],
        "Tare_weight_kg_per_LU": ["Tare_weight_kg_per_LU", "Tara 2"],
        "Tare_weight_total_kg": ["Tare weight total kg", "Tara Gesamt"],
        "weight_brutto_per_load_unit_kg": [
            "weight brutto_per_load_unit_kg",
            "Brutto-gewicht pro LE",
        ],
        "Safety_Stock_Inbound_in_days": [
            "Safety_Stock_Inbound_in_days",
            "Safety Stock",
        ],
        "load_units_per_day": ["load_units_per_day", "Menge LE pro Tag"],
        "weight_brutto_per_day": ["weight_brutto_per_day", "Brutto-Gewicht pro Tag"],
        "tare_weight_empty_per_day": [
            "tare_weight_empty_per_day",
            "Leergew. Tara pro Tag",
        ],
        "Vol_per_HU_full": ["Vol_per_HU_[full]", "Vol./HU [full]"],
        "Vol_per_HU_empty": ["Vol_per_HU_[empty]", "Vol./HU [empty]"],
        "Vol_per_Day": ["Vol_per_Day", "Vol./Day"],
        "Vol_per_Product": ["Vol_per_Product", "Vol./Car"],
        "weight_per_Car": ["weight_per_Car", "weight/Car"],
        "delivery_frequence_all_x_days": [
            "delivery_frequence_ [all_x_days]",
            "Liefer-frequenz [alle x Tage]",
        ],
        "delivery_frequency_per_week": [
            "delivery_frequency_per_week",
            "delivery frequency per week",
        ],
        "Load_units_per_delivery": ["Load_units_per_delivery", "LE pro Lieferung"],
        "Vol_per_delivery": ["Vol_per_delivery", "Vol/Delivery"],
        "brutto_weight_per_delivery": [
            "brutto_weight_per_delivery",
            "Brutto_Gewicht_pro_delivery Lieferung",
        ],
        "tare_weight_per_delivery_empty_boxes": [
            "tare_weight_per_delivery_empty_boxes",
            "Tara pro Lieferung Leergut",
        ],
        "Mode_of_Transport": ["Mode_of_Transport", "Mode of Transport"],
        "Continent": ["Continent"],
        "Distance": ["Distance"],
        "Safety_Stock_Inbound": ["Safety_Stock_Inbound", "Safety Stock"],
        "Parts_per_Day": ["Parts_per_Day", "Parts/Day"],
        "HU_per_Day": ["HU_per_Day", "HU/Day"],
        "HU_on_Safety_Stock": ["HU_on_Safety_Stock", "HU on Safety Stock"],
        "HU_on_Safety_Stock_on_Hand_Calc": [
            "HU_on_Safety_Stock_on_Hand_Calc",
            "HU on Safety Stock on Hand Calc",
        ],
        "Delivery_lot": ["Delivery_lot", "Delivery lot"],
        "Delivery_lot_on_Hand_Calc": [
            "Delivery_lot_on_Hand_Calc",
            "Delivery lot on Hand Calc",
        ],
        "HU_on_Hand": ["HU_on_Hand", "HU on Hand"],
        "HU_on_Hand_Calc": ["HU_on_Hand_Calc", "HU on Hand Calc"],
        "Transit_time": ["Transit_time", "Transittime"],
        "Days_on_Hand_Calc": ["Days_on_Hand_Calc", "Days on Hand Calc"],
        "m2_per_HU": ["m²_per_HU", "m²/HU"],
        "WH_strategy": ["WH_strategy"],
        "m2_net": ["m²_net", "m² net"],
        "stacking_factor": ["stacking_factor", "stacking factor"],
        "Customer": ["Customer"],
        "Customer_Location": ["Customer_ Location"],
        "Customer_delivery_frequency": ["Customer_delivery_frequency"],
        "Safety_Stock_Outbound": ["Safety_Stock _Outbound"],
        "Recommendations_Comments": ["Recommendations_Comments"],
        "Drawing_received_Y_or_N": ["Drawing_receiced_Y_or_N", "Zeichnung"],
        "Data_Sheet_Y_or_N": ["Data_Sheet_Y_or_N", "Datenblatt"],
        # NEW COLUMNS
        "Production_line_RM": [
            "Production_line_RM",
            "Production_line",
            "Production Line RM",
            "Production_line_RM_",
        ],
        "Intermediate_bin_location": [
            "Intermediate_bin_location",
            "Intermediate_bin",
            "Intermediate location",
            "Bin_location",
            "Intermediate_bin_loc",
        ],
        "Intermediate_bin_location_time": [
            "Intermediate_bin_location_time",
            "Intermediate_bin_time",
            "Bin_time",
            "Intermediate_location_time",
            "Intermediate_bin_location_hours",   # legacy alias, in case Excel
                                                # reverts to the old name
        ],
        "Station": [
            "Station",
            "Station_name",
            "Production Station",
            "Produktionsstation",
        ],
        "TT_repacking": [
            "TT_repacking",
            "TT Repacking",
            "TT_repacking ",
            "TT-repacking",
        ],
        "Production_group": [
            "Production_group",
            "Product_group",
            "Production Group",
            "Product Group",
        ],
    }

    result_df = pd.DataFrame()

    def _norm(s):
        return (
            str(s).strip().lower()
            .replace(" ", "")
            .replace("_", "")
            .replace("-", "")
        )

    for target_col, source_names in column_mapping.items():
        found = False
        # First pass: exact match (normalised)
        for source_name in source_names:
            for col in data_df.columns:
                if _norm(col) == _norm(source_name):
                    try:
                        col_data = data_df[col]
                        if isinstance(col_data, pd.DataFrame):
                            col_data = col_data.iloc[:, 0]
                        result_df[target_col] = col_data
                        found = True
                    except Exception:
                        pass
                    break
            if found:
                break

        # Second pass: any candidate from source_names matches any col
        if not found:
            for source_name in source_names:
                for col in data_df.columns:
                    if (
                        _norm(source_name) in _norm(col)
                        or _norm(col) in _norm(source_name)
                    ):
                        try:
                            col_data = data_df[col]
                            if isinstance(col_data, pd.DataFrame):
                                col_data = col_data.iloc[:, 0]
                            result_df[target_col] = col_data
                            found = True
                        except Exception:
                            pass
                        break
                if found:
                    break

        if not found:
            print(
                f"[OTHER_LOGISTICS] WARNING: no source column found "
                f"for target '{target_col}' "
                f"(candidates: {source_names})"
            )
            result_df[target_col] = None

            if not found:
                print(f"[BOM] WARNING: Could not find column for '{target_col}'")

    # Special handling for Parts_per_product
    if "Parts_per_product" not in result_df.columns:
        for col in data_df.columns:
            if (
                "Parts_per_product" in col
                or "Parts_per_product" in col
                or "Anzahl Teile pro FT" in col
            ):
                try:
                    result_df["Parts_per_product"] = data_df[col]
                    break
                except:
                    pass

    # Clean up the data
    if "Part_nr" in result_df.columns:
        result_df = result_df[result_df["Part_nr"].notna()]
        result_df = result_df[result_df["Part_nr"].astype(str).str.strip() != ""]
        result_df = result_df[
            ~result_df["Part_nr"]
            .astype(str)
            .str.contains(
                "Part_nr|Teile_nummer|Position|Bezeichnung", case=False, na=False
            )
        ]

    # Convert Parts_per_product to numeric
    if "Parts_per_product" in result_df.columns:
        result_df["Parts_per_product"] = pd.to_numeric(
            result_df["Parts_per_product"], errors="coerce"
        )
        result_df["Parts_per_product"] = result_df["Parts_per_product"].fillna(1)

    # ------------------------------------------------------------------
    # FIX: propagate the FG (Finish Good) Part_nr to every child row.
    # The source sheet only reliably labels the FG on header rows
    # (BOM_Level == 0). Without this, all child rows have an empty
    # Group_ABC, which destroys the ability to dedupe per-FG downstream.
    # ------------------------------------------------------------------
    if "BOM_Level" in result_df.columns and "Part_nr" in result_df.columns:
        # Coerce BOM_Level to numeric so the mask works on ints and floats
        result_df["BOM_Level"] = pd.to_numeric(result_df["BOM_Level"], errors="coerce")

        # Header rows carry the FG Part_nr in Part_nr. Carry it down to
        # every child row via ffill.
        result_df["FG_Part_nr"] = (
            result_df["Part_nr"].where(result_df["BOM_Level"] == 0).ffill()
        )

        # Overwrite Group_ABC with the resolved FG for both header rows
        # (where it should equal Part_nr) and child rows.
        result_df["Group_ABC"] = result_df["FG_Part_nr"]

        # Sanity report
        n_null = result_df["Group_ABC"].isna().sum()
        print(
            f"[BOM] FG propagation: {len(result_df) - n_null} rows have FG, {n_null} unresolved"
        )

    print(f"[BOM] Final columns: {list(result_df.columns)}")
    print(f"[BOM] Loaded {len(result_df)} rows")

    # NOTE: No dedup here. Component rows must be deduped *per FG*,
    # which requires FG context that only the walker has (in
    # explode_bom_demand). Deduping here without FG context would
    # incorrectly collapse legitimate cross-FG usages of the same
    # (Part_nr, Position, Parts_per_product) tuple.

    return result_df

    available_key = [c for c in dedup_key if c in result_df.columns]

    if available_key:
        before = len(result_df)
        result_df = result_df.drop_duplicates(
            subset=available_key, keep="first"
        ).reset_index(drop=True)
        after = len(result_df)
        print(
            f"[BOM] Dedup on {available_key}: {before} -> {after} "
            f"(removed {before - after} duplicate rows)"
        )
    return result_df


# ============================================================
# PROCESS OUTBOUND
# ============================================================


def process_outbound(df, sheet_name):
    """Process Outbound sheet."""
    if df.empty:
        return pd.DataFrame()

    header_row_idx = None
    for idx, row in df.iterrows():
        row_str = " ".join(str(v) for v in row.values)
        if "Product_Group" in row_str or "Part_nr" in row_str:
            header_row_idx = idx
            break

    if header_row_idx is None:
        return pd.DataFrame()

    headers = df.iloc[header_row_idx].values.tolist()
    data_df = df.iloc[header_row_idx + 1 :].copy()

    clean_headers = []
    for h in headers:
        if pd.isna(h) or str(h).strip() == "":
            clean_headers.append(f"col_{len(clean_headers)}")
        else:
            clean_headers.append(str(h).strip())

    data_df.columns = clean_headers

    column_mapping = {
        "Product_Group": ["Product_Group", "Product_group", "Product Group"],
        "Part_nr": ["Part_nr", "Part Number", "Part No"],
        "Part_name": ["Part_name", "Part Name", "Description"],
        "Customer": ["Customer", "Customers"],
        "Customer_Location": [
            "Customer_Location",
            "Customer Location",
            "Customer_ Location",
        ],
        "Name_of_packaging_Handling_Unit": [
            "Name_of_packaging_Handling_Unit",
            "Packaging HU",
        ],
        "Type_Of_Packaging_OW_or_RT_or_Special_Box": [
            "Type_Of_Packaging_OW_or_RT_or_Special_Box",
            "Packaging Type",
        ],
        "Length_mm_HU_road": ["Length_mm_HU_road", "Length HU Road"],
        "Width_mm_HU_road": ["Width_mm_HU_road", "Width HU Road"],
        "Height_mm_HU_road": ["Height_mm_HU_road", "Height HU Road"],
        "Length_mm_HU_air": ["Length_mm_HU_air", "Length HU Air"],
        "Width_mm_HU_air": ["Width_mm_HU_air", "Width HU Air"],
        "Height_mm_HU_air": ["Height_mm_HU_air", "Height HU Air"],
        "Length_mm_HU_freight": ["Length_mm_HU_freight", "Length HU Freight"],
        "Width_mm_HU_freight": ["Width_mm_HU_freight", "Width HU Freight"],
        "Height_mm_HU_freight": ["Height_mm_HU_freight", "Height HU Freight"],
        "Length_mm_HU_train": ["Length_mm_HU_train", "Length HU Train"],
        "Width_mm_HU_train": ["Width_mm_HU_train", "Width HU Train"],
        "Height_mm_HU_train": ["Height_mm_HU_train", "Height HU Train"],
        "height_collapsed_mm": ["height_collapsed_mm", "Height Collapsed"],
        "Parts_per_Handling_Unit_road": [
            "Parts_per_Handling_Unit_road",
            "Parts/HU Road",
        ],
        "Parts_per_Handling_Unit_air": ["Parts_per_Handling_Unit_air", "Parts/HU Air"],
        "Parts_per_Handling_Unit_freight": [
            "Parts_per_Handling_Unit_freight",
            "Parts/HU Freight",
        ],
        "Parts_per_Handling_Unit_train": [
            "Parts_per_Handling_Unit_train",
            "Parts/HU Train",
        ],
        "Weigh_kg_per_product": [
            "Weigh_kg_per_product",
            "Weight kg per product",
            "Weight_per_product",
        ],
        "Tare_weight_total_kg": [
            "Tare_weight_total_kg",
            "Tare weight total kg",
            "Tare Total",
        ],
        "weight_brutto_per_load_unit_kg": [
            "weight_brutto_per_load_unit_kg",
            "weight brutto_per_load_unit_kg",
            "Brutto LU",
        ],
        "Stacking_factor": ["Stacking_factor", "Stacking"],
        "Safety_Stock_Outbound_days": [
            "Safety_Stock_Outbound_days",
            "Safety_Stock _Outbound_days",
            "Safety Stock",
        ],
        "Customer_delivery_frequency_days": ["Customer_delivery_frequency_days"],
        "Incoterm": ["Incoterm"],
        "Avg_weekly_demand_pcs": [
            "Avg_weekly_demand_(pcs)",
            "Avg_weekly_demand_pcs",
            "Weekly Demand",
        ],
        "Type_of_truck_delivery": ["Type_of_truck_delivery", "Truck Type"],
        "Replenishment_lead_time_days": [
            "Replenishment_lead_time_(days)",
            "Replenishment_lead_time_days",
            "Lead Time",
        ],
        "Utilization_percent": ["Utilitzation_%", "Utilization_percent", "Utilization"],
    }

    result_df = pd.DataFrame()

    for target_col, source_names in column_mapping.items():
        found = False
        for source_name in source_names:
            if source_name in data_df.columns:
                try:
                    result_df[target_col] = data_df[source_name]
                    found = True
                    break
                except:
                    continue

            for col in data_df.columns:
                if col.lower() == source_name.lower():
                    try:
                        result_df[target_col] = data_df[col]
                        found = True
                        break
                    except:
                        continue
            if found:
                break

        if not found:
            for col in data_df.columns:
                if target_col.lower().replace("_", "") in col.lower().replace(
                    "_", ""
                ) or col.lower().replace("_", "") in target_col.lower().replace(
                    "_", ""
                ):
                    try:
                        result_df[target_col] = data_df[col]
                        found = True
                        break
                    except:
                        continue

    # Clean up
    if "Part_nr" in result_df.columns:
        result_df = result_df[result_df["Part_nr"].notna()]
        result_df = result_df[result_df["Part_nr"].astype(str).str.strip() != ""]
        result_df = result_df[result_df["Part_nr"].astype(str).str.strip() != "nan"]

    # Convert numeric columns
    numeric_cols = [
        "Length_mm_HU_road",
        "Width_mm_HU_road",
        "Height_mm_HU_road",
        "Length_mm_HU_air",
        "Width_mm_HU_air",
        "Height_mm_HU_air",
        "Length_mm_HU_freight",
        "Width_mm_HU_freight",
        "Height_mm_HU_freight",
        "Length_mm_HU_train",
        "Width_mm_HU_train",
        "Height_mm_HU_train",
        "height_collapsed_mm",
        "Parts_per_Handling_Unit_road",
        "Parts_per_Handling_Unit_air",
        "Parts_per_Handling_Unit_freight",
        "Parts_per_Handling_Unit_train",
        "Weigh_kg_per_product",
        "Tare_weight_total_kg",
        "weight_brutto_per_load_unit_kg",
        "Stacking_factor",
        "Avg_weekly_demand_pcs",
        "Utilization_percent",
    ]
    for col in numeric_cols:
        if col in result_df.columns:
            result_df[col] = pd.to_numeric(result_df[col], errors="coerce")

    print(f"[OUTBOUND] Final columns: {list(result_df.columns)}")
    print(f"[OUTBOUND] Loaded {len(result_df)} rows")

    return result_df


# ============================================================
# PROCESS PRODUCTION DATA
# ============================================================


def process_production_data(df, sheet_name):
    """Process Production_data sheet."""
    if df.empty:
        return pd.DataFrame()

    header_row_idx = None
    for idx, row in df.iterrows():
        row_str = " ".join(str(v) for v in row.values)
        if "Product_Partnr" in row_str or "Product_group" in row_str:
            header_row_idx = idx
            break

    if header_row_idx is None:
        return pd.DataFrame()

    headers = df.iloc[header_row_idx].values.tolist()
    data_df = df.iloc[header_row_idx + 1 :].copy()

    clean_headers = []
    for h in headers:
        if pd.isna(h) or str(h).strip() == "":
            clean_headers.append(f"col_{len(clean_headers)}")
        else:
            clean_headers.append(str(h).strip())

    data_df.columns = clean_headers

    column_mapping = {
        "Product_group": ["Product_group", "Product Group", "Group"],
        "Product_Partnr": ["Product_Partnr", "Product Partnr"],
        "Brand": ["Brand"],
        "Part_nr": ["Part_nr", "Part Number"],
        "Product_Name": ["Product_Name", "Product Name"],
        "Station_name": ["Station_name", "Station Name"],
        "parallel_prod_lines_tact_time_min_WT": [
            "parallel_prod_lines_tact_time_min_WT"
        ],
        "tact_time_min_WT": ["tact_time_min_WT"],
        "parallel_prod_lines_tact_time_min_VoMo": [
            "parallel_prod_lines_tact_time_min_VoMo"
        ],
        "tact_time_min_VoMo": ["tact_time_min_VoMo"],
        "parallel_prod_line_FI_D": ["parallel_prod_line_FI_D"],
        "tact_time_min_FI_D": ["tact_time_min_FI_D"],
        "Rzeit_min": ["Rzeit_min"],
        "nr_shift": ["nr_shift"],
        "Aver_parts_AW": [
            "Aver_parts_AW",
            "Aver_parts/AW",
            "Aver_parts",
            "Avg_parts_AW",
        ],
    }

    result_df = pd.DataFrame()

    for target_col, source_names in column_mapping.items():
        found = False
        for source_name in source_names:
            matching_cols = [
                col
                for col in data_df.columns
                if source_name in col or col in source_name
            ]
            if matching_cols:
                try:
                    col_data = data_df[matching_cols[0]]
                    if isinstance(col_data, pd.DataFrame):
                        col_data = col_data.iloc[:, 0]
                    result_df[target_col] = col_data
                    found = True
                    break
                except:
                    continue

        if not found:
            for col in data_df.columns:
                if (
                    target_col.lower() in str(col).lower()
                    or str(col).lower() in target_col.lower()
                ):
                    try:
                        col_data = data_df[col]
                        if isinstance(col_data, pd.DataFrame):
                            col_data = col_data.iloc[:, 0]
                        result_df[target_col] = col_data
                        found = True
                        break
                    except:
                        pass

    # Convert numeric columns
    for col in [
        "parallel_prod_lines_tact_time_min_WT",
        "tact_time_min_WT",
        "parallel_prod_lines_tact_time_min_VoMo",
        "tact_time_min_VoMo",
        "parallel_prod_line_FI_D",
        "tact_time_min_FI_D",
        "Rzeit_min",
        "nr_shift",
    ]:
        if col in result_df.columns:
            result_df[col] = pd.to_numeric(result_df[col], errors="coerce")

    if "Aver_parts_AW" in result_df.columns:
        result_df["Aver_parts_AW"] = pd.to_numeric(
            result_df["Aver_parts_AW"], errors="coerce"
        )
        result_df["Aver_parts_AW"] = result_df["Aver_parts_AW"].fillna(0)

    # Add IFAO code conversion
    if "Product_group" in result_df.columns:
        print("[PRODUCTION] Converting Product_group to IFAO codes...")

        def convert_to_ifao(product_group):
            if pd.isna(product_group) or str(product_group).strip() == "":
                return None
            pg = str(product_group).strip().upper()
            if "IFAO15" in pg or "IFAO15XX" in pg:
                return "BG150"
            elif "IFAO11" in pg or "IFAO11XX" in pg:
                return "BG112"
            elif "IFAO152" in pg or "IFAO152XX" in pg:
                return "BG240"
            else:
                return pg

        result_df["IFAO_Code"] = result_df["Product_group"].apply(convert_to_ifao)

    if "Product_Partnr" in result_df.columns:
        result_df = result_df[result_df["Product_Partnr"].notna()]
        result_df = result_df[result_df["Product_Partnr"].astype(str).str.strip() != ""]
        pattern = r"^(IFAO|R3G|VBS|VWT|VWA|W3G|8500|8300|BG\d+)"
        result_df = result_df[
            result_df["Product_Partnr"].astype(str).str.match(pattern, na=False)
        ]

    print(f"[PRODUCTION] Final columns: {list(result_df.columns)}")
    print(f"[PRODUCTION] Loaded {len(result_df)} rows")

    return result_df


# ============================================================
# PROCESS PRODUCTION LINES - NEW STRUCTURE (Main Building)
# ============================================================


def process_production_lines(df, sheet_name):
    """Process Production_lines sheet with NEW structure for Main Building."""
    if df.empty:
        return pd.DataFrame()

    print(f"[PRODUCTION_LINES] Processing sheet: {sheet_name}")
    print(f"[PRODUCTION_LINES] DataFrame shape: {df.shape}")

    # Find header row
    header_row_idx = None
    for idx, row in df.iterrows():
        row_str = " ".join(str(v) for v in row.values if pd.notna(v))
        if "Product_Partnr" in row_str or "Product_group" in row_str:
            header_row_idx = idx
            break

    if header_row_idx is None:
        print("[PRODUCTION_LINES] No header row found")
        return pd.DataFrame()

    headers = df.iloc[header_row_idx].values.tolist()
    data_df = df.iloc[header_row_idx + 1 :].copy()

    # Clean headers
    clean_headers = []
    for h in headers:
        if pd.isna(h) or str(h).strip() == "":
            clean_headers.append(f"col_{len(clean_headers)}")
        else:
            clean_headers.append(str(h).strip())

    data_df.columns = clean_headers

    print(f"[PRODUCTION_LINES] Headers found: {clean_headers[:15]}...")

    # NEW column mapping for the new production lines structure
    column_mapping = {
        # Basic identifiers
        "Product_group": ["Product_group", "Product Group", "Group"],
        "Product_Partnr": ["Product_Partnr", "Product Partnr", "ProductPartnr"],
        # Stator Wickeln (Injection Moulding)
        "Line_Type_Stator_wickeln": [
            "Line_Type_Stator _wickeln",
            "Line_Type_Stator_wickeln",
            "Line_Type_Statorwickeln",
        ],
        "Line_ID": ["Line_ID", "Line ID", "ID"],
        "Stator_wickeln_min": ["Stator_wickeln_min", "Stator wickeln min"],
        "Parallel_Lines_Stator_wickeln": [
            "Parallel_Lines_Stator_wickeln",
            "Parallel Lines Stator wickeln",
        ],
        "Stator_wickeln_WT_capa_hour": [
            "Stator_wickeln_WT_capa_hour",
            "Stator_wickeln_WT_capa_shift",
            "Stator wickeln WT capa hour",
        ],
        # Buchsenzelle (Turning)
        "Line_Type_Buchsenzelle": ["Line_Type_Buchsenzelle", "Line_Type_Buchsenzelle "],
        "Buchsenzelle_min": ["Buchsenzelle_min", "Buchsenzelle min"],
        "Buchsenzelle_1_0_1_8_WT_capa_hour": [
            "Buchsenzelle_1_0_1_8_WT_capa_hour",
            "Buchsenzelle_1_0_1_8_WT_capa_shift",
        ],
        # Parallel processes
        "Steuereinheitmontage_4kW_8kW_min": [
            "Steuereinheitmontage_4kW_8kW_min",
            "Steuereinheitmontage 4kW 8kW min",
        ],
        "Steuereinheitmontage_4kW_8kW_capa_hour": [
            "Steuereinheitmontage_4kW_8kW_capa_hour",
            "Steuereinheitmontage_4kW_8kW_capa_shift",
        ],
        "Schutzgitterfertigung_min": [
            "Schutzgitterfertigung_min",
            "Schutzgitterfertigung min",
        ],
        "Schutzgitterfertigung_capa_hour": [
            "Schutzgitterfertigung_capa_hour",
            "Schutzgitterfertigung_capa_shift",
        ],
        # Final Assembly - WT
        "WT_min": ["WT_min", "WT min"],
        "Parallel_Lines_WT": ["Parallel_Lines_WT", "Parallel Lines WT"],
        "WT_capa_hour": ["WT_capa_hour", "WT_capa_shift"],
        # Final Assembly - RoVoMo (Manual Island)
        "RoVoMo_min": ["RoVoMo_min", "RoVoMo min", "VoMo_min"],
        "Parallel_Lines_RoVoMo": [
            "Parallel_Lines_RoVoMo",
            "Parallel Lines RoVoMo",
            "Parallel_Lines_VoMo",
        ],
        "RotVoMo_capa_hour": [
            "RotVoMo_capa_hour",
            "RotVoMo_capa_shift",
            "VoMo_capa_hour",
        ],
        # Final Assembly - FI-D
        "FI_D_min": ["FI_D_min", "FI_D min", "FI-D_min"],
        "Parallel_Lines_FI_D": [
            "Parallel_Lines_FI_D",
            "Parallel Lines FI D",
            "Parallel_Lines_FI-D",
        ],
        "FI_D_capa_hour": ["FI_D_capa_hour", "FI_D_capa_shift", "FI-D_capa_hour"],
        # Final Assembly - FI-E (for BG112)
        "FI_E_min": ["FI_E_min", "FI_E min", "FI-E_min"],
        "Parallel_Lines_FI_E": ["Parallel_Lines_FI_E", "Parallel Lines FI E"],
        "FI_E_capa_hour": ["FI_E_capa_hour", "FI_E_capa_shift"],
        # Final Assembly - FI-G (for BG112)
        "FI_G_min": ["FI_G_min", "FI_G min", "FI-G_min"],
        "Parallel_Lines_FI_G": ["Parallel_Lines_FI_G", "Parallel Lines FI G"],
        "FI_G_capa_hour": ["FI_G_capa_hour", "FI_G_capa_shift"],
        # Veregelung (Regulation)
        "Veregelung_min": ["Veregelung_min", "Veregelung min"],
        "Veregelung_capa_hour": ["Veregelung_capa_hour", "Veregelung_capa_shift"],
        # Matrix214 (for BG214)
        "Matrix214_min": ["Matrix214_min", "Matrix214 min"],
        "Matrix214_capa_hour": ["Matrix214_capa_hour", "Matrix214_capa_shift"],
        # Packaging
        "Packing_time_min": [
            "Packing_time_min",
            "Packing time min",
            "Pacaking_time_min",
        ],
        "Parallel_Lines_packaging": [
            "Parallel_Lines_packaging",
            "Parallel Lines packaging",
        ],
        "Packaging_capa_hour": ["Packaging_capa_hour", "Packaging_capa_shift"],
        # Change tool
        "Change_tool_min": ["Change_tool_min", "Change tool min"],
    }

    result_df = pd.DataFrame()

    for target_col, source_names in column_mapping.items():
        found = False
        for source_name in source_names:
            if source_name in data_df.columns:
                try:
                    result_df[target_col] = data_df[source_name]
                    found = True
                    print(
                        f"[PRODUCTION_LINES] Mapped '{source_name}' -> '{target_col}'"
                    )
                    break
                except Exception as e:
                    print(
                        f"  [WARNING] Could not map {target_col} from '{source_name}': {e}"
                    )
                    continue

            for col in data_df.columns:
                if normalize_column_name(col) == normalize_column_name(source_name):
                    try:
                        result_df[target_col] = data_df[col]
                        found = True
                        print(
                            f"[PRODUCTION_LINES] Mapped '{col}' -> '{target_col}' (case-insensitive)"
                        )
                        break
                    except Exception as e:
                        print(
                            f"  [WARNING] Could not map {target_col} from '{col}': {e}"
                        )
                        continue
            if found:
                break

        if not found:
            print(
                f"[PRODUCTION_LINES] WARNING: Could not find column for '{target_col}'"
            )

    # Clean up the data
    if "Product_Partnr" in result_df.columns:
        result_df = result_df[result_df["Product_Partnr"].notna()]
        result_df = result_df[result_df["Product_Partnr"].astype(str).str.strip() != ""]
        result_df = result_df[
            result_df["Product_Partnr"].astype(str).str.strip() != "nan"
        ]

    # Convert numeric columns
    numeric_cols = [
        "Stator_wickeln_min",
        "Parallel_Lines_Stator_wickeln",
        "Buchsenzelle_min",
        "Steuereinheitmontage_4kW_8kW_min",
        "Schutzgitterfertigung_min",
        "WT_min",
        "Parallel_Lines_WT",
        "RoVoMo_min",
        "Parallel_Lines_RoVoMo",
        "FI_D_min",
        "Parallel_Lines_FI_D",
        "FI_E_min",
        "Parallel_Lines_FI_E",
        "FI_G_min",
        "Parallel_Lines_FI_G",
        "Veregelung_min",
        "Veregelung_capa_hour",
        "Matrix214_min",
        "Packing_time_min",
        "Parallel_Lines_packaging",
        "Change_tool_min",
        "Stator_wickeln_WT_capa_hour",
        "Buchsenzelle_1_0_1_8_WT_capa_hour",
        "WT_capa_hour",
        "RotVoMo_capa_hour",
        "FI_D_capa_hour",
        "FI_E_capa_hour",
        "FI_G_capa_hour",
        "Steuereinheitmontage_4kW_8kW_capa_hour",
        "Schutzgitterfertigung_capa_hour",
        "Matrix214_capa_hour",
        "Packaging_capa_hour",
    ]
    for col in numeric_cols:
        if col in result_df.columns:
            result_df[col] = pd.to_numeric(result_df[col], errors="coerce")

    # Set default values for Parallel_Lines if not present
    if "Parallel_Lines_Stator_wickeln" not in result_df.columns:
        result_df["Parallel_Lines_Stator_wickeln"] = 1

    if "Parallel_Lines_WT" not in result_df.columns:
        result_df["Parallel_Lines_WT"] = 3

    if "Parallel_Lines_RoVoMo" not in result_df.columns:
        result_df["Parallel_Lines_RoVoMo"] = 3

    if "Parallel_Lines_FI_D" not in result_df.columns:
        result_df["Parallel_Lines_FI_D"] = 1

    if "Parallel_Lines_packaging" not in result_df.columns:
        result_df["Parallel_Lines_packaging"] = 1

    print(f"[PRODUCTION_LINES] Final columns: {list(result_df.columns)}")
    print(f"[PRODUCTION_LINES] Loaded {len(result_df)} rows")

    return result_df


# ============================================================
# PROCESS JTEKT PRODUCTION LINES
# ============================================================


def process_jtekt_production_lines(df, sheet_name):
    """Process JTEKT_Production_lines sheet."""
    if df.empty:
        return pd.DataFrame()

    print(f"[JTEKT_PRODUCTION_LINES] Processing sheet: {sheet_name}")
    print(f"[JTEKT_PRODUCTION_LINES] DataFrame shape: {df.shape}")

    # Find header row
    header_row_idx = None
    for idx, row in df.iterrows():
        row_str = " ".join(str(v) for v in row.values if pd.notna(v))
        if "Part_nr_JTEKT" in row_str or "injection_min" in row_str:
            header_row_idx = idx
            break

    if header_row_idx is None:
        print("[JTEKT_PRODUCTION_LINES] No header row found")
        return pd.DataFrame()

    headers = df.iloc[header_row_idx].values.tolist()
    data_df = df.iloc[header_row_idx + 1 :].copy()

    # Clean headers
    clean_headers = []
    for h in headers:
        if pd.isna(h) or str(h).strip() == "":
            clean_headers.append(f"col_{len(clean_headers)}")
        else:
            clean_headers.append(str(h).strip())

    data_df.columns = clean_headers

    print(f"[JTEKT_PRODUCTION_LINES] Headers found: {clean_headers[:10]}...")

    # Column mapping
    column_mapping = {
        "Part_nr_JTEKT": ["Part_nr_JTEKT", "Part_nr", "Part Number JTEKT"],
        "Type_JTEKT": ["Type_JTEKT", "Type", "JTEKT_Type"],
        "injection_min": ["injection_min", "Injection min"],
        "injection_capa": ["injection_capa", "Injection capacity"],
        "Schutzgitter_schweissen_min": [
            "Schutzgitter_schweißen_min",
            "Schutzgitter_schweissen_min",
            "Schutzgitter schweißen min",
        ],
        "Schutzgitter_schweissen_capa": [
            "Schutzgitter_schweißen_capa",
            "Schutzgitter_schweissen_capa",
            "Schutzgitter schweißen capa",
        ],
        "Ringsatzanlage_min": ["Ringsatzanlage_min", "Ringsatzanlage min"],
        "Ringsatzanlage_capa": ["Ringsatzanlage_capa", "Ringsatzanlage capa"],
        "Strebenbiegeanlage_Line": [
            "Strebenbiegeanlage_Line",
            "Strebenbiegeanlage Line",
        ],
        "Strebenbiegeanlage1_min": [
            "Strebenbiegeanlage1_min",
            "Strebenbiegeanlage1 min",
        ],
        "Strebenbiegeanlage1_capa": [
            "Strebenbiegeanlage1_capa",
            "Strebenbiegeanlage1 capa",
        ],
        "Strebenbiegeanlage2_min": [
            "Strebenbiegeanlage2_min",
            "Strebenbiegeanlage2 min",
        ],
        "Strebenbiegeanlage2_capa": [
            "Strebenbiegeanlage2_capa",
            "Strebenbiegeanlage2 capa",
        ],
        "Strebenbiegeanlage3_min": [
            "Strebenbiegeanlage3_min",
            "Strebenbiegeanlage3 min",
        ],
        "Strebenbiegeanlage3_capa": [
            "Strebenbiegeanlage3_capa",
            "Strebenbiegeanlage3 capa",
        ],
        "Strebenbiegeanlage4_min": [
            "Strebenbiegeanlage4_min",
            "Strebenbiegeanlage4 min",
        ],
        "Strebenbiegeanlage4_capa": [
            "Strebenbiegeanlag4e_capa",
            "Strebenbiegeanlage4_capa",
        ],
        "Rotor_schweissen_min": [
            "Rotor_schweißen_min",
            "Rotor_schweissen_min",
            "Rotor schweißen min",
        ],
        "Rotor_schweissen_capa": [
            "Rotor_schweißen_capa",
            "Rotor_schweissen_capa",
            "Rotor schweißen capa",
        ],
        "Rotor_Drehen1_min": ["Rotor Drehen1_min", "Rotor_Drehen1_min"],
        "Rotor_Drehen1_capa": ["Rotor Drehen1_capa", "Rotor_Drehen1_capa"],
        "Rotor_Drehen2_min": ["Rotor Drehen2_min", "Rotor_Drehen2_min"],
        "Rotor_Drehen2_capa": ["Rotor Drehen2_capa", "Rotor_Drehen2_capa"],
        "Rotor_Drehen3_min": ["Rotor Drehen3_min", "Rotor_Drehen3_min"],
        "Rotor_Drehen3_capa": ["Rotor Drehen3_capa", "Rotor_Drehen3_capa"],
        "Rotor_Drehen4_min": ["Rotor Drehen4_min", "Rotor_Drehen4_min"],
        "Rotor_Drehen4_capa": ["Rotor Drehen4_capa", "Rotor_Drehen4_capa"],
        "KTL_Lackieren_min": ["KTL_Lackieren_min", "KTL Lackieren min"],
        "KTL_Lackieren_capa": ["KTL_Lackieren_capa", "KTL Lackieren capa"],
        "Metall_Wandringfertigung1_min": [
            "Metall_Wandringfertigung_1min",
            "Metall_Wandringfertigung1_min",
        ],
        "Metall_Wandringfertigung1_capa": ["Metall_Wandringfertigung1_capa"],
        "Metall_Wandringfertigung2_min": ["Metall_Wandringfertigung2_min"],
        "Metall_Wandringfertigung2_capa": ["Metall_Wandringfertigung2_capa"],
        "Metall_Wandringfertigung3_min": ["Metall_Wandringfertigung3_min"],
        "Metall_Wandringfertigung3_capa": ["Metall_Wandringfertigung3_capa"],
    }

    result_df = pd.DataFrame()

    for target_col, source_names in column_mapping.items():
        found = False
        for source_name in source_names:
            if source_name in data_df.columns:
                try:
                    result_df[target_col] = data_df[source_name]
                    found = True
                    break
                except:
                    continue

            for col in data_df.columns:
                if normalize_column_name(col) == normalize_column_name(source_name):
                    try:
                        result_df[target_col] = data_df[col]
                        found = True
                        break
                    except:
                        continue
            if found:
                break

        if not found:
            print(
                f"[JTEKT_PRODUCTION_LINES] WARNING: Could not find column for '{target_col}'"
            )

    # Clean up the data
    if "Part_nr_JTEKT" in result_df.columns:
        result_df = result_df[result_df["Part_nr_JTEKT"].notna()]
        result_df = result_df[result_df["Part_nr_JTEKT"].astype(str).str.strip() != ""]
        result_df = result_df[
            result_df["Part_nr_JTEKT"].astype(str).str.strip() != "nan"
        ]

    # Convert numeric columns
    numeric_cols = [
        col
        for col in result_df.columns
        if "min" in col.lower() or "capa" in col.lower()
    ]
    for col in numeric_cols:
        if col in result_df.columns:
            result_df[col] = pd.to_numeric(result_df[col], errors="coerce")

    print(f"[JTEKT_PRODUCTION_LINES] Final columns: {list(result_df.columns)}")
    print(f"[JTEKT_PRODUCTION_LINES] Loaded {len(result_df)} rows")

    return result_df


# ============================================================
# PROCESS JTEKT PRODUCTION DATA
# ============================================================


def process_jtekt_production_data(df, sheet_name):
    """Process JTEKT_Production_data sheet."""
    if df.empty:
        return pd.DataFrame()

    print(f"[JTEKT_PRODUCTION_DATA] Processing sheet: {sheet_name}")

    header_row_idx = None
    for idx, row in df.iterrows():
        row_str = " ".join(str(v) for v in row.values if pd.notna(v))
        if "Part_nr_JTEKT" in row_str or "Type_JTEKT" in row_str:
            header_row_idx = idx
            break

    if header_row_idx is None:
        print("[JTEKT_PRODUCTION_DATA] No header row found")
        return pd.DataFrame()

    headers = df.iloc[header_row_idx].values.tolist()
    data_df = df.iloc[header_row_idx + 1 :].copy()

    clean_headers = []
    for h in headers:
        if pd.isna(h) or str(h).strip() == "":
            clean_headers.append(f"col_{len(clean_headers)}")
        else:
            clean_headers.append(str(h).strip())

    data_df.columns = clean_headers

    column_mapping = {
        "Type_JTEKT": ["Type_JTEKT", "Type", "JTEKT_Type"],
        "Part_nr_JTEKT": ["Part_nr_JTEKT", "Part_nr", "Part Number"],
        "Product_Name_JTEKT": ["Product_Name_JTEKT", "Product_Name", "Product Name"],
        "Aver_parts_AW_JTEKT": [
            "Aver_parts_AW_JTEKT",
            "Aver_parts_AW",
            "Aver_parts/AW",
        ],
    }

    result_df = pd.DataFrame()

    for target_col, source_names in column_mapping.items():
        found = False
        for source_name in source_names:
            if source_name in data_df.columns:
                try:
                    result_df[target_col] = data_df[source_name]
                    found = True
                    break
                except:
                    continue

            for col in data_df.columns:
                if col.lower() == source_name.lower():
                    try:
                        result_df[target_col] = data_df[col]
                        found = True
                        break
                    except:
                        continue
            if found:
                break

    if "Aver_parts_AW_JTEKT" in result_df.columns:
        result_df["Aver_parts_AW_JTEKT"] = pd.to_numeric(
            result_df["Aver_parts_AW_JTEKT"], errors="coerce"
        )
        result_df["Aver_parts_AW_JTEKT"] = result_df["Aver_parts_AW_JTEKT"].fillna(0)

    if "Part_nr_JTEKT" in result_df.columns:
        result_df = result_df[result_df["Part_nr_JTEKT"].notna()]
        result_df = result_df[result_df["Part_nr_JTEKT"].astype(str).str.strip() != ""]
        result_df = result_df[
            result_df["Part_nr_JTEKT"].astype(str).str.strip() != "nan"
        ]

    print(f"[JTEKT_PRODUCTION_DATA] Final columns: {list(result_df.columns)}")
    print(f"[JTEKT_PRODUCTION_DATA] Loaded {len(result_df)} rows")

    return result_df


# ============================================================
# PROCESS OTHER LOGISTICS DATA
# ============================================================


def process_other_logistics_data(df, sheet_name):
    """Process Other_Logistics_Data sheet."""
    if df.empty:
        return pd.DataFrame()

    header_row_idx = None
    for idx, row in df.iterrows():
        row_str = " ".join(str(v) for v in row.values)
        if "Rack_cat" in row_str or "Stander_high_mm" in row_str:
            header_row_idx = idx
            break

    if header_row_idx is None:
        print("[OTHER_LOGISTICS] No header row found")
        return pd.DataFrame()

    headers = df.iloc[header_row_idx].values.tolist()
    data_df = df.iloc[header_row_idx + 1 :].copy()

    clean_headers = []
    for h in headers:
        if pd.isna(h) or str(h).strip() == "":
            clean_headers.append(f"col_{len(clean_headers)}")
        else:
            clean_headers.append(str(h).strip())

    data_df.columns = clean_headers

    column_mapping = {
        "Rack_cat":                ["Rack_cat"],
        "Stander_high_mm":         ["Stander_high_mm"],
        "tray_mm":                 ["tray_mm"],
        "depth_mm":                ["depth_mm"],
        "levels":                  ["levels"],
        "compartment_heights_mm":  ["compartment_heights_mm"],
        "pallets_per_compartment": ["pallets_per_compartment"],
        "distance_rack_left_mm":   ["distance_rack_left_mm"],
        "distance_rack_right_mm":  ["distance_rack_right_mm"],
        "aisle_mm":                ["aisle_mm"],
        "rack_length_mm":          ["rack_length_mm"],
        "width_class_mm":          ["width_class_mm"],
    }
    result_df = pd.DataFrame()

    for target_col, source_names in column_mapping.items():
        found = False
        for source_name in source_names:
            matching_cols = [
                col
                for col in data_df.columns
                if source_name in col or col in source_name
            ]
            if matching_cols:
                try:
                    col_data = data_df[matching_cols[0]]
                    if isinstance(col_data, pd.DataFrame):
                        col_data = col_data.iloc[:, 0]
                    result_df[target_col] = col_data
                    found = True
                    break
                except:
                    continue

        if not found:
            for col in data_df.columns:
                if (
                    target_col.lower() in str(col).lower()
                    or str(col).lower() in target_col.lower()
                ):
                    try:
                        col_data = data_df[col]
                        if isinstance(col_data, pd.DataFrame):
                            col_data = col_data.iloc[:, 0]
                        result_df[target_col] = col_data
                        found = True
                        break
                    except:
                        pass

    # Convert numeric columns
    # Convert numeric columns
    for col in [
        "Stander_high_mm",
        "tray_mm",
        "depth_mm",
        "levels",
        "compartment_heights_mm",
        "pallets_per_compartment",
        "distance_rack_left_mm",
        "distance_rack_right_mm",
    ]:
        if col in result_df.columns:
            result_df[col] = pd.to_numeric(result_df[col], errors="coerce")

    if "walking_area_mm" in result_df.columns:
        if result_df["walking_area_mm"].dtype == "object":
            result_df["walking_area_mm"] = (
                result_df["walking_area_mm"]
                .astype(str)
                .str.replace("%", "")
                .str.strip()
            )
            result_df["walking_area_mm"] = (
                pd.to_numeric(result_df["walking_area_mm"], errors="coerce") / 100
            )

    if "Rack_cat" in result_df.columns:
        result_df = result_df[result_df["Rack_cat"].notna()]
        result_df = result_df[result_df["Rack_cat"].astype(str).str.strip() != ""]

    print(f"[OTHER_LOGISTICS] Final columns: {list(result_df.columns)}")
    print(f"[OTHER_LOGISTICS] Loaded {len(result_df)} rows")

    return result_df


# ============================================================
# MAIN FUNCTION
# ============================================================


def main():
    """Main function to create the database."""
    if len(sys.argv) < 2:
        print("Usage: python bom_simulation_db_setup.py <excel_file_path> [db_path]")
        print("Example: python bom_simulation_db_setup.py 'BOM project ebmpapst.xlsx'")
        sys.exit(1)

    excel_file = sys.argv[1]

    if not os.path.exists(excel_file):
        print(f"[ERROR] Excel file not found: {excel_file}")
        sys.exit(1)

    if len(sys.argv) >= 3:
        db_path = sys.argv[2]
    else:
        db_path = os.path.join(
            os.path.dirname(excel_file) if os.path.dirname(excel_file) else ".",
            "bom.db",
        )

    print(f"[DATA] Excel file: {excel_file}")
    print(f"[DB] Database: {db_path}")
    print("=" * 60)

    try:
        excel_file_obj = pd.ExcelFile(excel_file)
        sheet_names = excel_file_obj.sheet_names
        print(f"[SHEETS] Sheets found: {sheet_names}")
        print("=" * 60)

        # Initialize dataframes
        bom_inbound_df = pd.DataFrame()
        outbound_df = pd.DataFrame()
        production_df = pd.DataFrame()
        production_lines_df = pd.DataFrame()
        jtekt_production_lines_df = pd.DataFrame()
        jtekt_production_data_df = pd.DataFrame()
        metadata_df = pd.DataFrame()
        other_logistics_df = pd.DataFrame()
        metadata_raw_df = None

        for sheet_name in sheet_names:
            print(f"\n[PROCESS] Processing sheet: {sheet_name}")
            df = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)

            if "BOM&Inbound" in sheet_name or "BOM_Inbound" in sheet_name:
                bom_inbound_df = process_bom_inbound(df, sheet_name)

            elif "Outbound" in sheet_name:
                outbound_df = process_outbound(df, sheet_name)

            # ⚠️ IMPORTANT: JTEKT checks MUST come BEFORE the general
            # 'Production_data' / 'Production_lines' checks, because
            # "JTEKT_Production_data" contains the substring "Production_data".

            elif (
                "JTEKT_Production_data" in sheet_name
                or "JTEKT Production Data" in sheet_name
            ):
                jtekt_production_data_df = process_jtekt_production_data(df, sheet_name)
                print(
                    f"[DATA] JTEKT production data loaded: {len(jtekt_production_data_df)} rows"
                )

            elif (
                "JTEKT_Production_lines" in sheet_name
                or "JTEKT Production Lines" in sheet_name
            ):
                jtekt_production_lines_df = process_jtekt_production_lines(
                    df, sheet_name
                )
                print(
                    f"[DATA] JTEKT production lines loaded: {len(jtekt_production_lines_df)} rows"
                )

            elif "Production_data" in sheet_name or "Production Data" in sheet_name:
                # Only non-JTEKT Production_data reaches here
                production_df = process_production_data(df, sheet_name)
                print(f"[DATA] Production data loaded: {len(production_df)} rows")

            elif "Production_lines" in sheet_name or "Production Lines" in sheet_name:
                # Only non-JTEKT Production_lines reaches here
                production_lines_df = process_production_lines(df, sheet_name)
                print(
                    f"[DATA] Production lines loaded: {len(production_lines_df)} rows"
                )

            elif (
                "Other_Logistics_Data" in sheet_name
                or "other_logistics_data" in sheet_name
                or "Other Logistics" in sheet_name
            ):
                other_logistics_df = process_other_logistics_data(df, sheet_name)
                print(
                    f"[DATA] Other logistics data loaded: {len(other_logistics_df)} rows"
                )

            elif "Metadata" in sheet_name:
                metadata_raw_df = df

            elif sheet_name in ["timeplan_1", "Ergebnisse", "Tabelle1"]:
                print(f"[INFO] Skipping sheet: {sheet_name}")

            else:
                print(f"[INFO] Unknown sheet: {sheet_name}")

        # Process metadata
        if metadata_raw_df is not None:
            metadata_df = process_metadata(metadata_raw_df, production_df)
            print(f"[DATA] Extracted {len(metadata_df)} metadata entries")

        print("\n" + "=" * 60)
        print("[DB] Creating database...")

        conn = sqlite3.connect(db_path)

        # ============================================================
        # WRITE BOM_INBOUND
        # ============================================================
        if not bom_inbound_df.empty:
            bom_inbound_df.to_sql("bom_inbound", conn, if_exists="replace", index=False)
            print(f"[OK] Created table 'bom_inbound' with {len(bom_inbound_df)} rows")
            if "Production_line_RM" in bom_inbound_df.columns:
                non_null = bom_inbound_df["Production_line_RM"].notna().sum()
                print(f"[DATA] Production_line_RM: {non_null} rows have values")
        else:
            print("[WARNING] No BOM&Inbound data to insert")

        # ============================================================
        # WRITE OUTBOUND
        # ============================================================
        if not outbound_df.empty:
            outbound_df.to_sql("outbound", conn, if_exists="replace", index=False)
            print(f"[OK] Created table 'outbound' with {len(outbound_df)} rows")
        else:
            print("[WARNING] No Outbound data to insert")

        # ============================================================
        # WRITE PRODUCTION_NORMALIZED
        # ============================================================
        if not production_df.empty:
            production_df.to_sql(
                "production_normalized", conn, if_exists="replace", index=False
            )
            print(
                f"[OK] Created table 'production_normalized' with {len(production_df)} rows"
            )

            if "Aver_parts_AW" in production_df.columns:
                non_zero = (production_df["Aver_parts_AW"] > 0).sum()
                total_avg = production_df["Aver_parts_AW"].sum()
                print(
                    f"[DATA] Aver_parts_AW: {non_zero} rows with positive values out of {len(production_df)}"
                )
                print(f"[DATA] Total production weekly average: {total_avg:.2f}")
        else:
            print("[WARNING] No Production_data to insert")

        # ============================================================
        # WRITE PRODUCTION_LINES (Main Building)
        # ============================================================
        if not production_lines_df.empty:
            production_lines_df.to_sql(
                "production_lines", conn, if_exists="replace", index=False
            )
            print(
                f"[OK] Created table 'production_lines' with {len(production_lines_df)} rows"
            )

            # Print summary
            if "Product_group" in production_lines_df.columns:
                groups = production_lines_df["Product_group"].value_counts()
                print(f"[DATA] Product groups: {dict(groups)}")
        else:
            print("[WARNING] No Production_lines data to insert")

        # ============================================================
        # WRITE JTEKT_PRODUCTION_LINES
        # ============================================================
        if not jtekt_production_lines_df.empty:
            jtekt_production_lines_df.to_sql(
                "jtekt_production_lines", conn, if_exists="replace", index=False
            )
            print(
                f"[OK] Created table 'jtekt_production_lines' with {len(jtekt_production_lines_df)} rows"
            )

            if "Part_nr_JTEKT" in jtekt_production_lines_df.columns:
                print(
                    f"[DATA] JTEKT parts: {len(jtekt_production_lines_df)} unique parts"
                )
        else:
            print("[INFO] No JTEKT_Production_lines data (optional)")
            # Create empty table with schema
            empty_jtekt_lines = pd.DataFrame(
                columns=list(JTEKT_PRODUCTION_LINES_COLUMNS.values())
            )
            empty_jtekt_lines.to_sql(
                "jtekt_production_lines", conn, if_exists="replace", index=False
            )
            print("[OK] Created empty 'jtekt_production_lines' table")

        # ============================================================
        # WRITE JTEKT_PRODUCTION_DATA
        # ============================================================
        if not jtekt_production_data_df.empty:
            jtekt_production_data_df.to_sql(
                "jtekt_production_data", conn, if_exists="replace", index=False
            )
            print(
                f"[OK] Created table 'jtekt_production_data' with {len(jtekt_production_data_df)} rows"
            )
        else:
            print("[INFO] No JTEKT_Production_data (optional - will be created empty)")
            # Create empty table with schema
            empty_jtekt_data = pd.DataFrame(
                columns=list(JTEKT_PRODUCTION_DATA_COLUMNS.values())
            )
            empty_jtekt_data.to_sql(
                "jtekt_production_data", conn, if_exists="replace", index=False
            )
            print("[OK] Created empty 'jtekt_production_data' table")

        # ============================================================
        # WRITE OTHER_LOGISTICS_DATA
        # ============================================================
        if not other_logistics_df.empty:
            other_logistics_df.to_sql(
                "other_logistics_data", conn, if_exists="replace", index=False
            )
            print(
                f"[OK] Created table 'other_logistics_data' with {len(other_logistics_df)} rows"
            )
            if "Rack_cat" in other_logistics_df.columns:
                print(f"[DATA] Rack types: {other_logistics_df['Rack_cat'].tolist()}")
        else:
            print("[INFO] No Other_Logistics_Data")
            empty_other_logistics = pd.DataFrame(
                columns=list(OTHER_LOGISTICS_COLUMNS.values())
            )
            empty_other_logistics.to_sql(
                "other_logistics_data", conn, if_exists="replace", index=False
            )
            print("[OK] Created empty 'other_logistics_data' table")

        # ============================================================
        # WRITE METADATA
        # ============================================================
        if not metadata_df.empty:
            metadata_df.to_sql("metadata", conn, if_exists="replace", index=False)
            print(f"[OK] Created table 'metadata' with {len(metadata_df)} entries")
            print("\n[METADATA] Key values:")
            for _, row in metadata_df.iterrows():
                print(f"  - {row['Key']}: {row['Value']}")
        else:
            print("[WARNING] No Metadata to insert")
            empty_metadata = pd.DataFrame(columns=["Key", "Value"])
            empty_metadata.to_sql("metadata", conn, if_exists="replace", index=False)
            print("[OK] Created empty 'metadata' table")

        conn.close()

        # ============================================================
        # FINAL SUMMARY
        # ============================================================
        print("\n" + "=" * 60)
        print(f"[OK] Database created successfully: {db_path}")
        print("=" * 60)

        print("\n[DATA] Database Summary:")
        print(f"  - BOM&Inbound: {len(bom_inbound_df)} rows")
        print(f"  - Outbound: {len(outbound_df)} rows")
        print(f"  - Production_data: {len(production_df)} rows")
        print(f"  - Production_lines (Main): {len(production_lines_df)} rows")
        print(f"  - JTEKT_Production_lines: {len(jtekt_production_lines_df)} rows")
        print(f"  - JTEKT_Production_data: {len(jtekt_production_data_df)} rows")
        print(f"  - Other_Logistics: {len(other_logistics_df)} rows")
        print(f"  - Metadata: {len(metadata_df)} entries")

        if (
            not production_lines_df.empty
            and "Product_group" in production_lines_df.columns
        ):
            print(f"\n[PRODUCTION_LINES] Product groups available:")
            for group in production_lines_df["Product_group"].unique():
                count = len(
                    production_lines_df[production_lines_df["Product_group"] == group]
                )
                print(f"  - {group}: {count} rows")

        # Check for Production_line_RM
        if not bom_inbound_df.empty and "Production_line_RM" in bom_inbound_df.columns:
            print(f"\n[BOM] Production_line_RM values (for logistics optimization):")
            rm_values = bom_inbound_df["Production_line_RM"].dropna().unique()
            for val in rm_values[:10]:  # Show first 10
                count = len(bom_inbound_df[bom_inbound_df["Production_line_RM"] == val])
                print(f"  - {val}: {count} parts")
            if len(rm_values) > 10:
                print(f"  ... and {len(rm_values) - 10} more")

    except Exception as e:
        print(f"[ERROR] {e}")
        import traceback

        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
