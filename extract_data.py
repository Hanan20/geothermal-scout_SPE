"""
================================================================
GEOTHERMAL SCOUT — Data Extraction Pipeline
================================================================
WHAT THIS SCRIPT DOES:
    Reads all LAS well log files from your folder structure
    Extracts key fields from each file header
    Saves everything into one clean CSV and Excel file
    One row per well — ready for machine learning

HOW TO RUN:
    1. Make sure lasio, pandas, openpyxl are installed
       pip install lasio pandas openpyxl
    2. Update the LAS_FOLDER path below to match your computer
    3. Run: python extract_data.py
    4. Check the output files in your folder

WHAT IS A LAS FILE:
    A plain text file containing well log data
    The header section at the top contains well information
    like name, depth, and temperature
    The data section starts with ~A and contains
    depth-by-depth measurements going down the well
    We only read the header — not the data section

OUTPUT:
    las_extracted_data.csv   — for Databricks and analysis
    las_extracted_data.xlsx  — for Excel and Google Sheets
================================================================
"""

import os
import re
import glob
import pandas as pd
import warnings
warnings.filterwarnings("ignore")


# ================================================================
# CONFIGURATION — UPDATE THESE PATHS TO MATCH YOUR COMPUTER
# ================================================================

# Windows example:
# LAS_FOLDER = "C:/Users/Hanan/Downloads/geothermal_scout/well_data_LAS_files"

# Mac example:
# LAS_FOLDER = "/Users/Hanan/Downloads/geothermal_scout/well_data_LAS_files"

LAS_FOLDER  = "./well_data_LAS_files"
# ./ means look in the same folder as this script
# Change this if your LAS files are somewhere else

OUTPUT_CSV  = "./las_extracted_data.csv"
OUTPUT_XLSX = "./las_extracted_data.xlsx"

# ================================================================


# ================================================================
# FIELD MAP
# ================================================================
# This dictionary maps LAS header codes to our column names
# A mnemonic is the short code used in LAS files
# Example: WELL = well name, TDD = total depth driller
# We list multiple possible codes for the same field
# because different companies use different codes
# for the same piece of information

FIELD_MAP = {

    # ── WELL IDENTITY ─────────────────────────────────────────
    'WELL': 'well_name',
    'WN':   'well_name',
    # WELL or WN both mean the well name
    # Example value: "CNRES REAGAN 7-31-1-20"

    'UWI':  'uwi',
    'CMT2': 'uwi',
    # UWI = Unique Well Identifier
    # Like a social insurance number for a well
    # Example value: "100/07-31-001-20W4/00"

    'LIC':  'licence',
    'CMT4': 'licence',
    # Well licence number from the AER
    # Example value: "227172"

    'COMP': 'company',
    'CN':   'company',
    # Operating company that drilled the well
    # Example value: "CANADIAN NATURAL RESOURCES LTD"

    'FLD':  'field',
    'FN':   'field',
    # Oil field name
    # Example value: "REAGAN"

    'LOC':  'location',
    # Surface location description

    'DATE': 'log_date',
    # Date the well log was run

    # ── DEPTH FIELDS ──────────────────────────────────────────
    'STRT': 'depth_start_m',
    # Starting depth of the log in metres
    # Usually close to surface — where logging began

    'STOP': 'depth_stop_m',
    # Ending depth of the log in metres
    # Usually close to total depth

    'TDD':  'total_depth_driller_m',
    # Total depth as measured by the driller
    # Most reliable depth measurement
    # Example value: 1121.0

    'TDL':  'total_depth_logger_m',
    # Total depth as measured by the logger
    # Slightly different from driller measurement
    # We use driller depth as primary

    # ── TEMPERATURE FIELDS ────────────────────────────────────
    # Temperature priority: BHT > MRT > TMAX
    # BHT is most accurate — measured directly at bottom
    # MRT is backup — maximum temperature recorded during logging
    # TMAX is last resort — another temperature field name

    'BHT':  'bht_degc',
    'BHTM': 'bht_degc',
    # Bottom Hole Temperature in degrees Celsius
    # Most accurate temperature — measured at the bottom
    # of the well after drilling stops
    # Example value: 33.0

    'MRT':  'mrt_degc',
    'MRT1': 'mrt_degc',
    # Maximum Recorded Temperature during logging
    # Good backup when BHT is not available
    # Christopher found this in several wells

    'TMAX': 'tmax_degc',
    # Another temperature field name used by some companies
    # Third priority

    'MRTD': 'depth_of_max_temp_m',
    # Depth at which the maximum temperature was recorded
    # Useful for validating temperature measurements

    'SFT':  'surface_temp_degc',
    # Mean annual surface temperature
    # Used in gradient calculation:
    # gradient = (BHT - surface_temp) / (depth / 1000)

    'TGRD': 'temp_gradient_c_per_km',
    # Pre-calculated gradient if available in the file
    # Not always present — we calculate it ourselves
    # if this field is missing

    # ── CASING FIELDS ─────────────────────────────────────────
    # Daniel confirmed casing is important for screening
    # It tells us if the well can handle geothermal temperatures

    'CSIZ': 'casing_size_mm',
    'CSGS': 'casing_size_mm',
    # Casing diameter in millimetres
    # Larger casing = better for geothermal fluid flow
    # Example value: 114.3

    'CBDR': 'casing_bottom_m',
    'CSGD': 'casing_bottom_m',
    # Depth to the bottom of the casing in metres
    # Tells us how deep the steel pipe goes

    'CSGW': 'casing_weight_kg_m',
    # Casing weight per metre in kg
    # Heavier casing = stronger = better for high temperatures

    # ── ELEVATION FIELDS ──────────────────────────────────────
    'EKB':  'elevation_kb_m',
    # Kelly Bushing elevation above sea level
    # Reference point for all depth measurements

    'EGL':  'elevation_gl_m',
    'EPD':  'elevation_gl_m',
    # Ground Level elevation above sea level
}

# Fields that must be stored as numbers not text
NUMERIC_FIELDS = {
    'depth_start_m', 'depth_stop_m',
    'total_depth_driller_m', 'total_depth_logger_m',
    'bht_degc', 'mrt_degc', 'tmax_degc',
    'depth_of_max_temp_m', 'surface_temp_degc',
    'temp_gradient_c_per_km',
    'casing_size_mm', 'casing_bottom_m', 'casing_weight_kg_m',
    'elevation_kb_m', 'elevation_gl_m'
}

# These values mean NO DATA in LAS files
# They look like numbers but actually mean empty
# We must treat them as null not as real measurements
NULL_VALUES = {-999.25, -9999.0, -999.0, 9999.0}

# ================================================================


def parse_las_header(filepath):
    """
    Read one LAS file and extract all key fields
    from its header section.

    HOW IT WORKS:
    LAS files are divided into sections marked by ~ characters
    ~W = Well information section — has name depth temp etc
    ~C = Curve section — lists what data columns exist
    ~A = Data section — the actual numbers going down the well

    We read line by line and stop at ~A
    We only need the header — not the depth-by-depth data

    Each header line looks like this:
    MNEM.UNIT    VALUE    :description

    Example:
    WELL .       CNRES REAGAN 7-31    :Well Name
    TDD  .M      1121.0               :Total Depth Driller
    BHT  .DEGC   33.0                 :Bottom Hole Temperature

    We extract MNEM and VALUE from each line
    """

    # Start with all fields empty for this well
    result = {col: None for col in set(FIELD_MAP.values())}
    result['file_name']   = os.path.basename(filepath)
    result['folder_name'] = os.path.basename(
                                os.path.dirname(filepath))
    result['parse_error'] = None

    try:
        with open(filepath, 'r',
                  encoding='latin-1',
                  errors='replace') as fh:
            # encoding='latin-1': handles old character sets
            # errors='replace': if unreadable character found
            #                   replace with ? instead of crashing

            for line in fh:
                line = line.strip()
                # .strip(): removes spaces and newlines
                #           from start and end of line

                # Stop reading when we hit the data section
                # Everything after ~A is depth measurements
                # We do not need that — only the header
                if line.startswith('~A') or \
                   line.startswith('~a'):
                    break

                # Skip blank lines and comment lines
                # Comment lines start with #
                if line.startswith('#') or not line:
                    continue

                # Parse each header line
                # Format: MNEM.UNIT    VALUE    :description
                # re.match tries to find this pattern
                match = re.match(
                    r'^([A-Za-z0-9_]+)\s*\.'
                    r'([^\s]*)\s+(.*?)\s*:(.*)',
                    line
                )
                # r'^': start of line
                # ([A-Za-z0-9_]+): capture the mnemonic
                # \s*\.: skip spaces and the dot
                # ([^\s]*): capture the unit
                # \s+: skip spaces
                # (.*?): capture the value
                # \s*:(.*): skip to description

                if not match:
                    continue
                # If line does not match the pattern skip it

                mnem  = match.group(1).strip().upper()
                # group(1): the mnemonic — e.g. "BHT"
                # .strip(): remove extra spaces
                # .upper(): convert to uppercase
                #           so "bht" matches "BHT"

                value = match.group(3).strip()
                # group(3): the value — e.g. "33.0"

                # Check if this mnemonic is one we care about
                target = FIELD_MAP.get(mnem)
                # FIELD_MAP.get(mnem): looks up the mnemonic
                # Returns our column name if found
                # Returns None if not in our map

                if not target:
                    continue
                # If mnemonic not in our map skip this line
                # We only want the fields we defined above

                # First value wins — do not overwrite
                # Some LAS files repeat mnemonics
                # We keep the first occurrence
                if result[target] is not None:
                    continue

                # Skip empty or placeholder text values
                if not value or value in [
                    '', 'N/A', 'NA', 'UNKNOWN', 'UNK', '--'
                ]:
                    continue

                # Store the value in the correct format
                if target in NUMERIC_FIELDS:
                    # This field should be a number
                    try:
                        num = float(value.split()[0])
                        # float(): convert text to decimal number
                        # .split()[0]: take first word only
                        # handles cases like "1121.0 M"
                        # where unit is attached to value

                        if num not in NULL_VALUES:
                            result[target] = num
                        # Only store if not a null sentinel value
                        # -999.25 means no data in LAS format

                    except (ValueError, IndexError):
                        pass
                        # If conversion fails leave as None
                        # Better to have null than wrong number
                else:
                    # Store as text
                    result[target] = value

    except Exception as e:
        result['parse_error'] = str(e)
        # If anything goes wrong record the error
        # and continue to next file instead of crashing

    return result


def pick_best_temperature(record):
    """
    Choose the best available temperature value.

    PRIORITY ORDER — most accurate to least accurate:
    1. BHT  — Bottom Hole Temperature
               Measured directly at the bottom of the well
               Most accurate because it is a direct measurement

    2. MRT  — Maximum Recorded Temperature
               The highest temperature seen during logging
               Good backup — slightly less accurate than BHT
               because logging disturbs the natural temperature

    3. TMAX — Another temperature field
               Used by some companies instead of BHT or MRT
               Last resort

    WHY THIS MATTERS:
    Different companies recorded temperature differently
    We need ONE consistent temperature column for our model
    This function picks the best available value
    and records where it came from — data traceability
    """

    if record.get('bht_degc') is not None:
        record['temp_used_degc'] = record['bht_degc']
        record['temp_source']    = 'BHT — bottom hole temperature'

    elif record.get('mrt_degc') is not None:
        record['temp_used_degc'] = record['mrt_degc']
        record['temp_source']    = 'MRT — maximum recorded temperature'

    elif record.get('tmax_degc') is not None:
        record['temp_used_degc'] = record['tmax_degc']
        record['temp_source']    = 'TMAX'

    else:
        record['temp_used_degc'] = None
        record['temp_source']    = 'MISSING — needs ML prediction'
        # These are the wells where the ML model will
        # predict the gradient instead

    return record


def calculate_gradient(record):
    """
    Calculate geothermal gradient for this well.

    FORMULA:
        gradient (°C/km) = (temp - surface_temp) / (depth / 1000)

    EXAMPLE:
        Well depth:          1,121 metres
        Bottom hole temp:    33°C
        Surface temp:        4°C (Alberta default)

        gradient = (33 - 4) / (1121 / 1000)
                 = 29 / 1.121
                 = 25.9°C/km

    WHY 4°C SURFACE TEMPERATURE:
        This is the mean annual ground temperature for
        Township 1-25 in southern Alberta
        From Environment Canada climate normals
        If the LAS file has its own surface temperature
        we use that instead — it is more accurate

    WHY DIVIDE DEPTH BY 1000:
        Depth is in metres, gradient is per kilometre
        1000 metres = 1 kilometre
        So we convert metres to kilometres first
    """

    temp  = record.get('temp_used_degc')
    depth = (record.get('total_depth_driller_m') or
             record.get('total_depth_logger_m'))
    # Use driller depth first, logger depth as backup

    surf  = record.get('surface_temp_degc') or 4.0
    # Use LAS surface temp if available
    # Otherwise use Alberta regional default of 4°C

    record['surface_temp_used_degc'] = surf
    # Record which surface temperature we used
    # Important for transparency and validation

    if temp is not None and depth is not None and depth > 0:
        gradient = round(
            (temp - surf) / (depth / 1000),
            2
        )
        # round(value, 2): round to 2 decimal places
        # Example: 25.8734 becomes 25.87

        record['geothermal_gradient_c_per_km'] = gradient

    else:
        record['geothermal_gradient_c_per_km'] = None
        # Cannot calculate without both temperature and depth

    return record


def assign_heat_category(record):
    """
    Classify each well by its geothermal heat potential.

    CATEGORIES — based on industry thresholds:
    Below 50°C   → GSHP / Ground Source Heat Pump
                   Very low grade — only useful for heating
                   small buildings using heat pump technology

    50 to 80°C   → Direct Heat
                   Medium grade — can heat buildings directly
                   without a heat pump
                   Good for district heating systems

    80 to 120°C  → ORC Electricity
                   Good grade — can generate electricity
                   using Organic Rankine Cycle turbines

    Above 120°C  → High Grade
                   Excellent — steam turbine electricity
                   Very rare in Alberta shallow wells

    Eavor benchmark: ~160°C at 4,500m = economic threshold
    for closed-loop geothermal electricity generation
    (Daniel Ayala Rivas, Eavor Technologies, Feb 23 2026)
    """

    temp = record.get('temp_used_degc')

    if temp is None:
        record['heat_category'] = 'Unknown — needs ML prediction'
    elif temp < 50:
        record['heat_category'] = 'GSHP / Direct Use (low grade)'
    elif temp < 80:
        record['heat_category'] = 'Direct Heat (medium grade)'
    elif temp < 120:
        record['heat_category'] = 'ORC Electricity (good grade)'
    else:
        record['heat_category'] = 'High Grade / Steam (excellent)'

    return record


def main():
    """
    Main function — runs the entire extraction pipeline.
    Finds all LAS files, extracts data, saves results.
    """

    print("=" * 65)
    print("GEOTHERMAL SCOUT — LAS File Extraction Pipeline")
    print("=" * 65)
    print()

    # ── FIND ALL LAS FILES ────────────────────────────────────
    # glob.glob searches for files matching a pattern
    # ** means search all subfolders recursively
    # *.las matches any file ending in .las
    # recursive=True enables the ** pattern

    files  = glob.glob(
        os.path.join(LAS_FOLDER, '**', '*.las'),
        recursive=True
    )
    files += glob.glob(
        os.path.join(LAS_FOLDER, '**', '*.LAS'),
        recursive=True
    )
    # Search for both lowercase and uppercase extensions
    # Some operating systems create .LAS some create .las

    files = sorted(set(files))
    # set(): removes any duplicates
    # sorted(): alphabetical order for consistent processing

    if not files:
        print(f"ERROR: No LAS files found in: {LAS_FOLDER}")
        print()
        print("Please check:")
        print("  1. LAS_FOLDER path at top of script is correct")
        print("  2. Your LAS files are in that folder")
        print("  3. Files end in .las or .LAS")
        return None

    print(f"Found {len(files)} LAS files")
    print(f"Processing each file...\n")

    # ── PROCESS EACH FILE ─────────────────────────────────────
    records = []

    for i, filepath in enumerate(files, 1):
        fname = os.path.basename(filepath)
        folder = os.path.basename(os.path.dirname(filepath))

        print(f"  [{i:2}/{len(files)}] Reading: {fname}")
        # {i:2}: right-align the number in 2 characters
        # So [1] becomes [ 1] — looks cleaner

        # Extract fields from header
        record = parse_las_header(filepath)

        # Apply our three processing functions
        record = pick_best_temperature(record)
        record = calculate_gradient(record)
        record = assign_heat_category(record)

        records.append(record)

    print()
    print(f"All {len(files)} files processed")

    # ── BUILD DATAFRAME ───────────────────────────────────────
    df_raw = pd.DataFrame(records)
    # pd.DataFrame(): converts our list of dictionaries
    # into a pandas table — one row per LAS file

    # ── DEDUPLICATE BY WELL ───────────────────────────────────
    # Multiple LAS files can exist for the same well
    # Example: main log and repeat log
    # We want ONE row per well — the best available data
    # Strategy: score each row by how much data it has
    #           keep the row with the highest score per well

    df_raw['data_score'] = (
        df_raw['temp_used_degc'].notna().astype(int) +
        df_raw['total_depth_driller_m'].notna().astype(int) +
        df_raw['casing_size_mm'].notna().astype(int)
    )
    # .notna(): True if value exists, False if null
    # .astype(int): True=1, False=0
    # Sum: 0, 1, 2, or 3 — higher = more data available

    df_raw = df_raw.sort_values('data_score', ascending=False)
    # Sort so rows with most data come first

    df = df_raw.drop_duplicates(
        subset='folder_name',
        keep='first'
    )
    # drop_duplicates(): keep only one row per well folder
    # subset='folder_name': group by well folder name
    # keep='first': keep the first row (highest data score)
    # Result: one row per unique well

    df = df.drop(columns=['data_score'])
    # Remove the helper column we used for scoring
    # It was only needed for deduplication

    df = df.reset_index(drop=True)
    # reset_index(): renumber rows from 0 after deduplication
    # drop=True: do not keep old index as a column

    # ── FINAL COLUMN ORDER ────────────────────────────────────
    final_columns = [
        'folder_name', 'file_name',
        'well_name', 'uwi', 'licence', 'company',
        'field', 'location', 'log_date',
        'total_depth_driller_m', 'total_depth_logger_m',
        'depth_start_m', 'depth_stop_m',
        'bht_degc', 'mrt_degc', 'tmax_degc',
        'temp_used_degc', 'temp_source',
        'surface_temp_degc', 'surface_temp_used_degc',
        'geothermal_gradient_c_per_km',
        'temp_gradient_c_per_km',
        'depth_of_max_temp_m',
        'casing_size_mm', 'casing_bottom_m',
        'casing_weight_kg_m',
        'elevation_kb_m', 'elevation_gl_m',
        'heat_category', 'parse_error'
    ]

    # Keep only columns that actually exist in the data
    final_columns = [c for c in final_columns
                     if c in df.columns]
    df = df[final_columns]

    # ── SAVE OUTPUTS ──────────────────────────────────────────
    df.to_csv(OUTPUT_CSV, index=False)
    # to_csv(): saves as comma-separated values file
    # index=False: do not include row numbers in the file

    df.to_excel(OUTPUT_XLSX, index=False)
    # to_excel(): saves as Excel file
    # Requires openpyxl library to be installed

    # ── PRINT SUMMARY ─────────────────────────────────────────
    print()
    print("=" * 65)
    print("EXTRACTION COMPLETE")
    print("=" * 65)
    print(f"Unique wells extracted:  {len(df)}")
    print(f"Has temperature data:    "
          f"{df['temp_used_degc'].notna().sum()} wells")
    print(f"Missing temperature:     "
          f"{df['temp_used_degc'].isna().sum()} wells"
          f" — ML model will predict these")
    print(f"Gradient calculated:     "
          f"{df['geothermal_gradient_c_per_km'].notna().sum()}"
          f" wells")
    print(f"Parse errors:            "
          f"{df['parse_error'].notna().sum()} files")
    print()
    print("Temperature source breakdown:")
    print(df['temp_source'].value_counts().to_string())
    print()
    print("Heat category breakdown:")
    print(df['heat_category'].value_counts().to_string())
    print()
    print("Well summary table:")
    summary_cols = [
        'well_name',
        'total_depth_driller_m',
        'temp_used_degc',
        'temp_source',
        'geothermal_gradient_c_per_km',
        'heat_category'
    ]
    summary_cols = [c for c in summary_cols if c in df.columns]
    print(df[summary_cols].to_string(index=False))
    print()
    print(f"Output files saved:")
    print(f"  CSV  → {OUTPUT_CSV}")
    print(f"  XLSX → {OUTPUT_XLSX}")

    return df


# ── RUN THE PIPELINE ──────────────────────────────────────────
if __name__ == "__main__":
    # __name__ == "__main__" means:
    # only run main() when this script is run directly
    # not when it is imported by another script

    df = main()