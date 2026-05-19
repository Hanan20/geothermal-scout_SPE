"""
================================================================
GEOTHERMAL SCOUT — Add Coordinates to Alberta Wells
================================================================
WHAT THIS SCRIPT DOES:
    Reads the Well Log File Tracking Excel sheet
    Converts Alberta DLS Well IDs to latitude and longitude
    Merges coordinates into your extracted LAS data
    Saves a new enriched CSV ready for ML model input

WHAT IS THE DLS SYSTEM:
    DLS = Dominion Land Survey
    Alberta uses this system to identify every piece of land
    Every well ID encodes its exact location like this:
    00/07-31-001-20W4/0
        07  = LSD (Legal Subdivision) — 1 to 16
        31  = Section — 1 to 36
        001 = Township — 1 to 126
        20  = Range — 1 to 30
        W4  = West of the 4th Meridian
    From these four numbers we calculate exact lat/lon

HOW THE CONVERSION WORKS:
    Alberta's 4th Meridian sits at longitude -110.0 degrees
    Each township is 9.7km tall — about 0.0873 degrees latitude
    Each range is roughly 9.7km wide — varies by latitude
    Each section is 1/36 of a township
    Each LSD is 1/16 of a section
    We add all these up from a known base point to get coordinates

OUTPUT:
    alberta_wells_with_coordinates.csv
    Ready to upload to Databricks for ML prediction
================================================================
"""

import pandas as pd
import numpy as np
import os

# ── CONFIGURE PATHS ───────────────────────────────────────────
# Update these paths to match your computer

TRACKING_SHEET = "./Well_Log_File_Tracking.xlsx"
# Christopher's tracking sheet with Well IDs

LAS_DATA = "./las_extracted_data.csv"
# Your extracted LAS data from the previous script

OUTPUT_CSV = "./alberta_wells_with_coordinates.csv"
# Final output with coordinates added

# ── DLS COORDINATE CONVERSION ─────────────────────────────────

# Alberta base reference points
# The 4th Meridian runs at exactly -110.0 degrees longitude
# Township 1 starts at approximately 49.0 degrees latitude
# These are the official AER reference values

FOURTH_MERIDIAN_LONGITUDE = -110.0
# All Alberta wells are west of this line
# Range 1 starts here and ranges increase going west

TOWNSHIP_1_BASE_LATITUDE = 49.0
# The southern border of Alberta
# Township numbers increase going north

# Township height in degrees latitude
# Each township is approximately 9.7km tall
# At Alberta latitudes 1 degree latitude = 111.1km
# So each township = 9.7 / 111.1 = 0.08731 degrees

TOWNSHIP_HEIGHT_DEG = 9.7 / 111.1
# 0.08731 degrees per township

# LSD offsets within a section
# Each section is divided into 16 LSDs
# LSDs are numbered 1-16 in a specific pattern
# This dictionary gives the row and column offset
# for each LSD number within the section

LSD_OFFSETS = {
    # LSD: (row from south, col from west)
    # Row 0 = southern quarter, Row 3 = northern quarter
    # Col 0 = western quarter,  Col 3 = eastern quarter
     1: (0, 0),  2: (0, 1),  3: (0, 2),  4: (0, 3),
     5: (1, 3),  6: (1, 2),  7: (1, 1),  8: (1, 0),
     9: (2, 0), 10: (2, 1), 11: (2, 2), 12: (2, 3),
    13: (3, 3), 14: (3, 2), 15: (3, 1), 16: (3, 0),
}
# LSD layout within a section (viewed from above, north up):
# 16 15 14 13
# 9  10 11 12
# 8   7  6  5
# 1   2  3  4

# Section offsets within a township
# Each township has 36 sections numbered in a snake pattern
# Sections start at bottom right and snake upward

SECTION_OFFSETS = {}
# We calculate these programmatically
for sec in range(1, 37):
    # Which row of sections from south (0=south, 5=north)
    row = (sec - 1) // 6
    # Which column within that row
    col_in_row = (sec - 1) % 6
    # Sections snake: odd rows go west-to-east, even go east-to-west
    if row % 2 == 0:
        # Even row — goes right to left (east to west)
        col = 5 - col_in_row
    else:
        # Odd row — goes left to right (west to east)
        col = col_in_row
    SECTION_OFFSETS[sec] = (row, col)
# Each section is 1/6 of a township width and 1/6 of height


def parse_well_id(well_id):
    """
    Parse an Alberta DLS Well ID into its components.

    INPUT FORMAT: 00/07-31-001-20W4/0
        00   = prefix (sequence number, ignore)
        07   = LSD (Legal Subdivision) 1-16
        31   = Section 1-36
        001  = Township 1-126
        20   = Range 1-30
        W4   = West of 4th Meridian
        /0   = event sequence (ignore)

    RETURNS: dict with lsd, section, township, range
             or None if parsing fails
    """
    import re

    well_id = str(well_id).strip()

    # Pattern matches: prefix/LSD-SEC-TWP-RNG W4/event
    pattern = r'(\d{2})/(\d{2})-(\d{2})-(\d{3})-(\d{2})W4/(\d+)'
    match = re.search(pattern, well_id)

    if not match:
        return None

    return {
        'lsd':      int(match.group(2)),
        # Legal Subdivision 1-16
        'section':  int(match.group(3)),
        # Section 1-36
        'township': int(match.group(4)),
        # Township number
        'range':    int(match.group(5)),
        # Range number west of 4th meridian
    }


def dls_to_latlon(lsd, section, township, range_num):
    """
    Convert DLS components to decimal latitude and longitude.

    HOW THIS WORKS:
    We start from the 4th Meridian at -110.0 longitude
    and Township 1 at 49.0 latitude.

    We then add offsets for:
    1. Township offset (how far north)
    2. Section offset within township (row and column)
    3. LSD offset within section (quarter within quarter)

    For longitude we also account for the fact that
    degree width changes with latitude — lines of longitude
    get closer together as you go north.

    RETURNS: (latitude, longitude) as decimal degrees
    """

    # ── LATITUDE CALCULATION ──────────────────────────────────

    # Start at southern border of Alberta
    base_lat = TOWNSHIP_1_BASE_LATITUDE

    # Add full townships — how many complete townships north
    # Township 1 starts at 49.0, township 2 at 49.0873, etc
    township_lat = base_lat + (township - 1) * TOWNSHIP_HEIGHT_DEG

    # Add section offset within township
    # Each township has 6 rows of sections
    # Each row is 1/6 of township height
    if section in SECTION_OFFSETS:
        sec_row, sec_col = SECTION_OFFSETS[section]
    else:
        sec_row, sec_col = 0, 0

    section_lat_offset = sec_row * (TOWNSHIP_HEIGHT_DEG / 6)
    # Divide township height by 6 rows of sections

    # Add LSD offset within section
    # Each section has 4 rows of LSDs
    # Each LSD row is 1/4 of section height
    if lsd in LSD_OFFSETS:
        lsd_row, lsd_col = LSD_OFFSETS[lsd]
    else:
        lsd_row, lsd_col = 0, 0

    lsd_lat_offset = lsd_row * (TOWNSHIP_HEIGHT_DEG / 6 / 4)
    # Section height / 4 LSD rows

    # Add half an LSD to get the centre point of the LSD
    lsd_centre_lat = lsd_lat_offset + (TOWNSHIP_HEIGHT_DEG / 6 / 4 / 2)

    # Total latitude
    latitude = (township_lat +
                section_lat_offset +
                lsd_lat_offset +
                lsd_centre_lat)

    # ── LONGITUDE CALCULATION ─────────────────────────────────

    # Start at 4th Meridian — -110.0 degrees
    # Ranges increase going WEST so longitude becomes more negative

    # Calculate how wide one degree of longitude is at this latitude
    # At the equator 1 degree = 111.1km
    # At latitude L: 1 degree = 111.1 * cos(L) km
    lat_radians = np.radians(latitude)
    # np.radians(): converts degrees to radians for trig functions

    km_per_degree_lon = 111.1 * np.cos(lat_radians)
    # This is why Alberta townships get narrower as you go north

    # Each township is 9.7km wide
    # Convert to degrees: 9.7 / km_per_degree_lon
    township_width_deg = 9.7 / km_per_degree_lon

    # Range offset — ranges increase going west (more negative)
    range_lon_offset = (range_num - 1) * township_width_deg

    # Section offset within township
    # Each section column is 1/6 of township width
    section_lon_offset = sec_col * (township_width_deg / 6)

    # LSD offset within section
    # Each LSD column is 1/4 of section width
    lsd_lon_offset = lsd_col * (township_width_deg / 6 / 4)

    # Add half an LSD to get centre point
    lsd_centre_lon = lsd_lon_offset + (township_width_deg / 6 / 4 / 2)

    # Total longitude — subtract because we go west (negative)
    longitude = -(FOURTH_MERIDIAN_LONGITUDE * -1 +
                  range_lon_offset +
                  section_lon_offset +
                  lsd_lon_offset +
                  lsd_centre_lon)

    return round(latitude, 6), round(longitude, 6)
    # round to 6 decimal places — accurate to about 10cm


def convert_well_id_to_coordinates(well_id):
    """
    Full pipeline: well ID string → (latitude, longitude)
    Combines parsing and conversion in one function.
    """
    components = parse_well_id(well_id)

    if components is None:
        return None, None
    # Could not parse the well ID — return empty

    try:
        lat, lon = dls_to_latlon(
            components['lsd'],
            components['section'],
            components['township'],
            components['range']
        )
        return lat, lon
    except Exception as e:
        print(f"  Conversion error for {well_id}: {e}")
        return None, None


def main():
    print("=" * 65)
    print("GEOTHERMAL SCOUT — Add Coordinates to Alberta Wells")
    print("=" * 65)
    print()

    # ── STEP 1: LOAD TRACKING SHEET ───────────────────────────
    # PURPOSE: Get the Well IDs for all wells
    # The tracking sheet has the UWI / Well ID column
    # which contains the DLS location code

    print("Step 1: Loading Well Log File Tracking sheet...")
    df_tracking = pd.read_excel(TRACKING_SHEET)

    print(f"  Loaded {len(df_tracking)} wells from tracking sheet")
    print(f"  Columns: {list(df_tracking.columns)}")
    print()

    # ── STEP 2: CONVERT WELL IDs TO COORDINATES ───────────────
    # PURPOSE: Calculate lat/lon for every well in tracking sheet

    print("Step 2: Converting Well IDs to coordinates...")
    print()

    latitudes  = []
    longitudes = []

    for _, row in df_tracking.iterrows():
        well_id   = str(row['WELL ID'])
        well_name = str(row['WELL NAME'])

        lat, lon = convert_well_id_to_coordinates(well_id)

        latitudes.append(lat)
        longitudes.append(lon)

        if lat is not None:
            print(f"  {well_name:<45} → {lat:.4f}, {lon:.4f}")
        else:
            print(f"  {well_name:<45} → COULD NOT CONVERT: {well_id}")

    df_tracking['latitude']  = latitudes
    df_tracking['longitude'] = longitudes

    successful = sum(1 for l in latitudes if l is not None)
    print()
    print(f"  Successfully converted: {successful}/{len(df_tracking)} wells")
    print()

    # ── STEP 3: LOAD LAS EXTRACTED DATA ───────────────────────
    # PURPOSE: Load your 11 Alberta wells from the extraction

    print("Step 3: Loading LAS extracted data...")
    df_las = pd.read_csv(LAS_DATA)
    print(f"  Loaded {len(df_las)} wells from LAS extraction")
    print()

    # ── STEP 4: MATCH WELLS AND ADD COORDINATES ───────────────
    # PURPOSE: Match each LAS well to its coordinates
    # We match on licence number — the most reliable key
    # because licence numbers are unique per well in Alberta

    print("Step 4: Matching wells and adding coordinates...")
    print()

    # Create a lookup dictionary from tracking sheet
    # Key: licence number, Value: (latitude, longitude)
    coord_lookup = {}
    for _, row in df_tracking.iterrows():
        licence = str(row['WELL LICENCE']).strip()
        lat     = row['latitude']
        lon     = row['longitude']
        if lat is not None:
            coord_lookup[licence] = (lat, lon)

    # Also create name-based lookup as backup
    name_lookup = {}
    for _, row in df_tracking.iterrows():
        name = str(row['WELL NAME']).strip().upper()
        lat  = row['latitude']
        lon  = row['longitude']
        if lat is not None:
            name_lookup[name] = (lat, lon)

    # Add coordinates to LAS data
    matched_lats = []
    matched_lons = []
    match_method = []

    for _, row in df_las.iterrows():
        well_name = str(row.get('well_name', '')).strip()
        licence   = str(row.get('licence', '')).strip()

        lat, lon, method = None, None, 'NOT FOUND'

        # Try matching by licence number first
        if licence in coord_lookup:
            lat, lon = coord_lookup[licence]
            method = 'Matched by licence number'

        # If no licence match try partial name match
        if lat is None:
            well_upper = well_name.upper()
            for tracked_name, coords in name_lookup.items():
                # Check if key words match between names
                tracked_words = set(tracked_name.split())
                las_words     = set(well_upper.split())
                common_words  = tracked_words & las_words
                # & means intersection — words in both sets

                if len(common_words) >= 3:
                    # At least 3 words in common = likely same well
                    lat, lon = coords
                    method = f'Matched by name similarity'
                    break

        matched_lats.append(lat)
        matched_lons.append(lon)
        match_method.append(method)

        status = f"→ {lat:.4f}, {lon:.4f}" if lat else "→ NOT MATCHED"
        print(f"  {well_name:<45} {status}")
        if lat:
            print(f"    Method: {method}")

    df_las['latitude']     = matched_lats
    df_las['longitude']    = matched_lons
    df_las['coord_method'] = match_method

    
    # ── STEP 4B: FILL MISSING DEPTH FROM TRACKING SHEET ──────
    # PURPOSE: The 4 wells missing depth in LAS files
    #          have depth recorded in Christopher's tracking sheet
    # WHY: LAS files were MWD directional logs — they do not
    #      store total depth in the standard header format
    #      But the AER tracking sheet has TD for every well

    print()
    print("Step 4B: Filling missing depth from tracking sheet...")
    print()

    # Build depth lookup from tracking sheet
    # Key: licence number, Value: total depth in metres
    depth_lookup = {}
    for _, row in df_tracking.iterrows():
        licence = str(row['WELL LICENCE']).strip()
        td      = row['TD (m)']
        if pd.notna(td) and td > 0:
            depth_lookup[licence] = float(td)

    # Fill missing depths in LAS data
    filled_count = 0
    for idx, row in df_las.iterrows():
        if pd.isna(row.get('total_depth_driller_m')):
            licence = str(row.get('licence', '')).strip()
            if licence in depth_lookup:
                df_las.at[idx, 'total_depth_driller_m'] = \
                    depth_lookup[licence]
                filled_count += 1
                print(f"  Filled depth for {row['well_name']}: "
                      f"{depth_lookup[licence]}m "
                      f"(from tracking sheet)")

    print()
    print(f"  Depths filled: {filled_count} wells")

    # ── STEP 5: SHOW MATCHING SUMMARY ─────────────────────────
    matched   = sum(1 for l in matched_lats if l is not None)
    unmatched = len(df_las) - matched

    print()
    print("=" * 65)
    print("COORDINATE MATCHING SUMMARY")
    print("=" * 65)
    print(f"Total wells:        {len(df_las)}")
    print(f"Matched with coords:{matched}")
    print(f"Still missing:      {unmatched}")
    print()

    # ── STEP 6: SHOW FINAL TABLE ───────────────────────────────
    print("Final Alberta Wells with Coordinates:")
    print()

    display_cols = [
        'well_name',
        'total_depth_driller_m',
        'temp_used_degc',
        'geothermal_gradient_c_per_km',
        'latitude',
        'longitude',
        'heat_category'
    ]
    display_cols = [c for c in display_cols if c in df_las.columns]

    print(df_las[display_cols].to_string(index=False))

    # ── STEP 7: SAVE OUTPUT ───────────────────────────────────
    df_las.to_csv(OUTPUT_CSV, index=False)

    print()
    print("=" * 65)
    print("SAVED SUCCESSFULLY")
    print("=" * 65)
    print(f"Output: {OUTPUT_CSV}")
    print()
    print("This file is ready to upload to Databricks")
    print("for the ML model coordinate input")


if __name__ == "__main__":
    main()