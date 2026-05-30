"""
Merge LT Sheet Data & Generate KML Files for Pole Paths
========================================================
This script performs two tasks:
1. Merges all 'LT' sheet data from Excel files in the Input folder into one
   consolidated Excel file, adding a 'Feeder Name' column.
2. Generates per-TC KML files (organized by feeder) for Google Earth,
   showing transformer pins, pole pins, and connecting lines.

Usage:
    python merge_and_kml.py
"""

import os
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import simplekml

# ──────────────────────────────────────────────────────────────────────
# Configuration
# ──────────────────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR = os.path.join(BASE_DIR, "Input Files")
OUTPUT_DIR = os.path.join(BASE_DIR, "Output")
KML_DIR = os.path.join(OUTPUT_DIR, "KML_Files")
MERGED_FILE = os.path.join(OUTPUT_DIR, "Merged_LT_Data.xlsx")

# Files to skip (no proper LT/HT sheets)
SKIP_FILES = {
    "Bandhadi (NEW).xlsx",
    "RADHEY_JGY-NEW.xlsx",
    "Satluj (NEW).xlsx",
    "NAVKAR JGY.xlsx",
}

# Normalized column order for merged output
NORMALIZED_COLUMNS = [
    "Feeder Name",
    "Source LT Ref ID",
    "Destination LT Ref ID",
    "Source Latitude",
    "Source Longitude",
    "Span Length",
    "location",
    "HT Ref ID",
    "Circuit Name",
    "Phase",
]


def read_lt_sheet(filepath, feeder_name):
    """
    Read the LT sheet from an Excel file and return normalized rows.
    Handles two variants:
      - Standard (11 cols): Source LT Ref ID, Destination LT Ref ID, Source Latitude,
        Source Longitude, Span Length, LT Cummulitive Length, HT Cummulitive Length,
        location, HT Ref ID, Circuit Name, Phase
      - Extended (12 cols, BANIYARI): Sr No., Source LT Ref ID, Destination LT Ref ID,
        Source Latitude, Source Longitude, Destination Latitude, Destination Longitude,
        Span Length, Location, HT Ref ID, Circuit Name, Phase
    """
    wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    if "LT" not in wb.sheetnames:
        wb.close()
        return []

    ws = wb["LT"]
    rows = []
    headers = None

    for row_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
        if row_idx == 1:
            # Parse headers (case-insensitive matching)
            headers = [str(h).strip() if h else "" for h in row]
            # Build column index map (lowercase for matching)
            col_map = {}
            for i, h in enumerate(headers):
                col_map[h.lower()] = i
            continue

        if headers is None:
            continue

        # Skip completely empty rows
        if all(c is None or str(c).strip() == "" for c in row):
            continue

        # Extract values by column name (case-insensitive)
        def get_val(name):
            idx = col_map.get(name.lower())
            if idx is not None and idx < len(row):
                return row[idx]
            return None

        normalized_row = {
            "Feeder Name": feeder_name,
            "Source LT Ref ID": get_val("Source LT Ref ID"),
            "Destination LT Ref ID": get_val("Destination LT Ref ID"),
            "Source Latitude": get_val("Source Latitude"),
            "Source Longitude": get_val("Source Longitude"),
            "Span Length": get_val("Span Length"),
            "location": get_val("location"),
            "HT Ref ID": get_val("HT Ref ID"),
            "Circuit Name": get_val("Circuit Name"),
            "Phase": get_val("Phase"),
        }

        # Skip rows without essential data
        if normalized_row["Source LT Ref ID"] is None:
            continue

        rows.append(normalized_row)

    wb.close()
    return rows


def read_ht_sheet(filepath):
    """
    Read the HT sheet and return a dict mapping Source HT Ref ID -> {lat, lon, location}.
    This gives us the TC (Transformer) coordinates.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    if "HT" not in wb.sheetnames:
        wb.close()
        return {}

    ws = wb["HT"]
    tc_map = {}
    headers = None

    for row_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
        if row_idx == 1:
            headers = [str(h).strip() if h else "" for h in row]
            col_map = {}
            for i, h in enumerate(headers):
                col_map[h.lower()] = i
            continue

        if headers is None:
            continue

        if all(c is None or str(c).strip() == "" for c in row):
            continue

        def get_val(name):
            idx = col_map.get(name.lower())
            if idx is not None and idx < len(row):
                return row[idx]
            return None

        src_ht = get_val("Source HT Ref ID")
        if src_ht is None:
            continue

        src_ht_str = str(src_ht).strip()
        if src_ht_str == "":
            continue

        lat = get_val("Source Latitude")
        lon = get_val("Source Longitude")
        location = get_val("location")

        if lat is not None and lon is not None:
            try:
                tc_map[src_ht_str] = {
                    "lat": float(lat),
                    "lon": float(lon),
                    "location": str(location) if location else "",
                }
            except (ValueError, TypeError):
                pass

    wb.close()
    return tc_map


def save_merged_excel(all_rows, output_path):
    """
    Save merged LT data to a formatted Excel file.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Merged LT Data"

    # ── Header styling ──
    header_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    # Write headers
    for col_idx, col_name in enumerate(NORMALIZED_COLUMNS, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    # Write data rows
    data_font = Font(name="Calibri", size=10)
    data_alignment = Alignment(horizontal="center", vertical="center")

    # Alternating row colors
    fill_even = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
    fill_odd = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    for row_idx, row_data in enumerate(all_rows, 2):
        fill = fill_even if row_idx % 2 == 0 else fill_odd
        for col_idx, col_name in enumerate(NORMALIZED_COLUMNS, 1):
            value = row_data.get(col_name, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = data_font
            cell.alignment = data_alignment
            cell.border = thin_border
            cell.fill = fill

    # Auto-adjust column widths
    for col_idx, col_name in enumerate(NORMALIZED_COLUMNS, 1):
        max_width = len(col_name) + 4
        for row_idx in range(2, min(len(all_rows) + 2, 100)):  # sample first 100 rows
            cell_val = str(ws.cell(row=row_idx, column=col_idx).value or "")
            max_width = max(max_width, len(cell_val) + 2)
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = min(max_width, 30)

    # Freeze top row
    ws.freeze_panes = "A2"

    # Add auto-filter
    ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(NORMALIZED_COLUMNS))}1"

    wb.save(output_path)
    wb.close()
    print(f"  Merged Excel saved: {output_path}")
    print(f"     Total rows: {len(all_rows)}")


def generate_kml_for_tc(tc_id, tc_info, lt_rows, output_path, feeder_name):
    """
    Generate a KML file for a single TC showing:
    - TC placemark (distinct red icon)
    - Pole placemarks (blue pins, labeled with location)
    - Connecting lines between poles
    - Line from first pole to TC
    """
    kml = simplekml.Kml(name=f"TC {tc_id} - {feeder_name}")

    # ── Define styles ──
    # TC style: large red square icon
    tc_style = simplekml.Style()
    tc_style.iconstyle.icon.href = "http://maps.google.com/mapfiles/kml/paddle/red-square.png"
    tc_style.iconstyle.scale = 1.5
    tc_style.iconstyle.color = simplekml.Color.red
    tc_style.labelstyle.scale = 1.2
    tc_style.labelstyle.color = simplekml.Color.white

    # Pole style: blue circle pin
    pole_style = simplekml.Style()
    pole_style.iconstyle.icon.href = "http://maps.google.com/mapfiles/kml/paddle/blu-circle.png"
    pole_style.iconstyle.scale = 0.9
    pole_style.labelstyle.scale = 0.9
    pole_style.labelstyle.color = simplekml.Color.white

    # Line style: green connecting lines
    line_style = simplekml.Style()
    line_style.linestyle.color = simplekml.Color.green
    line_style.linestyle.width = 3

    # TC connection line style: yellow
    tc_line_style = simplekml.Style()
    tc_line_style.linestyle.color = simplekml.Color.yellow
    tc_line_style.linestyle.width = 3

    # ── Create folders in KML ──
    tc_folder = kml.newfolder(name=f"TC - {tc_id}")
    poles_folder = kml.newfolder(name="Poles")
    lines_folder = kml.newfolder(name="Connections")

    # ── Add TC Placemark ──
    if tc_info:
        tc_pnt = tc_folder.newpoint(
            name=f"TC-{tc_id} (Loc: {tc_info['location']})",
            description=(
                f"Transformer Center (TC)\n"
                f"HT Ref ID: {tc_id}\n"
                f"Location: {tc_info['location']}\n"
                f"Feeder: {feeder_name}\n"
                f"Latitude: {tc_info['lat']}\n"
                f"Longitude: {tc_info['lon']}"
            ),
            coords=[(tc_info["lon"], tc_info["lat"])],
        )
        tc_pnt.style = tc_style

    # ── Build lookup of Source LT Ref ID -> row data ──
    # This helps us find coordinates when connecting poles
    source_lookup = {}
    for row in lt_rows:
        src_id = str(row["Source LT Ref ID"]).strip()
        try:
            lat = float(row["Source Latitude"])
            lon = float(row["Source Longitude"])
        except (ValueError, TypeError):
            continue
        source_lookup[src_id] = {
            "lat": lat,
            "lon": lon,
            "location": str(row.get("location", "")),
            "destination": str(row.get("Destination LT Ref ID", "")).strip()
                if row.get("Destination LT Ref ID") else None,
            "circuit": str(row.get("Circuit Name", "")),
            "span": row.get("Span Length", ""),
        }

    # ── Add Pole Placemarks ──
    for src_id, info in source_lookup.items():
        pole_pnt = poles_folder.newpoint(
            name=f"{info['location']}",
            description=(
                f"Pole Location\n"
                f"LT Ref ID: {src_id}\n"
                f"Location: {info['location']}\n"
                f"Circuit: {info['circuit']}\n"
                f"Feeder: {feeder_name}\n"
                f"Latitude: {info['lat']}\n"
                f"Longitude: {info['lon']}"
            ),
            coords=[(info["lon"], info["lat"])],
        )
        pole_pnt.style = pole_style

    # ── Add Connecting Lines ──
    for src_id, info in source_lookup.items():
        dest_id = info["destination"]

        # Check if this pole connects directly to the TC
        # Two patterns: (1) empty destination (standard format)
        #               (2) destination = TC Ref ID (BANIYARI format)
        is_tc_connection = (
            not dest_id
            or dest_id == "None"
            or dest_id == ""
            or dest_id == tc_id
        )

        if not is_tc_connection and dest_id in source_lookup:
            # Connect this pole to its destination pole
            dest_info = source_lookup[dest_id]
            line = lines_folder.newlinestring(
                name=f"{info['location']} → {dest_info['location']}",
                description=(
                    f"Pole Connection\n"
                    f"From: {src_id} (Loc: {info['location']})\n"
                    f"To: {dest_id} (Loc: {dest_info['location']})\n"
                    f"Span Length: {info['span']}"
                ),
                coords=[
                    (info["lon"], info["lat"]),
                    (dest_info["lon"], dest_info["lat"]),
                ],
            )
            line.style = line_style

        elif is_tc_connection:
            # This is the first pole (closest to TC) — connect to TC
            if tc_info:
                line = lines_folder.newlinestring(
                    name=f"{info['location']} → TC-{tc_id}",
                    description=(
                        f"Pole to TC Connection\n"
                        f"From: {src_id} (Loc: {info['location']})\n"
                        f"To: TC-{tc_id} (Loc: {tc_info['location']})\n"
                        f"Span Length: {info['span']}"
                    ),
                    coords=[
                        (info["lon"], info["lat"]),
                        (tc_info["lon"], tc_info["lat"]),
                    ],
                )
                line.style = tc_line_style

        else:
            # dest_id exists but is not in our source_lookup and is not TC
            # This is a cross-reference to a pole from another circuit
            # that we don't have coordinates for in this TC's dataset
            pass

    kml.save(output_path)


def main():
    print("=" * 65)
    print("  Merge LT Data & Generate KML Files for Pole Paths")
    print("=" * 65)

    # Create output directories
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    os.makedirs(KML_DIR, exist_ok=True)

    # ── Get list of valid Excel files ──
    excel_files = []
    for fname in sorted(os.listdir(INPUT_DIR)):
        if fname.startswith("~$"):
            continue
        if not fname.endswith(".xlsx"):
            continue
        if fname in SKIP_FILES:
            print(f"  Skipping: {fname}")
            continue
        excel_files.append(fname)

    print(f"\nFound {len(excel_files)} valid Excel files to process.\n")

    # ══════════════════════════════════════════════════════════════════
    # TASK 1: Merge all LT data
    # ══════════════════════════════════════════════════════════════════
    print("-" * 65)
    print("  TASK 1: Merging LT Sheet Data")
    print("-" * 65)

    all_lt_rows = []
    all_tc_maps = {}  # feeder_name -> {tc_id -> {lat, lon, location}}

    for fname in excel_files:
        feeder_name = os.path.splitext(fname)[0]
        filepath = os.path.join(INPUT_DIR, fname)

        # Read LT data
        lt_rows = read_lt_sheet(filepath, feeder_name)
        print(f"  {fname}: {len(lt_rows)} LT rows")
        all_lt_rows.extend(lt_rows)

        # Read HT data (for TC locations)
        tc_map = read_ht_sheet(filepath)
        if tc_map:
            all_tc_maps[feeder_name] = tc_map
            print(f"     -- {len(tc_map)} TCs found in HT sheet")

    # Save merged Excel
    print(f"\n  Saving merged data...")
    save_merged_excel(all_lt_rows, MERGED_FILE)

    # ══════════════════════════════════════════════════════════════════
    # TASK 2: Generate KML files per TC, organized by feeder
    # ══════════════════════════════════════════════════════════════════
    print("\n" + "-" * 65)
    print("  TASK 2: Generating KML Files")
    print("-" * 65)

    # Group LT rows by feeder and then by TC (HT Ref ID)
    # Structure: {feeder_name: {tc_id: [rows]}}
    feeder_tc_groups = {}
    for row in all_lt_rows:
        feeder = row["Feeder Name"]
        tc_id = str(row["HT Ref ID"]).strip() if row["HT Ref ID"] else None
        if not tc_id:
            continue
        if feeder not in feeder_tc_groups:
            feeder_tc_groups[feeder] = {}
        if tc_id not in feeder_tc_groups[feeder]:
            feeder_tc_groups[feeder][tc_id] = []
        feeder_tc_groups[feeder][tc_id].append(row)

    total_kml = 0
    for feeder_name, tc_groups in sorted(feeder_tc_groups.items()):
        # Create feeder-specific KML folder
        feeder_kml_dir = os.path.join(KML_DIR, feeder_name)
        os.makedirs(feeder_kml_dir, exist_ok=True)

        tc_map = all_tc_maps.get(feeder_name, {})
        print(f"\n  Feeder: {feeder_name} ({len(tc_groups)} TCs)")

        for tc_id, lt_rows in sorted(tc_groups.items()):
            tc_info = tc_map.get(tc_id)

            kml_filename = f"TC_{tc_id}.kml"
            kml_path = os.path.join(feeder_kml_dir, kml_filename)

            generate_kml_for_tc(tc_id, tc_info, lt_rows, kml_path, feeder_name)
            total_kml += 1

            tc_loc = tc_info["location"] if tc_info else "N/A"
            print(f"     {kml_filename} ({len(lt_rows)} poles, TC loc: {tc_loc})")

    # ── Summary ──
    print("\n" + "=" * 65)
    print("  SUMMARY")
    print("=" * 65)
    print(f"  Total LT rows merged: {len(all_lt_rows)}")
    print(f"  Merged Excel: {MERGED_FILE}")
    print(f"  Total KML files generated: {total_kml}")
    print(f"  KML output directory: {KML_DIR}")
    print(f"\n  All done! Open KML files in Google Earth to view paths.")
    print("=" * 65)


if __name__ == "__main__":
    main()
