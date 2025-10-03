#!/usr/bin/env python3
"""
NORF Data Pipeline Orchestrator

This script orchestrates the complete data pipeline:
1. Download the latest institutional customer data from VFF website (main.py)
2. Process and map the data to standardized format (map_improved.py)

USAGE:
    python orchestrator.py

CONFIGURATION:
    - Downloader settings: Edit main.py (VFFDownloader class)
    - Mapping settings: Edit mapping_config_new.json and duplicate_rules.json
"""

import os
import sys
import time
from datetime import datetime
from pathlib import Path

print("=" * 80)
print("NORF DATA PIPELINE ORCHESTRATOR")
print("=" * 80)
print(f"Started at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")

# ========== STEP 1: DOWNLOAD DATA ==========
print("\n" + "=" * 80)
print("STEP 1: DOWNLOADING DATA FROM VFF WEBSITE")
print("=" * 80)

try:
    from main import VFFDownloader

    downloader = VFFDownloader()
    success, downloaded_file = downloader.download_institutional_data()

    if success and downloaded_file:
        print(f"\n[SUCCESS] Downloaded file: {downloaded_file}")
    else:
        print("\n[ERROR] Download failed!")
        print("[INFO] Please check error_screenshot.png for details")
        sys.exit(1)

except Exception as e:
    print(f"\n[ERROR] Download step failed: {e}")
    import traceback
    traceback.print_exc()
    sys.exit(1)

# ========== STEP 2: PROCESS AND MAP DATA ==========
print("\n" + "=" * 80)
print("STEP 2: PROCESSING AND MAPPING DATA")
print("=" * 80)

try:
    from map_improved import ImprovedNORFDataMapper

    # Ensure output directory exists
    output_dir = "output"
    os.makedirs(output_dir, exist_ok=True)
    print(f"[INFO] Output directory: {os.path.abspath(output_dir)}")

    # Initialize mapper
    mapper = ImprovedNORFDataMapper(
        config_path="mapping_config_new.json",
        duplicate_rules_path="duplicate_rules.json"
    )

    # Load the downloaded file
    print(f"\n[INFO] Loading source file: {downloaded_file}")
    mapper.load_source_data(downloaded_file)

    # Run the mapping process
    print("\n[PROCESSING] Performing enhanced column-row mapping...")
    column_mapping, row_mapping = mapper.enhanced_column_row_mapping()

    print("\n[PROCESSING] Performing enhanced hierarchical mapping...")
    mapped_data = mapper.enhanced_hierarchical_mapping(column_mapping, row_mapping)

    # Save results
    if mapper.extracted_date:
        date_formatted = mapper.extracted_date.replace('-', '')
        output_filename = f"NORF_NFAMA_DATA_{date_formatted}_improved.xlsx"
    else:
        output_filename = f"mapped_data_improved_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    output_path = mapper.save_mapped_data(output_filename, output_dir)

    print(f"\n[SUCCESS] Data processing completed!")
    print(f"[OUTPUT] Output saved to: {output_path}")
    print(f"[INFO] Final data shape: {mapped_data.shape}")

except Exception as e:
    print(f"\n[ERROR] Mapping step failed: {e}")
    import traceback
    traceback.print_exc()
    sys.exit(1)

# ========== PIPELINE SUMMARY ==========
print("\n" + "=" * 80)
print("PIPELINE COMPLETED SUCCESSFULLY")
print("=" * 80)
print(f"Finished at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
print(f"\nSource file: {downloaded_file}")
print(f"Output file: {output_path}")
print(f"Data shape: {mapped_data.shape}")
print("\nNext steps:")
print("  1. Review the processed data in the output file")
print("  2. Verify accuracy if you have reference data")
print("  3. Use the processed data for your analysis")
print("=" * 80)
