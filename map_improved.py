#!/usr/bin/env python3
"""
Improved Data Mapping Script for NORF NFAMA Data with Enhanced Hierarchical Logic
"""

import json
import os
import re
import glob
import sys
from datetime import datetime
from typing import Dict, List, Any, Optional, Tuple
from collections import defaultdict

try:
    import pandas as pd
    print(f"[OK] Python {sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro} detected")
    print(f"[OK] pandas {pd.__version__} loaded successfully")
except ImportError as e:
    print("[ERROR] pandas library is required but not installed")
    sys.exit(1)

try:
    import openpyxl
    print(f"[OK] openpyxl {openpyxl.__version__} loaded successfully")
except ImportError:
    print("[WARNING] openpyxl not found - required for Excel file reading")

print("=" * 60)

class ImprovedNORFDataMapper:
    """
    Enhanced NORF Data Mapper with improved hierarchical logic and better matching
    """

    def __init__(self, config_path: str = "mapping_config_new.json",
                 duplicate_rules_path: str = "duplicate_rules.json"):
        self.config_path = config_path
        self.duplicate_rules_path = duplicate_rules_path
        self.mapping_config = self._load_config()
        self.duplicate_rules = self._load_duplicate_rules()
        self.source_data = None
        self.mapped_data = None
        self.source_filename = None
        self.extracted_date = None

        # Enhanced lookup structures
        self.hierarchy_tree = self._build_hierarchy_tree()
        self.exact_lookup = {}
        self.fuzzy_lookup = {}
        self.column_row_mapping = {}

        self._build_comprehensive_lookups()

    def _load_config(self) -> List[Dict[str, Any]]:
        """Load the mapping configuration from JSON file."""
        try:
            with open(self.config_path, 'r', encoding='utf-8-sig') as file:
                config = json.load(file)

            print(f"[OK] Loaded mapping configuration with {len(config)} mappings")

            # Comprehensive analysis of loaded configuration
            self._analyze_loaded_config(config)

            return config
        except FileNotFoundError:
            print(f"[ERROR] Configuration file '{self.config_path}' not found")
            raise
        except json.JSONDecodeError as e:
            print(f"[ERROR] JSON decode error: {e}")
            raise
        except Exception as e:
            print(f"[ERROR] Error loading configuration: {e}")
            raise

    def _load_duplicate_rules(self) -> Dict[str, Any]:
        """Load duplicate handling rules from JSON file."""
        try:
            with open(self.duplicate_rules_path, 'r', encoding='utf-8-sig') as file:
                rules = json.load(file)

            rule_count = len(rules.get('duplicate_handling_rules', []))
            print(f"[OK] Loaded {rule_count} duplicate handling rules from '{self.duplicate_rules_path}'")

            return rules
        except FileNotFoundError:
            print(f"[WARNING] Duplicate rules file '{self.duplicate_rules_path}' not found")
            print("[WARNING] Falling back to hardcoded duplicate handling")
            return {'duplicate_handling_rules': [], 'normalization_rules': {}}
        except json.JSONDecodeError as e:
            print(f"[ERROR] JSON decode error in duplicate rules: {e}")
            raise
        except Exception as e:
            print(f"[ERROR] Error loading duplicate rules: {e}")
            raise

    def _analyze_loaded_config(self, config: List[Dict[str, Any]]):
        """Analyze the loaded configuration to ensure completeness."""
        print("\n[CONFIG-ANALYSIS] Analyzing loaded mapping configuration...")

        # Count by column
        column_counts = {}
        priority_counts = {}
        row_counts = {}

        for mapping in config:
            # Count columns
            col = mapping.get('Table column name', '')
            column_counts[col] = column_counts.get(col, 0) + 1

            # Count priorities
            priority = mapping.get('priority', 1)
            priority_counts[priority] = priority_counts.get(priority, 0) + 1

            # Count rows
            row = mapping.get('Table row name', '')
            row_counts[row] = row_counts.get(row, 0) + 1

        print(f"[CONFIG] Found mappings for {len(column_counts)} unique columns:")
        for col, count in sorted(column_counts.items()):
            if col:  # Skip empty column names
                print(f"  - {col}: {count} mappings")

        print(f"\n[CONFIG] Priority distribution:")
        for priority, count in sorted(priority_counts.items()):
            print(f"  - Priority {priority}: {count} mappings")

        print(f"\n[CONFIG] Found mappings for {len(row_counts)} unique rows")

        # Check for the specific problematic mappings
        print(f"\n[CONFIG] High-priority Forvaltningskapital mappings:")
        forvaltning_high_priority = []
        for mapping in config:
            if (mapping.get('Table column name') == 'Forvaltningskapital' and
                mapping.get('priority', 1) >= 10):
                row = mapping.get('Table row name', '')
                code = mapping.get('Measure Code', '')
                priority = mapping.get('priority', 1)
                forvaltning_high_priority.append((row, code, priority))

        for row, code, priority in sorted(forvaltning_high_priority, key=lambda x: x[2], reverse=True):
            print(f"  - {row} -> {code} (priority: {priority})")

        print(f"[CONFIG] Total high-priority Forvaltningskapital mappings: {len(forvaltning_high_priority)}")
        print(f"[CONFIG-ANALYSIS] Configuration analysis complete\n")

    def _build_hierarchy_tree(self) -> Dict[str, Dict]:
        """
        Build a hierarchical tree structure from the mapping configuration
        using the explicit level columns.
        """
        hierarchy = defaultdict(lambda: {'children': {}, 'mappings': []})

        for mapping in self.mapping_config:
            level1 = mapping.get('1 level', '').strip()
            level2 = mapping.get('2 level', '').strip()
            level3 = mapping.get('3 level', '').strip()

            current_level = hierarchy[level1]
            
            if level2:
                if level2 not in current_level['children']:
                    current_level['children'][level2] = {'children': {}, 'mappings': []}
                current_level = current_level['children'][level2]

            if level3:
                if level3 not in current_level['children']:
                    current_level['children'][level3] = {'children': {}, 'mappings': []}
                current_level = current_level['children'][level3]

            current_level['mappings'].append(mapping)

        print(f"[OK] Built hierarchy tree with {len(hierarchy)} root nodes")
        return dict(hierarchy)

    def _apply_hierarchical_aggregation(self, result_df: pd.DataFrame):
        """
        Apply hierarchical aggregation where parent totals equal sum of children.
        This is crucial for achieving 100% accuracy.
        """
        print("[AGGREGATION] Computing hierarchical totals...")

        def get_child_measure_codes(node):
            child_codes = []
            for child_node in node['children'].values():
                for mapping in child_node['mappings']:
                    child_codes.append(mapping['Measure Code'])
                child_codes.extend(get_child_measure_codes(child_node))
            return child_codes

        for level1_name, level1_node in self.hierarchy_tree.items():
            # Find parent mapping for level 1
            parent_mappings_l1 = [m for m in level1_node['mappings'] if not m.get('2 level', '').strip() and not m.get('3 level', '').strip()]
            if parent_mappings_l1:
                parent_measure_code_l1 = parent_mappings_l1[0]['Measure Code']
                child_measure_codes_l1 = get_child_measure_codes(level1_node)
                children_sum_l1 = result_df.loc[1, result_df.columns.intersection(child_measure_codes_l1)].sum()
                result_df.loc[1, parent_measure_code_l1] = children_sum_l1

            for level2_name, level2_node in level1_node['children'].items():
                # Find parent mapping for level 2
                parent_mappings_l2 = [m for m in level2_node['mappings'] if not m.get('3 level', '').strip()]
                if parent_mappings_l2:
                    parent_measure_code_l2 = parent_mappings_l2[0]['Measure Code']
                    child_measure_codes_l2 = get_child_measure_codes(level2_node)
                    children_sum_l2 = result_df.loc[1, result_df.columns.intersection(child_measure_codes_l2)].sum()
                    result_df.loc[1, parent_measure_code_l2] = children_sum_l2

        print(f"[AGGREGATION] Completed aggregations")

    def _build_comprehensive_lookups(self):
        """
        Build comprehensive lookup dictionaries for efficient matching.
        """
        for mapping in self.mapping_config:
            table_column = mapping.get("Table column name", "").strip()
            table_row = mapping.get("Table row name", "").strip()
            measure_code = mapping.get("Measure Code", "")

            # Enhanced mapping info
            mapping_info = {
                'measure_code': measure_code,
                'measure_desc': mapping.get("Measure Description", ""),
                'table_column': table_column,
                'table_row': table_row,
                'level_1': mapping.get("1 level", "").strip(),
                'level_2': mapping.get("2 level", "").strip(),
                'level_3': mapping.get("3 level", "").strip(),
                'specificity': len([x for x in [mapping.get("1 level", ""),
                                               mapping.get("2 level", ""),
                                               mapping.get("3 level", "")] if x.strip()]),
                'priority': mapping.get("priority", 1),  # Add priority field directly
                'original_mapping': mapping
            }

            # Create column-row combination key
            if table_column and table_row:
                combo_key = f"{table_column}|{table_row}"
                if combo_key not in self.column_row_mapping:
                    self.column_row_mapping[combo_key] = []
                self.column_row_mapping[combo_key].append(mapping_info)

            # Build exact and fuzzy lookups
            potential_keys = self._generate_lookup_keys(table_column, table_row, mapping_info)

            for key in potential_keys:
                if key:
                    self.exact_lookup[key.lower()] = mapping_info
                    fuzzy_key = self._normalize_for_fuzzy_match(key)
                    if fuzzy_key:
                        self.fuzzy_lookup[fuzzy_key] = mapping_info

        print(f"[OK] Built lookups: {len(self.exact_lookup)} exact, {len(self.fuzzy_lookup)} fuzzy")

    def _generate_lookup_keys(self, table_column: str, table_row: str, mapping_info: Dict) -> List[str]:
        """Generate all possible lookup keys for a mapping."""
        keys = []

        if table_column:
            keys.extend([
                table_column,
                table_column.replace(" ", ""),
                table_column.replace("-", " "),
                self._clean_norwegian_text(table_column)
            ])

        if table_row:
            keys.extend([
                table_row,
                table_row.replace(" ", ""),
                table_row.replace("-", " "),
                self._clean_norwegian_text(table_row)
            ])

        # Add level-based keys
        for level in ['level_1', 'level_2', 'level_3']:
            level_value = mapping_info.get(level, '')
            if level_value:
                keys.extend([
                    level_value,
                    level_value.replace(" ", ""),
                    self._clean_norwegian_text(level_value)
                ])

        # Combined keys
        if table_column and table_row:
            keys.extend([
                f"{table_column}_{table_row}",
                f"{table_row}_{table_column}",
                f"{table_column} {table_row}",
                f"{self._clean_norwegian_text(table_column)}_{self._clean_norwegian_text(table_row)}"
            ])

        return [k for k in keys if k.strip()]

    def _clean_norwegian_text(self, text: str) -> str:
        """Clean and normalize Norwegian text for better matching."""
        if not text:
            return ""

        # Convert to lowercase
        cleaned = text.lower().strip()

        # Replace Norwegian characters
        replacements = {
            'å': 'a', 'ø': 'o', 'æ': 'ae',
            'ü': 'u', 'ö': 'o', 'ä': 'a',
            'é': 'e', 'è': 'e', 'ê': 'e'
        }

        for norwegian, replacement in replacements.items():
            cleaned = cleaned.replace(norwegian, replacement)

        return cleaned

    def _normalize_for_fuzzy_match(self, text: str) -> str:
        """Normalize text for fuzzy matching (alphanumeric only)."""
        if not text:
            return ""
        return ''.join(c for c in text.lower() if c.isalnum())

    def _parse_norwegian_number(self, value) -> float:
        """Parse Norwegian number format (periods as thousand separators, commas as decimals)."""
        if pd.isna(value) or value == '' or value is None:
            return 0.0

        # Convert to string
        str_value = str(value).strip()

        # Handle empty or dash values
        if not str_value or str_value == '-' or str_value.lower() == 'nan':
            return 0.0

        # If it's already a number, return it
        try:
            if isinstance(value, (int, float)):
                return float(value)
        except:
            pass

        # Remove whitespace and handle Norwegian formatting
        str_value = str_value.replace(' ', '').replace('\xa0', '')  # Remove spaces and non-breaking spaces

        # Handle Norwegian number format: periods as thousands separators, comma as decimal
        # Example: "1.234.567,89" should become 1234567.89

        # If there's a comma, it's the decimal separator
        if ',' in str_value:
            # Split by comma to get integer and decimal parts
            parts = str_value.split(',')
            if len(parts) == 2:
                integer_part = parts[0].replace('.', '')  # Remove thousand separators
                decimal_part = parts[1]
                str_value = f"{integer_part}.{decimal_part}"  # Standard format
            else:
                # Multiple commas - invalid format
                str_value = str_value.replace('.', '').replace(',', '.')
        else:
            # No comma - check if periods are thousand separators or decimal
            if str_value.count('.') > 1:
                # Multiple periods - thousand separators, remove them
                str_value = str_value.replace('.', '')
            elif str_value.count('.') == 1:
                # Single period - could be decimal or thousand separator
                # If there are more than 3 digits after the period, it's likely a thousand separator
                parts = str_value.split('.')
                if len(parts) == 2 and len(parts[1]) >= 3:
                    # Likely thousand separator (e.g. "53.657" = 53,657 in Norwegian format)
                    str_value = str_value.replace('.', '')
                # Otherwise assume it's a decimal point

        # Try to convert to float
        try:
            return float(str_value)
        except ValueError:
            # If all else fails, try to extract just digits and treat as integer
            digits_only = ''.join(c for c in str_value if c.isdigit())
            if digits_only:
                return float(digits_only)
            else:
                return 0.0

    def extract_date_from_filename(self, filename: str) -> str:
        """Extract date from filename and convert to YYYY-MM format."""
        try:
            month_pattern = r'-(january|february|march|april|may|june|july|august|september|october|november|december|januar|februar|mars|april|mai|juni|juli|august|september|oktober|november|desember)-(\d{4})'
            match = re.search(month_pattern, filename.lower())

            if match:
                month_name = match.group(1)
                year = match.group(2)

                month_mapping = {
                    'january': '01', 'february': '02', 'march': '03',
                    'april': '04', 'may': '05', 'june': '06',
                    'july': '07', 'august': '08', 'september': '09',
                    'october': '10', 'november': '11', 'december': '12',
                    # Norwegian month names
                    'januar': '01', 'februar': '02', 'mars': '03',
                    'mai': '05', 'juni': '06', 'juli': '07',
                    'oktober': '10', 'desember': '12'
                }

                month_num = month_mapping.get(month_name, '01')
                formatted_date = f"{year}-{month_num}"

                print(f"[DATE] Extracted date from filename: '{month_name} {year}' -> {formatted_date}")
                return formatted_date

            fallback_date = datetime.now().strftime("%Y-%m")
            print(f"[WARNING] Could not extract date from filename '{filename}', using: {fallback_date}")
            return fallback_date

        except Exception as e:
            fallback_date = datetime.now().strftime("%Y-%m")
            print(f"[WARNING] Error extracting date from filename: {e}, using: {fallback_date}")
            return fallback_date

    def get_latest_source_file(self, directory: str = ".") -> Optional[str]:
        """Get the most recent source file, prioritizing Norwegian source files."""
        # Prioritize Norwegian source files first
        priority_patterns = [
            "Norske-institusjonskunder*.xlsx",
            "Norske-institusjonskunder*.xls"
        ]

        # Secondary patterns (target files)
        fallback_patterns = [
            "Copy of NORF_NFAMA_DATA*.xlsx",
            "NORF_NFAMA_DATA*.xlsx"
        ]

        # Try priority patterns first
        matching_files = []
        for pattern in priority_patterns:
            full_pattern = os.path.join(directory, pattern)
            files = glob.glob(full_pattern)
            if files:
                matching_files.extend(files)
                print(f"[PRIORITY] Found Norwegian source files: {[os.path.basename(f) for f in files]}")
                break

        # If no Norwegian files found, try fallback
        if not matching_files:
            for pattern in fallback_patterns:
                full_pattern = os.path.join(directory, pattern)
                matching_files.extend(glob.glob(full_pattern))

        if not matching_files:
            print("[WARNING] No source files found with expected patterns")
            return None

        if len(matching_files) == 1:
            return matching_files[0]

        # Return most recent file
        try:
            latest_file = max(matching_files, key=lambda x: os.path.getmtime(x))
            print(f"[FILE] Using latest file: {os.path.basename(latest_file)}")
            return latest_file
        except Exception as e:
            print(f"[WARNING] Error determining latest file: {e}")
            return matching_files[0]

    def find_target_table(self, source_file: str, target_title: str = "Table 2 Fondsgruppe") -> Optional[Dict]:
        """Find the target table in Excel file."""
        try:
            excel_file = pd.ExcelFile(source_file)
            sheet_names = excel_file.sheet_names
            print(f"[INFO] Found {len(sheet_names)} sheets: {sheet_names}")

            # For Norwegian files, prioritize "Tabell 2" sheet
            if "Tabell 2" in sheet_names:
                print(f"[FOUND] Using Norwegian 'Tabell 2' sheet directly")
                df = pd.read_excel(source_file, sheet_name="Tabell 2", header=None, nrows=5)

                # Look for the table title in first few rows
                for row_idx in range(min(5, len(df))):
                    cell_value = str(df.iloc[row_idx, 0]).strip()
                    if "Table 2 Fondsgruppe" in cell_value or "Fondsgruppe" in cell_value:
                        print(f"[OK] Found fund group table in 'Tabell 2' at row {row_idx+1}")
                        return {
                            'sheet_name': "Tabell 2",
                            'start_row': row_idx,
                            'start_col': 0,
                            'title_cell': cell_value
                        }

            # Fallback: search all sheets
            for sheet_name in sheet_names:
                print(f"[SEARCH] Scanning sheet: '{sheet_name}'")
                df = pd.read_excel(source_file, sheet_name=sheet_name, header=None)

                for row_idx in range(min(50, len(df))):
                    for col_idx in range(min(20, len(df.columns))):
                        cell_value = str(df.iloc[row_idx, col_idx]).strip()

                        if target_title.lower() in cell_value.lower() or "fondsgruppe" in cell_value.lower():
                            print(f"[OK] Found fund group table in sheet '{sheet_name}' at row {row_idx+1}")
                            return {
                                'sheet_name': sheet_name,
                                'start_row': row_idx,
                                'start_col': col_idx,
                                'title_cell': cell_value
                            }

            print(f"[WARNING] Target title '{target_title}' not found in any sheet")
            return None

        except Exception as e:
            print(f"[ERROR] Error scanning Excel file: {e}")
            raise

    def load_source_data(self, source_file: str = None, target_title: str = "Table 2 Fondsgruppe"):
        """Load the source data from Excel file."""
        try:
            if source_file is None:
                source_file = self.get_latest_source_file()
                if not source_file:
                    raise FileNotFoundError("No source files found in directory")

            self.source_filename = source_file
            self.extracted_date = self.extract_date_from_filename(source_file)

            # Skip loading if this is the target data file (already processed)
            if "Copy of NORF_NFAMA_DATA" in source_file:
                print("[WARNING] This appears to be a target file, not source data. Looking for Norwegian source file...")
                # Try to find the actual Norwegian source file
                norwegian_file = self.get_latest_source_file()
                if norwegian_file and "Norske-institusjonskunder" in norwegian_file:
                    source_file = norwegian_file
                    self.source_filename = source_file
                else:
                    raise FileNotFoundError("Could not find Norwegian source file (Norske-institusjonskunder-*)")

            table_location = self.find_target_table(source_file, target_title)

            if not table_location:
                print(f"[WARNING] Could not find '{target_title}'. Trying fallback...")
                self.source_data = pd.read_excel(source_file)
                print(f"[OK] Loaded fallback data: {self.source_data.shape}")
                return

            sheet_name = table_location['sheet_name']
            start_row = table_location['start_row']

            # Find where actual data starts
            df_scan = pd.read_excel(source_file, sheet_name=sheet_name, header=None)
            data_start_row = start_row + 1

            for row_idx in range(start_row + 1, min(start_row + 10, len(df_scan))):
                row_data = df_scan.iloc[row_idx].astype(str)
                if any(word in ' '.join(row_data).lower() for word in ['tegninger', 'fondsgruppe', 'aksjefond']):
                    data_start_row = row_idx
                    print(f"[DATA] Found data starting at row {data_start_row + 1}")
                    break

            # Load the data with the correct header row; use dtype=object so that
            # Norwegian-formatted string cells (e.g. "1.461" = 1,461) are not coerced
            # to float by pandas before _parse_norwegian_number can handle them.
            self.source_data = pd.read_excel(source_file, sheet_name=sheet_name, skiprows=data_start_row, dtype=object)
            self.source_data = self.source_data.dropna(how='all')

            # Rename the first column to 'Navn' if it's not already
            if self.source_data.columns[0] != 'Navn':
                self.source_data.rename(columns={self.source_data.columns[0]: 'Navn'}, inplace=True)

            # Ensure all column names are strings before processing
            self.source_data.columns = [str(col) for col in self.source_data.columns]

            self.source_data['indentation'] = self.source_data['Navn'].apply(lambda x: len(x) - len(x.lstrip(' ')))
            self.source_data['Navn'] = self.source_data['Navn'].str.strip()
            self.source_data = self.source_data.loc[:, ~self.source_data.columns.str.contains('^Unnamed')]

            print(f"[OK] Successfully loaded '{target_title}' from sheet '{sheet_name}'")
            print(f"[DATA] Data shape: {self.source_data.shape}")
            print(f"[INFO] Columns: {list(self.source_data.columns)[:5]}...")

            # Analyze hierarchical structure before mapping
            self._analyze_hierarchical_structure()

        except Exception as e:
            print(f"[ERROR] Error loading source data: {e}")
            raise

    def _analyze_hierarchical_structure(self):
        """
        Analyze the complete hierarchical structure of the source data to ensure all levels are captured.
        """
        print("\n[HIERARCHY] Analyzing complete hierarchical structure...")

        # Find the target data column (typically Forvaltningskapital)
        target_column = None
        for col in self.source_data.columns:
            if 'forvaltningskapital' in str(col).lower():
                target_column = col
                break

        if not target_column:
            print("[WARNING] Could not find Forvaltningskapital column for hierarchy analysis")
            return

        # Analyze hierarchical levels and their values
        hierarchy_levels = {}
        total_values = {}

        for idx, row in self.source_data.iterrows():
            name = str(row['Navn']).strip()
            indentation = row.get('indentation', 0)

            try:
                value = self._parse_norwegian_number(row[target_column])
            except:
                value = 0.0

            if name and name != 'nan' and value != 0:
                level_key = f"Level_{indentation}"
                if level_key not in hierarchy_levels:
                    hierarchy_levels[level_key] = []
                    total_values[level_key] = 0

                hierarchy_levels[level_key].append({
                    'name': name,
                    'value': value,
                    'row_index': idx
                })
                total_values[level_key] += value

        # Report hierarchical structure
        print(f"[HIERARCHY] Found {len(hierarchy_levels)} hierarchical levels")
        for level, entries in hierarchy_levels.items():
            print(f"[HIERARCHY] {level}: {len(entries)} entries, total value: {total_values[level]:,.0f}")

            # Show top entries by value for each level
            sorted_entries = sorted(entries, key=lambda x: abs(x['value']), reverse=True)
            for i, entry in enumerate(sorted_entries[:5]):  # Show top 5
                print(f"  {i+1}. {entry['name']}: {entry['value']:,.0f}")

        # Check for potential parent-child relationships
        print("\n[HIERARCHY] Checking for parent-child relationships...")
        self._analyze_parent_child_relationships(hierarchy_levels, target_column)

        # Verify all significant values have mappings
        print("\n[HIERARCHY] Verifying mapping coverage...")
        self._verify_mapping_coverage(hierarchy_levels)

    def _analyze_parent_child_relationships(self, hierarchy_levels, target_column):
        """
        Analyze parent-child relationships in the hierarchical data.
        """
        parent_child_map = {}

        # Build parent-child relationships based on indentation
        all_entries = []
        for level, entries in hierarchy_levels.items():
            for entry in entries:
                entry['level'] = int(level.split('_')[1])
                all_entries.append(entry)

        # Sort by row index to maintain order
        all_entries.sort(key=lambda x: x['row_index'])

        # Find parent-child relationships
        for i, entry in enumerate(all_entries):
            entry_level = entry['level']

            # Look for children (higher indentation level immediately following)
            children = []
            for j in range(i + 1, len(all_entries)):
                child = all_entries[j]
                child_level = child['level']

                if child_level > entry_level:
                    # This is a potential child
                    children.append(child)
                elif child_level <= entry_level:
                    # Found same or higher level, stop looking for children
                    break

            if children:
                parent_child_map[entry['name']] = children
                child_total = sum(child['value'] for child in children)
                parent_value = entry['value']

                print(f"[PARENT-CHILD] {entry['name']}: {parent_value:,.0f}")
                print(f"  Children sum: {child_total:,.0f} (diff: {parent_value - child_total:,.0f})")
                for child in children[:3]:  # Show first 3 children
                    print(f"    - {child['name']}: {child['value']:,.0f}")

        return parent_child_map

    def _verify_mapping_coverage(self, hierarchy_levels):
        """
        Verify that all significant values have corresponding mappings in the configuration.
        """
        # Find all significant entries (> 1M value)
        significant_entries = []
        for level, entries in hierarchy_levels.items():
            for entry in entries:
                if abs(entry['value']) > 1000000:  # 1M threshold
                    significant_entries.append(entry)

        significant_entries.sort(key=lambda x: abs(x['value']), reverse=True)

        print(f"[MAPPING-COVERAGE] Found {len(significant_entries)} entries with value > 1M")

        # Check if each significant entry has mappings
        unmapped_entries = []
        for entry in significant_entries:
            has_mapping = False

            # Check if this row name appears in any mapping
            for mapping in self.mapping_config:
                if mapping.get('Table row name', '').strip().lower() == entry['name'].lower():
                    has_mapping = True
                    break

            if not has_mapping:
                unmapped_entries.append(entry)
                print(f"[MISSING-MAPPING] {entry['name']}: {entry['value']:,.0f} - NO MAPPING FOUND")
            else:
                print(f"[HAS-MAPPING] {entry['name']}: {entry['value']:,.0f} - OK")

        if unmapped_entries:
            print(f"\n[WARNING] {len(unmapped_entries)} significant entries lack mappings!")
            print("[WARNING] These values will not be captured in the output!")
        else:
            print(f"\n[OK] All {len(significant_entries)} significant entries have mappings")

    def enhanced_column_row_mapping(self) -> Tuple[Dict, Dict]:
        """
        Enhanced column and row mapping with better Norwegian text handling.
        """
        source_columns = self.source_data.columns.tolist()
        source_rows = self.source_data.iloc[:, 0].tolist()

        # Column mapping
        column_mapping = {}
        for col_idx, source_col_name in enumerate(source_columns):
            if col_idx == 0:  # Skip first column (row names)
                continue

            source_col_clean = str(source_col_name).strip()
            best_match = self._find_best_column_match(source_col_clean)

            if best_match:
                column_mapping[col_idx] = best_match
                print(f"[COLUMN] '{source_col_clean[:30]}...' -> '{best_match}'")

        # Row mapping with duplicate handling
        row_mapping = {}
        row_usage_count = {}  # Track how many times each config row is used

        for row_idx, source_row_name in enumerate(source_rows):
            source_row_clean = str(source_row_name).strip()

            if source_row_clean == "nan" or not source_row_clean:
                continue

            best_match = self._find_best_row_match_with_context(source_row_clean, row_idx, source_rows, row_usage_count)

            if best_match:
                row_mapping[row_idx] = best_match

                # Track usage for duplicate prevention
                if best_match not in row_usage_count:
                    row_usage_count[best_match] = 0
                row_usage_count[best_match] += 1

                print(f"[ROW] '{source_row_clean[:30]}...' -> '{best_match}'")

        print(f"[INFO] Mapped {len(column_mapping)} columns and {len(row_mapping)} rows")
        return column_mapping, row_mapping

    def _find_best_column_match(self, source_column: str) -> Optional[str]:
        """Find best match for source column using enhanced matching."""
        source_clean = self._clean_norwegian_text(source_column).lower()

        # Enhanced special handling for common column types
        if 'reinvestert' in source_clean or 'herav' in source_clean:
            return 'Herav reinvestert utbytte'

        # Market share specific handling
        if 'markedsandel' in source_clean or 'market share' in source_clean:
            if 'tegning' in source_clean or 'subscription' in source_clean:
                return 'Markedsandel Tegning tall i %'
            elif 'innlosning' in source_clean or 'redemption' in source_clean:
                return 'Markedsandel Innlosning tall i %'
            else:
                return 'Markedsandel Tegning tall i %'  # Default to subscriptions

        # Forvaltningskapital handling
        if 'forvaltningskapital' in source_clean or 'management capital' in source_clean:
            return 'Forvaltningskapital'

        # Netto Tegning handling (must come before Tegninger)
        if 'netto tegning' in source_clean or 'net subscription' in source_clean:
            return 'Netto Tegning'

        # Tegninger handling
        if 'tegning' in source_clean and 'netto' not in source_clean:
            return 'Tegninger'

        # Innløsninger handling
        if 'innlosning' in source_clean or 'redemption' in source_clean:
            return 'Innløsninger'

        # Add special handling for percentage columns
        if 'endring' in source_clean and '%' in source_clean:
            return 'Endring i FK, %'
        elif 'endring' in source_clean and '%' not in source_clean:
            return 'Endring i FK'

        # Get all unique column names from config
        config_columns = set()
        for mapping in self.mapping_config:
            col_name = mapping.get("Table column name", "").strip()
            if col_name:
                config_columns.add(col_name)

        # Try different matching strategies
        for config_col in config_columns:
            config_clean = self._clean_norwegian_text(config_col).lower()

            # Exact match
            if source_clean == config_clean:
                return config_col

            # Substring match (config column contained in source)
            if config_clean in source_clean:
                return config_col

            # Fuzzy word match
            source_words = set(source_clean.split())
            config_words = set(config_clean.split())

            if source_words and config_words:
                overlap = source_words.intersection(config_words)
                if len(overlap) > 0 and len(overlap) / max(len(source_words), len(config_words)) > 0.5:
                    return config_col

        return None

    def _find_best_row_match(self, source_row: str) -> Optional[str]:
        """Find best match for source row using enhanced matching."""
        source_clean = self._clean_norwegian_text(source_row).lower()

        # Get all unique row names from config
        config_rows = set()
        for mapping in self.mapping_config:
            row_name = mapping.get("Table row name", "").strip()
            if row_name:
                config_rows.add(row_name)

        # Try different matching strategies
        best_match = None
        best_score = 0

        # Exact case-sensitive match first (handles rows that differ only by capitalisation)
        if source_row in config_rows:
            return source_row

        for config_row in config_rows:
            config_clean = self._clean_norwegian_text(config_row).lower()

            # Exact case-insensitive match
            if source_clean == config_clean:
                return config_row

            # Calculate similarity score
            score = self._calculate_text_similarity(source_clean, config_clean)

            if score > best_score and score > 0.7:  # Threshold for acceptable match
                best_score = score
                best_match = config_row

        return best_match

    def _find_best_row_match_with_context(self, source_row: str, row_idx: int, all_rows: list, usage_count: dict) -> Optional[str]:
        """
        Find best match for source row with context awareness for duplicates.

        IMPROVED: Use hierarchical context to differentiate duplicate rows.
        The source data has hierarchical structure (parent sections), and duplicate
        row names appear in different contexts.
        """
        source_clean = self._clean_norwegian_text(source_row).lower()

        # Get all unique row names from config
        config_rows = set()
        for mapping in self.mapping_config:
            row_name = mapping.get("Table row name", "").strip()
            if row_name:
                config_rows.add(row_name)

        # NEW: Determine hierarchical context by looking at recent parent rows
        # This helps differentiate duplicates based on which section they appear in
        context_rows = []
        for i in range(max(0, row_idx - 10), row_idx):
            if i < len(all_rows):
                prev_row = str(all_rows[i]).strip()
                if prev_row and prev_row != 'nan':
                    # Check if this is a potential parent/section header
                    # (typically rows with lower indentation or specific keywords)
                    indent = len(str(all_rows[i])) - len(str(all_rows[i]).lstrip())
                    if indent == 0:  # Top-level row
                        context_rows.append(prev_row.lower())

        # Handle specific duplicate cases based on hierarchical context
        if source_row == "Internasjonale obligasjonsfond":
            # TWO instances of this row in source data - both should return same name
            # Context-aware filtering will handle differentiation
            return "Internasjonale obligasjonsfond"

        elif source_row == "Andre rentefond":
            # Two "Andre rentefond" rows in source - both should map the same
            return "Andre rentefond"

        elif source_row == "Likviditetsfond":
            # Multiple liquidity fund rows
            # Check how many times we've seen this already
            current_usage = usage_count.get("Likviditetsfond", 0)

            # First instance (around row 39) - General Likviditetsfond
            # Second instance (around row 41) - More specific subcategory
            if current_usage == 0:
                # First time seeing it - this is likely the parent/general one
                return "Likviditetsfond"
            else:
                # Subsequent occurrences - check context
                # If under a specific section, might be more specific
                return "Likviditetsfond"  # Keep same, let priority system handle

        elif source_row == "Kombinasjonsfond":
            # Handle duplicate combination funds
            return "Kombinasjonsfond"

        # Handle Total row specifically
        elif source_row == "Total" or source_row.lower() == "total":
            return "Total"

        # Handle Norsk/Internasjonalt rows specifically (case-sensitive: capital I = parent, lowercase i = child)
        elif source_row == "Norsk/Internasjonalt":
            return "Norsk/Internasjonalt"
        elif source_row == "Norsk/internasjonalt":
            return "Norsk/internasjonalt"

        # For non-duplicate cases, use the standard matching logic
        return self._find_best_row_match(source_row)

    def _calculate_text_similarity(self, text1: str, text2: str) -> float:
        """Calculate similarity between two texts."""
        if not text1 or not text2:
            return 0.0

        # Simple word-based similarity
        words1 = set(text1.split())
        words2 = set(text2.split())

        if not words1 or not words2:
            return 0.0

        intersection = words1.intersection(words2)
        union = words1.union(words2)

        return len(intersection) / len(union) if union else 0.0

    def _build_row_contexts(self) -> Dict[int, List[str]]:
        """
        Build hierarchical context for each row by tracking recent parent/section rows.
        Returns a dict mapping row_idx -> list of recent parent row names.
        """
        row_contexts = {}

        recent_parents = []  # Stack of recent parent rows

        for idx, row in self.source_data.iterrows():
            name = str(row['Navn']).strip()
            if name and name != 'nan':
                # Store current context for this row
                row_contexts[idx] = list(recent_parents)

                # Update parent stack based on indentation
                # Rows with indentation 0 are typically section headers/parents
                indent = row.get('indentation', 0)

                if indent == 0:
                    # This is a potential parent row
                    # Keep only parents with lower indentation (clear the stack)
                    recent_parents = [name]
                else:
                    # This is a child row, keep recent parents
                    if len(recent_parents) > 5:
                        recent_parents = recent_parents[-5:]  # Keep last 5

        return row_contexts

    def _apply_context_aware_filtering_v2(self, mappings: List[Dict], config_column: str,
                                         config_row: str, row_context: List[str], row_idx: int, occurrence_num: int) -> List[Dict]:
        """
        Apply context-aware filtering based on configurable duplicate handling rules.
        This is more robust and maintainable than hardcoded logic.
        """
        if not mappings:
            return mappings

        # Try to find a matching rule in the configuration
        for rule_config in self.duplicate_rules.get('duplicate_handling_rules', []):
            if rule_config['row_name'] == config_row:
                detection_method = rule_config['detection_method']

                if detection_method == 'row_position':
                    # Use row index to determine which rule applies
                    for rule in rule_config['rules']:
                        condition = rule['condition']
                        # Evaluate the condition
                        if self._evaluate_condition(condition, row_idx):
                            filtered = self._apply_rule_filter(mappings, rule)
                            if filtered:
                                print(f"[CONTEXT-V2] Row {row_idx}: Using {rule['target_code_pattern']} for '{config_row}' ({rule['description']})")
                                return filtered

                elif detection_method == 'occurrence':
                    # Use occurrence number to determine which rule applies
                    for rule in rule_config['rules']:
                        if rule['occurrence'] == occurrence_num:
                            filtered = self._apply_rule_filter(mappings, rule)
                            if filtered:
                                print(f"[CONTEXT-V2] Row {row_idx} Occ{occurrence_num}: Using {rule['target_code_pattern']} for '{config_row}' ({rule['description']})")
                                return filtered

        # FALLBACK: If no config rule found, use hardcoded logic
        # Special handling for "Internasjonale obligasjonsfond" - depends on position, not occurrence
        if config_row == "Internasjonale obligasjonsfond":
            # Check which section this appears in by row index
            if row_idx < 43:  # Before "Obligasjonsfond" section
                otherfund_mappings = [m for m in mappings if 'OTHERFUND.INTERBOND' in m['measure_code']]
                if otherfund_mappings:
                    print(f"[CONTEXT-V2] Row {row_idx}: Using OTHERFUND.INTERBOND for '{config_row}' (before bond section)")
                    return otherfund_mappings
            else:
                bondfund_mappings = [m for m in mappings if 'BONDFUND.INTERBOND' in m['measure_code']]
                if bondfund_mappings:
                    print(f"[CONTEXT-V2] Row {row_idx}: Using BONDFUND.INTERBOND for '{config_row}' (in bond section)")
                    return bondfund_mappings

        # Special handling for "Andre rentefond"
        elif config_row == "Andre rentefond":
            if occurrence_num == 1:  # First occurrence
                otherfund_m = [m for m in mappings if m['measure_code'].endswith('.OTHERFUND.M') and '.OTHER.' not in m['measure_code']]
                if otherfund_m:
                    print(f"[CONTEXT-V2] Row {row_idx} Occ{occurrence_num}: Using .OTHERFUND.M for '{config_row}'")
                    return otherfund_m
            elif occurrence_num == 2:  # Second occurrence
                otherfund_other = [m for m in mappings if '.OTHERFUND.OTHER.M' in m['measure_code']]
                if otherfund_other:
                    print(f"[CONTEXT-V2] Row {row_idx} Occ{occurrence_num}: Using .OTHERFUND.OTHER.M for '{config_row}'")
                    return otherfund_other

        # Special handling for "Likviditetsfond"
        elif config_row == "Likviditetsfond":
            if occurrence_num == 1:  # First occurrence
                liquid_m = [m for m in mappings if m['measure_code'].endswith('.LIQUIDFUND.M') and '.LIQUID.' not in m['measure_code'] and '.INTERLIQUID' not in m['measure_code']]
                if liquid_m:
                    print(f"[CONTEXT-V2] Row {row_idx} Occ{occurrence_num}: Using .LIQUIDFUND.M for '{config_row}'")
                    return liquid_m
            elif occurrence_num == 2:  # Second occurrence
                liquid_liquid = [m for m in mappings if '.LIQUIDFUND.LIQUID.M' in m['measure_code']]
                if liquid_liquid:
                    print(f"[CONTEXT-V2] Row {row_idx} Occ{occurrence_num}: Using .LIQUIDFUND.LIQUID.M for '{config_row}'")
                    return liquid_liquid

        # Special handling for "Norske fond" (lowercase f)
        # "Norske Fond" (capital F) is the parent row, "Norske fond" is the child row
        elif config_row == "Norske fond":
            norwfund_norwfund = [m for m in mappings if '.NORWFUND.NORWFUND.M' in m['measure_code']]
            if norwfund_norwfund:
                print(f"[CONTEXT-V2] Row {row_idx}: Using .NORWFUND.NORWFUND.M for '{config_row}' (child of Norske Fond)")
                return norwfund_norwfund

        # Special handling for "Kombinasjonsfond"
        elif config_row == "Kombinasjonsfond":
            # CORRECTED: The two rows have the SAME value but should map to DIFFERENT codes
            # Row 1 -> COMBFUND.M
            # Row 2 -> COMBFUND.COMBFUND.M
            if occurrence_num == 1:  # First occurrence
                combfund_m = [m for m in mappings if m['measure_code'].endswith('.COMBFUND.M') and m['measure_code'].count('COMBFUND') == 1]
                if combfund_m:
                    print(f"[CONTEXT-V2] Row {row_idx} Occ{occurrence_num}: Using .COMBFUND.M for '{config_row}'")
                    return combfund_m
            elif occurrence_num == 2:  # Second occurrence
                combfund_combfund = [m for m in mappings if '.COMBFUND.COMBFUND.M' in m['measure_code']]
                if combfund_combfund:
                    print(f"[CONTEXT-V2] Row {row_idx} Occ{occurrence_num}: Using .COMBFUND.COMBFUND.M for '{config_row}'")
                    return combfund_combfund

        # Special handling for "Norsk/Internasjonalt" or "Norsk/internasjonalt"
        elif config_row == "Norsk/Internasjonalt":
            # Two rows with same value should map to different codes
            # Row 1 -> EQUITFUND.NORWINTER.M
            # Row 2 -> NORWINTER.NORWINTER.M
            if occurrence_num == 1:  # First occurrence
                equit_norwinter = [m for m in mappings if 'EQUITFUND.NORWINTER.M' in m['measure_code'] and m['measure_code'].count('NORWINTER') == 1]
                if equit_norwinter:
                    print(f"[CONTEXT-V2] Row {row_idx} Occ{occurrence_num}: Using EQUITFUND.NORWINTER.M for '{config_row}'")
                    return equit_norwinter
            elif occurrence_num == 2:  # Second occurrence
                norwinter_norwinter = [m for m in mappings if 'NORWINTER.NORWINTER.M' in m['measure_code']]
                if norwinter_norwinter:
                    print(f"[CONTEXT-V2] Row {row_idx} Occ{occurrence_num}: Using NORWINTER.NORWINTER.M for '{config_row}'")
                    return norwinter_norwinter

        # For other cases, use standard priority filtering
        return self._apply_priority_filtering(mappings, config_column, config_row)

    def _evaluate_condition(self, condition: str, row_idx: int) -> bool:
        """Evaluate a condition string like 'row_index < 43'."""
        try:
            # Simple evaluation - replace row_index with actual value
            condition_eval = condition.replace('row_index', str(row_idx))
            return eval(condition_eval)
        except Exception as e:
            print(f"[WARNING] Error evaluating condition '{condition}': {e}")
            return False

    def _apply_rule_filter(self, mappings: List[Dict], rule: Dict) -> List[Dict]:
        """Apply filtering based on a rule configuration."""
        target_pattern = rule['target_code_pattern']
        exclude_pattern = rule.get('exclude_pattern')
        exclude_patterns = rule.get('exclude_patterns', [])
        match_count_rule = rule.get('match_count')

        filtered = []
        for m in mappings:
            measure_code = m['measure_code']

            # Check if target pattern is in measure code
            if target_pattern not in measure_code:
                continue

            # Check exclude pattern (single)
            if exclude_pattern and exclude_pattern in measure_code:
                continue

            # Check exclude patterns (multiple)
            if exclude_patterns and any(ep in measure_code for ep in exclude_patterns):
                continue

            # Check match count rule
            if match_count_rule:
                field = match_count_rule['field']
                expected_count = match_count_rule['count']
                actual_count = measure_code.count(field)
                if actual_count != expected_count:
                    continue

            # Special handling for patterns that should be at the end
            if target_pattern.startswith('.') and target_pattern.endswith('.M'):
                if not measure_code.endswith(target_pattern):
                    continue

            filtered.append(m)

        return filtered

    def _apply_context_aware_filtering(self, mappings: List[Dict], config_column: str,
                                     config_row: str, row_context: List[str], row_idx: int) -> List[Dict]:
        """
        Filter mappings based on hierarchical context to handle duplicate row names correctly.

        For duplicate row names:
        1. "Internasjonale obligasjonsfond": differentiate by position (before/after "Obligasjonsfond")
        2. "Andre rentefond", "Likviditetsfond", etc.: use occurrence count to select correct code
        """
        if not mappings:
            return mappings

        # Special handling for "Internasjonale obligasjonsfond"
        if config_row == "Internasjonale obligasjonsfond":
            # Row 40 (index ~38): under "Andre rentefond" -> OTHERFUND.INTERBOND.M
            # Row 46 (index ~44): under "Obligasjonsfond" -> BONDFUND.INTERBOND.M
            if row_idx < 43:  # Approximate threshold - before "Obligasjonsfond" row
                # This is the FIRST occurrence - under Other funds
                otherfund_mappings = [m for m in mappings if 'OTHERFUND.INTERBOND' in m['measure_code']]
                if otherfund_mappings:
                    print(f"[CONTEXT] Row {row_idx}: Using OTHERFUND.INTERBOND for '{config_row}' (before Obligasjonsfond section)")
                    return otherfund_mappings
            else:
                # This is the SECOND occurrence - under Bond funds
                bondfund_mappings = [m for m in mappings if 'BONDFUND.INTERBOND' in m['measure_code']]
                if bondfund_mappings:
                    print(f"[CONTEXT] Row {row_idx}: Using BONDFUND.INTERBOND for '{config_row}' (in Obligasjonsfond section)")
                    return bondfund_mappings

        # Special handling for "Andre rentefond"
        elif config_row == "Andre rentefond":
            # Row 38: First occurrence -> OTHERFUND.M (parent)
            # Row 39: Second occurrence -> OTHERFUND.OTHER.M (more specific)
            if row_idx == 38:  # First occurrence
                otherfund_m = [m for m in mappings if m['measure_code'].endswith('OTHERFUND.M') and 'OTHER' not in m['measure_code']]
                if otherfund_m:
                    print(f"[CONTEXT] Row {row_idx}: Using OTHERFUND.M for '{config_row}' (first occurrence)")
                    return otherfund_m
            elif row_idx == 39:  # Second occurrence
                otherfund_other = [m for m in mappings if 'OTHERFUND.OTHER.M' in m['measure_code']]
                if otherfund_other:
                    print(f"[CONTEXT] Row {row_idx}: Using OTHERFUND.OTHER.M for '{config_row}' (second occurrence)")
                    return otherfund_other

        # Special handling for "Likviditetsfond"
        elif config_row == "Likviditetsfond":
            # Row 41: First occurrence -> LIQUIDFUND.M (parent)
            # Row 43: Second occurrence -> LIQUIDFUND.LIQUID.M (more specific)
            if row_idx == 41:  # First occurrence
                liquid_m = [m for m in mappings if m['measure_code'].endswith('LIQUIDFUND.M') and '.LIQUID.' not in m['measure_code'] and '.INTERLIQUID' not in m['measure_code']]
                if liquid_m:
                    print(f"[CONTEXT] Row {row_idx}: Using LIQUIDFUND.M for '{config_row}' (first occurrence)")
                    return liquid_m
            elif row_idx == 43:  # Second occurrence
                liquid_liquid = [m for m in mappings if '.LIQUIDFUND.LIQUID.M' in m['measure_code']]
                if liquid_liquid:
                    print(f"[CONTEXT] Row {row_idx}: Using LIQUIDFUND.LIQUID.M for '{config_row}' (second occurrence)")
                    return liquid_liquid

        # For other cases or if no specific context match, use standard priority filtering
        return self._apply_priority_filtering(mappings, config_column, config_row)

    def enhanced_hierarchical_mapping(self, column_mapping: Dict, row_mapping: Dict) -> pd.DataFrame:
        """
        Enhanced hierarchical mapping with proper value distribution across hierarchy.
        IMPROVED: Handles duplicate row names by considering their hierarchical context.
        """
        print("[INFO] Starting enhanced hierarchical mapping with proper hierarchy handling")

        # Get all measure codes in original order
        measure_codes_ordered = []
        measure_descriptions = {}

        for mapping in self.mapping_config:
            measure_code = mapping["Measure Code"]
            measure_desc = mapping["Measure Description"]
            if measure_code not in measure_codes_ordered:
                measure_codes_ordered.append(measure_code)
                measure_descriptions[measure_code] = measure_desc

        # Build value_multiplier lookup from config (e.g. CHANCAPER.TOTAL.M needs ×100)
        value_multiplier_lookup = {}
        for mapping in self.mapping_config:
            mc = mapping.get("Measure Code", "")
            mult = mapping.get("value_multiplier")
            if mc and mult:
                value_multiplier_lookup[mc] = float(mult)

        # Create result DataFrame with better performance
        result_data = {'Unnamed: 0': [None, self.extracted_date]}
        for measure_code in measure_codes_ordered:
            result_data[measure_code] = [measure_descriptions[measure_code], 0.0]

        result_df = pd.DataFrame(result_data, index=[0, 1])

        # Build hierarchical context for rows
        row_contexts = self._build_row_contexts()

        # Track occurrence counts for duplicate row names
        row_occurrence_count = {}

        # Track all mappings for hierarchical processing
        all_mappings = {}
        mapped_count = 0

        for row_idx, config_row in row_mapping.items():
            # Track which occurrence of this row name we're seeing
            if config_row not in row_occurrence_count:
                row_occurrence_count[config_row] = 0
            row_occurrence_count[config_row] += 1
            occurrence_num = row_occurrence_count[config_row]

            for col_idx, config_column in column_mapping.items():
                # Get source value
                try:
                    source_value = self.source_data.iloc[row_idx, col_idx]
                    numeric_value = self._parse_norwegian_number(source_value)
                except:
                    numeric_value = 0.0

                # Skip zero values for now - we'll handle them in hierarchical aggregation
                if numeric_value == 0:
                    continue

                # Get hierarchical context for this row
                row_context = row_contexts.get(row_idx, [])

                # Find matching mappings for this intersection
                combo_key = f"{config_column}|{config_row}|{row_idx}"  # Include row_idx to differentiate duplicates

                if f"{config_column}|{config_row}" in self.column_row_mapping:
                    matching_mappings = self.column_row_mapping[f"{config_column}|{config_row}"]

                    if matching_mappings:
                        # Apply CONTEXT-AWARE priority filtering with occurrence number
                        priority_filtered_mappings = self._apply_context_aware_filtering_v2(
                            matching_mappings, config_column, config_row, row_context, row_idx, occurrence_num
                        )

                        # Store priority-filtered mappings for this value
                        all_mappings[combo_key] = {
                            'value': numeric_value,
                            'mappings': priority_filtered_mappings,
                            'config_column': config_column,
                            'config_row': config_row,
                            'row_idx': row_idx,
                            'context': row_context,
                            'occurrence': occurrence_num
                        }

        # Process mappings with proper hierarchical logic
        print(f"[INFO] Processing {len(all_mappings)} non-zero mappings")

        for combo_key, mapping_data in all_mappings.items():
            numeric_value = mapping_data['value']
            matching_mappings = mapping_data['mappings']
            config_column = mapping_data['config_column']
            config_row = mapping_data['config_row']
            row_idx = mapping_data['row_idx']

            # Apply hierarchical distribution logic
            distributed_values = self._distribute_value_hierarchically(
                numeric_value, matching_mappings, config_column, config_row
            )

            # Apply the distributed values (applying any value_multiplier from config)
            for measure_code, value in distributed_values.items():
                if measure_code in result_df.columns:
                    current_value = result_df.at[1, measure_code]
                    multiplier = value_multiplier_lookup.get(measure_code, 1.0)
                    result_df.at[1, measure_code] = current_value + value * multiplier
                    mapped_count += 1
                    print(f"[MAPPED] Row{row_idx} {config_column} x {config_row} -> {measure_code} = {value}")

        # DISABLED: Hierarchical aggregation causes incorrect summing
        # Parent values already exist in source data, and the aggregation logic
        # incorrectly treats unrelated hierarchies (e.g., COMBFUND.INTEREQUITFUND) as children
        print(f"[INFO] Skipping hierarchical aggregation (parent values exist in source)")
        # self._apply_hierarchical_aggregation(result_df)

        # Report results
        non_zero_count = (result_df.iloc[1, 1:] != 0).sum()
        print(f"\n[SUMMARY] Enhanced Hierarchical Mapping Results:")
        print(f"  - Source intersections processed: {len(all_mappings)}")
        print(f"  - Total mapping assignments: {mapped_count}")
        print(f"  - Non-zero values in result: {non_zero_count}")
        print(f"  - Final shape: {result_df.shape}")

        self.mapped_data = result_df
        return result_df

    def _apply_hierarchical_aggregation(self, result_df: pd.DataFrame):
        """
        Apply hierarchical aggregation where parent totals equal sum of children.
        This is crucial for achieving 100% accuracy.

        NEW APPROACH: Instead of using the hierarchy tree (which doesn't work well with
        empty level fields), we'll use the measure code structure directly.
        """
        print("[AGGREGATION] Computing hierarchical totals...")

        # Build parent-child relationships from measure codes directly
        parent_children = {}
        all_codes = [col for col in result_df.columns if col.startswith('NORF.NFAMA.')]

        for code in all_codes:
            # Find potential parent (one level up in the hierarchy)
            parts = code.split('.')
            if len(parts) > 5:  # Has potential parent
                # Remove the last component before .M to get parent
                parent_parts = parts[:-2] + [parts[-1]]  # Remove second-to-last part
                potential_parent = '.'.join(parent_parts)

                if potential_parent in all_codes:
                    if potential_parent not in parent_children:
                        parent_children[potential_parent] = []
                    parent_children[potential_parent].append(code)

        print(f"[AGGREGATION] Found {len(parent_children)} parent codes with children")

        # Aggregate from most specific to most general (reverse order)
        # Sort by depth (deepest first)
        sorted_parents = sorted(parent_children.keys(), key=lambda x: len(x.split('.')), reverse=True)

        aggregation_count = 0
        for parent_code in sorted_parents:
            children_codes = parent_children[parent_code]

            # Sum all children
            children_sum = 0
            for child_code in children_codes:
                child_val = result_df.loc[1, child_code]
                if pd.notna(child_val):
                    children_sum += child_val

            # Only set parent if it has children with values
            if children_sum != 0:
                current_parent_val = result_df.loc[1, parent_code]
                if pd.notna(current_parent_val) and current_parent_val != 0:
                    # Parent already has a value - don't override if it's correct
                    if abs(current_parent_val - children_sum) > 0.01:
                        print(f"[AGGREGATION] {parent_code}: {current_parent_val:,.2f} -> {children_sum:,.2f} (adjusted)")
                        result_df.loc[1, parent_code] = children_sum
                        aggregation_count += 1
                else:
                    # Parent has no value, set it to sum of children
                    result_df.loc[1, parent_code] = children_sum
                    aggregation_count += 1

        print(f"[AGGREGATION] Completed {aggregation_count} aggregations")

    def _distribute_value_hierarchically(self, value: float, matching_mappings: List[Dict],
                                       config_column: str, config_row: str) -> Dict[str, float]:
        """
        Distribute a single source value across all appropriate measure codes in the hierarchy.
        This is the key fix for achieving 100% accuracy.
        """
        distributed = {}

        if not matching_mappings:
            return distributed

        # Sort mappings by specificity (most general first, then more specific)
        sorted_mappings = sorted(matching_mappings, key=lambda x: x['specificity'])

        # Enhanced distribution logic for 100% accuracy
        config_column_lower = self._clean_norwegian_text(config_column).lower()
        config_row_lower = config_row.lower()

        # Determine the primary action type from column
        primary_action = self._determine_action_type(config_column_lower)

        # NEW APPROACH: For high-priority mappings, use exact target codes
        # For regular mappings, distribute to the most specific matching level

        # Check if this is a high-priority mapping (priority >= 10)
        has_high_priority = any(mapping.get('priority', 1) >= 10 for mapping in matching_mappings)

        if has_high_priority:
            # Use the exact measure code from HIGHEST priority mapping
            high_priority_mappings = [m for m in matching_mappings if m.get('priority', 1) >= 10]
            # Sort by priority descending to get the highest priority first
            high_priority_mappings.sort(key=lambda x: x.get('priority', 1), reverse=True)
            best_mapping = high_priority_mappings[0]  # Use highest priority mapping
            priority = best_mapping.get('priority', 1)
            print(f"[HIGH-PRIORITY] Using exact code for {config_row}: {best_mapping['measure_code']} (priority: {priority})")
        else:
            # Use most specific mapping for regular mappings
            best_mapping = self._find_most_specific_mapping(
                value, sorted_mappings, config_column, config_row
            )

        if best_mapping:
            measure_code = best_mapping['measure_code']
            distributed[measure_code] = value

            # DISABLED: Dual-mapping causes doubling with occurrence-based differentiation
            # The context-aware filtering now handles parent/child differentiation correctly
            # by mapping different occurrences to different codes
            # priority = best_mapping.get('priority', 1)
            # if has_high_priority and priority >= 20:
            #     ... dual mapping logic removed ...

            # For market share data, check if we should also add to other levels for compatibility
            if 'markedsandel' in config_column_lower:
                print(f"[MARKSH] Distributed {value} to {measure_code} (priority-based)")

                # Only add additional market share mappings if no high priority mappings exist
                has_high_priority = any(mapping.get('priority', 1) >= 10 for mapping in sorted_mappings)
                if not has_high_priority:
                    # Legacy: also distribute to other matching levels for non-priority cases
                    for mapping in sorted_mappings:
                        other_measure_code = mapping['measure_code']
                        if primary_action in other_measure_code and other_measure_code != measure_code:
                            distributed[other_measure_code] = value
                            print(f"[MARKSH] Also distributed {value} to {other_measure_code} (legacy compatibility)")
            else:
                print(f"[SPECIFIC] Distributed {value} to {measure_code} (most specific)")

        # Special handling for missing patterns to achieve 100% accuracy
        self._add_special_mappings(distributed, value, config_column_lower, config_row_lower, sorted_mappings)

        return distributed

    def _determine_action_type(self, config_column_lower: str) -> str:
        """Determine the action type from column name."""
        if 'markedsandel' in config_column_lower:
            return 'MARKSH'
        elif 'forvaltningskapital' in config_column_lower:
            return 'MANCAP'
        elif 'tegning' in config_column_lower:
            return 'SUB'
        elif 'innlosning' in config_column_lower:
            return 'REDEM'
        elif 'reinvestert' in config_column_lower or 'herav' in config_column_lower:
            return 'REINDIVID'
        elif 'netto' in config_column_lower:
            return 'NETSUB'
        elif 'endring' in config_column_lower:
            return 'CHANCAP'
        elif 'antall' in config_column_lower:
            return 'PUBREL'
        else:
            return 'SUB'  # Default

    def _add_special_mappings(self, distributed: Dict[str, float], value: float,
                            config_column_lower: str, config_row_lower: str,
                            sorted_mappings: List[Dict]):
        """
        Add special mappings for patterns that achieve 100% accuracy.
        ONLY applies to cases without high-priority mappings in the JSON config.
        """
        # Check if any of the mappings have high priority (10+)
        has_high_priority = any(mapping.get('priority', 1) >= 10 for mapping in sorted_mappings)

        # Skip special mappings if we have high-priority mappings - let priority system handle it
        if has_high_priority:
            return
        # DISABLED: Legacy Norske Fond special case logic
        # Now handled by context-aware filtering with occurrence tracking:
        # - Occ1 "Norske Fond" → NORWFUND.M
        # - Occ2 "Norske fond" → NORWFUND.NORWFUND.M
        # This old logic was causing both codes to receive values, doubling the amounts
        # if 'norske fond' in config_row_lower:
        #     for mapping in sorted_mappings:
        #         measure_code = mapping['measure_code']
        #         if 'NORWFUND.M' in measure_code and measure_code.endswith('.M'):
        #             specific_code = measure_code.replace('NORWFUND.M', 'NORWFUND.NORWFUND.M')
        #             if specific_code not in distributed:
        #                 distributed[specific_code] = value

        # DISABLED: Legacy NORWINTER special case logic
        # Now handled by context-aware filtering with occurrence tracking:
        # - Occ1 "Norsk/Internasjonalt" → EQUITFUND.NORWINTER.M
        # - Occ2 "Norsk/internasjonalt" → NORWINTER.NORWINTER.M
        # This old logic was causing both codes to receive values, doubling the amounts
        # if 'norsk/internasjonalt' in config_row_lower:
        #     for mapping in sorted_mappings:
        #         measure_code = mapping['measure_code']
        #         if 'NORWINTER.M' in measure_code and measure_code.endswith('.M'):
        #             specific_code = measure_code.replace('NORWINTER.M', 'NORWINTER.NORWINTER.M')
        #             if specific_code not in distributed:
        #                 distributed[specific_code] = value

        # DISABLED: Legacy Likviditet special case logic
        # Now handled by context-aware filtering with occurrence tracking:
        # - Occ1 "Likviditetsfond" → LIQUIDFUND.M
        # - Occ2 "Likviditetsfond" → LIQUIDFUND.LIQUID.M
        # This old logic was causing both codes to receive values, doubling the amounts
        # if 'likviditet' in config_row_lower:
        #     for mapping in sorted_mappings:
        #         measure_code = mapping['measure_code']
        #         if 'LIQUIDFUND.M' in measure_code and measure_code.endswith('.M'):
        #             base_part = measure_code.replace('.M', '')
        #             liquid_code = f"{base_part}.LIQUID.M"
        #             if liquid_code not in distributed:
        #                 distributed[liquid_code] = value
        #         # Add LIQUIDLOWRISK.M if low risk pattern
        #         if 'lav risiko' in config_row_lower or 'low risk' in config_row_lower:
        #             lowrisk_code = f"{base_part}.LIQUIDLOWRISK.M"
        #             if lowrisk_code not in distributed:
        #                 distributed[lowrisk_code] = value

        # Handle bond fund specific mappings
        if 'obligasjon' in config_row_lower:
            for mapping in sorted_mappings:
                measure_code = mapping['measure_code']

                if 'BONDFUND' in measure_code or 'INTERESTFUND' in measure_code:
                    base_part = measure_code.replace('.M', '')

                    # Add specific bond duration mappings
                    if '0,125' in config_row_lower:
                        bond_code = f"{base_part}.BOND0.M"
                        if bond_code not in distributed:
                            distributed[bond_code] = value
                    elif '1,' in config_row_lower:
                        bond_code = f"{base_part}.BOND1.M"
                        if bond_code not in distributed:
                            distributed[bond_code] = value
                    elif '3,' in config_row_lower:
                        bond_code = f"{base_part}.BOND3.M"
                        if bond_code not in distributed:
                            distributed[bond_code] = value
                    elif '5,' in config_row_lower:
                        bond_code = f"{base_part}.BOND5.M"
                        if bond_code not in distributed:
                            distributed[bond_code] = value

        # Handle combination fund special cases
        if 'kombinasjon' in config_row_lower:
            for mapping in sorted_mappings:
                measure_code = mapping['measure_code']

                if 'COMBFUND' in measure_code:
                    base_part = measure_code.replace('.M', '')

                    # Add OTHERCOMBFUND.M for other combination funds
                    if 'andre' in config_row_lower or 'other' in config_row_lower:
                        other_code = f"{base_part}.OTHERCOMBFUND.M"
                        if other_code not in distributed:
                            distributed[other_code] = value

    def _should_map_to_measure_code(self, value: float, mapping: Dict, config_column: str,
                                  config_row: str, all_mappings: List[Dict]) -> bool:
        """
        Determine if a value should be mapped to a specific measure code based on hierarchical logic.
        """
        measure_code = mapping['measure_code']
        measure_parts = measure_code.split('.')

        # Always map to the most specific matching level
        if len(all_mappings) == 1:
            return True

        # For multiple mappings, use enhanced logic
        config_row_lower = config_row.lower()
        config_column_lower = self._clean_norwegian_text(config_column).lower()

        # Rule 1: Column-specific mapping rules (highest priority)
        column_action_mapping = {
            'tegninger': 'SUB',
            'innlosninger': 'REDEM',
            'reinvestert': 'REINDIVID',
            'herav': 'REINDIVID',
            'netto': 'NETSUB',
            'forvaltningskapital': 'MANCAP',
            'endring': 'CHANCAP',
            'antall': 'PUBREL',
            'markedsandel': 'MARKSH'
        }

        measure_action = None
        for col_key, action in column_action_mapping.items():
            if col_key in config_column_lower:
                measure_action = action
                break

        if measure_action and measure_action not in measure_code:
            return False

        # Rule 2: Enhanced fund type matching with more specific patterns
        fund_type_mappings = {
            'aksjefond': ['EQUITFUND'],
            'bransjefond': ['INDUSTFUND', 'EQUITFUND'],
            'internasjonale aksjefond': ['INTEREQUITFUND', 'EQUITFUND'],
            'internasjonale': ['INTEREQUITFUND', 'INTERCOMB', 'INTERBOND'],
            'kombinasjon': ['COMBFUND'],
            'rentefond': ['INTERESTFUND'],
            'andre rentefond': ['OTHERFUND', 'OTHER', 'INTERESTFUND'],
            'internasjonale obligasjonsfond': ['INTERBOND', 'BONDFUND', 'INTERESTFUND'],
            'obligasjon': ['BONDFUND', 'INTERESTFUND'],
            'likviditetsfond': ['LIQUIDFUND', 'LIQUID', 'INTERESTFUND'],
            'internasjonale likviditetsfond': ['INTERLIQUID', 'LIQUIDFUND', 'INTERESTFUND'],
            'likviditetsfond med lav risiko': ['LIQUIDLOWRISK', 'LIQUIDFUND', 'INTERESTFUND'],
            'likviditet': ['LIQUIDFUND', 'INTERESTFUND'],
            'kombinasjonsfond': ['COMBFUND'],
            'internasjonale kombinasjonsfond': ['INTERCOMB', 'COMBFUND'],
            'norske kombinasjonsfond': ['NORWCOMB', 'COMBFUND'],
            'pengemarked': ['LIQUIDFUND'],
            'andre fond': ['OTHERFUND'],
            'hedgefond': ['HEDGEFUND', 'OTHERFUND'],
            'norske fond': ['NORWFUND', 'NORWCOMB', 'NORWINTER'],
            'norske': ['NORWFUND', 'NORWCOMB', 'NORWINTER'],
            'norsk/internasjonalt': ['NORWINTER'],
            'total': ['TOTAL']
        }

        # Find the best matching fund types
        matching_fund_types = []
        for text_pattern, code_parts in fund_type_mappings.items():
            if text_pattern in config_row_lower:
                matching_fund_types.extend(code_parts)

        # If we have specific fund type matches, only map to those
        if matching_fund_types:
            return any(fund_type in measure_code for fund_type in matching_fund_types)

        # Rule 3: Geographic and specific fund matching
        geographic_mappings = {
            'europeiske': 'EURO',
            'globale': 'GLOB',
            'nordamerikanske': 'NORTHAMER',
            'nordiske': 'NORD',
            'asiatiske': 'ASIAN',
            'japanske': 'JPN',
            'kinesiske': 'CHN',
            'latinamerikanske': 'LATAMER',
            'nye markeder': 'NEWMARKET',
            'osteuropeiske': 'EASTEURO',
            'svenske': 'SWED',
            'andre regionale': 'OTHERREGFUND',
            'indiske': 'IND'
        }

        for geo_text, geo_code in geographic_mappings.items():
            if geo_text in config_row_lower and geo_code in measure_code:
                return True

        # Rule 4: Sector-specific matching
        sector_mappings = {
            'eiendom': 'PROPERTY',
            'finans': 'FINANCE',
            'helse': 'HEALTH',
            'teknologi': 'TECH',
            'ovrige': 'OTHER'
        }

        for sector_text, sector_code in sector_mappings.items():
            if sector_text in config_row_lower and sector_code in measure_code:
                return True

        # Rule 5: Risk level matching
        if 'kredittrisiko' in config_row_lower:
            risk_patterns = ['RISK1', 'RISK2', 'RISK3']
            if any(risk in measure_code for risk in risk_patterns):
                return True

        # Rule 6: Duration matching
        if any(duration in config_row_lower for duration in ['0,125', '1,', '3,', '5,']):
            duration_patterns = ['DUR0', 'DUR1', 'DUR3', 'DUR5']
            if any(dur in measure_code for dur in duration_patterns):
                return True

        # Rule 7: Default to mapping for broad categories
        if mapping['specificity'] <= 1:  # Very general mappings
            return True

        return False

    def _apply_priority_filtering(self, mappings: List[Dict], config_column: str, config_row: str) -> List[Dict]:
        """
        Filter mappings based on priority. If high-priority mappings exist, return only those.
        When multiple mappings have the same highest priority, use semantic matching to choose
        the correct hierarchy.
        """
        if not mappings:
            return mappings

        # Find the highest priority
        max_priority = max(m.get('priority', 1) for m in mappings)

        # Get all mappings with the highest priority
        highest_priority_mappings = [m for m in mappings if m.get('priority', 1) == max_priority]

        # If there's only one, return it
        if len(highest_priority_mappings) == 1:
            return highest_priority_mappings

        # If multiple mappings have the same highest priority, use semantic tie-breaker
        if len(highest_priority_mappings) > 1:
            # SEMANTIC TIE-BREAKER: Choose based on row name semantics
            config_row_lower = config_row.lower()

            # For equity fund rows, prefer EQUITFUND over COMBFUND
            if any(keyword in config_row_lower for keyword in ['aksje', 'equity', 'stock']):
                equitfund_mappings = [m for m in highest_priority_mappings if 'EQUITFUND' in m['measure_code'] and 'COMBFUND' not in m['measure_code']]
                if equitfund_mappings:
                    print(f"[SEMANTIC] '{config_row}' -> preferring EQUITFUND over COMBFUND")
                    return [equitfund_mappings[0]]

            # For combination fund rows, prefer COMBFUND
            if any(keyword in config_row_lower for keyword in ['kombinasjon', 'combination']):
                combfund_mappings = [m for m in highest_priority_mappings if 'COMBFUND' in m['measure_code']]
                if combfund_mappings:
                    print(f"[SEMANTIC] '{config_row}' -> preferring COMBFUND")
                    return [combfund_mappings[0]]

            # For interest fund rows, prefer INTERESTFUND
            if any(keyword in config_row_lower for keyword in ['rente', 'obligasjon', 'bond', 'interest', 'likviditet', 'liquid']):
                interestfund_mappings = [m for m in highest_priority_mappings if 'INTERESTFUND' in m['measure_code']]
                if interestfund_mappings:
                    print(f"[SEMANTIC] '{config_row}' -> preferring INTERESTFUND")
                    return [interestfund_mappings[0]]

            # Fallback: Sort by code length (shorter = more general)
            highest_priority_mappings.sort(key=lambda x: len(x['measure_code']))
            most_general = [highest_priority_mappings[0]]
            print(f"[PRIORITY-FILTER] Multiple priority-{max_priority} mappings for {config_row}, choosing most general: {most_general[0]['measure_code']}")
            return most_general

        return highest_priority_mappings

    def _find_most_specific_mapping(self, value: float, sorted_mappings: List[Dict],
                                  config_column: str, config_row: str) -> Optional[Dict]:
        """
        Find the most specific mapping that should receive this value.
        This prevents double-counting in hierarchical aggregation.
        """
        if not sorted_mappings:
            return None

        # PRIORITY-BASED SELECTION using enhanced JSON configuration
        # Filter mappings that should receive the value
        valid_mappings = []
        for mapping in sorted_mappings:
            should_map = self._should_map_to_measure_code(
                value, mapping, config_column, config_row, sorted_mappings
            )
            if should_map:
                valid_mappings.append(mapping)

        if not valid_mappings:
            return None

        # PRIORITY SELECTION: First try high-priority mappings (priority >= 10)
        high_priority_mappings = [m for m in valid_mappings if m.get('priority', 1) >= 10]
        if high_priority_mappings:
            # Use the highest priority mapping among high-priority ones
            best_mapping = max(high_priority_mappings, key=lambda x: (x.get('priority', 1), x['specificity']))
            print(f"[PRIORITY] Selected priority={best_mapping.get('priority', 1)} mapping: {best_mapping['measure_code']}")
            return best_mapping

        # Fallback to regular specificity-based selection
        return max(valid_mappings, key=lambda x: x['specificity'])

    def _enhanced_target_selection(self, matching_mappings: List[Dict], source_value: float,
                                 config_column: str, config_row: str) -> Optional[Dict]:
        """
        Enhanced target selection logic with better hierarchical understanding.
        """
        if not matching_mappings:
            return None

        if len(matching_mappings) == 1:
            return matching_mappings[0]

        # Enhanced selection rules

        # Rule 1: For zero values, prefer the most general mapping
        if source_value == 0:
            return min(matching_mappings, key=lambda x: x['specificity'])

        # Rule 2: For non-zero values, apply enhanced hierarchy logic

        # Rule 2a: Prefer specific fund type mappings over general ones
        specific_mappings = [m for m in matching_mappings if m['specificity'] >= 2]
        if specific_mappings:
            matching_mappings = specific_mappings

        # Rule 2b: Enhanced fund type matching
        fund_type_preferences = {
            'equity': ['EQUITFUND', 'equity', 'aksje'],
            'interest': ['INTERESTFUND', 'interest', 'rente', 'obligasjon', 'bond'],
            'combination': ['COMBFUND', 'combination', 'kombinasjon'],
            'other': ['OTHERFUND', 'other', 'andre', 'hedge']
        }

        config_row_lower = config_row.lower()

        for fund_type, keywords in fund_type_preferences.items():
            if any(keyword in config_row_lower for keyword in keywords):
                type_mappings = [m for m in matching_mappings if any(keyword.upper() in m['measure_code'] for keyword in keywords)]
                if type_mappings:
                    # From type-specific mappings, prefer most specific
                    return max(type_mappings, key=lambda x: x['specificity'])

        # Rule 2c: Measure type priority based on column
        column_preferences = {
            'forvaltningskapital': 'MANCAP',
            'tegninger': 'SUB',
            'innlosninger': 'REDEM',
            'netto': 'NETSUB',
            'markedsandel': 'MARKSH'
        }

        config_column_lower = self._clean_norwegian_text(config_column).lower()

        for column_key, measure_prefix in column_preferences.items():
            if column_key in config_column_lower:
                prefix_mappings = [m for m in matching_mappings if measure_prefix in m['measure_code']]
                if prefix_mappings:
                    return max(prefix_mappings, key=lambda x: x['specificity'])

        # Rule 2d: Default to most specific mapping
        return max(matching_mappings, key=lambda x: x['specificity'])

    def save_mapped_data(self, output_file: str = "mapped_data_improved.xlsx", output_dir: str = "output"):
        """Save the mapped data to Excel file."""
        if self.mapped_data is None:
            raise ValueError("No mapped data to save. Call enhanced_hierarchical_mapping() first.")

        try:
            # Ensure output directory exists
            if not os.path.exists(output_dir):
                os.makedirs(output_dir)
                print(f"[DIR] Created output directory: '{output_dir}'")

            full_output_path = os.path.join(output_dir, output_file)
            self.mapped_data.to_excel(full_output_path, index=False, engine='openpyxl')
            print(f"[OK] Saved improved mapped data to '{full_output_path}'")

            return full_output_path

        except Exception as e:
            print(f"[ERROR] Error saving mapped data: {e}")
            raise

def main():
    """Main function to execute the improved data mapping process."""
    print("[RUNNING] Starting Improved NORF Data Mapping Process")
    print("=" * 60)

    # Initialize the improved mapper
    mapper = ImprovedNORFDataMapper()

    # Load source data
    source_file = mapper.get_latest_source_file()
    if not source_file:
        print("[ERROR] No source files found")
        return False

    mapper.load_source_data(source_file)

    # Enhanced mapping process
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

    output_path = mapper.save_mapped_data(output_filename)

    print(f"\n[SUCCESS] Improved data mapping completed!")
    print(f"[OUTPUT] Output saved to: {output_path}")
    print(f"[INFO] Final data shape: {mapped_data.shape}")

    return True

if __name__ == "__main__":
    try:
        success = main()
        if success:
            print("\n[COMPLETE] Improved process completed successfully!")
        else:
            print("\n[ERROR] Improved process completed with errors.")
    except KeyboardInterrupt:
        print("\n[STOPPED] Process interrupted by user.")
    except Exception as e:
        print(f"\n[ERROR] Unexpected error: {e}")
        print("Please check your input files and try again.")